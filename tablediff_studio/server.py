"""Loopback-only HTTP workspace. Uploaded content never becomes a filesystem path."""
import argparse
import base64
import binascii
from collections import OrderedDict
import errno
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from importlib.util import find_spec
import json
from pathlib import Path
import re
import secrets
import socket
import threading
import time
from urllib.parse import parse_qs, urlsplit
import webbrowser

from .engine import MAX_BYTES, compare, read_table, recommend
from .export import bar_svg, csv_bytes, excel_bytes, printable

ROOT=Path(__file__).resolve().parent
STATIC={"/":("index.html","text/html"),"/app.js":("app.js","text/javascript"),"/style.css":("style.css","text/css")}
POLICY="default-src 'none'; connect-src 'self'; style-src 'self'; script-src 'self'; img-src 'self' data:; base-uri 'none'; frame-ancestors 'none'; form-action 'none'"
RESULT=re.compile(r"/api/results/([0-9a-f]{32})/(rows|chart.svg|diff_detail.csv|audit_report.html|diff_audit.xlsx)\Z")


def table_from(data):
    if not isinstance(data,dict) or set(data)-{"name","content","sheet"}:
        raise ValueError("Invalid upload.")
    payload=data.get("content")
    if not isinstance(payload,str) or len(payload)>4*((MAX_BYTES+2)//3):
        raise ValueError("File exceeds 8 MiB.")
    try:
        raw=base64.b64decode(payload,validate=True)
    except (binascii.Error,ValueError) as exc:
        raise ValueError("Invalid file encoding.") from exc
    return read_table(data.get("name"),raw,data.get("sheet"))


class LocalServer(ThreadingHTTPServer):
    daemon_threads=True
    allow_reuse_address=False
    def server_bind(self):
        if self.server_address[0]!="127.0.0.1":
            raise ValueError("Only 127.0.0.1 is supported.")
        if hasattr(socket,"SO_EXCLUSIVEADDRUSE"):
            self.socket.setsockopt(socket.SOL_SOCKET,socket.SO_EXCLUSIVEADDRUSE,1)
        super().server_bind()

    def result(self, token, insert=None):
        with self.lock:
            now=time.monotonic()
            for k,(stamp,_) in list(self.results.items()):
                if now-stamp>=1800:
                    del self.results[k]
            if insert is not None:
                self.results[token]=(now,insert)
                while len(self.results)>4:
                    self.results.popitem(last=False)
            return self.results.get(token,(None,None))[1]


class Handler(BaseHTTPRequestHandler):
    def log_message(self,*args):
        pass

    def send_data(self,status,data,mime,attachment=None):
        self.send_response(status)
        self.send_header("Content-Type",mime)
        self.send_header("Content-Length",str(len(data)))
        self.send_header("Cache-Control","no-store")
        self.send_header("Content-Security-Policy",POLICY)
        self.send_header("X-Content-Type-Options","nosniff")
        self.send_header("Referrer-Policy","no-referrer")
        if attachment:
            self.send_header("Content-Disposition",'attachment; filename="'+attachment+'"')
        self.end_headers()
        self.wfile.write(data)

    def reply(self,status,data):
        self.send_data(status,json.dumps(data,ensure_ascii=False).encode(),"application/json; charset=utf-8")

    def local(self):
        host=f"127.0.0.1:{self.server.server_port}"
        return self.headers.get("Host")==host and self.headers.get("Origin") in (None,"http://"+host)

    def do_GET(self):
        if not self.local():
            return self.reply(403,{"error":"Local requests only."})
        url=urlsplit(self.path)
        if url.path in STATIC:
            file,mime=STATIC[url.path]
            return self.send_data(200,(ROOT/"static"/file).read_bytes(),mime+"; charset=utf-8")
        if url.path=="/api/session":
            return self.reply(200,{"key":self.server.key,"excel":find_spec("openpyxl") is not None})
        if url.path=="/api/demo":
            pair=[]
            for side in ("baseline","current"):
                name=f"garden-{side}.csv"
                pair.append(dict(name=name,content=base64.b64encode((ROOT/"examples"/name).read_bytes()).decode()))
            return self.reply(200,pair)
        m=RESULT.fullmatch(url.path)
        if not m:
            return self.reply(404,{"error":"Not found."})
        result=self.server.result(m[1])
        if result is None:
            return self.reply(404,{"error":"Result expired. Run the comparison again."})
        try:
            q=parse_qs(url.query)
            metric=q.get("metric",[next(iter(result["rankings"]),None)])[0]
            if metric is not None and metric not in result["rankings"]:
                raise ValueError("Unknown metric.")
            name=m[2]
            if name=="rows":
                status=q.get("status",["All"])[0]
                offset=int(q.get("offset",["0"])[0])
                if status not in {"All","Added","Removed","Modified"} or offset<0:
                    raise ValueError("Invalid difference filter.")
                selected=[r for r in result["detail"] if status=="All" or r["status"]==status]
                return self.reply(200,dict(total=len(selected),rows=selected[offset:offset+50]))
            if name=="chart.svg":
                return self.send_data(200,bar_svg(result,metric).encode(),"image/svg+xml")
            if name=="audit_report.html":
                return self.send_data(200,printable(result,metric).encode(),"text/html; charset=utf-8",name)
            if name=="diff_audit.xlsx":
                return self.send_data(200,excel_bytes(result),"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",name)
            return self.send_data(200,csv_bytes(result),"text/csv; charset=utf-8",name)
        except ValueError as exc:
            self.reply(400,{"error":str(exc)})

    def do_POST(self):
        try:
            size=int(self.headers.get("Content-Length","-1"))
            if not 0<=size<=23*1024*1024:
                return self.reply(413,{"error":"Invalid upload size."})
            self.connection.settimeout(20)
            raw=self.rfile.read(size)
            if not self.local() or not secrets.compare_digest(self.headers.get("X-Studio-Key","").encode(),self.server.key.encode()):
                return self.reply(403,{"error":"Reload this local workspace."})
            if self.path not in {"/api/prepare","/api/compare","/api/inspect-sheets"}:
                return self.reply(404,{"error":"Unknown operation."})
            if self.headers.get_content_type()!="application/json":
                return self.reply(415,{"error":"JSON required."})
            request=json.loads(raw)
            if self.path == "/api/inspect-sheets":
                from .engine import inspect_sheets
                if not isinstance(request, dict) or not isinstance(request.get("content"), str):
                    raise ValueError("Workbook content required.")
                sheets = inspect_sheets(base64.b64decode(request["content"], validate=True))
                return self.reply(200, {"sheets": sheets})
            if not isinstance(request,dict) or set(request)-{"baseline","current","mapping","keys","metrics","top"}:
                raise ValueError("Unknown request fields.")
            a=table_from(request.get("baseline"))
            b=table_from(request.get("current"))
            if self.path=="/api/prepare":
                return self.reply(200,dict(baseline=a.info(),current=b.info(),**recommend(a,b)))
            result=compare(a,b,request.get("mapping"),request.get("keys"),request.get("metrics"),request.get("top",8))
            token=secrets.token_hex(16)
            self.server.result(token,result)
            return self.reply(200,dict(id=token,**{k:v for k,v in result.items() if k!="detail"}))
        except (ValueError,TypeError,KeyError,RecursionError) as exc:
            self.reply(400,{"error":str(exc) or "Invalid comparison."})


def serve(port=8765,host="127.0.0.1"):
    if host!="127.0.0.1" or not 0<=port<=65535:
        raise ValueError("Expected a loopback address and a valid port.")
    for n in range(port,65536):
        try:
            server=LocalServer((host,n),Handler)
            break
        except OSError as exc:
            if n==0 or exc.errno not in (errno.EADDRINUSE,10048,10013):
                raise
    else:
        raise OSError("No free port.")
    server.key=secrets.token_hex(24)
    server.results=OrderedDict()
    server.lock=threading.Lock()
    return server


def main():
    parser=argparse.ArgumentParser(description="Launch TableDiff Studio on this computer.")
    parser.add_argument("--port",type=int,default=8765)
    parser.add_argument("--no-browser",action="store_true")
    parser.add_argument("--dry-check",action="store_true")
    args=parser.parse_args()
    if args.dry_check:
        print(json.dumps({"csv":True,"tsv":True,"xlsx":find_spec("openpyxl") is not None,"host":"127.0.0.1"}))
        return 0
    with serve(args.port) as server:
        url=f"http://127.0.0.1:{server.server_port}/"
        print(url,flush=True)
        if not args.no_browser:
            webbrowser.open(url)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass
    return 0
