"""Offline acceptance against in-memory fixtures and real loopback HTTP."""
import base64
import csv
import hashlib
import http.client
import io
import json
from pathlib import Path
import socket
import threading
import unittest
from urllib.parse import urlencode
from unittest.mock import patch
from xml.etree import ElementTree as ET

from tablediff_studio.engine import read_table, recommend, compare
from tablediff_studio.server import serve
from tablediff_studio.export import csv_bytes, excel_bytes, printable, bar_svg

try:
    from openpyxl import Workbook, load_workbook
except ImportError:
    Workbook = None

A=b"id,amount,note\n01,0,start\n02,10,same\n03,25,lost\n04,2,old\n05,1.0,steady\n"
B=b"id,amount,note\n05,1,steady\n01,8,start\n02,8,same\n04,2,new\n06,15,fresh\n"


def table(raw=A,name="table.csv",sheet=None):
    return read_table(name,raw,sheet)


def run_pair(raw=A,other=B,top=8):
    a,b=table(raw),table(other)
    return compare(a,b,{"id":"id","amount":"amount","note":"note"},["id"],["amount"],top)


def blob(raw,name="table.csv",**kw):
    return {"name":name,"content":base64.b64encode(raw).decode(),**kw}


def workbook():
    wb=Workbook()
    wb.active.title="Notes"
    wb.active.append(["Info"])
    ws=wb.create_sheet("Plan")
    ws.append(["id","amount","note"])
    ws.append(["01",12,"=1+1"])
    buff=io.BytesIO()
    wb.save(buff)
    wb.close()
    return buff.getvalue()


class TableContracts(unittest.TestCase):
    def test_utf8_preserves_characters(self):
        self.assertEqual(table("id,name\na,花圃\n".encode()).rows[0][1]["name"],"花圃")

    def test_bom_is_not_a_column_character(self):
        self.assertEqual(table(b"\xef\xbb\xbf"+A).columns[0],"id")

    def test_gbk_is_detected(self):
        self.assertEqual(table("编号,金额\n一,12\n".encode("gbk")).encoding,"GBK")

    def test_tsv_with_csv_suffix(self):
        self.assertEqual(table(b"a\tb\n1\t2\n").columns,["a","b"])

    def test_quoted_delimiter_and_newline(self):
        self.assertEqual(table(b'a,b\n1,"two,\nlines"\n').rows[0][1]["b"],"two,\nlines")

    def test_blank_input_rejected(self):
        for content in (b"",b"\n",b"\xef\xbb\xbf"):
            with self.assertRaises(ValueError):
                table(content)

    def test_bad_headers_rejected(self):
        for raw in (b"id,id\n1,1\n",b"id,\n1,0\n"):
            with self.assertRaises(ValueError):
                table(raw)

    def test_ragged_row_rejected(self):
        with self.assertRaisesRegex(ValueError,"Row 2"):
            table(b"a,b\n1\n")

    def test_unrecognized_format_rejected(self):
        with self.assertRaises(ValueError):
            table(A,"text.xls")

    def test_header_only_can_be_compared(self):
        self.assertEqual(run_pair(b"id,amount,note\n",B)["counts"]["added"],5)

    def test_identifier_and_measure_suggestion(self):
        s=recommend(table(),table(B))
        self.assertEqual((s["keys"],s["metrics"]),(["id"],["amount"]))

    def test_composite_key_suggestion(self):
        a=table(b"zone,year,amount\nA,first,3\nA,last,3\nB,first,2\nB,last,2\n")
        self.assertEqual(recommend(a,a)["keys"],["zone","year"])

    def test_normalized_header_mapping(self):
        a=table(b"Plot ID,Cost\nA,5\n")
        b=table(b"plot_id,COST\nA,8\n")
        self.assertEqual(recommend(a,b)["mapping"],{"Plot ID":"plot_id","Cost":"COST"})

    def test_manual_renaming_and_text_metric(self):
        a=table(b"ref,label\nA,005\n")
        b=table(b"key,caption\nA,5\n")
        r=compare(a,b,{"ref":"key","label":"caption"},["ref"],[])
        self.assertEqual((r["counts"]["modified"],r["detail"][0]["delta"]),(1,None))

    def test_row_and_field_counts(self):
        r=run_pair()
        self.assertEqual(r["counts"],{"added":1,"removed":1,"modified":3,"unchanged":1})
        self.assertEqual(len(r["detail"]),7)

    def test_decimal_arithmetic(self):
        r=run_pair(b"id,amount,note\na,3.7899,k\n",b"id,amount,note\na,3.7901,k\n")
        self.assertEqual(r["detail"][0]["delta"],"0.0002")

    def test_zero_baseline_percentage_blank(self):
        self.assertIsNone(next(i["rate"] for i in run_pair()["detail"] if i["key"]==["01"]))

    def test_relative_change_and_absolute_magnitude(self):
        row=next(i for i in run_pair()["detail"] if i["key"]==["02"])
        self.assertEqual((row["delta"],row["absolute"],row["rate"]),("-2","2","-20"))

    def test_blank_not_zero(self):
        r=run_pair(b"id,amount,note\na,,x\n",b"id,amount,note\na,0,x\n")
        self.assertEqual((r["detail"][0]["delta"],r["rankings"]["amount"]["excluded"]),(None,1))

    def test_unparseable_measure_stays_visible(self):
        r=run_pair(b"id,amount,note\na,hold,x\n",b"id,amount,note\na,3,x\n")
        self.assertEqual(r["detail"][0]["old"],"hold")
        self.assertEqual(r["rankings"]["amount"]["total"],"0")

    def test_duplicate_excludes_other_side(self):
        r=run_pair(b"id,amount,note\na,1,x\na,2,y\n",b"id,amount,note\na,7,z\n")
        self.assertFalse(r["detail"])
        self.assertEqual(r["excluded"][0]["rows"],[2,3])

    def test_blank_key_is_reported(self):
        r=run_pair(b"id,amount,note\n,5,x\n",b"id,amount,note\n")
        self.assertEqual(r["excluded"][0]["reason"],"Blank key")

    def test_leading_zeros_remain_distinct(self):
        r=run_pair(b"id,amount,note\n01,1,t\n",b"id,amount,note\n1,1,t\n")
        self.assertEqual((r["counts"]["added"],r["counts"]["removed"]),(1,1))

    def test_top_denominator_includes_non_top_items(self):
        rank=run_pair(top=1)["rankings"]["amount"]
        self.assertEqual((rank["total"],rank["net"],rank["entries"][0]["key"]),("50","-4",["03"]))
        self.assertEqual(rank["entries"][0]["share"],"50")

    def test_independent_metric_pools(self):
        a=table(b"id,v,w\nx,2,80\ny,4,10\n")
        b=table(b"id,v,w\nx,3,83\ny,2,10\n")
        r=compare(a,b,dict(zip(a.columns,b.columns)),["id"],["v","w"])
        self.assertEqual([r["rankings"][c]["entries"][0]["key"] for c in ["v","w"]],[["y"],["x"]])

    def test_duplicate_mapping_not_accepted(self):
        with self.assertRaises(ValueError):
            compare(table(),table(B),{"id":"id","note":"id"},["id"],[])

    def test_key_cannot_be_a_measure(self):
        with self.assertRaises(ValueError):
            compare(table(),table(B),{"id":"id"},["id"],["id"])

    def test_svg_is_standalone_and_escaped(self):
        r=run_pair(b"id,amount,note\n<a>,1,x\n",b"id,amount,note\n<a>,4,x\n")
        svg=bar_svg(r,"amount")
        self.assertIn("&lt;a&gt;",svg)
        self.assertTrue(ET.fromstring(svg).tag.endswith("svg"))

    def test_csv_formula_like_text_escaped(self):
        r=run_pair(b"id,amount,note\na,2,ok\n",b"id,amount,note\na,-2,=1+1\n")
        rows=list(csv.DictReader(io.StringIO(csv_bytes(r).decode("utf-8-sig"))))
        self.assertEqual([x["Current"] for x in rows],["-2","'=1+1"])

    def test_print_report_fingerprints_and_timestamp(self):
        r=run_pair()
        report=printable(r,"amount")
        self.assertIn(hashlib.sha256(A).hexdigest(),report)
        self.assertIn(r["timestamp"],report)
        self.assertIn("@page{size:A4",report)

    @unittest.skipUnless(Workbook,"optional Excel package")
    def test_select_xlsx_sheet_and_formula_text(self):
        t=table(workbook(),"sheets.xlsx","Plan")
        self.assertEqual((t.sheets,t.rows[0][1]["note"]),(["Notes","Plan"],"=1+1"))

    @unittest.skipUnless(Workbook,"optional Excel package")
    def test_missing_sheet_fails(self):
        with self.assertRaisesRegex(ValueError,"Worksheet"):
            table(workbook(),"sheets.xlsx","Missing")

    @unittest.skipUnless(Workbook,"optional Excel package")
    def test_excel_audit_styles_comments_text(self):
        r=run_pair(b"id,amount,note\na,5,ok\n",b"id,amount,note\na,4,=1+1\n")
        wb=load_workbook(io.BytesIO(excel_bytes(r)))
        try:
            ws=wb["Differences"]
            self.assertEqual(ws["E3"].data_type,"s")
            self.assertEqual(ws["E3"].value,"=1+1")
            self.assertIsNotNone(ws["E3"].comment)
            self.assertEqual(ws["A2"].fill.fgColor.rgb[-6:],"FFF0CB")
            self.assertIn("Key issues",wb.sheetnames)
        finally:
            wb.close()


class LocalWorkflow(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.srv=serve(0)
        cls.thread=threading.Thread(target=cls.srv.serve_forever,daemon=True)
        cls.thread.start()
        cls.port=cls.srv.server_port
        cls.key=json.loads(cls.fetch("GET","/api/session")[1])["key"]

    @classmethod
    def tearDownClass(cls):
        cls.srv.shutdown()
        cls.srv.server_close()
        cls.thread.join()

    @classmethod
    def fetch(cls,method,url,data=None,headers=None):
        con=http.client.HTTPConnection("127.0.0.1",cls.port,timeout=10)
        try:
            h={"Content-Type":"application/json","X-Studio-Key":getattr(cls,"key","")}
            h.update(headers or {})
            con.request(method,url,json.dumps(data).encode() if data is not None else None,h)
            res=con.getresponse()
            return res.status,res.read(),dict(res.getheaders())
        finally:
            con.close()

    def workflow(self):
        pair={"baseline":blob(A),"current":blob(B)}
        status,data,_=self.fetch("POST","/api/prepare",pair)
        self.assertEqual(status,200,data)
        plan=json.loads(data)
        status,data,_=self.fetch("POST","/api/compare",pair|{k:plan[k] for k in ("mapping","keys","metrics")})
        self.assertEqual(status,200,data)
        return "/api/results/"+json.loads(data)["id"]+"/"


    def custom(self, a, b, *, mapping=None, keys=None, metrics=None, top=8):
        pair=dict(baseline=a,current=b)
        status,raw,_=self.fetch("POST","/api/prepare",pair)
        self.assertEqual(status,200,raw)
        plan=json.loads(raw)
        for key,value in (("mapping",mapping),("keys",keys),("metrics",metrics)):
            if value is not None:
                plan[key]=value
        status,raw,_=self.fetch("POST","/api/compare",pair|{k:plan[k] for k in ("mapping","keys","metrics")}|{"top":top})
        self.assertEqual(status,200,raw)
        return json.loads(raw)

    def audit_rows(self,result):
        return json.loads(self.fetch("GET","/api/results/"+result["id"]+"/rows")[1])["rows"]

    @unittest.skipUnless(Workbook, "Excel extra required")
    def test_inspect_sheet_names_before_second_upload(self):
        status, raw, _ = self.fetch("POST", "/api/inspect-sheets", blob(workbook(), "book.xlsx"))
        self.assertEqual((status,json.loads(raw)),(200,{"sheets":["Notes","Plan"]}))

    def test_inspect_bad_workbook(self):
        self.assertEqual(self.fetch("POST","/api/inspect-sheets",blob(b"broken"))[0],400)

    def test_inspect_missing_content(self):
        self.assertEqual(self.fetch("POST","/api/inspect-sheets",{})[0],400)

    def test_inspect_requires_session(self):
        self.assertEqual(self.fetch("POST","/api/inspect-sheets",{},{"X-Studio-Key":"wrong"})[0],403)

    def test_http_gbk_and_bom_interoperate(self):
        a=blob("编号,金额\n甲,1\n".encode("gbk"))
        b=blob("\ufeff编号,金额\n甲,2\n".encode())
        r=self.custom(a,b)
        self.assertEqual((r["baseline"]["encoding"],r["current"]["encoding"]),("GBK","UTF-8 BOM"))
        self.assertEqual(self.audit_rows(r)[0]["delta"],"1")

    def test_http_tsv_current_with_renamed_metric(self):
        r=self.custom(blob(b"id,estimate\nS,8\n"),blob(b"code\tactual\nS\t10\n","ledger.tsv"),
                      mapping={"id":"code","estimate":"actual"},keys=["id"],metrics=["estimate"])
        self.assertEqual(self.audit_rows(r)[0]["rate"],"25")

    def test_http_key_warning_has_both_source_row_numbers(self):
        r=self.custom(blob(b"id,v\na,2\na,3\n"),blob(b"id,v\na,7\n"),keys=["id"],metrics=["v"])
        self.assertEqual(r["excluded"],[{"side":"Baseline","reason":"Duplicate key","key":["a"],"rows":[2,3]}])
        self.assertEqual(self.audit_rows(r),[])

    def test_http_blank_key_warning_readable(self):
        r=self.custom(blob(b"id,v\n,9\n"),blob(b"id,v\na,1\n"),keys=["id"],metrics=["v"])
        self.assertEqual(r["excluded"][0]["side"],"Baseline")
        self.assertEqual(r["counts"]["added"],1)

    def test_http_zero_baseline_safe(self):
        r=self.custom(blob(b"id,v\nx,0\n"),blob(b"id,v\nx,0.01\n"))
        cell=self.audit_rows(r)[0]
        self.assertEqual((cell["delta"],cell["rate"]),("0.01",None))

    def test_http_text_change_has_no_numeric_delta(self):
        r=self.custom(blob(b"id,v\nx,left\n"),blob(b"id,v\nx,right\n"))
        cell=self.audit_rows(r)[0]
        self.assertEqual((cell["old"],cell["new"],cell["delta"]),("left","right",None))

    def test_http_missing_measure_excluded_from_chart(self):
        r=self.custom(blob(b"id,v\nx,\n"),blob(b"id,v\nx,5\n"))
        self.assertEqual((r["rankings"]["v"]["total"],r["rankings"]["v"]["excluded"]),("0",1))

    def test_http_key_only_addition_still_has_ledger_row(self):
        r=self.custom(blob(b"id\nx\n"),blob(b"id\nx\ny\n"))
        self.assertEqual([x["key"] for x in self.audit_rows(r)],[["y"]])

    def test_http_top_limit_keeps_denominator(self):
        r=self.custom(blob(A),blob(B),top=1)
        self.assertEqual((r["rankings"]["amount"]["entries"][0]["share"],r["rankings"]["amount"]["total"]),("50","50"))

    def test_http_same_data_different_order(self):
        r=self.custom(blob(b"id,v\nx,2\ny,4\n"),blob(b"id,v\ny,4\nx,2.00\n"))
        self.assertEqual(r["counts"]["unchanged"],2)
        self.assertEqual(self.audit_rows(r),[])

    def test_http_composite_keys(self):
        r=self.custom(blob(b"zone,slot,n\nA,F,8\nA,G,8\nB,F,3\n"),blob(b"zone,slot,n\nA,F,9\nA,G,8\nB,F,3\n"))
        self.assertEqual(r["keys"],["zone","slot"])
        self.assertEqual(self.audit_rows(r)[0]["key"],["A","F"])

    def test_http_chart_endpoint_is_valid_svg(self):
        status,data,h=self.fetch("GET",self.workflow()+"chart.svg?metric=amount")
        self.assertEqual((status,h["Content-Type"]),(200,"image/svg+xml"))
        self.assertEqual(ET.fromstring(data).tag,"{http://www.w3.org/2000/svg}svg")

    def test_http_html_escapes_user_values(self):
        r=self.custom(blob(b"id,v\nx,ok\n"),blob(b"id,v\nx,<script>test</script>\n"))
        data=self.fetch("GET","/api/results/"+r["id"]+"/audit_report.html")[1]
        self.assertNotIn(b"<script>",data)
        self.assertIn(b"&lt;script&gt;",data)

    def test_http_pages_do_not_drop_tail(self):
        r=self.custom(blob(b"id,v\n"),blob(("id,v\n"+"".join(f"p{n:03},1\n" for n in range(65))).encode()))
        page=json.loads(self.fetch("GET","/api/results/"+r["id"]+"/rows?offset=50")[1])
        self.assertEqual((page["total"],len(page["rows"])),(65,15))
        self.assertEqual(page["rows"][-1]["key"],["p064"])

    @unittest.skipUnless(Workbook,"optional Excel package")
    def test_http_excel_sheet_selection_reaches_export(self):
        r=self.custom(blob(workbook(),"plan.xlsx",sheet="Plan"),blob(b"id,amount,note\n01,18,=1+1\n"))
        self.assertEqual(r["baseline"]["sheet"],"Plan")
        self.assertEqual(self.audit_rows(r)[0]["delta"],"6")

    def test_http_independent_snapshots(self):
        first=self.workflow()
        second=self.workflow()
        self.assertNotEqual(first,second)
        self.assertEqual(self.fetch("GET",first+"diff_detail.csv")[1],self.fetch("GET",second+"diff_detail.csv")[1])

    def test_real_upload_and_filtered_rows(self):
        root=self.workflow()
        status,body,_=self.fetch("GET",root+"rows?status=Removed")
        self.assertEqual(status,200)
        self.assertEqual({r["status"] for r in json.loads(body)["rows"]},{"Removed"})

    def test_csv_download(self):
        status,data,headers=self.fetch("GET",self.workflow()+"diff_detail.csv")
        self.assertEqual(status,200)
        self.assertIn("attachment",headers["Content-Disposition"])
        self.assertTrue(data.startswith(b"\xef\xbb\xbfStatus,"))

    def test_standalone_html_download(self):
        status,data,_=self.fetch("GET",self.workflow()+"audit_report.html?metric=amount")
        self.assertEqual(status,200)
        self.assertIn(hashlib.sha256(B).hexdigest().encode(),data)

    @unittest.skipUnless(Workbook,"optional Excel package")
    def test_workbook_download(self):
        status,data,_=self.fetch("GET",self.workflow()+"diff_audit.xlsx")
        self.assertEqual(status,200)
        self.assertTrue(data.startswith(b"PK"))

    def test_optional_dependency_absent(self):
        with patch.dict("sys.modules",openpyxl=None):
            root=self.workflow()
            self.assertEqual(self.fetch("GET",root+"diff_audit.xlsx")[0],400)
            self.assertEqual(self.fetch("GET",root+"diff_detail.csv")[0],200)
            self.assertEqual(table(b"id\tvalue\none\t1","trial.tsv").columns,["id","value"])

    def test_demo_files_are_loadable(self):
        items=json.loads(self.fetch("GET","/api/demo")[1])
        self.assertEqual(self.fetch("POST","/api/prepare",dict(zip(("baseline","current"),items)))[0],200)

    def test_external_bind_rejected(self):
        with self.assertRaises(ValueError):
            serve(0,"0.0.0.0")

    def test_busy_port_rolls_forward(self):
        with serve(self.port) as other:
            self.assertGreater(other.server_port,self.port)

    def test_reject_foreign_origin(self):
        self.assertEqual(self.fetch("POST","/api/prepare",{},{"Origin":"http://foreign.invalid"})[0],403)

    def test_reject_foreign_host(self):
        self.assertEqual(self.fetch("GET","/api/session",headers={"Host":"foreign.invalid"})[0],403)

    def test_reject_missing_session_key(self):
        self.assertEqual(self.fetch("POST","/api/compare",{},{"X-Studio-Key":""})[0],403)

    def test_static_path_confined(self):
        for url in ("/../LICENSE","/%2e%2e/LICENSE","/tablediff_studio/server.py"):
            self.assertEqual(self.fetch("GET",url)[0],404)

    def test_upload_filename_cannot_select_path(self):
        self.assertEqual(self.fetch("POST","/api/prepare",{"baseline":blob(A,"../x.csv"),"current":blob(B)})[0],400)

    def test_unknown_result_stays_private(self):
        self.assertEqual(self.fetch("GET","/api/results/"+"0"*32+"/rows")[0],404)

    def test_reject_malformed_data(self):
        self.assertEqual(self.fetch("POST","/api/prepare",{"baseline":{"name":"x.csv","content":"%%%"}})[0],400)

    def test_reject_invalid_filter(self):
        self.assertEqual(self.fetch("GET",self.workflow()+"rows?status=other")[0],400)

    def test_input_size_guard(self):
        self.assertEqual(self.fetch("POST","/api/compare",headers={"Content-Length":"999999999"})[0],413)
