"""Parse local tables and reconcile unique keys with decimal arithmetic."""
import csv
import hashlib
import io
import re
import unicodedata
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime, timezone
from decimal import Decimal, localcontext
from itertools import combinations, islice
from pathlib import PurePath
from zipfile import BadZipFile, ZipFile

CONTROL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
MAX_BYTES = 8 * 1024 * 1024
MAX_ROWS = 20_000
MAX_COLUMNS = 100
MAX_CELLS = 200_000
NUMBER = re.compile(r"[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?\Z")


def number(value):
    if value is None:
        return None
    text = value.strip()
    if len(text) > 40 or not NUMBER.fullmatch(text):
        return None
    return Decimal(text.replace(",", ""))


def plain(value):
    if value is None:
        return None
    if not value:
        return "0"
    text = format(value, "f")
    return text.rstrip("0").rstrip(".") if "." in text else text


def spelling(value):
    return re.sub(r"[\s_-]+", "", unicodedata.normalize("NFKC", value).casefold())


@dataclass
class Table:
    name: str
    digest: str
    columns: list
    rows: list
    sheets: list
    sheet: str
    encoding: str

    def info(self):
        return dict(name=self.name, sha256=self.digest, columns=self.columns, rows=len(self.rows),
                    sheets=self.sheets, sheet=self.sheet, encoding=self.encoding)


def rectangular(stream):
    header = next(stream, None)
    if not header:
        raise ValueError("The table needs a header row.")
    columns = [str(v).strip() if v is not None else "" for v in header]
    if len(columns)>MAX_COLUMNS or not all(columns) or len(set(columns))!=len(columns):
        raise ValueError("Use up to 100 unique, nonempty column headers.")
    def check_text(text):
        if len(text)>32767 or CONTROL.search(text):
            raise ValueError("A cell exceeds spreadsheet text limits or contains a control character.")
        return text
    for column in columns:
        check_text(column)
    rows = []
    for row_index, row in enumerate(stream, 2):
        if row_index > MAX_ROWS+1 or row_index * len(columns)>MAX_CELLS:
            raise ValueError("Table exceeds the row or cell limit.")
        if not row or all(v in (None,"") for v in row):
            continue
        if len(row)!=len(columns):
            raise ValueError(f"Row {row_index} has {len(row)} cells; expected {len(columns)}.")
        def cell(v):
            if v is None:
                return ""
            if isinstance(v, (date,datetime)):
                return v.isoformat()
            return check_text(str(v))
        rows.append((row_index,dict(zip(columns,map(cell,row)))))
    return columns,rows


def open_workbook(raw):
    from openpyxl import load_workbook
    with ZipFile(io.BytesIO(raw)) as archive:
        entries=archive.infolist()
        if len(entries)>2000 or sum(e.file_size for e in entries)>40*1024*1024:
            raise ValueError("Workbook expansion limit exceeded.")
    return load_workbook(io.BytesIO(raw),read_only=True,data_only=False,keep_links=False)


def read_table(name, raw, sheet=None):
    if not isinstance(name,str) or not name or len(name)>200 or any(c in '/\\:' or ord(c)<32 for c in name):
        raise ValueError("Use a plain filename.")
    if not raw or len(raw)>MAX_BYTES:
        raise ValueError("Each file must be nonempty and at most 8 MiB.")
    suffix=PurePath(name).suffix.lower()
    sheets=[]
    if suffix==".xlsx":
        try:
            from openpyxl import load_workbook
        except ImportError as exc:
            raise ValueError("Excel support needs the optional openpyxl package. CSV and TSV are available.") from exc
        try:
            book=open_workbook(raw)
            try:
                sheets=[ws.title for ws in book.worksheets]
                if not sheets or (sheet is not None and sheet not in sheets):
                    raise ValueError("Worksheet not found.")
                sheet=sheet or sheets[0]
                ws=book[sheet]
                if (ws.max_row or 0)>MAX_ROWS+1 or (ws.max_column or 0)>MAX_COLUMNS:
                    raise ValueError("Worksheet dimensions exceed the limit.")
                columns,rows=rectangular(iter(ws.values))
            finally:
                book.close()
        except ValueError:
            raise
        except Exception as exc:
            raise ValueError("Unreadable Excel workbook.") from exc
        encoding="XLSX"
    elif suffix in {".csv",".tsv"}:
        if sheet is not None:
            raise ValueError("Sheet selection requires an Excel workbook.")
        try:
            text=raw.decode("utf-8-sig")
            encoding="UTF-8 BOM" if raw.startswith(b"\xef\xbb\xbf") else "UTF-8"
        except UnicodeDecodeError:
            try:
                text=raw.decode("gbk")
                encoding="GBK"
            except UnicodeDecodeError as exc:
                raise ValueError("Expected UTF-8 or GBK text.") from exc
        if not text.strip():
            raise ValueError("The table needs a header row.")
        if "\0" in text:
            raise ValueError("Text file contains binary data.")
        try:
            dialect=csv.Sniffer().sniff(text[:8192],delimiters=",\t")
            delimiter=dialect.delimiter
        except csv.Error:
            delimiter="\t" if suffix==".tsv" or "\t" in text.splitlines()[0] else ","
        try:
            columns,rows=rectangular(csv.reader(io.StringIO(text,newline=""),delimiter=delimiter,strict=True))
        except csv.Error as exc:
            raise ValueError("Invalid delimited text.") from exc
    else:
        raise ValueError("Supported formats: CSV, TSV and XLSX.")
    return Table(name,hashlib.sha256(raw).hexdigest(),columns,rows,sheets,sheet,encoding)


def recommend(a,b):
    right=defaultdict(list)
    for col in b.columns:
        right[spelling(col)].append(col)
    mapping={}
    for col in a.columns:
        options=right[spelling(col)]
        candidate=col if col in b.columns else options[0] if len(options)==1 else None
        if candidate and candidate not in mapping.values():
            mapping[col]=candidate
    metrics=[]
    def idlike(c):
        return bool(re.search(r"(?:^|[\s_-])(id|sku|code)$|编号$|编码$|^sku$",c,re.I))
    for c,d in mapping.items():
        sample=[r[k] for table,k in ((a,c),(b,d)) for _,r in islice(table.rows,100) if r[k].strip()]
        if sample and not idlike(c) and all(number(v) is not None for v in sample):
            metrics.append(c)
    order=sorted(mapping,key=lambda c:(not idlike(c),c in metrics,a.columns.index(c)))
    def unique(cols):
        for table,k in ((a,cols),(b,[mapping[x] for x in cols])):
            keys=[tuple(row[x] for x in k) for _,row in table.rows]
            if len(set(keys))!=len(keys) or any(any(not v.strip() for v in key) for key in keys):
                return False
        return bool(a.rows or b.rows)
    # Prefer stable identifiers and compound dimensions before unique measures.
    dims=[c for c in order if c not in metrics]
    for cols in [*( (c,) for c in dims), *combinations(dims[:8],2), *((c,) for c in order if c in metrics)]:
        if unique(cols):
            return dict(mapping=mapping,keys=list(cols),metrics=[c for c in metrics if c not in cols])
    return dict(mapping=mapping,keys=order[:1],metrics=[c for c in metrics if c not in order[:1]])


def compare(a,b,mapping,keys,metrics,top=8):
    if not isinstance(mapping,dict) or not mapping or any(c not in a.columns or d not in b.columns for c,d in mapping.items()):
        raise ValueError("Map at least one valid column pair.")
    if len(set(mapping.values()))!=len(mapping):
        raise ValueError("Each current column may only be mapped once.")
    for cols in (keys,metrics):
        if not isinstance(cols,list) or not all(isinstance(c,str) and c in mapping for c in cols) or len(set(cols))!=len(cols):
            raise ValueError("Column selection must contain unique mapped names.")
    if not keys or set(keys)&set(metrics) or type(top) is not int or not 1<=top<=50:
        raise ValueError("Choose a key, separate metrics, and a Top-N between 1 and 50.")
    problems=[]
    def index(table,cols,side):
        ix=defaultdict(list)
        for pos,row in table.rows:
            k=tuple(row[c] for c in cols)
            if any(not part.strip() for part in k):
                problems.append(dict(side=side,reason="Blank key",key=list(k),rows=[pos]))
            else:
                ix[k].append((pos,row))
        for k,group in ix.items():
            if len(group)>1:
                problems.append(dict(side=side,reason="Duplicate key",key=list(k),rows=[p for p,_ in group]))
        return ix
    left=index(a,keys,"Baseline")
    right=index(b,[mapping[c] for c in keys],"Current")
    counts=dict(added=0,removed=0,modified=0,unchanged=0)
    detail=[]
    contributions={m:[] for m in metrics}
    invalid=defaultdict(int)
    fields=[c for c in mapping if c not in keys]
    with localcontext() as ctx:
        ctx.prec=100
        for k in sorted(left.keys()|right.keys()):
            old,new=left.get(k,[]),right.get(k,[])
            if len(old)>1 or len(new)>1:
                continue
            status="Added" if not old else "Removed" if not new else "Modified"
            changed=False
            for col in fields or ([None] if status!="Modified" else []):
                x=old[0][1][col] if old and col else None
                y=new[0][1][mapping[col]] if new and col else None
                if status=="Modified" and x==y:
                    continue
                if col in metrics:
                    v,w=number(x),number(y)
                if status=="Modified" and col in metrics and v is not None and v==w:
                    continue
                delta=rate=None
                if col in metrics:
                    if not old:
                        v=Decimal(0)
                    if not new:
                        w=Decimal(0)
                    if v is not None and w is not None:
                        delta=w-v
                        if old and new and v:
                            rate=(delta/abs(v)*100).quantize(Decimal(".0001"))
                        if delta:
                            contributions[col].append((k,delta))
                    else:
                        invalid[col]+=1
                detail.append(dict(status=status,key=list(k),column=col,old=x,new=y,delta=plain(delta),
                                   absolute=plain(abs(delta)) if delta is not None else None,rate=plain(rate)))
                changed=True
            counts[status.lower() if changed or status!="Modified" else "unchanged"]+=1
        rankings={}
        for col,items in contributions.items():
            total=sum((abs(n) for _,n in items),Decimal(0))
            ordered=sorted(items,key=lambda item:(-abs(item[1]),item[0]))
            rankings[col]=dict(total=plain(total),net=plain(sum((n for _,n in items),Decimal(0))),
                               excluded=invalid[col],entries=[dict(key=list(k),delta=plain(n),share=plain(
                                   (abs(n)/total*100).quantize(Decimal(".0001")))) for k,n in ordered[:top]])
    return dict(baseline=a.info(),current=b.info(),keys=keys,mapping=mapping,metrics=metrics,counts=counts,
                excluded=problems,detail=detail,rankings=rankings,top=top,
                timestamp=datetime.now(timezone.utc).isoformat(timespec="seconds"))

def inspect_sheets(raw):
    if not raw or len(raw) > MAX_BYTES:
        raise ValueError("Each workbook must be nonempty and at most 8 MiB.")
    try:
        book = open_workbook(raw)
        try:
            return [sheet.title for sheet in book.worksheets]
        finally:
            book.close()
    except ImportError as exc:
        raise ValueError("Install the optional Excel extra.") from exc
    except Exception as exc:
        raise ValueError("Unreadable or oversized workbook.") from exc
