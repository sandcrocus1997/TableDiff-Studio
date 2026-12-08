"""Self-contained reports and spreadsheet-safe flat exports."""
import csv
from html import escape
import io
import json

from .engine import number

HEAD = ["Status","Key","Field","Baseline","Current","Delta","Absolute delta","Change (%)"]


def rows(result):
    for r in result["detail"]:
        yield [r["status"],json.dumps(r["key"],ensure_ascii=False),r["column"],r["old"],r["new"],
               r["delta"],r["absolute"],r["rate"]]


def safe_csv(value):
    if value is None:
        return ""
    if value.lstrip().startswith(("=","+","-","@")) and number(value) is None:
        return "'"+value
    return value


def csv_bytes(result):
    data=io.StringIO(newline="")
    writer=csv.writer(data)
    writer.writerow(HEAD)
    writer.writerows([safe_csv(v) for v in row] for row in rows(result))
    return data.getvalue().encode("utf-8-sig")


def excel_bytes(result):
    try:
        from openpyxl import Workbook
        from openpyxl.comments import Comment
        from openpyxl.styles import Font, PatternFill
    except ImportError as exc:
        raise ValueError("Excel export needs openpyxl. Use CSV instead.") from exc
    wb=Workbook()
    ws=wb.active
    ws.title="Differences"
    ws.append(HEAD)
    colors={"Added":"DDF2E7","Removed":"FCE3DE","Modified":"FFF0CB"}
    fills={k:PatternFill("solid",fgColor=v) for k,v in colors.items()}
    for pos,row in enumerate(rows(result),2):
        for i,v in enumerate(row,1):
            cell=ws.cell(pos,i)
            if v is not None:
                cell.value=v
                cell.data_type="s"
            cell.fill=fills[row[0]]
        ws.cell(pos,5).comment=Comment(f"{row[0]} | Before: {row[3]} | After: {row[4]}","TableDiff Studio")
    ws.auto_filter.ref=ws.dimensions
    ws.freeze_panes="C2"
    for col,width in zip("ABCDEFGH",(14,32,24,24,24,18,18,18)):
        ws.column_dimensions[col].width=width
    warnings=wb.create_sheet("Key issues")
    warnings.append(["Side","Reason","Key","Source rows"])
    for issue in result["excluded"]:
        warnings.append([issue["side"],issue["reason"],json.dumps(issue["key"],ensure_ascii=False),
                         ", ".join(map(str,issue["rows"]))])
    evidence=wb.create_sheet("Audit")
    for side in ("baseline","current"):
        evidence.append([side,result[side]["name"],result[side]["sheet"],result[side]["sha256"]])
        for cell in evidence[evidence.max_row]:
            if cell.value is not None:
                cell.data_type="s"
    evidence.append(["UTC",result["timestamp"]])
    evidence.append(["Keys",json.dumps(result["keys"],ensure_ascii=False)])
    for cell in ws[1]:
        cell.font=Font(bold=True,color="FFFFFF")
        cell.fill=PatternFill("solid",fgColor="29374B")
    buf=io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def bar_svg(result,metric,limit=None):
    entries=result["rankings"].get(metric,{}).get("entries",[])
    entries=entries[:limit] if limit is not None else entries
    height=max(36, len(entries)*41)
    parts=[f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 400 {height}" role="img" aria-label="Absolute contribution by key">']
    for i,item in enumerate(entries):
        y=15+i*41
        label=" · ".join(item["key"])
        pct=float(item["share"])
        color="#4364db" if not item["delta"].startswith("-") else "#cf7649"
        parts.append(f'<g><title>{escape(label)} · {escape(item["delta"])} · {pct:.2f}%</title>'
                     f'<text x="0" y="{y}" font-size="13" fill="#263449">{escape(label[:33])}</text>'
                     f'<text x="397" y="{y}" text-anchor="end" font-size="12" fill="#394958">{pct:.1f}%</text>'
                     f'<rect x="0" y="{y+6}" width="398" height="7" rx="3" fill="#e8edf4"/>'
                     f'<rect x="0" y="{y+6}" width="{pct*3.98:.3f}" height="7" rx="3" fill="{color}"/></g>')
    if not entries:
        parts.append('<text x="0" y="20" fill="#536375" font-size="13">No measurable movement</text>')
    return "".join(parts)+"</svg>"


def printable(result,metric):
    e=lambda v:escape(str(v))
    count=result["counts"]
    cards="".join(f"<div><small>{k.title()}</small><b>{v:,}</b></div>" for k,v in count.items())
    sources="".join(f"<p><b>{s.title()}</b> {e(result[s]['name'])} · {result[s]['rows']} rows"
                    f" · {e(result[s]['sheet'] or result[s]['encoding'])}<br><code>{e(result[s]['sha256'])}</code></p>"
                    for s in ("baseline","current"))
    items=[]
    for r in result["detail"][:6]:
        def compact(v):
            return "—" if v is None else e(str(v)[:48])
        items.append("<tr>"+"".join("<td>"+compact(v)+"</td>" for v in
                     (r["status"]," / ".join(r["key"]),r["column"],r["old"],r["new"],r["delta"]))+"</tr>")
    rank=result["rankings"].get(metric,{})
    return f"""<!doctype html><html lang="en"><meta charset="utf-8"><title>TableDiff Studio · Audit report</title>
<style>@page{{size:A4;margin:12mm}}*{{box-sizing:border-box}}body{{font:13px/1.4 Arial,sans-serif;color:#1f2937;max-width:760px;margin:auto}}
h1{{font:36px Georgia;margin:12px 0}}h2{{font-size:17px}}.cards{{display:flex;gap:12px;border-block:1px solid #b5bfd0;padding:10px 0}}.cards div{{flex:1}}.cards b{{display:block;font-size:24px}}
svg{{width:100%;max-height:175px}}table{{border-collapse:collapse;width:100%;table-layout:fixed}}td,th{{padding:4px;border-bottom:1px solid #ddd;text-align:left;overflow:hidden;white-space:nowrap;text-overflow:ellipsis}}
code{{font-size:10px}}p{{overflow-wrap:anywhere}}@media print{{body{{font-size:10pt}}h2{{margin:10px 0 4px}}}}</style>
<body><small>TableDiff Studio</small><h1>Comparison audit</h1><p>{e(result['timestamp'])} · Keys: {e(', '.join(result['keys'])[:140])}</p>
<section class="cards">{cards}</section><h2>Contribution · {e((metric or 'No numeric metric')[:80])}</h2>
{bar_svg(result,metric,4)}<p>Top four by absolute movement. Denominator: {e(rank.get('total','—'))}.
Unquantified changes: {rank.get('excluded',0)}. Key warnings: {len(result['excluded'])}.</p>
<h2>Difference sample</h2><table><tr><th>Status</th><th>Key</th><th>Field</th><th>Baseline</th><th>Current</th><th>Delta</th></tr>
{''.join(items)}</table><p>Showing {len(items)} of {len(result['detail'])} difference records. Full detail is available in the spreadsheet exports.</p>
<h2>Source fingerprints · SHA-256</h2>{sources}</body></html>"""
