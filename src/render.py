"""Renders the recalculated workbook as a spreadsheet-style screenshot (HTML)."""
import sys, html
from openpyxl import load_workbook
src, src_fmt, out = sys.argv[1], sys.argv[2], sys.argv[3]
wbv = load_workbook(src, data_only=True)    # values (recalculated by LibreOffice)
wbf = load_workbook(src_fmt)                # formulas + fills
pv, pf = wbv["Monthly P&L"], wbf["Monthly P&L"]
cols = ["A", "H", "I", "J", "N", "O"]
def fmt(v, nf):
    if v is None: return ""
    if hasattr(v, "strftime"): return v.strftime("%b-%y")
    if isinstance(v, (int, float)):
        if "%" in nf: return f"{v*100:.1f}%"
        if abs(v) < 0.5: return "-"
        s = f"{abs(v):,.0f}"; return f"({s})" if v < 0 else s
    return html.escape(str(v))
rows_html = ""
for r in range(4, 36):
    tds = f"<td class='rn'>{r}</td>"
    for c in cols:
        cv, cf = pv[f"{c}{r}"], pf[f"{c}{r}"]
        cls = []
        fill = cf.fill.fgColor.rgb if cf.fill and cf.fill.fill_type == "solid" else None
        style = ""
        if fill and fill.endswith("FFC7CE"): cls.append("red")
        elif fill and fill.endswith("1F3864"): cls.append("hdr")
        elif fill and fill.endswith("D9E1F2"): cls.append("sec")
        elif fill and fill.endswith("F2F2F2"): cls.append("fy")
        if cf.font and cf.font.bold: cls.append("b")
        if cf.font and cf.font.italic: cls.append("i")
        if cf.border and cf.border.top and cf.border.top.style: cls.append("bt")
        if cf.border and cf.border.bottom and cf.border.bottom.style == "double": cls.append("bb")
        if c == "A":
            cls.append("lbl")
            if cf.alignment and cf.alignment.indent: style = "padding-left:18px"
        if c == "I" and r == 25: cls.append("sel")
        tds += f"<td class='{' '.join(cls)}' style='{style}'>{fmt(cv.value, cf.number_format)}</td>"
    rows_html += f"<tr>{tds}</tr>"
cl = wbv["Change Log"]
log = ""
for r in range(8, 13):
    v = [cl.cell(r, j).value for j in range(1, 9)]
    log += (f"<tr><td class='rn'>{r}</td><td>{v[0]}</td><td>{v[1]}</td><td class='ref'>{html.escape(v[2])}</td>"
            f"<td>{html.escape(v[3])}</td><td class='mono'>{html.escape(str(v[4]))}</td><td class='mono'>{html.escape(str(v[5]))}</td><td class='pend'>Pending</td></tr>")
ni_b, ni_a = cl["E21"].value, cl["F21"].value
rev_pct = cl["H17"].value
ni_pct = cl["H21"].value
page = f"""<!doctype html><html><head><meta charset='utf-8'><style>
*{{box-sizing:border-box;margin:0;padding:0}}
body{{width:1080px;height:1350px;background:#F3F2EF;font-family:Inter,Arial,sans-serif;color:#1a1a1a;padding:34px 40px}}
h1{{font-size:44px;font-weight:800;letter-spacing:-.5px;line-height:1.1}}
h1 span{{background:#FFC7CE;color:#9C0006;padding:0 10px;border-radius:6px}}
.sub{{font-size:21px;color:#555;margin:12px 0 24px}}
.win{{background:#fff;border:1px solid #c8c8c8;border-radius:10px;overflow:hidden;box-shadow:0 2px 10px rgba(0,0,0,.08);margin-bottom:16px}}
.fx{{display:flex;align-items:center;border-bottom:1px solid #d4d4d4;font-family:Carlito,Calibri,Arial;font-size:15px;height:32px;background:#fafafa}}
.fx .nb{{width:80px;border-right:1px solid #d4d4d4;padding:0 10px;height:100%;display:flex;align-items:center}}
.fx .f{{padding:0 10px;color:#333}} .fx .f b{{color:#888;font-style:italic;margin-right:12px;font-weight:400}}
table{{border-collapse:collapse;font-family:Carlito,Calibri,Arial;font-size:15px;width:100%;table-layout:fixed}}
td{{border:1px solid #e3e3e3;height:23px;padding:0 6px;text-align:right;white-space:nowrap;overflow:hidden}}
th{{background:#efefef;border:1px solid #d4d4d4;font-weight:400;color:#444;height:22px;font-size:13px}}
td.rn{{background:#efefef;color:#555;text-align:center;font-size:12px;border-color:#d4d4d4}}
td.lbl{{text-align:left}}
td.hdr{{background:#1F3864;color:#fff;font-weight:700;text-align:center}} td.hdr.lbl{{text-align:left}}
td.sec{{background:#D9E1F2;font-weight:700}} td.fy{{background:#F2F2F2}}
td.red{{background:#FFC7CE;color:#9C0006}}
td.b{{font-weight:700}} td.i{{font-style:italic;color:#595959}}
td.bt{{border-top:1px solid #808080}} td.bb{{border-bottom:3px double #808080}}
td.sel{{outline:2px solid #107C41;outline-offset:-2px}}
.tabs{{display:flex;gap:2px;background:#efefef;border-top:1px solid #d4d4d4;font-family:Carlito,Calibri,Arial;font-size:14px;padding:0 10px}}
.tabs div{{padding:5px 14px;color:#444}} .tabs .on{{background:#fff;color:#107C41;font-weight:700;border-bottom:3px solid #107C41}}
.log td{{text-align:left;font-size:14px;height:27px}} .log td.ref{{color:#9C0006;font-weight:700}}
.log td.mono{{font-family:Consolas,'DejaVu Sans Mono',monospace;font-size:12.5px}}
.log td.pend{{background:#FFC7CE;color:#9C0006;text-align:center}}
.log tr.h td{{background:#1F3864;color:#fff;font-weight:700}}
.logtop{{display:flex;justify-content:space-between;align-items:center;padding:8px 12px;font-family:Carlito,Calibri,Arial;font-size:16px}}
.logtop .cnt{{background:#FFC7CE;color:#9C0006;font-weight:700;padding:2px 10px;border-radius:4px}}
.foot{{display:flex;justify-content:space-between;align-items:flex-end}}
.impact{{font-size:19px;line-height:1.35}} .impact b{{color:#9C0006}}
.src{{font-size:13px;color:#777;text-align:right}}
</style></head><body>
<h1>Every cell the AI changes <span>turns red.</span></h1>
<div class='sub'>Then I review each one, and only then clear the highlight.</div>
<div class='win'>
<div class='fx'><div class='nb'>I25</div><div class='f'><b>fx</b>=-Assumptions!$B$24</div></div>
<table><colgroup><col style='width:38px'><col style='width:270px'><col><col><col><col><col></colgroup>
<tr><th></th>{''.join(f'<th>{c}</th>' for c in cols)}</tr>{rows_html}</table>
<div class='tabs'><div>How to use</div><div>Assumptions</div><div>Change Log</div><div class='on'>Monthly P&amp;L</div></div>
</div>
<div class='win log'>
<div class='logtop'><b>Change Log tab: what the AI touched, before → after</b><span>Open changes to review: <span class='cnt'>5</span></span></div>
<table><colgroup><col style='width:38px'><col style='width:30px'><col style='width:112px'><col style='width:96px'><col style='width:248px'><col style='width:150px'><col style='width:170px'><col style='width:96px'></colgroup>
<tr class='h'><td class='rn'>7</td><td>#</td><td>Sheet</td><td>Cell</td><td>What changed</td><td>Before</td><td>After</td><td>Reviewed?</td></tr>
{log}</table>
<div class='tabs'><div>How to use</div><div>Assumptions</div><div class='on'>Change Log</div><div>Monthly P&amp;L</div></div>
</div>
<div class='foot'><div class='impact'>Prices +4% from July → FY revenue <b>+{rev_pct*100:.1f}%</b>.<br>FY net income <b>{ni_pct*100:.0f}%</b>. Freight and new costs ate it.</div>
<div class='src'>Fictional company, sample data.<br>Excel file built with Claude (.xlsx)</div></div>
</body></html>"""
open(out, "w").write(page)
