"""Builds a fictional monthly P&L, then applies an 'AI change round' where
every cell the AI touches is highlighted red and logged in a Change Log tab."""
import sys
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L

RED_FILL = PatternFill("solid", fgColor="FFC7CE")
RED_FONT = Font(color="9C0006", bold=False, name="Calibri", size=11)
HDR_FILL = PatternFill("solid", fgColor="1F3864")
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FONT = Font(color="0000FF", name="Calibri", size=11)
BOLD = Font(bold=True, name="Calibri", size=11)
THIN = Side(style="thin", color="808080")
NUM = '#,##0;(#,##0);"-"'
PCT = '0.0%'

def build(after: bool):
    wb = Workbook()
    a = wb.active; a.title = "Assumptions"
    changed = []  # (sheet, cell)

    a["A1"] = "Café Andino S.A.S. (fictional company) - FY2026 P&L assumptions"; a["A1"].font = Font(bold=True, size=14)
    a["A2"] = "Blue = input. All figures in USD. Sample data for portfolio purposes only."; a["A2"].font = Font(italic=True, color="666666")
    rows = [
        (4, "Coffee beans wholesale - Jan revenue", 185000, NUM),
        (5, "Retail stores - Jan revenue", 142000, NUM),
        (6, "E-commerce - Jan revenue", 58000, NUM),
        (8, "Monthly growth - wholesale", 0.012, PCT),
        (9, "Monthly growth - retail", 0.008, PCT),
        (10, "Monthly growth - e-commerce", 0.03, PCT),
        (12, "Price increase", 0.04 if after else 0.0, PCT),
        (13, "Price increase starts in month #", 7, "0"),
        (15, "COGS % - wholesale", 0.58, PCT),
        (16, "COGS % - retail", 0.42, PCT),
        (17, "COGS % - e-commerce", 0.47, PCT),
        (18, "Freight % of revenue", 0.065 if after else 0.05, PCT),
        (20, "Payroll per month", 96000, NUM),
        (21, "Rent per month", 28500, NUM),
        (22, "Marketing % of revenue", 0.045, PCT),
        (23, "Utilities per month", 6200, NUM),
        (24, "Software subscriptions per month", 3400 if after else 0, NUM),
        (26, "Depreciation & amortization per month", 9800, NUM),
        (27, "Interest expense per month", 4100, NUM),
        (28, "Income tax rate", 0.35, PCT),
    ]
    for r, label, v, fmt in rows:
        a.cell(r, 1, label); c = a.cell(r, 2, v); c.number_format = fmt; c.font = INPUT_FONT
    for r, t in [(3, "Revenue"), (7, "Growth"), (11, "Pricing"), (14, "Cost of sales"), (19, "Operating expenses"), (25, "Below EBITDA")]:
        a.cell(r, 1, t).font = BOLD
    a.column_dimensions["A"].width = 40; a.column_dimensions["B"].width = 14
    if after:
        changed += [("Assumptions", "B12"), ("Assumptions", "B18"), ("Assumptions", "B24")]

    p = wb.create_sheet("Monthly P&L")
    p["A1"] = "Café Andino S.A.S. (fictional) - Monthly P&L FY2026 (USD)"; p["A1"].font = Font(bold=True, size=14)
    p["A2"] = "Sample data. Formulas only on this sheet; every input lives in Assumptions."; p["A2"].font = Font(italic=True, color="666666")
    months = 12; first = 3  # column C
    last = first + months - 1; fy = last + 1
    p.cell(3, 1, "Month #").font = Font(color="808080", size=9)
    p.cell(4, 1, "USD").font = Font(bold=True, color="FFFFFF")
    for i in range(months):
        c = p.cell(3, first + i, i + 1); c.font = Font(color="808080", size=9); c.alignment = Alignment(horizontal="right")
        h = p.cell(4, first + i, date(2026, i + 1, 1)); h.number_format = "mmm-yy"
    p.cell(4, fy, "FY2026")
    for col in range(1, fy + 1):
        c = p.cell(4, col); c.fill = HDR_FILL; c.font = Font(bold=True, color="FFFFFF"); c.alignment = Alignment(horizontal="center" if col > 2 else "left")
    A = "Assumptions!"
    R = {}
    layout = [
        ("Revenue", None, "sec"),
        ("Coffee beans wholesale", lambda c: f"={A}$B$4*(1+{A}$B$8)^({c}$3-1)*(1+IF({c}$3>={A}$B$13,{A}$B$12,0))", "line"),
        ("Retail stores", lambda c: f"={A}$B$5*(1+{A}$B$9)^({c}$3-1)*(1+IF({c}$3>={A}$B$13,{A}$B$12,0))", "line"),
        ("E-commerce", lambda c: f"={A}$B$6*(1+{A}$B$10)^({c}$3-1)*(1+IF({c}$3>={A}$B$13,{A}$B$12,0))", "line"),
        ("Total revenue", lambda c: f"=SUM({c}{{Coffee beans wholesale}}:{c}{{E-commerce}})", "total"),
        (None, None, "blank"),
        ("Cost of sales", None, "sec"),
        ("COGS - wholesale", lambda c: f"=-{c}{{Coffee beans wholesale}}*{A}$B$15", "line"),
        ("COGS - retail", lambda c: f"=-{c}{{Retail stores}}*{A}$B$16", "line"),
        ("COGS - e-commerce", lambda c: f"=-{c}{{E-commerce}}*{A}$B$17", "line"),
        ("Freight", lambda c: f"=-{c}{{Total revenue}}*{A}$B$18", "line"),
        ("Total cost of sales", lambda c: f"=SUM({c}{{COGS - wholesale}}:{c}{{Freight}})", "total"),
        ("Gross profit", lambda c: f"={c}{{Total revenue}}+{c}{{Total cost of sales}}", "total"),
        ("Gross margin %", lambda c: f"=IFERROR({c}{{Gross profit}}/{c}{{Total revenue}},0)", "pct"),
        (None, None, "blank"),
        ("Operating expenses", None, "sec"),
        ("Payroll", lambda c: f"=-{A}$B$20", "line"),
        ("Rent", lambda c: f"=-{A}$B$21", "line"),
        ("Marketing", lambda c: f"=-{c}{{Total revenue}}*{A}$B$22", "line"),
        ("Utilities", lambda c: f"=-{A}$B$23", "line"),
    ]
    if after:
        layout.append(("Software subscriptions", lambda c: f"=-{A}$B$24", "line"))
    last_opex = "Software subscriptions" if after else "Utilities"
    layout += [
        ("Total operating expenses", lambda c: f"=SUM({c}{{Payroll}}:{c}{{%s}})" % last_opex, "total"),
        (None, None, "blank"),
        ("EBITDA", lambda c: f"={c}{{Gross profit}}+{c}{{Total operating expenses}}", "total"),
        ("EBITDA margin %", lambda c: f"=IFERROR({c}{{EBITDA}}/{c}{{Total revenue}},0)", "pct"),
        ("Depreciation & amortization", lambda c: f"=-{A}$B$26", "line"),
        ("EBIT", lambda c: f"={c}{{EBITDA}}+{c}{{Depreciation & amortization}}", "total"),
        ("Interest expense", lambda c: f"=-{A}$B$27", "line"),
        ("Profit before tax", lambda c: f"={c}{{EBIT}}+{c}{{Interest expense}}", "total"),
        ("Income tax", lambda c: f"=-MAX(0,{c}{{Profit before tax}})*{A}$B$28", "line"),
        ("Net income", lambda c: f"={c}{{Profit before tax}}+{c}{{Income tax}}", "grand"),
        ("Net margin %", lambda c: f"=IFERROR({c}{{Net income}}/{c}{{Total revenue}},0)", "pct"),
    ]
    r = 5
    for label, _, kind in layout:
        if label: R[label] = r
        r += 1
    r = 5
    for label, f, kind in layout:
        if kind == "blank":
            r += 1; continue
        lc = p.cell(r, 1, label)
        if kind == "sec":
            lc.font = BOLD
            for col in range(1, fy + 1): p.cell(r, col).fill = SUB_FILL
            r += 1; continue
        if kind in ("total", "grand"): lc.font = BOLD
        if kind == "line": lc.alignment = Alignment(indent=1)
        for col in range(first, fy + 1):
            cl = L(col)
            if col == fy:
                if kind == "pct":
                    num = {"Gross margin %": "Gross profit", "EBITDA margin %": "EBITDA", "Net margin %": "Net income"}[label]
                    formula = f"=IFERROR({cl}{R[num]}/{cl}{R['Total revenue']},0)"
                else:
                    formula = f"=SUM({L(first)}{r}:{L(last)}{r})"
            else:
                formula = f(cl)
                for k, v in R.items():
                    formula = formula.replace("{" + k + "}", str(v))
            c = p.cell(r, col, formula)
            c.number_format = PCT if kind == "pct" else NUM
            if kind in ("total", "grand"):
                c.font = BOLD; c.border = Border(top=THIN)
            if kind == "grand":
                c.border = Border(top=THIN, bottom=Side(style="double"))
            if kind == "pct": c.font = Font(italic=True, color="595959")
        if col == fy: p.cell(r, fy).fill = PatternFill("solid", fgColor="F2F2F2") if kind != "pct" else PatternFill()
        r += 1
    p.column_dimensions["A"].width = 30; p.column_dimensions["B"].width = 2
    for col in range(first, fy + 1): p.column_dimensions[L(col)].width = 11.5
    p.freeze_panes = "C5"
    if after:
        sw = R["Software subscriptions"]; to = R["Total operating expenses"]
        for col in range(first, fy + 1):
            changed.append(("Monthly P&L", f"{L(col)}{sw}"))
            changed.append(("Monthly P&L", f"{L(col)}{to}"))
        changed.append(("Monthly P&L", f"A{sw}"))
    # The tip: highlight every cell the AI changed
    for sh, ref in changed:
        c = wb[sh][ref]; c.fill = RED_FILL
        c.font = Font(color="9C0006", bold=c.font.bold, italic=c.font.italic, name="Calibri", size=11)
    return wb, R, changed

if __name__ == "__main__":
    out = sys.argv[1]
    wb, R, changed = build(after=out.endswith("after.xlsx") or "--after" in sys.argv)
    wb.save(out)
    print(R["Net income"], R.get("Software subscriptions"), R["Total operating expenses"], len(changed))
