"""Final workbook = 'after' version + Change Log tab + How-to tab."""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from gen_xlsx import build, RED_FILL, HDR_FILL, BOLD, NUM, PCT
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation

before_calc, out = sys.argv[1], sys.argv[2]
_, Rb, _ = build(after=False)
wb, R, changed = build(after=True)
bv = load_workbook(before_calc, data_only=True)["Monthly P&L"]

cl = wb.create_sheet("Change Log", 1)
cl["A1"] = "AI Change Log - every cell the AI edits is highlighted red and listed here"; cl["A1"].font = Font(bold=True, size=14)
cl["A2"] = 'Rule saved in the AI assistant\'s memory: "Whenever you change a cell, highlight it red and log it here: cell, before, after and why."'
cl["A2"].font = Font(italic=True, color="666666")
cl["A3"] = "I clear the red fill and mark Reviewed = Yes only after I can explain the change."; cl["A3"].font = Font(italic=True, color="666666")
cl["G5"] = "Open changes to review:"; cl["G5"].font = BOLD; cl["G5"].alignment = Alignment(horizontal="right")
cl["H5"] = '=COUNTIF(H8:H20,"Pending")'; cl["H5"].font = Font(bold=True, color="9C0006", size=12); cl["H5"].fill = RED_FILL
cl["H5"].alignment = Alignment(horizontal="center")
hdr = ["#", "Sheet", "Cell / range", "What changed", "Before", "After", "Why (request)", "Reviewed?"]
for i, h in enumerate(hdr, 1):
    c = cl.cell(7, i, h); c.fill = HDR_FILL; c.font = Font(bold=True, color="FFFFFF")
sw, to, pay = R["Software subscriptions"], R["Total operating expenses"], R["Payroll"]
rows = [
    ("Assumptions", "B12", "Price increase", "0.0%", "4.0%", "+4% list-price increase from July (month 7)"),
    ("Assumptions", "B18", "Freight % of revenue", "5.0%", "6.5%", "New carrier quote raised freight cost"),
    ("Assumptions", "B24", "Software subscriptions / month", "0", "3,400", "New ERP + CRM subscriptions start in January"),
    ("Monthly P&L", f"A{sw}:O{sw}", "New row: Software subscriptions", "(row did not exist)", "=-Assumptions!$B$24", "Bring the new cost into the P&L"),
    ("Monthly P&L", f"C{to}:O{to}", "Total operating expenses", f"=SUM(C{pay}:C{sw-1})", f"=SUM(C{pay}:C{sw})", "Extend the SUM so it includes the new row"),
]
for i, (sh, ref, what, b, a, why) in enumerate(rows, 1):
    r = 7 + i
    vals = [i, sh, ref, what, b, a, why, "Pending"]
    for j, v in enumerate(vals, 1):
        c = cl.cell(r, j, v); c.alignment = Alignment(vertical="top", wrap_text=j in (4, 7))
        if isinstance(v, str) and v.startswith("="):
            c.value = "'" + v if False else v
            c.data_type = "s"  # keep the formula as text, it is documentation
    cl.cell(r, 3).font = Font(bold=True, color="9C0006")
dv = DataValidation(type="list", formula1='"Pending,Yes"', allow_blank=False); cl.add_data_validation(dv); dv.add("H8:H20")
cl.conditional_formatting.add("H8:H20", CellIsRule(operator="equal", formula=['"Pending"'], fill=RED_FILL, font=Font(color="9C0006")))
cl.conditional_formatting.add("H8:H20", CellIsRule(operator="equal", formula=['"Yes"'], fill=PatternFill("solid", fgColor="C6EFCE"), font=Font(color="006100")))

r0 = 15
cl.cell(r0, 1, "Impact check (FY2026)").font = Font(bold=True, size=12)
for j, h in enumerate(["", "Line", "", "", "Before", "After", "Change", "Change %"], 1):
    if h:
        c = cl.cell(r0 + 1, j, h); c.fill = HDR_FILL; c.font = Font(bold=True, color="FFFFFF")
for k, line in enumerate(["Total revenue", "Gross profit", "Total operating expenses", "EBITDA", "Net income"]):
    r = r0 + 2 + k
    cl.cell(r, 2, line).font = BOLD if line == "Net income" else Font()
    b = cl.cell(r, 5, round(bv[f"O{Rb[line]}"].value)); b.number_format = NUM
    a = cl.cell(r, 6, f"='Monthly P&L'!O{R[line]}"); a.number_format = NUM
    d = cl.cell(r, 7, f"=F{r}-E{r}"); d.number_format = NUM
    p = cl.cell(r, 8, f"=IFERROR(G{r}/ABS(E{r}),0)"); p.number_format = '+0.0%;-0.0%'
cl.cell(r0 + 8, 2, "Before = snapshot of the model before the AI edits. After = live link to the model.").font = Font(italic=True, color="666666")
for col, w in zip("ABCDEFGH", [4, 14, 14, 30, 18, 22, 42, 12]):
    cl.column_dimensions[col].width = w

hw = wb.create_sheet("How to use", 0)
lines = [
    ("AI-assisted Excel: the red-cell review rule", Font(bold=True, size=14)),
    ("Sample portfolio file. Café Andino S.A.S. is a fictional company and every number is made up.", Font(italic=True, color="666666")),
    ("", None),
    ("1. Save one rule in your AI assistant's memory or instructions:", BOLD),
    ('   "Whenever you change a cell, highlight it red and log it in the Change Log tab: cell, before, after and why."', None),
    ("2. Ask for the change in plain language (here: +4% price from July, freight to 6.5%, add software subscriptions).", None),
    ("3. Open Change Log. 'Open changes to review' tells you how many edits you have not checked yet.", None),
    ("4. Go to each red cell, read the formula, and clear the red only when you can explain it. Then set Reviewed = Yes.", None),
    ("5. Read the Impact check before sending anything: price went up, yet FY net income went down. That is the conversation to have.", None),
    ("", None),
    ("Red cells = what the AI typed. Downstream cells (Marketing, EBITDA, Net income) recalculated on their own and stay white,", None),
    ("which is exactly why the log and the impact check matter.", None),
    ("", None),
    ("Tabs: Assumptions (blue = inputs) | Change Log | Monthly P&L (formulas only)", None),
]
for i, (t, f) in enumerate(lines, 1):
    c = hw.cell(i, 1, t)
    if f: c.font = f
hw.column_dimensions["A"].width = 120
wb.active = wb.sheetnames.index("Monthly P&L")
for ws in wb.worksheets: ws.sheet_view.tabSelected = ws.title == "Monthly P&L"
wb.save(out)
print("saved", out)
