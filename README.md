# Excel + AI: the red-cell review rule

A sample monthly P&L in Excel that shows one simple habit for working with an AI assistant in spreadsheets:

> "Whenever you change a cell, highlight it red and log it in the Change Log tab: cell, before, after and why."

Every cell the AI edits turns red and gets a line in the log. I clear the red, and set **Reviewed = Yes**, only once I can explain the change.

![Preview](preview.png)

## What's in the file

| Tab | What it shows |
|---|---|
| How to use | The rule and the review steps |
| Assumptions | Every input (blue). Three of them were changed by the AI and are red |
| Change Log | Cell, before, after and reason for each AI edit, an "open changes to review" counter, and a before/after impact check |
| Monthly P&L | Jan–Dec 2026 + FY total, formulas only. The new row and the extended SUM are red |

## The scenario

Three requests in plain English:

1. Raise prices 4% from July.
2. Freight goes from 5.0% to 6.5% of revenue (new carrier quote).
3. Add the new software subscriptions (3,400 per month).

Result in the impact check: FY revenue **+2.1%**, FY net income **−29%**. The white cells (Marketing, EBITDA, Net income) moved too, without being highlighted. That's why the log and the impact check matter.

## Files

- `AI-Change-Log-PnL.xlsx`: the workbook (opens in Excel, all formulas live)
- `preview.png`: screenshot
- `src/`: Python (openpyxl) scripts that generate the workbook and the preview

## Disclaimer

Café Andino S.A.S. is a fictional company. All figures are sample data made up for portfolio purposes.

---
Carlos Patiño · Business Administration · Operations, KPIs, Excel, Power BI, SAP S/4HANA
