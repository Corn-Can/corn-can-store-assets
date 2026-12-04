"""Couples Budget & Shared Expense Tracker (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.styles import Alignment
from common import *

OUT = sys.argv[1]
D = dt.date
NC, NT = 25, 1500
MONEY = '"$"#,##0.00'
wb = Workbook()
hw = wb.active; hw.title = "How to Use"
howto(hw, "Couples Budget & Shared Expense Tracker – How to Use", [
    "## What this file does",
    "Track shared household spending as a couple (or two roommates), set a monthly budget per category, and see each month who paid what, each person's fair share and exactly who owes whom to settle up. Shares can be split 50/50, in proportion to income, or by a custom percentage.",
    "Light-yellow cells are for your input. White cells contain formulas – please don't type over them.",
    "## 1. Settings",
    "Enter both names and each person's monthly take-home income. Choose a split method: 50/50, Income-based (each pays in proportion to income) or Custom % (type Partner 1's percentage). The resulting split shows in B11:B12.",
    "List your spending categories with a monthly budget for each (up to 25). Categories feed the drop-down in Transactions.",
    "## 2. Transactions",
    "Log every shared or household purchase: date, description, category, amount and who paid. Choose a split type:",
    "• Shared – split using the split method in Settings.   • Payer only – a personal expense of the person who paid (nothing to settle).   • For partner – the payer covered something that belongs entirely to the other person.",
    "If you leave Split blank it is treated as Shared. Each person's share and what each person paid calculate automatically.",
    "## 3. Monthly Summary",
    "Type any date in the month you want (e.g. 1/1/2027) in B4. You'll see spending vs budget per category, remaining budget, % used (with red / amber highlights), each person's paid vs fair share, and a one-line settle-up result such as \"Sam owes Alex $42.50\".",
    "## 4. Yearly Overview",
    "Enter the year in B4 to see total spending, what each person paid, their fair shares and the monthly settle-up balance for all 12 months, plus year totals.",
    "## Tips",
    "Sample data is for demonstration – select the yellow cells and press Delete to clear them. Don't delete whole rows, or formulas may break.",
    "Capacity: 25 categories and 1,500 transactions. Currency format is $; change the cell format if you use another currency.",
    "This is a budgeting and record-keeping tool, not financial advice.",
    "Works in Microsoft Excel 2010+ (Windows/Mac), Excel for the web, Google Sheets and LibreOffice Calc.",
    "Made by Corn_Can. For personal use – please don't resell or share the file.",
])

# Settings
st = wb.create_sheet("Settings")
title(st, "Settings", "Names, income, split method and category budgets.")
rows = [("Partner 1 name", "Alex", None), ("Partner 2 name", "Sam", None),
        ("Partner 1 monthly take-home income", 4200, MONEY), ("Partner 2 monthly take-home income", 2800, MONEY),
        ("Split method", "Income-based", None), ("Custom % for Partner 1 (if Custom %)", 0.5, "0%")]
for i, (k, v, f) in enumerate(rows):
    a = st.cell(4 + i, 1, k); a.font = font(bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = st.cell(4 + i, 2, v); b.fill = INPUT_FILL; b.border = BORDER
    if f: b.number_format = f
dv = DataValidation(type="list", formula1='"50/50,Income-based,Custom %"', allow_blank=False)
st.add_data_validation(dv); dv.add("B8")
st["A11"] = '=B4&" share of Shared costs"'; st["A12"] = '=B5&" share of Shared costs"'
st["B11"] = '=IF(B8="50/50",0.5,IF(B8="Income-based",IF(N(B6)+N(B7)>0,N(B6)/(N(B6)+N(B7)),0.5),MIN(1,MAX(0,N(B9)))))'
st["B12"] = "=1-B11"
for r in (11, 12):
    st.cell(r, 1).font = font(bold=True); st.cell(r, 1).fill = CORN_FILL; st.cell(r, 1).border = BORDER
    st.cell(r, 2).number_format = "0.0%"; st.cell(r, 2).border = BORDER; st.cell(r, 2).font = font(bold=True)
header_row(st, 14, ["Category", "Monthly Budget"])
cats = [("Rent / Mortgage", 1800), ("Utilities", 220), ("Groceries", 650), ("Dining Out", 200), ("Transportation", 250),
        ("Household", 120), ("Subscriptions", 60), ("Pets", 80), ("Travel", 150), ("Gifts", 50)]
for i in range(NC):
    r = 15 + i
    v = cats[i] if i < len(cats) else (None, None)
    for j, x in enumerate(v):
        c = st.cell(r, j + 1, x); c.fill = INPUT_FILL; c.border = BORDER
    st.cell(r, 2).number_format = MONEY
C0, C1 = 15, 14 + NC
widths(st, {"A": 40, "B": 18})
P1, P2, S1 = "Settings!$B$4", "Settings!$B$5", "Settings!$B$11"

# Transactions
ts = wb.create_sheet("Transactions")
title(ts, "Transactions", "Log every household purchase. Shares calculate automatically.")
heads = ["Date", "Description", "Category", "Amount", "Paid By", "Split", "Month",
         "Partner 1 Share", "Partner 2 Share", "Partner 1 Paid", "Partner 2 Paid"]
header_row(ts, 4, heads)
ts["H4"] = '=Settings!B4&" Share"'; ts["I4"] = '=Settings!B5&" Share"'
ts["J4"] = '=Settings!B4&" Paid"'; ts["K4"] = '=Settings!B5&" Paid"'
sample = [(D(2027, 1, 1), "January rent", "Rent / Mortgage", 1800, "Alex", "Shared"),
          (D(2027, 1, 3), "Weekly groceries", "Groceries", 142.35, "Sam", "Shared"),
          (D(2027, 1, 5), "Electric bill", "Utilities", 96.20, "Sam", "Shared"),
          (D(2027, 1, 8), "Dinner out", "Dining Out", 64.00, "Alex", "Shared"),
          (D(2027, 1, 9), "Sam's phone case", "Household", 25.00, "Alex", "For partner"),
          (D(2027, 1, 12), "Alex's gym class", "Subscriptions", 30.00, "Alex", "Payer only")]
for i in range(NT):
    r = 5 + i
    v = sample[i] if i < len(sample) else (None,) * 6
    for j, x in enumerate(v):
        c = ts.cell(r, j + 1, x); c.fill = INPUT_FILL; c.border = BORDER
    ts.cell(r, 1).number_format = "mmm d, yyyy"; ts.cell(r, 4).number_format = MONEY
    f = {7: f'=IF(ISNUMBER(A{r}),DATE(YEAR(A{r}),MONTH(A{r}),1),"")',
         8: f'=IF(N(D{r})=0,"",IF(OR(F{r}="Shared",F{r}=""),D{r}*{S1},IF(F{r}="Payer only",IF(E{r}={P1},D{r},0),IF(F{r}="For partner",IF(E{r}={P1},0,D{r}),0))))',
         9: f'=IF(N(D{r})=0,"",D{r}-H{r})',
         10: f'=IF(N(D{r})=0,"",IF(E{r}={P1},D{r},0))',
         11: f'=IF(N(D{r})=0,"",IF(E{r}={P2},D{r},0))'}
    for col, fx in f.items():
        c = ts.cell(r, col, fx); c.border = BORDER
        c.number_format = "mmm yyyy" if col == 7 else MONEY
R0, RL = 5, 4 + NT
dv = DataValidation(type="list", formula1=f"Settings!$A${C0}:$A${C1}", allow_blank=True); ts.add_data_validation(dv); dv.add(f"C{R0}:C{RL}")
dv = DataValidation(type="list", formula1="Settings!$B$4:$B$5", allow_blank=True); ts.add_data_validation(dv); dv.add(f"E{R0}:E{RL}")
dv = DataValidation(type="list", formula1='"Shared,Payer only,For partner"', allow_blank=True); ts.add_data_validation(dv); dv.add(f"F{R0}:F{RL}")
widths(ts, {"A": 14, "B": 28, "C": 18, "D": 12, "E": 12, "F": 13, "G": 11, "H": 14, "I": 14, "J": 14, "K": 14})
ts.freeze_panes = "A5"; landscape(ts)
T = lambda col: f"Transactions!${col}${R0}:${col}${RL}"

# Monthly Summary
ms = wb.create_sheet("Monthly Summary")
title(ms, "Monthly Summary", "Spending vs budget and who owes whom for one month.")
ms["A4"] = "Month (any date in it)"; ms["A4"].font = font(bold=True); ms["A4"].fill = GREY_FILL; ms["A4"].border = BORDER
ms["B4"] = D(2027, 1, 1); ms["B4"].fill = INPUT_FILL; ms["B4"].number_format = "mmmm yyyy"; ms["B4"].border = BORDER
ms["C4"] = "=DATE(YEAR(B4),MONTH(B4),1)"; ms["C4"].number_format = "mmm d, yyyy"
ms["C4"].font = font(color="FFFFFF")
M = "$C$4"
# settle-up box
box = [("Total spending this month", f"=SUMIFS({T('D')},{T('G')},{M})"),
       ("=Settings!B4&\" paid\"", f"=SUMIFS({T('J')},{T('G')},{M})"),
       ("=Settings!B4&\" fair share\"", f"=SUMIFS({T('H')},{T('G')},{M})"),
       ("=Settings!B5&\" paid\"", f"=SUMIFS({T('K')},{T('G')},{M})"),
       ("=Settings!B5&\" fair share\"", f"=SUMIFS({T('I')},{T('G')},{M})"),
       ("=Settings!B4&\" balance (+ = is owed)\"", "=E6-E7")]
for i, (k, v) in enumerate(box):
    r = 5 + i
    a = ms.cell(r, 4, k); a.font = font(bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = ms.cell(r, 5, v); b.number_format = MONEY; b.border = BORDER
ms["D12"] = "Settle up"; ms["D12"].font = font(bold=True, color="FFFFFF"); ms["D12"].fill = HEAD_FILL
ms["E12"] = ('=IF(E10>0.005,Settings!B5&" owes "&Settings!B4&" "&TEXT(E10,"$#,##0.00"),'
             'IF(E10<-0.005,Settings!B4&" owes "&Settings!B5&" "&TEXT(-E10,"$#,##0.00"),"All square"))')
ms["E12"].font = font(bold=True, size=13, color=DARK); ms["E12"].fill = CORN_FILL
ms.merge_cells("E12:G12")
H0 = 15
header_row(ms, H0 - 1, ["Category", "Budget", "Spent", "Remaining", "% Used", "P1 Share", "P2 Share"])
ms.cell(H0 - 1, 6).value = '=Settings!B4&" Share"'; ms.cell(H0 - 1, 7).value = '=Settings!B5&" Share"'
for i in range(NC):
    r = H0 + i; sr = C0 + i
    f = [f'=IF(Settings!A{sr}="","",Settings!A{sr})',
         f'=IF(A{r}="","",N(Settings!B{sr}))',
         f'=IF(A{r}="","",SUMIFS({T("D")},{T("G")},{M},{T("C")},A{r}))',
         f'=IF(A{r}="","",B{r}-C{r})',
         f'=IF(OR(A{r}="",N(B{r})=0),"",C{r}/B{r})',
         f'=IF(A{r}="","",SUMIFS({T("H")},{T("G")},{M},{T("C")},A{r}))',
         f'=IF(A{r}="","",SUMIFS({T("I")},{T("G")},{M},{T("C")},A{r}))']
    for j, fx in enumerate(f):
        c = ms.cell(r, j + 1, fx); c.border = BORDER
        c.number_format = "0%" if j == 4 else MONEY
TR = H0 + NC
ms.cell(TR, 1, "Total").font = font(bold=True)
for j, col in enumerate("BCDFG"):
    c = ms[f"{col}{TR}"]; c.value = f"=SUM({col}{H0}:{col}{TR-1})"; c.number_format = MONEY; c.font = font(bold=True)
ms[f"E{TR}"] = f'=IF(B{TR}=0,"",C{TR}/B{TR})'; ms[f"E{TR}"].number_format = "0%"; ms[f"E{TR}"].font = font(bold=True)
for col in "ABCDEFG":
    ms[f"{col}{TR}"].fill = CORN_FILL; ms[f"{col}{TR}"].border = BORDER
ms[f"A{TR+1}"] = "Spending in categories not listed in Settings is included in the monthly total above but not in this table."
ms[f"A{TR+1}"].font = font(size=9, italic=True, color="6B7280")
rng = f"A{H0}:G{TR-1}"
ms.conditional_formatting.add(rng, FormulaRule(formula=[f'AND(ISNUMBER($E{H0}),$E{H0}>1)'], fill=RED_FILL))
ms.conditional_formatting.add(rng, FormulaRule(formula=[f'AND(ISNUMBER($E{H0}),$E{H0}>=0.9)'], fill=AMBER_FILL))
widths(ms, {"A": 24, "B": 13, "C": 13, "D": 30, "E": 14, "F": 14, "G": 14})
ms.freeze_panes = "A5"; landscape(ms)

# Yearly overview
yo = wb.create_sheet("Yearly Overview")
title(yo, "Yearly Overview", "Month-by-month totals and settle-up balances.")
yo["A4"] = "Year"; yo["A4"].font = font(bold=True); yo["A4"].fill = GREY_FILL; yo["A4"].border = BORDER
yo["B4"] = 2027; yo["B4"].fill = INPUT_FILL; yo["B4"].border = BORDER
header_row(yo, 6, ["Month", "Total Spent", "Budget", "P1 Paid", "P2 Paid", "P1 Share", "P2 Share", "P1 Balance", "Settle Up"])
yo["D6"] = '=Settings!B4&" Paid"'; yo["E6"] = '=Settings!B5&" Paid"'
yo["F6"] = '=Settings!B4&" Share"'; yo["G6"] = '=Settings!B5&" Share"'; yo["H6"] = '=Settings!B4&" Balance"'
for m in range(12):
    r = 7 + m
    yo.cell(r, 1, f"=DATE($B$4,{m+1},1)").number_format = "mmmm"
    f = [f"=SUMIFS({T('D')},{T('G')},A{r})", f"=SUM(Settings!$B${C0}:$B${C1})",
         f"=SUMIFS({T('J')},{T('G')},A{r})", f"=SUMIFS({T('K')},{T('G')},A{r})",
         f"=SUMIFS({T('H')},{T('G')},A{r})", f"=SUMIFS({T('I')},{T('G')},A{r})", f"=D{r}-F{r}",
         f'=IF(H{r}>0.005,Settings!$B$5&" → "&Settings!$B$4&" "&TEXT(H{r},"$#,##0.00"),IF(H{r}<-0.005,Settings!$B$4&" → "&Settings!$B$5&" "&TEXT(-H{r},"$#,##0.00"),"—"))']
    for j, fx in enumerate(f):
        c = yo.cell(r, j + 2, fx); c.border = BORDER; c.number_format = MONEY
    yo.cell(r, 1).border = BORDER
yo["A19"] = "Year total"
for col in "BCDEFGH":
    yo[f"{col}19"] = f"=SUM({col}7:{col}18)"; yo[f"{col}19"].number_format = MONEY
for col in "ABCDEFGHI":
    yo[f"{col}19"].font = font(bold=True); yo[f"{col}19"].fill = CORN_FILL; yo[f"{col}19"].border = BORDER
yo.conditional_formatting.add("B7:B18", DataBarRule(start_type="num", start_value=0, end_type="max", color="F2C14E"))
yo.conditional_formatting.add("B7:B18", FormulaRule(formula=["AND(B7>C7,C7>0)"], fill=RED_FILL))
yo["A21"] = "Total Spent turns red when a month goes over the total monthly budget. Balance: + means the other person owes Partner 1."
yo["A21"].font = font(size=9, italic=True, color="6B7280")
widths(yo, {"A": 14, "B": 14, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 13, "I": 24})
landscape(yo)

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
wb.active = 0
wb.save(OUT)
