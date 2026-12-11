"""No-Buy / Low-Buy Year Tracker Excel template (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, PatternFill
from common import *

OUT = sys.argv[1]
D = dt.date
NCAT, NP, NW = 25, 600, 150
USD = '"$"#,##0.00'
CJ = False


def grid(ws, r1, r2, c1, c2, input_cols=(), fmt=None):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDER; cell.font = font(CJ, size=10)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if c in input_cols: cell.fill = INPUT_FILL
            if fmt and c in fmt: cell.number_format = fmt[c]


def dv_list(ws, formula, rng):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True); ws.add_data_validation(dv); dv.add(rng)


def kpi(ws, r, c, label, formula, fmtc=USD):
    a = ws.cell(row=r, column=c, value=label)
    a.font = font(CJ, size=10, bold=True, color="FFFFFF"); a.fill = HEAD_FILL
    a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    b = ws.cell(row=r + 1, column=c, value=formula)
    b.font = font(CJ, size=16, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center"); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 32; ws.row_dimensions[r + 1].height = 38


wb = Workbook()
hw = wb.active; hw.title = "How to Use"
db = wb.create_sheet("Dashboard"); rules = wb.create_sheet("Rules & Goals"); log = wb.create_sheet("Purchase Log")
wl = wb.create_sheet("Wishlist (Wait Rule)"); mc = wb.create_sheet("Monthly Check-in")

howto(hw, "No-Buy / Low-Buy Year Tracker - How to Use", [
    "## What's inside (6 sheets)",
    "How to Use: this page.",
    "Dashboard: days into your challenge, total spent, no-buy slips, days since your last slip, estimated savings vs your baseline, money not spent from your wishlist, progress to your savings goal, and this month's spending by category with what's left of each limit.",
    "Rules & Goals: your start date, waiting period, usual monthly spending (baseline) and savings goal, plus up to 25 categories, each set to Allowed, Limited (with a monthly limit) or No-Buy.",
    "Purchase Log: one row per purchase (600 rows). Pick a category and the sheet flags it automatically: Allowed, Within limit, Over limit, or No-Buy slip. Mark approved exceptions so they are not counted as slips.",
    "Wishlist (Wait Rule): write down things you want instead of buying them. The sheet shows the date you're allowed to decide (default 30 days later) and counts the money you didn't spend when you skip an item.",
    "Monthly Check-in: 12 months of totals, slips and estimated savings, plus a 1-5 rating and notes for your monthly reflection. Includes a chart.",
    "## Quick start",
    "1. Delete the sample data (select the yellow cells and press Delete). Don't delete whole rows or columns - the formulas live there.",
    "2. On Rules & Goals, enter your start date, the waiting period you want (e.g. 30 days), your usual monthly spending on non-essentials, and a savings goal.",
    "3. Edit the category list. Set each category's rule: Allowed (needs like groceries and bills), Limited (set a monthly $ limit), or No-Buy (not buying this year).",
    "4. Log every purchase on the Purchase Log, or at least every purchase in Limited and No-Buy categories.",
    "5. When you're tempted by something, add it to the Wishlist instead. When the decide-on date arrives, mark it Bought or Skipped.",
    "6. At the end of each month, rate the month and write a few notes on the Monthly Check-in.",
    "## How the numbers work",
    "No-Buy slip: a purchase in a No-Buy category that is not marked as an approved exception.",
    "Over limit: the purchase pushes that Limited category over its monthly limit (counted within the same calendar month).",
    "Non-essential spending: everything you spent in Limited and No-Buy categories.",
    "Estimated savings = your baseline monthly spending - non-essential spending, for each month that has started or already has purchases logged. It is only an estimate based on the baseline you enter.",
    "Money not spent (wishlist): the total price of wishlist items you marked Skipped.",
    "## Works with",
    "Microsoft Excel 2010 or later (Windows and Mac), Excel for the web, Google Sheets (File > Import) and LibreOffice Calc. No macros. Currency cells use $ but you can change the number format to any currency.",
    "Made by Corn_Can. For personal use; please don't resell or share the file.",
])

# ---------- Rules & Goals
title(rules, "Rules & Goals", "Yellow = your input. Change anything to fit your own challenge.")
items = [("Challenge name", "My 2027 Low-Buy Year", "@"), ("Start date", D(2027, 1, 1), "mmm d, yyyy"),
         ("End date", D(2027, 12, 31), "mmm d, yyyy"), ("Wishlist waiting period (days)", 30, "0"),
         ("Usual monthly non-essential spending (baseline)", 600, USD), ("Savings goal for the challenge", 3000, USD)]
for i, (k, v, f) in enumerate(items):
    a = rules.cell(row=4 + i, column=1, value=k); b = rules.cell(row=4 + i, column=2, value=v)
    a.font = font(CJ, size=11, bold=True); b.font = font(CJ, size=11); b.fill = INPUT_FILL; b.number_format = f
    a.border = b.border = BORDER; a.alignment = Alignment(wrap_text=True, vertical="center")
rules["A11"] = "Categories"; rules["A11"].font = font(CJ, size=13, bold=True, color=DARK)
header_row(rules, 12, ["Category", "Rule", "Monthly limit (Limited only)", "Notes / what's allowed"])
cats = [("Groceries", "Allowed", None, "Food for meals at home"), ("Bills & utilities", "Allowed", None, ""),
        ("Toiletries & household", "Allowed", None, "Replace only when used up"), ("Gas & transport", "Allowed", None, ""),
        ("Eating out & takeout", "Limited", 120, "2 meals out a month"), ("Coffee shops", "Limited", 30, ""),
        ("Books", "Limited", 20, "Library first"), ("Hobbies & crafts", "Limited", 40, "Use up supplies first"),
        ("Gifts", "Limited", 60, "Birthdays on the list"), ("Clothing & shoes", "No-Buy", None, "Exception: replace worn-out work shoes"),
        ("Home decor", "No-Buy", None, ""), ("Beauty & makeup", "No-Buy", None, "Replace basics only = exception"),
        ("Gadgets & electronics", "No-Buy", None, ""), ("Subscriptions (new)", "No-Buy", None, "No new sign-ups")]
for i, c in enumerate(cats):
    for j, v in enumerate(c):
        if v is not None: rules.cell(row=13 + i, column=1 + j, value=v)
grid(rules, 13, 12 + NCAT, 1, 4, input_cols=(1, 2, 3, 4), fmt={3: USD})
dv_list(rules, '"Allowed,Limited,No-Buy"', f"B13:B{12+NCAT}")
rng = f"A13:D{12+NCAT}"
rules.conditional_formatting.add(rng, FormulaRule(formula=['$B13="No-Buy"'], fill=RED_FILL))
rules.conditional_formatting.add(rng, FormulaRule(formula=['$B13="Limited"'], fill=AMBER_FILL))
rules.conditional_formatting.add(rng, FormulaRule(formula=['$B13="Allowed"'], fill=GREEN_FILL))
widths(rules, {"A": 44, "B": 22, "C": 16, "D": 38})
landscape(rules)
CAT = f"'Rules & Goals'!$A$13:$A${12+NCAT}"; RULE = f"'Rules & Goals'!$B$13:$B${12+NCAT}"
LIM = f"'Rules & Goals'!$C$13:$C${12+NCAT}"
START, END, WAIT, BASE, GOAL = ("'Rules & Goals'!$B$5", "'Rules & Goals'!$B$6", "'Rules & Goals'!$B$7",
                                "'Rules & Goals'!$B$8", "'Rules & Goals'!$B$9")

# ---------- Purchase Log
title(log, "Purchase Log", "One row per purchase. Yellow = input; white = automatic.")
header_row(log, 4, ["Date", "Item", "Category", "Amount", "Approved exception?", "Rule", "Status", "Notes", "Month key"])
ex = [(D(2027, 1, 3), "Weekly groceries", "Groceries", 86.40, "", ""),
      (D(2027, 1, 6), "Lunch with a friend", "Eating out & takeout", 24.50, "", ""),
      (D(2027, 1, 10), "Paperback novel", "Books", 14.99, "", "Book club pick"),
      (D(2027, 1, 14), "Work shoes (old pair split)", "Clothing & shoes", 69.00, "Yes", "Planned replacement"),
      (D(2027, 1, 18), "Throw pillow on sale", "Home decor", 22.00, "", "Impulse - sale email"),
      (D(2027, 1, 21), "Second book", "Books", 9.99, "", "")]
for i, e in enumerate(ex):
    for j, col in enumerate([1, 2, 3, 4, 5, 8]):
        if e[j] != "": log.cell(row=5 + i, column=col, value=e[j])
for r in range(5, 5 + NP):
    log.cell(row=r, column=6, value=f'=IF(C{r}="","",IFERROR(INDEX({RULE},MATCH(C{r},{CAT},0)),"Not on list"))')
    log.cell(row=r, column=7, value=(
        f'=IF(OR(C{r}="",D{r}=""),"",IF(E{r}="Yes","Approved exception",IF(F{r}="No-Buy","No-Buy slip",'
        f'IF(F{r}="Limited",IF(SUMIFS($D$5:D{r},$C$5:C{r},C{r},$I$5:I{r},I{r})>IFERROR(INDEX({LIM},MATCH(C{r},{CAT},0)),0),"Over limit","Within limit"),'
        f'IF(F{r}="Allowed","Allowed","Check category")))))'))
    log.cell(row=r, column=9, value=f'=IF(ISNUMBER(A{r}),YEAR(A{r})*100+MONTH(A{r}),"")')
grid(log, 5, 4 + NP, 1, 9, input_cols=(1, 2, 3, 4, 5, 8), fmt={1: "mmm d, yyyy", 4: USD, 9: "0"})
for r in range(5, 5 + NP): log.cell(row=r, column=9).font = font(CJ, size=9, color="9CA3AF")
dv_list(log, f"={CAT}", f"C5:C{4+NP}")
dv_list(log, '"Yes,No"', f"E5:E{4+NP}")
rng = f"A5:H{4+NP}"
log.conditional_formatting.add(rng, FormulaRule(formula=['$G5="No-Buy slip"'], fill=RED_FILL, stopIfTrue=True))
log.conditional_formatting.add(rng, FormulaRule(formula=['$G5="Over limit"'], fill=AMBER_FILL, stopIfTrue=True))
log.conditional_formatting.add(rng, FormulaRule(formula=['$G5="Approved exception"'], fill=BLUE_FILL))
log.freeze_panes = "A5"; log.auto_filter.ref = f"A4:I{4+NP}"
widths(log, {"A": 13, "B": 28, "C": 22, "D": 11, "E": 12, "F": 11, "G": 18, "H": 24, "I": 9})
log["A3"] = "Red = No-Buy slip, orange = over the monthly limit, blue = approved exception."
log["A3"].font = font(CJ, size=9, italic=True, color="6B7280")
landscape(log); log.print_title_rows = "4:4"
P = lambda c: f"'Purchase Log'!${c}$5:${c}${4+NP}"

# ---------- Wishlist
title(wl, "Wishlist (Wait Rule)", "Want something? Add it here instead of buying it. Decide after the waiting period.")
header_row(wl, 4, ["Date added", "Item", "Category", "Price", "Link / where", "Decide on", "Days left", "Decision", "Money not spent"])
ex = [(D(2027, 1, 4), "Wireless earbuds", "Gadgets & electronics", 79.99, "Online store", "Skipped"),
      (D(2027, 1, 9), "Wool coat", "Clothing & shoes", 140.00, "Mall", "Skipped"),
      (D(2027, 1, 19), "Craft paint set", "Hobbies & crafts", 28.00, "", "Undecided"),
      (D(2027, 1, 25), "Linen bedding set", "Home decor", 95.00, "", "Undecided")]
for i, e in enumerate(ex):
    for j, col in enumerate([1, 2, 3, 4, 5, 8]):
        wl.cell(row=5 + i, column=col, value=e[j])
for r in range(5, 5 + NW):
    wl.cell(row=r, column=6, value=f'=IF(ISNUMBER(A{r}),A{r}+{WAIT},"")')
    wl.cell(row=r, column=7, value=f'=IF(B{r}="","",IF(OR(H{r}="Bought",H{r}="Skipped"),"Decided",IF(F{r}<=TODAY(),"Ready to decide",F{r}-TODAY()&" days")))')
    wl.cell(row=r, column=9, value=f'=IF(H{r}="Skipped",N(D{r}),0)')
grid(wl, 5, 4 + NW, 1, 9, input_cols=(1, 2, 3, 4, 5, 8), fmt={1: "mmm d, yyyy", 4: USD, 6: "mmm d, yyyy", 9: USD})
dv_list(wl, f"={CAT}", f"C5:C{4+NW}")
dv_list(wl, '"Undecided,Bought,Skipped"', f"H5:H{4+NW}")
rng = f"A5:I{4+NW}"
wl.conditional_formatting.add(rng, FormulaRule(formula=['$H5="Skipped"'], fill=GREEN_FILL, stopIfTrue=True))
wl.conditional_formatting.add(rng, FormulaRule(formula=['$G5="Ready to decide"'], fill=AMBER_FILL))
wl.freeze_panes = "A5"
widths(wl, {"A": 13, "B": 26, "C": 22, "D": 11, "E": 18, "F": 13, "G": 15, "H": 12, "I": 14})
wl["A3"] = "Green = skipped (money not spent). Orange = waiting period is over - time to decide."
wl["A3"].font = font(CJ, size=9, italic=True, color="6B7280")
landscape(wl); wl.print_title_rows = "4:4"
W = lambda c: f"'Wishlist (Wait Rule)'!${c}$5:${c}${4+NW}"

# ---------- Monthly Check-in
title(mc, "Monthly Check-in", "Months are counted from the start date on Rules & Goals. Yellow = your rating and notes.")
header_row(mc, 4, ["Month", "Total spent", "Non-essential spent", "No-Buy slips", "Over-limit purchases",
                   "Estimated savings vs baseline", "Wishlist money not spent", "Rating (1-5)", "Wins & lessons"])
for i in range(12):
    r = 5 + i
    mc.cell(row=r, column=1, value=f'=DATE(YEAR({START}),MONTH({START})+{i},1)')
    k = f'YEAR(A{r})*100+MONTH(A{r})'
    mc.cell(row=r, column=2, value=f'=SUMIFS({P("D")},{P("I")},{k})')
    mc.cell(row=r, column=3, value=f'=SUMPRODUCT(({P("I")}={k})*(({P("F")}="Limited")+({P("F")}="No-Buy"))*N(+{P("D")}))')
    mc.cell(row=r, column=4, value=f'=COUNTIFS({P("I")},{k},{P("G")},"No-Buy slip")')
    mc.cell(row=r, column=5, value=f'=COUNTIFS({P("I")},{k},{P("G")},"Over limit")')
    mc.cell(row=r, column=6, value=f'=IF(AND(A{r}>TODAY(),B{r}=0),"",{BASE}-C{r})')
    mc.cell(row=r, column=7, value=f'=SUMIFS({W("I")},{W("A")},">="&A{r},{W("A")},"<"&EDATE(A{r},1))')
mc.cell(row=5, column=8, value=4); mc.cell(row=5, column=9, value="Skipped 2 wishlist items. Slipped once on a sale email - unsubscribed.")
mc.cell(row=17, column=1, value="Total")
for col in "BCDEFG":
    mc[f"{col}17"] = f"=SUM({col}5:{col}16)"
grid(mc, 5, 17, 1, 9, input_cols=(8, 9), fmt={1: "mmm yyyy", 2: USD, 3: USD, 6: USD, 7: USD})
for c in range(1, 10):
    mc.cell(row=17, column=c).font = font(CJ, size=10, bold=True); mc.cell(row=17, column=c).fill = CORN_FILL
dv_list(mc, '"1,2,3,4,5"', "H5:H16")
mc.conditional_formatting.add("F5:F16", FormulaRule(formula=['AND(ISNUMBER($F5),$F5<0)'], fill=RED_FILL))
mc.conditional_formatting.add("F5:F16", FormulaRule(formula=['AND(ISNUMBER($F5),$F5>=0)'], fill=GREEN_FILL))
widths(mc, {"A": 11, "B": 12, "C": 14, "D": 10, "E": 11, "F": 15, "G": 15, "H": 10, "I": 46})
ch = BarChart(); ch.title = "Non-essential spending by month"; ch.height = 7.5; ch.width = 18
ch.add_data(Reference(mc, min_col=3, min_row=4, max_row=16), titles_from_data=True)
ch.set_categories(Reference(mc, min_col=1, min_row=5, max_row=16)); ch.legend = None
mc.add_chart(ch, "A20")
landscape(mc)

# ---------- Dashboard
title(db, "No-Buy / Low-Buy Dashboard")
db["A2"] = "='Rules & Goals'!$B$4"
db["A2"].font = font(CJ, size=12, bold=True, color="6B7280")
kpi(db, 4, 1, "Days into challenge", f'=IF(TODAY()<{START},"Starts in "&({START}-TODAY())&" days",(MIN(TODAY(),{END})-{START}+1)&" / "&({END}-{START}+1))', "@")
kpi(db, 4, 2, "Total spent", f'=SUMIFS({P("D")},{P("A")},">="&{START},{P("A")},"<="&{END})')
kpi(db, 4, 3, "No-Buy slips", f'=COUNTIF({P("G")},"No-Buy slip")', "0")
kpi(db, 4, 4, "Days since last slip", f'=IF(COUNTIF({P("G")},"No-Buy slip")=0,"No slips yet",MAX(0,TODAY()-SUMPRODUCT(MAX(({P("G")}="No-Buy slip")*N(+{P("A")})))))', "0")
kpi(db, 4, 5, "Estimated savings", "='Monthly Check-in'!$F$17")
kpi(db, 4, 6, "Wishlist money not spent", f'=SUM({W("I")})')
kpi(db, 7, 1, "Savings goal", f"={GOAL}")
kpi(db, 7, 2, "Progress to goal", f'=IF(N({GOAL})=0,0,MAX(0,E5)/{GOAL})', "0%")
kpi(db, 7, 3, "Items ready to decide", f'=COUNTIF({W("G")},"Ready to decide")', "0")
kpi(db, 7, 4, "Over-limit purchases", f'=COUNTIF({P("G")},"Over limit")', "0")
kpi(db, 7, 5, "Approved exceptions", f'=COUNTIF({P("G")},"Approved exception")', "0")
kpi(db, 7, 6, "Month shown below", '=TEXT(B11,"mmm yyyy")', "@")
db["A11"] = "Show month:"; db["A11"].font = font(CJ, size=11, bold=True)
db["B11"] = f"=DATE(YEAR(MAX({START},MIN(TODAY(),{END}))),MONTH(MAX({START},MIN(TODAY(),{END}))),1)"
db["B11"].number_format = "mmm yyyy"; db["B11"].fill = INPUT_FILL; db["B11"].border = BORDER
db["C11"] = "<- shows the current month automatically; type any date (e.g. 3/1/2027) to view another month"
db["C11"].font = font(CJ, size=9, italic=True, color="6B7280")
header_row(db, 13, ["Category", "Rule", "Monthly limit", "Spent this month", "Left this month", "Status"])
for i in range(NCAT):
    r = 14 + i; src = 13 + i
    db.cell(row=r, column=1, value=f"=IF('Rules & Goals'!$A${src}=\"\",\"\",'Rules & Goals'!$A${src})")
    db.cell(row=r, column=2, value=f"=IF(A{r}=\"\",\"\",'Rules & Goals'!$B${src})")
    db.cell(row=r, column=3, value=f"=IF(OR(A{r}=\"\",B{r}<>\"Limited\"),\"\",'Rules & Goals'!$C${src})")
    db.cell(row=r, column=4, value=f'=IF(A{r}="","",SUMIFS({P("D")},{P("C")},A{r},{P("I")},YEAR($B$11)*100+MONTH($B$11)))')
    db.cell(row=r, column=5, value=f'=IF(OR(A{r}="",B{r}<>"Limited"),"",C{r}-D{r})')
    db.cell(row=r, column=6, value=f'=IF(A{r}="","",IF(B{r}="No-Buy",IF(COUNTIFS({P("C")},A{r},{P("I")},YEAR($B$11)*100+MONTH($B$11),{P("G")},"No-Buy slip")>0,"No-Buy slip",IF(D{r}>0,"Exception only","On track")),IF(B{r}="Limited",IF(E{r}<0,"Over limit",IF(D{r}>=0.8*N(C{r}),"Almost at limit","On track")),"-")))')
grid(db, 14, 13 + NCAT, 1, 6, fmt={3: USD, 4: USD, 5: USD})
rng = f"A14:F{13+NCAT}"
db.conditional_formatting.add(rng, FormulaRule(formula=['OR($F14="Over limit",$F14="No-Buy slip")'], fill=RED_FILL, stopIfTrue=True))
db.conditional_formatting.add(rng, FormulaRule(formula=['$F14="Almost at limit"'], fill=AMBER_FILL))
db.conditional_formatting.add(rng, FormulaRule(formula=['$F14="Exception only"'], fill=BLUE_FILL))
widths(db, {"A": 24, "B": 18, "C": 18, "D": 18, "E": 18, "F": 18})
landscape(db)

wb.active = 1
import os
if os.environ.get('PREVIEW'):
    for k, v in {'Dashboard': 'A1:F30', 'Purchase Log': 'A1:H16', 'Wishlist (Wait Rule)': 'A1:I12', 'Monthly Check-in': 'A1:I36', 'Rules & Goals': 'A1:D30', 'How to Use': 'A1:A30'}.items(): wb[k].print_area = v
wb.save(OUT)
print("saved", OUT)
