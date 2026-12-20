"""Side Hustle Income, Expense & Profit Tracker - Excel template (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.styles import Alignment, PatternFill
from common import *

OUT = sys.argv[1]
N = 400; R1 = 6; R2 = R1 + N - 1
MONEY = '"$"#,##0.00'
SET = "Settings"; INC = "Income"; EXP = "Expenses"; HRS = "Hours"; DB = "Dashboard"


def cf(c, size=10, bold=False, color="374151"):
    c.font = font(False, size=size, bold=bold, color=color)


def grid(ws, r1, r2, c1, c2, inputs=(), fmt=None):
    for r in range(r1, r2 + 1):
        for cc in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=cc); cell.border = BORDER; cf(cell)
            cell.alignment = Alignment(vertical="center")
            if cc in inputs: cell.fill = INPUT_FILL
            else: cell.fill = GREY_FILL
            if fmt and cc in fmt: cell.number_format = fmt[cc]


def dv_list(ws, formula, rng):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True); ws.add_data_validation(dv); dv.add(rng)


def kpi(ws, r, c, label, formula, fmtc="0"):
    a = ws.cell(row=r, column=c, value=label)
    a.font = font(False, size=10, bold=True, color="FFFFFF"); a.fill = HEAD_FILL
    a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    b = ws.cell(row=r + 1, column=c, value=formula)
    b.font = font(False, size=15, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 30; ws.row_dimensions[r + 1].height = 36


wb = Workbook()
hw = wb.active; hw.title = "How to Use"
db = wb.create_sheet(DB); inc = wb.create_sheet(INC); ex = wb.create_sheet(EXP); hr = wb.create_sheet(HRS); st = wb.create_sheet(SET)

howto(hw, "Side Hustle Profit Tracker - How to Use", [
    "## What's inside (6 sheets)",
    "How to Use: this page.",
    "Dashboard: year-to-date income, expenses, profit, hours and profit per hour; a side-by-side comparison of up to 8 side hustles; a 12-month table with your monthly profit goal, % of goal reached and money to set aside.",
    "Income: log every payment (up to 400 rows) - date, side hustle, client / platform, description, gross amount and fees. Net income is calculated for you.",
    "Expenses: log business costs (up to 400 rows) - date, side hustle, category, vendor, amount. Categories come from Settings.",
    "Hours: log time spent (up to 400 rows) - date, side hustle, task, hours. This is what makes the profit-per-hour comparison work.",
    "Settings: the year to report on, your side hustle names, monthly profit goal, the % of profit you want to set aside (for taxes or savings), and your expense categories.",
    "## Quick start",
    "1. Go to Settings. Enter the year, type your side hustle names (e.g. Etsy-style shop, tutoring, freelance design, reselling, dog walking), and set a monthly profit goal.",
    "2. Enter the % you want to set aside from profit. This is YOUR number - check your own tax situation or ask a tax professional. The template does not calculate taxes.",
    "3. Delete the sample rows on Income, Expenses and Hours (yellow cells only), then start logging. Pick the side hustle from the dropdown so everything adds up correctly.",
    "4. Open the Dashboard any time. It only counts entries dated in the year chosen in Settings, so you can keep several years in one file.",
    "## Good to know",
    "Yellow cells are for typing. Grey cells contain formulas - leave them as they are.",
    "Profit = net income - expenses. Profit per hour = profit / hours logged. A hustle with no hours logged shows a blank profit per hour.",
    "The best-paying hustle on the Dashboard is the one with the highest profit per hour (among hustles with hours logged).",
    "Months where profit reaches your goal are highlighted green; set-aside is only calculated on months with a positive profit.",
    "Works in Microsoft Excel 2010 or newer, Excel for Mac, Google Sheets (File > Import) and LibreOffice Calc. No macros.",
    "This is an organizing tool, not tax, legal or financial advice.",
])

# ---- Settings
title(st, "Settings", "Yellow cells are yours to edit.")
widths(st, {"A": 30, "B": 22, "C": 4, "D": 26})
rows = [("Year to report on", 2027, "0"), ("Monthly profit goal", 500, MONEY), ("Set aside from profit (%)", 0.25, "0%")]
for i, (k, v, f) in enumerate(rows):
    a = st.cell(row=4 + i, column=1, value=k); cf(a, bold=True); a.border = BORDER
    b = st.cell(row=4 + i, column=2, value=v); b.fill = INPUT_FILL; b.border = BORDER; b.number_format = f; cf(b)
st["A8"] = "Set-aside % is your own estimate (taxes / savings). Not tax advice."; cf(st["A8"], size=9, color="6B7280")
header_row(st, 10, ["My side hustles (up to 8)"]); header_row(st, 10, ["Expense categories"], start_col=4)
hustles = ["Freelance design", "Tutoring", "Reselling", "Pet sitting", "", "", "", ""]
cats = ["Supplies & materials", "Software & subscriptions", "Platform & listing fees", "Shipping & postage", "Advertising",
        "Equipment", "Travel & mileage", "Education & courses", "Phone & internet", "Other"]
for i in range(8):
    c = st.cell(row=11 + i, column=1, value=hustles[i] or None); c.fill = INPUT_FILL; c.border = BORDER; cf(c)
for i in range(12):
    c = st.cell(row=11 + i, column=4, value=cats[i] if i < len(cats) else None); c.fill = INPUT_FILL; c.border = BORDER; cf(c)
YEAR = "Settings!$B$4"; GOAL = "Settings!$B$5"; PCT = "Settings!$B$6"
HL = "=Settings!$A$11:$A$18"; CL = "=Settings!$D$11:$D$22"

# ---- log sheets
def log_sheet(ws, ttl, sub, heads, wmap, inputs, fmt, sample, formulas):
    title(ws, ttl, sub); widths(ws, wmap)
    header_row(ws, R1 - 1, heads)
    for i, row in enumerate(sample):
        for j, v in enumerate(row):
            if v is not None: ws.cell(row=R1 + i, column=j + 1, value=v)
    for r in range(R1, R2 + 1):
        for col, f in formulas.items():
            ws.cell(row=r, column=col, value=f.format(r=r))
    grid(ws, R1, R2, 1, len(heads), inputs, fmt)
    ws.freeze_panes = ws.cell(row=R1, column=1)
    dv_list(ws, HL, "B%d:B%d" % (R1, R2))
    dv = DataValidation(type="date", operator="greaterThan", formula1="DATE(2000,1,1)", allow_blank=True,
                        showErrorMessage=True, error="Please enter a date, e.g. 2027-01-15"); ws.add_data_validation(dv); dv.add("A%d:A%d" % (R1, R2))
    ws.auto_filter.ref = "A%d:%s%d" % (R1 - 1, chr(64 + len(heads)), R2)
    landscape(ws)

d = dt.date
log_sheet(inc, "Income", "One row per payment received. Net = gross - fees.",
          ["Date", "Side hustle", "Client / platform", "Description", "Gross", "Fees", "Net income", "Month"],
          {"A": 12, "B": 20, "C": 22, "D": 30, "E": 12, "F": 10, "G": 13, "H": 8},
          (1, 2, 3, 4, 5, 6), {1: "yyyy-mm-dd", 5: MONEY, 6: MONEY, 7: MONEY, 8: "0"},
          [(d(2027, 1, 6), "Freelance design", "Client A", "Logo package", 450, 22.5),
           (d(2027, 1, 12), "Tutoring", "Private student", "4 x math lessons", 160, 0),
           (d(2027, 1, 20), "Reselling", "Online marketplace", "Vintage jacket + 3 books", 118, 15.34),
           (d(2027, 2, 3), "Pet sitting", "Neighbor", "Weekend dog sitting", 90, 0),
           (d(2027, 2, 14), "Freelance design", "Client B", "Social media graphics", 300, 15)],
          {7: '=IF(E{r}="","",E{r}-N(F{r}))', 8: '=IF(A{r}="","",MONTH(A{r}))'})
log_sheet(ex, "Expenses", "Business costs for your side hustles.",
          ["Date", "Side hustle", "Category", "Vendor", "Amount", "Notes", "Month"],
          {"A": 12, "B": 20, "C": 24, "D": 22, "E": 12, "F": 30, "G": 8},
          (1, 2, 3, 4, 5, 6), {1: "yyyy-mm-dd", 5: MONEY, 7: "0"},
          [(d(2027, 1, 2), "Freelance design", "Software & subscriptions", "Design app", 22.99, "Monthly plan"),
           (d(2027, 1, 9), "Reselling", "Supplies & materials", "Thrift store", 34, "Inventory"),
           (d(2027, 1, 21), "Reselling", "Shipping & postage", "Post office", 12.4, None),
           (d(2027, 2, 2), "Freelance design", "Software & subscriptions", "Design app", 22.99, "Monthly plan")],
          {7: '=IF(A{r}="","",MONTH(A{r}))'})
dv_list(ex, CL, "C%d:C%d" % (R1, R2))
log_sheet(hr, "Hours", "Time spent on each side hustle (decimal hours: 1.5 = 1h 30m).",
          ["Date", "Side hustle", "Task", "Hours", "Month"],
          {"A": 12, "B": 20, "C": 36, "D": 10, "E": 8},
          (1, 2, 3, 4), {1: "yyyy-mm-dd", 4: "0.00", 5: "0"},
          [(d(2027, 1, 5), "Freelance design", "Logo drafts + revisions", 9),
           (d(2027, 1, 12), "Tutoring", "Lessons + prep", 5),
           (d(2027, 1, 18), "Reselling", "Sourcing, photos, listing, shipping", 6.5),
           (d(2027, 2, 2), "Pet sitting", "Weekend visits", 4),
           (d(2027, 2, 13), "Freelance design", "Graphics set", 6)],
          {5: '=IF(A{r}="","",MONTH(A{r}))'})

# ---- Dashboard
title(db, "Side Hustle Dashboard", None)
db["A2"] = '="Year: "&Settings!B4&"   |   Monthly profit goal: "&TEXT(Settings!B5,"$#,##0")&"   |   Set aside: "&TEXT(Settings!B6,"0%")'
cf(db["A2"], size=10, color="6B7280")
widths(db, {"A": 20, "B": 14, "C": 14, "D": 14, "E": 12, "F": 14, "G": 12, "H": 16})
def yr(sheet, col, datecol="A"):
    return '{s}!${c}${a}:${c}${b}'.format(s=sheet, c=col, a=R1, b=R2)
DR = lambda s: '%s!$A$%d:$A$%d' % (s, R1, R2)
ycrit = lambda s: '%s,">="&DATE(%s,1,1),%s,"<="&DATE(%s,12,31)' % (DR(s), YEAR, DR(s), YEAR)
kpi(db, 4, 1, "Net income", "=SUMIFS(%s,%s)" % (yr(INC, "G"), ycrit(INC)), MONEY)
kpi(db, 4, 2, "Expenses", "=SUMIFS(%s,%s)" % (yr(EXP, "E"), ycrit(EXP)), MONEY)
kpi(db, 4, 3, "Profit", "=A5-B5", MONEY)
kpi(db, 4, 4, "Hours", "=SUMIFS(%s,%s)" % (yr(HRS, "D"), ycrit(HRS)), "0.0")
kpi(db, 4, 5, "Profit / hour", '=IF(D5=0,"",C5/D5)', MONEY)
kpi(db, 4, 6, "Set aside", "=SUMPRODUCT((C27:C38>0)*C27:C38)*%s" % PCT, MONEY)
kpi(db, 4, 7, "Goal months hit", '=COUNTIFS(G27:G38,"Yes")', "0")
kpi(db, 4, 8, "Best $/hour hustle", '=IFERROR(INDEX(A9:A16,MATCH(MAX(F9:F16),F9:F16,0)),"-")', "@")
db["H5"].font = font(False, size=11, bold=True, color=DARK)

header_row(db, 8, ["Side hustle", "Net income", "Expenses", "Profit", "Hours", "Profit / hour", "Share of profit", "Profit bar"])
for i in range(8):
    r = 9 + i
    db.cell(row=r, column=1, value='=IF(Settings!A%d="","",Settings!A%d)' % (11 + i, 11 + i))
    hc = lambda s: '%s!$B$%d:$B$%d,$A%d' % (s, R1, R2, r)
    db.cell(row=r, column=2, value='=IF(A{r}="","",SUMIFS({v},{h},{y}))'.format(r=r, v=yr(INC, "G"), h=hc(INC), y=ycrit(INC)))
    db.cell(row=r, column=3, value='=IF(A{r}="","",SUMIFS({v},{h},{y}))'.format(r=r, v=yr(EXP, "E"), h=hc(EXP), y=ycrit(EXP)))
    db.cell(row=r, column=4, value='=IF(A{r}="","",B{r}-C{r})'.format(r=r))
    db.cell(row=r, column=5, value='=IF(A{r}="","",SUMIFS({v},{h},{y}))'.format(r=r, v=yr(HRS, "D"), h=hc(HRS), y=ycrit(HRS)))
    db.cell(row=r, column=6, value='=IF(OR(A{r}="",N(E{r})=0),"",D{r}/E{r})'.format(r=r))
    db.cell(row=r, column=7, value='=IF(OR(A{r}="",$C$5<=0),"",D{r}/$C$5)'.format(r=r))
    db.cell(row=r, column=8, value='=IF(A{r}="","",MAX(D{r},0))'.format(r=r))
grid(db, 9, 16, 1, 8, (), {2: MONEY, 3: MONEY, 4: MONEY, 5: "0.0", 6: MONEY, 7: "0%", 8: '"$"#,##0'})
db.conditional_formatting.add("H9:H16", DataBarRule(start_type="num", start_value=0, end_type="max", color="F2C14E"))
db["A17"] = "Income / expenses / hours logged without a side hustle name (or with a name not in Settings) are counted in the totals above but not in this table."
cf(db["A17"], size=9, color="6B7280")

header_row(db, 26, ["Month", "Net income", "Profit", "Expenses", "Goal", "% of goal", "Goal hit?", "Set aside"])
db["A25"] = "Month by month"; cf(db["A25"], size=12, bold=True, color=DARK)
for m in range(1, 13):
    r = 26 + m
    db.cell(row=r, column=1, value="=DATE(%s,%d,1)" % (YEAR, m)).number_format = "mmm yyyy"
    mc = lambda s: '%s,">="&$A%d,%s,"<="&EOMONTH($A%d,0)' % (DR(s), r, DR(s), r)
    db.cell(row=r, column=2, value="=SUMIFS(%s,%s)" % (yr(INC, "G"), mc(INC)))
    db.cell(row=r, column=4, value="=SUMIFS(%s,%s)" % (yr(EXP, "E"), mc(EXP)))
    db.cell(row=r, column=3, value="=B%d-D%d" % (r, r))
    db.cell(row=r, column=5, value="=%s" % GOAL)
    db.cell(row=r, column=6, value='=IF(E{r}<=0,"",C{r}/E{r})'.format(r=r))
    db.cell(row=r, column=7, value='=IF(AND(B{r}=0,D{r}=0),"",IF(C{r}>=E{r},"Yes","No"))'.format(r=r))
    db.cell(row=r, column=8, value="=MAX(C%d,0)*%s" % (r, PCT))
grid(db, 27, 38, 1, 8, (), {1: "mmm yyyy", 2: MONEY, 3: MONEY, 4: MONEY, 5: MONEY, 6: "0%", 8: MONEY})
db.cell(row=39, column=1, value="Total")
for col, L in [(2, "B"), (3, "C"), (4, "D"), (8, "H")]:
    db.cell(row=39, column=col, value="=SUM(%s27:%s38)" % (L, L))
grid(db, 39, 39, 1, 8, (), {2: MONEY, 3: MONEY, 4: MONEY, 8: MONEY})
for cc in range(1, 9): db.cell(row=39, column=cc).font = font(False, bold=True, color=DARK)
db.conditional_formatting.add("A27:H38", FormulaRule(formula=['$G27="Yes"'], fill=GREEN_FILL))
db.conditional_formatting.add("C27:C38", FormulaRule(formula=['$C27<0'], fill=RED_FILL))
db.conditional_formatting.add("F27:F38", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="84A98C"))
db.freeze_panes = "A4"
landscape(db)

# Bar chart of monthly profit
from openpyxl.chart import BarChart, Reference
ch = BarChart(); ch.type = "col"; ch.title = "Monthly profit vs goal"; ch.height = 7.5; ch.width = 18
ch.add_data(Reference(db, min_col=3, min_row=26, max_row=38), titles_from_data=True)
ch.add_data(Reference(db, min_col=5, min_row=26, max_row=38), titles_from_data=True)
ch.set_categories(Reference(db, min_col=1, min_row=27, max_row=38))
ch.y_axis.numFmt = '"$"#,##0'; ch.legend.position = "b"
db.add_chart(ch, "J8")
wb.active = 1
wb.save(OUT)
print("saved", OUT)
