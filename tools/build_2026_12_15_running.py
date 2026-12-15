"""Running Log & Training Tracker Excel template (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, ColorScaleRule
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, PatternFill
from common import *

OUT = sys.argv[1]
D = dt.date
T = dt.time
NLOG = 400; NRACE = 30; NSHOE = 10
DUR = "[h]:mm:ss"; PACE = "[m]:ss"


def grid(ws, r1, r2, c1, c2, input_cols=(), fmt=None, center=()):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDER; cell.font = font(size=10)
            cell.alignment = Alignment(vertical="center", horizontal="center" if c in center else None)
            if c in input_cols: cell.fill = INPUT_FILL
            if fmt and c in fmt: cell.number_format = fmt[c]


def dv_list(ws, formula, rng):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True); ws.add_data_validation(dv); dv.add(rng)


def kpi(ws, r, c, label, formula, fmtc="0"):
    a = ws.cell(row=r, column=c, value=label)
    a.font = font(size=10, bold=True, color="FFFFFF"); a.fill = HEAD_FILL
    a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    b = ws.cell(row=r + 1, column=c, value=formula)
    b.font = font(size=16, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center"); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 30; ws.row_dimensions[r + 1].height = 36


wb = Workbook()
hw = wb.active; hw.title = "How to Use"
st = wb.create_sheet("Settings"); lg = wb.create_sheet("Run Log"); wk = wb.create_sheet("Weekly")
db = wb.create_sheet("Dashboard"); rc = wb.create_sheet("Races & PRs"); sh = wb.create_sheet("Shoes")

howto(hw, "Running Log & Training Tracker - How to Use", [
    "## What's inside (7 sheets)",
    "How to Use: this page.",
    "Settings: choose miles or km, set your tracking year, weekly and yearly distance goals, and your goal race (name, date, distance, target time). Edit the run type list here.",
    "Run Log: one row per run (400 rows). Enter date, run type, distance and moving time (h:mm:ss). Pace, week and month fill in automatically. Pick the shoes you wore, rate effort 1-10 and add notes.",
    "Weekly: all weeks of your tracking year (Monday start) with distance, number of runs, time, average pace, longest run, % of your weekly goal and change vs the previous week. Weeks that jump more than 10% are highlighted so you can spot sudden increases.",
    "Dashboard: year-to-date distance vs yearly goal, runs, time, average pace, longest run, this week vs goal, goal race countdown and target pace, plus a month-by-month table and chart.",
    "Races & PRs: log race results; your best time for 5K, 10K, Half Marathon and Marathon is pulled out automatically with the date.",
    "Shoes: list up to 10 pairs. Distance on each pair adds up from the Run Log, with a 'Replace soon' / 'Retire' flag when it nears the limit you set.",
    "## Quick start",
    "1. Clear the sample data: select the yellow cells on Run Log, Races & PRs and Shoes and press Delete. Don't delete whole rows or columns - the formulas live there.",
    "2. On Settings, choose your unit, the year you're tracking (2027 by default) and your goals.",
    "3. Add your shoes on the Shoes sheet so they appear in the Run Log dropdown.",
    "4. After each run, add one row to the Run Log. Type time as h:mm:ss (for example 0:32:15 for 32 minutes 15 seconds).",
    "5. Check Weekly and Dashboard whenever you like - everything updates on its own.",
    "## Notes",
    "Distances use whatever unit you choose (miles or km) - just stay consistent. Pace is shown as minutes:seconds per mile or per km.",
    "The 'over 10%' highlight on the Weekly sheet is only a visual flag for big week-to-week jumps, not training or medical advice. Follow your coach's or doctor's guidance for your own plan.",
    "## Compatibility",
    "Microsoft Excel 2010 or later (Windows / Mac), Excel for the web, Google Sheets (File > Import) and LibreOffice Calc. No macros.",
    "Made by Corn_Can. For personal use - please don't resell or share the file.",
])

# ---------- Settings
title(st, "Settings", "Yellow cells are inputs.")
widths(st, {"A": 30, "B": 22, "C": 4, "D": 18})
rows = [("Distance unit", "mi"), ("Tracking year", 2027), ("Weekly distance goal", 15),
        ("Yearly distance goal", 700), ("Goal race name", "Spring Half Marathon"),
        ("Goal race date", D(2027, 4, 18)), ("Goal race distance", 13.1), ("Target finish time", T(1, 59, 0)),
        ("Default shoe limit (distance)", 400)]
for i, (k, v) in enumerate(rows):
    r = 4 + i
    a = st.cell(row=r, column=1, value=k); a.font = font(bold=True, size=11); a.border = BORDER
    b = st.cell(row=r, column=2, value=v); b.fill = INPUT_FILL; b.border = BORDER; b.font = font(size=11)
    b.alignment = Alignment(horizontal="left")
st["B9"].number_format = "yyyy-mm-dd"; st["B11"].number_format = DUR
dv_list(st, '"mi,km"', "B4")
st["A14"] = "Computed"; st["A14"].font = font(bold=True, size=12, color=DARK)
calc = [("Pace label", '="min/"&B4'), ("Week 1 starts (Monday)", "=DATE(B5,1,1)-WEEKDAY(DATE(B5,1,1),2)+1"),
        ("Target race pace", '=IF(AND(B10>0,B11>0),B11/B10,"")')]
for i, (k, f) in enumerate(calc):
    r = 15 + i
    a = st.cell(row=r, column=1, value=k); a.font = font(size=11); a.border = BORDER
    b = st.cell(row=r, column=2, value=f); b.border = BORDER; b.fill = GREY_FILL; b.font = font(size=11, bold=True)
    b.alignment = Alignment(horizontal="left")
st["B16"].number_format = "yyyy-mm-dd"; st["B17"].number_format = PACE
st["D3"] = "Run types"; st["D3"].font = font(bold=True, color="FFFFFF"); st["D3"].fill = HEAD_FILL
types = ["Easy", "Long run", "Tempo", "Intervals", "Hills", "Recovery", "Race", "Treadmill", "Trail", "Cross-training"]
for i in range(15):
    c = st.cell(row=4 + i, column=4, value=types[i] if i < len(types) else None)
    c.fill = INPUT_FILL; c.border = BORDER; c.font = font(size=10)

# ---------- Shoes (define first for names)
title(sh, "Shoe Tracker", "Distance adds up automatically from the Run Log (Shoes column).")
hd = ["Shoe name", "Started on", "Distance before tracking", "Limit (distance)", "Logged distance",
      "Total distance", "Remaining", "% used", "Status", "Notes"]
header_row(sh, 4, hd)
widths(sh, {"A": 24, "B": 13, "C": 14, "D": 12, "E": 12, "F": 12, "G": 12, "H": 10, "I": 14, "J": 28})
for r in range(5, 5 + NSHOE):
    sh.cell(row=r, column=4, value='=IF(A%d="","",Settings!$B$12)' % r)
    sh.cell(row=r, column=5, value="=IF(A{0}=\"\",\"\",SUMIF('Run Log'!$G$5:$G${1},A{0},'Run Log'!$D$5:$D${1}))".format(r, 4 + NLOG))
    sh.cell(row=r, column=6, value='=IF(A{0}="","",N(C{0})+E{0})'.format(r))
    sh.cell(row=r, column=7, value='=IF(A{0}="","",D{0}-F{0})'.format(r))
    sh.cell(row=r, column=8, value='=IF(OR(A{0}="",N(D{0})=0),"",F{0}/D{0})'.format(r))
    sh.cell(row=r, column=9, value='=IF(A{0}="","",IF(H{0}>=1,"Retire",IF(H{0}>=0.85,"Replace soon","OK")))'.format(r))
grid(sh, 5, 4 + NSHOE, 1, 10, input_cols=(1, 2, 3, 10),
     fmt={2: "yyyy-mm-dd", 3: "0.0", 4: "0", 5: "0.0", 6: "0.0", 7: "0.0", 8: "0%"}, center=(2, 8, 9))
for i, (n, s, b) in enumerate([("Road shoe - blue", D(2026, 11, 2), 120), ("Trail shoe", D(2026, 9, 1), 305)]):
    sh.cell(row=5 + i, column=1, value=n); sh.cell(row=5 + i, column=2, value=s); sh.cell(row=5 + i, column=3, value=b)
sh.conditional_formatting.add("I5:I%d" % (4 + NSHOE), FormulaRule(formula=['$I5="Retire"'], fill=RED_FILL))
sh.conditional_formatting.add("I5:I%d" % (4 + NSHOE), FormulaRule(formula=['$I5="Replace soon"'], fill=AMBER_FILL))
sh.conditional_formatting.add("I5:I%d" % (4 + NSHOE), FormulaRule(formula=['$I5="OK"'], fill=GREEN_FILL))
sh.freeze_panes = "B5"; landscape(sh)

# ---------- Run Log
title(lg, "Run Log", "One row per run. Type time as h:mm:ss. Grey columns calculate automatically.")
hd = ["Date", "Run type", "Route / where", "Distance", "Moving time\n(h:mm:ss)", "Pace\n(min/unit)", "Shoes",
      "Effort\n(1-10)", "Avg HR\n(optional)", "How it felt", "Notes", "Week of", "Month"]
header_row(lg, 4, hd)
widths(lg, {"A": 12, "B": 14, "C": 20, "D": 10, "E": 12, "F": 10, "G": 20, "H": 9, "I": 9, "J": 12, "K": 32, "L": 12, "M": 8})
lg.row_dimensions[4].height = 36
L2 = 4 + NLOG
for r in range(5, L2 + 1):
    lg.cell(row=r, column=6, value='=IF(AND(N(D{0})>0,N(E{0})>0),E{0}/D{0},"")'.format(r))
    lg.cell(row=r, column=12, value='=IF(A{0}="","",A{0}-WEEKDAY(A{0},2)+1)'.format(r))
    lg.cell(row=r, column=13, value='=IF(A{0}="","",MONTH(A{0}))'.format(r))
grid(lg, 5, L2, 1, 13, input_cols=(1, 2, 3, 4, 5, 7, 8, 9, 10, 11),
     fmt={1: "yyyy-mm-dd", 4: "0.00", 5: DUR, 6: PACE, 12: "yyyy-mm-dd"}, center=(1, 4, 5, 6, 8, 9, 12, 13))
for r in range(5, L2 + 1):
    for c in (6, 12, 13): lg.cell(row=r, column=c).fill = GREY_FILL
dv_list(lg, "=Settings!$D$4:$D$18", "B5:B%d" % L2)
dv_list(lg, "=Shoes!$A$5:$A$%d" % (4 + NSHOE), "G5:G%d" % L2)
dv_list(lg, '"Great,Good,OK,Tired,Rough"', "J5:J%d" % L2)
dv = DataValidation(type="whole", operator="between", formula1="1", formula2="10", allow_blank=True)
lg.add_data_validation(dv); dv.add("H5:H%d" % L2)
sample = [(D(2027, 1, 2), "Easy", "Park loop", 3.1, T(0, 31, 40), "Road shoe - blue", 4, None, "Good", "First run of the year"),
          (D(2027, 1, 4), "Intervals", "Track", 4.0, T(0, 38, 5), "Road shoe - blue", 8, 158, "Tired", "6 x 400 with 200 jog"),
          (D(2027, 1, 6), "Easy", "River path", 4.2, T(0, 42, 50), "Road shoe - blue", 4, 141, "Great", ""),
          (D(2027, 1, 9), "Long run", "Hill trail", 7.0, T(1, 14, 30), "Trail shoe", 6, 147, "Good", "Hills in the second half"),
          (D(2027, 1, 12), "Tempo", "Park loop", 5.0, T(0, 46, 15), "Road shoe - blue", 7, 160, "OK", "2 mi warm-up, 3 mi tempo"),
          (D(2027, 1, 16), "Long run", "River path", 8.0, T(1, 22, 0), "Road shoe - blue", 6, 145, "Good", "")]
for i, row in enumerate(sample):
    for j, v in enumerate(row):
        col = [1, 2, 3, 4, 5, 7, 8, 9, 10, 11][j]
        lg.cell(row=5 + i, column=col, value=v)
lg.conditional_formatting.add("H5:H%d" % L2, ColorScaleRule(start_type="num", start_value=1, start_color="D9F2E3",
                                                             mid_type="num", mid_value=5, mid_color="FFE8B3",
                                                             end_type="num", end_value=10, end_color="F8D7DA"))
lg.freeze_panes = "B5"; lg.auto_filter.ref = "A4:M%d" % L2; landscape(lg)

LOG = "'Run Log'!"
RA = lambda col: "%s$%s$5:$%s$%d" % (LOG, col, col, L2)

# ---------- Weekly
title(wk, "Weekly Summary", "Monday-start weeks for the tracking year on Settings.")
hd = ["Week", "Week of (Mon)", "Distance", "Runs", "Time", "Avg pace", "Longest run", "Weekly goal", "% of goal",
      "Change vs prev. week"]
header_row(wk, 4, hd)
widths(wk, {"A": 7, "B": 14, "C": 11, "D": 8, "E": 11, "F": 10, "G": 12, "H": 11, "I": 10, "J": 14})
NW = 53
for i in range(NW):
    r = 5 + i
    wk.cell(row=r, column=1, value=i + 1)
    wk.cell(row=r, column=2, value="=Settings!$B$16+%d" % (7 * i))
    wk.cell(row=r, column=3, value="=SUMIF(%s,B%d,%s)" % (RA("L"), r, RA("D")))
    wk.cell(row=r, column=4, value="=COUNTIF(%s,B%d)" % (RA("L"), r))
    wk.cell(row=r, column=5, value="=SUMIF(%s,B%d,%s)" % (RA("L"), r, RA("E")))
    wk.cell(row=r, column=6, value='=IF(C{0}>0,E{0}/C{0},"")'.format(r))
    wk.cell(row=r, column=7, value="=IF(D{0}=0,\"\",SUMPRODUCT(MAX(({1}=B{0})*{2})))".format(r, RA("L"), RA("D")))
    wk.cell(row=r, column=8, value="=Settings!$B$6")
    wk.cell(row=r, column=9, value='=IF(H{0}>0,C{0}/H{0},"")'.format(r))
    wk.cell(row=r, column=10, value='=IF(AND(N(C{1})>0,N(C{0})>0),C{0}/C{1}-1,"")'.format(r, r - 1) if i > 0 else "")
grid(wk, 5, 4 + NW, 1, 10, fmt={2: "yyyy-mm-dd", 3: "0.0", 5: DUR, 6: PACE, 7: "0.0", 8: "0.0", 9: "0%", 10: "+0%;-0%;0%"},
     center=(1, 2, 4, 9, 10))
wk.conditional_formatting.add("J5:J%d" % (4 + NW), FormulaRule(formula=['AND(ISNUMBER($J5),$J5>0.1)'], fill=AMBER_FILL))
wk.conditional_formatting.add("I5:I%d" % (4 + NW), FormulaRule(formula=['AND(ISNUMBER($I5),$I5>=1)'], fill=GREEN_FILL))
wk.conditional_formatting.add("A5:J%d" % (4 + NW), FormulaRule(formula=['$B5=TODAY()-WEEKDAY(TODAY(),2)+1'],
                                                                font=font(bold=True, color="1D4ED8")))
wk.freeze_panes = "C5"; landscape(wk)

# ---------- Dashboard
title(db, "Running Dashboard", None)
db["A2"] = '="Tracking year "&Settings!B5&"  |  distances in "&Settings!B4'
db["A2"].font = font(size=10, italic=True, color="6B7280")
widths(db, {c: 15 for c in "ABCDEFGH"})
Y = "Settings!$B$5"
inyear = "(YEAR(%s)=%s)" % (RA("A"), Y)
kpi(db, 4, 1, "Distance this year", "=SUMPRODUCT(%s*%s)" % (inyear, RA("D")), "0.0")
kpi(db, 4, 2, "Yearly goal", "=Settings!B7", "0")
kpi(db, 4, 3, "% of yearly goal", '=IF(B5>0,A5/B5,"")', "0%")
kpi(db, 4, 4, "Runs this year", "=SUMPRODUCT(%s*(%s<>\"\"))" % (inyear, RA("A")), "0")
kpi(db, 4, 5, "Time this year", "=SUMPRODUCT(%s*%s)" % (inyear, RA("E")), DUR)
kpi(db, 4, 6, "Avg pace", '=IF(A5>0,E5/A5,"")', PACE)
kpi(db, 4, 7, "Longest run", "=SUMPRODUCT(MAX(%s*%s))" % (inyear, RA("D")), "0.0")
kpi(db, 4, 8, "Avg per run", '=IF(D5>0,A5/D5,"")', "0.0")
kpi(db, 7, 1, "This week", "=SUMIF(%s,TODAY()-WEEKDAY(TODAY(),2)+1,%s)" % (RA("L"), RA("D")), "0.0")
kpi(db, 7, 2, "Weekly goal", "=Settings!B6", "0.0")
kpi(db, 7, 3, "Left this week", "=MAX(0,B8-A8)", "0.0")
kpi(db, 7, 4, "Goal race", "=Settings!B8", "@")
db["D8"].font = font(size=11, bold=True, color=DARK); db["D8"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
kpi(db, 7, 5, "Race date", "=Settings!B9", "yyyy-mm-dd")
kpi(db, 7, 6, "Days to go", '=IF(Settings!B9="","",MAX(0,Settings!B9-TODAY()))', "0")
kpi(db, 7, 7, "Target time", "=Settings!B11", DUR)
kpi(db, 7, 8, "Target pace", "=Settings!B17", PACE)
header_row(db, 11, ["Month", "Distance", "Runs", "Time", "Avg pace", "Longest run", "Avg per run"])
months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
for i, m in enumerate(months):
    r = 12 + i
    cond = "%s*(%s=%d)" % (inyear, RA("M"), i + 1)
    db.cell(row=r, column=1, value=m)
    db.cell(row=r, column=2, value="=SUMPRODUCT(%s*%s)" % (cond, RA("D")))
    db.cell(row=r, column=3, value="=SUMPRODUCT(%s*(%s<>\"\"))" % (cond, RA("A")))
    db.cell(row=r, column=4, value="=SUMPRODUCT(%s*%s)" % (cond, RA("E")))
    db.cell(row=r, column=5, value='=IF(B{0}>0,D{0}/B{0},"")'.format(r))
    db.cell(row=r, column=6, value="=SUMPRODUCT(MAX(%s*%s))" % (cond, RA("D")))
    db.cell(row=r, column=7, value='=IF(C{0}>0,B{0}/C{0},"")'.format(r))
db.cell(row=24, column=1, value="Total")
db.cell(row=24, column=2, value="=SUM(B12:B23)"); db.cell(row=24, column=3, value="=SUM(C12:C23)")
db.cell(row=24, column=4, value="=SUM(D12:D23)"); db.cell(row=24, column=5, value='=IF(B24>0,D24/B24,"")')
db.cell(row=24, column=6, value="=MAX(F12:F23)"); db.cell(row=24, column=7, value='=IF(C24>0,B24/C24,"")')
grid(db, 12, 24, 1, 7, fmt={2: "0.0", 4: DUR, 5: PACE, 6: "0.0", 7: "0.0"}, center=(1, 3))
for c in range(1, 8): db.cell(row=24, column=c).font = font(bold=True, size=10); db.cell(row=24, column=c).fill = CORN_FILL
ch = BarChart(); ch.title = "Distance by month"; ch.y_axis.title = None; ch.legend = None
ch.add_data(Reference(db, min_col=2, min_row=11, max_row=23), titles_from_data=True)
ch.set_categories(Reference(db, min_col=1, min_row=12, max_row=23))
ch.height = 7.5; ch.width = 15
db.add_chart(ch, "A26")
landscape(db)

# ---------- Races & PRs
title(rc, "Races & Personal Records", "Log race results. Best times per standard distance are found automatically.")
header_row(rc, 4, ["Category", "Best time", "Pace", "Date", "Race"], start_col=1)
cats = ["5K", "10K", "Half Marathon", "Marathon"]
R1, R2 = 12, 11 + NRACE
for i, cname in enumerate(cats):
    r = 5 + i
    rc.cell(row=r, column=1, value=cname)
    rc.cell(row=r, column=2, value='=IFERROR(_xlfn.AGGREGATE(15,6,$E${1}:$E${2}/(($C${1}:$C${2}=A{0})*($E${1}:$E${2}>0)),1),"")'.format(r, R1, R2))
    rc.cell(row=r, column=3, value='=IFERROR(B{0}/_xlfn.AGGREGATE(15,6,$D${1}:$D${2}/(($C${1}:$C${2}=A{0})*($E${1}:$E${2}=B{0})),1),"")'.format(r, R1, R2))
    rc.cell(row=r, column=4, value='=IFERROR(INDEX($A${1}:$A${2},_xlfn.AGGREGATE(15,6,(ROW($C${1}:$C${2})-{3})/(($C${1}:$C${2}=A{0})*($E${1}:$E${2}=B{0})),1)),"")'.format(r, R1, R2, R1 - 1))
    rc.cell(row=r, column=5, value='=IFERROR(INDEX($B${1}:$B${2},_xlfn.AGGREGATE(15,6,(ROW($C${1}:$C${2})-{3})/(($C${1}:$C${2}=A{0})*($E${1}:$E${2}=B{0})),1)),"")'.format(r, R1, R2, R1 - 1))
grid(rc, 5, 8, 1, 5, fmt={2: DUR, 3: PACE, 4: "yyyy-mm-dd"}, center=(1, 2, 3, 4))
for r in range(5, 9): rc.cell(row=r, column=1).font = font(bold=True, size=10)
header_row(rc, 11, ["Date", "Race name", "Category", "Distance", "Finish time\n(h:mm:ss)", "Pace", "Place / notes"])
widths(rc, {"A": 14, "B": 28, "C": 16, "D": 12, "E": 14, "F": 10, "G": 30})
for r in range(R1, R2 + 1):
    rc.cell(row=r, column=6, value='=IF(AND(N(D{0})>0,N(E{0})>0),E{0}/D{0},"")'.format(r))
grid(rc, R1, R2, 1, 7, input_cols=(1, 2, 3, 4, 5, 7), fmt={1: "yyyy-mm-dd", 4: "0.00", 5: DUR, 6: PACE}, center=(1, 3, 4, 5, 6))
dv_list(rc, '"5K,10K,Half Marathon,Marathon,Other"', "C%d:C%d" % (R1, R2))
races = [(D(2025, 11, 27), "Thanksgiving 5K", "5K", 3.11, T(0, 27, 48), "Age group 12th"),
         (D(2026, 5, 10), "Spring 10K", "10K", 6.21, T(0, 58, 30), ""),
         (D(2026, 10, 3), "Fall 5K", "5K", 3.11, T(0, 26, 55), "New PR"),
         (D(2026, 11, 15), "City Half", "Half Marathon", 13.1, T(2, 6, 12), "First half marathon")]
for i, row in enumerate(races):
    for j, v in enumerate(row):
        rc.cell(row=R1 + i, column=[1, 2, 3, 4, 5, 7][j], value=v)
rc.cell(row=10, column=1, value="Race log").font = font(bold=True, size=12, color=DARK)
landscape(rc)

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
wb.active = 0
wb.save(OUT)
print("saved", OUT)
