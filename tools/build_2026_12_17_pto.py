"""2027 PTO & Vacation Tracker - Excel template (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, PatternFill, Font
from common import *

OUT = sys.argv[1]
PREVIEW_TODAY = sys.argv[2] if len(sys.argv) > 2 else None
N = 150; L1 = 6; L2 = L1 + N - 1
LOG = "'Leave Log'"


def cellf(c, size=10, bold=False, color="374151"):
    c.font = font(False, size=size, bold=bold, color=color)


def grid(ws, r1, r2, c1, c2, inputs=(), fmt=None, center=()):
    for r in range(r1, r2 + 1):
        for cc in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=cc)
            cell.border = BORDER; cellf(cell)
            cell.alignment = Alignment(vertical="center", horizontal="center" if cc in center else None)
            if cc in inputs: cell.fill = INPUT_FILL
            elif cell.value is not None and str(cell.value).startswith("="): cell.fill = GREY_FILL
            if fmt and cc in fmt: cell.number_format = fmt[cc]


def dv_list(ws, formula, rng):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True); ws.add_data_validation(dv); dv.add(rng)


def kpi(ws, r, c, label, formula, fmtc="0.0"):
    a = ws.cell(row=r, column=c, value=label)
    a.font = font(False, size=10, bold=True, color="FFFFFF"); a.fill = HEAD_FILL
    a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    b = ws.cell(row=r + 1, column=c, value=formula)
    b.font = font(False, size=16, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center"); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 30; ws.row_dimensions[r + 1].height = 36


wb = Workbook()
hw = wb.active; hw.title = "How to Use"
st = wb.create_sheet("Settings"); lg = wb.create_sheet("Leave Log")
bl = wb.create_sheet("Balances"); cal = wb.create_sheet("Year Calendar")

howto(hw, "2027 PTO & Vacation Tracker - How to Use", [
    "## What's inside (5 sheets)",
    "How to Use: this page.",
    "Settings: your leave year, hours per workday, weekend days, pay frequency, up to 6 leave types (allowance, accrual method, carryover in, max carryover out) and your holiday list.",
    "Leave Log: up to 150 time-off entries. Enter start date, end date, leave type and status. The sheet counts working days (skipping weekends and your holidays) and converts them to hours.",
    "Balances: for each leave type - accrued so far, taken, planned/approved, available now, projected year-end balance, and a 'use it or lose it' warning when you would carry over more than your limit. Includes a chart.",
    "Year Calendar: all 12 months on one page. Each workday off shows its leave code, holidays show H, weekends are shaded. A count of days off per month is on the right.",
    "## Quick start (5 minutes)",
    "1) Settings: check the leave year start (Jan 1, 2027 by default), hours per workday (8) and your weekend days.",
    "2) Settings: rename the leave types to match your employer (Vacation, Sick, Personal...). Give each a 1-2 letter code, the yearly allowance in HOURS, the accrual method, any hours carried over from last year, and the most you are allowed to carry into next year (leave empty if there is no limit).",
    "3) Settings: the holiday list is pre-filled with the 2027 U.S. federal holidays as observed by OPM for Monday-Friday workers. Replace it with your employer's holiday calendar if it is different - holidays are never counted as leave.",
    "4) Leave Log: delete the 5 example rows (select the cream cells and press Delete) and add your own time off. Use 'Planned' for ideas, 'Approved' once your manager says yes, 'Taken' after it happens, 'Cancelled' to keep a record without counting it.",
    "5) Half days: type the hours in 'Hours override' (for example 4). The override replaces the automatic hours for that row.",
    "## How accrual is estimated",
    "Front-loaded: the full yearly allowance is available on the first day of the leave year.",
    "Per pay period: the allowance is split evenly over your pay periods (Weekly 52, Biweekly 26, Semi-monthly 24, Monthly 12), and the workbook counts how many pay periods have been completed since the leave-year start. For Monthly and Semi-monthly, start the leave year on the 1st of a month.",
    "This is an estimate for planning. Employers round, cap and time accruals differently - always treat your payroll or HR system as the official balance.",
    "## Reading the Balances sheet",
    "Available now = carryover in + accrued so far - taken.",
    "Projected year-end = carryover in + full yearly allowance - taken - planned - approved.",
    "Over-booked: you have planned more than you will have by year end. Use it or lose it: your projected year-end balance is above the max carryover you set, so that many hours could be forfeited - consider scheduling them.",
    "## 'Today'",
    "Settings has an optional 'today' override. Leave it empty to use your computer's date. Type a date to see what your balances will look like on that day (handy for planning a trip months ahead).",
    "## Requirements",
    "Works in Microsoft Excel 2010 or newer (Windows / Mac), Excel for the web, Google Sheets and LibreOffice Calc. No macros. For one person; make a copy per employee if you manage a small team.",
])

# ---- Settings
title(st, "Settings", "Cream cells are yours to edit. Hours are used everywhere; days = hours / hours per workday.")
S = [("Leave year starts on", dt.date(2027, 1, 1), "mmm d, yyyy"),
     ("Use this date as 'today' (optional - empty = today's date)", dt.datetime.strptime(PREVIEW_TODAY, "%Y-%m-%d").date() if PREVIEW_TODAY else None, "mmm d, yyyy"),
     ("Date the workbook uses as today", "=IF(C5=\"\",TODAY(),C5)", "mmm d, yyyy"),
     ("Hours per workday", 8, "0.0"),
     ("Weekend days", "Sat & Sun", None),
     ("Pay frequency (for 'Per pay period' accrual)", "Biweekly", None),
     ("Pay periods per year", '=IF(C9="Weekly",52,IF(C9="Biweekly",26,IF(C9="Semi-monthly",24,12)))', "0"),
     ("Pay periods completed so far", None, "0"),
     ("Weekend code (used by formulas)", '=IF(C8="Sat & Sun",1,IF(C8="Fri & Sat",7,IF(C8="Sun only",11,1)))', "0")]
for i, (lab, val, f) in enumerate(S):
    r = 4 + i
    a = st.cell(row=r, column=2, value=lab); cellf(a, bold=True); a.border = BORDER; a.alignment = Alignment(wrap_text=True, vertical="center")
    b = st.cell(row=r, column=3, value=val); cellf(b, 11, True, DARK); b.border = BORDER
    b.fill = INPUT_FILL if r in (4, 5, 7, 8, 9) else GREY_FILL
    b.alignment = Alignment(horizontal="center")
    if f: b.number_format = f
    st.row_dimensions[r].height = 28
T = "$C$6"
st["C11"] = ('=MAX(0,MIN(C10,IF(C9="Weekly",INT(({t}-C4+1)/7),IF(C9="Biweekly",INT(({t}-C4+1)/14),'
             'IF(C9="Semi-monthly",2*((YEAR({t})-YEAR(C4))*12+MONTH({t})-MONTH(C4)+IF({t}=EOMONTH({t},0),1,0))+IF(AND(DAY({t})>=15,{t}<>EOMONTH({t},0)),1,0),'
             '(YEAR({t})-YEAR(C4))*12+MONTH({t})-MONTH(C4)+IF({t}=EOMONTH({t},0),1,0))))))').format(t="C6")
dv_list(st, '"Sat & Sun,Fri & Sat,Sun only"', "C8")
dv_list(st, '"Weekly,Biweekly,Semi-monthly,Monthly"', "C9")
dvh = DataValidation(type="decimal", operator="between", formula1="1", formula2="24"); st.add_data_validation(dvh); dvh.add("C7")

header_row(st, 15, ["Leave type", "Code", "Yearly allowance (hrs)", "Accrual method", "Carryover in (hrs)", "Max carryover out (hrs)"], start_col=2)
TYPES = [("Vacation", "V", 120, "Per pay period", 16, 40), ("Sick", "S", 40, "Front-loaded", 0, None),
         ("Personal", "P", 16, "Front-loaded", 0, 0), ("Floating Holiday", "F", 8, "Front-loaded", 0, 0),
         (None, None, None, "Front-loaded", None, None), (None, None, None, "Front-loaded", None, None)]
for i, t in enumerate(TYPES):
    for j, v in enumerate(t):
        st.cell(row=16 + i, column=2 + j, value=v)
grid(st, 16, 21, 2, 7, inputs=(2, 3, 4, 5, 6, 7), fmt={4: "0.0", 6: "0.0", 7: "0.0"}, center=(3, 4, 5, 6, 7))
dv_list(st, '"Front-loaded,Per pay period"', "E16:E21")

header_row(st, 24, ["Holiday", "Date (observed)"], start_col=2)
HOL = [("New Year's Day", (1, 1)), ("Martin Luther King Jr. Birthday", (1, 18)), ("Washington's Birthday", (2, 15)),
       ("Memorial Day", (5, 31)), ("Juneteenth (observed)", (6, 18)), ("Independence Day (observed)", (7, 5)),
       ("Labor Day", (9, 6)), ("Columbus Day", (10, 11)), ("Veterans Day", (11, 11)), ("Thanksgiving Day", (11, 25)),
       ("Christmas Day (observed)", (12, 24))]
for i in range(20):
    r = 25 + i
    if i < len(HOL):
        st.cell(row=r, column=2, value=HOL[i][0]); st.cell(row=r, column=3, value=dt.date(2027, *HOL[i][1]))
grid(st, 25, 44, 2, 3, inputs=(2, 3), fmt={3: "ddd, mmm d, yyyy"}, center=(3,))
st["B46"] = "Pre-filled: 2027 U.S. federal holidays (observed dates for Mon-Fri workers, per OPM). Replace with your employer's holidays."
st["B46"].font = font(False, size=9, italic=True, color="6B7280")
widths(st, {"A": 3, "B": 46, "C": 18, "D": 20, "E": 18, "F": 18, "G": 20})
landscape(st)
HOLR = "Settings!$C$25:$C$44"
WK = "Settings!$C$12"

# ---- Leave Log
title(lg, "Leave Log", "Type in the cream columns. Workdays skip weekends and the holidays listed in Settings.")
H = ["#", "Start date", "End date", "Leave type", "Status", "Hours override", "Note", "Workdays", "Hours", "Days", "Code", "Month", "Upcoming"]
header_row(lg, 5, H)
EX = [(dt.date(2027, 2, 12), dt.date(2027, 2, 16), "Vacation", "Taken", None, "Long weekend trip"),
      (dt.date(2027, 3, 9), dt.date(2027, 3, 9), "Sick", "Taken", 4, "Half day - dentist"),
      (dt.date(2027, 5, 27), dt.date(2027, 6, 4), "Vacation", "Approved", None, "Family vacation"),
      (dt.date(2027, 7, 2), dt.date(2027, 7, 2), "Floating Holiday", "Approved", None, "4th of July bridge day"),
      (dt.date(2027, 12, 27), dt.date(2027, 12, 31), "Vacation", "Planned", None, "Year-end break")]
for i in range(N):
    r = L1 + i
    lg.cell(row=r, column=1, value=i + 1)
    if i < len(EX):
        for col, v in zip((2, 3, 4, 5, 6, 7), EX[i]):
            lg.cell(row=r, column=col, value=v)
    lg.cell(row=r, column=8, value='=IF(OR(B{r}="",C{r}=""),"",IF(C{r}<B{r},"Check dates",NETWORKDAYS.INTL(B{r},C{r},{wk},{h})))'.format(r=r, wk=WK, h=HOLR))
    lg.cell(row=r, column=9, value='=IF(OR(H{r}="",H{r}="Check dates"),"",IF(F{r}<>"",F{r},H{r}*Settings!$C$7))'.format(r=r))
    lg.cell(row=r, column=10, value='=IF(I{r}="","",I{r}/Settings!$C$7)'.format(r=r))
    lg.cell(row=r, column=11, value='=IF(OR(D{r}="",E{r}="Cancelled",B{r}=""),"",IFERROR(INDEX(Settings!$C$16:$C$21,MATCH(D{r},Settings!$B$16:$B$21,0)),""))'.format(r=r))
    lg.cell(row=r, column=12, value='=IF(B{r}="","",TEXT(B{r},"mmm"))'.format(r=r))
    lg.cell(row=r, column=13, value='=IF(OR(B{r}="",E{r}="Cancelled"),"",IF(B{r}>=Settings!$C$6,B{r},""))'.format(r=r))
grid(lg, L1, L2, 1, 13, inputs=(2, 3, 4, 5, 6, 7), fmt={2: "ddd, mmm d, yyyy", 3: "ddd, mmm d, yyyy", 6: "0.0", 9: "0.0", 10: "0.0#"}, center=(1, 5, 6, 8, 9, 10, 11, 12))
for r in range(L1, L2 + 1):
    for cc in (2, 3): lg.cell(row=r, column=cc).fill = INPUT_FILL
dv_list(lg, "Settings!$B$16:$B$21", "D%d:D%d" % (L1, L2))
dv_list(lg, '"Planned,Approved,Taken,Cancelled"', "E%d:E%d" % (L1, L2))
dvd = DataValidation(type="date", operator="greaterThan", formula1="1", allow_blank=True); lg.add_data_validation(dvd); dvd.add("B%d:C%d" % (L1, L2))
for s, f in (("Taken", GREEN_FILL), ("Approved", BLUE_FILL), ("Planned", AMBER_FILL)):
    lg.conditional_formatting.add("E%d:E%d" % (L1, L2), FormulaRule(formula=['$E%d="%s"' % (L1, s)], fill=f))
lg.conditional_formatting.add("B%d:K%d" % (L1, L2), FormulaRule(formula=['$E%d="Cancelled"' % L1], font=Font(strike=True, color="9CA3AF")))
lg.conditional_formatting.add("H%d:H%d" % (L1, L2), FormulaRule(formula=['$H%d="Check dates"' % L1], fill=RED_FILL))
widths(lg, {"A": 5, "B": 17, "C": 17, "D": 18, "E": 12, "F": 10, "G": 30, "H": 11, "I": 9, "J": 8, "K": 7, "L": 8, "M": 10})
lg.column_dimensions["M"].hidden = True
lg.freeze_panes = "B6"; lg.auto_filter.ref = "A5:L%d" % L2; landscape(lg); lg.print_title_rows = "5:5"

# ---- Balances
title(bl, "Balances", "Hours by leave type. Updates from Settings and the Leave Log.")
bl["H2"] = '="As of "&TEXT(Settings!C6,"mmm d, yyyy")&"  ·  pay periods completed: "&Settings!C11&" of "&Settings!C10'
bl["H2"].font = font(False, bold=True, color=DARK)
D = "%s!$%s$%d:$%s$%d"
LD = D % (LOG, "D", L1, "D", L2); LE = D % (LOG, "E", L1, "E", L2); LI = D % (LOG, "I", L1, "I", L2)
HB = ["Leave type", "Yearly allowance", "Carryover in", "Accrued so far", "Taken", "Approved", "Planned",
      "Available now", "Projected year-end", "Available now (days)", "Projected (days)", "Status"]
header_row(bl, 8, HB, start_col=2)
for i in range(6):
    r = 9 + i; s = 16 + i
    bl.cell(row=r, column=2, value='=IF(Settings!B{s}="","",Settings!B{s})'.format(s=s))
    bl.cell(row=r, column=3, value='=IF(B{r}="","",N(Settings!D{s}))'.format(r=r, s=s))
    bl.cell(row=r, column=4, value='=IF(B{r}="","",N(Settings!F{s}))'.format(r=r, s=s))
    bl.cell(row=r, column=5, value='=IF(B{r}="","",IF(Settings!E{s}="Per pay period",C{r}*Settings!$C$11/Settings!$C$10,C{r}))'.format(r=r, s=s))
    for col, stt in ((6, "Taken"), (7, "Approved"), (8, "Planned")):
        bl.cell(row=r, column=col, value='=IF(B{r}="","",SUMIFS({I},{D},B{r},{E},"{st}"))'.format(r=r, I=LI, D=LD, E=LE, st=stt))
    bl.cell(row=r, column=9, value='=IF(B{r}="","",D{r}+E{r}-F{r})'.format(r=r))
    bl.cell(row=r, column=10, value='=IF(B{r}="","",D{r}+C{r}-F{r}-G{r}-H{r})'.format(r=r))
    bl.cell(row=r, column=11, value='=IF(B{r}="","",I{r}/Settings!$C$7)'.format(r=r))
    bl.cell(row=r, column=12, value='=IF(B{r}="","",J{r}/Settings!$C$7)'.format(r=r))
    bl.cell(row=r, column=13, value='=IF(B{r}="","",IF(J{r}<0,"Over-booked by "&TEXT(-J{r},"0.0")&" hrs",IF(AND(Settings!G{s}<>"",J{r}>Settings!G{s}),"Use it or lose it: "&TEXT(J{r}-Settings!G{s},"0.0")&" hrs","OK")))'.format(r=r, s=s))
grid(bl, 9, 14, 2, 13, fmt={c: "0.0" for c in range(3, 13)}, center=tuple(range(3, 14)))
bl.conditional_formatting.add("M9:M14", FormulaRule(formula=['LEFT($M9,4)="Over"'], fill=RED_FILL, font=Font(bold=True, color="9B1C1C")))
bl.conditional_formatting.add("M9:M14", FormulaRule(formula=['LEFT($M9,3)="Use"'], fill=AMBER_FILL, font=Font(bold=True)))
bl.conditional_formatting.add("M9:M14", FormulaRule(formula=['$M9="OK"'], fill=GREEN_FILL))
kpi(bl, 4, 2, "Total hours taken", "=SUM(F9:F14)")
kpi(bl, 4, 3, "Approved + planned (hrs)", "=SUM(G9:H14)")
kpi(bl, 4, 4, "Available now (hrs)", "=SUM(I9:I14)")
kpi(bl, 4, 5, "Projected year-end (hrs)", "=SUM(J9:J14)")
kpi(bl, 4, 6, "Days off taken", "=SUM(F9:F14)/Settings!C7")
kpi(bl, 4, 7, "Next time off", '=IF(COUNT(%s)=0,"-",MIN(%s))' % (D % (LOG, "M", L1, "M", L2), D % (LOG, "M", L1, "M", L2)), "mmm d, yyyy")
ch = BarChart(); ch.type = "bar"; ch.grouping = "stacked"; ch.overlap = 100
ch.title = "Hours: taken vs booked vs projected left"
for col in (6, 7, 8, 10):
    ch.add_data(Reference(bl, min_col=col, min_row=8, max_row=12), titles_from_data=True)
ch.set_categories(Reference(bl, min_col=2, min_row=9, max_row=12))
ch.height = 7.5; ch.width = 18
bl.add_chart(ch, "B17")
widths(bl, {"A": 3, "B": 18, "C": 14, "D": 13, "E": 13, "F": 11, "G": 15, "H": 11, "I": 13, "J": 14, "K": 13, "L": 13, "M": 30})
landscape(bl); bl.page_setup.fitToHeight = 1

# ---- Year Calendar
title(cal, '=TEXT(Settings!C4,"yyyy")&" Time-Off Calendar"', "Leave codes on workdays you take off · H = holiday · shaded = weekend · cancelled entries are ignored")
cal["A1"].value = '="Time-Off Calendar  ·  "&TEXT(Settings!C4,"mmm d, yyyy")&" - "&TEXT(EDATE(Settings!C4,12)-1,"mmm d, yyyy")'
cal.cell(row=4, column=1, value="Month")
for d in range(1, 32): cal.cell(row=4, column=1 + d, value=d)
cal.cell(row=4, column=33, value="Days off")
cal.cell(row=4, column=34, value="Holidays")
header_row(cal, 4, [cal.cell(row=4, column=c).value for c in range(1, 35)])
LB = D % (LOG, "B", L1, "B", L2); LC = D % (LOG, "C", L1, "C", L2); LK = D % (LOG, "K", L1, "K", L2)
for m in range(12):
    r = 5 + m
    a = cal.cell(row=r, column=1, value='=EDATE(Settings!$C$4,%d)' % m); a.number_format = "mmm yyyy"
    for d in range(1, 32):
        c = cal.cell(row=r, column=1 + d)
        dte = 'DATE(YEAR($A{r}),MONTH($A{r}),{d})'.format(r=r, d=d)
        c.value = ('=IF(DAY({x})<>{d},"",IF(COUNTIF({h},{x})>0,"H",IF(NETWORKDAYS.INTL({x},{x},{wk})=0,"",'
                   'IFERROR(INDEX({k},MATCH(1,INDEX(({b}<={x})*({c}>={x})*({k}<>""),0),0)),""))))').format(
            x=dte, d=d, h=HOLR, wk=WK, k=LK, b=LB, c=LC)
    cal.cell(row=r, column=33, value='=COUNTIF(B{r}:AF{r},"?*")-COUNTIF(B{r}:AF{r},"H")'.format(r=r))
    cal.cell(row=r, column=34, value='=COUNTIF(B{r}:AF{r},"H")'.format(r=r))
grid(cal, 5, 16, 1, 34, center=tuple(range(2, 35)))
for r in range(5, 17):
    for cc in range(1, 35): cal.cell(row=r, column=cc).fill = PatternFill(fill_type=None)
for r in range(5, 17):
    cal.cell(row=r, column=1).font = font(False, bold=True, color=DARK); cal.row_dimensions[r].height = 24
cal.cell(row=17, column=32, value="Total"); cal.cell(row=17, column=33, value="=SUM(AG5:AG16)"); cal.cell(row=17, column=34, value="=SUM(AH5:AH16)")
for cc in (32, 33, 34):
    cal.cell(row=17, column=cc).font = font(False, bold=True); cal.cell(row=17, column=cc).alignment = Alignment(horizontal="center")
RNG = "B5:AF16"
cal.conditional_formatting.add(RNG, FormulaRule(formula=['B$4>DAY(EOMONTH($A5,0))'], fill=PatternFill("solid", fgColor="9CA3AF")))
cal.conditional_formatting.add(RNG, FormulaRule(formula=['B5="H"'], fill=PatternFill("solid", fgColor="F8D7DA"), font=Font(bold=True, color="9B1C1C")))
cal.conditional_formatting.add(RNG, FormulaRule(formula=['AND(B5<>"",B5<>"H")'], fill=PatternFill("solid", fgColor=CORN), font=Font(bold=True, color=DARK)))
cal.conditional_formatting.add(RNG, FormulaRule(formula=['NETWORKDAYS.INTL(DATE(YEAR($A5),MONTH($A5),B$4),DATE(YEAR($A5),MONTH($A5),B$4),%s)=0' % WK], fill=PatternFill("solid", fgColor="D1D5DB")))
cal.column_dimensions["A"].width = 11
for c in range(2, 33): cal.column_dimensions[cal.cell(row=4, column=c).column_letter].width = 4.2
cal.column_dimensions["AG"].width = 9; cal.column_dimensions["AH"].width = 9
cal["A19"] = "Legend:"; cal["A19"].font = font(False, bold=True)
for i in range(6):
    cal.cell(row=19 + i, column=2, value='=IF(Settings!C%d="","",Settings!C%d)' % (16 + i, 16 + i)).alignment = Alignment(horizontal="center")
    cal.merge_cells(start_row=19 + i, start_column=3, end_row=19 + i, end_column=8)
    cal.cell(row=19 + i, column=3, value='=IF(Settings!B%d="","","= "&Settings!B%d)' % (16 + i, 16 + i))
cal.freeze_panes = "B5"; landscape(cal); cal.page_setup.fitToHeight = 1

wb.save(OUT)
print("saved", OUT)
