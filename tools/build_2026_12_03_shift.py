"""Employee Shift Schedule & Timesheet (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.styles import Alignment
from common import *

OUT = sys.argv[1]
D = dt.date
NEMP, NSH, NT = 30, 15, 1000
wb = Workbook()
hw = wb.active; hw.title = "How to Use"
howto(hw, "Employee Shift Schedule & Timesheet – How to Use", [
    "## What this file does",
    "Plan a weekly staff rota with shift codes, see scheduled hours and estimated labor cost per person and per day, log actual clock-in / clock-out times, and get a weekly hours & estimated gross pay summary. Built for small teams (up to 30 employees).",
    "Light-yellow cells are for your input. White cells contain formulas – please don't type over them.",
    "## 1. Settings",
    "Enter your business name and the first day (e.g. Monday) of the week you are scheduling. Set the weekly overtime threshold in hours (default 40) and the overtime pay multiplier (default 1.5).",
    "Overtime rules differ by country, state and job type – some places use daily limits too. Set these values to match the rules that apply to you; this template only does the arithmetic.",
    "Shift presets: give each shift a short code, start time, end time and unpaid break (minutes). Paid hours calculate automatically, including overnight shifts (e.g. 22:00 to 06:00). Use code OFF for days off.",
    "## 2. Employees",
    "One row per team member: name, role, hourly rate, max hours per week they want / are allowed, phone and notes. Names feed every drop-down.",
    "## 3. Weekly Schedule",
    "Employee names appear automatically from the Employees sheet. Pick a shift code for each day from the drop-down. The sheet shows dates for the week, total scheduled hours, overtime hours, estimated labor cost and a flag when someone is scheduled over their max hours.",
    "The bottom rows show staff count and scheduled hours per day, so you can spot under-staffed days. Tip: to keep past weeks, right-click the sheet tab > Move or Copy > Create a copy, then change the week start date in Settings for the new week.",
    "## 4. Timesheet",
    "Log actual hours worked: date, employee, clock in, clock out, unpaid break minutes. Hours worked and the week it belongs to calculate automatically. Enter times like 9:00 or 17:30.",
    "## 5. Weekly Payroll Summary",
    "Enter any week start date in B3. For each employee you'll see hours logged that week, regular vs overtime hours, estimated gross pay and how actual hours compare with this week's schedule.",
    "Pay figures are estimates before taxes, deductions, tips or benefits – use your payroll provider or accountant for final payroll.",
    "## Tips",
    "Sample data is for demonstration – select the yellow cells and press Delete to clear them. Don't delete whole rows, or formulas may break.",
    "Capacity: 30 employees, 15 shift presets, 1,000 timesheet entries.",
    "Works in Microsoft Excel 2010+ (Windows/Mac), Excel for the web, Google Sheets and LibreOffice Calc. Currency format is $; change the cell format if you use another currency.",
    "Made by Corn_Can. For personal / single-business use – please don't resell or share the file.",
])

# Settings
st = wb.create_sheet("Settings")
title(st, "Settings", "Week, overtime rules and shift presets.")
opts = [("Business name", "Sunny Side Cafe", None), ("Week start date", D(2027, 1, 4), "ddd, mmm d, yyyy"),
        ("Weekly overtime threshold (hours)", 40, None), ("Overtime pay multiplier", 1.5, "0.0#")]
for i, (k, v, f) in enumerate(opts):
    a = st.cell(4 + i, 1, k); a.font = font(bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = st.cell(4 + i, 2, v); b.fill = INPUT_FILL; b.border = BORDER
    if f: b.number_format = f
header_row(st, 10, ["Shift Code", "Start", "End", "Unpaid Break (min)", "Paid Hours", "Description"])
T = dt.time
presets = [("OPEN", T(6, 30), T(14, 30), 30, "Opening shift"), ("MID", T(10, 0), T(18, 0), 30, "Mid shift"),
           ("CLOSE", T(14, 0), T(22, 0), 30, "Closing shift"), ("SHORT", T(11, 0), T(15, 0), 0, "Lunch rush"),
           ("NIGHT", T(22, 0), T(6, 0), 30, "Overnight"), ("OFF", None, None, None, "Day off")]
for i in range(NSH):
    r = 11 + i
    v = presets[i] if i < len(presets) else (None,) * 5
    for j, x in enumerate([v[0], v[1], v[2], v[3]]):
        c = st.cell(r, j + 1, x); c.fill = INPUT_FILL; c.border = BORDER
        if j in (1, 2): c.number_format = "h:mm"
    c = st.cell(r, 5, f'=IF(AND(ISNUMBER(B{r}),ISNUMBER(C{r})),ROUND(MOD(C{r}-B{r},1)*24-N(D{r})/60,2),0)')
    c.border = BORDER; c.number_format = "0.00"
    c = st.cell(r, 6, v[4]); c.fill = INPUT_FILL; c.border = BORDER
widths(st, {"A": 34, "B": 20, "C": 10, "D": 18, "E": 12, "F": 22})
SH0, SH1 = 11, 10 + NSH
CODES = f"Settings!$A${SH0}:$A${SH1}"; HRS = f"Settings!$E${SH0}:$E${SH1}"
WEEK, OTH, OTM = "Settings!$B$5", "Settings!$B$6", "Settings!$B$7"

# Employees
em = wb.create_sheet("Employees")
title(em, "Employees", "One row per team member. Names feed all drop-downs.")
header_row(em, 4, ["Name", "Role", "Hourly Rate", "Max Hours / Week", "Phone", "Notes"])
emps = [("Alex", "Shift Lead", 19.5, 45, "555-0101", "Opening keys"), ("Jordan", "Barista", 16, 32, "555-0102", None),
        ("Sam", "Barista", 16, 25, "555-0103", "Student – no Tue"), ("Riley", "Cook", 18, 40, "555-0104", None),
        ("Casey", "Cashier", 15.5, 20, "555-0105", "Weekends preferred")]
for i in range(NEMP):
    r = 5 + i
    v = emps[i] if i < len(emps) else (None,) * 6
    for j, x in enumerate(v):
        c = em.cell(r, j + 1, x); c.fill = INPUT_FILL; c.border = BORDER
    em.cell(r, 3).number_format = '"$"#,##0.00'
widths(em, {"A": 18, "B": 16, "C": 13, "D": 16, "E": 14, "F": 28})
em.freeze_panes = "A5"
EMPS = f"Employees!$A$5:$A${4+NEMP}"

# Weekly schedule
ws = wb.create_sheet("Weekly Schedule")
ws["A1"] = '=IF(Settings!$B$4="","Weekly Schedule",Settings!$B$4&" – Weekly Schedule")'
ws["A1"].font = font(size=18, bold=True, color=DARK); ws.row_dimensions[1].height = 30
ws["A2"] = '="Week of "&TEXT(Settings!$B$5,"mmm d, yyyy")&" – "&TEXT(Settings!$B$5+6,"mmm d, yyyy")'
ws["A2"].font = font(size=11, italic=True, color="6B7280")
heads = ["Employee", "Role"] + [None] * 7 + ["Sched. Hours", "OT Hours", "Est. Labor Cost", "Max Hours", "Check"]
header_row(ws, 4, heads)
for d in range(7):
    c = ws.cell(4, 3 + d, f'=TEXT({WEEK}+{d},"ddd")&CHAR(10)&TEXT({WEEK}+{d},"m/d")')
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.row_dimensions[4].height = 34
sched = [["OPEN", "OPEN", "OPEN", "OPEN", "OPEN", "SHORT", "OFF"],
         ["MID", "MID", "OFF", "CLOSE", "CLOSE", "MID", "OFF"],
         ["CLOSE", "OFF", "SHORT", "OFF", "CLOSE", "CLOSE", "OPEN"],
         ["MID", "MID", "MID", "MID", "OFF", "OPEN", "OFF"],
         ["OFF", "OFF", "OFF", "SHORT", "OFF", "OPEN", "MID"]]
R0 = 5
for i in range(NEMP):
    r = R0 + i; er = 5 + i
    c = ws.cell(r, 1, f'=IF(Employees!A{er}="","",Employees!A{er})'); c.border = BORDER; c.font = font(bold=True)
    c = ws.cell(r, 2, f'=IF(Employees!B{er}="","",Employees!B{er})'); c.border = BORDER
    for d in range(7):
        c = ws.cell(r, 3 + d, sched[i][d] if i < len(sched) else None)
        c.fill = INPUT_FILL; c.border = BORDER; c.alignment = Alignment(horizontal="center")
    c = ws.cell(r, 10, f'=IF(A{r}="","",SUMPRODUCT(SUMIF({CODES},C{r}:I{r},{HRS})))'); c.number_format = "0.00"
    c = ws.cell(r, 11, f'=IF(A{r}="","",MAX(0,J{r}-{OTH}))'); c.number_format = "0.00"
    c = ws.cell(r, 12, f'=IF(A{r}="","",N(Employees!C{er})*(J{r}-K{r})+N(Employees!C{er})*{OTM}*K{r})'); c.number_format = '"$"#,##0.00'
    c = ws.cell(r, 13, f'=IF(Employees!D{er}="","",Employees!D{er})')
    c = ws.cell(r, 14, f'=IF(A{r}="","",IF(AND(ISNUMBER(M{r}),J{r}>M{r}),"Over max",IF(K{r}>0,"Overtime","OK")))')
    for col in range(10, 15): ws.cell(r, col).border = BORDER
RL = R0 + NEMP - 1
tr = RL + 1
labels = [("Staff working", 'COUNTIFS({c}{a}:{c}{b},"<>",{c}{a}:{c}{b},"<>OFF")'),
          ("Scheduled hours", 'SUMPRODUCT(SUMIF(' + CODES + ',{c}{a}:{c}{b},' + HRS + '))')]
for k, (lab, f) in enumerate(labels):
    r = tr + k
    c = ws.cell(r, 1, lab); c.font = font(bold=True, color="FFFFFF"); c.fill = HEAD_FILL; c.border = BORDER
    ws.cell(r, 2).fill = HEAD_FILL
    for d in range(7):
        col = chr(ord("C") + d)
        c = ws.cell(r, 3 + d, "=" + f.format(c=col, a=R0, b=RL)); c.font = font(bold=True); c.fill = CORN_FILL; c.border = BORDER
        c.alignment = Alignment(horizontal="center"); c.number_format = "0" if k == 0 else "0.0"
r = tr + 1
for col, f, nf in ((10, f"=SUM(J{R0}:J{RL})", "0.00"), (11, f"=SUM(K{R0}:K{RL})", "0.00"), (12, f"=SUM(L{R0}:L{RL})", '"$"#,##0.00')):
    c = ws.cell(r, col, f); c.font = font(bold=True); c.fill = CORN_FILL; c.border = BORDER; c.number_format = nf
c = ws.cell(tr, 12, "Week total"); c.font = font(bold=True); c.alignment = Alignment(horizontal="center")
dv = DataValidation(type="list", formula1=CODES, allow_blank=True); ws.add_data_validation(dv); dv.add(f"C{R0}:I{RL}")
rng = f"N{R0}:N{RL}"
ws.conditional_formatting.add(rng, FormulaRule(formula=[f'N{R0}="Over max"'], fill=RED_FILL))
ws.conditional_formatting.add(rng, FormulaRule(formula=[f'N{R0}="Overtime"'], fill=AMBER_FILL))
ws.conditional_formatting.add(rng, FormulaRule(formula=[f'N{R0}="OK"'], fill=GREEN_FILL))
ws.conditional_formatting.add(f"C{R0}:I{RL}", FormulaRule(formula=[f'C{R0}="OFF"'], fill=GREY_FILL))
widths(ws, {"A": 16, "B": 13, **{chr(ord("C") + d): 9 for d in range(7)}, "J": 11, "K": 10, "L": 14, "M": 10, "N": 11})
ws.freeze_panes = "C5"; landscape(ws)

# Timesheet
ts = wb.create_sheet("Timesheet")
title(ts, "Timesheet", "Log actual clock-in / clock-out. Overnight shifts are handled automatically.")
header_row(ts, 4, ["Date", "Employee", "Clock In", "Clock Out", "Unpaid Break (min)", "Hours Worked", "Week Of", "Notes"])
logs = [(D(2027, 1, 4), "Alex", T(6, 28), T(14, 40), 30, None), (D(2027, 1, 4), "Jordan", T(10, 0), T(18, 15), 30, "Stayed for delivery"),
        (D(2027, 1, 4), "Sam", T(14, 0), T(22, 0), 30, None), (D(2027, 1, 5), "Alex", T(6, 30), T(14, 30), 30, None),
        (D(2027, 1, 5), "Riley", T(10, 0), T(18, 0), 30, None), (D(2027, 1, 7), "Casey", T(11, 0), T(15, 0), 0, None)]
for i in range(NT):
    r = 5 + i
    v = logs[i] if i < len(logs) else (None,) * 6
    for j, x in zip((1, 2, 3, 4, 5, 8), v):
        c = ts.cell(r, j, x); c.fill = INPUT_FILL; c.border = BORDER
    ts.cell(r, 1).number_format = "ddd, mmm d, yyyy"
    ts.cell(r, 3).number_format = ts.cell(r, 4).number_format = "h:mm"
    c = ts.cell(r, 6, f'=IF(AND(ISNUMBER(C{r}),ISNUMBER(D{r})),ROUND(MOD(D{r}-C{r},1)*24-N(E{r})/60,2),"")'); c.number_format = "0.00"; c.border = BORDER
    c = ts.cell(r, 7, f'=IF(ISNUMBER(A{r}),A{r}-MOD(A{r}-{WEEK},7),"")'); c.number_format = "mmm d, yyyy"; c.border = BORDER
dv = DataValidation(type="list", formula1=EMPS, allow_blank=True); ts.add_data_validation(dv); dv.add(f"B5:B{4+NT}")
widths(ts, {"A": 18, "B": 16, "C": 10, "D": 10, "E": 14, "F": 12, "G": 14, "H": 28})
ts.freeze_panes = "A5"

# Payroll summary
ps = wb.create_sheet("Weekly Payroll Summary")
title(ps, "Weekly Hours & Pay Summary", "Estimates before taxes and deductions.")
ps["A3"] = "Week start date:"; ps["A3"].font = font(bold=True)
ps["B3"] = "=Settings!B5"; ps["B3"].fill = INPUT_FILL; ps["B3"].number_format = "ddd, mmm d, yyyy"; ps["B3"].border = BORDER
ps["D3"] = "Tip: type any week start date over the formula in B3 to look at a past week."
ps["D3"].font = font(italic=True, color="6B7280", size=9)
header_row(ps, 5, ["Employee", "Hourly Rate", "Hours Logged", "Regular Hours", "OT Hours", "Est. Gross Pay", "Scheduled (this week's rota)", "Logged vs Scheduled"])
TSN, TSH, TSW = f"Timesheet!$B$5:$B${4+NT}", f"Timesheet!$F$5:$F${4+NT}", f"Timesheet!$G$5:$G${4+NT}"
for i in range(NEMP):
    r = 6 + i; er = 5 + i
    fs = [f'=IF(Employees!A{er}="","",Employees!A{er})',
          f'=IF(A{r}="","",N(Employees!C{er}))',
          f'=IF(A{r}="","",SUMIFS({TSH},{TSN},A{r},{TSW},$B$3))',
          f'=IF(A{r}="","",MIN(C{r},{OTH}))',
          f'=IF(A{r}="","",MAX(0,C{r}-{OTH}))',
          f'=IF(A{r}="","",B{r}*D{r}+B{r}*{OTM}*E{r})',
          f"=IF(A{r}=\"\",\"\",IF($B$3={WEEK},'Weekly Schedule'!J{R0+i},\"–\"))",
          f'=IF(OR(A{r}="",NOT(ISNUMBER(G{r}))),"",C{r}-G{r})']
    for j, f in enumerate(fs):
        c = ps.cell(r, j + 1, f); c.border = BORDER
        c.number_format = '"$"#,##0.00' if j in (1, 5) else "0.00"
    ps.cell(r, 1).font = font(bold=True)
r = 6 + NEMP
c = ps.cell(r, 1, "Total"); c.font = font(bold=True); c.fill = CORN_FILL; c.border = BORDER
for col, L in ((3, "C"), (4, "D"), (5, "E"), (6, "F")):
    c = ps.cell(r, col, f"=SUM({L}6:{L}{r-1})"); c.font = font(bold=True); c.fill = CORN_FILL; c.border = BORDER
    c.number_format = '"$"#,##0.00' if col == 6 else "0.00"
widths(ps, {"A": 18, "B": 19, "C": 13, "D": 13, "E": 10, "F": 15, "G": 16, "H": 14})
ps.freeze_panes = "A6"; landscape(ps)
for s in wb.worksheets: s.sheet_view.showGridLines = s.title in ("Timesheet",)
wb.save(OUT)
