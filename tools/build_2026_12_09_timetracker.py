"""Freelance Time Tracker & Billable Hours Excel template (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, PatternFill
from common import *

OUT = sys.argv[1]
D, T = dt.date, dt.time
N = 500
MONEY = '#,##0.00'
HRS = '0.00'


def grid(ws, r1, r2, c1, c2, input_cols=(), fmt=None):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDER; cell.font = font(size=10)
            cell.alignment = Alignment(vertical="center")
            if c in input_cols:
                cell.fill = INPUT_FILL
            if fmt and c in fmt:
                cell.number_format = fmt[c]


def dv_list(ws, formula, rng):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True)
    ws.add_data_validation(dv); dv.add(rng)


def kpi(ws, r, c, label, formula, fmtc):
    a = ws.cell(row=r, column=c, value=label)
    a.font = font(size=10, bold=True, color="FFFFFF"); a.fill = HEAD_FILL
    a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    b = ws.cell(row=r + 1, column=c, value=formula)
    b.font = font(size=16, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center"); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 30; ws.row_dimensions[r + 1].height = 34


wb = Workbook()
hw = wb.active; hw.title = "How to Use"
st = wb.create_sheet("Setup"); lg = wb.create_sheet("Time Log"); wk = wb.create_sheet("Weekly Timesheet")
cs = wb.create_sheet("Client Summary"); db = wb.create_sheet("Dashboard")

howto(hw, "Freelance Time Tracker & Billable Hours – How to Use", [
    "## What's inside (6 sheets)",
    "How to Use – this page.",
    "Setup – your name, default hourly rate, time rounding (e.g. 15 minutes) and a client list with each client's hourly rate (up to 20 clients).",
    "Time Log – one row per work session: date, client, project, task, start & end time (or type hours directly), break minutes, billable yes/no and invoiced yes/no. Hours, rate and amount are calculated for you. 500 rows.",
    "Weekly Timesheet – pick any date and get a Monday–Sunday timesheet of hours per client, with daily and weekly totals and billable hours. Print it or send it to a client.",
    "Client Summary – hours, billable %, amount earned, amount already invoiced and amount NOT yet invoiced for every client, for one month or all time, plus the last date you worked for them.",
    "Dashboard – hours, billable hours, billable %, billable amount and effective hourly rate for the month you choose, total not yet invoiced, and a 12-month chart of hours and earnings.",
    "## Quick start",
    "1. On Setup, type your default hourly rate and add your clients with their rates. Leave a client's rate blank to use the default rate.",
    "2. Delete the example rows on Time Log (select the yellow cells → Delete) – don't delete whole rows or columns.",
    "3. Log your time: pick the client from the drop-down, then either type Start and End times (e.g. 9:00 and 12:30) or type the hours directly in 'Hours (manual)'. Manual hours win if both are filled in.",
    "4. Set Billable to No for admin, pitching or unpaid work – it still counts in your total hours but not in billable amount.",
    "5. When you send an invoice, set Invoiced to Yes and write the invoice number. Client Summary and Dashboard then show exactly what's left to bill.",
    "6. Weekly Timesheet: type any date of the week you want in the yellow cell – the sheet snaps to that week's Monday.",
    "## How the numbers work",
    "Hours = (End − Start) − Break minutes, rounded to the nearest rounding step on Setup (0 = no rounding). Sessions that pass midnight (e.g. 22:00 → 01:00) are handled.",
    "Rate = the client's rate from Setup, or your default rate if the client has none. Amount = Hours × Rate for billable rows.",
    "Effective hourly rate = billable amount ÷ ALL hours logged (billable and non-billable) – a quick way to see what your time is really worth.",
    "Amounts are in whatever currency you work in – the template doesn't add a currency symbol.",
    "## Works with",
    "Microsoft Excel 2010 or later (Windows/Mac), Excel on the web, Google Sheets (File → Import) and LibreOffice Calc. No macros.",
    "Made by Corn_Can. For personal and business use; please don't resell the file.",
])

# ---------------- Setup
title(st, "Setup", "Yellow cells are inputs.")
for i, (k, v, f) in enumerate([("Your name / business", "Alex Morgan Design", "@"), ("Default hourly rate", 60, MONEY),
                               ("Round time to (minutes, 0 = none)", 15, "0")]):
    a = st.cell(row=4 + i, column=1, value=k); a.font = font(bold=True); a.border = BORDER
    b = st.cell(row=4 + i, column=2, value=v); b.fill = INPUT_FILL; b.border = BORDER; b.number_format = f
    b.font = font(size=12, bold=True)
dv = DataValidation(type="list", formula1='"0,5,6,10,15,30"', allow_blank=False); st.add_data_validation(dv); dv.add("B6")
header_row(st, 9, ["Client", "Hourly rate", "Contact / email", "Notes"])
clients = [("Brightside Bakery", 55, "orders@brightside.example", "Monthly retainer"),
           ("Northwind Studio", 75, "pm@northwind.example", "Web projects"),
           ("Lumen Health", None, "", "Uses default rate")]
for i in range(20):
    r = 10 + i
    if i < len(clients):
        for j, v in enumerate(clients[i]):
            st.cell(row=r, column=1 + j, value=v)
grid(st, 10, 29, 1, 4, input_cols=(1, 2, 3, 4), fmt={2: MONEY})
widths(st, {"A": 34, "B": 22, "C": 30, "D": 26})
landscape(st)

# ---------------- Time Log
title(lg, "Time Log", "One row per work session. Yellow = input, white = calculated.")
hdr = ["Date", "Client", "Project", "Task / description", "Start", "End", "Break (min)", "Hours (manual)",
       "Hours", "Billable?", "Rate", "Amount", "Invoiced?", "Invoice #", "Month key", "Week (Mon)"]
header_row(lg, 4, hdr)
ex = [
    (D(2027, 1, 4), "Brightside Bakery", "Menu redesign", "Layout drafts", T(9, 0), T(12, 10), 10, None, "Yes", "Yes", "INV-031"),
    (D(2027, 1, 4), "Northwind Studio", "Website", "Client call + notes", T(13, 30), T(14, 20), 0, None, "Yes", "No", ""),
    (D(2027, 1, 5), "Northwind Studio", "Website", "Homepage build", T(22, 0), T(1, 0), 0, None, "Yes", "No", ""),
    (D(2027, 1, 6), "Lumen Health", "Brochure", "Copy edits", None, None, None, 1.5, "Yes", "No", ""),
    (D(2027, 1, 7), "Brightside Bakery", "Menu redesign", "Revisions round 2", T(10, 0), T(11, 40), 0, None, "Yes", "Yes", "INV-031"),
    (D(2027, 1, 8), "Northwind Studio", "Admin", "Proposal for phase 2 (unpaid)", T(15, 0), T(16, 0), 0, None, "No", "No", ""),
]
for i, e in enumerate(ex):
    r = 5 + i
    for j, col in enumerate([1, 2, 3, 4, 5, 6, 7, 8, 10, 13, 14]):
        lg.cell(row=r, column=col, value=e[j])
for r in range(5, 5 + N):
    raw = f"(MOD(F{r}-E{r},1)*24-N(G{r})/60)"
    lg.cell(row=r, column=9, value=(
        f'=IF(ISNUMBER(H{r}),H{r},IF(AND(ISNUMBER(E{r}),ISNUMBER(F{r})),'
        f'IF(Setup!$B$6>0,ROUND({raw}*60/Setup!$B$6,0)*Setup!$B$6/60,{raw}),""))'))
    lg.cell(row=r, column=11, value=(
        f'=IF(B{r}="","",IF(ISNUMBER(INDEX(Setup!$B$10:$B$29,MATCH(B{r},Setup!$A$10:$A$29,0))),'
        f'INDEX(Setup!$B$10:$B$29,MATCH(B{r},Setup!$A$10:$A$29,0)),Setup!$B$5))'))
    lg.cell(row=r, column=11).value = (
        f'=IF(B{r}="","",IFERROR(IF(INDEX(Setup!$B$10:$B$29,MATCH(B{r},Setup!$A$10:$A$29,0))>0,'
        f'INDEX(Setup!$B$10:$B$29,MATCH(B{r},Setup!$A$10:$A$29,0)),Setup!$B$5),Setup!$B$5))')
    lg.cell(row=r, column=12, value=f'=IF(ISNUMBER(I{r}),IF(AND(J{r}="Yes",ISNUMBER(K{r})),ROUND(I{r}*K{r},2),0),"")')
    lg.cell(row=r, column=15, value=f'=IF(ISNUMBER(A{r}),YEAR(A{r})*100+MONTH(A{r}),"")')
    lg.cell(row=r, column=16, value=f'=IF(ISNUMBER(A{r}),A{r}-WEEKDAY(A{r},2)+1,"")')
grid(lg, 5, 4 + N, 1, 16, input_cols=(1, 2, 3, 4, 5, 6, 7, 8, 10, 13, 14),
     fmt={1: "yyyy-mm-dd", 5: "hh:mm", 6: "hh:mm", 7: "0", 8: HRS, 9: HRS, 11: MONEY, 12: MONEY, 15: "0", 16: "yyyy-mm-dd"})
for r in range(5, 5 + N):
    for c in (15, 16):
        lg.cell(row=r, column=c).font = font(size=9, color="9CA3AF")
dv_list(lg, "=Setup!$A$10:$A$29", f"B5:B{4+N}")
dv_list(lg, '"Yes,No"', f"J5:J{4+N}")
dv_list(lg, '"Yes,No"', f"M5:M{4+N}")
rng = f"A5:P{4+N}"
lg.conditional_formatting.add(rng, FormulaRule(formula=['AND($J5="Yes",$M5="No",ISNUMBER($I5))'], fill=AMBER_FILL))
lg.conditional_formatting.add(rng, FormulaRule(formula=['$M5="Yes"'], fill=GREEN_FILL))
lg.conditional_formatting.add(rng, FormulaRule(formula=['$J5="No"'], fill=GREY_FILL))
lg.freeze_panes = "C5"
lg.auto_filter.ref = f"A4:P{4+N}"
widths(lg, {"A": 12, "B": 20, "C": 16, "D": 30, "E": 8, "F": 8, "G": 8, "H": 9, "I": 8, "J": 9, "K": 9,
            "L": 11, "M": 9, "N": 11, "O": 9, "P": 11})
lg["A3"] = "Amber = billable but not invoiced yet · Green = invoiced · Grey = non-billable"
lg["A3"].font = font(size=9, italic=True, color="6B7280")
landscape(lg); lg.print_area = "A1:N40"; lg.print_title_rows = "4:4"

# ---------------- Weekly Timesheet
title(wk, "Weekly Timesheet", "Type any date in the week you want. Hours per client, Monday to Sunday.")
wk["A4"] = "Any date in the week"; wk["A4"].font = font(bold=True)
wk["B4"] = D(2027, 1, 6); wk["B4"].fill = INPUT_FILL; wk["B4"].number_format = "yyyy-mm-dd"; wk["B4"].border = BORDER
wk["A5"] = "Week starting (Mon)"; wk["A5"].font = font(bold=True)
wk["B5"] = "=B4-WEEKDAY(B4,2)+1"; wk["B5"].number_format = "ddd yyyy-mm-dd"; wk["B5"].border = BORDER
wk.merge_cells("B4:C4"); wk.merge_cells("B5:D5")
wk["E4"] = "Prepared by"; wk["E4"].font = font(bold=True); wk["F4"] = "=Setup!B4"
header_row(wk, 7, ["Client"] + ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"] + ["Total hours", "Billable hours", "Billable amount"])
for k in range(7):
    c = wk.cell(row=8, column=2 + k, value=f"=$B$5+{k}"); c.number_format = "mm-dd"
    c.font = font(size=9, italic=True); c.alignment = Alignment(horizontal="center"); c.border = BORDER
wk.cell(row=8, column=1, value="date →").font = font(size=9, italic=True)
for i in range(20):
    r = 9 + i
    wk.cell(row=r, column=1, value=f'=IF(Setup!A{10+i}="","",Setup!A{10+i})')
    for k in range(7):
        col = 2 + k; L = wk.cell(row=8, column=col).column_letter
        wk.cell(row=r, column=col, value=f"=IF($A{r}=\"\",\"\",SUMIFS('Time Log'!$I$5:$I${4+N},'Time Log'!$B$5:$B${4+N},$A{r},'Time Log'!$A$5:$A${4+N},{L}$8))")
    wk.cell(row=r, column=9, value=f'=IF($A{r}="","",SUM(B{r}:H{r}))')
    wk.cell(row=r, column=10, value=f"=IF($A{r}=\"\",\"\",SUMIFS('Time Log'!$I$5:$I${4+N},'Time Log'!$B$5:$B${4+N},$A{r},'Time Log'!$P$5:$P${4+N},$B$5,'Time Log'!$J$5:$J${4+N},\"Yes\"))")
    wk.cell(row=r, column=11, value=f"=IF($A{r}=\"\",\"\",SUMIFS('Time Log'!$L$5:$L${4+N},'Time Log'!$B$5:$B${4+N},$A{r},'Time Log'!$P$5:$P${4+N},$B$5))")
grid(wk, 9, 28, 1, 11, fmt={**{c: HRS for c in range(2, 11)}, 11: MONEY})
tr = 29
wk.cell(row=tr, column=1, value="Total (all clients)")
for col in range(2, 12):
    L = wk.cell(row=tr, column=col).column_letter
    wk.cell(row=tr, column=col, value=f"=SUM({L}9:{L}28)")
grid(wk, tr, tr, 1, 11, fmt={**{c: HRS for c in range(2, 11)}, 11: MONEY})
for col in range(1, 12):
    wk.cell(row=tr, column=col).font = font(bold=True); wk.cell(row=tr, column=col).fill = CORN_FILL
wk["A31"] = "Hours logged without a client name are not shown here. Signature / approval: ______________________"
wk["A31"].font = font(size=9, italic=True, color="6B7280")
widths(wk, {"A": 24, **{chr(66 + k): 8 for k in range(7)}, "I": 11, "J": 11, "K": 13})
landscape(wk); wk.print_area = "A1:K31"

# ---------------- Client Summary
title(cs, "Client Summary", "Leave Year/Month blank to see all time. Month = 1–12.")
for i, (k, v) in enumerate([("Year", 2027), ("Month (1–12)", 1)]):
    cs.cell(row=4 + i, column=1, value=k).font = font(bold=True)
    c = cs.cell(row=4 + i, column=2, value=v); c.fill = INPUT_FILL; c.border = BORDER
cs["C4"] = '=IF(AND(ISNUMBER(B4),ISNUMBER(B5)),"Showing: "&TEXT(DATE(B4,B5,1),"mmmm yyyy"),"Showing: all time")'
cs["C4"].font = font(bold=True, color=DARK)
cs["Z1"] = '=IF(AND(ISNUMBER(B4),ISNUMBER(B5)),B4*100+B5,"<>x")'  # helper criterion
cs["Z1"].font = font(size=8, color="FFFFFF")
header_row(cs, 7, ["Client", "Total hours", "Billable hours", "Billable %", "Billable amount", "Invoiced",
                   "Not yet invoiced", "Last worked"])
TL = "'Time Log'!"
for i in range(20):
    r = 8 + i
    cs.cell(row=r, column=1, value=f'=IF(Setup!A{10+i}="","",Setup!A{10+i})')
    base = f"{TL}$B$5:$B${4+N},$A{r},{TL}$O$5:$O${4+N},$Z$1"
    cs.cell(row=r, column=2, value=f'=IF($A{r}="","",SUMIFS({TL}$I$5:$I${4+N},{base}))')
    cs.cell(row=r, column=3, value=f'=IF($A{r}="","",SUMIFS({TL}$I$5:$I${4+N},{base},{TL}$J$5:$J${4+N},"Yes"))')
    cs.cell(row=r, column=4, value=f'=IF(OR($A{r}="",N(B{r})=0),"",C{r}/B{r})')
    cs.cell(row=r, column=5, value=f'=IF($A{r}="","",SUMIFS({TL}$L$5:$L${4+N},{base}))')
    cs.cell(row=r, column=6, value=f'=IF($A{r}="","",SUMIFS({TL}$L$5:$L${4+N},{base},{TL}$M$5:$M${4+N},"Yes"))')
    cs.cell(row=r, column=7, value=f'=IF($A{r}="","",E{r}-F{r})')
    cs.cell(row=r, column=8, value=f'=IF($A{r}="","",IF(COUNTIF({TL}$B$5:$B${4+N},$A{r})=0,"–",SUMPRODUCT(MAX(({TL}$B$5:$B${4+N}=$A{r})*N(+{TL}$A$5:$A${4+N})))))')
grid(cs, 8, 27, 1, 8, fmt={2: HRS, 3: HRS, 4: "0%", 5: MONEY, 6: MONEY, 7: MONEY, 8: "yyyy-mm-dd"})
r = 28
cs.cell(row=r, column=1, value="Total")
for col, L in [(2, "B"), (3, "C"), (5, "E"), (6, "F"), (7, "G")]:
    cs.cell(row=r, column=col, value=f"=SUM({L}8:{L}27)")
cs.cell(row=r, column=4, value='=IF(N(B28)=0,"",C28/B28)')
grid(cs, r, r, 1, 8, fmt={2: HRS, 3: HRS, 4: "0%", 5: MONEY, 6: MONEY, 7: MONEY})
for col in range(1, 9):
    cs.cell(row=r, column=col).font = font(bold=True); cs.cell(row=r, column=col).fill = CORN_FILL
cs.conditional_formatting.add("G8:G27", FormulaRule(formula=["N(G8)>0"], fill=AMBER_FILL))
cs.conditional_formatting.add("E8:E27", DataBarRule(start_type="num", start_value=0, end_type="max", color="52796F"))
widths(cs, {"A": 24, "B": 12, "C": 13, "D": 11, "E": 15, "F": 13, "G": 16, "H": 13})
landscape(cs)

# ---------------- Dashboard
title(db, "Dashboard", "Choose a year and month. Everything below updates.")
for i, (k, v) in enumerate([("Year", 2027), ("Month (1–12)", 1)]):
    db.cell(row=3 + i, column=1, value=k).font = font(bold=True)
    c = db.cell(row=3 + i, column=2, value=v); c.fill = INPUT_FILL; c.border = BORDER
db["C3"] = '=IFERROR(TEXT(DATE(B3,B4,1),"mmmm yyyy"),"")'; db["C3"].font = font(size=12, bold=True, color=DARK)
key = f"$B$3*100+$B$4"
kpi(db, 6, 1, "Hours logged", f"=SUMIFS({TL}$I$5:$I${4+N},{TL}$O$5:$O${4+N},{key})", HRS)
kpi(db, 6, 2, "Billable hours", f'=SUMIFS({TL}$I$5:$I${4+N},{TL}$O$5:$O${4+N},{key},{TL}$J$5:$J${4+N},"Yes")', HRS)
kpi(db, 6, 3, "Billable %", '=IF(A7=0,"–",B7/A7)', "0%")
kpi(db, 6, 4, "Billable amount", f"=SUMIFS({TL}$L$5:$L${4+N},{TL}$O$5:$O${4+N},{key})", MONEY)
kpi(db, 6, 5, "Effective hourly rate", '=IF(A7=0,"–",D7/A7)', MONEY)
kpi(db, 6, 6, "Not yet invoiced (all time)", f'=SUMIFS({TL}$L$5:$L${4+N},{TL}$M$5:$M${4+N},"<>Yes")', MONEY)
db["A9"] = "Effective hourly rate = billable amount ÷ all hours logged (including non-billable time)."
db["A9"].font = font(size=9, italic=True, color="6B7280")
header_row(db, 11, ["Month", "Hours", "Billable hours", "Billable amount", "Invoiced", "Not invoiced"])
for m in range(1, 13):
    r = 11 + m
    db.cell(row=r, column=1, value=f'=TEXT(DATE($B$3,{m},1),"mmm")')
    k = f"$B$3*100+{m}"
    db.cell(row=r, column=2, value=f"=SUMIFS({TL}$I$5:$I${4+N},{TL}$O$5:$O${4+N},{k})")
    db.cell(row=r, column=3, value=f'=SUMIFS({TL}$I$5:$I${4+N},{TL}$O$5:$O${4+N},{k},{TL}$J$5:$J${4+N},"Yes")')
    db.cell(row=r, column=4, value=f"=SUMIFS({TL}$L$5:$L${4+N},{TL}$O$5:$O${4+N},{k})")
    db.cell(row=r, column=5, value=f'=SUMIFS({TL}$L$5:$L${4+N},{TL}$O$5:$O${4+N},{k},{TL}$M$5:$M${4+N},"Yes")')
    db.cell(row=r, column=6, value=f"=D{r}-E{r}")
db.cell(row=24, column=1, value="Year total")
for col in range(2, 7):
    L = db.cell(row=24, column=col).column_letter
    db.cell(row=24, column=col, value=f"=SUM({L}12:{L}23)")
grid(db, 12, 24, 1, 6, fmt={2: HRS, 3: HRS, 4: MONEY, 5: MONEY, 6: MONEY})
for col in range(1, 7):
    db.cell(row=24, column=col).font = font(bold=True); db.cell(row=24, column=col).fill = CORN_FILL
ch = BarChart(); ch.type = "col"; ch.title = "Hours per month"; ch.style = 10
ch.add_data(Reference(db, min_col=2, min_row=11, max_col=3, max_row=23), titles_from_data=True)
ch.set_categories(Reference(db, min_col=1, min_row=12, max_row=23))
ch.height = 7.5; ch.width = 15; db.add_chart(ch, "H3")
ch2 = BarChart(); ch2.type = "col"; ch2.title = "Billable amount per month"; ch2.style = 12
ch2.add_data(Reference(db, min_col=4, min_row=11, max_row=23), titles_from_data=True)
ch2.set_categories(Reference(db, min_col=1, min_row=12, max_row=23)); ch2.legend = None
ch2.height = 7.5; ch2.width = 15; db.add_chart(ch2, "H19")
widths(db, {"A": 16, "B": 16, "C": 16, "D": 18, "E": 18, "F": 20})
landscape(db)

wb.active = 0
wb.save(OUT)
print("saved", OUT)
