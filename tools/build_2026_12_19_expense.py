"""Expense Report & Reimbursement Tracker - Excel template (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, PatternFill, Font
from common import *

OUT = sys.argv[1]
NE = 300; E1 = 6; E2 = E1 + NE - 1     # expenses
NM = 150; M1 = 6; M2 = M1 + NM - 1     # mileage
NR = 40; R1 = 9; R2 = R1 + NR - 1      # reports
EXP = "Expenses"; MIL = "Mileage"; REP = "Reports"; SET = "Settings"
MONEY = '"$"#,##0.00'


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


def kpi(ws, r, c, label, formula, fmtc="0"):
    a = ws.cell(row=r, column=c, value=label)
    a.font = font(False, size=10, bold=True, color="FFFFFF"); a.fill = HEAD_FILL
    a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    b = ws.cell(row=r + 1, column=c, value=formula)
    b.font = font(False, size=15, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center"); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 30; ws.row_dimensions[r + 1].height = 34


wb = Workbook()
hw = wb.active; hw.title = "How to Use"
st = wb.create_sheet(SET); rp = wb.create_sheet(REP); ex = wb.create_sheet(EXP); ml = wb.create_sheet(MIL)
fm = wb.create_sheet("Expense Report")

howto(hw, "Expense Report & Reimbursement Tracker - How to Use", [
    "## What's inside (6 sheets)",
    "How to Use: this page.",
    "Settings: your name, employee ID, department, manager, your mileage rate per mile (or km), expense categories and payment methods.",
    "Reports: one row per expense report or trip (up to 40). Totals are pulled in automatically: expenses, reimbursable amount, mileage, cash advance and the amount due to you. Track submitted / approved / reimbursed status and see what is still outstanding. Dashboard boxes at the top.",
    "Expenses: log every business expense (up to 300 rows) - date, report ID, category, vendor, payment method, amount, receipt yes/no. Company-card and non-reimbursable items are excluded from the reimbursable total automatically. Missing receipts are flagged.",
    "Mileage: log business trips (up to 150 rows) - from, to, purpose, distance, round trip. Distance x your rate = mileage reimbursement.",
    "Expense Report: a printable, ready-to-submit expense report. Pick a report ID from the dropdown and it fills in the header, a category summary, up to 30 expense lines, up to 15 mileage lines, the amount due, and signature lines.",
    "## Quick start",
    "1) Settings: type your details and your mileage rate. Use the rate your employer or client reimburses - for US business mileage many employers use the current IRS standard mileage rate, which changes every year, so check it before you start.",
    "2) Reports: delete the example rows (select the cream cells and press Delete) and add a report ID for each trip or month, e.g. 2027-01 or NYC-Trip. Add any cash advance you received.",
    "3) Expenses and Mileage: log items as you go and pick the report ID they belong to.",
    "4) Expense Report: choose the report ID in cell C4, check the lines, then File > Print (fits one page wide). Set Status to Submitted on the Reports sheet with the date.",
    "5) When the money arrives, enter the date and amount received on the Reports sheet - the balance and the 'Outstanding' box update.",
    "## How the numbers work",
    "Reimbursable amount = amount, but 0 if 'Reimbursable?' is No or the payment method is Company card (the company already paid).",
    "Amount due to you = reimbursable expenses + mileage - cash advance. A negative number means you owe money back.",
    "Outstanding = amount due - amount received (0 for Rejected reports). 'Waiting' shows days since you submitted for reports that are not fully paid; over 30 days turns red.",
    "Flags on the Expenses sheet: Missing receipt, No report ID, Over limit (if you set a per-item receipt or category limit in Settings).",
    "## Tips",
    "Use 'Billable to client' and 'Client / project' to re-bill expenses to clients - filter the Expenses sheet by client.",
    "The Expense Report sheet shows the first 30 expenses and 15 trips of a report; a note appears if there are more. Split very long trips into two report IDs.",
    "Change the $ currency format with Format Cells if you use another currency.",
    "## Requirements",
    "Microsoft Excel 2010 or newer (Windows or Mac), Excel for the web, Google Sheets (File > Import) or LibreOffice Calc. No macros. All example names, vendors and amounts are made up. This is an organizing tool, not tax or accounting advice - follow your employer's expense policy.",
])

# ---- Settings
title(st, "Settings", "Cream cells are yours to edit.")
info = [("Employee name", "Alex Morgan"), ("Employee ID", "E-1042"), ("Department / team", "Sales"),
        ("Manager / approver", "Jordan Lee"), ("Company", "Example Co."),
        ("Mileage rate (per mile or km)", 0.70), ("Distance unit", "mi"),
        ("Receipt required above (amount, blank = always)", 0)]
for i, (k, v) in enumerate(info):
    r = 4 + i
    st.cell(row=r, column=1, value=k); st.cell(row=r, column=2, value=v)
grid(st, 4, 11, 1, 2, inputs=(2,))
for r in range(4, 12): st.cell(row=r, column=1).font = font(False, bold=True)
st["B9"].number_format = '"$"#,##0.000'; st["B11"].number_format = MONEY
dv_list(st, '"mi,km"', "B10")
st["C9"] = "Example rate only - enter the rate your employer / client actually pays."
st["C11"] = "0 = receipt needed for every expense. e.g. 75 = only flag missing receipts above $75."
for a in ("C9", "C11"): st[a].font = font(False, size=9, italic=True, color="6B7280")
header_row(st, 13, ["Category", "Per-item limit (optional)"], start_col=1)
cats = [("Airfare", None), ("Lodging", None), ("Meals", 75), ("Client Entertainment", None), ("Ground Transport / Taxi", None),
        ("Car Rental", None), ("Fuel", None), ("Parking & Tolls", None), ("Office Supplies", None), ("Phone & Internet", None),
        ("Conference & Training", None), ("Shipping & Postage", None), ("Other", None), (None, None), (None, None), (None, None)]
for i, (c_, lim) in enumerate(cats):
    st.cell(row=14 + i, column=1, value=c_); st.cell(row=14 + i, column=2, value=lim)
grid(st, 14, 29, 1, 2, inputs=(1, 2), fmt={2: MONEY})
header_row(st, 13, ["Payment method"], start_col=4)
pays = ["Personal card", "Cash", "Company card", "Bank transfer", None, None]
for i, p in enumerate(pays): st.cell(row=14 + i, column=4, value=p)
grid(st, 14, 19, 4, 4, inputs=(4,))
st["D21"] = "Keep the name 'Company card' - items paid that way are never reimbursed to you."
st["D21"].font = font(False, size=9, italic=True, color="6B7280")
header_row(st, 13, ["Report status"], start_col=6)
for i, s_ in enumerate(["Draft", "Submitted", "Approved", "Reimbursed", "Rejected"]): st.cell(row=14 + i, column=6, value=s_)
grid(st, 14, 18, 6, 6)
widths(st, {"A": 42, "B": 16, "C": 3, "D": 20, "E": 3, "F": 16})
CATS = "%s!$A$14:$A$29" % SET; PAYS = "%s!$D$14:$D$19" % SET
landscape(st)

# ---- Reports
title(rp, "Reports", "One row per expense report / trip. Grey cells calculate automatically.")
kpi(rp, 4, 1, "Outstanding (owed to you)", "=SUM(N%d:N%d)" % (R1, R2), MONEY)
kpi(rp, 4, 3, "Reports waiting", '=COUNTIFS(K%d:K%d,"Submitted")+COUNTIFS(K%d:K%d,"Approved")' % (R1, R2, R1, R2))
kpi(rp, 4, 5, "Reimbursed so far", "=SUM(M%d:M%d)" % (R1, R2), MONEY)
kpi(rp, 4, 7, "Missing receipts", '=COUNTIF(%s!M%d:M%d,"Missing receipt")' % (EXP, E1, E2))
kpi(rp, 4, 9, "Total reimbursable logged", "=SUM(I%d:I%d)+SUM(H%d:H%d)" % (R1, R2, R1, R2), MONEY)
kpi(rp, 4, 11, "Billable to clients", '=SUMIFS(%s!G%d:G%d,%s!I%d:I%d,"Yes")' % (EXP, E1, E2, EXP, E1, E2), MONEY)
for c in (1, 3, 5, 7, 9, 11):
    rp.merge_cells(start_row=4, start_column=c, end_row=4, end_column=c + 1)
    rp.merge_cells(start_row=5, start_column=c, end_row=5, end_column=c + 1)
hdr = ["Report ID", "Purpose / trip", "Period start", "Period end", "Expenses total", "Reimbursable expenses",
       "Mileage", "Cash advance", "Amount due to you", "Submitted on", "Status", "Reimbursed on", "Amount received",
       "Outstanding", "Waiting (days)"]
header_row(rp, 8, hdr)
d0 = dt.date(2027, 1, 1)
reps = [("2027-01-CHI", "Client visit - Chicago", 11, 13, 200, 14, "Reimbursed", 27, None),
        ("2027-01-LOCAL", "January local travel", 0, 30, 0, 32, "Submitted", None, None),
        ("2027-02-CONF", "Industry conference", 39, 41, 0, None, "Draft", None, None)]
for i in range(NR):
    r = R1 + i
    if i < len(reps):
        rid, pur, a, b, adv, sub, stat, paid, _ = reps[i]
        rp.cell(row=r, column=1, value=rid); rp.cell(row=r, column=2, value=pur)
        rp.cell(row=r, column=3, value=d0 + dt.timedelta(days=a)); rp.cell(row=r, column=4, value=d0 + dt.timedelta(days=b))
        rp.cell(row=r, column=8, value=adv or None)
        if sub is not None: rp.cell(row=r, column=10, value=d0 + dt.timedelta(days=sub))
        rp.cell(row=r, column=11, value=stat)
        if paid is not None: rp.cell(row=r, column=12, value=d0 + dt.timedelta(days=paid))
    rp.cell(row=r, column=5, value='=IF(A%d="","",SUMIFS(%s!$G$%d:$G$%d,%s!$B$%d:$B$%d,A%d))' % (r, EXP, E1, E2, EXP, E1, E2, r))
    rp.cell(row=r, column=6, value='=IF(A%d="","",SUMIFS(%s!$L$%d:$L$%d,%s!$B$%d:$B$%d,A%d))' % (r, EXP, E1, E2, EXP, E1, E2, r))
    rp.cell(row=r, column=7, value='=IF(A%d="","",SUMIFS(%s!$K$%d:$K$%d,%s!$B$%d:$B$%d,A%d))' % (r, MIL, M1, M2, MIL, M1, M2, r))
    rp.cell(row=r, column=9, value='=IF(A%d="","",F%d+G%d-N(H%d))' % (r, r, r, r))
    rp.cell(row=r, column=14, value='=IF(A%d="","",IF(K%d="Rejected",0,I%d-N(M%d)))' % (r, r, r, r))
    rp.cell(row=r, column=15, value='=IF(OR(A%d="",J%d="",N(N%d)<=0.004,K%d="Rejected"),"",MAX(0,TODAY()-J%d))' % (r, r, r, r, r))
grid(rp, R1, R2, 1, 15, inputs=(1, 2, 3, 4, 8, 10, 11, 12, 13), center=(1, 3, 4, 10, 11, 12, 15),
     fmt={3: "mmm d, yyyy", 4: "mmm d, yyyy", 5: MONEY, 6: MONEY, 7: MONEY, 8: MONEY, 9: MONEY, 10: "mmm d, yyyy",
          12: "mmm d, yyyy", 13: MONEY, 14: MONEY})
# amount received for the reimbursed example = amount due (formula so it matches the sample data)
rp.cell(row=R1, column=13, value="=I%d" % R1)
rp.cell(row=R1, column=13).fill = INPUT_FILL
dv_list(rp, "%s!$F$14:$F$18" % SET, "K%d:K%d" % (R1, R2))
for col in ("C", "D", "J", "L"):
    dvd = DataValidation(type="date", operator="greaterThan", formula1="1", allow_blank=True); rp.add_data_validation(dvd)
    dvd.add("%s%d:%s%d" % (col, R1, col, R2))
rp.conditional_formatting.add("K%d:K%d" % (R1, R2), FormulaRule(formula=['$K%d="Reimbursed"' % R1], fill=GREEN_FILL))
rp.conditional_formatting.add("K%d:K%d" % (R1, R2), FormulaRule(formula=['OR($K%d="Submitted",$K%d="Approved")' % (R1, R1)], fill=BLUE_FILL))
rp.conditional_formatting.add("K%d:K%d" % (R1, R2), FormulaRule(formula=['$K%d="Rejected"' % R1], fill=RED_FILL))
rp.conditional_formatting.add("O%d:O%d" % (R1, R2), FormulaRule(formula=['AND($O%d<>"",$O%d>30)' % (R1, R1)], fill=RED_FILL, font=Font(bold=True, color="991B1B")))
rp.conditional_formatting.add("N%d:N%d" % (R1, R2), FormulaRule(formula=['AND(ISNUMBER($N%d),$N%d>0.004)' % (R1, R1)], fill=AMBER_FILL))
widths(rp, {"A": 16, "B": 26, "C": 12, "D": 12, "E": 12, "F": 13, "G": 11, "H": 11, "I": 13, "J": 12, "K": 12, "L": 12, "M": 12, "N": 12, "O": 9})
rp.freeze_panes = "B9"; rp.auto_filter.ref = "A8:O%d" % R2; landscape(rp); rp.print_title_rows = "8:8"
RIDS = "%s!$A$%d:$A$%d" % (REP, R1, R2)

# ---- Expenses
title(ex, "Expenses", "Log every business expense. Pick the report ID it belongs to. Grey cells calculate automatically.")
hdr = ["#", "Date", "Report ID", "Category", "Description", "Vendor", "Amount", "Payment method", "Billable to client?",
       "Client / project", "Receipt?", "Reimbursable amount", "Flag", "Reimbursable?", "key"]
# column order fixed: B=Report ID is referenced by SUMIFS, so put Report ID in B
hdr = ["Date", "Report ID", "Category", "Description", "Vendor", "Payment method", "Amount", "Reimbursable?",
       "Billable to client?", "Client / project", "Receipt?", "Reimbursable amount", "Flag", "key"]
header_row(ex, 5, hdr)
exs = [(11, "2027-01-CHI", "Airfare", "Round-trip flight", "Airline", "Personal card", 312.40, "Yes", "Yes", "Northwind account", "Yes"),
       (11, "2027-01-CHI", "Ground Transport / Taxi", "Airport to hotel", "Taxi", "Personal card", 46.00, "Yes", "Yes", "Northwind account", "Yes"),
       (11, "2027-01-CHI", "Lodging", "Hotel, 2 nights", "Downtown hotel", "Company card", 389.00, "Yes", "Yes", "Northwind account", "Yes"),
       (12, "2027-01-CHI", "Meals", "Team dinner (3 people)", "Restaurant", "Personal card", 96.50, "Yes", "No", "", "Yes"),
       (13, "2027-01-CHI", "Meals", "Breakfast", "Cafe", "Cash", 14.25, "Yes", "No", "", "No"),
       (13, "2027-01-CHI", "Other", "Personal snacks (not reimbursable)", "Airport shop", "Personal card", 8.75, "No", "No", "", "No"),
       (19, "2027-01-LOCAL", "Parking & Tolls", "Client parking garage", "City garage", "Personal card", 18.00, "Yes", "No", "", "Yes"),
       (24, "2027-01-LOCAL", "Office Supplies", "Printer ink", "Office store", "Personal card", 42.99, "Yes", "No", "", "Yes")]
for i in range(NE):
    r = E1 + i
    if i < len(exs):
        d, rid, cat, desc, ven, pay, amt, reimb, bill, cli, rec = exs[i]
        vals = [d0 + dt.timedelta(days=d), rid, cat, desc, ven, pay, amt, reimb, bill, cli or None, rec]
        for k, v in enumerate(vals): ex.cell(row=r, column=1 + k, value=v)
    ex.cell(row=r, column=12, value='=IF(G%d="","",IF(OR(H%d="No",F%d="Company card"),0,G%d))' % (r, r, r, r))
    lim = 'IFERROR(INDEX(%s!$B$14:$B$29,MATCH(C%d,%s,0)),"")' % (SET, r, CATS)
    ex.cell(row=r, column=13, value=('=IF(G%d="","",IF(B%d="","No report ID",IF(AND(K%d<>"Yes",H%d<>"No",G%d>N(%s!$B$11)),"Missing receipt",'
                                     'IF(AND(N(%s)>0,G%d>N(%s)),"Over limit",""))))') % (r, r, r, r, r, SET, lim, r, lim))
    ex.cell(row=r, column=14, value='=IF(OR(B%d="",G%d=""),"",B%d&"|"&COUNTIFS($B$%d:B%d,B%d,$G$%d:G%d,"<>"))' % (r, r, r, E1, r, r, E1, r))
grid(ex, E1, E2, 1, 14, inputs=tuple(range(1, 12)), center=(1, 2, 6, 8, 9, 11, 13), fmt={1: "mmm d, yyyy", 7: MONEY, 12: MONEY})
for r in range(E1, E2 + 1): ex.cell(row=r, column=14).font = font(False, size=8, color="9CA3AF")
ex.column_dimensions["N"].hidden = True
dv_list(ex, RIDS, "B%d:B%d" % (E1, E2)); dv_list(ex, CATS, "C%d:C%d" % (E1, E2)); dv_list(ex, PAYS, "F%d:F%d" % (E1, E2))
dv_list(ex, '"Yes,No"', "H%d:I%d" % (E1, E2)); dv_list(ex, '"Yes,No"', "K%d:K%d" % (E1, E2))
dvd = DataValidation(type="date", operator="greaterThan", formula1="1", allow_blank=True); ex.add_data_validation(dvd); dvd.add("A%d:A%d" % (E1, E2))
ex.conditional_formatting.add("M%d:M%d" % (E1, E2), FormulaRule(formula=['$M%d<>""' % E1], fill=RED_FILL, font=Font(bold=True, color="991B1B")))
ex.conditional_formatting.add("L%d:L%d" % (E1, E2), FormulaRule(formula=['AND(ISNUMBER($L%d),$L%d=0)' % (E1, E1)], font=Font(color="9CA3AF")))
widths(ex, {"A": 13, "B": 15, "C": 21, "D": 28, "E": 16, "F": 14, "G": 11, "H": 11, "I": 10, "J": 18, "K": 9, "L": 13, "M": 15})
ex.freeze_panes = "C6"; ex.auto_filter.ref = "A5:M%d" % E2; landscape(ex); ex.print_title_rows = "5:5"; ex.print_area = "A1:M%d" % E2
ex["G3"] = "Total logged:"; ex["H3"] = "=SUM(G%d:G%d)" % (E1, E2); ex["K3"] = "Reimbursable:"; ex["L3"] = "=SUM(L%d:L%d)" % (E1, E2)
for a in ("G3", "K3"): ex[a].font = font(False, bold=True); ex[a].alignment = Alignment(horizontal="right")
for a in ("H3", "L3"): ex[a].number_format = MONEY; ex[a].font = font(False, bold=True, color=DARK)

# ---- Mileage
title(ml, "Mileage Log", "Business trips. Distance x rate (from Settings) = reimbursement.")
hdr = ["Date", "Report ID", "From", "To", "Business purpose", "Client / project", "One-way distance", "Round trip?",
       "Total distance", "Rate", "Amount", "key"]
header_row(ml, 5, hdr)
mls = [(5, "2027-01-LOCAL", "Office", "Northwind HQ", "Quarterly review meeting", "Northwind account", 18.4, "Yes"),
       (19, "2027-01-LOCAL", "Office", "Contoso warehouse", "Site visit", "Contoso", 26.0, "Yes"),
       (24, "2027-01-LOCAL", "Office", "Office supply store", "Buy printer ink", "", 4.2, "No")]
for i in range(NM):
    r = M1 + i
    if i < len(mls):
        d, rid, a, b, pur, cli, dist, rt = mls[i]
        for k, v in enumerate([d0 + dt.timedelta(days=d), rid, a, b, pur, cli or None, dist, rt]): ml.cell(row=r, column=1 + k, value=v)
    ml.cell(row=r, column=9, value='=IF(G%d="","",G%d*IF(H%d="Yes",2,1))' % (r, r, r))
    ml.cell(row=r, column=10, value='=IF(G%d="","",%s!$B$9)' % (r, SET))
    ml.cell(row=r, column=11, value='=IF(G%d="","",ROUND(I%d*J%d,2))' % (r, r, r))
    ml.cell(row=r, column=12, value='=IF(OR(B%d="",G%d=""),"",B%d&"|"&COUNTIFS($B$%d:B%d,B%d,$G$%d:G%d,"<>"))' % (r, r, r, M1, r, r, M1, r))
grid(ml, M1, M2, 1, 12, inputs=tuple(range(1, 9)), center=(1, 2, 7, 8, 9, 10), fmt={1: "mmm d, yyyy", 7: "#,##0.0", 9: "#,##0.0", 10: '"$"#,##0.000', 11: MONEY})
for r in range(M1, M2 + 1): ml.cell(row=r, column=12).font = font(False, size=8, color="9CA3AF")
ml.column_dimensions["L"].hidden = True
dv_list(ml, RIDS, "B%d:B%d" % (M1, M2)); dv_list(ml, '"Yes,No"', "H%d:H%d" % (M1, M2))
dvd = DataValidation(type="date", operator="greaterThan", formula1="1", allow_blank=True); ml.add_data_validation(dvd); dvd.add("A%d:A%d" % (M1, M2))
widths(ml, {"A": 13, "B": 15, "C": 18, "D": 20, "E": 26, "F": 18, "G": 11, "H": 9, "I": 10, "J": 9, "K": 11})
ml.freeze_panes = "C6"; ml.auto_filter.ref = "A5:K%d" % M2; landscape(ml); ml.print_title_rows = "5:5"; ml.print_area = "A1:K%d" % M2
ml["H3"] = "Total distance:"; ml["I3"] = "=SUM(I%d:I%d)" % (M1, M2); ml["J3"] = "Total:"; ml["K3"] = "=SUM(K%d:K%d)" % (M1, M2)
for a in ("H3", "J3"): ml[a].font = font(False, bold=True); ml[a].alignment = Alignment(horizontal="right")
ml["I3"].number_format = "#,##0.0"; ml["K3"].number_format = MONEY
for a in ("I3", "K3"): ml[a].font = font(False, bold=True, color=DARK)

# ---- Expense Report (printable form)
f = fm
f["A1"] = "EXPENSE REPORT"; f["A1"].font = font(False, size=20, bold=True, color=DARK)
f["A2"] = "Choose a report ID in the cream cell. Everything else fills in automatically."; f["A2"].font = font(False, size=9, italic=True, color="6B7280")
f["A4"] = "Report ID"; f["C4"] = "2027-01-CHI"
RROW = 'MATCH($C$4,%s,0)' % RIDS
def repf(col):
    return '=IF($C$4="","",IFERROR(INDEX(%s!$%s$%d:$%s$%d,%s),""))' % (REP, col, R1, col, R2, RROW)
left = [("Employee", "=%s!B4" % SET), ("Employee ID", "=%s!B5" % SET), ("Department", "=%s!B6" % SET), ("Approver", "=%s!B7" % SET)]
right = [("Purpose", repf("B")), ("Period start", repf("C")), ("Period end", repf("D")), ("Status", repf("K"))]
for i, (k, v) in enumerate(left):
    r = 5 + i; f.cell(row=r, column=1, value=k); f.cell(row=r, column=3, value=v)
for i, (k, v) in enumerate(right):
    r = 4 + i; f.cell(row=r, column=6, value=k); f.cell(row=r, column=7, value=v)
for r in range(4, 9):
    f.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    f.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    f.merge_cells(start_row=r, start_column=7, end_row=r, end_column=9)
grid(f, 4, 8, 1, 4); grid(f, 4, 7, 6, 9)
for r in range(4, 9): f.cell(row=r, column=1).font = font(False, bold=True)
for r in range(4, 8): f.cell(row=r, column=6).font = font(False, bold=True)
f["C4"].fill = INPUT_FILL; f["C4"].font = font(False, bold=True, size=11, color=DARK)
dv_list(f, RIDS, "C4")
f["G5"].number_format = "mmm d, yyyy"; f["G6"].number_format = "mmm d, yyyy"
for r in range(4, 9):
    f.cell(row=r, column=3).fill = INPUT_FILL if r == 4 else GREY_FILL
for r in range(4, 8): f.cell(row=r, column=7).fill = GREY_FILL

# expense lines
f["A10"] = "Expenses"; f["A10"].font = font(False, size=12, bold=True, color=DARK)
header_row(f, 11, ["#", "Date", "Category", "Description", "Vendor", "Payment", "Receipt", "Amount", "Reimbursable"])
NL = 30
for n in range(1, NL + 1):
    r = 11 + n
    m = 'MATCH($C$4&"|"&%d,%s!$N$%d:$N$%d,0)' % (n, EXP, E1, E2)
    f.cell(row=r, column=1, value='=IF(ISNUMBER(%s),%d,"")' % (m, n))
    for col, src in zip(range(2, 10), ["A", "C", "D", "E", "F", "K", "G", "L"]):
        f.cell(row=r, column=col, value='=IF($A%d="","",IFERROR(INDEX(%s!$%s$%d:$%s$%d,%s)&"",""))' % (r, EXP, src, E1, src, E2, m)
               if src in ("C", "D", "E", "F", "K") else
               '=IF($A%d="","",IFERROR(INDEX(%s!$%s$%d:$%s$%d,%s),""))' % (r, EXP, src, E1, src, E2, m))
EL2 = 11 + NL
grid(f, 12, EL2, 1, 9, center=(1, 2, 7), fmt={2: "mm/dd/yy", 8: MONEY, 9: MONEY})
r = EL2 + 1
f.cell(row=r, column=7, value="Totals"); f.cell(row=r, column=8, value="=SUM(H12:H%d)" % EL2); f.cell(row=r, column=9, value="=SUM(I12:I%d)" % EL2)
grid(f, r, r, 7, 9, fmt={8: MONEY, 9: MONEY})
for c in (7, 8, 9): f.cell(row=r, column=c).font = font(False, bold=True)
f.cell(row=r, column=1, value='=IF(COUNTIF(%s!$B$%d:$B$%d,$C$4)>%d,"Note: this report has more than %d expense lines - split it into two report IDs.","")' % (EXP, E1, E2, NL, NL))
f.cell(row=r, column=1).font = font(False, size=9, bold=True, color="991B1B")

# mileage lines
r0 = EL2 + 3
f.cell(row=r0, column=1, value="Mileage").font = font(False, size=12, bold=True, color=DARK)
header_row(f, r0 + 1, ["#", "Date", "From", "To", "Purpose", "", "Distance", "Rate", "Amount"])
NML = 15
for n in range(1, NML + 1):
    r = r0 + 1 + n
    m = 'MATCH($C$4&"|"&%d,%s!$L$%d:$L$%d,0)' % (n, MIL, M1, M2)
    f.cell(row=r, column=1, value='=IF(ISNUMBER(%s),%d,"")' % (m, n))
    for col, src in zip((2, 3, 4, 5, 7, 8, 9), ("A", "C", "D", "E", "I", "J", "K")):
        txt = src in ("C", "D", "E")
        f.cell(row=r, column=col, value='=IF($A%d="","",IFERROR(INDEX(%s!$%s$%d:$%s$%d,%s)%s,""))' % (r, MIL, src, M1, src, M2, m, '&""' if txt else ""))
    f.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
ML2 = r0 + 1 + NML
grid(f, r0 + 2, ML2, 1, 9, center=(1, 2, 7, 8), fmt={2: "mm/dd/yy", 7: "#,##0.0", 8: '"$"#,##0.000', 9: MONEY})
r = ML2 + 1
f.cell(row=r, column=7, value="Total"); f.cell(row=r, column=9, value="=SUM(I%d:I%d)" % (r0 + 2, ML2))
f.cell(row=r, column=8, value="=SUM(G%d:G%d)" % (r0 + 2, ML2))
grid(f, r, r, 7, 9, fmt={8: "#,##0.0", 9: MONEY})
for c in (7, 8, 9): f.cell(row=r, column=c).font = font(False, bold=True)
f.cell(row=r, column=1, value='=IF(COUNTIF(%s!$B$%d:$B$%d,$C$4)>%d,"Note: more than %d trips - split into two report IDs.","")' % (MIL, M1, M2, NML, NML))
f.cell(row=r, column=1).font = font(False, size=9, bold=True, color="991B1B")
TOTM = "I%d" % r

# category summary + amount due (right block under header? place below mileage)
r1 = r + 2
f.cell(row=r1, column=1, value="Summary by category").font = font(False, size=12, bold=True, color=DARK)
f.cell(row=r1, column=6, value="Amount due").font = font(False, size=12, bold=True, color=DARK)
header_row(f, r1 + 1, ["Category", "", "Total", "Reimbursable"], start_col=1)
for i in range(16):
    r = r1 + 2 + i
    f.cell(row=r, column=1, value='=IF(%s!A%d="","",%s!A%d)' % (SET, 14 + i, SET, 14 + i))
    f.cell(row=r, column=3, value='=IF(A%d="","",SUMIFS(%s!$G$%d:$G$%d,%s!$B$%d:$B$%d,$C$4,%s!$C$%d:$C$%d,A%d))' % (r, EXP, E1, E2, EXP, E1, E2, EXP, E1, E2, r))
    f.cell(row=r, column=4, value='=IF(A%d="","",SUMIFS(%s!$L$%d:$L$%d,%s!$B$%d:$B$%d,$C$4,%s!$C$%d:$C$%d,A%d))' % (r, EXP, E1, E2, EXP, E1, E2, EXP, E1, E2, r))
    f.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
f.merge_cells(start_row=r1 + 1, start_column=1, end_row=r1 + 1, end_column=2)
grid(f, r1 + 2, r1 + 17, 1, 4, fmt={3: MONEY, 4: MONEY})
f.conditional_formatting.add("C%d:D%d" % (r1 + 2, r1 + 17), FormulaRule(formula=['C%d=0' % (r1 + 2)], font=Font(color="D1D5DB")))
lines = [("Reimbursable expenses", "=I%d" % (EL2 + 1)), ("Mileage", "=%s" % TOTM),
         ("Less: cash advance", '=-N(%s)' % repf("H")[1:]), ("AMOUNT DUE TO EMPLOYEE", None)]
for i, (k, v) in enumerate(lines):
    r = r1 + 2 + i
    f.cell(row=r, column=6, value=k); f.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
    f.cell(row=r, column=9, value=v if v else "=SUM(I%d:I%d)" % (r1 + 2, r1 + 4))
grid(f, r1 + 2, r1 + 5, 6, 9, fmt={9: MONEY})
for c in (6, 9):
    f.cell(row=r1 + 5, column=c).font = font(False, bold=True, size=11, color=DARK)
    f.cell(row=r1 + 5, column=c).fill = CORN_FILL
f.cell(row=r1 + 6, column=6, value="Negative = amount to return to the company.").font = font(False, size=8, italic=True, color="6B7280")
sig = r1 + 9
for i, k in enumerate(["Employee signature", "Date", "Approved by", "Date"]):
    r = sig + (i // 2) * 3; c = 6 if i % 2 == 0 else 9
    pass
for j, (a, b) in enumerate([("Employee signature", "Date"), ("Approved by", "Date")]):
    r = sig + j * 3
    f.cell(row=r, column=6, value="_" * 30); f.cell(row=r + 1, column=6, value=a)
    f.cell(row=r, column=9, value="_" * 12); f.cell(row=r + 1, column=9, value=b)
    for c in (6, 9): f.cell(row=r + 1, column=c).font = font(False, size=9, color="6B7280")
widths(f, {"A": 5, "B": 10, "C": 20, "D": 26, "E": 16, "F": 13, "G": 9, "H": 12, "I": 13})
f.print_area = "A1:I%d" % (r1 + 17)
f.page_setup.paperSize = f.PAPERSIZE_LETTER; f.page_setup.fitToWidth = 1; f.page_setup.fitToHeight = 0
f.sheet_properties.pageSetUpPr.fitToPage = True; f.print_options.horizontalCentered = True
f.page_margins.left = f.page_margins.right = 0.4

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
wb.save(OUT + "/expense-report-reimbursement-tracker.xlsx")
print("ok")
