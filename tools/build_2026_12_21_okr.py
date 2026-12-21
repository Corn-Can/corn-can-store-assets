"""OKR & Quarterly Goals Tracker - Excel template (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.styles import Alignment, PatternFill
from common import *

OUT = sys.argv[1]
SET = "Settings"; OBJ = "Objectives"; KR = "Key Results"; CI = "Check-ins"; DB = "Dashboard"
O1, O2 = 6, 35            # 30 objectives
K1, K2 = 6, 155           # 150 key results
C1, C2 = 6, 805           # 800 check-ins


def cf(c, size=10, bold=False, color="374151"):
    c.font = font(False, size=size, bold=bold, color=color)


def grid(ws, r1, r2, c1, c2, inputs=(), fmt=None, wrap=()):
    for r in range(r1, r2 + 1):
        for cc in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=cc); cell.border = BORDER; cf(cell)
            cell.alignment = Alignment(vertical="center", wrap_text=cc in wrap)
            cell.fill = INPUT_FILL if cc in inputs else GREY_FILL
            if fmt and cc in fmt: cell.number_format = fmt[cc]


def dv_list(ws, formula, rng, err=True):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True, showErrorMessage=err)
    ws.add_data_validation(dv); dv.add(rng)


def kpi(ws, r, c, label, formula, fmtc="0"):
    a = ws.cell(row=r, column=c, value=label)
    a.font = font(False, size=10, bold=True, color="FFFFFF"); a.fill = HEAD_FILL
    a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    b = ws.cell(row=r + 1, column=c, value=formula)
    b.font = font(False, size=15, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center"); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 30; ws.row_dimensions[r + 1].height = 36


wb = Workbook()
hw = wb.active; hw.title = "How to Use"
db = wb.create_sheet(DB); ob = wb.create_sheet(OBJ); kr = wb.create_sheet(KR); ci = wb.create_sheet(CI); st = wb.create_sheet(SET)

howto(hw, "OKR & Quarterly Goals Tracker - How to Use", [
    "## What's inside (6 sheets)",
    "How to Use: this page.",
    "Dashboard: overall progress for the year, a Q1-Q4 summary (objectives, key results, average progress, Done / On track / At risk / Off track counts) and a progress summary by owner.",
    "Objectives: up to 30 objectives. Pick the quarter and owner; the number of key results, average progress, score and status are calculated from the Key Results sheet.",
    "Key Results: up to 150 measurable key results. Each one links to an objective and has a start value, a target and a unit. Its current value comes automatically from your latest check-in.",
    "Check-ins: your weekly (or any-time) update log - date, key result, new value, confidence (1-10) and a short note. Up to 800 rows.",
    "Settings: the OKR year, the expected progress buffer used for status, and your team / owner names (up to 12).",
    "## Quick start",
    "1. Settings: enter the year (e.g. 2027) and the names of the people or teams who own goals.",
    "2. Objectives: write each objective as a short, inspiring outcome (e.g. 'Delight new customers'). Choose its quarter and owner. The ID (O1, O2...) is created for you.",
    "3. Key Results: for each objective add 2-5 measurable results. Pick the objective ID, then type the result, start value, target value and unit (e.g. 'Raise NPS from 32 to 45': start 32, target 45, unit 'pts'). Targets can go down too (e.g. churn from 6% to 4%).",
    "4. Check-ins: each week, add a row per key result with the new value. Pick the KR ID from the dropdown (e.g. O1-KR2). The Key Results sheet always shows the value from the most recent date.",
    "5. Delete the sample rows (yellow cells only) when you are ready to use your own goals.",
    "## How progress and status work",
    "Progress = (current - start) / (target - start), capped between 0% and 100%. It works for goals that go up and goals that go down.",
    "Expected progress = how much of the quarter has passed today. Example: halfway through the quarter, expected progress is 50%.",
    "Status: Done = 100%. Not started = the quarter has not begun. On track = progress is no more than the buffer (Settings, default 15 points) behind expected. At risk = up to two buffers behind. Off track = further behind. Ended = the quarter is over and the key result was not completed.",
    "Objective score = average progress of its key results. Many teams treat about 70% as a good score for an ambitious OKR - adjust to your own way of working.",
    "## Good to know",
    "Yellow cells are for typing. Grey cells contain formulas - leave them as they are.",
    "If a key result has no check-ins yet, its current value equals the start value.",
    "Works in Microsoft Excel 2010 or newer, Excel for Mac, Google Sheets (File > Import) and LibreOffice Calc. No macros.",
])

# ---- Settings
title(st, "Settings", "Yellow cells are yours to edit.")
widths(st, {"A": 34, "B": 18, "C": 4, "D": 28})
for i, (k, v, f) in enumerate([("OKR year", 2027, "0"), ("Status buffer (points behind expected)", 0.15, "0%")]):
    a = st.cell(row=4 + i, column=1, value=k); cf(a, bold=True); a.border = BORDER
    b = st.cell(row=4 + i, column=2, value=v); b.fill = INPUT_FILL; b.border = BORDER; b.number_format = f; cf(b)
st["A7"] = "Quarters follow the calendar year: Q1 = Jan-Mar, Q2 = Apr-Jun, Q3 = Jul-Sep, Q4 = Oct-Dec."; cf(st["A7"], size=9, color="6B7280")
header_row(st, 9, ["Owners / teams (up to 12)"], start_col=4)
owners = ["Alex", "Sam", "Marketing", "Product", "", "", "", "", "", "", "", ""]
for i, o in enumerate(owners):
    c = st.cell(row=10 + i, column=4, value=o or None); c.fill = INPUT_FILL; c.border = BORDER; cf(c)
header_row(st, 9, ["Quarter"], start_col=1); header_row(st, 9, ["Start", ], start_col=2)
for i in range(4):
    a = st.cell(row=10 + i, column=1, value=f"Q{i+1}"); a.border = BORDER; cf(a, bold=True)
    b = st.cell(row=10 + i, column=2, value=f"=DATE($B$4,{3*i+1},1)"); b.number_format = "mmm d, yyyy"; b.border = BORDER; b.fill = GREY_FILL; cf(b)
st["A15"] = "Today"; cf(st["A15"], bold=True)
st["B15"] = "=TODAY()"; st["B15"].number_format = "mmm d, yyyy"; cf(st["B15"])
OWN = f"'{SET}'!$D$10:$D$21"

# ---- Objectives
title(ob, "Objectives", "Choose quarter and owner; progress fills in from the Key Results sheet.")
heads = ["ID", "Quarter", "Objective", "Owner", "Why it matters", "# of KRs", "Avg progress", "Done KRs", "Off track / at risk KRs", "Status"]
header_row(ob, 5, heads)
widths(ob, {"A": 7, "B": 9, "C": 40, "D": 14, "E": 36, "F": 9, "G": 13, "H": 10, "I": 13, "J": 15})
grid(ob, O1, O2, 1, 10, inputs=(2, 3, 4, 5), fmt={7: "0%"}, wrap=(3, 5))
KRS = f"'{KR}'!$B${K1}:$B${K2}"
for r in range(O1, O2 + 1):
    ob.cell(row=r, column=1, value=f'=IF(C{r}="","","O"&(ROW()-{O1-1}))')
    ob.cell(row=r, column=6, value=f'=IF(A{r}="","",COUNTIF({KRS},A{r}))')
    ob.cell(row=r, column=7, value=f'=IF(OR(A{r}="",F{r}=0),"",AVERAGEIF({KRS},A{r},\'{KR}\'!$J${K1}:$J${K2}))')
    ob.cell(row=r, column=8, value=f'=IF(A{r}="","",COUNTIFS({KRS},A{r},\'{KR}\'!$M${K1}:$M${K2},"Done"))')
    ob.cell(row=r, column=9, value=f'=IF(A{r}="","",COUNTIFS({KRS},A{r},\'{KR}\'!$M${K1}:$M${K2},"Off track")+COUNTIFS({KRS},A{r},\'{KR}\'!$M${K1}:$M${K2},"At risk"))')
    ob.cell(row=r, column=10, value=f'=IF(A{r}="","",IF(F{r}=0,"Add key results",IF(H{r}=F{r},"Done",IF(I{r}>0,"Needs attention",IF(COUNTIFS({KRS},A{r},\'{KR}\'!$M${K1}:$M${K2},"Not started")=F{r},"Not started","On track")))))')
    ob.row_dimensions[r].height = 30
dv_list(ob, '"Q1,Q2,Q3,Q4"', f"B{O1}:B{O2}")
dv_list(ob, OWN, f"D{O1}:D{O2}")
ob.conditional_formatting.add(f"G{O1}:G{O2}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="84A98C"))
ob.conditional_formatting.add(f"J{O1}:J{O2}", FormulaRule(formula=[f'$J{O1}="Done"'], fill=GREEN_FILL))
ob.conditional_formatting.add(f"J{O1}:J{O2}", FormulaRule(formula=[f'$J{O1}="Needs attention"'], fill=RED_FILL))
ob.conditional_formatting.add(f"J{O1}:J{O2}", FormulaRule(formula=[f'$J{O1}="On track"'], fill=BLUE_FILL))
ob.freeze_panes = f"D{O1}"
landscape(ob)
samples_o = [("Q1", "Grow our newsletter into a reliable sales channel", "Marketing", "Email drives the highest conversion of any channel"),
             ("Q1", "Launch the new onboarding experience", "Product", "Most cancellations happen in the first 2 weeks"),
             ("Q1", "Build a healthier weekly routine", "Alex", "More energy for work and family"),
             ("Q2", "Expand into wholesale accounts", "Sam", "Diversify revenue beyond direct sales")]
for i, (q, o, w, why) in enumerate(samples_o):
    r = O1 + i
    ob.cell(row=r, column=2, value=q); ob.cell(row=r, column=3, value=o); ob.cell(row=r, column=4, value=w); ob.cell(row=r, column=5, value=why)

# ---- Key Results
title(kr, "Key Results", "Current value = value from the latest check-in (or the start value if none yet).")
heads = ["KR ID", "Objective ID", "Key result", "Owner", "Start", "Target", "Unit", "Current", "Last check-in", "Progress",
         "Expected by today", "Confidence (latest)", "Status", "Quarter", "Objective"]
header_row(kr, 5, heads)
widths(kr, {"A": 10, "B": 11, "C": 42, "D": 13, "E": 9, "F": 9, "G": 8, "H": 10, "I": 13, "J": 11, "K": 11, "L": 12, "M": 12, "N": 9, "O": 36})
grid(kr, K1, K2, 1, 15, inputs=(2, 3, 4, 5, 6, 7), fmt={9: "mmm d, yyyy", 10: "0%", 11: "0%", 5: "#,##0.##", 6: "#,##0.##", 8: "#,##0.##"}, wrap=(3, 15))
OIDS = f"'{OBJ}'!$A${O1}:$A${O2}"
CIA = f"'{CI}'!$A${C1}:$A${C2}"; CIB = f"'{CI}'!$B${C1}:$B${C2}"; CIC = f"'{CI}'!$C${C1}:$C${C2}"; CID = f"'{CI}'!$D${C1}:$D${C2}"
for r in range(K1, K2 + 1):
    kr.cell(row=r, column=1, value=f'=IF(OR(B{r}="",C{r}=""),"",B{r}&"-KR"&COUNTIFS($B${K1}:B{r},B{r},$C${K1}:C{r},"<>"))')
    kr.cell(row=r, column=9, value=f'=IF(A{r}="","",IF(COUNTIF({CIB},A{r})=0,"",SUMPRODUCT(MAX(({CIB}=A{r})*{CIA}))))')
    kr.cell(row=r, column=8, value=f'=IF(A{r}="","",IF(I{r}="",E{r},SUMIFS({CIC},{CIB},A{r},{CIA},I{r})/COUNTIFS({CIB},A{r},{CIA},I{r})))')
    kr.cell(row=r, column=10, value=f'=IF(OR(A{r}="",F{r}=E{r}),"",MAX(0,MIN(1,(H{r}-E{r})/(F{r}-E{r}))))')
    kr.cell(row=r, column=14, value=f'=IF(A{r}="","",IFERROR(INDEX(\'{OBJ}\'!$B${O1}:$B${O2},MATCH(B{r},{OIDS},0)),""))')
    kr.cell(row=r, column=15, value=f'=IF(A{r}="","",IFERROR(INDEX(\'{OBJ}\'!$C${O1}:$C${O2},MATCH(B{r},{OIDS},0)),""))')
    qs = f"DATE('{SET}'!$B$4,3*(VALUE(RIGHT(N{r},1))-1)+1,1)"
    qe = f"DATE('{SET}'!$B$4,3*VALUE(RIGHT(N{r},1))+1,1)"
    kr.cell(row=r, column=11, value=f'=IF(OR(A{r}="",N{r}=""),"",MAX(0,MIN(1,(TODAY()-{qs})/({qe}-{qs}))))')
    kr.cell(row=r, column=12, value=f'=IF(OR(A{r}="",I{r}=""),"",IFERROR(SUMIFS({CID},{CIB},A{r},{CIA},I{r})/COUNTIFS({CIB},A{r},{CIA},I{r},{CID},"<>"),""))')
    buf = f"'{SET}'!$B$5"
    kr.cell(row=r, column=13, value=(f'=IF(OR(A{r}="",J{r}=""),"",IF(J{r}>=1,"Done",IF(N{r}="","",IF(K{r}=0,IF(J{r}>0,"On track","Not started"),'
                                     f'IF(K{r}>=1,"Ended",IF(J{r}>=K{r}-{buf},"On track",IF(J{r}>=K{r}-2*{buf},"At risk","Off track")))))))'))
dv_list(kr, OIDS, f"B{K1}:B{K2}")
dv_list(kr, OWN, f"D{K1}:D{K2}")
kr.conditional_formatting.add(f"J{K1}:J{K2}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="84A98C"))
for s, fill in (("Done", GREEN_FILL), ("On track", BLUE_FILL), ("At risk", AMBER_FILL), ("Off track", RED_FILL), ("Ended", RED_FILL)):
    kr.conditional_formatting.add(f"M{K1}:M{K2}", FormulaRule(formula=[f'$M{K1}="{s}"'], fill=fill))
kr.freeze_panes = f"D{K1}"
landscape(kr)
samples_k = [("O1", "Grow subscribers from 1,200 to 2,000", "Marketing", 1200, 2000, "subs"),
             ("O1", "Raise average open rate from 38% to 45%", "Marketing", 38, 45, "%"),
             ("O1", "Generate $3,000 in sales from email campaigns", "Sam", 0, 3000, "$"),
             ("O2", "Cut onboarding drop-off from 30% to 18%", "Product", 30, 18, "%"),
             ("O2", "Ship 5 new onboarding emails", "Product", 0, 5, "emails"),
             ("O3", "Work out 36 times this quarter", "Alex", 0, 36, "sessions"),
             ("O4", "Sign 4 new wholesale accounts", "Sam", 0, 4, "accounts")]
for i, (o, t, w, s, g, u) in enumerate(samples_k):
    r = K1 + i
    for c, v in zip((2, 3, 4, 5, 6, 7), (o, t, w, s, g, u)):
        kr.cell(row=r, column=c, value=v)

# ---- Check-ins
title(ci, "Check-ins", "Add one row per key result whenever you update it (weekly works well). Newest date wins.")
heads = ["Date", "KR ID", "New value", "Confidence (1-10)", "Note", "Key result (auto)"]
header_row(ci, 5, heads)
widths(ci, {"A": 13, "B": 11, "C": 11, "D": 12, "E": 44, "F": 44})
grid(ci, C1, C2, 1, 6, inputs=(1, 2, 3, 4, 5), fmt={1: "mmm d, yyyy", 3: "#,##0.##"}, wrap=(5,))
for r in range(C1, C2 + 1):
    ci.cell(row=r, column=6, value=f'=IF(B{r}="","",IFERROR(INDEX(\'{KR}\'!$C${K1}:$C${K2},MATCH(B{r},\'{KR}\'!$A${K1}:$A${K2},0)),"KR ID not found"))')
dv_list(ci, f"'{KR}'!$A${K1}:$A${K2}", f"B{C1}:B{C2}")
dv = DataValidation(type="whole", operator="between", formula1="1", formula2="10", allow_blank=True); ci.add_data_validation(dv); dv.add(f"D{C1}:D{C2}")
ci.freeze_panes = f"A{C1}"
landscape(ci)
d0 = dt.date(2027, 1, 8)
samples_c = [(0, "O1-KR1", 1290, 7, "Welcome series live"), (0, "O1-KR2", 39, 6, ""), (0, "O2-KR1", 29, 5, "Baseline confirmed"),
             (0, "O3-KR1", 3, 8, ""), (7, "O1-KR1", 1385, 7, "Giveaway brought 60 new subs"), (7, "O1-KR3", 450, 6, "First promo email"),
             (7, "O2-KR2", 2, 8, "Drafts 1-2 shipped"), (7, "O3-KR1", 6, 8, "")]
for i, (off, k, v, cfd, n) in enumerate(samples_c):
    r = C1 + i
    ci.cell(row=r, column=1, value=d0 + dt.timedelta(days=off)); ci.cell(row=r, column=2, value=k)
    ci.cell(row=r, column=3, value=v); ci.cell(row=r, column=4, value=cfd); ci.cell(row=r, column=5, value=n or None)

# ---- Dashboard
title(db, "OKR Dashboard", "Updates automatically from Objectives, Key Results and Check-ins.")
widths(db, {"A": 16, "B": 13, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 13, "I": 13})
db["A3"] = "Year:"; cf(db["A3"], bold=True); db["B3"] = f"='{SET}'!B4"; cf(db["B3"], bold=True)
KRM = f"'{KR}'!$M${K1}:$M${K2}"; KRJ = f"'{KR}'!$J${K1}:$J${K2}"; KRN = f"'{KR}'!$N${K1}:$N${K2}"; KRA = f"'{KR}'!$A${K1}:$A${K2}"
kpi(db, 5, 1, "Objectives", f"=COUNTIF('{OBJ}'!$A${O1}:$A${O2},\"O*\")")
kpi(db, 5, 2, "Key results", f'=COUNTIF({KRA},"O*")')
kpi(db, 5, 3, "Avg progress", f'=IFERROR(AVERAGE({KRJ}),0)', "0%")
kpi(db, 5, 4, "Done", f'=COUNTIF({KRM},"Done")')
kpi(db, 5, 5, "On track", f'=COUNTIF({KRM},"On track")')
kpi(db, 5, 6, "At risk", f'=COUNTIF({KRM},"At risk")')
kpi(db, 5, 7, "Off track", f'=COUNTIF({KRM},"Off track")+COUNTIF({KRM},"Ended")')
kpi(db, 5, 8, "Check-ins logged", f"=COUNT('{CI}'!$A${C1}:$A${C2})")

db["A9"] = "By quarter"; cf(db["A9"], size=12, bold=True, color=DARK)
header_row(db, 10, ["Quarter", "Objectives", "Key results", "Avg progress", "Done", "On track", "At risk", "Off track / ended", "Not started"])
for i in range(4):
    r = 11 + i; q = f"Q{i+1}"
    vals = [q, f"=COUNTIF('{OBJ}'!$B${O1}:$B${O2},A{r})-COUNTIFS('{OBJ}'!$B${O1}:$B${O2},A{r},'{OBJ}'!$C${O1}:$C${O2},\"\")",
            f'=COUNTIFS({KRN},A{r},{KRA},"O*")', f'=IFERROR(AVERAGEIF({KRN},A{r},{KRJ}),"")',
            f'=COUNTIFS({KRN},A{r},{KRM},"Done")', f'=COUNTIFS({KRN},A{r},{KRM},"On track")', f'=COUNTIFS({KRN},A{r},{KRM},"At risk")',
            f'=COUNTIFS({KRN},A{r},{KRM},"Off track")+COUNTIFS({KRN},A{r},{KRM},"Ended")', f'=COUNTIFS({KRN},A{r},{KRM},"Not started")']
    for c, v in enumerate(vals, 1):
        cell = db.cell(row=r, column=c, value=v); cell.border = BORDER; cf(cell, bold=(c == 1)); cell.alignment = Alignment(horizontal="center")
        cell.fill = GREY_FILL
    db.cell(row=r, column=4).number_format = "0%"
db.conditional_formatting.add("D11:D14", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="84A98C"))

db["A17"] = "By owner"; cf(db["A17"], size=12, bold=True, color=DARK)
header_row(db, 18, ["Owner", "Objectives", "Key results", "Avg KR progress", "Done", "Needs attention"])
for i in range(12):
    r = 19 + i; src = 10 + i
    vals = [f"=IF('{SET}'!D{src}=\"\",\"\",'{SET}'!D{src})",
            f"=IF(A{r}=\"\",\"\",COUNTIFS('{OBJ}'!$D${O1}:$D${O2},A{r},'{OBJ}'!$C${O1}:$C${O2},\"<>\"))",
            f"=IF(A{r}=\"\",\"\",COUNTIFS('{KR}'!$D${K1}:$D${K2},A{r},{KRA},\"O*\"))",
            f"=IF(OR(A{r}=\"\",C{r}=0),\"\",AVERAGEIFS({KRJ},'{KR}'!$D${K1}:$D${K2},A{r},{KRA},\"O*\"))",
            f"=IF(A{r}=\"\",\"\",COUNTIFS('{KR}'!$D${K1}:$D${K2},A{r},{KRM},\"Done\"))",
            f"=IF(A{r}=\"\",\"\",COUNTIFS('{KR}'!$D${K1}:$D${K2},A{r},{KRM},\"At risk\")+COUNTIFS('{KR}'!$D${K1}:$D${K2},A{r},{KRM},\"Off track\")+COUNTIFS('{KR}'!$D${K1}:$D${K2},A{r},{KRM},\"Ended\"))"]
    for c, v in enumerate(vals, 1):
        cell = db.cell(row=r, column=c, value=v); cell.border = BORDER; cf(cell, bold=(c == 1)); cell.alignment = Alignment(horizontal="center")
        cell.fill = GREY_FILL
    db.cell(row=r, column=4).number_format = "0%"
db.conditional_formatting.add("D19:D30", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="84A98C"))
db.conditional_formatting.add("F19:F30", FormulaRule(formula=['AND(ISNUMBER($F19),$F19>0)'], fill=RED_FILL))
landscape(db)
db.freeze_panes = "A4"
wb.active = 1
wb.save(OUT)
print("saved", OUT)
