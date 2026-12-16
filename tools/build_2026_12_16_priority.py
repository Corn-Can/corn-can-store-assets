"""Eisenhower Matrix Priority Task Manager - Excel template (English)."""
import sys
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, PatternFill, Font
from common import *

OUT = sys.argv[1]
N = 200; T1 = 6; T2 = T1 + N - 1
TL = "'Task List'"
Q_FILL = {"1": PatternFill("solid", fgColor="F8D7DA"), "2": PatternFill("solid", fgColor="D9F2E3"),
          "3": PatternFill("solid", fgColor="FFE8B3"), "4": PatternFill("solid", fgColor="E5E7EB")}


def cellf(c, size=10, bold=False, color="374151"):
    c.font = font(False, size=size, bold=bold, color=color)


def grid(ws, r1, r2, c1, c2, inputs=(), fmt=None, center=()):
    for r in range(r1, r2 + 1):
        for cc in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=cc)
            cell.border = BORDER; cellf(cell)
            cell.alignment = Alignment(vertical="center", horizontal="center" if cc in center else None, wrap_text=False)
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
    b.font = font(False, size=16, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center"); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 30; ws.row_dimensions[r + 1].height = 36


wb = Workbook()
hw = wb.active; hw.title = "How to Use"
st = wb.create_sheet("Settings"); tl = wb.create_sheet("Task List")
mx = wb.create_sheet("Matrix"); db = wb.create_sheet("Dashboard")

howto(hw, "Eisenhower Matrix Priority Task Manager - How to Use", [
    "## What's inside (5 sheets)",
    "How to Use: this page.",
    "Settings: the date the workbook treats as 'today', the auto-urgent rule, and your own list of projects / life areas (used in drop-downs and the Dashboard).",
    "Task List: up to 200 tasks. You enter the task, project, Urgent? and Important? (Yes / No), due date, estimated minutes and status. The sheet works out the quadrant, days left, an Overdue / Due today / Due soon flag and the sort order for you.",
    "Matrix: the classic 2 x 2 view - Do First, Schedule, Delegate, Eliminate - filled in automatically with up to 12 open tasks per quadrant, soonest due date first. It shows how many more are hidden if a quadrant has more than 12.",
    "Dashboard: open vs done tasks, completion rate, overdue count, open tasks and estimated hours per quadrant, a quadrant chart and a per-project summary.",
    "## The four quadrants",
    "1 Do First = urgent AND important. Handle these today.",
    "2 Schedule = important but not urgent. Put a time on your calendar for these - this is where planning pays off.",
    "3 Delegate = urgent but not important. Hand off, batch, or keep them short. Use the 'Delegated to / Notes' column to track who has it.",
    "4 Eliminate = neither urgent nor important. Drop them, or do them only when everything else is handled.",
    "## Quick start",
    "1) Settings: type your projects / areas (Work, Home, Health...). Leave the 'today' override empty so the workbook uses your computer's date.",
    "2) Task List: delete the 6 example rows (select the cream-colored input cells only and press Delete) and add your own tasks. Only the cream cells need typing; grey cells are formulas.",
    "3) Mark a task 'Done' in the Status column. It leaves the Matrix and is counted on the Dashboard.",
    "4) Open the Matrix every morning. Start with quadrant 1, then block time for quadrant 2.",
    "## Auto-urgent rule",
    "In Settings you can turn on 'Treat tasks due soon as urgent'. When it is Yes, a task due within the number of days you choose (default 2) counts as urgent even if you typed No. This stops important tasks from quietly sitting in 'Schedule' until they are late. Set it to No if you prefer to decide urgency yourself.",
    "## Tips",
    "Keep task names short and start them with a verb ('Email Sam the draft', 'Book dentist').",
    "The example rows use due dates relative to today, so they always look current. Your own tasks just need a normal date.",
    "The Matrix lists open tasks sorted by due date; tasks without a due date are listed after dated ones.",
    "Statuses: Not started, In progress, Waiting, Delegated, Done. Only 'Done' removes a task from the Matrix.",
    "## Requirements",
    "Works in Microsoft Excel 2010 or newer (Windows / Mac), Excel for the web, Google Sheets and LibreOffice Calc. No macros.",
    "This is a planning tool. It does not sync with any calendar or app.",
])

# ---- Settings
title(st, "Settings", "Cream cells are yours to edit.")
rows = [("Use this date as 'today' (optional - leave empty to use today's date)", None),
        ("Date the workbook uses as today", "=IF(C4=\"\",TODAY(),C4)"),
        ("Treat tasks due soon as urgent? (Yes / No)", "Yes"),
        ("...if due within this many days", 2)]
for i, (lab, val) in enumerate(rows):
    r = 4 + i
    a = st.cell(row=r, column=2, value=lab); cellf(a, bold=True); a.border = BORDER; a.alignment = Alignment(wrap_text=True, vertical="center")
    b = st.cell(row=r, column=3, value=val); cellf(b, 11, True, DARK); b.border = BORDER
    b.fill = GREY_FILL if r == 5 else INPUT_FILL; b.alignment = Alignment(horizontal="center")
    st.row_dimensions[r].height = 30
st["C4"].number_format = st["C5"].number_format = "mmm d, yyyy"
dv_list(st, '"Yes,No"', "C6")
dvn = DataValidation(type="whole", operator="between", formula1="0", formula2="30"); st.add_data_validation(dvn); dvn.add("C7")
header_row(st, 10, ["Projects / Areas"], start_col=2)
PROJ = ["Work", "Home", "Health", "Money", "Family", "Learning", "Side Project", "Errands", "", ""]
for i, p in enumerate(PROJ):
    c = st.cell(row=11 + i, column=2, value=p or None); c.fill = INPUT_FILL; c.border = BORDER; cellf(c)
header_row(st, 10, ["Status options (fixed)"], start_col=4)
STAT = ["Not started", "In progress", "Waiting", "Delegated", "Done"]
for i, s in enumerate(STAT):
    c = st.cell(row=11 + i, column=4, value=s); c.border = BORDER; cellf(c)
widths(st, {"A": 3, "B": 62, "C": 22, "D": 24})

# ---- Task List
title(tl, "Task List", "Type in the cream columns. Quadrant, days left and flags are calculated.")
tl["H2"] = "Today:"; tl["I2"] = "=Settings!C5"; tl["I2"].number_format = "ddd, mmm d, yyyy"
tl["H2"].font = font(False, bold=True); tl["I2"].font = font(False, bold=True, color=DARK)
H = ["#", "Task", "Project / Area", "Urgent?", "Important?", "Due Date", "Est. Minutes", "Status",
     "Delegated to / Notes", "Quadrant", "Days Left", "Flag", "Sort Key", "Matrix Key"]
header_row(tl, 5, H)
TODAY = "Settings!$C$5"
EX = [("Finish quarterly report draft", "Work", "Yes", "Yes", 1, 120, "In progress", ""),
      ("Plan weekly workouts", "Health", "No", "Yes", 6, 30, "Not started", ""),
      ("Reply to vendor emails", "Work", "Yes", "No", 0, 20, "Delegated", "Alex - check Friday"),
      ("Renew car registration", "Money", "No", "Yes", 2, 15, "Not started", ""),
      ("Organize photo folders", "Home", "No", "No", None, 60, "Not started", ""),
      ("Call the bank about card", "Money", "Yes", "Yes", -1, 15, "Done", "")]
for i in range(N):
    r = T1 + i
    tl.cell(row=r, column=1, value=i + 1)
    if i < len(EX):
        t, p, u, im, d, m, s, n = EX[i]
        for col, v in zip((2, 3, 4, 5, 7, 8, 9), (t, p, u, im, m, s, n)):
            tl.cell(row=r, column=col, value=v if v != "" else None)
        if d is not None:
            tl.cell(row=r, column=6, value="=%s%+d" % (TODAY, d) if d else "=" + TODAY)
    eff = 'OR(D{r}="Yes",AND(Settings!$C$6="Yes",F{r}<>"",F{r}-{t}<=Settings!$C$7))'.format(r=r, t=TODAY)
    tl.cell(row=r, column=10, value='=IF(B{r}="","",IF(H{r}="Done","Done",IF(AND({e},E{r}="Yes"),"1 Do First",IF(E{r}="Yes","2 Schedule",IF({e},"3 Delegate","4 Eliminate")))))'.format(r=r, e=eff))
    tl.cell(row=r, column=11, value='=IF(OR(B{r}="",F{r}=""),"",F{r}-{t})'.format(r=r, t=TODAY))
    tl.cell(row=r, column=12, value='=IF(OR(B{r}="",H{r}="Done",F{r}=""),"",IF(K{r}<0,"Overdue",IF(K{r}=0,"Due today",IF(K{r}<=3,"Due soon",""))))'.format(r=r))
    tl.cell(row=r, column=13, value='=IF(OR(B{r}="",H{r}="Done"),"",IF(F{r}="",90000,F{r})+ROW()/100000)'.format(r=r))
    tl.cell(row=r, column=14, value='=IF(M{r}="","",LEFT(J{r},1)&"-"&(COUNTIFS($J${a}:$J${b},J{r},$M${a}:$M${b},"<"&M{r})+1))'.format(r=r, a=T1, b=T2))
grid(tl, T1, T2, 1, 14, inputs=(2, 3, 4, 5, 6, 7, 8, 9), fmt={6: "mmm d, yyyy", 11: "0;-0;0", 13: "0.00000"}, center=(1, 4, 5, 7, 10, 11, 12))
for r in range(T1, T2 + 1):
    tl.cell(row=r, column=6).fill = INPUT_FILL
dv_list(tl, "Settings!$B$11:$B$20", "C%d:C%d" % (T1, T2))
dv_list(tl, '"Yes,No"', "D%d:E%d" % (T1, T2))
dv_list(tl, "Settings!$D$11:$D$15", "H%d:H%d" % (T1, T2))
dvd = DataValidation(type="date", operator="greaterThan", formula1="1", allow_blank=True); tl.add_data_validation(dvd); dvd.add("F%d:F%d" % (T1, T2))
for q, f in Q_FILL.items():
    tl.conditional_formatting.add("J%d:J%d" % (T1, T2), FormulaRule(formula=['LEFT($J%d,1)="%s"' % (T1, q)], fill=f))
tl.conditional_formatting.add("L%d:L%d" % (T1, T2), FormulaRule(formula=['$L%d="Overdue"' % T1], fill=RED_FILL, font=Font(bold=True, color="9B1C1C")))
tl.conditional_formatting.add("L%d:L%d" % (T1, T2), FormulaRule(formula=['$L%d="Due today"' % T1], fill=AMBER_FILL))
tl.conditional_formatting.add("B%d:I%d" % (T1, T2), FormulaRule(formula=['$H%d="Done"' % T1], font=Font(strike=True, color="9CA3AF")))
widths(tl, {"A": 5, "B": 36, "C": 15, "D": 10, "E": 11, "F": 14, "G": 10, "H": 13, "I": 24, "J": 13, "K": 9, "L": 11, "M": 9, "N": 9})
tl.column_dimensions["M"].hidden = True; tl.column_dimensions["N"].hidden = True
tl.freeze_panes = "C6"; tl.auto_filter.ref = "A5:L%d" % T2; landscape(tl)
tl.print_title_rows = "5:5"

# ---- Matrix
title(mx, "Eisenhower Matrix", "Open tasks only, soonest due date first. Updates automatically from the Task List.")
mx["G2"] = "=\"Today: \"&TEXT(Settings!C5,\"ddd, mmm d, yyyy\")"; mx["G2"].font = font(False, bold=True, color=DARK)
QS = [("1", "1  DO FIRST", "Urgent + Important", 1, 4, "C0392B"), ("2", "2  SCHEDULE", "Important, not urgent", 7, 4, "2E7D4F"),
      ("3", "3  DELEGATE", "Urgent, not important", 1, 20, "B7791F"), ("4", "4  ELIMINATE", "Neither urgent nor important", 7, 20, "6B7280")]
K = 12
for q, name, sub, c0, r0, colr in QS:
    mx.merge_cells(start_row=r0, start_column=c0, end_row=r0, end_column=c0 + 4)
    h = mx.cell(row=r0, column=c0, value=name); h.font = font(False, size=14, bold=True, color="FFFFFF")
    h.fill = PatternFill("solid", fgColor=colr); h.alignment = Alignment(vertical="center", indent=1)
    mx.row_dimensions[r0].height = 28
    mx.merge_cells(start_row=r0 + 1, start_column=c0, end_row=r0 + 1, end_column=c0 + 4)
    s = mx.cell(row=r0 + 1, column=c0,
                value='="%s  ·  "&COUNTIF(%s!$J$%d:$J$%d,"%s*")&" open"&IF(COUNTIF(%s!$J$%d:$J$%d,"%s*")>%d,"  (+"&(COUNTIF(%s!$J$%d:$J$%d,"%s*")-%d)&" more in Task List)","")' % (
                    sub, TL, T1, T2, q, TL, T1, T2, q, K, TL, T1, T2, q, K))
    s.font = font(False, size=10, italic=True, color=DARK); s.fill = Q_FILL[q]
    for j, hd in enumerate(["#", "Task", "Project", "Due", "Flag"]):
        c = mx.cell(row=r0 + 2, column=c0 + j, value=hd); c.font = font(False, size=9, bold=True, color=DARK)
        c.fill = Q_FILL[q]; c.border = BORDER; c.alignment = Alignment(horizontal="center")
    for k in range(1, K + 1):
        r = r0 + 2 + k
        key = '"%s-%d"' % (q, k)
        mx.cell(row=r, column=c0, value=k)
        m = 'MATCH(%s,%s!$N$%d:$N$%d,0)' % (key, TL, T1, T2)
        for j, col in ((1, "B"), (2, "C"), (3, "F"), (4, "L")):
            f = '=IFERROR(INDEX(%s!$%s$%d:$%s$%d,%s)&"","")' % (TL, col, T1, col, T2, m) if col != "F" else \
                '=IFERROR(IF(INDEX(%s!$F$%d:$F$%d,%s)="","",INDEX(%s!$F$%d:$F$%d,%s)),"")' % (TL, T1, T2, m, TL, T1, T2, m)
            mx.cell(row=r, column=c0 + j, value=f)
        for j in range(5):
            c = mx.cell(row=r, column=c0 + j); c.border = BORDER; cellf(c)
            c.alignment = Alignment(horizontal="center" if j in (0, 3, 4) else None, vertical="center")
        mx.cell(row=r, column=c0 + 3).number_format = "mmm d"
        mx.conditional_formatting.add(mx.cell(row=r, column=c0 + 4).coordinate,
                                      FormulaRule(formula=['%s="Overdue"' % mx.cell(row=r, column=c0 + 4).coordinate], fill=RED_FILL))
widths(mx, {"A": 4, "B": 34, "C": 13, "D": 9, "E": 10, "F": 3, "G": 4, "H": 34, "I": 13, "J": 9, "K": 10})
landscape(mx); mx.page_setup.fitToHeight = 1

# ---- Dashboard
title(db, "Dashboard", "All numbers update from the Task List.")
R = "%s!$%s$%d:$%s$%d"
B = R % (TL, "B", T1, "B", T2); J = R % (TL, "J", T1, "J", T2); L = R % (TL, "L", T1, "L", T2)
C = R % (TL, "C", T1, "C", T2); G = R % (TL, "G", T1, "G", T2); Hh = R % (TL, "H", T1, "H", T2)
kpi(db, 4, 2, "Total tasks", '=COUNTA(%s)' % B)
kpi(db, 4, 3, "Open", '=COUNTA(%s)-COUNTIF(%s,"Done")' % (B, J))
kpi(db, 4, 4, "Done", '=COUNTIF(%s,"Done")' % J)
kpi(db, 4, 5, "Completion", '=IF(B5=0,0,D5/B5)', "0%")
kpi(db, 4, 6, "Overdue", '=COUNTIF(%s,"Overdue")' % L)
kpi(db, 4, 7, "Due today", '=COUNTIF(%s,"Due today")' % L)
header_row(db, 8, ["Quadrant", "Open tasks", "Est. hours", "Overdue"], start_col=2)
for i, (q, name) in enumerate([("1", "1 Do First"), ("2", "2 Schedule"), ("3", "3 Delegate"), ("4", "4 Eliminate")]):
    r = 9 + i
    db.cell(row=r, column=2, value=name).fill = Q_FILL[q]
    db.cell(row=r, column=3, value='=COUNTIF(%s,"%s*")' % (J, q))
    db.cell(row=r, column=4, value='=SUMIFS(%s,%s,"%s*")/60' % (G, J, q))
    db.cell(row=r, column=5, value='=COUNTIFS(%s,"%s*",%s,"Overdue")' % (J, q, L))
db.cell(row=13, column=2, value="Total open")
db.cell(row=13, column=3, value="=SUM(C9:C12)"); db.cell(row=13, column=4, value="=SUM(D9:D12)"); db.cell(row=13, column=5, value="=SUM(E9:E12)")
grid(db, 9, 13, 2, 5, fmt={4: "0.0"}, center=(3, 4, 5))
for cc in range(2, 6): db.cell(row=13, column=cc).font = font(False, bold=True)
for q in range(4): db.cell(row=9 + q, column=2).fill = list(Q_FILL.values())[q]
header_row(db, 16, ["Project / Area", "Open", "Done", "Overdue", "Est. hours open"], start_col=2)
for i in range(10):
    r = 17 + i
    db.cell(row=r, column=2, value='=IF(Settings!B%d="","",Settings!B%d)' % (11 + i, 11 + i))
    db.cell(row=r, column=3, value='=IF(B{r}="","",COUNTIFS({C},B{r},{B},"<>")-D{r})'.format(r=r, C=C, B=B))
    db.cell(row=r, column=4, value='=IF(B{r}="","",COUNTIFS({C},B{r},{J},"Done"))'.format(r=r, C=C, J=J))
    db.cell(row=r, column=5, value='=IF(B{r}="","",COUNTIFS({C},B{r},{L},"Overdue"))'.format(r=r, C=C, L=L))
    db.cell(row=r, column=6, value='=IF(B{r}="","",SUMIFS({G},{C},B{r},{J},"<>Done")/60)'.format(r=r, C=C, G=G, J=J))
grid(db, 17, 26, 2, 6, fmt={6: "0.0"}, center=(3, 4, 5, 6))
ch = BarChart(); ch.type = "bar"; ch.title = "Open tasks by quadrant"; ch.legend = None
ch.add_data(Reference(db, min_col=3, min_row=8, max_row=12), titles_from_data=True)
ch.set_categories(Reference(db, min_col=2, min_row=9, max_row=12))
ch.height = 7; ch.width = 13; ch.y_axis.majorGridlines = None
db.add_chart(ch, "H4")
widths(db, {"A": 3, "B": 18, "C": 13, "D": 13, "E": 13, "F": 16, "G": 13})
landscape(db); db.page_setup.fitToHeight = 1

wb.save(OUT)
print("saved", OUT)
