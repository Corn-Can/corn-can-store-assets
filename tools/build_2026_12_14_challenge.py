"""75-Day (or any length) Challenge Tracker Excel template (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, PatternFill, Font
from openpyxl.utils import get_column_letter as L
from common import *

OUT = sys.argv[1]
CJ = False
MAXD = 100
NR = 8
START = dt.date(2026, 12, 8)  # sample start date

def grid(ws, r1, r2, c1, c2, input_cols=(), fmt=None, center=()):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDER; cell.font = font(CJ, size=10)
            cell.alignment = Alignment(vertical="center", wrap_text=True, horizontal="center" if c in center else None)
            if c in input_cols: cell.fill = INPUT_FILL
            if fmt and c in fmt: cell.number_format = fmt[c]

def dv_list(ws, formula, rng, err=False):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True, showErrorMessage=err)
    ws.add_data_validation(dv); dv.add(rng)

def kpi(ws, r, c, label, formula, fmtc="0", span=1):
    a = ws.cell(row=r, column=c, value=label)
    a.font = font(CJ, size=10, bold=True, color="FFFFFF"); a.fill = HEAD_FILL
    a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    b = ws.cell(row=r + 1, column=c, value=formula)
    b.font = font(CJ, size=16, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 32; ws.row_dimensions[r + 1].height = 40

wb = Workbook()
hw = wb.active; hw.title = "How to Use"
su = wb.create_sheet("Setup"); db = wb.create_sheet("Dashboard"); lg = wb.create_sheet("Daily Log")
gr = wb.create_sheet("Progress Grid"); wk = wb.create_sheet("Weekly Check-in")

howto(hw, "75-Day Challenge Tracker - How to Use", [
    "## What's inside (6 sheets)",
    "How to Use: this page.",
    "Setup: your challenge name, start date, length (1-100 days, 75 by default), mode (Flexible or Strict) and up to 8 daily rules that you choose yourself.",
    "Dashboard: what day you're on, days completed, days missed, current and best streak, completion %, days left, expected finish date, and how often you've kept each rule (table + chart).",
    "Daily Log: one row per day, dated automatically from your start date. Mark each rule Y when you've done it. The sheet counts it, marks the day Yes / Missed / Today and keeps your streak.",
    "Progress Grid: a 10 x 10 grid of day numbers that turns green for completed days and red for missed days - a quick picture of the whole challenge.",
    "Weekly Check-in: one row per week with the days you completed that week (automatic), plus space for your energy score, biggest win, hardest part and what you'll change next week.",
    "## Quick start",
    "1. Clear the sample: on Daily Log, select the yellow rule cells (columns C to J) and the Mood and Notes cells and press Delete. Do the same for the yellow cells on Weekly Check-in. Don't delete rows or columns - the formulas live there.",
    "2. On Setup, enter your start date and length. Common lengths: 21, 30, 66, 75 or 100 days.",
    "3. Write your daily rules (up to 8) and set Active to Y for each one you want to count. Set a rule to N to pause it without deleting it.",
    "4. Choose a mode. Flexible: a missed day is recorded and you keep going. Strict: a missed day sends your current run back to day 0 - the Dashboard then shows the day you're on in your current attempt and a new expected finish date.",
    "5. Each evening, open Daily Log and type Y (or pick it from the drop-down) under every rule you completed today.",
    "## How the numbers work",
    "A day counts as complete (Yes) when every active rule is marked Y. A past day that isn't complete shows Missed. Today shows Today until it's complete.",
    "Current streak = completed days in a row up to today (today only counts once it's complete). Best streak = your longest run so far.",
    "Flexible mode: days left = length - days elapsed; finish date = start date + length - 1.",
    "Strict mode: you're on day (current streak) of your challenge; days left = length - current streak; the finish date moves out each time you miss a day.",
    "Rule completion % = days a rule was marked Y / days elapsed so far.",
    "## Ideas for rules",
    "Pick rules that fit you, e.g. a daily workout or walk, a water goal, reading 10 pages, following your own eating plan, no alcohol, a progress photo, a bedtime, 10 minutes of tidying, no social media before noon, journaling. Choose what's realistic and safe for you; this tracker doesn't give fitness, diet or medical advice.",
    "## Works with",
    "Microsoft Excel 2010 or later (Windows and Mac), Excel for the web, Google Sheets (File > Import) and LibreOffice Calc. No macros.",
    "This is an independent template made by Corn_Can. It isn't affiliated with any branded challenge program. For personal use; please don't resell or share the file.",
])

# ---------- Setup
title(su, "Challenge Setup", "Yellow = your input. Everything else updates from here.")
widths(su, {"A": 26, "B": 42, "C": 14, "D": 50})
rows = [("Challenge name", "My 75-Day Challenge"), ("Start date", START), ("Length (days, 1-100)", 75),
        ("Mode", "Flexible")]
for i, (k, v) in enumerate(rows):
    r = 4 + i
    a = su.cell(row=r, column=1, value=k); a.font = font(CJ, bold=True, size=11); a.border = BORDER
    b = su.cell(row=r, column=2, value=v); b.fill = INPUT_FILL; b.border = BORDER; b.font = font(CJ, size=11)
    b.alignment = Alignment(horizontal="left")
su["B5"].number_format = "ddd, mmm d, yyyy"
su["C4"] = "Last day:"; su["D4"] = "=B5+B6-1"; su["D4"].number_format = "ddd, mmm d, yyyy"
su["C4"].font = su["D4"].font = font(CJ, bold=True, size=10, color=DARK)
su["C5"] = "Flexible = keep going after a miss. Strict = a miss resets the current run to day 0."
su.merge_cells("C5:D7"); su["C5"].alignment = Alignment(wrap_text=True, vertical="top"); su["C5"].font = font(CJ, size=9, italic=True, color="6B7280")
dvn = DataValidation(type="whole", operator="between", formula1="1", formula2=str(MAXD), showErrorMessage=True,
                     error="Enter a whole number from 1 to 100.")
su.add_data_validation(dvn); dvn.add("B6")
dvd = DataValidation(type="date", operator="greaterThan", formula1="1", showErrorMessage=True, error="Enter a date.")
su.add_data_validation(dvd); dvd.add("B5")
dv_list(su, '"Flexible,Strict"', "B7", True)
header_row(su, 10, ["#", "Daily rule (your own words)", "Active? (Y/N)", "Note / how you'll do it"])
sample_rules = [("Workout or walk 45 min", "Y", "Any movement you enjoy"), ("Drink my water goal", "Y", "Keep a bottle on the desk"),
                ("Read 10 pages", "Y", "Non-fiction or anything I like"), ("Follow my eating plan", "Y", "My own plan, no cheat meals"),
                ("In bed by 11 pm", "Y", "Phone charges outside bedroom"), ("", "N", ""), ("", "N", ""), ("", "N", "")]
for i, (nm, act, note) in enumerate(sample_rules):
    r = 11 + i
    su.cell(row=r, column=1, value=i + 1); su.cell(row=r, column=2, value=nm or None)
    su.cell(row=r, column=3, value=act); su.cell(row=r, column=4, value=note or None)
grid(su, 11, 18, 1, 4, input_cols=(2, 3, 4), center=(1, 3))
dv_list(su, '"Y,N"', "C11:C18", True)
su["A20"] = "Active rules:"; su["B20"] = '=COUNTIFS(B11:B18,"<>",C11:C18,"Y")'
su["A20"].font = su["B20"].font = font(CJ, bold=True, size=11)
su["B20"].alignment = Alignment(horizontal="left")
su.freeze_panes = "A4"
landscape(su)

LEN = "Setup!$B$6"; ST = "Setup!$B$5"; MODE = "Setup!$B$7"

# ---------- Daily Log
title(lg, "Daily Log", "Type Y under each rule you completed. Yellow = your input. Rows after your challenge length turn grey.")
heads = ["Day", "Date"] + ["Rule %d" % (i + 1) for i in range(NR)] + ["Done", "Needed", "Status", "Streak", "Mood (1-5)", "Notes"]
lg["A4"] = "counts?"; lg["A4"].font = font(CJ, size=8, italic=True, color="6B7280")
for i in range(NR):
    col = 3 + i
    c = lg.cell(row=4, column=col, value='=IF(AND(Setup!$B$%d<>"",Setup!$C$%d="Y"),"Y","N")' % (11 + i, 11 + i))
    c.font = font(CJ, size=8, color="6B7280"); c.alignment = Alignment(horizontal="center")
header_row(lg, 5, heads)
for i in range(NR):
    lg.cell(row=5, column=3 + i, value='=IF(Setup!$B$%d="","(rule %d)",Setup!$B$%d)' % (11 + i, i + 1, 11 + i))
lg.row_dimensions[5].height = 46
FR, LR = 6, 5 + MAXD
sample = {1: "YYYYY", 2: "YYYYY", 3: "YYYYY", 4: "YYY.Y", 5: "YYYYY", 6: "YYYYY", 7: "YY..."}
moods = {1: 4, 2: 3, 3: 4, 4: 2, 5: 4, 6: 5, 7: None}
notes = {1: "Day 1 - excited", 4: "Late meeting, skipped plan at dinner", 6: "Felt great on the walk", 7: "In progress"}
for d in range(1, MAXD + 1):
    r = FR + d - 1
    lg.cell(row=r, column=1, value=d)
    lg.cell(row=r, column=2, value="=IF(A%d>%s,\"\",%s+A%d-1)" % (r, LEN, ST, r))
    for i, ch in enumerate(sample.get(d, "")):
        if ch == "Y": lg.cell(row=r, column=3 + i, value="Y")
    lg.cell(row=r, column=11, value='=IF(A{r}>{L},"",SUMPRODUCT((C{r}:J{r}="Y")*($C$4:$J$4="Y")))'.format(r=r, L=LEN))
    lg.cell(row=r, column=12, value='=IF(A{r}>{L},"",COUNTIF($C$4:$J$4,"Y"))'.format(r=r, L=LEN))
    lg.cell(row=r, column=13, value='=IF(OR(A{r}>{L},L{r}=0),"",IF(K{r}>=L{r},"Yes",IF(B{r}<TODAY(),"Missed",IF(B{r}=TODAY(),"Today",""))))'.format(r=r, L=LEN))
    prev = "0" if d == 1 else "N%d" % (r - 1)
    lg.cell(row=r, column=14, value='=IF(M{r}="Yes",{p}+1,0)'.format(r=r, p=prev))
    if moods.get(d): lg.cell(row=r, column=15, value=moods[d])
    if d in notes: lg.cell(row=r, column=16, value=notes[d])
grid(lg, FR, LR, 1, 16, input_cols=tuple(range(3, 11)) + (15, 16), fmt={2: "ddd mmm d"}, center=tuple(range(1, 16)))
dv_list(lg, '"Y"', "C%d:J%d" % (FR, LR))
dvm = DataValidation(type="whole", operator="between", formula1="1", formula2="5", allow_blank=True); lg.add_data_validation(dvm); dvm.add("O%d:O%d" % (FR, LR))
rngall = "A%d:P%d" % (FR, LR)
lg.conditional_formatting.add(rngall, FormulaRule(formula=["$A%d>%s" % (FR, LEN)], fill=PatternFill("solid", fgColor="E5E7EB"), font=Font(color="9CA3AF")))
lg.conditional_formatting.add("M%d:M%d" % (FR, LR), FormulaRule(formula=['$M%d="Yes"' % FR], fill=GREEN_FILL))
lg.conditional_formatting.add("M%d:M%d" % (FR, LR), FormulaRule(formula=['$M%d="Missed"' % FR], fill=RED_FILL))
lg.conditional_formatting.add("M%d:M%d" % (FR, LR), FormulaRule(formula=['$M%d="Today"' % FR], fill=AMBER_FILL))
lg.conditional_formatting.add("C%d:J%d" % (FR, LR), FormulaRule(formula=['C$4="N"'], fill=PatternFill("solid", fgColor="F3F4F6")))
lg.conditional_formatting.add("C%d:J%d" % (FR, LR), FormulaRule(formula=['C%d="Y"' % FR], fill=GREEN_FILL))
lg.conditional_formatting.add(rngall, FormulaRule(formula=["$B%d=TODAY()" % FR], font=Font(bold=True)))
widths(lg, {"A": 6, "B": 12, "K": 7, "L": 8, "M": 9, "N": 8, "O": 8, "P": 34})
for i in range(NR): lg.column_dimensions[L(3 + i)].width = 12
lg.freeze_panes = "C6"
landscape(lg)

# ---------- Dashboard
LOG = "'Daily Log'!"
ST_R = "%s$M$%d:$M$%d" % (LOG, FR, LR); SK_R = "%s$N$%d:$N$%d" % (LOG, FR, LR)
title(db, "=Setup!B4", "Your challenge at a glance. Everything here is calculated - no typing needed.")
widths(db, {L(c): 17 for c in range(1, 9)})
# helpers row 30+
db["A30"] = "Helpers (don't edit)"; db["A30"].font = font(CJ, size=8, italic=True, color="9CA3AF")
db["A31"] = "Raw day today"; db["B31"] = "=TODAY()-%s+1" % ST
db["A32"] = "Days elapsed"; db["B32"] = "=MAX(0,MIN(%s,B31))" % LEN
db["A33"] = "Today done?"; db["B33"] = '=IF(AND(B31>=1,B31<=%s),IF(INDEX(%s,B31)="Yes",1,0),0)' % (LEN, ST_R)
db["A34"] = "Current streak"; db["B34"] = '=IF(B32=0,0,IF(B31>%s,INDEX(%s,%s),IF(B33=1,INDEX(%s,B32),IF(B32>1,INDEX(%s,B32-1),0))))' % (LEN, SK_R, LEN, SK_R, SK_R)
for r in range(31, 35):
    db.cell(row=r, column=1).font = db.cell(row=r, column=2).font = font(CJ, size=8, color="9CA3AF")
kpi(db, 4, 1, "Today is", '=IF(B31<1,"Starts in "&(1-B31)&" d",IF(B31>%s,"Finished","Day "&B31))' % LEN, "@")
kpi(db, 4, 2, "Mode", "=%s" % MODE, "@")
kpi(db, 4, 3, "Days completed", '=COUNTIF(%s,"Yes")' % ST_R)
kpi(db, 4, 4, "Days missed", '=COUNTIF(%s,"Missed")' % ST_R)
kpi(db, 4, 5, "Current streak", "=B34")
kpi(db, 4, 6, "Best streak", "=MAX(%s)" % SK_R)
kpi(db, 7, 1, "Challenge length", "=%s" % LEN)
kpi(db, 7, 2, "Completion % (of days so far)", '=IF(B32=0,0,C5/B32)', "0%")
kpi(db, 7, 3, "Progress to goal", '=IF(%s="Strict",B34,C5)/%s' % (MODE, LEN), "0%")
kpi(db, 7, 4, "Days left", '=IF(%s="Strict",%s-B34,%s-B32+IF(AND(B31>=1,B31<=%s),1-B33,0))' % (MODE, LEN, LEN, LEN))
kpi(db, 7, 5, "Expected finish", '=IF(%s="Strict",IF(B31<1,%s+%s-1,TODAY()+%s-B34-IF(B33=1,0,1)),%s+%s-1)' % (MODE, ST, LEN, LEN, ST, LEN), "mmm d, yyyy")
kpi(db, 7, 6, "Attempt # (Strict)", '=IF(%s="Strict",D5+1,"-")' % MODE)
db["A10"] = ('=IF(%s="Strict","Strict mode: you are on day "&B34&" of "&%s&" in attempt #"&(D5+1)&".",'
             '"Flexible mode: "&C5&" of "&%s&" days completed so far.")') % (MODE, LEN, LEN)
db.merge_cells("A10:F10"); db["A10"].font = font(CJ, size=12, bold=True, color=DARK); db["A10"].fill = CORN_FILL
db["A10"].alignment = Alignment(horizontal="center", vertical="center"); db.row_dimensions[10].height = 28
header_row(db, 12, ["#", "Rule", "Active", "Days kept", "Kept %", "Bar"])
db.merge_cells("F12:F12")
for i in range(NR):
    r = 13 + i; col = L(3 + i)
    db.cell(row=r, column=1, value=i + 1)
    db.cell(row=r, column=2, value='=IF(Setup!B%d="","(rule %d)",Setup!B%d)' % (11 + i, i + 1, 11 + i))
    db.cell(row=r, column=3, value="=%s%s$4" % (LOG, col))
    db.cell(row=r, column=4, value='=COUNTIF(%s%s$%d:%s$%d,"Y")' % (LOG, col, FR, col, LR))
    db.cell(row=r, column=5, value='=IF(OR(C%d="N",$B$32=0),0,MIN(1,D%d/$B$32))' % (r, r))
    db.cell(row=r, column=6, value='=REPT("|",ROUND(E%d*20,0))' % r)
grid(db, 13, 20, 1, 6, fmt={5: "0%"}, center=(1, 3, 4, 5))
for r in range(13, 21):
    db.cell(row=r, column=6).font = Font(name="Calibri", size=10, color="52796F", bold=True)
    db.cell(row=r, column=6).alignment = Alignment(vertical="center", wrap_text=False)
db.column_dimensions["B"].width = 26
ch = BarChart(); ch.type = "bar"; ch.style = 10; ch.title = "How often you kept each rule"
ch.y_axis.number_format = "0%"; ch.y_axis.scaling.min = 0; ch.y_axis.scaling.max = 1
ch.add_data(Reference(db, min_col=5, min_row=12, max_row=20), titles_from_data=True)
ch.set_categories(Reference(db, min_col=2, min_row=13, max_row=20)); ch.legend = None
ch.height = 7.5; ch.width = 15
ch.x_axis.scaling.orientation = "maxMin"
db.add_chart(ch, "H4")
landscape(db)

# ---------- Progress Grid
title(gr, "Progress Grid", "Green = completed, red = missed, amber = today, grey = after your last day.")
for c in range(1, 11): gr.column_dimensions[L(c)].width = 9
for rr in range(10):
    gr.row_dimensions[4 + rr].height = 40
    for cc in range(10):
        n = rr * 10 + cc + 1
        cell = gr.cell(row=4 + rr, column=1 + cc, value=n)
        cell.alignment = Alignment(horizontal="center", vertical="center"); cell.border = BORDER
        cell.font = Font(name="Calibri", size=14, bold=True, color=DARK)
GR = "A4:J13"
gr.conditional_formatting.add(GR, FormulaRule(formula=["A4>%s" % LEN], fill=PatternFill("solid", fgColor="F3F4F6"), font=Font(color="D1D5DB"), stopIfTrue=True))
gr.conditional_formatting.add(GR, FormulaRule(formula=['INDEX(%s,A4)="Yes"' % ST_R], fill=PatternFill("solid", fgColor="8FD1A8"), stopIfTrue=True))
gr.conditional_formatting.add(GR, FormulaRule(formula=['INDEX(%s,A4)="Missed"' % ST_R], fill=PatternFill("solid", fgColor="F1A7AE"), stopIfTrue=True))
gr.conditional_formatting.add(GR, FormulaRule(formula=['INDEX(%s,A4)="Today"' % ST_R], fill=PatternFill("solid", fgColor=CORN), stopIfTrue=True))
gr["A15"] = '="Completed: "&Dashboard!C5&"   Missed: "&Dashboard!D5&"   Current streak: "&Dashboard!E5&"   Best streak: "&Dashboard!F5'
gr.merge_cells("A15:J15"); gr["A15"].font = font(CJ, size=12, bold=True, color=DARK); gr["A15"].alignment = Alignment(horizontal="center")
landscape(gr)

# ---------- Weekly Check-in
title(wk, "Weekly Check-in", "Days completed fills in by itself. Yellow = your reflection.")
header_row(wk, 4, ["Week", "From", "To", "Days completed", "Days in week", "Energy (1-5)", "Biggest win", "Hardest part", "What I'll change next week"])
NW = 15
wsamp = {1: (4, "Didn't skip a workout", "Dinner on a busy day", "Prep dinner the night before")}
for w in range(1, NW + 1):
    r = 4 + w
    wk.cell(row=r, column=1, value=w)
    wk.cell(row=r, column=2, value='=IF(%d>%s,"",%s+%d)' % (7 * w - 6, LEN, ST, 7 * (w - 1)))
    wk.cell(row=r, column=3, value='=IF(%d>%s,"",%s+MIN(%d,%s)-1)' % (7 * w - 6, LEN, ST, 7 * w, LEN))
    wk.cell(row=r, column=4, value='=IF(%d>%s,"",COUNTIFS(%s$A$%d:$A$%d,">=%d",%s$A$%d:$A$%d,"<=%d",%s,"Yes"))' % (7 * w - 6, LEN, LOG, FR, LR, 7 * w - 6, LOG, FR, LR, 7 * w, ST_R))
    wk.cell(row=r, column=5, value='=IF(%d>%s,"",MIN(%d,%s)-%d)' % (7 * w - 6, LEN, 7 * w, LEN, 7 * w - 7))
    if w in wsamp:
        for k, v in enumerate(wsamp[w]): wk.cell(row=r, column=6 + k, value=v)
    wk.row_dimensions[r].height = 30
grid(wk, 5, 4 + NW, 1, 9, input_cols=(6, 7, 8, 9), fmt={2: "mmm d", 3: "mmm d"}, center=(1, 2, 3, 4, 5, 6))
dvm2 = DataValidation(type="whole", operator="between", formula1="1", formula2="5", allow_blank=True); wk.add_data_validation(dvm2); dvm2.add("F5:F%d" % (4 + NW))
wk.conditional_formatting.add("A5:I%d" % (4 + NW), FormulaRule(formula=['$B5=""'], fill=PatternFill("solid", fgColor="E5E7EB"), font=Font(color="9CA3AF")))
widths(wk, {"A": 7, "B": 10, "C": 10, "D": 11, "E": 10, "F": 10, "G": 30, "H": 30, "I": 34})
wk.freeze_panes = "A5"
landscape(wk)

wb.active = 2
wb.save(OUT)
print("saved", OUT)
