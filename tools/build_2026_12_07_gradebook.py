"""Teacher Gradebook & Attendance Tracker (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter as L
from common import *

C = False
OUT = sys.argv[1]
D = dt.date
NS, NA, ND = 40, 60, 100          # students, assignments, attendance days
S0 = 7                            # first student row in Gradebook
SL = S0 + NS - 1                  # last student row
A0 = 11                           # first assignment column (K)
AL = A0 + NA - 1                  # last assignment column (BR)
AC0, ACL = L(A0), L(AL)
PCT = '0.0%'

wb = Workbook()
hw = wb.active; hw.title = "How to Use"
howto(hw, "Teacher Gradebook & Attendance Tracker – How to Use", [
    "## What this file does",
    "A complete gradebook for one class: a student roster, an assignment list, a weighted gradebook that calculates each student's category averages, final percentage and letter grade, a daily attendance register, a one-page student progress report, and a class dashboard with a grade distribution chart.",
    "Light-yellow cells are for your input. White cells contain formulas – please don't type over them.",
    "## 1. Setup",
    "Enter the class name, teacher, term and the 'needs attention' threshold (default 70%). Set up to 5 grading categories with their weights (e.g. Homework 20%, Quizzes 20%, Tests 40% ...). Weights should add up to 100%; if a category has no graded work yet, the final grade is calculated from the categories that do. Edit the letter-grade scale (minimum % for each letter, lowest first).",
    "## 2. Roster",
    "List up to 40 students (ID, first and last name, parent/guardian contact, notes). Names flow automatically into the Gradebook, Attendance and Student Report sheets.",
    "## 3. Assignments",
    "Add up to 60 assignments: name, category (drop-down from your Setup categories), date and maximum points. The class average, number graded and number missing are calculated for each assignment.",
    "## 4. Gradebook",
    "Enter each student's score under the assignment column. Special codes: type M for missing work (counts as 0) or EX for excused (ignored – it does not affect the grade). Leave a cell blank if the work isn't graded yet. Category averages = points earned ÷ points possible in that category. Final % = weighted average of the category averages. Final grades below your threshold are highlighted red; M cells are highlighted too.",
    "## 5. Attendance",
    "Type the date of each class day in the yellow date row (up to 100 days), then mark each student P (present), A (absent), T (tardy) or E (excused absence). Totals and attendance rate are calculated automatically: attendance rate = (P + T) ÷ all marked days. Absences are highlighted red and tardies amber.",
    "## 6. Student Report",
    "Choose a student from the drop-down to see a printable one-page progress report: final grade, category averages, missing work, attendance, and every assignment score. Add a comment and print or save as PDF for parent conferences.",
    "## 7. Dashboard",
    "Class average, highest and lowest grade, number of students below your threshold, total missing assignments, average attendance rate, and a grade-distribution chart.",
    "## Tips",
    "The sample students and scores are only examples – select the yellow cells and press Delete to clear them. Don't delete whole rows or columns, because formulas refer to them. For several classes, make one copy of the file per class.",
    "Grading policies differ by school: check the weights and grade scale against your school's or district's policy.",
    "Works in Microsoft Excel 2010 or later (Windows/Mac), Excel for the web, Google Sheets and LibreOffice Calc.",
    "Made by Corn_Can. For personal/classroom use – please don't resell or share the file.",
])

# ---------------- Setup ----------------
st = wb.create_sheet("Setup")
title(st, "Class Setup", "Enter your class details, grading categories, weights and grade scale.")
for i, (k, v, f) in enumerate([("Class / Course", "Grade 8 Science – Period 2", None), ("Teacher", "Ms. Rivera", None),
                                ("Term / School Year", "Spring 2027", None), ("Needs-attention threshold", 0.7, '0%')]):
    a = st.cell(4 + i, 1, k); a.font = font(bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = st.cell(4 + i, 2, v); b.fill = INPUT_FILL; b.border = BORDER
    if f: b.number_format = f
header_row(st, 9, ["Category", "Weight"])
cats = [("Homework", 0.2), ("Quizzes", 0.2), ("Tests", 0.4), ("Projects", 0.1), ("Participation", 0.1)]
for i, (n, w) in enumerate(cats):
    for col, v in ((1, n), (2, w)):
        c = st.cell(10 + i, col, v); c.fill = INPUT_FILL; c.border = BORDER
    st.cell(10 + i, 2).number_format = '0%'
st["A15"] = "Total weight"; st["A15"].font = font(bold=True)
st["B15"] = "=SUM(B10:B14)"; st["B15"].number_format = '0%'; st["B15"].font = font(bold=True)
st["C15"] = '=IF(ROUND(B15,4)=1,"✓ OK","Weights should add up to 100%")'
st.conditional_formatting.add("B15:C15", FormulaRule(formula=['ROUND($B$15,4)<>1'], fill=RED_FILL))
header_row(st, 9, ["Letter", "Minimum %"], start_col=4)
for i, (g, m) in enumerate([("F", 0), ("D", 0.6), ("C", 0.7), ("B", 0.8), ("A", 0.9)]):
    for col, v in ((4, g), (5, m)):
        c = st.cell(10 + i, col, v); c.fill = INPUT_FILL; c.border = BORDER; c.alignment = Alignment(horizontal="center")
    st.cell(10 + i, 5).number_format = '0%'
st["D16"] = "List letters from the lowest minimum to the highest."
st["D16"].font = font(size=9, italic=True, color="6B7280")
widths(st, {"A": 28, "B": 30, "C": 30, "D": 10, "E": 12})
landscape(st)

# ---------------- Roster ----------------
ro = wb.create_sheet("Roster")
title(ro, "Student Roster", "Up to 40 students. Names flow into every other sheet.")
header_row(ro, 4, ["#", "Student ID", "First Name", "Last Name", "Parent / Guardian", "Contact (phone / email)", "Notes"])
students = [("S1001", "Ava", "Johnson", "Karen Johnson", "555-0142", ""), ("S1002", "Liam", "Chen", "David Chen", "555-0178", "Seat near front"),
            ("S1003", "Maya", "Patel", "Priya Patel", "555-0113", ""), ("S1004", "Noah", "Garcia", "Rosa Garcia", "555-0190", "IEP – extra time on tests"),
            ("S1005", "Ella", "Smith", "John Smith", "555-0125", ""), ("S1006", "Ethan", "Brown", "Lisa Brown", "555-0167", "")]
for i in range(NS):
    r = 5 + i
    ro.cell(r, 1, i + 1).alignment = Alignment(horizontal="center")
    ro.cell(r, 1).border = BORDER
    for col in range(2, 8):
        c = ro.cell(r, col); c.fill = INPUT_FILL; c.border = BORDER
    if i < len(students):
        for j, v in enumerate(students[i]):
            ro.cell(r, 2 + j, v)
widths(ro, {"A": 5, "B": 12, "C": 16, "D": 16, "E": 22, "F": 26, "G": 30})
ro.freeze_panes = "A5"; landscape(ro)

# ---------------- Assignments ----------------
asg = wb.create_sheet("Assignments")
title(asg, "Assignments", "Up to 60 assignments. Category drop-down comes from Setup.")
header_row(asg, 4, ["#", "Assignment", "Category", "Date", "Max Points", "Class Avg %", "# Graded", "# Missing"])
alist = [("Lab Safety Quiz", "Quizzes", D(2027, 1, 8), 10), ("Homework 1: Matter", "Homework", D(2027, 1, 12), 20),
         ("Homework 2: Atoms", "Homework", D(2027, 1, 19), 20), ("Quiz 1: Atomic Structure", "Quizzes", D(2027, 1, 22), 25),
         ("Unit 1 Test", "Tests", D(2027, 1, 29), 100), ("Periodic Table Project", "Projects", D(2027, 2, 5), 50),
         ("Participation – January", "Participation", D(2027, 1, 31), 10), ("Homework 3: Bonds", "Homework", D(2027, 2, 9), 20)]
dv_cat = DataValidation(type="list", formula1="=Setup!$A$10:$A$14", allow_blank=True)
asg.add_data_validation(dv_cat); dv_cat.add("C5:C%d" % (4 + NA))
GB = "Gradebook!$%s$%d:$%s$%d" % (AC0, S0, ACL, SL)
for i in range(NA):
    r = 5 + i
    asg.cell(r, 1, i + 1).alignment = Alignment(horizontal="center"); asg.cell(r, 1).border = BORDER
    for col in range(2, 6):
        c = asg.cell(r, col); c.fill = INPUT_FILL; c.border = BORDER
    asg.cell(r, 4).number_format = 'mmm d, yyyy'
    if i < len(alist):
        for j, v in enumerate(alist[i]):
            asg.cell(r, 2 + j, v)
    col = "INDEX(%s,0,A%d)" % (GB, r)
    asg.cell(r, 6, '=IF(OR(B{r}="",N(E{r})=0,COUNT({c})=0),"",AVERAGE({c})/E{r})'.format(r=r, c=col)).number_format = PCT
    asg.cell(r, 7, '=IF(B{r}="","",COUNT({c}))'.format(r=r, c=col))
    asg.cell(r, 8, '=IF(B{r}="","",COUNTIF({c},"M"))'.format(r=r, c=col))
    for col_ in (6, 7, 8):
        asg.cell(r, col_).border = BORDER; asg.cell(r, col_).alignment = Alignment(horizontal="center")
asg.conditional_formatting.add("H5:H%d" % (4 + NA), CellIsRule(operator="greaterThan", formula=["0"], fill=RED_FILL))
widths(asg, {"A": 5, "B": 32, "C": 16, "D": 14, "E": 11, "F": 12, "G": 10, "H": 10})
asg.freeze_panes = "A5"; landscape(asg)

# ---------------- Gradebook ----------------
gb = wb.create_sheet("Gradebook")
title(gb, "Gradebook", "Enter scores. M = missing (counts as 0), EX = excused (ignored), blank = not graded yet.")
for r, lab in ((3, "Category"), (4, "Max points"), (5, "Date")):
    c = gb.cell(r, A0 - 1, lab); c.font = font(bold=True, size=9, color="6B7280"); c.alignment = Alignment(horizontal="right")
heads = ["Student ID", "Student", "Final %", "Grade", "Missing"]
header_row(gb, 6, heads)
gb.cell(5, 5, "Weight →").font = font(bold=True, size=9, color="6B7280")
for j in range(5):
    col = 6 + j
    c = gb.cell(6, col, '=IF(Setup!$A$%d="","",Setup!$A$%d)' % (10 + j, 10 + j))
    c.font = font(bold=True, color=DARK); c.fill = CORN_FILL; c.border = BORDER
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    w = gb.cell(5, col, "=N(Setup!$B$%d)" % (10 + j)); w.number_format = '0%'; w.alignment = Alignment(horizontal="center")
    w.font = font(size=9, color="6B7280")
for i in range(NA):
    col = A0 + i; ar = 5 + i
    gb.cell(3, col, '=IF(Assignments!$B$%d="","",Assignments!$C$%d)' % (ar, ar))
    gb.cell(4, col, '=IF(Assignments!$B$%d="","",Assignments!$E$%d)' % (ar, ar))
    d = gb.cell(5, col, '=IF(OR(Assignments!$B$%d="",Assignments!$D$%d=""),"",Assignments!$D$%d)' % (ar, ar, ar)); d.number_format = 'm/d'
    h = gb.cell(6, col, '=IF(Assignments!$B$%d="","#%d",Assignments!$B$%d)' % (ar, i + 1, ar))
    h.font = font(bold=True, color="FFFFFF", size=9); h.fill = HEAD_FILL; h.border = BORDER
    h.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, text_rotation=0)
    for r in (3, 4, 5):
        gb.cell(r, col).font = font(size=9, color="6B7280"); gb.cell(r, col).alignment = Alignment(horizontal="center")
    gb.column_dimensions[L(col)].width = 11
gb.row_dimensions[6].height = 48
CAT = "$%s$3:$%s$3" % (AC0, ACL); MX = "$%s$4:$%s$4" % (AC0, ACL)
scores = {  # student index -> list of scores for the 8 sample assignments
    0: [10, 19, 18, 23, 92, 47, 10, 18], 1: [9, 17, "M", 20, 84, 44, 9, 16], 2: [8, 20, 20, 24, 95, 50, 10, "EX"],
    3: [7, 14, 15, 17, 71, 40, 8, "M"], 4: [10, 18, 19, 21, 88, 45, 9, 19], 5: [6, "M", 12, 14, 62, 35, 7, 13]}
for i in range(NS):
    r = S0 + i; rr = 5 + i
    gb.cell(r, 1, '=IF(Roster!$B$%d="","",Roster!$B$%d)' % (rr, rr))
    gb.cell(r, 2, '=TRIM(Roster!$C$%d&" "&Roster!$D$%d)' % (rr, rr))
    SC = "$%s%d:$%s%d" % (AC0, r, ACL, r)
    for j in range(5):
        col = 6 + j; cl = L(col)
        poss = "SUMPRODUCT((%s=%s$6)*(ISNUMBER(%s)+(%s=\"M\")),%s)" % (CAT, cl, SC, SC, MX)
        earn = "SUMPRODUCT((%s=%s$6)*ISNUMBER(%s),%s)" % (CAT, cl, SC, SC)
        gb.cell(r, col, '=IF(OR($B%d="",%s$6=""),"",IF(%s=0,"",%s/%s))' % (r, cl, poss, earn, poss)).number_format = PCT
    gb.cell(r, 3, '=IF(OR(B{r}="",SUMPRODUCT($F$5:$J$5,--ISNUMBER(F{r}:J{r}))=0),"",SUMPRODUCT($F$5:$J$5,F{r}:J{r})/SUMPRODUCT($F$5:$J$5,--ISNUMBER(F{r}:J{r})))'.format(r=r)).number_format = PCT
    gb.cell(r, 4, '=IF(C{r}="","",LOOKUP(C{r},Setup!$E$10:$E$14,Setup!$D$10:$D$14))'.format(r=r))
    gb.cell(r, 5, '=IF(B{r}="","",COUNTIF({sc},"M"))'.format(r=r, sc=SC))
    for col in range(1, 11):
        c = gb.cell(r, col); c.border = BORDER
        if col >= 3: c.alignment = Alignment(horizontal="center")
    gb.cell(r, 3).font = font(bold=True); gb.cell(r, 4).font = font(bold=True)
    for k in range(NA):
        c = gb.cell(r, A0 + k); c.fill = INPUT_FILL; c.border = BORDER; c.alignment = Alignment(horizontal="center")
        if i in scores and k < 8:
            c.value = scores[i][k]
lastrow = SL
gb.conditional_formatting.add("C%d:D%d" % (S0, SL), FormulaRule(formula=['AND(ISNUMBER($C%d),$C%d<Setup!$B$7)' % (S0, S0)], fill=RED_FILL))
gb.conditional_formatting.add("E%d:E%d" % (S0, SL), CellIsRule(operator="greaterThan", formula=["0"], fill=AMBER_FILL))
gb.conditional_formatting.add("%s%d:%s%d" % (AC0, S0, ACL, SL), FormulaRule(formula=['UPPER(%s%d)="M"' % (AC0, S0)], fill=RED_FILL))
gb.conditional_formatting.add("%s%d:%s%d" % (AC0, S0, ACL, SL), FormulaRule(formula=['UPPER(%s%d)="EX"' % (AC0, S0)], fill=GREY_FILL))
gb.conditional_formatting.add("%s%d:%s%d" % (AC0, S0, ACL, SL), FormulaRule(
    formula=['AND(ISNUMBER(%s%d),ISNUMBER(%s$4),%s%d>%s$4)' % (AC0, S0, AC0, AC0, S0, AC0)], fill=AMBER_FILL))
widths(gb, {"A": 10, "B": 18, "C": 9, "D": 7, "E": 8, "F": 11, "G": 11, "H": 11, "I": 11, "J": 12})
gb.freeze_panes = "%s%d" % (AC0, S0); landscape(gb)
gb.print_title_cols = "A:E"

# ---------------- Attendance ----------------
at = wb.create_sheet("Attendance")
T0 = 8; TL = T0 + ND - 1; TC0, TCL = L(T0), L(TL)
title(at, "Attendance Register", "Type class dates in the yellow row, then mark P = present, A = absent, T = tardy, E = excused.")
header_row(at, 5, ["Student ID", "Student", "Present", "Absent", "Tardy", "Excused", "Attendance %"])
at.cell(4, T0 - 1, "Day →").font = font(bold=True, size=9, color="6B7280")
days = [D(2027, 1, 5), D(2027, 1, 6), D(2027, 1, 7), D(2027, 1, 8), D(2027, 1, 11), D(2027, 1, 12)]
for k in range(ND):
    col = T0 + k
    c = at.cell(5, col); c.fill = INPUT_FILL; c.border = BORDER; c.number_format = 'm/d'
    c.font = font(bold=True); c.alignment = Alignment(horizontal="center")
    if k < len(days): c.value = days[k]
    w = at.cell(4, col, '=IF(%s5="","",TEXT(%s5,"ddd"))' % (L(col), L(col)))
    w.font = font(size=9, color="6B7280"); w.alignment = Alignment(horizontal="center")
    at.column_dimensions[L(col)].width = 6
marks = {0: "PPPPPP", 1: "PPTPPP", 2: "PPPPPP", 3: "PAPPEP", 4: "PPPPPT", 5: "TPAAPP"}
dv_att = DataValidation(type="list", formula1='"P,A,T,E"', allow_blank=True)
at.add_data_validation(dv_att); dv_att.add("%s6:%s%d" % (TC0, TCL, 5 + NS))
for i in range(NS):
    r = 6 + i; rr = 5 + i
    at.cell(r, 1, '=IF(Roster!$B$%d="","",Roster!$B$%d)' % (rr, rr))
    at.cell(r, 2, '=TRIM(Roster!$C$%d&" "&Roster!$D$%d)' % (rr, rr))
    rng = "%s%d:%s%d" % (TC0, r, TCL, r)
    for j, code in enumerate("PATE"):
        at.cell(r, 3 + j, '=IF($B{r}="","",COUNTIF({g},"{c}"))'.format(r=r, g=rng, c=code))
    at.cell(r, 7, '=IF(OR(B{r}="",SUM(C{r}:F{r})=0),"",(C{r}+E{r})/SUM(C{r}:F{r}))'.format(r=r)).number_format = PCT
    for col in range(1, 8):
        at.cell(r, col).border = BORDER
        if col >= 3: at.cell(r, col).alignment = Alignment(horizontal="center")
    for k in range(ND):
        c = at.cell(r, T0 + k); c.fill = INPUT_FILL; c.border = BORDER; c.alignment = Alignment(horizontal="center")
        if i in marks and k < 6: c.value = marks[i][k]
A_RNG = "%s6:%s%d" % (TC0, TCL, 5 + NS)
at.conditional_formatting.add(A_RNG, FormulaRule(formula=['UPPER(%s6)="A"' % TC0], fill=RED_FILL))
at.conditional_formatting.add(A_RNG, FormulaRule(formula=['UPPER(%s6)="T"' % TC0], fill=AMBER_FILL))
at.conditional_formatting.add(A_RNG, FormulaRule(formula=['UPPER(%s6)="E"' % TC0], fill=BLUE_FILL))
at.conditional_formatting.add("G6:G%d" % (5 + NS), FormulaRule(formula=['AND(ISNUMBER($G6),$G6<0.9)'], fill=RED_FILL))
widths(at, {"A": 10, "B": 18, "C": 8, "D": 8, "E": 8, "F": 8, "G": 12})
at.freeze_panes = "%s6" % TC0; landscape(at)

# ---------------- Student Report ----------------
sr = wb.create_sheet("Student Report")
title(sr, "Student Progress Report")
sr["A3"] = "=Setup!B4&\"  ·  \"&Setup!B5&\"  ·  \"&Setup!B6"; sr["A3"].font = font(size=10, italic=True, color="6B7280")
sr["A5"] = "Select student"; sr["A5"].font = font(bold=True); sr["A5"].fill = GREY_FILL; sr["A5"].border = BORDER
sr["B5"] = "Ava Johnson"; sr["B5"].fill = INPUT_FILL; sr["B5"].border = BORDER; sr["B5"].font = font(size=13, bold=True)
sr.merge_cells("B5:D5")
dv_st = DataValidation(type="list", formula1="=Gradebook!$B$%d:$B$%d" % (S0, SL), allow_blank=True)
sr.add_data_validation(dv_st); dv_st.add("B5")
sr["F5"] = "Row"; sr["G5"] = '=IFERROR(MATCH($B$5,Gradebook!$B$%d:$B$%d,0),"")' % (S0, SL)
sr["F5"].font = font(size=8, color="9CA3AF"); sr["G5"].font = font(size=8, color="9CA3AF")
G = "$G$5"
def gbv(col):
    return 'IF(%s="","",INDEX(Gradebook!$%s$%d:$%s$%d,%s))' % (G, col, S0, col, SL, G)
def atv(col):
    return 'IF(%s="","",INDEX(Attendance!$%s$6:$%s$%d,%s))' % (G, col, col, 5 + NS, G)
kpis = [("Student ID", "=" + gbv("A"), None), ("Final %", "=" + gbv("C"), PCT), ("Letter grade", "=" + gbv("D"), None),
        ("Missing assignments", "=" + gbv("E"), None), ("Absences", "=" + atv("D"), None), ("Tardies", "=" + atv("E"), None),
        ("Attendance rate", "=" + atv("G"), PCT)]
for i, (k, f, nf) in enumerate(kpis):
    r = 7 + i
    a = sr.cell(r, 1, k); a.font = font(bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = sr.cell(r, 2, f); b.border = BORDER; b.font = font(bold=True, size=12); b.alignment = Alignment(horizontal="center")
    if nf: b.number_format = nf
header_row(sr, 6, ["Category", "Weight", "Average"], start_col=4)
for j in range(5):
    r = 7 + j
    sr.cell(r, 4, '=Gradebook!%s6' % L(6 + j)).border = BORDER
    w = sr.cell(r, 5, '=IF(D%d="","",Gradebook!%s5)' % (r, L(6 + j))); w.number_format = '0%'; w.border = BORDER
    v = sr.cell(r, 6, '=IF(D%d="","",%s)' % (r, gbv(L(6 + j)))); v.number_format = PCT; v.border = BORDER
    for col in (5, 6): sr.cell(r, col).alignment = Alignment(horizontal="center")
sr.conditional_formatting.add("B8", FormulaRule(formula=['AND(ISNUMBER($B$8),$B$8<Setup!$B$7)'], fill=RED_FILL))
header_row(sr, 15, ["#", "Assignment", "Category", "Date", "Score", "Max", "%"])
for i in range(NA):
    r = 16 + i; ar = 5 + i
    sr.cell(r, 1, '=IF(Assignments!$B$%d="","",%d)' % (ar, i + 1))
    sr.cell(r, 2, '=IF(Assignments!$B$%d="","",Assignments!$B$%d)' % (ar, ar))
    sr.cell(r, 3, '=IF(Assignments!$B$%d="","",Assignments!$C$%d)' % (ar, ar))
    sr.cell(r, 4, '=IF(OR(Assignments!$B$%d="",Assignments!$D$%d=""),"",Assignments!$D$%d)' % (ar, ar, ar)).number_format = 'mmm d'
    sr.cell(r, 5, '=IF(OR(B{r}="",{g}=""),"",IF(INDEX({gb},{g},{k})="","–",INDEX({gb},{g},{k})))'.format(r=r, g=G, gb=GB, k=i + 1))
    sr.cell(r, 6, '=IF(B%d="","",Assignments!$E$%d)' % (r, ar))
    sr.cell(r, 7, '=IF(OR(B{r}="",NOT(ISNUMBER(E{r})),N(F{r})=0),"",E{r}/F{r})'.format(r=r)).number_format = '0%'
    for col in range(1, 8):
        sr.cell(r, col).border = BORDER
        if col != 2: sr.cell(r, col).alignment = Alignment(horizontal="center")
sr.conditional_formatting.add("A16:G%d" % (15 + NA), FormulaRule(formula=['UPPER($E16)="M"'], fill=RED_FILL))
sr["I6"] = "Teacher comments"; sr["I6"].font = font(bold=True)
sr.merge_cells("I7:L13"); sr["I7"].fill = INPUT_FILL; sr["I7"].alignment = Alignment(wrap_text=True, vertical="top")
sr["I7"] = "Ava is consistently prepared and her lab work is excellent. Keep it up!"
widths(sr, {"A": 22, "B": 30, "C": 14, "D": 14, "E": 10, "F": 10, "G": 8, "H": 3, "I": 14, "J": 14, "K": 14, "L": 14})
sr.page_setup.orientation = "portrait"; sr.page_setup.fitToWidth = 1; sr.page_setup.fitToHeight = 0
sr.sheet_properties.pageSetUpPr.fitToPage = True

# ---------------- Dashboard ----------------
db = wb.create_sheet("Dashboard", 1)
title(db, "Class Dashboard")
db["A2"] = "=Setup!B4&\"  ·  \"&Setup!B6"; db["A2"].font = font(size=10, italic=True, color="6B7280")
FIN = "Gradebook!$C$%d:$C$%d" % (S0, SL)
k = [("Students", '=COUNTIF(Gradebook!$B$%d:$B$%d,"?*")' % (S0, SL), "0"),
     ("Class average", '=IFERROR(AVERAGE(%s),"")' % FIN, PCT),
     ("Highest grade", '=IF(COUNT(%s)=0,"",MAX(%s))' % (FIN, FIN), PCT),
     ("Lowest grade", '=IF(COUNT(%s)=0,"",MIN(%s))' % (FIN, FIN), PCT),
     ("Below threshold", '=COUNTIF(%s,"<"&Setup!$B$7)' % FIN, "0"),
     ("Assignments entered", '=COUNTA(Assignments!$B$5:$B$%d)' % (4 + NA), "0"),
     ("Total missing", '=SUM(Gradebook!$E$%d:$E$%d)' % (S0, SL), "0"),
     ("Avg attendance", '=IFERROR(AVERAGE(Attendance!$G$6:$G$%d),"")' % (5 + NS), PCT)]
for i, (lab, f, nf) in enumerate(k):
    col = 1 + (i % 4) * 2; r = 4 + (i // 4) * 3
    a = db.cell(r, col, lab); a.font = font(size=10, bold=True, color="FFFFFF"); a.fill = HEAD_FILL
    a.alignment = Alignment(horizontal="center"); db.merge_cells(start_row=r, start_column=col, end_row=r, end_column=col + 1)
    b = db.cell(r + 1, col, f); b.font = font(size=20, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center"); b.number_format = nf
    db.merge_cells(start_row=r + 1, start_column=col, end_row=r + 1, end_column=col + 1)
    db.row_dimensions[r + 1].height = 38
header_row(db, 11, ["Grade", "Students", "Share"])
for i in range(5):
    r = 12 + i; sl = 14 - i
    db.cell(r, 1, "=Setup!$D$%d" % sl).alignment = Alignment(horizontal="center")
    db.cell(r, 2, '=COUNTIF(Gradebook!$D$%d:$D$%d,A%d)' % (S0, SL, r)).alignment = Alignment(horizontal="center")
    s = db.cell(r, 3, '=IF(SUM($B$12:$B$16)=0,"",B%d/SUM($B$12:$B$16))' % r); s.number_format = '0%'; s.alignment = Alignment(horizontal="center")
    for col in (1, 2, 3): db.cell(r, col).border = BORDER
header_row(db, 11, ["Category", "Class avg"], start_col=5)
for j in range(5):
    r = 12 + j; cl = L(6 + j)
    db.cell(r, 5, "=Gradebook!%s6" % cl).border = BORDER
    v = db.cell(r, 6, '=IF(OR(E{r}="",COUNT(Gradebook!${c}${a}:${c}${b})=0),"",AVERAGE(Gradebook!${c}${a}:${c}${b}))'.format(r=r, c=cl, a=S0, b=SL))
    v.number_format = PCT; v.border = BORDER; v.alignment = Alignment(horizontal="center")
ch = BarChart(); ch.type = "col"; ch.title = "Grade distribution"; ch.legend = None
ch.add_data(Reference(db, min_col=2, min_row=11, max_row=16), titles_from_data=True)
ch.set_categories(Reference(db, min_col=1, min_row=12, max_row=16))
ch.height = 7; ch.width = 13; ch.y_axis.title = "Students"; ch.y_axis.majorGridlines = None
db.add_chart(ch, "A18")
widths(db, {c: 13 for c in "ABCDEFGH"})
landscape(db)

wb.active = 1
wb.save(OUT); print("saved", OUT)
