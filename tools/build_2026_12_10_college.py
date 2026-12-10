"""College Application Tracker Excel template (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.styles import Alignment, PatternFill
from common import *

OUT = sys.argv[1]
D = dt.date
N = 40
MONEY = '#,##0'


def grid(ws, r1, r2, c1, c2, input_cols=(), fmt=None):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDER; cell.font = font(size=10)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if c in input_cols:
                cell.fill = INPUT_FILL
            if fmt and c in fmt:
                cell.number_format = fmt[c]


def dv_list(ws, formula, rng):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True)
    ws.add_data_validation(dv); dv.add(rng)


def kpi(ws, r, c, label, formula, fmtc="0"):
    a = ws.cell(row=r, column=c, value=label)
    a.font = font(size=10, bold=True, color="FFFFFF"); a.fill = HEAD_FILL
    a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    b = ws.cell(row=r + 1, column=c, value=formula)
    b.font = font(size=18, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center"); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 32; ws.row_dimensions[r + 1].height = 38


wb = Workbook()
hw = wb.active; hw.title = "How to Use"
db = wb.create_sheet("Dashboard"); co = wb.create_sheet("College List"); es = wb.create_sheet("Essays")
rc = wb.create_sheet("Recommendations"); sc = wb.create_sheet("Scholarships"); fa = wb.create_sheet("Aid Comparison")

howto(hw, "College Application Tracker – How to Use", [
    "## What's inside (7 sheets)",
    "How to Use – this page.",
    "Dashboard – number of colleges, applications submitted, applications still to submit, next deadline and days left, total application fees, essays done, recommendation letters received, decision counts (accepted / waitlisted / denied / deferred) and the 8 closest upcoming deadlines.",
    "College List – one row per college (40 rows): application plan (ED, ED II, EA, REA, RD, Rolling), deadline with automatic days-left countdown, application fee and fee waiver, essays / transcript / test scores / recommendation checkboxes, a % complete bar, financial aid deadline, decision and whether you'll enroll.",
    "Essays – every essay and short-answer prompt: college, prompt, word limit, your current word count (shows how many words over or under), target draft date and status.",
    "Recommendations – who you asked, when, which colleges, due date, submitted yes/no and thank-you note sent.",
    "Scholarships – name, amount, deadline with days left, requirements, status and amount awarded, with totals.",
    "Aid Comparison – once offers arrive, compare up to 8 colleges side by side: cost of attendance minus grants & scholarships = net price, then loans and work-study, and your out-of-pocket gap. The lowest net price is highlighted.",
    "## Quick start",
    "1. Delete the example rows (select the yellow cells → Delete). Don't delete whole rows or columns – the formulas live there.",
    "2. On College List, add each college and pick the application plan. Type the deadline exactly as the college lists it on its own admissions website – deadlines differ by college and change every year, so always check the official site.",
    "3. As you finish pieces, set the Essays / Transcript / Test scores / Recs columns to Done (or N/A if the college doesn't require it). The % complete bar fills automatically.",
    "4. When you submit, set Status to Submitted and type the date. When decisions arrive, pick the Decision from the list.",
    "5. Fill in Essays and Recommendations as you go – the Dashboard counts them for you.",
    "6. When financial aid offers arrive, copy the numbers from each offer letter into Aid Comparison.",
    "## Colors",
    "Red row = deadline within 7 days and not submitted yet. Amber = within 21 days. Green = submitted. Grey = deadline passed and not submitted.",
    "## Notes",
    "Days left are counted from today's date on your computer. Money amounts have no currency symbol, so the template works anywhere.",
    "This is an organizer only – it does not give admissions or financial advice. Always confirm deadlines and requirements with each college.",
    "## Works with",
    "Microsoft Excel 2010 or later (Windows/Mac), Excel on the web, Google Sheets (File → Import) and LibreOffice Calc. No macros.",
    "Made by Corn_Can. For personal use; please don't resell the file.",
])

# ---------------- College List
title(co, "College List", "One row per college. Yellow = input, white = calculated.")
hdr = ["College", "City / State", "Plan", "Deadline", "Days left", "Platform", "App fee", "Fee waiver?",
       "Essays", "Transcript", "Test scores", "Recs", "% complete", "Status", "Submitted on",
       "Aid deadline", "Decision", "Enroll?", "Notes"]
header_row(co, 4, hdr)
ex = [
    ("Lakeside State University", "Columbus, OH", "EA", D(2026, 12, 15), "Common App", 50, "No", "Done", "Done", "N/A", "Done", "Submitted", D(2026, 11, 1), D(2027, 2, 15), "Accepted", "Maybe", "Honors college interview"),
    ("Westbrook College", "Portland, ME", "RD", D(2027, 1, 5), "Common App", 70, "No", "In progress", "Done", "Done", "Done", "In progress", None, D(2027, 2, 1), "", "", "Supplement: 'Why us' 250 words"),
    ("Pine Valley University", "Boulder, CO", "RD", D(2027, 1, 15), "Coalition", 60, "Yes", "Not started", "Requested", "Done", "Done", "Not started", None, D(2027, 3, 1), "", "", ""),
    ("Harborview Institute", "Seattle, WA", "ED", D(2026, 11, 1), "Common App", 80, "No", "Done", "Done", "Done", "Done", "Submitted", D(2026, 10, 28), D(2026, 11, 15), "Deferred", "", "Send update letter in Jan"),
    ("Redwood Community College", "Sacramento, CA", "Rolling", D(2027, 3, 1), "School site", 0, "N/A", "N/A", "Not started", "N/A", "N/A", "Not started", None, None, "", "", "Backup plan"),
]
for i, e in enumerate(ex):
    r = 5 + i
    for j, col in enumerate([1, 2, 3, 4, 6, 7, 8, 9, 10, 11, 12, 14, 15, 16, 17, 18, 19]):
        co.cell(row=r, column=col, value=e[j])
for r in range(5, 5 + N):
    co.cell(row=r, column=5, value=f'=IF(ISNUMBER(D{r}),D{r}-TODAY(),"")')
    co.cell(row=r, column=13, value=(
        f'=IF(A{r}="","",IFERROR((COUNTIF(I{r}:L{r},"Done")+(N{r}="Submitted"))/(COUNTA(I{r}:L{r})-COUNTIF(I{r}:L{r},"N/A")+1),0))'))
grid(co, 5, 4 + N, 1, 19, input_cols=(1, 2, 3, 4, 6, 7, 8, 9, 10, 11, 12, 14, 15, 16, 17, 18, 19),
     fmt={4: "yyyy-mm-dd", 5: '0;"passed";"today"', 7: MONEY, 13: "0%", 15: "yyyy-mm-dd", 16: "yyyy-mm-dd"})
dv_list(co, '"ED,ED II,EA,REA,SCEA,RD,Rolling,Other"', f"C5:C{4+N}")
dv_list(co, '"Common App,Coalition,UC App,ApplyTexas,School site,Other"', f"F5:F{4+N}")
dv_list(co, '"Yes,No,N/A"', f"H5:H{4+N}")
dv_list(co, '"Not started,In progress,Requested,Done,N/A"', f"I5:L{4+N}")
dv_list(co, '"Not started,In progress,Submitted"', f"N5:N{4+N}")
dv_list(co, '"Pending,Accepted,Waitlisted,Deferred,Denied,Withdrawn"', f"Q5:Q{4+N}")
dv_list(co, '"Yes,No,Maybe"', f"R5:R{4+N}")
rng = f"A5:S{4+N}"
co.conditional_formatting.add(rng, FormulaRule(formula=['$N5="Submitted"'], fill=GREEN_FILL, stopIfTrue=True))
co.conditional_formatting.add(rng, FormulaRule(formula=['AND(ISNUMBER($E5),$E5<0)'], fill=GREY_FILL, stopIfTrue=True))
co.conditional_formatting.add(rng, FormulaRule(formula=['AND(ISNUMBER($E5),$E5<=7)'], fill=RED_FILL, stopIfTrue=True))
co.conditional_formatting.add(rng, FormulaRule(formula=['AND(ISNUMBER($E5),$E5<=21)'], fill=AMBER_FILL, stopIfTrue=True))
co.conditional_formatting.add(f"M5:M{4+N}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="F2C14E"))
co.freeze_panes = "B5"; co.auto_filter.ref = f"A4:S{4+N}"
widths(co, {"A": 26, "B": 16, "C": 8, "D": 11, "E": 8, "F": 12, "G": 8, "H": 9, "I": 11, "J": 11, "K": 11,
            "L": 11, "M": 10, "N": 12, "O": 11, "P": 11, "Q": 11, "R": 8, "S": 28})
co["A3"] = "Red = due within 7 days · Amber = within 21 days · Green = submitted · Grey = deadline passed"
co["A3"].font = font(size=9, italic=True, color="6B7280")
landscape(co); co.print_title_rows = "4:4"

# ---------------- Essays
title(es, "Essays & Short Answers", "Track every prompt, word limit and draft.")
header_row(es, 4, ["College", "Prompt / question", "Word limit", "My word count", "Over (+) / under (−)", "Draft due", "Days left", "Status", "Notes"])
ex = [("Common App (all)", "Personal essay – prompt 2: a challenge or setback", 650, 612, D(2026, 12, 18), "Final", "Shared with counselor"),
      ("Westbrook College", "Why Westbrook?", 250, 281, D(2026, 12, 20), "Revising", "Cut 31+ words"),
      ("Pine Valley University", "Describe a community you belong to", 300, 0, D(2027, 1, 5), "Not started", ""),
      ("Pine Valley University", "Short answer: favorite book", 50, 44, D(2027, 1, 5), "Drafting", "")]
for i, e in enumerate(ex):
    for j, col in enumerate([1, 2, 3, 4, 6, 8, 9]):
        es.cell(row=5 + i, column=col, value=e[j])
for r in range(5, 5 + 60):
    es.cell(row=r, column=5, value=f'=IF(AND(ISNUMBER(C{r}),ISNUMBER(D{r})),D{r}-C{r},"")')
    es.cell(row=r, column=7, value=f'=IF(AND(ISNUMBER(F{r}),H{r}<>"Final",H{r}<>"Submitted"),F{r}-TODAY(),"")')
grid(es, 5, 64, 1, 9, input_cols=(1, 2, 3, 4, 6, 8, 9), fmt={5: '+0;-0;0', 6: "yyyy-mm-dd", 7: '0;"late";"today"'})
dv_list(es, '"Not started,Brainstorming,Drafting,Revising,Final,Submitted"', "H5:H64")
es.conditional_formatting.add("E5:E64", FormulaRule(formula=['AND(ISNUMBER($E5),$E5>0)'], fill=RED_FILL))
es.conditional_formatting.add("A5:I64", FormulaRule(formula=['OR($H5="Final",$H5="Submitted")'], fill=GREEN_FILL))
widths(es, {"A": 24, "B": 44, "C": 10, "D": 12, "E": 12, "F": 11, "G": 9, "H": 13, "I": 26})
es.freeze_panes = "A5"; landscape(es); es.print_title_rows = "4:4"

# ---------------- Recommendations
title(rc, "Recommendation Letters", "Ask early, give recommenders a deadline, and say thank you.")
header_row(rc, 4, ["Recommender", "Role / subject", "Email", "Asked on", "For which colleges", "Due date", "Days left", "Submitted?", "Thank-you sent?", "Notes"])
ex = [("Ms. Rivera", "AP English teacher", "rivera@school.example", D(2026, 9, 20), "All Common App colleges", D(2026, 10, 25), "Yes", "Yes", "Sent brag sheet"),
      ("Mr. Chen", "Physics teacher", "chen@school.example", D(2026, 9, 22), "All Common App colleges", D(2026, 10, 25), "Yes", "No", ""),
      ("Coach Davis", "Soccer coach", "davis@club.example", D(2026, 11, 30), "Pine Valley (optional letter)", D(2027, 1, 10), "No", "No", "Follow up mid-Dec")]
for i, e in enumerate(ex):
    for j, col in enumerate([1, 2, 3, 4, 5, 6, 8, 9, 10]):
        rc.cell(row=5 + i, column=col, value=e[j])
for r in range(5, 25):
    rc.cell(row=r, column=7, value=f'=IF(AND(ISNUMBER(F{r}),H{r}<>"Yes"),F{r}-TODAY(),"")')
grid(rc, 5, 24, 1, 10, input_cols=(1, 2, 3, 4, 5, 6, 8, 9, 10), fmt={4: "yyyy-mm-dd", 6: "yyyy-mm-dd", 7: '0;"late";"today"'})
dv_list(rc, '"Yes,No"', "H5:I24")
rc.conditional_formatting.add("A5:J24", FormulaRule(formula=['$H5="Yes"'], fill=GREEN_FILL, stopIfTrue=True))
rc.conditional_formatting.add("A5:J24", FormulaRule(formula=['AND(ISNUMBER($G5),$G5<=14)'], fill=AMBER_FILL))
widths(rc, {"A": 18, "B": 20, "C": 24, "D": 11, "E": 28, "F": 11, "G": 9, "H": 11, "I": 12, "J": 24})
landscape(rc); rc.print_title_rows = "4:4"

# ---------------- Scholarships
title(sc, "Scholarships", "Every scholarship you find, apply to and win.")
header_row(sc, 4, ["Scholarship", "Provider", "Amount", "Renewable?", "Deadline", "Days left", "Requirements", "Status", "Amount awarded", "Link / notes"])
ex = [("Community Leaders Award", "Local Rotary club", 2000, "No", D(2027, 2, 1), "Essay + 1 letter", "In progress", None, ""),
      ("STEM Futures Scholarship", "Regional foundation", 5000, "Yes", D(2027, 3, 15), "GPA 3.5+, project summary", "Not started", None, ""),
      ("Lakeside Merit Scholarship", "Lakeside State University", 8000, "Yes", None, "Automatic with admission", "Awarded", 8000, "Per year, 4 years")]
for i, e in enumerate(ex):
    for j, col in enumerate([1, 2, 3, 4, 5, 7, 8, 9, 10]):
        sc.cell(row=5 + i, column=col, value=e[j])
for r in range(5, 35):
    sc.cell(row=r, column=6, value=f'=IF(AND(ISNUMBER(E{r}),OR(H{r}="Not started",H{r}="In progress")),E{r}-TODAY(),"")')
grid(sc, 5, 34, 1, 10, input_cols=(1, 2, 3, 4, 5, 7, 8, 9, 10), fmt={3: MONEY, 5: "yyyy-mm-dd", 6: '0;"passed";"today"', 9: MONEY})
dv_list(sc, '"Yes,No"', "D5:D34")
dv_list(sc, '"Not started,In progress,Submitted,Awarded,Not awarded"', "H5:H34")
sc.conditional_formatting.add("A5:J34", FormulaRule(formula=['$H5="Awarded"'], fill=GREEN_FILL, stopIfTrue=True))
sc.conditional_formatting.add("A5:J34", FormulaRule(formula=['AND(ISNUMBER($F5),$F5<=14)'], fill=AMBER_FILL))
r = 36
for lab, f, fm in [("Total applied for (submitted + awarded + not awarded)", '=SUMPRODUCT((H5:H34="Submitted")+(H5:H34="Awarded")+(H5:H34="Not awarded"),C5:C34)', MONEY),
                   ("Total awarded", "=SUM(I5:I34)", MONEY),
                   ("Applications submitted", '=COUNTIF(H5:H34,"Submitted")+COUNTIF(H5:H34,"Awarded")+COUNTIF(H5:H34,"Not awarded")', "0")]:
    a = sc.cell(row=r, column=7, value=lab); a.font = font(bold=True); a.alignment = Alignment(horizontal="right")
    b = sc.cell(row=r, column=9, value=f); b.font = font(bold=True); b.number_format = fm; b.border = BORDER; b.fill = PatternFill("solid", fgColor=LIGHT)
    r += 1
widths(sc, {"A": 26, "B": 22, "C": 10, "D": 10, "E": 11, "F": 9, "G": 28, "H": 13, "I": 13, "J": 24})
landscape(sc); sc.print_title_rows = "4:4"

# ---------------- Aid Comparison
title(fa, "Financial Aid Comparison", "Copy the yearly numbers from each aid offer. Compare net price, not sticker price.")
rows = [("College", None), ("Tuition & fees", "in"), ("Housing & food", "in"), ("Books, travel & personal", "in"),
        ("Total cost of attendance", "sum1"), ("Grants (federal / state / college)", "in"), ("Scholarships", "in"),
        ("Total gift aid (free money)", "sum2"), ("NET PRICE per year", "net"), ("Federal student loans", "in"),
        ("Other loans offered", "in"), ("Work-study", "in"), ("Family contribution / savings", "in"),
        ("Gap still to cover", "gap"), ("Net price × 4 years", "x4"), ("Notes", "in")]
fa.cell(row=4, column=1, value="Item").font = font(bold=True, color="FFFFFF")
header_row(fa, 4, ["Item"] + [f"Option {i}" for i in range(1, 9)])
ex = [("Lakeside State University", 12000, 13500, 2500, 3000, 8000, 5500, 0, 2500, 4000, "In-state, honors"),
      ("Westbrook College", 58000, 15000, 2000, 32000, 5000, 5500, 0, 0, 6000, ""),
      ("Pine Valley University", 30000, 14000, 2200, 6000, 2000, 5500, 4000, 2000, 5000, "Out-of-state")]
for k in range(8):
    col = 2 + k
    for i, (lab, kind) in enumerate(rows):
        r = 5 + i
        L = fa.cell(row=r, column=1, value=lab); L.font = font(bold=kind in ("sum1", "sum2", "net", "gap", "x4")); L.border = BORDER
        c = fa.cell(row=r, column=col); c.border = BORDER; c.number_format = MONEY; c.font = font(size=10)
        cl = c.column_letter
        if kind in (None, "in"):
            c.fill = INPUT_FILL
        if kind == "sum1": c.value = f'=IF({cl}5="","",SUM({cl}6:{cl}8))'
        if kind == "sum2": c.value = f'=IF({cl}5="","",SUM({cl}10:{cl}11))'
        if kind == "net": c.value = f'=IF({cl}5="","",{cl}9-{cl}12)'; c.font = font(size=11, bold=True)
        if kind == "gap": c.value = f'=IF({cl}5="","",MAX(0,{cl}13-SUM({cl}14:{cl}17)))'; c.font = font(size=10, bold=True)
        if kind == "x4": c.value = f'=IF({cl}5="","",{cl}13*4)'
        if kind is None: c.font = font(size=10, bold=True); c.alignment = Alignment(wrap_text=True, horizontal="center")
    if k < len(ex):
        e = ex[k]
        vals = {5: e[0], 6: e[1], 7: e[2], 8: e[3], 10: e[4], 11: e[5], 14: e[6], 15: e[7], 16: e[8], 17: e[9], 20: e[10]}
        for r, v in vals.items():
            fa.cell(row=r, column=col, value=v)
for r in (13,):
    for c in range(1, 10):
        fa.cell(row=r, column=c).fill = PatternFill("solid", fgColor=LIGHT)
fa.conditional_formatting.add("B13:I13", FormulaRule(formula=['AND(ISNUMBER(B13),B13=MIN($B$13:$I$13))'], fill=GREEN_FILL))
fa.row_dimensions[5].height = 32
fa["A22"] = "Green = lowest net price. Loans must be repaid, so they are NOT subtracted from net price. Check each offer letter carefully – terms differ."
fa["A22"].font = font(size=9, italic=True, color="6B7280")
widths(fa, {"A": 34, **{chr(66 + i): 16 for i in range(8)}})
fa.freeze_panes = "B5"; landscape(fa)

# ---------------- Dashboard
title(db, "College Application Dashboard", "Everything updates from the other sheets.")
CL = f"'College List'!"
kpi(db, 4, 1, "Colleges on list", f'=COUNTA({CL}A5:A{4+N})')
kpi(db, 4, 2, "Submitted", f'=COUNTIF({CL}N5:N{4+N},"Submitted")')
kpi(db, 4, 3, "Still to submit", f'=COUNTA({CL}A5:A{4+N})-COUNTIF({CL}N5:N{4+N},"Submitted")')
kpi(db, 4, 4, "Next deadline (not submitted)", '=IF(ISNUMBER(D13),D13,"—")', "yyyy-mm-dd")
kpi(db, 4, 5, "Days to next deadline", '=IF(ISNUMBER(D5),D5-TODAY(),"—")')
kpi(db, 4, 6, "Application fees (total)", f'=SUMPRODUCT(({CL}H5:H{4+N}<>"Yes")*N(+{CL}G5:G{4+N}))', MONEY)
kpi(db, 7, 1, "Essays final / total", '=COUNTIF(Essays!H5:H64,"Final")+COUNTIF(Essays!H5:H64,"Submitted")&" / "&COUNTA(Essays!B5:B64)', "@")
kpi(db, 7, 2, "Rec letters in / asked", '=COUNTIF(Recommendations!H5:H24,"Yes")&" / "&COUNTA(Recommendations!A5:A24)', "@")
kpi(db, 7, 3, "Accepted", f'=COUNTIF({CL}Q5:Q{4+N},"Accepted")')
kpi(db, 7, 4, "Waitlisted / deferred", f'=COUNTIF({CL}Q5:Q{4+N},"Waitlisted")+COUNTIF({CL}Q5:Q{4+N},"Deferred")')
kpi(db, 7, 5, "Denied", f'=COUNTIF({CL}Q5:Q{4+N},"Denied")')
kpi(db, 7, 6, "Scholarships awarded", "=Scholarships!I37", MONEY)

db["A11"] = "Upcoming deadlines (not yet submitted)"; db["A11"].font = font(size=13, bold=True, color=DARK)
header_row(db, 12, ["#", "College", "Plan", "Deadline", "Days left", "% complete"])
# helper key on College List col T: deadline + row/10000 for unique ranking, only open & future
for r in range(5, 5 + N):
    c = co.cell(row=r, column=20, value=f'=IF(AND(A{r}<>"",N{r}<>"Submitted",ISNUMBER(E{r})),IF(E{r}>=0,D{r}+ROW()/10000,""),"")')
    c.font = font(size=8, color="FFFFFF")
co.column_dimensions["T"].hidden = True
for i in range(8):
    r = 13 + i
    db.cell(row=r, column=1, value=i + 1)
    key = f'SMALL({CL}$T$5:$T${4+N},{i+1})'
    m = f'MATCH({key},{CL}$T$5:$T${4+N},0)'
    db.cell(row=r, column=2, value=f'=IFERROR(INDEX({CL}$A$5:$A${4+N},{m}),"")')
    db.cell(row=r, column=3, value=f'=IFERROR(INDEX({CL}$C$5:$C${4+N},{m}),"")')
    db.cell(row=r, column=4, value=f'=IFERROR(INDEX({CL}$D$5:$D${4+N},{m}),"")')
    db.cell(row=r, column=5, value=f'=IFERROR(INDEX({CL}$E$5:$E${4+N},{m}),"")')
    db.cell(row=r, column=6, value=f'=IFERROR(INDEX({CL}$M$5:$M${4+N},{m}),"")')
grid(db, 13, 20, 1, 6, fmt={4: "yyyy-mm-dd", 5: '0;"passed";"today"', 6: "0%"})
db.conditional_formatting.add("A13:F20", FormulaRule(formula=['AND(ISNUMBER($E13),$E13<=7)'], fill=RED_FILL, stopIfTrue=True))
db.conditional_formatting.add("A13:F20", FormulaRule(formula=['AND(ISNUMBER($E13),$E13<=21)'], fill=AMBER_FILL))
db.conditional_formatting.add("F13:F20", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="F2C14E"))
widths(db, {"A": 20, "B": 30, "C": 18, "D": 20, "E": 18, "F": 20})
landscape(db)
wb.save(OUT)
print("saved", OUT)
