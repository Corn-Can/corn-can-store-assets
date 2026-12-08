"""Tax Prep Organizer Excel template (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment
from common import *

OUT = sys.argv[1]
D = dt.date
USD = '"$"#,##0.00'
N = 150  # log rows

wb = Workbook()
hw = wb.active; hw.title = "How to Use"
howto(hw, "Tax Prep Organizer – How to Use", [
    "## What this workbook does",
    "Gather everything you need for tax season in one place: a document checklist that shows what is still missing, an income log by form type, a log of potentially deductible expenses with receipt tracking, an estimated tax payment log, and a summary dashboard you can hand to your tax preparer or use with tax software.",
    "Light-yellow cells are inputs. White cells contain formulas – please don't type over them.",
    "## 1. Setup",
    "Enter the tax year, your name(s), filing notes and your tax preparer's contact details. The tax year appears on the Summary sheet.",
    "## 2. Document Checklist",
    "40 common tax documents are pre-listed (W-2, 1099s, 1098s, 1095-A, receipts and records). Set each one to Needed, Received or N/A with the drop-down. Add the issuer, expected and received dates, and where you saved it. Rows still marked Needed are highlighted, and the progress bar at the top shows how many of the documents that apply to you are in hand. Rename or add rows in the blank lines at the bottom.",
    "## 3. Income Log",
    "Record each income item: source/payer, form type (drop-down), gross amount and federal / state tax withheld. Totals by form type appear on the Summary sheet. 150 rows.",
    "## 4. Expense & Receipt Log",
    "Log expenses that may be deductible or creditable for you – donations, medical, childcare, education, business costs and so on. Pick a category, enter the amount, and mark whether you have the receipt. Rows without a receipt are highlighted so you can chase them before you file. Whether an expense is actually deductible depends on your situation and current rules – ask your tax professional or check the official tax authority website.",
    "## 5. Estimated Payments",
    "If you make estimated or quarterly tax payments, enter each due date (from the official tax authority for your tax year), the planned amount, the amount paid, the date paid and the confirmation number. Overdue unpaid rows turn red and the sheet totals what you have paid.",
    "## 6. Summary",
    "Everything rolls up automatically: income by form type, total withholding, expenses by category, missing receipts, estimated payments made, and document checklist progress, with a chart of expenses by category.",
    "## Tips",
    "The example rows are only there to show how it works – select the yellow cells and press Delete to clear them. Don't delete whole rows or columns, or formulas may break.",
    "This is an organizing tool only. It does not calculate tax owed and is not tax, legal or financial advice. Form names follow common U.S. usage; adapt the lists for your country if needed.",
    "Works in Microsoft Excel 2010+ (Windows/Mac), Excel for the web, Google Sheets and LibreOffice Calc.",
    "Made by Corn_Can. For personal use – please don't resell or share the file.",
])

# ---------- Setup ----------
st = wb.create_sheet("Setup")
title(st, "Setup", "Fill in once. Light-yellow cells are inputs.")
rows = [("Tax year", 2026), ("Taxpayer name(s)", "Alex & Sam Rivera"), ("Filing notes", "Married filing jointly (example)"),
        ("State / region", "Example State"), ("Tax preparer / software", "Example CPA"), ("Preparer phone / email", ""),
        ("Target date to finish gathering", D(2027, 2, 28)), ("Appointment / filing date", D(2027, 3, 15))]
for i, (k, v) in enumerate(rows):
    r = 4 + i
    a = st.cell(r, 1, k); a.font = font(bold=True); a.fill = GREY_FILL; a.border = BORDER
    c = st.cell(r, 2, v); c.fill = INPUT_FILL; c.border = BORDER; c.font = font()
    if isinstance(v, D): c.number_format = "mmm d, yyyy"
st.cell(13, 1, "Days until target date").font = font(bold=True)
st["B13"] = '=IF(B10="","",B10-TODAY())'; st["B13"].number_format = '0;"overdue by "0;"today"'
widths(st, {"A": 34, "B": 40})

# ---------- Checklist ----------
DOCS = [
    ("Income", "W-2 (wages)"), ("Income", "W-2 (spouse / second job)"), ("Income", "1099-NEC (freelance / contract)"),
    ("Income", "1099-K (payment apps / platforms)"), ("Income", "1099-MISC (other income)"), ("Income", "1099-INT (interest)"),
    ("Income", "1099-DIV (dividends)"), ("Income", "1099-B (brokerage sales)"), ("Income", "1099-R (retirement distributions)"),
    ("Income", "SSA-1099 (Social Security)"), ("Income", "1099-G (unemployment / state refund)"), ("Income", "K-1 (partnership / S corp / trust)"),
    ("Income", "Rental income & expense records"), ("Income", "Business income & expense records"),
    ("Deductions & credits", "1098 (mortgage interest)"), ("Deductions & credits", "Property tax statements"),
    ("Deductions & credits", "1098-T (tuition)"), ("Deductions & credits", "1098-E (student loan interest)"),
    ("Deductions & credits", "Charitable donation receipts"), ("Deductions & credits", "Medical & dental expense records"),
    ("Deductions & credits", "Childcare provider name, ID & amounts"), ("Deductions & credits", "HSA forms (5498-SA / 1099-SA)"),
    ("Deductions & credits", "IRA / retirement contribution records (5498)"), ("Deductions & credits", "Energy-efficient home improvement receipts"),
    ("Deductions & credits", "Home office records"), ("Deductions & credits", "Vehicle mileage log"),
    ("Health coverage", "1095-A (Marketplace)"), ("Health coverage", "1095-B / 1095-C"),
    ("Payments", "Estimated tax payment confirmations"), ("Payments", "Last year's refund applied to this year"),
    ("Personal", "Last year's tax return (federal & state)"), ("Personal", "Photo ID(s)"),
    ("Personal", "Social Security numbers / ITINs for everyone on the return"), ("Personal", "Dependents' birth dates"),
    ("Personal", "Bank routing & account number (direct deposit)"), ("Personal", "Identity Protection PIN (if issued)"),
    ("Personal", "Notices / letters from tax authorities"), ("Personal", "Divorce / alimony documents"),
    ("Personal", "Records of home purchase or sale"), ("Personal", "Other:"),
]
ck = wb.create_sheet("Checklist")
title(ck, "Tax Document Checklist", "Set each document to Needed / Received / N/A. Rows still Needed are highlighted.")
ck["B3"] = '="Received: "&COUNTIF(D6:D55,"Received")&" of "&(COUNTIF(D6:D55,"Received")+COUNTIF(D6:D55,"Needed"))'
ck["C3"] = '=IFERROR(COUNTIF(D6:D55,"Received")/(COUNTIF(D6:D55,"Received")+COUNTIF(D6:D55,"Needed")),0)'
ck["C3"].number_format = "0%"; ck["C3"].font = font(bold=True, size=14, color=DARK)
ck["D3"] = '=REPT("█",ROUND(C3*20,0))&REPT("░",20-ROUND(C3*20,0))'; ck["D3"].font = font(color="52796F")
header_row(ck, 5, ["#", "Group", "Document", "Status", "Issuer / from", "Expected by", "Received on", "Saved where / notes"])
status_demo = {0: ("Received", "Acme Corp", D(2027, 1, 31), D(2027, 1, 24), "Tax folder / Drive"),
               2: ("Needed", "Client: Studio B", D(2027, 1, 31), None, ""),
               5: ("Received", "Example Bank", D(2027, 1, 31), D(2027, 1, 29), "Downloaded PDF"),
               14: ("Needed", "Example Mortgage Co.", D(2027, 1, 31), None, ""),
               18: ("Received", "Local food bank", None, D(2026, 12, 20), "Email receipts"),
               26: ("N/A", "", None, None, "Employer coverage")}
for i in range(50):
    r = 6 + i
    ck.cell(r, 1, i + 1)
    if i < len(DOCS):
        ck.cell(r, 2, DOCS[i][0]); ck.cell(r, 3, DOCS[i][1])
    if i in status_demo:
        s, iss, exp, rec, note = status_demo[i]
        ck.cell(r, 4, s); ck.cell(r, 5, iss); ck.cell(r, 6, exp); ck.cell(r, 7, rec); ck.cell(r, 8, note)
    elif i < len(DOCS):
        ck.cell(r, 4, "Needed" if i in (1, 15, 20, 30, 31, 32, 34) else None)
    for col in range(1, 9):
        c = ck.cell(r, col); c.border = BORDER; c.font = font()
        if col >= 2: c.fill = INPUT_FILL
        if col in (6, 7): c.number_format = "mmm d, yyyy"
dv = DataValidation(type="list", formula1='"Needed,Received,N/A"', allow_blank=True); ck.add_data_validation(dv); dv.add("D6:D55")
ck.conditional_formatting.add("A6:H55", FormulaRule(formula=['$D6="Needed"'], fill=AMBER_FILL))
ck.conditional_formatting.add("A6:H55", FormulaRule(formula=['$D6="Received"'], fill=GREEN_FILL))
ck.conditional_formatting.add("A6:H55", FormulaRule(formula=['$D6="N/A"'], fill=GREY_FILL))
widths(ck, {"A": 5, "B": 20, "C": 46, "D": 12, "E": 22, "F": 14, "G": 14, "H": 28})
ck.freeze_panes = "A6"; landscape(ck)

# ---------- Income ----------
FORMS = ["W-2", "1099-NEC", "1099-K", "1099-MISC", "1099-INT", "1099-DIV", "1099-B", "1099-R", "SSA-1099", "1099-G", "K-1", "Rental", "Self-employment (no form)", "Other"]
lists = wb.create_sheet("Lists")
lists["A1"] = "Income form types"; lists["B1"] = "Expense categories"
CATS = ["Charitable donations", "Medical & dental", "Childcare", "Education / tuition", "Student loan interest",
        "Mortgage interest", "Property tax", "State & local tax", "Business expenses", "Home office",
        "Vehicle / mileage", "Retirement contributions", "HSA contributions", "Energy improvements", "Other"]
for i, f in enumerate(FORMS): lists.cell(2 + i, 1, f)
for i, f in enumerate(CATS): lists.cell(2 + i, 2, f)
lists.sheet_state = "hidden"

inc = wb.create_sheet("Income")
title(inc, "Income Log", "One row per income document or source. Totals feed the Summary sheet.")
inc["A3"] = "Total gross"; inc["B3"] = "=SUM(E6:E%d)" % (5 + N)
inc["C3"] = "Fed. withheld"; inc["D3"] = "=SUM(F6:F%d)" % (5 + N)
inc["E3"] = "State withheld"; inc["F3"] = "=SUM(G6:G%d)" % (5 + N)
for c in ("A3", "C3", "E3"): inc[c].font = font(bold=True)
for c in ("B3", "D3", "F3"): inc[c].number_format = USD; inc[c].font = font(bold=True, color=DARK)
header_row(inc, 5, ["Date received", "Payer / source", "Form type", "Who", "Gross amount", "Federal tax withheld", "State tax withheld", "Notes"])
demo = [(D(2027, 1, 24), "Acme Corp", "W-2", "Alex", 62000, 6100, 2300, ""),
        (D(2027, 1, 28), "Studio B", "1099-NEC", "Sam", 8400, 0, 0, "Freelance design"),
        (D(2027, 1, 29), "Example Bank", "1099-INT", "Joint", 312.45, 0, 0, "Savings interest"),
        (D(2027, 2, 2), "Example Brokerage", "1099-DIV", "Joint", 540.10, 0, 0, ""),
        (D(2027, 2, 5), "Etsy shop", "1099-K", "Sam", 2150, 0, 0, "Check fees in records")]
for i in range(N):
    r = 6 + i
    for col in range(1, 9):
        c = inc.cell(r, col); c.border = BORDER; c.fill = INPUT_FILL; c.font = font()
        if col == 1: c.number_format = "mmm d, yyyy"
        if col in (5, 6, 7): c.number_format = USD
    if i < len(demo):
        for col, v in enumerate(demo[i], 1): inc.cell(r, col, v)
dvf = DataValidation(type="list", formula1="=Lists!$A$2:$A$%d" % (1 + len(FORMS)), allow_blank=True); inc.add_data_validation(dvf); dvf.add("C6:C%d" % (5 + N))
widths(inc, {"A": 14, "B": 26, "C": 22, "D": 10, "E": 16, "F": 16, "G": 16, "H": 28})
inc.freeze_panes = "A6"; landscape(inc)

# ---------- Expenses ----------
ex = wb.create_sheet("Expenses")
title(ex, "Expense & Receipt Log", "Possible deductions / credits. Rows with no receipt yet are highlighted.")
ex["A3"] = "Total logged"; ex["B3"] = "=SUM(D6:D%d)" % (5 + N); ex["B3"].number_format = USD
ex["C3"] = "Missing receipts"; ex["D3"] = '=COUNTIFS(D6:D%d,"<>",F6:F%d,"No")' % (5 + N, 5 + N)
for c in ("A3", "C3"): ex[c].font = font(bold=True)
for c in ("B3", "D3"): ex[c].font = font(bold=True, color=DARK)
header_row(ex, 5, ["Date", "Category", "Description / paid to", "Amount", "Paid with", "Receipt?", "Who", "Notes"])
demo = [(D(2026, 3, 12), "Medical & dental", "Dental crown – Dr. Lee", 1150, "Credit card", "Yes", "Alex", ""),
        (D(2026, 5, 2), "Childcare", "Summer day camp", 1800, "Bank transfer", "Yes", "Kids", "Provider ID on invoice"),
        (D(2026, 9, 18), "Education / tuition", "Community college course", 620, "Debit card", "No", "Sam", "Download 1098-T"),
        (D(2026, 11, 3), "Business expenses", "Design software subscription", 239.88, "Credit card", "Yes", "Sam", ""),
        (D(2026, 12, 20), "Charitable donations", "Local food bank", 150, "Credit card", "Yes", "Joint", ""),
        (D(2026, 12, 28), "Charitable donations", "Clothing donation (thrift store)", 80, "Non-cash", "No", "Joint", "Ask for receipt")]
for i in range(N):
    r = 6 + i
    for col in range(1, 9):
        c = ex.cell(r, col); c.border = BORDER; c.fill = INPUT_FILL; c.font = font()
        if col == 1: c.number_format = "mmm d, yyyy"
        if col == 4: c.number_format = USD
    if i < len(demo):
        for col, v in enumerate(demo[i], 1): ex.cell(r, col, v)
dvc = DataValidation(type="list", formula1="=Lists!$B$2:$B$%d" % (1 + len(CATS)), allow_blank=True); ex.add_data_validation(dvc); dvc.add("B6:B%d" % (5 + N))
dvr = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True); ex.add_data_validation(dvr); dvr.add("F6:F%d" % (5 + N))
dvp = DataValidation(type="list", formula1='"Cash,Credit card,Debit card,Bank transfer,Check,Payment app,Non-cash"', allow_blank=True); ex.add_data_validation(dvp); dvp.add("E6:E%d" % (5 + N))
ex.conditional_formatting.add("A6:H%d" % (5 + N), FormulaRule(formula=['AND($D6<>"",$F6="No")'], fill=RED_FILL))
widths(ex, {"A": 14, "B": 24, "C": 34, "D": 14, "E": 16, "F": 11, "G": 10, "H": 26})
ex.freeze_panes = "A6"; landscape(ex)

# ---------- Estimated payments ----------
es = wb.create_sheet("Estimated Payments")
title(es, "Estimated Tax Payment Log", "Enter due dates from the official tax authority for your tax year. Overdue unpaid rows turn red.")
header_row(es, 4, ["Payment", "Type", "Due date", "Planned amount", "Amount paid", "Date paid", "Confirmation #", "Status"])
demo = [("Q1", "Federal", None, 600, 600, D(2026, 4, 10), "EX-10021"), ("Q2", "Federal", None, 600, 600, D(2026, 6, 12), "EX-10544"),
        ("Q3", "Federal", None, 600, 400, D(2026, 9, 14), "EX-11003"), ("Q4", "Federal", None, 600, None, None, ""),
        ("Q1", "State", None, 150, 150, D(2026, 4, 10), "ST-2201"), ("Q2", "State", None, 150, None, None, "")]
for i in range(16):
    r = 5 + i
    for col in range(1, 9):
        c = es.cell(r, col); c.border = BORDER; c.font = font()
        if col <= 7: c.fill = INPUT_FILL
        if col in (3, 6): c.number_format = "mmm d, yyyy"
        if col in (4, 5): c.number_format = USD
    if i < len(demo):
        for col, v in enumerate(demo[i], 1): es.cell(r, col, v)
    es.cell(r, 8, '=IF(A{r}="","",IF(N(E{r})>=N(D{r}),"Paid",IF(AND(C{r}<>"",C{r}<TODAY()),"Overdue",IF(N(E{r})>0,"Partly paid","Upcoming"))))'.format(r=r))
es["A22"] = "Totals"; es["A22"].font = font(bold=True)
es["D22"] = "=SUM(D5:D20)"; es["E22"] = "=SUM(E5:E20)"; es["F22"] = "Still to pay:"; es["G22"] = "=MAX(0,D22-E22)"
for c in ("D22", "E22", "G22"): es[c].number_format = USD; es[c].font = font(bold=True)
dvt = DataValidation(type="list", formula1='"Federal,State,Local,Other"', allow_blank=True); es.add_data_validation(dvt); dvt.add("B5:B20")
es.conditional_formatting.add("A5:H20", FormulaRule(formula=['$H5="Overdue"'], fill=RED_FILL))
es.conditional_formatting.add("A5:H20", FormulaRule(formula=['$H5="Paid"'], fill=GREEN_FILL))
es.conditional_formatting.add("A5:H20", FormulaRule(formula=['$H5="Partly paid"'], fill=AMBER_FILL))
widths(es, {"A": 11, "B": 11, "C": 14, "D": 16, "E": 14, "F": 14, "G": 18, "H": 13})
landscape(es)

# ---------- Summary ----------
sm = wb.create_sheet("Summary", 1)
title(sm, "Tax Prep Summary", None)
sm["A2"] = '="Tax year "&Setup!B4&"  ·  "&Setup!B5'; sm["A2"].font = font(italic=True, color="6B7280")
kpis = [("Documents received", "=Checklist!C3", "0%"), ("Total income logged", "=Income!B3", USD),
        ("Tax withheld (fed + state)", "=Income!D3+Income!F3", USD), ("Expenses logged", "=Expenses!B3", USD),
        ("Missing receipts", "=Expenses!D3", "0"), ("Estimated tax paid", "='Estimated Payments'!E22", USD)]
for i, (k, f, nf) in enumerate(kpis):
    col = 1 + (i % 3) * 2; r = 4 + (i // 3) * 3
    a = sm.cell(r, col, k); a.font = font(bold=True, color="FFFFFF"); a.fill = HEAD_FILL
    sm.merge_cells(start_row=r, start_column=col, end_row=r, end_column=col + 1)
    b = sm.cell(r + 1, col, f); b.font = font(bold=True, size=16, color=DARK); b.number_format = nf; b.fill = CORN_FILL
    sm.merge_cells(start_row=r + 1, start_column=col, end_row=r + 1, end_column=col + 1)
    b.alignment = Alignment(horizontal="center")
header_row(sm, 11, ["Income by form type", "Count", "Gross", "Withheld (fed + state)"])
for i, f in enumerate(FORMS):
    r = 12 + i
    sm.cell(r, 1, "=Lists!A%d" % (2 + i))
    sm.cell(r, 2, '=COUNTIF(Income!$C$6:$C$%d,A%d)' % (5 + N, r))
    sm.cell(r, 3, '=SUMIF(Income!$C$6:$C$%d,A%d,Income!$E$6:$E$%d)' % (5 + N, r, 5 + N)).number_format = USD
    sm.cell(r, 4, '=SUMIF(Income!$C$6:$C$%d,A%d,Income!$F$6:$F$%d)+SUMIF(Income!$C$6:$C$%d,A%d,Income!$G$6:$G$%d)' % (5 + N, r, 5 + N, 5 + N, r, 5 + N)).number_format = USD
    for col in range(1, 5): sm.cell(r, col).border = BORDER
ri = 12 + len(FORMS)
sm.cell(ri, 1, "Total").font = font(bold=True)
sm.cell(ri, 3, "=SUM(C12:C%d)" % (ri - 1)).number_format = USD
sm.cell(ri, 4, "=SUM(D12:D%d)" % (ri - 1)).number_format = USD
header_row(sm, 11, ["Expense category", "Count", "Amount", "Missing receipts"], start_col=7)
for i, f in enumerate(CATS):
    r = 12 + i
    sm.cell(r, 7, "=Lists!B%d" % (2 + i))
    sm.cell(r, 8, '=COUNTIF(Expenses!$B$6:$B$%d,G%d)' % (5 + N, r))
    sm.cell(r, 9, '=SUMIF(Expenses!$B$6:$B$%d,G%d,Expenses!$D$6:$D$%d)' % (5 + N, r, 5 + N)).number_format = USD
    sm.cell(r, 10, '=COUNTIFS(Expenses!$B$6:$B$%d,G%d,Expenses!$F$6:$F$%d,"No")' % (5 + N, r, 5 + N))
    for col in range(7, 11): sm.cell(r, col).border = BORDER
re_ = 12 + len(CATS)
sm.cell(re_, 7, "Total").font = font(bold=True)
sm.cell(re_, 9, "=SUM(I12:I%d)" % (re_ - 1)).number_format = USD
sm.cell(re_, 10, "=SUM(J12:J%d)" % (re_ - 1))
sm.conditional_formatting.add("J12:J%d" % (re_ - 1), FormulaRule(formula=['J12>0'], fill=RED_FILL))
ch = BarChart(); ch.type = "bar"; ch.title = "Expenses by category"; ch.legend = None; ch.style = 10
ch.add_data(Reference(sm, min_col=9, min_row=11, max_row=re_ - 1), titles_from_data=True)
ch.set_categories(Reference(sm, min_col=7, min_row=12, max_row=re_ - 1))
ch.height = 12; ch.width = 18
sm.add_chart(ch, "A%d" % (ri + 3))
from openpyxl.worksheet.pagebreak import Break
sm.row_breaks.append(Break(id=ri + 1))
widths(sm, {"A": 26, "B": 10, "C": 16, "D": 20, "E": 14, "F": 14, "G": 24, "H": 9, "I": 15, "J": 16})
landscape(sm)

wb.save(OUT)
print("saved", OUT)
