"""Loan Amortization Schedule & Extra Payment Calculator (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.styles import Alignment
from common import *

OUT = sys.argv[1]
NR = 1560          # schedule rows (30 years x 52 weekly payments)
S1 = 5; SL = S1 + NR - 1
MONEY = '$#,##0.00'; M0 = '$#,##0'
wb = Workbook()
hw = wb.active; hw.title = "How to Use"
howto(hw, "Loan Amortization & Extra Payment Calculator – How to Use", [
    "## What this file does",
    "Enter a loan once and get the regular payment, a full payment-by-payment amortization schedule, and a year-by-year summary with a balance chart. Add an extra payment each period and/or a one-time lump sum to see how much interest and time you could save. A separate sheet compares up to 4 loan offers side by side.",
    "Works for fixed-rate loans such as a mortgage, car loan, student loan or personal loan.",
    "Light-yellow cells are for your input. White cells contain formulas – please don't type over them.",
    "## 1. Loan Calculator",
    "Enter the loan amount, annual interest rate (e.g. 6.5%), loan term in years (1–30), payment frequency (Monthly, Bi-weekly or Weekly) and the first payment date.",
    "Optional: an extra payment added to every regular payment, and a one-time lump-sum payment with the payment number it goes with.",
    "The results box shows the regular payment, total interest with and without your extra payments, interest saved, number of payments, time saved and the payoff date.",
    "## 2. Amortization Schedule",
    "Fills in automatically – one row per payment with date, beginning balance, payment, extra payment, interest, principal, ending balance and cumulative interest. Rows stop when the loan is paid off. Space for up to 1,560 payments (30 years of weekly payments).",
    "## 3. Yearly Summary",
    "Totals for each loan year (year 1 = your first 12 monthly / 26 bi-weekly / 52 weekly payments): payments, interest, principal and ending balance, plus a chart of the remaining balance.",
    "## 4. Compare Loans",
    "Type up to 4 offers (amount, rate, years, frequency and any upfront fees) to compare the payment, total interest and total cost. The lowest total cost is highlighted.",
    "## Good to know",
    "Interest is calculated each period as balance × (annual rate ÷ payments per year), rounded to the cent. Bi-weekly and weekly options use 26 and 52 payments per year with the rate divided the same way, so the payment shown is the true amortizing payment for that frequency. Your lender's figures can differ slightly because of rounding, day-count methods, escrow, taxes, insurance or fees, which are not included.",
    "This is an estimating tool, not financial advice. Check the exact numbers and any prepayment rules with your lender.",
    "Sample numbers are for demonstration – just type over the yellow cells. Don't delete rows or columns, or formulas may break.",
    "Works in Microsoft Excel 2019 / 2021 / Microsoft 365 (Windows/Mac), Excel for the web, Google Sheets and LibreOffice Calc 6+.",
    "Made by Corn_Can. For personal use – please don't resell or share the file.",
])

# ---------- Loan Calculator ----------
lc = wb.create_sheet("Loan Calculator")
title(lc, "Loan Calculator", "Yellow cells are inputs. Results update instantly.")
inputs = [("Loan name", "Home mortgage", None),
          ("Loan amount", 300000, MONEY),
          ("Annual interest rate", 0.065, '0.000%'),
          ("Loan term (years, 1–30)", 30, '0'),
          ("Payment frequency", "Monthly", None),
          ("First payment date", dt.date(2027, 2, 1), 'mmm d, yyyy'),
          ("Extra payment every period", 200, MONEY),
          ("One-time lump sum", 5000, MONEY),
          ("Lump sum with payment #", 24, '0')]
for i, (k, v, f) in enumerate(inputs):
    r = 4 + i
    a = lc.cell(r, 1, k); a.font = font(bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = lc.cell(r, 2, v); b.fill = INPUT_FILL; b.border = BORDER; b.font = font(size=12)
    if f: b.number_format = f
dv = DataValidation(type="list", formula1='"Monthly,Bi-weekly,Weekly"', allow_blank=False); lc.add_data_validation(dv); dv.add("B8")
dv2 = DataValidation(type="whole", operator="between", formula1="1", formula2="30", showErrorMessage=True,
                     error="Enter a whole number of years from 1 to 30."); lc.add_data_validation(dv2); dv2.add("B7")
# helpers
lc["D4"] = "Payments per year"; lc["E4"] = '=IF(B8="Weekly",52,IF(B8="Bi-weekly",26,12))'
lc["D5"] = "Rate per period"; lc["E5"] = '=B6/E4'; lc["E5"].number_format = '0.0000%'
lc["D6"] = "Scheduled # of payments"; lc["E6"] = '=B7*E4'
for r in (4, 5, 6):
    lc.cell(r, 4).font = font(size=10, color="6B7280"); lc.cell(r, 5).font = font(size=10, color="6B7280")

lc["A15"] = "Results"; lc["A15"].font = font(size=14, bold=True, color=DARK)
res = [("Regular payment", '=IF(E5=0,B5/E6,ROUND(PMT(E5,E6,-B5),2))', MONEY),
       ("Regular payment + extra", '=B16+B10', MONEY),
       ("Total interest – no extra payments", "=ROUND(B16*E6-B5,2)", MONEY),
       ("Total interest – with your extra payments", "=ROUND(SUM('Amortization Schedule'!F%d:F%d),2)" % (S1, SL), MONEY),
       ("Interest saved", "=MAX(0,B18-B19)", MONEY),
       ("Number of payments – with extra", "=COUNT('Amortization Schedule'!A%d:A%d)" % (S1, SL), '0'),
       ("Payments saved", "=E6-B21", '0'),
       ("Time saved", '=INT(ROUND(B22*12/E4,0)/12)&" yr "&MOD(ROUND(B22*12/E4,0),12)&" mo"', None),
       ("Original payoff date", '=IF(E4=12,EDATE(B9,E6-1),B9+(E6-1)*364/E4)', 'mmm d, yyyy'),
       ("New payoff date – with extra", "=MAX('Amortization Schedule'!B%d:B%d)" % (S1, SL), 'mmm d, yyyy'),
       ("Total of all payments – with extra", "=B5+B19", MONEY)]
for i, (k, f, nf) in enumerate(res):
    r = 16 + i
    a = lc.cell(r, 1, k); a.font = font(bold=True); a.fill = CORN_FILL if i in (0, 4) else GREY_FILL; a.border = BORDER
    b = lc.cell(r, 2, f); b.border = BORDER; b.font = font(size=12, bold=i in (0, 4))
    if nf: b.number_format = nf
    b.alignment = Alignment(horizontal="right")
lc["A28"] = "Estimates only – lender figures may differ slightly (rounding, fees, escrow, taxes and insurance are not included)."
lc["A28"].font = font(size=9, italic=True, color="6B7280")
widths(lc, {"A": 42, "B": 22, "C": 4, "D": 24, "E": 14})
lc.freeze_panes = "A4"
landscape(lc)

# ---------- Schedule ----------
sc = wb.create_sheet("Amortization Schedule")
title(sc, "Amortization Schedule", "Calculated automatically from the Loan Calculator sheet. Rows stop when the loan is paid off.")
header_row(sc, 4, ["#", "Date", "Beginning balance", "Payment", "Extra payment", "Interest", "Principal", "Ending balance", "Cumulative interest", "Loan year"])
L = "'Loan Calculator'!"
for i in range(NR):
    r = S1 + i
    if i == 0:
        sc.cell(r, 1, '=IF(%sB5>0,1,"")' % L)
        sc.cell(r, 3, '=IF(A%d="","",%sB5)' % (r, L))
    else:
        sc.cell(r, 1, '=IF(A%d="","",IF(H%d<=0.005,"",A%d+1))' % (r - 1, r - 1, r - 1))
        sc.cell(r, 3, '=IF(A%d="","",H%d)' % (r, r - 1))
    sc.cell(r, 2, '=IF(A%d="","",IF(%sE$4=12,EDATE(%sB$9,A%d-1),%sB$9+(A%d-1)*364/%sE$4))' % (r, L, L, r, L, r, L))
    sc.cell(r, 6, '=IF(A%d="","",ROUND(C%d*%sE$5,2))' % (r, r, L))
    sc.cell(r, 4, '=IF(A%d="","",MIN(%sB$16,C%d+F%d))' % (r, L, r, r))
    sc.cell(r, 5, '=IF(A%d="","",MAX(0,MIN(%sB$10+IF(A%d=%sB$12,%sB$11,0),C%d+F%d-D%d)))' % (r, L, r, L, L, r, r, r))
    sc.cell(r, 7, '=IF(A%d="","",D%d+E%d-F%d)' % (r, r, r, r))
    sc.cell(r, 8, '=IF(A%d="","",ROUND(C%d-G%d,2))' % (r, r, r))
    sc.cell(r, 9, '=IF(A%d="","",F%d)' % (r, r) if i == 0 else '=IF(A%d="","",I%d+F%d)' % (r, r - 1, r))
    sc.cell(r, 10, '=IF(A%d="","",INT((A%d-1)/%sE$4)+1)' % (r, r, L))
    sc.cell(r, 2).number_format = 'mmm d, yyyy'
    for col in range(3, 10):
        sc.cell(r, col).number_format = MONEY
    for col in range(1, 11):
        sc.cell(r, col).border = BORDER
sc.conditional_formatting.add("A%d:J%d" % (S1, SL), FormulaRule(formula=['AND($A%d<>"",$E%d>0)' % (S1, S1)], fill=GREEN_FILL))
widths(sc, {"A": 7, "B": 14, "C": 17, "D": 13, "E": 14, "F": 13, "G": 13, "H": 17, "I": 18, "J": 10})
sc.freeze_panes = "A5"
landscape(sc)
sc.print_title_rows = "4:4"
sc["A3"] = "Green rows include an extra payment."; sc["A3"].font = font(size=9, italic=True, color="6B7280")

# ---------- Yearly Summary ----------
ys = wb.create_sheet("Yearly Summary")
title(ys, "Yearly Summary", "Totals for each loan year. Blank years mean the loan is already paid off.")
header_row(ys, 4, ["Loan year", "Total paid", "Interest", "Principal", "Ending balance", "% of loan repaid"])
SC = "'Amortization Schedule'!"
for y in range(1, 31):
    r = 4 + y
    ys.cell(r, 1, y)
    ys.cell(r, 2, '=IF(COUNTIF(%sJ$%d:J$%d,A%d)=0,"",SUMIF(%sJ$%d:J$%d,A%d,%sD$%d:D$%d)+SUMIF(%sJ$%d:J$%d,A%d,%sE$%d:E$%d))'
            % (SC, S1, SL, r, SC, S1, SL, r, SC, S1, SL, SC, S1, SL, r, SC, S1, SL))
    ys.cell(r, 3, '=IF(B%d="","",SUMIF(%sJ$%d:J$%d,A%d,%sF$%d:F$%d))' % (r, SC, S1, SL, r, SC, S1, SL))
    ys.cell(r, 4, '=IF(B%d="","",SUMIF(%sJ$%d:J$%d,A%d,%sG$%d:G$%d))' % (r, SC, S1, SL, r, SC, S1, SL))
    ys.cell(r, 5, '=IF(B%d="","",ROUND(%sB$5-SUMIF(%sJ$%d:J$%d,"<="&A%d,%sG$%d:G$%d),2))' % (r, L, SC, S1, SL, r, SC, S1, SL))
    ys.cell(r, 6, '=IF(B%d="","",1-E%d/%sB$5)' % (r, r, L))
    for col in range(1, 7):
        ys.cell(r, col).border = BORDER
        if 2 <= col <= 5: ys.cell(r, col).number_format = MONEY
    ys.cell(r, 6).number_format = '0.0%'
ys["A35"] = "Total"; ys["A35"].font = font(bold=True)
for col, L2 in ((2, "B"), (3, "C"), (4, "D")):
    c = ys.cell(35, col, "=SUM(%s5:%s34)" % (L2, L2)); c.number_format = MONEY; c.font = font(bold=True); c.fill = CORN_FILL; c.border = BORDER
ch = BarChart(); ch.type = "col"; ch.title = "Remaining balance at end of each loan year"
ch.add_data(Reference(ys, min_col=5, min_row=4, max_row=34), titles_from_data=True)
ch.set_categories(Reference(ys, min_col=1, min_row=5, max_row=34))
ch.y_axis.title = "Balance"; ch.x_axis.title = "Loan year"; ch.legend = None
ch.height = 9; ch.width = 18
ys.add_chart(ch, "H4")
widths(ys, {"A": 11, "B": 16, "C": 15, "D": 15, "E": 17, "F": 15})
ys.freeze_panes = "A5"
landscape(ys)

# ---------- Compare Loans ----------
cp = wb.create_sheet("Compare Loans")
title(cp, "Compare Loans", "Compare up to 4 fixed-rate loan offers. Yellow cells are inputs.")
header_row(cp, 4, ["", "Offer A", "Offer B", "Offer C", "Offer D"])
offers = [("Lender / offer name", ["Bank 30-yr", "Bank 15-yr", "Credit union", ""]),
          ("Loan amount", [300000, 300000, 300000, None]),
          ("Annual interest rate", [0.065, 0.0575, 0.0625, None]),
          ("Term (years)", [30, 15, 30, None]),
          ("Payment frequency", ["Monthly", "Monthly", "Bi-weekly", "Monthly"]),
          ("Upfront fees / points", [3500, 4200, 2500, None])]
for i, (k, vals) in enumerate(offers):
    r = 5 + i
    a = cp.cell(r, 1, k); a.font = font(bold=True); a.fill = GREY_FILL; a.border = BORDER
    for j, v in enumerate(vals):
        c = cp.cell(r, 2 + j, v); c.fill = INPUT_FILL; c.border = BORDER
        c.number_format = {6: MONEY, 7: '0.000%', 8: '0', 10: MONEY}.get(r, 'General')
dv3 = DataValidation(type="list", formula1='"Monthly,Bi-weekly,Weekly"', allow_blank=False); cp.add_data_validation(dv3); dv3.add("B9:E9")
outs = [("Payments per year", '=IF({c}9="Weekly",52,IF({c}9="Bi-weekly",26,12))', '0'),
        ("Number of payments", '=IF(N({c}8)=0,"",{c}8*{c}12)', '0'),
        ("Regular payment", '=IF(OR(N({c}6)=0,{c}13=""),"",IF(N({c}7)=0,{c}6/{c}13,ROUND(PMT({c}7/{c}12,{c}13,-{c}6),2)))', MONEY),
        ("Total interest", '=IF({c}14="","",ROUND({c}14*{c}13-{c}6,2))', MONEY),
        ("Total cost (interest + fees)", '=IF({c}14="","",{c}15+N({c}10))', MONEY),
        ("Total of all payments + fees", '=IF({c}14="","",{c}6+{c}16)', MONEY)]
for i, (k, f, nf) in enumerate(outs):
    r = 12 + i
    a = cp.cell(r, 1, k); a.font = font(bold=True); a.fill = CORN_FILL if r in (14, 16) else GREY_FILL; a.border = BORDER
    for j in range(4):
        col = "BCDE"[j]
        c = cp.cell(r, 2 + j, f.format(c=col)); c.number_format = nf; c.border = BORDER
        if r in (14, 16): c.font = font(bold=True)
cp.conditional_formatting.add("B16:E16", FormulaRule(formula=['AND(B16<>"",B16=MIN($B$16:$E$16))'], fill=GREEN_FILL))
cp["A19"] = "Lowest total cost is highlighted green. A shorter term usually means a higher payment but less total interest."
cp["A19"].font = font(size=9, italic=True, color="6B7280")
widths(cp, {"A": 32, "B": 18, "C": 18, "D": 18, "E": 18})
landscape(cp)

wb.active = 1
wb.save(OUT)
print("saved", OUT)
