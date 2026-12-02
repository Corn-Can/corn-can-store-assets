"""Product Pricing & Profit Calculator (English)."""
import sys
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from common import *

OUT = sys.argv[1]
NM, NB, NP = 150, 600, 100
wb = Workbook()
hw = wb.active; hw.title = "How to Use"
howto(hw, "Product Pricing & Profit Calculator – How to Use", [
    "## What this file does",
    "Works out what each handmade or small-batch product really costs to make – materials, packaging, your time and overhead – then suggests a retail price that hits your target profit margin after selling fees, and shows the profit and margin at the price you actually charge.",
    "Light-yellow cells are for your input. White cells contain formulas – please don't type over them.",
    "## 1. Settings",
    "Enter your hourly labor rate (what you want to pay yourself), overhead per item, your target profit margin, a wholesale markup, and your selling fees.",
    "Selling fees: enter the percentage fees (marketplace / transaction / payment processing combined) and any fixed fee charged per sale. The sample values are placeholders only – fees differ by platform and change over time, so check your own platform's current fee page and enter those numbers.",
    "Overhead per item: a simple way to estimate it is monthly overhead (tools, software, studio, etc.) divided by the number of items you make per month. Use the helper box on the Settings sheet.",
    "## 2. Materials",
    "List every material once: name, unit (e.g. oz, yard, piece), the price you paid for a pack, and how many units are in that pack. Cost per Unit calculates automatically.",
    "## 3. Product Recipes",
    "For each product, add one row per material it uses: product name (must match the Products sheet exactly), material (drop-down from Materials) and quantity used per item. Unit Cost and Line Cost fill in automatically.",
    "## 4. Products",
    "One row per product. Enter the name, packaging cost per item, labor minutes per item, and your actual selling price. Materials cost is pulled from Product Recipes.",
    "The sheet calculates: total cost per item, suggested retail price at your target margin (after fees), a wholesale price, and the fees, profit and margin at your actual price.",
    "Status: 'Below cost' (red) means you lose money on each sale; 'Under target' (amber) means you make a profit but less than your target margin; 'On target' (green) means you meet or beat it.",
    "You can override the target margin for a single product in the 'Target Margin' column (leave blank to use the Settings value).",
    "## 5. Dashboard",
    "Summary of all products: average margin, number of products below cost or under target, the most and least profitable products, and a chart of profit per item.",
    "## How the suggested price is calculated",
    "Suggested price = (Total cost + fixed fee per sale) ÷ (1 − percentage fees − target margin). At that price, profit after fees equals your target margin of the price.",
    "If percentage fees + target margin reach 100% or more, no price can hit the target and the cell shows 'Check'.",
    "## Tips",
    "Sample data is for demonstration – select the yellow cells and press Delete to clear them. Don't delete whole rows, or formulas may break.",
    "Capacity: 150 materials, 600 recipe lines, 100 products.",
    "This is a calculation tool, not financial or tax advice. Results are only as accurate as the numbers you enter.",
    "Works in Microsoft Excel 2010+ (Windows/Mac), Excel for the web, Google Sheets and LibreOffice Calc. Currency format is $; change the cell format if you use another currency.",
    "Made by Corn_Can. For personal use only – please don't resell or share the file.",
])

st = wb.create_sheet("Settings")
title(st, "Settings", "Light-yellow cells are inputs. Fee values below are placeholders – enter your own platform's current fees.")
rows = [("Hourly labor rate ($)", 20, '"$"#,##0.00'),
        ("Overhead per item ($)", "=B17", '"$"#,##0.00'),
        ("Target profit margin", 0.30, "0%"),
        ("Wholesale markup (× total cost)", 2, "0.00"),
        ("Percentage selling fees (all combined)", 0.10, "0.0%"),
        ("Fixed fee per sale ($)", 0.45, '"$"#,##0.00')]
for i, (lab, v, fmt) in enumerate(rows):
    r = 4 + i
    a = st.cell(r, 1, lab); a.font = font(bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = st.cell(r, 2, v); b.fill = INPUT_FILL; b.border = BORDER; b.number_format = fmt
st["C9"] = "e.g. listing + transaction + payment processing %"; st["C9"].font = font(italic=True, color="6B7280", size=9)
st["A13"] = "Overhead helper"; st["A13"].font = font(size=12, bold=True, color=DARK)
for r, lab, v, fmt in [(14, "Monthly overhead ($)", 150, '"$"#,##0.00'), (15, "Items made per month", 60, "0"),
                       (17, "Overhead per item ($)", "=IF(B15>0,B14/B15,0)", '"$"#,##0.00')]:
    a = st.cell(r, 1, lab); a.font = font(bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = st.cell(r, 2, v); b.border = BORDER; b.number_format = fmt
    if r < 17: b.fill = INPUT_FILL
st["C5"] = "← linked to the helper below; type a number to override"; st["C5"].font = font(italic=True, color="6B7280", size=9)
widths(st, {"A": 38, "B": 14, "C": 48})

ma = wb.create_sheet("Materials")
title(ma, "Materials", "Enter each material once. Cost per unit = pack price ÷ units per pack.")
header_row(ma, 4, ["Material", "Unit", "Pack Price ($)", "Units per Pack", "Cost per Unit ($)", "Supplier / Notes"])
mats = [("Soy wax", "oz", 32.99, 160, "10 lb bag"), ("Fragrance oil", "oz", 18.50, 16, None), ("Cotton wick", "piece", 9.99, 100, None),
        ("Glass jar 8 oz", "piece", 27.60, 12, "case of 12"), ("Label sticker", "piece", 12.00, 120, None), ("Kraft gift box", "piece", 21.00, 30, None)]
for i in range(NM):
    r = 5 + i
    if i < len(mats):
        m = mats[i]; vals = [m[0], m[1], m[2], m[3], None, m[4]]
    else:
        vals = [None] * 6
    for j, v in enumerate(vals):
        c = ma.cell(r, j + 1, v); c.border = BORDER
        if j != 4: c.fill = INPUT_FILL
    ma.cell(r, 5, f'=IF(AND(ISNUMBER(C{r}),D{r}>0),C{r}/D{r},"")')
    ma.cell(r, 3).number_format = '"$"#,##0.00'; ma.cell(r, 5).number_format = '"$"#,##0.0000'
widths(ma, {"A": 26, "B": 10, "C": 14, "D": 14, "E": 16, "F": 28}); ma.freeze_panes = "A5"; landscape(ma)

bo = wb.create_sheet("Product Recipes")
title(bo, "Product Recipes", "One row per material used in a product. Product name must match the Products sheet.")
header_row(bo, 4, ["Product", "Material", "Qty per Item", "Unit", "Unit Cost ($)", "Line Cost ($)"])
recs = [("Lavender Candle 8 oz", "Soy wax", 7), ("Lavender Candle 8 oz", "Fragrance oil", 0.6), ("Lavender Candle 8 oz", "Cotton wick", 1),
        ("Lavender Candle 8 oz", "Glass jar 8 oz", 1), ("Lavender Candle 8 oz", "Label sticker", 1),
        ("Mini Candle Gift Set", "Soy wax", 9), ("Mini Candle Gift Set", "Fragrance oil", 0.8), ("Mini Candle Gift Set", "Cotton wick", 3),
        ("Mini Candle Gift Set", "Label sticker", 3), ("Mini Candle Gift Set", "Kraft gift box", 1),
        ("Wax Melts (6 pack)", "Soy wax", 3), ("Wax Melts (6 pack)", "Fragrance oil", 0.3), ("Wax Melts (6 pack)", "Label sticker", 1),
        ("Custom Name Candle", "Soy wax", 7), ("Custom Name Candle", "Fragrance oil", 0.6), ("Custom Name Candle", "Cotton wick", 1), ("Custom Name Candle", "Glass jar 8 oz", 1), ("Custom Name Candle", "Label sticker", 1)]
MR = f"Materials!$A$5:$A${4+NM}"
for i in range(NB):
    r = 5 + i
    v = recs[i] if i < len(recs) else (None, None, None)
    for j in range(3):
        c = bo.cell(r, j + 1, v[j]); c.fill = INPUT_FILL; c.border = BORDER
    bo.cell(r, 4, f'=IF(B{r}="","",IFERROR(INDEX(Materials!$B$5:$B${4+NM},MATCH(B{r},{MR},0)),"Not found"))')
    bo.cell(r, 5, f'=IF(B{r}="","",IFERROR(INDEX(Materials!$E$5:$E${4+NM},MATCH(B{r},{MR},0)),"Not found"))')
    bo.cell(r, 6, f'=IF(OR(B{r}="",NOT(ISNUMBER(E{r}))),"",C{r}*E{r})')
    for j in (4, 5, 6): bo.cell(r, j).border = BORDER
    bo.cell(r, 5).number_format = '"$"#,##0.0000'; bo.cell(r, 6).number_format = '"$"#,##0.00'
dv = DataValidation(type="list", formula1=MR, allow_blank=True); bo.add_data_validation(dv); dv.add(f"B5:B{4+NB}")
bo.conditional_formatting.add(f"D5:E{4+NB}", FormulaRule(formula=['D5="Not found"'], fill=RED_FILL))
widths(bo, {"A": 28, "B": 24, "C": 12, "D": 10, "E": 14, "F": 14}); bo.freeze_panes = "A5"; landscape(bo)

pr = wb.create_sheet("Products")
title(pr, "Products", "Enter packaging, labor minutes and your actual price. Everything else is calculated.")
heads = ["Product", "Materials ($)", "Packaging ($)", "Labor Minutes", "Labor ($)", "Overhead ($)", "Total Cost ($)",
         "Target Margin", "Suggested Retail ($)", "Wholesale ($)", "Your Price ($)", "Fees at Your Price ($)",
         "Profit per Item ($)", "Margin", "Status"]
header_row(pr, 4, heads)
prods = [("Lavender Candle 8 oz", 0.35, 20, None, 26), ("Mini Candle Gift Set", 0.50, 30, 0.35, 32),
         ("Wax Melts (6 pack)", 0.25, 10, None, 9), ("Custom Name Candle", 0.60, 35, None, 18)]
S = "Settings!$B$"
for i in range(NP):
    r = 5 + i
    v = prods[i] if i < len(prods) else (None,) * 5
    inputs = {1: v[0], 3: v[1], 4: v[2], 8: v[3], 11: v[4]}
    for col in range(1, 16):
        c = pr.cell(r, col); c.border = BORDER
        if col in inputs: c.value = inputs[col]; c.fill = INPUT_FILL
    pr.cell(r, 2, f'=IF(A{r}="","",SUMIF(\'Product Recipes\'!$A$5:$A${4+NB},A{r},\'Product Recipes\'!$F$5:$F${4+NB}))')
    pr.cell(r, 5, f'=IF(A{r}="","",N(D{r})/60*{S}4)')
    pr.cell(r, 6, f'=IF(A{r}="","",{S}5)')
    pr.cell(r, 7, f'=IF(A{r}="","",B{r}+N(C{r})+E{r}+F{r})')
    pr.cell(r, 9, f'=IF(A{r}="","",IF(1-{S}8-IF(ISNUMBER(H{r}),H{r},{S}6)<=0,"Check",(G{r}+{S}9)/(1-{S}8-IF(ISNUMBER(H{r}),H{r},{S}6))))')
    pr.cell(r, 10, f'=IF(A{r}="","",G{r}*{S}7)')
    pr.cell(r, 12, f'=IF(OR(A{r}="",NOT(ISNUMBER(K{r}))),"",K{r}*{S}8+{S}9)')
    pr.cell(r, 13, f'=IF(OR(A{r}="",NOT(ISNUMBER(K{r}))),"",K{r}-L{r}-G{r})')
    pr.cell(r, 14, f'=IF(OR(A{r}="",NOT(ISNUMBER(K{r}))),"",IF(K{r}>0,M{r}/K{r},""))')
    pr.cell(r, 15, f'=IF(OR(A{r}="",NOT(ISNUMBER(K{r}))),"",IF(M{r}<0,"Below cost",IF(N{r}<IF(ISNUMBER(H{r}),H{r},{S}6)-0.00001,"Under target","On target")))')
    for col in (2, 3, 5, 6, 7, 9, 10, 11, 12, 13): pr.cell(r, col).number_format = '"$"#,##0.00'
    pr.cell(r, 8).number_format = "0%"; pr.cell(r, 14).number_format = "0.0%"
pr.conditional_formatting.add(f"O5:O{4+NP}", FormulaRule(formula=['O5="Below cost"'], fill=RED_FILL))
pr.conditional_formatting.add(f"O5:O{4+NP}", FormulaRule(formula=['O5="Under target"'], fill=AMBER_FILL))
pr.conditional_formatting.add(f"O5:O{4+NP}", FormulaRule(formula=['O5="On target"'], fill=GREEN_FILL))
pr.conditional_formatting.add(f"I5:I{4+NP}", FormulaRule(formula=['I5<>""'], fill=BLUE_FILL))
dv = DataValidation(type="decimal", operator="between", formula1="0", formula2="0.95", allow_blank=True, showErrorMessage=True, error="Enter a margin between 0% and 95%")
pr.add_data_validation(dv); dv.add(f"H5:H{4+NP}")
widths(pr, {"A": 26, "B": 12, "C": 12, "D": 10, "E": 11, "F": 11, "G": 12, "H": 10, "I": 13, "J": 12, "K": 12, "L": 12, "M": 12, "N": 9, "O": 13})
pr.freeze_panes = "B5"; landscape(pr)

db = wb.create_sheet("Dashboard")
title(db, "Pricing Dashboard", "Summary of products that have 'Your Price' filled in.")
P = f"Products!$A$5:$A${4+NP}"; PM = f"Products!$M$5:$M${4+NP}"; PN = f"Products!$N$5:$N${4+NP}"; PO = f"Products!$O$5:$O${4+NP}"
kp = [("Products listed", f'=COUNTIF({P},"?*")', "0"),
      ("Products priced", f'=COUNT(Products!$K$5:$K${4+NP})', "0"),
      ("Average margin", f'=IFERROR(AVERAGE({PN}),"")', "0.0%"),
      ("Average profit per item ($)", f'=IFERROR(AVERAGE({PM}),"")', '"$"#,##0.00'),
      ("On target", f'=COUNTIF({PO},"On target")', "0"),
      ("Under target", f'=COUNTIF({PO},"Under target")', "0"),
      ("Below cost", f'=COUNTIF({PO},"Below cost")', "0"),
      ("Most profitable (per item)", f'=IFERROR(INDEX({P},MATCH(MAX({PM}),{PM},0)),"")', "@"),
      ("Lowest margin", f'=IFERROR(INDEX({P},MATCH(MIN({PN}),{PN},0)),"")', "@")]
for i, (lab, f, fmt) in enumerate(kp):
    r = 4 + i
    a = db.cell(r, 1, lab); a.font = font(bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = db.cell(r, 2, f); b.border = BORDER; b.number_format = fmt; b.font = font(bold=True, size=12)
db.conditional_formatting.add("B10", FormulaRule(formula=['B10>0'], fill=RED_FILL))
db.conditional_formatting.add("B9", FormulaRule(formula=['B9>0'], fill=AMBER_FILL))
header_row(db, 15, ["Product", "Total Cost ($)", "Your Price ($)", "Profit ($)", "Margin", "Status"])
for i in range(12):
    r = 16 + i; s = 5 + i
    db.cell(r, 1, f'=IF(Products!A{s}="","",Products!A{s})')
    db.cell(r, 2, f'=IF(A{r}="","",Products!G{s})')
    db.cell(r, 3, f'=IF(A{r}="","",Products!K{s})')
    db.cell(r, 4, f'=IF(A{r}="","",IF(ISNUMBER(Products!M{s}),Products!M{s},0))')
    db.cell(r, 5, f'=IF(A{r}="","",Products!N{s})')
    db.cell(r, 6, f'=IF(A{r}="","",Products!O{s})')
    for c in range(1, 7): db.cell(r, c).border = BORDER
    for c in (2, 3, 4): db.cell(r, c).number_format = '"$"#,##0.00'
    db.cell(r, 5).number_format = "0.0%"
db.conditional_formatting.add("F16:F27", FormulaRule(formula=['F16="Below cost"'], fill=RED_FILL))
db.conditional_formatting.add("F16:F27", FormulaRule(formula=['F16="Under target"'], fill=AMBER_FILL))
db.conditional_formatting.add("F16:F27", FormulaRule(formula=['F16="On target"'], fill=GREEN_FILL))
db["A14"] = "First 12 products"; db["A14"].font = font(size=12, bold=True, color=DARK)
ch = BarChart(); ch.type = "bar"; ch.title = "Profit per item ($)"; ch.legend = None; ch.height = 7.5; ch.width = 14
ch.add_data(Reference(db, min_col=4, min_row=15, max_row=19), titles_from_data=True)
ch.set_categories(Reference(db, min_col=1, min_row=16, max_row=19))
db.add_chart(ch, "H3")
widths(db, {"A": 30, "B": 22, "C": 13, "D": 12, "E": 10, "F": 14}); landscape(db)
wb.move_sheet("Dashboard", offset=-(len(wb.sheetnames) - 2))
wb.save(OUT)
