"""Grocery Price Book & Unit Price Tracker - Excel template (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, PatternFill, Font
from common import *

OUT = sys.argv[1]
N = 400; L1 = 6; L2 = L1 + N - 1          # price log rows
NI = 100; I1 = 6; I2 = I1 + NI - 1        # items rows
LOG = "'Price Log'"; ITM = "'Price Book'"; SET = "Settings"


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
    b.font = font(False, size=16, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center"); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 30; ws.row_dimensions[r + 1].height = 36


wb = Workbook()
hw = wb.active; hw.title = "How to Use"
st = wb.create_sheet(SET); it = wb.create_sheet("Price Book"); lg = wb.create_sheet("Price Log")
sc = wb.create_sheet("Store Comparison"); qc = wb.create_sheet("Quick Compare")

howto(hw, "Grocery Price Book & Unit Price Tracker - How to Use", [
    "## What's inside (6 sheets)",
    "How to Use: this page.",
    "Settings: your currency symbol, your stores (up to 8), your categories, and the unit conversion table (oz, lb, g, kg, fl oz, mL, L, qt, gal, each, roll, sheet...).",
    "Price Book: one row per item you buy often (up to 100). Pick the unit you want to compare in (for example 'lb' for chicken, 'oz' for cereal, 'roll' for paper towels) and an optional 'buy at or below' target. The sheet shows the lowest unit price you have ever logged, where you found it, your average and latest price, and a Stock up / Good / Wait signal.",
    "Price Log: every price you see or pay (up to 400 rows). Enter the date, store, item, pack count, size, unit and price. The unit price is calculated for you in the item's compare unit - so a 24 oz box and a 1.5 lb bag are compared fairly.",
    "Store Comparison: lowest unit price for every item at every store, with the cheapest store highlighted and a count of how many items each store wins.",
    "Quick Compare: a calculator for the store aisle - type up to 4 package options (price, pack count, size, unit) and see which is cheapest per unit and how much you save.",
    "## Quick start",
    "1) Settings: set your currency symbol and replace the example store names with your own stores. Edit categories if you like.",
    "2) Price Book: delete the example items (select the cream cells and press Delete) and add the 20-30 items you buy most. Choose a compare unit for each - it must be in the same group as the units you will log (weight, volume or count).",
    "3) Price Log: every time you shop or see a flyer, log a few prices. Pack count is how many packages are in the deal (a 6-pack of 16.9 fl oz bottles = pack 6, size 16.9, unit fl oz). Leave it at 1 for a single package.",
    "4) After a few weeks the Price Book shows your real 'best price' for each item - your personal stock-up price.",
    "## Reading the signals",
    "Unit price = price / (pack count x size converted to the compare unit). Example: $4.99 for a 24 oz box, compare unit lb -> 24 oz = 1.5 lb -> $3.33 per lb.",
    "Unit mismatch: the unit you logged is in a different group than the item's compare unit (for example 'each' vs 'lb'). Change the unit or the compare unit.",
    "Price Log 'vs best': how far this price is above the lowest price logged for the item. 0% = this is the best price.",
    "Price Book signal: Stock up = latest price is at or below your target (or equal to your best price if no target). Good = within 10% of your best price. Wait = more than 10% above your best price. You can change the 10% in Settings.",
    "## Tips",
    "Log sale prices AND regular prices - the gap tells you how often an item really goes on sale. Use the 'On sale?' column to filter.",
    "Store names, categories and units are dropdowns. To add a unit, add a row to the conversion table in Settings (unit, group, how many base units it equals).",
    "## Requirements",
    "Microsoft Excel 2019 / Microsoft 365 (Windows or Mac), Excel for the web, Google Sheets or LibreOffice Calc 6+. Uses MINIFS / MAXIFS, so Excel 2016 and older are not supported. No macros. Prices in the examples are made-up sample numbers - replace them with your own.",
])

# ---- Settings
title(st, "Settings", "Cream cells are yours to edit.")
st["A4"] = "Currency symbol"; st["B4"] = "$"
st["A5"] = "'Good' threshold (within x% of best)"; st["B5"] = 0.10; st["B5"].number_format = "0%"
grid(st, 4, 5, 1, 2, inputs=(2,))
for r in (4, 5): st.cell(row=r, column=1).font = font(False, bold=True)
header_row(st, 7, ["Stores"], start_col=1)
stores = ["Supermarket", "Warehouse Club", "Discount Grocer", "Farmers Market", "Online Grocery", "", "", ""]
for i, s in enumerate(stores): st.cell(row=8 + i, column=1, value=s or None)
grid(st, 8, 15, 1, 1, inputs=(1,))
header_row(st, 7, ["Categories"], start_col=3)
cats = ["Produce", "Meat & Seafood", "Dairy & Eggs", "Bakery", "Pantry", "Frozen", "Snacks", "Drinks", "Household", "Personal Care", "Baby & Pet", ""]
for i, s in enumerate(cats): st.cell(row=8 + i, column=3, value=s or None)
grid(st, 8, 19, 3, 3, inputs=(3,))
header_row(st, 7, ["Unit", "Group", "Equals (base units)", "Base unit"], start_col=5)
units = [("oz", "Weight", 28.349523125), ("lb", "Weight", 453.59237), ("g", "Weight", 1), ("kg", "Weight", 1000),
         ("fl oz", "Volume", 29.5735295625), ("cup", "Volume", 236.5882365), ("pt", "Volume", 473.176473),
         ("qt", "Volume", 946.352946), ("gal", "Volume", 3785.411784), ("mL", "Volume", 1), ("L", "Volume", 1000),
         ("each", "Count", 1), ("dozen", "Count", 12), ("roll", "Roll", 1), ("sheet", "Sheet", 1), ("load", "Load", 1),
         ("", "", None), ("", "", None), ("", "", None), ("", "", None)]
for i, (u, g, f) in enumerate(units):
    r = 8 + i
    st.cell(row=r, column=5, value=u or None); st.cell(row=r, column=6, value=g or None); st.cell(row=r, column=7, value=f)
    st.cell(row=r, column=8, value='=IF(F%d="","",IF(F%d="Weight","g",IF(F%d="Volume","mL",LOWER(F%d))))' % (r, r, r, r))
grid(st, 8, 27, 5, 8, inputs=(5, 6, 7), fmt={7: "0.######"}, center=(5, 6, 8))
st["E29"] = "Units in the same group can be compared. 'roll', 'sheet' and 'load' each have their own group."
st["E29"].font = font(False, size=9, italic=True, color="6B7280")
widths(st, {"A": 34, "B": 12, "C": 18, "D": 3, "E": 10, "F": 11, "G": 14, "H": 11})
UNITS = "%s!$E$8:$E$27" % SET; GROUPS = "%s!$F$8:$F$27" % SET; FACT = "%s!$G$8:$G$27" % SET
STORES = "%s!$A$8:$A$15" % SET
dv_list(st, '"Weight,Volume,Count,Roll,Sheet,Load"', "F8:F27")
landscape(st)

# ---- Price Book (items)
title(it, "Price Book", "Your personal best prices. One row per item - compare unit decides how prices are compared.")
hdr = ["#", "Item", "Category", "Compare unit", "Buy at or below (target / unit)", "Times logged", "Lowest unit price",
       "Where (lowest)", "Average unit price", "Latest unit price", "Latest vs lowest", "Signal", "Notes"]
header_row(it, 5, hdr)
items = [("Chicken breast, boneless", "Meat & Seafood", "lb", 2.99, ""), ("Eggs, large", "Dairy & Eggs", "dozen", None, "Buy 18-packs when on sale"),
         ("Breakfast cereal", "Pantry", "oz", 0.20, ""), ("Paper towels", "Household", "sheet", None, "Compare per sheet, not per roll"),
         ("Milk, 2%", "Dairy & Eggs", "gal", 3.50, ""), ("Bananas", "Produce", "lb", 0.59, "")]
for i in range(NI):
    r = I1 + i
    it.cell(row=r, column=1, value='=IF(B%d="","",ROW()-%d)' % (r, I1 - 1))
    if i < len(items):
        n, c_, u, t, note = items[i]
        it.cell(row=r, column=2, value=n); it.cell(row=r, column=3, value=c_); it.cell(row=r, column=4, value=u)
        it.cell(row=r, column=5, value=t); it.cell(row=r, column=13, value=note or None)
    cnt = 'COUNTIFS(%s!$D$%d:$D$%d,$B%d,%s!$K$%d:$K$%d,">0")' % (LOG, L1, L2, r, LOG, L1, L2)
    it.cell(row=r, column=6, value='=IF(B%d="","",%s)' % (r, cnt))
    it.cell(row=r, column=7, value='=IF(OR(B%d="",F%d=0),"",_xlfn.MINIFS(%s!$K$%d:$K$%d,%s!$D$%d:$D$%d,$B%d,%s!$K$%d:$K$%d,">0"))'
            % (r, r, LOG, L1, L2, LOG, L1, L2, r, LOG, L1, L2))
    it.cell(row=r, column=8, value='=IF(G%d="","",IFERROR(INDEX(%s!$C$%d:$C$%d,MATCH($B%d&"|"&TEXT(G%d,"0.00000"),%s!$O$%d:$O$%d,0)),""))'
            % (r, LOG, L1, L2, r, r, LOG, L1, L2))
    it.cell(row=r, column=9, value='=IF(OR(B%d="",F%d=0),"",AVERAGEIFS(%s!$K$%d:$K$%d,%s!$D$%d:$D$%d,$B%d,%s!$K$%d:$K$%d,">0"))'
            % (r, r, LOG, L1, L2, LOG, L1, L2, r, LOG, L1, L2))
    # latest = unit price on the most recent date for this item (last such row if several)
    it.cell(row=r, column=10, value='=IF(OR(B%d="",F%d=0),"",IFERROR(INDEX(%s!$K$%d:$K$%d,MATCH($B%d&"|"&TEXT(_xlfn.MAXIFS(%s!$B$%d:$B$%d,%s!$D$%d:$D$%d,$B%d,%s!$K$%d:$K$%d,">0"),"0"),%s!$P$%d:$P$%d,0)),""))'
            % (r, r, LOG, L1, L2, r, LOG, L1, L2, LOG, L1, L2, r, LOG, L1, L2, LOG, L1, L2))
    it.cell(row=r, column=11, value='=IF(OR(J%d="",G%d=""),"",J%d/G%d-1)' % (r, r, r, r))
    it.cell(row=r, column=12, value='=IF(J%d="","",IF(J%d<=IF(E%d="",G%d,E%d)+0.000001,"Stock up",IF(J%d<=G%d*(1+%s!$B$5)+0.000001,"Good","Wait")))'
            % (r, r, r, r, r, r, r, SET))
grid(it, I1, I2, 1, 13, inputs=(2, 3, 4, 5, 13), center=(1, 4, 6, 8, 11, 12),
     fmt={5: '"$"#,##0.000', 7: '"$"#,##0.000', 9: '"$"#,##0.000', 10: '"$"#,##0.000', 11: "0%"})
dv_list(it, "%s!$C$8:$C$19" % SET, "C%d:C%d" % (I1, I2))
dv_list(it, UNITS, "D%d:D%d" % (I1, I2))
it.conditional_formatting.add("L%d:L%d" % (I1, I2), FormulaRule(formula=['$L%d="Stock up"' % I1], fill=GREEN_FILL, font=Font(bold=True, color="166534")))
it.conditional_formatting.add("L%d:L%d" % (I1, I2), FormulaRule(formula=['$L%d="Good"' % I1], fill=BLUE_FILL))
it.conditional_formatting.add("L%d:L%d" % (I1, I2), FormulaRule(formula=['$L%d="Wait"' % I1], fill=AMBER_FILL))
widths(it, {"A": 5, "B": 28, "C": 16, "D": 10, "E": 14, "F": 9, "G": 12, "H": 17, "I": 12, "J": 12, "K": 10, "L": 10, "M": 30})
it.freeze_panes = "C6"; it.auto_filter.ref = "A5:M%d" % I2; landscape(it); it.print_title_rows = "5:5"
it["E3"] = "Currency format: change the $ in Format Cells if you use another currency."
it["E3"].font = font(False, size=9, italic=True, color="6B7280")

# ---- Price Log
title(lg, "Price Log", "Log every price you see or pay. Unit price is converted to the item's compare unit automatically.")
hdr = ["#", "Date", "Store", "Item", "Brand / notes", "Pack count", "Size (each)", "Unit", "Price paid", "On sale?",
       "Unit price", "Compare unit", "vs best", "Status", "key-price", "key-date"]
header_row(lg, 5, hdr)
today = dt.date(2026, 12, 1)
log = [(0, "Supermarket", "Chicken breast, boneless", "Store brand", 1, 2.5, "lb", 9.98, "No"),
       (3, "Warehouse Club", "Chicken breast, boneless", "Family pack", 1, 6.2, "lb", 18.54, "No"),
       (9, "Supermarket", "Chicken breast, boneless", "Weekly flyer", 1, 2.1, "lb", 5.23, "Yes"),
       (1, "Discount Grocer", "Eggs, large", "", 1, 18, "each", 5.49, "No"),
       (6, "Supermarket", "Eggs, large", "", 1, 1, "dozen", 4.29, "No"),
       (2, "Supermarket", "Breakfast cereal", "Brand A", 1, 18, "oz", 4.79, "No"),
       (2, "Discount Grocer", "Breakfast cereal", "Store brand", 1, 24, "oz", 3.99, "No"),
       (8, "Warehouse Club", "Breakfast cereal", "Twin pack", 2, 20, "oz", 7.99, "No"),
       (4, "Supermarket", "Paper towels", "6 big rolls", 6, 110, "sheet", 11.99, "Yes"),
       (4, "Warehouse Club", "Paper towels", "12 rolls", 12, 120, "sheet", 22.99, "No"),
       (5, "Supermarket", "Milk, 2%", "", 1, 1, "gal", 3.89, "No"),
       (10, "Discount Grocer", "Milk, 2%", "", 1, 0.5, "gal", 1.95, "No"),
       (7, "Farmers Market", "Bananas", "", 1, 3, "lb", 2.25, "No"),
       (7, "Discount Grocer", "Bananas", "", 1, 2.4, "lb", 1.39, "No")]
for i in range(N):
    r = L1 + i
    lg.cell(row=r, column=1, value='=IF(D%d="","",ROW()-%d)' % (r, L1 - 1))
    if i < len(log):
        d, s, n, b, pk, sz, u, p, sale = log[i]
        lg.cell(row=r, column=2, value=today + dt.timedelta(days=d)); lg.cell(row=r, column=3, value=s)
        lg.cell(row=r, column=4, value=n); lg.cell(row=r, column=5, value=b or None); lg.cell(row=r, column=6, value=pk)
        lg.cell(row=r, column=7, value=sz); lg.cell(row=r, column=8, value=u); lg.cell(row=r, column=9, value=p)
        lg.cell(row=r, column=10, value=sale)
    cu = 'IFERROR(INDEX(%s!$D$%d:$D$%d,MATCH(D%d,%s!$B$%d:$B$%d,0)),"")' % (ITM, I1, I2, r, ITM, I1, I2)
    lg.cell(row=r, column=12, value='=IF(D%d="","",%s)' % (r, cu))
    gl = 'INDEX(%s,MATCH(H%d,%s,0))' % (GROUPS, r, UNITS); gc = 'INDEX(%s,MATCH(L%d,%s,0))' % (GROUPS, r, UNITS)
    fl = 'INDEX(%s,MATCH(H%d,%s,0))' % (FACT, r, UNITS); fc = 'INDEX(%s,MATCH(L%d,%s,0))' % (FACT, r, UNITS)
    lg.cell(row=r, column=11, value='=IF(OR(D%d="",G%d="",H%d="",I%d="",L%d=""),"",IFERROR(IF(%s<>%s,"",I%d/(IF(F%d="",1,F%d)*G%d*%s/%s)),""))'
            % (r, r, r, r, r, gl, gc, r, r, r, r, fl, fc))
    lg.cell(row=r, column=13, value='=IF(K%d="","",IFERROR(K%d/_xlfn.MINIFS($K$%d:$K$%d,$D$%d:$D$%d,D%d,$K$%d:$K$%d,">0")-1,""))'
            % (r, r, L1, L2, L1, L2, r, L1, L2))
    lg.cell(row=r, column=14, value='=IF(D%d="","",IF(L%d="","Add item to Price Book",IF(OR(G%d="",H%d="",I%d=""),"Missing size/price",IF(K%d="","Unit mismatch",IF(M%d<=0.000001,"Best price","")))))'
            % (r, r, r, r, r, r, r))
    lg.cell(row=r, column=15, value='=IF(K%d="","",D%d&"|"&TEXT(K%d,"0.00000"))' % (r, r, r))
    lg.cell(row=r, column=16, value='=IF(OR(K%d="",B%d=""),"",D%d&"|"&TEXT(B%d,"0"))' % (r, r, r, r))
grid(lg, L1, L2, 1, 16, inputs=(2, 3, 4, 5, 6, 7, 8, 9, 10), center=(1, 2, 6, 8, 10, 12, 13, 14),
     fmt={2: "mmm d, yyyy", 9: '"$"#,##0.00', 11: '"$"#,##0.000', 13: "0%"})
for r in range(L1, L2 + 1):
    for cc in (15, 16): lg.cell(row=r, column=cc).font = font(False, size=8, color="9CA3AF")
lg.column_dimensions["O"].hidden = True; lg.column_dimensions["P"].hidden = True
dv_list(lg, STORES, "C%d:C%d" % (L1, L2))
dv_list(lg, "%s!$B$%d:$B$%d" % (ITM, I1, I2), "D%d:D%d" % (L1, L2))
dv_list(lg, UNITS, "H%d:H%d" % (L1, L2))
dv_list(lg, '"Yes,No"', "J%d:J%d" % (L1, L2))
dvd = DataValidation(type="date", operator="greaterThan", formula1="1", allow_blank=True); lg.add_data_validation(dvd); dvd.add("B%d:B%d" % (L1, L2))
lg.conditional_formatting.add("N%d:N%d" % (L1, L2), FormulaRule(formula=['$N%d="Best price"' % L1], fill=GREEN_FILL, font=Font(bold=True, color="166534")))
lg.conditional_formatting.add("N%d:N%d" % (L1, L2), FormulaRule(formula=['AND($N%d<>"",$N%d<>"Best price")' % (L1, L1)], fill=RED_FILL))
lg.conditional_formatting.add("J%d:J%d" % (L1, L2), FormulaRule(formula=['$J%d="Yes"' % L1], fill=AMBER_FILL))
widths(lg, {"A": 5, "B": 13, "C": 17, "D": 26, "E": 18, "F": 8, "G": 9, "H": 8, "I": 11, "J": 9, "K": 11, "L": 10, "M": 9, "N": 20})
lg.freeze_panes = "E6"; lg.auto_filter.ref = "A5:N%d" % L2; landscape(lg); lg.print_title_rows = "5:5"
lg.print_area = "A1:N%d" % L2

# ---- Store Comparison
title(sc, "Store Comparison", "Lowest unit price logged for each item at each store. Green = cheapest store for that item.")
header_row(sc, 5, ["Item", "Compare unit"] + ["=IF(%s!A%d=\"\",\"\",%s!A%d)" % (SET, 8 + k, SET, 8 + k) for k in range(8)] + ["Cheapest store"])
for i in range(NI):
    r = 6 + i; ir = I1 + i
    sc.cell(row=r, column=1, value='=IF(%s!B%d="","",%s!B%d)' % (ITM, ir, ITM, ir))
    sc.cell(row=r, column=2, value='=IF(A%d="","",%s!D%d)' % (r, ITM, ir))
    for k in range(8):
        col = 3 + k; L = sc.cell(row=5, column=col).column_letter
        sc.cell(row=r, column=col, value='=IF(OR($A%d="",%s$5=""),"",IF(COUNTIFS(%s!$D$%d:$D$%d,$A%d,%s!$C$%d:$C$%d,%s$5,%s!$K$%d:$K$%d,">0")=0,"",_xlfn.MINIFS(%s!$K$%d:$K$%d,%s!$D$%d:$D$%d,$A%d,%s!$C$%d:$C$%d,%s$5,%s!$K$%d:$K$%d,">0")))'
                % (r, L, LOG, L1, L2, r, LOG, L1, L2, L, LOG, L1, L2, LOG, L1, L2, LOG, L1, L2, r, LOG, L1, L2, L, LOG, L1, L2))
    sc.cell(row=r, column=11, value='=IF(A%d="","",IF(COUNT(C%d:J%d)=0,"",INDEX($C$5:$J$5,MATCH(MIN(C%d:J%d),C%d:J%d,0))))' % (r, r, r, r, r, r, r))
grid(sc, 6, 5 + NI, 1, 11, center=tuple(range(2, 12)), fmt={k: '"$"#,##0.000' for k in range(3, 11)})
sc.conditional_formatting.add("C6:J%d" % (5 + NI), FormulaRule(formula=['AND(C6<>"",C6=MIN($C6:$J6))'], fill=GREEN_FILL, font=Font(bold=True, color="166534")))
r = 8 + NI
sc.cell(row=r, column=1, value="Items won (cheapest)").font = font(False, bold=True)
for k in range(8):
    col = 3 + k; L = sc.cell(row=5, column=col).column_letter
    sc.cell(row=r, column=col, value='=IF(%s$5="","",COUNTIF($K$6:$K$%d,%s$5))' % (L, 5 + NI, L))
grid(sc, r, r, 1, 11, center=tuple(range(3, 11)))
sc["A3"] = "Items won (cheapest) per store is at the bottom of this sheet (row %d)." % r
sc["A3"].font = font(False, size=9, italic=True, color="6B7280")
widths(sc, {"A": 28, "B": 10, **{chr(67 + k): 13 for k in range(8)}, "K": 17})
sc.freeze_panes = "C6"; landscape(sc); sc.print_title_rows = "5:5"

# ---- Quick Compare
title(qc, "Quick Compare", "Which package is the better deal? Fill in 2-4 options. Units must be in the same group.")
qc["A4"] = "Compare per"; qc["B4"] = "oz"; qc["A4"].font = font(False, bold=True)
grid(qc, 4, 4, 1, 2, inputs=(2,), center=(2,)); dv_list(qc, UNITS, "B4")
header_row(qc, 6, ["", "Option A", "Option B", "Option C", "Option D"])
rows = ["Description", "Price", "Pack count", "Size (each)", "Unit", "Total amount (in compare unit)", "Unit price", "vs cheapest", "Result"]
ex = [("Small box", "Big box", "Twin pack", None), (3.49, 5.99, 9.98, None), (1, 1, 2, None), (12, 20, 18, None), ("oz", "oz", "oz", None)]
for j, lab in enumerate(rows):
    r = 7 + j
    qc.cell(row=r, column=1, value=lab).font = font(False, bold=True)
    for k in range(4):
        col = 2 + k; L = chr(66 + k)
        if j < 5:
            qc.cell(row=r, column=col, value=ex[j][k])
        elif j == 5:
            qc.cell(row=r, column=col, value='=IF(OR(%s9="",%s10="",%s11="",$B$4=""),"",IFERROR(IF(INDEX(%s,MATCH(%s11,%s,0))<>INDEX(%s,MATCH($B$4,%s,0)),"Unit mismatch",%s9*%s10*INDEX(%s,MATCH(%s11,%s,0))/INDEX(%s,MATCH($B$4,%s,0))),"Unit mismatch"))'
                    % (L, L, L, GROUPS, L, UNITS, GROUPS, UNITS, L, L, FACT, L, UNITS, FACT, UNITS))
        elif j == 6:
            qc.cell(row=r, column=col, value='=IF(OR(%s8="",NOT(ISNUMBER(%s12))),"",%s8/%s12)' % (L, L, L, L))
        elif j == 7:
            qc.cell(row=r, column=col, value='=IF(%s13="","",%s13/MIN($B$13:$E$13)-1)' % (L, L))
        else:
            qc.cell(row=r, column=col, value='=IF(%s13="","",IF(%s13=MIN($B$13:$E$13),"Best deal","Costs "&TEXT(%s14,"0%%")&" more"))' % (L, L, L))
grid(qc, 7, 15, 1, 5, inputs=(), center=(2, 3, 4, 5), fmt={})
for k in range(4):
    for j in range(5): qc.cell(row=7 + j, column=2 + k).fill = INPUT_FILL
    qc.cell(row=8, column=2 + k).number_format = '"$"#,##0.00'
    qc.cell(row=12, column=2 + k).number_format = "#,##0.###"
    qc.cell(row=13, column=2 + k).number_format = '"$"#,##0.0000'
    qc.cell(row=14, column=2 + k).number_format = "0%"
dv_list(qc, UNITS, "B11:E11")
qc.conditional_formatting.add("B15:E15", FormulaRule(formula=['B15="Best deal"'], fill=GREEN_FILL, font=Font(bold=True, color="166534")))
qc["A17"] = "Savings per compare unit vs the most expensive option:"; qc["A17"].font = font(False, bold=True)
qc["D17"] = '=IF(COUNT(B13:E13)<2,"",MAX(B13:E13)-MIN(B13:E13))'; qc["D17"].number_format = '"$"#,##0.0000'
qc["A18"] = "Cheapest option saves (on the cheapest option's total amount):"; qc["A18"].font = font(False, bold=True)
qc["D18"] = '=IF(COUNT(B13:E13)<2,"",(MAX(B13:E13)-MIN(B13:E13))*INDEX(B12:E12,MATCH(MIN(B13:E13),B13:E13,0)))'; qc["D18"].number_format = '"$"#,##0.00'
grid(qc, 17, 18, 4, 4, center=(4,))
widths(qc, {"A": 34, "B": 16, "C": 16, "D": 16, "E": 16})
landscape(qc)

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
wb.save(OUT + "/grocery-price-book-unit-price-tracker.xlsx")
print("ok")
