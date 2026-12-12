"""Pantry, Fridge & Freezer Inventory Tracker Excel template (English)."""
import sys, os, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, PatternFill
from common import *

OUT = sys.argv[1]
D = dt.date
NI, NS, NU, NW = 400, 100, 80, 300
USD = '"$"#,##0.00'
CJ = False


def grid(ws, r1, r2, c1, c2, input_cols=(), fmt=None):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDER; cell.font = font(CJ, size=10)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if c in input_cols: cell.fill = INPUT_FILL
            if fmt and c in fmt: cell.number_format = fmt[c]


def dv_list(ws, formula, rng):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True); ws.add_data_validation(dv); dv.add(rng)


def kpi(ws, r, c, label, formula, fmtc="0"):
    a = ws.cell(row=r, column=c, value=label)
    a.font = font(CJ, size=10, bold=True, color="FFFFFF"); a.fill = HEAD_FILL
    a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    b = ws.cell(row=r + 1, column=c, value=formula)
    b.font = font(CJ, size=16, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center"); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 32; ws.row_dimensions[r + 1].height = 38


wb = Workbook()
hw = wb.active; hw.title = "How to Use"
db = wb.create_sheet("Dashboard"); inv = wb.create_sheet("Inventory"); sl = wb.create_sheet("Shopping List")
uu = wb.create_sheet("Use It Up"); wl = wb.create_sheet("Waste Log"); st = wb.create_sheet("Settings")

howto(hw, "Pantry, Fridge & Freezer Inventory Tracker - How to Use", [
    "## What's inside (7 sheets)",
    "How to Use: this page.",
    "Dashboard: total items, items in the pantry / fridge / freezer, expired items, items to use soon, items to restock, the estimated value of your food on hand, money wasted this month and this year, a table by storage location and by category, and a monthly food-waste chart.",
    "Inventory: one row per item (400 rows). Enter where it's stored, quantity, the quantity at which you want to restock, the use-by / best-by date and the cost. The sheet works out the days left, a status (OK, Use soon, Expired, No date) and a Restock flag.",
    "Shopping List: fills itself with every item at or below its restock level, with a suggested amount to buy and an estimated cost. There is also a space for extra items you add by hand.",
    "Use It Up: lists every item that is expired or inside your 'use soon' window, so you can plan meals around it before it goes to waste.",
    "Waste Log: write down food you throw away and why. The Dashboard adds it up by month so you can see what waste costs you.",
    "Settings: your 'use soon' window (default 7 days), the year shown on the Dashboard chart, and your lists of storage locations, categories, units and waste reasons. Edit them and the drop-downs update.",
    "## Quick start",
    "1. Delete the sample rows (select the yellow cells and press Delete). Don't delete whole rows or columns - the formulas live there.",
    "2. On Settings, adjust the storage locations (e.g. add 'Garage freezer' or 'Basement shelf') and categories to match your kitchen.",
    "3. Do one inventory sweep: go shelf by shelf and add each item to the Inventory sheet. Start with the freezer and the fridge - that's where most waste happens.",
    "4. For things you always want on hand, fill in 'Restock at' (e.g. 1) and 'Stock up to' (e.g. 3). When the quantity drops to the restock level, the item appears on the Shopping List.",
    "5. When you use something, lower its quantity. When you buy more, raise it and update the use-by date.",
    "6. Before you plan meals or shop, check Use It Up and the Shopping List.",
    "## How the numbers work",
    "Days left = use-by date - today. Status: Expired (date has passed), Use soon (within the number of days set on Settings), OK, or No date (no use-by date entered).",
    "Restock: shown when 'Qty on hand' is less than or equal to 'Restock at'. Suggested to buy = 'Stock up to' - 'Qty on hand' (or 1 if you left 'Stock up to' empty).",
    "Value = quantity x cost per unit. Estimated cost on the Shopping List = suggested amount x cost per unit.",
    "The Shopping List and Use It Up lists keep the same order as your Inventory sheet. Sort the Inventory sheet (Data > Sort) by location or category if you want the lists grouped.",
    "Dates on food packages mean different things (use-by, best-by, sell-by). This template only tracks the date you enter; it does not tell you whether food is safe to eat. Follow the package and local food-safety guidance.",
    "## Works with",
    "Microsoft Excel 2010 or later (Windows and Mac), Excel for the web, Google Sheets (File > Import) and LibreOffice Calc. No macros. Currency cells use $ but you can change the number format to any currency.",
    "Made by Corn_Can. For personal use; please don't resell or share the file.",
])

# ---------- Settings
title(st, "Settings", "Yellow = your input. Edit the lists to match your kitchen; drop-downs update automatically.")
st["A4"] = "'Use soon' window (days)"; st["B4"] = 7
st["A5"] = "Year shown on Dashboard chart"; st["B5"] = "=YEAR(TODAY())"
for r in (4, 5):
    st.cell(row=r, column=1).font = font(CJ, size=11, bold=True); st.cell(row=r, column=2).fill = INPUT_FILL
    st.cell(row=r, column=1).border = st.cell(row=r, column=2).border = BORDER
st["C5"] = "<- uses this year automatically; type a year (e.g. 2027) to override"
st["C5"].font = font(CJ, size=9, italic=True, color="6B7280")
lists = {
    "Storage locations": ["Pantry", "Fridge", "Freezer", "Garage freezer", "Spice rack", "Basement shelf"],
    "Categories": ["Baking", "Canned goods", "Grains & pasta", "Breakfast & cereal", "Snacks", "Sauces & condiments",
                   "Spices", "Dairy & eggs", "Meat & fish", "Fruit & vegetables", "Bread", "Frozen meals",
                   "Leftovers", "Drinks", "Baby & kids", "Pet food"],
    "Units": ["pcs", "cans", "jars", "boxes", "bags", "bottles", "packs", "lb", "oz", "kg", "g", "L", "servings"],
    "Waste reasons": ["Expired", "Spoiled / moldy", "Freezer burn", "Forgot about it", "Cooked too much",
                      "Didn't like it", "Other"],
}
LN = 25
for k, (name, vals) in enumerate(lists.items()):
    col = 1 + k
    header_row(st, 8, [name], start_col=col)
    for i, v in enumerate(vals): st.cell(row=9 + i, column=col, value=v)
    for r in range(9, 9 + LN):
        c = st.cell(row=r, column=col); c.fill = INPUT_FILL; c.border = BORDER; c.font = font(CJ, size=10)
widths(st, {"A": 30, "B": 26, "C": 18, "D": 22})
landscape(st)
SOON, YEARC = "Settings!$B$4", "Settings!$B$5"
LOC, CAT, UNIT, WR = [f"Settings!${c}$9:${c}${8+LN}" for c in "ABCD"]

# ---------- Inventory
title(inv, "Inventory", "One row per item. Yellow = input; white = automatic.")
inv["A3"] = "Red = expired, orange = use soon, blue = restock. Status is based on the date you enter only."
inv["A3"].font = font(CJ, size=9, italic=True, color="6B7280")
heads = ["Item", "Location", "Category", "Qty on hand", "Unit", "Restock at", "Stock up to", "Purchased",
         "Use-by / best-by", "Days left", "Status", "Restock?", "Cost per unit", "Value", "Notes", "#R", "#U"]
header_row(inv, 4, heads)
T = D.today()
ex = [("Chicken thighs", "Freezer", "Meat & fish", 2, "packs", 1, 3, D(2026, 11, 20), D(2027, 2, 20), 6.49, "Bought on sale"),
      ("Greek yogurt", "Fridge", "Dairy & eggs", 1, "pcs", 1, 2, D(2026, 12, 8), D(2026, 12, 16), 4.29, ""),
      ("Spaghetti", "Pantry", "Grains & pasta", 4, "boxes", 2, 4, D(2026, 11, 2), D(2028, 5, 1), 1.79, ""),
      ("Diced tomatoes", "Pantry", "Canned goods", 1, "cans", 2, 6, D(2026, 10, 15), D(2028, 3, 1), 1.19, "For chili"),
      ("Baby spinach", "Fridge", "Fruit & vegetables", 1, "bags", None, None, D(2026, 12, 5), D(2026, 12, 10), 3.99, "Use in smoothies"),
      ("Leftover chili", "Freezer", "Leftovers", 3, "servings", None, None, D(2026, 12, 1), D(2027, 3, 1), None, "Label: Dec 1")]
for i, e in enumerate(ex):
    for j, col in enumerate([1, 2, 3, 4, 5, 6, 7, 8, 9, 13, 15]):
        if e[j] is not None: inv.cell(row=5 + i, column=col, value=e[j])
for r in range(5, 5 + NI):
    inv.cell(row=r, column=10, value=f'=IF(OR(A{r}="",I{r}=""),"",I{r}-TODAY())')
    inv.cell(row=r, column=11, value=f'=IF(A{r}="","",IF(I{r}="","No date",IF(J{r}<0,"Expired",IF(J{r}<={SOON},"Use soon","OK"))))')
    inv.cell(row=r, column=12, value=f'=IF(OR(A{r}="",F{r}=""),"",IF(N(D{r})<=F{r},"Restock",""))')
    inv.cell(row=r, column=14, value=f'=IF(OR(A{r}="",M{r}=""),"",N(D{r})*M{r})')
    inv.cell(row=r, column=16, value=f'=IF(L{r}="Restock",COUNTIF($L$5:L{r},"Restock"),"")')
    inv.cell(row=r, column=17, value=f'=IF(OR(K{r}="Expired",K{r}="Use soon"),COUNTIF($K$5:K{r},"Expired")+COUNTIF($K$5:K{r},"Use soon"),"")')
grid(inv, 5, 4 + NI, 1, 17, input_cols=(1, 2, 3, 4, 5, 6, 7, 8, 9, 13, 15),
     fmt={8: "mmm d, yyyy", 9: "mmm d, yyyy", 10: "0", 13: USD, 14: USD})
for r in range(5, 5 + NI):
    for c in (16, 17): inv.cell(row=r, column=c).font = font(CJ, size=8, color="9CA3AF")
dv_list(inv, f"={LOC}", f"B5:B{4+NI}"); dv_list(inv, f"={CAT}", f"C5:C{4+NI}"); dv_list(inv, f"={UNIT}", f"E5:E{4+NI}")
rng = f"A5:O{4+NI}"
inv.conditional_formatting.add(rng, FormulaRule(formula=['$K5="Expired"'], fill=RED_FILL, stopIfTrue=True))
inv.conditional_formatting.add(rng, FormulaRule(formula=['$K5="Use soon"'], fill=AMBER_FILL, stopIfTrue=True))
inv.conditional_formatting.add(rng, FormulaRule(formula=['$L5="Restock"'], fill=BLUE_FILL))
inv.freeze_panes = "B5"; inv.auto_filter.ref = f"A4:O{4+NI}"
widths(inv, {"A": 24, "B": 14, "C": 18, "D": 9, "E": 9, "F": 9, "G": 9, "H": 13, "I": 14, "J": 8, "K": 10,
             "L": 10, "M": 10, "N": 10, "O": 22, "P": 5, "Q": 5})
landscape(inv); inv.print_title_rows = "4:4"
I = lambda c: f"Inventory!${c}$5:${c}${4+NI}"

# ---------- Shopping List
title(sl, "Shopping List", "Filled automatically from items at or below their restock level. Add extras on the right.")
header_row(sl, 4, ["#", "Item", "Location", "Have", "Unit", "Buy", "Est. cost"])
for n in range(1, NS + 1):
    r = 4 + n
    m = f'MATCH({n},{I("P")},0)'
    sl.cell(row=r, column=1, value=f'=IF({n}<=MAX({I("P")}),{n},"")')
    sl.cell(row=r, column=2, value=f'=IF(A{r}="","",INDEX({I("A")},{m}))')
    sl.cell(row=r, column=3, value=f'=IF(A{r}="","",INDEX({I("B")},{m})&"")')
    sl.cell(row=r, column=4, value=f'=IF(A{r}="","",N(INDEX({I("D")},{m})))')
    sl.cell(row=r, column=5, value=f'=IF(A{r}="","",INDEX({I("E")},{m})&"")')
    sl.cell(row=r, column=6, value=f'=IF(A{r}="","",IF(N(INDEX({I("G")},{m}))>D{r},INDEX({I("G")},{m})-D{r},1))')
    sl.cell(row=r, column=7, value=f'=IF(A{r}="","",IF(N(INDEX({I("M")},{m}))=0,"",F{r}*INDEX({I("M")},{m})))')
grid(sl, 5, 4 + NS, 1, 7, fmt={7: USD})
sl["A3"] = "=\"Items to buy: \"&COUNTIF(" + I("L") + ",\"Restock\")&\"   |   Estimated total: $\"&TEXT(SUM(G5:G" + str(4 + NS) + "),\"#,##0.00\")"
sl["A3"].font = font(CJ, size=11, bold=True, color=DARK)
header_row(sl, 4, ["Got it", "Extra item", "Store / aisle", "Qty"], start_col=9)
extras = [("", "Birthday candles", "Party aisle", "1"), ("", "Coffee filters", "", "1 box")]
for i, e in enumerate(extras):
    for j, v in enumerate(e):
        if v: sl.cell(row=5 + i, column=9 + j, value=v)
grid(sl, 5, 44, 9, 12, input_cols=(9, 10, 11, 12))
dv_list(sl, '"✓"', "I5:I44")
sl.conditional_formatting.add("I5:L44", FormulaRule(formula=['$I5="✓"'], fill=GREEN_FILL))
widths(sl, {"A": 5, "B": 26, "C": 14, "D": 8, "E": 9, "F": 8, "G": 11, "H": 3, "I": 8, "J": 26, "K": 18, "L": 9})
landscape(sl)

# ---------- Use It Up
title(uu, "Use It Up", "Expired items and items inside your 'use soon' window. Plan meals around these first.")
uu["A3"] = "=\"Expired: \"&COUNTIF(" + I("K") + ",\"Expired\")&\"   |   Use soon: \"&COUNTIF(" + I("K") + ",\"Use soon\")&\"   |   Window: \"&" + SOON + "&\" days\""
uu["A3"].font = font(CJ, size=11, bold=True, color=DARK)
header_row(uu, 4, ["#", "Item", "Location", "Qty", "Unit", "Use-by", "Days left", "Status", "Meal idea / plan"])
for n in range(1, NU + 1):
    r = 4 + n
    m = f'MATCH({n},{I("Q")},0)'
    uu.cell(row=r, column=1, value=f'=IF({n}<=MAX({I("Q")}),{n},"")')
    for col, src in ((2, "A"), (3, "B"), (5, "E"), (8, "K")):
        uu.cell(row=r, column=col, value=f'=IF(A{r}="","",INDEX({I(src)},{m})&"")')
    for col, src in ((4, "D"), (6, "I"), (7, "J")):
        uu.cell(row=r, column=col, value=f'=IF(A{r}="","",INDEX({I(src)},{m}))')
grid(uu, 5, 4 + NU, 1, 9, input_cols=(9,), fmt={6: "mmm d, yyyy", 7: "0"})
uu.conditional_formatting.add(f"A5:H{4+NU}", FormulaRule(formula=['$H5="Expired"'], fill=RED_FILL, stopIfTrue=True))
uu.conditional_formatting.add(f"A5:H{4+NU}", FormulaRule(formula=['$H5="Use soon"'], fill=AMBER_FILL))
uu["J4"] = "Note: the meal-idea column is free text and does not move with the list - clear it when the list changes."
uu["J4"].font = font(CJ, size=8, italic=True, color="6B7280")
widths(uu, {"A": 5, "B": 26, "C": 14, "D": 7, "E": 9, "F": 13, "G": 9, "H": 10, "I": 30})
landscape(uu)

# ---------- Waste Log
title(wl, "Waste Log", "Write down food you throw away. Seeing the cost is the fastest way to waste less.")
header_row(wl, 4, ["Date", "Item", "Location", "Qty", "Unit", "Cost (total)", "Reason", "What I'll do differently"])
ex = [(D(2026, 11, 28), "Half bag of salad greens", "Fridge", 0.5, "bags", 1.75, "Spoiled / moldy", "Buy the smaller bag"),
      (D(2026, 12, 3), "Ground beef", "Freezer", 1, "lb", 5.99, "Freezer burn", "Wrap tightly, label date"),
      (D(2026, 12, 6), "Leftover rice", "Fridge", 2, "servings", 1.20, "Cooked too much", "Cook 1 cup less"),
      (D(2026, 12, 10), "Baby spinach", "Fridge", 1, "bags", 3.99, "Expired", "Check Use It Up on Sundays")]
for i, e in enumerate(ex):
    for j, v in enumerate(e): wl.cell(row=5 + i, column=1 + j, value=v)
grid(wl, 5, 4 + NW, 1, 8, input_cols=tuple(range(1, 9)), fmt={1: "mmm d, yyyy", 6: USD})
dv_list(wl, f"={LOC}", f"C5:C{4+NW}"); dv_list(wl, f"={UNIT}", f"E5:E{4+NW}"); dv_list(wl, f"={WR}", f"G5:G{4+NW}")
wl.freeze_panes = "A5"
widths(wl, {"A": 13, "B": 26, "C": 14, "D": 7, "E": 9, "F": 12, "G": 17, "H": 30})
landscape(wl); wl.print_title_rows = "4:4"
WL = lambda c: f"'Waste Log'!${c}$5:${c}${4+NW}"

# ---------- Dashboard
title(db, "Pantry, Fridge & Freezer Dashboard")
db["A2"] = '="Updated "&TEXT(TODAY(),"mmm d, yyyy")'
db["A2"].font = font(CJ, size=11, italic=True, color="6B7280")
kpi(db, 4, 1, "Items tracked", f'=SUMPRODUCT(--({I("A")}<>""))')
kpi(db, 4, 2, "Expired", f'=COUNTIF({I("K")},"Expired")')
kpi(db, 4, 3, "Use soon", f'=COUNTIF({I("K")},"Use soon")')
kpi(db, 4, 4, "To restock", f'=COUNTIF({I("L")},"Restock")')
kpi(db, 4, 5, "Food on hand (value)", f'=SUM({I("N")})', USD)
kpi(db, 4, 6, "Wasted this month", f'=SUMPRODUCT((YEAR({WL("A")})=YEAR(TODAY()))*(MONTH({WL("A")})=MONTH(TODAY()))*N(+{WL("F")}))', USD)
kpi(db, 7, 1, "Wasted this year", f'=SUMPRODUCT((YEAR({WL("A")})=YEAR(TODAY()))*N(+{WL("F")}))', USD)
kpi(db, 7, 2, "Waste entries this year", f'=SUMPRODUCT((YEAR({WL("A")})=YEAR(TODAY()))*({WL("B")}<>""))')
kpi(db, 7, 3, "No use-by date", f'=COUNTIF({I("K")},"No date")')
kpi(db, 7, 4, "Est. shopping list cost", "=SUM('Shopping List'!$G$5:$G$104)", USD)
db.cell(row=10, column=1, value="By storage location").font = font(CJ, size=13, bold=True, color=DARK)
header_row(db, 11, ["Location", "Items", "Expired", "Use soon", "To restock", "Value"])
for i in range(8):
    r = 12 + i
    db.cell(row=r, column=1, value=f'=IF(INDEX({LOC},{i+1})="","",INDEX({LOC},{i+1}))')
    db.cell(row=r, column=2, value=f'=IF(A{r}="","",COUNTIFS({I("B")},A{r},{I("A")},"<>"))')
    db.cell(row=r, column=3, value=f'=IF(A{r}="","",COUNTIFS({I("B")},A{r},{I("K")},"Expired"))')
    db.cell(row=r, column=4, value=f'=IF(A{r}="","",COUNTIFS({I("B")},A{r},{I("K")},"Use soon"))')
    db.cell(row=r, column=5, value=f'=IF(A{r}="","",COUNTIFS({I("B")},A{r},{I("L")},"Restock"))')
    db.cell(row=r, column=6, value=f'=IF(A{r}="","",SUMIFS({I("N")},{I("B")},A{r}))')
grid(db, 12, 19, 1, 6, fmt={6: USD})
db.conditional_formatting.add("C12:C19", FormulaRule(formula=['AND(ISNUMBER(C12),C12>0)'], fill=RED_FILL))
db.conditional_formatting.add("D12:D19", FormulaRule(formula=['AND(ISNUMBER(D12),D12>0)'], fill=AMBER_FILL))
db.cell(row=10, column=8, value="Food waste by month").font = font(CJ, size=13, bold=True, color=DARK)
db["H11"] = '="Year: "&' + YEARC
db["H11"].font = font(CJ, size=10, bold=True)
header_row(db, 12, ["Month", "Wasted ($)", "Entries"], start_col=8)
for mth in range(1, 13):
    r = 12 + mth
    db.cell(row=r, column=8, value=f"=DATE({YEARC},{mth},1)")
    db.cell(row=r, column=9, value=f'=SUMPRODUCT((YEAR({WL("A")})={YEARC})*(MONTH({WL("A")})={mth})*N(+{WL("F")}))')
    db.cell(row=r, column=10, value=f'=SUMPRODUCT((YEAR({WL("A")})={YEARC})*(MONTH({WL("A")})={mth})*({WL("B")}<>""))')
grid(db, 13, 24, 8, 10, fmt={8: "mmm", 9: USD, 10: "0"})
db.cell(row=22, column=1, value="By category").font = font(CJ, size=13, bold=True, color=DARK)
header_row(db, 23, ["Category", "Items", "Expired / use soon", "To restock", "Value"])
for i in range(LN):
    r = 24 + i
    db.cell(row=r, column=1, value=f'=IF(INDEX({CAT},{i+1})="","",INDEX({CAT},{i+1}))')
    db.cell(row=r, column=2, value=f'=IF(A{r}="","",COUNTIFS({I("C")},A{r},{I("A")},"<>"))')
    db.cell(row=r, column=3, value=f'=IF(A{r}="","",COUNTIFS({I("C")},A{r},{I("K")},"Expired")+COUNTIFS({I("C")},A{r},{I("K")},"Use soon"))')
    db.cell(row=r, column=4, value=f'=IF(A{r}="","",COUNTIFS({I("C")},A{r},{I("L")},"Restock"))')
    db.cell(row=r, column=5, value=f'=IF(A{r}="","",SUMIFS({I("N")},{I("C")},A{r}))')
grid(db, 24, 23 + LN, 1, 5, fmt={5: USD})
ch = BarChart(); ch.title = "Food waste by month ($)"; ch.height = 7; ch.width = 14
ch.add_data(Reference(db, min_col=9, min_row=12, max_row=24), titles_from_data=True)
ch.set_categories(Reference(db, min_col=8, min_row=13, max_row=24)); ch.legend = None
db.add_chart(ch, "H27")
widths(db, {"A": 22, "B": 14, "C": 14, "D": 14, "E": 16, "F": 16, "G": 3, "H": 11, "I": 12, "J": 9})
landscape(db)

wb.active = 1
if os.environ.get('PREVIEW'):
    for k, v in {'Dashboard': 'A1:J24', 'Inventory': 'A1:O12', 'Shopping List': 'A1:L12', 'Use It Up': 'A1:I10',
                 'Waste Log': 'A1:H10', 'Settings': 'A1:D24', 'How to Use': 'A1:A28'}.items(): wb[k].print_area = v
wb.save(OUT)
print("saved", OUT)
