"""Home Inventory for Insurance Excel template (English)."""
import sys, os, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, PatternFill
from common import *

OUT = sys.argv[1]
D = dt.date
NI = 500
USD = '"$"#,##0'
USD2 = '"$"#,##0.00'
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
db = wb.create_sheet("Dashboard"); inv = wb.create_sheet("Inventory"); rc = wb.create_sheet("Room Checklist")
po = wb.create_sheet("Policy & Coverage"); st = wb.create_sheet("Settings")

howto(hw, "Home Inventory for Insurance - How to Use", [
    "## What's inside (6 sheets)",
    "How to Use: this page.",
    "Dashboard: number of items, total purchase cost, total replacement value, items missing a receipt or photo, warranties expiring soon, your personal-property coverage vs. what you own, plus tables by room and by category and a value-by-room chart.",
    "Inventory: one row per item (500 rows). Enter the room, category, brand / model, serial number, purchase date and price, quantity and what it would cost to replace today. The sheet works out the total value, the item's age, the warranty status and a 'Missing proof' flag.",
    "Room Checklist: one row per room. Tick when you've taken photos and a video walk-through; the item count and value fill in automatically from the Inventory sheet.",
    "Policy & Coverage: write down your insurer, policy number, renewal date, deductible and personal-property limit, plus any special limits on your policy (for example jewelry or electronics). The sheet compares them with the values on your inventory.",
    "Settings: your lists of rooms and categories, and how many days ahead to warn about warranties ending. Edit them and the drop-downs update.",
    "## Quick start",
    "1. Delete the sample rows (select the yellow cells and press Delete). Don't delete whole rows or columns - the formulas live there.",
    "2. On Settings, edit the room list to match your home (e.g. add 'Basement' or 'Home office').",
    "3. Go room by room. Take wide photos of each wall and a short video, then list the items worth more than you'd want to lose: electronics, furniture, appliances, jewelry, tools, sports gear, collections.",
    "4. Write the file name or folder of each photo and receipt in the 'Photo / receipt location' column (e.g. 'Cloud > Home Inventory > Kitchen'). Then tick Receipt? and Photo?.",
    "5. Fill in the Policy & Coverage sheet from your policy documents.",
    "6. Update it when you buy something big, and review it once a year (a good moment is your policy renewal).",
    "## How the numbers work",
    "Total value = quantity x replacement cost. If you leave replacement cost empty, the purchase price is used instead.",
    "Age (years) = today - purchase date. Warranty status: Active, Ends soon (within the days set on Settings), Expired, or blank if no date.",
    "Missing proof shows 'Receipt', 'Photo' or 'Both' when that box isn't ticked, so you know what still needs documenting.",
    "Coverage check on Policy & Coverage: your personal-property limit minus the total replacement value on your inventory. A negative number means your listed items are worth more than that limit. Special-limit rows compare each limit you enter with the value of the category you pick.",
    "## Good to know",
    "Keep a copy of this file somewhere other than your home (cloud storage or emailed to yourself) so it survives a fire or flood.",
    "This is an organizing tool, not insurance advice. How claims are valued (replacement cost vs. actual cash value), limits and deductibles depend on your own policy - check it or ask your insurer or agent.",
    "Serial numbers are useful if items are stolen. Don't store passwords or account numbers in this file.",
    "## Works with",
    "Microsoft Excel 2010 or later (Windows and Mac), Excel for the web, Google Sheets (File > Import) and LibreOffice Calc. No macros. Currency cells use $ but you can change the number format to any currency.",
    "Made by Corn_Can. For personal use; please don't resell or share the file.",
])

# ---------- Settings
title(st, "Settings", "Yellow = your input. Edit the lists; drop-downs update automatically.")
st["A4"] = "Warn when warranty ends within (days)"; st["B4"] = 60
st["A4"].font = font(CJ, size=11, bold=True); st["B4"].fill = INPUT_FILL
st["A4"].border = st["B4"].border = BORDER
lists = {
    "Rooms": ["Living room", "Kitchen", "Dining room", "Primary bedroom", "Bedroom 2", "Bedroom 3", "Bathroom",
              "Home office", "Laundry", "Garage", "Basement / attic", "Outdoor / patio", "Storage unit"],
    "Categories": ["Electronics", "Computers & phones", "Appliances", "Furniture", "Jewelry & watches",
                   "Clothing & shoes", "Art & decor", "Kitchenware", "Tools & equipment", "Sports & outdoor",
                   "Musical instruments", "Collectibles", "Books & media", "Kids & baby", "Bikes & mobility", "Other"],
}
LN = 25
for k, (name, vals) in enumerate(lists.items()):
    col = 1 + k
    header_row(st, 7, [name], start_col=col)
    for i, v in enumerate(vals): st.cell(row=8 + i, column=col, value=v)
    for r in range(8, 8 + LN):
        c = st.cell(row=r, column=col); c.fill = INPUT_FILL; c.border = BORDER; c.font = font(CJ, size=10)
widths(st, {"A": 36, "B": 26})
landscape(st)
WARN = "Settings!$B$4"
ROOM, CAT = "Settings!$A$8:$A$32", "Settings!$B$8:$B$32"

# ---------- Inventory
title(inv, "Inventory", "One row per item. Yellow = input; white = automatic.")
inv["A3"] = "Orange = warranty ends soon. Red text in 'Missing proof' = still need a receipt or photo."
inv["A3"].font = font(CJ, size=9, italic=True, color="6B7280")
heads = ["Item", "Room", "Category", "Brand / model", "Serial number", "Purchased", "Purchase price",
         "Qty", "Replacement cost (each)", "Total value", "Age (yrs)", "Warranty ends", "Warranty status",
         "Receipt?", "Photo?", "Missing proof", "Photo / receipt location", "Notes", "Purchase total"]
header_row(inv, 4, heads)
ex = [("65\" TV", "Living room", "Electronics", "65-inch 4K smart TV", "SN-0000001", D(2024, 11, 29), 899, 1, 950, D(2026, 11, 29), "✓", "✓", "Cloud > Home Inv > Living", "Wall mounted"),
      ("Sofa, 3-seat", "Living room", "Furniture", "Gray fabric", "", D(2022, 5, 14), 1450, 1, 1600, None, "✓", "✓", "Cloud > Home Inv > Living", ""),
      ("Refrigerator", "Kitchen", "Appliances", "French door 26 cu ft", "SN-0000002", D(2023, 8, 2), 1899, 1, 2100, D(2027, 1, 20), "✓", "", "Email: 'fridge receipt'", "Extended warranty"),
      ("Laptop", "Home office", "Computers & phones", "14\" laptop", "SN-0000003", D(2025, 3, 10), 1299, 1, 1299, D(2027, 3, 10), "", "✓", "Cloud > Home Inv > Office", ""),
      ("Engagement ring", "Primary bedroom", "Jewelry & watches", "1 ct, appraisal 2023", "", D(2019, 6, 1), 4200, 1, 5200, None, "✓", "✓", "Safe deposit + cloud", "Appraisal on file"),
      ("Road bike", "Garage", "Bikes & mobility", "Aluminum road bike", "WTU000000", D(2021, 4, 18), 1100, 1, 1250, None, "", "", "", "Frame number = serial")]
cols = [1, 2, 3, 4, 5, 6, 7, 8, 9, 12, 14, 15, 17, 18]
for i, e in enumerate(ex):
    for j, col in enumerate(cols):
        if e[j] not in (None, ""): inv.cell(row=5 + i, column=col, value=e[j])
for r in range(5, 5 + NI):
    inv.cell(row=r, column=10, value=f'=IF(A{r}="","",IF(H{r}="",1,H{r})*IF(I{r}="",N(G{r}),I{r}))')
    inv.cell(row=r, column=11, value=f'=IF(OR(A{r}="",F{r}=""),"",ROUND((TODAY()-F{r})/365.25,1))')
    inv.cell(row=r, column=13, value=f'=IF(OR(A{r}="",L{r}=""),"",IF(L{r}<TODAY(),"Expired",IF(L{r}-TODAY()<={WARN},"Ends soon","Active")))')
    inv.cell(row=r, column=19, value=f'=IF(A{r}="","",IF(H{r}="",1,H{r})*N(G{r}))')
    inv.cell(row=r, column=16, value=f'=IF(A{r}="","",IF(AND(N{r}="",O{r}=""),"Both",IF(N{r}="","Receipt",IF(O{r}="","Photo",""))))')
grid(inv, 5, 4 + NI, 1, 19, input_cols=(1, 2, 3, 4, 5, 6, 7, 8, 9, 12, 14, 15, 17, 18),
     fmt={6: "mmm d, yyyy", 7: USD2, 9: USD2, 10: USD2, 11: "0.0", 12: "mmm d, yyyy", 19: USD2})
for col in ("B", "C"):
    pass
dv_list(inv, f"={ROOM}", f"B5:B{4+NI}"); dv_list(inv, f"={CAT}", f"C5:C{4+NI}")
dv_list(inv, '"✓"', f"N5:O{4+NI}")
rng = f"A5:R{4+NI}"
inv.conditional_formatting.add(f"M5:M{4+NI}", FormulaRule(formula=['$M5="Ends soon"'], fill=AMBER_FILL))
inv.conditional_formatting.add(f"M5:M{4+NI}", FormulaRule(formula=['$M5="Expired"'], fill=GREY_FILL))
inv.conditional_formatting.add(f"P5:P{4+NI}", FormulaRule(formula=['$P5<>""'], fill=RED_FILL))
inv.freeze_panes = "B5"; inv.auto_filter.ref = f"A4:R{4+NI}"
widths(inv, {"A": 22, "B": 15, "C": 17, "D": 20, "E": 14, "F": 13, "G": 11, "H": 6, "I": 12, "J": 12, "K": 7,
             "L": 13, "M": 11, "N": 8, "O": 8, "P": 10, "Q": 24, "R": 20, "S": 12})
landscape(inv); inv.print_title_rows = "4:4"
I = lambda c: f"Inventory!${c}$5:${c}${4+NI}"

# ---------- Room Checklist
title(rc, "Room Checklist", "Work through one room at a time. Counts and values fill in from the Inventory sheet.")
header_row(rc, 4, ["Room", "Photos taken", "Video walk-through", "Items listed", "Total value", "Missing proof", "Last reviewed", "Notes"])
for i in range(LN):
    r = 5 + i
    rc.cell(row=r, column=1, value=f'=IF(INDEX({ROOM},{i+1})="","",INDEX({ROOM},{i+1}))')
    rc.cell(row=r, column=4, value=f'=IF(A{r}="","",COUNTIFS({I("B")},A{r},{I("A")},"<>"))')
    rc.cell(row=r, column=5, value=f'=IF(A{r}="","",SUMIFS({I("J")},{I("B")},A{r}))')
    rc.cell(row=r, column=6, value=f'=IF(A{r}="","",COUNTIFS({I("B")},A{r},{I("P")},"?*"))')
grid(rc, 5, 4 + LN, 1, 8, input_cols=(2, 3, 7, 8), fmt={5: USD, 7: "mmm d, yyyy"})
dv_list(rc, '"✓"', f"B5:C{4+LN}")
for (r, v) in [(5, ("✓", "✓", D(2026, 12, 6))), (6, ("✓", "", D(2026, 12, 6))), (12, ("✓", "✓", D(2026, 12, 7)))]:
    rc.cell(row=r, column=2, value=v[0] or None); rc.cell(row=r, column=3, value=v[1] or None); rc.cell(row=r, column=7, value=v[2])
rc.conditional_formatting.add(f"A5:H{4+LN}", FormulaRule(formula=['AND($A5<>"",$B5="✓",$C5="✓",$F5=0)'], fill=GREEN_FILL))
rc.conditional_formatting.add(f"F5:F{4+LN}", FormulaRule(formula=['AND(ISNUMBER(F5),F5>0)'], fill=RED_FILL))
rc["J4"] = "Green row = photos + video done and nothing missing proof."
rc["J4"].font = font(CJ, size=9, italic=True, color="6B7280")
widths(rc, {"A": 20, "B": 12, "C": 14, "D": 11, "E": 13, "F": 12, "G": 14, "H": 28})
landscape(rc)

# ---------- Policy & Coverage
title(po, "Policy & Coverage", "Copy these from your policy documents. Yellow = input.")
info = [("Insurer", "Example Mutual Insurance"), ("Policy type", "Homeowners (HO-3)"), ("Policy number", "XX-0000000"),
        ("Agent / phone", "Jane Doe, (555) 010-0000"), ("Claims phone / website", "(555) 010-0001"),
        ("Policy renewal date", D(2027, 4, 1)), ("Annual premium", 1680), ("Deductible", 1000),
        ("Personal property (contents) limit", 15000), ("Contents valued at (per policy)", "Replacement cost")]
header_row(po, 4, ["Item", "Your policy"])
for i, (k, v) in enumerate(info):
    r = 5 + i
    po.cell(row=r, column=1, value=k); po.cell(row=r, column=2, value=v)
grid(po, 5, 14, 1, 2, input_cols=(2,))
for r in range(5, 15): po.cell(row=r, column=1).font = font(CJ, size=10, bold=True)
po["B10"].number_format = "mmm d, yyyy"; po["B11"].number_format = USD; po["B12"].number_format = USD; po["B13"].number_format = USD
dv_list(po, '"Replacement cost,Actual cash value,Not sure - check policy"', "B14")
po["C10"] = '=IF(B10="","",IF(B10<TODAY(),"Renewal date passed - update it",B10-TODAY()&" days to renewal"))'
po["C10"].font = font(CJ, size=10, italic=True, color="6B7280")

po.cell(row=17, column=1, value="Coverage check").font = font(CJ, size=13, bold=True, color=DARK)
header_row(po, 18, ["Measure", "Amount"])
chk = [("Total replacement value on your inventory", f"=SUM({I('J')})"),
       ("Total purchase cost on your inventory", f"=SUM({I('S')})"),
       ("Personal property limit", "=N(B13)"),
       ("Limit minus inventory value", "=B21-B19"),
       ("Inventory value as % of limit", '=IF(B21=0,"",B19/B21)')]
for i, (k, v) in enumerate(chk):
    po.cell(row=19 + i, column=1, value=k); po.cell(row=19 + i, column=2, value=v)
grid(po, 19, 23, 1, 2, fmt={2: USD})
po["B23"].number_format = "0%"
po["C22"] = '=IF(B21=0,"Enter your limit in B13",IF(B22<0,"Listed items exceed this limit - review with your insurer","Within the limit you entered"))'
po["C22"].font = font(CJ, size=10, bold=True, color=DARK)
po.conditional_formatting.add("B22", FormulaRule(formula=['B22<0'], fill=RED_FILL))
po.conditional_formatting.add("B22", FormulaRule(formula=['B22>=0'], fill=GREEN_FILL))

po.cell(row=26, column=1, value="Special limits (sub-limits) on your policy").font = font(CJ, size=13, bold=True, color=DARK)
po["A27"] = "Many policies cap certain categories (e.g. jewelry, cash, firearms, collectibles). Type the limits from YOUR policy; pick the matching category."
po["A27"].font = font(CJ, size=9, italic=True, color="6B7280")
header_row(po, 28, ["Category (from your list)", "Limit on your policy", "Value on your inventory", "Over / under", "Status"])
sl = [("Jewelry & watches", 1500), ("Collectibles", 2500)]
for i in range(8):
    r = 29 + i
    if i < len(sl):
        po.cell(row=r, column=1, value=sl[i][0]); po.cell(row=r, column=2, value=sl[i][1])
    po.cell(row=r, column=3, value=f'=IF(A{r}="","",SUMIFS({I("J")},{I("C")},A{r}))')
    po.cell(row=r, column=4, value=f'=IF(OR(A{r}="",B{r}=""),"",B{r}-C{r})')
    po.cell(row=r, column=5, value=f'=IF(D{r}="","",IF(D{r}<0,"Over limit","OK"))')
grid(po, 29, 36, 1, 5, input_cols=(1, 2), fmt={2: USD, 3: USD, 4: USD})
dv_list(po, f"={CAT}", "A29:A36")
po.conditional_formatting.add("E29:E36", FormulaRule(formula=['E29="Over limit"'], fill=RED_FILL))
po.conditional_formatting.add("E29:E36", FormulaRule(formula=['E29="OK"'], fill=GREEN_FILL))
po["A38"] = "Organizing tool only - not insurance advice. Coverage terms vary; confirm with your policy or insurer."
po["A38"].font = font(CJ, size=9, italic=True, color="6B7280")
widths(po, {"A": 40, "B": 26, "C": 24, "D": 16, "E": 12})
landscape(po)

# ---------- Dashboard
title(db, "Home Inventory Dashboard")
db["A2"] = '="Updated "&TEXT(TODAY(),"mmm d, yyyy")'
db["A2"].font = font(CJ, size=11, italic=True, color="6B7280")
kpi(db, 4, 1, "Items listed", f'=SUMPRODUCT(--({I("A")}<>""))')
kpi(db, 4, 2, "Replacement value", f'=SUM({I("J")})', USD)
kpi(db, 4, 3, "Purchase cost", "='Policy & Coverage'!B20", USD)
kpi(db, 4, 4, "Missing receipt or photo", f'=COUNTIF({I("P")},"?*")')
kpi(db, 4, 5, "Warranties ending soon", f'=COUNTIF({I("M")},"Ends soon")')
kpi(db, 4, 6, "Rooms fully documented", f"=COUNTIFS('Room Checklist'!$B$5:$B$29,\"✓\",'Room Checklist'!$C$5:$C$29,\"✓\")")
kpi(db, 7, 1, "Contents limit", "='Policy & Coverage'!B21", USD)
kpi(db, 7, 2, "Limit minus value", "='Policy & Coverage'!B22", USD)
kpi(db, 7, 3, "Active warranties", f'=COUNTIF({I("M")},"Active")+COUNTIF({I("M")},"Ends soon")')
kpi(db, 7, 4, "Policy renewal", "=IF('Policy & Coverage'!B10=\"\",\"-\",'Policy & Coverage'!B10)", "mmm d, yyyy")
db.conditional_formatting.add("B8", FormulaRule(formula=['B8<0'], fill=RED_FILL))
db.cell(row=10, column=1, value="By room").font = font(CJ, size=13, bold=True, color=DARK)
header_row(db, 11, ["Room", "Items", "Value", "Missing proof"])
for i in range(LN):
    r = 12 + i
    db.cell(row=r, column=1, value=f'=IF(INDEX({ROOM},{i+1})="","",INDEX({ROOM},{i+1}))')
    db.cell(row=r, column=2, value=f'=IF(A{r}="","",COUNTIFS({I("B")},A{r},{I("A")},"<>"))')
    db.cell(row=r, column=3, value=f'=IF(A{r}="","",SUMIFS({I("J")},{I("B")},A{r}))')
    db.cell(row=r, column=4, value=f'=IF(A{r}="","",COUNTIFS({I("B")},A{r},{I("P")},"?*"))')
grid(db, 12, 11 + LN, 1, 4, fmt={3: USD})
db.conditional_formatting.add(f"D12:D{11+LN}", FormulaRule(formula=['AND(ISNUMBER(D12),D12>0)'], fill=RED_FILL))
db.cell(row=10, column=6, value="By category").font = font(CJ, size=13, bold=True, color=DARK)
header_row(db, 11, ["Category", "Items", "Value", "Share"], start_col=6)
for i in range(LN):
    r = 12 + i
    db.cell(row=r, column=6, value=f'=IF(INDEX({CAT},{i+1})="","",INDEX({CAT},{i+1}))')
    db.cell(row=r, column=7, value=f'=IF(F{r}="","",COUNTIFS({I("C")},F{r},{I("A")},"<>"))')
    db.cell(row=r, column=8, value=f'=IF(F{r}="","",SUMIFS({I("J")},{I("C")},F{r}))')
    db.cell(row=r, column=9, value=f'=IF(OR(F{r}="",$B$5=0),"",H{r}/$B$5)')
grid(db, 12, 11 + LN, 6, 9, fmt={8: USD, 9: "0%"})
ch = BarChart(); ch.type = "bar"; ch.title = "Replacement value by room ($)"; ch.height = 9; ch.width = 15
ch.add_data(Reference(db, min_col=3, min_row=11, max_row=24), titles_from_data=True)
ch.set_categories(Reference(db, min_col=1, min_row=12, max_row=24)); ch.legend = None
db.add_chart(ch, "K4")
widths(db, {"A": 20, "B": 16, "C": 16, "D": 16, "E": 16, "F": 20, "G": 9, "H": 12, "I": 8, "J": 3})
landscape(db)

wb.active = 1
if os.environ.get('PREVIEW'):
    for k, v in {'Dashboard': 'A1:I26', 'Inventory': 'A1:R12', 'Room Checklist': 'A1:H18', 'Policy & Coverage': 'A1:E38',
                 'Settings': 'A1:B30', 'How to Use': 'A1:A30'}.items(): wb[k].print_area = v
wb.save(OUT)
print("saved", OUT)
