"""Garden Planner & Seed Starting Calendar (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter as L
from common import *

OUT = sys.argv[1]
D = dt.date
NCROP, NSEED, NLOG = 60, 100, 1000
wb = Workbook()
hw = wb.active; hw.title = "How to Use"
howto(hw, "Garden Planner & Seed Starting Calendar – How to Use", [
    "## What this file does",
    "Plan your vegetable / flower garden from your own frost dates: get indoor seed-starting dates, planting-out dates and estimated first-harvest dates for every crop, a 12-month planting calendar, a seed inventory with reorder flags, and a harvest log with totals per crop.",
    "Light-yellow cells are for your input. White cells contain formulas – please don't type over them.",
    "## 1. Settings",
    "Enter your average last spring frost date and first fall frost date. Look these up for your own location (local extension service, gardening association or a frost-date lookup by ZIP / postcode). All dates in the planner are calculated from these two dates.",
    "Also set the seed age (in years) after which a packet is flagged for a germination test, and the year shown on the Planting Calendar.",
    "## 2. Crops & Dates",
    "One row per crop / variety. Choose a method: Start indoors, Direct sow or Buy transplants.",
    "Weeks before last frost to start indoors – only used for 'Start indoors'. Example: 6 means start seeds 6 weeks before your last frost date.",
    "Weeks from last frost to plant out / sow – 0 = on the last frost date, 2 = two weeks after, -4 = four weeks before (for cold-hardy crops).",
    "Days to maturity – from planting out / sowing to first harvest. Copy it from your seed packet.",
    "The example timings in the sample rows are typical starting points only – always follow your seed packet and local conditions.",
    "The sheet calculates the indoor start date, plant-out / sow date, estimated first harvest, the next step with days to go, and warns when the estimated harvest falls after your first fall frost.",
    "## 3. Planting Calendar",
    "A 12-month view of every crop for the year in Settings: S = start indoors, P = plant out / sow, H = first harvest (estimated). Rows follow the Crops & Dates sheet automatically.",
    "## 4. Seed Inventory",
    "List the seed packets you have, the year packed, quantity and the level at which you want to reorder. Status shows Reorder when you are low, and 'Test germination' when a packet is older than the age set in Settings.",
    "## 5. Harvest Log & Harvest Summary",
    "Log each harvest: date, crop (drop-down from Crops & Dates), amount and unit. Harvest Summary totals each crop by unit (lb, kg, oz, g, count, bunch) and shows the number of harvests and the last harvest date.",
    "## Tips",
    "Sample data is for demonstration – select the yellow cells and press Delete to clear them. Don't delete whole rows, or formulas may break.",
    "Capacity: 60 crops, 100 seed packets, 1,000 harvest entries.",
    "Works in Microsoft Excel 2010+ (Windows/Mac), Excel for the web, Google Sheets and LibreOffice Calc.",
    "Made by Corn_Can. For personal use – please don't resell or share the file.",
])

st = wb.create_sheet("Settings")
title(st, "Settings", "Your frost dates drive every date in this planner.")
rows = [("Garden name", "Backyard Garden", None), ("Average last spring frost date", D(2027, 4, 20), "mmm d, yyyy"),
        ("Average first fall frost date", D(2027, 10, 15), "mmm d, yyyy"),
        ("Flag seed packets older than (years)", 3, None), ("Planting Calendar year", "=YEAR(B5)", "0")]
for i, (k, v, f) in enumerate(rows):
    a = st.cell(4 + i, 1, k); a.font = font(bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = st.cell(4 + i, 2, v); b.fill = INPUT_FILL; b.border = BORDER
    if f: b.number_format = f
st["A10"] = "Growing season (days between frost dates)"; st["A10"].font = font(bold=True); st["A10"].fill = CORN_FILL
st["B10"] = '=IF(AND(ISNUMBER(B5),ISNUMBER(B6)),B6-B5,"")'; st["B10"].font = font(bold=True)
st["A12"] = "Frost dates vary by location and year – check a local source. Planting Calendar year defaults to the year of your last frost date; you may type a different year."
st["A12"].font = font(size=9, italic=True, color="6B7280")
widths(st, {"A": 44, "B": 20})
LF, FF, AGE, YR = "Settings!$B$5", "Settings!$B$6", "Settings!$B$7", "Settings!$B$8"

cr = wb.create_sheet("Crops & Dates")
title(cr, "Crops & Dates", "Enter timings from your seed packets – dates calculate from your frost dates.")
header_row(cr, 4, ["Crop", "Variety", "Method", "Weeks Before Last Frost to Start Indoors",
                   "Weeks From Last Frost to Plant Out / Sow", "Days to Maturity", "Bed / Location",
                   "Start Indoors", "Plant Out / Sow", "Est. First Harvest", "Next Step", "Days To Go", "Frost Check"])
cr.row_dimensions[4].height = 58
sample = [("Tomato", "Cherry", "Start indoors", 6, 2, 65, "Bed 1"),
          ("Pepper", "Sweet bell", "Start indoors", 8, 2, 75, "Bed 1"),
          ("Lettuce", "Butterhead", "Direct sow", None, -2, 50, "Bed 2"),
          ("Carrot", "Nantes", "Direct sow", None, -2, 70, "Bed 2"),
          ("Zucchini", "Green", "Buy transplants", None, 2, 50, "Bed 3"),
          ("Basil", "Genovese", "Start indoors", 6, 2, 60, "Pots")]
for i in range(NCROP):
    r = 5 + i
    v = sample[i] if i < len(sample) else (None,) * 7
    for j, x in enumerate(v):
        c = cr.cell(r, j + 1, x); c.fill = INPUT_FILL; c.border = BORDER
    f = {8: f'=IF(AND(C{r}="Start indoors",ISNUMBER(D{r}),ISNUMBER({LF})),{LF}-7*D{r},"")',
         9: f'=IF(AND(A{r}<>"",ISNUMBER(E{r}),ISNUMBER({LF})),{LF}+7*E{r},"")',
         10: f'=IF(AND(ISNUMBER(I{r}),ISNUMBER(F{r})),I{r}+F{r},"")',
         11: f'=IF(A{r}="","",IF(AND(ISNUMBER(H{r}),TODAY()<H{r}),"Start indoors",IF(AND(ISNUMBER(I{r}),TODAY()<I{r}),IF(C{r}="Direct sow","Sow outdoors","Plant out"),IF(AND(ISNUMBER(J{r}),TODAY()<J{r}),"Growing","Harvest / done"))))',
         12: f'=IF(A{r}="","",IF(K{r}="Start indoors",H{r}-TODAY(),IF(OR(K{r}="Plant out",K{r}="Sow outdoors"),I{r}-TODAY(),IF(K{r}="Growing",J{r}-TODAY(),""))))',
         13: f'=IF(NOT(ISNUMBER(J{r})),"",IF(AND(ISNUMBER({FF}),J{r}>{FF}),"Harvest after fall frost","OK"))'}
    for col, fx in f.items():
        c = cr.cell(r, col, fx); c.border = BORDER
        if col in (8, 9, 10): c.number_format = "mmm d, yyyy"
R0, RL = 5, 4 + NCROP
dv = DataValidation(type="list", formula1='"Start indoors,Direct sow,Buy transplants"', allow_blank=True); cr.add_data_validation(dv); dv.add(f"C{R0}:C{RL}")
dv = DataValidation(type="decimal", operator="between", formula1="-20", formula2="30", allow_blank=True); cr.add_data_validation(dv); dv.add(f"D{R0}:E{RL}")
cr.conditional_formatting.add(f"M{R0}:M{RL}", FormulaRule(formula=[f'M{R0}="Harvest after fall frost"'], fill=RED_FILL))
cr.conditional_formatting.add(f"K{R0}:L{RL}", FormulaRule(formula=[f'AND(ISNUMBER($L{R0}),$L{R0}<=14)'], fill=AMBER_FILL))
widths(cr, {"A": 14, "B": 14, "C": 16, "D": 14, "E": 14, "F": 11, "G": 12, "H": 14, "I": 14, "J": 14, "K": 15, "L": 9, "M": 22})
cr.freeze_panes = "B5"; landscape(cr)

pc = wb.create_sheet("Planting Calendar")
title(pc, "Planting Calendar", "S = start indoors   P = plant out / sow   H = first harvest (est.)")
pc["A3"] = '="Year: "&Settings!B8'; pc["A3"].font = font(bold=True)
months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
header_row(pc, 4, ["Crop", "Variety"] + months)
for i in range(NCROP):
    r = 5 + i
    pc.cell(r, 1, f"=IF('Crops & Dates'!A{r}=\"\",\"\",'Crops & Dates'!A{r})").border = BORDER
    pc.cell(r, 2, f"=IF('Crops & Dates'!B{r}=\"\",\"\",'Crops & Dates'!B{r})").border = BORDER
    for m in range(12):
        def hit(col, letter):
            ref = f"'Crops & Dates'!${col}{r}"
            return f'IF(AND(ISNUMBER({ref}),MONTH(N({ref}))={m+1},YEAR(N({ref}))={YR}),"{letter} ","")'
        c = pc.cell(r, 3 + m, f'=TRIM({hit("H","S")}&{hit("I","P")}&{hit("J","H")})')
        c.border = BORDER; c.alignment = Alignment(horizontal="center")
rng = f"C5:N{RL}"
pc.conditional_formatting.add(rng, FormulaRule(formula=['ISNUMBER(SEARCH("H",C5))'], fill=GREEN_FILL))
pc.conditional_formatting.add(rng, FormulaRule(formula=['ISNUMBER(SEARCH("P",C5))'], fill=AMBER_FILL))
pc.conditional_formatting.add(rng, FormulaRule(formula=['ISNUMBER(SEARCH("S",C5))'], fill=BLUE_FILL))
widths(pc, {"A": 14, "B": 14, **{L(3 + m): 7 for m in range(12)}})
pc.freeze_panes = "C5"; landscape(pc)

si = wb.create_sheet("Seed Inventory")
title(si, "Seed Inventory", "Know what you have before you buy more.")
header_row(si, 4, ["Seed", "Variety", "Source", "Year Packed", "Quantity", "Unit", "Reorder At", "Status", "Notes"])
seeds = [("Tomato", "Cherry", "Local nursery", 2026, 2, "packet", 1, "Save best fruit for seed"),
         ("Lettuce", "Butterhead", "Seed swap", 2022, 2, "packet", 1, None),
         ("Carrot", "Nantes", "Online shop", 2026, 3, "packet", 1, None),
         ("Basil", "Genovese", "Garden center", 2025, 0, "packet", 1, "Buy before March")]
for i in range(NSEED):
    r = 5 + i
    v = seeds[i] if i < len(seeds) else (None,) * 8
    for j, x in enumerate(v):
        col = j + 1 if j < 7 else 9
        c = si.cell(r, col, x); c.fill = INPUT_FILL; c.border = BORDER
    c = si.cell(r, 8, f'=IF(A{r}="","",IF(AND(ISNUMBER(G{r}),N(E{r})<=G{r}),"Reorder",IF(AND(ISNUMBER(D{r}),YEAR(TODAY())-D{r}>{AGE}),"Test germination","OK")))')
    c.border = BORDER
dv = DataValidation(type="list", formula1='"packet,seeds,grams,ounces,bulbs"', allow_blank=True); si.add_data_validation(dv); dv.add(f"F5:F{4+NSEED}")
si.conditional_formatting.add(f"H5:H{4+NSEED}", FormulaRule(formula=['H5="Reorder"'], fill=RED_FILL))
si.conditional_formatting.add(f"H5:H{4+NSEED}", FormulaRule(formula=['H5="Test germination"'], fill=AMBER_FILL))
si.conditional_formatting.add(f"H5:H{4+NSEED}", FormulaRule(formula=['H5="OK"'], fill=GREEN_FILL))
widths(si, {"A": 14, "B": 14, "C": 16, "D": 12, "E": 10, "F": 10, "G": 11, "H": 17, "I": 28})
si.freeze_panes = "A5"; landscape(si)

hl = wb.create_sheet("Harvest Log")
title(hl, "Harvest Log", "One row per harvest.")
header_row(hl, 4, ["Date", "Crop", "Amount", "Unit", "Notes"])
logs = [(D(2027, 6, 18), "Lettuce", 2, "count", "First heads"), (D(2027, 7, 2), "Zucchini", 1.5, "lb", None),
        (D(2027, 7, 10), "Tomato", 0.8, "lb", "First ripe cherries"), (D(2027, 7, 17), "Tomato", 1.6, "lb", None),
        (D(2027, 7, 20), "Basil", 2, "bunch", "Pesto")]
for i in range(NLOG):
    r = 5 + i
    v = logs[i] if i < len(logs) else (None,) * 5
    for j, x in enumerate(v):
        c = hl.cell(r, j + 1, x); c.fill = INPUT_FILL; c.border = BORDER
    hl.cell(r, 1).number_format = "mmm d, yyyy"
LR = 4 + NLOG
dv = DataValidation(type="list", formula1=f"'Crops & Dates'!$A$5:$A${RL}", allow_blank=True); hl.add_data_validation(dv); dv.add(f"B5:B{LR}")
UNITS = ["lb", "kg", "oz", "g", "count", "bunch"]
dv = DataValidation(type="list", formula1='"' + ",".join(UNITS) + '"', allow_blank=True); hl.add_data_validation(dv); dv.add(f"D5:D{LR}")
widths(hl, {"A": 14, "B": 16, "C": 10, "D": 10, "E": 30})
hl.freeze_panes = "A5"

hs = wb.create_sheet("Harvest Summary")
title(hs, "Harvest Summary", "Totals per crop from the Harvest Log.")
header_row(hs, 4, ["Crop", "Harvests"] + [f"Total ({u})" for u in UNITS] + ["Last Harvest"])
HL = lambda c: f"'Harvest Log'!${c}$5:${c}${LR}"
for i in range(NCROP):
    r = 5 + i
    hs.cell(r, 1, f"=IF('Crops & Dates'!A{r}=\"\",\"\",'Crops & Dates'!A{r})")
    hs.cell(r, 2, f'=IF(A{r}="","",COUNTIF({HL("B")},A{r}))')
    for k, u in enumerate(UNITS):
        c = hs.cell(r, 3 + k, f'=IF(A{r}="","",SUMIFS({HL("C")},{HL("B")},A{r},{HL("D")},"{u}"))'); c.number_format = '0.##;-0.##;"–"'
    c = hs.cell(r, 9, f'=IF(OR(A{r}="",N(B{r})=0),"",SUMPRODUCT(MAX(({HL("B")}=A{r})*{HL("A")})))'); c.number_format = "mmm d, yyyy"
    for col in range(1, 10):
        hs.cell(r, col).border = BORDER
widths(hs, {"A": 16, "B": 10, **{L(3 + k): 11 for k in range(6)}, "I": 14})
hs["A3"] = "If the same crop is listed twice in Crops & Dates (e.g. two varieties), its harvests are counted on each row."
hs["A3"].font = font(size=9, italic=True, color="6B7280")
hs.freeze_panes = "A5"; landscape(hs)

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
wb.active = 0
wb.save(OUT)
