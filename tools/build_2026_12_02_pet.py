"""Pet Care Tracker (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from common import *

OUT = sys.argv[1]
D = dt.date
NPET, NC, NV, NE, NW = 8, 120, 300, 800, 400
wb = Workbook()
hw = wb.active; hw.title = "How to Use"
howto(hw, "Pet Care Tracker – How to Use", [
    "## What this file does",
    "Keeps your pets' key info, recurring care reminders, vet visits, weight checks and pet spending in one spreadsheet – for one pet or a whole household (up to 8 pets).",
    "Light-yellow cells are for your input. White cells contain formulas – please don't type over them.",
    "## 1. Settings",
    "Edit the Species, Care Type and Expense Category lists to suit you. Set the 'Due soon window' (default 14 days) and the weight unit you use (lb or kg).",
    "## 2. Pets",
    "One row per pet: name, species, breed, birthday (or best guess), sex, microchip number, vet clinic and phone, food and notes. Age calculates automatically. Pet names feed every drop-down in the file.",
    "## 3. Care Schedule",
    "One row per recurring care item – e.g. vaccine boosters, flea & tick treatment, deworming, grooming, nail trims, dental cleaning, annual check-up. Enter the date it was last done and how often it repeats (in days).",
    "Next Due, Days Left and Status calculate automatically: Overdue (red), Due Soon (amber), OK (green). When you complete an item, update 'Last Done'.",
    "Intervals are entirely up to you – use the schedule your veterinarian recommends. The sample rows are examples of how to fill the sheet, not care advice.",
    "## 4. Vet Visits",
    "Log each visit: date, pet, reason, clinic, cost, what was done and any follow-up date. Costs here feed the Dashboard automatically (you don't need to enter them again in Expenses).",
    "## 5. Expenses",
    "Log everything else you spend: food, treats, supplies, grooming, boarding, insurance, toys and more – by pet and category.",
    "## 6. Weight Log",
    "Record weight checks by date. 'Change' shows the difference from that pet's previous entry above it.",
    "## 7. Dashboard",
    "Enter a year in B3. See each pet's age, latest weight, number of overdue / due-soon care items and spending for the year; spending by category; and spending by month with a chart.",
    "## Tips",
    "Sample data is for demonstration – select the yellow cells and press Delete to clear them. Don't delete whole rows, or formulas may break.",
    "Capacity: 8 pets, 120 care items, 300 vet visits, 800 expenses, 400 weight entries.",
    "This is an organizer, not veterinary advice. Always follow your veterinarian's guidance.",
    "Works in Microsoft Excel 2010+ (Windows/Mac), Excel for the web, Google Sheets and LibreOffice Calc. Currency format is $; change the cell format if you use another currency.",
    "Made by Corn_Can. For personal use only – please don't resell or share the file.",
])

st = wb.create_sheet("Settings")
title(st, "Settings", "Edit the lists – drop-downs update automatically.")
header_row(st, 4, ["Species"]); header_row(st, 4, ["Care Type"], start_col=3); header_row(st, 4, ["Expense Category"], start_col=5)
header_row(st, 4, ["Option", "Value"], start_col=7)
sp = ["Dog", "Cat", "Rabbit", "Bird", "Fish", "Reptile", "Small pet", "Other"] + [""] * 4
ct = ["Vaccine", "Flea & Tick", "Deworming", "Heartworm", "Check-up", "Dental", "Grooming", "Nail Trim", "Bath", "Medication", "Other"] + [""] * 4
ec = ["Food", "Treats", "Supplies", "Grooming", "Medication", "Insurance", "Boarding / Sitter", "Training", "Toys", "Other"] + [""] * 5
for lst, col in ((sp, 1), (ct, 3), (ec, 5)):
    for i in range(15):
        c = st.cell(5 + i, col, lst[i] if i < len(lst) else None); c.fill = INPUT_FILL; c.border = BORDER
for i, (k, v) in enumerate([("Due soon window (days)", 14), ("Weight unit", "lb")]):
    a = st.cell(5 + i, 7, k); a.font = font(bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = st.cell(5 + i, 8, v); b.fill = INPUT_FILL; b.border = BORDER
dv = DataValidation(type="list", formula1='"lb,kg"'); st.add_data_validation(dv); dv.add("H6")
widths(st, {"A": 16, "B": 3, "C": 16, "D": 3, "E": 20, "F": 3, "G": 24, "H": 10})
SP, CT, EC = "Settings!$A$5:$A$19", "Settings!$C$5:$C$19", "Settings!$E$5:$E$19"
SOON = "Settings!$H$5"

pe = wb.create_sheet("Pets")
title(pe, "Pets", "One row per pet. Names here feed all drop-downs.")
header_row(pe, 4, ["Name", "Species", "Breed", "Birthday", "Age", "Sex", "Microchip #", "Vet Clinic", "Vet Phone", "Food / Diet", "Notes"])
pets = [("Biscuit", "Dog", "Beagle mix", D(2021, 5, 14), "Male", "000000000000001", "Maple Street Vet", "555-0100", "Dry food, 2 cups/day", "Loves squeaky toys"),
        ("Miso", "Cat", "Domestic shorthair", D(2019, 9, 1), "Female", "000000000000002", "Maple Street Vet", "555-0100", "Wet + dry mix", "Indoor only"),
        ("Clover", "Rabbit", "Holland Lop", D(2024, 3, 20), "Female", None, "Exotic Pet Clinic", "555-0199", "Hay, greens, pellets", None)]
for i in range(NPET):
    r = 5 + i
    v = pets[i] if i < len(pets) else (None,) * 10
    vals = [v[0], v[1], v[2], v[3], None, v[4], v[5], v[6], v[7], v[8], v[9]]
    for j, x in enumerate(vals):
        c = pe.cell(r, j + 1, x); c.border = BORDER
        if j != 4: c.fill = INPUT_FILL
    pe.cell(r, 4).number_format = "mmm d, yyyy"
    pe.cell(r, 5, f'=IF(ISNUMBER(D{r}),IF(DATEDIF(D{r},TODAY(),"y")>0,DATEDIF(D{r},TODAY(),"y")&" yr ","")&DATEDIF(D{r},TODAY(),"ym")&" mo","")')
    pe.cell(r, 7).number_format = "@"
dv = DataValidation(type="list", formula1=SP, allow_blank=True); pe.add_data_validation(dv); dv.add(f"B5:B{4+NPET}")
dv = DataValidation(type="list", formula1='"Male,Female,Unknown"', allow_blank=True); pe.add_data_validation(dv); dv.add(f"F5:F{4+NPET}")
widths(pe, {"A": 14, "B": 11, "C": 20, "D": 14, "E": 12, "F": 9, "G": 18, "H": 20, "I": 12, "J": 22, "K": 24})
pe.freeze_panes = "B5"; landscape(pe)
PETS = f"Pets!$A$5:$A${4+NPET}"

cs = wb.create_sheet("Care Schedule")
title(cs, "Care Schedule", "Recurring care items. Use the intervals your vet recommends – samples are examples only.")
header_row(cs, 4, ["Pet", "Care Type", "Details", "Last Done", "Repeat Every (days)", "Next Due", "Days Left", "Status", "Notes"])
T0 = D(2026, 12, 2)
care = [("Biscuit", "Vaccine", "Rabies booster", D(2024, 1, 10), 1095, "Ask vet to confirm"),
        ("Biscuit", "Flea & Tick", "Monthly chewable", D(2026, 11, 8), 30, None),
        ("Biscuit", "Grooming", "Bath & nail trim", D(2026, 10, 20), 42, None),
        ("Miso", "Check-up", "Annual wellness exam", D(2025, 12, 10), 365, None),
        ("Miso", "Dental", "Dental cleaning", D(2025, 6, 1), 365, None),
        ("Clover", "Nail Trim", "Nail trim", D(2026, 10, 1), 45, None)]
for i in range(NC):
    r = 5 + i
    v = care[i] if i < len(care) else (None,) * 6
    for j, col in enumerate((1, 2, 3, 4, 5, 9)):
        c = cs.cell(r, col, v[j]); c.fill = INPUT_FILL
    cs.cell(r, 6, f'=IF(AND(ISNUMBER(D{r}),ISNUMBER(E{r})),D{r}+E{r},"")')
    cs.cell(r, 7, f'=IF(ISNUMBER(F{r}),F{r}-TODAY(),"")')
    cs.cell(r, 8, f'=IF(ISNUMBER(G{r}),IF(G{r}<0,"Overdue",IF(G{r}<={SOON},"Due Soon","OK")),"")')
    for col in range(1, 10): cs.cell(r, col).border = BORDER
    cs.cell(r, 4).number_format = cs.cell(r, 6).number_format = "mmm d, yyyy"; cs.cell(r, 7).number_format = "0"
dv = DataValidation(type="list", formula1=PETS, allow_blank=True); cs.add_data_validation(dv); dv.add(f"A5:A{4+NC}")
dv = DataValidation(type="list", formula1=CT, allow_blank=True); cs.add_data_validation(dv); dv.add(f"B5:B{4+NC}")
for txt, fill in (("Overdue", RED_FILL), ("Due Soon", AMBER_FILL), ("OK", GREEN_FILL)):
    cs.conditional_formatting.add(f"H5:H{4+NC}", FormulaRule(formula=[f'H5="{txt}"'], fill=fill))
widths(cs, {"A": 13, "B": 13, "C": 24, "D": 14, "E": 12, "F": 14, "G": 10, "H": 11, "I": 24})
cs.freeze_panes = "A5"; landscape(cs)

vv = wb.create_sheet("Vet Visits")
title(vv, "Vet Visits", "Costs here are included in the Dashboard totals.")
header_row(vv, 4, ["Date", "Pet", "Reason", "Clinic", "Cost ($)", "What Was Done", "Follow-up Date", "Notes"])
vis = [(D(2026, 2, 12), "Biscuit", "Ear irritation", "Maple Street Vet", 128.50, "Exam, ear cleaning, drops", D(2026, 2, 26), None),
       (D(2026, 6, 3), "Miso", "Dental cleaning", "Maple Street Vet", 420.00, "Cleaning under anesthesia", None, None),
       (D(2026, 9, 18), "Clover", "Wellness check", "Exotic Pet Clinic", 85.00, "Exam, weight check", None, "Healthy"),
       (D(2026, 11, 5), "Biscuit", "Annual check-up", "Maple Street Vet", 96.00, "Exam", None, None)]
for i in range(NV):
    r = 5 + i
    v = vis[i] if i < len(vis) else (None,) * 8
    for j, x in enumerate(v):
        c = vv.cell(r, j + 1, x); c.fill = INPUT_FILL; c.border = BORDER
    vv.cell(r, 1).number_format = vv.cell(r, 7).number_format = "mmm d, yyyy"; vv.cell(r, 5).number_format = '"$"#,##0.00'
dv = DataValidation(type="list", formula1=PETS, allow_blank=True); vv.add_data_validation(dv); dv.add(f"B5:B{4+NV}")
widths(vv, {"A": 14, "B": 12, "C": 20, "D": 20, "E": 11, "F": 28, "G": 14, "H": 20}); vv.freeze_panes = "A5"; landscape(vv)

ex = wb.create_sheet("Expenses")
title(ex, "Expenses", "Everything except vet visits (those are logged on the Vet Visits sheet).")
header_row(ex, 4, ["Date", "Pet", "Category", "Description", "Amount ($)", "Store / Notes"])
exps = [(D(2026, 1, 6), "Biscuit", "Food", "30 lb bag dry food", 58.99, None), (D(2026, 1, 6), "Miso", "Food", "Wet food, 24 cans", 31.50, None),
        (D(2026, 3, 15), "Clover", "Supplies", "Hay & bedding", 27.80, None), (D(2026, 5, 2), "Biscuit", "Grooming", "Bath & nail trim", 45.00, None),
        (D(2026, 7, 20), "Miso", "Boarding / Sitter", "Pet sitter, 4 days", 120.00, "Summer trip"), (D(2026, 11, 8), "Biscuit", "Medication", "Flea & tick chewable", 24.99, None)]
for i in range(NE):
    r = 5 + i
    v = exps[i] if i < len(exps) else (None,) * 6
    for j, x in enumerate(v):
        c = ex.cell(r, j + 1, x); c.fill = INPUT_FILL; c.border = BORDER
    ex.cell(r, 1).number_format = "mmm d, yyyy"; ex.cell(r, 5).number_format = '"$"#,##0.00'
dv = DataValidation(type="list", formula1=PETS, allow_blank=True); ex.add_data_validation(dv); dv.add(f"B5:B{4+NE}")
dv = DataValidation(type="list", formula1=EC, allow_blank=True); ex.add_data_validation(dv); dv.add(f"C5:C{4+NE}")
widths(ex, {"A": 14, "B": 12, "C": 18, "D": 28, "E": 12, "F": 22}); ex.freeze_panes = "A5"; landscape(ex)

wl = wb.create_sheet("Weight Log")
title(wl, "Weight Log", "Enter entries in date order. Change = difference from the same pet's previous entry above.")
header_row(wl, 4, ["Date", "Pet", "Weight", "Change", "Notes"])
ws_ = [(D(2026, 2, 12), "Biscuit", 27.4, None), (D(2026, 6, 3), "Miso", 10.2, None), (D(2026, 9, 18), "Clover", 3.6, None),
       (D(2026, 11, 5), "Biscuit", 26.1, "Vet weigh-in"), (D(2026, 11, 20), "Miso", 10.6, None)]
for i in range(NW):
    r = 5 + i
    v = ws_[i] if i < len(ws_) else (None,) * 4
    for j, col in enumerate((1, 2, 3, 5)):
        c = wl.cell(r, col, v[j]); c.fill = INPUT_FILL
    if r == 5:
        wl.cell(r, 4, '=""')
    else:
        wl.cell(r, 4, f'=IF(OR(B{r}="",NOT(ISNUMBER(C{r}))),"",IF(COUNTIF(B$5:B{r-1},B{r})=0,"",C{r}-INDEX(C$5:C{r-1},SUMPRODUCT(MAX((B$5:B{r-1}=B{r})*(ROW(B$5:B{r-1})-4))))))')
    for col in range(1, 6): wl.cell(r, col).border = BORDER
    wl.cell(r, 1).number_format = "mmm d, yyyy"; wl.cell(r, 3).number_format = "0.0"; wl.cell(r, 4).number_format = "+0.0;-0.0;0.0"
dv = DataValidation(type="list", formula1=PETS, allow_blank=True); wl.add_data_validation(dv); dv.add(f"B5:B{4+NW}")
widths(wl, {"A": 14, "B": 12, "C": 10, "D": 10, "E": 26}); wl.freeze_panes = "A5"; landscape(wl)

db = wb.create_sheet("Dashboard")
title(db, "Pet Care Dashboard", "Enter a year in B3. Spending = Expenses + Vet Visits.")
db["A3"] = "Year"; db["A3"].font = font(bold=True); db["B3"] = 2026; db["B3"].fill = INPUT_FILL; db["B3"].border = BORDER
db["C3"] = '="Weight unit: "&Settings!$H$6'; db["C3"].font = font(italic=True, color="6B7280")
Y0, Y1 = "DATE($B$3,1,1)", "DATE($B$3,12,31)"
EA, EB, EE = f"Expenses!$A$5:$A${4+NE}", f"Expenses!$B$5:$B${4+NE}", f"Expenses!$E$5:$E${4+NE}"
EC_ = f"Expenses!$C$5:$C${4+NE}"
VA, VB, VE = f"'Vet Visits'!$A$5:$A${4+NV}", f"'Vet Visits'!$B$5:$B${4+NV}", f"'Vet Visits'!$E$5:$E${4+NV}"
CA, CH = f"'Care Schedule'!$A$5:$A${4+NC}", f"'Care Schedule'!$H$5:$H${4+NC}"
WA, WB, WC = f"'Weight Log'!$A$5:$A${4+NW}", f"'Weight Log'!$B$5:$B${4+NW}", f"'Weight Log'!$C$5:$C${4+NW}"
header_row(db, 5, ["Pet", "Age", "Latest Weight", "Overdue", "Due Soon", "Vet ($)", "Other ($)", "Total Spent ($)"])
for i in range(NPET):
    r = 6 + i; s = 5 + i
    db.cell(r, 1, f'=IF(Pets!A{s}="","",Pets!A{s})')
    db.cell(r, 2, f'=IF(A{r}="","",Pets!E{s})')
    db.cell(r, 3, f'=IF(A{r}="","",IF(COUNTIF({WB},A{r})=0,"–",INDEX({WC},SUMPRODUCT(MAX(({WB}=A{r})*({WA}=SUMPRODUCT(MAX(({WB}=A{r})*{WA})))*(ROW({WB})-4))))))')
    db.cell(r, 4, f'=IF(A{r}="","",COUNTIFS({CA},A{r},{CH},"Overdue"))')
    db.cell(r, 5, f'=IF(A{r}="","",COUNTIFS({CA},A{r},{CH},"Due Soon"))')
    db.cell(r, 6, f'=IF(A{r}="","",SUMIFS({VE},{VB},A{r},{VA},">="&{Y0},{VA},"<="&{Y1}))')
    db.cell(r, 7, f'=IF(A{r}="","",SUMIFS({EE},{EB},A{r},{EA},">="&{Y0},{EA},"<="&{Y1}))')
    db.cell(r, 8, f'=IF(A{r}="","",F{r}+G{r})')
    for c in range(1, 9): db.cell(r, c).border = BORDER
    db.cell(r, 3).number_format = "0.0"
    for c in (6, 7, 8): db.cell(r, c).number_format = '"$"#,##0.00'
r = 6 + NPET
db.cell(r, 1, "Total").font = font(bold=True)
for c, L in ((4, "D"), (5, "E"), (6, "F"), (7, "G"), (8, "H")):
    db.cell(r, c, f"=SUM({L}6:{L}{r-1})").font = font(bold=True)
    if c >= 6: db.cell(r, c).number_format = '"$"#,##0.00'
for c in range(1, 9): db.cell(r, c).border = BORDER; db.cell(r, c).fill = CORN_FILL
db.conditional_formatting.add("D6:D13", FormulaRule(formula=['AND(ISNUMBER(D6),D6>0)'], fill=RED_FILL))
db.conditional_formatting.add("E6:E13", FormulaRule(formula=['AND(ISNUMBER(E6),E6>0)'], fill=AMBER_FILL))
TR = 6 + NPET  # 14
# category table
header_row(db, 17, ["Category", "Spent ($)"])
for i in range(15):
    rr = 18 + i
    if i == 0:
        db.cell(rr, 1, "Vet visits"); db.cell(rr, 2, f'=SUMIFS({VE},{VA},">="&{Y0},{VA},"<="&{Y1})')
    else:
        db.cell(rr, 1, f'=IF(Settings!E{4+i}="","",Settings!E{4+i})')
        db.cell(rr, 2, f'=IF(A{rr}="","",SUMIFS({EE},{EC_},A{rr},{EA},">="&{Y0},{EA},"<="&{Y1}))')
    for c in (1, 2): db.cell(rr, c).border = BORDER
    db.cell(rr, 2).number_format = '"$"#,##0.00'
# monthly
header_row(db, 17, ["Month", "Vet ($)", "Other ($)", "Total ($)"], start_col=4)
months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
for m in range(12):
    rr = 18 + m
    a0, a1 = f"DATE($B$3,{m+1},1)", f"DATE($B$3,{m+2},1)"
    db.cell(rr, 4, months[m])
    db.cell(rr, 5, f'=SUMIFS({VE},{VA},">="&{a0},{VA},"<"&{a1})')
    db.cell(rr, 6, f'=SUMIFS({EE},{EA},">="&{a0},{EA},"<"&{a1})')
    db.cell(rr, 7, f"=E{rr}+F{rr}")
    for c in range(4, 8): db.cell(rr, c).border = BORDER
    for c in (5, 6, 7): db.cell(rr, c).number_format = '"$"#,##0'
db.cell(30, 4, "Total").font = font(bold=True)
for c, L in ((5, "E"), (6, "F"), (7, "G")):
    db.cell(30, c, f"=SUM({L}18:{L}29)").number_format = '"$"#,##0'; db.cell(30, c).font = font(bold=True)
for c in range(4, 8): db.cell(30, c).border = BORDER; db.cell(30, c).fill = CORN_FILL
ch = BarChart(); ch.title = "Pet spending by month"; ch.grouping = "stacked"; ch.overlap = 100; ch.height = 7.5; ch.width = 16
ch.add_data(Reference(db, min_col=5, max_col=6, min_row=17, max_row=29), titles_from_data=True)
ch.set_categories(Reference(db, min_col=4, min_row=18, max_row=29))
db.add_chart(ch, "I17")
widths(db, {"A": 18, "B": 12, "C": 13, "D": 10, "E": 10, "F": 11, "G": 11, "H": 14}); landscape(db)
wb.move_sheet("Dashboard", offset=-(len(wb.sheetnames) - 2))
wb.save(OUT)
