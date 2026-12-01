"""Home Maintenance Schedule & Log (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from common import *

OUT = sys.argv[1]
D = dt.date
NT, NL, NA = 150, 500, 100
wb = Workbook()
hw = wb.active; hw.title = "How to Use"
howto(hw, "Home Maintenance Tracker – How to Use", [
    "## What this file does",
    "Keeps every recurring home task in one place, calculates when each one is next due, flags what is overdue or coming up, logs what you spent, and tracks appliance warranties.",
    "Light-yellow cells are for your input. White cells contain formulas – please don't type over them.",
    "## 1. Settings",
    "Edit the Area and Category lists to match your home (e.g. add 'Pool' or 'Basement'). Set 'Due soon window' (default 30 days) – tasks due within this many days are marked Due Soon.",
    "## 2. Maintenance Schedule",
    "One row per recurring task. Enter the task, area, category, how often it repeats (in months – e.g. 1 = monthly, 3 = quarterly, 12 = yearly) and the date you last did it.",
    "Next Due, Days Left and Status calculate automatically: Overdue (red), Due Soon (amber), OK (green). When you finish a task, just update 'Last Done'.",
    "The schedule comes with 24 common household tasks as a starting point. These are general examples only – always follow your manufacturer's or a qualified professional's recommendations, and delete or change anything that doesn't apply.",
    "## 3. Service Log",
    "Record each job you or a contractor complete: date, task, area, category, who did it, cost and notes. Costs feed the Dashboard.",
    "## 4. Appliances & Warranties",
    "List major appliances and systems with brand, model, serial number, purchase date and warranty end date. Days Left shows how long the warranty still runs and turns amber within 60 days and red when expired.",
    "## 5. Dashboard",
    "Enter a year in B3. See counts of overdue / due-soon tasks, the next 10 tasks due, spending by category and by month, and warranties ending soon.",
    "## Tips",
    "Sample data is for demonstration – select the yellow cells and press Delete to clear them. Don't delete whole rows, or formulas may break.",
    "Capacity: 150 tasks, 500 log entries, 100 appliances.",
    "Works in Microsoft Excel 2010+ (Windows/Mac), Excel for the web, Google Sheets and LibreOffice Calc. Currency format is $; change the cell format if you use another currency.",
    "Made by Corn_Can. For personal use only – please don't resell or share the file.",
])

st = wb.create_sheet("Settings")
title(st, "Settings", "Edit the lists – drop-downs update automatically.")
header_row(st, 4, ["Area"]); header_row(st, 4, ["Category"], start_col=3); header_row(st, 4, ["Option"], start_col=5); header_row(st, 4, ["Value"], start_col=6)
areas = ["Whole House", "Kitchen", "Bathrooms", "Living Areas", "Bedrooms", "Laundry", "Garage", "Exterior", "Yard & Garden", "Roof & Gutters", "", "", "", "", ""]
cats = ["HVAC", "Plumbing", "Electrical", "Appliances", "Safety", "Cleaning", "Exterior", "Landscaping", "Pest Control", "Other", "", "", "", "", ""]
for i in range(15):
    for col, arr in ((1, areas), (3, cats)):
        c = st.cell(5 + i, col, arr[i] or None); c.fill = INPUT_FILL; c.border = BORDER; c.font = font()
st["E5"] = "Due soon window (days)"; st["F5"] = 30
st["E6"] = "Warranty alert (days)"; st["F6"] = 60
for r in (5, 6):
    st.cell(r, 5).font = font(bold=True); st.cell(r, 5).border = BORDER; st.cell(r, 6).fill = INPUT_FILL; st.cell(r, 6).border = BORDER
widths(st, {"A": 18, "B": 3, "C": 16, "D": 3, "E": 24, "F": 10})

# Schedule
sc = wb.create_sheet("Maintenance Schedule")
title(sc, "Maintenance Schedule", "Update 'Last Done' when you finish a task – everything else recalculates.")
heads = ["Task", "Area", "Category", "Every (months)", "Last Done", "Est. Cost", "Notes", "Next Due", "Days Left", "Status"]
header_row(sc, 4, heads)
tasks = [
    ("Replace HVAC air filter", "Whole House", "HVAC", 3, D(2026, 9, 1), 25),
    ("Test smoke & CO alarms", "Whole House", "Safety", 1, D(2026, 11, 1), 0),
    ("Replace smoke alarm batteries", "Whole House", "Safety", 12, D(2026, 3, 8), 15),
    ("Check fire extinguisher gauge", "Kitchen", "Safety", 12, D(2026, 1, 10), 0),
    ("HVAC professional service", "Whole House", "HVAC", 12, D(2025, 10, 15), 150),
    ("Clean range hood filter", "Kitchen", "Cleaning", 3, D(2026, 10, 5), 0),
    ("Clean dishwasher filter", "Kitchen", "Appliances", 1, D(2026, 11, 20), 0),
    ("Vacuum refrigerator coils", "Kitchen", "Appliances", 12, D(2026, 2, 14), 0),
    ("Replace fridge water filter", "Kitchen", "Appliances", 6, D(2026, 6, 1), 40),
    ("Clean garbage disposal", "Kitchen", "Plumbing", 1, D(2026, 11, 3), 0),
    ("Clean dryer vent duct", "Laundry", "Safety", 12, D(2026, 1, 20), 0),
    ("Clean washing machine", "Laundry", "Appliances", 1, D(2026, 11, 10), 5),
    ("Flush water heater", "Garage", "Plumbing", 12, D(2025, 11, 30), 0),
    ("Check under-sink pipes for leaks", "Whole House", "Plumbing", 3, D(2026, 9, 12), 0),
    ("Clean showerheads & faucet aerators", "Bathrooms", "Cleaning", 6, D(2026, 7, 4), 0),
    ("Re-caulk tub & shower", "Bathrooms", "Plumbing", 12, D(2026, 4, 18), 15),
    ("Test GFCI outlets", "Whole House", "Electrical", 1, D(2026, 10, 30), 0),
    ("Clean gutters & downspouts", "Roof & Gutters", "Exterior", 6, D(2026, 5, 2), 150),
    ("Inspect roof for damage", "Roof & Gutters", "Exterior", 12, D(2026, 4, 2), 0),
    ("Check weatherstripping on doors", "Exterior", "Exterior", 12, D(2025, 10, 1), 20),
    ("Shut off & drain outdoor faucets", "Exterior", "Plumbing", 12, D(2025, 11, 15), 0),
    ("Service lawn mower", "Yard & Garden", "Landscaping", 12, D(2026, 3, 22), 60),
    ("Pest control treatment", "Whole House", "Pest Control", 3, D(2026, 9, 25), 90),
    ("Deep clean carpets", "Living Areas", "Cleaning", 12, D(2026, 2, 1), 200),
]
for i in range(NT):
    r = 5 + i
    if i < len(tasks):
        for k, v in enumerate(tasks[i]):
            sc.cell(r, 1 + k, v)
    sc.cell(r, 8, f'=IF(OR(A{r}="",E{r}="",D{r}=""),"",EDATE(E{r},D{r}))')
    sc.cell(r, 9, f'=IF(H{r}="","",H{r}-TODAY())')
    sc.cell(r, 10, f'=IF(A{r}="","",IF(H{r}="","Set date",IF(I{r}<0,"Overdue",IF(I{r}<=Settings!$F$5,"Due Soon","OK"))))')
    for k in range(1, 11):
        c = sc.cell(r, k); c.border = BORDER; c.font = font()
        if k <= 7:
            c.fill = INPUT_FILL
    sc.cell(r, 5).number_format = sc.cell(r, 8).number_format = "mmm d, yyyy"
    sc.cell(r, 6).number_format = '"$"#,##0'
    sc.cell(r, 9).number_format = "0"
for f, col in (("=Settings!$A$5:$A$19", "B"), ("=Settings!$C$5:$C$19", "C")):
    v = DataValidation(type="list", formula1=f, allow_blank=True); sc.add_data_validation(v); v.add(f"{col}5:{col}{4+NT}")
v = DataValidation(type="whole", operator="between", formula1="1", formula2="120", allow_blank=True, showErrorMessage=True, error="Enter a whole number of months (1–120)")
sc.add_data_validation(v); v.add(f"D5:D{4+NT}")
sc.conditional_formatting.add(f"J5:J{4+NT}", FormulaRule(formula=['J5="Overdue"'], fill=RED_FILL))
sc.conditional_formatting.add(f"J5:J{4+NT}", FormulaRule(formula=['J5="Due Soon"'], fill=AMBER_FILL))
sc.conditional_formatting.add(f"J5:J{4+NT}", FormulaRule(formula=['J5="OK"'], fill=GREEN_FILL))
widths(sc, {"A": 34, "B": 15, "C": 13, "D": 10, "E": 13, "F": 10, "G": 22, "H": 13, "I": 9, "J": 11})
sc.freeze_panes = "B5"; landscape(sc)

# Service log
lg = wb.create_sheet("Service Log")
title(lg, "Service Log", "Record each completed job and what it cost.")
header_row(lg, 4, ["Date", "Task / Work Done", "Area", "Category", "Done By", "Cost", "Notes", "Year", "Month"])
logs = [(D(2026, 9, 1), "Replaced HVAC filters (2)", "Whole House", "HVAC", "Self", 25, "MERV 8, 16x25x1"),
        (D(2026, 9, 25), "Quarterly pest treatment", "Whole House", "Pest Control", "Local pest service", 90, None),
        (D(2026, 10, 15), "Fixed leaking kitchen faucet", "Kitchen", "Plumbing", "Plumber", 185, "Replaced cartridge"),
        (D(2026, 10, 30), "Tested GFCI outlets", "Whole House", "Electrical", "Self", 0, "All OK"),
        (D(2026, 11, 10), "Cleaned washer + new gasket", "Laundry", "Appliances", "Self", 32, None),
        (D(2026, 11, 22), "Gutter guard installation", "Roof & Gutters", "Exterior", "Handyman", 420, "Front & back")]
for i in range(NL):
    r = 5 + i
    if i < len(logs):
        for k, v in enumerate(logs[i]):
            if v is not None:
                lg.cell(r, 1 + k, v)
    lg.cell(r, 8, f'=IF(A{r}="","",YEAR(A{r}))'); lg.cell(r, 9, f'=IF(A{r}="","",MONTH(A{r}))')
    for k in range(1, 10):
        c = lg.cell(r, k); c.border = BORDER; c.font = font()
        if k <= 7:
            c.fill = INPUT_FILL
    lg.cell(r, 1).number_format = "mmm d, yyyy"; lg.cell(r, 6).number_format = '"$"#,##0.00'
for f, col in (("=Settings!$A$5:$A$19", "C"), ("=Settings!$C$5:$C$19", "D")):
    v = DataValidation(type="list", formula1=f, allow_blank=True); lg.add_data_validation(v); v.add(f"{col}5:{col}{4+NL}")
widths(lg, {"A": 13, "B": 32, "C": 15, "D": 13, "E": 18, "F": 11, "G": 24, "H": 7, "I": 7})
lg.column_dimensions["H"].hidden = True; lg.column_dimensions["I"].hidden = True
lg.freeze_panes = "B5"; landscape(lg)

# Appliances
ap = wb.create_sheet("Appliances & Warranties")
title(ap, "Appliances & Warranties", "Keep model and serial numbers handy for repairs and warranty claims.")
header_row(ap, 4, ["Item", "Location", "Brand", "Model #", "Serial #", "Purchase Date", "Price", "Warranty Ends", "Days Left", "Status", "Notes"])
apps = [("Refrigerator", "Kitchen", "(brand)", "RF-1234", "SN0001", D(2024, 5, 10), 1499, D(2027, 1, 10), None),
        ("Washer", "Laundry", "(brand)", "WM-220", "SN0002", D(2023, 8, 2), 749, D(2025, 8, 2), None),
        ("Water heater", "Garage", "(brand)", "WH-50G", "SN0003", D(2021, 6, 15), 980, D(2027, 6, 15), "50 gal gas"),
        ("Furnace / HVAC", "Whole House", "(brand)", "HV-80", "SN0004", D(2022, 10, 1), 5200, D(2032, 10, 1), "Registered online")]
for i in range(NA):
    r = 5 + i
    if i < len(apps):
        for k, v in enumerate(apps[i][:8]):
            ap.cell(r, 1 + k, v)
        if apps[i][8]:
            ap.cell(r, 11, apps[i][8])
    ap.cell(r, 9, f'=IF(H{r}="","",H{r}-TODAY())')
    ap.cell(r, 10, f'=IF(H{r}="","",IF(I{r}<0,"Expired",IF(I{r}<=Settings!$F$6,"Ending Soon","Active")))')
    for k in range(1, 12):
        c = ap.cell(r, k); c.border = BORDER; c.font = font()
        if k <= 8 or k == 11:
            c.fill = INPUT_FILL
    ap.cell(r, 6).number_format = ap.cell(r, 8).number_format = "mmm d, yyyy"; ap.cell(r, 7).number_format = '"$"#,##0'
ap.conditional_formatting.add(f"J5:J{4+NA}", FormulaRule(formula=['J5="Expired"'], fill=RED_FILL))
ap.conditional_formatting.add(f"J5:J{4+NA}", FormulaRule(formula=['J5="Ending Soon"'], fill=AMBER_FILL))
ap.conditional_formatting.add(f"J5:J{4+NA}", FormulaRule(formula=['J5="Active"'], fill=GREEN_FILL))
widths(ap, {"A": 18, "B": 13, "C": 11, "D": 11, "E": 11, "F": 13, "G": 9, "H": 13, "I": 9, "J": 12, "K": 18})
ap.freeze_panes = "B5"; landscape(ap)

# Dashboard
SR = lambda col: f"'Maintenance Schedule'!${col}$5:${col}${4+NT}"
LR = lambda col: f"'Service Log'!${col}$5:${col}${4+NL}"
db = wb.create_sheet("Dashboard", 1)
title(db, "Home Maintenance Dashboard", "Enter a year in B3. Everything else updates automatically.")
db["A3"] = "Year"; db["A3"].font = font(bold=True); db["B3"] = 2026; db["B3"].fill = INPUT_FILL; db["B3"].border = BORDER
kpis = [("Overdue tasks", f'=COUNTIF({SR("J")},"Overdue")', "0"), ("Due soon", f'=COUNTIF({SR("J")},"Due Soon")', "0"),
        ("Tasks tracked", f'=COUNTA({SR("A")})', "0"), ("Spent this year", f'=SUMIFS({LR("F")},{LR("H")},$B$3)', '"$"#,##0'),
        ("Warranty alerts", f"=COUNTIF('Appliances & Warranties'!$J$5:$J${4+NA},\"Ending Soon\")", "0")]
for i, (lab, f, fmt) in enumerate(kpis):
    col = 1 + i * 2
    a = db.cell(5, col, lab); a.font = font(bold=True, color="FFFFFF", size=10); a.fill = HEAD_FILL; a.alignment = Alignment(horizontal="center", wrap_text=True)
    b = db.cell(6, col, f); b.font = font(bold=True, size=20, color=DARK); b.fill = LIGHT and PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center"); b.number_format = fmt
    db.merge_cells(start_row=5, start_column=col, end_row=5, end_column=col + 1)
    db.merge_cells(start_row=6, start_column=col, end_row=6, end_column=col + 1)
db.row_dimensions[6].height = 36
db.conditional_formatting.add("A6", FormulaRule(formula=["A6>0"], fill=RED_FILL))
db.conditional_formatting.add("C6", FormulaRule(formula=["C6>0"], fill=AMBER_FILL))
# next 10 due
header_row(db, 8, ["#", "Next Tasks Due", "", "", "Due Date", "Days Left"])
db.merge_cells("B8:D8")
for k in range(1, 11):
    r = 8 + k
    db.cell(r, 1, k)
    db.cell(r, 5, f'=IFERROR(SMALL({SR("H")},A{r}),"")')
    # handle ties: k-th occurrence of the date
    db.cell(r, 2, f'=IF(E{r}="","",INDEX({SR("A")},SMALL(IF({SR("H")}=E{r},ROW({SR("H")})-4),COUNTIF($E$9:E{r},E{r}))))')
    db.cell(r, 6, f'=IF(E{r}="","",E{r}-TODAY())')
    db.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
    for c in range(1, 7):
        db.cell(r, c).border = BORDER; db.cell(r, c).font = font()
    db.cell(r, 5).number_format = "mmm d, yyyy"; db.cell(r, 6).number_format = "0"
from openpyxl.worksheet.formula import ArrayFormula
for k in range(1, 11):
    r = 8 + k
    db.cell(r, 2).value = ArrayFormula(f"B{r}", db.cell(r, 2).value)
db.conditional_formatting.add("F9:F18", FormulaRule(formula=["AND(ISNUMBER(F9),F9<0)"], fill=RED_FILL))
db.conditional_formatting.add("F9:F18", FormulaRule(formula=["AND(ISNUMBER(F9),F9>=0,F9<=Settings!$F$5)"], fill=AMBER_FILL))
# spend by category
header_row(db, 8, ["Category", "Spent (year)"], start_col=8)
for i in range(15):
    r = 9 + i
    db.cell(r, 8, f'=IF(Settings!C{5+i}="","",Settings!C{5+i})')
    db.cell(r, 9, f'=IF(H{r}="","",SUMIFS({LR("F")},{LR("D")},H{r},{LR("H")},$B$3))').number_format = '"$"#,##0'
    db.cell(r, 8).border = db.cell(r, 9).border = BORDER
# spend by month
header_row(db, 20, ["Month", "Spent", "Jobs"])
for m in range(1, 13):
    r = 20 + m
    db.cell(r, 1, dt.date(2000, m, 1).strftime("%b"))
    db.cell(r, 2, f'=SUMIFS({LR("F")},{LR("H")},$B$3,{LR("I")},{m})').number_format = '"$"#,##0'
    db.cell(r, 3, f'=COUNTIFS({LR("H")},$B$3,{LR("I")},{m})')
    for c in (1, 2, 3):
        db.cell(r, c).border = BORDER; db.cell(r, c).font = font()
db.cell(33, 1, "Total").font = font(bold=True); db.cell(33, 2, "=SUM(B21:B32)").number_format = '"$"#,##0'; db.cell(33, 3, "=SUM(C21:C32)")
for c in (1, 2, 3):
    db.cell(33, c).border = BORDER
widths(db, {"A": 13, "B": 13, "C": 12, "D": 12, "E": 13, "F": 11, "G": 3, "H": 16, "I": 14, "J": 12})
landscape(db)
wb.save(OUT)
