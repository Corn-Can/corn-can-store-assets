"""Car Buying Comparison & Total Cost of Ownership Calculator - Excel template (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.styles import Alignment, PatternFill
from openpyxl.utils import get_column_letter as L
from common import *

OUT = sys.argv[1]
MONEY = '"$"#,##0'; MONEY2 = '"$"#,##0.00'
CMP = "Compare Cars"; SC = "Scorecard"; TD = "Test Drive"; QT = "Dealer Quotes"; SET = "Settings"
CARS = 5


def cf(c, size=10, bold=False, color="374151"):
    c.font = font(False, size=size, bold=bold, color=color)


def dv_list(ws, formula, rng):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True); ws.add_data_validation(dv); dv.add(rng)


wb = Workbook()
hw = wb.active; hw.title = "How to Use"
cm = wb.create_sheet(CMP); sc = wb.create_sheet(SC); td = wb.create_sheet(TD); qt = wb.create_sheet(QT); st = wb.create_sheet(SET)

howto(hw, "Car Buying Comparison & Total Cost Calculator - How to Use", [
    "## What's inside (6 sheets)",
    "How to Use: this page.",
    "Compare Cars: side-by-side comparison of up to 5 new or used cars. Enter price, fees, sales tax rate, trade-in, rebates, down payment and loan terms plus running costs. It calculates the out-the-door price, amount financed, monthly payment, total interest, yearly running costs and the true total cost of ownership over the years you plan to keep the car - then ranks the cars from cheapest to most expensive to own.",
    "Scorecard: rate each car 1-5 on the things you care about (reliability, safety, comfort, cargo space...). Set your own weights; it calculates a weighted score and ranking.",
    "Test Drive: a 30-point test drive and inspection checklist with a column for each car, plus a completion count and notes.",
    "Dealer Quotes: log every out-the-door quote you receive (dealer, car, date, expiry). It shows the best quote per car and flags expired quotes.",
    "Settings: your gross monthly income (used for the affordability check) and the rule-of-thumb limits.",
    "## Quick start",
    "1. Settings: enter your gross (before tax) monthly income. Adjust the rule-of-thumb limits if you like.",
    "2. Compare Cars: fill the yellow cells for each car. Use the negotiated price if you have one, otherwise the asking price.",
    "3. Sales tax rate and fees vary by state/area and dealer - copy them from your quote or your local DMV / tax office website. Choose whether your area reduces the taxable price by your trade-in value (many US states do, some do not).",
    "4. Running costs: estimate yearly insurance (get quotes), maintenance & repairs, registration renewal, plus the MPG, miles per year and fuel price. For an electric car, enter the cost per mile equivalent by using miles per kWh as 'MPG' and your price per kWh as 'fuel price'.",
    "5. Enter how many years you plan to keep the car and your best estimate of its resale value at the end (check used-car pricing guides for similar cars of that age).",
    "6. Read the results block: the green car has the lowest total cost of ownership. Then use the Scorecard and Test Drive sheets for the non-money side.",
    "## How the numbers work",
    "Taxable price = negotiated price - rebates (if you choose so) - trade-in value (if your area allows it). Sales tax = taxable price x tax rate.",
    "Out-the-door price = negotiated price - rebates + dealer/doc fees + title & registration fees + add-ons + sales tax.",
    "Trade-in equity = trade-in value - loan payoff still owed on it (can be negative).",
    "Amount financed = out-the-door price - trade-in equity - down payment. Monthly payment uses the standard loan formula (PMT).",
    "Total cost of ownership = out-the-door price + total loan interest + yearly running costs x years kept - estimated resale value.",
    "The affordability check uses a popular rule of thumb (about 20% down, a loan of 4 years or less, total car costs around 10% of gross income). It is a guideline only, not financial advice - change the limits in Settings.",
    "## Good to know",
    "Yellow cells are for typing. Grey cells contain formulas - leave them as they are. All results are estimates based on what you enter.",
    "Works in Microsoft Excel 2010 or newer, Excel for Mac, Google Sheets (File > Import) and LibreOffice Calc. No macros.",
])

# ---- Settings
title(st, "Settings", "Yellow cells are yours to edit.")
widths(st, {"A": 44, "B": 16})
rows = [("Gross monthly income (before tax)", 7000, MONEY), ("Rule of thumb: minimum down payment (% of out-the-door)", 0.20, "0%"),
        ("Rule of thumb: maximum loan term (months)", 48, "0"), ("Rule of thumb: max monthly car costs (% of gross income)", 0.10, "0%")]
for i, (k, v, f) in enumerate(rows):
    a = st.cell(row=4 + i, column=1, value=k); cf(a, bold=True); a.border = BORDER; a.alignment = Alignment(wrap_text=True)
    b = st.cell(row=4 + i, column=2, value=v); b.fill = INPUT_FILL; b.border = BORDER; b.number_format = f; cf(b)
st["A9"] = "These limits are common guidelines, not financial advice. Monthly car costs = loan payment + insurance + fuel + maintenance + registration (per month)."
cf(st["A9"], size=9, color="6B7280"); st["A9"].alignment = Alignment(wrap_text=True); st.row_dimensions[9].height = 30
header_row(st, 11, ["Lists (used in dropdowns)", ""])
for i, v in enumerate(["Yes", "No"]):
    st.cell(row=12 + i, column=1, value=v)
for i, v in enumerate(["New", "Used", "Certified pre-owned", "Lease (approx.)"]):
    st.cell(row=12 + i, column=2, value=v)

# ---- Compare Cars
title(cm, "Compare Cars", "Up to 5 cars side by side. Yellow = your inputs, grey = calculated.")
widths(cm, {"A": 40, **{L(2 + i): 17 for i in range(CARS)}})
header_row(cm, 4, ["Car"] + [f"Car {i+1}" for i in range(CARS)])
inputs = [
    ("section", "THE CAR"),
    ("name", "Make / model / trim", "text", ["Compact sedan LX", "Small SUV EX", "Hybrid hatchback", "Used SUV (3 yrs)", ""]),
    ("type", "New / used", "list", ["New", "New", "New", "Used", ""]),
    ("year", "Model year", "0", [2027, 2027, 2027, 2024, None]),
    ("odo", "Odometer (miles)", "#,##0", [15, 20, 10, 36000, None]),
    ("section", "PRICE & FEES"),
    ("msrp", "Sticker / asking price", MONEY, [24500, 31900, 29800, 24900, None]),
    ("price", "Negotiated price", MONEY, [23400, 30500, 29200, 23800, None]),
    ("rebate", "Rebates / incentives", MONEY, [1000, 1500, 0, 0, None]),
    ("rebtax", "Subtract rebates before tax? (Yes/No)", "list", ["No", "No", "No", "No", ""]),
    ("docfee", "Dealer & doc fees", MONEY, [499, 499, 699, 599, None]),
    ("regfee", "Title & registration fees", MONEY, [350, 380, 370, 340, None]),
    ("addons", "Add-ons (warranty, protection...)", MONEY, [0, 0, 0, 1200, None]),
    ("tax", "Sales tax rate", "0.00%", [0.0725, 0.0725, 0.0725, 0.0725, None]),
    ("taxtrade", "Trade-in reduces taxable price? (Yes/No)", "list", ["Yes", "Yes", "Yes", "Yes", ""]),
    ("section", "TRADE-IN & FINANCING"),
    ("trade", "Trade-in value", MONEY, [6000, 6000, 6000, 6000, None]),
    ("payoff", "Loan payoff owed on trade-in", MONEY, [0, 0, 0, 0, None]),
    ("down", "Cash down payment", MONEY, [3000, 3000, 3000, 2000, None]),
    ("apr", "Loan APR", "0.00%", [0.059, 0.049, 0.039, 0.079, None]),
    ("term", "Loan term (months)", "0", [48, 60, 48, 60, None]),
    ("section", "RUNNING COSTS"),
    ("mpg", "Fuel economy (MPG, combined)", "0.0", [34, 30, 50, 27, None]),
    ("miles", "Miles driven per year", "#,##0", [12000, 12000, 12000, 12000, None]),
    ("fuel", "Fuel price per gallon", MONEY2, [3.40, 3.40, 3.40, 3.40, None]),
    ("ins", "Insurance per year", MONEY, [1650, 1900, 1750, 1700, None]),
    ("maint", "Maintenance & repairs per year", MONEY, [450, 550, 500, 900, None]),
    ("renew", "Registration renewal per year", MONEY, [180, 220, 200, 160, None]),
    ("section", "OWNERSHIP"),
    ("years", "Years you plan to keep it", "0", [6, 6, 6, 5, None]),
    ("resale", "Estimated resale value at the end", MONEY, [9500, 13000, 12500, 9000, None]),
]
R = {}
r = 5
for item in inputs:
    if item[0] == "section":
        c = cm.cell(row=r, column=1, value=item[1]); cf(c, bold=True, color=DARK); c.fill = CORN_FILL
        for j in range(CARS): cm.cell(row=r, column=2 + j).fill = CORN_FILL
        r += 1; continue
    key, label, fmt, vals = item
    R[key] = r
    a = cm.cell(row=r, column=1, value=label); cf(a); a.border = BORDER
    for j in range(CARS):
        c = cm.cell(row=r, column=2 + j, value=vals[j] if vals[j] not in ("",) else None)
        c.fill = INPUT_FILL; c.border = BORDER; cf(c); c.alignment = Alignment(horizontal="center", wrap_text=True)
        if fmt not in ("text", "list"): c.number_format = fmt
    if key in ("rebtax", "taxtrade"): dv_list(cm, f"'{SET}'!$A$12:$A$13", f"B{r}:{L(1+CARS)}{r}")
    if key == "type": dv_list(cm, f"'{SET}'!$B$12:$B$15", f"B{r}:{L(1+CARS)}{r}")
    r += 1
cm.row_dimensions[R["name"]].height = 30

c = cm.cell(row=r, column=1, value="RESULTS (calculated)"); cf(c, bold=True, color="FFFFFF"); c.fill = HEAD_FILL
for j in range(CARS): cm.cell(row=r, column=2 + j).fill = HEAD_FILL
r += 1
G = "'" + SET + "'!"
calcs = [
    ("taxable", "Taxable price", MONEY, "=IF({c}{name}=\"\",\"\",MAX(0,{c}{price}-IF({c}{rebtax}=\"Yes\",{c}{rebate},0)-IF({c}{taxtrade}=\"Yes\",{c}{trade},0)))"),
    ("stax", "Sales tax", MONEY, "=IF({c}{name}=\"\",\"\",{c}{taxable}*{c}{tax})"),
    ("otd", "Out-the-door price", MONEY, "=IF({c}{name}=\"\",\"\",{c}{price}-{c}{rebate}+{c}{docfee}+{c}{regfee}+{c}{addons}+{c}{stax})"),
    ("equity", "Trade-in equity", MONEY, "=IF({c}{name}=\"\",\"\",{c}{trade}-{c}{payoff})"),
    ("fin", "Amount financed", MONEY, "=IF({c}{name}=\"\",\"\",MAX(0,{c}{otd}-{c}{equity}-{c}{down}))"),
    ("pmt", "Monthly loan payment", MONEY2, "=IF({c}{name}=\"\",\"\",IF(OR({c}{fin}=0,{c}{term}=0),0,IF({c}{apr}=0,{c}{fin}/{c}{term},PMT({c}{apr}/12,{c}{term},-{c}{fin}))))"),
    ("interest", "Total loan interest", MONEY, "=IF({c}{name}=\"\",\"\",{c}{pmt}*{c}{term}-{c}{fin})"),
    ("fuelyr", "Fuel cost per year", MONEY, "=IF({c}{name}=\"\",\"\",IF({c}{mpg}>0,{c}{miles}/{c}{mpg}*{c}{fuel},0))"),
    ("runyr", "Running costs per year", MONEY, "=IF({c}{name}=\"\",\"\",{c}{fuelyr}+{c}{ins}+{c}{maint}+{c}{renew})"),
    ("monthly", "Monthly car costs (payment + running)", MONEY2, "=IF({c}{name}=\"\",\"\",{c}{pmt}+{c}{runyr}/12)"),
    ("tco", "TOTAL COST OF OWNERSHIP", MONEY, "=IF({c}{name}=\"\",\"\",{c}{otd}+{c}{interest}+{c}{runyr}*{c}{years}-{c}{resale})"),
    ("tcoyr", "Cost per year of ownership", MONEY, "=IF(OR({c}{name}=\"\",{c}{years}=0),\"\",{c}{tco}/{c}{years})"),
    ("tcomi", "Cost per mile", MONEY2, "=IF(OR({c}{name}=\"\",{c}{years}*{c}{miles}=0),\"\",{c}{tco}/({c}{years}*{c}{miles}))"),
    ("rank", "Rank (1 = cheapest to own)", "0", "=IF({c}{name}=\"\",\"\",RANK({c}{tco},$B${tco}:${last}${tco},1))"),
    ("section2", "AFFORDABILITY CHECK (rule of thumb)", None, None),
    ("downpct", "Down payment + trade equity (% of out-the-door)", "0%", "=IF({c}{name}=\"\",\"\",IF({c}{otd}=0,0,({c}{down}+MAX(0,{c}{equity}))/{c}{otd}))"),
    ("incpct", "Monthly car costs (% of gross income)", "0%", "=IF(OR({c}{name}=\"\"," + G + "$B$4=0),\"\",{c}{monthly}/" + G + "$B$4)"),
    ("check", "Passes all 3 rules?", None, "=IF({c}{name}=\"\",\"\",IF(AND({c}{downpct}>=" + G + "$B$5,{c}{term}<=" + G + "$B$6,{c}{incpct}<=" + G + "$B$7),\"Yes\",\"No - review\"))"),
]
for key, label, fmt, f in calcs:
    if key == "section2":
        c = cm.cell(row=r, column=1, value=label); cf(c, bold=True, color=DARK); c.fill = CORN_FILL
        for j in range(CARS): cm.cell(row=r, column=2 + j).fill = CORN_FILL
        r += 1; continue
    R[key] = r
    a = cm.cell(row=r, column=1, value=label); cf(a, bold=key in ("tco", "rank", "check", "otd", "pmt")); a.border = BORDER
    for j in range(CARS):
        col = L(2 + j)
        cell = cm.cell(row=r, column=2 + j, value=f.format(c=col, last=L(1 + CARS), **R))
        cell.fill = GREY_FILL; cell.border = BORDER; cf(cell, bold=key in ("tco", "rank", "check"))
        cell.alignment = Alignment(horizontal="center")
        if fmt: cell.number_format = fmt
    r += 1
LAST = r - 1
rng = f"B{R['tco']}:{L(1+CARS)}{R['tco']}"
cm.conditional_formatting.add(f"B{R['tco']}:{L(1+CARS)}{R['rank']}", FormulaRule(formula=[f'B${R["rank"]}=1'], fill=GREEN_FILL))
cm.conditional_formatting.add(f"B{R['check']}:{L(1+CARS)}{R['check']}", FormulaRule(formula=[f'B{R["check"]}="Yes"'], fill=GREEN_FILL))
cm.conditional_formatting.add(f"B{R['check']}:{L(1+CARS)}{R['check']}", FormulaRule(formula=[f'LEFT(B{R["check"]},2)="No"'], fill=AMBER_FILL))
cm.conditional_formatting.add(f"B{R['equity']}:{L(1+CARS)}{R['equity']}", FormulaRule(formula=[f'AND(ISNUMBER(B{R["equity"]}),B{R["equity"]}<0)'], fill=RED_FILL))
cm.freeze_panes = "B5"
cm.page_setup.orientation = "portrait"; cm.page_setup.fitToWidth = 1; cm.page_setup.fitToHeight = 1
cm.sheet_properties.pageSetUpPr.fitToPage = True
NAMES = f"'{CMP}'!$B${R['name']}:${L(1+CARS)}${R['name']}"

# ---- Scorecard
title(sc, "Scorecard", "Weight what matters to you (any numbers), then score each car 1 (poor) to 5 (great).")
widths(sc, {"A": 30, "B": 10, **{L(3 + i): 16 for i in range(CARS)}})
header_row(sc, 4, ["Criteria", "Weight"] + [f"Car {i+1}" for i in range(CARS)])
sc.cell(row=5, column=1, value="Car name (from Compare Cars)"); cf(sc["A5"], bold=True)
for j in range(CARS):
    c = sc.cell(row=5, column=3 + j, value=f"=IF('{CMP}'!{L(2+j)}{R['name']}=\"\",\"\",'{CMP}'!{L(2+j)}{R['name']})")
    c.fill = GREY_FILL; c.border = BORDER; cf(c, bold=True); c.alignment = Alignment(horizontal="center", wrap_text=True)
sc.row_dimensions[5].height = 30
crit = [("Total cost of ownership", 5, [5, 3, 4, 4]), ("Reliability", 5, [4, 4, 5, 3]), ("Safety", 4, [4, 5, 4, 4]),
        ("Comfort & ride", 3, [3, 4, 4, 3]), ("Fuel economy", 3, [4, 3, 5, 2]), ("Cargo & seating space", 3, [2, 5, 3, 5]),
        ("Tech & features", 2, [3, 4, 4, 3]), ("Test drive feel", 3, [3, 4, 4, 3]), ("Warranty", 2, [4, 4, 4, 2]), ("", None, [])]
for i, (n, w, s) in enumerate(crit):
    rr = 6 + i
    a = sc.cell(row=rr, column=1, value=n or None); a.fill = INPUT_FILL; a.border = BORDER; cf(a)
    b = sc.cell(row=rr, column=2, value=w); b.fill = INPUT_FILL; b.border = BORDER; cf(b); b.alignment = Alignment(horizontal="center")
    for j in range(CARS):
        c = sc.cell(row=rr, column=3 + j, value=s[j] if j < len(s) else None); c.fill = INPUT_FILL; c.border = BORDER; cf(c)
        c.alignment = Alignment(horizontal="center")
SR1, SR2 = 6, 15
dv = DataValidation(type="whole", operator="between", formula1="1", formula2="5", allow_blank=True); sc.add_data_validation(dv)
dv.add(f"C{SR1}:{L(2+CARS)}{SR2}")
for k, (lab, f) in enumerate([("Weighted score (out of 5)", "=IF(OR({c}5=\"\",COUNT({c}{a}:{c}{b})=0),\"\",SUMPRODUCT($B${a}:$B${b},{c}{a}:{c}{b})/SUMPRODUCT($B${a}:$B${b}*({c}{a}:{c}{b}<>\"\")))"),
                              ("Rank (1 = best fit)", "=IF({c}17=\"\",\"\",COUNTIF($C$17:${l}$17,\">\"&{c}17)+1)")]):
    rr = 17 + k
    a = sc.cell(row=rr, column=1, value=lab); cf(a, bold=True); a.border = BORDER
    for j in range(CARS):
        col = L(3 + j)
        c = sc.cell(row=rr, column=3 + j, value=f.format(c=col, a=SR1, b=SR2, l=L(2 + CARS))); c.fill = GREY_FILL; c.border = BORDER
        cf(c, bold=True); c.alignment = Alignment(horizontal="center"); c.number_format = "0.00" if k == 0 else "0"
sc.conditional_formatting.add(f"C17:{L(2+CARS)}18", FormulaRule(formula=['C$18=1'], fill=GREEN_FILL))
sc.conditional_formatting.add(f"C17:{L(2+CARS)}17", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=5, color="84A98C"))
sc["A20"] = "Tip: score 'Total cost of ownership' using the ranking on Compare Cars (cheapest = 5)."; cf(sc["A20"], size=9, color="6B7280")
landscape(sc)

# ---- Test drive
title(td, "Test Drive & Inspection Checklist", "Mark each item Yes / No / N/A for every car you drive.")
widths(td, {"A": 6, "B": 52, **{L(3 + i): 14 for i in range(CARS)}})
header_row(td, 4, ["#", "Check"] + [f"Car {i+1}" for i in range(CARS)])
td.cell(row=5, column=2, value="Car name (from Compare Cars)"); cf(td["B5"], bold=True)
for j in range(CARS):
    c = td.cell(row=5, column=3 + j, value=f"=IF('{CMP}'!{L(2+j)}{R['name']}=\"\",\"\",'{CMP}'!{L(2+j)}{R['name']})")
    c.fill = GREY_FILL; c.border = BORDER; cf(c, bold=True); c.alignment = Alignment(horizontal="center", wrap_text=True)
td.row_dimensions[5].height = 30
items = {
    "Before you drive": ["Exterior: no dents, rust, mismatched paint or uneven panel gaps", "Tires: even wear, enough tread, matching brand",
                         "Glass & lights: no chips or cracks; all lights work", "Interior: seats, carpet and headliner in good shape",
                         "Easy to get in and out; good driving position", "Rear seat room for your passengers / car seats",
                         "Cargo space fits your stroller, gear or luggage", "Dashboard warning lights go off after start-up",
                         "Infotainment, phone pairing and USB ports work", "Heating and A/C blow hot and cold quickly"],
    "On the road": ["Smooth acceleration, no hesitation", "Brakes feel firm, car stops straight, no squeal or pulsing",
                    "Steering is straight, no pulling or vibration", "Transmission shifts smoothly", "Comfortable ride over bumps",
                    "Road and wind noise acceptable at highway speed", "Good visibility; mirrors and blind spots OK",
                    "Driver-assist features work as expected", "Parking is easy; camera / sensors work", "No odd noises, smells or smoke"],
    "Paperwork & questions": ["Vehicle history report checked (used cars)", "Service records available (used cars)",
                              "Independent mechanic inspection done (used cars)", "Open recalls checked by VIN",
                              "Warranty coverage and length confirmed", "Written out-the-door price received",
                              "All fees and add-ons explained line by line", "Financing APR compared with your bank / credit union",
                              "Insurance quote obtained for this exact car", "Return / cancellation policy understood"],
}
rr = 6; n = 1; first = 6
for sect, lst in items.items():
    c = td.cell(row=rr, column=2, value=sect); cf(c, bold=True, color=DARK); c.fill = CORN_FILL; td.cell(row=rr, column=1).fill = CORN_FILL
    for j in range(CARS): td.cell(row=rr, column=3 + j).fill = CORN_FILL
    rr += 1
    for it in lst:
        a = td.cell(row=rr, column=1, value=n); cf(a); a.border = BORDER; a.alignment = Alignment(horizontal="center")
        b = td.cell(row=rr, column=2, value=it); cf(b); b.border = BORDER; b.alignment = Alignment(wrap_text=True)
        for j in range(CARS):
            c = td.cell(row=rr, column=3 + j); c.fill = INPUT_FILL; c.border = BORDER; c.alignment = Alignment(horizontal="center")
        rr += 1; n += 1
lastitem = rr - 1
dv_list(td, '"Yes,No,N/A"', f"C{first}:{L(2+CARS)}{lastitem}")
samp = ["Yes"] * 18 + ["No", "Yes", "N/A", "N/A", "N/A", "Yes", "Yes", "Yes", "No", "Yes", "Yes", "Yes"]
k = 0
for row in range(first, lastitem + 1):
    if td.cell(row=row, column=1).value:
        td.cell(row=row, column=3, value=samp[k]); td.cell(row=row, column=4, value="Yes" if k < 20 else None); k += 1
for lab, f in [("Checked (Yes + N/A)", '=COUNTIF({c}{a}:{c}{b},"Yes")+COUNTIF({c}{a}:{c}{b},"N/A")'),
               ("Problems found (No)", '=COUNTIF({c}{a}:{c}{b},"No")'),
               ("Completion", '=({c}{t}+{c}{p})/30')]:
    rr += 0
    a = td.cell(row=rr + 1, column=2, value=lab); cf(a, bold=True); a.border = BORDER
    for j in range(CARS):
        col = L(3 + j)
        c = td.cell(row=rr + 1, column=3 + j, value=f.format(c=col, a=first, b=lastitem, t=lastitem + 2, p=lastitem + 3))
        c.fill = GREY_FILL; c.border = BORDER; cf(c, bold=True); c.alignment = Alignment(horizontal="center")
        if lab == "Completion": c.number_format = "0%"
    rr += 1
td.conditional_formatting.add(f"C{first}:{L(2+CARS)}{lastitem}", FormulaRule(formula=[f'C{first}="No"'], fill=RED_FILL))
td.conditional_formatting.add(f"C{first}:{L(2+CARS)}{lastitem}", FormulaRule(formula=[f'C{first}="Yes"'], fill=GREEN_FILL))
td.conditional_formatting.add(f"C{lastitem+3}:{L(2+CARS)}{lastitem+3}", FormulaRule(formula=[f'C{lastitem+3}>0'], fill=RED_FILL))
nr = lastitem + 6
td.cell(row=nr, column=2, value="Notes"); cf(td.cell(row=nr, column=2), bold=True)
for j in range(CARS):
    c = td.cell(row=nr + 1, column=3 + j); c.fill = INPUT_FILL; c.border = BORDER; c.alignment = Alignment(wrap_text=True, vertical="top")
td.row_dimensions[nr + 1].height = 80
td.page_setup.orientation = "portrait"; td.page_setup.fitToWidth = 1; td.page_setup.fitToHeight = 0
td.sheet_properties.pageSetUpPr.fitToPage = True
td.freeze_panes = "C6"

# ---- Dealer quotes
title(qt, "Dealer Quotes", "Ask every dealer for a written out-the-door price and log it here.")
widths(qt, {"A": 13, "B": 24, "C": 22, "D": 20, "E": 15, "F": 13, "G": 13, "H": 34})
header_row(qt, 4, ["Date", "Dealer", "Car (pick)", "Salesperson / contact", "Out-the-door quote", "Valid until", "Status", "Notes"])
Q1, Q2 = 5, 104
for row in range(Q1, Q2 + 1):
    for col in range(1, 9):
        c = qt.cell(row=row, column=col); c.border = BORDER; cf(c)
        c.fill = GREY_FILL if col == 7 else INPUT_FILL
    qt.cell(row=row, column=1).number_format = "mmm d, yyyy"; qt.cell(row=row, column=6).number_format = "mmm d, yyyy"
    qt.cell(row=row, column=5).number_format = MONEY
    qt.cell(row=row, column=7, value=f'=IF(OR(C{row}="",E{row}=""),"",IF(F{row}="","No expiry given",IF(F{row}<TODAY(),"Expired",IF(F{row}-TODAY()<=3,"Expires soon","Valid"))))')
dv_list(qt, NAMES, f"C{Q1}:C{Q2}")
today = dt.date.today()
qs = [(-6, "Northside Motors", 0, "J. Rivera", 27150, 8), (-4, "Lakeview Auto", 0, "M. Chen", 26890, 10),
      (-3, "Lakeview Auto", 1, "M. Chen", 33780, 12), (-2, "Valley Car Center", 2, "", 31420, 1), (-8, "Valley Car Center", 3, "T. Okafor", 28150, -1)]
names = ["Compact sedan LX", "Small SUV EX", "Hybrid hatchback", "Used SUV (3 yrs)"]
for i, (d, dealer, ci_, p, amt, v) in enumerate(qs):
    row = Q1 + i
    qt.cell(row=row, column=1, value=today + dt.timedelta(days=d)); qt.cell(row=row, column=2, value=dealer)
    qt.cell(row=row, column=3, value=names[ci_]); qt.cell(row=row, column=4, value=p or None)
    qt.cell(row=row, column=5, value=amt); qt.cell(row=row, column=6, value=today + dt.timedelta(days=v))
for s, fill in (("Expired", RED_FILL), ("Expires soon", AMBER_FILL), ("Valid", GREEN_FILL)):
    qt.conditional_formatting.add(f"G{Q1}:G{Q2}", FormulaRule(formula=[f'$G{Q1}="{s}"'], fill=fill))
qt["J4"] = "Best quote per car"; qt["J4"].font = font(False, bold=True, color="FFFFFF"); qt["J4"].fill = HEAD_FILL
qt["K4"] = "Lowest OTD"; qt["K4"].font = font(False, bold=True, color="FFFFFF"); qt["K4"].fill = HEAD_FILL
qt["L4"] = "# quotes"; qt["L4"].font = font(False, bold=True, color="FFFFFF"); qt["L4"].fill = HEAD_FILL
qt.column_dimensions["J"].width = 24; qt.column_dimensions["K"].width = 14; qt.column_dimensions["L"].width = 10
for j in range(CARS):
    row = 5 + j
    a = qt.cell(row=row, column=10, value=f"=IF('{CMP}'!{L(2+j)}{R['name']}=\"\",\"\",'{CMP}'!{L(2+j)}{R['name']})")
    b = qt.cell(row=row, column=11, value=f'=IF(OR(J{row}="",L{row}=0),"",_xlfn.AGGREGATE(15,6,$E${Q1}:$E${Q2}/(($C${Q1}:$C${Q2}=J{row})*($E${Q1}:$E${Q2}<>"")),1))')
    c = qt.cell(row=row, column=12, value=f'=IF(J{row}="","",COUNTIFS($C${Q1}:$C${Q2},J{row},$E${Q1}:$E${Q2},"<>"))')
    for x in (a, b, c): x.border = BORDER; x.fill = GREY_FILL; cf(x)
    b.number_format = MONEY
qt.freeze_panes = f"A{Q1}"
landscape(qt)

wb.active = 1
wb.save(OUT)
print("saved", OUT, R)
