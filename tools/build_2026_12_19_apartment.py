"""Apartment Hunting Comparison & Rent Affordability - Excel template (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, PatternFill, Font
from common import *

OUT = sys.argv[1]
NA = 15; A1 = 6; A2 = A1 + NA - 1
APT = "Apartments"; BUD = "Budget"; SCO = "Scorecard"; CHK = "'Viewing Checklist'"
MONEY = '"$"#,##0'; MONEY2 = '"$"#,##0.00'


def cellf(c, size=10, bold=False, color="374151"):
    c.font = font(False, size=size, bold=bold, color=color)


def grid(ws, r1, r2, c1, c2, inputs=(), fmt=None, center=()):
    for r in range(r1, r2 + 1):
        for cc in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=cc)
            cell.border = BORDER; cellf(cell)
            cell.alignment = Alignment(vertical="center", horizontal="center" if cc in center else None, wrap_text=False)
            if cc in inputs: cell.fill = INPUT_FILL
            elif cell.value is not None and str(cell.value).startswith("="): cell.fill = GREY_FILL
            if fmt and cc in fmt: cell.number_format = fmt[cc]


def dv_list(ws, formula, rng):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True); ws.add_data_validation(dv); dv.add(rng)


wb = Workbook()
hw = wb.active; hw.title = "How to Use"
bu = wb.create_sheet(BUD); ap = wb.create_sheet(APT); sc = wb.create_sheet(SCO)
ck = wb.create_sheet("Viewing Checklist"); cp = wb.create_sheet("Compare")

howto(hw, "Apartment Hunting Comparison & Rent Affordability - How to Use", [
    "## What's inside (6 sheets)",
    "How to Use: this page.",
    "Budget: your monthly income, target rent-to-income %, the landlord income rule in your area (for example 40x the monthly rent per year) and the savings you have for moving in. It works out the most you should spend per month.",
    "Apartments: one row per listing (up to 15). Rent plus utilities, parking, pet rent, internet and other fees = total monthly cost. Adds your commute cost for a 'true monthly cost', shows % of income, a budget check, whether you meet the landlord income rule, and the upfront cash needed to move in.",
    "Scorecard: rate each apartment 1-5 on up to 12 things that matter to you (location, light, kitchen, laundry, noise...). Set a weight for each. Weighted score out of 100 and rank are calculated.",
    "Viewing Checklist: 40 things to check at a viewing (water pressure, outlets, mold, pests, windows, cell signal, lease questions...). Mark OK / Issue for up to 6 apartments and see the number of issues found.",
    "Compare: every apartment side by side - true monthly cost, upfront cash vs your savings, total cost over the lease, score, rank, issues found, and a 'best value' pick.",
    "## Quick start",
    "1) Budget: enter your monthly gross (before-tax) income. Adjust the target % and the landlord rule to match your situation.",
    "2) Apartments: delete the example rows (select the cream cells and press Delete) and add listings as you find them. Unknown costs? Put your best estimate and update later.",
    "3) After each viewing, fill in the Scorecard and the Viewing Checklist (pick the apartment name at the top of a checklist column).",
    "4) Open Compare to see which apartment is the best fit for your budget and your priorities.",
    "## How the numbers work",
    "Total monthly = rent + utilities + parking + pet rent + internet + other monthly fees.",
    "True monthly = total monthly + commute cost per month (transit pass, gas, tolls - your estimate). Commute hours per month = one-way minutes x 2 x commute days / 60.",
    "Budget check: Within budget = total monthly is at or under your max; Stretch = up to 10% over; Over budget = more than 10% over.",
    "Landlord rule: many landlords require a yearly income of a multiple of the monthly rent (often 40x, but it varies). 'Meets income rule' compares your yearly income with rent x that multiple. Leave the multiple blank to skip it.",
    "Upfront cash = first month's rent + security deposit + application fee + broker / admin fee + pet deposit + moving cost. Add last month's rent to 'Other upfront' if the landlord asks for it.",
    "Total cost over lease = true monthly x lease months + non-refundable upfront costs (application, broker / admin fee, moving). Deposits are not counted because you should get them back.",
    "Weighted score = sum of (rating x weight) / (5 x sum of weights) x 100. Best value = highest score among apartments that are not over budget.",
    "## Requirements",
    "Microsoft Excel 2010 or newer (Windows or Mac), Excel for the web, Google Sheets (File > Import) or LibreOffice Calc. No macros. All example listings and numbers are made up. The 30% and 40x figures are common rules of thumb, not advice - use the numbers that fit you and your local market.",
])

# ---- Budget
title(bu, "Budget", "Cream cells are yours to edit.")
rows = [("Monthly gross income (household, before tax)", 6000, MONEY), ("Target: housing cost as % of gross income", 0.30, "0%"),
        ("Landlord income rule (yearly income = x times monthly rent)", 40, "0"), ("Savings available for moving in", 5000, MONEY),
        ("Commute days per month", 20, "0")]
for i, (k, v, f_) in enumerate(rows):
    r = 4 + i; bu.cell(row=r, column=1, value=k); bu.cell(row=r, column=2, value=v).number_format = f_
grid(bu, 4, 8, 1, 2, inputs=(2,))
bu["B4"].number_format = MONEY; bu["B5"].number_format = "0%"; bu["B7"].number_format = MONEY
header_row(bu, 10, ["Result", "Amount"])
res = [("Max monthly housing cost at your target %", "=IF(B4=\"\",\"\",B4*B5)"),
       ("Max rent under the landlord income rule", '=IF(OR(B4="",N(B6)=0),"",B4*12/B6)'),
       ("Your max monthly housing cost (lower of the two)", '=IF(B11="","",IF(B12="",B11,MIN(B11,B12)))'),
       ("Yearly income", '=IF(B4="","",B4*12)')]
for i, (k, v) in enumerate(res):
    r = 11 + i; bu.cell(row=r, column=1, value=k); bu.cell(row=r, column=2, value=v)
grid(bu, 11, 14, 1, 2, fmt={2: MONEY})
for r in range(4, 15): bu.cell(row=r, column=1).font = font(False, bold=True)
bu["B13"].fill = CORN_FILL; bu["B13"].font = font(False, bold=True, size=12, color=DARK)
bu["A16"] = "30% of gross income and 40x rent are common rules of thumb. Use what fits your situation and your local market."
bu["A16"].font = font(False, size=9, italic=True, color="6B7280")
widths(bu, {"A": 56, "B": 16}); landscape(bu)
MAXH = "%s!$B$13" % BUD

# ---- Apartments
title(ap, "Apartments", "One row per listing. Cream = your input, grey = calculated.")
cols = ["#", "Name / address", "Listing link", "Neighborhood", "Beds", "Baths", "Sq ft", "Rent", "Utilities (est.)", "Parking",
        "Pet rent", "Internet", "Other monthly fees", "Total monthly", "Rent per sq ft", "% of income", "Budget check",
        "Meets income rule?", "Commute (min, one way)", "Commute cost / month", "Commute hours / month", "True monthly cost",
        "Lease (months)", "Security deposit", "Application fee", "Broker / admin fee", "Pet deposit", "Moving cost (est.)",
        "Other upfront", "Upfront cash needed", "Status", "Viewing date", "Available from", "Notes"]
C = {name: CL(i + 1) for i, name in enumerate(cols)}
header_row(ap, 5, cols)
d0 = dt.date(2027, 1, 1)
apts = [("Maple Court #3B", "", "Riverside", 1, 1, 650, 1550, 120, 0, 0, 60, 15, 25, 90, 12, 1550, 50, 0, 0, 600, 0, "Viewed", 8, 31),
        ("Oak Street Lofts 210", "", "Downtown", 1, 1, 720, 1825, 90, 150, 0, 0, 45, 10, 40, 12, 1825, 75, 300, 0, 450, 0, "Applied", 9, 45),
        ("Pine View Apts 5", "", "Northside", 2, 1, 900, 1700, 160, 0, 35, 55, 0, 40, 160, 12, 1700, 40, 0, 300, 700, 0, "Viewed", 10, 59),
        ("Cedar Row Townhouse", "", "Westgate", 2, 1.5, 1050, 2150, 180, 0, 0, 60, 25, 30, 120, 12, 2150, 60, 0, 0, 800, 0, "To view", 14, 59)]
inputs_cols = ["Name / address", "Listing link", "Neighborhood", "Beds", "Baths", "Sq ft", "Rent", "Utilities (est.)", "Parking",
               "Pet rent", "Internet", "Other monthly fees", "Commute (min, one way)", "Commute cost / month", "Lease (months)",
               "Security deposit", "Application fee", "Broker / admin fee", "Pet deposit", "Moving cost (est.)", "Other upfront",
               "Status", "Viewing date", "Available from", "Notes"]
for i in range(NA):
    r = A1 + i
    ap.cell(row=r, column=1, value='=IF(B%d="","",ROW()-%d)' % (r, A1 - 1))
    if i < len(apts):
        a = apts[i]
        vals = dict(zip(["Name / address", "Listing link", "Neighborhood", "Beds", "Baths", "Sq ft", "Rent", "Utilities (est.)",
                         "Parking", "Pet rent", "Internet", "Other monthly fees", "Commute (min, one way)", "Commute cost / month",
                         "Lease (months)", "Security deposit", "Application fee", "Broker / admin fee", "Pet deposit",
                         "Moving cost (est.)", "Other upfront", "Status", "Viewing date", "Available from"], a))
        vals["Viewing date"] = d0 + dt.timedelta(days=vals["Viewing date"]); vals["Available from"] = d0 + dt.timedelta(days=vals["Available from"])
        for k, v in vals.items():
            if v != "" and not (v == 0 and k in ("Other upfront",)):
                ap[C[k] + str(r)] = v
    g = lambda k: C[k] + str(r)
    ap[g("Total monthly")] = '=IF(%s="","",%s+N(%s)+N(%s)+N(%s)+N(%s)+N(%s))' % (g("Rent"), g("Rent"), g("Utilities (est.)"), g("Parking"), g("Pet rent"), g("Internet"), g("Other monthly fees"))
    ap[g("Rent per sq ft")] = '=IF(OR(%s="",N(%s)=0),"",%s/%s)' % (g("Rent"), g("Sq ft"), g("Rent"), g("Sq ft"))
    ap[g("% of income")] = '=IF(OR(%s="",N(%s!$B$4)=0),"",%s/%s!$B$4)' % (g("Total monthly"), BUD, g("Total monthly"), BUD)
    ap[g("Budget check")] = '=IF(OR(%s="",%s=""),"",IF(%s<=%s,"Within budget",IF(%s<=%s*1.1,"Stretch","Over budget")))' % (g("Total monthly"), MAXH, g("Total monthly"), MAXH, g("Total monthly"), MAXH)
    ap[g("Meets income rule?")] = '=IF(OR(%s="",N(%s!$B$6)=0,N(%s!$B$4)=0),"",IF(%s!$B$4*12>=%s*%s!$B$6,"Yes","No"))' % (g("Rent"), BUD, BUD, BUD, g("Rent"), BUD)
    ap[g("Commute hours / month")] = '=IF(%s="","",%s*2*N(%s!$B$8)/60)' % (g("Commute (min, one way)"), g("Commute (min, one way)"), BUD)
    ap[g("True monthly cost")] = '=IF(%s="","",%s+N(%s))' % (g("Total monthly"), g("Total monthly"), g("Commute cost / month"))
    ap[g("Upfront cash needed")] = '=IF(%s="","",%s+N(%s)+N(%s)+N(%s)+N(%s)+N(%s)+N(%s))' % (g("Rent"), g("Rent"), g("Security deposit"), g("Application fee"), g("Broker / admin fee"), g("Pet deposit"), g("Moving cost (est.)"), g("Other upfront"))
inp_idx = tuple(cols.index(k) + 1 for k in inputs_cols)
money_cols = ["Rent", "Utilities (est.)", "Parking", "Pet rent", "Internet", "Other monthly fees", "Total monthly", "Commute cost / month",
              "True monthly cost", "Security deposit", "Application fee", "Broker / admin fee", "Pet deposit", "Moving cost (est.)", "Other upfront", "Upfront cash needed"]
fmt = {cols.index(k) + 1: MONEY for k in money_cols}
fmt.update({cols.index("Rent per sq ft") + 1: MONEY2, cols.index("% of income") + 1: "0%", cols.index("Commute hours / month") + 1: "0.0",
            cols.index("Viewing date") + 1: "mmm d", cols.index("Available from") + 1: "mmm d", cols.index("Sq ft") + 1: "#,##0"})
center = tuple(cols.index(k) + 1 for k in ["#", "Beds", "Baths", "Budget check", "Meets income rule?", "% of income", "Status", "Viewing date", "Available from", "Lease (months)", "Commute (min, one way)"])
grid(ap, A1, A2, 1, len(cols), inputs=inp_idx, fmt=fmt, center=center)
dv_list(ap, '"To view,Viewed,Applied,Approved,Declined,Not interested,Signed"', "%s%d:%s%d" % (C["Status"], A1, C["Status"], A2))
BC = C["Budget check"]
ap.conditional_formatting.add("%s%d:%s%d" % (BC, A1, BC, A2), FormulaRule(formula=['$%s%d="Within budget"' % (BC, A1)], fill=GREEN_FILL))
ap.conditional_formatting.add("%s%d:%s%d" % (BC, A1, BC, A2), FormulaRule(formula=['$%s%d="Stretch"' % (BC, A1)], fill=AMBER_FILL))
ap.conditional_formatting.add("%s%d:%s%d" % (BC, A1, BC, A2), FormulaRule(formula=['$%s%d="Over budget"' % (BC, A1)], fill=RED_FILL, font=Font(bold=True, color="991B1B")))
MI = C["Meets income rule?"]
ap.conditional_formatting.add("%s%d:%s%d" % (MI, A1, MI, A2), FormulaRule(formula=['$%s%d="No"' % (MI, A1)], fill=RED_FILL))
w = {"A": 4, "B": 24, "C": 14, "D": 13}
for k in cols[4:]: w[C[k]] = 11
w[C["Budget check"]] = 13; w[C["Notes"]] = 28; w[C["Status"]] = 12
widths(ap, w)
ap.freeze_panes = "C6"; ap.auto_filter.ref = "A5:%s%d" % (C["Notes"], A2); landscape(ap); ap.print_title_rows = "5:5"
ap["H3"] = "Your max monthly housing cost:"; ap["H3"].font = font(False, bold=True); ap["N3"] = "=%s" % MAXH
ap["N3"].number_format = MONEY; ap["N3"].font = font(False, bold=True, color=DARK); ap["N3"].fill = CORN_FILL

def aref(col, i):  # apartment i (0-based) column value
    return "%s!$%s$%d" % (APT, C[col], A1 + i)

# ---- Scorecard
title(sc, "Scorecard", "Rate each apartment 1 (poor) to 5 (great). Weight = how much that item matters to you (0-5).")
header_row(sc, 5, ["What matters", "Weight"] + ['=IF(%s="","",%s)' % (aref("Name / address", i), aref("Name / address", i)) for i in range(NA)])
crit = [("Price / value for money", 5), ("Location & neighborhood", 4), ("Commute", 4), ("Space & layout", 3), ("Natural light", 3),
        ("Kitchen", 2), ("Laundry (in-unit / on-site)", 3), ("Feels safe", 5), ("Quiet / noise level", 3), ("Landlord / management", 3),
        ("Amenities (gym, outdoor, storage)", 1), ("Pet / parking policy fits", 2)]
ratings = [[4, 2, 4, 2], [3, 5, 3, 4], [4, 5, 3, 4], [3, 3, 5, 5], [4, 5, 2, 4], [3, 4, 3, 4], [2, 4, 5, 5], [4, 5, 4, 4],
           [3, 2, 4, 4], [4, 3, 3, None], [2, 5, 2, 3], [5, 4, 4, 5]]
for j, (cname, wt) in enumerate(crit):
    r = 6 + j
    sc.cell(row=r, column=1, value=cname); sc.cell(row=r, column=2, value=wt)
    for i in range(NA):
        if i < 4 and ratings[j][i] is not None: sc.cell(row=r, column=3 + i, value=ratings[j][i])
SR2 = 6 + len(crit) - 1
grid(sc, 6, SR2, 1, 2 + NA, inputs=tuple(range(1, 3 + NA)), center=tuple(range(2, 3 + NA)))
rs = SR2 + 1; rk = SR2 + 2; rc = SR2 + 3
sc.cell(row=rs, column=1, value="Weighted score (out of 100)"); sc.cell(row=rk, column=1, value="Rank"); sc.cell(row=rc, column=1, value="Items rated")
for i in range(NA):
    L = CL(3 + i)
    sc.cell(row=rs, column=3 + i, value='=IF(OR(%s5="",COUNT(%s6:%s%d)=0),"",SUMPRODUCT($B$6:$B$%d,%s6:%s%d)/(5*SUMPRODUCT($B$6:$B$%d*(%s6:%s%d<>"")))*100)'
            % (L, L, L, SR2, SR2, L, L, SR2, SR2, L, L, SR2))
    sc.cell(row=rk, column=3 + i, value='=IF(%s%d="","",RANK(%s%d,$C$%d:$%s$%d))' % (L, rs, L, rs, rs, CL(2 + NA), rs))
    sc.cell(row=rc, column=3 + i, value='=IF(%s5="","",COUNT(%s6:%s%d)&" / %d")' % (L, L, L, SR2, len(crit)))
grid(sc, rs, rc, 1, 2 + NA, center=tuple(range(3, 3 + NA)), fmt={k: "0" for k in range(3, 3 + NA)})
for c in range(1, 3 + NA):
    sc.cell(row=rs, column=c).font = font(False, bold=True, size=11, color=DARK)
sc.conditional_formatting.add("C%d:%s%d" % (rk, CL(2 + NA), rk), FormulaRule(formula=['C%d=1' % rk], fill=GREEN_FILL, font=Font(bold=True, color="166534")))
dvw = DataValidation(type="whole", operator="between", formula1="0", formula2="5", allow_blank=True); sc.add_data_validation(dvw)
dvw.add("B6:%s%d" % (CL(2 + NA), SR2))
sc["A%d" % (rc + 2)] = "Unrated items (blank cells) are left out of that apartment's score, so a score stays fair while you are still filling it in."
sc["A%d" % (rc + 2)].font = font(False, size=9, italic=True, color="6B7280")
widths(sc, {"A": 32, "B": 8, **{CL(3 + i): 13 for i in range(NA)}})
for c in range(3, 3 + NA): sc.cell(row=5, column=c).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
sc.row_dimensions[5].height = 44
sc.freeze_panes = "C6"; landscape(sc)

# ---- Viewing Checklist
title(ck, "Viewing Checklist", "Pick an apartment at the top of each column, then mark OK or Issue for each item.")
NC = 6
header_row(ck, 5, ["Area", "Check"] + ["Apartment %d" % (k + 1) for k in range(NC)])
ck.cell(row=4, column=1, value="Apartment (pick) ->").font = font(False, bold=True)
picks = ["Maple Court #3B", "Oak Street Lofts 210", "Pine View Apts 5", None, None, None]
for k in range(NC):
    c = ck.cell(row=4, column=3 + k, value=picks[k]); c.fill = INPUT_FILL; c.border = BORDER
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); cellf(c, bold=True)
ck.row_dimensions[4].height = 34
dv_list(ck, "%s!$B$%d:$B$%d" % (APT, A1, A2), "C4:%s4" % CL(2 + NC))
items = [
    ("Water & plumbing", ["Water pressure in shower and sinks", "Hot water arrives quickly", "No leaks under sinks", "Toilet flushes and refills properly", "Drains run freely"]),
    ("Electrical", ["Enough outlets in each room", "Lights and switches work", "Cell signal is good inside", "Internet providers available", "Breaker panel inside the unit or easy to reach"]),
    ("Kitchen", ["Stove / oven works", "Fridge cold, freezer freezes", "Enough cabinet and counter space", "Range hood / ventilation works"]),
    ("Heating & cooling", ["Heating works (test it)", "Air conditioning works or allowed", "Windows open, close and lock", "No drafts around windows and doors"]),
    ("Damp, mold & pests", ["No mold or musty smell (bathroom, closets)", "No water stains on ceilings or walls", "No signs of pests (droppings, traps)"]),
    ("Light & noise", ["Good natural light", "Quiet at viewing time (traffic, neighbors)", "Walls and floors not thin (ask neighbors if you can)", "Blinds or curtains provided"]),
    ("Safety & building", ["Smoke and CO detectors present", "Secure front door and building entry", "Well-lit entrance, halls and parking", "Clean common areas", "Laundry and trash areas usable"]),
    ("Lease questions", ["Which utilities are included?", "Is renters insurance required?", "Pet policy, pet rent and deposit", "Parking cost and guest parking",
                         "Who handles repairs and how fast?", "Lease length and renewal / rent increase terms", "Early termination / sublet rules",
                         "Move-in costs and when they are due", "Any move-in damage noted in writing?", "Guest, smoking and noise rules"]),
]
r = 6
ex_marks = {0: ("OK", "OK", "Issue"), 1: ("OK", "OK", "OK"), 6: ("Issue", "OK", "OK"), 16: ("OK", "Issue", "OK"), 19: ("OK", "OK", "Issue"), 22: ("OK", "Issue", "OK")}
n = 0
for area, lst in items:
    for it_ in lst:
        ck.cell(row=r, column=1, value=area); ck.cell(row=r, column=2, value=it_)
        if n in ex_marks:
            for k, v in enumerate(ex_marks[n]): ck.cell(row=r, column=3 + k, value=v)
        r += 1; n += 1
K2 = r - 1
grid(ck, 6, K2, 1, 2 + NC, inputs=tuple(range(3, 3 + NC)), center=tuple(range(3, 3 + NC)))
dv_list(ck, '"OK,Issue,N/A"', "C6:%s%d" % (CL(2 + NC), K2))
ck.conditional_formatting.add("C6:%s%d" % (CL(2 + NC), K2), FormulaRule(formula=['C6="Issue"'], fill=RED_FILL, font=Font(bold=True, color="991B1B")))
ck.conditional_formatting.add("C6:%s%d" % (CL(2 + NC), K2), FormulaRule(formula=['C6="OK"'], fill=GREEN_FILL))
ck.cell(row=K2 + 1, column=2, value="Issues found"); ck.cell(row=K2 + 2, column=2, value="Items checked")
for k in range(NC):
    L = CL(3 + k)
    ck.cell(row=K2 + 1, column=3 + k, value='=IF(%s4="","",COUNTIF(%s6:%s%d,"Issue"))' % (L, L, L, K2))
    ck.cell(row=K2 + 2, column=3 + k, value='=IF(%s4="","",COUNTA(%s6:%s%d)&" / %d")' % (L, L, L, K2, K2 - 5))
grid(ck, K2 + 1, K2 + 2, 2, 2 + NC, center=tuple(range(3, 3 + NC)))
for c in range(2, 3 + NC): ck.cell(row=K2 + 1, column=c).font = font(False, bold=True)
widths(ck, {"A": 18, "B": 46, **{CL(3 + k): 15 for k in range(NC)}})
ck.freeze_panes = "C6"; landscape(ck); ck.print_title_rows = "4:5"
ISS = "%s!$C$%d:$%s$%d" % (CHK, K2 + 1, CL(2 + NC), K2 + 1); PICK = "%s!$C$4:$%s$4" % (CHK, CL(2 + NC))

# ---- Compare
title(cp, "Compare", "All apartments side by side. Everything here is calculated - edit the other sheets.")
hdr = ["Apartment", "Status", "Total monthly", "True monthly (incl. commute)", "% of income", "Budget check", "Upfront cash",
       "Savings after move-in", "Total cost over lease", "Score (out of 100)", "Score rank", "Cost rank (true monthly)", "Issues found", "Pick"]
header_row(cp, 7, hdr)
cp["A4"] = "Best value (highest score, not over budget):"; cp["A4"].font = font(False, bold=True)
cp["A5"] = "Lowest true monthly cost:"; cp["A5"].font = font(False, bold=True)
for i in range(NA):
    r = 8 + i
    nm = aref("Name / address", i)
    cp.cell(row=r, column=1, value='=IF(%s="","",%s)' % (nm, nm))
    cp.cell(row=r, column=2, value='=IF(A%d="","",IF(%s="","",%s))' % (r, aref("Status", i), aref("Status", i)))
    cp.cell(row=r, column=3, value='=IF(A%d="","",%s)' % (r, aref("Total monthly", i)))
    cp.cell(row=r, column=4, value='=IF(A%d="","",%s)' % (r, aref("True monthly cost", i)))
    cp.cell(row=r, column=5, value='=IF(A%d="","",%s)' % (r, aref("% of income", i)))
    cp.cell(row=r, column=6, value='=IF(A%d="","",%s)' % (r, aref("Budget check", i)))
    cp.cell(row=r, column=7, value='=IF(A%d="","",%s)' % (r, aref("Upfront cash needed", i)))
    cp.cell(row=r, column=8, value='=IF(OR(A%d="",G%d=""),"",N(%s!$B$7)-G%d)' % (r, r, BUD, r))
    cp.cell(row=r, column=9, value='=IF(OR(A%d="",D%d=""),"",D%d*IF(N(%s)=0,12,%s)+N(%s)+N(%s)+N(%s))'
            % (r, r, r, aref("Lease (months)", i), aref("Lease (months)", i), aref("Application fee", i), aref("Broker / admin fee", i), aref("Moving cost (est.)", i)))
    cp.cell(row=r, column=10, value='=IF(A%d="","",%s!%s%d)' % (r, SCO, CL(3 + i), rs))
    cp.cell(row=r, column=11, value='=IF(OR(A%d="",J%d=""),"",RANK(J%d,$J$8:$J$%d))' % (r, r, r, 7 + NA))
    cp.cell(row=r, column=12, value='=IF(OR(A%d="",D%d=""),"",RANK(D%d,$D$8:$D$%d,1))' % (r, r, r, 7 + NA))
    cp.cell(row=r, column=13, value='=IF(A%d="","",IFERROR(INDEX(%s,MATCH(A%d,%s,0)),"not checked"))' % (r, ISS, r, PICK))
    cp.cell(row=r, column=15, value='=IF(OR(A%d="",J%d="",F%d="Over budget"),-1,J%d+ROW()/100000)' % (r, r, r, r))
    cp.cell(row=r, column=14, value='=IF(A%d="","",IF(AND(O%d>=0,O%d=MAX($O$8:$O$%d)),"Best value",IF(D%d=MIN($D$8:$D$%d),"Cheapest","")))' % (r, r, r, 7 + NA, r, 7 + NA))
grid(cp, 8, 7 + NA, 1, 14, center=(2, 5, 6, 10, 11, 12, 13, 14),
     fmt={3: MONEY, 4: MONEY, 5: "0%", 7: MONEY, 8: MONEY, 9: MONEY, 10: "0"})
for r in range(8, 8 + NA): cp.cell(row=r, column=15).font = font(False, size=8, color="9CA3AF")
cp.column_dimensions["O"].hidden = True
cp["D4"] = '=IF(MAX(O8:O%d)<0,"-",INDEX(A8:A%d,MATCH(MAX(O8:O%d),O8:O%d,0)))' % (7 + NA, 7 + NA, 7 + NA, 7 + NA)
cp["D5"] = '=IF(COUNT(D8:D%d)=0,"-",INDEX(A8:A%d,MATCH(MIN(D8:D%d),D8:D%d,0)))' % (7 + NA, 7 + NA, 7 + NA, 7 + NA)
cp.merge_cells("D4:G4"); cp.merge_cells("D5:G5")
for rr in (4, 5):
    for cc in "EFG": cp["%s%d" % (cc, rr)].fill = CORN_FILL
for a in ("D4", "D5"): cp[a].font = font(False, bold=True, size=12, color=DARK); cp[a].fill = CORN_FILL
cp.conditional_formatting.add("F8:F%d" % (7 + NA), FormulaRule(formula=['$F8="Within budget"'], fill=GREEN_FILL))
cp.conditional_formatting.add("F8:F%d" % (7 + NA), FormulaRule(formula=['$F8="Stretch"'], fill=AMBER_FILL))
cp.conditional_formatting.add("F8:F%d" % (7 + NA), FormulaRule(formula=['$F8="Over budget"'], fill=RED_FILL))
cp.conditional_formatting.add("H8:H%d" % (7 + NA), FormulaRule(formula=['AND(ISNUMBER($H8),$H8<0)'], fill=RED_FILL, font=Font(bold=True, color="991B1B")))
cp.conditional_formatting.add("N8:N%d" % (7 + NA), FormulaRule(formula=['$N8="Best value"'], fill=GREEN_FILL, font=Font(bold=True, color="166534")))
cp.conditional_formatting.add("N8:N%d" % (7 + NA), FormulaRule(formula=['$N8="Cheapest"'], fill=BLUE_FILL))
widths(cp, {"A": 24, "B": 11, "C": 12, "D": 14, "E": 10, "F": 13, "G": 12, "H": 13, "I": 14, "J": 11, "K": 9, "L": 11, "M": 11, "N": 11})
cp.row_dimensions[7].height = 44
cp.freeze_panes = "B8"; landscape(cp); cp.print_area = "A1:N%d" % (7 + NA)

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
wb.move_sheet("Compare", offset=-(len(wb.sheetnames) - 3))
wb.save(OUT + "/apartment-hunting-comparison-rent-affordability.xlsx")
print("ok", wb.sheetnames)
