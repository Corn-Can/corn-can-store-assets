"""Weight Loss Tracker (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment
from common import *

OUT = sys.argv[1]
D = dt.date
NW = 260   # weigh-in rows
NM = 60    # measurement rows
NMS = 15   # milestone rows
W1, WL = 5, 5 + NW - 1
NUM = '0.0'
wb = Workbook()
hw = wb.active; hw.title = "How to Use"
howto(hw, "Weight Loss Tracker – How to Use", [
    "## What this file does",
    "Log your weigh-ins and body measurements, break a big goal into smaller milestones with your own rewards, and see your progress on a dashboard with a weight-over-time chart.",
    "Light-yellow cells are for your input. White cells contain formulas – please don't type over them.",
    "## 1. Settings",
    "Enter your name (optional), the unit you use (lbs or kg – it's only a label, no conversion), your start date, start weight, goal weight, an optional target date, and a milestone step (for example 5 lbs or 2 kg).",
    "This tracker is designed for a goal weight that is LOWER than your start weight.",
    "## 2. Weigh-Ins",
    "Add one row per weigh-in (daily or weekly – your choice), top to bottom with no blank rows in between. Change since last weigh-in, total change, remaining to goal and % of goal reached calculate automatically. Space for 260 weigh-ins.",
    "Tip: weigh in at the same time of day for more consistent numbers.",
    "## 3. Measurements",
    "Optional: record waist, hips, chest, upper arm and thigh (any unit, e.g. in or cm) every few weeks. The Dashboard compares your first and latest entries.",
    "## 4. Milestones",
    "Milestones are created automatically from your start weight, goal weight and milestone step. The date you first reached each one fills in by itself. Type a small reward for each milestone in the yellow column.",
    "## 5. Dashboard",
    "Shows current weight, total change, remaining to goal, progress %, average change per week, lowest weight, milestones reached, an estimated goal date at your current average pace, measurement changes and a chart of your weigh-ins against your goal line. The chart covers your first 52 weigh-ins (one year of weekly weigh-ins); the goal line comes from a hidden helper sheet named ChartData – leave it as is.",
    "The estimated goal date is a simple projection of your past average – it is not a prediction or a promise.",
    "## Tips",
    "Sample data is for demonstration – select the yellow cells and press Delete to clear them. Don't delete whole rows or columns, or formulas may break.",
    "This is a personal record-keeping tool, not medical or nutrition advice. Talk to a qualified health professional about what goal and pace are right for you.",
    "Works in Microsoft Excel 2019 / 2021 / Microsoft 365 (Windows/Mac), Excel for the web, Google Sheets and LibreOffice Calc 6+.",
    "Made by Corn_Can. For personal use – please don't resell or share the file.",
])

# Settings
st = wb.create_sheet("Settings")
title(st, "Settings", "Your starting point and goal. Yellow cells are inputs.")
rows = [("Name (optional)", "Jordan", None), ("Unit (label only)", "lbs", None),
        ("Start date", D(2027, 1, 4), "mmm d, yyyy"), ("Start weight", 198, NUM),
        ("Goal weight", 175, NUM), ("Target date (optional)", D(2027, 6, 30), "mmm d, yyyy"),
        ("Milestone step", 5, NUM)]
for i, (k, v, f) in enumerate(rows):
    a = st.cell(4 + i, 1, k); a.font = font(bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = st.cell(4 + i, 2, v); b.fill = INPUT_FILL; b.border = BORDER
    if f: b.number_format = f
dv = DataValidation(type="list", formula1='"lbs,kg"', allow_blank=False); st.add_data_validation(dv); dv.add("B5")
st["A12"] = "Total to lose"; st["B12"] = "=IF(AND(ISNUMBER(B7),ISNUMBER(B8)),B7-B8,\"\")"
st["A13"] = "Weeks to target date"; st["B13"] = '=IF(AND(ISNUMBER(B6),ISNUMBER(B9)),ROUND((B9-B6)/7,1),"")'
st["A14"] = "Needed per week to hit target date"; st["B14"] = '=IF(AND(ISNUMBER(B12),N(B13)>0),ROUND(B12/B13,2),"")'
for r in (12, 13, 14):
    st.cell(r, 1).font = font(bold=True); st.cell(r, 1).fill = CORN_FILL; st.cell(r, 1).border = BORDER
    st.cell(r, 2).border = BORDER; st.cell(r, 2).font = font(bold=True); st.cell(r, 2).number_format = "0.0#"
widths(st, {"A": 36, "B": 18, "C": 40})
st["C14"] = "(average needed – for reference only)"; st["C14"].font = font(size=9, italic=True, color="6B7280")

# Weigh-Ins
wi = wb.create_sheet("Weigh-Ins")
title(wi, "Weigh-Ins", "One row per weigh-in, top to bottom, no blank rows in between.")
heads = ["Date", "Weight", "Change since last", "Total change", "Remaining to goal", "% of goal reached", "Notes"]
header_row(wi, 4, heads)
sample = [(D(2027, 1, 4), 198, "Starting point"), (D(2027, 1, 11), 196.4, ""), (D(2027, 1, 18), 195.2, "Walked 4x this week"),
          (D(2027, 1, 25), 194.8, ""), (D(2027, 2, 1), 192.9, ""), (D(2027, 2, 8), 191.6, "Hit first milestone soon")]
for i in range(NW):
    r = W1 + i
    a = wi.cell(r, 1); a.number_format = "mmm d, yyyy"; a.fill = INPUT_FILL
    b = wi.cell(r, 2); b.number_format = NUM; b.fill = INPUT_FILL
    g = wi.cell(r, 7); g.fill = INPUT_FILL
    if i < len(sample):
        a.value, b.value, g.value = sample[i]
    wi.cell(r, 3, '=IF(OR(B%d="",B%d=""),"",B%d-B%d)' % (r, r - 1, r, r - 1) if i else '=""')
    wi.cell(r, 4, '=IF(OR(B%d="",NOT(ISNUMBER(Settings!$B$7))),"",B%d-Settings!$B$7)' % (r, r))
    wi.cell(r, 5, '=IF(OR(B%d="",NOT(ISNUMBER(Settings!$B$8))),"",MAX(0,B%d-Settings!$B$8))' % (r, r))
    wi.cell(r, 6, '=IF(OR(B%d="",N(Settings!$B$12)<=0),"",MAX(0,MIN(1,(Settings!$B$7-B%d)/Settings!$B$12)))' % (r, r))
    for c in range(1, 8):
        wi.cell(r, c).border = BORDER
    for c in (3, 4, 5): wi.cell(r, c).number_format = '+0.0;-0.0;0.0'
    wi.cell(r, 5).number_format = NUM
    wi.cell(r, 6).number_format = "0%"
rngC = "C%d:D%d" % (W1, WL)
wi.conditional_formatting.add(rngC, FormulaRule(formula=['AND(ISNUMBER(C%d),C%d<0)' % (W1, W1)], fill=GREEN_FILL))
wi.conditional_formatting.add(rngC, FormulaRule(formula=['AND(ISNUMBER(C%d),C%d>0)' % (W1, W1)], fill=AMBER_FILL))
wi.conditional_formatting.add("F%d:F%d" % (W1, WL), DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="F2C14E"))
widths(wi, {"A": 15, "B": 11, "C": 13, "D": 13, "E": 13, "F": 13, "G": 36})
wi.freeze_panes = "A5"

# Measurements
ms = wb.create_sheet("Measurements")
title(ms, "Body Measurements", "Optional – measure every 2–4 weeks, same spot each time (any unit).")
header_row(ms, 4, ["Date", "Waist", "Hips", "Chest", "Upper arm", "Thigh", "Notes"])
msamp = [(D(2027, 1, 4), 40, 43, 44, 14, 25, "Start"), (D(2027, 1, 25), 39.25, 42.5, 43.5, 13.75, 24.75, ""),
         (D(2027, 2, 15), 38.5, 42, 43, 13.5, 24.5, "")]
for i in range(NM):
    r = 5 + i
    for c in range(1, 8):
        cell = ms.cell(r, c); cell.fill = INPUT_FILL; cell.border = BORDER
        if 2 <= c <= 6: cell.number_format = "0.0#"
    ms.cell(r, 1).number_format = "mmm d, yyyy"
    if i < len(msamp):
        for c, v in enumerate(msamp[i], 1): ms.cell(r, c, v)
widths(ms, {"A": 15, "B": 11, "C": 11, "D": 11, "E": 11, "F": 11, "G": 34})
ms.freeze_panes = "A5"

# Milestones
mi = wb.create_sheet("Milestones")
title(mi, "Milestones & Rewards", "Built from your start weight, goal and milestone step. Add a reward for each.")
header_row(mi, 4, ["#", "Milestone weight", "Total lost at milestone", "Date first reached", "Status", "My reward"])
mi["H4"] = "Milestones needed"; mi["H4"].font = font(bold=True)
mi["I4"] = '=IF(AND(N(Settings!B12)>0,N(Settings!B10)>0),ROUNDUP(Settings!B12/Settings!B10,0),0)'
rewards = ["New water bottle", "Movie night", "New workout playlist + headphones", "New running shoes", "Weekend day trip"]
WD, WW = "'Weigh-Ins'!$A$%d:$A$%d" % (W1, WL), "'Weigh-Ins'!$B$%d:$B$%d" % (W1, WL)
for k in range(1, NMS + 1):
    r = 4 + k
    mi.cell(r, 1, '=IF(%d<=$I$4,%d,"")' % (k, k))
    mi.cell(r, 2, '=IF(A%d="","",IF(%d<$I$4,Settings!$B$7-%d*Settings!$B$10,Settings!$B$8))' % (r, k, k))
    mi.cell(r, 3, '=IF(B%d="","",Settings!$B$7-B%d)' % (r, r))
    mi.cell(r, 4, '=IF(B%d="","",IF(COUNTIFS(%s,"<="&B%d)=0,"",_xlfn.MINIFS(%s,%s,"<="&B%d)))' % (r, WW, r, WD, WW, r))
    mi.cell(r, 5, '=IF(B%d="","",IF(D%d<>"","Reached ✓",ROUND(MAX(0,INDEX(%s,MAX(1,COUNT(%s)))-B%d),1)&" "&Settings!$B$5&" to go"))' % (r, r, WW, WW, r))
    rw = mi.cell(r, 6, rewards[k - 1] if k <= len(rewards) else None); rw.fill = INPUT_FILL
    for c in range(1, 7): mi.cell(r, c).border = BORDER
    mi.cell(r, 2).number_format = NUM; mi.cell(r, 3).number_format = NUM; mi.cell(r, 4).number_format = "mmm d, yyyy"
    mi.cell(r, 1).alignment = Alignment(horizontal="center")
mi.conditional_formatting.add("A5:F%d" % (4 + NMS), FormulaRule(formula=['$E5="Reached ✓"'], fill=GREEN_FILL))
widths(mi, {"A": 6, "B": 17, "C": 20, "D": 18, "E": 18, "F": 34, "H": 18, "I": 6})

# Dashboard
db = wb.create_sheet("Dashboard", 1)
title(db, "Weight Loss Dashboard", "Everything updates automatically from Settings, Weigh-Ins, Measurements and Milestones.")
n = "COUNT(%s)" % WW
kpi = [
    ("Start weight", "=Settings!B7", NUM),
    ("Current weight (latest)", '=IF(%s=0,"",INDEX(%s,%s))' % (n, WW, n), NUM),
    ("Goal weight", "=Settings!B8", NUM),
    ("Total change", '=IF(B6="","",B6-B5)', '+0.0;-0.0;0.0'),
    ("Remaining to goal", '=IF(B6="","",MAX(0,B6-B7))', NUM),
    ("Progress to goal", '=IF(OR(B6="",N(Settings!B12)<=0),"",MAX(0,MIN(1,(B5-B6)/Settings!B12)))', "0%"),
    ("Weigh-ins logged", "=%s" % n, "0"),
    ("Latest weigh-in date", '=IF(%s=0,"",INDEX(%s,%s))' % (n, WD, n), "mmm d, yyyy"),
    ("Average change per week", '=IF(%s<2,"",IF(INDEX(%s,%s)-INDEX(%s,1)<=0,"",(INDEX(%s,%s)-INDEX(%s,1))/((INDEX(%s,%s)-INDEX(%s,1))/7)))' % (n, WD, n, WD, WW, n, WW, WD, n, WD), '+0.00;-0.00;0.00'),
    ("Lowest weight so far", '=IF(%s=0,"",MIN(%s))' % (n, WW), NUM),
    ("Milestones reached", '=COUNTIF(Milestones!E5:E%d,"Reached ✓")&" of "&Milestones!I4' % (4 + NMS), None),
    ("Est. goal date at current pace", '=IF(OR(B13="",B9="",B9=0),"—",IF(B9<=0,"Goal reached!",IF(B13>=0,"—",B12+B9/(-B13)*7)))', "mmm d, yyyy"),
    ("Days to target date", '=IF(ISNUMBER(Settings!B9),Settings!B9-TODAY(),"")', "0"),
]
header_row(db, 4, ["Metric", "Value"])
for i, (k, f, fmt) in enumerate(kpi):
    r = 5 + i
    a = db.cell(r, 1, k); a.font = font(bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = db.cell(r, 2, f); b.border = BORDER; b.font = font(bold=True, size=12); b.alignment = Alignment(horizontal="right")
    if fmt: b.number_format = fmt
db["C5"] = "=Settings!B5"; db["C6"] = "=Settings!B5"; db["C7"] = "=Settings!B5"; db["C8"] = "=Settings!B5"; db["C9"] = "=Settings!B5"
db["C13"] = '="per week ("&Settings!B5&")"'
for r in (5, 6, 7, 8, 9, 13): db.cell(r, 3).font = font(size=10, color="6B7280")
db.conditional_formatting.add("B10", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="F2C14E"))
db["A15"].alignment = Alignment(wrap_text=True)
db["A19"] = "Estimated goal date = latest weigh-in + remaining ÷ your average weekly loss so far. It's a rough projection, not a promise."
db["A19"].font = font(size=9, italic=True, color="6B7280")
# Measurements comparison
header_row(db, 21, ["Measurement", "First", "Latest", "Change"])
MC = "COUNT(Measurements!$A$5:$A$%d)" % (4 + NM)
for i, (nm, col) in enumerate([("Waist", "B"), ("Hips", "C"), ("Chest", "D"), ("Upper arm", "E"), ("Thigh", "F")]):
    r = 22 + i
    rng = "Measurements!$%s$5:$%s$%d" % (col, col, 4 + NM)
    db.cell(r, 1, nm).font = font(bold=True); db.cell(r, 1).fill = GREY_FILL
    db.cell(r, 2, '=IF(%s=0,"",INDEX(%s,1))' % (MC, rng))
    db.cell(r, 3, '=IF(%s=0,"",INDEX(%s,%s))' % (MC, rng, MC))
    db.cell(r, 4, '=IF(OR(B%d="",C%d=""),"",C%d-B%d)' % (r, r, r, r))
    for c in range(1, 5): db.cell(r, c).border = BORDER
    for c in (2, 3): db.cell(r, c).number_format = "0.0#"
    db.cell(r, 4).number_format = '+0.0#;-0.0#;0.0'
db.conditional_formatting.add("D22:D26", FormulaRule(formula=['AND(ISNUMBER(D22),D22<0)'], fill=GREEN_FILL))
widths(db, {"A": 32, "B": 18, "C": 16, "D": 12})
cd = wb.create_sheet("ChartData")
cd["A1"] = "Helper for the Dashboard chart's goal line – please leave as is."
cd["A3"] = "Goal"
for k in range(1, 53):
    cd.cell(3 + k, 1, '=IF(ISNUMBER(Settings!$B$8),Settings!$B$8,"")')
cd.sheet_state = "hidden"
ch = LineChart(); ch.title = "Weight vs goal"; ch.height = 9; ch.width = 18
ch.y_axis.title = "Weight"; ch.x_axis.number_format = "mmm d"
ch.add_data(Reference(wi, min_col=2, min_row=4, max_row=W1 + 51), titles_from_data=True)
ch.add_data(Reference(cd, min_col=1, min_row=3, max_row=55), titles_from_data=True)
ch.set_categories(Reference(wi, min_col=1, min_row=W1, max_row=W1 + 51))
ch.display_blanks = "gap"
ch.series[0].smooth = False; ch.series[1].smooth = False
ch.series[0].graphicalProperties.line.solidFill = "2F3E46"
ch.series[0].graphicalProperties.line.width = 28000
ch.series[1].graphicalProperties.line.solidFill = "F2C14E"
ch.series[1].graphicalProperties.line.dashStyle = "dash"
ch.legend.position = "b"
ch.y_axis.delete = False; ch.x_axis.delete = False
db.add_chart(ch, "F4")
for ws in wb.worksheets[1:]:
    if ws.title != "ChartData": landscape(ws)
import os
if os.environ.get("PREVIEW"):
    for ws in wb.worksheets:
        ws.print_area = os.environ.get("PA_" + ws.title, "A1:%s%d" % ("J", 30))
wb.save(OUT)
print("saved", OUT)
