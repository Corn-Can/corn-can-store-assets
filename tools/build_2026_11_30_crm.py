"""Simple CRM & sales pipeline tracker (English)."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.styles import Alignment
from common import *

OUT = sys.argv[1]
wb = Workbook()
N_C, N_D, N_A = 200, 200, 500
D = dt.date

# ---------- How to Use
hw = wb.active; hw.title = "How to Use"
howto(hw, "Simple CRM & Sales Pipeline Tracker – How to Use", [
    "## What this workbook does",
    "Keep every lead, client and deal in one place: a contact list, a deal pipeline with stages and win probability, an activity log, and a dashboard that adds it all up.",
    "Cream cells are for typing. White cells with formulas update on their own – please don't type over them.",
    "## 1. Settings",
    "Edit the pipeline stages and the default win probability for each stage (for example Proposal Sent = 50%). Keep Won and Lost as they are – the dashboard uses them. Edit lead sources and activity types to match how you work.",
    "## 2. Contacts",
    "One row per person. Pick a Source from the dropdown. Deals, Won Value and Last Activity fill in by themselves from the other sheets.",
    "## 3. Deals",
    "One row per opportunity. Choose the Contact from the dropdown (it lists names from the Contacts sheet), choose a Stage, and enter the Value. Company and Probability are looked up for you; type a number in 'Prob. Override' if one deal is more or less likely than the stage default.",
    "Set a Next Follow-up date. The Follow-up column shows OVERDUE (red), TODAY (amber) or SOON (within 3 days) and is blank for Won and Lost deals.",
    "When a deal closes, set Stage to Won or Lost and enter the Closed Date – this drives 'Won this month' and the win rate.",
    "## 4. Activity Log",
    "Log calls, emails and meetings with the date and contact. The newest date per contact appears on the Contacts sheet as Last Activity, so you can see who you haven't talked to in a while.",
    "## 5. Dashboard",
    "Shows open pipeline value, weighted forecast (value × probability), deals won this month and this year, win rate, overdue follow-ups, a stage-by-stage breakdown and expected closes for the next 6 months. Nothing to type here.",
    "## Tips",
    "The sample rows are only there to show how it works – delete them (select the cream cells and press Delete) before adding your own. Don't delete whole rows, so the formulas stay in place.",
    "Room for 200 contacts, 200 deals and 500 activities. Currency is shown with a $ sign; change the cell format if you use another currency.",
    "Works in Microsoft Excel (2010 or later, Windows/Mac), Excel for the web, Google Sheets and LibreOffice Calc.",
    "Corn_Can – for personal and small-business use. Please don't resell or share the file.",
])

# ---------- Settings
st = wb.create_sheet("Settings")
title(st, "Settings", "Edit stages, probabilities, sources and activity types.")
header_row(st, 4, ["Stage", "Win Probability", "Type"])
stages = [("Lead", .1, "Open"), ("Contacted", .2, "Open"), ("Qualified", .35, "Open"), ("Proposal Sent", .5, "Open"),
          ("Negotiation", .75, "Open"), ("Won", 1, "Won"), ("Lost", 0, "Lost")]
for i, (s, p, t) in enumerate(stages):
    r = 5 + i
    st.cell(r, 1, s); st.cell(r, 2, p).number_format = "0%"; st.cell(r, 3, t)
    for k in (1, 2):
        st.cell(r, k).fill = INPUT_FILL
    for k in (1, 2, 3):
        st.cell(r, k).border = BORDER
st["E4"] = "Lead Sources"; st["G4"] = "Activity Types"
header_row(st, 4, ["Lead Sources"], start_col=5); header_row(st, 4, ["Activity Types"], start_col=7)
for i, s in enumerate(["Referral", "Website", "Instagram", "LinkedIn", "Email outreach", "Event", "Repeat client", "Other", "", ""]):
    c = st.cell(5 + i, 5, s or None); c.fill = INPUT_FILL; c.border = BORDER
for i, s in enumerate(["Call", "Email", "Meeting", "Message", "Proposal", "Note", "", ""]):
    c = st.cell(5 + i, 7, s or None); c.fill = INPUT_FILL; c.border = BORDER
st["A14"] = "Follow-up 'SOON' window (days)"; st["A14"].font = font(bold=True)
st["B14"] = 3; st["B14"].fill = INPUT_FILL; st["B14"].border = BORDER
st["A15"] = "Note: keep exactly one stage of type Won and one of type Lost."; st["A15"].font = font(italic=True, color="6B7280")
widths(st, {"A": 30, "B": 16, "C": 10, "D": 3, "E": 20, "F": 3, "G": 18})

# ---------- Contacts
ct = wb.create_sheet("Contacts")
title(ct, "Contacts", "One row per person. Deals, Won Value and Last Activity are automatic.")
heads = ["ID", "Name", "Company", "Role", "Email", "Phone", "Source", "Notes", "Open Deals", "Won Value", "Last Activity", "Days Since"]
header_row(ct, 4, heads)
contacts = [("Maya Chen", "Bright Bakery", "Owner", "maya@example.com", "555-0101", "Referral", "Wants monthly catering quote"),
            ("Liam Ortiz", "Ortiz Fitness", "Manager", "liam@example.com", "555-0102", "Instagram", "Two locations"),
            ("Sara Patel", "Patel Dental", "Office lead", "sara@example.com", "555-0103", "Website", ""),
            ("Noah Kim", "Kim & Co. Legal", "Partner", "noah@example.com", "555-0104", "LinkedIn", "Prefers email"),
            ("Emma Brooks", "Brooks Studio", "Founder", "emma@example.com", "555-0105", "Repeat client", "Second project")]
for i in range(N_C):
    r = 5 + i
    ct.cell(r, 1, f'=IF(B{r}="","","C"&(ROW()-4))')
    if i < len(contacts):
        for k, v in enumerate(contacts[i]):
            ct.cell(r, 2 + k, v or None)
    ct.cell(r, 9, f'=IF(B{r}="","",COUNTIFS(Deals!$C$5:$C${4+N_D},B{r},Deals!$P$5:$P${4+N_D},"Open"))')
    ct.cell(r, 10, f'=IF(B{r}="","",SUMIFS(Deals!$F$5:$F${4+N_D},Deals!$C$5:$C${4+N_D},B{r},Deals!$P$5:$P${4+N_D},"Won"))')
    ct.cell(r, 11, f'=IF(B{r}="","",IF(COUNTIF(\'Activity Log\'!$B$5:$B${4+N_A},B{r})=0,"",SUMPRODUCT(MAX((\'Activity Log\'!$B$5:$B${4+N_A}=B{r})*\'Activity Log\'!$A$5:$A${4+N_A}))))')
    ct.cell(r, 12, f'=IF(K{r}="","",TODAY()-K{r})')
    for k in range(1, 13):
        c = ct.cell(r, k); c.border = BORDER
        if 2 <= k <= 8:
            c.fill = INPUT_FILL
    ct.cell(r, 10).number_format = '"$"#,##0'; ct.cell(r, 11).number_format = "yyyy-mm-dd"; ct.cell(r, 12).number_format = "0"
dv = DataValidation(type="list", formula1=f"=Settings!$E$5:$E$14", allow_blank=True); ct.add_data_validation(dv); dv.add(f"G5:G{4+N_C}")
ct.conditional_formatting.add(f"L5:L{4+N_C}", FormulaRule(formula=[f'AND(ISNUMBER(L5),L5>=30)'], fill=AMBER_FILL))
widths(ct, {"A": 7, "B": 18, "C": 20, "D": 13, "E": 22, "F": 12, "G": 15, "H": 28, "I": 10, "J": 12, "K": 13, "L": 10})
ct.freeze_panes = "C5"; landscape(ct)

# ---------- Deals
dl = wb.create_sheet("Deals")
title(dl, "Deals Pipeline", "One row per opportunity. Pick Contact and Stage from the dropdowns.")
heads = ["Deal ID", "Deal Name", "Contact", "Company", "Stage", "Value", "Prob. Override", "Probability", "Weighted Value",
         "Created", "Expected Close", "Next Step", "Next Follow-up", "Follow-up", "Closed Date", "Status", "Days Open"]
header_row(dl, 4, heads)
deals = [("Monthly catering", "Maya Chen", "Proposal Sent", 2400, None, D(2026, 11, 10), D(2026, 12, 20), "Call about menu", D(2026, 12, 2), None),
         ("Gym brand refresh", "Liam Ortiz", "Negotiation", 5200, .8, D(2026, 11, 3), D(2026, 12, 15), "Send revised quote", D(2026, 11, 28), None),
         ("Website update", "Sara Patel", "Qualified", 1800, None, D(2026, 11, 18), D(2027, 1, 15), "Discovery call", D(2026, 12, 8), None),
         ("Newsletter setup", "Noah Kim", "Lost", 900, None, D(2026, 10, 20), D(2026, 11, 20), "", None, D(2026, 11, 21)),
         ("Product photos", "Emma Brooks", "Won", 1500, None, D(2026, 11, 1), D(2026, 11, 25), "Kickoff", None, D(2026, 11, 24)),
         ("Spring campaign", "Emma Brooks", "Lead", 3000, None, D(2026, 11, 26), D(2027, 2, 28), "Intro email", D(2026, 12, 4), None)]
R = f"5:{4+N_D}"
for i in range(N_D):
    r = 5 + i
    dl.cell(r, 1, f'=IF(B{r}="","","D"&(ROW()-4))')
    if i < len(deals):
        nm, con, stg, val, ov, cr, ec, ns, nf, cd = deals[i]
        for k, v in zip((2, 3, 5, 6, 7, 10, 11, 12, 13, 15), (nm, con, stg, val, ov, cr, ec, ns or None, nf, cd)):
            dl.cell(r, k, v)
    dl.cell(r, 4, f'=IF(C{r}="","",IFERROR(INDEX(Contacts!$C$5:$C${4+N_C},MATCH(C{r},Contacts!$B$5:$B${4+N_C},0)),""))')
    dl.cell(r, 8, f'=IF(B{r}="","",IF(G{r}<>"",G{r},IFERROR(INDEX(Settings!$B$5:$B$11,MATCH(E{r},Settings!$A$5:$A$11,0)),0)))')
    dl.cell(r, 9, f'=IF(B{r}="","",IF(P{r}="Lost",0,IF(P{r}="Won",F{r},F{r}*H{r})))')
    dl.cell(r, 14, f'=IF(OR(B{r}="",M{r}="",P{r}<>"Open"),"",IF(M{r}<TODAY(),"OVERDUE",IF(M{r}=TODAY(),"TODAY",IF(M{r}-TODAY()<=Settings!$B$14,"SOON",""))))')
    dl.cell(r, 16, f'=IF(B{r}="","",IFERROR(INDEX(Settings!$C$5:$C$11,MATCH(E{r},Settings!$A$5:$A$11,0)),"Open"))')
    dl.cell(r, 17, f'=IF(OR(B{r}="",J{r}=""),"",IF(O{r}<>"",O{r},TODAY())-J{r})')
    for k in range(1, 18):
        c = dl.cell(r, k); c.border = BORDER
        if k in (2, 3, 5, 6, 7, 10, 11, 12, 13, 15):
            c.fill = INPUT_FILL
    for k in (6, 9):
        dl.cell(r, k).number_format = '"$"#,##0'
    for k in (7, 8):
        dl.cell(r, k).number_format = "0%"
    for k in (10, 11, 13, 15):
        dl.cell(r, k).number_format = "yyyy-mm-dd"
    dl.cell(r, 17).number_format = "0"
for f, rng in ((f"=Contacts!$B$5:$B${4+N_C}", "C"), ("=Settings!$A$5:$A$11", "E")):
    v = DataValidation(type="list", formula1=f, allow_blank=True); dl.add_data_validation(v); v.add(f"{rng}5:{rng}{4+N_D}")
v = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=True,
                   error="Enter a percentage between 0% and 100%", showErrorMessage=True)
dl.add_data_validation(v); v.add(f"G5:G{4+N_D}")
dl.conditional_formatting.add(f"N5:N{4+N_D}", FormulaRule(formula=['N5="OVERDUE"'], fill=RED_FILL))
dl.conditional_formatting.add(f"N5:N{4+N_D}", FormulaRule(formula=['N5="TODAY"'], fill=AMBER_FILL))
dl.conditional_formatting.add(f"N5:N{4+N_D}", FormulaRule(formula=['N5="SOON"'], fill=BLUE_FILL))
dl.conditional_formatting.add(f"P5:P{4+N_D}", FormulaRule(formula=['P5="Won"'], fill=GREEN_FILL))
dl.conditional_formatting.add(f"P5:P{4+N_D}", FormulaRule(formula=['P5="Lost"'], fill=GREY_FILL))
widths(dl, {"A": 8, "B": 20, "C": 16, "D": 18, "E": 14, "F": 11, "G": 10, "H": 11, "I": 12, "J": 12, "K": 13,
            "L": 20, "M": 13, "N": 11, "O": 12, "P": 9, "Q": 9})
dl.freeze_panes = "C5"; landscape(dl)

# ---------- Activity log
al = wb.create_sheet("Activity Log")
title(al, "Activity Log", "Log every call, email and meeting. Newest date per contact shows on Contacts.")
header_row(al, 4, ["Date", "Contact", "Deal ID (optional)", "Type", "Summary", "Next Action"])
acts = [(D(2026, 11, 10), "Maya Chen", "D1", "Meeting", "Tasting visit, sent proposal", "Follow up on menu"),
        (D(2026, 11, 24), "Liam Ortiz", "D2", "Call", "Asked for 10% lower quote", "Revise quote"),
        (D(2026, 11, 18), "Sara Patel", "D3", "Email", "Shared portfolio", "Book discovery call"),
        (D(2026, 11, 24), "Emma Brooks", "D5", "Email", "Signed and paid deposit", ""),
        (D(2026, 11, 26), "Emma Brooks", "D6", "Call", "Mentioned spring campaign", "Send intro email")]
for i in range(N_A):
    r = 5 + i
    if i < len(acts):
        for k, v in enumerate(acts[i]):
            al.cell(r, 1 + k, v or None)
    for k in range(1, 7):
        c = al.cell(r, k); c.fill = INPUT_FILL; c.border = BORDER
    al.cell(r, 1).number_format = "yyyy-mm-dd"
for f, col in ((f"=Contacts!$B$5:$B${4+N_C}", "B"), ("=Settings!$G$5:$G$12", "D")):
    v = DataValidation(type="list", formula1=f, allow_blank=True); al.add_data_validation(v); v.add(f"{col}5:{col}{4+N_A}")
widths(al, {"A": 12, "B": 18, "C": 16, "D": 12, "E": 40, "F": 28})
al.freeze_panes = "A5"; landscape(al)

# ---------- Dashboard
db = wb.create_sheet("Dashboard", 1)
title(db, "Sales Dashboard", "Everything here updates automatically. Nothing to type.")
dS = f"Deals!$P$5:$P${4+N_D}"; dF = f"Deals!$F$5:$F${4+N_D}"; dO = f"Deals!$O$5:$O${4+N_D}"
kpis = [("Open pipeline value", f'=SUMIFS({dF},{dS},"Open")', '"$"#,##0'),
        ("Weighted forecast", f'=SUMIFS(Deals!$I$5:$I${4+N_D},{dS},"Open")', '"$"#,##0'),
        ("Open deals", f'=COUNTIF({dS},"Open")', "0"),
        ("Won this month", f'=SUMPRODUCT(({dS}="Won")*(YEAR({dO})*12+MONTH({dO})=YEAR(TODAY())*12+MONTH(TODAY())),{dF})', '"$"#,##0'),
        ("Won this year", f'=SUMPRODUCT(({dS}="Won")*(YEAR({dO})=YEAR(TODAY()))*({dO}<>""),{dF})', '"$"#,##0'),
        ("Win rate (closed deals)", f'=IFERROR(COUNTIF({dS},"Won")/(COUNTIF({dS},"Won")+COUNTIF({dS},"Lost")),"")', "0%"),
        ("Overdue follow-ups", f'=COUNTIF(Deals!$N$5:$N${4+N_D},"OVERDUE")', "0"),
        ("Follow-ups today / soon", f'=COUNTIF(Deals!$N$5:$N${4+N_D},"TODAY")+COUNTIF(Deals!$N$5:$N${4+N_D},"SOON")', "0"),
        ("Contacts", f'=COUNTA(Contacts!$B$5:$B${4+N_C})', "0")]
for i, (lab, f, nf) in enumerate(kpis):
    r = 4 + i
    a = db.cell(r, 1, lab); a.font = font(bold=True, color=DARK); a.fill = GREY_FILL; a.border = BORDER
    b = db.cell(r, 2, f); b.number_format = nf; b.font = font(size=13, bold=True); b.border = BORDER
    b.alignment = Alignment(horizontal="right")
db.conditional_formatting.add("B10", FormulaRule(formula=["B10>0"], fill=RED_FILL))
header_row(db, 15, ["Stage", "Deals", "Value", "Weighted", "Share of open value"])
for i in range(7):
    r = 16 + i
    db.cell(r, 1, f"=Settings!A{5+i}")
    db.cell(r, 2, f'=IF(A{r}="","",COUNTIF(Deals!$E$5:$E${4+N_D},A{r}))')
    db.cell(r, 3, f'=IF(A{r}="","",SUMIF(Deals!$E$5:$E${4+N_D},A{r},{dF}))')
    db.cell(r, 4, f'=IF(A{r}="","",SUMIF(Deals!$E$5:$E${4+N_D},A{r},Deals!$I$5:$I${4+N_D}))')
    db.cell(r, 5, f'=IF(OR(A{r}="",Settings!C{5+i}<>"Open",$B$4=0),"",C{r}/$B$4)')
    for k in range(1, 6):
        db.cell(r, k).border = BORDER
    db.cell(r, 3).number_format = db.cell(r, 4).number_format = '"$"#,##0'; db.cell(r, 5).number_format = "0%"
db.conditional_formatting.add("E16:E22", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color=CORN))
header_row(db, 25, ["Expected close (month)", "Open deals", "Value", "Weighted"])
for i in range(6):
    r = 26 + i
    db.cell(r, 1, f"=DATE(YEAR(TODAY()),MONTH(TODAY())+{i},1)").number_format = "mmm yyyy"
    cond = f'({dS}="Open")*(YEAR(Deals!$K$5:$K${4+N_D})*12+MONTH(Deals!$K$5:$K${4+N_D})=YEAR(A{r})*12+MONTH(A{r}))'
    db.cell(r, 2, f"=SUMPRODUCT({cond})")
    db.cell(r, 3, f"=SUMPRODUCT({cond},{dF})").number_format = '"$"#,##0'
    db.cell(r, 4, f"=SUMPRODUCT({cond},Deals!$I$5:$I${4+N_D})").number_format = '"$"#,##0'
    for k in range(1, 5):
        db.cell(r, k).border = BORDER
db["A33"] = "Open deals with an expected close date before this month are not shown above – update their dates on the Deals sheet."
db["A33"].font = font(italic=True, size=9, color="6B7280")
widths(db, {"A": 30, "B": 16, "C": 14, "D": 14, "E": 20})
landscape(db)
wb.save(OUT)
