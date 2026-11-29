"""2026-11-29: Mileage log (EN) + 聚餐團購分帳表 (ZH)."""
import sys, datetime as dt
sys.path.insert(0, "/home/user/corn-can-store-assets/tools")
from common import *
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, PatternFill
from openpyxl.comments import Comment

OUT = sys.argv[1]
D = dt.date
MONEY = '"$"#,##0.00;[Red]-"$"#,##0.00'
DATE = "yyyy-mm-dd"
NT = '"NT$"#,##0;[Red]-"NT$"#,##0'


def grid(ws, r1, r2, c1, c2, cjk=False, input_cols=(), fmt=None):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDER
            cell.font = font(cjk, size=10)
            cell.alignment = Alignment(vertical="center")
            if c in input_cols:
                cell.fill = INPUT_FILL
            if fmt and c in fmt:
                cell.number_format = fmt[c]


def dv_list(ws, formula, rng):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(rng)


def kpi(ws, r, c, label, formula, fmtc="0", cjk=False):
    a = ws.cell(row=r, column=c, value=label)
    a.font = font(cjk, size=10, bold=True, color="FFFFFF")
    a.fill = HEAD_FILL
    a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    b = ws.cell(row=r + 1, column=c, value=formula)
    b.font = font(cjk, size=16, bold=True, color=DARK)
    b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center")
    b.number_format = fmtc
    b.border = BORDER
    ws.row_dimensions[r + 1].height = 30


# ======================================================== MILEAGE (EN)
def mileage():
    wb = Workbook()
    hw = wb.active; hw.title = "How to Use"
    LOGN, EXN = 500, 300
    howto(hw, "Mileage Log & Vehicle Expense Tracker – How to Use", [
        "## What's inside (6 sheets)",
        "1. How to Use – this page.",
        "2. Settings – your vehicles, trip purposes, expense categories, the summary year and a mileage rate table.",
        "3. Mileage Log – one row per trip (500 rows). Miles are calculated from odometer readings, or type miles directly.",
        "4. Vehicle Expenses – fuel, maintenance, insurance, registration and other costs (300 rows).",
        "5. Monthly Summary – business / personal miles, business-use %, standard-rate value and expenses for each month, with a chart.",
        "6. Vehicle Summary – miles, business-use %, expenses and cost per mile for each vehicle.",
        "## Quick start",
        "1. On Settings, type your vehicle names (up to 5) and set the summary year.",
        "2. Check the mileage rate table. It is pre-filled with one example row: the IRS 2026 business standard mileage rate of $0.725/mile, effective 2026-01-01 (IRS news release IR-2025-128).",
        "   Rates can change (the IRS sometimes updates them mid-year, and sets a new rate each year). Look up the current rate at irs.gov and add a new row with its effective date. Each trip uses the latest rate on or before its date.",
        "   Outside the US, enter your own country's or employer's reimbursement rate instead – the sheet works with any per-mile or per-km rate.",
        "3. Log each trip on Mileage Log: date, vehicle, purpose, where you went and why, then odometer start and end (or just the miles).",
        "4. Log vehicle costs on Vehicle Expenses. Keep your receipts – this sheet is a record, not a replacement for them.",
        "5. Open Monthly Summary and Vehicle Summary to see totals. They update automatically.",
        "## Tips",
        "• Light-yellow cells are inputs. White cells contain formulas – no need to type there.",
        "• Only trips with purpose 'Business' get a standard-rate value. Other purposes still count toward total miles and business-use %.",
        "• A red row on Mileage Log means the odometer end is lower than the start – check the numbers.",
        "• Parking and tolls for business trips can be entered on the trip row; they are totalled separately.",
        "• Works in Microsoft Excel 2010 or later, Excel for Mac, Google Sheets and LibreOffice Calc.",
        "## Important",
        "This template helps you keep organized records. It does not give tax advice, and the values it shows are estimates. Ask a tax professional how the rules apply to you.",
        "The 6 example rows on each log are there to show how it works – delete them before you start.",
    ])

    st = wb.create_sheet("Settings")
    title(st, "Settings", "Light-yellow cells are inputs")
    st["A4"] = "Summary year"; st["A4"].font = font(bold=True)
    st["B4"] = 2026; st["B4"].fill = INPUT_FILL; st["B4"].border = BORDER
    st["A5"] = "Distance unit"; st["A5"].font = font(bold=True)
    st["B5"] = "miles"; st["B5"].fill = INPUT_FILL; st["B5"].border = BORDER
    dv_list(st, '"miles,km"', "B5")
    header_row(st, 7, ["Vehicles"], start_col=1)
    for i, v in enumerate(["2019 Honda CR-V", "2016 Ford F-150", "", "", ""]):
        st.cell(row=8 + i, column=1, value=v or None)
    grid(st, 8, 12, 1, 1, input_cols=(1,))
    header_row(st, 7, ["Trip purposes"], start_col=3)
    for i, v in enumerate(["Business", "Medical", "Charity", "Commute", "Personal"]):
        st.cell(row=8 + i, column=3, value=v)
    grid(st, 8, 12, 3, 3)
    header_row(st, 7, ["Expense categories"], start_col=5)
    cats = ["Fuel", "Maintenance", "Repairs", "Tires", "Insurance", "Registration", "Car wash",
            "Parking & tolls", "Loan interest", "Other"]
    for i, v in enumerate(cats):
        st.cell(row=8 + i, column=5, value=v)
    grid(st, 8, 17, 5, 5, input_cols=(5,))
    header_row(st, 7, ["Rate effective from", "Business rate per unit", "Note"], start_col=7)
    st["G8"] = D(2026, 1, 1); st["H8"] = 0.725
    st["I8"] = "IRS 2026 business rate (IR-2025-128) – add newer rates below"
    grid(st, 8, 17, 7, 9, input_cols=(7, 8, 9), fmt={7: DATE, 8: '"$"0.000'})
    st["C14"] = "Purposes are fixed so the summaries work. 'Business' is the only purpose that gets a rate value."
    st["C14"].font = font(size=9, italic=True, color="6B7280")
    st["G19"] = "Keep rates sorted from oldest to newest."
    st["G19"].font = font(size=9, italic=True, color="6B7280")
    widths(st, {"A": 24, "B": 12, "C": 18, "D": 3, "E": 20, "F": 3, "G": 20, "H": 20, "I": 52})
    landscape(st)

    lg = wb.create_sheet("Mileage Log")
    title(lg, "Mileage Log", "One row per trip. Miles = odometer end − start, or type miles in column J if you don't track odometer.")
    H = ["Date", "Vehicle", "Purpose", "From", "To", "Reason / client", "Odometer start", "Odometer end",
         "Round trip?", "Miles (manual)", "Miles", "Rate", "Rate value", "Parking & tolls", "Notes"]
    header_row(lg, 4, H)
    sample = [
        (D(2026, 11, 2), "2019 Honda CR-V", "Business", "Office", "Client – Maple St", "Kitchen remodel estimate", 48210, 48236, "No", None, 6.50, ""),
        (D(2026, 11, 3), "2019 Honda CR-V", "Commute", "Home", "Office", "", 48236, 48250, "No", None, None, ""),
        (D(2026, 11, 5), "2016 Ford F-150", "Business", "Office", "Supplier warehouse", "Pick up materials", None, None, "Yes", 18.4, None, "Odometer not noted"),
        (D(2026, 11, 9), "2019 Honda CR-V", "Personal", "Home", "Grocery store", "", 48301, 48309, "No", None, None, ""),
        (D(2026, 11, 14), "2019 Honda CR-V", "Medical", "Home", "Clinic", "Annual check-up", 48309, 48331, "No", None, 4.00, "Parking"),
        (D(2026, 12, 1), "2016 Ford F-150", "Business", "Office", "Job site – Oak Ave", "Install day 1", 77120, 77162, "No", None, 12.00, "Toll road"),
    ]
    for i, s in enumerate(sample):
        r = 5 + i
        for j, v in enumerate(s[:10]):
            lg.cell(row=r, column=1 + j, value=v)
        lg.cell(row=r, column=14, value=s[10]); lg.cell(row=r, column=15, value=s[11] or None)
    for r in range(5, 5 + LOGN):
        lg.cell(row=r, column=11, value=f'=IF(AND(ISNUMBER(G{r}),ISNUMBER(H{r})),(H{r}-G{r})*IF(I{r}="Yes",2,1),IF(ISNUMBER(J{r}),J{r},""))')
        lg.cell(row=r, column=12, value=f'=IF(AND(C{r}="Business",ISNUMBER(A{r})),IFERROR(LOOKUP(A{r},Settings!$G$8:$G$17,Settings!$H$8:$H$17),0),"")')
        lg.cell(row=r, column=13, value=f'=IF(AND(ISNUMBER(K{r}),ISNUMBER(L{r})),ROUND(K{r}*L{r},2),"")')
    grid(lg, 5, 4 + LOGN, 1, 15, input_cols=(1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 14, 15),
         fmt={1: DATE, 7: "#,##0", 8: "#,##0", 10: "#,##0.0", 11: "#,##0.0", 12: '"$"0.000', 13: MONEY, 14: MONEY})
    end = 4 + LOGN
    dv_list(lg, "=Settings!$A$8:$A$12", f"B5:B{end}")
    dv_list(lg, "=Settings!$C$8:$C$12", f"C5:C{end}")
    dv_list(lg, '"Yes,No"', f"I5:I{end}")
    lg.conditional_formatting.add(f"A5:O{end}", FormulaRule(formula=["AND(ISNUMBER($G5),ISNUMBER($H5),$H5<$G5)"], fill=RED_FILL))
    lg.cell(row=4, column=9).comment = Comment("Yes doubles the odometer distance (use when you only noted one way).", "Corn_Can")
    widths(lg, {"A": 12, "B": 18, "C": 11, "D": 14, "E": 20, "F": 24, "G": 11, "H": 11, "I": 9, "J": 10,
                "K": 9, "L": 8, "M": 11, "N": 11, "O": 18})
    lg.freeze_panes = "B5"; landscape(lg)

    ex = wb.create_sheet("Vehicle Expenses")
    title(ex, "Vehicle Expenses", "Fuel, maintenance and other running costs. Gallons/odometer are optional.")
    header_row(ex, 4, ["Date", "Vehicle", "Category", "Vendor", "Amount", "Gallons / liters", "Odometer", "Notes"])
    es = [(D(2026, 11, 1), "2019 Honda CR-V", "Fuel", "Gas station", 46.20, 12.1, 48205, ""),
          (D(2026, 11, 7), "2019 Honda CR-V", "Maintenance", "Quick Lube", 79.99, None, 48290, "Oil change + filter"),
          (D(2026, 11, 8), "2016 Ford F-150", "Fuel", "Gas station", 88.40, 23.0, 77090, ""),
          (D(2026, 11, 15), "2016 Ford F-150", "Insurance", "Insurer", 142.00, None, None, "Monthly premium"),
          (D(2026, 11, 20), "2019 Honda CR-V", "Car wash", "Car wash", 15.00, None, None, ""),
          (D(2026, 12, 2), "2016 Ford F-150", "Tires", "Tire shop", 620.00, None, 77170, "4 tires installed")]
    for i, s in enumerate(es):
        for j, v in enumerate(s):
            ex.cell(row=5 + i, column=1 + j, value=v if v != "" else None)
    grid(ex, 5, 4 + EXN, 1, 8, input_cols=tuple(range(1, 9)), fmt={1: DATE, 5: MONEY, 6: "0.0", 7: "#,##0"})
    dv_list(ex, "=Settings!$A$8:$A$12", f"B5:B{4+EXN}")
    dv_list(ex, "=Settings!$E$8:$E$17", f"C5:C{4+EXN}")
    widths(ex, {"A": 12, "B": 20, "C": 16, "D": 20, "E": 12, "F": 14, "G": 11, "H": 30})
    ex.freeze_panes = "A5"; landscape(ex)

    L = f"'Mileage Log'!"
    rA, rC, rK, rM, rN, rB = (f"{L}$A$5:$A${end}", f"{L}$C$5:$C${end}", f"{L}$K$5:$K${end}",
                              f"{L}$M$5:$M${end}", f"{L}$N$5:$N${end}", f"{L}$B$5:$B${end}")
    E = "'Vehicle Expenses'!"
    eA, eB, eE = (f"{E}$A$5:$A${4+EXN}", f"{E}$B$5:$B${4+EXN}", f"{E}$E$5:$E${4+EXN}")

    ms = wb.create_sheet("Monthly Summary")
    title(ms, "Monthly Summary", None)
    ms["A2"] = '="Year: "&Settings!B4&"   ·   distance in "&Settings!B5'
    ms["A2"].font = font(size=10, italic=True, color="6B7280")
    kpi(ms, 4, 1, "Business distance", "=B21", "#,##0.0")
    kpi(ms, 4, 3, "Total distance", "=F21", "#,##0.0")
    kpi(ms, 4, 5, "Business use %", "=G21", "0.0%")
    kpi(ms, 4, 7, "Standard-rate value", "=H21", MONEY)
    kpi(ms, 4, 9, "Vehicle expenses", "=J21", MONEY)
    for c in (1, 3, 5, 7, 9):
        ms.merge_cells(start_row=4, start_column=c, end_row=4, end_column=c + 1)
        ms.merge_cells(start_row=5, start_column=c, end_row=5, end_column=c + 1)
    header_row(ms, 8, ["Month", "Business", "Medical / charity", "Commute", "Personal", "Total", "Business %",
                       "Rate value", "Parking & tolls", "Vehicle expenses"])
    for m in range(1, 13):
        r = 8 + m
        lo = f"DATE(Settings!$B$4,{m},1)"; hi = f"DATE(Settings!$B$4,{m + 1},1)"
        dr = f'{rA},">="&{lo},{rA},"<"&{hi}'
        ms.cell(row=r, column=1, value=f"=DATE(Settings!$B$4,{m},1)").number_format = "mmm"
        ms.cell(row=r, column=2, value=f'=SUMIFS({rK},{dr},{rC},"Business")')
        ms.cell(row=r, column=3, value=f'=SUMIFS({rK},{dr},{rC},"Medical")+SUMIFS({rK},{dr},{rC},"Charity")')
        ms.cell(row=r, column=4, value=f'=SUMIFS({rK},{dr},{rC},"Commute")')
        ms.cell(row=r, column=5, value=f'=SUMIFS({rK},{dr},{rC},"Personal")')
        ms.cell(row=r, column=6, value=f"=SUMIFS({rK},{dr})")
        ms.cell(row=r, column=7, value=f'=IF(F{r}>0,B{r}/F{r},"")')
        ms.cell(row=r, column=8, value=f"=SUMIFS({rM},{dr})")
        ms.cell(row=r, column=9, value=f'=SUMIFS({rN},{dr},{rC},"Business")')
        ms.cell(row=r, column=10, value=f'=SUMIFS({eE},{eA},">="&{lo},{eA},"<"&{hi})')
    ms["A21"] = "Total"
    for c in (2, 3, 4, 5, 6, 8, 9, 10):
        ms.cell(row=21, column=c, value=f"=SUM({CL(c)}9:{CL(c)}20)")
    ms["G21"] = '=IF(F21>0,B21/F21,"")'
    grid(ms, 9, 21, 1, 10, fmt={1: "mmm", 2: "#,##0.0", 3: "#,##0.0", 4: "#,##0.0", 5: "#,##0.0", 6: "#,##0.0",
                                7: "0.0%", 8: MONEY, 9: MONEY, 10: MONEY})
    ms["A21"].number_format = "General"
    for c in range(1, 11):
        ms.cell(row=21, column=c).font = font(bold=True); ms.cell(row=21, column=c).fill = CORN_FILL
    ms["A23"] = "Rate value = business distance × your rate table. It is an estimate for your records, not tax advice."
    ms["A23"].font = font(size=9, italic=True, color="6B7280")
    ch = BarChart(); ch.type = "col"; ch.grouping = "stacked"; ch.overlap = 100
    ch.title = "Distance by month"; ch.height = 7.5; ch.width = 22
    ch.add_data(Reference(ms, min_col=2, min_row=8, max_col=5, max_row=20), titles_from_data=True)
    ch.set_categories(Reference(ms, min_col=1, min_row=9, max_row=20))
    ms.add_chart(ch, "A25")
    widths(ms, {c: 14 for c in "ABCDEFGHIJ"})
    landscape(ms)

    vs = wb.create_sheet("Vehicle Summary")
    title(vs, "Vehicle Summary", None)
    vs["A2"] = '="Year: "&Settings!B4'; vs["A2"].font = font(size=10, italic=True, color="6B7280")
    header_row(vs, 4, ["Vehicle", "Total distance", "Business distance", "Business %", "Rate value",
                       "Vehicle expenses", "Expense per unit", "Trips", "Business trips"])
    for i in range(5):
        r = 5 + i; s = 8 + i
        y = f'{rA},">="&DATE(Settings!$B$4,1,1),{rA},"<"&DATE(Settings!$B$4+1,1,1)'
        ey = f'{eA},">="&DATE(Settings!$B$4,1,1),{eA},"<"&DATE(Settings!$B$4+1,1,1)'
        vs.cell(row=r, column=1, value=f'=IF(Settings!A{s}="","",Settings!A{s})')
        vs.cell(row=r, column=2, value=f'=IF(A{r}="","",SUMIFS({rK},{rB},A{r},{y}))')
        vs.cell(row=r, column=3, value=f'=IF(A{r}="","",SUMIFS({rK},{rB},A{r},{rC},"Business",{y}))')
        vs.cell(row=r, column=4, value=f'=IF(A{r}="","",IF(B{r}>0,C{r}/B{r},""))')
        vs.cell(row=r, column=5, value=f'=IF(A{r}="","",SUMIFS({rM},{rB},A{r},{y}))')
        vs.cell(row=r, column=6, value=f'=IF(A{r}="","",SUMIFS({eE},{eB},A{r},{ey}))')
        vs.cell(row=r, column=7, value=f'=IF(A{r}="","",IF(B{r}>0,F{r}/B{r},""))')
        vs.cell(row=r, column=8, value=f'=IF(A{r}="","",COUNTIFS({rB},A{r},{y}))')
        vs.cell(row=r, column=9, value=f'=IF(A{r}="","",COUNTIFS({rB},A{r},{rC},"Business",{y}))')
    grid(vs, 5, 9, 1, 9, fmt={2: "#,##0.0", 3: "#,##0.0", 4: "0.0%", 5: MONEY, 6: MONEY, 7: '"$"0.000', 8: "0", 9: "0"})
    vs["A11"] = "Expense per unit = vehicle expenses ÷ total distance logged for that vehicle in the year."
    vs["A12"] = "Trips = number of log rows for that vehicle in the summary year."
    for a in ("A11", "A12"):
        vs[a].font = font(size=9, italic=True, color="6B7280")
    widths(vs, {"A": 22, "B": 14, "C": 16, "D": 12, "E": 14, "F": 16, "G": 15, "H": 16, "I": 16})
    landscape(vs)
    wb.active = 0
    wb.save(OUT + "mileage-log-vehicle-expense-tracker.xlsx")


# ======================================================== 分帳表 (ZH)
def split():
    wb = Workbook()
    N, ROWS = 12, 150
    hw = wb.active; hw.title = "使用說明"
    howto(hw, "聚餐／團購／出遊分帳表 – 使用說明", [
        "## 內容（共 5 個工作表）",
        "1. 使用說明 – 本頁。",
        "2. 成員設定 – 活動名稱、最多 12 位成員、收款人、支出類別。",
        "3. 支出紀錄 – 每筆支出一列（150 列）：誰付的錢、金額、哪些人要分攤、各分幾份。",
        "4. 結算 – 每個人已付多少、應分攤多少、差額，並自動產生「誰要轉多少給收款人／收款人要退多少」的轉帳清單。",
        "5. 類別統計 – 各類別花費合計、占比、平均每人花費。",
        "## 使用步驟",
        "1. 在「成員設定」輸入活動名稱與成員名字（淡黃色格子），並從下拉選單選一位「收款人」（負責收錢、退錢的人）。",
        "2. 在「支出紀錄」每筆支出填：日期、項目、類別、付款人、金額。",
        "3. 在每位成員欄位填「份數」：一般填 1；沒參加這筆就留空；吃比較多或帶小孩可填 2、0.5 等。全部都留空時，該筆會平均分給所有成員。",
        "4. 打開「結算」看每個人的差額與轉帳清單，照著轉帳後在「已轉帳」欄選 ✓，那一列會變綠色。",
        "## 計算方式",
        "• 每份金額 = 該筆金額 ÷ 份數合計；每人應分攤 = 每份金額 × 自己的份數，所有支出加總。",
        "• 差額 = 已付 − 應分攤。正數代表別人欠你（應收），負數代表你欠別人（應付）。",
        "• 轉帳清單用「收款人」方式：應付的人轉給收款人，收款人再把錢退給應收的人。轉帳次數少、好對帳，所有人的差額加總剛好為 0。",
        "• 金額四捨五入到元，因此轉帳金額合計與實際可能差 1～2 元，屬正常尾差。",
        "## 小提醒",
        "• 淡黃色格子是輸入欄，白色格子是公式，請不要覆蓋。",
        "• 成員名字請不要重複，結算才會正確。",
        "• 支援 Microsoft Excel 2010 以上、Mac 版 Excel、Google 試算表、LibreOffice Calc。",
        "• 表內有 5 位成員與 6 筆範例資料，看懂用法後可直接刪除或覆蓋。",
    ], cjk=True)

    st = wb.create_sheet("成員設定")
    title(st, "成員設定", "淡黃色格子為輸入欄", cjk=True)
    st["A4"] = "活動名稱"; st["B4"] = "年末好友聚餐＋團購"
    st["A5"] = "收款人"; st["B5"] = "小明"
    for a in ("A4", "A5"):
        st[a].font = font(True, bold=True)
    for a in ("B4", "B5"):
        st[a].fill = INPUT_FILL; st[a].border = BORDER; st[a].font = font(True)
    header_row(st, 7, ["#", "成員名字"], cjk=True)
    names = ["小明", "阿華", "小美", "志強", "佳玲"] + [None] * (N - 5)
    for i in range(N):
        st.cell(row=8 + i, column=1, value=i + 1)
        st.cell(row=8 + i, column=2, value=names[i])
    grid(st, 8, 7 + N, 1, 2, cjk=True, input_cols=(2,))
    dv_list(st, f"=$B$8:$B${7+N}", "B5")
    header_row(st, 7, ["支出類別"], cjk=True, start_col=4)
    cats = ["餐費", "飲料點心", "交通", "住宿", "門票娛樂", "團購商品", "運費", "禮物", "其他"]
    for i, c in enumerate(cats):
        st.cell(row=8 + i, column=4, value=c)
    grid(st, 8, 7 + len(cats), 4, 4, cjk=True, input_cols=(4,))
    st["B21"] = "成員名字請勿重複；不用的格子留空即可。"
    st["B21"].font = font(True, size=9, italic=True, color="6B7280")
    widths(st, {"A": 12, "B": 26, "C": 4, "D": 16})
    landscape(st)

    ex = wb.create_sheet("支出紀錄")
    title(ex, "支出紀錄", "份數：參加填 1、沒參加留空、可填 2 或 0.5；整列份數都空白＝所有成員平分", cjk=True)
    fixed = ["日期", "項目", "類別", "付款人", "金額", "份數合計", "每份金額"]
    header_row(ex, 4, fixed, cjk=True)
    for i in range(N):
        c = ex.cell(row=4, column=8 + i, value=f'=IF(成員設定!B{8+i}="","—",成員設定!B{8+i})')
        c.font = font(True, bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="52796F")
        c.alignment = Alignment(horizontal="center", vertical="center"); c.border = BORDER
    last = CL(7 + N)
    hc = ex.cell(row=4, column=8 + N, value="全員平分")
    hc.font = font(True, bold=True, color="FFFFFF"); hc.fill = HEAD_FILL; hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); hc.border = BORDER
    sample = [
        (D(2026, 12, 18), "火鍋聚餐", "餐費", "小明", 4280, [1, 1, 1, 1, 1]),
        (D(2026, 12, 18), "續攤 KTV", "門票娛樂", "阿華", 2150, [1, 1, 1, 1, None]),
        (D(2026, 12, 18), "手搖飲", "飲料點心", "小美", 325, [None] * 5),
        (D(2026, 12, 20), "團購草莓蛋糕（志強 2 份）", "團購商品", "志強", 1500, [1, 1, 1, 2, None]),
        (D(2026, 12, 20), "團購運費", "運費", "志強", 160, [1, 1, 1, 2, None]),
        (D(2026, 12, 22), "計程車", "交通", "佳玲", 380, [None, 1, None, None, 1]),
    ]
    for i, s in enumerate(sample):
        r = 5 + i
        for j, v in enumerate(s[:5]):
            ex.cell(row=r, column=1 + j, value=v)
        for k, w in enumerate(s[5]):
            ex.cell(row=r, column=8 + k, value=w)
    cnt = f'COUNTIF(成員設定!$B$8:$B${7+N},"?*")'
    for r in range(5, 5 + ROWS):
        ex.cell(row=r, column=6, value=f'=IF(E{r}="","",IF(SUM(H{r}:{last}{r})>0,SUM(H{r}:{last}{r}),{cnt}))')
        ex.cell(row=r, column=7, value=f'=IF(OR(E{r}="",F{r}=0),"",E{r}/F{r})')
        ex.cell(row=r, column=8 + N, value=f'=IF(AND(E{r}<>"",COUNT(H{r}:{last}{r})=0),1,0)')
    end = 4 + ROWS
    grid(ex, 5, end, 1, 8 + N, cjk=True, input_cols=(1, 2, 3, 4, 5) + tuple(range(8, 8 + N)),
         fmt={1: "mm/dd", 5: NT, 6: "0.##", 7: '#,##0.0'})
    for c in range(8, 9 + N):
        for r in range(5, end + 1):
            ex.cell(row=r, column=c).alignment = Alignment(horizontal="center")
    dv_list(ex, f"=成員設定!$B$8:$B${7+N}", f"D5:D{end}")
    dv_list(ex, "=成員設定!$D$8:$D$16", f"C5:C{end}")
    ex.conditional_formatting.add(f"D5:D{end}", FormulaRule(formula=[f'AND(D5<>"",COUNTIF(成員設定!$B$8:$B${7+N},D5)=0)'], fill=RED_FILL))
    widths(ex, {"A": 8, "B": 24, "C": 11, "D": 9, "E": 11, "F": 9, "G": 10})
    for i in range(N):
        ex.column_dimensions[CL(8 + i)].width = 7
    ex.column_dimensions[CL(8 + N)].width = 8
    ex.freeze_panes = "C5"; landscape(ex)

    so = wb.create_sheet("結算")
    title(so, "結算", None, cjk=True)
    so["A2"] = '=成員設定!B4&"　｜　收款人："&成員設定!B5'
    so["A2"].font = font(True, size=11, bold=True, color="52796F")
    kpi(so, 4, 1, "總花費", f"=SUM(支出紀錄!E5:E{end})", NT, cjk=True)
    kpi(so, 4, 3, "人數", f'={cnt}', "0", cjk=True)
    kpi(so, 4, 5, "平均每人", '=IF(C5>0,A5/C5,0)', NT, cjk=True)
    kpi(so, 4, 7, "支出筆數", f'=COUNT(支出紀錄!E5:E{end})', "0", cjk=True)
    for c in (1, 3, 5, 7):
        so.merge_cells(start_row=4, start_column=c, end_row=4, end_column=c + 1)
        so.merge_cells(start_row=5, start_column=c, end_row=5, end_column=c + 1)
    header_row(so, 8, ["成員", "已付", "應分攤", "差額", "狀態", "轉帳說明（可複製貼到群組）", "", "已轉帳"], cjk=True)
    so.merge_cells("F8:G8")
    G = f"支出紀錄!$G$5:$G${end}"
    FL = f"支出紀錄!${CL(8+N)}$5:${CL(8+N)}${end}"
    for i in range(N):
        r = 9 + i; s = 8 + i; col = CL(8 + i)
        so.cell(row=r, column=1, value=f'=IF(成員設定!B{s}="","",成員設定!B{s})')
        so.cell(row=r, column=2, value=f'=IF(A{r}="","",SUMIF(支出紀錄!$D$5:$D${end},A{r},支出紀錄!$E$5:$E${end}))')
        # blank weights on a row = everyone shares 1
        w = f"支出紀錄!${col}$5:${col}${end}"
        so.cell(row=r, column=3, value=f'=IF(A{r}="","",ROUND(SUMPRODUCT({G},{w})+SUMPRODUCT({G},{FL}),0))')
        so.cell(row=r, column=4, value=f'=IF(A{r}="","",B{r}-C{r})')
        so.cell(row=r, column=5, value=f'=IF(A{r}="","",IF(D{r}>0,"應收",IF(D{r}<0,"應付","已結清")))')
        so.cell(row=r, column=6, value=(f'=IF(A{r}="","",IF(A{r}=成員設定!$B$5,"收款人：先收齊再退款（差額 "&TEXT(D{r},"#,##0")&" 元）",'
                                         f'IF(D{r}<0,A{r}&" 轉給 "&成員設定!$B$5&" "&TEXT(-D{r},"#,##0")&" 元",'
                                         f'IF(D{r}>0,成員設定!$B$5&" 退給 "&A{r}&" "&TEXT(D{r},"#,##0")&" 元",A{r}&" 不用轉帳"))))'))
        so.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
    grid(so, 9, 8 + N, 1, 8, cjk=True, input_cols=(8,), fmt={2: NT, 3: NT, 4: NT})
    for r in range(9, 9 + N):
        so.cell(row=r, column=8).alignment = Alignment(horizontal="center")
    dv_list(so, '"✓"', f"H9:H{8+N}")
    so.conditional_formatting.add(f"A9:H{8+N}", FormulaRule(formula=['$H9="✓"'], fill=GREEN_FILL))
    so.conditional_formatting.add(f"E9:E{8+N}", FormulaRule(formula=['$E9="應付"'], fill=RED_FILL))
    so.conditional_formatting.add(f"E9:E{8+N}", FormulaRule(formula=['$E9="應收"'], fill=BLUE_FILL))
    r = 9 + N
    so.cell(row=r, column=1, value="合計")
    so.cell(row=r, column=2, value=f"=SUM(B9:B{r-1})"); so.cell(row=r, column=3, value=f"=SUM(C9:C{r-1})")
    so.cell(row=r, column=4, value=f"=SUM(D9:D{r-1})")
    so.cell(row=r, column=6, value="差額合計應接近 0（四捨五入可能有 1～2 元尾差）")
    grid(so, r, r, 1, 8, cjk=True, fmt={2: NT, 3: NT, 4: NT})
    for c in range(1, 9):
        so.cell(row=r, column=c).fill = CORN_FILL; so.cell(row=r, column=c).font = font(True, bold=True)
    widths(so, {"A": 12, "B": 13, "C": 13, "D": 13, "E": 10, "F": 30, "G": 14, "H": 9})
    landscape(so)

    ct = wb.create_sheet("類別統計")
    title(ct, "類別統計", None, cjk=True)
    header_row(ct, 4, ["類別", "金額", "占比", "平均每人"], cjk=True)
    for i in range(9):
        r = 5 + i
        ct.cell(row=r, column=1, value=f"=成員設定!D{8+i}")
        ct.cell(row=r, column=2, value=f'=IF(A{r}="","",SUMIF(支出紀錄!$C$5:$C${end},A{r},支出紀錄!$E$5:$E${end}))')
        ct.cell(row=r, column=3, value=f'=IF(OR(A{r}="",結算!$A$5=0),"",B{r}/結算!$A$5)')
        ct.cell(row=r, column=4, value=f'=IF(OR(A{r}="",結算!$C$5=0),"",B{r}/結算!$C$5)')
    ct["A14"] = "未分類"
    ct["B14"] = f'=SUM(支出紀錄!E5:E{end})-SUM(B5:B13)'
    ct["C14"] = '=IF(結算!$A$5=0,"",B14/結算!$A$5)'
    ct["D14"] = '=IF(結算!$C$5=0,"",B14/結算!$C$5)'
    ct["A15"] = "合計"; ct["B15"] = "=SUM(B5:B14)"; ct["C15"] = '=IF(結算!$A$5=0,"",B15/結算!$A$5)'
    ct["D15"] = '=IF(結算!$C$5=0,"",B15/結算!$C$5)'
    grid(ct, 5, 15, 1, 4, cjk=True, fmt={2: NT, 3: "0.0%", 4: NT})
    for c in range(1, 5):
        ct.cell(row=15, column=c).fill = CORN_FILL; ct.cell(row=15, column=c).font = font(True, bold=True)
    ch = BarChart(); ch.type = "bar"; ch.title = None; ch.legend = None; ch.height = 7.5; ch.width = 14
    ch.add_data(Reference(ct, min_col=2, min_row=4, max_row=13), titles_from_data=True)
    ch.set_categories(Reference(ct, min_col=1, min_row=5, max_row=13))
    ct.add_chart(ch, "F4")
    widths(ct, {"A": 14, "B": 14, "C": 10, "D": 14})
    landscape(ct)
    wb.active = 0
    wb.save(OUT + "group-expense-split-tw.xlsx")


mileage(); split()
print("ok")
