"""零用金＆費用報帳管理表 Excel 範本（繁體中文）."""
import sys
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, PatternFill, Font
from common import *

OUT = sys.argv[1]
CJ = True
NL = 300; L1 = 6; L2 = L1 + NL - 1
NR = 150; R1 = 6; R2 = R1 + NR - 1
MONEY = '#,##0;[Red]-#,##0'
LB = "零用金收支簿"; RB = "員工代墊款"


def grid(ws, r1, r2, c1, c2, inputs=(), fmt=None, center=()):
    for r in range(r1, r2 + 1):
        for cc in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=cc)
            cell.border = BORDER; cell.font = font(CJ, size=10)
            cell.alignment = Alignment(vertical="center", horizontal="center" if cc in center else None)
            if cc in inputs: cell.fill = INPUT_FILL
            elif cell.value is not None and str(cell.value).startswith("="): cell.fill = GREY_FILL
            if fmt and cc in fmt: cell.number_format = fmt[cc]


def dv_list(ws, formula, rng):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True); ws.add_data_validation(dv); dv.add(rng)


def kpi(ws, r, c, label, formula, fmtc="#,##0"):
    a = ws.cell(row=r, column=c, value=label)
    a.font = font(CJ, size=10, bold=True, color="FFFFFF"); a.fill = HEAD_FILL
    a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    b = ws.cell(row=r + 1, column=c, value=formula)
    b.font = font(CJ, size=15, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 32; ws.row_dimensions[r + 1].height = 36


wb = Workbook()
hw = wb.active; hw.title = "使用說明"
st = wb.create_sheet("基本設定"); lb = wb.create_sheet(LB); rp = wb.create_sheet("撥補申請單")
rb = wb.create_sheet(RB); mr = wb.create_sheet("月報表"); db = wb.create_sheet("總覽")

howto(hw, "零用金＆費用報帳管理表｜使用說明", [
    "## 內含 7 張工作表",
    "使用說明：本頁。",
    "基本設定：公司／部門名稱、年度、零用金定額、期初金額、餘額警戒線，以及費用科目、經手人、單據類型、核准狀態的下拉選單內容（都可以自己改）。",
    "零用金收支簿：每一筆零用金支出或撥補收入記一列（300 列）。自動編單號、算即時餘額；餘額低於警戒線會標色。支出列的「撥補批次」留空代表還沒請款撥補。",
    "撥補申請單：輸入批次號碼，自動列出該批次的所有支出明細（最多 40 筆）與各科目小計、撥補總額，可直接列印給主管簽核。",
    "員工代墊款：員工自己先付錢、事後報帳的紀錄（150 列）。填申請日、金額、核准狀態與付款日，自動算出待付天數，超過設定天數未付款會標紅。",
    "月報表：各費用科目 1～12 月支出統計（零用金支出＋員工代墊款合計），含每月合計與全年合計。",
    "總覽：目前零用金餘額、待撥補金額、建議撥補金額、帳實核對（現金盤點差額）、本月支出、未付代墊款、各科目年度支出圖表。",
    "## 快速開始",
    "1) 到「基本設定」填公司名稱、年度、零用金定額（例如 10,000）和期初金額。科目、經手人可依公司習慣修改。",
    "2) 刪除各表的範例資料（只刪米黃色輸入格內容即可；灰色格是公式，請勿刪除）。",
    "3) 每次用零用金付款：在「零用金收支簿」記日期、摘要、科目、經手人、單據類型、單據號碼與支出金額。",
    "4) 要請款撥補時：把這次要報的支出列，在「撥補批次」欄填同一個號碼（例如 1）。到「撥補申請單」輸入批次號 1 → 列印送簽。",
    "5) 撥補的錢領回來後：在收支簿新增一列，「撥補收入」填金額、摘要寫「第 1 批撥補」，餘額會自動回升。",
    "## 什麼是「定額零用金」",
    "常見做法是公司先撥一筆固定金額（定額）給保管人，支出後憑單據向公司請款補回，補回後現金又回到定額。本表的「帳實核對」就是檢查：目前餘額＋還沒撥補的支出，是否等於定額。如果你的公司不是用定額制，可以只看餘額與月報表。",
    "## 小提醒",
    "現金盤點：在「總覽」填入實際點算的現金，表格會算出與帳上餘額的差額，方便月底對帳。",
    "單據類型、科目名稱僅為整理用途，實際入帳科目與憑證規定請依貴公司會計制度或會計師建議為準。",
    "日期請用 2027/1/5 這種格式輸入；年度改成其他年份時，月報表會跟著換算。",
    "## 需要的軟體",
    "Microsoft Excel 2010 以上（Windows／Mac）、Excel 網頁版、Google 試算表、LibreOffice Calc 皆可使用，不含巨集。",
], cjk=True)

# ---- 基本設定
title(st, "基本設定", "米黃色格子可以自由修改。", cjk=True)
rows = [("公司／部門名稱", "範例：好日子設計工作室"), ("年度（西元）", 2027), ("零用金定額", 10000),
        ("期初零用金金額", 10000), ("餘額警戒線（低於此金額提醒撥補）", 2000), ("代墊款超過幾天未付要提醒", 14)]
for i, (k, v) in enumerate(rows):
    r = 4 + i
    a = st.cell(row=r, column=2, value=k); a.font = font(CJ, bold=True); a.border = BORDER
    b = st.cell(row=r, column=3, value=v); b.font = font(CJ, size=11, bold=True, color=DARK); b.border = BORDER
    b.fill = INPUT_FILL; b.alignment = Alignment(horizontal="center")
    if isinstance(v, int) and v > 100 and r != 5: b.number_format = "#,##0"
    st.row_dimensions[r].height = 24
LISTS = [("費用科目", ["文具用品", "郵電費", "交通費", "運費", "伙食費", "交際費", "雜項購置", "清潔用品", "修繕費", "書報雜誌", "印刷費", "其他"]),
         ("經手人", ["王小明", "林美華", "陳志豪", "張雅婷"]),
         ("單據類型", ["電子發票", "二聯式發票", "三聯式發票", "收據", "車票／票根", "無單據（另附說明）"]),
         ("核准狀態", ["待核准", "已核准", "已付款", "退回"])]
for j, (h, items) in enumerate(LISTS):
    col = 2 + j
    header_row(st, 12, [h], cjk=True, start_col=col)
    for i in range(15):
        c = st.cell(row=13 + i, column=col, value=items[i] if i < len(items) and h != "核准狀態" else (items[i] if i < len(items) else None))
        c.border = BORDER; c.font = font(CJ, size=10)
        if h != "核准狀態": c.fill = INPUT_FILL
st["B29"] = "※「核准狀態」四個選項有公式在使用，請勿修改文字。"; st["B29"].font = font(CJ, size=9, italic=True, color="6B7280")
widths(st, {"A": 3, "B": 34, "C": 22, "D": 22, "E": 22})
CAT = "基本設定!$B$13:$B$27"; PPL = "基本設定!$C$13:$C$27"; DOC = "基本設定!$D$13:$D$27"; APV = "基本設定!$E$13:$E$16"
YEAR = "基本設定!$C$5"; QUOTA = "基本設定!$C$6"; OPEN = "基本設定!$C$7"; WARN = "基本設定!$C$8"; DAYS = "基本設定!$C$9"

# ---- 零用金收支簿
title(lb, "零用金收支簿", "每筆支出或撥補記一列。灰色欄自動計算。", cjk=True)
lb["H2"] = "目前餘額："; lb["I2"] = "=總覽!B5"; lb["I2"].number_format = MONEY
lb["H2"].font = font(CJ, bold=True); lb["I2"].font = font(CJ, size=12, bold=True, color=DARK)
H = ["單號", "日期", "摘要", "費用科目", "經手人", "單據類型", "單據號碼", "支出金額", "撥補收入", "餘額", "撥補批次", "備註", "批次索引"]
header_row(lb, 5, H, cjk=True)
EX = [("2027/1/4", "影印紙 5 包、原子筆", "文具用品", "林美華", "電子發票", "AB-12345678", 650, None, 1),
      ("2027/1/6", "快遞寄送合約", "運費", "王小明", "收據", "", 180, None, 1),
      ("2027/1/8", "拜訪客戶計程車資", "交通費", "陳志豪", "收據", "", 345, None, 1),
      ("2027/1/12", "會議便當 6 個", "伙食費", "張雅婷", "電子發票", "CD-87654321", 720, None, 1),
      ("2027/1/15", "第 1 批撥補", "", "林美華", "", "", None, 1895, None),
      ("2027/1/20", "清潔劑、垃圾袋", "清潔用品", "林美華", "二聯式發票", "EF-11223344", 260, None, None)]
import datetime as dt
for i in range(NL):
    r = L1 + i
    if i < len(EX):
        d, s, cat, who, doc, no, out, inn, bt = EX[i]
        y, m, dd = map(int, d.split("/"))
        lb.cell(row=r, column=2, value=dt.date(y, m, dd))
        for col, v in zip((3, 4, 5, 6, 7, 8, 9, 11), (s, cat, who, doc, no, out, inn, bt)):
            if v not in ("", None): lb.cell(row=r, column=col, value=v)
    lb.cell(row=r, column=1, value='=IF(AND(H{r}="",I{r}=""),"",TEXT(COUNTA($B${a}:B{r}),"000"))'.format(r=r, a=L1))
    lb.cell(row=r, column=10, value='=IF(AND(H{r}="",I{r}=""),"",{o}+SUM($I${a}:I{r})-SUM($H${a}:H{r}))'.format(r=r, a=L1, o=OPEN))
    lb.cell(row=r, column=13, value='=IF(OR(K{r}="",H{r}=""),"",K{r}&"-"&COUNTIFS($K${a}:K{r},K{r},$H${a}:H{r},"<>"))'.format(r=r, a=L1))
grid(lb, L1, L2, 1, 13, inputs=(2, 3, 4, 5, 6, 7, 8, 9, 11, 12), fmt={2: "yyyy/m/d", 8: MONEY, 9: MONEY, 10: MONEY}, center=(1, 2, 11))
dv_list(lb, CAT, "D%d:D%d" % (L1, L2)); dv_list(lb, PPL, "E%d:E%d" % (L1, L2)); dv_list(lb, DOC, "F%d:F%d" % (L1, L2))
lb.conditional_formatting.add("J%d:J%d" % (L1, L2), FormulaRule(formula=['AND(ISNUMBER($J{0}),$J{0}<{1})'.format(L1, WARN)], fill=AMBER_FILL))
lb.conditional_formatting.add("J%d:J%d" % (L1, L2), FormulaRule(formula=['AND(ISNUMBER($J{0}),$J{0}<0)'.format(L1)], fill=RED_FILL))
lb.conditional_formatting.add("K%d:K%d" % (L1, L2), FormulaRule(formula=['AND($H{0}<>"",$K{0}="")'.format(L1)], fill=PatternFill("solid", fgColor="FDE2C8")))
widths(lb, {"A": 7, "B": 12, "C": 28, "D": 12, "E": 10, "F": 15, "G": 15, "H": 11, "I": 11, "J": 11, "K": 9, "L": 18, "M": 8})
lb.column_dimensions["M"].hidden = True
lb.freeze_panes = "C6"; lb.auto_filter.ref = "A5:L%d" % L2; landscape(lb); lb.print_title_rows = "5:5"

# ---- 撥補申請單
title(rp, "零用金撥補申請單", "在 C4 輸入批次號碼，明細與小計自動帶出，可直接列印。", cjk=True)
lab = [("撥補批次號碼", 1), ("申請單位", "=基本設定!C4"), ("申請日期", "=TODAY()")]
for i, (k, v) in enumerate(lab):
    r = 4 + i
    a = rp.cell(row=r, column=2, value=k); a.font = font(CJ, bold=True); a.border = BORDER
    b = rp.cell(row=r, column=3, value=v); b.font = font(CJ, size=11, bold=True, color=DARK); b.border = BORDER
    b.fill = INPUT_FILL if i != 1 else GREY_FILL
rp["C6"].number_format = "yyyy/m/d"
rp.merge_cells("C5:E5")
rp["F4"] = "撥補總額"; rp["F4"].font = font(CJ, bold=True, color="FFFFFF"); rp["F4"].fill = HEAD_FILL
rp["F4"].alignment = Alignment(horizontal="center")
rp["G4"] = '=SUMIFS(%s!$H$%d:$H$%d,%s!$K$%d:$K$%d,C4)' % (LB, L1, L2, LB, L1, L2)
rp["G4"].number_format = "#,##0"; rp["G4"].font = font(CJ, size=14, bold=True, color=DARK); rp["G4"].fill = PatternFill("solid", fgColor=LIGHT)
rp["F5"] = "筆數"; rp["F5"].font = font(CJ, bold=True)
rp["G5"] = '=COUNTIFS(%s!$K$%d:$K$%d,C4,%s!$H$%d:$H$%d,"<>")' % (LB, L1, L2, LB, L1, L2)
rp["F6"] = '=IF(G5>40,"※ 超過 40 筆，請分批列印","")'; rp["F6"].font = font(CJ, size=9, color="C0392B")
for c in ("F4", "G4", "F5", "G5"): rp[c].border = BORDER
header_row(rp, 8, ["#", "日期", "單號", "摘要", "費用科目", "經手人", "單據類型", "金額"], cjk=True)
COLS = {2: "B", 3: "A", 4: "C", 5: "D", 6: "E", 7: "F", 8: "H"}
for k in range(1, 41):
    r = 8 + k
    rp.cell(row=r, column=1, value=k)
    m = 'MATCH($C$4&"-%d",%s!$M$%d:$M$%d,0)' % (k, LB, L1, L2)
    for col, src in COLS.items():
        rp.cell(row=r, column=col, value='=IFERROR(INDEX(%s!$%s$%d:$%s$%d,%s),"")' % (LB, src, L1, src, L2, m))
grid(rp, 9, 48, 1, 8, fmt={2: "yyyy/m/d", 8: "#,##0"}, center=(1, 2, 3))
header_row(rp, 8, ["科目小計", "金額"], cjk=True, start_col=10)
for i in range(15):
    r = 9 + i
    rp.cell(row=r, column=10, value='=IF(基本設定!B%d="","",基本設定!B%d)' % (13 + i, 13 + i))
    rp.cell(row=r, column=11, value='=IF(J{r}="","",SUMIFS({lb}!$H${a}:$H${b},{lb}!$K${a}:$K${b},$C$4,{lb}!$D${a}:$D${b},J{r}))'.format(r=r, lb=LB, a=L1, b=L2))
rp.cell(row=24, column=10, value="合計"); rp.cell(row=24, column=11, value="=SUM(K9:K23)")
grid(rp, 9, 24, 10, 11, fmt={11: "#,##0"})
rp["J24"].font = rp["K24"].font = font(CJ, bold=True)
for i, t in enumerate(["申請人", "主管核准", "會計"]):
    c = rp.cell(row=27 + i * 3, column=10, value=t + "：＿＿＿＿＿＿"); c.font = font(CJ, size=11)
widths(rp, {"A": 5, "B": 18, "C": 12, "D": 26, "E": 11, "F": 11, "G": 13, "H": 10, "I": 3, "J": 16, "K": 12})
landscape(rp); rp.page_setup.fitToHeight = 1

# ---- 員工代墊款
title(rb, "員工代墊款報帳紀錄", "員工先自掏腰包、事後報帳的費用。灰色欄自動計算。", cjk=True)
H2 = ["申請日", "員工", "項目說明", "費用科目", "單據類型", "金額", "核准狀態", "付款日", "待付天數", "提醒", "備註"]
header_row(rb, 5, H2, cjk=True)
EX2 = [("2027/1/5", "陳志豪", "高鐵來回 台北－台中 客戶拜訪", "交通費", "車票／票根", 1400, "已付款", "2027/1/10"),
       ("2027/1/9", "張雅婷", "設計參考書籍 2 本", "書報雜誌", "電子發票", 860, "已核准", None),
       ("2027/1/18", "王小明", "客戶伴手禮", "交際費", "二聯式發票", 1200, "待核准", None),
       ("2027/1/21", "林美華", "辦公室延長線", "雜項購置", "電子發票", 399, "退回", None)]
for i in range(NR):
    r = R1 + i
    if i < len(EX2):
        d, who, s, cat, doc, amt, apv, pd = EX2[i]
        y, m, dd = map(int, d.split("/")); rb.cell(row=r, column=1, value=dt.date(y, m, dd))
        for col, v in zip((2, 3, 4, 5, 6, 7), (who, s, cat, doc, amt, apv)): rb.cell(row=r, column=col, value=v)
        if pd:
            y, m, dd = map(int, pd.split("/")); rb.cell(row=r, column=8, value=dt.date(y, m, dd))
    rb.cell(row=r, column=9, value='=IF(OR(A{r}="",F{r}="",H{r}<>"",G{r}="退回"),"",MAX(0,TODAY()-A{r}))'.format(r=r))
    rb.cell(row=r, column=10, value='=IF(A{r}="","",IF(G{r}="退回","已退回",IF(H{r}<>"","已付清",IF(I{r}>{d},"逾期未付","處理中"))))'.format(r=r, d=DAYS))
grid(rb, R1, R2, 1, 11, inputs=(1, 2, 3, 4, 5, 6, 7, 8, 11), fmt={1: "yyyy/m/d", 6: "#,##0", 8: "yyyy/m/d"}, center=(1, 7, 8, 9, 10))
dv_list(rb, PPL, "B%d:B%d" % (R1, R2)); dv_list(rb, CAT, "D%d:D%d" % (R1, R2)); dv_list(rb, DOC, "E%d:E%d" % (R1, R2)); dv_list(rb, APV, "G%d:G%d" % (R1, R2))
rb.conditional_formatting.add("J%d:J%d" % (R1, R2), FormulaRule(formula=['$J%d="逾期未付"' % R1], fill=RED_FILL, font=Font(bold=True, color="9B1C1C")))
rb.conditional_formatting.add("J%d:J%d" % (R1, R2), FormulaRule(formula=['$J%d="已付清"' % R1], fill=GREEN_FILL))
widths(rb, {"A": 12, "B": 10, "C": 30, "D": 12, "E": 15, "F": 10, "G": 11, "H": 12, "I": 9, "J": 11, "K": 18})
rb.freeze_panes = "C6"; rb.auto_filter.ref = "A5:K%d" % R2; landscape(rb); rb.print_title_rows = "5:5"

# ---- 月報表
title(mr, "月報表：各科目每月支出", "零用金支出＋員工代墊款（不含「退回」）合計。年度在基本設定修改。", cjk=True)
mr["H2"] = '="年度："&基本設定!C5'; mr["H2"].font = font(CJ, bold=True, color=DARK)
header_row(mr, 4, ["費用科目"] + ["%d 月" % m for m in range(1, 13)] + ["全年合計"], cjk=True)
LBR = lambda c: "%s!$%s$%d:$%s$%d" % (LB, c, L1, c, L2)
RBR = lambda c: "%s!$%s$%d:$%s$%d" % (RB, c, R1, c, R2)
for i in range(15):
    r = 5 + i
    mr.cell(row=r, column=1, value='=IF(基本設定!B%d="","",基本设定!B%d)'.replace("基本设定", "基本設定") % (13 + i, 13 + i))
    for m in range(1, 13):
        col = 1 + m
        s = 'DATE(%s,%d,1)' % (YEAR, m); e = 'DATE(%s,%d,1)' % (YEAR, m + 1) if m < 12 else 'DATE(%s+1,1,1)' % YEAR
        f = ('=IF($A{r}="","",SUMIFS({lh},{ld},$A{r},{lb},">="&{s},{lb},"<"&{e})'
             '+SUMIFS({rf},{rd},$A{r},{ra},">="&{s},{ra},"<"&{e})-SUMIFS({rf},{rd},$A{r},{ra},">="&{s},{ra},"<"&{e},{rg},"退回"))').format(
            r=r, lh=LBR("H"), ld=LBR("D"), lb=LBR("B"), rf=RBR("F"), rd=RBR("D"), ra=RBR("A"), rg=RBR("G"), s=s, e=e)
        mr.cell(row=r, column=col, value=f)
    mr.cell(row=r, column=14, value='=IF($A{r}="","",SUM(B{r}:M{r}))'.format(r=r))
mr.cell(row=20, column=1, value="每月合計")
for col in range(2, 15):
    L = mr.cell(row=4, column=col).column_letter
    mr.cell(row=20, column=col, value="=SUM(%s5:%s19)" % (L, L))
grid(mr, 5, 20, 1, 14, fmt={c: "#,##0;-#,##0;\"-\"" for c in range(2, 15)}, center=())
for col in range(1, 15): mr.cell(row=20, column=col).font = font(CJ, bold=True)
widths(mr, {"A": 14, **{chr(66 + i): 8.5 for i in range(12)}, "N": 11})
landscape(mr)

# ---- 總覽
title(db, "總覽", "數字全部自動更新。", cjk=True)
db["A4"] = "目前零用金餘額"; db["B4"] = None
kpi(db, 4, 2, "目前零用金餘額", '=%s+SUM(%s)-SUM(%s)' % (OPEN, LBR("I"), LBR("H")))
db["A4"] = None
kpi(db, 4, 3, "待撥補金額\n（未填批次的支出）", '=SUMIFS(%s,%s,"")' % (LBR("H"), LBR("K")))
kpi(db, 4, 4, "建議撥補金額\n（補回定額）", '=MAX(0,%s-B5)' % QUOTA)
kpi(db, 4, 5, "本月支出\n（零用金＋代墊）",
    '=SUMIFS({h},{b},">="&DATE(YEAR(TODAY()),MONTH(TODAY()),1),{b},"<"&EDATE(DATE(YEAR(TODAY()),MONTH(TODAY()),1),1))'
    '+SUMIFS({f},{a},">="&DATE(YEAR(TODAY()),MONTH(TODAY()),1),{a},"<"&EDATE(DATE(YEAR(TODAY()),MONTH(TODAY()),1),1),{g},"<>退回")'.format(
        h=LBR("H"), b=LBR("B"), f=RBR("F"), a=RBR("A"), g=RBR("G")))
kpi(db, 4, 6, "未付代墊款", '=SUMIFS(%s,%s,"<>已付清",%s,"<>已退回")' % (RBF := RBR("F"), RBR("J"), RBR("J")))
kpi(db, 4, 7, "逾期未付筆數", '=COUNTIF(%s,"逾期未付")' % RBR("J"), "0")
db["B7"] = '=IF(B5<0,"⚠ 餘額為負，請檢查記帳",IF(B5<%s,"⚠ 餘額低於警戒線，建議申請撥補","✓ 餘額正常"))' % WARN
db["B7"].font = font(CJ, size=11, bold=True, color="9B1C1C")
db.merge_cells("B7:G7")
header_row(db, 9, ["帳實核對", "金額"], cjk=True, start_col=2)
chk = [("零用金定額", "=%s" % QUOTA), ("帳上餘額", "=B5"), ("＋ 待撥補支出", "=C5"), ("＝ 合計", "=C11+C12"),
       ("與定額差異（應為 0）", "=C13-C10"), ("實際盤點現金（請填）", None), ("盤點差額（實際－帳上）", '=IF(C15="","",C15-C11)')]
for i, (k, v) in enumerate(chk):
    r = 10 + i
    db.cell(row=r, column=2, value=k); db.cell(row=r, column=3, value=v)
grid(db, 10, 16, 2, 3, inputs=(), fmt={3: MONEY})
db["C15"].fill = INPUT_FILL
db["D14"] = '=IF(C14=0,"✓ 一致","※ 不一致：可能期初金額不等於定額，或撥補金額與請款不同")'; db["D14"].font = font(CJ, size=9, color="6B7280")
header_row(db, 18, ["費用科目", "零用金支出", "員工代墊", "合計"], cjk=True, start_col=2)
for i in range(15):
    r = 19 + i
    db.cell(row=r, column=2, value='=IF(基本設定!B%d="","",基本設定!B%d)' % (13 + i, 13 + i))
    db.cell(row=r, column=3, value='=IF(B{r}="","",SUMIFS({h},{d},B{r}))'.format(r=r, h=LBR("H"), d=LBR("D")))
    db.cell(row=r, column=4, value='=IF(B{r}="","",SUMIFS({f},{d},B{r},{g},"<>退回"))'.format(r=r, f=RBR("F"), d=RBR("D"), g=RBR("G")))
    db.cell(row=r, column=5, value='=IF(B{r}="","",C{r}+D{r})'.format(r=r))
grid(db, 19, 33, 2, 5, fmt={3: "#,##0", 4: "#,##0", 5: "#,##0"})
ch = BarChart(); ch.type = "bar"; ch.title = "各科目支出合計（全部期間）"; ch.legend = None
ch.add_data(Reference(db, min_col=5, min_row=18, max_row=30), titles_from_data=True)
ch.set_categories(Reference(db, min_col=2, min_row=19, max_row=30))
ch.height = 9; ch.width = 14
db.add_chart(ch, "G18")
widths(db, {"A": 3, "B": 22, "C": 18, "D": 18, "E": 18, "F": 14, "G": 14})
landscape(db); db.page_setup.fitToHeight = 1

wb.save(OUT)
print("saved", OUT)
