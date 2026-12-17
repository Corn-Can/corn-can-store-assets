"""買房看屋比較＆購屋預算表 - Excel 範本（繁體中文）."""
import sys
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, ColorScaleRule
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, PatternFill, Font
from common import *

OUT = sys.argv[1]
NH = 30; H1 = 6; H2 = H1 + NH - 1
SB = "購屋預算"; HL = "看屋紀錄"; SC = "評分比較"


def cf(c, size=10, bold=False, color="374151"):
    c.font = font(True, size=size, bold=bold, color=color)


def grid(ws, r1, r2, c1, c2, inputs=(), fmt=None, center=()):
    for r in range(r1, r2 + 1):
        for cc in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=cc)
            cell.border = BORDER; cf(cell)
            cell.alignment = Alignment(vertical="center", horizontal="center" if cc in center else None)
            if cc in inputs: cell.fill = INPUT_FILL
            elif cell.value is not None and str(cell.value).startswith("="): cell.fill = GREY_FILL
            if fmt and cc in fmt: cell.number_format = fmt[cc]


def dv_list(ws, formula, rng):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True); ws.add_data_validation(dv); dv.add(rng)


def kpi(ws, r, c, label, formula, fmtc="#,##0"):
    a = ws.cell(row=r, column=c, value=label)
    a.font = font(True, size=10, bold=True, color="FFFFFF"); a.fill = HEAD_FILL
    a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    b = ws.cell(row=r + 1, column=c, value=formula)
    b.font = font(True, size=15, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center"); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 32; ws.row_dimensions[r + 1].height = 36


def kv(ws, r, label, val, inp, fmtv=None, note=None):
    a = ws.cell(row=r, column=2, value=label); cf(a, bold=True); a.border = BORDER
    a.alignment = Alignment(vertical="center", wrap_text=True)
    b = ws.cell(row=r, column=3, value=val); cf(b, 11, True, DARK); b.border = BORDER
    b.fill = INPUT_FILL if inp else GREY_FILL; b.alignment = Alignment(horizontal="right", vertical="center")
    if fmtv: b.number_format = fmtv
    if note:
        n = ws.cell(row=r, column=4, value=note); n.font = font(True, size=9, italic=True, color="6B7280")
        n.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = 24


wb = Workbook()
hw = wb.active; hw.title = "使用說明"
bd = wb.create_sheet(SB); hl = wb.create_sheet(HL); sc = wb.create_sheet(SC)
ck = wb.create_sheet("看屋檢查清單"); am = wb.create_sheet("房貸試算")

howto(hw, "買房看屋比較＆購屋預算表｜使用說明", [
    "## 內含 6 個工作表",
    "使用說明：本頁。",
    "購屋預算：輸入家庭月收入、存款、自備成數、房貸利率與年限、寬限期，自動算出貸款金額、寬限期內／後月付金、房貸負擔率，並依你設定的負擔率上限反推「可負擔總價」。另有購屋雜支清單，算出總共要準備多少現金、和存款相比還差多少。",
    "看屋紀錄：最多 30 間物件。輸入總價、權狀坪數、公設比、車位價格與坪數、屋齡、管理費、通勤時間等，自動算出扣車位單價、實際使用坪數、實際每坪價格、預估月付金與負擔率，超出預算或負擔率過高會標色。",
    "評分比較：自訂 8 項評分標準與權重（例如交通、生活機能、屋況、採光），每間物件 1～5 分，自動算加權總分與排名，第一名標綠。",
    "看屋檢查清單：40 項看屋時要確認的重點（屋況、管線、社區管理、周邊環境、文件），可同時比較 3 間物件，自動統計「有疑慮」的項目數。",
    "房貸試算：依購屋預算的條件產生逐月攤還表（最長 40 年、含寬限期），顯示每期本金、利息與剩餘本金，並統計總利息與總還款金額。",
    "## 快速開始",
    "1）先到「購屋預算」把淺黃色格子改成你家的數字。金額單位：月收入、存款、雜支為「元」；房屋總價為「萬元」。",
    "2）每看一間房，就在「看屋紀錄」新增一列。灰色格子是公式，不用輸入。範例資料（5 列）可以直接刪除淺黃色格子的內容。",
    "3）看完幾間後，到「評分比較」幫每間打分數；權重可以依你家重視的程度調整（權重合計不一定要 100，系統會自動換算）。",
    "4）約第二次看屋時，帶著「看屋檢查清單」逐項確認，有疑慮的項目選「✗」或「?」。",
    "## 計算方式說明",
    "月付金採本息平均攤還：寬限期內只繳利息；寬限期結束後，以剩餘年限平均攤還本金與利息。",
    "房貸負擔率 = 寬限期後月付金 ÷ 家庭月收入。負擔率上限由你自行設定（範本預設 30%，只是常見的參考值，請依自己的收支與家庭狀況調整）。",
    "可負擔總價 = 依負擔率上限算出的月付金，反推最高可貸金額，再除以（1－自備成數）。",
    "扣車位單價 =（總價－車位價格）÷（權狀坪數－車位坪數）。實際使用坪數 =（權狀坪數－車位坪數）×（1－公設比）。",
    "## 注意事項",
    "本範本為個人試算與紀錄工具，不構成投資、貸款或法律建議。實際可貸成數、利率、寬限期與費用以銀行核貸、合約與代書／地政士說明為準。",
    "房貸利率多為機動利率，試算以單一利率計算，實際月付金會隨利率調整而變動。",
    "購屋雜支（代書費、契稅、規費、仲介服務費、保險等）請依實際報價或估價填寫，範本中的數字只是示範。",
    "## 需要的軟體",
    "Microsoft Excel 2010 以上（Windows／Mac）、Excel 網頁版、Google 試算表、LibreOffice Calc 皆可使用，不含巨集。",
], cjk=True)

# ---- 購屋預算
title(bd, "購屋預算", "淺黃色格子請自行輸入；灰色格子會自動計算。", cjk=True)
rows = [
    (4, "家庭月收入（元，稅後）", 165000, True, "#,##0", "夫妻／家人合計，可用於還房貸的收入"),
    (5, "目前可動用存款（元）", 4200000, True, "#,##0", None),
    (6, "保留緊急預備金（元）", 400000, True, "#,##0", "買房後仍要留在手邊的錢"),
    (7, "目標房屋總價（萬元）", 1450, True, "#,##0", "含車位"),
    (8, "自備款成數", 0.2, True, "0%", "例：2 成填 20%"),
    (9, "房貸年利率", 0.022, True, "0.000%", "請依銀行核定利率填寫"),
    (10, "貸款年限（年）", 30, True, "0", None),
    (11, "寬限期（年，無則填 0）", 3, True, "0", "寬限期內只繳利息"),
    (12, "房貸負擔率上限", 0.3, True, "0%", "自訂警戒線"),
]
for r, lab, v, inp, f, n in rows:
    kv(bd, r, lab, v, inp, f, n)
calc = [
    (14, "自備款（元）", "=C7*10000*C8", "#,##0"),
    (15, "貸款金額（元）", "=C7*10000-C14", "#,##0"),
    (16, "寬限期內月付金（只繳利息）", "=IF(C11>0,C15*C9/12,\"無寬限期\")", "#,##0"),
    (17, "寬限期後月付金（本息攤還）", "=IF(C9=0,C15/((C10-C11)*12),PMT(C9/12,(C10-C11)*12,-C15))", "#,##0"),
    (18, "房貸負擔率（寬限期後）", "=IF(C4=0,0,C17/C4)", "0.0%"),
    (19, "負擔率判斷", "=IF(C18>C12,\"超過上限\",IF(C18>C12*0.85,\"接近上限\",\"在上限內\"))", None),
    (20, "依上限可負擔月付金", "=C4*C12", "#,##0"),
    (21, "反推最高可貸金額（元）", "=IF(C9=0,C20*(C10-C11)*12,PV(C9/12,(C10-C11)*12,-C20))", "#,##0"),
    (22, "反推可負擔總價（萬元）", "=C21/(1-C8)/10000", "#,##0"),
    (23, "總利息（整個貸款期間）", "=IF(C11>0,C16*C11*12,0)+C17*(C10-C11)*12-C15", "#,##0"),
]
for r, lab, v, f in calc:
    kv(bd, r, lab, v, False, f)
bd.conditional_formatting.add("C19", FormulaRule(formula=['C19="超過上限"'], fill=RED_FILL, font=Font(bold=True, color="9B1C1C")))
bd.conditional_formatting.add("C19", FormulaRule(formula=['C19="接近上限"'], fill=AMBER_FILL))
bd.conditional_formatting.add("C19", FormulaRule(formula=['C19="在上限內"'], fill=GREEN_FILL))
dvp = DataValidation(type="decimal", operator="between", formula1="0", formula2="1"); bd.add_data_validation(dvp); dvp.add("C8"); dvp.add("C12")
dvy = DataValidation(type="whole", operator="between", formula1="1", formula2="40"); bd.add_data_validation(dvy); dvy.add("C10")
dvg = DataValidation(type="whole", operator="between", formula1="0", formula2="10"); bd.add_data_validation(dvg); dvg.add("C11")

header_row(bd, 3, ["項目", "預估金額（元）", "備註"], cjk=True, start_col=6)
FEES = [("代書費（地政士）", 20000, "依報價"), ("契稅", 30000, "依核定稅額"), ("印花稅", 10000, "依核定稅額"),
        ("登記規費", 10000, None), ("仲介服務費", 150000, "依合約約定"), ("履約保證費", 6000, None),
        ("房貸設定與開辦相關費用", 8000, "依銀行報價"), ("住宅火險／地震險", 3000, None),
        ("搬家費", 20000, None), ("裝修／油漆", 300000, None), ("家具家電", 150000, None),
        ("窗簾、燈具、雜項", 40000, None), (None, None, None), (None, None, None)]
for i, (a, b, n) in enumerate(FEES):
    r = 4 + i
    bd.cell(row=r, column=6, value=a); bd.cell(row=r, column=7, value=b); bd.cell(row=r, column=8, value=n)
grid(bd, 4, 17, 6, 8, inputs=(6, 7, 8), fmt={7: "#,##0"}, center=())
for r in range(4, 18): bd.cell(row=r, column=6).font = font(True, size=10)
bd.cell(row=18, column=6, value="雜支合計"); bd.cell(row=18, column=7, value="=SUM(G4:G17)")
bd.cell(row=20, column=6, value="需準備現金合計（自備款＋雜支＋預備金）"); bd.cell(row=20, column=7, value="=C14+G18+C6")
bd.cell(row=21, column=6, value="目前存款"); bd.cell(row=21, column=7, value="=C5")
bd.cell(row=22, column=6, value="資金缺口（負數＝還差）"); bd.cell(row=22, column=7, value="=G21-G20")
bd.cell(row=23, column=6, value="資金判斷"); bd.cell(row=23, column=7, value='=IF(G22>=0,"資金足夠","還差 "&TEXT(-G22,"#,##0")&" 元")')
for r in (18, 20, 21, 22, 23):
    for cc in (6, 7):
        c = bd.cell(row=r, column=cc); c.border = BORDER; cf(c, bold=True)
        c.alignment = Alignment(vertical="center", horizontal="right" if cc == 7 else None, wrap_text=True)
    bd.cell(row=r, column=7).number_format = "#,##0"; bd.cell(row=r, column=7).fill = GREY_FILL
    bd.row_dimensions[r].height = 26
bd.conditional_formatting.add("G23", FormulaRule(formula=['LEFT(G23,2)="還差"'], fill=RED_FILL, font=Font(bold=True, color="9B1C1C")))
bd.conditional_formatting.add("G23", FormulaRule(formula=['G23="資金足夠"'], fill=GREEN_FILL))
bd["B26"] = "※ 試算僅供參考，實際貸款條件與費用以銀行核貸、合約及地政士說明為準。雜支金額為示範，請依實際報價修改。"
bd["B26"].font = font(True, size=9, italic=True, color="6B7280")
widths(bd, {"A": 3, "B": 30, "C": 16, "D": 26, "E": 3, "F": 42, "G": 18, "H": 16})
landscape(bd); bd.page_setup.fitToHeight = 1

# ---- 看屋紀錄
title(hl, "看屋紀錄", "每看一間就新增一列。總價、車位價格單位：萬元；管理費單位：元／月。", cjk=True)
H = ["#", "物件名稱", "區域", "類型", "看屋日期", "總價（萬）", "權狀坪數", "公設比", "車位價格（萬）", "車位坪數",
     "屋齡（年）", "樓層", "管理費／月", "通勤（分鐘）", "狀態", "備註",
     "扣車位單價（萬／坪）", "實際使用坪數", "實際每坪（萬）", "預估月付金", "負擔率", "提醒"]
header_row(hl, 5, H, cjk=True)
EX = [("A 社區 3 房", "新北市", "電梯大樓", "2027/01/09", 1480, 38.5, 0.33, 180, 10, 8, "9/15", 2800, 35, "考慮中", "近捷運，採光好"),
      ("B 華廈 3 房", "新北市", "華廈", "2027/01/10", 1280, 33.2, 0.22, 0, 0, 25, "4/7", 1200, 30, "考慮中", "無車位，需整修"),
      ("C 新成屋 2 房", "桃園市", "電梯大樓", "2027/01/16", 1150, 34.0, 0.35, 150, 9, 1, "12/22", 2500, 55, "已出價", "通勤較久"),
      ("D 公寓 3 房", "台北市", "公寓", "2027/01/17", 1690, 30.5, 0.08, 0, 0, 42, "3/5", 0, 20, "放棄", "屋齡高、管線老舊"),
      ("E 社區 4 房", "新北市", "電梯大樓", "2027/01/23", 1860, 52.0, 0.34, 220, 11, 12, "6/14", 3600, 40, "考慮中", "空間大但超預算")]
import datetime as dt
for i in range(NH):
    r = H1 + i
    hl.cell(row=r, column=1, value=i + 1)
    if i < len(EX):
        e = list(EX[i]); e[3] = dt.datetime.strptime(e[3], "%Y/%m/%d").date()
        for j, v in enumerate(e):
            hl.cell(row=r, column=2 + j, value=v)
    hl.cell(row=r, column=17, value='=IF(OR(F{r}="",G{r}=""),"",IFERROR((F{r}-N(I{r}))/(G{r}-N(J{r})),""))'.format(r=r))
    hl.cell(row=r, column=18, value='=IF(G{r}="","",(G{r}-N(J{r}))*(1-N(H{r})))'.format(r=r))
    hl.cell(row=r, column=19, value='=IF(OR(F{r}="",R{r}="",R{r}=0),"",(F{r}-N(I{r}))/R{r})'.format(r=r))
    hl.cell(row=r, column=20, value=('=IF(F{r}="","",IF({s}!$C$9=0,F{r}*10000*(1-{s}!$C$8)/(({s}!$C$10-{s}!$C$11)*12),'
                                     'PMT({s}!$C$9/12,({s}!$C$10-{s}!$C$11)*12,-F{r}*10000*(1-{s}!$C$8))))').format(r=r, s=SB))
    hl.cell(row=r, column=21, value='=IF(OR(T{r}="",{s}!$C$4=0),"",T{r}/{s}!$C$4)'.format(r=r, s=SB))
    hl.cell(row=r, column=22, value=('=IF(F{r}="","",IF(F{r}>{s}!$C$22,"超出可負擔總價",IF(F{r}>{s}!$C$7,"高於目標總價",'
                                     'IF(N(M{r})+T{r}>{s}!$C$4*{s}!$C$12,"月付＋管理費偏高",""))))').format(r=r, s=SB))
grid(hl, H1, H2, 1, 22, inputs=tuple(range(2, 17)),
     fmt={5: "yyyy/mm/dd", 6: "#,##0", 7: "0.0", 8: "0%", 9: "#,##0", 10: "0.0", 13: "#,##0", 17: "0.0", 18: "0.0", 19: "0.0", 20: "#,##0", 21: "0.0%"},
     center=(1, 3, 4, 5, 8, 11, 12, 14, 15, 21))
dv_list(hl, '"電梯大樓,華廈,公寓,透天,套房,其他"', "D%d:D%d" % (H1, H2))
dv_list(hl, '"考慮中,已出價,斡旋中,成交,放棄"', "O%d:O%d" % (H1, H2))
hl.conditional_formatting.add("V%d:V%d" % (H1, H2), FormulaRule(formula=['LEFT($V%d,2)="超出"' % H1], fill=RED_FILL, font=Font(bold=True, color="9B1C1C")))
hl.conditional_formatting.add("V%d:V%d" % (H1, H2), FormulaRule(formula=['$V%d<>""' % H1], fill=AMBER_FILL))
hl.conditional_formatting.add("U%d:U%d" % (H1, H2), FormulaRule(formula=['AND($U%d<>"",$U%d>%s!$C$12)' % (H1, H1, SB)], fill=RED_FILL))
hl.conditional_formatting.add("B%d:V%d" % (H1, H2), FormulaRule(formula=['$O%d="放棄"' % H1], font=Font(strike=True, color="9CA3AF")))
hl.conditional_formatting.add("O%d:O%d" % (H1, H2), FormulaRule(formula=['$O%d="成交"' % H1], fill=GREEN_FILL))
hl.conditional_formatting.add("S%d:S%d" % (H1, H2), ColorScaleRule(start_type="min", start_color="D9F2E3", end_type="max", end_color="F8D7DA"))
widths(hl, {"A": 4, "B": 16, "C": 9, "D": 10, "E": 12, "F": 11, "G": 9, "H": 8, "I": 10, "J": 8, "K": 9, "L": 8, "M": 10, "N": 10,
            "O": 9, "P": 20, "Q": 11, "R": 10, "S": 10, "T": 12, "U": 8, "V": 18})
hl.freeze_panes = "C6"; hl.auto_filter.ref = "A5:V%d" % H2; landscape(hl); hl.print_title_rows = "5:5"

# ---- 評分比較
title(sc, "評分比較", "每項 1～5 分（5 分最好）。權重可自行調整，系統自動換算加權總分（滿分 100）。", cjk=True)
CR = [("價格／預算", 20), ("交通通勤", 15), ("生活機能", 15), ("屋況／屋齡", 15), ("採光通風", 10), ("格局動線", 10), ("社區管理", 8), ("周邊環境安寧", 7)]
sc.cell(row=4, column=2, value="權重 →"); cf(sc.cell(row=4, column=2), bold=True)
header_row(sc, 5, ["#", "物件名稱"] + [c for c, _ in CR] + ["加權總分", "排名", "狀態"], cjk=True)
for j, (_, w) in enumerate(CR):
    c = sc.cell(row=4, column=3 + j, value=w); c.fill = INPUT_FILL; c.border = BORDER; c.alignment = Alignment(horizontal="center"); cf(c, bold=True)
sc.cell(row=4, column=11, value="=SUM(C4:J4)"); sc.cell(row=4, column=12, value="← 權重合計")
SCORES = [(4, 5, 5, 4, 5, 4, 4, 4), (5, 4, 4, 2, 3, 4, 3, 3), (4, 3, 3, 5, 4, 4, 4, 5), (2, 5, 5, 1, 3, 3, 2, 3), (2, 4, 4, 4, 4, 5, 4, 4)]
for i in range(NH):
    r = 6 + i
    sc.cell(row=r, column=1, value=i + 1)
    sc.cell(row=r, column=2, value="=IF(%s!B%d=\"\",\"\",%s!B%d)" % (HL, H1 + i, HL, H1 + i))
    if i < len(SCORES):
        for j, v in enumerate(SCORES[i]): sc.cell(row=r, column=3 + j, value=v)
    sc.cell(row=r, column=11, value='=IF(OR(B{r}="",COUNT(C{r}:J{r})=0,$K$4=0),"",SUMPRODUCT(C{r}:J{r},$C$4:$J$4)/(5*$K$4)*100)'.format(r=r))
    sc.cell(row=r, column=12, value='=IF(K{r}="","",COUNTIF($K$6:$K${e},">"&K{r})+1)'.format(r=r, e=5 + NH))
    sc.cell(row=r, column=13, value="=IF(B%d=\"\",\"\",%s!O%d&\"\")" % (r, HL, H1 + i))
grid(sc, 6, 5 + NH, 1, 13, inputs=tuple(range(3, 11)), fmt={11: "0.0"}, center=tuple(range(3, 14)) + (1,))
dvs = DataValidation(type="whole", operator="between", formula1="1", formula2="5", allow_blank=True); sc.add_data_validation(dvs); dvs.add("C6:J%d" % (5 + NH))
sc.conditional_formatting.add("C6:J%d" % (5 + NH), ColorScaleRule(start_type="num", start_value=1, start_color="F8D7DA", mid_type="num", mid_value=3, mid_color="FFF6DD", end_type="num", end_value=5, end_color="D9F2E3"))
sc.conditional_formatting.add("L6:L%d" % (5 + NH), FormulaRule(formula=['$L6=1'], fill=GREEN_FILL, font=Font(bold=True, color="166534")))
sc.conditional_formatting.add("A6:M%d" % (5 + NH), FormulaRule(formula=['$M6="放棄"'], font=Font(strike=True, color="9CA3AF")))
ch = BarChart(); ch.type = "bar"; ch.title = "加權總分"; ch.legend = None
ch.add_data(Reference(sc, min_col=11, min_row=5, max_row=10), titles_from_data=True)
ch.set_categories(Reference(sc, min_col=2, min_row=6, max_row=10)); ch.height = 7; ch.width = 14
sc.add_chart(ch, "O5")
widths(sc, {"A": 4, "B": 16, "C": 11, "D": 10, "E": 10, "F": 11, "G": 10, "H": 10, "I": 10, "J": 12, "K": 10, "L": 7, "M": 9})
sc.freeze_panes = "C6"; landscape(sc)

# ---- 看屋檢查清單
title(ck, "看屋檢查清單", "✓ = 沒問題、✗ = 有問題、? = 待確認。最下方自動統計每間物件的疑慮項目數。", cjk=True)
for j in range(3):
    c = ck.cell(row=4, column=4 + j, value=["A 社區 3 房", "B 華廈 3 房", "C 新成屋 2 房"][j]); c.fill = INPUT_FILL; c.border = BORDER
    c.alignment = Alignment(horizontal="center"); cf(c, bold=True)
ck.cell(row=4, column=3, value="物件名稱 →").font = font(True, bold=True)
header_row(ck, 5, ["#", "分類", "檢查項目", "物件 1", "物件 2", "物件 3", "備註"], cjk=True)
ITEMS = {"屋況": ["牆面、天花板有無壁癌或水漬", "窗框、陽台、浴室周圍有無滲漏痕跡", "地板有無澎拱、裂縫或高低不平", "牆面有無明顯裂縫", "門窗開關順暢、氣密良好",
                 "打開水龍頭確認水壓與熱水", "排水是否順暢、有無異味", "電線、電箱是否老舊，插座數量夠不夠", "瓦斯管線與熱水器位置是否安全", "冷氣室外機位置與排水"],
         "採光與格局": ["白天主要空間採光足夠", "通風對流良好", "格局方正、動線順", "有無壁刀、路沖等自己在意的問題", "收納空間是否足夠", "臥室、浴室數量符合需求"],
         "社區與管理": ["管理費金額與包含的服務", "公設維護狀況（電梯、梯廳、中庭）", "垃圾處理方式", "車位大小、進出是否方便", "有無管委會、規約與財報", "社區住戶組成與出租比例"],
         "周邊環境": ["白天與晚上各看一次", "附近有無噪音來源（大馬路、夜市、工廠）", "附近有無嫌惡設施", "通勤時間實際試走", "超市、市場、醫療、公園距離", "學區與學校距離（有需要時）", "附近停車是否方便", "淹水紀錄或地勢低窪"],
         "文件與交易": ["索取建物與土地謄本，確認所有權人", "確認有無查封、設定抵押等他項權利", "使用執照與實際用途相符", "有無增建、違建部分", "海砂屋（氯離子）、輻射屋檢測報告", "是否曾發生非自然身故等事件（可詢問仲介並查證）",
                   "現況說明書與不動產說明書內容", "屋況瑕疵是否寫入合約", "付款流程與履約保證", "交屋日期與點交項目"]}
r = 6; k = 0
for cat, its in ITEMS.items():
    for it in its:
        k += 1
        ck.cell(row=r, column=1, value=k); ck.cell(row=r, column=2, value=cat); ck.cell(row=r, column=3, value=it)
        r += 1
LAST = r - 1
EXM = {1: ("✓", "✗", "✓"), 2: ("✓", "?", "✓"), 6: ("✓", "✓", "✓"), 8: ("✓", "✗", "✓"), 23: ("✓", "✗", "✓"), 24: ("?", "✓", "✓"), 27: ("✓", "✓", "✗")}
for kk, vals in EXM.items():
    for j, v in enumerate(vals): ck.cell(row=5 + kk, column=4 + j, value=v)
grid(ck, 6, LAST, 1, 7, inputs=(4, 5, 6, 7), center=(1, 2, 4, 5, 6))
for rr in range(6, LAST + 1): ck.cell(row=rr, column=3).alignment = Alignment(wrap_text=True, vertical="center")
dv_list(ck, '"✓,✗,?"', "D6:F%d" % LAST)
ck.conditional_formatting.add("D6:F%d" % LAST, FormulaRule(formula=['D6="✗"'], fill=RED_FILL, font=Font(bold=True, color="9B1C1C")))
ck.conditional_formatting.add("D6:F%d" % LAST, FormulaRule(formula=['D6="?"'], fill=AMBER_FILL))
ck.conditional_formatting.add("D6:F%d" % LAST, FormulaRule(formula=['D6="✓"'], fill=GREEN_FILL))
S = LAST + 2
for i, (lab, sym) in enumerate([("✗ 有問題（項）", "✗"), ("? 待確認（項）", "?"), ("已檢查（項）", None)]):
    rr = S + i
    ck.cell(row=rr, column=3, value=lab)
    for j in range(3):
        col = "DEF"[j]
        f = '=COUNTIF(%s6:%s%d,"%s")' % (col, col, LAST, "~?" if sym == "?" else sym) if sym else '=COUNTA(%s6:%s%d)' % (col, col, LAST)
        ck.cell(row=rr, column=4 + j, value=f)
grid(ck, S, S + 2, 3, 6, center=(4, 5, 6))
for rr in range(S, S + 3): ck.cell(row=rr, column=3).font = font(True, bold=True)
ck.cell(row=S + 4, column=3, value="※ 本清單為看屋提醒，不代表專業鑑定。有疑慮時請委請專業人員檢測，並以謄本、合約等正式文件為準。").font = font(True, size=9, italic=True, color="6B7280")
widths(ck, {"A": 4, "B": 12, "C": 50, "D": 13, "E": 13, "F": 13, "G": 26})
ck.freeze_panes = "D6"; ck.page_setup.orientation = "portrait"; ck.page_setup.paperSize = ck.PAPERSIZE_A4
ck.page_setup.fitToWidth = 1; ck.page_setup.fitToHeight = 0; ck.sheet_properties.pageSetUpPr.fitToPage = True
ck.print_title_rows = "5:5"

# ---- 房貸試算
title(am, "房貸試算（逐月攤還表）", "條件來自「購屋預算」工作表。寬限期內只繳利息，之後本息平均攤還。", cjk=True)
kpi(am, 3, 2, "貸款金額", "=%s!C15" % SB)
kpi(am, 3, 3, "年利率", "=%s!C9" % SB, "0.000%")
kpi(am, 3, 4, "年限／寬限期", '=%s!C10&" 年／"&%s!C11&" 年"' % (SB, SB), "@")
kpi(am, 3, 5, "總利息", "=SUM(E10:E489)")
kpi(am, 3, 6, "總還款金額", "=SUM(D10:D489)")
header_row(am, 9, ["期數", "年／月", "期初本金", "本期應繳", "利息", "本金", "期末本金"], cjk=True)
for i in range(480):
    r = 10 + i; n = i + 1
    am.cell(row=r, column=1, value='=IF(%d>%s!$C$10*12,"",%d)' % (n, SB, n))
    am.cell(row=r, column=2, value='=IF(A{r}="","","第"&INT((A{r}-1)/12)+1&"年 "&MOD(A{r}-1,12)+1&"月")'.format(r=r))
    am.cell(row=r, column=3, value=("=IF(A{r}=\"\",\"\",%s)" % ("%s!$C$15" % SB if i == 0 else "G%d" % (r - 1))).format(r=r))
    am.cell(row=r, column=5, value='=IF(A{r}="","",C{r}*{s}!$C$9/12)'.format(r=r, s=SB))
    am.cell(row=r, column=6, value=('=IF(A{r}="","",IF(A{r}<={s}!$C$11*12,0,IF(A{r}={s}!$C$10*12,C{r},'
                                    'IF({s}!$C$9=0,{s}!$C$15/(({s}!$C$10-{s}!$C$11)*12),{s}!$C$17-E{r}))))').format(r=r, s=SB))
    am.cell(row=r, column=4, value='=IF(A{r}="","",E{r}+F{r})'.format(r=r))
    am.cell(row=r, column=7, value='=IF(A{r}="","",C{r}-F{r})'.format(r=r))
grid(am, 10, 489, 1, 7, fmt={3: "#,##0", 4: "#,##0", 5: "#,##0", 6: "#,##0", 7: "#,##0"}, center=(1, 2))
am.conditional_formatting.add("A10:G489", FormulaRule(formula=['AND($A10<>"",$A10<=%s!$C$11*12)' % SB], fill=BLUE_FILL))
am["B7"] = "藍底＝寬限期（只繳利息）。最後一期會把剩餘尾差一併還清，金額可能和前幾期差幾元。"
am["B7"].font = font(True, size=9, italic=True, color="6B7280")
widths(am, {"A": 8, "B": 16, "C": 16, "D": 16, "E": 16, "F": 16, "G": 16})
am.freeze_panes = "A10"; am.page_setup.orientation = "portrait"; am.page_setup.paperSize = am.PAPERSIZE_A4
am.page_setup.fitToWidth = 1; am.page_setup.fitToHeight = 0; am.sheet_properties.pageSetUpPr.fitToPage = True
am.print_title_rows = "9:9"

wb.save(OUT)
print("saved", OUT)
