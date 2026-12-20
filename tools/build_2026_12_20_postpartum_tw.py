"""坐月子＆待產準備表 Excel 範本（繁體中文）."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.styles import Alignment, PatternFill
from common import *

OUT = sys.argv[1]
NT = '"NT$"#,##0'
OV = "總覽"; CMP = "月子中心比較"; BAG = "待產包清單"; BUD = "生產月子預算"; TODO = "待辦時程"
NC = 6  # centers


def cf(c, size=10, bold=False, color="374151"):
    c.font = font(True, size=size, bold=bold, color=color)


def grid(ws, r1, r2, c1, c2, inputs=(), fmt=None, center=()):
    for r in range(r1, r2 + 1):
        for cc in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=cc); cell.border = BORDER; cf(cell)
            cell.alignment = Alignment(vertical="center", wrap_text=True, horizontal="center" if cc in center else None)
            cell.fill = INPUT_FILL if cc in inputs else GREY_FILL
            if fmt and cc in fmt: cell.number_format = fmt[cc]


def dv_list(ws, formula, rng):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True); ws.add_data_validation(dv); dv.add(rng)


def kpi(ws, r, c, label, formula, fmtc="0"):
    a = ws.cell(row=r, column=c, value=label)
    a.font = font(True, size=10, bold=True, color="FFFFFF"); a.fill = HEAD_FILL
    a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    b = ws.cell(row=r + 1, column=c, value=formula)
    b.font = font(True, size=14, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 30; ws.row_dimensions[r + 1].height = 38


wb = Workbook()
hw = wb.active; hw.title = "使用說明"
ov = wb.create_sheet(OV); cm = wb.create_sheet(CMP); bg = wb.create_sheet(BAG); bd = wb.create_sheet(BUD); td = wb.create_sheet(TODO)

howto(hw, "坐月子＆待產準備表 使用說明", [
    "## 檔案內容（共 6 個工作表）",
    "使用說明：本頁。",
    "總覽：輸入預產期，自動顯示倒數天數與推算週數；一眼看到已選定的月子中心、待產包準備進度、生產月子預算與已付／未付金額、下一件待辦事項。",
    "月子中心比較：最多比較 6 家。輸入每日房價與入住天數自動算房費，加上額外費用、扣掉已付訂金算出尚需支付；5 個項目自己打分（1～5 分）並可調整權重，自動算加權總分與排名。",
    "待產包清單：內建 45 項常見待產用品（媽媽、寶寶、證件文件、出院用品），可增刪。勾選「已準備」自動算各類別與整體完成率。",
    "生產月子預算：預算 vs 實際、差額超支標紅、付款狀態與付款日；月子中心費用可自動帶入你在總覽選定的那一家。",
    "待辦時程：依預產期自動排出建議日期（可改成自己的日期），顯示距今天數，逾期未完成標紅、7 天內到期標黃。",
    "## 快速開始",
    "1. 到「總覽」輸入預產期（黃色格子）。",
    "2. 參觀月子中心後填入「月子中心比較」，打分並看排名；決定後在「總覽」的下拉選單選定。",
    "3. 刪除範例資料（只刪黃色格子，灰色格子是公式請勿刪除），開始填寫自己的待產包、預算與待辦。",
    "## 注意事項",
    "黃色格子可輸入；灰色格子為公式自動計算。",
    "懷孕週數僅以「預產期 = 滿 40 週」反推，僅供規劃參考，實際以產檢醫師判斷為準。",
    "待產包清單為一般常見用品，各醫院與月子中心提供的物品不同，請以生產醫院、月子中心提供的清單為準。",
    "範例中的金額與月子中心皆為虛構示範，不代表實際行情，請以各機構最新報價為準。",
    "本範本是整理與規劃工具，不提供任何醫療建議。",
    "可用 Microsoft Excel 2010 以上、Mac 版 Excel、Google 試算表（檔案 > 匯入）、LibreOffice Calc 開啟。無巨集。",
])

# ---------- 月子中心比較
title(cm, "月子中心比較", "黃色格子輸入；範例為虛構資料，請換成你實際參觀的月子中心。", cjk=True)
widths(cm, {"A": 6, "B": 18, "C": 10, "D": 12, "E": 11, "F": 8, "G": 12, "H": 12, "I": 13, "J": 11, "K": 13, "L": 12, "M": 22})
heads = ["編號", "月子中心名稱", "地區", "房型", "每日房價", "入住天數", "房費小計", "額外費用", "總費用", "已付訂金", "尚需支付", "參觀日期", "備註（母嬰同室、泌乳師、停車…）"]
header_row(cm, 4, heads, cjk=True)
sample = [("A 館（範例）", "台北市", "標準房", 7800, 28, 6000, 20000, dt.date(2026, 11, 28), "可選擇是否母嬰同室，泌乳諮詢另計"),
          ("B 館（範例）", "新北市", "豪華房", 6500, 28, 0, 0, dt.date(2026, 12, 6), "含家屬三餐，停車位有限"),
          ("C 館（範例）", "新北市", "標準房", 5200, 21, 3000, 0, dt.date(2026, 12, 13), "離家近，房間較小")]
for i in range(NC):
    r = 5 + i
    cm.cell(row=r, column=1, value=i + 1)
    if i < len(sample):
        for j, v in enumerate(sample[i][:4]): cm.cell(row=r, column=2 + j, value=v)
        cm.cell(row=r, column=6, value=sample[i][4]); cm.cell(row=r, column=8, value=sample[i][5])
        cm.cell(row=r, column=10, value=sample[i][6]); cm.cell(row=r, column=12, value=sample[i][7]); cm.cell(row=r, column=13, value=sample[i][8])
    cm.cell(row=r, column=7, value='=IF(OR(E{r}="",F{r}=""),"",E{r}*F{r})'.format(r=r))
    cm.cell(row=r, column=9, value='=IF(G{r}="","",G{r}+N(H{r}))'.format(r=r))
    cm.cell(row=r, column=11, value='=IF(I{r}="","",I{r}-N(J{r}))'.format(r=r))
grid(cm, 5, 4 + NC, 1, 13, (2, 3, 4, 5, 6, 8, 10, 12, 13), {5: NT, 7: NT, 8: NT, 9: NT, 10: NT, 11: NT, 12: "yyyy/mm/dd"}, center=(1, 6))
dv = DataValidation(type="whole", operator="between", formula1="1", formula2="90", allow_blank=True); cm.add_data_validation(dv); dv.add("F5:F10")

# scoring
cm["A13"] = "評分（1～5 分，5 分最好）與加權排名"; cf(cm["A13"], size=12, bold=True, color=DARK)
crit = ["環境與房間", "護理人力與照護", "餐點", "交通與距離", "價格划算度"]
header_row(cm, 14, ["編號", "月子中心名稱"] + crit + ["加權總分", "排名"], cjk=True)
cm.cell(row=15, column=2, value="權重（%）→")
for k, w in enumerate([20, 30, 20, 15, 15]): cm.cell(row=15, column=3 + k, value=w / 100)
cm.cell(row=15, column=8, value="=SUM(C15:G15)"); cm.cell(row=15, column=9, value='=IF(ROUND(H15,4)=1,"權重 OK","權重合計需 100%")')
grid(cm, 15, 15, 1, 9, (3, 4, 5, 6, 7), {3: "0%", 4: "0%", 5: "0%", 6: "0%", 7: "0%", 8: "0%"})
scores = [(5, 4, 4, 3, 2), (4, 4, 5, 3, 3), (3, 3, 3, 5, 5)]
for i in range(NC):
    r = 16 + i
    cm.cell(row=r, column=1, value=i + 1)
    cm.cell(row=r, column=2, value='=IF(B{s}="","",B{s})'.format(s=5 + i))
    if i < len(scores):
        for k, v in enumerate(scores[i]): cm.cell(row=r, column=3 + k, value=v)
    cm.cell(row=r, column=8, value='=IF(OR(B{r}="",COUNT(C{r}:G{r})=0),"",SUMPRODUCT(C{r}:G{r},$C$15:$G$15))'.format(r=r))
    cm.cell(row=r, column=9, value='=IF(H{r}="","",COUNTIF($H$16:$H$21,">"&H{r})+1)'.format(r=r))
grid(cm, 16, 15 + NC, 1, 9, (3, 4, 5, 6, 7), {8: "0.00"}, center=(1, 3, 4, 5, 6, 7, 9))
dvs = DataValidation(type="whole", operator="between", formula1="1", formula2="5", allow_blank=True); cm.add_data_validation(dvs); dvs.add("C16:G21")
cm.conditional_formatting.add("A16:I21", FormulaRule(formula=['$I16=1'], fill=GREEN_FILL))
cm.conditional_formatting.add("I15", FormulaRule(formula=['ROUND($H$15,4)<>1'], fill=RED_FILL))
cm["A23"] = "提示：參觀時可詢問醫護人力配置、是否可選擇母嬰同室、哪些服務另外收費（泌乳諮詢、家屬餐、停車）、退訂與改期規定。"
cf(cm["A23"], size=9, color="6B7280")
cm.freeze_panes = "C5"; landscape(cm)

# ---------- 待產包清單
title(bg, "待產包清單", "勾選「已準備」自動算完成率。各醫院與月子中心提供的物品不同，請以院方清單為準。", cjk=True)
widths(bg, {"A": 14, "B": 30, "C": 8, "D": 10, "E": 12, "F": 30})
header_row(bg, 4, ["類別", "項目", "數量", "已準備", "負責人", "備註"], cjk=True)
items = {
    "證件文件": ["身分證（夫妻雙方）", "健保卡", "孕婦健康手冊", "產檢資料與檢查報告", "印章", "月子中心合約或入住資料", "現金與信用卡", "生產計畫或給醫護的需求紙條"],
    "媽媽用品": ["哺乳內衣", "免洗褲或產褲", "產墊", "看護墊", "前開式睡衣或寬鬆衣物", "拖鞋（防滑）", "襪子", "盥洗用品（牙刷、毛巾）", "乾洗髮或髮圈", "保溫瓶或吸管杯", "束腹帶（如有需要）", "溢乳墊", "乳頭保護霜", "外套或保暖衣物", "手機充電器與延長線", "小零食與飲品", "眼罩、耳塞"],
    "寶寶用品": ["新生兒衣服（2～3 套）", "包巾", "紗布巾", "新生兒尿布", "濕紙巾", "小毛帽", "手套腳套", "奶瓶（如需要）"],
    "出院用品": ["汽車安全座椅（已安裝）", "出院衣服（媽媽）", "出院衣服（寶寶）", "寶寶外出包毯", "媽媽外出帽或保暖用品", "收納袋（裝換洗衣物）"],
    "家中準備": ["嬰兒床與寢具", "尿布台或尿布收納", "洗澡盆與沐浴用品", "溫濕度計", "家人分工與聯絡名單", "寵物或大寶照顧安排"],
}
r = 5
done_words = {"身分證（夫妻雙方）", "健保卡", "孕婦健康手冊", "新生兒衣服（2～3 套）", "汽車安全座椅（已安裝）", "產墊", "紗布巾"}
for cat, lst in items.items():
    for it in lst:
        bg.cell(row=r, column=1, value=cat); bg.cell(row=r, column=2, value=it); bg.cell(row=r, column=3, value=1)
        if it in done_words: bg.cell(row=r, column=4, value="是")
        r += 1
NBAG = r - 5
B2 = 4 + NBAG + 15  # extra blank rows
grid(bg, 5, B2, 1, 6, (1, 2, 3, 4, 5, 6), {}, center=(3, 4))
dv_list(bg, '"是,否"', "D5:D%d" % B2)
dv_list(bg, '"%s"' % ",".join(items.keys()), "A5:A%d" % B2)
bg.conditional_formatting.add("A5:F%d" % B2, FormulaRule(formula=['$D5="是"'], fill=GREEN_FILL))
# summary at H
bg["H4"] = "類別"; bg["I4"] = "項目數"; bg["J4"] = "已準備"; bg["K4"] = "完成率"
header_row(bg, 4, ["類別", "項目數", "已準備", "完成率"], cjk=True, start_col=8)
widths(bg, {"H": 12, "I": 9, "J": 9, "K": 10})
for i, cat in enumerate(list(items.keys()) + ["合計"]):
    rr = 5 + i
    bg.cell(row=rr, column=8, value=cat)
    if cat == "合計":
        bg.cell(row=rr, column=9, value='=COUNTA(B5:B%d)' % B2)
        bg.cell(row=rr, column=10, value='=COUNTIFS(B5:B{e},"<>",D5:D{e},"是")'.format(e=B2))
    else:
        bg.cell(row=rr, column=9, value='=COUNTIFS(A5:A{e},H{r},B5:B{e},"<>")'.format(e=B2, r=rr))
        bg.cell(row=rr, column=10, value='=COUNTIFS(A5:A{e},H{r},B5:B{e},"<>",D5:D{e},"是")'.format(e=B2, r=rr))
    bg.cell(row=rr, column=11, value='=IF(I{r}=0,"",J{r}/I{r})'.format(r=rr))
grid(bg, 5, 10, 8, 11, (), {11: "0%"}, center=(9, 10, 11))
bg.conditional_formatting.add("K5:K10", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="84A98C"))
bg.freeze_panes = "A5"; landscape(bg)

# ---------- 生產月子預算
title(bd, "生產月子預算", "預算 vs 實際；月子中心費用會自動帶入「總覽」選定的那一家。金額為範例，請改成自己的。", cjk=True)
widths(bd, {"A": 12, "B": 26, "C": 15, "D": 15, "E": 13, "F": 10, "G": 12, "H": 26})
header_row(bd, 4, ["類別", "項目", "預算", "實際", "差額", "付款狀態", "付款日", "備註"], cjk=True)
brow = [("生產", "產檢自費項目", 15000, 12800, "已付", dt.date(2026, 12, 5), "依個人選擇"),
        ("生產", "生產住院自付費用", 20000, None, "未付", None, "依醫院與方案而定"),
        ("月子", "月子中心（自動帶入）", "=總覽!C10", None, "訂金已付", None, "實際欄可填入最後實付金額"),
        ("月子", "月子餐或月嫂（如有）", 0, None, "", None, ""),
        ("寶寶", "嬰兒床、推車、汽座", 25000, 18900, "已付", dt.date(2026, 12, 12), ""),
        ("寶寶", "衣物、尿布、哺育用品", 10000, 4300, "部分付款", None, ""),
        ("媽媽", "孕婦與哺乳衣物", 5000, 2600, "已付", None, ""),
        ("其他", "交通、雜支", 3000, None, "", None, "")]
NB = 20
for i in range(NB):
    rr = 5 + i
    if i < len(brow):
        a, b, c, d, f, g, h = brow[i]
        for col, v in zip((1, 2, 3, 4, 6, 7, 8), (a, b, c, d, f, g, h)):
            if v is not None: bd.cell(row=rr, column=col, value=v)
    bd.cell(row=rr, column=5, value='=IF(OR(C{r}="",D{r}=""),"",C{r}-D{r})'.format(r=rr))
grid(bd, 5, 4 + NB, 1, 8, (1, 2, 3, 4, 6, 7, 8), {3: NT, 4: NT, 5: NT, 7: "yyyy/mm/dd"})
bd["C7"].fill = GREY_FILL
dv_list(bd, '"未付,訂金已付,部分付款,已付"', "F5:F%d" % (4 + NB))
TR = 5 + NB
bd.cell(row=TR, column=2, value="合計")
bd.cell(row=TR, column=3, value="=SUM(C5:C%d)" % (4 + NB)); bd.cell(row=TR, column=4, value="=SUM(D5:D%d)" % (4 + NB))
bd.cell(row=TR, column=5, value='=SUMIFS(C5:C{e},D5:D{e},"<>")-D{t}'.format(e=4 + NB, t=TR))
grid(bd, TR, TR, 1, 8, (), {3: NT, 4: NT, 5: NT})
for cc in range(1, 9): bd.cell(row=TR, column=cc).font = font(True, bold=True, color=DARK)
bd.cell(row=TR + 1, column=2, value="合計差額只計算已填實際金額的項目。"); cf(bd.cell(row=TR + 1, column=2), size=9, color="6B7280")
bd.conditional_formatting.add("E5:E%d" % (4 + NB), FormulaRule(formula=['AND(ISNUMBER(E5),E5<0)'], fill=RED_FILL))
bd.freeze_panes = "A5"; landscape(bd)

# ---------- 待辦時程
title(td, "待辦時程", "建議日期依預產期自動推算，可直接改成自己的日期（輸入日期會取代公式）。", cjk=True)
widths(td, {"A": 34, "B": 14, "C": 11, "D": 10, "E": 30})
header_row(td, 4, ["待辦事項", "日期", "距今天數", "完成", "備註"], cjk=True)
tasks = [("開始參觀與比較月子中心", -196, "是"), ("簽約月子中心、付訂金", -168, ""), ("列出嬰兒用品採購清單", -112, ""),
         ("購買並安裝汽車安全座椅", -56, ""), ("準備好待產包", -42, ""), ("確認生產醫院住院流程與證件", -35, ""),
         ("家人分工、大寶／寵物照顧安排", -28, ""), ("確認月子中心入住流程", -21, ""), ("預產期", 0, ""),
         ("出生登記與健保投保（依戶政、健保規定辦理）", 7, ""), ("自訂事項", None, "")]
NT2 = 25
for i in range(NT2):
    rr = 5 + i
    if i < len(tasks):
        t, off, dn = tasks[i]
        td.cell(row=rr, column=1, value=t)
        if off is not None: td.cell(row=rr, column=2, value='=IF(總覽!$C$4="","",總覽!$C$4%+d)' % off if off else '=IF(總覽!$C$4="","",總覽!$C$4)')
        if dn: td.cell(row=rr, column=4, value=dn)
    td.cell(row=rr, column=3, value='=IF(OR(A{r}="",B{r}=""),"",B{r}-TODAY())'.format(r=rr))
grid(td, 5, 4 + NT2, 1, 5, (1, 2, 4, 5), {2: "yyyy/mm/dd", 3: "0"}, center=(3, 4))
dv_list(td, '"是"', "D5:D%d" % (4 + NT2))
E = 4 + NT2
td.conditional_formatting.add("A5:E%d" % E, FormulaRule(formula=['$D5="是"'], fill=GREEN_FILL))
td.conditional_formatting.add("A5:E%d" % E, FormulaRule(formula=['AND($D5<>"是",ISNUMBER($C5),$C5<0)'], fill=RED_FILL))
td.conditional_formatting.add("A5:E%d" % E, FormulaRule(formula=['AND($D5<>"是",ISNUMBER($C5),$C5>=0,$C5<=7)'], fill=AMBER_FILL))
for rr in range(5, E + 1):
    c = td.cell(row=rr, column=6, value='=IF(AND(ISNUMBER(C{r}),D{r}<>"是"),IF(C{r}>=0,C{r},""),"")'.format(r=rr))
    c.font = font(True, size=8, color="9CA3AF")
td.column_dimensions["F"].width = 6
td["F4"] = "輔助"; td["F4"].font = font(True, size=8, color="9CA3AF")
td["A31"] = "出生登記、健保等手續的期限與所需文件，請以戶政事務所與健保署公告為準。"; cf(td["A31"], size=9, color="6B7280")
td.freeze_panes = "A5"; landscape(td); td.print_area = "A1:E31"

# ---------- 總覽
title(ov, "坐月子＆待產準備 總覽", None, cjk=True)
widths(ov, {"A": 3, "B": 22, "C": 22, "D": 4, "E": 18, "F": 18, "G": 18, "H": 18})
lab = [(4, "預產期", dt.date(2027, 6, 18)), (5, "今天", "=TODAY()"), (6, "距離預產期", '=IF(C4="","",C4-C5)'),
       (7, "推算週數（僅供參考）", '=IF(C4="","",IF(C6<0,"已過預產期",INT((280-C6)/7)&" 週 "&MOD(280-C6,7)&" 天"))'),
       (9, "選定的月子中心", "A 館（範例）"), (10, "月子中心總費用", '=IFERROR(INDEX(月子中心比較!I5:I10,MATCH(C9,月子中心比較!B5:B10,0)),"")'),
       (11, "尚需支付（扣訂金）", '=IFERROR(INDEX(月子中心比較!K5:K10,MATCH(C9,月子中心比較!B5:B10,0)),"")'),
       (12, "加權評分排名", '=IFERROR(INDEX(月子中心比較!I16:I21,MATCH(C9,月子中心比較!B5:B10,0)),"")')]
for r, k, v in lab:
    a = ov.cell(row=r, column=2, value=k); b = ov.cell(row=r, column=3, value=v)
    for c in (a, b): c.border = BORDER; cf(c)
    a.font = font(True, bold=True, color=DARK)
    b.fill = INPUT_FILL if r in (4, 9) else GREY_FILL
ov["C4"].number_format = ov["C5"].number_format = "yyyy/mm/dd"; ov["C6"].number_format = '0" 天"'
ov["C10"].number_format = ov["C11"].number_format = NT; ov["C12"].number_format = '"第 "0" 名"'
dv_list(ov, "=月子中心比較!$B$5:$B$10", "C9")
dvd = DataValidation(type="date", operator="greaterThan", formula1="DATE(2020,1,1)", allow_blank=True); ov.add_data_validation(dvd); dvd.add("C4")
kpi(ov, 4, 5, "待產包完成率", "=待產包清單!K10", "0%")
kpi(ov, 4, 6, "預算合計", "=生產月子預算!C25", NT)
kpi(ov, 4, 7, "已花費（實際）", "=生產月子預算!D25", NT)
kpi(ov, 4, 8, "逾期未完成待辦", '=COUNTIFS(待辦時程!C5:C29,"<0",待辦時程!D5:D29,"<>是")', '0" 項"')
ov.merge_cells("E8:H8")
ov["E8"] = "下一件待辦事項"; ov["E8"].font = font(True, bold=True, color="FFFFFF"); ov["E8"].fill = HEAD_FILL
ov["E8"].alignment = Alignment(horizontal="center")
ov.merge_cells("E9:H10")
ov["E9"] = ('=IF(COUNT(待辦時程!F5:F29)=0,"目前沒有即將到來的待辦",INDEX(待辦時程!A5:A29,MATCH(MIN(待辦時程!F5:F29),待辦時程!F5:F29,0))'
            '&"（"&IF(MIN(待辦時程!F5:F29)=0,"今天",MIN(待辦時程!F5:F29)&" 天後")&"）")')
ov["E9"].font = font(True, size=13, bold=True, color=DARK); ov["E9"].fill = PatternFill("solid", fgColor=LIGHT)
ov["E9"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ov["B14"] = "黃色格子可輸入：預產期、選定的月子中心（下拉選單，來自「月子中心比較」）。"; cf(ov["B14"], size=9, color="6B7280")
ov["B15"] = "推算週數以預產期 = 滿 40 週反推，僅供規劃參考，實際以產檢醫師判斷為準。"; cf(ov["B15"], size=9, color="6B7280")
ov.conditional_formatting.add("H5", FormulaRule(formula=['H5>0'], fill=RED_FILL))
landscape(ov)

wb.active = 1
wb.save(OUT)
print("saved", OUT)
