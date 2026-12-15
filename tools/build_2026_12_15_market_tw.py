"""市集擺攤收支＆備貨管理表 Excel 範本（繁體中文）."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, PatternFill
from common import *

OUT = sys.argv[1]
CJ = True
D = dt.date
NP = 60; NE = 40; NS = 600; NX = 200; NB = 300; NC = 40


def grid(ws, r1, r2, c1, c2, input_cols=(), fmt=None, center=()):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDER; cell.font = font(CJ, size=10)
            cell.alignment = Alignment(vertical="center", horizontal="center" if c in center else None)
            if c in input_cols: cell.fill = INPUT_FILL
            elif cell.value is not None and str(cell.value).startswith("="): cell.fill = GREY_FILL
            if fmt and c in fmt: cell.number_format = fmt[c]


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
    ws.row_dimensions[r].height = 30; ws.row_dimensions[r + 1].height = 36


MONEY = '#,##0;[Red]-#,##0'
wb = Workbook()
hw = wb.active; hw.title = "使用說明"
st = wb.create_sheet("基本設定"); pr = wb.create_sheet("商品資料"); ev = wb.create_sheet("場次總表")
sa = wb.create_sheet("銷售紀錄"); ex = wb.create_sheet("其他支出"); bk = wb.create_sheet("備貨對照")
ck = wb.create_sheet("攤位用品清單"); db = wb.create_sheet("營運總覽")

howto(hw, "市集擺攤收支＆備貨管理表｜使用說明", [
    "## 內含 9 張工作表",
    "使用說明：本頁。",
    "基本設定：填品牌／攤名、目標每場淨利，並可自訂付款方式、支出類別、報名狀態的下拉選單內容。",
    "商品資料：最多 60 項商品。填成本、售價、期初庫存，自動算毛利、毛利率、累計賣出、目前庫存，庫存低於安全量會標色提醒。",
    "場次總表：最多 40 場市集。填市集名稱、日期、地點、攤位費、押金與報名狀態，自動帶出當場營業額、商品成本、其他支出、淨利、淨利率、損益兩平營業額，以及是否達到目標淨利。報名或繳費截止日 7 天內會標色。",
    "銷售紀錄：每賣一筆記一列（600 列）。選場次、商品、數量、付款方式，售價自動帶入，也可以填「實收單價」記錄議價或折扣。自動算實收金額、成本與毛利。",
    "其他支出：交通、停車、餐費、包材、設備等每場的雜支（200 列），會自動加進該場次的成本。",
    "備貨對照：每場出發前填「帶了幾個」，自動對照該場賣出數量，算出帶回數量與售出率，下次就知道每樣該帶多少。",
    "攤位用品清單：40 項擺攤常用物品（可自行修改），出發前逐項打勾，自動顯示完成進度。",
    "營運總覽：累計營業額、毛利、淨利、場次數、平均每場淨利、最賺的場次、各付款方式金額、商品銷售排行前 10 名與每場淨利圖表。",
    "## 快速開始",
    "1. 刪除範例資料：選取各表黃色儲存格按 Delete 即可。請不要刪除整列或整欄，公式在裡面。",
    "2. 到「商品資料」建立商品清單（品名不要重複）。",
    "3. 到「場次總表」登記報名的市集。",
    "4. 擺攤當天在「銷售紀錄」逐筆登記（也可以先用紙筆畫正字，收攤後再一次補登，數量欄填總數即可）。",
    "5. 收攤後補上「其他支出」與「備貨對照」，到「營運總覽」看成果。",
    "## 計算方式",
    "淨利 = 營業額（實收）－ 商品成本 － 攤位費 － 其他支出。押金另外記錄，不計入成本。",
    "損益兩平營業額 = （攤位費 + 其他支出）÷ 該場平均毛利率，代表營業額至少要到多少才不會虧錢。",
    "本表是記帳與分析工具，不代替會計或稅務建議；若有營業登記或報稅需求，請依國稅局規定或洽詢記帳士。",
    "## 相容性",
    "Microsoft Excel 2010 以上（Windows／Mac）、Excel 網頁版、Google 試算表（檔案 > 匯入）、LibreOffice Calc。無巨集。",
    "Corn_Can 製作。限個人使用，請勿轉售或分享檔案。",
], cjk=True)

# ---------- 基本設定
title(st, "基本設定", "黃色格子為輸入欄位。", cjk=True)
widths(st, {"A": 20, "B": 22, "C": 3, "D": 14, "E": 3, "F": 14, "G": 3, "H": 14})
for i, (k, v) in enumerate([("品牌／攤名", "小玉米手作"), ("目標每場淨利", 500), ("庫存安全量（預設）", 5)]):
    r = 4 + i
    a = st.cell(row=r, column=1, value=k); a.font = font(CJ, bold=True, size=11); a.border = BORDER
    b = st.cell(row=r, column=2, value=v); b.fill = INPUT_FILL; b.border = BORDER; b.font = font(CJ, size=11)
    b.alignment = Alignment(horizontal="left")
st["B5"].number_format = "#,##0"
lists = {4: ("付款方式", ["現金", "行動支付", "轉帳", "信用卡", "其他"]),
         6: ("支出類別", ["交通", "停車", "餐費", "包材", "材料補貨", "設備用品", "裝飾佈置", "其他"]),
         8: ("報名狀態", ["考慮中", "已報名", "已錄取", "已繳費", "未錄取", "已取消"])}
for col, (h, items) in lists.items():
    c = st.cell(row=8, column=col, value=h); c.font = font(CJ, bold=True, color="FFFFFF"); c.fill = HEAD_FILL; c.border = BORDER
    c.alignment = Alignment(horizontal="center")
    for i in range(12):
        cc = st.cell(row=9 + i, column=col, value=items[i] if i < len(items) else None)
        cc.fill = INPUT_FILL; cc.border = BORDER; cc.font = font(CJ, size=10)
L = lambda col: "基本設定!$%s$9:$%s$20" % (col, col)

# ranges
P1, P2 = 5, 4 + NP
E1, E2 = 5, 4 + NE
S1, S2 = 5, 4 + NS
X1, X2 = 5, 4 + NX
B1, B2 = 5, 4 + NB
SR = lambda col: "銷售紀錄!$%s$%d:$%s$%d" % (col, S1, col, S2)
XR = lambda col: "其他支出!$%s$%d:$%s$%d" % (col, X1, col, X2)

# ---------- 商品資料
title(pr, "商品資料", "品名請勿重複。灰色欄位自動計算。", cjk=True)
hd = ["品名", "類別", "成本／個", "售價", "毛利／個", "毛利率", "期初庫存", "補貨數量", "累計賣出", "目前庫存", "安全量", "庫存提醒", "累計營業額"]
header_row(pr, 4, hd, cjk=True)
widths(pr, {"A": 20, "B": 10, "C": 10, "D": 10, "E": 10, "F": 9, "G": 10, "H": 10, "I": 10, "J": 10, "K": 9, "L": 11, "M": 12})
for r in range(P1, P2 + 1):
    pr.cell(row=r, column=5, value='=IF(A{0}="","",N(D{0})-N(C{0}))'.format(r))
    pr.cell(row=r, column=6, value='=IF(OR(A{0}="",N(D{0})=0),"",E{0}/D{0})'.format(r))
    pr.cell(row=r, column=9, value='=IF(A{0}="","",SUMIF({1},A{0},{2}))'.format(r, SR("C"), SR("D")))
    pr.cell(row=r, column=10, value='=IF(A{0}="","",N(G{0})+N(H{0})-I{0})'.format(r))
    pr.cell(row=r, column=11, value='=IF(A{0}="","",基本設定!$B$6)'.format(r))
    pr.cell(row=r, column=12, value='=IF(A{0}="","",IF(J{0}<=0,"已售完",IF(J{0}<=K{0},"該補貨","")))'.format(r))
    pr.cell(row=r, column=13, value='=IF(A{0}="","",SUMIF({1},A{0},{2}))'.format(r, SR("C"), SR("H")))
grid(pr, P1, P2, 1, 13, input_cols=(1, 2, 3, 4, 7, 8),
     fmt={3: MONEY, 4: MONEY, 5: MONEY, 6: "0%", 13: MONEY}, center=(2, 6, 7, 8, 9, 10, 11, 12))
prods = [("手工皂（薰衣草）", "手工皂", 45, 120, 40, 0), ("手工皂（茶樹）", "手工皂", 45, 120, 40, 0),
         ("乾燥花小卡", "文具", 12, 50, 80, 0), ("帆布托特包", "包款", 180, 450, 20, 10),
         ("香氛蠟燭", "香氛", 90, 280, 25, 0), ("貼紙組（6 張）", "文具", 20, 80, 60, 0)]
for i, row in enumerate(prods):
    for j, v in enumerate(row):
        pr.cell(row=P1 + i, column=[1, 2, 3, 4, 7, 8][j], value=v)
pr.conditional_formatting.add("L%d:L%d" % (P1, P2), FormulaRule(formula=['$L%d="已售完"' % P1], fill=RED_FILL))
pr.conditional_formatting.add("L%d:L%d" % (P1, P2), FormulaRule(formula=['$L%d="該補貨"' % P1], fill=AMBER_FILL))
pr.freeze_panes = "B5"; landscape(pr)

# ---------- 場次總表
title(ev, "場次總表", "營業額、成本、淨利會從銷售紀錄與其他支出自動帶入。", cjk=True)
hd = ["場次名稱（不重複）", "擺攤日期", "地點", "報名狀態", "報名／繳費截止", "攤位費", "押金", "押金已退？",
      "營業額", "商品成本", "其他支出", "淨利", "淨利率", "損益兩平\n營業額", "達標？", "距今天數", "備註"]
header_row(ev, 4, hd, cjk=True)
widths(ev, {"A": 22, "B": 12, "C": 16, "D": 10, "E": 13, "F": 10, "G": 9, "H": 9, "I": 11, "J": 10, "K": 10,
            "L": 11, "M": 9, "N": 11, "O": 8, "P": 9, "Q": 22})
ev.row_dimensions[4].height = 36
for r in range(E1, E2 + 1):
    ev.cell(row=r, column=9, value='=IF(A{0}="","",SUMIF({1},A{0},{2}))'.format(r, SR("B"), SR("H")))
    ev.cell(row=r, column=10, value='=IF(A{0}="","",SUMIF({1},A{0},{2}))'.format(r, SR("B"), SR("I")))
    ev.cell(row=r, column=11, value='=IF(A{0}="","",SUMIF({1},A{0},{2}))'.format(r, XR("B"), XR("E")))
    ev.cell(row=r, column=12, value='=IF(OR(A{0}="",N(I{0})=0),"",I{0}-J{0}-N(F{0})-K{0})'.format(r))
    ev.cell(row=r, column=13, value='=IF(OR(A{0}="",N(I{0})=0),"",L{0}/I{0})'.format(r))
    ev.cell(row=r, column=14, value='=IF(OR(A{0}="",N(I{0})=0),"",IF(I{0}-J{0}<=0,"",(N(F{0})+K{0})/((I{0}-J{0})/I{0})))'.format(r))
    ev.cell(row=r, column=15, value='=IF(OR(A{0}="",N(I{0})=0),"",IF(L{0}>=基本設定!$B$5,"達標","未達"))'.format(r))
    ev.cell(row=r, column=16, value='=IF(OR(A{0}="",B{0}=""),"",B{0}-TODAY())'.format(r))
grid(ev, E1, E2, 1, 17, input_cols=(1, 2, 3, 4, 5, 6, 7, 8, 17),
     fmt={2: "yyyy-mm-dd", 5: "yyyy-mm-dd", 6: MONEY, 7: MONEY, 9: MONEY, 10: MONEY, 11: MONEY, 12: MONEY, 13: "0%", 14: MONEY},
     center=(2, 4, 5, 8, 13, 15, 16))
dv_list(ev, "=" + L("H"), "D%d:D%d" % (E1, E2))
dv_list(ev, '"是,否"', "H%d:H%d" % (E1, E2))
events = [("12/20 河濱聖誕市集", D(2026, 12, 20), "河濱公園", "已繳費", D(2026, 12, 10), 800, 1000, "否", "兩天場第一天"),
          ("12/21 河濱聖誕市集", D(2026, 12, 21), "河濱公園", "已繳費", D(2026, 12, 10), 800, 0, "", "押金共用"),
          ("01/10 文創園區週末市集", D(2027, 1, 10), "文創園區", "已錄取", D(2026, 12, 25), 1200, 0, "", "室內場"),
          ("01/24 年貨手作市集", D(2027, 1, 24), "老街廣場", "考慮中", D(2026, 12, 31), 1500, 2000, "", "")]
for i, row in enumerate(events):
    for j, v in enumerate(row):
        ev.cell(row=E1 + i, column=[1, 2, 3, 4, 5, 6, 7, 8, 17][j], value=v)
ev.conditional_formatting.add("E%d:E%d" % (E1, E2), FormulaRule(
    formula=['AND($E{0}<>"",$E{0}-TODAY()<=7,$E{0}>=TODAY(),$D{0}<>"已繳費",$D{0}<>"已取消",$D{0}<>"未錄取")'.format(E1)], fill=AMBER_FILL))
ev.conditional_formatting.add("L%d:L%d" % (E1, E2), FormulaRule(formula=['AND(ISNUMBER($L%d),$L%d<0)' % (E1, E1)], fill=RED_FILL))
ev.conditional_formatting.add("O%d:O%d" % (E1, E2), FormulaRule(formula=['$O%d="達標"' % E1], fill=GREEN_FILL))
ev.conditional_formatting.add("O%d:O%d" % (E1, E2), FormulaRule(formula=['$O%d="未達"' % E1], fill=AMBER_FILL))
ev.freeze_panes = "B5"; landscape(ev)

# ---------- 銷售紀錄
title(sa, "銷售紀錄", "選場次與商品後，售價自動帶入；議價或折扣請填「實收單價」。", cjk=True)
hd = ["時間（選填）", "場次", "商品", "數量", "定價", "實收單價\n（選填）", "付款方式", "實收金額", "商品成本", "毛利", "備註"]
header_row(sa, 4, hd, cjk=True)
widths(sa, {"A": 10, "B": 22, "C": 20, "D": 7, "E": 9, "F": 10, "G": 10, "H": 11, "I": 10, "J": 10, "K": 22})
sa.row_dimensions[4].height = 36
PRR = "商品資料!$A$%d:$A$%d" % (P1, P2)
for r in range(S1, S2 + 1):
    sa.cell(row=r, column=5, value='=IF(C{0}="","",IFERROR(INDEX(商品資料!$D${1}:$D${2},MATCH(C{0},{3},0)),""))'.format(r, P1, P2, PRR))
    sa.cell(row=r, column=8, value='=IF(OR(C{0}="",N(D{0})=0),"",D{0}*IF(F{0}<>"",N(F{0}),N(E{0})))'.format(r))
    sa.cell(row=r, column=9, value='=IF(OR(C{0}="",N(D{0})=0),"",D{0}*IFERROR(INDEX(商品資料!$C${1}:$C${2},MATCH(C{0},{3},0)),0))'.format(r, P1, P2, PRR))
    sa.cell(row=r, column=10, value='=IF(H{0}="","",H{0}-I{0})'.format(r))
grid(sa, S1, S2, 1, 11, input_cols=(1, 2, 3, 4, 6, 7, 11),
     fmt={1: "hh:mm", 5: MONEY, 6: MONEY, 8: MONEY, 9: MONEY, 10: MONEY}, center=(1, 4, 7))
dv_list(sa, "=場次總表!$A$%d:$A$%d" % (E1, E2), "B%d:B%d" % (S1, S2))
dv_list(sa, "=" + PRR, "C%d:C%d" % (S1, S2))
dv_list(sa, "=" + L("D"), "G%d:G%d" % (S1, S2))
T = dt.time
sales = [(T(13, 5), "12/20 河濱聖誕市集", "手工皂（薰衣草）", 8, None, "現金", ""),
         (T(13, 40), "12/20 河濱聖誕市集", "帆布托特包", 1, 400, "行動支付", "老客人折 50"),
         (T(14, 10), "12/20 河濱聖誕市集", "乾燥花小卡", 12, None, "現金", ""),
         (T(15, 30), "12/20 河濱聖誕市集", "香氛蠟燭", 5, None, "信用卡", ""),
         (T(16, 20), "12/20 河濱聖誕市集", "貼紙組（6 張）", 5, None, "行動支付", ""),
         (T(13, 15), "12/21 河濱聖誕市集", "手工皂（茶樹）", 9, 110, "現金", "買 2 送小卡價"),
         (T(15, 0), "12/21 河濱聖誕市集", "帆布托特包", 3, None, "轉帳", "")]
for i, row in enumerate(sales):
    for j, v in enumerate(row):
        sa.cell(row=S1 + i, column=[1, 2, 3, 4, 6, 7, 11][j], value=v)
sa.freeze_panes = "C5"; sa.auto_filter.ref = "A4:K%d" % S2; landscape(sa)

# ---------- 其他支出
title(ex, "其他支出", "攤位費請填在「場次總表」，這裡記其他雜支。", cjk=True)
header_row(ex, 4, ["日期", "場次", "類別", "說明", "金額", "付款人／備註"], cjk=True)
widths(ex, {"A": 12, "B": 22, "C": 12, "D": 26, "E": 10, "F": 20})
grid(ex, X1, X2, 1, 6, input_cols=(1, 2, 3, 4, 5, 6), fmt={1: "yyyy-mm-dd", 5: MONEY}, center=(1, 3))
dv_list(ex, "=場次總表!$A$%d:$A$%d" % (E1, E2), "B%d:B%d" % (X1, X2))
dv_list(ex, "=" + L("F"), "C%d:C%d" % (X1, X2))
for i, row in enumerate([(D(2026, 12, 20), "12/20 河濱聖誕市集", "交通", "計程車載貨（來回）", 520, ""),
                         (D(2026, 12, 20), "12/20 河濱聖誕市集", "餐費", "午餐", 120, ""),
                         (D(2026, 12, 21), "12/21 河濱聖誕市集", "停車", "停車費", 200, ""),
                         (D(2026, 12, 18), "12/20 河濱聖誕市集", "包材", "紙袋 100 個", 350, "兩天共用")]):
    for j, v in enumerate(row):
        ex.cell(row=X1 + i, column=j + 1, value=v)
ex.freeze_panes = "A5"; landscape(ex)

# ---------- 備貨對照
title(bk, "備貨對照", "出發前填「帶貨數量」，收攤後自動算出賣出、帶回與售出率。", cjk=True)
header_row(bk, 4, ["場次", "商品", "帶貨數量", "賣出數量", "帶回數量", "售出率", "下次建議"], cjk=True)
widths(bk, {"A": 22, "B": 20, "C": 10, "D": 10, "E": 10, "F": 9, "G": 26})
for r in range(B1, B2 + 1):
    bk.cell(row=r, column=4, value='=IF(OR(A{0}="",B{0}=""),"",SUMIFS({1},{2},A{0},{3},B{0}))'.format(r, SR("D"), SR("B"), SR("C")))
    bk.cell(row=r, column=5, value='=IF(D{0}="","",N(C{0})-D{0})'.format(r))
    bk.cell(row=r, column=6, value='=IF(OR(D{0}="",N(C{0})=0),"",D{0}/C{0})'.format(r))
    bk.cell(row=r, column=7, value='=IF(F{0}="","",IF(F{0}>=0.9,"幾乎賣完，下次可多帶",IF(F{0}<0.3,"賣得少，下次可少帶","數量差不多")))'.format(r))
grid(bk, B1, B2, 1, 7, input_cols=(1, 2, 3), fmt={6: "0%"}, center=(3, 4, 5, 6))
dv_list(bk, "=場次總表!$A$%d:$A$%d" % (E1, E2), "A%d:A%d" % (B1, B2))
dv_list(bk, "=" + PRR, "B%d:B%d" % (B1, B2))
for i, (p, n) in enumerate([("手工皂（薰衣草）", 15), ("乾燥花小卡", 30), ("帆布托特包", 5), ("香氛蠟燭", 10), ("貼紙組（6 張）", 5)]):
    bk.cell(row=B1 + i, column=1, value="12/20 河濱聖誕市集"); bk.cell(row=B1 + i, column=2, value=p); bk.cell(row=B1 + i, column=3, value=n)
bk.conditional_formatting.add("F%d:F%d" % (B1, B2), FormulaRule(formula=['AND(ISNUMBER($F%d),$F%d>=0.9)' % (B1, B1)], fill=GREEN_FILL))
bk.conditional_formatting.add("F%d:F%d" % (B1, B2), FormulaRule(formula=['AND(ISNUMBER($F%d),$F%d<0.3)' % (B1, B1)], fill=AMBER_FILL))
bk.freeze_panes = "A5"; landscape(bk)

# ---------- 攤位用品清單
title(ck, "攤位用品清單", "出發前逐項打勾（輸入 V）。品項可自行修改。", cjk=True)
widths(ck, {"A": 6, "B": 12, "C": 30, "D": 8, "E": 24})
items = {"攤位佈置": ["摺疊桌", "桌巾／桌布", "陳列架／層架", "立牌／招牌", "價目表", "燈具（夜市集）", "延長線", "夾子／膠帶", "椅子", "遮陽／防雨布"],
         "收款找零": ["零錢（百元、五十元、十元）", "收款 QR Code 立牌", "收據／發票本（如需要）", "計算機", "零錢盒／腰包", "手機充電器／行動電源"],
         "商品包裝": ["商品（依備貨對照）", "紙袋／提袋", "包裝紙／緩衝材", "名片／品牌小卡", "試用品／試聞瓶", "樣品"],
         "宣傳": ["社群帳號 QR Code", "優惠活動看板", "集點卡", "客人留言／預購單"],
         "個人用品": ["飲用水", "午餐／點心", "雨衣／雨傘", "保暖外套", "暖暖包", "垃圾袋", "濕紙巾", "筆與便條紙", "急救用品（OK 繃）"],
         "收攤": ["清點剩餘商品", "回收垃圾", "確認押金退還", "填寫銷售與支出紀錄", "拍照記錄攤位擺設"]}
header_row(ck, 6, ["#", "分類", "項目", "完成 V", "備註"], cjk=True)
r = 7; n = 0
for cat, its in items.items():
    for it in its:
        n += 1
        ck.cell(row=r, column=1, value=n); ck.cell(row=r, column=2, value=cat); ck.cell(row=r, column=3, value=it)
        r += 1
assert n == NC, n
grid(ck, 7, 6 + NC, 1, 5, input_cols=(3, 4, 5), center=(1, 2, 4))
dv_list(ck, '"V"', "D7:D%d" % (6 + NC))
ck["A4"] = "完成進度"; ck["A4"].font = font(CJ, bold=True)
ck["C4"] = '=COUNTIF(D7:D%d,"V")&" / "&COUNTA(C7:C%d)&" 項（"&TEXT(IFERROR(COUNTIF(D7:D%d,"V")/COUNTA(C7:C%d),0),"0%%")&"）"' % ((6 + NC,) * 4)
ck["C4"].font = font(CJ, bold=True, size=12, color=DARK); ck["C4"].fill = CORN_FILL
ck.conditional_formatting.add("A7:E%d" % (6 + NC), FormulaRule(formula=['$D7="V"'], fill=GREEN_FILL))
for i in range(5):
    ck.cell(row=7 + i, column=4, value="V")
landscape(ck)

# ---------- 營運總覽
title(db, "營運總覽", None, cjk=True)
db["A2"] = '=基本設定!B4&"｜擺攤成果統計"'; db["A2"].font = font(CJ, size=11, italic=True, color="6B7280")
widths(db, {c: 14 for c in "ABCDEFGH"})
EVR = lambda col: "場次總表!$%s$%d:$%s$%d" % (col, E1, col, E2)
kpi(db, 4, 1, "已擺場次", '=COUNTIF(%s,">0")' % EVR("I"), "0")
kpi(db, 4, 2, "累計營業額", "=SUM(%s)" % EVR("I"), MONEY)
kpi(db, 4, 3, "累計毛利", "=SUM(%s)-SUM(%s)" % (EVR("I"), EVR("J")), MONEY)
kpi(db, 4, 4, "攤位費＋雜支", '=SUMIF(%s,">0",%s)+SUM(%s)' % (EVR("I"), EVR("F"), EVR("K")), MONEY)
kpi(db, 4, 5, "累計淨利", "=C5-D5", MONEY)
kpi(db, 4, 6, "平均每場淨利", '=IF(A5>0,E5/A5,"")', MONEY)
kpi(db, 4, 7, "最賺的場次", '=IF(A5=0,"",INDEX(%s,MATCH(MAX(%s),%s,0)))' % (EVR("A"), EVR("L"), EVR("L")), "@")
db["G5"].font = font(CJ, size=10, bold=True, color=DARK)
kpi(db, 4, 8, "賣出件數", "=SUM(%s)" % SR("D"), "#,##0")
db["A7"] = "※ 累計淨利只計入已有銷售紀錄的場次，尚未擺攤的場次攤位費不會先扣。"; db["A7"].font = font(CJ, size=9, italic=True, color="6B7280")
header_row(db, 9, ["付款方式", "金額", "占比"], cjk=True)
for i in range(5):
    r = 10 + i
    db.cell(row=r, column=1, value="=IF(基本設定!$D$%d=\"\",\"\",基本設定!$D$%d)" % (9 + i, 9 + i))
    db.cell(row=r, column=2, value='=IF(A{0}="","",SUMIF({1},A{0},{2}))'.format(r, SR("G"), SR("H")))
    db.cell(row=r, column=3, value='=IF(OR(A{0}="",$B$5=0),"",B{0}/$B$5)'.format(r))
grid(db, 10, 14, 1, 3, fmt={2: MONEY, 3: "0%"}, center=(1, 3))
header_row(db, 9, ["排名", "商品（依營業額）", "營業額", "賣出數量"], cjk=True, start_col=5)
PM = "商品資料!$M$%d:$M$%d" % (P1, P2)
for i in range(10):
    r = 10 + i
    db.cell(row=r, column=5, value=i + 1)
    db.cell(row=r, column=7, value='=IFERROR(IF(LARGE({0},{1})>0,LARGE({0},{1}),""),"")'.format(PM, i + 1))
    # handle ties: k-th occurrence of the value
    db.cell(row=r, column=6, value=('=IF(G{0}="","",INDEX(商品資料!$A${1}:$A${2},_xlfn.AGGREGATE(15,6,(ROW({3})-{4})/({3}=G{0}),COUNTIF($G$10:G{0},G{0}))))').format(r, P1, P2, PM, P1 - 1))
    db.cell(row=r, column=8, value='=IF(F{0}="","",INDEX(商品資料!$I${1}:$I${2},MATCH(F{0},商品資料!$A${1}:$A${2},0)))'.format(r, P1, P2))
grid(db, 10, 19, 5, 8, fmt={7: MONEY}, center=(5, 8))
header_row(db, 22, ["場次", "營業額", "淨利"], cjk=True)
for i in range(12):
    r = 23 + i
    db.cell(row=r, column=1, value='=IF(場次總表!A{0}="","",場次總表!A{0})'.format(E1 + i))
    db.cell(row=r, column=2, value='=IF(A{0}="","",N(場次總表!I{1}))'.format(r, E1 + i))
    db.cell(row=r, column=3, value='=IF(A{0}="","",IF(N(場次總表!I{1})=0,0,場次總表!L{1}))'.format(r, E1 + i))
grid(db, 23, 34, 1, 3, fmt={2: MONEY, 3: MONEY})
db.column_dimensions["A"].width = 22
ch = BarChart(); ch.title = "每場營業額與淨利"
ch.add_data(Reference(db, min_col=2, max_col=3, min_row=22, max_row=34), titles_from_data=True)
ch.set_categories(Reference(db, min_col=1, min_row=23, max_row=34))
ch.height = 8; ch.width = 10.5; ch.legend.position = "b"
db.add_chart(ch, "E22")
landscape(db)

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
wb.save(OUT)
print("saved", OUT)
