"""班費／社團經費收支管理表 Excel 範本（繁體中文）。"""
import sys, os, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import PieChart, Reference
from openpyxl.styles import Alignment, PatternFill
from common import *

OUT = sys.argv[1]
D = dt.date
NM, NITEM, NT, NC = 60, 8, 300, 15
NTD = '"NT$"#,##0'
CJ = True


def grid(ws, r1, r2, c1, c2, input_cols=(), fmt=None):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDER; cell.font = font(CJ, size=10)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if c in input_cols: cell.fill = INPUT_FILL
            if fmt and c in fmt: cell.number_format = fmt[c]


def dv_list(ws, formula, rng):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True); ws.add_data_validation(dv); dv.add(rng)


def kpi(ws, r, c, label, formula, fmtc=NTD):
    a = ws.cell(row=r, column=c, value=label)
    a.font = font(CJ, size=10, bold=True, color="FFFFFF"); a.fill = HEAD_FILL
    a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    b = ws.cell(row=r + 1, column=c, value=formula)
    b.font = font(CJ, size=16, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center"); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 32; ws.row_dimensions[r + 1].height = 38


wb = Workbook()
hw = wb.active; hw.title = "使用說明"
db = wb.create_sheet("總覽"); st = wb.create_sheet("基本設定"); it = wb.create_sheet("收費項目")
pay = wb.create_sheet("繳費狀況"); tx = wb.create_sheet("收支明細"); rep = wb.create_sheet("期末結算公告")

howto(hw, "班費／社團經費收支管理表 － 使用說明", [
    "## 內含工作表（共 7 張）",
    "使用說明：本頁。",
    "總覽：目前結餘、班費應收／實收／未收、其他收入、總支出、未繳清人數，以及每個收費項目的收款進度與支出類別統計（含圓餅圖）。",
    "基本設定：班級／社團名稱、學期期間、期初餘額（上學期結轉）、經手人，以及收入與支出的類別清單（可自行修改，下拉選單會跟著更新）。",
    "收費項目：最多 8 個收費項目（例如：本學期班費、校外教學、畢業紀念冊、班服），填每人金額與繳費截止日。",
    "繳費狀況：成員名單（最多 60 人）× 收費項目的繳費表。收到錢就在對應格子填實收金額，自動算出每人應繳、已繳、尚欠與狀態，逾期未繳會標紅。",
    "收支明細：班費以外的收入（如義賣、家長贊助、學校補助）與所有支出（如文具、活動、禮物），可填單據編號、經手人、付款方式，並自動算累計。",
    "期末結算公告：自動整理期初餘額、各項收入、各類支出、期末結餘與未繳清名單，可直接列印或截圖給家長／社員看。",
    "## 快速開始",
    "1. 刪除範例資料（選取黃色格子按 Delete）。請不要刪除整列或整欄，公式在裡面。",
    "2. 到「基本設定」填班級／社團名稱、學期起訖日、期初餘額和經手人。",
    "3. 到「收費項目」填這學期要收的項目、每人金額與截止日。",
    "4. 到「繳費狀況」貼上成員名單（座號、姓名、聯絡人）。收到錢後，在該成員、該項目的格子填實收金額。",
    "   ‧ 某人該項目不用繳（例如免繳、不參加），在格子輸入「免」，就不會計入應繳。",
    "   ‧ 分次繳也可以：直接在格子填累計已收的總額即可（例如先收 300，之後改成 500）。",
    "5. 每筆其他收入或支出都記在「收支明細」，記得寫單據編號，收據照片可依編號存在同一個資料夾。",
    "6. 期末打開「期末結算公告」，核對無誤後列印或匯出 PDF 公告。",
    "## 計算方式",
    "班費應收＝每位成員在各項目的金額加總（填「免」的項目不計）。實收＝繳費狀況表中已填的金額加總。尚欠＝應收－實收。",
    "目前結餘＝期初餘額＋班費實收＋其他收入－總支出。",
    "逾期：收費項目的截止日已過、該成員仍未繳足該項目，格子會顯示紅底。",
    "「收支明細」只記班費以外的收入與支出；班費收款記在「繳費狀況」，不要重複登記，否則會算兩次。",
    "## 適用軟體",
    "Microsoft Excel 2010 以上（Windows／Mac）、Excel 網頁版、Google 試算表（檔案＞匯入）、LibreOffice Calc。無巨集。",
    "適合：國中小／高中班級家長代表、總務股長、大學系學會或社團總務、讀書會、公司小團體、才藝班家長群組等需要公開透明管帳的情境。",
    "Corn_Can 製作。僅供個人或單一班級／團體使用，請勿轉售或公開分享檔案。",
], cjk=True)

# ---------- 基本設定
title(st, "基本設定", "黃色格子請自行填寫。類別清單可修改，下拉選單會自動更新。", cjk=True)
items = [("班級／社團名稱", "三年二班 班費", "@"), ("學期開始日", D(2027, 2, 11), "yyyy/m/d"),
         ("學期結束日", D(2027, 6, 30), "yyyy/m/d"), ("期初餘額（上學期結轉）", 1280, NTD),
         ("經手人", "家長代表 王小姐", "@"), ("聯絡方式（選填）", "班級 LINE 群組", "@")]
for i, (k, v, f) in enumerate(items):
    a = st.cell(row=4 + i, column=1, value=k); b = st.cell(row=4 + i, column=2, value=v)
    a.font = font(CJ, size=11, bold=True); b.font = font(CJ, size=11); b.fill = INPUT_FILL; b.number_format = f
    a.border = b.border = BORDER
header_row(st, 12, ["收入類別（班費以外）"], cjk=True, start_col=1)
header_row(st, 12, ["支出類別"], cjk=True, start_col=2)
inc = ["義賣／活動收入", "家長贊助", "學校／系上補助", "利息／其他"]
exp = ["文具教具", "活動費用", "點心飲料", "禮物／慰問", "印刷影印", "交通", "比賽／報名費", "清潔用品", "班服／紀念品", "其他"]
for i in range(NC):
    for col, lst in ((1, inc), (2, exp)):
        c = st.cell(row=13 + i, column=col, value=lst[i] if i < len(lst) else None)
        c.fill = INPUT_FILL; c.border = BORDER; c.font = font(CJ, size=10)
widths(st, {"A": 30, "B": 30})
landscape(st)
INC, EXP = f"基本設定!$A$13:$A${12+NC}", f"基本設定!$B$13:$B${12+NC}"
NAME, SD, ED, OPEN, KEEP = "基本設定!$B$4", "基本設定!$B$5", "基本設定!$B$6", "基本設定!$B$7", "基本設定!$B$8"

# ---------- 收費項目
title(it, "收費項目", "每個項目填每人金額與截止日。最多 8 項。", cjk=True)
header_row(it, 4, ["#", "收費項目", "每人金額", "繳費截止日", "應繳人數", "應收", "實收", "尚欠", "已繳清人數", "收款進度", "備註"], cjk=True)
ex = [("本學期班費", 500, D(2027, 3, 5), "開學第三週前"), ("校外教學", 850, D(2027, 3, 20), "含車資與門票"),
      ("畢業紀念冊", 380, D(2027, 4, 30), "")]
PCOL = "CDEFGHIJ"   # 繳費狀況 columns for items 1..8
for i in range(NITEM):
    r = 5 + i; pc = PCOL[i]
    it.cell(row=r, column=1, value=i + 1)
    if i < len(ex):
        it.cell(row=r, column=2, value=ex[i][0]); it.cell(row=r, column=3, value=ex[i][1])
        it.cell(row=r, column=4, value=ex[i][2]); it.cell(row=r, column=11, value=ex[i][3] or None)
    rng = f"繳費狀況!${pc}$6:${pc}${5+NM}"; names = f"繳費狀況!$B$6:$B${5+NM}"
    it.cell(row=r, column=5, value=f'=IF(B{r}="","",SUMPRODUCT(({names}<>"")*({rng}<>"免")))')
    it.cell(row=r, column=6, value=f'=IF(B{r}="","",E{r}*N(C{r}))')
    it.cell(row=r, column=7, value=f'=IF(B{r}="","",SUMPRODUCT(({names}<>"")*N(+{rng})))')
    it.cell(row=r, column=8, value=f'=IF(B{r}="","",F{r}-G{r})')
    it.cell(row=r, column=9, value=f'=IF(B{r}="","",SUMPRODUCT(({names}<>"")*({rng}<>"免")*(N(+{rng})>=N(C{r}))))')
    it.cell(row=r, column=10, value=f'=IF(OR(B{r}="",N(F{r})=0),"",G{r}/F{r})')
grid(it, 5, 4 + NITEM, 1, 11, input_cols=(2, 3, 4, 11), fmt={3: NTD, 4: "yyyy/m/d", 6: NTD, 7: NTD, 8: NTD, 10: "0%"})
it.cell(row=13, column=2, value="合計")
for col in "FGH": it[f"{col}13"] = f"=SUM({col}5:{col}12)"
grid(it, 13, 13, 1, 11, fmt={6: NTD, 7: NTD, 8: NTD})
for c in range(1, 12): it.cell(row=13, column=c).fill = CORN_FILL; it.cell(row=13, column=c).font = font(CJ, size=10, bold=True)
it.conditional_formatting.add("H5:H12", FormulaRule(formula=['AND(ISNUMBER(H5),H5>0,ISNUMBER(D5),D5<TODAY())'], fill=RED_FILL))
widths(it, {"A": 4, "B": 20, "C": 11, "D": 13, "E": 10, "F": 11, "G": 11, "H": 11, "I": 11, "J": 10, "K": 22})
landscape(it)

# ---------- 繳費狀況
title(pay, "繳費狀況", "收到錢就在格子填實收金額；不用繳的項目填「免」。紅底＝已過截止日仍未繳足。", cjk=True)
pay["A3"] = "每人金額 →"; pay["A3"].font = font(CJ, size=9, bold=True, color="6B7280")
heads = ["座號", "姓名"] + [f"項目{i+1}" for i in range(NITEM)] + ["應繳", "已繳", "尚欠", "狀態", "聯絡人／備註"]
header_row(pay, 5, heads, cjk=True)
for i in range(NITEM):
    col = 3 + i
    pay.cell(row=5, column=col, value=f'=IF(收費項目!$B${5+i}="","－",收費項目!$B${5+i})')
    c = pay.cell(row=4, column=col, value=f'=IF(收費項目!$B${5+i}="","",N(收費項目!$C${5+i}))')
    c.number_format = NTD; c.font = font(CJ, size=9, color="6B7280"); c.alignment = Alignment(horizontal="center")
    c3 = pay.cell(row=3, column=col, value=f'=IF(收費項目!$D${5+i}="","","截止 "&TEXT(收費項目!$D${5+i},"m/d"))')
    c3.font = font(CJ, size=8, color="9CA3AF"); c3.alignment = Alignment(horizontal="center")
members = [(1, "陳○安", 500, 850, 380, "陳媽媽"), (2, "林○宇", 500, 850, None, "林爸爸"),
           (3, "黃○婷", 500, "免", 380, "校外教學請假"), (4, "張○豪", 500, 400, None, "校外教學分兩次繳"),
           (5, "李○恩", None, None, None, "張阿嬤"), (6, "吳○涵", 500, 850, 380, "")]
for i, m in enumerate(members):
    r = 6 + i
    pay.cell(row=r, column=1, value=m[0]); pay.cell(row=r, column=2, value=m[1])
    for j in range(3):
        if m[2 + j] is not None: pay.cell(row=r, column=3 + j, value=m[2 + j])
    if m[5]: pay.cell(row=r, column=15, value=m[5])
for r in range(6, 6 + NM):
    pay.cell(row=r, column=11, value=f'=IF(B{r}="","",SUMPRODUCT(($C$4:$J$4<>"")*(C{r}:J{r}<>"免"),N(+$C$4:$J$4)))')
    pay.cell(row=r, column=12, value=f'=IF(B{r}="","",SUM(C{r}:J{r}))')
    pay.cell(row=r, column=13, value=f'=IF(B{r}="","",K{r}-L{r})')
    pay.cell(row=r, column=14, value=f'=IF(B{r}="","",IF(K{r}=0,"無應繳",IF(M{r}<=0,IF(M{r}<0,"溢繳","已繳清"),IF(L{r}=0,"未繳","部分繳"))))')
grid(pay, 6, 5 + NM, 1, 15, input_cols=tuple(range(1, 11)) + (15,), fmt={**{c: '#,##0' for c in range(3, 11)}, 11: NTD, 12: NTD, 13: NTD})
for r in range(6, 6 + NM):
    for c in range(3, 11): pay.cell(row=r, column=c).alignment = Alignment(horizontal="center", vertical="center")
# overdue highlight per item cell
for i in range(NITEM):
    L = PCOL[i]
    pay.conditional_formatting.add(f"{L}6:{L}{5+NM}", FormulaRule(
        formula=[f'AND($B6<>"",{L}6<>"免",{L}$4<>"",N({L}6)<N({L}$4),N(收費項目!$D${5+i})>0,收費項目!$D${5+i}<TODAY())'], fill=RED_FILL, stopIfTrue=True))
    pay.conditional_formatting.add(f"{L}6:{L}{5+NM}", FormulaRule(
        formula=[f'AND($B6<>"",{L}$4<>"",OR({L}6="免",N({L}6)>={L}$4))'], fill=GREEN_FILL))
pay.conditional_formatting.add(f"N6:N{5+NM}", FormulaRule(formula=['OR($N6="未繳",$N6="部分繳")'], fill=AMBER_FILL))
pay.conditional_formatting.add(f"N6:N{5+NM}", FormulaRule(formula=['$N6="已繳清"'], fill=GREEN_FILL))
dv = DataValidation(type="custom", formula1='OR(C6="",C6="免",ISNUMBER(C6))', allow_blank=True)
dv.error = "請輸入金額數字，或輸入「免」。"; dv.errorTitle = "輸入格式"; dv.showErrorMessage = True
pay.add_data_validation(dv); dv.add(f"C6:J{5+NM}")
pay.freeze_panes = "C6"
widths(pay, {"A": 6, "B": 12, **{c: 11 for c in "CDEFGHIJ"}, "K": 10, "L": 10, "M": 10, "N": 9, "O": 20})
landscape(pay); pay.print_title_rows = "5:5"

# ---------- 收支明細
title(tx, "收支明細（班費以外）", "班費收款記在「繳費狀況」，這裡記其他收入與所有支出。", cjk=True)
header_row(tx, 4, ["日期", "收／支", "類別", "摘要", "金額", "付款方式", "經手人", "單據編號", "累計其他收入", "累計支出", "備註"], cjk=True)
ex = [(D(2027, 2, 22), "支出", "文具教具", "白板筆、磁鐵、資料夾", 420, "現金", "王小姐", "R-001", ""),
      (D(2027, 3, 8), "收入", "義賣／活動收入", "園遊會攤位收入", 3600, "現金", "王小姐", "", "扣除成本前"),
      (D(2027, 3, 8), "支出", "活動費用", "園遊會食材與用品", 1850, "轉帳", "林先生", "R-002", ""),
      (D(2027, 3, 21), "支出", "活動費用", "校外教學 遊覽車＋門票", 4750, "轉帳", "王小姐", "R-003", "收據已拍照"),
      (D(2027, 4, 2), "支出", "點心飲料", "兒童節點心", 690, "現金", "王小姐", "R-004", "")]
for i, e in enumerate(ex):
    for j, col in enumerate([1, 2, 3, 4, 5, 6, 7, 8, 11]):
        if e[j] != "": tx.cell(row=5 + i, column=col, value=e[j])
for r in range(5, 5 + NT):
    tx.cell(row=r, column=9, value=f'=IF(E{r}="","",SUMIFS($E$5:E{r},$B$5:B{r},"收入"))')
    tx.cell(row=r, column=10, value=f'=IF(E{r}="","",SUMIFS($E$5:E{r},$B$5:B{r},"支出"))')
grid(tx, 5, 4 + NT, 1, 11, input_cols=(1, 2, 3, 4, 5, 6, 7, 8, 11), fmt={1: "yyyy/m/d", 5: NTD, 9: NTD, 10: NTD})
dv_list(tx, '"收入,支出"', f"B5:B{4+NT}")
dv_list(tx, f'=INDIRECT(IF(B5="收入","基本設定!$A$13:$A${12+NC}","基本設定!$B$13:$B${12+NC}"))', f"C5:C{4+NT}")
dv_list(tx, '"現金,轉帳,LINE Pay,街口,其他"', f"F5:F{4+NT}")
tx.conditional_formatting.add(f"A5:H{4+NT}", FormulaRule(formula=['$B5="收入"'], fill=GREEN_FILL))
tx.freeze_panes = "A5"; tx.auto_filter.ref = f"A4:K{4+NT}"
widths(tx, {"A": 12, "B": 7, "C": 16, "D": 26, "E": 11, "F": 10, "G": 11, "H": 10, "I": 12, "J": 12, "K": 18})
landscape(tx); tx.print_title_rows = "4:4"
X = lambda c: f"收支明細!${c}$5:${c}${4+NT}"

# ---------- 總覽
title(db, "班費總覽", cjk=True)
db["A2"] = f'={NAME}&"　｜　"&TEXT({SD},"yyyy/m/d")&" ～ "&TEXT({ED},"yyyy/m/d")&"　｜　經手人："&{KEEP}'
db["A2"].font = font(CJ, size=11, bold=True, color="6B7280")
kpi(db, 4, 1, "目前結餘", f"={OPEN}+收費項目!$G$13+SUMIFS({X('E')},{X('B')},\"收入\")-SUMIFS({X('E')},{X('B')},\"支出\")")
kpi(db, 4, 2, "期初餘額", f"={OPEN}")
kpi(db, 4, 3, "班費應收", "=收費項目!$F$13")
kpi(db, 4, 4, "班費實收", "=收費項目!$G$13")
kpi(db, 4, 5, "班費尚欠", "=收費項目!$H$13")
kpi(db, 7, 1, "其他收入", f"=SUMIFS({X('E')},{X('B')},\"收入\")")
kpi(db, 7, 2, "總支出", f"=SUMIFS({X('E')},{X('B')},\"支出\")")
kpi(db, 7, 3, "成員人數", f'=SUMPRODUCT(--(繳費狀況!$B$6:$B${5+NM}<>""))', "0")
kpi(db, 7, 4, "未繳清人數", f'=COUNTIF(繳費狀況!$N$6:$N${5+NM},"未繳")+COUNTIF(繳費狀況!$N$6:$N${5+NM},"部分繳")', "0")
kpi(db, 7, 5, "整體收款率", '=IF(N(收費項目!$F$13)=0,"",收費項目!$G$13/收費項目!$F$13)', "0%")
db.cell(row=10, column=1, value="各收費項目進度").font = font(CJ, size=13, bold=True, color=DARK)
header_row(db, 11, ["收費項目", "截止日", "應收", "實收", "尚欠", "收款進度"], cjk=True)
for i in range(NITEM):
    r = 12 + i; s = 5 + i
    db.cell(row=r, column=1, value=f'=IF(收費項目!$B${s}="","",收費項目!$B${s})')
    db.cell(row=r, column=2, value=f'=IF(A{r}="","",收費項目!$D${s})')
    for col, src in ((3, "F"), (4, "G"), (5, "H"), (6, "J")):
        db.cell(row=r, column=col, value=f'=IF(A{r}="","",收費項目!${src}${s})')
grid(db, 12, 11 + NITEM, 1, 6, fmt={2: "yyyy/m/d", 3: NTD, 4: NTD, 5: NTD, 6: "0%"})
db.conditional_formatting.add("E12:E19", FormulaRule(formula=['AND(ISNUMBER(E12),E12>0,ISNUMBER(B12),B12<TODAY())'], fill=RED_FILL))
db.cell(row=21, column=1, value="支出類別統計").font = font(CJ, size=13, bold=True, color=DARK)
header_row(db, 22, ["支出類別", "金額", "占比"], cjk=True)
for i in range(NC):
    r = 23 + i
    db.cell(row=r, column=1, value=f'=IF(INDEX({EXP},{i+1})="","",INDEX({EXP},{i+1}))')
    db.cell(row=r, column=2, value=f'=IF(A{r}="","",SUMIFS({X("E")},{X("B")},"支出",{X("C")},A{r}))')
    db.cell(row=r, column=3, value=f'=IF(OR(A{r}="",N($B$8)=0),"",B{r}/$B$8)')
grid(db, 23, 22 + NC, 1, 3, fmt={2: NTD, 3: "0%"})
pie = PieChart(); pie.title = "支出類別"; pie.height = 8; pie.width = 11
pie.add_data(Reference(db, min_col=2, min_row=22, max_row=22 + len(exp)), titles_from_data=True)
pie.set_categories(Reference(db, min_col=1, min_row=23, max_row=22 + len(exp)))
db.add_chart(pie, "E22")
widths(db, {"A": 20, "B": 16, "C": 16, "D": 16, "E": 16, "F": 14})
landscape(db)

# ---------- 期末結算公告
title(rep, "期末結算公告", cjk=True)
rep["A2"] = f'={NAME}&"　"&TEXT({SD},"yyyy/m/d")&" ～ "&TEXT({ED},"yyyy/m/d")'
rep["A2"].font = font(CJ, size=12, bold=True, color=DARK)
rows = [("一、期初餘額", f"={OPEN}", True), ("二、收入", None, True)]
r = 4
def line(label, f, bold=False, fill=None):
    global r
    a = rep.cell(row=r, column=1, value=label); b = rep.cell(row=r, column=2, value=f)
    a.font = b.font = font(CJ, size=11, bold=bold); b.number_format = NTD
    a.border = b.border = BORDER
    if fill: a.fill = b.fill = fill
    r += 1
line("一、期初餘額（上學期結轉）", f"={OPEN}", True, GREY_FILL)
line("二、收入", None, True, GREY_FILL)
for i in range(NITEM):
    line(f'=IF(收費項目!$B${5+i}="","","　班費："&收費項目!$B${5+i})', f'=IF(收費項目!$B${5+i}="","",收費項目!$G${5+i})')
for i in range(len(inc) + 2):
    line(f'=IF(INDEX({INC},{i+1})="","","　其他："&INDEX({INC},{i+1}))', f'=IF(INDEX({INC},{i+1})="","",SUMIFS({X("E")},{X("B")},"收入",{X("C")},INDEX({INC},{i+1})))')
inc_total_row = r
line("　收入合計", f"=收費項目!$G$13+SUMIFS({X('E')},{X('B')},\"收入\")", True)
line("三、支出", None, True, GREY_FILL)
for i in range(len(exp) + 2):
    line(f'=IF(INDEX({EXP},{i+1})="","","　"&INDEX({EXP},{i+1}))', f'=IF(INDEX({EXP},{i+1})="","",SUMIFS({X("E")},{X("B")},"支出",{X("C")},INDEX({EXP},{i+1})))')
line("　支出合計", f"=SUMIFS({X('E')},{X('B')},\"支出\")", True)
line("四、期末結餘（一＋二－三）", "=總覽!$A$5", True, CORN_FILL)
r += 1
rep.cell(row=r, column=1, value="尚未繳清").font = font(CJ, size=11, bold=True); r += 1
rep.cell(row=r, column=1, value=f'=總覽!$D$8&" 人，共尚欠 "&TEXT(收費項目!$H$13,"#,##0")&" 元（明細請見「繳費狀況」）"').font = font(CJ, size=11)
r += 2
rep.cell(row=r, column=1, value=f'="經手人："&{KEEP}&"　　　　核對人：＿＿＿＿＿＿"').font = font(CJ, size=11); r += 1
rep.cell(row=r, column=1, value='="製表日期："&TEXT(TODAY(),"yyyy/m/d")&"　　單據可向經手人調閱。"').font = font(CJ, size=10, color="6B7280")
widths(rep, {"A": 46, "B": 18})
rep.page_setup.paperSize = rep.PAPERSIZE_A4; rep.page_setup.fitToWidth = 1; rep.page_setup.fitToHeight = 1
rep.sheet_properties.pageSetUpPr.fitToPage = True; rep.print_options.horizontalCentered = True
REP_END = r

wb.active = 1
if os.environ.get('PREVIEW'):
    for k, v in {'總覽': 'A1:F37', '繳費狀況': 'A1:O14', '收支明細': 'A1:K12', '收費項目': 'A1:K13',
                 '期末結算公告': f'A1:B{REP_END}', '基本設定': 'A1:B27', '使用說明': 'A1:A28'}.items(): wb[k].print_area = v
wb.save(OUT)
print("saved", OUT)
