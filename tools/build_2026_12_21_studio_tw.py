"""個人工作室 預約＆顧客管理表 - Excel 範本（繁體中文）."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.styles import Alignment, PatternFill
from common import *

OUT = sys.argv[1]
NT = '"NT$"#,##0'
SET = "設定"; CU = "顧客資料"; AP = "預約與消費"; SV = "儲值紀錄"; DB = "營收總覽"
U1, U2 = 6, 305      # 300 位顧客
A1, A2 = 6, 1505     # 1500 筆預約
S1, S2 = 6, 305      # 300 筆儲值


def cf(c, size=10, bold=False, color="374151"):
    c.font = font(True, size=size, bold=bold, color=color)


def grid(ws, r1, r2, c1, c2, inputs=(), fmt=None, wrap=()):
    for r in range(r1, r2 + 1):
        for cc in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=cc); cell.border = BORDER; cf(cell)
            cell.alignment = Alignment(vertical="center", wrap_text=cc in wrap)
            cell.fill = INPUT_FILL if cc in inputs else GREY_FILL
            if fmt and cc in fmt: cell.number_format = fmt[cc]


def dv_list(ws, formula, rng):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True); ws.add_data_validation(dv); dv.add(rng)


def kpi(ws, r, c, label, formula, fmtc="0"):
    a = ws.cell(row=r, column=c, value=label)
    a.font = font(True, size=10, bold=True, color="FFFFFF"); a.fill = HEAD_FILL
    a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    b = ws.cell(row=r + 1, column=c, value=formula)
    b.font = font(True, size=15, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center"); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 30; ws.row_dimensions[r + 1].height = 36


wb = Workbook()
hw = wb.active; hw.title = "使用說明"
db = wb.create_sheet(DB); ap = wb.create_sheet(AP); cu = wb.create_sheet(CU); sv = wb.create_sheet(SV); st = wb.create_sheet(SET)

howto(hw, "個人工作室 預約＆顧客管理表｜使用說明", [
    "## 內含 6 個工作表",
    "使用說明：本頁。",
    "營收總覽：今天／未來 7 天預約數、本月營收、該回訪的顧客數、儲值金總餘額；未來預約清單（自動依日期時間排序，最多 15 筆）；1～12 月完成筆數、營收、新客數、取消／未到；服務項目排行；付款方式統計。",
    "預約與消費：每一筆預約登記一列（最多 1,500 筆）。選顧客編號會自動帶出姓名，選服務項目會自動帶出定價，輸入折扣後算出實收。狀態選「已完成」才會計入營收。",
    "顧客資料：顧客基本資料（最多 300 位），自動算出來店次數、累計消費、最近來店日、距今天數、建議回訪日與回訪提醒、儲值金餘額、本月壽星。",
    "儲值紀錄：顧客儲值（含贈送金額）的紀錄。付款方式選「儲值金扣款」的已完成消費會自動扣抵，餘額顯示在顧客資料。",
    "設定：工作室名稱、統計年度、回訪提醒提前天數、服務項目價目表（名稱、價格、時長、建議回訪天數）、付款方式與顧客來源選項。",
    "## 開始使用",
    "1. 到「設定」輸入工作室名稱；統計年度預設為今年（公式 =YEAR(TODAY())），想看其他年份可直接改成數字（例如 2027）。接著把服務項目改成你的價目表（例如：手部凝膠單色、睫毛嫁接、臉部保養、寵物洗澡、證件照拍攝），填上價格與建議回訪天數（例如凝膠約 21～28 天）。",
    "2. 到「顧客資料」新增顧客：輸入姓名後會自動產生顧客編號（C001、C002…）。電話、生日、來源、過敏與偏好備註可依需要填寫。",
    "3. 有人預約時，到「預約與消費」新增一列：日期、時間、顧客編號、服務項目、狀態選「已預約」。服務完成後把狀態改成「已完成」並填付款方式；臨時取消或沒來就選「取消」或「未到」。",
    "4. 顧客儲值時，到「儲值紀錄」登記儲值金額與贈送金額。之後該顧客消費時付款方式選「儲值金扣款」，系統會自動從餘額扣除。",
    "5. 範例資料（黃色格）確認看懂後可以直接刪除，再開始輸入自己的資料。",
    "## 回訪提醒怎麼算",
    "建議回訪日＝最近一次「已完成」的日期＋該次服務項目的建議回訪天數。",
    "回訪提醒：已過建議回訪日顯示「該回訪了」（紅色）；在設定的提前天數內顯示「即將回訪」（黃色）；已經有未來的預約則顯示「已有預約」。可依此主動傳訊息邀約老客人。",
    "## 小提醒",
    "黃色格是輸入欄，灰色格是公式，請勿覆蓋。",
    "儲值金屬於顧客預付款，建議清楚告知顧客使用規則並保留紀錄；本範本僅為記錄工具，不構成法律或稅務建議。",
    "顧客電話、生日屬於個人資料，請妥善保管檔案、不要外流。",
    "支援 Microsoft Excel 2010 以上版本、Mac 版 Excel、Google 試算表（檔案 > 匯入）與 LibreOffice Calc，不含巨集。",
], cjk=True)

# ---- 設定
title(st, "設定", "黃色格可自行修改。", cjk=True)
widths(st, {"A": 22, "B": 14, "C": 10, "D": 14, "E": 4, "F": 16, "G": 4, "H": 16})
for i, (k, v, f) in enumerate([("工作室名稱", "小日子美學工作室", "@"), ("統計年度", "=YEAR(TODAY())", "0"), ("回訪提醒提前天數", 7, "0")]):
    a = st.cell(row=4 + i, column=1, value=k); cf(a, bold=True); a.border = BORDER
    b = st.cell(row=4 + i, column=2, value=v); b.fill = INPUT_FILL; b.border = BORDER; b.number_format = f; cf(b)
header_row(st, 9, ["服務項目", "價格", "時長（分）", "建議回訪天數"], cjk=True)
services = [("手部凝膠單色", 1200, 90, 21), ("手部凝膠設計款", 1600, 120, 21), ("卸甲＋基礎保養", 500, 45, 28),
            ("睫毛嫁接（自然款）", 1500, 90, 21), ("睫毛補接", 900, 60, 14), ("臉部基礎保養", 1800, 75, 30),
            ("足部凝膠", 1400, 90, 30)] + [("", None, None, None)] * 23
for i, s in enumerate(services):
    r = 10 + i
    for j, v in enumerate(s):
        c = st.cell(row=r, column=1 + j, value=v if v != "" else None); c.fill = INPUT_FILL; c.border = BORDER; cf(c)
        if j == 1: c.number_format = NT
SVC = f"'{SET}'!$A$10:$A$39"
header_row(st, 9, ["付款方式"], cjk=True, start_col=6)
for i, v in enumerate(["現金", "轉帳", "行動支付", "刷卡", "儲值金扣款", "", ""]):
    c = st.cell(row=10 + i, column=6, value=v or None); c.fill = INPUT_FILL; c.border = BORDER; cf(c)
PAY = f"'{SET}'!$F$10:$F$16"
header_row(st, 9, ["顧客來源"], cjk=True, start_col=8)
for i, v in enumerate(["朋友介紹", "社群平台", "網路搜尋", "路過", "老客人回流", "其他", ""]):
    c = st.cell(row=10 + i, column=8, value=v or None); c.fill = INPUT_FILL; c.border = BORDER; cf(c)
SRC = f"'{SET}'!$H$10:$H$16"
st["F19"] = "註：「儲值金扣款」請保留這個名稱，系統用它計算儲值餘額。"; cf(st["F19"], size=9, color="6B7280")

# ---- 顧客資料
title(cu, "顧客資料", "輸入姓名即自動產生編號；灰色欄位自動計算。", cjk=True)
heads = ["顧客編號", "姓名", "電話", "生日", "來源", "過敏／偏好備註", "來店次數", "累計消費", "最近來店日", "距今天數",
         "建議回訪日", "回訪提醒", "儲值金餘額", "本月壽星", "下次預約"]
header_row(cu, 5, heads, cjk=True)
widths(cu, {"A": 9, "B": 11, "C": 13, "D": 12, "E": 11, "F": 24, "G": 9, "H": 12, "I": 12, "J": 9, "K": 12, "L": 11, "M": 12, "N": 9, "O": 12})
grid(cu, U1, U2, 1, 15, inputs=(2, 3, 4, 5, 6), fmt={4: "yyyy/mm/dd", 8: NT, 9: "yyyy/mm/dd", 11: "yyyy/mm/dd", 13: NT, 15: "yyyy/mm/dd"}, wrap=(6,))
AC = f"'{AP}'!$C${A1}:$C${A2}"; AA = f"'{AP}'!$A${A1}:$A${A2}"; AK = f"'{AP}'!$K${A1}:$K${A2}"
AH = f"'{AP}'!$H${A1}:$H${A2}"; AJ = f"'{AP}'!$J${A1}:$J${A2}"; AE = f"'{AP}'!$E${A1}:$E${A2}"; AN = f"'{AP}'!$N${A1}:$N${A2}"
SB = f"'{SV}'!$B${S1}:$B${S2}"; SD = f"'{SV}'!$D${S1}:$D${S2}"; SE = f"'{SV}'!$E${S1}:$E${S2}"
for r in range(U1, U2 + 1):
    cu.cell(row=r, column=1, value=f'=IF(B{r}="","","C"&TEXT(ROW()-{U1-1},"000"))')
    cu.cell(row=r, column=7, value=f'=IF(A{r}="","",COUNTIFS({AC},A{r},{AK},"已完成"))')
    cu.cell(row=r, column=8, value=f'=IF(A{r}="","",SUMIFS({AH},{AC},A{r},{AK},"已完成"))')
    cu.cell(row=r, column=9, value=f'=IF(OR(A{r}="",G{r}=0),"",SUMPRODUCT(MAX(({AC}=A{r})*({AK}="已完成")*{AA})))')
    cu.cell(row=r, column=10, value=f'=IF(I{r}="","",TODAY()-I{r})')
    cu.cell(row=r, column=11, value=f'=IF(I{r}="","",I{r}+ROUND(SUMIFS({AN},{AC},A{r},{AK},"已完成",{AA},I{r})/COUNTIFS({AC},A{r},{AK},"已完成",{AA},I{r}),0))')
    cu.cell(row=r, column=15, value=f'=IF(A{r}="","",IF(COUNTIFS({AC},A{r},{AK},"已預約",{AA},">="&TODAY())=0,"",_xlfn.AGGREGATE(15,6,{AA}/(({AC}=A{r})*({AK}="已預約")*({AA}>=TODAY())),1)))')
    cu.cell(row=r, column=12, value=f'=IF(OR(A{r}="",K{r}=""),"",IF(O{r}<>"","已有預約",IF(K{r}<TODAY(),"該回訪了",IF(K{r}-TODAY()<=\'{SET}\'!$B$6,"即將回訪","—"))))')
    cu.cell(row=r, column=13, value=f'=IF(A{r}="","",SUMIFS({SD},{SB},A{r})+SUMIFS({SE},{SB},A{r})-SUMIFS({AH},{AC},A{r},{AK},"已完成",{AJ},"儲值金扣款"))')
    cu.cell(row=r, column=14, value=f'=IF(OR(A{r}="",D{r}=""),"",IF(MONTH(D{r})=MONTH(TODAY()),"🎂 本月",""))')
dv_list(cu, SRC, f"E{U1}:E{U2}")
cu.conditional_formatting.add(f"L{U1}:L{U2}", FormulaRule(formula=[f'$L{U1}="該回訪了"'], fill=RED_FILL))
cu.conditional_formatting.add(f"L{U1}:L{U2}", FormulaRule(formula=[f'$L{U1}="即將回訪"'], fill=AMBER_FILL))
cu.conditional_formatting.add(f"L{U1}:L{U2}", FormulaRule(formula=[f'$L{U1}="已有預約"'], fill=GREEN_FILL))
cu.conditional_formatting.add(f"M{U1}:M{U2}", FormulaRule(formula=[f'AND(ISNUMBER($M{U1}),$M{U1}<0)'], fill=RED_FILL))
cu.freeze_panes = f"C{U1}"
landscape(cu)
today = dt.date.today()
custs = [("林小姐", "0912-000-111", dt.date(1994, 12, 3), "朋友介紹", "喜歡裸色系"), ("陳小姐", "0922-000-222", dt.date(1990, 5, 18), "社群平台", "對膠過敏史：無"),
         ("王小姐", "0933-000-333", dt.date(1998, 1, 9), "網路搜尋", "睫毛偏好 C 翹度"), ("張先生", "0955-000-444", dt.date(1987, 8, 27), "老客人回流", "足部保養"),
         ("黃小姐", "0966-000-555", dt.date(2001, 3, 30), "路過", "")]
for i, (n, p, b, s, note) in enumerate(custs):
    r = U1 + i
    for c, v in zip((2, 3, 4, 5, 6), (n, p, b, s, note or None)):
        cu.cell(row=r, column=c, value=v)
CIDS = f"'{CU}'!$A${U1}:$A${U2}"

# ---- 預約與消費
title(ap, "預約與消費", "狀態選「已完成」才計入營收；選顧客編號、服務項目會自動帶出姓名與定價。", cjk=True)
heads = ["日期", "時間", "顧客編號", "姓名（自動）", "服務項目", "定價（自動）", "折扣", "實收", "加購／小費", "付款方式", "狀態", "備註", "星期", "回訪天數（自動）", "首次來店（自動）"]
header_row(ap, 5, heads, cjk=True)
widths(ap, {"A": 12, "B": 8, "C": 10, "D": 11, "E": 18, "F": 11, "G": 9, "H": 11, "I": 10, "J": 11, "K": 9, "L": 22, "M": 6, "N": 10, "O": 10})
grid(ap, A1, A2, 1, 15, inputs=(1, 2, 3, 5, 7, 9, 10, 11, 12), fmt={1: "yyyy/mm/dd", 2: "hh:mm", 6: NT, 7: NT, 8: NT, 9: NT}, wrap=(12,))
for r in range(A1, A2 + 1):
    ap.cell(row=r, column=4, value=f'=IF(C{r}="","",IFERROR(INDEX(\'{CU}\'!$B${U1}:$B${U2},MATCH(C{r},{CIDS},0)),"查無編號"))')
    ap.cell(row=r, column=6, value=f'=IF(E{r}="","",IFERROR(INDEX(\'{SET}\'!$B$10:$B$39,MATCH(E{r},{SVC},0)),0))')
    ap.cell(row=r, column=8, value=f'=IF(E{r}="","",MAX(0,F{r}-N(G{r}))+N(I{r}))')
    ap.cell(row=r, column=13, value=f'=IF(A{r}="","",MID("日一二三四五六",WEEKDAY(A{r}),1))')
    ap.cell(row=r, column=14, value=f'=IF(E{r}="","",IFERROR(INDEX(\'{SET}\'!$D$10:$D$39,MATCH(E{r},{SVC},0)),0))')
    ap.cell(row=r, column=15, value=f'=IF(OR(C{r}="",K{r}<>"已完成"),0,IF(COUNTIFS({AC},C{r},{AK},"已完成",{AA},"<"&A{r})=0,1,0))')
dv_list(ap, CIDS, f"C{A1}:C{A2}")
dv_list(ap, SVC, f"E{A1}:E{A2}")
dv_list(ap, PAY, f"J{A1}:J{A2}")
dv_list(ap, '"已預約,已完成,取消,未到"', f"K{A1}:K{A2}")
for s, fill in (("已完成", GREEN_FILL), ("已預約", BLUE_FILL), ("取消", GREY_FILL), ("未到", RED_FILL)):
    ap.conditional_formatting.add(f"K{A1}:K{A2}", FormulaRule(formula=[f'$K{A1}="{s}"'], fill=fill))
ap.freeze_panes = f"A{A1}"
landscape(ap)
T = dt.time
appts = [(-40, T(14, 0), "C001", "手部凝膠單色", 0, 0, "轉帳", "已完成", ""), (-35, T(11, 0), "C002", "睫毛嫁接（自然款）", 0, 0, "儲值金扣款", "已完成", ""),
         (-30, T(15, 30), "C003", "睫毛嫁接（自然款）", 200, 0, "現金", "已完成", "新客優惠"), (-35, T(19, 0), "C004", "足部凝膠", 0, 0, "刷卡", "已完成", ""),
         (-20, T(13, 0), "C001", "手部凝膠設計款", 0, 100, "行動支付", "已完成", "加購貼飾"), (-14, T(16, 0), "C002", "睫毛補接", 0, 0, "儲值金扣款", "已完成", ""),
         (-10, T(10, 30), "C005", "臉部基礎保養", 0, 0, "現金", "未到", "已傳訊息確認"), (-6, T(14, 0), "C003", "睫毛補接", 0, 0, "轉帳", "已完成", ""),
         (0, T(15, 0), "C005", "手部凝膠單色", 0, 0, None, "已預約", ""), (2, T(11, 0), "C001", "手部凝膠單色", 0, 0, None, "已預約", ""),
         (5, T(18, 30), "C002", "睫毛補接", 0, 0, None, "已預約", "")]
for i, (d, t, c, s, disc, add, pay, stt, note) in enumerate(appts):
    r = A1 + i
    ap.cell(row=r, column=1, value=today + dt.timedelta(days=d)); ap.cell(row=r, column=2, value=t)
    ap.cell(row=r, column=3, value=c); ap.cell(row=r, column=5, value=s)
    ap.cell(row=r, column=7, value=disc or None); ap.cell(row=r, column=9, value=add or None)
    ap.cell(row=r, column=10, value=pay); ap.cell(row=r, column=11, value=stt); ap.cell(row=r, column=12, value=note or None)

# ---- 儲值紀錄
title(sv, "儲值紀錄", "儲值＋贈送－「儲值金扣款」的已完成消費＝餘額（顯示在顧客資料）。", cjk=True)
heads = ["日期", "顧客編號", "姓名（自動）", "儲值金額", "贈送金額", "付款方式", "備註", "該顧客目前餘額"]
header_row(sv, 5, heads, cjk=True)
widths(sv, {"A": 12, "B": 10, "C": 11, "D": 12, "E": 12, "F": 11, "G": 26, "H": 14})
grid(sv, S1, S2, 1, 8, inputs=(1, 2, 4, 5, 6, 7), fmt={1: "yyyy/mm/dd", 4: NT, 5: NT, 8: NT})
for r in range(S1, S2 + 1):
    sv.cell(row=r, column=3, value=f'=IF(B{r}="","",IFERROR(INDEX(\'{CU}\'!$B${U1}:$B${U2},MATCH(B{r},{CIDS},0)),"查無編號"))')
    sv.cell(row=r, column=8, value=f'=IF(B{r}="","",IFERROR(INDEX(\'{CU}\'!$M${U1}:$M${U2},MATCH(B{r},{CIDS},0)),""))')
dv_list(sv, CIDS, f"B{S1}:B{S2}")
dv_list(sv, f"'{SET}'!$F$10:$F$13", f"F{S1}:F{S2}")
sv.freeze_panes = f"A{S1}"
landscape(sv)
for i, (d, c, amt, bonus, pay, note) in enumerate([(-36, "C002", 5000, 500, "轉帳", "儲 5000 送 500"), (-25, "C004", 3000, 200, "現金", "")]):
    r = S1 + i
    sv.cell(row=r, column=1, value=today + dt.timedelta(days=d)); sv.cell(row=r, column=2, value=c)
    sv.cell(row=r, column=4, value=amt); sv.cell(row=r, column=5, value=bonus); sv.cell(row=r, column=6, value=pay); sv.cell(row=r, column=7, value=note or None)

# ---- 營收總覽
title(db, "營收總覽", "所有數字依「預約與消費」自動更新。", cjk=True)
widths(db, {"A": 14, "B": 13, "C": 15, "D": 15, "E": 13, "F": 15, "G": 4, "H": 18, "I": 10, "J": 12, "K": 4, "L": 12, "M": 10, "N": 12})
db["A3"] = f"='{SET}'!B4&\"｜統計年度 \"&'{SET}'!B5"; cf(db["A3"], size=11, bold=True)
Y = f"'{SET}'!$B$5"
kpi(db, 5, 1, "今天預約", f'=COUNTIFS({AA},TODAY(),{AK},"已預約")')
kpi(db, 5, 2, "未來 7 天預約", f'=COUNTIFS({AA},">="&TODAY(),{AA},"<="&TODAY()+7,{AK},"已預約")')
kpi(db, 5, 3, "本月營收", f'=SUMIFS({AH},{AK},"已完成",{AA},">="&DATE(YEAR(TODAY()),MONTH(TODAY()),1),{AA},"<"&DATE(YEAR(TODAY()),MONTH(TODAY())+1,1))', NT)
kpi(db, 5, 4, "年度營收", f'=SUMIFS({AH},{AK},"已完成",{AA},">="&DATE({Y},1,1),{AA},"<"&DATE({Y}+1,1,1))', NT)
kpi(db, 5, 5, "該回訪顧客", f"=COUNTIF('{CU}'!$L${U1}:$L${U2},\"該回訪了\")")
kpi(db, 5, 6, "儲值金總餘額", f"=SUM('{CU}'!$M${U1}:$M${U2})", NT)
kpi(db, 5, 8, "顧客總數", f'=COUNTIF({CIDS},"C*")')
kpi(db, 5, 9, "本月壽星", f"=COUNTIF('{CU}'!$N${U1}:$N${U2},\"*本月*\")")
kpi(db, 5, 10, "年度未到率", f'=IFERROR(COUNTIFS({AK},"未到",{AA},">="&DATE({Y},1,1),{AA},"<"&DATE({Y}+1,1,1))/(COUNTIFS({AK},"已完成",{AA},">="&DATE({Y},1,1),{AA},"<"&DATE({Y}+1,1,1))+COUNTIFS({AK},"未到",{AA},">="&DATE({Y},1,1),{AA},"<"&DATE({Y}+1,1,1))),0)', "0%")

# 未來預約清單
db["A9"] = "未來預約（依日期時間排序，最多 15 筆）"; cf(db["A9"], size=12, bold=True, color=DARK)
header_row(db, 10, ["日期", "星期", "時間", "顧客", "服務項目", "定價"], cjk=True)
AB = f"'{AP}'!$B${A1}:$B${A2}"; AD = f"'{AP}'!$D${A1}:$D${A2}"; AEs = f"'{AP}'!$E${A1}:$E${A2}"; AF = f"'{AP}'!$F${A1}:$F${A2}"
for k in range(15):
    r = 11 + k
    # 排序鍵＝日期＋時間；以列號找回該筆
    rowf = f'_xlfn.AGGREGATE(15,6,(ROW({AA})-{A1-1})/(({AK}="已預約")*({AA}>=TODAY())*(ABS(({AA}+{AB})-$Z{r})<0.00001)),1)'
    db.cell(row=r, column=26, value=f'=IFERROR(_xlfn.AGGREGATE(15,6,({AA}+{AB})/(({AK}="已預約")*({AA}>=TODAY())),{k+1}),"")')
    db.cell(row=r, column=27, value=f'=IF($Z{r}="","",{rowf})')
    vals = [f'=IF($AA{r}="","",INDEX({AA},$AA{r}))', f'=IF($AA{r}="","",MID("日一二三四五六",WEEKDAY(A{r}),1))',
            f'=IF($AA{r}="","",INDEX({AB},$AA{r}))', f'=IF($AA{r}="","",INDEX({AD},$AA{r}))',
            f'=IF($AA{r}="","",INDEX({AEs},$AA{r}))', f'=IF($AA{r}="","",INDEX({AF},$AA{r}))']
    for c, v in enumerate(vals, 1):
        cell = db.cell(row=r, column=c, value=v); cell.border = BORDER; cell.fill = GREY_FILL; cf(cell)
        cell.alignment = Alignment(horizontal="center")
    db.cell(row=r, column=1).number_format = "yyyy/mm/dd"; db.cell(row=r, column=3).number_format = "hh:mm"; db.cell(row=r, column=6).number_format = NT
db.column_dimensions["Z"].hidden = True; db.column_dimensions["AA"].hidden = True
db.conditional_formatting.add("A11:F25", FormulaRule(formula=['$A11=TODAY()'], fill=AMBER_FILL))

# 服務項目排行
db["H9"] = "服務項目排行（年度，已完成）"; cf(db["H9"], size=12, bold=True, color=DARK)
header_row(db, 10, ["服務項目", "次數", "營收"], cjk=True, start_col=8)
for k in range(15):
    r = 11 + k; src = 10 + k
    vals = [f"=IF('{SET}'!A{src}=\"\",\"\",'{SET}'!A{src})",
            f'=IF(H{r}="","",COUNTIFS({AEs},H{r},{AK},"已完成",{AA},">="&DATE({Y},1,1),{AA},"<"&DATE({Y}+1,1,1)))',
            f'=IF(H{r}="","",SUMIFS({AH},{AEs},H{r},{AK},"已完成",{AA},">="&DATE({Y},1,1),{AA},"<"&DATE({Y}+1,1,1)))']
    for c, v in enumerate(vals, 8):
        cell = db.cell(row=r, column=c, value=v); cell.border = BORDER; cell.fill = GREY_FILL; cf(cell)
    db.cell(row=r, column=10).number_format = NT
db.conditional_formatting.add("J11:J25", DataBarRule(start_type="num", start_value=0, end_type="max", color="F2C14E"))

# 付款方式
db["L9"] = "付款方式（年度）"; cf(db["L9"], size=12, bold=True, color=DARK)
header_row(db, 10, ["付款方式", "筆數", "金額"], cjk=True, start_col=12)
for k in range(7):
    r = 11 + k; src = 10 + k
    vals = [f"=IF('{SET}'!F{src}=\"\",\"\",'{SET}'!F{src})",
            f'=IF(L{r}="","",COUNTIFS({AJ},L{r},{AK},"已完成",{AA},">="&DATE({Y},1,1),{AA},"<"&DATE({Y}+1,1,1)))',
            f'=IF(L{r}="","",SUMIFS({AH},{AJ},L{r},{AK},"已完成",{AA},">="&DATE({Y},1,1),{AA},"<"&DATE({Y}+1,1,1)))']
    for c, v in enumerate(vals, 12):
        cell = db.cell(row=r, column=c, value=v); cell.border = BORDER; cell.fill = GREY_FILL; cf(cell)
    db.cell(row=r, column=14).number_format = NT

# 月份統計
db["A28"] = "每月統計"; cf(db["A28"], size=12, bold=True, color=DARK)
header_row(db, 29, ["月份", "完成筆數", "營收", "平均客單價", "新客數", "取消／未到"], cjk=True)
for m in range(12):
    r = 30 + m
    s = f"DATE({Y},{m+1},1)"; e = f"DATE({Y},{m+2},1)"
    vals = [f"{m+1} 月",
            f'=COUNTIFS({AK},"已完成",{AA},">="&{s},{AA},"<"&{e})',
            f'=SUMIFS({AH},{AK},"已完成",{AA},">="&{s},{AA},"<"&{e})',
            f'=IF(B{r}=0,"",C{r}/B{r})',
            f"=SUMIFS('{AP}'!$O${A1}:$O${A2},{AA},\">=\"&{s},{AA},\"<\"&{e})",
            f'=COUNTIFS({AK},"取消",{AA},">="&{s},{AA},"<"&{e})+COUNTIFS({AK},"未到",{AA},">="&{s},{AA},"<"&{e})']
    for c, v in enumerate(vals, 1):
        cell = db.cell(row=r, column=c, value=v); cell.border = BORDER; cell.fill = GREY_FILL; cf(cell, bold=(c == 1))
        cell.alignment = Alignment(horizontal="center")
    db.cell(row=r, column=3).number_format = NT; db.cell(row=r, column=4).number_format = NT
r = 42
db.cell(row=r, column=1, value="合計"); cf(db.cell(row=r, column=1), bold=True)
for c, f in ((2, "=SUM(B30:B41)"), (3, "=SUM(C30:C41)"), (4, '=IF(B42=0,"",C42/B42)'), (5, "=SUM(E30:E41)"), (6, "=SUM(F30:F41)")):
    cell = db.cell(row=r, column=c, value=f); cell.border = BORDER; cf(cell, bold=True); cell.fill = CORN_FILL; cell.alignment = Alignment(horizontal="center")
    if c in (3, 4): cell.number_format = NT
db.conditional_formatting.add("C30:C41", DataBarRule(start_type="num", start_value=0, end_type="max", color="84A98C"))
db["A44"] = "新客數＝該顧客第一次「已完成」消費落在該月份的人數。"; cf(db["A44"], size=9, color="6B7280")
landscape(db)
db.freeze_panes = "A5"
wb.active = 1
wb.save(OUT)
print("saved", OUT)
