"""人情往來禮金簿（繁中）."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment
from common import *

OUT = sys.argv[1]
J = True
D = dt.date
N = 600   # 紀錄列數
NP = 200  # 總覽人數
NW = 400  # 婚宴登記
wb = Workbook()
hw = wb.active; hw.title = "使用說明"
howto(hw, "人情往來禮金簿 – 使用說明", [
    "## 這個檔案能做什麼",
    "把結婚、滿月、喬遷、開幕、生日、白包等所有「收到」與「送出」的禮金記在同一處，自動整理出每個人的往來紀錄、年度統計，下次包紅包前一查就知道上次對方包多少、你包多少。",
    "淡黃色格子是輸入欄；白色格子有公式會自動計算，請不要覆蓋。",
    "## 1. 設定",
    "可以修改「事件類型」與「關係」清單（例如加入「謝師宴」「同事」），禮金紀錄的下拉選單會跟著更新。",
    "## 2. 禮金紀錄（主要輸入頁）",
    "每一筆紅包或白包輸入一列：日期、收／送、對象姓名、關係、事件類型、金額。收到的禮品可在「禮品／其他」欄註明。",
    "「回禮狀態」：收到別人的禮金後，若之後已回包或回禮，就選「已回禮」；尚未的選「待回禮」，方便追蹤。",
    "右邊「此人累計收到／送出」會自動加總同一個名字的所有紀錄。同一個人請每次都用相同寫法（例如都寫「王小明」），才能正確合併。",
    "## 3. 人情往來總覽",
    "自動列出所有出現過的姓名（依第一次出現的順序），顯示收到與送出的次數、金額、差額、最近往來日期與最近一次對方包的金額，不用手動輸入。",
    "「差額」= 收到合計 − 送出合計：正數代表對方包給你的較多，負數代表你包給對方的較多。這只是記帳參考，人情往來請依彼此關係自行判斷。",
    "## 4. 婚宴收禮登記",
    "自己辦喜宴、滿月酒時，收禮台當天可用這一頁逐筆登記（姓名、關係、金額、收禮人），下方自動算出總人數、總金額，並依關係分類加總。辦完後可把資料整理進「禮金紀錄」（收／送選「收到」）。",
    "## 5. 年度統計",
    "在 B3 輸入年份，自動算出該年每月與各事件類型的收到、送出金額。",
    "## 小提醒",
    "範例資料只是示範，開始使用前請選取淡黃色儲存格按 Delete 清除，不要整列刪除以免公式跑掉。",
    "可記錄 600 筆禮金、總覽最多 200 人、婚宴登記 400 筆。金額單位為新台幣（元）。",
    "支援 Microsoft Excel 2010 以上（Windows／Mac）、Excel 網頁版、Google 試算表、LibreOffice Calc。",
    "Corn_Can 製作，僅供個人及家庭使用，請勿轉售或分享檔案。",
], cjk=J)

# 設定
st = wb.create_sheet("設定")
title(st, "設定", "可自行修改清單，下拉選單會跟著更新。", cjk=J)
header_row(st, 4, ["事件類型"], cjk=J); header_row(st, 4, ["關係"], cjk=J, start_col=3); header_row(st, 4, ["收／送"], cjk=J, start_col=5)
header_row(st, 4, ["回禮狀態"], cjk=J, start_col=7)
ev = ["結婚", "訂婚", "滿月／彌月", "生日／壽宴", "喬遷", "開幕", "白包（喪事）", "探病", "其他", "", "", ""]
rel = ["親戚", "朋友", "同事", "同學", "鄰居", "客戶／廠商", "長輩", "其他", "", "", "", ""]
for i in range(12):
    for col, arr in ((1, ev), (3, rel)):
        c = st.cell(5 + i, col, arr[i] or None); c.fill = INPUT_FILL; c.border = BORDER; c.font = font(J)
for i, v in enumerate(["收到", "送出"]):
    c = st.cell(5 + i, 5, v); c.border = BORDER; c.font = font(J)
for i, v in enumerate(["待回禮", "已回禮", "不需回禮"]):
    c = st.cell(5 + i, 7, v); c.border = BORDER; c.font = font(J)
widths(st, {"A": 18, "B": 3, "C": 16, "D": 3, "E": 10, "F": 3, "G": 12})

# 禮金紀錄
rc = wb.create_sheet("禮金紀錄")
title(rc, "禮金紀錄", "每一筆紅包、白包輸入一列。淡黃色為輸入欄。", cjk=J)
heads = ["日期", "收／送", "對象姓名", "關係", "事件類型", "事由說明", "金額", "禮品／其他", "回禮狀態", "備註",
         "此人累計收到", "此人累計送出", "年", "_首次", "_序號"]
header_row(rc, 4, heads, cjk=J)
data = [(D(2026, 3, 14), "送出", "王小明", "同事", "結婚", "小明婚宴", 3600, None, None, "同桌部門同事"),
        (D(2026, 6, 2), "收到", "林美華", "朋友", "滿月／彌月", "我家寶寶滿月", 2000, "嬰兒衣服一套", "已回禮", "回送彌月蛋糕"),
        (D(2026, 8, 20), "送出", "林美華", "朋友", "喬遷", "美華新居落成", 2000, None, None, None),
        (D(2026, 9, 5), "送出", "陳大同", "親戚", "白包（喪事）", "陳伯伯告別式", 1100, None, None, None),
        (D(2026, 10, 18), "收到", "張志豪", "同學", "開幕", "我的工作室開幕", 1600, "花籃", "待回禮", None),
        (D(2026, 11, 21), "送出", "王小明", "同事", "滿月／彌月", "小明女兒滿月", 1200, None, None, None)]
for i in range(N):
    r = 5 + i
    if i < len(data):
        for k, v in enumerate(data[i]):
            if v is not None:
                rc.cell(r, 1 + k, v)
    rc.cell(r, 11, f'=IF(C{r}="","",SUMIFS($G$5:$G${4+N},$C$5:$C${4+N},C{r},$B$5:$B${4+N},"收到"))')
    rc.cell(r, 12, f'=IF(C{r}="","",SUMIFS($G$5:$G${4+N},$C$5:$C${4+N},C{r},$B$5:$B${4+N},"送出"))')
    rc.cell(r, 13, f'=IF(A{r}="","",YEAR(A{r}))')
    rc.cell(r, 14, f'=IF(C{r}="",0,IF(COUNTIF($C$5:C{r},C{r})=1,1,0))')
    rc.cell(r, 15, f'=IF(N{r}=1,SUM($N$5:N{r}),"")')
    for k in range(1, 16):
        c = rc.cell(r, k); c.border = BORDER; c.font = font(J)
        if k <= 10:
            c.fill = INPUT_FILL
    rc.cell(r, 1).number_format = "yyyy/mm/dd"
    for k in (7, 11, 12):
        rc.cell(r, k).number_format = "#,##0"
for f, col in (("=設定!$E$5:$E$6", "B"), ("=設定!$C$5:$C$16", "D"), ("=設定!$A$5:$A$16", "E"), ("=設定!$G$5:$G$7", "I")):
    v = DataValidation(type="list", formula1=f, allow_blank=True); rc.add_data_validation(v); v.add(f"{col}5:{col}{4+N}")
v = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True, showErrorMessage=True, error="請輸入 0 以上的整數金額")
rc.add_data_validation(v); v.add(f"G5:G{4+N}")
rc.conditional_formatting.add(f"B5:B{4+N}", FormulaRule(formula=['B5="收到"'], fill=GREEN_FILL))
rc.conditional_formatting.add(f"B5:B{4+N}", FormulaRule(formula=['B5="送出"'], fill=BLUE_FILL))
rc.conditional_formatting.add(f"I5:I{4+N}", FormulaRule(formula=['I5="待回禮"'], fill=AMBER_FILL))
widths(rc, {"A": 12, "B": 8, "C": 12, "D": 10, "E": 13, "F": 18, "G": 10, "H": 14, "I": 10, "J": 16, "K": 12, "L": 12, "M": 7, "N": 6, "O": 6})
rc.column_dimensions["N"].hidden = True; rc.column_dimensions["O"].hidden = True
rc.freeze_panes = "D5"; landscape(rc)

# 總覽
R = lambda col: f"禮金紀錄!${col}$5:${col}${4+N}"
ov = wb.create_sheet("人情往來總覽", 1)
title(ov, "人情往來總覽", "自動列出所有往來對象，不需輸入。", cjk=J)
heads = ["#", "對象姓名", "關係", "收到次數", "收到合計", "送出次數", "送出合計", "差額（收−送）", "最近往來日期", "對方最近一次包", "待回禮筆數"]
header_row(ov, 4, heads, cjk=J)
for i in range(NP):
    r = 5 + i
    ov.cell(r, 1, i + 1)
    ov.cell(r, 2, f'=IFERROR(INDEX({R("C")},MATCH(A{r},{R("O")},0)),"")')
    ov.cell(r, 3, f'=IF(B{r}="","",INDEX({R("D")},MATCH(B{r},{R("C")},0))&"")')
    ov.cell(r, 4, f'=IF(B{r}="","",COUNTIFS({R("C")},B{r},{R("B")},"收到"))')
    ov.cell(r, 5, f'=IF(B{r}="","",SUMIFS({R("G")},{R("C")},B{r},{R("B")},"收到"))')
    ov.cell(r, 6, f'=IF(B{r}="","",COUNTIFS({R("C")},B{r},{R("B")},"送出"))')
    ov.cell(r, 7, f'=IF(B{r}="","",SUMIFS({R("G")},{R("C")},B{r},{R("B")},"送出"))')
    ov.cell(r, 8, f'=IF(B{r}="","",E{r}-G{r})')
    ov.cell(r, 9, f'=IF(B{r}="","",SUMPRODUCT(MAX(({R("C")}=B{r})*{R("A")})))')
    # 對方最近一次包：收到紀錄中最晚日期那一筆的金額
    last = f'SUMPRODUCT(MAX(({R("C")}=B{r})*({R("B")}="收到")*{R("A")}))'
    ov.cell(r, 10, f'=IF(OR(B{r}="",D{r}=0),"",SUMIFS({R("G")},{R("C")},B{r},{R("B")},"收到",{R("A")},{last}))')
    ov.cell(r, 11, f'=IF(B{r}="","",COUNTIFS({R("C")},B{r},{R("I")},"待回禮"))')
    for k in range(1, 12):
        c = ov.cell(r, k); c.border = BORDER; c.font = font(J)
    for k in (5, 7, 8, 10):
        ov.cell(r, k).number_format = "#,##0;[Red]-#,##0"
    ov.cell(r, 9).number_format = "yyyy/mm/dd"
ov.conditional_formatting.add(f"K5:K{4+NP}", FormulaRule(formula=['AND(ISNUMBER(K5),K5>0)'], fill=AMBER_FILL))
ov.conditional_formatting.add(f"A5:A{4+NP}", FormulaRule(formula=['B5=""'], font=font(J, color="FFFFFF")))
widths(ov, {"A": 5, "B": 14, "C": 11, "D": 9, "E": 11, "F": 9, "G": 11, "H": 15, "I": 13, "J": 16, "K": 12})
ov.freeze_panes = "C5"; landscape(ov)

# 婚宴收禮登記
wd = wb.create_sheet("婚宴收禮登記")
title(wd, "婚宴／喜宴收禮登記", "收禮台當天逐筆登記，下方表格自動加總。", cjk=J)
for i, (lab, f) in enumerate([("活動名稱", None), ("日期", None), ("登記筆數", f'=COUNTA(B14:B{13+NW})'),
                              ("禮金總額", f'=SUM(D14:D{13+NW})'), ("平均每份", f'=IFERROR(B6/B5,0)')]):
    r = 3 + i
    a = wd.cell(r, 1, lab); a.font = font(J, bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = wd.cell(r, 2, f); b.border = BORDER; b.font = font(J, bold=True)
    wd.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
    if f is None:
        b.fill = INPUT_FILL
wd["B3"] = "我們的婚宴"; wd["B4"] = D(2026, 12, 19); wd["B4"].number_format = "yyyy/mm/dd"
wd["B6"].number_format = wd["B7"].number_format = "#,##0"
# 依關係統計 (F3:H)
header_row(wd, 3, ["關係", "人數", "金額"], cjk=J, start_col=6)
for i in range(8):
    r = 4 + i
    wd.cell(r, 6, f'=IF(設定!C{5+i}="","",設定!C{5+i})')
    wd.cell(r, 7, f'=IF(F{r}="","",COUNTIF($C$14:$C${13+NW},F{r}))')
    wd.cell(r, 8, f'=IF(F{r}="","",SUMIF($C$14:$C${13+NW},F{r},$D$14:$D${13+NW}))').number_format = "#,##0"
    for k in (6, 7, 8):
        wd.cell(r, k).border = BORDER; wd.cell(r, k).font = font(J)
header_row(wd, 13, ["序號", "姓名", "關係", "金額", "收禮人", "備註"], cjk=J)
smp = [("王小明", "同事", 3600, "姊姊", ""), ("林美華", "朋友", 2600, "姊姊", ""), ("陳大同", "親戚", 6600, "媽媽", "陳伯母一起"),
       ("張志豪", "同學", 2000, "姊姊", "未出席，託人轉交")]
for i in range(NW):
    r = 14 + i
    wd.cell(r, 1, f'=IF(B{r}="","",ROW()-13)')
    if i < len(smp):
        for k, v in enumerate(smp[i]):
            if v:
                wd.cell(r, 2 + k, v)
    for k in range(1, 7):
        c = wd.cell(r, k); c.border = BORDER; c.font = font(J)
        if k >= 2:
            c.fill = INPUT_FILL
    wd.cell(r, 4).number_format = "#,##0"
v = DataValidation(type="list", formula1="=設定!$C$5:$C$16", allow_blank=True); wd.add_data_validation(v); v.add(f"C14:C{13+NW}")
widths(wd, {"A": 12, "B": 14, "C": 11, "D": 11, "E": 12, "F": 16, "G": 9, "H": 11})
wd.freeze_panes = "A14"; landscape(wd)

# 年度統計
yr = wb.create_sheet("年度統計")
title(yr, "年度統計", "在 B3 輸入年份。", cjk=J)
yr["A3"] = "年份"; yr["A3"].font = font(J, bold=True); yr["B3"] = 2026; yr["B3"].fill = INPUT_FILL; yr["B3"].border = BORDER
yr["A4"] = "全年收到"; yr["B4"] = f'=SUMIFS({R("G")},{R("M")},$B$3,{R("B")},"收到")'
yr["A5"] = "全年送出"; yr["B5"] = f'=SUMIFS({R("G")},{R("M")},$B$3,{R("B")},"送出")'
yr["A6"] = "差額（收−送）"; yr["B6"] = "=B4-B5"
for r in (4, 5, 6):
    yr.cell(r, 1).font = font(J, bold=True); yr.cell(r, 1).fill = GREY_FILL; yr.cell(r, 2).number_format = "#,##0;[Red]-#,##0"
    yr.cell(r, 1).border = yr.cell(r, 2).border = BORDER
header_row(yr, 8, ["月份", "收到筆數", "收到金額", "送出筆數", "送出金額"], cjk=J)
for m in range(1, 13):
    r = 8 + m
    yr.cell(r, 1, f"{m} 月")
    cond = f'(YEAR({R("A")})=$B$3)*(MONTH({R("A")})={m})*({R("A")}<>"")'
    yr.cell(r, 2, f'=SUMPRODUCT({cond}*({R("B")}="收到"))')
    yr.cell(r, 3, f'=SUMPRODUCT({cond}*({R("B")}="收到"),{R("G")})')
    yr.cell(r, 4, f'=SUMPRODUCT({cond}*({R("B")}="送出"))')
    yr.cell(r, 5, f'=SUMPRODUCT({cond}*({R("B")}="送出"),{R("G")})')
for k, col in enumerate("ABCDE"):
    yr.cell(21, k + 1, "合計" if k == 0 else f"=SUM({col}9:{col}20)")
for r in range(9, 22):
    for k in range(1, 6):
        c = yr.cell(r, k); c.border = BORDER; c.font = font(J, bold=(r == 21))
    yr.cell(r, 3).number_format = yr.cell(r, 5).number_format = "#,##0"
header_row(yr, 8, ["事件類型", "收到金額", "送出金額"], cjk=J, start_col=7)
for i in range(12):
    r = 9 + i
    yr.cell(r, 7, f'=IF(設定!A{5+i}="","",設定!A{5+i})')
    yr.cell(r, 8, f'=IF(G{r}="","",SUMIFS({R("G")},{R("M")},$B$3,{R("E")},G{r},{R("B")},"收到"))').number_format = "#,##0"
    yr.cell(r, 9, f'=IF(G{r}="","",SUMIFS({R("G")},{R("M")},$B$3,{R("E")},G{r},{R("B")},"送出"))').number_format = "#,##0"
    for k in (7, 8, 9):
        yr.cell(r, k).border = BORDER; yr.cell(r, k).font = font(J)
widths(yr, {"A": 14, "B": 12, "C": 12, "D": 11, "E": 12, "F": 3, "G": 16, "H": 12, "I": 12})
landscape(yr)
wb.save(OUT)
