"""家教＆才藝課 學生管理表 Excel 範本（繁體中文）"""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, PatternFill
from common import *

OUT = sys.argv[1]
D = dt.date
NS, NP, NL = 30, 300, 800
MONEY = '#,##0'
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


def kpi(ws, r, c, label, formula, fmtc="0"):
    a = ws.cell(row=r, column=c, value=label)
    a.font = font(CJ, size=10, bold=True, color="FFFFFF"); a.fill = HEAD_FILL
    a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    b = ws.cell(row=r + 1, column=c, value=formula)
    b.font = font(CJ, size=18, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center"); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 32; ws.row_dimensions[r + 1].height = 38


wb = Workbook()
hw = wb.active; hw.title = "使用說明"
db = wb.create_sheet("總覽"); stu = wb.create_sheet("學生名單"); pay = wb.create_sheet("繳費紀錄")
les = wb.create_sheet("上課紀錄"); mon = wb.create_sheet("月收入統計")

howto(hw, "家教＆才藝課 學生管理表｜使用說明", [
    "## 內容（共 6 張工作表）",
    "使用說明：本頁。",
    "總覽：學生人數、本月上課堂數、本月收款、本月上課學費收入、所有學生剩餘預繳堂數合計、需提醒續費的學生人數，以及「剩餘堂數最少的 8 位學生」清單。",
    "學生名單：最多 30 位學生。填學生、家長、聯絡方式、課程、每堂學費與續費提醒門檻；已繳堂數、已上堂數、剩餘堂數、最後上課日自動計算，剩餘堂數低於門檻會變色提醒。",
    "繳費紀錄：每次家長繳費（例如一次預繳 8 堂）記一列：日期、學生、購買堂數、金額、付款方式（現金／轉帳／LINE Pay 等）、收據或備註。300 列。",
    "上課紀錄：每上一堂課記一列：日期、學生、時間、時數、出席狀態、上課內容、作業。系統依出席狀態自動判斷是否扣堂，並帶入該學生每堂學費。800 列。",
    "月收入統計：選擇年份，1～12 月的收款金額、上課堂數、上課學費收入與全年合計，附長條圖。",
    "## 快速開始",
    "1. 先刪除範例資料（選取黃色儲存格 → 按 Delete）。請不要刪除整列或整欄，公式在裡面。",
    "2. 到「學生名單」輸入每位學生與每堂學費。「續費提醒」填 2 代表剩 2 堂（含）以下時提醒家長續費。",
    "3. 家長繳費時，在「繳費紀錄」新增一列，學生用下拉選單選取，填入購買堂數與金額。",
    "4. 每上完一堂課，在「上課紀錄」新增一列並選擇出席狀態：",
    "　・出席、補課、缺席（未請假）→ 扣 1 堂",
    "　・請假（已事先請假、之後補課）→ 不扣堂",
    "　扣堂規則每位老師不同，可在「扣堂?」欄直接改填 1 或 0 覆蓋（例如請假太晚也要扣堂）。",
    "5. 回到「總覽」看本月收入與需續費的學生；到「月收入統計」看全年。",
    "## 名詞說明",
    "收款金額：家長實際付給你的錢（以繳費日期計）。",
    "上課學費收入：當月實際上課（扣堂）堂數 × 每堂學費。預繳制下，收款與上課的月份常常不同，兩個數字都看比較清楚。",
    "剩餘堂數 = 已繳堂數 − 已上（扣堂）堂數；變成負數代表已經先上課、還沒收費。",
    "## 適用軟體",
    "Microsoft Excel 2010 以上（Windows／Mac）、Excel 網頁版、Google 試算表（檔案 → 匯入）、LibreOffice Calc。無巨集。",
    "本範本僅協助整理紀錄，不提供稅務或法律建議。Made by Corn_Can，限個人與自家教學使用，請勿轉售檔案。",
], cjk=True)

# ---------- 學生名單
title(stu, "學生名單", "黃色＝輸入；白色＝自動計算。", cjk=True)
hdr = ["學生姓名", "年級／程度", "家長", "電話／LINE", "課程", "每堂學費", "續費提醒（剩幾堂）",
       "已繳堂數", "已上堂數", "剩餘堂數", "最後上課日", "狀態", "備註"]
header_row(stu, 4, hdr, cjk=True)
ex = [("王小安", "國二", "王媽媽", "0912-000-001", "數學", 600, 2, "週二 19:00"),
      ("林予晴", "小五", "林爸爸", "LINE：lin_dad", "鋼琴", 800, 2, "週六上午"),
      ("陳柏宇", "高一", "陳媽媽", "0922-000-002", "英文", 700, 3, ""),
      ("張可欣", "小三", "張媽媽", "0933-000-003", "鋼琴", 800, 2, "體驗課後加入")]
for i, e in enumerate(ex):
    for j, col in enumerate([1, 2, 3, 4, 5, 6, 7, 13]):
        stu.cell(row=5 + i, column=col, value=e[j])
for r in range(5, 5 + NS):
    stu.cell(row=r, column=8, value=f'=IF(A{r}="","",SUMIF(繳費紀錄!$B$5:$B${4+NP},A{r},繳費紀錄!$C$5:$C${4+NP}))')
    stu.cell(row=r, column=9, value=f'=IF(A{r}="","",SUMIF(上課紀錄!$B$5:$B${4+NL},A{r},上課紀錄!$H$5:$H${4+NL}))')
    stu.cell(row=r, column=10, value=f'=IF(A{r}="","",H{r}-I{r})')
    stu.cell(row=r, column=11, value=f'=IF(A{r}="","",IF(COUNTIF(上課紀錄!$B$5:$B${4+NL},A{r})=0,"—",SUMPRODUCT(MAX((上課紀錄!$B$5:$B${4+NL}=A{r})*N(+上課紀錄!$A$5:$A${4+NL})))))')
    stu.cell(row=r, column=12, value=f'=IF(A{r}="","",IF(J{r}<0,"已先上課未收費",IF(J{r}<=N(G{r}),"提醒續費","正常")))')
grid(stu, 5, 4 + NS, 1, 13, input_cols=(1, 2, 3, 4, 5, 6, 7, 13), fmt={6: MONEY, 11: "yyyy/mm/dd"})
rng = f"A5:M{4+NS}"
stu.conditional_formatting.add(rng, FormulaRule(formula=['$L5="已先上課未收費"'], fill=RED_FILL, stopIfTrue=True))
stu.conditional_formatting.add(rng, FormulaRule(formula=['$L5="提醒續費"'], fill=AMBER_FILL))
stu.freeze_panes = "B5"
widths(stu, {"A": 12, "B": 10, "C": 10, "D": 16, "E": 10, "F": 10, "G": 11, "H": 9, "I": 9, "J": 9, "K": 12, "L": 14, "M": 18})
stu["A3"] = "橘色＝剩餘堂數已達續費提醒；紅色＝已先上課、尚未收費"; stu["A3"].font = font(CJ, size=9, italic=True, color="6B7280")
landscape(stu); stu.print_title_rows = "4:4"

SL = f"學生名單!$A$5:$A${4+NS}"
# ---------- 繳費紀錄
title(pay, "繳費紀錄", "每次收款記一列。學生請用下拉選單選取。", cjk=True)
header_row(pay, 4, ["繳費日期", "學生", "購買堂數", "金額", "付款方式", "收據／備註", "月份"], cjk=True)
ex = [(D(2026, 11, 3), "王小安", 8, 4800, "轉帳", "11 月份"),
      (D(2026, 11, 7), "林予晴", 4, 3200, "現金", ""),
      (D(2026, 11, 10), "陳柏宇", 4, 2800, "LINE Pay", ""),
      (D(2026, 12, 1), "林予晴", 4, 3200, "現金", "12 月份"),
      (D(2026, 12, 5), "張可欣", 4, 3200, "轉帳", "")]
for i, e in enumerate(ex):
    for j, v in enumerate(e):
        pay.cell(row=5 + i, column=1 + j, value=v)
for r in range(5, 5 + NP):
    c = pay.cell(row=r, column=7, value=f'=IF(ISNUMBER(A{r}),YEAR(A{r})*100+MONTH(A{r}),"")')
grid(pay, 5, 4 + NP, 1, 7, input_cols=(1, 2, 3, 4, 5, 6), fmt={1: "yyyy/mm/dd", 4: MONEY, 7: "0"})
for r in range(5, 5 + NP): pay.cell(row=r, column=7).font = font(CJ, size=9, color="9CA3AF")
dv_list(pay, f"={SL}", f"B5:B{4+NP}")
dv_list(pay, '"現金,轉帳,LINE Pay,街口支付,信用卡,其他"', f"E5:E{4+NP}")
pay.freeze_panes = "A5"; pay.auto_filter.ref = f"A4:G{4+NP}"
widths(pay, {"A": 12, "B": 12, "C": 10, "D": 10, "E": 11, "F": 24, "G": 9})
landscape(pay); pay.print_title_rows = "4:4"

# ---------- 上課紀錄
title(les, "上課紀錄", "每上一堂課記一列。扣堂依出席狀態自動判斷，可手動改成 1 或 0。", cjk=True)
header_row(les, 4, ["上課日期", "學生", "時間", "時數", "出席狀態", "上課內容／進度", "作業／下次準備", "扣堂?", "本堂學費", "月份"], cjk=True)
ex = [(D(2026, 11, 4), "王小安", "19:00", 1.5, "出席", "一元二次方程式", "習作 p.32"),
      (D(2026, 11, 8), "林予晴", "10:00", 1, "出席", "音階、小奏鳴曲第一段", "每天練 20 分鐘"),
      (D(2026, 11, 11), "王小安", "19:00", 1.5, "請假", "學校段考", "改 11/13 補課"),
      (D(2026, 11, 13), "王小安", "19:00", 1.5, "補課", "配方法", ""),
      (D(2026, 11, 12), "陳柏宇", "20:00", 1, "出席", "閱讀測驗技巧", "單字 Unit 5"),
      (D(2026, 12, 6), "張可欣", "14:00", 1, "缺席", "未請假", "")]
for i, e in enumerate(ex):
    for j, v in enumerate(e):
        les.cell(row=5 + i, column=1 + j, value=v)
for r in range(5, 5 + NL):
    les.cell(row=r, column=8, value=f'=IF(B{r}="","",IF(E{r}="請假",0,1))')
    les.cell(row=r, column=9, value=f'=IF(B{r}="","",IFERROR(INDEX(學生名單!$F$5:$F${4+NS},MATCH(B{r},{SL},0))*N(H{r}),0))')
    les.cell(row=r, column=10, value=f'=IF(ISNUMBER(A{r}),YEAR(A{r})*100+MONTH(A{r}),"")')
grid(les, 5, 4 + NL, 1, 10, input_cols=(1, 2, 3, 4, 5, 6, 7, 8), fmt={1: "yyyy/mm/dd", 4: "0.0", 9: MONEY, 10: "0"})
for r in range(5, 5 + NL): les.cell(row=r, column=10).font = font(CJ, size=9, color="9CA3AF")
dv_list(les, f"={SL}", f"B5:B{4+NL}")
dv_list(les, '"出席,補課,請假,缺席"', f"E5:E{4+NL}")
les.conditional_formatting.add(f"A5:J{4+NL}", FormulaRule(formula=['$E5="請假"'], fill=GREY_FILL, stopIfTrue=True))
les.conditional_formatting.add(f"A5:J{4+NL}", FormulaRule(formula=['$E5="缺席"'], fill=RED_FILL))
les.freeze_panes = "C5"; les.auto_filter.ref = f"A4:J{4+NL}"
widths(les, {"A": 12, "B": 11, "C": 8, "D": 7, "E": 10, "F": 26, "G": 22, "H": 7, "I": 10, "J": 9})
landscape(les); les.print_title_rows = "4:4"

# ---------- 月收入統計
title(mon, "月收入統計", "在黃色格選擇年份（西元）。", cjk=True)
mon["A4"] = "年份"; mon["A4"].font = font(CJ, bold=True)
mon["B4"] = 2026; mon["B4"].fill = INPUT_FILL; mon["B4"].border = BORDER; mon["B4"].font = font(CJ, size=12, bold=True)
header_row(mon, 6, ["月份", "收款金額", "上課堂數（扣堂）", "上課學費收入", "請假堂數"], cjk=True)
for m in range(1, 13):
    r = 6 + m
    key = f"($B$4*100+{m})"
    mon.cell(row=r, column=1, value=f"{m} 月")
    mon.cell(row=r, column=2, value=f"=SUMIF(繳費紀錄!$G$5:$G${4+NP},{key},繳費紀錄!$D$5:$D${4+NP})")
    mon.cell(row=r, column=3, value=f"=SUMIF(上課紀錄!$J$5:$J${4+NL},{key},上課紀錄!$H$5:$H${4+NL})")
    mon.cell(row=r, column=4, value=f"=SUMIF(上課紀錄!$J$5:$J${4+NL},{key},上課紀錄!$I$5:$I${4+NL})")
    mon.cell(row=r, column=5, value=f'=COUNTIFS(上課紀錄!$J$5:$J${4+NL},{key},上課紀錄!$E$5:$E${4+NL},"請假")')
mon.cell(row=19, column=1, value="全年合計")
for c, L in [(2, "B"), (3, "C"), (4, "D"), (5, "E")]:
    mon.cell(row=19, column=c, value=f"=SUM({L}7:{L}18)")
grid(mon, 7, 19, 1, 5, fmt={2: MONEY, 3: "0", 4: MONEY, 5: "0"})
for c in range(1, 6):
    mon.cell(row=19, column=c).font = font(CJ, bold=True); mon.cell(row=19, column=c).fill = PatternFill("solid", fgColor=LIGHT)
ch = BarChart(); ch.title = "每月收款 vs 上課學費收入"; ch.height = 8; ch.width = 18
ch.add_data(Reference(mon, min_col=2, min_row=6, max_row=18), titles_from_data=True)
ch.add_data(Reference(mon, min_col=4, min_row=6, max_row=18), titles_from_data=True)
ch.set_categories(Reference(mon, min_col=1, min_row=7, max_row=18))
mon.add_chart(ch, "G4")
widths(mon, {"A": 12, "B": 14, "C": 16, "D": 16, "E": 12})
landscape(mon)

# ---------- 總覽
title(db, "家教＆才藝課 總覽", "所有數字自動由其他工作表計算。", cjk=True)
db["A3"] = "統計月份（輸入該月任一天）"; db["A3"].font = font(CJ, bold=True)
db["C3"] = "=TODAY()"; db["C3"].fill = INPUT_FILL; db["C3"].number_format = "yyyy/mm"; db["C3"].border = BORDER
db["D3"] = "預設為本月；可改成任一日期查看其他月份"; db["D3"].font = font(CJ, size=9, italic=True, color="6B7280")
K = "(YEAR($C$3)*100+MONTH($C$3))"
kpi(db, 5, 1, "學生人數", f'=COUNTA({SL})')
kpi(db, 5, 2, "本月上課堂數", f"=SUMIF(上課紀錄!$J$5:$J${4+NL},{K},上課紀錄!$H$5:$H${4+NL})")
kpi(db, 5, 3, "本月收款", f"=SUMIF(繳費紀錄!$G$5:$G${4+NP},{K},繳費紀錄!$D$5:$D${4+NP})", MONEY)
kpi(db, 5, 4, "本月上課學費收入", f"=SUMIF(上課紀錄!$J$5:$J${4+NL},{K},上課紀錄!$I$5:$I${4+NL})", MONEY)
kpi(db, 5, 5, "剩餘預繳堂數合計", f'=SUMIF(學生名單!$J$5:$J${4+NS},">0")')
kpi(db, 5, 6, "需提醒續費人數", f'=COUNTIF(學生名單!$L$5:$L${4+NS},"提醒續費")+COUNTIF(學生名單!$L$5:$L${4+NS},"已先上課未收費")')
db["A9"] = "剩餘堂數最少的學生"; db["A9"].font = font(CJ, size=13, bold=True, color=DARK)
header_row(db, 10, ["#", "學生", "課程", "剩餘堂數", "最後上課日", "狀態"], cjk=True)
for r in range(5, 5 + NS):
    c = stu.cell(row=r, column=14, value=f'=IF(A{r}="","",J{r}+ROW()/1000)')
    c.font = font(size=8, color="FFFFFF")
stu.column_dimensions["N"].hidden = True
for i in range(8):
    r = 11 + i
    db.cell(row=r, column=1, value=i + 1)
    m = f"MATCH(SMALL(學生名單!$N$5:$N${4+NS},{i+1}),學生名單!$N$5:$N${4+NS},0)"
    for col, src in [(2, "A"), (3, "E"), (4, "J"), (5, "K"), (6, "L")]:
        db.cell(row=r, column=col, value=f'=IFERROR(INDEX(學生名單!${src}$5:${src}${4+NS},{m}),"")')
grid(db, 11, 18, 1, 6, fmt={5: "yyyy/mm/dd"})
db.conditional_formatting.add("A11:F18", FormulaRule(formula=['$F11="已先上課未收費"'], fill=RED_FILL, stopIfTrue=True))
db.conditional_formatting.add("A11:F18", FormulaRule(formula=['$F11="提醒續費"'], fill=AMBER_FILL))
widths(db, {"A": 16, "B": 16, "C": 16, "D": 18, "E": 18, "F": 18})
landscape(db)
wb.save(OUT); print("saved", OUT)
