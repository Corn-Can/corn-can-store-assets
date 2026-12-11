"""接案收入＆勞報單紀錄表 Excel 範本（繁體中文）"""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, PatternFill
from common import *

OUT = sys.argv[1]
D = dt.date
NC, NR = 40, 500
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


def kpi(ws, r, c, label, formula, fmtc=MONEY):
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
st = wb.create_sheet("設定"); log = wb.create_sheet("收入紀錄"); cli = wb.create_sheet("業主總覽")
mon = wb.create_sheet("每月統計"); tax = wb.create_sheet("報稅整理")

howto(hw, "接案收入＆勞報單紀錄表｜使用說明", [
    "## 內容（共 6 張工作表）",
    "使用說明：本頁。",
    "設定：年度、扣繳率、免扣繳門檻、二代健保補充保費費率與門檻、所得類別清單。數字都可以自己改。",
    "收入紀錄：每筆案子／每次給付記一列（500 列）。選所得類別、填給付總額，自動試算代扣所得稅、補充保費與實收金額；追蹤收款狀態、逾期天數、勞報單與扣繳憑單是否收到。",
    "業主總覽：最多 40 個業主／公司。自動統計每個業主的案件數、給付總額、代扣稅、補充保費、實收、未收款與尚未收到的扣繳憑單筆數。",
    "每月統計：依「設定」的年度，1～12 月的給付總額、代扣稅、補充保費、實收與已入帳金額，附長條圖。",
    "報稅整理：年度總覽與依所得類別（9A、9B、50 等）分類的給付總額與已扣繳稅額，方便明年 5 月報稅時和扣繳憑單、財政部所得資料核對。",
    "## 快速開始",
    "1. 先刪除範例資料（選取黃色儲存格 → 按 Delete）。請不要刪除整列或整欄，公式在裡面。",
    "2. 到「設定」確認年度與費率。範本預設值依下方「預設規則」整理，若政府公告調整，直接改設定即可。",
    "3. 到「業主總覽」A 欄輸入常合作的業主名稱，「收入紀錄」的業主欄就能用下拉選單選。",
    "4. 每接一筆案子在「收入紀錄」新增一列：給付日期、業主、案件名稱、所得類別、給付總額（稅前、勞報單上的金額）。",
    "5. 款項入帳後把收款狀態改成「已收款」並填實際收款日；勞報單簽好、隔年收到扣繳憑單時打勾（選「是」）。",
    "## 預設規則（自動試算的依據）",
    "・所得稅扣繳（9A 執行業務報酬、9B 稿費／講演鐘點費等）：境內居住個人按給付額扣繳 10%；每次應扣繳稅額不超過 2,000 元免扣繳（約單次給付 20,000 元以下不扣）。",
    "・二代健保補充保費（9A、9B）：費率 2.11%，單次給付達 20,000 元才扣取，單次上限 1,000 萬元。",
    "・以上整理自財政部國稅局「扣繳規定」說明與衛福部健保署補充保險費說明，製作時點為 2026 年 12 月；實際規定以最新公告為準。",
    "・「50 兼職薪資」「92 其他所得」「開立發票」等類別規則較多或不需扣繳，範本不自動試算（顯示 0），請在「所得稅（手動）」「補充保費（手動）」欄填入勞報單或薪資單上的實際金額。",
    "・若你符合免扣補充保費資格（例如已用該執行業務所得自行投保健保等），或業主實際扣的金額和試算不同，一樣在手動欄填入實際金額（可填 0），手動欄有數字時以手動為準。",
    "## 名詞說明",
    "給付總額：業主應付給你的稅前金額。實收金額 ＝ 給付總額 − 代扣所得稅 − 代扣補充保費。",
    "逾期天數：狀態不是「已收款」且今天已超過預計收款日時顯示，方便追款。",
    "已扣繳稅額：業主已經替你預繳給國稅局的稅，報稅時可抵繳應納稅額。",
    "## 適用軟體",
    "Microsoft Excel 2010 以上（Windows／Mac）、Excel 網頁版、Google 試算表（檔案 → 匯入）、LibreOffice Calc。無巨集。",
    "本範本僅協助整理收入紀錄與試算，不構成稅務或法律建議；報稅請以財政部與健保署公告、扣繳憑單及你自己的申報資料為準。",
    "Made by Corn_Can，限個人使用，請勿轉售檔案。",
], cjk=True)

# ---------- 設定
title(st, "設定", "黃色＝可修改。改這裡會影響所有自動試算。", cjk=True)
rows = [("年度（每月統計、報稅整理用）", 2027, "0"),
        ("所得稅扣繳率（9A／9B）", 0.10, "0%"),
        ("每次應扣繳稅額不超過此金額免扣繳", 2000, MONEY),
        ("補充保費費率", 0.0211, "0.00%"),
        ("補充保費：單次給付達此金額才扣", 20000, MONEY),
        ("補充保費：單次計費上限", 10000000, MONEY),
        ("預設收款天數（預計收款日沒填時用）", 30, "0")]
for i, (k, v, f) in enumerate(rows):
    a = st.cell(row=4 + i, column=1, value=k); b = st.cell(row=4 + i, column=2, value=v)
    a.font = font(CJ, size=11, bold=True); b.font = font(CJ, size=11); b.fill = INPUT_FILL; b.number_format = f
    a.border = b.border = BORDER
st["A13"] = "所得類別清單（下拉選單來源）"; st["A13"].font = font(CJ, size=12, bold=True, color=DARK)
header_row(st, 14, ["所得類別", "自動試算扣繳與補充保費？"], cjk=True)
cats = [("9A 執行業務報酬", "是"), ("9B 稿費／講演／版稅", "是"), ("50 兼職薪資", "否"),
        ("92 其他所得", "否"), ("開立發票（公司／行號）", "否"), ("其他／不需扣繳", "否")]
for i, (k, v) in enumerate(cats):
    st.cell(row=15 + i, column=1, value=k); st.cell(row=15 + i, column=2, value=v)
grid(st, 15, 24, 1, 2, input_cols=(1, 2))
dv_list(st, '"是,否"', "B15:B24")
st["A26"] = "依據：財政部國稅局扣繳規定說明、衛生福利部中央健康保險署補充保險費說明（2026 年 12 月整理）。政府公告調整時請自行修改上方數字。"
st["A26"].font = font(CJ, size=9, italic=True, color="6B7280")
widths(st, {"A": 40, "B": 26})
S_RATE, S_NHI, S_NHIMIN, S_NHIMAX, S_DAYS = "設定!$B$5", "設定!$B$7", "設定!$B$8", "設定!$B$9", "設定!$B$10"
S_TAXMIN = "設定!$B$6"
CATS = "設定!$A$15:$A$24"; CATAUTO = "設定!$B$15:$B$24"

# ---------- 收入紀錄
title(log, "收入紀錄", "每筆給付一列。黃色＝輸入；白色＝自動計算。手動欄留白＝使用自動試算。", cjk=True)
hdr = ["給付日期", "業主／公司", "案件名稱", "所得類別", "給付總額（稅前）", "所得稅（手動）", "代扣所得稅",
       "補充保費（手動）", "代扣補充保費", "實收金額", "收款狀態", "預計收款日", "實際收款日", "提醒",
       "勞報單已簽", "扣繳憑單已收", "備註", "年", "月"]
header_row(log, 4, hdr, cjk=True)
ex = [(D(2027, 1, 5), "森林設計工作室", "品牌 Logo 設計", "9A 執行業務報酬", 36000, None, None, "已收款", D(2027, 2, 4), D(2027, 2, 2), "是", "否", ""),
      (D(2027, 1, 12), "好讀出版社", "譯稿 第 3～5 章", "9B 稿費／講演／版稅", 15000, None, None, "已請款", D(2027, 2, 11), None, "是", "否", "未達門檻不扣"),
      (D(2027, 1, 20), "晨光科技", "官網改版前端開發", "9A 執行業務報酬", 80000, None, 0, "已收款", D(2027, 2, 4), D(2027, 2, 3), "是", "否", "已自行投保，補充保費免扣"),
      (D(2027, 2, 3), "城市文化基金會", "講座講師費", "9B 稿費／講演／版稅", 8000, None, None, "未請款", None, None, "否", "否", ""),
      (D(2027, 2, 10), "森林設計工作室", "名片＋DM 設計", "9A 執行業務報酬", 22000, None, None, "未請款", None, None, "否", "否", "")]
cols_in = [1, 2, 3, 4, 5, 6, 8, 11, 12, 13, 15, 16, 17]
for i, e in enumerate(ex):
    for j, col in enumerate(cols_in):
        if e[j] is not None:
            log.cell(row=5 + i, column=col, value=e[j])
for r in range(5, 5 + NR):
    auto = f'IFERROR(INDEX({CATAUTO},MATCH(D{r},{CATS},0))="是",FALSE)'
    log.cell(row=r, column=7, value=f'=IF(E{r}="","",IF(F{r}<>"",F{r},IF(AND({auto},ROUND(E{r}*{S_RATE},0)>{S_TAXMIN}),ROUND(E{r}*{S_RATE},0),0)))')
    log.cell(row=r, column=9, value=f'=IF(E{r}="","",IF(H{r}<>"",H{r},IF(AND({auto},E{r}>={S_NHIMIN}),ROUND(MIN(E{r},{S_NHIMAX})*{S_NHI},0),0)))')
    log.cell(row=r, column=10, value=f'=IF(E{r}="","",E{r}-G{r}-I{r})')
    log.cell(row=r, column=14, value=f'=IF(E{r}="","",IF(K{r}="已收款","✓ 已入帳",IF(ISNUMBER(L{r}),IF(TODAY()>L{r},"逾期 "&(TODAY()-L{r})&" 天","還有 "&(L{r}-TODAY())&" 天"),IF(ISNUMBER(A{r}),IF(TODAY()>A{r}+{S_DAYS},"逾期 "&(TODAY()-A{r}-{S_DAYS})&" 天（依預設天數）","未設定收款日"),""))))')
    log.cell(row=r, column=18, value=f'=IF(ISNUMBER(A{r}),YEAR(A{r}),"")')
    log.cell(row=r, column=19, value=f'=IF(ISNUMBER(A{r}),MONTH(A{r}),"")')
grid(log, 5, 4 + NR, 1, 19, input_cols=cols_in,
     fmt={1: "yyyy/mm/dd", 5: MONEY, 6: MONEY, 7: MONEY, 8: MONEY, 9: MONEY, 10: MONEY, 12: "yyyy/mm/dd", 13: "yyyy/mm/dd", 18: "0", 19: "0"})
for r in range(5, 5 + NR):
    for c in (18, 19): log.cell(row=r, column=c).font = font(CJ, size=9, color="9CA3AF")
    log.cell(row=r, column=10).font = font(CJ, size=10, bold=True)
dv_list(log, f"={CATS}", f"D5:D{4+NR}")
dv_list(log, '"未請款,已請款,已收款,呆帳／取消"', f"K5:K{4+NR}")
dv_list(log, '"是,否"', f"O5:P{4+NR}")
dv_list(log, f"=業主總覽!$A$5:$A${4+NC}", f"B5:B{4+NR}")
rng = f"A5:Q{4+NR}"
log.conditional_formatting.add(rng, FormulaRule(formula=['LEFT($N5,2)="逾期"'], fill=RED_FILL, stopIfTrue=True))
log.conditional_formatting.add(rng, FormulaRule(formula=['$K5="已收款"'], fill=GREEN_FILL))
log.freeze_panes = "C5"; log.auto_filter.ref = f"A4:S{4+NR}"
widths(log, {"A": 11, "B": 16, "C": 20, "D": 18, "E": 12, "F": 10, "G": 11, "H": 10, "I": 11, "J": 12,
             "K": 10, "L": 11, "M": 11, "N": 16, "O": 9, "P": 9, "Q": 22, "R": 6, "S": 5})
log["A3"] = "綠色＝已收款；紅色＝已逾期未收。手動欄有填數字（含 0）時，以手動金額為準。"
log["A3"].font = font(CJ, size=9, italic=True, color="6B7280")
landscape(log); log.print_title_rows = "4:4"

# ---------- 業主總覽
L = lambda c: f"收入紀錄!${c}$5:${c}${4+NR}"
title(cli, "業主總覽", "A～C 欄輸入業主資料，其餘自動統計（全部年度）。", cjk=True)
header_row(cli, 4, ["業主／公司", "聯絡人／統編", "付款習慣備註", "案件數", "給付總額", "代扣所得稅", "代扣補充保費",
                    "實收金額", "未收款金額", "逾期筆數", "扣繳憑單未收（筆）"], cjk=True)
for i, (a, b, c) in enumerate([("森林設計工作室", "李小姐", "月結 30 天"), ("好讀出版社", "編輯 陳先生", "出刊後付款"),
                               ("晨光科技", "統編 00000000", "驗收後 15 天"), ("城市文化基金會", "活動組", "")]):
    cli.cell(row=5 + i, column=1, value=a); cli.cell(row=5 + i, column=2, value=b); cli.cell(row=5 + i, column=3, value=c)
for r in range(5, 5 + NC):
    k = f'{L("B")},A{r}'
    cli.cell(row=r, column=4, value=f'=IF(A{r}="","",COUNTIF({k}))')
    cli.cell(row=r, column=5, value=f'=IF(A{r}="","",SUMIF({k},{L("E")}))')
    cli.cell(row=r, column=6, value=f'=IF(A{r}="","",SUMIF({k},{L("G")}))')
    cli.cell(row=r, column=7, value=f'=IF(A{r}="","",SUMIF({k},{L("I")}))')
    cli.cell(row=r, column=8, value=f'=IF(A{r}="","",SUMIF({k},{L("J")}))')
    cli.cell(row=r, column=9, value=f'=IF(A{r}="","",SUMIFS({L("J")},{k})-SUMIFS({L("J")},{k},{L("K")},"已收款")-SUMIFS({L("J")},{k},{L("K")},"呆帳／取消"))')
    cli.cell(row=r, column=10, value=f'=IF(A{r}="","",COUNTIFS({k},{L("N")},"逾期*"))')
    cli.cell(row=r, column=11, value=f'=IF(A{r}="","",COUNTIFS({k},{L("P")},"<>是",{L("G")},">0"))')
grid(cli, 5, 4 + NC, 1, 11, input_cols=(1, 2, 3), fmt={c: MONEY for c in range(5, 10)})
cli.conditional_formatting.add(f"A5:K{4+NC}", FormulaRule(formula=['AND($J5<>"",$J5>0)'], fill=RED_FILL))
cli.freeze_panes = "B5"
widths(cli, {"A": 18, "B": 16, "C": 16, "D": 8, "E": 12, "F": 11, "G": 11, "H": 12, "I": 12, "J": 8, "K": 12})
cli["A3"] = "扣繳憑單未收：該業主有代扣所得稅、但「扣繳憑單已收」不是「是」的筆數（通常隔年 1～2 月寄發）。紅色＝有逾期款項。"
cli["A3"].font = font(CJ, size=9, italic=True, color="6B7280")
landscape(cli); cli.print_title_rows = "4:4"

# ---------- 每月統計
title(mon, "每月統計", None, cjk=True)
mon["A2"] = '="年度："&設定!$B$4&"（到「設定」更改）"'; mon["A2"].font = font(CJ, size=11, bold=True, color="6B7280")
header_row(mon, 4, ["月份", "筆數", "給付總額", "代扣所得稅", "代扣補充保費", "實收金額", "已入帳金額"], cjk=True)
Y = "設定!$B$4"
for m in range(1, 13):
    r = 4 + m
    mon.cell(row=r, column=1, value=f"{m} 月")
    cond = f'{L("R")},{Y},{L("S")},{m}'
    mon.cell(row=r, column=2, value=f'=COUNTIFS({cond})')
    mon.cell(row=r, column=3, value=f'=SUMIFS({L("E")},{cond})')
    mon.cell(row=r, column=4, value=f'=SUMIFS({L("G")},{cond})')
    mon.cell(row=r, column=5, value=f'=SUMIFS({L("I")},{cond})')
    mon.cell(row=r, column=6, value=f'=SUMIFS({L("J")},{cond})')
    mon.cell(row=r, column=7, value=f'=SUMIFS({L("J")},{cond},{L("K")},"已收款")')
mon.cell(row=17, column=1, value="全年合計")
for c in range(2, 8):
    col = "ABCDEFG"[c - 1]
    mon.cell(row=17, column=c, value=f"=SUM({col}5:{col}16)")
grid(mon, 5, 17, 1, 7, fmt={c: MONEY for c in range(3, 8)})
for c in range(1, 8):
    mon.cell(row=17, column=c).font = font(CJ, size=10, bold=True); mon.cell(row=17, column=c).fill = CORN_FILL
mon["A19"] = "以「給付日期」歸月；已入帳金額＝該月給付、目前狀態為「已收款」的實收金額。"
mon["A19"].font = font(CJ, size=9, italic=True, color="6B7280")
ch = BarChart(); ch.title = "每月給付總額與實收"; ch.y_axis.title = "元"; ch.height = 8; ch.width = 18
ch.add_data(Reference(mon, min_col=3, min_row=4, max_row=16), titles_from_data=True)
ch.add_data(Reference(mon, min_col=6, min_row=4, max_row=16), titles_from_data=True)
ch.set_categories(Reference(mon, min_col=1, min_row=5, max_row=16))
mon.add_chart(ch, "I4")
widths(mon, {"A": 10, "B": 8, "C": 13, "D": 12, "E": 13, "F": 13, "G": 13})
landscape(mon)

# ---------- 報稅整理
title(tax, "報稅整理", None, cjk=True)
tax["A2"] = '="年度："&設定!$B$4&"　｜　依給付日期統計，報稅時請與扣繳憑單及財政部所得資料核對"'
tax["A2"].font = font(CJ, size=10, italic=True, color="6B7280")
yc = f'{L("R")},{Y}'
kpi(tax, 4, 1, "年度給付總額", f'=SUMIFS({L("E")},{yc})')
kpi(tax, 4, 2, "已扣繳所得稅\n（可抵繳）", f'=SUMIFS({L("G")},{yc})')
kpi(tax, 4, 3, "已扣補充保費", f'=SUMIFS({L("I")},{yc})')
kpi(tax, 4, 4, "年度實收", f'=SUMIFS({L("J")},{yc})')
kpi(tax, 4, 5, "未收款\n（全部年度）", f'=SUMIFS({L("J")},{L("E")},"<>",{L("K")},"<>已收款",{L("K")},"<>呆帳／取消")')
kpi(tax, 4, 6, "扣繳憑單\n未收筆數", f'=COUNTIFS({yc},{L("G")},">0",{L("P")},"<>是")', "0")
header_row(tax, 8, ["所得類別", "筆數", "給付總額", "已扣繳所得稅", "已扣補充保費", "實收金額"], cjk=True)
for i in range(10):
    r = 9 + i
    tax.cell(row=r, column=1, value=f'=IF(設定!$A${15+i}="","",設定!$A${15+i})')
    cond = f'{yc},{L("D")},A{r}'
    tax.cell(row=r, column=2, value=f'=IF(A{r}="","",COUNTIFS({cond}))')
    tax.cell(row=r, column=3, value=f'=IF(A{r}="","",SUMIFS({L("E")},{cond}))')
    tax.cell(row=r, column=4, value=f'=IF(A{r}="","",SUMIFS({L("G")},{cond}))')
    tax.cell(row=r, column=5, value=f'=IF(A{r}="","",SUMIFS({L("I")},{cond}))')
    tax.cell(row=r, column=6, value=f'=IF(A{r}="","",SUMIFS({L("J")},{cond}))')
tax.cell(row=19, column=1, value="合計")
for c in range(2, 7):
    col = "ABCDEF"[c - 1]
    tax.cell(row=19, column=c, value=f"=SUM({col}9:{col}18)")
grid(tax, 9, 19, 1, 6, fmt={c: MONEY for c in range(3, 7)})
for c in range(1, 7):
    tax.cell(row=19, column=c).font = font(CJ, size=10, bold=True); tax.cell(row=19, column=c).fill = CORN_FILL
notes = ["## 報稅前確認清單",
         "□ 每筆有扣稅的收入都收到扣繳憑單（「扣繳憑單未收筆數」為 0）",
         "□ 扣繳憑單上的給付總額、扣繳稅額與本表一致；不一致時先和業主確認",
         "□ 9A 執行業務所得可依規定減除必要費用（例如財政部公告的費用標準或帳簿憑證），請依你的職業別查詢最新公告",
         "□ 稿費、版稅、講演鐘點費等有法定免稅額度，申報時請查詢最新規定",
         "□ 已扣的補充保費不是所得稅，不能抵繳所得稅",
         "本表為收入紀錄與試算工具，不構成稅務建議；申報結果以財政部報稅系統與相關公告為準。"]
for i, t in enumerate(notes):
    c = tax.cell(row=21 + i, column=1, value=t[3:] if t.startswith("## ") else t)
    c.font = font(CJ, size=12 if t.startswith("## ") else 10, bold=t.startswith("## "), color=DARK)
    tax.merge_cells(start_row=21 + i, start_column=1, end_row=21 + i, end_column=6)
    c.alignment = Alignment(wrap_text=True, vertical="center"); tax.row_dimensions[21 + i].height = 22
widths(tax, {"A": 22, "B": 16, "C": 16, "D": 16, "E": 16, "F": 16})
landscape(tax)

wb.active = 0
import os
if os.environ.get('PREVIEW'):
    for k, v in {'收入紀錄': 'A1:Q14', '業主總覽': 'A1:K12', '每月統計': 'A1:R19', '報稅整理': 'A1:F27', '設定': 'A1:B26', '使用說明': 'A1:A35'}.items(): wb[k].print_area = v
wb.save(OUT)
print("saved", OUT)
