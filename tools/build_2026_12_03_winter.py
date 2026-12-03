"""寒假作息＆學習計畫表（繁中）."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.styles import Alignment
from openpyxl.chart import BarChart, Reference
from common import *

OUT = sys.argv[1]
D = dt.date; T = dt.time
ND, NH, NR, NX = 40, 80, 100, 60
CJ = True
wb = Workbook()
hw = wb.active; hw.title = "使用說明"
howto(hw, "寒假作息＆學習計畫表－使用說明", [
    "## 這份表格可以做什麼",
    "給國小、國中孩子和家長一起用的寒假計畫表：每天打卡（起床、作業、閱讀、運動、家事、3C 時間）自動算點數，寒假作業清單會提醒快到期／已逾期，還有閱讀紀錄、點數兌換獎勵，以及寒假倒數與完成度總覽。",
    "淺黃色格子是給你填寫的；白色格子是公式，請不要覆蓋。",
    "## 1. 設定",
    "填入孩子的名字、寒假第一天、寒假最後一天、開學日。預設為 115 學年度多數媒體整理的日期：2027/1/21 起放寒假、2027/2/11 開學。各縣市、各校實際日期可能不同，請以學校行事曆為準並自行修改。",
    "春節連假預設為 2027/2/4～2/10（依人事行政總處公布的 116 年辦公日曆表），打卡表會自動標示「春節」。",
    "可調整：每日目標點數、閱讀目標分鐘數、作業科目清單、獎勵清單與所需點數。",
    "## 2. 每日打卡",
    "日期會依寒假起訖自動產生（最多 40 天）。每天在「寫作業、運動、做家事、整理房間書包、3C 不超時」欄位用下拉選單選「✔」，閱讀欄填今天讀了幾分鐘。",
    "計分方式：每打一個 ✔ 得 1 點，閱讀達到目標分鐘數再得 1 點，每天最多 6 點。當日點數達到「每日目標點數」就會顯示「達標」。",
    "## 3. 寒假作業",
    "把學校發的寒假作業一項項列出來，填上預計完成日。狀態選「未開始／進行中／已完成」，表格會自動提醒「快到期」（3 天內）或「已逾期」。",
    "## 4. 閱讀紀錄",
    "記錄讀過的書：書名、作者、頁數、喜歡程度與一句話心得，寒假結束可以拿來寫閱讀心得。",
    "## 5. 點數兌換",
    "孩子想換獎勵時，在這裡登記日期和獎勵項目，所需點數會自動帶入，總覽會算出剩餘點數。剩餘點數不夠時會顯示提醒。",
    "## 6. 總覽",
    "寒假倒數、已打卡天數、達標天數、累計／已兌換／剩餘點數、作業完成率、閱讀總分鐘，以及每週點數長條圖。",
    "## 小提醒",
    "範例資料僅供示範，選取淺黃色格子按 Delete 即可清除；請勿整列刪除，以免公式錯誤。",
    "適用 Microsoft Excel 2010 以上（Windows／Mac）、Excel 網頁版、Google 試算表、LibreOffice Calc。",
    "Corn_Can 製作，僅限個人／家庭使用，請勿轉售或分享檔案。",
], cjk=CJ)

st = wb.create_sheet("設定")
title(st, "設定", "日期以學校公告為準，可自行修改。", cjk=CJ)
opts = [("孩子名字", "小安", None), ("寒假第一天", D(2027, 1, 21), "yyyy/m/d"), ("寒假最後一天", D(2027, 2, 10), "yyyy/m/d"),
        ("開學日", D(2027, 2, 11), "yyyy/m/d"), ("春節連假開始", D(2027, 2, 4), "yyyy/m/d"), ("春節連假結束", D(2027, 2, 10), "yyyy/m/d"),
        ("每日目標點數", 4, None), ("閱讀目標（分鐘／天）", 30, None)]
for i, (k, v, f) in enumerate(opts):
    a = st.cell(4 + i, 1, k); a.font = font(CJ, bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = st.cell(4 + i, 2, v); b.fill = INPUT_FILL; b.border = BORDER; b.font = font(CJ)
    if f: b.number_format = f
header_row(st, 3, ["項目", "內容"], cjk=CJ)
header_row(st, 3, ["作業科目"], cjk=CJ, start_col=4)
header_row(st, 3, ["獎勵項目", "所需點數"], cjk=CJ, start_col=6)
subs = ["國語", "數學", "英語", "自然", "社會", "藝術", "學習單", "其他"] + [""] * 4
rews = [("多玩 30 分鐘遊戲", 10), ("挑一本新書", 20), ("週末吃想吃的餐廳", 30), ("一起去看電影", 40), ("一天不用做家事", 15)] + [(None, None)] * 7
for i in range(12):
    c = st.cell(4 + i, 4, subs[i] or None); c.fill = INPUT_FILL; c.border = BORDER; c.font = font(CJ)
    for j, x in enumerate(rews[i]):
        c = st.cell(4 + i, 6 + j, x); c.fill = INPUT_FILL; c.border = BORDER; c.font = font(CJ)
widths(st, {"A": 22, "B": 14, "C": 3, "D": 12, "E": 3, "F": 22, "G": 10})
S0, S1, SNY0, SNY1, GOAL, RGOAL = "設定!$B$5", "設定!$B$6", "設定!$B$8", "設定!$B$9", "設定!$B$10", "設定!$B$11"
SUBJ, REW, REWP = "設定!$D$4:$D$15", "設定!$F$4:$F$15", "設定!$G$4:$G$15"

dk = wb.create_sheet("每日打卡")
dk["A1"] = '=設定!$B$4&" 的寒假每日打卡"'; dk["A1"].font = font(CJ, size=18, bold=True, color=DARK); dk.row_dimensions[1].height = 30
dk["A2"] = '="每個 ✔ 得 1 點，閱讀達 "&設定!$B$11&" 分鐘再得 1 點；每日目標 "&設定!$B$10&" 點"'
dk["A2"].font = font(CJ, size=10, italic=True, color="6B7280")
heads = ["日期", "星期", "特別", "起床時間", "寫作業", "閱讀(分鐘)", "運動", "做家事", "整理房間書包", "3C 不超時", "當日點數", "達標", "今天的心情／備註"]
header_row(dk, 4, heads, cjk=CJ)
samp = [(T(7, 30), "✔", 40, "✔", "✔", "✔", "✔", "第一天放假！"), (T(8, 0), "✔", 20, None, "✔", "✔", None, None),
        (T(8, 15), "✔", 35, "✔", None, "✔", "✔", "去公園騎腳踏車"), (T(9, 0), None, 15, "✔", "✔", None, None, "和表哥玩"),
        (T(7, 45), "✔", 30, "✔", "✔", "✔", "✔", None)]
for i in range(ND):
    r = 5 + i
    dk.cell(r, 1, f'=IF({S0}+{i}<={S1},{S0}+{i},"")').number_format = "m/d"
    dk.cell(r, 2, f'=IF(A{r}="","",MID("日一二三四五六",WEEKDAY(A{r}),1))')
    dk.cell(r, 3, f'=IF(A{r}="","",IF(AND(A{r}>={SNY0},A{r}<={SNY1}),"春節",IF(OR(WEEKDAY(A{r})=1,WEEKDAY(A{r})=7),"週末","")))')
    v = samp[i] if i < len(samp) else (None,) * 8
    for j, x in zip((4, 5, 6, 7, 8, 9, 10, 13), v):
        c = dk.cell(r, j, x); c.fill = INPUT_FILL
    dk.cell(r, 4).number_format = "h:mm"
    dk.cell(r, 11, f'=IF(A{r}="","",COUNTIF(E{r},"✔")+COUNTIF(G{r}:J{r},"✔")+IF(N(F{r})>={RGOAL},1,0))')
    dk.cell(r, 12, f'=IF(OR(A{r}="",K{r}=0),"",IF(K{r}>={GOAL},"達標",""))')
    for col in range(1, 14):
        c = dk.cell(r, col); c.border = BORDER; c.alignment = Alignment(horizontal="center" if col < 13 else "left")
        if c.font.name != "Microsoft JhengHei": c.font = font(CJ)
L = 4 + ND
dv = DataValidation(type="list", formula1='"✔"', allow_blank=True); dk.add_data_validation(dv)
dv.add(f"E5:E{L}"); dv.add(f"G5:J{L}")
dk.conditional_formatting.add(f"A5:M{L}", FormulaRule(formula=['$C5="春節"'], fill=PatternFill("solid", fgColor="FDE2E2")))
dk.conditional_formatting.add(f"L5:L{L}", FormulaRule(formula=['$L5="達標"'], fill=GREEN_FILL, font=Font(bold=True, color="166534")))
dk.conditional_formatting.add(f"K5:K{L}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=6, color="F2C14E"))
widths(dk, {"A": 8, "B": 6, "C": 7, "D": 10, "E": 9, "F": 11, "G": 8, "H": 8, "I": 13, "J": 10, "K": 10, "L": 7, "M": 26})
dk.freeze_panes = "A5"; landscape(dk)

hk = wb.create_sheet("寒假作業")
title(hk, "寒假作業清單", "把學校發的作業一項項列出來，完成就把狀態改成「已完成」。", cjk=CJ)
header_row(hk, 4, ["科目", "作業內容", "份量", "預計完成日", "狀態", "剩餘天數", "提醒", "備註"], cjk=CJ)
hws = [("國語", "寒假作業簿", "全本", D(2027, 2, 5), "進行中", None), ("數學", "數學練習卷", "6 張", D(2027, 1, 31), "已完成", "每天 1 張"),
       ("英語", "單字抄寫 Unit 1–3", "3 頁", D(2027, 1, 28), "未開始", None), ("自然", "觀察日記", "3 篇", D(2027, 2, 8), "未開始", None),
       ("學習單", "春節習俗學習單", "1 張", D(2027, 2, 10), "未開始", "過年時完成")]
for i in range(NH):
    r = 5 + i
    v = hws[i] if i < len(hws) else (None,) * 6
    for j, x in zip((1, 2, 3, 4, 5, 8), v):
        c = hk.cell(r, j, x); c.fill = INPUT_FILL; c.font = font(CJ)
    hk.cell(r, 4).number_format = "yyyy/m/d"
    hk.cell(r, 6, f'=IF(OR(B{r}="",NOT(ISNUMBER(D{r})),E{r}="已完成"),"",D{r}-TODAY())')
    hk.cell(r, 7, f'=IF(B{r}="","",IF(E{r}="已完成","完成",IF(NOT(ISNUMBER(D{r})),"",IF(D{r}<TODAY(),"已逾期",IF(D{r}-TODAY()<=3,"快到期","")))))')
    for col in range(1, 9):
        c = hk.cell(r, col); c.border = BORDER
        if c.font.name != "Microsoft JhengHei": c.font = font(CJ)
dv = DataValidation(type="list", formula1=SUBJ, allow_blank=True); hk.add_data_validation(dv); dv.add(f"A5:A{4+NH}")
dv = DataValidation(type="list", formula1='"未開始,進行中,已完成"', allow_blank=True); hk.add_data_validation(dv); dv.add(f"E5:E{4+NH}")
rg = f"G5:G{4+NH}"
hk.conditional_formatting.add(rg, FormulaRule(formula=['G5="已逾期"'], fill=RED_FILL))
hk.conditional_formatting.add(rg, FormulaRule(formula=['G5="快到期"'], fill=AMBER_FILL))
hk.conditional_formatting.add(rg, FormulaRule(formula=['G5="完成"'], fill=GREEN_FILL))
widths(hk, {"A": 10, "B": 26, "C": 10, "D": 13, "E": 10, "F": 10, "G": 10, "H": 22})
hk.freeze_panes = "A5"; landscape(hk)

rd = wb.create_sheet("閱讀紀錄")
title(rd, "閱讀紀錄", "讀完一本就記一筆，寒假結束寫心得超方便。", cjk=CJ)
header_row(rd, 4, ["讀完日期", "書名", "作者", "頁數", "喜歡程度", "一句話心得"], cjk=CJ)
bks = [(D(2027, 1, 23), "（範例）我的第一本科學漫畫", "（範例作者）", 120, "★★★★", "原來彩虹是這樣形成的"),
       (D(2027, 1, 26), "（範例）小狗的冒險故事", "（範例作者）", 86, "★★★★★", "最喜歡結局"),
       (D(2027, 1, 30), "（範例）台灣節慶繪本", "（範例作者）", 40, "★★★", "知道了元宵節的由來")]
for i in range(NR):
    r = 5 + i
    v = bks[i] if i < len(bks) else (None,) * 6
    for j, x in enumerate(v):
        c = rd.cell(r, j + 1, x); c.fill = INPUT_FILL; c.border = BORDER; c.font = font(CJ)
    rd.cell(r, 1).number_format = "yyyy/m/d"
dv = DataValidation(type="list", formula1='"★,★★,★★★,★★★★,★★★★★"', allow_blank=True); rd.add_data_validation(dv); dv.add(f"E5:E{4+NR}")
widths(rd, {"A": 12, "B": 30, "C": 16, "D": 8, "E": 12, "F": 36}); rd.freeze_panes = "A5"; landscape(rd)

ex = wb.create_sheet("點數兌換")
title(ex, "點數兌換紀錄", "獎勵項目與所需點數可在「設定」修改。", cjk=CJ)
header_row(ex, 4, ["兌換日期", "獎勵項目", "使用點數", "兌換後剩餘", "備註"], cjk=CJ)
exs = [(D(2027, 1, 25), "多玩 30 分鐘遊戲", None)]
for i in range(NX):
    r = 5 + i
    v = exs[i] if i < len(exs) else (None,) * 3
    for j, x in zip((1, 2, 5), v):
        c = ex.cell(r, j, x); c.fill = INPUT_FILL; c.font = font(CJ)
    ex.cell(r, 1).number_format = "yyyy/m/d"
    ex.cell(r, 3, f'=IF(B{r}="","",IFERROR(INDEX({REWP},MATCH(B{r},{REW},0)),0))')
    ex.cell(r, 4, f'=IF(B{r}="","",SUM(每日打卡!$K$5:$K${L})-SUM($C$5:C{r}))')
    for col in range(1, 6):
        c = ex.cell(r, col); c.border = BORDER
        if c.font.name != "Microsoft JhengHei": c.font = font(CJ)
dv = DataValidation(type="list", formula1=REW, allow_blank=True); ex.add_data_validation(dv); dv.add(f"B5:B{4+NX}")
ex.conditional_formatting.add(f"D5:D{4+NX}", FormulaRule(formula=['AND(ISNUMBER(D5),D5<0)'], fill=RED_FILL))
widths(ex, {"A": 12, "B": 24, "C": 10, "D": 12, "E": 26}); ex.freeze_panes = "A5"

ov = wb.create_sheet("總覽", 1)
ov["A1"] = '=設定!$B$4&" 的寒假總覽"'; ov["A1"].font = font(CJ, size=18, bold=True, color=DARK); ov.row_dimensions[1].height = 30
ov["A2"] = '="寒假 "&TEXT(設定!$B$5,"m/d")&"～"&TEXT(設定!$B$6,"m/d")&"，"&TEXT(設定!$B$7,"m/d")&" 開學"'
ov["A2"].font = font(CJ, size=10, italic=True, color="6B7280")
DK = f"每日打卡!$K$5:$K${L}"
kp = [("寒假共幾天", f"={S1}-{S0}+1", "0"), ("已經過了幾天", f"=MAX(0,MIN(TODAY(),{S1})-{S0}+1)", "0"),
      ("距離開學還有（天）", "=MAX(0,設定!$B$7-TODAY())", "0"), ("已打卡天數", f'=COUNTIF({DK},">0")', "0"),
      ("達標天數", f'=COUNTIF(每日打卡!$L$5:$L${L},"達標")', "0"), ("累計點數", f"=SUM({DK})", "0"),
      ("已兌換點數", f"=SUM(點數兌換!$C$5:$C${4+NX})", "0"), ("剩餘點數", "=B11-B12", "0"),
      ("寒假作業完成率", f'=IF(COUNTA(寒假作業!$B$5:$B${4+NH})=0,0,COUNTIF(寒假作業!$E$5:$E${4+NH},"已完成")/COUNTA(寒假作業!$B$5:$B${4+NH}))', "0%"),
      ("作業已逾期項目", f'=COUNTIF(寒假作業!$G$5:$G${4+NH},"已逾期")', "0"),
      ("閱讀總分鐘", f"=SUM(每日打卡!$F$5:$F${L})", "#,##0"), ("讀完幾本書", f'=COUNTA(閱讀紀錄!$B$5:$B${4+NR})', "0")]
header_row(ov, 5, ["項目", "數字"], cjk=CJ)
for i, (k, f, nf) in enumerate(kp):
    r = 6 + i
    a = ov.cell(r, 1, k); a.font = font(CJ, bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = ov.cell(r, 2, f); b.font = font(CJ, bold=True, size=13); b.border = BORDER; b.number_format = nf; b.alignment = Alignment(horizontal="center")
ov.conditional_formatting.add("B13", FormulaRule(formula=["B13<0"], fill=RED_FILL))
header_row(ov, 5, ["週次", "日期範圍", "點數", "達標天數"], cjk=CJ, start_col=4)
for w in range(6):
    r = 6 + w
    lo = f"{S0}+{7*w}"; hi = f"{S0}+{7*w+6}"
    vals = [f"第 {w+1} 週",
            f'=IF({lo}>{S1},"",TEXT({lo},"m/d")&"～"&TEXT(MIN({hi},{S1}),"m/d"))',
            f'=IF({lo}>{S1},0,SUMIFS({DK},每日打卡!$A$5:$A${L},">="&{lo},每日打卡!$A$5:$A${L},"<="&{hi}))',
            f'=IF({lo}>{S1},0,COUNTIFS(每日打卡!$L$5:$L${L},"達標",每日打卡!$A$5:$A${L},">="&{lo},每日打卡!$A$5:$A${L},"<="&{hi}))']
    for j, v in enumerate(vals):
        c = ov.cell(r, 4 + j, v); c.border = BORDER; c.font = font(CJ); c.alignment = Alignment(horizontal="center")
ch = BarChart(); ch.title = "每週點數"; ch.y_axis.title = "點數"; ch.legend = None; ch.height = 7; ch.width = 12
ch.add_data(Reference(ov, min_col=6, min_row=5, max_row=11), titles_from_data=True)
ch.set_categories(Reference(ov, min_col=4, min_row=6, max_row=11))
ch.series[0].graphicalProperties.solidFill = "F2C14E"
ov.add_chart(ch, "D14")
widths(ov, {"A": 22, "B": 12, "C": 3, "D": 10, "E": 16, "F": 10, "G": 10})
landscape(ov)
for s in wb.worksheets: s.sheet_view.showGridLines = False
wb.save(OUT)
