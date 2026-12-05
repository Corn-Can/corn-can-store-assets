"""寶寶育兒紀錄表（繁體中文）."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment
from common import *

C = True
OUT = sys.argv[1]
D, T = dt.date, dt.time
NL, NG, NV, NE = 3000, 120, 150, 1000
L1, LL = 5, 5 + NL - 1
wb = Workbook()
hw = wb.active; hw.title = "使用說明"
howto(hw, "寶寶育兒紀錄表 – 使用說明", [
    "## 這個檔案可以做什麼",
    "把寶寶每天的喝奶、睡覺、換尿布記下來，自動算出每天喝奶次數與總奶量、睡眠總時數、濕尿布與便便次數；另外記錄身高體重頭圍、看診／疫苗／健檢紀錄與下次預約倒數，以及育兒花費。",
    "淺黃色格子是輸入欄位；白色格子是公式，請不要直接覆蓋。",
    "## 1. 設定",
    "填入寶寶名字與出生日期（用來自動算月齡）。",
    "## 2. 每日紀錄",
    "每件事記一列：日期、開始時間、項目（下拉選單：母乳親餵、瓶餵母乳、配方奶、副食品、睡覺、濕尿布、便便、洗澡、其他）。",
    "喝奶請填奶量（ml）；親餵可填分鐘數；睡覺請填「結束時間」，睡眠時數會自動計算（跨過半夜也可以，例如 22:30 睡到 03:10）。半夜的睡眠請記在「開始睡的那天」。",
    "最多可記 3,000 筆（大約 3～4 個月），需要更多時可另存一份新檔接著記。",
    "## 3. 每日統計",
    "在 B4 輸入要查看的「最後一天」，會列出包含那天在內的最近 14 天：餵奶次數、總奶量、親餵分鐘、副食品次數、睡眠總時數、濕尿布、便便次數與紀錄筆數，最下方是「有紀錄的日子」的平均，方便看診時給醫師參考。",
    "## 4. 成長紀錄",
    "填入測量日期、身高、體重、頭圍，月齡會自動算出，並有體重變化折線圖（圖表顯示前 36 筆測量）。",
    "## 5. 看診與疫苗",
    "記錄打疫苗、兒童健檢、看診的日期、項目與院所；填入「下次預約日」會自動倒數天數，7 天內會標示提醒。疫苗與健檢的時程請以「兒童健康手冊」與醫師指示為準，本表不提供醫療建議。",
    "## 6. 育兒支出",
    "記錄尿布、奶粉、衣物等花費。右側輸入年份即可看到各類別 1～12 月的支出統計。",
    "## 小提醒",
    "範例資料只是示範，選取黃色格子按 Delete 即可清空；請不要刪除整列或整欄，以免公式錯誤。",
    "本表為記錄工具，不是醫療建議；寶寶健康狀況請諮詢醫師。",
    "適用：Microsoft Excel 2010 以上（Windows／Mac）、Excel 網頁版、Google 試算表、LibreOffice Calc。",
    "Corn_Can 製作。僅供個人使用，請勿轉售或分享檔案。",
], cjk=C)

# 設定
st = wb.create_sheet("設定")
title(st, "設定", "填入寶寶基本資料。", cjk=C)
for i, (k, v, f) in enumerate([("寶寶名字", "小米", None), ("出生日期", D(2026, 10, 20), "yyyy/m/d"),
                               ("今天日期（自動）", "=TODAY()", "yyyy/m/d")]):
    a = st.cell(4 + i, 1, k); a.font = font(C, bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = st.cell(4 + i, 2, v); b.border = BORDER; b.font = font(C)
    if i < 2: b.fill = INPUT_FILL
    if f: b.number_format = f
st["A7"] = "目前月齡"; st["A7"].font = font(C, bold=True); st["A7"].fill = CORN_FILL; st["A7"].border = BORDER
st["B7"] = '=IF(ISNUMBER(B5),DATEDIF(B5,B6,"m")&" 個月 "&(B6-EDATE(B5,DATEDIF(B5,B6,"m")))&" 天","")'
st["A8"] = "出生第幾天"; st["A8"].font = font(C, bold=True); st["A8"].fill = CORN_FILL; st["A8"].border = BORDER
st["B8"] = '=IF(ISNUMBER(B5),B6-B5+1,"")'
for r in (7, 8): st.cell(r, 2).border = BORDER; st.cell(r, 2).font = font(C, bold=True)
widths(st, {"A": 20, "B": 22})

# 每日紀錄
lg = wb.create_sheet("每日紀錄")
title(lg, "每日紀錄", "一件事一列。睡覺請填結束時間；半夜睡眠記在開始睡的那天。", cjk=C)
header_row(lg, 4, ["日期", "開始時間", "項目", "奶量 (ml)", "親餵 (分鐘)", "結束時間（睡覺）", "睡眠時數", "餵奶", "備註"], cjk=C)
TYPES = ["母乳親餵", "瓶餵母乳", "配方奶", "副食品", "睡覺", "濕尿布", "便便", "洗澡", "其他"]
dv = DataValidation(type="list", formula1='"' + ",".join(TYPES) + '"', allow_blank=True); lg.add_data_validation(dv)
dv.add("C%d:C%d" % (L1, LL))
d1, d2 = D(2026, 12, 4), D(2026, 12, 5)
sample = [(d1, T(6, 30), "配方奶", 120, None, None, ""), (d1, T(7, 0), "濕尿布", None, None, None, ""),
          (d1, T(9, 15), "母乳親餵", None, 15, None, "左右各 7～8 分鐘"), (d1, T(10, 0), "睡覺", None, None, T(11, 40), ""),
          (d1, T(12, 0), "瓶餵母乳", 100, None, None, ""), (d1, T(13, 10), "便便", None, None, None, "黃色軟便"),
          (d1, T(15, 30), "配方奶", 130, None, None, ""), (d1, T(19, 0), "洗澡", None, None, None, ""),
          (d1, T(21, 30), "配方奶", 140, None, None, ""), (d1, T(22, 0), "睡覺", None, None, T(3, 10), "半夜醒一次"),
          (d2, T(3, 20), "配方奶", 90, None, None, ""), (d2, T(3, 40), "睡覺", None, None, T(7, 5), "")]
for i in range(NL):
    r = L1 + i
    for c in (1, 2, 3, 4, 5, 6, 9):
        lg.cell(r, c).fill = INPUT_FILL
    if i < len(sample):
        for c, v in zip((1, 2, 3, 4, 5, 6, 9), sample[i]):
            if v not in (None, ""): lg.cell(r, c, v)
    lg.cell(r, 1).number_format = "yyyy/m/d"; lg.cell(r, 2).number_format = "hh:mm"; lg.cell(r, 6).number_format = "hh:mm"
    lg.cell(r, 7, '=IF(AND(C%d="睡覺",ISNUMBER(B%d),ISNUMBER(F%d)),ROUND(MOD(F%d-B%d,1)*24,2),"")' % (r, r, r, r, r))
    lg.cell(r, 8, '=IF(OR(C%d="母乳親餵",C%d="瓶餵母乳",C%d="配方奶"),1,"")' % (r, r, r))
    lg.cell(r, 7).number_format = "0.0"
    for c in range(1, 10):
        lg.cell(r, c).border = BORDER; lg.cell(r, c).font = font(C)
widths(lg, {"A": 12, "B": 10, "C": 12, "D": 10, "E": 11, "F": 18, "G": 10, "H": 7, "I": 26})
lg.freeze_panes = "A5"

# 每日統計
ds = wb.create_sheet("每日統計", 1)
title(ds, "每日統計（最近 14 天）", "在 B4 輸入要看的最後一天，下方自動列出 14 天統計。", cjk=C)
ds["A4"] = "最後一天"; ds["A4"].font = font(C, bold=True); ds["A4"].fill = GREY_FILL; ds["A4"].border = BORDER
ds["B4"] = D(2026, 12, 5); ds["B4"].fill = INPUT_FILL; ds["B4"].number_format = "yyyy/m/d"; ds["B4"].border = BORDER
ds["C4"] = '="寶寶："&設定!B4'; ds["C4"].font = font(C, bold=True)
header_row(ds, 6, ["日期", "星期", "餵奶次數", "總奶量 (ml)", "親餵 (分鐘)", "副食品次數", "睡眠總時數", "濕尿布", "便便", "紀錄筆數"], cjk=C)
A, Cc = "每日紀錄!$A$%d:$A$%d" % (L1, LL), "每日紀錄!$C$%d:$C$%d" % (L1, LL)
col = lambda x: "每日紀錄!$%s$%d:$%s$%d" % (x, L1, x, LL)
for i in range(14):
    r = 7 + i
    ds.cell(r, 1, "=IF(ISNUMBER($B$4),$B$4-%d,\"\")" % (13 - i)).number_format = "m/d"
    ds.cell(r, 2, '=IF(A%d="","",CHOOSE(WEEKDAY(A%d),"日","一","二","三","四","五","六"))' % (r, r))
    ds.cell(r, 3, '=IF(A%d="","",SUMIFS(%s,%s,A%d))' % (r, col("H"), A, r))
    ds.cell(r, 4, '=IF(A%d="","",SUMIFS(%s,%s,A%d))' % (r, col("D"), A, r))
    ds.cell(r, 5, '=IF(A%d="","",SUMIFS(%s,%s,A%d))' % (r, col("E"), A, r))
    ds.cell(r, 6, '=IF(A%d="","",COUNTIFS(%s,A%d,%s,"副食品"))' % (r, A, r, Cc))
    ds.cell(r, 7, '=IF(A%d="","",SUMIFS(%s,%s,A%d))' % (r, col("G"), A, r)).number_format = "0.0"
    ds.cell(r, 8, '=IF(A%d="","",COUNTIFS(%s,A%d,%s,"濕尿布"))' % (r, A, r, Cc))
    ds.cell(r, 9, '=IF(A%d="","",COUNTIFS(%s,A%d,%s,"便便"))' % (r, A, r, Cc))
    ds.cell(r, 10, '=IF(A%d="","",COUNTIF(%s,A%d))' % (r, A, r))
    for c in range(1, 11):
        ds.cell(r, c).border = BORDER; ds.cell(r, c).font = font(C); ds.cell(r, c).alignment = Alignment(horizontal="center")
r = 21
ds.cell(r, 1, "有紀錄日平均").font = font(C, bold=True); ds.cell(r, 1).fill = CORN_FILL
for c in range(3, 10):
    L = "ABCDEFGHI"[c - 1]
    ds.cell(r, c, '=IF(COUNTIF($J$7:$J$20,">0")=0,"",ROUND(AVERAGEIFS(%s7:%s20,$J$7:$J$20,">0"),1))' % (L, L)).font = font(C, bold=True)
    ds.cell(r, c).fill = CORN_FILL
for c in range(1, 11): ds.cell(r, c).border = BORDER; ds.cell(r, c).alignment = Alignment(horizontal="center")
ds.conditional_formatting.add("A7:J20", FormulaRule(formula=['$A7=TODAY()'], fill=BLUE_FILL))
widths(ds, {"A": 12, "B": 12, "C": 11, "D": 13, "E": 12, "F": 12, "G": 13, "H": 10, "I": 9, "J": 10})

# 成長紀錄
gr = wb.create_sheet("成長紀錄")
title(gr, "成長紀錄", "身高、體重、頭圍。月齡依設定的出生日期自動計算。", cjk=C)
header_row(gr, 4, ["測量日期", "月齡", "身高 (cm)", "體重 (kg)", "頭圍 (cm)", "體重變化 (kg)", "測量地點／備註"], cjk=C)
gs = [(D(2026, 10, 20), 50.5, 3.2, 34.5, "出生"), (D(2026, 10, 27), 51, 3.1, 34.8, "出院後回診"),
      (D(2026, 11, 20), 54.2, 4.3, 37, "1 個月健檢"), (D(2026, 12, 5), 56, 4.9, 38, "居家量測")]
for i in range(NG):
    r = 5 + i
    for c in (1, 3, 4, 5, 7): gr.cell(r, c).fill = INPUT_FILL
    if i < len(gs):
        for c, v in zip((1, 3, 4, 5, 7), gs[i]): gr.cell(r, c, v)
    gr.cell(r, 1).number_format = "yyyy/m/d"
    gr.cell(r, 2, '=IF(OR(A%d="",NOT(ISNUMBER(設定!$B$5))),"",IF(A%d<設定!$B$5,"",DATEDIF(設定!$B$5,A%d,"m")&" 個月 "&(A%d-EDATE(設定!$B$5,DATEDIF(設定!$B$5,A%d,"m")))&" 天"))' % (r, r, r, r, r))
    gr.cell(r, 6, '=IF(OR(D%d="",D%d=""),"",D%d-D%d)' % (r, r - 1, r, r - 1) if i else '=""')
    gr.cell(r, 6).number_format = '+0.00;-0.00;0.00'
    for c in (3, 5): gr.cell(r, c).number_format = "0.0"
    gr.cell(r, 4).number_format = "0.00"
    for c in range(1, 8): gr.cell(r, c).border = BORDER; gr.cell(r, c).font = font(C)
widths(gr, {"A": 13, "B": 15, "C": 11, "D": 11, "E": 11, "F": 14, "G": 24})
gr.freeze_panes = "A5"
ch = LineChart(); ch.title = "體重 (kg)"; ch.height = 8; ch.width = 15; ch.legend = None
ch.add_data(Reference(gr, min_col=4, min_row=4, max_row=4 + 36), titles_from_data=True)
ch.set_categories(Reference(gr, min_col=1, min_row=5, max_row=4 + 36))
ch.x_axis.number_format = "m/d"; ch.y_axis.delete = False; ch.x_axis.delete = False
ch.series[0].graphicalProperties.line.solidFill = "2F3E46"
ch.series[0].smooth = False
ch.display_blanks = "gap"
gr.add_chart(ch, "I4")

# 看診與疫苗
vc = wb.create_sheet("看診與疫苗")
title(vc, "看診・疫苗・健檢紀錄", "時程請依兒童健康手冊與醫師指示；填下次預約日會自動倒數。", cjk=C)
header_row(vc, 4, ["日期", "類型", "項目／原因", "院所／醫師", "體溫或重點", "醫囑／用藥紀錄", "下次預約日", "倒數天數", "備註"], cjk=C)
dv2 = DataValidation(type="list", formula1='"疫苗,兒童健檢,看診,其他"', allow_blank=True); vc.add_data_validation(dv2)
dv2.add("B5:B%d" % (4 + NV))
vs = [(D(2026, 10, 21), "疫苗", "（依手冊填寫疫苗名稱）", "○○婦產科", "", "", None, ""),
      (D(2026, 11, 20), "兒童健檢", "1 個月健檢", "○○小兒科", "", "發展正常", D(2026, 12, 22), "記得帶健康手冊"),
      (D(2026, 11, 28), "看診", "鼻塞", "○○小兒科", "36.9°C", "照醫師指示使用生理食鹽水", None, "")]
for i in range(NV):
    r = 5 + i
    for c in (1, 2, 3, 4, 5, 6, 7, 9): vc.cell(r, c).fill = INPUT_FILL
    if i < len(vs):
        for c, v in zip((1, 2, 3, 4, 5, 6, 7, 9), vs[i]):
            if v not in (None, ""): vc.cell(r, c, v)
    vc.cell(r, 1).number_format = "yyyy/m/d"; vc.cell(r, 7).number_format = "yyyy/m/d"
    vc.cell(r, 8, '=IF(ISNUMBER(G%d),G%d-TODAY(),"")' % (r, r))
    for c in range(1, 10): vc.cell(r, c).border = BORDER; vc.cell(r, c).font = font(C)
vc.conditional_formatting.add("G5:H%d" % (4 + NV), FormulaRule(formula=['AND(ISNUMBER($H5),$H5>=0,$H5<=7)'], fill=AMBER_FILL))
vc.conditional_formatting.add("G5:H%d" % (4 + NV), FormulaRule(formula=['AND(ISNUMBER($H5),$H5<0)'], fill=GREY_FILL))
widths(vc, {"A": 12, "B": 10, "C": 22, "D": 14, "E": 12, "F": 26, "G": 13, "H": 10, "I": 20})
vc.freeze_panes = "A5"

# 育兒支出
ex = wb.create_sheet("育兒支出")
title(ex, "育兒支出", "左邊記帳，右邊自動統計每月各類別支出。", cjk=C)
header_row(ex, 4, ["日期", "類別", "品項", "金額 (NT$)", "備註"], cjk=C)
CATS = ["尿布", "奶粉", "副食品", "衣物", "寢具用品", "清潔洗沐", "醫療保健", "托育保母", "玩具書籍", "其他"]
dv3 = DataValidation(type="list", formula1='"' + ",".join(CATS) + '"', allow_blank=True); ex.add_data_validation(dv3)
dv3.add("B5:B%d" % (4 + NE))
es = [(D(2026, 11, 3), "尿布", "NB 尿布 3 包", 1290, ""), (D(2026, 11, 3), "奶粉", "配方奶粉 2 罐", 1780, ""),
      (D(2026, 11, 15), "衣物", "包屁衣 5 件", 650, ""), (D(2026, 11, 28), "醫療保健", "看診掛號", 150, ""),
      (D(2026, 12, 2), "尿布", "S 尿布 2 包", 899, ""), (D(2026, 12, 4), "清潔洗沐", "嬰兒沐浴乳", 320, "")]
for i in range(NE):
    r = 5 + i
    for c in range(1, 6):
        ex.cell(r, c).fill = INPUT_FILL; ex.cell(r, c).border = BORDER; ex.cell(r, c).font = font(C)
    if i < len(es):
        for c, v in enumerate(es[i], 1):
            if v != "": ex.cell(r, c, v)
    ex.cell(r, 1).number_format = "yyyy/m/d"; ex.cell(r, 4).number_format = "#,##0"
ex["H3"] = "統計年份"; ex["H3"].font = font(C, bold=True); ex["I3"] = 2026; ex["I3"].fill = INPUT_FILL; ex["I3"].border = BORDER
header_row(ex, 4, ["類別"] + ["%d月" % m for m in range(1, 13)] + ["全年"], cjk=C, start_col=8)
ED, EC, EA = "$A$5:$A$%d" % (4 + NE), "$B$5:$B$%d" % (4 + NE), "$D$5:$D$%d" % (4 + NE)
from openpyxl.utils import get_column_letter as gl
for i, cat in enumerate(CATS + ["合計"]):
    r = 5 + i
    ex.cell(r, 8, cat).font = font(C, bold=True); ex.cell(r, 8).fill = GREY_FILL if cat != "合計" else CORN_FILL
    for m in range(1, 13):
        cc = 8 + m
        if cat == "合計":
            f = "=SUM(%s5:%s%d)" % (gl(cc), gl(cc), 4 + len(CATS))
        else:
            f = '=SUMIFS(%s,%s,$H%d,%s,">="&DATE($I$3,%d,1),%s,"<"&DATE($I$3,%d,1))' % (EA, EC, r, ED, m, ED, m + 1) if m < 12 else \
                '=SUMIFS(%s,%s,$H%d,%s,">="&DATE($I$3,12,1),%s,"<"&DATE($I$3+1,1,1))' % (EA, EC, r, ED, ED)
        ex.cell(r, cc, f)
    ex.cell(r, 21, "=SUM(I%d:T%d)" % (r, r)).font = font(C, bold=True)
    for c in range(8, 22):
        ex.cell(r, c).border = BORDER; ex.cell(r, c).number_format = "#,##0;-#,##0;\"-\""
        if cat == "合計": ex.cell(r, c).fill = CORN_FILL
widths(ex, {"A": 12, "B": 11, "C": 18, "D": 11, "E": 16, "F": 3, "G": 3, "H": 11})
for m in range(9, 22): ex.column_dimensions[gl(m)].width = 8
ex.freeze_panes = "A5"
for ws in wb.worksheets[1:]:
    landscape(ws)
import os
if os.environ.get("PREVIEW"):
    for ws in wb.worksheets:
        ws.print_area = os.environ.get("PA_" + ws.title, "A1:%s%d" % ("J", 30))
wb.save(OUT); print("saved", OUT)
