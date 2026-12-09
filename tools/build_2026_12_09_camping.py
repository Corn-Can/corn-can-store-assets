"""露營計畫＆裝備清單分帳表（繁體中文）."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.styles import Alignment, PatternFill
from common import *

C = True
OUT = sys.argv[1]
D = dt.date
NT = '#,##0'
NP = 8          # members
NE = 150        # expense rows
NG = 120        # gear rows
NF = 80         # food rows


def box(c, inp=False, fmt=None, bold=False):
    c.border = BORDER; c.font = font(C, bold=bold); c.alignment = Alignment(vertical="center")
    if inp: c.fill = INPUT_FILL
    if fmt: c.number_format = fmt


def dv(ws, f, rng):
    v = DataValidation(type="list", formula1=f, allow_blank=True); ws.add_data_validation(v); v.add(rng)


wb = Workbook()
hw = wb.active; hw.title = "使用說明"
howto(hw, "露營計畫＆裝備清單分帳表 – 使用說明", [
    "## 這個檔案可以做什麼",
    "跟家人朋友去露營，從挑營地、分配裝備、規劃菜單採買，到回家後的費用分帳，一個 Excel 全部搞定。適合第一次揪團露營的新手，也適合每個月都在露營的老手。",
    "淺黃色格子是輸入欄位；白色格子是公式，請不要直接覆蓋。共 7 個工作表。",
    "## 1. 行程總覽",
    "填出發日、回程日、營地名稱、帳數與總預算，再填成員名單（最多 8 人）。會自動算出天數／晚數、出發倒數，並彙整裝備打包進度、食材採買進度、目前總花費、每人平均與預算剩餘。",
    "## 2. 營地比較",
    "最多比較 6 個營地：地區、海拔、單程車程、每帳每晚價格，以及雨棚、電源、熱水是否提供，衛浴、景觀、親子設施自己打 1～5 分。上方可調整各項目的重要程度（權重 0～5），會算出加權總分與排名，第 1 名標綠色。",
    "營地價格、設施與訂位規定以營地官方公告為準，出發前請再次確認天氣與道路狀況。",
    "## 3. 裝備清單",
    "已列出 70 項常見露營裝備（帳篷寢具、炊具餐具、照明電力、衣物保暖、個人用品、安全急救、其他），可自行修改或增加到 120 項。每項可指定「誰負責帶」，打包好後在「已打包」選 ✔。右側會顯示各分類完成率與每個人負責幾項、還有幾項沒打包。",
    "## 4. 菜單採買",
    "依第幾天、餐別填菜色與需要的食材、數量、負責採買的人、預估與實際金額，買好選 ✔。會自動算出預估／實際合計與每個人還有幾樣沒買。",
    "## 5. 費用記帳",
    "營地費、食材、油資過路費、裝備租借等花費，每筆記一列：日期、類別、項目、金額、誰先付、分攤方式。「全員均分」會平均分給所有成員；選某位成員的名字表示這筆是他個人的花費，不分攤。可記 150 筆。",
    "## 6. 分帳結算",
    "自動算出每個人先付了多少、應負擔多少與差額（正數＝別人要還他；負數＝他要付出去），並列出建議轉帳方式，照著轉帳就能結清。",
    "## 小提醒",
    "範例資料只是示範，選取黃色格子按 Delete 即可清空；請不要刪除整列或整欄，以免公式錯誤。",
    "金額以新台幣（元）計。裝備清單為一般參考，請依天候、營地條件與成員需求自行調整。",
    "## 適用軟體",
    "Microsoft Excel 2010 以上（Windows／Mac）、Excel 網頁版、Google 試算表、LibreOffice Calc。無巨集。",
    "Corn_Can 製作，僅限個人使用，請勿轉售檔案。",
], cjk=C)

# ---------- 行程總覽 ----------
ov = wb.create_sheet("行程總覽")
title(ov, "行程總覽", "黃色格子填寫，其他自動計算。", cjk=C)
info = [("出發日", D(2027, 1, 16), "yyyy/m/d"), ("回程日", D(2027, 1, 17), "yyyy/m/d"),
        ("營地名稱", "（填入選定的營地）", None), ("帳數", 2, "0"), ("總預算（元）", 8000, NT)]
for i, (k, v, f) in enumerate(info):
    a = ov.cell(4 + i, 1, k); box(a, bold=True)
    b = ov.cell(4 + i, 2, v); box(b, inp=True, fmt=f)
ov["A11"] = "成員名單"; ov["A11"].font = font(C, bold=True, size=12, color=DARK)
mem = ["阿哲", "小安", "宜君", "Mia", "大熊", "小米"]
for i in range(NP):
    ov.cell(12 + i, 1, "成員 %d" % (i + 1)); box(ov.cell(12 + i, 1))
    c = ov.cell(12 + i, 2, mem[i] if i < len(mem) else None); box(c, inp=True)
ov["A20"] = "人數"; box(ov["A20"], bold=True)
ov["B20"] = "=COUNTA(B12:B19)"; box(ov["B20"], bold=True)
k = [("天數", '=IF(AND(ISNUMBER(B4),ISNUMBER(B5)),B5-B4+1,"")', "0\" 天\""),
     ("晚數", '=IF(AND(ISNUMBER(B4),ISNUMBER(B5)),B5-B4,"")', "0\" 晚\""),
     ("出發倒數", '=IF(ISNUMBER(B4),IF(B4-TODAY()>0,B4-TODAY()&" 天",IF(B4=TODAY(),"今天出發！","已出發")),"")', None),
     ("裝備打包進度", "=裝備清單!$I$4", "0%"),
     ("食材採買進度", "=菜單採買!$K$4", "0%"),
     ("目前總花費（元）", "=費用記帳!$B$3", NT),
     ("每人平均（元）", '=IF(B20=0,"",G9/B20)', NT),
     ("預算剩餘（元）", '=IF(ISNUMBER(B8),B8-G9,"")', NT),
     ("預算使用率", '=IF(N(B8)=0,"",G9/B8)', "0%")]
ov["D3"] = "自動彙整"; ov["D3"].font = font(C, bold=True, size=12, color=DARK)
for i, (lab, f, fm) in enumerate(k):
    a = ov.cell(4 + i, 4, lab); box(a, bold=True); a.fill = PatternFill("solid", fgColor=LIGHT)
    ov.merge_cells(start_row=4 + i, start_column=4, end_row=4 + i, end_column=6)
    b = ov.cell(4 + i, 7, f); box(b, fmt=fm, bold=True); b.font = font(C, bold=True, size=12, color=DARK)
    b.alignment = Alignment(horizontal="right", vertical="center")
ov.conditional_formatting.add("G11", FormulaRule(formula=["AND(ISNUMBER(G11),G11<0)"], fill=RED_FILL))
ov.conditional_formatting.add("G12", FormulaRule(formula=["AND(ISNUMBER(G12),G12>1)"], fill=RED_FILL))
ov.conditional_formatting.add("G7:G8", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="52796F"))
widths(ov, {"A": 14, "B": 22, "C": 3, "D": 8, "E": 8, "F": 8, "G": 16})
landscape(ov)

# ---------- 營地比較 ----------
cp = wb.create_sheet("營地比較")
title(cp, "營地比較", "填入候選營地資料，調整上方權重（0＝不在意，5＝非常重要），自動算出總分與排名。", cjk=C)
wl = ["價格", "車程", "雨棚", "電源", "熱水", "衛浴", "景觀", "親子設施"]
wv = [4, 3, 3, 2, 3, 4, 3, 2]
cp["A4"] = "權重 →"; box(cp["A4"], bold=True)
for i, (l, v) in enumerate(zip(wl, wv)):
    a = cp.cell(3, 2 + i, l); box(a, bold=True); a.alignment = Alignment(horizontal="center")
    b = cp.cell(4, 2 + i, v); box(b, inp=True); b.alignment = Alignment(horizontal="center")
dv(cp, '"0,1,2,3,4,5"', "B4:I4")
hdr = ["營地名稱", "地區", "海拔（m）", "單程車程（小時）", "每帳每晚（元）", "營地費小計", "雨棚", "電源", "熱水",
       "衛浴 1-5", "景觀 1-5", "親子 1-5", "加權總分", "排名", "備註"]
header_row(cp, 6, hdr, cjk=C)
camps = [("森林溪畔營地", "新竹尖石", 900, 2.5, 1000, "有", "有", "有", 4, 5, 3, "落羽松季熱門"),
         ("海景草原營區", "宜蘭頭城", 300, 1.5, 1200, "無", "有", "有", 3, 4, 4, ""),
         ("山頂雲海營地", "南投仁愛", 1800, 4, 900, "有", "無", "有", 3, 5, 2, "夜間低溫"),
         ("親子農場露營區", "苗栗大湖", 400, 2, 1300, "有", "有", "有", 5, 3, 5, "有戲水池")]
for i in range(6):
    r = 7 + i
    if i < len(camps):
        e = camps[i]
        for col, v in zip([1, 2, 3, 4, 5, 7, 8, 9, 10, 11, 12, 15], e):
            cp.cell(r, col, v)
    cp.cell(r, 6, f'=IF(ISNUMBER(E{r}),E{r}*N(行程總覽!$B$7)*N(行程總覽!$G$5),"")')
    s_price = f"IF(ISNUMBER(E{r}),5*MIN($E$7:$E$12)/E{r},0)"
    s_drive = f"IF(ISNUMBER(D{r}),5*MIN($D$7:$D$12)/D{r},0)"
    yes = lambda c: f'IF({c}{r}="有",5,0)'
    total = (f"({s_price}*$B$4+{s_drive}*$C$4+{yes('G')}*$D$4+{yes('H')}*$E$4+{yes('I')}*$F$4"
             f"+N(J{r})*$G$4+N(K{r})*$H$4+N(L{r})*$I$4)/MAX(1,SUM($B$4:$I$4))")
    cp.cell(r, 13, f'=IF(A{r}="","",ROUND({total},2))')
    cp.cell(r, 14, f'=IF(A{r}="","",COUNTIF($M$7:$M$12,">"&M{r})+1)')
    for col in range(1, 16):
        box(cp.cell(r, col), inp=col not in (6, 13, 14),
            fmt={4: "0.0", 5: NT, 6: NT, 13: "0.00"}.get(col))
dv(cp, '"有,無"', "G7:I12")
dv(cp, '"1,2,3,4,5"', "J7:L12")
cp.conditional_formatting.add("A7:O12", FormulaRule(formula=["$N7=1"], fill=GREEN_FILL))
cp["A14"] = "計分方式：價格與車程以最便宜／最近者為 5 分換算；雨棚、電源、熱水「有」＝5 分；衛浴、景觀、親子為你的評分。總分＝各項分數 × 權重 ÷ 權重合計（滿分 5）。營地費小計＝每帳每晚 × 帳數 × 晚數。"
cp["A14"].font = font(C, size=9, italic=True, color="6B7280")
widths(cp, {"A": 18, "B": 11, "C": 9, "D": 10, "E": 11, "F": 11, "G": 7, "H": 7, "I": 7, "J": 8, "K": 8, "L": 8,
            "M": 10, "N": 7, "O": 16})
landscape(cp)

# ---------- 清單（隱藏） ----------
ls = wb.create_sheet("清單")
ls["A1"] = "裝備分類"; ls["B1"] = "分攤選項"; ls["C1"] = "費用類別"; ls["D1"] = "成員"
GCATS = ["帳篷寢具", "炊具餐具", "照明電力", "衣物保暖", "個人用品", "安全急救", "其他"]
for i, g in enumerate(GCATS): ls.cell(2 + i, 1, g)
ls["B2"] = "全員均分"
for i in range(NP):
    ls.cell(3 + i, 2, '=IF(行程總覽!B%d="","",行程總覽!B%d)' % (12 + i, 12 + i))
ECATS = ["營地費", "食材飲料", "油資過路費", "裝備租借", "裝備添購", "門票活動", "其他"]
for i, g in enumerate(ECATS): ls.cell(2 + i, 3, g)
ls.sheet_state = "hidden"
MEM = "=行程總覽!$B$12:$B$19"

# ---------- 裝備清單 ----------
GEAR = {"帳篷寢具": ["帳篷", "天幕／炊事帳", "營柱", "營釘", "營繩", "營槌", "地布", "睡袋", "睡墊／充氣床", "枕頭", "打氣機"],
        "炊具餐具": ["卡式爐／瓦斯爐", "瓦斯罐", "鍋具組", "平底鍋", "砧板菜刀", "餐具組", "杯子", "保冷箱", "冰塊／保冷劑",
                 "洗碗精與菜瓜布", "廚房紙巾", "垃圾袋", "夾子／鍋鏟", "調味料"],
        "照明電力": ["營燈", "頭燈", "手電筒", "延長線", "電池", "行動電源", "充電線"],
        "衣物保暖": ["保暖外套", "毛帽", "手套", "厚襪子", "換洗衣物", "雨衣", "拖鞋", "保暖內衣", "毯子", "暖暖包"],
        "個人用品": ["牙刷牙膏", "毛巾", "沐浴用品", "衛生紙", "濕紙巾", "防蚊液", "防曬", "水壺", "個人常用藥", "眼鏡／隱形眼鏡"],
        "安全急救": ["急救包", "OK 繃", "消毒用品", "滅火器／滅火毯", "哨子", "營地聯絡電話", "雨天備案"],
        "其他": ["折疊桌", "露營椅", "收納箱", "推車", "曬衣繩與夾子", "桌遊／撲克牌", "相機", "抹布", "工具組", "塑膠袋", "小朋友玩具"]}
gr = wb.create_sheet("裝備清單")
title(gr, "裝備清單", "指定負責人，打包好選 ✔。可自行修改品項（最多 120 項）。", cjk=C)
gr["A3"] = "已打包"; gr["A3"].font = font(C, bold=True)
gr["B3"] = '=COUNTIF(E5:E%d,"✔")&" / "&COUNTA(B5:B%d)' % (4 + NG, 4 + NG)
header_row(gr, 4, ["分類", "品項", "數量", "負責人", "已打包", "備註"], cjk=C)
r = 5; n = 0
assign = mem[:4]
for cat, items in GEAR.items():
    for it_ in items:
        gr.cell(r, 1, cat); gr.cell(r, 2, it_); gr.cell(r, 3, 1)
        if n < 24:
            gr.cell(r, 4, assign[n % 4])
            if n % 3 != 2: gr.cell(r, 5, "✔")
        r += 1; n += 1
for rr in range(5, 5 + NG):
    for col in range(1, 7):
        box(gr.cell(rr, col), inp=True)
    gr.cell(rr, 5).alignment = Alignment(horizontal="center")
dv(gr, "=清單!$A$2:$A$8", "A5:A%d" % (4 + NG))
dv(gr, MEM, "D5:D%d" % (4 + NG))
dv(gr, '"✔"', "E5:E%d" % (4 + NG))
gr.conditional_formatting.add("A5:F%d" % (4 + NG), FormulaRule(formula=['$E5="✔"'], fill=GREEN_FILL))
gr.conditional_formatting.add("D5:D%d" % (4 + NG), FormulaRule(formula=['AND($B5<>"",$D5="")'], fill=AMBER_FILL))
gr["H3"] = "整體完成率"; gr["H3"].font = font(C, bold=True)
gr["I3"] = "已打包"; gr["I3"].font = font(C, bold=True)
gr["H4"] = "全部"; box(gr["H4"], bold=True)
gr["I4"] = '=IFERROR(COUNTIF(E5:E%d,"✔")/COUNTA(B5:B%d),0)' % (4 + NG, 4 + NG); box(gr["I4"], fmt="0%", bold=True)
header_row(gr, 6, ["分類", "品項數", "完成率"], cjk=C, start_col=8)
for i, g in enumerate(GCATS):
    rr = 7 + i
    gr.cell(rr, 8, "=清單!A%d" % (2 + i))
    gr.cell(rr, 9, '=COUNTIFS($A$5:$A$%d,H%d,$B$5:$B$%d,"<>")' % (4 + NG, rr, 4 + NG))
    gr.cell(rr, 10, '=IF(I%d=0,"",COUNTIFS($A$5:$A$%d,H%d,$E$5:$E$%d,"✔")/I%d)' % (rr, 4 + NG, rr, 4 + NG, rr))
    for col in (8, 9, 10): box(gr.cell(rr, col), fmt="0%" if col == 10 else None)
gr.conditional_formatting.add("J7:J13", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="52796F"))
header_row(gr, 16, ["成員", "負責項目", "未打包"], cjk=C, start_col=8)
for i in range(NP):
    rr = 17 + i
    gr.cell(rr, 8, '=IF(行程總覽!B%d="","",行程總覽!B%d)' % (12 + i, 12 + i))
    gr.cell(rr, 9, '=IF(H{0}="","",COUNTIF($D$5:$D${1},H{0}))'.format(rr, 4 + NG))
    gr.cell(rr, 10, '=IF(H{0}="","",COUNTIFS($D$5:$D${1},H{0},$E$5:$E${1},"<>✔"))'.format(rr, 4 + NG))
    for col in (8, 9, 10): box(gr.cell(rr, col))
gr["H26"] = "未指定負責人的品項"; gr["H26"].font = font(C, size=9, italic=True)
gr["J26"] = '=COUNTIFS($B$5:$B$%d,"<>",$D$5:$D$%d,"")' % (4 + NG, 4 + NG)
widths(gr, {"A": 11, "B": 20, "C": 6, "D": 10, "E": 8, "F": 18, "G": 3, "H": 12, "I": 10, "J": 9})
gr.freeze_panes = "A5"; landscape(gr); gr.print_title_rows = "4:4"

# ---------- 菜單採買 ----------
fd = wb.create_sheet("菜單採買")
title(fd, "菜單採買", "依餐次填菜色與食材，指定負責採買的人，買好選 ✔。", cjk=C)
header_row(fd, 6, ["第幾天", "餐別", "菜色", "食材／用品", "數量", "負責採買", "預估金額", "實際金額", "已買"], cjk=C)
foods = [(1, "午餐", "鐵板燒肉", "梅花豬肉片", "1.2 公斤", "阿哲", 450, 420, "✔"),
         (1, "午餐", "鐵板燒肉", "高麗菜、洋蔥", "各 1", "阿哲", 120, 95, "✔"),
         (1, "晚餐", "石頭火鍋", "火鍋料、肉片", "1 組", "宜君", 900, None, None),
         (1, "點心", "烤棉花糖", "棉花糖、餅乾", "2 包", "Mia", 150, 138, "✔"),
         (2, "早餐", "法式吐司", "吐司、雞蛋、牛奶", "各 1", "小安", 180, None, None),
         (2, "飲料", "全程", "瓶裝水、熱可可", "2 箱 / 1 罐", "大熊", 400, None, None)]
for i in range(NF):
    rr = 7 + i
    if i < len(foods):
        for col, v in enumerate(foods[i], 1):
            if v is not None: fd.cell(rr, col, v)
    for col in range(1, 10):
        box(fd.cell(rr, col), inp=True, fmt=NT if col in (7, 8) else None)
    fd.cell(rr, 9).alignment = Alignment(horizontal="center")
dv(fd, '"早餐,午餐,晚餐,點心,宵夜,飲料"', "B7:B%d" % (6 + NF))
dv(fd, MEM, "F7:F%d" % (6 + NF))
dv(fd, '"✔"', "I7:I%d" % (6 + NF))
fd.conditional_formatting.add("A7:I%d" % (6 + NF), FormulaRule(formula=['$I7="✔"'], fill=GREEN_FILL))
E = 6 + NF
sm = [("預估合計", "=SUM(G7:G%d)" % E, NT), ("實際合計", "=SUM(H7:H%d)" % E, NT),
      ("已買", '=COUNTIF(I7:I%d,"✔")&" / "&COUNTA(D7:D%d)' % (E, E), None)]
for i, (l, f, fm) in enumerate(sm):
    fd.cell(3, 1 + i * 2, l).font = font(C, bold=True)
    c = fd.cell(3, 2 + i * 2, f); box(c, fmt=fm, bold=True)
fd["J4"] = "採買進度"; fd["J4"].font = font(C, bold=True)
fd["K4"] = '=IFERROR(COUNTIF(I7:I%d,"✔")/COUNTA(D7:D%d),0)' % (E, E); box(fd["K4"], fmt="0%", bold=True)
fd["A4"] = "實際金額是採買花費的參考，要分帳請把這筆花費記到「費用記帳」。"; fd["A4"].font = font(C, size=9, italic=True, color="6B7280")
header_row(fd, 6, ["成員", "還沒買"], cjk=C, start_col=11)
for i in range(NP):
    rr = 7 + i
    fd.cell(rr, 11, '=IF(行程總覽!B%d="","",行程總覽!B%d)' % (12 + i, 12 + i))
    fd.cell(rr, 12, '=IF(K{0}="","",COUNTIFS($F$7:$F${1},K{0},$I$7:$I${1},"<>✔"))'.format(rr, E))
    box(fd.cell(rr, 11)); box(fd.cell(rr, 12))
widths(fd, {"A": 8, "B": 8, "C": 14, "D": 22, "E": 12, "F": 10, "G": 10, "H": 10, "I": 7, "J": 3, "K": 10, "L": 9})
fd.freeze_panes = "A7"; landscape(fd)

# ---------- 費用記帳 ----------
ex = wb.create_sheet("費用記帳")
title(ex, "費用記帳", "分攤方式：全員均分，或選某位成員＝個人花費不分攤。", cjk=C)
ex["A3"] = "總花費（元）"; ex["A3"].font = font(C, bold=True)
ex["B3"] = "=SUM(D6:D%d)" % (5 + NE); box(ex["B3"], fmt=NT, bold=True)
header_row(ex, 5, ["日期", "類別", "項目", "金額（元）", "誰先付", "分攤方式", "備註"], cjk=C)
exs = [(D(2027, 1, 5), "營地費", "營位訂金（2 帳）", 1000, "阿哲", "全員均分", ""),
       (D(2027, 1, 16), "營地費", "營位尾款", 1000, "阿哲", "全員均分", ""),
       (D(2027, 1, 15), "食材飲料", "超市採買", 1850, "宜君", "全員均分", ""),
       (D(2027, 1, 16), "油資過路費", "加油", 1200, "小安", "全員均分", ""),
       (D(2027, 1, 14), "裝備租借", "租睡袋 ×2", 600, "Mia", "全員均分", ""),
       (D(2027, 1, 16), "其他", "自己的露營椅", 890, "大熊", "大熊", "個人添購")]
for i in range(NE):
    rr = 6 + i
    if i < len(exs):
        for col, v in enumerate(exs[i], 1):
            if v != "": ex.cell(rr, col, v)
    for col in range(1, 8):
        box(ex.cell(rr, col), inp=True, fmt={1: "yyyy/m/d", 4: NT}.get(col))
dv(ex, "=清單!$C$2:$C$8", "B6:B%d" % (5 + NE))
dv(ex, MEM, "E6:E%d" % (5 + NE))
dv(ex, "=清單!$B$2:$B$10", "F6:F%d" % (5 + NE))
ex.conditional_formatting.add("E6:F%d" % (5 + NE), FormulaRule(formula=['AND($D6<>"",E6="")'], fill=RED_FILL))
header_row(ex, 5, ["類別", "小計"], cjk=C, start_col=9)
for i, g in enumerate(ECATS):
    rr = 6 + i
    ex.cell(rr, 9, "=清單!C%d" % (2 + i)); box(ex.cell(rr, 9))
    ex.cell(rr, 10, "=SUMIF($B$6:$B$%d,I%d,$D$6:$D$%d)" % (5 + NE, rr, 5 + NE)); box(ex.cell(rr, 10), fmt=NT)
ex.conditional_formatting.add("J6:J12", DataBarRule(start_type="num", start_value=0, end_type="max", color="F2C14E"))
widths(ex, {"A": 11, "B": 12, "C": 22, "D": 11, "E": 10, "F": 11, "G": 14, "H": 3, "I": 12, "J": 11})
ex.freeze_panes = "A6"; landscape(ex)

# ---------- 分帳結算 ----------
st = wb.create_sheet("分帳結算")
title(st, "分帳結算", "差額為正＝別人要還他；為負＝他要付出去。", cjk=C)
header_row(st, 4, ["成員", "先付了", "均分應負擔", "個人花費", "應負擔合計", "差額", "結果"], cjk=C)
R = "費用記帳!$%s$6:$%s$" + str(5 + NE)
for i in range(NP):
    r = 5 + i
    st.cell(r, 1, '=IF(行程總覽!B%d="","",行程總覽!B%d)' % (12 + i, 12 + i))
    st.cell(r, 2, '=IF(A{r}="","",SUMIF({E},A{r},{D}))'.format(r=r, E=R % ("E", "E"), D=R % ("D", "D")))
    st.cell(r, 3, '=IF(A{r}="","",IF(行程總覽!$B$20=0,0,SUMIF({F},"全員均分",{D})/行程總覽!$B$20))'.format(r=r, F=R % ("F", "F"), D=R % ("D", "D")))
    st.cell(r, 4, '=IF(A{r}="","",SUMIF({F},A{r},{D}))'.format(r=r, F=R % ("F", "F"), D=R % ("D", "D")))
    st.cell(r, 5, '=IF(A{r}="","",C{r}+D{r})'.format(r=r))
    st.cell(r, 6, '=IF(A{r}="","",ROUND(B{r}-E{r},0))'.format(r=r))
    st.cell(r, 7, '=IF(A{r}="","",IF(F{r}>0,"可收回 "&TEXT(F{r},"#,##0")&" 元",IF(F{r}<0,"需付出 "&TEXT(-F{r},"#,##0")&" 元","已結清")))'.format(r=r))
    for col in range(1, 8):
        box(st.cell(r, col), fmt='#,##0;-#,##0;0' if 2 <= col <= 6 else None)
st.conditional_formatting.add("F5:G12", FormulaRule(formula=['AND(ISNUMBER($F5),$F5>0)'], fill=GREEN_FILL))
st.conditional_formatting.add("F5:G12", FormulaRule(formula=['AND(ISNUMBER($F5),$F5<0)'], fill=RED_FILL))
st["A14"] = "合計檢查（差額加總應接近 0，四捨五入可能差幾元）"; st["A14"].font = font(C, italic=True, color="6B7280")
st["F14"] = "=SUM(F5:F12)"; st["F14"].number_format = '#,##0;-#,##0;0'
st["A16"] = "建議轉帳方式"; st["A16"].font = font(C, bold=True, size=12, color=DARK)
header_row(st, 17, ["步驟", "付款人", "收款人", "金額（元）"], cjk=C)
st["J4"] = "（計算用欄位）"; st["J4"].font = font(C, size=9, color="9CA3AF")
cols = "JKLMNOPQ"
for p in range(NP):
    st.cell(17, 10 + p, "=A%d" % (5 + p)).font = font(C, size=9, color="9CA3AF")
    st.cell(18, 10 + p, '=IF(A{0}="",0,N(F{0}))'.format(5 + p)).font = font(C, size=9, color="9CA3AF")
NS = 7
for s in range(NS):
    r = 18 + s
    rng = "$J{r}:$Q{r}".format(r=r)
    mn = "MIN(%s)" % rng; mx = "MAX(%s)" % rng
    amt = "MIN(-%s,%s)" % (mn, mx)
    st.cell(r, 1, s + 1)
    st.cell(r, 2, '=IF({a}<1,"",INDEX($J$17:$Q$17,MATCH({mn},{rng},0)))'.format(a=amt, mn=mn, rng=rng))
    st.cell(r, 3, '=IF({a}<1,"",INDEX($J$17:$Q$17,MATCH({mx},{rng},0)))'.format(a=amt, mx=mx, rng=rng))
    st.cell(r, 4, '=IF({a}<1,"",{a})'.format(a=amt)).number_format = NT
    for col in range(1, 5): box(st.cell(r, col), fmt=NT if col == 4 else None)
    if s < NS - 1:
        for p, cl in enumerate(cols):
            f = ('={c}{r}+IF(N($D{r})=0,0,IF(COLUMN()-9=MATCH(MIN({rng}),{rng},0),$D{r},0)-IF(COLUMN()-9=MATCH(MAX({rng}),{rng},0),$D{r},0))'
                 .format(c=cl, r=r, rng=rng))
            st.cell(r + 1, 10 + p, f).font = font(C, size=9, color="9CA3AF")
widths(st, {"A": 14, "B": 12, "C": 13, "D": 12, "E": 13, "F": 11, "G": 18, "H": 3, "I": 3})
st.print_area = "A1:G25"
landscape(st)

wb.move_sheet("清單", offset=10)
wb.active = 0
wb.save(OUT)
print("saved", OUT)
