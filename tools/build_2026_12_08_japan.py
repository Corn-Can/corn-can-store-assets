"""日本自由行規劃＆旅費記帳分帳表（繁體中文）."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import PieChart, Reference
from openpyxl.styles import Alignment
from common import *

C = True
OUT = sys.argv[1]
D = dt.date
NT = '#,##0'
JP = '"¥"#,##0'
NE = 200  # expense rows

wb = Workbook()
hw = wb.active; hw.title = "使用說明"
howto(hw, "日本自由行規劃＆旅費記帳分帳表 – 使用說明", [
    "## 這個檔案可以做什麼",
    "寒假、春節連假要去日本自由行？從出發前的準備、每日行程、住宿交通訂位，到旅途中的記帳與旅伴分帳，一個 Excel 全部搞定。日圓與台幣會依你填的匯率自動換算，回國後也能馬上看出誰該付誰多少錢。",
    "淺黃色格子是輸入欄位；白色格子是公式，請不要直接覆蓋。",
    "## 1. 旅程總覽",
    "先填出發日、回程日、目的地、旅伴名單（最多 6 人）、匯率（1 日圓＝多少台幣，請自行查詢銀行牌告或刷卡匯率）與總預算（台幣）。會自動顯示旅行天數、出發倒數、已花費（台幣）、預算剩餘與使用率，以及各類別花費與每人應付金額。",
    "## 2. 出發前清單",
    "已列出 30 項出國前常見待辦（護照、機票、住宿、網卡／eSIM、旅平險、入境手續、換匯、交通票券等，可自行修改）。每項有「出發前幾天完成」，會依出發日自動算出建議完成日，未完成且已過建議日期會標紅色，上方顯示完成率。",
    "入境日本所需的手續與文件規定可能變動，出發前請以日本政府與我國外交部領事事務局公告為準。",
    "## 3. 每日行程",
    "依日期、時段填寫地點、交通方式、是否需要預約、預估花費（日圓）與備註。會自動顯示第幾天、星期幾，並把每天的預估花費加總，方便抓預算。",
    "## 4. 住宿交通",
    "記錄住宿與交通票券訂位：入住／退房日自動算晚數，訂位代號、取消期限、付款狀態（已付清／到付／訂金）與金額。取消期限 7 天內會標黃色提醒。",
    "## 5. 旅費記帳",
    "旅途中每筆花費記一列：日期、類別、項目、付款方式、幣別（JPY／TWD）、金額、誰先付、分攤方式。日圓會依匯率自動換成台幣。分攤方式選「全員均分」會平均分給所有旅伴；選某位旅伴的名字表示這筆是他個人的花費，不分攤。可記 200 筆。",
    "## 6. 分帳結算",
    "自動算出每個人「先付了多少」「應該負擔多少」與差額：正數＝別人要還他，負數＝他要付給別人。下方會列出建議的轉帳方式（由應付最多的人付給應收最多的人），回國後照著轉帳就好。",
    "## 7. 行李清單",
    "60 項出國行李清單，分證件、電子產品、衣物、盥洗、藥品與其他（可自行修改），勾選已準備後會顯示完成率。",
    "## 小提醒",
    "範例資料只是示範，選取黃色格子按 Delete 即可清空；請不要刪除整列或整欄，以免公式錯誤。",
    "金額以新台幣（元）與日圓計；匯率由你自行輸入，換算結果僅供記帳參考，實際刷卡金額以銀行帳單為準。",
    "適用：Microsoft Excel 2010 以上（Windows／Mac）、Excel 網頁版、Google 試算表、LibreOffice Calc。",
    "Corn_Can 製作。僅供個人使用，請勿轉售或分享檔案。",
], cjk=C)

# ---------- 總覽 ----------
ov = wb.create_sheet("旅程總覽")
title(ov, "日本自由行 旅程總覽", "淺黃色為輸入，其餘自動計算。", cjk=C)
info = [("旅程名稱", "2027 春節 東京 6 天 5 夜"), ("目的地", "東京・橫濱"), ("出發日", D(2027, 2, 4)), ("回程日", D(2027, 2, 9)),
        ("匯率（1 日圓＝？台幣）", 0.215), ("總預算（台幣）", 120000)]
for i, (k, v) in enumerate(info):
    r = 4 + i
    a = ov.cell(r, 1, k); a.font = font(C, bold=True); a.fill = GREY_FILL; a.border = BORDER
    c = ov.cell(r, 2, v); c.fill = INPUT_FILL; c.border = BORDER; c.font = font(C)
    if isinstance(v, D): c.number_format = "yyyy/m/d"
ov["B8"].number_format = "0.0000"; ov["B9"].number_format = NT
ov.cell(11, 1, "旅伴名單").font = font(C, bold=True, size=12, color=DARK)
people = ["小安", "阿哲", "Mia", "宜君", "", ""]
for i, p in enumerate(people):
    a = ov.cell(12 + i, 1, "旅伴 %d" % (i + 1)); a.font = font(C); a.fill = GREY_FILL; a.border = BORDER
    c = ov.cell(12 + i, 2, p or None); c.fill = INPUT_FILL; c.border = BORDER; c.font = font(C)
ov["A18"] = "旅伴人數"; ov["B18"] = '=COUNTA(B12:B17)'
kp = [("旅行天數", '=IF(OR(B6="",B7=""),"",B7-B6+1)', '0" 天"'),
      ("出發倒數", '=IF(B6="","",IF(B6-TODAY()>0,B6-TODAY(),IF(TODAY()<=B7,"旅行中","已回國")))', '0" 天"'),
      ("已花費（台幣）", "=SUM(旅費記帳!I6:I%d)" % (5 + NE), NT),
      ("預算剩餘（台幣）", '=IF(B9="","",B9-E6)', NT),
      ("預算使用率", '=IF(N(B9)=0,"",E6/B9)', "0%"),
      ("平均每天花費（台幣）", '=IF(N(E4)=0,"",E6/E4)', NT),
      ("出發前清單完成率", "=出發前清單!C3", "0%"),
      ("行李清單完成率", "=行李清單!C3", "0%")]
for i, (k, f, nf) in enumerate(kp):
    r = 4 + i
    a = ov.cell(r, 4, k); a.font = font(C, bold=True, color="FFFFFF"); a.fill = HEAD_FILL; a.border = BORDER
    c = ov.cell(r, 5, f); c.font = font(C, bold=True, size=13, color=DARK); c.fill = CORN_FILL; c.border = BORDER; c.number_format = nf
    c.alignment = Alignment(horizontal="center")
ov.conditional_formatting.add("E7", FormulaRule(formula=['AND(ISNUMBER(E7),E7<0)'], fill=RED_FILL))
header_row(ov, 13, ["類別", "花費（台幣）", "占比"], cjk=C, start_col=4)
CATS = ["交通", "住宿", "餐飲", "購物", "門票／體驗", "網路／通訊", "其他"]
for i, cat in enumerate(CATS):
    r = 14 + i
    ov.cell(r, 4, cat).border = BORDER
    ov.cell(r, 5, '=SUMIF(旅費記帳!$B$6:$B$%d,D%d,旅費記帳!$I$6:$I$%d)' % (5 + NE, r, 5 + NE)).number_format = NT
    ov.cell(r, 6, '=IF($E$6=0,0,E%d/$E$6)' % r).number_format = "0.0%"
    for col in (4, 5, 6): ov.cell(r, col).border = BORDER; ov.cell(r, col).font = font(C)
pie = PieChart(); pie.title = "花費類別"
pie.add_data(Reference(ov, min_col=5, min_row=13, max_row=20), titles_from_data=True)
pie.set_categories(Reference(ov, min_col=4, min_row=14, max_row=20)); pie.height = 8; pie.width = 11
ov.add_chart(pie, "H3")
widths(ov, {"A": 24, "B": 26, "C": 3, "D": 22, "E": 18, "F": 10})
landscape(ov)

# ---------- 出發前清單 ----------
TODO = [("證件", "確認護照效期足夠（依外交部領事事務局建議檢查）", 60), ("證件", "護照影本／照片存手機與雲端", 7),
        ("機票", "比價並訂機票", 60), ("機票", "確認行李托運額度與手提規定", 7), ("機票", "線上報到／選位", 2),
        ("住宿", "訂住宿（注意取消期限）", 45), ("住宿", "確認入住時間與自助入住方式", 7),
        ("交通", "查機場到市區交通方式", 14), ("交通", "評估是否需要交通周遊券／票券", 21), ("交通", "準備交通 IC 卡（實體或手機）", 7),
        ("行程", "排定每日行程與營業時間", 21), ("行程", "熱門餐廳／景點預約", 30), ("行程", "門票／體驗活動購票", 21),
        ("網路", "購買網卡／eSIM 或租 Wi-Fi 分享器", 10), ("網路", "下載離線地圖與交通 App", 3),
        ("保險", "投保旅遊平安險／不便險", 5), ("保險", "確認信用卡附加旅遊保障內容", 10),
        ("入境", "完成入境相關手續（如 Visit Japan Web，依官方最新公告）", 3), ("入境", "截圖或列印入境 QR Code 與訂位確認", 2),
        ("金錢", "換日圓現金", 7), ("金錢", "確認海外刷卡回饋與手續費", 10), ("金錢", "開通信用卡／金融卡海外使用", 5),
        ("家中", "安排寵物／植物照顧", 7), ("家中", "設定郵件、包裹暫停或代收", 5), ("家中", "出門前關瓦斯、電源、門窗", 0),
        ("其他", "告知家人行程與住宿地址", 2), ("其他", "備好常用藥品", 5), ("其他", "手機、行動電源充飽電", 1),
        ("其他", "準備轉接頭／延長線（確認電壓插座）", 5), ("其他", "記下駐日代表處緊急聯絡資訊", 3)]
td = wb.create_sheet("出發前清單")
title(td, "出發前清單", "依出發日自動算建議完成日；未完成且已過期會標紅色。", cjk=C)
td["A3"] = "完成率"; td["A3"].font = font(C, bold=True)
td["B3"] = '=COUNTIF(E6:E45,"✔")&" / "&COUNTA(C6:C45)'
td["C3"] = '=IFERROR(COUNTIF(E6:E45,"✔")/COUNTA(C6:C45),0)'; td["C3"].number_format = "0%"; td["C3"].font = font(C, bold=True, size=14, color=DARK)
td["D3"] = '=REPT("█",ROUND(C3*20,0))&REPT("░",20-ROUND(C3*20,0))'; td["D3"].font = font(C, color="52796F")
header_row(td, 5, ["分類", "#", "待辦事項", "出發前幾天", "完成", "建議完成日", "狀態", "備註"], cjk=C)
done = {0, 1, 2, 5, 7, 11, 13}
for i in range(40):
    r = 6 + i
    td.cell(r, 2, i + 1)
    if i < len(TODO):
        td.cell(r, 1, TODO[i][0]); td.cell(r, 3, TODO[i][1]); td.cell(r, 4, TODO[i][2])
        if i in done: td.cell(r, 5, "✔")
    td.cell(r, 6, '=IF(OR(C{r}="",D{r}="",旅程總覽!$B$6=""),"",旅程總覽!$B$6-D{r})'.format(r=r)).number_format = "yyyy/m/d"
    td.cell(r, 7, '=IF(C{r}="","",IF(E{r}="✔","已完成",IF(F{r}="","",IF(F{r}<TODAY(),"已過期",IF(F{r}-TODAY()<=7,"本週要做","未完成")))))'.format(r=r))
    for col in range(1, 9):
        c = td.cell(r, col); c.border = BORDER; c.font = font(C)
        if col in (1, 3, 4, 5, 8): c.fill = INPUT_FILL
        if col in (2, 4, 5, 7): c.alignment = Alignment(horizontal="center")
dvd = DataValidation(type="list", formula1='"✔"', allow_blank=True); td.add_data_validation(dvd); dvd.add("E6:E45")
td.conditional_formatting.add("A6:H45", FormulaRule(formula=['$G6="已過期"'], fill=RED_FILL))
td.conditional_formatting.add("A6:H45", FormulaRule(formula=['$G6="本週要做"'], fill=AMBER_FILL))
td.conditional_formatting.add("A6:H45", FormulaRule(formula=['$G6="已完成"'], fill=GREEN_FILL))
widths(td, {"A": 8, "B": 5, "C": 50, "D": 11, "E": 7, "F": 14, "G": 11, "H": 24})
td.freeze_panes = "A6"; landscape(td)

# ---------- 每日行程 ----------
it = wb.create_sheet("每日行程")
title(it, "每日行程", "依日期與時段填寫，第幾天、星期與每日預估花費會自動計算。", cjk=C)
header_row(it, 4, ["日期", "第幾天（星期）", "時段", "地點／活動", "交通方式", "需預約？", "預估花費（日圓）", "備註", "當日預估合計（日圓）"], cjk=C)
plan = [(D(2027, 2, 4), "下午", "抵達成田機場 → 飯店 check-in", "機場巴士", "否", 3200, "先買 IC 卡"),
        (D(2027, 2, 4), "晚上", "淺草・晚餐", "地鐵", "否", 3000, ""),
        (D(2027, 2, 5), "上午", "築地場外市場早午餐", "地鐵", "否", 4000, ""),
        (D(2027, 2, 5), "下午", "teamLab 展覽", "地鐵", "是", 4200, "已購票"),
        (D(2027, 2, 6), "全天", "橫濱一日遊", "JR", "否", 6000, "中華街、港未來"),
        (D(2027, 2, 7), "上午", "明治神宮・原宿", "JR", "否", 2000, "")]
for i in range(80):
    r = 5 + i
    if i < len(plan):
        for col, v in zip((1, 3, 4, 5, 6, 7, 8), plan[i]): it.cell(r, col, v)
    it.cell(r, 2, '=IF(A{r}="","",IF(旅程總覽!$B$6="","","Day "&(A{r}-旅程總覽!$B$6+1))&"（週"&MID("日一二三四五六",WEEKDAY(A{r}),1)&"）")'.format(r=r))
    it.cell(r, 9, '=IF(A{r}="","",IF(COUNTIF($A$5:A{r},A{r})=1,SUMIF($A$5:$A$84,A{r},$G$5:$G$84),""))'.format(r=r))
    for col in range(1, 10):
        c = it.cell(r, col); c.border = BORDER; c.font = font(C)
        if col not in (2, 9): c.fill = INPUT_FILL
        if col == 1: c.number_format = "yyyy/m/d"
        if col in (7, 9): c.number_format = JP
dvt = DataValidation(type="list", formula1='"上午,中午,下午,晚上,全天,深夜"', allow_blank=True); it.add_data_validation(dvt); dvt.add("C5:C84")
dvy = DataValidation(type="list", formula1='"是,否,已預約"', allow_blank=True); it.add_data_validation(dvy); dvy.add("F5:F84")
it.conditional_formatting.add("F5:F84", FormulaRule(formula=['F5="是"'], fill=AMBER_FILL))
widths(it, {"A": 12, "B": 14, "C": 8, "D": 34, "E": 14, "F": 10, "G": 16, "H": 22, "I": 18})
it.freeze_panes = "A5"; landscape(it)

# ---------- 住宿交通 ----------
bk = wb.create_sheet("住宿交通")
title(bk, "住宿與交通訂位", "晚數自動計算；取消期限 7 天內標黃色、已過標灰色。", cjk=C)
header_row(bk, 4, ["類型", "名稱", "入住／使用日", "退房／結束日", "晚數", "訂位代號", "訂位平台", "取消期限", "付款狀態", "金額", "幣別", "備註"], cjk=C)
bks = [("住宿", "淺草站前飯店（範例）", D(2027, 2, 4), D(2027, 2, 7), None, "ABC123", "訂房網站", D(2027, 1, 30), "到付", 66000, "JPY", "雙人房 ×2"),
       ("住宿", "新宿商務飯店（範例）", D(2027, 2, 7), D(2027, 2, 9), None, "XY7788", "官網", D(2027, 2, 5), "已付清", 9800, "TWD", ""),
       ("機票", "台北 ⇄ 東京 來回", D(2027, 2, 4), D(2027, 2, 9), None, "QWE45", "航空公司官網", None, "已付清", 52000, "TWD", "4 人"),
       ("交通", "機場巴士來回票", D(2027, 2, 4), D(2027, 2, 9), None, "", "現場購買", None, "到付", 12800, "JPY", "4 人")]
for i in range(25):
    r = 5 + i
    if i < len(bks):
        for col, v in enumerate(bks[i], 1):
            if v is not None: bk.cell(r, col, v)
    bk.cell(r, 5, '=IF(OR(A{r}<>"住宿",C{r}="",D{r}=""),"",D{r}-C{r})'.format(r=r))
    for col in range(1, 13):
        c = bk.cell(r, col); c.border = BORDER; c.font = font(C)
        if col != 5: c.fill = INPUT_FILL
        if col in (3, 4, 8): c.number_format = "yyyy/m/d"
        if col == 10: c.number_format = NT
dva = DataValidation(type="list", formula1='"住宿,機票,交通,票券,租車,其他"', allow_blank=True); bk.add_data_validation(dva); dva.add("A5:A29")
dvp = DataValidation(type="list", formula1='"已付清,到付,訂金,未付"', allow_blank=True); bk.add_data_validation(dvp); dvp.add("I5:I29")
dvc = DataValidation(type="list", formula1='"JPY,TWD"', allow_blank=True); bk.add_data_validation(dvc); dvc.add("K5:K29")
bk.conditional_formatting.add("H5:H29", FormulaRule(formula=['AND(H5<>"",H5<TODAY())'], fill=GREY_FILL))
bk.conditional_formatting.add("H5:H29", FormulaRule(formula=['AND(H5<>"",H5>=TODAY(),H5-TODAY()<=7)'], fill=AMBER_FILL))
bk["A31"] = "訂位合計（換算台幣）"; bk["A31"].font = font(C, bold=True)
bk["D31"] = '=SUMIF(K5:K29,"TWD",J5:J29)+SUMIF(K5:K29,"JPY",J5:J29)*旅程總覽!B8'; bk["D31"].number_format = NT; bk["D31"].font = font(C, bold=True)
bk["F31"] = "其中到付／未付（台幣）"; bk["F31"].font = font(C, bold=True)
bk["I31"] = ('=SUMIFS(J5:J29,K5:K29,"TWD",I5:I29,"到付")+SUMIFS(J5:J29,K5:K29,"TWD",I5:I29,"未付")'
             '+(SUMIFS(J5:J29,K5:K29,"JPY",I5:I29,"到付")+SUMIFS(J5:J29,K5:K29,"JPY",I5:I29,"未付"))*旅程總覽!B8')
bk["I31"].number_format = NT; bk["I31"].font = font(C, bold=True)
widths(bk, {"A": 8, "B": 26, "C": 13, "D": 13, "E": 6, "F": 11, "G": 13, "H": 13, "I": 10, "J": 11, "K": 7, "L": 16})
bk.freeze_panes = "A5"; landscape(bk)

# ---------- 旅費記帳 ----------
ex = wb.create_sheet("旅費記帳")
title(ex, "旅費記帳", "日圓依「旅程總覽」匯率自動換算台幣。分攤：全員均分，或選某位旅伴＝個人花費不分攤。", cjk=C)
ex["A3"] = "合計（台幣）"; ex["A3"].font = font(C, bold=True)
ex["B3"] = "=SUM(I6:I%d)" % (5 + NE); ex["B3"].number_format = NT; ex["B3"].font = font(C, bold=True, color=DARK)
ex["C3"] = "日圓現金支出"; ex["C3"].font = font(C, bold=True)
ex["D3"] = '=SUMIFS(G6:G%d,F6:F%d,"JPY",E6:E%d,"現金")' % (5 + NE, 5 + NE, 5 + NE); ex["D3"].number_format = JP; ex["D3"].font = font(C, bold=True, color=DARK)
header_row(ex, 5, ["日期", "類別", "項目", "地點／店家", "付款方式", "幣別", "金額", "誰先付", "台幣金額", "分攤方式"], cjk=C)
exs = [(D(2027, 2, 4), "交通", "Suica 儲值 ×4", "成田機場", "現金", "JPY", 8000, "小安", None, "全員均分"),
       (D(2027, 2, 4), "餐飲", "壽司晚餐", "淺草", "信用卡", "JPY", 14600, "阿哲", None, "全員均分"),
       (D(2027, 2, 5), "門票／體驗", "teamLab 門票 ×4", "線上購票", "信用卡", "JPY", 16800, "Mia", None, "全員均分"),
       (D(2027, 2, 5), "購物", "藥妝", "上野", "信用卡", "JPY", 7200, "宜君", None, "宜君"),
       (D(2027, 2, 6), "餐飲", "中華街午餐", "橫濱", "現金", "JPY", 9800, "小安", None, "全員均分"),
       (D(2027, 1, 20), "網路／通訊", "eSIM ×4", "線上", "信用卡", "TWD", 1560, "阿哲", None, "全員均分")]
for i in range(NE):
    r = 6 + i
    if i < len(exs):
        for col, v in enumerate(exs[i], 1):
            if v is not None: ex.cell(r, col, v)
    ex.cell(r, 9, '=IF(G{r}="","",IF(F{r}="JPY",ROUND(G{r}*旅程總覽!$B$8,0),G{r}))'.format(r=r))
    for col in range(1, 11):
        c = ex.cell(r, col); c.border = BORDER; c.font = font(C)
        if col != 9: c.fill = INPUT_FILL
        if col == 1: c.number_format = "yyyy/m/d"
        if col in (7, 9): c.number_format = NT
lists = wb.create_sheet("清單")
lists["A1"] = "類別"; lists["B1"] = "分攤選項"
for i, cat in enumerate(CATS): lists.cell(2 + i, 1, cat)
lists["B2"] = "全員均分"
for i in range(6): lists.cell(3 + i, 2, '=IF(旅程總覽!B%d="","",旅程總覽!B%d)' % (12 + i, 12 + i))
lists.sheet_state = "hidden"
dv1 = DataValidation(type="list", formula1="=清單!$A$2:$A$8", allow_blank=True); ex.add_data_validation(dv1); dv1.add("B6:B%d" % (5 + NE))
dv2 = DataValidation(type="list", formula1='"現金,信用卡,IC卡,行動支付,其他"', allow_blank=True); ex.add_data_validation(dv2); dv2.add("E6:E%d" % (5 + NE))
dv3 = DataValidation(type="list", formula1='"JPY,TWD"', allow_blank=True); ex.add_data_validation(dv3); dv3.add("F6:F%d" % (5 + NE))
dv4 = DataValidation(type="list", formula1="=旅程總覽!$B$12:$B$17", allow_blank=True); ex.add_data_validation(dv4); dv4.add("H6:H%d" % (5 + NE))
dv5 = DataValidation(type="list", formula1="=清單!$B$2:$B$8", allow_blank=True); ex.add_data_validation(dv5); dv5.add("J6:J%d" % (5 + NE))
ex.conditional_formatting.add("J6:J%d" % (5 + NE), FormulaRule(formula=['AND(G6<>"",J6="")'], fill=RED_FILL))
widths(ex, {"A": 12, "B": 12, "C": 24, "D": 14, "E": 10, "F": 7, "G": 11, "H": 10, "I": 11, "J": 11})
ex.freeze_panes = "A6"; landscape(ex)

# ---------- 分帳結算 ----------
st = wb.create_sheet("分帳結算")
title(st, "分帳結算", "差額為正＝別人要還他；為負＝他要付出去。金額為台幣。", cjk=C)
header_row(st, 4, ["旅伴", "先付了", "全員均分應負擔", "個人花費", "應負擔合計", "差額", "結果"], cjk=C)
R = "旅費記帳!$%s$6:$%s$" + str(5 + NE)
for i in range(6):
    r = 5 + i
    st.cell(r, 1, '=IF(旅程總覽!B%d="","",旅程總覽!B%d)' % (12 + i, 12 + i))
    st.cell(r, 2, '=IF(A{r}="","",SUMIF({H},A{r},{I}))'.format(r=r, H=R % ("H", "H"), I=R % ("I", "I")))
    st.cell(r, 3, '=IF(A{r}="","",IF(旅程總覽!$B$18=0,0,SUMIF({J},"全員均分",{I})/旅程總覽!$B$18))'.format(r=r, J=R % ("J", "J"), I=R % ("I", "I")))
    st.cell(r, 4, '=IF(A{r}="","",SUMIF({J},A{r},{I}))'.format(r=r, J=R % ("J", "J"), I=R % ("I", "I")))
    st.cell(r, 5, '=IF(A{r}="","",C{r}+D{r})'.format(r=r))
    st.cell(r, 6, '=IF(A{r}="","",ROUND(B{r}-E{r},0))'.format(r=r))
    st.cell(r, 7, '=IF(A{r}="","",IF(F{r}>0,"可收回 "&TEXT(F{r},"#,##0")&" 元",IF(F{r}<0,"需付出 "&TEXT(-F{r},"#,##0")&" 元","已結清")))'.format(r=r))
    for col in range(1, 8):
        c = st.cell(r, col); c.border = BORDER; c.font = font(C)
        if 2 <= col <= 6: c.number_format = '#,##0;-#,##0;0'
st.conditional_formatting.add("F5:G10", FormulaRule(formula=['AND(ISNUMBER($F5),$F5>0)'], fill=GREEN_FILL))
st.conditional_formatting.add("F5:G10", FormulaRule(formula=['AND(ISNUMBER($F5),$F5<0)'], fill=RED_FILL))
st["A12"] = "合計檢查（差額加總應接近 0）"; st["A12"].font = font(C, italic=True, color="6B7280")
st["F12"] = "=SUM(F5:F10)"; st["F12"].number_format = '#,##0;-#,##0;0'
# suggested transfers: greedy, up to 5 steps, using helper columns
st["A14"] = "建議轉帳方式"; st["A14"].font = font(C, bold=True, size=12, color=DARK)
header_row(st, 15, ["步驟", "付款人", "收款人", "金額（元）"], cjk=C)
# helper: running balances per step in columns J..O (6 people), rows 16..21 (state before each step)
st["J4"] = "（計算用欄位）"; st["J4"].font = font(C, size=9, color="9CA3AF")
for p in range(6):
    st.cell(15, 10 + p, "=A%d" % (5 + p)).font = font(C, size=9, color="9CA3AF")
    st.cell(16, 10 + p, '=IF(A{0}="",0,N(F{0}))'.format(5 + p)).font = font(C, size=9, color="9CA3AF")
cols = "JKLMNO"
for s in range(5):
    r = 16 + s
    rng = "$J{r}:$O{r}".format(r=r)
    mn = "MIN(%s)" % rng; mx = "MAX(%s)" % rng
    amt = "MIN(-%s,%s)" % (mn, mx)
    st.cell(r, 1, s + 1)
    st.cell(r, 2, '=IF({a}<1,"",INDEX($J$15:$O$15,MATCH({mn},{rng},0)))'.format(a=amt, mn=mn, rng=rng))
    st.cell(r, 3, '=IF({a}<1,"",INDEX($J$15:$O$15,MATCH({mx},{rng},0)))'.format(a=amt, mx=mx, rng=rng))
    st.cell(r, 4, '=IF({a}<1,"",{a})'.format(a=amt)).number_format = NT
    for col in range(1, 5): st.cell(r, col).border = BORDER; st.cell(r, col).font = font(C)
    if s < 4:
        for p, cl in enumerate(cols):
            # next state: payer (first min) +amt, receiver (first max) -amt
            f = ('={c}{r}+IF(N($D{r})=0,0,IF(COLUMN()-9=MATCH(MIN({rng}),{rng},0),$D{r},0)-IF(COLUMN()-9=MATCH(MAX({rng}),{rng},0),$D{r},0))'
                 .format(c=cl, r=r, rng=rng))
            st.cell(r + 1, 10 + p, f).font = font(C, size=9, color="9CA3AF")
widths(st, {"A": 16, "B": 12, "C": 16, "D": 12, "E": 13, "F": 11, "G": 18, "H": 3, "I": 3})
landscape(st)

# ---------- 行李清單 ----------
PACK = {"證件／金錢": ["護照", "機票／電子機票", "住宿訂位確認", "入境 QR Code 截圖", "信用卡 ×2", "日圓現金", "台幣（回程用）", "IC 卡", "旅平險保單資訊", "緊急聯絡資訊"],
        "電子產品": ["手機", "充電線", "充電頭", "行動電源（隨身攜帶）", "網卡／eSIM", "轉接頭／延長線", "耳機", "相機與記憶卡", "相機電池", "手錶充電器"],
        "衣物": ["上衣", "褲子／裙子", "外套", "保暖衣物", "睡衣", "內衣褲", "襪子", "好走的鞋", "帽子／圍巾", "手套"],
        "盥洗保養": ["牙刷牙膏", "洗面乳", "保養品", "防曬", "隱形眼鏡／眼鏡", "刮鬍刀", "梳子", "髮圈", "護唇膏", "化妝品"],
        "藥品": ["個人常用藥", "感冒藥", "腸胃藥", "止痛藥", "暈車藥", "OK 繃", "口罩", "乾洗手", "暖暖包", "生理用品"],
        "其他": ["購物袋", "小包包", "摺疊傘", "筆", "水壺", "濕紙巾／面紙", "衣架／曬衣夾", "零錢包", "小鎖", "伴手禮清單"]}
pk = wb.create_sheet("行李清單")
title(pk, "行李清單", "準備好就在「已準備」欄選 ✔，可自行修改品項。", cjk=C)
pk["A3"] = "完成率"; pk["A3"].font = font(C, bold=True)
pk["C3"] = '=IFERROR(COUNTIF(C6:C75,"✔")/COUNTA(B6:B75),0)'; pk["C3"].number_format = "0%"; pk["C3"].font = font(C, bold=True, size=14, color=DARK)
pk["B3"] = '=COUNTIF(C6:C75,"✔")&" / "&COUNTA(B6:B75)'
header_row(pk, 5, ["分類", "品項", "已準備", "備註"], cjk=C)
r = 6
for cat, items in PACK.items():
    for j, it_ in enumerate(items):
        pk.cell(r, 1, cat); pk.cell(r, 2, it_)
        if r < 14: pk.cell(r, 3, "✔")
        r += 1
for rr in range(6, 76):
    for col in range(1, 5):
        c = pk.cell(rr, col); c.border = BORDER; c.font = font(C); c.fill = INPUT_FILL
    pk.cell(rr, 3).alignment = Alignment(horizontal="center")
dvk = DataValidation(type="list", formula1='"✔"', allow_blank=True); pk.add_data_validation(dvk); dvk.add("C6:C75")
pk.conditional_formatting.add("A6:D75", FormulaRule(formula=['$C6="✔"'], fill=GREEN_FILL))
widths(pk, {"A": 14, "B": 26, "C": 9, "D": 30})
pk.freeze_panes = "A6"

wb.move_sheet("清單", offset=10)
wb.save(OUT)
print("saved", OUT)
