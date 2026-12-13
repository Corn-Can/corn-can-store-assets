"""婚禮籌備＆喜宴賓客桌次管理表 Excel 範本（繁體中文）。"""
import sys, os, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, PatternFill
from common import *

OUT = sys.argv[1]
D = dt.date
NG, NTB, NB, NK = 400, 50, 60, 60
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


def kpi(ws, r, c, label, formula, fmtc="0"):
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
db = wb.create_sheet("總覽"); gl = wb.create_sheet("賓客名單"); tb = wb.create_sheet("桌次安排")
bg = wb.create_sheet("預算支出"); tk = wb.create_sheet("籌備進度"); st = wb.create_sheet("基本設定")

howto(hw, "婚禮籌備＆喜宴賓客桌次管理表 － 使用說明", [
    "## 內含工作表（共 7 張）",
    "使用說明：本頁。",
    "總覽：婚宴倒數天數、邀請人數、已回覆出席／不出席／未回覆、預估出席人數、建議桌數、尚未排桌人數、素食與兒童椅數量、喜餅數量、預算與已付款、禮金合計，以及男方／女方／共同賓客分別統計。",
    "賓客名單：最多 400 組賓客。填方別、關係、喜帖寄送方式、出席回覆、出席人數、素食、兒童椅、桌號、喜餅與禮金，自動算出「預估人數」。",
    "桌次安排：最多 50 桌。填桌名（例如主桌、男方同事桌），自動統計每桌已排人數、素食、兒童椅與剩餘座位，超過座位數會標紅。",
    "預算支出：婚宴場地、婚紗攝影、喜餅、喜帖、婚戒、新娘秘書等項目的預算、訂金、尾款與付款期限；喜宴餐費會依桌數、每桌價格與服務費自動估算。",
    "籌備進度：從婚前 12 個月到婚禮當天的 40 項籌備清單，依婚宴日期自動算出每項的建議完成日，逾期或 30 天內到期會標色。",
    "基本設定：新人姓名、婚宴日期與場地、每桌人數、每桌價格、服務費比例，以及關係分類與預算類別清單（可自行修改，下拉選單會跟著更新）。",
    "## 快速開始",
    "1. 刪除範例資料（選取黃色格子按 Delete）。請不要刪除整列或整欄，公式在裡面。",
    "2. 到「基本設定」填婚宴日期、每桌人數、每桌價格與服務費比例（依你和場地談好的內容填寫）。",
    "3. 到「賓客名單」列出想邀請的人，一組一列（例如一家三口算一組，出席人數填 3）。",
    "4. 寄出喜帖後把「邀請狀態」改成已邀請；收到回覆就改「出席回覆」並更新人數。",
    "5. 人數差不多確定後，到「桌次安排」幫每桌取名，再回「賓客名單」填桌號，看每桌剩幾個位子。",
    "6. 「預算支出」記錄每筆訂金與尾款；「籌備進度」完成一項就在「完成」欄選 ✓。",
    "## 計算方式",
    "預估人數：回覆「出席」→ 以出席人數計；「未回覆」→ 也先以出席人數計（保守估算，避免桌數不夠）；「不出席」→ 0。只想算已確認出席的，看總覽的「已確認出席人數」。",
    "建議桌數 = 預估出席人數 ÷ 每桌人數，無條件進位。每桌人數可在「基本設定」改（常見 10～12 人，以場地規定為準）。",
    "喜宴餐費估算 = 桌數 × 每桌價格 ×（1 + 服務費比例）。桌數預設用「建議桌數」，也可以在基本設定直接填你和場地確定的桌數。",
    "籌備進度的建議完成日 = 婚宴日期 － 提前天數。提前天數只是一般參考，可以依自己的節奏修改。",
    "禮金合計只加總你填入的金額，方便事後對帳與回禮；不代表任何建議金額。",
    "## 適用軟體",
    "Microsoft Excel 2010 以上（Windows／Mac）、Excel 網頁版、Google 試算表（檔案 > 匯入）、LibreOffice Calc。不含巨集。",
    "Corn_Can 製作。僅供個人使用，請勿轉售或分享檔案。",
], cjk=True)

# ---------- 基本設定
title(st, "基本設定", "黃色格子請自行填寫；清單可修改，下拉選單會自動更新。", cjk=True)
info = [("新郎", "王小明"), ("新娘", "陳小美"), ("婚宴日期", D(2027, 3, 20)), ("婚宴場地", "（範例）○○飯店 3F 宴會廳"),
        ("每桌人數", 10), ("每桌價格（未含服務費）", 16800), ("服務費比例", 0.1),
        ("確定桌數（未定可留空，會用建議桌數）", 25), ("婚宴總預算", 800000)]
for i, (k, v) in enumerate(info):
    r = 4 + i
    st.cell(row=r, column=1, value=k).font = font(CJ, size=11, bold=True)
    c = st.cell(row=r, column=2, value=v); c.fill = INPUT_FILL
    st.cell(row=r, column=1).border = c.border = BORDER
st["B6"].number_format = "yyyy/m/d"; st["B9"].number_format = NTD; st["B10"].number_format = "0%"; st["B12"].number_format = NTD
lists = {"方別": ["男方", "女方", "共同"],
         "關係分類": ["男方親戚", "女方親戚", "男方同事", "女方同事", "男方朋友", "女方朋友", "共同朋友", "同學", "長輩貴賓", "伴郎伴娘", "其他"],
         "預算類別": ["婚宴場地", "婚紗攝影", "婚禮攝影／錄影", "新娘秘書", "喜餅", "喜帖", "婚戒金飾", "婚禮佈置", "主持人／樂團",
                  "禮服西裝", "蜜月旅行", "交通", "小物伴手禮", "紅包車馬費", "其他"]}
LN = 20
for k, (name, vals) in enumerate(lists.items()):
    col = 1 + k
    header_row(st, 15, [name], cjk=True, start_col=col)
    for i, v in enumerate(vals): st.cell(row=16 + i, column=col, value=v)
    for r in range(16, 16 + LN):
        c = st.cell(row=r, column=col); c.fill = INPUT_FILL; c.border = BORDER; c.font = font(CJ, size=10)
widths(st, {"A": 36, "B": 30, "C": 20})
landscape(st)
DAY, SEAT, PRICE, SVC, FIXT, BUD = "基本設定!$B$6", "基本設定!$B$8", "基本設定!$B$9", "基本設定!$B$10", "基本設定!$B$11", "基本設定!$B$12"
SIDE, REL, CAT = "基本設定!$A$16:$A$35", "基本設定!$B$16:$B$35", "基本設定!$C$16:$C$35"

# ---------- 賓客名單
title(gl, "賓客名單", "一組賓客一列。黃色 = 自行填寫；白色 = 自動計算。", cjk=True)
gl["A3"] = "綠色＝確認出席；灰色＝不出席；橘色＝已邀請但未回覆。預估人數：出席與未回覆都先計入。"
gl["A3"].font = font(CJ, size=9, italic=True, color="6B7280")
heads = ["姓名／家庭", "方別", "關係", "電話", "喜帖", "邀請狀態", "出席回覆", "出席人數", "素食人數", "兒童椅",
         "桌號", "喜餅", "禮金", "預估人數", "備註"]
header_row(gl, 4, heads, cjk=True)
ex = [("王爸王媽", "男方", "長輩貴賓", "", "紙本", "已邀請", "出席", 2, 0, 0, 1, "", None, "主桌"),
      ("林叔叔一家", "男方", "男方親戚", "0912-000-000", "紙本", "已邀請", "出席", 4, 1, 1, 3, "要", 6600, ""),
      ("陳阿姨", "女方", "女方親戚", "", "紙本", "已邀請", "未回覆", 2, 0, 0, 4, "要", None, "再打電話確認"),
      ("小美公司同事", "女方", "女方同事", "", "電子", "已邀請", "出席", 8, 2, 0, 5, "", None, "部門一起"),
      ("大學室友 阿傑", "共同", "同學", "", "電子", "已邀請", "不出席", 1, 0, 0, None, "要", 2600, "人在國外，禮到"),
      ("小明高中同學", "男方", "男方朋友", "", "電子", "未邀請", "未回覆", 3, 0, 0, None, "", None, "")]
for i, e in enumerate(ex):
    for j, col in enumerate([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 15]):
        if e[j] not in (None, ""): gl.cell(row=5 + i, column=col, value=e[j])
for r in range(5, 5 + NG):
    gl.cell(row=r, column=14, value=f'=IF(A{r}="","",IF(G{r}="不出席",0,IF(H{r}="",1,H{r})))')
grid(gl, 5, 4 + NG, 1, 15, input_cols=tuple(range(1, 14)) + (15,), fmt={13: NTD})
dv_list(gl, f"={SIDE}", f"B5:B{4+NG}"); dv_list(gl, f"={REL}", f"C5:C{4+NG}")
dv_list(gl, '"紙本,電子,不寄"', f"E5:E{4+NG}"); dv_list(gl, '"未邀請,已邀請"', f"F5:F{4+NG}")
dv_list(gl, '"出席,不出席,未回覆"', f"G5:G{4+NG}"); dv_list(gl, '"要,不要"', f"L5:L{4+NG}")
rng = f"A5:O{4+NG}"
gl.conditional_formatting.add(rng, FormulaRule(formula=['$G5="不出席"'], fill=GREY_FILL, stopIfTrue=True))
gl.conditional_formatting.add(rng, FormulaRule(formula=['$G5="出席"'], fill=GREEN_FILL, stopIfTrue=True))
gl.conditional_formatting.add(rng, FormulaRule(formula=['AND($F5="已邀請",$G5<>"出席",$G5<>"不出席")'], fill=AMBER_FILL))
gl.freeze_panes = "B5"; gl.auto_filter.ref = f"A4:O{4+NG}"
widths(gl, {"A": 18, "B": 7, "C": 11, "D": 14, "E": 7, "F": 9, "G": 9, "H": 8, "I": 8, "J": 7, "K": 6, "L": 6,
            "M": 10, "N": 8, "O": 20})
landscape(gl); gl.print_title_rows = "4:4"
G = lambda c: f"賓客名單!${c}$5:${c}${4+NG}"

# ---------- 桌次安排
title(tb, "桌次安排", "幫每桌取名，再到「賓客名單」填桌號。已排人數只計算預估會出席的賓客。", cjk=True)
tb["A3"] = '="每桌座位："&' + SEAT + '&" 人　｜　已排桌數："&COUNTIF(D5:D54,">0")&" 桌　｜　尚未排桌："&SUMPRODUCT((' + G("A") + '<>"")*(' + G("K") + '="")*N(+' + G("N") + '))&" 人"'
tb["A3"].font = font(CJ, size=11, bold=True, color=DARK)
header_row(tb, 4, ["桌號", "桌名", "座位數", "已排人數", "剩餘座位", "素食", "兒童椅", "狀態", "備註"], cjk=True)
names = ["主桌", "男方親戚桌", "男方親戚桌", "女方親戚桌", "女方同事桌"]
for i in range(NTB):
    r = 5 + i
    tb.cell(row=r, column=1, value=i + 1)
    if i < len(names): tb.cell(row=r, column=2, value=names[i])
    tb.cell(row=r, column=3, value=f'=IF(B{r}="","",{SEAT})')
    tb.cell(row=r, column=4, value=f'=SUMIFS({G("N")},{G("K")},A{r})')
    tb.cell(row=r, column=5, value=f'=IF(C{r}="","",C{r}-D{r})')
    tb.cell(row=r, column=6, value=f'=SUMIFS({G("I")},{G("K")},A{r},{G("N")},">0")')
    tb.cell(row=r, column=7, value=f'=SUMIFS({G("J")},{G("K")},A{r},{G("N")},">0")')
    tb.cell(row=r, column=8, value=f'=IF(AND(B{r}="",D{r}=0),"",IF(B{r}="","有人但未命名",IF(E{r}<0,"超出 "&-E{r}&" 人",IF(E{r}=0,"剛好坐滿","還有 "&E{r}&" 位"))))')
grid(tb, 5, 4 + NTB, 1, 9, input_cols=(2, 9))
tb.conditional_formatting.add(f"A5:I{4+NTB}", FormulaRule(formula=['OR(LEFT($H5,2)="超出",$H5="有人但未命名")'], fill=RED_FILL, stopIfTrue=True))
tb.conditional_formatting.add(f"A5:I{4+NTB}", FormulaRule(formula=['$H5="剛好坐滿"'], fill=GREEN_FILL))
tb["K4"] = "座位數預設＝基本設定的每桌人數；個別桌要不同，可直接覆蓋 C 欄數字。"
tb["K4"].font = font(CJ, size=9, italic=True, color="6B7280")
widths(tb, {"A": 6, "B": 18, "C": 8, "D": 9, "E": 9, "F": 7, "G": 8, "H": 14, "I": 22})
tb.freeze_panes = "A5"
landscape(tb)

# ---------- 預算支出
title(bg, "預算支出", "每筆訂金、尾款與付款期限。第一列喜宴餐費自動估算。", cjk=True)
header_row(bg, 4, ["項目", "類別", "廠商", "預算", "訂金", "訂金付款日", "尾款", "尾款期限", "已付合計", "未付", "狀態", "備註"], cjk=True)
bg["A5"] = "喜宴餐費（自動估算）"; bg["B5"] = "婚宴場地"
bg["D5"] = f'=IF({FIXT}<>"",{FIXT},總覽!$A$8)*{PRICE}*(1+{SVC})'
bex = [("婚紗攝影套組", "婚紗攝影", "（範例）○○婚紗", 60000, 20000, D(2026, 10, 5), None, D(2027, 2, 28)),
       ("新娘秘書", "新娘秘書", "", 18000, 5000, D(2026, 11, 12), None, D(2027, 3, 20)),
       ("喜餅", "喜餅", "", 60000, None, None, None, D(2027, 2, 20)),
       ("婚戒", "婚戒金飾", "", 50000, 50000, D(2026, 9, 1), None, None),
       ("喜帖印製", "喜帖", "", 8000, None, None, None, D(2027, 1, 20))]
bg["E5"] = 30000; bg["F5"] = D(2026, 9, 20); bg["H5"] = D(2027, 3, 20)
for i, e in enumerate(bex):
    for j, v in enumerate(e):
        if v not in (None, ""): bg.cell(row=6 + i, column=1 + j, value=v)
for r in range(5, 5 + NB):
    bg.cell(row=r, column=9, value=f'=IF(A{r}="","",N(E{r})+N(G{r}))')
    bg.cell(row=r, column=10, value=f'=IF(A{r}="","",MAX(N(D{r})-I{r},0))')
    bg.cell(row=r, column=11, value=f'=IF(A{r}="","",IF(J{r}=0,"已付清",IF(H{r}="","未付清",IF(H{r}<TODAY(),"已過期限",IF(H{r}-TODAY()<=30,"30 天內要付","未付清")))))')
grid(bg, 5, 4 + NB, 1, 12, input_cols=(1, 2, 3, 4, 5, 6, 7, 8, 12), fmt={4: NTD, 5: NTD, 6: "yyyy/m/d", 7: NTD, 8: "yyyy/m/d", 9: NTD, 10: NTD})
bg["D5"].fill = PatternFill(fill_type=None)
dv_list(bg, f"={CAT}", f"B5:B{4+NB}")
bg.conditional_formatting.add(f"A5:L{4+NB}", FormulaRule(formula=['$K5="已過期限"'], fill=RED_FILL, stopIfTrue=True))
bg.conditional_formatting.add(f"A5:L{4+NB}", FormulaRule(formula=['$K5="30 天內要付"'], fill=AMBER_FILL, stopIfTrue=True))
bg.conditional_formatting.add(f"A5:L{4+NB}", FormulaRule(formula=['$K5="已付清"'], fill=GREEN_FILL))
bg["A3"] = '="預算合計：NT$"&TEXT(SUM(D5:D64),"#,##0")&"　｜　已付：NT$"&TEXT(SUM(I5:I64),"#,##0")&"　｜　未付：NT$"&TEXT(SUM(J5:J64),"#,##0")&"　｜　總預算剩餘：NT$"&TEXT(' + BUD + '-SUM(D5:D64),"#,##0")'
bg["A3"].font = font(CJ, size=11, bold=True, color=DARK)
widths(bg, {"A": 20, "B": 12, "C": 16, "D": 13, "E": 12, "F": 11, "G": 12, "H": 11, "I": 13, "J": 13, "K": 12, "L": 18})
bg.freeze_panes = "B5"
landscape(bg); bg.print_title_rows = "4:4"

# ---------- 籌備進度
title(tk, "籌備進度", "建議完成日 = 婚宴日期 − 提前天數。提前天數可自行修改，也可以新增項目。", cjk=True)
header_row(tk, 4, ["階段", "項目", "提前天數", "建議完成日", "負責人", "完成", "狀態", "備註"], cjk=True)
tasks = [("婚前 12～9 個月", "討論預算上限與雙方家長期望", 365), ("婚前 12～9 個月", "決定婚宴日期與大約人數", 330),
         ("婚前 12～9 個月", "參觀場地、比較方案並下訂", 300), ("婚前 12～9 個月", "列出初步賓客名單", 300),
         ("婚前 12～9 個月", "預約婚紗攝影", 270), ("婚前 12～9 個月", "預約婚禮攝影／錄影", 270),
         ("婚前 8～6 個月", "預約新娘秘書並試妝", 210), ("婚前 8～6 個月", "選婚戒", 200),
         ("婚前 8～6 個月", "拍婚紗照", 180), ("婚前 8～6 個月", "預約主持人／樂團", 180),
         ("婚前 8～6 個月", "決定伴郎伴娘", 180), ("婚前 5～4 個月", "試菜、確認菜單", 140),
         ("婚前 5～4 個月", "選喜餅並試吃", 130), ("婚前 5～4 個月", "設計喜帖與電子喜帖", 120),
         ("婚前 5～4 個月", "決定婚禮佈置風格", 120), ("婚前 5～4 個月", "安排蜜月行程", 120),
         ("婚前 3 個月", "確定賓客名單與地址", 90), ("婚前 3 個月", "訂禮服、西裝或租借", 90),
         ("婚前 3 個月", "準備婚禮小物", 80), ("婚前 3 個月", "討論婚禮流程與儀式", 75),
         ("婚前 2 個月", "寄送喜帖／電子喜帖", 60), ("婚前 2 個月", "訂喜餅數量", 50),
         ("婚前 2 個月", "製作成長影片或婚禮影片", 45), ("婚前 1 個月", "確認出席人數與桌數", 30),
         ("婚前 1 個月", "排桌次", 25), ("婚前 1 個月", "與場地確認流程、音響、佈置", 21),
         ("婚前 1 個月", "準備紅包、車馬費", 20), ("婚前 1 個月", "安排收禮台人員", 20),
         ("婚前 1 個月", "發送喜餅", 14), ("婚前 2 週", "最後確認各廠商時間表", 14),
         ("婚前 2 週", "準備婚禮當天物品清單", 10), ("婚前 1 週", "最終人數回報場地", 7),
         ("婚前 1 週", "交代伴郎伴娘、工作人員分工", 7), ("婚前 1 週", "整理禮服配件、鞋子", 5),
         ("婚前 1 週", "確認交通與接送", 3), ("婚前 1 週", "好好休息", 1),
         ("婚禮當天", "帶齊婚戒、證件、紅包", 0), ("婚禮當天", "收禮台交接禮金與簽名簿", 0),
         ("婚後", "對帳禮金、寄感謝卡或訊息", -14), ("婚後", "結清所有廠商尾款", -14)]
for i, (ph, t, d) in enumerate(tasks):
    r = 5 + i
    tk.cell(row=r, column=1, value=ph); tk.cell(row=r, column=2, value=t); tk.cell(row=r, column=3, value=d)
tk["E5"] = "兩人"; tk["F5"] = "✓"; tk["F6"] = "✓"; tk["F7"] = "✓"; tk["E7"] = "小明"
for r in range(5, 5 + NK):
    tk.cell(row=r, column=4, value=f'=IF(OR(B{r}="",C{r}="",{DAY}=""),"",{DAY}-C{r})')
    tk.cell(row=r, column=7, value=f'=IF(B{r}="","",IF(F{r}="✓","已完成",IF(D{r}="","",IF(D{r}<TODAY(),"已逾期",IF(D{r}-TODAY()<=30,"30 天內","未開始")))))')
grid(tk, 5, 4 + NK, 1, 8, input_cols=(1, 2, 3, 5, 6, 8), fmt={4: "yyyy/m/d"})
dv_list(tk, '"✓"', f"F5:F{4+NK}")
tk.conditional_formatting.add(f"A5:H{4+NK}", FormulaRule(formula=['$G5="已完成"'], fill=GREEN_FILL, stopIfTrue=True))
tk.conditional_formatting.add(f"A5:H{4+NK}", FormulaRule(formula=['$G5="已逾期"'], fill=RED_FILL, stopIfTrue=True))
tk.conditional_formatting.add(f"A5:H{4+NK}", FormulaRule(formula=['$G5="30 天內"'], fill=AMBER_FILL))
tk["A3"] = '="完成 "&COUNTIF(G5:G64,"已完成")&" / "&COUNTA(B5:B64)&" 項　｜　已逾期："&COUNTIF(G5:G64,"已逾期")&" 項　｜　30 天內到期："&COUNTIF(G5:G64,"30 天內")&" 項"'
tk["A3"].font = font(CJ, size=11, bold=True, color=DARK)
widths(tk, {"A": 16, "B": 30, "C": 9, "D": 12, "E": 10, "F": 6, "G": 10, "H": 22})
tk.freeze_panes = "A5"
landscape(tk); tk.print_title_rows = "4:4"

# ---------- 總覽
title(db, "婚禮籌備總覽", cjk=True)
db["A2"] = f'=IF({DAY}="","請先到「基本設定」填婚宴日期",IF({DAY}>=TODAY(),"距離婚宴還有 "&({DAY}-TODAY())&" 天",TEXT({DAY},"yyyy/m/d")&" 婚宴已舉行"))'
db["A2"].font = font(CJ, size=12, bold=True, color="B45309")
kpi(db, 4, 1, "賓客組數", f'=SUMPRODUCT(--({G("A")}<>""))')
kpi(db, 4, 2, "已確認出席人數", f'=SUMIFS({G("N")},{G("G")},"出席")')
kpi(db, 4, 3, "未回覆人數", f'=SUMPRODUCT(({G("A")}<>"")*({G("G")}<>"出席")*({G("G")}<>"不出席")*N(+{G("N")}))')
kpi(db, 4, 4, "不出席（組）", f'=COUNTIF({G("G")},"不出席")')
kpi(db, 4, 5, "預估出席人數", f'=SUM({G("N")})')
kpi(db, 7, 1, "建議桌數", f'=IF(N({SEAT})=0,0,ROUNDUP(E5/{SEAT},0))')
kpi(db, 7, 2, "已命名桌數", "=COUNTA(桌次安排!$B$5:$B$54)")
kpi(db, 7, 3, "尚未排桌人數", f'=SUMPRODUCT(({G("A")}<>"")*({G("K")}="")*N(+{G("N")}))')
kpi(db, 7, 4, "素食／兒童椅", f'=SUMIFS({G("I")},{G("N")},">0")&" / "&SUMIFS({G("J")},{G("N")},">0")', "@")
kpi(db, 7, 5, "喜餅（盒）", f'=COUNTIF({G("L")},"要")')
kpi(db, 10, 1, "婚宴總預算", f"={BUD}", NTD)
kpi(db, 10, 2, "已列預算合計", "=SUM(預算支出!$D$5:$D$64)", NTD)
kpi(db, 10, 3, "已付款", "=SUM(預算支出!$I$5:$I$64)", NTD)
kpi(db, 10, 4, "未付款", "=SUM(預算支出!$J$5:$J$64)", NTD)
kpi(db, 10, 5, "已登記禮金", f'=SUM({G("M")})', NTD)
db.conditional_formatting.add("C8", FormulaRule(formula=['C8>0'], fill=AMBER_FILL))
db.cell(row=13, column=1, value="男方／女方／共同 統計").font = font(CJ, size=13, bold=True, color=DARK)
header_row(db, 14, ["方別", "組數", "已確認出席", "預估人數", "禮金"], cjk=True)
for i in range(3):
    r = 15 + i
    db.cell(row=r, column=1, value=f"=INDEX({SIDE},{i+1})")
    db.cell(row=r, column=2, value=f'=COUNTIFS({G("B")},A{r},{G("A")},"<>")')
    db.cell(row=r, column=3, value=f'=SUMIFS({G("N")},{G("B")},A{r},{G("G")},"出席")')
    db.cell(row=r, column=4, value=f'=SUMIFS({G("N")},{G("B")},A{r})')
    db.cell(row=r, column=5, value=f'=SUMIFS({G("M")},{G("B")},A{r})')
db.cell(row=18, column=1, value="合計")
for col in "BCDE":
    db[f"{col}18"] = f"=SUM({col}15:{col}17)"
grid(db, 15, 18, 1, 5, fmt={5: NTD})
for col in "ABCDE": db[f"{col}18"].font = font(CJ, size=10, bold=True)
db.cell(row=13, column=7, value="籌備進度").font = font(CJ, size=13, bold=True, color=DARK)
header_row(db, 14, ["狀態", "項目數"], cjk=True, start_col=7)
for i, s in enumerate(["已完成", "已逾期", "30 天內", "未開始"]):
    db.cell(row=15 + i, column=7, value=s); db.cell(row=15 + i, column=8, value=f'=COUNTIF(籌備進度!$G$5:$G$64,G{15+i})')
grid(db, 15, 18, 7, 8)
db.conditional_formatting.add("H16", FormulaRule(formula=['H16>0'], fill=RED_FILL))
db.cell(row=21, column=1, value="依關係分類").font = font(CJ, size=13, bold=True, color=DARK)
header_row(db, 22, ["關係", "組數", "預估人數"], cjk=True)
for i in range(LN):
    r = 23 + i
    db.cell(row=r, column=1, value=f'=IF(INDEX({REL},{i+1})="","",INDEX({REL},{i+1}))')
    db.cell(row=r, column=2, value=f'=IF(A{r}="","",COUNTIFS({G("C")},A{r},{G("A")},"<>"))')
    db.cell(row=r, column=3, value=f'=IF(A{r}="","",SUMIFS({G("N")},{G("C")},A{r}))')
grid(db, 23, 22 + LN, 1, 3)
widths(db, {"A": 22, "B": 22, "C": 22, "D": 22, "E": 22, "F": 3, "G": 12, "H": 10})
landscape(db)

wb.active = 1
if os.environ.get('PREVIEW'):
    for k, v in {'總覽': 'A1:H33', '賓客名單': 'A1:O12', '桌次安排': 'A1:I12', '預算支出': 'A1:L12',
                 '籌備進度': 'A1:H30', '基本設定': 'A1:C35', '使用說明': 'A1:A30'}.items(): wb[k].print_area = v
wb.save(OUT)
print("saved", OUT)
