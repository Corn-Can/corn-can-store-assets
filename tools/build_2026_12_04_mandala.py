"""九宮格目標計畫表（繁體中文）."""
import sys
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule, ColorScaleRule
from openpyxl.styles import Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter as L
from common import *

OUT = sys.argv[1]
CJ = True
wb = Workbook()
hw = wb.active; hw.title = "使用說明"
howto(hw, "2027 九宮格目標計畫表｜使用說明", [
    "## 這份範本可以做什麼",
    "用「九宮格（曼陀羅）思考法」把一個年度核心目標拆成 8 個面向、每個面向再拆成 8 個具體行動，一共 64 個行動。拆完之後自動整理成行動追蹤清單，每月幫各面向打分數，總覽頁自動算出完成率與平均分數。",
    "淺黃色格子是讓你填寫的地方；白色格子有公式，請不要直接覆蓋。",
    "## 1. 九宮格",
    "正中央的深色格子填「年度核心目標」。中間九宮格周圍 8 格填 8 個面向（例如：健康、理財、工作技能…）。",
    "你填的面向名稱會自動出現在外圍 8 個九宮格的中心（深色格），再在每個面向的周圍 8 格寫下具體可執行的行動。",
    "寫行動的小技巧：盡量寫成「看得到、做得到」的句子，例如「每週運動 3 次、每次 30 分鐘」，比「多運動」更容易追蹤。",
    "## 2. 行動追蹤",
    "64 個行動會依面向自動列出（空白的格子會顯示空白）。每個行動可選擇類型（每日／每週／每月／一次性）、預計完成月份、狀態（未開始／進行中／已完成／暫停），並填寫完成日與備註。",
    "狀態為「已完成」會顯示綠色、「進行中」顯示黃色、「暫停」顯示灰色。",
    "## 3. 每月檢核",
    "每個月月底替 8 個面向打 1～5 分（5 分最好），會自動算出當月平均並以顏色深淺呈現，右邊可寫下當月心得與下個月調整。",
    "## 4. 進度總覽",
    "自動統計每個面向的行動數、已完成、進行中、完成率，以及全年每月檢核的平均分數，一眼看出哪個面向需要多花心思。",
    "## 小提醒",
    "範例內容只是示範，選取淺黃色格子後按 Delete 即可清空，請不要整列刪除以免公式跑掉。",
    "可用 Microsoft Excel 2010 以上（Windows／Mac）、Excel 網頁版、Google 試算表、LibreOffice Calc 開啟。九宮格頁已設定為 A4 橫式一頁列印，可以印出來貼在書桌前。",
    "Corn_Can 製作。僅供個人使用，請勿轉售或分享檔案。",
], cjk=True)

AREAS = ["健康", "理財", "工作技能", "學習", "家庭", "人際", "興趣", "心態"]
ACTIONS = {
    "健康": ["每週運動 3 次", "23:30 前睡覺", "每天喝水 2000ml", "每天走 8000 步", "少喝含糖飲料", "每年健康檢查", "每天伸展 10 分鐘", "午餐多一份蔬菜"],
    "理財": ["每天記帳", "每月先存薪水 20%", "建立緊急預備金", "檢視訂閱與月費", "年終獎金先分配", "每季檢查保單", "減少衝動購物", "學習理財基礎知識"],
    "工作技能": ["學會 Excel 樞紐分析", "每月整理工作流程", "完成一張證照", "練習簡報表達", "每週回顧工作成果", "主動提出一個改善提案", "學一項 AI 工具", "更新履歷作品集"],
    "學習": ["每月讀 2 本書", "每天英文 20 分鐘", "上一門線上課程", "寫讀書心得", "每週聽一集 Podcast", "整理學習筆記", "參加一場講座", "教別人一件新學會的事"],
    "家庭": ["每週陪家人吃飯", "每月家庭出遊一次", "固定打電話給爸媽", "一起規劃連假", "分擔家事", "記得家人生日", "拍家庭照片", "睡前不滑手機陪家人"],
    "人際": ["每月約朋友聚會", "主動關心老朋友", "說謝謝與讚美", "認識新同好", "準時赴約", "回覆訊息不拖延", "參加社群活動", "練習傾聽"],
    "興趣": ["學一樣樂器", "每月看一場展覽", "練習攝影", "嘗試新料理", "安排一次旅行", "培養一個運動嗜好", "整理收藏", "每週留一段自己的時間"],
    "心態": ["每天寫三件好事", "每週靜心 3 次", "遇到挫折先休息再判斷", "減少和別人比較", "每月回顧目標", "允許自己不完美", "設定手機使用時間", "每晚規劃隔天三件事"],
}
POS = [(0, 0), (0, 1), (0, 2), (1, 0), (1, 2), (2, 0), (2, 1), (2, 2)]
R0, C0 = 4, 1  # grid top-left (row 4, col A)

g = wb.create_sheet("九宮格")
g["A1"] = "2027 九宮格目標計畫表"; g["A1"].font = font(CJ, size=18, bold=True, color=DARK)
g["A2"] = "中央填核心目標 → 周圍 8 格填面向 → 外圍九宮格填具體行動"; g["A2"].font = font(CJ, size=10, italic=True, color="6B7280")
thick = Side(style="medium", color=DARK); thin = Side(style="thin", color="D1D5DB")
BLOCK_COL = ["FFF6DD", "EAF4EC", "E8F0FA", "FBEDE6", "FFFFFF", "F1ECF7", "E9F5F5", "FDF3E1", "EEF1F4"]


def cell_rc(bi, bj, i, j):
    return R0 + 3 * bi + i, C0 + 3 * bj + j


for bi in range(3):
    for bj in range(3):
        bfill = PatternFill("solid", fgColor=BLOCK_COL[bi * 3 + bj])
        for i in range(3):
            for j in range(3):
                r, c = cell_rc(bi, bj, i, j)
                cell = g.cell(r, c)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = Border(left=thick if j == 0 else thin, right=thick if j == 2 else thin,
                                     top=thick if i == 0 else thin, bottom=thick if i == 2 else thin)
                cell.fill = bfill
                cell.font = font(CJ, size=10)
                if (bi, bj) == (1, 1):
                    if (i, j) == (1, 1):
                        cell.value = "2027 更健康、更有餘裕的一年"
                        cell.fill = HEAD_FILL; cell.font = font(CJ, size=12, bold=True, color=CORN)
                    else:
                        k = POS.index((i, j))
                        cell.value = AREAS[k]
                        cell.fill = CORN_FILL; cell.font = font(CJ, size=12, bold=True, color=DARK)
                else:
                    k = POS.index((bi, bj))
                    cr, cc = cell_rc(1, 1, bi, bj)
                    if (i, j) == (1, 1):
                        ref = f"{L(cc)}{cr}"
                        cell.value = f'=IF({ref}="","",{ref})'
                        cell.fill = HEAD_FILL; cell.font = font(CJ, size=12, bold=True, color="FFFFFF")
                    else:
                        cell.value = ACTIONS[AREAS[k]][POS.index((i, j))]
for c in range(C0, C0 + 9):
    g.column_dimensions[L(c)].width = 15.5
for r in range(R0, R0 + 9):
    g.row_dimensions[r].height = 50
g["A14"] = "提示：外圍九宮格中心的深色格會自動帶入面向名稱，不需填寫。"
g["A14"].font = font(CJ, size=9, italic=True, color="6B7280")
g.page_setup.orientation = "landscape"; g.page_setup.paperSize = g.PAPERSIZE_A4
g.page_setup.fitToWidth = 1; g.page_setup.fitToHeight = 1; g.sheet_properties.pageSetUpPr.fitToPage = True
g.print_options.horizontalCentered = True

# 行動追蹤
t = wb.create_sheet("行動追蹤")
title(t, "行動追蹤", "64 個行動自動從九宮格帶入，選類型、狀態即可追蹤。", cjk=CJ)
header_row(t, 4, ["編號", "面向", "行動", "類型", "預計完成月", "狀態", "完成日", "備註"], cjk=CJ)
status_sample = {(0, 0): ("每週", 3, "進行中"), (0, 1): ("每日", 1, "進行中"), (1, 0): ("每日", 1, "已完成"),
                 (1, 2): ("一次性", 6, "未開始"), (2, 2): ("一次性", 9, "未開始"), (3, 0): ("每月", 12, "暫停")}
r = 5
for k, (bi, bj) in enumerate(POS):
    ar, ac = cell_rc(1, 1, bi, bj)
    for m, (i, j) in enumerate(POS):
        rr, rc = cell_rc(bi, bj, i, j)
        t.cell(r, 1, f"{k+1}-{m+1}")
        t.cell(r, 2, f'=IF(九宮格!{L(ac)}{ar}="","",九宮格!{L(ac)}{ar})')
        t.cell(r, 3, f'=IF(九宮格!{L(rc)}{rr}="","",九宮格!{L(rc)}{rr})')
        s = status_sample.get((k, m), (None, None, None))
        for col, v in zip((4, 5, 6), s):
            t.cell(r, col, v)
        if (k, m) == (1, 0):
            t.cell(r, 7, "=DATE(2027,1,31)")
        for col in range(1, 9):
            c = t.cell(r, col); c.border = BORDER; c.font = font(CJ)
            if col >= 4: c.fill = INPUT_FILL
        t.cell(r, 7).number_format = "yyyy/m/d"
        t.cell(r, 5).number_format = '0"月"'
        r += 1
TL = r - 1
for rng, f1 in ((f"D5:D{TL}", '"每日,每週,每月,一次性"'), (f"F5:F{TL}", '"未開始,進行中,已完成,暫停"')):
    dv = DataValidation(type="list", formula1=f1, allow_blank=True); t.add_data_validation(dv); dv.add(rng)
dv = DataValidation(type="whole", operator="between", formula1="1", formula2="12", allow_blank=True); t.add_data_validation(dv); dv.add(f"E5:E{TL}")
rng = f"A5:H{TL}"
t.conditional_formatting.add(rng, FormulaRule(formula=['$F5="已完成"'], fill=GREEN_FILL))
t.conditional_formatting.add(rng, FormulaRule(formula=['$F5="進行中"'], fill=AMBER_FILL))
t.conditional_formatting.add(rng, FormulaRule(formula=['$F5="暫停"'], fill=GREY_FILL))
widths(t, {"A": 7, "B": 11, "C": 30, "D": 9, "E": 11, "F": 10, "G": 12, "H": 26})
t.freeze_panes = "A5"; landscape(t)

# 每月檢核
mc = wb.create_sheet("每月檢核")
title(mc, "每月檢核", "每月替 8 個面向打 1～5 分（5 分最好）。", cjk=CJ)
header_row(mc, 4, ["月份"] + AREAS + ["當月平均", "心得與下月調整"], cjk=CJ)
for k, (bi, bj) in enumerate(POS):
    ar, ac = cell_rc(1, 1, bi, bj)
    mc.cell(4, 2 + k, f'=IF(九宮格!{L(ac)}{ar}="","面向{k+1}",九宮格!{L(ac)}{ar})')
scores = [[3, 4, 3, 4, 4, 3, 2, 3], [4, 4, 3, 3, 4, 3, 3, 4], [4, 5, 4, 3, 3, 4, 3, 4]]
notes = ["剛開始，運動還不穩定", "記帳養成了！下月加強興趣", "證照報名完成，3 月讀書時間多"]
for m in range(12):
    r = 5 + m
    mc.cell(r, 1, f"{m+1} 月").font = font(CJ, bold=True)
    mc.cell(r, 1).border = BORDER
    for k in range(8):
        c = mc.cell(r, 2 + k, scores[m][k] if m < 3 else None); c.fill = INPUT_FILL; c.border = BORDER
        c.alignment = Alignment(horizontal="center")
    c = mc.cell(r, 10, f'=IF(COUNT(B{r}:I{r})=0,"",ROUND(AVERAGE(B{r}:I{r}),1))'); c.border = BORDER
    c.alignment = Alignment(horizontal="center"); c.number_format = "0.0"
    c = mc.cell(r, 11, notes[m] if m < 3 else None); c.fill = INPUT_FILL; c.border = BORDER; c.font = font(CJ)
r = 17
mc.cell(r, 1, "全年平均").font = font(CJ, bold=True)
for k in range(9):
    col = L(2 + k)
    c = mc.cell(r, 2 + k, f'=IF(COUNT({col}5:{col}16)=0,"",ROUND(AVERAGE({col}5:{col}16),1))'); c.number_format = "0.0"
    c.alignment = Alignment(horizontal="center")
for col in range(1, 12):
    mc.cell(r, col).fill = CORN_FILL; mc.cell(r, col).border = BORDER
dv = DataValidation(type="whole", operator="between", formula1="1", formula2="5", allow_blank=True); mc.add_data_validation(dv); dv.add("B5:I16")
mc.conditional_formatting.add("B5:J16", ColorScaleRule(start_type="num", start_value=1, start_color="F8D7DA",
                                                       mid_type="num", mid_value=3, mid_color="FFF6DD",
                                                       end_type="num", end_value=5, end_color="B7E4C7"))
widths(mc, {"A": 9, **{L(2 + k): 10 for k in range(9)}, "K": 34})
mc.freeze_panes = "B5"; landscape(mc)

# 進度總覽
ov = wb.create_sheet("進度總覽")
title(ov, "進度總覽", "自動統計，不需填寫。", cjk=CJ)
ov["A3"] = "核心目標："; ov["A3"].font = font(CJ, bold=True)
cr, cc = cell_rc(1, 1, 1, 1)
ov["B3"] = f'=IF(九宮格!{L(cc)}{cr}="","（請在九宮格中央填寫）",九宮格!{L(cc)}{cr})'; ov["B3"].font = font(CJ, bold=True, size=13, color=DARK)
header_row(ov, 5, ["面向", "行動數", "已完成", "進行中", "未開始", "暫停", "完成率", "全年平均分"], cjk=CJ)
for k in range(8):
    r = 6 + k; a, b = 5 + 8 * k, 12 + 8 * k
    ov.cell(r, 1, f"=每月檢核!{L(2 + k)}4")
    ov.cell(r, 2, f'=COUNTIF(行動追蹤!C{a}:C{b},"?*")')
    for j, s in enumerate(["已完成", "進行中", "未開始", "暫停"]):
        ov.cell(r, 3 + j, f'=COUNTIFS(行動追蹤!C{a}:C{b},"?*",行動追蹤!F{a}:F{b},"{s}")')
    ov.cell(r, 5).value = f'=COUNTIF(行動追蹤!C{a}:C{b},"?*")-C{r}-D{r}-F{r}'
    c = ov.cell(r, 7, f'=IF(B{r}=0,"",C{r}/B{r})'); c.number_format = "0%"
    c = ov.cell(r, 8, f"=每月檢核!{L(2 + k)}17"); c.number_format = "0.0"
    for col in range(1, 9):
        ov.cell(r, col).border = BORDER; ov.cell(r, col).font = font(CJ)
        ov.cell(r, col).alignment = Alignment(horizontal="center")
r = 14
ov.cell(r, 1, "合計")
for col in "BCDEF":
    ov[f"{col}{r}"] = f"=SUM({col}6:{col}13)"
ov[f"G{r}"] = f'=IF(B{r}=0,"",C{r}/B{r})'; ov[f"G{r}"].number_format = "0%"
ov[f"H{r}"] = "=每月檢核!J17"; ov[f"H{r}"].number_format = "0.0"
for col in range(1, 9):
    c = ov.cell(r, col); c.font = font(CJ, bold=True); c.fill = CORN_FILL; c.border = BORDER
    c.alignment = Alignment(horizontal="center")
ov.conditional_formatting.add("G6:G13", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="7BC47F"))
ov["A16"] = "「未開始」包含狀態留白的行動。完成率 = 已完成 ÷ 已填寫的行動數。"
ov["A16"].font = font(CJ, size=9, italic=True, color="6B7280")
widths(ov, {"A": 14, "B": 10, "C": 10, "D": 10, "E": 10, "F": 10, "G": 14, "H": 12})
landscape(ov)

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
wb.active = 0
wb.save(OUT)
