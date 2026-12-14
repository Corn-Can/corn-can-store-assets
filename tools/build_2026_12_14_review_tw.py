"""年度工作成果＆年終績效自評表 Excel 範本（繁體中文）."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, PatternFill, Font
from common import *

OUT = sys.argv[1]
CJ = True
D = dt.date
NG = 10; NREC = 200; NS = 20


def grid(ws, r1, r2, c1, c2, input_cols=(), fmt=None, center=()):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDER; cell.font = font(CJ, size=10)
            cell.alignment = Alignment(vertical="center", wrap_text=True, horizontal="center" if c in center else None)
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
    b.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 30; ws.row_dimensions[r + 1].height = 38


wb = Workbook()
hw = wb.active; hw.title = "使用說明"
st = wb.create_sheet("基本設定"); gl = wb.create_sheet("年度目標"); rc = wb.create_sheet("成果紀錄")
mo = wb.create_sheet("月份總覽"); sr = wb.create_sheet("自評草稿"); ck = wb.create_sheet("面談準備清單")

howto(hw, "年度工作成果＆年終績效自評表｜使用說明", [
    "## 內含 7 張工作表",
    "使用說明：本頁。",
    "基本設定：填姓名、部門、職稱、考核年度、自評繳交日與面談日期，並可自訂成果類別清單（下拉選單會跟著更新）。",
    "年度目標：最多 10 項年度目標／KPI。填入目標值、實際值與權重，自動算出達成率、加權得分與狀態（達成／接近／未達），並檢查權重合計是否為 100%。可選「越高越好」或「越低越好」（例如客訴件數、成本）。",
    "成果紀錄：平常就把做過的事記下來（200 列）。填日期、類別、專案／事項、我做了什麼、量化成果、影響對象、對應目標與佐證連結。在「寫進自評？」選 Y，這筆就會自動出現在自評草稿。",
    "月份總覽：1～12 月各類別的成果筆數與圖表，一眼看出哪幾個月紀錄太少（很多人只記得最近兩三個月的事，上半年的成果容易漏寫）。",
    "自評草稿：自動整理「目標達成摘要」與標記 Y 的成果條列（最多 20 筆），格式為「專案：做了什麼 → 成果（影響）」。再自己補上未達成原因、明年目標、需要的資源與想和主管討論的事，複製貼到公司的考核表即可。",
    "面談準備清單：20 項繳交自評與績效面談前的檢查項目，打勾後自動算完成進度，並倒數距離繳交日與面談日的天數。",
    "## 快速開始",
    "1. 刪除範例資料：選取各表的黃色儲存格按 Delete 即可。請不要刪除整列或整欄，公式在裡面。",
    "2. 到「基本設定」填入年度、繳交日與面談日，視需要修改類別清單。",
    "3. 到「年度目標」填入年初和主管訂的目標（或部門 KPI）與權重。",
    "4. 打開行事曆、Email、週報、專案管理工具，回想每個月做了什麼，補進「成果紀錄」。之後每週花 5 分鐘記錄，明年就輕鬆了。",
    "5. 把最有代表性的成果標 Y，到「自評草稿」檢查文字，再補上手寫欄位。",
    "6. 用「面談準備清單」逐項確認後再交出去。",
    "## 寫自評的小提醒",
    "多寫能核對的事實與數字（件數、金額、時間、百分比），少用「認真負責」「配合度高」這類形容詞。",
    "對照年初目標寫：達成了什麼、沒達成的原因是什麼、你做了哪些補救。",
    "每家公司的考核制度、等第比例與表單格式都不同，請以公司公告與 HR 說明為準。本範本是整理資料與草稿的工具，不保證考績結果。",
    "## 相容性",
    "Microsoft Excel 2010 以上（Windows／Mac）、Excel 網頁版、Google 試算表（檔案 > 匯入）、LibreOffice Calc。無巨集。",
    "Corn_Can 製作。限個人使用，請勿轉售或分享檔案。",
], cjk=True)

# ---------- 基本設定
title(st, "基本設定", "黃色格子為輸入欄位。", cjk=True)
widths(st, {"A": 18, "B": 28, "C": 4, "D": 20})
info = [("姓名", "王小明"), ("部門", "行銷部"), ("職稱", "行銷專員"), ("考核年度", 2026),
        ("直屬主管", "陳經理"), ("自評繳交日", D(2026, 12, 26)), ("績效面談日", D(2027, 1, 8))]
for i, (k, v) in enumerate(info):
    r = 4 + i
    a = st.cell(row=r, column=1, value=k); a.font = font(CJ, bold=True, size=11); a.border = BORDER
    b = st.cell(row=r, column=2, value=v); b.fill = INPUT_FILL; b.border = BORDER; b.font = font(CJ, size=11)
    b.alignment = Alignment(horizontal="left")
st["B9"].number_format = st["B10"].number_format = "yyyy/mm/dd"
header_row(st, 3, ["成果類別清單"], cjk=True, start_col=4)
cats = ["業績／營收", "專案執行", "流程改善／省成本", "客戶／顧客", "團隊合作／帶人", "學習成長／證照", "其他"]
for i in range(10):
    c = st.cell(row=4 + i, column=4, value=cats[i] if i < len(cats) else None)
    c.fill = INPUT_FILL; c.border = BORDER; c.font = font(CJ, size=10)
CATS = "基本設定!$D$4:$D$13"; YEAR = "基本設定!$B$7"
landscape(st)

# ---------- 年度目標
title(gl, "年度目標／KPI 達成率", "黃色格子為輸入欄位。達成率上限以 150% 計算加權得分。", cjk=True)
heads = ["#", "目標項目", "類別", "衡量指標", "方向", "目標值", "實際值", "達成率", "權重", "加權得分", "狀態", "未達原因／補充說明"]
header_row(gl, 4, heads, cjk=True)
goals = [("新客戶開發數", "業績／營收", "全年新簽客戶數", "越高越好", 24, 27, 0.3, ""),
         ("社群廣告轉換成本", "流程改善／省成本", "每筆名單取得成本（元）", "越低越好", 250, 230, 0.2, ""),
         ("官網改版上線", "專案執行", "上線時程（完成里程碑數）", "越高越好", 5, 4, 0.3, "第三方金流串接延後，預計 1 月完成"),
         ("取得 Google Analytics 認證", "學習成長／證照", "取得證照數", "越高越好", 1, 1, 0.2, "")]
for i in range(NG):
    r = 5 + i
    gl.cell(row=r, column=1, value=i + 1)
    if i < len(goals):
        for colno, v in zip((2, 3, 4, 5, 6, 7, 9, 12), goals[i]):
            gl.cell(row=r, column=colno, value=v if v != "" else None)
    gl.cell(row=r, column=8, value='=IF(OR(F{r}="",G{r}=""),"",IF(E{r}="越低越好",IF(G{r}=0,1.5,F{r}/G{r}),IF(F{r}=0,"",G{r}/F{r})))'.format(r=r))
    gl.cell(row=r, column=10, value='=IF(OR(H{r}="",I{r}=""),"",MIN(H{r},1.5)*I{r}*100)'.format(r=r))
    gl.cell(row=r, column=11, value='=IF(H{r}="","",IF(H{r}>=1,"達成",IF(H{r}>=0.8,"接近","未達")))'.format(r=r))
    gl.row_dimensions[r].height = 30
LG = 4 + NG
grid(gl, 5, LG, 1, 12, input_cols=(2, 3, 4, 5, 6, 7, 9, 12), fmt={6: "#,##0.##", 7: "#,##0.##", 8: "0%", 9: "0%", 10: "0.0"}, center=(1, 5, 8, 9, 10, 11))
dv_list(gl, CATS, "C5:C%d" % LG); dv_list(gl, '"越高越好,越低越好"', "E5:E%d" % LG)
gl.conditional_formatting.add("K5:K%d" % LG, FormulaRule(formula=['K5="達成"'], fill=GREEN_FILL))
gl.conditional_formatting.add("K5:K%d" % LG, FormulaRule(formula=['K5="接近"'], fill=AMBER_FILL))
gl.conditional_formatting.add("K5:K%d" % LG, FormulaRule(formula=['K5="未達"'], fill=RED_FILL))
T = LG + 2
for k, (lab, f, fm) in enumerate([("權重合計", "=SUM(I5:I%d)" % LG, "0%"), ("加權總分（滿分 100，超標可高於 100）", "=SUM(J5:J%d)" % LG, "0.0"),
                                  ("目標數", '=COUNTA(B5:B%d)' % LG, "0"), ("達成數", '=COUNTIF(K5:K%d,"達成")' % LG, "0"),
                                  ("權重檢查", '=IF(ROUND(J%d,4)=1,"OK","權重合計應為 100%%")' % T, "@")]):
    a = gl.cell(row=T + k, column=8, value=lab); a.font = font(CJ, bold=True, size=10)
    gl.merge_cells(start_row=T + k, start_column=8, end_row=T + k, end_column=9)
    b = gl.cell(row=T + k, column=10, value=f); b.number_format = fm; b.font = font(CJ, bold=True, size=11, color=DARK); b.border = BORDER
gl.conditional_formatting.add("J%d" % (T + 4), FormulaRule(formula=['J%d<>"OK"' % (T + 4)], fill=RED_FILL))
widths(gl, {"A": 4, "B": 24, "C": 16, "D": 24, "E": 10, "F": 9, "G": 9, "H": 9, "I": 8, "J": 10, "K": 8, "L": 34})
gl.freeze_panes = "C5"
landscape(gl)

# ---------- 成果紀錄
title(rc, "成果紀錄", "平常就記下來。「寫進自評？」選 Y 的項目會自動整理到自評草稿。", cjk=True)
heads = ["日期", "月", "類別", "專案／事項", "我做了什麼（行動）", "量化成果", "影響／受益對象", "對應目標", "佐證（檔案／連結）", "寫進自評？", "序"]
header_row(rc, 4, heads, cjk=True)
recs = [(D(2026, 2, 16), "業績／營收", "春季促銷活動", "規劃 3 檔 EDM 與社群廣告，重寫活動頁文案", "活動營收 82 萬元，比去年同期 +18%", "業務部、電商", "新客戶開發數", "雲端/2026/春季活動結案報告", "Y"),
        (D(2026, 4, 9), "流程改善／省成本", "廣告投放流程", "建立每週成效報表與關鍵字排除清單", "每筆名單成本從 310 元降到 230 元", "行銷部", "社群廣告轉換成本", "週報 4/9", "Y"),
        (D(2026, 6, 20), "團隊合作／帶人", "新人教育訓練", "帶 2 位新人，整理投放 SOP 文件", "新人 3 週內可獨立操作廣告後台", "行銷部新人", "", "SOP v1.2", "Y"),
        (D(2026, 8, 30), "專案執行", "官網改版", "負責需求訪談、Wireframe 與驗收", "完成 5 個里程碑中的 4 個；跳出率 -12%", "全公司、客戶", "官網改版上線", "專案看板", "Y"),
        (D(2026, 10, 15), "學習成長／證照", "數據分析能力", "利用下班時間完成線上課程並考取認證", "取得 Google Analytics 認證", "自己、團隊報表品質", "取得 Google Analytics 認證", "證書 PDF", "Y"),
        (D(2026, 11, 22), "客戶／顧客", "大客戶續約簡報", "整理一年成效數據，協助業務做續約簡報", "客戶續約並加購 1 項服務", "業務部", "新客戶開發數", "", "")]
FR, LR = 5, 4 + NREC
for i in range(NREC):
    r = FR + i
    if i < len(recs):
        vals = recs[i]
        rc.cell(row=r, column=1, value=vals[0])
        for k, v in enumerate(vals[1:]):
            rc.cell(row=r, column=3 + k, value=v if v != "" else None)
    rc.cell(row=r, column=2, value='=IF(A%d="","",MONTH(A%d))' % (r, r))
    rc.cell(row=r, column=11, value='=IF(J{r}="Y",COUNTIF($J${f}:J{r},"Y"),"")'.format(r=r, f=FR))
grid(rc, FR, LR, 1, 11, input_cols=(1, 3, 4, 5, 6, 7, 8, 9, 10), fmt={1: "yyyy/mm/dd"}, center=(2, 10, 11))
for r in range(FR, FR + len(recs)): rc.row_dimensions[r].height = 32
dv_list(rc, CATS, "C%d:C%d" % (FR, LR)); dv_list(rc, '"Y"', "J%d:J%d" % (FR, LR))
dv_list(rc, "年度目標!$B$5:$B$%d" % LG, "H%d:H%d" % (FR, LR))
rc.conditional_formatting.add("A%d:K%d" % (FR, LR), FormulaRule(formula=['$J%d="Y"' % FR], fill=GREEN_FILL))
widths(rc, {"A": 11, "B": 5, "C": 15, "D": 18, "E": 32, "F": 30, "G": 16, "H": 18, "I": 20, "J": 9, "K": 5})
rc.freeze_panes = "B5"
landscape(rc)

# ---------- 月份總覽
title(mo, "月份總覽", "每月各類別成果筆數。紀錄為 0 的月份會標黃，提醒你回頭補記。", cjk=True)
header_row(mo, 4, ["月份"] + ["=基本設定!D%d" % (4 + i) for i in range(7)] + ["合計", "已標 Y"], cjk=True)
RA = "成果紀錄!$B$%d:$B$%d" % (FR, LR); RC = "成果紀錄!$C$%d:$C$%d" % (FR, LR); RJ = "成果紀錄!$J$%d:$J$%d" % (FR, LR)
from openpyxl.utils import get_column_letter as L
for m in range(1, 13):
    r = 4 + m
    mo.cell(row=r, column=1, value="%d 月" % m)
    for k in range(7):
        col = L(2 + k)
        mo.cell(row=r, column=2 + k, value='=IF(%s$4="",0,COUNTIFS(%s,%d,%s,%s$4))' % (col, RA, m, RC, col))
    mo.cell(row=r, column=9, value='=COUNTIF(%s,%d)' % (RA, m))
    mo.cell(row=r, column=10, value='=COUNTIFS(%s,%d,%s,"Y")' % (RA, m, RJ))
mo.cell(row=17, column=1, value="合計")
for c in range(2, 11):
    mo.cell(row=17, column=c, value="=SUM(%s5:%s16)" % (L(c), L(c)))
grid(mo, 5, 17, 1, 10, center=tuple(range(1, 11)))
for c in range(1, 11): mo.cell(row=17, column=c).font = font(CJ, bold=True, size=10)
mo.conditional_formatting.add("I5:I16", FormulaRule(formula=["I5=0"], fill=AMBER_FILL))
mo["A19"] = '=IF(COUNTIF(I5:I16,0)=0,"每個月都有紀錄，很好！","有 "&COUNTIF(I5:I16,0)&" 個月份沒有紀錄，建議翻行事曆與信件補記。")'
mo["A19"].font = font(CJ, size=11, bold=True, color=DARK)
widths(mo, {L(c): 13 for c in range(1, 11)}); mo.row_dimensions[4].height = 40
ch = BarChart(); ch.type = "col"; ch.style = 10; ch.title = "每月成果筆數"
ch.add_data(Reference(mo, min_col=9, min_row=4, max_row=16), titles_from_data=True)
ch.set_categories(Reference(mo, min_col=1, min_row=5, max_row=16)); ch.legend = None
ch.height = 7; ch.width = 16
mo.add_chart(ch, "A21")
landscape(mo)

# ---------- 自評草稿
title(sr, "=基本設定!B7&\" 年度績效自評\"", None, cjk=True)
sr["A2"] = '="姓名："&基本設定!B4&"　部門："&基本設定!B5&"　職稱："&基本設定!B6&"　直屬主管："&基本設定!B8'
sr["A2"].font = font(CJ, size=10, color="6B7280")
widths(sr, {"A": 6, "B": 110})
def sec(r, t):
    c = sr.cell(row=r, column=1, value=t); sr.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    c.font = font(CJ, size=12, bold=True, color=DARK); c.fill = CORN_FILL; sr.row_dimensions[r].height = 24
sec(4, "一、年度目標達成摘要（自動）")
sr["B5"] = ('="年度目標共 "&年度目標!J%d&" 項，達成 "&年度目標!J%d&" 項；加權總分 "&TEXT(年度目標!J%d,"0.0")&" 分（以 100 分為全數達標）。"' % (T + 2, T + 3, T + 1))
for i in range(NG):
    r = 6 + i; g = 5 + i
    sr.cell(row=r, column=1, value='=IF(年度目標!B%d="","","・")' % g)
    sr.cell(row=r, column=2, value=('=IF(年度目標!B{g}="","",年度目標!B{g}&"：目標 "&年度目標!F{g}&"，實際 "&年度目標!G{g}&"，達成率 "&IF(年度目標!H{g}="","-",TEXT(年度目標!H{g},"0%"))&"（"&年度目標!K{g}&"）"&IF(年度目標!L{g}="","","；"&年度目標!L{g}))').format(g=g))
S2 = 6 + NG + 1
sec(S2, "二、主要工作成果（自動，來自「成果紀錄」標 Y 的項目）")
RCS = "成果紀錄!$%s$" + str(FR) + ":$%s$" + str(LR)
def col(cn): return RCS % (cn, cn)
for k in range(1, NS + 1):
    r = S2 + k
    sr.cell(row=r, column=1, value='=IF(COUNTIF(%s,%d)=0,"",%d&".")' % (col("K"), k, k))
    m = "MATCH(%d,%s,0)" % (k, col("K"))
    sr.cell(row=r, column=2, value=('=IF(COUNTIF({K},{k})=0,"",INDEX({D},{m})&"："&INDEX({E},{m})&" → "&INDEX({F},{m})'
                                     '&IF(INDEX({G},{m})="","","（影響："&INDEX({G},{m})&"）"))').format(K=col("K"), k=k, m=m, D=col("D"), E=col("E"), F=col("F"), G=col("G")))
S3 = S2 + NS + 2
manual = [("三、未達成項目、原因與改善做法", 3), ("四、明年目標與計畫", 3), ("五、需要的資源或協助", 2), ("六、想在面談中和主管討論的事（職涯、調薪、職務調整等）", 2)]
r = S3
samples = {S3 + 1: "官網改版：第三方金流串接延後一個月，已與廠商確認 1 月上線時程，並每週回報進度。",
           S3 + 5: "1. 新客戶開發 30 家　2. 名單成本降至 200 元以下　3. 建立月報自動化儀表板"}
for t, n in manual:
    sec(r, t)
    for j in range(n):
        rr = r + 1 + j
        c = sr.cell(row=rr, column=2, value=samples.get(rr)); c.fill = INPUT_FILL; c.border = BORDER
        sr.row_dimensions[rr].height = 26
    r += n + 2
for row in sr.iter_rows(min_row=5, max_row=r):
    for c in row:
        if c.font is None or not c.font.b:
            c.font = font(CJ, size=10.5)
        c.alignment = Alignment(wrap_text=True, vertical="center")
for rr in [4, S2, S3]:
    sr.cell(row=rr, column=1).font = font(CJ, size=12, bold=True, color=DARK)
r2 = S3
for t, n in manual:
    sr.cell(row=r2, column=1).font = font(CJ, size=12, bold=True, color=DARK); r2 += n + 2
landscape(sr)

# ---------- 面談準備清單
title(ck, "面談準備清單", "完成的項目選 Y。", cjk=True)
ck["A3"] = '="距離自評繳交日："&IF(基本設定!B9="","未設定",IF(基本設定!B9-TODAY()<0,"已過 "&(TODAY()-基本設定!B9)&" 天",(基本設定!B9-TODAY())&" 天"))&"　｜　距離面談日："&IF(基本設定!B10="","未設定",IF(基本設定!B10-TODAY()<0,"已過 "&(TODAY()-基本設定!B10)&" 天",(基本設定!B10-TODAY())&" 天"))'
ck["A3"].font = font(CJ, size=11, bold=True, color=DARK)
header_row(ck, 5, ["#", "階段", "檢查項目", "完成？"], cjk=True)
items = [("繳交前", "確認自評繳交期限、格式與要交給誰"), ("繳交前", "向主管或 HR 確認考核制度與評分方式"),
         ("繳交前", "找出年初訂的目標或 KPI，逐項對照"), ("繳交前", "翻行事曆、信件、週報，補齊成果紀錄"),
         ("繳交前", "每項成果都有數字或可核對的事實"), ("繳交前", "準備佐證資料（報表、結案報告、客戶回饋）"),
         ("繳交前", "上半年（1～6 月）的成果也有寫到"), ("繳交前", "未達成的目標寫清楚原因與補救做法"),
         ("繳交前", "寫好明年目標與需要的資源"), ("繳交前", "刪掉空泛形容詞，換成具體事例"),
         ("繳交前", "檢查錯字、數字與專案名稱"), ("繳交前", "存一份副本給自己"),
         ("面談前", "準備 3 個最想讓主管記得的成果"), ("面談前", "想好被問到不足之處時怎麼回答"),
         ("面談前", "整理想討論的職涯方向或職務調整"), ("面談前", "如要談調薪，先準備理由與具體貢獻"),
         ("面談前", "列出想請主管給的回饋問題"), ("面談後", "記下主管的回饋與共識"),
         ("面談後", "把明年目標與共識寫進「年度目標」表"), ("面談後", "設定每週 5 分鐘更新成果紀錄的提醒")]
done = {1, 2, 3, 4}
for i, (stage, it) in enumerate(items):
    r = 6 + i
    ck.cell(row=r, column=1, value=i + 1); ck.cell(row=r, column=2, value=stage); ck.cell(row=r, column=3, value=it)
    ck.cell(row=r, column=4, value="Y" if i + 1 in done else None)
LC = 5 + len(items)
grid(ck, 6, LC, 1, 4, input_cols=(4,), center=(1, 2, 4))
dv_list(ck, '"Y"', "D6:D%d" % LC)
ck.conditional_formatting.add("A6:D%d" % LC, FormulaRule(formula=['$D6="Y"'], fill=GREEN_FILL))
ck["F5"] = "完成進度"; ck["F6"] = '=COUNTIF(D6:D%d,"Y")/COUNTA(C6:C%d)' % (LC, LC); ck["F6"].number_format = "0%"
ck["F7"] = '=COUNTIF(D6:D%d,"Y")&" / "&COUNTA(C6:C%d)&" 項"' % (LC, LC)
for a in ("F5", "F6", "F7"):
    ck[a].font = font(CJ, size=14 if a == "F6" else 10, bold=True, color=DARK); ck[a].alignment = Alignment(horizontal="center")
widths(ck, {"A": 5, "B": 10, "C": 50, "D": 9, "E": 3, "F": 14})
landscape(ck)

wb.active = 5
wb.save(OUT)
print("saved")
