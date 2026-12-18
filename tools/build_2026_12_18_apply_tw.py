"""大學個人申請 校系選填＆備審準備表 - Excel 範本（繁體中文）."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, PatternFill, Font
from common import *

OUT = sys.argv[1]
CJK = True
SUBJ = ["國文", "英文", "數學A", "數學B", "社會", "自然"]
NS = 20; S1 = 6; S2 = S1 + NS - 1      # 校系清單 rows
NE = 60; E1 = 6; E2 = E1 + NE - 1      # 時程 rows


def cellf(c, size=10, bold=False, color="374151"):
    c.font = font(CJK, size=size, bold=bold, color=color)


def grid(ws, r1, r2, c1, c2, inputs=(), fmt=None, center=()):
    for r in range(r1, r2 + 1):
        for cc in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=cc)
            cell.border = BORDER; cellf(cell)
            cell.alignment = Alignment(vertical="center", horizontal="center" if cc in center else None, wrap_text=True)
            if cc in inputs: cell.fill = INPUT_FILL
            elif cell.value is not None and str(cell.value).startswith("="): cell.fill = GREY_FILL
            if fmt and cc in fmt: cell.number_format = fmt[cc]


def dv_list(ws, formula, rng):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True); ws.add_data_validation(dv)
    for part in rng.split(): dv.add(part)


def kpi(ws, r, c, label, formula, fmtc="0"):
    a = ws.cell(row=r, column=c, value=label)
    a.font = font(CJK, size=10, bold=True, color="FFFFFF"); a.fill = HEAD_FILL
    a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    b = ws.cell(row=r + 1, column=c, value=formula)
    b.font = font(CJK, size=16, bold=True, color=DARK); b.fill = PatternFill("solid", fgColor=LIGHT)
    b.alignment = Alignment(horizontal="center", vertical="center"); b.number_format = fmtc
    a.border = b.border = BORDER
    ws.row_dimensions[r].height = 30; ws.row_dimensions[r + 1].height = 36


wb = Workbook()
hw = wb.active; hw.title = "使用說明"
sc = wb.create_sheet("我的成績"); ls = wb.create_sheet("校系清單"); tl = wb.create_sheet("時程倒數")
dc = wb.create_sheet("備審資料進度"); iv = wb.create_sheet("面試準備"); ov = wb.create_sheet("總覽")

howto(hw, "大學個人申請 校系選填＆備審準備表－使用說明", [
    "## 內容（共 7 個工作表）",
    "使用說明：本頁。",
    "我的成績：輸入自己的學測各科級分與英聽等級，也可設定「可報名校系上限」（預設 6，請以當年度簡章為準）。",
    "校系清單：最多 20 個候選校系。每個校系可填 3 組檢定（科目＋最低級分），自動判斷「通過／未通過」；再填 3 個篩選科目，自動加總你的篩選總級分，並和你查到的「去年一階最低級分」比較差距。另有興趣評分、報名狀態、費用欄位。",
    "時程倒數：重要日期（報名、繳費、一階公布、二階甄試、放榜、登記就讀…）自動算剩幾天，3 天內標紅、7 天內標黃，已完成自動變灰。",
    "備審資料進度：學習歷程常見審查項目 × 你報名的校系（最多 6 欄），每格選「未開始／撰寫中／已完成／不需要」，自動算每個校系的完成率。",
    "面試準備：30 題常見面試題庫，可記錄回答重點、練習次數、準備程度；另附面試當天攜帶清單。",
    "總覽：已報名校系數（超過上限會提醒）、檢定通過數、各狀態統計、最近 5 個截止日、預估總花費、備審平均完成率。",
    "## 快速開始",
    "1) 我的成績：輸入學測級分（0～15）。沒考的科目留空。",
    "2) 校系清單：先刪掉範例（選取米色格按 Delete），填入想申請的校系。檢定標準（頂標、前標、均標…）每年依當年度考生成績公布，請換算成「級分」數字後輸入。",
    "3) 篩選科目與倍率、去年最低級分等資料，請查大學甄選入學委員會（甄選會）公告的當年度簡章、各校系分則與歷年篩選結果，自行填入。本範本不內建任何校系資料或日期。",
    "4) 決定報名後，把「報名狀態」改成「已報名」，再到備審資料進度表上方輸入這些校系的簡稱。",
    "5) 時程倒數：把簡章與各校系公告的日期逐筆填入，完成後在「完成」欄選 ✓。",
    "## 判斷說明",
    "檢定：每組都要「你的級分 ≥ 最低級分」才算通過；有任一組未填完整會顯示「資料未填」。英聽可在檢定科目選「英聽」，最低標準填 A、B 或 C。",
    "篩選比較：你的篩選總級分 - 去年最低級分。≥ +2 顯示「高於去年」，-1～+1 顯示「接近去年」，≤ -2 顯示「低於去年」。這只是用歷年數字做的參考，每年報名人數與標準都不同，實際結果以甄選會與各校公告為準。",
    "超額同級分比序等其他規則較複雜，請以簡章為準，本表不做模擬。",
    "## 軟體需求",
    "Microsoft Excel 2010 以上（Windows／Mac）、Excel 網頁版、Google 試算表、LibreOffice Calc 皆可開啟。不含巨集。範例中的校系名稱與數字皆為虛構示範，請換成你自己的資料。",
], cjk=True)

# ---- 我的成績
title(sc, "我的成績", "米色格請自行輸入。級分為 0～15。", cjk=True)
header_row(sc, 5, ["科目", "級分"], cjk=True)
ex_score = [13, 12, 11, None, 12, 10]
for i, s in enumerate(SUBJ):
    sc.cell(row=6 + i, column=1, value=s); sc.cell(row=6 + i, column=2, value=ex_score[i])
sc.cell(row=12, column=1, value="英聽"); sc.cell(row=12, column=2, value="A")
grid(sc, 6, 12, 1, 2, inputs=(2,), center=(1, 2))
dvs = DataValidation(type="whole", operator="between", formula1="0", formula2="15", allow_blank=True,
                     error="請輸入 0～15 的整數級分", showErrorMessage=True)
sc.add_data_validation(dvs); dvs.add("B6:B11")
dv_list(sc, '"A,B,C,F"', "B12")
sc["D5"] = "可報名校系上限"; sc["E5"] = 6
sc["D6"] = "（請以當年度簡章規定為準）"
sc["D5"].font = font(CJK, bold=True); sc["D6"].font = font(CJK, size=9, italic=True, color="6B7280")
grid(sc, 5, 5, 5, 5, inputs=(5,), center=(5,))
sc["D8"] = "五科總級分（國英數A社自）"; sc["E8"] = '=IF(COUNT(B6:B8,B10:B11)=0,"",SUM(B6:B8,B10:B11))'
sc["D9"] = "五科總級分（國英數B社自）"; sc["E9"] = '=IF(COUNT(B6:B7,B9:B11)=0,"",SUM(B6:B7,B9:B11))'
for r in (8, 9): sc.cell(row=r, column=4).font = font(CJK, bold=True)
grid(sc, 8, 9, 5, 5, center=(5,))
widths(sc, {"A": 12, "B": 10, "C": 3, "D": 28, "E": 10})
landscape(sc)
SCORE = "我的成績!$A$6:$B$12"

# ---- 校系清單
title(ls, "校系清單", "檢定與篩選資料請查當年度甄選會簡章與校系分則後自行輸入；比較結果僅供參考。", cjk=True)
hdr = ["#", "學校", "學系", "校系代碼", "興趣\n(1-5)", "檢定1\n科目", "最低\n級分", "檢定2\n科目", "最低\n級分", "檢定3\n科目", "最低\n級分",
       "檢定結果", "篩選1", "篩選2", "篩選3", "我的篩選\n總級分", "去年一階\n最低級分", "差距", "篩選參考", "報名狀態", "報名費", "甄試費",
       "交通住宿\n預估", "費用小計", "備註"]
header_row(ls, 5, hdr, cjk=True)
ex = [("範例大學", "資訊工程學系", "", 5, ("數學A", 12), ("英文", 11), ("", None), ("數學A", "英文", "自然"), 32, "已報名", 1000, 1000, 1500, "二階：書審＋面試"),
      ("示範科技大學", "電機工程學系", "", 4, ("數學A", 11), ("自然", 10), ("", None), ("數學A", "自然", ""), 21, "已報名", 1000, 1200, 800, ""),
      ("範例大學", "外國語文學系", "", 3, ("英文", 13), ("英聽", "A"), ("", None), ("國文", "英文", ""), 26, "考慮中", None, None, None, "英文需頂標"),
      ("測試大學", "企業管理學系", "", 3, ("國文", 11), ("數學A", 10), ("社會", 11), ("國文", "英文", "數學A"), 35, "考慮中", None, None, None, "")]
for i in range(NS):
    r = S1 + i
    ls.cell(row=r, column=1, value='=IF(C%d="","",ROW()-%d)' % (r, S1 - 1))
    if i < len(ex):
        e = ex[i]
        ls.cell(row=r, column=2, value=e[0]); ls.cell(row=r, column=3, value=e[1]); ls.cell(row=r, column=5, value=e[3])
        for k, (s, m) in enumerate((e[4], e[5], e[6])):
            ls.cell(row=r, column=6 + 2 * k, value=s or None); ls.cell(row=r, column=7 + 2 * k, value=m)
        for k, s in enumerate(e[7]): ls.cell(row=r, column=13 + k, value=s or None)
        ls.cell(row=r, column=17, value=e[8]); ls.cell(row=r, column=20, value=e[9])
        ls.cell(row=r, column=21, value=e[10]); ls.cell(row=r, column=22, value=e[11]); ls.cell(row=r, column=23, value=e[12])
        ls.cell(row=r, column=25, value=e[13] or None)
    # each check: "" if not set, 1 pass, 0 fail, -1 incomplete
    parts = []
    for k in range(3):
        sC = ls.cell(row=r, column=6 + 2 * k).column_letter; mC = ls.cell(row=r, column=7 + 2 * k).column_letter
        mine = 'VLOOKUP(%s%d,%s,2,FALSE)' % (sC, r, SCORE)
        parts.append('IF(AND(%s%d="",%s%d=""),1,IF(OR(%s%d="",%s%d=""),-9,IFERROR(IF(%s%d="英聽",IF(%s="","X",IF(CODE(UPPER(%s))<=CODE(UPPER(%s%d)),1,0)),IF(%s="",0,IF(%s>=%s%d,1,0))),-9)))'
                     % (sC, r, mC, r, sC, r, mC, r, sC, r, mine, mine, mC, r, mine, mine, mC, r))
    # X (no listening grade) -> treat as fail; replace "X" with 0
    parts = [p.replace('"X"', '0') for p in parts]
    ls.cell(row=r, column=12, value='=IF(C%d="","",IF(AND(F%d="",H%d="",J%d=""),"未設定檢定",IF(MIN(%s)<0,"資料未填",IF(MIN(%s)=1,"通過","未通過"))))'
            % (r, r, r, r, ",".join(parts), ",".join(parts)))
    sums = ['IF(%s%d="",0,IFERROR(VLOOKUP(%s%d,%s,2,FALSE)+0,0))' % (c_, r, c_, r, SCORE) for c_ in ("M", "N", "O")]
    ls.cell(row=r, column=16, value='=IF(OR(C%d="",COUNTA(M%d:O%d)=0),"",%s)' % (r, r, r, "+".join(sums)))
    ls.cell(row=r, column=18, value='=IF(OR(P%d="",Q%d=""),"",P%d-Q%d)' % (r, r, r, r))
    ls.cell(row=r, column=19, value='=IF(R%d="","",IF(R%d>=2,"高於去年",IF(R%d>=-1,"接近去年","低於去年")))' % (r, r, r))
    ls.cell(row=r, column=24, value='=IF(C%d="","",SUM(U%d:W%d))' % (r, r, r))
grid(ls, S1, S2, 1, 25, inputs=(2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 14, 15, 17, 20, 21, 22, 23, 25),
     center=tuple(range(1, 21)) + (24,), fmt={21: "#,##0", 22: "#,##0", 23: "#,##0", 24: "#,##0", 18: "+0;-0;0"})
for r in range(S1, S2 + 1): ls.row_dimensions[r].height = 22
dv_list(ls, '"國文,英文,數學A,數學B,社會,自然,英聽"', "F%d:F%d H%d:H%d J%d:J%d" % (S1, S2, S1, S2, S1, S2))
dv_list(ls, '"國文,英文,數學A,數學B,社會,自然"', "M%d:O%d" % (S1, S2))
dv_list(ls, '"1,2,3,4,5"', "E%d:E%d" % (S1, S2))
dv_list(ls, '"考慮中,已報名,通過一階,未通過一階,正取,備取,未錄取,放棄"', "T%d:T%d" % (S1, S2))
ls.conditional_formatting.add("L%d:L%d" % (S1, S2), FormulaRule(formula=['$L%d="通過"' % S1], fill=GREEN_FILL, font=Font(bold=True, color="166534")))
ls.conditional_formatting.add("L%d:L%d" % (S1, S2), FormulaRule(formula=['$L%d="未通過"' % S1], fill=RED_FILL, font=Font(bold=True, color="9B1C1C")))
ls.conditional_formatting.add("L%d:L%d" % (S1, S2), FormulaRule(formula=['$L%d="資料未填"' % S1], fill=AMBER_FILL))
ls.conditional_formatting.add("S%d:S%d" % (S1, S2), FormulaRule(formula=['$S%d="高於去年"' % S1], fill=GREEN_FILL))
ls.conditional_formatting.add("S%d:S%d" % (S1, S2), FormulaRule(formula=['$S%d="接近去年"' % S1], fill=AMBER_FILL))
ls.conditional_formatting.add("S%d:S%d" % (S1, S2), FormulaRule(formula=['$S%d="低於去年"' % S1], fill=RED_FILL))
ls.conditional_formatting.add("T%d:T%d" % (S1, S2), FormulaRule(formula=['OR($T%d="已報名",$T%d="通過一階",$T%d="正取")' % (S1, S1, S1)], fill=BLUE_FILL, font=Font(bold=True)))
widths(ls, {"A": 4, "B": 14, "C": 16, "D": 9, "E": 6, "F": 7, "G": 6, "H": 7, "I": 6, "J": 7, "K": 6, "L": 10, "M": 7, "N": 7, "O": 7,
            "P": 9, "Q": 9, "R": 6, "S": 10, "T": 10, "U": 8, "V": 8, "W": 9, "X": 9, "Y": 20})
ls.freeze_panes = "D6"; ls.auto_filter.ref = "A5:Y%d" % S2; landscape(ls); ls.print_title_rows = "5:5"

# ---- 時程倒數
title(tl, "時程倒數", "日期請依當年度簡章與各校系公告填入。剩 3 天內標紅、7 天內標黃。", cjk=True)
tl["H3"] = "今天"; tl["I3"] = "=TODAY()"; tl["I3"].number_format = "yyyy/mm/dd"
tl["H3"].font = font(CJK, bold=True)
hdr = ["#", "日期", "時間", "事項", "相關校系", "地點／網址", "完成", "剩餘天數", "狀態", "備註"]
header_row(tl, 5, hdr, cjk=True)
base = dt.date.today()
evs = [(5, "", "確認簡章重要日程，逐筆填入本表", "全部", "甄選會網站", ""),
       (12, "", "整理學習歷程檔案、挑選要上傳的課程學習成果", "全部", "", ""),
       (19, "", "請導師檢閱就讀動機初稿", "範例大學 資工", "", "範例：自訂的個人進度"),
       (26, "19:00", "第一次模擬面試", "範例大學 資工", "家裡", "範例：自訂的個人進度"),
       (None, "", "個人申請報名（日期請依簡章填入）", "全部", "", ""),
       (None, "", "第一階段篩選結果公布（日期請依簡章填入）", "全部", "", "")]
for i in range(NE):
    r = E1 + i
    tl.cell(row=r, column=1, value='=IF(D%d="","",ROW()-%d)' % (r, E1 - 1))
    if i < len(evs):
        d, t, n, sch, pl, note = evs[i]
        tl.cell(row=r, column=2, value=(base + dt.timedelta(days=d)) if d is not None else None); tl.cell(row=r, column=3, value=t or None)
        tl.cell(row=r, column=4, value=n); tl.cell(row=r, column=5, value=sch); tl.cell(row=r, column=6, value=pl or None)
        tl.cell(row=r, column=10, value=note or None)
    tl.cell(row=r, column=8, value='=IF(B%d="","",B%d-$I$3)' % (r, r))
    tl.cell(row=r, column=11, value='=IF(AND(B%d<>"",G%d<>"✓",B%d>=$I$3),B%d+ROW()/100000,"")' % (r, r, r, r))
    tl.cell(row=r, column=11).font = font(False, size=8, color="9CA3AF")
    tl.cell(row=r, column=9, value='=IF(B%d="","",IF(G%d="✓","已完成",IF(H%d<0,"已過期",IF(H%d=0,"今天",IF(H%d<=3,"緊急",IF(H%d<=7,"快到了","尚早"))))))' % (r, r, r, r, r, r))
grid(tl, E1, E2, 1, 10, inputs=(2, 3, 4, 5, 6, 7, 10), center=(1, 2, 3, 7, 8, 9), fmt={2: "yyyy/mm/dd", 8: '0"天";"過"0"天";"今天"'})
dv_list(tl, '"✓"', "G%d:G%d" % (E1, E2))
dvd = DataValidation(type="date", operator="greaterThan", formula1="1", allow_blank=True); tl.add_data_validation(dvd); dvd.add("B%d:B%d" % (E1, E2))
tl.conditional_formatting.add("A%d:J%d" % (E1, E2), FormulaRule(formula=['$G%d="✓"' % E1], font=Font(strike=True, color="9CA3AF")))
tl.conditional_formatting.add("I%d:I%d" % (E1, E2), FormulaRule(formula=['OR($I%d="緊急",$I%d="今天",$I%d="已過期")' % (E1, E1, E1)], fill=RED_FILL, font=Font(bold=True, color="9B1C1C")))
tl.conditional_formatting.add("I%d:I%d" % (E1, E2), FormulaRule(formula=['$I%d="快到了"' % E1], fill=AMBER_FILL))
widths(tl, {"A": 4, "B": 16, "C": 8, "D": 34, "E": 18, "F": 18, "G": 6, "H": 10, "I": 9, "J": 22})
tl.column_dimensions["K"].hidden = True
tl.freeze_panes = "E6"; tl.auto_filter.ref = "A5:J%d" % E2; landscape(tl); tl.print_title_rows = "5:5"

# ---- 備審資料進度
title(dc, "備審資料進度", "上方輸入你報名的校系簡稱，每格選擇進度。各校系要求的項目不同，請對照校系分則，不需要的選「不需要」。", cjk=True)
dc["A4"] = "校系 →"; dc["A4"].font = font(CJK, bold=True)
header_row(dc, 5, ["審查項目", "說明／提醒"] + ["校系%d" % (k + 1) for k in range(6)], cjk=True)
names = ["範例大學 資工", "示範科大 電機", "", "", "", ""]
for k in range(6):
    dc.cell(row=4, column=3 + k, value=names[k] or None)
grid(dc, 4, 4, 3, 8, inputs=(3, 4, 5, 6, 7, 8), center=(3, 4, 5, 6, 7, 8))
docs = [("修課紀錄", "由學校上傳，確認內容無誤"), ("課程學習成果", "挑選與校系相關的作品，確認件數上限"),
        ("多元表現", "競賽、幹部、志工、檢定、自主學習等"), ("多元表現綜整心得", "依校系要求撰寫"),
        ("學習歷程反思", "學習歷程自述之一"), ("就讀動機", "學習歷程自述之一"), ("未來學習計畫與生涯規劃", "學習歷程自述之一"),
        ("其他（校系指定資料）", "例如作品集、專題摘要"), ("證明文件掃描檔", "檢查清晰度、檔案大小與格式"),
        ("老師／同學檢閱回饋", "請至少一人幫忙看過"), ("最終版 PDF 上傳", "上傳後下載確認可開啟"), ("上傳完成確認", "截圖或保存確認信")]
D1 = 6; D2 = D1 + len(docs) + 2
ex_st = {(0, 0): "已完成", (0, 1): "已完成", (1, 0): "已完成", (1, 1): "撰寫中", (2, 0): "撰寫中", (2, 1): "撰寫中",
         (3, 0): "未開始", (3, 1): "不需要", (4, 0): "撰寫中", (5, 0): "已完成", (5, 1): "撰寫中", (6, 0): "未開始", (7, 1): "不需要", (7, 0): "不需要"}
for i in range(len(docs) + 3):
    r = D1 + i
    if i < len(docs):
        dc.cell(row=r, column=1, value=docs[i][0]); dc.cell(row=r, column=2, value=docs[i][1])
    for k in range(6):
        if (i, k) in ex_st: dc.cell(row=r, column=3 + k, value=ex_st[(i, k)])
        elif i < len(docs) and k < 2: dc.cell(row=r, column=3 + k, value="未開始")
grid(dc, D1, D2, 1, 8, inputs=(1, 2, 3, 4, 5, 6, 7, 8), center=(3, 4, 5, 6, 7, 8))
dv_list(dc, '"未開始,撰寫中,已完成,不需要"', "C%d:H%d" % (D1, D2))
R = D2 + 1
dc.cell(row=R, column=1, value="完成率").font = font(CJK, bold=True)
dc.cell(row=R + 1, column=1, value="尚未完成項目數").font = font(CJK, bold=True)
for k in range(6):
    L = chr(67 + k)
    rng = "%s%d:%s%d" % (L, D1, L, D2)
    dc.cell(row=R, column=3 + k, value='=IF(%s$4="","",IF(COUNTA(%s)-COUNTIF(%s,"不需要")=0,"",COUNTIF(%s,"已完成")/(COUNTA(%s)-COUNTIF(%s,"不需要"))))'
            % (L, rng, rng, rng, rng, rng))
    dc.cell(row=R + 1, column=3 + k, value='=IF(%s$4="","",COUNTIF(%s,"未開始")+COUNTIF(%s,"撰寫中"))' % (L, rng, rng))
grid(dc, R, R + 1, 1, 8, center=(3, 4, 5, 6, 7, 8), fmt={k: "0%" for k in range(3, 9)})
for k in range(6): dc.cell(row=R + 1, column=3 + k).number_format = "0"
dc.conditional_formatting.add("C%d:H%d" % (D1, D2), FormulaRule(formula=['C%d="已完成"' % D1], fill=GREEN_FILL))
dc.conditional_formatting.add("C%d:H%d" % (D1, D2), FormulaRule(formula=['C%d="撰寫中"' % D1], fill=AMBER_FILL))
dc.conditional_formatting.add("C%d:H%d" % (D1, D2), FormulaRule(formula=['C%d="未開始"' % D1], fill=RED_FILL))
dc.conditional_formatting.add("C%d:H%d" % (D1, D2), FormulaRule(formula=['C%d="不需要"' % D1], font=Font(color="9CA3AF")))
widths(dc, {"A": 24, "B": 34, **{chr(67 + k): 14 for k in range(6)}})
dc.freeze_panes = "C6"; landscape(dc)
DOC_R = R

# ---- 面試準備
title(iv, "面試準備", "先寫回答重點（不要背稿），再找家人或老師模擬。準備程度：1 還沒想、2 有想法、3 能流暢回答。", cjk=True)
hdr = ["#", "類別", "題目", "我的回答重點", "練習次數", "準備程度\n(1-3)", "狀態"]
header_row(iv, 5, hdr, cjk=True)
qs = [("自我介紹", "請用 1 分鐘介紹你自己。"), ("自我介紹", "用三個詞形容你自己，並舉例說明。"),
      ("動機", "為什麼選擇本系？"), ("動機", "為什麼選擇本校，而不是其他學校的同類科系？"), ("動機", "你什麼時候開始對這個領域感興趣？"),
      ("動機", "如果沒有錄取本系，你會怎麼做？"), ("學習歷程", "請介紹你最有收穫的一份課程學習成果。"),
      ("學習歷程", "在這份作品中遇到什麼困難？怎麼解決？"), ("學習歷程", "你的自主學習計畫是什麼？成果如何？"),
      ("學習歷程", "高中哪一科讓你最有成就感？為什麼？"), ("學習歷程", "哪一科表現較弱？你怎麼面對？"),
      ("多元表現", "擔任幹部或參加社團學到什麼？"), ("多元表現", "說一次你和團隊意見不合的經驗。"),
      ("多元表現", "說一次你失敗或挫折的經驗，以及之後的改變。"), ("專業認識", "你認為本系四年會學到哪些內容？"),
      ("專業認識", "最近讀到與本領域相關的新聞或書，有什麼想法？"), ("專業認識", "你認為這個領域未來 10 年會有什麼變化？"),
      ("專業認識", "你對本系哪一門課或哪位老師的研究最有興趣？"), ("未來規劃", "大學四年你想完成哪些事？"),
      ("未來規劃", "畢業後想從事什麼工作或繼續升學？"), ("未來規劃", "你希望 10 年後的自己是什麼樣子？"),
      ("個人特質", "你的優點與缺點各是什麼？"), ("個人特質", "平常怎麼紓解壓力？"), ("個人特質", "最近讀過印象最深的一本書？"),
      ("情境題", "如果分組報告有組員不做事，你會怎麼處理？"), ("情境題", "如果你的興趣和家人期待不同，你會怎麼溝通？"),
      ("英文", "Please introduce yourself in English."), ("英文", "Why do you want to study in this department?"),
      ("動機", "你覺得自己有哪些特質適合讀本系？"), ("反問", "你有什麼問題想問教授？（先準備 2 個）")]
ex_iv = {0: ("姓名、學校、最有代表性的經驗、為什麼想讀本系", 3, 3), 2: ("高二專題做 APP 的經驗→想學更完整的資工基礎", 2, 2), 6: ("", 1, 1)}
for i, (cat, q) in enumerate(qs):
    r = 6 + i
    iv.cell(row=r, column=1, value=i + 1); iv.cell(row=r, column=2, value=cat); iv.cell(row=r, column=3, value=q or None)
    if i in ex_iv:
        a, n, lv = ex_iv[i]; iv.cell(row=r, column=4, value=a or None); iv.cell(row=r, column=5, value=n); iv.cell(row=r, column=6, value=lv)
    iv.cell(row=r, column=7, value='=IF(C%d="","",IF(F%d="","未準備",IF(F%d>=3,"OK",IF(F%d=2,"再練習","未準備"))))' % (r, r, r, r))
IV2 = 6 + len(qs) - 1
grid(iv, 6, IV2, 1, 7, inputs=(2, 3, 4, 5, 6), center=(1, 2, 5, 6, 7))
for r in range(6, IV2 + 1): iv.row_dimensions[r].height = 24
dv_list(iv, '"1,2,3"', "F6:F%d" % IV2)
iv.conditional_formatting.add("G6:G%d" % IV2, FormulaRule(formula=['$G6="OK"'], fill=GREEN_FILL))
iv.conditional_formatting.add("G6:G%d" % IV2, FormulaRule(formula=['$G6="再練習"'], fill=AMBER_FILL))
iv.conditional_formatting.add("G6:G%d" % IV2, FormulaRule(formula=['$G6="未準備"'], fill=RED_FILL))
r0 = IV2 + 2
iv.cell(row=r0, column=2, value="面試當天攜帶清單").font = font(CJK, size=12, bold=True, color=DARK)
carry = ["准考證／面試通知", "身分證或健保卡", "審查資料紙本一份（自己複習用）", "作品集（若校系要求）", "文具：原子筆、鉛筆、橡皮擦",
         "手錶（確認時間）", "交通路線與備案、提早 30 分鐘到", "水、簡單點心", "得體服裝、整理儀容", "手機靜音"]
for k, t in enumerate(carry):
    iv.cell(row=r0 + 1 + k, column=2, value="☐"); iv.cell(row=r0 + 1 + k, column=3, value=t)
grid(iv, r0 + 1, r0 + len(carry), 2, 3, center=(2,))
widths(iv, {"A": 4, "B": 10, "C": 46, "D": 46, "E": 9, "F": 10, "G": 9})
iv.freeze_panes = "D6"; landscape(iv); iv.print_title_rows = "5:5"

# ---- 總覽
title(ov, "總覽", "所有數字自動計算，不需輸入。", cjk=True)
LS = "校系清單"
kpi(ov, 4, 1, "已報名／上限", '=COUNTIFS(%s!$T$%d:$T$%d,"<>考慮中",%s!$T$%d:$T$%d,"<>放棄",%s!$T$%d:$T$%d,"<>",%s!$C$%d:$C$%d,"<>")&" / "&我的成績!$E$5'
    % (LS, S1, S2, LS, S1, S2, LS, S1, S2, LS, S1, S2), "@")
kpi(ov, 4, 2, "候選校系數", '=COUNTA(%s!$C$%d:$C$%d)' % (LS, S1, S2))
kpi(ov, 4, 3, "檢定通過", '=COUNTIF(%s!$L$%d:$L$%d,"通過")' % (LS, S1, S2))
kpi(ov, 4, 4, "通過一階＋正備取", '=COUNTIF(%s!$T$%d:$T$%d,"通過一階")+COUNTIF(%s!$T$%d:$T$%d,"正取")+COUNTIF(%s!$T$%d:$T$%d,"備取")' % (LS, S1, S2, LS, S1, S2, LS, S1, S2))
kpi(ov, 4, 5, "預估總花費（元）", '=SUM(%s!$X$%d:$X$%d)' % (LS, S1, S2), "#,##0")
kpi(ov, 4, 6, "備審平均完成率", '=IFERROR(AVERAGE(備審資料進度!C%d:H%d),"")' % (DOC_R, DOC_R), "0%")
ov["A8"] = '=IF(COUNTIFS(%s!$T$%d:$T$%d,"<>考慮中",%s!$T$%d:$T$%d,"<>放棄",%s!$T$%d:$T$%d,"<>",%s!$C$%d:$C$%d,"<>")>我的成績!$E$5,"⚠ 已報名校系數超過上限，請檢查簡章規定","")' % (LS, S1, S2, LS, S1, S2, LS, S1, S2, LS, S1, S2)
ov["A8"].font = font(CJK, bold=True, color="9B1C1C")
header_row(ov, 10, ["報名狀態", "校系數"], cjk=True)
stt = ["考慮中", "已報名", "通過一階", "未通過一階", "正取", "備取", "未錄取", "放棄"]
for k, s in enumerate(stt):
    ov.cell(row=11 + k, column=1, value=s); ov.cell(row=11 + k, column=2, value='=COUNTIF(%s!$T$%d:$T$%d,A%d)' % (LS, S1, S2, 11 + k))
grid(ov, 11, 18, 1, 2, center=(1, 2))
header_row(ov, 10, ["最近 5 個未完成事項", "日期", "剩餘天數"], cjk=True, start_col=4)
TL = "時程倒數"
for k in range(5):
    r = 11 + k
    key = 'SMALL(%s!$K$%d:$K$%d,%d)' % (TL, E1, E2, k + 1)
    ov.cell(row=r, column=5, value='=IFERROR(INDEX(%s!$B$%d:$B$%d,MATCH(%s,%s!$K$%d:$K$%d,0)),"")' % (TL, E1, E2, key, TL, E1, E2))
    ov.cell(row=r, column=4, value='=IFERROR(INDEX(%s!$D$%d:$D$%d,MATCH(%s,%s!$K$%d:$K$%d,0))&IF(INDEX(%s!$E$%d:$E$%d,MATCH(%s,%s!$K$%d:$K$%d,0))="",""," ("&INDEX(%s!$E$%d:$E$%d,MATCH(%s,%s!$K$%d:$K$%d,0))&")"),"")' % (TL, E1, E2, key, TL, E1, E2, TL, E1, E2, key, TL, E1, E2, TL, E1, E2, key, TL, E1, E2))
    ov.cell(row=r, column=6, value='=IF(E%d="","",E%d-TODAY())' % (r, r))
grid(ov, 11, 15, 4, 6, center=(5, 6), fmt={5: "yyyy/mm/dd", 6: '0"天"'})
widths(ov, {"A": 18, "B": 14, "C": 14, "D": 48, "E": 18, "F": 18})
landscape(ov)

wb.move_sheet("總覽", offset=-5)
for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
wb.save(OUT + "/university-application-planner-tw.xlsx")
print("ok")
