"""轉職 Offer 比較＆年後轉職規劃表（繁體中文）."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment
from common import *

C = True
OUT = sys.argv[1]
D = dt.date
NT = '#,##0'
NJ, NK = 100, 40

wb = Workbook()
hw = wb.active; hw.title = "使用說明"
howto(hw, "轉職 Offer 比較＆年後轉職規劃表 – 使用說明", [
    "## 這個檔案可以做什麼",
    "準備年後轉職、手上有好幾個 offer 不知道怎麼選？這個檔案把「目前工作」和最多 3 個 offer 放在一起比：預估年薪（含年終與津貼）、加薪幅度、通勤時間與費用、換算實質時薪，再用你自己設定權重的加權評分，看哪個選擇最適合你。另外還有年終與離職時程試算、求職投遞追蹤、轉職準備清單。",
    "淺黃色格子是輸入欄位；白色格子是公式，請不要直接覆蓋。",
    "## 1. Offer 比較",
    "B 欄填目前工作，C～E 欄填最多 3 個 offer：月薪、保障年終月數、預估績效獎金／分紅、每月固定津貼、其他年度收入、每週工時、每週進辦公室天數、單程通勤時間、每月通勤費用、年假天數等。",
    "下方自動算出：預估年薪（稅前）＝月薪 ×（12＋保障年終月數）＋績效獎金＋津貼 × 12＋其他收入；與目前工作的差額與調幅；每年通勤時數與費用；以及「實質時薪」＝（年薪－通勤費用）÷（工作時數＋通勤時數），把通勤時間的成本也算進去。各列最佳值會標綠色。",
    "工時與通勤以一年 50 週估算（約扣掉 2 週假期），僅供比較參考。年薪為稅前金額，未扣除勞健保、勞退自提與所得稅。",
    "## 2. 加權評分",
    "錢不是唯一的考量。先為每個評估項目設定重要程度（1～5），再替每個選項打分數（1～5），會自動算出加權平均分數與百分制分數、排名，並在「Offer 比較」頁顯示。評估項目名稱可以自行修改。",
    "## 3. 年終與離職時程",
    "填入目前公司的年終發放日、年終金額、發放日是否須在職、離職預告期天數與新公司希望到職日，會自動算出：最後工作日、最晚要提出離職的日期，以及最後工作日是否早於年終發放日（可能領不到年終）。也會算出「想領完年終再走」的最早到職日，方便你和新公司談到職日或年終補償。",
    "年終發放條件與離職預告期請以你的勞動契約、公司規章與相關法規為準，本表只做日期試算，不提供法律建議。",
    "## 4. 投遞追蹤",
    "記錄每一個投遞的職缺：公司、職缺、管道、投遞日、目前狀態（下拉選單）、面試日期、下次跟進日、期望薪資與備註。會自動算投遞後經過天數，下次跟進日已到會標紅色，上方有各狀態數量統計。可記 100 筆。",
    "## 5. 轉職清單",
    "已列出 30 項從準備、面試、談薪、離職交接到新工作報到的常見待辦事項（可自行修改或新增），勾選完成後會顯示整體與各階段完成率。",
    "## 小提醒",
    "範例資料只是示範，選取黃色格子按 Delete 即可清空；請不要刪除整列或整欄，以免公式錯誤。",
    "金額單位為新台幣（元）。本表為記錄與試算工具，計算結果僅供參考，不構成法律、稅務或職涯專業建議。",
    "適用：Microsoft Excel 2010 以上（Windows／Mac）、Excel 網頁版、Google 試算表、LibreOffice Calc。",
    "Corn_Can 製作。僅供個人使用，請勿轉售或分享檔案。",
], cjk=C)

# ---------- Offer 比較 ----------
of = wb.create_sheet("Offer比較")
title(of, "Offer 比較表", "B 欄填目前工作，C～E 欄填最多 3 個 offer。淺黃色為輸入，其餘自動計算。", cjk=C)
header_row(of, 4, ["項目", "目前工作", "Offer A", "Offer B", "Offer C"], cjk=C)
sample = [
    ("公司名稱", ["目前公司", "甲科技", "乙電商", "丙顧問"], None),
    ("職稱", ["資深專員", "產品經理", "資深企劃", "顧問"], None),
    ("月薪（元）", [48000, 56000, 52000, 60000], NT),
    ("保障年終（月）", [2, 1.5, 2, 1], '0.0'),
    ("預估績效獎金／分紅（元／年）", [30000, 50000, 20000, 60000], NT),
    ("每月固定津貼（伙食、交通等，元）", [2400, 3000, 2400, 0], NT),
    ("其他年度收入（簽約金、股票等，元／年）", [0, 30000, 0, 0], NT),
    ("每週工時（小時）", [40, 42, 40, 48], '0'),
    ("每週進辦公室天數", [5, 3, 5, 4], '0'),
    ("單程通勤時間（分鐘）", [25, 50, 35, 40], '0'),
    ("每月通勤費用（元）", [1200, 1800, 1200, 1500], NT),
    ("年假天數（第一年）", [10, 7, 7, 7], '0'),
    ("試用期（月）", [0, 3, 3, 3], '0'),
    ("備註", ["", "可遠距 2 天", "離家近", "常出差"], None),
]
for i, (lab, vals, nf) in enumerate(sample):
    r = 5 + i
    a = of.cell(r, 1, lab); a.font = font(C, bold=True); a.fill = GREY_FILL; a.border = BORDER
    for j, v in enumerate(vals):
        c = of.cell(r, 2 + j, v); c.fill = INPUT_FILL; c.border = BORDER; c.font = font(C)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        if nf: c.number_format = nf
of.cell(20, 1, "自動計算").font = font(C, bold=True, color="FFFFFF")
for col in range(1, 6): of.cell(20, col).fill = HEAD_FILL
calc = [
    ("預估年薪（稅前，元）", '=IF({c}5="","",N({c}7)*(12+N({c}8))+N({c}9)+N({c}10)*12+N({c}11))', NT),
    ("與目前工作差額（元）", '=IF(OR({c}5="",$B$21=""),"",{c}21-$B$21)', '+#,##0;-#,##0;0'),
    ("年薪調幅", '=IF(OR({c}5="",N($B$21)=0),"",{c}21/$B$21-1)', '+0.0%;-0.0%;0.0%'),
    ("每年通勤時數（以 50 週估）", '=IF({c}5="","",ROUND(N({c}14)*2*N({c}13)*50/60,0))', '#,##0'),
    ("每年通勤費用（元）", '=IF({c}5="","",N({c}15)*12)', NT),
    ("每年工作時數（以 50 週估）", '=IF({c}5="","",N({c}12)*50)', '#,##0'),
    ("實質時薪（含通勤時間，元）", '=IF(OR({c}5="",N({c}24)+N({c}26)=0),"",({c}21-{c}25)/({c}24+{c}26))', '#,##0'),
    ("實質時薪 vs 目前工作", '=IF(OR({c}5="",N($B$27)=0,{c}27=""),"",{c}27/$B$27-1)', '+0.0%;-0.0%;0.0%'),
    ("加權評分（100 分）", '=IF({c}5="","",加權評分!{s}$14)', '0.0'),
    ("加權評分排名", '=IF(OR({c}5="",{c}29=""),"",COUNTIF($B$29:$E$29,">"&{c}29)+1)', '0'),
]
cols = "BCDE"; score_cols = "DEFG"
for i, (lab, f, nf) in enumerate(calc):
    r = 21 + i
    a = of.cell(r, 1, lab); a.font = font(C, bold=True); a.fill = GREY_FILL; a.border = BORDER
    for j, cl in enumerate(cols):
        if r in (22, 23, 28) and cl == "B":
            v = "—"
        else:
            v = f.format(c=cl, s=score_cols[j])
        c = of.cell(r, 2 + j, v); c.border = BORDER; c.number_format = nf; c.font = font(C, bold=(r in (21, 27, 29)))
        c.alignment = Alignment(horizontal="center")
for r, better in ((21, "max"), (27, "max"), (29, "max"), (24, "min")):
    of.conditional_formatting.add("B%d:E%d" % (r, r), FormulaRule(
        formula=['AND(ISNUMBER(B%d),B%d=%s($B$%d:$E$%d))' % (r, r, better.upper(), r, r)], fill=GREEN_FILL))
for r in (22, 23, 28):
    of.conditional_formatting.add("C%d:E%d" % (r, r), FormulaRule(formula=['AND(ISNUMBER(C%d),C%d<0)' % (r, r)], fill=RED_FILL))
of["A32"] = '=IF(COUNT(B29:E29)=0,"",IFERROR("加權評分最高："&INDEX(B5:E5,MATCH(MAX(B29:E29),B29:E29,0))&"（"&TEXT(MAX(B29:E29),"0.0")&" 分）　實質時薪最高："&INDEX(B5:E5,MATCH(MAX(B27:E27),B27:E27,0)),""))'
of["A32"].font = font(C, bold=True, size=12, color=DARK)
of["A33"] = "分數只是幫助思考的工具，最後請綜合自己的狀況判斷。"
of["A33"].font = font(C, size=9, italic=True, color="6B7280")
ch = BarChart(); ch.type = "col"; ch.title = "預估年薪比較"; ch.legend = None
ch.add_data(Reference(of, min_col=2, max_col=5, min_row=21), from_rows=True, titles_from_data=False)
ch.set_categories(Reference(of, min_col=2, max_col=5, min_row=5))
ch.height = 7.5; ch.width = 13; ch.y_axis.majorGridlines = None; ch.y_axis.scaling.min = 0
of.add_chart(ch, "G4")
widths(of, {"A": 44, "B": 15, "C": 15, "D": 15, "E": 15})
of.freeze_panes = "B5"; landscape(of)

# ---------- 加權評分 ----------
sc = wb.create_sheet("加權評分")
title(sc, "加權評分", "重要程度與分數都用 1～5 分。選項名稱會自動帶入 Offer 比較頁的公司名稱。", cjk=C)
header_row(sc, 4, ["評估項目", "說明", "重要程度(1-5)", "目前工作", "Offer A", "Offer B", "Offer C"], cjk=C)
for j, cl in enumerate("BCDE"):
    sc.cell(4, 4 + j, '=IF(Offer比較!%s5="","%s",Offer比較!%s5)' % (cl, ["目前工作", "Offer A", "Offer B", "Offer C"][j], cl))
crit = [("薪資福利", "年薪、獎金、津貼、保險福利", 5, [3, 4, 3, 5]),
        ("職涯成長", "學習機會、職位發展、履歷加分", 4, [2, 5, 3, 4]),
        ("主管與團隊", "面試感受、團隊氣氛、主管風格", 4, [4, 4, 3, 3]),
        ("工作與生活平衡", "工時、加班、出差頻率", 4, [4, 3, 4, 2]),
        ("通勤與遠距彈性", "通勤時間、可否遠距", 3, [4, 4, 3, 3]),
        ("公司穩定性", "營運狀況、規模、產業地位", 3, [4, 3, 3, 4]),
        ("產業前景", "產業未來 3～5 年的發展", 3, [3, 4, 3, 4]),
        ("工作內容興趣", "是不是你想做的事", 4, [2, 5, 4, 3])]
for i, (n, desc, w, s) in enumerate(crit):
    r = 5 + i
    for col, v in enumerate([n, desc, w] + s, 1):
        c = sc.cell(r, col, v); c.fill = INPUT_FILL; c.border = BORDER; c.font = font(C)
        if col >= 3: c.alignment = Alignment(horizontal="center")
dv15 = DataValidation(type="whole", operator="between", formula1="1", formula2="5", allow_blank=True,
                      error="請輸入 1～5 的整數", errorTitle="分數範圍")
sc.add_data_validation(dv15); dv15.add("C5:G12")
sc["A13"] = "加權平均（1～5）"; sc["A14"] = "百分制（100 分）"; sc["A15"] = "排名"
for r in (13, 14, 15):
    sc.cell(r, 1).font = font(C, bold=True); sc.cell(r, 1).fill = GREY_FILL; sc.cell(r, 1).border = BORDER
for j, cl in enumerate("DEFG"):
    oc = "BCDE"[j]
    sc["%s13" % cl] = '=IF(OR(Offer比較!{o}5="",SUMPRODUCT($C$5:$C$12,--ISNUMBER({c}5:{c}12))=0),"",SUMPRODUCT($C$5:$C$12,{c}5:{c}12)/SUMPRODUCT($C$5:$C$12,--ISNUMBER({c}5:{c}12)))'.format(c=cl, o=oc)
    sc["%s14" % cl] = '=IF({c}13="","",{c}13/5*100)'.format(c=cl)
    sc["%s15" % cl] = '=IF({c}14="","",COUNTIF($D$14:$G$14,">"&{c}14)+1)'.format(c=cl)
    sc["%s13" % cl].number_format = '0.00'; sc["%s14" % cl].number_format = '0.0'
    for r in (13, 14, 15):
        c = sc["%s%d" % (cl, r)]; c.border = BORDER; c.alignment = Alignment(horizontal="center"); c.font = font(C, bold=True)
sc.conditional_formatting.add("D14:G14", FormulaRule(formula=['AND(ISNUMBER(D14),D14=MAX($D$14:$G$14))'], fill=GREEN_FILL))
sc.conditional_formatting.add("D5:G12", CellIsRule(operator="greaterThanOrEqual", formula=["4"], fill=GREEN_FILL))
sc.conditional_formatting.add("D5:G12", CellIsRule(operator="lessThanOrEqual", formula=["2"], fill=AMBER_FILL))
widths(sc, {"A": 18, "B": 32, "C": 14, "D": 13, "E": 13, "F": 13, "G": 13})
sc.freeze_panes = "A5"; landscape(sc)

# ---------- 年終與離職時程 ----------
tl = wb.create_sheet("年終與離職時程")
title(tl, "年終與離職時程試算", "發放條件與預告期請依你的勞動契約與公司規章填寫。", cjk=C)
ins = [("今天日期", "=TODAY()", 'yyyy/m/d', False),
       ("目前公司年終發放日", D(2027, 1, 29), 'yyyy/m/d', True),
       ("預估年終金額（元）", "=N(Offer比較!B7)*N(Offer比較!B8)", NT, True),
       ("發放日當天須在職？", "是", None, True),
       ("發放日前不可已提出離職？", "否", None, True),
       ("離職預告期（天）", 20, '0', True),
       ("新公司希望到職日", D(2027, 2, 17), 'yyyy/m/d', True)]
for i, (k, v, f, inp) in enumerate(ins):
    r = 4 + i
    a = tl.cell(r, 1, k); a.font = font(C, bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = tl.cell(r, 2, v); b.border = BORDER; b.font = font(C, size=12); b.alignment = Alignment(horizontal="center")
    if inp: b.fill = INPUT_FILL
    if f: b.number_format = f
dvyn = DataValidation(type="list", formula1='"是,否"', allow_blank=True)
tl.add_data_validation(dvyn); dvyn.add("B7:B8")
tl["C6"] = "預設＝月薪 × 保障年終月數，可直接改成實際金額"; tl["C6"].font = font(C, size=9, color="6B7280")
tl["C9"] = "依契約／公司規章填寫"; tl["C9"].font = font(C, size=9, color="6B7280")
header_row(tl, 12, ["試算結果", "日期／數值"], cjk=C)
res = [("距離年終發放日還有（天）", '=IF(B5="","",B5-B4)', '0'),
       ("最後工作日（到職日前一天）", '=IF(B10="","",B10-1)', 'yyyy/m/d'),
       ("最晚提出離職日（最後工作日－預告期）", '=IF(B10="","",B14-N(B9))', 'yyyy/m/d'),
       ("距離最晚提出離職日還有（天）", '=IF(B10="","",B15-B4)', '0'),
       ("可能領不到年終？", '=IF(OR(B5="",B10=""),"",IF(OR(AND(B7="是",B14<B5),AND(B8="是",B15<=B5)),"⚠ 可能領不到","✓ 時程上可領到"))', None),
       ("可能損失的年終（元）", '=IF(LEFT(B17,1)="⚠",N(B6),0)', NT),
       ("想領完年終再走：最早可提出離職日", '=IF(B5="","",IF(AND(B7<>"是",B8<>"是"),"不受發放條件限制",IF(B8="是",B5+1,B5-N(B9)+1)))', 'yyyy/m/d'),
       ("想領完年終再走：最早到職日", '=IF(B5="","",IF(AND(B7<>"是",B8<>"是"),"不受發放條件限制",MAX(B5+1,B19+N(B9)+1)))', 'yyyy/m/d')]
for i, (k, f, nf) in enumerate(res):
    r = 13 + i
    a = tl.cell(r, 1, k); a.font = font(C, bold=True); a.border = BORDER
    b = tl.cell(r, 2, f); b.border = BORDER; b.font = font(C, size=12, bold=True); b.alignment = Alignment(horizontal="center")
    if nf: b.number_format = nf
tl.conditional_formatting.add("B17", FormulaRule(formula=['LEFT($B$17,1)="⚠"'], fill=RED_FILL))
tl.conditional_formatting.add("B17", FormulaRule(formula=['LEFT($B$17,1)="✓"'], fill=GREEN_FILL))
tl.conditional_formatting.add("B16", FormulaRule(formula=['AND(ISNUMBER($B$16),$B$16<0)'], fill=RED_FILL))
notes = ["說明：",
         "・最後工作日＝新公司到職日的前一天；最晚提出離職日＝最後工作日往前推「預告期」天數。",
         "・若「發放日當天須在職＝是」而最後工作日早於發放日，或「發放日前不可已提出離職＝是」而提出離職日在發放日當天或之前，會顯示「可能領不到」。",
         "・「想領完年終再走」：依你填的條件，推算最早可提出離職日與最早到職日，可用來和新公司討論到職日或年終補償。",
         "・實際發放條件、預告期與計算方式，請以勞動契約、公司規章與相關法規為準；有疑問可向人資或勞工主管機關確認。"]
for i, t in enumerate(notes):
    c = tl.cell(23 + i, 1, t); c.font = font(C, size=10, bold=(i == 0), color="374151")
widths(tl, {"A": 40, "B": 20, "C": 44})
landscape(tl)

# ---------- 投遞追蹤 ----------
jt = wb.create_sheet("投遞追蹤")
title(jt, "求職投遞追蹤", "下次跟進日已到會標紅色；狀態用下拉選單。", cjk=C)
STAT = ["準備中", "已投遞", "面試中", "等待結果", "已錄取", "已婉拒", "未錄取"]
jt["A3"] = "狀態統計："; jt["A3"].font = font(C, bold=True)
for j, s in enumerate(STAT):
    c = jt.cell(3, 2 + j, '="%s "&COUNTIF($F$6:$F$%d,"%s")' % (s, 5 + NJ, s))
    c.font = font(C, size=10, bold=True, color=DARK); c.fill = CORN_FILL if s in ("面試中", "已錄取") else GREY_FILL
    c.alignment = Alignment(horizontal="center"); c.border = BORDER
header_row(jt, 5, ["#", "公司", "職缺", "管道", "投遞日", "狀態", "已過天數", "面試日期", "下次跟進日", "期望／開出薪資", "聯絡人", "備註"], cjk=C)
CH = ["人力銀行", "社群／職場平台", "公司官網", "朋友內推", "獵頭", "其他"]
jobs = [("甲科技", "產品經理", "人力銀行", D(2026, 11, 10), "已錄取", D(2026, 11, 24), None, "月薪 56,000", "王小姐", "已收到 offer，回覆期限 12/15"),
        ("乙電商", "資深企劃", "朋友內推", D(2026, 11, 14), "已錄取", D(2026, 11, 27), None, "月薪 52,000", "陳經理", ""),
        ("丙顧問", "顧問", "獵頭", D(2026, 11, 18), "等待結果", D(2026, 12, 3), D(2026, 12, 10), "月薪 60,000", "林先生", "二面已完成"),
        ("丁金融", "數據分析師", "公司官網", D(2026, 12, 1), "已投遞", None, D(2026, 12, 14), "", "", ""),
        ("戊媒體", "內容策略", "社群／職場平台", D(2026, 11, 5), "未錄取", D(2026, 11, 20), None, "", "", "回饋：希望有更多數據經驗")]
dvs = DataValidation(type="list", formula1='"%s"' % ",".join(STAT), allow_blank=True)
dvc = DataValidation(type="list", formula1='"%s"' % ",".join(CH), allow_blank=True)
jt.add_data_validation(dvs); jt.add_data_validation(dvc)
dvs.add("F6:F%d" % (5 + NJ)); dvc.add("D6:D%d" % (5 + NJ))
for i in range(NJ):
    r = 6 + i
    jt.cell(r, 1, i + 1).alignment = Alignment(horizontal="center"); jt.cell(r, 1).border = BORDER
    for col in range(2, 13):
        if col == 7: continue
        c = jt.cell(r, col); c.fill = INPUT_FILL; c.border = BORDER; c.font = font(C)
    for col in (5, 8, 9): jt.cell(r, col).number_format = 'yyyy/m/d'
    g = jt.cell(r, 7, '=IF(E{r}="","",IF(OR(F{r}="已錄取",F{r}="已婉拒",F{r}="未錄取"),"—",MAX(0,TODAY()-E{r})))'.format(r=r))
    g.border = BORDER; g.alignment = Alignment(horizontal="center")
    if i < len(jobs):
        for k, v in enumerate(jobs[i]):
            if v is not None: jt.cell(r, 2 + k + (1 if k >= 5 else 0), v)
jt.conditional_formatting.add("A6:L%d" % (5 + NJ), FormulaRule(
    formula=['AND($I6<>"",$I6<=TODAY(),$F6<>"已錄取",$F6<>"已婉拒",$F6<>"未錄取")'], fill=RED_FILL))
jt.conditional_formatting.add("F6:F%d" % (5 + NJ), FormulaRule(formula=['$F6="已錄取"'], fill=GREEN_FILL))
jt.conditional_formatting.add("F6:F%d" % (5 + NJ), FormulaRule(formula=['$F6="未錄取"'], fill=GREY_FILL))
widths(jt, {"A": 5, "B": 14, "C": 14, "D": 14, "E": 11, "F": 11, "G": 9, "H": 11, "I": 11, "J": 15, "K": 10, "L": 28})
jt.freeze_panes = "C6"; landscape(jt)

# ---------- 轉職清單 ----------
ck = wb.create_sheet("轉職清單")
title(ck, "轉職準備清單", "完成的項目在「完成」欄選「是」。項目可自行修改或新增。", cjk=C)
header_row(ck, 5, ["階段", "待辦事項", "完成", "預計日期", "備註"], cjk=C)
items = [("準備", "想清楚轉職原因與下一份工作最在意的 3 件事"), ("準備", "盤點目前年薪結構（月薪、年終、獎金、津貼）"),
         ("準備", "確認目前公司年終發放日與發放條件"), ("準備", "確認離職預告期與未休特休天數"),
         ("準備", "更新履歷與作品集"), ("準備", "整理工作成果與具體數字"), ("準備", "更新求職平台與社群個人檔案"),
         ("準備", "列出目標公司與職缺清單"), ("面試", "研究公司產品、營運狀況與近期新聞"), ("面試", "準備自我介紹與離職原因說法"),
         ("面試", "準備 3～5 個想問面試官的問題"), ("面試", "面試後記錄感想與團隊印象"), ("面試", "面試後寄感謝信或訊息"),
         ("談薪", "查詢目標職位的市場薪資行情"), ("談薪", "決定期望薪資與可接受底線"), ("談薪", "確認 offer 的年薪結構與年終保障月數"),
         ("談薪", "確認試用期、工時、遠距與出差規定"), ("談薪", "確認保險、福利與年假天數"), ("談薪", "取得書面 offer 再提出離職"),
         ("離職", "與主管面談提出離職"), ("離職", "依公司流程提交離職申請"), ("離職", "整理交接文件與待辦清單"),
         ("離職", "確認未休特休與最後一期薪資結算方式"), ("離職", "向公司申請服務證明（離職證明）"), ("離職", "備份個人資料、刪除工作電腦中的私人檔案"),
         ("離職", "歸還公司設備、門禁卡與帳號"), ("報到", "確認報到日期、時間與需準備文件"), ("報到", "確認勞健保加保與勞退提繳"),
         ("報到", "提供薪轉帳戶資料"), ("報到", "設定 30／60／90 天的工作目標")]
dvy = DataValidation(type="list", formula1='"是,否"', allow_blank=True)
ck.add_data_validation(dvy); dvy.add("C6:C%d" % (5 + NK))
done = {0, 1, 2, 3, 4, 5, 6, 8, 9, 13, 14, 15}
for i in range(NK):
    r = 6 + i
    for col in range(1, 6):
        c = ck.cell(r, col); c.fill = INPUT_FILL; c.border = BORDER; c.font = font(C)
    ck.cell(r, 3).alignment = Alignment(horizontal="center"); ck.cell(r, 4).number_format = 'yyyy/m/d'
    if i < len(items):
        ck.cell(r, 1, items[i][0]); ck.cell(r, 2, items[i][1]); ck.cell(r, 3, "是" if i in done else "否")
ck.conditional_formatting.add("A6:E%d" % (5 + NK), FormulaRule(formula=['$C6="是"'], fill=GREEN_FILL))
ck["G5"] = "階段"; ck["H5"] = "完成率"
for c in ("G5", "H5"):
    ck[c].font = font(C, bold=True, color="FFFFFF"); ck[c].fill = HEAD_FILL; ck[c].alignment = Alignment(horizontal="center")
for j, st_ in enumerate(["整體", "準備", "面試", "談薪", "離職", "報到"]):
    r = 6 + j
    ck.cell(r, 7, st_).border = BORDER
    if st_ == "整體":
        f = '=IF(COUNTA($B$6:$B$%d)=0,"",COUNTIF($C$6:$C$%d,"是")/COUNTA($B$6:$B$%d))' % (5 + NK, 5 + NK, 5 + NK)
    else:
        f = '=IF(COUNTIF($A$6:$A$%d,G%d)=0,"",COUNTIFS($A$6:$A$%d,G%d,$C$6:$C$%d,"是")/COUNTIF($A$6:$A$%d,G%d))' % (5 + NK, r, 5 + NK, r, 5 + NK, 5 + NK, r)
    c = ck.cell(r, 8, f); c.number_format = '0%'; c.border = BORDER; c.alignment = Alignment(horizontal="center")
ck["A3"] = '="完成 "&COUNTIF(C6:C%d,"是")&" / "&COUNTA(B6:B%d)&" 項"' % (5 + NK, 5 + NK)
ck["A3"].font = font(C, bold=True, size=12, color=DARK)
widths(ck, {"A": 8, "B": 46, "C": 8, "D": 12, "E": 24, "F": 3, "G": 10, "H": 10})
ck.freeze_panes = "A6"; landscape(ck)

wb.active = 1
wb.save(OUT); print("saved", OUT)
