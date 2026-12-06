"""裝潢預算＆工程進度管理表（繁體中文）."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment
from common import *

C = True
OUT = sys.argv[1]
D = dt.date
NB, NQ, NP, NS = 200, 40, 120, 80
NT = '#,##0'
CATS = ["設計費", "拆除", "水電", "泥作", "防水", "木作", "油漆", "系統櫃", "地板", "門窗", "衛浴設備", "廚具", "燈具", "空調", "窗簾", "家具家電", "清潔", "其他"]
ROOMS = ["全室", "客廳", "餐廳", "廚房", "主臥", "次臥", "書房", "衛浴", "陽台", "玄關"]
wb = Workbook()
hw = wb.active; hw.title = "使用說明"
howto(hw, "裝潢預算＆工程進度管理表 – 使用說明", [
    "## 這個檔案可以做什麼",
    "把裝潢／翻修的大小事放在同一個檔案：各工項預算 vs 報價 vs 實際花費、三家廠商報價比較、訂金／期中款／尾款付款提醒、工程進度與延誤天數、完工驗收清單，總覽頁一眼看出還剩多少預算。",
    "淺黃色格子是輸入欄位；白色格子是公式，請不要直接覆蓋。",
    "## 1. 總覽",
    "填入專案名稱、總預算與預備金比例（建議先留一筆預備金應付追加工程）。下方會自動顯示：預算合計、目前估計總花費、已付／未付金額、預算剩餘、工程完成率、逾期未付筆數、下一筆應付款、驗收待修項目數，以及各工種的預算／報價／實際對照表與圖表。",
    "## 2. 預算明細",
    "每個工項一列：空間、工種（下拉選單）、項目說明、預算、確定報價、實際金額、廠商、狀態。「目前估計」會自動取實際金額 → 沒有就取報價 → 再沒有就取預算；超出預算的列會標紅色。可記 200 項。",
    "## 3. 報價比較",
    "同一個工項最多填 3 家廠商報價，會自動找出最低價與最低價廠商，並算出最高與最低的價差。便宜不一定最好，請一併比較工法、材料、保固與工期。",
    "## 4. 付款紀錄",
    "依合約填入每一期款項（訂金、簽約金、期中款、尾款、追加款、保留款）的應付日期與金額。勾選「已付款＝是」並填付款日期；未付款的會自動顯示「逾期 N 天」或「N 天後到期」。",
    "## 5. 工程進度",
    "每個工種填預計開工／完工日，實際開工／完工日填了就會自動判斷：未開工、進行中、已完成、延誤（超過預計完工日仍未完成），並算出延誤天數。",
    "## 6. 驗收清單",
    "已預先列出 36 個常見驗收檢查項目（可自行修改或新增），逐項選擇「合格／待修／不適用」，待修項目可寫說明與複驗日期，總覽頁會統計待修數量。清單僅供參考，實際驗收標準請依合約與廠商說明。",
    "## 小提醒",
    "範例資料只是示範，選取黃色格子按 Delete 即可清空；請不要刪除整列或整欄，以免公式錯誤。",
    "金額單位為新台幣（元）。本表為記錄與試算工具，不提供法律或工程專業建議；合約、保固與施工規範請與廠商或專業人士確認。",
    "適用：Microsoft Excel 2010 以上（Windows／Mac）、Excel 網頁版、Google 試算表、LibreOffice Calc。",
    "Corn_Can 製作。僅供個人使用，請勿轉售或分享檔案。",
], cjk=C)

# ---------- 總覽 ----------
ov = wb.create_sheet("總覽")
title(ov, "裝潢預算＆工程總覽", "淺黃色格子為輸入，其餘自動計算。", cjk=C)
ins = [("專案名稱", "新家裝修（三房兩廳）", None), ("總預算（元）", 1500000, NT), ("預備金比例", 0.1, '0%'), ("今天日期", "=TODAY()", 'yyyy/m/d')]
for i, (k, v, f) in enumerate(ins):
    r = 4 + i
    a = ov.cell(r, 1, k); a.font = font(C, bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = ov.cell(r, 2, v); b.border = BORDER; b.font = font(C, size=12)
    if i < 3: b.fill = INPUT_FILL
    if f: b.number_format = f
B = "預算明細!"; P = "付款紀錄!"; S = "工程進度!"; V = "驗收清單!"
res = [("預備金（元）", "=ROUND(B5*B6,0)", NT),
       ("可分配到工項的預算", "=B5-B9", NT),
       ("工項預算合計", "=SUM(%sD5:D%d)" % (B, 4 + NB), NT),
       ("目前估計總花費", "=SUM(%sG5:G%d)" % (B, 4 + NB), NT),
       ("已付款合計", '=SUMIF(%sF5:F%d,"是",%sE5:E%d)' % (P, 4 + NP, P, 4 + NP), NT),
       ("尚未付款合計", '=SUMIF(%sF5:F%d,"否",%sE5:E%d)' % (P, 4 + NP, P, 4 + NP), NT),
       ("總預算剩餘（總預算－目前估計）", "=B5-B12", NT),
       ("預算使用率", "=IF(B5=0,0,B12/B5)", '0.0%'),
       ("工程完成率", '=IF(COUNTA(%sA5:A%d)=0,0,COUNTIF(%sI5:I%d,"已完成")/COUNTA(%sA5:A%d))' % (S, 4 + NS, S, 4 + NS, S, 4 + NS), '0%'),
       ("延誤中的工項", '=COUNTIF(%sI5:I%d,"延誤")' % (S, 4 + NS), '0'),
       ("逾期未付款筆數", '=COUNTIF(%sI5:I%d,"逾期*")' % (P, 4 + NP), '0'),
       ("下一筆應付日期", '=IF(COUNT(%sK5:K%d)=0,"無",MIN(%sK5:K%d))' % (P, 4 + NP, P, 4 + NP), 'yyyy/m/d'),
       ("下一筆應付金額", '=IF(B20="無","",SUMIFS(%sE5:E%d,%sF5:F%d,"否",%sD5:D%d,B20))' % (P, 4 + NP, P, 4 + NP, P, 4 + NP), NT),
       ("驗收待修項目", '=COUNTIF(%sC5:C%d,"待修")' % (V, 4 + NS), '0')]
for i, (k, f, nf) in enumerate(res):
    r = 9 + i
    a = ov.cell(r, 1, k); a.font = font(C, bold=True); a.fill = CORN_FILL if r in (12, 15) else GREY_FILL; a.border = BORDER
    b = ov.cell(r, 2, f); b.number_format = nf; b.border = BORDER; b.font = font(C, size=12, bold=r in (12, 15)); b.alignment = Alignment(horizontal="right")
ov.conditional_formatting.add("B15", FormulaRule(formula=["B15<0"], fill=RED_FILL))
ov.conditional_formatting.add("B12", FormulaRule(formula=["B12>B10"], fill=AMBER_FILL))
for cell in ("B18", "B19", "B22"):
    ov.conditional_formatting.add(cell, FormulaRule(formula=["%s>0" % cell], fill=RED_FILL))
header_row(ov, 3, ["工種", "預算", "確定報價", "實際金額", "目前估計", "差額（估計－預算）"], cjk=C, start_col=4)
for i, cat in enumerate(CATS):
    r = 4 + i
    ov.cell(r, 4, cat).font = font(C)
    ov.cell(r, 5, '=SUMIF(%sB$5:B$%d,D%d,%sD$5:D$%d)' % (B, 4 + NB, r, B, 4 + NB))
    ov.cell(r, 6, '=SUMIF(%sB$5:B$%d,D%d,%sE$5:E$%d)' % (B, 4 + NB, r, B, 4 + NB))
    ov.cell(r, 7, '=SUMIF(%sB$5:B$%d,D%d,%sF$5:F$%d)' % (B, 4 + NB, r, B, 4 + NB))
    ov.cell(r, 8, '=SUMIF(%sB$5:B$%d,D%d,%sG$5:G$%d)' % (B, 4 + NB, r, B, 4 + NB))
    ov.cell(r, 9, '=H%d-E%d' % (r, r))
    for col in range(4, 10):
        ov.cell(r, col).border = BORDER
        if col > 4: ov.cell(r, col).number_format = NT
rt = 4 + len(CATS)
ov.cell(rt, 4, "合計").font = font(C, bold=True)
for col in range(5, 10):
    L2 = "EFGHI"[col - 5]
    c = ov.cell(rt, col, "=SUM(%s4:%s%d)" % (L2, L2, rt - 1)); c.number_format = NT; c.font = font(C, bold=True); c.fill = CORN_FILL; c.border = BORDER
ov.cell(rt, 4).fill = CORN_FILL; ov.cell(rt, 4).border = BORDER
ov.conditional_formatting.add("I4:I%d" % (rt - 1), FormulaRule(formula=["I4>0"], fill=RED_FILL))
ch = BarChart(); ch.type = "bar"; ch.title = "各工種：預算 vs 目前估計"
ch.add_data(Reference(ov, min_col=5, min_row=3, max_row=rt - 1), titles_from_data=True)
ch.add_data(Reference(ov, min_col=8, min_row=3, max_row=rt - 1), titles_from_data=True)
ch.set_categories(Reference(ov, min_col=4, min_row=4, max_row=rt - 1))
ch.height = 11; ch.width = 16
ov.add_chart(ch, "K3")
widths(ov, {"A": 30, "B": 20, "C": 3, "D": 12, "E": 13, "F": 13, "G": 13, "H": 13, "I": 21})
landscape(ov)

# ---------- 預算明細 ----------
bd = wb.create_sheet("預算明細")
title(bd, "預算明細", "每個工項一列。目前估計＝實際金額 → 報價 → 預算（依序取有填的）。超出預算標紅色。", cjk=C)
header_row(bd, 4, ["空間", "工種", "項目說明", "預算", "確定報價", "實際金額", "目前估計", "差額", "廠商", "狀態", "備註"], cjk=C)
samp = [("全室", "拆除", "舊地板、舊廚具拆除清運", 60000, 55000, 55000, "大明工程", "已完成", ""),
        ("全室", "水電", "全室電線更新、插座增設", 180000, 195000, None, "安心水電", "已發包", "追加 6 個插座"),
        ("衛浴", "防水", "浴室防水層＋試水", 45000, 42000, None, "安心水電", "已發包", "試水 48 小時"),
        ("客廳", "木作", "電視牆＋天花板", 220000, None, None, "", "已報價", "等第三家報價"),
        ("全室", "油漆", "全室批土＋乳膠漆", 120000, None, None, "", "規劃中", ""),
        ("主臥", "系統櫃", "衣櫃 2 座", 150000, 138000, None, "好收納系統櫃", "已發包", "")]
dv_room = DataValidation(type="list", formula1='"%s"' % ",".join(ROOMS), allow_blank=True)
dv_cat = DataValidation(type="list", formula1="=總覽!$D$4:$D$%d" % (rt - 1), allow_blank=True)
dv_st = DataValidation(type="list", formula1='"規劃中,已報價,已發包,已完成"', allow_blank=True)
for dv in (dv_room, dv_cat, dv_st): bd.add_data_validation(dv)
dv_room.add("A5:A%d" % (4 + NB)); dv_cat.add("B5:B%d" % (4 + NB)); dv_st.add("J5:J%d" % (4 + NB))
for i in range(NB):
    r = 5 + i
    for col in (1, 2, 3, 4, 5, 6, 9, 10, 11):
        bd.cell(r, col).fill = INPUT_FILL
    if i < len(samp):
        s = samp[i]
        for col, v in zip((1, 2, 3, 4, 5, 6, 9, 10, 11), s):
            bd.cell(r, col, v)
    bd.cell(r, 7, '=IF(F%d<>"",F%d,IF(E%d<>"",E%d,IF(D%d<>"",D%d,"")))' % (r, r, r, r, r, r))
    bd.cell(r, 8, '=IF(OR(G%d="",D%d=""),"",G%d-D%d)' % (r, r, r, r))
    for col in range(1, 12):
        bd.cell(r, col).border = BORDER; bd.cell(r, col).font = font(C)
        if 4 <= col <= 8: bd.cell(r, col).number_format = NT
bd.conditional_formatting.add("A5:K%d" % (4 + NB), FormulaRule(formula=['AND(ISNUMBER($H5),$H5>0)'], fill=RED_FILL))
bd.conditional_formatting.add("A5:K%d" % (4 + NB), FormulaRule(formula=['$J5="已完成"'], fill=GREEN_FILL))
widths(bd, {"A": 9, "B": 11, "C": 28, "D": 12, "E": 12, "F": 12, "G": 12, "H": 11, "I": 16, "J": 10, "K": 22})
bd.freeze_panes = "A5"; landscape(bd)

# ---------- 報價比較 ----------
qc = wb.create_sheet("報價比較")
title(qc, "廠商報價比較", "同一工項最多 3 家。最低價自動標綠。請同時比較工法、材料、保固與工期。", cjk=C)
header_row(qc, 4, ["工項", "廠商 A", "A 報價", "廠商 B", "B 報價", "廠商 C", "C 報價", "最低價", "最低價廠商", "價差（高－低）", "最後選擇", "備註"], cjk=C)
qs = [("客廳木作（電視牆＋天花板）", "木匠甲", 238000, "木匠乙", 215000, "木匠丙", 226000, "", "乙含 2 年保固"),
      ("全室油漆", "彩色油漆", 118000, "好漆工坊", 126000, "", None, "", ""),
      ("主臥系統櫃", "好收納系統櫃", 138000, "櫃櫃好", 149000, "收納王", 141000, "好收納系統櫃", "板材等級相同")]
for i in range(NQ):
    r = 5 + i
    for col in (1, 2, 3, 4, 5, 6, 7, 11, 12):
        qc.cell(r, col).fill = INPUT_FILL
    if i < len(qs):
        for col, v in zip((1, 2, 3, 4, 5, 6, 7, 11, 12), qs[i]):
            if v != "" and v is not None: qc.cell(r, col, v)
    qc.cell(r, 8, '=IF(COUNT(C%d,E%d,G%d)=0,"",MIN(C%d,E%d,G%d))' % ((r,) * 6))
    qc.cell(r, 9, '=IF(H%d="","",IF(C%d=H%d,B%d,IF(E%d=H%d,D%d,F%d)))' % ((r,) * 8))
    qc.cell(r, 10, '=IF(COUNT(C%d,E%d,G%d)<2,"",MAX(C%d,E%d,G%d)-H%d)' % ((r,) * 7))
    for col in range(1, 13):
        qc.cell(r, col).border = BORDER; qc.cell(r, col).font = font(C)
        if col in (3, 5, 7, 8, 10): qc.cell(r, col).number_format = NT
for col in "CEG":
    qc.conditional_formatting.add("%s5:%s%d" % (col, col, 4 + NQ), FormulaRule(formula=['AND(ISNUMBER(%s5),%s5=$H5)' % (col, col)], fill=GREEN_FILL))
widths(qc, {"A": 26, "B": 13, "C": 11, "D": 13, "E": 11, "F": 13, "G": 11, "H": 11, "I": 14, "J": 13, "K": 14, "L": 18})
qc.freeze_panes = "B5"; landscape(qc)

# ---------- 付款紀錄 ----------
pm = wb.create_sheet("付款紀錄")
title(pm, "付款紀錄", "依合約填入每期款項。未付款會自動顯示逾期或到期天數（以今天日期計算）。", cjk=C)
header_row(pm, 4, ["廠商", "工種", "期別", "應付日期", "金額", "已付款", "付款日期", "付款方式", "狀態", "備註"], cjk=C)
T = dt.date.today()
ps = [("大明工程", "拆除", "尾款", D(2026, 11, 20), 55000, "是", D(2026, 11, 20), "轉帳", ""),
      ("安心水電", "水電", "訂金", D(2026, 11, 25), 58500, "是", D(2026, 11, 25), "轉帳", "報價 30%"),
      ("安心水電", "水電", "期中款", D(2026, 12, 15), 78000, "否", None, "", "配管完成後"),
      ("安心水電", "水電", "尾款", D(2027, 1, 10), 58500, "否", None, "", "驗收後"),
      ("好收納系統櫃", "系統櫃", "訂金", D(2026, 12, 3), 41400, "否", None, "", "下單前"),
      ("好收納系統櫃", "系統櫃", "尾款", D(2027, 1, 20), 96600, "否", None, "", "安裝驗收後")]
dv_ph = DataValidation(type="list", formula1='"訂金,簽約金,期中款,尾款,追加款,保留款,其他"', allow_blank=True)
dv_yn = DataValidation(type="list", formula1='"是,否"', allow_blank=True)
dv_c2 = DataValidation(type="list", formula1="=總覽!$D$4:$D$%d" % (rt - 1), allow_blank=True)
dv_m = DataValidation(type="list", formula1='"轉帳,現金,刷卡,支票,其他"', allow_blank=True)
for dv in (dv_ph, dv_yn, dv_c2, dv_m): pm.add_data_validation(dv)
dv_ph.add("C5:C%d" % (4 + NP)); dv_yn.add("F5:F%d" % (4 + NP)); dv_c2.add("B5:B%d" % (4 + NP)); dv_m.add("H5:H%d" % (4 + NP))
for i in range(NP):
    r = 5 + i
    for col in (1, 2, 3, 4, 5, 6, 7, 8, 10):
        pm.cell(r, col).fill = INPUT_FILL
    if i < len(ps):
        for col, v in zip((1, 2, 3, 4, 5, 6, 7, 8, 10), ps[i]):
            if v not in ("", None): pm.cell(r, col, v)
    pm.cell(r, 9, '=IF(E%d="","",IF(F%d="是","已付",IF(D%d="","未填日期",IF(D%d<總覽!$B$7,"逾期 "&(總覽!$B$7-D%d)&" 天",IF(D%d=總覽!$B$7,"今天到期",(D%d-總覽!$B$7)&" 天後到期")))))' % ((r,) * 7))
    pm.cell(r, 11, '=IF(AND(F%d="否",ISNUMBER(D%d)),D%d,"")' % (r, r, r)); pm.cell(r, 11).number_format = 'yyyy/m/d'
    pm.cell(r, 4).number_format = 'yyyy/m/d'; pm.cell(r, 7).number_format = 'yyyy/m/d'; pm.cell(r, 5).number_format = NT
    for col in range(1, 11):
        pm.cell(r, col).border = BORDER; pm.cell(r, col).font = font(C)
pm.conditional_formatting.add("I5:I%d" % (4 + NP), FormulaRule(formula=['LEFT(I5,2)="逾期"'], fill=RED_FILL))
pm.conditional_formatting.add("I5:I%d" % (4 + NP), FormulaRule(formula=['AND(F5="否",ISNUMBER(D5),D5-總覽!$B$7>=0,D5-總覽!$B$7<=7)'], fill=AMBER_FILL))
pm.conditional_formatting.add("I5:I%d" % (4 + NP), FormulaRule(formula=['I5="已付"'], fill=GREEN_FILL))
widths(pm, {"A": 16, "B": 10, "C": 10, "D": 12, "E": 12, "F": 9, "G": 12, "H": 10, "I": 15, "J": 20})
pm.column_dimensions["K"].hidden = True
pm["K4"] = "輔助（未付日期）"
pm.freeze_panes = "A5"; landscape(pm)

# ---------- 工程進度 ----------
sp = wb.create_sheet("工程進度")
title(sp, "工程進度", "填入預計與實際日期，狀態與延誤天數自動判斷（以今天日期計算）。", cjk=C)
header_row(sp, 4, ["工種／工項", "廠商", "預計開工", "預計完工", "實際開工", "實際完工", "預計工期（天）", "延誤天數", "狀態", "備註"], cjk=C)
ss = [("拆除清運", "大明工程", D(2026, 11, 16), D(2026, 11, 20), D(2026, 11, 16), D(2026, 11, 19), ""),
      ("水電配管", "安心水電", D(2026, 11, 23), D(2026, 12, 12), D(2026, 11, 24), None, ""),
      ("浴室防水＋試水", "安心水電", D(2026, 12, 14), D(2026, 12, 19), None, None, ""),
      ("木作", "", D(2026, 12, 21), D(2027, 1, 9), None, None, "待選廠商"),
      ("油漆", "", D(2027, 1, 11), D(2027, 1, 20), None, None, ""),
      ("系統櫃安裝", "好收納系統櫃", D(2027, 1, 22), D(2027, 1, 24), None, None, "")]
for i in range(NS):
    r = 5 + i
    for col in (1, 2, 3, 4, 5, 6, 10):
        sp.cell(r, col).fill = INPUT_FILL
    if i < len(ss):
        for col, v in zip((1, 2, 3, 4, 5, 6, 10), ss[i]):
            if v not in ("", None): sp.cell(r, col, v)
    sp.cell(r, 7, '=IF(OR(C%d="",D%d=""),"",D%d-C%d+1)' % ((r,) * 4))
    sp.cell(r, 8, '=IF(D%d="","",IF(F%d<>"",MAX(0,F%d-D%d),MAX(0,總覽!$B$7-D%d)))' % ((r,) * 5))
    sp.cell(r, 9, '=IF(A%d="","",IF(F%d<>"","已完成",IF(AND(D%d<>"",總覽!$B$7>D%d),"延誤",IF(E%d<>"","進行中","未開工"))))' % ((r,) * 5))
    for col in (3, 4, 5, 6): sp.cell(r, col).number_format = 'yyyy/m/d'
    for col in range(1, 11):
        sp.cell(r, col).border = BORDER; sp.cell(r, col).font = font(C)
sp.conditional_formatting.add("I5:I%d" % (4 + NS), FormulaRule(formula=['I5="延誤"'], fill=RED_FILL))
sp.conditional_formatting.add("I5:I%d" % (4 + NS), FormulaRule(formula=['I5="進行中"'], fill=BLUE_FILL))
sp.conditional_formatting.add("I5:I%d" % (4 + NS), FormulaRule(formula=['I5="已完成"'], fill=GREEN_FILL))
widths(sp, {"A": 22, "B": 16, "C": 12, "D": 12, "E": 12, "F": 12, "G": 14, "H": 10, "I": 10, "J": 20})
sp.freeze_panes = "A5"; landscape(sp)

# ---------- 驗收清單 ----------
vc = wb.create_sheet("驗收清單")
title(vc, "完工驗收清單", "逐項檢查並選擇結果。項目可自行修改或新增；清單僅供參考，驗收標準請依合約。", cjk=C)
header_row(vc, 4, ["空間／類別", "檢查項目", "結果", "待修說明", "複驗日期", "已修好"], cjk=C)
items = [("水電", "每個插座通電正常、開關控制正確的燈"), ("水電", "總電箱迴路標示清楚"), ("水電", "冷熱水出水正常、水壓足夠"),
         ("水電", "各排水孔排水順暢、無回堵"), ("水電", "管線接頭、水龍頭無滲漏"), ("水電", "網路、電視、電話孔位有訊號"),
         ("衛浴", "防水試水已完成並有紀錄"), ("衛浴", "地面洩水坡度正確、不積水"), ("衛浴", "馬桶沖水、固定牢固、無異味"),
         ("衛浴", "淋浴拉門／浴櫃開關順暢、矽利康收邊完整"), ("衛浴", "排風扇運作正常"), ("泥作", "磁磚平整、無明顯高低差與裂痕"),
         ("泥作", "輕敲磁磚無大面積空心聲"), ("泥作", "磁磚填縫完整、顏色一致"), ("木作", "天花板平整、無裂縫、維修孔位置正確"),
         ("木作", "櫃門、抽屜開關順暢、對縫整齊"), ("木作", "五金（鉸鍊、滑軌、把手）牢固"), ("油漆", "牆面平整、無明顯刷痕、色差、污點"),
         ("油漆", "轉角、收邊乾淨"), ("地板", "地板平整、踩踏無異音或膨起"), ("地板", "踢腳板與收邊條密合"),
         ("門窗", "門窗開關順暢、可正常上鎖"), ("門窗", "窗戶周邊無滲水痕跡"), ("門窗", "紗窗完整、玻璃無刮傷"),
         ("系統櫃", "尺寸、顏色、板材與報價單一致"), ("系統櫃", "層板、吊桿承重正常"), ("廚具", "水槽、龍頭、排水無滲漏"),
         ("廚具", "爐具、抽油煙機、烘碗機運作正常"), ("廚具", "檯面無刮傷、接縫密合"), ("空調", "冷氣運轉正常、排水管不滴水"),
         ("燈具", "所有燈具亮度、色溫符合規劃"), ("清潔", "細清完成、無殘留粉塵與膠漬"), ("文件", "取得保固書與保固期限"),
         ("文件", "取得水電配置圖／管線照片"), ("文件", "設備說明書與遙控器齊全"), ("文件", "追加工程金額已書面確認")]
dv_r = DataValidation(type="list", formula1='"合格,待修,不適用"', allow_blank=True)
dv_ok = DataValidation(type="list", formula1='"是,否"', allow_blank=True)
vc.add_data_validation(dv_r); vc.add_data_validation(dv_ok)
dv_r.add("C5:C%d" % (4 + NS)); dv_ok.add("F5:F%d" % (4 + NS))
res_s = {0: "合格", 1: "合格", 3: "待修", 12: "待修"}
notes = {3: "陽台排水較慢，請水電再檢查", 12: "客廳靠窗 2 片磁磚空心"}
for i in range(NS):
    r = 5 + i
    for col in range(1, 7):
        c = vc.cell(r, col); c.fill = INPUT_FILL; c.border = BORDER; c.font = font(C)
    if i < len(items):
        vc.cell(r, 1, items[i][0]); vc.cell(r, 2, items[i][1])
    if i in res_s: vc.cell(r, 3, res_s[i])
    if i in notes: vc.cell(r, 4, notes[i]); vc.cell(r, 5, D(2027, 1, 28)); vc.cell(r, 6, "否")
    vc.cell(r, 5).number_format = 'yyyy/m/d'
vc.conditional_formatting.add("A5:F%d" % (4 + NS), FormulaRule(formula=['AND($C5="待修",$F5<>"是")'], fill=RED_FILL))
vc.conditional_formatting.add("A5:F%d" % (4 + NS), FormulaRule(formula=['OR($C5="合格",$F5="是")'], fill=GREEN_FILL))
vc["H4"] = "統計"; vc["H4"].font = font(C, bold=True)
for j, (k, f) in enumerate([("合格", '=COUNTIF(C5:C%d,"合格")' % (4 + NS)), ("待修（未修好）", '=COUNTIFS(C5:C%d,"待修",F5:F%d,"<>是")' % (4 + NS, 4 + NS)),
                            ("不適用", '=COUNTIF(C5:C%d,"不適用")' % (4 + NS)), ("尚未檢查", '=COUNTA(B5:B%d)-COUNTA(C5:C%d)' % (4 + NS, 4 + NS))]):
    vc.cell(5 + j, 8, k).font = font(C); vc.cell(5 + j, 9, f).font = font(C, bold=True)
    vc.cell(5 + j, 8).border = BORDER; vc.cell(5 + j, 9).border = BORDER
widths(vc, {"A": 12, "B": 44, "C": 9, "D": 30, "E": 12, "F": 9, "G": 3, "H": 16, "I": 8})
vc.freeze_panes = "A5"; landscape(vc)

wb.active = 1
wb.save(OUT); print("saved", OUT)
