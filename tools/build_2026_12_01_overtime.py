"""工時打卡＆加班費紀錄表（繁中）."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from common import *

OUT = sys.argv[1]
J = True
D = dt.date; T = dt.time
N = 500
wb = Workbook()
hw = wb.active; hw.title = "使用說明"
howto(hw, "工時打卡＆加班費紀錄表 – 使用說明", [
    "## 這個檔案能做什麼",
    "自己記錄每天上下班時間，自動算出實際工時、平日加班時數、休息日出勤時數與加班費試算，並依月份統計，方便月底對照薪資單、確認加班有沒有算對。",
    "淡黃色格子是輸入欄；白色格子有公式會自動計算，請不要覆蓋。",
    "## 1. 設定（先填這頁）",
    "B4「平日每小時工資額」：時薪制直接填時薪；月薪制常見的估算方式是「月薪 ÷ 30 ÷ 8」（例如月薪 36,000 元 → 150 元）。實際基準應依你的勞動契約與工資內容而定，若不確定請向公司人資確認。",
    "B5 每日正常工時預設 8 小時；B6 每月延長工時上限預設 46 小時（一般情況）。",
    "加班費倍率依勞動基準法第 24 條的最低標準預設：",
    "　‧平日延長工時：前 2 小時 × 1又1/3，第 3～4 小時 × 1又2/3。",
    "　‧休息日出勤（依實際出勤時數）：前 2 小時 × 1又1/3，第 3～8 小時 × 1又2/3，第 9～12 小時 × 2又2/3。",
    "如果公司給的比法定標準高，可以直接修改倍率。",
    "## 2. 打卡紀錄（每天輸入一列）",
    "輸入日期、日別（平日／休息日／國定假日・例假）、上班與下班時間（例如 09:00、18:30）、中間休息分鐘數（例如午休 60）。跨夜下班（例如 22:00～02:00）也會自動計算。",
    "「加班處理」選「加班費」會試算金額；選「補休」則金額顯示 0，時數改計入「補休時數」。",
    "「國定假日・例假」出勤只記錄工時，不自動試算加班費（這類出勤的給付方式較複雜，請依公司規定或向主管機關確認），可把實際領到的金額寫在備註。",
    "「提醒」欄會在平日延長超過 4 小時、單日總工時超過 12 小時時標示，供你自我檢查。",
    "## 3. 月統計",
    "在 B3 輸入年份，自動整理每個月的出勤天數、總工時、平日加班、休息日出勤、補休時數與加班費試算合計；當月延長工時（平日加班＋休息日出勤）超過設定上限時會以紅色標示。",
    "## 重要說明",
    "本檔案只是個人記錄與試算工具，計算結果僅供參考，不構成法律意見；實際應領金額依勞動契約、公司規定與勞動部最新公告為準。若有勞資爭議，請洽各地勞工局或勞動部諮詢。",
    "倍率規定參考：勞動基準法第 24 條；臺中市政府勞工局「勞動基準法修正案常見問答集」（114 年 11 月版）中的休息日出勤算例。",
    "## 小提醒",
    "範例資料只是示範，開始使用前請選取淡黃色儲存格按 Delete 清除，不要整列刪除以免公式跑掉。可記錄 500 天。",
    "支援 Microsoft Excel 2010 以上（Windows／Mac）、Excel 網頁版、Google 試算表、LibreOffice Calc。",
    "Corn_Can 製作，僅供個人使用，請勿轉售或分享檔案。",
], cjk=J)

st = wb.create_sheet("設定")
title(st, "設定", "淡黃色可修改。倍率預設為勞基法第 24 條最低標準。", cjk=J)
rows = [("平日每小時工資額（元）", 150, "#,##0.00"), ("每日正常工時（小時）", 8, "0.0"), ("每月延長工時上限（小時）", 46, "0"),
        ("", None, None),
        ("平日加班 前2小時 倍率", "=4/3", "0.0000"), ("平日加班 第3～4小時 倍率", "=5/3", "0.0000"),
        ("休息日 前2小時 倍率", "=4/3", "0.0000"), ("休息日 第3～8小時 倍率", "=5/3", "0.0000"), ("休息日 第9～12小時 倍率", "=8/3", "0.0000")]
for i, (lab, v, fmt) in enumerate(rows):
    r = 4 + i
    if not lab:
        continue
    a = st.cell(r, 1, lab); a.font = font(J, bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = st.cell(r, 2, v); b.fill = INPUT_FILL; b.border = BORDER; b.font = font(J); b.number_format = fmt
header_row(st, 4, ["日別"], cjk=J, start_col=4); header_row(st, 4, ["加班處理"], cjk=J, start_col=6)
for i, v in enumerate(["平日", "休息日", "國定假日・例假"]):
    c = st.cell(5 + i, 4, v); c.border = BORDER; c.font = font(J)
for i, v in enumerate(["加班費", "補休"]):
    c = st.cell(5 + i, 6, v); c.border = BORDER; c.font = font(J)
st["A14"] = "月薪換算參考：月薪 ÷ 30 ÷ 8 → 在下方輸入月薪可看估算值（僅供參考）"; st["A14"].font = font(J, italic=True, color="6B7280")
st["A15"] = "月薪（元）"; st["B15"] = 36000; st["A16"] = "估算平日每小時工資額"; st["B16"] = "=B15/30/8"
for r in (15, 16):
    st.cell(r, 1).font = font(J, bold=True); st.cell(r, 1).fill = GREY_FILL; st.cell(r, 1).border = st.cell(r, 2).border = BORDER
    st.cell(r, 2).number_format = "#,##0.00"
st["B15"].fill = INPUT_FILL
widths(st, {"A": 28, "B": 14, "C": 3, "D": 16, "E": 3, "F": 12})

S = "設定!$B$"
rc = wb.create_sheet("打卡紀錄")
title(rc, "打卡紀錄", "每天輸入一列。淡黃色為輸入欄，其他欄位自動計算。", cjk=J)
heads = ["日期", "日別", "上班", "下班", "休息（分鐘）", "加班處理", "備註", "實際工時", "平日加班時數",
         "休息日出勤時數", "加班費試算（元）", "補休時數", "提醒", "_年月"]
header_row(rc, 4, heads, cjk=J)
data = [(D(2026, 11, 2), "平日", T(9, 0), T(18, 0), 60, "加班費", None),
        (D(2026, 11, 3), "平日", T(9, 0), T(20, 30), 60, "加班費", "專案上線"),
        (D(2026, 11, 7), "休息日", T(10, 0), T(16, 0), 0, "加班費", "週六支援活動"),
        (D(2026, 11, 12), "平日", T(9, 0), T(21, 0), 60, "補休", "月底結帳"),
        (D(2026, 11, 20), "平日", T(14, 0), T(2, 0), 60, "加班費", "跨夜系統維護"),
        (D(2026, 12, 1), "平日", T(8, 30), T(19, 30), 60, "加班費", None)]
for i in range(N):
    r = 5 + i
    if i < len(data):
        for k, v in enumerate(data[i]):
            if v is not None:
                rc.cell(r, 1 + k, v)
    rc.cell(r, 8, f'=IF(OR(C{r}="",D{r}=""),"",ROUND(MAX(0,(D{r}-C{r}+(D{r}<C{r}))*24-N(E{r})/60),2))')
    rc.cell(r, 9, f'=IF(H{r}="","",IF(B{r}="平日",MAX(0,H{r}-{S}5),0))')
    rc.cell(r, 10, f'=IF(H{r}="","",IF(B{r}="休息日",H{r},0))')
    pay = (f'IF(B{r}="平日",{S}4*({S}8*MIN(I{r},2)+{S}9*MAX(0,I{r}-2)),'
           f'IF(B{r}="休息日",{S}4*({S}10*MIN(J{r},2)+{S}11*MAX(0,MIN(J{r},8)-2)+{S}12*MAX(0,J{r}-8)),0))')
    rc.cell(r, 11, f'=IF(H{r}="","",IF(F{r}="補休",0,ROUND({pay},0)))')
    rc.cell(r, 12, f'=IF(H{r}="","",IF(F{r}="補休",I{r}+J{r},0))')
    rc.cell(r, 13, f'=IF(H{r}="","",IF(H{r}>12,"單日工時逾12小時",IF(I{r}>4,"平日延長逾4小時","")))')
    rc.cell(r, 14, f'=IF(A{r}="","",YEAR(A{r})*100+MONTH(A{r}))')
    for k in range(1, 15):
        c = rc.cell(r, k); c.border = BORDER; c.font = font(J)
        if k <= 7:
            c.fill = INPUT_FILL
    rc.cell(r, 1).number_format = "yyyy/mm/dd"
    rc.cell(r, 3).number_format = rc.cell(r, 4).number_format = "hh:mm"
    for k in (8, 9, 10, 12):
        rc.cell(r, k).number_format = "0.00"
    rc.cell(r, 11).number_format = "#,##0"
for f, col in (("=設定!$D$5:$D$7", "B"), ("=設定!$F$5:$F$6", "F")):
    v = DataValidation(type="list", formula1=f, allow_blank=True); rc.add_data_validation(v); v.add(f"{col}5:{col}{4+N}")
v = DataValidation(type="whole", operator="between", formula1="0", formula2="720", allow_blank=True, showErrorMessage=True, error="請輸入 0～720 的分鐘數")
rc.add_data_validation(v); v.add(f"E5:E{4+N}")
rc.conditional_formatting.add(f"M5:M{4+N}", FormulaRule(formula=['M5<>""'], fill=RED_FILL))
rc.conditional_formatting.add(f"B5:B{4+N}", FormulaRule(formula=['B5="休息日"'], fill=BLUE_FILL))
rc.conditional_formatting.add(f"I5:J{4+N}", FormulaRule(formula=['AND(ISNUMBER(I5),I5>0)'], fill=AMBER_FILL))
widths(rc, {"A": 12, "B": 14, "C": 8, "D": 8, "E": 9, "F": 10, "G": 16, "H": 9, "I": 10, "J": 10, "K": 12, "L": 9, "M": 17, "N": 8})
rc.column_dimensions["N"].hidden = True
rc.freeze_panes = "B5"; landscape(rc)

R = lambda col: f"打卡紀錄!${col}$5:${col}${4+N}"
ms = wb.create_sheet("月統計", 1)
title(ms, "月統計", "在 B3 輸入年份，自動彙整每月工時與加班。", cjk=J)
ms["A3"] = "年份"; ms["A3"].font = font(J, bold=True); ms["B3"] = 2026; ms["B3"].fill = INPUT_FILL; ms["B3"].border = BORDER
heads = ["月份", "出勤天數", "總工時", "平日加班時數", "休息日出勤時數", "延長工時合計", "補休時數", "加班費試算（元）", "上限檢查"]
header_row(ms, 5, heads, cjk=J)
for m in range(1, 13):
    r = 5 + m
    key = f"$B$3*100+{m}"
    ms.cell(r, 1, f"{m} 月")
    ms.cell(r, 2, f'=COUNTIFS({R("N")},{key},{R("H")},">0")')
    ms.cell(r, 3, f'=SUMIFS({R("H")},{R("N")},{key})')
    ms.cell(r, 4, f'=SUMIFS({R("I")},{R("N")},{key})')
    ms.cell(r, 5, f'=SUMIFS({R("J")},{R("N")},{key})')
    ms.cell(r, 6, f'=D{r}+E{r}')
    ms.cell(r, 7, f'=SUMIFS({R("L")},{R("N")},{key})')
    ms.cell(r, 8, f'=SUMIFS({R("K")},{R("N")},{key})')
    ms.cell(r, 9, f'=IF(F{r}>設定!$B$6,"超過上限","")')
ms.cell(18, 1, "全年合計")
for k, col in enumerate("BCDEFGH"):
    ms.cell(18, k + 2, f"=SUM({col}6:{col}17)")
for r in range(6, 19):
    for k in range(1, 10):
        c = ms.cell(r, k); c.border = BORDER; c.font = font(J, bold=(r == 18))
    for k in (3, 4, 5, 6, 7):
        ms.cell(r, k).number_format = "0.00"
    ms.cell(r, 8).number_format = "#,##0"
ms.conditional_formatting.add("I6:I17", FormulaRule(formula=['I6<>""'], fill=RED_FILL))
ms.conditional_formatting.add("F6:F17", FormulaRule(formula=['F6>設定!$B$6'], fill=RED_FILL))
widths(ms, {"A": 10, "B": 10, "C": 10, "D": 13, "E": 14, "F": 13, "G": 10, "H": 15, "I": 11})
landscape(ms)
wb.save(OUT)
