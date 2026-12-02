"""團購／小賣家 接單出貨管理表（繁中）."""
import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from common import *

OUT = sys.argv[1]
J = True
D = dt.date
NP, NO, NC = 60, 800, 150
wb = Workbook()
hw = wb.active; hw.title = "使用說明"
howto(hw, "團購接單＆出貨管理表 – 使用說明", [
    "## 這個檔案能做什麼",
    "給開團的團購主、小量接單的手作／烘焙／代購賣家使用：把每筆訂單登記在同一張表，自動算金額、運費與毛利，追蹤誰還沒付款、哪些還沒出貨，並統計每個商品賣了多少、還剩多少可賣。",
    "淡黃色格子是輸入欄；白色格子有公式會自動計算，請不要覆蓋。",
    "## 1. 設定",
    "可修改「取貨方式」「付款方式」「出貨狀態」的選項（例如新增「面交－捷運站」）。下拉選單會自動更新。",
    "## 2. 商品清單",
    "每個商品一列：商品名稱、規格、售價、成本、可售數量（團購限量或庫存）。「已訂數量」「剩餘可售」「營收」「毛利」會從訂單自動統計；剩餘數量為 0 或負數時會變紅色提醒，避免超賣。",
    "成本可只填你算得出來的進貨或材料成本；不填則毛利以 0 成本計算。",
    "## 3. 訂單登記（主要使用這頁）",
    "每一列登記一個商品品項：訂單編號、日期、客人（暱稱即可）、商品（下拉選單）、數量。單價會自動帶入商品清單的售價，小計自動計算。",
    "同一位客人一次買多樣商品時，用相同的「訂單編號」分成多列；運費與折扣只要填在其中一列即可，避免重複計算。",
    "填入「已收金額」後會自動判斷收款狀態：未付款（紅）／部分付款（黃）／已付清（綠）。「出貨狀態」選「取消」的列不會計入營收與數量。",
    "同一筆訂單的付款也可以只填在其中一列，這時個別列的收款狀態可能顯示未付款，請以「客人對帳」頁的尚欠金額為準。",
    "## 4. 客人對帳",
    "在 A 欄輸入客人名稱（要和訂單登記中的寫法完全一樣），自動彙總這位客人的訂購件數、應收、已收與尚欠金額，以及還沒出貨的品項數，方便一次核對、傳訊息提醒付款。",
    "## 5. 統計總覽",
    "顯示總營收、成本、毛利、已收／未收款、待出貨筆數，以及依取貨方式、付款方式與月份的統計。在 B3 輸入年份可看該年的每月營收。",
    "## 小提醒",
    "範例資料只是示範，開始使用前請選取淡黃色儲存格按 Delete 清除，不要整列刪除以免公式跑掉。",
    "容量：商品 60 項、訂單明細 800 列、客人對帳 150 位。",
    "請妥善保管客人資料，只記錄出貨必要的資訊，也不要把檔案分享給無關的人。",
    "本檔案只是記錄與計算工具，不包含稅務或法律建議；是否需要辦理營業登記或報稅，請依財政部與國稅局公告為準。",
    "支援 Microsoft Excel 2010 以上（Windows／Mac）、Excel 網頁版、Google 試算表、LibreOffice Calc。",
    "Corn_Can 製作，僅供個人使用，請勿轉售或分享檔案。",
], cjk=J)

st = wb.create_sheet("設定")
title(st, "設定", "修改清單，下拉選單會自動更新。", cjk=J)
lists = {1: ("取貨方式", ["面交", "超商取貨", "宅配", "自取", "郵寄"]),
         3: ("付款方式", ["銀行轉帳", "現金", "貨到付款", "行動支付", "其他"]),
         5: ("出貨狀態", ["待出貨", "已出貨", "已取貨", "取消"])}
for col, (h, vals) in lists.items():
    header_row(st, 4, [h], cjk=J, start_col=col)
    for i in range(10):
        c = st.cell(5 + i, col, vals[i] if i < len(vals) else None); c.fill = INPUT_FILL; c.border = BORDER; c.font = font(J)
widths(st, {"A": 14, "B": 3, "C": 14, "D": 3, "E": 14})
PICK, PAY, SHIP = "設定!$A$5:$A$14", "設定!$C$5:$C$14", "設定!$E$5:$E$14"

O = "訂單登記"
OE, OF, OH, OI, OJ, OK, OM, ON, OO, OP, OB, OD, OL = [f"{O}!${L}$5:${L}${4+NO}" for L in "EFHIJKMNOPBDL"]
pr = wb.create_sheet("商品清單")
title(pr, "商品清單", "已訂數量、剩餘、營收、毛利自動統計（不含取消的訂單）。", cjk=J)
header_row(pr, 4, ["商品名稱", "規格", "售價（元）", "成本（元）", "可售數量", "已訂數量", "剩餘可售", "營收（元）", "毛利（元）", "備註"], cjk=J)
items = [("手工牛軋糖", "300g／盒", 280, 150, 60, None), ("蔓越莓雪Q餅", "200g／袋", 220, 110, 50, None),
         ("堅果塔禮盒", "12入", 450, 260, 30, "年節限定"), ("手工果醬", "250ml／罐", 180, 85, 40, None)]
for i in range(NP):
    r = 5 + i
    v = items[i] if i < len(items) else (None,) * 6
    for j, col in enumerate((1, 2, 3, 4, 5, 10)):
        c = pr.cell(r, col, v[j]); c.fill = INPUT_FILL
    pr.cell(r, 6, f'=IF(A{r}="","",SUMIFS({OF},{OE},A{r},{OO},"<>取消"))')
    pr.cell(r, 7, f'=IF(OR(A{r}="",NOT(ISNUMBER(E{r}))),"",E{r}-F{r})')
    pr.cell(r, 8, f'=IF(A{r}="","",SUMIFS({OH},{OE},A{r},{OO},"<>取消"))')
    pr.cell(r, 9, f'=IF(A{r}="","",H{r}-F{r}*N(D{r}))')
    for col in range(1, 11): pr.cell(r, col).border = BORDER; pr.cell(r, col).font = font(J)
    for col in (3, 4, 8, 9): pr.cell(r, col).number_format = "#,##0"
pr.conditional_formatting.add(f"G5:G{4+NP}", FormulaRule(formula=['AND(ISNUMBER(G5),G5<=0)'], fill=RED_FILL))
pr.conditional_formatting.add(f"G5:G{4+NP}", FormulaRule(formula=['AND(ISNUMBER(G5),G5>0,G5<=5)'], fill=AMBER_FILL))
widths(pr, {"A": 18, "B": 12, "C": 11, "D": 11, "E": 10, "F": 10, "G": 10, "H": 12, "I": 12, "J": 16})
pr.freeze_panes = "B5"; landscape(pr)
PN, PC = f"商品清單!$A$5:$A${4+NP}", f"商品清單!$C$5:$C${4+NP}"

od = wb.create_sheet(O)
title(od, "訂單登記", "一列一個品項。同一筆訂單用相同編號；運費、折扣只填在其中一列。", cjk=J)
heads = ["訂單編號", "訂購日期", "客人", "取貨方式", "商品", "數量", "單價", "小計", "運費", "折扣", "應收金額",
         "付款方式", "已收金額", "未收金額", "出貨狀態", "出貨日期", "收款狀態", "備註", "_月"]
header_row(od, 4, heads, cjk=J)
orders = [("A001", D(2026, 12, 1), "王小姐", "超商取貨", "手工牛軋糖", 2, 60, 0, "銀行轉帳", None, "待出貨", None, None),
          ("A001", D(2026, 12, 1), "王小姐", "超商取貨", "手工果醬", 1, 0, 0, "銀行轉帳", None, "待出貨", None, None),
          ("A002", D(2026, 12, 1), "阿傑", "面交", "堅果塔禮盒", 2, 0, 50, "現金", 850, "已取貨", D(2026, 12, 3), "老客人折 50"),
          ("A003", D(2026, 12, 2), "林媽媽", "宅配", "蔓越莓雪Q餅", 5, 150, 0, "銀行轉帳", 600, "已出貨", D(2026, 12, 4), "先付一半"),
          ("A004", D(2026, 12, 2), "小美", "自取", "手工牛軋糖", 1, 0, 0, "行動支付", 280, "待出貨", None, None),
          ("A005", D(2026, 12, 3), "陳先生", "超商取貨", "手工果醬", 2, 60, 0, "銀行轉帳", None, "取消", None, "客人取消")]
for i in range(NO):
    r = 5 + i
    if i < len(orders):
        o = orders[i]
        vals = {1: o[0], 2: o[1], 3: o[2], 4: o[3], 5: o[4], 6: o[5], 9: o[6], 10: o[7], 12: o[8], 13: o[9], 15: o[10], 16: o[11], 18: o[12]}
    else:
        vals = {}
    for col in (1, 2, 3, 4, 5, 6, 9, 10, 12, 13, 15, 16, 18):
        c = od.cell(r, col, vals.get(col)); c.fill = INPUT_FILL
    od.cell(r, 7, f'=IF(E{r}="","",IFERROR(INDEX({PC},MATCH(E{r},{PN},0)),"查無商品"))')
    od.cell(r, 8, f'=IF(OR(E{r}="",NOT(ISNUMBER(G{r}))),"",N(F{r})*G{r})')
    od.cell(r, 11, f'=IF(AND(E{r}="",N(I{r})=0),"",IF(O{r}="取消",0,N(H{r})+N(I{r})-N(J{r})))')
    od.cell(r, 14, f'=IF(K{r}="","",K{r}-N(M{r}))')
    od.cell(r, 17, f'=IF(K{r}="","",IF(O{r}="取消","—",IF(N{r}<=0,"已付清",IF(N(M{r})>0,"部分付款","未付款"))))')
    od.cell(r, 19, f'=IF(ISNUMBER(B{r}),YEAR(B{r})*100+MONTH(B{r}),"")')
    for col in range(1, 20): od.cell(r, col).border = BORDER; od.cell(r, col).font = font(J)
    od.cell(r, 2).number_format = od.cell(r, 16).number_format = "yyyy/m/d"
    for col in (7, 8, 9, 10, 11, 13, 14): od.cell(r, col).number_format = "#,##0"
for rng, f in ((f"D5:D{4+NO}", PICK), (f"E5:E{4+NO}", PN), (f"L5:L{4+NO}", PAY), (f"O5:O{4+NO}", SHIP)):
    dv = DataValidation(type="list", formula1=f, allow_blank=True); od.add_data_validation(dv); dv.add(rng)
dv = DataValidation(type="whole", operator="between", formula1="0", formula2="9999", allow_blank=True, showErrorMessage=True, error="請輸入 0 以上的整數")
od.add_data_validation(dv); dv.add(f"F5:F{4+NO}")
for txt, fill in (("未付款", RED_FILL), ("部分付款", AMBER_FILL), ("已付清", GREEN_FILL)):
    od.conditional_formatting.add(f"Q5:Q{4+NO}", FormulaRule(formula=[f'Q5="{txt}"'], fill=fill))
od.conditional_formatting.add(f"O5:O{4+NO}", FormulaRule(formula=['O5="待出貨"'], fill=BLUE_FILL))
od.conditional_formatting.add(f"A5:R{4+NO}", FormulaRule(formula=['$O5="取消"'], font=font(J, color="9CA3AF", strike=True)))
od.conditional_formatting.add(f"G5:G{4+NO}", FormulaRule(formula=['G5="查無商品"'], fill=RED_FILL))
od.column_dimensions["S"].hidden = True
widths(od, {"A": 9, "B": 11, "C": 11, "D": 10, "E": 16, "F": 6, "G": 8, "H": 9, "I": 7, "J": 7, "K": 10, "L": 10,
            "M": 10, "N": 10, "O": 9, "P": 11, "Q": 10, "R": 16})
od.freeze_panes = "D5"; landscape(od)

cu = wb.create_sheet("客人對帳")
title(cu, "客人對帳", "A 欄輸入客人名稱（需與訂單登記寫法相同），自動彙總。", cjk=J)
header_row(cu, 4, ["客人", "品項列數", "訂購件數", "應收金額", "已收金額", "尚欠金額", "待出貨品項", "狀態"], cjk=J)
names = ["王小姐", "阿傑", "林媽媽", "小美", "陳先生"]
OC = f"{O}!$C$5:$C${4+NO}"
for i in range(NC):
    r = 5 + i
    c = cu.cell(r, 1, names[i] if i < len(names) else None); c.fill = INPUT_FILL
    cu.cell(r, 2, f'=IF(A{r}="","",COUNTIFS({OC},A{r},{OO},"<>取消",{OE},"?*"))')
    cu.cell(r, 3, f'=IF(A{r}="","",SUMIFS({OF},{OC},A{r},{OO},"<>取消"))')
    cu.cell(r, 4, f'=IF(A{r}="","",SUMIFS({OK},{OC},A{r}))')
    cu.cell(r, 5, f'=IF(A{r}="","",SUMIFS({OM},{OC},A{r}))')
    cu.cell(r, 6, f'=IF(A{r}="","",D{r}-E{r})')
    cu.cell(r, 7, f'=IF(A{r}="","",COUNTIFS({OC},A{r},{OO},"待出貨"))')
    cu.cell(r, 8, f'=IF(A{r}="","",IF(AND(B{r}=0,E{r}=0),"無有效訂單",IF(F{r}>0,"待收款",IF(F{r}<0,"溢收待退",IF(G{r}>0,"已付款・待出貨","完成")))))')
    for col in range(1, 9): cu.cell(r, col).border = BORDER; cu.cell(r, col).font = font(J)
    for col in (4, 5, 6): cu.cell(r, col).number_format = "#,##0"
cu.conditional_formatting.add(f"H5:H{4+NC}", FormulaRule(formula=['H5="待收款"'], fill=RED_FILL))
cu.conditional_formatting.add(f"H5:H{4+NC}", FormulaRule(formula=['H5="溢收待退"'], fill=AMBER_FILL))
cu.conditional_formatting.add(f"H5:H{4+NC}", FormulaRule(formula=['H5="已付款・待出貨"'], fill=BLUE_FILL))
cu.conditional_formatting.add(f"H5:H{4+NC}", FormulaRule(formula=['H5="完成"'], fill=GREEN_FILL))
widths(cu, {"A": 14, "B": 10, "C": 10, "D": 11, "E": 11, "F": 11, "G": 11, "H": 16}); cu.freeze_panes = "B5"; landscape(cu)

db = wb.create_sheet("統計總覽")
title(db, "統計總覽", "不含已取消的訂單。B3 輸入年份可看每月營收。", cjk=J)
db["A3"] = "年份"; db["B3"] = 2026; db["B3"].fill = INPUT_FILL; db["B3"].border = BORDER; db["A3"].font = font(J, bold=True)
NR = f"{O}!$N$5:$N${4+NO}"
kp = [("商品營收（小計合計）", f'=SUMIFS({OH},{OO},"<>取消")'),
      ("運費收入", f'=SUMIFS({OI},{OO},"<>取消")'),
      ("折扣", f'=SUMIFS({OJ},{OO},"<>取消")'),
      ("應收總額", f"=SUM({OK})"),
      ("商品成本", f"=SUMPRODUCT(商品清單!$F$5:$F${4+NP},商品清單!$D$5:$D${4+NP})"),
      ("商品毛利（營收－折扣－成本）", "=B5-B7-B9"),
      ("已收款", f"=SUM({OM})"),
      ("未收款", f'=SUMIFS({NR},{NR},">0")'),
      ("待出貨品項列數", f'=COUNTIF({OO},"待出貨")'),
      ("訂單數（不重複編號）", "=SUMPRODUCT((OA<>\"\")*(OO<>\"取消\")/(COUNTIFS(OA,OA&\"\",OO,\"<>取消\")+(OA=\"\")+(OO=\"取消\")))".replace("OA", f"{O}!$A$5:$A${4+NO}").replace("OO", OO))]
for i, (lab, f) in enumerate(kp):
    r = 5 + i
    a = db.cell(r, 1, lab); a.font = font(J, bold=True); a.fill = GREY_FILL; a.border = BORDER
    b = db.cell(r, 2, f); b.border = BORDER; b.number_format = "#,##0"; b.font = font(J, bold=True, size=12)
db.conditional_formatting.add("B12", FormulaRule(formula=['B12>0'], fill=RED_FILL))
db.conditional_formatting.add("B13", FormulaRule(formula=['B13>0'], fill=BLUE_FILL))
header_row(db, 4, ["取貨方式", "品項列數", "應收金額"], cjk=J, start_col=4)
for i in range(10):
    r = 5 + i
    db.cell(r, 4, f'=IF(設定!A{5+i}="","",設定!A{5+i})')
    db.cell(r, 5, f'=IF(D{r}="","",COUNTIFS({OD},D{r},{OO},"<>取消"))')
    db.cell(r, 6, f'=IF(D{r}="","",SUMIFS({OK},{OD},D{r}))')
    for c in (4, 5, 6): db.cell(r, c).border = BORDER; db.cell(r, c).font = font(J)
    db.cell(r, 6).number_format = "#,##0"
header_row(db, 4, ["付款方式", "應收金額", "已收金額"], cjk=J, start_col=8)
for i in range(10):
    r = 5 + i
    db.cell(r, 8, f'=IF(設定!C{5+i}="","",設定!C{5+i})')
    db.cell(r, 9, f'=IF(H{r}="","",SUMIFS({OK},{OL},H{r}))')
    db.cell(r, 10, f'=IF(H{r}="","",SUMIFS({OM},{OL},H{r}))')
    for c in (8, 9, 10): db.cell(r, c).border = BORDER; db.cell(r, c).font = font(J)
    db.cell(r, 9).number_format = db.cell(r, 10).number_format = "#,##0"
OS = f"{O}!$S$5:$S${4+NO}"
header_row(db, 17, ["月份", "應收金額", "已收金額", "品項列數"], cjk=J)
for m in range(12):
    r = 18 + m
    db.cell(r, 1, f"{m+1} 月")
    db.cell(r, 2, f"=SUMIFS({OK},{OS},$B$3*100+{m+1})")
    db.cell(r, 3, f"=SUMIFS({OM},{OS},$B$3*100+{m+1})")
    db.cell(r, 4, f'=COUNTIFS({OS},$B$3*100+{m+1},{OO},"<>取消")')
    for c in range(1, 5): db.cell(r, c).border = BORDER; db.cell(r, c).font = font(J)
    db.cell(r, 2).number_format = db.cell(r, 3).number_format = "#,##0"
db.cell(30, 1, "合計").font = font(J, bold=True)
for c, L in ((2, "B"), (3, "C"), (4, "D")):
    db.cell(30, c, f"=SUM({L}18:{L}29)").number_format = "#,##0"; db.cell(30, c).font = font(J, bold=True)
for c in range(1, 5): db.cell(30, c).border = BORDER; db.cell(30, c).fill = CORN_FILL
widths(db, {"A": 28, "B": 13, "C": 12, "D": 12, "E": 10, "F": 12, "G": 3, "H": 12, "I": 12, "J": 12}); landscape(db)
wb.move_sheet("統計總覽", offset=-(len(wb.sheetnames) - 2))
wb.save(OUT)
