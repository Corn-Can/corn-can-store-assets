"""Monthly Budget Planner printable PDF (US Letter & A4)."""
import sys
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from _binder_helpers import *

NAME = "Budget Planner"
MINT = HexColor("#DDEFE6")


def foot(c, W, page):
    c.setFont("Helvetica", 7); c.setFillColor(MUTED)
    c.drawRightString(W - M, 16, "Corn_Can  |  %s  |  personal use  |  p. %d" % (NAME, page))


def box(c, x, y, w, h, title=None, lined=0, gap=18, fill=None):
    if fill:
        c.setFillColor(fill); c.roundRect(x, y - h, w, h, 8, stroke=0, fill=1)
    c.setStrokeColor(SAGE); c.setLineWidth(1); c.roundRect(x, y - h, w, h, 8, stroke=1, fill=0)
    yy = y - 6
    if title:
        c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 9.5); c.drawString(x + 10, y - 16, title.upper()); yy = y - 22
    if lined:
        c.setStrokeColor(LINE); c.setLineWidth(0.6)
        while yy - gap > y - h + 4:
            yy -= gap; c.line(x + 10, yy, x + w - 10, yy)


def month_line(c, W, H):
    c.setFillColor(TXT); c.setFont("Helvetica-Bold", 9)
    c.drawString(W - M - 190, H - 84, "MONTH:"); c.setStrokeColor(LINE); c.line(W - M - 150, H - 86, W - M - 90, H - 86)
    c.drawString(W - M - 82, H - 84, "YEAR:"); c.line(W - M - 50, H - 86, W - M, H - 86)


def p_cover(c, W, H, page):
    c.setFillColor(DARK); c.rect(0, 0, W, H, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(0, H * 0.42, W, 10, stroke=0, fill=1)
    # simple coin stack + bar illustration
    cx, cy = W / 2, H * 0.62
    for i, hgt in enumerate((50, 85, 120, 160)):
        c.setFillColor(CORN if i == 3 else HexColor("#84A98C")); c.roundRect(cx - 110 + i * 58, cy - 60, 40, hgt, 6, stroke=0, fill=1)
    c.setStrokeColor(white); c.setLineWidth(2); c.line(cx - 130, cy - 62, cx + 130, cy - 62)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 40); c.drawCentredString(W / 2, H * 0.34, "Budget Planner")
    c.setFillColor(CORN); c.setFont("Helvetica", 12.5)
    c.drawCentredString(W / 2, H * 0.34 - 30, "Monthly budget  ·  Expense tracking  ·  Debt payoff  ·  Savings goals  ·  Monthly review")
    c.setFillColor(white); c.setFont("Helvetica", 12)
    for i, t in enumerate(["Name:", "Started:"]):
        y = H * 0.21 - i * 26
        c.drawString(W / 2 - 150, y, t); c.setStrokeColor(CORN); c.setLineWidth(1); c.line(W / 2 - 60, y - 2, W / 2 + 150, y - 2)
    c.setFont("Helvetica", 8); c.setFillColor(HexColor("#B8C2C8"))
    c.drawCentredString(W / 2, 30, "Corn_Can  |  undated  |  print the monthly pages again every month")


def p_howto(c, W, H, page):
    header(c, W, H, "How to Use This Budget Planner", "Undated - start any month, print the monthly pages as often as you need.")
    steps = [("1. Set your goals (once)", "Write your money goals on Financial Goals and fill in Year at a Glance as each month ends, so you can see the whole year on one page."),
             ("2. Plan the month", "At the start of each month, fill in Monthly Budget: list expected income, then give every dollar a job - bills, everyday spending, savings and debt payments. Aim for 'Left to budget' = 0."),
             ("3. Track as you go", "Write every purchase in the Expense Tracker (or the Weekly Spending page if you prefer a week view). Add up each category at the end of the month."),
             ("4. Compare", "Copy the category totals into Budget vs Actual to see where you over- or under-spent."),
             ("5. Pay down debt & save", "Use the Debt Payoff Tracker for each balance (color a box every time you pay a chunk off) and the Savings Goals page for up to 3 goals."),
             ("6. Review", "Finish each month with the Monthly Review: wins, lessons and one change for next month. Copy the totals to Year at a Glance."),
             ("Printing", "US Letter and A4 files are included. Print at 100% / 'actual size'. The monthly set is pages 5-9 and 12 - print a fresh copy each month. Print the other pages once (or as needed).")]
    y = H - 100
    for t, d in steps:
        c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 11); c.drawString(M, y, t)
        y = wrap_draw(c, M, y - 16, d, 10, W - 2 * M) - 12
    label(c, M, y - 4, "Pages in this planner", 200)
    pages = ["1. Cover", "2. How to Use", "3. Financial Goals", "4. Year at a Glance", "5. Monthly Budget", "6. Bill Payment Checklist",
             "7. Expense Tracker", "8. Weekly Spending", "9. Budget vs Actual", "10. Debt Payoff Tracker", "11. Savings Goals",
             "12. Monthly Review", "13. Notes"]
    checklist(c, M, y - 24, W - 2 * M, pages, cols=2, lh=17)
    c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 8.5)
    c.drawString(M, 40, "This planner is an organizing tool, not financial advice.")
    foot(c, W, page)


def p_goals(c, W, H, page):
    header(c, W, H, "Financial Goals", "Big picture first. Revisit this page every few months.")
    bw = (W - 2 * M - 16) / 2
    y = H - 86
    box(c, M, y, W - 2 * M, 70, "Why I'm budgeting", lined=1, gap=17)
    y -= 84
    terms = [("Short-term (this month - 6 months)", 5), ("Medium-term (6 months - 2 years)", 5), ("Long-term (2+ years)", 4)]
    for t, n in terms:
        h = 20 + 18 + n * 22
        table_top = y
        box(c, M, y, W - 2 * M, h, t)
        cols = scale([230, 80, 80, 80], W - 2 * M + 2 * M - 20)
        xx = M + 10
        c.setFont("Helvetica-Bold", 7.5); c.setFillColor(MUTED)
        for cw, hd in zip(cols, ["GOAL", "AMOUNT", "BY WHEN", "DONE"]):
            c.drawString(xx + 2, y - 34, hd); xx += cw
        c.setStrokeColor(LINE); c.setLineWidth(0.6)
        for i in range(n):
            ly = y - 38 - (i + 1) * 22
            c.line(M + 10, ly, W - M - 10, ly)
            c.setStrokeColor(SAGE); c.rect(W - M - 30, ly + 5, 9, 9, stroke=1, fill=0); c.setStrokeColor(LINE)
        y -= h + 12
    box(c, M, y, bw, y - 40, "Money habits to start", lined=1)
    box(c, M + bw + 16, y, bw, y - 40, "Money habits to stop", lined=1)
    foot(c, W, page)


def p_year(c, W, H, page):
    header(c, W, H, "Year at a Glance", "Fill in one row when each month ends.  Year: ________")
    heads = ["Month", "Income", "Expenses", "Saved", "Debt paid", "Net (in - out)", "Notes"]
    colw = scale([70, 70, 70, 65, 65, 75, 120], W)
    months = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December", "TOTAL"]
    yb = table(c, M, H - 90, colw, heads, 13, rh=(H - 90 - 18 - 240) / 13, first=months)
    c.setFillColor(CREAM); c.rect(M, yb, sum(colw), (H - 90 - 18 - 240) / 13, stroke=0, fill=0)
    bw = (W - 2 * M - 16) / 2
    box(c, M, yb - 16, bw, 200, "Biggest wins this year", lined=1)
    box(c, M + bw + 16, yb - 16, bw, 200, "Next year I want to...", lined=1)
    foot(c, W, page)


def money_table(c, x, ytop, w, title, rows, heads=("ITEM", "BUDGET", "ACTUAL"), first=None, rh=17):
    c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 9.5); c.drawString(x, ytop, title.upper())
    colw = [w * 0.52, w * 0.24, w * 0.24]
    y = table(c, x, ytop - 6, colw, list(heads), rows, rh=rh, first=first)
    c.setFillColor(MINT); c.rect(x, y - rh, w, rh, stroke=0, fill=1)
    c.setStrokeColor(LINE); c.rect(x, y - rh, w, rh, stroke=1, fill=0)
    c.line(x + colw[0], y - rh, x + colw[0], y); c.line(x + colw[0] + colw[1], y - rh, x + colw[0] + colw[1], y)
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 8.5); c.drawString(x + 5, y - rh + 5.5, "TOTAL")
    return y - rh


def p_month(c, W, H, page):
    header(c, W, H, "Monthly Budget", "Give every dollar a job before the month starts.")
    month_line(c, W, H)
    cw = (W - 2 * M - 18) / 2
    top = H - 108
    avail = top - 150
    rh = min(17.5, avail / 26)
    y1 = money_table(c, M, top, cw, "Income", 4, ("SOURCE", "EXPECTED", "ACTUAL"), ["Paycheck 1", "Paycheck 2", "Side income", ""], rh=rh)
    y1 = money_table(c, M, y1 - 18, cw, "Fixed bills", 10, first=["Rent / mortgage", "Electricity", "Water / trash", "Internet", "Phone",
                                                                 "Insurance", "Car payment", "Subscriptions", "", ""], rh=rh)
    y1 = money_table(c, M, y1 - 18, cw, "Savings & debt", 5, first=["Emergency fund", "Sinking funds", "Retirement", "Extra debt payment", ""], rh=rh)
    y2 = money_table(c, M + cw + 18, top, cw, "Everyday spending", 10, first=["Groceries", "Dining out", "Gas / transit", "Household",
                                                                              "Personal care", "Kids", "Pets", "Health", "Fun", "Gifts"], rh=rh)
    y2 = money_table(c, M + cw + 18, y2 - 18, cw, "Other / irregular", 5, first=["Clothing", "Car maintenance", "", "", ""], rh=rh)
    # summary
    ys = min(y1, y2) - 18
    sw = W - 2 * M
    c.setFillColor(CREAM); c.roundRect(M, ys - 96, sw, 96, 8, stroke=0, fill=1)
    c.setStrokeColor(SAGE); c.roundRect(M, ys - 96, sw, 96, 8, stroke=1, fill=0)
    c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 9.5); c.drawString(M + 10, ys - 16, "SUMMARY")
    items = ["Total income", "- Fixed bills", "- Everyday spending", "- Other", "- Savings & debt", "= Left to budget"]
    for i, t in enumerate(items):
        col, row = i % 3, i // 3
        xx = M + 10 + col * (sw - 20) / 3; yy = ys - 40 - row * 28
        c.setFillColor(TXT); c.setFont("Helvetica-Bold" if t.startswith("=") else "Helvetica", 9.5); c.drawString(xx, yy, t)
        c.setStrokeColor(LINE); c.line(xx + 98, yy - 2, xx + (sw - 20) / 3 - 14, yy - 2)
    foot(c, W, page)


def p_bills(c, W, H, page):
    header(c, W, H, "Bill Payment Checklist", "List every bill once, then tick it off when it's paid.")
    month_line(c, W, H)
    heads = ["Bill", "Due date", "Amount", "Autopay?", "Paid on", "Paid", "Notes"]
    colw = scale([150, 55, 65, 55, 60, 35, 120], W)
    n = int((H - 108 - 18 - 60) / 21)
    table(c, M, H - 100, colw, heads, n, rh=21)
    # tick boxes
    x = M + sum(colw[:5]) + colw[5] / 2 - 4.5
    c.setStrokeColor(SAGE)
    for i in range(n):
        c.rect(x, H - 118 - (i + 1) * 21 + 6, 9, 9, stroke=1, fill=0)
    yb = H - 118 - n * 21
    c.setFillColor(TXT); c.setFont("Helvetica-Bold", 9.5)
    c.drawString(M, yb - 24, "Total bills this month: ____________        Paid so far: ____________        Still to pay: ____________")
    foot(c, W, page)


def p_expenses(c, W, H, page):
    header(c, W, H, "Expense Tracker", "Write down every purchase - small ones add up.")
    month_line(c, W, H)
    heads = ["Date", "Description", "Category", "Paid with", "Amount"]
    colw = scale([55, 210, 100, 80, 70], W)
    n = int((H - 108 - 18 - 50) / 20)
    yb = table(c, M, H - 100, colw, heads, n, rh=20)
    c.setFillColor(TXT); c.setFont("Helvetica-Bold", 9.5)
    c.drawRightString(W - M, yb - 22, "Page total: ______________")
    foot(c, W, page)


def p_weekly(c, W, H, page):
    header(c, W, H, "Weekly Spending", "One box per week. Set a weekly limit for flexible spending and track against it.")
    month_line(c, W, H)
    cw = (W - 2 * M - 16) / 2
    top = H - 100
    bh = (top - 40 - 2 * 14) / 3
    labels = ["Week 1", "Week 2", "Week 3", "Week 4", "Week 5", "Month total"]
    for i, t in enumerate(labels):
        col, row = i % 2, i // 2
        x = M + col * (cw + 16); y = top - row * (bh + 14)
        box(c, x, y, cw, bh, t)
        if t == "Month total":
            fields(c, x + 10, y - 40, cw - 20, ["Weekly limit x weeks:", "Total spent:", "Over / under:", "Biggest category:", "What helped:"], lh=(bh - 50) / 5)
            continue
        c.setFillColor(TXT); c.setFont("Helvetica", 8.5)
        c.drawString(x + 10, y - 34, "Dates: ________   Limit: ________")
        rr = int((bh - 70) / 16)
        c.setStrokeColor(LINE); c.setLineWidth(0.6)
        for k in range(rr):
            ly = y - 44 - (k + 1) * 16
            c.line(x + 10, ly, x + cw - 10, ly)
        c.line(x + cw - 70, y - 44, x + cw - 70, y - 44 - rr * 16)
        c.setFont("Helvetica-Bold", 8.5); c.drawString(x + 10, y - bh + 10, "Spent: ________   Left: ________")
    foot(c, W, page)


def p_bva(c, W, H, page):
    header(c, W, H, "Budget vs Actual", "Copy your category totals here at month end. Difference = budget - actual.")
    month_line(c, W, H)
    heads = ["Category", "Budget", "Actual", "Difference", "Over?", "Notes"]
    colw = scale([150, 70, 70, 70, 45, 140], W)
    cats = ["Housing", "Utilities", "Groceries", "Dining out", "Transportation", "Insurance", "Health", "Personal care",
            "Household", "Kids", "Pets", "Subscriptions", "Fun & entertainment", "Gifts & giving", "Clothing", "Savings",
            "Debt payments", "Miscellaneous", "", "", ""]
    n = len(cats) + 1
    rh = min(22, (H - 108 - 18 - 190) / n)
    yb = table(c, M, H - 100, colw, heads, n, rh=rh, first=cats + ["TOTAL"])
    bw = (W - 2 * M - 16) / 2
    box(c, M, yb - 14, bw, yb - 54, "Where I overspent - and why", lined=1)
    box(c, M + bw + 16, yb - 14, bw, yb - 54, "Adjust next month's budget", lined=1)
    foot(c, W, page)


def p_debt(c, W, H, page):
    header(c, W, H, "Debt Payoff Tracker", "One block per debt. Color a box each time you pay off the amount shown.")
    blocks = 3
    top = H - 90
    bh = (top - 40 - (blocks - 1) * 12) / blocks
    for b in range(blocks):
        y = top - b * (bh + 12)
        box(c, M, y, W - 2 * M, bh)
        fields(c, M + 12, y - 20, W - 2 * M - 24, [("Debt:", "Starting balance:", "Interest rate:"), ("Minimum payment:", "Due day:", "Target payoff date:")], lh=20)
        c.setFillColor(TXT); c.setFont("Helvetica", 8.5)
        c.drawString(M + 12, y - 70, "Each box = $ ________")
        cols, rows = 25, max(2, int((bh - 128) / 17))
        s = min((W - 2 * M - 24) / cols, 17)
        for r_ in range(rows):
            for k in range(cols):
                c.setStrokeColor(SAGE); c.setLineWidth(0.7)
                c.rect(M + 12 + k * s, y - 82 - (r_ + 1) * s, s - 3, s - 3, stroke=1, fill=0)
        yy = y - 82 - rows * s - 18
        c.setFillColor(TXT); c.setFont("Helvetica", 8.5)
        c.drawString(M + 12, yy, "Payments:  ______  ______  ______  ______  ______  ______  ______  ______  ______  ______")
    foot(c, W, page)


def p_savings(c, W, H, page):
    header(c, W, H, "Savings Goals", "Up to 3 goals. Shade the bar as you save; log each deposit.")
    blocks = 3
    top = H - 90
    bh = (top - 40 - (blocks - 1) * 12) / blocks
    for b in range(blocks):
        y = top - b * (bh + 12)
        box(c, M, y, W - 2 * M, bh)
        fields(c, M + 12, y - 20, W - 2 * M - 24, [("Saving for:", "Goal amount:", "By:"), ("Per month needed:", "Started:")], lh=20)
        bx, by, bw = M + 12, y - 74, W - 2 * M - 24
        c.setStrokeColor(SAGE); c.setLineWidth(1); c.roundRect(bx, by - 18, bw, 18, 6, stroke=1, fill=0)
        c.setFont("Helvetica", 7); c.setFillColor(MUTED)
        for k in range(11):
            xx = bx + bw * k / 10
            if 0 < k < 10:
                c.setStrokeColor(LINE); c.line(xx, by - 18, xx, by)
            c.drawCentredString(xx, by - 28, "%d%%" % (k * 10))
        colw = [(bw) / 4] * 4
        rows = max(2, int((bh - 128) / 16))
        table(c, bx, by - 38, colw, ["Date", "Deposit", "Total saved", "Still to go"], rows, rh=16)
    foot(c, W, page)


def p_review(c, W, H, page):
    header(c, W, H, "Monthly Review", "Ten minutes at month end. Be honest, not harsh.")
    month_line(c, W, H)
    y = H - 104
    sw = W - 2 * M
    c.setFillColor(CREAM); c.roundRect(M, y - 74, sw, 74, 8, stroke=0, fill=1)
    c.setStrokeColor(SAGE); c.roundRect(M, y - 74, sw, 74, 8, stroke=1, fill=0)
    fields(c, M + 12, y - 22, sw - 24, [("Total income:", "Total spent:", "Saved:"), ("Debt paid:", "Net worth change:", "No-spend days:")], lh=26)
    y -= 88
    bw = (sw - 16) / 2
    hh = (y - 40 - 3 * 12) / 3
    labels = [("Wins this month", "What didn't go to plan"), ("Unexpected expenses", "Spending I'm glad about"), ("One change for next month", "Upcoming expenses to plan for")]
    for i, (a, b) in enumerate(labels):
        yy = y - i * (hh + 12)
        box(c, M, yy, bw, hh, a, lined=1)
        box(c, M + bw + 16, yy, bw, hh, b, lined=1)
    c.setFillColor(TXT); c.setFont("Helvetica-Bold", 9)
    foot(c, W, page)


def p_notes(c, W, H, page):
    header(c, W, H, "Notes", "Ideas, account details to look up, questions for your bank...")
    lines(c, H - 100, W, bottom=40, gap=22)
    foot(c, W, page)


def build(path, size):
    W, H = size
    c = canvas.Canvas(path, pagesize=size)
    c.setTitle("Budget Planner - Corn_Can"); c.setAuthor("Corn_Can")
    pages = [p_cover, p_howto, p_goals, p_year, p_month, p_bills, p_expenses, p_weekly, p_bva, p_debt, p_savings, p_review, p_notes]
    for i, fn in enumerate(pages):
        fn(c, W, H, i + 1); c.showPage()
    c.save()


out = sys.argv[1]
build(out + "/budget-planner-printable-letter.pdf", letter)
build(out + "/budget-planner-printable-a4.pdf", A4)
print("ok")
