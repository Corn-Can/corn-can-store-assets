"""Kakeibo Budget Journal printable PDF (US Letter & A4)."""
import sys
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from _binder_helpers import *

NAME = "Kakeibo Budget Journal"
PILL = [("NEEDS", "Rent, groceries, bills, transport", HexColor("#DCEBFA")),
        ("WANTS", "Eating out, shopping, treats", HexColor("#FDE2E4")),
        ("CULTURE", "Books, classes, museums, music", HexColor("#E2F0CB")),
        ("UNEXPECTED", "Repairs, gifts, one-off costs", HexColor("#FFE8B3"))]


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


def month_line(c, W, H, week=False):
    c.setFillColor(TXT); c.setFont("Helvetica-Bold", 9)
    if week:
        c.drawString(W - M - 250, H - 84, "WEEK OF:"); c.setStrokeColor(LINE); c.line(W - M - 200, H - 86, W - M - 120, H - 86)
        c.drawString(W - M - 110, H - 84, "MONTH:"); c.line(W - M - 70, H - 86, W - M, H - 86)
    else:
        c.drawString(W - M - 190, H - 84, "MONTH:"); c.setStrokeColor(LINE); c.line(W - M - 150, H - 86, W - M - 90, H - 86)
        c.drawString(W - M - 82, H - 84, "YEAR:"); c.line(W - M - 50, H - 86, W - M, H - 86)


def p_cover(c, W, H, page):
    c.setFillColor(DARK); c.rect(0, 0, W, H, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(0, H * 0.42, W, 10, stroke=0, fill=1)
    # four pillar blocks illustration
    bw, gap = 70, 18
    x0 = W / 2 - (4 * bw + 3 * gap) / 2
    for i, (n, _, col) in enumerate(PILL):
        hgt = (150, 95, 70, 55)[i]
        c.setFillColor(col); c.roundRect(x0 + i * (bw + gap), H * 0.52, bw, hgt, 8, stroke=0, fill=1)
        c.setFillColor(white); c.setFont("Helvetica-Bold", 8.5)
        c.drawCentredString(x0 + i * (bw + gap) + bw / 2, H * 0.52 - 14, n)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 40); c.drawCentredString(W / 2, H * 0.34, "Kakeibo Budget Journal")
    c.setFillColor(CORN); c.setFont("Helvetica", 12.5)
    c.drawCentredString(W / 2, H * 0.34 - 30, "Mindful budgeting by hand  ·  4 spending pillars  ·  Monthly reflection")
    c.setFillColor(white); c.setFont("Helvetica", 12)
    for i, t in enumerate(["Name:", "Started:"]):
        y = H * 0.21 - i * 26
        c.drawString(W / 2 - 150, y, t); c.setStrokeColor(CORN); c.setLineWidth(1); c.line(W / 2 - 60, y - 2, W / 2 + 150, y - 2)
    c.setFont("Helvetica", 8); c.setFillColor(HexColor("#B8C2C8"))
    c.drawCentredString(W / 2, 30, "Corn_Can  |  undated  |  print the monthly and weekly pages again every month")


def p_howto(c, W, H, page):
    header(c, W, H, "How Kakeibo Works", "A Japanese household-ledger method: write it down, sort it, reflect on it.")
    y = H - 96
    txt = ("Kakeibo (roughly 'household account book') asks you to record spending by hand and to pause at the start and end "
           "of every month. Writing each purchase down makes spending visible - there is no app doing it for you.")
    y = wrap_draw(c, M, y, txt, 10, W - 2 * M) - 8
    label(c, M, y, "The 4 spending pillars", 200); y -= 14
    bw = (W - 2 * M - 30) / 4
    for i, (n, d, col) in enumerate(PILL):
        x = M + i * (bw + 10)
        c.setFillColor(col); c.roundRect(x, y - 56, bw, 56, 8, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 10.5); c.drawString(x + 8, y - 18, n)
        wrap_draw(c, x + 8, y - 32, d, 8, bw - 14, lead=10)
    y -= 76
    label(c, M, y, "The 4 questions", 200); y -= 18
    for q in ["1. How much money do you have available?", "2. How much would you like to save?",
              "3. How much are you actually spending?", "4. How can you improve?"]:
        c.setFillColor(TXT); c.setFont("Helvetica-Bold", 10); c.drawString(M + 8, y, q); y -= 15
    y -= 6
    steps = [("Start of month", "Fill in Monthly Start: income, fixed costs, a savings goal, and a spending budget for each pillar."),
             ("Every day", "Write each purchase on a Weekly Log page in the column of its pillar. Total the columns on Sunday."),
             ("End of month", "Copy the 4-5 weekly totals into Month-End Reflection, compare with your budget and answer the 4 questions."),
             ("Wants on hold", "Before a non-essential purchase, add it to the Wish List and wait 30 days."),
             ("Printing", "US Letter and A4 files are included. Print at 100% / 'actual size'. Each month print: Monthly Start (1), Weekly Log (5), Month-End Reflection (1).")]
    for t, d in steps:
        c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 10.5); c.drawString(M, y, t)
        y = wrap_draw(c, M + 110, y, d, 9.5, W - 2 * M - 110, lead=13) - 7
    label(c, M, y - 4, "Pages in this journal", 200)
    pages = ["1. Cover", "2. How Kakeibo Works", "3. Year at a Glance", "4. Monthly Start", "5. Weekly Log",
             "6. Month-End Reflection", "7. Wish List (30-Day Pause)", "8. Savings Goal Tracker", "9. Notes"]
    checklist(c, M, y - 22, W - 2 * M, pages, cols=3, lh=16)
    c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 8.5)
    c.drawString(M, 34, "This journal is an organizing tool, not financial advice.")
    foot(c, W, page)


def p_year(c, W, H, page):
    header(c, W, H, "Year at a Glance", "Copy each month's totals here when you finish the Month-End Reflection.")
    c.setFillColor(TXT); c.setFont("Helvetica-Bold", 9); c.drawString(W - M - 100, H - 84, "YEAR:")
    c.setStrokeColor(LINE); c.line(W - M - 66, H - 86, W - M, H - 86)
    heads = ["Month", "Income", "Fixed", "Savings goal", "Needs", "Wants", "Culture", "Unexp.", "Saved"]
    colw = scale([60, 55, 55, 60, 50, 50, 50, 50, 55], W)
    months = ["Month 1", "Month 2", "Month 3", "Month 4", "Month 5", "Month 6", "Month 7", "Month 8", "Month 9",
              "Month 10", "Month 11", "Month 12", "TOTAL"]
    y = table(c, M, H - 104, colw, heads, 13, rh=34, first=months)
    box(c, M, y - 18, W - 2 * M, y - 18 - 46, "My biggest money lesson this year", lined=1, gap=20)
    foot(c, W, page)


def p_start(c, W, H, page):
    header(c, W, H, "Monthly Start", "Questions 1 & 2: what do I have, and what do I want to save?")
    month_line(c, W, H)
    half = (W - 2 * M - 16) / 2
    y = H - 104
    label(c, M, y, "Income", half); label(c, M + half + 16, y, "Fixed expenses", half)
    yl = table(c, M, y - 10, scale([150, 70], half + 2 * M)[:2] if False else [half * 0.65, half * 0.35], ["Source", "Amount"], 7, rh=20)
    yr = table(c, M + half + 16, y - 10, [half * 0.65, half * 0.35], ["Bill / fixed cost", "Amount"], 7, rh=20)
    y = min(yl, yr) - 20
    c.setFillColor(CREAM); c.roundRect(M, y - 112, W - 2 * M, 112, 8, stroke=0, fill=1)
    rows = [("A", "Total income"), ("B", "Total fixed expenses"), ("C", "Available  (A - B)"),
            ("D", "Savings goal this month"), ("E", "Spending budget  (C - D)")]
    yy = y - 20
    for k, t in rows:
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 10); c.drawString(M + 14, yy, k)
        c.setFont("Helvetica", 10); c.drawString(M + 36, yy, t)
        c.setStrokeColor(LINE); c.line(W - M - 160, yy - 2, W - M - 14, yy - 2); yy -= 20
    y -= 132
    label(c, M, y, "Split the spending budget (E) across the 4 pillars", 330); y -= 12
    bw = (W - 2 * M - 30) / 4
    for i, (n, d, col) in enumerate(PILL):
        x = M + i * (bw + 10)
        c.setFillColor(col); c.roundRect(x, y - 70, bw, 70, 8, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 10); c.drawString(x + 8, y - 18, n)
        c.setFont("Helvetica", 8); c.drawString(x + 8, y - 32, "Budget:")
        c.setStrokeColor(DARK); c.setLineWidth(0.6); c.line(x + 8, y - 56, x + bw - 10, y - 56)
    y -= 90
    box(c, M, y, W - 2 * M, y - 40, "My promise to myself this month", lined=1, gap=20)
    foot(c, W, page)


def p_week(c, W, H, page):
    header(c, W, H, "Weekly Log", "Question 3: write every purchase in the column of its pillar.")
    month_line(c, W, H, week=True)
    colw = scale([48, 160, 55, 55, 55, 60], W)
    heads = ["Date", "What I bought", "Needs", "Wants", "Culture", "Unexpected"]
    ytop = H - 104
    x = M
    # tint pillar columns
    xs = M + colw[0] + colw[1]
    y = table(c, M, ytop, colw, heads, 24, rh=20)
    for i, (_, _, col) in enumerate(PILL):
        c.setFillColor(col); c.rect(xs, y - 24, colw[2 + i], 24, stroke=0, fill=1); xs += colw[2 + i]
    c.setStrokeColor(LINE); c.rect(M, y - 24, sum(colw), 24, stroke=1, fill=0)
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 9.5); c.drawString(M + 6, y - 16, "WEEK TOTAL")
    xx = M + colw[0] + colw[1]
    for cw in colw[2:]:
        c.line(xx, y, xx, y - 24); xx += cw
    y -= 44
    c.setFillColor(TXT); c.setFont("Helvetica-Bold", 9.5)
    c.drawString(M, y, "Week total (all 4):"); c.setStrokeColor(LINE); c.line(M + 100, y - 2, M + 200, y - 2)
    c.drawString(M + 220, y, "Left in budget:"); c.line(M + 300, y - 2, M + 400, y - 2)
    y -= 16
    box(c, M, y, W - 2 * M, y - 40, "This week I noticed...", lined=1, gap=18)
    foot(c, W, page)


def p_reflect(c, W, H, page):
    header(c, W, H, "Month-End Reflection", "Questions 3 & 4: what did I spend, and how can I improve?")
    month_line(c, W, H)
    colw = scale([90, 55, 55, 55, 55, 55, 60, 60], W)
    heads = ["Pillar", "Week 1", "Week 2", "Week 3", "Week 4", "Week 5", "Budget", "+/-"]
    names = [p[0].title() for p in PILL] + ["TOTAL"]
    y = table(c, M, H - 104, colw, heads, 5, rh=24, first=names)
    y -= 18
    c.setFillColor(CREAM); c.roundRect(M, y - 70, W - 2 * M, 70, 8, stroke=0, fill=1)
    yy = y - 20
    for a, b in [("Savings goal (D):", "Actually saved:"), ("Income received:", "Total spent incl. fixed:")]:
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 9.5)
        c.drawString(M + 14, yy, a); c.setStrokeColor(LINE); c.line(M + 130, yy - 2, M + 240, yy - 2)
        c.drawString(M + 270, yy, b); c.line(M + 400, yy - 2, W - M - 14, yy - 2); yy -= 24
    c.setFont("Helvetica", 9); c.drawString(M + 14, yy + 2, "Goal met?   [  ] Yes    [  ] Almost    [  ] Not this month")
    y -= 86
    bw = (W - 2 * M - 12) / 2
    bh = (y - 50) / 2 - 8
    qs = ["Where did my money go that surprised me?", "Which purchase am I happiest about?",
          "Which purchase could I have skipped?", "How can I improve next month? (one change)"]
    for i, q in enumerate(qs):
        x = M + (i % 2) * (bw + 12); yt = y - (i // 2) * (bh + 12)
        box(c, x, yt, bw, bh, q, lined=1, gap=18)
    foot(c, W, page)


def p_wish(c, W, H, page):
    header(c, W, H, "Wish List - 30-Day Pause", "Add a want here instead of buying it today. Decide after 30 days.")
    colw = scale([150, 55, 60, 60, 60, 70], W)
    y = table(c, M, H - 90, colw, ["Item", "Price", "Date added", "Decide on", "Pillar", "Still want it? Y/N"], 26, rh=22)
    c.setFillColor(TXT); c.setFont("Helvetica-Bold", 9.5)
    c.drawString(M, y - 22, "Money not spent by skipping items this month:"); c.setStrokeColor(LINE); c.line(M + 245, y - 24, M + 360, y - 24)
    foot(c, W, page)


def p_save(c, W, H, page):
    header(c, W, H, "Savings Goal Tracker", "Color one box each time you set money aside.")
    half = (W - 2 * M - 16) / 2
    for k in range(2):
        x = M + k * (half + 16); y = H - 92
        c.setFillColor(TXT); c.setFont("Helvetica-Bold", 9.5)
        for t in ["Goal:", "Target amount:", "Each box =", "Target date:"]:
            c.drawString(x, y, t); c.setStrokeColor(LINE); c.line(x + 85, y - 2, x + half, y - 2); y -= 20
        n = 10; s = half / n
        y -= 6
        for r in range(10):
            for cc in range(n):
                c.setStrokeColor(SAGE); c.setLineWidth(0.8)
                c.roundRect(x + cc * s + 2, y - (r + 1) * s + 2, s - 4, s - 4, 3, stroke=1, fill=0)
                c.setFillColor(MUTED); c.setFont("Helvetica", 6)
                c.drawCentredString(x + cc * s + s / 2, y - (r + 1) * s + s / 2 - 2, str(r * n + cc + 1))
        y -= 10 * s + 16
        box(c, x, y, half, y - 40, "Why this goal matters", lined=1, gap=18)
    foot(c, W, page)


def p_notes(c, W, H, page):
    header(c, W, H, "Notes", "Ideas, money lessons, prices to remember.")
    lines(c, H - 96, W, bottom=40, gap=22)
    foot(c, W, page)


def build(path, size):
    W, H = size
    c = canvas.Canvas(path, pagesize=size)
    c.setTitle(NAME); c.setAuthor("Corn_Can")
    for i, f in enumerate([p_cover, p_howto, p_year, p_start, p_week, p_reflect, p_wish, p_save, p_notes], 1):
        f(c, W, H, i); c.showPage()
    c.save()


out = sys.argv[1]
build(out + "-letter.pdf", letter)
build(out + "-a4.pdf", A4)
print("ok")
