"""Kids chore chart & reward printable PDF (Letter & A4, Sunday- or Monday-start)."""
import sys
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.colors import HexColor, white

OUT = sys.argv[1]
DARK = HexColor("#2F3E46"); CORN = HexColor("#F2C14E"); CREAM = HexColor("#FFF6DD")
LINE = HexColor("#C9CED6"); MUTED = HexColor("#6B7280"); SAGE = HexColor("#52796F"); LIGHT = HexColor("#F3F4F6")
M = 36


def header(c, W, H, t, sub=None):
    c.setFillColor(DARK); c.rect(0, H - 70, W, 70, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(M, H - 70, 8, 70, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 24); c.drawString(M + 20, H - 45, t)
    if sub:
        c.setFillColor(CORN); c.setFont("Helvetica", 11); c.drawRightString(W - M, H - 43, sub)


def footer(c, W):
    c.setFont("Helvetica", 7); c.setFillColor(MUTED)
    c.drawRightString(W - M, 18, "Corn_Can  |  Kids Chore Chart & Reward Printables  |  personal use")


def field(c, x, y, label, w):
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawString(x, y, label)
    lw = c.stringWidth(label, "Helvetica-Bold", 11) + 6
    c.setStrokeColor(LINE); c.setLineWidth(0.8); c.line(x + lw, y - 2, w, y - 2)


def star(c, cx, cy, r, fill=None):
    import math
    p = c.beginPath()
    for i in range(10):
        a = math.pi / 2 + i * math.pi / 5
        rr = r if i % 2 == 0 else r * 0.45
        x, y = cx + rr * math.cos(a), cy + rr * math.sin(a)
        (p.moveTo if i == 0 else p.lineTo)(x, y)
    p.close()
    c.setStrokeColor(CORN); c.setLineWidth(1.4)
    if fill:
        c.setFillColor(fill); c.drawPath(p, stroke=1, fill=1)
    else:
        c.drawPath(p, stroke=1, fill=0)


def table(c, x, ytop, colw, rowh, nrows, heads, first_col_label, check=True, shade=True):
    """colw: list of widths; first column = labels."""
    W = sum(colw)
    c.setFillColor(SAGE); c.rect(x, ytop - rowh, W, rowh, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 11)
    cx = x
    for i, w in enumerate(colw):
        lab = first_col_label if i == 0 else heads[i - 1]
        if i == 0:
            c.drawString(cx + 8, ytop - rowh + rowh / 2 - 4, lab)
        else:
            c.drawCentredString(cx + w / 2, ytop - rowh + rowh / 2 - 4, lab)
        cx += w
    y = ytop - rowh
    for r in range(nrows):
        if shade and r % 2 == 1:
            c.setFillColor(CREAM); c.rect(x, y - rowh, W, rowh, stroke=0, fill=1)
        y -= rowh
    c.setStrokeColor(LINE); c.setLineWidth(0.8)
    yb = ytop - rowh * (nrows + 1)
    c.rect(x, yb, W, rowh * (nrows + 1), stroke=1, fill=0)
    for r in range(1, nrows + 1):
        c.line(x, ytop - rowh * r, x + W, ytop - rowh * r)
    cx = x
    for w in colw[:-1]:
        cx += w; c.line(cx, ytop, cx, yb)
    if check:
        cx = x + colw[0]
        for w in colw[1:]:
            for r in range(nrows):
                cy = ytop - rowh * (r + 1) - rowh / 2
                s = min(rowh * 0.42, 9)
                c.setStrokeColor(LINE); c.roundRect(cx + w / 2 - s, cy - s, 2 * s, 2 * s, 3, stroke=1, fill=0)
            cx += w
    return yb


def days(sunday):
    d = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
    return ["Sun"] + d[:6] if sunday else d


def p_cover(c, W, H, sunday):
    header(c, W, H, "Kids Chore Chart & Rewards", "Printable pack")
    y = H - 120
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 16); c.drawString(M, y, "What's in this pack")
    items = ["1. Weekly Chore Chart – 10 chores x 7 days, stars earned and a weekly reward goal",
             "2. Morning & Evening Routine Chart – daily checklist for two routines",
             "3. Family Chore Chart – who does what, every day of the week",
             "4. Monthly Chore Tracker – 8 chores x 31 days",
             "5. Reward Chart – 30 stars to color in, plus the reward to work toward",
             "6. Allowance & Earnings Tracker – earned, saved, spent and shared",
             "7. Age-Appropriate Chore Ideas – suggestions to fill in your charts"]
    c.setFont("Helvetica", 12); y -= 26
    for it in items:
        c.drawString(M + 8, y, it); y -= 20
    y -= 16
    c.setFont("Helvetica-Bold", 16); c.drawString(M, y, "How to use"); y -= 24
    c.setFont("Helvetica", 12)
    for it in ["Print the pages you need (print at 100% / actual size). Each page is one sheet.",
               "Write your child's chores in the first column, together with them if you can.",
               "Check a box or draw a star when a chore is done. Count the stars at the end of the week.",
               "Agree on the reward ahead of time and write it on the chart.",
               "Tip: slide a page into a sheet protector and use a dry-erase marker to reuse it each week.",
               "This file: %s week start, %s paper." % ("Sunday" if sunday else "Monday", "US Letter" if W > 600 else "A4")]:
        c.drawString(M + 8, y, "•  " + it); y -= 20
    for i in range(5):
        star(c, W / 2 - 120 + i * 60, 150, 20, CORN if i < 3 else None)
    c.setFont("Helvetica", 10); c.setFillColor(MUTED)
    c.drawCentredString(W / 2, 110, "For personal and classroom use. Please don't resell or redistribute the files.")
    footer(c, W)


def p_weekly(c, W, H, sunday):
    header(c, W, H, "Weekly Chore Chart", "Check a box or draw a star")
    y = H - 104
    field(c, M, y, "Name:", W / 2 - 20); field(c, W / 2 + 10, y, "Week of:", W - M)
    cw0 = 170; rest = (W - 2 * M - cw0 - 60) / 7
    yb = table(c, M, y - 22, [cw0] + [rest] * 7 + [60], 38, 10, days(sunday) + ["Stars"], "Chore")
    y = yb - 34
    c.setFillColor(CREAM); c.roundRect(M, y - 110, W - 2 * M, 116, 10, stroke=0, fill=1)
    field(c, M + 16, y - 20, "Stars this week:", M + 220)
    field(c, M + 240, y - 20, "Goal:", W - M - 16)
    field(c, M + 16, y - 56, "My reward:", W - M - 16)
    field(c, M + 16, y - 92, "Great job on:", W - M - 16)
    footer(c, W)


def p_routine(c, W, H, sunday):
    header(c, W, H, "Morning & Evening Routine", "Little steps, every day")
    y = H - 104
    field(c, M, y, "Name:", W / 2 - 20); field(c, W / 2 + 10, y, "Week of:", W - M)
    cw0 = 190; rest = (W - 2 * M - cw0) / 7
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 14); c.drawString(M, y - 34, "Morning")
    yb = table(c, M, y - 44, [cw0] + [rest] * 7, 30, 8, days(sunday), "Step")
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 14); c.drawString(M, yb - 28, "Evening")
    table(c, M, yb - 38, [cw0] + [rest] * 7, 30, 8, days(sunday), "Step")
    c.setFont("Helvetica-Oblique", 9); c.setFillColor(MUTED)
    c.drawString(M, 40, "Ideas: make bed, get dressed, brush teeth, pack bag, set out clothes for tomorrow, put toys away, read for 15 minutes.")
    footer(c, W)


def p_family(c, W, H, sunday):
    header(c, W, H, "Family Chore Chart", "Write a name in each box")
    y = H - 104
    field(c, M, y, "Week of:", W / 2 - 20); field(c, W / 2 + 10, y, "Family:", W - M)
    cw0 = 150; rest = (W - 2 * M - cw0) / 7
    yb = table(c, M, y - 22, [cw0] + [rest] * 7, 42, 12, days(sunday), "Chore", check=False)
    c.setFont("Helvetica-Oblique", 9); c.setFillColor(MUTED)
    c.drawString(M, yb - 18, "Tip: give each family member a color and write names or initials in their color.")
    footer(c, W)


def p_monthly(c, W, H, sunday):
    header(c, W, H, "Monthly Chore Tracker", "One box per day")
    y = H - 104
    field(c, M, y, "Name:", W / 2 - 20); field(c, W / 2 + 10, y, "Month:", W - M)
    cw0 = 110; ncol = 31; rest = (W - 2 * M - cw0) / ncol
    rowh = 34; ytop = y - 22
    Wt = cw0 + rest * ncol
    c.setFillColor(SAGE); c.rect(M, ytop - rowh, Wt, rowh, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 10); c.drawString(M + 6, ytop - rowh / 2 - 4, "Chore")
    c.setFont("Helvetica-Bold", 8)
    for d in range(ncol):
        c.drawCentredString(M + cw0 + rest * d + rest / 2, ytop - rowh / 2 - 3, str(d + 1))
    n = 8
    for r in range(n):
        if r % 2:
            c.setFillColor(CREAM); c.rect(M, ytop - rowh * (r + 2), Wt, rowh, stroke=0, fill=1)
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    c.rect(M, ytop - rowh * (n + 1), Wt, rowh * (n + 1))
    for r in range(1, n + 1):
        c.line(M, ytop - rowh * r, M + Wt, ytop - rowh * r)
    for d in range(ncol + 1):
        c.line(M + cw0 + rest * d, ytop, M + cw0 + rest * d, ytop - rowh * (n + 1))
    yb = ytop - rowh * (n + 1) - 30
    c.setFillColor(CREAM); c.roundRect(M, yb - 120, W - 2 * M, 126, 10, stroke=0, fill=1)
    field(c, M + 16, yb - 20, "Days I did all my chores:", M + 300)
    field(c, M + 16, yb - 56, "Reward for the month:", W - M - 16)
    field(c, M + 16, yb - 92, "Next month I want to work on:", W - M - 16)
    footer(c, W)


def p_reward(c, W, H, sunday):
    header(c, W, H, "Reward Chart", "Color a star for every chore")
    y = H - 104
    field(c, M, y, "Name:", W / 2 - 20); field(c, W / 2 + 10, y, "Started:", W - M)
    cols, rows = 5, 6
    gx = (W - 2 * M) / cols; gy = 72
    top = y - 40
    for r in range(rows):
        for k in range(cols):
            n = r * cols + k + 1
            cx = M + gx * k + gx / 2; cy = top - gy * r - gy / 2
            star(c, cx, cy, 28)
            c.setFillColor(MUTED); c.setFont("Helvetica", 9); c.drawCentredString(cx, cy - 38, str(n))
    yb = top - gy * rows - 30
    c.setFillColor(CREAM); c.roundRect(M, yb - 90, W - 2 * M, 96, 10, stroke=0, fill=1)
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 14)
    c.drawString(M + 16, yb - 24, "When I color all 30 stars, I get:")
    c.setStrokeColor(LINE); c.line(M + 16, yb - 60, W - M - 16, yb - 60)
    footer(c, W)


def p_allowance(c, W, H, sunday):
    header(c, W, H, "Allowance & Earnings Tracker", "Earn  ·  Save  ·  Spend  ·  Share")
    y = H - 104
    field(c, M, y, "Name:", W / 2 - 20); field(c, W / 2 + 10, y, "Savings goal:", W - M)
    heads = ["Chores done", "Earned", "Save", "Spend", "Share", "Total saved"]
    cw0 = 100; rest = (W - 2 * M - cw0) / 6
    table(c, M, y - 22, [cw0] + [rest] * 6, 34, 16, heads, "Week of", check=False)
    footer(c, W)


IDEAS = [("Ages 2–3", ["Put toys in a bin", "Put dirty clothes in hamper", "Wipe up small spills", "Help feed a pet", "Put books on shelf"]),
         ("Ages 4–5", ["Make bed (simple)", "Set the table", "Match socks", "Water plants", "Clear own plate"]),
         ("Ages 6–8", ["Sort laundry", "Empty small trash cans", "Pack school bag", "Sweep a small area", "Help put groceries away"]),
         ("Ages 9–12", ["Load or unload dishwasher", "Vacuum a room", "Fold and put away laundry", "Help make a simple meal", "Take out trash & recycling"]),
         ("Ages 13+", ["Do own laundry", "Clean bathroom sink & mirror", "Cook a simple dinner", "Mow lawn (with supervision)", "Plan a weekly grocery list"])]


def p_ideas(c, W, H, sunday):
    header(c, W, H, "Chore Ideas by Age", "Pick 3–6 to start")
    y = H - 104
    c.setFont("Helvetica", 10); c.setFillColor(MUTED)
    c.drawString(M, y, "General suggestions only – every child is different. Choose chores that feel safe and doable for yours.")
    colw = (W - 2 * M - 20) / 2
    pos = [(0, 0), (1, 0), (0, 1), (1, 1), (0, 2)]
    boxh = 170
    for (title, items), (cx, cy) in zip(IDEAS, pos):
        x = M + cx * (colw + 20); top = y - 20 - cy * (boxh + 18)
        c.setFillColor(CREAM); c.roundRect(x, top - boxh, colw, boxh, 10, stroke=0, fill=1)
        c.setFillColor(SAGE); c.roundRect(x, top - 30, colw, 30, 10, stroke=0, fill=1)
        c.rect(x, top - 30, colw, 12, stroke=0, fill=1)
        c.setFillColor(white); c.setFont("Helvetica-Bold", 13); c.drawString(x + 12, top - 21, title)
        c.setFillColor(DARK); c.setFont("Helvetica", 11)
        yy = top - 52
        for it in items:
            c.setStrokeColor(LINE); c.roundRect(x + 12, yy - 2, 10, 10, 2)
            c.drawString(x + 30, yy, it); yy -= 22
    x = M + colw + 20; top = y - 20 - 2 * (boxh + 18)
    c.setStrokeColor(LINE); c.roundRect(x, top - boxh, colw, boxh, 10)
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 13); c.drawString(x + 12, top - 22, "Our own ideas")
    for i in range(6):
        c.line(x + 12, top - 50 - i * 20, x + colw - 12, top - 50 - i * 20)
    footer(c, W)


PAGES = [p_cover, p_weekly, p_routine, p_family, p_monthly, p_reward, p_allowance, p_ideas]
for size, sname in ((letter, "letter"), (A4, "a4")):
    for sunday in (True, False):
        fn = f"{OUT}kids-chore-chart-{sname}-{'sunday' if sunday else 'monday'}-start.pdf"
        c = canvas.Canvas(fn, pagesize=size)
        c.setTitle("Kids Chore Chart & Reward Printables – Corn_Can"); c.setAuthor("Corn_Can")
        W, H = size
        for p in PAGES:
            p(c, W, H, sunday); c.showPage()
        c.save()
print("ok")
