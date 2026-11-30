"""Savings challenge printables PDF (US Letter & A4)."""
import sys, math
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.colors import HexColor, white

DARK = HexColor("#2F3E46"); CORN = HexColor("#F2C14E"); CREAM = HexColor("#FFF6DD")
LINE = HexColor("#C9CED6"); MUTED = HexColor("#6B7280"); SAGE = HexColor("#52796F"); LIGHT = HexColor("#F3F4F6")
M = 36


def header(c, W, H, t, sub=None):
    c.setFillColor(DARK); c.rect(0, H - 70, W, 70, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(M, H - 70, 8, 70, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 22); c.drawString(M + 20, H - 45, t)
    if sub:
        c.setFillColor(CORN); c.setFont("Helvetica", 10.5); c.drawRightString(W - M, H - 43, sub)


def footer(c, W):
    c.setFont("Helvetica", 7); c.setFillColor(MUTED)
    c.drawRightString(W - M, 18, "Corn_Can  |  Savings Challenge Printables  |  personal use")


def field(c, x, y, label, x2):
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawString(x, y, label)
    lw = c.stringWidth(label, "Helvetica-Bold", 11) + 6
    c.setStrokeColor(LINE); c.setLineWidth(0.8); c.line(x + lw, y - 2, x2, y - 2)


def top_fields(c, W, H, labels):
    y = H - 100
    n = len(labels); span = (W - 2 * M) / n
    for i, l in enumerate(labels):
        field(c, M + i * span, y, l, M + (i + 1) * span - 14)
    return y - 22


def grid(c, x, ytop, w, h, cols, rows, labels, label_size=13, circle=True):
    cw, ch = w / cols, h / rows
    c.setLineWidth(1)
    for i in range(cols * rows):
        r, k = divmod(i, cols)
        cx = x + k * cw + cw / 2; cy = ytop - r * ch - ch / 2
        rad = min(cw, ch) / 2 - 4
        c.setStrokeColor(LINE)
        if circle:
            c.circle(cx, cy, rad, stroke=1, fill=0)
        else:
            c.roundRect(cx - cw / 2 + 3, cy - ch / 2 + 3, cw - 6, ch - 6, 5, stroke=1, fill=0)
        if i < len(labels) and labels[i] is not None:
            c.setFillColor(DARK); c.setFont("Helvetica-Bold", label_size)
            c.drawCentredString(cx, cy - label_size / 3, str(labels[i]))


def page_52(c, W, H):
    header(c, W, H, "52-Week Savings Challenge", "Save $1 more each week  =  $1,378")
    y = top_fields(c, W, H, ["Start date:", "Goal:", "Saving for:"])
    tw0 = (W - 2 * M - 28) / 2
    cols = [("Week", tw0 * .2), ("Deposit", tw0 * .3), ("Total", tw0 * .3), ("Done", tw0 * .2)]
    tw = sum(w for _, w in cols); gap = (W - 2 * M - 2 * tw)
    rowh = (y - 70 - 22) / 26
    run = 0
    for half in range(2):
        x0 = M + half * (tw + gap)
        c.setFillColor(SAGE); c.rect(x0, y - 20, tw, 20, stroke=0, fill=1)
        xx = x0
        c.setFillColor(white); c.setFont("Helvetica-Bold", 10)
        for name, w in cols:
            c.drawCentredString(xx + w / 2, y - 14, name); xx += w
        for r in range(26):
            wk = half * 26 + r + 1; run += wk
            yy = y - 20 - (r + 1) * rowh
            if r % 2 == 0:
                c.setFillColor(LIGHT); c.rect(x0, yy, tw, rowh, stroke=0, fill=1)
            c.setFillColor(DARK); c.setFont("Helvetica", 10)
            vals = [str(wk), f"${wk}", f"${run:,}"]
            xx = x0
            for (name, w), v in zip(cols, vals):
                c.drawCentredString(xx + w / 2, yy + rowh / 2 - 3.5, v); xx += w
            c.setStrokeColor(LINE); c.rect(xx + cols[3][1] / 2 - 6, yy + rowh / 2 - 6, 12, 12, stroke=1, fill=0)
    c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 9)
    c.drawString(M, 50, "Tip: go in reverse ($52 first, $1 last) to front-load savings while motivation is high. Same $1,378 total.")
    footer(c, W)


def page_52_custom(c, W, H):
    header(c, W, H, "52-Week Custom Savings Plan", "Your own weekly amount")
    y = top_fields(c, W, H, ["Goal $:", "Per week $:", "Saving for:"])
    tw0 = (W - 2 * M - 28) / 2
    cols = [("Week", tw0 * .16), ("Date", tw0 * .28), ("Deposit", tw0 * .28), ("Total", tw0 * .28)]
    tw = sum(w for _, w in cols); gap = (W - 2 * M - 2 * tw)
    rowh = (y - 70 - 22) / 26
    for half in range(2):
        x0 = M + half * (tw + gap)
        c.setFillColor(SAGE); c.rect(x0, y - 20, tw, 20, stroke=0, fill=1)
        xx = x0; c.setFillColor(white); c.setFont("Helvetica-Bold", 10)
        for name, w in cols:
            c.drawCentredString(xx + w / 2, y - 14, name); xx += w
        for r in range(26):
            yy = y - 20 - (r + 1) * rowh
            if r % 2 == 0:
                c.setFillColor(LIGHT); c.rect(x0, yy, tw, rowh, stroke=0, fill=1)
            c.setStrokeColor(LINE); c.setLineWidth(0.5); c.line(x0, yy, x0 + tw, yy)
            c.setFillColor(DARK); c.setFont("Helvetica", 10)
            c.drawCentredString(x0 + cols[0][1] / 2, yy + rowh / 2 - 3.5, str(half * 26 + r + 1))
    c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 9)
    c.drawString(M, 50, "Example: a $2,600 goal is $50 a week; $1,040 is $20 a week. Write your amount once at the top, then log each deposit.")
    footer(c, W)


def page_grid(c, W, H, t, sub, labels, cols, rows, size, note, fields=("Start date:", "Finish by:", "Saving for:")):
    header(c, W, H, t, sub)
    y = top_fields(c, W, H, list(fields))
    gh = y - 10 - 80
    gw = W - 2 * M
    grid(c, M, y - 6, gw, gh, cols, rows, labels, size)
    c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 9.5)
    c.drawString(M, 54, note)
    footer(c, W)


def page_nospend(c, W, H):
    header(c, W, H, "No-Spend Challenge", "Color a day when you buy only essentials")
    y = top_fields(c, W, H, ["Month:", "Goal: ____ no-spend days", "Money saved:"])
    gw = W - 2 * M; cols, rows = 7, 5
    gh = min(gw / cols * rows, y - 300)
    grid(c, M, y - 6, gw, gh, cols, rows, list(range(1, 32)) + [None] * 4, 14, circle=False)
    yy = y - 6 - gh - 26
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 12)
    c.drawString(M, yy, "My essentials (allowed)"); c.drawString(W / 2 + 6, yy, "Urges I skipped  &  what I saved")
    c.setStrokeColor(LINE); c.setLineWidth(0.7)
    ln = yy - 22
    while ln > 70:
        c.line(M, ln, W / 2 - 12, ln); c.line(W / 2 + 6, ln, W - M, ln); ln -= 22
    footer(c, W)


def page_log(c, W, H):
    header(c, W, H, "Savings Deposit Log", "Every deposit, one running total")
    y = top_fields(c, W, H, ["Account:", "Goal $:", "Challenge:"])
    cols = [("Date", 0.15), ("Deposit", 0.15), ("Withdrawal", 0.15), ("Balance", 0.17), ("Note", 0.38)]
    tw = W - 2 * M
    c.setFillColor(SAGE); c.rect(M, y - 22, tw, 22, stroke=0, fill=1)
    xx = M; c.setFillColor(white); c.setFont("Helvetica-Bold", 10.5)
    for name, f in cols:
        c.drawCentredString(xx + f * tw / 2, y - 15, name); xx += f * tw
    rowh = 22; yy = y - 22
    i = 0
    while yy - rowh > 60:
        yy -= rowh
        if i % 2 == 0:
            c.setFillColor(LIGHT); c.rect(M, yy, tw, rowh, stroke=0, fill=1)
        i += 1
    c.setStrokeColor(LINE); c.setLineWidth(0.5)
    xx = M
    for name, f in cols[:-1]:
        xx += f * tw; c.line(xx, yy, xx, y - 22)
    c.rect(M, yy, tw, y - 22 - yy, stroke=1, fill=0)
    footer(c, W)


def page_goal(c, W, H):
    header(c, W, H, "Any-Goal Savings Tracker", "100 boxes: goal / 100 = one box")
    y = top_fields(c, W, H, ["Saving for:", "Goal $:", "Each box = $"])
    page_body_h = y - 10 - 80
    grid(c, M, y - 6, W - 2 * M, page_body_h, 10, 10, list(range(1, 101)), 9, circle=False)
    c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 9.5)
    c.drawString(M, 54, "Example: a $3,000 goal = $30 per box. Shade a box each time you save that amount; 50 boxes = halfway.")
    footer(c, W)


def build(path, size):
    W, H = size
    c = canvas.Canvas(path, pagesize=size)
    c.setTitle("Savings Challenge Printables - Corn_Can"); c.setAuthor("Corn_Can")
    page_52(c, W, H); c.showPage()
    page_52_custom(c, W, H); c.showPage()
    page_grid(c, W, H, "100 Envelope Challenge", "Envelopes $1 to $100  =  $5,050",
              list(range(1, 101)), 10, 10, 12,
              "Cross off one number per day or a few per week, in any order. Put that many dollars in savings.")
    c.showPage()
    page_grid(c, W, H, "$1,000 Savings Challenge", "50 boxes x $20  =  $1,000",
              ["$20"] * 50, 5, 10, 13,
              "Color one $20 box each time you save $20. Finish all 50 boxes to reach $1,000.")
    c.showPage()
    page_grid(c, W, H, "$5,000 Savings Challenge", "100 boxes x $50  =  $5,000",
              ["$50"] * 100, 10, 10, 11,
              "Color one $50 box each time you save $50. Finish all 100 boxes to reach $5,000.")
    c.showPage()
    page_goal(c, W, H); c.showPage()
    page_nospend(c, W, H); c.showPage()
    page_log(c, W, H); c.showPage()
    c.save()


out = sys.argv[1]
build(out + "/savings-challenge-printables-letter.pdf", letter)
build(out + "/savings-challenge-printables-a4.pdf", A4)
