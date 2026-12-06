"""Bill Tracker printable PDF (US Letter & A4), undated."""
import sys
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.colors import HexColor, white

DARK = HexColor("#2F3E46"); CORN = HexColor("#F2C14E"); CREAM = HexColor("#FFF6DD")
LINE = HexColor("#C9CED6"); MUTED = HexColor("#6B7280"); SAGE = HexColor("#52796F"); LIGHT = HexColor("#F3F4F6")
TXT = HexColor("#374151")
M = 36
MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]


def header(c, W, H, t, sub=None, tab=None):
    c.setFillColor(DARK); c.rect(0, H - 72, W, 72, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(M, H - 72, 8, 72, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 22); c.drawString(M + 20, H - 44, t)
    if sub:
        c.setFillColor(CORN); c.setFont("Helvetica", 10.5); c.drawString(M + 20, H - 61, sub)
    if tab:
        c.setFillColor(white); c.setFont("Helvetica", 10); c.drawRightString(W - M - 70, H - 44, "YEAR")
        c.setStrokeColor(CORN); c.setLineWidth(1); c.line(W - M - 64, H - 46, W - M, H - 46)


def footer(c, W, page):
    c.setFont("Helvetica", 7); c.setFillColor(MUTED)
    c.drawRightString(W - M, 18, "Corn_Can  |  Bill Tracker  |  personal use  |  p. %d" % page)


def table(c, W, ytop, cols, nrows, rowh, check_col=None, bottom=None):
    tw = W - 2 * M
    c.setFillColor(SAGE); c.rect(M, ytop - 22, tw, 22, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 9)
    x = M
    for h, f in cols:
        if check_col is not None and h == cols[check_col][0]:
            c.drawCentredString(x + tw * f / 2, ytop - 15, h)
        else:
            c.drawString(x + 5, ytop - 15, h)
        x += tw * f
    y = ytop - 22
    for i in range(nrows):
        if i % 2: c.setFillColor(LIGHT); c.rect(M, y - rowh, tw, rowh, stroke=0, fill=1)
        if check_col is not None:
            xx = M + tw * sum(f for _, f in cols[:check_col]); ww = tw * cols[check_col][1]
            c.setStrokeColor(DARK); c.setLineWidth(0.8); c.setFillColor(white)
            c.rect(xx + ww / 2 - 6, y - rowh / 2 - 6, 12, 12, stroke=1, fill=1)
        y -= rowh
        c.setStrokeColor(LINE); c.setLineWidth(0.5); c.line(M, y, M + tw, y)
    x = M
    c.setStrokeColor(LINE)
    for h, f in cols[:-1]:
        x += tw * f; c.line(x, ytop - 22, x, y)
    c.rect(M, y, tw, ytop - y, stroke=1, fill=0)
    return y


def boxline(c, x, y, w, label):
    c.setFillColor(CREAM); c.roundRect(x, y - 36, w, 44, 6, stroke=0, fill=1)
    c.setFillColor(MUTED); c.setFont("Helvetica-Bold", 8.5); c.drawString(x + 8, y - 6, label.upper())
    c.setStrokeColor(LINE); c.line(x + 8, y - 28, x + w - 8, y - 28)


def p_cover(c, W, H, page):
    c.setFillColor(DARK); c.rect(0, 0, W, H, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(0, H * 0.42, W, 10, stroke=0, fill=1)
    # calendar-with-check icon
    cx, cy = W / 2, H * 0.67
    c.setFillColor(CORN); c.roundRect(cx - 85, cy - 80, 170, 150, 14, stroke=0, fill=1)
    c.setFillColor(DARK); c.rect(cx - 85, cy + 30, 170, 8, stroke=0, fill=1)
    c.setFillColor(CORN); c.roundRect(cx - 55, cy + 55, 14, 34, 6, stroke=0, fill=1); c.roundRect(cx + 41, cy + 55, 14, 34, 6, stroke=0, fill=1)
    c.setStrokeColor(DARK); c.setLineWidth(14); c.setLineCap(1)
    c.line(cx - 40, cy - 22, cx - 10, cy - 52); c.line(cx - 10, cy - 52, cx + 45, cy + 8)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 46); c.drawCentredString(W / 2, H * 0.34, "Bill Tracker")
    c.setFillColor(CORN); c.setFont("Helvetica", 15); c.drawCentredString(W / 2, H * 0.34 - 32, "Bill Payment Checklist  ·  Due Dates  ·  Monthly Tracker")
    c.setFillColor(white); c.setFont("Helvetica", 12)
    c.drawString(W / 2 - 150, H * 0.2, "Year:"); c.setStrokeColor(CORN); c.setLineWidth(1); c.line(W / 2 - 110, H * 0.2 - 2, W / 2 + 150, H * 0.2 - 2)
    c.setFont("Helvetica", 8); c.setFillColor(HexColor("#B8C2C8")); c.drawCentredString(W / 2, 30, "Corn_Can  |  undated  |  personal use")


def wrap_draw(c, x, y, text, size, maxw, lead=14):
    c.setFont("Helvetica", size); words, line = text.split(), ""
    for wd in words:
        if c.stringWidth(line + " " + wd, "Helvetica", size) > maxw:
            c.drawString(x, y, line); y -= lead; line = wd
        else:
            line = (line + " " + wd).strip()
    c.drawString(x, y, line)
    return y


def p_howto(c, W, H, page):
    header(c, W, H, "How to Use This Bill Tracker", "Undated – start any month, any year. Print only the pages you need.")
    y = H - 108
    items = [
        ("1. List every bill once", "On the Bill List page, write each recurring bill with its usual amount, due day, how you pay it and whether it is on autopay."),
        ("2. Map your due dates", "Write each bill on its due day in the Due Date Calendar (days 1–31). You'll see at a glance which weeks are heavy."),
        ("3. Check off bills all year", "The Yearly Bill Payment Checklist has a box for every bill in every month. Tick it the day you pay."),
        ("4. Track each month", "Use one Monthly Bill Tracker page per month to record amount due, amount paid and date paid. Add up the totals at the bottom."),
        ("5. Plan for irregular bills", "List yearly or quarterly bills (insurance, registration, memberships) on the Annual & Irregular Bills page and divide by 12 to see how much to set aside each month."),
        ("6. Review subscriptions", "Use the Subscriptions page to see what you pay for, when it renews and what you might cancel."),
        ("7. Look back at your year", "Copy each month's totals onto the Yearly Bill Summary to spot trends."),
    ]
    for t, d in items:
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 12); c.drawString(M, y, t)
        c.setFillColor(TXT); y = wrap_draw(c, M + 14, y - 16, d, 10.5, W - 2 * M - 14) - 24
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 13); c.drawString(M, y - 4, "What's inside (21 pages)")
    y -= 24; c.setFont("Helvetica", 10.5); c.setFillColor(TXT)
    for t in ["Cover & How to Use", "Bill List (bill directory)", "Due Date Calendar (days 1–31)", "Yearly Bill Payment Checklist (Jan–Dec)",
              "Annual & Irregular Bills planner", "Subscriptions tracker", "12 Monthly Bill Tracker pages (January–December)",
              "Yearly Bill Summary", "Notes"]:
        c.drawString(M + 14, y, "•  " + t); y -= 15
    y -= 8; c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 9)
    c.drawString(M, y, "Printing tip: choose 'Fit to page' or 'Actual size'. US Letter and A4 versions are both included.")
    footer(c, W, page)


def p_billlist(c, W, H, page):
    header(c, W, H, "Bill List", "Every recurring bill in one place.", tab=True)
    table(c, W, H - 96, [("Bill / company", 0.22), ("Amount", 0.11), ("Due day", 0.09), ("Pay method / account", 0.24),
                         ("Autopay?", 0.1), ("Notes", 0.24)], 22, 29)
    footer(c, W, page)


def p_calendar(c, W, H, page):
    header(c, W, H, "Due Date Calendar", "Write each bill on the day of the month it's due.")
    top = H - 92; bottom = 40; cols = 5; rows = 7
    cw = (W - 2 * M) / cols; ch = (top - bottom) / rows
    for d in range(31):
        r, k = divmod(d, cols)
        x = M + k * cw; y = top - (r + 1) * ch
        c.setStrokeColor(LINE); c.setLineWidth(0.7); c.setFillColor(white); c.rect(x, y, cw, ch, stroke=1, fill=1)
        c.setFillColor(CORN); c.roundRect(x + 5, y + ch - 24, 26, 19, 4, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawCentredString(x + 18, y + ch - 19, str(d + 1))
        c.setStrokeColor(LIGHT); c.setLineWidth(0.6)
        for j in range(1, 4):
            c.line(x + 6, y + ch - 28 - j * 17, x + cw - 6, y + ch - 28 - j * 17)
    # 32nd-35th cells: notes box
    x = M + 1 * cw; y = top - 7 * ch
    c.setFillColor(CREAM); c.roundRect(x + 4, y + 4, cw * 4 - 8, ch - 8, 6, stroke=0, fill=1)
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 10); c.drawString(x + 14, y + ch - 22, "WEEKLY / BI-WEEKLY BILLS & NOTES")
    footer(c, W, page)


def p_yearly(c, W, H, page):
    header(c, W, H, "Yearly Bill Payment Checklist", "Tick the box each month once the bill is paid.", tab=True)
    tw = W - 2 * M; ytop = H - 96
    first = 0.27; mw = (1 - first - 0.09) / 12
    cols = [("Bill", first)] + [(m[:3], mw) for m in MONTHS] + [("Due", 0.09)]
    rowh = 27; n = 23
    c.setFillColor(SAGE); c.rect(M, ytop - 22, tw, 22, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 8.5)
    x = M
    for h, f in cols:
        if h == "Bill": c.drawString(x + 5, ytop - 15, h)
        else: c.drawCentredString(x + tw * f / 2, ytop - 15, h)
        x += tw * f
    y = ytop - 22
    for i in range(n):
        if i % 2: c.setFillColor(LIGHT); c.rect(M, y - rowh, tw, rowh, stroke=0, fill=1)
        x = M + tw * first
        for k in range(12):
            c.setStrokeColor(DARK); c.setLineWidth(0.7); c.setFillColor(white)
            c.rect(x + tw * mw / 2 - 5.5, y - rowh / 2 - 5.5, 11, 11, stroke=1, fill=1)
            x += tw * mw
        y -= rowh
        c.setStrokeColor(LINE); c.setLineWidth(0.5); c.line(M, y, M + tw, y)
    x = M
    for h, f in cols[:-1]:
        x += tw * f; c.line(x, ytop - 22, x, y)
    c.rect(M, y, tw, ytop - y, stroke=1, fill=0)
    footer(c, W, page)


def p_annual(c, W, H, page):
    header(c, W, H, "Annual & Irregular Bills", "Yearly, half-yearly or quarterly bills – and what to set aside each month.", tab=True)
    y = table(c, W, H - 96, [("Bill", 0.24), ("How often", 0.13), ("Due month(s)", 0.15), ("Amount per year", 0.16),
                             ("÷ 12 = per month", 0.16), ("Paid?", 0.16)], 16, 29)
    y -= 24
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawString(M, y, "Totals")
    y -= 12; w3 = (W - 2 * M - 20) / 3
    for i, lab in enumerate(["Total per year", "Set aside per month", "Saved so far"]):
        boxline(c, M + i * (w3 + 10), y, w3, lab)
    footer(c, W, page)


def p_subs(c, W, H, page):
    header(c, W, H, "Subscriptions", "Streaming, apps, memberships, boxes – what renews and when.", tab=True)
    y = table(c, W, H - 96, [("Service", 0.22), ("Cost", 0.1), ("Monthly / yearly", 0.14), ("Renews on", 0.13),
                             ("Paid with", 0.15), ("Keep / cancel?", 0.13), ("Notes", 0.13)], 18, 29)
    y -= 24; w3 = (W - 2 * M - 20) / 3
    for i, lab in enumerate(["Total per month", "Total per year", "Savings if I cancel"]):
        boxline(c, M + i * (w3 + 10), y, w3, lab)
    footer(c, W, page)


def p_month(mname):
    def f(c, W, H, page):
        header(c, W, H, mname, "Monthly Bill Tracker", tab=True)
        y = table(c, W, H - 96, [("Bill", 0.25), ("Due date", 0.11), ("Amount due", 0.13), ("Amount paid", 0.13),
                                 ("Date paid", 0.11), ("Paid", 0.08), ("Notes", 0.19)], 18, 27, check_col=5)
        y -= 24; w4 = (W - 2 * M - 30) / 4
        for i, lab in enumerate(["Total due", "Total paid", "Still to pay", "Income this month"]):
            boxline(c, M + i * (w4 + 10), y, w4, lab)
        y -= 62
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 10); c.drawString(M, y, "NOTES / REMINDERS")
        c.setStrokeColor(LINE); c.setLineWidth(0.6)
        yy = y - 22
        while yy > 36:
            c.line(M, yy, W - M, yy); yy -= 22
        footer(c, W, page)
    return f


def p_summary(c, W, H, page):
    header(c, W, H, "Yearly Bill Summary", "Copy each month's totals here.", tab=True)
    y = table(c, W, H - 96, [("Month", 0.18), ("Total due", 0.15), ("Total paid", 0.15), ("Difference", 0.14),
                             ("Paid on time?", 0.14), ("Notes", 0.24)], 13, 30)
    tw = W - 2 * M
    # pre-fill month names and Total row label
    yy = H - 96 - 22
    c.setFillColor(TXT); c.setFont("Helvetica", 10)
    for i, m in enumerate(MONTHS + ["Year total"]):
        if i == 12: c.setFont("Helvetica-Bold", 10)
        c.drawString(M + 6, yy - 19, m); yy -= 30
    y -= 30
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawString(M, y, "Looking back")
    y -= 12; w2 = (tw - 10) / 2
    for i, lab in enumerate(["Biggest bill this year", "Bill I lowered or cancelled"]):
        boxline(c, M + i * (w2 + 10), y, w2, lab)
    y -= 56
    for i, lab in enumerate(["Average bills per month", "Goal for next year"]):
        boxline(c, M + i * (w2 + 10), y, w2, lab)
    footer(c, W, page)


def p_notes(c, W, H, page):
    header(c, W, H, "Notes", "")
    y = H - 110; c.setStrokeColor(LINE); c.setLineWidth(0.6)
    while y > 44:
        c.line(M, y, W - M, y); y -= 24
    footer(c, W, page)


def build(path, size):
    W, H = size
    c = canvas.Canvas(path, pagesize=size); c.setTitle("Bill Tracker"); c.setAuthor("Corn_Can")
    pages = [p_cover, p_howto, p_billlist, p_calendar, p_yearly, p_annual, p_subs] + [p_month(m) for m in MONTHS] + [p_summary, p_notes]
    for i, f in enumerate(pages, 1):
        f(c, W, H, i); c.showPage()
    c.save(); print(path, len(pages), "pages")


base = sys.argv[1]
build(base + "-letter.pdf", letter)
build(base + "-a4.pdf", A4)
