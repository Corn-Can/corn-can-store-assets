"""Cash Envelope Budget System printable PDF (US Letter & A4)."""
import sys
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.colors import HexColor, white
from reportlab.lib.units import inch

DARK = HexColor("#2F3E46"); CORN = HexColor("#F2C14E"); CREAM = HexColor("#FFF6DD")
LINE = HexColor("#C9CED6"); MUTED = HexColor("#6B7280"); SAGE = HexColor("#52796F")
LIGHT = HexColor("#F3F4F6"); TXT = HexColor("#374151")
M = 36
TOTAL_PAGES = 10


def header(c, W, H, t, sub=None, month=True):
    c.setFillColor(DARK); c.rect(0, H - 66, W, 66, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(M, H - 66, 8, 66, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 21); c.drawString(M + 20, H - 38, t)
    if sub:
        c.setFillColor(CORN); c.setFont("Helvetica", 10); c.drawString(M + 20, H - 55, sub)
    if month:
        c.setFillColor(white); c.setFont("Helvetica", 9.5)
        c.drawRightString(W - M - 118, H - 40, "MONTH" if month is True else month)
        c.setStrokeColor(CORN); c.setLineWidth(1); c.line(W - M - 112, H - 42, W - M, H - 42)


def footer(c, W, page):
    c.setFont("Helvetica", 7); c.setFillColor(MUTED)
    c.drawRightString(W - M, 16, "Corn_Can  |  Cash Envelope Budget System  |  personal use  |  p. %d" % page)


def label(c, x, y, text, w=None):
    c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 9); c.drawString(x, y, text.upper())
    if w:
        c.setStrokeColor(SAGE); c.setLineWidth(1.2); c.line(x, y - 4, x + w, y - 4)


def table(c, x, ytop, colw, heads, nrows, rh=20, first=None, shade_total=False):
    """Draw a table with header. colw: list of widths. first: list of prefilled first-column labels."""
    w = sum(colw)
    c.setFillColor(SAGE); c.rect(x, ytop - 18, w, 18, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 8)
    xx = x
    for cw, h in zip(colw, heads):
        c.drawCentredString(xx + cw / 2, ytop - 12.5, h.upper()); xx += cw
    y = ytop - 18
    for i in range(nrows):
        if i % 2 == 1:
            c.setFillColor(LIGHT); c.rect(x, y - rh, w, rh, stroke=0, fill=1)
        if shade_total and i == nrows - 1:
            c.setFillColor(CREAM); c.rect(x, y - rh, w, rh, stroke=0, fill=1)
        if first and i < len(first) and first[i]:
            c.setFillColor(TXT); c.setFont("Helvetica-Bold" if (shade_total and i == nrows - 1) else "Helvetica", 9)
            c.drawString(x + 6, y - rh + 6.5, first[i])
        y -= rh
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    yy = ytop - 18
    for i in range(nrows + 1):
        c.line(x, yy - rh * i, x + w, yy - rh * i)
    xx = x
    for cw in colw + [0]:
        c.line(xx, ytop - 18, xx, ytop - 18 - rh * nrows); xx += cw
    return ytop - 18 - rh * nrows


def scale(colw, W):
    s = (W - 2 * M) / sum(colw)
    return [cw * s for cw in colw]


def wrap_draw(c, x, y, text, size, maxw, lead=14, fontname="Helvetica", color=TXT):
    c.setFont(fontname, size); c.setFillColor(color)
    words, cur = text.split(" "), ""
    for wd in words:
        t = (cur + " " + wd).strip()
        if c.stringWidth(t, fontname, size) > maxw:
            c.drawString(x, y, cur); y -= lead; cur = wd
        else:
            cur = t
    if cur:
        c.drawString(x, y, cur); y -= lead
    return y


def p_cover(c, W, H, page):
    c.setFillColor(DARK); c.rect(0, 0, W, H, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(0, H * 0.42, W, 10, stroke=0, fill=1)
    cx, cy = W / 2, H * 0.66
    # envelope icon
    ew, eh = 230, 140
    c.setFillColor(CORN); c.roundRect(cx - ew / 2, cy - eh / 2, ew, eh, 10, stroke=0, fill=1)
    c.setStrokeColor(DARK); c.setLineWidth(6); c.setLineJoin(1)
    p = c.beginPath(); p.moveTo(cx - ew / 2 + 6, cy + eh / 2 - 6); p.lineTo(cx, cy - 6); p.lineTo(cx + ew / 2 - 6, cy + eh / 2 - 6)
    c.drawPath(p, stroke=1, fill=0)
    c.setFillColor(white); c.roundRect(cx - 50, cy + eh / 2 - 6, 100, 46, 6, stroke=0, fill=1)
    c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 26); c.drawCentredString(cx, cy + eh / 2 + 6, "$")
    c.setFillColor(white); c.setFont("Helvetica-Bold", 40); c.drawCentredString(W / 2, H * 0.34, "Cash Envelope Budget")
    c.setFillColor(CORN); c.setFont("Helvetica", 13.5)
    c.drawCentredString(W / 2, H * 0.34 - 28, "Cash Budget  ·  Stuffing Log  ·  Envelope Trackers  ·  Sinking Funds  ·  DIY Envelopes")
    c.setFillColor(white); c.setFont("Helvetica", 12)
    c.drawString(W / 2 - 150, H * 0.2, "Name:"); c.setStrokeColor(CORN); c.setLineWidth(1); c.line(W / 2 - 104, H * 0.2 - 2, W / 2 + 150, H * 0.2 - 2)
    c.setFont("Helvetica", 8); c.setFillColor(HexColor("#B8C2C8")); c.drawCentredString(W / 2, 30, "Corn_Can  |  undated  |  print as many pages as you need")


def p_howto(c, W, H, page):
    header(c, W, H, "How to Use the Cash Envelope System", "One envelope per spending category. When it's empty, you're done spending there.", month=False)
    steps = [
        ("1. Plan", "On the Monthly Cash Budget page, list the categories you want to pay in cash (groceries, gas, dining out, fun money...). Write the monthly amount for each and split it across your paydays."),
        ("2. Stuff", "Each payday, withdraw the cash and use the Cash Stuffing Log to plan which bills go into which envelope. The bill breakdown helps you ask the bank for the right denominations."),
        ("3. Spend", "Take the envelope with you. Record each purchase on that envelope's tracker card and update the running balance, so you always know what's left."),
        ("4. Save", "Use the Sinking Funds trackers for bigger planned costs - car repairs, gifts, vacations. Shade a box every time you add cash and watch the goal fill up."),
        ("5. Review", "At the end of the month, fill in the Year Overview: what you planned, what you spent and what was left. Decide whether leftovers roll over or go to savings or debt."),
    ]
    y = H - 100
    for t, body in steps:
        c.setFillColor(CORN); c.roundRect(M, y - 6, 70, 22, 6, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawCentredString(M + 35, y + 1, t)
        y = wrap_draw(c, M + 86, y + 2, body, 10.5, W - 2 * M - 90, 14.5) - 16
    label(c, M, y - 4, "What's inside", W - 2 * M); y -= 26
    pages = ["Monthly Cash Budget (plan by paycheck)", "Cash Stuffing Log (bill denomination breakdown)",
             "Envelope Tracker cards - 4 per page, cut apart", "Sinking Fund trackers with progress boxes",
             "Year Overview - 12 months x your categories", "DIY envelope template (print, cut, fold)",
             "Category labels - blank and pre-filled", "Notes & savings wins page"]
    for i, s in enumerate(pages):
        cx = M + (i % 2) * (W - 2 * M) / 2; yy = y - (i // 2) * 18
        c.setFillColor(SAGE); c.circle(cx + 4, yy + 3, 2.5, stroke=0, fill=1)
        c.setFillColor(TXT); c.setFont("Helvetica", 10); c.drawString(cx + 14, yy, s)
    y -= 4 * 18 + 16
    label(c, M, y, "Printing tips", W - 2 * M); y -= 22
    for s in ["Print at 100% / Actual size. Both US Letter and A4 versions are included.",
              "Cardstock works well for the envelope template and tracker cards.",
              "The tracker cards and labels can be cut out and kept inside each envelope.",
              "This is a budgeting worksheet set, not financial advice. Keep cash stored safely."]:
        y = wrap_draw(c, M + 14, y, "-  " + s, 10, W - 2 * M - 14, 14) - 2
    footer(c, W, page)


def p_budget(c, W, H, page):
    header(c, W, H, "Monthly Cash Budget", "Split each category across your paydays. Leave cards & autopay bills off this page.")
    y = H - 92
    c.setFont("Helvetica-Bold", 9); c.setFillColor(TXT)
    bw = (W - 2 * M) / 4
    for i, t in enumerate(["Monthly income", "Cash budget total", "Paydays this month", "Left for bills & savings"]):
        x = M + i * bw
        c.setFillColor(CREAM); c.roundRect(x + 2, y - 40, bw - 8, 44, 6, stroke=0, fill=1)
        c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 8); c.drawString(x + 10, y - 8, t.upper())
    y -= 62
    cols = scale([150, 70, 62, 62, 62, 62, 70], W)
    cats = ["Groceries", "Gas / transport", "Dining out", "Household", "Personal care", "Entertainment / fun",
            "Kids", "Pets", "Gifts", "Clothing", "", "", "", "", "", "", "TOTAL"]
    y = table(c, M, y, cols, ["Envelope / category", "Monthly", "Payday 1", "Payday 2", "Payday 3", "Payday 4", "Left over"],
              len(cats), rh=22, first=cats, shade_total=True)
    label(c, M, y - 24, "Notes / where leftovers go", W - 2 * M)
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    yy = y - 46
    while yy > 40:
        c.line(M, yy, W - M, yy); yy -= 20
    footer(c, W, page)


def p_stuffing(c, W, H, page):
    header(c, W, H, "Cash Stuffing Log", "Plan each payday: how much goes into each envelope and which bills to ask for.", month="PAYDAY")
    y = H - 90
    c.setFillColor(TXT); c.setFont("Helvetica", 10)
    c.drawString(M, y, "Paycheck amount: ______________     Cash to withdraw: ______________     Date: ____________")
    y -= 18
    cols = scale([140, 62, 34, 34, 34, 34, 34, 34, 62], W)
    cats = [""] * 14 + ["TOTAL"]
    y = table(c, M, y, cols, ["Envelope", "Amount", "$100", "$50", "$20", "$10", "$5", "$1", "Check"],
              len(cats), rh=23, first=cats, shade_total=True)
    y -= 22
    label(c, M, y, "Bills to request from the bank", W - 2 * M); y -= 20
    dn = ["$100", "$50", "$20", "$10", "$5", "$1", "Coins"]
    cw = (W - 2 * M) / len(dn)
    for i, d in enumerate(dn):
        x = M + i * cw
        c.setFillColor(CREAM); c.roundRect(x + 3, y - 50, cw - 6, 52, 6, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 12); c.drawCentredString(x + cw / 2, y - 14, d)
        c.setFillColor(MUTED); c.setFont("Helvetica", 8); c.drawCentredString(x + cw / 2, y - 44, "qty  ______")
    y -= 74
    label(c, M, y, "Notes", W - 2 * M)
    c.setStrokeColor(LINE); c.setLineWidth(0.6); yy = y - 22
    while yy > 40:
        c.line(M, yy, W - M, yy); yy -= 20
    footer(c, W, page)


def tracker_card(c, x, y, w, h):
    c.setStrokeColor(DARK); c.setLineWidth(1); c.roundRect(x, y, w, h, 8, stroke=1, fill=0)
    c.setFillColor(DARK); c.roundRect(x, y + h - 30, w, 30, 8, stroke=0, fill=1); c.rect(x, y + h - 30, w, 10, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 10); c.drawString(x + 10, y + h - 19, "ENVELOPE:")
    c.setStrokeColor(CORN); c.line(x + 74, y + h - 21, x + w - 10, y + h - 21)
    c.setFillColor(TXT); c.setFont("Helvetica", 8.5)
    c.drawString(x + 10, y + h - 46, "Budget: ________"); c.drawString(x + w / 2, y + h - 46, "Month: ________")
    cols = [w * 0.2, w * 0.4, w * 0.2, w * 0.2]
    yt = y + h - 56
    c.setFillColor(SAGE); c.rect(x + 6, yt - 15, w - 12, 15, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 7)
    xx = x + 6; sc = (w - 12) / w
    for cw, t in zip(cols, ["DATE", "WHERE / WHAT", "SPENT", "BALANCE"]):
        c.drawCentredString(xx + cw * sc / 2, yt - 10.5, t); xx += cw * sc
    c.setStrokeColor(LINE); c.setLineWidth(0.5)
    yy = yt - 15; rh = 17
    while yy - rh > y + 8:
        yy -= rh; c.line(x + 6, yy, x + w - 6, yy)
    xx = x + 6
    for cw in cols[:-1]:
        xx += cw * sc; c.line(xx, yt - 15, xx, yy)


def p_trackers(c, W, H, page):
    header(c, W, H, "Envelope Tracker Cards", "Cut along the dashed lines and keep one card in each envelope.", month=False)
    gw = (W - 2 * M - 14) / 2; gh = (H - 100 - 40 - 14) / 2
    for i in range(4):
        x = M + (i % 2) * (gw + 14); y = 40 + (1 - i // 2) * (gh + 14)
        tracker_card(c, x, y, gw, gh)
    c.setStrokeColor(MUTED); c.setDash(4, 3); c.setLineWidth(0.5)
    c.line(W / 2, 34, W / 2, H - 80); c.line(M - 10, 40 + gh + 7, W - M + 10, 40 + gh + 7); c.setDash()
    footer(c, W, page)


def p_sinking(c, W, H, page):
    header(c, W, H, "Sinking Fund Trackers", "Shade one box each time you add cash. 20 boxes = 5% of the goal each.", month=False)
    gh = (H - 100 - 40 - 3 * 12) / 4
    for i in range(4):
        y = H - 92 - (i + 1) * gh - i * 12
        x = M; w = W - 2 * M
        c.setStrokeColor(DARK); c.setLineWidth(1); c.roundRect(x, y, w, gh, 8, stroke=1, fill=0)
        c.setFillColor(CREAM); c.roundRect(x, y, w * 0.34, gh, 8, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 10)
        lines = ["SAVING FOR:", "GOAL $", "BY (DATE):", "PER PAYDAY $"]
        for j, t in enumerate(lines):
            yy = y + gh - 20 - j * (gh - 24) / 4
            c.drawString(x + 10, yy, t)
            c.setStrokeColor(LINE); c.line(x + 12 + c.stringWidth(t, "Helvetica-Bold", 10), yy - 2, x + w * 0.34 - 10, yy - 2)
        bx = x + w * 0.34 + 12; bw = (w * 0.66 - 24) / 10; bh = min(26, (gh - 70) / 2)
        for r in range(2):
            for k in range(10):
                c.setStrokeColor(SAGE); c.setLineWidth(0.8)
                c.rect(bx + k * bw + 2, y + gh - 14 - (r + 1) * (bh + 4), bw - 4, bh, stroke=1, fill=0)
                c.setFillColor(MUTED); c.setFont("Helvetica", 6.5)
                c.drawRightString(bx + (k + 1) * bw - 4, y + gh - 14 - (r + 1) * (bh + 4) + 3, "%d%%" % ((r * 10 + k + 1) * 5))
        c.setFillColor(TXT); c.setFont("Helvetica", 8.5)
        yb = y + gh - 14 - 2 * (bh + 4) - 18
        c.drawString(bx, yb, "Deposits:  ______  ______  ______  ______  ______  ______  ______")
        c.drawString(bx, yb - 15, "Saved so far: __________        Still needed: __________")
    footer(c, W, page)


def p_year(c, W, H, page):
    header(c, W, H, "Year Overview", "Each month: write what was LEFT in each envelope (or spent / planned, your choice).", month="YEAR")
    months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    cols = scale([110] + [44] * 12 + [56], W)
    cats = [""] * 16 + ["TOTAL"]
    y = table(c, M, H - 92, cols, ["Envelope"] + months + ["Year"], len(cats), rh=26, first=cats, shade_total=True)
    label(c, M, y - 24, "Biggest wins this year", W - 2 * M)
    c.setStrokeColor(LINE); c.setLineWidth(0.6); yy = y - 46
    while yy > 40:
        c.line(M, yy, W - M, yy); yy -= 20
    footer(c, W, page)


def p_envelope(c, W, H, page):
    header(c, W, H, "DIY Cash Envelope Template", "Cut on the solid outline, fold on the dashed lines (sides, then bottom), glue the side flaps.", month=False)
    # body fits a US bill (6.14 x 2.61 in) with room: 6.9 x 3.3 in
    bw, bh = 6.9 * inch, 3.3 * inch
    fw = 0.45 * inch  # side flaps
    bot = 2.6 * inch  # bottom flap
    top = 1.3 * inch  # closing flap
    cx = W / 2; x0 = cx - bw / 2
    ybody = 60 + bot
    c.setFillColor(CREAM); c.rect(x0, ybody, bw, bh, stroke=0, fill=1)
    c.setStrokeColor(DARK); c.setLineWidth(1.2)
    p = c.beginPath()
    p.moveTo(x0, ybody); p.lineTo(x0 + 0.15 * inch, 60); p.lineTo(x0 + bw - 0.15 * inch, 60); p.lineTo(x0 + bw, ybody)
    p.lineTo(x0 + bw + fw, ybody + 0.35 * inch); p.lineTo(x0 + bw + fw, ybody + bh - 0.35 * inch); p.lineTo(x0 + bw, ybody + bh)
    p.lineTo(x0 + bw - 0.4 * inch, ybody + bh + top); p.lineTo(x0 + 0.4 * inch, ybody + bh + top); p.lineTo(x0, ybody + bh)
    p.lineTo(x0 - fw, ybody + bh - 0.35 * inch); p.lineTo(x0 - fw, ybody + 0.35 * inch); p.close()
    c.drawPath(p, stroke=1, fill=0)
    c.setDash(5, 4); c.setStrokeColor(SAGE); c.setLineWidth(0.8)
    c.line(x0, ybody, x0 + bw, ybody); c.line(x0, ybody + bh, x0 + bw, ybody + bh)
    c.line(x0, ybody, x0, ybody + bh); c.line(x0 + bw, ybody, x0 + bw, ybody + bh); c.setDash()
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 20); c.drawCentredString(cx, ybody + bh / 2 + 18, "ENVELOPE: ____________")
    c.setFont("Helvetica", 11); c.setFillColor(TXT); c.drawCentredString(cx, ybody + bh / 2 - 10, "Budget: _________    Month: _________")
    c.setFillColor(MUTED); c.setFont("Helvetica", 8)
    c.drawCentredString(cx, ybody + bh + top / 2, "closing flap (fold down)")
    c.drawCentredString(cx, 60 + bot / 2, "bottom flap (fold up, glue to side flaps)")
    c.saveState(); c.translate(x0 - fw / 2, ybody + bh / 2); c.rotate(90); c.drawCentredString(0, 0, "glue"); c.restoreState()
    c.saveState(); c.translate(x0 + bw + fw / 2, ybody + bh / 2); c.rotate(90); c.drawCentredString(0, 0, "glue"); c.restoreState()
    c.drawCentredString(cx, 44, "Front panel is 6.9 x 3.3 in (17.5 x 8.4 cm) - fits a U.S. bill flat. Print at 100% on cardstock.")
    footer(c, W, page)


def p_labels(c, W, H, page):
    header(c, W, H, "Envelope Labels", "Cut out and stick on any envelope or binder pocket.", month=False)
    names = ["Groceries", "Gas", "Dining Out", "Household", "Fun Money", "Personal Care", "Gifts", "Kids",
             "Pets", "Clothing", "Emergency", "Vacation", "Car Repairs", "Medical", "Holidays", "Savings",
             "", "", "", "", "", "", "", ""]
    cols = 4; rows = 6
    gw = (W - 2 * M - (cols - 1) * 10) / cols; gh = min(80, (H - 110 - 40 - (rows - 1) * 10) / rows)
    for i, n in enumerate(names):
        x = M + (i % cols) * (gw + 10); y = H - 92 - (i // cols + 1) * gh - (i // cols) * 10
        c.setFillColor(CREAM if i % 2 == 0 else LIGHT); c.roundRect(x, y, gw, gh, 10, stroke=0, fill=1)
        c.setStrokeColor(DARK); c.setLineWidth(0.8); c.setDash(3, 2); c.roundRect(x, y, gw, gh, 10, stroke=1, fill=0); c.setDash()
        c.setFillColor(CORN); c.rect(x + 12, y + gh - 10, gw - 24, 4, stroke=0, fill=1)
        if n:
            c.setFillColor(DARK); c.setFont("Helvetica-Bold", 14); c.drawCentredString(x + gw / 2, y + gh / 2 - 2, n)
        else:
            c.setStrokeColor(LINE); c.line(x + 16, y + gh / 2 - 4, x + gw - 16, y + gh / 2 - 4)
        c.setFillColor(MUTED); c.setFont("Helvetica", 7.5); c.drawCentredString(x + gw / 2, y + 9, "budget $ ________")
    footer(c, W, page)


def p_notes(c, W, H, page):
    header(c, W, H, "Notes & Savings Wins", "Track no-spend days, money found in envelopes and what you learned.", month=True)
    label(c, M, H - 96, "No-spend days this month (shade a day)", W - 2 * M)
    cw = (W - 2 * M) / 16
    for d in range(31):
        x = M + (d % 16) * cw; y = H - 132 - (d // 16) * 30
        c.setStrokeColor(SAGE); c.roundRect(x + 3, y, cw - 6, 24, 4, stroke=1, fill=0)
        c.setFillColor(TXT); c.setFont("Helvetica", 8); c.drawCentredString(x + cw / 2, y + 8, str(d + 1))
    y = H - 186
    label(c, M, y, "Leftover cash & where it went", W - 2 * M)
    yy = y - 22; c.setStrokeColor(LINE); c.setLineWidth(0.6)
    for _ in range(6):
        c.line(M, yy, W - M, yy); yy -= 20
    label(c, M, yy - 10, "Notes", W - 2 * M)
    yy -= 32; c.setStrokeColor(LINE); c.setLineWidth(0.6)
    while yy > 40:
        c.line(M, yy, W - M, yy); yy -= 20
    footer(c, W, page)


def build(path, size):
    W, H = size
    c = canvas.Canvas(path, pagesize=size)
    c.setTitle("Cash Envelope Budget System - Corn_Can"); c.setAuthor("Corn_Can")
    pages = [p_cover, p_howto, p_budget, p_stuffing, p_trackers, p_sinking, p_year, p_envelope, p_labels, p_notes]
    for i, fn in enumerate(pages):
        fn(c, W, H, i + 1); c.showPage()
    c.save()


out = sys.argv[1]
build(out + "/cash-envelope-budget-letter.pdf", letter)
build(out + "/cash-envelope-budget-a4.pdf", A4)
print("ok")
