from reportlab.lib.colors import HexColor, white
DARK = HexColor("#2F3E46"); CORN = HexColor("#F2C14E"); CREAM = HexColor("#FFF6DD")
LINE = HexColor("#C9CED6"); MUTED = HexColor("#6B7280"); SAGE = HexColor("#52796F")
LIGHT = HexColor("#F3F4F6"); TXT = HexColor("#374151")
M = 36


def header(c, W, H, t, sub=None):
    c.setFillColor(DARK); c.rect(0, H - 66, W, 66, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(M, H - 66, 8, 66, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 21); c.drawString(M + 20, H - 38, t)
    if sub:
        c.setFillColor(CORN); c.setFont("Helvetica", 10); c.drawString(M + 20, H - 55, sub)


def footer(c, W, page):
    c.setFont("Helvetica", 7); c.setFillColor(MUTED)
    c.drawRightString(W - M, 16, "Corn_Can  |  Recipe Binder  |  personal use  |  p. %d" % page)
    


def label(c, x, y, text, w=None):
    c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 9); c.drawString(x, y, text.upper())
    if w:
        c.setStrokeColor(SAGE); c.setLineWidth(1.2); c.line(x, y - 4, x + w, y - 4)


def table(c, x, ytop, colw, heads, nrows, rh=20, first=None):
    w = sum(colw)
    c.setFillColor(SAGE); c.rect(x, ytop - 18, w, 18, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 7.5)
    xx = x
    for cw, h in zip(colw, heads):
        c.drawCentredString(xx + cw / 2, ytop - 12.5, h.upper()); xx += cw
    y = ytop - 18
    for i in range(nrows):
        if i % 2 == 1:
            c.setFillColor(LIGHT); c.rect(x, y - rh, w, rh, stroke=0, fill=1)
        if first and i < len(first) and first[i]:
            c.setFillColor(TXT); c.setFont("Helvetica", 8.5); c.drawString(x + 5, y - rh + 6.5, first[i])
        y -= rh
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    for i in range(nrows + 1):
        c.line(x, ytop - 18 - rh * i, x + w, ytop - 18 - rh * i)
    xx = x
    for cw in colw + [0]:
        c.line(xx, ytop - 18, xx, ytop - 18 - rh * nrows); xx += cw
    return ytop - 18 - rh * nrows


def scale(colw, W):
    s = (W - 2 * M) / sum(colw)
    return [cw * s for cw in colw]


def fields(c, x, y, w, items, lh=22, lw=None):
    """Label: ______ rows. items: list of labels (str) or tuples of labels for side-by-side."""
    for it in items:
        parts = it if isinstance(it, tuple) else (it,)
        pw = w / len(parts)
        for k, p in enumerate(parts):
            px = x + k * pw
            c.setFillColor(TXT); c.setFont("Helvetica-Bold", 8.5); c.drawString(px, y, p)
            tw = c.stringWidth(p, "Helvetica-Bold", 8.5) + 6
            c.setStrokeColor(LINE); c.setLineWidth(0.7); c.line(px + tw, y - 2, px + pw - 10, y - 2)
        y -= lh
    return y


def checklist(c, x, y, w, items, cols=2, lh=17, size=9):
    cw = w / cols
    rows = (len(items) + cols - 1) // cols
    for i, it in enumerate(items):
        col, row = i // rows, i % rows
        xx, yy = x + col * cw, y - row * lh
        c.setStrokeColor(SAGE); c.setLineWidth(1); c.rect(xx, yy - 2, 9, 9, stroke=1, fill=0)
        c.setFillColor(TXT); c.setFont("Helvetica", size); c.drawString(xx + 15, yy, it)
    return y - rows * lh


def wrap_draw(c, x, y, text, size, maxw, lead=14, fontname="Helvetica", color=TXT):
    c.setFont(fontname, size); c.setFillColor(color)
    cur = ""
    for wd in text.split(" "):
        t = (cur + " " + wd).strip()
        if c.stringWidth(t, fontname, size) > maxw:
            c.drawString(x, y, cur); y -= lead; cur = wd
        else:
            cur = t
    if cur:
        c.drawString(x, y, cur); y -= lead
    return y


def lines(c, y, W, bottom=40, gap=20):
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    while y > bottom:
        c.line(M, y, W - M, y); y -= gap


