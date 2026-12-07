"""Daily Time-Blocking Planner printable PDF (US Letter & A4), undated."""
import sys
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.colors import HexColor, white

DARK = HexColor("#2F3E46"); CORN = HexColor("#F2C14E"); CREAM = HexColor("#FFF6DD")
LINE = HexColor("#C9CED6"); FAINT = HexColor("#E3E6EA"); MUTED = HexColor("#6B7280"); SAGE = HexColor("#52796F")
LIGHT = HexColor("#F3F4F6"); TXT = HexColor("#374151")
M = 36
DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]


def hl(h):
    ap = "am" if h < 12 else "pm"
    hh = h % 12 or 12
    return "%d %s" % (hh, ap)


def header(c, W, H, t, sub=None, date=True):
    c.setFillColor(DARK); c.rect(0, H - 66, W, 66, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(M, H - 66, 8, 66, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 21); c.drawString(M + 20, H - 38, t)
    if sub:
        c.setFillColor(CORN); c.setFont("Helvetica", 10); c.drawString(M + 20, H - 55, sub)
    if date:
        c.setFillColor(white); c.setFont("Helvetica", 9.5)
        lab = "DATE" if date is True else date
        c.drawRightString(W - M - 118, H - 40, lab)
        c.setStrokeColor(CORN); c.setLineWidth(1); c.line(W - M - 112, H - 42, W - M, H - 42)


def footer(c, W, page):
    c.setFont("Helvetica", 7); c.setFillColor(MUTED)
    c.drawRightString(W - M, 16, "Corn_Can  |  Time-Blocking Planner  |  personal use  |  p. %d" % page)


def label(c, x, y, text, w=None):
    c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 9); c.drawString(x, y, text.upper())
    if w:
        c.setStrokeColor(SAGE); c.setLineWidth(1.2); c.line(x, y - 4, x + w, y - 4)


def lines(c, x, y, w, n, gap, box=False):
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    for i in range(n):
        yy = y - gap * (i + 1)
        if box:
            c.setStrokeColor(DARK); c.setLineWidth(0.8); c.rect(x, yy + 3, 9, 9, stroke=1, fill=0)
            c.setStrokeColor(LINE); c.setLineWidth(0.6); c.line(x + 15, yy, x + w, yy)
        else:
            c.line(x, yy, x + w, yy)
    return y - gap * n


def timeline(c, x, ytop, w, ybot, start=5, end=23, half=True, cols=None):
    """Hour grid. cols: list of column titles to split the writing area."""
    n = (end - start) * (2 if half else 1)
    rh = (ytop - ybot) / n
    lw = 38
    if cols:
        c.setFillColor(SAGE); c.rect(x + lw, ytop, w - lw, 16, stroke=0, fill=1)
        cw = (w - lw) / len(cols)
        c.setFillColor(white); c.setFont("Helvetica-Bold", 8.5)
        for i, t in enumerate(cols):
            c.drawCentredString(x + lw + cw * i + cw / 2, ytop + 5, t.upper())
    for i in range(n):
        y = ytop - rh * i
        full = (not half) or i % 2 == 0
        if full:
            h = start + (i // 2 if half else i)
            c.setFillColor(LIGHT if (h % 2 == 0) else white); c.rect(x, y - rh * (2 if half else 1), lw, rh * (2 if half else 1), stroke=0, fill=1)
            c.setFillColor(DARK); c.setFont("Helvetica-Bold", 8); c.drawRightString(x + lw - 5, y - 10, hl(h))
            c.setStrokeColor(LINE); c.setLineWidth(0.7); c.setDash()
        else:
            c.setStrokeColor(FAINT); c.setLineWidth(0.6); c.setDash(2, 2)
        c.line(x + (0 if full else lw), y, x + w, y)
        c.setDash()
    c.setStrokeColor(LINE); c.setLineWidth(0.7)
    c.line(x, ybot, x + w, ybot); c.line(x + lw, ytop, x + lw, ybot); c.rect(x, ybot, w, ytop - ybot, stroke=1, fill=0)
    if cols:
        cw = (w - lw) / len(cols)
        for i in range(1, len(cols)):
            c.line(x + lw + cw * i, ytop + (16 if cols else 0), x + lw + cw * i, ybot)


def p_cover(c, W, H, page):
    c.setFillColor(DARK); c.rect(0, 0, W, H, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(0, H * 0.42, W, 10, stroke=0, fill=1)
    cx, cy = W / 2, H * 0.68
    # clock + blocks icon
    c.setFillColor(CORN); c.circle(cx, cy, 82, stroke=0, fill=1)
    c.setFillColor(DARK); c.circle(cx, cy, 66, stroke=0, fill=1)
    c.setStrokeColor(CORN); c.setLineWidth(10); c.setLineCap(1)
    c.line(cx, cy, cx, cy + 44); c.line(cx, cy, cx + 32, cy - 14)
    for i, (dx, w_) in enumerate([(-150, 50), (-150, 80), (-150, 36)]):
        c.setFillColor(CORN if i != 1 else white); c.roundRect(cx + dx - 20, cy + 30 - i * 30, w_, 18, 5, stroke=0, fill=1)
        c.roundRect(cx + 120 - (w_ - 36), cy + 30 - i * 30, w_, 18, 5, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 42); c.drawCentredString(W / 2, H * 0.34, "Time-Blocking Planner")
    c.setFillColor(CORN); c.setFont("Helvetica", 14)
    c.drawCentredString(W / 2, H * 0.34 - 30, "Daily Planner  ·  Plan vs Actual  ·  Weekly Time Blocks  ·  Weekly Review")
    c.setFillColor(white); c.setFont("Helvetica", 12)
    c.drawString(W / 2 - 150, H * 0.2, "Name:"); c.setStrokeColor(CORN); c.setLineWidth(1); c.line(W / 2 - 104, H * 0.2 - 2, W / 2 + 150, H * 0.2 - 2)
    c.setFont("Helvetica", 8); c.setFillColor(HexColor("#B8C2C8")); c.drawCentredString(W / 2, 30, "Corn_Can  |  undated  |  print as many pages as you need")


def wrap_draw(c, x, y, text, size, maxw, lead=14, fontname="Helvetica"):
    c.setFont(fontname, size)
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


def p_howto(c, W, H, page):
    header(c, W, H, "How to Use This Planner", "A simple system to give every hour a job", date=False)
    y = H - 100; tw = W - 2 * M
    steps = [
        ("1. Brain dump", "List everything on your mind on the Weekly Priorities page. Getting it out of your head makes it easier to choose."),
        ("2. Pick your Top 3", "Each day, choose the three tasks that would make the day a success. Schedule these first, ideally at your best-energy time."),
        ("3. Block your time", "On the Daily Time-Block page, draw a box across the time slots for each task, meeting or routine. Include breaks, meals, commuting and buffer time."),
        ("4. Batch the small stuff", "Group emails, calls and errands into one or two 'admin' blocks instead of letting them interrupt deep work."),
        ("5. Plan vs Actual", "Use the Plan vs Actual page on a few days to see where your time really goes. It is the fastest way to make better estimates."),
        ("6. Review weekly", "Each week, fill in the Weekly Review: what worked, what took longer than planned, and what to change next week."),
    ]
    for h, t in steps:
        c.setFillColor(CREAM); c.roundRect(M, y - 54, tw, 60, 8, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 12); c.drawString(M + 14, y - 14, h)
        c.setFillColor(TXT); wrap_draw(c, M + 14, y - 31, t, 10, tw - 28, 13)
        y -= 70
    y -= 6
    label(c, M, y, "Optional color code", 160); y -= 22
    c.setFillColor(TXT); c.setFont("Helvetica", 10)
    for i, (sw, t) in enumerate([(CORN, "Deep / focus work"), (SAGE, "Meetings & calls"), (HexColor("#9DB4C0"), "Admin & email"),
                                  (HexColor("#E8A0A0"), "Personal & family"), (HexColor("#B5D6A7"), "Health & exercise"), (LIGHT, "Breaks & buffer")]):
        xx = M + (i % 3) * (tw / 3); yy = y - (i // 3) * 22
        c.setFillColor(sw); c.setStrokeColor(LINE); c.rect(xx, yy - 3, 16, 12, stroke=1, fill=1)
        c.setFillColor(TXT); c.drawString(xx + 24, yy, t)
    y -= 56
    c.setFillColor(MUTED); c.setFont("Helvetica", 9)
    wrap_draw(c, M, y, "Printing tip: choose 'Actual size' or 'Fit to page'. US Letter and A4 versions are both included. Pages are undated – print as many as you need.", 9, tw, 12)
    footer(c, W, page)


def p_daily(c, W, H, page):
    header(c, W, H, "Daily Time-Block Planner", "5 am – 11 pm in 30-minute blocks")
    tw = W - 2 * M; lw = tw * 0.56
    ytop = H - 96; ybot = 40
    c.setFillColor(MUTED); c.setFont("Helvetica-Bold", 8.5); c.drawString(M, ytop + 8, "SCHEDULE")
    timeline(c, M, ytop, lw, ybot, 5, 23, True)
    x = M + lw + 18; w = tw - lw - 18; y = ytop + 8
    c.setFillColor(MUTED); c.setFont("Helvetica-Bold", 8.5); c.drawString(x, y, "M   T   W   T   F   S   S")
    y -= 26
    label(c, x, y, "Top 3 priorities", w); y -= 6
    for i in range(3):
        y -= 26
        c.setFillColor(CORN); c.circle(x + 8, y + 4, 8, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 9); c.drawCentredString(x + 8, y + 1, str(i + 1))
        c.setStrokeColor(LINE); c.setLineWidth(0.6); c.line(x + 22, y - 2, x + w, y - 2)
    y -= 28
    label(c, x, y, "To-do", w)
    y = lines(c, x, y - 4, w, 10, 19, box=True) - 22
    label(c, x, y, "Appointments / calls", w)
    y = lines(c, x, y - 4, w, 3, 19) - 22
    label(c, x, y, "Notes", w)
    nb = (y - 4 - 120) // 19
    y = lines(c, x, y - 4, w, int(max(nb, 2)), 19) - 22
    label(c, x, y, "Today's win", w)
    y = lines(c, x, y - 4, w, 1, 19) - 22
    label(c, x, y, "Water", w * 0.55); label(c, x + w * 0.62, y, "Energy", w * 0.38)
    y -= 22
    for i in range(8):
        c.setStrokeColor(SAGE); c.setLineWidth(0.8); c.roundRect(x + i * (w * 0.55 / 8), y, w * 0.55 / 8 - 4, 12, 3, stroke=1, fill=0)
    for i in range(5):
        c.circle(x + w * 0.62 + 7 + i * 16, y + 6, 6, stroke=1, fill=0)
    footer(c, W, page)


def p_plan_actual(c, W, H, page):
    header(c, W, H, "Plan vs Actual", "Write your plan on the left, then what really happened on the right")
    tw = W - 2 * M
    ytop = H - 110; ybot = 150
    timeline(c, M, ytop, tw, ybot, 6, 23, True, cols=["Plan", "Actual"])
    y = ybot - 22; w = (tw - 20) / 3
    for i, t in enumerate(["What went as planned?", "What took longer?", "Adjust tomorrow"]):
        label(c, M + i * (w + 10), y, t, w)
        lines(c, M + i * (w + 10), y - 4, w, 4, 20)
    footer(c, W, page)


def p_focus(c, W, H, page):
    header(c, W, H, "Focus Session Planner", "Plan focus sessions (e.g. 25 min work + 5 min break) and tick each one off")
    tw = W - 2 * M; y = H - 100
    label(c, M, y, "Main goal for today", tw); y = lines(c, M, y - 4, tw, 1, 22) - 26
    cols = [("Task", 0.44), ("Planned sessions", 0.3), ("Done", 0.1), ("Notes", 0.16)]
    c.setFillColor(SAGE); c.rect(M, y - 20, tw, 20, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 9)
    xx = M
    for h, f in cols:
        c.drawString(xx + 6, y - 14, h.upper()); xx += tw * f
    y -= 20
    rh = 34; n = 12
    for i in range(n):
        if i % 2: c.setFillColor(LIGHT); c.rect(M, y - rh, tw, rh, stroke=0, fill=1)
        xs = M + tw * 0.44
        for k in range(8):
            c.setStrokeColor(SAGE); c.setLineWidth(0.8); c.circle(xs + 14 + k * (tw * 0.3 / 8), y - rh / 2, 6, stroke=1, fill=0)
        xd = M + tw * 0.74
        c.setStrokeColor(DARK); c.rect(xd + tw * 0.05 - 6, y - rh / 2 - 6, 12, 12, stroke=1, fill=0)
        y -= rh
        c.setStrokeColor(LINE); c.setLineWidth(0.5); c.line(M, y, M + tw, y)
    top = H - 100 - 26 - 26 - 20
    xx = M
    for h, f in cols[:-1]:
        xx += tw * f; c.line(xx, top, xx, y)
    c.rect(M, y, tw, top + 20 - y, stroke=1, fill=0)
    y -= 26
    w = (tw - 10) / 2
    label(c, M, y, "Distractions parked for later", w); lines(c, M, y - 4, w, 5, 20)
    label(c, M + w + 10, y, "Sessions completed today", w)
    c.setFillColor(CREAM); c.roundRect(M + w + 10, y - 100, w, 86, 8, stroke=0, fill=1)
    c.setFillColor(MUTED); c.setFont("Helvetica", 9); c.drawString(M + w + 22, y - 30, "Total sessions:")
    c.drawString(M + w + 22, y - 60, "Total focus time:")
    c.setStrokeColor(LINE); c.line(M + w + 110, y - 32, M + 2 * w, y - 32); c.line(M + w + 110, y - 62, M + 2 * w, y - 62)
    footer(c, W, page)


def p_week_grid(c, W, H, page):
    header(c, W, H, "Weekly Time Blocks", "Block out the week at a glance", date="WEEK OF")
    tw = W - 2 * M
    ytop = H - 110; ybot = 40
    timeline(c, M, ytop, tw, ybot, 6, 23, False, cols=[d[:3] for d in DAYS])
    footer(c, W, page)


def p_week_plan(c, W, H, page):
    header(c, W, H, "Weekly Priorities", "Brain dump, choose, then schedule", date="WEEK OF")
    tw = W - 2 * M; y = H - 96
    w = (tw - 14) / 2
    label(c, M, y, "Top 3 goals this week", w)
    yy = y - 6
    for i in range(3):
        yy -= 24
        c.setFillColor(CORN); c.circle(M + 8, yy + 4, 8, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 9); c.drawCentredString(M + 8, yy + 1, str(i + 1))
        c.setStrokeColor(LINE); c.line(M + 22, yy - 2, M + w, yy - 2)
    label(c, M + w + 14, y, "Brain dump", w)
    lines(c, M + w + 14, y - 4, w, 4, 20)
    y = yy - 30
    bh = (y - 40) / 4 - 10
    for i, d in enumerate(DAYS + ["Next week / someday"]):
        col = i % 2; row = i // 2
        x = M + col * (w + 14); top = y - row * (bh + 10)
        c.setFillColor(CREAM); c.roundRect(x, top - bh, w, bh, 8, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 10.5); c.drawString(x + 10, top - 16, d.upper())
        n = int((bh - 26) // 18)
        c.setStrokeColor(LINE); c.setLineWidth(0.6)
        for k in range(n):
            ly = top - 24 - 18 * (k + 1) + 4
            c.setStrokeColor(DARK); c.setLineWidth(0.7); c.rect(x + 10, ly + 3, 8, 8, stroke=1, fill=0)
            c.setStrokeColor(LINE); c.setLineWidth(0.6); c.line(x + 24, ly, x + w - 10, ly)
    footer(c, W, page)


def p_review(c, W, H, page):
    header(c, W, H, "Weekly Review", "15 minutes at the end of the week", date="WEEK OF")
    tw = W - 2 * M; y = H - 96
    w = (tw - 14) / 2
    boxes = [("Wins this week", 6), ("What didn't get done – and why?", 6), ("What took more time than planned?", 6),
             ("Biggest time-wasters", 6), ("What I'll do differently next week", 6), ("Top 3 for next week", 6)]
    for i, (t, n) in enumerate(boxes):
        col = i % 2
        x = M + col * (w + 14)
        if col == 0 and i: y = ynext
        label(c, x, y, t, w)
        yy = lines(c, x, y - 4, w, n, 20)
        if col == 1: ynext = min(yy, ynext0) - 28
        else: ynext0 = yy
    y = ynext
    label(c, M, y, "Rate your week (1 = rough, 5 = great)", tw); y -= 26
    items = ["Focus", "Energy", "Planning accuracy", "Balance", "Overall"]
    cw = tw / len(items)
    for i, t in enumerate(items):
        x = M + i * cw
        c.setFillColor(TXT); c.setFont("Helvetica-Bold", 9); c.drawString(x, y, t)
        for k in range(5):
            c.setStrokeColor(SAGE); c.circle(x + 7 + k * 17, y - 18, 6.5, stroke=1, fill=0)
            c.setFillColor(MUTED); c.setFont("Helvetica", 7); c.drawCentredString(x + 7 + k * 17, y - 20.5, str(k + 1))
    y -= 52
    label(c, M, y, "Hours spent this week (estimate)", tw); y -= 8
    cats = ["Deep work", "Meetings", "Admin", "Learning", "Exercise", "Family / friends", "Rest", "Screens"]
    cw = tw / 4
    for i, t in enumerate(cats):
        x = M + (i % 4) * cw; yy = y - 22 - (i // 4) * 26
        c.setFillColor(TXT); c.setFont("Helvetica", 9.5); c.drawString(x, yy, t)
        c.setStrokeColor(LINE); c.line(x + 80, yy - 2, x + cw - 14, yy - 2)
    footer(c, W, page)


def p_routines(c, W, H, page):
    header(c, W, H, "Routines & Block Templates", "Design your ideal day once, reuse it every day", date=False)
    tw = W - 2 * M; y = H - 96
    w = (tw - 14) / 2
    for col, t in enumerate(["Morning routine", "Evening routine"]):
        x = M + col * (w + 14)
        label(c, x, y, t, w)
        c.setFillColor(MUTED); c.setFont("Helvetica-Bold", 8); c.drawRightString(x + w, y + 12, "MINUTES")
        lines(c, x, y - 4, w, 8, 20, box=True)
    y -= 4 + 8 * 20 + 30
    label(c, M, y, "My ideal day – block template", tw)
    y -= 12
    cols = [("Time", 0.16), ("Block", 0.34), ("Category / color", 0.22), ("Notes", 0.28)]
    c.setFillColor(SAGE); c.rect(M, y - 20, tw, 20, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 9)
    xx = M
    for h, f in cols:
        c.drawString(xx + 6, y - 14, h.upper()); xx += tw * f
    top = y - 20; y = top; rh = 21
    n = int((y - 46) // rh)
    for i in range(n):
        if i % 2: c.setFillColor(LIGHT); c.rect(M, y - rh, tw, rh, stroke=0, fill=1)
        y -= rh
        c.setStrokeColor(LINE); c.setLineWidth(0.5); c.line(M, y, M + tw, y)
    xx = M
    for h, f in cols[:-1]:
        xx += tw * f; c.line(xx, top, xx, y)
    c.rect(M, y, tw, top + 20 - y, stroke=1, fill=0)
    footer(c, W, page)


def build(path, size):
    W, H = size
    c = canvas.Canvas(path, pagesize=size); c.setTitle("Time-Blocking Planner"); c.setAuthor("Corn_Can")
    pages = [p_cover, p_howto, p_daily, p_plan_actual, p_focus, p_week_grid, p_week_plan, p_review, p_routines]
    for i, f in enumerate(pages, 1):
        f(c, W, H, i); c.showPage()
    c.save(); print(path, len(pages), "pages")


base = sys.argv[1]
build(base + "-letter.pdf", letter)
build(base + "-a4.pdf", A4)
