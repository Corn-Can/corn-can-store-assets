"""ADHD-Friendly Daily Planner printable PDF (US Letter & A4), undated."""
import sys
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from _binder_helpers import *

NAME = "ADHD-Friendly Daily Planner"
PAGES = ["Cover", "How to Use", "Brain Dump", "Daily Planner", "Task Breakdown", "Weekly Planner",
         "Weekly Reset Checklist", "Morning & Evening Routines", "Monthly Habit Tracker",
         "Reward & Break Menu", "Appointments & Deadlines", "Done List"]
DAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]


def foot(c, W, page):
    c.setFont("Helvetica", 7); c.setFillColor(MUTED)
    c.drawRightString(W - M, 16, "Corn_Can  |  %s  |  personal use  |  p. %d" % (NAME, page))


def box(c, x, y, w, h, title=None, fill=None, lined=0, gap=18):
    """Rounded box with optional title strip; y is the top edge."""
    if fill:
        c.setFillColor(fill); c.roundRect(x, y - h, w, h, 8, stroke=0, fill=1)
    c.setStrokeColor(SAGE); c.setLineWidth(1); c.roundRect(x, y - h, w, h, 8, stroke=1, fill=0)
    yy = y - 6
    if title:
        c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 9.5); c.drawString(x + 10, y - 16, title.upper())
        yy = y - 22
    if lined:
        c.setStrokeColor(LINE); c.setLineWidth(0.6)
        k = 0
        while yy - gap > y - h + 4:
            yy -= gap; c.line(x + 10, yy, x + w - 10, yy); k += 1
    return y - h


def checkrows(c, x, y, w, n, gap=19, num=False):
    for i in range(n):
        y -= gap
        c.setStrokeColor(SAGE); c.setLineWidth(1); c.rect(x, y - 1, 9, 9, stroke=1, fill=0)
        if num:
            c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 8); c.drawString(x + 14, y, "%d." % (i + 1))
        c.setStrokeColor(LINE); c.setLineWidth(0.6); c.line(x + (28 if num else 16), y - 2, x + w, y - 2)
    return y


def circles(c, x, y, n=5, label_txt=None):
    if label_txt:
        c.setFillColor(TXT); c.setFont("Helvetica-Bold", 8.5); c.drawString(x, y, label_txt); x += c.stringWidth(label_txt, "Helvetica-Bold", 8.5) + 10
    for i in range(n):
        c.setStrokeColor(SAGE); c.setLineWidth(1); c.circle(x + i * 20 + 6, y + 3, 6, stroke=1, fill=0)
        c.setFillColor(SAGE); c.setFont("Helvetica", 6.5); c.drawCentredString(x + i * 20 + 6, y + 1, str(i + 1))
    return x + n * 20


def p_cover(c, W, H, page):
    c.setFillColor(DARK); c.rect(0, 0, W, H, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(0, H * 0.42, W, 10, stroke=0, fill=1)
    # stacked checkbox icon
    cx, cy = W / 2, H * 0.66
    for i in range(3):
        y = cy + 50 - i * 50
        c.setStrokeColor(CORN); c.setLineWidth(5); c.roundRect(cx - 90, y - 16, 32, 32, 6, stroke=1, fill=0)
        c.setFillColor(CORN); c.roundRect(cx - 40, y - 7, 130 - i * 30, 14, 7, stroke=0, fill=1)
        if i < 2:
            p = c.beginPath(); p.moveTo(cx - 84, y); p.lineTo(cx - 76, y - 8); p.lineTo(cx - 62, y + 10)
            c.setLineWidth(5); c.drawPath(p, stroke=1, fill=0)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 36); c.drawCentredString(W / 2, H * 0.34, "ADHD-Friendly Daily Planner")
    c.setFillColor(CORN); c.setFont("Helvetica", 12.5)
    c.drawCentredString(W / 2, H * 0.34 - 30, "Brain dump  ·  Top 3  ·  Task breakdown  ·  Routines  ·  Weekly reset")
    c.setFillColor(white); c.setFont("Helvetica", 12)
    for i, t in enumerate(["Name:", "Started on:"]):
        y = H * 0.2 - i * 26
        c.drawString(W / 2 - 150, y, t); c.setStrokeColor(CORN); c.setLineWidth(1); c.line(W / 2 - 60, y - 2, W / 2 + 150, y - 2)
    c.setFont("Helvetica", 8); c.setFillColor(HexColor("#B8C2C8"))
    c.drawCentredString(W / 2, 30, "Corn_Can  |  undated  |  print the pages you need, as many times as you need")


def p_howto(c, W, H, page):
    header(c, W, H, "How to Use This Planner", "Simple pages, big boxes, fewer decisions. Undated - start any day.")
    steps = [("1. Dump", "Start with the Brain Dump page. Get every task, worry and idea out of your head and onto paper. Don't sort while you write."),
             ("2. Pick 3", "On the Daily Planner, choose only three must-dos from your dump. Circle the one that matters most - if that's all you do, the day still counts."),
             ("3. Shrink it", "If a task feels too big to start, move it to Task Breakdown and split it into tiny steps (5-15 minutes each). Start with step 1 only."),
             ("4. Anchor", "Use the Morning / Afternoon / Evening blocks instead of exact times if a minute-by-minute schedule doesn't work for you."),
             ("5. Reset", "Once a week, do the Weekly Reset and fill in the Weekly Planner. Put appointments and deadlines on their own page so they don't get lost."),
             ("6. Notice wins", "Write finished things on the Done List and pick something from your Reward & Break Menu. Progress is easier to see when it's written down.")]
    y = H - 100
    for t, body in steps:
        c.setFillColor(CORN); c.roundRect(M, y - 6, 92, 22, 6, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawCentredString(M + 46, y + 1, t)
        y = wrap_draw(c, M + 106, y + 2, body, 10.5, W - 2 * M - 110, 14.5) - 12
    y -= 6
    label(c, M, y, "What's inside (%d pages)" % len(PAGES), W - 2 * M); y -= 22
    cw = (W - 2 * M) / 2
    for i, p in enumerate(PAGES):
        col, row = i // 6, i % 6
        c.setFillColor(TXT); c.setFont("Helvetica", 10); c.drawString(M + col * cw, y - row * 16, "p.%d  %s" % (i + 1, p))
    y -= 6 * 16 + 14
    label(c, M, y, "Printing tips", W - 2 * M); y -= 20
    for t in ["Print the whole set once, then reprint the daily, breakdown and weekly pages as needed.",
              "Choose 'Fit to page' or 'Actual size' - both work. Color or black & white both print clearly.",
              "Hole-punch for a binder or keep a stack on a clipboard so today's page is always visible."]:
        y = wrap_draw(c, M + 10, y, "•  " + t, 10, W - 2 * M - 20, 14) - 2
    y -= 10
    wrap_draw(c, M, y, "This planner is an organizing tool for anyone who likes simple, low-pressure pages. It is not a medical product and is not a substitute for professional advice or treatment.",
              8.5, W - 2 * M, 12, "Helvetica-Oblique", MUTED)
    foot(c, W, page)


def p_dump(c, W, H, page):
    header(c, W, H, "Brain Dump", "Write it all down. Sort it later.")
    y = fields(c, M, H - 90, W - 2 * M, [("Date:", "Time I have today:")], 22)
    top = y - 4; gw = (W - 2 * M - 12) / 2; gh = (top - 40 - 12) / 2
    for i, t in enumerate(["To do", "To remember", "Ideas", "On my mind / worries"]):
        col, row = i % 2, i // 2
        box(c, M + col * (gw + 12), top - row * (gh + 12), gw, gh, t, lined=1, gap=19)
    foot(c, W, page)


def p_daily(c, W, H, page):
    header(c, W, H, "Daily Planner", "Three must-dos. Everything else is a bonus.")
    y = fields(c, M, H - 90, W - 2 * M, [("Date:", "Day:")], 22)
    x2 = circles(c, M, y, 5, "Energy:")
    c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 7.5); c.drawString(x2 + 4, y, "(1 = empty, 5 = full)")
    y -= 14
    fw = W - 2 * M
    # Top 3
    bh = 92
    box(c, M, y, fw, bh, "Top 3 must-dos  (star the one that matters most)", fill=CREAM)
    yy = y - 26
    for i in range(3):
        yy -= 20
        c.setFillColor(CORN); c.circle(M + 18, yy + 4, 8, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 9); c.drawCentredString(M + 18, yy + 1, str(i + 1))
        c.setStrokeColor(LINE); c.setLineWidth(0.6); c.line(M + 32, yy - 1, M + fw - 60, yy - 1)
        c.setStrokeColor(SAGE); c.rect(M + fw - 40, yy - 1, 10, 10, stroke=1, fill=0)
    y -= bh + 10
    # Time anchors left, side column right
    lw = fw * 0.6; rw = fw - lw - 12
    ah = (y - 150) / 3
    for i, t in enumerate(["Morning", "Afternoon", "Evening"]):
        box(c, M, y - i * (ah + 6), lw, ah, t, lined=1, gap=18)
    rx = M + lw + 12
    sh = (3 * ah + 12 - 2 * 10) / 3
    box(c, rx, y, rw, sh, "If I have extra time")
    checkrows(c, rx + 10, y - 20, rw - 20, int((sh - 26) // 19))
    box(c, rx, y - sh - 10, rw, sh, "Body basics")
    yy = y - sh - 10 - 36
    for t in ["Water", "Meals", "Movement", "Outside / fresh air", "Wind-down by bedtime"]:
        if yy < y - 2 * sh - 10 + 8: break
        c.setStrokeColor(SAGE); c.rect(rx + 10, yy - 1, 9, 9, stroke=1, fill=0)
        c.setFillColor(TXT); c.setFont("Helvetica", 9); c.drawString(rx + 25, yy, t); yy -= 17
    box(c, rx, y - 2 * (sh + 10), rw, sh, "Don't forget", lined=1, gap=17)
    y = y - 3 * ah - 12 - 12
    hw = (fw - 12) / 2
    box(c, M, y, hw, y - 40, "Small wins today", lined=1, gap=18)
    box(c, M + hw + 12, y, hw, y - 40, "Tomorrow's very first step", lined=1, gap=18)
    foot(c, W, page)


def p_break(c, W, H, page):
    header(c, W, H, "Task Breakdown", "Too big to start? Split it until step 1 feels easy.")
    top = H - 84; bh = (top - 40 - 20) / 3
    for k in range(3):
        y = top - k * (bh + 10)
        box(c, M, y, W - 2 * M, bh)
        fields(c, M + 10, y - 18, W - 2 * M - 20, [("Big task:", "Due:")], 20)
        cols = scale([30, 330, 70, 50], W - 20)
        tx = M + 10; ty = y - 32
        heads = ["#", "Tiny step (5-15 min)", "Minutes", "Done"]
        c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 7.5)
        xx = tx
        for cw, hd in zip(cols, heads):
            c.drawCentredString(xx + cw / 2, ty - 6, hd.upper()); xx += cw
        n = int((ty - 10 - (y - bh + 8)) // 18)
        yy = ty - 10
        for i in range(n):
            yy -= 18
            c.setFillColor(TXT); c.setFont("Helvetica-Bold", 8); c.drawCentredString(tx + cols[0] / 2, yy + 3, str(i + 1))
            c.setStrokeColor(LINE); c.setLineWidth(0.6); c.line(tx + cols[0], yy, tx + cols[0] + cols[1] - 8, yy)
            c.line(tx + cols[0] + cols[1] + 8, yy, tx + cols[0] + cols[1] + cols[2] - 8, yy)
            c.setStrokeColor(SAGE); c.rect(tx + sum(cols[:3]) + cols[3] / 2 - 5, yy, 10, 10, stroke=1, fill=0)
    foot(c, W, page)


def p_week(c, W, H, page):
    header(c, W, H, "Weekly Planner", "One look at the whole week.")
    y = fields(c, M, H - 90, W - 2 * M, [("Week of:", "Main focus this week:")], 22)
    fw = W - 2 * M
    box(c, M, y, fw, 70, "This week's top 3", fill=CREAM)
    checkrows(c, M + 12, y - 18, fw - 24, 3, 16, num=True)
    y -= 80
    gw = (fw - 3 * 10) / 4; gh = (y - 40 - 10) / 2
    for i, d in enumerate(DAYS + ["Notes"]):
        col, row = i % 4, i // 4
        box(c, M + col * (gw + 10), y - row * (gh + 10), gw, gh, d, lined=1, gap=17)
    foot(c, W, page)


RESET = {"Look back": ["What went well this week?", "Move unfinished tasks forward", "Clear the Done List into a win count"],
         "Paper & digital": ["Empty bag / backpack", "Sort mail & papers", "Clear phone notifications", "Clear desktop / downloads", "Inbox to zero (or close)"],
         "Home": ["Laundry washed & put away", "Dishes done", "Quick 10-min tidy", "Take out trash & recycling", "Fridge check"],
         "Plan ahead": ["Check calendar for next 2 weeks", "Fill in the Weekly Planner", "Pick next week's top 3", "Plan meals / grocery list", "Prep clothes & bag for Monday"],
         "Me": ["Bills & money check", "Refill / restock what's low", "Something fun planned", "Rest - you earned it"]}


def p_reset(c, W, H, page):
    header(c, W, H, "Weekly Reset Checklist", "Same steps every week. Cross out the ones you don't need, add your own.")
    y = fields(c, M, H - 90, W - 2 * M, [("Week of:", "Reset day:")], 22)
    fw = W - 2 * M; cw = (fw - 12) / 2
    cols = [M, M + cw + 12]; ys = [y, y]
    for i, (sec, items) in enumerate(RESET.items()):
        k = 0 if ys[0] >= ys[1] else 1
        bh = 30 + (len(items) + 2) * 18
        box(c, cols[k], ys[k], cw, bh, sec)
        yy = ys[k] - 24
        for t in items + ["", ""]:
            yy -= 18
            c.setStrokeColor(SAGE); c.setLineWidth(1); c.rect(cols[k] + 10, yy - 1, 9, 9, stroke=1, fill=0)
            if t:
                c.setFillColor(TXT); c.setFont("Helvetica", 9.5); c.drawString(cols[k] + 25, yy, t)
            else:
                c.setStrokeColor(LINE); c.setLineWidth(0.6); c.line(cols[k] + 25, yy - 2, cols[k] + cw - 10, yy - 2)
        ys[k] -= bh + 10
    yb = min(ys)
    if yb - 40 > 50:
        box(c, M, yb, fw, yb - 40, "Notes for next week", lined=1, gap=18)
    foot(c, W, page)


def routine_grid(c, x, y, w, title_txt, n):
    c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 10); c.drawString(x, y, title_txt.upper())
    y -= 8
    stepw = w * 0.5; dw = (w - stepw) / 7
    c.setFillColor(SAGE); c.rect(x, y - 18, w, 18, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 8)
    c.drawString(x + 6, y - 12.5, "STEP")
    for i, d in enumerate(DAYS):
        c.drawCentredString(x + stepw + dw * i + dw / 2, y - 12.5, d.upper())
    y -= 18
    for r in range(n):
        if r % 2:
            c.setFillColor(LIGHT); c.rect(x, y - 21, w, 21, stroke=0, fill=1)
        c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 8); c.drawString(x + 6, y - 14, "%d." % (r + 1))
        for i in range(7):
            c.setStrokeColor(SAGE); c.setLineWidth(0.8); c.circle(x + stepw + dw * i + dw / 2, y - 10.5, 5, stroke=1, fill=0)
        y -= 21
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    for r in range(n + 1):
        c.line(x, y + 21 * r, x + w, y + 21 * r)
    return y


def p_routine(c, W, H, page):
    header(c, W, H, "Morning & Evening Routines", "Write your steps once. Tick a circle each day you do it.")
    y = fields(c, M, H - 90, W - 2 * M, [("Week of:", "Routine start time:")], 22)
    fw = W - 2 * M
    n = int(((y - 60) / 2 - 40) // 21)
    y = routine_grid(c, M, y - 4, fw, "Morning routine", n)
    y = routine_grid(c, M, y - 26, fw, "Evening routine", n)
    foot(c, W, page)


def p_habits(c, W, H, page):
    header(c, W, H, "Monthly Habit Tracker", "Up to 10 habits. Color a box each day. Missing a day is fine - just keep going.")
    y = fields(c, M, H - 90, W - 2 * M, [("Month:", "Goal for this month:")], 22)
    fw = W - 2 * M; nw = fw * 0.24; dw = (fw - nw) / 31
    rh = min(34, (y - 70) / 11)
    c.setFillColor(SAGE); c.rect(M, y - 18, fw, 18, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 8); c.drawString(M + 6, y - 12.5, "HABIT")
    c.setFont("Helvetica-Bold", 6.5)
    for d in range(31):
        c.drawCentredString(M + nw + dw * d + dw / 2, y - 12.5, str(d + 1))
    y -= 18
    for r in range(10):
        if r % 2:
            c.setFillColor(LIGHT); c.rect(M, y - rh, fw, rh, stroke=0, fill=1)
        y -= rh
    c.setStrokeColor(LINE); c.setLineWidth(0.5)
    for r in range(11):
        c.line(M, y + rh * r, M + fw, y + rh * r)
    for d in range(32):
        c.line(M + nw + dw * d, y, M + nw + dw * d, y + rh * 10)
    c.line(M, y, M, y + rh * 10)
    y -= 26
    label(c, M, y, "Monthly check-in", fw); y -= 6
    hw = (fw - 12) / 2
    box(c, M, y - 6, hw, y - 46, "What helped", lined=1, gap=17)
    box(c, M + hw + 12, y - 6, hw, y - 46, "What to change next month", lined=1, gap=17)
    foot(c, W, page)


def p_reward(c, W, H, page):
    header(c, W, H, "Reward & Break Menu", "Decide your options now, so picking one later takes zero effort.")
    top = H - 84; fw = W - 2 * M; gw = (fw - 12) / 2; gh = (top - 40 - 24) / 3
    secs = [("Quick breaks (5 min)", "e.g. stretch, step outside, a song"), ("Longer breaks (15-30 min)", "e.g. walk, a show episode, call a friend"),
            ("Small rewards", "e.g. favorite drink, new playlist"), ("Big rewards", "e.g. day trip, something you've wanted"),
            ("Get-unstuck starters", "e.g. timer for 10 min, change rooms, body double"), ("Things that drain me (avoid)", "e.g. scrolling before a task")]
    for i, (t, hint) in enumerate(secs):
        col, row = i % 2, i // 2
        x = M + col * (gw + 12); y = top - row * (gh + 12)
        box(c, x, y, gw, gh, t)
        c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 7.5); c.drawString(x + 10, y - 28, hint)
        checkrows(c, x + 10, y - 32, gw - 20, int((gh - 40) // 19))
    foot(c, W, page)


def p_dates(c, W, H, page):
    header(c, W, H, "Appointments & Deadlines", "One place for every date. Set a reminder, then tick it.")
    cols = scale([62, 52, 200, 110, 74, 44], W)
    table(c, M, H - 86, cols, ["Date", "Time", "What", "Where / who", "Reminder set", "Done"], int((H - 86 - 18 - 40) // 22), 22)
    foot(c, W, page)


def p_done(c, W, H, page):
    header(c, W, H, "Done List", "Everything you finished - big or tiny. Proof that you're getting things done.")
    y0 = H - 90; cw = (W - 2 * M) / 2
    n = int((y0 - 40) // 20)
    for i in range(2 * n):
        col, row = i // n, i % n
        x = M + col * cw; y = y0 - (row + 1) * 20
        c.setStrokeColor(SAGE); c.setLineWidth(1); c.rect(x, y, 9, 9, stroke=1, fill=0)
        c.setStrokeColor(LINE); c.setLineWidth(0.6); c.line(x + 16, y, x + cw - 14, y)
    foot(c, W, page)


def build(path, size):
    W, H = size
    c = canvas.Canvas(path, pagesize=size)
    c.setTitle("ADHD-Friendly Daily Planner - Corn_Can"); c.setAuthor("Corn_Can")
    pages = [p_cover, p_howto, p_dump, p_daily, p_break, p_week, p_reset, p_routine, p_habits, p_reward, p_dates, p_done]
    assert len(pages) == len(PAGES)
    for i, fn in enumerate(pages):
        fn(c, W, H, i + 1); c.showPage()
    c.save()


out = sys.argv[1]
build(out + "/adhd-friendly-daily-planner-letter.pdf", letter)
build(out + "/adhd-friendly-daily-planner-a4.pdf", A4)
print("ok")
