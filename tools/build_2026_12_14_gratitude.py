"""Daily Gratitude Journal printable PDF (US Letter & A4), undated."""
import sys
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from _binder_helpers import *

NAME = "Daily Gratitude Journal"
PAGES = ["Cover", "How to Use (this page)", "My Why & Intentions", "Daily Page (1 day per page)",
         "Daily Pages (2 days per page)", "Weekly Reflection", "Monthly Mood & Gratitude Tracker",
         "Monthly Reflection", "60 Gratitude & Reflection Prompts", "100 Good Things List",
         "Letter to Future Me", "Notes"]


def foot(c, W, page):
    c.setFont("Helvetica", 7); c.setFillColor(MUTED)
    c.drawRightString(W - M, 16, "Corn_Can  |  %s  |  personal use  |  p. %d" % (NAME, page))


def ruled(c, x, y, w, n, gap=20):
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    for _ in range(n):
        y -= gap; c.line(x, y, x + w, y)
    return y


def numbered(c, x, y, w, n, gap=22):
    for i in range(n):
        y -= gap
        c.setFillColor(CORN); c.circle(x + 7, y + 4, 7, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 8); c.drawCentredString(x + 7, y + 1.5, str(i + 1))
        c.setStrokeColor(LINE); c.setLineWidth(0.6); c.line(x + 20, y, x + w, y)
    return y


def moods(c, x, y, size=11):
    c.setFillColor(TXT); c.setFont("Helvetica-Bold", 8.5); c.drawString(x, y, "Mood:")
    xx = x + 36
    for i, m in enumerate(["1", "2", "3", "4", "5"]):
        c.setStrokeColor(SAGE); c.setLineWidth(1); c.circle(xx + i * 26, y + 3, size / 1.4, stroke=1, fill=0)
        c.setFillColor(SAGE); c.setFont("Helvetica", 7.5); c.drawCentredString(xx + i * 26, y + 0.5, m)
    c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 7); c.drawString(xx + 5 * 26 - 6, y, "(1 = low, 5 = great)")


def p_cover(c, W, H, page):
    c.setFillColor(DARK); c.rect(0, 0, W, H, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(0, H * 0.42, W, 10, stroke=0, fill=1)
    cx, cy = W / 2, H * 0.66
    # simple sun icon
    c.setFillColor(CORN); c.circle(cx, cy, 52, stroke=0, fill=1)
    c.setStrokeColor(CORN); c.setLineWidth(6)
    import math
    for k in range(12):
        a = k * math.pi / 6
        c.line(cx + 70 * math.cos(a), cy + 70 * math.sin(a), cx + 96 * math.cos(a), cy + 96 * math.sin(a))
    c.setFillColor(white); c.setFont("Helvetica-Bold", 40); c.drawCentredString(W / 2, H * 0.34, "Daily Gratitude Journal")
    c.setFillColor(CORN); c.setFont("Helvetica", 13)
    c.drawCentredString(W / 2, H * 0.34 - 32, "Gratitude  ·  Daily intention  ·  Reflection  ·  Mood tracker  ·  Prompts")
    c.setFillColor(white); c.setFont("Helvetica", 12)
    for i, t in enumerate(["Name:", "Started on:"]):
        y = H * 0.2 - i * 26
        c.drawString(W / 2 - 150, y, t); c.setStrokeColor(CORN); c.setLineWidth(1); c.line(W / 2 - 60, y - 2, W / 2 + 150, y - 2)
    c.setFont("Helvetica", 8); c.setFillColor(HexColor("#B8C2C8"))
    c.drawCentredString(W / 2, 30, "Corn_Can  |  undated  |  print the pages you need, as many times as you need")


def p_howto(c, W, H, page):
    header(c, W, H, "How to Use This Journal", "A few minutes a day. No dates, so you can start any time.")
    steps = [("1. Print", "Print the whole set once. Then reprint the daily, weekly and monthly pages as often as you like. Hole-punch them for a binder, or staple a month together."),
             ("2. Start", "Fill in 'My Why & Intentions' so you remember why you began."),
             ("3. Daily", "Pick the full-page daily layout or the 2-days-per-page layout. Morning: write today's intention. Evening: three things you're grateful for, the best part of the day and your mood."),
             ("4. Weekly", "Once a week, use the Weekly Reflection page to look back at your daily pages."),
             ("5. Monthly", "Color or number one box a day on the Mood & Gratitude Tracker, then do the Monthly Reflection at the end of the month."),
             ("6. Stuck?", "Use one of the 60 prompts, or add to your 100 Good Things list. Short, specific answers work fine.")]
    y = H - 100
    for t, body in steps:
        c.setFillColor(CORN); c.roundRect(M, y - 6, 92, 22, 6, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawCentredString(M + 46, y + 1, t)
        y = wrap_draw(c, M + 106, y + 2, body, 10.5, W - 2 * M - 110, 14.5) - 12
    y -= 8
    label(c, M, y, "What's inside (%d pages)" % len(PAGES), W - 2 * M); y -= 24
    half = (len(PAGES) + 1) // 2
    for i, t in enumerate(PAGES):
        col, row = i // half, i % half
        xx = M + col * (W - 2 * M) / 2; yy = y - row * 18
        c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 9.5); c.drawString(xx, yy, "%2d" % (i + 1))
        c.setFillColor(TXT); c.setFont("Helvetica", 9.5); c.drawString(xx + 20, yy, t)
    y -= half * 18 + 18
    y = wrap_draw(c, M, y, "Tip: be specific. 'The warm coffee my partner made before I woke up' is easier to remember (and feel) than 'my family'. It's fine to repeat things.", 9.5, W - 2 * M, 13, "Helvetica-Oblique", MUTED)
    y -= 6
    wrap_draw(c, M, y, "This journal is a personal reflection tool. It isn't therapy or medical advice; if you're struggling, please reach out to someone you trust or a qualified professional.", 8.5, W - 2 * M, 12, "Helvetica-Oblique", MUTED)
    foot(c, W, page)


def p_why(c, W, H, page):
    header(c, W, H, "My Why & Intentions", "Come back to this page when you lose momentum.")
    y = H - 96
    for lab, n in [("Why I'm starting a gratitude journal", 4), ("What I want to notice more of", 4),
                   ("How I want to feel at the end of this journal", 3), ("When & where I'll write (habit plan)", 2)]:
        label(c, M, y, lab, W - 2 * M); y = ruled(c, M, y - 4, W - 2 * M, n, 22) - 26
    label(c, M, y, "Three words for this season of my life", W - 2 * M); y -= 30
    bw = (W - 2 * M - 40) / 3
    for k in range(3):
        c.setStrokeColor(SAGE); c.setLineWidth(1); c.roundRect(M + k * (bw + 20), y - 30, bw, 44, 8, stroke=1, fill=0)
    y -= 66
    label(c, M, y, "My commitment", W - 2 * M); y -= 22
    c.setFillColor(TXT); c.setFont("Helvetica", 10.5)
    c.drawString(M, y, "I will write ______ minutes a day, ______ days a week, starting on ______________.")
    y -= 30
    fields(c, M, y, W - 2 * M, [("Signed:", "Date:")], 22)
    foot(c, W, page)


def day_block(c, W, ytop, compact=False, H=792):
    x, w = M, W - 2 * M
    y = fields(c, x, ytop, w, [("Date:", "Day:")], 22)
    moods(c, x, y + 2); y -= 22
    gap = (20 if H < 800 else 23) if compact else (25 if H < 800 else 28)
    label(c, x, y, "Today's intention", w); y = ruled(c, x, y - 2, w, 1 if compact else 2, gap) - 20
    label(c, x, y, "3 things I'm grateful for", w); y = numbered(c, x, y - 2, w, 3, gap) - 20
    if not compact:
        label(c, x, y, "Why they matter to me", w); y = ruled(c, x, y - 2, w, 2, gap) - 20
    label(c, x, y, "Best part of today", w); y = ruled(c, x, y - 2, w, 1 if compact else 2, gap) - 20
    label(c, x, y, "Something kind I did / someone did for me", w); y = ruled(c, x, y - 2, w, 1 if compact else 2, gap) - 20
    if not compact:
        label(c, x, y, "Something I learned or let go of today", w); y = ruled(c, x, y - 2, w, 2, gap) - 20
        label(c, x, y, "Tomorrow I'm looking forward to", w); y = ruled(c, x, y - 2, w, 2, gap) - 20
        label(c, x, y, "Small wins / habits", w); y -= 20
        checklist(c, x + 4, y, w, ["Water", "Moved my body", "Time outside", "Screen-free hour", "Read", "Slept well"], 3, 18, 9)
    else:
        label(c, x, y, "Tomorrow I'm looking forward to", w); y = ruled(c, x, y - 2, w, 1, gap) - 20
    return y


def p_daily(c, W, H, page):
    header(c, W, H, "Daily Gratitude", "Morning: intention. Evening: gratitude and reflection.")
    day_block(c, W, H - 96, False, H)
    foot(c, W, page)


def p_daily2(c, W, H, page):
    header(c, W, H, "Daily Gratitude  -  2 days", "A shorter layout when you only have a couple of minutes.")
    mid = (H - 66) / 2 + 12
    day_block(c, W, H - 92, True, H)
    c.setStrokeColor(CORN); c.setLineWidth(1.5); c.setDash(4, 3); c.line(M, mid, W - M, mid); c.setDash()
    day_block(c, W, mid - 22, True, H)
    foot(c, W, page)


def p_week(c, W, H, page):
    header(c, W, H, "Weekly Reflection", "Look back at your daily pages before you start.")
    y = fields(c, M, H - 94, W - 2 * M, [("Week of:", "Overall week (1-5):")], 22)
    label(c, M, y, "Mood this week", W - 2 * M); y -= 22
    bw = (W - 2 * M) / 7
    for k, d in enumerate(["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]):
        c.setStrokeColor(LINE); c.setLineWidth(0.7); c.rect(M + k * bw, y - 30, bw, 44, stroke=1, fill=0)
        c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 8.5); c.drawCentredString(M + k * bw + bw / 2, y + 4, d)
    y -= 56
    G = 25 if H < 800 else 28
    for lab, n in [("The 3 best moments of my week", 3), ("People I'm grateful for this week (and why)", 3),
                   ("Something that was hard - and what helped", 3), ("What I learned about myself", 2),
                   ("One thing I want to do more of next week", 2), ("A thank-you I want to send", 1)]:
        label(c, M, y, lab, W - 2 * M)
        y = (numbered(c, M, y - 2, W - 2 * M, n, G) if lab.startswith("The 3") else ruled(c, M, y - 2, W - 2 * M, n, G)) - 22
    foot(c, W, page)


def p_tracker(c, W, H, page):
    header(c, W, H, "Monthly Mood & Gratitude Tracker", "One line a day: your mood and one good thing.")
    y = fields(c, M, H - 94, W - 2 * M, [("Month:", "Year:", "Color key: 1 ___ 2 ___ 3 ___ 4 ___ 5 ___")], 22)
    cw = scale([30, 90, 420], W)
    rh = min(17.5, (y - 4 - 18 - 40) / 31)
    yb = table(c, M, y - 4, cw, ["Day", "Mood 1 2 3 4 5", "One good thing"], 31, rh, [str(i) for i in range(1, 32)])
    # mood bubbles
    for i in range(31):
        yy = y - 4 - 18 - rh * i - rh / 2
        for k in range(5):
            c.setStrokeColor(SAGE); c.setLineWidth(0.7); c.circle(M + cw[0] + 15 + k * 15, yy, 4.2, stroke=1, fill=0)
    foot(c, W, page)


def p_month(c, W, H, page):
    header(c, W, H, "Monthly Reflection", "Read your tracker and weekly pages first.")
    y = fields(c, M, H - 94, W - 2 * M, [("Month:", "Days I journaled:", "Average mood:")], 22)
    G = 24 if H < 800 else 27
    for lab, n, num in [("Highlights of the month", 5, True), ("What I'm most grateful for this month", 3, False),
                        ("Patterns I noticed (what lifted my mood, what drained it)", 3, False),
                        ("Something I'm proud of", 2, False), ("What I'll let go of", 2, False),
                        ("Intentions for next month", 3, True)]:
        label(c, M, y, lab, W - 2 * M)
        y = (numbered(c, M, y - 2, W - 2 * M, n, G) if num else ruled(c, M, y - 2, W - 2 * M, n, G)) - 22
    foot(c, W, page)


PROMPTS = [
    "A small thing that made me smile today.", "Someone who helped me this week, and how.", "A place where I feel calm.",
    "A skill I have that I'm thankful for.", "Something I own that makes life easier.", "A memory that still makes me laugh.",
    "A challenge that taught me something.", "A meal I'm grateful for and who made it.", "Something about my body I appreciate.",
    "A friend I'm glad I met - how did we meet?", "A song that lifts my mood.", "Something in nature I noticed recently.",
    "A teacher or mentor who shaped me.", "A comfort I usually take for granted.", "Something I'm looking forward to.",
    "A mistake that turned out fine.", "A book, show or podcast that changed my thinking.", "A kind word someone said to me.",
    "Something about my home I love.", "A tradition I'm thankful for.", "Something I did this week that I'm proud of.",
    "A smell that brings back a good memory.", "Someone I haven't thanked yet - what would I say?", "A part of my daily routine I enjoy.",
    "A risk I'm glad I took.", "A simple pleasure I enjoyed today.", "Something that went better than expected.",
    "A quality I admire in someone close to me.", "A lesson from a hard time.", "Technology I'm grateful for.",
    "An opportunity I have that others might not.", "A place I've traveled and what I loved about it.", "A childhood memory I treasure.",
    "Something that made today easier.", "A stranger who was kind to me.", "A way I've grown in the last year.",
    "A photo I love and the story behind it.", "Something I'm getting better at.", "A season I love and why.",
    "A moment I felt truly rested.", "Something I learned today.", "A boundary I'm glad I set.",
    "A coworker or classmate I appreciate.", "Something funny that happened recently.", "A hobby that brings me joy.",
    "A time someone believed in me.", "Something I'm grateful for about this exact moment.", "A problem I solved.",
    "A family member I'm thankful for and why.", "Words of advice that stuck with me.", "Something beautiful I saw this week.",
    "A goal I reached, big or small.", "A habit that's good for me.", "Someone who makes me feel understood.",
    "A cozy moment from this week.", "Something I can do today that I couldn't do a year ago.", "A local place I'm glad exists.",
    "A pet or animal that brightened my day.", "Something I'm grateful for that money can't buy.", "What I'd tell myself one year ago.",
]


def p_prompts(c, W, H, page):
    header(c, W, H, "60 Gratitude & Reflection Prompts", "Use one when you're stuck. Tick it off when you've used it.")
    assert len(PROMPTS) == 60
    y0 = H - 92; cw = (W - 2 * M) / 2
    lh = min(20.5, (y0 - 40) / 30)
    for i, p in enumerate(PROMPTS):
        col, row = i // 30, i % 30
        x = M + col * cw; y = y0 - row * lh
        c.setStrokeColor(SAGE); c.setLineWidth(0.8); c.rect(x, y - 2, 8, 8, stroke=1, fill=0)
        c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 8); c.drawString(x + 12, y, "%d." % (i + 1))
        c.setFillColor(TXT); c.setFont("Helvetica", 8.4); c.drawString(x + 28, y, p)
    foot(c, W, page)


def p_100(c, W, H, page):
    header(c, W, H, "100 Good Things", "Big or tiny. Add one whenever something good happens.")
    y0 = H - 90; cw = (W - 2 * M) / 2
    lh = (y0 - 36) / 50
    c.setStrokeColor(LINE); c.setLineWidth(0.5)
    for i in range(100):
        col, row = i // 50, i % 50
        x = M + col * cw; y = y0 - (row + 1) * lh
        c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 7); c.drawRightString(x + 16, y + 2, str(i + 1))
        c.line(x + 20, y, x + cw - 14, y)
    foot(c, W, page)


def p_letter(c, W, H, page):
    header(c, W, H, "Letter to Future Me", "Write it now. Read it in 3, 6 or 12 months.")
    y = fields(c, M, H - 94, W - 2 * M, [("Written on:", "Open on:")], 22)
    c.setFillColor(TXT); c.setFont("Helvetica-Oblique", 11); c.drawString(M, y - 6, "Dear future me,")
    ruled(c, M, y - 10, W - 2 * M, int((y - 10 - 70) // 22), 22)
    foot(c, W, page)


def p_notes(c, W, H, page):
    header(c, W, H, "Notes", "Quotes, ideas, things you want to remember.")
    lines(c, H - 96, W, 40, 22)
    foot(c, W, page)


def build(path, size):
    W, H = size
    c = canvas.Canvas(path, pagesize=size)
    c.setTitle("Daily Gratitude Journal - Corn_Can"); c.setAuthor("Corn_Can")
    pages = [p_cover, p_howto, p_why, p_daily, p_daily2, p_week, p_tracker, p_month, p_prompts, p_100, p_letter, p_notes]
    assert len(pages) == len(PAGES)
    for i, fn in enumerate(pages):
        fn(c, W, H, i + 1); c.showPage()
    c.save()


out = sys.argv[1]
build(out + "/gratitude-journal-letter.pdf", letter)
build(out + "/gratitude-journal-a4.pdf", A4)
print("ok")
