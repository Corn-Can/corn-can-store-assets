"""2026 Year in Review & 2027 Goal Setting Workbook (printable PDF, US Letter & A4)."""
import sys
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.colors import HexColor, white

DARK = HexColor("#2F3E46"); CORN = HexColor("#F2C14E"); CREAM = HexColor("#FFF6DD")
LINE = HexColor("#C9CED6"); MUTED = HexColor("#6B7280"); SAGE = HexColor("#52796F"); LIGHT = HexColor("#F3F4F6")
M = 36
MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]


def header(c, W, H, t, sub=None):
    c.setFillColor(DARK); c.rect(0, H - 70, W, 70, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(M, H - 70, 8, 70, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 22); c.drawString(M + 20, H - 45, t)
    if sub:
        c.setFillColor(CORN); c.setFont("Helvetica", 10.5); c.drawRightString(W - M, H - 43, sub)


def footer(c, W, n):
    c.setFont("Helvetica", 7); c.setFillColor(MUTED)
    c.drawRightString(W - M, 18, f"Corn_Can  |  Year in Review & Goal Setting Workbook  |  page {n}  |  personal use")


def lines(c, x1, x2, ytop, ybot, gap=20):
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    y = ytop - gap
    while y >= ybot:
        c.line(x1, y, x2, y); y -= gap


def boxq(c, x, ytop, w, h, q, gap=20, fill=None):
    c.setStrokeColor(LINE); c.setLineWidth(0.9)
    if fill:
        c.setFillColor(fill); c.roundRect(x, ytop - h, w, h, 6, stroke=1, fill=1)
    else:
        c.roundRect(x, ytop - h, w, h, 6, stroke=1, fill=0)
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 10.5); c.drawString(x + 10, ytop - 17, q)
    lines(c, x + 10, x + w - 10, ytop - 22, ytop - h + 8, gap)


def stack(c, W, ytop, ybot, qs, gap=20, sp=10):
    h = (ytop - ybot - sp * (len(qs) - 1)) / len(qs)
    for i, q in enumerate(qs):
        boxq(c, M, ytop - i * (h + sp), W - 2 * M, h, q, gap)


def grid(c, W, ytop, ybot, qs, cols=2, gap=20, sp=10):
    rows = (len(qs) + cols - 1) // cols
    w = (W - 2 * M - sp * (cols - 1)) / cols; h = (ytop - ybot - sp * (rows - 1)) / rows
    for i, q in enumerate(qs):
        boxq(c, M + (i % cols) * (w + sp), ytop - (i // cols) * (h + sp), w, h, q, gap)


def check(c, x, y, s=9):
    c.setStrokeColor(LINE); c.setLineWidth(0.9); c.roundRect(x, y, s, s, 2, stroke=1, fill=0)


def p_cover(c, W, H):
    c.setFillColor(DARK); c.rect(0, 0, W, H, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(M, H * 0.38, 10, H * 0.34, stroke=0, fill=1)
    c.setFillColor(CORN); c.setFont("Helvetica-Bold", 16); c.drawString(M + 30, H * 0.68, "PRINTABLE WORKBOOK")
    c.setFillColor(white); c.setFont("Helvetica-Bold", 44)
    c.drawString(M + 30, H * 0.61, "2026 Year in Review")
    c.drawString(M + 30, H * 0.61 - 54, "& 2027 Goals")
    c.setFont("Helvetica", 15); c.setFillColor(CREAM)
    c.drawString(M + 30, H * 0.61 - 100, "Reflect on the year. Choose what matters.")
    c.drawString(M + 30, H * 0.61 - 122, "Make a plan you can actually follow.")
    c.setFont("Helvetica", 12); c.setFillColor(CORN)
    c.drawString(M + 30, H * 0.42, "Name: ______________________________")
    c.setFillColor(CORN); c.roundRect(M, 40, 22, 22, 6, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 16); c.drawString(M + 32, 45, "Corn_Can")


def p_howto(c, W, H, n):
    header(c, W, H, "How to Use This Workbook", "Set aside 1–2 quiet hours")
    steps = [("1. Look back (pages 3–5)", "Flip through your calendar, photos and bank statements first. Write down highlights by month, then answer the reflection questions honestly – there are no wrong answers."),
             ("2. Rate your life areas (page 6)", "Score each area from 1 to 10 for 2026, then choose a realistic target score for the end of 2027. The biggest gaps show where to focus."),
             ("3. Decide (pages 7–8)", "Choose what to let go of, keep and start. Pick a word of the year and describe how you want 2027 to feel."),
             ("4. Set goals (pages 9–12)", "List up to 6 goals, then break your top 3 into action plans with clear first steps, milestones and possible obstacles. Print extra copies of the action plan if you need more."),
             ("5. Plan the year (pages 13–14)", "Spread goals across four quarters and twelve months so you are not trying to do everything in January."),
             ("6. Follow through (pages 15–17)", "Track up to 10 habits each month and use the quarterly check-in at the end of each quarter (print 4 copies). Finish with the year-end review in December 2027.")]
    y = H - 110
    for t, d in steps:
        c.setFillColor(SAGE); c.roundRect(M, y - 74, W - 2 * M, 74, 6, stroke=0, fill=1)
        c.setFillColor(white); c.setFont("Helvetica-Bold", 13); c.drawString(M + 14, y - 22, t)
        c.setFont("Helvetica", 10.5)
        words, line, yy = d.split(), "", y - 40
        for w in words:
            if c.stringWidth(line + " " + w, "Helvetica", 10.5) > W - 2 * M - 30:
                c.drawString(M + 14, yy, line); yy -= 14; line = w
            else:
                line = (line + " " + w).strip()
        c.drawString(M + 14, yy, line)
        y -= 86
    c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 9.5)
    c.drawString(M, y - 10, "Tip: print single-sided so you can lay pages side by side. Pages fit both US Letter and A4 (choose the matching PDF).")
    footer(c, W, n)


def p_months(c, W, H, n):
    header(c, W, H, "2026 Month by Month", "Highlights, memories & milestones")
    top = H - 90; bot = 40; cols, rows = 3, 4; sp = 8
    w = (W - 2 * M - sp * 2) / cols; h = (top - bot - sp * 3) / rows
    for i, m in enumerate(MONTHS):
        x = M + (i % cols) * (w + sp); yt = top - (i // cols) * (h + sp)
        c.setStrokeColor(LINE); c.roundRect(x, yt - h, w, h, 6, stroke=1, fill=0)
        c.setFillColor(CREAM); c.roundRect(x, yt - 22, w, 22, 6, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 10.5); c.drawString(x + 8, yt - 15, m)
        lines(c, x + 8, x + w - 8, yt - 24, yt - h + 6, 18)
    footer(c, W, n)


def p_reflect1(c, W, H, n):
    header(c, W, H, "Looking Back on 2026", "Part 1 – what happened")
    grid(c, W, H - 90, 40, ["My biggest wins this year", "Things I'm proud of (big or small)",
                            "Challenges I faced", "How I handled them",
                            "Best memories & moments", "People who made a difference"])
    footer(c, W, n)


def p_reflect2(c, W, H, n):
    header(c, W, H, "Looking Back on 2026", "Part 2 – what I learned")
    stack(c, W, H - 90, 40, ["The most important lessons I learned", "What drained my energy – and what gave me energy",
                             "Something I would do differently", "If 2026 were a book chapter, its title would be..."])
    footer(c, W, n)


AREAS = ["Health & Fitness", "Money & Finances", "Career / Work / School", "Relationships & Family",
         "Friends & Social Life", "Personal Growth & Learning", "Fun, Hobbies & Rest", "Home & Environment"]


def p_wheel(c, W, H, n):
    header(c, W, H, "Life Areas Check-In", "Rate 1 (low) to 10 (great)")
    y = H - 100
    tw = W - 2 * M; c1 = tw * 0.30; cs = (tw - c1 - 150) / 10
    c.setFillColor(SAGE); c.rect(M, y - 22, tw, 22, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 9.5); c.drawString(M + 6, y - 15, "Life area")
    for k in range(10):
        c.drawCentredString(M + c1 + cs * k + cs / 2, y - 15, str(k + 1))
    c.drawCentredString(M + c1 + cs * 10 + 37, y - 15, "2027 target")
    c.drawCentredString(M + c1 + cs * 10 + 112, y - 15, "Gap")
    y -= 22; rh = 34
    for i, a in enumerate(AREAS):
        if i % 2 == 0:
            c.setFillColor(LIGHT); c.rect(M, y - rh, tw, rh, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 10); c.drawString(M + 6, y - rh / 2 - 3.5, a)
        for k in range(10):
            c.setStrokeColor(LINE); c.circle(M + c1 + cs * k + cs / 2, y - rh / 2, 7, stroke=1, fill=0)
        c.setStrokeColor(LINE); c.roundRect(M + c1 + cs * 10 + 12, y - rh + 7, 50, rh - 14, 4, stroke=1, fill=0)
        c.roundRect(M + c1 + cs * 10 + 87, y - rh + 7, 50, rh - 14, 4, stroke=1, fill=0)
        y -= rh
    c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 9)
    c.drawString(M, y - 14, "Circle your 2026 score in each row, write a realistic end-of-2027 target, then the gap (target minus score).")
    stack(c, W, y - 28, 40, ["The 2–3 areas with the biggest gap – and why they matter to me", "What a '10' would look like in my top area"])
    footer(c, W, n)


def p_letgo(c, W, H, n):
    header(c, W, H, "Let Go · Keep · Start", "Clear space for the new year")
    grid(c, W, H - 90, 210, ["Let go of", "Keep doing", "Start doing"], cols=3)
    stack(c, W, 200, 40, ["Habits, commitments or things I'm saying 'no' to in 2027"])
    footer(c, W, n)


def p_vision(c, W, H, n):
    header(c, W, H, "My 2027 Vision", "How I want the year to feel")
    y = H - 100
    c.setStrokeColor(CORN); c.setLineWidth(2); c.roundRect(M, y - 90, W - 2 * M, 90, 8, stroke=1, fill=0)
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 12); c.drawCentredString(W / 2, y - 22, "My word of the year")
    c.setStrokeColor(LINE); c.setLineWidth(0.8); c.line(W / 2 - 140, y - 66, W / 2 + 140, y - 66)
    grid(c, W, y - 104, 40, ["Three words that describe how I want 2027 to feel", "By December 2027, I will be...",
                              "A typical great day in 2027 looks like...", "What I want more of / less of"])
    footer(c, W, n)


def p_goals(c, W, H, n):
    header(c, W, H, "2027 Goals Overview", "Up to 6 goals – fewer is fine")
    top = H - 90; bot = 40; sp = 8; h = (top - bot - sp * 5) / 6
    for i in range(6):
        yt = top - i * (h + sp)
        c.setStrokeColor(LINE); c.setLineWidth(0.9); c.roundRect(M, yt - h, W - 2 * M, h, 6, stroke=1, fill=0)
        c.setFillColor(SAGE); c.roundRect(M, yt - h, 34, h, 6, stroke=0, fill=1)
        c.setFillColor(white); c.setFont("Helvetica-Bold", 18); c.drawCentredString(M + 17, yt - h / 2 - 6, str(i + 1))
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 9.5)
        x = M + 46
        c.drawString(x, yt - 16, "Goal:"); c.setStrokeColor(LINE); c.line(x + 30, yt - 18, W - M - 170, yt - 18)
        c.drawString(W - M - 160, yt - 16, "Life area:"); c.line(W - M - 110, yt - 18, W - M - 10, yt - 18)
        c.drawString(x, yt - 40, "Why it matters:"); c.line(x + 76, yt - 42, W - M - 10, yt - 42)
        c.drawString(x, yt - 64, "Done when:"); c.line(x + 56, yt - 66, W - M - 170, yt - 66)
        c.drawString(W - M - 160, yt - 64, "Target date:"); c.line(W - M - 98, yt - 66, W - M - 10, yt - 66)
        c.drawString(x, yt - 88, "Priority:")
        for k, lab in enumerate(["High", "Medium", "Low"]):
            check(c, x + 50 + k * 70, yt - 90); c.setFont("Helvetica", 9.5); c.drawString(x + 63 + k * 70, yt - 88, lab); c.setFont("Helvetica-Bold", 9.5)
    footer(c, W, n)


def p_action(c, W, H, n, k):
    header(c, W, H, f"Goal Action Plan #{k}", "Turn a goal into next steps")
    y = H - 98
    for lab in ["Goal:", "Done when (measurable):", "Target date:"]:
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 10.5); c.drawString(M, y, lab)
        c.setStrokeColor(LINE); c.line(M + c.stringWidth(lab, "Helvetica-Bold", 10.5) + 6, y - 2, W - M, y - 2); y -= 22
    y -= 4
    c.setFillColor(SAGE); tw = W - 2 * M; c.rect(M, y - 20, tw, 20, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 9.5)
    cw = [tw * 0.08, tw * 0.62, tw * 0.18, tw * 0.12]
    for lab, xx in zip(["#", "Action step / milestone", "By when", "Done"], [M, M + cw[0], M + cw[0] + cw[1], M + cw[0] + cw[1] + cw[2]]):
        c.drawString(xx + 6, y - 14, lab)
    y -= 20; rh = 22
    for i in range(10):
        if i % 2 == 0:
            c.setFillColor(LIGHT); c.rect(M, y - rh, tw, rh, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica", 9.5); c.drawString(M + 8, y - 14, str(i + 1))
        check(c, M + tw - cw[3] / 2 - 4, y - 15)
        c.setStrokeColor(LINE); c.setLineWidth(0.4); c.line(M, y - rh, M + tw, y - rh); y -= rh
    grid(c, W, y - 12, 40, ["Possible obstacles", "How I'll handle them", "Support / resources I need", "My first step this week"])
    footer(c, W, n)


def p_quarters(c, W, H, n):
    header(c, W, H, "2027 Quarterly Plan", "Spread your goals across the year")
    grid(c, W, H - 90, 40, ["Q1 · January – March", "Q2 · April – June", "Q3 · July – September", "Q4 · October – December"], gap=19)
    footer(c, W, n)


def p_monthly(c, W, H, n):
    header(c, W, H, "2027 Monthly Focus", "One or two priorities per month")
    top = H - 90; bot = 40; sp = 6; rh = (top - bot - sp * 11) / 12
    for i, m in enumerate(MONTHS):
        yt = top - i * (rh + sp)
        c.setFillColor(SAGE); c.roundRect(M, yt - rh, 90, rh, 5, stroke=0, fill=1)
        c.setFillColor(white); c.setFont("Helvetica-Bold", 10.5); c.drawString(M + 8, yt - rh / 2 - 4, m)
        c.setStrokeColor(LINE); c.roundRect(M + 96, yt - rh, W - 2 * M - 96, rh, 5, stroke=1, fill=0)
        c.line(M + 106, yt - rh / 2, W - M - 10, yt - rh / 2)
    footer(c, W, n)


def p_habits(c, W, H, n):
    header(c, W, H, "Monthly Habit Tracker", "Print one per month")
    y = H - 100
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawString(M, y, "Month:")
    c.setStrokeColor(LINE); c.line(M + 44, y - 2, M + 200, y - 2)
    y -= 18
    tw = W - 2 * M; c1 = tw * 0.25; cs = (tw - c1 - 30) / 31
    c.setFillColor(SAGE); c.rect(M, y - 18, tw, 18, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 8.5); c.drawString(M + 6, y - 12, "Habit")
    c.setFont("Helvetica-Bold", 6.5)
    for d in range(31):
        c.drawCentredString(M + c1 + cs * d + cs / 2, y - 12, str(d + 1))
    c.drawCentredString(M + tw - 15, y - 12, "Total")
    y -= 18; rh = 30
    for i in range(10):
        if i % 2 == 0:
            c.setFillColor(LIGHT); c.rect(M, y - rh, tw, rh, stroke=0, fill=1)
        for d in range(31):
            check(c, M + c1 + cs * d + cs / 2 - 4, y - rh / 2 - 4, 8)
        c.setStrokeColor(LINE); c.setLineWidth(0.4); c.line(M, y - rh, M + tw, y - rh); y -= rh
    stack(c, W, y - 14, 40, ["What helped me stay consistent this month", "What I'll adjust next month"])
    footer(c, W, n)


def p_checkin(c, W, H, n):
    header(c, W, H, "Quarterly Check-In", "Print 4 copies – one per quarter")
    y = H - 98
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawString(M, y, "Quarter:")
    for k, q in enumerate(["Q1", "Q2", "Q3", "Q4"]):
        check(c, M + 60 + k * 50, y - 2); c.setFont("Helvetica", 10.5); c.drawString(M + 73 + k * 50, y, q)
    c.setFont("Helvetica-Bold", 11); c.drawString(M + 280, y, "Date:"); c.setStrokeColor(LINE); c.line(M + 314, y - 2, W - M, y - 2)
    y -= 14
    tw = W - 2 * M
    c.setFillColor(SAGE); c.rect(M, y - 20, tw, 20, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 9.5)
    cols = [("Goal", 0.42), ("Progress", 0.30), ("Next step", 0.28)]
    xx = M
    for lab, f in cols:
        c.drawString(xx + 6, y - 14, lab); xx += tw * f
    y -= 20; rh = 26
    for i in range(6):
        if i % 2 == 0:
            c.setFillColor(LIGHT); c.rect(M, y - rh, tw, rh, stroke=0, fill=1)
        px = M + tw * 0.42 + 8
        c.setFont("Helvetica", 7.5); c.setFillColor(MUTED)
        for k, p in enumerate(["0%", "25%", "50%", "75%", "100%"]):
            check(c, px + k * 32, y - rh / 2 - 4, 8); c.setFillColor(MUTED); c.drawString(px + k * 32 + 10, y - rh / 2 - 2, p)
        c.setStrokeColor(LINE); c.setLineWidth(0.4); c.line(M, y - rh, M + tw, y - rh); y -= rh
    grid(c, W, y - 12, 40, ["What went well this quarter", "What got in the way", "What I'll change next quarter", "One thing to celebrate"])
    footer(c, W, n)


def p_yearend(c, W, H, n):
    header(c, W, H, "2027 Year-End Review", "Fill in December 2027")
    grid(c, W, H - 90, 40, ["Goals I achieved", "Goals I made progress on", "What surprised me this year",
                            "My proudest moment of 2027", "What I learned about myself", "What I'll carry into 2028"])
    footer(c, W, n)


def build(path, size):
    W, H = size
    c = canvas.Canvas(path, pagesize=size)
    c.setTitle("2026 Year in Review & 2027 Goal Setting Workbook"); c.setAuthor("Corn_Can")
    pages = [p_cover, p_howto, p_months, p_reflect1, p_reflect2, p_wheel, p_letgo, p_vision, p_goals,
             lambda c, W, H, n: p_action(c, W, H, n, 1), lambda c, W, H, n: p_action(c, W, H, n, 2),
             lambda c, W, H, n: p_action(c, W, H, n, 3), p_quarters, p_monthly, p_habits, p_checkin, p_yearend]
    for i, p in enumerate(pages):
        if i == 0: p(c, W, H)
        else: p(c, W, H, i + 1)
        c.showPage()
    c.save()


out = sys.argv[1]
build(out + "-us-letter.pdf", letter)
build(out + "-a4.pdf", A4)
