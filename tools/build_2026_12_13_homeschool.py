"""Homeschool Planner printable PDF (US Letter & A4), undated."""
import sys
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from _binder_helpers import *

NAME = "Homeschool Planner"


def foot(c, W, page):
    c.setFont("Helvetica", 7); c.setFillColor(MUTED)
    c.drawRightString(W - M, 16, "Corn_Can  |  %s  |  personal use  |  p. %d" % (NAME, page))


PAGES = ["Cover", "How to Use (this page)", "School Year Overview", "Student Profile & Goals",
         "Curriculum Plan", "Attendance Tracker (12 months)", "Monthly Planner", "Weekly Lesson Planner",
         "Daily Rhythm & Checklist", "Assignment Tracker", "Reading Log", "Field Trip & Activity Log",
         "Grades & Progress Record", "Curriculum & Supplies Budget", "Portfolio / Work Samples Log", "Notes"]


def p_cover(c, W, H, page):
    c.setFillColor(DARK); c.rect(0, 0, W, H, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(0, H * 0.42, W, 10, stroke=0, fill=1)
    cx, cy = W / 2, H * 0.66
    # simple open-book icon
    c.setFillColor(CORN)
    p = c.beginPath(); p.moveTo(cx, cy - 50); p.lineTo(cx - 110, cy - 30); p.lineTo(cx - 110, cy + 60); p.lineTo(cx, cy + 40); p.close()
    c.drawPath(p, stroke=0, fill=1)
    p = c.beginPath(); p.moveTo(cx, cy - 50); p.lineTo(cx + 110, cy - 30); p.lineTo(cx + 110, cy + 60); p.lineTo(cx, cy + 40); p.close()
    c.drawPath(p, stroke=0, fill=1)
    c.setStrokeColor(DARK); c.setLineWidth(3); c.line(cx, cy - 50, cx, cy + 40)
    c.setLineWidth(1.5)
    for k in range(4):
        c.line(cx - 92, cy - 12 + k * 16, cx - 16, cy - 26 + k * 16 + 6)
        c.line(cx + 16, cy - 26 + k * 16 + 6, cx + 92, cy - 12 + k * 16)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 42); c.drawCentredString(W / 2, H * 0.34, "Homeschool Planner")
    c.setFillColor(CORN); c.setFont("Helvetica", 13)
    c.drawCentredString(W / 2, H * 0.34 - 32, "Lesson plans  ·  Attendance  ·  Curriculum  ·  Grades  ·  Reading log")
    c.setFillColor(white); c.setFont("Helvetica", 12)
    for i, t in enumerate(["Family:", "School year:"]):
        y = H * 0.2 - i * 26
        c.drawString(W / 2 - 150, y, t); c.setStrokeColor(CORN); c.setLineWidth(1); c.line(W / 2 - 60, y - 2, W / 2 + 150, y - 2)
    c.setFont("Helvetica", 8); c.setFillColor(HexColor("#B8C2C8"))
    c.drawCentredString(W / 2, 30, "Corn_Can  |  undated  |  print the pages you need, as many times as you need")


def p_howto(c, W, H, page):
    header(c, W, H, "How to Use This Homeschool Planner", "Plan the year, then the week. Record as you go.")
    steps = [("1. Print", "Print the whole set once. Reprint the weekly, daily and log pages as often as you need (one per child works well)."),
             ("2. The year", "Fill in the School Year Overview, a Student Profile for each child, and your Curriculum Plan."),
             ("3. Monthly", "Write in the month and dates on the Monthly Planner: co-op days, field trips, breaks and appointments."),
             ("4. Weekly", "Each weekend, fill in the Weekly Lesson Planner: one row per subject, one column per day."),
             ("5. Record", "Mark attendance, log reading, assignments, field trips and grades as you go."),
             ("6. Keep", "Use the Portfolio log to note work samples. Keep the pages in a binder for your records.")]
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
    y = wrap_draw(c, M, y, "Record-keeping and reporting rules for homeschooling are different in every state and country. This planner helps you keep records; it does not tell you what your area requires. Check your local rules.", 8.5, W - 2 * M, 12, "Helvetica-Oblique", MUTED)
    foot(c, W, page)


def p_year(c, W, H, page):
    header(c, W, H, "School Year Overview", "The big picture for the whole year.")
    y = fields(c, M, H - 96, W - 2 * M, [("School year:", "First day:", "Last day:"),
                                          ("Planned school days:", "Days per week:", "Hours per day:")], 24)
    y -= 6
    label(c, M, y, "Students", W - 2 * M)
    cw = scale([150, 60, 60, 270], W)
    y = table(c, M, y - 8, cw, ["Name", "Age", "Grade", "Main focus this year"], 4, 24) - 24
    label(c, M, y, "Terms & breaks", W - 2 * M)
    cw = scale([150, 100, 100, 190], W)
    y = table(c, M, y - 8, cw, ["Term / break", "Starts", "Ends", "Notes"], 6, 22,
              ["Term 1", "Fall break", "Term 2", "Winter break", "Term 3", "Summer"]) - 24
    label(c, M, y, "Our family's goals for this year", W - 2 * M); y -= 8
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    for _ in range(4): y -= 22; c.line(M, y, W - M, y)
    y -= 28
    label(c, M, y, "Co-ops, classes & activities", W - 2 * M)
    cw = scale([170, 90, 90, 190], W)
    n = max(2, int((y - 8 - 18 - 40) // 22))
    table(c, M, y - 8, cw, ["Activity", "Day / time", "Cost", "Contact"], n, 22)
    foot(c, W, page)


def p_student(c, W, H, page):
    header(c, W, H, "Student Profile & Goals", "One page per child. Reprint as needed.")
    y = fields(c, M, H - 96, W - 2 * M, [("Name:", "Age:", "Grade:"), ("Learns best by:", "Favorite subjects:")], 24)
    y -= 6
    for lab in ["Strengths", "Areas to work on"]:
        label(c, M, y, lab, W - 2 * M); y -= 8
        c.setStrokeColor(LINE); c.setLineWidth(0.6)
        for _ in range(3): y -= 22; c.line(M, y, W - M, y)
        y -= 28
    label(c, M, y, "Goals by subject", W - 2 * M)
    cw = scale([110, 250, 100, 80], W)
    y = table(c, M, y - 8, cw, ["Subject", "Goal for this year", "Check-in date", "Met?"], 8, 24,
              ["Math", "Reading", "Writing", "Science", "History / social studies", "", "", ""]) - 24
    label(c, M, y, "Life skills, habits & interests", W - 2 * M); y -= 22
    checklist(c, M + 4, y, W - 2 * M, ["", "", "", "", "", ""], 2, 22, 10)
    foot(c, W, page)


def p_curr(c, W, H, page):
    header(c, W, H, "Curriculum Plan", "What you'll use for each subject and how fast to go.")
    y = fields(c, M, H - 96, W - 2 * M, [("Student:", "School year:")], 24)
    cw = scale([90, 150, 55, 60, 70, 115], W)
    yb = table(c, M, y - 4, cw, ["Subject", "Curriculum / resource", "Level", "Lessons", "Per week", "Notes"], 14, 30)
    c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 8)
    c.drawString(M, yb - 16, "Tip: lessons per week = total lessons / weeks you plan to teach. Leave a few weeks of buffer for sick days and review.")
    y = yb - 40
    label(c, M, y, "Books & resources to buy or borrow", W - 2 * M); y -= 22
    checklist(c, M + 4, y, W - 2 * M, ["", "", "", "", "", ""], 2, 22, 10)
    foot(c, W, page)


def p_attend(c, W, H, page):
    header(c, W, H, "Attendance Tracker", "Write the month, then mark each school day (X or a color). Add up each month.")
    y = fields(c, M, H - 94, W - 2 * M, [("Student:", "School year:", "Goal (days):")], 22)
    namew, totw = 62, 40
    dw = (W - 2 * M - namew - totw) / 31
    ytop = y - 2
    rh = (ytop - 18 - 110) / 12
    c.setFillColor(SAGE); c.rect(M, ytop - 18, W - 2 * M, 18, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 7.5)
    c.drawCentredString(M + namew / 2, ytop - 12.5, "MONTH")
    for d in range(31):
        c.drawCentredString(M + namew + dw * d + dw / 2, ytop - 12.5, str(d + 1))
    c.drawCentredString(W - M - totw / 2, ytop - 12.5, "TOTAL")
    y = ytop - 18
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    for i in range(12):
        if i % 2: c.setFillColor(LIGHT); c.rect(M, y - rh, W - 2 * M, rh, stroke=0, fill=1)
        y -= rh
    for i in range(13): c.line(M, ytop - 18 - i * rh, W - M, ytop - 18 - i * rh)
    xs = [M, M + namew] + [M + namew + dw * (d + 1) for d in range(31)] + [W - M]
    for x in xs: c.line(x, ytop - 18, x, ytop - 18 - 12 * rh)
    y = ytop - 18 - 12 * rh - 26
    c.setFillColor(TXT); c.setFont("Helvetica-Bold", 10)
    c.drawString(M, y, "Total days this year: ________    Goal: ________    Still to go: ________")
    y -= 22
    c.setFillColor(MUTED); c.setFont("Helvetica", 8.5)
    c.drawString(M, y, "Key (make your own):  X = school day    F = field trip    H = holiday    S = sick    ____ = ________")
    foot(c, W, page)


def p_month(c, W, H, page):
    header(c, W, H, "Monthly Planner", "Write the month and dates. Add co-op days, field trips, breaks and appointments.")
    y = fields(c, M, H - 94, W - 2 * M, [("Month:", "Year:", "School days planned:")], 22)
    days = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"]
    gw = (W - 2 * M) / 7; top = y - 2
    c.setFillColor(SAGE); c.rect(M, top - 18, W - 2 * M, 18, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 8)
    for i, d in enumerate(days): c.drawCentredString(M + gw * i + gw / 2, top - 12.5, d.upper())
    gh = (top - 18 - 150) / 6
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    for r in range(7): c.line(M, top - 18 - r * gh, W - M, top - 18 - r * gh)
    for k in range(8): c.line(M + k * gw, top - 18, M + k * gw, top - 18 - 6 * gh)
    for r in range(6):
        for k in range(7):
            c.rect(M + k * gw + 4, top - 18 - r * gh - 18, 16, 14, stroke=1, fill=0)
    y = top - 18 - 6 * gh - 24
    label(c, M, y, "This month's focus", (W - 2 * M) / 2 - 10)
    label(c, M + (W - 2 * M) / 2 + 10, y, "Don't forget", (W - 2 * M) / 2 - 10)
    c.setStrokeColor(LINE)
    for k in range(4):
        yy = y - 26 - k * 22
        c.line(M, yy, M + (W - 2 * M) / 2 - 10, yy); c.line(M + (W - 2 * M) / 2 + 10, yy, W - M, yy)
    foot(c, W, page)


def p_week(c, W, H, page):
    header(c, W, H, "Weekly Lesson Planner", "One row per subject. Tick the box when the lesson is done.")
    y = fields(c, M, H - 94, W - 2 * M, [("Student:", "Week of:", "Week #:")], 22)
    subjw = 78; dw = (W - 2 * M - subjw) / 5
    top = y - 2; rows = 9; rh = (top - 18 - 120) / rows
    c.setFillColor(SAGE); c.rect(M, top - 18, W - 2 * M, 18, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 8)
    c.drawCentredString(M + subjw / 2, top - 12.5, "SUBJECT")
    for i, d in enumerate(["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"]):
        c.drawCentredString(M + subjw + dw * i + dw / 2, top - 12.5, d.upper())
    subs = ["Math", "Reading", "Writing", "Spelling", "Science", "History", "", "", ""]
    yy = top - 18
    for r in range(rows):
        if r % 2: c.setFillColor(LIGHT); c.rect(M, yy - rh, W - 2 * M, rh, stroke=0, fill=1)
        c.setFillColor(TXT); c.setFont("Helvetica-Bold", 9); c.drawString(M + 5, yy - 14, subs[r])
        for i in range(5):
            c.setStrokeColor(SAGE); c.setLineWidth(0.8); c.rect(M + subjw + dw * i + dw - 14, yy - 14, 9, 9, stroke=1, fill=0)
        yy -= rh
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    for r in range(rows + 1): c.line(M, top - 18 - r * rh, W - M, top - 18 - r * rh)
    for x in [M, M + subjw] + [M + subjw + dw * (i + 1) for i in range(5)]:
        c.line(x, top - 18, x, top - 18 - rows * rh)
    y = top - 18 - rows * rh - 24
    label(c, M, y, "Read-alouds / extras", (W - 2 * M) / 2 - 10)
    label(c, M + (W - 2 * M) / 2 + 10, y, "Prep & supplies for this week", (W - 2 * M) / 2 - 10)
    c.setStrokeColor(LINE)
    for k in range(3):
        yy = y - 26 - k * 22
        c.line(M, yy, M + (W - 2 * M) / 2 - 10, yy); c.line(M + (W - 2 * M) / 2 + 10, yy, W - M, yy)
    foot(c, W, page)


def p_daily(c, W, H, page):
    header(c, W, H, "Daily Rhythm & Checklist", "A flexible daily routine. Write times or just the order.")
    y = fields(c, M, H - 94, W - 2 * M, [("Date:", "Student(s):")], 22)
    cw = scale([70, 260, 210], W)
    first = ["", "Morning basket", "Math", "Reading", "Snack / break", "Writing", "Lunch", "Science / history",
             "Quiet reading", "Chores", "Free play / outside", ""]
    yb = table(c, M, y - 4, cw, ["Time", "Block", "Notes / how it went"], 12, 28, first)
    y = yb - 26
    half = (W - 2 * M) / 2
    label(c, M, y, "Today's must-dos", half - 10); label(c, M + half + 10, y, "Wins & notes", half - 10)
    checklist(c, M + 4, y - 22, half - 10, ["", "", "", "", ""], 1, 22, 10)
    c.setStrokeColor(LINE)
    for k in range(5): c.line(M + half + 10, y - 26 - k * 22, W - M, y - 26 - k * 22)
    foot(c, W, page)


def p_assign(c, W, H, page):
    header(c, W, H, "Assignment Tracker", "Projects, tests and anything with a due date.")
    y = fields(c, M, H - 94, W - 2 * M, [("Student:", "Term:")], 22)
    cw = scale([60, 80, 190, 60, 60, 50, 40], W)
    table(c, M, y - 4, cw, ["Assigned", "Subject", "Assignment", "Due", "Done on", "Grade", "Done"], 24, 24)
    foot(c, W, page)


def p_reading(c, W, H, page):
    header(c, W, H, "Reading Log", "Every book counts: read-alouds, audiobooks and independent reading.")
    y = fields(c, M, H - 94, W - 2 * M, [("Student:", "Reading goal (books):")], 22)
    cw = scale([30, 170, 120, 60, 60, 50, 60], W)
    yb = table(c, M, y - 4, cw, ["#", "Title", "Author", "Started", "Finished", "Pages", "Rating"], 24, 24,
               [str(i) for i in range(1, 25)])
    c.setFillColor(MUTED); c.setFont("Helvetica", 8.5)
    c.drawString(M, yb - 16, "Tip: add R (read-aloud), A (audiobook) or I (independent) after the title.  Rating: 1-5 stars.")
    foot(c, W, page)


def p_field(c, W, H, page):
    header(c, W, H, "Field Trip & Activity Log", "Museums, nature walks, co-op classes, sports and real-life learning.")
    cw = scale([60, 140, 90, 60, 190], W)
    table(c, M, H - 92, cw, ["Date", "Place / activity", "Subject(s)", "Hours", "What we learned"], 16, 38)
    foot(c, W, page)


def p_grades(c, W, H, page):
    header(c, W, H, "Grades & Progress Record", "Record grades or progress notes for each term.")
    y = fields(c, M, H - 94, W - 2 * M, [("Student:", "Grade:", "School year:")], 22)
    cw = scale([110, 70, 70, 70, 70, 150], W)
    yb = table(c, M, y - 4, cw, ["Subject", "Term 1", "Term 2", "Term 3", "Final", "Comments"], 10, 30,
               ["Math", "Reading", "Writing", "Science", "History", "", "", "", "", ""])
    y = yb - 26
    label(c, M, y, "Tests & assessments", W - 2 * M)
    cw = scale([70, 110, 220, 70, 70], W)
    n = max(3, int((y - 8 - 18 - 40) // 22))
    table(c, M, y - 8, cw, ["Date", "Subject", "Test / assessment", "Score", "Grade"], n, 22)
    foot(c, W, page)


def p_budget(c, W, H, page):
    header(c, W, H, "Curriculum & Supplies Budget", "Plan before you buy. Check the library and used options first.")
    y = fields(c, M, H - 94, W - 2 * M, [("School year:", "Total budget: $")], 22)
    cw = scale([150, 90, 80, 70, 70, 70], W)
    yb = table(c, M, y - 4, cw, ["Item", "For (student)", "Where", "Planned", "Actual", "Bought"], 20, 24)
    c.setFillColor(TXT); c.setFont("Helvetica-Bold", 10)
    c.drawString(M, yb - 22, "Total planned: $________     Total spent: $________     Left in budget: $________")
    foot(c, W, page)


def p_portfolio(c, W, H, page):
    header(c, W, H, "Portfolio / Work Samples Log", "Note the samples you keep each term: worksheets, writing, art, photos.")
    y = fields(c, M, H - 94, W - 2 * M, [("Student:", "School year:")], 22)
    cw = scale([60, 90, 200, 100, 90], W)
    table(c, M, y - 4, cw, ["Date", "Subject", "Sample / project", "Kept where", "Why it matters"], 20, 28)
    foot(c, W, page)


def p_notes(c, W, H, page):
    header(c, W, H, "Notes", "Ideas, resources, things to try next term.")
    lines(c, H - 96, W, 40, 22)
    foot(c, W, page)


def build(path, size):
    W, H = size
    c = canvas.Canvas(path, pagesize=size)
    c.setTitle("Homeschool Planner - Corn_Can"); c.setAuthor("Corn_Can")
    pages = [p_cover, p_howto, p_year, p_student, p_curr, p_attend, p_month, p_week, p_daily, p_assign,
             p_reading, p_field, p_grades, p_budget, p_portfolio, p_notes]
    assert len(pages) == len(PAGES)
    for i, fn in enumerate(pages):
        fn(c, W, H, i + 1); c.showPage()
    c.save()


out = sys.argv[1]
build(out + "/homeschool-planner-letter.pdf", letter)
build(out + "/homeschool-planner-a4.pdf", A4)
print("ok")
