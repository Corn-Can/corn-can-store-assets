"""Cleaning Schedule Printables PDF (US Letter & A4)."""
import sys
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.colors import HexColor, white

DARK = HexColor("#2F3E46"); CORN = HexColor("#F2C14E"); CREAM = HexColor("#FFF6DD")
LINE = HexColor("#C9CED6"); MUTED = HexColor("#6B7280"); SAGE = HexColor("#52796F"); LIGHT = HexColor("#F3F4F6")
M = 36
DAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def header(c, W, H, t, sub=None):
    c.setFillColor(DARK); c.rect(0, H - 70, W, 70, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(M, H - 70, 8, 70, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 22); c.drawString(M + 20, H - 45, t)
    if sub:
        c.setFillColor(CORN); c.setFont("Helvetica", 10.5); c.drawRightString(W - M, H - 43, sub)


def footer(c, W):
    c.setFont("Helvetica", 7); c.setFillColor(MUTED)
    c.drawRightString(W - M, 18, "Corn_Can  |  Cleaning Schedule Printables  |  personal use")


def field(c, x, y, label, x2):
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawString(x, y, label)
    lw = c.stringWidth(label, "Helvetica-Bold", 11) + 6
    c.setStrokeColor(LINE); c.setLineWidth(0.8); c.line(x + lw, y - 2, x2, y - 2)


def top_fields(c, W, H, labels):
    y = H - 100; n = len(labels); span = (W - 2 * M) / n
    for i, l in enumerate(labels):
        field(c, M + i * span, y, l, M + (i + 1) * span - 14)
    return y - 22


def box(c, cx, cy, s=9):
    c.setStrokeColor(LINE); c.setLineWidth(0.9); c.roundRect(cx - s / 2, cy - s / 2, s, s, 2, stroke=1, fill=0)


def table(c, x, ytop, colw, heads, rows, rowh, check_from=1, first_font=9.5, ybottom=None, section_rows=()):
    tw = sum(colw)
    c.setFillColor(SAGE); c.rect(x, ytop - 20, tw, 20, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 9.5)
    xx = x
    for h, w in zip(heads, colw):
        if xx == x:
            c.drawString(xx + 6, ytop - 14, h)
        else:
            c.drawCentredString(xx + w / 2, ytop - 14, h)
        xx += w
    y = ytop - 20
    for i, row in enumerate(rows):
        yy = y - rowh
        if row in section_rows or (isinstance(row, str) and row.startswith("#")):
            c.setFillColor(CREAM); c.rect(x, yy, tw, rowh, stroke=0, fill=1)
            c.setFillColor(DARK); c.setFont("Helvetica-Bold", 9.5); c.drawString(x + 6, yy + rowh / 2 - 3.3, row.lstrip("# "))
        else:
            if i % 2 == 0:
                c.setFillColor(LIGHT); c.rect(x, yy, tw, rowh, stroke=0, fill=1)
            c.setFillColor(DARK); c.setFont("Helvetica", first_font)
            c.drawString(x + 6, yy + rowh / 2 - 3.3, row)
            xx = x + colw[0]
            for w in colw[1:]:
                box(c, xx + w / 2, yy + rowh / 2); xx += w
        c.setStrokeColor(LINE); c.setLineWidth(0.4); c.line(x, yy, x + tw, yy)
        y = yy
    xx = x
    for w in colw[:-1]:
        xx += w; c.setStrokeColor(LINE); c.line(xx, ytop - 20, xx, y)
    return y


def p_daily(c, W, H):
    header(c, W, H, "Daily Cleaning Checklist", "Small habits, tidy home")
    y = top_fields(c, W, H, ["Week of:", "Notes:"])
    tasks = ["Make the beds", "Wash dishes / run dishwasher", "Wipe kitchen counters & stovetop", "Clean the sink",
             "Quick sweep kitchen floor", "Wipe bathroom sink & counter", "Squeegee shower / wipe tub", "Tidy living room (10 min)",
             "Put away clutter & laundry", "Take out trash if full", "Sort mail & paperwork", "Check tomorrow's to-do list",
             "Start a load of laundry", "Feed / tidy after pets", "", "", ""]
    tw = W - 2 * M; first = tw * 0.37; rest = (tw - first) / 7
    rowh = (y - 70) / (len(tasks) + 1)
    table(c, M, y, [first] + [rest] * 7, ["Task"] + DAYS, tasks, min(rowh, 30))
    footer(c, W)


def p_weekly(c, W, H):
    header(c, W, H, "Weekly Cleaning Schedule", "One focus area a day")
    y = top_fields(c, W, H, ["Week of:", "Household:"])
    plan = [("Mon", "Kitchen", ["Wipe cabinet fronts & handles", "Clean microwave", "Mop the floor", "Toss expired food"]),
            ("Tue", "Bathrooms", ["Scrub toilet, tub & shower", "Clean mirrors", "Wash bath mats & towels", "Mop the floor"]),
            ("Wed", "Dusting", ["Dust shelves & surfaces", "Wipe light switches & door handles", "Dust electronics", "Wipe baseboards (one room)"]),
            ("Thu", "Floors", ["Vacuum all rooms", "Vacuum rugs & sofa", "Mop hard floors", "Shake out entry mats"]),
            ("Fri", "Bedrooms & Laundry", ["Change bed sheets", "Wash, dry & fold laundry", "Tidy closets & drawers", "Empty bins"]),
            ("Sat", "Living Areas", ["Clean glass & TV screens", "Fluff & tidy cushions", "Declutter one drawer", "Water plants"]),
            ("Sun", "Reset & Plan", ["Meal plan & grocery list", "Restock supplies", "Take out recycling", "Plan next week"])]
    gap = 10; bh = (y - 60 - gap * 6) / 7
    for i, (d, area, items) in enumerate(plan):
        top = y - i * (bh + gap)
        c.setFillColor(SAGE); c.roundRect(M, top - bh, 70, bh, 6, stroke=0, fill=1)
        c.setFillColor(white); c.setFont("Helvetica-Bold", 18); c.drawCentredString(M + 35, top - bh / 2 - 6, d)
        c.setStrokeColor(LINE); c.setLineWidth(0.8); c.roundRect(M + 78, top - bh, W - 2 * M - 78, bh, 6, stroke=1, fill=0)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 10.5); c.drawString(M + 90, top - 16, area)
        colw = (W - 2 * M - 100) / 2
        for k, it in enumerate(items + ["", ""]):
            cx = M + 92 + (k % 2) * colw; cy = top - 32 - (k // 2) * ((bh - 30) / 3)
            box(c, cx + 4, cy + 3)
            c.setFont("Helvetica", 9.5); c.setFillColor(DARK)
            if it:
                c.drawString(cx + 14, cy, it)
            else:
                c.setStrokeColor(LINE); c.line(cx + 14, cy - 1, cx + colw - 14, cy - 1)
    footer(c, W)


def p_monthly(c, W, H):
    header(c, W, H, "Monthly Cleaning Checklist", "Tick the month when done")
    y = top_fields(c, W, H, ["Year:", "Notes:"])
    tasks = ["Clean inside fridge", "Clean oven & stovetop grates", "Descale kettle / coffee maker", "Clean dishwasher filter",
             "Clean range hood filter", "Wash shower curtain & liner", "Clean washing machine", "Wipe inside kitchen cabinets",
             "Dust ceiling fans & light fixtures", "Vacuum upholstery & under cushions", "Wash pillows or protectors", "Clean window sills & tracks",
             "Wipe doors & door frames", "Clean trash cans", "Vacuum under furniture", "Declutter one closet", "", "", ""]
    tw = W - 2 * M; first = tw * 0.34; rest = (tw - first) / 12
    rowh = min((y - 70) / (len(tasks) + 1), 28)
    table(c, M, y, [first] + [rest] * 12, ["Task"] + MONTHS, tasks, rowh, first_font=9)
    footer(c, W)


def p_deep(c, W, H):
    header(c, W, H, "Seasonal Deep Cleaning Checklist", "Room by room, 4 times a year")
    y = top_fields(c, W, H, ["Year:", "Target date:"])
    rows = ["# Kitchen", "Pull out & clean behind appliances", "Degrease cabinets & backsplash", "Organize pantry & check dates",
            "# Bathrooms", "Scrub grout & re-check caulk", "Declutter medicine cabinet", "Wash or replace bath mats",
            "# Bedrooms", "Flip or rotate mattress", "Wash duvets & blankets", "Swap seasonal clothes & donate",
            "# Living Areas", "Wash curtains or dust blinds", "Shampoo or spot-clean rugs", "Wipe walls & baseboards",
            "# Whole House", "Wash windows inside", "Dust vents & replace air filters", "Test smoke alarms",
            "Clean entryway & closet", "", ""]
    tw = W - 2 * M; first = tw * 0.52; rest = (tw - first) / 4
    rowh = min((y - 70) / (len(rows) + 1), 26)
    table(c, M, y, [first] + [rest] * 4, ["Task", "Spring", "Summer", "Fall", "Winter"], rows, rowh)
    footer(c, W)


def p_custom(c, W, H):
    header(c, W, H, "My Cleaning Planner", "Fill in your own routine")
    y = top_fields(c, W, H, ["Week of:", "Focus this week:"])
    tw = W - 2 * M; colw = tw / 2 - 6
    bh = (y - 140) / 4
    for i, d in enumerate(DAYS + ["Notes"]):
        x = M + (i % 2) * (colw + 12); top = y - (i // 2) * (bh + 8)
        c.setStrokeColor(LINE); c.setLineWidth(0.8); c.roundRect(x, top - bh, colw, bh, 6, stroke=1, fill=0)
        c.setFillColor(SAGE if d != "Notes" else CORN); c.roundRect(x, top - 22, colw, 22, 6, stroke=0, fill=1)
        c.rect(x, top - 22, colw, 8, stroke=0, fill=1)
        c.setFillColor(white if d != "Notes" else DARK); c.setFont("Helvetica-Bold", 11)
        full = {"Mon": "Monday", "Tue": "Tuesday", "Wed": "Wednesday", "Thu": "Thursday", "Fri": "Friday", "Sat": "Saturday", "Sun": "Sunday"}.get(d, d)
        c.drawString(x + 10, top - 16, full)
        ly = top - 40
        while ly > top - bh + 8:
            if d != "Notes":
                box(c, x + 16, ly + 3)
            c.setStrokeColor(LINE); c.line(x + (28 if d != "Notes" else 10), ly - 1, x + colw - 10, ly - 1)
            ly -= 19
    # bottom strip
    by = y - 4 * (bh + 8) - 4
    c.setFillColor(CREAM); c.roundRect(M, 50, tw, by - 50, 6, stroke=0, fill=1)
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawString(M + 12, by - 18, "Reward when the week is done:")
    c.setStrokeColor(LINE); c.line(M + 200, by - 20, W - M - 12, by - 20)
    footer(c, W)


def p_supplies(c, W, H):
    header(c, W, H, "Cleaning Supplies Inventory", "Check stock, then shop")
    y = top_fields(c, W, H, ["Updated:", "Budget:"])
    items = ["All-purpose cleaner", "Glass cleaner", "Dish soap", "Dishwasher tablets", "Laundry detergent", "Fabric softener / dryer sheets",
             "Toilet bowl cleaner", "Bathroom cleaner", "Disinfecting wipes", "Microfiber cloths", "Sponges / scrub brushes", "Paper towels",
             "Trash bags", "Mop pads / refills", "Vacuum bags or filters", "Rubber gloves", "Baking soda", "White vinegar", "", "", "", ""]
    tw = W - 2 * M
    colw = [tw * 0.40, tw * 0.12, tw * 0.12, tw * 0.12, tw * 0.24]
    heads = ["Item", "In stock", "Low", "Buy", "Where / price"]
    rowh = min((y - 70) / (len(items) + 1), 26)
    yb = y
    c.setFillColor(SAGE); c.rect(M, yb - 20, tw, 20, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 9.5)
    xx = M
    for h, w in zip(heads, colw):
        (c.drawString(xx + 6, yb - 14, h) if xx == M else c.drawCentredString(xx + w / 2, yb - 14, h)); xx += w
    yy = yb - 20
    for i, it in enumerate(items):
        yy -= rowh
        if i % 2 == 0:
            c.setFillColor(LIGHT); c.rect(M, yy, tw, rowh, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica", 9.5); c.drawString(M + 6, yy + rowh / 2 - 3.3, it)
        xx = M + colw[0]
        for w in colw[1:4]:
            box(c, xx + w / 2, yy + rowh / 2); xx += w
        c.setStrokeColor(LINE); c.setLineWidth(0.4); c.line(M, yy, M + tw, yy)
    xx = M
    for w in colw[:-1]:
        xx += w; c.line(xx, yb - 20, xx, yy)
    footer(c, W)


def build(path, size):
    W, H = size
    c = canvas.Canvas(path, pagesize=size)
    c.setTitle("Cleaning Schedule Printables – Corn_Can"); c.setAuthor("Corn_Can")
    for f in (p_daily, p_weekly, p_monthly, p_deep, p_custom, p_supplies):
        f(c, W, H); c.showPage()
    c.save()


base = sys.argv[1]
build(base + "-letter.pdf", letter)
build(base + "-a4.pdf", A4)
