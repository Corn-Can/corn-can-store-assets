"""Recipe Binder printable PDF (US Letter & A4)."""
import sys
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4, inch
from _binder_helpers import *

TERRA = HexColor("#C8553D")


def stars(c, x, y, n=5, r=6):
    import math
    for k in range(n):
        cx = x + k * (2.6 * r)
        p = c.beginPath()
        for j in range(10):
            ang = math.pi / 2 + j * math.pi / 5
            rr = r if j % 2 == 0 else r * 0.45
            px, py = cx + rr * math.cos(ang), y + rr * math.sin(ang)
            (p.moveTo if j == 0 else p.lineTo)(px, py)
        p.close(); c.setStrokeColor(CORN); c.setLineWidth(1); c.drawPath(p, stroke=1, fill=0)


def ruled(c, x, ytop, w, ybot, gap=18, numbered=False, bullets=False):
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    y = ytop; n = 1
    while y - gap >= ybot:
        y -= gap
        c.line(x + (16 if (numbered or bullets) else 0), y, x + w, y)
        if numbered:
            c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 8.5); c.drawString(x, y + 3, "%d" % n); n += 1
        if bullets:
            c.setStrokeColor(SAGE); c.rect(x + 2, y + 2, 7, 7, stroke=1, fill=0); c.setStrokeColor(LINE)


def p_cover(c, W, H, page):
    c.setFillColor(DARK); c.rect(0, 0, W, H, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(0, H * 0.42, W, 10, stroke=0, fill=1)
    cx, cy = W / 2, H * 0.64
    # simple pot icon
    c.setFillColor(CORN)
    c.roundRect(cx - 120, cy - 80, 240, 120, 22, stroke=0, fill=1)
    c.rect(cx - 140, cy + 30, 280, 18, stroke=0, fill=1)
    c.roundRect(cx - 168, cy - 10, 40, 22, 8, stroke=0, fill=1); c.roundRect(cx + 128, cy - 10, 40, 22, 8, stroke=0, fill=1)
    c.roundRect(cx - 18, cy + 48, 36, 16, 6, stroke=0, fill=1)
    c.setStrokeColor(white); c.setLineWidth(3)
    for dx in (-50, 0, 50):
        p = c.beginPath(); p.moveTo(cx + dx, cy + 80); p.curveTo(cx + dx - 14, cy + 100, cx + dx + 14, cy + 115, cx + dx, cy + 135)
        c.drawPath(p, stroke=1, fill=0)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 40); c.drawCentredString(W / 2, H * 0.34, "My Recipe Binder")
    c.setFillColor(CORN); c.setFont("Helvetica", 13)
    c.drawCentredString(W / 2, H * 0.34 - 28, "Recipes  ·  Family Favorites  ·  Meal Plans  ·  Kitchen Charts")
    c.setFillColor(white); c.setFont("Helvetica", 12)
    y = H * 0.22
    c.drawString(W / 2 - 160, y, "The kitchen of:"); c.setStrokeColor(CORN); c.setLineWidth(1); c.line(W / 2 - 66, y - 2, W / 2 + 160, y - 2)
    c.setFont("Helvetica", 8); c.setFillColor(HexColor("#B8C2C8"))
    c.drawCentredString(W / 2, 30, "Corn_Can  |  undated  |  print as many recipe pages as you need")


def p_howto(c, W, H, page):
    header(c, W, H, "How to Use This Recipe Binder", "Collect your favorite recipes in one tidy, printable binder.")
    steps = [("1. Print", "Print the cover, index and charts once. Print as many Recipe Pages and Recipe Cards as you need - most people print 20 or more."),
             ("2. Divide", "Use the Section Divider page for each category (Breakfast, Mains, Desserts, Holiday...). Write the category name and slip it in front of that section."),
             ("3. Write", "Copy recipes onto a full Recipe Page, or use the two 6 x 4 inch Recipe Cards per page - cut along the dashed lines for a recipe box."),
             ("4. Keep track", "Number each recipe page and add it to the Recipe Index. Rate recipes with the stars and note any changes you made."),
             ("5. Plan", "Use the Weekly Meal Plan & Grocery List and the Holiday / Party Menu Planner to turn your recipes into meals.")]
    y = H - 100
    for t, body in steps:
        c.setFillColor(CORN); c.roundRect(M, y - 6, 80, 22, 6, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawCentredString(M + 40, y + 1, t)
        y = wrap_draw(c, M + 96, y + 2, body, 10.5, W - 2 * M - 100, 14.5) - 12
    y -= 10
    label(c, M, y, "What's inside (14 pages)", W - 2 * M); y -= 24
    pages = ["Cover", "How to Use (this page)", "Recipe Index", "Section Divider", "Recipe Page (full page)",
             "Recipe Cards (two 6 x 4 in per page)", "Family Recipe & Story Page", "Recipes to Try",
             "Weekly Meal Plan & Grocery List", "Holiday / Party Menu Planner", "Pantry & Freezer Inventory",
             "Kitchen Conversion Charts", "Cooking Temperatures & Substitutions Notes", "Notes"]
    for i, t in enumerate(pages):
        col, row = i // 7, i % 7
        xx = M + col * (W - 2 * M) / 2; yy = y - row * 18
        c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 9.5); c.drawString(xx, yy, "%2d" % (i + 1))
        c.setFillColor(TXT); c.setFont("Helvetica", 10); c.drawString(xx + 22, yy, t)
    y -= 7 * 18 + 16
    c.setFillColor(CREAM); c.roundRect(M, y - 46, W - 2 * M, 46, 8, stroke=0, fill=1)
    wrap_draw(c, M + 12, y - 18, "Printing tip: choose \"Actual size\" or 100% for the Recipe Cards so they come out at exactly 6 x 4 inches. Both a US Letter and an A4 version are included.", 9.5, W - 2 * M - 24, 13, "Helvetica-Oblique")
    footer(c, W, page)


def p_index(c, W, H, page):
    header(c, W, H, "Recipe Index", "Number your recipe pages and list them here.")
    cw = scale([40, 230, 110, 60, 60], W)
    table(c, M, H - 90, cw, ["Page", "Recipe", "Category", "Rating", "Tried"], 30, 21)
    footer(c, W, page)


def p_divider(c, W, H, page):
    c.setFillColor(CREAM); c.rect(0, 0, W, H, stroke=0, fill=1)
    c.setFillColor(DARK); c.rect(0, H * 0.45, W, 150, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(0, H * 0.45 - 8, W, 8, stroke=0, fill=1)
    c.setFillColor(CORN); c.setFont("Helvetica-Bold", 11); c.drawString(M + 20, H * 0.45 + 118, "SECTION")
    c.setStrokeColor(white); c.setLineWidth(1.2); c.line(M + 20, H * 0.45 + 40, W - M - 20, H * 0.45 + 40)
    c.setFillColor(HexColor("#B8C2C8")); c.setFont("Helvetica", 9); c.drawString(M + 20, H * 0.45 + 24, "Write the category name on the line")
    y = H * 0.45 - 50
    label(c, M + 20, y, "Ideas", W - 2 * M - 40); y -= 22
    ideas = ["Breakfast & Brunch", "Soups & Salads", "Main Dishes", "Sides & Veggies", "Breads & Baking", "Desserts",
             "Snacks & Appetizers", "Drinks", "Holiday Favorites", "Slow Cooker / One Pot", "Kids' Favorites", "Family Recipes"]
    for i, t in enumerate(ideas):
        col, row = i % 3, i // 3
        c.setFillColor(TXT); c.setFont("Helvetica", 10); c.drawString(M + 20 + col * (W - 2 * M - 40) / 3, y - row * 18, t)
    y -= 4 * 18 + 16
    label(c, M + 20, y, "Recipes in this section", W - 2 * M - 40)
    ruled(c, M + 20, y - 6, W - 2 * M - 40, 50, 20, numbered=True)
    footer(c, W, page)


def p_recipe(c, W, H, page):
    header(c, W, H, "Recipe", "")
    y = H - 92
    c.setFillColor(TXT); c.setFont("Helvetica-Bold", 9); c.drawString(M, y, "RECIPE NAME")
    c.setStrokeColor(LINE); c.line(M + 76, y - 2, W - M - 110, y - 2)
    stars(c, W - M - 66, y + 3)
    y -= 26
    fields(c, M, y, W - 2 * M, [("Serves", "Prep time", "Cook time", "Oven temp")], 22)
    y -= 22
    fields(c, M, y, W - 2 * M, [("Category", "Source / from")], 22)
    y -= 22
    colL = (W - 2 * M) * 0.38
    ytop = y
    label(c, M, ytop, "Ingredients", colL - 14)
    ruled(c, M, ytop - 6, colL - 14, 170, 19, bullets=True)
    xR = M + colL + 6
    label(c, xR, ytop, "Directions", W - M - xR)
    ruled(c, xR, ytop - 6, W - M - xR, 170, 19, numbered=True)
    y = 160
    c.setFillColor(CREAM); c.roundRect(M, 42, W - 2 * M, y - 42, 8, stroke=0, fill=1)
    label(c, M + 12, y - 18, "Notes, changes & tips")
    c.setStrokeColor(LINE)
    for k in range(4):
        yy = y - 40 - k * 22
        c.line(M + 12, yy, W - M - 12, yy)
    footer(c, W, page)


def card(c, x, y, w, h):
    """one 6x4 recipe card, origin bottom-left (x,y)"""
    c.setDash(4, 3); c.setStrokeColor(MUTED); c.setLineWidth(0.6); c.rect(x, y, w, h, stroke=1, fill=0); c.setDash()
    c.setFillColor(DARK); c.rect(x, y + h - 28, w, 28, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(x, y + h - 28, 6, 28, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 10); c.drawString(x + 14, y + h - 18, "RECIPE:")
    c.setStrokeColor(white); c.setLineWidth(0.8); c.line(x + 62, y + h - 20, x + w - 80, y + h - 20)
    stars(c, x + w - 66, y + h - 15, r=5)
    yy = y + h - 44
    c.setFillColor(TXT); c.setFont("Helvetica-Bold", 7.5)
    third = (w - 20) / 3
    for k, t in enumerate(["Serves", "Prep", "Cook"]):
        xx = x + 10 + k * third
        c.drawString(xx, yy, t); c.setStrokeColor(LINE); c.line(xx + c.stringWidth(t, "Helvetica-Bold", 7.5) + 4, yy - 2, xx + third - 8, yy - 2)
    colL = (w - 20) * 0.4
    yt = yy - 14
    c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 7.5); c.drawString(x + 10, yt, "INGREDIENTS"); c.drawString(x + 18 + colL, yt, "DIRECTIONS")
    ruled(c, x + 10, yt - 2, colL - 8, y + 8, 15)
    ruled(c, x + 18 + colL, yt - 2, w - colL - 28, y + 8, 15)
    c.setStrokeColor(LINE); c.line(x + 10 + colL + 2, y + 10, x + 10 + colL + 2, yt + 6)


def p_cards(c, W, H, page):
    w, h = 6 * inch, 4 * inch
    x = (W - w) / 2
    gap = (H - 2 * h) / 3
    card(c, x, H - gap - h, w, h)
    card(c, x, gap, w, h)
    c.setFont("Helvetica", 7); c.setFillColor(MUTED)
    c.drawCentredString(W / 2, H - gap / 2 - 3, "Cut along the dashed lines  ·  each card is 6 x 4 in  ·  print at 100% / Actual size")
    c.drawRightString(W - M, 12, "Corn_Can  |  Recipe Binder  |  personal use  |  p. %d" % page)


def p_family(c, W, H, page):
    header(c, W, H, "Family Recipe", "Save the recipe - and the story behind it.")
    y = H - 92
    fields(c, M, y, W - 2 * M, ["Recipe name", ("Recipe from", "Relationship"), ("Served at / for", "Year")], 24)
    y -= 3 * 24 + 6
    bw = 190; bh = 150
    c.setStrokeColor(SAGE); c.setDash(4, 3); c.roundRect(W - M - bw, y - bh, bw, bh, 8, stroke=1, fill=0); c.setDash()
    c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 9); c.drawCentredString(W - M - bw / 2, y - bh / 2, "Photo")
    label(c, M, y, "The story", W - 2 * M - bw - 16)
    ruled(c, M, y - 6, W - 2 * M - bw - 16, y - bh, 19)
    y -= bh + 24
    colL = (W - 2 * M) * 0.38
    label(c, M, y, "Ingredients", colL - 14); ruled(c, M, y - 6, colL - 14, 46, 19, bullets=True)
    xR = M + colL + 6
    label(c, xR, y, "Directions", W - M - xR); ruled(c, xR, y - 6, W - M - xR, 46, 19, numbered=True)
    footer(c, W, page)


def p_totry(c, W, H, page):
    header(c, W, H, "Recipes to Try", "Saved a recipe online or in a cookbook? List it here so you don't forget it.")
    cw = scale([180, 150, 70, 40, 40, 60], W)
    table(c, M, H - 90, cw, ["Recipe", "Where to find it (book, site, page)", "Date tried", "Liked?", "Keep?", "Notes"], 30, 21)
    footer(c, W, page)


def p_meal(c, W, H, page):
    header(c, W, H, "Weekly Meal Plan & Grocery List", "Week of: ____________________")
    days = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
    cw = scale([40, 120, 120, 120, 80], W)
    y = table(c, M, H - 90, cw, ["Day", "Breakfast", "Lunch", "Dinner", "Snacks / notes"], 7, 34, first=days)
    y -= 26
    label(c, M, y, "Grocery list", W - 2 * M); y -= 10
    cats = ["Produce", "Meat & Fish", "Dairy & Eggs", "Pantry", "Frozen", "Bakery", "Other"]
    cols = 4; gw = (W - 2 * M - (cols - 1) * 10) / cols
    rows = 2
    gh = (y - 44 - 10) / rows
    for i in range(8):
        x = M + (i % cols) * (gw + 10); yt = y - (i // cols) * (gh + 10)
        c.setFillColor(CREAM); c.roundRect(x, yt - gh, gw, gh, 6, stroke=0, fill=1)
        c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 8.5); c.drawString(x + 8, yt - 14, (cats[i] if i < len(cats) else "").upper())
        ruled(c, x + 8, yt - 18, gw - 16, yt - gh + 4, 16, bullets=True)
    footer(c, W, page)


def p_party(c, W, H, page):
    header(c, W, H, "Holiday / Party Menu Planner", "Occasion: ____________________   Date: ____________   Guests: _____")
    y = H - 90
    cw = scale([90, 170, 70, 80, 110], W)
    y = table(c, M, y, cw, ["Course", "Dish / recipe", "Serves", "Make ahead?", "Who brings / notes"], 9, 22,
              first=["Appetizers", "", "Main", "", "Sides", "", "", "Dessert", "Drinks"]) - 24
    half = (W - 2 * M - 16) / 2
    label(c, M, y, "Cooking timeline", half)
    ys = y - 22
    for t in ["2-3 days before", "1 day before", "Morning of", "2 hours before", "Just before serving"]:
        c.setFillColor(TXT); c.setFont("Helvetica-Bold", 8.5); c.drawString(M, ys, t)
        c.setStrokeColor(LINE); c.line(M, ys - 18, M + half, ys - 18); c.line(M + 96, ys - 2, M + half, ys - 2)
        ys -= 40
    xR = M + half + 16
    label(c, xR, y, "Shopping list", half)
    ruled(c, xR, y - 6, half, 46, 18, bullets=True)
    footer(c, W, page)


def p_pantry(c, W, H, page):
    header(c, W, H, "Pantry & Freezer Inventory", "Know what you have before you shop. Use pencil and update as you go.")
    half = (W - 2 * M - 16) / 2
    for k, (t, heads) in enumerate([("Pantry", ["Item", "Qty", "Best by"]), ("Freezer", ["Item", "Qty", "Frozen on"])]):
        x = M + k * (half + 16)
        label(c, x, H - 90, t, half)
        cw = [half * 0.56, half * 0.16, half * 0.28]
        table(c, x, H - 100, cw, heads, 30, 20.5)
    footer(c, W, page)


def p_conv(c, W, H, page):
    header(c, W, H, "Kitchen Conversion Charts", "US measures to metric. Metric values are rounded.")
    y = H - 92
    half = (W - 2 * M - 16) / 2
    label(c, M, y, "Volume", half)
    vol = [("1/4 tsp", "", "1.2 mL"), ("1/2 tsp", "", "2.5 mL"), ("1 tsp", "", "5 mL"), ("1 tbsp", "3 tsp", "15 mL"),
           ("1/8 cup", "2 tbsp · 1 fl oz", "30 mL"), ("1/4 cup", "4 tbsp", "59 mL"), ("1/3 cup", "5 tbsp + 1 tsp", "79 mL"),
           ("1/2 cup", "8 tbsp · 4 fl oz", "118 mL"), ("2/3 cup", "10 tbsp + 2 tsp", "158 mL"), ("3/4 cup", "12 tbsp · 6 fl oz", "177 mL"),
           ("1 cup", "16 tbsp · 8 fl oz", "237 mL"), ("1 pint", "2 cups", "473 mL"), ("1 quart", "4 cups", "946 mL"), ("1 gallon", "16 cups", "3.79 L")]
    cw = [half * 0.28, half * 0.44, half * 0.28]
    yb = table(c, M, y - 8, cw, ["US", "Equals", "Metric"], len(vol), 18)
    yy = y - 8 - 18
    for a, b, m in vol:
        yy -= 18
        c.setFillColor(TXT); c.setFont("Helvetica-Bold", 9); c.drawString(M + 6, yy + 5.5, a)
        c.setFont("Helvetica", 9); c.drawString(M + cw[0] + 6, yy + 5.5, b); c.drawString(M + cw[0] + cw[1] + 6, yy + 5.5, m)
    xR = M + half + 16
    label(c, xR, y, "Weight", half)
    wt = [("1 oz", "28 g"), ("2 oz", "57 g"), ("4 oz (1/4 lb)", "113 g"), ("8 oz (1/2 lb)", "227 g"), ("12 oz (3/4 lb)", "340 g"),
          ("16 oz (1 lb)", "454 g"), ("2.2 lb", "1 kg")]
    cw2 = [half * 0.55, half * 0.45]
    table(c, xR, y - 8, cw2, ["US", "Metric"], len(wt), 18)
    yy = y - 8 - 18
    for a, m in wt:
        yy -= 18
        c.setFillColor(TXT); c.setFont("Helvetica-Bold", 9); c.drawString(xR + 6, yy + 5.5, a)
        c.setFont("Helvetica", 9); c.drawString(xR + cw2[0] + 6, yy + 5.5, m)
    yy -= 28
    label(c, xR, yy, "Butter (US sticks)", half); yy -= 18
    for t in ["1 stick = 1/2 cup = 8 tbsp = 4 oz = 113 g", "2 sticks = 1 cup = 16 tbsp = 8 oz = 227 g"]:
        c.setFillColor(TXT); c.setFont("Helvetica", 9); c.drawString(xR, yy, t); yy -= 15
    y = yb - 26
    label(c, M, y, "Oven temperatures", W - 2 * M)
    ov = [(250, 120, "1/2"), (275, 140, "1"), (300, 150, "2"), (325, 160, "3"), (350, 180, "4"), (375, 190, "5"),
          (400, 200, "6"), (425, 220, "7"), (450, 230, "8"), (475, 245, "9")]
    n = len(ov) + 1; cwid = (W - 2 * M) / n
    rowsl = ["°F", "°C", "Gas"]
    for ri, lab in enumerate(rowsl):
        yy = y - 10 - ri * 20
        c.setFillColor(SAGE if ri == 0 else (LIGHT if ri == 1 else white))
        c.rect(M, yy - 20, W - 2 * M, 20, stroke=0, fill=1)
        c.setFillColor(white if ri == 0 else TXT); c.setFont("Helvetica-Bold", 9); c.drawCentredString(M + cwid / 2, yy - 13, lab)
        for k, row in enumerate(ov):
            c.setFont("Helvetica-Bold" if ri == 0 else "Helvetica", 9)
            c.drawCentredString(M + cwid * (k + 1.5), yy - 13, str(row[ri]))
    c.setStrokeColor(LINE); c.rect(M, y - 70, W - 2 * M, 60, stroke=1, fill=0)
    c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 8)
    c.drawString(M, y - 84, "°C values are rounded. Ovens vary - use an oven thermometer if your results are off.")
    footer(c, W, page)


def p_temps(c, W, H, page):
    header(c, W, H, "Cooking Temperatures & Kitchen Notes", "Check doneness with a food thermometer.")
    y = H - 92
    label(c, M, y, "Safe minimum internal temperatures (USDA / FoodSafety.gov)", W - 2 * M)
    rows = [("Poultry - whole, pieces & ground", "165 °F", "74 °C", ""),
            ("Ground meat - beef, pork, veal, lamb", "160 °F", "71 °C", ""),
            ("Beef, pork, veal & lamb - steaks, roasts, chops", "145 °F", "63 °C", "Rest 3 minutes"),
            ("Fish & shellfish", "145 °F", "63 °C", ""),
            ("Egg dishes", "160 °F", "71 °C", ""),
            ("Leftovers & casseroles", "165 °F", "74 °C", "")]
    cw = scale([260, 70, 70, 120], W)
    table(c, M, y - 8, cw, ["Food", "°F", "°C", "Note"], len(rows), 20)
    yy = y - 8 - 18
    for r in rows:
        yy -= 20; xx = M
        for k, v in enumerate(r):
            c.setFillColor(TXT); c.setFont("Helvetica-Bold" if k == 1 else "Helvetica", 9); c.drawString(xx + 6, yy + 6.5, v); xx += cw[k]
    y = yy - 12
    c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 8)
    c.drawString(M, y, "Source: U.S. food safety guidance (FoodSafety.gov). Always check the latest official guidance where you live.")
    y -= 28
    label(c, M, y, "My substitutions & tricks", W - 2 * M)
    cw = scale([170, 170, 180], W)
    y = table(c, M, y - 8, cw, ["If a recipe calls for...", "I can use...", "Notes"], 9, 21) - 24
    label(c, M, y, "Family preferences & allergies", W - 2 * M)
    cw = scale([120, 200, 200], W)
    table(c, M, y - 8, cw, ["Name", "Allergies / avoids", "Loves"], 6, 21)
    footer(c, W, page)


def p_notes(c, W, H, page):
    header(c, W, H, "Notes", "Kitchen tips, oven quirks, recipe ideas.")
    lines(c, H - 96, W, 40, 22)
    footer(c, W, page)


def build(path, size):
    W, H = size
    c = canvas.Canvas(path, pagesize=size)
    c.setTitle("Recipe Binder - Corn_Can"); c.setAuthor("Corn_Can")
    pages = [p_cover, p_howto, p_index, p_divider, p_recipe, p_cards, p_family, p_totry, p_meal, p_party,
             p_pantry, p_conv, p_temps, p_notes]
    for i, fn in enumerate(pages):
        fn(c, W, H, i + 1); c.showPage()
    c.save()


out = sys.argv[1]
build(out + "/recipe-binder-letter.pdf", letter)
build(out + "/recipe-binder-a4.pdf", A4)
print("ok")
