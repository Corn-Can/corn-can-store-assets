"""30-Day Declutter Challenge printable PDF (US Letter & A4)."""
import sys
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from _binder_helpers import *


def foot(c, W, page):
    c.setFont("Helvetica", 7); c.setFillColor(MUTED)
    c.drawRightString(W - M, 16, "Corn_Can  |  30-Day Declutter Challenge  |  personal use  |  p. %d" % page)


TASKS = [
    "Clear the kitchen counters", "Junk drawer", "Expired food & spices", "Mugs, cups & water bottles",
    "Food storage containers (match lids)", "Bathroom cabinet & expired toiletries", "Towels & bedding",
    "Nightstand & under the bed", "Clothes you didn't wear this year", "Shoes & bags", "Coats, hats & gloves",
    "Books & magazines", "Paper pile: mail & receipts", "Old manuals, cables & chargers", "Entryway & catch-all spots",
    "Living room surfaces", "DVDs, games & decor", "Kids' toys (keep a 'rotate' box)", "Craft & hobby supplies",
    "Cleaning supplies", "Laundry room", "Linen closet", "Batteries, bulbs & spare parts",
    "Car: trunk, glovebox & seats", "Purse, wallet & work bag", "Digital: phone photos & apps",
    "Digital: email inbox & subscriptions", "Garage / storage: one shelf", "Take donations out of the house",
    "Celebrate & walk through the house"]
PAGES = ["Cover", "How to Use (this page)", "My Declutter Goals", "30-Day Challenge Calendar",
         "30-Day Challenge Checklist (Days 1-15)", "30-Day Challenge Checklist (Days 16-30)",
         "Room-by-Room Checklist: Kitchen, Bath, Bedroom", "Room-by-Room Checklist: Living, Entry, Kids, Storage",
         "Room Declutter Worksheet", "Keep / Donate / Sell / Toss Tally", "Maybe Box Log", "Sell Log",
         "Donation Log", "500 Things Out Tracker", "Keep It Clutter-Free Routine", "Notes"]


def p_cover(c, W, H, page):
    c.setFillColor(DARK); c.rect(0, 0, W, H, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(0, H * 0.42, W, 10, stroke=0, fill=1)
    cx, cy = W / 2, H * 0.66
    # simple box + arrow icon
    c.setFillColor(CORN); c.rect(cx - 90, cy - 80, 180, 120, stroke=0, fill=1)
    c.setFillColor(DARK); c.rect(cx - 90, cy + 20, 180, 20, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(cx - 100, cy + 22, 200, 16, stroke=0, fill=1)
    c.setStrokeColor(DARK); c.setLineWidth(6); c.line(cx, cy - 55, cx, cy + 5)
    p = c.beginPath(); p.moveTo(cx - 24, cy - 10); p.lineTo(cx, cy + 18); p.lineTo(cx + 24, cy - 10)
    c.drawPath(p, stroke=1, fill=0)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 40); c.drawCentredString(W / 2, H * 0.34, "30-Day Declutter")
    c.drawCentredString(W / 2, H * 0.34 - 44, "Challenge")
    c.setFillColor(CORN); c.setFont("Helvetica", 13)
    c.drawCentredString(W / 2, H * 0.34 - 74, "One small area a day  ·  Room checklists  ·  Donate / Sell / Toss logs")
    c.setFillColor(white); c.setFont("Helvetica", 12)
    for i, t in enumerate(["Name:", "Start date:"]):
        y = H * 0.18 - i * 26
        c.drawString(W / 2 - 150, y, t); c.setStrokeColor(CORN); c.setLineWidth(1); c.line(W / 2 - 70, y - 2, W / 2 + 150, y - 2)
    c.setFont("Helvetica", 8); c.setFillColor(HexColor("#B8C2C8"))
    c.drawCentredString(W / 2, 30, "Corn_Can  |  undated  |  print the pages you need, as many times as you need")


def p_howto(c, W, H, page):
    header(c, W, H, "How to Use This Declutter Challenge", "Small daily wins add up to a calmer home.")
    steps = [("1. Print", "Print the whole set once. Reprint the Room Worksheet, Tally and logs whenever you need more."),
             ("2. Why", "Fill in My Declutter Goals: why you're doing this, your problem spots and a reward for finishing."),
             ("3. Daily", "Do one task a day from the 30-Day Checklist (15-30 minutes). Start any day - the calendar is undated."),
             ("4. Decide", "Sort what you find into Keep, Donate, Sell, Toss or the Maybe Box. Tally it so you can see progress."),
             ("5. Get it out", "Log items to sell and donations, and take them out of the house within a week."),
             ("6. Keep it", "Color in the 500 Things Out tracker, then use the routine page so clutter doesn't creep back.")]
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
        c.setFillColor(TXT); c.setFont("Helvetica", 9) if len(t) > 42 else c.setFont("Helvetica", 9.5)
        c.drawString(xx + 20, yy, t)
    y -= half * 18 + 18
    wrap_draw(c, M, y, "Tip: skip any task that doesn't fit your home and swap in your own. Missed a day? Just pick up where you left off - the goal is progress, not perfection.", 8.5, W - 2 * M, 12, "Helvetica-Oblique", MUTED)
    foot(c, W, page)


def p_goals(c, W, H, page):
    header(c, W, H, "My Declutter Goals", "Write it down - your 'why' keeps you going on day 12.")
    y = H - 96
    label(c, M, y, "Why I want to declutter", W - 2 * M); y -= 8
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    for _ in range(4): y -= 22; c.line(M, y, W - M, y)
    y -= 28
    label(c, M, y, "How I want my home to feel", W - 2 * M); y -= 8
    for _ in range(2): y -= 22; c.line(M, y, W - M, y)
    y -= 28
    label(c, M, y, "My clutter hot spots (rank 1 = worst)", W - 2 * M)
    cw = scale([50, 240, 250], W)
    y = table(c, M, y - 8, cw, ["Rank", "Area", "What's there / why it builds up"], 6, 22, ["1", "2", "3", "4", "5", "6"]) - 26
    label(c, M, y, "Rules for myself", W - 2 * M); y -= 22
    y = checklist(c, M + 4, y, W - 2 * M, ["If I haven't used it in a year, it goes", "No buying storage before decluttering",
                                            "Donations leave the house within 7 days", "One in, one out for clothes",
                                            "", ""], 2, 21, 10) - 14
    label(c, M, y, "My reward for finishing", W - 2 * M); y -= 30
    c.setStrokeColor(LINE); c.line(M, y, W - M, y)
    foot(c, W, page)


def p_calendar(c, W, H, page):
    header(c, W, H, "30-Day Challenge Calendar", "Write the date in each box. Color it in when the day's task is done.")
    y0 = H - 92; cols, rows = 5, 6
    gw = (W - 2 * M) / cols; gh = (y0 - 44) / rows
    for i in range(30):
        col, row = i % cols, i // cols
        x = M + col * gw; ytop = y0 - row * gh
        c.setStrokeColor(LINE); c.setLineWidth(0.8); c.rect(x + 3, ytop - gh + 3, gw - 6, gh - 6, stroke=1, fill=0)
        c.setFillColor(CORN); c.roundRect(x + 8, ytop - 26, 46, 18, 5, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 9.5); c.drawCentredString(x + 31, ytop - 21, "DAY %d" % (i + 1))
        c.setStrokeColor(LINE); c.line(x + 60, ytop - 22, x + gw - 10, ytop - 22)
        c.setFillColor(MUTED); c.setFont("Helvetica", 6.5); c.drawString(x + 62, ytop - 30, "date")
        words = TASKS[i].split(" "); line_, yy = "", ytop - 44
        c.setFillColor(TXT)
        for wd in words:
            t = (line_ + " " + wd).strip()
            if c.stringWidth(t, "Helvetica", 8.5) > gw - 20:
                c.setFont("Helvetica", 8.5); c.drawString(x + 9, yy, line_); yy -= 11; line_ = wd
            else:
                line_ = t
        c.setFont("Helvetica", 8.5); c.drawString(x + 9, yy, line_)
    foot(c, W, page)


def p_list(c, W, H, page, start):
    header(c, W, H, "30-Day Challenge Checklist (Days %d-%d)" % (start + 1, start + 15),
           "15-30 minutes a day. Count what leaves: donate (D), sell (S), toss / recycle (T).")
    cw = scale([36, 210, 62, 34, 34, 34, 130], W)
    heads = ["Day", "Task", "Date", "D", "S", "T", "Notes / what I found"]
    yb = table(c, M, H - 92, cw, heads, 15, 36)
    yy = H - 92 - 18
    for k in range(15):
        yy -= 36
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 10); c.drawCentredString(M + cw[0] / 2, yy + 14, str(start + k + 1))
        c.setStrokeColor(SAGE); c.setLineWidth(1); c.rect(M + cw[0] + 6, yy + 13, 9, 9, stroke=1, fill=0)
        c.setFillColor(TXT); c.setFont("Helvetica", 9); c.drawString(M + cw[0] + 21, yy + 14, TASKS[start + k])
    c.setFillColor(TXT); c.setFont("Helvetica-Bold", 10)
    c.drawString(M, yb - 24, "Items out this half:   Donate ______    Sell ______    Toss ______    Total ______")
    foot(c, W, page)


ROOMS1 = {"Kitchen": ["Counters cleared", "Duplicate utensils", "Unused gadgets", "Chipped dishes & mugs",
                      "Containers without lids", "Expired pantry food", "Expired spices", "Fridge & freezer",
                      "Under the sink", "Cookbooks", "Junk drawer", "Bags & wraps"],
          "Bathroom": ["Expired toiletries & makeup", "Old towels", "Hair tools", "Hotel samples",
                       "Shower caddy", "Under the sink", "Nail & hair accessories", "Cleaning products"],
          "Bedroom & closet": ["Clothes that don't fit", "Clothes not worn this year", "Worn-out shoes",
                               "Bags & belts", "Socks & underwear", "Nightstand", "Under the bed", "Extra hangers",
                               "Jewelry", "Bedding sets"]}
ROOMS2 = {"Living room": ["Coffee table & surfaces", "Remotes & cables", "Books & magazines", "DVDs & games",
                          "Decor you don't love", "Throw pillows & blankets", "Plants (dead or fake & dusty)", "Paper piles"],
          "Entry & mudroom": ["Shoes", "Coats & jackets", "Hats, gloves & scarves", "Umbrellas", "Keys & mail spot", "Bags & reusable totes"],
          "Kids' rooms & toys": ["Broken toys", "Toys with missing pieces", "Outgrown clothes", "Outgrown books",
                                 "Art supplies (dried markers)", "Party favors", "Stuffed animals", "School papers (keep a few)"],
          "Garage & storage": ["Old paint & chemicals (dispose safely)", "Sports gear", "Holiday decor", "Tools & duplicates",
                               "Boxes never unpacked", "Furniture not used", "Car items", "Seasonal items"]}


def p_rooms(c, W, H, page, rooms, title_):
    header(c, W, H, title_, "Check off each spot as you finish it. Add your own on the blank lines.")
    y = H - 94
    for name, items in rooms.items():
        c.setFillColor(CORN); c.roundRect(M, y - 6, W - 2 * M, 22, 6, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawString(M + 10, y + 1, name)
        y -= 24
        y = checklist(c, M + 6, y, W - 2 * M - 6, items + ["", ""], 2, 19, 9.5) - 12
    foot(c, W, page)


def p_room_ws(c, W, H, page):
    header(c, W, H, "Room Declutter Worksheet", "One sheet per room. Reprint as needed.")
    y = H - 96
    y = fields(c, M, y, W - 2 * M, [("Room:", "Date started:", "Date done:")], 24)
    c.setFillColor(TXT); c.setFont("Helvetica-Bold", 8.5); c.drawString(M, y, "How it feels now (circle):")
    for i in range(5):
        c.setStrokeColor(SAGE); c.circle(M + 150 + i * 30, y + 3, 9, stroke=1, fill=0)
        c.setFont("Helvetica", 8.5); c.drawCentredString(M + 150 + i * 30, y, str(i + 1))
    c.setFillColor(MUTED); c.setFont("Helvetica", 8); c.drawString(M + 150 + 5 * 30, y, "1 = overwhelming, 5 = calm")
    y -= 30
    label(c, M, y, "Zones in this room", W - 2 * M)
    cw = scale([150, 70, 70, 70, 70, 110], W)
    y = table(c, M, y - 8, cw, ["Zone (shelf, drawer...)", "Keep", "Donate", "Sell", "Toss", "Done"], 8, 24) - 26
    label(c, M, y, "What I'm keeping & where it lives now", W - 2 * M); y -= 8
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    for _ in range(4): y -= 22; c.line(M, y, W - M, y)
    y -= 28
    label(c, M, y, "Need to buy / fix (only after decluttering)", W - 2 * M); y -= 8
    for _ in range(3): y -= 22; c.line(M, y, W - M, y)
    y -= 28
    label(c, M, y, "After: how it feels now (1-5) and what I'll keep doing", W - 2 * M); y -= 8
    while y - 22 > 40: y -= 22; c.line(M, y, W - M, y)
    foot(c, W, page)


def p_tally(c, W, H, page):
    header(c, W, H, "Keep / Donate / Sell / Toss Tally", "Make a tally mark for every item. Total each week.")
    cols = ["Week", "Donate", "Sell", "Toss / recycle", "Maybe box", "Total out"]
    cw = scale([60, 110, 110, 110, 90, 70], W)
    yb = table(c, M, H - 92, cw, cols, 5, 64, ["Week 1", "Week 2", "Week 3", "Week 4", "Week 5"])
    y = yb - 30
    label(c, M, y, "Grand total", W - 2 * M); y -= 24
    y = fields(c, M, y, W - 2 * M, [("Donated:", "Sold:", "Tossed:"), ("Total items out:", "Money made from selling: $")], 26)
    y -= 10
    label(c, M, y, "Biggest wins", W - 2 * M); y -= 8
    c.setStrokeColor(LINE)
    while y - 22 > 40: y -= 22; c.line(M, y, W - M, y)
    foot(c, W, page)


def p_maybe(c, W, H, page):
    header(c, W, H, "Maybe Box Log", "Not sure? Box it, date it, and decide later. If you didn't miss it, let it go.")
    cw = scale([70, 170, 80, 80, 140], W)
    table(c, M, H - 92, cw, ["Date boxed", "Item", "Decide by", "Missed it?", "Decision (K / D / S / T)"], 26, 24)
    foot(c, W, page)


def p_sell(c, W, H, page):
    header(c, W, H, "Sell Log", "List it, track it, and donate anything that hasn't sold by your cut-off date.")
    y = fields(c, M, H - 96, W - 2 * M, [("Cut-off date for unsold items:", "Money goal: $")], 24)
    cw = scale([150, 90, 60, 60, 60, 60, 60], W)
    yb = table(c, M, y - 4, cw, ["Item", "Where listed", "Listed", "Price", "Sold on", "Sold for", "Fees"], 22, 24)
    c.setFillColor(TXT); c.setFont("Helvetica-Bold", 10)
    c.drawString(M, yb - 22, "Total sold: $________     Total fees: $________     Money made: $________")
    foot(c, W, page)


def p_donate(c, W, H, page):
    header(c, W, H, "Donation Log", "Keep a record of what you gave away. Staple receipts to the back.")
    cw = scale([70, 120, 200, 80, 70], W)
    yb = table(c, M, H - 92, cw, ["Date", "Where donated", "Items (bags / boxes / description)", "Your est. value", "Receipt?"], 24, 26)
    c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 8)
    c.drawString(M, yb - 18, "For your own records only. Ask a tax professional if you plan to claim donations on a tax return.")
    foot(c, W, page)


def p_500(c, W, H, page):
    header(c, W, H, "500 Things Out Tracker", "Color in one square for every item that leaves your home.")
    cols, rows = 20, 25
    y0 = H - 90; gw = (W - 2 * M) / cols; gh = min((y0 - 70) / rows, gw)
    for i in range(500):
        col, row = i % cols, i // cols
        x = M + col * gw; y = y0 - (row + 1) * gh
        c.setStrokeColor(LINE); c.setLineWidth(0.6); c.rect(x, y, gw, gh, stroke=1, fill=0)
        n = i + 1
        c.setFillColor(SAGE if n % 50 == 0 else MUTED)
        c.setFont("Helvetica-Bold" if n % 50 == 0 else "Helvetica", 6.5)
        c.drawCentredString(x + gw / 2, y + gh / 2 - 2.5, str(n))
    yb = y0 - rows * gh - 24
    c.setFillColor(TXT); c.setFont("Helvetica-Bold", 10)
    c.drawString(M, yb, "Milestone rewards:  100 ____________   250 ____________   500 ____________")
    foot(c, W, page)


def p_routine(c, W, H, page):
    header(c, W, H, "Keep It Clutter-Free Routine", "Five minutes a day keeps the 30-day results.")
    y = H - 92
    blocks = [("Daily (5-10 minutes)", ["Clear kitchen counters at night", "Put mail in one spot, recycle junk mail",
                                        "Reset the living room", "Put away clean laundry", "", ""]),
              ("Weekly", ["Empty the 'drop zone' by the door", "Check the fridge before shopping",
                          "Take donations to the car", "Delete screenshots & downloads", "", ""]),
              ("Monthly", ["One drawer or shelf refresh", "Check the Maybe Box dates",
                           "Unsubscribe from 3 marketing emails", "Review subscriptions", "", ""]),
              ("Seasonally", ["Swap & edit seasonal clothes", "Toy rotation", "Pantry & freezer check",
                              "Paperwork: shred what you don't need", "", ""])]
    for name, items in blocks:
        c.setFillColor(CORN); c.roundRect(M, y - 6, W - 2 * M, 22, 6, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawString(M + 10, y + 1, name)
        y -= 24
        y = checklist(c, M + 6, y, W - 2 * M - 6, items, 2, 20, 10) - 14
    label(c, M, y, "One in, one out tracker", W - 2 * M)
    cw = scale([80, 190, 190, 80], W)
    table(c, M, y - 8, cw, ["Date", "New item in", "Item out", "Done"], max(3, int((y - 8 - 18 - 40) // 22)), 22)
    foot(c, W, page)


def p_notes(c, W, H, page):
    header(c, W, H, "Notes", "Ideas, measurements, things to remember.")
    lines(c, H - 96, W, 40, 22)
    foot(c, W, page)


def build(path, size):
    W, H = size
    c = canvas.Canvas(path, pagesize=size)
    c.setTitle("30-Day Declutter Challenge - Corn_Can"); c.setAuthor("Corn_Can")
    pages = [p_cover, p_howto, p_goals, p_calendar, lambda c, W, H, p: p_list(c, W, H, p, 0),
             lambda c, W, H, p: p_list(c, W, H, p, 15),
             lambda c, W, H, p: p_rooms(c, W, H, p, ROOMS1, "Room-by-Room: Kitchen, Bath, Bedroom"),
             lambda c, W, H, p: p_rooms(c, W, H, p, ROOMS2, "Room-by-Room: Living, Entry, Kids, Storage"),
             p_room_ws, p_tally, p_maybe, p_sell, p_donate, p_500, p_routine, p_notes]
    assert len(pages) == len(PAGES) and len(TASKS) == 30
    for i, fn in enumerate(pages):
        fn(c, W, H, i + 1); c.showPage()
    c.save()


out = sys.argv[1]
build(out + "/declutter-challenge-letter.pdf", letter)
build(out + "/declutter-challenge-a4.pdf", A4)
print("ok")
