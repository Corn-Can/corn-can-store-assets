"""Kids Birthday Party Planner printable PDF (US Letter & A4)."""
import sys
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from _binder_helpers import *

NAME = "Kids Birthday Party Planner"
PINK = HexColor("#F7D6D0")


def foot(c, W, page):
    c.setFont("Helvetica", 7); c.setFillColor(MUTED)
    c.drawRightString(W - M, 16, "Corn_Can  |  %s  |  personal use  |  p. %d" % (NAME, page))


def box(c, x, y, w, h, title=None, lined=0, gap=18, fill=None):
    if fill:
        c.setFillColor(fill); c.roundRect(x, y - h, w, h, 8, stroke=0, fill=1)
    c.setStrokeColor(SAGE); c.setLineWidth(1); c.roundRect(x, y - h, w, h, 8, stroke=1, fill=0)
    yy = y - 6
    if title:
        c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 9.5); c.drawString(x + 10, y - 16, title.upper()); yy = y - 22
    if lined:
        c.setStrokeColor(LINE); c.setLineWidth(0.6)
        while yy - gap > y - h + 4:
            yy -= gap; c.line(x + 10, yy, x + w - 10, yy)


def balloon(c, x, y, r, col):
    c.setFillColor(col); c.setStrokeColor(col); c.ellipse(x - r, y - r * 1.2, x + r, y + r * 1.2, stroke=0, fill=1)
    p = c.beginPath(); p.moveTo(x - 4, y - r * 1.2 - 5); p.lineTo(x + 4, y - r * 1.2 - 5); p.lineTo(x, y - r * 1.2); p.close()
    c.drawPath(p, stroke=0, fill=1)
    c.setStrokeColor(HexColor("#B8C2C8")); c.setLineWidth(1)
    p = c.beginPath(); p.moveTo(x, y - r * 1.2 - 5); p.curveTo(x - 10, y - r * 2, x + 10, y - r * 2.6, x, y - r * 3.4)
    c.drawPath(p, stroke=1, fill=0)


def p_cover(c, W, H, page):
    c.setFillColor(DARK); c.rect(0, 0, W, H, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(0, H * 0.42, W, 10, stroke=0, fill=1)
    for (dx, dy, r, col) in ((-80, 40, 34, CORN), (0, 70, 40, PINK), (80, 36, 34, HexColor("#84A98C"))):
        balloon(c, W / 2 + dx, H * 0.62 + dy, r, col)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 36); c.drawCentredString(W / 2, H * 0.34, "Kids Birthday Party Planner")
    c.setFillColor(CORN); c.setFont("Helvetica", 12.5)
    c.drawCentredString(W / 2, H * 0.34 - 30, "Timeline  ·  Guest list & RSVPs  ·  Budget  ·  Food  ·  Games  ·  Thank-yous")
    c.setFillColor(white); c.setFont("Helvetica", 12)
    for i, t in enumerate(["Birthday child:", "Turning:", "Party date:"]):
        y = H * 0.21 - i * 26
        c.drawString(W / 2 - 150, y, t); c.setStrokeColor(CORN); c.setLineWidth(1); c.line(W / 2 - 40, y - 2, W / 2 + 150, y - 2)
    c.setFont("Helvetica", 8); c.setFillColor(HexColor("#B8C2C8"))
    c.drawCentredString(W / 2, 30, "Corn_Can  |  undated  |  print the pages you need, for every party")


def p_howto(c, W, H, page):
    header(c, W, H, "How to Use This Planner", "One party, one stack of pages. Undated - reuse it every birthday.")
    steps = [("1. Big picture", "Fill in Party at a Glance first: date, time, place, theme, guest count and total budget. Every other page follows from it."),
             ("2. Timeline", "Work down the 6-week checklist. Tick items as you go so nothing is left for the night before."),
             ("3. Guests & budget", "List every invited family with contact details and track RSVPs, allergies and siblings. Log costs on the Budget page as you spend."),
             ("4. Food, games, supplies", "Plan the menu and cake, build a shopping list, pick games with the supplies they need and tick off decorations and party-bag items."),
             ("5. Party day", "Use the Party Day Schedule to plan the 2-3 hours minute by minute, and who is helping with what."),
             ("6. After the party", "Record gifts as they are opened, tick thank-you notes as they go out, and keep a memory page for next year."),
             ("Printing", "US Letter and A4 files are included. Print at 100% / 'actual size'. The invitation and thank-you cards print 4 per page - cut on the dotted lines. Use card stock for sturdier cards.")]
    y = H - 100
    for t, d in steps:
        c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 11); c.drawString(M, y, t)
        c.setFillColor(TXT); c.setFont("Helvetica", 10)
        words, line, yy = d.split(), "", y - 16
        for w_ in words:
            if c.stringWidth(line + " " + w_, "Helvetica", 10) > W - 2 * M:
                c.drawString(M, yy, line.strip()); yy -= 14; line = ""
            line += " " + w_
        c.drawString(M, yy, line.strip()); y = yy - 26
    label(c, M, y - 4, "Pages in this planner", 200)
    pages = ["Party at a Glance", "6-Week Party Timeline", "Guest List & RSVP Tracker", "Party Budget", "Food, Cake & Shopping List",
             "Party Day Schedule", "Games & Activities", "Decorations & Supplies Checklist", "Gift Log & Thank-You Tracker",
             "Fill-in Invitations (4 per page)", "Thank-You Cards (4 per page)", "Party Memories"]
    checklist(c, M, y - 24, W - 2 * M, pages, cols=2, lh=17)
    foot(c, W, page)


def p_glance(c, W, H, page):
    header(c, W, H, "Party at a Glance", "The key details on one page.")
    y = H - 100
    y = fields(c, M, y, W - 2 * M, [("Birthday child:", "Age turning:"), ("Party date:", "Start time:", "End time:"),
                                    ("Location / venue:",), ("Address:",), ("Venue contact:", "Phone:"),
                                    ("Theme:", "Colors:"), ("Guests invited:", "Kids:", "Adults:"),
                                    ("RSVP by:", "RSVP to (phone / email):"), ("Total budget: $", "Rain plan:")], lh=26)
    bw = (W - 2 * M - 16) / 2
    box(c, M, y - 6, bw, 160, "Party ideas", lined=1)
    box(c, M + bw + 16, y - 6, bw, 160, "Birthday child's wish list", lined=1)
    y2 = y - 182
    box(c, M, y2, bw, y2 - 40, "Helpers & what they're doing", lined=1)
    box(c, M + bw + 16, y2, bw, y2 - 40, "Notes", lined=1)
    foot(c, W, page)


def p_timeline(c, W, H, page):
    header(c, W, H, "6-Week Party Timeline", "Tick each task as you go. Add your own on the blank lines.")
    blocks = [("6 weeks before", ["Set the date, time and budget", "Choose a theme with your child", "Book the venue or plan the space at home", "Draft the guest list"]),
              ("4 weeks before", ["Send invitations", "Book entertainer / activity (if any)", "Order or plan the cake", "Plan the menu"]),
              ("3 weeks before", ["Buy or make decorations", "Plan games and activities", "Order party favors / bag items", "Ask helpers to join"]),
              ("2 weeks before", ["Follow up on missing RSVPs", "Note allergies and dietary needs", "Plan the party day schedule", "Buy non-perishable food and drinks"]),
              ("1 week before", ["Confirm venue, cake and entertainer", "Make the shopping list for fresh food", "Assemble party bags", "Charge camera / phone, make a playlist"]),
              ("1-2 days before", ["Shop for fresh food", "Clean and set up the party space", "Prepare game supplies and prizes", "Pick up or bake the cake"]),
              ("Party day", ["Decorate and set the table", "Set out food and drinks", "Candles, lighter and knife ready", "Have fun - take photos!"]),
              ("After the party", ["Write down gifts received", "Send thank-you notes", "Return borrowed items", "Note ideas for next year"])]
    cw = (W - 2 * M - 16) / 2
    y0 = H - 90
    bh = (y0 - 40) / 4 - 10
    for i, (t, items) in enumerate(blocks):
        col, row = i % 2, i // 2
        x = M + col * (cw + 16); y = y0 - row * (bh + 10)
        box(c, x, y, cw, bh, t)
        yy = y - 36
        for it in items + ["", ""]:
            c.setStrokeColor(SAGE); c.setLineWidth(1); c.rect(x + 10, yy - 2, 9, 9, stroke=1, fill=0)
            if it:
                c.setFillColor(TXT); c.setFont("Helvetica", 8.8); c.drawString(x + 25, yy, it)
            else:
                c.setStrokeColor(LINE); c.setLineWidth(0.6); c.line(x + 25, yy - 2, x + cw - 12, yy - 2)
            yy -= (bh - 44) / 6
            if yy < y - bh + 8: break
    foot(c, W, page)


def p_guests(c, W, H, page):
    header(c, W, H, "Guest List & RSVP Tracker", "Y = yes, N = no, ? = waiting. Note allergies and siblings coming along.")
    cols = scale([24, 120, 90, 110, 34, 40, 40, 110], W)
    n = int((H - 150) // 21)
    table(c, M, H - 86, cols, ["#", "Child's name", "Parent / guardian", "Phone / email", "RSVP", "Kids", "Adults", "Allergies / notes"], n, rh=21,
          first=[str(i + 1) for i in range(n)])
    y = H - 86 - 18 - 21 * n - 20
    fields(c, M, y, W - 2 * M, [("Total YES - kids:", "adults:", "Still waiting on:")])
    foot(c, W, page)


def p_budget(c, W, H, page):
    header(c, W, H, "Party Budget", "Plan each category, then log what you actually spend.")
    fields(c, M, H - 98, W - 2 * M, [("Total budget: $", "Total spent: $", "Left over: $")])
    cats = ["Venue / space", "Invitations & postage", "Cake / cupcakes", "Food", "Drinks", "Decorations", "Tableware",
            "Entertainment / activity", "Games & prizes", "Party bags / favors", "Outfit / costume", "Photos / printing",
            "Thank-you cards", "Other", "", ""]
    cols = scale([150, 70, 70, 70, 160], W)
    y = table(c, M, H - 126, cols, ["Category", "Budget", "Actual", "Difference", "Notes"], len(cats), rh=20, first=cats)
    label(c, M, y - 24, "Spending log", 140)
    cols2 = scale([70, 170, 120, 70, 100], W)
    n = int((y - 60 - 40) // 19)
    table(c, M, y - 34, cols2, ["Date", "Item", "Store", "Amount", "Category"], max(n, 4), rh=19)
    foot(c, W, page)


def p_food(c, W, H, page):
    header(c, W, H, "Food, Cake & Shopping List", "Plan the menu, then turn it into a shopping list.")
    bw = (W - 2 * M - 16) / 2
    y = H - 86
    box(c, M, y, bw, 200, "Menu - kids", lined=1)
    box(c, M + bw + 16, y, bw, 200, "Menu - adults", lined=1)
    y -= 214
    box(c, M, y, bw, 132, "Drinks", lined=1)
    box(c, M + bw + 16, y, bw, 132, "Cake")
    fields(c, M + bw + 28, y - 36, bw - 24, ["Type / flavor:", "Bakery / recipe:", "Order / pickup date:", "Candles & number:", "Message on cake:"], lh=19)
    y -= 146
    label(c, M, y - 10, "Shopping list", 120)
    c.setFillColor(MUTED); c.setFont("Helvetica", 8); c.drawString(M + 130, y - 10, "Allergy-friendly options needed for:  _______________________________")
    cw = (W - 2 * M) / 3
    n = int((y - 30 - 34) // 18)
    for col in range(3):
        for i in range(n):
            yy = y - 30 - i * 18
            x = M + col * cw
            c.setStrokeColor(SAGE); c.setLineWidth(1); c.rect(x, yy - 2, 9, 9, stroke=1, fill=0)
            c.setStrokeColor(LINE); c.setLineWidth(0.6); c.line(x + 16, yy - 2, x + cw - 14, yy - 2)
    foot(c, W, page)


def p_schedule(c, W, H, page):
    header(c, W, H, "Party Day Schedule", "Plan the party in time blocks. Most kids' parties run 1.5-3 hours.")
    fields(c, M, H - 98, W - 2 * M, [("Set-up starts:", "Guests arrive:", "Party ends:")])
    cols = scale([70, 230, 120, 120], W)
    first = ["", "Guests arrive", "", "", "", "", "Food", "", "Cake & song", "Presents (optional)", "", "Goodbyes & party bags", "", ""]
    y = table(c, M, H - 124, cols, ["Time", "Activity", "Who's in charge", "What's needed"], len(first), rh=26, first=[""] * len(first))
    c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 8.5)
    for i, t in enumerate(first):
        if t:
            c.drawString(M + cols[0] + 5, H - 124 - 18 - 26 * i - 17, t)
    bw = (W - 2 * M - 16) / 2
    box(c, M, y - 16, bw, y - 56, "Set-up checklist", lined=1)
    box(c, M + bw + 16, y - 16, bw, y - 56, "Clean-up checklist", lined=1)
    foot(c, W, page)


def p_games(c, W, H, page):
    header(c, W, H, "Games & Activities", "Plan more activities than you think you need - some finish fast.")
    cw = (W - 2 * M - 16) / 2
    y0 = H - 86; bh = (y0 - 40 - 20) / 3
    for i in range(6):
        col, row = i % 2, i // 2
        x = M + col * (cw + 16); y = y0 - row * (bh + 10)
        box(c, x, y, cw, bh, "Activity %d" % (i + 1))
        yy = fields(c, x + 10, y - 38, cw - 20, ["Name:", ("Time:", "Ages:"), "Supplies:", "", "Prizes:", "Notes:"], lh=max(16, (bh - 50) / 6))
    foot(c, W, page)


def p_supplies(c, W, H, page):
    header(c, W, H, "Decorations & Supplies Checklist", "Tick what you have; circle what you still need to buy.")
    groups = [("Decorations", ["Balloons", "Balloon pump", "Banner", "Streamers", "Table cover", "Centerpieces", "Photo backdrop", "Signs / welcome sign", "Tape & hooks", ""]),
              ("Tableware", ["Plates (large)", "Plates (small)", "Cups", "Napkins", "Forks & spoons", "Cake knife & server", "Serving bowls", "Trash bags", "Paper towels", "Wet wipes"]),
              ("Cake & candles", ["Cake / cupcakes", "Candles", "Number candle", "Lighter / matches", "Cake topper", "Cupcake stand", "", "", "", ""]),
              ("Party bags", ["Bags / boxes", "Small toys", "Stickers", "Candy / snacks", "Name tags", "Thank-you tags", "", "", "", ""]),
              ("Activities", ["Game supplies", "Prizes", "Craft materials", "Music / speaker", "Extension cord", "Craft table cover", "", "", "", ""]),
              ("Just in case", ["First-aid kit", "Spare clothes", "Sunscreen / bug spray", "Ice & cooler", "Phone charger", "Allergy list on hand", "", "", "", ""])]
    cw = (W - 2 * M - 16) / 2
    y0 = H - 86; bh = (y0 - 40 - 20) / 3
    for i, (t, items) in enumerate(groups):
        col, row = i % 2, i // 2
        x = M + col * (cw + 16); y = y0 - row * (bh + 10)
        box(c, x, y, cw, bh, t)
        lh = (bh - 34) / 10
        for k, it in enumerate(items):
            yy = y - 34 - k * lh
            c.setStrokeColor(SAGE); c.setLineWidth(1); c.rect(x + 10, yy - 2, 8, 8, stroke=1, fill=0)
            if it:
                c.setFillColor(TXT); c.setFont("Helvetica", 8.5); c.drawString(x + 24, yy - 1, it)
            else:
                c.setStrokeColor(LINE); c.setLineWidth(0.6); c.line(x + 24, yy - 2, x + cw - 12, yy - 2)
    foot(c, W, page)


def p_gifts(c, W, H, page):
    header(c, W, H, "Gift Log & Thank-You Tracker", "Write gifts down as they are opened - it makes thank-you notes easy.")
    cols = scale([24, 120, 170, 140, 50], W)
    n = int((H - 130) // 22)
    table(c, M, H - 86, cols, ["#", "From", "Gift", "Note to mention", "Sent"], n, rh=22, first=[str(i + 1) for i in range(n)])
    foot(c, W, page)


def dashed(c, W, H):
    c.setDash(4, 4); c.setStrokeColor(MUTED); c.setLineWidth(0.6)
    c.line(W / 2, 30, W / 2, H - 30); c.line(20, H / 2, W - 20, H / 2); c.setDash()


def card4(c, W, H, draw_one):
    dashed(c, W, H)
    cw, ch = W / 2, H / 2
    for i in range(4):
        x = (i % 2) * cw; y = (1 - i // 2) * ch
        draw_one(c, x + 22, y + 22, cw - 44, ch - 44)


def invite(c, x, y, w, h):
    c.setStrokeColor(SAGE); c.setLineWidth(1.5); c.roundRect(x, y, w, h, 10, stroke=1, fill=0)
    c.setFillColor(DARK); c.roundRect(x, y + h - 70, w, 70, 10, stroke=0, fill=1); c.rect(x, y + h - 70, w, 20, stroke=0, fill=1)
    balloon(c, x + 26, y + h - 28, 11, CORN); balloon(c, x + w - 26, y + h - 30, 11, PINK)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 22); c.drawCentredString(x + w / 2, y + h - 38, "You're invited!")
    c.setFillColor(CORN); c.setFont("Helvetica", 9.5); c.drawCentredString(x + w / 2, y + h - 56, "to a birthday party")
    fields(c, x + 14, y + h - 98, w - 28, ["For:", ("Turning:", "Theme:"), "Date:", "Time:", "Place:", "", "RSVP by:", "To:"], lh=(h - 110) / 8)


def thanks(c, x, y, w, h):
    c.setStrokeColor(SAGE); c.setLineWidth(1.5); c.roundRect(x, y, w, h, 10, stroke=1, fill=0)
    c.setFillColor(CORN); c.roundRect(x, y + h - 62, w, 62, 10, stroke=0, fill=1); c.rect(x, y + h - 62, w, 20, stroke=0, fill=1)
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 24); c.drawCentredString(x + w / 2, y + h - 42, "Thank you!")
    fields(c, x + 14, y + h - 92, w - 28, ["Dear", "Thank you so much for the", "", "", "", "Love,"], lh=(h - 100) / 6)


def p_invites(c, W, H, page):
    card4(c, W, H, invite)


def p_thanks(c, W, H, page):
    card4(c, W, H, thanks)


def p_memories(c, W, H, page):
    header(c, W, H, "Party Memories", "Fill this in after the party - future you will thank you.")
    bw = (W - 2 * M - 16) / 2
    y = H - 86
    box(c, M, y, bw, 220, "Photo / drawing")
    box(c, M + bw + 16, y, bw, 220, "Favorite moments", lined=1)
    y -= 234
    box(c, M, y, bw, 150, "What worked well", lined=1)
    box(c, M + bw + 16, y, bw, 150, "Do differently next time", lined=1)
    y -= 164
    box(c, M, y, W - 2 * M, y - 40, "Ideas for next year's party", lined=1)
    foot(c, W, page)


def build(path, size):
    W, H = size
    c = canvas.Canvas(path, pagesize=size)
    c.setTitle("Kids Birthday Party Planner - Corn_Can"); c.setAuthor("Corn_Can")
    pages = [p_cover, p_howto, p_glance, p_timeline, p_guests, p_budget, p_food, p_schedule, p_games, p_supplies,
             p_gifts, p_invites, p_thanks, p_memories]
    for i, fn in enumerate(pages):
        fn(c, W, H, i + 1); c.showPage()
    c.save()


out = sys.argv[1]
build(out + "/kids-birthday-party-planner-letter.pdf", letter)
build(out + "/kids-birthday-party-planner-a4.pdf", A4)
print("ok")
