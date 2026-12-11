"""Moving Planner printable PDF (US Letter & A4)."""
import sys
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from _binder_helpers import *


def foot(c, W, page):
    c.setFont("Helvetica", 7); c.setFillColor(MUTED)
    c.drawRightString(W - M, 16, "Corn_Can  |  Moving Planner  |  personal use  |  p. %d" % page)


def fill_table(c, x, ytop, cw, heads, rows, nrows, rh=20, bold_first=False):
    yb = table(c, x, ytop, cw, heads, nrows, rh)
    yy = ytop - 18
    for r in rows:
        yy -= rh; xx = x
        for k, v in enumerate(r):
            if v:
                c.setFillColor(TXT); c.setFont("Helvetica-Bold" if (k == 0 and bold_first) else "Helvetica", 8.5)
                c.drawString(xx + 5, yy + rh / 2 - 3, v)
            xx += cw[k]
    return yb


def p_cover(c, W, H, page):
    c.setFillColor(DARK); c.rect(0, 0, W, H, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(0, H * 0.42, W, 10, stroke=0, fill=1)
    cx, cy = W / 2, H * 0.64
    # stacked boxes icon
    c.setFillColor(CORN)
    c.rect(cx - 130, cy - 70, 120, 100, stroke=0, fill=1)
    c.rect(cx + 10, cy - 70, 120, 100, stroke=0, fill=1)
    c.rect(cx - 60, cy + 40, 120, 90, stroke=0, fill=1)
    c.setStrokeColor(DARK); c.setLineWidth(4)
    for bx, by, bw, bh in ((cx - 130, cy - 70, 120, 100), (cx + 10, cy - 70, 120, 100), (cx - 60, cy + 40, 120, 90)):
        c.line(bx + bw / 2, by + bh, bx + bw / 2, by + bh - 34)
        c.line(bx + 12, by + 14, bx + 46, by + 14)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 40); c.drawCentredString(W / 2, H * 0.34, "Moving Planner")
    c.setFillColor(CORN); c.setFont("Helvetica", 13)
    c.drawCentredString(W / 2, H * 0.34 - 28, "Timeline  ·  Budget  ·  Address Changes  ·  Packing  ·  Moving Day")
    c.setFillColor(white); c.setFont("Helvetica", 12)
    for i, t in enumerate(["Moving from:", "Moving to:", "Moving date:"]):
        y = H * 0.24 - i * 26
        c.drawString(W / 2 - 170, y, t); c.setStrokeColor(CORN); c.setLineWidth(1); c.line(W / 2 - 80, y - 2, W / 2 + 170, y - 2)
    c.setFont("Helvetica", 8); c.setFillColor(HexColor("#B8C2C8"))
    c.drawCentredString(W / 2, 30, "Corn_Can  |  undated  |  print the pages you need, as many times as you need")


PAGES = ["Cover", "How to Use (this page)", "Move Overview & Key Contacts", "Moving Timeline: 8 to 4 Weeks Out",
         "Moving Timeline: 3 Weeks Out to Moving Day", "Moving Budget", "Mover & Truck Quote Comparison",
         "Change of Address Checklist", "Utilities & Services", "Room-by-Room Packing Plan", "Box Inventory Log",
         "Moving Day Checklist & Open-First Box", "First Week in the New Home", "Box Labels (cut-out)", "Notes"]


def p_howto(c, W, H, page):
    header(c, W, H, "How to Use This Moving Planner", "Keep every moving detail in one binder or folder.")
    steps = [("1. Print", "Print the whole planner once. Reprint the Box Inventory Log and Box Labels as many times as you need."),
             ("2. Overview", "Fill in the Move Overview with your dates, addresses and key contacts so everything is in one place."),
             ("3. Timeline", "Work through the timeline checklists week by week. Cross off what doesn't apply and add your own tasks on the blank lines."),
             ("4. Money", "Get quotes on the Quote Comparison page, then track estimated vs actual costs on the Moving Budget."),
             ("5. Pack", "Plan each room, number every box, list its contents in the Box Inventory Log and stick a matching label on the box."),
             ("6. Settle in", "Use the Moving Day checklist, the Open-First box list and the First Week page to finish the move calmly.")]
    y = H - 100
    for t, body in steps:
        c.setFillColor(CORN); c.roundRect(M, y - 6, 86, 22, 6, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawCentredString(M + 43, y + 1, t)
        y = wrap_draw(c, M + 100, y + 2, body, 10.5, W - 2 * M - 104, 14.5) - 12
    y -= 10
    label(c, M, y, "What's inside (%d pages)" % len(PAGES), W - 2 * M); y -= 24
    half = (len(PAGES) + 1) // 2
    for i, t in enumerate(PAGES):
        col, row = i // half, i % half
        xx = M + col * (W - 2 * M) / 2; yy = y - row * 18
        c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 9.5); c.drawString(xx, yy, "%2d" % (i + 1))
        c.setFillColor(TXT); c.setFont("Helvetica", 9.5); c.drawString(xx + 20, yy, t)
    y -= half * 18 + 18
    c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 8.5)
    y = wrap_draw(c, M, y, "Tip: every move is different. The checklists are general reminders, not legal or financial advice - check your lease, mover contract and local rules for anything specific to you.", 8.5, W - 2 * M, 12, "Helvetica-Oblique", MUTED)
    foot(c, W, page)


def p_overview(c, W, H, page):
    header(c, W, H, "Move Overview & Key Contacts", "The details you'll look up again and again.")
    y = H - 96
    label(c, M, y, "The move", W - 2 * M); y -= 24
    y = fields(c, M, y, W - 2 * M, [("Moving date:", "Time:"), "Current address:", "", "New address:", "",
                                     ("Keys / closing date:", "Lease ends:"), ("Movers arrive:", "Confirmation #:"),
                                     ("Storage unit #:", "Access code / hours:")], 23)
    y -= 8
    label(c, M, y, "Key contacts", W - 2 * M)
    cw = scale([150, 130, 120, 140], W)
    rows = [("Moving company",), ("Truck rental",), ("Landlord / property mgr.",), ("New landlord / HOA",),
            ("Real estate agent",), ("Storage facility",), ("Helpers / friends",), ("Pet sitter / babysitter",), ("",), ("",)]
    y = fill_table(c, M, y - 8, cw, ["Who", "Name", "Phone", "Email / notes"], rows, len(rows), 21, True) - 22
    label(c, M, y, "Important dates", W - 2 * M)
    cw = scale([110, 300, 130], W)
    fill_table(c, M, y - 8, cw, ["Date", "What", "Done"], [], 5, 21)
    foot(c, W, page)


def timeline_block(c, W, y, title, items, cols=1):
    c.setFillColor(CORN); c.roundRect(M, y - 6, W - 2 * M, 22, 6, stroke=0, fill=1)
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawString(M + 10, y + 1, title)
    y -= 24
    return checklist(c, M + 6, y, W - 2 * M - 6, items, cols, 21, 10) - 14


def p_time1(c, W, H, page):
    header(c, W, H, "Moving Timeline: 8 to 4 Weeks Out", "Check off tasks as you go. Skip what doesn't apply.")
    y = H - 92
    y = timeline_block(c, W, y, "8 weeks out", [
        "Set a moving budget", "Start a moving folder for receipts", "Research movers or truck rental",
        "Get at least 3 written quotes", "Check lease / notice requirements", "Give notice to landlord (if renting)",
        "Plan school / daycare transfer", "Make an inventory of big items", "Start decluttering room by room",
        "Use up pantry and freezer food", "", ""], 2)
    y = timeline_block(c, W, y, "6 weeks out", [
        "Book movers or truck", "Order boxes, tape & packing paper", "Ask friends to help (if DIY)",
        "Request time off work for the move", "Sell, donate or recycle unwanted items", "Measure big furniture & new doorways",
        "Collect medical & school records", "Book storage (if needed)", "", ""], 2)
    y = timeline_block(c, W, y, "4 weeks out", [
        "Start packing rarely used items", "Set up mail forwarding", "Schedule utility shut-off (old home)",
        "Schedule utility set-up (new home)", "Update address: bank, employer, insurance", "Book elevator / parking (if needed)",
        "Arrange pet & child care for moving day", "Plan how to move plants & valuables", "Label boxes as you pack", "Back up important files", "", ""], 2)
    foot(c, W, page)


def p_time2(c, W, H, page):
    header(c, W, H, "Moving Timeline: 3 Weeks Out to Moving Day", "The final stretch.")
    y = H - 92
    y = timeline_block(c, W, y, "2 - 3 weeks out", [
        "Pack room by room", "Confirm movers: date, time, address", "Refill prescriptions you'll need",
        "Return borrowed items & library books", "Cancel or move local memberships", "Plan meals for the last week",
        "Service the car (if driving far)", "", ], 2)
    y = timeline_block(c, W, y, "1 week out", [
        "Pack all but the essentials", "Pack the Open-First box", "Confirm final payment method for movers",
        "Clean as you empty rooms", "Defrost & clean the freezer", "Take photos of furniture condition",
        "Pack a bag for each person", "Get cash for tips / snacks", "", ""], 2)
    y = timeline_block(c, W, y, "Day before", [
        "Charge phones & power banks", "Disassemble beds & furniture", "Keep valuables & documents with you",
        "Clear a path for movers", "Final load of laundry", "", ], 2)
    y = timeline_block(c, W, y, "Moving day", [
        "Walk through with movers", "Check inventory as boxes leave", "Final sweep of every room & closet",
        "Photograph meter readings", "Lock windows, return keys", "Check the new home before unloading", "", ""], 2)
    foot(c, W, page)


def p_budget(c, W, H, page):
    header(c, W, H, "Moving Budget", "Estimate first, then fill in what you actually spent.")
    y = H - 92
    y = fields(c, M, y, W - 2 * M, [("Total budget: $", "Total actual: $", "Difference: $")], 22) - 4
    cw = scale([200, 85, 85, 70, 100], W)
    rows = [("Movers / labor",), ("Truck rental & mileage",), ("Fuel & tolls",), ("Packing supplies",), ("Storage",),
            ("Cleaning (old home)",), ("Cleaning (new home)",), ("Security deposit",), ("First month's rent / closing costs",),
            ("Utility deposits & connection fees",), ("Travel, hotel & meals",), ("Pet / child care",), ("Furniture & household items",),
            ("Repairs & small fixes",), ("Tips & snacks for helpers",), ("",), ("",), ("",), ("",)]
    y = fill_table(c, M, y - 6, cw, ["Expense", "Estimate", "Actual", "Paid?", "Notes"], rows, len(rows), 21, True)
    c.setFillColor(CREAM); c.rect(M, y - 22, W - 2 * M, 22, stroke=0, fill=1)
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 10); c.drawString(M + 6, y - 15, "TOTAL")
    foot(c, W, page)


def p_quotes(c, W, H, page):
    header(c, W, H, "Mover & Truck Quote Comparison", "Get written quotes and compare them side by side.")
    y = H - 92
    cw = scale([150, 130, 130, 130], W)
    rows = [("Company",), ("Contact / phone",), ("Quote date",), ("Type (binding / non-binding / hourly)",),
            ("Price quoted",), ("Hourly rate / crew size",), ("Deposit required",), ("Packing service",),
            ("Supplies included",), ("Insurance / valuation",), ("Stairs / long-carry fees",), ("Cancellation policy",),
            ("Reviews checked",), ("License / registration checked",), ("Available on my date",), ("Notes",), ("",)]
    y = fill_table(c, M, y - 6, cw, ["", "Option 1", "Option 2", "Option 3"], rows, len(rows), 23, True) - 22
    label(c, M, y, "Decision", W - 2 * M); y -= 22
    fields(c, M, y, W - 2 * M, [("Chosen company:", "Booked on:"), ("Final price:", "Deposit paid:"), "Why:"], 22)
    foot(c, W, page)


def p_address(c, W, H, page):
    header(c, W, H, "Change of Address Checklist", "Write the date you updated each one.")
    y = H - 92
    cw = scale([30, 210, 110, 190], W)
    groups = ["Mail forwarding (postal service)", "Employer / payroll", "Bank & credit cards", "Loans & mortgage",
              "Insurance: car, home / renters, health", "Driver's license & vehicle registration", "Voter registration",
              "Tax agency", "Doctor, dentist & pharmacy", "Schools / daycare", "Vet & pet microchip", "Phone & internet provider",
              "Streaming & online shopping accounts", "Subscriptions & memberships", "Friends & family", "Charities & loyalty programs",
              "", "", "", ""]
    yb = table(c, M, y - 6, cw, ["", "Who to notify", "Date updated", "Notes / account #"], len(groups), 22)
    yy = y - 6 - 18
    for g in groups:
        yy -= 22
        c.setStrokeColor(SAGE); c.setLineWidth(1); c.rect(M + 10, yy + 7, 9, 9, stroke=1, fill=0)
        c.setFillColor(TXT); c.setFont("Helvetica", 8.5); c.drawString(M + cw[0] + 5, yy + 8, g)
    foot(c, W, page)


def p_util(c, W, H, page):
    header(c, W, H, "Utilities & Services", "Stop service at the old home, start it at the new one.")
    y = H - 92
    cw = scale([120, 120, 90, 90, 120], W)
    rows = [("Electricity",), ("Gas",), ("Water & sewer",), ("Trash & recycling",), ("Internet",), ("Phone",),
            ("TV / streaming",), ("Home security",), ("Renters / home insurance",), ("Lawn / cleaning service",), ("",), ("",)]
    label(c, M, y, "Old home - cancel or transfer", W - 2 * M)
    y = fill_table(c, M, y - 8, cw, ["Service", "Provider / phone", "Stop date", "Final reading", "Account # / notes"], rows, len(rows), 20, True) - 22
    label(c, M, y, "New home - set up", W - 2 * M)
    fill_table(c, M, y - 8, cw, ["Service", "Provider / phone", "Start date", "Confirmed?", "Account # / notes"], rows, len(rows), 20, True)
    foot(c, W, page)


def p_rooms(c, W, H, page):
    header(c, W, H, "Room-by-Room Packing Plan", "Plan each room, then tick it off when it's packed.")
    rooms = ["Kitchen", "Living room", "Bedroom 1", "Bedroom 2", "Bathroom(s)", "Kids' room", "Office", "Garage / storage"]
    y0 = H - 90; gw = (W - 2 * M - 14) / 2; gh = (y0 - 40 - 3 * 12) / 4
    for i, rname in enumerate(rooms):
        col, row = i % 2, i // 2
        x = M + col * (gw + 14); ytop = y0 - row * (gh + 12)
        c.setStrokeColor(LINE); c.setLineWidth(0.8); c.roundRect(x, ytop - gh, gw, gh, 8, stroke=1, fill=0)
        c.setFillColor(SAGE); c.roundRect(x, ytop - 22, gw, 22, 8, stroke=0, fill=1); c.rect(x, ytop - 22, gw, 10, stroke=0, fill=1)
        c.setFillColor(white); c.setFont("Helvetica-Bold", 10); c.drawString(x + 10, ytop - 15, rname)
        c.setFont("Helvetica", 8); c.drawRightString(x + gw - 10, ytop - 15, "Boxes: ____   Packed: [  ]")
        yy = ytop - 38
        c.setFillColor(TXT); c.setFont("Helvetica", 8)
        for lab in ["Pack first:", "Sell / donate:", "Fragile / special:"]:
            c.drawString(x + 10, yy, lab); c.setStrokeColor(LINE); c.line(x + 82, yy - 2, x + gw - 10, yy - 2); yy -= 18
        while yy > ytop - gh + 10:
            c.line(x + 10, yy - 2, x + gw - 10, yy - 2); yy -= 18
    foot(c, W, page)


def p_inventory(c, W, H, page):
    header(c, W, H, "Box Inventory Log", "Number every box and list what's inside. Reprint as needed.")
    y = H - 92
    cw = scale([45, 90, 250, 50, 50, 55], W)
    n = int((y - 6 - 18 - 50) // 21)
    yb = table(c, M, y - 6, cw, ["Box #", "Room", "Contents", "Fragile", "Arrived", "Unpacked"], n, 21)
    foot(c, W, page)


def p_day(c, W, H, page):
    header(c, W, H, "Moving Day Checklist & Open-First Box", "Pack the Open-First box last and keep it with you.")
    y = H - 92
    label(c, M, y, "Moving day", W - 2 * M); y -= 20
    y = checklist(c, M, y, W - 2 * M, [
        "Movers arrive - review the plan", "Point out fragile & do-not-load items", "Check the bill of lading / paperwork",
        "Keep phone, keys, wallet & documents on you", "Check every room, closet & cabinet", "Take out the trash",
        "Note meter readings & take photos", "Lock up & hand over keys", "Arrive first at the new home",
        "Check the new home for damage before unloading", "Show movers where each room is", "Count boxes off the inventory list",
        "Inspect furniture before signing", "Pay / tip movers & keep receipts", "", ""], 2, 17, 9) - 14
    label(c, M, y, "Open-First box", W - 2 * M); y -= 20
    y = checklist(c, M, y, W - 2 * M, [
        "Toilet paper & paper towels", "Hand soap & towels", "Phone chargers & power strip", "Basic tools & box cutter",
        "Bedding for the first night", "Change of clothes & pajamas", "Toothbrushes & toiletries", "Medications",
        "Snacks, water & coffee", "Plates, cups & utensils", "Trash bags & cleaning wipes", "Light bulbs & flashlight",
        "Pet food & bowls", "Kids' favorite toy / book", "Important documents folder", "Shower curtain & hooks", "", ""], 2, 17, 9) - 14
    label(c, M, y, "Notes", W - 2 * M)
    lines(c, y - 22, W, 40, 20)
    foot(c, W, page)


def p_week(c, W, H, page):
    header(c, W, H, "First Week in the New Home", "Settle in one small step at a time.")
    y = H - 92
    label(c, M, y, "First week checklist", W - 2 * M); y -= 20
    y = checklist(c, M, y, W - 2 * M, [
        "Change or rekey the locks", "Test smoke & CO alarms", "Find the breaker box & water shut-off",
        "Make beds & set up the bathroom", "Unpack the kitchen basics", "Check all utilities are on",
        "Set up internet & Wi-Fi", "Report any damage to movers", "Recycle boxes & packing paper",
        "Update address on remaining accounts", "Find nearest pharmacy, grocery, urgent care", "Meet the neighbors",
        "Register kids at school (if needed)", "Take a photo inventory of valuables", "", ""], 2, 17, 9) - 14
    label(c, M, y, "Unpacking plan", W - 2 * M)
    cw = scale([90, 200, 120, 130], W)
    days = [("Day 1",), ("Day 2",), ("Day 3",), ("Day 4",), ("Day 5",), ("Day 6",), ("Day 7",)]
    y = fill_table(c, M, y - 8, cw, ["Day", "Rooms / tasks", "Who", "Done"], days, 7, 22, True) - 22
    label(c, M, y, "Things to buy for the new place", W - 2 * M)
    y -= 20
    checklist(c, M, y, W - 2 * M, ["", "", "", "", "", "", "", ""], 2, 18, 9)
    foot(c, W, page)


def p_labels(c, W, H, page):
    header(c, W, H, "Box Labels", "Cut along the dashed lines and tape one to each box (2 sides is best).")
    y0 = H - 86; cols, rows = 2, 3
    gw = (W - 2 * M - 16) / cols; gh = (y0 - 34 - 16 * (rows - 1)) / rows
    for i in range(cols * rows):
        col, row = i % cols, i // cols
        x = M + col * (gw + 16); ytop = y0 - row * (gh + 16)
        c.setDash(4, 3); c.setStrokeColor(MUTED); c.setLineWidth(0.8)
        c.rect(x, ytop - gh, gw, gh, stroke=1, fill=0); c.setDash()
        c.setFillColor(DARK); c.rect(x + 8, ytop - 40, gw - 16, 32, stroke=0, fill=1)
        c.setFillColor(white); c.setFont("Helvetica-Bold", 14); c.drawString(x + 18, ytop - 30, "BOX #")
        c.setStrokeColor(CORN); c.setLineWidth(1.2); c.line(x + 74, ytop - 31, x + gw - 20, ytop - 31)
        yy = ytop - 66
        c.setFillColor(TXT); c.setFont("Helvetica-Bold", 11)
        for lab in ["ROOM:", "CONTENTS:"]:
            c.drawString(x + 14, yy, lab); c.setStrokeColor(LINE); c.setLineWidth(0.8)
            c.line(x + 90, yy - 2, x + gw - 14, yy - 2); yy -= 26
        for _ in range(2):
            c.line(x + 14, yy - 2, x + gw - 14, yy - 2); yy -= 26
        opts = ["FRAGILE", "THIS SIDE UP", "OPEN FIRST", "HEAVY"]
        c.setFont("Helvetica-Bold", 9.5)
        for k, o in enumerate(opts):
            ox = x + 14 + (k % 2) * (gw - 28) / 2; oy = yy - (k // 2) * 20
            c.setStrokeColor(SAGE); c.setLineWidth(1); c.rect(ox, oy - 2, 10, 10, stroke=1, fill=0)
            c.setFillColor(TXT); c.drawString(ox + 15, oy, o)
    foot(c, W, page)


def p_notes(c, W, H, page):
    header(c, W, H, "Notes", "Measurements, ideas, reminders.")
    lines(c, H - 96, W, 40, 22)
    foot(c, W, page)


def build(path, size):
    W, H = size
    c = canvas.Canvas(path, pagesize=size)
    c.setTitle("Moving Planner - Corn_Can"); c.setAuthor("Corn_Can")
    pages = [p_cover, p_howto, p_overview, p_time1, p_time2, p_budget, p_quotes, p_address, p_util, p_rooms,
             p_inventory, p_day, p_week, p_labels, p_notes]
    assert len(pages) == len(PAGES)
    for i, fn in enumerate(pages):
        fn(c, W, H, i + 1); c.showPage()
    c.save()


out = sys.argv[1]
build(out + "/moving-planner-letter.pdf", letter)
build(out + "/moving-planner-a4.pdf", A4)
print("ok")
