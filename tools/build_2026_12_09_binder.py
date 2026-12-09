"""Home Management & Family Emergency Binder printable PDF (US Letter & A4)."""
import sys
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.colors import HexColor, white

DARK = HexColor("#2F3E46"); CORN = HexColor("#F2C14E"); CREAM = HexColor("#FFF6DD")
LINE = HexColor("#C9CED6"); MUTED = HexColor("#6B7280"); SAGE = HexColor("#52796F")
LIGHT = HexColor("#F3F4F6"); TXT = HexColor("#374151")
M = 36


def header(c, W, H, t, sub=None):
    c.setFillColor(DARK); c.rect(0, H - 66, W, 66, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(M, H - 66, 8, 66, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 21); c.drawString(M + 20, H - 38, t)
    if sub:
        c.setFillColor(CORN); c.setFont("Helvetica", 10); c.drawString(M + 20, H - 55, sub)


def footer(c, W, page):
    c.setFont("Helvetica", 7); c.setFillColor(MUTED)
    c.drawRightString(W - M, 16, "Corn_Can  |  Home Management Binder  |  personal use  |  p. %d" % page)
    c.drawString(M, 16, "Updated: ____________")


def label(c, x, y, text, w=None):
    c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 9); c.drawString(x, y, text.upper())
    if w:
        c.setStrokeColor(SAGE); c.setLineWidth(1.2); c.line(x, y - 4, x + w, y - 4)


def table(c, x, ytop, colw, heads, nrows, rh=20, first=None):
    w = sum(colw)
    c.setFillColor(SAGE); c.rect(x, ytop - 18, w, 18, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 7.5)
    xx = x
    for cw, h in zip(colw, heads):
        c.drawCentredString(xx + cw / 2, ytop - 12.5, h.upper()); xx += cw
    y = ytop - 18
    for i in range(nrows):
        if i % 2 == 1:
            c.setFillColor(LIGHT); c.rect(x, y - rh, w, rh, stroke=0, fill=1)
        if first and i < len(first) and first[i]:
            c.setFillColor(TXT); c.setFont("Helvetica", 8.5); c.drawString(x + 5, y - rh + 6.5, first[i])
        y -= rh
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    for i in range(nrows + 1):
        c.line(x, ytop - 18 - rh * i, x + w, ytop - 18 - rh * i)
    xx = x
    for cw in colw + [0]:
        c.line(xx, ytop - 18, xx, ytop - 18 - rh * nrows); xx += cw
    return ytop - 18 - rh * nrows


def scale(colw, W):
    s = (W - 2 * M) / sum(colw)
    return [cw * s for cw in colw]


def fields(c, x, y, w, items, lh=22, lw=None):
    """Label: ______ rows. items: list of labels (str) or tuples of labels for side-by-side."""
    for it in items:
        parts = it if isinstance(it, tuple) else (it,)
        pw = w / len(parts)
        for k, p in enumerate(parts):
            px = x + k * pw
            c.setFillColor(TXT); c.setFont("Helvetica-Bold", 8.5); c.drawString(px, y, p)
            tw = c.stringWidth(p, "Helvetica-Bold", 8.5) + 6
            c.setStrokeColor(LINE); c.setLineWidth(0.7); c.line(px + tw, y - 2, px + pw - 10, y - 2)
        y -= lh
    return y


def checklist(c, x, y, w, items, cols=2, lh=17, size=9):
    cw = w / cols
    rows = (len(items) + cols - 1) // cols
    for i, it in enumerate(items):
        col, row = i // rows, i % rows
        xx, yy = x + col * cw, y - row * lh
        c.setStrokeColor(SAGE); c.setLineWidth(1); c.rect(xx, yy - 2, 9, 9, stroke=1, fill=0)
        c.setFillColor(TXT); c.setFont("Helvetica", size); c.drawString(xx + 15, yy, it)
    return y - rows * lh


def wrap_draw(c, x, y, text, size, maxw, lead=14, fontname="Helvetica", color=TXT):
    c.setFont(fontname, size); c.setFillColor(color)
    cur = ""
    for wd in text.split(" "):
        t = (cur + " " + wd).strip()
        if c.stringWidth(t, fontname, size) > maxw:
            c.drawString(x, y, cur); y -= lead; cur = wd
        else:
            cur = t
    if cur:
        c.drawString(x, y, cur); y -= lead
    return y


def lines(c, y, W, bottom=40, gap=20):
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    while y > bottom:
        c.line(M, y, W - M, y); y -= gap


def p_cover(c, W, H, page):
    c.setFillColor(DARK); c.rect(0, 0, W, H, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(0, H * 0.42, W, 10, stroke=0, fill=1)
    cx, cy = W / 2, H * 0.66
    # house icon
    c.setFillColor(CORN)
    p = c.beginPath(); p.moveTo(cx - 130, cy); p.lineTo(cx, cy + 110); p.lineTo(cx + 130, cy); p.close()
    c.drawPath(p, stroke=0, fill=1)
    c.rect(cx - 95, cy - 110, 190, 112, stroke=0, fill=1)
    c.setFillColor(DARK); c.roundRect(cx - 24, cy - 110, 48, 70, 6, stroke=0, fill=1)
    c.setFillColor(white); c.roundRect(cx - 78, cy - 50, 38, 34, 4, stroke=0, fill=1); c.roundRect(cx + 40, cy - 50, 38, 34, 4, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 38); c.drawCentredString(W / 2, H * 0.34, "Home Management Binder")
    c.setFillColor(CORN); c.setFont("Helvetica", 13)
    c.drawCentredString(W / 2, H * 0.34 - 28, "Household Info  ·  Emergency Contacts & Plan  ·  Family Profiles  ·  Home Records")
    c.setFillColor(white); c.setFont("Helvetica", 12)
    for i, t in enumerate(["Family:", "Address:"]):
        y = H * 0.22 - i * 30
        c.drawString(W / 2 - 160, y, t); c.setStrokeColor(CORN); c.setLineWidth(1); c.line(W / 2 - 96, y - 2, W / 2 + 160, y - 2)
    c.setFont("Helvetica", 8); c.setFillColor(HexColor("#B8C2C8"))
    c.drawCentredString(W / 2, 30, "Corn_Can  |  undated  |  print as many pages as you need  |  keep in a safe place")


def p_howto(c, W, H, page):
    header(c, W, H, "How to Use This Binder", "One place for the information your family (or a sitter) needs - fast.")
    steps = [
        ("1. Print", "Print the pages you need - print Family Profiles, Service Providers or Home Inventory more than once if your family or home needs more space. Three-hole punch them and keep them in a binder."),
        ("2. Fill in", "Start with Emergency Contacts and the Emergency Plan - they're the pages you'll need most. Write in pencil anything that changes often, and the date on the bottom of each page."),
        ("3. Share", "Show everyone in the household where the binder lives. Pull out the Sitter Info sheet for babysitters, pet sitters or house-sitters."),
        ("4. Review", "Look through the binder once or twice a year (for example when clocks change or at New Year) and update phone numbers, medications and documents."),
    ]
    y = H - 100
    for t, body in steps:
        c.setFillColor(CORN); c.roundRect(M, y - 6, 74, 22, 6, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawCentredString(M + 37, y + 1, t)
        y = wrap_draw(c, M + 90, y + 2, body, 10.5, W - 2 * M - 94, 14.5) - 14
    c.setFillColor(CREAM); c.roundRect(M, y - 52, W - 2 * M, 52, 8, stroke=0, fill=1)
    wrap_draw(c, M + 12, y - 18, "Privacy tip: this binder is designed so you DON'T need to write passwords, full card numbers or full ID numbers. Write where something is kept (\"passport - fireproof box\") instead of the number itself, and store the binder somewhere safe.", 9.5, W - 2 * M - 24, 13, "Helvetica-Oblique")
    y -= 80
    label(c, M, y, "What's inside (13 pages)", W - 2 * M); y -= 24
    pages = ["Cover", "How to Use (this page)", "Household Information & Utility Accounts", "Emergency Contacts",
             "Family Member Profiles (2 per page)", "Emergency Plan & Meeting Places", "Emergency Kit Checklist",
             "Babysitter & House-Sitter Info Sheet", "Important Documents Locator", "Home Service Providers",
             "Home Inventory (for insurance)", "Yearly Home Maintenance Calendar", "Notes"]
    for i, t in enumerate(pages):
        col, row = i // 7, i % 7
        xx = M + col * (W - 2 * M) / 2; yy = y - row * 18
        c.setFillColor(SAGE); c.setFont("Helvetica-Bold", 9.5); c.drawString(xx, yy, "%2d" % (i + 1))
        c.setFillColor(TXT); c.setFont("Helvetica", 10); c.drawString(xx + 22, yy, t)
    footer(c, W, page)


def p_household(c, W, H, page):
    header(c, W, H, "Household Information", "The basics about your home - handy for family, sitters and repairs.")
    y = H - 96
    label(c, M, y, "Home", W - 2 * M); y -= 24
    y = fields(c, M, y, W - 2 * M, ["Address", ("Nearest cross street / landmark", "Home phone"),
                                       ("Landlord / HOA", "Phone"), ("Wi-Fi network name", "Wi-Fi password kept at"),
                                       ("Trash day", "Recycling day"), ("Mail / package notes", "Spare key with")])
    y -= 6
    label(c, M, y, "Where to find it", W - 2 * M); y -= 24
    y = fields(c, M, y, W - 2 * M, [("Main water shut-off", "Electrical panel / breaker"), ("Gas shut-off", "Fire extinguisher"),
                                       ("First-aid kit", "Flashlights"), ("Thermostat / heating", "Water heater")])
    y -= 6
    label(c, M, y, "Utility & service accounts", W - 2 * M); y -= 8
    cw = scale([110, 120, 110, 100, 60], W)
    table(c, M, y, cw, ["Service", "Provider", "Account # (last 4)", "Phone", "Due day"], 10, 20,
          first=["Electricity", "Gas / heating", "Water / sewer", "Trash", "Internet", "Mobile phones", "TV / streaming",
                 "Home / renters insurance", "Security system", ""])
    footer(c, W, page)


def p_contacts(c, W, H, page):
    header(c, W, H, "Emergency Contacts", "Keep a copy by the fridge or front door. Write your local emergency number below.")
    y = H - 92
    c.setFillColor(CREAM); c.roundRect(M, y - 40, W - 2 * M, 40, 8, stroke=0, fill=1)
    fields(c, M + 12, y - 24, W - 2 * M - 24, [("Emergency number", "Poison control", "Non-emergency police")])
    y -= 62
    cw = scale([120, 85, 105, 105, 110], W)
    y = table(c, M, y, cw, ["Name", "Relationship", "Mobile", "Other phone", "Notes"], 11, 21,
              first=["", "", "", "", "Out-of-area contact", "", "Neighbor", "Neighbor", "", "", ""]) - 22
    label(c, M, y, "Medical & services", W - 2 * M); y -= 8
    cw = scale([120, 120, 105, 180], W)
    table(c, M, y, cw, ["Who", "Name / clinic", "Phone", "Address / notes"], 11, 21,
          first=["Family doctor", "Pediatrician", "Dentist", "Nearest hospital", "Urgent care", "Pharmacy", "Veterinarian",
                 "Insurance helpline", "Work / school", "", ""])
    footer(c, W, page)


def profile(c, x, y, w):
    c.setFillColor(CREAM); c.roundRect(x, y - 300, w, 300, 10, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(x, y - 6, w, 6, stroke=0, fill=1)
    yy = fields(c, x + 12, y - 28, w - 24, [("Name", "Date of birth"), ("Blood type", "Height / weight"),
                                           ("Mobile", "Email"), ("School / work", "Phone"),
                                           "Allergies", "Medical conditions", "Medications & dose",
                                           ("Doctor", "Phone"), ("Health insurance", "Member ID kept at"),
                                           "Eyeglasses / devices", "Notes"], lh=24)
    return y - 300


def p_profiles(c, W, H, page):
    header(c, W, H, "Family Member Profiles", "One box per person. Print this page again for larger families.")
    y = profile(c, M, H - 86, W - 2 * M)
    profile(c, M, y - 16, W - 2 * M)
    footer(c, W, page)


def p_plan(c, W, H, page):
    header(c, W, H, "Emergency Plan", "Talk it through as a family. Practice once a year.")
    y = H - 96
    label(c, M, y, "Meeting places", W - 2 * M); y -= 24
    y = fields(c, M, y, W - 2 * M, ["Right outside our home", "In our neighborhood", "Outside our town / area",
                                       ("Out-of-area contact", "Phone")])
    y -= 6
    label(c, M, y, "If we have to leave home", W - 2 * M); y -= 24
    y = fields(c, M, y, W - 2 * M, ["Evacuation route 1", "Evacuation route 2", ("Where we would stay", "Phone"),
                                       ("Who picks up the kids", "Backup person"), ("Pets: who takes them", "Pet-friendly place")])
    y -= 6
    label(c, M, y, "Who does what", W - 2 * M); y -= 8
    cw = scale([200, 140, 140], W)
    y = table(c, M, y, cw, ["Task", "Person", "Backup"], 6, 20,
              first=["Grab the emergency kit", "Turn off utilities (if told to)", "Help kids / older relatives",
                     "Bring pets", "Bring documents & medications", "Call out-of-area contact"]) - 22
    label(c, M, y, "Escape plan sketch (draw your floor plan, mark 2 ways out of each room)", W - 2 * M)
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    gy = y - 14
    for gx in range(int(M), int(W - M) + 1, 18):
        c.line(gx, 36, gx, gy)
    yy = gy
    while yy > 36:
        c.line(M, yy, W - M, yy); yy -= 18
    footer(c, W, page)


def p_kit(c, W, H, page):
    header(c, W, H, "Emergency Kit Checklist", "A common starting list - adjust for your family, climate and local guidance.")
    y = H - 96
    groups = [("Water & food", ["Drinking water", "Non-perishable food", "Manual can opener", "Baby food / formula", "Pet food & water", "Utensils, cups"]),
              ("Light, power & communication", ["Flashlights", "Extra batteries", "Battery or crank radio", "Phone chargers / power bank", "Whistle", "Printed contact list"]),
              ("Health & hygiene", ["First-aid kit", "Prescription medications", "Glasses / contacts", "Hand sanitizer & wipes", "Masks", "Toilet paper & garbage bags"]),
              ("Documents & money", ["Copies of IDs & insurance", "Cash in small bills", "Spare house & car keys", "Copy of this binder's contacts", "Local map", "Pen & notepad"]),
              ("Clothing & shelter", ["Change of clothes", "Sturdy shoes", "Rain gear", "Blankets / sleeping bags", "Work gloves", "Basic tools / multi-tool"])]
    for g, items in groups:
        label(c, M, y, g, W - 2 * M); y -= 22
        y = checklist(c, M, y, W - 2 * M, items, cols=3, lh=17) - 12
    label(c, M, y, "Check dates", W - 2 * M); y -= 8
    cw = scale([150, 120, 120, 130], W)
    y = table(c, M, y, cw, ["Item", "Expires / replace by", "Checked on", "Notes"], 5, 19,
              first=["Water", "Food", "Batteries", "Medications", ""]) - 18
    c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 8)
    c.drawString(M, max(y, 34), "Kit is kept at: ______________________     Second kit (car / work): ______________________")
    footer(c, W, page)


def p_sitter(c, W, H, page):
    header(c, W, H, "Babysitter & House-Sitter Info", "Pull this page out and leave it on the counter.")
    y = H - 96
    label(c, M, y, "Today", W - 2 * M); y -= 24
    y = fields(c, M, y, W - 2 * M, [("Date", "We'll be back by"), ("We are at", "Phone"), ("Parent 1 mobile", "Parent 2 mobile"),
                                       ("If you can't reach us, call", "Phone"), "Home address (for emergency calls)"])
    y -= 6
    label(c, M, y, "Kids", W - 2 * M); y -= 8
    cw = scale([100, 50, 120, 120, 120], W)
    y = table(c, M, y, cw, ["Name", "Age", "Allergies", "Bedtime / routine", "Notes"], 4, 22) - 22
    label(c, M, y, "Pets", W - 2 * M); y -= 8
    cw = scale([100, 90, 150, 170], W)
    y = table(c, M, y, cw, ["Name", "Type", "Feeding", "Walks / meds / notes"], 3, 22) - 22
    label(c, M, y, "House rules & good to know", W - 2 * M); y -= 22
    y = checklist(c, M, y, W - 2 * M, ["Screen time OK", "Snacks OK", "Visitors OK", "Lock doors at night",
                                         "Alarm code given separately", "Spare key location told"], cols=3, lh=17) - 8
    lines(c, y, W, 40, 20)
    footer(c, W, page)


def p_docs(c, W, H, page):
    header(c, W, H, "Important Documents Locator", "Write WHERE each document is kept - not the numbers.")
    y = H - 90
    cw = scale([150, 75, 140, 135], W)
    table(c, M, y, cw, ["Document", "Whose", "Where it's kept", "Notes / renewal date"], 30, 21,
          first=["Birth certificates", "Passports", "Driver's licenses", "Social security / national ID cards",
                 "Marriage / divorce papers", "Will / estate documents", "Power of attorney", "Health insurance cards",
                 "Life insurance policies", "Home / renters insurance", "Car titles & registration", "Car insurance",
                 "Deed / lease", "Mortgage / loan papers", "Bank & retirement statements", "Tax returns (last years)",
                 "Medical records & vaccinations", "Pet records", "Warranties & manuals", "Safe deposit box (location)",
                 "", "", "", "", "", "", "", "", "", ""])
    footer(c, W, page)


def p_providers(c, W, H, page):
    header(c, W, H, "Home Service Providers", "The people you call when something breaks. Note who you'd hire again.")
    y = H - 90
    cw = scale([105, 120, 100, 150, 45], W)
    table(c, M, y, cw, ["Service", "Company / name", "Phone", "Last visit / notes", "Again?"], 30, 21,
          first=["Plumber", "Electrician", "Heating & cooling", "Handyman", "Appliance repair", "Roofer", "Locksmith",
                 "Pest control", "Lawn & garden", "Snow removal", "Cleaning service", "Pool / spa", "Painter",
                 "Garage door", "Auto mechanic", "Internet support", "Chimney", "Window / glass", "Septic",
                 "Movers", "", "", "", "", "", ""])
    footer(c, W, page)


def p_inventory(c, W, H, page):
    header(c, W, H, "Home Inventory", "List valuables room by room. Take photos too - it helps with insurance claims.")
    y = H - 90
    cw = scale([120, 70, 110, 85, 60, 55, 40], W)
    table(c, M, y, cw, ["Item", "Room", "Brand / model", "Serial # (last 4)", "Bought", "Value", "Photo"], 30, 21)
    footer(c, W, page)


def p_year(c, W, H, page):
    header(c, W, H, "Yearly Home Maintenance Calendar", "Pencil in the jobs for each month. Year: ________")
    months = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]
    ideas = {0: "Test smoke & CO alarms", 2: "Check gutters", 3: "Service A/C", 5: "Clean dryer vent",
             8: "Service heating", 9: "Check emergency kit", 10: "Clean fridge coils", 11: "Review this binder"}
    cols, rows = 3, 4
    gw = (W - 2 * M - 2 * 10) / cols; gh = (H - 96 - 40 - 3 * 10) / rows
    for i, m in enumerate(months):
        x = M + (i % cols) * (gw + 10); ytop = H - 86 - (i // cols) * (gh + 10)
        c.setFillColor(CREAM); c.roundRect(x, ytop - gh, gw, gh, 8, stroke=0, fill=1)
        c.setFillColor(DARK); c.roundRect(x, ytop - 22, gw, 22, 8, stroke=0, fill=1); c.rect(x, ytop - 22, gw, 10, stroke=0, fill=1)
        c.setFillColor(white); c.setFont("Helvetica-Bold", 10); c.drawString(x + 10, ytop - 15, m.upper())
        yy = ytop - 40
        n = 0
        while yy > ytop - gh + 8:
            c.setStrokeColor(SAGE); c.setLineWidth(0.8); c.rect(x + 10, yy - 2, 8, 8, stroke=1, fill=0)
            if n == 0 and i in ideas:
                c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 8); c.drawString(x + 24, yy, ideas[i])
            else:
                c.setStrokeColor(LINE); c.setLineWidth(0.6); c.line(x + 24, yy - 2, x + gw - 10, yy - 2)
            yy -= 19; n += 1
    footer(c, W, page)


def p_notes(c, W, H, page):
    header(c, W, H, "Notes", "Changes, reminders and anything else your household should know.")
    lines(c, H - 96, W, 40, 22)
    footer(c, W, page)


def build(path, size):
    W, H = size
    c = canvas.Canvas(path, pagesize=size)
    c.setTitle("Home Management Binder - Corn_Can"); c.setAuthor("Corn_Can")
    pages = [p_cover, p_howto, p_household, p_contacts, p_profiles, p_plan, p_kit, p_sitter, p_docs,
             p_providers, p_inventory, p_year, p_notes]
    for i, fn in enumerate(pages):
        fn(c, W, H, i + 1); c.showPage()
    c.save()


out = sys.argv[1]
build(out + "/home-management-binder-letter.pdf", letter)
build(out + "/home-management-binder-a4.pdf", A4)
print("ok")
