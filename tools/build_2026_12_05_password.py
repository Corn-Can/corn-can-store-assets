"""Password Log Book printable PDF (US Letter & A4)."""
import sys, string
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.colors import HexColor, white

DARK = HexColor("#2F3E46"); CORN = HexColor("#F2C14E"); CREAM = HexColor("#FFF6DD")
LINE = HexColor("#C9CED6"); MUTED = HexColor("#6B7280"); SAGE = HexColor("#52796F"); LIGHT = HexColor("#F3F4F6")
M = 40


def header(c, W, H, t, sub=None, letter_tab=None):
    c.setFillColor(DARK); c.rect(0, H - 72, W, 72, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(M, H - 72, 8, 72, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 22); c.drawString(M + 20, H - 46, t)
    if sub:
        c.setFillColor(CORN); c.setFont("Helvetica", 10.5); c.drawString(M + 20, H - 62, sub)
    if letter_tab:
        c.setFillColor(CORN); c.roundRect(W - M - 54, H - 62, 54, 52, 8, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 30); c.drawCentredString(W - M - 27, H - 48, letter_tab)


def footer(c, W, page):
    c.setFont("Helvetica", 7); c.setFillColor(MUTED)
    c.drawString(M, 20, "Keep this log in a safe, private place.")
    c.drawRightString(W - M, 20, "Corn_Can  |  Password Log  |  personal use  |  p. %d" % page)


def label_line(c, x, y, label, x2, size=9):
    c.setFillColor(MUTED); c.setFont("Helvetica-Bold", size); c.drawString(x, y, label.upper())
    lw = c.stringWidth(label.upper(), "Helvetica-Bold", size) + 8
    c.setStrokeColor(LINE); c.setLineWidth(0.8); c.line(x + lw, y - 2, x2, y - 2)


def login_block(c, x, ytop, w, h):
    c.setStrokeColor(LINE); c.setLineWidth(1); c.setFillColor(white)
    c.roundRect(x, ytop - h, w, h, 8, stroke=1, fill=1)
    c.setFillColor(CREAM); c.roundRect(x, ytop - 24, w, 24, 8, stroke=0, fill=1); c.rect(x, ytop - 24, w, 10, stroke=0, fill=1)
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 10); c.drawString(x + 10, ytop - 16, "WEBSITE / APP")
    c.setStrokeColor(LINE); c.line(x + 104, ytop - 18, x + w - 10, ytop - 18)
    inner = h - 24
    rows = ["Username / email", "Password", "Password (updated)", "Security Q / notes"]
    step = inner / (len(rows) + 0.4)
    y = ytop - 24 - step * 0.95
    half = x + w * 0.62
    for i, r in enumerate(rows):
        if i == 0:
            label_line(c, x + 10, y, r, half - 14); label_line(c, half, y, "Phone", x + w - 10)
        elif i == 2:
            label_line(c, x + 10, y, r, half - 14); label_line(c, half, y, "Date", x + w - 10)
        else:
            label_line(c, x + 10, y, r, x + w - 10)
        y -= step


def p_cover(c, W, H, page):
    c.setFillColor(DARK); c.rect(0, 0, W, H, stroke=0, fill=1)
    c.setFillColor(CORN); c.rect(0, H * 0.42, W, 10, stroke=0, fill=1)
    # simple padlock drawing
    cx, cy = W / 2, H * 0.66
    c.setStrokeColor(CORN); c.setLineWidth(14); c.arc(cx - 50, cy - 10, cx + 50, cy + 110, 0, 180)
    c.line(cx - 50, cy + 50, cx - 50, cy + 10); c.line(cx + 50, cy + 50, cx + 50, cy + 10)
    c.setFillColor(CORN); c.roundRect(cx - 80, cy - 90, 160, 115, 14, stroke=0, fill=1)
    c.setFillColor(DARK); c.circle(cx, cy - 25, 13, stroke=0, fill=1); c.rect(cx - 5, cy - 62, 10, 38, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 44); c.drawCentredString(W / 2, H * 0.34, "Password Log")
    c.setFillColor(CORN); c.setFont("Helvetica", 15); c.drawCentredString(W / 2, H * 0.34 - 32, "Websites  ·  Logins  ·  Wi-Fi  ·  Devices  ·  Licenses")
    c.setStrokeColor(CORN); c.setLineWidth(1)
    c.setFillColor(white); c.setFont("Helvetica", 12)
    c.drawString(W / 2 - 150, H * 0.2, "This book belongs to:"); c.line(W / 2 - 20, H * 0.2 - 2, W / 2 + 150, H * 0.2 - 2)
    c.setFont("Helvetica", 8); c.setFillColor(HexColor("#B8C2C8")); c.drawCentredString(W / 2, 30, "Corn_Can  |  personal use")


def p_howto(c, W, H, page):
    header(c, W, H, "How to Use This Log", "Print the pages you need — single-sided or double-sided.")
    y = H - 110
    items = [
        ("A–Z pages", "Two pages per letter with four login boxes each. File every account under the first letter of the website or app name (e.g. 'Netflix' under N). Pages for numbers & symbols are at the end."),
        ("Updated password line", "Each box has a second password line and a date, so you can record a change without starting a new box."),
        ("Important accounts", "A quick list of your most-used accounts (email, bank, phone carrier) and where each one sends recovery codes."),
        ("Home network & devices", "Router admin login, Wi-Fi names and passwords, guest network, plus device PINs/passcodes and serial numbers."),
        ("Software & subscriptions", "License keys, purchase dates and renewal dates for software and paid apps."),
        ("Tip: hints instead of passwords", "If you prefer, write a hint only you understand instead of the full password."),
        ("Keep it private", "A paper log is only as safe as where you keep it. Store it somewhere secure and private, and never photograph or share pages."),
    ]
    for t, d in items:
        c.setFillColor(CORN); c.circle(M + 6, y + 4, 5, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 12); c.drawString(M + 20, y, t)
        y -= 17
        c.setFont("Helvetica", 10.5); c.setFillColor(HexColor("#374151"))
        words, line = d.split(), ""
        for wd in words:
            if c.stringWidth(line + " " + wd, "Helvetica", 10.5) > W - 2 * M - 20:
                c.drawString(M + 20, y, line); y -= 14; line = wd
            else:
                line = (line + " " + wd).strip()
        c.drawString(M + 20, y, line); y -= 28
    # contents
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 13); c.drawString(M, y - 4, "What's inside")
    y -= 24
    c.setFont("Helvetica", 10.5); c.setFillColor(HexColor("#374151"))
    for t in ["Important accounts & recovery info (1 page)", "A–Z login pages (52 pages, 208 login boxes)",
              "Numbers & symbols logins (2 pages)", "Home network & Wi-Fi (1 page)", "Devices & passcodes (1 page)",
              "Software licenses & subscriptions (1 page)", "Notes (1 page)"]:
        c.drawString(M + 20, y, "•  " + t); y -= 15
    footer(c, W, page)


def p_important(c, W, H, page):
    header(c, W, H, "Important Accounts", "Your most-used accounts and how to recover them.")
    y = H - 100
    cols = [("Account", 0.22), ("Username / email", 0.28), ("Recovery email / phone", 0.30), ("2-step method", 0.20)]
    table(c, W, y, cols, 16, 30)
    footer(c, W, page)


def table(c, W, ytop, cols, nrows, rowh):
    tw = W - 2 * M
    c.setFillColor(SAGE); c.rect(M, ytop - 22, tw, 22, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 9.5)
    x = M
    for h, f in cols:
        c.drawString(x + 6, ytop - 15, h); x += tw * f
    y = ytop - 22
    for i in range(nrows):
        if i % 2: c.setFillColor(LIGHT); c.rect(M, y - rowh, tw, rowh, stroke=0, fill=1)
        y -= rowh
        c.setStrokeColor(LINE); c.setLineWidth(0.5); c.line(M, y, M + tw, y)
    x = M
    for h, f in cols[:-1]:
        x += tw * f; c.line(x, ytop - 22, x, y)
    c.rect(M, y, tw, ytop - y, stroke=1, fill=0)
    return y


def p_logins(letter_):
    def f(c, W, H, page):
        header(c, W, H, "Logins", "Website & app accounts", letter_tab=letter_)
        top = H - 92; bottom = 36; gap = 12
        h = (top - bottom - 3 * gap) / 4
        for i in range(4):
            login_block(c, M, top - i * (h + gap), W - 2 * M, h)
        footer(c, W, page)
    return f


def p_network(c, W, H, page):
    header(c, W, H, "Home Network & Wi-Fi", "Router, internet provider and Wi-Fi details.")
    y = H - 104
    for lab in ["Internet provider", "Account number", "Support phone", "Router brand / model", "Router admin address",
                "Router admin username", "Router admin password"]:
        label_line(c, M, y, lab, W - M, 10); y -= 30
    y -= 10
    for name in ["Main Wi-Fi", "Guest Wi-Fi", "Other network"]:
        c.setFillColor(CREAM); c.roundRect(M, y - 74, W - 2 * M, 84, 8, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawString(M + 10, y - 6, name.upper())
        label_line(c, M + 10, y - 32, "Network name (SSID)", W - M - 10)
        label_line(c, M + 10, y - 60, "Password", W / 2 + 60); label_line(c, W / 2 + 74, y - 60, "Band", W - M - 10)
        y -= 100
    footer(c, W, page)


def p_devices(c, W, H, page):
    header(c, W, H, "Devices & Passcodes", "Phones, computers, tablets, smart-home devices.")
    table(c, W, H - 100, [("Device", 0.2), ("Model", 0.18), ("Serial / IMEI", 0.22), ("PIN / passcode", 0.2), ("Notes", 0.2)], 18, 30)
    footer(c, W, page)


def p_licenses(c, W, H, page):
    header(c, W, H, "Software Licenses & Subscriptions", "License keys and renewal dates.")
    table(c, W, H - 100, [("Software / service", 0.22), ("License key / account", 0.32), ("Purchased", 0.14), ("Renews", 0.14), ("Cost", 0.18)], 18, 30)
    footer(c, W, page)


def p_notes(c, W, H, page):
    header(c, W, H, "Notes", "")
    y = H - 110
    c.setStrokeColor(LINE); c.setLineWidth(0.6)
    while y > 50:
        c.line(M, y, W - M, y); y -= 24
    footer(c, W, page)


def build(path, size):
    W, H = size
    c = canvas.Canvas(path, pagesize=size)
    c.setTitle("Password Log"); c.setAuthor("Corn_Can")
    pages = [p_cover, p_howto, p_important]
    for L in string.ascii_uppercase:
        pages += [p_logins(L), p_logins(L)]
    pages += [p_logins("#"), p_logins("#"), p_network, p_devices, p_licenses, p_notes]
    for i, f in enumerate(pages, 1):
        f(c, W, H, i); c.showPage()
    c.save()
    print(path, len(pages), "pages")


base = sys.argv[1]
build(base + "-letter.pdf", letter)
build(base + "-a4.pdf", A4)
