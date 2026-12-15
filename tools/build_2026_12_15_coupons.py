"""Printable Love Coupon Book PDF (US Letter & A4)."""
import sys, math
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.colors import HexColor, white

DARK = HexColor("#2F3E46"); CORN = HexColor("#F2C14E"); ROSE = HexColor("#D9546A"); BLUSH = HexColor("#FBE4E8")
CREAM = HexColor("#FFF6DD"); MUTED = HexColor("#6B7280"); TXT = HexColor("#374151"); LINE = HexColor("#C9CED6")
M = 36
NAME = "Love Coupon Book"

COUPONS = [
    ("Breakfast in Bed", "One breakfast served to you in bed, coffee or tea included."),
    ("Movie Night - Your Pick", "You choose the movie. I bring the snacks and the blanket."),
    ("Back Rub", "Good for one 15-minute back or shoulder rub, no rushing."),
    ("Dishes Duty", "I'll do the dishes every night for one whole week."),
    ("Dinner of Your Choice", "I'll cook (or order) any dinner you're craving."),
    ("Sleep In", "Sleep as long as you like. I'll handle the morning."),
    ("Phone-Free Date", "A dinner date where both phones stay in another room."),
    ("Picnic Date", "I'll pack the basket, pick the spot and bring dessert."),
    ("Win One Argument", "Redeem to end any disagreement - you win, no questions."),
    ("Kitchen Slow Dance", "One slow dance in the kitchen to a song of your choice."),
    ("Coffee Date", "A coffee shop date - drinks and pastries are on me."),
    ("Unlimited Hugs", "Valid for one full day of hugs on demand."),
    ("Handwritten Love Letter", "A real letter, on paper, written just for you."),
    ("Relaxing Bath Night", "I'll set up a warm bath with candles and your favorite music."),
    ("Game Night", "Your favorite board game, card game or video game - you pick."),
    ("Day Trip", "A day trip to a place of your choosing. I'll plan the details."),
    ("Dessert Run", "Any dessert you want, delivered by me, any night this month."),
    ("Remote Control", "You're in charge of the remote for one full evening."),
    ("Yes Day", "I'll say yes to your (reasonable!) requests for one day."),
    ("Stargazing Night", "Blankets, warm drinks and a night under the stars."),
    ("Chore of Your Choice", "Pick one chore you dislike - I'll do it this time."),
    ("Plan a Surprise", "I'll plan a surprise date. All you have to do is show up."),
    ("Walk & Talk", "A long walk together, just us, wherever you'd like to go."),
    ("Car Wash", "Your car, washed inside and out, by me."),
]
PAGES = ["Cover / gift page", "How to Use", "Coupons 1-6", "Coupons 7-12", "Coupons 13-18", "Coupons 19-24",
         "Blank Write-In Coupons (6)", "Booklet Covers & Gift Tags"]


def heart(c, x, y, s, color):
    """Heart centred at (x, y), width about 2*s."""
    c.setFillColor(color)
    r = s * 0.5
    c.circle(x - r, y + r * 0.35, r, stroke=0, fill=1)
    c.circle(x + r, y + r * 0.35, r, stroke=0, fill=1)
    p = c.beginPath()
    p.moveTo(x - 2 * r + r * 0.03, y + r * 0.15)
    p.lineTo(x, y - 1.55 * s)
    p.lineTo(x + 2 * r - r * 0.03, y + r * 0.15)
    p.close()
    c.drawPath(p, stroke=0, fill=1)


def wrap(c, text, fnt, size, maxw):
    words, lines, cur = text.split(), [], ""
    for w in words:
        t = (cur + " " + w).strip()
        if c.stringWidth(t, fnt, size) <= maxw: cur = t
        else: lines.append(cur); cur = w
    if cur: lines.append(cur)
    return lines


def foot(c, W, page):
    c.setFont("Helvetica", 7); c.setFillColor(MUTED)
    c.drawRightString(W - M, 14, "Corn_Can  |  %s  |  personal use  |  p. %d" % (NAME, page))


def cut_lines(c, x0, y0, cw, ch, cols, rows):
    c.setStrokeColor(LINE); c.setLineWidth(0.6); c.setDash(4, 3)
    for i in range(cols + 1):
        c.line(x0 + i * cw, y0, x0 + i * cw, y0 + rows * ch)
    for j in range(rows + 1):
        c.line(x0, y0 + j * ch, x0 + cols * cw, y0 + j * ch)
    c.setDash()


def coupon(c, x, y, w, h, num, title, body, blank=False):
    pad = 9
    c.setFillColor(BLUSH); c.roundRect(x + pad, y + pad, w - 2 * pad, h - 2 * pad, 10, stroke=0, fill=1)
    c.setStrokeColor(ROSE); c.setLineWidth(1.2); c.roundRect(x + pad + 5, y + pad + 5, w - 2 * pad - 10, h - 2 * pad - 10, 7, stroke=1, fill=0)
    # left stub
    sx = x + pad + 5 + 58
    c.setDash(2, 2); c.line(sx, y + pad + 12, sx, y + h - pad - 12); c.setDash()
    cy = y + h / 2
    heart(c, x + pad + 5 + 29, cy + 10, 13, ROSE)
    c.setFillColor(ROSE); c.setFont("Helvetica-Bold", 8); c.drawCentredString(x + pad + 34, cy - 22, "No. %02d" % num if num else "No. ___")
    tx = sx + 10; tw = x + w - pad - 14 - tx
    c.setFillColor(ROSE); c.setFont("Helvetica-Bold", 7.5); c.drawString(tx, y + h - pad - 22, "THIS COUPON IS GOOD FOR")
    if blank:
        c.setStrokeColor(ROSE); c.setLineWidth(0.6)
        for k in range(3):
            yy = y + h - pad - 44 - k * 20
            c.line(tx, yy, tx + tw, yy)
    else:
        c.setFillColor(DARK); fs = 17
        while c.stringWidth(title, "Helvetica-Bold", fs) > tw and fs > 10: fs -= 0.5
        c.setFont("Helvetica-Bold", fs); c.drawString(tx, y + h - pad - 42, title)
        c.setFillColor(TXT); c.setFont("Helvetica", 10)
        yy = y + h - pad - 62
        for line in wrap(c, body, "Helvetica", 10, tw):
            c.drawString(tx, yy, line); yy -= 13
    c.setFillColor(MUTED); c.setFont("Helvetica", 8)
    by = y + pad + 16
    lw = (tw - 8) / 2
    for k, lab in enumerate(["To:", "From:"]):
        xx = tx + k * (lw + 8)
        c.drawString(xx, by + 16, lab); c.setStrokeColor(LINE); c.line(xx + c.stringWidth(lab, "Helvetica", 8) + 3, by + 15, xx + lw, by + 15)
    c.drawString(tx, by, "Expires:"); c.line(tx + 36, by - 1, tx + lw, by - 1)


def coupon_page(c, W, H, page, items, start, blank=False, heading=None):
    cols, rows = 2, 3
    top = H - 66
    gw = W - 2 * M + 0; cw = gw / cols
    ch = min(200, (top - 40) / rows)
    y0 = top - rows * ch
    c.setFillColor(ROSE); c.setFont("Helvetica-Bold", 14); c.drawString(M, H - 40, heading or "Love Coupons")
    c.setFillColor(MUTED); c.setFont("Helvetica", 8.5)
    c.drawRightString(W - M, H - 40, "Cut along the dashed lines")
    for i in range(6):
        col, row = i % 2, i // 2
        x = M + col * cw; y = y0 + (rows - 1 - row) * ch
        if blank:
            coupon(c, x, y, cw, ch, None, "", "", blank=True)
        else:
            t, b = items[i]
            coupon(c, x, y, cw, ch, start + i, t, b)
    cut_lines(c, M, y0, cw, ch, cols, rows)
    foot(c, W, page)


def p_cover(c, W, H, page):
    c.setFillColor(BLUSH); c.rect(0, 0, W, H, stroke=0, fill=1)
    c.setFillColor(ROSE); c.rect(0, H - 14, W, 14, stroke=0, fill=1); c.rect(0, 0, W, 14, stroke=0, fill=1)
    heart(c, W / 2, H * 0.66, 70, ROSE)
    for dx, dy, s in [(-150, 40, 16), (150, 70, 20), (-120, -110, 12), (130, -90, 14)]:
        heart(c, W / 2 + dx, H * 0.66 + dy, s, CORN)
    c.setFillColor(DARK); c.setFont("Helvetica-Bold", 44); c.drawCentredString(W / 2, H * 0.43, "Love Coupons")
    c.setFillColor(ROSE); c.setFont("Helvetica", 15)
    c.drawCentredString(W / 2, H * 0.43 - 30, "24 little promises, ready to redeem")
    c.setFillColor(TXT); c.setFont("Helvetica", 13)
    for i, t in enumerate(["To:", "From:", "Date:"]):
        y = H * 0.27 - i * 30
        c.drawString(W / 2 - 150, y, t); c.setStrokeColor(ROSE); c.setLineWidth(1); c.line(W / 2 - 90, y - 2, W / 2 + 150, y - 2)
    c.setFont("Helvetica", 8); c.setFillColor(MUTED)
    c.drawCentredString(W / 2, 26, "Corn_Can  |  print, cut, staple or hole-punch, and give")


def p_howto(c, W, H, page):
    c.setFillColor(ROSE); c.rect(0, H - 66, W, 66, stroke=0, fill=1)
    c.setFillColor(white); c.setFont("Helvetica-Bold", 21); c.drawString(M + 4, H - 40, "How to Use")
    c.setFont("Helvetica", 10); c.drawString(M + 4, H - 56, "Valentine's Day, anniversaries, birthdays - or just because.")
    steps = [("1. Print", "Print on cardstock or regular paper, at 100% / 'Actual size'. Color or black & white both work. Use the US Letter or A4 file to match your paper."),
             ("2. Fill in", "Write the To / From names and an expiry date on each coupon (or leave the expiry blank for 'never expires'). Use the 6 blank coupons for your own ideas."),
             ("3. Cut", "Cut along the dashed lines. Each page has 6 coupons."),
             ("4. Assemble", "Cut out a booklet cover from the last page, stack it on top of the coupons, and staple along the left edge - or punch a hole and tie with ribbon."),
             ("5. Give", "Add a gift tag and hand it over. The person redeems a coupon by giving it back to you, and you tear off or sign the left stub.")]
    y = H - 100
    for t, body in steps:
        c.setFillColor(CORN); c.roundRect(M, y - 6, 92, 22, 6, stroke=0, fill=1)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 11); c.drawCentredString(M + 46, y + 1, t)
        c.setFillColor(TXT); c.setFont("Helvetica", 10.5)
        for line in wrap(c, body, "Helvetica", 10.5, W - 2 * M - 110):
            c.drawString(M + 106, y + 2, line); y -= 14.5
        y -= 14
    y -= 4
    c.setFillColor(ROSE); c.setFont("Helvetica-Bold", 10); c.drawString(M, y, "WHAT'S INSIDE (%d PAGES)" % len(PAGES))
    c.setStrokeColor(ROSE); c.line(M, y - 4, W - M, y - 4); y -= 22
    for i, t in enumerate(PAGES):
        c.setFillColor(ROSE); c.setFont("Helvetica-Bold", 9.5); c.drawString(M, y, "%d" % (i + 1))
        c.setFillColor(TXT); c.setFont("Helvetica", 9.5); c.drawString(M + 20, y, t); y -= 16
    y -= 10
    c.setFillColor(ROSE); c.setFont("Helvetica-Bold", 10); c.drawString(M, y, "THE 24 COUPONS")
    c.setStrokeColor(ROSE); c.line(M, y - 4, W - M, y - 4); y -= 20
    cw = (W - 2 * M) / 3
    for i, (t, _) in enumerate(COUPONS):
        col, row = i // 8, i % 8
        c.setFillColor(TXT); c.setFont("Helvetica", 9.2)
        c.drawString(M + col * cw, y - row * 15, "%2d. %s" % (i + 1, t))
    y -= 8 * 15 + 12
    c.setFillColor(MUTED); c.setFont("Helvetica-Oblique", 8.5)
    for line in wrap(c, "Tip: tuck one coupon into a lunch bag, a coat pocket or under a pillow instead of giving them all at once.", "Helvetica-Oblique", 8.5, W - 2 * M):
        c.drawString(M, y, line); y -= 12
    foot(c, W, page)


def p_covers(c, W, H, page):
    c.setFillColor(ROSE); c.setFont("Helvetica-Bold", 14); c.drawString(M, H - 40, "Booklet Covers & Gift Tags")
    c.setFillColor(MUTED); c.setFont("Helvetica", 8.5); c.drawRightString(W - M, H - 40, "Cut along the dashed lines")
    cw = (W - 2 * M) / 2; top = H - 66; ch = min(200, (top - 40) / 3)
    y0 = top - 3 * ch
    labels = [("Love Coupons", "for my favorite person"), ("Love Coupons", "redeem with a smile"),
              ("Love Coupons", "good for many happy moments")]
    for row in range(2):
        for col in range(2):
            x = M + col * cw; y = y0 + (2 - row) * ch; pad = 9
            fill = ROSE if (row + col) % 2 == 0 else DARK
            c.setFillColor(fill); c.roundRect(x + pad, y + pad, cw - 2 * pad, ch - 2 * pad, 10, stroke=0, fill=1)
            heart(c, x + cw / 2, y + ch * 0.64, 18, CORN if fill == DARK else white)
            t, s = labels[(row * 2 + col) % 3]
            c.setFillColor(white); c.setFont("Helvetica-Bold", 22); c.drawCentredString(x + cw / 2, y + ch * 0.36, t)
            c.setFont("Helvetica", 10); c.drawCentredString(x + cw / 2, y + ch * 0.36 - 18, s)
            c.setFont("Helvetica", 9); c.drawCentredString(x + cw / 2, y + pad + 14, "To: ______________   From: ______________")
    # gift tags (bottom row: 4 small tags)
    tw = (W - 2 * M) / 4
    for k in range(4):
        x = M + k * tw; y = y0; pad = 7
        c.setFillColor(BLUSH); c.roundRect(x + pad, y + pad, tw - 2 * pad, ch - 2 * pad, 8, stroke=0, fill=1)
        c.setStrokeColor(ROSE); c.setLineWidth(1); c.circle(x + tw / 2, y + ch - pad - 16, 5, stroke=1, fill=0)
        heart(c, x + tw / 2, y + ch * 0.55, 11, ROSE)
        c.setFillColor(DARK); c.setFont("Helvetica-Bold", 10.5)
        c.drawCentredString(x + tw / 2, y + ch * 0.36, ["Be mine", "Just because", "With love", "For you"][k])
        c.setFillColor(TXT); c.setFont("Helvetica", 8)
        c.drawCentredString(x + tw / 2, y + pad + 30, "To: ____________")
        c.drawCentredString(x + tw / 2, y + pad + 15, "From: __________")
    cut_lines(c, M, y0 + ch, cw, ch, 2, 2)
    cut_lines(c, M, y0, tw, ch, 4, 1)
    foot(c, W, page)


def build(path, size):
    W, H = size
    c = canvas.Canvas(path, pagesize=size)
    c.setTitle("Love Coupon Book - Corn_Can"); c.setAuthor("Corn_Can")
    p_cover(c, W, H, 1); c.showPage()
    p_howto(c, W, H, 2); c.showPage()
    for k in range(4):
        coupon_page(c, W, H, 3 + k, COUPONS[k * 6:(k + 1) * 6], k * 6 + 1); c.showPage()
    coupon_page(c, W, H, 7, None, 0, blank=True, heading="Write Your Own Coupons"); c.showPage()
    p_covers(c, W, H, 8); c.showPage()
    c.save()


assert len(COUPONS) == 24 and len(PAGES) == 8
out = sys.argv[1]
build(out + "/love-coupon-book-letter.pdf", letter)
build(out + "/love-coupon-book-a4.pdf", A4)
print("ok")
