from PIL import Image, ImageDraw, ImageFont, ImageFilter
import os
from PIL import ImageChops

HI = "/tmp/claude-0/-home-user-corn-can-store-assets/f9ddbad7-1cbb-50db-be35-d6f53f3b5d00/scratchpad/pv/"
OUT = "/home/user/corn-can-store-assets/products/2026-12-07/"
os.makedirs(OUT, exist_ok=True)
DARK = (47, 62, 70)
CORN = (242, 193, 78)
CREAM = (255, 246, 221)
WHITE = (255, 255, 255)
SANS = "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"
BOLD = "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"
TC = 3  # index of Traditional Chinese face in the .ttc collection


LANG = {"zh": False}
def F(size, bold=False):
    if LANG["zh"]:
        return ImageFont.truetype("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc", size, index=0)
    return ImageFont.truetype("/usr/share/fonts/truetype/liberation/LiberationSans-%s.ttf" % ("Bold" if bold else "Regular"), size)


def shot(name, top=0.0, bottom=1.0, left=0.0, right=1.0):
    im = Image.open(HI + name).convert("RGB")
    bb = ImageChops.difference(im, Image.new("RGB", im.size, "white")).getbbox()
    im = im.crop((max(bb[0]-20,0), max(bb[1]-20,0), min(bb[2]+20,im.width), min(bb[3]+20,im.height)))
    w, h = im.size
    return im.crop((int(w * left), int(h * top), int(w * right), int(h * bottom)))


def card(canvas, im, box, radius=14):
    """Paste screenshot scaled to fit box (x, y, w, h) with border + shadow."""
    x, y, bw, bh = box
    s = min(bw / im.width, bh / im.height)
    im = im.resize((int(im.width * s), int(im.height * s)), Image.LANCZOS)
    sh = Image.new("RGBA", (im.width + 40, im.height + 40), (0, 0, 0, 0))
    ImageDraw.Draw(sh).rounded_rectangle((20, 24, im.width + 20, im.height + 24), radius, fill=(0, 0, 0, 90))
    sh = sh.filter(ImageFilter.GaussianBlur(10))
    canvas.paste(sh, (x - 20, y - 20), sh)
    frame = Image.new("RGB", (im.width + 12, im.height + 12), WHITE)
    frame.paste(im, (6, 6))
    mask = Image.new("L", frame.size, 0)
    ImageDraw.Draw(mask).rounded_rectangle((0, 0, frame.width, frame.height), radius, fill=255)
    canvas.paste(frame, (x - 6, y - 6), mask)
    return im.width, im.height


def wrap(draw, text, fnt, maxw):
    lines, cur = [], ""
    tokens = list(text) if any("一" <= ch <= "鿿" for ch in text) else text.split(" ")
    sep = "" if len(tokens) and len(tokens[0]) <= 1 and any("一" <= ch <= "鿿" for ch in text) else " "
    for t in tokens:
        trial = (cur + sep + t) if cur else t
        if draw.textlength(trial, font=fnt) <= maxw:
            cur = trial
        else:
            lines.append(cur)
            cur = t
    if cur:
        lines.append(cur)
    return lines


def text_block(draw, xy, text, fnt, fill, maxw, gap=1.18):
    x, y = xy
    lines = [l for part in text.split("\n") for l in wrap(draw, part, fnt, maxw)]
    for line in lines:
        draw.text((x, y), line, font=fnt, fill=fill)
        y += int(fnt.size * gap)
    return y


def brand(draw, x, y, color=WHITE, size=26):
    draw.rounded_rectangle((x, y + 4, x + 22, y + 26), 6, fill=CORN)
    draw.text((x + 32, y - 2), "Corn_Can", font=F(size, True), fill=color)


def main_cover(p):
    W, H = 1280, 720
    c = Image.new("RGB", (W, H), CREAM)
    d = ImageDraw.Draw(c)
    d.rectangle((0, 0, 500, H), fill=DARK)
    d.rounded_rectangle((44, 44, 44 + d.textlength(p["tag"], font=F(22, True)) + 32, 86), 21, fill=CORN)
    d.text((60, 52), p["tag"], font=F(22, True), fill=DARK)
    y = text_block(d, (44, 110), p["title"], F(p.get("tsize", 50), True), WHITE, 420, 1.15)
    y = text_block(d, (44, y + 14), p["sub"], F(24), CORN, 420, 1.3)
    y += 18
    for b in p["bullets"][:4]:
        d.ellipse((46, y + 12, 56, y + 22), fill=CORN)
        y = text_block(d, (70, y), b, F(21), WHITE, 400, 1.3) + 6
    brand(d, 44, H - 70)
    d.text((W - 24, H - 34), p["apps"], font=F(18), fill=DARK, anchor="rs")
    a, b2 = p["shots"][0], p["shots"][1]
    card(c, a, (560, 60, 680, 380))
    card(c, b2, (640, 330, 600, 320))
    c.save(OUT + p["slug"] + "-cover.png", optimize=True)


def pin_cover(p):
    W, H = 1000, 1500
    c = Image.new("RGB", (W, H), CREAM)
    d = ImageDraw.Draw(c)
    d.rectangle((0, 0, W, 470), fill=DARK)
    d.rounded_rectangle((60, 56, 60 + d.textlength(p["tag"], font=F(30, True)) + 44, 112), 28, fill=CORN)
    d.text((82, 66), p["tag"], font=F(30, True), fill=DARK)
    y = text_block(d, (60, 140), p["pin_title"], F(p.get("ptsize", 72), True), WHITE, 880, 1.12)
    text_block(d, (60, y + 22), p["sub"], F(32), CORN, 880, 1.3)
    a, b2 = p["shots"][0], p["shots"][1]
    _, h1 = card(c, a, (60, 530, 880, 400))
    y2 = 530 + h1 + 50
    _, h2 = card(c, b2, (100, y2, 840, 1210 - y2))
    y = max(1250, y2 + h2 + 50)
    for b in p["bullets"][:3]:
        d.ellipse((64, y + 15, 78, y + 29), fill=CORN)
        y = text_block(d, (96, y), b, F(30), DARK, 840, 1.25) + 4
    brand(d, 60, H - 62, DARK, 30)
    d.text((W - 60, H - 30), p["apps"], font=F(24), fill=DARK, anchor="rs")
    c.save(OUT + p["slug"] + "-pin.png", optimize=True)











EN = [dict(slug="teacher-gradebook-attendance", tag="Excel template",
           title="Teacher Gradebook & Attendance Tracker", pin_title="Teacher Gradebook & Attendance Tracker", tsize=44, ptsize=66,
           sub="Weighted grades, attendance and student reports for one class.",
           bullets=["Weighted category grades & letter grades", "Missing (M) & excused (EX) codes",
                    "Attendance register for 100 class days", "Printable student progress report"],
           apps="Excel · Google Sheets · LibreOffice",
           shots=[shot("gb-1.png", bottom=0.36), shot("gb-4.png", right=0.67)])]
for p in EN:
    main_cover(p); pin_cover(p)

# planner printable
p = dict(slug="time-blocking-planner", tag="Printable PDF", title="Time-Blocking Planner",
         pin_title="Printable Time-Blocking Daily Planner", sub="9 pages · undated · US Letter & A4",
         bullets=["Daily planner in 30-minute blocks", "Plan vs Actual & focus session pages",
                  "Weekly time blocks, priorities & review", "Routine builder & ideal-day template"],
         apps="Print at home · US Letter & A4")
W, H = 1280, 720
c = Image.new("RGB", (W, H), CREAM); d = ImageDraw.Draw(c)
d.rectangle((0, 0, 500, H), fill=DARK)
d.rounded_rectangle((44, 44, 44 + d.textlength(p["tag"], font=F(22, True)) + 32, 86), 21, fill=CORN)
d.text((60, 52), p["tag"], font=F(22, True), fill=DARK)
y = text_block(d, (44, 110), p["title"], F(50, True), WHITE, 420, 1.15)
y = text_block(d, (44, y + 14), p["sub"], F(24), CORN, 420, 1.3); y += 18
for b in p["bullets"]:
    d.ellipse((46, y + 12, 56, y + 22), fill=CORN); y = text_block(d, (70, y), b, F(21), WHITE, 400, 1.3) + 6
brand(d, 44, H - 70)
d.text((W - 24, H - 34), p["apps"], font=F(18), fill=DARK, anchor="rs")
card(c, shot("tb3-3.png"), (550, 50, 340, 600))
card(c, shot("tb6-6.png"), (910, 50, 340, 600))
c.save(OUT + p["slug"] + "-cover.png", optimize=True)
W, H = 1000, 1500
c = Image.new("RGB", (W, H), CREAM); d = ImageDraw.Draw(c)
d.rectangle((0, 0, W, 470), fill=DARK)
d.rounded_rectangle((60, 56, 60 + d.textlength(p["tag"], font=F(30, True)) + 44, 112), 28, fill=CORN)
d.text((82, 66), p["tag"], font=F(30, True), fill=DARK)
y = text_block(d, (60, 140), p["pin_title"], F(70, True), WHITE, 880, 1.12)
text_block(d, (60, y + 18), p["sub"], F(32), CORN, 880, 1.3)
card(c, shot("tb3-3.png"), (70, 520, 410, 640))
card(c, shot("tb7-7.png"), (520, 520, 410, 640))
y = 1200
for b in p["bullets"][:3]:
    d.ellipse((64, y + 15, 78, y + 29), fill=CORN); y = text_block(d, (96, y), b, F(30), DARK, 840, 1.25) + 4
brand(d, 60, H - 62, DARK, 30)
d.text((W - 60, H - 30), p["apps"], font=F(24), fill=DARK, anchor="rs")
c.save(OUT + p["slug"] + "-pin.png", optimize=True)

LANG["zh"] = True
ZH = dict(slug="job-offer-comparison-tw", tag="Excel 範本",
          title="轉職 Offer 比較＆\n年後轉職規劃表", pin_title="轉職 Offer 比較＆\n年後轉職規劃表", tsize=46, ptsize=66,
          sub="年薪、通勤、實質時薪、加權評分，一張表比清楚。",
          bullets=["目前工作 vs 3 個 offer 年薪自動試算", "通勤時間換算實質時薪",
                   "自訂權重加權評分與排名", "年終發放日 vs 離職時程試算"],
          apps="Excel · Google 試算表 · LibreOffice",
          shots=[shot("of-1.png", right=0.585), shot("of-3.png", right=0.6)])
main_cover(ZH); pin_cover(ZH)
