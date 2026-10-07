"""Test assets for the new-types decks: fictional wordmark logos, a phone UI screen, short clips.

usage: python make_assets.py   (from this folder; writes ./images, ./clips and ../new-types-he/images, clips)
All brand names are invented for the test decks.
"""
import shutil, subprocess
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

HERE = Path(__file__).parent
HE = HERE.parent / "new-types-he"
WF = Path(r"C:\Windows\Fonts")
UF = Path.home() / "AppData/Local/Microsoft/Windows/Fonts"


def font(name, size):
    for d in (UF, WF):
        if (d / name).exists():
            return ImageFont.truetype(str(d / name), size)
    raise FileNotFoundError(name)


def heb(t):
    """PIL without raqm draws left to right: reverse the line for display, keeping figures and Latin words in
    their own order (plain text, no nikud)."""
    import re
    if not re.search(r"[֐-׿]", t):
        return t
    return re.sub(r"[A-Za-z0-9%.,:]+", lambda m: m.group(0)[::-1], t[::-1])


def wordmark(out, text, fnt, size, color, mark=None, track=0, upper=False, rtl=False):
    f = font(fnt, size)
    t = text.upper() if upper else text
    t = heb(t) if rtl else t
    tmp = Image.new("RGBA", (10, 10))
    d = ImageDraw.Draw(tmp)
    widths = [d.textlength(ch, font=f) for ch in t]
    tw = sum(widths) + track * (len(t) - 1)
    asc, desc = f.getmetrics()
    mh = asc + desc
    mw = int(mh * 1.1) if mark else 0
    W_, H_ = int(tw + mw + 40), int(mh + 40)
    im = Image.new("RGBA", (W_, H_), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    x = 20
    if mark:
        cy, r = H_ / 2, mh * 0.38
        cx = x + r
        if mark == "circle":
            d.ellipse((cx - r, cy - r, cx + r, cy + r), fill=color)
            d.ellipse((cx - r * 0.45, cy - r * 0.45, cx + r * 0.45, cy + r * 0.45), fill=(0, 0, 0, 0))
        elif mark == "tri":
            d.polygon([(cx - r, cy + r), (cx + r, cy + r), (cx, cy - r)], fill=color)
        elif mark == "bars":
            for k in range(3):
                d.rectangle((cx - r + k * r * 0.75, cy + r - (k + 1) * r * 0.62, cx - r + k * r * 0.75 + r * 0.5, cy + r), fill=color)
        elif mark == "diamond":
            d.polygon([(cx, cy - r), (cx + r, cy), (cx, cy + r), (cx - r, cy)], fill=color)
        x += mw
    for ch, w in zip(t, widths):
        d.text((x, 20), ch, font=f, fill=color)
        x += w + track
    im.save(out)


def phone_ui(out, rtl=False):
    """A plain mobile screen (status bar, a figure, a list) in the deck's colours."""
    Wp, Hp = 1170, 2532
    dark = rtl
    bg, fg, mut, acc = ((17, 17, 17), (245, 243, 238), (140, 138, 132), (230, 59, 46)) if dark else \
        ((246, 244, 239), (11, 37, 69), (110, 118, 130), (228, 87, 46))
    im = Image.new("RGB", (Wp, Hp), bg)
    d = ImageDraw.Draw(im)
    fb = "Rubik-Bold.ttf" if rtl else "Inter-SemiBold.ttf"
    fr = "Rubik-Regular.ttf" if rtl else "Inter-Regular.ttf"
    T = heb if rtl else (lambda s: s)

    def txt(x, y, s, f, fill, anchor="la"):
        if rtl:
            anchor = {"la": "ra", "ra": "la"}.get(anchor, anchor)
            x = Wp - x
        d.text((x, y), T(s), font=f, fill=fill, anchor=anchor)

    txt(80, 70, "9:41", font(fb, 46), fg)
    bx = 110 if rtl else Wp - 230   # battery opposite the clock
    d.rounded_rectangle((bx, 78, bx + 120, 118), radius=14, outline=fg, width=4)
    d.rounded_rectangle((bx + 8, 86, bx + 90, 110), radius=8, fill=fg)
    if rtl:
        txt(80, 260, "המסלול שלי", font(fr, 54), mut)
        txt(80, 340, "שבוע 12 מתוך 16", font(fb, 84), fg)
        big, lab = "78%", "מהשיעורים הושלמו"
        rows = [("שיעור 41 · פרומפטים לווידאו", "הושלם"), ("שיעור 42 · סוכן ראשון", "הושלם"),
                ("שיעור 43 · מצגת מבריף", "עכשיו"), ("שיעור 44 · אוטומציות", "נעול"), ("שיעור 45 · מותג", "נעול")]
    else:
        txt(80, 260, "Lane NW-14 · Rotterdam → Lyon", font(fr, 50), mut)
        txt(80, 340, "On-time this month", font(fb, 84), fg)
        big, lab = "97.2%", "of 412 shipments delivered on time"
        rows = [("Mon · 31 loads", "100%"), ("Tue · 28 loads", "96%"), ("Wed · 35 loads", "97%"),
                ("Thu · 30 loads", "93%"), ("Fri · 26 loads", "100%")]
    txt(80, 520, big, font("Montserrat-Bold.ttf" if not rtl else "Rubik-Bold.ttf", 300), acc)
    txt(84, 880, lab, font(fr, 52), mut)
    d.rectangle((80, 1000, Wp - 80, 1004), fill=mut)
    y = 1060
    for a, b in rows:
        txt(80, y, a, font(fr, 54), fg)
        txt(Wp - 80, y, b, font(fb, 54), acc if b in ("עכשיו", "93%") else fg, anchor="ra")
        y += 130
        d.rectangle((80, y - 34, Wp - 80, y - 32), fill=(60, 60, 60) if dark else (220, 216, 208))
    d.rounded_rectangle((80, Hp - 360, Wp - 80, Hp - 210), radius=75, fill=acc)
    txt(Wp / 2, Hp - 285, "המשך לשיעור" if rtl else "Share proof page", font(fb, 58), (255, 255, 255), anchor="mm")
    d.rounded_rectangle((Wp / 2 - 200, Hp - 60, Wp / 2 + 200, Hp - 48), radius=6, fill=fg)
    im.resize((585, 1266), Image.LANCZOS).save(out)


def enc(src, out, extra_vf=None, t=None):
    vf = "scale='min(1920,iw)':-2" + ("," + extra_vf if extra_vf else "")
    cmd = ["ffmpeg", "-v", "error", "-y", "-i", str(src)] + (["-t", str(t)] if t else []) + \
          ["-vf", vf, "-c:v", "libx264", "-b:v", "8M", "-maxrate", "10M", "-bufsize", "16M", "-pix_fmt", "yuv420p",
           "-movflags", "+faststart", "-an", str(out)]
    subprocess.run(cmd, check=True)


def kenburns(img, out, secs=6):
    """A slow push-in on a still: code-made motion for a full-bleed background."""
    n = secs * 30
    subprocess.run(["ffmpeg", "-v", "error", "-y", "-loop", "1", "-i", str(img), "-vf",
                    f"scale=3840:-2,zoompan=z='1+0.10*on/{n}':x='iw/2-(iw/zoom/2)':y='ih/2-(ih/zoom/2)':d={n}:s=1920x1080:fps=30",
                    "-t", str(secs), "-c:v", "libx264", "-b:v", "8M", "-pix_fmt", "yuv420p", "-movflags", "+faststart",
                    "-an", str(out)], check=True)


def slideshow(pngs, out, hold=2.2, fade=0.6):
    """Slides cross-fading: a 'live report' clip for the laptop screen."""
    inputs = []
    for p in pngs:
        inputs += ["-loop", "1", "-t", str(hold + fade), "-i", str(p)]
    fl, last = [], "[0:v]"
    for i in range(1, len(pngs)):
        o = f"[x{i}]"
        fl.append(f"{last}[{i}:v]xfade=transition=fade:duration={fade}:offset={i * hold}{o}")
        last = o
    fl.append(f"{last}scale=1600:900,format=yuv420p[v]")
    subprocess.run(["ffmpeg", "-v", "error", "-y", *inputs, "-filter_complex", ";".join(fl), "-map", "[v]",
                    "-c:v", "libx264", "-b:v", "6M", "-r", "30", "-movflags", "+faststart", "-an", str(out)], check=True)


if __name__ == "__main__":
    for base in (HERE, HE):
        (base / "images" / "logos").mkdir(parents=True, exist_ok=True)
        (base / "clips").mkdir(exist_ok=True)
    navy, coral = (11, 37, 69, 255), (228, 87, 46, 255)
    en = [("halcyon.png", "Halcyon Freight", "Manrope-wght.ttf", 120, navy, "circle", 0, False),
          ("ostra.png", "OSTRA", "BebasNeue-Regular.ttf", 170, navy, None, 18, False),
          ("pinecrest.png", "Pinecrest Foods", "PlayfairDisplay-Bold.ttf", 120, navy, "tri", 0, False),
          ("kite.png", "kite&co", "Sora-Bold.ttf", 140, navy, None, -2, False),
          ("meridian.png", "Meridian Parts", "SpaceGrotesk.ttf", 115, navy, "bars", 0, False),
          ("lumenhaus.png", "Lumenhaus", "Fraunces-Bold.ttf", 135, navy, None, 0, False),
          ("brightwater.png", "BRIGHTWATER", "Montserrat-Black.ttf", 100, navy, "diamond", 6, False),
          ("arcadia.png", "Arcadia Retail", "Outfit-wght.ttf", 125, navy, None, 0, False)]
    for args in en:
        wordmark(HERE / "images" / "logos" / args[0], *args[1:])
    ivory = (245, 243, 238, 255)
    he = [("gilboa.png", "גלבוע תעשיות", "FbMatador-Bold.otf", 130, ivory, "tri", 0, False, True),
          ("orchard.png", "Orchard Labs", "Sora-Bold.ttf", 120, ivory, "circle", 0, False, False),
          ("maslul.png", "מסלול", "SecularOne-Regular.ttf", 160, ivory, None, 0, False, True),
          ("nimbus.png", "NIMBUS", "BebasNeue-Regular.ttf", 170, ivory, None, 16, False, False),
          ("tavor.png", "תבור פיננסים", "Rubik-Bold.ttf", 120, ivory, "bars", 0, False, True),
          ("kesher.png", "קשר", "FbElitism-Bold.otf", 170, ivory, "diamond", 0, False, True),
          ("atlas.png", "Atlas & Rowe", "PlayfairDisplay-Bold.ttf", 115, ivory, None, 0, False, False),
          ("yam.png", "ים דיגיטל", "Heebo-Bold.ttf", 130, ivory, "circle", 0, False, True)]
    for args in he:
        wordmark(HE / "images" / "logos" / args[0], *args[1:])
    phone_ui(HERE / "images" / "phone-lane.png")
    phone_ui(HE / "images" / "phone-course.png", rtl=True)
    nw = HERE.parent / "northwind"
    shutil.copy(nw / "images" / "truck.jpg", HERE / "images" / "truck.jpg")
    for k in ("portrait-1", "portrait-2", "portrait-3"):
        shutil.copy(nw / "images" / f"{k}.jpg", HERE / "images" / f"{k}.jpg")
    shutil.copy(nw / "northwind-final_render" / "p05.png", HERE / "images" / "lane-report.png")
    kenburns(nw / "images" / "truck.jpg", HERE / "clips" / "truck-push.mp4")
    slideshow([nw / "northwind-final_render" / f"p{k}.png" for k in ("04", "05", "13")], HERE / "clips" / "lane-report.mp4")
    tg = HERE.parent / "test-guide-he" / "images"
    for k in ("brief.png", "present.png"):
        shutil.copy(tg / k, HE / "images" / k)
    enc(r"D:\podium-promo\film3d\clips\stage.mp4", HE / "clips" / "stage.mp4")
    enc(r"D:\podium-promo\film3d\clips\war.mp4", HE / "clips" / "war.mp4")
    enc(r"D:\podium-promo\film3d\clips\reveal.mp4", HE / "clips" / "reveal.mp4")
    enc(r"D:\podium-promo\heroes\agents-section-he.mp4", HE / "clips" / "agents-build.mp4")
    print("ok")
