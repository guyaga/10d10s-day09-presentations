"""
Branded PPTX Builder Template
Copy this file, customize BRAND_CONFIG and SLIDES, then run.

Usage:
  1. Copy to your output directory
  2. Edit BRAND_CONFIG with your brand
  3. Edit SLIDES list with your content
  4. Run: python build_presentation.py
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
import os, platform

# ══════════════════════════════════════════════════
# BRAND CONFIG — CUSTOMIZE FOR YOUR BRAND
# ══════════════════════════════════════════════════
BRAND_CONFIG = {
    "name": "Your Brand",
    "tagline": "Your Tagline",
    "website": "yoursite.com",
    "colors": {
        "primary_bg": "#111111",
        "accent":     "#E63B2E",
        "secondary":  "#E8E4DD",
        "light_bg":   "#F5F3EE",
        "grid":       "#1D1D1D",
        "muted":      "#C0BCB5",
    },
    "logo_path": None,  # Set to path if you have a logo
    "assets_dir": "./assets",
}

# ══════════════════════════════════════════════════
# PARSE COLORS
# ══════════════════════════════════════════════════
def hex_to_rgb(h):
    h = h.lstrip('#')
    return RGBColor(int(h[0:2],16), int(h[2:4],16), int(h[4:6],16))

BK = hex_to_rgb(BRAND_CONFIG["colors"]["primary_bg"])
RD = hex_to_rgb(BRAND_CONFIG["colors"]["accent"])
BG = hex_to_rgb(BRAND_CONFIG["colors"]["secondary"])
OW = hex_to_rgb(BRAND_CONFIG["colors"]["light_bg"])
GD = hex_to_rgb(BRAND_CONFIG["colors"]["grid"])
MU = hex_to_rgb(BRAND_CONFIG["colors"]["muted"])

# ══════════════════════════════════════════════════
# FONTS (cross-platform)
# ══════════════════════════════════════════════════
_sys = platform.system()
FONTS = {
    "headline": "Georgia",
    "label": "Consolas" if _sys == "Windows" else "Menlo" if _sys == "Darwin" else "DejaVu Sans Mono",
    "body": "Calibri" if _sys == "Windows" else "Helvetica Neue" if _sys == "Darwin" else "DejaVu Sans",
}

# ══════════════════════════════════════════════════
# SLIDE DIMENSIONS (16:9)
# ══════════════════════════════════════════════════
SW = Inches(13.333)
SH = Inches(7.5)
A = BRAND_CONFIG["assets_dir"]

prs = Presentation()
prs.slide_width = SW
prs.slide_height = SH

# ══════════════════════════════════════════════════
# HELPER FUNCTIONS
# ══════════════════════════════════════════════════

def _bg(s, c):
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = c

def R(s, l, t, w, h, c):
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, l, t, w, h)
    sh.fill.solid(); sh.fill.fore_color.rgb = c; sh.line.fill.background()
    return sh

def Ci(s, l, t, sz, c):
    sh = s.shapes.add_shape(MSO_SHAPE.OVAL, l, t, sz, sz)
    sh.fill.solid(); sh.fill.fore_color.rgb = c; sh.line.fill.background()
    return sh

def T(s, l, t, w, h, tx, sz=16, c=OW, b=False, a=PP_ALIGN.LEFT, f=None):
    if f is None:
        f = FONTS["body"]
    bx = s.shapes.add_textbox(l, t, w, h)
    bx.text_frame.word_wrap = True
    p = bx.text_frame.paragraphs[0]
    p.text = tx; p.font.size = Pt(sz); p.font.color.rgb = c
    p.font.bold = b; p.font.name = f; p.alignment = a
    return bx

def I(s, name, l, t, w=None, h=None):
    p = os.path.join(A, name)
    if not os.path.exists(p):
        return
    if w and h:
        s.shapes.add_picture(p, l, t, w, h)
    elif w:
        s.shapes.add_picture(p, l, t, width=w)
    elif h:
        s.shapes.add_picture(p, l, t, height=h)

def LN(s, l, t, w):
    R(s, l, t, w, Pt(3), RD)

def GR(s, count=12):
    sp = SW // count
    for i in range(1, count):
        R(s, sp * i, Inches(0), Pt(0.4), SH, GD)

def LB(s, l, t, tx, c=RD):
    T(s, l, t, Inches(5), Inches(0.3), tx, sz=10, c=c, b=True, f=FONTS["label"])

def HD(s, l, t, tx, c=OW, sz=44):
    T(s, l, t, Inches(10), Inches(2), tx, sz=sz, c=c, b=True, f=FONTS["headline"])

def FT(s, n, dk=True):
    lc = RGBColor(0x2A, 0x2A, 0x2A) if dk else MU
    tc = RGBColor(0x44, 0x44, 0x44) if dk else MU
    R(s, Inches(0), Inches(7.1), SW, Pt(1), lc)
    if BRAND_CONFIG["logo_path"] and os.path.exists(BRAND_CONFIG["logo_path"]):
        s.shapes.add_picture(BRAND_CONFIG["logo_path"], Inches(0.5), Inches(7.15), height=Inches(0.22))
    T(s, Inches(12), Inches(7.12), Inches(1), Inches(0.3),
      str(n), sz=9, c=tc, f=FONTS["label"], a=PP_ALIGN.RIGHT)


# ══════════════════════════════════════════════════
# SLIDE TYPE FUNCTIONS
# ══════════════════════════════════════════════════

def slide_cover(title_line1, title_line2, subtitle, tag, hero_img=None):
    """Dark cover with asymmetric red ring accent."""
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _bg(s, BK); GR(s)
    Ci(s, Inches(9.5), Inches(-2.5), Inches(5.5), RD)
    Ci(s, Inches(10), Inches(-2), Inches(4.5), BK)
    R(s, Inches(0.8), Inches(5.5), Inches(2.5), Pt(2), BG)
    LB(s, Inches(0.8), Inches(1), "PRESENTATION")
    T(s, Inches(0.8), Inches(1.5), Inches(8), Inches(1.2),
      title_line1, sz=60, c=OW, b=True, f=FONTS["headline"])
    T(s, Inches(0.8), Inches(2.7), Inches(8), Inches(1.2),
      title_line2, sz=76, c=RD, b=True, f=FONTS["headline"])
    T(s, Inches(0.8), Inches(4.2), Inches(6), Inches(0.8),
      subtitle, sz=18, c=BG, f=FONTS["body"])
    R(s, Inches(0.8), Inches(5.1), Inches(1.5), Inches(0.32), RD)
    T(s, Inches(0.85), Inches(5.1), Inches(1.4), Inches(0.32),
      tag, sz=10, c=OW, b=True, f=FONTS["label"])
    if hero_img:
        I(s, hero_img, Inches(7), Inches(3.8), w=Inches(6))
    return s

def slide_stats(label, stats_data):
    """Light bg with asymmetric stat cards. stats_data: [(num, desc), ...]"""
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _bg(s, OW); R(s, Inches(0), Inches(0), SW, Pt(4), RD)
    LB(s, Inches(0.8), Inches(0.5), label)
    # Large card left
    if len(stats_data) > 0:
        R(s, Inches(0.5), Inches(1.5), Inches(5.5), Inches(5.2), BK)
        T(s, Inches(1), Inches(1.8), Inches(4.5), Inches(2),
          stats_data[0][0], sz=72, c=RD, b=True, f=FONTS["headline"])
        T(s, Inches(1), Inches(3.8), Inches(4.5), Inches(2),
          stats_data[0][1], sz=15, c=BG, f=FONTS["body"])
    # Stacked right
    for i, (num, desc) in enumerate(stats_data[1:]):
        y = Inches(1.5 + i * 2.1)
        R(s, Inches(6.5), y, Inches(6.3), Inches(1.7), BK)
        T(s, Inches(7), y + Inches(0.2), Inches(2), Inches(1),
          num, sz=40, c=RD, b=True, f=FONTS["headline"])
        T(s, Inches(9.2), y + Inches(0.3), Inches(3.3), Inches(1),
          desc, sz=13, c=BG, f=FONTS["body"])
    FT(s, 0, dk=False)
    return s

def slide_timeline(label, headline, events):
    """Dark timeline. events: [(year, name, desc, is_highlight), ...]"""
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _bg(s, BK); GR(s)
    LB(s, Inches(0.8), Inches(0.5), label)
    HD(s, Inches(0.8), Inches(1), headline)
    R(s, Inches(1), Inches(4.1), Inches(11), Pt(2), BG)
    for i, (yr, nm, desc, hl) in enumerate(events):
        x = Inches(1 + i * (11 / len(events)))
        dc = RD if hl else BG
        Ci(s, x + Inches(0.5), Inches(3.85), Inches(0.5), dc)
        T(s, x, Inches(3.1), Inches(1.5), Inches(0.4),
          yr, sz=11, c=MU, b=True, f=FONTS["label"], a=PP_ALIGN.CENTER)
        T(s, x - Inches(0.2), Inches(4.6), Inches(2), Inches(0.6),
          nm, sz=17, c=RD if hl else OW, b=True, f=FONTS["headline"], a=PP_ALIGN.CENTER)
        T(s, x - Inches(0.2), Inches(5.3), Inches(2), Inches(0.8),
          desc, sz=11, c=BG, f=FONTS["body"], a=PP_ALIGN.CENTER)
    FT(s, 0)
    return s

def slide_split(label, headline, body_text, image_name, extra_text=None):
    """Dark split: text left, image right."""
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _bg(s, BK); GR(s)
    I(s, image_name, Inches(6.2), Inches(0.5), w=Inches(6.8))
    LB(s, Inches(0.8), Inches(0.5), label)
    LN(s, Inches(0.8), Inches(1), Inches(1.5))
    HD(s, Inches(0.8), Inches(1.3), headline, sz=38)
    T(s, Inches(0.8), Inches(3.2), Inches(5), Inches(2),
      body_text, sz=16, c=BG, f=FONTS["body"])
    if extra_text:
        T(s, Inches(0.8), Inches(4.8), Inches(5), Inches(2),
          extra_text, sz=14, c=OW, f=FONTS["body"])
    FT(s, 0)
    return s

def slide_quote(quote_text, attribution=None):
    """Dark editorial quote."""
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _bg(s, BK); GR(s)
    T(s, Inches(0.3), Inches(0.2), Inches(3), Inches(3),
      "\u201C", sz=220, c=RD, b=True, f=FONTS["headline"])
    T(s, Inches(1.5), Inches(2.2), Inches(10), Inches(2),
      quote_text, sz=34, c=OW, b=True, f=FONTS["headline"])
    LN(s, Inches(1.5), Inches(4.3), Inches(2.5))
    if attribution:
        T(s, Inches(1.5), Inches(4.7), Inches(9), Inches(1),
          attribution, sz=15, c=BG, f=FONTS["body"])
    FT(s, 0)
    return s

def slide_full_bleed(label, headline, body_text, image_name, accent_text=None):
    """Full-bleed hero image with dark overlay left."""
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _bg(s, BK)
    I(s, image_name, Inches(0), Inches(0), w=SW, h=SH)
    R(s, Inches(0), Inches(0), Inches(7), SH, BK)
    LB(s, Inches(0.8), Inches(0.8), label)
    LN(s, Inches(0.8), Inches(1.3), Inches(1.5))
    HD(s, Inches(0.8), Inches(1.6), headline, sz=50)
    T(s, Inches(0.8), Inches(3.8), Inches(5), Inches(1.5),
      body_text, sz=16, c=BG, f=FONTS["body"])
    if accent_text:
        T(s, Inches(0.8), Inches(5.2), Inches(5), Inches(1.5),
          accent_text, sz=16, c=RD, b=True, f=FONTS["body"])
    FT(s, 0)
    return s

def slide_red_accent(label, headline, body_text, items, icon_name=None):
    """Red bg left + light panel right with items."""
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _bg(s, RD)
    R(s, Inches(5.5), Inches(0), Inches(7.833), SH, OW)
    LB(s, Inches(0.8), Inches(0.5), label, c=OW)
    T(s, Inches(0.8), Inches(1.5), Inches(4.2), Inches(2),
      headline, sz=42, c=OW, b=True, f=FONTS["headline"])
    T(s, Inches(0.8), Inches(3.5), Inches(4), Inches(1),
      body_text, sz=15, c=OW, f=FONTS["body"])
    for i, item in enumerate(items):
        y = Inches(1.2 + i * 1.05)
        T(s, Inches(6.2), y, Inches(5.5), Inches(0.5),
          f"\u2192  {item}", sz=16, c=BK, f=FONTS["body"])
        if i < len(items) - 1:
            R(s, Inches(6.2), y + Inches(0.55), Inches(5), Pt(0.5), MU)
    if icon_name:
        I(s, icon_name, Inches(8.5), Inches(5.5), w=Inches(3.5))
    return s

def slide_checklist(label, headline, items):
    """Light bg checklist."""
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _bg(s, OW); R(s, Inches(0), Inches(0), SW, Pt(4), RD)
    LB(s, Inches(0.8), Inches(0.4), label)
    HD(s, Inches(0.8), Inches(0.8), headline, c=BK, sz=38)
    for i, item in enumerate(items):
        y = Inches(2.2 + i * 0.78)
        R(s, Inches(1), y + Inches(0.07), Inches(0.28), Inches(0.28), RD)
        T(s, Inches(1), y + Inches(0.02), Inches(0.3), Inches(0.35),
          "\u2713", sz=12, c=OW, b=True, f=FONTS["body"], a=PP_ALIGN.CENTER)
        T(s, Inches(1.6), y, Inches(10), Inches(0.5),
          item, sz=15, c=BK, f=FONTS["body"])
    FT(s, 0, dk=False)
    return s

def slide_key_numbers(label, stats):
    """Dark bg with 3 big stats. stats: [(num, label, desc), ...]"""
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _bg(s, BK); GR(s)
    LB(s, Inches(0.8), Inches(0.5), label)
    w = 12 / len(stats)
    for i, (num, lbl, desc) in enumerate(stats):
        x = Inches(0.5 + i * (w + 0.2))
        T(s, x, Inches(1.2), Inches(w), Inches(2.5),
          num, sz=110, c=RD, b=True, f=FONTS["headline"], a=PP_ALIGN.CENTER)
        T(s, x, Inches(3.6), Inches(w), Inches(0.8),
          lbl, sz=17, c=OW, b=True, f=FONTS["headline"], a=PP_ALIGN.CENTER)
        LN(s, x + Inches(w/2 - 0.5), Inches(4.5), Inches(1))
        T(s, x, Inches(4.8), Inches(w), Inches(1.2),
          desc, sz=12, c=BG, f=FONTS["body"], a=PP_ALIGN.CENTER)
    FT(s, 0)
    return s

def slide_cta(headline, subtitle, btn1_text, btn2_text=None):
    """Dark CTA with red ring accent."""
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _bg(s, BK); GR(s)
    Ci(s, Inches(-2), Inches(4), Inches(6), RD)
    Ci(s, Inches(-1.5), Inches(4.5), Inches(5), BK)
    T(s, Inches(2), Inches(1.8), Inches(9.3), Inches(1.5),
      headline, sz=54, c=OW, b=True, f=FONTS["headline"], a=PP_ALIGN.CENTER)
    LN(s, Inches(5.5), Inches(3.4), Inches(2.3))
    T(s, Inches(2), Inches(3.8), Inches(9.3), Inches(0.6),
      subtitle, sz=18, c=BG, f=FONTS["body"], a=PP_ALIGN.CENTER)
    R(s, Inches(3.8), Inches(4.8), Inches(2.5), Inches(0.6), RD)
    T(s, Inches(3.8), Inches(4.82), Inches(2.5), Inches(0.55),
      f"{btn1_text} \u2192", sz=14, c=OW, b=True, f=FONTS["body"], a=PP_ALIGN.CENTER)
    if btn2_text:
        R(s, Inches(7), Inches(4.8), Inches(2.5), Inches(0.6), OW)
        T(s, Inches(7), Inches(4.82), Inches(2.5), Inches(0.55),
          f"{btn2_text} \u2192", sz=14, c=BK, b=True, f=FONTS["body"], a=PP_ALIGN.CENTER)
    if BRAND_CONFIG["logo_path"] and os.path.exists(BRAND_CONFIG["logo_path"]):
        s.shapes.add_picture(BRAND_CONFIG["logo_path"], Inches(5.5), Inches(5.8), height=Inches(0.4))
    T(s, Inches(0), Inches(6.5), SW, Inches(0.3),
      BRAND_CONFIG["website"], sz=10, c=MU, f=FONTS["label"], a=PP_ALIGN.CENTER)
    return s

def slide_thank_you():
    """Minimal close."""
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _bg(s, BK); GR(s)
    Ci(s, Inches(9), Inches(3), Inches(5.5), BG)
    Ci(s, Inches(9.4), Inches(3.4), Inches(4.7), BK)
    T(s, Inches(0.8), Inches(2.2), Inches(7), Inches(1.5),
      "Thank You.", sz=62, c=OW, b=True, f=FONTS["headline"])
    LN(s, Inches(0.8), Inches(3.8), Inches(1.8))
    T(s, Inches(0.8), Inches(4.2), Inches(5), Inches(0.5),
      BRAND_CONFIG["name"], sz=22, c=RD, b=True, f=FONTS["headline"])
    T(s, Inches(0.8), Inches(4.8), Inches(5), Inches(1),
      f"{BRAND_CONFIG['tagline']}\n{BRAND_CONFIG['website']}", sz=13, c=BG, f=FONTS["body"])
    if BRAND_CONFIG["logo_path"] and os.path.exists(BRAND_CONFIG["logo_path"]):
        s.shapes.add_picture(BRAND_CONFIG["logo_path"], Inches(0.8), Inches(5.8), height=Inches(0.45))
    return s


# ══════════════════════════════════════════════════
# BUILD — Customize the slides below for your presentation
# ══════════════════════════════════════════════════

if __name__ == "__main__":
    # Example: slide_cover("Title Line 1", "Line 2", "Subtitle", "TAG", "hero.png")
    # Example: slide_stats("LABEL", [("72%", "description"), ("3x", "desc2")])
    # ...add your slides here...

    # Save
    out = "output_presentation.pptx"
    prs.save(out)
    print(f"Saved: {out} ({len(prs.slides)} slides)")
