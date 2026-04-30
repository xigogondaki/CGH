#!/usr/bin/env python3
"""
Pitch deck template — v2.
Font: Inter  (install free: fonts.google.com/specimen/Inter)
3 slides covering the key layout patterns.
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# ── Palette ───────────────────────────────────────────────────────────────────
C_BLACK = RGBColor(0x1A, 0x1A, 0x1A)
C_GREEN = RGBColor(0x00, 0x7A, 0x33)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C_LGRAY = RGBColor(0xF0, 0xF0, 0xF0)
C_MGRAY = RGBColor(0x8C, 0x8C, 0x8C)
C_DGRAY = RGBColor(0x4A, 0x4A, 0x4A)
C_RULE  = RGBColor(0xD0, 0xD0, 0xD0)   # rules on white slides
C_DRULE = RGBColor(0x38, 0x38, 0x38)   # rules on dark slides

FONT = "Inter"
W    = Inches(13.333)
H    = Inches(7.5)
ML   = Inches(0.55)
MRE  = W - Inches(0.55)
CW   = MRE - ML

prs = Presentation()
prs.slide_width  = W
prs.slide_height = H
BLANK = prs.slide_layouts[6]


# ── Primitives ────────────────────────────────────────────────────────────────

def rect(slide, x, y, w, h, fill=None, lc=None, lw=Pt(0.5)):
    s = slide.shapes.add_shape(1, x, y, w, h)
    if fill: s.fill.solid(); s.fill.fore_color.rgb = fill
    else:    s.fill.background()
    if lc:   s.line.color.rgb = lc; s.line.width = lw
    else:    s.line.fill.background()
    return s


def tb(slide, x, y, w, h, text="", sz=12, bold=False, italic=False,
       color=None, align=PP_ALIGN.LEFT):
    if color is None: color = C_BLACK
    tf = slide.shapes.add_textbox(x, y, w, h).text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = align
    r = p.add_run()
    r.text = text; r.font.name = FONT; r.font.size = Pt(sz)
    r.font.bold = bold; r.font.italic = italic; r.font.color.rgb = color
    return tf


def mixed(slide, x, y, w, h, parts, sz=14, align=PP_ALIGN.LEFT):
    """Single paragraph with multiple colored runs. parts = [(text, color, bold), ...]"""
    tf = slide.shapes.add_textbox(x, y, w, h).text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = align
    for text, color, bold in parts:
        r = p.add_run()
        r.text = text; r.font.name = FONT; r.font.size = Pt(sz)
        r.font.bold = bold; r.font.color.rgb = color
    return tf


def hrule(slide, y, dark=False, x0=None, x1=None):
    c = C_DRULE if dark else C_RULE
    rect(slide, x0 or ML, y, (x1 or MRE) - (x0 or ML), Pt(0.75), fill=c)


def vrule(slide, x, y0, y1, dark=False):
    c = C_DRULE if dark else C_RULE
    rect(slide, x, y0, Pt(0.75), y1 - y0, fill=c)


def pgnum(slide, n, dark=False):
    c = RGBColor(0x55, 0x55, 0x55) if dark else C_MGRAY
    tb(slide, MRE - Inches(0.45), H - Inches(0.38), Inches(0.4), Inches(0.28),
       str(n), sz=9, color=c, align=PP_ALIGN.RIGHT)


def header(slide, section, dark=False, mark="", company="[Company]"):
    """[■ mark] → Section Name          ©2025 [Company]   then a rule."""
    tc = C_WHITE if dark else C_BLACK

    sq = rect(slide, ML, Inches(0.22), Inches(0.26), Inches(0.26),
              fill=C_BLACK if not dark else RGBColor(0x33,0x33,0x33))
    p  = sq.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r  = p.add_run(); r.text = mark or "  "
    r.font.name = FONT; r.font.size = Pt(7); r.font.bold = True
    r.font.color.rgb = C_WHITE

    ax = ML + Inches(0.31)
    tb(slide, ax, Inches(0.215), Inches(0.3), Inches(0.27), "→", sz=9, color=tc)
    tb(slide, ax + Inches(0.28), Inches(0.215), Inches(7), Inches(0.27),
       section, sz=9, color=tc)
    tb(slide, MRE - Inches(2.5), Inches(0.215), Inches(2.5), Inches(0.27),
       f"©2025 {company}", sz=7, color=C_MGRAY, align=PP_ALIGN.RIGHT)

    hrule(slide, Inches(0.595), dark=dark)


def title_sandwich(slide, title_text, dark=False):
    """Title text sitting between the header rule and a second rule below."""
    tc = C_WHITE if dark else C_BLACK
    tb(slide, ML, Inches(0.665), CW, Inches(0.5), title_text, sz=21, color=tc)
    hrule(slide, Inches(1.12), dark=dark)
    return Inches(1.22)   # y where content begins


# ── SLIDE 1: Cover ────────────────────────────────────────────────────────────

sl = prs.slides.add_slide(BLANK)
rect(sl, 0, 0, W, H, fill=C_BLACK)
rect(sl, 0, 0, Inches(0.06), H, fill=C_GREEN)   # left accent bar

tb(sl, Inches(0.85), Inches(2.0), Inches(11.0), Inches(1.25),
   "[Company Name]", sz=60, bold=True, color=C_WHITE)

rect(sl, Inches(0.85), Inches(3.28), Inches(1.5), Pt(2), fill=C_GREEN)

tb(sl, Inches(0.85), Inches(3.46), Inches(10.2), Inches(0.58),
   "[One-line description of what you do and for whom]",
   sz=19, color=RGBColor(0xA0, 0xA0, 0xA0))

tb(sl, Inches(0.85), Inches(4.3), Inches(6), Inches(0.38),
   "[Series A  ·  Month Year]", sz=13, color=C_MGRAY)

tb(sl, Inches(0.85), H - Inches(0.46), Inches(9), Inches(0.3),
   "Confidential – Not for Distribution",
   sz=8, italic=True, color=C_DGRAY)

pgnum(sl, 1, dark=True)


# ── SLIDE 2: Content — two-column stat layout ─────────────────────────────────
# Mirrors the "Introduction" slide in the reference: context text + image top,
# two large-number callouts bottom, separated by a vertical rule.

sl = prs.slides.add_slide(BLANK)
header(sl, "[Section Name]", company="[Company]")
cy = title_sandwich(sl, "[Slide title — one clear sentence stating what this slide argues]")

# Upper half: text left / image placeholder right
text_w  = Inches(5.4)
img_x   = ML + text_w + Inches(0.4)
img_w   = MRE - img_x

# context text block
mixed(sl, ML, cy, text_w, Inches(1.9),
      parts=[
          ("Traditionally achieved through ", C_BLACK, False),
          ("[status quo approach]", C_GREEN, True),
          (" — a process where [describe the old way and its limitations].", C_BLACK, False),
      ], sz=13)

# image placeholder
img = rect(sl, img_x, cy, img_w, Inches(2.15), fill=C_LGRAY)
p   = img.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
r   = p.add_run(); r.text = "[ Image / Screenshot ]"
r.font.name = FONT; r.font.size = Pt(11); r.font.color.rgb = C_RULE

# divider before stat callouts
stat_y = cy + Inches(2.3)
hrule(sl, stat_y)

half = W / 2
for i, (label, big_num, note) in enumerate([
    ("[Cost Label]",     "[~$X / unit]",   "→  [One sentence on why this cost matters]"),
    ("[Time Label]",     "[>X weeks]",     "→  [One sentence on why this delay matters]"),
]):
    x = ML if i == 0 else half + Inches(0.25)
    w = half - ML - Inches(0.35)

    hrule(sl, stat_y + Inches(0.08),  x0=x, x1=x + w)
    tb(sl, x, stat_y + Inches(0.16), w, Inches(0.36),
       label, sz=10, bold=True, color=C_BLACK)
    tb(sl, x, stat_y + Inches(0.55), w, Inches(1.15),
       big_num, sz=52, bold=True, color=C_BLACK)
    tb(sl, x, stat_y + Inches(1.75), w, Inches(0.8),
       note, sz=10, color=C_MGRAY)
    hrule(sl, stat_y + Inches(2.58), x0=x, x1=x + w)

vrule(sl, half, stat_y, stat_y + Inches(2.65))

pgnum(sl, 2)


# ── SLIDE 3: Dark statement slide ────────────────────────────────────────────
# Full-bleed dark, large centred statement with green accent inline.
# Use for Problem, Vision, or any high-impact moment.

sl = prs.slides.add_slide(BLANK)
rect(sl, 0, 0, W, H, fill=C_BLACK)
header(sl, "[Section Name]", dark=True, company="[Company]")

mixed(sl, Inches(1.4), Inches(2.2), Inches(10.5), Inches(4.0),
      parts=[
          ("There are no ", C_WHITE, False),
          ("[affordable, scalable tools]", C_GREEN, True),
          (" to ", C_WHITE, False),
          ("[describe the core problem]", C_WHITE, False),
          (" with high quality.", C_WHITE, False),
      ], sz=42, align=PP_ALIGN.LEFT)

pgnum(sl, 3, dark=True)


# ── Save ─────────────────────────────────────────────────────────────────────
out = "/home/user/CGH/pitch_deck_template.pptx"
prs.save(out)
print(f"Saved → {out}")
