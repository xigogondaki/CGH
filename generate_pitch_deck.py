#!/usr/bin/env python3
"""
Pitch deck template generator.
Design adapted from ElevenLabs 2022 pitch deck (slide structure, header style, typography).
Palette: Black (#1A1A1A), Green (#007A33), Red (#D9100E — sparingly), Light Gray (#F2F2F2).
Font: Calibri (close match to the geometric sans-serif in the reference deck).
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# ─── Palette ──────────────────────────────────────────────────────────────────
C_BLACK  = RGBColor(0x1A, 0x1A, 0x1A)
C_GREEN  = RGBColor(0x00, 0x7A, 0x33)
C_RED    = RGBColor(0xD9, 0x10, 0x0E)
C_WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
C_LGRAY  = RGBColor(0xF2, 0xF2, 0xF2)
C_MGRAY  = RGBColor(0x8C, 0x8C, 0x8C)
C_DGRAY  = RGBColor(0x44, 0x44, 0x44)
C_RULE   = RGBColor(0xCC, 0xCC, 0xCC)

FONT = "Calibri"
W    = Inches(13.333)
H    = Inches(7.5)
ML   = Inches(0.45)
MRE  = W - Inches(0.45)   # right edge
CW   = MRE - ML           # content width

# Header geometry (consistent across all slides)
HY = Inches(0.22)
HH = Inches(0.27)
RY = Inches(0.60)

prs = Presentation()
prs.slide_width  = W
prs.slide_height = H
BLANK = prs.slide_layouts[6]


# ─── Primitive helpers ────────────────────────────────────────────────────────

def rect(slide, x, y, w, h, fill=None, lc=None, lw=Pt(0.75)):
    s = slide.shapes.add_shape(1, x, y, w, h)   # 1 = msoShapeRectangle
    if fill: s.fill.solid(); s.fill.fore_color.rgb = fill
    else:    s.fill.background()
    if lc:   s.line.color.rgb = lc; s.line.width = lw
    else:    s.line.fill.background()
    return s


def oval(slide, x, y, w, h, fill=None, lc=None, lw=Pt(1.5)):
    s = slide.shapes.add_shape(9, x, y, w, h)   # 9 = msoShapeOval
    if fill: s.fill.solid(); s.fill.fore_color.rgb = fill
    else:    s.fill.background()
    if lc:   s.line.color.rgb = lc; s.line.width = lw
    else:    s.line.fill.background()
    return s


def tb(slide, x, y, w, h, text="", sz=12, bold=False, italic=False,
       color=None, align=PP_ALIGN.LEFT):
    """Single-run textbox."""
    if color is None: color = C_BLACK
    txf = slide.shapes.add_textbox(x, y, w, h).text_frame
    txf.word_wrap = True
    p = txf.paragraphs[0]; p.alignment = align
    r = p.add_run()
    r.text = text; r.font.name = FONT; r.font.size = Pt(sz)
    r.font.bold = bold; r.font.italic = italic; r.font.color.rgb = color
    return txf


def hrule(slide, y, dark=False, x0=None, x1=None):
    if x0 is None: x0 = ML
    if x1 is None: x1 = MRE
    c = C_DGRAY if dark else C_RULE
    rect(slide, x0, y, x1 - x0, Pt(1), fill=c)


def vrule(slide, x, y0, y1, dark=False):
    c = C_DGRAY if dark else C_RULE
    rect(slide, x, y0, Pt(1), y1 - y0, fill=c)


def multirun(slide, x, y, w, h, paragraphs, sz=12, align=PP_ALIGN.LEFT):
    """
    paragraphs: list of paragraphs, each a list of (text, color, bold) tuples.
    Single paragraph: pass [ [(text, color, bold), ...] ]
    """
    txf = slide.shapes.add_textbox(x, y, w, h).text_frame
    txf.word_wrap = True
    for i, runs in enumerate(paragraphs):
        p = txf.paragraphs[0] if i == 0 else txf.add_paragraph()
        p.alignment = align
        for text, color, bold in runs:
            r = p.add_run()
            r.text = text; r.font.name = FONT; r.font.size = Pt(sz)
            r.font.bold = bold; r.font.color.rgb = color
    return txf


def slide_header(slide, section, num, dark=False, company="[Company]"):
    """Standard header: [N] → Section Name    ©Year Company    ────────────"""
    tc   = C_WHITE if dark else C_BLACK
    sq_f = C_GREEN if not dark else C_WHITE
    sq_t = C_WHITE if not dark else C_BLACK

    sq = rect(slide, ML, HY, HH, HH, fill=sq_f)
    p  = sq.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r  = p.add_run(); r.text = str(num)
    r.font.name = FONT; r.font.size = Pt(8); r.font.bold = True
    r.font.color.rgb = sq_t

    ax = ML + HH + Inches(0.09)
    tb(slide, ax, HY, Inches(0.28), HH, "→", sz=10, color=tc)
    tb(slide, ax + Inches(0.28), HY, Inches(7), HH, section, sz=10, color=tc)
    tb(slide, MRE - Inches(2.9), HY, Inches(2.9), HH,
       f"©2025 {company}", sz=7, color=C_MGRAY, align=PP_ALIGN.RIGHT)
    hrule(slide, RY, dark=dark)


# ─── SLIDE 1: Cover ──────────────────────────────────────────────────────────

def mk_cover():
    sl = prs.slides.add_slide(BLANK)
    rect(sl, 0, 0, W, H, fill=C_BLACK)
    rect(sl, 0, 0, Inches(0.11), H, fill=C_GREEN)   # left green accent bar

    tb(sl, Inches(1.2), Inches(1.75), Inches(10.8), Inches(1.35),
       "[Company Name]", sz=58, bold=True, color=C_WHITE)

    rect(sl, Inches(1.2), Inches(3.25), Inches(1.5), Pt(4), fill=C_GREEN)

    tb(sl, Inches(1.2), Inches(3.45), Inches(10.2), Inches(0.65),
       "[One-sentence description of what you do and who you serve]",
       sz=20, color=RGBColor(0xBB, 0xBB, 0xBB))

    tb(sl, Inches(1.2), Inches(4.35), Inches(6), Inches(0.4),
       "[Series A  ·  Month Year]", sz=13, color=C_MGRAY)

    tb(sl, Inches(1.2), H - Inches(0.52), Inches(9), Inches(0.35),
       "Confidential – Not for Distribution",
       sz=8, italic=True, color=RGBColor(0x55, 0x55, 0x55))


# ─── SLIDE 2: Agenda ─────────────────────────────────────────────────────────

def mk_agenda():
    sl = prs.slides.add_slide(BLANK)
    slide_header(sl, "Agenda", 2)
    tb(sl, ML, Inches(0.78), CW, Inches(0.5), "What We'll Cover",
       sz=26, bold=True, color=C_BLACK)

    items = [
        ("01", "Problem"),
        ("02", "Solution"),
        ("03", "Market Opportunity"),
        ("04", "Business Model"),
        ("05", "Traction"),
        ("06", "Team"),
        ("07", "Financials"),
        ("08", "The Ask"),
    ]
    y  = Inches(1.62)
    dy = Inches(0.58)
    for n, label in items:
        rect(sl, ML, y + Inches(0.06), Inches(0.22), Inches(0.22), fill=C_GREEN)
        tb(sl, ML + Inches(0.34), y, Inches(0.55), Inches(0.34), n,
           sz=11, bold=True, color=C_GREEN)
        tb(sl, ML + Inches(0.90), y, Inches(9), Inches(0.34), label, sz=14, color=C_BLACK)
        hrule(sl, y + Inches(0.42))
        y += dy


# ─── SLIDE 3: Problem Statement (dark) ───────────────────────────────────────

def mk_problem():
    sl = prs.slides.add_slide(BLANK)
    rect(sl, 0, 0, W, H, fill=C_BLACK)
    slide_header(sl, "Problem", 3, dark=True)

    multirun(sl, Inches(1.5), Inches(1.85), Inches(10.3), Inches(4.5),
             paragraphs=[
                 [("There are no ", C_WHITE, False),
                  ("affordable, scalable tools", C_GREEN, True)],
                 [("to [describe the core problem]", C_WHITE, False)],
                 [("with ", C_WHITE, False), ("high quality.", C_GREEN, True)],
             ],
             sz=40, align=PP_ALIGN.LEFT)


# ─── SLIDE 4: Solution — 3-column ────────────────────────────────────────────

def mk_solution():
    sl = prs.slides.add_slide(BLANK)
    slide_header(sl, "Solution", 4)

    multirun(sl, ML, Inches(0.80), CW, Inches(0.55),
             paragraphs=[[
                 ("[Your product] is ", C_BLACK, True),
                 ("[key differentiator] ", C_GREEN, True),
                 ("as a [delivery model]", C_BLACK, True),
             ]],
             sz=22, align=PP_ALIGN.CENTER)

    cols = [
        ("[Benefit 1]", "[Key Feature]",
         "[Describe the first core benefit of your product and why it matters to customers. Two to three sentences.]"),
        ("[Benefit 2]", "[Key Feature]",
         "[Describe the second core benefit of your product and why it matters to customers. Two to three sentences.]"),
        ("[Benefit 3]", "[Key Feature]",
         "[Describe the third core benefit of your product and why it matters to customers. Two to three sentences.]"),
    ]
    cw  = Inches(3.65)
    gap = Inches(0.52)
    tw  = len(cols) * cw + (len(cols) - 1) * gap
    x0  = (W - tw) / 2

    for i, (title, feature, body) in enumerate(cols):
        x  = x0 + i * (cw + gap)
        cy = Inches(1.65)
        rect(sl, x, cy, cw, Pt(3), fill=C_GREEN)
        tb(sl, x, cy + Inches(0.08), cw, Inches(0.5),
           title, sz=17, bold=True, color=C_BLACK, align=PP_ALIGN.CENTER)
        tb(sl, x, cy + Inches(0.63), cw, Inches(0.38),
           feature, sz=11, bold=True, color=C_GREEN, align=PP_ALIGN.CENTER)
        tb(sl, x + Inches(0.12), cy + Inches(1.1), cw - Inches(0.24), Inches(2.9),
           body, sz=11, color=C_MGRAY, align=PP_ALIGN.CENTER)


# ─── SLIDE 5: Traction — 2-column metrics (like the "Introduction" slide) ────

def mk_traction():
    sl = prs.slides.add_slide(BLANK)
    slide_header(sl, "Traction", 5)

    tb(sl, ML, Inches(0.78), CW, Inches(0.5),
       "[Compelling headline showing momentum or early validation]",
       sz=22, color=C_BLACK)
    hrule(sl, Inches(1.40))

    # Upper area: context text left + image placeholder right
    lw = Inches(5.5)
    multirun(sl, ML, Inches(1.55), lw, Inches(1.75),
             paragraphs=[
                 [("Traditionally achieved through\n", C_BLACK, False)],
                 [("[approach] ", C_BLACK, False),
                  ("— a [description of the status quo process]:", C_BLACK, False)],
             ],
             sz=14)

    img = rect(sl, ML + lw + Inches(0.5), Inches(1.52), Inches(5.2), Inches(2.45),
               fill=C_LGRAY, lc=C_RULE, lw=Pt(1))
    p = img.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = "[ Image / Screenshot ]"
    r.font.name = FONT; r.font.size = Pt(11); r.font.color.rgb = C_MGRAY

    # Bottom: 2 big-number metrics
    hrule(sl, Inches(4.08))
    metric_data = [
        ("[Metric Label 1]", "[~$X/unit]",
         "→  [Brief explanation of what this number means]"),
        ("[Metric Label 2]", "[>X weeks]",
         "→  [Brief explanation of what this number means]"),
    ]
    half = W / 2
    for i, (label, big, sub) in enumerate(metric_data):
        x = ML if i == 0 else half + Inches(0.25)
        w = half - ML - Inches(0.4)
        hrule(sl, Inches(4.16), x0=x, x1=x + w)
        tb(sl, x, Inches(4.24), w, Inches(0.38), label, sz=11, bold=True, color=C_BLACK)
        tb(sl, x, Inches(4.66), w, Inches(1.1), big, sz=46, bold=True, color=C_BLACK)
        tb(sl, x, Inches(5.82), w, Inches(1.0), sub, sz=10, color=C_MGRAY)
        hrule(sl, Inches(7.0), x0=x, x1=x + w)
    vrule(sl, half, Inches(4.08), Inches(7.05))


# ─── SLIDE 6: Market Opportunity — 3 circles ─────────────────────────────────

def mk_market():
    sl = prs.slides.add_slide(BLANK)
    slide_header(sl, "Market Opportunity", 6)

    tb(sl, ML, Inches(0.78), CW, Inches(0.5),
       "A large and rapidly expanding addressable market", sz=22, color=C_BLACK)
    hrule(sl, Inches(1.38))

    circles = [
        (Inches(2.3), Inches(2.6),  "$[X]B", "[Serviceable Addressable\nMarket (SAM)]", 16),
        (Inches(3.1), Inches(6.35), "$[X]B", "[Total Addressable\nMarket (TAM)]",       20),
        (Inches(3.9), Inches(10.3), "$[X]B", "[Total Market /\nFull Vision]",            26),
    ]
    baseline = Inches(5.9)
    for d, cx, val, label, fsz in circles:
        x = cx - d / 2
        y = baseline - d
        s = oval(sl, x, y, d, d, lc=C_BLACK, lw=Pt(1.5))
        p = s.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = val
        r.font.name = FONT; r.font.size = Pt(fsz)
        r.font.bold = True; r.font.color.rgb = C_BLACK
        tb(sl, x - Inches(0.25), baseline + Inches(0.15), d + Inches(0.5), Inches(0.75),
           label, sz=9, color=C_MGRAY, align=PP_ALIGN.CENTER)


# ─── SLIDE 7: Business Model ─────────────────────────────────────────────────

def mk_biz_model():
    sl = prs.slides.add_slide(BLANK)
    slide_header(sl, "Business Model", 7)

    tb(sl, ML, Inches(0.78), CW, Inches(0.5), "How we make money", sz=22, color=C_BLACK)
    hrule(sl, Inches(1.38))

    streams = [
        ("[Revenue Stream 1]", "[e.g. SaaS Subscription]",
         "[Who pays, how much, how often. Include any relevant tier or pricing logic.]"),
        ("[Revenue Stream 2]", "[e.g. Usage-Based]",
         "[Who pays, how much, how often. Include any relevant tier or pricing logic.]"),
        ("[Revenue Stream 3]", "[e.g. Enterprise License]",
         "[Who pays, how much, how often. Include any relevant tier or pricing logic.]"),
    ]
    cw  = Inches(3.75)
    gap = Inches(0.47)
    tw  = len(streams) * cw + (len(streams) - 1) * gap
    x0  = (W - tw) / 2
    cy  = Inches(1.62)
    ch  = Inches(2.5)

    for i, (title, model, desc) in enumerate(streams):
        x = x0 + i * (cw + gap)
        rect(sl, x, cy, cw, ch, fill=C_LGRAY)
        rect(sl, x, cy, Pt(4), ch, fill=C_GREEN)
        tb(sl, x + Inches(0.2), cy + Inches(0.15), cw - Inches(0.28), Inches(0.45),
           title, sz=14, bold=True, color=C_BLACK)
        tb(sl, x + Inches(0.2), cy + Inches(0.65), cw - Inches(0.28), Inches(0.38),
           model, sz=11, bold=True, color=C_GREEN)
        tb(sl, x + Inches(0.2), cy + Inches(1.1), cw - Inches(0.28), Inches(1.2),
           desc, sz=11, color=C_DGRAY)

    hrule(sl, Inches(4.35))
    tb(sl, ML, Inches(4.48), CW, Inches(0.38), "Key Metrics",
       sz=13, bold=True, color=C_BLACK)

    kpis = [("[ACV]", "$[X]K"), ("[Gross Margin]", "[X]%"),
            ("[CAC Payback]", "[X] mo"), ("[LTV : CAC]", "[X] : 1")]
    kw = CW / len(kpis)
    for i, (label, val) in enumerate(kpis):
        x = ML + i * kw
        tb(sl, x, Inches(4.92), kw, Inches(0.55), val,
           sz=28, bold=True, color=C_GREEN, align=PP_ALIGN.CENTER)
        tb(sl, x, Inches(5.52), kw, Inches(0.35), label,
           sz=10, color=C_MGRAY, align=PP_ALIGN.CENTER)


# ─── SLIDE 8: Team ───────────────────────────────────────────────────────────

def mk_team():
    sl = prs.slides.add_slide(BLANK)
    slide_header(sl, "Team", 8)

    tb(sl, ML, Inches(0.78), CW, Inches(0.42),
       "[Compelling team headline — e.g. Built and shipped products used by millions]",
       sz=14, color=C_BLACK, align=PP_ALIGN.CENTER)
    hrule(sl, Inches(1.30))

    people = [
        ("[Name 1]", "[CEO / Role]",
         ["[Previously: Company A, Company B]",
          "[Key credential or domain expertise]",
          "[Notable achievement or unique insight]"]),
        ("[Name 2]", "[CTO / Role]",
         ["[Previously: Company A, Company B]",
          "[Key credential or domain expertise]",
          "[Notable achievement or unique insight]"]),
    ]
    pcw = Inches(5.3)
    gap = Inches(0.9)
    tw  = len(people) * pcw + (len(people) - 1) * gap
    x0  = (W - tw) / 2

    for i, (name, role, bullets) in enumerate(people):
        x  = x0 + i * (pcw + gap)
        py = Inches(1.48)

        ph = rect(sl, x + Inches(1.1), py, Inches(1.9), Inches(2.05),
                  fill=C_LGRAY, lc=C_RULE, lw=Pt(1))
        p  = ph.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r  = p.add_run(); r.text = "Photo"
        r.font.name = FONT; r.font.size = Pt(10); r.font.color.rgb = C_MGRAY

        tb(sl, x, py + Inches(2.15), pcw, Inches(0.42),
           name, sz=16, bold=True, color=C_BLACK, align=PP_ALIGN.CENTER)
        tb(sl, x, py + Inches(2.60), pcw, Inches(0.35),
           role, sz=11, bold=True, color=C_GREEN, align=PP_ALIGN.CENTER)
        hrule(sl, py + Inches(3.05), x0=x, x1=x + pcw)

        by = py + Inches(3.18)
        for bullet in bullets:
            tb(sl, x, by, Inches(0.28), Inches(0.34), "→", sz=10, color=C_GREEN)
            tb(sl, x + Inches(0.28), by, pcw - Inches(0.28), Inches(0.34),
               bullet, sz=10, color=C_BLACK)
            by += Inches(0.43)
        hrule(sl, by + Inches(0.08), x0=x, x1=x + pcw)


# ─── SLIDE 9: Financials ─────────────────────────────────────────────────────

def mk_financials():
    sl = prs.slides.add_slide(BLANK)
    slide_header(sl, "Financials", 9)

    tb(sl, ML, Inches(0.78), CW, Inches(0.5), "Path to profitability", sz=22, color=C_BLACK)
    hrule(sl, Inches(1.38))

    chw = Inches(8.2)
    chh = Inches(3.85)
    ch  = rect(sl, ML, Inches(1.55), chw, chh, fill=C_LGRAY, lc=C_RULE, lw=Pt(1))
    p   = ch.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r   = p.add_run(); r.text = "[ Insert Revenue / Forecast Chart ]"
    r.font.name = FONT; r.font.size = Pt(13); r.font.color.rgb = C_MGRAY

    rx = ML + chw + Inches(0.4)
    rw = MRE - rx
    tb(sl, rx, Inches(1.55), rw, Inches(0.38), "Key Assumptions",
       sz=13, bold=True, color=C_BLACK)
    hrule(sl, Inches(2.02), x0=rx, x1=rx + rw)

    assumptions = [
        "[ARR growth: X% YoY]",
        "[Gross margin: X%]",
        "[CAC payback: X months]",
        "[Breakeven: Q[X] 20XX]",
    ]
    ay = Inches(2.13)
    for a in assumptions:
        rect(sl, rx, ay + Inches(0.09), Inches(0.07), Inches(0.07), fill=C_GREEN)
        tb(sl, rx + Inches(0.2), ay, rw - Inches(0.2), Inches(0.38), a, sz=11, color=C_BLACK)
        ay += Inches(0.47)

    hrule(sl, Inches(5.58))
    yrs = ["2024A", "2025E", "2026E", "2027E"]
    revs = ["$[X]M", "$[X]M", "$[X]M", "$[X]M"]
    yw = CW / len(yrs)
    for i, (yr, rv) in enumerate(zip(yrs, revs)):
        x = ML + i * yw
        tb(sl, x, Inches(5.68), yw, Inches(0.35), yr,
           sz=10, bold=True, color=C_MGRAY, align=PP_ALIGN.CENTER)
        tb(sl, x, Inches(6.05), yw, Inches(0.6), rv,
           sz=26, bold=True, color=C_BLACK, align=PP_ALIGN.CENTER)
        tb(sl, x, Inches(6.68), yw, Inches(0.28), "Revenue",
           sz=9, color=C_MGRAY, align=PP_ALIGN.CENTER)


# ─── SLIDE 10: The Ask (dark) ─────────────────────────────────────────────────

def mk_ask():
    sl = prs.slides.add_slide(BLANK)
    rect(sl, 0, 0, W, H, fill=C_BLACK)
    slide_header(sl, "The Ask", 10, dark=True)

    multirun(sl, Inches(1.5), Inches(1.75), Inches(10.5), Inches(1.2),
             paragraphs=[[
                 ("We are raising ", C_WHITE, False),
                 ("[$ Amount]", C_GREEN, True),
             ]],
             sz=48)

    hrule(sl, Inches(3.1), dark=True, x0=Inches(1.5), x1=Inches(7.5))

    tb(sl, Inches(1.5), Inches(3.25), Inches(4.5), Inches(0.4),
       "Use of Funds", sz=13, bold=True, color=C_WHITE)
    uses = [
        "[X]%  [Use 1 — e.g. Product & Engineering]",
        "[X]%  [Use 2 — e.g. Sales & Marketing]",
        "[X]%  [Use 3 — e.g. Operations & G&A]",
    ]
    uy = Inches(3.75)
    for u in uses:
        tb(sl, Inches(1.5), uy, Inches(5.5), Inches(0.38), u,
           sz=13, color=RGBColor(0xCC, 0xCC, 0xCC))
        uy += Inches(0.50)

    tb(sl, Inches(8.0), Inches(3.25), Inches(4.5), Inches(0.4),
       "18-Month Milestones", sz=13, bold=True, color=C_WHITE)
    milestones = [
        "→  [Milestone 1 — product / GTM]",
        "→  [Milestone 2 — revenue / users]",
        "→  [Milestone 3 — partnerships / expansion]",
    ]
    my = Inches(3.75)
    for m in milestones:
        tb(sl, Inches(8.0), my, Inches(4.8), Inches(0.38), m,
           sz=13, color=RGBColor(0xCC, 0xCC, 0xCC))
        my += Inches(0.50)

    vrule(sl, Inches(7.6), Inches(3.2), Inches(5.8), dark=True)


# ─── SLIDE 11: Thank You / Contact (dark) ────────────────────────────────────

def mk_thankyou():
    sl = prs.slides.add_slide(BLANK)
    rect(sl, 0, 0, W, H, fill=C_BLACK)
    rect(sl, 0, 0, Inches(0.11), H, fill=C_GREEN)

    tb(sl, Inches(1.2), Inches(2.0), Inches(10.5), Inches(1.1),
       "[Company Name]", sz=50, bold=True, color=C_WHITE)

    tb(sl, Inches(1.2), Inches(3.2), Inches(9), Inches(0.6),
       "[Your tagline — make it memorable]",
       sz=19, color=RGBColor(0xBB, 0xBB, 0xBB))

    rect(sl, Inches(1.2), Inches(3.98), Inches(5.5), Pt(2), fill=C_GREEN)

    contacts = [
        "[Name], CEO  ·  name@company.com",
        "[website.com]  ·  [LinkedIn URL]",
    ]
    cy = Inches(4.18)
    for c in contacts:
        tb(sl, Inches(1.2), cy, Inches(8), Inches(0.4), c, sz=13, color=C_MGRAY)
        cy += Inches(0.48)

    qr = rect(sl, MRE - Inches(1.6), H / 2 - Inches(0.8), Inches(1.6), Inches(1.6),
              fill=C_LGRAY, lc=C_RULE, lw=Pt(1))
    p  = qr.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r  = p.add_run(); r.text = "QR Code"
    r.font.name = FONT; r.font.size = Pt(10); r.font.color.rgb = C_MGRAY


# ─── Build ────────────────────────────────────────────────────────────────────

mk_cover()
mk_agenda()
mk_problem()
mk_solution()
mk_traction()
mk_market()
mk_biz_model()
mk_team()
mk_financials()
mk_ask()
mk_thankyou()

out = "/home/user/CGH/pitch_deck_template.pptx"
prs.save(out)
print(f"Saved → {out}  ({prs.slides.__len__()} slides)")
