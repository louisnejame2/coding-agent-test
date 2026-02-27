"""
Bevel Brand Style Guide — PowerPoint Generator
The AI Workspace for Instructional Design Teams
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

# ─────────────────────────────────────────────
# BEVEL BRAND TOKENS
# ─────────────────────────────────────────────
# Primary
NAVY        = RGBColor(0x0D, 0x18, 0x2E)   # #0D182E  – main background / gravitas
INDIGO      = RGBColor(0x4C, 0x6E, 0xF5)   # #4C6EF5  – primary accent / CTAs
# Secondary
MINT        = RGBColor(0x2D, 0xD4, 0xAA)   # #2DD4AA  – highlight / success
SLATE       = RGBColor(0x64, 0x74, 0x8B)   # #64748B  – body text on light bg
# Neutral
OFF_WHITE   = RGBColor(0xF8, 0xF9, 0xFC)   # #F8F9FC  – slide backgrounds
WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
CHARCOAL    = RGBColor(0x1E, 0x29, 0x3B)   # #1E293B  – headlines on light
LIGHT_RULE  = RGBColor(0xE2, 0xE8, 0xF0)   # #E2E8F0  – dividers / rules

# Slide size: 13.33 x 7.5 inches (16:9 widescreen)
W = Inches(13.33)
H = Inches(7.5)


def new_prs() -> Presentation:
    prs = Presentation()
    prs.slide_width  = W
    prs.slide_height = H
    return prs


# ── helpers ───────────────────────────────────

def add_rect(slide, l, t, w, h, fill: RGBColor, alpha=None):
    shape = slide.shapes.add_shape(1, l, t, w, h)  # MSO_SHAPE_TYPE.RECTANGLE = 1
    shape.line.fill.background()
    shape.line.width = 0
    fill_fmt = shape.fill
    fill_fmt.solid()
    fill_fmt.fore_color.rgb = fill
    return shape


def add_text(slide, text, l, t, w, h,
             font_name="Calibri", font_size=12,
             bold=False, color: RGBColor = WHITE,
             align=PP_ALIGN.LEFT, italic=False, wrap=True):
    txBox = slide.shapes.add_textbox(l, t, w, h)
    txBox.word_wrap = wrap
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return txBox


def add_circle(slide, cx, cy, r, fill: RGBColor):
    """Add a filled circle (oval with equal w/h)."""
    shape = slide.shapes.add_shape(
        9,  # MSO_SHAPE_TYPE.OVAL
        cx - r, cy - r, r * 2, r * 2
    )
    shape.line.fill.background()
    shape.line.width = 0
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    return shape


def add_line(slide, x1, y1, x2, y2, color: RGBColor, width_pt=0.75):
    connector = slide.shapes.add_connector(1, x1, y1, x2, y2)
    connector.line.color.rgb = color
    connector.line.width = Pt(width_pt)
    return connector


# ─────────────────────────────────────────────
# SLIDE 1 — COVER
# ─────────────────────────────────────────────

def slide_cover(prs):
    layout = prs.slide_layouts[6]  # blank
    slide = prs.slides.add_slide(layout)

    # Full dark background
    add_rect(slide, 0, 0, W, H, NAVY)

    # Left indigo accent bar
    add_rect(slide, 0, 0, Inches(0.28), H, INDIGO)

    # Subtle grid dots (decorative)
    dot_r = Inches(0.05)
    for col in range(6):
        for row in range(4):
            cx = Inches(9.5 + col * 0.65)
            cy = Inches(0.9 + row * 0.65)
            c = add_circle(slide, cx, cy, dot_r, RGBColor(0x4C, 0x6E, 0xF5))
            c.fill.fore_color.rgb = RGBColor(0x1E, 0x3A, 0x6E)

    # Mint accent line (top-right decorative)
    add_rect(slide, Inches(10.8), Inches(0), Inches(2.53), Inches(0.05), MINT)

    # "BEVEL" wordmark
    add_text(slide, "BEVEL",
             Inches(0.7), Inches(2.3), Inches(6), Inches(1.4),
             font_name="Calibri", font_size=80, bold=True,
             color=WHITE, align=PP_ALIGN.LEFT)

    # Tagline
    add_text(slide, "The AI Workspace for Instructional Design Teams",
             Inches(0.7), Inches(3.55), Inches(7), Inches(0.5),
             font_size=15, color=RGBColor(0xA0, 0xB4, 0xD4),
             align=PP_ALIGN.LEFT)

    # Thin rule under tagline
    add_rect(slide, Inches(0.7), Inches(4.1), Inches(5), Inches(0.025), INDIGO)

    # Label bottom-right
    add_text(slide, "BRAND STYLE GUIDE  ·  2025",
             Inches(0.7), Inches(6.8), Inches(5), Inches(0.4),
             font_size=8, color=SLATE, align=PP_ALIGN.LEFT)

    # Right-side decorative large circle
    add_circle(slide,
               Inches(11.5), Inches(3.75),
               Inches(2.6),
               RGBColor(0x16, 0x25, 0x45))

    add_circle(slide,
               Inches(11.5), Inches(3.75),
               Inches(1.8),
               RGBColor(0x1C, 0x30, 0x56))

    # Indigo dot center
    add_circle(slide,
               Inches(11.5), Inches(3.75),
               Inches(0.22),
               INDIGO)


# ─────────────────────────────────────────────
# SLIDE 2 — BRAND FOUNDATION
# ─────────────────────────────────────────────

def slide_brand_foundation(prs):
    layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(layout)

    # Light background
    add_rect(slide, 0, 0, W, H, OFF_WHITE)

    # Top navy bar
    add_rect(slide, 0, 0, W, Inches(0.07), NAVY)

    # Left panel (dark)
    add_rect(slide, 0, 0, Inches(4.8), H, NAVY)
    add_rect(slide, 0, 0, Inches(0.07), H, INDIGO)  # accent left edge

    # Slide number / section label
    add_text(slide, "01  BRAND FOUNDATION",
             Inches(0.25), Inches(0.2), Inches(4), Inches(0.35),
             font_size=7, bold=True, color=INDIGO, align=PP_ALIGN.LEFT)

    # Left panel — mission block
    add_text(slide, "Who we are.",
             Inches(0.35), Inches(1.0), Inches(4.1), Inches(0.6),
             font_size=26, bold=True, color=WHITE, align=PP_ALIGN.LEFT)

    mission = (
        "Bevel gives instructional design teams\n"
        "the AI workspace they need to review,\n"
        "revise, and improve courses at scale —\n"
        "without sacrificing quality or control."
    )
    add_text(slide, mission,
             Inches(0.35), Inches(1.75), Inches(4.1), Inches(1.6),
             font_size=11.5, color=RGBColor(0xA0, 0xB4, 0xD4),
             align=PP_ALIGN.LEFT)

    # Divider
    add_rect(slide, Inches(0.35), Inches(3.5), Inches(3.8), Inches(0.025),
             RGBColor(0x1E, 0x3A, 0x6E))

    # Brand attributes (left panel)
    attrs = [
        ("Precise",      "Every suggestion is cited. Every change is intentional."),
        ("Human-first",  "AI recommends. People decide. Always."),
        ("Built for ID", "Purpose-built for the workflows IDs actually use."),
    ]
    y = Inches(3.7)
    for title, desc in attrs:
        add_text(slide, f"· {title}",
                 Inches(0.35), y, Inches(4.1), Inches(0.28),
                 font_size=9.5, bold=True, color=MINT, align=PP_ALIGN.LEFT)
        add_text(slide, desc,
                 Inches(0.35), y + Inches(0.25), Inches(4.1), Inches(0.3),
                 font_size=8.5, color=RGBColor(0x8A, 0x9B, 0xBB), align=PP_ALIGN.LEFT)
        y += Inches(0.65)

    # Right panel — brand voice
    add_text(slide, "02  BRAND VOICE",
             Inches(5.1), Inches(0.2), Inches(7.5), Inches(0.35),
             font_size=7, bold=True, color=INDIGO, align=PP_ALIGN.LEFT)

    add_text(slide, "How we talk.",
             Inches(5.1), Inches(0.75), Inches(7.5), Inches(0.55),
             font_size=26, bold=True, color=CHARCOAL, align=PP_ALIGN.LEFT)

    voice_pairs = [
        ("Clear, not clever",
         "We don't dress up complexity with jargon. We say what we mean."),
        ("Confident, not arrogant",
         "We know our product works. We don't need to shout about it."),
        ("Warm, not casual",
         "We respect the people we work with. We're partners, not vendors."),
        ("Focused, not narrow",
         "We care deeply about learning. That's our universe."),
    ]
    y = Inches(1.55)
    for i, (head, body) in enumerate(voice_pairs):
        # Numbered badge
        badge = add_circle(slide,
                            Inches(5.4), y + Inches(0.12),
                            Inches(0.18),
                            INDIGO if i % 2 == 0 else MINT)

        add_text(slide, str(i + 1),
                 Inches(5.22), y + Inches(0.0), Inches(0.36), Inches(0.28),
                 font_size=7.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

        add_text(slide, head,
                 Inches(5.75), y, Inches(7.0), Inches(0.3),
                 font_size=10.5, bold=True, color=CHARCOAL, align=PP_ALIGN.LEFT)
        add_text(slide, body,
                 Inches(5.75), y + Inches(0.27), Inches(7.0), Inches(0.3),
                 font_size=9, color=SLATE, align=PP_ALIGN.LEFT)

        # rule
        if i < 3:
            add_rect(slide,
                     Inches(5.1), y + Inches(0.65),
                     Inches(7.8), Inches(0.012),
                     LIGHT_RULE)

        y += Inches(1.1)


# ─────────────────────────────────────────────
# SLIDE 3 — COLOR SYSTEM
# ─────────────────────────────────────────────

def slide_colors(prs):
    layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(layout)

    add_rect(slide, 0, 0, W, H, OFF_WHITE)
    add_rect(slide, 0, 0, W, Inches(0.07), INDIGO)

    # Section label
    add_text(slide, "02  COLOR SYSTEM",
             Inches(0.5), Inches(0.22), Inches(6), Inches(0.35),
             font_size=7, bold=True, color=INDIGO, align=PP_ALIGN.LEFT)

    add_text(slide, "Every color earns its place.",
             Inches(0.5), Inches(0.65), Inches(8), Inches(0.55),
             font_size=26, bold=True, color=CHARCOAL, align=PP_ALIGN.LEFT)

    add_text(slide,
             "Our palette is built for legibility, trust, and focus — not decoration.",
             Inches(0.5), Inches(1.25), Inches(9), Inches(0.35),
             font_size=10.5, color=SLATE, align=PP_ALIGN.LEFT)

    # Color swatches
    swatches = [
        # (fill, label, hex, desc, text_color)
        (NAVY,      "Navy",     "#0D182E", "Primary Background\nDark UI surfaces",       WHITE),
        (INDIGO,    "Indigo",   "#4C6EF5", "Primary Accent\nCTAs · Links · Focus",        WHITE),
        (MINT,      "Mint",     "#2DD4AA", "Secondary Accent\nSuccess · Highlights",       CHARCOAL),
        (SLATE,     "Slate",    "#64748B", "Body Text\nSecondary labels",                  WHITE),
        (OFF_WHITE, "Frost",    "#F8F9FC", "Page Background\nCard surfaces",               CHARCOAL),
    ]

    swatch_w = Inches(2.3)
    swatch_h_top = Inches(3.0)   # color area
    swatch_h_bot = Inches(1.05)  # label area
    gap = Inches(0.19)
    x_start = Inches(0.5)
    y_top = Inches(1.9)

    for i, (color, name, hex_val, desc, txt) in enumerate(swatches):
        x = x_start + i * (swatch_w + gap)

        # Color block
        add_rect(slide, x, y_top, swatch_w, swatch_h_top, color)

        # White label card below
        add_rect(slide, x, y_top + swatch_h_top, swatch_w, swatch_h_bot,
                 WHITE)

        # Swatch name
        add_text(slide, name,
                 x + Inches(0.12), y_top + swatch_h_top + Inches(0.08),
                 swatch_w - Inches(0.15), Inches(0.3),
                 font_size=10, bold=True, color=CHARCOAL, align=PP_ALIGN.LEFT)

        # Hex
        add_text(slide, hex_val,
                 x + Inches(0.12), y_top + swatch_h_top + Inches(0.35),
                 swatch_w - Inches(0.15), Inches(0.25),
                 font_size=8, color=INDIGO, bold=True, align=PP_ALIGN.LEFT)

        # Usage note
        add_text(slide, desc,
                 x + Inches(0.12), y_top + swatch_h_top + Inches(0.6),
                 swatch_w - Inches(0.15), Inches(0.4),
                 font_size=7.5, color=SLATE, align=PP_ALIGN.LEFT)

        # Small mint dot on the first (navy) swatch as decoration
        if i == 0:
            add_circle(slide, x + swatch_w - Inches(0.35), y_top + Inches(0.35),
                       Inches(0.18), INDIGO)

        if i == 1:
            add_circle(slide, x + swatch_w - Inches(0.35), y_top + Inches(0.35),
                       Inches(0.18), WHITE)

    # Bottom note
    add_text(slide,
             "Always maintain a minimum 4.5:1 contrast ratio for text. "
             "Never use Mint on Navy for body copy.",
             Inches(0.5), Inches(6.9), Inches(12), Inches(0.35),
             font_size=7.5, color=SLATE, align=PP_ALIGN.LEFT, italic=True)
    add_rect(slide, Inches(0.5), Inches(6.85), Inches(12.3), Inches(0.012), LIGHT_RULE)


# ─────────────────────────────────────────────
# SLIDE 4 — TYPOGRAPHY
# ─────────────────────────────────────────────

def slide_typography(prs):
    layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(layout)

    add_rect(slide, 0, 0, W, H, NAVY)
    add_rect(slide, 0, 0, Inches(0.07), H, MINT)
    add_rect(slide, 0, 0, W, Inches(0.07), MINT)

    # Section label
    add_text(slide, "03  TYPOGRAPHY",
             Inches(0.35), Inches(0.22), Inches(6), Inches(0.35),
             font_size=7, bold=True, color=MINT, align=PP_ALIGN.LEFT)

    add_text(slide, "Type that works as hard as you do.",
             Inches(0.35), Inches(0.65), Inches(9), Inches(0.6),
             font_size=26, bold=True, color=WHITE, align=PP_ALIGN.LEFT)

    # Divider
    add_rect(slide, Inches(0.35), Inches(1.35), Inches(12.6), Inches(0.018),
             RGBColor(0x1E, 0x3A, 0x6E))

    # ── Left column: type scale ──
    col_l = Inches(0.35)
    col_r = Inches(6.8)
    col_w = Inches(5.9)

    add_text(slide, "TYPE SCALE",
             col_l, Inches(1.55), col_w, Inches(0.3),
             font_size=7.5, bold=True, color=SLATE, align=PP_ALIGN.LEFT)

    scale = [
        ("Display",  "Calibri Bold", 36, "New course. New standard."),
        ("Heading 1","Calibri Bold", 24, "Course Review Report"),
        ("Heading 2","Calibri",      18, "Accessibility Analysis"),
        ("Body",     "Calibri",      11, "Every change documented, every decision yours."),
        ("Caption",  "Calibri",      8.5, "Last updated · Section 3 of 7"),
    ]

    y = Inches(1.95)
    for style, font, size, sample in scale:
        # Label row
        add_text(slide, style,
                 col_l, y, Inches(1.2), Inches(0.25),
                 font_size=7, color=SLATE, align=PP_ALIGN.LEFT)
        add_text(slide, f"{font}  {int(size)}pt",
                 col_l + Inches(1.25), y, Inches(2.5), Inches(0.25),
                 font_size=7, color=INDIGO, align=PP_ALIGN.LEFT)

        # Sample text
        add_text(slide, sample,
                 col_l, y + Inches(0.22), col_w, Inches(0.42),
                 font_name="Calibri", font_size=size,
                 bold=("Bold" in font), color=WHITE, align=PP_ALIGN.LEFT)

        # Rule
        y_rule = y + Inches(0.22) + Pt(size).inches + Inches(0.1)
        add_rect(slide, col_l, y + Inches(0.22) + Inches(size / 72 * 1.5),
                 col_w, Inches(0.01), RGBColor(0x1A, 0x2E, 0x50))

        step = max(Inches(0.85), Inches(size / 72 * 1.6 + 0.6))
        y += step

    # ── Right column: usage rules ──
    add_text(slide, "USAGE RULES",
             col_r, Inches(1.55), Inches(6), Inches(0.3),
             font_size=7.5, bold=True, color=SLATE, align=PP_ALIGN.LEFT)

    rules = [
        ("Primary typeface",   "Calibri · all weights · default on all Office tools"),
        ("Web alternative",    "Inter (Google Fonts) · use for digital / product UI"),
        ("Hierarchy",          "Never use more than 3 type sizes on a single slide"),
        ("Weight contrast",    "Bold for headlines, Regular for body — always"),
        ("Tracking",           "Headlines: –1% to 0%  ·  Body: 0%  ·  Caps labels: +8%"),
        ("Line height",        "Headlines 1.1×  ·  Body 1.5×  ·  Captions 1.4×"),
        ("ALL CAPS",           "Reserved for section labels and category tags only"),
        ("Never do this",      "No script fonts · no decorative typefaces · no WordArt"),
    ]

    y = Inches(1.95)
    for label, rule in rules:
        add_text(slide, label,
                 col_r, y, Inches(2.5), Inches(0.25),
                 font_size=8, bold=True, color=MINT, align=PP_ALIGN.LEFT)
        add_text(slide, rule,
                 col_r + Inches(2.5), y, Inches(4.0), Inches(0.28),
                 font_size=8, color=RGBColor(0xA0, 0xB4, 0xD4), align=PP_ALIGN.LEFT)
        add_rect(slide, col_r, y + Inches(0.33),
                 Inches(5.9), Inches(0.01),
                 RGBColor(0x1E, 0x3A, 0x6E))
        y += Inches(0.5)


# ─────────────────────────────────────────────
# SLIDE 5 — BRAND ELEMENTS & USAGE
# ─────────────────────────────────────────────

def slide_elements(prs):
    layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(layout)

    add_rect(slide, 0, 0, W, H, OFF_WHITE)
    add_rect(slide, 0, 0, W, Inches(0.07), NAVY)

    add_text(slide, "04  BRAND ELEMENTS",
             Inches(0.5), Inches(0.22), Inches(6), Inches(0.35),
             font_size=7, bold=True, color=INDIGO, align=PP_ALIGN.LEFT)

    add_text(slide, "The building blocks of every touchpoint.",
             Inches(0.5), Inches(0.65), Inches(9), Inches(0.55),
             font_size=26, bold=True, color=CHARCOAL, align=PP_ALIGN.LEFT)

    add_rect(slide, Inches(0.5), Inches(1.3), Inches(12.3), Inches(0.018), LIGHT_RULE)

    # ── Section: Logo Rules ──
    add_text(slide, "LOGO USAGE",
             Inches(0.5), Inches(1.45), Inches(4), Inches(0.28),
             font_size=7.5, bold=True, color=SLATE, align=PP_ALIGN.LEFT)

    logo_rules = [
        "· Always use the wordmark 'BEVEL' in Calibri Bold",
        "· Minimum size: 80px wide (digital) / 1.2 in (print)",
        "· Clear space: equal to the height of the 'B' on all sides",
        "· Never rotate, distort, recolor, or add effects to the logo",
        "· On dark: White wordmark only  ·  On light: Navy wordmark only",
    ]
    y = Inches(1.8)
    for rule in logo_rules:
        add_text(slide, rule,
                 Inches(0.5), y, Inches(5.5), Inches(0.28),
                 font_size=8.5, color=CHARCOAL, align=PP_ALIGN.LEFT)
        y += Inches(0.33)

    # Logo mock on dark
    add_rect(slide, Inches(0.5), Inches(3.8), Inches(2.4), Inches(0.9), NAVY)
    add_text(slide, "BEVEL",
             Inches(0.58), Inches(3.88), Inches(2.2), Inches(0.7),
             font_size=28, bold=True, color=WHITE, align=PP_ALIGN.LEFT)

    # Logo mock on light
    add_rect(slide, Inches(3.05), Inches(3.8), Inches(2.4), Inches(0.9), OFF_WHITE)
    add_rect(slide, Inches(3.05), Inches(3.8), Inches(2.4), Inches(0.9),
             RGBColor(0xE2, 0xE8, 0xF0))  # border simulation via overlap
    add_text(slide, "BEVEL",
             Inches(3.13), Inches(3.88), Inches(2.2), Inches(0.7),
             font_size=28, bold=True, color=NAVY, align=PP_ALIGN.LEFT)

    add_text(slide, "on dark",
             Inches(0.5), Inches(4.76), Inches(2.4), Inches(0.2),
             font_size=7, color=SLATE, align=PP_ALIGN.CENTER)
    add_text(slide, "on light",
             Inches(3.05), Inches(4.76), Inches(2.4), Inches(0.2),
             font_size=7, color=SLATE, align=PP_ALIGN.CENTER)

    # ── Vertical divider ──
    add_rect(slide, Inches(6.2), Inches(1.3), Inches(0.018), Inches(5.85), LIGHT_RULE)

    # ── Section: UI Elements ──
    add_text(slide, "UI ELEMENTS",
             Inches(6.4), Inches(1.45), Inches(6), Inches(0.28),
             font_size=7.5, bold=True, color=SLATE, align=PP_ALIGN.LEFT)

    # Button — primary
    add_rect(slide, Inches(6.4), Inches(1.85), Inches(1.8), Inches(0.38), INDIGO)
    add_text(slide, "Review Course",
             Inches(6.4), Inches(1.9), Inches(1.8), Inches(0.3),
             font_size=8.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text(slide, "Primary CTA  ·  Indigo fill  ·  White label  ·  Calibri Bold 9pt",
             Inches(8.35), Inches(1.93), Inches(4.5), Inches(0.28),
             font_size=7.5, color=SLATE, align=PP_ALIGN.LEFT)

    # Button — secondary
    add_rect(slide, Inches(6.4), Inches(2.45), Inches(1.8), Inches(0.38), OFF_WHITE)
    add_rect(slide, Inches(6.4), Inches(2.45), Inches(0.025), Inches(0.38), INDIGO)
    add_text(slide, "View Report",
             Inches(6.44), Inches(2.5), Inches(1.8), Inches(0.3),
             font_size=8.5, bold=False, color=INDIGO, align=PP_ALIGN.LEFT)
    add_text(slide, "Secondary  ·  White fill  ·  Indigo left-rule + label",
             Inches(8.35), Inches(2.53), Inches(4.5), Inches(0.28),
             font_size=7.5, color=SLATE, align=PP_ALIGN.LEFT)

    # Tag / badge
    add_rect(slide, Inches(6.4), Inches(3.05), Inches(1.0), Inches(0.28),
             RGBColor(0xEE, 0xF2, 0xFF))
    add_text(slide, "IN REVIEW",
             Inches(6.4), Inches(3.07), Inches(1.0), Inches(0.25),
             font_size=6.5, bold=True, color=INDIGO, align=PP_ALIGN.CENTER)
    add_rect(slide, Inches(7.55), Inches(3.05), Inches(0.8), Inches(0.28),
             RGBColor(0xF0, 0xFD, 0xF8))
    add_text(slide, "COMPLETE",
             Inches(7.55), Inches(3.07), Inches(0.8), Inches(0.25),
             font_size=6.5, bold=True, color=MINT, align=PP_ALIGN.CENTER)
    add_text(slide, "Status tags  ·  8% letter spacing  ·  colored bg chips",
             Inches(8.55), Inches(3.09), Inches(4.2), Inches(0.25),
             font_size=7.5, color=SLATE, align=PP_ALIGN.LEFT)

    # Divider rule element
    add_rect(slide, Inches(6.4), Inches(3.55), Inches(5.5), Inches(0.025), INDIGO)
    add_text(slide, "Accent rule  ·  Indigo  ·  2px  ·  use to open sections",
             Inches(6.4), Inches(3.65), Inches(5.5), Inches(0.25),
             font_size=7.5, color=SLATE, align=PP_ALIGN.LEFT)

    # ── Bottom: Do / Don't ──
    add_rect(slide, Inches(0.5), Inches(5.25), Inches(12.3), Inches(0.018), LIGHT_RULE)
    add_text(slide, "QUICK RULES",
             Inches(0.5), Inches(5.38), Inches(4), Inches(0.28),
             font_size=7.5, bold=True, color=SLATE, align=PP_ALIGN.LEFT)

    dos = [
        "✓  Use white space generously — breathe",
        "✓  Left-align body copy always",
        "✓  Lead with outcomes, not features",
    ]
    donts = [
        "✗  Gradient fills or drop shadows",
        "✗  More than 2 accent colors per slide",
        "✗  Clip art, stock illustrations, or decorative icons",
    ]

    y = Inches(5.75)
    for line in dos:
        add_text(slide, line, Inches(0.5), y, Inches(5.8), Inches(0.28),
                 font_size=8.5, color=RGBColor(0x16, 0x82, 0x62), align=PP_ALIGN.LEFT)
        y += Inches(0.32)

    y = Inches(5.75)
    for line in donts:
        add_text(slide, line, Inches(6.4), y, Inches(6.0), Inches(0.28),
                 font_size=8.5, color=RGBColor(0xC0, 0x39, 0x2B), align=PP_ALIGN.LEFT)
        y += Inches(0.32)


# ─────────────────────────────────────────────
# BUILD & SAVE
# ─────────────────────────────────────────────

def build():
    prs = new_prs()
    slide_cover(prs)
    slide_brand_foundation(prs)
    slide_colors(prs)
    slide_typography(prs)
    slide_elements(prs)

    out = "/home/user/coding-agent-test/bevel_brand_style_guide.pptx"
    prs.save(out)
    print(f"Saved → {out}")

if __name__ == "__main__":
    build()
