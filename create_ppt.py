#!/usr/bin/env python3
"""
Generate a professional 6-slide PowerPoint presentation:
"Role of Cabin Crew in Aviation" — Presented by Nidhi
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import os

# ── Paths ──────────────────────────────────────────────
BASE = os.path.dirname(os.path.abspath(__file__))
IMG = {
    "hero":      os.path.join(BASE, "cabin_crew_hero_1781518992874.png"),
    "preflight": os.path.join(BASE, "preflight_duties_1781519008128.png"),
    "inflight":  os.path.join(BASE, "inflight_service_1781519022476.png"),
    "safety":    os.path.join(BASE, "safety_emergency_1781519047043.png"),
    "skills":    os.path.join(BASE, "crew_skills_1781519061796.png"),
}
OUTPUT = os.path.join(BASE, "Role_of_Cabin_Crew_in_Aviation.pptx")

# ── Design tokens ──────────────────────────────────────
DARK_NAVY    = RGBColor(0x0A, 0x16, 0x28)
NAVY         = RGBColor(0x0F, 0x21, 0x40)
BLUE         = RGBColor(0x1E, 0x90, 0xFF)
LIGHT_BLUE   = RGBColor(0x4D, 0xA6, 0xFF)
SKY_BLUE     = RGBColor(0x87, 0xCE, 0xEB)
WHITE        = RGBColor(0xFF, 0xFF, 0xFF)
WHITE_80     = RGBColor(0xCC, 0xCC, 0xCC)
WHITE_60     = RGBColor(0x99, 0x99, 0x99)
GOLD         = RGBColor(0xF0, 0xC0, 0x40)
ACCENT_DARK  = RGBColor(0x15, 0x65, 0xC0)

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

FONT_HEADING = "Calibri"
FONT_BODY    = "Calibri"


# ── Helpers ────────────────────────────────────────────
def add_bg_image(slide, img_path):
    """Add a full-bleed background image to a slide."""
    if os.path.exists(img_path):
        slide.shapes.add_picture(img_path, Emu(0), Emu(0), SLIDE_W, SLIDE_H)


def add_dark_overlay(slide, alpha=0.72):
    """Add a semi-transparent dark rectangle over the slide."""
    overlay = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Emu(0), Emu(0), SLIDE_W, SLIDE_H
    )
    overlay.fill.solid()
    overlay.fill.fore_color.rgb = DARK_NAVY
    overlay.fill.fore_color.brightness = 0
    overlay.line.fill.background()
    # Transparency via XML
    from pptx.oxml.ns import qn
    fill_elem = overlay.fill._fill._element if hasattr(overlay.fill._fill, '_element') else overlay.fill._fill
    # Try to find solidFill in the shape's spPr
    spPr = overlay._element.find(qn("p:spPr"))
    if spPr is None:
        spPr = overlay._element
    solid = spPr.find(qn("a:solidFill"))
    if solid is not None:
        clr = solid[0]
        alpha_el = clr.makeelement(qn("a:alpha"), {})
        alpha_el.set("val", str(int((1 - alpha) * 100000)))
        for old in clr.findall(qn("a:alpha")):
            clr.remove(old)
        clr.append(alpha_el)


def add_gradient_bar(slide, left, top, width, height):
    """Accent bar at the bottom of a shape area."""
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    bar.fill.solid()
    bar.fill.fore_color.rgb = BLUE
    bar.line.fill.background()


def add_textbox(slide, left, top, width, height, text, font_size=18,
                color=WHITE, bold=False, alignment=PP_ALIGN.LEFT,
                font_name=FONT_BODY, line_spacing=1.2):
    """Add a styled text box to a slide."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    p.space_after = Pt(0)
    p.space_before = Pt(0)
    if line_spacing != 1.0:
        p.line_spacing = Pt(font_size * line_spacing)
    return txBox


def add_bullet_list(slide, left, top, width, height, items, font_size=16):
    """Add a bulleted list with styled bullets."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True

    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = item
        p.font.size = Pt(font_size)
        p.font.color.rgb = WHITE_80
        p.font.name = FONT_BODY
        p.space_after = Pt(10)
        p.space_before = Pt(4)
        p.level = 0

        # Bullet styling
        from pptx.oxml.ns import qn
        pPr = p._p.get_or_add_pPr()

        # Add bullet
        buNone = pPr.find(qn("a:buNone"))
        if buNone is not None:
            pPr.remove(buNone)

        # Bullet color
        buClr = pPr.makeelement(qn("a:buClr"), {})
        srgbClr = buClr.makeelement(qn("a:srgbClr"), {"val": "1E90FF"})
        buClr.append(srgbClr)
        # Remove old buClr if exists
        for old in pPr.findall(qn("a:buClr")):
            pPr.remove(old)
        pPr.append(buClr)

        # Bullet character
        buChar = pPr.makeelement(qn("a:buChar"), {"char": "▸"})
        for old in pPr.findall(qn("a:buChar")):
            pPr.remove(old)
        pPr.append(buChar)

        # Bullet size
        buSzPct = pPr.makeelement(qn("a:buSzPct"), {"val": "110000"})
        for old in pPr.findall(qn("a:buSzPct")):
            pPr.remove(old)
        pPr.append(buSzPct)

        # Indent
        pPr.set("marL", str(Emu(Inches(0.35))))
        pPr.set("indent", str(Emu(-Inches(0.25))))

    return txBox


def add_left_image(slide, img_path, img_width_inches=5.8):
    """Add an image on the left side of a content slide with a fade overlay."""
    if not os.path.exists(img_path):
        return
    img_w = Inches(img_width_inches)
    img_h = SLIDE_H
    slide.shapes.add_picture(img_path, Emu(0), Emu(0), img_w, img_h)

    # Simple semi-transparent overlay on the right edge to blend into bg
    for i in range(6):
        alpha_val = 0.05 + i * 0.18  # 0.05 → 0.95
        strip_w = Inches(0.25)
        strip_left = Inches(img_width_inches - 1.5 + i * 0.25)
        strip = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, strip_left, Emu(0), strip_w, SLIDE_H
        )
        strip.fill.solid()
        strip.fill.fore_color.rgb = DARK_NAVY
        strip.line.fill.background()

        # Set transparency via XML
        from pptx.oxml.ns import qn
        spPr = strip._element.find(qn("p:spPr"))
        if spPr is None:
            spPr = strip._element
        solid = spPr.find(qn("a:solidFill"))
        if solid is not None and len(solid) > 0:
            clr = solid[0]
            for old in clr.findall(qn("a:alpha")):
                clr.remove(old)
            alpha_el = clr.makeelement(qn("a:alpha"), {})
            alpha_el.set("val", str(int((1 - alpha_val) * 100000)))
            clr.append(alpha_el)


def add_slide_number_badge(slide, num, total=6):
    """Add a small slide number badge at top-left."""
    badge = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(0.4), Inches(0.35), Inches(1.1), Inches(0.4)
    )
    badge.fill.solid()
    badge.fill.fore_color.rgb = RGBColor(0x14, 0x2A, 0x4A)
    badge.line.color.rgb = RGBColor(0x2A, 0x4A, 0x70)
    badge.line.width = Pt(0.75)

    tf = badge.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER

    run1 = p.add_run()
    run1.text = f"{num:02d}"
    run1.font.size = Pt(11)
    run1.font.bold = True
    run1.font.color.rgb = LIGHT_BLUE
    run1.font.name = FONT_BODY

    run2 = p.add_run()
    run2.text = f" / {total:02d}"
    run2.font.size = Pt(10)
    run2.font.color.rgb = WHITE_60
    run2.font.name = FONT_BODY


def add_bottom_accent_line(slide):
    """Thin blue accent line at the bottom."""
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Emu(0), Inches(7.38), SLIDE_W, Inches(0.12)
    )
    line.fill.gradient()
    line.fill.gradient_stops[0].color.rgb = BLUE
    line.fill.gradient_stops[0].position = 0.0
    line.fill.gradient_stops[1].color.rgb = ACCENT_DARK
    line.fill.gradient_stops[1].position = 1.0
    line.line.fill.background()


def set_slide_bg(slide, color=DARK_NAVY):
    """Set a solid background color."""
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


# ── Build the presentation ─────────────────────────────
prs = Presentation()
prs.slide_width = SLIDE_W
prs.slide_height = SLIDE_H
blank_layout = prs.slide_layouts[6]  # Blank layout


# ═══════════════════════════════════════════════════════
# SLIDE 1: TITLE / INTRODUCTION
# ═══════════════════════════════════════════════════════
s1 = prs.slides.add_slide(blank_layout)
set_slide_bg(s1, DARK_NAVY)
add_bg_image(s1, IMG["hero"])
add_dark_overlay(s1, alpha=0.70)

# Top badge
badge = s1.shapes.add_shape(
    MSO_SHAPE.ROUNDED_RECTANGLE,
    Inches(4.6), Inches(1.6), Inches(4.1), Inches(0.5)
)
badge.fill.solid()
badge.fill.fore_color.rgb = RGBColor(0x14, 0x2A, 0x4A)
badge.line.color.rgb = RGBColor(0x2A, 0x4A, 0x70)
badge.line.width = Pt(0.75)
tf = badge.text_frame
tf.word_wrap = False
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
run = p.add_run()
run.text = "✈  AVIATION PRESENTATION"
run.font.size = Pt(12)
run.font.bold = True
run.font.color.rgb = LIGHT_BLUE
run.font.name = FONT_BODY

# Main title
add_textbox(s1,
    Inches(2.5), Inches(2.4), Inches(8.5), Inches(1.8),
    "Role of Cabin Crew\nin Aviation",
    font_size=48, color=WHITE, bold=True,
    alignment=PP_ALIGN.CENTER, font_name=FONT_HEADING, line_spacing=1.15
)

# Subtitle
add_textbox(s1,
    Inches(3), Inches(4.3), Inches(7.3), Inches(1.2),
    "Cabin crew are trained airline professionals who ensure\npassenger safety, comfort, and represent the airline's service quality.",
    font_size=17, color=WHITE_80, bold=False,
    alignment=PP_ALIGN.CENTER, font_name=FONT_BODY, line_spacing=1.5
)

# Presenter badge
presenter_badge = s1.shapes.add_shape(
    MSO_SHAPE.ROUNDED_RECTANGLE,
    Inches(5.15), Inches(5.7), Inches(3.0), Inches(0.6)
)
presenter_badge.fill.solid()
presenter_badge.fill.fore_color.rgb = BLUE
presenter_badge.line.fill.background()
# Round corners
presenter_badge.adjustments[0] = 0.5

tf = presenter_badge.text_frame
tf.word_wrap = False
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
run = p.add_run()
run.text = "👤  Presented by Nidhi"
run.font.size = Pt(15)
run.font.bold = True
run.font.color.rgb = WHITE
run.font.name = FONT_BODY

add_bottom_accent_line(s1)


# ═══════════════════════════════════════════════════════
# SLIDE 2: PRE-FLIGHT DUTIES
# ═══════════════════════════════════════════════════════
s2 = prs.slides.add_slide(blank_layout)
set_slide_bg(s2, DARK_NAVY)
add_left_image(s2, IMG["preflight"], 5.8)
add_slide_number_badge(s2, 2)

# Tag
add_textbox(s2,
    Inches(6.3), Inches(0.8), Inches(3), Inches(0.4),
    "SLIDE 02  •  PRE-FLIGHT",
    font_size=10, color=LIGHT_BLUE, bold=True,
    alignment=PP_ALIGN.LEFT, font_name=FONT_BODY
)

# Heading
add_textbox(s2,
    Inches(6.3), Inches(1.3), Inches(6.5), Inches(0.9),
    "Pre-Flight Duties",
    font_size=38, color=WHITE, bold=True,
    alignment=PP_ALIGN.LEFT, font_name=FONT_HEADING
)

# Thin accent line under heading
add_gradient_bar(s2, Inches(6.3), Inches(2.15), Inches(2.5), Inches(0.04))

# Bullets
add_bullet_list(s2,
    Inches(6.3), Inches(2.5), Inches(6.3), Inches(4.5),
    [
        "Attend pre-flight briefing",
        "Check emergency and safety equipment",
        "Inspect cabin cleanliness and readiness",
        "Welcome passengers onboard",
        "Assist with seating and baggage storage",
        "Ensure safety procedures are followed before takeoff",
    ],
    font_size=16
)

add_bottom_accent_line(s2)


# ═══════════════════════════════════════════════════════
# SLIDE 3: IN-FLIGHT DUTIES
# ═══════════════════════════════════════════════════════
s3 = prs.slides.add_slide(blank_layout)
set_slide_bg(s3, DARK_NAVY)
add_left_image(s3, IMG["inflight"], 5.8)
add_slide_number_badge(s3, 3)

add_textbox(s3,
    Inches(6.3), Inches(0.8), Inches(3), Inches(0.4),
    "SLIDE 03  •  IN-FLIGHT",
    font_size=10, color=LIGHT_BLUE, bold=True,
    alignment=PP_ALIGN.LEFT, font_name=FONT_BODY
)

add_textbox(s3,
    Inches(6.3), Inches(1.3), Inches(6.5), Inches(0.9),
    "In-Flight Duties",
    font_size=38, color=WHITE, bold=True,
    alignment=PP_ALIGN.LEFT, font_name=FONT_HEADING
)

add_gradient_bar(s3, Inches(6.3), Inches(2.15), Inches(2.5), Inches(0.04))

add_bullet_list(s3,
    Inches(6.3), Inches(2.5), Inches(6.3), Inches(4.5),
    [
        "Conduct safety demonstrations",
        "Serve meals and beverages",
        "Assist passengers with requests and concerns",
        "Make important announcements",
        "Maintain cabin cleanliness",
        "Ensure passenger comfort throughout the flight",
    ],
    font_size=16
)

add_bottom_accent_line(s3)


# ═══════════════════════════════════════════════════════
# SLIDE 4: SAFETY RESPONSIBILITIES
# ═══════════════════════════════════════════════════════
s4 = prs.slides.add_slide(blank_layout)
set_slide_bg(s4, DARK_NAVY)
add_left_image(s4, IMG["safety"], 5.8)
add_slide_number_badge(s4, 4)

add_textbox(s4,
    Inches(6.3), Inches(0.8), Inches(3.5), Inches(0.4),
    "SLIDE 04  •  SAFETY",
    font_size=10, color=LIGHT_BLUE, bold=True,
    alignment=PP_ALIGN.LEFT, font_name=FONT_BODY
)

add_textbox(s4,
    Inches(6.3), Inches(1.3), Inches(6.5), Inches(0.9),
    "Safety Responsibilities",
    font_size=38, color=WHITE, bold=True,
    alignment=PP_ALIGN.LEFT, font_name=FONT_HEADING
)

add_gradient_bar(s4, Inches(6.3), Inches(2.15), Inches(2.5), Inches(0.04))

add_bullet_list(s4,
    Inches(6.3), Inches(2.5), Inches(6.3), Inches(4.5),
    [
        "Monitor passenger safety",
        "Handle medical emergencies",
        "Provide first aid assistance",
        "Manage emergency situations",
        "Guide passengers during evacuation",
        "Follow airline safety regulations and procedures",
    ],
    font_size=16
)

add_bottom_accent_line(s4)


# ═══════════════════════════════════════════════════════
# SLIDE 5: SKILLS REQUIRED
# ═══════════════════════════════════════════════════════
s5 = prs.slides.add_slide(blank_layout)
set_slide_bg(s5, DARK_NAVY)
add_left_image(s5, IMG["skills"], 5.8)
add_slide_number_badge(s5, 5)

add_textbox(s5,
    Inches(6.3), Inches(0.8), Inches(3.5), Inches(0.4),
    "SLIDE 05  •  SKILLS",
    font_size=10, color=LIGHT_BLUE, bold=True,
    alignment=PP_ALIGN.LEFT, font_name=FONT_BODY
)

add_textbox(s5,
    Inches(6.3), Inches(1.3), Inches(6.5), Inches(0.9),
    "Skills Required",
    font_size=38, color=WHITE, bold=True,
    alignment=PP_ALIGN.LEFT, font_name=FONT_HEADING
)

add_gradient_bar(s5, Inches(6.3), Inches(2.15), Inches(2.5), Inches(0.04))

add_bullet_list(s5,
    Inches(6.3), Inches(2.5), Inches(6.3), Inches(4.5),
    [
        "Excellent communication skills",
        "Strong teamwork abilities",
        "Customer service skills",
        "Problem-solving capability",
        "Professional appearance and behavior",
        "Ability to remain calm under pressure",
    ],
    font_size=16
)

add_bottom_accent_line(s5)


# ═══════════════════════════════════════════════════════
# SLIDE 6: IMPORTANCE / CONCLUSION
# ═══════════════════════════════════════════════════════
s6 = prs.slides.add_slide(blank_layout)
set_slide_bg(s6, NAVY)

# Decorative top circle
circle = s6.shapes.add_shape(
    MSO_SHAPE.OVAL,
    Inches(6.0), Inches(0.6), Inches(1.3), Inches(1.3)
)
circle.fill.solid()
circle.fill.fore_color.rgb = BLUE
circle.line.fill.background()
# Airplane emoji in circle
tf = circle.text_frame
tf.word_wrap = False
p = tf.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
run = p.add_run()
run.text = "✈"
run.font.size = Pt(36)
run.font.color.rgb = WHITE

add_slide_number_badge(s6, 6)

# Heading
add_textbox(s6,
    Inches(2.5), Inches(2.1), Inches(8.5), Inches(0.9),
    "Importance of Cabin Crew",
    font_size=42, color=WHITE, bold=True,
    alignment=PP_ALIGN.CENTER, font_name=FONT_HEADING
)

# Sub-text
add_textbox(s6,
    Inches(3), Inches(2.95), Inches(7.3), Inches(0.7),
    "Cabin crew play a vital role in aviation by ensuring passenger safety, comfort, and satisfaction.",
    font_size=16, color=WHITE_80, bold=False,
    alignment=PP_ALIGN.CENTER, font_name=FONT_BODY, line_spacing=1.5
)

# 6 importance points in a 3×2 grid of rounded cards
importance_items = [
    ("🛡️", "Ensure safe and secure air travel"),
    ("⭐", "Enhance passenger experience"),
    ("📋", "Maintain airline service standards"),
    ("🤝", "Support pilots and airline operations"),
    ("💪", "Build passenger confidence"),
    ("🌍", "Contribute to aviation industry success"),
]

card_w = Inches(3.5)
card_h = Inches(0.75)
grid_left = Inches(1.8)
grid_top = Inches(3.9)
col_gap = Inches(0.5)
row_gap = Inches(0.15)

for idx, (icon, text) in enumerate(importance_items):
    col = idx % 2
    row = idx // 2
    left = grid_left + col * (card_w + col_gap + Inches(1.8))
    top = grid_top + row * (card_h + row_gap)

    card = s6.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        left, top, card_w, card_h
    )
    card.fill.solid()
    card.fill.fore_color.rgb = RGBColor(0x14, 0x2A, 0x4A)
    card.line.color.rgb = RGBColor(0x1E, 0x3A, 0x5A)
    card.line.width = Pt(0.75)

    tf = card.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.15)
    tf.margin_top = Inches(0.05)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT

    run1 = p.add_run()
    run1.text = f"{icon}  "
    run1.font.size = Pt(15)

    run2 = p.add_run()
    run2.text = text
    run2.font.size = Pt(13)
    run2.font.color.rgb = WHITE_80
    run2.font.name = FONT_BODY

# Conclusion divider
add_gradient_bar(s6, Inches(5.7), Inches(6.55), Inches(2.0), Inches(0.03))

# Conclusion quote
add_textbox(s6,
    Inches(2.5), Inches(6.7), Inches(8.5), Inches(0.5),
    '"Their professionalism and dedication help make every flight safe, smooth, and enjoyable."',
    font_size=13, color=WHITE_60, bold=False,
    alignment=PP_ALIGN.CENTER, font_name=FONT_BODY
)

# Presenter credit
add_textbox(s6,
    Inches(2.5), Inches(7.05), Inches(8.5), Inches(0.35),
    "— Presented by Nidhi",
    font_size=13, color=LIGHT_BLUE, bold=True,
    alignment=PP_ALIGN.CENTER, font_name=FONT_BODY
)

add_bottom_accent_line(s6)


# ── Save ───────────────────────────────────────────────
prs.save(OUTPUT)
print(f"\n✅  Presentation saved to:\n   {OUTPUT}\n")
