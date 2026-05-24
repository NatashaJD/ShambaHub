"""ShambaHub PowerPoint Presentation Builder"""
import os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

def rgb(r, g, b):
    return RGBColor(r, g, b)

DARK_GREEN  = rgb(0x1B, 0x43, 0x32)
MID_GREEN   = rgb(0x2D, 0x6A, 0x4F)
LIGHT_GREEN = rgb(0x52, 0xB7, 0x88)
PALE_GREEN  = rgb(0xD1, 0xFA, 0xE5)
WHITE       = rgb(0xFF, 0xFF, 0xFF)
DARK_TEXT   = rgb(0x1A, 0x2E, 0x1A)
GRAY        = rgb(0x6B, 0x72, 0x80)
AMBER       = rgb(0xF5, 0x9E, 0x0B)
RED_TEXT    = rgb(0xDC, 0x26, 0x26)
GREEN_LIGHT = rgb(0xDC, 0xFC, 0xE7)
AMBER_LIGHT = rgb(0xFE, 0xF3, 0xC7)
RED_LIGHT   = rgb(0xFE, 0xE2, 0xE2)
BLUE        = rgb(0x37, 0x5B, 0xD2)
PURPLE      = rgb(0x7C, 0x3A, 0xED)

W = Inches(13.33)
H = Inches(7.5)

# ── Helper functions ─────────────────────────────────────────────────────────

def add_header_bar(slide, title_text, prs):
    """Add a dark green header bar with white title text"""
    bar = slide.shapes.add_shape(1, 0, 0, W, Inches(0.85))
    bar.fill.solid()
    bar.fill.fore_color.rgb = DARK_GREEN
    bar.line.fill.background()
    tf = bar.text_frame
    tf.text = title_text
    tf.margin_left = Inches(0.4)
    tf.margin_top = Inches(0.15)
    p = tf.paragraphs[0]
    p.font.size = Pt(30)
    p.font.bold = True
    p.font.color.rgb = WHITE


def add_text_box(slide, left, top, width, height, text,
                 font_size=13, bold=False, color=None, align=PP_ALIGN.LEFT, italic=False):
    if color is None:
        color = DARK_TEXT
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.text = text
    p = tf.paragraphs[0]
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.italic = italic
    p.font.color.rgb = color
    p.alignment = align
    return tb


def add_rect(slide, left, top, width, height, fill_color, line_color=None):
    shape = slide.shapes.add_shape(1, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color:
        shape.line.color.rgb = line_color
    else:
        shape.line.fill.background()
    return shape


def set_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_para(tf, text, font_size=12, bold=False, color=None, italic=False, align=PP_ALIGN.LEFT, space_before=0):
    if color is None:
        color = DARK_TEXT
    p = tf.add_paragraph()
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.italic = italic
    p.font.color.rgb = color
    p.alignment = align
    if space_before:
        p.space_before = Pt(space_before)
    return p


# ── Slide 1: Title Slide ─────────────────────────────────────────────────────

def slide1(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_bg(slide, DARK_GREEN)

    # Decorative bar near bottom
    bar = add_rect(slide, 0, Inches(6.8), W, Inches(0.18), LIGHT_GREEN)

    # Title
    tb = slide.shapes.add_textbox(Inches(1), Inches(1.2), Inches(11.33), Inches(1.8))
    tf = tb.text_frame
    tf.text = "ShambaHub"
    p = tf.paragraphs[0]
    p.font.size = Pt(72)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER

    # Subtitle
    tb2 = slide.shapes.add_textbox(Inches(1), Inches(3.0), Inches(11.33), Inches(0.8))
    tf2 = tb2.text_frame
    tf2.text = "Connecting Kenyan Farmers Directly with Buyers"
    p2 = tf2.paragraphs[0]
    p2.font.size = Pt(26)
    p2.font.color.rgb = LIGHT_GREEN
    p2.alignment = PP_ALIGN.CENTER

    # Course info
    tb3 = slide.shapes.add_textbox(Inches(1), Inches(4.0), Inches(11.33), Inches(0.6))
    tf3 = tb3.text_frame
    tf3.text = "BIT 2305 \u2013 Human Computer Interface  |  Group 2  |  2026"
    p3 = tf3.paragraphs[0]
    p3.font.size = Pt(16)
    p3.font.color.rgb = WHITE
    p3.alignment = PP_ALIGN.CENTER

    # University
    tb4 = slide.shapes.add_textbox(Inches(1), Inches(6.3), Inches(11.33), Inches(0.5))
    tf4 = tb4.text_frame
    
    p4 = tf4.paragraphs[0]
    p4.font.size = Pt(14)
    p4.font.color.rgb = LIGHT_GREEN
    p4.alignment = PP_ALIGN.CENTER


# ── Slide 2: Team Members ────────────────────────────────────────────────────

def slide2(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, WHITE)
    add_header_bar(slide, "Meet the Team", prs)

    # Subtitle
    add_text_box(slide, Inches(0.4), Inches(0.88), Inches(12), Inches(0.4),
                 "Group 2 \u2013 BIT 2305", font_size=14, color=GRAY, align=PP_ALIGN.LEFT)

    members = [
        ("JN", "Judy Natasha Wambui Gachanja", "SCT222-0134/2023", "AI & Data Enthusiast \u00b7 Project Management"),
        ("TM", "Telvin Mwatha Kahiu",           "SCT222-0171/2023", "Software Developer \u00b7 Farmer"),
        ("DK", "Derrick Kungu Irungu",           "SCT222-0336/2023", "Tech Enthusiast \u00b7 Gamer \u00b7 Cooking"),
        ("BK", "Benedict Kiswili Kyalo",         "SCT222-0149/2023", "Professional Gamer \u00b7 DJ \u00b7 Footballer"),
        ("AN", "Alex Njuguna",                   "SCT222-0348/2023", "Entrepreneur \u00b7 Professional Cyclist"),
    ]

    # Layout: row1 = 3 cards, row2 = 2 cards centred
    card_w = Inches(3.8)
    card_h = Inches(2.5)
    gap    = Inches(0.25)
    row1_y = Inches(1.4)
    row2_y = Inches(4.1)

    # Row 1 positions (3 cards)
    row1_x = [Inches(0.3), Inches(4.6), Inches(8.9)]
    # Row 2 positions (2 cards centred)
    row2_x = [Inches(2.45), Inches(6.75)]

    positions = [(row1_x[0], row1_y), (row1_x[1], row1_y), (row1_x[2], row1_y),
                 (row2_x[0], row2_y), (row2_x[1], row2_y)]

    for i, (initials, name, reg, interests) in enumerate(members):
        cx, cy = positions[i]

        # Card background
        card = add_rect(slide, cx, cy, card_w, card_h, rgb(0xF9, 0xFF, 0xF9), rgb(0xD1, 0xFA, 0xE5))

        # Avatar circle (simulate with a small rectangle)
        av = add_rect(slide, cx + Inches(0.15), cy + Inches(0.15), Inches(0.65), Inches(0.65), DARK_GREEN)
        av_tb = slide.shapes.add_textbox(cx + Inches(0.15), cy + Inches(0.15), Inches(0.65), Inches(0.65))
        av_tf = av_tb.text_frame
        av_tf.text = initials
        av_p = av_tf.paragraphs[0]
        av_p.font.size = Pt(14)
        av_p.font.bold = True
        av_p.font.color.rgb = WHITE
        av_p.alignment = PP_ALIGN.CENTER

        # Name
        name_tb = slide.shapes.add_textbox(cx + Inches(0.9), cy + Inches(0.12), Inches(2.8), Inches(0.45))
        name_tf = name_tb.text_frame
        name_tf.text = name
        name_p = name_tf.paragraphs[0]
        name_p.font.size = Pt(11)
        name_p.font.bold = True
        name_p.font.color.rgb = DARK_TEXT

        # Reg number
        reg_tb = slide.shapes.add_textbox(cx + Inches(0.9), cy + Inches(0.58), Inches(2.8), Inches(0.3))
        reg_tf = reg_tb.text_frame
        reg_tf.text = reg
        reg_p = reg_tf.paragraphs[0]
        reg_p.font.size = Pt(10)
        reg_p.font.color.rgb = GRAY

        # Course
        course_tb = slide.shapes.add_textbox(cx + Inches(0.15), cy + Inches(0.95), Inches(3.5), Inches(0.3))
        course_tf = course_tb.text_frame
        course_tf.text = "BBC \u00b7 Year 3.2"
        course_p = course_tf.paragraphs[0]
        course_p.font.size = Pt(10)
        course_p.font.color.rgb = MID_GREEN

        # Interests
        int_tb = slide.shapes.add_textbox(cx + Inches(0.15), cy + Inches(1.3), Inches(3.5), Inches(1.0))
        int_tf = int_tb.text_frame
        int_tf.word_wrap = True
        int_tf.text = interests
        int_p = int_tf.paragraphs[0]
        int_p.font.size = Pt(10)
        int_p.font.italic = True
        int_p.font.color.rgb = GRAY


# ── Slide 3: About ShambaHub ─────────────────────────────────────────────────

def slide3(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, WHITE)
    add_header_bar(slide, "About ShambaHub", prs)

    # Left column heading
    add_text_box(slide, Inches(0.4), Inches(1.0), Inches(7.5), Inches(0.45),
                 "What is ShambaHub?", font_size=20, bold=True, color=DARK_GREEN)

    # Body text 1
    body1 = ("ShambaHub is a digital marketplace platform connecting smallholder and large-scale farmers "
             "in Kenya and East Africa directly with individual and wholesale buyers. Farmers list harvests "
             "and livestock; buyers browse, order, pay via M-Pesa, and schedule farm visits.")
    add_text_box(slide, Inches(0.4), Inches(1.55), Inches(7.5), Inches(1.5),
                 body1, font_size=13, color=DARK_TEXT)

    # Body text 2
    body2 = ("By eliminating exploitative middlemen, ShambaHub increases farmer income, reduces post-harvest "
             "losses, and gives buyers access to fresher, fairly priced produce.")
    add_text_box(slide, Inches(0.4), Inches(3.1), Inches(7.5), Inches(1.2),
                 body2, font_size=13, color=DARK_TEXT)

    # Right column: 3 pale green boxes
    boxes = [
        "\U0001f9d1\u200d\U0001f33e Farmers \u2013 List produce & livestock, set prices, manage orders",
        "\U0001f6d2 Buyers \u2013 Browse, order, and visit farms directly",
        "\U0001f91d Direct Link \u2013 No middlemen, fair prices for all",
    ]
    bx = Inches(8.3)
    by_start = Inches(1.1)
    bh = Inches(1.5)
    bgap = Inches(0.2)
    for j, txt in enumerate(boxes):
        by = by_start + j * (bh + bgap)
        box = add_rect(slide, bx, by, Inches(4.6), bh, PALE_GREEN, rgb(0x52, 0xB7, 0x88))
        tb = slide.shapes.add_textbox(bx + Inches(0.2), by + Inches(0.2), Inches(4.2), bh - Inches(0.4))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.text = txt
        p = tf.paragraphs[0]
        p.font.size = Pt(13)
        p.font.color.rgb = DARK_TEXT


# ── Slide 4: The Problem ─────────────────────────────────────────────────────

def slide4(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, rgb(0xF0, 0xFD, 0xF4))
    add_header_bar(slide, "The Problem", prs)

    problems = [
        ("\U0001f4b8 Exploitative Middlemen",
         "Brokers pay farmers 30% below market price"),
        ("\U0001f5d1\ufe0f Post-Harvest Losses",
         "Kenya loses 40% of output (~$500M/year) due to poor market access"),
        ("\U0001f4c9 No Price Transparency",
         "Farmers have no way to know real market prices"),
        ("\U0001f517 Fragmented Supply Chain",
         "No direct link between farmers and end buyers"),
    ]

    card_w = Inches(5.8)
    card_h = Inches(2.3)
    positions = [
        (Inches(0.4), Inches(1.1)),
        (Inches(6.8), Inches(1.1)),
        (Inches(0.4), Inches(3.7)),
        (Inches(6.8), Inches(3.7)),
    ]

    for (title, body), (cx, cy) in zip(problems, positions):
        # Card background
        add_rect(slide, cx, cy, card_w, card_h, WHITE, rgb(0xD1, 0xFA, 0xE5))
        # Dark green left border
        add_rect(slide, cx, cy, Inches(0.12), card_h, DARK_GREEN)
        # Title
        add_text_box(slide, cx + Inches(0.22), cy + Inches(0.2), card_w - Inches(0.3), Inches(0.5),
                     title, font_size=16, bold=True, color=DARK_GREEN)
        # Body
        add_text_box(slide, cx + Inches(0.22), cy + Inches(0.8), card_w - Inches(0.3), Inches(1.3),
                     body, font_size=13, color=DARK_TEXT)


# ── Slide 5: Research Findings ───────────────────────────────────────────────

def slide5(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, WHITE)
    add_header_bar(slide, "Part 2 \u2013 Problem Domain Research", prs)

    add_text_box(slide, Inches(0.4), Inches(0.9), Inches(12), Inches(0.45),
                 "Key Research Findings", font_size=20, bold=True, color=DARK_GREEN)

    col_data = [
        ("User Groups", [
            "Smallholder Farmers",
            "Large-Scale Farmers",
            "Individual Buyers",
            "Wholesale Buyers",
        ]),
        ("Existing Systems", [
            "Jumia (general, high fees)",
            "Twiga Foods (B2B only)",
            "WhatsApp Groups (no structure)",
            "Wakulima Market (broker-dominated)",
        ]),
        ("Usability Criteria", [
            "UC1 Learnability",
            "UC2 Efficiency",
            "UC3 Error Prevention",
            "UC4 Accessibility",
            "UC5 Trust & Transparency",
            "UC6 Satisfaction",
        ]),
    ]

    col_w = Inches(3.9)
    col_gap = Inches(0.4)
    col_x_start = Inches(0.5)
    col_y = Inches(1.5)

    for ci, (heading, items) in enumerate(col_data):
        cx = col_x_start + ci * (col_w + col_gap)
        # Column header
        hdr = add_rect(slide, cx, col_y, col_w, Inches(0.5), DARK_GREEN)
        hdr_tb = slide.shapes.add_textbox(cx + Inches(0.1), col_y + Inches(0.08), col_w - Inches(0.2), Inches(0.4))
        hdr_tf = hdr_tb.text_frame
        hdr_tf.text = heading
        hdr_p = hdr_tf.paragraphs[0]
        hdr_p.font.size = Pt(14)
        hdr_p.font.bold = True
        hdr_p.font.color.rgb = WHITE

        # Items
        item_y = col_y + Inches(0.6)
        for item in items:
            item_box = add_rect(slide, cx, item_y, col_w, Inches(0.55), PALE_GREEN, rgb(0x52, 0xB7, 0x88))
            item_tb = slide.shapes.add_textbox(cx + Inches(0.15), item_y + Inches(0.1), col_w - Inches(0.3), Inches(0.4))
            item_tf = item_tb.text_frame
            item_tf.text = item
            item_p = item_tf.paragraphs[0]
            item_p.font.size = Pt(12)
            item_p.font.color.rgb = DARK_TEXT
            item_y += Inches(0.62)

    # Source bar
    src_bar = add_rect(slide, 0, Inches(6.9), W, Inches(0.6), DARK_GREEN)
    src_tb = slide.shapes.add_textbox(Inches(0.4), Inches(6.95), Inches(12), Inches(0.45))
    src_tf = src_tb.text_frame
    src_tf.text = "Source: Nation Africa (2024), GAFSP Fund (2019), Twiga Foods Research"
    src_p = src_tf.paragraphs[0]
    src_p.font.size = Pt(11)
    src_p.font.italic = True
    src_p.font.color.rgb = LIGHT_GREEN


# ── Slide 6: User Personas ───────────────────────────────────────────────────

def slide6(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, WHITE)
    add_header_bar(slide, "User Personas", prs)

    personas = [
        ("MW", DARK_GREEN, "Mary Wanjiku, 42", "Smallholder Farmer \u2013 Nakuru",
         "Sells through brokers who underpay her. Wants fair prices and reliable buyers.",
         "Tech comfort: Low-Medium"),
        ("JO", BLUE, "James Otieno, 34", "Wholesale Buyer \u2013 Nairobi",
         "Buys from Wakulima Market. Needs consistent quality and direct supplier relationships.",
         "Tech comfort: High"),
        ("AK", BLUE, "Amina Kamau, 28", "Individual Buyer \u2013 Nairobi",
         "Health-conscious professional. Wants fresh, organic, farm-to-table produce.",
         "Tech comfort: Very High"),
    ]

    card_w = Inches(4.0)
    card_h = Inches(5.5)
    gap    = Inches(0.4)
    start_x = Inches(0.4)
    card_y = Inches(1.0)

    for i, (initials, av_color, name, role, quote, tech) in enumerate(personas):
        cx = start_x + i * (card_w + gap)

        # Card
        add_rect(slide, cx, card_y, card_w, card_h, rgb(0xF8, 0xFF, 0xF8), rgb(0xD1, 0xFA, 0xE5))

        # Avatar
        av = add_rect(slide, cx + Inches(1.4), card_y + Inches(0.2), Inches(1.2), Inches(1.2), av_color)
        av_tb = slide.shapes.add_textbox(cx + Inches(1.4), card_y + Inches(0.35), Inches(1.2), Inches(0.8))
        av_tf = av_tb.text_frame
        av_tf.text = initials
        av_p = av_tf.paragraphs[0]
        av_p.font.size = Pt(22)
        av_p.font.bold = True
        av_p.font.color.rgb = WHITE
        av_p.alignment = PP_ALIGN.CENTER

        # Name
        add_text_box(slide, cx + Inches(0.15), card_y + Inches(1.55), card_w - Inches(0.3), Inches(0.45),
                     name, font_size=14, bold=True, color=DARK_TEXT, align=PP_ALIGN.CENTER)

        # Role
        add_text_box(slide, cx + Inches(0.15), card_y + Inches(2.05), card_w - Inches(0.3), Inches(0.35),
                     role, font_size=11, color=MID_GREEN, align=PP_ALIGN.CENTER)

        # Divider
        add_rect(slide, cx + Inches(0.3), card_y + Inches(2.5), card_w - Inches(0.6), Inches(0.03), LIGHT_GREEN)

        # Quote
        add_text_box(slide, cx + Inches(0.15), card_y + Inches(2.65), card_w - Inches(0.3), Inches(1.8),
                     quote, font_size=12, color=DARK_TEXT, italic=True)

        # Tech comfort
        add_text_box(slide, cx + Inches(0.15), card_y + Inches(4.6), card_w - Inches(0.3), Inches(0.4),
                     tech, font_size=11, bold=True, color=DARK_GREEN)


# ── Slide 7: Design Alternatives ─────────────────────────────────────────────

def slide7(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, PALE_GREEN)
    add_header_bar(slide, "Part 3 \u2013 Design Alternatives", prs)

    designs = [
        (MID_GREEN, "Design A: Marketplace Feed",
         "Social-media-inspired scrollable product feed",
         ["\u2713 Familiar to users", "\u2713 Fast purchase path", "\u2717 Image-heavy", "\u2717 Weak for farmers"]),
        (BLUE, "Design B: Dual Dashboard",
         "Role-specific dashboards for farmers & buyers",
         ["\u2713 Farmer workflow first-class", "\u2713 Analytics included", "\u2717 Role-switching complexity"]),
        (PURPLE, "Design C: Farm Directory",
         "Browse farms first, then products",
         ["\u2713 Builds trust", "\u2713 Farm visit central", "\u2717 Harder price comparison"]),
    ]

    card_w = Inches(3.9)
    card_h = Inches(5.5)
    gap    = Inches(0.4)
    start_x = Inches(0.4)
    card_y = Inches(1.0)

    for i, (top_color, title, tagline, points) in enumerate(designs):
        cx = start_x + i * (card_w + gap)

        # Card background
        add_rect(slide, cx, card_y, card_w, card_h, WHITE, rgb(0xE5, 0xE7, 0xEB))

        # Coloured top bar
        add_rect(slide, cx, card_y, card_w, Inches(0.5), top_color)

        # Title
        add_text_box(slide, cx + Inches(0.15), card_y + Inches(0.6), card_w - Inches(0.3), Inches(0.5),
                     title, font_size=15, bold=True, color=DARK_TEXT)

        # Tagline
        add_text_box(slide, cx + Inches(0.15), card_y + Inches(1.15), card_w - Inches(0.3), Inches(0.5),
                     tagline, font_size=12, color=GRAY, italic=True)

        # Divider
        add_rect(slide, cx + Inches(0.15), card_y + Inches(1.75), card_w - Inches(0.3), Inches(0.03), LIGHT_GREEN)

        # Points
        py = card_y + Inches(1.9)
        for pt in points:
            col = MID_GREEN if pt.startswith("\u2713") else RED_TEXT
            add_text_box(slide, cx + Inches(0.15), py, card_w - Inches(0.3), Inches(0.45),
                         pt, font_size=12, color=col)
            py += Inches(0.5)


# ── Slide 8: Design Comparison Table ─────────────────────────────────────────

def slide8(prs):
    from pptx.util import Inches, Pt
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, WHITE)
    add_header_bar(slide, "Design Comparison", prs)

    # Table data
    headers = ["Criterion", "Design A: Feed", "Design B: Dashboard", "Design C: Directory"]
    rows = [
        ("Buyer Learnability",    "High \u2713",   "Medium",      "Medium"),
        ("Farmer Usability",      "Low \u2717",    "High \u2713", "Medium"),
        ("Trust Building",        "Low \u2717",    "Medium",      "High \u2713"),
        ("Farm Visit Support",    "Weak \u2717",   "Moderate",    "Strong \u2713"),
        ("Low-Bandwidth",         "Poor \u2717",   "Good \u2713", "Medium"),
        ("Price Comparison",      "High \u2713",   "High \u2713", "Low \u2717"),
    ]

    # Color coding: green=best, amber=medium, red=worst
    def cell_color(val):
        v = val.lower()
        if "\u2713" in val:
            return GREEN_LIGHT, MID_GREEN
        elif "\u2717" in val:
            return RED_LIGHT, RED_TEXT
        else:
            return AMBER_LIGHT, rgb(0x92, 0x40, 0x00)

    tbl_left = Inches(0.4)
    tbl_top  = Inches(1.0)
    col_widths = [Inches(2.8), Inches(2.9), Inches(3.2), Inches(3.2)]
    row_h = Inches(0.62)

    # Header row
    x = tbl_left
    for ci, hdr in enumerate(headers):
        cell = add_rect(slide, x, tbl_top, col_widths[ci], row_h, DARK_GREEN, DARK_GREEN)
        tb = slide.shapes.add_textbox(x + Inches(0.1), tbl_top + Inches(0.12), col_widths[ci] - Inches(0.2), row_h - Inches(0.15))
        tf = tb.text_frame
        tf.text = hdr
        p = tf.paragraphs[0]
        p.font.size = Pt(13)
        p.font.bold = True
        p.font.color.rgb = WHITE
        x += col_widths[ci]

    # Data rows
    for ri, row in enumerate(rows):
        y = tbl_top + (ri + 1) * row_h
        x = tbl_left
        for ci, val in enumerate(row):
            if ci == 0:
                bg = rgb(0xF3, 0xF4, 0xF6)
                fg = DARK_TEXT
            else:
                bg, fg = cell_color(val)
            add_rect(slide, x, y, col_widths[ci], row_h, bg, rgb(0xD1, 0xD5, 0xDB))
            tb = slide.shapes.add_textbox(x + Inches(0.1), y + Inches(0.12), col_widths[ci] - Inches(0.2), row_h - Inches(0.15))
            tf = tb.text_frame
            tf.text = val
            p = tf.paragraphs[0]
            p.font.size = Pt(12)
            p.font.bold = (ci == 0)
            p.font.color.rgb = fg
            x += col_widths[ci]

    # Footer note
    add_text_box(slide, Inches(0.4), Inches(6.8), Inches(12), Inches(0.45),
                 "Final design will combine strengths of all three alternatives",
                 font_size=13, bold=True, color=MID_GREEN, align=PP_ALIGN.CENTER)


# ── Slide 9: Prototype Overview ──────────────────────────────────────────────

def slide9(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, WHITE)
    add_header_bar(slide, "Clickable Web Prototype", prs)

    screens = [
        "\U0001f3e0 Home / Product Feed",
        "\U0001f5fa\ufe0f Farm Directory (Map View)",
        "\U0001f33e Farm Profile Page",
        "\U0001f345 Product Listing",
        "\U0001f6d2 Cart & Checkout (M-Pesa)",
        "\U0001f4c5 Book Farm Visit",
        "\U0001f9d1\u200d\U0001f33e Farmer Dashboard",
        "\u2795 Add New Listing",
    ]

    # Left side: list
    add_text_box(slide, Inches(0.5), Inches(1.0), Inches(6.5), Inches(0.45),
                 "Prototype Screens", font_size=18, bold=True, color=DARK_GREEN)

    sy = Inches(1.55)
    for screen in screens:
        item_box = add_rect(slide, Inches(0.5), sy, Inches(6.5), Inches(0.55), PALE_GREEN, rgb(0x52, 0xB7, 0x88))
        tb = slide.shapes.add_textbox(Inches(0.7), sy + Inches(0.1), Inches(6.1), Inches(0.4))
        tf = tb.text_frame
        tf.text = screen
        p = tf.paragraphs[0]
        p.font.size = Pt(13)
        p.font.color.rgb = DARK_TEXT
        sy += Inches(0.62)

    # Right side: info box
    info_box = add_rect(slide, Inches(7.5), Inches(1.0), Inches(5.4), Inches(5.8), PALE_GREEN, LIGHT_GREEN)

    add_text_box(slide, Inches(7.7), Inches(1.3), Inches(5.0), Inches(0.5),
                 "Try the Prototype", font_size=20, bold=True, color=DARK_GREEN, align=PP_ALIGN.CENTER)

    add_text_box(slide, Inches(7.7), Inches(2.0), Inches(5.0), Inches(0.45),
                 "html/prototype.html", font_size=16, bold=True, color=MID_GREEN, align=PP_ALIGN.CENTER)

    add_text_box(slide, Inches(7.7), Inches(2.7), Inches(5.0), Inches(0.45),
                 "8 interactive screens", font_size=14, color=DARK_TEXT, align=PP_ALIGN.CENTER)

    add_text_box(slide, Inches(7.7), Inches(3.3), Inches(5.0), Inches(0.45),
                 "Full buyer & farmer journeys", font_size=14, color=DARK_TEXT, align=PP_ALIGN.CENTER)

    # Divider
    add_rect(slide, Inches(8.2), Inches(3.9), Inches(4.0), Inches(0.04), LIGHT_GREEN)

    add_text_box(slide, Inches(7.7), Inches(4.1), Inches(5.0), Inches(1.5),
                 "Navigate through all screens to experience the complete ShambaHub user journey from browsing to checkout.",
                 font_size=12, color=GRAY, align=PP_ALIGN.CENTER)


# ── Slide 10: Project Website ─────────────────────────────────────────────────

def slide10(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, DARK_GREEN)

    # Heading
    add_text_box(slide, Inches(0.5), Inches(0.5), Inches(12.33), Inches(0.9),
                 "Project Website", font_size=44, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    add_text_box(slide, Inches(0.5), Inches(1.5), Inches(12.33), Inches(0.5),
                 "All deliverables accessible from one place",
                 font_size=18, color=LIGHT_GREEN, align=PP_ALIGN.CENTER)

    # Central white box
    box_left = Inches(1.5)
    box_top  = Inches(2.2)
    box_w    = Inches(10.33)
    box_h    = Inches(3.2)
    add_rect(slide, box_left, box_top, box_w, box_h, WHITE, WHITE)

    add_text_box(slide, box_left + Inches(0.3), box_top + Inches(0.25), box_w - Inches(0.6), Inches(0.55),
                 "\U0001f33f ShambaHub \u2013 Group 2 Project Website",
                 font_size=20, bold=True, color=DARK_GREEN, align=PP_ALIGN.CENTER)

    add_text_box(slide, box_left + Inches(0.3), box_top + Inches(0.9), box_w - Inches(0.6), Inches(0.5),
                 "Open: html/index.html",
                 font_size=18, bold=True, color=MID_GREEN, align=PP_ALIGN.CENTER)

    add_text_box(slide, box_left + Inches(0.3), box_top + Inches(1.55), box_w - Inches(0.6), Inches(0.45),
                 "Navigate to: Home \u00b7 Research \u00b7 Design \u00b7 Prototype \u00b7 Team Profiles",
                 font_size=13, color=GRAY, align=PP_ALIGN.CENTER)

    # 3 badge boxes at bottom
    badges = [
        "\u2713 Part 1 \u2013 Project Website",
        "\u2713 Part 2 \u2013 Research Report",
        "\u2713 Part 3 \u2013 Design Alternatives",
    ]
    badge_w = Inches(3.6)
    badge_h = Inches(0.65)
    badge_y = Inches(5.8)
    badge_gap = Inches(0.4)
    badge_start = Inches(0.9)

    for bi, badge_text in enumerate(badges):
        bx = badge_start + bi * (badge_w + badge_gap)
        add_rect(slide, bx, badge_y, badge_w, badge_h, WHITE, WHITE)
        add_text_box(slide, bx + Inches(0.1), badge_y + Inches(0.1), badge_w - Inches(0.2), badge_h - Inches(0.2),
                     badge_text, font_size=13, bold=True, color=DARK_GREEN, align=PP_ALIGN.CENTER)


# ── Slide 11: Thank You ───────────────────────────────────────────────────────

def slide11(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, DARK_GREEN)

    # Decorative bar at bottom
    add_rect(slide, 0, Inches(6.8), W, Inches(0.18), LIGHT_GREEN)

    # Thank You
    add_text_box(slide, Inches(0.5), Inches(1.5), Inches(12.33), Inches(1.5),
                 "Thank You", font_size=72, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    # Subtitle
    add_text_box(slide, Inches(0.5), Inches(3.2), Inches(12.33), Inches(0.7),
                 "ShambaHub \u2013 Connecting Farmers & Buyers",
                 font_size=24, color=LIGHT_GREEN, align=PP_ALIGN.CENTER)

    # Group info
    add_text_box(slide, Inches(0.5), Inches(4.1), Inches(12.33), Inches(0.55),
                 "Group 2  |  BIT 2305 Human Computer Interface  |  2026",
                 font_size=16, color=WHITE, align=PP_ALIGN.CENTER)


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    os.makedirs("docs", exist_ok=True)

    prs = Presentation()
    prs.slide_width  = Inches(13.33)
    prs.slide_height = Inches(7.5)

    slide1(prs)
    slide2(prs)
    slide3(prs)
    slide4(prs)
    slide5(prs)
    slide6(prs)
    slide7(prs)
    slide8(prs)
    slide9(prs)
    slide10(prs)
    slide11(prs)

    out_path = "docs/ShambaHub_Presentation.pptx"
    prs.save(out_path)
    print(f"Done! Saved to {out_path}")


if __name__ == "__main__":
    main()
