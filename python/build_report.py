"""
build_report.py
Generates docs/ShambaHub_Report.docx — a professional Word document report
for the ShambaHub HCI Group Project (Parts 1, 2, and 3).
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

# ── Colour constants ──────────────────────────────────────────────────────────
DARK_GREEN   = RGBColor(27,  67,  50)   # headings 1
MID_GREEN    = RGBColor(45, 106,  79)   # headings 2
LIGHT_GREEN  = RGBColor(82, 183, 136)   # headings 3
BLACK        = RGBColor(0,   0,   0)
WHITE        = RGBColor(255, 255, 255)

HEX_DARK_GREEN  = "1B4332"
HEX_MID_GREEN   = "2D6A4F"
HEX_LIGHT_GREEN = "52B788"
HEX_HEADER_BG   = "1B4332"


# ── Low-level XML helpers ─────────────────────────────────────────────────────

def _set_cell_background(cell, hex_color: str):
    """Fill a table cell background with a solid colour."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  hex_color)
    tcPr.append(shd)


def _add_page_number_footer(doc: Document):
    """Insert 'Page X of Y' centred in the footer of every section."""
    section = doc.sections[0]
    footer  = section.footer
    para    = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.clear()

    run = para.add_run("Page ")
    run.font.name = "Calibri"
    run.font.size = Pt(9)

    # PAGE field
    fld = OxmlElement("w:fldChar")
    fld.set(qn("w:fldCharType"), "begin")
    run._r.append(fld)
    instr = OxmlElement("w:instrText")
    instr.text = " PAGE "
    run._r.append(instr)
    fld2 = OxmlElement("w:fldChar")
    fld2.set(qn("w:fldCharType"), "end")
    run._r.append(fld2)

    run2 = para.add_run(" of ")
    run2.font.name = "Calibri"
    run2.font.size = Pt(9)

    # NUMPAGES field
    run3 = para.add_run()
    run3.font.name = "Calibri"
    run3.font.size = Pt(9)
    fld3 = OxmlElement("w:fldChar")
    fld3.set(qn("w:fldCharType"), "begin")
    run3._r.append(fld3)
    instr2 = OxmlElement("w:instrText")
    instr2.text = " NUMPAGES "
    run3._r.append(instr2)
    fld4 = OxmlElement("w:fldChar")
    fld4.set(qn("w:fldCharType"), "end")
    run3._r.append(fld4)


def _add_horizontal_rule(doc: Document):
    """Add a thin dark-green bottom-border paragraph as a visual divider."""
    p    = doc.add_paragraph()
    pPr  = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bot  = OxmlElement("w:bottom")
    bot.set(qn("w:val"),   "single")
    bot.set(qn("w:sz"),    "6")
    bot.set(qn("w:space"), "1")
    bot.set(qn("w:color"), HEX_DARK_GREEN)
    pBdr.append(bot)
    pPr.append(pBdr)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(6)
    return p


# ── Style helpers ─────────────────────────────────────────────────────────────

def _apply_body_fmt(para, size=11):
    """Apply standard body-text formatting to a paragraph."""
    fmt = para.paragraph_format
    fmt.space_after  = Pt(6)
    fmt.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    fmt.line_spacing = 1.15
    for run in para.runs:
        run.font.name  = "Calibri"
        run.font.size  = Pt(size)
        run.font.color.rgb = BLACK


def _body(doc: Document, text: str, size=11) -> object:
    """Add a body paragraph and return it."""
    p = doc.add_paragraph(text)
    _apply_body_fmt(p, size)
    return p


def _h1(doc: Document, text: str):
    p = doc.add_paragraph(text, style="Heading 1")
    run = p.runs[0]
    run.font.name  = "Calibri"
    run.font.size  = Pt(18)
    run.font.bold  = True
    run.font.color.rgb = DARK_GREEN
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after  = Pt(6)
    return p


def _h2(doc: Document, text: str):
    p = doc.add_paragraph(text, style="Heading 2")
    run = p.runs[0]
    run.font.name  = "Calibri"
    run.font.size  = Pt(14)
    run.font.bold  = True
    run.font.color.rgb = MID_GREEN
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after  = Pt(4)
    return p


def _h3(doc: Document, text: str):
    p = doc.add_paragraph(text, style="Heading 3")
    run = p.runs[0]
    run.font.name  = "Calibri"
    run.font.size  = Pt(12)
    run.font.bold  = True
    run.font.color.rgb = LIGHT_GREEN
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after  = Pt(2)
    return p


def _bullet(doc: Document, text: str):
    p = doc.add_paragraph(text, style="List Bullet")
    p.paragraph_format.space_after = Pt(3)
    for run in p.runs:
        run.font.name = "Calibri"
        run.font.size = Pt(11)
    return p


def _numbered(doc: Document, text: str):
    p = doc.add_paragraph(text, style="List Number")
    p.paragraph_format.space_after = Pt(3)
    for run in p.runs:
        run.font.name = "Calibri"
        run.font.size = Pt(11)
    return p


def _blank(doc: Document):
    p = doc.add_paragraph("")
    p.paragraph_format.space_after  = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    return p


# ── Table helpers ─────────────────────────────────────────────────────────────

def _make_table(doc: Document, headers: list, rows: list,
                col_widths=None, header_bg=HEX_HEADER_BG):
    """
    Create a styled table with a dark-green header row.
    headers  : list of column header strings
    rows     : list of lists (row data)
    col_widths: list of Inches() values (optional)
    """
    ncols = len(headers)
    table = doc.add_table(rows=1 + len(rows), cols=ncols)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Optional column widths
    if col_widths:
        for i, w in enumerate(col_widths):
            for cell in table.columns[i].cells:
                cell.width = w

    # Header row
    hdr_cells = table.rows[0].cells
    for i, h in enumerate(headers):
        _set_cell_background(hdr_cells[i], header_bg)
        p   = hdr_cells[i].paragraphs[0]
        p.clear()
        run = p.add_run(h)
        run.font.name  = "Calibri"
        run.font.size  = Pt(10)
        run.font.bold  = True
        run.font.color.rgb = WHITE
        p.paragraph_format.space_after  = Pt(2)
        p.paragraph_format.space_before = Pt(2)

    # Data rows
    for r_idx, row_data in enumerate(rows):
        row_cells = table.rows[r_idx + 1].cells
        for c_idx, cell_text in enumerate(row_data):
            p   = row_cells[c_idx].paragraphs[0]
            p.clear()
            run = p.add_run(str(cell_text))
            run.font.name = "Calibri"
            run.font.size = Pt(10)
            p.paragraph_format.space_after  = Pt(2)
            p.paragraph_format.space_before = Pt(2)

    return table


def _make_borderless_table(doc: Document, rows: list):
    """Create a borderless, centred table (used for cover page team list)."""
    ncols = 2
    table = doc.add_table(rows=len(rows), cols=ncols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    # Remove all borders
    tbl  = table._tbl
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    tblBorders = OxmlElement("w:tblBorders")
    for side in ("top","left","bottom","right","insideH","insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"),   "none")
        el.set(qn("w:sz"),    "0")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "auto")
        tblBorders.append(el)
    tblPr.append(tblBorders)

    for r_idx, (name, reg) in enumerate(rows):
        cells = table.rows[r_idx].cells
        for c_idx, txt in enumerate([name, reg]):
            p   = cells[c_idx].paragraphs[0]
            p.clear()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(txt)
            run.font.name = "Calibri"
            run.font.size = Pt(11)
    return table



# ═════════════════════════════════════════════════════════════════════════════
# MAIN BUILD FUNCTION
# ═════════════════════════════════════════════════════════════════════════════

def build_report():
    doc = Document()

    # ── Page setup ────────────────────────────────────────────────────────────
    section = doc.sections[0]
    section.page_width  = Cm(21.0)   # A4
    section.page_height = Cm(29.7)
    section.left_margin   = Inches(1)
    section.right_margin  = Inches(1)
    section.top_margin    = Inches(1)
    section.bottom_margin = Inches(1)

    # Footer with page numbers
    _add_page_number_footer(doc)

    # ── Default Normal style ──────────────────────────────────────────────────
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)

    # =========================================================================
    # COVER PAGE
    # =========================================================================

    # Title
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_before = Pt(72)
    title_p.paragraph_format.space_after  = Pt(6)
    tr = title_p.add_run("ShambaHub")
    tr.font.name  = "Calibri"
    tr.font.size  = Pt(36)
    tr.font.bold  = True
    tr.font.color.rgb = DARK_GREEN

    # Subtitle
    sub_p = doc.add_paragraph()
    sub_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub_p.paragraph_format.space_after = Pt(18)
    sr = sub_p.add_run("Connecting Kenyan Farmers Directly with Buyers")
    sr.font.name   = "Calibri"
    sr.font.size   = Pt(16)
    sr.font.italic = True
    sr.font.color.rgb = LIGHT_GREEN

    _blank(doc)

    for line in ["BIT 2305 \u2013 Human Computer Interface",
                 "Group Project Report",
                 "2026"]:
        p = doc.add_paragraph(line)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(2)
        for run in p.runs:
            run.font.name = "Calibri"
            run.font.size = Pt(13)

    _blank(doc)

    grp_p = doc.add_paragraph()
    grp_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    grp_p.paragraph_format.space_after = Pt(12)
    gr = grp_p.add_run("Group 2")
    gr.font.name  = "Calibri"
    gr.font.size  = Pt(12)
    gr.font.bold  = True

    # Team members borderless table
    team = [
        ("Judy Natasha Wambui Gachanja", "SCT222-0134/2023"),
        ("Telvin Mwatha Kahiu",          "SCT222-0171/2023"),
        ("Derrick Kungu Irungu",         "SCT222-0336/2023"),
        ("Benedict Kiswili Kyalo",       "SCT222-0149/2023"),
        ("Alex Njuguna",                 "SCT222-0348/2023"),
    ]
    _make_borderless_table(doc, team)

    # Page break after cover
    doc.add_page_break()

    # Horizontal rule (after cover, before TOC)
    _add_horizontal_rule(doc)

    # =========================================================================
    # TABLE OF CONTENTS
    # =========================================================================

    _h1(doc, "Table of Contents")

    toc_entries = [
        ("1.", "Introduction", "3"),
        ("2.", "Part 1 \u2013 Project Website", "3"),
        ("3.", "Part 2 \u2013 Problem Domain Research", "4"),
        ("",   "    3.1 System Overview", "4"),
        ("",   "    3.2 User Analysis & Personas", "4"),
        ("",   "    3.3 Task Analysis", "6"),
        ("",   "    3.4 Task Environment", "7"),
        ("",   "    3.5 Existing Systems Analysis", "7"),
        ("",   "    3.6 Usability Criteria", "8"),
        ("4.", "Part 3 \u2013 Design Alternatives", "9"),
        ("",   "    4.1 Design A: The Marketplace Feed", "9"),
        ("",   "    4.2 Design B: The Dual Dashboard", "10"),
        ("",   "    4.3 Design C: The Farm Directory", "11"),
        ("",   "    4.4 Design Comparison", "12"),
        ("5.", "Conclusion", "13"),
        ("6.", "References", "13"),
    ]

    for num, entry, page in toc_entries:
        p = doc.add_paragraph()
        p.paragraph_format.space_after  = Pt(3)
        p.paragraph_format.space_before = Pt(0)
        # Build dots
        label = f"{num} {entry}".strip() if num else entry
        dots  = " " + ("." * max(4, 60 - len(label))) + " "
        run1 = p.add_run(label)
        run1.font.name = "Calibri"
        run1.font.size = Pt(11)
        run2 = p.add_run(dots)
        run2.font.name = "Calibri"
        run2.font.size = Pt(11)
        run3 = p.add_run(page)
        run3.font.name = "Calibri"
        run3.font.size = Pt(11)

    doc.add_page_break()

    # =========================================================================
    # SECTION 1 – INTRODUCTION
    # =========================================================================

    _h1(doc, "1. Introduction")
    _body(doc,
        "This report documents the Human Computer Interface (HCI) group project undertaken by Group 2 "
        "as part of the BIT 2305 course. The project, named ShambaHub, is a digital marketplace platform "
        "designed to connect farmers in Kenya and East Africa directly with buyers \u2014 eliminating "
        "exploitative middlemen and reducing post-harvest losses. This report covers Parts 1 through 3 of "
        "the project: the project website, problem domain research, and design alternatives.")

    # =========================================================================
    # SECTION 2 – PART 1: PROJECT WEBSITE
    # =========================================================================

    _h1(doc, "2. Part 1 \u2013 Project Website")
    _body(doc,
        "The first deliverable of this project is the ShambaHub project website, which serves as the "
        "central hub for all project materials and deliverables. The website was built using HTML, CSS, "
        "and JavaScript and is fully responsive for both desktop and mobile devices.")

    _h2(doc, "2.1 Business Description")
    _body(doc,
        "ShambaHub is a digital marketplace platform connecting smallholder and large-scale farmers in "
        "Kenya and East Africa directly with individual and wholesale buyers. The platform enables farmers "
        "to list their harvests and livestock for sale, while buyers can browse listings, place orders, "
        "make payments via M-Pesa, and schedule physical farm visits to inspect and collect produce. "
        "By eliminating exploitative middlemen and providing transparent pricing, ShambaHub aims to "
        "increase farmer income, reduce post-harvest losses, and give buyers access to fresher, fairly "
        "priced agricultural products.")

    _h2(doc, "2.2 Team Members")
    _body(doc,
        "The project was undertaken by a team of five Bachelor of Business Computing (BBC) Year 3.2 students:")

    team_full_headers = ["Name", "Registration No.", "Email", "Role/Interests"]
    team_full_rows = [
        ["Judy Natasha Wambui Gachanja", "SCT222-0134/2023",
         "natasha.judy@students.jkuat.ac.ke",       "AI & Data Enthusiast, Project Management"],
        ["Telvin Mwatha Kahiu",          "SCT222-0171/2023",
         "telvin.kahiu@students.jkuat.ac.ke",        "Software Developer, Farmer"],
        ["Derrick Kungu Irungu",         "SCT222-0336/2023",
         "derrick.irungu@students.jkuat.ac.ke",      "Tech Enthusiast, Gamer"],
        ["Benedict Kiswili Kyalo",       "SCT222-0149/2023",
         "benedict.kyalo@students.jkuat.ac.ke",      "Professional Gamer, DJ, Footballer"],
        ["Alex Njuguna",                 "SCT222-0348/2023",
         "alex.wanjiru2023@students.jkuat.ac.ke",    "Entrepreneur, Professional Cyclist"],
    ]
    _make_table(doc, team_full_headers, team_full_rows,
                col_widths=[Inches(1.8), Inches(1.4), Inches(2.4), Inches(2.0)])

    _h2(doc, "2.3 Website Structure")
    _body(doc, "The project website consists of four main pages:")
    for item in [
        "Home Page (index.html) \u2013 Team identity, business overview, and links to all deliverables",
        "Research Page (part2.html) \u2013 Full Part 2 contextual research report",
        "Design Page (part3.html) \u2013 Part 3 design alternatives with mockups and rationale",
        "Prototype Page (prototype.html) \u2013 Clickable 8-screen web prototype of the ShambaHub application",
        "Team Profile Pages \u2013 Individual profile pages for each team member",
    ]:
        _bullet(doc, item)


    # =========================================================================
    # SECTION 3 – PART 2: PROBLEM DOMAIN RESEARCH
    # =========================================================================

    _h1(doc, "3. Part 2 \u2013 Problem Domain Research")
    _body(doc,
        "The goal of Part 2 was to deeply understand the problem being addressed, identify the pertinent "
        "users, and analyse the constraints and issues involved. This section presents the findings of the "
        "contextual research conducted by the team.")

    # 3.1 System Overview
    _h2(doc, "3.1 System Overview")
    _body(doc,
        "ShambaHub is a dual-sided digital marketplace platform designed to directly connect farmers in "
        "Kenya and East Africa with buyers \u2014 both individual consumers and wholesale purchasers. "
        "The platform allows farmers to list their harvests (crops, vegetables, fruits, grains) and "
        "livestock for sale, while buyers can browse listings, place orders, make payments, and schedule "
        "physical farm visits.")
    _body(doc,
        "The need for ShambaHub arises from a persistent structural problem in Kenyan agriculture: "
        "smallholder farmers, who produce the majority of the country\u2019s food, are systematically "
        "disadvantaged by a fragmented supply chain dominated by exploitative middlemen (brokers). "
        "According to research by Nation Africa (2024), Kenya loses approximately 40% of its agricultural "
        "output \u2014 worth over $500 million annually \u2014 to post-harvest losses, largely driven by "
        "farmers\u2019 inability to access markets quickly and at fair prices.")

    _h3(doc, "Core Value Proposition")
    for item in [
        "Farmers earn more by selling directly \u2014 no broker commissions",
        "Buyers get fresher produce at fairer prices",
        "Farm visit feature builds trust and transparency",
        "Reduces post-harvest losses through faster market access",
    ]:
        _bullet(doc, item)

    # 3.2 User Analysis & Personas
    _h2(doc, "3.2 User Analysis & Personas")
    _h3(doc, "3.2.1 User Groups")
    _body(doc, "Four primary user groups were identified:")

    ug_headers = ["User Group", "Characteristics", "Key Needs"]
    ug_rows = [
        ["Smallholder Farmers",
         "Own 0.5\u20135 acres; limited digital literacy; rural areas (Rift Valley, Central, Western Kenya); sell through brokers",
         "Fair prices, reliable buyers, market access"],
        ["Large-Scale Farmers",
         "Own 10+ acres; more digitally literate; produce in bulk",
         "Wholesale buyers, bulk order management, export opportunities"],
        ["Individual Buyers",
         "Urban middle-class; Nairobi, Mombasa, Kisumu; health-conscious",
         "Fresh produce, farm transparency, farm visits"],
        ["Wholesale Buyers",
         "Supermarkets, restaurants, hotels; need large volumes",
         "Consistent supply, quality guarantees, direct supplier relationships"],
    ]
    _make_table(doc, ug_headers, ug_rows,
                col_widths=[Inches(1.5), Inches(3.2), Inches(2.9)])

    _h3(doc, "3.2.2 Personas")
    _body(doc, "Three detailed personas were developed to represent the key user groups:")

    # Persona 1
    p1 = doc.add_paragraph()
    p1.paragraph_format.space_after = Pt(2)
    r1b = p1.add_run("Mary Wanjiku, 42 \u2013 Smallholder Farmer, Nakuru")
    r1b.font.name = "Calibri"; r1b.font.size = Pt(11); r1b.font.bold = True
    _body(doc,
        "Background: Mary grows maize and tomatoes on 2 acres in Nakuru. She currently sells through a "
        "local broker who pays her 30% below market price. She owns a basic Android smartphone and uses "
        "WhatsApp. Goals: Sell produce at fair prices, find reliable buyers, reduce waste from unsold "
        "stock. Frustrations: Brokers underpay her; she has no way to know the real market price; produce "
        "rots when she cannot find buyers fast enough. Tech comfort: Low-medium.")

    # Persona 2
    p2 = doc.add_paragraph()
    p2.paragraph_format.space_after = Pt(2)
    r2b = p2.add_run("James Otieno, 34 \u2013 Wholesale Buyer, Nairobi")
    r2b.font.name = "Calibri"; r2b.font.size = Pt(11); r2b.font.bold = True
    _body(doc,
        "Background: James manages procurement for a mid-sized restaurant chain in Nairobi. He currently "
        "buys from Wakulima Market but faces inconsistent quality and pricing. Goals: Find reliable, "
        "consistent suppliers; negotiate bulk prices; ensure produce quality before purchase. "
        "Frustrations: Inconsistent quality from market vendors; no direct relationship with farmers; "
        "difficulty verifying freshness. Tech comfort: High.")

    # Persona 3
    p3 = doc.add_paragraph()
    p3.paragraph_format.space_after = Pt(2)
    r3b = p3.add_run("Amina Kamau, 28 \u2013 Individual Buyer, Nairobi")
    r3b.font.name = "Calibri"; r3b.font.size = Pt(11); r3b.font.bold = True
    _body(doc,
        "Background: Amina is a young professional in Westlands, Nairobi. She is health-conscious and "
        "prefers organic, fresh produce. She shops online regularly. Goals: Buy fresh, organic produce "
        "directly from farms; know where her food comes from; possibly visit a farm. Frustrations: "
        "Supermarket produce is often old; no transparency about farming practices; limited organic "
        "options. Tech comfort: Very high.")

    # 3.3 Task Analysis
    _h2(doc, "3.3 Task Analysis")
    _h3(doc, "3.3.1 Key Tasks by User Type")
    _body(doc,
        "The following table summarises the key tasks performed by each user type on the ShambaHub platform:")

    task_headers = ["Task", "Farmer", "Individual Buyer", "Wholesale Buyer"]
    task_rows = [
        ["Register / Create profile",           "\u2713", "\u2713", "\u2713"],
        ["List produce / livestock for sale",   "\u2713", "\u2013", "\u2013"],
        ["Browse product listings",             "\u2013", "\u2713", "\u2713"],
        ["Search and filter products",          "\u2013", "\u2713", "\u2713"],
        ["View farmer profile & farm details",  "\u2013", "\u2713", "\u2713"],
        ["Place an order",                      "\u2013", "\u2713", "\u2713"],
        ["Make payment (M-Pesa / card)",        "\u2013", "\u2713", "\u2713"],
        ["Schedule a farm visit",               "\u2713", "\u2713", "\u2713"],
        ["Manage orders (accept/reject)",       "\u2713", "\u2013", "\u2013"],
        ["Track order status",                  "\u2713", "\u2713", "\u2713"],
        ["Leave feedback / review",             "\u2013", "\u2713", "\u2713"],
        ["Chat / message counterpart",          "\u2713", "\u2713", "\u2713"],
        ["View price trends / analytics",       "\u2713", "\u2013", "\u2713"],
    ]
    _make_table(doc, task_headers, task_rows,
                col_widths=[Inches(3.0), Inches(1.0), Inches(1.5), Inches(1.5)])

    _h3(doc, "3.3.2 Structured Task Analysis \u2013 Placing an Order (Buyer)")
    for item in [
        "Search for product \u2013 Enter product name or browse category (crops, livestock, dairy)",
        "Filter results \u2013 Filter by location, price range, quantity available, farm rating",
        "View listing \u2013 Read product description, view photos, check farmer profile and reviews",
        "Select quantity & delivery option \u2013 Choose quantity, select delivery or farm pickup, choose date",
        "Checkout & pay \u2013 Review order summary, pay via M-Pesa or card",
        "Track order \u2013 Receive confirmation, track status, get notified on dispatch",
    ]:
        _numbered(doc, item)

    # 3.4 Task Environment
    _h2(doc, "3.4 Task Environment")
    env_headers = ["Environment Type", "Description"]
    env_rows = [
        ["Physical Environment",
         "Farmers often use the platform outdoors on basic Android smartphones. Buyers typically use it "
         "indoors on smartphones or laptops. Connectivity may be intermittent in rural areas (2G/3G)."],
        ["Technical Environment",
         "The platform must work on both mobile and desktop browsers. It must be lightweight for "
         "low-bandwidth connections. M-Pesa integration is essential as it is the dominant payment method in Kenya."],
        ["Social Environment",
         "Trust is a critical factor in Kenyan agricultural commerce. The farm visit feature directly "
         "addresses the social trust gap between buyers and farmers."],
        ["Organizational Context",
         "ShambaHub operates within Kenya\u2019s agricultural ecosystem, including the Ministry of "
         "Agriculture, farmer cooperatives (SACCOs), and Safaricom M-Pesa infrastructure."],
    ]
    _make_table(doc, env_headers, env_rows,
                col_widths=[Inches(1.8), Inches(5.7)])

    # 3.5 Existing Systems Analysis
    _h2(doc, "3.5 Existing Systems Analysis")
    _body(doc, "The following existing systems were analysed to identify gaps that ShambaHub addresses:")

    sys_headers = ["System", "Type", "Advantages", "Deficiencies"]
    sys_rows = [
        ["Jumia Kenya",
         "General E-commerce",
         "Large user base; established payment infrastructure; mobile-friendly",
         "Not agriculture-specific; high seller fees; no farm visit feature; history of financial losses"],
        ["Twiga Foods",
         "B2B Agricultural Supply Chain",
         "Fair transparent pricing; pays farmers within 24 hours; reduces post-harvest losses",
         "B2B only \u2014 no direct consumer access; acts as intermediary; no farm visit feature"],
        ["WhatsApp Groups",
         "Informal Communication",
         "Widely used; free; enables direct communication",
         "No structured listings; no payment integration; no order tracking; limited reach"],
        ["Wakulima Market",
         "Traditional Wholesale Market",
         "Established trading hub; buyers can inspect produce; immediate transactions",
         "Farmers must transport produce at own cost; broker-dominated; no price transparency"],
    ]
    _make_table(doc, sys_headers, sys_rows,
                col_widths=[Inches(1.3), Inches(1.5), Inches(2.2), Inches(2.5)])

    _h3(doc, "Gap Analysis")
    _body(doc,
        "No existing platform combines: (1) a direct farmer-to-buyer marketplace, (2) livestock and crop "
        "listings, (3) farm visit scheduling, (4) M-Pesa payment integration, and (5) a recommendation "
        "and feedback system \u2014 all in one accessible, agriculture-specific platform for Kenya and "
        "East Africa.")

    # 3.6 Usability Criteria
    _h2(doc, "3.6 Usability Criteria")
    _body(doc,
        "The following usability criteria were established to guide the design and evaluation of ShambaHub:")

    uc_headers = ["Criterion", "Description"]
    uc_rows = [
        ["UC1 \u2013 Learnability",
         "A first-time farmer with basic smartphone skills should be able to create a listing within "
         "5 minutes without external help."],
        ["UC2 \u2013 Efficiency",
         "A returning buyer should be able to find a product, place an order, and pay in under 3 minutes."],
        ["UC3 \u2013 Error Prevention",
         "The system should prevent common errors and provide clear, actionable error messages in both "
         "English and Swahili."],
        ["UC4 \u2013 Accessibility",
         "The platform must be usable on low-end Android devices with 2G/3G connectivity. Pages should "
         "load in under 5 seconds on a 3G connection."],
        ["UC5 \u2013 Trust & Transparency",
         "Buyers must be able to view verified farmer profiles, farm photos, and authentic reviews before "
         "placing an order."],
        ["UC6 \u2013 Satisfaction",
         "At least 80% of test users should rate the platform as \u201ceasy to use\u201d or \u201cvery "
         "easy to use\u201d in post-task surveys."],
        ["UC7 \u2013 Farm Visit Flow",
         "The farm visit booking flow must be completable in under 4 taps/clicks."],
    ]
    _make_table(doc, uc_headers, uc_rows,
                col_widths=[Inches(1.8), Inches(5.7)])


    # =========================================================================
    # SECTION 4 – PART 3: DESIGN ALTERNATIVES
    # =========================================================================

    _h1(doc, "4. Part 3 \u2013 Design Alternatives")
    _body(doc,
        "Based on the user analysis and task analysis from Part 2, three distinct design directions were "
        "explored for ShambaHub. Each alternative addresses the same core problem \u2014 connecting "
        "farmers and buyers \u2014 but takes a different approach to information architecture, navigation, "
        "and visual hierarchy.")

    # 4.1 Design A
    _h2(doc, "4.1 Design A: The Marketplace Feed")
    _body(doc,
        "Rationale: This design draws inspiration from familiar social media and e-commerce apps "
        "(Instagram, Jumia) that Kenyan urban users already know. The homepage presents a scrollable "
        "card-based feed of product listings, each showing a photo, price, farmer name, and location.")

    _h3(doc, "Key Features")
    for item in [
        "Scrollable product feed on homepage",
        "Card-based listings with large product photos",
        "Bottom navigation bar (mobile-first)",
        "Quick-add to cart from feed",
        "Stories-style \u2018Farm of the Day\u2019 feature",
        "Search bar always visible at top",
    ]:
        _bullet(doc, item)

    _h3(doc, "Strengths")
    for item in [
        "Highly familiar to smartphone users",
        "Visually engaging \u2014 encourages browsing",
        "Fast path from discovery to purchase",
    ]:
        _bullet(doc, item)

    _h3(doc, "Weaknesses")
    for item in [
        "Less suitable for farmers listing produce (complex form flow)",
        "Feed can feel overwhelming with many listings",
        "Not optimised for low-bandwidth connections (image-heavy)",
    ]:
        _bullet(doc, item)

    _h3(doc, "Scenario: Amina Orders Tomatoes")
    _body(doc,
        "Amina opens ShambaHub on her phone during her lunch break. She scrolls the feed and sees a "
        "listing for fresh tomatoes from Mary\u2019s farm in Nakuru. She taps the card, reads the "
        "description and reviews, and taps \u2018Add to Cart.\u2019 She selects 5kg, chooses delivery "
        "to Westlands, and pays via M-Pesa. She receives a confirmation SMS and can track her order "
        "in the app.")

    _h3(doc, "User Assessment")
    _body(doc,
        "Informal testing with 3 potential users (2 buyers, 1 farmer) showed that buyers found the feed "
        "intuitive and engaging. However, the farmer tester found the listing creation process buried "
        "under the buyer-centric interface. One buyer noted the image-heavy design might be slow on "
        "their data plan.")

    # 4.2 Design B
    _h2(doc, "4.2 Design B: The Dual Dashboard")
    _body(doc,
        "Rationale: This design recognises that farmers and buyers have fundamentally different workflows "
        "and mental models. Rather than a single unified interface, Design B presents a role-selection "
        "screen at login, then routes users to a tailored dashboard. The farmer dashboard is "
        "management-focused; the buyer dashboard is discovery-focused.")

    _h3(doc, "Key Features")
    for item in [
        "Role selection at onboarding (Farmer / Buyer)",
        "Farmer dashboard: listing management, order inbox, farm visit calendar, earnings analytics",
        "Buyer dashboard: product search, saved farms, order history, visit scheduler",
        "Sidebar navigation on desktop; tab bar on mobile",
        "Shared messaging system between roles",
    ]:
        _bullet(doc, item)

    _h3(doc, "Strengths")
    for item in [
        "Each user sees only what is relevant to them \u2014 reduces cognitive load",
        "Farmer workflow is first-class, not an afterthought",
        "Analytics dashboard helps farmers understand pricing trends",
    ]:
        _bullet(doc, item)

    _h3(doc, "Weaknesses")
    for item in [
        "Users who are both farmers and buyers must switch roles",
        "More complex to build and maintain two separate UIs",
        "Role selection at onboarding may confuse new users",
    ]:
        _bullet(doc, item)

    _h3(doc, "Scenario: Mary Lists Her Tomatoes")
    _body(doc,
        "Mary logs into ShambaHub as a Farmer. Her dashboard shows her active listings and 3 pending "
        "orders. She taps \u2018+ Add New Listing,\u2019 fills in the product name, quantity, price, "
        "and uploads two photos. She sets her availability for farm visits on weekends. The listing goes "
        "live and she receives a notification when the first buyer places an order.")

    _h3(doc, "User Assessment")
    _body(doc,
        "The farmer tester strongly preferred this design, saying \u2018I can see everything I need in "
        "one place.\u2019 Buyer testers appreciated the clean, focused interface. The analytics feature "
        "was highlighted as a standout \u2014 farmers said knowing market prices would help them set "
        "competitive prices.")

    # 4.3 Design C
    _h2(doc, "4.3 Design C: The Farm Directory")
    _body(doc,
        "Rationale: Research from Part 2 showed that trust is the primary barrier to adoption for both "
        "farmers and buyers. Design C flips the conventional e-commerce model: instead of browsing "
        "products, users first browse farms. Each farm has a rich profile page with photos, location map, "
        "farmer bio, certifications, and all available produce.")

    _h3(doc, "Key Features")
    for item in [
        "Homepage shows a map and list of nearby farms",
        "Rich farm profile pages (photos, bio, location, reviews)",
        "Products are listed within the farm profile",
        "Prominent \u2018Book a Farm Visit\u2019 button on every farm page",
        "Verified farmer badges (ID-verified, organic-certified)",
        "Buyer can \u2018Follow\u2019 a farm for updates",
    ]:
        _bullet(doc, item)

    _h3(doc, "Strengths")
    for item in [
        "Builds trust \u2014 buyers know exactly who they are buying from",
        "Farm visit feature is central, not hidden",
        "Differentiates ShambaHub from generic marketplaces",
    ]:
        _bullet(doc, item)

    _h3(doc, "Weaknesses")
    for item in [
        "Harder to compare prices across farms for a single product",
        "Requires farms to have rich profiles \u2014 onboarding effort is higher",
        "Less efficient for buyers who just want to quickly order a commodity",
    ]:
        _bullet(doc, item)

    _h3(doc, "Scenario: James Finds a Reliable Supplier")
    _body(doc,
        "James opens ShambaHub and sees a map of farms near Nairobi. He filters for \u2018Verified\u2019 "
        "farms selling tomatoes. He taps on Wanjiku\u2019s Organic Farm, reads her bio, views farm "
        "photos, and checks her 32 reviews. Satisfied, he taps \u2018Book a Farm Visit\u2019 for "
        "Saturday morning. After the visit, he places a recurring weekly order for 50kg of tomatoes "
        "directly through the app.")

    _h3(doc, "User Assessment")
    _body(doc,
        "Wholesale buyer testers responded most positively to this design, particularly the verified "
        "badges and farm photos. The map feature was universally praised. The farmer tester liked the "
        "profile page concept but was concerned about the effort required to set up a rich profile.")

    # 4.4 Design Comparison
    _h2(doc, "4.4 Design Comparison")
    _body(doc,
        "The three designs were evaluated against the usability criteria established in Part 2:")

    cmp_headers = ["Criterion", "Design A: Feed", "Design B: Dashboard", "Design C: Directory"]
    cmp_rows = [
        ["Buyer Learnability",          "High",   "Medium", "Medium"],
        ["Farmer Usability",            "Low",    "High",   "Medium"],
        ["Trust Building",              "Low",    "Medium", "High"],
        ["Farm Visit Support",          "Weak",   "Moderate","Strong"],
        ["Low-Bandwidth Performance",   "Poor",   "Good",   "Medium"],
        ["Price Comparison Ease",       "High",   "High",   "Low"],
    ]
    _make_table(doc, cmp_headers, cmp_rows,
                col_widths=[Inches(2.0), Inches(1.5), Inches(1.8), Inches(2.2)])

    _h3(doc, "Updated Requirements")
    _body(doc,
        "Based on the design exploration and user feedback, the following requirements were updated:")
    for item in [
        "Added: The final design must support both product-first (Design A) and farm-first (Design C) browsing modes.",
        "Added: Farmer and buyer dashboards must be distinct but accessible from a single account.",
        "Revised UC4: Pages must load in under 5 seconds on 3G; images must be lazy-loaded and compressed.",
        "Added UC7: The farm visit booking flow must be completable in under 4 taps/clicks.",
    ]:
        _bullet(doc, item)

    # =========================================================================
    # SECTION 5 – CONCLUSION
    # =========================================================================

    _h1(doc, "5. Conclusion")
    _body(doc,
        "This report has documented the first three parts of the ShambaHub HCI group project. The "
        "problem domain research (Part 2) confirmed that there is a significant gap in the Kenyan "
        "agricultural marketplace \u2014 no existing platform provides a direct, trust-based, "
        "agriculture-specific connection between farmers and buyers with integrated farm visit "
        "scheduling and M-Pesa payments.")
    _body(doc,
        "The three design alternatives explored in Part 3 each address this problem from a different "
        "angle. The final prototype (Part 4, forthcoming) will combine the strengths of all three "
        "designs: the familiar feed-based browsing of Design A, the role-specific dashboards of "
        "Design B, and the trust-building farm profiles of Design C.")

    # =========================================================================
    # SECTION 6 – REFERENCES
    # =========================================================================

    _h1(doc, "6. References")
    refs = [
        "Nation Africa (2024). How tech is ending exploitation, waste. "
        "https://nation.africa/kenya/blogs-opinion/blogs/how-tech-is-ending-exploitation-waste-4984604",

        "GAFSP Fund (2019). Technology Connects Kenyan Smallholders with Market Access. "
        "https://www.gafspfund.org/projects/technology-connects-kenyan-smallholders-market-access",

        "How We Made It In Africa (2024). How Twiga Foods reduces the price of food in Nairobi using technology. "
        "https://www.howwemadeitinafrica.com/how-twiga-foods-reduces-the-price-of-food-in-nairobi-using-technology/68379/",

        "InspiraFarms (2020). Spotlight \u2013 Briefing on African Markets. "
        "https://www.inspirafarms.com/spotlight-1-briefing-on-african-markets/",

        "IntaSend (n.d.). 7 Challenges Facing E-commerce in Kenya. "
        "https://intasend.com/online-businesses/challenges-facing-e-commerce-in-kenya",

        "The Guardian (2016). The rise of internet veg box schemes in sub-Saharan Africa. "
        "https://www.theguardian.com/sustainable-business/2016/feb/11/internet-veg-box-schemes-africa-kenya-rwanda-gambia-farming",

        "ONE.org (2023). A farm-to-fork online delivery service means more profit for Kenya\u2019s farmers. "
        "https://www.one.org/stories/kenya-farmers-online-less-waste-more-profit/",
    ]
    for ref in refs:
        _numbered(doc, ref)

    # =========================================================================
    # SAVE
    # =========================================================================

    out_path = "docs/ShambaHub_Report.docx"
    doc.save(out_path)
    print(f"Done! Saved to {out_path}")


if __name__ == "__main__":
    build_report()
