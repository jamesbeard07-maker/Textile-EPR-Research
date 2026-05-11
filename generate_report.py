"""
Generate Textile EPR Update Report — April–May 2026
Using python-docx with Valpak brand colours and styling.
"""

from docx import Document
from docx.shared import Pt, RGBColor, Cm, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import datetime

# ── Brand colours ──────────────────────────────────────────────────────────────
DARK_BLUE  = RGBColor(0x00, 0x46, 0x64)   # 004664 – Title, H2, H4
BLUE       = RGBColor(0x36, 0x6D, 0xE1)   # 366DE1 – H3, Subheading
GREEN      = RGBColor(0x00, 0xCC, 0x50)   # 00CC50 – H1
BODY_GREY  = RGBColor(0x3C, 0x3C, 0x3C)   # 3C3C3C – Normal
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
ACCENT     = RGBColor(0x00, 0x54, 0x95)   # 005495 – TOC / table headers


def set_run_font(run, name="Montserrat", size_pt=8, bold=False, italic=False,
                 colour: RGBColor = BODY_GREY):
    run.font.name = name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = colour


def add_title(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(text)
    set_run_font(run, name="Montserrat", size_pt=28, bold=True, colour=DARK_BLUE)
    pf = p.paragraph_format
    pf.space_before = Pt(12)
    pf.space_after  = Pt(4)
    return p


def add_subtitle(doc, text):
    p = doc.add_paragraph()
    run = p.add_run(text)
    set_run_font(run, name="Montserrat", size_pt=14, bold=False, colour=BLUE)
    p.paragraph_format.space_after = Pt(18)
    return p


def add_h1(doc, text):
    p = doc.add_paragraph()
    run = p.add_run(text.upper())
    set_run_font(run, name="Montserrat", size_pt=13, bold=True, colour=GREEN)
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after  = Pt(4)
    # bottom border
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "4")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "00CC50")
    pBdr.append(bottom)
    pPr.append(pBdr)
    return p


def add_h2(doc, text):
    p = doc.add_paragraph()
    run = p.add_run(text)
    set_run_font(run, name="Montserrat", size_pt=11, bold=True, colour=DARK_BLUE)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after  = Pt(2)
    return p


def add_h3(doc, text):
    p = doc.add_paragraph()
    run = p.add_run(text)
    set_run_font(run, name="Montserrat", size_pt=9.5, bold=True, italic=False,
                 colour=BLUE)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after  = Pt(2)
    return p


def add_body(doc, text):
    p = doc.add_paragraph()
    run = p.add_run(text)
    set_run_font(run, size_pt=8, colour=BODY_GREY)
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(4)
    return p


def add_field(doc, label, value):
    """Bold label + normal value on same paragraph."""
    p = doc.add_paragraph()
    lbl = p.add_run(label + " ")
    set_run_font(lbl, size_pt=8, bold=True, colour=DARK_BLUE)
    val = p.add_run(value)
    set_run_font(val, size_pt=8, colour=BODY_GREY)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after  = Pt(1)
    return p


def add_bullet(doc, text, level=0):
    p = doc.add_paragraph(style="List Bullet")
    run = p.add_run(text)
    set_run_font(run, size_pt=8, colour=BODY_GREY)
    p.paragraph_format.left_indent = Cm(0.5 + level * 0.5)
    return p


def add_divider(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after  = Pt(4)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "4")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "CCCCCC")
    pBdr.append(bottom)
    pPr.append(pBdr)
    return p


def add_table_row(table, cells_data, header=False):
    row = table.add_row()
    for i, (cell_text, cell_obj) in enumerate(zip(cells_data, row.cells)):
        cell_obj.text = ""
        p = cell_obj.paragraphs[0]
        run = p.add_run(cell_text)
        set_run_font(run, size_pt=7.5,
                     bold=header,
                     colour=WHITE if header else BODY_GREY)
        if header:
            tc = cell_obj._tc
            tcPr = tc.get_or_add_tcPr()
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"), "004664")
            tcPr.append(shd)
    return row


# ──────────────────────────────────────────────────────────────────────────────
# BUILD DOCUMENT
# ──────────────────────────────────────────────────────────────────────────────

doc = Document()

# Page margins
for section in doc.sections:
    section.page_width  = Cm(21)
    section.page_height = Cm(29.7)
    section.left_margin   = Cm(2.5)
    section.right_margin  = Cm(2.5)
    section.top_margin    = Cm(2.0)
    section.bottom_margin = Cm(2.5)

# ── COVER ──────────────────────────────────────────────────────────────────────
add_title(doc, "EPR Legislation Update")
add_title(doc, "Textiles — Global")
add_subtitle(doc, "April – May 2026  |  Prepared 11 May 2026")
add_subtitle(doc, "Produced by Valpak by Reconomy")

doc.add_page_break()

# ── CONTENTS ──────────────────────────────────────────────────────────────────
add_h1(doc, "Contents")
toc_items = [
    ("1", "Executive Summary"),
    ("2", "Europe"),
    ("2.1", "European Union — Revised Waste Framework Directive & ESPR"),
    ("2.2", "Germany"),
    ("2.3", "France"),
    ("2.4", "Spain"),
    ("2.5", "Italy"),
    ("2.6", "Sweden"),
    ("2.7", "Netherlands"),
    ("2.8", "United Kingdom"),
    ("3", "North America"),
    ("3.1", "United States — California (SB 707)"),
    ("3.2", "United States — Other States"),
    ("3.3", "Canada"),
    ("4", "Asia-Pacific"),
    ("4.1", "Australia"),
    ("4.2", "South Korea"),
    ("4.3", "China"),
    ("4.4", "Japan"),
    ("5", "Latin America"),
    ("5.1", "Chile"),
    ("5.2", "Colombia"),
    ("6", "Africa & Middle East"),
    ("6.1", "Kenya"),
    ("6.2", "South Africa"),
    ("6.3", "UAE"),
    ("7", "Upcoming Consultations & Key Deadlines"),
    ("8", "Sources"),
]
for num, title in toc_items:
    p = doc.add_paragraph()
    lbl = p.add_run(f"{num}  ")
    set_run_font(lbl, size_pt=8, bold=True, colour=ACCENT)
    txt = p.add_run(title)
    set_run_font(txt, size_pt=8, colour=ACCENT)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after  = Pt(1)

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# 1. EXECUTIVE SUMMARY
# ══════════════════════════════════════════════════════════════════════════════
add_h1(doc, "1. Executive Summary")
add_body(doc,
    "The past month (April–May 2026) has seen significant momentum across the global textile "
    "EPR landscape. The overarching driver remains the EU's Revised Waste Framework Directive "
    "(Directive 2025/1892, in force October 2025), which mandates operational textile EPR "
    "schemes across all 27 EU Member States by April 2028. Germany published its landmark "
    "Key Points Paper in March 2026 (consultation closed April 24, 2026), Italy is targeting "
    "a Q1/Q2 2026 scheme launch, and Spain is finalising its draft decree for adoption this year."
)
add_body(doc,
    "In North America, California's SB 707 reached full regulatory force on 1 May 2026, "
    "with a producer registration deadline of 1 July 2026. The selection of Landbell USA as "
    "the state's PRO has been challenged by the American Apparel & Footwear Association (AAFA) "
    "on governance grounds — a dispute that remains live as the compliance deadline approaches. "
    "No other US state or Canadian province has enacted textile-specific EPR."
)
add_body(doc,
    "In the Asia-Pacific, Australia's Seamless voluntary scheme continues under review, "
    "with the government signalling a move to mandatory status if uptake stays low. South Korea "
    "and China remain in the early advocacy and piloting phases. Elsewhere, Kenya's broad EPR "
    "regulation (in force May 2025) covers textiles, making it one of the few African nations "
    "with binding obligations in this category. The EU's Ecodesign for Sustainable Products "
    "Regulation (ESPR) adds a parallel pressure point: the ban on destruction of unsold "
    "apparel and footwear for large companies takes effect 19 July 2026."
)

# ══════════════════════════════════════════════════════════════════════════════
# 2. EUROPE
# ══════════════════════════════════════════════════════════════════════════════
add_h1(doc, "2. Europe")

# 2.1 EU-WIDE
add_h2(doc, "2.1 European Union — Revised Waste Framework Directive & ESPR")

add_h3(doc, "Directive 2025/1892 (Revised Waste Framework Directive — Textile EPR)")
add_field(doc, "Status:", "In force — transposition required by 17 June 2027; operational EPR schemes required by 16 April 2028")
add_field(doc, "Timeline:",
    "Oct 16 2025 — Directive enters into force | Jun 17 2027 — Member State transposition deadline | "
    "Apr 16 2028 — EPR schemes must be operational in all Member States")
add_field(doc, "Scope:",
    "Clothing, footwear, household textiles (bedding, curtains, blankets), accessories, hats, bags, "
    "and products containing leather, imitation leather, rubber or plastic if textile-related")
add_field(doc, "Costs:",
    "Fees per product placed on market; eco-modulated based on durability, reparability and recyclability "
    "criteria linked to the ESPR; exact fee levels set by each Member State")
add_field(doc, "Reporting:",
    "Producers must register with a national PRO or approved system and report annual quantities "
    "of products placed on market; PROs report on collection, sorting and recycling performance")
add_field(doc, "System type:",
    "Competitive or monopoly at Member State discretion; France (Refashion) is the existing monopoly model; "
    "most new national schemes expected 2026–2028")
add_field(doc, "Source:", "https://environment.ec.europa.eu/news/revised-waste-framework-directive-enters-force-2025-10-16_en")

add_divider(doc)

add_h3(doc, "ESPR — Unsold Goods Destruction Ban (Apparel & Footwear)")
add_field(doc, "Status:", "Adopted 9 February 2026; takes effect 19 July 2026 for large enterprises; SMEs from 2030")
add_field(doc, "Timeline:", "Feb 9 2026 — Commission adopts measure | Jul 19 2026 — large enterprise compliance date")
add_field(doc, "Scope:",
    "Ban on destruction of unsold apparel, clothing accessories and footwear for large companies. "
    "Brands must disclose on their website: count and weight of items destroyed annually.")
add_field(doc, "Costs:", "Compliance/disclosure costs; no EPR fee specifically — separate from textile EPR contributions")
add_field(doc, "System type:", "Regulatory measure under ESPR (Regulation 2024/1781); no PRO involved")
add_field(doc, "Source:", "https://www.lexology.com/library/detail.aspx?g=d990c923-0ad3-4744-b100-f49813bf1042")

add_h3(doc, "ESPR — Digital Product Passport (DPP) for Textiles")
add_field(doc, "Status:", "DPP registry must be established by July 2026; detailed textiles delegated act expected ~2027")
add_field(doc, "Timeline:", "Jul 2026 — DPP registry launch | 2027 — textiles delegated act | ~2028 — compliance deadlines")
add_field(doc, "Scope:",
    "Unique product identifiers; tracking of recycled content (textile-to-textile fibre), "
    "Substances of Concern (SoC) throughout lifecycle")
add_field(doc, "Source:", "https://greenstitch.io/blogs/espr-fashion-textiles/")

# 2.2 GERMANY
add_h2(doc, "2.2 Germany")
add_h3(doc, "German Textile Act — Key Points Paper (Eckpunktepapier)")
add_field(doc, "Status:",
    "Consultation — Key Points Paper published 27 March 2026; "
    "stakeholder comment period closed 24 April 2026; draft law pending")
add_field(doc, "Timeline:",
    "Mar 27 2026 — Key Points published | Apr 24 2026 — consultation closed | "
    "Jun 17 2027 — EU transposition deadline for German Textile Act")
add_field(doc, "Scope:",
    "Clothing, footwear and home textiles; all producers, brands and retailers "
    "placing textiles on the German market for the first time")
add_field(doc, "Collection/recycling targets:",
    "70% collection rate | 95% recovery rate | 85% recycling rate (proposed)")
add_field(doc, "Costs:",
    "Eco-modulated fees based on durability, reparability and recyclability; "
    "exact fee schedule not yet determined")
add_field(doc, "Reporting:",
    "Registration with a licensed PRO; annual quantity reporting; "
    "intention to leverage existing administrative infrastructure to reduce burden")
add_field(doc, "System type:",
    "System type under consultation — Germany intends to build on existing collection "
    "systems; competitive vs monopoly not yet confirmed")
add_field(doc, "Source:", "https://www.produktkanzlei.com/en/2026/04/13/extended-producer-responsibility-for-textiles/")

# 2.3 FRANCE
add_h2(doc, "2.3 France")
add_h3(doc, "Refashion EPR Scheme — Fee Increase (February 2026)")
add_field(doc, "Status:", "Operational — Refashion is the single approved PRO (monopoly) since 2007")
add_field(doc, "Recent update (Feb 2026):",
    "Government increased financial support for sorting operators by €40/tonne, "
    "raising the subsidy to €268/tonne to avert a 'deep crisis' for collection operators")
add_field(doc, "Scale:",
    "~300,000 tonnes end-of-life textiles collected in 2024 (~1/3 of total generated); "
    "200,000 tonnes sorted; 14,000+ members; 610 local authority partnerships")
add_field(doc, "System type:", "Monopoly — Refashion (formerly Eco TLC)")
add_field(doc, "Source:", "https://www.ecotextile.com/2026022561843/news/environment/france-boosts-financial-support-for-epr-sector/")

add_h3(doc, "Ultra-Fast Fashion Financial Penalty Bill")
add_field(doc, "Status:",
    "Proposed — draft bill tabled in Parliament June 2025; "
    "not yet formally adopted as of May 2026")
add_field(doc, "Scope:",
    "Additional eco-modulated penalties on ultra-fast fashion items to fund the EPR system")
add_field(doc, "Source:", "https://www.carbonfact.com/blog/policy/french-eco-score")

# 2.4 SPAIN
add_h2(doc, "2.4 Spain")
add_h3(doc, "National Textile EPR Decree")
add_field(doc, "Status:",
    "Draft published June 2025; final adoption expected 2026; "
    "registration to open within 3 months of formal adoption")
add_field(doc, "Timeline:",
    "Jun 2025 — draft published | 2026 — final adoption expected | "
    "3 months post-adoption — producer registration opens")
add_field(doc, "Voluntary pilot:",
    "Major retailers (Inditex/Zara, H&M, Decathlon, IKEA, Primark) launched a "
    "voluntary pilot collection scheme in April 2025 ahead of mandatory requirements")
add_field(doc, "Costs:", "Not yet determined at draft stage")
add_field(doc, "System type:", "To be confirmed upon final decree adoption")
add_field(doc, "Source:", "https://h2compliance.com/eu-textile-epr-legislation-member-states-update/")

# 2.5 ITALY
add_h2(doc, "2.5 Italy")
add_h3(doc, "Italian National Textile EPR Scheme")
add_field(doc, "Status:",
    "Proposed/Consultation — public consultation on draft decree launched April 2025; "
    "Ministry of Environment committed to Q1/Q2 2026 launch target")
add_field(doc, "Scope:",
    "Clothing, footwear and home textiles; producers to finance collection, "
    "sorting, reuse and recycling")
add_field(doc, "Costs:", "Not yet determined")
add_field(doc, "System type:", "Not yet confirmed")
add_field(doc, "Source:", "https://rev-log.com/italy-targets-2026-launch-for-national-textile-epr/")

# 2.6 SWEDEN
add_h2(doc, "2.6 Sweden")
add_h3(doc, "Swedish Textile EPR Legislation")
add_field(doc, "Status:",
    "Enacted — EPR law in force since 2022; obligated companies required to register "
    "with a licensed textile collection system from 1 January 2025; "
    "full operational launch timeline still to be confirmed")
add_field(doc, "Scope:",
    "Clothing, household textiles, bags, accessories; producers must finance "
    "and organise collection and processing of textile waste")
add_field(doc, "Targets:",
    "70% textile waste reduction by 2028 | 80% by 2032 | 90% by 2036; "
    "90% of collected textiles prepared for reuse or recycling from 2028")
add_field(doc, "System type:", "PRO-based; registration with a licensed PRO required")
add_field(doc, "Source:", "https://for-sure.net/blogs/epr-news-hub/unpacking-epr-for-textiles-in-sweden")

# 2.7 NETHERLANDS
add_h2(doc, "2.7 Netherlands")
add_h3(doc, "Dutch Textile EPR Decree")
add_field(doc, "Status:", "Operational — in force since July 2023")
add_field(doc, "Requirements:",
    "Producers must report expected textile quantities on the Dutch market, "
    "create a discarded textile collection system, and prepare a percentage "
    "for recycling and reuse")
add_field(doc, "Targets (2025):", "Minimum 50% recycling | 20% reuse")
add_field(doc, "Targets (2030):", "75% recycling | 25% reuse")
add_field(doc, "System type:", "Competitive — multiple PROs permitted")
add_field(doc, "Source:", "https://h2compliance.com/eu-textile-epr-legislation-member-states-update/")

# 2.8 UK
add_h2(doc, "2.8 United Kingdom")
add_h3(doc, "UK Textiles EPR Blueprint — Industry Push for Mandatory Scheme")
add_field(doc, "Status:",
    "Proposed — no legislation enacted; industry calling for mandatory scheme; "
    "government announcement possible in 2026 following Circular Economy Taskforce recommendations")
add_field(doc, "Industry proposal (WRAP/UK Textile Pact):",
    "Mandatory legislation this parliament; single non-profit PRO led by industry; "
    "eco-modulated fees rewarding sustainable design; 10-point blueprint published")
add_field(doc, "Note for UK producers:",
    "UK brands selling into EU markets are already subject to EU Member State "
    "EPR obligations under Directive 2025/1892")
add_field(doc, "System type:", "Proposed: monopoly (single non-profit PRO)")
add_field(doc, "Source:", "https://www.letsrecycle.com/news/industry-pact-backs-mandatory-textiles-epr-in-the-uk/")

# ══════════════════════════════════════════════════════════════════════════════
# 3. NORTH AMERICA
# ══════════════════════════════════════════════════════════════════════════════
add_h1(doc, "3. North America")

# 3.1 CALIFORNIA
add_h2(doc, "3.1 United States — California (SB 707)")
add_h3(doc, "Responsible Textile Recovery Act (SB 707) — Active Implementation")
add_field(doc, "Status:",
    "Enacted and operational — permanent regulations took effect 1 May 2026; "
    "producer registration deadline 1 July 2026")
add_field(doc, "Timeline:",
    "Feb 27 2026 — CalRecycle selects Landbell USA as PRO | "
    "Apr 2 2026 — AAFA files challenge petition | "
    "May 1 2026 — Permanent regulations take effect | "
    "Jun 1 2026 — Producer compliance deadline (join PRO, register independently, or apply for small-producer exemption) | "
    "Jul 1 2026 — Producer registration deadline")
add_field(doc, "Scope:",
    "Apparel and other textile products; producers with ≥$1 million annual global revenue "
    "selling into California")
add_field(doc, "Costs:",
    "PRO membership fees; non-compliance: fines of up to $10,000 per day")
add_field(doc, "System type:",
    "Monopoly (single PRO) — Landbell USA selected by CalRecycle on 27 February 2026; "
    "challenged by AAFA on governance/non-profit status grounds")
add_field(doc, "AAFA Challenge (April 2026):",
    "American Apparel & Footwear Association filed petition alleging Landbell USA: "
    "(1) operates under for-profit ownership with unresolved non-profit status; "
    "(2) lacks a diverse governing board; "
    "(3) failed to demonstrate adequate financial controls. "
    "Challenge still pending as of May 2026.")
add_field(doc, "Reporting:",
    "Annual quantity reporting to PRO; PRO reports to CalRecycle on collection and recycling performance")
add_field(doc, "Source:", "https://www.mondaq.com/unitedstates/contracts-and-commercial-law/1757370/california-textile-eprnext-steps-for-brands-and-retailers-before-july-1")

# 3.2 OTHER US STATES
add_h2(doc, "3.2 United States — Other States")
add_h3(doc, "New York Senate Bill S3217")
add_field(doc, "Status:", "Proposed — introduced January 2025; legislative session closed without adoption; monitoring in 2026")
add_field(doc, "Source:", "https://h2compliance.com/navigating-the-expanding-landscape-of-us-textile-epr-in-2025-beyond-california/")

add_h3(doc, "Washington State")
add_field(doc, "Status:", "Proposed — textile EPR bill introduced in 2025 legislative session; did not advance; monitoring in 2026")
add_field(doc, "Source:", "https://h2compliance.com/navigating-the-expanding-landscape-of-us-textile-epr-in-2025-beyond-california/")

# 3.3 CANADA
add_h2(doc, "3.3 Canada")
add_h3(doc, "Federal & Provincial — No Textile-Specific EPR")
add_field(doc, "Status:",
    "No textile-specific EPR scheme at federal or provincial level; "
    "textiles identified as a future material stream but no timelines confirmed")
add_field(doc, "Context:",
    "Packaging and paper EPR operational across most provinces (ON, QC, BC, AB, SK, MB, NS, NB, YT). "
    "Ontario reached full EPR for Blue Box materials January 2026.")
add_field(doc, "Source:", "https://www.canada.ca/en/environment-climate-change/services/managing-reducing-waste/overview-extended-producer-responsibility.html")

# ══════════════════════════════════════════════════════════════════════════════
# 4. ASIA-PACIFIC
# ══════════════════════════════════════════════════════════════════════════════
add_h1(doc, "4. Asia-Pacific")

# 4.1 AUSTRALIA
add_h2(doc, "4.1 Australia")
add_h3(doc, "Seamless Clothing Stewardship Scheme")
add_field(doc, "Status:",
    "Voluntary (with mandatory threat) — scheme active since 2024; "
    "government reviewing participation levels and signals mandatory EPR if uptake remains low; "
    "April 2026 ICLEI report highlights product stewardship as key to fast-tracking circular action")
add_field(doc, "Contribution (Jul 2024 – Jun 2026):",
    "4 cents per new garment; 3 cents for eco-modulated garments (≥95% mono-material/single fibre)")
add_field(doc, "Goal:", "200,000 tonnes annual textile waste reduction by 2030")
add_field(doc, "System type:", "Voluntary industry-led scheme (Seamless Australia); potential future mandatory EPR")
add_field(doc, "Source:", "https://www.seamlessaustralia.com/faqs")

# 4.2 SOUTH KOREA
add_h2(doc, "4.2 South Korea")
add_h3(doc, "Textile EPR — Development Stage")
add_field(doc, "Status:",
    "Proposed — textile EPR not yet enforced; lawmakers advocating for EPR legislation "
    "as fashion waste reaches 400,000 tonnes/year with <20% recycled")
add_field(doc, "Recent development:",
    "Ministry of Trade, Industry and Energy plans to introduce K-Eco Design Guidelines "
    "(2025 introduction, 2027 enforcement) promoting recycled/eco-friendly materials in textiles")
add_field(doc, "System type:", "Not yet determined")
add_field(doc, "Source:", "https://www.koreatimes.co.kr/business/20251205/mounting-fashion-waste-in-korea-requires-new-policies-structural-overhaul")

# 4.3 CHINA
add_h2(doc, "4.3 China")
add_h3(doc, "Textile EPR Policy Development")
add_field(doc, "Status:",
    "Early development — EPR regime for textiles still being drafted; "
    "pilots underway in key cities under 'Regulations on the Recycling of Waste Textiles'")
add_field(doc, "14th Five-Year Plan target:",
    "25% textile waste recycling rate; 2 million tonnes recycled fibre by 2025 "
    "(end-of-plan target — results under review)")
add_field(doc, "EU-China cooperation:",
    "EU-China Circular Economy Action Project working on EPR pilot schemes for textiles")
add_field(doc, "System type:", "Not yet determined; national guidance under development")
add_field(doc, "Source:", "https://rev-log.com/global-epr-circular-economy-trends-2025-2026/")

# 4.4 JAPAN
add_h2(doc, "4.4 Japan")
add_h3(doc, "Voluntary Industry Initiatives — No Formal Textile EPR")
add_field(doc, "Status:",
    "Voluntary — Japan relies on industry-led take-back programmes; "
    "no formal textile EPR legislation enacted or proposed as of May 2026")
add_field(doc, "Context:",
    "Japan has well-established EPR for electronics, packaging and vehicles "
    "but has not extended the framework to textiles")
add_field(doc, "Source:", "https://sustainability.chemlinked.com/news/navigating-asian-epr-policies-south-korea-japan-and-southeast-asia")

# ══════════════════════════════════════════════════════════════════════════════
# 5. LATIN AMERICA
# ══════════════════════════════════════════════════════════════════════════════
add_h1(doc, "5. Latin America")

# 5.1 CHILE
add_h2(doc, "5.1 Chile")
add_h3(doc, "Textile EPR Framework — Development")
add_field(doc, "Status:",
    "Development — Chile is working on a dedicated textile EPR framework "
    "described as the most comprehensive in Latin America to date")
add_field(doc, "Context:",
    "Chile's REP Law (Ley REP) already covers packaging, lubricants, electrical equipment, "
    "batteries, tyres and vehicles; textiles are the next planned extension")
add_field(doc, "System type:", "To be confirmed")
add_field(doc, "Source:", "https://www.ecoveritas.com/articles/the-scope-of-epr-throughout-latin-america")

# 5.2 COLOMBIA
add_h2(doc, "5.2 Colombia")
add_h3(doc, "EPR System — Packaging Focus; Textiles Coverage Limited")
add_field(doc, "Status:",
    "Operational since 2021 for selected categories (packaging, electronics, batteries); "
    "textiles coverage under development — no dedicated textile EPR scheme confirmed for 2026")
add_field(doc, "Context:",
    "Colombia has the most comprehensive EPR regulations in the region by category breadth; "
    "specific textile extension timeline not yet published")
add_field(doc, "Source:", "https://www.enhesa.com/resources/article/exploring-diverse-approaches-to-epr-in-latin-america/")

# ══════════════════════════════════════════════════════════════════════════════
# 6. AFRICA & MIDDLE EAST
# ══════════════════════════════════════════════════════════════════════════════
add_h1(doc, "6. Africa & Middle East")

# 6.1 KENYA
add_h2(doc, "6.1 Kenya")
add_h3(doc, "Mandatory EPR Regulations — Includes Textiles")
add_field(doc, "Status:", "Enacted — in force from 5 May 2025")
add_field(doc, "Scope:",
    "Manufacturers and importers of packaging, electrical goods, batteries, rubber, "
    "diapers and textiles required to manage products through full lifecycle including "
    "collection and recycling")
add_field(doc, "System type:", "Mandatory national framework; PRO details under development")
add_field(doc, "Source:", "https://www.sustainabilitymea.com/kenyas-extended-producer-responsibility-epr-regulations-to-take-effect-on-may-5-2025/")

# 6.2 SOUTH AFRICA
add_h2(doc, "6.2 South Africa")
add_h3(doc, "EPR Framework — Packaging Focus; Textiles Not Yet in Scope")
add_field(doc, "Status:",
    "Operational EPR for paper and packaging (glass, metal, paper, plastic); "
    "textiles not yet covered under current EPR notices")
add_field(doc, "Context:",
    "NWMS 2026 supports circular economy and EPR as a policy approach aligned to SDGs; "
    "textile extension remains a future possibility")
add_field(doc, "Source:", "https://ewasa.org/resources/epr-waste-legislation-and-regulations-south-africa/")

# 6.3 UAE
add_h2(doc, "6.3 UAE")
add_h3(doc, "No Textile-Specific EPR — Single-Use Plastics Focus")
add_field(doc, "Status:",
    "No textile EPR in place or formally proposed as of May 2026; "
    "regulatory focus remains on single-use plastics (Dubai Phase 2 ban in force Jan 2025)")
add_field(doc, "Source:", "https://foodpackagingforum.org/news/2025-regulatory-and-waste-management-updates-from-africa-and-the-middle-east")

# ══════════════════════════════════════════════════════════════════════════════
# 7. UPCOMING CONSULTATIONS & KEY DEADLINES
# ══════════════════════════════════════════════════════════════════════════════
add_h1(doc, "7. Upcoming Consultations & Key Deadlines")

# Table
table = doc.add_table(rows=1, cols=4)
table.style = "Table Grid"
add_table_row(table, ["Date", "Country / Region", "Development", "Status"], header=True)

deadlines = [
    ("1 Jun 2026",   "USA — California",        "SB 707 producer compliance date (join PRO / register / apply for exemption)", "IMMINENT"),
    ("1 Jul 2026",   "USA — California",        "SB 707 final producer registration deadline; $10,000/day fines for non-compliance", "IMMINENT"),
    ("19 Jul 2026",  "EU",                       "ESPR unsold goods destruction ban takes effect for large enterprises", "IMMINENT"),
    ("Jul 2026",     "EU",                       "ESPR Digital Product Passport registry must be established", "IMMINENT"),
    ("H2 2026",      "Spain",                    "Final adoption of national textile EPR decree expected; registration opens 3 months after", "PENDING"),
    ("H1/H2 2026",   "Italy",                    "National textile EPR scheme launch (Ministry commitment)", "PENDING"),
    ("2026–2027",    "EU Member States",         "All 27 MS to publish national textile EPR transposition plans/drafts", "ONGOING"),
    ("17 Jun 2027",  "EU Member States",         "Deadline to transpose Directive 2025/1892 into national law", "FUTURE"),
    ("16 Apr 2028",  "EU Member States",         "All national textile EPR schemes must be fully operational", "FUTURE"),
    ("2027",         "South Korea",              "K-Eco Design Guidelines enforcement for textiles begins", "FUTURE"),
    ("TBC 2026",     "United Kingdom",           "Potential government announcement on mandatory textile EPR legislation", "WATCH"),
    ("TBC 2026",     "Australia",                "Government review of Seamless scheme participation; mandatory EPR possible", "WATCH"),
]
for row_data in deadlines:
    add_table_row(table, list(row_data))

doc.add_paragraph()

# ══════════════════════════════════════════════════════════════════════════════
# 8. SOURCES
# ══════════════════════════════════════════════════════════════════════════════
add_h1(doc, "8. Sources")

sources = [
    ("EU Revised Waste Framework Directive — European Commission",
     "https://environment.ec.europa.eu/news/revised-waste-framework-directive-enters-force-2025-10-16_en"),
    ("EU Textile EPR Member State Progress — H2 Compliance",
     "https://h2compliance.com/eu-textile-epr-legislation-member-states-update/"),
    ("Germany Textile EPR Key Points Paper — Die Produktkanzlei (13 Apr 2026)",
     "https://www.produktkanzlei.com/en/2026/04/13/extended-producer-responsibility-for-textiles/"),
    ("Germany Textile Act Key EPR Requirements — Reverse Logistics Group",
     "https://rev-log.com/german-textile-act-key-epr-requirements/"),
    ("France Refashion EPR Support Increase — Ecotextile News (Feb 2026)",
     "https://www.ecotextile.com/2026022561843/news/environment/france-boosts-financial-support-for-epr-sector/"),
    ("French Eco-Score 2026 Updates — Carbonfact",
     "https://www.carbonfact.com/blog/policy/french-eco-score"),
    ("EU Textile EPR Directive for Fashion Brands — Ecosistant",
     "https://www.ecosistant.eu/en/eu-textile-epr-directive-for-fashion-brands/"),
    ("Italy Targets 2026 Launch for National Textile EPR — Reverse Logistics Group",
     "https://rev-log.com/italy-targets-2026-launch-for-national-textile-epr/"),
    ("Sweden Textile EPR — For-Sure.net",
     "https://for-sure.net/blogs/epr-news-hub/unpacking-epr-for-textiles-in-sweden"),
    ("UK Industry Pact Backs Mandatory Textiles EPR — letsrecycle.com",
     "https://www.letsrecycle.com/news/industry-pact-backs-mandatory-textiles-epr-in-the-uk/"),
    ("UK Textiles EPR Blueprint — WRAP",
     "https://www.wrap.ngo/resources/report/uk-textiles-extended-producer-responsibility-blueprint"),
    ("What UK Textiles EPR Means for Your Business — ERP Recycling (Feb 2026)",
     "https://erp-recycling.org/uk/news-and-events/2026/02/what-uk-textiles-epr-means-for-your-business/"),
    ("ESPR Destruction of Unsold Goods Ban — Lexology",
     "https://www.lexology.com/library/detail.aspx?g=d990c923-0ad3-4744-b100-f49813bf1042"),
    ("ESPR Textiles Requirements — Greenstitch",
     "https://greenstitch.io/blogs/espr-fashion-textiles/"),
    ("California SB 707 — Next Steps Before July 1 — Mondaq",
     "https://www.mondaq.com/unitedstates/contracts-and-commercial-law/1757370/california-textile-eprnext-steps-for-brands-and-retailers-before-july-1"),
    ("California SB 707 Deadlines — Sidley (May 2026)",
     "https://environmentalhealthsafetybrief.sidley.com/2026/05/05/extended-producer-responsibility-deadlines-are-here-what-companies-complying-with-packaging-and-textile-epr-need-to-do-now/"),
    ("California SB 707 PRO Challenge — Resource Recycling (Apr 2026)",
     "https://resource-recycling.com/recycling/2026/04/02/apparel-retailer-organization-challenges-sb-707-textile-pro-selection/"),
    ("AAFA Challenges California Textile EPR Pick — WWD",
     "https://wwd.com/sourcing-journal/sustainability/aafa-challenges-california-textile-epr-pick-sb707-1238869187/"),
    ("California Selects Landbell USA — Resource Recycling (Mar 2026)",
     "https://resource-recycling.com/plastics/2026/03/02/california-selects-landbell-usa-as-pro-for-textile-epr/"),
    ("State of Textile EPR Legislation in the US — Printing.org (Feb 2026)",
     "https://www.printing.org/content/2026/02/09/the-state-of-textile-epr-legislation-in-the-us"),
    ("Textile EPR Laws 2025 — Beyond California — H2 Compliance",
     "https://h2compliance.com/navigating-the-expanding-landscape-of-us-textile-epr-in-2025-beyond-california/"),
    ("EPR 2026 Outlook — H2 Compliance",
     "https://h2compliance.com/extended-producer-responsibility-epr-2025-highlights-and-what-to-expect-in-2026-for-north-america/"),
    ("Overview of Canada EPR — Canada.ca",
     "https://www.canada.ca/en/environment-climate-change/services/managing-reducing-waste/overview-extended-producer-responsibility.html"),
    ("Seamless Australia — FAQ",
     "https://www.seamlessaustralia.com/faqs"),
    ("Product Stewardship Fast-Tracks Circular Action in Australia — ICLEI (Apr 2026)",
     "https://icleioceania.org/2026/04/13/product-stewardship-will-fast-track-circular-action-across-australia/"),
    ("Mounting Fashion Waste in South Korea — Korea Times",
     "https://www.koreatimes.co.kr/business/20251205/mounting-fashion-waste-in-korea-requires-new-policies-structural-overhaul"),
    ("Navigating Asian EPR Policies — ChemLinked",
     "https://sustainability.chemlinked.com/news/navigating-asian-epr-policies-south-korea-japan-and-southeast-asia"),
    ("Global EPR & Circular Economy Trends 2025–2026 — Reverse Logistics Group",
     "https://rev-log.com/global-epr-circular-economy-trends-2025-2026/"),
    ("EPR in Latin America — Ecoveritas",
     "https://www.ecoveritas.com/articles/the-scope-of-epr-throughout-latin-america"),
    ("Diverse Approaches to EPR in Latin America — Enhesa",
     "https://www.enhesa.com/resources/article/exploring-diverse-approaches-to-epr-in-latin-america/"),
    ("Kenya EPR Regulations — Sustainability MEA",
     "https://www.sustainabilitymea.com/kenyas-extended-producer-responsibility-epr-regulations-to-take-effect-on-may-5-2025/"),
    ("South Africa EPR Legislation — EWASA",
     "https://ewasa.org/resources/epr-waste-legislation-and-regulations-south-africa/"),
    ("2025 Regulatory Updates Africa & Middle East — Food Packaging Forum",
     "https://foodpackagingforum.org/news/2025-regulatory-and-waste-management-updates-from-africa-and-the-middle-east"),
    ("Overview of All Textile EPR Laws — Carbonfact",
     "https://www.carbonfact.com/blog/policy/textile-epr-overview"),
    ("Mapping Global EPR Schemes for Textiles — EU Textiles Ecosystem Platform",
     "https://transition-pathways.europa.eu/textiles/library-and-support-resources/mapping-global-epr-schemes-textiles"),
    ("Textiles and EPR: Global Trends — Valpak",
     "https://www.valpak.co.uk/textiles-and-extended-producer-responsibility-epr-global-trends-and-upcoming-regulations/"),
    ("EPR in 2026: Key Dates and Business Impacts — Reconomy (Jan 2026)",
     "https://www.reconomy.com/2026/01/21/extended-producer-responsibility-in-2026/"),
    ("Regulatory Compliance & Sustainability for Clothing 2026 — Osborne Clarke",
     "https://www.osborneclarke.com/insights/regulatory-compliance-and-sustainability-clothing-and-textiles-2026"),
]

for i, (title, url) in enumerate(sources, 1):
    p = doc.add_paragraph()
    num = p.add_run(f"{i}. ")
    set_run_font(num, size_pt=7.5, bold=True, colour=DARK_BLUE)
    lnk = p.add_run(f"{title} — {url}")
    set_run_font(lnk, size_pt=7.5, colour=BODY_GREY)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after  = Pt(1)

# ── SAVE ───────────────────────────────────────────────────────────────────────
output_path = "/home/user/Textile-EPR-Research/Textile_EPR_Update_April_May_2026.docx"
doc.save(output_path)
print(f"Report saved to: {output_path}")
