from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

# Brand colours
DARK_BLUE = RGBColor(0x00, 0x46, 0x64)
GREEN = RGBColor(0x00, 0xCC, 0x50)
BLUE = RGBColor(0x36, 0x6D, 0xE1)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BODY_GREY = RGBColor(0x3C, 0x3C, 0x3C)
ACCENT_BLUE = RGBColor(0x00, 0x54, 0x95)

doc = Document()

# ── Page setup: A4 ────────────────────────────────────────────────────────────
section = doc.sections[0]
section.page_width  = Cm(21)
section.page_height = Cm(29.7)
section.top_margin    = Cm(2.0)
section.bottom_margin = Cm(2.0)
section.left_margin   = Cm(2.5)
section.right_margin  = Cm(2.5)

# ── Helpers ───────────────────────────────────────────────────────────────────
def set_run_font(run, size_pt, bold=False, italic=False, color=None, font_name="Calibri"):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    if color:
        run.font.color.rgb = color

def shade_cell(cell, hex_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)

def set_cell_border(cell, **kwargs):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        val = kwargs.get(edge)
        if val:
            side = OxmlElement(f"w:{edge}")
            side.set(qn("w:val"), val.get("val", "single"))
            side.set(qn("w:sz"), val.get("sz", "4"))
            side.set(qn("w:color"), val.get("color", "auto"))
            tcBorders.append(side)
    tcPr.append(tcBorders)

def add_cover_title(doc, text, size=36, color=DARK_BLUE, bold=True):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after  = Pt(6)
    run = p.add_run(text)
    set_run_font(run, size, bold=bold, color=color, font_name="Calibri")
    return p

def add_cover_subtitle(doc, text, size=16, color=BLUE):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(text)
    set_run_font(run, size, bold=False, color=color, font_name="Calibri")
    p.paragraph_format.space_after = Pt(4)
    return p

def h1(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(18)
    pf.space_after  = Pt(4)
    run = p.add_run(text.upper())
    set_run_font(run, 14, bold=True, color=GREEN, font_name="Calibri")
    # Green underline bar via bottom border
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "00CC50")
    pBdr.append(bottom)
    pPr.append(pBdr)
    return p

def h2(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(12)
    pf.space_after  = Pt(2)
    run = p.add_run(text)
    set_run_font(run, 12, bold=True, color=DARK_BLUE, font_name="Calibri")
    return p

def h3(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(8)
    pf.space_after  = Pt(2)
    run = p.add_run(text)
    set_run_font(run, 10, bold=True, color=BLUE, font_name="Calibri")
    return p

def body(doc, text, bold_prefix=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(2)
    pf.space_after  = Pt(4)
    if bold_prefix:
        r1 = p.add_run(bold_prefix + " ")
        set_run_font(r1, 9, bold=True, color=DARK_BLUE)
        r2 = p.add_run(text)
        set_run_font(r2, 9, color=BODY_GREY)
    else:
        run = p.add_run(text)
        set_run_font(run, 9, color=BODY_GREY)
    return p

def bullet(doc, text, bold_label=None):
    p = doc.add_paragraph(style="List Bullet")
    pf = p.paragraph_format
    pf.space_before = Pt(1)
    pf.space_after  = Pt(1)
    pf.left_indent  = Inches(0.25)
    if bold_label:
        r1 = p.add_run(bold_label + ": ")
        set_run_font(r1, 9, bold=True, color=DARK_BLUE)
        r2 = p.add_run(text)
        set_run_font(r2, 9, color=BODY_GREY)
    else:
        run = p.add_run(text)
        set_run_font(run, 9, color=BODY_GREY)
    return p

def divider(doc):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(2)
    pf.space_after  = Pt(2)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "4")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "004664")
    pBdr.append(bottom)
    pPr.append(pBdr)

def status_badge(doc, status):
    colours = {
        "In Force": "00CC50",
        "Enacted": "00CC50",
        "Active": "00CC50",
        "Implementation": "366DE1",
        "Proposed": "F5A623",
        "Consultation": "F5A623",
        "On Hold": "D0021B",
        "Pre-Legislative": "9B9B9B",
        "Voluntary": "9B9B9B",
        "Under Consideration": "9B9B9B",
    }
    color = colours.get(status, "9B9B9B")
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after  = Pt(4)
    run = p.add_run(f"  STATUS: {status.upper()}  ")
    run.font.name = "Calibri"
    run.font.size = Pt(8)
    run.font.bold = True
    run.font.color.rgb = WHITE
    # No true shading on runs in python-docx; use text marker instead
    # Workaround: add coloured text label
    p.clear()
    run = p.add_run(f"► STATUS: {status}")
    run.font.name = "Calibri"
    run.font.size = Pt(9)
    run.font.bold = True
    run.font.color.rgb = RGBColor(
        int(color[0:2], 16), int(color[2:4], 16), int(color[4:6], 16)
    )

# ── COVER PAGE ────────────────────────────────────────────────────────────────
add_cover_title(doc, "EPR LEGISLATION UPDATE", size=32)
add_cover_title(doc, "TEXTILES — GLOBAL", size=28, color=GREEN)
add_cover_subtitle(doc, "Regional Overview | April–May 2026", size=14)
add_cover_subtitle(doc, "Prepared by Valpak by Reconomy  |  18 May 2026", size=11, color=DARK_BLUE)

doc.add_paragraph()
divider(doc)
doc.add_paragraph()

# Intro blurb
p = doc.add_paragraph()
run = p.add_run(
    "This report covers global Textile Extended Producer Responsibility (EPR) legislative "
    "developments from approximately 18 April to 18 May 2026. Updates are organised by "
    "region, with key dates, costs, reporting requirements, and system type noted for each "
    "development. Status labels reflect the most recent known position at time of publication."
)
set_run_font(run, 9, color=BODY_GREY)
p.paragraph_format.space_after = Pt(8)

# ── EXECUTIVE SUMMARY ─────────────────────────────────────────────────────────
h1(doc, "Executive Summary")
body(doc,
    "The last month has seen significant acceleration in global textile EPR, with three headline "
    "developments dominating the agenda: (1) the EU's ban on destruction of unsold clothes and "
    "shoes under ESPR takes effect on 19 July 2026 — just eight weeks away — requiring immediate "
    "action from large fashion companies; (2) France's Loi Violland anti-fast-fashion bill has "
    "entered a mandatory standstill after the European Commission ruled it incompatible with EU "
    "single-market law in April 2026; and (3) in the US, California's textile EPR programme faces "
    "a live legal challenge from the AAFA against the PRO selection, even as the July 1 producer "
    "registration deadline looms. Across Europe, Germany published its transposition position "
    "paper and Italy continues to target a 2026 national scheme launch. Globally, Chile is "
    "advancing its regulatory framework, Australia is evaluating a mandatory clothing "
    "stewardship scheme, and both New York and Washington State have active textile EPR bills "
    "under legislative consideration."
)

# ── REGION: EUROPE ────────────────────────────────────────────────────────────
h1(doc, "Europe")

# ── EU-wide ──────────────────────────────────────────────────────────────────
h2(doc, "European Union — ESPR: Ban on Destruction of Unsold Textiles")
status_badge(doc, "Enacted")
body(doc,
    "On 9 February 2026, the European Commission adopted a Delegated Regulation and Implementing "
    "Regulation under the Ecodesign for Sustainable Products Regulation (ESPR) specifically "
    "targeting the destruction of unsold apparel, clothing accessories and footwear. The "
    "Implementing Regulation was published in the Official Journal of the EU on 10 February 2026.",
)
bullet(doc, "Large companies: 19 July 2026 (IMMINENT)", bold_label="Destruction ban applies")
bullet(doc, "Medium-sized companies: 19 July 2030", bold_label="Destruction ban applies")
bullet(doc, "Micro and small enterprises are exempt from both the disclosure obligations and the ban.", bold_label="SME exemption")
bullet(doc, "From 2 March 2027, companies must report CN codes, volumes destroyed, weight, and proportion diverted to reuse/recycling/recovery/disposal.", bold_label="Disclosure obligations")
bullet(doc, "Every year in Europe, an estimated 4–9% of unsold textiles are destroyed, generating ~5.6 million tonnes of CO₂.", bold_label="Scale")
bullet(doc, "Derogations permitted where destruction is required for safety reasons or product non-compliance.", bold_label="Exceptions")
bullet(doc, "N/A (ESPR regulatory obligation; no producer fee — enforcement via market surveillance).", bold_label="Costs")
bullet(doc, "Reporting to national market surveillance authorities; annual disclosure on company website.", bold_label="Reporting")
bullet(doc, "Regulatory obligation — not a PRO-based scheme.", bold_label="System type")
bullet(doc, "EC Official Announcement (9 Feb 2026): https://environment.ec.europa.eu/news/new-eu-rules-stop-destruction-unsold-clothes-and-shoes-2026-02-09_en", bold_label="Source")

doc.add_paragraph()
h2(doc, "European Union — Revised Waste Framework Directive (Textile EPR)")
status_badge(doc, "In Force")
body(doc,
    "The EU Directive 2025/1892 (revised Waste Framework Directive) entered into force on "
    "16 October 2025, establishing the first EU-wide mandatory legal framework for textile "
    "and footwear EPR. All 27 Member States must transpose the Directive and establish fully "
    "operational national EPR schemes."
)
bullet(doc, "Transposition of Directive into national law: by June 2027 (20 months from entry into force)", bold_label="Transposition deadline")
bullet(doc, "Operational national EPR schemes: by 17 April 2028 (30 months)", bold_label="Implementation deadline")
bullet(doc, "Eco-modulated producer fees tied to product durability, recyclability and material composition (ESPR criteria).", bold_label="Fee structure")
bullet(doc, "National registration; annual data reporting to competent authorities; fees paid to PROs.", bold_label="Reporting")
bullet(doc, "Each Member State may designate a monopoly PRO or allow competition; eco-modulation required in all schemes.", bold_label="System type")
bullet(doc, "https://environment.ec.europa.eu/news/revised-waste-framework-directive-enters-force-2025-10-16_en", bold_label="Source")

divider(doc)

# ── France ───────────────────────────────────────────────────────────────────
h2(doc, "France — Loi Violland (Anti-Fast Fashion Bill)")
status_badge(doc, "On Hold")
body(doc,
    "France's proposed Loi Violland, which targets ultra-fast-fashion business models through "
    "higher eco-modulated fees and advertising restrictions, has entered a mandatory standstill "
    "after the European Commission formally objected in April 2026."
)
bullet(doc, "European Commission issued a formal objection in April 2026, stating the bill violates the EU single market's 'country of origin' principle and existing e-commerce rules (Digital Services Act).", bold_label="April 2026 update")
bullet(doc, "France is now in a mandatory 4–6 month standstill period to address the Commission's objections before implementation can proceed.", bold_label="Current status")
bullet(doc, "Eco-modulated penalties rising from €5/product (2025) to €10/product (2030) for ultra-fast fashion items.", bold_label="Proposed costs")
bullet(doc, "Ban on advertising ultra-fast fashion products from 1 January 2026; influencer fines up to €100,000.", bold_label="Advertising restriction")
bullet(doc, "Foreign producers must appoint a local EPR representative.", bold_label="Non-EU producers")
bullet(doc, "https://wwd.com/sourcing-journal/sustainability/france-anti-fast-fashion-law-european-commission-1238937964/", bold_label="Source")

doc.add_paragraph()
h2(doc, "France — Refashion (Active Textile EPR Scheme)")
status_badge(doc, "Active")
body(doc,
    "France's established textile EPR scheme (Refashion, formerly Eco-TLC), operational since 2007, "
    "continues to evolve. Key 2026 milestones are approaching."
)
bullet(doc, "October 2026: Full enforcement of eco-modulation scoring; non-compliant brands may have third-party eco-scores imposed.", bold_label="Upcoming milestone")
bullet(doc, "January 2026: French Ministry requested Refashion develop an ultra-fast-fashion penalty action plan by 15 March 2026.", bold_label="Recent development")
bullet(doc, "Average fee ~€0.01/garment; maximum ~€0.06/item depending on eco-modulation criteria.", bold_label="Current fees")
bullet(doc, "Annual declaration of volumes placed on the French market; register with Refashion.", bold_label="Reporting")
bullet(doc, "Monopoly — Refashion is the sole approved PRO.", bold_label="System type")
bullet(doc, "https://pro.refashion.fr", bold_label="Source")

divider(doc)

# ── Germany ──────────────────────────────────────────────────────────────────
h2(doc, "Germany — Textile EPR Transposition")
status_badge(doc, "Pre-Legislative")
body(doc,
    "In March 2026, Germany's Federal Ministry for the Environment published a position paper "
    "setting out the government's approach to transposing EU Directive 2025/1892 into national "
    "textile EPR legislation."
)
bullet(doc, "March 2026: Federal Ministry for the Environment position paper published.", bold_label="Recent development")
bullet(doc, "Target transposition date: 17 June 2027.", bold_label="Timeline")
bullet(doc, "Fee structure not yet determined; expected to follow EU eco-modulation framework.", bold_label="Costs")
bullet(doc, "To be determined during legislative process.", bold_label="System type")
bullet(doc, "https://h2compliance.com/eu-textile-epr-legislation-member-states-update/", bold_label="Source")

divider(doc)

# ── Italy ─────────────────────────────────────────────────────────────────────
h2(doc, "Italy — National Textile EPR Scheme")
status_badge(doc, "Consultation")
body(doc,
    "Italy is targeting a 2026 launch for its national textile EPR scheme, covering apparel, "
    "footwear, accessories, leather goods and household textiles. A public consultation was "
    "held in 2025; final decree still pending."
)
bullet(doc, "Q1 2026 target set by Ministry of the Environment (no confirmed date published).", bold_label="Timeline")
bullet(doc, "Draft decree consulted April–May 2025; final decree adoption pending.", bold_label="Status")
bullet(doc, "Not yet determined.", bold_label="Costs")
bullet(doc, "Registration with national authority; annual reporting of volumes placed on market.", bold_label="Reporting")
bullet(doc, "https://thetraceabilityhub.com/italy-textile-epr-2026-new-compliance-rules-for-the-fashion-supply-chain/ | https://rev-log.com/italy-targets-2026-launch-for-national-textile-epr/", bold_label="Source")

divider(doc)

# ── Spain ─────────────────────────────────────────────────────────────────────
h2(doc, "Spain — National Textile EPR Scheme")
status_badge(doc, "Pre-Legislative")
body(doc,
    "Spain is nearing the adoption of its national textile EPR legislation. A voluntary "
    "industry pilot — involving Inditex (Zara), H&M, Decathlon, IKEA, and Primark — "
    "has been running since April 2025."
)
bullet(doc, "Final ministerial decree expected in 2026; producer registration to follow shortly after.", bold_label="Timeline")
bullet(doc, "Not yet determined.", bold_label="Costs")
bullet(doc, "Registration with the Registry of Product Producers.", bold_label="Reporting")
bullet(doc, "https://h2compliance.com/eu-textile-epr-legislation-member-states-update/", bold_label="Source")

divider(doc)

# ── Netherlands ──────────────────────────────────────────────────────────────
h2(doc, "Netherlands — Textile EPR (UPV)")
status_badge(doc, "Active")
body(doc,
    "The Netherlands' textile EPR scheme (UPV Textiles) has been active since July 2023. In 2026, "
    "producers are required to report on their 2025 performance."
)
bullet(doc, "Service fee for 2026: €0.24 per kilogram of textiles placed on the Dutch market in 2025.", bold_label="2026 fee")
bullet(doc, "Report on 2025 volumes and compliance must be submitted to Rijkswaterstaat by 1 August 2026.", bold_label="Upcoming deadline")
bullet(doc, "Footwear will be added to scope from 2027.", bold_label="Scope expansion")
bullet(doc, "Covers consumer clothing, workwear, and household textiles (table, bed, household linen).", bold_label="Scope")
bullet(doc, "Annual report to Rijkswaterstaat by 1 August each year.", bold_label="Reporting")
bullet(doc, "Competitive — multiple PROs permitted.", bold_label="System type")
bullet(doc, "https://english.ilent.nl/topics/extended-producer-responsibility/epr-textile", bold_label="Source")

divider(doc)

# ── Sweden ────────────────────────────────────────────────────────────────────
h2(doc, "Sweden — Textile EPR Development")
status_badge(doc, "Pre-Legislative")
body(doc,
    "Sweden is developing an EPR framework for textiles in line with the EU Directive. Draft "
    "legislation is under preparation, but the launch date remains unclear."
)
bullet(doc, "Producers to finance and organise collection and processing of clothing, household textiles, bags and accessories.", bold_label="Proposed scope")
bullet(doc, "Launch date not yet confirmed.", bold_label="Timeline")
bullet(doc, "https://h2compliance.com/eu-textile-epr-legislation-member-states-update/", bold_label="Source")

# ── REGION: UNITED KINGDOM ────────────────────────────────────────────────────
h1(doc, "United Kingdom")

h2(doc, "UK — Textiles EPR: Industry Blueprint Published")
status_badge(doc, "Pre-Legislative")
body(doc,
    "The UK currently has no mandatory textile EPR scheme. However, industry momentum has "
    "intensified in early 2026, with the UK Textiles Pact publishing a formal Blueprint "
    "for a mandatory scheme in February 2026."
)
bullet(doc, "February 2026: UK Textiles Pact published a 10-point Blueprint calling for mandatory legislation.", bold_label="Recent development")
bullet(doc, "The UK's Circular Economy Growth Plan (expected early 2026) may set out government plans, but no textile EPR confirmed yet.", bold_label="Government")
bullet(doc, "No mandatory scheme; voluntary initiatives only.", bold_label="Current status")
bullet(doc, "Large and medium companies expected to register, report sales data by material type, and contribute financially to collection and recycling.", bold_label="Proposed scope")
bullet(doc, "Industry consensus: implementation within five years is likely; timeline remains uncertain.", bold_label="Timeline")
bullet(doc, "Fee structure not yet determined; expected to follow EU eco-modulation model.", bold_label="Costs")
bullet(doc, "https://www.wastepackgroup.co.uk/2026/02/06/push-for-mandatory-textiles-epr-uk/ | https://www.wrap.ngo/media-centre/press-releases/uk-textiles-pact-publishes-industry-developed-ten-point-blueprint-uk", bold_label="Source")

# ── REGION: NORTH AMERICA ─────────────────────────────────────────────────────
h1(doc, "North America")

h2(doc, "United States — California: SB 707 (Responsible Textile Recovery Act)")
status_badge(doc, "Implementation")
body(doc,
    "California's SB 707 — the first US statewide textile EPR law — is in active implementation. "
    "CalRecycle approved Landbell USA as the PRO on 27 February 2026, but a legal challenge "
    "has since been filed."
)
bullet(doc, "27 February 2026: CalRecycle approved Landbell USA as the designated PRO.", bold_label="Key event")
bullet(doc, "27 March 2026: AAFA filed a petition for writ of administrative mandate in Sacramento County Superior Court, challenging Landbell USA's selection on the grounds it was not producer-formed, lacks a diverse board, is not a 501(c)(3), and has inadequate financial controls.", bold_label="Legal challenge")
bullet(doc, "1 July 2026: All producers of covered apparel and textile articles must join Landbell USA (registration open now via Circul8 platform).", bold_label="Upcoming deadline")
bullet(doc, "$1,000 flat administrative fee per producer for the initial 2026–2027 programme cycle.", bold_label="2026 fee")
bullet(doc, "PRO needs assessment due: March 2027; full implementation no earlier than 1 July 2028.", bold_label="Timeline")
bullet(doc, "Annual reporting to CalRecycle through the PRO.", bold_label="Reporting")
bullet(doc, "Monopoly — Landbell USA (Circul8) is the single approved PRO (subject to legal challenge).", bold_label="System type")
bullet(doc, "https://resource-recycling.com/recycling/2026/03/02/california-selects-landbell-usa-as-pro-for-textile-epr/ | https://resource-recycling.com/recycling/2026/04/02/apparel-retailer-organization-challenges-sb-707-textile-pro-selection/ | https://environmentalhealthsafetybrief.sidley.com/2026/05/05/", bold_label="Sources")

divider(doc)

h2(doc, "United States — New York: S3217 (Textile EPR Bill)")
status_badge(doc, "Proposed")
body(doc,
    "New York Senate Bill S3217 would establish a mandatory textile EPR programme, requiring "
    "producers to submit state-approved plans for collection, reuse, recycling and disposal."
)
bullet(doc, "By 31 December 2026: producers must submit a collection programme plan to the Department of Environmental Conservation.", bold_label="Key deadline (if enacted)")
bullet(doc, "Textile waste disposal ban: three years after enactment.", bold_label="Disposal ban")
bullet(doc, "Under legislative consideration; not yet enacted.", bold_label="Status")
bullet(doc, "https://www.complianceandrisks.com/blog/extended-producer-responsibility-for-textiles-washington-and-new-york-make-the-first-move/ | https://www.wastedive.com/news/epr-textiles-pro-recycle-reuse-repair-bills-california-new-york-washington/810738/", bold_label="Source")

divider(doc)

h2(doc, "United States — Washington State: HB 1420 (Textile EPR Bill)")
status_badge(doc, "Proposed")
body(doc,
    "Washington House Bill 1420 proposes a statewide textile EPR framework with phased "
    "implementation and performance targets."
)
bullet(doc, "By 1 January 2027 (if enacted): all textile and apparel producers must join a single PRO.", bold_label="Key milestone")
bullet(doc, "Multiple PROs potentially permitted from 1 January 2036.", bold_label="PRO structure")
bullet(doc, "Full programme implementation: 1 January 2032.", bold_label="Full implementation")
bullet(doc, "Under legislative consideration; not yet enacted.", bold_label="Status")
bullet(doc, "https://rev-log.com/washington-becomes-third-us-state-to-introduce-textile-epr-bill/ | https://www.valpak.co.uk/usa-textiles-epr-whats-coming-for-producers-in-california-and-new-york/", bold_label="Source")

# ── REGION: LATIN AMERICA ─────────────────────────────────────────────────────
h1(doc, "Latin America")

h2(doc, "Chile — REP Law Textile EPR Development")
status_badge(doc, "Consultation")
body(doc,
    "Chile has taken the most advanced position on textile EPR in Latin America. Textiles were "
    "formally added to Chile's REP Law (Ley REP) list of priority products in June 2025. "
    "The Ministry of Environment is progressing the regulatory framework, with collection "
    "targets aimed for 2029."
)
bullet(doc, "June 2025: Textiles designated as a priority product under Ley REP.", bold_label="Status")
bullet(doc, "Regulatory process ongoing 2025–2026; collection and recycling targets expected for 2029.", bold_label="Timeline")
bullet(doc, "Producers required to submit 2024 commercialisation data by 15 September 2025 (information request stage).", bold_label="Data collection")
bullet(doc, "Fee structure not yet determined.", bold_label="Costs")
bullet(doc, "Chile's Draft Circular Economy Strategy for Textiles (published Aug 2024) sets a 2040 vision for full circularity.", bold_label="Wider context")
bullet(doc, "Chile imports 60,000+ tonnes/year of second-hand clothing; up to 39,000 tonnes end up in the Atacama Desert.", bold_label="Problem scale")
bullet(doc, "https://www.ellenmacarthurfoundation.org/epr-for-textiles-in-chile | https://www.complianceandrisks.com/blog/chiles-draft-strategy-for-a-circular-textiles-sector-by-2040/", bold_label="Source")

divider(doc)

h2(doc, "Brazil — EPR / Reverse Logistics System")
status_badge(doc, "Under Consideration")
body(doc,
    "Brazil operates a sector-based reverse logistics EPR system. Textiles are not yet a "
    "designated priority product under the national framework, but the sector is under "
    "increasing policy scrutiny."
)
bullet(doc, "Textiles are not yet formally included in Brazil's reverse logistics EPR system.", bold_label="Status")
bullet(doc, "Policy discussion ongoing; no formal timeline published.", bold_label="Timeline")
bullet(doc, "https://rev-log.com/global-epr-circular-economy-trends-2025-2026/", bold_label="Source")

# ── REGION: ASIA-PACIFIC ──────────────────────────────────────────────────────
h1(doc, "Asia-Pacific")

h2(doc, "Australia — Seamless Clothing Stewardship Scheme")
status_badge(doc, "Voluntary")
body(doc,
    "Australia's national clothing stewardship scheme, Seamless, launched in 2024, remains "
    "voluntary. Projects ran September 2025 – February 2026, with outcomes now being assessed "
    "to build the case for a mandatory national model."
)
bullet(doc, "Projects ran 30 September 2025 – 10 February 2026; data now being collated for a scalable national model.", bold_label="Recent activity")
bullet(doc, "Government has signalled it will mandate the programme if voluntary participation remains insufficient.", bold_label="Mandatory trigger")
bullet(doc, "4¢ per new garment placed on market (recommended voluntary contribution).", bold_label="Contribution")
bullet(doc, "Covers all new clothing imported into or manufactured in Australia; excludes footwear and accessories.", bold_label="Scope")
bullet(doc, "Target: reduce 200,000 tonnes of annual textile waste by 2030.", bold_label="Target")
bullet(doc, "https://www.seamlessaustralia.com | https://expra.eu/2026/03/22/australias-epr-journey-learning-from-europes-pro-success/", bold_label="Source")

divider(doc)

h2(doc, "Japan & South Korea — Textile EPR Frameworks")
status_badge(doc, "Active")
body(doc,
    "Both Japan and South Korea operate established EPR frameworks covering textile waste "
    "management, with requirements for manufacturers to manage post-consumer textile waste. "
    "No significant new legislative changes were identified in the last month."
)
bullet(doc, "Japan and South Korea both have active EPR policies requiring manufacturers to manage post-consumer textile waste.", bold_label="Status")
bullet(doc, "No major new regulatory developments identified in the April–May 2026 window.", bold_label="Recent updates")
bullet(doc, "https://deutsche-recycling.com/blog/epr-in-asia-pacific/", bold_label="Source")

divider(doc)

h2(doc, "India — Textile EPR Under Consideration")
status_badge(doc, "Under Consideration")
body(doc,
    "India has established EPR frameworks for packaging, batteries and e-waste, but textiles "
    "remain under policy consideration for domestic regulation. However, EU textile EPR rules "
    "are already affecting Indian garment exporters."
)
bullet(doc, "Textiles are under policy consideration; no formal domestic textile EPR scheme enacted.", bold_label="Domestic status")
bullet(doc, "EU Directive 2025/1892 creates compliance obligations for Indian exporters supplying the EU market.", bold_label="Export impact")
bullet(doc, "Recycling clusters (e.g., Panipat) are scaling up to meet projected EPR demand from EU markets.", bold_label="Industry response")
bullet(doc, "https://www.magnumresources.co.in/news/india-textile-waste-chain-epr-rules-2026", bold_label="Source")

divider(doc)

h2(doc, "China — Zero Waste Cities Initiative")
status_badge(doc, "Active")
body(doc,
    "China's 'Zero Waste City' initiative mandates comprehensive waste management including "
    "textile recycling in designated cities such as Shenzhen. No formal national textile EPR "
    "scheme is in place, but mandatory collection and recycling obligations exist at the city "
    "level."
)
bullet(doc, "No national textile-specific EPR legislation.", bold_label="Status")
bullet(doc, "City-level mandatory textile recycling in Zero Waste Cities.", bold_label="Mechanism")
bullet(doc, "https://deutsche-recycling.com/blog/epr-in-asia-pacific/", bold_label="Source")

# ── REGION: AFRICA & MIDDLE EAST ─────────────────────────────────────────────
h1(doc, "Africa & Middle East")

h2(doc, "United Arab Emirates — EPR Initiatives in Development")
status_badge(doc, "Pre-Legislative")
body(doc,
    "The UAE is developing EPR initiatives for textiles under its National Waste Management "
    "Strategy 2021–2031. The region's first textile recycling plant has been launched with "
    "an initial capacity of 2,000 metric tonnes/year."
)
bullet(doc, "UAE Ministry working on EPR initiatives expected to come into effect in the near future.", bold_label="Status")
bullet(doc, "~500 million garments consumed annually in UAE; ~210,000 tonnes discarded; up to 90% currently landfilled.", bold_label="Scale")
bullet(doc, "National Waste Management Strategy 2021–2031 sets recycling and waste reduction targets.", bold_label="Policy framework")
bullet(doc, "https://www.wasterecyclingmag.com/top-stories/recycling/on-the-path-to-textile-circularity-in-the-uae/", bold_label="Source")

divider(doc)

h2(doc, "South Africa — Sustainability Policy Framework")
status_badge(doc, "Pre-Legislative")
body(doc,
    "South Africa has a broader sustainability and waste management policy framework, with "
    "EPR currently focused on packaging, paper, glass and tyres. Textile EPR is not yet "
    "legislated but the sector is growing in policy attention."
)
bullet(doc, "No dedicated textile EPR scheme enacted.", bold_label="Status")
bullet(doc, "Government enacting legislation and policy measures for waste reduction and circular economy; textiles under informal consideration.", bold_label="Policy")
bullet(doc, "https://www.wasterecyclingmea.com/navigating-the-complexities-of-textile-waste-management", bold_label="Source")

divider(doc)

h2(doc, "Africa (Wider) — Fast Fashion Waste Impact")
status_badge(doc, "Pre-Legislative")
body(doc,
    "Sub-Saharan Africa — particularly Ghana (Kantamanto market) and Kenya — is at the "
    "frontline of the global fast fashion waste crisis, receiving millions of tonnes of "
    "second-hand and unsorted clothing from the EU, US and Asia annually. No formal textile "
    "EPR schemes exist in the region, but international pressure is growing."
)
bullet(doc, "No formal textile EPR schemes in sub-Saharan Africa.", bold_label="Status")
bullet(doc, "The EU's Waste Shipment Regulation (WSR, in force June 2024) is beginning to restrict exports of mixed/unsorted textile waste to non-OECD countries.", bold_label="Relevant EU rule")
bullet(doc, "Growing advocacy at UNECE and ECLAC for producer responsibility obligations on second-hand clothing exports.", bold_label="International")
bullet(doc, "https://unece.org/media/press/392815", bold_label="Source")

# ── UPCOMING DEADLINES TABLE ──────────────────────────────────────────────────
h1(doc, "Upcoming Consultations & Key Deadlines")

table = doc.add_table(rows=1, cols=4)
table.style = "Table Grid"
table.alignment = WD_TABLE_ALIGNMENT.LEFT

hdr_cells = table.rows[0].cells
hdr_texts = ["Date", "Jurisdiction", "Development", "Action Required"]
for i, (cell, text) in enumerate(zip(hdr_cells, hdr_texts)):
    shade_cell(cell, "004664")
    p = cell.paragraphs[0]
    run = p.add_run(text)
    run.font.name = "Calibri"
    run.font.size = Pt(9)
    run.font.bold = True
    run.font.color.rgb = WHITE

rows_data = [
    ("19 July 2026",       "EU",              "ESPR ban on destruction of unsold textiles takes effect for large companies",                         "Immediately review stock management; prepare destruction alternative protocols"),
    ("1 July 2026",        "US — California", "SB 707: Producers must join Landbell USA (Circul8 PRO); registration open now",                       "Register immediately; monitor AAFA legal challenge outcome"),
    ("1 August 2026",      "Netherlands",     "Annual report for 2025 volumes due to Rijkswaterstaat; €0.24/kg service fee applies",                  "Submit annual data report and pay service fee"),
    ("October 2026",       "France",          "Refashion: Full eco-modulation enforcement; third-party eco-scores may be imposed on non-compliant brands", "Ensure eco-modulation disclosure is complete and accurate"),
    ("Q4 2026",            "France",          "Loi Violland standstill period ends; revised bill may be reintroduced",                                "Monitor European Commission/France negotiations"),
    ("31 Dec 2026",        "US — New York",   "S3217 (if enacted): Producer collection plan submission deadline",                                     "Track bill progress; prepare producer plan if enacted"),
    ("1 Jan 2027",         "US — Washington", "HB 1420 (if enacted): Producers must join PRO",                                                        "Track bill progress; prepare PRO membership if enacted"),
    ("Feb 2027",           "Netherlands",     "Footwear added to textile EPR scope",                                                                  "Register footwear products if not already covered"),
    ("2 March 2027",       "EU",              "ESPR disclosure obligations begin (CN codes, volumes destroyed, weight, diversion rates)",              "Implement internal tracking systems for unsold inventory"),
    ("17 June 2027",       "Germany",         "Target transposition date for EU Directive 2025/1892 into national law",                               "Monitor German legislative progress"),
    ("March 2027",         "US — California", "Landbell USA PRO needs assessment due",                                                                "Engage with PRO planning process"),
    ("By June 2027",       "All EU",          "All Member States must transpose EU Directive 2025/1892",                                              "Monitor national transposition progress"),
    ("1 July 2028",        "US — California", "Earliest date for full SB 707 implementation",                                                         "Prepare for full programme requirements"),
    ("17 April 2028",      "All EU",          "Fully operational national textile EPR schemes required",                                              "Ensure registration and compliance in all EU markets"),
]

for date, juris, dev, action in rows_data:
    row = table.add_row()
    cells = row.cells
    data = [date, juris, dev, action]
    for i, (cell, text) in enumerate(zip(cells, data)):
        if i == 0:
            shade_cell(cell, "E8F4F8")
        p = cell.paragraphs[0]
        run = p.add_run(text)
        run.font.name = "Calibri"
        run.font.size = Pt(8)
        if i == 0:
            run.font.bold = True
            run.font.color.rgb = DARK_BLUE

doc.add_paragraph()

# ── SOURCES ───────────────────────────────────────────────────────────────────
h1(doc, "Sources")

sources = [
    ("European Commission — ESPR unsold goods ban (Feb 2026)", "https://environment.ec.europa.eu/news/new-eu-rules-stop-destruction-unsold-clothes-and-shoes-2026-02-09_en"),
    ("European Commission — Revised Waste Framework Directive (Oct 2025)", "https://environment.ec.europa.eu/news/revised-waste-framework-directive-enters-force-2025-10-16_en"),
    ("CMS Law — EU finalises new waste rules: textile EPR (Sep 2025)", "https://cms-lawnow.com/en/ealerts/2025/09/eu-finalises-new-waste-rules-textile-epr-obligations-and-the-next-esg-compliance-frontier"),
    ("CMS Law — New EU rules on unsold textiles (Feb 2026)", "https://cms-lawnow.com/en/ealerts/2026/02/new-eu-rules-to-prevent-the-destruction-of-unsold-textiles"),
    ("WWD — French anti-fast-fashion law stalls as Brussels objects", "https://wwd.com/sourcing-journal/sustainability/france-anti-fast-fashion-law-european-commission-1238937964/"),
    ("H2 Compliance — EU Textile EPR member state progress", "https://h2compliance.com/eu-textile-epr-legislation-member-states-update/"),
    ("Reverse Logistics Group — Italy targets 2026 textile EPR launch", "https://rev-log.com/italy-targets-2026-launch-for-national-textile-epr/"),
    ("UKFT — Italy confirms textile EPR by 2026 (Nov 2025)", "https://ukft.org/italy-textile-epr-nov25/"),
    ("Global Textile Times — EU to ban destruction of unsold clothes from July 2026", "https://www.globaltextiletimes.com/sustainability/eu-to-ban-destruction-of-unsold-clothes-from-july-2026/"),
    ("Wastepack Group — Industry renews push for mandatory UK EPR for textiles (Feb 2026)", "https://www.wastepackgroup.co.uk/2026/02/06/push-for-mandatory-textiles-epr-uk/"),
    ("ERP Recycling — What UK textiles EPR means for your business (Feb 2026)", "https://erp-recycling.org/uk/news-and-events/2026/02/what-uk-textiles-epr-means-for-your-business/"),
    ("Resource Recycling — California selects Landbell USA as PRO (Mar 2026)", "https://resource-recycling.com/recycling/2026/03/02/california-selects-landbell-usa-as-pro-for-textile-epr/"),
    ("Resource Recycling — AAFA challenges SB 707 PRO selection (Apr 2026)", "https://resource-recycling.com/recycling/2026/04/02/apparel-retailer-organization-challenges-sb-707-textile-pro-selection/"),
    ("Sidley — EPR deadlines are here (May 2026)", "https://environmentalhealthsafetybrief.sidley.com/2026/05/05/extended-producer-responsibility-deadlines-are-here-what-companies-complying-with-packaging-and-textile-epr-need-to-do-now/"),
    ("CalRecycle — Textile PRO application page", "https://calrecycle.ca.gov/epr/textiles/textileproapp/"),
    ("Waste Dive — Textile EPR back on agenda in Washington, New York", "https://www.wastedive.com/news/epr-textiles-pro-recycle-reuse-repair-bills-california-new-york-washington/810738/"),
    ("Compliance & Risks — EPR for textiles: Washington and New York make the first move", "https://www.complianceandrisks.com/blog/extended-producer-responsibility-for-textiles-washington-and-new-york-make-the-first-move/"),
    ("ILT Netherlands — Extended Producer Responsibility for textiles", "https://english.ilent.nl/topics/extended-producer-responsibility/epr-textile"),
    ("Ellen MacArthur Foundation — EPR for textiles in Chile", "https://www.ellenmacarthurfoundation.org/epr-for-textiles-in-chile"),
    ("Seamless Australia — Clothing stewardship scheme", "https://www.seamlessaustralia.com/our-programs/clothing-system"),
    ("EXPRA — Australia's EPR journey: learning from Europe's PRO success (Mar 2026)", "https://expra.eu/2026/03/22/australias-epr-journey-learning-from-europes-pro-success/"),
    ("Waste & Recycling MEA — Navigating textile waste management", "https://www.wasterecyclingmea.com/navigating-the-complexities-of-textile-waste-management"),
    ("Magnum Resources — India textile waste chain and EPR rules 2026", "https://www.magnumresources.co.in/news/india-textile-waste-chain-epr-rules-2026"),
    ("Deutsche Recycling — EPR in Asia Pacific", "https://deutsche-recycling.com/blog/epr-in-asia-pacific/"),
    ("UNECE — Second-hand clothes and environmental impact", "https://unece.org/media/press/392815"),
    ("Carbonfact — Overview of all textile EPR laws", "https://www.carbonfact.com/blog/policy/textile-epr-overview"),
    ("Refashion — Eco-modulation guide 2025", "https://pro.refashion.fr/sites/default/files/fichiers/guide_ecomodulation_english_refashion2025.pdf"),
    ("Reconomy — EPR in 2026: Key dates, business impacts, and how to prepare", "https://www.reconomy.com/2026/01/21/extended-producer-responsibility-in-2026/"),
]

for title, url in sources:
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(1)
    pf.space_after  = Pt(2)
    r1 = p.add_run(f"{title} — ")
    set_run_font(r1, 8, color=BODY_GREY)
    r2 = p.add_run(url)
    set_run_font(r2, 8, color=BLUE)

# ── FOOTER NOTE ───────────────────────────────────────────────────────────────
doc.add_paragraph()
divider(doc)
p = doc.add_paragraph()
run = p.add_run(
    "Valpak by Reconomy | EPR Compliance Intelligence | www.valpak.co.uk | "
    "Prepared 18 May 2026. This report is based on information available at time of publication. "
    "EPR legislation changes frequently; always verify current requirements with official sources."
)
set_run_font(run, 7, color=RGBColor(0x9B, 0x9B, 0x9B))
p.paragraph_format.space_before = Pt(4)

# ── SAVE ──────────────────────────────────────────────────────────────────────
output_path = "/home/user/outputs/Textile_EPR_Global_Update_May2026.docx"
doc.save(output_path)
print(f"Report saved to: {output_path}")
