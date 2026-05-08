---
name: epr-research-assistant
description: "Research and report on new and developing Extended Producer Responsibility (EPR) legislation worldwide. Use this skill whenever the user asks about EPR legislation, EPR updates, producer responsibility regulations, EPR compliance, take-back schemes, or any mention of EPR combined with electronics, batteries, packaging, or textiles. Also trigger when the user asks about waste legislation updates, circular economy regulations, recycling mandates, or product stewardship laws — these are closely related to EPR. Even casual requests like 'what's new in EPR?' or 'any packaging regulation changes?' should trigger this skill. Always use this skill rather than answering EPR legislation questions from memory, because EPR law changes frequently and the user needs current, sourced information."
---

# EPR Research Assistant

A skill for researching and reporting on new and developing Extended Producer Responsibility (EPR) legislation across the globe, covering Electronics, Batteries, Packaging, and Textiles. Reports are delivered using the branded Valpak by Reconomy Word template.

## What is EPR?

Extended Producer Responsibility (EPR) is an environmental policy approach where producers are given significant responsibility — financial and/or operational — for the treatment or disposal of post-consumer products. EPR legislation is expanding rapidly worldwide, with new schemes being introduced and existing ones being reformed.

## Workflow

### Step 1: Gather User Requirements

Before conducting any research, ask the user two questions:

1. **Category scope**: Which product categories should the research cover?
   - Electronics (WEEE / e-waste)
   - Batteries
   - Packaging
   - Textiles
   - All of the above

2. **Time window**: How far back should the research look? (e.g., last 3 months, last 6 months, last year, last 2 years)

If the user has already specified these in their request, confirm your understanding and proceed.

### Step 2: Conduct Web Research

Use web search extensively to find current EPR legislation developments. This is a research-heavy skill — expect to make **10-20+ search calls** per report to ensure comprehensive coverage.

**Search strategy by category:**

For each selected category, search across multiple regions and angles:

- **Electronics**: Search for WEEE directive updates, e-waste regulations, right to repair legislation, electronics take-back schemes
- **Batteries**: Search for battery regulation (especially EU Battery Regulation), collection targets, battery passport requirements, lithium-ion recycling mandates
- **Packaging**: Search for packaging waste directives, single-use plastic bans, deposit return schemes (DRS), packaging tax, recycled content mandates
- **Textiles**: Search for textile waste regulations, fast fashion legislation, textile collection mandates, eco-design requirements for textiles

**Regional coverage — search all major regions:**

- **Europe**: EU-wide directives + individual member state implementations, UK
- **North America**: US (federal + key states like California, Maine, Oregon, Colorado), Canada (federal + provincial)
- **Asia-Pacific**: China, Japan, South Korea, India, Australia, Southeast Asia
- **Latin America**: Brazil, Chile, Colombia, Mexico
- **Africa & Middle East**: South Africa, Kenya, UAE, Saudi Arabia
- **Other**: Any emerging EPR markets

**What to look for in each piece of legislation:**

For every regulation or legislative development found, try to capture:

- **What it is**: Name of the legislation/regulation, brief description of what it covers
- **Status**: Proposed / consultation / enacted / in force / amended
- **Source material**: Direct links to the legislation text, government consultation pages, official announcements, or authoritative news coverage
- **Timeline**: Key dates — when introduced, consultation deadlines, transposition dates, enforcement dates, phase-in periods
- **Costs**: Any known compliance costs, fees, eco-contributions, or modulated fee structures. If costs are not yet determined, note this
- **Reporting requirements**: What producers need to report, to whom, how often, and any registration requirements
- **System type**: Whether the scheme is/will be a monopoly system (single PRO — Producer Responsibility Organisation) or competitive (multiple PROs). Note the name(s) of PROs if known

Use `web_fetch` to read full articles and official pages when search snippets don't provide enough detail. Prioritise official government sources, EU/national legislation databases, and reputable industry publications.

### Step 3: Generate the Report Using the Valpak Template

Reports MUST be produced using the branded Valpak by Reconomy Word template. Do NOT create documents from scratch with docx-js. Instead, use the edit-existing-document approach from the docx skill (unpack → edit XML → repack) to populate the template with research content.

#### Template Location

The template file is bundled with this skill at:
```
assets/Valpak_Template.docx
```
Copy it to your working directory before editing.

#### Template Details

The Valpak template uses the **Reconomy 2019** theme with these key design properties:

**Page setup:**
- A4 page size (11900 × 16840 DXA)
- Margins: top 755, right 679, bottom 2285, left 873 DXA
- Different first page header/footer (branded cover page background vs standard header)

**Brand colours (use these throughout):**
- Dark blue (dk1): `004664` — used for Title, Heading 2, Heading 4, bullet colours
- Blue (dk2): `366DE1` — used for Heading 3, Subheading, Quote style
- Green (lt2): `00CC50` — used for Heading 1, numbered list markers, hyperlinks
- White (lt1): `FFFFFF`
- Accent blue: `005495` — used for TOC entries

**Typography:**
- Normal text: Montserrat Light, 8pt (size 16 half-pts), colour `3C3C3C`, spacing before/after 240
- Title: Montserrat Bold, 46pt (size 92), colour `004664`
- Subheading: 24pt (size 48), colour `366DE1`
- Heading 1: Montserrat Bold, 16pt (size 32), colour `00CC50`, spacing before 600
- Heading 2: Montserrat Medium, 13pt (size 26), colour `004664`, spacing before 480
- Heading 3: 11pt (size 22), colour `366DE1`, spacing before 120
- Heading 4: Montserrat SemiBold, 9pt (size 18), colour `004664`, bold

**Images/Branding:**
- `image2.jpg` — first page header background (large cover page graphic with Valpak logo, blue/green swoosh)
- `image1.jpg` — default header background for all other pages (Valpak logo top-right, subtle swoosh bottom-right)
- Footer on non-first pages: Valpak company details and registered info

**List styles:**
- Bullet lists: green (`00CC50`) or dark blue (`004664`) bullet markers
- Numbered lists: green (`00CC50`) or dark blue (`004664`) numbers

#### How to Edit the Template

Follow the docx skill's "Editing Existing Documents" workflow. Read the docx SKILL.md first for full instructions. The high-level steps are:

1. **Copy the template** to your working directory:
   ```bash
   cp <skill-path>/assets/Valpak_Template.docx /home/claude/report.docx
   ```

2. **Unpack** the template:
   ```bash
   python /mnt/skills/public/docx/scripts/office/unpack.py /home/claude/report.docx /home/claude/unpacked/
   ```

3. **Edit `unpacked/word/document.xml`** — replace the placeholder content with the actual report content. The template contains placeholder text ("Title here", "Subheading", "Heading 1", lorem ipsum, etc.). Replace these with real EPR report content while preserving the XML structure and style references.

   Key style IDs to use when building content:
   - `Title` — for the report title on the cover page
   - `Subheading` — for the subtitle/date line on the cover page
   - `Heading1` — for major section headers (e.g., "Executive Summary", "Electronics", "Batteries")
   - `Heading2` — for country/region sub-sections
   - `Heading3` — for individual legislation items
   - `Heading4` — for sub-details within legislation items
   - `Normal` — for body text paragraphs
   - `ListParagraph` — for bullet lists
   - `NumberedList` — for numbered lists
   - `TOC1`, `TOC2`, `TOC3` — for table of contents entries (these are already styled in the template)

   When adding new paragraphs, follow this XML pattern:
   ```xml
   <w:p>
     <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
     <w:r><w:t>Executive Summary</w:t></w:r>
   </w:p>
   <w:p>
     <w:pPr><w:pStyle w:val="Normal"/></w:pPr>
     <w:r><w:t>Body text goes here...</w:t></w:r>
   </w:p>
   ```

   For hyperlinks, add a relationship in `unpacked/word/_rels/document.xml.rels` and reference it:
   ```xml
   <w:hyperlink r:id="rIdNNN">
     <w:r>
       <w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr>
       <w:t>Link text</w:t>
     </w:r>
   </w:hyperlink>
   ```

4. **Repack** the document:
   ```bash
   python /mnt/skills/public/docx/scripts/office/pack.py /home/claude/unpacked/ /home/claude/output_report.docx --original /home/claude/report.docx
   ```

5. **Copy to outputs**:
   ```bash
   cp /home/claude/output_report.docx /mnt/user-data/outputs/
   ```

#### Report Content Structure

When populating the template, use this content structure:

```
Title:      EPR Legislation Update — [Categories] — [Date Range]
Subheading: Prepared [Today's date]

Contents (TOC — list the sections with page references if possible)

Heading 1:  Executive Summary
Normal:     Brief overview of key developments and trends across all researched categories and regions.

Heading 1:  [Category name, e.g., "Electronics (WEEE)"]

  Heading 2:  [Country/Region, e.g., "European Union"]

    Heading 3:  [Legislation name]
    Normal:     Description of what it covers
    Normal:     **Status:** Enacted / Proposed / etc.
    Normal:     **Timeline:** Key dates
    Normal:     **Costs:** Known fee structures or "Not yet determined"
    Normal:     **Reporting:** Requirements summary
    Normal:     **System type:** Monopoly / Competitive + PRO names
    Normal:     **Source:** [Hyperlinked source]

  Heading 2:  [Next Country/Region]
    ...

Heading 1:  Upcoming Consultations & Deadlines
(Use a table here — the template supports tables with the brand colours)

Heading 1:  Sources
Normal:     Full list of all sources referenced, with hyperlinks.
```

For the table of contents, note that the template already has TOC styles. You can either generate a static TOC listing the sections manually, or include a TOC field. A static TOC (manually listing sections) is more reliable when generating programmatically.

### Step 4: Deliver and Offer Follow-up

After generating the report:

1. Present the .docx file to the user using `present_files`
2. Briefly summarise the most significant findings (2-3 sentences)
3. Offer to dive deeper into any specific country or category

## Important Notes

- EPR legislation changes frequently. Always use web search — never rely on training data alone for specific regulations, dates, or costs.
- Be transparent about information gaps. If you couldn't find cost data or system type for a particular regulation, say so in the report rather than guessing.
- When in doubt about whether something is "new" or "developing", include it if it falls within the user's time window. It's better to over-include than miss something important.
- Some regions use different terminology: "product stewardship" (Australia/NZ), "take-back" schemes, "circular economy" laws — search for these variants too.
- Always note whether information comes from a primary source (legislation text, government page) or secondary source (news article, industry report).
- The Valpak template MUST be used for all reports. Do not create plain/unstyled documents. The branded template is located in this skill's `assets/` folder.
- When editing the template XML, be careful to preserve all existing header/footer references, image relationships, and section properties. Only replace the body content between the headers/footers.
