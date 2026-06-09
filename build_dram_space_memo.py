from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


DOC_PATH = "/Users/drrickzhang/Documents/New project/dram-space-etf-memo-2026-06-09.docx"


def set_cell_text(cell, text, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_after = Pt(3)
    run = p.add_run(text)
    run.bold = bold
    run.font.name = "Calibri"
    run._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    run._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    run.font.size = Pt(10)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


def shade_cell(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_paragraph_spacing(paragraph, before=0, after=6, line=1.1):
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(before)
    fmt.space_after = Pt(after)
    fmt.line_spacing = line


def add_bullet(document, text, bold_label=None):
    p = document.add_paragraph(style="List Bullet")
    p.paragraph_format.left_indent = Inches(0.25)
    p.paragraph_format.first_line_indent = Inches(-0.18)
    set_paragraph_spacing(p, after=5)
    if bold_label:
        run = p.add_run(f"{bold_label}: ")
        run.bold = True
    p.add_run(text)
    return p


def add_source(document, label, url):
    p = document.add_paragraph()
    p.style = document.styles["Normal"]
    set_paragraph_spacing(p, after=4)
    p.add_run(f"{label}: ").bold = True
    p.add_run(url)
    p.runs[-1].font.color.rgb = RGBColor(5, 99, 193)


doc = Document()
section = doc.sections[0]
section.top_margin = Inches(1.0)
section.bottom_margin = Inches(1.0)
section.left_margin = Inches(1.0)
section.right_margin = Inches(1.0)
section.header_distance = Inches(0.49)
section.footer_distance = Inches(0.49)

styles = doc.styles
styles["Normal"].font.name = "Calibri"
styles["Normal"]._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
styles["Normal"]._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
styles["Normal"].font.size = Pt(11)

for style_name, size, color in [
    ("Heading 1", 16, RGBColor(46, 116, 181)),
    ("Heading 2", 13, RGBColor(46, 116, 181)),
    ("Heading 3", 12, RGBColor(31, 77, 120)),
]:
    style = styles[style_name]
    style.font.name = "Calibri"
    style._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    style._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    style.font.size = Pt(size)
    style.font.bold = True
    style.font.color.rgb = color

title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.LEFT
set_paragraph_spacing(title, after=4)
run = title.add_run("DRAM And Space ETF Memo")
run.font.name = "Calibri"
run._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
run._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
run.font.size = Pt(22)
run.font.bold = True
run.font.color.rgb = RGBColor(11, 37, 69)

subtitle = doc.add_paragraph()
set_paragraph_spacing(subtitle, after=10)
subtitle_run = subtitle.add_run(
    "Current as of June 9, 2026 | Focus: DRAM exposure via ETFs and a practical public-market proxy for the NASA / space theme"
)
subtitle_run.italic = True
subtitle_run.font.color.rgb = RGBColor(89, 89, 89)

lead = doc.add_paragraph()
set_paragraph_spacing(lead, after=8, line=1.12)
lead.add_run("Bottom line: ").bold = True
lead.add_run(
    "there is no clean pure-play DRAM ETF, so the best liquid DRAM expression is still Micron, with "
    "SMH and SOXX as broader semiconductor wrappers. For the NASA theme, NASA itself is not investable; "
    "UFO is the cleaner pure-play space ETF, while ARKX is the broader active space-and-defense basket."
)

doc.add_heading("Executive View", level=1)
add_bullet(
    doc,
    "The memory cycle still looks fundamentally strong because AI and HBM demand have tightened supply and lifted pricing.",
    "DRAM thesis",
)
add_bullet(
    doc,
    "At today’s levels I would rather scale in than chase. The theme is strong, but near-term prices already reflect a lot of peak-cycle optimism.",
    "Valuation stance",
)
add_bullet(
    doc,
    "For diversified exposure, SMH is the more concentrated, momentum-heavy semiconductor ETF; SOXX is the cleaner broad semi ETF alternative.",
    "ETF choice",
)
add_bullet(
    doc,
    "For space, UFO is closer to a thematic basket, while ARKX now explicitly mixes space with defense innovation. If you want the highest-beta upside, the real torque still sits in single names like Rocket Lab and AST SpaceMobile.",
    "Space stance",
)

doc.add_heading("1. DRAM As An ETF", level=1)
p = doc.add_paragraph()
set_paragraph_spacing(p, after=8, line=1.12)
p.add_run("Key point: ").bold = True
p.add_run(
    "there is no true DRAM ETF. If you want listed DRAM exposure, you are effectively choosing among "
    "1) Micron as the direct equity expression, 2) SMH as a concentrated semiconductor ETF with meaningful Micron weight, or "
    "3) SOXX as a broader semiconductor basket with a lower single-stock concentration profile."
)

table = doc.add_table(rows=1, cols=5)
table.alignment = WD_TABLE_ALIGNMENT.LEFT
table.style = "Table Grid"
table.autofit = False
widths = [1.1, 1.0, 1.2, 1.6, 1.6]
for row in table.rows:
    for idx, width in enumerate(widths):
        row.cells[idx].width = Inches(width)

headers = ["Proxy", "Price", "Nearest Support", "Resistance Zone", "What You Own"]
for i, header in enumerate(headers):
    set_cell_text(table.rows[0].cells[i], header, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    shade_cell(table.rows[0].cells[i], "F2F4F7")

dram_rows = [
    ("MU", "$931.03", "$865 panic low; $916-$925 near-term demand", "$949-$989; above that opens a retest of $1,035-$1,089", "The direct DRAM and HBM cycle"),
    ("SMH", "$591.64", "$570-$586", "$606-$613 first; $628-$643 major", "Concentrated semi exposure with Micron plus NVDA, TSM, AMD and equipment"),
    ("SOXX", "$562.73", "$558-$563 snapshot support", "$571-$589", "Broader semi basket with sizable Micron exposure but less concentration than SMH"),
]
for row in dram_rows:
    cells = table.add_row().cells
    for i, value in enumerate(row):
        align = WD_ALIGN_PARAGRAPH.CENTER if i in (0, 1) else WD_ALIGN_PARAGRAPH.LEFT
        set_cell_text(cells[i], value, align=align)

p = doc.add_paragraph()
set_paragraph_spacing(p, before=6, after=6, line=1.12)
p.add_run("Interpretation: ").bold = True
p.add_run(
    "SMH is the better choice if you want a higher-conviction AI-and-memory expression and can tolerate concentration. "
    "SOXX is better if you want sector exposure with less reliance on the top few names. If your thesis is specifically that DRAM stays scarce and profitable, the ETF wrappers dilute the call."
)

doc.add_heading("Why I Would Not Force A DRAM ETF", level=2)
add_bullet(
    doc,
    "Micron reported fiscal Q2 FY2026 revenue of $23.86B and non-GAAP EPS of $12.20, then guided fiscal Q3 revenue to roughly $33.5B and EPS to $18.90 +/- $0.40. That is extraordinary operating leverage, but it is mostly a Micron story rather than an ETF story.",
)
add_bullet(
    doc,
    "SMH’s official holdings show Micron at about 8.12% of assets as of June 3, 2026, so you are still buying a lot of Nvidia, TSMC, AMD, Broadcom, Intel and other semis rather than a clean DRAM bet.",
)
add_bullet(
    doc,
    "SOXX’s official holdings also include Micron at roughly 9.88% per BlackRock’s holdings page, but the fund is framed as a broad semiconductor index product rather than a memory-cycle vehicle.",
)

doc.add_heading("2. NASA As A Space ETF", level=1)
p = doc.add_paragraph()
set_paragraph_spacing(p, after=8, line=1.12)
p.add_run("Important framing: ").bold = True
p.add_run(
    "NASA is not an ETF and cannot be owned directly. The investable translation is to treat NASA as the public-sector demand anchor for launch, satellites, communications, and defense-adjacent space infrastructure, then own the listed beneficiaries through ETFs or single names."
)

space_table = doc.add_table(rows=1, cols=5)
space_table.alignment = WD_TABLE_ALIGNMENT.LEFT
space_table.style = "Table Grid"
space_table.autofit = False
for row in space_table.rows:
    for idx, width in enumerate(widths):
        row.cells[idx].width = Inches(width)
space_headers = ["Proxy", "Price", "Nearest Support", "Resistance Zone", "What You Own"]
for i, header in enumerate(space_headers):
    set_cell_text(space_table.rows[0].cells[i], header, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    shade_cell(space_table.rows[0].cells[i], "F2F4F7")

space_rows = [
    ("UFO", "$53.99", "$53.40-$54.00", "$56.00 then $60-$62", "Cleaner pure-play space ETF with launch, satellite and orbital infrastructure exposure"),
    ("ARKX", "$33.91", "$33.60-$34.00", "$34.70-$35.50 then $36.70-$37.90", "Active space-and-defense innovation basket; broader and less pure than UFO"),
    ("RKLB", "$109.93", "$107.90-$110.00", "$118-$120 first; then prior $143-$151", "Highest-quality listed launch platform, but much higher single-name risk"),
    ("ASTS", "$93.03", "$91.00-$93.00", "$97-$101 first; then $118-$134", "Higher-beta direct-to-device satellite thesis with more execution risk"),
]
for row in space_rows:
    cells = space_table.add_row().cells
    for i, value in enumerate(row):
        align = WD_ALIGN_PARAGRAPH.CENTER if i in (0, 1) else WD_ALIGN_PARAGRAPH.LEFT
        set_cell_text(cells[i], value, align=align)

doc.add_heading("What Changed In The Space ETF Landscape", level=2)
add_bullet(
    doc,
    "Procure’s UFO remains the cleaner thematic ETF because it is purpose-built around the space industry and states an 80% policy tied to its underlying space index methodology.",
)
add_bullet(
    doc,
    "ARKX is no longer just a space exploration product. ARK’s official materials say the fund was renamed the ARK Space & Defense Innovation ETF effective November 23, 2025, and it now explicitly includes defense innovation in the mandate.",
)
add_bullet(
    doc,
    "That means ARKX can work if you want an active manager to blend space, autonomy, defense and enabling technologies. If you want a closer NASA-style public-market proxy, UFO is cleaner."
)

doc.add_heading("3. Practical Strategy", level=1)
add_bullet(
    doc,
    "If your main conviction is memory pricing staying strong, I would rank the vehicles MU first, SMH second, SOXX third.",
    "For DRAM",
)
add_bullet(
    doc,
    "If your main conviction is a multi-year space buildout, I would use UFO as the ETF core and then add small position sizes in RKLB or ASTS only if you want more upside and can absorb large drawdowns.",
    "For space",
)
add_bullet(
    doc,
    "I would not size either theme as a full position all at once on June 9, 2026. Both semis and space have already had major runs, so the better setup is tranche buying on pullbacks into support rather than momentum chasing into resistance.",
    "Entry discipline",
)
add_bullet(
    doc,
    "A simple implementation would be 50% initial size near support, 25% on confirmation that resistance is reclaimed, and 25% reserved for volatility or earnings/event dislocations.",
    "Execution",
)

doc.add_heading("4. Sources", level=1)
add_source(doc, "Micron Q2 FY2026 results", "https://investors.micron.com/news-releases/news-release-details/micron-technology-inc-reports-results-second-quarter-fiscal-2026")
add_source(doc, "VanEck Semiconductor ETF (SMH) holdings", "https://www.vaneck.com/us/en/investments/semiconductor-etf-smh/")
add_source(doc, "iShares Semiconductor ETF (SOXX) fund page", "https://www.ishares.com/us/products/239705/ishares-phlx-semiconductor-etf/")
add_source(doc, "Procure Space ETF (UFO) official page", "https://procureetfs.com/ufo/")
add_source(doc, "ARKX official fund page", "https://www.ark-funds.com/funds/arkx")

footer = section.footer.paragraphs[0]
footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
footer_run = footer.add_run("DRAM / Space ETF Memo")
footer_run.font.size = Pt(9)
footer_run.font.color.rgb = RGBColor(89, 89, 89)

doc.save(DOC_PATH)
print(DOC_PATH)
