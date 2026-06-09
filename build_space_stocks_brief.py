from datetime import date
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUT_PATH = Path("/Users/drrickzhang/Documents/New project/space-stocks-buy-hold-avoid-2026-06-08.docx")

TITLE = "Space Stocks: Buy / Hold / Avoid"
SUBTITLE = (
    "Public Equity Investing brief covering SpaceX IPO implications, Rocket Lab, "
    "AST SpaceMobile, and the NASA / UFO space ETFs"
)

PALETTE = {
    "blue": RGBColor(46, 116, 181),
    "dark": RGBColor(31, 77, 120),
    "ink": RGBColor(11, 37, 69),
    "muted": RGBColor(89, 89, 89),
    "grid": "D9E2F3",
    "header_fill": "EAF1FB",
    "callout_fill": "F4F7FB",
    "buy_fill": "EAF4EA",
    "hold_fill": "FFF4DB",
    "avoid_fill": "FDEBEC",
}

TABLE_WIDTH_DXA = 9360


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_width(cell, width_dxa):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:type"), "dxa")
    tc_w.set(qn("w:w"), str(width_dxa))


def set_table_geometry(table, widths):
    tbl = table._tbl
    tbl_pr = tbl.tblPr

    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:type"), "dxa")
    tbl_w.set(qn("w:w"), str(sum(widths)))

    tbl_layout = tbl_pr.find(qn("w:tblLayout"))
    if tbl_layout is None:
        tbl_layout = OxmlElement("w:tblLayout")
        tbl_pr.append(tbl_layout)
    tbl_layout.set(qn("w:type"), "fixed")

    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:type"), "dxa")
    tbl_ind.set(qn("w:w"), "120")

    tbl_borders = tbl_pr.find(qn("w:tblBorders"))
    if tbl_borders is None:
        tbl_borders = OxmlElement("w:tblBorders")
        tbl_pr.append(tbl_borders)
    for side in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        elem = tbl_borders.find(qn(f"w:{side}"))
        if elem is None:
            elem = OxmlElement(f"w:{side}")
            tbl_borders.append(elem)
        elem.set(qn("w:val"), "single")
        elem.set(qn("w:sz"), "8")
        elem.set(qn("w:space"), "0")
        elem.set(qn("w:color"), PALETTE["grid"])

    tbl_cell_mar = tbl_pr.find(qn("w:tblCellMar"))
    if tbl_cell_mar is None:
        tbl_cell_mar = OxmlElement("w:tblCellMar")
        tbl_pr.append(tbl_cell_mar)
    for side, value in [("top", 80), ("bottom", 80), ("start", 120), ("end", 120)]:
        elem = tbl_cell_mar.find(qn(f"w:{side}"))
        if elem is None:
            elem = OxmlElement(f"w:{side}")
            tbl_cell_mar.append(elem)
        elem.set(qn("w:w"), str(value))
        elem.set(qn("w:type"), "dxa")

    tbl_grid = tbl.tblGrid
    for child in list(tbl_grid):
        tbl_grid.remove(child)
    for width in widths:
        grid_col = OxmlElement("w:gridCol")
        grid_col.set(qn("w:w"), str(width))
        tbl_grid.append(grid_col)

    for row in table.rows:
        for idx, width in enumerate(widths):
            set_cell_width(row.cells[idx], width)


def base_run(run, size=11, bold=False, color=None, italic=False):
    run.font.name = "Calibri"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color or RGBColor(0, 0, 0)


def style_paragraph(paragraph, after=6, before=0, line=1.1, align=WD_ALIGN_PARAGRAPH.LEFT):
    fmt = paragraph.paragraph_format
    fmt.space_after = Pt(after)
    fmt.space_before = Pt(before)
    fmt.line_spacing = line
    paragraph.alignment = align


def add_title_block(doc):
    p = doc.add_paragraph()
    style_paragraph(p, after=3, line=1.0)
    r = p.add_run(TITLE)
    base_run(r, size=22, bold=True, color=PALETTE["ink"])

    p = doc.add_paragraph()
    style_paragraph(p, after=10, line=1.05)
    r = p.add_run(SUBTITLE)
    base_run(r, size=11, color=PALETTE["muted"])

    p = doc.add_paragraph()
    style_paragraph(p, after=12)
    r1 = p.add_run("Date: ")
    base_run(r1, bold=True, color=PALETTE["dark"])
    r2 = p.add_run("June 8, 2026")
    base_run(r2)
    r3 = p.add_run("   |   Data cut: ")
    base_run(r3, bold=True, color=PALETTE["dark"])
    r4 = p.add_run("intraday pricing around 2:06 p.m. CT on June 8, 2026")
    base_run(r4)


def add_heading(doc, text, level=1):
    p = doc.add_paragraph()
    style_paragraph(
        p,
        after=8 if level == 1 else 5,
        before=12 if level == 1 else 8,
        line=1.0,
    )
    r = p.add_run(text)
    if level == 1:
        base_run(r, size=15, bold=True, color=PALETTE["blue"])
    else:
        base_run(r, size=12, bold=True, color=PALETTE["dark"])


def add_body(doc, text):
    p = doc.add_paragraph()
    style_paragraph(p)
    r = p.add_run(text)
    base_run(r)


def add_callout(doc, heading, body):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    set_table_geometry(table, [TABLE_WIDTH_DXA])
    cell = table.cell(0, 0)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    set_cell_shading(cell, PALETTE["callout_fill"])

    p = cell.paragraphs[0]
    style_paragraph(p, after=4, line=1.05)
    r = p.add_run(heading)
    base_run(r, size=11, bold=True, color=PALETTE["ink"])

    p = cell.add_paragraph()
    style_paragraph(p, after=0)
    r = p.add_run(body)
    base_run(r, size=10)


def add_rating_table(doc):
    widths = [1500, 980, 1780, 1780, 3320]
    headers = ["Security", "Rating", "3-Month View", "12-Month View", "Why"]
    rows = [
        [
            "RKLB",
            "Buy",
            "Volatile but attractive on pullbacks",
            "Best public quality name in the space theme",
            "Rocket Lab combines real revenue, backlog, defense exposure, launch cadence, and platform breadth. Q1 2026 revenue was $200.3M with $2.2B backlog, which makes it the strongest listed operating story in the group.",
        ],
        [
            "ASTS",
            "Hold",
            "High-beta and event-driven",
            "Big upside, but financing and execution still dominate",
            "ASTS remains a powerful thematic winner if direct-to-device scales, but current valuation already discounts a lot of future success. The stock is more story-sensitive and drawdown-prone than RKLB.",
        ],
        [
            "NASA ETF",
            "Hold",
            "Useful exposure vehicle, but not a clean SpaceX arbitrage",
            "Reasonable basket for broad theme exposure",
            "NASA offers diversified space exposure plus a SpaceX SPV, but Tema says the SpaceX position is valued at transaction cost and is expected to remain under IPO lockup initially. That tempers near-term mark-to-market upside.",
        ],
        [
            "UFO ETF",
            "Hold",
            "Broader and simpler than single-name risk",
            "Fine if you want passive space exposure without private-mark complexity",
            "UFO gives cleaner public-market exposure to the theme, but it does not own SpaceX and can underperform if investor attention concentrates around the IPO and the highest-quality names.",
        ],
        [
            "Chasing IPO-week space momentum",
            "Avoid",
            "Risk/reward is poor after crowding",
            "Only improves after expectations reset",
            "The theme has already had a big run. SpaceX listing week likely creates cross-currents, profit-taking, and rotation rather than a straight line higher across all space stocks.",
        ],
    ]

    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    set_table_geometry(table, widths)
    hdr = table.rows[0]
    for i, header in enumerate(headers):
        cell = hdr.cells[i]
        set_cell_shading(cell, PALETTE["header_fill"])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        style_paragraph(p, after=0, line=1.0, align=WD_ALIGN_PARAGRAPH.CENTER)
        r = p.add_run(header)
        base_run(r, size=10, bold=True, color=PALETTE["ink"])

    rating_fill = {
        "Buy": PALETTE["buy_fill"],
        "Hold": PALETTE["hold_fill"],
        "Avoid": PALETTE["avoid_fill"],
    }

    for row_data in rows:
        row = table.add_row()
        for i, value in enumerate(row_data):
            cell = row.cells[i]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if i == 1:
                set_cell_shading(cell, rating_fill.get(value, PALETTE["callout_fill"]))
            p = cell.paragraphs[0]
            style_paragraph(
                p,
                after=0,
                line=1.05,
                align=WD_ALIGN_PARAGRAPH.CENTER if i in {0, 1} else WD_ALIGN_PARAGRAPH.LEFT,
            )
            r = p.add_run(value)
            base_run(r, size=9.5, bold=i in {0, 1}, color=PALETTE["ink"] if i in {0, 1} else None)


def add_source_list(doc):
    sources = [
        "Market data: Alpaca intraday data on June 8, 2026 showed RKLB about $112.97, ASTS about $92.03, NASA about $33.22, and UFO about $54.69.",
        "Company fundamentals: Rocket Lab Q1 2026 results showed $200.3M of revenue and backlog above $2.2B, while AST SpaceMobile Q1 2026 results showed $14.7M of revenue and roughly $3.5B of cash, cash equivalents, and restricted cash.",
        "ETF and IPO context: Tema NASA holdings in June 2026 showed Rocket Lab, SpaceX SPV exposure, and ASTS among top weights; Procure UFO holdings on June 8, 2026 included Rocket Lab and ASTS in the top ten; SpaceX's June 4, 2026 IPO announcement said the roadshow had launched, the expected IPO price was $135, the planned ticker was SPCX, and the registration statement was filed but not yet effective.",
    ]
    for item in sources:
        p = doc.add_paragraph()
        style_paragraph(p, after=2, line=1.0)
        p.style = doc.styles["List Bullet"]
        r = p.add_run(item)
        base_run(r, size=8.5, color=PALETTE["muted"])


def build_doc():
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
    normal.font.size = Pt(11)

    add_title_block(doc)
    add_callout(
        doc,
        "Bottom line",
        "The space theme still has strong long-term legs, but the easy money in the recent run has likely been made. I would keep Rocket Lab as the primary public equity expression, treat ASTS as a smaller speculative position, and use NASA or UFO only if the goal is diversified thematic exposure rather than single-name conviction.",
    )

    add_heading(doc, "Buy / Hold / Avoid Framework", level=1)
    add_rating_table(doc)

    add_heading(doc, "Short-Term View", level=1)
    add_body(
        doc,
        "The near-term question is not whether space is real as an investment theme, but whether expectations have run too far ahead of fundamentals. SpaceX going public should lift attention, but it can also pull capital away from proxy trades that had benefited from scarcity, so I would avoid chasing the group into IPO week."
    )

    add_heading(doc, "Name-by-Name Take", level=1)
    add_heading(doc, "Rocket Lab (`RKLB`)", level=2)
    add_body(
        doc,
        "RKLB is the strongest public equity in the theme because it already has scale, revenue, backlog, defense credibility, and a broader platform than a pure launch story."
    )
    add_heading(doc, "AST SpaceMobile (`ASTS`)", level=2)
    add_body(
        doc,
        "ASTS has the bigger upside imagination and the bigger downside gap risk. It still behaves like a venture-style public equity where valuation is tightly tied to future commercial execution."
    )
    add_heading(doc, "Tema Space Innovators ETF (`NASA`)", level=2)
    add_body(
        doc,
        "NASA is the more interesting ETF if the goal is to own the theme with some SpaceX linkage, but investors should not assume it immediately captures every swing in public enthusiasm around SpaceX."
    )
    add_heading(doc, "Procure Space ETF (`UFO`)", level=2)
    add_body(
        doc,
        "UFO is simpler and more traditional. It offers broad exposure, but unlike NASA it does not bring direct SpaceX exposure into the vehicle."
    )

    add_heading(doc, "Investment Strategy", level=1)
    add_body(
        doc,
        "If I were allocating capital today, I would build the theme in layers: make RKLB the core position, keep ASTS smaller as a high-conviction optionality trade, and use NASA or UFO only if the goal is basket exposure rather than stock picking. I would also buy in tranches because the group has already had a major momentum burst and SpaceX pricing could create a short-term reset."
    )

    add_heading(doc, "Sources and Notes", level=1)
    add_source_list(doc)

    doc.save(OUT_PATH)


if __name__ == "__main__":
    build_doc()
