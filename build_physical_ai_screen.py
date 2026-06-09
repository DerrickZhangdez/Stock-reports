from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUT_PATH = Path("/Users/drrickzhang/Documents/New project/physical-ai-investment-screen-2026-06-08.docx")
TITLE = "Physical AI Investment Screen"
SUBTITLE = "Public equity deep-dive on embodied AI, robotics, autonomy, and edge intelligence"
DATE_LINE = "June 8, 2026"
DATA_CUT = "Pricing and technical levels use intraday market data around 2:30 p.m. CT on June 8, 2026."

PALETTE = {
    "blue": RGBColor(46, 116, 181),
    "dark": RGBColor(31, 77, 120),
    "ink": RGBColor(11, 37, 69),
    "muted": RGBColor(89, 89, 89),
    "grid": "D9E2F3",
    "header_fill": "EAF1FB",
    "callout_fill": "F4F7FB",
    "a_fill": "EAF4EA",
    "b_fill": "FFF4DB",
    "c_fill": "FDEBEC",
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


def set_table_geometry(table, widths, indent=120):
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
    tbl_ind.set(qn("w:w"), str(indent))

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
    style_paragraph(p, after=8, line=1.05)
    r = p.add_run(SUBTITLE)
    base_run(r, size=11, color=PALETTE["muted"])

    p = doc.add_paragraph()
    style_paragraph(p, after=12)
    for label, value in [("Date", DATE_LINE), ("Data cut", DATA_CUT)]:
        r1 = p.add_run(f"{label}: ")
        base_run(r1, bold=True, color=PALETTE["dark"])
        r2 = p.add_run(value)
        base_run(r2)
        if label == "Date":
            r3 = p.add_run("   |   ")
            base_run(r3, color=PALETTE["muted"])


def add_heading(doc, text, level=1):
    p = doc.add_paragraph()
    style_paragraph(p, after=8 if level == 1 else 5, before=12 if level == 1 else 8, line=1.0)
    r = p.add_run(text)
    if level == 1:
        base_run(r, size=15, bold=True, color=PALETTE["blue"])
    else:
        base_run(r, size=12, bold=True, color=PALETTE["dark"])


def add_body(doc, text, size=11):
    p = doc.add_paragraph()
    style_paragraph(p)
    r = p.add_run(text)
    base_run(r, size=size)


def add_bullet(doc, text, size=10.5):
    p = doc.add_paragraph(style="List Bullet")
    style_paragraph(p, after=4, line=1.08)
    r = p.add_run(text)
    base_run(r, size=size)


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


def add_stack_table(doc):
    widths = [1650, 2200, 5510]
    rows = [
        ["Compute + simulation", "NVDA", "Physical AI needs training, inference, and synthetic environments. NVIDIA is the deepest platform owner across accelerated compute, Omniverse, Isaac, and automotive/robotics software."],
        ["Embodied autonomy", "TSLA", "Tesla is trying to turn real-world data, AI compute, robotaxi software, and Optimus into a vertically integrated physical-AI platform."],
        ["Warehouse robotics", "SYM", "Symbotic is one of the clearest public pure-plays on A.I.-enabled automation in a large, real-world operating environment."],
        ["Edge perception", "AMBA", "Ambarella sits in the perception layer for robots, vehicles, and industrial edge devices, where physical AI needs low-power local intelligence."],
        ["Robotics tooling", "TER", "Teradyne combines collaborative robots with direct exposure to AI-capex through semiconductor test, making it a picks-and-shovels way to participate."],
    ]
    table = doc.add_table(rows=1, cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    set_table_geometry(table, widths)
    headers = ["Layer", "Best-fit public name", "Why it matters"]
    for i, header in enumerate(headers):
        cell = table.rows[0].cells[i]
        set_cell_shading(cell, PALETTE["header_fill"])
        p = cell.paragraphs[0]
        style_paragraph(p, after=0, line=1.0, align=WD_ALIGN_PARAGRAPH.CENTER)
        r = p.add_run(header)
        base_run(r, size=10, bold=True, color=PALETTE["ink"])
    for row_data in rows:
        row = table.add_row()
        for i, value in enumerate(row_data):
            cell = row.cells[i]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            style_paragraph(p, after=0, line=1.05, align=WD_ALIGN_PARAGRAPH.LEFT if i != 1 else WD_ALIGN_PARAGRAPH.CENTER)
            r = p.add_run(value)
            base_run(r, size=9.5, bold=i == 1)


def add_candidate_table(doc):
    widths = [980, 1280, 980, 1640, 1640, 1680, 1160]
    rows = [
        ["A", "NVDA", "$207.72", "$205-$206", "$214-$215", "Starter around $206-$210; add on clean reclaim above $215", "Best platform exposure"],
        ["A", "TSLA", "$409.31", "$389-$396", "$424-$431", "Starter only on pullback into high-$390s / low-$400s; add above $431", "Most ambitious physical AI platform"],
        ["A/B", "SYM", "$44.74", "$43-$45", "$48.5-$49.7", "Accumulation zone is near current support; add only if price wins back ~$49.5", "Best public warehouse robotics pure-play"],
        ["B", "AMBA", "$68.90", "$63-$65", "$72-$74", "Starter if support holds in mid-$60s; add above $74 for trend repair", "High-beta edge AI enabler"],
        ["B", "TER", "$372.62", "$355-$360", "$392-$410", "Starter on pullbacks into $360s / low $370s; add above $393", "Quality picks-and-shovels exposure"],
    ]
    table = doc.add_table(rows=1, cols=7)
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    set_table_geometry(table, widths)
    headers = ["Rank", "Ticker", "Price", "Support", "Resistance", "Entry plan", "Read"]
    for i, header in enumerate(headers):
        cell = table.rows[0].cells[i]
        set_cell_shading(cell, PALETTE["header_fill"])
        p = cell.paragraphs[0]
        style_paragraph(p, after=0, line=1.0, align=WD_ALIGN_PARAGRAPH.CENTER)
        r = p.add_run(header)
        base_run(r, size=9.5, bold=True, color=PALETTE["ink"])
    rank_fills = {"A": PALETTE["a_fill"], "A/B": PALETTE["b_fill"], "B": PALETTE["b_fill"]}
    for row_data in rows:
        row = table.add_row()
        for i, value in enumerate(row_data):
            cell = row.cells[i]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if i == 0:
                set_cell_shading(cell, rank_fills.get(value, PALETTE["c_fill"]))
            p = cell.paragraphs[0]
            align = WD_ALIGN_PARAGRAPH.CENTER if i in {0, 1, 2} else WD_ALIGN_PARAGRAPH.LEFT
            style_paragraph(p, after=0, line=1.03, align=align)
            r = p.add_run(value)
            base_run(r, size=9.1, bold=i in {0, 1})


def add_company_card(doc, name, price, thesis, exposure, why_now, setup, kill_it):
    add_heading(doc, name, level=2)
    add_body(doc, f"Current price: {price}. {thesis}")
    add_bullet(doc, f"Exposure proof: {exposure}")
    add_bullet(doc, f"Why now: {why_now}")
    add_bullet(doc, f"Technical setup and entry: {setup}")
    add_bullet(doc, f"What would kill it: {kill_it}")


def add_sources(doc):
    sources = [
        "Primary company sources used: NVIDIA Q1 FY2027 earnings release and 10-Q; Tesla Q1 2026 update and 10-Q; Symbotic Q2 FY2026 earnings release and 10-Q; Ambarella Q1 FY2027 earnings release and 10-Q; and Teradyne Q1 2026 earnings release and 10-Q.",
        "Technical prices and support/resistance reference points: Alpaca IEX market data on June 8, 2026.",
    ]
    for item in sources:
        p = doc.add_paragraph(style="List Bullet")
        style_paragraph(p, after=2, line=1.0)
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
        "Physical AI is becoming investable because the stack is moving from software promise to real-world deployment. My current preference is to treat NVIDIA and Tesla as the primary platform bets, Symbotic as the clearest pure-play automation operator, and Ambarella plus Teradyne as higher-beta picks-and-shovels names that need better entries and tighter risk control.",
    )

    add_heading(doc, "What I Mean By Physical AI", level=1)
    add_body(
        doc,
        "Physical AI is the layer where machine intelligence leaves the screen and acts in the real world through robots, vehicles, warehouse systems, surgical tools, industrial machines, and edge devices. The investment question is not just who talks about robotics, but who owns a real part of the stack that can capture durable revenue as autonomous systems move from pilots to scaled deployment."
    )
    add_bullet(doc, "The theme usually breaks into five investable layers: compute and simulation, perception and edge inference, autonomy software, actuation hardware, and real-world deployment.")
    add_bullet(doc, "The best public equities are those with source-backed revenue, backlog, capex tailwinds, or deployment counts tied directly to those layers, not just narrative adjacency.")
    add_bullet(doc, "This is still an expectations-heavy theme. Entry discipline matters because some of the best companies are also the most crowded.")

    add_heading(doc, "Beneficiary Map", level=1)
    add_stack_table(doc)

    add_heading(doc, "Research-Priority Candidates", level=1)
    add_body(
        doc,
        "This is a thematic screen rather than a personalized recommendation list. `A` names are the strongest immediate research candidates. `B` names are investable, but either more cyclical, more valuation-sensitive, or dependent on cleaner technical setups."
    )
    add_candidate_table(doc)

    add_heading(doc, "Deep Research View", level=1)
    add_company_card(
        doc,
        "NVIDIA (`NVDA`)",
        "$207.72",
        "NVIDIA is the deepest platform owner in physical AI because it controls the core economics of training, inference, simulation, robotics frameworks, and autonomous driving hardware/software.",
        "Official Q1 FY2027 materials show revenue of $81.6B, Data Center revenue of $75.2B, and a new Edge Computing framework that explicitly includes robotics and automotive for agentic and physical AI.",
        "NVIDIA is moving beyond generic AI talk into specific physical-AI infrastructure: Isaac GR00T, simulation frameworks, DRIVE Hyperion, and Omniverse-backed autonomous system development.",
        "Nearest support is around $205-$206 with deeper support around $198-$200. First resistance is $214-$215, then a more important supply zone around $224-$232. I would prefer a starter around $206-$210 and add only if the stock reclaims $215 cleanly or resets toward the high-$190s.",
        "If Edge/robotics momentum stays mostly conceptual while valuation remains premium, the stock can churn even if the long-term thesis remains intact."
    )
    add_company_card(
        doc,
        "Tesla (`TSLA`)",
        "$409.31",
        "Tesla is the most ambitious embodied-AI platform in public markets because it is trying to turn data, compute, robotaxi software, custom hardware, and humanoid robotics into one vertically integrated system.",
        "Tesla's Q1 2026 10-Q says the company is focused on bringing AI into the real world through FSD, Robotaxi, and Optimus, and showed $7.69B of AI infrastructure on the balance sheet plus capex expected above $25B in 2026 driven partly by AI initiatives.",
        "The upside is not just vehicles. The bull case is that Robotaxi and Optimus create software-like economics on top of Tesla's installed data and manufacturing base.",
        "Nearest support is roughly $389-$396, with a larger lower support shelf around $372-$381. Resistance is around $424-$431, then $440-$446. I would avoid chasing green candles here and would rather start only on pullbacks into the high-$390s / low-$400s, then add on a convincing break above $431.",
        "If autonomous rollout disappoints, regulation slows scaling, or Optimus remains further out than the market expects, the stock can de-rate sharply."
    )
    add_company_card(
        doc,
        "Symbotic (`SYM`)",
        "$44.74",
        "Symbotic is the cleanest listed pure-play on large-scale A.I.-enabled warehouse automation, which makes it one of the most direct physical-AI operators in public markets.",
        "Symbotic's Q2 FY2026 release reported revenue of $676M, up 23% year over year, adjusted EBITDA of $78M, and 70 systems in deployment. Its filings also show strong system revenue growth tied to more deployed and operational systems.",
        "This is the kind of physical-AI exposure I like because the product is already doing real work in distribution networks, not just waiting for a future commercialization event.",
        "Support is around $43-$45 with nearby resistance around $48.5-$49.7 and then $53-$54. The stock is already near support, so this is the most interesting tactical accumulation candidate in the list, but I would add meaningfully only if it wins back roughly $49.5.",
        "Customer concentration, execution hiccups, or slower deployment cadence could break the operating leverage story."
    )
    add_company_card(
        doc,
        "Ambarella (`AMBA`)",
        "$68.90",
        "Ambarella is a high-beta edge-AI semiconductor name that matters because physical AI needs efficient perception, planning, and inference at the device level, not just in the cloud.",
        "Ambarella's Q1 FY2027 release reported revenue of $100.4M, up 16.9% year over year, and its latest 10-Q explicitly frames the product set around VLMs, VLAs, planning, and reasoning models in edge devices spanning automotive, industrial, and robotics.",
        "I like AMBA as a second-derivative physical-AI bet because it gives you edge intelligence exposure without paying directly for the largest platform names.",
        "Support is in the $63-$65 area. Near resistance is $72-$74, with a bigger repair zone around $78-$82. This is a higher-risk swing candidate. I would prefer a starter only if support holds in the mid-$60s and then add above $74 rather than forcing size at current levels.",
        "If edge-AI demand stays lumpy or customers delay platform ramps, the multiple can compress fast."
    )
    add_company_card(
        doc,
        "Teradyne (`TER`)",
        "$372.62",
        "Teradyne is not the purest physical-AI story, but it is a high-quality picks-and-shovels name because it combines robotics exposure with direct AI-capex demand in semiconductor test.",
        "Teradyne's Q1 2026 results showed record revenue of $1.282B, with management saying about 70% of revenue was tied to AI-related demand. Q1 segment data showed $91M of Robotics revenue and filings state the business includes collaborative robotic arms and autonomous mobile robots.",
        "The attraction here is balance: you get exposure to physical AI through robotics, but the stock is also supported by broader AI infrastructure demand rather than a single commercialization path.",
        "Support is around $355-$360, with a nearer pivot around $368-$373. Resistance is around $392-$410 and then $418-$422. I would prefer starters on pullbacks into the low-$360s or low-$370s and add only if the stock reclaims roughly $393.",
        "If AI-test demand cools or robotics growth remains too small relative to the rest of the business, TER may lag more thematic winners."
    )

    add_heading(doc, "My Current Strategy", level=1)
    add_body(
        doc,
        "If I were building a physical-AI basket today, I would split it into three buckets. First, core platform exposure through NVIDIA. Second, high-conviction embodied autonomy exposure through Tesla. Third, a smaller sleeve of operating and edge names like Symbotic and Ambarella, with Teradyne as a steadier support position if I wanted less binary robotics exposure."
    )
    add_bullet(doc, "Best core name: NVDA.")
    add_bullet(doc, "Highest upside but highest narrative risk: TSLA.")
    add_bullet(doc, "Best pure-play operator: SYM.")
    add_bullet(doc, "Best smaller-cap edge enabler: AMBA.")
    add_bullet(doc, "Best quality picks-and-shovels support name: TER.")
    add_bullet(doc, "I would not buy everything at once. This is still a theme where waiting for support tests or breakout confirmation usually improves risk-reward.")

    add_heading(doc, "Names I Would Keep On Watch", level=1)
    add_body(
        doc,
        "Beyond the five primary candidates, I would keep `ISRG`, `CGNX`, `ABB`, and `HON` on the watchlist. They each touch physical AI through robotics, machine vision, industrial automation, or connected control systems, but today I view them as either less direct or less exponential than the main basket above."
    )

    add_heading(doc, "Sources and Caveats", level=1)
    add_body(
        doc,
        "This document is a research screen, not personal investment advice. Support and resistance zones are approximate trading areas derived from recent daily price structure, not exact forecasts."
    )
    add_sources(doc)

    doc.save(OUT_PATH)


if __name__ == "__main__":
    build_doc()
