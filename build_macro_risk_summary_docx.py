from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUT_PATH = Path("/Users/drrickzhang/Documents/New project/Macro-Risk-Memo-May-2026-Summary.docx")


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_run_font(run, name="Calibri", size=11, bold=False, color=None, italic=False):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:ascii"), name)
    run._element.rPr.rFonts.set(qn("w:hAnsi"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def style_paragraph(paragraph, after=6, before=0, line=1.1, alignment=WD_ALIGN_PARAGRAPH.LEFT):
    fmt = paragraph.paragraph_format
    fmt.space_after = Pt(after)
    fmt.space_before = Pt(before)
    fmt.line_spacing = line
    paragraph.alignment = alignment


def add_bullet(doc, text):
    p = doc.add_paragraph(style="List Bullet")
    style_paragraph(p, after=6, line=1.15)
    run = p.add_run(text)
    set_run_font(run)


def add_heading(doc, text, level):
    p = doc.add_paragraph()
    style_paragraph(
        p,
        before={1: 16, 2: 12, 3: 8}[level],
        after={1: 8, 2: 6, 3: 4}[level],
        line=1.05,
    )
    run = p.add_run(text)
    color = {1: "2E74B5", 2: "2E74B5", 3: "1F4D78"}[level]
    size = {1: 16, 2: 13, 3: 12}[level]
    set_run_font(run, size=size, bold=True, color=color)


def add_body(doc, text, italic=False):
    p = doc.add_paragraph()
    style_paragraph(p, after=6, line=1.1)
    run = p.add_run(text)
    set_run_font(run, italic=italic)


def build_doc():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11)
    sec.top_margin = Inches(1)
    sec.bottom_margin = Inches(1)
    sec.left_margin = Inches(1)
    sec.right_margin = Inches(1)
    sec.header_distance = Inches(0.492)
    sec.footer_distance = Inches(0.492)

    title = doc.add_paragraph()
    style_paragraph(title, after=4, line=1.0)
    title_run = title.add_run("Summary: The Fed’s Late Business Cycle Trap")
    set_run_font(title_run, size=20, bold=True, color="0B2545")

    subtitle = doc.add_paragraph()
    style_paragraph(subtitle, after=10, line=1.0)
    sub_run = subtitle.add_run("Source: Benjamin Cowen, May 2026 | Prepared summary and BTC interpretation")
    set_run_font(sub_run, size=10, color="5B6573")

    add_heading(doc, "Executive Summary", 1)
    add_body(
        doc,
        "Cowen’s core view is that the U.S. is still in a late-cycle environment rather than in an outright recession. "
        "Growth is slowing, but the labor market, asset prices, and broader financial conditions have not yet broken in the nonlinear way that usually marks a recessionary transition.",
    )
    add_body(
        doc,
        "The key risk is not immediate collapse but a policy trap: inflation is re-emerging through energy and producer-side pressures just as labor conditions are gradually softening. "
        "That makes it harder for the Federal Reserve to cut rates without reigniting inflation, and harder to tighten further without worsening economic fragility.",
    )
    add_body(
        doc,
        "His base case is that the end of the cycle may still be one to two years away. In other words, he sees a fragile, restrictive, late-cycle regime that can persist longer than many investors expect, but with rising odds of a more damaging feedback loop later if inflation stays sticky and yields move higher.",
    )

    add_heading(doc, "What He Thinks Is Happening", 1)
    for bullet in [
        "The economy is cooling, not collapsing. Initial claims, continued claims, unemployment, payroll growth, and temporary employment all point to gradual softening rather than recessionary contagion.",
        "Inflation is re-emerging, but mainly through supply-sensitive channels such as energy, transportation, and producer prices rather than broad consumer overheating.",
        "Higher market yields can keep tightening financial conditions even without fresh Fed hikes, which increases stress on housing, refinancing, commercial real estate, and leveraged balance sheets.",
        "The current setup looks similar to a mature late-cycle phase where markets can remain resilient for a while before weakness becomes self-reinforcing.",
        "He expects midterm-year volatility and thinks the more important reassessment window may come later in Q3 or Q4 if inflation persistence keeps delaying easing.",
    ]:
        add_bullet(doc, bullet)

    add_heading(doc, "Implications For Markets", 1)
    add_body(
        doc,
        "The posture is defensive rather than outright bearish. He is not calling for an immediate recession or crash, but he does think investors should respect tightening liquidity, rising inflation pressure, and the possibility that higher yields expose hidden vulnerabilities over time.",
    )
    add_body(
        doc,
        "The memo’s own positioning language is 'defensive positioning with tactical deployment during periods of weakness.' That suggests preserving flexibility, avoiding excessive risk concentration, and using pullbacks selectively instead of assuming a straight-line risk-on environment.",
    )

    add_heading(doc, "BTC View", 1)
    add_body(
        doc,
        "Important caveat: the memo does not provide a direct Bitcoin target or explicit forecast path. Bitcoin only appears explicitly in the opening reference levels, where he notes BTC at about $76,433 on May 18, 2026.",
        italic=True,
    )
    add_body(
        doc,
        "My reading of his framework is that he is implicitly cautious on BTC in the near term. A late-cycle backdrop with restrictive liquidity, elevated yields, dollar firmness, and defensive capital rotation is usually not the cleanest setup for sustained crypto upside.",
    )
    add_body(
        doc,
        "So the most faithful interpretation is: he likely expects BTC to remain volatile, vulnerable to drawdowns during macro stress, and dependent on tactical buying opportunities rather than a smooth breakout higher right now. "
        "If inflation stays sticky and markets push out rate cuts or price renewed tightening risk, that would argue for BTC pressure before a more durable bullish trend can reassert itself.",
    )
    add_body(
        doc,
        "In plain English: he does not sound like someone expecting an immediate BTC melt-up from this macro setup. He sounds more like someone expecting choppy-to-weaker conditions first, with any constructive exposure needing patience and tactical timing.",
    )

    add_heading(doc, "Bottom Line", 1)
    add_body(
        doc,
        "Cowen’s report is a late-cycle warning, not a recession call. He thinks the economy can keep limping forward for another one to two years, but the balance is getting more dangerous because inflation is returning before labor markets have fully broken. "
        "That leaves the Fed trapped, keeps financial conditions restrictive, and raises the odds of a tougher market regime ahead.",
    )
    add_body(
        doc,
        "For BTC specifically, the report does not state a formal target. The fairest summary is that his macro framework leans near-term cautious: more volatility and downside sensitivity under restrictive liquidity, with selective opportunities on weakness rather than a clean bullish breakout call.",
    )

    add_heading(doc, "At-a-Glance Table", 1)
    table = doc.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    table.columns[0].width = Inches(2.1)
    table.columns[1].width = Inches(4.4)

    headers = ["Topic", "Takeaway"]
    for i, text in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.width = Inches(2.1 if i == 0 else 4.4)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        set_cell_shading(cell, "F2F4F7")
        p = cell.paragraphs[0]
        style_paragraph(p, after=2, line=1.0)
        r = p.add_run(text)
        set_run_font(r, bold=True, color="0B2545")

    rows = [
        ("Cycle call", "Late-cycle fragility, not confirmed recession"),
        ("Fed problem", "Inflation may re-accelerate as labor softens, limiting room to ease"),
        ("Main risk", "Higher yields in an already restrictive system trigger broader feedback loops"),
        ("Market stance", "Defensive posture with tactical deployment on weakness"),
        ("BTC takeaway", "No explicit target; inferred near-term caution with high volatility"),
    ]
    for left, right in rows:
        cells = table.add_row().cells
        for idx, value in enumerate((left, right)):
            cells[idx].width = Inches(2.1 if idx == 0 else 4.4)
            cells[idx].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cells[idx].paragraphs[0]
            style_paragraph(p, after=3, line=1.1)
            r = p.add_run(value)
            set_run_font(r)

    note = doc.add_paragraph()
    style_paragraph(note, before=6, after=0, line=1.0)
    note_run = note.add_run("Note: BTC interpretation is inferred from the memo’s macro framework because the report does not include a direct Bitcoin forecast.")
    set_run_font(note_run, size=9, color="5B6573", italic=True)

    doc.save(OUT_PATH)


if __name__ == "__main__":
    build_doc()
