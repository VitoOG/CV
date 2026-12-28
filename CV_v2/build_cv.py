#!/usr/bin/env python3
"""Build the two-page, evidence-controlled CV from CV_v2_SOURCE.md."""
from __future__ import annotations

import re
from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

BASE = Path(__file__).resolve().parent
SOURCE = BASE / "CV_v2_SOURCE.md"
OUTPUT = BASE / "Viktors_Simonenko_Senior_Systems_Architect.docx"
GREEN, GOLD, INK, MUTED, PALE, RULE = "44891A", "FFD700", "202522", "59625B", "F3F5F0", "D9DED6"
FONT = "Noto Sans"


def set_font(run, size=8.0, bold=False, color=INK):
    run.font.name = FONT
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    rfonts.set(qn("w:ascii"), FONT)
    rfonts.set(qn("w:hAnsi"), FONT)
    rfonts.set(qn("w:eastAsia"), FONT)
    run.font.size = Pt(size)
    run.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)
    return run


def add_field(paragraph, code):
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), code)
    paragraph._p.append(fld)


def add_hyperlink(paragraph, label, url, size=7.6):
    rid = paragraph.part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), rid)
    run = OxmlElement("w:r")
    props = OxmlElement("w:rPr")
    fonts = OxmlElement("w:rFonts")
    fonts.set(qn("w:ascii"), FONT)
    fonts.set(qn("w:hAnsi"), FONT)
    props.append(fonts)
    colour = OxmlElement("w:color")
    colour.set(qn("w:val"), GREEN)
    props.append(colour)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    props.append(underline)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(size * 2)))
    props.append(sz)
    run.append(props)
    t = OxmlElement("w:t")
    t.text = label
    run.append(t)
    link.append(run)
    paragraph._p.append(link)


def add_inline(paragraph, text, size=8.0, color=INK):
    # Supports **bold** and [label](https://url) without a Markdown dependency.
    pattern = re.compile(r"(\*\*.*?\*\*|\[[^\]]+\]\(https?://[^)]+\))")
    pos = 0
    for match in pattern.finditer(text):
        if match.start() > pos:
            set_font(paragraph.add_run(text[pos:match.start()]), size, False, color)
        token = match.group(0)
        if token.startswith("**"):
            set_font(paragraph.add_run(token[2:-2]), size, True, color)
        else:
            label, url = re.match(r"\[([^\]]+)\]\((https?://[^)]+)\)", token).groups()
            add_hyperlink(paragraph, label, url, size)
        pos = match.end()
    if pos < len(text):
        set_font(paragraph.add_run(text[pos:]), size, False, color)


def add_section_heading(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6.0)
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.keep_with_next = True
    set_font(p.add_run(text.upper()), 7.6, True, GREEN)
    ppr = p._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "5")
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), RULE)
    borders.append(bottom)
    ppr.append(borders)


def add_competency_grid(doc, items):
    table = doc.add_table(rows=3, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for col in table.columns:
        col.width = Inches(3.47)
    for i, (heading, body) in enumerate(items):
        cell = table.cell(i // 2, i % 2)
        cell.width = Inches(3.47)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
        tcpr = cell._tc.get_or_add_tcPr()
        shading = OxmlElement("w:shd")
        shading.set(qn("w:fill"), PALE)
        tcpr.append(shading)
        margins = OxmlElement("w:tcMar")
        for side, value in (("top", 70), ("start", 110), ("bottom", 70), ("end", 110)):
            node = OxmlElement("w:" + side)
            node.set(qn("w:w"), str(value))
            node.set(qn("w:type"), "dxa")
            margins.append(node)
        tcpr.append(margins)
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(1.0)
        set_font(p.add_run(heading), 8.4, True, INK)
        p2 = cell.add_paragraph()
        p2.paragraph_format.space_after = Pt(0)
        p2.paragraph_format.line_spacing = 0.97
        add_inline(p2, body, 7.9, MUTED)


def add_experience(doc, heading, dates, body):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2.2)
    p.paragraph_format.space_after = Pt(0.5)
    p.paragraph_format.keep_with_next = True
    add_inline(p, heading, 8.55, INK)
    d = p.add_run("   " + dates)
    set_font(d, 7.55, True, GREEN)
    desc = doc.add_paragraph()
    desc.paragraph_format.space_after = Pt(1.8)
    desc.paragraph_format.line_spacing = 1.0
    add_inline(desc, body, 7.95, MUTED)


def add_project(doc, heading, body):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2.8)
    p.paragraph_format.space_after = Pt(0.4)
    p.paragraph_format.keep_with_next = True
    add_inline(p, heading, 8.6, INK)
    desc = doc.add_paragraph()
    desc.paragraph_format.space_after = Pt(2.1)
    desc.paragraph_format.line_spacing = 1.0
    add_inline(desc, body, 8.05, MUTED)


def build():
    if not SOURCE.is_file():
        raise FileNotFoundError(f"Missing CV source: {SOURCE}")
    lines = SOURCE.read_text(encoding="utf-8").splitlines()
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Inches(8.27), Inches(11.69)
    sec.top_margin, sec.bottom_margin = Inches(0.42), Inches(0.42)
    sec.left_margin, sec.right_margin = Inches(0.58), Inches(0.58)
    sec.header_distance, sec.footer_distance = Inches(0.2), Inches(0.2)
    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal._element.rPr.rFonts.set(qn("w:ascii"), FONT)
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), FONT)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    normal.font.size = Pt(8.15)
    normal.font.color.rgb = RGBColor.from_string(INK)
    normal.paragraph_format.space_after = Pt(1.6)
    normal.paragraph_format.line_spacing = 1.0

    footer = sec.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    footer.paragraph_format.space_before = Pt(0)
    set_font(footer.add_run("VIKTORS SIMONENKO  /  SYSTEMS ARCHITECT & INTEGRATION ENGINEER"), 6.7, True, MUTED)
    set_font(footer.add_run("     •     "), 6.7, False, GOLD)
    add_field(footer, "PAGE")

    # Header block.
    i = 0
    while i < len(lines) and not lines[i].strip():
        i += 1
    if i >= len(lines) or not lines[i].startswith("# "):
        raise ValueError("CV source must start with '# Name'")
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    set_font(p.add_run(lines[i][2:].strip()), 24, True, INK)
    i += 1
    while i < len(lines) and not lines[i].strip():
        i += 1
    if i < len(lines) and lines[i].startswith("**"):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(1)
        add_inline(p, lines[i], 10.2, GREEN)
        i += 1
    if i < len(lines) and lines[i].strip():
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(1.2)
        add_inline(p, lines[i], 7.7, MUTED)
        i += 1
    if i < len(lines) and lines[i].strip():
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(3.5)
        add_inline(p, lines[i], 7.3, MUTED)
        i += 1

    # Parse the canonical Markdown source. The visual break is fixed before the portfolio section.
    current_heading = None
    competencies = []
    while i < len(lines):
        raw = lines[i].strip()
        i += 1
        if not raw:
            continue
        if raw == "## Selected engineering work":
            if competencies:
                add_competency_grid(doc, competencies)
                competencies = []
            doc.add_page_break()
            current_heading = raw[3:]
            add_section_heading(doc, current_heading)
            continue
        if raw.startswith("## "):
            if competencies:
                add_competency_grid(doc, competencies)
                competencies = []
            current_heading = raw[3:]
            add_section_heading(doc, current_heading)
            continue
        if current_heading == "Core engineering capabilities" and raw.startswith("- "):
            match = re.match(r"- \*\*(.*?)\*\*:\s*(.*)", raw)
            if match:
                competencies.append(match.groups())
                continue
        if raw.startswith("### "):
            if current_heading in {"Professional practice", "Applied R&D & selected engagements"}:
                heading = raw[4:]
                j = i
                while j < len(lines) and not lines[j].strip():
                    j += 1
                dates = lines[j].strip().strip("**") if j < len(lines) else ""
                i = min(j + 1, len(lines))
                body = ""
                while i < len(lines):
                    candidate = lines[i].strip()
                    if not candidate:
                        i += 1
                        continue
                    if candidate.startswith("### ") or candidate.startswith("## "):
                        break
                    body = candidate
                    i += 1
                    break
                add_experience(doc, heading, dates, body)
                continue
            heading = raw[4:]
            j = i
            while j < len(lines) and not lines[j].strip():
                j += 1
            body = lines[j].strip() if j < len(lines) else ""
            if body and not body.startswith("**") and not body.startswith("- ") and not body.startswith("##"):
                add_project(doc, heading, body)
                i = j + 1
            else:
                p = doc.add_paragraph()
                p.paragraph_format.space_before = Pt(2)
                p.paragraph_format.space_after = Pt(0)
                add_inline(p, heading, 8.1, INK)
            continue
        if raw.startswith("- "):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.13)
            p.paragraph_format.first_line_indent = Inches(-0.1)
            p.paragraph_format.space_after = Pt(1.2)
            p.paragraph_format.line_spacing = 0.98
            set_font(p.add_run("• "), 7.4, True, GREEN)
            add_inline(p, raw[2:], 7.85, MUTED)
            continue
        if raw.startswith("**") and raw.endswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1.8)
            p.paragraph_format.space_after = Pt(0.8)
            add_inline(p, raw, 7.9, INK)
            continue
        if raw.startswith("[") and "](" in raw:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(1.1)
            add_inline(p, raw, 7.5, MUTED)
            continue
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(1.3)
        p.paragraph_format.line_spacing = 1.0
        add_inline(p, raw, 7.95, MUTED)

    doc.core_properties.title = "Viktors Simonenko - Systems Architect & Integration Engineer"
    doc.core_properties.subject = "Systems Architecture & Integration | Cyber-Physical Systems | Embedded & Edge | Industrial IoT | CEA / AgTech"
    doc.core_properties.author = "Viktors Simonenko"
    doc.core_properties.keywords = "Systems Architecture, Systems Integration, CPS, Embedded, Edge, Industrial IoT, CEA, AgTech, Local AI, Security Research"
    doc.save(OUTPUT)
    print(f"Created {OUTPUT}")


if __name__ == "__main__":
    build()
