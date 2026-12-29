#!/usr/bin/env python3
"""Build the two-page, evidence-controlled CV from CV_v2_SOURCE.md."""
from __future__ import annotations

import re
from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

BASE = Path(__file__).resolve().parent
SOURCE = BASE / "CV_v2_SOURCE.md"
OUTPUT = BASE / "Viktors_Simonenko_Senior_Systems_Architect.docx"
GREEN, GOLD, DARK, MID, MUTED, LIGHT = "2D684B", "B38B35", "17231D", "46534B", "647168", "D7E3DA"
FONT = "Carlito"


def set_font(run, size=8.5, bold=False, italic=False, color=MID):
    run.font.name = FONT
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    rfonts.set(qn("w:ascii"), FONT)
    rfonts.set(qn("w:hAnsi"), FONT)
    rfonts.set(qn("w:eastAsia"), FONT)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor.from_string(color)
    return run


def add_field(paragraph, code):
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), code)
    paragraph._p.append(fld)


def add_rule(paragraph, color=LIGHT, size="5", space="1"):
    ppr = paragraph._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), size)
    bottom.set(qn("w:space"), space)
    bottom.set(qn("w:color"), color)
    borders.append(bottom)
    ppr.append(borders)


def add_link(paragraph, label, url, size=8.2):
    rel = paragraph.part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), rel)
    run = OxmlElement("w:r")
    props = OxmlElement("w:rPr")
    fonts = OxmlElement("w:rFonts")
    fonts.set(qn("w:ascii"), FONT)
    fonts.set(qn("w:hAnsi"), FONT)
    props.append(fonts)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), GREEN)
    props.append(color)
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
    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def add_inline(paragraph, text, size=8.5, color=MID):
    pattern = re.compile(r"(\*\*.*?\*\*|\[[^\]]+\]\(https?://[^)]+\))")
    pos = 0
    for match in pattern.finditer(text):
        if match.start() > pos:
            set_font(paragraph.add_run(text[pos:match.start()]), size, color=color)
        token = match.group(0)
        if token.startswith("**"):
            set_font(paragraph.add_run(token[2:-2]), size, bold=True, color=DARK)
        else:
            found = re.fullmatch(r"\[([^\]]+)\]\((https?://[^)]+)\)", token)
            add_link(paragraph, found.group(1), found.group(2), size)
        pos = match.end()
    if pos < len(text):
        set_font(paragraph.add_run(text[pos:]), size, color=color)


def add_section(doc, title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7.5)
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.keep_with_next = True
    set_font(p.add_run(title.upper()), 10.4, bold=True, color=GREEN)
    add_rule(p)


def add_capability(doc, line):
    match = re.match(r"- \*\*(.+?):\*\*\s*(.+)", line)
    if not match:
        raise ValueError(f"Invalid capability line: {line}")
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.02)
    p.paragraph_format.space_after = Pt(2.2)
    p.paragraph_format.line_spacing = 1.0
    set_font(p.add_run(match.group(1) + ": "), 8.75, bold=True, color=DARK)
    set_font(p.add_run(match.group(2)), 8.7, color=MID)
    p._p.get_or_add_pPr().append(OxmlElement("w:keepLines"))


def add_role(doc, heading, bullets):
    parts = [x.strip() for x in heading.split(" | ")]
    if len(parts) < 3:
        raise ValueError(f"Experience heading must contain title | organization | dates: {heading}")
    title, org, dates = parts[0], " | ".join(parts[1:-1]), parts[-1]
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(3.2)
    p.paragraph_format.space_after = Pt(0.2)
    p.paragraph_format.keep_with_next = True
    set_font(p.add_run(title), 9.25, bold=True, color=DARK)
    set_font(p.add_run(" | " + org), 9.0, color=MID)
    set_font(p.add_run("  " + dates), 8.2, bold=True, color=GREEN)
    for bullet in bullets:
        pb = doc.add_paragraph()
        pb.paragraph_format.left_indent = Inches(0.16)
        pb.paragraph_format.first_line_indent = Inches(-0.12)
        pb.paragraph_format.space_after = Pt(1.0)
        pb.paragraph_format.line_spacing = 1.0
        set_font(pb.add_run("• "), 8.3, bold=True, color=GOLD)
        add_inline(pb, bullet, 8.35, MID)
        pb._p.get_or_add_pPr().append(OxmlElement("w:keepLines"))


def add_case(doc, title, bullets, maturity):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4.0)
    p.paragraph_format.space_after = Pt(0.5)
    p.paragraph_format.keep_with_next = True
    set_font(p.add_run(title), 9.35, bold=True, color=DARK)
    for bullet in bullets:
        pb = doc.add_paragraph()
        pb.paragraph_format.left_indent = Inches(0.16)
        pb.paragraph_format.first_line_indent = Inches(-0.12)
        pb.paragraph_format.space_after = Pt(1.0)
        pb.paragraph_format.line_spacing = 1.0
        set_font(pb.add_run("• "), 8.2, bold=True, color=GOLD)
        set_font(pb.add_run(bullet), 8.25, color=MID)
        pb._p.get_or_add_pPr().append(OxmlElement("w:keepLines"))
    pn = doc.add_paragraph()
    pn.paragraph_format.left_indent = Inches(0.16)
    pn.paragraph_format.space_after = Pt(1.0)
    pn.paragraph_format.line_spacing = 1.0
    set_font(pn.add_run("Maturity: "), 7.8, bold=True, color=MUTED)
    set_font(pn.add_run(maturity), 7.8, italic=True, color=MUTED)
    pn._p.get_or_add_pPr().append(OxmlElement("w:keepLines"))


def parse_sections(lines):
    sections, current, body = {}, None, []
    for line in lines:
        if line.startswith("## "):
            if current:
                sections[current] = body
            current, body = line[3:].strip(), []
        elif current:
            body.append(line.rstrip())
    if current:
        sections[current] = body
    return sections


def nonempty(lines):
    return [line.strip() for line in lines if line.strip()]


def groups_by_heading(lines):
    result, heading, body = [], None, []
    for raw in lines:
        line = raw.strip()
        if line.startswith("### "):
            if heading is not None:
                result.append((heading, body))
            heading, body = line[4:].strip(), []
        elif heading is not None and line:
            body.append(line)
    if heading is not None:
        result.append((heading, body))
    return result


def build():
    if not SOURCE.is_file():
        raise FileNotFoundError(f"Missing CV source: {SOURCE}")
    lines = SOURCE.read_text(encoding="utf-8").splitlines()
    if not lines or not lines[0].startswith("# "):
        raise ValueError("CV source must start with '# Name'")
    name = lines[0][2:].strip()
    header_lines = nonempty(lines[1:])
    if len(header_lines) < 4:
        raise ValueError("CV source header requires role, descriptor, domains and contact")
    role, strapline, domains, contact = header_lines[:4]
    portfolio = header_lines[4] if len(header_lines) >= 5 else None
    if role.startswith("**") and role.endswith("**"):
        role = role[2:-2]
    sections = parse_sections(lines)
    required = [
        "Professional profile",
        "Core engineering capabilities",
        "Professional experience & applied R&D",
        "Earlier background, education & languages",
        "Selected engineering work",
        "Technical environment",
    ]
    missing = [x for x in required if x not in sections]
    if missing:
        raise ValueError(f"Missing CV sections: {missing}")

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Inches(8.27), Inches(11.69)
    sec.top_margin, sec.bottom_margin = Inches(0.52), Inches(0.48)
    sec.left_margin, sec.right_margin = Inches(0.62), Inches(0.62)
    sec.header_distance, sec.footer_distance = Inches(0.22), Inches(0.22)
    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal._element.rPr.rFonts.set(qn("w:ascii"), FONT)
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), FONT)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    normal.font.size = Pt(9.0)
    normal.font.color.rgb = RGBColor.from_string(DARK)
    normal.paragraph_format.space_after = Pt(2.0)
    normal.paragraph_format.line_spacing = 1.04

    footer = sec.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    footer.paragraph_format.space_before = Pt(0)
    set_font(footer.add_run("Viktors Simonenko  |  Systems Architect & Integration Engineer  |  "), 7.0, color=MUTED)
    add_field(footer, "PAGE")

    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    set_font(p.add_run(name.upper()), 24, bold=True, color=DARK)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(1.2)
    set_font(p.add_run(role), 11.8, bold=True, color=GREEN)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(3.0)
    set_font(p.add_run(strapline), 10.0, bold=True, color=MID)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4.0)
    set_font(p.add_run(domains), 8.6, color=MUTED)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6.0)
    add_inline(p, contact, 8.4, MUTED)
    if portfolio:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4.0)
        p.paragraph_format.line_spacing = 1.0
        add_inline(p, portfolio, 7.9, MUTED)
    add_rule(p, color=GOLD, size="14", space="3")

    add_section(doc, "Professional profile")
    profile = " ".join(nonempty(sections["Professional profile"]))
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.line_spacing = 1.03
    set_font(p.add_run(profile), 8.9, color=MID)
    p._p.get_or_add_pPr().append(OxmlElement("w:keepLines"))

    add_section(doc, "Core engineering capabilities")
    for line in nonempty(sections["Core engineering capabilities"]):
        add_capability(doc, line)

    add_section(doc, "Professional experience & applied R&D")
    for heading, body in groups_by_heading(sections["Professional experience & applied R&D"]):
        add_role(doc, heading, [x[2:] for x in body if x.startswith("- ")])

    add_section(doc, "Earlier background, education & languages")
    for line in nonempty(sections["Earlier background, education & languages"]):
        if line.startswith("- "):
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(1.2)
            p.paragraph_format.line_spacing = 1.0
            add_inline(p, line[2:], 8.05, MID)

    doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    set_font(p.add_run(name.upper()), 15, bold=True, color=DARK)
    add_section(doc, "Selected engineering work")
    for heading, body in groups_by_heading(sections["Selected engineering work"]):
        bullets = [x[2:] for x in body if x.startswith("- ")]
        maturity_lines = [x for x in body if x.startswith("*Maturity:")]
        if len(maturity_lines) != 1:
            raise ValueError(f"Expected one maturity statement in case: {heading}")
        maturity = maturity_lines[0].removeprefix("*Maturity:").removesuffix("*").strip()
        add_case(doc, heading, bullets, maturity)

    add_section(doc, "Technical environment")
    for line in nonempty(sections["Technical environment"]):
        if line.startswith("- "):
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(1.3)
            p.paragraph_format.line_spacing = 1.0
            add_inline(p, line[2:], 8.1, MID)

    doc.core_properties.title = "Viktors Simonenko - Systems Architect & Integration Engineer"
    doc.core_properties.subject = "Full-stack systems engineering | Cyber-Physical Systems | Embedded & OT | Software & Data | Linux / Edge | CEA / AgTech"
    doc.core_properties.author = "Viktors Simonenko"
    doc.core_properties.keywords = "Systems Architecture, Systems Integration, Full-Stack Engineering, CPS, Embedded, OT, Linux, Edge, Software, Data, AI, CEA, AgTech"
    doc.save(OUTPUT)
    print(f"Created {OUTPUT}")


if __name__ == "__main__":
    build()
