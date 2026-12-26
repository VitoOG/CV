from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from pathlib import Path

OUT = Path(__file__).resolve().parent
OUT.mkdir(parents=True, exist_ok=True)
GREEN = '44891A'
GOLD = 'D8B400'
INK = '202522'
MUTED = '5E665F'
PALE = 'F3F4EF'
RULE = 'D9DED6'
WHITE = 'FFFFFF'


def set_cell_shading(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn('w:shd'))
    if shd is None:
        shd = OxmlElement('w:shd')
        tcPr.append(shd)
    shd.set(qn('w:fill'), fill)


def set_cell_border(cell, **kwargs):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    borders = tcPr.first_child_found_in('w:tcBorders')
    if borders is None:
        borders = OxmlElement('w:tcBorders')
        tcPr.append(borders)
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        if edge in kwargs:
            tag = 'w:{}'.format(edge)
            element = borders.find(qn(tag))
            if element is None:
                element = OxmlElement(tag)
                borders.append(element)
            for key in ['val', 'sz', 'space', 'color']:
                if key in kwargs[edge]:
                    element.set(qn('w:{}'.format(key)), str(kwargs[edge][key]))


def set_cell_margins(cell, top=90, start=120, bottom=90, end=120):
    tc = cell._tc
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = tcPr.first_child_found_in('w:tcMar')
    if tcMar is None:
        tcMar = OxmlElement('w:tcMar')
        tcPr.append(tcMar)
    for m, v in [('top', top), ('start', start), ('bottom', bottom), ('end', end)]:
        node = tcMar.find(qn('w:' + m))
        if node is None:
            node = OxmlElement('w:' + m)
            tcMar.append(node)
        node.set(qn('w:w'), str(v))
        node.set(qn('w:type'), 'dxa')


def add_bottom_border(paragraph, color=RULE, size='6'):
    p = paragraph._p
    pPr = p.get_or_add_pPr()
    pBdr = pPr.find(qn('w:pBdr'))
    if pBdr is None:
        pBdr = OxmlElement('w:pBdr')
        pPr.append(pBdr)
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), size)
    bottom.set(qn('w:space'), '4')
    bottom.set(qn('w:color'), color)
    pBdr.append(bottom)


def style_run(run, size=9, bold=False, color=INK, font='Noto Serif', italic=False):
    run.font.name = font
    run._element.rPr.rFonts.set(qn('w:eastAsia'), font)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor.from_string(color)
    return run


def add_text(p, text, size=9, bold=False, color=INK, italic=False):
    return style_run(p.add_run(text), size, bold, color, italic=italic)


def add_link(p, text, url, size=8, color=GREEN):
    part = p.part
    r_id = part.relate_to(url, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', is_external=True)
    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id)
    run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    rFonts = OxmlElement('w:rFonts')
    rFonts.set(qn('w:ascii'), 'Noto Serif')
    rFonts.set(qn('w:hAnsi'), 'Noto Serif')
    rPr.append(rFonts)
    color_el = OxmlElement('w:color')
    color_el.set(qn('w:val'), color)
    rPr.append(color_el)
    underline = OxmlElement('w:u')
    underline.set(qn('w:val'), 'single')
    rPr.append(underline)
    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), str(int(size*2)))
    rPr.append(sz)
    bold_el = OxmlElement('w:b')
    rPr.append(bold_el)
    run.append(rPr)
    t = OxmlElement('w:t')
    t.text = text
    run.append(t)
    hyperlink.append(run)
    p._p.append(hyperlink)
    return hyperlink


def setup_doc():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Inches(8.27)
    sec.page_height = Inches(11.69)
    sec.top_margin = Inches(0.52)
    sec.bottom_margin = Inches(0.50)
    sec.left_margin = Inches(0.62)
    sec.right_margin = Inches(0.62)
    sec.header_distance = Inches(0.24)
    sec.footer_distance = Inches(0.25)

    normal = doc.styles['Normal']
    normal.font.name = 'Noto Serif'
    normal._element.rPr.rFonts.set(qn('w:eastAsia'), 'Noto Serif')
    normal.font.size = Pt(8.8)
    normal.font.color.rgb = RGBColor.from_string(INK)
    normal.paragraph_format.space_after = Pt(2.4)
    normal.paragraph_format.line_spacing = 1.04

    footer = sec.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.space_before = Pt(0)
    add_text(p, 'VIKTORS SIMONENKO  /  SENIOR SYSTEMS ARCHITECT', 7, True, MUTED)
    add_text(p, '     •     ', 7, False, GOLD)
    fld = OxmlElement('w:fldSimple')
    fld.set(qn('w:instr'), 'PAGE')
    p._p.append(fld)
    return doc


def section_label(doc, label, top=5, bottom=3):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(top)
    p.paragraph_format.space_after = Pt(bottom)
    p.paragraph_format.keep_with_next = True
    add_text(p, label.upper(), 8, True, GREEN)
    add_bottom_border(p, RULE, '5')
    return p


def add_bullet_cell(cell, heading, body):
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    set_cell_margins(cell, top=90, start=130, bottom=95, end=130)
    set_cell_shading(cell, PALE)
    set_cell_border(cell, top={'val':'single','sz':'10','color':GREEN}, bottom={'val':'nil','sz':'0','color':PALE}, left={'val':'nil','sz':'0','color':PALE}, right={'val':'nil','sz':'0','color':PALE})
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    add_text(p, heading, 9.1, True, INK)
    p2 = cell.add_paragraph()
    p2.paragraph_format.space_after = Pt(0)
    p2.paragraph_format.line_spacing = 1.01
    add_text(p2, body, 8.15, False, MUTED)


def add_experience(doc, role, org, dates, desc):
    t = doc.add_table(rows=1, cols=2)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    t.columns[0].width = Inches(5.65)
    t.columns[1].width = Inches(1.35)
    c1, c2 = t.rows[0].cells
    c1.width = Inches(5.65)
    c2.width = Inches(1.35)
    for c in (c1,c2):
        set_cell_margins(c, top=30, start=0, bottom=10, end=0)
        set_cell_border(c, top={'val':'nil','sz':'0','color':WHITE},bottom={'val':'nil','sz':'0','color':WHITE},left={'val':'nil','sz':'0','color':WHITE},right={'val':'nil','sz':'0','color':WHITE})
    p=c1.paragraphs[0]; p.paragraph_format.space_after=Pt(0); p.paragraph_format.keep_with_next=True
    add_text(p, role, 9.2, True, INK)
    add_text(p, '  /  '+org, 8.8, False, MUTED)
    p2=c2.paragraphs[0]; p2.alignment=WD_ALIGN_PARAGRAPH.RIGHT; p2.paragraph_format.space_after=Pt(0)
    add_text(p2, dates, 7.8, True, GREEN)
    pd=c1.add_paragraph(); pd.paragraph_format.left_indent=Inches(0); pd.paragraph_format.space_after=Pt(2.2); pd.paragraph_format.line_spacing=1.02
    add_text(pd, desc, 8.2, False, MUTED)
    return t


def project_item(doc, name, category, detail, url=None):
    t = doc.add_table(rows=1, cols=2)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit=False
    t.columns[0].width= Inches(1.46)
    t.columns[1].width= Inches(5.50)
    a,b=t.rows[0].cells
    a.width= Inches(1.46); b.width= Inches(5.50)
    for c in (a,b):
        set_cell_margins(c, top=55, start=70, bottom=55, end=70)
        set_cell_border(c, top={'val':'nil','sz':'0','color':WHITE},bottom={'val':'single','sz':'4','color':RULE},left={'val':'nil','sz':'0','color':WHITE},right={'val':'nil','sz':'0','color':WHITE})
    p=a.paragraphs[0]; p.paragraph_format.space_after=Pt(0)
    add_text(p, category.upper(), 7.1, True, GREEN)
    p2=b.paragraphs[0]; p2.paragraph_format.space_after=Pt(0); p2.paragraph_format.keep_with_next=True
    if url:
        add_link(p2, name, url, 9, GREEN)
    else:
        add_text(p2, name, 9.1, True, INK)
    p3=b.add_paragraph(); p3.paragraph_format.space_after=Pt(0); p3.paragraph_format.line_spacing=1.02
    add_text(p3, detail, 8.1, False, MUTED)
    return t


doc = setup_doc()

# PAGE 1 — identity, positioning, core capabilities and experience.
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(1)
p.paragraph_format.space_after = Pt(1)
add_text(p, 'INDEPENDENT ENGINEERING  /  LATVIA', 8, True, GREEN)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(0)
p.paragraph_format.space_after = Pt(0)
add_text(p, 'Viktors Simonenko', 27, True, INK)

p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(3)
add_text(p, 'SENIOR SYSTEMS ARCHITECT', 12.2, True, GREEN)
add_text(p, '   |   Automation & Systems Integration Engineer', 10, True, INK)

p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(5)
add_text(p, 'Systems Architecture  ·  Automation  ·  Integration  ·  DevOps  ·  Linux / Edge', 8.7, True, MUTED)

p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(6)
add_text(p, 'ML/DL Systems Integration  ·  SecOps  ·  CPS / CPBS  ·  CEA / AgTech', 8.7, True, MUTED)
add_bottom_border(p, GREEN, '14')

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(5)
p.paragraph_format.space_after = Pt(2)
add_text(p, 'Saulkrasti, Latvia   |   Remote / Hybrid / B2B   |   ', 8, False, MUTED)
add_link(p, 'Portfolio', 'https://vitoog.github.io/Landingpage', 8)
add_text(p, '   |   ', 8, False, MUTED)
add_link(p, 'GitHub', 'https://github.com/VitoOG/sovereign-engineering-platform', 8)
add_text(p, '   |   ', 8, False, MUTED)
add_link(p, 'LinkedIn', 'https://www.linkedin.com/in/viktors-simonenko', 8)

section_label(doc, 'Professional profile', top=7, bottom=4)
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(3)
p.paragraph_format.line_spacing = 1.08
add_text(p, 'Independent systems architect and integration engineer working across hardware, firmware, Linux / Edge, networks, OT/IT, control, data, AI and physical processes. I translate cross-domain requirements into system boundaries, interfaces, state flows, prototypes and verification plans.', 9, False, INK)
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(2)
p.paragraph_format.line_spacing = 1.08
add_text(p, 'The engineering approach is reliability-first: deterministic behaviour, explicit authority boundaries, observable operation, reproducible testing, maintainable interfaces and defined recovery paths. R&D spans cyber-physical and cyber-physical biological systems, local-first AI infrastructure, security research and controlled-environment agriculture.', 8.7, False, MUTED)

section_label(doc, 'Architecture and engineering capabilities', top=5, bottom=4)
capabilities = [
    ('Systems architecture & integration', 'Requirements decomposition; system and interface boundaries; Hardware–Firmware–Software–OT/IT–Network–Data integration; traceability and lifecycle thinking.'),
    ('Automation & control', 'Embedded sensing and actuator prototypes; telemetry; state models; calibration and acceptance planning; safety-oriented control boundaries.'),
    ('DevOps & Linux / Edge', 'Linux environments; local services and edge runtimes; Python / Bash automation; Git workflows; CI checks; reproducible build, deployment and recovery.'),
    ('ML / DL systems integration', 'Local inference and runtime integration; model-service boundaries; data and engineering-knowledge workflows; AI authority separation.'),
    ('SecOps & security research', 'Threat modelling; source-level security research; authorization and state-boundary analysis; offline screening tools; synthetic security test environments; evidence-led reporting.'),
    ('CPS / CPBS / CEA / AgTech', 'Greenhouse and hydroponic systems; sensing and monitoring; pH / EC / TDS reference calculations; nutrient-process interfaces; biological-process integration.'),
]
t = doc.add_table(rows=3, cols=2)
t.alignment = WD_TABLE_ALIGNMENT.CENTER
t.autofit=False
t.columns[0].width= Inches(3.47); t.columns[1].width= Inches(3.47)
for i,(h,b) in enumerate(capabilities):
    c=t.cell(i//2,i%2)
    add_bullet_cell(c,h,b)
for row in t.rows:
    for c in row.cells: c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.TOP

section_label(doc, 'Professional experience and R&D', top=7, bottom=3)
add_experience(doc, 'Founder & Board Member', 'SIA Golden Greens Crop · Latvia', '2026–PRESENT', 'Established the company as a vehicle for independent CEA / AgTech research and development, engineering work and future product development.')
add_experience(doc, 'Independent Systems Architect & Engineering R&D', 'Independent practice', '2020–PRESENT', 'Architecture and integration work across CPS / Edge infrastructure, local-first AI and engineering knowledge systems, automation concepts, security research workflows and technical documentation.')
add_experience(doc, 'CEA / Hydroponics Research & Development', 'Independent R&D', '2018–PRESENT', 'Long-running practical R&D into controlled-environment growing systems, embedded sensing, environmental monitoring, nutrient-process calculations and the integration of biological and technical systems.')

# PAGE 2 — selected portfolio evidence and technical environment.
doc.add_page_break()
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(0)
p.paragraph_format.space_after = Pt(1)
add_text(p, 'VIKTORS SIMONENKO  /  SELECTED WORK', 8, True, GREEN)
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(5)
add_text(p, 'Engineering projects & evidence', 22, True, INK)
add_bottom_border(p, GREEN, '12')

p = doc.add_paragraph()
p.paragraph_format.space_before=Pt(4)
p.paragraph_format.space_after=Pt(5)
add_text(p, 'Selected work demonstrates different maturity levels: implemented web tools, source-level engineering audits, prototypes, research environments and design-stage architecture. Status is stated explicitly.', 8.6, False, MUTED)

section_label(doc, 'Selected engineering work', top=3, bottom=3)
project_item(doc, 'CEA / CPBS system reconstruction', 'Embedded / CPS', 'Audited a historical CEA firmware and service corpus; mapped sensor, actuator, telemetry and service boundaries; documented implementation risks and produced a source-backed refactoring roadmap.', 'https://github.com/vitoldsvisvaldis-bit/formulas/tree/main/CEA')
project_item(doc, 'SW_Station — measurement & dosing baseline', 'Controls / QA', 'Developed unit-explicit reference calculations, ionic charge-balance work and a staged T0–T7 verification / acceptance plan for sensing, pump calibration, dose-state logic and fault testing.', 'https://github.com/vitoldsvisvaldis-bit/SW_Station')
project_item(doc, 'Golden Greens Spatial System', 'WebGL / MVP 0.1', 'Implemented a browser-side 3D CEA product configurator with 11 product families, parametric geometry, preliminary area / lighting / air-volume estimates and JSON, CSV, OBJ and MTL exports. MVP 0.1; preliminary engineering estimates.', 'https://github.com/VitoOG/golden-greens-spatial-system')
project_item(doc, 'ERICA OS — local-first AI infrastructure', 'AI / Edge R&D', 'Architecture and prototype work on local-first inference, runtime integration and engineering-knowledge workflows, with explicit boundaries between AI analysis and physical control. R&D / staged prototype.')
project_item(doc, 'Engineering Knowledge Hub', 'Knowledge systems', 'Implemented a public, GitHub-backed engineering workspace with repository exploration, commit-pinned file previews, source provenance, search and backlinks.', 'https://github.com/vitoldsvisvaldis-bit/engineering-knowledge-hub')
project_item(doc, 'Security research tooling & test labs', 'SecOps / Research', 'Built offline candidate-screening workflows and synthetic labs covering API authorization, task / artifact ownership and transaction-authentication models, with reproducible tests and evidence provenance.')
project_item(doc, 'Sovereign Engineering Platform (SEP)', 'CPS architecture', 'Published a design-stage reference framework for CPS layer contracts, deterministic control boundaries, AI authority limits, traceability, threat modelling and recovery. Public maturity: design-stage.', 'https://github.com/VitoOG/sovereign-engineering-platform')

section_label(doc, 'Technical environment', top=7, bottom=3)
t2=doc.add_table(rows=2, cols=2)
t2.alignment=WD_TABLE_ALIGNMENT.CENTER
t2.autofit=False
t2.columns[0].width= Inches(3.47); t2.columns[1].width= Inches(3.47)
tech = [
 ('Languages & scripting', 'Python · C / C++ (embedded) · Bash · JavaScript · HTML / CSS · Rust (native R&D)'),
 ('Systems & interfaces', 'Linux · Edge runtimes · MCU / serial interfaces · HTTP · JSON / CSV · Git / GitHub · GitHub Actions'),
 ('Engineering methods', 'Requirements decomposition · interface contracts · state / data-flow analysis · telemetry · test planning · reproducible evidence · fault isolation'),
 ('Security methods', 'Threat modelling · authorization analysis · source review · offline screening · synthetic test harnesses · evidence provenance'),
]
for i,(h,b) in enumerate(tech):
    add_bullet_cell(t2.cell(i//2,i%2),h,b)

section_label(doc, 'Education & languages', top=7, bottom=3)
p=doc.add_paragraph(); p.paragraph_format.space_after=Pt(1)
add_text(p, 'Rīgas Itas Kozakēvičas Poļu vidusskola', 8.6, True, INK)
add_text(p, '  ·  2003–2016', 8.3, False, MUTED)
p=doc.add_paragraph(); p.paragraph_format.space_after=Pt(0)
add_text(p, 'Russian', 8.2, True, INK); add_text(p, ' — native    ', 8.1, False, MUTED)
add_text(p, 'Latvian', 8.2, True, INK); add_text(p, ' — B1 (self-assessed)', 8.1, False, MUTED)
p=doc.add_paragraph(); p.paragraph_format.space_after=Pt(0)
add_text(p, 'English', 8.2, True, INK); add_text(p, ' — technical reading / writing; speaking in development    ', 8.1, False, MUTED)
add_text(p, 'Polish', 8.2, True, INK); add_text(p, ' — basic', 8.1, False, MUTED)

doc.core_properties.title = 'Viktors Simonenko — Senior Systems Architect'
doc.core_properties.subject = 'Systems Architecture, Automation, Systems Integration, DevOps, ML/DL Systems Integration, SecOps, CPS, CPBS, CEA and AgTech'
doc.core_properties.author = 'Viktors Simonenko'
doc.core_properties.keywords = 'Senior Systems Architect, CPS, CPBS, DevOps, Edge, Automation, Integration, SecOps, CEA, AgTech'
doc.save(OUT / 'Viktors_Simonenko_Senior_Systems_Architect.docx')
