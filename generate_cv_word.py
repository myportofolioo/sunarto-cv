"""
Generate a professional Microsoft Word CV from Edi Gunawan's portfolio data.
"""

from docx import Document
from docx.shared import Pt, Inches, Cm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import os

# ─── Constants ───────────────────────────────────────────────────────────────
ACCENT = RGBColor(0x1A, 0x73, 0xE8)  # Blue accent
DARK   = RGBColor(0x1E, 0x1E, 0x2E)  # Dark text
GRAY   = RGBColor(0x5A, 0x5A, 0x6E)  # Muted text
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_BG = RGBColor(0xF0, 0xF4, 0xFA)  # Light blue-gray

OUTPUT_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Edi_Gunawan_CV.docx")


def set_cell_shading(cell, color_hex):
    """Set cell background shading."""
    shading_elm = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading_elm)


def add_horizontal_line(doc, color="1A73E8", thickness=1):
    """Add a colored horizontal line to the document."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="{thickness * 6}" w:space="1" w:color="{color}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)
    return p


def set_paragraph_spacing(paragraph, before=0, after=0, line=None):
    """Set spacing for a paragraph."""
    pf = paragraph.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if line:
        pf.line_spacing = Pt(line)


def add_section_title(doc, title):
    """Add a styled section title with accent underline."""
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=14, after=2)
    run = p.add_run(title.upper())
    run.bold = True
    run.font.size = Pt(13)
    run.font.color.rgb = ACCENT
    run.font.name = "Calibri"
    # Add underline bar
    add_horizontal_line(doc, "1A73E8", thickness=1)
    return p


def add_bullet(doc, text, bold_prefix=None, indent_level=0):
    """Add a bullet point, optionally with a bold prefix."""
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.line_spacing = Pt(14)
    if indent_level:
        p.paragraph_format.left_indent = Inches(0.25 * (indent_level + 1))
    if bold_prefix:
        run_bold = p.add_run(bold_prefix)
        run_bold.bold = True
        run_bold.font.size = Pt(10)
        run_bold.font.name = "Calibri"
        run_bold.font.color.rgb = DARK
        run_rest = p.add_run(text)
        run_rest.font.size = Pt(10)
        run_rest.font.name = "Calibri"
        run_rest.font.color.rgb = DARK
    else:
        run = p.add_run(text)
        run.font.size = Pt(10)
        run.font.name = "Calibri"
        run.font.color.rgb = DARK
    return p


def add_text(doc, text, size=10, color=None, bold=False, italic=False, align=None):
    """Add a simple text paragraph."""
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.font.name = "Calibri"
    run.font.color.rgb = color or DARK
    run.bold = bold
    run.italic = italic
    if align:
        p.alignment = align
    set_paragraph_spacing(p, before=1, after=1, line=14)
    return p


def build_header(doc):
    """Build the header section with name, title, and contact info."""
    # Name
    p_name = doc.add_paragraph()
    p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p_name, before=0, after=2)
    run = p_name.add_run("EDI GUNAWAN")
    run.bold = True
    run.font.size = Pt(26)
    run.font.color.rgb = ACCENT
    run.font.name = "Calibri"

    # Title
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p_title, before=0, after=6)
    run = p_title.add_run("Network Provisioning Engineer")
    run.font.size = Pt(13)
    run.font.color.rgb = GRAY
    run.font.name = "Calibri"
    run.italic = True

    # Contact row using a table for clean layout
    tbl = doc.add_table(rows=1, cols=4)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True

    contacts = [
        ("✉  Edy_gun@outlook.com", None),
        ("📞  0851-0022-1257", None),
        ("🔗  linkedin.com/in/edigunawann", None),
        ("📍  Jakarta Timur, Indonesia", None),
    ]

    for i, (text, _) in enumerate(contacts):
        cell = tbl.cell(0, i)
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(text)
        run.font.size = Pt(8.5)
        run.font.name = "Calibri"
        run.font.color.rgb = GRAY
        set_cell_shading(cell, "F0F4FA")

    # Remove table borders
    tbl_element = tbl._tbl
    tblPr = tbl_element.tblPr if tbl_element.tblPr is not None else parse_xml(f'<w:tblPr {nsdecls("w")}/>')
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '  <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)
    if tbl_element.tblPr is None:
        tbl_element.insert(0, tblPr)

    add_horizontal_line(doc, "1A73E8", thickness=2)


def build_about(doc):
    """Build the About / Professional Summary section."""
    add_section_title(doc, "Professional Summary")
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=2, after=6, line=15)
    text = (
        "Highly motivated Network Engineer with over a decade of experience driving excellence "
        "in telecommunications and enterprise network infrastructure. Specialized in end-to-end delivery "
        "of robust network connectivity solutions—from initial provisioning, integration, and configuration "
        "to proactive on-site maintenance and advanced system troubleshooting. Technical expertise spans "
        "deploying and managing large-scale Metro-E networks, GPON optical infrastructure, and diverse "
        "routing/switching ecosystems utilizing industry-leading vendors such as Cisco, Huawei, Fiberhome, "
        "ZTE, Fortinet, and Alcatel."
    )
    run = p.add_run(text)
    run.font.size = Pt(10)
    run.font.name = "Calibri"
    run.font.color.rgb = DARK


def build_experience(doc):
    """Build the Experience section."""
    add_section_title(doc, "Professional Experience")

    experiences = [
        {
            "period": "2023 — Present",
            "role": "Nextgen Center",
            "company": "Digital Connectivity Service Division, Telkom Indonesia",
            "bullets": [
                "Monitoring Delivery orders for Next Generation SDWAN and Neucentrix Data Center products.",
                "Monitoring Service integration for Next Generation SDWAN and Neucentrix Data Center products.",
                "Monitoring Troubleshooting/Incidents for SDWAN and Neucentrix Data Center services.",
            ],
        },
        {
            "period": "2016 — 2023",
            "role": "TIM PROVISIONING",
            "company": "Service Delivery DSS Division, Telkom Indonesia",
            "bullets": [
                "Monitoring Delivery orders for Telkom Connectivity products.",
                "Monitoring Integration and Testing of Telkom services, ensuring services are ready for customer use.",
                "Monitoring Internal coordination related to the delivery order process.",
            ],
        },
        {
            "period": "2012 — 2016",
            "role": "New Installation & Troubleshooting Technician",
            "company": "CCAN, Telkom Akses",
            "bullets": [
                "Monitoring New installations for Telkom access networks, installing ONTs for services like Astinet, VPNIP, Metro Ethernet, SIP Trunk, and Indihome at customer locations.",
                "Monitoring Configuration and installation of hardware after deployment (Modems, Routers, Switches, VPNs, Astinet, Metro Links, SIP Trunks).",
                "Monitoring Network maintenance and performing service repairs during access-side issues.",
            ],
        },
        {
            "period": "2010 — 2012",
            "role": "Production Operator",
            "company": "Engine Assembly, PT Yamaha Indonesia Motor MFG",
            "bullets": [
                "Performing Engine Assembly for Yamaha Automatic Motorcycles.",
            ],
        },
    ]

    for exp in experiences:
        # Role + Period on same line
        p_role = doc.add_paragraph()
        set_paragraph_spacing(p_role, before=8, after=0)
        run_role = p_role.add_run(exp["role"])
        run_role.bold = True
        run_role.font.size = Pt(11)
        run_role.font.name = "Calibri"
        run_role.font.color.rgb = DARK

        # Period (right-aligned via tab)
        run_sep = p_role.add_run("    |    ")
        run_sep.font.size = Pt(10)
        run_sep.font.color.rgb = GRAY
        run_sep.font.name = "Calibri"

        run_period = p_role.add_run(exp["period"])
        run_period.font.size = Pt(10)
        run_period.font.color.rgb = ACCENT
        run_period.font.name = "Calibri"
        run_period.bold = True

        # Company
        p_comp = doc.add_paragraph()
        set_paragraph_spacing(p_comp, before=0, after=2)
        run_comp = p_comp.add_run(exp["company"])
        run_comp.font.size = Pt(10)
        run_comp.font.name = "Calibri"
        run_comp.font.color.rgb = GRAY
        run_comp.italic = True

        # Bullets
        for bullet in exp["bullets"]:
            add_bullet(doc, bullet)


def build_projects(doc):
    """Build the Project Experience section."""
    add_section_title(doc, "Project Experience")

    projects = [
        {
            "name": "METRO Ethernet LINK Project for KPK (Corruption Eradication Commission)",
            "period": "Dec 2016 — Feb 2017",
            "desc": "Successfully delivered and installed the METRO-Ethernet delivery link order across 51 locations in Jakarta.",
        },
        {
            "name": "ASIAN GAMES 2018 Link Project (Jakarta & Palembang)",
            "period": "Jul 2018 — Sep 2018",
            "desc": "Successfully delivered and installed ASTINET (internet link), METRO-Ethernet & IPBABX circuit delivery link orders at all match venues.",
        },
        {
            "name": "IMF Annual Meetings 2018 Link Project (Bali)",
            "period": "Oct 2018",
            "desc": "Successfully delivered and installed ASTINET (internet link) and METRO-Ethernet delivery link orders catering to global delegations.",
        },
        {
            "name": "OUR OCEAN CONFERENCE 2018 Project (Bali)",
            "period": "Oct 2018",
            "desc": "Successfully delivered and installed ASTINET (internet link) and METRO-Ethernet delivery link orders.",
        },
    ]

    for proj in projects:
        p_name = doc.add_paragraph()
        set_paragraph_spacing(p_name, before=6, after=0)
        run = p_name.add_run(proj["name"])
        run.bold = True
        run.font.size = Pt(10.5)
        run.font.name = "Calibri"
        run.font.color.rgb = DARK

        run_sep = p_name.add_run("    |    ")
        run_sep.font.size = Pt(9)
        run_sep.font.color.rgb = GRAY

        run_period = p_name.add_run(proj["period"])
        run_period.font.size = Pt(9.5)
        run_period.font.color.rgb = ACCENT
        run_period.font.name = "Calibri"

        p_desc = doc.add_paragraph()
        set_paragraph_spacing(p_desc, before=0, after=2)
        run_desc = p_desc.add_run(proj["desc"])
        run_desc.font.size = Pt(10)
        run_desc.font.name = "Calibri"
        run_desc.font.color.rgb = GRAY


def build_certifications(doc):
    """Build the Certifications section."""
    add_section_title(doc, "Certifications")

    certs = [
        ("FCF Cybersecurity", "Fortinet Certified Fundamentals"),
        ("FCA Cybersecurity", "Fortinet Certified Associate"),
        ("FCP Secure Networking", "Fortinet Certified Professional"),
        ("FCSS Specialist", "Fortinet Solution Specialist"),
        ("IT Automation with Python", "Coursera · Google"),
        ("AI Essentials", "Coursera · Google"),
        ("Prompting Essentials", "Coursera · Google"),
    ]

    # Build as a 2-column table
    rows_needed = (len(certs) + 1) // 2
    tbl = doc.add_table(rows=rows_needed, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

    for idx, (name, issuer) in enumerate(certs):
        row = idx // 2
        col = idx % 2
        cell = tbl.cell(row, col)
        cell.text = ""
        p = cell.paragraphs[0]
        set_paragraph_spacing(p, before=3, after=3)

        run_icon = p.add_run("🏅  ")
        run_icon.font.size = Pt(10)

        run_name = p.add_run(name)
        run_name.bold = True
        run_name.font.size = Pt(10)
        run_name.font.name = "Calibri"
        run_name.font.color.rgb = DARK

        run_issuer = p.add_run(f"\n     {issuer}")
        run_issuer.font.size = Pt(9)
        run_issuer.font.name = "Calibri"
        run_issuer.font.color.rgb = GRAY

    # Remove table borders
    tbl_element = tbl._tbl
    tblPr = tbl_element.tblPr if tbl_element.tblPr is not None else parse_xml(f'<w:tblPr {nsdecls("w")}/>')
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '  <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '  <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)
    if tbl_element.tblPr is None:
        tbl_element.insert(0, tblPr)


def build_skills(doc):
    """Build the Skills section."""
    add_section_title(doc, "Technical Skills")

    skills = {
        "Routing & Switching": [
            "Cisco Router & Switch", "HP Switch", "Fiberhome Switch",
            "Alcatel Metro-E", "Huawei Metro-E",
        ],
        "GPON & Optical": [
            "GPON Fiberhome", "GPON ZTE", "GPON Huawei", "GPON Alcatel",
        ],
        "Systems & Support": [
            "OSS System", "NMS System", "Hardware Troubleshooting",
            "Database Troubleshooting", "Transmission Issues", "On-site Maintenance",
        ],
        "Core Competencies": [
            "Team Coordination", "Project Management",
            "Fluent English", "Circuit Integration",
        ],
    }

    for category, items in skills.items():
        p = doc.add_paragraph()
        set_paragraph_spacing(p, before=6, after=2)
        run_cat = p.add_run(f"{category}:  ")
        run_cat.bold = True
        run_cat.font.size = Pt(10)
        run_cat.font.name = "Calibri"
        run_cat.font.color.rgb = DARK

        run_items = p.add_run("  •  ".join(items))
        run_items.font.size = Pt(10)
        run_items.font.name = "Calibri"
        run_items.font.color.rgb = GRAY


def build_education(doc):
    """Build the Education section."""
    add_section_title(doc, "Education")

    p_degree = doc.add_paragraph()
    set_paragraph_spacing(p_degree, before=6, after=0)
    run = p_degree.add_run("Bachelor of Computer Science / Informatics Engineering")
    run.bold = True
    run.font.size = Pt(11)
    run.font.name = "Calibri"
    run.font.color.rgb = DARK

    p_school = doc.add_paragraph()
    set_paragraph_spacing(p_school, before=0, after=0)
    run = p_school.add_run("Universitas Muhammadiyah Jakarta")
    run.font.size = Pt(10)
    run.font.name = "Calibri"
    run.font.color.rgb = GRAY
    run.italic = True

    run_sep = p_school.add_run("    |    ")
    run_sep.font.size = Pt(9)
    run_sep.font.color.rgb = GRAY

    run_year = p_school.add_run("Graduated Nov 2017")
    run_year.font.size = Pt(10)
    run_year.font.name = "Calibri"
    run_year.font.color.rgb = ACCENT
    run_year.bold = True


def main():
    doc = Document()

    # ─── Page margins ────────────────────────────────────────────────────
    for section in doc.sections:
        section.top_margin = Cm(1.5)
        section.bottom_margin = Cm(1.5)
        section.left_margin = Cm(2)
        section.right_margin = Cm(2)

    # ─── Default font ────────────────────────────────────────────────────
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10)
    style.font.color.rgb = DARK
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.space_after = Pt(0)

    # ─── Build sections ──────────────────────────────────────────────────
    build_header(doc)
    build_about(doc)
    build_experience(doc)
    build_projects(doc)
    build_certifications(doc)
    build_skills(doc)
    build_education(doc)

    # ─── Save ────────────────────────────────────────────────────────────
    doc.save(OUTPUT_PATH)
    print(f"[OK] CV generated successfully: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
