"""
Generate a professional Microsoft Word CV (Bahasa Indonesia) from Sunarto's portfolio data.
"""

from docx import Document
from docx.shared import Pt, Inches, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import os

# ─── Constants ───────────────────────────────────────────────────────────────
ACCENT = RGBColor(0x1A, 0x73, 0xE8)
DARK   = RGBColor(0x1E, 0x1E, 0x2E)
GRAY   = RGBColor(0x5A, 0x5A, 0x6E)
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)

OUTPUT_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Sunarto_CV_ID.docx")


def set_cell_shading(cell, color_hex):
    shading_elm = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading_elm)


def add_horizontal_line(doc, color="1A73E8", thickness=1):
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
    pf = paragraph.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if line:
        pf.line_spacing = Pt(line)


def add_section_title(doc, title):
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=14, after=2)
    run = p.add_run(title.upper())
    run.bold = True
    run.font.size = Pt(13)
    run.font.color.rgb = ACCENT
    run.font.name = "Calibri"
    add_horizontal_line(doc, "1A73E8", thickness=1)
    return p


def add_bullet(doc, text):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.line_spacing = Pt(14)
    run = p.add_run(text)
    run.font.size = Pt(10)
    run.font.name = "Calibri"
    run.font.color.rgb = DARK
    return p


def remove_table_borders(tbl):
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


def build_header(doc):
    LOGO_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "LOGO")
    photo_path = os.path.join(LOGO_DIR, "SUNARTO.jpeg")

    # Header table: photo on left, name/title/contact on right
    header_tbl = doc.add_table(rows=1, cols=2)
    header_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(header_tbl)

    # Set column widths
    header_tbl.columns[0].width = Cm(4)
    header_tbl.columns[1].width = Cm(13)

    # Left cell: photo
    photo_cell = header_tbl.cell(0, 0)
    photo_cell.width = Cm(4)
    photo_p = photo_cell.paragraphs[0]
    photo_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(photo_p, before=0, after=0)
    if os.path.exists(photo_path):
        run = photo_p.add_run()
        run.add_picture(photo_path, width=Cm(3.5))

    # Right cell: name, title, contacts
    info_cell = header_tbl.cell(0, 1)
    info_cell.width = Cm(13)

    # Clear default paragraph
    info_cell.text = ""

    # Nama
    p_name = info_cell.paragraphs[0]
    p_name.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(p_name, before=0, after=2)
    run = p_name.add_run("SUNARTO")
    run.bold = True
    run.font.size = Pt(26)
    run.font.color.rgb = ACCENT
    run.font.name = "Calibri"

    # Jabatan
    p_title = info_cell.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_spacing(p_title, before=0, after=6)
    run = p_title.add_run("Network Engineer")
    run.font.size = Pt(13)
    run.font.color.rgb = GRAY
    run.font.name = "Calibri"
    run.italic = True

    # Kontak in the right cell
    contact_tbl = info_cell.add_table(rows=1, cols=3)
    contact_tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    contact_tbl.autofit = True

    contacts = [
        "Email: nartoeje@gmail.com",
        "Telepon: 0851-0022-1356",
        "WhatsApp: 0851-0022-1356",
    ]

    for i, text in enumerate(contacts):
        cell = contact_tbl.cell(0, i)
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = p.add_run(text)
        run.font.size = Pt(8.5)
        run.font.name = "Calibri"
        run.font.color.rgb = GRAY
        set_cell_shading(cell, "F0F4FA")

    remove_table_borders(contact_tbl)
    add_horizontal_line(doc, "1A73E8", thickness=2)


def build_personal_data(doc):
    add_section_title(doc, "Data Diri")

    personal_info = [
        ("Nama", "Sunarto"),
        ("Tempat, Tanggal Lahir", "Subang, 28 Juni 1988"),
        ("Jenis Kelamin", "Laki-Laki"),
        ("Negara", "Indonesia"),
        ("Status", "Menikah"),
        ("Agama", "Islam"),
        ("Alamat (KTP)", "Perum Pesona Kahuripan 3 tahap 4 blok H5 no 08, RT/RW 026/011 kel mampir kec cileungsi, kabupaten Bogor"),
    ]

    tbl = doc.add_table(rows=len(personal_info), cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    remove_table_borders(tbl)

    tbl.columns[0].width = Cm(4.5)
    tbl.columns[1].width = Cm(12.5)

    for i, (label, value) in enumerate(personal_info):
        # Label cell
        cell_label = tbl.cell(i, 0)
        cell_label.text = ""
        p_label = cell_label.paragraphs[0]
        set_paragraph_spacing(p_label, before=1, after=1, line=14)
        run_label = p_label.add_run(label)
        run_label.bold = True
        run_label.font.size = Pt(10)
        run_label.font.name = "Calibri"
        run_label.font.color.rgb = DARK

        # Value cell
        cell_value = tbl.cell(i, 1)
        cell_value.text = ""
        p_value = cell_value.paragraphs[0]
        set_paragraph_spacing(p_value, before=1, after=1, line=14)
        run_colon = p_value.add_run(": ")
        run_colon.font.size = Pt(10)
        run_colon.font.name = "Calibri"
        run_colon.font.color.rgb = DARK
        run_value = p_value.add_run(value)
        run_value.font.size = Pt(10)
        run_value.font.name = "Calibri"
        run_value.font.color.rgb = GRAY


def build_about(doc):
    add_section_title(doc, "Ringkasan Profesional")
    p = doc.add_paragraph()
    set_paragraph_spacing(p, before=2, after=6, line=15)
    text = (
        "Network Engineer dengan pengalaman lebih dari 13 tahun di industri telekomunikasi, berfokus pada "
        "implementasi jaringan, koordinasi proyek lapangan, dan integrasi perangkat IoT. Berpengalaman dalam "
        "instalasi dan konfigurasi GPON, layanan jaringan korporat, serta pengawalan proyek digitalisasi "
        "dan deployment infrastruktur.\n\n"
        "Saat ini berperan sebagai Project Coordinator, terbiasa mengelola aktivitas lapangan, memastikan "
        "kelancaran implementasi, serta menjaga kualitas delivery sesuai standar dan target waktu. Memiliki "
        "kemampuan dalam troubleshooting jaringan, monitoring progres pekerjaan, serta koordinasi lintas tim "
        "untuk mendukung pencapaian SLA dan keberhasilan proyek."
    )
    run = p.add_run(text)
    run.font.size = Pt(10)
    run.font.name = "Calibri"
    run.font.color.rgb = DARK


def build_experience(doc):
    add_section_title(doc, "Pengalaman Kerja")

    experiences = [
        {
            "period": "Feb 2026 \u2014 Sekarang",
            "role": "Project Koordinator Lapangan \u2014 Integrasi IoT SPPG MBG",
            "company": "PT Telkom Akses",
            "desc": "Bertanggung jawab dalam koordinasi dan pelaksanaan proyek integrasi perangkat IoT pada sistem SPPG, mencakup instalasi, konfigurasi, hingga integrasi ke command center untuk memastikan seluruh perangkat beroperasi secara optimal dan real-time.",
            "bullets": [
                "Mengkoordinasikan tim teknisi lapangan dalam instalasi dan konfigurasi perangkat IoT (CCTV, router Teltonika, dan perangkat pendukung)",
                "Memastikan implementasi perangkat sesuai standar teknis dan kebutuhan proyek",
                "Melakukan validasi konfigurasi jaringan (IP address static/DHCP) untuk integrasi ke sistem monitoring / command center",
                "Mengawal proses integrasi perangkat hingga status online dan ter-monitoring dengan baik",
                "Melakukan troubleshooting jaringan dan perangkat (LAN, NIC, DHCP, konektivitas router) untuk menjaga kelancaran operasional",
                "Berkoordinasi dengan tim pusat untuk sinkronisasi data dan validasi integrasi perangkat",
                "Menyusun dokumentasi instalasi (foto eviden, data perangkat, IP & MAC address) secara terstruktur",
                "Menyusun laporan progres harian serta identifikasi kendala proyek",
            ],
        },
        {
            "period": "Okt 2025 \u2014 Jan 2026",
            "role": "Project Koordinator Lapangan \u2014 Penarikan Kabel Telin (Telkom Indonesia International)",
            "company": "PT Telkom Akses",
            "desc": "Berperan dalam pengawasan dan koordinasi pekerjaan penarikan kabel fiber optic untuk mendukung pembangunan infrastruktur jaringan milik Telin, mencakup jalur bawah tanah dan udara.",
            "bullets": [
                "Mengawasi pelaksanaan penarikan kabel fiber optic (underground & aerial) sesuai standar teknis dan keselamatan kerja",
                "Mengkoordinasikan tim lapangan dan vendor dalam proses deployment jaringan agar berjalan sesuai timeline proyek",
                "Memastikan kualitas instalasi kabel (routing, penempatan, dan kerapihan) sesuai spesifikasi yang ditetapkan",
                "Melakukan monitoring progres pekerjaan serta memastikan penyelesaian sesuai target",
                "Mengidentifikasi kendala di lapangan dan melakukan eskalasi untuk percepatan penyelesaian",
                "Berkoordinasi dengan pihak terkait untuk memastikan kelancaran implementasi jaringan",
            ],
        },
        {
            "period": "Jul 2025 \u2014 Sep 2025",
            "role": "Project Koordinator Lapangan \u2014 Penarikan Kabel Mitratel",
            "company": "PT Telkom Akses",
            "desc": "Berperan dalam pengawasan dan koordinasi pekerjaan penarikan kabel fiber optic untuk mendukung pembangunan infrastruktur jaringan milik Mitratel, mencakup jalur bawah tanah dan udara.",
            "bullets": [
                "Mengawasi pelaksanaan penarikan kabel fiber optic (underground & aerial) sesuai standar teknis dan keselamatan kerja",
                "Mengkoordinasikan tim lapangan dan vendor dalam proses deployment jaringan agar berjalan sesuai timeline proyek",
                "Memastikan kualitas instalasi kabel (routing, penempatan, dan kerapihan) sesuai spesifikasi yang ditetapkan",
                "Melakukan monitoring progres pekerjaan serta memastikan penyelesaian sesuai target",
                "Mengidentifikasi kendala di lapangan dan melakukan eskalasi untuk percepatan penyelesaian",
                "Berkoordinasi dengan pihak terkait untuk memastikan kelancaran implementasi jaringan",
            ],
        },
        {
            "period": "Apr 2025 \u2014 Jun 2025",
            "role": "Project Koordinator Lapangan \u2014 Penarikan Kabel UMT",
            "company": "PT Telkom Akses",
            "desc": "Berperan dalam pengawasan dan koordinasi pekerjaan penarikan kabel fiber optic untuk mendukung pembangunan infrastruktur jaringan milik UMT, mencakup jalur bawah tanah dan udara.",
            "bullets": [
                "Mengawasi pelaksanaan penarikan kabel fiber optic (underground & aerial) sesuai standar teknis dan keselamatan kerja",
                "Mengkoordinasikan tim lapangan dan vendor dalam proses deployment jaringan agar berjalan sesuai timeline proyek",
                "Memastikan kualitas instalasi kabel (routing, penempatan, dan kerapihan) sesuai spesifikasi yang ditetapkan",
                "Melakukan monitoring progres pekerjaan serta memastikan penyelesaian sesuai target",
                "Mengidentifikasi kendala di lapangan dan melakukan eskalasi untuk percepatan penyelesaian",
                "Berkoordinasi dengan pihak terkait untuk memastikan kelancaran implementasi jaringan",
            ],
        },
        {
            "period": "Feb 2025 \u2014 Mar 2025",
            "role": "Project Koordinator Lapangan \u2014 Penarikan Kabel MyRepublic",
            "company": "PT Telkom Akses",
            "desc": "Berperan dalam pengawasan dan koordinasi pekerjaan penarikan kabel fiber optic untuk mendukung pembangunan infrastruktur jaringan milik MyRepublic, mencakup jalur bawah tanah dan udara.",
            "bullets": [
                "Mengawasi pelaksanaan penarikan kabel fiber optic (underground & aerial) sesuai standar teknis dan keselamatan kerja",
                "Mengkoordinasikan tim lapangan dan vendor dalam proses deployment jaringan agar berjalan sesuai timeline proyek",
                "Memastikan kualitas instalasi kabel (routing, penempatan, dan kerapihan) sesuai spesifikasi yang ditetapkan",
                "Melakukan monitoring progres pekerjaan serta memastikan penyelesaian sesuai target",
                "Mengidentifikasi kendala di lapangan dan melakukan eskalasi untuk percepatan penyelesaian",
                "Berkoordinasi dengan pihak terkait untuk memastikan kelancaran implementasi jaringan",
            ],
        },
        {
            "period": "Mei 2020 \u2014 Jan 2025",
            "role": "Team Leader Digitalisasi SPBU Pertamina (Jakarta Pusat)",
            "company": "PT Telkom Akses",
            "desc": "Berperan dalam pengawalan implementasi digitalisasi operasional SPBU dengan fokus pada integrasi sistem transaksi, perangkat IoT, dan infrastruktur jaringan untuk mendukung efisiensi operasional dan akurasi data.",
            "bullets": [
                "Mengawal proses end-to-end digitalisasi SPBU, memastikan integrasi antara sistem transaksi, monitoring bahan bakar, dan infrastruktur jaringan berjalan optimal",
                "Melakukan instalasi, konfigurasi, dan pengujian perangkat seperti POS (Point of Sale), mesin EDC, printer struk, serta sistem pembayaran non-tunai",
                "Mengintegrasikan perangkat monitoring BBM seperti ATG (Automatic Tank Gauge), fuel sensor, flow meter, dan leak detection system untuk mendukung kontrol operasional dan keamanan",
                "Melakukan setup dan konfigurasi perangkat jaringan (router, switch, access point) untuk memastikan konektivitas antar sistem berjalan stabil",
                "Melakukan troubleshooting perangkat dan jaringan guna memastikan operasional SPBU berjalan tanpa gangguan",
                "Berkoordinasi dengan tim operasional, vendor, dan stakeholder untuk memastikan implementasi sesuai standar dan timeline proyek",
                "Melakukan monitoring dan validasi data hasil digitalisasi untuk memastikan akurasi dan kesiapan sistem dalam operasional harian",
            ],
        },
        {
            "period": "Mei 2013 \u2014 Apr 2020",
            "role": "Teknisi CCAN (Corporate Customer Access Network)",
            "company": "PT Telkom Akses",
            "bullets": [
                "Melakukan pengawalan order pasangan baru semua produk konektifiti Telkom (Astinet, VPNIP, METRO-E)",
                "Melakukan pengawalan order pasangan baru Wifi.id",
                "Melakukan instalasi layanan Telkom dilokasi (pasang modem, switch, access point dll)",
                "Melakukan konfigurasi di GPON, Baik GPON Zte, Huawei dan Fiberhome",
            ],
        },
        {
            "period": "2010 \u2014 2012",
            "role": "Operator Produksi",
            "company": "PT. Gaya Motor",
            "bullets": [
                "Melakukan welding spot untuk merakit body mobil",
            ],
        },
        {
            "period": "2007 \u2014 2009",
            "role": "Operator Produksi",
            "company": "PT Inti Ganda Perdana",
            "bullets": [
                "Melakukan suplay matrial pipa dan cutting untuk pembuatan chasis mobil",
                "Melakukan perakitan chasis mobil Propeller shaf",
                "Mengelas chassis mobil",
                "Mengoperasikan mesin CNC",
            ],
        },
    ]

    for exp in experiences:
        p_role = doc.add_paragraph()
        set_paragraph_spacing(p_role, before=8, after=0)
        run_role = p_role.add_run(exp["role"])
        run_role.bold = True
        run_role.font.size = Pt(11)
        run_role.font.name = "Calibri"
        run_role.font.color.rgb = DARK

        run_sep = p_role.add_run("    |    ")
        run_sep.font.size = Pt(10)
        run_sep.font.color.rgb = GRAY
        run_sep.font.name = "Calibri"

        run_period = p_role.add_run(exp["period"])
        run_period.font.size = Pt(10)
        run_period.font.color.rgb = ACCENT
        run_period.font.name = "Calibri"
        run_period.bold = True

        p_comp = doc.add_paragraph()
        set_paragraph_spacing(p_comp, before=0, after=2)
        run_comp = p_comp.add_run(exp["company"])
        run_comp.font.size = Pt(10)
        run_comp.font.name = "Calibri"
        run_comp.font.color.rgb = GRAY
        run_comp.italic = True

        if "desc" in exp:
            p_desc = doc.add_paragraph()
            set_paragraph_spacing(p_desc, before=2, after=2, line=14)
            run_desc = p_desc.add_run(exp["desc"])
            run_desc.font.size = Pt(9.5)
            run_desc.font.name = "Calibri"
            run_desc.font.color.rgb = GRAY

        for bullet in exp["bullets"]:
            add_bullet(doc, bullet)


def build_projects(doc):
    add_section_title(doc, "Pengalaman Proyek")

    projects = [
        {
            "name": "Proyek Integrasi IoT SPPG",
            "period": "Feb 2026 \u2014 Sekarang",
            "desc": "Pelaksanaan kegiatan proyek integrasi perangkat IoT pada sistem SPPG, mulai dari tahap persiapan, instalasi, hingga integrasi ke command center.",
        },
        {
            "name": "Proyek Penarikan Kabel Telin",
            "period": "Okt 2025 \u2014 Jan 2026",
            "desc": "Melakukan pengawasan penarikan kabel bawah tanah dan kabel udara untuk jaringan di Telin.",
        },
        {
            "name": "Proyek Penarikan Kabel Mitratel",
            "period": "Jul 2025 \u2014 Sep 2025",
            "desc": "Melakukan pengawasan penarikan kabel bawah tanah dan kabel udara untuk jaringan di Mitratel.",
        },
        {
            "name": "Proyek Penarikan Kabel UMT",
            "period": "Apr 2025 \u2014 Jun 2025",
            "desc": "Melakukan pengawasan penarikan kabel bawah tanah dan kabel udara untuk jaringan di UMT.",
        },
        {
            "name": "Proyek Penarikan Kabel MyRepublic (MY REP)",
            "period": "Feb 2025 \u2014 Mar 2025",
            "desc": "Melakukan pengawasan penarikan kabel bawah tanah dan kabel udara untuk jaringan di MyRepublic (MY REP).",
        },
        {
            "name": "Proyek Digitalisasi SPBU Pertamina",
            "period": "Mei 2020 \u2014 Jan 2025",
            "desc": "Memimpin digitalisasi operasional SPBU Pertamina, fokus pada deployment EDC dan integrasi pembayaran non-tunai di wilayah Jakarta Pusat.",
        },
        {
            "name": "Proyek Link ASIAN GAMES 2018 (Jakarta & Palembang)",
            "period": "Jul 2018 \u2014 Sep 2018",
            "desc": "Berhasil melakukan delivery dan instalasi order ASTINET, METRO-Ethernet & IPPABX di semua venue pertandingan Kemayoran Jakarta Pusat.",
        },
        {
            "name": "Proyek Link ASIAN PARA GAMES 2018 (Jakarta & Palembang)",
            "period": "Okt 2018",
            "desc": "Berhasil melakukan delivery dan instalasi order ASTINET, METRO-Ethernet & IPPABX di semua venue pertandingan Kemayoran Jakarta Pusat.",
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


def build_skills(doc):
    add_section_title(doc, "Keahlian Teknis")

    skills = [
        ("GPON Installation (FiberHome, ZTE, Huawei)",
         "Berpengalaman dalam instalasi dan konfigurasi dasar jaringan GPON, termasuk aktivasi perangkat, pengecekan konektivitas, serta troubleshooting untuk memastikan layanan berjalan dengan baik."),
        ("Home Network & Router Management",
         "Mampu melakukan konfigurasi dan pemeliharaan router rumahan untuk memastikan jaringan yang stabil, aman, dan optimal, termasuk troubleshooting konektivitas serta pengelolaan pengaturan jaringan dasar."),
        ("Service Installation Reporting (IndiHome & Enterprise DATIN)",
         "Mengelola reporting progres instalasi layanan baru, melakukan tracking status order, serta memastikan akurasi data dan koordinasi lintas tim untuk mendukung pencapaian SLA."),
        ("IoT Device Integration (EDC & CCTV)",
         "Berpengalaman dalam instalasi, konfigurasi, dan integrasi perangkat IoT seperti EDC dan CCTV, termasuk pengujian konektivitas serta troubleshooting untuk memastikan operasional berjalan optimal."),
        ("Project Coordination",
         "Mengoordinasikan aktivitas proyek lintas tim, memonitor progres dan timeline, serta memastikan delivery proyek berjalan sesuai target dan kebutuhan stakeholder."),
        ("Team Leadership",
         "Mampu memimpin dan mengoordinasikan tim dalam pelaksanaan operasional dan proyek, memastikan pekerjaan berjalan efektif, terarah, dan sesuai target."),
        ("Documentation & Reporting",
         "Menyusun dan mengelola dokumentasi serta laporan operasional untuk mendukung monitoring kinerja, akurasi data, dan pengambilan keputusan."),
    ]

    for title, desc in skills:
        p = doc.add_paragraph()
        set_paragraph_spacing(p, before=6, after=2)
        run_title = p.add_run(f"{title}")
        run_title.bold = True
        run_title.font.size = Pt(10)
        run_title.font.name = "Calibri"
        run_title.font.color.rgb = DARK

        p_desc = doc.add_paragraph()
        set_paragraph_spacing(p_desc, before=0, after=4)
        run_desc = p_desc.add_run(desc)
        run_desc.font.size = Pt(9.5)
        run_desc.font.name = "Calibri"
        run_desc.font.color.rgb = GRAY


def build_education(doc):
    add_section_title(doc, "Pendidikan")

    # Universitas Terbuka
    p_degree_ut = doc.add_paragraph()
    set_paragraph_spacing(p_degree_ut, before=6, after=0)
    run = p_degree_ut.add_run("S1 — Ilmu Komunikasi")
    run.bold = True
    run.font.size = Pt(11)
    run.font.name = "Calibri"
    run.font.color.rgb = DARK

    p_school_ut = doc.add_paragraph()
    set_paragraph_spacing(p_school_ut, before=0, after=6)
    run = p_school_ut.add_run("Universitas Terbuka (UT)")
    run.font.size = Pt(10)
    run.font.name = "Calibri"
    run.font.color.rgb = GRAY
    run.italic = True

    run_sep = p_school_ut.add_run("    |    ")
    run_sep.font.size = Pt(9)
    run_sep.font.color.rgb = GRAY

    run_year = p_school_ut.add_run("2024 — Sekarang (Sedang Berkuliah)")
    run_year.font.size = Pt(10)
    run_year.font.name = "Calibri"
    run_year.font.color.rgb = ACCENT
    run_year.bold = True

    # SMK PGRI 11
    p_degree = doc.add_paragraph()
    set_paragraph_spacing(p_degree, before=6, after=0)
    run = p_degree.add_run("Teknik Mesin")
    run.bold = True
    run.font.size = Pt(11)
    run.font.name = "Calibri"
    run.font.color.rgb = DARK

    p_school = doc.add_paragraph()
    set_paragraph_spacing(p_school, before=0, after=0)
    run = p_school.add_run("SMK PGRI 11 Jakarta")
    run.font.size = Pt(10)
    run.font.name = "Calibri"
    run.font.color.rgb = GRAY
    run.italic = True

    run_sep = p_school.add_run("    |    ")
    run_sep.font.size = Pt(9)
    run_sep.font.color.rgb = GRAY

    run_year = p_school.add_run("Tahun Lulus: Juni 2007")
    run_year.font.size = Pt(10)
    run_year.font.name = "Calibri"
    run_year.font.color.rgb = ACCENT
    run_year.bold = True


def main():
    doc = Document()

    # Page margins
    for section in doc.sections:
        section.top_margin = Cm(1.5)
        section.bottom_margin = Cm(1.5)
        section.left_margin = Cm(2)
        section.right_margin = Cm(2)

    # Default font
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10)
    style.font.color.rgb = DARK
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.space_after = Pt(0)

    # Build sections
    build_header(doc)
    build_personal_data(doc)
    build_about(doc)
    build_experience(doc)
    build_projects(doc)
    build_skills(doc)
    build_education(doc)

    # Save
    doc.save(OUTPUT_PATH)
    print(f"[OK] CV Bahasa Indonesia berhasil dibuat: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
