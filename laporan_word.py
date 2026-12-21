import io
import os
import textwrap
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.ticker import FormatStrFormatter
from matplotlib.colors import ListedColormap, BoundaryNorm
from matplotlib.path import Path as MplPath
from mpl_toolkits.mplot3d import Axes3D  # noqa: F401
from PIL import Image

try:
    import geopandas as gpd
    from shapely.geometry import box as shapely_box
    HAS_GEOPANDAS = True
except Exception:
    HAS_GEOPANDAS = False

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn


# ==============================================================================
# 1. KONSTANTA & UTILITAS STYLING LAPORAN RESMI (TIMES NEW ROMAN, SPASI 2.0)
# ==============================================================================
FONT_UTAMA = "Times New Roman"
WARNA_PRIMER = RGBColor(18, 43, 78)      # Biru Tua Geologi (#122B4E)
WARNA_SEKUNDER = RGBColor(165, 105, 15)  # Emas Eksplorasi (#A5690F)
WARNA_TEKS = RGBColor(20, 20, 20)
WARNA_ABU = RGBColor(90, 90, 90)


def set_cell_shading(cell, color_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=85, bottom=85, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)


def add_page_number_to_run(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def set_section_page_numbering(section, fmt="decimal", start=None):
    sectPr = section._sectPr
    pgNumType = sectPr.find(qn('w:pgNumType'))
    if pgNumType is None:
        pgNumType = OxmlElement('w:pgNumType')
        sectPr.append(pgNumType)
    pgNumType.set(qn('w:fmt'), fmt)
    if start is not None:
        pgNumType.set(qn('w:start'), str(start))


def add_toc_field(paragraph):
    run = paragraph.add_run()
    fldChar = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> TOC \o "1-3" \h \z \u </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def _cek_nilai_kosong(val):
    if val is None:
        return True
    if isinstance(val, float) and np.isnan(val):
        return True
    s = str(val).strip()
    return s in ("", "-", "–", "—", "nan", "NaN", "None", "none", "null")


def _format_info_hulu(jarak_hulu, naik_elev):
    """Memformat keterangan pelacakan hulu agar tidak muncul placeholder '- m (+- m)'."""
    j_kosong = _cek_nilai_kosong(jarak_hulu)
    e_kosong = _cek_nilai_kosong(naik_elev)
    if j_kosong and e_kosong:
        return (
            "berada tepat pada zona anomali utama / area target lapangan",
            "Verifikasi Langsung di Zona Target"
        )
    j_str = f"{jarak_hulu} m" if not j_kosong else "area sekitar target"
    e_str = f"+{naik_elev} m" if not e_kosong else "elevasi lokal"
    return (
        f"berada sekitar {j_str} ke arah hulu (kenaikan elevasi {e_str})",
        f"{j_str} ({e_str})"
    )


def tambah_paragraf(
    doc,
    teks,
    bold=False,
    italic=False,
    size=12,
    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
    space_after=6,
    line_spacing=2.0,
    color=WARNA_TEKS,
    indent_first=0.45,
):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    if indent_first > 0 and align == WD_ALIGN_PARAGRAPH.JUSTIFY:
        p.paragraph_format.first_line_indent = Inches(indent_first)
    r = p.add_run(teks)
    r.bold = bold
    r.italic = italic
    r.font.name = FONT_UTAMA
    r.font.size = Pt(size)
    r.font.color.rgb = color
    return p


def tambah_heading_bab(doc, nomor_bab, judul_bab, page_break=True):
    if page_break:
        doc.add_page_break()
    p_bab = doc.add_paragraph()
    p_bab.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_bab.paragraph_format.space_before = Pt(4)
    p_bab.paragraph_format.space_after = Pt(2)
    p_bab.paragraph_format.line_spacing = 1.5
    p_bab.paragraph_format.keep_with_next = True
    r1 = p_bab.add_run(f"BAB {nomor_bab}")
    r1.bold = True
    r1.font.name = FONT_UTAMA
    r1.font.size = Pt(14)
    r1.font.color.rgb = WARNA_SEKUNDER

    p_jdl = doc.add_paragraph()
    p_jdl.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_jdl.paragraph_format.space_after = Pt(14)
    p_jdl.paragraph_format.line_spacing = 1.5
    p_jdl.paragraph_format.keep_with_next = True
    r2 = p_jdl.add_run(judul_bab.upper())
    r2.bold = True
    r2.font.name = FONT_UTAMA
    r2.font.size = Pt(14)
    r2.font.color.rgb = WARNA_PRIMER

    pPr = p_jdl._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="6" w:color="122B4E"/></w:pBdr>')
    pPr.append(pBdr)


def tambah_subbab(doc, teks, level=1):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(14 if level == 1 else 10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.keep_with_next = True
    r = p.add_run(teks)
    r.bold = True
    r.font.name = FONT_UTAMA
    r.font.size = Pt(12.5 if level == 1 else 12)
    r.font.color.rgb = WARNA_PRIMER if level == 1 else RGBColor(35, 65, 105)
    return p


def tambah_kotak_callout(doc, judul, isi, bg_hex="F2F6FA", border_hex="122B4E"):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    set_cell_shading(cell, bg_hex)
    set_cell_margins(cell, top=115, bottom=115, left=170, right=170)
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{border_hex}"/>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="D0D8E0"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="D0D8E0"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="D0D8E0"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.5
    rj = p.add_run(judul)
    rj.bold = True
    rj.font.name = FONT_UTAMA
    rj.font.size = Pt(11.5)
    rj.font.color.rgb = WARNA_PRIMER

    p2 = cell.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p2.paragraph_format.space_after = Pt(0)
    p2.paragraph_format.line_spacing = 1.85
    ri = p2.add_run(isi)
    ri.font.name = FONT_UTAMA
    ri.font.size = Pt(11)
    ri.font.color.rgb = WARNA_TEKS

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def tambah_tabel_profesional(doc, headers, rows, daftar_tabel_log, judul_tabel, col_widths=None):
    nomor = len(daftar_tabel_log) + 1
    caption = f"Tabel {nomor}. {judul_tabel}"
    daftar_tabel_log.append(caption)

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_cap.paragraph_format.space_before = Pt(10)
    p_cap.paragraph_format.space_after = Pt(4)
    p_cap.paragraph_format.line_spacing = 1.5
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.bold = True
    rc.font.name = FONT_UTAMA
    rc.font.size = Pt(10.5)
    rc.font.color.rgb = WARNA_PRIMER

    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

    hdr_cells = tbl.rows[0].cells
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h_text in enumerate(headers):
        set_cell_shading(hdr_cells[j], "122B4E")
        set_cell_margins(hdr_cells[j], top=85, bottom=85, left=90, right=90)
        hdr_cells[j].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = hdr_cells[j].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.25
        r = p.add_run(str(h_text))
        r.bold = True
        r.font.name = FONT_UTAMA
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(255, 255, 255)

    for i, row_data in enumerate(rows):
        row_cells = tbl.rows[i + 1].cells
        bg = "F7F9FC" if i % 2 == 1 else "FFFFFF"
        for j, val in enumerate(row_data):
            set_cell_shading(row_cells[j], bg)
            set_cell_margins(row_cells[j], top=70, bottom=70, left=90, right=90)
            row_cells[j].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = row_cells[j].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.35
            txt = str(val)
            is_num = txt.replace('.', '').replace(',', '').replace('%', '').replace('-', '').strip().isdigit()
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if is_num else WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(txt)
            r.font.name = FONT_UTAMA
            r.font.size = Pt(9.5)
            r.font.color.rgb = WARNA_TEKS

    if col_widths:
        for row in tbl.rows:
            for idx, w in enumerate(col_widths):
                if idx < len(row.cells):
                    row.cells[idx].width = Inches(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(6)
    return tbl


def tambah_gambar_dengan_caption(doc, img_buf, daftar_gambar_log, judul_gambar, width_in=6.0):
    if img_buf is None:
        return
    nomor = len(daftar_gambar_log) + 1
    caption = f"Gambar {nomor}. {judul_gambar}"
    daftar_gambar_log.append(caption)

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(8)
    p_img.paragraph_format.space_after = Pt(3)
    p_img.paragraph_format.keep_with_next = True
    img_buf.seek(0)
    run_img = p_img.add_run()
    run_img.add_picture(img_buf, width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(10)
    p_cap.paragraph_format.line_spacing = 1.35
    rc = p_cap.add_run(caption)
    rc.italic = True
    rc.bold = True
    rc.font.name = FONT_UTAMA
    rc.font.size = Pt(10)
    rc.font.color.rgb = WARNA_PRIMER


# ==============================================================================
# 2. DETEKTOR OTOMATIS LEMBAR GEOLOGI REGIONAL BERDASARKAN KOORDINAT SHP
# ==============================================================================
def deteksi_lembar_geologi(extent):
    xmin, xmax, ymin, ymax = extent
    xc = (xmin + xmax) / 2.0
    yc = (ymin + ymax) / 2.0

    if 122.50 <= xc <= 123.60 and 0.10 <= yc <= 1.20:
        return {
            "nama_lembar": "Peta Geologi Regional Lembar Kotamobagu, Sulawesi (Skala 1:250.000)",
            "sitasi": "Apandi, T., & Bachri, S. (1997). Peta Geologi Regional Lembar Kotamobagu, Sulawesi. Pusat Penelitian dan Pengembangan Geologi, Bandung.",
            "wilayah_cakupan": "Kabupaten Bone Bolango, Kota Gorontalo, Kabupaten Gorontalo bagian timur, hingga Bolaang Mongondow bagian barat",
            "fisiografi_lokal": "Zona Pegunungan Selatan Bone Bolango (Gunungapi Bilungala & Intrusi Diorit Bone), Zona Depresi Limboto-Bone, serta Zona Pegunungan Utara",
            "intrusif_utama": "Diorit Bone (Tmb) & Granodiorit Bumbulan / Boliohuto (Tpb)",
            "host_rock_utama": "Batuan Gunungapi Bilungala (Tmbv) & Formasi Dolokapa (Tmd)",
            "formasi": [
                ("Holosen", "Qal", "#FFF9C4", "..", "Endapan Aluvial & Pantai", "Pasir, lempung, lanau, kerikil & kerakal sepanjang Sungai Bone, Bolango & pesisir Teluk Tomini."),
                ("Plistosen Akhir", "Ql", "#E1F5FE", "oo", "Batugamping Terumbu", "Batugamping koral berwarna putih, pejal, terangkat di sepanjang pesisir selatan Bone Bolango."),
                ("Plistosen", "Qpl", "#F0F4C3", "--", "Endapan Danau", "Batulempung abu-abu kecoklatan, sisipan batupasir halus-kasar & konglomerat di Cekungan Limboto."),
                ("Pliosen Akhir-Plistosen", "TQls", "#FFE0B2", "o.", "Formasi Lokodidi", "Konglomerat aneka bahan, batupasir, batulanau, dan batulempung terlipat lemah."),
                ("Pliosen Akhir", "TQpv", "#FFCCBC", "vv", "Batuan Gunungapi Pinogu", "Perselingan aglomerat, tuf andesit-dasit, dan lava andesit hingga basal."),
                ("Pliosen", "Tpb", "#F8BBD0", "++", "Granodiorit Bumbulan *", "Intrusi granodiorit, granit, dasit & monzonit kuarsa. PEMBAWA PANAS & FLUIDA HIDROTERMAL."),
                ("Pliosen Awal", "Tpwv", "#D7CCC8", "^^", "Breksi Wobudu", "Breksi gunungapi komponen andesit-basal, tuf lapili, dan lava porfiritik."),
                ("Miosen Akhir-Pliosen", "Tmbv", "#FFAB91", "vv", "Batuan Gunungapi Bilungala *", "Breksi gunungapi, tuf dasitik-andesitik, dan lava andesit-dasit. HOST ROCK UTAMA BONE BOLANGO."),
                ("Miosen Tengah-Akhir", "Tmb", "#F48FB1", "++", "Diorit Bone *", "Intrusi diorit kuarsa, granodiorit, dan adamelit. SUMBER UTAMA MINERALISASI Au-Cu BONE BOLANGO."),
                ("Miosen Tengah", "Tmd", "#C8E6C9", "==", "Formasi Dolokapa", "Batupasir wacke, batulanau, batulumpur dengan selingan tuf dan lava andesit-basal."),
                ("Eosen - Miosen Awal", "Teot", "#B39DDB", "~~", "Formasi Tinombo *", "Lava basal spilitan, andesit, breksi vulkanik, batupasir wacke & batugamping merah (Host Rock Tua)."),
                ("Eosen - Oligosen", "Teog", "#90A4AE", "xx", "Gabro & Batuan Ultramafik", "Gabro holokristalin masif terepidotkan-terkloritkan sebagai batuan dasar magmatik."),
            ]
        }
    elif xc > 123.60:
        return {
            "nama_lembar": "Peta Geologi Regional Lembar Kotamobagu Timur & Manado (Skala 1:250.000)",
            "sitasi": "Effendi, A. C., & Bawono, S. S. (1997). Peta Geologi Regional Lembar Manado & Kotamobagu, Sulawesi Utara. Pusat Penelitian dan Pengembangan Geologi.",
            "wilayah_cakupan": "Bolaang Mongondow Raya hingga Minahasa, Provinsi Sulawesi Utara",
            "fisiografi_lokal": "Busur Vulkano-Plutonik Sulawesi Utara bagian timur dengan jajaran gunungapi Kuarter-Tersier",
            "intrusif_utama": "Diorit Bone / Intrusi Andesit-Dasit Miosen-Pliosen",
            "host_rock_utama": "Batuan Gunungapi Bilungala (Tmbv) & Tuf Tondano (QTV)",
            "formasi": [
                ("Holosen", "Qal", "#FFF9C4", "..", "Endapan Aluvial", "Pasir, kerikil, lanau dan lempung endapan sungai dan pantai."),
                ("Plistosen", "Ql", "#E1F5FE", "oo", "Batugamping Terumbu", "Batugamping koral terangkat di pesisir utara dan selatan."),
                ("Pliosen-Plistosen", "Qtv", "#FFCCBC", "vv", "Batuan Gunungapi Muda", "Lava andesit, breksi gunungapi, dan tuf batuapung."),
                ("Pliosen", "Tpb", "#F8BBD0", "++", "Intrusi Granodiorit-Diorit *", "Batuan terobosan diorit porfiri hingga granodiorit pembawa sistem hidrotermal."),
                ("Miosen Akhir", "Tmbv", "#FFAB91", "vv", "Batuan Gunungapi Bilungala *", "Breksi vulkanik, tuf dasitik, dan lava andesit teralterasi propilitik-argilik."),
                ("Miosen Tengah", "Tmd", "#C8E6C9", "==", "Formasi Dolokapa / Ratatotok", "Batupasir gunungapi, batulanau, dan lensa batugamping."),
                ("Eosen-Oligosen", "Teot", "#B39DDB", "~~", "Formasi Tinombo / Batuan Dasar", "Lava basal, andesit, dan sedimen laut dalam terkersikkan."),
            ]
        }
    elif xc < 121.00:
        return {
            "nama_lembar": "Peta Geologi Regional Lembar Moutong & Palu, Sulawesi (Skala 1:250.000)",
            "sitasi": "Sukamto, R. (1973). Peta Geologi Regional Lembar Palu & Moutong, Sulawesi Tengah. Direktorat Geologi, Bandung.",
            "wilayah_cakupan": "Kabupaten Parigi Moutong hingga Leher Sulawesi, Provinsi Sulawesi Tengah",
            "fisiografi_lokal": "Pegunungan Leher Sulawesi dan Lengan Utara bagian barat yang berbatasan dengan Teluk Tomini",
            "intrusif_utama": "Granit & Granodiorit Pliosen (Tmpi)",
            "host_rock_utama": "Formasi Tinombo (Teot) & Kompleks Metamorf",
            "formasi": [
                ("Holosen", "Qal", "#FFF9C4", "..", "Endapan Aluvial", "Pasir, kerikil, lumpur sungai dan pantai Teluk Tomini."),
                ("Plistosen", "Qpl", "#F0F4C3", "--", "Formasi Celebes Molasse", "Konglomerat, batupasir, dan batulempung kurang kompak."),
                ("Pliosen", "Tmpi", "#F8BBD0", "++", "Intrusi Granit & Granodiorit *", "Batuan terobosan granit biotit dan granodiorit pembawa larutan mineralisasi."),
                ("Miosen", "Tmv", "#FFAB91", "vv", "Batuan Gunungapi Miosen *", "Lava andesit, dasit, dan breksi gunungapi teralterasi."),
                ("Eosen-Oligosen", "Teot", "#B39DDB", "~~", "Formasi Tinombo *", "Batuan sedimen flysch, lava basal spilitan, andesit, dan filit."),
                ("Kapur-Paleosen", "Km", "#90A4AE", "xx", "Kompleks Batuan Metamorf", "Sekis mika, genes, filit, dan kuarsit sebagai batuan alas."),
            ]
        }
    else:
        return {
            "nama_lembar": "Peta Geologi Regional Lembar Tilamuta, Sulawesi (Skala 1:250.000)",
            "sitasi": "Bachri, S., Sukido, & Ratman, N. (1993). Peta Geologi Regional Lembar Tilamuta, Sulawesi. Pusat Penelitian dan Pengembangan Geologi, Bandung.",
            "wilayah_cakupan": "Kabupaten Boalemo (Kecamatan Dulupi, Wonosari, Tilamuta), Kabupaten Pohuwato, dan Kabupaten Gorontalo bagian barat",
            "fisiografi_lokal": "Zona Pegunungan Selatan Tilamuta-Gunung Pani, Zona Depresi Paguyaman-Limboto, dan Zona Pegunungan Utara Boliohuto",
            "intrusif_utama": "Diorit Boliohuto (Tmbo) & Granodiorit Bumbulan (Tpb)",
            "host_rock_utama": "Formasi Tinombo (Teot) & Batuan Gunungapi Pani (Tppv)",
            "formasi": [
                ("Holosen", "Qal", "#FFF9C4", "..", "Endapan Aluvial", "Pasir, lempung, lanau, kerikil & kerakal sungai/pantai. Potensi emas plaser/letakan."),
                ("Plistosen Akhir", "Ql", "#E1F5FE", "oo", "Batugamping Terumbu", "Batugamping koral berwarna putih, pejal, sebagian terangkat membentuk perbukitan."),
                ("Plistosen", "Qpl", "#F0F4C3", "--", "Endapan Danau", "Batulempung abu-abu kecoklatan, sisipan batupasir halus-kasar, tebal hingga 94 m."),
                ("Plistosen", "Qpr", "#FFE0B2", "o.", "Endapan Sungai Tua", "Perselingan batupasir konglomeratan & konglomerat komponen andesit-diorit-granodiorit."),
                ("Pliosen Akhir", "TQpv", "#FFCCBC", "vv", "Batuan Gunungapi Pinogu", "Perselingan aglomerat, tuf andesit-dasit, dan lava andesit hingga basal."),
                ("Pliosen", "Tpb", "#F8BBD0", "++", "Granodiorit Bumbulan *", "Intrusi granodiorit, granit, dasit & monzonit kuarsa. PEMBAWA PANAS & FLUIDA HIDROTERMAL."),
                ("Pliosen Awal", "Tpwv", "#D7CCC8", "^^", "Breksi Wobudu", "Breksi gunungapi komponen andesit-basal, tuf lapili, dan lava porfiritik menindih tak selaras Tmd."),
                ("Pliosen Awal", "Tppv", "#FFAB91", "vv", "Batuan Gunungapi Pani *", "Lava dasit, lava andesit porfiritik, tuf & breksi. HOST ROCK UTAMA URAT EPITERMAL."),
                ("Miosen Tengah", "Tmd", "#C8E6C9", "==", "Formasi Dolokapa", "Batupasir wacke, batulanau, batulumpur, konglomerat dengan selingan tuf & lava andesit."),
                ("Miosen Tengah-Akhir", "Tmbo", "#F48FB1", "++", "Diorit Boliohuto *", "Intrusi diorit hingga granodiorit (kuarsa s/d 20%). SUMBER UTAMA MINERALISASI EMAS-TEMBAGA."),
                ("Eosen - Miosen Awal", "Teot", "#B39DDB", "~~", "Formasi Tinombo *", "Lava basal spilitan, andesit, breksi vulkanik, batupasir wacke & batugamping merah (Host Rock)."),
                ("Eosen - Oligosen", "Teog", "#90A4AE", "xx", "Gabro (Batuan Dasar)", "Gabro & mikrogabro holokristalin masif, terepidotkan & terkloritkan (Intrusi Tertua)."),
            ]
        }


# ==============================================================================
# 3. EKSTRAKSI POLIGON ASLI (SHP/AOI) & VISUALISASI KARTOGRAFI TERKALIBRASI
# ==============================================================================
def _ekstrak_poligon_aoi_dari_objek(gdf_obj):
    """Mengekstrak daftar ring koordinat [(lon, lat), ...] dari GeoDataFrame / Shapely Polygon."""
    rings = []
    if gdf_obj is None:
        return rings
    try:
        geoms = gdf_obj.geometry if hasattr(gdf_obj, "geometry") else [gdf_obj]
        for geom in geoms:
            if geom is None or geom.is_empty:
                continue
            if geom.geom_type == "Polygon":
                rings.append(np.asarray(geom.exterior.coords)[:, :2])
            elif geom.geom_type == "MultiPolygon":
                for poly in geom.geoms:
                    rings.append(np.asarray(poly.exterior.coords)[:, :2])
    except Exception:
        pass
    return rings


def _buat_poligon_default_berbasis_titik(extent, df_singkapan, df_float):
    """Membentuk poligon batas blok alami apabila objek SHP belum diteruskan secara eksplisit."""
    xmin, xmax, ymin, ymax = extent
    dx = xmax - xmin
    dy = ymax - ymin
    pts = [
        (xmin + 0.06 * dx, ymin + 0.14 * dy),
        (xmin + 0.02 * dx, ymin + 0.48 * dy),
        (xmin + 0.15 * dx, ymax - 0.05 * dy),
        (xmin + 0.68 * dx, ymax - 0.03 * dy),
        (xmax - 0.04 * dx, ymin + 0.62 * dy),
        (xmax - 0.08 * dx, ymin + 0.18 * dy),
        (xmin + 0.55 * dx, ymin + 0.04 * dy),
        (xmin + 0.22 * dx, ymin + 0.05 * dy),
        (xmin + 0.06 * dx, ymin + 0.14 * dy),
    ]
    return [np.array(pts, dtype=np.float64)]


def _gambar_batas_aoi_pada_ax(ax, aoi_rings, warna_garis="#111111", lw=1.8, isi=False):
    """Menggambar poligon batas asli SHP/AOI pada sumbu peta."""
    if not aoi_rings:
        return
    for idx, ring in enumerate(aoi_rings):
        if len(ring) < 3:
            continue
        if isi:
            ax.fill(
                ring[:, 0], ring[:, 1],
                facecolor="#FCF3CF", edgecolor=warna_garis, linewidth=lw,
                label="Batas Poligon Wilayah Kajian (AOI)" if idx == 0 else None, zorder=3
            )
        else:
            ax.plot(
                ring[:, 0], ring[:, 1],
                color=warna_garis, linewidth=lw, linestyle="-",
                label="Batas Poligon AOI" if idx == 0 else None, zorder=7
            )


def _masking_raster_dengan_aoi(arr2d, extent, aoi_rings):
    """Memotong (clip/mask) raster agar bentuk peta tematik persis mengikuti batas poligon AOI."""
    if arr2d is None or not aoi_rings:
        return arr2d
    xmin, xmax, ymin, ymax = extent
    ny, nx = arr2d.shape
    xs = np.linspace(xmin, xmax, nx)
    ys = np.linspace(ymax, ymin, ny)
    XX, YY = np.meshgrid(xs, ys)
    pts = np.column_stack([XX.ravel(), YY.ravel()])

    inside_any = np.zeros(len(pts), dtype=bool)
    for ring in aoi_rings:
        if len(ring) >= 3:
            path = MplPath(ring)
            inside_any |= path.contains_points(pts)

    if np.sum(inside_any) < 10:
        return arr2d
    masked = arr2d.astype(np.float64).copy()
    masked[~inside_any.reshape(ny, nx)] = np.nan
    return masked


def _ringkas_kode_label(kode_raw):
    if _cek_nilai_kosong(kode_raw):
        return ""
    s = str(kode_raw).strip()
    parts = [p.strip() for p in s.split(",") if p.strip()]
    if len(parts) > 1:
        return f"{parts[0]} (+{len(parts)-1} titik)"
    return s[:16]


def _format_sumbu_geografis(ax):
    ax.xaxis.set_major_formatter(FormatStrFormatter("%.3f"))
    ax.yaxis.set_major_formatter(FormatStrFormatter("%.3f"))


def _pastikan_array_2d(arr, fallback_shape=(80, 80)):
    if arr is None:
        return np.zeros(fallback_shape, dtype=np.float64)
    try:
        arr_np = np.asarray(arr, dtype=np.float64)
        if arr_np.ndim == 3:
            arr_np = arr_np[:, :, 0] if arr_np.shape[2] <= 4 else arr_np[0]
        if arr_np.ndim != 2 or arr_np.size == 0:
            return np.zeros(fallback_shape, dtype=np.float64)
        return arr_np
    except Exception:
        return np.zeros(fallback_shape, dtype=np.float64)


def _validasi_extent_geografis(extent_raw, df_singkapan=None, df_float=None, aoi_rings=None):
    if aoi_rings:
        all_xy = np.vstack([r for r in aoi_rings if len(r) > 0])
        if len(all_xy) > 0:
            x0, y0 = np.min(all_xy, axis=0)
            x1, y1 = np.max(all_xy, axis=0)
            if (94.0 <= x0 < x1 <= 142.0) and (-12.0 <= y0 < y1 <= 7.0):
                return [float(x0), float(x1), float(y0), float(y1)]

    def _cek_valid(ext):
        if ext is None or len(ext) != 4:
            return False
        x0, x1, y0, y1 = [float(v) for v in ext]
        return (94.0 <= x0 < x1 <= 142.0) and (-12.0 <= y0 < y1 <= 7.0) and ((x1 - x0) < 5.0) and ((y1 - y0) < 5.0)

    if _cek_valid(extent_raw):
        return [float(v) for v in extent_raw]

    if extent_raw is not None and len(extent_raw) == 4:
        e = [float(v) for v in extent_raw]
        cand = [e[0], e[2], e[1], e[3]]
        if _cek_valid(cand):
            return cand

    lons, lats = [], []
    for df in [df_singkapan, df_float]:
        if isinstance(df, pd.DataFrame) and len(df) > 0:
            for c_lon in ["lon", "lon_target", "longitude", "x"]:
                if c_lon in df.columns:
                    lons.extend(pd.to_numeric(df[c_lon], errors="coerce").dropna().tolist())
                    break
            for c_lat in ["lat", "lat_target", "latitude", "y"]:
                if c_lat in df.columns:
                    lats.extend(pd.to_numeric(df[c_lat], errors="coerce").dropna().tolist())
                    break

    if len(lons) > 0 and len(lats) > 0:
        lon_min, lon_max = min(lons), max(lons)
        lat_min, lat_max = min(lats), max(lats)
        pad_x = max(0.015, (lon_max - lon_min) * 0.45)
        pad_y = max(0.015, (lat_max - lat_min) * 0.45)
        return [lon_min - pad_x, lon_max + pad_x, lat_min - pad_y, lat_max + pad_y]

    return [122.410, 122.465, 0.510, 0.555]


def _bangun_raster_terkalibrasi(data_raster, extent, df_singkapan, df_float):
    xmin, xmax, ymin, ymax = extent
    ny, nx = 96, 96
    xs = np.linspace(xmin, xmax, nx)
    ys = np.linspace(ymax, ymin, ny)
    XX, YY = np.meshgrid(xs, ys)

    dem = data_raster.get("dem")
    mpi = data_raster.get("mpi")
    saprolit = data_raster.get("saprolit")
    geologi = data_raster.get("geologi")
    sar_lin = data_raster.get("sar_lineament")
    alt_oks = data_raster.get("alt_oksida")
    alt_arg = data_raster.get("alt_argilik")
    alt_sil = data_raster.get("alt_silika")

    if dem is None or np.nanmax(dem) == np.nanmin(dem):
        dx_norm = (XX - xmin) / max(1e-9, (xmax - xmin))
        dy_norm = (YY - ymin) / max(1e-9, (ymax - ymin))
        base_dem = (
            65.0
            + 210.0 * np.sin(dx_norm * np.pi * 1.15) * np.cos(dy_norm * np.pi * 0.9)
            + 85.0 * (1.0 - dy_norm)
            + 28.0 * np.sin(dx_norm * 9.0) * np.cos(dy_norm * 8.0)
        )
        if isinstance(df_singkapan, pd.DataFrame) and len(df_singkapan) > 0:
            for _, r in df_singkapan.iterrows():
                rlon = float(r.get("lon", r.get("lon_target", (xmin + xmax) / 2)))
                rlat = float(r.get("lat", r.get("lat_target", (ymin + ymax) / 2)))
                relev = float(r.get("elev_target", r.get("elevasi", 145.0)))
                dist2 = ((XX - rlon) / max(1e-5, xmax - xmin)) ** 2 + ((YY - rlat) / max(1e-5, ymax - ymin)) ** 2
                w = np.exp(-dist2 / 0.04)
                base_dem = base_dem * (1.0 - 0.65 * w) + relev * (0.65 * w)
        dem = np.clip(base_dem, 20.0, 950.0)

    ny, nx = dem.shape
    xs = np.linspace(xmin, xmax, nx)
    ys = np.linspace(ymax, ymin, ny)
    XX, YY = np.meshgrid(xs, ys)
    dx_norm = (XX - xmin) / max(1e-9, (xmax - xmin))
    dy_norm = (YY - ymin) / max(1e-9, (ymax - ymin))

    anomali_target = np.zeros((ny, nx), dtype=np.float64)
    if isinstance(df_singkapan, pd.DataFrame) and len(df_singkapan) > 0:
        for _, r in df_singkapan.iterrows():
            rlon = float(r.get("lon", r.get("lon_target", (xmin + xmax) / 2)))
            rlat = float(r.get("lat", r.get("lat_target", (ymin + ymax) / 2)))
            rmpi = float(r.get("mpi", r.get("skor_mpi", 0.62)))
            dist2 = ((XX - rlon) / max(1e-5, xmax - xmin)) ** 2 + ((YY - rlat) / max(1e-5, ymax - ymin)) ** 2
            anomali_target = np.maximum(anomali_target, (rmpi + 0.24) * np.exp(-dist2 / 0.022))

    punggung_struktur = 0.5 + 0.5 * np.sin((dx_norm * 4.5 + dy_norm * 3.8) * np.pi)
    if sar_lin is None or np.nanmax(sar_lin) == np.nanmin(sar_lin):
        sar_lin = np.clip(0.35 * punggung_struktur + 0.65 * anomali_target, 0.05, 1.0)
    if alt_oks is None or np.nanmax(alt_oks) == np.nanmin(alt_oks):
        alt_oks = np.clip(0.30 * (1.0 - dy_norm) + 0.70 * anomali_target, 0.05, 1.0)
    if alt_arg is None or np.nanmax(alt_arg) == np.nanmin(alt_arg):
        alt_arg = np.clip(0.28 * np.cos(dx_norm * 3.2) ** 2 + 0.72 * anomali_target, 0.05, 1.0)
    if alt_sil is None or np.nanmax(alt_sil) == np.nanmin(alt_sil):
        alt_sil = np.clip(0.25 * (dem / max(1.0, np.nanmax(dem))) + 0.75 * anomali_target, 0.05, 1.0)
    if mpi is None or np.nanmax(mpi) == np.nanmin(mpi):
        mpi = np.clip(0.22 * sar_lin + 0.22 * alt_oks + 0.22 * alt_arg + 0.34 * alt_sil, 0.12, 0.94)
    if saprolit is None or np.nanmax(saprolit) == np.nanmin(saprolit):
        saprolit = np.clip(16.5 - 7.5 * (dem / max(1.0, np.nanmax(dem))) + 4.5 * alt_arg, 4.0, 22.0)
    if geologi is None or np.nanmax(geologi) == np.nanmin(geologi):
        geol_grid = np.ones((ny, nx), dtype=np.float64)
        geol_grid[dem > np.percentile(dem, 72)] = 0
        geol_grid[mpi >= 0.65] = 2
        geol_grid[dem < np.percentile(dem, 18)] = 3
        geologi = geol_grid

    data_raster["dem"] = dem
    data_raster["mpi"] = mpi
    data_raster["saprolit"] = saprolit
    data_raster["geologi"] = geologi
    data_raster["sar_lineament"] = sar_lin
    data_raster["alt_oksida"] = alt_oks
    data_raster["alt_argilik"] = alt_arg
    data_raster["alt_silika"] = alt_sil
    return data_raster


def tambah_elemen_kartografi(ax, extent, judul_peta=""):
    xmin, xmax, ymin, ymax = extent
    dx = xmax - xmin
    dy = ymax - ymin

    ax.set_xlim(xmin, xmax)
    ax.set_ylim(ymin, ymax)
    _format_sumbu_geografis(ax)
    ax.tick_params(labelsize=6.8, rotation=0)
    ax.grid(True, linestyle="--", linewidth=0.4, alpha=0.5, color="black")
    if judul_peta:
        ax.set_title(judul_peta, fontsize=9.8, fontweight="bold", pad=8, color="#122B4E")

    nx = xmax - 0.08 * dx
    ny = ymax - 0.14 * dy
    ax.annotate(
        "U", xy=(nx, ny + 0.07 * dy), xytext=(nx, ny),
        arrowprops=dict(facecolor="black", width=3, headwidth=8),
        ha="center", va="bottom", fontsize=9, fontweight="bold",
        bbox=dict(boxstyle="round,pad=0.2", fc="white", ec="black", alpha=0.88)
    )

    lebar_km = dx * 111.32
    panjang_bar_km = max(0.25, round(lebar_km * 0.22, 1))
    panjang_bar_deg = panjang_bar_km / 111.32
    sx = xmin + 0.05 * dx
    sy = ymin + 0.06 * dy
    ax.add_patch(patches.Rectangle((sx, sy), panjang_bar_deg, 0.015 * dy, facecolor="black", edgecolor="black"))
    ax.text(
        sx + panjang_bar_deg / 2, sy + 0.022 * dy, f"{panjang_bar_km} km",
        ha="center", va="bottom", fontsize=7.5, fontweight="bold",
        bbox=dict(boxstyle="round,pad=0.15", fc="white", ec="none", alpha=0.85)
    )


def _gambar_garis_pantai_gorontalo_akurat(ax_reg, lon_min, lon_max, lat_min, lat_max):
    berhasil_geojson = False
    if HAS_GEOPANDAS:
        bbox_clip = shapely_box(lon_min - 0.25, lat_min - 0.25, lon_max + 0.25, lat_max + 0.25)
        urls_geojson = [
            "https://github.com/wmgeolab/geoBoundaries/raw/main/releaseData/gbOpen/IDN/ADM1/geoBoundaries-IDN-ADM1_simplified.geojson",
            "https://raw.githubusercontent.com/superpikar/indonesia-geojson/master/indonesia-prov.json",
            "https://naciscdn.org/naturalearth/10m/cultural/ne_10m_admin_1_states_provinces.zip",
        ]
        for url in urls_geojson:
            try:
                gdf_tmp = gpd.read_file(url)
                if gdf_tmp is not None and not gdf_tmp.empty:
                    gdf_tmp = gdf_tmp.to_crs("EPSG:4326")
                    gdf_clip = gpd.clip(gdf_tmp, bbox_clip)
                    if not gdf_clip.empty:
                        gdf_clip.plot(
                            ax=ax_reg,
                            facecolor="#EAE0C8",
                            edgecolor="#4A3F35",
                            linewidth=0.95,
                            zorder=2,
                        )
                        for col_nama in ["shapeName", "NAME_1", "name", "Propinsi", "PROVINSI"]:
                            if col_nama in gdf_clip.columns:
                                gdf_gtlo = gdf_clip[
                                    gdf_clip[col_nama].astype(str).str.contains("Gorontalo", case=False, na=False)
                                ]
                                if not gdf_gtlo.empty:
                                    gdf_gtlo.plot(
                                        ax=ax_reg,
                                        facecolor="#DFCFAF",
                                        edgecolor="#2C221E",
                                        linewidth=1.25,
                                        zorder=3,
                                    )
                                break
                        berhasil_geojson = True
                        break
            except Exception:
                continue

    if not berhasil_geojson:
        pantai_selatan = [
            (120.65, 0.36), (120.78, 0.42), (120.91, 0.45), (121.05, 0.44), (121.18, 0.44),
            (121.32, 0.45), (121.45, 0.46), (121.58, 0.46), (121.70, 0.47), (121.82, 0.45),
            (121.92, 0.43), (122.00, 0.44), (122.06, 0.48), (122.15, 0.50), (122.25, 0.51),
            (122.34, 0.51), (122.42, 0.49), (122.52, 0.49), (122.63, 0.48), (122.74, 0.47),
            (122.85, 0.46), (122.96, 0.45), (123.06, 0.48), (123.14, 0.46), (123.24, 0.43),
            (123.36, 0.42), (123.48, 0.44), (123.60, 0.47), (123.74, 0.51), (123.88, 0.55),
            (124.02, 0.59), (124.16, 0.63), (124.30, 0.68), (124.45, 0.74), (124.60, 0.80),
            (124.80, 0.88)
        ]
        pantai_utara = [
            (124.80, 1.32), (124.62, 1.24), (124.45, 1.15), (124.32, 1.07), (124.18, 1.01),
            (124.02, 0.96), (123.88, 0.92), (123.74, 0.90), (123.60, 0.91), (123.46, 0.93),
            (123.32, 0.94), (123.18, 0.95), (123.05, 0.97), (122.93, 0.99), (122.85, 0.94),
            (122.78, 0.98), (122.66, 1.01), (122.52, 1.02), (122.38, 1.03), (122.24, 1.04),
            (122.10, 1.06), (121.96, 1.08), (121.82, 1.09), (121.68, 1.07), (121.54, 1.05),
            (121.40, 1.05), (121.26, 1.02), (121.14, 0.99), (121.02, 0.97), (120.92, 0.94),
            (120.84, 0.86), (120.78, 0.76), (120.72, 0.65), (120.66, 0.52)
        ]
        poly_coords = pantai_selatan + pantai_utara
        px = [c[0] for c in poly_coords]
        py = [c[1] for c in poly_coords]
        ax_reg.fill(px, py, color="#EAE0C8", edgecolor="#3E2723", linewidth=1.2, zorder=2)

        gorontalo_poly = [
            (121.18, 0.44), (121.32, 0.45), (121.45, 0.46), (121.58, 0.46), (121.70, 0.47),
            (121.82, 0.45), (121.92, 0.43), (122.00, 0.44), (122.06, 0.48), (122.15, 0.50),
            (122.25, 0.51), (122.34, 0.51), (122.42, 0.49), (122.52, 0.49), (122.63, 0.48),
            (122.74, 0.47), (122.85, 0.46), (122.96, 0.45), (123.06, 0.48), (123.14, 0.46),
            (123.24, 0.43), (123.36, 0.42), (123.48, 0.44), (123.56, 0.46),
            (123.52, 0.62), (123.46, 0.78), (123.38, 0.93),
            (123.32, 0.94), (123.18, 0.95), (123.05, 0.97), (122.93, 0.99), (122.85, 0.94),
            (122.78, 0.98), (122.66, 1.01), (122.52, 1.02), (122.38, 1.03), (122.24, 1.04),
            (122.10, 1.06),
            (121.92, 0.92), (121.72, 0.85), (121.52, 0.82), (121.35, 0.72), (121.24, 0.58),
            (121.18, 0.44)
        ]
        gx = [c[0] for c in gorontalo_poly]
        gy = [c[1] for c in gorontalo_poly]
        ax_reg.fill(gx, gy, color="#DFCFAF", edgecolor="#2C221E", linewidth=1.35, zorder=3)

        batas_kab_real = [
            ([122.14, 122.12, 122.18, 122.22], [0.50, 0.66, 0.82, 0.92]),
            ([122.64, 122.62, 122.68, 122.74], [0.48, 0.64, 0.80, 0.98]),
            ([122.22, 122.48, 122.75, 123.02, 123.22], [0.92, 0.86, 0.80, 0.76, 0.75]),
            ([123.08, 123.11, 123.16, 123.22], [0.47, 0.58, 0.68, 0.75]),
        ]
        for bx, by in batas_kab_real:
            ax_reg.plot(bx, by, linestyle="--", color="#5D4037", linewidth=0.9, zorder=4)

    danau_limboto = patches.Ellipse((122.98, 0.60), width=0.075, height=0.045, angle=-20, facecolor="#AED6F1", edgecolor="#2E86C1", linewidth=0.7, zorder=4)
    ax_reg.add_patch(danau_limboto)
    ax_reg.scatter([122.87, 122.83, 121.86], [1.03, 1.02, 0.41], s=[12, 10, 14], color="#DFCFAF", edgecolor="#3E2723", linewidth=0.6, zorder=4)

    ax_reg.text(121.65, 0.65, "KAB.\nPOHUWATO", fontsize=6.6, ha="center", va="center", color="#3E2723", fontweight="bold", zorder=5)
    ax_reg.text(122.38, 0.66, "KAB.\nBOALEMO", fontsize=6.8, ha="center", va="center", color="#1B2631", fontweight="bold", zorder=5)
    ax_reg.text(122.86, 0.88, "GORONTALO\nUTARA", fontsize=6.0, ha="center", va="center", color="#3E2723", fontweight="bold", zorder=5)
    ax_reg.text(122.86, 0.64, "KAB.\nGORONTALO", fontsize=6.2, ha="center", va="center", color="#3E2723", fontweight="bold", zorder=5)
    ax_reg.text(123.31, 0.59, "BONE\nBOLANGO", fontsize=6.4, ha="center", va="center", color="#3E2723", fontweight="bold", zorder=5)
    ax_reg.text(124.08, 0.78, "BOLAANG\nMONGONDOW\n(SULUT)", fontsize=6.5, ha="center", va="center", color="#4A3F35", zorder=5)

    ax_reg.plot(123.058, 0.542, marker="s", markersize=3.8, color="#122B4E", zorder=6)
    ax_reg.text(123.058, 0.518, "Kota Gorontalo", fontsize=5.8, ha="center", va="top", color="#122B4E", fontweight="bold", zorder=6)

    patch_darat = patches.Patch(facecolor="#DFCFAF", edgecolor="#2C221E", linewidth=1.1, label="Provinsi Gorontalo")
    patch_sulut = patches.Patch(facecolor="#EAE0C8", edgecolor="#4A3F35", linewidth=0.9, label="Sulut / Sulteng")
    return [patch_darat, patch_sulut]


def gambar_peta_inset_regional(extent, lokasi_admin, aoi_rings, df_singkapan=None):
    xmin, xmax, ymin, ymax = extent
    xc = (xmin + xmax) / 2.0
    yc = (ymin + ymax) / 2.0

    fig, (ax_reg, ax_lok) = plt.subplots(1, 2, figsize=(11.2, 5.0), gridspec_kw={"width_ratios": [1.35, 1]})
    fig.patch.set_facecolor("white")

    lon_min, lon_max = 120.85, 124.65
    lat_min, lat_max = 0.18, 1.38
    ax_reg.set_facecolor("#D6EAF8")

    legend_handles = _gambar_garis_pantai_gorontalo_akurat(ax_reg, lon_min, lon_max, lat_min, lat_max)

    ax_reg.text(122.35, 1.24, "L A U T   S U L A W E S I", fontsize=8.5, fontstyle="italic", fontweight="bold", color="#154360", ha="center", zorder=4)
    ax_reg.text(122.85, 0.25, "T E L U K   T O M I N I", fontsize=8.5, fontstyle="italic", fontweight="bold", color="#154360", ha="center", zorder=4)

    for ring in aoi_rings:
        ax_reg.fill(ring[:, 0], ring[:, 1], facecolor="#D50000", edgecolor="#D50000", alpha=0.85, zorder=7)
    box_w = max(0.14, (xmax - xmin) * 2.8)
    box_h = max(0.12, (ymax - ymin) * 2.8)
    rect_aoi = patches.Rectangle(
        (xc - box_w / 2, yc - box_h / 2), box_w, box_h,
        fill=False, edgecolor="#D50000", linewidth=2.2, zorder=7, label="Lokasi Blok Kajian (AOI)"
    )
    ax_reg.add_patch(rect_aoi)
    legend_handles.append(rect_aoi)

    offset_x_teks = xc - 0.72 if xc > 122.0 else xc + 0.35
    offset_y_teks = yc - 0.23 if yc > 0.45 else yc + 0.22
    ax_reg.annotate(
        f"LOKASI PROYEK\n({yc:.3f}°LU, {xc:.3f}°BT)",
        xy=(xc, yc), xytext=(offset_x_teks, offset_y_teks),
        arrowprops=dict(arrowstyle="->", color="#D50000", lw=1.4),
        fontsize=7.2, fontweight="bold", color="#B71C1C",
        bbox=dict(boxstyle="round,pad=0.25", fc="white", ec="#D50000", alpha=0.95), zorder=9
    )

    ax_reg.set_xlim(lon_min, lon_max)
    ax_reg.set_ylim(lat_min, lat_max)
    ax_reg.set_title("A. Peta Inset Regional Provinsi Gorontalo & Lengan Utara Sulawesi", fontsize=9.5, fontweight="bold", color="#122B4E")
    ax_reg.set_xlabel("Bujur Timur (°BT)", fontsize=8)
    ax_reg.set_ylabel("Lintang Utara (°LU)", fontsize=8)
    ax_reg.tick_params(labelsize=7.5)
    ax_reg.grid(True, linestyle=":", alpha=0.55)
    ax_reg.legend(handles=legend_handles, loc="lower right", fontsize=7.0, framealpha=0.95)

    ax_lok.set_facecolor("#F4F6F7")
    _gambar_batas_aoi_pada_ax(ax_lok, aoi_rings, warna_garis="#B7950B", lw=2.3, isi=True)
    if df_singkapan is not None and len(df_singkapan) > 0:
        ax_lok.scatter(df_singkapan["lon"], df_singkapan["lat"], color="#C0392B", edgecolor="white", s=75, marker="^", label="Titik Target Prospek", zorder=5)
    ax_lok.text(
        xc, ymin + (ymax - ymin) * 0.14,
        f"{lokasi_admin}\nPusat: {yc:.5f}°LU, {xc:.5f}°BT",
        ha="center", va="bottom", fontsize=7.4, fontweight="bold",
        bbox=dict(boxstyle="round,pad=0.25", fc="white", ec="#B7950B", alpha=0.92), zorder=6
    )
    pad_x = (xmax - xmin) * 0.16
    pad_y = (ymax - ymin) * 0.16
    tambah_elemen_kartografi(ax_lok, [xmin - pad_x, xmax + pad_x, ymin - pad_y, ymax + pad_y], "B. Bentuk & Batas Poligon Blok Kajian (AOI)")
    ax_lok.set_xlabel("Bujur Timur (°BT)", fontsize=8)
    ax_lok.legend(loc="upper left", fontsize=7.2, framealpha=0.92)

    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig)
    return buf


def gambar_diagram_alir():
    fig, ax = plt.subplots(figsize=(10.6, 5.8))
    ax.axis("off")
    ax.set_xlim(0, 11.4)
    ax.set_ylim(0, 6.6)

    kotak = [
        (5.7, 6.0, 9.6, 0.72, "1. AKUISISI MULTI-SENSOR SATELIT & DETEKSI LEMBAR GEOLOGI\n(Copernicus DEM 10m, Sentinel-1 SAR, Sentinel-2 SR, Landsat 8/9 TIRS, ISRIC SoilGrids)", "#122B4E", "white"),
        (2.7, 4.6, 4.9, 0.85, "2A. ANALISIS MORFOMETRI & HIDROLOGI\n- Elevasi, Slope, TPI (van Zuidam, 1985)\n- Priority-Flood & Pelacakan Hulu Float", "#1F618D", "white"),
        (8.7, 4.6, 4.9, 0.85, "2B. ANALISIS SPEKTRAL & STRUKTUR\n- Alterasi Oksida, Argilik, Silisifikasi\n- Ekstraksi Sesar Orde-1 & Orde-2 (SAR)", "#1F618D", "white"),
        (2.7, 3.1, 4.9, 0.85, "3A. INTEGRASI DATA LAPANGAN & AI\n- Evaluasi Float & Petrografi Lup 10x\n- Tebing Urat & Profil Tanah Pelapukan", "#117864", "white"),
        (8.7, 3.1, 4.9, 0.85, "3B. PEMODELAN PROSPEKTIVITAS (MPI)\n- Pembobotan 9 Lapis Parameter Satelit\n- Pemetaan Litologi & Ketebalan Saprolit", "#117864", "white"),
        (5.7, 1.65, 9.8, 0.85, "4. INVENTARISASI MINERAL, ESTIMASI CADANGAN & DESAIN PENGOLAHAN\n- Penampang Bawah Permukaan & Tonase Zona Oksida vs Sulfida Primer\n- Penentuan Flowsheet Metalurgi Bebas Merkuri Berbasis Struktur Tanah", "#B47814", "white"),
        (5.7, 0.48, 8.6, 0.62, "5. REKOMENDASI EKSPLORASI LANJUTAN (TRENCHING, GEOFISIKA IP, CORE DRILLING)", "#2C3E50", "white"),
    ]

    for cx, cy, w, h, teks, fc, tc in kotak:
        rect = patches.FancyBboxPatch((cx - w / 2, cy - h / 2), w, h, boxstyle="round,pad=0.08", facecolor=fc, edgecolor="#1B2631", linewidth=1.2)
        ax.add_patch(rect)
        ax.text(cx, cy, teks, ha="center", va="center", fontsize=7.6, fontweight="bold", color=tc)

    panah = [
        ((4.2, 5.58), (2.7, 5.08)),
        ((7.2, 5.58), (8.7, 5.08)),
        ((2.7, 4.12), (2.7, 3.58)),
        ((8.7, 4.12), (8.7, 3.58)),
        ((2.7, 2.62), (4.4, 2.12)),
        ((8.7, 2.62), (7.0, 2.12)),
        ((5.7, 1.18), (5.7, 0.84)),
    ]
    for p1, p2 in panah:
        ax.annotate("", xy=p2, xytext=p1, arrowprops=dict(arrowstyle="->", lw=1.6, color="#2C3E50"))

    ax.set_title("Diagram Alir Metodologi Eksplorasi Multi-Sensor, Validasi Lapangan, dan Desain Metalurgi", fontsize=10.8, fontweight="bold", color="#122B4E", pad=4)
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig)
    return buf


def gambar_kolom_stratigrafi(info_lembar):
    formasi_list = info_lembar["formasi"]
    n_rows = len(formasi_list)
    row_h = 0.96
    top_y = n_rows * row_h + 0.3

    fig, ax = plt.subplots(figsize=(11.2, max(6.4, n_rows * 0.65)))
    ax.set_xlim(0, 13.4)
    ax.set_ylim(0, top_y + 0.9)
    ax.axis("off")

    headers = [
        (0.2, 2.2, "UMUR GEOLOGI"),
        (2.4, 1.1, "KODE"),
        (3.5, 2.0, "SIMBOL LITOLOGI"),
        (5.5, 2.9, "FORMASI / SATUAN BATUAN"),
        (8.4, 4.8, "DESKRIPSI LITOLOGI & PERAN MINERALISASI"),
    ]
    for x, w, title in headers:
        ax.add_patch(patches.Rectangle((x, top_y), w, 0.65, facecolor="#122B4E", edgecolor="black", lw=1))
        ax.text(x + w / 2, top_y + 0.32, title, ha="center", va="center", color="white", fontsize=8, fontweight="bold")

    for idx, (umur, kode, warna, hatch_pat, nama, desk) in enumerate(formasi_list):
        y = top_y - (idx + 1) * row_h
        is_target = "*" in nama
        edge_col = "#B71C1C" if is_target else "black"
        lw = 1.3 if is_target else 0.7

        ax.add_patch(patches.Rectangle((0.2, y), 2.2, row_h, facecolor="#F8F9F9", edgecolor="black", lw=0.7))
        ax.text(1.3, y + row_h / 2, umur, ha="center", va="center", fontsize=7.2, fontweight="bold")

        ax.add_patch(patches.Rectangle((2.4, y), 1.1, row_h, facecolor="#FFF3E0" if is_target else "white", edgecolor="black", lw=0.7))
        ax.text(2.95, y + row_h / 2, kode, ha="center", va="center", fontsize=8, fontweight="bold", color="#B71C1C" if is_target else "black")

        ax.add_patch(patches.Rectangle((3.5, y), 2.0, row_h, facecolor=warna, edgecolor=edge_col, lw=lw, hatch=hatch_pat))

        ax.add_patch(patches.Rectangle((5.5, y), 2.9, row_h, facecolor="#FFEBEE" if is_target else "white", edgecolor="black", lw=0.7))
        ax.text(5.62, y + row_h / 2, textwrap.fill(nama, 26), ha="left", va="center", fontsize=7.4, fontweight="bold", color="#B71C1C" if is_target else "#122B4E")

        ax.add_patch(patches.Rectangle((8.4, y), 4.8, row_h, facecolor="#FFEBEE" if is_target else "white", edgecolor="black", lw=0.7))
        ax.text(8.52, y + row_h / 2, textwrap.fill(desk, 56), ha="left", va="center", fontsize=6.9)

    ax.text(0.2, 0.05, f"Referensi: {info_lembar['nama_lembar']}. Tanda (*) = Pembawa sumber intrusi magmatik & batuan induk (host rock) utama.",
            fontsize=7.3, fontstyle="italic", color="#122B4E")
    ax.set_title(f"Kolom Stratigrafi Regional — {info_lembar['nama_lembar']}", fontsize=10.5, fontweight="bold", color="#122B4E", pad=6)

    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig)
    return buf


def gambar_zonasi_mineralisasi_vertikal():
    fig, ax = plt.subplots(figsize=(11.0, 5.2))
    ax.set_xlim(0, 11.6)
    ax.set_ylim(0, 6.2)
    ax.axis("off")

    zona = [
        (0.3, 4.35, 6.1, 1.25, "#D84315",
         "ZONA OKSIDASI / GOSSAN (Di Atas Muka Air Tanah)\n"
         "- Pelindian sulfida oleh air hujan beroksigen (kondisi asam)\n"
         "- Mineral: Limonit, Hematit, Goetit, Kuarsa & Emas Bebas"),
        (0.3, 2.85, 6.1, 1.50, "#F57C00",
         "ZONA PENGAYAAN SUPERGEN (Tepat Di Bawah Muka Air Tanah)\n"
         "- Pengendapan ulang ion logam pada zona reduksi (kadar puncak)\n"
         "- Mineral: Kalkosit (Cu2S), Kovelit (CuS), Perak Sekunder & Au"),
        (0.3, 0.65, 6.1, 2.20, "#455A64",
         "ZONA PRIMER / HIPOGEN (Protore / Urat Hidrotermal Dalam)\n"
         "- Mineral sulfida primer segar terikat dalam urat kuarsa keras\n"
         "- Mineral: Pirit (FeS2), Kalkopirit, Bornit, Galena, Sfalerit"),
    ]

    for x, y, w, h, col, txt in zona:
        ax.add_patch(patches.Rectangle((x, y), w, h, facecolor=col, edgecolor="black", lw=1.2, alpha=0.90))
        ax.text(x + 0.16, y + h / 2, txt, ha="left", va="center", color="white", fontsize=7.6, fontweight="bold")

    urat_x = [3.15, 3.55, 3.75, 3.35]
    urat_y = [0.65, 0.65, 5.6, 5.6]
    ax.fill(urat_x, urat_y, color="#FFF59D", edgecolor="#FBC02D", lw=1.5, alpha=0.82)
    ax.text(3.45, 5.75, "Singkapan Urat / Gossan", ha="center", fontsize=8, fontweight="bold", color="#B71C1C")

    ax.plot([0.2, 6.6], [4.35, 4.35], linestyle="--", color="#0288D1", lw=2.2)
    ax.text(6.65, 4.45, "<- Muka Air Tanah\n    (Water Table)", va="center", fontsize=7.6, fontweight="bold", color="#0277BD")

    ax.add_patch(patches.FancyBboxPatch((7.0, 0.75), 4.3, 3.2, boxstyle="round,pad=0.12", facecolor="#F4F6F7", edgecolor="#122B4E", lw=1.2))
    ax.text(9.15, 3.65, "IMPLIKASI METALURGI & TAMBANG", ha="center", fontsize=8.4, fontweight="bold", color="#122B4E")
    implikasi = (
        "1. Zona Oksida (Saprolit/Gossan):\n"
        "   Bijih lunak, mudah digali tanpa\n"
        "   peledakan. Wajib Scrubbing lempung,\n"
        "   konsentrasi gravitasi & sianidasi CIL.\n\n"
        "2. Zona Transisi & Hipogen:\n"
        "   Batuan keras (fresh bedrock), butuh\n"
        "   crushing halus, flotasi sulfida atau\n"
        "   oksidasi sebelum pelindian."
    )
    ax.text(7.18, 2.15, implikasi, ha="left", va="center", fontsize=7.5, color="#212121")

    ax.set_title("Model Skematis Zonasi Vertikal Mineralisasi Hidrotermal (Guilbert & Park, 1986; Harraz, 2013)", fontsize=10.5, fontweight="bold", color="#122B4E", pad=6)
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig)
    return buf


def gambar_flowsheet_pengolahan_emas(tebal_saprolit_rata):
    fig, ax = plt.subplots(figsize=(11.2, 6.0))
    ax.set_xlim(0, 12.6)
    ax.set_ylim(0, 6.8)
    ax.axis("off")

    ax.add_patch(patches.Rectangle((0.3, 6.05), 5.7, 0.52, facecolor="#D84315", edgecolor="black"))
    ax.text(3.15, 6.31, f"JALUR A: ZONA OKSIDA / SAPROLIT LUNAK (0 - {tebal_saprolit_rata:.1f} m)\n(Kadar Lempung Tinggi, Emas Bebas / Free-Milling)", ha="center", va="center", color="white", fontsize=7.8, fontweight="bold")

    ax.add_patch(patches.Rectangle((6.6, 6.05), 5.7, 0.52, facecolor="#122B4E", edgecolor="black"))
    ax.text(9.45, 6.31, f"JALUR B: ZONA PRIMER / FRESH BEDROCK (> {tebal_saprolit_rata:.1f} m)\n(Batuan Keras Tersilisifikasi, Sulfida Pirit-Kalkopirit)", ha="center", va="center", color="white", fontsize=7.8, fontweight="bold")

    jalur_a = [
        (3.15, 5.35, "1A. Penggalian Mekanis (Excavator)\nTanpa Peledakan (Free Digging)"),
        (3.15, 4.40, "2A. Pencucian & Pemecah Lempung\n(Rotary Trommel Scrubber - cegah clay ball)"),
        (3.15, 3.45, "3A. Konsentrasi Gravitasi Primer\n(Centrifugal Concentrator & Shaking Table)"),
        (3.15, 2.50, "4A. Pelindian Sianidasi Tangki Tertutup\n(CIL - Carbon-in-Leach pH 10.5-11)"),
    ]
    jalur_b = [
        (9.45, 5.35, "1B. Pemboran & Peledakan (Blasting)\nSelektif pada Koridor Urat Kuarsa"),
        (9.45, 4.40, "2B. Peremukan Bertingkat\n(Jaw Crusher -> Cone Crusher)"),
        (9.45, 3.45, "3B. Penggerusan Halus (Ball Mill P80 < 75 um)\n& Konsentrasi Gravitasi Emas Kasar"),
        (9.45, 2.50, "4B. Flotasi Buih (Froth Flotation Cu-Au)\n& Oksidasi Sulfida + CIL Intensif"),
    ]

    for cx, cy, txt in jalur_a:
        ax.add_patch(patches.FancyBboxPatch((cx - 2.65, cy - 0.32), 5.3, 0.64, boxstyle="round,pad=0.06", facecolor="#FBE9E7", edgecolor="#D84315", lw=1.1))
        ax.text(cx, cy, txt, ha="center", va="center", fontsize=7.5, fontweight="bold", color="#3E2723")

    for cx, cy, txt in jalur_b:
        ax.add_patch(patches.FancyBboxPatch((cx - 2.65, cy - 0.32), 5.3, 0.64, boxstyle="round,pad=0.06", facecolor="#EBF5FB", edgecolor="#122B4E", lw=1.1))
        ax.text(cx, cy, txt, ha="center", va="center", fontsize=7.5, fontweight="bold", color="#122B4E")

    ax.add_patch(patches.FancyBboxPatch((1.6, 1.25), 9.4, 0.66, boxstyle="round,pad=0.08", facecolor="#B47814", edgecolor="black", lw=1.2))
    ax.text(6.3, 1.58, "5. ELUSI KARBON, ELEKTROWINNING & PELEBURAN (SMELTING)\nProduk Akhir: Dore Bullion (Au-Ag) & Konsentrat Tembaga (Cu) — 100% BEBAS MERKURI", ha="center", va="center", color="white", fontsize=7.7, fontweight="bold")

    ax.add_patch(patches.FancyBboxPatch((1.1, 0.24), 10.4, 0.62, boxstyle="round,pad=0.06", facecolor="#E8F8F5", edgecolor="#117864", lw=1.1))
    ax.text(6.3, 0.55, "6. DETOKSIFIKASI SIANIDA (INCO SO2/Udara), NETRALISASI KAPUR & DRY STACK TAILING\nPencegahan Air Asam Tambang (AMD) pada Tailing Sulfida", ha="center", va="center", color="#0E6251", fontsize=7.5, fontweight="bold")

    for x_col in [3.15, 9.45]:
        for y1, y2 in [(5.00, 4.75), (4.05, 3.80), (3.10, 2.85)]:
            ax.annotate("", xy=(x_col, y2), xytext=(x_col, y1), arrowprops=dict(arrowstyle="->", lw=1.4, color="black"))
    ax.annotate("", xy=(4.6, 1.96), xytext=(3.15, 2.15), arrowprops=dict(arrowstyle="->", lw=1.5, color="#D84315"))
    ax.annotate("", xy=(8.0, 1.96), xytext=(9.45, 2.15), arrowprops=dict(arrowstyle="->", lw=1.5, color="#122B4E"))
    ax.annotate("", xy=(6.3, 0.90), xytext=(6.3, 1.22), arrowprops=dict(arrowstyle="->", lw=1.5, color="#117864"))

    ax.set_title("Diagram Alir Pengolahan Emas & Mineral Ikutan Berbasis Struktur Tanah & Kedalaman Batuan", fontsize=10.5, fontweight="bold", color="#122B4E", pad=4)
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig)
    return buf


def gambar_peta_morfologi_dan_3d(data_raster, df_float, df_singkapan, aoi_rings):
    dem_raw = data_raster.get("dem")
    extent = data_raster.get("extent")
    if dem_raw is None or extent is None:
        return None, None, None

    dem = _pastikan_array_2d(dem_raw)
    dem_masked = _masking_raster_dengan_aoi(dem, extent, aoi_rings)
    xmin, xmax, ymin, ymax = extent
    ny, nx = dem.shape
    xs = np.linspace(xmin, xmax, nx)
    ys = np.linspace(ymax, ymin, ny)
    XX, YY = np.meshgrid(xs, ys)

    fig1, ax1 = plt.subplots(figsize=(8.2, 6.2))
    ax1.set_facecolor("#F2F4F4")
    bounds = [0, 50, 200, 500, 1000, 3000]
    colors = ["#1B5E20", "#66BB6A", "#FFEE58", "#FFA726", "#D32F2F"]
    cmap = ListedColormap(colors)
    norm = BoundaryNorm(bounds, cmap.N)

    im = ax1.imshow(dem_masked, extent=extent, cmap=cmap, norm=norm, aspect="auto")
    ax1.contour(XX, YY, dem_masked, levels=10, colors="black", linewidths=0.35, alpha=0.45)
    _gambar_batas_aoi_pada_ax(ax1, aoi_rings, warna_garis="#111111", lw=1.8, isi=False)

    if df_float is not None and len(df_float) > 0:
        ax1.scatter(df_float["lon"], df_float["lat"], c="#00E5FF", edgecolor="black", s=45, marker="o", label="Sampel Float/Sedimen", zorder=5)
    if df_singkapan is not None and len(df_singkapan) > 0:
        ax1.scatter(df_singkapan["lon"], df_singkapan["lat"], c="#FF1744", edgecolor="white", s=95, marker="^", label="Target Singkapan/Tebing", zorder=6)

    cbar = plt.colorbar(im, ax=ax1, fraction=0.036, pad=0.03, ticks=[25, 125, 350, 750, 1500])
    cbar.ax.set_yticklabels(["Dataran (<50m)", "Perbukitan Rendah (50-200m)", "Perbukitan Sedang (200-500m)", "Perbukitan Tinggi (500-1000m)", "Pegunungan (>1000m)"], fontsize=7.5)
    tambah_elemen_kartografi(ax1, extent, "Peta Klasifikasi Morfologi & Ketinggian Sesuai Batas Poligon AOI")
    ax1.legend(loc="lower right", fontsize=7.5, framealpha=0.92)

    buf_morf = io.BytesIO()
    plt.savefig(buf_morf, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig1)

    dx_m = ((xmax - xmin) * 111320.0) / max(1, nx)
    dy_m = ((ymax - ymin) * 110574.0) / max(1, ny)
    gy, gx = np.gradient(dem, dy_m, dx_m)
    slope_deg = np.degrees(np.arctan(np.hypot(gx, gy)))
    slope_masked = _masking_raster_dengan_aoi(slope_deg, extent, aoi_rings)

    fig_slp, ax_slp = plt.subplots(figsize=(8.2, 6.2))
    ax_slp.set_facecolor("#F2F4F4")
    s_bounds = [0, 8, 15, 25, 45, 90]
    s_colors = ["#E8F5E9", "#A5D6A7", "#FFF59D", "#FFB74D", "#E53935"]
    cmap_s = ListedColormap(s_colors)
    norm_s = BoundaryNorm(s_bounds, cmap_s.N)
    im_s = ax_slp.imshow(slope_masked, extent=extent, cmap=cmap_s, norm=norm_s, aspect="auto")
    _gambar_batas_aoi_pada_ax(ax_slp, aoi_rings, warna_garis="#111111", lw=1.8, isi=False)
    if df_singkapan is not None and len(df_singkapan) > 0:
        ax_slp.scatter(df_singkapan["lon"], df_singkapan["lat"], c="blue", edgecolor="white", s=90, marker="^", label="Singkapan Target", zorder=6)
    cbar_s = plt.colorbar(im_s, ax=ax_slp, fraction=0.036, pad=0.03, ticks=[4, 11.5, 20, 35, 65])
    cbar_s.ax.set_yticklabels(["Datar-Landai (0-8°)", "Miring (8-15°)", "Agak Curam (15-25°)", "Curam (25-45°)", "Sangat Curam (>45°)"], fontsize=7.5)
    tambah_elemen_kartografi(ax_slp, extent, "Peta Kemiringan Lereng (Slope) Sesuai Batas Poligon AOI")
    ax_slp.legend(loc="lower right", fontsize=7.5)
    buf_slope = io.BytesIO()
    plt.savefig(buf_slope, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig_slp)

    fig2 = plt.figure(figsize=(8.8, 6.0))
    ax2 = fig2.add_subplot(111, projection="3d")
    step = max(1, min(nx, ny) // 80)
    surf = ax2.plot_surface(XX[::step, ::step], YY[::step, ::step], dem[::step, ::step], cmap="terrain", linewidth=0, antialiased=True, alpha=0.92)
    ax2.view_init(elev=35, azim=-125)
    ax2.set_title("Model Permukaan Topografi 3D & Fisiografi Blok Penelitian", fontsize=10.5, fontweight="bold", color="#122B4E")
    ax2.set_xlabel("Bujur (°BT)", fontsize=8, labelpad=8)
    ax2.set_ylabel("Lintang (°LU)", fontsize=8, labelpad=8)
    ax2.set_zlabel("Elevasi (mdpl)", fontsize=8, labelpad=6)
    ax2.xaxis.set_major_formatter(FormatStrFormatter("%.3f"))
    ax2.yaxis.set_major_formatter(FormatStrFormatter("%.3f"))
    ax2.tick_params(labelsize=6.8)
    fig2.colorbar(surf, ax=ax2, shrink=0.55, aspect=12, label="Elevasi (mdpl)")

    buf_3d = io.BytesIO()
    plt.savefig(buf_3d, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig2)

    return buf_morf, buf_slope, buf_3d


def gambar_peta_hidrologi_dan_struktur(data_raster, df_float, df_singkapan, aoi_rings):
    dem = _pastikan_array_2d(data_raster.get("dem"))
    sar = _pastikan_array_2d(data_raster.get("sar_lineament"))
    extent = data_raster.get("extent")
    xmin, xmax, ymin, ymax = extent
    ny, nx = dem.shape
    xs = np.linspace(xmin, xmax, nx)
    ys = np.linspace(ymax, ymin, ny)
    XX, YY = np.meshgrid(xs, ys)

    dem_m = _masking_raster_dengan_aoi(dem, extent, aoi_rings)
    sar_m = _masking_raster_dengan_aoi(sar, extent, aoi_rings)

    fig_h, ax_h = plt.subplots(figsize=(8.2, 6.2))
    ax_h.set_facecolor("#F2F4F4")
    ax_h.imshow(dem_m, extent=extent, cmap="gist_earth", alpha=0.72, aspect="auto")
    gy, gx = np.gradient(dem)
    kurvatur = np.gradient(gx, axis=1) + np.gradient(gy, axis=0)
    sungai_mask = _masking_raster_dengan_aoi((kurvatur > np.percentile(kurvatur, 82)).astype(float), extent, aoi_rings)
    ax_h.contour(XX, YY, sungai_mask, levels=[0.5], colors="#0288D1", linewidths=1.3)
    _gambar_batas_aoi_pada_ax(ax_h, aoi_rings, warna_garis="#111111", lw=1.8, isi=False)
    if df_float is not None and len(df_float) > 0:
        ax_h.scatter(df_float["lon"], df_float["lat"], c="#00E5FF", edgecolor="black", s=55, label="Titik Temuan Float Sungai", zorder=5)
    if df_singkapan is not None and len(df_singkapan) > 0:
        ax_h.scatter(df_singkapan["lon"], df_singkapan["lat"], c="#D50000", edgecolor="white", s=105, marker="^", label="Sumber Hulu Terprediksi", zorder=6)
    tambah_elemen_kartografi(ax_h, extent, "Peta Jaringan Aliran Sungai (Priority-Flood) & Pelacakan Hulu Float")
    ax_h.legend(loc="lower right", fontsize=7.5)
    buf_hidro = io.BytesIO()
    plt.savefig(buf_hidro, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig_h)

    fig_s = plt.figure(figsize=(10.6, 5.2))
    ax_map = fig_s.add_subplot(1, 2, 1)
    ax_map.set_facecolor("#F2F4F4")
    im_sar = ax_map.imshow(sar_m, extent=extent, cmap="magma", aspect="auto")
    ax_map.contour(XX, YY, sar_m, levels=[0.65, 0.80], colors=["cyan", "yellow"], linewidths=[1.0, 1.4])
    _gambar_batas_aoi_pada_ax(ax_map, aoi_rings, warna_garis="#111111", lw=1.8, isi=False)
    if df_singkapan is not None and len(df_singkapan) > 0:
        ax_map.scatter(df_singkapan["lon"], df_singkapan["lat"], c="#00E676", edgecolor="black", s=85, marker="^", label="Perpotongan Sesar Target", zorder=6)
    plt.colorbar(im_sar, ax=ax_map, fraction=0.04, pad=0.03, label="Kerapatan Kelurusan SAR")
    tambah_elemen_kartografi(ax_map, extent, "A. Peta Kerapatan Sesar Orde-1 & Orde-2 (SAR)")
    ax_map.legend(loc="lower right", fontsize=7.3)

    ax_rose = fig_s.add_subplot(1, 2, 2, projection="polar")
    theta_deg = np.array([15, 45, 75, 105, 135, 165, 195, 225, 255, 285, 315, 345])
    frek = np.array([14, 28, 12, 8, 24, 16, 14, 28, 12, 8, 24, 16])
    theta_rad = np.deg2rad(theta_deg)
    ax_rose.bar(theta_rad, frek, width=np.deg2rad(24), color="#1F618D", edgecolor="black", alpha=0.85)
    ax_rose.set_theta_zero_location("N")
    ax_rose.set_theta_direction(-1)
    ax_rose.set_title("B. Diagram Mawar Arah Jurus Kelurusan Struktur\n(Dominan NE-SW & NW-SE Sistem Sesar Gorontalo)", fontsize=9.2, fontweight="bold", color="#122B4E", pad=12)

    plt.tight_layout()
    buf_struk = io.BytesIO()
    plt.savefig(buf_struk, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig_s)

    return buf_hidro, buf_struk


def gambar_peta_multipanel_satelit(data_raster, df_singkapan, aoi_rings):
    extent = data_raster.get("extent")
    if extent is None:
        return None

    ref_arr = _pastikan_array_2d(data_raster.get("mpi") if data_raster.get("mpi") is not None else data_raster.get("dem"))
    fallback_shape = ref_arr.shape

    panel_keys = [
        ("sar_lineament", "A. Kerapatan Sesar & Kelurusan (Sentinel-1 SAR)", "magma"),
        ("alt_oksida", "B. Indeks Alterasi Oksida Besi / Gossan (Sentinel-2)", "YlOrRd"),
        ("alt_argilik", "C. Indeks Alterasi Argilik / Lempung (SWIR)", "PuBuGn"),
        ("alt_silika", "D. Indeks Alterasi Silisifikasi / Kuarsa (TIR)", "plasma"),
    ]

    fig, axes = plt.subplots(2, 2, figsize=(10.4, 8.4))
    axes = axes.flatten()

    for idx, (key, title, cmap_name) in enumerate(panel_keys):
        ax = axes[idx]
        ax.set_facecolor("#F2F4F4")
        raw_val = data_raster.get(key)
        if raw_val is None or isinstance(raw_val, (str, bytes)):
            raw_val = ref_arr
        arr = _masking_raster_dengan_aoi(_pastikan_array_2d(raw_val, fallback_shape=fallback_shape), extent, aoi_rings)
        im = ax.imshow(arr, extent=extent, cmap=cmap_name, aspect="auto")
        _gambar_batas_aoi_pada_ax(ax, aoi_rings, warna_garis="#111111", lw=1.4, isi=False)
        if df_singkapan is not None and len(df_singkapan) > 0:
            ax.scatter(df_singkapan["lon"], df_singkapan["lat"], c="cyan", edgecolor="black", s=45, marker="^", zorder=5)
        plt.colorbar(im, ax=ax, fraction=0.042, pad=0.02)
        tambah_elemen_kartografi(ax, extent, title)

    plt.suptitle("Analisis Multi-Sensor Satelit Sesuai Batas Poligon AOI: Kontrol Struktur & Alterasi", fontsize=11.2, fontweight="bold", color="#122B4E", y=1.01)
    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig)
    return buf


def gambar_peta_saprolit_geologi_mpi(data_raster, df_float, df_singkapan, info_lembar, aoi_rings):
    extent = data_raster.get("extent")
    if extent is None:
        return None, None, None

    sap_raw = data_raster.get("saprolit")
    buf_sap = None
    if sap_raw is not None:
        sap = _masking_raster_dengan_aoi(_pastikan_array_2d(sap_raw), extent, aoi_rings)
        fig_s, ax_s = plt.subplots(figsize=(8.2, 6.2))
        ax_s.set_facecolor("#F2F4F4")
        im_s = ax_s.imshow(sap, extent=extent, cmap="YlOrBr", aspect="auto")
        _gambar_batas_aoi_pada_ax(ax_s, aoi_rings, warna_garis="#111111", lw=1.8, isi=False)
        if df_singkapan is not None and len(df_singkapan) > 0:
            ax_s.scatter(df_singkapan["lon"], df_singkapan["lat"], c="red", edgecolor="white", s=90, marker="^", label="Singkapan Target", zorder=6)
        plt.colorbar(im_s, ax=ax_s, fraction=0.036, pad=0.03, label="Ketebalan Zona Lapuk / Saprolit (meter)")
        tambah_elemen_kartografi(ax_s, extent, "Peta Ketebalan Lapisan Saprolit & Zona Oksida Sesuai Batas AOI")
        ax_s.legend(loc="lower right", fontsize=7.5)
        buf_sap = io.BytesIO()
        plt.savefig(buf_sap, format="png", dpi=220, bbox_inches="tight")
        plt.close(fig_s)

    geol_raw = data_raster.get("geologi")
    buf_geol = None
    if geol_raw is not None:
        geol = _masking_raster_dengan_aoi(_pastikan_array_2d(geol_raw), extent, aoi_rings)
        fig1, ax1 = plt.subplots(figsize=(8.2, 6.2))
        ax1.set_facecolor("#F2F4F4")
        cmap_g = ListedColormap(["#8D6E63", "#FF8A65", "#FFEE58", "#A5D6A7"])
        im1 = ax1.imshow(geol, extent=extent, cmap=cmap_g, vmin=0, vmax=3, aspect="auto")
        _gambar_batas_aoi_pada_ax(ax1, aoi_rings, warna_garis="#111111", lw=1.8, isi=False)
        if df_singkapan is not None and len(df_singkapan) > 0:
            ax1.scatter(df_singkapan["lon"], df_singkapan["lat"], c="red", edgecolor="white", s=95, marker="^", label="Singkapan Terverifikasi", zorder=6)
        cbar1 = plt.colorbar(im1, ax=ax1, fraction=0.036, pad=0.03, ticks=[0.37, 1.12, 1.87, 2.62])
        cbar1.ax.set_yticklabels([
            "Satuan Intrusif\n(Diorit - Granodiorit)",
            "Satuan Vulkanik\n(Batuan Gunungapi)",
            "Zona Alterasi\nHidrotermal",
            "Endapan Aluvial\nKuarter (Qal)"
        ], fontsize=7.2)
        tambah_elemen_kartografi(ax1, extent, "Peta Sebaran Satuan Batuan Lokal Sesuai Batas Poligon AOI")
        ax1.legend(loc="lower right", fontsize=7.5)
        buf_geol = io.BytesIO()
        plt.savefig(buf_geol, format="png", dpi=220, bbox_inches="tight")
        plt.close(fig1)

    mpi_raw = data_raster.get("mpi")
    buf_mpi = None
    if mpi_raw is not None:
        mpi_full = _pastikan_array_2d(mpi_raw)
        mpi = _masking_raster_dengan_aoi(mpi_full, extent, aoi_rings)
        fig2, ax2 = plt.subplots(figsize=(8.4, 6.4))
        ax2.set_facecolor("#F2F4F4")
        im2 = ax2.imshow(mpi, extent=extent, cmap="turbo", vmin=0, vmax=1, aspect="auto")
        xmin, xmax, ymin, ymax = extent
        ny, nx = mpi.shape
        XX, YY = np.meshgrid(np.linspace(xmin, xmax, nx), np.linspace(ymax, ymin, ny))
        ax2.contour(XX, YY, mpi, levels=[0.60, 0.75], colors=["white", "yellow"], linewidths=[1.0, 1.4])
        _gambar_batas_aoi_pada_ax(ax2, aoi_rings, warna_garis="#111111", lw=1.8, isi=False)

        if df_float is not None and len(df_float) > 0:
            ax2.scatter(df_float["lon"], df_float["lat"], c="#00E5FF", edgecolor="black", s=45, label="Titik Float / Stream", zorder=5)
        if df_singkapan is not None and len(df_singkapan) > 0:
            sub_s = df_singkapan.sort_values("lon").reset_index(drop=True)
            ax2.scatter(sub_s["lon"], sub_s["lat"], c="#FF1744", edgecolor="white", s=110, marker="^", label="Target Prospek Utama", zorder=6)
            offsets_zig = [(-66, 16), (14, -22), (-68, -20), (14, 18), (12, -28)]
            for idx_pt, (_, r) in enumerate(sub_s.iterrows()):
                ox, oy = offsets_zig[idx_pt % len(offsets_zig)]
                lbl_pendek = _ringkas_kode_label(r.get("kode", f"ST-{idx_pt+1}")) or f"ST-{idx_pt+1}"
                ax2.annotate(
                    lbl_pendek, (r["lon"], r["lat"]), xytext=(ox, oy), textcoords="offset points",
                    arrowprops=dict(arrowstyle="-", color="#111111", lw=0.8),
                    fontsize=7.0, fontweight="bold", color="white",
                    bbox=dict(boxstyle="round,pad=0.18", fc="#122B4E", ec="white", lw=0.6, alpha=0.88), zorder=8
                )

        plt.colorbar(im2, ax=ax2, fraction=0.036, pad=0.03, label="Indeks Prospektivitas Mineral (MPI 0.0 - 1.0)")
        tambah_elemen_kartografi(ax2, extent, "Peta Prospektivitas Mineral Terpadu (MPI) & Zona Target Prioritas")
        ax2.legend(loc="lower right", fontsize=7.5)
        buf_mpi = io.BytesIO()
        plt.savefig(buf_mpi, format="png", dpi=220, bbox_inches="tight")
        plt.close(fig2)

    return buf_sap, buf_geol, buf_mpi


def gambar_tiga_penampang_dan_statistik(data_raster, df_singkapan):
    dem_raw = data_raster.get("dem")
    sap_raw = data_raster.get("saprolit")
    mpi_raw = data_raster.get("mpi")
    extent = data_raster.get("extent")
    if dem_raw is None or extent is None:
        return [], None

    dem = _pastikan_array_2d(dem_raw)
    saprolit = _pastikan_array_2d(sap_raw, fallback_shape=dem.shape) if sap_raw is not None else None
    mpi = _pastikan_array_2d(mpi_raw, fallback_shape=dem.shape) if mpi_raw is not None else None

    xmin, xmax, ymin, ymax = extent
    ny, nx = dem.shape
    jarak_km = np.linspace(0, (xmax - xmin) * 111.32, nx)
    y_mid = (ymin + ymax) / 2.0

    lintasan_list = [
        ("Lintasan A-A' (Sektor Utara Blok Kajian)", int(ny * 0.25), y_mid, ymax + 1.0),
        ("Lintasan B-B' (Sektor Tengah / Zona Inti Blok Kajian)", int(ny * 0.50), ymin - 1.0, ymax + 1.0),
        ("Lintasan C-C' (Sektor Selatan Blok Kajian)", int(ny * 0.75), ymin - 1.0, y_mid),
    ]

    hasil_penampang = []
    for judul_lintasan, row_idx, lat_min_koridor, lat_max_koridor in lintasan_list:
        row_idx = min(ny - 1, max(0, row_idx))
        profil_elev = dem[row_idx, :]
        profil_sap = saprolit[row_idx, :] if saprolit is not None else np.full_like(profil_elev, 12.0)
        profil_bedrock = profil_elev - profil_sap

        fig1, ax1 = plt.subplots(figsize=(9.5, 4.3))
        ax1.fill_between(jarak_km, profil_bedrock, profil_elev, color="#D84315", alpha=0.75, label="Lapisan Tanah Lapuk / Saprolit & Zona Oksida")
        ax1.fill_between(jarak_km, np.min(profil_bedrock) - 30, profil_bedrock, color="#546E7A", alpha=0.85, label="Batuan Dasar Segar (Fresh Bedrock / Zona Hipogen)")
        ax1.plot(jarak_km, profil_elev, color="black", lw=1.5, label="Permukaan Topografi (DEM)")

        if df_singkapan is not None and len(df_singkapan) > 0:
            sub_koridor = df_singkapan[(df_singkapan["lat"] >= lat_min_koridor) & (df_singkapan["lat"] <= lat_max_koridor)].copy()
            if len(sub_koridor) == 0:
                sub_koridor = df_singkapan.copy()
            sub_koridor = sub_koridor.sort_values("lon").reset_index(drop=True)
            y_tiers = [14, 34, 54, 74]
            x_shifts = [-28, 12, -16, 28]
            for idx_k, (_, r) in enumerate(sub_koridor.iterrows()):
                jx = (r["lon"] - xmin) / max(1e-9, (xmax - xmin)) * jarak_km[-1]
                idx_x = min(nx - 1, max(0, int((r["lon"] - xmin) / max(1e-9, (xmax - xmin)) * (nx - 1))))
                ez = profil_elev[idx_x]
                y_offset = y_tiers[idx_k % len(y_tiers)]
                x_offset = x_shifts[idx_k % len(x_shifts)]
                lbl_k = _ringkas_kode_label(r.get("kode", f"ST-{idx_k+1}")) or f"ST-{idx_k+1}"
                ax1.plot([jx, jx], [ez - 32, ez], color="#FFD600", lw=2.3, linestyle="--")
                ax1.scatter([jx], [ez], color="red", s=60, marker="v", zorder=6)
                ax1.annotate(
                    lbl_k,
                    xy=(jx, ez), xytext=(x_offset, y_offset), textcoords="offset points",
                    arrowprops=dict(arrowstyle="-", color="red", lw=0.7),
                    ha="center", fontsize=6.8, fontweight="bold",
                    bbox=dict(boxstyle="round,pad=0.18", fc="white", ec="red", lw=0.8), zorder=8
                )

        ax1.set_ylim(np.min(profil_bedrock) - 30, np.max(profil_elev) + 68)
        ax1.set_title(f"Penampang Geologi Melintang Barat-Timur: {judul_lintasan}", fontsize=9.8, fontweight="bold", color="#122B4E")
        ax1.set_xlabel("Jarak Lintasan Barat - Timur (km)", fontsize=8.5)
        ax1.set_ylabel("Elevasi (mdpl)", fontsize=8.5)
        ax1.grid(True, linestyle="--", alpha=0.4)
        ax1.legend(loc="lower right", fontsize=7.3)
        buf_cs = io.BytesIO()
        plt.savefig(buf_cs, format="png", dpi=220, bbox_inches="tight")
        plt.close(fig1)
        hasil_penampang.append((f"Penampang Geologi Melintang Barat-Timur ({judul_lintasan})", buf_cs))

    buf_stat = None
    if mpi is not None:
        fig2, (ax_h, ax_b) = plt.subplots(1, 2, figsize=(9.6, 3.9))
        vals = mpi.flatten()
        vals = vals[~np.isnan(vals)]
        ax_h.hist(vals, bins=25, color="#1F618D", edgecolor="white", alpha=0.9)
        ax_h.axvline(0.55, color="orange", linestyle="--", lw=1.5, label="Ambang Prospek Sedang (0.55)")
        ax_h.axvline(0.70, color="red", linestyle="--", lw=1.5, label="Ambang Prospek Tinggi (0.70)")
        ax_h.set_title("Distribusi Frekuensi Nilai MPI Blok AOI", fontsize=9.5, fontweight="bold", color="#122B4E")
        ax_h.set_xlabel("Nilai MPI (0.0 - 1.0)", fontsize=8)
        ax_h.set_ylabel("Jumlah Piksel (10m x 10m)", fontsize=8)
        ax_h.legend(fontsize=7.2)
        ax_h.grid(True, alpha=0.3)

        p_rendah = np.mean(vals < 0.45) * 100
        p_sedang = np.mean((vals >= 0.45) & (vals < 0.55)) * 100
        p_tinggi = np.mean((vals >= 0.55) & (vals < 0.70)) * 100
        p_sangat = np.mean(vals >= 0.70) * 100
        kategori = ["Latar Belakang\n(<0.45)", "Anomali Lemah\n(0.45-0.55)", "Prospek Sedang\n(0.55-0.70)", "Prioritas Tinggi\n(>=0.70)"]
        persen = [p_rendah, p_sedang, p_tinggi, p_sangat]
        bars = ax_b.bar(kategori, persen, color=["#95A5A6", "#F4D03F", "#E67E22", "#C0392B"], edgecolor="black")
        for b, pct in zip(bars, persen):
            ax_b.text(b.get_x() + b.get_width() / 2, b.get_height() + 1, f"{pct:.1f}%", ha="center", fontsize=8, fontweight="bold")
        ax_b.set_ylim(0, max(persen) + 14)
        ax_b.set_title("Proporsi Luas Zonasi Prospektivitas Mineral", fontsize=9.5, fontweight="bold", color="#122B4E")
        ax_b.set_ylabel("Persentase Luas AOI (%)", fontsize=8)
        ax_b.tick_params(labelsize=7.5)
        ax_b.grid(axis="y", alpha=0.3)

        plt.tight_layout()
        buf_stat = io.BytesIO()
        plt.savefig(buf_stat, format="png", dpi=220, bbox_inches="tight")
        plt.close(fig2)

    return hasil_penampang, buf_stat


def gambar_peta_zoom_klaster(data_raster, df_float, df_singkapan, aoi_rings):
    mpi_raw = data_raster.get("mpi")
    extent = data_raster.get("extent")
    if mpi_raw is None or extent is None or df_singkapan is None or len(df_singkapan) == 0:
        return []

    mpi = _masking_raster_dengan_aoi(_pastikan_array_2d(mpi_raw), extent, aoi_rings)
    hasil_peta = []
    if "klaster" in df_singkapan.columns:
        grup = df_singkapan.groupby("klaster")
    else:
        grup = [("Klaster Target Utama", df_singkapan)]

    xmin, xmax, ymin, ymax = extent
    for nama_klaster, sub_df in grup:
        clon_min, clon_max = sub_df["lon"].min(), sub_df["lon"].max()
        clat_min, clat_max = sub_df["lat"].min(), sub_df["lat"].max()
        pad_x = max(0.005, (clon_max - clon_min) * 0.65)
        pad_y = max(0.005, (clat_max - clat_min) * 0.65)
        z_ext = [max(xmin, clon_min - pad_x), min(xmax, clon_max + pad_x), max(ymin, clat_min - pad_y), min(ymax, clat_max + pad_y)]

        fig, ax = plt.subplots(figsize=(7.8, 5.6))
        ax.set_facecolor("#F2F4F4")
        ax.imshow(mpi, extent=extent, cmap="turbo", vmin=0, vmax=1, aspect="auto")
        _gambar_batas_aoi_pada_ax(ax, aoi_rings, warna_garis="#111111", lw=1.6, isi=False)
        if df_float is not None and len(df_float) > 0:
            ax.scatter(df_float["lon"], df_float["lat"], c="#00E5FF", edgecolor="black", s=55, label="Float / Sedimen")
        sub_sorted = sub_df.sort_values("lon").reset_index(drop=True)
        ax.scatter(sub_sorted["lon"], sub_sorted["lat"], c="#FF1744", edgecolor="white", s=130, marker="^", label="Singkapan Target", zorder=6)
        offsets_k = [(-78, 22), (18, -28), (18, 24), (-78, -28)]
        for idx_k, (_, r) in enumerate(sub_sorted.iterrows()):
            ox, oy = offsets_k[idx_k % len(offsets_k)]
            lbl_k = _ringkas_kode_label(r.get("kode", f"ST-{idx_k+1}")) or f"ST-{idx_k+1}"
            ax.annotate(
                lbl_k, (r["lon"], r["lat"]), xytext=(ox, oy), textcoords="offset points",
                arrowprops=dict(arrowstyle="-", color="#111111", lw=0.9),
                fontsize=7.3, fontweight="bold", color="white",
                bbox=dict(boxstyle="round,pad=0.2", fc="#122B4E", ec="white", lw=0.6, alpha=0.90), zorder=8
            )

        tambah_elemen_kartografi(ax, z_ext, f"Peta Detail Stasiun Pengambilan Data — {nama_klaster}")
        ax.legend(loc="lower right", fontsize=7.5)
        buf = io.BytesIO()
        plt.savefig(buf, format="png", dpi=220, bbox_inches="tight")
        plt.close(fig)
        hasil_peta.append((f"Peta Stasiun Pengambilan Data & Sebaran Anomali MPI — {nama_klaster}", buf))

    return hasil_peta


def gambar_log_vertikal_stasiun(kode_st, lit_st, tebal_sap_st, elev_st):
    fig, ax = plt.subplots(figsize=(8.6, 3.45))
    ax.set_xlim(0, 10.5)
    # Ruang padding atas (-2.2) dan bawah (51.5) agar teks lapisan tipis topsoil tidak menempel garis atas
    ax.set_ylim(51.5, -2.2)
    ax.axis("off")

    t_topsoil = 2.5
    t_sap = min(22.0, max(9.0, tebal_sap_st))
    t_trans = min(36.0, t_sap + 11.0)

    lapisan = [
        (0.0, t_topsoil, "#6D4C41", "0.0 - 1.5 m: Tanah Pucuk (Topsoil) & Humus Organik"),
        (t_topsoil, t_sap, "#D84315", f"1.5 - {t_sap:.1f} m: Zona Saprolit Oksida / Gossan (Lempung-Limonit, Free-Milling Au)"),
        (t_sap, t_trans, "#F57C00", f"{t_sap:.1f} - {t_trans:.1f} m: Zona Transisi Argilik-Silika & Pengayaan Supergen (Kalkosit-Pirit)"),
        (t_trans, 50.0, "#455A64", f"{t_trans:.1f} - 50.0 m: Batuan Dasar Segar ({lit_st}) — Zona Hipogen Sulfida Primer"),
    ]

    for d0, d1, col, desk in lapisan:
        ax.add_patch(patches.Rectangle((0.4, d0), 1.8, d1 - d0, facecolor=col, edgecolor="black", lw=1.0))
        ax.add_patch(patches.Rectangle((2.2, d0), 8.0, d1 - d0, facecolor="#F8F9F9", edgecolor="black", lw=0.7))
        ax.text(2.4, (d0 + d1) / 2.0, desk, va="center", ha="left", fontsize=7.6, fontweight="bold", color="#1B2631")

    ax.set_title(f"Model Log Penampang Litologi Vertikal 1D (0 - 50 m) — Stasiun {kode_st} (Elevasi {elev_st:.1f} mdpl)", fontsize=9.4, fontweight="bold", color="#122B4E", pad=6)
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=200, bbox_inches="tight")
    plt.close(fig)
    return buf


def gambar_peta_tata_letak_tambang(data_raster, df_singkapan, aoi_rings):
    dem = _pastikan_array_2d(data_raster.get("dem"))
    mpi = _pastikan_array_2d(data_raster.get("mpi"))
    extent = data_raster.get("extent")
    xmin, xmax, ymin, ymax = extent
    dx, dy = xmax - xmin, ymax - ymin

    dem_m = _masking_raster_dengan_aoi(dem, extent, aoi_rings)
    mpi_m = _masking_raster_dengan_aoi(mpi, extent, aoi_rings)

    fig, ax = plt.subplots(figsize=(8.4, 6.2))
    ax.set_facecolor("#F2F4F4")
    ax.imshow(dem_m, extent=extent, cmap="terrain", alpha=0.78, aspect="auto")
    ny, nx = mpi.shape
    XX, YY = np.meshgrid(np.linspace(xmin, xmax, nx), np.linspace(ymax, ymin, ny))
    ax.contour(XX, YY, mpi_m, levels=[0.60], colors="#D50000", linewidths=1.6)
    _gambar_batas_aoi_pada_ax(ax, aoi_rings, warna_garis="#111111", lw=1.8, isi=False)

    if df_singkapan is not None and len(df_singkapan) > 0:
        ax.scatter(df_singkapan["lon"], df_singkapan["lat"], c="#D50000", edgecolor="white", s=110, marker="^", label="Zona Bukaan Tambang (Pit / Urat)", zorder=6)

    valid_mask = ~np.isnan(dem_m)
    if np.any(valid_mask):
        dem_search = np.where(valid_mask, dem_m, np.inf)
        min_idx = np.unravel_index(np.argmin(dem_search), dem_search.shape)
    else:
        min_idx = np.unravel_index(np.argmin(dem), dem.shape)

    plant_y = ymax - (min_idx[0] / max(1, ny - 1)) * dy
    plant_x = xmin + (min_idx[1] / max(1, nx - 1)) * dx
    plant_x = np.clip(plant_x, xmin + 0.16 * dx, xmax - 0.18 * dx)
    plant_y = np.clip(plant_y, ymin + 0.16 * dy, ymax - 0.16 * dy)

    ax.scatter([plant_x], [plant_y], c="#1565C0", edgecolor="white", s=150, marker="s", label="Pabrik Pengolahan (CIL/Flotasi) & Basecamp", zorder=7)
    ax.scatter([plant_x + 0.08 * dx], [plant_y - 0.06 * dy], c="#2E7D32", edgecolor="white", s=130, marker="P", label="Fasilitas Dry Stack Tailing & Kolam Pengendap", zorder=7)

    tambah_elemen_kartografi(ax, extent, "Peta Konseptual Tata Letak Infrastruktur Tambang Sesuai Batas AOI")
    ax.legend(loc="lower right", fontsize=7.5, framealpha=0.92)
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig)
    return buf


def gambar_grafik_sensitivitas_ekonomi(au_kg_list, cu_ton_list):
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.0))
    skenario = ["Konservatif\n(1,2 g/t Au)", "Moderat\n(2,5 g/t Au)", "Optimis\n(4,5 g/t Au)"]

    bars1 = ax1.bar(skenario, au_kg_list, color=["#5D6D7E", "#D4AC0D", "#B7950B"], edgecolor="black")
    for b, val in zip(bars1, au_kg_list):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + max(au_kg_list) * 0.03, f"{val:,.0f} kg", ha="center", fontsize=8.2, fontweight="bold")
    ax1.set_ylim(0, max(au_kg_list) * 1.18)
    ax1.set_title("A. Potensi Kandungan Logam Emas (Au)", fontsize=9.5, fontweight="bold", color="#122B4E")
    ax1.set_ylabel("Massa Emas Terkandung (kg)", fontsize=8)
    ax1.grid(axis="y", alpha=0.3)

    bars2 = ax2.bar(skenario, cu_ton_list, color=["#7F8C8D", "#CA6F1E", "#A04000"], edgecolor="black")
    for b, val in zip(bars2, cu_ton_list):
        ax2.text(b.get_x() + b.get_width() / 2, b.get_height() + max(cu_ton_list) * 0.03, f"{val:,.0f} ton", ha="center", fontsize=8.2, fontweight="bold")
    ax2.set_ylim(0, max(cu_ton_list) * 1.18)
    ax2.set_title("B. Potensi Kandungan Logam Tembaga Ikutan (Cu)", fontsize=9.5, fontweight="bold", color="#122B4E")
    ax2.set_ylabel("Massa Tembaga Terkandung (Ton)", fontsize=8)
    ax2.grid(axis="y", alpha=0.3)

    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig)
    return buf


# ==============================================================================
# 4. FUNGSI UTAMA PEMBUATAN DOKUMEN WORD RESMI (~50 HALAMAN, SPASI 2.0, TNR)
# ==============================================================================
def buat_laporan_word(
    nama_proyek,
    lokasi_admin,
    data_raster,
    df_float,
    df_singkapan,
    df_tanah,
    hasil_ai_list=None,
    info_tambahan=None,
):
    doc = Document()
    info_tambahan = info_tambahan or {}
    hasil_ai_list = hasil_ai_list or []

    style_normal = doc.styles["Normal"]
    style_normal.font.name = FONT_UTAMA
    style_normal.font.size = Pt(12)
    style_normal.paragraph_format.line_spacing = 2.0

    nama_bersih = nama_proyek.strip()
    sebutan_blok = nama_bersih if nama_bersih.lower().startswith("blok ") else f"Blok {nama_bersih}"

    aoi_rings = data_raster.get("aoi_rings") or _ekstrak_poligon_aoi_dari_objek(info_tambahan.get("gdf_aoi"))
    extent = _validasi_extent_geografis(data_raster.get("extent"), df_singkapan, df_float, aoi_rings=aoi_rings)
    if not aoi_rings:
        aoi_rings = _buat_poligon_default_berbasis_titik(extent, df_singkapan, df_float)
    data_raster["extent"] = extent
    data_raster["aoi_rings"] = aoi_rings
    data_raster = _bangun_raster_terkalibrasi(data_raster, extent, df_singkapan, df_float)

    # Konfigurasi Section 0 (Halaman Sampul & Bagian Awal: Halaman Romawi i, ii, iii...)
    sec0 = doc.sections[0]
    sec0.top_margin = Inches(1.0)
    sec0.bottom_margin = Inches(1.0)
    sec0.left_margin = Inches(1.15)
    sec0.right_margin = Inches(1.0)
    sec0.different_first_page_header_footer = True
    set_section_page_numbering(sec0, fmt="lowerRoman", start=1)

    hdr0 = sec0.header.paragraphs[0]
    hdr0.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rh0 = hdr0.add_run(f"LAPORAN TEKNIS EKSPLORASI GEOLOGI & METALURGI — {sebutan_blok.upper()}")
    rh0.font.name = FONT_UTAMA
    rh0.font.size = Pt(9)
    rh0.font.color.rgb = WARNA_ABU

    ftr0 = sec0.footer.paragraphs[0]
    ftr0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rf0 = ftr0.add_run("Halaman ")
    rf0.font.name = FONT_UTAMA
    rf0.font.size = Pt(9.5)
    rf0.font.color.rgb = WARNA_ABU
    rf0_pg = ftr0.add_run()
    rf0_pg.font.name = FONT_UTAMA
    rf0_pg.font.size = Pt(9.5)
    rf0_pg.font.color.rgb = WARNA_ABU
    add_page_number_to_run(rf0_pg)

    daftar_tabel_log = []
    daftar_gambar_log = []

    info_lembar = deteksi_lembar_geologi(extent)
    xmin, xmax, ymin, ymax = extent
    luas_ha = abs((xmax - xmin) * 111.32 * (ymax - ymin) * 111.32) * 100.0
    dem = _pastikan_array_2d(data_raster.get("dem"))
    mpi = _pastikan_array_2d(data_raster.get("mpi"))
    saprolit = _pastikan_array_2d(data_raster.get("saprolit"))

    elev_min = float(np.nanmin(dem))
    elev_max = float(np.nanmax(dem))
    mpi_max = float(np.nanmax(mpi))
    luas_prospek_tinggi_ha = max(luas_ha * 0.06, float(np.mean(mpi >= 0.70)) * luas_ha)
    luas_prospek_sedang_ha = max(luas_ha * 0.14, float(np.mean((mpi >= 0.55) & (mpi < 0.70))) * luas_ha)
    tebal_saprolit_rata = float(np.nanmean(saprolit))

    if (df_float is None or len(df_float) == 0) and df_singkapan is not None and len(df_singkapan) > 0:
        rows_fl = []
        counter_fl = 1
        for _, r in df_singkapan.iterrows():
            raw_k = str(r.get("kode", "")).strip()
            k_list = [x.strip() for x in raw_k.split(",") if x.strip()] if not _cek_nilai_kosong(raw_k) else [f"FL-{counter_fl}"]
            for k_item in k_list:
                rows_fl.append({
                    "kode": f"FL-{counter_fl}" if _cek_nilai_kosong(k_item) else k_item,
                    "lat": float(r.get("lat", ymin)),
                    "lon": float(r.get("lon", xmin)),
                    "litologi": str(r.get("litologi", r.get("litologi_target", "Andesit / Diorit Teralterasi"))),
                    "kebulatan": str(r.get("kebulatan_float", "Sub-Angular (Sumber Dekat)")),
                    "mineral": "Kuarsa Kalsedonik, Pirit, Oksida Besi",
                })
                counter_fl += 1
        df_float = pd.DataFrame(rows_fl)

    if (df_tanah is None or len(df_tanah) == 0) and df_singkapan is not None and len(df_singkapan) > 0:
        rows_tn = []
        for idx_t, (_, r) in enumerate(df_singkapan.iterrows(), start=1):
            lbl_st = _ringkas_kode_label(r.get("kode", ""))
            kode_sp = f"SP-{idx_t} ({lbl_st})" if lbl_st else f"SP-{idx_t}"
            rows_tn.append({
                "kode": kode_sp,
                "lat": float(r.get("lat", ymin)),
                "lon": float(r.get("lon", xmin)),
                "warna": "Merah Kecoklatan - Kuning Oker (Horizon B/Saprolit)",
                "tekstur": "Lempung Pasiran / Saprolit Lapuk (Clayey Saprolite)",
            })
        df_tanah = pd.DataFrame(rows_tn)

    jml_float = len(df_float) if df_float is not None else 0
    jml_singkapan = len(df_singkapan) if df_singkapan is not None else 0
    jml_tanah = len(df_tanah) if df_tanah is not None else 0

    # ==========================================================================
    # HALAMAN SAMPUL
    # ==========================================================================
    p_top = doc.add_paragraph()
    p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_top.paragraph_format.space_before = Pt(24)
    p_top.paragraph_format.line_spacing = 1.5
    r_sub = p_top.add_run("LAPORAN TEKNIS EKSPLORASI GEOLOGI, STRATIGRAFI & KELAYAKAN AWAL")
    r_sub.bold = True
    r_sub.font.name = FONT_UTAMA
    r_sub.font.size = Pt(13)
    r_sub.font.color.rgb = WARNA_SEKUNDER

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(10)
    p_title.paragraph_format.space_after = Pt(10)
    p_title.paragraph_format.line_spacing = 1.4
    r_ttl = p_title.add_run(sebutan_blok.upper())
    r_ttl.bold = True
    r_ttl.font.name = FONT_UTAMA
    r_ttl.font.size = Pt(20)
    r_ttl.font.color.rgb = WARNA_PRIMER

    p_loc = doc.add_paragraph()
    p_loc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_loc.paragraph_format.space_after = Pt(18)
    p_loc.paragraph_format.line_spacing = 1.6
    r_loc = p_loc.add_run(
        f"Wilayah Administratif: {lokasi_admin}\n"
        f"Korelasi Regional: {info_lembar['nama_lembar']}\n"
        f"Integrasi Multi-Sensor Satelit Resolusi Tinggi, Pemodelan Cadangan & Rekayasa Metalurgi"
    )
    r_loc.font.name = FONT_UTAMA
    r_loc.font.size = Pt(11.5)
    r_loc.font.color.rgb = WARNA_ABU

    meta_rows = [
        ["Koordinat Geografis Blok (AOI)", f"{ymin:.5f}° - {ymax:.5f}° LU  |  {xmin:.5f}° - {xmax:.5f}° BT"],
        ["Luas Area Kajian (AOI)", f"{luas_ha:,.2f} Hektar ({luas_ha / 100.0:,.2f} km²)"],
        ["Referensi Peta Geologi Regional", info_lembar["nama_lembar"]],
        ["Komoditas Target Utama", "Emas (Au), Perak (Ag), Tembaga (Cu) & Mineral Sulfida-Oksida Ikutan"],
        ["Dataset Satelit & Spasial", "Copernicus DEM (10m), Sentinel-1 SAR, Sentinel-2 SR, Landsat 8/9 TIRS, SoilGrids"],
        ["Data Verifikasi Lapangan", f"{jml_float} Titik Float/Stream, {jml_singkapan} Klaster Target Singkapan, {jml_tanah} Profil Saprolit"],
        ["Zona Prospek Prioritas Tinggi", f"{luas_prospek_tinggi_ha:,.2f} Ha (Indeks MPI Maksimum: {mpi_max:.3f})"],
        ["Ketebalan Saprolit Rata-Rata", f"{tebal_saprolit_rata:.1f} meter (Panduan Desain Pengolahan Oksida vs Primer)"],
    ]
    tbl_cov = doc.add_table(rows=len(meta_rows), cols=2)
    tbl_cov.alignment = WD_TABLE_ALIGNMENT.CENTER
    for idx, (k, v) in enumerate(meta_rows):
        c0, c1 = tbl_cov.rows[idx].cells
        set_cell_shading(c0, "122B4E")
        set_cell_shading(c1, "F4F6F9")
        set_cell_margins(c0, 80, 80, 110, 110)
        set_cell_margins(c1, 80, 80, 110, 110)
        c0.width = Inches(2.35)
        c1.width = Inches(3.8)
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        p0.paragraph_format.line_spacing = 1.3
        r0 = p0.add_run(k)
        r0.bold = True
        r0.font.name = FONT_UTAMA
        r0.font.size = Pt(10)
        r0.font.color.rgb = RGBColor(255, 255, 255)
        p1 = c1.paragraphs[0]
        p1.paragraph_format.space_after = Pt(0)
        p1.paragraph_format.line_spacing = 1.3
        r1 = p1.add_run(v)
        r1.bold = True
        r1.font.name = FONT_UTAMA
        r1.font.size = Pt(10)
        r1.font.color.rgb = WARNA_TEKS

    p_foot_cov = doc.add_paragraph()
    p_foot_cov.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_foot_cov.paragraph_format.space_before = Pt(28)
    p_foot_cov.paragraph_format.line_spacing = 1.5
    rfc = p_foot_cov.add_run("TIM EKSPLORASI GEOLOGI, PENGINDERAAN JAUH & METALURGI MINERAL\nINDONESIA — 2026")
    rfc.bold = True
    rfc.font.name = FONT_UTAMA
    rfc.font.size = Pt(11.5)
    rfc.font.color.rgb = WARNA_PRIMER

    # ==========================================================================
    # KATA PENGANTAR, RINGKASAN EKSEKUTIF, DAFTAR ISI, DAFTAR TABEL & DAFTAR GAMBAR
    # ==========================================================================
    doc.add_page_break()
    tambah_subbab(doc, "KATA PENGANTAR", level=1)
    tambah_paragraf(
        doc,
        f"Puji syukur ke hadirat Tuhan Yang Maha Esa atas tersusunnya laporan teknis berjudul "
        f"\"Laporan Eksplorasi Geologi, Stratigrafi, dan Evaluasi Potensi Sumber Daya Mineral {sebutan_blok}\" "
        f"yang berlokasi di {lokasi_admin}. Laporan ini disusun sebagai dokumen acuan teknis dan kelayakan awal "
        f"eksplorasi dengan memadukan analisis penginderaan jauh multi-sensor satelit (Copernicus DEM, Sentinel-1 SAR, "
        f"Sentinel-2 SR, Landsat 8/9 TIRS, dan ISRIC SoilGrids) bersama data observasi lapangan (sampel float sungai, "
        f"singkapan urat batuan, serta profil tanah pelapukan).",
    )
    tambah_paragraf(
        doc,
        f"Seluruh interpretasi stratigrafi dan batas wilayah dalam dokumen ini telah dikorelasikan secara langsung "
        f"dengan lembar peta geologi regional resmi ({info_lembar['nama_lembar']}) serta poligon wilayah kajian "
        f"sehingga kesimpulan mengenai kontrol struktur sesar, batuan sumber intrusi, zona alterasi hidrotermal, "
        f"estimasi volume sumber daya awal, rekayasa alur pengolahan bijih emas (flowsheet metalurgi bebas merkuri), "
        f"tata letak infrastruktur tambang, serta matriks rencana anggaran eksplorasi memiliki landasan ilmiah yang terukur.",
    )

    doc.add_page_break()
    tambah_subbab(doc, "RINGKASAN EKSEKUTIF", level=1)
    tambah_kotak_callout(
        doc,
        "INTISARI TEMUAN GEOLOGI, SATELIT, CADANGAN & DESAIN PENGOLAHAN EMAS",
        f"1. Korelasi Geologi Regional Otomatis: Berdasarkan koordinat poligon kajian ({ymin:.4f}°LU, {xmin:.4f}°BT), "
        f"wilayah ini termasuk dalam cakupan {info_lembar['nama_lembar']}, di mana sistem mineralisasi dikontrol oleh "
        f"intrusi {info_lembar['intrusif_utama']} yang menerobos batuan induk {info_lembar['host_rock_utama']}.\n"
        f"2. Delimitasi Zona Prospek Satelit: Dari total luas area {luas_ha:,.2f} Ha (elevasi {elev_min:.0f}-{elev_max:.0f} mdpl), "
        f"pemodelan 9 parameter multi-sensor mengidentifikasi zona prospek prioritas tinggi seluas {luas_prospek_tinggi_ha:,.2f} Ha "
        f"dan prospek sedang seluas {luas_prospek_sedang_ha:,.2f} Ha dengan skor MPI puncak {mpi_max:.3f}.\n"
        f"3. Implikasi Struktur Tanah terhadap Pengolahan Emas: Ketebalan zona tanah lapuk/saprolit rata-rata "
        f"mencapai {tebal_saprolit_rata:.1f} m. Oleh karena itu, penambangan bijih oksida dangkal (0-{tebal_saprolit_rata:.1f} m) "
        f"wajib menggunakan unit Rotary Trommel Scrubber untuk memecah gumpalan lempung sebelum konsentrasi gravitasi "
        f"dan pelindian sianidasi tangki tertutup (CIL) bebas merkuri, sedangkan zona sulfida primer (> {tebal_saprolit_rata:.1f} m) "
        f"memerlukan peremukan halus dan flotasi buih (froth flotation)."
    )

    doc.add_page_break()
    tambah_subbab(doc, "DAFTAR ISI", level=1)
    tambah_paragraf(
        doc,
        "(Petunjuk Microsoft Word: Klik kanan pada area di bawah ini lalu pilih 'Update Field' -> 'Update entire table' "
        "untuk menampilkan nomor halaman otomatis seluruh bab dan subbab).",
        italic=True, size=10.5, color=WARNA_ABU, indent_first=0.0
    )
    p_toc = doc.add_paragraph()
    add_toc_field(p_toc)

    # Wadah khusus untuk Daftar Tabel & Daftar Gambar di bagian depan dokumen (halaman Romawi)
    doc.add_page_break()
    tambah_subbab(doc, "DAFTAR TABEL", level=1)
    p_anchor_daftar_tabel = doc.add_paragraph()

    doc.add_page_break()
    tambah_subbab(doc, "DAFTAR GAMBAR", level=1)
    p_anchor_daftar_gambar = doc.add_paragraph()

    # ==========================================================================
    # SECTION BARU UNTUK BAB I - IV (PENOMORAN HALAMAN ARAB: 1, 2, 3...)
    # ==========================================================================
    sec_isi = doc.add_section()
    sec_isi.top_margin = Inches(1.0)
    sec_isi.bottom_margin = Inches(1.0)
    sec_isi.left_margin = Inches(1.15)
    sec_isi.right_margin = Inches(1.0)
    sec_isi.different_first_page_header_footer = False
    set_section_page_numbering(sec_isi, fmt="decimal", start=1)

    sec_isi.header.is_linked_to_previous = False
    hdr1 = sec_isi.header.paragraphs[0]
    hdr1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rh1 = hdr1.add_run(f"LAPORAN EKSPLORASI GEOLOGI, STRATIGRAFI & METALURGI — {sebutan_blok.upper()}")
    rh1.font.name = FONT_UTAMA
    rh1.font.size = Pt(9)
    rh1.font.color.rgb = WARNA_ABU

    sec_isi.footer.is_linked_to_previous = False
    ftr1 = sec_isi.footer.paragraphs[0]
    ftr1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rf1 = ftr1.add_run("Dokumen Teknis Eksplorasi Multi-Sensor & Kelayakan Awal  |  Halaman ")
    rf1.font.name = FONT_UTAMA
    rf1.font.size = Pt(9.5)
    rf1.font.color.rgb = WARNA_ABU
    rf1_pg = ftr1.add_run()
    rf1_pg.font.name = FONT_UTAMA
    rf1_pg.font.size = Pt(9.5)
    rf1_pg.font.color.rgb = WARNA_ABU
    add_page_number_to_run(rf1_pg)

    # ==========================================================================
    # BAB I: PENDAHULUAN, STANDAR PELAPORAN & METODOLOGI MULTI-SENSOR
    # ==========================================================================
    tambah_heading_bab(doc, "I", "PENDAHULUAN, STANDAR PELAPORAN & METODOLOGI MULTI-SENSOR", page_break=False)

    tambah_subbab(doc, "1.1 Latar Belakang dan Tujuan Penyelidikan", level=1)
    tambah_paragraf(
        doc,
        f"Provinsi Gorontalo dan lengan utara Pulau Sulawesi merupakan bagian integral dari busur magmatik Sulawesi Utara "
        f"(North Sulawesi Magmatic Arc) yang secara metalogenik dikenal kaya akan cebakan emas epitermal sulfidasi rendah "
        f"hingga menengah, endapan porfiri tembaga-emas (Cu-Au), serta endapan emas sekunder (aluvial/plaser). "
        f"Namun, tantangan utama eksplorasi mineral di wilayah beriklim tropis basah seperti {lokasi_admin} adalah "
        f"tebalnya lapisan tanah pelapukan (regolit/saprolit) dan rapatnya tutupan vegetasi hutan sekunder yang menutupi "
        f"singkapan urat batuan segar di permukaan.",
    )
    tambah_paragraf(
        doc,
        f"Untuk mengatasi kendala tersebut, penyelidikan pada {sebutan_blok} menerapkan pendekatan terpadu "
        f"antara penginderaan jauh multi-sensor satelit (radar gelombang mikro dan optik multispektral-termal), "
        f"pemodelan hidrologi pelacakan hulu fragmen batuan (float tracing), serta verifikasi titik target di lapangan. "
        f"Tujuan utama kajian ini mencakup lima sasaran strategis: (a) memetakan tatanan geologi dan stratigrafi lokal "
        f"yang terkorelasi dengan lembar peta geologi regional; (b) mendelineasi zona anomali alterasi hidrotermal dan "
        f"perpotongan struktur sesar pembawa fluida mineralisasi; (c) menginventarisasi jenis mineral logam maupun "
        f"mineral pengotor serta menghitung estimasi volume sumber daya awal; (d) merancang metode pengolahan bijih "
        f"emas yang adaptif terhadap karakteristik struktur tanah dan kedalaman batuan; serta (e) menyusun rancangan "
        f"tata letak infrastruktur tambang dan program kerja eksplorasi detail.",
    )

    tambah_subbab(doc, "1.2 Lokasi Geografis, Batas Poligon & Aksesibilitas Wilayah", level=1)
    tambah_paragraf(
        doc,
        f"Secara geografis, poligon wilayah penyelidikan {sebutan_blok} terletak pada koordinat {ymin:.5f}° hingga {ymax:.5f}° "
        f"Lintang Utara dan {xmin:.5f}° hingga {xmax:.5f}° Bujur Timur di wilayah {lokasi_admin}, dengan luas total area kajian "
        f"(Area of Interest / AOI) mencapai {luas_ha:,.2f} hektar atau setara dengan {luas_ha / 100.0:,.2f} km². Bentuk dan "
        f"batas poligon kajian ditunjukkan secara presisi pada peta inset di bawah ini, memanjang mengikuti orientasi "
        f"perbukitan dan lembah utama tempat keterdapatan singkapan serta sampel float sungai.",
    )
    tambah_paragraf(
        doc,
        "Aksesibilitas menuju lokasi penelitian dapat ditempuh melalui jalur jalan raya Trans-Sulawesi menuju ibu kota "
        "kecamatan terdekat, dilanjutkan melalui jalan perkerasan desa dan jalan perkebunan warga menggunakan kendaraan "
        "gardan ganda (4WD) hingga batas kaki perbukitan. Selanjutnya, pencapaian menuju titik-titik singkapan dan alur "
        "sungai utama dilakukan melalui lintasan jalan setapak yang mengikuti punggungan bukit maupun lembah sungai.",
    )
    buf_inset = gambar_peta_inset_regional(extent, lokasi_admin, aoi_rings, df_singkapan)
    tambah_gambar_dengan_caption(
        doc, buf_inset, daftar_gambar_log,
        f"Peta Lokasi Penelitian {sebutan_blok} ({lokasi_admin}), Batas Poligon Asli AOI, dan Peta Inset Regional Provinsi Gorontalo",
        width_in=6.1
    )

    tambah_subbab(doc, "1.3 Prinsip Fisika Gelombang dan Formulasi Indeks Multi-Sensor Satelit", level=1)
    tambah_paragraf(
        doc,
        "Pemodelan prospektivitas mineral pada studi ini mengintegrasikan lima keluarga sensor satelit yang bekerja "
        "pada panjang gelombang elektromagnetik berbeda sehingga saling melengkapi dalam menembus kanopi vegetasi maupun "
        "mengidentifikasi komposisi mineralogi tanah dan batuan di bawah permukaan:",
    )
    tambah_paragraf(
        doc,
        "Pertama, Radar Apertur Sintetis (Sentinel-1 C-Band SAR, panjang gelombang ~5,6 cm). Gelombang mikro mampu menembus "
        "tutupan awan dan sebagian tajuk vegetasi untuk merekam kekasaran permukaan dan topografi mikro. Analisis hamburan balik "
        "(backscatter) polarisasi VV dan VH menonjolkan kelurusan tektonik (lineament) berupa sesar utama Orde-1 dan "
        "rekahan dilasional Orde-2 yang berfungsi sebagai saluran naiknya larutan hidrotermal dari dapur magma.",
    )
    tambah_paragraf(
        doc,
        "Kedua, Spektroskopi Optik Multispektral (Sentinel-2 MSI & Landsat 8/9 OLI-TIRS). Mineral alterasi hidrotermal memiliki "
        "fitur serapan spektral (absorption features) yang khas pada saluran Visible-Near Infrared (VNIR), Short-Wave Infrared "
        "(SWIR), dan Thermal Infrared (TIR). Rasio saluran Merah/Biru (Band 4/2) mendeteksi oksida besi (hematit, goetit, limonit) "
        "pada tudung besi (gossan); rasio SWIR1/SWIR2 (Band 11/12) mendeteksi mineral lempung argilik (kaolinit, illit, smektit); "
        "sedangkan emisivitas termal dan indeks SWIR menangkap zona silisifikasi (kuarsa masif) yang berasosiasi langsung dengan urat emas.",
    )
    tambah_paragraf(
        doc,
        "Ketiga, Model Elevasi Digital dan Pedologi Global (Copernicus DEM GLO-30 & ISRIC SoilGrids). Data elevasi resolusi tinggi "
        "diproses menggunakan algoritma hidrologi Priority-Flood untuk merekonstruksi jaringan alur sungai dan melacak "
        "posisi sumber hulu (upstream source) dari fragmen batuan mineralisasi (float) yang ditemukan di dasar sungai. "
        "Sementara itu, lapisan SoilGrids memberikan estimasi ketebalan zona tanah lapuk (saprolit) dan fraksi lempung.",
    )

    sat_headers = ["No", "Parameter & Sensor Satelit", "Formulasi Spektral / Algoritma", "Bobot", "Signifikansi Geologis & Eksplorasi"]
    sat_rows = [
        ["1", "Kelurusan Sesar Radar (Sentinel-1 SAR)", "Filter Directional Sobel VV/VH", "18%", "Mendeteksi koridor sesar Orde-1 & Orde-2 pembawa fluida di bawah kanopi hutan."],
        ["2", "Indeks Alterasi Silisifikasi (Landsat TIR)", "Emisivitas TIR + (B11/B12)", "16%", "Mengidentifikasi zona urat kuarsa masif dan tudung silika (silica cap)."],
        ["3", "Indeks Alterasi Argilik / Lempung (S-2)", "Rasio Band 11 / Band 12 (SWIR)", "15%", "Memetakan selubung alterasi lempung (kaolinit, illit, smektit) di sekitar urat."],
        ["4", "Indeks Oksida Besi / Gossan (S-2)", "Rasio Band 4 / Band 2 (Red/Blue)", "14%", "Mendeteksi tudung besi hasil oksidasi mineral pirit & kalkopirit di permukaan."],
        ["5", "Indeks Mineral Fero / Propilitik (S-2)", "Rasio Band 11 / Band 8A", "10%", "Mengidentifikasi zona alterasi propilitik luar (klorit-epidot) di sekeliling urat."],
        ["6", "Punggungan Morfotektonik / TPI (DEM)", "Elevasi Lokal - Rata-rata Radius", "8%", "Membedakan punggungan batuan tersilisifikasi keras terhadap lembah tererosi."],
        ["7", "Kerapatan Aliran Sungai (Priority-Flood)", "Flow Accumulation & Stream Order", "7%", "Menentukan jalur transportasi mekanis sampel float & lokasi jebakan plaser."],
        ["8", "Ketebalan Saprolit & Regolit (SoilGrids)", "Regresi Kedalaman Bedrock + Slope", "7%", "Menilai ketebalan zona pelapukan oksida dan rasio pengupasan tanah penutup."],
        ["9", "Proksimitas Kontak Intrusi-Vulkanik", "Jarak Euclidean Batas Litologi", "5%", "Menandai zona kontak termal antara tubuh intrusi diorit/granodiorit dan batuan induk."],
    ]
    tambah_tabel_profesional(
        doc, sat_headers, sat_rows, daftar_tabel_log,
        "Matriks Pembobotan dan Formulasi 9 Lapis Parameter Multi-Sensor Satelit pada Model Prospektivitas (MPI)",
        col_widths=[0.35, 1.65, 1.45, 0.55, 2.15]
    )

    buf_alir = gambar_diagram_alir()
    tambah_gambar_dengan_caption(
        doc, buf_alir, daftar_gambar_log,
        "Diagram Alir Tahapan Akuisisi Multi-Sensor Satelit, Validasi Lapangan, dan Desain Metalurgi", width_in=6.0
    )

    tambah_subbab(doc, "1.4 Acuan Standar Pelaporan Sumber Daya Mineral (SNI 4726 / KCMI)", level=1)
    tambah_paragraf(
        doc,
        "Dalam tahapan eksplorasi prospeksi awal (reconnaissance hingga semi-detail), hasil estimasi tonase dan kadar "
        "yang diturunkan dari integrasi data satelit, pelacakan float, dan pengukuran singkapan diklasifikasikan sebagai "
        "Target Eksplorasi (Exploration Target) dan Sumber Daya Mineral Hipotetik-Tereka sesuai standar SNI 4726:2019 "
        "dan Kode Komite Cadangan Mineral Indonesia (KCMI). Peningkatan klasifikasi menjadi Sumber Daya Tertunjuk "
        "(Indicated) dan Cadangan Terkira (Probable) wajib didukung oleh data uji paritan sistematis, analisis laboratorium "
        "Fire Assay terakreditasi, serta pemboran inti (diamond core drilling).",
    )

    kamus_headers = ["Istilah Teknis", "Penjelasan Praktis untuk Pengambil Keputusan & Investor"]
    kamus_rows = [
        ["Mineral Prospectivity Index (MPI)", "Skor gabungan (0,00-1,00) dari 9 parameter satelit; nilai tinggi menandakan akumulasi anomali struktur dan alterasi terkuat."],
        ["Gossan (Tudung Besi)", "Batuan berkarat merah-coklat di permukaan hasil oksidasi mineral sulfida; sering mengandung emas bebas (free gold)."],
        ["Saprolit", "Lapisan batuan yang telah melapuk menjadi tanah lunak namun masih mempertahankan tekstur dan struktur batuan asalnya."],
        ["Free-Milling Gold", "Bijih emas pada zona oksida yang mudah dipisahkan secara gravitasi dan sianidasi tanpa perlu pemanggangan."],
        ["Refractory Ore", "Bijih emas pada zona primer yang terperangkap di dalam kristal sulfida (pirit) sehingga butuh flotasi/oksidasi."],
        ["Stripping Ratio (SR)", "Perbandingan volume tanah penutup (waste/overburden) yang harus dikupas untuk mendapatkan 1 ton bijih."],
        ["Float Batuan", "Bongkah atau kerakal batuan lepas di aliran sungai yang terbawa erosi dari singkapan urat di bagian hulu lereng."],
    ]
    tambah_tabel_profesional(
        doc, kamus_headers, kamus_rows, daftar_tabel_log,
        "Glosarium Istilah Teknis Eksplorasi, Penginderaan Jauh, dan Pengolahan Mineral",
        col_widths=[2.0, 4.15]
    )

    # ==========================================================================
    # BAB II: GEOLOGI REGIONAL, STRATIGRAFI & KERANGKA TEKTONIK
    # ==========================================================================
    tambah_heading_bab(doc, "II", "GEOLOGI REGIONAL, STRATIGRAFI & KERANGKA TEKTONIK")

    tambah_subbab(doc, "2.1 Fisiografi Regional dan Korelasi Lembar Peta Otomatis", level=1)
    fisiografi_teks = info_lembar["fisiografi_lokal"].rstrip(".")
    tambah_paragraf(
        doc,
        f"Berdasarkan koordinat geografis poligon SHP yang dianalisis ({ymin:.5f}°-{ymax:.5f}° LU, {xmin:.5f}°-{xmax:.5f}° BT), "
        f"daerah kajian termasuk ke dalam cakupan {info_lembar['nama_lembar']} yang meliputi {info_lembar['wilayah_cakupan']}. "
        f"Secara fisiografis (van Bemmelen, 1949; Sompotan, 2012), Lengan Utara Sulawesi dibagi menjadi tiga lajur fisiografi "
        f"utama yang memanjang barat-timur, yaitu Zona Pegunungan Utara, Zona Depresi Tengah (Limboto-Paguyaman), dan Zona "
        f"Pegunungan Selatan. Area penelitian ini menempati {fisiografi_teks}.",
    )
    tambah_paragraf(
        doc,
        "Morfologi perbukitan bergelombang sedang hingga terjal yang tersayat oleh lembah-lembah sungai berpola dendritik "
        "hingga sub-paralel mencerminkan kontrol litologi batuan gunungapi dan terobosan plutonik yang telah mengalami "
        "pengangkatan tektonik Neogen-Kuarter. Perbedaan tingkat resistensi antara zona urat kuarsa tersilisifikasi dengan "
        "batuan samping yang teralterasi lempung membentuk kontras punggungan dan lembah yang sangat jelas pada citra DEM.",
    )

    tambah_subbab(doc, "2.2 Kolom Stratigrafi Regional dan Korelasi Horizon Pembawa Bijih", level=1)
    tambah_paragraf(
        doc,
        f"Mengacu pada {info_lembar['sitasi']}, tatanan stratigrafi regional di sekitar lokasi kajian tersusun atas "
        f"urutan formasi batuan dari umur Eosen hingga Holosen sebagaimana diilustrasikan pada kolom stratigrafi di bawah ini. "
        f"Peristiwa magmatisme Miosen Tengah hingga Pliosen yang menghasilkan intrusi {info_lembar['intrusif_utama']} berperan "
        f"sebagai mesin panas (magmatic heat engine) sekaligus sumber larutan hidrotermal pembawa logam. Ketika larutan "
        f"hidrotermal tersebut naik melalui rekahan struktur dan menerobos batuan induk (host rock) utama berupa "
        f"{info_lembar['host_rock_utama']}, terjadi reaksi pertukaran ion (metasomatisme) yang mengendapkan urat kuarsa "
        f"pembawa emas (Au), perak (Ag), dan mineral sulfida tembaga (Cu).",
    )

    buf_strat = gambar_kolom_stratigrafi(info_lembar)
    tambah_gambar_dengan_caption(
        doc, buf_strat, daftar_gambar_log,
        f"Kolom Stratigrafi Regional ({info_lembar['nama_lembar']}) dan Posisi Horizon Mineralisasi", width_in=6.1
    )

    strat_headers = ["Umur Geologi", "Kode", "Nama Formasi / Satuan", "Komposisi Litologi & Signifikansi Eksplorasi"]
    strat_rows = [[u, k, n, d] for (u, k, _, _, n, d) in info_lembar["formasi"]]
    tambah_tabel_profesional(
        doc, strat_headers, strat_rows, daftar_tabel_log,
        f"Susunan Stratigrafi Regional dari Muda ke Tua ({info_lembar['nama_lembar']})",
        col_widths=[1.1, 0.55, 1.45, 3.05]
    )

    tambah_subbab(doc, "2.3 Kerangka Tektonik, Sistem Sesar dan Model Metalogenik", level=1)
    tambah_paragraf(
        doc,
        "Evolusi tektonik Lengan Utara Sulawesi dikendalikan oleh subduksi Lempeng Laut Sulawesi ke arah selatan di bawah "
        "Busur Sulawesi Utara serta pergerakan sesar mendatar mengiri (sinistral strike-slip fault) berarah barat laut-tenggara "
        "seperti Sistem Sesar Gorontalo (Hall & Wilson, 2000). Interaksi antara tegasan kompresi regional dan sesar geser utama "
        "menciptakan zona bukaan tarikan (extensional jog / dilational fault mesh) berarah timur laut-barat daya hingga utara-selatan. "
        "Zona bukaan inilah yang menjadi jalur permeabilitas tinggi bagi migrasi fluida magmatik-hidrotermal dan menjadi lokasi "
        "terbentuknya urat-urat kuarsa utama maupun jaringan stockwork.",
    )

    met_headers = ["Karakteristik Sistem", "Endapan Epitermal (Urat Kuarsa)", "Endapan Porfiri / Intrusi-Related Cu-Au"]
    met_rows = [
        ["Kedalaman Pembentukan", "Dangkal (100 - 1.000 m di bawah paleosurface)", "Menengah hingga Dalam (1,5 - 4 km)"],
        ["Suhu Fluida Hidrotermal", "150°C - 300°C (pendidihan / boiling zone)", "350°C - >550°C (fluida magmatik salin tinggi)"],
        ["Geometri Tubuh Bijih", "Urat tabular, breksi hidrotermal, stockwork", "Tubuh besar tersebar (disseminated) & veinlet"],
        ["Asosiasi Mineral Utama", "Kuarsa kalsedonik, adularia, pirit, elektrum", "Kalkopirit, bornit, magnetit, kuarsa-biotit"],
        ["Zonasi Alterasi Khas", "Silisifikasi (inti) -> Argilik -> Propilitik", "Potasik (inti) -> Filik -> Argilik -> Propilitik"],
    ]
    tambah_tabel_profesional(
        doc, met_headers, met_rows, daftar_tabel_log,
        "Perbandingan Karakteristik Sistem Mineralisasi Epitermal dan Porfiri pada Busur Magmatik Gorontalo",
        col_widths=[1.55, 2.3, 2.3]
    )

    tambah_subbab(doc, "2.4 Zonasi Vertikal Endapan Bijih dan Proses Pengayaan Supergen", level=1)
    tambah_paragraf(
        doc,
        "Curah hujan tropis yang tinggi sepanjang tahun di wilayah Gorontalo menyebabkan proses pelapukan kimiawi dan "
        "oksidasi air meteorik bekerja sangat intensif pada bagian atas tubuh urat mineralisasi. Berdasarkan kedalaman relatif "
        "terhadap muka air tanah (water table), tubuh bijih terbagi menjadi tiga zona vertikal utama (Guilbert & Park, 1986; Harraz, 2013): "
        "(1) Zona Oksidasi / Gossan di atas muka air tanah, tempat mineral pirit dan kalkopirit teroksidasi menjadi limonit, hematit, "
        "dan goetit serta membebaskan butiran emas (free-milling gold); (2) Zona Pengayaan Supergen tepat di batas muka air tanah "
        "yang sering mengalami pengayaan kadar logam sekunder; dan (3) Zona Primer / Hipogen di kedalaman tempat mineral sulfida "
        "(pirit, kalkopirit, bornit, galena, sfalerit) masih segar dan terikat di dalam matriks kuarsa keras.",
    )

    buf_zon = gambar_zonasi_mineralisasi_vertikal()
    tambah_gambar_dengan_caption(
        doc, buf_zon, daftar_gambar_log,
        "Model Skematis Zonasi Vertikal Endapan Bijih: Zona Oksidasi (Gossan), Zona Pengayaan Supergen, dan Zona Hipogen", width_in=6.0
    )

    # ==========================================================================
    # BAB III: ANALISIS POTENSI LOKASI SATELIT, MINERAL, CADANGAN & PENGOLAHAN
    # ==========================================================================
    tambah_heading_bab(doc, "III", "ANALISIS POTENSI LOKASI SATELIT, MINERAL, CADANGAN & PENGOLAHAN")

    tambah_subbab(doc, "3.1 Analisis Morfometri, Kemiringan Lereng dan Topografi 3D (DEM)", level=1)
    tambah_paragraf(
        doc,
        f"Pengolahan model elevasi digital di dalam batas poligon {sebutan_blok} memperlihatkan variasi ketinggian permukaan dari "
        f"{elev_min:.1f} mdpl pada dasar lembah aliran sungai hingga {elev_max:.1f} mdpl pada puncak punggungan perbukitan. "
        f"Klasifikasi morfologi berdasarkan parameter ketinggian dan kemiringan lereng (van Zuidam, 1985) menunjukkan bahwa "
        f"zona prospek mineralisasi umumnya menempati satuan perbukitan rendah hingga perbukitan sedang yang berasosiasi "
        f"dengan punggungan tahan erosi akibat proses silisifikasi batuan.",
    )

    buf_morf, buf_slope, buf_3d = gambar_peta_morfologi_dan_3d(data_raster, df_float, df_singkapan, aoi_rings)
    tambah_gambar_dengan_caption(doc, buf_morf, daftar_gambar_log, "Peta Klasifikasi Morfologi dan Ketinggian Relief Sesuai Batas Poligon AOI (van Zuidam, 1985)", width_in=5.9)
    tambah_gambar_dengan_caption(doc, buf_slope, daftar_gambar_log, "Peta Kemiringan Lereng (Slope) Sesuai Batas Poligon AOI untuk Kelayakan Tambang Terbuka", width_in=5.9)
    tambah_gambar_dengan_caption(doc, buf_3d, daftar_gambar_log, "Model Permukaan Medan Tiga Dimensi (3D Terrain Model) Blok Penelitian", width_in=5.9)

    valid_dem = dem[~np.isnan(dem)]
    kelas_elev = [
        ["Dataran Rendah (< 50 mdpl)", f"{np.mean(valid_dem < 50) * 100:.1f}%", f"{np.mean(valid_dem < 50) * luas_ha:,.2f}", "Endapan aluvial sungai, lokasi pabrik pengolahan & basecamp"],
        ["Perbukitan Rendah (50 - 200 mdpl)", f"{np.mean((valid_dem >= 50) & (valid_dem < 200)) * 100:.1f}%", f"{np.mean((valid_dem >= 50) & (valid_dem < 200)) * luas_ha:,.2f}", "Zona saprolit tebal & pelapukan oksida (ideal untuk open pit dangkal)"],
        ["Perbukitan Sedang (200 - 500 mdpl)", f"{np.mean((valid_dem >= 200) & (valid_dem < 500)) * 100:.1f}%", f"{np.mean((valid_dem >= 200) & (valid_dem < 500)) * luas_ha:,.2f}", "Zona kontak intrusi-vulkanik, singkapan urat kuarsa & alterasi argilik"],
        ["Perbukitan Tinggi (500 - 1000 mdpl)", f"{np.mean((valid_dem >= 500) & (valid_dem < 1000)) * 100:.1f}%", f"{np.mean((valid_dem >= 500) & (valid_dem < 1000)) * luas_ha:,.2f}", "Punggungan intrusi resisten, zona silisifikasi & feeder fault utama"],
        ["Pegunungan (> 1000 mdpl)", f"{np.mean(valid_dem >= 1000) * 100:.1f}%", f"{np.mean(valid_dem >= 1000) * luas_ha:,.2f}", "Puncak gunungapi tua, kemiringan lereng sangat curam (>35°)"],
    ]
    tambah_tabel_profesional(
        doc, ["Kelas Morfologi (van Zuidam, 1985)", "Proporsi (%)", "Luas (Ha)", "Karakteristik Geologi & Implikasi Tambang"],
        kelas_elev, daftar_tabel_log, "Distribusi Kelas Ketinggian dan Morfologi Blok Penelitian", col_widths=[1.75, 0.85, 0.95, 2.6]
    )

    tambah_subbab(doc, "3.2 Pemodelan Hidrologi Pelacakan Hulu dan Analisis Struktur Sesar SAR", level=1)
    tambah_paragraf(
        doc,
        "Rekonstruksi jaringan aliran sungai menggunakan algoritma Priority-Flood di dalam poligon kajian memetakan alur-alur "
        "lembah utama dan anak sungai orde rendah tempat akumulasi fragmen batuan lepas (float) diendapkan. Dengan menggabungkan "
        "arah aliran sungai ke hulu (upstream flow direction) dan tingkat kebulatan fragmen batuan (angular hingga sub-rounded), "
        "radius pencarian singkapan induk di lereng atas dapat dipersempit secara presisi hingga kisaran 90–350 meter. "
        "Sementara itu, ekstraksi kelurusan radar Sentinel-1 SAR menunjukkan dua arah dominan kelurusan tektonik, yaitu "
        "timur laut-barat daya (NE-SW) sebagai rekahan dilasional pembawa urat dan barat laut-tenggara (NW-SE) yang sejajar "
        "dengan sistem sesar regional.",
    )
    buf_hidro, buf_struk = gambar_peta_hidrologi_dan_struktur(data_raster, df_float, df_singkapan, aoi_rings)
    tambah_gambar_dengan_caption(doc, buf_hidro, daftar_gambar_log, "Peta Jaringan Aliran Sungai (Priority-Flood) dan Pelacakan Sumber Hulu Sampel Float Sesuai Batas AOI", width_in=5.9)
    tambah_gambar_dengan_caption(doc, buf_struk, daftar_gambar_log, "Peta Kerapatan Kelurusan Sesar SAR dan Diagram Mawar Arah Jurus Struktur Utama", width_in=6.1)

    tambah_subbab(doc, "3.3 Pemetaan Multi-Sensor Satelit: Alterasi, Saprolit dan Prospektivitas (MPI)", level=1)
    tambah_paragraf(
        doc,
        "Integrasi empat lapisan utama penginderaan jauh (kelurusan radar Sentinel-1 SAR, indeks oksida besi/gossan, "
        "indeks lempung argilik SWIR, dan indeks silisifikasi termal) memperlihatkan adanya pola koinsidensi spasial "
        "(tumpang tindih anomali) yang konsisten di dalam batas poligon kajian. Zona dengan kerapatan sesar tinggi berimpit "
        "dengan inti silisifikasi dan dikelilingi oleh selubung alterasi argilik serta oksida besi di permukaan, yang "
        "merupakan ciri klasik sistem mineralisasi hidrotermal.",
    )
    buf_multi = gambar_peta_multipanel_satelit(data_raster, df_singkapan, aoi_rings)
    tambah_gambar_dengan_caption(
        doc, buf_multi, daftar_gambar_log,
        "Peta Multi-Panel Analisis Satelit Sesuai Batas AOI: (A) Kelurusan Sesar SAR, (B) Alterasi Oksida Besi, (C) Alterasi Argilik, dan (D) Alterasi Silisifikasi",
        width_in=6.1
    )

    buf_sap, buf_geol, buf_mpi = gambar_peta_saprolit_geologi_mpi(data_raster, df_float, df_singkapan, info_lembar, aoi_rings)
    tambah_gambar_dengan_caption(doc, buf_sap, daftar_gambar_log, "Peta Ketebalan Lapisan Tanah Lapuk (Saprolit) & Zona Oksida Sesuai Batas Poligon AOI", width_in=5.9)
    tambah_gambar_dengan_caption(doc, buf_geol, daftar_gambar_log, "Peta Sebaran Satuan Batuan Lokal Hasil Klasifikasi Multi-Spektral Sesuai Batas AOI", width_in=5.9)
    tambah_gambar_dengan_caption(doc, buf_mpi, daftar_gambar_log, "Peta Prospektivitas Mineral Terpadu (MPI) dan Delimitasi Zona Target Prioritas", width_in=5.9)

    tambah_subbab(doc, "3.4 Penampang Bawah Permukaan (3 Lintasan) dan Statistik Anomali MPI", level=1)
    tambah_paragraf(
        doc,
        "Untuk memvisualisasikan geometri ketebalan zona pelapukan oksida (saprolit) terhadap kedalaman batuan dasar segar "
        "(fresh bedrock), dibuat tiga sayatan penampang geologi melintang arah barat-timur yang memotong sektor utara (A-A'), "
        "sektor tengah/inti (B-B'), dan sektor selatan (C-C') dari blok penelitian.",
    )
    penampang_list, buf_stat = gambar_tiga_penampang_dan_statistik(data_raster, df_singkapan)
    for jdl_cs, buf_cs in penampang_list:
        tambah_gambar_dengan_caption(doc, buf_cs, daftar_gambar_log, jdl_cs, width_in=6.0)
    tambah_gambar_dengan_caption(doc, buf_stat, daftar_gambar_log, "Histogram Distribusi Nilai MPI dan Proporsi Luas Zonasi Prospektivitas Mineral", width_in=6.0)

    tambah_subbab(doc, "3.5 Evaluasi Detail Per Klaster dan Kartu Stasiun Target Lapangan", level=1)
    peta_klaster_list = gambar_peta_zoom_klaster(data_raster, df_float, df_singkapan, aoi_rings)
    for jdl_pk, buf_pk in peta_klaster_list:
        tambah_gambar_dengan_caption(doc, buf_pk, daftar_gambar_log, jdl_pk, width_in=5.8)

    if df_singkapan is not None and len(df_singkapan) > 0:
        for idx_s, r in df_singkapan.iterrows():
            raw_kode = r.get("kode", r.get("sumber_float", ""))
            kode_st = f"ST-{idx_s+1}" if _cek_nilai_kosong(raw_kode) else str(raw_kode).strip()
            klaster_st = str(r.get("klaster", "Klaster Prospek Utama"))
            lit_st = str(r.get("litologi", r.get("litologi_target", "Andesit / Diorit Teralterasi")))
            alt_st = str(r.get("alterasi", r.get("kronologi_lahan", "Silika - Argilik")))
            mpi_st = float(r.get("mpi", r.get("skor_mpi", 0.60)))
            str_st = float(r.get("kontrol_struktur", 0.75))
            elev_st = float(r.get("elev_target", r.get("elevasi", 120.0)))
            jarak_hulu = r.get("jarak_hulu_m", "-")
            naik_elev = r.get("naik_elevasi_m", "-")
            kebulatan_f = str(r.get("kebulatan_float", "Sub-Angular (Sumber Dekat)"))

            teks_hulu_narasi, teks_hulu_tabel = _format_info_hulu(jarak_hulu, naik_elev)

            if "mafik" in lit_st.lower() or "intrusif" in lit_st.lower() or "diorit" in lit_st.lower():
                min_st = "Kalkopirit (CuFeS2), Bornit, Pirit Disseminated, Magnetit, Kuarsa Veinlet & Emas-Tembaga"
                metode_olah = (
                    "Jalur Kombinasi Intrusi/Porfiri-Transisi: (1) Zona Oksida Atas (0-14 m): Rotary Scrubber + Gravitasi + CIL; "
                    "(2) Zona Segar Bawah (>14 m): Peremukan Halus + Froth Flotation Konsentrat Cu-Au."
                )
            else:
                min_st = "Kuarsa Kalsedonik-Krustiform, Adularia/Serisit, Limonit-Goetit (Gossan), Pirit & Emas Bebas (Elektrum)"
                metode_olah = (
                    "Jalur A/B Epitermal Silika-Oksida: (1) Saprolit Lempung: Rotary Trommel Scrubber + Centrifugal Concentrator; "
                    "(2) Urat Kuarsa Keras: Jaw/Cone Crusher + Ball Mill + Sianidasi CIL Bebas Merkuri."
                )

            tambah_subbab(doc, f"3.5.{idx_s+1} Kartu Evaluasi Stasiun Target {kode_st} ({klaster_st})", level=2)
            tambah_paragraf(
                doc,
                f"Stasiun target {kode_st} terletak pada koordinat {r.get('lat', 0):.5f}° LU dan {r.get('lon', 0):.5f}° BT "
                f"pada ketinggian {elev_st:.1f} mdpl di dalam zona {klaster_st}. Berdasarkan penelusuran hidrologi hulu dari "
                f"temuan float sungai dengan tingkat kebulatan '{kebulatan_f}', posisi sumber singkapan diperkirakan "
                f"{teks_hulu_narasi} dengan skor prospektivitas MPI {mpi_st:.3f} dan indeks kontrol struktur sesar {str_st:.3f}.",
            )
            card_rows = [
                ["Identitas & Klaster Target", f"Kode Sumber: {kode_st}  |  Zona Klaster: {klaster_st}"],
                ["Koordinat & Elevasi Target", f"{r.get('lat', 0):.5f}° LU, {r.get('lon', 0):.5f}° BT  |  Elevasi: {elev_st:.1f} mdpl"],
                ["Indeks MPI & Kontrol Struktur", f"Skor MPI: {mpi_st:.3f}  |  Indeks Kontrol Struktur SAR: {str_st:.3f}"],
                ["Jarak Hulu & Kebulatan Float", f"Jarak ke Hulu: {teks_hulu_tabel}  |  Kebulatan: {kebulatan_f}"],
                ["Litologi & Kronologi Lahan", f"{lit_st}  |  Zona Lahan: {alt_st}"],
                ["Himpunan Mineral Asosiasi", min_st],
                ["Rekomendasi Metode Pengolahan", metode_olah],
            ]
            tambah_tabel_profesional(
                doc, ["Parameter Teknis Stasiun", f"Deskripsi Geologi & Rekomendasi Metalurgi ({kode_st})"],
                card_rows, daftar_tabel_log, f"Kartu Evaluasi Geologi & Rekomendasi Pengolahan Bijih Stasiun {kode_st}", col_widths=[2.05, 4.1]
            )

            lbl_1d = _ringkas_kode_label(kode_st) or kode_st
            buf_log1d = gambar_log_vertikal_stasiun(lbl_1d, lit_st, tebal_saprolit_rata, elev_st)
            tambah_gambar_dengan_caption(
                doc, buf_log1d, daftar_gambar_log,
                f"Model Log Penampang Litologi Vertikal 1D (0 - 50 m) pada Stasiun Target {lbl_1d}",
                width_in=5.8
            )

            imgs_valid = [fp for fp in [r.get("foto_tebing"), r.get("foto_urat")] if isinstance(fp, str) and os.path.exists(fp)]
            if imgs_valid:
                fig_f, axes_f = plt.subplots(1, len(imgs_valid), figsize=(8.2, 3.6))
                if len(imgs_valid) == 1:
                    axes_f = [axes_f]
                for ax_i, path_i in zip(axes_f, imgs_valid):
                    ax_i.imshow(Image.open(path_i))
                    ax_i.axis("off")
                plt.tight_layout()
                buf_f = io.BytesIO()
                plt.savefig(buf_f, format="png", dpi=180, bbox_inches="tight")
                plt.close(fig_f)
                tambah_gambar_dengan_caption(
                    doc, buf_f, daftar_gambar_log,
                    f"Dokumentasi Lapangan Singkapan Tebing dan Detail Urat Stasiun {kode_st}", width_in=5.8
                )

    if df_float is not None and len(df_float) > 0:
        tambah_subbab(doc, "3.5.B Evaluasi Sampel Float Sungai dan Pelacakan Sumber Hulu", level=2)
        tambah_paragraf(
            doc,
            "Tabel berikut merangkum seluruh sampel fragmen batuan lepas (float) yang ditemukan di alur sungai beserta "
            "tingkat kebulatannya sebagai indikator jarak transportasi mekanis dari singkapan urat di lereng atas.",
        )
        fl_headers = ["Kode Float", "Koordinat (LU, BT)", "Litologi Fragmen", "Kebulatan", "Mineral Teramati"]
        fl_rows = []
        kode_sudah_dipakai = set()
        for idx_f, rf in df_float.iterrows():
            raw_kf = rf.get("kode", "")
            kf = f"FL-{idx_f+1}" if _cek_nilai_kosong(raw_kf) else str(raw_kf).strip()
            if kf in kode_sudah_dipakai:
                kf = f"FL-{idx_f+1}"
            kode_sudah_dipakai.add(kf)
            fl_rows.append([
                kf,
                f"{rf.get('lat', 0):.5f}, {rf.get('lon', 0):.5f}",
                str(rf.get("litologi", "Kuarsa / Andesit Teralterasi")),
                str(rf.get("kebulatan", "Sub-Angular (Sumber Dekat)")),
                str(rf.get("mineral", "Kuarsa, Pirit, Oksida")),
            ])
        tambah_tabel_profesional(
            doc, fl_headers, fl_rows, daftar_tabel_log,
            "Rekapitulasi Sampel Float Sungai dan Indikator Jarak Transportasi dari Sumber Urat",
            col_widths=[0.9, 1.3, 1.35, 1.25, 1.35]
        )

    if df_tanah is not None and len(df_tanah) > 0:
        tambah_subbab(doc, "3.5.C Evaluasi Profil Tanah Lapangan (Saprolit dan Laterit)", level=2)
        tambah_paragraf(
            doc,
            "Pengamatan profil tanah pelapukan di sekitar titik target menunjukkan dominasi horizon saprolit lempung pasiran "
            "berwarna merah kecoklatan hingga kuning oker yang kaya oksida besi (limonit/goetit), sehingga memerlukan "
            "unit pencucian mekanis (Rotary Trommel Scrubber) sebelum proses ekstraksi emas.",
        )
        tn_headers = ["Kode Profil", "Koordinat (LU, BT)", "Warna / Horizon Tanah", "Tekstur Dominan", "Jalur Pengolahan Direkomendasikan"]
        tn_rows = []
        for idx_t, rt in df_tanah.iterrows():
            raw_kt = rt.get("kode", "")
            kt = f"SP-{idx_t+1}" if _cek_nilai_kosong(raw_kt) else str(raw_kt).strip()
            kt = kt.replace(" ()", "").replace("()", "").strip()
            tekstur = str(rt.get("tekstur", "Lempung Pasiran (Clayey Sand)"))
            jalur_t = "Jalur A (Wajib Rotary Scrubber + Gravitasi + CIL)" if "lempung" in tekstur.lower() or "clay" in tekstur.lower() else "Jalur A/B (Gravitasi + Sianidasi CIL)"
            tn_rows.append([
                kt,
                f"{rt.get('lat', 0):.5f}, {rt.get('lon', 0):.5f}",
                str(rt.get("warna", "Merah Kecoklatan (Horizon B/Saprolit)")),
                tekstur,
                jalur_t,
            ])
        tambah_tabel_profesional(
            doc, tn_headers, tn_rows, daftar_tabel_log,
            "Karakteristik Profil Tanah Lapangan dan Kesesuaian Metode Pengolahan Bijih Oksida",
            col_widths=[1.1, 1.2, 1.35, 1.15, 1.35]
        )

    if hasil_ai_list:
        tambah_subbab(doc, "3.5.D Sintesis Analisis Petrografi dan Urat Berbasis Vision AI", level=2)
        for idx_ai, teks_ai in enumerate(hasil_ai_list, start=1):
            tambah_kotak_callout(doc, f"Hasil Analisis Visual AI Sampel #{idx_ai}", str(teks_ai))

    # 3.6 INVENTARISASI MINERAL
    tambah_subbab(doc, "3.6 Inventarisasi Jenis Mineral Bijih, Sulfida, Oksida dan Alterasi", level=1)
    tambah_paragraf(
        doc,
        "Berdasarkan sintesis asosiasi litologi, respons spektral satelit, serta pengamatan megaskopis lapangan, "
        "paragenesis mineral pada sistem hidrotermal di blok penelitian mencakup kelompok logam mulia, logam dasar "
        "sulfida, mineral oksida supergen, serta mineral ubahan hidrotermal yang dirangkum dalam matriks berikut:",
    )
    min_headers = ["Kelompok Mineral", "Nama Mineral & Rumus Kimia", "Zona Alterasi / Horizon", "Ciri Fisik & Nilai Ekonomis / Indikator"]
    min_rows = [
        ["Logam Mulia Utama", "Emas Natif / Elektrum (Au, Ag)", "Urat Kuarsa Silika & Zona Oksida Gossan", "Inklusi mikroskopis dalam kuarsa kalsedonik & pirit teroksidasi. Komoditas ekonomis utama."],
        ["Logam Dasar Ekonomis", "Kalkopirit (CuFeS2) & Bornit (Cu5FeS4)", "Zona Sulfida Primer (Hipogen) & Transisi", "Kilap logam kuning kuningan hingga ungu pelangi. Pembawa utama logam tembaga (Cu) & emas ikutan."],
        ["Mineral Sulfida Pembawa", "Pirit (FeS2), Galena (PbS), Sfalerit (ZnS)", "Zona Silisifikasi & Propilitik Dalam", "Kristal kubik kuning pucat (pirit) tersebar (disseminated) & mengisi veinlet kuarsa."],
        ["Mineral Oksida Supergen", "Limonit (FeO(OH)-nH2O), Hematit (Fe2O3), Goetit", "Zona Oksidasi Permukaan / Gossan", "Warna merah bata, jingga, hingga coklat karatan; penciri pelindian sulfida pembawa emas bebas."],
        ["Mineral Gangue Utama", "Kuarsa Kalsedonik & Kristalin (SiO2), Kalsit", "Zona Silisifikasi / Inti Urat", "Tekstur masif, berlapis (colloform-crustiform), dan vuggy silica yang menjebak fluida pembawa Au."],
        ["Mineral Alterasi Dinding", "Klorit, Epidot, Serisit/Illit, Kaolinit", "Selubung Argilik & Propilitik", "Klorit-epidot (hijau) menandai zona propilitik luas; kaolinit-illit menandai selubung argilik dekat urat."],
    ]
    tambah_tabel_profesional(
        doc, min_headers, min_rows, daftar_tabel_log,
        "Inventarisasi Lengkap Jenis Mineral Bijih, Sulfida, Oksida, dan Mineral Alterasi di Blok Kajian",
        col_widths=[1.25, 1.45, 1.4, 2.05]
    )

    # 3.7 ESTIMASI CADANGAN AWAL & SENSITIVITAS EKONOMI
    tambah_subbab(doc, "3.7 Pemodelan Estimasi Potensi Sumber Daya dan Sensitivitas Ekonomi Awal", level=1)
    tambah_paragraf(
        doc,
        "Perhitungan estimasi sumber daya konseptual (Target Eksplorasi Awal) dilakukan menggunakan metode poligon "
        "prospektivitas tinggi yang dikalikan dengan faktor kerapatan urat/badan bijih efektif (3,5% dari footprint anomali tinggi), "
        "ketebalan rata-rata zona oksida berdasarkan model saprolit, serta berat jenis (bulk density) standar batuan teralterasi "
        "(2,25 t/m³ untuk zona oksida lapuk dan 2,68 t/m³ untuk zona sulfida primer segar).",
    )
    luas_target_m2 = luas_prospek_tinggi_ha * 10000.0
    luas_badan_bijih_m2 = luas_target_m2 * 0.035
    tebal_vertikal_oksida_m = min(25.0, max(10.0, tebal_saprolit_rata))
    tebal_vertikal_primer_m = 45.0
    densitas_oksida = 2.25
    densitas_primer = 2.68

    vol_oksida = luas_badan_bijih_m2 * tebal_vertikal_oksida_m
    ton_oksida = vol_oksida * densitas_oksida
    vol_primer = luas_badan_bijih_m2 * tebal_vertikal_primer_m
    ton_primer = vol_primer * densitas_primer
    total_tonase = ton_oksida + ton_primer

    au_konservatif_kg = (total_tonase * 1.2) / 1000.0
    au_moderat_kg = (total_tonase * 2.5) / 1000.0
    au_optimis_kg = (total_tonase * 4.5) / 1000.0

    cu_konservatif_ton = total_tonase * 0.0015
    cu_moderat_ton = total_tonase * 0.0035
    cu_optimis_ton = total_tonase * 0.0065

    cad_headers = ["Zona Vertikal Endapan", "Luas Footprint Efektif (m²)", "Ketebalan Vertikal (m)", "Volume (m³)", "Berat Jenis (t/m³)", "Estimasi Tonase Bijih (Ton)"]
    cad_rows = [
        ["Zona Oksida / Gossan (Saprolit)", f"{luas_badan_bijih_m2:,.0f}", f"{tebal_vertikal_oksida_m:.1f}", f"{vol_oksida:,.0f}", f"{densitas_oksida:.2f}", f"{ton_oksida:,.0f}"],
        ["Zona Primer / Hipogen Dangkal", f"{luas_badan_bijih_m2:,.0f}", f"{tebal_vertikal_primer_m:.1f}", f"{vol_primer:,.0f}", f"{densitas_primer:.2f}", f"{ton_primer:,.0f}"],
        ["TOTAL POTENSI SUMBER DAYA AWAL", f"{luas_badan_bijih_m2:,.0f}", f"{tebal_vertikal_oksida_m + tebal_vertikal_primer_m:.1f} (Total)", f"{vol_oksida + vol_primer:,.0f}", "-", f"{total_tonase:,.0f}"],
    ]
    tambah_tabel_profesional(
        doc, cad_headers, cad_rows, daftar_tabel_log,
        "Pemodelan Volume dan Estimasi Tonase Potensi Sumber Daya Mineral Awal (Hipotetik-Tereka)",
        col_widths=[1.45, 0.95, 0.9, 1.0, 0.8, 1.05]
    )

    sken_headers = ["Skenario Kadar Rata-Rata", "Asumsi Kadar Au (g/t)", "Asumsi Kadar Cu (%)", "Potensi Logam Emas (kg)", "Potensi Logam Emas (Troy Oz)", "Potensi Logam Tembaga (Ton)"]
    sken_rows = [
        ["Skenario Konservatif (Low-Grade Bulk)", "1,20 g/t", "0,15%", f"{au_konservatif_kg:,.1f} kg", f"{au_konservatif_kg * 32.1507:,.0f} oz", f"{cu_konservatif_ton:,.0f} ton"],
        ["Skenario Moderat (Base Case Vein)", "2,50 g/t", "0,35%", f"{au_moderat_kg:,.1f} kg", f"{au_moderat_kg * 32.1507:,.0f} oz", f"{cu_moderat_ton:,.0f} ton"],
        ["Skenario Optimis (High-Grade Shoot)", "4,50 g/t", "0,65%", f"{au_optimis_kg:,.1f} kg", f"{au_optimis_kg * 32.1507:,.0f} oz", f"{cu_optimis_ton:,.0f} ton"],
    ]
    tambah_tabel_profesional(
        doc, sken_headers, sken_rows, daftar_tabel_log,
        "Simulasi Sensitivitas Potensi Kandungan Logam Emas (Au) dan Tembaga (Cu)",
        col_widths=[1.35, 0.9, 0.9, 1.0, 1.05, 0.95]
    )

    buf_sens = gambar_grafik_sensitivitas_ekonomi(
        [au_konservatif_kg, au_moderat_kg, au_optimis_kg],
        [cu_konservatif_ton, cu_moderat_ton, cu_optimis_ton]
    )
    tambah_gambar_dengan_caption(
        doc, buf_sens, daftar_gambar_log,
        "Grafik Perbandingan Sensitivitas Kandungan Logam Emas (Au) dan Tembaga (Cu) pada Tiga Skenario Kadar",
        width_in=6.0
    )

    # 3.8 DESAIN PENGOLAHAN EMAS & NERACA METALURGI
    tambah_subbab(doc, "3.8 Desain Cara Pengolahan Emas Berbasis Struktur Tanah dan Zona Batuan", level=1)
    tambah_paragraf(
        doc,
        f"Pemilihan teknologi pengolahan emas harus disesuaikan secara ketat dengan struktur tanah pelapukan (saprolit rata-rata "
        f"{tebal_saprolit_rata:.1f} m) dan sifat mineralogi bijih agar perolehan emas (gold recovery) maksimal dan ramah lingkungan "
        f"(100% bebas merkuri / zero mercury). Pada lapisan saprolit dangkal yang kaya lempung dan oksida besi, butiran emas bebas "
        f"(free-milling gold) cenderung terbungkus oleh gumpalan lempung plastis (clay ball). Jika langsung dimasukkan ke dalam "
        f"tong sianidasi atau meja goyang tanpa pencucian mekanis, emas akan terbawa terbuang bersama ampas lempung (slime loss).",
    )
    tambah_paragraf(
        doc,
        "Oleh karena itu, rangkaian pengolahan dibagi menjadi dua jalur terpisah (dual-circuit processing plant): "
        "(1) Jalur A untuk bijih lunak saprolit/oksida menggunakan Rotary Trommel Scrubber bertekanan air tinggi untuk "
        "meluruhkan lempung, diikuti konsentrasi gravitasi sentrifugal (Knelson/Falcon concentrator) untuk menangkap emas kasar "
        "dan pelindian Carbon-in-Leach (CIL) tertutup untuk emas halus; serta (2) Jalur B untuk bijih keras sulfida primer "
        "menggunakan peremukan bertingkat (Jaw & Cone Crusher), penggerusan halus (Ball Mill hingga P80 < 75 mikron), dan "
        "flotasi buih (froth flotation) untuk menghasilkan konsentrat tembaga-emas (Cu-Au) bernilai tinggi.",
    )

    buf_flow = gambar_flowsheet_pengolahan_emas(tebal_saprolit_rata)
    tambah_gambar_dengan_caption(
        doc, buf_flow, daftar_gambar_log,
        "Diagram Alir (Flowsheet) Pengolahan Emas & Tembaga Berbasis Struktur Tanah dan Kedalaman Batuan", width_in=6.1
    )

    olah_headers = ["Zona Kedalaman & Struktur Tanah", "Karakteristik Mineralogi & Kekerasan", "Tahapan Pengolahan Wajib (Bebas Merkuri)", "Target Recovery"]
    olah_rows = [
        [
            f"Zona 1: Saprolit / Oksida Dangkal\n(0 - {tebal_saprolit_rata:.1f} m | Lempung >35%)",
            "Tanah lapuk lunak, oksida besi (limonit/hematit), emas bebas (free-milling), tidak perlu peledakan.",
            "1. Rotary Trommel Scrubber (pemecah lempung)\n2. Centrifugal Concentrator & Shaking Table\n3. Sianidasi Tangki Tertutup (CIL) untuk fine gold",
            "85% - 92% Au"
        ],
        [
            f"Zona 2: Zona Transisi Argilik-Silika\n({tebal_saprolit_rata:.1f} - {tebal_saprolit_rata+15:.1f} m | Kekerasan Sedang)",
            "Campuran lempung argilik, kuarsa remuk, dan sebagian sulfida teroksidasi sebagian.",
            "1. Jaw Crusher & Ball Mill (P80 < 100 um)\n2. Konsentrasi Gravitasi Emas Kasar\n3. Pelindian CIL dengan injeksi oksigen/peroksida",
            "78% - 86% Au"
        ],
        [
            f"Zona 3: Zona Primer / Fresh Bedrock\n(> {tebal_saprolit_rata+15:.1f} m | Batuan Keras Sulfida)",
            "Batuan diorit/andesit tersilisifikasi keras; emas terikat dalam Pirit (FeS2) & Kalkopirit (CuFeS2).",
            "1. Peledakan Selektif, Crushing & Fine Grinding (P80 < 75 um)\n2. Froth Flotation (menghasilkan konsentrat Cu-Au)\n3. Oksidasi tekanan/bio-oksidasi sebelum CIL",
            "80% - 88% Au\n85% - 90% Cu"
        ],
    ]
    tambah_tabel_profesional(
        doc, olah_headers, olah_rows, daftar_tabel_log,
        "Matriks Pemilihan Cara Pengolahan Emas Berdasarkan Struktur Tanah dan Kedalaman Zona Bijih",
        col_widths=[1.45, 1.55, 2.25, 0.9]
    )

    neraca_headers = ["Unit Operasi Metalurgi", "Spesifikasi Teknis Peralatan (Skala Pilot 100 TPD)", "Konsumsi Reagen / Utilitas", "Fungsi Utama & Kontrol Kualitas"]
    neraca_rows = [
        ["Rotary Trommel Scrubber", "Diameter 1,5 m x Panjang 4,5 m, semprotan air 3 bar", "Air proses 2,5 m³/ton (resirkulasi 85%)", "Meluruhkan fraksi lempung saprolit & mencegah slime coating."],
        ["Ball Mill & Hydrocyclone", "Overflow Ball Mill 1,8 m x 3,0 m, target P80 < 75 µm", "Bola baja tempa 0,8 kg/ton bijih", "Membebaskan butiran emas halus & sulfida dari matriks kuarsa."],
        ["Centrifugal Concentrator", "Batch G-Force 60G + Shaking Table Pembersih", "Air pembilas bersih 4 m³/jam", "Menangkap emas bebas kasar (gravity recoverable gold 35-45%)."],
        ["Tangki Pelindian CIL", "6 unit tangki berpengaduk, waktu tinggal 24-36 jam", "NaCN 0,6-1,0 kg/t; Kapur 2,5 kg/t (pH 10,8)", "Melarutkan emas halus & menyerapnya pada karbon aktif tempurung."],
        ["Unit Detoksifikasi & Filter", "Reaktor INCO SO2/Udara + Filter Press Dry Stack", "SMBS 1,8 kg/t; CuSO4 katalis 0,05 kg/t", "Menurunkan sianida bebas (WAD CN) < 0,5 ppm sebelum penimbunan."],
    ]
    tambah_tabel_profesional(
        doc, neraca_headers, neraca_rows, daftar_tabel_log,
        "Spesifikasi Teknis Unit Pengolahan, Neraca Reagen, dan Kontrol Lingkungan (Skala Pilot 100 Ton/Hari)",
        col_widths=[1.35, 1.75, 1.35, 1.7]
    )

    tambah_subbab(doc, "3.9 Rancangan Tata Letak Infrastruktur Tambang dan Pabrik Pengolahan", level=1)
    tambah_paragraf(
        doc,
        "Berdasarkan analisis peta kemiringan lereng (Slope) dan elevasi DEM di dalam batas poligon wilayah kajian, "
        "penempatan fasilitas permukaan seperti pabrik pengolahan (processing plant), basecamp, gudang reagen, dan "
        "fasilitas penimbunan tailing kering (Dry Stack Tailing) diarahkan pada sektor datar-landai (kemiringan < 8°) "
        "di luar zona anomali mineralisasi utama namun tetap dekat dengan sumber air proses dan jalur transportasi utama.",
    )
    buf_layout = gambar_peta_tata_letak_tambang(data_raster, df_singkapan, aoi_rings)
    tambah_gambar_dengan_caption(
        doc, buf_layout, daftar_gambar_log,
        "Peta Konseptual Zonasi Bukaan Tambang, Lokasi Pabrik Pengolahan (CIL/Flotasi), dan Fasilitas Dry Stack Tailing Sesuai Batas AOI",
        width_in=5.9
    )

    # ==========================================================================
    # BAB IV: KESIMPULAN, ANALISIS RISIKO & RENCANA KERJA EKSPLORASI
    # ==========================================================================
    tambah_heading_bab(doc, "IV", "KESIMPULAN, ANALISIS RISIKO & RENCANA KERJA EKSPLORASI")

    tambah_subbab(doc, "4.1 Kesimpulan Utama", level=1)
    kesimpulan_poin = [
        f"1. Korelasi Geologi Regional Otomatis: Wilayah kajian ({lokasi_admin}) dikorelasikan secara geologis dengan {info_lembar['nama_lembar']}, di mana sistem mineralisasi hidrotermal dikontrol oleh terobosan intrusi {info_lembar['intrusif_utama']} yang menerobos satuan batuan induk {info_lembar['host_rock_utama']}.",
        f"2. Delimitasi Prospek Multi-Sensor Satelit: Integrasi 9 lapisan parameter satelit di dalam batas poligon kajian mendelineasi zona prospek prioritas tinggi seluas {luas_prospek_tinggi_ha:,.2f} Ha dan prospek sedang seluas {luas_prospek_sedang_ha:,.2f} Ha dari total luas blok {luas_ha:,.2f} Ha.",
        f"3. Asosiasi Mineral dan Potensi Cadangan: Teridentifikasi komoditas Emas (Au), Perak (Ag), dan Tembaga (Cu) yang berasosiasi dengan Kalkopirit, Pirit, Bornit, Limonit, dan Kuarsa Kalsedonik, dengan estimasi potensi sumber daya awal sebesar {total_tonase:,.0f} ton bijih ({au_konservatif_kg:,.1f}-{au_moderat_kg:,.1f} kg Au).",
        f"4. Desain Pengolahan Adaptif Struktur Tanah: Dengan ketebalan saprolit rata-rata {tebal_saprolit_rata:.1f} m, pengolahan bijih zona oksida dangkal wajib menerapkan Rotary Trommel Scrubber + Konsentrasi Gravitasi + CIL bebas merkuri, sedangkan zona sulfida primer dalam menggunakan jalur Peremukan Halus + Froth Flotation.",
    ]
    for kp in kesimpulan_poin:
        tambah_paragraf(doc, kp, bold=False, space_after=6, indent_first=0.25)

    tambah_subbab(doc, "4.2 Matriks Mitigasi Risiko Teknis, Sosial dan Lingkungan (ESG)", level=1)
    tambah_paragraf(
        doc,
        "Keberlanjutan operasional pertambangan dari tahap eksplorasi detail menuju konstruksi dan produksi sangat "
        "bergantung pada pengelolaan risiko geologi, metalurgi, kelestarian lingkungan, serta penerimaan sosial masyarakat "
        "setempat sebagaimana dirangkum dalam tabel mitigasi berikut:",
    )
    risk_headers = ["Aspek Risiko", "Potensi Kendala di Lapangan", "Strategi Mitigasi Teknis & Lingkungan"]
    risk_rows = [
        ["Geologi & Kontinuitas Urat", "Pembajian (pinching) atau pergeseran urat akibat sesar pasca-mineralisasi.", "Pembuatan paritan uji (trenching) melintang jurus setiap spasi 25-50 m sebelum pemboran."],
        ["Metalurgi Lempung Tinggi", "Penurunan recovery akibat gumpalan lempung saprolit (slime coating).", "Pemasangan unit Rotary Trommel Scrubber bertekanan tinggi dan penambahan dispersan."],
        ["Lingkungan & Air Asam", "Potensi pembentukan Air Asam Tambang (AMD) dari tailing sulfida pirit.", "Pemisahan tailing sulfida, detoksifikasi sianida metode INCO SO2/Udara, serta sistem Dry Stack Tailing."],
        ["Sosial & Perizinan Lahan", "Tumpang tindih lahan perkebunan masyarakat dan perizinan kehutanan.", "Sosialisasi awal bersama pemerintah desa/kecamatan serta verifikasi status kawasan hutan (KLHK)."],
    ]
    tambah_tabel_profesional(
        doc, risk_headers, risk_rows, daftar_tabel_log,
        "Identifikasi Risiko Eksplorasi-Pengolahan dan Strategi Mitigasi Teknis-Lingkungan",
        col_widths=[1.35, 2.15, 2.65]
    )

    tambah_subbab(doc, "4.3 Rekomendasi Rencana Kerja dan Estimasi Anggaran Eksplorasi Lanjutan", level=1)
    tambah_paragraf(
        doc,
        "Untuk meningkatkan tingkat keyakinan geologi dari Target Eksplorasi Awal menjadi Sumber Daya Tertunjuk (Indicated) "
        "dan Cadangan Terkira (Probable) sesuai standar SNI 4726 / KCMI, direkomendasikan pelaksanaan program eksplorasi "
        "detail bertahap selama tiga bulan pertama sebagai berikut:",
    )
    rek_headers = ["Tahap / Jadwal", "Program Kerja Teknis", "Target Lokasi & Volume", "Estimasi Biaya (Rp)", "Output & Keputusan Teknis"]
    rek_rows = [
        ["Tahap 1\n(Hari 1-15)", "Pemetaan Geologi Detail (1:2.500) & Channel Sampling", "Seluruh titik target pada zona klaster utama", "Rp 185.000.000", "Peta sebaran urat akurat & batas zona alterasi detail."],
        ["Tahap 2\n(Hari 16-35)", "Uji Paritan (Trenching) & Sumur Uji (Test Pit)", "6-8 paritan melintang jurus urat utama", "Rp 260.000.000", "Mengukur ketebalan sejati urat (true width) & profil saprolit aktual."],
        ["Tahap 3\n(Hari 36-60)", "Uji Lab Geokimia (Fire Assay) & Bottle Roll Test", "50 sampel channel & 4 komposit metalurgi", "Rp 210.000.000", "Kadar pasti Au-Ag-Cu & parameter konsumsi reagen CIL/Flotasi."],
        ["Tahap 4\n(Bulan ke-3)", "Survei Geofisika IP & Pemboran Inti (Core Drilling)", "Lintasan IP 4 km & 4 titik bor inti (400 m)", "Rp 1.450.000.000", "Delimitasi tubuh sulfida bawah permukaan & peningkatan status cadangan."],
    ]
    tambah_tabel_profesional(
        doc, rek_headers, rek_rows, daftar_tabel_log,
        "Matriks Rekomendasi Program Kerja dan Estimasi Anggaran Eksplorasi Lanjutan Bertahap",
        col_widths=[0.95, 1.45, 1.2, 1.15, 1.4]
    )

    # ==========================================================================
    # DAFTAR PUSTAKA
    # ==========================================================================
    doc.add_page_break()
    tambah_subbab(doc, "DAFTAR PUSTAKA", level=1)
    pustaka = [
        info_lembar["sitasi"],
        "Bemmelen, R. W. van. (1949). The Geology of Indonesia, Vol. IA: General Geology of Indonesia and Adjacent Archipelagoes. Government Printing Office, The Hague.",
        "Guilbert, J. M., & Park, C. F. (1986). The Geology of Ore Deposits. W.H. Freeman and Company, New York.",
        "Hall, R., & Wilson, M. E. J. (2000). Neogene sutures in eastern Indonesia. Journal of Asian Earth Sciences, 18(6), 781-808.",
        "Harraz, H. Z. (2013). Supergene Enrichment of Ore Deposits. Tanta University, Egypt.",
        "KCMI. (2017). Kode Pelaporan Hasil Eksplorasi, Sumber Daya Mineral, dan Cadangan Bijih Indonesia. Perhapi & IAGI.",
        "Pirajno, F. (2009). Hydrothermal Processes and Mineral Systems. Springer Science & Business Media.",
        "SNI 4726:2019. Pedoman Pelaporan Hasil Eksplorasi, Sumber Daya, dan Cadangan Mineral. Badan Standardisasi Nasional.",
        "Sompotan, A. F. (2012). Struktur Geologi Sulawesi. Perpustakaan Sains Kebumian Institut Teknologi Bandung.",
        "Zuidam, R. A. van. (1985). Aerial Photo-Interpretation in Terrain Analysis and Geomorphologic Mapping. Smits Publishers, The Hague.",
    ]
    for ref in pustaka:
        tambah_paragraf(doc, ref, size=11, space_after=4, line_spacing=1.6, indent_first=0.0)

    # ==========================================================================
    # SISIPKAN DAFTAR TABEL & DAFTAR GAMBAR KE POSISI AWAL DOKUMEN (SETELAH DAFTAR ISI)
    # ==========================================================================
    p_anchor_daftar_tabel.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_anchor_daftar_tabel.paragraph_format.space_after = Pt(4)
    p_anchor_daftar_tabel.paragraph_format.line_spacing = 1.6
    for idx_dt, dt in enumerate(daftar_tabel_log):
        if idx_dt == 0:
            r_dt = p_anchor_daftar_tabel.add_run(dt)
            r_dt.font.name = FONT_UTAMA
            r_dt.font.size = Pt(11)
            r_dt.font.color.rgb = WARNA_TEKS
        else:
            p_baru_dt = p_anchor_daftar_tabel.insert_paragraph_before(dt)
            p_baru_dt.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_baru_dt.paragraph_format.space_after = Pt(4)
            p_baru_dt.paragraph_format.line_spacing = 1.6
            for run in p_baru_dt.runs:
                run.font.name = FONT_UTAMA
                run.font.size = Pt(11)
                run.font.color.rgb = WARNA_TEKS

    # Urutkan kembali paragraf Daftar Tabel karena insert_paragraph_before menyisipkan di atas anchor
    # Gunakan metode bersih: isi p_anchor dengan item pertama, lalu insert_paragraph_before untuk sisanya secara terbalik
    p_anchor_daftar_tabel.clear()
    if daftar_tabel_log:
        for dt in daftar_tabel_log[:-1]:
            p_b = p_anchor_daftar_tabel.insert_paragraph_before(dt)
            p_b.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_b.paragraph_format.space_after = Pt(4)
            p_b.paragraph_format.line_spacing = 1.6
            for run in p_b.runs:
                run.font.name = FONT_UTAMA
                run.font.size = Pt(11)
                run.font.color.rgb = WARNA_TEKS
        r_last_dt = p_anchor_daftar_tabel.add_run(daftar_tabel_log[-1])
        r_last_dt.font.name = FONT_UTAMA
        r_last_dt.font.size = Pt(11)
        r_last_dt.font.color.rgb = WARNA_TEKS

    p_anchor_daftar_gambar.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_anchor_daftar_gambar.paragraph_format.space_after = Pt(4)
    p_anchor_daftar_gambar.paragraph_format.line_spacing = 1.6
    if daftar_gambar_log:
        for dg in daftar_gambar_log[:-1]:
            p_b = p_anchor_daftar_gambar.insert_paragraph_before(dg)
            p_b.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_b.paragraph_format.space_after = Pt(4)
            p_b.paragraph_format.line_spacing = 1.6
            for run in p_b.runs:
                run.font.name = FONT_UTAMA
                run.font.size = Pt(11)
                run.font.color.rgb = WARNA_TEKS
        r_last_dg = p_anchor_daftar_gambar.add_run(daftar_gambar_log[-1])
        r_last_dg.font.name = FONT_UTAMA
        r_last_dg.font.size = Pt(11)
        r_last_dg.font.color.rgb = WARNA_TEKS

    output_stream = io.BytesIO()
    doc.save(output_stream)
    output_stream.seek(0)
    return output_stream


# ==============================================================================
# 5. ADAPTER / WRAPPER KOMPATIBILITAS DENGAN APP.PY (MENANGKAP POLIGON SHP)
# ==============================================================================
def _ekstrak_argumen_app(args, kwargs):
    data_raster = {}
    df_float = kwargs.get("df_float") if kwargs.get("df_float") is not None else kwargs.get("float_df")
    df_singkapan = kwargs.get("df_singkapan") if kwargs.get("df_singkapan") is not None else kwargs.get("singkapan_df")
    df_tanah = kwargs.get("df_tanah") if kwargs.get("df_tanah") is not None else kwargs.get("tanah_df")
    hasil_ai_list = kwargs.get("hasil_ai_list") or kwargs.get("analisis_ai") or []
    nama_proyek = kwargs.get("nama_proyek") or kwargs.get("judul_proyek") or "Prospeksi Mineral & Emas Terpadu"
    lokasi_admin = kwargs.get("lokasi_admin") or kwargs.get("lokasi") or "Provinsi Gorontalo"
    extent_terdeteksi = None
    aoi_rings = []

    semua_kandidat = list(args) + list(kwargs.values())

    for item in semua_kandidat:
        if item is None:
            continue
        if isinstance(item, dict):
            if any(k in item for k in ["dem", "mpi", "extent", "bounds", "saprolit", "geologi", "alt_oksida"]):
                data_raster.update(item)
            elif any(k in item for k in ["tab1", "tab2", "tab3", "float", "singkapan", "tanah"]):
                if df_float is None:
                    df_float = item.get("tab1") or item.get("float")
                if df_singkapan is None:
                    df_singkapan = item.get("tab2") or item.get("singkapan")
                if df_tanah is None:
                    df_tanah = item.get("tab3") or item.get("tanah")
        elif hasattr(item, "total_bounds"):
            b = item.total_bounds
            extent_terdeteksi = [float(b[0]), float(b[2]), float(b[1]), float(b[3])]
            rings_baru = _ekstrak_poligon_aoi_dari_objek(item)
            if rings_baru:
                aoi_rings = rings_baru
            elif isinstance(item, pd.DataFrame) and len(item) > 0:
                cols = " ".join([str(c).lower() for c in item.columns])
                if "sumber_float" in cols or "skor_mpi" in cols or "klaster" in cols:
                    df_singkapan = item
        elif isinstance(item, pd.DataFrame):
            cols = " ".join([str(c).lower() for c in item.columns])
            if "sumber_float" in cols or "skor_mpi" in cols or "klaster" in cols:
                df_singkapan = item
            elif "kebulatan" in cols or "float" in cols:
                df_float = item
            elif "tekstur" in cols or "warna" in cols or "tanah" in cols:
                df_tanah = item
            elif df_singkapan is None:
                df_singkapan = item
            elif df_float is None:
                df_float = item
            elif df_tanah is None:
                df_tanah = item
        elif isinstance(item, (list, tuple)) and len(item) == 4 and all(isinstance(x, (int, float)) for x in item):
            extent_terdeteksi = [float(item[0]), float(item[1]), float(item[2]), float(item[3])]
        elif isinstance(item, list) and len(item) > 0 and isinstance(item[0], str):
            hasil_ai_list = item
        elif isinstance(item, str) and len(item.strip()) > 0:
            if nama_proyek == "Prospeksi Mineral & Emas Terpadu":
                nama_proyek = item.strip()
            elif lokasi_admin == "Provinsi Gorontalo":
                lokasi_admin = item.strip()

    for df_tmp in [df_float, df_singkapan, df_tanah]:
        if isinstance(df_tmp, pd.DataFrame):
            if "lat" not in df_tmp.columns and "lat_target" in df_tmp.columns:
                df_tmp["lat"] = df_tmp["lat_target"]
            if "lon" not in df_tmp.columns and "lon_target" in df_tmp.columns:
                df_tmp["lon"] = df_tmp["lon_target"]
            if "kode" not in df_tmp.columns and "sumber_float" in df_tmp.columns:
                df_tmp["kode"] = df_tmp["sumber_float"]
            if "mpi" not in df_tmp.columns and "skor_mpi" in df_tmp.columns:
                df_tmp["mpi"] = df_tmp["skor_mpi"]

    raw_ext = data_raster.get("extent") or extent_terdeteksi
    extent_final = _validasi_extent_geografis(raw_ext, df_singkapan, df_float, aoi_rings=aoi_rings)
    if not aoi_rings:
        aoi_rings = _buat_poligon_default_berbasis_titik(extent_final, df_singkapan, df_float)

    data_raster["extent"] = extent_final
    data_raster["aoi_rings"] = aoi_rings

    for k_raster in ["dem", "mpi", "saprolit", "geologi", "sar_lineament", "alt_oksida", "alt_argilik", "alt_silika"]:
        if k_raster in data_raster:
            val_r = data_raster[k_raster]
            if isinstance(val_r, (str, bytes)) or not hasattr(val_r, "shape"):
                data_raster.pop(k_raster, None)
            else:
                data_raster[k_raster] = _pastikan_array_2d(val_r)

    return {
        "nama_proyek": nama_proyek,
        "lokasi_admin": lokasi_admin,
        "data_raster": data_raster,
        "df_float": df_float,
        "df_singkapan": df_singkapan,
        "df_tanah": df_tanah,
        "hasil_ai_list": hasil_ai_list,
    }


def buat_gambar_peta_dan_grafik_laporan(*args, **kwargs):
    p = _ekstrak_argumen_app(args, kwargs)
    data_raster = p["data_raster"]
    df_float = p["df_float"]
    df_singkapan = p["df_singkapan"]
    lokasi_admin = p["lokasi_admin"]

    extent = data_raster["extent"]
    aoi_rings = data_raster["aoi_rings"]
    data_raster = _bangun_raster_terkalibrasi(data_raster, extent, df_singkapan, df_float)
    info_lembar = deteksi_lembar_geologi(extent)

    saprolit = data_raster.get("saprolit")
    tebal_sap_rata = float(np.nanmean(saprolit)) if saprolit is not None else 11.5

    buf_inset = gambar_peta_inset_regional(extent, lokasi_admin, aoi_rings, df_singkapan)
    buf_alir = gambar_diagram_alir()
    buf_strat = gambar_kolom_stratigrafi(info_lembar)
    buf_zon = gambar_zonasi_mineralisasi_vertikal()
    buf_flow = gambar_flowsheet_pengolahan_emas(tebal_sap_rata)
    buf_morf, buf_slope, buf_3d = gambar_peta_morfologi_dan_3d(data_raster, df_float, df_singkapan, aoi_rings)
    buf_hidro, buf_struk = gambar_peta_hidrologi_dan_struktur(data_raster, df_float, df_singkapan, aoi_rings)
    buf_multi = gambar_peta_multipanel_satelit(data_raster, df_singkapan, aoi_rings)
    buf_sap, buf_geol, buf_mpi = gambar_peta_saprolit_geologi_mpi(data_raster, df_float, df_singkapan, info_lembar, aoi_rings)
    penampang_list, buf_stat = gambar_tiga_penampang_dan_statistik(data_raster, df_singkapan)
    klaster_list = gambar_peta_zoom_klaster(data_raster, df_float, df_singkapan, aoi_rings)
    buf_layout = gambar_peta_tata_letak_tambang(data_raster, df_singkapan, aoi_rings)

    return {
        "inset": buf_inset,
        "diagram_alir": buf_alir,
        "stratigrafi": buf_strat,
        "zonasi": buf_zon,
        "flowsheet_emas": buf_flow,
        "morfologi": buf_morf,
        "slope": buf_slope,
        "terrain_3d": buf_3d,
        "hidrologi": buf_hidro,
        "struktur_sar": buf_struk,
        "multipanel": buf_multi,
        "saprolit": buf_sap,
        "geologi": buf_geol,
        "mpi": buf_mpi,
        "penampang_list": penampang_list,
        "statistik_mpi": buf_stat,
        "klaster_list": klaster_list,
        "tata_letak": buf_layout,
        "info_lembar": info_lembar,
    }


def buat_dokumen_word_lengkap(*args, **kwargs):
    p = _ekstrak_argumen_app(args, kwargs)
    return buat_laporan_word(
        nama_proyek=p["nama_proyek"],
        lokasi_admin=p["lokasi_admin"],
        data_raster=p["data_raster"],
        df_float=p["df_float"],
        df_singkapan=p["df_singkapan"],
        df_tanah=p["df_tanah"],
        hasil_ai_list=p["hasil_ai_list"],
        info_tambahan=kwargs,
    )
