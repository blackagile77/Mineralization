import io
import os
import math
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.colors import ListedColormap, BoundaryNorm
from mpl_toolkits.mplot3d import Axes3D  # noqa: F401
from PIL import Image

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn


# ==============================================================================
# 1. UTILITAS STYLING & XML HELPER PYTHON-DOCX
# ==============================================================================
WARNA_PRIMER = RGBColor(18, 43, 78)      # Biru Tua Geologi (#122B4E)
WARNA_SEKUNDER = RGBColor(180, 120, 20)  # Emas Eksplorasi (#B47814)
WARNA_TEKS = RGBColor(35, 35, 35)
WARNA_ABU = RGBColor(100, 100, 100)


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


def tambah_paragraf(doc, teks, bold=False, italic=False, size=10.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=6, color=WARNA_TEKS):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.28
    r = p.add_run(teks)
    r.bold = bold
    r.italic = italic
    r.font.name = "Calibri"
    r.font.size = Pt(size)
    r.font.color.rgb = color
    return p


def tambah_heading_bab(doc, nomor_bab, judul_bab):
    doc.add_page_break()
    p_bab = doc.add_paragraph()
    p_bab.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_bab.paragraph_format.space_before = Pt(6)
    p_bab.paragraph_format.space_after = Pt(2)
    r1 = p_bab.add_run(f"BAB {nomor_bab}")
    r1.bold = True
    r1.font.name = "Calibri"
    r1.font.size = Pt(14)
    r1.font.color.rgb = WARNA_SEKUNDER

    p_jdl = doc.add_paragraph()
    p_jdl.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_jdl.paragraph_format.space_after = Pt(14)
    r2 = p_jdl.add_run(judul_bab.upper())
    r2.bold = True
    r2.font.name = "Calibri"
    r2.font.size = Pt(15)
    r2.font.color.rgb = WARNA_PRIMER

    pPr = p_jdl._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="4" w:color="122B4E"/></w:pBdr>')
    pPr.append(pBdr)


def tambah_subbab(doc, teks, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(teks)
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(12 if level == 1 else 11)
    r.font.color.rgb = WARNA_PRIMER if level == 1 else RGBColor(40, 75, 115)
    return p


def tambah_kotak_callout(doc, judul, isi, bg_hex="F2F6FA", border_hex="122B4E"):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    set_cell_shading(cell, bg_hex)
    set_cell_margins(cell, top=110, bottom=110, left=170, right=170)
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
    p.paragraph_format.space_after = Pt(3)
    rj = p.add_run(judul)
    rj.bold = True
    rj.font.name = "Calibri"
    rj.font.size = Pt(10.5)
    rj.font.color.rgb = WARNA_PRIMER

    p2 = cell.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p2.paragraph_format.space_after = Pt(0)
    p2.paragraph_format.line_spacing = 1.22
    ri = p2.add_run(isi)
    ri.font.name = "Calibri"
    ri.font.size = Pt(10)
    ri.font.color.rgb = WARNA_TEKS

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def tambah_tabel_profesional(doc, headers, rows, daftar_tabel_log, judul_tabel, col_widths=None):
    nomor = len(daftar_tabel_log) + 1
    caption = f"Tabel {nomor}. {judul_tabel}"
    daftar_tabel_log.append(caption)

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_cap.paragraph_format.space_before = Pt(8)
    p_cap.paragraph_format.space_after = Pt(3)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.bold = True
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.color.rgb = WARNA_PRIMER

    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

    hdr_cells = tbl.rows[0].cells
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h_text in enumerate(headers):
        set_cell_shading(hdr_cells[j], "122B4E")
        set_cell_margins(hdr_cells[j], top=80, bottom=80, left=90, right=90)
        hdr_cells[j].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = hdr_cells[j].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h_text))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(255, 255, 255)

    for i, row_data in enumerate(rows):
        row_cells = tbl.rows[i + 1].cells
        bg = "F7F9FC" if i % 2 == 1 else "FFFFFF"
        for j, val in enumerate(row_data):
            set_cell_shading(row_cells[j], bg)
            set_cell_margins(row_cells[j], top=65, bottom=65, left=90, right=90)
            row_cells[j].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = row_cells[j].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15
            txt = str(val)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if (txt.replace('.', '').replace(',', '').replace('%', '').replace('-', '').isdigit()) else WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(9)
            r.font.color.rgb = WARNA_TEKS

    if col_widths:
        for row in tbl.rows:
            for idx, w in enumerate(col_widths):
                if idx < len(row.cells):
                    row.cells[idx].width = Inches(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)
    return tbl


def tambah_gambar_dengan_caption(doc, img_buf, daftar_gambar_log, judul_gambar, width_in=6.2):
    if img_buf is None:
        return
    nomor = len(daftar_gambar_log) + 1
    caption = f"Gambar {nomor}. {judul_gambar}"
    daftar_gambar_log.append(caption)

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    img_buf.seek(0)
    run_img = p_img.add_run()
    run_img.add_picture(img_buf, width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(8)
    rc = p_cap.add_run(caption)
    rc.italic = True
    rc.bold = True
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.color.rgb = WARNA_PRIMER


# ==============================================================================
# 2. DETEKTOR OTOMATIS LEMBAR GEOLOGI REGIONAL BERDASARKAN KOORDINAT SHP
# ==============================================================================
def deteksi_lembar_geologi(extent):
    """
    Mendeteksi lembar peta geologi regional otomatis berdasarkan koordinat tengah SHP:
    - 121.00 - 122.50 BT: Lembar Tilamuta (Bachri dkk., 1993) -> Boalemo & Pohuwato
    - 122.50 - 123.60 BT: Lembar Kotamobagu (Apandi & Bachri, 1997) -> Kab. Gorontalo, Kota Gorontalo & Bone Bolango
    - > 123.60 BT: Lembar Kotamobagu Timur / Manado (Effendi & Bawono, 1997) -> Bolmong & Sulut
    - < 121.00 BT: Lembar Moutong / Palu (Sukamto, 1973) -> Parigi Moutong / Sulteng
    """
    xmin, xmax, ymin, ymax = extent
    xc = (xmin + xmax) / 2.0
    yc = (ymin + ymax) / 2.0

    if 122.50 <= xc <= 123.60 and 0.10 <= yc <= 1.20:
        return {
            "nama_lembar": "Peta Geologi Regional Lembar Kotamobagu, Sulawesi (Skala 1:250.000)",
            "sitasi": "Apandi, T., & Bachri, S. (1997). Peta Geologi Regional Lembar Kotamobagu, Sulawesi. Pusat Penelitian dan Pengembangan Geologi, Bandung.",
            "wilayah_cakupan": "Kabupaten Bone Bolango, Kota Gorontalo, Kabupaten Gorontalo bagian timur, hingga Bolaang Mongondow bagian barat",
            "fisiografi_lokal": "Zona Pegunungan Selatan Bone Bolango (Gunungapi Bilungala & Intrusi Diorit Bone), Zona Depresi Limboto–Bone, serta Zona Pegunungan Utara.",
            "intrusif_utama": "Diorit Bone (Tmb) & Granodiorit Bumbulan / Boliohuto (Tpb)",
            "host_rock_utama": "Batuan Gunungapi Bilungala (Tmbv) & Formasi Dolokapa (Tmd)",
            "formasi": [
                ("Holosen", "Qal", "#FFF9C4", "..", "Endapan Aluvial & Pantai", "Pasir, lempung, lanau, kerikil & kerakal sepanjang Sungai Bone, Bolango & pesisir Teluk Tomini."),
                ("Plistosen Akhir", "Ql", "#E1F5FE", "oo", "Batugamping Terumbu", "Batugamping koral berwarna putih, pejal, terangkat di sepanjang pesisir selatan Bone Bolango."),
                ("Plistosen", "Qpl", "#F0F4C3", "--", "Endapan Danau", "Batulempung abu-abu kecoklatan, sisipan batupasir halus-kasar & konglomerat di Cekungan Limboto."),
                ("Pliosen Akhir–Plistosen", "TQls", "#FFE0B2", "o.", "Formasi Lokodidi", "Konglomerat aneka bahan, batupasir, batulanau, dan batulempung terlipat lemah."),
                ("Pliosen Akhir", "TQpv", "#FFCCBC", "vv", "Batuan Gunungapi Pinogu", "Perselingan aglomerat, tuf andesit-dasit, dan lava andesit hingga basal."),
                ("Pliosen", "Tpb", "#F8BBD0", "++", "Granodiorit Bumbulan ★", "Intrusi granodiorit, granit, dasit & monzonit kuarsa. PEMBAWA PANAS & FLUIDA HIDROTERMAL."),
                ("Pliosen Awal", "Tpwv", "#D7CCC8", "^^", "Breksi Wobudu", "Breksi gunungapi komponen andesit-basal, tuf lapili, dan lava porfiritik."),
                ("Miosen Akhir–Pliosen", "Tmbv", "#FFAB91", "vv", "Batuan Gunungapi Bilungala ★", "Breksi gunungapi, tuf dasitik-andesitik, dan lava andesit-dasit. HOST ROCK UTAMA BONE BOLANGO."),
                ("Miosen Tengah–Akhir", "Tmb", "#F48FB1", "++", "Diorit Bone ★", "Intrusi diorit kuarsa, granodiorit, dan adamelit. SUMBER UTAMA MINERALISASI Au-Cu BONE BOLANGO."),
                ("Miosen Tengah", "Tmd", "#C8E6C9", "==", "Formasi Dolokapa", "Batupasir wacke, batulanau, batulumpur dengan selingan tuf dan lava andesit-basal."),
                ("Eosen – Miosen Awal", "Teot", "#B39DDB", "~~", "Formasi Tinombo ★", "Lava basal spilitan, andesit, breksi vulkanik, batupasir wacke & batugamping merah (Host Rock Tua)."),
                ("Eosen – Oligosen", "Teog", "#90A4AE", "xx", "Gabro & Batuan Ultramafik", "Gabro holokristalin masif terepidotkan-terkloritkan sebagai batuan dasar magmatik."),
            ]
        }
    elif xc > 123.60:
        return {
            "nama_lembar": "Peta Geologi Regional Lembar Kotamobagu Timur & Manado (Skala 1:250.000)",
            "sitasi": "Effendi, A. C., & Bawono, S. S. (1997). Peta Geologi Regional Lembar Manado & Kotamobagu, Sulawesi Utara. Pusat Penelitian dan Pengembangan Geologi.",
            "wilayah_cakupan": "Bolaang Mongondow Raya hingga Minahasa, Provinsi Sulawesi Utara",
            "fisiografi_lokal": "Busur Vulkano-Plutonik Sulawesi Utara bagian timur dengan jajaran gunungapi Kuarter-Tersier.",
            "intrusif_utama": "Diorit Bone / Intrusi Andesit-Dasit Miosen–Pliosen",
            "host_rock_utama": "Batuan Gunungapi Bilungala (Tmbv) & Tuf Tondano (QTV)",
            "formasi": [
                ("Holosen", "Qal", "#FFF9C4", "..", "Endapan Aluvial", "Pasir, kerikil, lanau dan lempung endapan sungai dan pantai."),
                ("Plistosen", "Ql", "#E1F5FE", "oo", "Batugamping Terumbu", "Batugamping koral terangkat di pesisir utara dan selatan."),
                ("Pliosen–Plistosen", "Qtv", "#FFCCBC", "vv", "Batuan Gunungapi Muda", "Lava andesit, breksi gunungapi, dan tuf batuapung."),
                ("Pliosen", "Tpb", "#F8BBD0", "++", "Intrusi Granodiorit-Diorit ★", "Batuan terobosan diorit porfiri hingga granodiorit pembawa sistem hidrotermal."),
                ("Miosen Akhir", "Tmbv", "#FFAB91", "vv", "Batuan Gunungapi Bilungala ★", "Breksi vulkanik, tuf dasitik, dan lava andesit teralterasi propilitik-argilik."),
                ("Miosen Tengah", "Tmd", "#C8E6C9", "==", "Formasi Dolokapa / Ratatotok", "Batupasir gunungapi, batulanau, dan lensa batugamping."),
                ("Eosen–Oligosen", "Teot", "#B39DDB", "~~", "Formasi Tinombo / Batuan Dasar", "Lava basal, andesit, dan sedimen laut dalam terkersikkan."),
            ]
        }
    elif xc < 121.00:
        return {
            "nama_lembar": "Peta Geologi Regional Lembar Moutong & Palu, Sulawesi (Skala 1:250.000)",
            "sitasi": "Sukamto, R. (1973). Peta Geologi Regional Lembar Palu & Moutong, Sulawesi Tengah. Direktorat Geologi, Bandung.",
            "wilayah_cakupan": "Kabupaten Parigi Moutong hingga Leher Sulawesi, Provinsi Sulawesi Tengah",
            "fisiografi_lokal": "Pegunungan Leher Sulawesi dan Lengan Utara bagian barat yang berbatasan dengan Teluk Tomini.",
            "intrusif_utama": "Granit & Granodiorit Pliosen (Tmpi)",
            "host_rock_utama": "Formasi Tinombo (Teot) & Kompleks Metamorf",
            "formasi": [
                ("Holosen", "Qal", "#FFF9C4", "..", "Endapan Aluvial", "Pasir, kerikil, lumpur sungai dan pantai Teluk Tomini."),
                ("Plistosen", "Qpl", "#F0F4C3", "--", "Formasi Celebes Molasse", "Konglomerat, batupasir, dan batulempung kurang kompak."),
                ("Pliosen", "Tmpi", "#F8BBD0", "++", "Intrusi Granit & Granodiorit ★", "Batuan terobosan granit biotit dan granodiorit pembawa larutan mineralisasi."),
                ("Miosen", "Tmv", "#FFAB91", "vv", "Batuan Gunungapi Miosen ★", "Lava andesit, dasit, dan breksi gunungapi teralterasi."),
                ("Eosen–Oligosen", "Teot", "#B39DDB", "~~", "Formasi Tinombo ★", "Batuan sedimen flysch, lava basal spilitan, andesit, dan filit."),
                ("Kapur–Paleosen", "Km", "#90A4AE", "xx", "Kompleks Batuan Metamorf", "Sekis mika, genes, filit, dan kuarsit sebagai batuan alas."),
            ]
        }
    else:
        # Default: Lembar Tilamuta (121.00 - 122.50 BT -> Boalemo & Pohuwato)
        return {
            "nama_lembar": "Peta Geologi Regional Lembar Tilamuta, Sulawesi (Skala 1:250.000)",
            "sitasi": "Bachri, S., Sukido, & Ratman, N. (1993). Peta Geologi Regional Lembar Tilamuta, Sulawesi. Pusat Penelitian dan Pengembangan Geologi, Bandung.",
            "wilayah_cakupan": "Kabupaten Boalemo, Kabupaten Pohuwato, dan Kabupaten Gorontalo bagian barat",
            "fisiografi_lokal": "Zona Pegunungan Selatan Tilamuta–Gunung Pani, Zona Depresi Paguyaman–Limboto, dan Zona Pegunungan Utara Boliohuto.",
            "intrusif_utama": "Diorit Boliohuto (Tmbo) & Granodiorit Bumbulan (Tpb)",
            "host_rock_utama": "Formasi Tinombo (Teot) & Batuan Gunungapi Pani (Tppv)",
            "formasi": [
                ("Holosen", "Qal", "#FFF9C4", "..", "Endapan Aluvial", "Pasir, lempung, lanau, kerikil & kerakal sungai/pantai. Potensi emas plaser/letakan."),
                ("Plistosen Akhir", "Ql", "#E1F5FE", "oo", "Batugamping Terumbu", "Batugamping koral berwarna putih, pejal, sebagian terangkat membentuk perbukitan."),
                ("Plistosen", "Qpl", "#F0F4C3", "--", "Endapan Danau", "Batulempung abu-abu kecoklatan, sisipan batupasir halus-kasar, tebal hingga 94 m."),
                ("Plistosen", "Qpr", "#FFE0B2", "o.", "Endapan Sungai Tua", "Perselingan batupasir konglomeratan & konglomerat komponen andesit-diorit-granodiorit."),
                ("Pliosen Akhir", "TQpv", "#FFCCBC", "vv", "Batuan Gunungapi Pinogu", "Perselingan aglomerat, tuf andesit-dasit, dan lava andesit hingga basal."),
                ("Pliosen", "Tpb", "#F8BBD0", "++", "Granodiorit Bumbulan ★", "Intrusi granodiorit, granit, dasit & monzonit kuarsa. PEMBAWA PANAS & FLUIDA HIDROTERMAL."),
                ("Pliosen Awal", "Tpwv", "#D7CCC8", "^^", "Breksi Wobudu", "Breksi gunungapi komponen andesit-basal, tuf lapili, dan lava porfiritik menindih tak selaras Tmd."),
                ("Pliosen Awal", "Tppv", "#FFAB91", "vv", "Batuan Gunungapi Pani ★", "Lava dasit, lava andesit porfiritik, tuf & breksi. HOST ROCK UTAMA URAT EPITERMAL."),
                ("Miosen Tengah", "Tmd", "#C8E6C9", "==", "Formasi Dolokapa", "Batupasir wacke, batulanau, batulumpur, konglomerat dengan selingan tuf & lava andesit."),
                ("Miosen Tengah–Akhir", "Tmbo", "#F48FB1", "++", "Diorit Boliohuto ★", "Intrusi diorit hingga granodiorit (kuarsa s/d 20%). SUMBER UTAMA MINERALISASI EMAS-TEMBAGA."),
                ("Eosen – Miosen Awal", "Teot", "#B39DDB", "~~", "Formasi Tinombo ★", "Lava basal spilitan, andesit, breksi vulkanik, batupasir wacke & batugamping merah (Host Rock)."),
                ("Eosen – Oligosen", "Teog", "#90A4AE", "xx", "Gabro (Batuan Dasar)", "Gabro & mikrogabro holokristalin masif, terepidotkan & terkloritkan (Intrusi Tertua)."),
            ]
        }


# ==============================================================================
# 3. GENERATOR VISUALISASI KARTOGRAFI, STRATIGRAFI & METALURGI (MATPLOTLIB)
# ==============================================================================
def tambah_elemen_kartografi(ax, extent, judul_peta=""):
    xmin, xmax, ymin, ymax = extent
    dx = xmax - xmin
    dy = ymax - ymin

    ax.set_xlim(xmin, xmax)
    ax.set_ylim(ymin, ymax)
    ax.tick_params(labelsize=7, rotation=0)
    ax.grid(True, linestyle="--", linewidth=0.4, alpha=0.5, color="black")
    if judul_peta:
        ax.set_title(judul_peta, fontsize=9.8, fontweight="bold", pad=8, color="#122B4E")

    nx = xmax - 0.08 * dx
    ny = ymax - 0.14 * dy
    ax.annotate(
        "U", xy=(nx, ny + 0.07 * dy), xytext=(nx, ny),
        arrowprops=dict(facecolor="black", width=3, headwidth=8),
        ha="center", va="bottom", fontsize=9, fontweight="bold",
        bbox=dict(boxstyle="round,pad=0.2", fc="white", ec="black", alpha=0.85)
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
        bbox=dict(boxstyle="round,pad=0.15", fc="white", ec="none", alpha=0.8)
    )


def gambar_peta_inset_regional(extent, lokasi_admin):
    """Gambar 1: Peta Lokasi & Inset Regional Sulawesi / Gorontalo Dinamis sesuai Koordinat."""
    xmin, xmax, ymin, ymax = extent
    xc = (xmin + xmax) / 2.0
    yc = (ymin + ymax) / 2.0

    fig, (ax_reg, ax_lok) = plt.subplots(1, 2, figsize=(10.5, 4.5), gridspec_kw={"width_ratios": [1.2, 1]})
    fig.patch.set_facecolor("white")

    ax_reg.set_facecolor("#D6EAF8")
    daratan_x = [120.8, 121.4, 122.0, 122.6, 123.3, 124.2, 124.2, 123.4, 122.7, 122.1, 121.5, 120.8]
    daratan_y = [0.40, 0.45, 0.50, 0.52, 0.46, 0.55, 0.98, 0.92, 0.98, 1.02, 0.95, 0.85]
    ax_reg.fill(daratan_x, daratan_y, color="#E8DFCA", edgecolor="#5D4037", linewidth=1.2, label="Daratan Lengan Utara Sulawesi")

    # Batas skematis kabupaten di Gorontalo
    ax_reg.plot([122.05, 122.05], [0.50, 0.95], linestyle="--", color="#616161", linewidth=0.9)
    ax_reg.plot([122.62, 122.62], [0.52, 0.98], linestyle="--", color="#616161", linewidth=0.9)
    ax_reg.plot([123.12, 123.12], [0.48, 0.94], linestyle="--", color="#616161", linewidth=0.9)

    ax_reg.text(121.55, 0.72, "POHUWATO", fontsize=6.8, ha="center", color="#5D4037")
    ax_reg.text(122.33, 0.72, "BOALEMO", fontsize=7.2, fontweight="bold", ha="center", color="#3E2723")
    ax_reg.text(122.87, 0.74, "KAB.\nGORONTALO", fontsize=6.5, ha="center", color="#5D4037")
    ax_reg.text(123.42, 0.70, "BONE\nBOLANGO", fontsize=7.2, fontweight="bold", ha="center", color="#3E2723")
    ax_reg.text(122.5, 1.08, "LAUT SULAWESI", fontsize=8, fontstyle="italic", color="#154360", ha="center")
    ax_reg.text(122.5, 0.34, "TELUK TOMINI", fontsize=8, fontstyle="italic", color="#154360", ha="center")

    box_w = max(0.09, (xmax - xmin) * 2.5)
    box_h = max(0.09, (ymax - ymin) * 2.5)
    ax_reg.add_patch(patches.Rectangle((xc - box_w / 2, yc - box_h / 2), box_w, box_h, fill=False, edgecolor="red", linewidth=2.3, label="Lokasi Blok SHP (AOI)"))
    ax_reg.scatter([xc], [yc], color="red", s=50, zorder=5)

    reg_xmin = min(121.0, xc - 1.2)
    reg_xmax = max(123.9, xc + 1.2)
    ax_reg.set_xlim(reg_xmin, reg_xmax)
    ax_reg.set_ylim(0.28, 1.15)
    ax_reg.set_title("A. Peta Inset Regional Lengan Utara Sulawesi", fontsize=9.5, fontweight="bold", color="#122B4E")
    ax_reg.set_xlabel("Bujur Timur (°BT)", fontsize=8)
    ax_reg.set_ylabel("Lintang Utara (°LU)", fontsize=8)
    ax_reg.tick_params(labelsize=7)
    ax_reg.grid(True, linestyle=":", alpha=0.5)
    ax_reg.legend(loc="lower right", fontsize=7)

    ax_lok.set_facecolor("#F4F6F7")
    ax_lok.add_patch(patches.Rectangle((xmin, ymin), xmax - xmin, ymax - ymin, facecolor="#FCF3CF", edgecolor="#B7950B", linewidth=2))
    ax_lok.scatter([xc], [yc], color="#C0392B", s=65, marker="^", label="Pusat Blok AOI")
    ax_lok.text(xc, yc - (ymax - ymin) * 0.08, f"{lokasi_admin}\n({yc:.5f}°LU, {xc:.5f}°BT)", ha="center", fontsize=7.8, fontweight="bold", bbox=dict(fc="white", ec="#B7950B", alpha=0.9))
    tambah_elemen_kartografi(ax_lok, [xmin - (xmax - xmin) * 0.15, xmax + (xmax - xmin) * 0.15, ymin - (ymax - ymin) * 0.15, ymax + (ymax - ymin) * 0.15], "B. Geometri Poligon Blok (AOI)")
    ax_lok.set_xlabel("Bujur Timur (°BT)", fontsize=8)

    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig)
    return buf


def gambar_diagram_alir():
    """Gambar 2: Diagram Alir Metodologi Pemodelan Multi-Sensor & Validasi Lapangan."""
    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    ax.axis("off")
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 6.2)

    kotak = [
        (5.0, 5.7, 3.6, 0.55, "1. AKUISISI MULTI-SENSOR SATELIT & DETEKSI LEMBAR GEOLOGI\n(Copernicus DEM 10m, Sentinel-1 SAR, Sentinel-2, Landsat TIRS, SoilGrids)", "#122B4E", "white"),
        (2.3, 4.4, 3.9, 0.75, "2A. ANALISIS MORFOMETRI & HIDROLOGI\n• Elevasi, Slope, TPI (van Zuidam)\n• Priority-Flood & Pelacakan Hulu Float", "#1F618D", "white"),
        (7.7, 4.4, 3.9, 0.75, "2B. ANALISIS SPEKTRAL & STRUKTUR\n• Alterasi Oksida, Argilik, Silika\n• Ekstraksi Sesar Orde-1 & Orde-2 (SAR)", "#1F618D", "white"),
        (2.3, 3.0, 3.9, 0.75, "3A. INTEGRASI DATA LAPANGAN & AI\n• Tab 1 Float & Lup 10x\n• Tab 2 Tebing Urat & Tab 3 Profil Tanah", "#117864", "white"),
        (7.7, 3.0, 3.9, 0.75, "3B. PEMODELAN PROSPEKTIVITAS (MPI)\n• Pembobotan 9 Lapis Parameter\n• Pemetaan Litologi & Ketebalan Saprolit", "#117864", "white"),
        (5.0, 1.6, 5.6, 0.75, "4. INVENTARISASI MINERAL, ESTIMASI CADANGAN & DESAIN PENGOLAHAN\n• Penampang Bawah Permukaan & Tonase Zona Oksida vs Primer\n• Penentuan Flowsheet Metalurgi Berbasis Struktur Tanah", "#B47814", "white"),
        (5.0, 0.45, 4.4, 0.55, "5. REKOMENDASI EKSPLORASI LANJUTAN (TRENCHING, IP, DRILLING)", "#2C3E50", "white"),
    ]

    for cx, cy, w, h, teks, fc, tc in kotak:
        rect = patches.FancyBboxPatch((cx - w / 2, cy - h / 2), w, h, boxstyle="round,pad=0.08", facecolor=fc, edgecolor="#1B2631", linewidth=1.2)
        ax.add_patch(rect)
        ax.text(cx, cy, teks, ha="center", va="center", fontsize=7.8, fontweight="bold", color=tc)

    panah = [
        ((3.8, 5.4), (2.3, 4.8)),
        ((6.2, 5.4), (7.7, 4.8)),
        ((2.3, 4.0), (2.3, 3.4)),
        ((7.7, 4.0), (7.7, 3.4)),
        ((2.3, 2.6), (4.0, 2.0)),
        ((7.7, 2.6), (6.0, 2.0)),
        ((5.0, 1.2), (5.0, 0.75)),
    ]
    for p1, p2 in panah:
        ax.annotate("", xy=p2, xytext=p1, arrowprops=dict(arrowstyle="->", lw=1.6, color="#2C3E50"))

    ax.set_title("Diagram Alir Metodologi Eksplorasi Multi-Sensor, Validasi Lapangan, dan Desain Metalurgi", fontsize=10.8, fontweight="bold", color="#122B4E", pad=4)
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig)
    return buf


def gambar_kolom_stratigrafi(info_lembar):
    """Gambar 3: Kolom Stratigrafi Regional Dinamis sesuai Koordinat SHP."""
    formasi_list = info_lembar["formasi"]
    n_rows = len(formasi_list)
    row_h = 0.96
    top_y = n_rows * row_h + 0.3

    fig, ax = plt.subplots(figsize=(10.4, max(6.2, n_rows * 0.65)))
    ax.set_xlim(0, 12.5)
    ax.set_ylim(0, top_y + 0.9)
    ax.axis("off")

    headers = [
        (0.2, 1.7, "UMUR GEOLOGI"),
        (1.9, 1.2, "KODE"),
        (3.1, 2.1, "SIMBOL LITOLOGI"),
        (5.2, 2.8, "FORMASI / SATUAN BATUAN"),
        (8.0, 4.3, "DESKRIPSI LITOLOGI & PERAN MINERALISASI"),
    ]
    for x, w, title in headers:
        ax.add_patch(patches.Rectangle((x, top_y), w, 0.65, facecolor="#122B4E", edgecolor="black", lw=1))
        ax.text(x + w / 2, top_y + 0.32, title, ha="center", va="center", color="white", fontsize=8, fontweight="bold")

    for idx, (umur, kode, warna, hatch_pat, nama, desk) in enumerate(formasi_list):
        y = top_y - (idx + 1) * row_h
        is_target = "★" in nama
        edge_col = "#B71C1C" if is_target else "black"
        lw = 1.3 if is_target else 0.7

        ax.add_patch(patches.Rectangle((0.2, y), 1.7, row_h, facecolor="#F8F9F9", edgecolor="black", lw=0.7))
        ax.text(1.05, y + row_h / 2, umur, ha="center", va="center", fontsize=7.1, fontweight="bold")

        ax.add_patch(patches.Rectangle((1.9, y), 1.2, row_h, facecolor="#FFF3E0" if is_target else "white", edgecolor="black", lw=0.7))
        ax.text(2.5, y + row_h / 2, kode, ha="center", va="center", fontsize=8, fontweight="bold", color="#B71C1C" if is_target else "black")

        ax.add_patch(patches.Rectangle((3.1, y), 2.1, row_h, facecolor=warna, edgecolor=edge_col, lw=lw, hatch=hatch_pat))

        ax.add_patch(patches.Rectangle((5.2, y), 2.8, row_h, facecolor="#FFEBEE" if is_target else "white", edgecolor="black", lw=0.7))
        ax.text(5.3, y + row_h / 2, nama, ha="left", va="center", fontsize=7.5, fontweight="bold", color="#B71C1C" if is_target else "#122B4E")

        ax.add_patch(patches.Rectangle((8.0, y), 4.3, row_h, facecolor="#FFEBEE" if is_target else "white", edgecolor="black", lw=0.7))
        ax.text(8.1, y + row_h / 2, desk, ha="left", va="center", fontsize=6.8, wrap=True)

    ax.text(0.2, 0.05, f"Referensi: {info_lembar['nama_lembar']}. Tanda (★) = Pembawa sumber intrusi magmatik & batuan induk (host rock) utama.",
            fontsize=7.3, fontstyle="italic", color="#122B4E")
    ax.set_title(f"Kolom Stratigrafi Regional — {info_lembar['nama_lembar']}", fontsize=10.5, fontweight="bold", color="#122B4E", pad=6)

    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig)
    return buf


def gambar_zonasi_mineralisasi_vertikal():
    """Gambar 4: Diagram Skematis Zonasi Vertikal Endapan Bijih."""
    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 6)
    ax.axis("off")

    zona = [
        (0.5, 4.3, 5.2, 1.1, "#D84315", "ZONA OKSIDASI / GOSSAN (Di Atas Muka Air Tanah)\n• Pelindian sulfida oleh air hujan beroksigen -> kondisi asam\n• Mineral: Limonit, Hematit, Goetit, Kuarsa sisa, Emas bebas (Free-Milling)"),
        (0.5, 2.9, 5.2, 1.4, "#F57C00", "ZONA PENGAYAAN SUPERGEN (Tepat Di Bawah Muka Air Tanah)\n• Pengendapan ulang ion logam pada zona reduksi (kadar tertinggi)\n• Mineral: Kalkosit (Cu2S), Kovelit (CuS), Perak sekunder & Emas"),
        (0.5, 0.7, 5.2, 2.2, "#455A64", "ZONA PRIMER / HIPOGEN (Protore / Urat Hidrotermal Dalam)\n• Mineral sulfida primer belum teroksidasi, terikat dalam urat kuarsa\n• Mineral: Pirit (FeS2), Kalkopirit (CuFeS2), Bornit, Galena, Sfalerit, Au-Ag"),
    ]

    for x, y, w, h, col, txt in zona:
        ax.add_patch(patches.Rectangle((x, y), w, h, facecolor=col, edgecolor="black", lw=1.2, alpha=0.88))
        ax.text(x + 0.15, y + h / 2, txt, ha="left", va="center", color="white", fontsize=8, fontweight="bold")

    urat_x = [2.9, 3.3, 3.5, 3.1]
    urat_y = [0.7, 0.7, 5.4, 5.4]
    ax.fill(urat_x, urat_y, color="#FFF59D", edgecolor="#FBC02D", lw=1.5, alpha=0.85)
    ax.text(3.2, 5.55, "Singkapan Urat / Gossan", ha="center", fontsize=8, fontweight="bold", color="#B71C1C")

    ax.plot([0.3, 5.9], [4.3, 4.3], linestyle="--", color="#0288D1", lw=2.2)
    ax.text(6.0, 4.3, "◄ Muka Air Tanah\n    (Water Table)", va="center", fontsize=8, fontweight="bold", color="#0277BD")

    ax.add_patch(patches.FancyBboxPatch((6.1, 0.8), 3.6, 3.1, boxstyle="round,pad=0.12", facecolor="#F4F6F7", edgecolor="#122B4E", lw=1.2))
    ax.text(7.9, 3.6, "IMPLIKASI METALURGI & TAMBANG", ha="center", fontsize=8.5, fontweight="bold", color="#122B4E")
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
    ax.text(6.25, 2.15, implikasi, ha="left", va="center", fontsize=7.6, color="#212121")

    ax.set_title("Model Skematis Zonasi Vertikal Mineralisasi Hidrotermal (Guilbert & Park, 1986; Harraz, 2013)", fontsize=10.5, fontweight="bold", color="#122B4E", pad=6)
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig)
    return buf


def gambar_flowsheet_pengolahan_emas(tebal_saprolit_rata):
    """Gambar Baru: Diagram Alir Pengolahan Bijih Emas Berdasarkan Struktur Tanah & Zona Batuan."""
    fig, ax = plt.subplots(figsize=(10.2, 5.4))
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 6.6)
    ax.axis("off")

    # Header Jalur
    ax.add_patch(patches.Rectangle((0.3, 5.85), 5.4, 0.5, facecolor="#D84315", edgecolor="black"))
    ax.text(3.0, 6.1, f"JALUR A: ZONA OKSIDA / SAPROLIT LUNAK (0 – {tebal_saprolit_rata:.1f} m)\n(Kadar Lempung Tinggi, Emas Bebas / Free-Milling)", ha="center", va="center", color="white", fontsize=8, fontweight="bold")

    ax.add_patch(patches.Rectangle((6.3, 5.85), 5.4, 0.5, facecolor="#122B4E", edgecolor="black"))
    ax.text(9.0, 6.1, f"JALUR B: ZONA PRIMER / FRESH BEDROCK (> {tebal_saprolit_rata:.1f} m)\n(Batuan Keras Tersilisifikasi, Sulfida Pirit–Kalkopirit)", ha="center", va="center", color="white", fontsize=8, fontweight="bold")

    jalur_a = [
        (3.0, 5.15, "1A. Penggalian Mekanis (Excavator)\nTanpa Peledakan (Free Digging)"),
        (3.0, 4.20, "2A. Pencucian & Pemecah Lempung\n(Rotary Trommel Scrubber — cegah clay ball)"),
        (3.0, 3.25, "3A. Konsentrasi Gravitasi Primer\n(Centrifugal Concentrator & Shaking Table)"),
        (3.0, 2.30, "4A. Pelindian Sianidasi Tangki Tertutup\n(CIL — Carbon-in-Leach pH 10.5–11)"),
    ]
    jalur_b = [
        (9.0, 5.15, "1B. Pemboran & Peledakan (Blasting)\nSelektif pada Koridor Urat Kuarsa"),
        (9.0, 4.20, "2B. Peremukan Bertingkat\n(Jaw Crusher -> Cone Crusher)"),
        (9.0, 3.25, "3B. Penggerusan Halus (Ball Mill P80 < 75 µm)\n& Konsentrasi Gravitasi Emas Kasar"),
        (9.0, 2.30, "4B. Flotasi Buih (Froth Flotation Cu-Au)\n& Oksidasi Sulfida + CIL Intensif"),
    ]

    for cx, cy, txt in jalur_a:
        ax.add_patch(patches.FancyBboxPatch((cx - 2.5, cy - 0.32), 5.0, 0.64, boxstyle="round,pad=0.06", facecolor="#FBE9E7", edgecolor="#D84315", lw=1.1))
        ax.text(cx, cy, txt, ha="center", va="center", fontsize=7.6, fontweight="bold", color="#3E2723")

    for cx, cy, txt in jalur_b:
        ax.add_patch(patches.FancyBboxPatch((cx - 2.5, cy - 0.32), 5.0, 0.64, boxstyle="round,pad=0.06", facecolor="#EBF5FB", edgecolor="#122B4E", lw=1.1))
        ax.text(cx, cy, txt, ha="center", va="center", fontsize=7.6, fontweight="bold", color="#122B4E")

    # Kotak Peleburan & Pengelolaan Limbah Gabungan
    ax.add_patch(patches.FancyBboxPatch((3.3, 1.15), 5.4, 0.62, boxstyle="round,pad=0.08", facecolor="#B47814", edgecolor="black", lw=1.2))
    ax.text(6.0, 1.46, "5. ELUSI KARBON, ELEKTROWINNING & PELEBURAN (SMELTING)\nProduk Akhir: Dore Bullion (Au-Ag) & Konsentrat Tembaga (Cu) — 100% BEBAS MERKURI", ha="center", va="center", color="white", fontsize=7.8, fontweight="bold")

    ax.add_patch(patches.FancyBboxPatch((2.2, 0.22), 7.6, 0.58, boxstyle="round,pad=0.06", facecolor="#E8F8F5", edgecolor="#117864", lw=1.1))
    ax.text(6.0, 0.51, "6. DETOKSIFIKASI SIANIDA (INCO SO2/Udara), NETRALISASI KAPUR & DRY STACK TAILING\nPencegahan Air Asam Tambang (AMD) pada Tailing Sulfida", ha="center", va="center", color="#0E6251", fontsize=7.5, fontweight="bold")

    # Panah vertikal
    for x_col in [3.0, 9.0]:
        for y1, y2 in [(4.8, 4.55), (3.85, 3.60), (2.90, 2.65)]:
            ax.annotate("", xy=(x_col, y2), xytext=(x_col, y1), arrowprops=dict(arrowstyle="->", lw=1.4, color="black"))
    ax.annotate("", xy=(4.5, 1.8), xytext=(3.0, 1.95), arrowprops=dict(arrowstyle="->", lw=1.5, color="#D84315"))
    ax.annotate("", xy=(7.5, 1.8), xytext=(9.0, 1.95), arrowprops=dict(arrowstyle="->", lw=1.5, color="#122B4E"))
    ax.annotate("", xy=(6.0, 0.83), xytext=(6.0, 1.12), arrowprops=dict(arrowstyle="->", lw=1.5, color="#117864"))

    ax.set_title("Diagram Alir Pengolahan Emas & Mineral Ikutan Berbasis Struktur Tanah & Kedalaman Batuan", fontsize=10.5, fontweight="bold", color="#122B4E", pad=4)
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig)
    return buf


def gambar_peta_morfologi_dan_3d(data_raster, df_float, df_singkapan):
    """Peta Klasifikasi Morfologi van Zuidam (1985), Peta Slope, & Model Permukaan 3D."""
    dem = data_raster.get("dem")
    extent = data_raster.get("extent")
    if dem is None or extent is None:
        return None, None, None

    xmin, xmax, ymin, ymax = extent
    ny, nx = dem.shape
    xs = np.linspace(xmin, xmax, nx)
    ys = np.linspace(ymax, ymin, ny)
    XX, YY = np.meshgrid(xs, ys)

    # 1. Peta Klasifikasi Elevasi van Zuidam (1985)
    fig1, ax1 = plt.subplots(figsize=(8.2, 6.2))
    bounds = [0, 50, 200, 500, 1000, 3000]
    colors = ["#1B5E20", "#66BB6A", "#FFEE58", "#FFA726", "#D32F2F"]
    cmap = ListedColormap(colors)
    norm = BoundaryNorm(bounds, cmap.N)

    im = ax1.imshow(dem, extent=extent, cmap=cmap, norm=norm, aspect="auto")
    ax1.contour(XX, YY, dem, levels=10, colors="black", linewidths=0.35, alpha=0.45)

    if df_float is not None and len(df_float) > 0:
        ax1.scatter(df_float["lon"], df_float["lat"], c="#00E5FF", edgecolor="black", s=45, marker="o", label="Sampel Float/Sedimen", zorder=5)
    if df_singkapan is not None and len(df_singkapan) > 0:
        ax1.scatter(df_singkapan["lon"], df_singkapan["lat"], c="#FF1744", edgecolor="white", s=95, marker="^", label="Target Singkapan/Tebing", zorder=6)

    cbar = plt.colorbar(im, ax=ax1, fraction=0.036, pad=0.03, ticks=[25, 125, 350, 750, 1500])
    cbar.ax.set_yticklabels(["Dataran (<50m)", "Perbukitan Rendah (50-200m)", "Perbukitan Sedang (200-500m)", "Perbukitan Tinggi (500-1000m)", "Pegunungan (>1000m)"], fontsize=7.5)
    tambah_elemen_kartografi(ax1, extent, "Peta Klasifikasi Morfologi & Ketinggian (Klasifikasi van Zuidam, 1985)")
    ax1.legend(loc="lower right", fontsize=8, framealpha=0.9)

    buf_morf = io.BytesIO()
    plt.savefig(buf_morf, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig1)

    # 2. Peta Kemiringan Lereng (Slope)
    dx_m = ((xmax - xmin) * 111320.0) / max(1, nx)
    dy_m = ((ymax - ymin) * 110574.0) / max(1, ny)
    gy, gx = np.gradient(dem, dy_m, dx_m)
    slope_deg = np.degrees(np.arctan(np.hypot(gx, gy)))

    fig_slp, ax_slp = plt.subplots(figsize=(8.2, 6.2))
    s_bounds = [0, 8, 15, 25, 45, 90]
    s_colors = ["#E8F5E9", "#A5D6A7", "#FFF59D", "#FFB74D", "#E53935"]
    cmap_s = ListedColormap(s_colors)
    norm_s = BoundaryNorm(s_bounds, cmap_s.N)
    im_s = ax_slp.imshow(slope_deg, extent=extent, cmap=cmap_s, norm=norm_s, aspect="auto")
    if df_singkapan is not None and len(df_singkapan) > 0:
        ax_slp.scatter(df_singkapan["lon"], df_singkapan["lat"], c="blue", edgecolor="white", s=90, marker="^", label="Singkapan Target", zorder=6)
    cbar_s = plt.colorbar(im_s, ax=ax_slp, fraction=0.036, pad=0.03, ticks=[4, 11.5, 20, 35, 65])
    cbar_s.ax.set_yticklabels(["Datar-Landai (0-8°)", "Miring (8-15°)", "Agak Curam (15-25°)", "Curam (25-45°)", "Sangat Curam (>45°)"], fontsize=7.5)
    tambah_elemen_kartografi(ax_slp, extent, "Peta Kemiringan Lereng (Slope) untuk Kelayakan Akses & Tambang Terbuka")
    ax_slp.legend(loc="lower right", fontsize=8)
    buf_slope = io.BytesIO()
    plt.savefig(buf_slope, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig_slp)

    # 3. Model Permukaan Medan 3D
    fig2 = plt.figure(figsize=(8.6, 5.8))
    ax2 = fig2.add_subplot(111, projection="3d")
    step = max(1, min(nx, ny) // 80)
    surf = ax2.plot_surface(XX[::step, ::step], YY[::step, ::step], dem[::step, ::step], cmap="terrain", linewidth=0, antialiased=True, alpha=0.92)
    ax2.view_init(elev=35, azim=-125)
    ax2.set_title("Model Permukaan Topografi 3D & Fisiografi Blok Penelitian", fontsize=10.5, fontweight="bold", color="#122B4E")
    ax2.set_xlabel("Bujur (°BT)", fontsize=8, labelpad=6)
    ax2.set_ylabel("Lintang (°LU)", fontsize=8, labelpad=6)
    ax2.set_zlabel("Elevasi (mdpl)", fontsize=8, labelpad=6)
    ax2.tick_params(labelsize=7)
    fig2.colorbar(surf, ax=ax2, shrink=0.55, aspect=12, label="Elevasi (mdpl)")

    buf_3d = io.BytesIO()
    plt.savefig(buf_3d, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig2)

    return buf_morf, buf_slope, buf_3d


def gambar_peta_multipanel_satelit(data_raster, df_singkapan):
    """Peta Multi-Panel 4 Indeks Satelit (SAR Lineament, Alterasi Oksida, Argilik, Silika)."""
    extent = data_raster.get("extent")
    if extent is None:
        return None

    panel_keys = [
        ("sar_lineament", "A. Kerapatan Sesar & Kelurusan (Sentinel-1 SAR)", "magma"),
        ("alt_oksida", "B. Indeks Alterasi Oksida Besi / Gossan (Sentinel-2)", "YlOrRd"),
        ("alt_argilik", "C. Indeks Alterasi Argilik / Lempung (SWIR)", "PuBuGn"),
        ("alt_silika", "D. Indeks Alterasi Silisifikasi / Kuarsa (TIR)", "plasma"),
    ]

    fig, axes = plt.subplots(2, 2, figsize=(10.2, 8.2))
    axes = axes.flatten()

    for idx, (key, title, cmap_name) in enumerate(panel_keys):
        ax = axes[idx]
        arr = data_raster.get(key)
        if arr is None:
            arr = data_raster.get("mpi", np.zeros((50, 50)))
        im = ax.imshow(arr, extent=extent, cmap=cmap_name, aspect="auto")
        if df_singkapan is not None and len(df_singkapan) > 0:
            ax.scatter(df_singkapan["lon"], df_singkapan["lat"], c="cyan", edgecolor="black", s=45, marker="^", zorder=5)
        plt.colorbar(im, ax=ax, fraction=0.042, pad=0.02)
        tambah_elemen_kartografi(ax, extent, title)

    plt.suptitle("Analisis Multi-Sensor Satelit: Kontrol Struktur & Zonasi Alterasi Hidrotermal", fontsize=11.5, fontweight="bold", color="#122B4E", y=1.01)
    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig)
    return buf


def gambar_peta_saprolit_geologi_mpi(data_raster, df_float, df_singkapan, info_lembar):
    """Peta Ketebalan Saprolit, Peta Geologi Satelit, dan Peta Prospektivitas MPI."""
    extent = data_raster.get("extent")
    if extent is None:
        return None, None, None

    # 1. Peta Ketebalan Saprolit (SoilGrids)
    sap = data_raster.get("saprolit")
    buf_sap = None
    if sap is not None:
        fig_s, ax_s = plt.subplots(figsize=(8.2, 6.2))
        im_s = ax_s.imshow(sap, extent=extent, cmap="YlOrBr", aspect="auto")
        if df_singkapan is not None and len(df_singkapan) > 0:
            ax_s.scatter(df_singkapan["lon"], df_singkapan["lat"], c="red", edgecolor="white", s=90, marker="^", label="Singkapan Target", zorder=6)
        plt.colorbar(im_s, ax=ax_s, fraction=0.036, pad=0.03, label="Ketebalan Zona Lapuk / Saprolit (meter)")
        tambah_elemen_kartografi(ax_s, extent, "Peta Ketebalan Lapisan Saprolit & Zona Oksida (ISRIC SoilGrids & DEM)")
        ax_s.legend(loc="lower right", fontsize=8)
        buf_sap = io.BytesIO()
        plt.savefig(buf_sap, format="png", dpi=220, bbox_inches="tight")
        plt.close(fig_s)

    # 2. Peta Geologi Lokal Satelit
    geol = data_raster.get("geologi")
    buf_geol = None
    if geol is not None:
        fig1, ax1 = plt.subplots(figsize=(8.2, 6.2))
        cmap_g = ListedColormap(["#8D6E63", "#FF8A65", "#FFEE58", "#A5D6A7"])
        im1 = ax1.imshow(geol, extent=extent, cmap=cmap_g, vmin=0, vmax=3, aspect="auto")
        if df_singkapan is not None and len(df_singkapan) > 0:
            ax1.scatter(df_singkapan["lon"], df_singkapan["lat"], c="red", edgecolor="white", s=95, marker="^", label="Singkapan Terverifikasi", zorder=6)
        cbar1 = plt.colorbar(im1, ax=ax1, fraction=0.036, pad=0.03, ticks=[0.37, 1.12, 1.87, 2.62])
        cbar1.ax.set_yticklabels([
            f"Intrusif ({info_lembar['intrusif_utama'][:24]})",
            f"Vulkanik ({info_lembar['host_rock_utama'][:24]})",
            "Zona Alterasi Hidrotermal",
            "Endapan Aluvial Kuarter (Qal)"
        ], fontsize=7.2)
        tambah_elemen_kartografi(ax1, extent, "Peta Sebaran Satuan Batuan Lokal Berbasis Klasifikasi Multi-Spektral")
        ax1.legend(loc="lower right", fontsize=8)
        buf_geol = io.BytesIO()
        plt.savefig(buf_geol, format="png", dpi=220, bbox_inches="tight")
        plt.close(fig1)

    # 3. Peta Prospektivitas Mineral Terpadu (MPI)
    mpi = data_raster.get("mpi")
    buf_mpi = None
    if mpi is not None:
        fig2, ax2 = plt.subplots(figsize=(8.4, 6.4))
        im2 = ax2.imshow(mpi, extent=extent, cmap="turbo", vmin=0, vmax=1, aspect="auto")
        xmin, xmax, ymin, ymax = extent
        ny, nx = mpi.shape
        XX, YY = np.meshgrid(np.linspace(xmin, xmax, nx), np.linspace(ymax, ymin, ny))
        ax2.contour(XX, YY, mpi, levels=[0.65, 0.80], colors=["white", "yellow"], linewidths=[1.0, 1.4])

        if df_float is not None and len(df_float) > 0:
            ax2.scatter(df_float["lon"], df_float["lat"], c="#00E5FF", edgecolor="black", s=45, label="Titik Float / Stream", zorder=5)
        if df_singkapan is not None and len(df_singkapan) > 0:
            ax2.scatter(df_singkapan["lon"], df_singkapan["lat"], c="#FF1744", edgecolor="white", s=110, marker="^", label="Target Prospek Utama", zorder=6)
            for _, r in df_singkapan.iterrows():
                ax2.annotate(str(r.get("kode", "")), (r["lon"], r["lat"]), xytext=(4, 4), textcoords="offset points",
                             fontsize=7.5, fontweight="bold", color="white", bbox=dict(boxstyle="round,pad=0.15", fc="black", alpha=0.65))

        plt.colorbar(im2, ax=ax2, fraction=0.036, pad=0.03, label="Indeks Prospektivitas Mineral (MPI 0.0 - 1.0)")
        tambah_elemen_kartografi(ax2, extent, "Peta Prospektivitas Mineral Terpadu (MPI) & Zona Prioritas Target")
        ax2.legend(loc="lower right", fontsize=8)
        buf_mpi = io.BytesIO()
        plt.savefig(buf_mpi, format="png", dpi=220, bbox_inches="tight")
        plt.close(fig2)

    return buf_sap, buf_geol, buf_mpi


def gambar_tiga_penampang_dan_statistik(data_raster, df_singkapan):
    """Menghasilkan 3 Penampang Melintang (Utara, Tengah, Selatan) & Grafik Statistik MPI."""
    dem = data_raster.get("dem")
    saprolit = data_raster.get("saprolit")
    mpi = data_raster.get("mpi")
    extent = data_raster.get("extent")
    if dem is None or extent is None:
        return [], None

    xmin, xmax, ymin, ymax = extent
    ny, nx = dem.shape
    jarak_km = np.linspace(0, (xmax - xmin) * 111.32, nx)

    lintasan_list = [
        ("Lintasan A–A' (Sektor Utara Blok Kajian)", int(ny * 0.25)),
        ("Lintasan B–B' (Sektor Tengah / Zona Inti Blok Kajian)", int(ny * 0.50)),
        ("Lintasan C–C' (Sektor Selatan Blok Kajian)", int(ny * 0.75)),
    ]

    hasil_penampang = []
    for judul_lintasan, row_idx in lintasan_list:
        row_idx = min(ny - 1, max(0, row_idx))
        profil_elev = dem[row_idx, :]
        profil_sap = saprolit[row_idx, :] if saprolit is not None else np.full_like(profil_elev, 12.0)
        profil_bedrock = profil_elev - profil_sap

        fig1, ax1 = plt.subplots(figsize=(9.5, 3.8))
        ax1.fill_between(jarak_km, profil_bedrock, profil_elev, color="#D84315", alpha=0.75, label="Lapisan Tanah Lapuk / Saprolit & Zona Oksida")
        ax1.fill_between(jarak_km, np.min(profil_bedrock) - 30, profil_bedrock, color="#546E7A", alpha=0.85, label="Batuan Dasar Segar (Fresh Bedrock / Zona Hipogen)")
        ax1.plot(jarak_km, profil_elev, color="black", lw=1.5, label="Permukaan Topografi (DEM)")

        if df_singkapan is not None and len(df_singkapan) > 0:
            for _, r in df_singkapan.head(4).iterrows():
                jx = (r["lon"] - xmin) / max(1e-9, (xmax - xmin)) * jarak_km[-1]
                idx_x = min(nx - 1, max(0, int((r["lon"] - xmin) / max(1e-9, (xmax - xmin)) * (nx - 1))))
                ez = profil_elev[idx_x]
                ax1.plot([jx, jx], [ez - 35, ez], color="#FFD600", lw=2.3, linestyle="--")
                ax1.scatter([jx], [ez], color="red", s=60, marker="v", zorder=6)
                ax1.text(jx, ez + 5, str(r.get("kode", "Target")), ha="center", fontsize=7.2, fontweight="bold", bbox=dict(fc="white", ec="red", pad=1.0))

        ax1.set_title(f"Penampang Geologi Melintang Barat–Timur: {judul_lintasan}", fontsize=9.8, fontweight="bold", color="#122B4E")
        ax1.set_xlabel("Jarak Lintasan Barat – Timur (km)", fontsize=8.5)
        ax1.set_ylabel("Elevasi (mdpl)", fontsize=8.5)
        ax1.grid(True, linestyle="--", alpha=0.4)
        ax1.legend(loc="lower right", fontsize=7.3)
        buf_cs = io.BytesIO()
        plt.savefig(buf_cs, format="png", dpi=220, bbox_inches="tight")
        plt.close(fig1)
        hasil_penampang.append((f"Penampang Geologi Melintang Barat–Timur ({judul_lintasan})", buf_cs))

    buf_stat = None
    if mpi is not None:
        fig2, (ax_h, ax_b) = plt.subplots(1, 2, figsize=(9.6, 3.9))
        vals = mpi.flatten()
        vals = vals[~np.isnan(vals)]
        ax_h.hist(vals, bins=25, color="#1F618D", edgecolor="white", alpha=0.9)
        ax_h.axvline(0.65, color="orange", linestyle="--", lw=1.5, label="Ambang Prospek Sedang (0.65)")
        ax_h.axvline(0.80, color="red", linestyle="--", lw=1.5, label="Ambang Prospek Tinggi (0.80)")
        ax_h.set_title("Distribusi Frekuensi Nilai MPI Blok AOI", fontsize=9.5, fontweight="bold", color="#122B4E")
        ax_h.set_xlabel("Nilai MPI (0.0 – 1.0)", fontsize=8)
        ax_h.set_ylabel("Jumlah Piksel (10m x 10m)", fontsize=8)
        ax_h.legend(fontsize=7.2)
        ax_h.grid(True, alpha=0.3)

        p_rendah = np.mean(vals < 0.50) * 100
        p_sedang = np.mean((vals >= 0.50) & (vals < 0.65)) * 100
        p_tinggi = np.mean((vals >= 0.65) & (vals < 0.80)) * 100
        p_sangat = np.mean(vals >= 0.80) * 100
        kategori = ["Latar Belakang\n(<0.50)", "Anomali Lemah\n(0.50-0.65)", "Prospek Sedang\n(0.65-0.80)", "Prioritas Tinggi\n(>=0.80)"]
        persen = [p_rendah, p_sedang, p_tinggi, p_sangat]
        bars = ax_b.bar(kategori, persen, color=["#95A5A6", "#F4D03F", "#E67E22", "#C0392B"], edgecolor="black")
        for b, pct in zip(bars, persen):
            ax_b.text(b.get_x() + b.get_width() / 2, b.get_height() + 1, f"{pct:.1f}%", ha="center", fontsize=8, fontweight="bold")
        ax_b.set_ylim(0, max(persen) + 12)
        ax_b.set_title("Proporsi Luas Zonasi Prospektivitas Mineral", fontsize=9.5, fontweight="bold", color="#122B4E")
        ax_b.set_ylabel("Persentase Luas AOI (%)", fontsize=8)
        ax_b.tick_params(labelsize=7.5)
        ax_b.grid(axis="y", alpha=0.3)

        plt.tight_layout()
        buf_stat = io.BytesIO()
        plt.savefig(buf_stat, format="png", dpi=220, bbox_inches="tight")
        plt.close(fig2)

    return hasil_penampang, buf_stat


def gambar_peta_zoom_klaster(data_raster, df_float, df_singkapan):
    """Menghasilkan peta zoom detail untuk setiap klaster maupun setiap stasiun target."""
    mpi = data_raster.get("mpi")
    extent = data_raster.get("extent")
    if mpi is None or extent is None or df_singkapan is None or len(df_singkapan) == 0:
        return []

    hasil_peta = []
    if "klaster" in df_singkapan.columns:
        grup = df_singkapan.groupby("klaster")
    else:
        grup = [("Klaster Target Utama", df_singkapan)]

    xmin, xmax, ymin, ymax = extent
    for nama_klaster, sub_df in grup:
        clon_min, clon_max = sub_df["lon"].min(), sub_df["lon"].max()
        clat_min, clat_max = sub_df["lat"].min(), sub_df["lat"].max()
        pad_x = max(0.004, (clon_max - clon_min) * 0.45)
        pad_y = max(0.004, (clat_max - clat_min) * 0.45)
        z_ext = [max(xmin, clon_min - pad_x), min(xmax, clon_max + pad_x), max(ymin, clat_min - pad_y), min(ymax, clat_max + pad_y)]

        fig, ax = plt.subplots(figsize=(7.8, 5.6))
        ax.imshow(mpi, extent=extent, cmap="turbo", vmin=0, vmax=1, aspect="auto")
        if df_float is not None and len(df_float) > 0:
            ax.scatter(df_float["lon"], df_float["lat"], c="#00E5FF", edgecolor="black", s=55, label="Float / Sedimen")
        ax.scatter(sub_df["lon"], sub_df["lat"], c="#FF1744", edgecolor="white", s=130, marker="^", label="Singkapan Target")
        for _, r in sub_df.iterrows():
            ax.annotate(str(r.get("kode", "ST")), (r["lon"], r["lat"]), xytext=(5, 5), textcoords="offset points",
                        fontsize=8, fontweight="bold", color="white", bbox=dict(boxstyle="round,pad=0.2", fc="#122B4E", alpha=0.85))

        tambah_elemen_kartografi(ax, z_ext, f"Peta Detail Stasiun Pengambilan Data — {nama_klaster}")
        ax.legend(loc="lower right", fontsize=8)
        buf = io.BytesIO()
        plt.savefig(buf, format="png", dpi=220, bbox_inches="tight")
        plt.close(fig)
        hasil_peta.append((f"Peta Stasiun Pengambilan Data & Sebaran Anomali MPI — {nama_klaster}", buf))

    return hasil_peta


# ==============================================================================
# 4. FUNGSI UTAMA PEMBUATAN DOKUMEN WORD (4 BAB KOMPREHENSIF ~40-50 HALAMAN)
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

    for sec in doc.sections:
        sec.top_margin = Inches(0.95)
        sec.bottom_margin = Inches(0.95)
        sec.left_margin = Inches(1.05)
        sec.right_margin = Inches(0.95)
        sec.different_first_page_header_footer = True

        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run(f"LAPORAN EKSPLORASI GEOLOGI, STRATIGRAFI & METALURGI — {nama_proyek.upper()}")
        rh.font.name = "Calibri"
        rh.font.size = Pt(8.5)
        rh.font.color.rgb = WARNA_ABU

        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rf1 = ftr.add_run("Dokumen Teknis Eksplorasi Multi-Sensor & Validasi Lapangan  |  Halaman ")
        rf1.font.name = "Calibri"
        rf1.font.size = Pt(8.5)
        rf1.font.color.rgb = WARNA_ABU
        rf_pg = ftr.add_run()
        rf_pg.font.name = "Calibri"
        rf_pg.font.size = Pt(8.5)
        rf_pg.font.color.rgb = WARNA_ABU
        add_page_number_to_run(rf_pg)

    daftar_tabel_log = []
    daftar_gambar_log = []

    # Deteksi otomatis Lembar Geologi berdasarkan koordinat SHP
    extent = data_raster.get("extent", [122.25, 122.30, 0.50, 0.55])
    info_lembar = deteksi_lembar_geologi(extent)

    xmin, xmax, ymin, ymax = extent
    luas_ha = abs((xmax - xmin) * 111.32 * (ymax - ymin) * 111.32) * 100.0
    dem = data_raster.get("dem")
    mpi = data_raster.get("mpi")
    saprolit = data_raster.get("saprolit")

    elev_min = float(np.nanmin(dem)) if dem is not None else 45.0
    elev_max = float(np.nanmax(dem)) if dem is not None else 480.0
    mpi_max = float(np.nanmax(mpi)) if mpi is not None else 0.88
    mpi_mean = float(np.nanmean(mpi)) if mpi is not None else 0.54
    luas_prospek_tinggi_ha = float(np.mean(mpi >= 0.80)) * luas_ha if mpi is not None else luas_ha * 0.08
    luas_prospek_sedang_ha = float(np.mean((mpi >= 0.65) & (mpi < 0.80))) * luas_ha if mpi is not None else luas_ha * 0.16
    tebal_saprolit_rata = float(np.nanmean(saprolit)) if saprolit is not None else 11.5

    jml_float = len(df_float) if df_float is not None else 0
    jml_singkapan = len(df_singkapan) if df_singkapan is not None else 0
    jml_tanah = len(df_tanah) if df_tanah is not None else 0

    # ==========================================================================
    # HALAMAN SAMPUL & LEMBAR PENGESAHAN
    # ==========================================================================
    p_top = doc.add_paragraph()
    p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_top.paragraph_format.space_before = Pt(32)
    r_sub = p_top.add_run("LAPORAN TEKNIS EKSPLORASI GEOLOGI, STRATIGRAFI & PROSPEKSI MINERAL")
    r_sub.bold = True
    r_sub.font.name = "Calibri"
    r_sub.font.size = Pt(13)
    r_sub.font.color.rgb = WARNA_SEKUNDER

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(12)
    p_title.paragraph_format.space_after = Pt(10)
    r_ttl = p_title.add_run(nama_proyek.upper())
    r_ttl.bold = True
    r_ttl.font.name = "Calibri"
    r_ttl.font.size = Pt(22)
    r_ttl.font.color.rgb = WARNA_PRIMER

    p_loc = doc.add_paragraph()
    p_loc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_loc.paragraph_format.space_after = Pt(24)
    r_loc = p_loc.add_run(
        f"Wilayah Administratif: {lokasi_admin}\n"
        f"Korelasi Regional: {info_lembar['nama_lembar']}\n"
        f"Integrasi Multi-Sensor Satelit Resolusi Tinggi, Estimasi Cadangan & Desain Metalurgi"
    )
    r_loc.font.name = "Calibri"
    r_loc.font.size = Pt(11)
    r_loc.font.color.rgb = WARNA_ABU

    meta_rows = [
        ["Koordinat Geografis Blok (AOI)", f"{ymin:.5f}° – {ymax:.5f}° LU  |  {xmin:.5f}° – {xmax:.5f}° BT"],
        ["Luas Area Kajian (AOI)", f"{luas_ha:,.2f} Hektar ({luas_ha / 100.0:,.2f} km²)"],
        ["Referensi Peta Geologi Regional", info_lembar["nama_lembar"]],
        ["Komoditas Target Utama", "Emas (Au), Perak (Ag), Tembaga (Cu) & Mineral Sulfida-Oksida Ikutan"],
        ["Dataset Satelit & Spasial", "Copernicus DEM (10m), Sentinel-1 SAR, Sentinel-2 SR, Landsat 8/9 TIRS, SoilGrids"],
        ["Data Verifikasi Lapangan", f"{jml_float} Sampel Float/Stream, {jml_singkapan} Singkapan Tebing/Urat, {jml_tanah} Profil Tanah"],
        ["Zona Prospek Prioritas Tinggi", f"{luas_prospek_tinggi_ha:,.2f} Ha (Indeks MPI Maksimum: {mpi_max:.3f})"],
        ["Ketebalan Saprolit Rata-Rata", f"{tebal_saprolit_rata:.1f} meter (Panduan Desain Pengolahan Oksida vs Primer)"],
    ]
    tbl_cov = doc.add_table(rows=len(meta_rows), cols=2)
    tbl_cov.alignment = WD_TABLE_ALIGNMENT.CENTER
    for idx, (k, v) in enumerate(meta_rows):
        c0, c1 = tbl_cov.rows[idx].cells
        set_cell_shading(c0, "122B4E")
        set_cell_shading(c1, "F4F6F9")
        set_cell_margins(c0, 85, 85, 115, 115)
        set_cell_margins(c1, 85, 85, 115, 115)
        c0.width = Inches(2.4)
        c1.width = Inches(3.9)
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(k)
        r0.bold = True
        r0.font.size = Pt(9.5)
        r0.font.color.rgb = RGBColor(255, 255, 255)
        p1 = c1.paragraphs[0]
        p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(v)
        r1.bold = True
        r1.font.size = Pt(9.5)
        r1.font.color.rgb = WARNA_TEKS

    p_foot_cov = doc.add_paragraph()
    p_foot_cov.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_foot_cov.paragraph_format.space_before = Pt(38)
    rfc = p_foot_cov.add_run("TIM EKSPLORASI GEOLOGI, PENGINDERAAN JAUH & METALURGI MINERAL\nINDONESIA — 2026")
    rfc.bold = True
    rfc.font.size = Pt(11)
    rfc.font.color.rgb = WARNA_PRIMER

    # ==========================================================================
    # KATA PENGANTAR, RINGKASAN EKSEKUTIF & DAFTAR ISI
    # ==========================================================================
    doc.add_page_break()
    tambah_subbab(doc, "KATA PENGANTAR", level=1)
    tambah_paragraf(
        doc,
        f"Puji syukur ke hadirat Tuhan Yang Maha Esa atas tersusunnya laporan teknis berjudul "
        f"\"Laporan Eksplorasi Geologi, Stratigrafi, dan Evaluasi Potensi Sumber Daya Mineral {nama_proyek}\" "
        f"yang berlokasi di {lokasi_admin}. Laporan ini disusun untuk memberikan gambaran komprehensif mengenai "
        f"tatanan stratigrafi, deliniasi zona prospek mineral berbasis multi-sensor satelit, inventarisasi "
        f"himpunan mineral logam maupun ikutan, estimasi potensi cadangan awal, serta rekomendasi metode pengolahan "
        f"bijih emas yang disesuaikan dengan karakteristik struktur tanah dan batuan di lapangan."
    )

    tambah_subbab(doc, "RINGKASAN EKSEKUTIF", level=1)
    tambah_kotak_callout(
        doc,
        "INTISARI TEMUAN GEOLOGI, SATELIT, CADANGAN & DESAIN PENGOLAHAN EMAS",
        f"1. Korelasi Geologi Regional Otomatis: Berdasarkan koordinat poligon kajian ({ymin:.4f}°LU, {xmin:.4f}°BT), "
        f"wilayah ini dikorelasikan secara geologis dengan {info_lembar['nama_lembar']}, di mana sistem mineralisasi "
        f"dikontrol oleh intrusi {info_lembar['intrusif_utama']} yang menerobos {info_lembar['host_rock_utama']}.\n"
        f"2. Delimitasi Zona Prospek Satelit: Dari total area {luas_ha:,.2f} Ha (elevasi {elev_min:.0f}–{elev_max:.0f} mdpl), "
        f"integrasi 9 parameter multi-sensor mengidentifikasi zona prospek prioritas tinggi (MPI >= 0,80) seluas "
        f"{luas_prospek_tinggi_ha:,.2f} Ha dan prospek sedang (MPI 0,65–0,80) seluas {luas_prospek_sedang_ha:,.2f} Ha.\n"
        f"3. Implikasi Struktur Tanah terhadap Pengolahan Emas: Ketebalan zona tanah lapuk/saprolit rata-rata "
        f"mencapai {tebal_saprolit_rata:.1f} m dengan kandungan lempung lapukan tinggi. Oleh karena itu, ekstraksi bijih "
        f"zona dangkal (0–{tebal_saprolit_rata:.1f} m) wajib menggunakan unit Rotary Trommel Scrubber untuk memecah "
        f"gumpalan lempung sebelum konsentrasi gravitasi dan pelindian sianidasi tangki tertutup (CIL) bebas merkuri, "
        f"sedangkan zona primer (> {tebal_saprolit_rata:.1f} m) memerlukan peremukan halus dan flotasi sulfida."
    )

    doc.add_page_break()
    tambah_subbab(doc, "DAFTAR ISI", level=1)
    tambah_paragraf(
        doc,
        "(Klik kanan pada area Daftar Isi di Microsoft Word lalu pilih 'Update Field' -> 'Update entire table' "
        "untuk menampilkan nomor halaman otomatis seluruh bab dan subbab).",
        italic=True, size=9, color=WARNA_ABU
    )
    p_toc = doc.add_paragraph()
    add_toc_field(p_toc)

    # ==========================================================================
    # BAB I. PENDAHULUAN & METODOLOGI PEMODELAN MULTI-SENSOR
    # ==========================================================================
    tambah_heading_bab(doc, "I", "PENDAHULUAN & METODOLOGI PEMODELAN MULTI-SENSOR")

    tambah_subbab(doc, "1.1 Latar Belakang & Tujuan Eksplorasi", level=1)
    tambah_paragraf(
        doc,
        f"Wilayah Gorontalo dan lengan utara Sulawesi berada pada sabuk metalogenik busur magmatik Tersier yang "
        f"menyimpan potensi besar endapan emas epitermal, porfiri tembaga-emas, serta cebakan aluvial (plaser). "
        f"Penyelidikan pada blok {nama_proyek} di {lokasi_admin} dirancang untuk memadukan pemodelan penginderaan jauh "
        f"multi-sensor satelit resolusi tinggi dengan observasi langsung singkapan batuan, sampel float sungai, dan "
        f"profil pelapukan tanah di lapangan."
    )
    tambah_paragraf(
        doc,
        "Tujuan utama dari penyusunan laporan teknis ini meliputi: (a) menentukan kerangka stratigrafi regional dan "
        "lokal sesuai koordinat geografis blok kajian; (b) memetakan anomali struktur sesar, zona alterasi hidrotermal, "
        "dan ketebalan lapisan saprolit menggunakan lima sensor satelit; (c) menginventarisasi jenis mineral bijih "
        "dan mineral penyerta; (d) menghitung potensi volume, tonase, dan estimasi sumber daya awal; serta "
        "(e) merumuskan metode pengolahan emas yang tepat guna berdasarkan karakteristik struktur tanah dan batuan."
    )

    tambah_subbab(doc, "1.2 Lokasi Geografis & Peta Inset Regional", level=1)
    tambah_paragraf(
        doc,
        f"Secara geografis, blok kajian berada pada koordinat {ymin:.5f}°–{ymax:.5f}° LU dan {xmin:.5f}°–{xmax:.5f}° BT "
        f"dengan total luas {luas_ha:,.2f} hektar ({luas_ha / 100.0:,.2f} km²). Posisi regional blok kajian terhadap "
        f"kabupaten di Provinsi Gorontalo dan Lengan Utara Sulawesi diperlihatkan pada Gambar 1."
    )
    buf_inset = gambar_peta_inset_regional(extent, lokasi_admin)
    tambah_gambar_dengan_caption(
        doc, buf_inset, daftar_gambar_log,
        f"Peta Lokasi Penelitian {nama_proyek} ({lokasi_admin}) dan Peta Inset Regional Lengan Utara Sulawesi", width_in=6.3
    )

    tambah_subbab(doc, "1.3 Spesifikasi Multi-Sensor Satelit & Pembobotan 9 Parameter MPI", level=1)
    tambah_paragraf(
        doc,
        "Untuk memaksimalkan akurasi prediksi lokasi cebakan mineral, pemodelan mengintegrasikan lima sumber dataset "
        "satelit yang diekstraksi menjadi 9 lapisan parameter pembobotan Mineral Prospectivity Index (MPI):"
    )

    sat_headers = ["No", "Parameter & Sensor Satelit", "Resolusi", "Bobot MPI", "Signifikansi Geologis & Eksplorasi"]
    sat_rows = [
        ["1", "Kelurusan Sesar Radar (Sentinel-1 SAR VV/VH)", "10 m", "18%", "Mendeteksi koridor sesar Orde-1 & Orde-2 pembawa fluida di bawah kanopi hutan."],
        ["2", "Indeks Alterasi Silisifikasi (Landsat 8/9 TIR & SWIR)", "10 m", "16%", "Mengidentifikasi zona urat kuarsa masif dan tudung silika (silica cap)."],
        ["3", "Indeks Alterasi Argilik / Lempung (Sentinel-2 Band 11/12)", "10 m", "15%", "Memetakan selubung alterasi lempung (kaolinit, illit, smektit) di sekitar urat."],
        ["4", "Indeks Oksida Besi / Gossan (Sentinel-2 Band 4/2)", "10 m", "14%", "Mendeteksi tudung besi hasil oksidasi mineral pirit & kalkopirit di permukaan."],
        ["5", "Indeks Mineral Fero / Klorit-Epidot (Sentinel-2 Band 11/8A)", "10 m", "10%", "Mengidentifikasi zona alterasi propilitik luar yang mengelilingi sistem hidrotermal."],
        ["6", "Punggungan Morfotektonik / TPI (Copernicus DEM)", "10 m", "8%", "Membedakan punggungan batuan tersilisifikasi keras terhadap lembah tererosi."],
        ["7", "Kerapatan Akumulasi Aliran Sungai (Priority-Flood DEM)", "10 m", "7%", "Menentukan jalur transportasi mekanis sampel float & lokasi jebakan plaser."],
        ["8", "Kedalaman Batuan Dasar & Saprolit (ISRIC SoilGrids)", "10 m", "7%", "Menilai ketebalan zona pelapukan oksida dan rasio pengupasan tanah penutup."],
        ["9", "Proksimitas Kontak Intrusi–Vulkanik (Klasifikasi Spektral)", "10 m", "5%", "Menandai zona kontak termal antara tubuh intrusi diorit/granodiorit dan batuan induk."],
    ]
    tambah_tabel_profesional(
        doc, sat_headers, sat_rows, daftar_tabel_log,
        "Matriks Pembobotan 9 Lapis Parameter Multi-Sensor Satelit pada Model Prospektivitas (MPI)",
        col_widths=[0.4, 2.1, 0.7, 0.7, 2.4]
    )

    buf_alir = gambar_diagram_alir()
    tambah_gambar_dengan_caption(
        doc, buf_alir, daftar_gambar_log,
        "Diagram Alir Tahapan Akuisisi Multi-Sensor Satelit, Validasi Lapangan, dan Desain Metalurgi", width_in=6.2
    )

    tambah_subbab(doc, "1.4 Kamus Istilah Teknis Geologi, Satelit & Metalurgi", level=1)
    kamus_headers = ["Istilah Teknis", "Penjelasan Praktis untuk Pengambil Keputusan & Investor"]
    kamus_rows = [
        ["Mineral Prospectivity Index (MPI)", "Skor gabungan (0,00–1,00) dari 9 parameter satelit; nilai >= 0,80 menandakan prioritas target tertinggi."],
        ["Gossan (Tudung Besi)", "Batuan berkarat merah-coklat di permukaan hasil oksidasi mineral sulfida; sering mengandung emas bebas."],
        ["Saprolit", "Lapisan batuan yang telah melapuk menjadi tanah lunak namun masih mempertahankan tekstur batuan asalnya."],
        ["Free-Milling Gold", "Bijih emas pada zona oksida yang mudah dipisahkan secara gravitasi dan sianidasi tanpa perlu pemanggangan."],
        ["Refractory Ore", "Bijih emas pada zona primer yang terperangkap di dalam kristal sulfida (pirit) sehingga butuh flotasi/oksidasi."],
        ["Stripping Ratio (SR)", "Perbandingan volume tanah penutup (waste/overburden) yang harus dikupas untuk mendapatkan 1 ton bijih."],
    ]
    tambah_tabel_profesional(
        doc, kamus_headers, kamus_rows, daftar_tabel_log,
        "Glosarium Istilah Teknis Eksplorasi, Penginderaan Jauh, dan Pengolahan Mineral",
        col_widths=[2.0, 4.3]
    )

    # ==========================================================================
    # BAB II. GEOLOGI REGIONAL, STRATIGRAFI & KERANGKA TEKTONIK
    # ==========================================================================
    tambah_heading_bab(doc, "II", "GEOLOGI REGIONAL, STRATIGRAFI & KERANGKA TEKTONIK")

    tambah_subbab(doc, "2.1 Fisiografi Regional & Korelasi Lembar Peta Otomatis", level=1)
    tambah_paragraf(
        doc,
        f"Berdasarkan koordinat geografis poligon SHP yang dianalisis ({ymin:.5f}°–{ymax:.5f}° LU, {xmin:.5f}°–{xmax:.5f}° BT), "
        f"daerah kajian termasuk ke dalam cakupan {info_lembar['nama_lembar']} yang meliputi {info_lembar['wilayah_cakupan']}. "
        f"Secara fisiografis (van Bemmelen, 1949), wilayah ini berada pada bagian tengah Lengan Utara Sulawesi yang dicirikan "
        f"oleh {info_lembar['fisiografi_lokal']}."
    )

    tambah_subbab(doc, "2.2 Kolom Stratigrafi Regional & Korelasi Horizon Pembawa Bijih", level=1)
    tambah_paragraf(
        doc,
        f"Mengacu pada {info_lembar['sitasi']}, tatanan stratigrafi regional di sekitar lokasi kajian tersusun atas "
        f"urutan formasi batuan dari umur Eosen hingga Holosen sebagaimana diilustrasikan pada kolom stratigrafi "
        f"(Gambar 3). Peristiwa magmatisme yang menghasilkan intrusi {info_lembar['intrusif_utama']} berperan sebagai "
        f"sumber panas (heat engine) dan larutan hidrotermal yang menerobos batuan induk (host rock) utama berupa "
        f"{info_lembar['host_rock_utama']}, sehingga membentuk cebakan urat kuarsa pembawa emas, perak, dan tembaga."
    )

    buf_strat = gambar_kolom_stratigrafi(info_lembar)
    tambah_gambar_dengan_caption(
        doc, buf_strat, daftar_gambar_log,
        f"Kolom Stratigrafi Regional ({info_lembar['nama_lembar']}) dan Posisi Horizon Mineralisasi", width_in=6.3
    )

    strat_headers = ["Umur Geologi", "Kode", "Nama Formasi / Satuan", "Komposisi Litologi & Signifikansi Eksplorasi"]
    strat_rows = [[u, k, n, d] for (u, k, _, _, n, d) in info_lembar["formasi"]]
    tambah_tabel_profesional(
        doc, strat_headers, strat_rows, daftar_tabel_log,
        f"Susunan Stratigrafi Regional dari Muda ke Tua ({info_lembar['nama_lembar']})",
        col_widths=[1.1, 0.6, 1.5, 3.1]
    )

    tambah_subbab(doc, "2.3 Kerangka Tektonik & Zonasi Vertikal Endapan Bijih", level=1)
    tambah_paragraf(
        doc,
        "Lengan Utara Sulawesi merupakan busur gunungapi-plutonik (West Sulawesi Plutono-Volcanic Arc) yang terbentuk "
        "oleh konvergensi Lempeng Eurasia, Indo-Australia, dan Pasifik-Filipina (Hall & Wilson, 2000; Sompotan, 2012). "
        "Subduksi Lajur Sulawesi Utara memicu terbentuknya sesar-sesar geser mendatar (strike-slip fault) yang menjadi "
        "jalur migrasi fluida hidrotermal. Pelapukan tropis selanjutnya membagi tubuh bijih menjadi tiga zona vertikal "
        "(Zona Oksidasi/Gossan, Zona Pengayaan Supergen, dan Zona Primer Hipogen) yang menentukan desain penambangan "
        "serta cara pengolahan emasnya:"
    )

    buf_zon = gambar_zonasi_mineralisasi_vertikal()
    tambah_gambar_dengan_caption(
        doc, buf_zon, daftar_gambar_log,
        "Model Skematis Zonasi Vertikal Endapan Bijih: Zona Oksidasi (Gossan), Zona Pengayaan Supergen, dan Zona Hipogen", width_in=6.2
    )

    # ==========================================================================
    # BAB III. ANALISIS POTENSI LOKASI SATELIT, MINERAL, CADANGAN & PENGOLAHAN
    # ==========================================================================
    tambah_heading_bab(doc, "III", "ANALISIS POTENSI LOKASI SATELIT, MINERAL, CADANGAN & PENGOLAHAN")

    tambah_subbab(doc, "3.1 Analisis Morfometri, Kemiringan Lereng & Topografi 3D (DEM)", level=1)
    tambah_paragraf(
        doc,
        f"Pengolahan Copernicus DEM resolusi 10 m menunjukkan elevasi blok {nama_proyek} berkisar dari {elev_min:.1f} mdpl "
        f"hingga {elev_max:.1f} mdpl. Punggungan berlereng sedang hingga curam mencerminkan batuan intrusi dan zona "
        f"silisifikasi yang resisten terhadap erosi, sedangkan lembah sungai berlereng landai merupakan jalur sesar "
        f"dan akumulasi endapan saprolit maupun aluvial."
    )

    buf_morf, buf_slope, buf_3d = gambar_peta_morfologi_dan_3d(data_raster, df_float, df_singkapan)
    tambah_gambar_dengan_caption(
        doc, buf_morf, daftar_gambar_log,
        "Peta Klasifikasi Morfologi dan Ketinggian Relief (van Zuidam, 1985) beserta Sebaran Stasiun", width_in=6.1
    )
    tambah_gambar_dengan_caption(
        doc, buf_slope, daftar_gambar_log,
        "Peta Kemiringan Lereng (Slope) untuk Evaluasi Kelayakan Akses Alat Berat & Tambang Terbuka", width_in=6.1
    )
    tambah_gambar_dengan_caption(
        doc, buf_3d, daftar_gambar_log,
        "Model Permukaan Medan Tiga Dimensi (3D Terrain Model) Blok Penelitian", width_in=6.1
    )

    if dem is not None:
        valid_dem = dem[~np.isnan(dem)]
        kelas_elev = [
            ["Dataran Rendah (< 50 mdpl)", f"{np.mean(valid_dem < 50) * 100:.1f}%", f"{np.mean(valid_dem < 50) * luas_ha:,.2f}", "Endapan aluvial sungai/pantai, lokasi pabrik pengolahan & basecamp"],
            ["Perbukitan Rendah (50 – 200 mdpl)", f"{np.mean((valid_dem >= 50) & (valid_dem < 200)) * 100:.1f}%", f"{np.mean((valid_dem >= 50) & (valid_dem < 200)) * luas_ha:,.2f}", "Zona saprolit tebal & pelapukan oksida (ideal untuk open pit dangkal)"],
            ["Perbukitan Sedang (200 – 500 mdpl)", f"{np.mean((valid_dem >= 200) & (valid_dem < 500)) * 100:.1f}%", f"{np.mean((valid_dem >= 200) & (valid_dem < 500)) * luas_ha:,.2f}", "Zona kontak intrusi-vulkanik, singkapan urat kuarsa & alterasi argilik"],
            ["Perbukitan Tinggi (500 – 1000 mdpl)", f"{np.mean((valid_dem >= 500) & (valid_dem < 1000)) * 100:.1f}%", f"{np.mean((valid_dem >= 500) & (valid_dem < 1000)) * luas_ha:,.2f}", "Punggungan intrusi resisten, zona silisifikasi & feeder fault utama"],
            ["Pegunungan (> 1000 mdpl)", f"{np.mean(valid_dem >= 1000) * 100:.1f}%", f"{np.mean(valid_dem >= 1000) * luas_ha:,.2f}", "Puncak gunungapi tua, kemiringan lereng sangat curam (>35°)"],
        ]
        tambah_tabel_profesional(
            doc,
            ["Kelas Morfologi (van Zuidam, 1985)", "Proporsi (%)", "Luas (Ha)", "Karakteristik Geologi & Implikasi Tambang"],
            kelas_elev, daftar_tabel_log,
            "Distribusi Kelas Ketinggian dan Morfologi Blok Penelitian",
            col_widths=[1.8, 0.9, 1.0, 2.6]
        )

    tambah_subbab(doc, "3.2 Pemetaan Multi-Sensor Satelit: Struktur SAR, Alterasi, Saprolit & MPI", level=1)
    tambah_paragraf(
        doc,
        "Integrasi citra radar Sentinel-1 SAR, Sentinel-2 MSI, Landsat 8/9 TIRS, dan ISRIC SoilGrids memberikan "
        "gambaran menyeluruh dari permukaan hingga kedalaman batuan dasar. Kelurusan sesar radar berarah NW–SE dan NE–SW "
        "berimpit langsung dengan anomali oksida besi (gossan), lempung argilik, dan silisifikasi tinggi:"
    )

    buf_multi = gambar_peta_multipanel_satelit(data_raster, df_singkapan)
    tambah_gambar_dengan_caption(
        doc, buf_multi, daftar_gambar_log,
        "Peta Multi-Panel Analisis Satelit: (A) Kelurusan Sesar SAR, (B) Alterasi Oksida Besi, (C) Alterasi Argilik, dan (D) Alterasi Silisifikasi",
        width_in=6.3
    )

    buf_sap, buf_geol, buf_mpi = gambar_peta_saprolit_geologi_mpi(data_raster, df_float, df_singkapan, info_lembar)
    tambah_gambar_dengan_caption(
        doc, buf_sap, daftar_gambar_log,
        "Peta Ketebalan Lapisan Tanah Lapuk (Saprolit) & Zona Oksida (ISRIC SoilGrids & DEM)", width_in=6.1
    )
    tambah_gambar_dengan_caption(
        doc, buf_geol, daftar_gambar_log,
        "Peta Sebaran Satuan Batuan Lokal Hasil Klasifikasi Multi-Spektral Satelit", width_in=6.1
    )
    tambah_gambar_dengan_caption(
        doc, buf_mpi, daftar_gambar_log,
        "Peta Prospektivitas Mineral Terpadu (MPI) dan Delimitasi Zona Target Prioritas", width_in=6.1
    )

    tambah_subbab(doc, "3.3 Penampang Bawah Permukaan (3 Lintasan) & Statistik Anomali MPI", level=1)
    tambah_paragraf(
        doc,
        f"Untuk memetakan variasi ketebalan tanah lapuk (saprolit) dan kedalaman batuan dasar segar (fresh bedrock) "
        f"di seluruh bagian blok kajian, dibuat tiga penampang melintang berarah Barat–Timur pada sektor Utara, Tengah, "
        f"dan Selatan. Ketebalan saprolit rata-rata tercatat sebesar {tebal_saprolit_rata:.1f} m dengan indeks MPI rata-rata "
        f"{mpi_mean:.3f} dan puncak {mpi_max:.3f}."
    )

    penampang_list, buf_stat = gambar_tiga_penampang_dan_statistik(data_raster, df_singkapan)
    for jdl_cs, buf_cs in penampang_list:
        tambah_gambar_dengan_caption(doc, buf_cs, daftar_gambar_log, jdl_cs, width_in=6.2)

    tambah_gambar_dengan_caption(
        doc, buf_stat, daftar_gambar_log,
        "Histogram Distribusi Nilai MPI dan Proporsi Luas Zonasi Prospektivitas Mineral", width_in=6.2
    )

    tambah_subbab(doc, "3.4 Evaluasi Detail Per Klaster & Kartu Stasiun Lapangan", level=1)
    tambah_paragraf(
        doc,
        f"Verifikasi lapangan mencakup {jml_float} titik sampel float/sedimen sungai, {jml_singkapan} titik singkapan "
        f"tebing/urat terinsitu, serta {jml_tanah} titik profil tanah. Setiap titik dievaluasi secara individual untuk "
        f"menentukan litologi, tipe alterasi, dan rekomendasi cara pengolahan bijih yang paling sesuai."
    )

    peta_klaster_list = gambar_peta_zoom_klaster(data_raster, df_float, df_singkapan)
    for jdl_pk, buf_pk in peta_klaster_list:
        tambah_gambar_dengan_caption(doc, buf_pk, daftar_gambar_log, jdl_pk, width_in=6.0)

    # Kartu Evaluasi Detail Per Singkapan (Tab 2)
    if df_singkapan is not None and len(df_singkapan) > 0:
        for idx_s, r in df_singkapan.iterrows():
            kode_st = str(r.get("kode", f"ST-{idx_s+1}"))
            lit_st = str(r.get("litologi", "Andesit / Diorit Teralterasi"))
            alt_st = str(r.get("alterasi", "Silika - Argilik"))
            min_st = str(r.get("mineral", "Kuarsa, Pirit, Kalkopirit, Oksida Besi"))
            mpi_st = float(r.get("mpi", 0.84))

            # Tentukan rekomendasi pengolahan spesifik berdasarkan alterasi & batuan stasiun
            if "oksida" in alt_st.lower() or "gossan" in alt_st.lower() or "argilik" in alt_st.lower():
                metode_olah = "Jalur A (Oksida/Lempung): Rotary Trommel Scrubber -> Konsentrasi Gravitasi -> Sianidasi CIL (Free-Milling)."
            else:
                metode_olah = "Jalur B (Silika/Sulfida Keras): Crushing & Ball Mill Halus -> Gravitasi + Flotasi Sulfida Cu-Au -> CIL."

            tambah_subbab(doc, f"3.4.{idx_s+1} Kartu Evaluasi Stasiun Singkapan {kode_st}", level=2)
            card_rows = [
                ["Koordinat & Skor MPI", f"{r.get('lat', 0):.5f}° LU, {r.get('lon', 0):.5f}° BT  |  Skor MPI: {mpi_st:.3f}"],
                ["Litologi & Tipe Alterasi", f"{lit_st}  |  Zona Alterasi: {alt_st}"],
                ["Himpunan Mineral Teramati", min_st],
                ["Rekomendasi Cara Pengolahan", metode_olah],
            ]
            tambah_tabel_profesional(
                doc, ["Parameter Stasiun", f"Deskripsi Teknis & Metalurgi ({kode_st})"],
                card_rows, daftar_tabel_log,
                f"Kartu Evaluasi Geologi & Rekomendasi Pengolahan Bijih Stasiun {kode_st}",
                col_widths=[2.0, 4.3]
            )

            # Sisipkan kolase foto jika tersedia
            imgs_valid = [fp for fp in [r.get("foto_tebing"), r.get("foto_urat")] if isinstance(fp, str) and os.path.exists(fp)]
            if imgs_valid:
                fig_f, axes_f = plt.subplots(1, len(imgs_valid), figsize=(8.2, 3.6))
                if len(imgs_valid) == 1:
                    axes_f = [axes_f]
                for ax_i, path_i in zip(axes_f, imgs_valid):
                    axes_f_im = Image.open(path_i)
                    ax_i.imshow(axes_f_im)
                    ax_i.axis("off")
                plt.tight_layout()
                buf_f = io.BytesIO()
                plt.savefig(buf_f, format="png", dpi=180, bbox_inches="tight")
                plt.close(fig_f)
                tambah_gambar_dengan_caption(
                    doc, buf_f, daftar_gambar_log,
                    f"Singkapan Tebing (kiri) dan Detail Urat / Hand Specimen (kanan) Stasiun {kode_st} ({alt_st})",
                    width_in=5.8
                )

    # Kolase & Tabel Sampel Float (Tab 1)
    if df_float is not None and len(df_float) > 0:
        tambah_subbab(doc, "3.4.B Evaluasi Sampel Float Sungai & Pelacakan Sumber Hulu", level=2)
        fl_headers = ["Kode Float", "Koordinat (LU, BT)", "Litologi Fragmen", "Kebulatan", "Mineral Teramati"]
        fl_rows = []
        for idx_f, rf in df_float.iterrows():
            fl_rows.append([
                str(rf.get("kode", f"FL-{idx_f+1}")),
                f"{rf.get('lat', 0):.5f}, {rf.get('lon', 0):.5f}",
                str(rf.get("litologi", "Kuarsa / Andesit Teralterasi")),
                str(rf.get("kebulatan", "Menyudut Tanggung (Sumber Dekat)")),
                str(rf.get("mineral", "Kuarsa, Pirit, Oksida")),
            ])
        tambah_tabel_profesional(
            doc, fl_headers, fl_rows, daftar_tabel_log,
            "Rekapitulasi Sampel Float Sungai dan Indikator Jarak Transportasi dari Sumber Urat",
            col_widths=[0.9, 1.3, 1.4, 1.3, 1.4]
        )

        for idx_f, rf in df_float.iterrows():
            imgs_fl = [fp for fp in [rf.get("foto_makro"), rf.get("foto_lup")] if isinstance(fp, str) and os.path.exists(fp)]
            if imgs_fl:
                fig_fl, axes_fl = plt.subplots(1, len(imgs_fl), figsize=(8.2, 3.5))
                if len(imgs_fl) == 1:
                    axes_fl = [axes_fl]
                for ax_i, path_i in zip(axes_fl, imgs_fl):
                    ax_i.imshow(Image.open(path_i))
                    ax_i.axis("off")
                plt.tight_layout()
                buf_fl = io.BytesIO()
                plt.savefig(buf_fl, format="png", dpi=180, bbox_inches="tight")
                plt.close(fig_fl)
                tambah_gambar_dengan_caption(
                    doc, buf_fl, daftar_gambar_log,
                    f"Sampel Float Makroskopis (kiri) dan Pengamatan Lup 10x (kanan) {rf.get('kode', f'FL-{idx_f+1}')}",
                    width_in=5.8
                )

    # Evaluasi Profil Tanah Lapangan (Tab 3)
    if df_tanah is not None and len(df_tanah) > 0:
        tambah_subbab(doc, "3.4.C Evaluasi Profil Tanah Pelapukan (Saprolit & Laterit)", level=2)
        tn_headers = ["Kode Profil", "Koordinat (LU, BT)", "Warna / Horizon Tanah", "Tekstur Dominan", "Jalur Pengolahan Direkomendasikan"]
        tn_rows = []
        for idx_t, rt in df_tanah.iterrows():
            tekstur = str(rt.get("tekstur", "Lempung Pasiran (Clayey Sand)"))
            jalur_t = "Jalur A (Wajib Rotary Scrubber + Gravitasi + CIL)" if "lempung" in tekstur.lower() or "clay" in tekstur.lower() else "Jalur A/B (Gravitasi + Sianidasi CIL)"
            tn_rows.append([
                str(rt.get("kode", f"TN-{idx_t+1}")),
                f"{rt.get('lat', 0):.5f}, {rt.get('lon', 0):.5f}",
                str(rt.get("warna", "Merah Kecoklatan (Horizon B/Saprolit)")),
                tekstur,
                jalur_t,
            ])
        tambah_tabel_profesional(
            doc, tn_headers, tn_rows, daftar_tabel_log,
            "Karakteristik Profil Tanah Lapangan dan Kesesuaian Metode Pengolahan Bijih Oksida",
            col_widths=[0.9, 1.3, 1.4, 1.2, 1.5]
        )

    if hasil_ai_list:
        tambah_subbab(doc, "3.4.D Sintesis Analisis Petrografi & Urat Berbasis Vision AI", level=2)
        for idx_ai, teks_ai in enumerate(hasil_ai_list, start=1):
            tambah_kotak_callout(doc, f"Hasil Analisis Visual AI Sampel #{idx_ai}", str(teks_ai))

    # ==========================================================================
    # 3.5 INVENTARISASI JENIS MINERAL POTENSIAL & MINERAL PENYERTA
    # ==========================================================================
    tambah_subbab(doc, "3.5 Inventarisasi Jenis Mineral Bijih, Sulfida, Oksida & Alterasi", level=1)
    min_headers = ["Kelompok Mineral", "Nama Mineral & Rumus Kimia", "Zona Alterasi / Horizon", "Ciri Fisik & Nilai Ekonomis / Indikator"]
    min_rows = [
        ["Logam Mulia Utama", "Emas Natif / Elektrum (Au, Ag)", "Urat Kuarsa Silika & Zona Oksida Gossan", "Inklusi mikroskopis dalam kuarsa kalsedonik & pirit teroksidasi. Komoditas ekonomis utama."],
        ["Logam Dasar Ekonomis", "Kalkopirit (CuFeS2) & Bornit (Cu5FeS4)", "Zona Sulfida Primer (Hipogen) & Transisi", "Kilap logam kuning kuningan hingga ungu pelangi. Pembawa utama logam tembaga (Cu) & emas ikutan."],
        ["Mineral Sulfida Pembawa", "Pirit (FeS2), Galena (PbS), Sfalerit (ZnS)", "Zona Silisifikasi & Propilitik Dalam", "Kristal kubik kuning pucat (pirit) tersebar (disseminated) & mengisi veinlet kuarsa."],
        ["Mineral Oksida Supergen", "Limonit (FeO(OH)·nH2O), Hematit (Fe2O3), Goetit", "Zona Oksidasi Permukaan / Gossan", "Warna merah bata, jingga, hingga coklat karatan; penciri pelindian sulfida pembawa emas bebas."],
        ["Mineral Gangue Utama", "Kuarsa Kalsedonik & Kristalin (SiO2), Kalsit", "Zona Silisifikasi / Inti Urat", "Tekstur masif, berlapis (colloform-crustiform), dan vuggy silica yang menjebak fluida pembawa Au."],
        ["Mineral Alterasi Dinding", "Klorit, Epidot, Serisit/Illit, Kaolinit", "Selubung Argilik & Propilitik", "Klorit-epidot (hijau) menandai zona propilitik luas; kaolinit-illit menandai selubung argilik dekat urat."],
    ]
    tambah_tabel_profesional(
        doc, min_headers, min_rows, daftar_tabel_log,
        "Inventarisasi Lengkap Jenis Mineral Bijih, Sulfida, Oksida, dan Mineral Alterasi di Blok Kajian",
        col_widths=[1.3, 1.5, 1.4, 2.1]
    )

    # ==========================================================================
    # 3.6 PEMODELAN POTENSI SUMBER DAYA & ESTIMASI CADANGAN AWAL
    # ==========================================================================
    tambah_subbab(doc, "3.6 Pemodelan Estimasi Potensi Sumber Daya & Cadangan Awal", level=1)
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

    cad_headers = ["Zona Vertikal Endapan", "Luas Footprint Efektif (m²)", "Ketebalan Vertikal (m)", "Volume (m³)", "Berat Jenis (t/m³)", "Estimasi Tonase Bijih (Ton)"]
    cad_rows = [
        ["Zona Oksida / Gossan (Saprolit)", f"{luas_badan_bijih_m2:,.0f}", f"{tebal_vertikal_oksida_m:.1f}", f"{vol_oksida:,.0f}", f"{densitas_oksida:.2f}", f"{ton_oksida:,.0f}"],
        ["Zona Primer / Hipogen Dangkal", f"{luas_badan_bijih_m2:,.0f}", f"{tebal_vertikal_primer_m:.1f}", f"{vol_primer:,.0f}", f"{densitas_primer:.2f}", f"{ton_primer:,.0f}"],
        ["TOTAL POTENSI SUMBER DAYA AWAL", f"{luas_badan_bijih_m2:,.0f}", f"{tebal_vertikal_oksida_m + tebal_vertikal_primer_m:.1f}", f"{vol_oksida + vol_primer:,.0f}", "-", f"{total_tonase:,.0f}"],
    ]
    tambah_tabel_profesional(
        doc, cad_headers, cad_rows, daftar_tabel_log,
        "Pemodelan Volume dan Estimasi Tonase Potensi Sumber Daya Mineral Awal (Hipotetik–Tereka)",
        col_widths=[1.5, 1.0, 0.9, 1.0, 0.8, 1.1]
    )

    sken_headers = ["Skenario Kadar Rata-Rata", "Asumsi Kadar Au (g/t)", "Asumsi Kadar Cu (%)", "Potensi Logam Emas (kg)", "Potensi Logam Emas (Troy Oz)", "Potensi Logam Tembaga (Ton)"]
    sken_rows = [
        ["Skenario Konservatif (Low-Grade Bulk)", "1,20 g/t", "0,15%", f"{au_konservatif_kg:,.1f} kg", f"{au_konservatif_kg * 32.1507:,.0f} oz", f"{total_tonase * 0.0015:,.0f} ton"],
        ["Skenario Moderat (Base Case Vein)", "2,50 g/t", "0,35%", f"{au_moderat_kg:,.1f} kg", f"{au_moderat_kg * 32.1507:,.0f} oz", f"{total_tonase * 0.0035:,.0f} ton"],
        ["Skenario Optimis (High-Grade Shoot)", "4,50 g/t", "0,65%", f"{au_optimis_kg:,.1f} kg", f"{au_optimis_kg * 32.1507:,.0f} oz", f"{total_tonase * 0.0065:,.0f} ton"],
    ]
    tambah_tabel_profesional(
        doc, sken_headers, sken_rows, daftar_tabel_log,
        "Simulasi Sensitivitas Potensi Kandungan Logam Emas (Au) dan Tembaga (Cu)",
        col_widths=[1.4, 0.9, 0.9, 1.0, 1.1, 1.0]
    )

    # ==========================================================================
    # 3.7 DESAIN CARA PENGOLAHAN EMAS BERBASIS STRUKTUR TANAH & KEDALAMAN BATUAN
    # ==========================================================================
    tambah_subbab(doc, "3.7 Desain Cara Pengolahan Emas Berbasis Struktur Tanah & Zona Batuan", level=1)
    tambah_paragraf(
        doc,
        f"Pemilihan teknologi pengolahan emas tidak boleh diseragamkan, melainkan harus disesuaikan langsung dengan "
        f"struktur tanah pelapukan (saprolit rata-rata {tebal_saprolit_rata:.1f} m) dan komposisi mineral batuan. "
        f"Pada lapisan saprolit dangkal yang kaya lempung (kaolinit/smektit) dan oksida besi, butiran emas bebas "
        f"(free-milling gold) sering terbungkus oleh gumpalan lempung lengket (clay ball). Jika langsung dimasukkan ke "
        f"sluice box atau tangki pelindian tanpa pencucian mekanis, perolehan (recovery) emas akan turun drastis. "
        f"Sebaliknya, pada kedalaman > {tebal_saprolit_rata:.1f} m (zona fresh bedrock), emas terikat di dalam kisi kristal "
        f"sulfida (pirit & kalkopirit) sehingga membutuhkan penggerusan halus dan flotasi buih."
    )

    buf_flow = gambar_flowsheet_pengolahan_emas(tebal_saprolit_rata)
    tambah_gambar_dengan_caption(
        doc, buf_flow, daftar_gambar_log,
        "Diagram Alir (Flowsheet) Pengolahan Emas & Tembaga Berbasis Struktur Tanah dan Kedalaman Batuan", width_in=6.3
    )

    olah_headers = ["Zona Kedalaman & Struktur Tanah", "Karakteristik Mineralogi & Kekerasan", "Tahapan Pengolahan Wajib (Bebas Merkuri)", "Target Recovery"]
    olah_rows = [
        [
            f"Zona 1: Saprolit / Oksida Dangkal\n(0 – {tebal_saprolit_rata:.1f} m | Lempung >35%)",
            "Tanah lapuk lunak, oksida besi (limonit/hematit), emas bebas (free-milling), tidak perlu peledakan.",
            "1. Rotary Trommel Scrubber (pemecah lempung)\n2. Centrifugal Concentrator & Shaking Table\n3. Sianidasi Tangki Tertutup (CIL) untuk fine gold",
            "85% – 92% Au"
        ],
        [
            f"Zona 2: Zona Transisi Argilik–Silika\n({tebal_saprolit_rata:.1f} – {tebal_saprolit_rata+15:.1f} m | Kekerasan Sedang)",
            "Campuran lempung argilik, kuarsa remuk, dan sebagian sulfida teroksidasi sebagian.",
            "1. Jaw Crusher & Ball Mill (P80 < 100 µm)\n2. Konsentrasi Gravitasi Emas Kasar\n3. Pelindian CIL dengan injeksi oksigen/peroksida",
            "78% – 86% Au"
        ],
        [
            f"Zona 3: Zona Primer / Fresh Bedrock\n(> {tebal_saprolit_rata+15:.1f} m | Batuan Keras Sulfida)",
            "Batuan diorit/andesit tersilisifikasi keras; emas terikat dalam Pirit (FeS2) & Kalkopirit (CuFeS2).",
            "1. Peledakan Selektif, Crushing & Fine Grinding (P80 < 75 µm)\n2. Froth Flotation (menghasilkan konsentrat Cu-Au)\n3. Oksidasi tekanan/bio-oksidasi sebelum CIL",
            "80% – 88% Au\n85% – 90% Cu"
        ],
    ]
    tambah_tabel_profesional(
        doc, olah_headers, olah_rows, daftar_tabel_log,
        "Matriks Pemilihan Cara Pengolahan Emas Berdasarkan Struktur Tanah dan Kedalaman Zona Bijih",
        col_widths=[1.5, 1.6, 2.3, 0.9]
    )

    # ==========================================================================
    # BAB IV. KESIMPULAN & REKOMENDASI TINDAK LANJUT
    # ==========================================================================
    tambah_heading_bab(doc, "IV", "KESIMPULAN & REKOMENDASI TINDAK LANJUT")

    tambah_subbab(doc, "4.1 Kesimpulan Utama", level=1)
    kesimpulan_poin = [
        f"1. Korelasi Geologi Regional Otomatis: Wilayah kajian ({lokasi_admin}) dikorelasikan dengan {info_lembar['nama_lembar']}, di mana sistem mineralisasi dikontrol oleh intrusi {info_lembar['intrusif_utama']} yang menerobos {info_lembar['host_rock_utama']}.",
        f"2. Delimitasi Prospek Multi-Sensor Satelit: Integrasi 9 parameter satelit mendelineasi zona prospek prioritas tinggi (MPI >= 0,80) seluas {luas_prospek_tinggi_ha:,.2f} Ha dan prospek sedang seluas {luas_prospek_sedang_ha:,.2f} Ha dari total blok {luas_ha:,.2f} Ha.",
        "3. Asosiasi Mineral & Potensi Cadangan: Teridentifikasi komoditas Emas (Au), Perak (Ag), dan Tembaga (Cu) yang berasosiasi dengan Kalkopirit, Pirit, Bornit, Limonit, dan Kuarsa Kalsedonik, dengan estimasi potensi sumber daya awal sebesar " + f"{total_tonase:,.0f} ton bijih ({au_konservatif_kg:,.1f}–{au_moderat_kg:,.1f} kg Au).",
        f"4. Desain Pengolahan Adaptif Struktur Tanah: Dengan ketebalan saprolit rata-rata {tebal_saprolit_rata:.1f} m, pengolahan zona dangkal wajib menerapkan Rotary Trommel Scrubber + Gravitasi + CIL bebas merkuri, sedangkan zona primer dalam menggunakan jalur Crushing Halus + Froth Flotation.",
    ]
    for kp in kesimpulan_poin:
        tambah_paragraf(doc, kp, bold=False, space_after=6)

    tambah_subbab(doc, "4.2 Rekomendasi Rencana Kerja Eksplorasi Lanjutan", level=1)
    rek_headers = ["Tahap / Prioritas", "Program Kerja Teknis", "Target Lokasi & Volume", "Output & Keputusan Teknis"]
    rek_rows = [
        ["Tahap 1 (Hari 1–15)", "Pemetaan Geologi Detail (1:2.500) & Channel Sampling", "Seluruh singkapan pada zona MPI >= 0,80", "Peta sebaran urat akurat & batas zona alterasi detail."],
        ["Tahap 2 (Hari 16–35)", "Uji Paritan (Trenching) & Sumur Uji (Test Pit)", "5–8 paritan melintang jurus urat utama", "Mengukur ketebalan sejati urat (true width) & profil saprolit aktual."],
        ["Tahap 3 (Hari 36–60)", "Uji Laboratorium Geokimia & Metalurgi (Bottle Roll Test)", "30–50 sampel channel & komposit oksida/sulfida", "Kadar pasti Au (Fire Assay) & parameter konsumsi reagen CIL."],
        ["Tahap 4 (Bulan ke-3)", "Survei Geofisika IP & Pemboran Inti (Diamond Drilling)", "Lintasan IP 3–5 km & 3–5 titik bor inti", "Delimitasi tubuh sulfida bawah permukaan & peningkatan status cadangan."],
    ]
    tambah_tabel_profesional(
        doc, rek_headers, rek_rows, daftar_tabel_log,
        "Matriks Rekomendasi Program Kerja Eksplorasi dan Pengujian Metalurgi Bertahap",
        col_widths=[1.2, 1.8, 1.5, 1.8]
    )

    # ==========================================================================
    # DAFTAR PUSTAKA, DAFTAR TABEL & DAFTAR GAMBAR
    # ==========================================================================
    doc.add_page_break()
    tambah_subbab(doc, "DAFTAR PUSTAKA", level=1)
    pustaka = [
        info_lembar["sitasi"],
        "Bemmelen, R. W. van. (1949). The Geology of Indonesia, Vol. IA: General Geology of Indonesia and Adjacent Archipelagoes. Government Printing Office, The Hague.",
        "Guilbert, J. M., & Park, C. F. (1986). The Geology of Ore Deposits. W.H. Freeman and Company, New York.",
        "Hall, R., & Wilson, M. E. J. (2000). Neogene sutures in eastern Indonesia. Journal of Asian Earth Sciences, 18(6), 781–808.",
        "Harraz, H. Z. (2013). Supergene Enrichment of Ore Deposits. Tanta University, Egypt.",
        "Pirajno, F. (2009). Hydrothermal Processes and Mineral Systems. Springer Science & Business Media.",
        "Sompotan, A. F. (2012). Struktur Geologi Sulawesi. Perpustakaan Sains Kebumian Institut Teknologi Bandung.",
        "Zuidam, R. A. van. (1985). Aerial Photo-Interpretation in Terrain Analysis and Geomorphologic Mapping. Smits Publishers, The Hague.",
    ]
    for ref in pustaka:
        tambah_paragraf(doc, ref, size=9.5, space_after=4)

    tambah_subbab(doc, "DAFTAR TABEL", level=1)
    for dt in daftar_tabel_log:
        tambah_paragraf(doc, dt, size=9.5, space_after=2)

    tambah_subbab(doc, "DAFTAR GAMBAR", level=1)
    for dg in daftar_gambar_log:
        tambah_paragraf(doc, dg, size=9.5, space_after=2)

    output_stream = io.BytesIO()
    doc.save(output_stream)
    output_stream.seek(0)
    return output_stream
# ==============================================================================
# 5. ADAPTER / WRAPPER KOMPATIBILITAS DENGAN APP.PY
# ==============================================================================
def _ekstrak_argumen_app(args, kwargs):
    """
    Mendeteksi secara otomatis objek raster (dict/ndarray), AOI (GeoDataFrame/bounds),
    DataFrame lapangan (float, singkapan, tanah), serta teks proyek dari argumen app.py.
    """
    data_raster = {}
    df_float = kwargs.get("df_float") if kwargs.get("df_float") is not None else kwargs.get("float_df")
    df_singkapan = kwargs.get("df_singkapan") if kwargs.get("df_singkapan") is not None else kwargs.get("singkapan_df")
    df_tanah = kwargs.get("df_tanah") if kwargs.get("df_tanah") is not None else kwargs.get("tanah_df")
    hasil_ai_list = kwargs.get("hasil_ai_list") or kwargs.get("analisis_ai") or []
    nama_proyek = kwargs.get("nama_proyek") or kwargs.get("judul_proyek") or "Prospeksi Mineral & Emas Terpadu"
    lokasi_admin = kwargs.get("lokasi_admin") or kwargs.get("lokasi") or "Provinsi Gorontalo"
    extent_terdeteksi = None

    semua_kandidat = list(args) + list(kwargs.values())

    for item in semua_kandidat:
        if item is None:
            continue
        # 1. Jika dictionary (bisa raster_dict atau paket_data_tabs)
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
        # 2. Jika GeoDataFrame (misal gdf_aoi) -> ambil total_bounds sebagai extent
        elif hasattr(item, "total_bounds"):
            b = item.total_bounds  # [minx, miny, maxx, maxy]
            extent_terdeteksi = [float(b[0]), float(b[2]), float(b[1]), float(b[3])]
            if isinstance(item, pd.DataFrame) and len(item) > 0:
                cols = " ".join([str(c).lower() for c in item.columns])
                if "sumber_float" in cols or "skor_mpi" in cols or "klaster" in cols:
                    df_singkapan = item
        # 3. Jika DataFrame biasa (tab float, target singkapan, atau tanah)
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
        # 4. Jika list/tuple 4 angka -> kemungkinan extent/bounds
        elif isinstance(item, (list, tuple)) and len(item) == 4 and all(isinstance(x, (int, float)) for x in item):
            extent_terdeteksi = [float(item[0]), float(item[1]), float(item[2]), float(item[3])]
        # 5. Jika list teks AI
        elif isinstance(item, list) and len(item) > 0 and isinstance(item[0], str):
            hasil_ai_list = item
        # 6. Jika string nama proyek / lokasi
        elif isinstance(item, str) and len(item.strip()) > 0:
            if nama_proyek == "Prospeksi Mineral & Emas Terpadu":
                nama_proyek = item.strip()
            elif lokasi_admin == "Provinsi Gorontalo":
                lokasi_admin = item.strip()

    # Normalisasi kunci extent di dalam data_raster
    if "extent" not in data_raster:
        if "bounds" in data_raster and len(data_raster["bounds"]) == 4:
            b = data_raster["bounds"]
            # Cek apakah format [xmin, ymin, xmax, ymax] atau [xmin, xmax, ymin, ymax]
            if b[1] < b[2] and b[0] > 90 and b[2] > 90:
                data_raster["extent"] = [float(b[0]), float(b[2]), float(b[1]), float(b[3])]
            else:
                data_raster["extent"] = [float(b[0]), float(b[1]), float(b[2]), float(b[3])]
        elif extent_terdeteksi is not None:
            data_raster["extent"] = extent_terdeteksi
        elif df_singkapan is not None and "lon_target" in df_singkapan.columns and len(df_singkapan) > 0:
            pad = 0.015
            data_raster["extent"] = [
                float(df_singkapan["lon_target"].min()) - pad,
                float(df_singkapan["lon_target"].max()) + pad,
                float(df_singkapan["lat_target"].min()) - pad,
                float(df_singkapan["lat_target"].max()) + pad,
            ]
        else:
            data_raster["extent"] = [122.25, 122.30, 0.50, 0.55]

    # Samakan nama kolom lat/lon agar cocok dengan kolom app.py (lat_target / lon_target)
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
    """
    Wrapper aman untuk `buat_gambar_peta_dan_grafik_laporan` dari app.py.
    """
    p = _ekstrak_argumen_app(args, kwargs)
    data_raster = p["data_raster"]
    df_float = p["df_float"]
    df_singkapan = p["df_singkapan"]
    lokasi_admin = p["lokasi_admin"]

    extent = data_raster.get("extent", [122.25, 122.30, 0.50, 0.55])
    info_lembar = deteksi_lembar_geologi(extent)

    saprolit = data_raster.get("saprolit")
    tebal_sap_rata = float(np.nanmean(saprolit)) if saprolit is not None else 11.5

    buf_inset = gambar_peta_inset_regional(extent, lokasi_admin)
    buf_alir = gambar_diagram_alir()
    buf_strat = gambar_kolom_stratigrafi(info_lembar)
    buf_zon = gambar_zonasi_mineralisasi_vertikal()
    buf_flow = gambar_flowsheet_pengolahan_emas(tebal_sap_rata)
    buf_morf, buf_slope, buf_3d = gambar_peta_morfologi_dan_3d(data_raster, df_float, df_singkapan)
    buf_multi = gambar_peta_multipanel_satelit(data_raster, df_singkapan)
    buf_sap, buf_geol, buf_mpi = gambar_peta_saprolit_geologi_mpi(data_raster, df_float, df_singkapan, info_lembar)
    penampang_list, buf_stat = gambar_tiga_penampang_dan_statistik(data_raster, df_singkapan)
    klaster_list = gambar_peta_zoom_klaster(data_raster, df_float, df_singkapan)

    return {
        "inset": buf_inset,
        "diagram_alir": buf_alir,
        "stratigrafi": buf_strat,
        "zonasi": buf_zon,
        "flowsheet_emas": buf_flow,
        "morfologi": buf_morf,
        "slope": buf_slope,
        "terrain_3d": buf_3d,
        "multipanel": buf_multi,
        "saprolit": buf_sap,
        "geologi": buf_geol,
        "mpi": buf_mpi,
        "penampang_list": penampang_list,
        "statistik_mpi": buf_stat,
        "klaster_list": klaster_list,
        "info_lembar": info_lembar,
    }


def buat_dokumen_word_lengkap(*args, **kwargs):
    """
    Wrapper aman untuk `buat_dokumen_word_lengkap` dari app.py.
    """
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
    )bahan,
    )
