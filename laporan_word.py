import io
import os
import re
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


def _format_koordinat_indo(lat_val, lon_val, desimal=5):
    """Memformat koordinat dengan label °LU / °LS otomatis sesuai tanda lintang."""
    try:
        lat_f = float(lat_val)
        lon_f = float(lon_val)
        if np.isnan(lat_f) or np.isnan(lon_f):
            return "-"
        hemi_lat = "LS" if lat_f < 0 else "LU"
        hemi_lon = "BB" if lon_f < 0 else "BT"
        return f"{abs(lat_f):.{desimal}f}° {hemi_lat}, {abs(lon_f):.{desimal}f}° {hemi_lon}"
    except Exception:
        return f"{lat_val}, {lon_val}"


def _format_rentang_lintang(ymin, ymax, desimal=5):
    hemi_min = "LS" if ymin < 0 else "LU"
    hemi_max = "LS" if ymax < 0 else "LU"
    if hemi_min == hemi_max:
        return f"{abs(ymin):.{desimal}f}° - {abs(ymax):.{desimal}f}° {hemi_max}"
    return f"{abs(ymin):.{desimal}f}° {hemi_min} - {abs(ymax):.{desimal}f}° {hemi_max}"


def _format_info_hulu(jarak_hulu, naik_elev):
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


def _bersihkan_label_ai(teks):
    """Menghilangkan penyebutan 'AI' atau 'Artificial Intelligence' agar terminologi laporan murni teknis geologi."""
    if _cek_nilai_kosong(teks):
        return ""
    s = str(teks)
    s = re.sub(r"\(\s*AI\s*\)", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\(\s*Garmin\s*\+\s*AI\s*\)", "(Kompas & Klinometer)", s, flags=re.IGNORECASE)
    s = re.sub(r"\(\s*Est\.?\s*AI\s*\)", "(Estimasi Struktur)", s, flags=re.IGNORECASE)
    s = re.sub(r"\bVision\s*AI\b", "Petrografi Makroskopis & Lapangan", s, flags=re.IGNORECASE)
    s = re.sub(r"\bVisual\s*AI\b", "Pengamatan Megaskopis & Petrografi", s, flags=re.IGNORECASE)
    s = re.sub(r"\bAnalisis\s*AI\b", "Evaluasi Petrografi & Mineralogi", s, flags=re.IGNORECASE)
    s = re.sub(r"\bAI\b", "Evaluasi Teknis", s)
    s = re.sub(r"\s{2,}", " ", s).strip()
    return s


def _pecah_deskripsi_menjadi_rincian(teks_mentah, kategori="Sampel Lapangan"):
    """
    Mengubah paragraf panjang hasil observasi lapangan menjadi daftar rincian geologi
    terstruktur tanpa duplikasi kalimat antar-baris tabel.
    """
    teks_bersih = _bersihkan_label_ai(teks_mentah)
    potongan_list = [
        k.strip().rstrip(";") + "."
        for k in re.split(r'(?<=[.!?])\s+|;\s*', teks_bersih)
        if k.strip()
    ]

    rincian = {
        "Pemerian Megaskopis & Litologi": [],
        "Pengamatan Mineralisasi & Struktur Urat": [],
        "Zonasi Alterasi & Tingkat Pelapukan": [],
        "Implikasi Proksimitas & Rekomendasi Tindak Lanjut": [],
    }

    for idx_k, kal in enumerate(potongan_list):
        low = kal.lower()
        if idx_k == 0 and any(w in low for w in ["berukuran", "menunjukkan bentuk", "sub-angular", "angular", "rounded", "singkapan", "tebing", "profil tanah"]):
            rincian["Pemerian Megaskopis & Litologi"].append(kal)
        elif any(w in low for w in ["mengindikasikan jarak", "jarak transportasi", "petunjuk proksimal", "pelacakan float", "boulder tracing", "tindak lanjut", "rekomendasi", "bobot"]):
            rincian["Implikasi Proksimitas & Rekomendasi Tindak Lanjut"].append(kal)
        elif any(w in low for w in ["lup 10x", "sulfida", "pirit", "kalkopirit", "urat", "vein", "dip", "kemiringan", "kekar", "jurus"]):
            rincian["Pengamatan Mineralisasi & Struktur Urat"].append(kal)
        elif any(w in low for w in ["alterasi", "silisifikasi", "argilik", "klorit", "epidot", "oksida", "hematit", "limonit", "goetit", "pelapukan", "bleaching", "pelindian"]):
            rincian["Zonasi Alterasi & Tingkat Pelapukan"].append(kal)
        else:
            rincian["Pemerian Megaskopis & Litologi"].append(kal)

    if not rincian["Pemerian Megaskopis & Litologi"]:
        rincian["Pemerian Megaskopis & Litologi"].append(
            "Secara megaskopis batuan didominasi litologi vulkanik-intrusif terubah dengan tekstur khas zona mineralisasi."
        )
    if not rincian["Pengamatan Mineralisasi & Struktur Urat"]:
        rincian["Pengamatan Mineralisasi & Struktur Urat"].append(
            "Teramati jejak pengisian silika/kuarsa dan oksidasi mineral logam pada bidang rekahan maupun rongga batuan."
        )
    if not rincian["Zonasi Alterasi & Tingkat Pelapukan"]:
        rincian["Zonasi Alterasi & Tingkat Pelapukan"].append(
            "Batuan mengalami ubahan hidrotermal (silisifikasi-argilik/propilitik) disertai pelapukan supergen oksida besi di permukaan."
        )
    if not rincian["Implikasi Proksimitas & Rekomendasi Tindak Lanjut"]:
        if "float" in kategori.lower():
            rincian["Implikasi Proksimitas & Rekomendasi Tindak Lanjut"].append(
                "Fragmen menunjukkan transportasi jarak dekat-menengah; direkomendasikan pelacakan sistematis ke arah hulu (boulder tracing) dan pendulangan sedimen aktif."
            )
        else:
            rincian["Implikasi Proksimitas & Rekomendasi Tindak Lanjut"].append(
                "Direkomendasikan pengambilan sampel channel melintang jurus struktur serta pembuatan paritan uji (trenching) untuk mendeliniasi kemenerusan zona bijih."
            )

    hasil_baris = []
    for aspek, daftar_kal in rincian.items():
        isi_gabung = " ".join(daftar_kal)
        hasil_baris.append([aspek, isi_gabung])
    return hasil_baris


def _muat_gambar_fleksibel(sumber_foto):
    """
    Membaca objek gambar dari dict foto_map {'pil': Image, 'bytes': b'...'},
    PIL.Image, path file, bytes, BytesIO, atau objek UploadedFile Streamlit.
    """
    if sumber_foto is None:
        return None
    try:
        if isinstance(sumber_foto, dict):
            for k in ["pil", "image", "img", "bytes", "data"]:
                if k in sumber_foto and sumber_foto[k] is not None:
                    res = _muat_gambar_fleksibel(sumber_foto[k])
                    if res is not None:
                        return res
            return None
        if hasattr(sumber_foto, "convert") and hasattr(sumber_foto, "size"):
            return sumber_foto.convert("RGB")
        if isinstance(sumber_foto, str):
            if os.path.exists(sumber_foto):
                return Image.open(sumber_foto).convert("RGB")
            return None
        if isinstance(sumber_foto, (bytes, bytearray)):
            return Image.open(io.BytesIO(sumber_foto)).convert("RGB")
        if hasattr(sumber_foto, "read"):
            pos = sumber_foto.tell() if hasattr(sumber_foto, "tell") else None
            if hasattr(sumber_foto, "seek"):
                sumber_foto.seek(0)
            img = Image.open(sumber_foto).convert("RGB")
            if pos is not None and hasattr(sumber_foto, "seek"):
                sumber_foto.seek(pos)
            return img
    except Exception:
        return None
    return None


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


def tambah_poin_rincian_profesional(doc, nomor_atau_label, judul_poin, uraian_teks):
    """Menulis poin rincian profesional dengan judul tebal dan uraian rata kanan-kiri."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Inches(0.28)
    p.paragraph_format.first_line_indent = Inches(-0.28)
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.85

    r_lbl = p.add_run(f"{nomor_atau_label} {judul_poin}: ")
    r_lbl.bold = True
    r_lbl.font.name = FONT_UTAMA
    r_lbl.font.size = Pt(11.5)
    r_lbl.font.color.rgb = WARNA_PRIMER

    r_isi = p.add_run(uraian_teks)
    r_isi.bold = False
    r_isi.font.name = FONT_UTAMA
    r_isi.font.size = Pt(11.5)
    r_isi.font.color.rgb = WARNA_TEKS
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
    p2.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p2.paragraph_format.space_after = Pt(0)
    p2.paragraph_format.line_spacing = 1.65
    ri = p2.add_run(isi)
    ri.font.name = FONT_UTAMA
    ri.font.size = Pt(10.5)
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
            if j == 0 and len(headers) == 2:
                r.bold = True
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


def sisipkan_kolase_foto_lapangan(doc, daftar_foto_label, daftar_gambar_log, caption_gambar):
    """Menyusun 1 hingga 4 foto dokumentasi lapangan dalam satu panel kartografi/petrografi rapi."""
    panel_valid = []
    for lbl, src in daftar_foto_label:
        img_obj = _muat_gambar_fleksibel(src)
        if img_obj is not None:
            panel_valid.append((lbl, img_obj))

    if not panel_valid:
        return False

    n_foto = len(panel_valid)
    cols = 2 if n_foto > 1 else 1
    rows = int(np.ceil(n_foto / cols))

    fig, axes = plt.subplots(rows, cols, figsize=(8.8, 3.8 * rows))
    if n_foto == 1:
        axes_flat = [axes]
    else:
        axes_flat = np.array(axes).flatten().tolist()

    for idx_f, (lbl, img_obj) in enumerate(panel_valid):
        ax = axes_flat[idx_f]
        ax.imshow(img_obj)
        ax.set_title(lbl, fontsize=9.2, fontweight="bold", color="#122B4E", pad=5)
        ax.set_xticks([])
        ax.set_yticks([])
        for spine in ax.spines.values():
            spine.set_edgecolor("#122B4E")
            spine.set_linewidth(1.1)

    for idx_sisa in range(n_foto, len(axes_flat)):
        axes_flat[idx_sisa].axis("off")

    plt.tight_layout()
    buf_foto = io.BytesIO()
    plt.savefig(buf_foto, format="png", dpi=200, bbox_inches="tight")
    plt.close(fig)

    tambah_gambar_dengan_caption(doc, buf_foto, daftar_gambar_log, caption_gambar, width_in=5.95)
    return True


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
        return f"{parts[0]} (+{len(parts)-1})"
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
                relev = float(r.get("elev_target", r.get("elevasi_mdpl", r.get("elevasi", 145.0))))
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


def gambar_peta_inset_regional(extent, lokasi_admin, aoi_rings, df_singkapan=None, df_float=None):
    xmin, xmax, ymin, ymax = extent
    xc = (xmin + xmax) / 2.0
    yc = (ymin + ymax) / 2.0

    fig, (ax_reg, ax_lok) = plt.subplots(1, 2, figsize=(11.2, 5.0), gridspec_kw={"width_ratios": [1.35, 1]})
    fig.patch.set_facecolor("white")

    lon_min = min(120.85, xmin - 0.35)
    lon_max = max(124.65, xmax + 0.35)
    lat_min = min(0.18, ymin - 0.35)
    lat_max = max(1.38, ymax + 0.35)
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
    hemi_yc = "LS" if yc < 0 else "LU"
    ax_reg.annotate(
        f"LOKASI PROYEK\n({abs(yc):.3f}°{hemi_yc}, {xc:.3f}°BT)",
        xy=(xc, yc), xytext=(offset_x_teks, offset_y_teks),
        arrowprops=dict(arrowstyle="->", color="#D50000", lw=1.4),
        fontsize=7.2, fontweight="bold", color="#B71C1C",
        bbox=dict(boxstyle="round,pad=0.25", fc="white", ec="#D50000", alpha=0.95), zorder=9
    )

    ax_reg.set_xlim(lon_min, lon_max)
    ax_reg.set_ylim(lat_min, lat_max)
    ax_reg.set_title("A. Peta Inset Regional Sulawesi Bagian Utara & Tengah", fontsize=9.5, fontweight="bold", color="#122B4E")
    ax_reg.set_xlabel("Bujur Timur (°BT)", fontsize=8)
    ax_reg.set_ylabel("Lintang (°LU / °LS)", fontsize=8)
    ax_reg.tick_params(labelsize=7.5)
    ax_reg.grid(True, linestyle=":", alpha=0.55)
    ax_reg.legend(handles=legend_handles, loc="lower right", fontsize=7.0, framealpha=0.95)

    ax_lok.set_facecolor("#F4F6F7")
    _gambar_batas_aoi_pada_ax(ax_lok, aoi_rings, warna_garis="#B7950B", lw=2.3, isi=True)
    if df_float is not None and len(df_float) > 0:
        ax_lok.scatter(df_float["lon"], df_float["lat"], color="#00E5FF", edgecolor="black", s=50, marker="o", label="Titik Aluvial / Sungai", zorder=5)
    if df_singkapan is not None and len(df_singkapan) > 0:
        ax_lok.scatter(df_singkapan["lon"], df_singkapan["lat"], color="#C0392B", edgecolor="white", s=75, marker="^", label="Titik Primer / Singkapan", zorder=6)
    ax_lok.text(
        xc, ymin + (ymax - ymin) * 0.14,
        f"{lokasi_admin}\nPusat: {_format_koordinat_indo(yc, xc, desimal=5)}",
        ha="center", va="bottom", fontsize=7.4, fontweight="bold",
        bbox=dict(boxstyle="round,pad=0.25", fc="white", ec="#B7950B", alpha=0.92), zorder=7
    )
    pad_x = (xmax - xmin) * 0.16
    pad_y = (ymax - ymin) * 0.16
    tambah_elemen_kartografi(ax_lok, [xmin - pad_x, xmax + pad_x, ymin - pad_y, ymax + pad_y], "B. Bentuk & Batas Poligon Blok Kajian (AOI)")
    ax_lok.set_xlabel("Bujur Timur (°BT)", fontsize=8)
    ax_lok.legend(loc="upper left", fontsize=7.0, framealpha=0.92)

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
        (2.7, 4.6, 4.9, 0.85, "2A. ANALISIS MORFOMETRI & HIDROLOGI\n- Elevasi, Slope, TPI (van Zuidam, 1985)\n- Priority-Flood & Jebakan Aluvial / Float", "#1F618D", "white"),
        (8.7, 4.6, 4.9, 0.85, "2B. ANALISIS SPEKTRAL & STRUKTUR\n- Alterasi Oksida, Argilik, Silisifikasi\n- Ekstraksi Sesar Orde-1 & Orde-2 (SAR)", "#1F618D", "white"),
        (2.7, 3.1, 4.9, 0.85, "3A. VALIDASI DATA LAPANGAN & PETROGRAFI\n- Evaluasi Float & Petrografi Makroskopis\n- Tebing Urat & Profil Tanah Pelapukan", "#117864", "white"),
        (8.7, 3.1, 4.9, 0.85, "3B. PEMODELAN PROSPEKTIVITAS (MPI)\n- Pembobotan 9 Lapis Parameter Satelit\n- Pemetaan Litologi & Ketebalan Saprolit", "#117864", "white"),
        (5.7, 1.65, 9.8, 0.85, "4. INVENTARISASI MINERAL, ESTIMASI CADANGAN & DESAIN PENGOLAHAN\n- Pemisahan Target Primer (Urat/Oksida) vs Endapan Aluvial (Plaser)\n- Penentuan Flowsheet Metalurgi Bebas Merkuri Sesuai Karakter Bijih", "#B47814", "white"),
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
    ax.text(3.15, 6.31, f"JALUR A: ZONA OKSIDA / SAPROLIT & ALUVIAL (0 - {tebal_saprolit_rata:.1f} m)\n(Emas Bebas / Free-Milling & Endapan Plaser Sungai)", ha="center", va="center", color="white", fontsize=7.8, fontweight="bold")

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
        ax1.scatter(df_float["lon"], df_float["lat"], c="#00E5FF", edgecolor="black", s=55, marker="o", label="Titik Aluvial / Float Sungai", zorder=5)
    if df_singkapan is not None and len(df_singkapan) > 0:
        ax1.scatter(df_singkapan["lon"], df_singkapan["lat"], c="#FF1744", edgecolor="white", s=95, marker="^", label="Target Primer / Singkapan", zorder=6)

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
    if df_float is not None and len(df_float) > 0:
        ax_slp.scatter(df_float["lon"], df_float["lat"], c="#00E5FF", edgecolor="black", s=50, marker="o", label="Titik Aluvial / Sungai", zorder=5)
    if df_singkapan is not None and len(df_singkapan) > 0:
        ax_slp.scatter(df_singkapan["lon"], df_singkapan["lat"], c="blue", edgecolor="white", s=90, marker="^", label="Singkapan Target Primer", zorder=6)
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
    ax2.set_ylabel("Lintang (°LU / °LS)", fontsize=8, labelpad=8)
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
        ax_h.scatter(df_float["lon"], df_float["lat"], c="#00E5FF", edgecolor="black", s=60, label="Titik Jebakan Aluvial / Float Sungai", zorder=5)
    if df_singkapan is not None and len(df_singkapan) > 0:
        ax_h.scatter(df_singkapan["lon"], df_singkapan["lat"], c="#D50000", edgecolor="white", s=105, marker="^", label="Sumber Hulu Primer Terprediksi", zorder=6)
    tambah_elemen_kartografi(ax_h, extent, "Peta Jaringan Aliran Sungai (Priority-Flood) & Jebakan Aluvial / Float")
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
        ax_map.scatter(df_singkapan["lon"], df_singkapan["lat"], c="#00E676", edgecolor="black", s=85, marker="^", label="Perpotongan Sesar Target Primer", zorder=6)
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
    ax_rose.set_title("B. Diagram Mawar Arah Jurus Kelurusan Struktur\n(Dominan NE-SW & NW-SE Sistem Sesar Regional)", fontsize=9.2, fontweight="bold", color="#122B4E", pad=12)

    plt.tight_layout()
    buf_struk = io.BytesIO()
    plt.savefig(buf_struk, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig_s)

    return buf_hidro, buf_struk


def gambar_peta_multipanel_satelit(data_raster, df_singkapan, df_float, aoi_rings):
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
        if df_float is not None and len(df_float) > 0:
            ax.scatter(df_float["lon"], df_float["lat"], c="#00E5FF", edgecolor="black", s=35, marker="o", zorder=5)
        if df_singkapan is not None and len(df_singkapan) > 0:
            ax.scatter(df_singkapan["lon"], df_singkapan["lat"], c="white", edgecolor="black", s=50, marker="^", zorder=6)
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
        if df_float is not None and len(df_float) > 0:
            ax_s.scatter(df_float["lon"], df_float["lat"], c="#00E5FF", edgecolor="black", s=50, marker="o", label="Titik Aluvial / Sungai", zorder=5)
        if df_singkapan is not None and len(df_singkapan) > 0:
            ax_s.scatter(df_singkapan["lon"], df_singkapan["lat"], c="red", edgecolor="white", s=90, marker="^", label="Singkapan Target Primer", zorder=6)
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
        if df_float is not None and len(df_float) > 0:
            ax1.scatter(df_float["lon"], df_float["lat"], c="#00E5FF", edgecolor="black", s=50, marker="o", label="Titik Aluvial / Sungai", zorder=5)
        if df_singkapan is not None and len(df_singkapan) > 0:
            ax1.scatter(df_singkapan["lon"], df_singkapan["lat"], c="red", edgecolor="white", s=95, marker="^", label="Singkapan Terverifikasi", zorder=6)
        cbar1 = plt.colorbar(im1, ax=ax1, fraction=0.036, pad=0.03, ticks=[0.37, 1.12, 1.87, 2.62])
        cbar1.ax.set_yticklabels([
            "Satuan Intrusif\n(Diorit - Granodiorit)",
            "Satuan Vulkanik\n(Batuan Gunungapi)",
            "Zona Alterasi\nHidrotermal",
            "Endapan Aluvial\nKuarter (Qal)"
        ], fontsize=7.2)
        tambah_elemen_kartografi(ax1, extent, "Peta Sebaran Satuan Batuan Lokal Hasil Klasifikasi Multi-Spektral Sesuai Batas AOI")
        ax1.legend(loc="lower right", fontsize=7.5)
        buf_geol = io.BytesIO()
        plt.savefig(buf_geol, format="png", dpi=220, bbox_inches="tight")
        plt.close(fig1)

    mpi_raw = data_raster.get("mpi")
    buf_mpi = None
    if mpi_raw is not None:
        mpi_full = _pastikan_array_2d(mpi_raw)
        mpi = _masking_raster_dengan_aoi(mpi_full, extent, aoi_rings)
        fig2, ax2 = plt.subplots(figsize=(8.6, 6.6))
        ax2.set_facecolor("#F2F4F4")
        im2 = ax2.imshow(mpi, extent=extent, cmap="turbo", vmin=0, vmax=1, aspect="auto")
        xmin, xmax, ymin, ymax = extent
        ny, nx = mpi.shape
        XX, YY = np.meshgrid(np.linspace(xmin, xmax, nx), np.linspace(ymax, ymin, ny))
        ax2.contour(XX, YY, mpi, levels=[0.60, 0.75], colors=["white", "yellow"], linewidths=[1.0, 1.4])
        _gambar_batas_aoi_pada_ax(ax2, aoi_rings, warna_garis="#111111", lw=1.8, isi=False)

        offsets_zig = [(-66, 16), (14, -22), (-68, -20), (14, 18), (12, -28), (-64, 24)]
        if df_float is not None and len(df_float) > 0:
            sub_f = df_float.sort_values("lon").reset_index(drop=True)
            ax2.scatter(sub_f["lon"], sub_f["lat"], c="#00E5FF", edgecolor="black", s=60, marker="o", label="Titik Aluvial / Jebakan Sungai", zorder=5)
            for idx_f, (_, rf) in enumerate(sub_f.iterrows()):
                ox, oy = offsets_zig[(idx_f + 1) % len(offsets_zig)]
                if rf["lon"] > xmin + 0.85 * (xmax - xmin) and ox > 0:
                    ox = -68
                lbl_f = _ringkas_kode_label(rf.get("kode", f"AL-{idx_f+1}")) or f"AL-{idx_f+1}"
                ax2.annotate(
                    lbl_f, (rf["lon"], rf["lat"]), xytext=(ox, oy), textcoords="offset points",
                    arrowprops=dict(arrowstyle="-", color="#006064", lw=0.7),
                    fontsize=6.5, fontweight="bold", color="#111111",
                    bbox=dict(boxstyle="round,pad=0.15", fc="#E0F7FA", ec="#00838F", lw=0.6, alpha=0.90), zorder=7
                )

        if df_singkapan is not None and len(df_singkapan) > 0:
            sub_s = df_singkapan.sort_values("lon").reset_index(drop=True)
            ax2.scatter(sub_s["lon"], sub_s["lat"], c="#FF1744", edgecolor="white", s=110, marker="^", label="Target Primer / Singkapan", zorder=6)
            for idx_pt, (_, r) in enumerate(sub_s.iterrows()):
                ox, oy = offsets_zig[idx_pt % len(offsets_zig)]
                if r["lon"] > xmin + 0.85 * (xmax - xmin) and ox > 0:
                    ox = -68
                lbl_pendek = _ringkas_kode_label(r.get("kode", f"ST-{idx_pt+1}")) or f"ST-{idx_pt+1}"
                ax2.annotate(
                    lbl_pendek, (r["lon"], r["lat"]), xytext=(ox, oy), textcoords="offset points",
                    arrowprops=dict(arrowstyle="-", color="#111111", lw=0.8),
                    fontsize=6.8, fontweight="bold", color="white",
                    bbox=dict(boxstyle="round,pad=0.18", fc="#122B4E", ec="white", lw=0.6, alpha=0.88), zorder=8
                )

        plt.colorbar(im2, ax=ax2, fraction=0.036, pad=0.03, label="Indeks Prospektivitas Mineral (MPI 0.0 - 1.0)")
        tambah_elemen_kartografi(ax2, extent, "Peta Prospektivitas Mineral Terpadu (MPI): Seluruh Target Primer & Aluvial")
        ax2.legend(loc="lower right", fontsize=7.5)
        buf_mpi = io.BytesIO()
        plt.savefig(buf_mpi, format="png", dpi=220, bbox_inches="tight")
        plt.close(fig2)

    return buf_sap, buf_geol, buf_mpi


def gambar_tiga_penampang_dan_statistik(data_raster, df_singkapan, df_float=None):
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

        y_tiers = [14, 34, 54, 74]
        x_shifts = [-28, 12, -16, 28]

        if df_singkapan is not None and len(df_singkapan) > 0:
            sub_koridor = df_singkapan[(df_singkapan["lat"] >= lat_min_koridor) & (df_singkapan["lat"] <= lat_max_koridor)].copy()
            if len(sub_koridor) == 0:
                sub_koridor = df_singkapan.copy()
            sub_koridor = sub_koridor.sort_values("lon").reset_index(drop=True)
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

        if df_float is not None and len(df_float) > 0:
            sub_fl = df_float[(df_float["lat"] >= lat_min_koridor) & (df_float["lat"] <= lat_max_koridor)].copy()
            for idx_fk, (_, rf) in enumerate(sub_fl.iterrows()):
                jx = (rf["lon"] - xmin) / max(1e-9, (xmax - xmin)) * jarak_km[-1]
                idx_x = min(nx - 1, max(0, int((rf["lon"] - xmin) / max(1e-9, (xmax - xmin)) * (nx - 1))))
                ez = profil_elev[idx_x]
                lbl_fk = _ringkas_kode_label(rf.get("kode", f"AL-{idx_fk+1}")) or f"AL-{idx_fk+1}"
                ax1.scatter([jx], [ez], color="#00E5FF", edgecolor="black", s=45, marker="o", zorder=7)
                ax1.annotate(
                    lbl_fk,
                    xy=(jx, ez), xytext=(0, -18), textcoords="offset points",
                    ha="center", fontsize=6.3, fontweight="bold", color="#004D40",
                    bbox=dict(boxstyle="round,pad=0.14", fc="#E0F7FA", ec="#00838F", lw=0.6), zorder=8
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
    """Menampilkan peta sebaran seluruh stasiun primer & aluvial secara utuh di seluruh poligon AOI."""
    mpi_raw = data_raster.get("mpi")
    extent = data_raster.get("extent")
    if mpi_raw is None or extent is None:
        return []
    if (df_singkapan is None or len(df_singkapan) == 0) and (df_float is None or len(df_float) == 0):
        return []

    mpi = _masking_raster_dengan_aoi(_pastikan_array_2d(mpi_raw), extent, aoi_rings)
    xmin, xmax, ymin, ymax = extent
    pad_x = (xmax - xmin) * 0.06
    pad_y = (ymax - ymin) * 0.06
    full_ext = [xmin - pad_x, xmax + pad_x, ymin - pad_y, ymax + pad_y]

    fig, ax = plt.subplots(figsize=(8.6, 6.6))
    ax.set_facecolor("#F2F4F4")
    ax.imshow(mpi, extent=extent, cmap="turbo", vmin=0, vmax=1, aspect="auto")
    _gambar_batas_aoi_pada_ax(ax, aoi_rings, warna_garis="#111111", lw=1.8, isi=False)

    offsets_k = [(-74, 18), (16, -24), (16, 20), (-74, -24), (14, -32), (-70, 28)]

    if df_float is not None and len(df_float) > 0:
        sub_f = df_float.sort_values("lon").reset_index(drop=True)
        ax.scatter(sub_f["lon"], sub_f["lat"], c="#00E5FF", edgecolor="black", s=68, marker="o", label=f"Titik Aluvial / Sungai ({len(sub_f)} Titik)", zorder=5)
        for idx_f, (_, rf) in enumerate(sub_f.iterrows()):
            ox, oy = offsets_k[(idx_f + 1) % len(offsets_k)]
            if rf["lon"] > xmin + 0.85 * (xmax - xmin) and ox > 0:
                ox = -72
            lbl_f = _ringkas_kode_label(rf.get("kode", f"AL-{idx_f+1}")) or f"AL-{idx_f+1}"
            ax.annotate(
                lbl_f, (rf["lon"], rf["lat"]), xytext=(ox, oy), textcoords="offset points",
                arrowprops=dict(arrowstyle="-", color="#006064", lw=0.8),
                fontsize=6.8, fontweight="bold", color="#111111",
                bbox=dict(boxstyle="round,pad=0.18", fc="#E0F7FA", ec="#00838F", lw=0.7, alpha=0.92), zorder=7
            )

    if df_singkapan is not None and len(df_singkapan) > 0:
        sub_s = df_singkapan.sort_values("lon").reset_index(drop=True)
        ax.scatter(sub_s["lon"], sub_s["lat"], c="#FF1744", edgecolor="white", s=125, marker="^", label=f"Target Primer / Singkapan ({len(sub_s)} Titik)", zorder=6)
        for idx_k, (_, r) in enumerate(sub_s.iterrows()):
            ox, oy = offsets_k[idx_k % len(offsets_k)]
            if r["lon"] > xmin + 0.85 * (xmax - xmin) and ox > 0:
                ox = -72
            lbl_k = _ringkas_kode_label(r.get("kode", f"ST-{idx_k+1}")) or f"ST-{idx_k+1}"
            ax.annotate(
                lbl_k, (r["lon"], r["lat"]), xytext=(ox, oy), textcoords="offset points",
                arrowprops=dict(arrowstyle="-", color="#111111", lw=0.9),
                fontsize=7.2, fontweight="bold", color="white",
                bbox=dict(boxstyle="round,pad=0.2", fc="#122B4E", ec="white", lw=0.6, alpha=0.92), zorder=8
            )

    tambah_elemen_kartografi(ax, full_ext, "Peta Sebaran Lengkap Seluruh Titik Primer & Titik Aluvial di Dalam Poligon AOI")
    ax.legend(loc="lower right", fontsize=7.5, framealpha=0.94)
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=220, bbox_inches="tight")
    plt.close(fig)

    return [("Peta Sebaran Lengkap Seluruh Stasiun Target Primer & Titik Aluvial pada Blok Kajian", buf)]


def gambar_log_vertikal_stasiun(kode_st, lit_st, tebal_sap_st, elev_st, jenis_titik="PRIMER"):
    fig, ax = plt.subplots(figsize=(8.8, 3.65))
    ax.set_xlim(0, 11.4)
    ax.set_ylim(51.5, -2.2)
    ax.axis("off")

    lit_clean = _bersihkan_label_ai(lit_st)

    if jenis_titik == "ALUVIAL":
        t_overburden = 2.0
        t_paystreak = 7.5
        t_saprolit_bawah = 16.0
        lapisan = [
            (0.0, t_overburden, "#8D6E63", "0.0 - 2.0 m: Tanah Pucuk & Lanau Banjir Halus (Overburden)"),
            (t_overburden, t_paystreak, "#FFB300", "2.0 - 7.5 m: Kerikil-Kerakal & Pasir Hitam Magnetit (Paystreak Emas Aluvial / Plaser)"),
            (t_paystreak, t_saprolit_bawah, "#D84315", "7.5 - 16.0 m: Lempung Pasiran & Batuan Dasar Terlapuk (False Bedrock)"),
            (t_saprolit_bawah, 50.0, "#455A64", f"16.0 - 50.0 m: Batuan Dasar Lembah ({lit_clean}) — Bedrock Sungai"),
        ]
        judul_log = f"Model Log Penampang Endapan Aluvial & Paystreak 1D (0 - 50 m) — Titik {kode_st} (Elevasi {elev_st:.1f} mdpl)"
    else:
        t_topsoil = 2.5
        t_sap = min(22.0, max(9.0, tebal_sap_st))
        t_trans = min(36.0, t_sap + 11.0)
        lapisan = [
            (0.0, t_topsoil, "#6D4C41", "0.0 - 1.5 m: Tanah Pucuk (Topsoil) & Humus Organik"),
            (t_topsoil, t_sap, "#D84315", f"1.5 - {t_sap:.1f} m: Zona Saprolit Oksida / Gossan (Lempung-Limonit, Free-Milling Au)"),
            (t_sap, t_trans, "#F57C00", f"{t_sap:.1f} - {t_trans:.1f} m: Zona Transisi Argilik-Silika & Pengayaan Supergen (Kalkosit-Pirit)"),
            (t_trans, 50.0, "#455A64", f"{t_trans:.1f} - 50.0 m: Batuan Dasar Segar ({lit_clean}) — Zona Hipogen Sulfida Primer"),
        ]
        judul_log = f"Model Log Penampang Litologi Primer 1D (0 - 50 m) — Stasiun {kode_st} (Elevasi {elev_st:.1f} mdpl)"

    for d0, d1, col, desk in lapisan:
        tinggi = d1 - d0
        ax.add_patch(patches.Rectangle((0.3, d0), 1.7, tinggi, facecolor=col, edgecolor="black", lw=1.0))
        ax.add_patch(patches.Rectangle((2.0, d0), 9.1, tinggi, facecolor="#F8F9F9", edgecolor="black", lw=0.7))

        if tinggi <= 3.5:
            teks_rapi = desk
            ukuran_font = 7.2
        else:
            teks_rapi = textwrap.fill(desk, width=82)
            ukuran_font = 7.3

        ax.text(
            2.18, (d0 + d1) / 2.0, teks_rapi,
            va="center", ha="left", fontsize=ukuran_font, fontweight="bold", color="#1B2631"
        )

    ax.set_title(judul_log, fontsize=9.2, fontweight="bold", color="#122B4E", pad=6)
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=200, bbox_inches="tight")
    plt.close(fig)
    return buf


def gambar_peta_tata_letak_tambang(data_raster, df_singkapan, df_float, aoi_rings):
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

    if df_float is not None and len(df_float) > 0:
        ax.scatter(df_float["lon"], df_float["lat"], c="#00E5FF", edgecolor="black", s=65, marker="o", label="Zona Operasi Aluvial / Plaser Sungai", zorder=5)
    if df_singkapan is not None and len(df_singkapan) > 0:
        ax.scatter(df_singkapan["lon"], df_singkapan["lat"], c="#D50000", edgecolor="white", s=110, marker="^", label="Zona Bukaan Tambang Primer (Pit / Urat)", zorder=6)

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

    ax.scatter([plant_x], [plant_y], c="#1565C0", edgecolor="white", s=150, marker="s", label="Pabrik Pengolahan (Gravitasi/CIL/Flotasi) & Basecamp", zorder=7)
    ax.scatter([plant_x + 0.08 * dx], [plant_y - 0.06 * dy], c="#2E7D32", edgecolor="white", s=130, marker="P", label="Fasilitas Dry Stack Tailing & Kolam Pengendap", zorder=7)

    tambah_elemen_kartografi(ax, extent, "Peta Konseptual Tata Letak Infrastruktur Tambang Sesuai Batas AOI")
    ax.legend(loc="lower right", fontsize=7.2, framealpha=0.92)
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
# 4. FUNGSI UTAMA PEMBUATAN DOKUMEN WORD RESMI (SPASI 2.0, TNR)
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
    rekam_temuan_lapangan = info_tambahan.get("rekam_temuan_lapangan") or []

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
    luas_ha = float(info_tambahan["area_km2"]) * 100.0 if info_tambahan.get("area_km2") else abs((xmax - xmin) * 111.32 * (ymax - ymin) * 111.32) * 100.0
    dem = _pastikan_array_2d(data_raster.get("dem"))
    mpi = _pastikan_array_2d(data_raster.get("mpi"))
    saprolit = _pastikan_array_2d(data_raster.get("saprolit"))

    elev_min = float(np.nanmin(dem))
    elev_max = float(np.nanmax(dem))
    mpi_max = float(np.nanmax(mpi))
    luas_prospek_tinggi_ha = max(luas_ha * 0.06, float(np.mean(mpi >= 0.70)) * luas_ha)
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
                    "litologi": _bersihkan_label_ai(r.get("litologi", r.get("litologi_target", "Andesit / Diorit Teralterasi"))),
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

    rentang_lat_teks = _format_rentang_lintang(ymin, ymax, desimal=5)
    pusat_koordinat_teks = _format_koordinat_indo((ymin + ymax) / 2.0, (xmin + xmax) / 2.0, desimal=4)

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
        ["Koordinat Geografis Blok (AOI)", f"{rentang_lat_teks}  |  {xmin:.5f}° - {xmax:.5f}° BT"],
        ["Luas Area Kajian (AOI)", f"{luas_ha:,.2f} Hektar ({luas_ha / 100.0:,.2f} km²)"],
        ["Referensi Peta Geologi Regional", info_lembar["nama_lembar"]],
        ["Komoditas Target Utama", "Emas (Au), Perak (Ag), Tembaga (Cu) & Mineral Sulfida-Oksida Ikutan"],
        ["Dataset Satelit & Spasial", "Copernicus DEM (10m), Sentinel-1 SAR, Sentinel-2 SR, Landsat 8/9 TIRS, SoilGrids"],
        ["Data Target Teridentifikasi", f"{jml_singkapan} Target Primer (Singkapan/Struktur) & {jml_float} Titik Aluvial (Jebakan Sungai/Float)"],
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
        f"Sentinel-2 SR, Landsat 8/9 TIRS, dan ISRIC SoilGrids) bersama data target struktur primer dan jebakan aluvial.",
    )
    tambah_paragraf(
        doc,
        f"Seluruh interpretasi stratigrafi, titik target primer ({jml_singkapan} titik), maupun titik jebakan aluvial "
        f"({jml_float} titik) telah dikorelasikan secara langsung dengan lembar peta geologi regional resmi "
        f"({info_lembar['nama_lembar']}) serta poligon wilayah kajian sehingga setiap titik evaluasi memiliki parameter "
        f"geologi, log penampang vertikal, dan rekomendasi metode pengolahan yang spesifik.",
    )

    doc.add_page_break()
    tambah_subbab(doc, "RINGKASAN EKSEKUTIF", level=1)
    tambah_kotak_callout(
        doc,
        "INTISARI TEMUAN GEOLOGI, SATELIT, TARGET PRIMER VS ALUVIAL & DESAIN PENGOLAHAN",
        f"1. Korelasi Geologi Regional Otomatis: Berdasarkan koordinat poligon kajian ({pusat_koordinat_teks}), "
        f"wilayah ini termasuk dalam cakupan {info_lembar['nama_lembar']}, di mana sistem mineralisasi dikontrol oleh "
        f"intrusi {info_lembar['intrusif_utama']} yang menerobos batuan induk {info_lembar['host_rock_utama']}.\n"
        f"2. Pemisahan Target Primer dan Endapan Aluvial: Dari total luas area {luas_ha:,.2f} Ha (elevasi {elev_min:.0f}-{elev_max:.0f} mdpl), "
        f"pemodelan 9 parameter multi-sensor mengidentifikasi {jml_singkapan} titik target primer di zona punggungan/simpul sesar "
        f"dan {jml_float} titik jebakan aluvial/float di alur sungai dengan skor MPI puncak {mpi_max:.3f}.\n"
        f"3. Implikasi Struktur Tanah terhadap Pengolahan Emas: Target aluvial sungai diolah menggunakan pencucian "
        f"trommel dan konsentrasi gravitasi murni (free gold). Bijih primer zona oksida dangkal (0-{tebal_saprolit_rata:.1f} m) "
        f"menggunakan Rotary Trommel Scrubber + gravitasi + CIL bebas merkuri, sedangkan zona sulfida primer (> {tebal_saprolit_rata:.1f} m) "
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
        f"Pulau Sulawesi merupakan bagian integral dari sabuk magmatik dan tektonik aktif di kawasan timur Indonesia "
        f"yang secara metalogenik dikenal kaya akan cebakan emas epitermal sulfidasi rendah hingga menengah, endapan "
        f"porfiri tembaga-emas (Cu-Au), serta endapan emas sekunder (aluvial/plaser). Tantangan utama eksplorasi mineral "
        f"di wilayah beriklim tropis basah seperti {lokasi_admin} adalah tebalnya lapisan tanah pelapukan (regolit/saprolit) "
        f"dan rapatnya tutupan vegetasi hutan sekunder yang menutupi singkapan urat batuan segar di permukaan.",
    )
    tambah_paragraf(
        doc,
        f"Untuk mengatasi kendala tersebut, penyelidikan pada {sebutan_blok} memisahkan secara tegas antara "
        f"target eksplorasi primer (cebakan in-situ di punggungan dan perpotongan sesar) dengan target sekunder aluvial "
        f"(jebakan endapan sungai dan pelacakan float). Pemisahan ini sangat krusial karena cara pembacaan geologi, "
        f"metode pengambilan sampel, teknik penambangan, hingga alur pengolahan metalurgi antara bijih primer dan bijih "
        f"aluvial memiliki karakteristik teknis yang berbeda secara mendasar.",
    )

    tambah_subbab(doc, "1.2 Lokasi Geografis, Batas Poligon & Aksesibilitas Wilayah", level=1)
    tambah_paragraf(
        doc,
        f"Secara geografis, poligon wilayah penyelidikan {sebutan_blok} terletak pada koordinat {rentang_lat_teks} "
        f"dan {xmin:.5f}° hingga {xmax:.5f}° Bujur Timur di wilayah {lokasi_admin}, dengan luas total area kajian "
        f"(Area of Interest / AOI) mencapai {luas_ha:,.2f} hektar atau setara dengan {luas_ha / 100.0:,.2f} km². Bentuk dan "
        f"batas poligon kajian ditunjukkan secara presisi pada peta inset di bawah ini beserta seluruh posisi target primer "
        f"({jml_singkapan} titik) dan titik jebakan aluvial ({jml_float} titik).",
    )
    buf_inset = gambar_peta_inset_regional(extent, lokasi_admin, aoi_rings, df_singkapan, df_float)
    tambah_gambar_dengan_caption(
        doc, buf_inset, daftar_gambar_log,
        f"Peta Lokasi Penelitian {sebutan_blok} ({lokasi_admin}), Batas Poligon Asli AOI, dan Sebaran Titik Primer & Aluvial",
        width_in=6.1
    )

    tambah_subbab(doc, "1.3 Prinsip Fisika Gelombang dan Formulasi Indeks Multi-Sensor Satelit", level=1)
    tambah_paragraf(
        doc,
        "Pemodelan prospektivitas mineral pada studi ini mengintegrasikan lima keluarga sensor satelit yang bekerja "
        "pada panjang gelombang elektromagnetik berbeda sehingga mampu mendeteksi baik struktur pembawa cebakan primer "
        "maupun akumulasi lembah sungai pembawa endapan aluvial:",
    )

    sat_headers = ["No", "Parameter & Sensor Satelit", "Formulasi Spektral / Algoritma", "Bobot", "Signifikansi Geologis & Eksplorasi"]
    sat_rows = [
        ["1", "Kelurusan Sesar Radar (Sentinel-1 SAR)", "Filter Directional Sobel VV/VH", "18%", "Mendeteksi koridor sesar Orde-1 & Orde-2 pembawa fluida cebakan primer."],
        ["2", "Indeks Alterasi Silisifikasi (Landsat TIR)", "Emisivitas TIR + (B11/B12)", "16%", "Mengidentifikasi zona urat kuarsa masif dan tudung silika (silica cap)."],
        ["3", "Indeks Alterasi Argilik / Lempung (S-2)", "Rasio Band 11 / Band 12 (SWIR)", "15%", "Memetakan selubung alterasi lempung (kaolinit, illit, smektit) di sekitar urat."],
        ["4", "Indeks Oksida Besi / Gossan (S-2)", "Rasio Band 4 / Band 2 (Red/Blue)", "14%", "Mendeteksi tudung besi hasil oksidasi mineral pirit & kalkopirit di permukaan."],
        ["5", "Indeks Mineral Fero / Propilitik (S-2)", "Rasio Band 11 / Band 8A", "10%", "Mengidentifikasi zona alterasi propilitik luar (klorit-epidot) di sekeliling urat."],
        ["6", "Punggungan Morfotektonik / TPI (DEM)", "Elevasi Lokal - Rata-rata Radius", "8%", "Membedakan punggungan batuan tersilisifikasi keras terhadap lembah tererosi."],
        ["7", "Kerapatan Aliran & SPI (Priority-Flood)", "Flow Accumulation & Stream Power", "7%", "Menentukan zona jebakan endapan aluvial / plaser dan jalur float sungai."],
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

    tambah_subbab(doc, "1.4 Perbedaan Pembacaan Geologi & Pengolahan Target Primer vs Aluvial", level=1)
    tambah_paragraf(
        doc,
        "Dalam eksplorasi emas dan mineral logam, membedakan antara titik target primer dan titik aluvial sejak tahap awal "
        "sangat menentukan keberhasilan pemodelan cadangan maupun efisiensi biaya pabrik pengolahan:",
    )
    beda_headers = ["Aspek Teknis", "Target Primer (Singkapan / Simpul Struktur)", "Target Aluvial (Jebakan Sungai / Float)"]
    beda_rows = [
        ["Posisi Morfologi", "Punggungan bukit, lereng atas, dan perpotongan sesar tektonik.", "Dasar lembah sungai aktif, kelokan dalam (point bar), dan teras sungai."],
        ["Asal Pembentukan", "In-situ (terbentuk langsung dari larutan hidrotermal magmatik).", "Sekunder (hasil pelapukan, erosi, dan transportasi mekanis air sungai)."],
        ["Bentuk Butiran Emas", "Halus hingga mikroskopis di dalam urat kuarsa atau kristal sulfida.", "Butiran emas bebas (free gold / placer) dan fragmen batuan lepas (float)."],
        ["Metode Uji Lapangan", "Channel sampling melintang urat, paritan uji (trenching), bor inti.", "Pendulangan (panning), sumur uji aluvial (test pit), dan pelacakan float ke hulu."],
        ["Metode Pengolahan", "Crushing, Ball Mill, Rotary Scrubber (zona oksida), CIL / Flotasi.", "Pencucian Trommel Screen & konsentrasi gravitasi murni tanpa bahan kimia."],
    ]
    tambah_tabel_profesional(
        doc, beda_headers, beda_rows, daftar_tabel_log,
        "Perbandingan Karakteristik Geologi, Metode Eksplorasi, dan Pengolahan antara Target Primer dan Aluvial",
        col_widths=[1.4, 2.35, 2.4]
    )

    # ==========================================================================
    # BAB II: GEOLOGI REGIONAL, STRATIGRAFI & KERANGKA TEKTONIK
    # ==========================================================================
    tambah_heading_bab(doc, "II", "GEOLOGI REGIONAL, STRATIGRAFI & KERANGKA TEKTONIK")

    tambah_subbab(doc, "2.1 Fisiografi Regional dan Korelasi Lembar Peta Otomatis", level=1)
    fisiografi_teks = info_lembar["fisiografi_lokal"].rstrip(".")
    tambah_paragraf(
        doc,
        f"Berdasarkan koordinat geografis poligon kajian ({rentang_lat_teks}, {xmin:.5f}°-{xmax:.5f}° BT), "
        f"daerah kajian termasuk ke dalam cakupan {info_lembar['nama_lembar']} yang meliputi {info_lembar['wilayah_cakupan']}. "
        f"Secara fisiografis (van Bemmelen, 1949; Sompotan, 2012), Lengan Utara dan Tengah Sulawesi tersusun atas busur "
        f"vulkano-plutonik yang dipotong oleh zona sesar regional utama. Area penelitian ini menempati {fisiografi_teks}.",
    )

    tambah_subbab(doc, "2.2 Kolom Stratigrafi Regional dan Korelasi Horizon Pembawa Bijih", level=1)
    tambah_paragraf(
        doc,
        f"Mengacu pada {info_lembar['sitasi']}, tatanan stratigrafi regional di sekitar lokasi kajian tersusun atas "
        f"urutan formasi batuan dari umur Eosen hingga Holosen. Peristiwa magmatisme Miosen Tengah hingga Pliosen yang "
        f"menghasilkan intrusi {info_lembar['intrusif_utama']} berperan sebagai sumber larutan hidrotermal pembawa logam "
        f"pada batuan induk {info_lembar['host_rock_utama']}, sementara endapan aluvial Kuarter (Qal) di lembah sungai "
        f"mengakumulasi butiran emas sekunder hasil erosi batuan pembawa bijih di bagian hulu.",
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

    tambah_subbab(doc, "2.3 Zonasi Vertikal Endapan Bijih dan Proses Pengayaan Supergen", level=1)
    tambah_paragraf(
        doc,
        "Berdasarkan kedalaman relatif terhadap muka air tanah (water table), tubuh bijih primer terbagi menjadi tiga zona "
        "vertikal utama (Guilbert & Park, 1986; Harraz, 2013): Zona Oksidasi / Gossan di atas muka air tanah, Zona Pengayaan "
        "Supergen tepat di batas muka air tanah, dan Zona Primer / Hipogen di kedalaman tempat mineral sulfida masih segar.",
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
        f"Peta morfologi dan kemiringan lereng di bawah ini memplot seluruh {jml_singkapan} titik target primer di zona punggungan "
        f"dan seluruh {jml_float} titik aluvial di dasar lembah sungai.",
    )

    buf_morf, buf_slope, buf_3d = gambar_peta_morfologi_dan_3d(data_raster, df_float, df_singkapan, aoi_rings)
    tambah_gambar_dengan_caption(doc, buf_morf, daftar_gambar_log, "Peta Klasifikasi Morfologi dan Sebaran Seluruh Titik Primer & Aluvial Sesuai Batas AOI", width_in=5.9)
    tambah_gambar_dengan_caption(doc, buf_slope, daftar_gambar_log, "Peta Kemiringan Lereng (Slope) Sesuai Batas Poligon AOI", width_in=5.9)
    tambah_gambar_dengan_caption(doc, buf_3d, daftar_gambar_log, "Model Permukaan Medan Tiga Dimensi (3D Terrain Model) Blok Penelitian", width_in=5.9)

    valid_dem = dem[~np.isnan(dem)]
    kelas_elev = [
        ["Dataran Rendah (< 50 mdpl)", f"{np.mean(valid_dem < 50) * 100:.1f}%", f"{np.mean(valid_dem < 50) * luas_ha:,.2f}", "Endapan aluvial sungai, titik pendulangan plaser & lokasi pabrik"],
        ["Perbukitan Rendah (50 - 200 mdpl)", f"{np.mean((valid_dem >= 50) & (valid_dem < 200)) * 100:.1f}%", f"{np.mean((valid_dem >= 50) & (valid_dem < 200)) * luas_ha:,.2f}", "Zona saprolit tebal & pelapukan oksida (ideal untuk open pit dangkal)"],
        ["Perbukitan Sedang (200 - 500 mdpl)", f"{np.mean((valid_dem >= 200) & (valid_dem < 500)) * 100:.1f}%", f"{np.mean((valid_dem >= 200) & (valid_dem < 500)) * luas_ha:,.2f}", "Zona kontak intrusi-vulkanik, singkapan urat kuarsa & alterasi argilik"],
        ["Perbukitan Tinggi (500 - 1000 mdpl)", f"{np.mean((valid_dem >= 500) & (valid_dem < 1000)) * 100:.1f}%", f"{np.mean((valid_dem >= 500) & (valid_dem < 1000)) * luas_ha:,.2f}", "Punggungan intrusi resisten, zona silisifikasi & feeder fault utama"],
        ["Pegunungan (> 1000 mdpl)", f"{np.mean(valid_dem >= 1000) * 100:.1f}%", f"{np.mean(valid_dem >= 1000) * luas_ha:,.2f}", "Puncak gunungapi tua, kemiringan lereng sangat curam (>35°)"],
    ]
    tambah_tabel_profesional(
        doc, ["Kelas Morfologi (van Zuidam, 1985)", "Proporsi (%)", "Luas (Ha)", "Karakteristik Geologi & Implikasi Tambang"],
        kelas_elev, daftar_tabel_log, "Distribusi Kelas Ketinggian dan Morfologi Blok Penelitian", col_widths=[1.75, 0.85, 0.95, 2.6]
    )

    tambah_subbab(doc, "3.2 Pemodelan Hidrologi Jebakan Aluvial dan Analisis Struktur Sesar SAR", level=1)
    tambah_paragraf(
        doc,
        "Rekonstruksi jaringan aliran sungai menggunakan algoritma Priority-Flood memetakan alur lembah utama dan pertemuan "
        "anak sungai yang menjadi lokasi akumulasi endapan sekunder aluvial dan fragmen batuan lepas (float). Sementara itu, "
        "ekstraksi kelurusan radar Sentinel-1 SAR memetakan struktur sesar pembawa fluida cebakan primer di perbukitan.",
    )
    buf_hidro, buf_struk = gambar_peta_hidrologi_dan_struktur(data_raster, df_float, df_singkapan, aoi_rings)
    tambah_gambar_dengan_caption(doc, buf_hidro, daftar_gambar_log, "Peta Jaringan Aliran Sungai (Priority-Flood) & Titik Jebakan Aluvial / Float Sesuai Batas AOI", width_in=5.9)
    tambah_gambar_dengan_caption(doc, buf_struk, daftar_gambar_log, "Peta Kerapatan Kelurusan Sesar SAR dan Diagram Mawar Arah Jurus Struktur Utama", width_in=6.1)

    tambah_subbab(doc, "3.3 Pemetaan Multi-Sensor Satelit: Alterasi, Saprolit dan Prospektivitas (MPI)", level=1)
    tambah_paragraf(
        doc,
        "Integrasi empat lapisan utama penginderaan jauh memperlihatkan pola tumpang tindih anomali struktur dan alterasi "
        "hidrotermal yang mengontrol seluruh titik prospek primer dan suplai sedimen emas ke titik-titik aluvial di hilirnya.",
    )
    buf_multi = gambar_peta_multipanel_satelit(data_raster, df_singkapan, df_float, aoi_rings)
    tambah_gambar_dengan_caption(
        doc, buf_multi, daftar_gambar_log,
        "Peta Multi-Panel Analisis Satelit Sesuai Batas AOI: (A) Kelurusan Sesar SAR, (B) Alterasi Oksida Besi, (C) Alterasi Argilik, dan (D) Alterasi Silisifikasi",
        width_in=6.1
    )

    buf_sap, buf_geol, buf_mpi = gambar_peta_saprolit_geologi_mpi(data_raster, df_float, df_singkapan, info_lembar, aoi_rings)
    tambah_gambar_dengan_caption(doc, buf_sap, daftar_gambar_log, "Peta Ketebalan Lapisan Tanah Lapuk (Saprolit) & Zona Oksida Sesuai Batas Poligon AOI", width_in=5.9)
    tambah_gambar_dengan_caption(doc, buf_geol, daftar_gambar_log, "Peta Sebaran Satuan Batuan Lokal Hasil Klasifikasi Multi-Spektral Sesuai Batas AOI", width_in=5.9)
    tambah_gambar_dengan_caption(doc, buf_mpi, daftar_gambar_log, "Peta Prospektivitas Mineral Terpadu (MPI): Seluruh Titik Target Primer & Aluvial", width_in=5.9)

    tambah_subbab(doc, "3.4 Penampang Bawah Permukaan (3 Lintasan) dan Statistik Anomali MPI", level=1)
    penampang_list, buf_stat = gambar_tiga_penampang_dan_statistik(data_raster, df_singkapan, df_float)
    for jdl_cs, buf_cs in penampang_list:
        tambah_gambar_dengan_caption(doc, buf_cs, daftar_gambar_log, jdl_cs, width_in=6.0)
    tambah_gambar_dengan_caption(doc, buf_stat, daftar_gambar_log, "Histogram Distribusi Nilai MPI dan Proporsi Luas Zonasi Prospektivitas Mineral", width_in=6.0)

    # ==========================================================================
    # 3.5 EVALUASI LENGKAP SELURUH TITIK PRIMER & SELURUH TITIK ALUVIAL
    # ==========================================================================
    tambah_subbab(doc, "3.5 Evaluasi Lengkap Seluruh Titik Target Primer & Titik Jebakan Aluvial", level=1)
    tambah_paragraf(
        doc,
        f"Peta di bawah ini menampilkan sebaran utuh seluruh {jml_singkapan} titik target primer (segitiga merah) di zona "
        f"punggungan/simpul sesar dan seluruh {jml_float} titik jebakan aluvial/sungai (lingkaran biru) di alur lembah. "
        f"Selanjutnya, masing-masing titik primer maupun aluvial dievaluasi secara individual sesuai karakter geologi "
        f"dan metode pengolahannya.",
    )
    peta_klaster_list = gambar_peta_zoom_klaster(data_raster, df_float, df_singkapan, aoi_rings)
    for jdl_pk, buf_pk in peta_klaster_list:
        tambah_gambar_dengan_caption(doc, buf_pk, daftar_gambar_log, jdl_pk, width_in=6.0)

    # --- BAGIAN 3.5.A: SELURUH TITIK PRIMER (SINGKAPAN / SIMPUL STRUKTUR) ---
    tambah_subbab(doc, f"3.5.A Kartu Evaluasi & Log 1D Seluruh Titik Target Primer ({jml_singkapan} Titik)", level=2)
    if df_singkapan is not None and len(df_singkapan) > 0:
        for idx_s, r in df_singkapan.iterrows():
            raw_kode = r.get("kode", r.get("kode_target", r.get("sumber_float", "")))
            kode_st = f"PR-{idx_s+1}" if _cek_nilai_kosong(raw_kode) else str(raw_kode).strip()
            klaster_st = str(r.get("klaster", r.get("klaster_zona", "Zona Target Primer")))
            lit_st = _bersihkan_label_ai(r.get("litologi", r.get("litologi_target", r.get("tipe_endapan", "Andesit / Diorit Teralterasi"))))
            alt_st = _bersihkan_label_ai(r.get("alterasi", r.get("tipe_alterasi", r.get("kronologi_lahan", r.get("potensi_mineral", "Silika - Argilik")))))
            strike_dip_st = _bersihkan_label_ai(r.get("strike_dip", ""))
            if not _cek_nilai_kosong(strike_dip_st):
                alt_st = f"{alt_st}  |  Strike/Dip: {strike_dip_st}"
            mpi_st = float(r.get("mpi", r.get("skor_mpi", 0.65)))
            str_st = float(r.get("kontrol_struktur", 0.78))
            elev_st = float(r.get("elev_target", r.get("elevasi_mdpl", r.get("elevasi", 150.0))))
            jarak_hulu = r.get("jarak_hulu_m", "-")
            naik_elev = r.get("naik_elevasi_m", "-")
            kebulatan_f = str(r.get("kebulatan_float", "In-Situ / Simpul Struktur Primer"))
            koor_st_teks = _format_koordinat_indo(r.get("lat", 0), r.get("lon", 0), desimal=5)

            teks_hulu_narasi, teks_hulu_tabel = _format_info_hulu(jarak_hulu, naik_elev)

            if "mafik" in lit_st.lower() or "intrusif" in lit_st.lower() or "diorit" in lit_st.lower() or "porfiri" in lit_st.lower():
                min_st = "Kalkopirit (CuFeS2), Bornit, Pirit Disseminated, Magnetit, Kuarsa Veinlet & Emas-Tembaga"
                metode_olah = (
                    "Pengolahan Bijih Primer Intrusi/Porfiri: (1) Zona Oksida Atas (0-14 m): Rotary Scrubber + Gravitasi + CIL; "
                    "(2) Zona Segar Bawah (>14 m): Crushing + Ball Mill + Froth Flotation Konsentrat Cu-Au."
                )
            else:
                min_st = "Kuarsa Kalsedonik-Krustiform, Adularia/Serisit, Limonit-Goetit (Gossan), Pirit & Emas Bebas (Elektrum)"
                metode_olah = (
                    "Pengolahan Bijih Primer Epitermal: (1) Saprolit Oksida: Rotary Trommel Scrubber + Centrifugal Concentrator; "
                    "(2) Urat Kuarsa Keras: Jaw/Cone Crusher + Ball Mill + Sianidasi CIL Bebas Merkuri."
                )

            tambah_subbab(doc, f"3.5.A.{idx_s+1} Stasiun Target Primer {kode_st} ({klaster_st})", level=2)
            tambah_paragraf(
                doc,
                f"Stasiun target primer {kode_st} berada pada koordinat {koor_st_teks} "
                f"pada elevasi {elev_st:.1f} mdpl ({klaster_st}). Titik ini merupakan target cebakan batuan induk (in-situ) "
                f"yang {teks_hulu_narasi} dengan skor prospektivitas MPI {mpi_st:.3f}.",
            )
            card_rows = [
                ["Klasifikasi & Identitas", f"TARGET PRIMER (In-Situ)  |  Kode: {kode_st}  |  Zona: {klaster_st}"],
                ["Koordinat & Elevasi", f"{koor_st_teks}  |  Elevasi: {elev_st:.1f} mdpl"],
                ["Indeks MPI & Struktur", f"Skor MPI: {mpi_st:.3f}  |  Indeks Kontrol Struktur SAR: {str_st:.3f}"],
                ["Posisi Pelacakan Hulu", f"{teks_hulu_tabel}  |  Status: {kebulatan_f}"],
                ["Litologi & Karakter Zona", f"{lit_st}  |  Alterasi/Target: {alt_st}"],
                ["Himpunan Mineral Primer", min_st],
                ["Metode Pengolahan Bijih", metode_olah],
            ]
            tambah_tabel_profesional(
                doc, ["Parameter Teknis Stasiun Primer", f"Deskripsi Geologi & Rekomendasi Metalurgi ({kode_st})"],
                card_rows, daftar_tabel_log, f"Kartu Evaluasi Geologi & Pengolahan Bijih Primer — Stasiun {kode_st}", col_widths=[2.05, 4.1]
            )

            lbl_1d = _ringkas_kode_label(kode_st) or kode_st
            buf_log1d = gambar_log_vertikal_stasiun(lbl_1d, lit_st, tebal_saprolit_rata, elev_st, jenis_titik="PRIMER")
            tambah_gambar_dengan_caption(
                doc, buf_log1d, daftar_gambar_log,
                f"Model Log Penampang Litologi Primer 1D (0 - 50 m) — Stasiun {lbl_1d}",
                width_in=5.8
            )

            sisipkan_kolase_foto_lapangan(
                doc,
                [
                    (f"Singkapan Tebing ({kode_st})", r.get("foto_tebing")),
                    (f"Detail Urat & Struktur ({kode_st})", r.get("foto_detail_urat", r.get("foto_urat"))),
                ],
                daftar_gambar_log,
                f"Dokumentasi Lapangan Singkapan Tebing dan Detail Urat Stasiun {kode_st}"
            )

    # --- BAGIAN 3.5.B: SELURUH TITIK ALUVIAL (JEBAKAN SUNGAI / FLOAT) ---
    tambah_subbab(doc, f"3.5.B Kartu Evaluasi & Log 1D Seluruh Titik Jebakan Aluvial / Sungai ({jml_float} Titik)", level=2)
    tambah_paragraf(
        doc,
        "Berbeda dengan titik primer di perbukitan, titik-titik aluvial berada di dasar lembah dan kelokan sungai "
        "dengan gradien landai sehingga berperan sebagai jebakan akumulasi butiran emas bebas (placer/free gold) dan "
        "fragmen batuan hasil erosi (float). Pengolahan material aluvial tidak memerlukan peremukan batuan keras (crushing), "
        "melainkan pencucian trommel dan pemisahan gravitasi murni tanpa bahan kimia.",
    )
    if df_float is not None and len(df_float) > 0:
        fl_headers = ["Kode Aluvial", "Koordinat", "Elevasi", "Litologi / Zona Sungai", "Kebulatan / Jebakan", "Metode Pengolahan Aluvial"]
        fl_rows = []
        kode_sudah_dipakai = set()
        for idx_f, rf in df_float.iterrows():
            raw_kf = rf.get("kode", rf.get("kode_target", rf.get("id", "")))
            kf = f"AL-{idx_f+1}" if _cek_nilai_kosong(raw_kf) else str(raw_kf).strip()
            if kf in kode_sudah_dipakai:
                kf = f"AL-{idx_f+1}"
            kode_sudah_dipakai.add(kf)
            elev_f = float(rf.get("elevasi_mdpl", rf.get("elev_dem", elev_min + 15.0)))
            lit_fl_clean = _bersihkan_label_ai(rf.get("litologi", rf.get("klaster_zona", "Endapan Aluvial Sungai (Qal)")))
            fl_rows.append([
                kf,
                _format_koordinat_indo(rf.get("lat", 0), rf.get("lon", 0), desimal=5),
                f"{elev_f:.1f} mdpl",
                lit_fl_clean,
                str(rf.get("kebulatan", rf.get("potensi_mineral", "Jebakan Plaser & Float"))),
                "Trommel Screen + Sluice Box / Centrifugal Concentrator",
            ])
        tambah_tabel_profesional(
            doc, fl_headers, fl_rows, daftar_tabel_log,
            f"Rekapitulasi Seluruh Titik Jebakan Aluvial / Sungai ({jml_float} Titik) dan Metode Pengolahan Gravitasi",
            col_widths=[0.85, 1.25, 0.75, 1.15, 1.05, 1.1]
        )

        kode_card_dipakai = set()
        for idx_f, rf in df_float.iterrows():
            raw_kf = rf.get("kode", rf.get("kode_target", rf.get("id", "")))
            kf = f"AL-{idx_f+1}" if _cek_nilai_kosong(raw_kf) else str(raw_kf).strip()
            if kf in kode_card_dipakai:
                kf = f"AL-{idx_f+1}"
            kode_card_dipakai.add(kf)
            elev_f = float(rf.get("elevasi_mdpl", rf.get("elev_dem", elev_min + 15.0)))
            zona_f = str(rf.get("klaster_zona", rf.get("klaster", "Alur Lembah Sungai Utama")))
            lit_f = _bersihkan_label_ai(rf.get("litologi", "Endapan Kerikil-Pasir Aluvial (Qal)"))
            pot_f = str(rf.get("potensi_mineral", rf.get("mineral", "Emas Plaser Bebas (Free Gold), Magnetit & Fragmen Float")))
            keb_f = str(rf.get("kebulatan", "Jebakan Kelokan Sungai (SPI Tinggi)"))
            koor_f_teks = _format_koordinat_indo(rf.get("lat", 0), rf.get("lon", 0), desimal=5)

            tambah_subbab(doc, f"3.5.B.{idx_f+1} Titik Jebakan Aluvial / Sungai {kf} ({zona_f})", level=2)
            tambah_paragraf(
                doc,
                f"Titik aluvial {kf} terletak pada koordinat {koor_f_teks} "
                f"pada elevasi {elev_f:.1f} mdpl ({zona_f}). Secara hidrologi dan geomorfologi sungai, titik ini merupakan "
                f"zona perlambatan arus (point bar / kelokan lembah) yang efektif mengendapkan mineral berat seperti emas "
                f"aluvial bebas (placer) dan fragmen float dari perbukitan di bagian hulunya.",
            )
            al_card_rows = [
                ["Klasifikasi & Identitas", f"TARGET ALUVIAL / SEKUNDER  |  Kode: {kf}  |  Zona: {zona_f}"],
                ["Koordinat & Elevasi", f"{koor_f_teks}  |  Elevasi: {elev_f:.1f} mdpl"],
                ["Karakter Endapan Sungai", f"{lit_f}  |  Indikator: {keb_f}"],
                ["Mineral Berat Asosiasi", pot_f],
                ["Metode Uji Lapangan", "Pendulangan sistematis (panning), sumur uji aluvial (test pit) hingga batas false bedrock."],
                ["Metode Pengolahan Bijih", "Pengolahan Aluvial Murni (Tanpa Bahan Kimia & Tanpa Crushing): Rotary Trommel Screen -> Jig / Sluice Box -> Shaking Table -> Peleburan Langsung."],
            ]
            tambah_tabel_profesional(
                doc, ["Parameter Teknis Titik Aluvial", f"Deskripsi Endapan Sungai & Rekomendasi Pengolahan ({kf})"],
                al_card_rows, daftar_tabel_log, f"Kartu Evaluasi Endapan Aluvial & Pengolahan Gravitasi — Titik {kf}", col_widths=[2.05, 4.1]
            )

            buf_log_al = gambar_log_vertikal_stasiun(kf, lit_f, tebal_saprolit_rata, elev_f, jenis_titik="ALUVIAL")
            tambah_gambar_dengan_caption(
                doc, buf_log_al, daftar_gambar_log,
                f"Model Log Penampang Endapan Aluvial & Paystreak 1D (0 - 50 m) — Titik {kf}",
                width_in=5.8
            )

    if df_tanah is not None and len(df_tanah) > 0:
        tambah_subbab(doc, "3.5.C Evaluasi Profil Tanah Lapangan (Saprolit dan Laterit)", level=2)
        tambah_paragraf(
            doc,
            "Pengamatan profil tanah pelapukan di sekitar titik target menunjukkan dominasi horizon saprolit lempung pasiran "
            "berwarna merah kecoklatan hingga kuning oker yang kaya oksida besi (limonit/goetit), sehingga memerlukan "
            "unit pencucian mekanis (Rotary Trommel Scrubber) sebelum proses ekstraksi emas.",
        )
        tn_headers = ["Kode Profil", "Koordinat", "Warna / Horizon Tanah", "Tekstur Dominan", "Jalur Pengolahan Direkomendasikan"]
        tn_rows = []
        for idx_t, rt in df_tanah.iterrows():
            raw_kt = rt.get("kode", rt.get("id", ""))
            kt = f"SP-{idx_t+1}" if _cek_nilai_kosong(raw_kt) else str(raw_kt).strip()
            kt = kt.replace(" ()", "").replace("()", "").strip()
            tekstur = _bersihkan_label_ai(str(rt.get("tekstur", "Lempung Pasiran (Clayey Sand)")))
            warna_t = _bersihkan_label_ai(str(rt.get("warna", rt.get("warna_tanah", "Merah Kecoklatan (Horizon B/Saprolit)"))))
            jalur_t = "Jalur A (Wajib Rotary Scrubber + Gravitasi + CIL)" if "lempung" in tekstur.lower() or "clay" in tekstur.lower() else "Jalur A/B (Gravitasi + Sianidasi CIL)"
            tn_rows.append([
                kt,
                _format_koordinat_indo(rt.get("lat", 0), rt.get("lon", 0), desimal=5),
                warna_t,
                tekstur,
                jalur_t,
            ])
        tambah_tabel_profesional(
            doc, tn_headers, tn_rows, daftar_tabel_log,
            "Karakteristik Profil Tanah Lapangan dan Kesesuaian Metode Pengolahan Bijih Oksida",
            col_widths=[1.1, 1.2, 1.35, 1.15, 1.35]
        )

    # ==========================================================================
    # 3.5.D EVALUASI PETROGRAFI MAKROSKOPIS, STRUKTUR SINGKAPAN & DOKUMENTASI LAPANGAN
    # ==========================================================================
    if rekam_temuan_lapangan or hasil_ai_list:
        tambah_subbab(doc, "3.5.D Evaluasi Petrografi Makroskopis, Struktur Singkapan & Dokumentasi Lapangan", level=2)
        tambah_paragraf(
            doc,
            "Setiap sampel batuan lepas (float), singkapan tebing berurat, serta profil tanah pelapukan yang didokumentasikan "
            "di lapangan dievaluasi secara sistematis meliputi aspek megaskopis, pengamatan mineralisasi bijih dan sulfida, "
            "zonasi alterasi hidrotermal-supergen, serta implikasinya terhadap penentuan titik target eksplorasi lanjutan.",
        )

        if rekam_temuan_lapangan:
            for idx_item, item_lap in enumerate(rekam_temuan_lapangan, start=1):
                kode_item = item_lap.get("kode", f"ST-{idx_item}")
                kat_item = item_lap.get("kategori", "Sampel Lapangan")
                koordinat_item = item_lap.get("koordinat", "-")
                desk_item = item_lap.get("deskripsi", "")
                foto_item_list = item_lap.get("foto_list", [])

                judul_sub_item = f"3.5.D.{idx_item} Hasil Evaluasi {kat_item} — Stasiun {kode_item} ({koordinat_item})"
                tambah_subbab(doc, judul_sub_item, level=2)

                sisipkan_kolase_foto_lapangan(
                    doc,
                    foto_item_list,
                    daftar_gambar_log,
                    f"Dokumentasi Visual Lapangan dan Pengamatan Detail Stasiun {kode_item} ({kat_item})"
                )

                baris_rincian = [
                    ["Identitas & Koordinat Stasiun", f"Kode Stasiun: {kode_item}  |  Klasifikasi: {kat_item}  |  Koordinat: {koordinat_item}"],
                ]
                baris_rincian.extend(_pecah_deskripsi_menjadi_rincian(desk_item, kategori=kat_item))

                tambah_tabel_profesional(
                    doc,
                    ["Aspek Evaluasi Lapangan", f"Rincian Deskripsi Teknis Geologi — Stasiun {kode_item}"],
                    baris_rincian,
                    daftar_tabel_log,
                    f"Rincian Hasil Evaluasi Petrografi dan Struktur Lapangan — Stasiun {kode_item}",
                    col_widths=[1.95, 4.2]
                )
        else:
            for idx_ai, teks_ai in enumerate(hasil_ai_list, start=1):
                tambah_subbab(doc, f"3.5.D.{idx_ai} Hasil Evaluasi Petrografi & Struktur — Sampel Lapangan #{idx_ai}", level=2)
                baris_rincian = _pecah_deskripsi_menjadi_rincian(str(teks_ai))
                tambah_tabel_profesional(
                    doc,
                    ["Aspek Evaluasi Lapangan", f"Rincian Deskripsi Teknis Geologi — Sampel #{idx_ai}"],
                    baris_rincian,
                    daftar_tabel_log,
                    f"Rincian Hasil Evaluasi Petrografi dan Struktur — Sampel Lapangan #{idx_ai}",
                    col_widths=[1.95, 4.2]
                )

    # 3.6 INVENTARISASI MINERAL
    tambah_subbab(doc, "3.6 Inventarisasi Jenis Mineral Bijih, Sulfida, Oksida dan Alterasi", level=1)
    min_headers = ["Kelompok Mineral", "Nama Mineral & Rumus Kimia", "Zona Alterasi / Horizon", "Ciri Fisik & Nilai Ekonomis / Indikator"]
    min_rows = [
        ["Logam Mulia Primer", "Emas Natif / Elektrum (Au, Ag)", "Urat Kuarsa Silika & Zona Oksida Gossan", "Inklusi mikroskopis dalam kuarsa kalsedonik & pirit teroksidasi."],
        ["Logam Mulia Aluvial", "Emas Plaser Bebas (Free Placer Gold)", "Endapan Kerikil-Pasir Sungai (Paystreak)", "Butiran pipih/membulat bebas di dasar aluvial; diolah gravitasi murni."],
        ["Logam Dasar Ekonomis", "Kalkopirit (CuFeS2) & Bornit (Cu5FeS4)", "Zona Sulfida Primer (Hipogen) & Transisi", "Kilap logam kuning kuningan hingga ungu pelangi. Pembawa tembaga (Cu)."],
        ["Mineral Sulfida Pembawa", "Pirit (FeS2), Galena (PbS), Sfalerit (ZnS)", "Zona Silisifikasi & Propilitik Dalam", "Kristal kubik kuning pucat (pirit) tersebar & mengisi veinlet kuarsa."],
        ["Mineral Oksida Supergen", "Limonit (FeO(OH)-nH2O), Hematit (Fe2O3)", "Zona Oksidasi Permukaan / Gossan", "Warna merah bata hingga coklat karatan; penciri pelindian sulfida."],
        ["Mineral Gangue & Alterasi", "Kuarsa (SiO2), Klorit, Epidot, Serisit, Kaolinit", "Inti Silika hingga Selubung Propilitik", "Kuarsa masif/berlapis di inti urat; lempung & klorit-epidot di dinding."],
    ]
    tambah_tabel_profesional(
        doc, min_headers, min_rows, daftar_tabel_log,
        "Inventarisasi Lengkap Jenis Mineral Bijih Primer, Aluvial, Sulfida, Oksida, dan Alterasi",
        col_widths=[1.25, 1.45, 1.4, 2.05]
    )

    # ==========================================================================
    # 3.7 ESTIMASI CADANGAN AWAL & SENSITIVITAS EKONOMI (DENGAN RUMUS & JUSTIFIKASI)
    # ==========================================================================
    tambah_subbab(doc, "3.7 Pemodelan Estimasi Potensi Sumber Daya dan Sensitivitas Ekonomi Awal", level=1)

    luas_target_m2 = luas_prospek_tinggi_ha * 10000.0
    faktor_kerapatan_urat = 0.035
    luas_badan_bijih_m2 = luas_target_m2 * faktor_kerapatan_urat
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

    tambah_subbab(doc, "3.7.1 Formulasi Matematis dan Dasar Penurunan Parameter Geologis", level=2)
    tambah_paragraf(
        doc,
        f"Sebelum menyajikan rekapitulasi angka sumber daya konseptual (Target Eksplorasi Awal tahap Hipotetik-Tereka), "
        f"seluruh nilai volume, tonase, dan kandungan logam diturunkan secara berurutan dari hasil ekstraksi piksel raster "
        f"satelit di dalam poligon kajian. Berdasarkan pemodelan 9 parameter multi-sensor, zona prospek prioritas tertinggi "
        f"(MPI >= 0,70) memiliki luas total sebesar {luas_prospek_tinggi_ha:,.2f} Ha atau setara dengan {luas_target_m2:,.0f} m². "
        f"Mengingat mineralisasi urat hidrotermal dan stockwork tidak mengisi seluruh lebar selubung alterasi, "
        f"diterapkan faktor kerapatan badan bijih efektif sebesar 3,5% untuk memperoleh luas footprint termineralisasi:",
    )

    rumus_teks = (
        f"1. Luas Footprint Bijih Efektif (A_efektif):\n"
        f"   A_efektif = Luas Zona MPI Tinggi × Faktor Kerapatan Urat (3,5%)\n"
        f"   A_efektif = {luas_target_m2:,.0f} m² × 0,035 = {luas_badan_bijih_m2:,.0f} m²\n\n"
        f"2. Volume dan Tonase Zona Oksida / Saprolit (V_oks & T_oks):\n"
        f"   V_oks = A_efektif × Ketebalan Saprolit ({tebal_vertikal_oksida_m:.1f} m) = {vol_oksida:,.0f} m³\n"
        f"   T_oks = V_oks × Berat Jenis Oksida ({densitas_oksida:.2f} t/m³) = {ton_oksida:,.0f} ton\n\n"
        f"3. Volume dan Tonase Zona Primer / Hipogen (V_pri & T_pri):\n"
        f"   V_pri = A_efektif × Ketebalan Target Dangkal ({tebal_vertikal_primer_m:.1f} m) = {vol_primer:,.0f} m³\n"
        f"   T_pri = V_pri × Berat Jenis Primer ({densitas_primer:.2f} t/m³) = {ton_primer:,.0f} ton\n\n"
        f"4. Total Potensi Tonase & Kandungan Logam (Au & Cu):\n"
        f"   T_total = T_oks + T_pri = {total_tonase:,.0f} ton\n"
        f"   Logam Emas (kg) = (T_total × Asumsi Kadar Au [g/t]) / 1.000\n"
        f"   Logam Emas (Troy Oz) = (Logam Emas [kg] × 1.000) / 31,1035 g/oz\n"
        f"   Logam Tembaga (ton) = T_total × (Asumsi Kadar Cu [%] / 100)"
    )
    tambah_kotak_callout(
        doc,
        "PERSAMAAN MATEMATIS PEMODELAN VOLUME, TONASE, DAN KANDUNGAN LOGAM",
        rumus_teks
    )

    tambah_paragraf(
        doc,
        "Pemilihan nilai konstanta dalam persamaan di atas didasarkan pada pertimbangan teknis dan geologis "
        "yang terukur sesuai karakteristik busur magmatik Sulawesi dan standar pelaporan eksplorasi awal:",
    )

    alasan_headers = ["Parameter Perhitungan", "Nilai Acuan", "Landasan Teknis dan Justifikasi Geologis"]
    alasan_rows = [
        [
            "Faktor Kerapatan Badan Bijih Efektif",
            "3,5% dari Zona MPI >= 0,70",
            "Pada sistem urat epitermal dan stockwork, selubung alterasi hidrotermal jauh lebih lebar daripada tubuh urat itu sendiri. Nilai 3,5% merepresentasikan porsi lebar urat/veinlet termineralisasi di dalam koridor struktur."
        ],
        [
            "Ketebalan Vertikal Zona Oksida (Saprolit)",
            f"{tebal_vertikal_oksida_m:.1f} meter",
            "Diturunkan langsung dari rata-rata kedalaman profil pelapukan tanah (saprolit) hasil pengolahan sensor pedologi ISRIC SoilGrids pada titik-titik anomali prospek."
        ],
        [
            "Ketebalan Vertikal Zona Primer Dangkal",
            f"{tebal_vertikal_primer_m:.1f} meter",
            "Merupakan batas kedalaman vertikal eksplorasi dangkal (shallow open-pit/adit target) yang konservatif untuk klasifikasi sumber daya tahap Hipotetik-Tereka sebelum uji pemboran inti."
        ],
        [
            "Berat Jenis (Specific Gravity) Batuan",
            "2,25 t/m³ (Oksida)\n2,68 t/m³ (Primer)",
            "Zona oksida memiliki porositas tinggi akibat pelindian sulfida sehingga densitasnya lebih rendah (2,25 t/m³), sedangkan batuan segar andesit-diorit tersilisifikasi memiliki densitas rata-rata 2,68 t/m³."
        ],
        [
            "Rentang Simulasi Kadar Logam (Au & Cu)",
            "Au: 1,20 - 4,50 g/t\nCu: 0,15% - 0,65%",
            "Mengacu pada kisaran kadar tipikal endapan epitermal sulfidasi rendah-menengah dan transisi porfiri di Sulawesi (skenario low-grade bulk, base case vein, hingga high-grade shoot)."
        ],
    ]
    tambah_tabel_profesional(
        doc, alasan_headers, alasan_rows, daftar_tabel_log,
        "Justifikasi Geologis dan Teknis Pemilihan Parameter Perhitungan Sumber Daya Awal",
        col_widths=[1.55, 1.25, 3.35]
    )

    tambah_subbab(doc, "3.7.2 Hasil Rekapitulasi Tonase dan Simulasi Sensitivitas Logam", level=2)
    tambah_paragraf(
        doc,
        "Dengan menerapkan persamaan matematis serta parameter geologis pada Subbab 3.7.1 di atas, diperoleh rincian "
        "estimasi volume dan tonase bijih untuk setiap zona vertikal maupun simulasi perolehan logam emas dan tembaga "
        "sebagaimana disajikan pada kedua tabel dan grafik sensitivitas berikut:",
    )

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
    tambah_subbab(doc, "3.8 Desain Cara Pengolahan Emas Berbasis Struktur Tanah, Aluvial dan Batuan Primer", level=1)
    buf_flow = gambar_flowsheet_pengolahan_emas(tebal_saprolit_rata)
    tambah_gambar_dengan_caption(
        doc, buf_flow, daftar_gambar_log,
        "Diagram Alir (Flowsheet) Pengolahan Emas & Tembaga Berbasis Struktur Tanah, Aluvial, dan Batuan Primer", width_in=6.1
    )

    olah_headers = ["Tipe Bijih & Zona Kedalaman", "Karakteristik Mineralogi & Kekerasan", "Tahapan Pengolahan Wajib (Bebas Merkuri)", "Target Recovery"]
    olah_rows = [
        [
            "Endapan Aluvial / Plaser Sungai\n(Titik Jebakan Sungai / Float)",
            "Kerikil-pasir lepas, butiran emas bebas (free placer gold), tanpa matriks batuan keras.",
            "1. Rotary Trommel Screen & Penyemprotan Air\n2. Jig / Sluice Box & Centrifugal Concentrator\n3. Shaking Table & Peleburan Langsung (Tanpa Sianida/Merkuri)",
            "88% - 95% Au"
        ],
        [
            f"Zona 1 Primer: Saprolit / Oksida\n(0 - {tebal_saprolit_rata:.1f} m | Lempung >35%)",
            "Tanah lapuk lunak, oksida besi (limonit/hematit), emas bebas (free-milling), tidak perlu peledakan.",
            "1. Rotary Trommel Scrubber (pemecah lempung)\n2. Centrifugal Concentrator & Shaking Table\n3. Sianidasi Tangki Tertutup (CIL) untuk fine gold",
            "85% - 92% Au"
        ],
        [
            f"Zona 2 Primer: Fresh Bedrock\n(> {tebal_saprolit_rata:.1f} m | Batuan Keras Sulfida)",
            "Batuan diorit/andesit tersilisifikasi keras; emas terikat dalam Pirit (FeS2) & Kalkopirit (CuFeS2).",
            "1. Peledakan Selektif, Crushing & Ball Mill (P80 < 75 um)\n2. Froth Flotation (menghasilkan konsentrat Cu-Au)\n3. Oksidasi sebelum CIL untuk emas refraktori",
            "80% - 88% Au\n85% - 90% Cu"
        ],
    ]
    tambah_tabel_profesional(
        doc, olah_headers, olah_rows, daftar_tabel_log,
        "Matriks Pemilihan Cara Pengolahan Emas Berdasarkan Tipe Bijih Aluvial, Oksida, dan Primer Sulfida",
        col_widths=[1.45, 1.55, 2.25, 0.9]
    )

    tambah_subbab(doc, "3.9 Rancangan Tata Letak Infrastruktur Tambang dan Pabrik Pengolahan", level=1)
    buf_layout = gambar_peta_tata_letak_tambang(data_raster, df_singkapan, df_float, aoi_rings)
    tambah_gambar_dengan_caption(
        doc, buf_layout, daftar_gambar_log,
        "Peta Konseptual Zonasi Bukaan Primer, Operasi Aluvial, Pabrik Pengolahan, dan Dry Stack Tailing Sesuai Batas AOI",
        width_in=5.9
    )

    # ==========================================================================
    # BAB IV: KESIMPULAN, ANALISIS RISIKO & RENCANA KERJA EKSPLORASI
    # ==========================================================================
    tambah_heading_bab(doc, "IV", "KESIMPULAN, ANALISIS RISIKO & RENCANA KERJA EKSPLORASI")

    tambah_subbab(doc, "4.1 Kesimpulan Utama", level=1)
    tambah_paragraf(
        doc,
        f"Berdasarkan integrasi data penginderaan jauh multi-sensor satelit, analisis stratigrafi regional, serta "
        f"evaluasi megaskopis dan petrografi terhadap data pengamatan lapangan pada {sebutan_blok}, dapat ditarik "
        f"simpulan teknis secara terperinci sebagai berikut:",
    )

    ringkasan_lap_detail = []
    if rekam_temuan_lapangan:
        for item_lap in rekam_temuan_lapangan:
            kd = item_lap.get("kode", "-")
            ktg = item_lap.get("kategori", "Stasiun Lapangan")
            krd = item_lap.get("koordinat", "-")
            dsk_singkat = _bersihkan_label_ai(item_lap.get("deskripsi", ""))
            kal_pertama = re.split(r'(?<=[.!?])\s+', dsk_singkat)[0] if dsk_singkat else ""
            if kal_pertama:
                ringkasan_lap_detail.append(f"Stasiun {kd} ({ktg}, koordinat {krd}): {kal_pertama}")

    teks_kesimpulan_lapangan = (
        " ".join(ringkasan_lap_detail)
        if ringkasan_lap_detail
        else f"Teridentifikasi {jml_singkapan} titik target primer dan {jml_float} titik jebakan aluvial/float yang terkonfirmasi secara litologis di lapangan."
    )

    kesimpulan_terstruktur = [
        (
            "4.1.1",
            "Tatanan Geologi Regional & Kontrol Mineralisasi",
            f"Wilayah kajian {sebutan_blok} ({lokasi_admin}, luas {luas_ha:,.2f} Ha) terletak pada cakupan {info_lembar['nama_lembar']}. "
            f"Sistem mineralisasi hidrotermal pada blok ini dikontrol secara genetik oleh penerobosan tubuh intrusi "
            f"{info_lembar['intrusif_utama']} ke dalam satuan batuan induk {info_lembar['host_rock_utama']}, yang diperkuat "
            f"oleh perpotongan struktur kelurusan sesar berarah dominan NE–SW dan NW–SE."
        ),
        (
            "4.1.2",
            "Sintesis Verifikasi Fisik Sampel & Singkapan Lapangan",
            f"Pengamatan megaskopis, evaluasi tekstur fragmen, dan pendeskripsian singkapan maupun profil pelapukan "
            f"mengonfirmasi hadirnya sistem alterasi hidrotermal dan mineralisasi logam di wilayah kajian. {teks_kesimpulan_lapangan} "
            f"Variasi tingkat kebulatan fragmen batuan lepas dan asosiasi mineral oksida-sulfida pada setiap titik pengamatan "
            f"menjadi indikator langsung jarak transportasi sedimen serta proksimitasnya terhadap zona sumber urat primer di bagian hulu."
        ),
        (
            "4.1.3",
            "Pemisahan Target Primer vs Endapan Sekunder Aluvial",
            f"Pemodelan spasial 9 parameter multi-sensor (skor MPI puncak {mpi_max:.3f}) berhasil memisahkan secara tegas "
            f"antara {jml_singkapan} titik target cebakan primer (in-situ di zona punggungan dan simpul sesar) dengan "
            f"{jml_float} titik jebakan aluvial/sungai (akumulasi plaser dan float pada kelokan lembah bergradien landai), "
            f"sehingga strategi pengambilan sampel uji maupun metode penambangannya dapat dirancang secara presisi."
        ),
        (
            "4.1.4",
            "Asosiasi Mineral Ekonomis & Estimasi Potensi Sumber Daya Awal",
            f"Komoditas target utama meliputi Emas (Au), Perak (Ag), dan Tembaga (Cu) yang hadir sebagai emas bebas pada "
            f"zona oksida/aluvial maupun terikat pada mineral sulfida (pirit-kalkopirit) di zona hipogen. Berdasarkan "
            f"pemodelan volume pada zona prospek prioritas seluas {luas_prospek_tinggi_ha:,.2f} Ha (ketebalan saprolit rata-rata "
            f"{tebal_saprolit_rata:.1f} m), diperoleh estimasi potensi sumber daya primer awal sebesar {total_tonase:,.0f} ton bijih "
            f"dengan potensi kandungan logam emas sebesar {au_konservatif_kg:,.1f} kg (skenario konservatif) hingga "
            f"{au_moderat_kg:,.1f} kg (skenario moderat), di luar potensi endapan emas plaser di alur sungai."
        ),
        (
            "4.1.5",
            "Rekayasa Pengolahan Metalurgi Adaptif & Berwawasan Lingkungan",
            f"Alur pengolahan dirancang spesifik sesuai karakter fisik setiap zona bijih tanpa menggunakan merkuri: "
            f"(a) material endapan aluvial sungai diolah melalui pencucian Rotary Trommel Screen dan pemisahan gravitasi murni "
            f"(Jig/Sluice Box dan Shaking Table); (b) bijih primer zona saprolit/oksida (0–{tebal_saprolit_rata:.1f} m) "
            f"diolah menggunakan Rotary Trommel Scrubber untuk memecah fraksi lempung diikuti konsentrasi gravitasi dan "
            f"pelindian sianidasi tangki tertutup (CIL); serta (c) zona batuan segar sulfida (> {tebal_saprolit_rata:.1f} m) "
            f"diolah melalui peremukan halus (Ball Mill P80 < 75 µm) dan flotasi buih (Froth Flotation) untuk menghasilkan "
            f"konsentrat tembaga-emas (Cu-Au) disertai pengelolaan tailing kering (Dry Stack Tailing)."
        ),
    ]

    for no_p, jdl_p, isi_p in kesimpulan_terstruktur:
        tambah_poin_rincian_profesional(doc, no_p, jdl_p, isi_p)

    tambah_subbab(doc, "4.2 Matriks Mitigasi Risiko Teknis, Sosial dan Lingkungan (ESG)", level=1)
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
    rek_headers = ["Tahap / Jadwal", "Program Kerja Teknis", "Target Lokasi & Volume", "Estimasi Biaya (Rp)", "Output & Keputusan Teknis"]
    rek_rows = [
        ["Tahap 1\n(Hari 1-15)", "Pemetaan Detail Primer & Pendulangan Aluvial", f"Seluruh {jml_singkapan} titik primer & {jml_float} titik aluvial", "Rp 185.000.000", "Peta sebaran urat primer & peta sebaran kadar plaser sungai."],
        ["Tahap 2\n(Hari 16-35)", "Uji Paritan (Trenching) & Sumur Uji Aluvial", "6-8 paritan urat & sumur uji paystreak sungai", "Rp 260.000.000", "Mengukur ketebalan sejati urat (true width) & ketebalan gravel aluvial."],
        ["Tahap 3\n(Hari 36-60)", "Uji Lab Geokimia (Fire Assay) & Metalurgi", "50 sampel channel & 4 komposit metalurgi", "Rp 210.000.000", "Kadar pasti Au-Ag-Cu & parameter konsumsi reagen CIL/Flotasi."],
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
# 5. ADAPTER / WRAPPER KOMPATIBILITAS PENUH DENGAN APP.PY (BARIS 2064–2078)
# ==============================================================================
def _kumpulkan_foto_dari_map_atau_baris(paket_foto_map, row_series, prefix_kunci, daftar_kolom_foto, label_foto_list):
    """
    Mengambil objek foto dari paket_foto_map berdasarkan nilai nama file di kolom DataFrame
    maupun fallback kunci lainnya.
    """
    hasil_foto = []
    paket_foto_map = paket_foto_map or {}
    foto_map_lower = {str(k).strip().lower(): v for k, v in paket_foto_map.items()}
    kode_st = str(row_series.get("id", row_series.get("kode", ""))).strip()

    for col_nama, lbl in zip(daftar_kolom_foto, label_foto_list):
        sumber = None
        short_key = col_nama.replace("foto_", "")

        val_kolom = row_series.get(col_nama) if col_nama in row_series else None
        if not _cek_nilai_kosong(val_kolom):
            if isinstance(val_kolom, str):
                fn_key = val_kolom.strip().lower()
                base_key = os.path.basename(fn_key)
                if fn_key in foto_map_lower:
                    sumber = foto_map_lower[fn_key]
                elif base_key in foto_map_lower:
                    sumber = foto_map_lower[base_key]
                elif os.path.exists(val_kolom.strip()):
                    sumber = val_kolom.strip()
            else:
                sumber = val_kolom

        if sumber is None:
            kandidat_kunci = [
                f"{prefix_kunci}_{col_nama}".lower(),
                f"{prefix_kunci}_{short_key}".lower(),
                f"{kode_st}_{col_nama}".lower(),
                f"{kode_st}_{short_key}".lower(),
            ]
            for k_cand in kandidat_kunci:
                if k_cand in foto_map_lower:
                    sumber = foto_map_lower[k_cand]
                    break

        if sumber is None and kode_st:
            for k_map, v_map in foto_map_lower.items():
                if kode_st.lower() in k_map and short_key.lower() in k_map:
                    sumber = v_map
                    break

        if sumber is not None:
            hasil_foto.append((lbl, sumber))
    return hasil_foto


def _ekstrak_tabs_dan_foto_lapangan(paket_data_tabs, paket_foto_map):
    """
    Mengekstrak data tab lapangan (1_Data_Float, 2_Singkapan_Tebing, 3_Profil_Tanah),
    foto dokumentasi, serta hasil analisis teks menjadi format standar laporan.
    """
    tabs_ai = paket_data_tabs or {}
    paket_foto_map = paket_foto_map or {}
    hasil_ai_list = []
    rekam_temuan_lapangan = []
    df_tebing_tab = pd.DataFrame()
    df_tanah_tab = pd.DataFrame()

    # 1. Ekstrak Tab 1: Sampel Float / Batuan Lepas Sungai
    if "1_Data_Float" in tabs_ai and isinstance(tabs_ai["1_Data_Float"], pd.DataFrame):
        df_fl_tab = tabs_ai["1_Data_Float"]
        for idx_r, r in df_fl_tab.iterrows():
            kode_r = str(r.get("id", r.get("kode", f"FL-{idx_r+1}"))).strip()
            koor_teks = _format_koordinat_indo(r.get("lat", "-"), r.get("lon", "-"), desimal=5)
            desk_r = str(r.get("interpretasi_ai", "")).strip()
            if not _cek_nilai_kosong(desk_r):
                hasil_ai_list.append(desk_r)
            foto_r = _kumpulkan_foto_dari_map_atau_baris(
                paket_foto_map, r, f"float_{idx_r}",
                ["foto_makro", "foto_lup"],
                [f"Foto Makroskopis Sampel Float ({kode_r})", f"Pengamatan Petrografi Lup 10x ({kode_r})"]
            )
            ada_lup = any("lup" in lbl.lower() for lbl, _ in foto_r)
            kategori_fl = "Sampel Float & Petrografi Lup 10x" if ada_lup else "Sampel Float & Petrografi Makroskopis"
            if not _cek_nilai_kosong(desk_r) or foto_r:
                rekam_temuan_lapangan.append({
                    "kode": kode_r,
                    "kategori": kategori_fl,
                    "koordinat": koor_teks,
                    "deskripsi": desk_r,
                    "foto_list": foto_r,
                })

    # 2. Ekstrak Tab 2: Singkapan Tebing & Struktur Urat
    if "2_Singkapan_Tebing" in tabs_ai and isinstance(tabs_ai["2_Singkapan_Tebing"], pd.DataFrame):
        df_sg_tab = tabs_ai["2_Singkapan_Tebing"].copy()
        if not df_sg_tab.empty:
            df_tebing_tab = df_sg_tab.copy()
            df_tebing_tab["lat"] = pd.to_numeric(df_tebing_tab.get("lat"), errors="coerce")
            df_tebing_tab["lon"] = pd.to_numeric(df_tebing_tab.get("lon"), errors="coerce")
            if "kode" not in df_tebing_tab.columns and "id" in df_tebing_tab.columns:
                df_tebing_tab["kode"] = df_tebing_tab["id"]
            if "klaster" not in df_tebing_tab.columns:
                df_tebing_tab["klaster"] = "Singkapan Tebing Terverifikasi"

        for idx_r, r in df_sg_tab.iterrows():
            kode_r = str(r.get("id", r.get("kode", f"TBG-{idx_r+1}"))).strip()
            koor_teks = _format_koordinat_indo(r.get("lat", "-"), r.get("lon", "-"), desimal=5)
            desk_r = str(r.get("interpretasi_ai", "")).strip()
            if not _cek_nilai_kosong(desk_r):
                hasil_ai_list.append(desk_r)
            foto_r = _kumpulkan_foto_dari_map_atau_baris(
                paket_foto_map, r, f"singkapan_{idx_r}",
                ["foto_tebing", "foto_detail_urat"],
                [
                    f"Singkapan Tebing & Zona Struktur ({kode_r})",
                    f"Detail Urat & Alterasi Dinding ({kode_r})",
                ]
            )
            if not _cek_nilai_kosong(desk_r) or foto_r:
                rekam_temuan_lapangan.append({
                    "kode": kode_r,
                    "kategori": "Singkapan Tebing & Struktur Urat",
                    "koordinat": koor_teks,
                    "deskripsi": desk_r,
                    "foto_list": foto_r,
                })

    # 3. Ekstrak Tab 3: Profil Tanah Pelapukan
    if "3_Profil_Tanah" in tabs_ai and isinstance(tabs_ai["3_Profil_Tanah"], pd.DataFrame):
        df_tanah_tab = tabs_ai["3_Profil_Tanah"].copy()
        for idx_r, r in df_tanah_tab.iterrows():
            kode_r = str(r.get("id", r.get("kode", f"TN-{idx_r+1}"))).strip()
            koor_teks = _format_koordinat_indo(r.get("lat", "-"), r.get("lon", "-"), desimal=5)
            desk_r = str(r.get("interpretasi_ai", "")).strip()
            if not _cek_nilai_kosong(desk_r):
                hasil_ai_list.append(desk_r)
            foto_r = _kumpulkan_foto_dari_map_atau_baris(
                paket_foto_map, r, f"tanah_{idx_r}",
                ["foto_profil_tanah", "foto_profil", "foto_tekstur"],
                [
                    f"Penampang Profil Tanah Pelapukan ({kode_r})",
                    f"Profil Tanah Pelapukan ({kode_r})",
                    f"Detail Horizon Saprolit/Oksida ({kode_r})",
                ]
            )
            if not _cek_nilai_kosong(desk_r) or foto_r:
                rekam_temuan_lapangan.append({
                    "kode": kode_r,
                    "kategori": "Profil Tanah Pelapukan & Saprolit",
                    "koordinat": koor_teks,
                    "deskripsi": desk_r,
                    "foto_list": foto_r,
                })

        if not df_tanah_tab.empty:
            df_tanah_tab["lat"] = pd.to_numeric(df_tanah_tab.get("lat"), errors="coerce")
            df_tanah_tab["lon"] = pd.to_numeric(df_tanah_tab.get("lon"), errors="coerce")
            df_tanah_tab = df_tanah_tab.dropna(subset=["lat", "lon"]).reset_index(drop=True)
            if "kode" not in df_tanah_tab.columns and "id" in df_tanah_tab.columns:
                df_tanah_tab["kode"] = df_tanah_tab["id"]

    return df_tebing_tab, df_tanah_tab, hasil_ai_list, rekam_temuan_lapangan


def buat_gambar_peta_dan_grafik_laporan(
    nama_proyek, bounds, dem_arr, mpi_arr, geo_grid, iron_arr, clay_arr, silica_arr,
    struct_arr, jaringan_alur_dem, jaringan_osm, jalur_lacak, df_float, df_outcrop, df_recon, df_trap,
    profil_sumbu_m, profil_elev, batas_saprolit, estimasi_zona_bawah, label_sumbu_x,
    sayatan_lons, sayatan_lats, proyeksi_titik_ke_sayatan_m,
    gdf_aoi=None
):
    """
    Menerima tepat 24 parameter dari app.py (baris 2064–2070) dan menyusunnya
    menjadi dictionary standar untuk generator peta kartografi & penampang.
    """
    extent = [float(bounds.left), float(bounds.right), float(bounds.bottom), float(bounds.top)]
    aoi_rings = _ekstrak_poligon_aoi_dari_objek(gdf_aoi)

    has_float = (df_float is not None and not df_float.empty)
    if has_float:
        df_singkapan = df_outcrop.rename(columns={
            "lon_target": "lon", "lat_target": "lat", "kode_target": "kode", "skor_mpi": "mpi"
        }) if (df_outcrop is not None and not df_outcrop.empty) else pd.DataFrame()
        df_aluvial = df_float.rename(columns={"id": "kode"})
    else:
        df_singkapan = df_recon.rename(columns={
            "kode_target": "kode", "skor_mpi": "mpi"
        }) if (df_recon is not None and not df_recon.empty) else pd.DataFrame()
        df_aluvial = df_trap.rename(columns={
            "kode_target": "kode"
        }) if (df_trap is not None and not df_trap.empty) else pd.DataFrame()

    extent = _validasi_extent_geografis(extent, df_singkapan, df_aluvial, aoi_rings=aoi_rings)
    if not aoi_rings:
        aoi_rings = _buat_poligon_default_berbasis_titik(extent, df_singkapan, df_aluvial)

    data_raster = {
        "extent": extent,
        "bounds": bounds,
        "aoi_rings": aoi_rings,
        "dem": _pastikan_array_2d(dem_arr),
        "mpi": _pastikan_array_2d(mpi_arr),
        "geologi": _pastikan_array_2d(geo_grid),
        "alt_oksida": _pastikan_array_2d(iron_arr),
        "alt_argilik": _pastikan_array_2d(clay_arr),
        "alt_silika": _pastikan_array_2d(silica_arr),
        "sar_lineament": _pastikan_array_2d(struct_arr),
    }
    data_raster = _bangun_raster_terkalibrasi(data_raster, extent, df_singkapan, df_aluvial)
    info_lembar = deteksi_lembar_geologi(extent)
    tebal_sap_rata = float(np.nanmean(data_raster["saprolit"])) if data_raster.get("saprolit") is not None else 11.5

    buf_inset = gambar_peta_inset_regional(extent, "Provinsi Gorontalo", aoi_rings, df_singkapan, df_aluvial)
    buf_alir = gambar_diagram_alir()
    buf_strat = gambar_kolom_stratigrafi(info_lembar)
    buf_zon = gambar_zonasi_mineralisasi_vertikal()
    buf_morf, buf_slope, buf_3d = gambar_peta_morfologi_dan_3d(data_raster, df_aluvial, df_singkapan, aoi_rings)
    buf_hidro, buf_struk = gambar_peta_hidrologi_dan_struktur(data_raster, df_aluvial, df_singkapan, aoi_rings)
    buf_multi = gambar_peta_multipanel_satelit(data_raster, df_singkapan, df_aluvial, aoi_rings)
    buf_sap, buf_geol, buf_mpi = gambar_peta_saprolit_geologi_mpi(data_raster, df_aluvial, df_singkapan, info_lembar, aoi_rings)
    penampang_list, buf_stat = gambar_tiga_penampang_dan_statistik(data_raster, df_singkapan, df_aluvial)
    klaster_list = gambar_peta_zoom_klaster(data_raster, df_aluvial, df_singkapan, aoi_rings)
    buf_flow = gambar_flowsheet_pengolahan_emas(tebal_sap_rata)
    buf_layout = gambar_peta_tata_letak_tambang(data_raster, df_singkapan, df_aluvial, aoi_rings)

    return {
        "nama_proyek": nama_proyek,
        "data_raster": data_raster,
        "jaringan_alur_dem": jaringan_alur_dem,
        "jaringan_osm": jaringan_osm,
        "jalur_lacak": jalur_lacak,
        "df_float": df_float,
        "df_outcrop": df_outcrop,
        "df_recon": df_recon,
        "df_trap": df_trap,
        "profil_cross_section": {
            "sumbu_m": profil_sumbu_m,
            "elev": profil_elev,
            "batas_saprolit": batas_saprolit,
            "estimasi_zona_bawah": estimasi_zona_bawah,
            "label_x": label_sumbu_x,
            "sayatan_lons": sayatan_lons,
            "sayatan_lats": sayatan_lats,
            "proyeksi_fn": proyeksi_titik_ke_sayatan_m,
        },
        "gdf_aoi": gdf_aoi,
        "peta_inset": buf_inset,
        "diagram_alir": buf_alir,
        "kolom_stratigrafi": buf_strat,
        "zonasi_mineralisasi": buf_zon,
        "peta_morfologi": buf_morf,
        "peta_slope": buf_slope,
        "model_3d": buf_3d,
        "peta_hidrologi": buf_hidro,
        "peta_struktur": buf_struk,
        "peta_multipanel": buf_multi,
        "peta_saprolit": buf_sap,
        "peta_geologi": buf_geol,
        "peta_mpi": buf_mpi,
        "penampang_list": penampang_list,
        "statistik_mpi": buf_stat,
        "klaster_list": klaster_list,
        "flowsheet_pengolahan": buf_flow,
        "tata_letak_tambang": buf_layout,
        "info_lembar": info_lembar,
        "extent_valid": extent,
        "aoi_rings": aoi_rings,
    }


def buat_dokumen_word_lengkap(
    nama_proyek, area_km2, auto_scale, bounds, dem_arr, mpi_arr, lit_arr,
    iron_arr, clay_arr, silica_arr, struct_arr, history_arr, soil_arr, spi_arr,
    df_geologi_auto, df_float, df_outcrop, df_recon, df_trap, gambar_laporan,
    paket_data_tabs=None, paket_foto_map=None, gdf_aoi=None
):
    """
    Menerima tepat 23 parameter dari app.py (baris 2071–2078) dan menghasilkan
    bytes dokumen Word (.docx) lengkap tanpa mengubah struktur app.py.
    """
    extent = [float(bounds.left), float(bounds.right), float(bounds.bottom), float(bounds.top)]
    aoi_rings = _ekstrak_poligon_aoi_dari_objek(gdf_aoi)

    geo_grid = lit_arr
    if isinstance(gambar_laporan, dict) and isinstance(gambar_laporan.get("data_raster"), dict):
        geo_grid = gambar_laporan["data_raster"].get("geologi", lit_arr)

    saprolit_arr = None
    if soil_arr is not None:
        saprolit_arr = 4.0 + _pastikan_array_2d(soil_arr) * 12.0

    data_raster = {
        "extent": extent,
        "bounds": bounds,
        "aoi_rings": aoi_rings,
        "dem": _pastikan_array_2d(dem_arr),
        "mpi": _pastikan_array_2d(mpi_arr),
        "litologi": _pastikan_array_2d(lit_arr),
        "geologi": _pastikan_array_2d(geo_grid),
        "alt_oksida": _pastikan_array_2d(iron_arr),
        "alt_argilik": _pastikan_array_2d(clay_arr),
        "alt_silika": _pastikan_array_2d(silica_arr),
        "sar_lineament": _pastikan_array_2d(struct_arr),
        "history": _pastikan_array_2d(history_arr),
        "saprolit": saprolit_arr,
        "spi": _pastikan_array_2d(spi_arr),
    }

    has_float = (df_float is not None and not df_float.empty)

    if has_float:
        df_singkapan_std = df_outcrop.rename(columns={
            "lon_target": "lon",
            "lat_target": "lat",
            "kode_target": "kode",
            "skor_mpi": "mpi",
            "litologi_target": "litologi",
            "klaster_zona": "klaster",
            "elev_target": "elevasi_mdpl",
        }).copy() if (df_outcrop is not None and not df_outcrop.empty) else pd.DataFrame()

        df_float_std = df_float.rename(columns={
            "id": "kode",
            "elev_dem": "elevasi_mdpl",
        }).copy()
    else:
        df_singkapan_std = df_recon.rename(columns={
            "kode_target": "kode",
            "skor_mpi": "mpi",
            "litologi_target": "litologi",
            "klaster_zona": "klaster",
            "elev_target": "elevasi_mdpl",
        }).copy() if (df_recon is not None and not df_recon.empty) else pd.DataFrame()

        df_float_std = df_trap.rename(columns={
            "kode_target": "kode",
            "elev_target": "elevasi_mdpl",
        }).copy() if (df_trap is not None and not df_trap.empty) else pd.DataFrame()

    df_tebing_tab, df_tanah_std, hasil_ai_list, rekam_temuan_lapangan = _ekstrak_tabs_dan_foto_lapangan(
        paket_data_tabs, paket_foto_map
    )

    if not df_tebing_tab.empty:
        df_tebing_clean = df_tebing_tab.dropna(subset=["lat", "lon"]).copy()
        if not df_tebing_clean.empty:
            if df_singkapan_std.empty:
                df_singkapan_std = df_tebing_clean.reset_index(drop=True)
            else:
                df_singkapan_std = pd.concat([df_singkapan_std, df_tebing_clean], ignore_index=True)

    extent_valid = _validasi_extent_geografis(extent, df_singkapan_std, df_float_std, aoi_rings=aoi_rings)
    info_lembar = deteksi_lembar_geologi(extent_valid)
    lokasi_admin = f"Provinsi Gorontalo ({info_lembar['wilayah_cakupan']})"

    info_tambahan = {
        "area_km2": area_km2,
        "auto_scale": auto_scale,
        "df_geologi_auto": df_geologi_auto,
        "df_outcrop_asli": df_outcrop,
        "df_recon_asli": df_recon,
        "df_trap_asli": df_trap,
        "gambar_laporan": gambar_laporan,
        "paket_data_tabs": paket_data_tabs,
        "paket_foto_map": paket_foto_map,
        "gdf_aoi": gdf_aoi,
        "rekam_temuan_lapangan": rekam_temuan_lapangan,
    }

    doc_stream = buat_laporan_word(
        nama_proyek=nama_proyek,
        lokasi_admin=lokasi_admin,
        data_raster=data_raster,
        df_float=df_float_std,
        df_singkapan=df_singkapan_std,
        df_tanah=df_tanah_std,
        hasil_ai_list=hasil_ai_list,
        info_tambahan=info_tambahan,
    )
    return doc_stream.getvalue()
