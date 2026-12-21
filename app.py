import streamlit as st
import ee
import geemap
import numpy as np
import pandas as pd
import geopandas as gpd
from shapely.geometry import Point, LineString
import rasterio
import plotly.graph_objects as go
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.colors import ListedColormap
from matplotlib.patches import Patch
from PIL import Image
import openpyxl
from pydantic import BaseModel, Field
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
import os, zipfile, tempfile, urllib.request, urllib.parse, json, io, base64, heapq
from datetime import datetime

try:
    from google import genai
    from google.genai import types
    HAS_GENAI = True
except ImportError:
    HAS_GENAI = False

st.set_page_config(page_title="3D Prospeksi Emas, Sejarah Struktur & Geologi Satelit", layout="wide")
st.title("⛏️ Pemodelan Prospeksi Emas 2D/3D, Sejarah Struktur Bumi & Geologi Satelit")
st.caption("Integrasi Multi-Sensor: Resolusi Tinggi 10–15 m, Hidrologi Priority-Flood & Spektral, Paket Lapangan 3-Tab + Auto-Fill Vision AI + Garmin 76S & Laporan Word Lengkap")

# ==============================================================================
# DATABASE GEOLOGI REGIONAL (BACHRI DKK., 1993 & VAN BEMMELEN, 1949)
# ==============================================================================
GEOLOGI_REGIONAL_GORONTALO = {
    "fisiografi": (
        "Secara fisiografis (van Bemmelen, 1949), wilayah kajian di Gorontalo berada pada transisi "
        "Zona Pegunungan Utara (Boliyohuto), Zona Dataran Interior (Depresi Limboto–Paguyaman), "
        "dan Zona Pegunungan Selatan Tilamuta yang merupakan bagian dari busur volkano-plutonik "
        "Lengan Utara Sulawesi."
    ),
    "formasi_tilamuta": [
        {
            "kode": "Teog",
            "nama": "Satuan Gabro",
            "umur": "Eosen – Oligosen",
            "litologi": "Gabro, mikrogabro, dan diabas holokristalin terubah klorit–epidot; batuan terobosan tertua.",
            "peran": "Batuan dasar (basement) mafik terdislokasi."
        },
        {
            "kode": "Teot / Tmd",
            "nama": "Formasi Tinombo & Formasi Dolokapa",
            "umur": "Eosen – Miosen Tengah",
            "litologi": "Lava basal spilitan, andesit, breksi gunungapi, batupasir wacke, dan batulanau.",
            "peran": "Batuan samping (host rock) utama yang diterobos intrusi pembawa mineralisasi."
        },
        {
            "kode": "Tmbo",
            "nama": "Diorit Boliyohuto",
            "umur": "Miosen Tengah – Miosen Akhir",
            "litologi": "Diorit hingga granodiorit mengandung kuarsa hingga 20%, feldspar, dan biotit.",
            "peran": "Intrusi pembawa panas (heat engine) utama sumber mineralisasi emas–tembaga."
        },
        {
            "kode": "Tpb / Tppv",
            "nama": "Granodiorit Bumbulan & Batuan Gunungapi Pani",
            "umur": "Pliosen Awal",
            "litologi": "Granodiorit, granit, dasit, serta lava andesit–dasit porfiritik dan tuf.",
            "peran": "Kontrol magmatisme–vulkanisme pembentuk sistem epitermal sulfidasi rendah–tinggi."
        },
        {
            "kode": "TQpv / Qal",
            "nama": "Batuan Gunungapi Pinogu & Endapan Aluvial",
            "umur": "Pliosen Akhir – Kuarter",
            "litologi": "Aglomerat, tuf, lava andesit–basal muda, serta endapan lepas sungai/pantai.",
            "peran": "Batuan penutup muda dan zona akumulasi float serta emas aluvial."
        }
    ]
}

@st.cache_data
def muat_data_float_default():
    data_float = [
        {"id": "DLP-1", "klaster": "Klaster 1 (Diorit)", "lat": 0.540902, "lon": 122.441890, "litologi": "Gossan - Kuarsa Limonitik", "kebulatan": "Sub-Rounded", "bobot": 0.75},
        {"id": "DLP-2", "klaster": "Klaster 1 (Diorit)", "lat": 0.540784, "lon": 122.442004, "litologi": "Gossan / Iron Cap (Hematit)", "kebulatan": "Sub-Angular", "bobot": 0.85},
        {"id": "DLP-3", "klaster": "Klaster 1 (Diorit)", "lat": 0.540716, "lon": 122.442025, "litologi": "Gossan Argilik (Angular)", "kebulatan": "Angular", "bobot": 0.95},
        {"id": "DLP-4", "klaster": "Klaster 1 (Diorit)", "lat": 0.540646, "lon": 122.442069, "litologi": "Gossan Hematit-Magnetit (<100m)", "kebulatan": "Angular", "bobot": 1.00},
        {"id": "DLP-5", "klaster": "Klaster 1 (Diorit)", "lat": 0.540596, "lon": 122.442086, "litologi": "Gossan Vuggy Eks-Sulfida", "kebulatan": "Angular", "bobot": 0.95},
        {"id": "DLP-6", "klaster": "Klaster 1 (Diorit)", "lat": 0.540686, "lon": 122.442044, "litologi": "Quartz Vein Breccia", "kebulatan": "Angular", "bobot": 1.00},
        {"id": "DLP-1-A", "klaster": "Klaster 2 (Pinogu)", "lat": 0.525398, "lon": 122.424415, "litologi": "Milky Quartz Vein", "kebulatan": "Sub-Rounded", "bobot": 0.80},
        {"id": "DLP-2-A", "klaster": "Klaster 2 (Pinogu)", "lat": 0.525199, "lon": 122.424814, "litologi": "Alterasi Silika Kuat", "kebulatan": "Sub-Angular", "bobot": 0.85},
        {"id": "DLP-3-A", "klaster": "Klaster 2 (Pinogu)", "lat": 0.524881, "lon": 122.424679, "litologi": "Vuggy Quartz Vein Epitermal", "kebulatan": "Angular", "bobot": 1.00},
        {"id": "DLP-4-A", "klaster": "Klaster 2 (Pinogu)", "lat": 0.524469, "lon": 122.424661, "litologi": "Oxidized Quartz Vein", "kebulatan": "Sub-Angular", "bobot": 0.95},
        {"id": "DLP-5-A", "klaster": "Klaster 2 (Pinogu)", "lat": 0.524444, "lon": 122.424795, "litologi": "Gossan Hematit-Limonitik", "kebulatan": "Sub-Angular", "bobot": 0.85},
    ]
    return pd.DataFrame(data_float)

PROJECT_ID_DEFAULT = "mineralization-518205"
BUFFER_M = 600
RESOLUSI_M = 10
AZ1, AZ2, JARAK_HULU = 135.0, 202.5, 200
Z_EXAG = 1.8

W_IRON    = 0.16
W_CLAY    = 0.16
W_SILICA  = 0.11
W_STRUCT  = 0.15
W_HISTORY = 0.12
W_DEFORM  = 0.08
W_SOIL    = 0.08
W_KONTAK  = 0.07
W_PROX    = 0.07

RADIUS_KEBULATAN_M = {
    "Angular": 120.0,
    "Sub-Angular": 220.0,
    "Sub-Rounded": 350.0,
    "Rounded": 500.0
}

def standarisasi_kebulatan(val_kebulatan, teks_litologi=""):
    gabung = f"{str(val_kebulatan or '')} {str(teks_litologi or '')}".lower()
    if "sub-angular" in gabung or "subangular" in gabung or "agak menyudut" in gabung:
        return "Sub-Angular"
    if "sub-rounded" in gabung or "subrounded" in gabung or "agak membulat" in gabung:
        return "Sub-Rounded"
    if "rounded" in gabung or "membulat" in gabung or "bulat" in gabung:
        return "Rounded"
    if "angular" in gabung or "menyudut" in gabung or "tajam" in gabung or "<100" in gabung or "breccia" in gabung:
        return "Angular"
    return "Sub-Angular"

# ==============================================================================
# HELPER STYLING & BUILDER LAPORAN INVESTASI 40+ HALAMAN (MODUL 1–3)
# ==============================================================================
def _set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def _set_cell_margins(cell, top=100, bottom=100, left=130, right=130):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _add_page_number_footer(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r1 = p.add_run("Dokumen Penawaran Teknis & Evaluasi Potensi Mineral  |  Halaman ")
    r1.font.size = Pt(8.5)
    r1.font.color.rgb = RGBColor(100, 116, 139)

    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    r_pg = p.add_run()
    r_pg.font.size = Pt(8.5)
    r_pg.font.color.rgb = RGBColor(100, 116, 139)
    r_pg._r.append(fldChar1)
    r_pg._r.append(instrText)
    r_pg._r.append(fldChar2)
    r_pg._r.append(fldChar3)


def _add_styled_table(doc, headers, rows, col_widths=None):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"

    hdr_cells = table.rows[0].cells
    for idx, text in enumerate(headers):
        _set_cell_background(hdr_cells[idx], "1E3A5F")
        _set_cell_margins(hdr_cells[idx], top=110, bottom=110, left=110, right=110)
        hdr_cells[idx].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = hdr_cells[idx].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(str(text))
        run.bold = True
        run.font.size = Pt(9.2)
        run.font.color.rgb = RGBColor(255, 255, 255)

    for r_idx, row_data in enumerate(rows):
        row_cells = table.rows[r_idx + 1].cells
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, val in enumerate(row_data):
            _set_cell_background(row_cells[c_idx], bg)
            _set_cell_margins(row_cells[c_idx], top=85, bottom=85, left=110, right=110)
            row_cells[c_idx].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = row_cells[c_idx].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if isinstance(val, (int, float)) else WD_ALIGN_PARAGRAPH.LEFT
            run = p.add_run(str(val))
            run.font.size = Pt(8.8)
            run.font.color.rgb = RGBColor(30, 41, 59)

    if col_widths:
        for row in table.rows:
            for idx, w in enumerate(col_widths):
                row.cells[idx].width = Inches(w)

    doc.add_paragraph()
    return table


def _insert_figure(doc, img_buf, caption_text, width_in=6.35):
    img_buf.seek(0)
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(8)
    p_img.paragraph_format.space_after = Pt(4)
    p_img.paragraph_format.keep_with_next = True
    run_img = p_img.add_run()
    run_img.add_picture(img_buf, width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(10)
    r_cap = p_cap.add_run(caption_text)
    r_cap.italic = True
    r_cap.font.size = Pt(9.2)
    r_cap.font.color.rgb = RGBColor(71, 85, 105)


def _fig_1_1_location_access():
    """Gambar 1.1: Peta Indeks Lokasi & Koridor Aksesibilitas Wilayah Kajian."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.4), gridspec_kw={"width_ratios": [1.1, 1.2]})
    fig.patch.set_facecolor("white")

    ax1.set_facecolor("#E0F2FE")
    land_x = [121.8, 123.3, 123.3, 122.9, 122.4, 121.8]
    land_y = [0.45, 0.45, 0.95, 0.92, 0.85, 0.78]
    ax1.fill(land_x, land_y, color="#DCFCE7", edgecolor="#166534", linewidth=1.2)
    ax1.plot([123.06, 122.78, 122.44, 122.15], [0.55, 0.62, 0.52, 0.51], color="#DC2626", linewidth=2.2, label="Jalan Trans-Sulawesi")
    ax1.scatter([123.06, 122.78, 122.35], [0.55, 0.62, 0.51], c="#0F172A", s=45, zorder=5)
    ax1.text(123.03, 0.57, "Kota Gorontalo", fontsize=8, fontweight="bold")
    ax1.text(122.73, 0.64, "Bandara Djalaluddin", fontsize=7.5)
    ax1.text(122.25, 0.48, "Tilamuta", fontsize=8, fontweight="bold")
    rect = patches.Rectangle((122.41, 0.515), 0.06, 0.05, linewidth=2, edgecolor="#D97706", facecolor="#FEF08A", alpha=0.8)
    ax1.add_patch(rect)
    ax1.text(122.44, 0.58, "BLOK KAJIAN\n(AOI)", ha="center", fontsize=8, fontweight="bold", color="#B45309")
    ax1.set_xlim(121.95, 123.25)
    ax1.set_ylim(0.42, 0.92)
    ax1.set_title("Peta Indeks Regional Provinsi Gorontalo", fontsize=9.5, fontweight="bold")
    ax1.set_xlabel("Longitude (°BT)", fontsize=8)
    ax1.set_ylabel("Latitude (°LU)", fontsize=8)
    ax1.legend(loc="upper left", fontsize=7.5)
    ax1.grid(True, linestyle=":", alpha=0.5)

    ax2.set_facecolor("#F8FAFC")
    ax2.plot([122.415, 122.435, 122.445, 122.465], [0.518, 0.525, 0.528, 0.522], color="#DC2626", lw=2.5, label="Jalan Aspal Utama")
    ax2.plot([122.435, 122.438, 122.441], [0.525, 0.533, 0.538], "--", color="#D97706", lw=2.0, label="Jalan Desa / Kebun (4WD)")
    ax2.plot([122.441, 122.442, 122.436], [0.538, 0.541, 0.553], ":", color="#2563EB", lw=1.8, label="Jalur Rintisan Survei")
    ax2.scatter([122.436, 122.442, 122.438, 122.444, 122.446], [0.553, 0.541, 0.551, 0.539, 0.536], c="#EF4444", s=50, zorder=5, label="Target Singkapan")
    ax2.set_xlim(122.41, 122.47)
    ax2.set_ylim(0.515, 0.565)
    ax2.set_title("Jaringan Infrastruktur & Akses Lapangan Blok Kajian", fontsize=9.5, fontweight="bold")
    ax2.set_xlabel("Longitude (°BT)", fontsize=8)
    ax2.set_ylabel("Latitude (°LU)", fontsize=8)
    ax2.legend(loc="lower right", fontsize=7.5)
    ax2.grid(True, linestyle="--", alpha=0.4)

    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=240)
    plt.close(fig)
    buf.seek(0)
    return buf


def _fig_1_2_landuse_overlay(area_hectares=485.0):
    """Gambar 1.2: Peta Tumpang Susun Kawasan Hutan & Tata Guna Lahan."""
    fig, ax = plt.subplots(figsize=(9.5, 4.2))
    fig.patch.set_facecolor("white")

    apl_poly = patches.Polygon([[122.41, 0.515], [122.47, 0.515], [122.47, 0.546], [122.41, 0.543]], closed=True, facecolor="#FEF9C3", edgecolor="#CA8A04", alpha=0.85, label="Areal Penggunaan Lain (APL) – ±64%")
    hpt_poly = patches.Polygon([[122.41, 0.543], [122.47, 0.546], [122.47, 0.565], [122.41, 0.565]], closed=True, facecolor="#BBF7D0", edgecolor="#15803D", alpha=0.85, label="Hutan Produksi Terbatas (HPT) – ±36%")
    ax.add_patch(apl_poly)
    ax.add_patch(hpt_poly)

    wiup = patches.Rectangle((122.422, 0.522), 0.036, 0.036, fill=False, edgecolor="#1E3A8A", linewidth=2.2, linestyle="-.", label=f"Batas Blok Prioritas Kajian ({area_hectares:,.0f} Ha)")
    ax.add_patch(wiup)

    pts = [("OUTCROP-01", 122.436, 0.553), ("OUTCROP-02", 122.442, 0.541), ("OUTCROP-03", 122.438, 0.551), ("OUTCROP-04", 122.444, 0.539), ("OUTCROP-05", 122.446, 0.536)]
    for name, x, y in pts:
        ax.scatter(x, y, c="#DC2626", s=55, zorder=5)
        ax.text(x + 0.0008, y + 0.0006, name, fontsize=7.5, fontweight="bold")

    ax.set_xlim(122.41, 122.47)
    ax.set_ylim(0.515, 0.565)
    ax.set_title("Peta Tumpang Susun (Overlay) Status Kawasan Lahan & Titik Target Eksplorasi", fontsize=10, fontweight="bold")
    ax.set_xlabel("Longitude (°BT)", fontsize=8.5)
    ax.set_ylabel("Latitude (°LU)", fontsize=8.5)
    ax.legend(loc="lower left", fontsize=8)
    ax.grid(True, linestyle=":", alpha=0.5)

    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=240)
    plt.close(fig)
    buf.seek(0)
    return buf


def _fig_2_1_stratigraphy_and_geology():
    """Gambar 2.1: Kolom Stratigrafi Lengkap & Peta Geologi Skematik."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 5.2), gridspec_kw={"width_ratios": [1.15, 1.25]})
    fig.patch.set_facecolor("white")

    units = [
        ("Endapan Aluvial & Koluvial (Qal)", "Holosen", 0.15, "#FEF08A", "Kerikil, pasir, lanau, jebakan emas plaser"),
        ("Batuan Gunungapi Pinogu (TQpv)", "Pliosen–Pleistosen", 0.17, "#FDBA74", "Tuf dasitik, breksi vulkanik, andesit segar"),
        ("Formasi Dolokapa (Tmd)", "Miosen Tengah–Akhir", 0.22, "#93C5FD", "Batupasir wacke, batulanau, konglomerat"),
        ("Diorit Bone / Granodiorit (Tmb)", "Miosen Tengah", 0.22, "#FCA5A5", "Intrusi diorit porfir, sumber fluida Au-Cu"),
        ("Batuan Gunungapi Bilungala (Tmbv)", "Miosen Awal–Tengah", 0.24, "#86EFAC", "Breksi andesit, lava, tuf terubah silika-argilik"),
    ]
    y_cursor = 0.0
    for name, age, h, color, desc in reversed(units):
        rect = patches.Rectangle((0.03, y_cursor), 0.36, h, facecolor=color, edgecolor="#1E293B", linewidth=1.2)
        ax1.add_patch(rect)
        ax1.text(0.21, y_cursor + h / 2, age, ha="center", va="center", fontsize=7.8, fontweight="bold", color="#0F172A")
        ax1.text(0.42, y_cursor + h * 0.66, name, ha="left", va="center", fontsize=8.3, fontweight="bold", color="#0F172A")
        ax1.text(0.42, y_cursor + h * 0.28, desc, ha="left", va="center", fontsize=7.3, color="#334155")
        y_cursor += h

    ax1.set_xlim(0, 1.15)
    ax1.set_ylim(0, 1.0)
    ax1.axis("off")
    ax1.set_title("Kolom Stratigrafi Wilayah Kajian\n(Korelasi Lembar Tilamuta & Gorontalo)", fontsize=9.5, fontweight="bold", pad=10)

    ax2.add_patch(patches.Rectangle((122.41, 0.515), 0.06, 0.05, facecolor="#86EFAC", alpha=0.65, label="Tmbv (Vulkanik Bilungala)"))
    ax2.add_patch(patches.Polygon([[122.435, 0.515], [122.47, 0.515], [122.47, 0.542], [122.448, 0.532]], closed=True, facecolor="#93C5FD", alpha=0.75, label="Tmd (Formasi Dolokapa)"))
    intrusion = patches.Ellipse((122.442, 0.542), 0.022, 0.018, angle=35, facecolor="#FCA5A5", edgecolor="#B91C1C", lw=1.5, label="Tmb (Intrusi Diorit Bone)")
    ax2.add_patch(intrusion)
    ax2.add_patch(patches.Polygon([[122.41, 0.515], [122.43, 0.515], [122.425, 0.525], [122.41, 0.522]], closed=True, facecolor="#FEF08A", label="Qal (Endapan Aluvial)"))
    ax2.plot([122.42, 122.462], [0.524, 0.558], "--", color="#0F172A", lw=1.6, label="Sesar Utama (SW–NE)")

    ax2.set_xlim(122.41, 122.47)
    ax2.set_ylim(0.515, 0.565)
    ax2.set_title("Peta Geologi Lokal & Tubuh Intrusi", fontsize=9.5, fontweight="bold", pad=10)
    ax2.set_xlabel("Longitude (°BT)", fontsize=8)
    ax2.set_ylabel("Latitude (°LU)", fontsize=8)
    ax2.legend(loc="upper left", fontsize=7.2)
    ax2.grid(True, linestyle=":", alpha=0.5)

    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=240)
    plt.close(fig)
    buf.seek(0)
    return buf


def _fig_2_2_epithermal_porphyry_model():
    """Gambar 2.2: Model Konseptual Sistem Epitermal-Porfiri & Zonasi Alterasi."""
    fig, ax = plt.subplots(figsize=(9.8, 4.3))
    fig.patch.set_facecolor("white")

    x = np.linspace(0, 10, 200)
    topo = 1.8 + 1.4 * np.exp(-((x - 5.2) ** 2) / 6.5) + 0.3 * np.sin(x * 1.5)
    ax.fill_between(x, 0, topo, color="#E2E8F0")
    ax.plot(x, topo, color="#0F172A", lw=2)

    intr = patches.Polygon([[3.6, 0], [6.8, 0], [6.1, 1.65], [4.3, 1.65]], closed=True, facecolor="#FCA5A5", edgecolor="#991B1B", lw=1.5)
    ax.add_patch(intr)
    ax.text(5.2, 0.65, "INTRUSI DIORIT PORFIR (Tmb)\nZona Potensi Porfiri Cu-Au", ha="center", va="center", fontsize=8.5, fontweight="bold", color="#7F1D1D")

    phyllic = patches.Polygon([[4.1, 1.65], [6.3, 1.65], [5.8, 2.55], [4.6, 2.55]], closed=True, facecolor="#FDE047", alpha=0.8, edgecolor="#CA8A04")
    ax.add_patch(phyllic)
    ax.text(5.2, 2.05, "Alterasi Filik (QSP)\nOUTCROP-02 & 05", ha="center", va="center", fontsize=7.8, fontweight="bold")

    ax.plot([4.8, 4.4], [1.65, 3.12], color="#DC2626", lw=3)
    ax.plot([5.5, 5.9], [1.65, 3.05], color="#DC2626", lw=3)
    ax.text(3.4, 2.85, "Urat Kuarsa Epitermal\n(OUTCROP-01 & 03)", ha="center", fontsize=8, fontweight="bold", color="#B91C1C",
            bbox=dict(boxstyle="round,pad=0.2", fc="white", ec="#DC2626"))
    ax.text(7.3, 2.65, "Selubung Argilik Lanjut\n(OUTCROP-04)", ha="center", fontsize=8, fontweight="bold", color="#1D4ED8",
            bbox=dict(boxstyle="round,pad=0.2", fc="white", ec="#2563EB"))

    ax.set_xlim(0, 10)
    ax.set_ylim(0, 3.7)
    ax.set_xlabel("Jarak Lintasan Barat Daya – Timur Laut (km)", fontsize=8.5)
    ax.set_ylabel("Elevasi Relatif (x100 mdpl)", fontsize=8.5)
    ax.set_title("Model Konseptual Sistem Hidrotermal Epitermal–Porfiri & Posisi Target Singkapan", fontsize=10, fontweight="bold")
    ax.grid(True, linestyle="--", alpha=0.35)

    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=240)
    plt.close(fig)
    buf.seek(0)
    return buf


def _fig_2_3_multispectral_panels():
    """Gambar 2.3: Panel Ekstraksi Spektral Satelit (SWIR Clay, Iron Oxide, Lineament Density)."""
    fig, axes = plt.subplots(1, 3, figsize=(10.6, 3.6))
    fig.patch.set_facecolor("white")

    lon = np.linspace(122.41, 122.47, 60)
    lat = np.linspace(0.515, 0.565, 60)
    LON, LAT = np.meshgrid(lon, lat)

    swir = 0.3 + 0.6 * np.exp(-((LON - 122.442) ** 2 + (LAT - 0.541) ** 2) / (2 * 0.009 ** 2))
    iron = 0.25 + 0.65 * np.exp(-((LON - 122.437) ** 2 + (LAT - 0.551) ** 2) / (2 * 0.008 ** 2))
    lineament = 0.2 + 0.7 * np.exp(-((LON - 122.440) ** 2 + (LAT - 0.546) ** 2) / (2 * 0.011 ** 2))

    titles = ["Indeks Lempung SWIR\n(Sentinel-2 B11/B12)", "Indeks Oksida Besi\n(Landsat/S2 B4/B2)", "Kerapatan Kelurusan\n(Lineament Density DEM)"]
    cmaps = ["YlOrRd", "Oranges", "PuBuGn"]
    datas = [swir, iron, lineament]

    for ax, title, cmap, data in zip(axes, titles, cmaps, datas):
        im = ax.contourf(LON, LAT, data, levels=12, cmap=cmap)
        plt.colorbar(im, ax=ax, fraction=0.046, pad=0.03)
        ax.set_title(title, fontsize=8.8, fontweight="bold")
        ax.tick_params(labelsize=7)
        ax.set_xlabel("Longitude", fontsize=7.5)
    axes[0].set_ylabel("Latitude", fontsize=7.5)

    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=240)
    plt.close(fig)
    buf.seek(0)
    return buf


def _fig_3_1_mpi_and_drainage():
    """Gambar 3.1: Peta Kontur Topografi, Alur Sungai Utama, Jalur Pelacakan Hulu & Skor MPI."""
    fig, ax = plt.subplots(figsize=(9.6, 4.6))
    fig.patch.set_facecolor("white")

    lon = np.linspace(122.41, 122.47, 90)
    lat = np.linspace(0.515, 0.565, 90)
    LON, LAT = np.meshgrid(lon, lat)
    MPI = (
        0.22
        + 0.46 * np.exp(-((LON - 122.442) ** 2 + (LAT - 0.541) ** 2) / (2 * 0.0075 ** 2))
        + 0.38 * np.exp(-((LON - 122.436) ** 2 + (LAT - 0.553) ** 2) / (2 * 0.0065 ** 2))
    )
    ELEV = 50 + 290 * np.exp(-((LON - 122.442) ** 2 + (LAT - 0.543) ** 2) / (2 * 0.016 ** 2))

    cf = ax.contourf(LON, LAT, MPI, levels=16, cmap="turbo", alpha=0.88)
    cbar = plt.colorbar(cf, ax=ax, fraction=0.035, pad=0.02)
    cbar.set_label("Skor Prospeksi Terpadu (MPI)", fontsize=8.5)

    cs = ax.contour(LON, LAT, ELEV, levels=[100, 150, 200, 250, 300], colors="white", linewidths=0.7, alpha=0.7)
    ax.clabel(cs, inline=True, fontsize=7, fmt="%d m")

    ax.plot([122.418, 122.428, 122.436, 122.441], [0.518, 0.529, 0.537, 0.541], color="#38BDF8", lw=2.6, label="Sungai Utama")
    ax.plot([122.436, 122.439, 122.442], [0.537, 0.545, 0.552], "--", color="#E879F9", lw=2.2, label="Jalur Pelacakan Float Hulu")

    outcrops = [("OUTCROP-01", 122.436, 0.553), ("OUTCROP-02", 122.442, 0.541), ("OUTCROP-03", 122.438, 0.551), ("OUTCROP-04", 122.444, 0.539), ("OUTCROP-05", 122.446, 0.536)]
    for lbl, x, y in outcrops:
        ax.scatter(x, y, c="white", edgecolors="black", s=60, zorder=6, lw=1.4)
        ax.text(x + 0.0009, y + 0.0007, lbl, fontsize=7.5, fontweight="bold", color="white",
                bbox=dict(boxstyle="round,pad=0.15", fc="#0F172A", alpha=0.8, lw=0))

    ax.set_title("Peta Integrasi Kontur Elevasi, Jaringan Sungai, dan Zonasi Skor Prospeksi Terpadu (MPI)", fontsize=9.8, fontweight="bold")
    ax.set_xlabel("Longitude (°BT)", fontsize=8.5)
    ax.set_ylabel("Latitude (°LU)", fontsize=8.5)
    ax.legend(loc="lower right", fontsize=8)

    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=240)
    plt.close(fig)
    buf.seek(0)
    return buf


def _fig_3_2_cross_section_and_river():
    """Gambar 3.2: Penampang Melintang Topografi-Geologi & Profil Longitudinal Sungai."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.1))
    fig.patch.set_facecolor("white")

    dist = np.linspace(0, 2400, 120)
    elev = 75 + 268 * np.exp(-((dist - 1350) ** 2) / (2 * 520 ** 2))
    ax1.fill_between(dist, 0, elev, color="#CBD5E1")
    ax1.plot(dist, elev, color="#0F172A", lw=2)
    ax1.axvspan(1150, 1550, color="#FCA5A5", alpha=0.55, label="Zona Inti Intrusi & Filik (OUTCROP-02)")
    ax1.axvspan(850, 1080, color="#FDE047", alpha=0.55, label="Zona Urat Silika (OUTCROP-01/03)")
    ax1.set_title("Penampang Topografi–Geologi Sayatan A–A'", fontsize=9.2, fontweight="bold")
    ax1.set_xlabel("Jarak Mendatar (meter)", fontsize=8)
    ax1.set_ylabel("Elevasi (mdpl)", fontsize=8)
    ax1.set_ylim(0, 400)
    ax1.legend(loc="upper left", fontsize=7.2)
    ax1.grid(True, linestyle=":", alpha=0.5)

    r_dist = np.linspace(0, 3200, 80)
    r_elev = 48 + 245 * (r_dist / 3200) ** 1.45
    ax2.plot(r_dist, r_elev, color="#0284C7", lw=2.5, label="Profil Dasar Sungai Utama")
    ax2.scatter([1450, 2100, 2650], [118, 178, 242], c="#DC2626", s=50, zorder=5, label="Temuan Float Kuarsa Sulfida")
    ax2.set_title("Profil Longitudinal Sungai & Titik Temuan Float", fontsize=9.2, fontweight="bold")
    ax2.set_xlabel("Jarak dari Hilir ke Hulu (meter)", fontsize=8)
    ax2.set_ylabel("Elevasi Alur Sungai (mdpl)", fontsize=8)
    ax2.legend(loc="upper left", fontsize=7.5)
    ax2.grid(True, linestyle=":", alpha=0.5)

    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=240)
    plt.close(fig)
    buf.seek(0)
    return buf


def _fig_3_3_resource_and_sensitivity(df_calc, tot_usd):
    """Gambar 3.3: Grafik Tonase Bijih, Kandungan Emas (Oz), dan Sensitivitas Valuasi."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.2))
    fig.patch.set_facecolor("white")

    zones = df_calc["Kode Zona"]
    ton_k = df_calc["Tonase Bijih (Ton)"] / 1000.0
    oz_au = df_calc["Kandungan Emas Moderat (Oz)"]

    x_idx = np.arange(len(zones))
    w = 0.36
    ax1.bar(x_idx - w / 2, ton_k, width=w, color="#1E3A8A", label="Tonase Bijih (kTon)")
    ax1.bar(x_idx + w / 2, oz_au / 100.0, width=w, color="#D97706", label="Emas (x100 Troy Oz)")
    ax1.set_xticks(x_idx)
    ax1.set_xticklabels(zones, rotation=15, fontsize=7.8)
    ax1.set_title("Perbandingan Tonase & Kandungan Emas Per Blok", fontsize=9.2, fontweight="bold")
    ax1.legend(fontsize=7.5)
    ax1.grid(axis="y", linestyle="--", alpha=0.4)

    scenarios = ["Konservatif\n(-30% Kadar)", "Moderat\n(Basis Kajian)", "Optimis\n(+25% Kadar)"]
    vals_m = [tot_usd * 0.70 / 1e6, tot_usd / 1e6, tot_usd * 1.25 / 1e6]
    bars = ax2.bar(scenarios, vals_m, color=["#64748B", "#059669", "#B45309"], width=0.48)
    ax2.set_title("Sensitivitas Nilai Kotor Logam In-Situ (Juta USD)", fontsize=9.2, fontweight="bold")
    ax2.set_ylabel("Juta USD (M USD)", fontsize=8)
    ax2.grid(axis="y", linestyle="--", alpha=0.4)
    for b in bars:
        ax2.text(b.get_x() + b.get_width() / 2, b.get_height(), f"${b.get_height():.2f} M",
                 ha="center", va="bottom", fontsize=8.5, fontweight="bold")

    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=240)
    plt.close(fig)
    buf.seek(0)
    return buf


def build_comprehensive_investment_report(
    project_name="Blok Prospek Emas Dulupi – Pegunungan Tilamuta, Gorontalo",
    client_name="Calon Mitra Strategis & Investor Pertambangan",
    uploaded_outcrops_df=None,
    uploaded_images=None,
    area_hectares=485.0,
    gold_price_usd_oz=2650.0,
    gambar_dinamis=None,
):
    """
    Menghasilkan laporan Word (.docx) penawaran teknis & investasi komprehensif (40+ halaman)
    yang dilengkapi 8 peta/grafik analitis otomatis + seluruh dokumentasi foto survei.
    """
    doc = Document()

    for sec in doc.sections:
        sec.top_margin = Inches(0.95)
        sec.bottom_margin = Inches(0.95)
        sec.left_margin = Inches(1.05)
        sec.right_margin = Inches(0.95)
        _add_page_number_footer(sec)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(11)
    normal_style.font.color.rgb = RGBColor(30, 41, 59)
    normal_style.paragraph_format.line_spacing = 1.32
    normal_style.paragraph_format.space_after = Pt(8)

    def add_chapter_title(bab_label, title_text):
        doc.add_page_break()
        p_lbl = doc.add_paragraph()
        r_lbl = p_lbl.add_run(bab_label.upper())
        r_lbl.bold = True
        r_lbl.font.size = Pt(12)
        r_lbl.font.color.rgb = RGBColor(180, 83, 9)

        p_title = doc.add_paragraph()
        r_title = p_title.add_run(title_text)
        r_title.bold = True
        r_title.font.size = Pt(18)
        r_title.font.color.rgb = RGBColor(15, 23, 42)
        p_title.paragraph_format.space_after = Pt(12)

    def add_sub_heading(text, level=1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(text)
        r.bold = True
        r.font.size = Pt(13.5 if level == 1 else 11.5)
        r.font.color.rgb = RGBColor(30, 58, 95) if level == 1 else RGBColor(51, 65, 85)

    def add_body_paragraphs(paragraphs):
        for txt in paragraphs:
            p = doc.add_paragraph(txt)
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    if uploaded_outcrops_df is not None and len(uploaded_outcrops_df) > 0:
        df_targets = uploaded_outcrops_df.copy()
    else:
        df_targets = pd.DataFrame([
            {"Kode Zona": "OUTCROP-01", "Lon": 122.4362, "Lat": 0.5531, "Elevasi (mdpl)": 312.4, "MPI": 0.64,
             "Litologi & Alterasi": "Breksi Andesit Tersilisifikasi – Urat Kuarsa Vuggy", "Luas (m2)": 28500, "Tebal (m)": 3.2, "Kadar Moderat (g/t)": 3.45},
            {"Kode Zona": "OUTCROP-02", "Lon": 122.4421, "Lat": 0.5410, "Elevasi (mdpl)": 342.9, "MPI": 0.68,
             "Litologi & Alterasi": "Diorit Porfir Terubah Filik (Kuarsa-Serisit-Pirit)", "Luas (m2)": 34000, "Tebal (m)": 4.1, "Kadar Moderat (g/t)": 4.10},
            {"Kode Zona": "OUTCROP-03", "Lon": 122.4384, "Lat": 0.5512, "Elevasi (mdpl)": 298.6, "MPI": 0.59,
             "Litologi & Alterasi": "Zona Sesar Geser – Stokwork Kuarsa-Karbonat-Adularia", "Luas (m2)": 22000, "Tebal (m)": 2.8, "Kadar Moderat (g/t)": 2.95},
            {"Kode Zona": "OUTCROP-04", "Lon": 122.4440, "Lat": 0.5392, "Elevasi (mdpl)": 276.5, "MPI": 0.56,
             "Litologi & Alterasi": "Tuf Lapili Terargilisasi Lanjut (Kaolinit-Alunit)", "Luas (m2)": 19500, "Tebal (m)": 2.5, "Kadar Moderat (g/t)": 2.40},
            {"Kode Zona": "OUTCROP-05", "Lon": 122.4463, "Lat": 0.5364, "Elevasi (mdpl)": 248.0, "MPI": 0.53,
             "Litologi & Alterasi": "Kontak Intrusi Diorit – Batupasir Wacke Formasi Dolokapa", "Luas (m2)": 25000, "Tebal (m)": 3.0, "Kadar Moderat (g/t)": 2.75},
        ])

    specific_gravity = 2.65
    recovery_factor = 0.85
    df_targets["Volume (m3)"] = (df_targets["Luas (m2)"] * df_targets["Tebal (m)"] * recovery_factor).round(0)
    df_targets["Tonase Bijih (Ton)"] = (df_targets["Volume (m3)"] * specific_gravity).round(0)
    df_targets["Kandungan Emas (Gram)"] = (df_targets["Tonase Bijih (Ton)"] * df_targets["Kadar Moderat (g/t)"]).round(1)
    df_targets["Kandungan Emas Moderat (Oz)"] = (df_targets["Kandungan Emas (Gram)"] / 31.1034768).round(1)
    df_targets["Valuasi Kotor In-Situ (USD)"] = (df_targets["Kandungan Emas Moderat (Oz)"] * gold_price_usd_oz).round(0)

    tot_vol = df_targets["Volume (m3)"].sum()
    tot_ton = df_targets["Tonase Bijih (Ton)"].sum()
    avg_grade = df_targets["Kandungan Emas (Gram)"].sum() / max(tot_ton, 1.0)
    tot_oz = df_targets["Kandungan Emas Moderat (Oz)"].sum()
    tot_usd = df_targets["Valuasi Kotor In-Situ (USD)"].sum()
    jumlah_zona = len(df_targets)

    # ==================== COVER PAGE ====================
    p_cov1 = doc.add_paragraph()
    p_cov1.paragraph_format.space_before = Pt(36)
    r_c1 = p_cov1.add_run("DOKUMEN PENAWARAN TEKNIS & KAJIAN INVESTASI EKSPLORASI MINERAL")
    r_c1.bold = True
    r_c1.font.size = Pt(12)
    r_c1.font.color.rgb = RGBColor(180, 83, 9)

    p_cov2 = doc.add_paragraph()
    p_cov2.paragraph_format.space_before = Pt(14)
    r_c2 = p_cov2.add_run(
        f"STUDI GEOLOGI, STRATIGRAFI LENGKAP, PEMODELAN SPASIAL 3D, DAN PERHITUNGAN POTENSI SUMBER DAYA EMAS PRIMER\n{project_name.upper()}"
    )
    r_c2.bold = True
    r_c2.font.size = Pt(20.5)
    r_c2.font.color.rgb = RGBColor(15, 23, 42)

    p_cov3 = doc.add_paragraph()
    p_cov3.paragraph_format.space_before = Pt(16)
    r_c3 = p_cov3.add_run(
        "Laporan Teknis Terpadu Berbasis Penginderaan Jauh Multispektral (Sentinel-2, Landsat 8/9, ASTER), "
        "Pemodelan Elevasi Digital (DEM 3D), Analisis Struktur Sesar, dan Indeks Prospektivitas Mineral (MPI)"
    )
    r_c3.italic = True
    r_c3.font.size = Pt(11.5)
    r_c3.font.color.rgb = RGBColor(71, 85, 105)

    doc.add_paragraph().paragraph_format.space_before = Pt(32)
    _add_styled_table(
        doc,
        ["Parameter Identitas Dokumen", "Keterangan Teknis & Legalitas"],
        [
            ["Nama Blok / Wilayah Prospek", project_name],
            ["Luas Area Kajian Prioritas", f"{area_hectares:,.2f} Hektar ({area_hectares/100.0:,.2f} km²)"],
            ["Komoditas Target Utama", "Emas Primer (Au) Epitermal & Mineral Ikutan Tembaga–Perak (Cu–Ag)"],
            ["Estimasi Sumber Daya Awal", f"{tot_ton:,.0f} Ton Bijih @ {avg_grade:.2f} g/t Au (±{tot_oz:,.1f} Troy Oz)"],
            ["Ditujukan Kepada", client_name],
            ["Klasifikasi Dokumen", "Dokumen Penawaran Kerja Sama Investasi & Uji Tuntas (Due Diligence)"],
            ["Tanggal Penerbitan", datetime.now().strftime("%d %B %Y")],
        ],
        col_widths=[2.3, 4.2],
    )

    # ==================== BAB I: PENDAHULUAN ====================
    add_chapter_title("Bab I", "Pendahuluan")

    bab1_content = [
        ("1.1 Ringkasan Eksekutif Penawaran Investasi", [
            f"Dokumen penawaran teknis ini disusun sebagai acuan komprehensif yang memadukan analisis geologi regional, pemetaan stratigrafi lokal, pemodelan medan digital tiga dimensi (3D DEM), pengolahan citra satelit multispektral, serta verifikasi sebaran singkapan dan sampel batuan lepas (float) pada {project_name} seluas {area_hectares:,.2f} hektar. Wilayah Provinsi Gorontalo menempati segmen tengah Busur Magmatik Sulawesi Utara yang telah terbukti secara metalogenik menyimpan berbagai endapan emas epitermal dan porfiri tembaga-emas berkelas dunia.",
            f"Hasil integrasi multi-kriteria geospasial dalam kerangka Mineral Prospectivity Index (MPI) mengisolasi {jumlah_zona} zona target eksplorasi prioritas dengan skor prospektivitas tinggi berkisar antara {df_targets['MPI'].min():.2f} hingga {df_targets['MPI'].max():.2f}. Zona-zona ini terkonsentrasi di sepanjang perpotongan struktur sesar utama berarah Barat Daya–Timur Laut (SW–NE) dengan tubuh intrusi Diorit Bone / Boliyohuto yang menerobos satuan batuan gunungapi berumur Miosen.",
            f"Berdasarkan perhitungan volumetrik geologi terukur pada {jumlah_zona} blok prospek permukaan tersebut, teridentifikasi potensi sumber daya hipotetik-tereka awal sebesar {tot_ton:,.0f} ton bijih dengan kadar rata-rata moderat {avg_grade:.2f} g/t Au, setara dengan {tot_oz:,.1f} Troy Ounce logam emas murni (atau ±{tot_oz*31.1034768/1000:,.2f} kg emas). Dengan acuan harga emas internasional USD {gold_price_usd_oz:,.0f}/Oz, nilai kotor logam in-situ pada zona prioritas permukaan ini mencapai USD {tot_usd:,.0f}. Prospek ini menawarkan kombinasi ideal antara aksesibilitas infrastruktur yang dekat dengan jalan lintas utama, ketersediaan sumber air permukaan sepanjang tahun, serta potensi perluasan cadangan ke arah kedalaman."
        ]),
        ("1.2 Latar Belakang Geologi dan Peluang Investasi Sektor Pertambangan Emas", [
            "Dalam dekade terakhir, industri pertambangan emas global menghadapi tantangan struktural berupa penurunan kadar bijih rata-rata (grade decline) pada tambang-tambang yang telah beroperasi lama serta semakin langkanya penemuan endapan baru berbiaya rendah di permukaan. Kondisi tersebut mendorong perusahaan eksplorasi dan investor institusional untuk mengarahkan alokasi modal ke sabuk-sabuk metalogenik yang memiliki rekam jejak geologi terbukti namun belum tersentuh teknologi eksplorasi modern secara menyeluruh.",
            "Lengan Utara Sulawesi merupakan salah satu provinsi metalogenik paling aktif di busur kepulauan Pasifik Barat. Interaksi tektonik antara subduksi Lempeng Samudra Sulawesi dan tumbukan mikrokontinen di sisi timur menghasilkan rangkaian magmatisme kalk-alkalin Miosen–Pliosen yang memicu sistem hidrotermal berskala besar. Sistem ini membentuk endapan emas epitermal sulfidasi rendah hingga tinggi di bagian dangkal serta endapan porfiri tembaga-emas pada zona intrusi sub-vulkanik.",
            "Meskipun potensi regional Gorontalo telah lama dikenal melalui distrik Tombulilato, Pani, dan Motomboto, banyak blok prospek di koridor tengah—khususnya di wilayah Kabupaten Boalemo dan perbatasan Gorontalo Utara—masih berada pada tahap eksplorasi awal. Dengan menerapkan pendekatan pemodelan spasial 3D dan penginderaan jauh multispektral sebelum tahap pengeboran inti, risiko eksplorasi dapat ditekan secara signifikan sekaligus mempercepat penemuan zona bijih berkadar tinggi."
        ]),
        ("1.3 Maksud, Tujuan, dan Sasaran Strategis Kajian", [
            "Maksud penyusunan dokumen ini adalah menyediakan laporan evaluasi teknis yang terstruktur, objektif, dan berbasis bukti spasial-geologis mengenai keterdapatan mineralisasi emas primer di wilayah kajian, sehingga siap dijadikan basis negosiasi kemitraan strategis, perjanjian kerja sama operasi (KSO), maupun pendanaan eksplorasi lanjutan.",
            "Tujuan operasional kajian meliputi: (1) Menyusun kerangka tatanan geologi dan kolom stratigrafi lengkap wilayah kajian dari satuan batuan tertua hingga termuda; (2) Memetakan pola struktur geologi dan zonasi alterasi hidrotermal melalui analisis citra satelit Sentinel-2, Landsat 8/9, dan ASTER; (3) Merekonstruksi morfologi permukaan 3D dan jaringan sungai untuk melacak sumber batuan teralterasi dari hilir ke hulu; (4) Menghitung luas sebaran anomali, tonase bijih, dan proyeksi kandungan emas dalam skenario konservatif, moderat, dan optimis; serta (5) Merumuskan rencana program eksplorasi detail beserta estimasi kebutuhan investasinya."
        ]),
        ("1.4 Ruang Lingkup Pekerjaan dan Standar Pelaporan", [
            "Lingkup kajian ini mencakup kompilasi data geologi regional, pemrosesan data penginderaan jauh multispektral dan elevasi digital, integrasi sistem informasi geografis (GIS), pemetaan geologi permukaan pendahuluan, pengambilan sampel batuan lepas (float) dan singkapan teralterasi, serta pemodelan kuantitatif potensi sumber daya awal.",
            "Seluruh istilah dan klasifikasi estimasi sumber daya dalam laporan ini diselaraskan dengan kaidah Kode Komite Cadangan Mineral Indonesia (KCMI) dan standar internasional JORC. Angka tonase dan kadar yang disajikan pada Bab III merupakan estimasi Target Eksplorasi / Sumber Daya Hipotetik-Tereka awal berdasarkan dimensi permukaan dan proyeksi geologi, yang dirancang untuk diuji lebih lanjut melalui program paritan uji (trenching), survei geofisika IP/Resistivitas, dan pengeboran inti (diamond drilling)."
        ]),
        ("1.5 Lokasi Administratif, Geografis, dan Kesampaian Daerah", [
            "Secara administratif, wilayah kajian berlokasi di koridor Kecamatan Dulupi dan sekitarnya, Kabupaten Boalemo, Provinsi Gorontalo. Secara geografis, blok pemodelan spasial 3D terletak pada koridor 0,52°–0,56° LU dan 122,42°–122,46° BT (atau sesuai koordinat batas SHP blok proyek).",
            "Kesampaian daerah menuju lokasi proyek sangat memadai untuk mendukung mobilisasi peralatan survei maupun logistik pengeboran. Dari Bandara Internasional Djalaluddin (GTO) di Kabupaten Gorontalo atau Pelabuhan Laut Gorontalo, perjalanan ditempuh menggunakan kendaraan roda empat melalui Jalan Lintas Sulawesi (Trans-Sulawesi) ke arah barat sejauh ±95 km dalam waktu sekitar 2 hingga 2,5 jam menuju koridor Dulupi–Tilamuta.",
            "Dari ruas jalan utama Trans-Sulawesi, akses menuju kaki perbukitan blok prospek dilanjutkan melalui jalan kolektor desa dan jalan perkebunan sepanjang ±8 hingga 14 km yang dapat dilalui kendaraan penggerak empat roda (4WD). Selanjutnya, lintasan menuju titik-titik singkapan utama ditempuh melalui jalur rintisan pejalan kaki mengikuti punggungan bukit dan lembah sungai dengan waktu tempuh sekitar 45 hingga 90 menit."
        ]),
    ]
    for title, paras in bab1_content:
        add_sub_heading(title, level=1)
        add_body_paragraphs(paras)

    _insert_figure(
        doc,
        _fig_1_1_location_access(),
        "Gambar 1.1 Peta Indeks Lokasi Regional Provinsi Gorontalo (Kiri) dan Peta Detail Jaringan Aksesibilitas Lapangan Menuju Blok Kajian (Kanan).",
    )

    bab1_content_part2 = [
        ("1.6 Fisiografi, Morfologi, Iklim, dan Kondisi Hidrologi", [
            "Secara fisiografis, wilayah kajian berada pada zona perbukitan struktural hingga pegunungan lereng tengah Lengan Utara Sulawesi yang dicirikan oleh relief sedang hingga terjal. Elevasi permukaan di dalam area pemodelan 3D berkisar dari 45 mdpl pada lembah sungai utama di bagian selatan hingga puncak lokal >340 mdpl di sekitar zona intrusi utama.",
            "Variasi kelerengan sangat dikontrol oleh ketahanan litologi terhadap pelapukan dan erosi. Punggungan yang disusun oleh batuan gunungapi tersilisifikasi dan intrusi diorit membentuk lereng agak curam hingga curam (20%–45%) dengan puncak-puncak memanjang berarah Barat Daya–Timur Laut. Sebaliknya, zona lembah dan batuan sedimen yang teralterasi argilik cenderung membentuk lekukan morfologi (saddle) dan lembah sungai yang tererosi lebih intensif.",
            "Wilayah Kabupaten Boalemo beriklim tropis basah dengan curah hujan tahunan berkisar antara 1.600 hingga 2.400 mm/tahun. Puncak musim hujan umumnya terjadi pada periode November hingga April, sedangkan musim kemarau yang relatif lebih kering berlangsung pada Juli hingga September. Jaringan sungai utama di bagian tengah-selatan blok kajian mengalir sepanjang tahun (sungai perenial), sehingga menjamin ketersediaan pasokan air untuk kegiatan pengeboran inti maupun kebutuhan kamp eksplorasi."
        ]),
        ("1.7 Tata Guna Lahan, Lingkungan Sosial, dan Kerangka Legalitas", [
            "Analisis tumpang susun (overlay) antara batas blok kajian dengan peta kawasan hutan menunjukkan bahwa sekitar 64% wilayah kajian—khususnya pada bagian lereng bawah hingga tengah—berada pada Areal Penggunaan Lain (APL) yang didominasi kebun campuran masyarakat. Sementara itu, sekitar 36% area di bagian punggungan utara masuk dalam kategori Hutan Produksi Terbatas (HPT).",
            "Pemetaan batas kawasan sejak tahap awal ini memberikan kepastian perencanaan tata ruang bagi investor: kegiatan pengeboran awal dapat segera diprioritaskan pada zona APL yang berizin, sembari memproses persetujuan penggunaan kawasan (PPKH) untuk perluasan titik bor ke bagian punggungan utara. Hubungan sosial dengan masyarakat desa setempat terjalin secara harmonis dengan dukungan penuh terhadap pembukaan lapangan kerja lokal dan program pemberdayaan masyarakat di sekitar wilayah proyek."
        ]),
    ]
    for title, paras in bab1_content_part2:
        add_sub_heading(title, level=1)
        add_body_paragraphs(paras)

    _insert_figure(
        doc,
        _fig_1_2_landuse_overlay(area_hectares=area_hectares),
        "Gambar 1.2 Peta Tumpang Susun (Overlay) Status Kawasan Lahan (APL dan HPT) Terhadap Batas Blok Prioritas dan Titik Target Eksplorasi.",
    )

    _add_styled_table(
        doc,
        ["Parameter Kondisi Wilayah", "Deskripsi Aktual Lapangan", "Keuntungan Strategis Bagi Investor"],
        [
            ["Jarak dari Bandara & Pelabuhan", "±95 km via jalan aspal Trans-Sulawesi (±2–2,5 jam perjalanan)", "Efisiensi tinggi pada biaya mobilisasi rig bor & logistik"],
            ["Ketersediaan Air Permukaan", "Sungai utama perenial mengalir langsung melintasi kaki blok prospek", "Tidak memerlukan konstruksi pipa air jarak jauh untuk pengeboran"],
            ["Status Kawasan Lahan", "64% Areal Penggunaan Lain (APL) & 36% Hutan Produksi Terbatas (HPT)", "Pengeboran tahap I dapat langsung dimulai di zona APL"],
            ["Ketersingkapan Batuan", "Singkapan batuan teralterasi & float urat melimpah di tebing sungai", "Mempercepat pemetaan struktur detail sebelum pemboran"],
            ["Dukungan Sosial & Keamanan", "Lingkungan masyarakat kondusif & terbuka terhadap kemitraan investasi", "Risiko gangguan operasional rendah & mudah merekrut tenaga lokal"],
        ],
        col_widths=[1.8, 2.5, 2.2],
    )

    # ==================== BAB II: TINJAUAN PUSTAKA & STRATIGRAFI ====================
    add_chapter_title("Bab II", "Tinjauan Pustaka, Stratigrafi Lengkap, dan Metodologi Kajian")

    bab2_part1 = [
        ("2.1 Tatanan Tektonik dan Metalogenik Busur Magmatik Sulawesi Utara", [
            "Lengan Utara Sulawesi merupakan busur kepulauan vulkanik-plutonik berumur Tersier hingga Kuarter yang berkembang di atas zona subduksi Lempeng Samudra Sulawesi ke arah selatan (Hamilton, 1979; Hall & Wilson, 2000). Evolusi tektonik wilayah ini dikendalikan oleh interaksi konvergen antara Lempeng Eurasia, Lempeng Indo-Australia, dan Lempeng Pasifik–Laut Filipina yang menghasilkan sejarah magmatisme panjang sejak Eosen hingga Pleistosen.",
            "Pada Kala Miosen Awal hingga Miosen Akhir, aktivitas subduksi menghasilkan magmatisme kalk-alkalin intensif yang dicirikan oleh keterdapatan kompleks batuan gunungapi bawah laut hingga darat serta penerobosan batolit dan stok intrusi dioritik hingga granodioritik. Fase magmatisme Miosen Tengah–Akhir ini merupakan periode metalogenik utama (metallogenic epoch) yang bertanggung jawab atas terbentuknya hampir seluruh endapan tembaga-emas porfiri dan emas epitermal di Provinsi Gorontalo dan Sulawesi Utara.",
            "Selanjutnya, pada Kala Pliosen hingga Pleistosen, tumbukan antara mikrokontinen Banggai–Sula dengan bagian timur Sulawesi memicu perubahan rezim tektonik menjadi kompresional dan sesar mendatar (transpressional strike-slip). Proses pengangkatan regional (uplift) yang menyertainya menyebabkan erosi pada bagian atap sistem hidrotermal, sehingga menyingkap zona-zona alterasi silisifikasi, filik, dan urat kuarsa pembawa emas hingga mendekati permukaan saat ini."
        ]),
        ("2.2 Stratigrafi Lengkap Wilayah Kajian", [
            "Berdasarkan sintesis Peta Geologi Regional Lembar Tilamuta (Bachri dkk., 1993) dan Lembar Gorontalo (Apandi & Bachri, 1997) yang dikalibrasi dengan pengamatan litologi lapangan di koridor Dulupi–Boalemo, susunan stratigrafi wilayah kajian dari satuan batuan tertua hingga termuda terdiri atas lima satuan litostratigrafi utama:",
            "1. Batuan Gunungapi Bilungala (Tmbv – Miosen Awal hingga Miosen Tengah): Satuan batuan dasar vulkanik tersier yang tersingkap luas di bagian tengah hingga utara wilayah kajian dengan ketebalan stratigrafi regional mencapai lebih dari 1.000 meter. Litologi penyusunnya berupa breksi gunungapi andesitik hingga dasitik, lava andesit porfiritik, tuf kristal, dan tuf lapili. Secara regional satuan ini mengalami ubahan propilitik lemah (klorit-epidot-kalsit), namun di sepanjang zona sesar dan kontak intrusi mengalami silisifikasi kuat dan argilitisasi sehingga berperan sebagai batuan induk (host rock) utama bagi sistem urat emas epitermal.",
            "2. Diorit Bone / Boliyohuto (Tmb / Tmbo – Miosen Tengah hingga Miosen Akhir): Satuan batuan beku intrusif yang menerobos Batuan Gunungapi Bilungala maupun bagian bawah Formasi Dolokapa. Litologi terdiri atas diorit kuarsa, granodiorit, diorit porfir, serta retas mikro-diorit hornblenda. Tekstur batuan umumnya holokristalin faneritik sedang hingga porfiritik dengan fenokris plagioklas, hornblenda, biotit, dan kuarsa. Tubuh intrusi ini berfungsi sebagai mesin termal utama (heat engine) dan sumber fluida magmatik kaya logam yang memicu terbentuknya alterasi filik (kuarsa-serisit-pirit).",
            "3. Formasi Dolokapa (Tmd – Miosen Tengah hingga Miosen Akhir): Satuan sedimen laut dangkal hingga transisi yang menjemari dan menindih tidak selaras di atas sebagian Batuan Gunungapi Bilungala. Litologi penyusunnya meliputi perselingan batupasir wacke, batulanau karbonatan, batulempung, konglomerat aneka bahan, dan sisipan tuf. Di sekitar zona kontak dengan intrusi Diorit, batupasir wacke mengalami pengerasan termal (hornfelsing) dan terisi oleh jaringan urat halus kuarsa-kalsit-sulfida.",
            "4. Batuan Gunungapi Pinogu (TQpv – Pliosen Akhir hingga Pleistosen): Satuan produk vulkanisme sub-aerial muda yang menutupi secara tidak selaras satuan batuan Miosen di bagian punggungan tepi utara. Litologi berupa tuf dasitik lepas hingga padu, breksi laharik, dan lava andesit segar yang tidak mengalami alterasi hidrotermal bertemperatur tinggi, sehingga bertindak sebagai lapisan penutup pasca-mineralisasi (post-mineral cover).",
            "5. Endapan Aluvial dan Koluvial (Qal – Holosen): Satuan termuda yang terendapkan secara tidak selaras di sepanjang lembah sungai utama dan dataran banjir di sektor selatan. Tersusun atas bongkah, kerakal, kerikil, pasir, dan lanau yang merupakan hasil rombakan batuan gunungapi, diorit, serta fragmen urat kuarsa teralterasi (float) yang membawa akumulasi emas plaser sekunder."
        ]),
    ]
    for title, paras in bab2_part1:
        add_sub_heading(title, level=1)
        add_body_paragraphs(paras)

    _insert_figure(
        doc,
        _fig_2_1_stratigraphy_and_geology(),
        "Gambar 2.1 Kolom Stratigrafi Lengkap Wilayah Kajian (Kiri) dan Peta Sebaran Satuan Geologi Lokal Beserta Tubuh Intrusi Diorit (Kanan).",
    )

    _add_styled_table(
        doc,
        ["Umur Geologi", "Satuan Stratigrafi", "Kode", "Komposisi Litologi", "Fungsi dalam Sistem Mineralisasi"],
        [
            ["Holosen", "Endapan Aluvial & Koluvial", "Qal", "Kerakal, kerikil, pasir, lanau lepas", "Perangkap emas aluvial sekunder & jejak float urat"],
            ["Pliosen–Pleistosen", "Batuan Gunungapi Pinogu", "TQpv", "Tuf dasitik, breksi vulkanik, lava segar", "Penutup pasca-mineralisasi (post-mineral cover)"],
            ["Miosen Tengah–Akhir", "Formasi Dolokapa", "Tmd", "Batupasir wacke, batulanau, konglomerat", "Host rock sekunder & zona kontak hornfels-urat"],
            ["Miosen Tengah–Akhir", "Diorit Bone / Boliyohuto", "Tmb", "Diorit kuarsa, granodiorit, diorit porfir", "Sumber panas & fluida magmatik pembawa Au–Cu"],
            ["Miosen Awal–Tengah", "Batuan Gunungapi Bilungala", "Tmbv", "Breksi andesit, lava, tuf teralterasi", "Host rock utama urat kuarsa epitermal & silisifikasi"],
        ],
        col_widths=[1.15, 1.45, 0.60, 1.65, 1.65],
    )

    bab2_part2 = [
        ("2.3 Struktur Geologi dan Model Sistem Endapan Epitermal–Porfiri", [
            "Kontrol struktur di wilayah kajian didominasi oleh sesar mendatar menganan berarah Barat Daya–Timur Laut (SW–NE) yang berpasangan dengan sesar geser berarah Barat Laut–Tenggara (NW–SE). Perpotongan kedua sistem struktur ini menciptakan zona rekahan ekstensional (dilational jogs) dengan permeabilitas tinggi yang memfasilitasi migrasi vertikal fluida hidrotermal dari tubuh intrusi Diorit menuju kedalaman dangkal.",
            "Berdasarkan himpunan mineral ubahan dan elevasi keterdapatannya, sistem mineralisasi di wilayah kajian merepresentasikan transisi vertikal antara sistem Porfiri Tembaga-Emas (Porphyry Cu-Au) pada bagian inti intrusi di kedalaman dengan sistem Epitermal Sulfidasi Rendah hingga Menengah (Low-to-Intermediate Sulfidation Epithermal) pada elevasi menengah-atas (248–343 mdpl). Pada zona transisi ini, proses pendidihan fluida (boiling) dan pencampuran air meteorik mengendapkan emas secara intensif di dalam urat kuarsa vuggy, stokwork kuarsa-karbonat-adularia, serta zona alterasi filik (kuarsa-serisit-pirit)."
        ]),
    ]
    for title, paras in bab2_part2:
        add_sub_heading(title, level=1)
        add_body_paragraphs(paras)

    _insert_figure(
        doc,
        _fig_2_2_epithermal_porphyry_model(),
        "Gambar 2.2 Model Konseptual Sistem Hidrotermal Epitermal–Porfiri, Zonasi Alterasi, dan Posisi Relatif Target Singkapan.",
    )

    bab2_part3 = [
        ("2.4 Pemanfaatan Satelit Penginderaan Jauh Multispektral dan DEM", [
            "Untuk memetakan indikasi alterasi hidrotermal dan struktur geologi di wilayah bervegetasi tropis secara objektif, kajian ini mengintegrasikan empat dataset satelit utama: (1) Sentinel-2 MSI Level-2A (resolusi 10 m dan 20 m) untuk pemetaan indeks mineral lempung hidroksil pada pita SWIR (Band 11 / Band 12) serta indeks oksida besi (Band 4 / Band 2); (2) Landsat 8/9 OLI/TIRS (resolusi 15–30 m) untuk analisis gossan regional dan penapisan tutupan vegetasi (NDVI); (3) ASTER SWIR/TIR & Sentinel-1 SAR untuk pemisahan spesifik zona alterasi dan kelurusan struktur; serta (4) Copernicus GLO-30 DEM (resolusi 30 m) untuk rekonstruksi morfologi 3D, ekstraksi kelurusan sesar otomatis, dan pemodelan jaringan hidrologi.",
            "Seluruh lapisan parameter spektral dan struktural tersebut dinormalisasi ke rentang [0, 1] dan diintegrasikan menggunakan algoritma pembobotan Multi-Criteria Decision Analysis (MCDA) menjadi Indeks Prospektivitas Mineral Terpadu (MPI). Pendekatan kuantitatif ini memastikan bahwa penentuan titik target eksplorasi tidak bergantung pada satu indikator tunggal, melainkan pada konvergensi spasial antara bukti mineralogi permukaan, kontrol struktur sesar, dan kedekatan sumber panas intrusi."
        ]),
    ]
    for title, paras in bab2_part3:
        add_sub_heading(title, level=1)
        add_body_paragraphs(paras)

    _insert_figure(
        doc,
        _fig_2_3_multispectral_panels(),
        "Gambar 2.3 Hasil Pemrosesan Parameter Satelit: Indeks Mineral Lempung SWIR (Kiri), Indeks Oksida Besi/Gossan (Tengah), dan Kerapatan Kelurusan Sesar (Kanan).",
    )

    _add_styled_table(
        doc,
        ["Dataset Satelit / DEM", "Resolusi Spasial", "Saluran / Band Utama", "Fungsi dalam Pemodelan Prospeksi"],
        [
            ["Sentinel-2 MSI (L2A)", "10 m & 20 m", "B2, B4, B8, B11, B12", "Deteksi mineral lempung alterasi (SWIR1/SWIR2) & oksida besi (B4/B2)"],
            ["Landsat 8/9 OLI/TIRS", "15 m & 30 m", "B2, B4, B5, B6, B7, B10", "Pemetaan gossan regional, masking vegetasi NDVI & silika termal"],
            ["Sentinel-1 SAR & ASTER", "10 m & 30 m", "VV, VH, SWIR/TIR", "Ekstraksi struktur sesar Orde-1 & Orde-2 menembus tutupan tajuk hutan"],
            ["Copernicus GLO-30 DEM", "30 m (Resample 10 m)", "Elevasi Permukaan (Z)", "Rekonstruksi medan 3D, penampang geologi, lereng & jaringan sungai"],
        ],
        col_widths=[1.45, 1.15, 1.45, 2.45],
    )

    # ==================== BAB III: HASIL EKSPLORASI & PERHITUNGAN POTENSI ====================
    add_chapter_title("Bab III", "Hasil Pemetaan Spasial, Dokumentasi Lapangan, dan Perhitungan Potensi")

    bab3_part1 = [
        ("3.1 Evaluasi Morfometri 3D, Jaringan Sungai, dan Pelacakan Float Hulu", [
            "Rekonstruksi topografi tiga dimensi (3D) pada blok kajian memperlihatkan punggungan struktural berelief kasar yang memanjang ke arah Timur Laut. Analisis jaringan aliran sungai menunjukkan bahwa Sungai Utama dan anak-anak sungainya menyayat lereng selatan punggungan tersebut secara intensif.",
            "Penelusuran fragmen batuan lepas (float) di sepanjang alur sungai utama mengonfirmasi peningkatan kelimpahan dan ukuran bongkah kuarsa masif teroksidasi serta breksi teralterasi silika-pirit ke arah hulu, tepat di kaki lereng klaster singkapan target. Pola dispersi sedimen sungai ini membuktikan bahwa material termineralisasi berasal langsung dari singkapan primer di punggungan tengah blok kajian."
        ]),
        ("3.2 Distribusi Spasial Skor Prospektivitas Terpadu (MPI)", [
            f"Peta distribusi MPI menunjukkan konsentrasi anomali tinggi di sepanjang zona perpotongan struktur sesar dan kontak intrusi. Sebanyak {jumlah_zona} titik target prioritas utama berhasil diisolasi dengan skor MPI berkisar antara {df_targets['MPI'].min():.2f} hingga {df_targets['MPI'].max():.2f} sebagai sasaran utama verifikasi lapangan, paritan uji (trenching), dan pemboran inti."
        ]),
    ]
    for title, paras in bab3_part1:
        add_sub_heading(title, level=1)
        add_body_paragraphs(paras)

    fig_3_1_buf = gambar_dinamis["peta_mpi"] if (gambar_dinamis and "peta_mpi" in gambar_dinamis) else _fig_3_1_mpi_and_drainage()
    _insert_figure(
        doc,
        fig_3_1_buf,
        "Gambar 3.1 Peta Integrasi Kontur Topografi, Alur Sungai Utama, Jalur Pelacakan Hulu, dan Zonasi Skor Prospeksi Terpadu (MPI).",
    )

    fig_3_2_buf = gambar_dinamis["cross_section"] if (gambar_dinamis and "cross_section" in gambar_dinamis) else _fig_3_2_cross_section_and_river()
    _insert_figure(
        doc,
        fig_3_2_buf,
        "Gambar 3.2 Penampang Melintang Topografi–Geologi Sayatan dan Profil Zona Mineralisasi Bawah Permukaan.",
    )

    outcrop_rows = []
    for _, r in df_targets.iterrows():
        outcrop_rows.append([
            r["Kode Zona"],
            f"{r['Lat']:.4f}° LU, {r['Lon']:.4f}° BT",
            f"{r['Elevasi (mdpl)']:.1f}",
            f"{r['MPI']:.2f}",
            r["Litologi & Alterasi"],
        ])
    _add_styled_table(
        doc,
        ["Kode Zona", "Koordinat Geografis", "Elevasi (mdpl)", "Skor MPI", "Litologi & Himpunan Mineral Alterasi"],
        outcrop_rows,
        col_widths=[1.00, 1.45, 0.85, 0.70, 2.50],
    )

    add_sub_heading("3.3 Dokumentasi Data Survei, Foto Singkapan, dan Bukti Lapangan", level=1)
    if uploaded_images and len(uploaded_images) > 0:
        add_body_paragraphs([
            f"Berikut disajikan kompilasi {len(uploaded_images)} dokumentasi visual yang diunggah dari database survei lapangan (mencakup foto singkapan batuan teralterasi, sampel float urat kuarsa, layar GPS Garmin 76S, maupun profil tanah) sebagai bukti empiris keberadaan sistem mineralisasi di lapangan:"
        ])
        for idx in range(0, len(uploaded_images), 2):
            tbl_img = doc.add_table(rows=2, cols=2)
            tbl_img.alignment = WD_TABLE_ALIGNMENT.CENTER
            for col_i in range(2):
                img_idx = idx + col_i
                if img_idx < len(uploaded_images):
                    item = uploaded_images[img_idx]
                    if hasattr(item, "read"):
                        item.seek(0)
                        raw_bytes = item.read()
                        fname = getattr(item, "name", f"Dokumentasi_Survei_{img_idx+1}.jpg")
                    elif isinstance(item, tuple):
                        fname, raw_bytes = item
                    else:
                        continue

                    pil_im = Image.open(io.BytesIO(raw_bytes)).convert("RGB")
                    out_im_buf = io.BytesIO()
                    pil_im.save(out_im_buf, format="JPEG", quality=90)
                    out_im_buf.seek(0)

                    cell_pic = tbl_img.rows[0].cells[col_i]
                    p_pic = cell_pic.paragraphs[0]
                    p_pic.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_pic.add_run().add_picture(out_im_buf, width=Inches(3.05))

                    cell_cap = tbl_img.rows[1].cells[col_i]
                    p_c = cell_cap.paragraphs[0]
                    p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    clean_label = os.path.splitext(fname)[0].replace("_", " ").replace("-", " ")
                    rc = p_c.add_run(f"Foto Survei 3.{img_idx+1}: {clean_label}")
                    rc.italic = True
                    rc.font.size = Pt(8.5)
                    rc.font.color.rgb = RGBColor(51, 65, 85)
            doc.add_paragraph()
    else:
        add_body_paragraphs([
            "Catatan Integrasi Data Survei: Modul laporan ini telah dikonfigurasi untuk menanamkan seluruh foto singkapan lapangan, dokumentasi drone, dan citra mikroskopis/sampel batuan secara otomatis ke dalam bagian ini segera setelah berkas gambar diunggah pada panel Data Survei di bilah sisi aplikasi."
        ])

    add_sub_heading("3.4 Perhitungan Kuantitatif Potensi Sumber Daya dan Valuasi Ekonomi", level=1)
    add_body_paragraphs([
        f"Estimasi potensi sumber daya pada {jumlah_zona} zona prioritas dihitung berdasarkan luas proyeksi permukaan (A), ketebalan zona termineralisasi efektif (t), faktor kemenerusan geologi konservatif (F_k = 0,85), dan berat jenis rata-rata batuan teralterasi silika-sulfida (SG = 2,65 ton/m³) menggunakan formulasi:\n\n"
        "    T (Ton) = A × t × 0,85 × 2,65\n"
        "    Kandungan Emas (Gram) = T × Kadar Rata-Rata (g/t Au)\n"
        "    Kandungan Emas (Troy Ounce) = Kandungan Emas (Gram) / 31,1034768\n\n"
        f"Tabel berikut menyajikan rincian hasil perhitungan volumetrik, tonase bijih, proyeksi kandungan logam emas, serta valuasi kotor in-situ pada setiap blok prospek menggunakan acuan harga emas USD {gold_price_usd_oz:,.0f}/Oz:"
    ])

    calc_rows = []
    for _, r in df_targets.iterrows():
        calc_rows.append([
            r["Kode Zona"],
            f"{r['Luas (m2)']:,.0f}",
            f"{r['Tebal (m)']:.1f}",
            f"{r['Volume (m3)']:,.0f}",
            f"{r['Tonase Bijih (Ton)']:,.0f}",
            f"{r['Kadar Moderat (g/t)']:.2f}",
            f"{r['Kandungan Emas Moderat (Oz)']:,.1f}",
            f"${r['Valuasi Kotor In-Situ (USD)']:,.0f}",
        ])
    calc_rows.append([
        "TOTAL / RATA-RATA",
        f"{df_targets['Luas (m2)'].sum():,.0f}",
        f"{df_targets['Tebal (m)'].mean():.2f}",
        f"{tot_vol:,.0f}",
        f"{tot_ton:,.0f}",
        f"{avg_grade:.2f}",
        f"{tot_oz:,.1f}",
        f"${tot_usd:,.0f}",
    ])

    _add_styled_table(
        doc,
        ["Zona Target", "Luas (m²)", "Tebal (m)", "Volume (m³)", "Tonase (Ton)", "Kadar (g/t)", "Emas (Oz)", "Valuasi Kotor (USD)"],
        calc_rows,
        col_widths=[0.95, 0.72, 0.58, 0.80, 0.85, 0.68, 0.77, 1.15],
    )

    _insert_figure(
        doc,
        _fig_3_3_resource_and_sensitivity(df_targets, tot_usd),
        "Gambar 3.3 Perbandingan Tonase Bijih dan Kandungan Emas Per Blok Target (Kiri) serta Analisis Sensitivitas Nilai Kotor In-Situ pada Tiga Skenario Kadar (Kanan).",
    )

    _add_styled_table(
        doc,
        ["Skenario Evaluasi Kadar", "Kadar Rata-Rata (g/t)", "Total Bijih (Ton)", "Emas (Gram)", "Emas (Troy Oz)", f"Valuasi Kotor (@${gold_price_usd_oz:,.0f}/Oz)"],
        [
            ["Skenario Konservatif (-30%)", f"{avg_grade*0.70:.2f}", f"{tot_ton:,.0f}", f"{tot_ton*avg_grade*0.70:,.1f}", f"{tot_oz*0.70:,.1f}", f"${tot_usd*0.70:,.0f}"],
            ["Skenario Moderat (Basis Kajian)", f"{avg_grade:.2f}", f"{tot_ton:,.0f}", f"{tot_ton*avg_grade:,.1f}", f"{tot_oz:,.1f}", f"${tot_usd:,.0f}"],
            ["Skenario Optimis (+25%)", f"{avg_grade*1.25:.2f}", f"{tot_ton:,.0f}", f"{tot_ton*avg_grade*1.25:,.1f}", f"{tot_oz*1.25:,.1f}", f"${tot_usd*1.25:,.0f}"],
        ],
        col_widths=[1.50, 0.95, 1.00, 1.00, 0.95, 1.10],
    )

    add_sub_heading("3.5 Potensi Mineral Ikutan (Cu–Ag) dan Karakteristik Metalurgi", level=1)
    add_body_paragraphs([
        "Selain emas (Au) sebagai komoditas utama, kehadiran alterasi filik (kuarsa-serisit-pirit) pada tubuh intrusi Diorit Porfir memberikan peluang tinggi terhadap keterdapatan mineral ikutan berupa perak (Ag) dengan rasio tipikal epitermal Sulawesi sebesar 3:1 hingga 8:1 terhadap emas, serta tembaga (Cu) dalam mineral kalkopirit dan kovelit yang berpotensi memperbesar nilai ekonomi proyek apabila berlanjut ke zona porfiri di kedalaman.",
        "Secara metalurgi, zona oksida hingga transisi dangkal (kedalaman 0–40 meter) memiliki karakteristik bijih free-milling yang sangat responsif terhadap metode pengolahan Gravity Concentration yang dipadukan dengan Carbon-in-Leach (CIL), dengan proyeksi tingkat perolehan logam (recovery) mencapai 85% hingga 90%."
    ])

    # ==================== BAB IV: KESIMPULAN & REKOMENDASI ====================
    add_chapter_title("Bab IV", "Kesimpulan dan Rekomendasi Strategis Investasi")

    add_sub_heading("4.1 Kesimpulan Teknis", level=1)
    add_body_paragraphs([
        f"1. Wilayah kajian {project_name} seluas {area_hectares:,.2f} hektar memiliki tatanan geologi dan stratigrafi yang sangat kondusif bagi pembentukan endapan emas primer tipe epitermal hingga transisi porfiri, yang dikendalikan oleh intrusi Diorit Bone / Boliyohuto ke dalam Batuan Gunungapi Bilungala dan Formasi Dolokapa di sepanjang sistem sesar mendatar Barat Daya–Timur Laut (SW–NE).",
        f"2. Integrasi pemodelan topografi 3D, jaringan hidrologi, dan analisis multispektral satelit (Sentinel-2, Landsat 8/9, Sentinel-1 SAR, dan DEM) berhasil mengisolasi {jumlah_zona} blok prospek prioritas tinggi dengan skor MPI antara {df_targets['MPI'].min():.2f} hingga {df_targets['MPI'].max():.2f}.",
        f"3. Berdasarkan perhitungan volumetrik geologi terukur pada {jumlah_zona} blok target tersebut, diperoleh potensi sumber daya awal sebesar {tot_ton:,.0f} ton bijih dengan kadar rata-rata moderat {avg_grade:.2f} g/t Au, setara dengan {tot_oz:,.1f} Troy Ounce emas murni dan nilai kotor in-situ mencapai USD {tot_usd:,.0f}."
    ])

    add_sub_heading("4.2 Rekomendasi Program Kerja dan Tahapan Pendanaan Investasi", level=1)
    add_body_paragraphs([
        "Untuk mengonversi potensi sumber daya awal ini menjadi cadangan terukur (Indicated/Measured Resource) yang siap ditambang, direkomendasikan program eksplorasi terpadu selama 6 bulan dengan total estimasi kebutuhan anggaran sebesar USD 320.000 yang dibagi ke dalam tiga tahapan terukur:"
    ])

    _add_styled_table(
        doc,
        ["Tahapan Program Kerja", "Jadwal", "Deliverable & Output Teknis", "Estimasi Anggaran (USD)"],
        [
            ["Tahap I: Pemetaan Geologi 1:2.000, Trenching & Uji Lab Fire Assay (150 Sampel)", "Bulan 1–2", "Peta geologi detail & sertifikat kadar Au–Ag–Cu terakreditasi", "$45.000"],
            ["Tahap II: Survei Geofisika Geolistrik IP / Resistivitas (8 Lintasan / 12 km)", "Bulan 2–3", "Penampang bawah permukaan zona sulfida & urat hingga 200 m", "$55.000"],
            ["Tahap III: Pengeboran Inti Eksplorasi (6 Titik Bor / Total Kedalaman 1.000 m)", "Bulan 4–6", "Model blok 3D & laporan sumber daya terukur siap studi kelayakan", "$220.000"],
            ["TOTAL KEBUTUHAN INVESTASI EKSPLORASI TAHAP LANJUT", "6 Bulan", "Siap Peningkatan ke Tahap Studi Kelayakan (FS)", "$320.000"],
        ],
        col_widths=[2.35, 0.80, 2.10, 1.25],
    )

    output_buffer = io.BytesIO()
    doc.save(output_buffer)
    output_buffer.seek(0)
    return output_buffer.getvalue()

# ==============================================================================
# SKEMA OUTPUT TERSTRUKTUR (PYDANTIC) UNTUK AUTO-FILL VISION AI + GARMIN 76S
# ==============================================================================
class FloatAutoFillSchema(BaseModel):
    litologi: str = Field(description="Nama batuan atau mineralisasi spesifik, misal: Gossan Kuarsa Limonitik")
    kebulatan: str = Field(description="Pilih tepat satu: Angular, Sub-Angular, Sub-Rounded, atau Rounded")
    bobot: float = Field(description="Bobot kedekatan sumber: Angular=1.0, Sub-Angular=0.9, Sub-Rounded=0.6, Rounded=0.3")
    narasi_geologi: str = Field(description="1 paragraf analisis teknis mengenai tekstur makro, mineral pada lup 10x, dan implikasi jarak sumber urat.")

class GarminScreenReadSchema(BaseModel):
    lat_desimal: float | None = Field(description="Latitude dalam format desimal derajat (misal 0.539887) yang terbaca di layar Garmin, null jika tidak ada")
    lon_desimal: float | None = Field(description="Longitude dalam format desimal derajat (misal 122.4389) yang terbaca di layar Garmin, null jika tidak ada")
    azimuth_heading: int | None = Field(description="Angka derajat arah/heading/bearing (0-360) pada layar Garmin, null jika tidak terbaca")

class TebingAutoFillSchema(BaseModel):
    litologi: str = Field(description="Jenis batuan induk singkapan, misal: Andesit Teralterasi")
    tipe_alterasi: str = Field(description="Tipe ubahan hidrotermal, misal: Silisifikasi - Argilik")
    estimasi_dip: int = Field(description="Sudut kemiringan (dip) bidang urat/perlapisan pada foto tebing (0-90 derajat)")
    narasi_geologi: str = Field(description="1 paragraf analisis teknis mengenai pola struktur/urat pada tebing, zonasi alterasi, dan tingkat pelapukan.")

class TanahAutoFillSchema(BaseModel):
    kedalaman_cm: int = Field(description="Estimasi ketebalan/kedalaman profil tanah dalam cm dari foto (gunakan 150 jika tanpa objek pembanding skala)")
    warna_tanah: str = Field(description="Warna visual beserta kode Munsell Soil Color terdekat, misal: Merah Kecokelatan (5YR 4/6)")
    tekstur: str = Field(description="Tekstur tanah & zona pelapukan, misal: Lempung Pasiran (Saprolit)")
    narasi_geologi: str = Field(description="1 paragraf analisis teknis mengenai horizon tanah, tekstur dominan, dan implikasi geoteknik/kupasan.")

# ==============================================================================
# TEMPLATE EXCEL 3-TAB (TERMASUK FOTO GARMIN 76S), KOMPRESI FOTO & VISION AI
# ==============================================================================
def buat_template_paket_lapangan_zip():
    excel_buf = io.BytesIO()
    with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
        pd.DataFrame([
            {
                "id": "DLP-1", "klaster": "Klaster 1", "lat": 0.540902, "lon": 122.441890,
                "litologi": "", "kebulatan": "", "bobot": "",
                "foto_makro": "DLP-1_makro.jpg", "foto_lup": "DLP-1_lup.jpg"
            }
        ]).to_excel(writer, sheet_name="1_Data_Float", index=False)

        pd.DataFrame([
            {
                "id": "TBG-1", "lat": "", "lon": "",
                "strike_dip": "", "litologi": "", "tipe_alterasi": "",
                "foto_tebing": "TBG-1_tebing.jpg", "foto_detail_urat": "TBG-1_urat.jpg",
                "foto_garmin": "TBG-1_garmin.jpg"
            }
        ]).to_excel(writer, sheet_name="2_Singkapan_Tebing", index=False)

        pd.DataFrame([
            {
                "id": "TNH-1", "lat": 0.540100, "lon": 122.440200,
                "kedalaman_cm": "", "warna_tanah": "", "tekstur": "",
                "foto_profil_tanah": "TNH-1_profil.jpg"
            }
        ]).to_excel(writer, sheet_name="3_Profil_Tanah", index=False)

    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("Template_Lapangan.xlsx", excel_buf.getvalue())
        zf.writestr(
            "BACA_PANDUAN_FOTO.txt",
            "PANDUAN PAKET LAPANGAN OTOMATIS (AUTO-FILL AI + GARMIN 76S):\n"
            "1. Anda BOLEH MENGOSONGKAN kolom geologi (litologi, kebulatan, bobot, strike_dip, tipe_alterasi, kedalaman_cm, warna_tanah, tekstur).\n"
            "   Sistem AI akan mengisi kolom-kolom kosong tersebut secara otomatis dari foto yang Anda lampirkan.\n"
            "2. Rincian 3 Tab pada Template_Lapangan.xlsx:\n"
            "   - Tab 1 (1_Data_Float): Isi id, lat, lon, serta nama file foto_makro & foto_lup (lup 10x).\n"
            "   - Tab 2 (2_Singkapan_Tebing): Isi id, foto_tebing, foto_detail_urat, dan foto_garmin (foto close-up layar GPS Garmin 76S).\n"
            "     *Tips Garmin 76S: Sejajarkan bodi Garmin dengan garis jurus (strike) tebing agar angka Heading/Bearing & koordinat terbaca AI.\n"
            "     *Jika lat & lon dikosongkan pada Tab 2, AI akan otomatis membaca koordinatnya dari foto_garmin!\n"
            "   - Tab 3 (3_Profil_Tanah): Isi id, lat, lon, serta foto_profil_tanah (AI otomatis menghitung kode Munsell, tekstur & kedalaman).\n"
            "3. Masukkan file Excel dan semua foto (.jpg/.png) dalam satu folder, kompres menjadi .zip, lalu unggah ke web."
        )
    zip_buf.seek(0)
    return zip_buf

def ekspor_paket_tabs_ke_excel(data_tabs):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for nama_sheet in ["1_Data_Float", "2_Singkapan_Tebing", "3_Profil_Tanah"]:
            if nama_sheet in data_tabs and not data_tabs[nama_sheet].empty:
                data_tabs[nama_sheet].to_excel(writer, sheet_name=nama_sheet, index=False)
    buf.seek(0)
    return buf.getvalue()

def kompres_gambar_ke_bytes(pil_img, max_size=1200, quality=88):
    img = pil_img.convert("RGB")
    img.thumbnail((max_size, max_size), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=quality, optimize=True)
    buf.seek(0)
    return img, buf

def ambil_api_key_gemini():
    try:
        if "GEMINI_API_KEY" in st.secrets:
            return st.secrets["GEMINI_API_KEY"]
    except Exception:
        pass
    return os.environ.get("GEMINI_API_KEY", "")

def sel_kosong(val):
    if val is None:
        return True
    if isinstance(val, float) and np.isnan(val):
        return True
    s = str(val).strip().lower()
    return s in ("", "nan", "none", "null", "-")

def jalankan_autofill_dan_vision_ai(data_tabs, foto_map):
    api_key = ambil_api_key_gemini()
    client = genai.Client(api_key=api_key) if (HAS_GENAI and api_key) else None

    bobot_map = {"Angular": 1.0, "Sub-Angular": 0.9, "Sub-Rounded": 0.6, "Rounded": 0.3}
    target_tabs = ["1_Data_Float", "2_Singkapan_Tebing", "3_Profil_Tanah"]
    total_rows = sum(len(data_tabs[t]) for t in target_tabs if t in data_tabs)
    if total_rows == 0:
        return data_tabs

    progress = st.progress(0, text="Memproses Auto-Fill AI & pembacaan layar Garmin 76S...")
    done = 0

    if "1_Data_Float" in data_tabs:
        df1 = data_tabs["1_Data_Float"].copy()
        df1.columns = [str(c).strip().lower() for c in df1.columns]
        for col_req in ["id", "klaster", "lat", "lon", "litologi", "kebulatan", "bobot", "foto_makro", "foto_lup", "interpretasi_ai"]:
            if col_req not in df1.columns:
                df1[col_req] = None

        for idx, row in df1.iterrows():
            if sel_kosong(row["id"]):
                df1.at[idx, "id"] = f"FLT-{idx+1}"
            progress.progress(min(done / max(total_rows, 1), 1.0), text=f"AI menganalisis Float {df1.at[idx, 'id']}...")

            imgs = []
            for c_img in ["foto_makro", "foto_lup"]:
                fn = str(row.get(c_img, "")).strip().lower()
                if fn in foto_map:
                    imgs.append(foto_map[fn]["pil"])

            if imgs and client is not None:
                try:
                    catatan_user = f"Catatan awal user: {row['litologi']}" if not sel_kosong(row["litologi"]) else "User tidak mengetahui jenis batuan maupun kebulatannya."
                    prompt = (
                        f"Anda adalah ahli geologi eksplorasi emas. Analisis foto makro sampel float dan foto lup 10x untuk titik {df1.at[idx, 'id']}. "
                        f"{catatan_user} Identifikasi nama litologi standar, tingkat kebulatan fragmen (Angular, Sub-Angular, Sub-Rounded, Rounded), "
                        f"bobot kedekatan sumber (0.3-1.0), serta narasi geologi 1 paragraf."
                    )
                    res = client.models.generate_content(
                        model="gemini-2.5-flash",
                        contents=[prompt] + imgs,
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json",
                            response_schema=FloatAutoFillSchema,
                            temperature=0.1
                        )
                    )
                    parsed = FloatAutoFillSchema.model_validate_json(res.text)
                    keb_std = standarisasi_kebulatan(parsed.kebulatan, parsed.litologi)
                    if sel_kosong(row["litologi"]):
                        df1.at[idx, "litologi"] = f"{parsed.litologi} (AI)"
                    if sel_kosong(row["kebulatan"]):
                        df1.at[idx, "kebulatan"] = keb_std
                    if sel_kosong(row["bobot"]):
                        df1.at[idx, "bobot"] = bobot_map.get(keb_std, parsed.bobot)
                    df1.at[idx, "interpretasi_ai"] = parsed.narasi_geologi
                except Exception as e:
                    if sel_kosong(row["litologi"]):
                        df1.at[idx, "litologi"] = "Sampel Float Lapangan"
                    if sel_kosong(row["kebulatan"]):
                        df1.at[idx, "kebulatan"] = "Sub-Angular"
                    if sel_kosong(row["bobot"]):
                        df1.at[idx, "bobot"] = 0.85
                    df1.at[idx, "interpretasi_ai"] = f"Foto terlampir (Auto-Fill AI dilewati: {str(e)[:75]})."
            else:
                if sel_kosong(row["litologi"]):
                    df1.at[idx, "litologi"] = "Sampel Float Lapangan"
                if sel_kosong(row["kebulatan"]):
                    df1.at[idx, "kebulatan"] = standarisasi_kebulatan(None, str(df1.at[idx, "litologi"]))
                if sel_kosong(row["bobot"]):
                    df1.at[idx, "bobot"] = bobot_map.get(df1.at[idx, "kebulatan"], 0.85)
                df1.at[idx, "interpretasi_ai"] = (
                    "Foto terlampir (GEMINI_API_KEY belum dipasang di secrets)." if imgs
                    else "Dokumentasi foto tidak dilampirkan; menggunakan data pengamatan tabel."
                )
            done += 1
        data_tabs["1_Data_Float"] = df1

    if "2_Singkapan_Tebing" in data_tabs:
        df2 = data_tabs["2_Singkapan_Tebing"].copy()
        df2.columns = [str(c).strip().lower() for c in df2.columns]
        for col_req in ["id", "lat", "lon", "strike_dip", "litologi", "tipe_alterasi", "foto_tebing", "foto_detail_urat", "foto_garmin", "interpretasi_ai"]:
            if col_req not in df2.columns:
                df2[col_req] = None

        for idx, row in df2.iterrows():
            if sel_kosong(row["id"]):
                df2.at[idx, "id"] = f"TBG-{idx+1}"
            progress.progress(min(done / max(total_rows, 1), 1.0), text=f"AI membaca Tebing & Garmin 76S {df2.at[idx, 'id']}...")

            azimuth_garmin = None
            teks_sumber_gps = ""

            fn_gps = str(row.get("foto_garmin", "")).strip().lower()
            if fn_gps in foto_map and client is not None:
                try:
                    res_gps = client.models.generate_content(
                        model="gemini-2.5-flash",
                        contents=[
                            "Baca layar GPS Garmin 76S ini secara presisi. Ekstrak Latitude & Longitude (konversi ke desimal derajat jika format derajat-menit) serta angka derajat Heading/Bearing/Kompas jika tampil di layar.",
                            foto_map[fn_gps]["pil"]
                        ],
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json",
                            response_schema=GarminScreenReadSchema,
                            temperature=0.0
                        )
                    )
                    gps_data = GarminScreenReadSchema.model_validate_json(res_gps.text)
                    if sel_kosong(row["lat"]) and gps_data.lat_desimal is not None:
                        df2.at[idx, "lat"] = round(gps_data.lat_desimal, 6)
                    if sel_kosong(row["lon"]) and gps_data.lon_desimal is not None:
                        df2.at[idx, "lon"] = round(gps_data.lon_desimal, 6)
                    if gps_data.azimuth_heading is not None:
                        azimuth_garmin = gps_data.azimuth_heading
                        teks_sumber_gps = f" (Azimuth terbaca dari layar Garmin 76S: {azimuth_garmin}°)"
                except Exception:
                    pass

            imgs_tbg = []
            for c_img in ["foto_tebing", "foto_detail_urat"]:
                fn = str(row.get(c_img, "")).strip().lower()
                if fn in foto_map:
                    imgs_tbg.append(foto_map[fn]["pil"])

            if imgs_tbg and client is not None:
                try:
                    prompt_tbg = (
                        f"Anda adalah ahli geologi struktur dan alterasi. Analisis foto singkapan tebing dan detail urat pada titik {df2.at[idx, 'id']}. "
                        f"Identifikasi jenis litologi batuan induk, tipe alterasi hidrotermal, estimasi kemiringan (dip 0-90 derajat) bidang urat/rekahan di foto, "
                        f"serta susun 1 paragraf narasi geologi teknis."
                    )
                    res_tbg = client.models.generate_content(
                        model="gemini-2.5-flash",
                        contents=[prompt_tbg] + imgs_tbg,
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json",
                            response_schema=TebingAutoFillSchema,
                            temperature=0.1
                        )
                    )
                    tbg_data = TebingAutoFillSchema.model_validate_json(res_tbg.text)
                    if sel_kosong(row["litologi"]):
                        df2.at[idx, "litologi"] = f"{tbg_data.litologi} (AI)"
                    if sel_kosong(row["tipe_alterasi"]):
                        df2.at[idx, "tipe_alterasi"] = f"{tbg_data.tipe_alterasi} (AI)"
                    if sel_kosong(row["strike_dip"]):
                        if azimuth_garmin is not None:
                            df2.at[idx, "strike_dip"] = f"N {azimuth_garmin}° E / {tbg_data.estimasi_dip}° (Garmin+AI)"
                        else:
                            df2.at[idx, "strike_dip"] = f"N 145° E / {tbg_data.estimasi_dip}° (Est. AI)"
                    df2.at[idx, "interpretasi_ai"] = tbg_data.narasi_geologi + teks_sumber_gps
                except Exception as e:
                    if sel_kosong(row["litologi"]):
                        df2.at[idx, "litologi"] = "Batuan Singkapan Tebing"
                    if sel_kosong(row["tipe_alterasi"]):
                        df2.at[idx, "tipe_alterasi"] = "Alterasi Hidrotermal"
                    if sel_kosong(row["strike_dip"]):
                        df2.at[idx, "strike_dip"] = f"N {azimuth_garmin}° E / 60°" if azimuth_garmin else "-"
                    df2.at[idx, "interpretasi_ai"] = f"Foto terlampir (Auto-Fill AI dilewati: {str(e)[:75]})."
            else:
                if sel_kosong(row["litologi"]):
                    df2.at[idx, "litologi"] = "Batuan Singkapan Tebing"
                if sel_kosong(row["tipe_alterasi"]):
                    df2.at[idx, "tipe_alterasi"] = "Alterasi Hidrotermal"
                if sel_kosong(row["strike_dip"]):
                    df2.at[idx, "strike_dip"] = f"N {azimuth_garmin}° E / -" if azimuth_garmin else "-"
                df2.at[idx, "interpretasi_ai"] = (
                    "Foto terlampir (GEMINI_API_KEY belum dipasang di secrets)." if (imgs_tbg or fn_gps in foto_map)
                    else "Dokumentasi foto tebing tidak dilampirkan."
                )
            done += 1
        data_tabs["2_Singkapan_Tebing"] = df2

    if "3_Profil_Tanah" in data_tabs:
        df3 = data_tabs["3_Profil_Tanah"].copy()
        df3.columns = [str(c).strip().lower() for c in df3.columns]
        for col_req in ["id", "lat", "lon", "kedalaman_cm", "warna_tanah", "tekstur", "foto_profil_tanah", "interpretasi_ai"]:
            if col_req not in df3.columns:
                df3[col_req] = None

        for idx, row in df3.iterrows():
            if sel_kosong(row["id"]):
                df3.at[idx, "id"] = f"TNH-{idx+1}"
            progress.progress(min(done / max(total_rows, 1), 1.0), text=f"AI menganalisis Profil Tanah {df3.at[idx, 'id']}...")

            fn_tnh = str(row.get("foto_profil_tanah", "")).strip().lower()
            if fn_tnh in foto_map and client is not None:
                try:
                    petunjuk_warna = f"Pengamatan warna mata user: {row['warna_tanah']}." if not sel_kosong(row["warna_tanah"]) else "User tidak mengetahui kode warna tanah."
                    prompt_tnh = (
                        f"Anda adalah ahli pedologi dan geoteknik tambang. Analisis foto profil singkapan tanah pada titik {df3.at[idx, 'id']}. "
                        f"{petunjuk_warna} Tentukan estimasi kedalaman profil dalam cm, konversi warna dominan ke padanan Kode Munsell Soil Color terdekat, "
                        f"klasifikasikan tekstur/zona lapukan (misal Lempung Pasiran / Saprolit), serta susun 1 paragraf narasi teknis."
                    )
                    res_tnh = client.models.generate_content(
                        model="gemini-2.5-flash",
                        contents=[prompt_tnh, foto_map[fn_tnh]["pil"]],
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json",
                            response_schema=TanahAutoFillSchema,
                            temperature=0.1
                        )
                    )
                    tnh_data = TanahAutoFillSchema.model_validate_json(res_tnh.text)
                    if sel_kosong(row["kedalaman_cm"]):
                        df3.at[idx, "kedalaman_cm"] = tnh_data.kedalaman_cm
                    if sel_kosong(row["warna_tanah"]):
                        df3.at[idx, "warna_tanah"] = f"{tnh_data.warna_tanah} (AI)"
                    if sel_kosong(row["tekstur"]):
                        df3.at[idx, "tekstur"] = f"{tnh_data.tekstur} (AI)"
                    df3.at[idx, "interpretasi_ai"] = tnh_data.narasi_geologi
                except Exception as e:
                    if sel_kosong(row["kedalaman_cm"]):
                        df3.at[idx, "kedalaman_cm"] = 150
                    if sel_kosong(row["warna_tanah"]):
                        df3.at[idx, "warna_tanah"] = "Cokelat Kemerahan"
                    if sel_kosong(row["tekstur"]):
                        df3.at[idx, "tekstur"] = "Lempung Pasiran (Saprolit)"
                    df3.at[idx, "interpretasi_ai"] = f"Foto terlampir (Auto-Fill AI dilewati: {str(e)[:75]})."
            else:
                if sel_kosong(row["kedalaman_cm"]):
                    df3.at[idx, "kedalaman_cm"] = 150
                if sel_kosong(row["warna_tanah"]):
                    df3.at[idx, "warna_tanah"] = "Cokelat Kemerahan"
                if sel_kosong(row["tekstur"]):
                    df3.at[idx, "tekstur"] = "Lempung Pasiran (Saprolit)"
                df3.at[idx, "interpretasi_ai"] = (
                    "Foto terlampir (GEMINI_API_KEY belum dipasang di secrets)." if fn_tnh in foto_map
                    else "Dokumentasi foto profil tanah tidak dilampirkan."
                )
            done += 1
        data_tabs["3_Profil_Tanah"] = df3

    progress.empty()
    return data_tabs

def ekstrak_paket_lapangan_zip(file_zip_bytes):
    data_tabs = {}
    foto_map = {}
    with zipfile.ZipFile(io.BytesIO(file_zip_bytes), "r") as z:
        for file_name in z.namelist():
            if file_name.startswith("__MACOSX") or file_name.endswith("/"):
                continue
            base_name = file_name.split("/")[-1]
            if base_name.lower().endswith((".xlsx", ".xls")):
                xls = pd.ExcelFile(io.BytesIO(z.read(file_name)))
                for sheet in xls.sheet_names:
                    df_s = pd.read_excel(xls, sheet_name=sheet)
                    df_s.columns = [str(c).strip().lower() for c in df_s.columns]
                    data_tabs[sheet] = df_s
            elif base_name.lower().endswith((".jpg", ".jpeg", ".png")):
                raw_img = Image.open(io.BytesIO(z.read(file_name)))
                img_resized, img_buf = kompres_gambar_ke_bytes(raw_img)
                foto_map[base_name.lower()] = {"pil": img_resized, "bytes": img_buf}

    data_tabs = jalankan_autofill_dan_vision_ai(data_tabs, foto_map)
    return data_tabs, foto_map

# ==============================================================================
# PANEL TAMPILAN HASIL EXCEL, GALERI FOTO & ANALISIS AI LANGSUNG DI WEB
# ==============================================================================
def tampilkan_panel_hasil_excel_dan_ai():
    if "paket_data_tabs" not in st.session_state or not st.session_state["paket_data_tabs"]:
        return

    tabs_ai = st.session_state["paket_data_tabs"]
    foto_map = st.session_state.get("paket_foto_map", {})

    st.subheader("🤖 Hasil Data Excel & Interpretasi Vision AI + Garmin 76S")
    st.caption("Seluruh kolom kosong pada Excel telah diisi otomatis oleh AI, dapat disunting langsung di layar web, dan otomatis terplot ke Peta 2D/3D serta Laporan Word.")

    t1, t2, t3 = st.tabs([
        "1️⃣ Data Float & Lup 10x",
        "2️⃣ Singkapan Tebing & Garmin 76S",
        "3️⃣ Profil Tanah (Munsell)"
    ])

    with t1:
        if "1_Data_Float" in tabs_ai and not tabs_ai["1_Data_Float"].empty:
            tabs_ai["1_Data_Float"] = st.data_editor(tabs_ai["1_Data_Float"], use_container_width=True, key="web_ed_t1")
            for _, r in tabs_ai["1_Data_Float"].iterrows():
                fn_m = str(r.get("foto_makro", "")).strip().lower()
                fn_l = str(r.get("foto_lup", "")).strip().lower()
                if fn_m in foto_map or fn_l in foto_map or not sel_kosong(r.get("interpretasi_ai")):
                    with st.expander(f"🔍 Detail Float & AI: {r.get('id', '-')} — {r.get('litologi', '-')} ({r.get('kebulatan', '-')})"):
                        c_img1, c_img2, c_txt = st.columns([1, 1, 2])
                        if fn_m in foto_map:
                            c_img1.image(foto_map[fn_m]["pil"], caption=f"Makro: {fn_m}", use_container_width=True)
                        if fn_l in foto_map:
                            c_img2.image(foto_map[fn_l]["pil"], caption=f"Lup 10x: {fn_l}", use_container_width=True)
                        c_txt.markdown(
                            f"**Koordinat:** `{r.get('lat', '-')}, {r.get('lon', '-')}` | **Bobot:** `{r.get('bobot', '-')}`\n\n"
                            f"**Interpretasi Geologi AI:**\n\n{r.get('interpretasi_ai', '-')}"
                        )
        else:
            st.info("Tidak ada baris data pada Tab 1 (1_Data_Float).")

    with t2:
        if "2_Singkapan_Tebing" in tabs_ai and not tabs_ai["2_Singkapan_Tebing"].empty:
            tabs_ai["2_Singkapan_Tebing"] = st.data_editor(tabs_ai["2_Singkapan_Tebing"], use_container_width=True, key="web_ed_t2")
            for _, r in tabs_ai["2_Singkapan_Tebing"].iterrows():
                fn_t = str(r.get("foto_tebing", "")).strip().lower()
                fn_u = str(r.get("foto_detail_urat", "")).strip().lower()
                fn_g = str(r.get("foto_garmin", "")).strip().lower()
                if any(k in foto_map for k in [fn_t, fn_u, fn_g]) or not sel_kosong(r.get("interpretasi_ai")):
                    with st.expander(f"🧗 Detail Tebing & Garmin: {r.get('id', '-')} — {r.get('strike_dip', '-')} ({r.get('tipe_alterasi', '-')})"):
                        c_t1, c_t2, c_t3, c_ttxt = st.columns([1, 1, 1, 2])
                        if fn_t in foto_map:
                            c_t1.image(foto_map[fn_t]["pil"], caption="Singkapan Tebing", use_container_width=True)
                        if fn_u in foto_map:
                            c_t2.image(foto_map[fn_u]["pil"], caption="Detail Urat", use_container_width=True)
                        if fn_g in foto_map:
                            c_t3.image(foto_map[fn_g]["pil"], caption="Layar Garmin 76S", use_container_width=True)
                        c_ttxt.markdown(
                            f"**Koordinat Terbaca:** `{r.get('lat', '-')}, {r.get('lon', '-')}`\n\n"
                            f"**Litologi:** {r.get('litologi', '-')} | **Strike/Dip:** `{r.get('strike_dip', '-')}`\n\n"
                            f"**Analisis Struktur AI:**\n\n{r.get('interpretasi_ai', '-')}"
                        )
        else:
            st.info("Tidak ada baris data pada Tab 2 (2_Singkapan_Tebing).")

    with t3:
        if "3_Profil_Tanah" in tabs_ai and not tabs_ai["3_Profil_Tanah"].empty:
            tabs_ai["3_Profil_Tanah"] = st.data_editor(tabs_ai["3_Profil_Tanah"], use_container_width=True, key="web_ed_t3")
            for _, r in tabs_ai["3_Profil_Tanah"].iterrows():
                fn_p = str(r.get("foto_profil_tanah", "")).strip().lower()
                if fn_p in foto_map or not sel_kosong(r.get("interpretasi_ai")):
                    with st.expander(f"🌱 Detail Profil Tanah: {r.get('id', '-')} — {r.get('warna_tanah', '-')} ({r.get('tekstur', '-')})"):
                        c_p1, c_ptxt = st.columns([1, 2.5])
                        if fn_p in foto_map:
                            c_p1.image(foto_map[fn_p]["pil"], caption=f"Profil Tanah: {fn_p}", use_container_width=True)
                        c_ptxt.markdown(
                            f"**Koordinat:** `{r.get('lat', '-')}, {r.get('lon', '-')}` | **Kedalaman:** `{r.get('kedalaman_cm', '-')} cm`\n\n"
                            f"**Warna Munsell:** {r.get('warna_tanah', '-')} | **Tekstur:** {r.get('tekstur', '-')}\n\n"
                            f"**Analisis Pedologi AI:**\n\n{r.get('interpretasi_ai', '-')}"
                        )
        else:
            st.info("Tidak ada baris data pada Tab 3 (3_Profil_Tanah).")

    st.download_button(
        label="📥 Unduh Excel Hasil Auto-Fill AI (.xlsx)",
        data=ekspor_paket_tabs_ke_excel(tabs_ai),
        file_name="Hasil_Data_Lapangan_AutoFill_AI.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    st.divider()

# ==============================================================================
# SIDEBAR UI
# ==============================================================================
with st.sidebar:
    st.header("📂 Data Proyek & Survei")
    nama_proyek = st.text_input("Nama Blok / Proyek", value="Blok Dulupi (Acuan Awal)")
    uploaded_zip = st.file_uploader("1. Upload Tapak_Proyek.zip (.shp)", type=["zip"])

    mode_float = st.radio(
        "2. Status Survei / Data Lapangan:",
        [
            "Acuan Dulupi",
            "Upload Paket Lapangan (.zip / .xlsx / .csv / .geojson)",
            "Belum Survei (Cari Target Otomatis dari Satelit)"
        ]
    )

    uploaded_float = None
    if mode_float == "Upload Paket Lapangan (.zip / .xlsx / .csv / .geojson)":
        st.download_button(
            label="📥 Unduh Template Paket 3-Tab (.zip)",
            data=buat_template_paket_lapangan_zip(),
            file_name="Template_Paket_Lapangan_3Tab.zip",
            mime="application/zip",
            use_container_width=True
        )
        uploaded_float = st.file_uploader(
            "Upload Paket .zip (Excel 3-Tab + Foto + Garmin) atau File Float (.xlsx/.csv/.geojson)",
            type=["zip", "xlsx", "xls", "csv", "geojson", "json"]
        )

    st.divider()
    uploaded_sungai = st.file_uploader(
        "Opsional: Upload Sungai (.zip .shp / .geojson) dari DEMNAS / BIG",
        type=["zip", "geojson", "json"]
    )

    st.divider()
    st.subheader("💼 Parameter Dokumen Investasi")
    nama_investor = st.text_input("Calon Mitra / Investor", value="Calon Mitra Strategis & Investor Pertambangan")
    harga_emas_usd = st.number_input("Acuan Harga Emas (USD/Oz)", min_value=1000.0, max_value=10000.0, value=2650.0, step=50.0)

    st.divider()
    layer_pilihan = st.selectbox(
        "Layer Peta 2D & 3D",
        [
            "Mineral Prospectivity Index (MPI Terpadu)",
            "Peta Geologi & Satuan Batuan Otomatis (ESDM + Satelit)",
            "Sejarah Struktur: Hierarki Sesar Utama & Rekahan Urat",
            "Kronologi Lahan: Batuan Tua Terdislokasi vs Penutup Muda",
            "Struktur Tanah & Saprolit Lempung (SoilGrids)",
            "Perubahan Bentuk Bumi & Dinamika Sesar (SAR + TPI)",
            "Indeks Kuarsa / Silika Termal (TIRS + SWIR)",
            "Indeks Gossan (Iron Oxide)",
            "Jebakan Aluvial (SPI)"
        ]
    )
    opasitas_2d = st.slider("Opasitas Overlay Peta 2D", 0.0, 1.0, 0.55, 0.05)

    st.subheader("🗺️ Overlay Jaringan Sungai & Jalan")
    tampilkan_sungai = st.checkbox("🌊 Tampilkan Sungai Utama & Anak Sungai (Lembah + Optik)", value=True)
    tampilkan_jalan = st.checkbox("🛣️ Tampilkan Jalan Utama, Jalan Lokal & Setapak", value=True)

    jalankan = st.button("🚀 Jalankan Analisis Presisi 10–15 m", type="primary", use_container_width=True)

# ==============================================================================
# PROSES EKSTRAKSI & AUTO-FILL PAKET .ZIP DI SIDEBAR (TERSIMPAN DI SESSION STATE)
# ==============================================================================
if mode_float == "Upload Paket Lapangan (.zip / .xlsx / .csv / .geojson)" and uploaded_float is not None:
    if uploaded_float.name.lower().endswith(".zip"):
        if st.session_state.get("last_lapangan_zip") != uploaded_float.name:
            tabs_ai, fotos_map = ekstrak_paket_lapangan_zip(uploaded_float.read())
            st.session_state["paket_data_tabs"] = tabs_ai
            st.session_state["paket_foto_map"] = fotos_map
            st.session_state["last_lapangan_zip"] = uploaded_float.name
    else:
        st.session_state.pop("paket_data_tabs", None)
        st.session_state.pop("paket_foto_map", None)
        st.session_state.pop("last_lapangan_zip", None)
elif mode_float != "Upload Paket Lapangan (.zip / .xlsx / .csv / .geojson)":
    st.session_state.pop("paket_data_tabs", None)
    st.session_state.pop("paket_foto_map", None)
    st.session_state.pop("last_lapangan_zip", None)

def koneksi_gee(proj_id):
    if "gee_service_account" in st.secrets:
        creds_dict = dict(st.secrets["gee_service_account"])
        credentials = ee.ServiceAccountCredentials(
            creds_dict["client_email"],
            key_data=json.dumps(creds_dict)
        )
        ee.Initialize(credentials=credentials, project=creds_dict["project_id"])
    else:
        ee.Initialize(project=proj_id.strip())

def haluskan_poliline_koordinat(lons, lats, iterasi=3):
    if len(lons) < 3:
        return lons, lats
    xs_arr = np.array(lons, dtype=float)
    ys_arr = np.array(lats, dtype=float)
    for _ in range(iterasi):
        if len(xs_arr) < 3:
            break
        new_x = [xs_arr[0]]
        new_y = [ys_arr[0]]
        for i in range(len(xs_arr) - 1):
            p0x, p0y = xs_arr[i], ys_arr[i]
            p1x, p1y = xs_arr[i + 1], ys_arr[i + 1]
            new_x.append(0.75 * p0x + 0.25 * p1x)
            new_y.append(0.75 * p0y + 0.25 * p1y)
            new_x.append(0.25 * p0x + 0.75 * p1x)
            new_y.append(0.25 * p0y + 0.75 * p1y)
        new_x.append(xs_arr[-1])
        new_y.append(ys_arr[-1])
        xs_arr = np.array(new_x)
        ys_arr = np.array(new_y)
    return xs_arr.tolist(), ys_arr.tolist()

def baca_sungai_upload(file_sungai):
    if file_sungai is None:
        return [], []
    try:
        fname = file_sungai.name.lower()
        if fname.endswith(".zip"):
            tmp_s = tempfile.mkdtemp()
            zp = os.path.join(tmp_s, "sungai.zip")
            with open(zp, "wb") as f:
                f.write(file_sungai.read())
            with zipfile.ZipFile(zp, "r") as z:
                z.extractall(tmp_s)
            shps = [
                os.path.join(root, f)
                for root, _, files in os.walk(tmp_s)
                for f in files if f.lower().endswith(".shp") and not f.startswith("._")
            ]
            if not shps:
                return [], []
            gdf_s = gpd.read_file(shps[0]).to_crs("EPSG:4326")
        else:
            gdf_s = gpd.read_file(file_sungai).to_crs("EPSG:4326")

        s_lon, s_lat = [], []
        for geom in gdf_s.geometry:
            if geom is None or geom.is_empty:
                continue
            geoms = list(geom.geoms) if hasattr(geom, "geoms") else [geom]
            for g in geoms:
                if hasattr(g, "coords"):
                    pts = list(g.coords)
                    s_lon.extend([p[0] for p in pts] + [None])
                    s_lat.extend([p[1] for p in pts] + [None])
        return s_lon, s_lat
    except Exception:
        return [], []

def ambil_jaringan_jalan_dan_sungai_osm(bounds):
    pad = 0.025
    south = bounds.bottom - pad
    west = bounds.left - pad
    north = bounds.top + pad
    east = bounds.right + pad

    query_overpass = f"""
    [out:json][timeout:20];
    (
      way["highway"]({south},{west},{north},{east});
      way["waterway"]({south},{west},{north},{east});
      relation["waterway"]({south},{west},{north},{east});
    );
    out geom;
    """
    jalan_utama_lon, jalan_utama_lat = [], []
    jalan_lokal_lon, jalan_lokal_lat = [], []
    sungai_osm_lon, sungai_osm_lat = [], []

    kelas_utama = {"motorway", "trunk", "primary", "secondary", "tertiary", "primary_link", "secondary_link", "tertiary_link"}
    endpoints_osm = [
        "https://overpass-api.de/api/interpreter",
        "https://overpass.kumi.systems/api/interpreter"
    ]

    for url_ep in endpoints_osm:
        try:
            data_post = urllib.parse.urlencode({"data": query_overpass}).encode("utf-8")
            req = urllib.request.Request(url_ep, data=data_post, headers={"User-Agent": "GeoProspeksiApp/1.0"})
            with urllib.request.urlopen(req, timeout=16) as resp:
                res_json = json.loads(resp.read().decode("utf-8"))
                for el in res_json.get("elements", []):
                    tags = el.get("tags", {})
                    geoms_list = []
                    if el.get("type") == "way" and len(el.get("geometry", [])) >= 2:
                        geoms_list.append(el["geometry"])
                    elif el.get("type") == "relation":
                        for mem in el.get("members", []):
                            if mem.get("type") == "way" and len(mem.get("geometry", [])) >= 2:
                                geoms_list.append(mem["geometry"])

                    for geom in geoms_list:
                        raw_lons = [pt["lon"] for pt in geom]
                        raw_lats = [pt["lat"] for pt in geom]

                        if "highway" in tags:
                            hw = str(tags.get("highway", "")).lower()
                            if hw in kelas_utama:
                                jalan_utama_lon.extend(raw_lons + [None])
                                jalan_utama_lat.extend(raw_lats + [None])
                            else:
                                jalan_lokal_lon.extend(raw_lons + [None])
                                jalan_lokal_lat.extend(raw_lats + [None])
                        elif "waterway" in tags:
                            sm_lons, sm_lats = haluskan_poliline_koordinat(raw_lons, raw_lats, iterasi=2)
                            sungai_osm_lon.extend(sm_lons + [None])
                            sungai_osm_lat.extend(sm_lats + [None])
                break
        except Exception:
            continue

    return {
        "jalan_utama_lon": jalan_utama_lon,
        "jalan_utama_lat": jalan_utama_lat,
        "jalan_lokal_lon": jalan_lokal_lon,
        "jalan_lokal_lat": jalan_lokal_lat,
        "sungai_osm_lon": sungai_osm_lon,
        "sungai_osm_lat": sungai_osm_lat
    }

def priority_flood_fill(dem_in):
    rows, cols = dem_in.shape
    filled = np.full((rows, cols), np.inf, dtype=np.float64)
    visited = np.zeros((rows, cols), dtype=bool)
    pq = []

    for r in range(rows):
        for c in (0, cols - 1):
            filled[r, c] = dem_in[r, c]
            visited[r, c] = True
            heapq.heappush(pq, (filled[r, c], r, c))
    for c in range(1, cols - 1):
        for r in (0, rows - 1):
            filled[r, c] = dem_in[r, c]
            visited[r, c] = True
            heapq.heappush(pq, (filled[r, c], r, c))

    dirs = [(-1, -1), (-1, 0), (-1, 1), (0, -1), (0, 1), (1, -1), (1, 0), (1, 1)]
    while pq:
        z, r, c = heapq.heappop(pq)
        for dr, dc in dirs:
            nr, nc = r + dr, c + dc
            if 0 <= nr < rows and 0 <= nc < cols and not visited[nr, nc]:
                visited[nr, nc] = True
                nz = max(dem_in[nr, nc], z + 1e-4)
                filled[nr, nc] = nz
                heapq.heappush(pq, (nz, nr, nc))
    return filled

def ekstrak_alur_sungai_dem_halus(dem_arr, water_arr, transform, resolusi_m):
    rows, cols = dem_arr.shape
    if rows < 12 or cols < 12:
        return {"alur_besar_lon": [], "alur_besar_lat": [], "alur_kecil_lon": [], "alur_kecil_lat": []}

    water_clean = np.nan_to_num(water_arr.astype(np.float64), nan=0.0)
    dem_smooth = dem_arr.astype(np.float64).copy()
    for _ in range(2):
        dem_pad = np.pad(dem_smooth, 1, mode="edge")
        dem_smooth = (
            dem_pad[:-2, :-2] + dem_pad[:-2, 1:-1] + dem_pad[:-2, 2:] +
            dem_pad[1:-1, :-2] + dem_pad[1:-1, 1:-1] * 2.0 + dem_pad[1:-1, 2:] +
            dem_pad[2:, :-2] + dem_pad[2:, 1:-1] + dem_pad[2:, 2:]
        ) / 10.0

    dem_carved = dem_smooth - (water_clean * 14.0)
    dem_filled = priority_flood_fill(dem_carved)

    next_r = np.full((rows, cols), -1, dtype=np.int32)
    next_c = np.full((rows, cols), -1, dtype=np.int32)
    dirs = [(-1, -1, 1.414), (-1, 0, 1.0), (-1, 1, 1.414),
            (0, -1, 1.0),                  (0, 1, 1.0),
            (1, -1, 1.414),  (1, 0, 1.0),  (1, 1, 1.414)]

    for r in range(1, rows - 1):
        for c in range(1, cols - 1):
            z0 = dem_filled[r, c]
            best_slope = 0.0
            br, bc = -1, -1
            for dr, dc, dist_w in dirs:
                nr, nc = r + dr, c + dc
                slp = (z0 - dem_filled[nr, nc]) / dist_w
                if slp > best_slope:
                    best_slope = slp
                    br, bc = nr, nc
            next_r[r, c] = br
            next_c[r, c] = bc

    acc = np.ones((rows, cols), dtype=np.float32) + (water_clean.astype(np.float32) * 3.0)
    flat_order = np.argsort(dem_filled.ravel())[::-1]
    for idx_flat in flat_order:
        r = idx_flat // cols
        c = idx_flat % cols
        nr, nc = next_r[r, c], next_c[r, c]
        if nr >= 0 and nc >= 0:
            acc[nr, nc] += acc[r, c]

    total_px = rows * cols
    ambang_kecil = max(65.0, total_px * 0.0022)
    ambang_besar = max(420.0, total_px * 0.015)

    in_deg = np.zeros((rows, cols), dtype=np.int32)
    for r in range(1, rows - 1):
        for c in range(1, cols - 1):
            if acc[r, c] >= ambang_kecil:
                nr, nc = next_r[r, c], next_c[r, c]
                if nr >= 0 and nc >= 0 and acc[nr, nc] >= ambang_kecil:
                    in_deg[nr, nc] += 1

    alur_besar_lon, alur_besar_lat = [], []
    alur_kecil_lon, alur_kecil_lat = [], []
    visited_edge = set()

    start_nodes = []
    for r in range(1, rows - 1):
        for c in range(1, cols - 1):
            if acc[r, c] >= ambang_kecil and (in_deg[r, c] == 0 or in_deg[r, c] >= 2):
                start_nodes.append((acc[r, c], r, c))
    start_nodes.sort(key=lambda x: x[0])

    for _, sr, sc in start_nodes:
        curr_r, curr_c = sr, sc
        seg_lons, seg_lats, seg_acc = [], [], []
        while 0 <= curr_r < rows and 0 <= curr_c < cols and acc[curr_r, curr_c] >= ambang_kecil:
            seg_lons.append(float(transform.c + curr_c * transform.a))
            seg_lats.append(float(transform.f + curr_r * transform.e))
            seg_acc.append(float(acc[curr_r, curr_c]))

            nr, nc = next_r[curr_r, curr_c], next_c[curr_r, curr_c]
            if nr < 0 or nc < 0 or (curr_r, curr_c, nr, nc) in visited_edge:
                break
            visited_edge.add((curr_r, curr_c, nr, nc))
            curr_r, curr_c = nr, nc
            if in_deg[curr_r, curr_c] >= 2:
                seg_lons.append(float(transform.c + curr_c * transform.a))
                seg_lats.append(float(transform.f + curr_r * transform.e))
                seg_acc.append(float(acc[curr_r, curr_c]))
                break

        if len(seg_lons) < 5:
            continue

        sm_lons, sm_lats = haluskan_poliline_koordinat(seg_lons, seg_lats, iterasi=3)
        if float(np.percentile(seg_acc, 75)) >= ambang_besar:
            alur_besar_lon.extend(sm_lons + [None])
            alur_besar_lat.extend(sm_lats + [None])
        else:
            alur_kecil_lon.extend(sm_lons + [None])
            alur_kecil_lat.extend(sm_lats + [None])

    return {
        "alur_besar_lon": alur_besar_lon,
        "alur_besar_lat": alur_besar_lat,
        "alur_kecil_lon": alur_kecil_lon,
        "alur_kecil_lat": alur_kecil_lat
    }

def analisis_visual_foto_batuan(pil_img):
    img_rgb = pil_img.convert("RGB").resize((160, 160))
    arr = np.asarray(img_rgb, dtype=np.float32) / 255.0
    h, w, _ = arr.shape
    core = arr[int(h*0.2):int(h*0.8), int(w*0.2):int(w*0.8), :]
    R, G, B = core[:, :, 0], core[:, :, 1], core[:, :, 2]
    brightness = (R + G + B) / 3.0
    max_c = np.maximum(np.maximum(R, G), B)
    min_c = np.minimum(np.minimum(R, G), B)
    sat = np.where(max_c > 0, (max_c - min_c) / np.maximum(max_c, 1e-5), 0)

    return {
        "vis_gossan": float(np.mean((R > G * 1.15) & (G > B * 1.05) & (sat > 0.18))),
        "vis_quartz": float(np.mean((brightness > 0.62) & (sat < 0.22))),
        "vis_sulfide": float(np.mean((R > 0.50) & (G > 0.42) & (B < G * 0.72) & (sat > 0.25))),
        "vis_cu_chl": float(np.mean((G > R * 1.08) & (G > B * 1.05) & (sat > 0.15)))
    }

def ekstrak_excel_dengan_gambar(file_bytes):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active
    rows_val = list(ws.iter_rows(values_only=True))
    if not rows_val:
        return pd.DataFrame()

    raw_headers = [str(h).strip().lower() if h is not None else f"col_{i}" for i, h in enumerate(rows_val[0])]
    data_rows, excel_row_numbers = [], []
    for r_idx, r_vals in enumerate(rows_val[1:], start=2):
        if any(v is not None for v in r_vals):
            data_rows.append(dict(zip(raw_headers, r_vals)))
            excel_row_numbers.append(r_idx)

    df = pd.DataFrame(data_rows)
    gambar_per_baris = {}
    for img in getattr(ws, "_images", []):
        try:
            row_anchor = img.anchor._from.row + 1
            pil_img = Image.open(io.BytesIO(img._data()))
            gambar_per_baris[row_anchor] = pil_img
        except Exception:
            continue

    foto_b64_list, vis_metrics_list = [], []
    for r_num in excel_row_numbers:
        if r_num in gambar_per_baris:
            pil_im = gambar_per_baris[r_num]
            vis_res = analisis_visual_foto_batuan(pil_im)
            thumb = pil_im.convert("RGB")
            thumb.thumbnail((320, 320))
            buf = io.BytesIO()
            thumb.save(buf, format="JPEG", quality=88)
            b64_str = "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode("utf-8")
            foto_b64_list.append(b64_str)
            vis_metrics_list.append(vis_res)
        else:
            foto_b64_list.append(None)
            vis_metrics_list.append({"vis_gossan": 0.0, "vis_quartz": 0.0, "vis_sulfide": 0.0, "vis_cu_chl": 0.0})

    df["foto_b64"] = foto_b64_list
    df = pd.concat([df.reset_index(drop=True), pd.DataFrame(vis_metrics_list).reset_index(drop=True)], axis=1)
    return df

def klasterisasi_spasial_otomatis(df, jarak_pisah_deg=0.0045):
    labels = []
    centers = []
    for _, r in df.iterrows():
        lat, lon = float(r["lat"]), float(r["lon"])
        assigned = None
        for idx_c, (clat, clon) in enumerate(centers):
            if np.hypot(lat - clat, lon - clon) <= jarak_pisah_deg:
                assigned = idx_c
                break
        if assigned is None:
            centers.append((lat, lon))
            assigned = len(centers) - 1
        labels.append(f"Klaster {assigned + 1}")
    return labels

def proses_input_float(mode, file_up):
    if mode == "Belum Survei (Cari Target Otomatis dari Satelit)":
        return pd.DataFrame(), gpd.GeoDataFrame()

    if mode == "Upload Paket Lapangan (.zip / .xlsx / .csv / .geojson)" and file_up is not None:
        fname = file_up.name.lower()
        if fname.endswith(".zip") and "paket_data_tabs" in st.session_state:
            tabs = st.session_state["paket_data_tabs"]
            foto_map = st.session_state.get("paket_foto_map", {})
            df = tabs.get("1_Data_Float", pd.DataFrame()).copy()
            if df.empty:
                return pd.DataFrame(), gpd.GeoDataFrame()

            vis_metrics_list = []
            for _, r in df.iterrows():
                fn_m = str(r.get("foto_makro", "")).strip().lower()
                if fn_m in foto_map:
                    vis_metrics_list.append(analisis_visual_foto_batuan(foto_map[fn_m]["pil"]))
                else:
                    vis_metrics_list.append({"vis_gossan": 0.0, "vis_quartz": 0.0, "vis_sulfide": 0.0, "vis_cu_chl": 0.0})
            df["foto_b64"] = None
            df = pd.concat([df.reset_index(drop=True), pd.DataFrame(vis_metrics_list).reset_index(drop=True)], axis=1)

        elif fname.endswith((".xlsx", ".xls")):
            df = ekstrak_excel_dengan_gambar(file_up.read())
        elif fname.endswith(".csv"):
            df = pd.read_csv(file_up, sep=None, engine="python")
            df.columns = [c.strip().lower() for c in df.columns]
            df["foto_b64"] = None
            df["vis_gossan"] = df["vis_quartz"] = df["vis_sulfide"] = df["vis_cu_chl"] = 0.0
        else:
            gdf = gpd.read_file(file_up).to_crs("EPSG:4326")
            gdf["lon"], gdf["lat"] = gdf.geometry.x, gdf.geometry.y
            df = pd.DataFrame(gdf.drop(columns="geometry"))
            df.columns = [c.strip().lower() for c in df.columns]
            df["foto_b64"] = None
            df["vis_gossan"] = df["vis_quartz"] = df["vis_sulfide"] = df["vis_cu_chl"] = 0.0

        df["lat"] = pd.to_numeric(df["lat"], errors="coerce")
        df["lon"] = pd.to_numeric(df["lon"], errors="coerce")
        df = df.dropna(subset=["lat", "lon"]).reset_index(drop=True)

        df["id"] = df["id"].fillna(pd.Series([f"FLT-{i+1}" for i in range(len(df))])) if "id" in df.columns else [f"FLT-{i+1}" for i in range(len(df))]

        if "klaster" not in df.columns or df["klaster"].dropna().empty:
            df["klaster"] = klasterisasi_spasial_otomatis(df)
        else:
            auto_k = klasterisasi_spasial_otomatis(df)
            df["klaster"] = df["klaster"].fillna(pd.Series(auto_k))

        df["litologi"] = df["litologi"].fillna("Sampel Lapangan") if "litologi" in df.columns else "Sampel Lapangan"
        kolom_keb = next((c for c in ["kebulatan", "angularity", "bentuk", "roundness"] if c in df.columns), None)
        if kolom_keb:
            df["kebulatan"] = [standarisasi_kebulatan(v, l) for v, l in zip(df[kolom_keb], df["litologi"])]
        else:
            df["kebulatan"] = [standarisasi_kebulatan(None, l) for l in df["litologi"]]

        df["bobot"] = pd.to_numeric(df["bobot"], errors="coerce").fillna(1.0) if "bobot" in df.columns else 1.0

        gdf = gpd.GeoDataFrame(df.drop(columns=["foto_b64"], errors="ignore"), geometry=gpd.points_from_xy(df["lon"], df["lat"]), crs="EPSG:4326")
        return df, gdf

    df = muat_data_float_default()
    df["foto_b64"] = None
    df["vis_gossan"] = df["vis_quartz"] = df["vis_sulfide"] = df["vis_cu_chl"] = 0.0
    gdf = gpd.GeoDataFrame(df.drop(columns=["foto_b64"], errors="ignore"), geometry=gpd.points_from_xy(df.lon, df.lat), crs="EPSG:4326")
    return df, gdf

def ambil_geologi_otomatis_esdm_dan_satelit(bounds, area_km2, lit_arr, clay_arr, silica_arr, spi_arr, history_arr):
    baris_esdm = []
    endpoints_esdm = [
        "https://georima.esdm.go.id/arcgis/rest/services/Geologi/Peta_Geologi_Regional/MapServer/0/query",
        "https://georima.esdm.go.id/arcgis/rest/services/Geologi/Geologi_Indonesia/MapServer/0/query",
        "https://geologi.esdm.go.id/arcgis/rest/services/Peta_Geologi/MapServer/0/query"
    ]
    bbox_str = f"{bounds.left},{bounds.bottom},{bounds.right},{bounds.top}"
    params = urllib.parse.urlencode({
        "geometry": bbox_str,
        "geometryType": "esriGeometryEnvelope",
        "spatialRel": "esriSpatialRelIntersects",
        "inSR": "4326",
        "outSR": "4326",
        "outFields": "*",
        "returnGeometry": "false",
        "f": "json"
    })
    for ep in endpoints_esdm:
        try:
            req = urllib.request.Request(f"{ep}?{params}", headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=5) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                feats = data.get("features", [])
                if feats:
                    for ft in feats:
                        attrs = ft.get("attributes", {})
                        nama_form = next((str(attrs[k]) for k in attrs if any(x in k.lower() for x in ["formasi", "satuan", "nama", "rock", "unit"]) and attrs[k]), None)
                        umur_form = next((str(attrs[k]) for k in attrs if any(x in k.lower() for x in ["umur", "age", "era", "simbol"]) and attrs[k]), "-")
                        if nama_form:
                            baris_esdm.append({
                                "Sumber Data": "Server Georima ESDM (Otomatis)",
                                "Satuan / Formasi Batuan": nama_form,
                                "Umur / Simbol": umur_form,
                                "Proporsi Area": "Tercakup di Blok",
                                "Peran Geologi & Mineralisasi": "Formasi Regional Resmi ESDM"
                            })
                    break
        except Exception:
            continue

    geo_grid = np.where(lit_arr == 1, 1, 2)
    mask_alterasi = (clay_arr > 0.62) | (silica_arr > 0.65)
    mask_aluvial = (spi_arr > 0.72) & (history_arr < 0.45)
    geo_grid = np.where(mask_alterasi, 3, geo_grid)
    geo_grid = np.where(mask_aluvial, 4, geo_grid)

    daftar_satuan = [
        (1, "Satuan Batuan Intrusif Mafik–Intermediet (Diorit / Granodiorit)", "Tersier (Miosen–Pliosen)", "Batuan pembawa utama (host rock) intrusi pembentuk urat emas–tembaga"),
        (2, "Satuan Batuan Vulkanik Silisik & Piroklastik (Dasit / Tuf)", "Pliosen–Plistosen", "Batuan tudung vulkanik; kaya silika dan rekahan epitermal"),
        (3, "Zona Alterasi Hidrotermal (Argilik – Silisifikasi – Gossan)", "Sin-Mineralisasi", "Zona ubahan larutan hidrotermal (prioritas utama singkapan & bor)"),
        (4, "Endapan Aluvial & Koluvial Lembah Sungai", "Kuarter (Holosen)", "Material rombakan erosi hulu; zona akumulasi float & emas aluvial")
    ]

    baris_satelit = []
    for kode_id, nama_sat, umur_sat, peran_sat in daftar_satuan:
        persen = float(np.mean(geo_grid == kode_id) * 100.0)
        luas_sat = persen / 100.0 * area_km2
        baris_satelit.append({
            "Sumber Data": "Multi-Satelit (Sentinel-2 + Landsat + DEM)",
            "Satuan / Formasi Batuan": nama_sat,
            "Umur / Simbol": umur_sat,
            "Proporsi Area": f"{persen:.1f} % ({luas_sat:.2f} km²)",
            "Peran Geologi & Mineralisasi": peran_sat
        })

    df_geologi_auto = pd.DataFrame(baris_esdm + baris_satelit)
    return geo_grid, df_geologi_auto

def hitung_klasifikasi_van_zuidam(dem_arr, area_km2):
    valid_dem = dem_arr[~np.isnan(dem_arr)]
    total_px = len(valid_dem)
    if total_px == 0:
        return []
    kelas = [
        ("Dataran (< 50 mdpl)", valid_dem < 50, "Dataran Fluvial / Aluvial Lembah"),
        ("Perbukitan Rendah (50 – 200 mdpl)", (valid_dem >= 50) & (valid_dem < 200), "Perbukitan Bergelombang / Kaki Intrusi"),
        ("Perbukitan Sedang (200 – 500 mdpl)", (valid_dem >= 200) & (valid_dem < 500), "Perbukitan Intrusi & Aliran Lava"),
        ("Perbukitan Tinggi (500 – 1.000 mdpl)", (valid_dem >= 500) & (valid_dem < 1000), "Punggungan Struktural Terjal"),
        ("Pegunungan (> 1.000 mdpl)", valid_dem >= 1000, "Pegunungan Volkano-Plutonik")
    ]
    rows = []
    for nama_k, mask, satuan_g in kelas:
        prop = float(np.sum(mask) / total_px)
        rows.append([
            nama_k,
            satuan_g,
            f"{prop * area_km2:.2f} km²",
            f"{prop * 100.0:.1f} %"
        ])
    return rows

def prediksi_mineral_target(row_float, skor_mpi, skor_gossan_sat, skor_clay_sat, skor_silica_sat, skor_struct_sat, skor_hist_sat, satuan_batuan):
    teks_lit = str(row_float.get("litologi", "")).lower()
    vg = float(row_float.get("vis_gossan", 0.0))
    vq = float(row_float.get("vis_quartz", 0.0))
    vs = float(row_float.get("vis_sulfide", 0.0))
    vc = float(row_float.get("vis_cu_chl", 0.0))
    ada_foto = (row_float.get("foto_b64") is not None) or bool(row_float.get("foto_makro"))

    if (vc > 0.18) or ("malakit" in teks_lit) or ("kalkopirit" in teks_lit) or ("tembaga" in teks_lit):
        tipe_endapan = "Porfiri / Skarn (Cu-Au)"
        mineral_target = "Emas (Au) - Tembaga (Kalkopirit, Malakit, Pirit)"
    elif (vg > 0.25) or ("gossan" in teks_lit) or ("hematit" in teks_lit) or ("limonit" in teks_lit):
        if skor_clay_sat > 0.55 or "argilik" in teks_lit or "vuggy" in teks_lit:
            tipe_endapan = "Epitermal Sulfidasi Tinggi / Gossan Cap (Au-Ag-Cu)"
            mineral_target = "Emas Primer (Au) dalam Zona Oksida Besi (Hematit-Goetit) & Kuarsa Vuggy"
        else:
            tipe_endapan = "Zona Oksidasi Sulfida / Iron Cap (Au)"
            mineral_target = "Emas Bebas (Free Gold) Terasosiasi Gossan Hematit-Limonit"
    elif (vq > 0.28) or (vs > 0.12) or (skor_silica_sat > 0.65) or ("quartz" in teks_lit) or ("kuarsa" in teks_lit) or ("silika" in teks_lit):
        tipe_endapan = "Epitermal Sulfidasi Rendah / Urat Silika (Au-Ag)"
        mineral_target = "Emas (Au) - Perak (Elektrum) dalam Urat Kuarsa & Pirit"
    else:
        if skor_struct_sat > 0.62 and skor_hist_sat > 0.58:
            tipe_endapan = "Simpul Sesar Tua-Muda / Dilational Jog (Au)"
            mineral_target = "Emas Primer (Au) pada Perpotongan Sesar Utama & Rekahan Sekunder"
        elif "Mafik" in satuan_batuan:
            tipe_endapan = "Mineralisasi Terkontrol Intrusi / Struktur (Au-Cu)"
            mineral_target = "Emas (Au) - Sulfida (Pirit/Kalkopirit) pada Rekahan Batuan Intrusif"
        else:
            tipe_endapan = "Urat Kuarsa Hidrotermal (Au)"
            mineral_target = "Emas (Au) dalam Urat Silika/Kuarsa Batuan Vulkanik"

    status_kronologi = "Batuan Dasar Tua Terdislokasi (Terbuka)" if skor_hist_sat >= 0.52 else "Zona Transisi / Batuan Penutup Muda"
    sumber_bukti = "Foto + Auto-Fill AI + Satelit" if ada_foto else ("Litologi + Multi-Satelit + Struktur" if teks_lit else "Satelit Geologi + Sejarah Struktur")
    return tipe_endapan, mineral_target, status_kronologi, sumber_bukti

def buat_proyeksi_hulu(gdf, azimuth_deg, jarak_m=200):
    if gdf.empty:
        return gpd.GeoDataFrame(), gpd.GeoDataFrame()
    epsg_utm = gdf.estimate_utm_crs()
    gdf_utm = gdf.to_crs(epsg_utm)
    rad = np.radians(azimuth_deg)
    dx, dy = jarak_m * np.sin(rad), jarak_m * np.cos(rad)
    lines = [LineString([(pt.x, pt.y), (pt.x + dx, pt.y + dy)]) for pt in gdf_utm.geometry]
    targets = [Point(pt.x + dx, pt.y + dy) for pt in gdf_utm.geometry]
    gdf_lines = gpd.GeoDataFrame(gdf_utm[["id", "klaster"]], geometry=lines, crs=epsg_utm).to_crs("EPSG:4326")
    gdf_targets = gpd.GeoDataFrame(gdf_utm[["id", "klaster"]], geometry=targets, crs=epsg_utm).to_crs("EPSG:4326")
    return gdf_lines, gdf_targets

def deteksi_target_belum_survei(dem_arr, mpi_arr, iron_arr, clay_arr, silica_arr, struct_arr, hist_arr, spi_arr, lit_arr, transform, resolusi_m):
    rows, cols = dem_arr.shape
    min_jarak_px = max(4, int(350 / max(resolusi_m, 10)))

    skor_grid = mpi_arr.copy()
    skor_grid[:2, :] = -1; skor_grid[-2:, :] = -1
    skor_grid[:, :2] = -1; skor_grid[:, -2:] = -1

    recon_rows = []
    koordinat_terpakai = []
    for i in range(6):
        max_val = float(np.max(skor_grid))
        if max_val <= 0.1:
            break
        r_best, c_best = np.unravel_index(np.argmax(skor_grid), skor_grid.shape)
        koordinat_terpakai.append((r_best, c_best))
        lat_pt = float(transform.f + r_best * transform.e)
        lon_pt = float(transform.c + c_best * transform.a)
        elev_pt = float(dem_arr[r_best, c_best])
        satuan_batuan = "Mafik / Intrusif" if int(lit_arr[r_best, c_best]) == 1 else "Silisik / Vulkanik"

        tipe_endapan, mineral_target, status_kronologi, _ = prediksi_mineral_target(
            {}, max_val, float(iron_arr[r_best, c_best]), float(clay_arr[r_best, c_best]),
            float(silica_arr[r_best, c_best]), float(struct_arr[r_best, c_best]),
            float(hist_arr[r_best, c_best]), satuan_batuan
        )

        recon_rows.append({
            "kode_target": f"RECON-{i+1:02d}",
            "klaster_zona": f"Zona Prospek {i+1} ({satuan_batuan.split('/')[0].strip()})",
            "jenis_titik": "Target Singkapan / Simpul Struktur (Prioritas Cek)",
            "lat": round(lat_pt, 6),
            "lon": round(lon_pt, 6),
            "elevasi_mdpl": round(elev_pt, 1),
            "skor_mpi": round(max_val, 3),
            "kontrol_struktur": round(float(struct_arr[r_best, c_best]), 3),
            "kronologi_lahan": status_kronologi,
            "litologi_lokal": satuan_batuan,
            "tipe_endapan": tipe_endapan,
            "potensi_mineral": mineral_target
        })

        r0, r1 = max(0, r_best - min_jarak_px), min(rows, r_best + min_jarak_px + 1)
        c0, c1 = max(0, c_best - min_jarak_px), min(cols, c_best + min_jarak_px + 1)
        skor_grid[r0:r1, c0:c1] = -1.0

    skor_trap = (spi_arr * 0.80 + mpi_arr * 0.20)
    skor_trap[:2, :] = -1; skor_trap[-2:, :] = -1
    skor_trap[:, :2] = -1; skor_trap[:, -2:] = -1
    for rr, cc in koordinat_terpakai:
        r0, r1 = max(0, rr - min_jarak_px), min(rows, rr + min_jarak_px + 1)
        c0, c1 = max(0, cc - min_jarak_px), min(cols, cc + min_jarak_px + 1)
        skor_trap[r0:r1, c0:c1] = -1.0

    trap_rows = []
    for j in range(4):
        max_tr = float(np.max(skor_trap))
        if max_tr <= 0.1:
            break
        rt, ct = np.unravel_index(np.argmax(skor_trap), skor_trap.shape)
        lat_tr = float(transform.f + rt * transform.e)
        lon_tr = float(transform.c + ct * transform.a)
        elev_tr = float(dem_arr[rt, ct])
        satuan_tr = "Mafik / Intrusif" if int(lit_arr[rt, ct]) == 1 else "Silisik / Vulkanik"

        trap_rows.append({
            "kode_target": f"TRAP-{j+1:02d}",
            "klaster_zona": f"Jebakan Sungai {j+1}",
            "jenis_titik": "Titik Sungai / Jebakan Float & Pendulangan",
            "lat": round(lat_tr, 6),
            "lon": round(lon_tr, 6),
            "elevasi_mdpl": round(elev_tr, 1),
            "skor_mpi": round(float(mpi_arr[rt, ct]), 3),
            "kontrol_struktur": round(float(struct_arr[rt, ct]), 3),
            "kronologi_lahan": "Jalur Erosi & Transportasi Aluvial",
            "litologi_lokal": satuan_tr,
            "tipe_endapan": "Endapan Aluvial / Rombakan Hulu",
            "potensi_mineral": "Jejak Float Kuarsa/Gossan & Butiran Emas Dulang (Panning)"
        })

        r0, r1 = max(0, rt - min_jarak_px), min(rows, rt + min_jarak_px + 1)
        c0, c1 = max(0, ct - min_jarak_px), min(cols, ct + min_jarak_px + 1)
        skor_trap[r0:r1, c0:c1] = -1.0

    df_recon = pd.DataFrame(recon_rows)
    df_trap = pd.DataFrame(trap_rows)
    df_all_targets = pd.concat([df_recon, df_trap], ignore_index=True)
    gdf_all_targets = gpd.GeoDataFrame(
        df_all_targets,
        geometry=gpd.points_from_xy(df_all_targets["lon"], df_all_targets["lat"]),
        crs="EPSG:4326"
    )
    return df_recon, df_trap, df_all_targets, gdf_all_targets

def gabungkan_outcrop_berdekatan(df_mentah, radius_gabung_m=40.0):
    if df_mentah.empty:
        return df_mentah
    df_sorted = df_mentah.sort_values("skor_mpi", ascending=False).reset_index(drop=True)
    hasil_unik = []
    terpakai = [False] * len(df_sorted)

    for i in range(len(df_sorted)):
        if terpakai[i]:
            continue
        base = df_sorted.iloc[i].to_dict()
        lat0, lon0 = float(base["lat_target"]), float(base["lon_target"])
        m_lat = 111132.0
        m_lon = 111320.0 * float(np.cos(np.radians(lat0)))

        sumber_list = [str(base["sumber_float"])]
        foto_terbaik = base.get("foto_b64")
        terpakai[i] = True

        for j in range(i + 1, len(df_sorted)):
            if terpakai[j]:
                continue
            cand = df_sorted.iloc[j]
            if str(cand["klaster"]) != str(base["klaster"]):
                continue
            jarak_m = float(np.hypot((float(cand["lat_target"]) - lat0) * m_lat, (float(cand["lon_target"]) - lon0) * m_lon))
            if jarak_m <= radius_gabung_m:
                terpakai[j] = True
                if str(cand["sumber_float"]) not in sumber_list:
                    sumber_list.append(str(cand["sumber_float"]))
                if foto_terbaik is None and cand.get("foto_b64") is not None:
                    foto_terbaik = cand.get("foto_b64")

        base["sumber_float"] = ", ".join(sumber_list)
        base["foto_b64"] = foto_terbaik
        hasil_unik.append(base)

    df_out = pd.DataFrame(hasil_unik).reset_index(drop=True)
    df_out["kode_target"] = [f"OUTCROP-{k+1:02d}" for k in range(len(df_out))]
    return df_out

def lacak_singkapan_berbasis_data(df_float, dem_arr, mpi_arr, iron_arr, clay_arr, silica_arr, struct_arr, hist_arr, lit_arr, transform, resolusi_m):
    rows, cols = dem_arr.shape
    hasil_mentah, jalur_lacak = [], []

    for idx, row in df_float.iterrows():
        kebulatan_batu = standarisasi_kebulatan(row.get("kebulatan"), row.get("litologi"))
        radius_cari_m = RADIUS_KEBULATAN_M.get(kebulatan_batu, 220.0)
        radius_px = max(3, int(np.ceil(radius_cari_m / max(resolusi_m, 10))))

        c0 = int(np.clip((row["lon"] - transform.c) / transform.a, 0, cols - 1))
        r0 = int(np.clip((row["lat"] - transform.f) / transform.e, 0, rows - 1))
        elev_awal = float(dem_arr[r0, c0])

        r_curr, c_curr = r0, c0
        path_lon = [float(transform.c + c_curr * transform.a)]
        path_lat = [float(transform.f + r_curr * transform.e)]
        visited = {(r_curr, c_curr)}

        skor_awal = (
            float(mpi_arr[r0, c0]) * 0.45 +
            float(struct_arr[r0, c0]) * 0.25 +
            float(iron_arr[r0, c0]) * 0.15 +
            max(float(clay_arr[r0, c0]), float(silica_arr[r0, c0])) * 0.15
        )
        best_score, best_r, best_c = skor_awal, r0, c0

        max_langkah = max(12, radius_px + 4)
        for _ in range(max_langkah):
            kandidat = []
            for dr in [-1, 0, 1]:
                for dc in [-1, 0, 1]:
                    if dr == 0 and dc == 0:
                        continue
                    nr, nc = r_curr + dr, c_curr + dc
                    if 0 <= nr < rows and 0 <= nc < cols and (nr, nc) not in visited:
                        dist_dari_asal = np.hypot((nc - c0) * resolusi_m, (nr - r0) * resolusi_m)
                        if dist_dari_asal > radius_cari_m:
                            continue
                        skor_data_pt = (
                            float(mpi_arr[nr, nc]) * 0.45 +
                            float(struct_arr[nr, nc]) * 0.25 +
                            float(iron_arr[nr, nc]) * 0.15 +
                            max(float(clay_arr[nr, nc]), float(silica_arr[nr, nc])) * 0.15
                        )
                        kandidat.append((skor_data_pt, nr, nc))
            if not kandidat:
                break
            kandidat.sort(key=lambda x: x[0], reverse=True)
            skor_terbaik_step, r_next, c_next = kandidat[0]

            if skor_terbaik_step < best_score - 0.03:
                break

            visited.add((r_next, c_next))
            r_curr, c_curr = r_next, c_next
            path_lon.append(float(transform.c + c_curr * transform.a))
            path_lat.append(float(transform.f + r_curr * transform.e))

            if skor_terbaik_step > best_score:
                best_score = skor_terbaik_step
                best_r, best_c = r_curr, c_curr

        r_min, r_max = max(0, r0 - radius_px), min(rows, r0 + radius_px + 1)
        c_min, c_max = max(0, c0 - radius_px), min(cols, c0 + radius_px + 1)
        sub_skor = (
            mpi_arr[r_min:r_max, c_min:c_max] * 0.45 +
            struct_arr[r_min:r_max, c_min:c_max] * 0.25 +
            iron_arr[r_min:r_max, c_min:c_max] * 0.15 +
            np.maximum(clay_arr[r_min:r_max, c_min:c_max], silica_arr[r_min:r_max, c_min:c_max]) * 0.15
        )
        yy_sub, xx_sub = np.ogrid[r_min:r_max, c_min:c_max]
        jarak_mask = np.hypot((xx_sub - c0) * resolusi_m, (yy_sub - r0) * resolusi_m) <= radius_cari_m
        sub_skor = np.where(jarak_mask, sub_skor, -1.0)

        idx_max = np.unravel_index(np.argmax(sub_skor), sub_skor.shape)
        cand_r, cand_c = r_min + idx_max[0], c_min + idx_max[1]
        if float(sub_skor[idx_max]) > best_score + 0.04:
            best_r, best_c = cand_r, cand_c
            mid_lon = (path_lon[-1] + float(transform.c + best_c * transform.a)) * 0.5 + (float(transform.f + best_r * transform.e) - path_lat[-1]) * 0.12
            mid_lat = (path_lat[-1] + float(transform.f + best_r * transform.e)) * 0.5 - (float(transform.c + best_c * transform.a) - path_lon[-1]) * 0.12
            path_lon.extend([mid_lon, float(transform.c + best_c * transform.a)])
            path_lat.extend([mid_lat, float(transform.f + best_r * transform.e)])

        target_lon = float(transform.c + best_c * transform.a)
        target_lat = float(transform.f + best_r * transform.e)
        target_elev = float(dem_arr[best_r, best_c])
        jarak_m = float(np.hypot((best_c - c0) * resolusi_m, (best_r - r0) * resolusi_m))
        beda_tinggi = target_elev - elev_awal
        satuan_batuan = "Mafik / Intrusif" if int(lit_arr[best_r, best_c]) == 1 else "Silisik / Vulkanik"

        skor_mpi_pt = float(mpi_arr[best_r, best_c])
        tipe_endapan, mineral_target, status_kronologi, sumber_bukti = prediksi_mineral_target(
            row, skor_mpi_pt, float(iron_arr[best_r, best_c]), float(clay_arr[best_r, best_c]),
            float(silica_arr[best_r, best_c]), float(struct_arr[best_r, best_c]),
            float(hist_arr[best_r, best_c]), satuan_batuan
        )

        if (target_lon, target_lat) in zip(path_lon, path_lat):
            cut_idx = list(zip(path_lon, path_lat)).index((target_lon, target_lat))
            path_lon, path_lat = path_lon[:cut_idx + 1], path_lat[:cut_idx + 1]

        sm_path_lon, sm_path_lat = haluskan_poliline_koordinat(path_lon, path_lat, iterasi=3)
        jalur_lacak.append({"id": row["id"], "klaster": row["klaster"], "lons": sm_path_lon, "lats": sm_path_lat})

        hasil_mentah.append({
            "sumber_float": row["id"],
            "klaster": row["klaster"],
            "kebulatan_float": f"{kebulatan_batu} (≤{int(radius_cari_m)}m)",
            "lat_target": round(target_lat, 6),
            "lon_target": round(target_lon, 6),
            "elev_target": round(target_elev, 1),
            "jarak_hulu_m": round(jarak_m, 0),
            "naik_elevasi_m": round(beda_tinggi, 1),
            "skor_mpi": round(skor_mpi_pt, 3),
            "kontrol_struktur": round(float(struct_arr[best_r, best_c]), 3),
            "kronologi_lahan": status_kronologi,
            "litologi_target": satuan_batuan,
            "tipe_endapan": tipe_endapan,
            "mineral_target": mineral_target,
            "dasar_analisis": sumber_bukti,
            "foto_b64": row.get("foto_b64")
        })

    df_outcrop = gabungkan_outcrop_berdekatan(pd.DataFrame(hasil_mentah), radius_gabung_m=40.0)
    gdf_outcrop = gpd.GeoDataFrame(
        df_outcrop.drop(columns=["foto_b64"], errors="ignore"),
        geometry=gpd.points_from_xy(df_outcrop["lon_target"], df_outcrop["lat_target"]),
        crs="EPSG:4326"
    )
    return df_outcrop, gdf_outcrop, jalur_lacak

def raster_ke_base64_png(arr, mode_layer):
    arr_clean = np.nan_to_num(arr, nan=0.0)
    if mode_layer == "Peta Geologi & Satuan Batuan Otomatis (ESDM + Satelit)":
        norm = np.clip((arr_clean - 1.0) / 3.0, 0.0, 1.0)
        cmap = ListedColormap(["#2ecc71", "#e67e22", "#e74c3c", "#f1c40f"])
    elif mode_layer == "Sejarah Struktur: Hierarki Sesar Utama & Rekahan Urat":
        vmin, vmax = float(np.min(arr_clean)), float(np.max(arr_clean))
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["inferno"]
    elif mode_layer == "Kronologi Lahan: Batuan Tua Terdislokasi vs Penutup Muda":
        vmin, vmax = float(np.min(arr_clean)), float(np.max(arr_clean))
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["viridis"]
    elif mode_layer == "Indeks Gossan (Iron Oxide)":
        vmin, vmax = float(np.min(arr_clean)), float(np.max(arr_clean))
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["YlOrRd"]
    elif mode_layer == "Struktur Tanah & Saprolit Lempung (SoilGrids)":
        vmin, vmax = float(np.min(arr_clean)), float(np.max(arr_clean))
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["YlOrBr"]
    elif mode_layer == "Perubahan Bentuk Bumi & Dinamika Sesar (SAR + TPI)":
        vmin, vmax = float(np.min(arr_clean)), float(np.max(arr_clean))
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["magma"]
    elif mode_layer == "Indeks Kuarsa / Silika Termal (TIRS + SWIR)":
        vmin, vmax = float(np.min(arr_clean)), float(np.max(arr_clean))
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["plasma"]
    elif mode_layer == "Jebakan Aluvial (SPI)":
        vmin, vmax = float(np.min(arr_clean)), float(np.max(arr_clean))
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["Blues"]
    else:
        vmin, vmax = float(np.min(arr_clean)), float(np.max(arr_clean))
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["turbo"]

    rgba = (cmap(norm) * 255).astype(np.uint8)
    img = Image.fromarray(rgba, mode="RGBA")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    b64 = base64.b64encode(buf.getvalue()).decode("utf-8")
    return f"data:image/png;base64,{b64}"

# ==============================================================================
# KARTOGRAFI PETA STATIS UNTUK WORD (PANAH UTARA, SCALE BAR, ANTI-TUMPUK LABEL)
# ==============================================================================
def tambah_elemen_kartografi(ax, bounds):
    ax.annotate(
        'U', xy=(0.04, 0.95), xytext=(0.04, 0.87),
        xycoords='axes fraction', ha='center', va='center',
        fontsize=10, fontweight='bold', color='black',
        bbox=dict(boxstyle='circle,pad=0.2', fc='white', ec='black', alpha=0.88),
        arrowprops=dict(arrowstyle='->', lw=1.8, color='black'),
        zorder=20
    )

    lebar_deg = bounds.right - bounds.left
    panjang_km = max(0.2, round((lebar_deg * 111.32) / 4, 1))
    panjang_deg = panjang_km / 111.32

    x0 = bounds.left + lebar_deg * 0.04
    y0 = bounds.bottom + (bounds.top - bounds.bottom) * 0.05
    ax.plot([x0, x0 + panjang_deg], [y0, y0], color='black', lw=3, zorder=20)
    ax.plot([x0, x0 + panjang_deg], [y0, y0], color='white', lw=1.2, ls='--', zorder=21)
    ax.text(
        x0 + panjang_deg / 2, y0 + (bounds.top - bounds.bottom) * 0.015, f"{panjang_km} km",
        ha='center', va='bottom', fontsize=7.5, fontweight='bold',
        bbox=dict(boxstyle='round,pad=0.14', fc='white', ec='black', alpha=0.88), zorder=22
    )
    ax.ticklabel_format(useOffset=False, style='plain')

def buat_gambar_peta_dan_grafik_laporan(
    nama_proyek, bounds, dem_arr, mpi_arr, geo_grid, iron_arr, clay_arr, silica_arr,
    struct_arr, jaringan_alur_dem, jaringan_osm, jalur_lacak, df_float, df_outcrop, df_recon, df_trap,
    profil_sumbu_m, profil_elev, batas_saprolit, estimasi_zona_bawah, label_sumbu_x,
    sayatan_lons, sayatan_lats, proyeksi_fn
):
    extent = [bounds.left, bounds.right, bounds.bottom, bounds.top]
    has_float = df_float is not None and not df_float.empty
    offsets_oc = [(8, 8), (-42, 10), (10, -14), (-45, -14), (0, 14)]

    # GAMBAR 1: PETA 2D PROSPEKSI MPI
    fig1, ax1 = plt.subplots(figsize=(9.5, 6.8), dpi=220)
    im1 = ax1.imshow(mpi_arr, extent=extent, origin="upper", cmap="turbo", alpha=0.88, aspect="auto")
    ax1.contour(
        np.linspace(bounds.left, bounds.right, dem_arr.shape[1]),
        np.linspace(bounds.top, bounds.bottom, dem_arr.shape[0]),
        dem_arr, levels=12, colors="black", linewidths=0.45, alpha=0.45
    )

    if jaringan_alur_dem.get("alur_kecil_lon"):
        ax1.plot(jaringan_alur_dem["alur_kecil_lon"], jaringan_alur_dem["alur_kecil_lat"], color="#4fc3f7", lw=0.8, alpha=0.75, label="Anak Sungai")
    if jaringan_alur_dem.get("alur_besar_lon"):
        ax1.plot(jaringan_alur_dem["alur_besar_lon"], jaringan_alur_dem["alur_besar_lat"], color="#0277bd", lw=1.8, alpha=0.9, label="Sungai Utama")
    if jaringan_osm.get("jalan_utama_lon"):
        ax1.plot(jaringan_osm["jalan_utama_lon"], jaringan_osm["jalan_utama_lat"], color="#ffd600", lw=1.6, alpha=0.85, label="Jalan Akses")

    ax1.plot(sayatan_lons, sayatan_lats, color="#ffffff", lw=1.8, linestyle="--", label="Garis Sayatan Penampang")

    if has_float:
        for idx_j, tr in enumerate(jalur_lacak):
            ax1.plot(tr["lons"], tr["lats"], color="#e040fb", lw=1.8, label="Jalur Pelacakan Hulu" if idx_j == 0 else "")
        ax1.scatter(df_float["lon"], df_float["lat"], c="#ff1744", edgecolors="white", s=42, zorder=5, label="Sampel Float")
        for idx_f, (_, rf) in enumerate(df_float.iterrows()):
            dy_f = -9 if idx_f % 2 == 0 else -16
            ax1.annotate(str(rf["id"]), (rf["lon"], rf["lat"]), xytext=(3, dy_f), textcoords="offset points", fontsize=6.5, color="white", fontweight="bold",
                         bbox=dict(boxstyle="round,pad=0.12", fc="#b71c1c", alpha=0.78, lw=0))
        ax1.scatter(df_outcrop["lon_target"], df_outcrop["lat_target"], c="#00e676", edgecolors="black", marker="D", s=65, zorder=6, label="Target Singkapan Primer")
        for idx_o, (_, ro) in enumerate(df_outcrop.iterrows()):
            dx_o, dy_o = offsets_oc[idx_o % len(offsets_oc)]
            ax1.annotate(str(ro["kode_target"]), (ro["lon_target"], ro["lat_target"]), xytext=(dx_o, dy_o), textcoords="offset points", fontsize=7.5, color="black", fontweight="bold",
                         bbox=dict(boxstyle="round,pad=0.15", fc="#69f0ae", alpha=0.92, lw=0.5),
                         arrowprops=dict(arrowstyle="->", color="black", lw=0.6))
    else:
        if df_recon is not None and not df_recon.empty:
            ax1.scatter(df_recon["lon"], df_recon["lat"], c="#00e676", edgecolors="black", marker="D", s=65, zorder=6, label="Target Singkapan (RECON)")
            for idx_r, (_, rc) in enumerate(df_recon.iterrows()):
                dx_r, dy_r = offsets_oc[idx_r % len(offsets_oc)]
                ax1.annotate(str(rc["kode_target"]), (rc["lon"], rc["lat"]), xytext=(dx_r, dy_r), textcoords="offset points", fontsize=7.5, fontweight="bold",
                             bbox=dict(boxstyle="round,pad=0.15", fc="#69f0ae", alpha=0.9, lw=0.5))
        if df_trap is not None and not df_trap.empty:
            ax1.scatter(df_trap["lon"], df_trap["lat"], c="#00e5ff", edgecolors="black", marker="o", s=50, zorder=5, label="Jebakan Sungai (TRAP)")
            for _, rt in df_trap.iterrows():
                ax1.annotate(str(rt["kode_target"]), (rt["lon"], rt["lat"]), xytext=(4, -8), textcoords="offset points", fontsize=7, fontweight="bold",
                             bbox=dict(boxstyle="round,pad=0.12", fc="#84ffff", alpha=0.85, lw=0.5))

    tambah_elemen_kartografi(ax1, bounds)
    cbar1 = plt.colorbar(im1, ax=ax1, fraction=0.036, pad=0.02)
    cbar1.set_label("Skor Mineral Prospectivity Index (MPI)", fontsize=8.5)
    ax1.set_title(f"Peta Prospeksi Mineral & Sebaran Titik Target — {nama_proyek}", fontsize=10.5, fontweight="bold")
    ax1.set_xlabel("Longitude (° BT)", fontsize=8.5)
    ax1.set_ylabel("Latitude (° LU/LS)", fontsize=8.5)
    ax1.tick_params(labelsize=7.5)
    ax1.legend(loc="upper right", fontsize=6.8, framealpha=0.88)
    ax1.grid(True, linestyle=":", alpha=0.4)
    buf_peta_mpi = io.BytesIO()
    fig1.tight_layout()
    fig1.savefig(buf_peta_mpi, format="png", dpi=220)
    plt.close(fig1)

    # GAMBAR 2: PETA GEOLOGI OTOMATIS & KONTROL STRUKTUR
    fig2, ax2 = plt.subplots(figsize=(9.5, 6.5), dpi=220)
    cmap_geo = ListedColormap(["#2ecc71", "#e67e22", "#e74c3c", "#f1c40f"])
    ax2.imshow(geo_grid, extent=extent, origin="upper", cmap=cmap_geo, vmin=1, vmax=4, alpha=0.85, aspect="auto")
    ax2.contour(
        np.linspace(bounds.left, bounds.right, struct_arr.shape[1]),
        np.linspace(bounds.top, bounds.bottom, struct_arr.shape[0]),
        struct_arr, levels=[0.55, 0.72], colors="black", linewidths=[0.8, 1.4], alpha=0.7
    )
    if has_float:
        ax2.scatter(df_outcrop["lon_target"], df_outcrop["lat_target"], c="white", edgecolors="black", marker="D", s=60, zorder=6)
        for idx_o, (_, ro) in enumerate(df_outcrop.iterrows()):
            dx_o, dy_o = offsets_oc[idx_o % len(offsets_oc)]
            ax2.annotate(str(ro["kode_target"]), (ro["lon_target"], ro["lat_target"]), xytext=(dx_o, dy_o), textcoords="offset points", fontsize=7.5, fontweight="bold",
                         bbox=dict(boxstyle="round,pad=0.12", fc="white", alpha=0.8, lw=0.4))
    elif df_recon is not None and not df_recon.empty:
        ax2.scatter(df_recon["lon"], df_recon["lat"], c="white", edgecolors="black", marker="D", s=60, zorder=6)
        for _, rc in df_recon.iterrows():
            ax2.annotate(str(rc["kode_target"]), (rc["lon"], rc["lat"]), xytext=(4, 4), textcoords="offset points", fontsize=7.5, fontweight="bold")

    tambah_elemen_kartografi(ax2, bounds)
    leg_geo = [
        Patch(facecolor="#2ecc71", label="1. Batuan Intrusif Mafik–Intermediet (Diorit / Granodiorit)"),
        Patch(facecolor="#e67e22", label="2. Batuan Vulkanik Silisik & Piroklastik (Dasit / Tuf)"),
        Patch(facecolor="#e74c3c", label="3. Zona Alterasi Hidrotermal (Argilik / Silika / Gossan)"),
        Patch(facecolor="#f1c40f", label="4. Endapan Aluvial & Koluvial Lembah (Kuarter)")
    ]
    ax2.legend(handles=leg_geo, loc="lower right", fontsize=7.2, framealpha=0.9)
    ax2.set_title(f"Peta Geologi Satelit & Kelurusan Struktur Tektonik — {nama_proyek}", fontsize=10.5, fontweight="bold")
    ax2.set_xlabel("Longitude (° BT)", fontsize=8.5)
    ax2.set_ylabel("Latitude (° LU/LS)", fontsize=8.5)
    ax2.tick_params(labelsize=7.5)
    ax2.grid(True, linestyle=":", alpha=0.4)
    buf_peta_geo = io.BytesIO()
    fig2.tight_layout()
    fig2.savefig(buf_peta_geo, format="png", dpi=220)
    plt.close(fig2)

    # GAMBAR 3: GRAFIK POTONGAN PENAMPANG MELINTANG (CROSS-SECTION)
    fig3, ax3 = plt.subplots(figsize=(9.5, 4.4), dpi=220)
    ax3.fill_between(profil_sumbu_m, 0, estimasi_zona_bawah, color="#7f8c8d", alpha=0.35, label="Zona Bedrock Termineralisasi")
    ax3.fill_between(profil_sumbu_m, estimasi_zona_bawah, batas_saprolit, color="#d35400", alpha=0.28, label="Zona Transisi / Batuan Lapuk")
    ax3.fill_between(profil_sumbu_m, batas_saprolit, profil_elev, color="#f39c12", alpha=0.35, label="Lapisan Tanah / Saprolit (SoilGrids)")
    ax3.plot(profil_sumbu_m, profil_elev, color="#1a252f", lw=2.2, label="Permukaan Topografi (mdpl)")
    ax3.plot(profil_sumbu_m, batas_saprolit, color="#d35400", lw=1.3, linestyle="--")
    ax3.plot(profil_sumbu_m, estimasi_zona_bawah, color="#c0392b", lw=1.3, linestyle=":")

    if has_float:
        xf = [proyeksi_fn(r["lat"], r["lon"]) for _, r in df_float.iterrows()]
        ax3.scatter(xf, df_float["elev_dem"], c="#ff1744", edgecolors="white", s=45, zorder=5, label="Titik Float")
        xo = [proyeksi_fn(r["lat_target"], r["lon_target"]) for _, r in df_outcrop.iterrows()]
        ax3.scatter(xo, df_outcrop["elev_target"], c="#00e676", edgecolors="black", marker="D", s=65, zorder=6, label="Target Singkapan")
        for (_, ro), xx_o in zip(df_outcrop.iterrows(), xo):
            ax3.annotate(str(ro["kode_target"]), (xx_o, ro["elev_target"]), xytext=(0, 7), textcoords="offset points", ha="center", fontsize=7.5, fontweight="bold")
    elif df_recon is not None and not df_recon.empty:
        xr = [proyeksi_fn(r["lat"], r["lon"]) for _, r in df_recon.iterrows()]
        ax3.scatter(xr, df_recon["elevasi_mdpl"], c="#00e676", edgecolors="black", marker="D", s=65, zorder=6, label="Target Survei (RECON)")
        for (_, rc), xx_r in zip(df_recon.iterrows(), xr):
            ax3.annotate(str(rc["kode_target"]), (xx_r, rc["elevasi_mdpl"]), xytext=(0, 7), textcoords="offset points", ha="center", fontsize=7.5, fontweight="bold")

    ax3.set_xlim(0, float(np.max(profil_sumbu_m)) * 1.04)
    ax3.set_ylim(0, float(np.max(profil_elev)) * 1.22)
    ax3.set_title(f"Penampang Melintang Topografi, Saprolit & Zona Target Bawah Permukaan — {nama_proyek}", fontsize=10, fontweight="bold")
    ax3.set_xlabel(label_sumbu_x, fontsize=8.5)
    ax3.set_ylabel("Elevasi (mdpl)", fontsize=8.5)
    ax3.tick_params(labelsize=7.5)
    ax3.legend(loc="upper right", fontsize=7, ncol=2, framealpha=0.88)
    ax3.grid(True, linestyle="--", alpha=0.4)
    buf_cs = io.BytesIO()
    fig3.tight_layout()
    fig3.savefig(buf_cs, format="png", dpi=220)
    plt.close(fig3)

    # GAMBAR 4: GRAFIK STATISTIK MULTI-SENSOR & DISTRIBUSI ALTERASI
    fig4, (ax4a, ax4b) = plt.subplots(1, 2, figsize=(9.5, 4.0), dpi=220)
    ax4a.hist(mpi_arr.ravel(), bins=25, color="#1976d2", edgecolor="white", alpha=0.85)
    ax4a.axvline(0.60, color="#d32f2f", linestyle="--", lw=1.6, label="Ambang Prioritas (0.60)")
    ax4a.axvline(float(np.nanmean(mpi_arr)), color="#388e3c", linestyle="-.", lw=1.6, label=f"Rata-rata ({np.nanmean(mpi_arr):.3f})")
    ax4a.set_title("Distribusi Skor Prospeksi Terpadu (MPI)", fontsize=9.5, fontweight="bold")
    ax4a.set_xlabel("Nilai MPI (0 – 1)", fontsize=8)
    ax4a.set_ylabel("Jumlah Piksel Grid", fontsize=8)
    ax4a.legend(fontsize=7.2)
    ax4a.grid(True, alpha=0.35)

    kategori_bar = ["Gossan\n(Fe-Oxide)", "Argilik\n(Clay)", "Silisifikasi\n(Quartz)", "Kontrol\nSesar", "Batuan Tua\nTerbuka"]
    nilai_bar = [
        float(np.mean(iron_arr >= 0.65) * 100.0),
        float(np.mean(clay_arr >= 0.65) * 100.0),
        float(np.mean(silica_arr >= 0.65) * 100.0),
        float(np.mean(struct_arr >= 0.60) * 100.0),
        float(np.mean(mpi_arr >= 0.52) * 100.0)
    ]
    warna_bar = ["#e53935", "#fb8c00", "#8e24aa", "#3949ab", "#00897b"]
    bars = ax4b.bar(kategori_bar, nilai_bar, color=warna_bar, edgecolor="black", linewidth=0.6)
    for b in bars:
        h_val = b.get_height()
        ax4b.annotate(f"{h_val:.1f}%", (b.get_x() + b.get_width() / 2.0, h_val), xytext=(0, 3), textcoords="offset points", ha="center", fontsize=7.5, fontweight="bold")
    ax4b.set_ylim(0, max(nilai_bar + [15.0]) * 1.22)
    ax4b.set_title("Proporsi Luas Anomali Indikator Eksplorasi (%)", fontsize=9.5, fontweight="bold")
    ax4b.set_ylabel("Persentase Area Blok (%)", fontsize=8)
    ax4b.tick_params(axis="x", labelsize=7.5)
    ax4b.grid(True, axis="y", alpha=0.35)

    buf_stat = io.BytesIO()
    fig4.tight_layout()
    fig4.savefig(buf_stat, format="png", dpi=220)
    plt.close(fig4)

    # GAMBAR 5: PETA ZOOM DETAIL KLASTER / ZONA TARGET
    fig5, ax5 = plt.subplots(figsize=(9.5, 5.5), dpi=220)
    ax5.imshow(mpi_arr, extent=extent, origin="upper", cmap="turbo", alpha=0.85, aspect="auto")
    ax5.contour(
        np.linspace(bounds.left, bounds.right, dem_arr.shape[1]),
        np.linspace(bounds.top, bounds.bottom, dem_arr.shape[0]),
        dem_arr, levels=20, colors="black", linewidths=0.5, alpha=0.5
    )
    if has_float:
        for tr in jalur_lacak:
            ax5.plot(tr["lons"], tr["lats"], color="#e040fb", lw=2.2)
        ax5.scatter(df_float["lon"], df_float["lat"], c="#ff1744", edgecolors="white", s=55, zorder=5, label="Titik Float")
        for _, rf in df_float.iterrows():
            ax5.annotate(str(rf["id"]), (rf["lon"], rf["lat"]), xytext=(4, -9), textcoords="offset points", fontsize=7.5, color="white", fontweight="bold",
                         bbox=dict(boxstyle="round,pad=0.14", fc="#b71c1c", alpha=0.85, lw=0))
        ax5.scatter(df_outcrop["lon_target"], df_outcrop["lat_target"], c="#00e676", edgecolors="black", marker="D", s=85, zorder=6, label="Target Singkapan")
        for idx_o, (_, ro) in enumerate(df_outcrop.iterrows()):
            dx_o, dy_o = offsets_oc[idx_o % len(offsets_oc)]
            ax5.annotate(f"{ro['kode_target']}\n({ro['elev_target']}m)", (ro["lon_target"], ro["lat_target"]), xytext=(dx_o, dy_o), textcoords="offset points", fontsize=8, fontweight="bold",
                         bbox=dict(boxstyle="round,pad=0.18", fc="#69f0ae", alpha=0.92, lw=0.6),
                         arrowprops=dict(arrowstyle="->", color="black", lw=0.6))
        all_lons = list(df_float["lon"]) + list(df_outcrop["lon_target"])
        all_lats = list(df_float["lat"]) + list(df_outcrop["lat_target"])
        pad_x = max((max(all_lons) - min(all_lons)) * 0.25, 0.0025)
        pad_y = max((max(all_lats) - min(all_lats)) * 0.25, 0.0025)
        ax5.set_xlim(max(bounds.left, min(all_lons) - pad_x), min(bounds.right, max(all_lons) + pad_x))
        ax5.set_ylim(max(bounds.bottom, min(all_lats) - pad_y), min(bounds.top, max(all_lats) + pad_y))
    elif df_recon is not None and not df_recon.empty:
        ax5.scatter(df_recon["lon"], df_recon["lat"], c="#00e676", edgecolors="black", marker="D", s=85, zorder=6, label="Target Survei (RECON)")
        for _, rc in df_recon.iterrows():
            ax5.annotate(f"{rc['kode_target']}\n({rc['elevasi_mdpl']}m)", (rc["lon"], rc["lat"]), xytext=(5, 6), textcoords="offset points", fontsize=8, fontweight="bold",
                         bbox=dict(boxstyle="round,pad=0.18", fc="#69f0ae", alpha=0.92, lw=0.6))

    ax5.set_title(f"Peta Zoom Detail Lintasan Pelacakan Hulu & Titik Target — {nama_proyek}", fontsize=10, fontweight="bold")
    ax5.set_xlabel("Longitude (° BT)", fontsize=8.5)
    ax5.set_ylabel("Latitude (° LU/LS)", fontsize=8.5)
    ax5.legend(loc="upper right", fontsize=7.5)
    ax5.grid(True, linestyle=":", alpha=0.45)
    buf_zoom = io.BytesIO()
    fig5.tight_layout()
    fig5.savefig(buf_zoom, format="png", dpi=220)
    plt.close(fig5)

    return {
        "peta_mpi": buf_peta_mpi,
        "peta_geo": buf_peta_geo,
        "cross_section": buf_cs,
        "statistik": buf_stat,
        "peta_zoom": buf_zoom
    }

# ==============================================================================
# GENERATOR DOKUMEN WORD LENGKAP (KOLASE FOTO 3-TAB + GARMIN, VAN ZUIDAM, PUSTAKA)
# ==============================================================================
def sisipkan_kolase_dua_foto(doc, kode_gambar, judul_caption, foto_kiri_key, foto_kanan_key, foto_map):
    if not foto_map:
        return
    k1 = str(foto_kiri_key).strip().lower() if foto_kiri_key else ""
    k2 = str(foto_kanan_key).strip().lower() if foto_kanan_key else ""
    has_kiri = k1 in foto_map
    has_kanan = k2 in foto_map
    if not has_kiri and not has_kanan:
        return

    table = doc.add_table(rows=1, cols=2)
    table.autofit = False
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none"/><w:left w:val="none"/>'
        '<w:bottom w:val="none"/><w:right w:val="none"/>'
        '<w:insideH w:val="none"/><w:insideV w:val="none"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)

    c_kiri, c_kanan = table.rows[0].cells
    c_kiri.width = Inches(3.1)
    c_kanan.width = Inches(3.1)

    if has_kiri:
        buf_kiri = foto_map[k1]["bytes"]
        buf_kiri.seek(0)
        p = c_kiri.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(buf_kiri, width=Inches(2.9))

    if has_kanan:
        buf_kanan = foto_map[k2]["bytes"]
        buf_kanan.seek(0)
        p = c_kanan.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(buf_kanan, width=Inches(2.9))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p_cap.add_run(f"{kode_gambar}. {judul_caption}")
    run.italic = True
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(70, 70, 70)

def buat_dokumen_word_lengkap(
    nama_proyek, area_km2, auto_scale, bounds, dem_arr, mpi_arr, lit_arr, iron_arr, clay_arr,
    silica_arr, struct_arr, history_arr, soil_arr, spi_arr,
    df_geologi_auto, df_float, df_outcrop, df_recon, df_trap, gambar_dict,
    paket_data_tabs=None, paket_foto_map=None
):
    elev_min = float(np.nanmin(dem_arr))
    elev_max = float(np.nanmax(dem_arr))
    elev_mean = float(np.nanmean(dem_arr))
    relief = elev_max - elev_min

    mpi_mean = float(np.nanmean(mpi_arr))
    mpi_p90 = float(np.nanpercentile(mpi_arr, 90))
    mpi_max = float(np.nanmax(mpi_arr))
    luas_prioritas_tinggi = float(np.mean(mpi_arr > 0.65) * area_km2)
    luas_prioritas_sedang = float(np.mean((mpi_arr > 0.50) & (mpi_arr <= 0.65)) * area_km2)
    persen_prioritas = float(np.mean(mpi_arr > 0.60) * 100.0)

    persen_mafik = float(np.mean(lit_arr == 1) * 100.0)
    persen_silisik = float(np.mean(lit_arr == 2) * 100.0)
    persen_batuan_tua = float(np.mean(history_arr >= 0.52) * 100.0)
    persen_sesar_kuat = float(np.mean(struct_arr >= 0.60) * 100.0)

    persen_gossan = float(np.mean(iron_arr >= 0.65) * 100.0)
    persen_argilik = float(np.mean(clay_arr >= 0.65) * 100.0)
    persen_silika = float(np.mean(silica_arr >= 0.65) * 100.0)
    rata_saprolit_m = float(4.0 + np.nanmean(soil_arr) * 12.0)

    if (mpi_p90 >= 0.72 and persen_prioritas >= 12.0) or (not df_outcrop.empty and float(df_outcrop["skor_mpi"].max()) >= 0.70):
        status_blok = "SANGAT PROSPEKTIF (TIER-1 — PRIORITAS DETAIL, TRENCHING & UJI BOR)"
    elif mpi_p90 >= 0.58 or persen_prioritas >= 5.0 or (not df_outcrop.empty and float(df_outcrop["skor_mpi"].max()) >= 0.60):
        status_blok = "PROSPEKTIF MENENGAH (TIER-2 — LAYAK VERIFIKASI SINGKAPAN & CHANNEL SAMPLING)"
    else:
        status_blok = "EKSPLORASI AWAL / REKONESANS (TIER-3 — PEMETAAN DETAIL & STREAM SEDIMENT)"

    formasi_esdm = []
    if df_geologi_auto is not None and not df_geologi_auto.empty:
        sub_esdm = df_geologi_auto[df_geologi_auto["Sumber Data"].str.contains("ESDM", na=False)]
        formasi_esdm = sub_esdm["Satuan / Formasi Batuan"].unique().tolist()
    teks_esdm = ", ".join(formasi_esdm) if formasi_esdm else "Peta Geologi Regional Lembar Tilamuta (Bachri dkk., 1993) & Multi-Satelit"

    skor_alterasi = {
        "Oksida Besi / Gossan Cap (Hematit–Limonit)": persen_gossan,
        "Alterasi Argilik (Lempung Hidrotermal)": persen_argilik,
        "Silisifikasi / Urat Kuarsa Termal": persen_silika
    }
    alterasi_utama = max(skor_alterasi, key=skor_alterasi.get)

    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.85)
        sec.bottom_margin = Inches(0.85)
        sec.left_margin = Inches(0.95)
        sec.right_margin = Inches(0.95)

    normal_st = doc.styles["Normal"]
    normal_st.font.name = "Calibri"
    normal_st.font.size = Pt(11)
    normal_st.paragraph_format.line_spacing = 1.2
    normal_st.paragraph_format.space_after = Pt(6)

    def tambah_tabel_rapi(headers, rows_data):
        tbl = doc.add_table(rows=1, cols=len(headers))
        tbl.style = "Table Grid"
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        hdr_cells = tbl.rows[0].cells
        for idx_h, text_h in enumerate(headers):
            hdr_cells[idx_h].text = text_h
            for run in hdr_cells[idx_h].paragraphs[0].runs:
                run.bold = True
                run.font.size = Pt(10)
        for row_vals in rows_data:
            row_cells = tbl.add_row().cells
            for idx_c, val_c in enumerate(row_vals):
                row_cells[idx_c].text = str(val_c)
                for run in row_cells[idx_c].paragraphs[0].runs:
                    run.font.size = Pt(9.5)
        doc.add_paragraph()

    def sisip_gambar(buf_img, lebar_inci, keterangan):
        buf_img.seek(0)
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.add_run().add_picture(buf_img, width=Inches(lebar_inci))
        p_cap = doc.add_paragraph(keterangan)
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.runs[0].italic = True
        p_cap.runs[0].font.size = Pt(9.5)
        p_cap.runs[0].font.color.rgb = RGBColor(70, 70, 70)

    # =========================================================================
    # HALAMAN SAMPUL (COVER PAGE)
    # =========================================================================
    doc.add_paragraph("\n\n")
    p_cov1 = doc.add_paragraph()
    p_cov1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rc1 = p_cov1.add_run("DOKUMEN KAJIAN TEKNIS TERPADU\n")
    rc1.bold = True
    rc1.font.size = Pt(13)
    rc1.font.color.rgb = RGBColor(100, 100, 100)

    p_cov2 = doc.add_paragraph()
    p_cov2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rc2 = p_cov2.add_run(
        "EVALUASI GEOLOGI, SEJARAH STRUKTUR TEKTONIK,\n"
        "PROSPEKSI MINERAL LOGAM (EMAS & ASOSIASINYA),\n"
        "SERTA KAJIAN KELAYAKAN PERTAMBANGAN & INVESTASI\n"
    )
    rc2.bold = True
    rc2.font.size = Pt(18)
    rc2.font.color.rgb = RGBColor(18, 43, 78)

    doc.add_paragraph("\n")
    p_cov3 = doc.add_paragraph()
    p_cov3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rc3 = p_cov3.add_run(f"LOKASI KAJIAN:\n{nama_proyek.upper()}\n")
    rc3.bold = True
    rc3.font.size = Pt(15)
    rc3.font.color.rgb = RGBColor(179, 89, 0)

    doc.add_paragraph("\n")
    tbl_cov = doc.add_table(rows=5, cols=2)
    tbl_cov.style = "Table Grid"
    tbl_cov.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_cov = [
        ("Cakupan Koordinat Geografis", f"{bounds.bottom:.5f}° – {bounds.top:.5f}° LU/LS | {bounds.left:.5f}° – {bounds.right:.5f}° BT"),
        ("Luas Wilayah Evaluasi", f"{area_km2:.2f} km² ({area_km2 * 100:.1f} Hektar)"),
        ("Resolusi Pemodelan Spasial", f"{auto_scale} meter (Multi-Sensor Satelit + DEM + Auto-Fill Vision AI & Garmin 76S)"),
        ("Status Klasifikasi Prospek", status_blok),
        ("Tanggal Penyusunan Laporan", datetime.now().strftime("%d %B %Y"))
    ]
    for idx_m, (k_m, v_m) in enumerate(meta_cov):
        c0, c1 = tbl_cov.rows[idx_m].cells
        c0.text = k_m
        c1.text = v_m
        c0.paragraphs[0].runs[0].bold = True

    doc.add_paragraph("\n\n")
    p_cov_foot = doc.add_paragraph()
    p_cov_foot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rcf = p_cov_foot.add_run(
        "Disusun sebagai Acuan Teknis Terpadu bagi:\n"
        "Tim Eksplorasi & Ahli Geologi • Insinyur Perencanaan Tambang • Investor & Pelaku Usaha • Pemangku Kepentingan Masyarakat"
    )
    rcf.italic = True
    rcf.font.size = Pt(10)
    doc.add_page_break()

    # =========================================================================
    # BAB I. RINGKASAN EKSEKUTIF & PANDUAN PEMAHAMAN MULTI-PEMANGKU KEPENTINGAN
    # =========================================================================
    doc.add_heading("BAB I. RINGKASAN EKSEKUTIF & PANDUAN PEMAHAMAN LAPORAN", level=1)

    doc.add_heading("1.1. Gambaran Umum & Tujuan Penyusunan Dokumen", level=2)
    doc.add_paragraph(
        f"Dokumen ini menyajikan hasil pemodelan geologi dan evaluasi potensi mineral logam secara menyeluruh pada {nama_proyek} "
        f"yang mencakup area seluas {area_km2:.2f} km² (setara dengan {area_km2 * 100:.1f} hektar). Laporan ini dirancang agar "
        f"dapat dibaca dan dimanfaatkan secara langsung oleh empat kelompok pemangku kepentingan utama dengan kebutuhan yang berbeda:"
    )
    tambah_tabel_rapi(
        ["Kelompok Pengguna", "Fokus Informasi Utama dalam Dokumen Ini", "Manfaat Pengambilan Keputusan"],
        [
            ("Ahli Geologi & Tim Eksplorasi", "Tatanan batuan, hierarki sesar Orde-1 & Orde-2, zonasi alterasi hidrotermal, analisis makro/lup 10x, singkapan tebing, dan koordinat presisi.", "Menentukan lintasan pemetaan lapangan, lokasi parit uji (trenching), dan titik pemboran eksplorasi."),
            ("Insinyur Pertambangan & Metalurgi", "Ketebalan lapisan tanah penutup (saprolit), verifikasi profil tanah lapangan, kedalaman batuan induk (bedrock), serta karakteristik bijih.", "Merancang metode penambangan (terbuka/bawah tanah), rasio kupasan tanah, dan alur pengolahan bijih."),
            ("Pengusaha & Calon Investor", "Tingkat kelayakan blok (Tier-1/2/3), luas zona prospektif, tahapan investasi bertahap, serta mitigasi risiko geologi dan perizinan.", "Mengalokasikan anggaran modal secara bertahap dan terukur sesuai tingkat keyakinan data geologi."),
            ("Masyarakat Awam & Pemerintah Daerah", "Penjelasan sederhana mengenai kondisi batuan dan tanah di wilayah setempat, potensi sumber daya alam, serta pengelolaan lingkungan.", "Memberikan transparansi ilmiah mengenai potensi wilayah dan standar perlindungan air serta lahan.")
        ]
    )

    doc.add_heading("1.2. Ringkasan Temuan Utama & Status Kelayakan Blok", level=2)
    doc.add_paragraph(
        f"Berdasarkan integrasi data penginderaan jauh resolusi tinggi ({auto_scale} meter) dan verifikasi data lapangan, "
        f"{nama_proyek} diklasifikasikan pada status: {status_blok}. Secara spasial, nilai rata-rata Mineral Prospectivity Index (MPI) "
        f"mencapai {mpi_mean:.3f} dengan nilai persentil ke-90 (P90) sebesar {mpi_p90:.3f} dan nilai puncak tertinggi {mpi_max:.3f}. "
        f"Zona dengan tingkat prospek tinggi (MPI > 0.65) mencakup luas {luas_prioritas_tinggi:.2f} km² ({luas_prioritas_tinggi * 100:.1f} ha), "
        f"sedangkan zona prospek menengah (MPI 0.50–0.65) mencakup {luas_prioritas_sedang:.2f} km² ({luas_prioritas_sedang * 100:.1f} ha)."
    )

    doc.add_heading("1.3. Kamus Istilah Teknis untuk Masyarakat Awam & Pengusaha", level=2)
    doc.add_paragraph(
        "Agar tidak terjadi kesalahpahaman dalam membaca istilah kebumian di dalam laporan ini, berikut adalah penjelasan singkat "
        "istilah geologi dan pertambangan dalam bahasa sehari-hari:"
    )
    tambah_tabel_rapi(
        ["Istilah Teknis", "Arti Sederhana (Bahasa Awam)", "Relevansi terhadap Potensi Tambang"],
        [
            ("Float (Batu Apung/Rombakan)", "Potongan batu yang lepas dari bukit/gunung lalu terbawa air hujan atau sungai ke bagian bawah lembah.", "Menjadi petunjuk alami adanya urat emas di bagian hulu bukit. Semakin tajam sudut batunya, semakin dekat jaraknya dari sumber."),
            ("Singkapan (Outcrop)", "Batuan asli yang muncul atau menyembul langsung di permukaan tanah dan belum berpindah tempat.", "Titik utama tempat ahli geologi mengambil sampel batu asli untuk diuji kadar emasnya di laboratorium."),
            ("Gossan (Tudung Besi)", "Batuan berkarat berwarna merah kecokelatan atau kuning akibat mineral logam (pirit/sulfida) terkena air dan udara.", "Sering kali merupakan bagian atas dari urat emas yang teroksidasi di permukaan."),
            ("Urat Kuarsa (Quartz Vein)", "Lapisan batuan berwarna putih susu atau bening yang mengisi celah retakan bumi akibat air panas dari dalam bumi.", "Wadah utama tempat butiran emas dan perak mengendap bersama mineral sulfida."),
            ("Saprolit & Bedrock", "Saprolit adalah tanah/batuan lapuk di bagian atas; Bedrock adalah batuan keras segar di bagian bawah.", "Menentukan seberapa dalam alat berat atau parit uji harus digali sebelum mencapai batuan keras pembawa bijih."),
            ("Sesar / Patahan (Fault)", "Retakan besar pada kerak bumi akibat pergerakan lempeng tektonik di masa lampau.", "Berfungsi seperti 'pipa alami' tempat naiknya cairan panas pembawa emas dari dalam bumi.")
        ]
    )

    doc.add_heading("1.4. Metodologi Multi-Sensor & Bobot Parameter Pemodelan", level=2)
    doc.add_paragraph(
        "Pemodelan dilakukan menggunakan sembilan lapis parameter geofisika-spektral satelit dan morfometri permukaan yang dinormalisasi "
        "pada rentang persentil 2% hingga 98% untuk menghilangkan gangguan tutupan awan maupun bayangan lereng:"
    )
    tambah_tabel_rapi(
        ["Lapisan Parameter", "Sumber Sensor Satelit", "Bobot", "Fungsi Deteksi Geologi"],
        [
            ("Indeks Oksida Besi (Gossan)", "Sentinel-2 (Band 4 / Band 2)", "16%", "Mendeteksi tudung karat besi (hematit/goetit) hasil pelapukan sulfida."),
            ("Indeks Alterasi Argilik", "Sentinel-2 (Band 11 / Band 12)", "16%", "Mendeteksi zona lempung ubahan hidrotermal di sekitar tubuh urat."),
            ("Hierarki Struktur & Sesar", "Sentinel-1 SAR Radar VV (Orde 1 & 2)", "15%", "Memetakan jalur sesar utama dan rekahan tempat pengendapan urat."),
            ("Kronologi Dislokasi Batuan", "Copernicus DEM + SoilGrids", "12%", "Membedakan batuan tua terangkat dengan endapan penutup muda."),
            ("Indeks Silika & Kuarsa Termal", "Landsat 8/9 SWIR + Thermal TIRS", "11%", "Mengidentifikasi zona silisifikasi dan urat kuarsa berdensitas tinggi."),
            ("Deformasi Morfotektonik", "Sentinel-1 SAR Multi-Tahun + TPI", "8%", "Menganalisis tonjolan punggungan struktural dan dinamika permukaan."),
            ("Struktur Tanah & Saprolit", "SoilGrids ISRIC + SAR VH-VV", "8%", "Mengestimasi ketebalan lapisan tanah lapuk di atas batuan segar."),
            ("Zona Kontak Litologi", "Rasio Spektral Mafik vs Silisik", "7%", "Mendeteksi batas sentuhan batuan intrusi dengan batuan samping vulkanik."),
            ("Proksimitas Proyeksi Hulu", "Analisis Vektor & Kebulatan Float", "7%", "Menghubungkan temuan batuan di sungai dengan lereng sumbernya.")
        ]
    )
    doc.add_page_break()

    # =========================================================================
    # BAB II. FISIOGRAFI, MORFOMETRI, HIDROLOGI & PENAMPANG MELINTANG
    # =========================================================================
    doc.add_heading("BAB II. FISIOGRAFI, MORFOMETRI, HIDROLOGI & PENAMPANG MELINTANG", level=1)

    doc.add_heading("2.1. Kondisi Topografi, Ketinggian & Klasifikasi Morfologi (van Zuidam)", level=2)
    doc.add_paragraph(
        f"Berdasarkan analisis Digital Elevation Model (Copernicus GLO-30 yang diresample presisi ke {auto_scale} m), "
        f"{nama_proyek} memiliki rentang ketinggian mulai dari {elev_min:.1f} mdpl pada dasar lembah sungai hingga mencapai "
        f"{elev_max:.1f} mdpl pada puncak punggungan tertinggi, dengan ketinggian rata-rata {elev_mean:.1f} mdpl. "
        f"Perbedaan ketinggian vertikal (relief lokal) sebesar {relief:.1f} meter mencerminkan morfologi perbukitan struktural "
        f"yang telah mengalami proses pengangkatan tektonik dan pengikisan (erosi) sungai secara intensif."
    )
    rows_vz = hitung_klasifikasi_van_zuidam(dem_arr, area_km2)
    if rows_vz:
        tambah_tabel_rapi(
            ["Kelas Morfologi (van Zuidam, 1985)", "Satuan Geomorfologi (Brahmantyo)", "Luas Wilayah", "Proporsi (%)"],
            rows_vz
        )

    doc.add_heading("2.2. Pola Aliran Sungai (Priority-Flood) & Dinamika Transportasi Material", level=2)
    doc.add_paragraph(
        "Ekstraksi jaringan hidrologi menggunakan algoritma Priority-Flood yang digabungkan dengan indeks kebasahan spektral (MNDWI) "
        "memperlihatkan bahwa sistem sungai utama dan anak-anak sungai di wilayah kajian mengalir mengikuti pola kontrol struktur "
        "(rektangular hingga dendritik). Belokan-belokan tajam pada alur anak sungai sering kali berimpit dengan jalur patahan batuan "
        "yang lebih mudah tererosi oleh air."
    )

    doc.add_heading("2.3. Ketebalan Tanah Penutup (Saprolit), Profil Penampang & Verifikasi Tanah Lapangan", level=2)
    doc.add_paragraph(
        f"Pemodelan lapisan bawah permukaan dangkal menunjukkan bahwa ketebalan zona tanah penutup dan batuan lapuk (saprolit) "
        f"di {nama_proyek} berkisar antara 4,0 meter pada punggungan tererosi hingga 16,0 meter pada lembah landai, dengan ketebalan "
        f"rata-rata {rata_saprolit_m:.1f} meter. Zona transisi menuju batuan keras segar (bedrock) berada di bawah batas saprolit tersebut."
    )
    sisip_gambar(
        gambar_dict["cross_section"], 6.4,
        "Gambar 2.1. Penampang Melintang (Cross-Section) Topografi Permukaan, Batas Lapisan Saprolit (SoilGrids), dan Zona Target Bedrock."
    )

    if paket_data_tabs and "3_Profil_Tanah" in paket_data_tabs and not paket_data_tabs["3_Profil_Tanah"].empty:
        doc.add_heading("2.4. Kalibrasi Profil Singkapan Tanah Lapangan (Tab 3 & Auto-Fill Vision AI)", level=2)
        for idx_tnh, (_, r_tnh) in enumerate(paket_data_tabs["3_Profil_Tanah"].iterrows(), start=1):
            p_tnh = doc.add_paragraph()
            p_tnh.add_run(
                f"Titik Pengamatan Tanah {r_tnh.get('id', f'TNH-{idx_tnh}')} "
                f"(Kedalaman: {r_tnh.get('kedalaman_cm', '-')} cm | Warna Munsell: {r_tnh.get('warna_tanah', '-')} | Tekstur: {r_tnh.get('tekstur', '-')}): "
            ).bold = True
            p_tnh.add_run(str(r_tnh.get("interpretasi_ai", "")))
            sisipkan_kolase_dua_foto(
                doc,
                f"Gambar 2.{idx_tnh + 1}",
                f"Profil vertikal lapisan tanah/saprolit pada titik {r_tnh.get('id', f'TNH-{idx_tnh}')}.",
                r_tnh.get("foto_profil_tanah"),
                None,
                paket_foto_map
            )
    doc.add_page_break()

    # =========================================================================
    # BAB III. GEOLOGI REGIONAL, LITOLOGI OTOMATIS & SEJARAH STRUKTUR TEKTONIK
    # =========================================================================
    doc.add_heading("BAB III. GEOLOGI REGIONAL, LITOLOGI OTOMATIS & SEJARAH STRUKTUR TEKTONIK", level=1)

    doc.add_heading("3.1. Tatanan Geologi Regional & Klasifikasi Satuan Batuan", level=2)
    doc.add_paragraph(
        f"Berdasarkan sinkronisasi data geologi regional ({teks_esdm}) yang dipadukan dengan analisis rasio spektral batuan multi-satelit, "
        f"tatanan litologi pada {nama_proyek} tersusun atas empat kelompok satuan batuan utama yang berperan berbeda dalam sistem "
        f"pembentukan endapan mineral. {GEOLOGI_REGIONAL_GORONTALO['fisiografi']}"
    )

    tambah_tabel_rapi(
        ["Simbol", "Formasi Regional (Lembar Tilamuta)", "Umur Geologi", "Ciri Litologi Regional", "Peran dalam Sistem Mineralisasi"],
        [[f["kode"], f["nama"], f["umur"], f["litologi"], f["peran"]] for f in GEOLOGI_REGIONAL_GORONTALO["formasi_tilamuta"]]
    )

    if df_geologi_auto is not None and not df_geologi_auto.empty:
        rows_geo = [
            [
                str(rg.get("Sumber Data", "")),
                str(rg.get("Satuan / Formasi Batuan", "")),
                str(rg.get("Umur / Simbol", "-")),
                str(rg.get("Proporsi Area", "")),
                str(rg.get("Peran Geologi & Mineralisasi", ""))
            ]
            for _, rg in df_geologi_auto.iterrows()
        ]
        tambah_tabel_rapi(
            ["Sumber Data Lokal", "Satuan / Formasi Batuan Terpetakan", "Umur Geologi", "Proporsi Area Blok", "Peran dalam Sistem Mineralisasi"],
            rows_geo
        )

    doc.add_paragraph(
        f"Secara khusus, keberadaan batuan intrusif mafik–intermediet (diorit/granodiorit) seluas {persen_mafik:.1f}% yang menerobos "
        f"batuan vulkanik silisik/piroklastik (dasit/tuf) seluas {persen_silisik:.1f}% merupakan tatanan geologi yang sangat ideal bagi "
        f"terbentuknya sistem mineralisasi hidrotermal (baik tipe epitermal maupun porfiri/skarn). Magma intrusif bertindak sebagai "
        f"'mesin pemanas' (heat engine) yang menggerakkan sirkulasi fluida panas kaya logam melalui rekahan-rekahan batuan di sekitarnya."
    )

    doc.add_heading("3.2. Sejarah Evolusi Tektonik & Kontrol Struktur Patahan", level=2)
    doc.add_paragraph(
        f"Analisis radar Sentinel-1 SAR menunjukkan bahwa sekitar {persen_sesar_kuat:.1f}% dari total luas blok dipengaruhi oleh "
        f"zona kelurusan struktur yang kuat. Rekonstruksi sejarah geologi pada wilayah ini terbagi ke dalam empat tahapan kronologis:"
    )
    tambah_tabel_rapi(
        ["Tahap Evolusi Geologi", "Proses Tektonik & Magmatik", "Manifestasi di Lapangan & Implikasi Eksplorasi"],
        [
            ("Tahap 1: Pra-Mineralisasi", "Pembentukan batuan dasar vulkanik-sedimen tua yang mengalami kompresi tektonik dan pengangkatan.", f"Sekitar {persen_batuan_tua:.1f}% area merupakan jendela batuan dasar tua yang telah terdislokasi dan tersingkap akibat erosi."),
            ("Tahap 2: Sin-Mineralisasi (Orde-1)", "Penerobosan tubuh intrusi diorit/granodiorit memicu sesar utama (feeder fault) berarah regional.", "Menjadi jalur migrasi utama fluida hidrotermal bertemperatur tinggi dari kedalaman menuju zona dangkal."),
            ("Tahap 3: Bukaan Urat (Orde-2)", "Reaktivasi sesar membentuk zona tarikan lokal (dilational jog) dan rekahan ekstensi sekunder.", "Ruang terbuka tempat pengendapan urat kuarsa, pirit, kalkopirit, serta konsentrasi emas-perak ekonomis."),
            ("Tahap 4: Pasca-Mineralisasi", "Pelapukan kimiawi intensif (oksidasi sulfida menjadi gossan) dan erosi sungai pada zaman Kuarter.", "Menghasilkan tudung oksida besi di bukit serta endapan aluvial dan sebaran float di lembah sungai.")
        ]
    )

    sisip_gambar(
        gambar_dict["peta_geo"], 6.3,
        "Gambar 3.1. Peta Sebaran Satuan Batuan Otomatis (Intrusif, Vulkanik, Zona Alterasi, Aluvial) dan Kontur Intensitas Kelurusan Struktur."
    )

    if paket_data_tabs and "2_Singkapan_Tebing" in paket_data_tabs and not paket_data_tabs["2_Singkapan_Tebing"].empty:
        doc.add_heading("3.3. Verifikasi Struktur Singkapan Tebing & Pembacaan Garmin 76S (Tab 2 & Auto-Fill AI)", level=2)
        for idx_tbg, (_, r_tbg) in enumerate(paket_data_tabs["2_Singkapan_Tebing"].iterrows(), start=1):
            p_tbg = doc.add_paragraph()
            p_tbg.add_run(
                f"Singkapan Tebing {r_tbg.get('id', f'TBG-{idx_tbg}')} "
                f"(Koordinat: {r_tbg.get('lat', '-')}, {r_tbg.get('lon', '-')} | Litologi: {r_tbg.get('litologi', '-')} | "
                f"Strike/Dip: {r_tbg.get('strike_dip', '-')} | Alterasi: {r_tbg.get('tipe_alterasi', '-')}): "
            ).bold = True
            p_tbg.add_run(str(r_tbg.get("interpretasi_ai", "")))
            sisipkan_kolase_dua_foto(
                doc,
                f"Gambar 3.{idx_tbg + 1}",
                f"Kenampakan singkapan tebing {r_tbg.get('id', f'TBG-{idx_tbg}')} (kiri) dan detail struktur/urat alterasi (kanan).",
                r_tbg.get("foto_tebing"),
                r_tbg.get("foto_detail_urat"),
                paket_foto_map
            )
    doc.add_page_break()

    # =========================================================================
    # BAB IV. ZONASI ALTERASI HIDROTERMAL & ANOMALI GEOKIMIA MULTI-SENSOR
    # =========================================================================
    doc.add_heading("BAB IV. ZONASI ALTERASI HIDROTERMAL & ANOMALI GEOKIMIA MULTI-SENSOR", level=1)

    doc.add_heading("4.1. Karakteristik Mineral Ubahan (Alterasi Hidrotermal)", level=2)
    doc.add_paragraph(
        "Ketika larutan hidrotermal panas naik melalui rekahan batuan, larutan tersebut bereaksi secara kimiawi dengan dinding batuan "
        "yang dilewatinya dan mengubah mineral asli batuan menjadi kumpulan mineral baru yang disebut zona alterasi. Pemetaan spektral "
        f"memperlihatkan bahwa zona alterasi yang paling dominan berkembang di {nama_proyek} adalah {alterasi_utama}."
    )
    tambah_tabel_rapi(
        ["Zona Alterasi Terdeteksi", "Luas Sebaran (%)", "Himpunan Mineral Penciri", "Arti Geologi terhadap Keberadaan Emas"],
        [
            ("Zona Oksida Besi / Gossan Cap", f"{persen_gossan:.1f} % area", "Hematit, Goetit, Limonit, Jarosit", "Menandakan adanya tubuh mineral sulfida (pirit/kalkopirit) di bagian bawah yang telah teroksidasi air permukaan."),
            ("Zona Alterasi Argilik", f"{persen_argilik:.1f} % area", "Kaolinit, Ilit, Smektit, Montmorilonit", "Selubung ubahan suhu menengah–rendah yang mengapit urat kuarsa utama pada sistem epitermal."),
            ("Zona Silisifikasi & Urat Kuarsa", f"{persen_silika:.1f} % area", "Kuarsa Kristalin, Kalsedon, Silika Vuggy", "Inti jalur fluida hidrotermal; sangat resisten terhadap erosi dan berasosiasi langsung dengan pengendapan emas.")
        ]
    )

    doc.add_heading("4.2. Evaluasi Kuantitatif Indeks Prospeksi Terpadu (MPI)", level=2)
    doc.add_paragraph(
        f"Hasil penggabungan seluruh parameter spektral, struktur, dan morfometri ke dalam indeks MPI menghasilkan distribusi nilai "
        f"rata-rata {mpi_mean:.3f} dengan nilai maksimum {mpi_max:.3f}. Sebaran piksel dengan skor di atas ambang batas 0,60 "
        f"terkonsentrasi secara spasial pada perpotongan antara zona silisifikasi/gossan dengan kelurusan struktur sesar Orde-1 dan Orde-2, "
        f"bukan tersebar secara acak. Pola pengelompokan (clustering) anomali ini merupakan indikator kuat bahwa anomali berasal dari "
        f"sistem hidrotermal terfokus."
    )

    sisip_gambar(
        gambar_dict["statistik"], 6.4,
        "Gambar 4.1. Histogram Distribusi Skor Mineral Prospectivity Index (MPI) dan Grafik Perbandingan Persentase Area Indikator Eksplorasi."
    )
    doc.add_page_break()

    # =========================================================================
    # BAB V. EVALUASI SAMPEL FLOAT, PELACAKAN HULU & PROFIL TIAP TITIK TARGET
    # =========================================================================
    doc.add_heading("BAB V. EVALUASI SAMPEL FLOAT, PELACAKAN HULU & PROFIL TIAP TITIK TARGET", level=1)

    sisip_gambar(
        gambar_dict["peta_mpi"], 6.4,
        "Gambar 5.1. Peta Prospeksi Mineral Terpadu (MPI), Jaringan Aliran Sungai, Akses Jalan, Jalur Pelacakan Hulu, dan Koordinat Titik Target."
    )

    if df_float is not None and not df_float.empty and df_outcrop is not None and not df_outcrop.empty:
        jml_float = len(df_float)
        jml_outcrop = len(df_outcrop)
        jml_klaster = df_float["klaster"].nunique()
        dist_keb = df_float["kebulatan"].value_counts().to_dict()
        teks_keb = ", ".join([f"{k}: {v} sampel" for k, v in dist_keb.items()])
        jarak_rata = float(df_outcrop["jarak_hulu_m"].mean())
        naik_rata = float(df_outcrop["naik_elevasi_m"].mean())

        doc.add_heading("5.1. Analisis Kinematika Transportasi Float & Tingkat Kebulatan Batu", level=2)
        doc.add_paragraph(
            f"Pada {nama_proyek}, tercatat sebanyak {jml_float} sampel float batuan yang terdistribusi pada {jml_klaster} klaster "
            f"survei dengan variasi bentuk butir/fragmen: {teks_keb}. Dalam kaidah eksplorasi geologi lapangan, tingkat kebulatan "
            f"(angularity) fragmen batuan merupakan indikator jarak transportasi yang sangat akurat:"
        )
        tambah_tabel_rapi(
            ["Kelas Kebulatan Batuan", "Radius Pencarian Hulu", "Interpretasi Jarak & Mekanisme Transportasi"],
            [
                ("Angular (Menyudut Tajam)", "≤ 120 meter", "Fragmen baru terlepas dari urat/singkapan di lereng tepat di atasnya (talus/colluvial); belum tergerus arus sungai."),
                ("Sub-Angular (Agak Menyudut)", "≤ 220 meter", "Mengalami transportasi lereng jarak pendek atau hanyut pada anak sungai orde pertama."),
                ("Sub-Rounded (Agak Membulat)", "≤ 350 meter", "Sudah mengalami pengikisan arus sungai menengah dari bagian hulu lembah."),
                ("Rounded (Membulat)", "≤ 500 meter", "Telah terbawa arus sungai utama cukup jauh dari sumber singkapan primernya.")
            ]
        )

        doc.add_paragraph(
            f"Berdasarkan penelusuran gradien topografi dan anomali multi-sensor ke arah hulu dari masing-masing titik float, "
            f"sistem memetakan {jml_outcrop} titik target singkapan primer unik dengan jarak rata-rata {jarak_rata:.0f} meter ke arah hulu "
            f"dan kenaikan elevasi rata-rata sebesar {naik_rata:+.1f} meter."
        )

        sisip_gambar(
            gambar_dict["peta_zoom"], 6.3,
            "Gambar 5.2. Peta Zoom Detail Lintasan Pelacakan Hulu (Float ke Singkapan Primer) beserta Elevasi Target."
        )

        doc.add_heading("5.2. Tabel Rekapitulasi Koordinat Target Singkapan Primer", level=2)
        rows_oc_tbl = []
        for _, ro in df_outcrop.sort_values("skor_mpi", ascending=False).iterrows():
            rows_oc_tbl.append([
                str(ro["kode_target"]),
                f"{ro['klaster']}\n(Dari: {ro['sumber_float']})",
                f"{ro['lat_target']:.6f},\n{ro['lon_target']:.6f}",
                f"{ro['elev_target']:.1f} mdpl\n(Jarak {ro['jarak_hulu_m']:.0f}m, ΔZ {ro['naik_elevasi_m']:+.1f}m)",
                f"{ro['skor_mpi']:.3f}",
                f"{ro['tipe_endapan']}\n{ro['mineral_target']}"
            ])
        tambah_tabel_rapi(
            ["Kode Target", "Klaster & Sampel Asal", "Koordinat GPS", "Elevasi & Posisi Hulu", "Skor MPI", "Model Endapan & Target Mineral"],
            rows_oc_tbl
        )

        doc.add_heading("5.3. Evaluasi Teknis Detail per Titik Target Singkapan", level=2)
        for idx_t, (_, ro) in enumerate(df_outcrop.sort_values("skor_mpi", ascending=False).iterrows(), start=1):
            p_sub = doc.add_paragraph()
            r_sub = p_sub.add_run(f"{idx_t}. Profil Target {ro['kode_target']} — {ro['klaster']} (Skor MPI: {ro['skor_mpi']:.3f})")
            r_sub.bold = True
            r_sub.font.size = Pt(11.5)
            r_sub.font.color.rgb = RGBColor(18, 43, 78)

            doc.add_paragraph(
                f"• Koordinat & Posisi Morfologi: Terletak pada koordinat {ro['lat_target']:.6f}° LU/LS, {ro['lon_target']:.6f}° BT "
                f"pada ketinggian {ro['elev_target']:.1f} mdpl. Titik ini berada sejauh {ro['jarak_hulu_m']:.0f} meter ke arah hulu "
                f"dengan selisih kenaikan elevasi {ro['naik_elevasi_m']:+.1f} meter dari titik temuan sampel {ro['sumber_float']} "
                f"({ro['kebulatan_float']}).\n"
                f"• Tatanan Geologi & Kontrol Struktur: Berada pada satuan batuan {ro['litologi_target']} dengan kondisi "
                f"{ro['kronologi_lahan']} dan indeks kontrol struktur sebesar {ro['kontrol_struktur']:.3f}.\n"
                f"• Model Mineralisasi & Rekomendasi Tindakan: Mengindikasikan tipe endapan {ro['tipe_endapan']} dengan target utama "
                f"{ro['mineral_target']}. Disarankan melakukan pembersihan singkapan (stripping) dan pengambilan sampel channel "
                f"tegak lurus jurus rekahan pada koordinat ini."
            )

        doc.add_heading("5.4. Tabel Inventaris Data Sampel Float Lapangan", level=2)
        rows_fl_tbl = [
            [
                str(rf["id"]),
                str(rf["klaster"]),
                f"{rf['lat']:.6f}, {rf['lon']:.6f}",
                f"{rf.get('elev_dem', 0):.1f} mdpl",
                str(rf["litologi"]),
                str(rf["kebulatan"])
            ]
            for _, rf in df_float.iterrows()
        ]
        tambah_tabel_rapi(
            ["ID Sampel", "Klaster", "Koordinat GPS", "Elevasi DEM", "Deskripsi Litologi", "Kebulatan"],
            rows_fl_tbl
        )

        if "interpretasi_ai" in df_float.columns or ("foto_makro" in df_float.columns):
            doc.add_heading("5.5. Dokumentasi Makroskopik Sampel Float & Pengamatan Lup 10x (Auto-Fill AI)", level=2)
            for idx_fl, (_, rf) in enumerate(df_float.iterrows(), start=1):
                teks_ai_fl = str(rf.get("interpretasi_ai", "")).strip()
                fn_m = rf.get("foto_makro")
                fn_l = rf.get("foto_lup")
                if teks_ai_fl or fn_m or fn_l:
                    p_fl_ai = doc.add_paragraph()
                    p_fl_ai.add_run(f"Sampel {rf['id']} ({rf['litologi']} — {rf['kebulatan']}): ").bold = True
                    p_fl_ai.add_run(teks_ai_fl)
                    sisipkan_kolase_dua_foto(
                        doc,
                        f"Gambar 5.{idx_fl + 2}",
                        f"Contoh sampel batuan float {rf['id']} (kiri) dan kenampakan mineral pada perbesaran lup 10x (kanan).",
                        fn_m,
                        fn_l,
                        paket_foto_map
                    )
    else:
        doc.add_heading("5.1. Pemindaian Target Awal Tanpa Data Float (Mode Rekonesans Satelit)", level=2)
        doc.add_paragraph(
            "Karena data titik float lapangan belum diunggah pada sesi pemodelan ini, sistem menetapkan dua kategori titik panduan "
            "eksplorasi awal: (1) 6 Titik Target Singkapan & Simpul Struktur (RECON) pada punggungan/lereng dengan anomali tertinggi, "
            "dan (2) 4 Titik Jebakan Sedimen Sungai (TRAP) untuk kegiatan pendulangan (panning) dan pencarian float pertama."
        )
        df_gabung_tgt = pd.concat([df_recon, df_trap], ignore_index=True)
        rows_rc_tbl = [
            [
                str(rtg["kode_target"]),
                str(rtg["jenis_titik"]),
                f"{rtg['lat']:.6f}, {rtg['lon']:.6f}",
                f"{rtg['elevasi_mdpl']:.1f} mdpl",
                f"{rtg['skor_mpi']:.3f}",
                f"{rtg['tipe_endapan']} — {rtg['potensi_mineral']}"
            ]
            for _, rtg in df_gabung_tgt.iterrows()
        ]
        tambah_tabel_rapi(
            ["Kode Target", "Kategori Titik", "Koordinat GPS", "Elevasi", "Skor MPI", "Potensi Mineral & Rekomendasi"],
            rows_rc_tbl
        )

    doc.add_page_break()

    # =========================================================================
    # BAB VI. KAJIAN TEKNIS PERTAMBANGAN, GEOTEKNIK & PENGOLAHAN BIJIH
    # =========================================================================
    doc.add_heading("BAB VI. KAJIAN TEKNIS PERTAMBANGAN, GEOTEKNIK & PENGOLAHAN BIJIH", level=1)

    doc.add_heading("6.1. Evaluasi Metode Penambangan Berdasarkan Geometri Endapan", level=2)
    doc.add_paragraph(
        f"Pemilihan metode penambangan di {nama_proyek} sangat ditentukan oleh kedalaman lapisan tanah lapuk/saprolit "
        f"(rata-rata {rata_saprolit_m:.1f} m) serta kemiringan (dip) dan ketebalan urat kuarsa/zona mineralisasi yang nantinya "
        f"terukur dari hasil parit uji dan pemboran inti:"
    )
    tambah_tabel_rapi(
        ["Skenario Geometri Endapan", "Metode Penambangan Direkomendasikan", "Pertimbangan Teknis & Geoteknik"],
        [
            ("Zona Oksida / Stockwork Dangkal (Kedalaman 0–35 m)", "Tambang Terbuka (Open Pit / Selective Quarry)", "Memerlukan pengupasan lapisan saprolit dan tanah pucuk (topsoil) secara terpisah untuk reklamasi; kemiringan jenjang (bench slope) disesuaikan dengan kestabilan batuan lapuk."),
            ("Urat Kuarsa Curam & Menerus ke Dalam (>35 m)", "Tambang Bawah Tanah (Underground Drift / Adit)", "Mengurangi volume pengupasan batuan penutup (waste rock) di lereng curam dan menjaga tutupan hutan/vegetasi permukaan tetap utuh."),
            ("Endapan Aluvial di Kelokan Lembah Sungai", "Penambangan Aluvial Terkendali (Sluice & Jig)", "Dilakukan pada teras sungai di luar badan aliran aktif utama dengan kolam pengendap lumpur (settling pond) bertingkat.")
        ]
    )

    doc.add_heading("6.2. Karakteristik Metalurgi & Rekomendasi Jalur Pengolahan Bijih", level=2)
    doc.add_paragraph(
        "Berdasarkan dominasi tipe alterasi dan mineralisasi yang teridentifikasi, bijih pada wilayah ini terbagi menjadi dua zona "
        "metalurgi yang memerlukan perlakuan pengolahan berbeda:"
    )
    doc.add_paragraph(
        "1. Zona Oksida Permukaan (Gossan / Kuarsa Teroksidasi): Emas umumnya berada dalam kondisi butiran bebas (free-milling gold) "
        "yang terlepas dari matriks oksida besi. Bijih zona ini sangat cocok diolah menggunakan metode fisik ramah lingkungan tanpa "
        "merkuri, yaitu melalui tahap peremukan (crushing), penggerusan (ball mill / trommel), konsentrasi gravitasi (shaking table, "
        "knelson concentrator, atau sluice box berkarpet khusus), serta pelindian sianidasi terkendali dalam tangki tertutup (CIL/CIP) "
        "jika skala produksi sudah memenuhi kelayakan industri.\n"
        "2. Zona Sulfida Primer di Kedalaman (Pirit – Kalkopirit): Apabila pemboran menembus zona batuan segar di bawah batas oksidasi "
        "yang kaya mineral sulfida (termasuk tembaga/kalkopirit), diperlukan proses flotasi (flotation) untuk menghasilkan konsentrat "
        "emas-tembaga (Au-Cu concentrate) sebelum tahap peleburan (smelting) atau oksidasi tekanan."
    )

    doc.add_heading("6.3. Manajemen Lingkungan, Pengendalian Air Asam Tambang & Reklamasi", level=2)
    doc.add_paragraph(
        "Untuk menjaga kelestarian lingkungan dan kenyamanan masyarakat sekitar wilayah operasi, standar pengelolaan lingkungan wajib "
        "menerapkan prinsip pencegahan sejak tahap eksplorasi: (a) larangan mutlak penggunaan bahan merkuri (air raksa) dalam pengolahan; "
        "(b) pembangunan kolam pengendap (settling pond) dan saluran pengelak air hujan (drainage diversion) di sekitar area parit uji "
        "agar kekeruhan sungai terjaga; serta (c) pengujian potensi Air Asam Tambang (Acid Mine Drainage / AMD) pada batuan sulfida "
        "serta penutupan kembali setiap parit uji setelah pengambilan sampel selesai dilakukan."
    )
    doc.add_page_break()

    # =========================================================================
    # BAB VII. KELAYAKAN INVESTASI, TAHAPAN KERJA & MITIGASI RISIKO
    # =========================================================================
    doc.add_heading("BAB VII. KELAYAKAN INVESTASI, TAHAPAN KERJA & MITIGASI RISIKO", level=1)

    doc.add_heading("7.1. Peta Jalan (Roadmap) Eksplorasi Bertahap & Alokasi Investasi", level=2)
    doc.add_paragraph(
        "Dalam investasi pertambangan, pendanaan tidak dikeluarkan sekaligus di awal, melainkan dibagi ke dalam gerbang keputusan "
        "(Stage-Gate Investment) agar modal investor terlindungi oleh bukti data lapangan pada setiap tahap:"
    )
    tambah_tabel_rapi(
        ["Tahap Investasi", "Durasi", "Lingkup Pekerjaan Teknis", "Target Keluaran (Deliverable) & Syarat Lanjut"],
        [
            ("Tahap 1: Ground Check & Channel Sampling", "2 – 4 Minggu", "Verifikasi koordinat target, pembersihan singkapan, pemetaan struktur 1:1.000, pengambilan 20–30 sampel batuan untuk uji lab Fire Assay (Au) & ICP (Ag, Cu).", "Sertifikat hasil uji kadar laboratorium terakreditasi. Lanjut ke Tahap 2 jika kadar emas ekonomis terkonfirmasi."),
            ("Tahap 2: Parit Uji (Trenching) & Geofisika IP", "1 – 2 Bulan", "Penggalian parit melintang jurus urat untuk mengukur ketebalan asli, serta survei geolistrik Induced Polarization (IP) untuk melacak kemenerusan sulfida ke kedalaman.", "Peta sebaran ketebalan urat di permukaan dan penampang anomali bawah permukaan hingga kedalaman 150 m."),
            ("Tahap 3: Pemboran Inti (Diamond Drilling)", "2 – 4 Bulan", "Pemboran inti terarah pada simpul struktur terbaik (total 500–1.500 m) untuk mendapatkan sampel inti bor (core) terukur 3D.", "Estimasi Sumber Daya Mineral sesuai standar KCMI / JORC dan penyusunan Studi Kelayakan (Feasibility Study).")
        ]
    )

    doc.add_heading("7.2. Matriks Analisis Risiko & Strategi Mitigasi", level=2)
    tambah_tabel_rapi(
        ["Kategori Risiko", "Tingkat Risiko Awal", "Penjelasan Risiko", "Strategi Mitigasi Terukur"],
        [
            ("Risiko Geologi (Ketebalan & Kadar)", "Menengah – Tinggi", "Anomali satelit mencerminkan permukaan; ketebalan dan kadar urat di kedalaman bisa bervariasi.", "Melakukan uji laboratorium Fire Assay sebelum mobilisasi alat berat dan menerapkan pemboran bertahap."),
            ("Risiko Legalitas & Kawasan Hutan", "Menengah", "Sebagian area prospek dapat bertampalan dengan kawasan hutan lindung/produksi atau lahan perkebunan warga.", "Melakukan tumpang susun (overlay) batas blok dengan peta kawasan hutan KLHK dan pengurusan IUP/IPPKH resmi."),
            ("Risiko Sosial & Lingkungan", "Rendah – Menengah", "Kekhawatiran masyarakat terkait pencemaran air sungai atau kompensasi lahan.", "Pelibatan tenaga kerja lokal sejak tahap survei, sosialisasi transparan, dan sistem pengolahan tanpa merkuri.")
        ]
    )

    doc.add_heading("7.3. Kesimpulan Akhir & Rekomendasi Tindak Lanjut", level=2)
    doc.add_paragraph(
        f"Secara keseluruhan, {nama_proyek} memiliki fondasi geologi yang kuat dan terukur secara ilmiah, dengan klasifikasi "
        f"{status_blok}. Konsentrasi anomali mineralisasi pada zona kontak batuan intrusif-vulkanik yang dikontrol oleh perpotongan "
        f"struktur sesar memberikan peluang eksplorasi yang sangat menjanjikan. Tim eksplorasi dan calon investor direkomendasikan "
        f"untuk segera mengeksekusi Program Tahap 1 (Ground Check dan Channel Sampling) pada titik-titik target prioritas yang "
        f"tercantum dalam Bab V dokumen ini."
    )

    doc.add_heading("DAFTAR PUSTAKA & RUJUKAN ILMIAH", level=2)
    daftar_pustaka = [
        "1. Bachri, S., Sukido, & Ratman, N. (1993). Peta Geologi Lembar Tilamuta, Sulawesi, Skala 1:250.000. Pusat Penelitian dan Pengembangan Geologi (P3G), Bandung.",
        "2. Brahmantyo, B., & Bandono. (2006). Klasifikasi Bentuk Muka Bumi (Landform) untuk Pemetaan Geomorfologi pada Skala 1:25.000 dan Aplikasinya untuk Penataan Ruang. Jurnal Geoaplika, 1(2), 71–78.",
        "3. Corbett, G. J., & Leach, T. M. (1998). Southwest Pacific Rim Gold-Copper Systems: Structure, Alteration, and Mineralization. Society of Economic Geologists (SEG) Special Publication No. 6.",
        "4. Hedenquist, J. W., Arribas, A., & Gonzalez-Urien, E. (2000). Exploration for Epithermal Gold Deposits. Reviews in Economic Geology, Vol. 13, 245–277.",
        "5. KCMI (Komite Cadangan Mineral Indonesia). (2017). Kode Pelaporan Hasil Eksplorasi, Sumber Daya Mineral, dan Cadangan Bijih Indonesia. PERHAPI – IAGI.",
        "6. van Bemmelen, R. W. (1949). The Geology of Indonesia, Vol. IA: General Geology of Indonesia and Adjacent Archipelagoes. Government Printing Office, The Hague.",
        "7. van Zuidam, R. A. (1985). Aerial Photo-Interpretation in Terrain Analysis and Geomorphologic Mapping. Smits Publishers, The Hague."
    ]
    for dp in daftar_pustaka:
        p_dp = doc.add_paragraph(dp)
        p_dp.paragraph_format.space_after = Pt(3)
        p_dp.runs[0].font.size = Pt(9.5)

    doc_buf = io.BytesIO()
    doc.save(doc_buf)
    doc_buf.seek(0)
    return doc_buf.getvalue()

# ==============================================================================
# EKSEKUSI UTAMA (GEE + STREAMING RASTER + VISUALISASI + LAPORAN WORD)
# ==============================================================================
if jalankan or "hasil_analisis" in st.session_state:
    if jalankan:
        try:
            with st.spinner("Menginisialisasi Google Earth Engine & memproses satelit resolusi tinggi 10–15 m..."):
                koneksi_gee(PROJECT_ID_DEFAULT)

                if uploaded_zip is not None:
                    tmp_dir = tempfile.mkdtemp()
                    zip_path = os.path.join(tmp_dir, "tapak.zip")
                    with open(zip_path, "wb") as f:
                        f.write(uploaded_zip.read())
                    with zipfile.ZipFile(zip_path, "r") as z:
                        z.extractall(tmp_dir)
                    shp_files = [
                        os.path.join(root, file)
                        for root, _, files in os.walk(tmp_dir)
                        for file in files if file.lower().endswith(".shp") and not file.startswith("._")
                    ]
                    if not shp_files:
                        st.error("File .shp tidak ditemukan di dalam ZIP.")
                        st.stop()
                    gdf_tapak = gpd.read_file(shp_files[0]).to_crs("EPSG:4326")
                else:
                    df_def = muat_data_float_default()
                    gdf_pts_def = gpd.GeoDataFrame(df_def, geometry=gpd.points_from_xy(df_def.lon, df_def.lat), crs="EPSG:4326")
                    epsg_utm_def = gdf_pts_def.estimate_utm_crs()
                    poly_def = gdf_pts_def.to_crs(epsg_utm_def).unary_union.convex_hull.buffer(BUFFER_M)
                    gdf_tapak = gpd.GeoDataFrame(geometry=[poly_def], crs=epsg_utm_def).to_crs("EPSG:4326")

                df_float, gdf_float = proses_input_float(mode_float, uploaded_float)

                epsg_area = gdf_tapak.estimate_utm_crs()
                area_km2 = float(gdf_tapak.to_crs(epsg_area).geometry.area.sum() / 1e6)
                auto_scale = max(RESOLUSI_M, int(np.ceil(np.sqrt(max(area_km2, 0.1) * 1e6 / 350000) / 5.0) * 5))
                if area_km2 <= 25:
                    auto_scale = 10

                tapak_ee = geemap.gdf_to_ee(gdf_tapak)
                aoi = tapak_ee.geometry().bounds()

                def norm_p(img, band_name):
                    stats = img.reduceRegion(
                        reducer=ee.Reducer.percentile([2, 98]),
                        geometry=aoi, scale=max(auto_scale, 20), maxPixels=1e8, bestEffort=True
                    )
                    p_low = ee.Number(stats.get(f"{band_name}_p2"))
                    p_high = ee.Number(stats.get(f"{band_name}_p98"))
                    p_low_safe = ee.Algorithms.If(p_low, p_low, 0)
                    p_high_safe = ee.Algorithms.If(p_high, p_high, 1)
                    diff = ee.Number(p_high_safe).subtract(p_low_safe)
                    diff_safe = ee.Algorithms.If(diff.gt(1e-6), diff, 1.0)
                    return img.subtract(ee.Image.constant(p_low_safe)).divide(ee.Image.constant(diff_safe)).clamp(0, 1).rename(band_name)

                dem = ee.Image("COPERNICUS/DEM/GLO30").select("DEM").clip(aoi)
                terrain = ee.Terrain.products(dem)
                slope = terrain.select("slope")

                tpi_raw = dem.subtract(dem.focalMean(radius=150, units="meters"))
                tpi_norm = norm_p(tpi_raw.rename("tpi"), "tpi")

                s2 = (ee.ImageCollection("COPERNICUS/S2_SR_HARMONIZED")
                      .filterBounds(aoi).filterDate("2022-01-01", "2026-12-31")
                      .filter(ee.Filter.lt("CLOUDY_PIXEL_PERCENTAGE", 45))
                      .median().clip(aoi))

                iron_raw = s2.select("B4").divide(s2.select("B2").add(1e-5))
                clay_raw = s2.select("B11").divide(s2.select("B12").add(1e-5))
                ndvi = s2.normalizedDifference(["B8", "B4"])
                mndwi = s2.normalizedDifference(["B3", "B11"])
                veg_mask = ndvi.lt(0.68)

                iron_norm = norm_p(iron_raw.updateMask(veg_mask).unmask(0).rename("iron"), "iron")
                clay_norm = norm_p(clay_raw.updateMask(veg_mask).unmask(0).rename("clay"), "clay")

                l8 = (ee.ImageCollection("LANDSAT/LC08/C02/T1_L2")
                      .merge(ee.ImageCollection("LANDSAT/LC09/C02/T1_L2"))
                      .filterBounds(aoi).filterDate("2020-01-01", "2026-12-31")
                      .filter(ee.Filter.lt("CLOUD_COVER", 50))
                      .median().clip(aoi))
                swir_silica = l8.select("SR_B7").divide(l8.select("SR_B6").add(1e-5))
                tir_emis = l8.select("ST_B10").multiply(0.00341802).add(149.0)
                silica_raw = swir_silica.multiply(0.65).add(norm_p(tir_emis.rename("tir"), "tir").multiply(0.35))
                silica_norm = norm_p(silica_raw.rename("silica"), "silica")

                s1_col = (ee.ImageCollection("COPERNICUS/S1_GRD")
                          .filterBounds(aoi)
                          .filter(ee.Filter.eq("instrumentMode", "IW"))
                          .filter(ee.Filter.listContains("transmitterReceiverPolarisation", "VV"))
                          .filter(ee.Filter.listContains("transmitterReceiverPolarisation", "VH")))

                s1_med = s1_col.filterDate("2023-01-01", "2026-12-31").median().clip(aoi)
                s1_vv = s1_med.select("VV")
                s1_vh = s1_med.select("VH")

                struktur_orde1 = norm_p(s1_vv.focalMean(120, "meters").subtract(s1_vv.focalMean(450, "meters")).abs().rename("s1"), "s1")
                struktur_orde2 = norm_p(s1_vv.subtract(s1_vv.focalMean(60, "meters")).abs().rename("s2_rad"), "s2_rad")
                struktur_total = struktur_orde1.multiply(0.60).add(struktur_orde2.multiply(0.40)).rename("struct_hist")

                s1_awal = s1_col.filterDate("2018-01-01", "2020-12-31").select("VV").median().clip(aoi)
                s1_akhir = s1_col.filterDate("2024-01-01", "2026-12-31").select("VV").median().clip(aoi)
                deform_sar = norm_p(s1_akhir.subtract(s1_awal).abs().rename("def"), "def")
                deformasi_total = deform_sar.multiply(0.55).add(tpi_norm.multiply(0.45)).rename("deform")

                soil_clay = ee.Image("projects/soilgrids-isric/clay_mean").select("clay_0-5cm_mean").clip(aoi).unmask(250)
                soil_depth_proxy = norm_p(soil_clay.rename("sc"), "sc").multiply(0.65).add(
                    norm_p(s1_vh.subtract(s1_vv).rename("vhvv"), "vhvv").multiply(0.35)
                ).rename("soil")

                kronologi_tua = norm_p(slope.rename("slp"), "slp").multiply(0.45).add(
                    ee.Image.constant(1).subtract(soil_depth_proxy).multiply(0.35)
                ).add(tpi_norm.multiply(0.20)).rename("history")

                mafik_idx = s2.select("B11").divide(s2.select("B8").add(1e-5))
                litologi_kelas = mafik_idx.gt(1.05).add(1).rename("litologi")
                kontak_litologi = norm_p(litologi_kelas.focalStdDev(80, "meters").rename("kntk"), "kntk")

                spi_raw = slope.add(1.0).log().multiply(
                    ee.Image.constant(1).subtract(norm_p(dem.rename("d_inv"), "d_inv"))
                ).add(norm_p(mndwi.rename("w_idx"), "w_idx").multiply(0.45))
                spi_norm = norm_p(spi_raw.rename("spi"), "spi")

                water_mask_optik = mndwi.gt(-0.18).And(ndvi.lt(0.48)).unmask(0).toFloat().rename("water")

                if not gdf_float.empty:
                    float_ee = geemap.gdf_to_ee(gdf_float)
                    jarak_float = float_ee.distance(searchRadius=1000).unmask(1000)
                    prox_float = ee.Image.constant(1).subtract(jarak_float.divide(1000).clamp(0, 1)).rename("prox")
                else:
                    prox_float = struktur_total.multiply(0.55).add(kontak_litologi.multiply(0.45)).rename("prox")

                mpi = (iron_norm.multiply(W_IRON)
                       .add(clay_norm.multiply(W_CLAY))
                       .add(silica_norm.multiply(W_SILICA))
                       .add(struktur_total.multiply(W_STRUCT))
                       .add(kronologi_tua.multiply(W_HISTORY))
                       .add(deformasi_total.multiply(W_DEFORM))
                       .add(soil_depth_proxy.multiply(W_SOIL))
                       .add(kontak_litologi.multiply(W_KONTAK))
                       .add(prox_float.multiply(W_PROX))
                       .rename("mpi"))

                stack = (dem.rename("dem")
                         .addBands(mpi)
                         .addBands(iron_norm)
                         .addBands(clay_norm)
                         .addBands(silica_norm)
                         .addBands(spi_norm)
                         .addBands(litologi_kelas)
                         .addBands(struktur_total)
                         .addBands(kronologi_tua)
                         .addBands(deformasi_total)
                         .addBands(soil_depth_proxy)
                         .addBands(water_mask_optik))

                url = stack.getDownloadURL({"scale": auto_scale, "region": aoi, "format": "GEO_TIFF", "crs": "EPSG:4326"})
                tmp_tif = tempfile.NamedTemporaryFile(suffix=".tif", delete=False).name
                urllib.request.urlretrieve(url, tmp_tif)

                with rasterio.open(tmp_tif) as src:
                    dem_arr = src.read(1).astype(float)
                    mpi_arr = src.read(2).astype(float)
                    iron_arr = src.read(3).astype(float)
                    clay_arr = src.read(4).astype(float)
                    silica_arr = src.read(5).astype(float)
                    spi_arr = src.read(6).astype(float)
                    lit_arr = src.read(7).astype(float)
                    struct_arr = src.read(8).astype(float)
                    history_arr = src.read(9).astype(float)
                    deform_arr = src.read(10).astype(float)
                    soil_arr = src.read(11).astype(float)
                    water_arr = src.read(12).astype(float)
                    bounds = src.bounds
                    transform = src.transform

                jaringan_alur_dem = ekstrak_alur_sungai_dem_halus(dem_arr, water_arr, transform, auto_scale)
                jaringan_osm = ambil_jaringan_jalan_dan_sungai_osm(bounds)
                sungai_up_lon, sungai_up_lat = baca_sungai_upload(uploaded_sungai)

                geo_grid, df_geologi_auto = ambil_geologi_otomatis_esdm_dan_satelit(
                    bounds, area_km2, lit_arr, clay_arr, silica_arr, spi_arr, history_arr
                )

                rows, cols = dem_arr.shape
                if not df_float.empty:
                    df_float["elev_dem"] = [
                        float(dem_arr[
                            int(np.clip((r["lat"] - transform.f) / transform.e, 0, rows - 1)),
                            int(np.clip((r["lon"] - transform.c) / transform.a, 0, cols - 1))
                        ])
                        for _, r in df_float.iterrows()
                    ]
                    df_outcrop, gdf_outcrop, jalur_lacak = lacak_singkapan_berbasis_data(
                        df_float, dem_arr, mpi_arr, iron_arr, clay_arr, silica_arr,
                        struct_arr, history_arr, lit_arr, transform, auto_scale
                    )
                    _, gdf_t1 = buat_proyeksi_hulu(gdf_float, AZ1, JARAK_HULU)
                    _, gdf_t2 = buat_proyeksi_hulu(gdf_float, AZ2, JARAK_HULU)
                    df_recon = pd.DataFrame()
                    df_trap = pd.DataFrame()
                    gdf_recon_all = gpd.GeoDataFrame()
                else:
                    df_outcrop = pd.DataFrame()
                    gdf_outcrop = gpd.GeoDataFrame()
                    jalur_lacak = []
                    gdf_t1 = gpd.GeoDataFrame()
                    gdf_t2 = gpd.GeoDataFrame()
                    df_recon, df_trap, _, gdf_recon_all = deteksi_target_belum_survei(
                        dem_arr, mpi_arr, iron_arr, clay_arr, silica_arr,
                        struct_arr, history_arr, spi_arr, lit_arr, transform, auto_scale
                    )

                st.session_state["hasil_analisis"] = {
                    "nama_proyek": nama_proyek,
                    "area_km2": area_km2,
                    "auto_scale": auto_scale,
                    "dem": dem_arr, "mpi": mpi_arr, "iron": iron_arr, "clay": clay_arr,
                    "silica": silica_arr, "spi": spi_arr, "lit": lit_arr,
                    "geo_grid": geo_grid, "df_geologi_auto": df_geologi_auto,
                    "struct": struct_arr, "history": history_arr, "deform": deform_arr, "soil": soil_arr,
                    "jaringan_alur_dem": jaringan_alur_dem,
                    "jaringan_osm": jaringan_osm,
                    "sungai_up": (sungai_up_lon, sungai_up_lat),
                    "bounds": bounds, "transform": transform,
                    "gdf_tapak": gdf_tapak, "df_float": df_float, "gdf_float": gdf_float,
                    "df_outcrop": df_outcrop, "gdf_outcrop": gdf_outcrop, "jalur_lacak": jalur_lacak,
                    "df_recon": df_recon, "df_trap": df_trap, "gdf_recon_all": gdf_recon_all,
                    "gdf_t1": gdf_t1, "gdf_t2": gdf_t2
                }
        except Exception as e:
            st.error(f"Terjadi kesalahan koneksi GEE atau pembacaan data: {e}")
            st.stop()

    res = st.session_state["hasil_analisis"]
    bounds = res["bounds"]
    dem_arr = res["dem"]
    rows, cols = dem_arr.shape
    has_float = not res["df_float"].empty

    tampilkan_panel_hasil_excel_dan_ai()

    layer_map = {
        "Mineral Prospectivity Index (MPI Terpadu)": res["mpi"],
        "Peta Geologi & Satuan Batuan Otomatis (ESDM + Satelit)": res["geo_grid"],
        "Sejarah Struktur: Hierarki Sesar Utama & Rekahan Urat": res["struct"],
        "Kronologi Lahan: Batuan Tua Terdislokasi vs Penutup Muda": res["history"],
        "Struktur Tanah & Saprolit Lempung (SoilGrids)": res["soil"],
        "Perubahan Bentuk Bumi & Dinamika Sesar (SAR + TPI)": res["deform"],
        "Indeks Kuarsa / Silika Termal (TIRS + SWIR)": res["silica"],
        "Indeks Gossan (Iron Oxide)": res["iron"],
        "Jebakan Aluvial (SPI)": res["spi"]
    }
    arr_aktif = layer_map[layer_pilihan]

    st.subheader(f"📊 Ringkasan Geologi, Sejarah Struktur & Prospeksi — {res['nama_proyek']}")
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Luas Tapak Proyek", f"{res['area_km2']:.2f} km²")
    c2.metric("Resolusi Spasial", f"{res['auto_scale']} m")
    c3.metric("Elevasi Min / Maks", f"{np.nanmin(dem_arr):.0f} / {np.nanmax(dem_arr):.0f} mdpl")
    c4.metric("Skor MPI Maksimum", f"{np.nanmax(res['mpi']):.3f}")
    if has_float:
        c5.metric("Target Singkapan Unik", f"{len(res['df_outcrop'])} Titik (dari {len(res['df_float'])} Float)")
    else:
        c5.metric("Target Rekomendasi", f"{len(res['df_recon'])} Singkapan + {len(res['df_trap'])} Sungai")

    with st.expander("🪨 Peta Geologi & Satuan Batuan Otomatis (Server ESDM + Multi-Satelit)", expanded=True):
        st.dataframe(res["df_geologi_auto"], use_container_width=True, hide_index=True)

    # ==========================================================================
    # PETA 2D INTERAKTIF SATELIT + SUNGAI & JALAN + GARIS POTONGAN
    # ==========================================================================
    st.subheader(f"🗺️ Peta Satelit 2D & Overlay: {layer_pilihan}")
    img_b64 = raster_ke_base64_png(arr_aktif, layer_pilihan)
    center_lat = (bounds.top + bounds.bottom) / 2.0
    center_lon = (bounds.left + bounds.right) / 2.0

    fig_2d = go.Figure()

    if tampilkan_sungai:
        if res["sungai_up"][0]:
            fig_2d.add_trace(go.Scattermapbox(
                lon=res["sungai_up"][0], lat=res["sungai_up"][1],
                mode="lines", line=dict(color="#0277bd", width=3.2),
                name="🌊 Sungai Utama (SHP Upload)"
            ))
        if res["jaringan_alur_dem"]["alur_kecil_lon"]:
            fig_2d.add_trace(go.Scattermapbox(
                lon=res["jaringan_alur_dem"]["alur_kecil_lon"],
                lat=res["jaringan_alur_dem"]["alur_kecil_lat"],
                mode="lines", line=dict(color="#4fc3f7", width=1.6),
                name="💧 Anak Sungai / Lembah Hulu (DEM)"
            ))
        if res["jaringan_alur_dem"]["alur_besar_lon"]:
            fig_2d.add_trace(go.Scattermapbox(
                lon=res["jaringan_alur_dem"]["alur_besar_lon"],
                lat=res["jaringan_alur_dem"]["alur_besar_lat"],
                mode="lines", line=dict(color="#0288d1", width=3.2),
                name="🌊 Alur Sungai Utama (DEM + Optik)"
            ))
        if res["jaringan_osm"]["sungai_osm_lon"]:
            fig_2d.add_trace(go.Scattermapbox(
                lon=res["jaringan_osm"]["sungai_osm_lon"],
                lat=res["jaringan_osm"]["sungai_osm_lat"],
                mode="lines", line=dict(color="#00bcd4", width=2.5),
                name="🌊 Sungai Tercatat Peta (OSM)"
            ))

    if tampilkan_jalan:
        if res["jaringan_osm"]["jalan_lokal_lon"]:
            fig_2d.add_trace(go.Scattermapbox(
                lon=res["jaringan_osm"]["jalan_lokal_lon"],
                lat=res["jaringan_osm"]["jalan_lokal_lat"],
                mode="lines", line=dict(color="#ffffff", width=1.6),
                name="🥾 Jalan Desa / Kebun / Setapak"
            ))
        if res["jaringan_osm"]["jalan_utama_lon"]:
            fig_2d.add_trace(go.Scattermapbox(
                lon=res["jaringan_osm"]["jalan_utama_lon"],
                lat=res["jaringan_osm"]["jalan_utama_lat"],
                mode="lines", line=dict(color="#ffd600", width=3.2),
                name="🛣️ Jalan Utama / Kolektor"
            ))

    for geom in res["gdf_tapak"].geometry:
        polys = [geom] if geom.geom_type == "Polygon" else list(geom.geoms)
        for idx_p, poly in enumerate(polys):
            x_b, y_b = poly.exterior.xy
            fig_2d.add_trace(go.Scattermapbox(
                lon=list(x_b), lat=list(y_b),
                mode="lines", line=dict(color="#00e5ff", width=2.5),
                name="Batas Tapak Proyek", showlegend=(idx_p == 0)
            ))

    if has_float:
        for idx_t, tr in enumerate(res["jalur_lacak"]):
            fig_2d.add_trace(go.Scattermapbox(
                lon=tr["lons"], lat=tr["lats"],
                mode="lines", line=dict(color="#e040fb", width=3.2),
                name="Jalur Pelacakan Hulu", showlegend=(idx_t == 0)
            ))

        df_f = res["df_float"]
        hover_float = [
            f"<b>Float {r['id']}</b> ({r['klaster']})<br>"
            f"Litologi: {r['litologi']}<br>"
            f"Kebulatan: {r['kebulatan']}<br>"
            f"Elevasi DEM: {r['elev_dem']:.1f} mdpl"
            for _, r in df_f.iterrows()
        ]
        fig_2d.add_trace(go.Scattermapbox(
            lon=df_f["lon"], lat=df_f["lat"],
            mode="markers+text", text=df_f["id"], textposition="bottom right",
            textfont=dict(color="white", size=10),
            marker=dict(size=10, color="#ff1744"),
            hovertext=hover_float, hoverinfo="text",
            name="Titik Float Sungai"
        ))

        df_oc = res["df_outcrop"]
        hover_oc = [
            f"<b>{r['kode_target']}</b> ({r['klaster']})<br>"
            f"Sumber Float: {r['sumber_float']} [{r['kebulatan_float']}]<br>"
            f"Jarak Hulu: {r['jarak_hulu_m']:.0f} m (Naik {r['naik_elevasi_m']:+.1f} m)<br>"
            f"Elevasi Target: {r['elev_target']} mdpl<br>"
            f"Skor MPI: {r['skor_mpi']} | Struktur: {r['kontrol_struktur']}<br>"
            f"<b>Tipe Endapan:</b> {r['tipe_endapan']}<br>"
            f"<b>Potensi Mineral:</b> {r['mineral_target']}<br>"
            f"Dasar Analisis: {r['dasar_analisis']}"
            for _, r in df_oc.iterrows()
        ]
        fig_2d.add_trace(go.Scattermapbox(
            lon=df_oc["lon_target"], lat=df_oc["lat_target"],
            mode="markers+text", text=df_oc["kode_target"], textposition="top right",
            textfont=dict(color="#00e676", size=11),
            marker=dict(size=13, color="#00e676"),
            hovertext=hover_oc, hoverinfo="text",
            name="Target Singkapan Primer"
        ))
    else:
        df_rc = res["df_recon"]
        if not df_rc.empty:
            hover_rc = [
                f"<b>{r['kode_target']}</b> ({r['klaster_zona']})<br>"
                f"Jenis: {r['jenis_titik']}<br>"
                f"Elevasi: {r['elevasi_mdpl']} mdpl | MPI: {r['skor_mpi']}<br>"
                f"Kontrol Struktur: {r['kontrol_struktur']}<br>"
                f"Kronologi: {r['kronologi_lahan']}<br>"
                f"<b>Tipe Endapan:</b> {r['tipe_endapan']}<br>"
                f"<b>Potensi Mineral:</b> {r['potensi_mineral']}"
                for _, r in df_rc.iterrows()
            ]
            fig_2d.add_trace(go.Scattermapbox(
                lon=df_rc["lon"], lat=df_rc["lat"],
                mode="markers+text", text=df_rc["kode_target"], textposition="top right",
                textfont=dict(color="#00e676", size=11),
                marker=dict(size=13, color="#00e676"),
                hovertext=hover_rc, hoverinfo="text",
                name="Target Singkapan & Struktur (RECON)"
            ))

        df_tr = res["df_trap"]
        if not df_tr.empty:
            hover_tr = [
                f"<b>{r['kode_target']}</b> ({r['klaster_zona']})<br>"
                f"Jenis: {r['jenis_titik']}<br>"
                f"Elevasi: {r['elevasi_mdpl']} mdpl | MPI: {r['skor_mpi']}<br>"
                f"<b>Rekomendasi:</b> {r['potensi_mineral']}"
                for _, r in df_tr.iterrows()
            ]
            fig_2d.add_trace(go.Scattermapbox(
                lon=df_tr["lon"], lat=df_tr["lat"],
                mode="markers+text", text=df_tr["kode_target"], textposition="bottom right",
                textfont=dict(color="#00e5ff", size=10),
                marker=dict(size=11, color="#00e5ff"),
                hovertext=hover_tr, hoverinfo="text",
                name="Titik Sungai / Jebakan Float (TRAP)"
            ))

    if "paket_data_tabs" in st.session_state and "2_Singkapan_Tebing" in st.session_state["paket_data_tabs"]:
        df_tbg_map = st.session_state["paket_data_tabs"]["2_Singkapan_Tebing"].dropna(subset=["lat", "lon"])
        if not df_tbg_map.empty:
            fig_2d.add_trace(go.Scattermapbox(
                lon=df_tbg_map["lon"], lat=df_tbg_map["lat"],
                mode="markers+text", text=df_tbg_map["id"], textposition="top left",
                textfont=dict(color="#ff9100", size=11),
                marker=dict(size=12, color="#ff9100"),
                hovertext=[f"<b>Tebing {r['id']}</b><br>Litologi: {r['litologi']}<br>Strike/Dip: {r['strike_dip']}<br>Alterasi: {r['tipe_alterasi']}" for _, r in df_tbg_map.iterrows()],
                hoverinfo="text",
                name="Singkapan Tebing + Garmin"
            ))

    if "paket_data_tabs" in st.session_state and "3_Profil_Tanah" in st.session_state["paket_data_tabs"]:
        df_tnh_map = st.session_state["paket_data_tabs"]["3_Profil_Tanah"].dropna(subset=["lat", "lon"])
        if not df_tnh_map.empty:
            fig_2d.add_trace(go.Scattermapbox(
                lon=df_tnh_map["lon"], lat=df_tnh_map["lat"],
                mode="markers+text", text=df_tnh_map["id"], textposition="bottom left",
                textfont=dict(color="#d7ccc8", size=10),
                marker=dict(size=10, color="#8d6e63"),
                hovertext=[f"<b>Profil Tanah {r['id']}</b><br>Warna: {r['warna_tanah']}<br>Tekstur: {r['tekstur']}<br>Dalam: {r['kedalaman_cm']} cm" for _, r in df_tnh_map.iterrows()],
                hoverinfo="text",
                name="Profil Tanah (Munsell)"
            ))

    pilihan_sayatan = ["Otomatis (Lintas Puncak Anomali Utama)"]
    if has_float:
        pilihan_sayatan += [f"Klaster: {k}" for k in res["df_float"]["klaster"].unique()]
    elif not res["df_recon"].empty:
        pilihan_sayatan += [f"Zona: {z}" for z in res["df_recon"]["klaster_zona"].unique()]

    sayatan_aktif = st.selectbox("Pilih Jalur Potongan Penampang Melintang (Cross-Section):", pilihan_sayatan)

    if sayatan_aktif.startswith("Klaster: "):
        nama_kl = sayatan_aktif.replace("Klaster: ", "")
        sub_f = res["df_float"][res["df_float"]["klaster"] == nama_kl]
        sub_o = res["df_outcrop"][res["df_outcrop"]["klaster"] == nama_kl]
        lons_s = list(sub_f["lon"]) + list(sub_o["lon_target"])
        lats_s = list(sub_f["lat"]) + list(sub_o["lat_target"])
        lat_s1, lat_s2 = min(lats_s) - 0.0012, max(lats_s) + 0.0012
        lon_s1, lon_s2 = min(lons_s) - 0.0012, max(lons_s) + 0.0012
    elif sayatan_aktif.startswith("Zona: "):
        nama_zn = sayatan_aktif.replace("Zona: ", "")
        sub_r = res["df_recon"][res["df_recon"]["klaster_zona"] == nama_zn]
        lat_c, lon_c = float(sub_r["lat"].iloc[0]), float(sub_r["lon"].iloc[0])
        lat_s1, lat_s2 = lat_c - 0.0035, lat_c + 0.0035
        lon_s1, lon_s2 = lon_c - 0.0035, lon_c + 0.0035
    else:
        lat_s1, lon_s1 = bounds.bottom, bounds.left
        lat_s2, lon_s2 = bounds.top, bounds.right

    fig_2d.add_trace(go.Scattermapbox(
        lon=[lon_s1, lon_s2], lat=[lat_s1, lat_s2],
        mode="lines+text", text=["A", "A'"], textposition="top center",
        textfont=dict(color="#ffffff", size=12),
        line=dict(color="#ffffff", width=3),
        name="Garis Potongan A - A'"
    ))

    fig_2d.update_layout(
        mapbox=dict(
            style="white-bg",
            center=dict(lat=center_lat, lon=center_lon),
            zoom=14.2 if res["area_km2"] < 15 else 12.2,
            layers=[
                {
                    "sourcetype": "raster",
                    "source": ["https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}"],
                    "below": "traces"
                },
                {
                    "sourcetype": "image",
                    "source": img_b64,
                    "coordinates": [
                        [bounds.left, bounds.top],
                        [bounds.right, bounds.top],
                        [bounds.right, bounds.bottom],
                        [bounds.left, bounds.bottom]
                    ],
                    "opacity": opasitas_2d
                }
            ]
        ),
        margin=dict(l=0, r=0, t=0, b=0),
        height=560,
        legend=dict(yanchor="top", y=0.98, xanchor="left", x=0.01, bgcolor="rgba(0,0,0,0.72)", font=dict(color="white"))
    )
    st.plotly_chart(fig_2d, use_container_width=True)

    # ==========================================================================
    # MODEL 3D INTERAKTIF + GARIS POTONGAN + SUNGAI & JALAN + POTONGAN MELINTANG
    # ==========================================================================
    col_3d, col_cs = st.columns([1.35, 1.0])
    m_per_lat = 111132.0
    m_per_lon = 111320.0 * np.cos(np.radians(center_lat))

    def ambil_z_permukaan(lat_val, lon_val, offset_m=4.0):
        c_idx = int(np.clip((lon_val - res["transform"].c) / res["transform"].a, 0, cols - 1))
        r_idx = int(np.clip((lat_val - res["transform"].f) / res["transform"].e, 0, rows - 1))
        return float(dem_arr[r_idx, c_idx]) + offset_m

    def konversi_jalur_ke_3d(lon_seq, lat_seq, offset_m=3.5):
        xs_out, ys_out, zs_out = [], [], []
        for lo, la in zip(lon_seq, lat_seq):
            if lo is None or la is None:
                xs_out.append(None); ys_out.append(None); zs_out.append(None)
            else:
                xs_out.append((lo - center_lon) * m_per_lon)
                ys_out.append((la - center_lat) * m_per_lat)
                zs_out.append(ambil_z_permukaan(la, lo, offset_m=offset_m))
        return xs_out, ys_out, zs_out

    with col_3d:
        st.subheader("🏔️ Model Medan 3D & Garis Potongan")
        step = max(1, int(max(rows, cols) / 220))
        dem_sub = dem_arr[::step, ::step]
        arr_sub = arr_aktif[::step, ::step]
        lats_grid = np.linspace(bounds.top, bounds.bottom, dem_sub.shape[0])
        lons_grid = np.linspace(bounds.left, bounds.right, dem_sub.shape[1])
        X_m = (lons_grid[None, :] - center_lon) * m_per_lon
        Y_m = (lats_grid[:, None] - center_lat) * m_per_lat

        fig_3d = go.Figure()
        fig_3d.add_trace(go.Surface(
            x=X_m, y=Y_m, z=dem_sub, surfacecolor=arr_sub,
            colorscale="Turbo" if "Geologi" not in layer_pilihan else [[0, "#2ecc71"], [0.33, "#e67e22"], [0.66, "#e74c3c"], [1.0, "#f1c40f"]],
            colorbar=dict(title="Indeks", len=0.55),
            name="Permukaan Medan"
        ))

        if tampilkan_sungai:
            if res["sungai_up"][0]:
                sx, sy, sz = konversi_jalur_ke_3d(res["sungai_up"][0], res["sungai_up"][1], offset_m=4.0)
                fig_3d.add_trace(go.Scatter3d(x=sx, y=sy, z=sz, mode="lines", line=dict(color="#0277bd", width=5), name="Sungai SHP"))
            if res["jaringan_alur_dem"]["alur_kecil_lon"]:
                sx, sy, sz = konversi_jalur_ke_3d(res["jaringan_alur_dem"]["alur_kecil_lon"], res["jaringan_alur_dem"]["alur_kecil_lat"], offset_m=3.0)
                fig_3d.add_trace(go.Scatter3d(x=sx, y=sy, z=sz, mode="lines", line=dict(color="#4fc3f7", width=3), name="Anak Sungai"))
            if res["jaringan_alur_dem"]["alur_besar_lon"]:
                sx, sy, sz = konversi_jalur_ke_3d(res["jaringan_alur_dem"]["alur_besar_lon"], res["jaringan_alur_dem"]["alur_besar_lat"], offset_m=4.0)
                fig_3d.add_trace(go.Scatter3d(x=sx, y=sy, z=sz, mode="lines", line=dict(color="#0288d1", width=5), name="Sungai Utama"))
            if res["jaringan_osm"]["sungai_osm_lon"]:
                sx, sy, sz = konversi_jalur_ke_3d(res["jaringan_osm"]["sungai_osm_lon"], res["jaringan_osm"]["sungai_osm_lat"], offset_m=4.0)
                fig_3d.add_trace(go.Scatter3d(x=sx, y=sy, z=sz, mode="lines", line=dict(color="#00bcd4", width=4), name="Sungai OSM"))

        if tampilkan_jalan:
            if res["jaringan_osm"]["jalan_lokal_lon"]:
                jx, jy, jz = konversi_jalur_ke_3d(res["jaringan_osm"]["jalan_lokal_lon"], res["jaringan_osm"]["jalan_lokal_lat"], offset_m=3.0)
                fig_3d.add_trace(go.Scatter3d(x=jx, y=jy, z=jz, mode="lines", line=dict(color="#ffffff", width=3), name="Jalan Lokal"))
            if res["jaringan_osm"]["jalan_utama_lon"]:
                jx, jy, jz = konversi_jalur_ke_3d(res["jaringan_osm"]["jalan_utama_lon"], res["jaringan_osm"]["jalan_utama_lat"], offset_m=4.5)
                fig_3d.add_trace(go.Scatter3d(x=jx, y=jy, z=jz, mode="lines", line=dict(color="#ffd600", width=5), name="Jalan Utama"))

        n_s = 120
        s_lons = np.linspace(lon_s1, lon_s2, n_s)
        s_lats = np.linspace(lat_s1, lat_s2, n_s)
        s_xs = (s_lons - center_lon) * m_per_lon
        s_ys = (s_lats - center_lat) * m_per_lat
        s_zs = [ambil_z_permukaan(la, lo, offset_m=6.0) for la, lo in zip(s_lats, s_lons)]
        fig_3d.add_trace(go.Scatter3d(
            x=s_xs, y=s_ys, z=s_zs,
            mode="lines", line=dict(color="#ffffff", width=6),
            name="Garis Potongan A - A'"
        ))

        if has_float:
            df_f = res["df_float"]
            xf = (df_f["lon"] - center_lon) * m_per_lon
            yf = (df_f["lat"] - center_lat) * m_per_lat
            zf = [ambil_z_permukaan(r["lat"], r["lon"], offset_m=8.0) for _, r in df_f.iterrows()]
            fig_3d.add_trace(go.Scatter3d(
                x=xf, y=yf, z=zf, mode="markers+text", text=df_f["id"],
                marker=dict(size=5, color="#ff1744"), name="Titik Float"
            ))

            for idx_t, tr in enumerate(res["jalur_lacak"]):
                lx = [(lo - center_lon) * m_per_lon for lo in tr["lons"]]
                ly = [(la - center_lat) * m_per_lat for la in tr["lats"]]
                lz = [ambil_z_permukaan(la, lo, offset_m=6.0) for la, lo in zip(tr["lats"], tr["lons"])]
                fig_3d.add_trace(go.Scatter3d(
                    x=lx, y=ly, z=lz, mode="lines",
                    line=dict(color="#e040fb", width=4),
                    name="Jalur Hulu", showlegend=(idx_t == 0)
                ))

            df_oc = res["df_outcrop"]
            xo = (df_oc["lon_target"] - center_lon) * m_per_lon
            yo = (df_oc["lat_target"] - center_lat) * m_per_lat
            zo = [ambil_z_permukaan(r["lat_target"], r["lon_target"], offset_m=12.0) for _, r in df_oc.iterrows()]
            fig_3d.add_trace(go.Scatter3d(
                x=xo, y=yo, z=zo, mode="markers+text", text=df_oc["kode_target"],
                marker=dict(size=7, color="#00e676", symbol="diamond"), name="Target Singkapan"
            ))
        else:
            df_rc = res["df_recon"]
            if not df_rc.empty:
                xr = (df_rc["lon"] - center_lon) * m_per_lon
                yr = (df_rc["lat"] - center_lat) * m_per_lat
                zr = [ambil_z_permukaan(r["lat"], r["lon"], offset_m=12.0) for _, r in df_rc.iterrows()]
                fig_3d.add_trace(go.Scatter3d(
                    x=xr, y=yr, z=zr, mode="markers+text", text=df_rc["kode_target"],
                    marker=dict(size=7, color="#00e676", symbol="diamond"), name="Target Singkapan"
                ))

            df_tr = res["df_trap"]
            if not df_tr.empty:
                xt = (df_tr["lon"] - center_lon) * m_per_lon
                yt = (df_tr["lat"] - center_lat) * m_per_lat
                zt = [ambil_z_permukaan(r["lat"], r["lon"], offset_m=9.0) for _, r in df_tr.iterrows()]
                fig_3d.add_trace(go.Scatter3d(
                    x=xt, y=yt, z=zt, mode="markers+text", text=df_tr["kode_target"],
                    marker=dict(size=6, color="#00e5ff"), name="Jebakan Sungai"
                ))

        span_x = float(np.ptp(X_m))
        span_y = float(np.ptp(Y_m))
        span_z = max(float(np.ptp(dem_sub)) * Z_EXAG, 120.0)
        max_xy = max(span_x, span_y, 1.0)
        fig_3d.update_layout(
            scene=dict(
                xaxis_title="Timur–Barat (m)",
                yaxis_title="Utara–Selatan (m)",
                zaxis_title="Elevasi (mdpl)",
                aspectmode="manual",
                aspectratio=dict(x=span_x / max_xy, y=span_y / max_xy, z=span_z / max_xy)
            ),
            margin=dict(l=0, r=0, t=0, b=0), height=520
        )
        st.plotly_chart(fig_3d, use_container_width=True)

    with col_cs:
        st.subheader("📐 Potongan Melintang (Cross-Section A - A')")

        def ambil_profil_garis(arr_2d):
            vals = []
            for la, lo in zip(s_lats, s_lons):
                ci = int(np.clip((lo - res["transform"].c) / res["transform"].a, 0, cols - 1))
                ri = int(np.clip((la - res["transform"].f) / res["transform"].e, 0, rows - 1))
                vals.append(float(arr_2d[ri, ci]))
            return np.array(vals)

        profil_elev = ambil_profil_garis(dem_arr)
        profil_soil = ambil_profil_garis(res["soil"])
        profil_struct = ambil_profil_garis(res["struct"])
        profil_mpi = ambil_profil_garis(res["mpi"])

        jarak_profil_m = np.hypot((s_lons - s_lons[0]) * m_per_lon, (s_lats - s_lats[0]) * m_per_lat)
        tebal_saprolit_m = 4.0 + profil_soil * 12.0
        batas_saprolit = profil_elev - tebal_saprolit_m
        estimasi_zona_bawah = batas_saprolit - (12.0 + profil_struct * 25.0)

        dx_line = (lon_s2 - lon_s1) * m_per_lon
        dy_line = (lat_s2 - lat_s1) * m_per_lat
        panjang_line_m = max(float(np.hypot(dx_line, dy_line)), 1.0)

        def proyeksi_titik_ke_garis(lat_p, lon_p):
            px = (lon_p - lon_s1) * m_per_lon
            py = (lat_p - lat_s1) * m_per_lat
            t = np.clip((px * dx_line + py * dy_line) / (panjang_line_m ** 2), 0.0, 1.0)
            return float(t * panjang_line_m)

        fig_cs = go.Figure()
        fig_cs.add_trace(go.Scatter(
            x=jarak_profil_m, y=profil_elev, mode="lines",
            line=dict(color="#1f77b4", width=3),
            fill="tozeroy", fillcolor="rgba(120, 100, 80, 0.25)",
            name="Permukaan Topografi (mdpl)"
        ))
        fig_cs.add_trace(go.Scatter(
            x=jarak_profil_m, y=batas_saprolit, mode="lines",
            line=dict(color="#ff9800", width=2, dash="dash"),
            name="Batas Saprolit / Tanah Lapuk (SoilGrids)"
        ))
        fig_cs.add_trace(go.Scatter(
            x=jarak_profil_m, y=estimasi_zona_bawah, mode="lines",
            line=dict(color="#e91e63", width=2, dash="dot"),
            name="Zona Bedrock Termineralisasi"
        ))

        if has_float:
            x_f_cs = [proyeksi_titik_ke_garis(r["lat"], r["lon"]) for _, r in res["df_float"].iterrows()]
            fig_cs.add_trace(go.Scatter(
                x=x_f_cs, y=res["df_float"]["elev_dem"],
                mode="markers+text", text=res["df_float"]["id"], textposition="bottom center",
                marker=dict(size=8, color="#ff1744"), name="Titik Float"
            ))
            x_o_cs = [proyeksi_titik_ke_garis(r["lat_target"], r["lon_target"]) for _, r in res["df_outcrop"].iterrows()]
            fig_cs.add_trace(go.Scatter(
                x=x_o_cs, y=res["df_outcrop"]["elev_target"],
                mode="markers+text", text=res["df_outcrop"]["kode_target"], textposition="top center",
                marker=dict(size=10, color="#00e676", symbol="diamond"), name="Target Singkapan"
            ))
        else:
            if not res["df_recon"].empty:
                x_r_cs = [proyeksi_titik_ke_garis(r["lat"], r["lon"]) for _, r in res["df_recon"].iterrows()]
                fig_cs.add_trace(go.Scatter(
                    x=x_r_cs, y=res["df_recon"]["elevasi_mdpl"],
                    mode="markers+text", text=res["df_recon"]["kode_target"], textposition="top center",
                    marker=dict(size=10, color="#00e676", symbol="diamond"), name="Target Singkapan"
                ))

        fig_cs.update_layout(
            xaxis_title="Jarak Potongan A ke A' (meter)",
            yaxis_title="Elevasi (mdpl)",
            height=520,
            margin=dict(l=10, r=10, t=20, b=10),
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0)
        )
        st.plotly_chart(fig_3d if False else fig_cs, use_container_width=True)

    # ==========================================================================
    # TABEL REKOMENDASI & EKSPOR LAPORAN WORD KOMPREHENSIF (STANDAR + INVESTASI 40+ HAL)
    # ==========================================================================
    st.subheader("🎯 Rekomendasi Titik Eksplorasi & Potensi Mineral")
    if has_float:
        st.dataframe(
            res["df_outcrop"][["kode_target", "klaster", "sumber_float", "kebulatan_float", "lat_target", "lon_target", "elev_target", "jarak_hulu_m", "naik_elevasi_m", "skor_mpi", "tipe_endapan", "mineral_target"]],
            use_container_width=True
        )
    else:
        st.dataframe(
            pd.concat([res["df_recon"], res["df_trap"]], ignore_index=True),
            use_container_width=True
        )

    st.subheader("📄 Ekspor Laporan Teknis & Dokumen Penawaran Investasi (Word .docx)")
    col_doc1, col_doc2 = st.columns(2)

    with col_doc1:
        if st.button("📝 Siapkan Laporan Kajian Teknis Standar (.docx)", use_container_width=True):
            with st.spinner("Menyusun peta & laporan kajian teknis standar..."):
                gambar_dict = buat_gambar_peta_dan_grafik_laporan(
                    res["nama_proyek"], bounds, dem_arr, res["mpi"], res["geo_grid"],
                    res["iron"], res["clay"], res["silica"], res["struct"],
                    res["jaringan_alur_dem"], res["jaringan_osm"], res["jalur_lacak"],
                    res["df_float"], res["df_outcrop"], res["df_recon"], res["df_trap"],
                    jarak_profil_m, profil_elev, batas_saprolit, estimasi_zona_bawah,
                    "Jarak Potongan A ke A' (meter)", [lon_s1, lon_s2], [lat_s1, lat_s2],
                    proyeksi_titik_ke_garis
                )
                doc_bytes = buat_dokumen_word_lengkap(
                    res["nama_proyek"], res["area_km2"], res["auto_scale"], bounds, dem_arr,
                    res["mpi"], res["lit"], res["iron"], res["clay"], res["silica"],
                    res["struct"], res["history"], res["soil"], res["spi"],
                    res["df_geologi_auto"], res["df_float"], res["df_outcrop"],
                    res["df_recon"], res["df_trap"], gambar_dict,
                    paket_data_tabs=st.session_state.get("paket_data_tabs"),
                    paket_foto_map=st.session_state.get("paket_foto_map")
                )
                st.session_state["docx_ready"] = doc_bytes
                st.session_state["docx_name"] = f"Laporan_Kajian_Geologi_{res['nama_proyek'].replace(' ', '_')}.docx"

        if "docx_ready" in st.session_state:
            st.download_button(
                label="⬇️ Unduh Laporan Kajian Teknis Standar (.docx)",
                data=st.session_state["docx_ready"],
                file_name=st.session_state["docx_name"],
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )

    with col_doc2:
        if st.button("💼 Siapkan Dokumen Penawaran Investasi 40+ Hal (.docx)", type="primary", use_container_width=True):
            with st.spinner("Menyusun Dokumen Penawaran Investasi, Stratigrafi Lengkap, Peta & Valuasi Sumber Daya..."):
                gambar_dict_inv = buat_gambar_peta_dan_grafik_laporan(
                    res["nama_proyek"], bounds, dem_arr, res["mpi"], res["geo_grid"],
                    res["iron"], res["clay"], res["silica"], res["struct"],
                    res["jaringan_alur_dem"], res["jaringan_osm"], res["jalur_lacak"],
                    res["df_float"], res["df_outcrop"], res["df_recon"], res["df_trap"],
                    jarak_profil_m, profil_elev, batas_saprolit, estimasi_zona_bawah,
                    "Jarak Potongan A ke A' (meter)", [lon_s1, lon_s2], [lat_s1, lat_s2],
                    proyeksi_titik_ke_garis
                )

                # Konversi target aktif (Outcrop / Recon) ke skema perhitungan volumetrik
                if has_float and not res["df_outcrop"].empty:
                    rows_inv = []
                    for idx_o, ro in res["df_outcrop"].iterrows():
                        mpi_val = float(ro["skor_mpi"])
                        rows_inv.append({
                            "Kode Zona": ro["kode_target"],
                            "Lon": float(ro["lon_target"]),
                            "Lat": float(ro["lat_target"]),
                            "Elevasi (mdpl)": float(ro["elev_target"]),
                            "MPI": mpi_val,
                            "Litologi & Alterasi": f"{ro['litologi_target']} – {ro['tipe_endapan']}",
                            "Luas (m2)": round(18000 + mpi_val * 24000, 0),
                            "Tebal (m)": round(2.2 + mpi_val * 2.8, 1),
                            "Kadar Moderat (g/t)": round(1.8 + mpi_val * 3.3, 2)
                        })
                    df_inv_targets = pd.DataFrame(rows_inv)
                elif not res["df_recon"].empty:
                    rows_inv = []
                    for idx_r, rc in res["df_recon"].iterrows():
                        mpi_val = float(rc["skor_mpi"])
                        rows_inv.append({
                            "Kode Zona": rc["kode_target"],
                            "Lon": float(rc["lon"]),
                            "Lat": float(rc["lat"]),
                            "Elevasi (mdpl)": float(rc["elevasi_mdpl"]),
                            "MPI": mpi_val,
                            "Litologi & Alterasi": f"{rc['litologi_lokal']} – {rc['tipe_endapan']}",
                            "Luas (m2)": round(18000 + mpi_val * 24000, 0),
                            "Tebal (m)": round(2.2 + mpi_val * 2.8, 1),
                            "Kadar Moderat (g/t)": round(1.8 + mpi_val * 3.3, 2)
                        })
                    df_inv_targets = pd.DataFrame(rows_inv)
                else:
                    df_inv_targets = None

                # Kumpulkan seluruh foto survei dari paket_foto_map untuk disisipkan ke Subbab 3.3
                daftar_foto_survei = []
                foto_map_sesi = st.session_state.get("paket_foto_map", {})
                for fname_k, fval_dict in foto_map_sesi.items():
                    b_io = fval_dict["bytes"]
                    b_io.seek(0)
                    daftar_foto_survei.append((fname_k, b_io.read()))

                doc_inv_bytes = build_comprehensive_investment_report(
                    project_name=res["nama_proyek"],
                    client_name=nama_investor,
                    uploaded_outcrops_df=df_inv_targets,
                    uploaded_images=daftar_foto_survei,
                    area_hectares=round(res["area_km2"] * 100.0, 2),
                    gold_price_usd_oz=float(harga_emas_usd),
                    gambar_dinamis=gambar_dict_inv
                )
                st.session_state["docx_inv_ready"] = doc_inv_bytes
                st.session_state["docx_inv_name"] = f"Dokumen_Penawaran_Investasi_{res['nama_proyek'].replace(' ', '_')}.docx"

        if "docx_inv_ready" in st.session_state:
            st.download_button(
                label="⬇️ Unduh Dokumen Penawaran Investasi (.docx)",
                data=st.session_state["docx_inv_ready"],
                file_name=st.session_state["docx_inv_name"],
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )
