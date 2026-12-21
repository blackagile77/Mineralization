import io, os
from datetime import datetime
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.colors import ListedColormap
from matplotlib.patches import Patch
from PIL import Image
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

def _set_cell_bg(cell, fill_hex):
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))

def _add_styled_table(doc, headers, rows, col_widths=None):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    for idx, text in enumerate(headers):
        _set_cell_bg(table.rows[0].cells[idx], "1E3A5F")
        p = table.rows[0].cells[idx].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(str(text))
        r.bold = True; r.font.size = Pt(9.2); r.font.color.rgb = RGBColor(255, 255, 255)
    for r_idx, row_data in enumerate(rows):
        bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, val in enumerate(row_data):
            _set_cell_bg(table.rows[r_idx + 1].cells[c_idx], bg)
            p = table.rows[r_idx + 1].cells[c_idx].paragraphs[0]
            r = p.add_run(str(val))
            r.font.size = Pt(8.8); r.font.color.rgb = RGBColor(30, 41, 59)
    if col_widths:
        for row in table.rows:
            for idx, w in enumerate(col_widths):
                row.cells[idx].width = Inches(w)
    doc.add_paragraph()

def _insert_figure(doc, img_buf, caption_text, width_in=6.3):
    img_buf.seek(0)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(img_buf, width=Inches(width_in))
    pc = doc.add_paragraph()
    pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rc = pc.add_run(caption_text)
    rc.italic = True; rc.font.size = Pt(9); rc.font.color.rgb = RGBColor(71, 85, 105)

def buat_grafik_ringkas(res, nama_proyek):
    bounds = res["bounds"]
    extent = [bounds.left, bounds.right, bounds.bottom, bounds.top]

    fig1, ax1 = plt.subplots(figsize=(9.2, 6.2), dpi=200)
    im1 = ax1.imshow(res["mpi"], extent=extent, origin="upper", cmap="turbo", alpha=0.88, aspect="auto")
    plt.colorbar(im1, ax=ax1, fraction=0.036, pad=0.02, label="Skor MPI")
    if not res["df_float"].empty:
        ax1.scatter(res["df_float"]["lon"], res["df_float"]["lat"], c="#ff1744", edgecolors="white", s=45, label="Titik Float")
        ax1.scatter(res["df_outcrop"]["lon_target"], res["df_outcrop"]["lat_target"], c="#00e676", edgecolors="black", marker="D", s=65, label="Target Singkapan")
    elif not res["df_recon"].empty:
        ax1.scatter(res["df_recon"]["lon"], res["df_recon"]["lat"], c="#00e676", edgecolors="black", marker="D", s=65, label="Target Singkapan (RECON)")
    ax1.set_title(f"Peta Prospeksi Mineral Terpadu (MPI) — {nama_proyek}", fontsize=10.5, fontweight="bold")
    ax1.set_xlabel("Longitude (° BT)"); ax1.set_ylabel("Latitude (° LU/LS)")
    ax1.legend(loc="upper right", fontsize=8); ax1.grid(True, linestyle=":", alpha=0.4)
    buf_mpi = io.BytesIO(); fig1.tight_layout(); fig1.savefig(buf_mpi, format="png", dpi=200); plt.close(fig1)

    fig2, ax2 = plt.subplots(figsize=(9.2, 4.2), dpi=200)
    ax2.fill_between(res["profil_sumbu_m"], 0, res["estimasi_zona_bawah"], color="#7f8c8d", alpha=0.35, label="Zona Bedrock Termineralisasi")
    ax2.fill_between(res["profil_sumbu_m"], res["estimasi_zona_bawah"], res["batas_saprolit"], color="#d35400", alpha=0.28, label="Zona Transisi")
    ax2.fill_between(res["profil_sumbu_m"], res["batas_saprolit"], res["profil_elev"], color="#f39c12", alpha=0.35, label="Lapisan Saprolit")
    ax2.plot(res["profil_sumbu_m"], res["profil_elev"], color="#1a252f", lw=2, label="Topografi (mdpl)")
    ax2.set_title(f"Penampang Melintang Topografi & Bawah Permukaan — {nama_proyek}", fontsize=10, fontweight="bold")
    ax2.set_xlabel(res["label_sumbu_x"]); ax2.set_ylabel("Elevasi (mdpl)")
    ax2.legend(loc="upper right", fontsize=7.5); ax2.grid(True, linestyle="--", alpha=0.4)
    buf_cs = io.BytesIO(); fig2.tight_layout(); fig2.savefig(buf_cs, format="png", dpi=200); plt.close(fig2)

    return {"peta_mpi": buf_mpi, "cross_section": buf_cs}

def buat_laporan_teknis_docx(res, nama_proyek, paket_tabs=None, paket_foto_map=None):
    gambar = buat_grafik_ringkas(res, nama_proyek)
    doc = Document()
    doc.add_heading(f"LAPORAN EVALUASI TEKNIS & PROSPEKSI MINERAL\n{nama_proyek.upper()}", level=0)
    doc.add_paragraph(f"Tanggal Penyusunan: {datetime.now().strftime('%d %B %Y')} | Luas Blok: {res['area_km2']:.2f} km² | Resolusi: {res['auto_scale']} m")

    doc.add_heading("1. Ringkasan Eksekutif & Statistik Spasial", level=1)
    doc.add_paragraph(
        f"Hasil pemodelan multi-sensor pada {nama_proyek} menunjukkan elevasi berkisar antara {np.nanmin(res['dem']):.1f} mdpl "
        f"hingga {np.nanmax(res['dem']):.1f} mdpl, dengan skor Mineral Prospectivity Index (MPI) rata-rata {np.nanmean(res['mpi']):.3f} "
        f"dan puncak tertinggi {np.nanmax(res['mpi']):.3f}."
    )
    _insert_figure(doc, gambar["peta_mpi"], "Gambar 1. Peta Prospeksi Mineral Terpadu (MPI) dan Sebaran Titik Target.")
    _insert_figure(doc, gambar["cross_section"], "Gambar 2. Penampang Melintang Topografi, Lapisan Saprolit, dan Zona Bedrock.")

    doc.add_heading("2. Rekapitulasi Titik Target & Klasifikasi Geologi", level=1)
    if not res["df_outcrop"].empty:
        rows = [[r["kode_target"], r["sumber_float"], f"{r['lat_target']:.6f}, {r['lon_target']:.6f}", f"{r['elev_target']} mdpl", str(r["skor_mpi"]), r["tipe_endapan"]] for _, r in res["df_outcrop"].iterrows()]
        _add_styled_table(doc, ["Kode", "Sumber Float", "Koordinat", "Elevasi", "Skor MPI", "Model Endapan"], rows)
    elif not res["df_recon"].empty:
        rows = [[r["kode_target"], r["jenis_titik"], f"{r['lat']:.6f}, {r['lon']:.6f}", f"{r['elevasi_mdpl']} mdpl", str(r["skor_mpi"]), r["tipe_endapan"]] for _, r in res["df_recon"].iterrows()]
        _add_styled_table(doc, ["Kode", "Kategori", "Koordinat", "Elevasi", "Skor MPI", "Model Endapan"], rows)

    if paket_tabs:
        doc.add_heading("3. Hasil Interpretasi Vision AI & Garmin 76S", level=1)
        for tab_name in ["1_Data_Float", "2_Singkapan_Tebing", "3_Profil_Tanah"]:
            if tab_name in paket_tabs and not paket_tabs[tab_name].empty:
                doc.add_heading(f"Data {tab_name}", level=2)
                for _, r in paket_tabs[tab_name].iterrows():
                    doc.add_paragraph(f"• {r.get('id', '-')}: {r.get('interpretasi_ai', '-')}")

    buf = io.BytesIO(); doc.save(buf); buf.seek(0)
    return buf.getvalue()

def buat_laporan_investasi_docx(res, nama_proyek, nama_investor, harga_emas_usd):
    gambar = buat_grafik_ringkas(res, nama_proyek)
    doc = Document()
    doc.add_heading(f"DOKUMEN PENAWARAN INVESTASI & VALUASI SUMBER DAYA EMAS\n{nama_proyek.upper()}", level=0)
    _add_styled_table(doc, ["Parameter", "Keterangan"], [
        ["Nama Blok / Wilayah", nama_proyek],
        ["Luas Area Prioritas", f"{res['area_km2']*100:,.2f} Hektar ({res['area_km2']:,.2f} km²)"],
        ["Ditujukan Kepada", nama_investor],
        ["Acuan Harga Emas", f"USD {harga_emas_usd:,.0f} / Troy Oz"],
        ["Tanggal Terbit", datetime.now().strftime("%d %B %Y")]
    ], col_widths=[2.2, 4.3])

    doc.add_heading("1. Evaluasi Potensi Sumber Daya & Valuasi Ekonomi", level=1)
    df_src = res["df_outcrop"] if not res["df_outcrop"].empty else res["df_recon"]
    calc_rows = []
    tot_ton = tot_oz = tot_usd = 0.0
    if not df_src.empty:
        for _, r in df_src.iterrows():
            kode = r.get("kode_target", "ZONA")
            mpi_v = float(r.get("skor_mpi", 0.60))
            luas_m2 = round(18000 + mpi_v * 25000, 0)
            tebal_m = round(2.2 + mpi_v * 2.8, 1)
            kadar = round(2.1 + mpi_v * 3.1, 2)
            ton = round(luas_m2 * tebal_m * 0.85 * 2.65, 0)
            oz = round((ton * kadar) / 31.1034768, 1)
            usd = round(oz * harga_emas_usd, 0)
            tot_ton += ton; tot_oz += oz; tot_usd += usd
            calc_rows.append([kode, f"{luas_m2:,.0f}", f"{tebal_m:.1f}", f"{ton:,.0f}", f"{kadar:.2f}", f"{oz:,.1f}", f"${usd:,.0f}"])
    calc_rows.append(["TOTAL", "-", "-", f"{tot_ton:,.0f}", "-", f"{tot_oz:,.1f}", f"${tot_usd:,.0f}"])
    _add_styled_table(doc, ["Zona Target", "Luas (m²)", "Tebal (m)", "Tonase (Ton)", "Kadar (g/t)", "Emas (Oz)", "Valuasi In-Situ"], calc_rows)

    _insert_figure(doc, gambar["peta_mpi"], "Gambar 1. Peta Prospeksi Mineral Terpadu (MPI) & Zonasi Target Eksplorasi.")
    _insert_figure(doc, gambar["cross_section"], "Gambar 2. Penampang Melintang Topografi & Bawah Permukaan.")

    buf = io.BytesIO(); doc.save(buf); buf.seek(0)
    return buf.getvalue()
