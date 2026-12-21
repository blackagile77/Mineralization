import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.colors import ListedColormap
from matplotlib.patches import Patch
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
import io, base64
from datetime import datetime

from gee_engine import GEOLOGI_REGIONAL_GORONTALO, hitung_klasifikasi_van_zuidam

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

    # HALAMAN SAMPUL (COVER PAGE)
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

    # BAB I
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

    # BAB II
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

    # BAB III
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

    # BAB IV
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

    # BAB V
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

    # BAB VI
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
        "2. Zona Sulfida Segar di Kedalaman (Fresh Bedrock): Emas sering kali terperangkap di dalam kisi kristal mineral sulfida "
        "(pirit, kalkopirit, arsenopirit). Pengolahan bijih sulfida memerlukan tahap flotasi untuk menghasilkan konsentrat sulfida "
        "berkadar tinggi atau proses oksidasi awal sebelum ekstraksi logam."
    )
    doc.add_page_break()

    # BAB VII
    doc.add_heading("BAB VII. ANALISIS KELAYAKAN INVESTASI, SOSIAL & PENGELOLAAN LINGKUNGAN", level=1)
    doc.add_heading("7.1. Strategi Tahapan Investasi Berbasis Pengurangan Risiko (De-Risking)", level=2)
    doc.add_paragraph(
        "Bagi pelaku usaha dan investor pertambangan, risiko terbesar terletak pada pengeluaran modal besar sebelum kepastian "
        "cadangan terukur. Oleh karena itu, pengembangan proyek disarankan mengikuti empat gerbang keputusan (stage-gate investment):"
    )
    tambah_tabel_rapi(
        ["Tahap Investasi", "Fokus Kegiatan Utama", "Target Luaran & Syarat Lanjut ke Tahap Berikutnya"],
        [
            ("Tahap 1: Verifikasi Permukaan & Geokimia", "Navigasi ke titik target prioritas, pemetaan singkapan detail, channel sampling, dan uji lab Fire Assay.", "Ditemukan urat/zona mineralisasi insitu dengan kadar emas ekonomis (cut-off grade terpenuhi)."),
            ("Tahap 2: Eksplorasi Sub-Permukaan Awal", "Pembukaan parit uji (trenching), sumur uji (test pit), dan survei geofisika tahanan jenis/polaritas terimbas (IP).", "Terpetakannya panjang jurus (strike length) dan ketebalan sebenarnya (true thickness) badan bijih."),
            ("Tahap 3: Pemboran Inti (Core Drilling)", "Pemboran miring memotong zona urat pada beberapa kedalaman untuk menghitung estimasi sumber daya (JORC/KCMI).", "Terhitungnya tonase dan kadar rata-rata sumber daya tertunjuk (Indicated Resource)."),
            ("Tahap 4: Studi Kelayakan (FS) & Konstruksi", "Penyusunan dokumen AMDAL/UKL-UPL, RKAB, desain tambang, dan pembangunan pabrik pengolahan.", "Izin operasi produksi lengkap dan kelayakan finansial (NPV positif & IRR kompetitif).")
        ]
    )

    doc.add_heading("7.2. Pengelolaan Lingkungan Hidup & Kemitraan Masyarakat", level=2)
    doc.add_paragraph(
        "Keberlanjutan operasional pertambangan sangat bergantung pada tata kelola lingkungan dan hubungan harmonis dengan masyarakat "
        "sekitar wilayah izin usaha:"
    )
    doc.add_paragraph(
        "• Pencegahan Air Asam Tambang (Acid Mine Drainage): Karena wilayah kajian memiliki zona gossan dan mineral sulfida, "
        "batuan sisa yang mengandung pirit wajib dikelola dengan sistem enkapsulasi dan kolam penetralan pH agar air limpasan yang "
        "keluar ke sungai tetap memenuhi baku mutu lingkungan.\n"
        "• Larangan Penggunaan Merkuri (Air Raksa): Seluruh proses pengolahan wajib menerapkan teknologi bebas merkuri guna melindungi "
        "kesehatan masyarakat, ekosistem sungai, dan lahan pertanian di bagian hilir.\n"
        "• Pemberdayaan Masyarakat Lokal: Prioritas penyerapan tenaga kerja lokal, penyediaan logistik dari masyarakat sekitar, "
        "serta transparansi batas wilayah kerja dan reklamasi lahan pascatambang."
    )
    doc.add_page_break()

    # BAB VIII
    doc.add_heading("BAB VIII. KESIMPULAN AKHIR, MATRIKS RISIKO & RENCANA KERJA LAPANGAN", level=1)
    doc.add_heading("8.1. Kesimpulan Sintesis Geologi & Potensi Sumber Daya", level=2)
    doc.add_paragraph(
        f"1. Kelayakan Wilayah: {nama_proyek} seluas {area_km2:.2f} km² memiliki status {status_blok}, didukung oleh kesesuaian "
        f"antara tatanan batuan intrusif mafik–intermediet ({persen_mafik:.1f}%), batuan vulkanik silisik ({persen_silisik:.1f}%), "
        f"serta intensitas struktur sesar yang kuat ({persen_sesar_kuat:.1f}% area).\n"
        f"2. Zonasi Prospek Utama: Zona prioritas tinggi (MPI > 0.65) mencakup {luas_prioritas_tinggi:.2f} km² dengan dominasi "
        f"{alterasi_utama} dan puncak skor anomali mencapai {mpi_max:.3f}.\n"
        f"3. Kesiapan Eksekusi Lapangan: Seluruh titik target koordinat telah dipetakan secara presisi pada resolusi {auto_scale} meter "
        f"sehingga tim survei lapangan dapat langsung menuju koordinat target tanpa pemindaian buta."
    )

    doc.add_heading("8.2. Matriks Risiko Teknis & Langkah Mitigasi", level=2)
    tambah_tabel_rapi(
        ["Jenis Risiko", "Tingkat Risiko", "Dampak Potensial", "Langkah Mitigasi Teknis"],
        [
            ("Ketebalan Saprolit Lokal", "Sedang", "Singkapan urat segar tertutup tanah lapuk sedalam 4–16 m.", "Fokuskan survei awal pada dinding lembah sungai tererosi, lalu gunakan trenching/ekskavator mini pada punggungan."),
            ("Variabilitas Kadar (Nugget Effect)", "Sedang–Tinggi", "Kadar emas pada urat kuarsa tidak merata antar titik sampel.", "Gunakan metode channel sampling menerus melintang urat dengan berat sampel minimal 3–5 kg per meter."),
            ("Aksesibilitas & Cuaca", "Sedang", "Lereng curam licin dan debit sungai meningkat saat hujan.", "Jadwalkan survei lapangan pada pagi hari dan gunakan jalur punggungan kering sebagai akses utama.")
        ]
    )

    doc.add_heading("8.3. Rencana Kerja Operasional Lapangan (Action Plan 30 Hari Pertama)", level=2)
    tahapan_kerja = [
        ("Minggu 1 — Navigasi GPS & Pemetaan Geologi Detail:",
         "Melakukan peninjauan langsung ke seluruh koordinat target prioritas (OUTCROP / RECON) untuk mengukur jurus dan kemiringan (strike/dip) urat kuarsa, zona silisifikasi, maupun tudung gossan, serta memetakan batas kontak batuan."),
        ("Minggu 2 — Pengambilan Sampel Batuan Insitu (Chip & Channel Sampling):",
         "Mengambil sampel potong melintang secara sistematis pada setiap singkapan terverifikasi dan mencatat deskripsi megaskopis mineral (pirit, kalkopirit, hematit, tekstur kuarsa vuggy/colloform)."),
        ("Minggu 3 — Pembukaan Parit Uji (Trenching):",
         f"Menggali parit uji tegak lurus arah struktur sedalam ±{max(2.0, rata_saprolit_m * 0.45):.1f} hingga {rata_saprolit_m:.1f} meter pada zona target yang tertutup tanah lapuk untuk menyingkap batuan segar."),
        ("Minggu 4 — Analisis Laboratorium & Evaluasi Titik Bor:",
         "Mengirimkan sampel terpilih ke laboratorium terakreditasi untuk uji Fire Assay (Au) dan ICP-OES (Ag, Cu, Pb, Zn, As, Sb), kemudian memutakhirkan model 3D untuk penentuan titik pemboran inti.")
    ]
    for judul_t, isi_t in tahapan_kerja:
        p_t = doc.add_paragraph()
        r_jt = p_t.add_run(judul_t + " ")
        r_jt.bold = True
        p_t.add_run(isi_t)

    if df_outcrop is not None and not df_outcrop.empty and "foto_b64" in df_outcrop.columns:
        df_foto_ada = df_outcrop[df_outcrop["foto_b64"].notna()]
        if not df_foto_ada.empty:
            doc.add_page_break()
            doc.add_heading("LAMPIRAN. DOKUMENTASI VISUAL SAMPEL BATUAN LAPANGAN", level=1)
            for _, rft in df_foto_ada.iterrows():
                try:
                    b64_data = rft["foto_b64"].split(",", 1)[1]
                    img_stream = io.BytesIO(base64.b64decode(b64_data))
                    p_img = doc.add_paragraph()
                    p_img.add_run(f"Sampel {rft['sumber_float']} ➡️ Target {rft['kode_target']} — {rft['mineral_target']}\n").bold = True
                    p_img.add_run().add_picture(img_stream, width=Inches(2.8))
                except Exception:
                    continue

    doc.add_page_break()
    doc.add_heading("DAFTAR PUSTAKA", level=1)
    referensi = [
        "Bachri, S., Sukido, & Ratman, N. (1993). Peta Geologi Lembar Tilamuta, Sulawesi, Skala 1:250.000. Pusat Penelitian dan Pengembangan Geologi (P3G), Bandung.",
        "Brahmantyo, B., & Bandono. (2006). Klasifikasi Bentuk Muka Bumi (Landform) untuk Pemetaan Geomorfologi pada Skala 1:25.000. Jurnal Geoaplika, 1(2), 71–78.",
        "European Space Agency (ESA). (2021). Copernicus Digital Elevation Model (GLO-30) & Sentinel-1/2 Multi-Spectral Earth Observation Dataset.",
        "Hall, R., & Wilson, M. E. J. (2000). Neogene sutures in eastern Indonesia. Journal of Asian Earth Sciences, 18(6), 781–808.",
        "Hengl, T., et al. (2017). SoilGrids250m: Global gridded soil information based on machine learning. PLoS ONE, 12(2), e0169748.",
        "Lindsay, J. B. (2016). Efficient hybrid breaching-filling sink removal methods for flow path enforcement in digital elevation models. Hydrological Processes, 30(6), 846–857.",
        "Pirajno, F. (2009). Hydrothermal Processes and Mineral Systems. Springer Science & Business Media, Dordrecht.",
        "Sompotan, A. F. (2012). Struktur Geologi Sulawesi. Perpustakaan Sains Kebumian Institut Teknologi Bandung, Bandung.",
        "van Bemmelen, R. W. (1949). The Geology of Indonesia, Vol. IA: General Geology of Indonesia and Adjacent Archipelagoes. Government Printing Office, The Hague.",
        "van Zuidam, R. A. (1985). Aerial Photo-Interpretation in Terrain Analysis and Geomorphologic Mapping. Smits Publishers, The Hague."
    ]
    for ref in referensi:
        p = doc.add_paragraph(ref)
        p.paragraph_format.left_indent = Inches(0.4)
        p.paragraph_format.first_line_indent = Inches(-0.4)
        p.paragraph_format.space_after = Pt(4)

    buf_docx = io.BytesIO()
    doc.save(buf_docx)
    return buf_docx.getvalue()
