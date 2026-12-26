import io
import zipfile
import textwrap
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.colors import ListedColormap, LinearSegmentedColormap
from matplotlib.patches import Patch, Rectangle
from matplotlib.lines import Line2D

from gee_engine import ekstrak_lineament_hough, hitung_ambang_zonasi_mpi


DAFTAR_PILIHAN_PETA = [
    "1. Peta Perbandingan Jurnal (a) Potensi Emas 4 Kelas vs (b) Potensi + Lineaments",
    "2. Peta Prospeksi Mineral Terpadu (MPI), Sungai, Jalan & Titik Target",
    "3. Peta Geologi Satelit & Satuan Batuan (ESDM + Kelurusan Struktur)",
    "4. Peta Multi-Panel 4 Zona (Struktur SAR, Gossan, Argilik & Silika)",
    "5. Peta Hierarki Struktur & Kelurusan Sesar (Sentinel-1 SAR)",
    "6. Peta Kronologi Lahan (Batuan Tua Terdislokasi vs Penutup Muda)",
    "7. Peta Indeks Gossan / Oksida Besi (Sentinel-2)",
    "8. Peta Alterasi Argilik / Mineral Lempung (SWIR)",
    "9. Peta Indeks Kuarsa / Silika Termal (TIRS + SWIR)",
    "10. Peta Struktur Tanah & Ketebalan Saprolit (SoilGrids)",
    "11. Peta Potensi Jebakan Aluvial Sungai (SPI)",
    "12. Peta Topografi & Kontur Elevasi (DEM)",
]


def fmt_id(val, dec=2):
    """Formatter angka standar Indonesia: titik ribuan, koma desimal."""
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return "-"
    s = f"{float(val):,.{dec}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def format_dms(val, is_lat=True):
    """Mengubah koordinat desimal menjadi format derajat-menit-detik (contoh: 0°32'15\"N)."""
    arah = ("N" if val >= 0 else "S") if is_lat else ("E" if val >= 0 else "W")
    val = abs(float(val))
    deg = int(val)
    mnt_full = (val - deg) * 60.0
    mnt = int(mnt_full)
    sec = int(round((mnt_full - mnt) * 60.0))
    if sec == 60:
        sec = 0
        mnt += 1
    if mnt == 60:
        mnt = 0
        deg += 1
    return f"{deg}°{mnt}'{sec}\"{arah}"


def _siapkan_raster_transparan(arr, cmap_obj):
    """Mempertahankan piksel NaN (no-data) agar tampil transparan, bukan blok 0.0."""
    masked = np.ma.masked_invalid(arr.astype(float))
    cmap_copy = cmap_obj.copy() if hasattr(cmap_obj, "copy") else plt.get_cmap(cmap_obj).copy()
    cmap_copy.set_bad(alpha=0.0)
    return masked, cmap_copy


def _gambar_bingkai_kartografi(ax, bounds, label_panel=None, teks_wilayah=None):
    """
    Menambahkan bingkai luar, koordinat DMS 4 sisi, panah utara, skala batang km (format Indonesia),
    dan kotak keterangan wilayah ter-wrap rapi di zona panel bawah (tidak menutupi poligon AOI).
    """
    outer_box = Rectangle(
        (-0.14, -0.34), 1.24, 1.44, transform=ax.transAxes,
        fill=False, edgecolor="black", linewidth=1.3, clip_on=False
    )
    ax.add_patch(outer_box)

    if label_panel:
        ax.text(
            -0.11, 1.05, label_panel, transform=ax.transAxes,
            fontsize=10.5, fontweight="bold", va="bottom", ha="left"
        )

    xticks = np.linspace(bounds.left, bounds.right, 5)
    yticks = np.linspace(bounds.bottom, bounds.top, 5)
    ax.set_xticks(xticks)
    ax.set_yticks(yticks)
    ax.set_xticklabels([format_dms(x, is_lat=False) for x in xticks], fontsize=7.6)
    ax.set_yticklabels([format_dms(y, is_lat=True) for y in yticks], fontsize=7.6, rotation=90, va="center")
    ax.tick_params(
        top=True, bottom=True, left=True, right=True,
        labeltop=True, labelbottom=True, labelleft=True, labelright=True,
        direction="out", length=4, width=0.9
    )

    # Panah Utara
    ax.annotate(
        "N", xy=(1.06, 0.96), xytext=(1.06, 0.85),
        xycoords="axes fraction", textcoords="axes fraction",
        ha="center", va="bottom", fontsize=10, fontweight="bold",
        arrowprops=dict(arrowstyle="-|>", color="black", lw=1.6, mutation_scale=14),
        annotation_clip=False
    )

    # Skala Batang Kilometer (ditempatkan rapi di zona margin bawah di luar garis lintang selatan)
    lat_tengah = (bounds.top + bounds.bottom) / 2.0
    km_per_deg_lon = max(111.320 * np.cos(np.radians(lat_tengah)), 1e-5)
    lebar_km = (bounds.right - bounds.left) * km_per_deg_lon
    pilihan_skala = [0.2, 0.5, 1, 2, 3, 5, 10, 20, 50]
    skala_km = min(pilihan_skala, key=lambda x: abs(x - lebar_km * 0.32))
    skala_deg = skala_km / km_per_deg_lon

    x0_sb = bounds.left
    y0_sb = bounds.bottom - (bounds.top - bounds.bottom) * 0.14
    h_sb = (bounds.top - bounds.bottom) * 0.016
    for seg in range(4):
        seg_w = skala_deg / 4.0
        warna_seg = "black" if seg % 2 == 0 else "white"
        ax.add_patch(Rectangle(
            (x0_sb + seg * seg_w, y0_sb), seg_w, h_sb,
            facecolor=warna_seg, edgecolor="black", linewidth=0.8, clip_on=False, zorder=20
        ))
    ax.text(x0_sb, y0_sb + h_sb * 1.45, "0", fontsize=7.5, ha="center", clip_on=False, zorder=20)
    mid_lbl = fmt_id(skala_km / 2.0, 1) if (skala_km % 2 != 0) else f"{int(skala_km // 2)}"
    end_lbl = fmt_id(skala_km, 1) if (skala_km < 1) else f"{int(skala_km)}"
    ax.text(x0_sb + skala_deg / 2.0, y0_sb + h_sb * 1.45, mid_lbl, fontsize=7.5, ha="center", clip_on=False, zorder=20)
    ax.text(x0_sb + skala_deg, y0_sb + h_sb * 1.45, f"{end_lbl} Kilometers", fontsize=7.5, ha="left", clip_on=False, zorder=20)

    # Kotak Keterangan Wilayah ter-wrap rapi di kiri bawah (di bawah skala batang, tidak keluar bingkai)
    if teks_wilayah:
        teks_rapi = "\n".join(textwrap.wrap(teks_wilayah, width=38))
        ax.text(
            x0_sb,
            y0_sb - (bounds.top - bounds.bottom) * 0.035,
            teks_rapi,
            ha="left",
            va="top",
            fontsize=6.8,
            bbox=dict(boxstyle="round,pad=0.25", fc="#FFFDE7", ec="#FBC02D", lw=0.8, alpha=0.95),
            clip_on=False,
            zorder=20,
        )


def _anotasi_stasiun_anti_tumpuk(ax, titik_list):
    """Menempatkan label stasiun menggunakan rotasi 8 kuadran agar tidak saling bertumpuk."""
    offsets = [(7, 7), (7, -11), (-46, 7), (-46, -11), (11, 0), (-52, 0), (0, 11), (0, -14)]
    terpakai = []
    for idx, (kode, lon, lat) in enumerate(titik_list):
        chosen = offsets[idx % len(offsets)]
        for cand in offsets:
            pos_uji = (lon + cand[0] * 0.00018, lat + cand[1] * 0.00018)
            if all(np.hypot(pos_uji[0] - p[0], pos_uji[1] - p[1]) > 0.0020 for p in terpakai):
                chosen = cand
                terpakai.append(pos_uji)
                break

        ax.annotate(
            str(kode),
            xy=(lon, lat),
            xytext=chosen,
            textcoords="offset points",
            fontsize=7.0,
            fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.14", fc="white", ec="#333333", alpha=0.88, lw=0.45),
            arrowprops=dict(arrowstyle="-", color="#444444", lw=0.5),
            zorder=15,
        )


def _plot_overlay_target(ax, gdf_roi=None, df_float=None, df_outcrop=None, df_recon=None, df_trap=None, mode_bintang=False):
    """Menambahkan batas SHP dan titik target ke atas peta tanpa tumpang-tindih label."""
    if gdf_roi is not None:
        gdf_roi.boundary.plot(ax=ax, edgecolor="black", linewidth=1.2, zorder=5)

    has_float = df_float is not None and not df_float.empty
    if mode_bintang:
        lons, lats = [], []
        if has_float and df_outcrop is not None and not df_outcrop.empty:
            lons, lats = df_outcrop["lon_target"].tolist(), df_outcrop["lat_target"].tolist()
        elif df_recon is not None and not df_recon.empty:
            lons, lats = df_recon["lon"].tolist(), df_recon["lat"].tolist()
        if lons:
            ax.scatter(lons, lats, marker="*", s=135, color="black", edgecolor="white", linewidth=0.4, zorder=7)
        return

    semua_label = []
    if has_float:
        ax.scatter(df_float["lon"], df_float["lat"], c="#00e5ff", edgecolors="black", s=45, zorder=6, label="Sampel Float")
        if df_outcrop is not None and not df_outcrop.empty:
            ax.scatter(df_outcrop["lon_target"], df_outcrop["lat_target"], c="#ff1744", edgecolors="white", marker="^", s=85, zorder=7, label="Target Singkapan")
            for _, ro in df_outcrop.iterrows():
                semua_label.append((ro["kode_target"], float(ro["lon_target"]), float(ro["lat_target"])))
    else:
        if df_recon is not None and not df_recon.empty:
            ax.scatter(df_recon["lon"], df_recon["lat"], c="#ff1744", edgecolors="white", marker="^", s=85, zorder=7, label="Target Primer (RECON)")
            for _, rc in df_recon.iterrows():
                semua_label.append((rc["kode_target"], float(rc["lon"]), float(rc["lat"])))
        if df_trap is not None and not df_trap.empty:
            ax.scatter(df_trap["lon"], df_trap["lat"], c="#00e5ff", edgecolors="black", marker="o", s=50, zorder=6, label="Jebakan Aluvial (TRAP)")
            for _, rt in df_trap.iterrows():
                semua_label.append((rt["kode_target"], float(rt["lon"]), float(rt["lat"])))

    if semua_label:
        _anotasi_stasiun_anti_tumpuk(ax, semua_label)


def render_peta_pilihan(
    pilihan_peta, nama_proyek, bounds, rasters,
    df_float=None, df_outcrop=None, df_recon=None, df_trap=None,
    jaringan_alur_dem=None, jaringan_osm=None, jalur_lacak=None,
    gdf_roi=None, tampilkan_target=True, format_file="png", dpi=300,
    teks_wilayah=None
):
    """
    Menghasilkan bytes gambar (PNG 300 DPI atau PDF Vektor) sesuai jenis peta yang dipilih,
    dengan lineament garis lurus, masker no-data transparan, ambang MPI terkalibrasi,
    serta legenda & batang skala di luar batas poligon AOI.
    """
    extent = [bounds.left, bounds.right, bounds.bottom, bounds.top]
    mpi_raw = rasters["mpi"].astype(float)
    struct_raw = rasters["struct"].astype(float)
    dem_raw = rasters["dem"].astype(float)

    # Ekstrak kelurusan struktur geologi berupa segmen garis lurus multiazimut
    lineaments_lurus = ekstrak_lineament_hough(dem_raw, bounds, min_panjang_km=0.9, max_garis=32)

    # 1. PETA PERBANDINGAN JURNAL (a) & (b)
    if pilihan_peta.startswith("1."):
        fig, axes = plt.subplots(1, 2, figsize=(15.5, 8.6), dpi=dpi)
        fig.patch.set_facecolor("white")

        info_mpi = hitung_ambang_zonasi_mpi(mpi_raw)
        t_low, t_mod, t_high = info_mpi["t_low"], info_mpi["t_mod"], info_mpi["t_high"]

        kelas_mpi = np.full_like(mpi_raw, np.nan)
        valid_m = ~np.isnan(mpi_raw)
        kelas_mpi[valid_m & (mpi_raw < t_low)] = 0
        kelas_mpi[valid_m & (mpi_raw >= t_low) & (mpi_raw < t_mod)] = 1
        kelas_mpi[valid_m & (mpi_raw >= t_mod) & (mpi_raw < t_high)] = 2
        kelas_mpi[valid_m & (mpi_raw >= t_high)] = 3

        cmap_4kelas = ListedColormap(["#3b78b8", "#8ec657", "#f4e842", "#d73027"])
        cmap_kontinu = LinearSegmentedColormap.from_list("gold_pot", ["#2c7bb6", "#7fbc41", "#ffffbf", "#fdae61", "#d7191c"])

        m_kelas, cm_4 = _siapkan_raster_transparan(kelas_mpi, cmap_4kelas)
        m_kontinu, cm_k = _siapkan_raster_transparan(mpi_raw, cmap_kontinu)

        for idx, ax in enumerate(axes):
            _gambar_bingkai_kartografi(ax, bounds, label_panel=f"({'a' if idx == 0 else 'b'})", teks_wilayah=teks_wilayah if idx == 0 else None)
            if idx == 0:
                ax.imshow(m_kelas, extent=extent, cmap=cm_4, vmin=0, vmax=3, aspect="auto")
            else:
                ax.imshow(m_kontinu, extent=extent, cmap=cm_k, vmin=0, vmax=1, aspect="auto")
                # Plot segmen garis lurus kelurusan struktur (bukan bintik-bintik!)
                for seg in lineaments_lurus:
                    ax.plot(
                        seg["lon"], seg["lat"],
                        color="#263238", linestyle=(0, (4, 2)), linewidth=1.35, alpha=0.88, zorder=6
                    )
            if tampilkan_target:
                _plot_overlay_target(ax, gdf_roi, df_float, df_outcrop, df_recon, df_trap, mode_bintang=True)
            elif gdf_roi is not None:
                gdf_roi.boundary.plot(ax=ax, edgecolor="black", linewidth=1.2)

        axes[0].legend(
            handles=[
                Line2D([0], [0], marker="*", color="w", label="Gold Mineralisation", markerfacecolor="black", markersize=12),
                Patch(facecolor="#3b78b8", edgecolor="gray", label=f"Very Low (< {fmt_id(t_low, 3)})"),
                Patch(facecolor="#8ec657", edgecolor="gray", label=f"Low ({fmt_id(t_low, 3)}–{fmt_id(t_mod, 3)})"),
                Patch(facecolor="#f4e842", edgecolor="gray", label=f"High ({fmt_id(t_mod, 3)}–{fmt_id(t_high, 3)})"),
                Patch(facecolor="#d73027", edgecolor="gray", label=f"Very High (≥ {fmt_id(t_high, 3)})"),
            ],
            title="Legend — Gold Potential", loc="upper right", bbox_to_anchor=(1.02, -0.09), frameon=False, fontsize=8.0
        )
        axes[1].legend(
            handles=[
                Line2D([0], [0], marker="*", color="w", label="Gold Mineralisation", markerfacecolor="black", markersize=12),
                Line2D([0], [0], color="#263238", lw=1.4, linestyle=(0, (4, 2)), label="Lineaments / Struktur"),
                Patch(facecolor="#d7191c", edgecolor="gray", label=f"High ({fmt_id(info_mpi['mpi_max'], 3)})"),
                Patch(facecolor="#2c7bb6", edgecolor="gray", label=f"Low ({fmt_id(info_mpi['mpi_min'], 3)})"),
            ],
            title="Legend — Gold Potential & Structure", loc="upper right", bbox_to_anchor=(1.02, -0.09), frameon=False, fontsize=8.0
        )
        plt.subplots_adjust(left=0.08, right=0.93, top=0.90, bottom=0.28, wspace=0.26)

    # 2. PETA PROSPEKSI MINERAL TERPADU (MPI) LENGKAP
    elif pilihan_peta.startswith("2."):
        fig, ax = plt.subplots(figsize=(9.8, 8.8), dpi=dpi)
        fig.patch.set_facecolor("white")
        _gambar_bingkai_kartografi(ax, bounds, label_panel=f"PETA PROSPEKSI EMAS-TEMBAGA (MPI) — {nama_proyek.upper()}", teks_wilayah=teks_wilayah)
        m_mpi, cm_turbo = _siapkan_raster_transparan(mpi_raw, "turbo")
        im = ax.imshow(m_mpi, extent=extent, cmap=cm_turbo, vmin=0, vmax=1, aspect="auto")
        dem_c = np.nan_to_num(dem_raw, nan=np.nanmedian(dem_raw))
        ax.contour(np.linspace(bounds.left, bounds.right, dem_c.shape[1]), np.linspace(bounds.top, bounds.bottom, dem_c.shape[0]), dem_c, levels=12, colors="black", linewidths=0.45, alpha=0.45)

        if jaringan_alur_dem and jaringan_alur_dem.get("alur_besar_lon"):
            ax.plot(jaringan_alur_dem["alur_besar_lon"], jaringan_alur_dem["alur_besar_lat"], color="#0277bd", lw=1.6, label="Sungai Utama")
        if jaringan_osm and jaringan_osm.get("jalan_utama_lon"):
            ax.plot(jaringan_osm["jalan_utama_lon"], jaringan_osm["jalan_utama_lat"], color="#ffd600", lw=1.5, label="Jalan Akses")
        if jalur_lacak:
            for idx_j, tr in enumerate(jalur_lacak):
                ax.plot(tr["lons"], tr["lats"], color="#e040fb", lw=1.8, label="Jalur Pelacakan Hulu" if idx_j == 0 else "")

        if tampilkan_target:
            _plot_overlay_target(ax, gdf_roi, df_float, df_outcrop, df_recon, df_trap, mode_bintang=False)
        elif gdf_roi is not None:
            gdf_roi.boundary.plot(ax=ax, edgecolor="black", linewidth=1.2)

        cbar = plt.colorbar(im, ax=ax, fraction=0.036, pad=0.09)
        cbar.set_label("Skor Mineral Prospectivity Index (MPI)", fontsize=8.5)
        ax.legend(loc="upper right", bbox_to_anchor=(1.02, -0.09), ncol=2, frameon=False, fontsize=7.8)
        plt.subplots_adjust(left=0.14, right=0.86, top=0.88, bottom=0.28)

    # 3. PETA GEOLOGI SATELIT & SATUAN BATUAN (Qal Terkoreksi + Lineament Lurus)
    elif pilihan_peta.startswith("3."):
        fig, ax = plt.subplots(figsize=(9.8, 8.8), dpi=dpi)
        fig.patch.set_facecolor("white")
        _gambar_bingkai_kartografi(ax, bounds, label_panel=f"PETA GEOLOGI & KELURUSAN STRUKTUR — {nama_proyek.upper()}", teks_wilayah=teks_wilayah)
        cmap_geo = ListedColormap(["#2ecc71", "#e67e22", "#e74c3c", "#f1c40f"])
        m_geo, cm_geo = _siapkan_raster_transparan(rasters["geo"], cmap_geo)
        ax.imshow(m_geo, extent=extent, cmap=cm_geo, vmin=1, vmax=4, alpha=0.88, aspect="auto")

        for idx_l, seg in enumerate(lineaments_lurus):
            ax.plot(
                seg["lon"], seg["lat"],
                color="#212121", linestyle=(0, (5, 2)), linewidth=1.25, alpha=0.85,
                label="Kelurusan Struktur / Sesar" if idx_l == 0 else None, zorder=6
            )

        if tampilkan_target:
            _plot_overlay_target(ax, gdf_roi, df_float, df_outcrop, df_recon, df_trap, mode_bintang=False)
        elif gdf_roi is not None:
            gdf_roi.boundary.plot(ax=ax, edgecolor="black", linewidth=1.2)

        handles_geo = [
            Patch(facecolor="#2ecc71", label="1. Batuan Intrusif Mafik–Intermediet (Diorit)"),
            Patch(facecolor="#e67e22", label="2. Batuan Vulkanik Silisik & Piroklastik"),
            Patch(facecolor="#e74c3c", label="3. Zona Alterasi Hidrotermal (Argilik / Gossan)"),
            Patch(facecolor="#f1c40f", label="4. Endapan Aluvial Kuarter Qal (< 50 mdpl, < 5°)"),
            Line2D([0], [0], color="#212121", lw=1.3, linestyle=(0, (5, 2)), label="Kelurusan Struktur / Sesar"),
        ]
        ax.legend(
            handles=handles_geo,
            title="Legend — Satuan Litologi & Struktur", loc="upper right", bbox_to_anchor=(1.02, -0.09), frameon=False, fontsize=7.6
        )
        plt.subplots_adjust(left=0.14, right=0.88, top=0.88, bottom=0.29)

    # 4. PETA MULTI-PANEL 4 ZONA (STRUKTUR + 3 ALTERASI)
    elif pilihan_peta.startswith("4."):
        fig, axes = plt.subplots(2, 2, figsize=(13.5, 11.8), dpi=dpi)
        fig.patch.set_facecolor("white")
        panels = [
            ("(a) Hierarki Sesar & Kelurusan (SAR)", rasters["struct"], "inferno"),
            ("(b) Indeks Gossan / Oksida Besi", rasters["iron"], "YlOrRd"),
            ("(c) Alterasi Argilik / Lempung", rasters["clay"], "YlOrBr"),
            ("(d) Indeks Kuarsa / Silika Termal (OLI-TIRS)", rasters["silica"], "plasma"),
        ]
        for ax, (judul_p, arr_p, cmap_p) in zip(axes.flatten(), panels):
            _gambar_bingkai_kartografi(ax, bounds, label_panel=judul_p)
            m_p, cm_p = _siapkan_raster_transparan(arr_p, cmap_p)
            im_p = ax.imshow(m_p, extent=extent, cmap=cm_p, aspect="auto")
            if tampilkan_target:
                _plot_overlay_target(ax, gdf_roi, df_float, df_outcrop, df_recon, df_trap, mode_bintang=True)
            elif gdf_roi is not None:
                gdf_roi.boundary.plot(ax=ax, edgecolor="black", linewidth=1.1)
            plt.colorbar(im_p, ax=ax, fraction=0.036, pad=0.09)
        plt.subplots_adjust(left=0.09, right=0.91, top=0.92, bottom=0.14, wspace=0.35, hspace=0.40)

    # 5 s.d. 12. PETA LAYER TUNGGAL SPESIFIK
    else:
        peta_map_cfg = {
            "5.": ("PETA HIERARKI STRUKTUR & KELURUSAN SESAR (SAR)", rasters["struct"], "inferno", "Indeks Kelurusan Sesar"),
            "6.": ("PETA KRONOLOGI LAHAN (BATUAN TUA VS MUDA)", rasters["history"], "viridis", "Indeks Batuan Tua Terdislokasi"),
            "7.": ("PETA INDEKS GOSSAN / OKSIDA BESI", rasters["iron"], "YlOrRd", "Indeks Oksida Besi (Fe-Oxide)"),
            "8.": ("PETA ALTERASI ARGILIK / MINERAL LEMPUNG", rasters["clay"], "YlOrBr", "Indeks Alterasi Argilik"),
            "9.": ("PETA INDEKS KUARSA / SILIKA TERMAL (OLI-TIRS)", rasters["silica"], "plasma", "Indeks Silika / Kuarsa"),
            "10.": ("PETA STRUKTUR TANAH & SAPROLIT (SOILGRIDS)", rasters["soil"], "YlOrBr", "Indeks Ketebalan Saprolit/Lempung"),
            "11.": ("PETA POTENSI JEBAKAN ALUVIAL SUNGAI (SPI)", rasters["spi"], "Blues", "Stream Power Index (SPI)"),
            "12.": ("PETA TOPOGRAFI & KONTUR ELEVASI (DEM)", rasters["dem"], "terrain", "Elevasi (mdpl)"),
        }
        kode_prefix = pilihan_peta.split()[0]
        judul_l, arr_l, cmap_l, lbl_cbar = peta_map_cfg.get(
            kode_prefix, (pilihan_peta.upper(), mpi_raw, "turbo", "Nilai Indeks")
        )
        m_l, cm_l = _siapkan_raster_transparan(arr_l, cmap_l)

        fig, ax = plt.subplots(figsize=(9.8, 8.8), dpi=dpi)
        fig.patch.set_facecolor("white")
        _gambar_bingkai_kartografi(ax, bounds, label_panel=f"{judul_l} — {nama_proyek.upper()}", teks_wilayah=teks_wilayah)
        im = ax.imshow(m_l, extent=extent, cmap=cm_l, aspect="auto")

        if kode_prefix == "12.":
            dem_c = np.nan_to_num(dem_raw, nan=np.nanmedian(dem_raw))
            ax.contour(np.linspace(bounds.left, bounds.right, dem_c.shape[1]), np.linspace(bounds.top, bounds.bottom, dem_c.shape[0]), dem_c, levels=15, colors="black", linewidths=0.55, alpha=0.55)

        if tampilkan_target:
            _plot_overlay_target(ax, gdf_roi, df_float, df_outcrop, df_recon, df_trap, mode_bintang=False)
        elif gdf_roi is not None:
            gdf_roi.boundary.plot(ax=ax, edgecolor="black", linewidth=1.2)

        cbar = plt.colorbar(im, ax=ax, fraction=0.036, pad=0.09)
        cbar.set_label(lbl_cbar, fontsize=8.5)
        if tampilkan_target:
            ax.legend(loc="upper right", bbox_to_anchor=(1.02, -0.09), ncol=2, frameon=False, fontsize=7.8)
        plt.subplots_adjust(left=0.14, right=0.86, top=0.88, bottom=0.28)

    buf = io.BytesIO()
    fig.savefig(buf, format=format_file, dpi=dpi, bbox_inches="tight")
    plt.close(fig)
    buf.seek(0)
    return buf.getvalue()


# ==============================================================================
# TAHAP 3: PENAMPANG MELINTANG TERFILTER & KOMPOSIT LOG 1D (RECON + TRAP)
# ==============================================================================
def filter_stasiun_ke_penampang(stasiun_list, p_awal, p_akhir, sektor_target=None, max_koridor_deg=0.0045):
    """
    Memproyeksikan stasiun HANYA jika berada di dalam koridor tegak lurus segmen sayatan (0 <= t <= 1)
    dan sesuai sektornya (Utara/Tengah/Selatan), sehingga titik sektor utara tidak ikut ditarik ke penampang tengah.
    """
    x1, y1 = p_awal
    x2, y2 = p_akhir
    dx, dy = x2 - x1, y2 - y1
    panjang_sq = dx * dx + dy * dy
    if panjang_sq == 0:
        return []

    terproyeksi = []
    for st in stasiun_list:
        if sektor_target and st.get("sektor") and st.get("sektor") != sektor_target:
            continue
        px, py = float(st["lon"]), float(st["lat"])
        t = ((px - x1) * dx + (py - y1) * dy) / panjang_sq
        if not (-0.02 <= t <= 1.02):
            continue

        proj_x = x1 + t * dx
        proj_y = y1 + t * dy
        jarak_tegak_lurus = np.hypot(px - proj_x, py - proj_y)
        if jarak_tegak_lurus <= max_koridor_deg:
            st_proj = dict(st)
            st_proj["jarak_profil_km"] = t * np.hypot(dx, dy) * 111.32
            terproyeksi.append(st_proj)

    return sorted(terproyeksi, key=lambda s: s["jarak_profil_km"])


def plot_penampang_melintang_terkoreksi(ax, jarak_dem_km, elev_dem_m, stasiun_terfilter, judul_lintasan):
    """
    Mengunci elevasi setiap stasiun tepat pada kurva topografi DEM (memastikan TRAP berada di lembah
    dan RECON di lereng/punggungan) serta mengatur tinggi label bertingkat agar tidak bertumpuk.
    """
    ax.plot(jarak_dem_km, elev_dem_m, color="#3E2723", linewidth=1.8, label="Profil Topografi DEM")
    ax.fill_between(jarak_dem_km, elev_dem_m, np.min(elev_dem_m) - 25, color="#D7CCC8", alpha=0.45)

    stasiun_urut = sorted(stasiun_terfilter, key=lambda s: s["jarak_profil_km"])
    tangga_offset_y = [22, 44, 66, 28, 52]

    for idx, st in enumerate(stasiun_urut):
        kode = st.get("kode_target") or st.get("kode", "ST")
        x_pos = float(st["jarak_profil_km"])
        y_pos = float(np.interp(x_pos, jarak_dem_km, elev_dem_m))

        is_trap = str(kode).startswith("TRAP")
        warna_titik = "#1565C0" if is_trap else "#C62828"
        bentuk_titik = "v" if is_trap else "^"

        ax.scatter([x_pos], [y_pos], color=warna_titik, marker=bentuk_titik, s=75, edgecolor="black", zorder=12)

        y_off = tangga_offset_y[idx % len(tangga_offset_y)]
        ax.annotate(
            f"{kode}\n({fmt_id(y_pos, 1)} mdpl)",
            xy=(x_pos, y_pos),
            xytext=(0, y_off),
            textcoords="offset points",
            ha="center",
            va="bottom",
            fontsize=7.4,
            fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.22", fc="white", ec=warna_titik, lw=0.9, alpha=0.92),
            arrowprops=dict(arrowstyle="-|>", color=warna_titik, lw=0.8, shrinkA=0, shrinkB=3),
            zorder=15,
        )

    ax.set_ylim(np.min(elev_dem_m) - 20, np.max(elev_dem_m) + 90)
    ax.set_xlabel("Jarak Sepanjang Lintasan (km)", fontsize=8.5)
    ax.set_ylabel("Elevasi (mdpl)", fontsize=8.5)
    ax.set_title(judul_lintasan, fontsize=9.5, fontweight="bold")
    ax.grid(True, linestyle="--", alpha=0.35)


def buat_gambar_log_komposit(stasiun_list, tipe_grup="RECON", dpi=300):
    """
    Menggabungkan log stratigrafi/alterasi 1D menjadi 2 gambar komposit (RECON: 2x3, TRAP: 2x2).
    Menggunakan ketebalan saprolit spesifik per titik RECON dan memperbaiki label kedalaman 16-50 m
    pada TRAP menjadi Batuan Dasar Formasi Gunungapi/Intrusi (Bedrock), bukan Qal.
    """
    grup = [s for s in stasiun_list if str(s.get("kode_target") or s.get("kode", "")).startswith(tipe_grup)]
    if not grup:
        return None

    ncols = 3 if tipe_grup == "RECON" else 2
    nrows = int(np.ceil(len(grup) / ncols))
    fig, axes = plt.subplots(nrows, ncols, figsize=(4.3 * ncols, 5.2 * nrows), dpi=dpi)
    axes = np.atleast_1d(axes).flatten()

    for idx, ax in enumerate(axes):
        if idx >= len(grup):
            ax.axis("off")
            continue

        st = grup[idx]
        kode = st.get("kode_target") or st.get("kode", f"{tipe_grup}-{idx+1:02d}")
        elev_val = st.get("elevasi_mdpl") or st.get("elevasi_m", 0.0)
        saprolit_m = float(st.get("ketebalan_saprolit_m", 6.5))
        sap_str = fmt_id(saprolit_m, 2)

        if tipe_grup == "RECON":
            batas_urat = round(min(34.0, saprolit_m + 14.5), 1)
            urat_str = fmt_id(batas_urat, 1)
            lapisan = [
                (0.0, 1.5, "#8D6E63", "Tanah Penutup / Laterit (0–1,5 m)"),
                (1.5, saprolit_m, "#D7CCC8", f"Zona Saprolit Teralterasi (1,5–{sap_str} m)"),
                (saprolit_m, batas_urat, "#FFE082", f"Zona Urat Kuarsa-Sulfida Au-Cu ({sap_str}–{urat_str} m)"),
                (batas_urat, 50.0, "#90A4AE", f"Batuan Dasar Vulkanik-Intrusi ({urat_str}–50,0 m)"),
            ]
        else:
            # Perbaikan geologis: 16,0 - 50,0 m adalah Batuan Dasar (Bedrock), bukan Qal
            lapisan = [
                (0.0, 3.0, "#A1887F", "Lanau-Lempung Permukaan / Overburden (0–3,0 m)"),
                (3.0, 12.0, "#FFF59D", "Pasir Kerikilan & Mineral Berat — Qal (3,0–12,0 m)"),
                (12.0, 16.0, "#FFB74D", "Kerakal Basal / Paleochannel — Qal (12,0–16,0 m)"),
                (16.0, 50.0, "#78909C", "Batuan Dasar Formasi Gunungapi/Intrusi (Bedrock)"),
            ]

        for z_top, z_bot, warna, label in lapisan:
            ax.bar(0.5, z_bot - z_top, bottom=z_top, width=0.62, color=warna, edgecolor="black", linewidth=0.8)
            ax.text(0.5, (z_top + z_bot) / 2.0, label, ha="center", va="center", fontsize=6.4, fontweight="bold")

        ax.set_ylim(50, 0)
        ax.set_xlim(0, 1)
        ax.set_xticks([])
        ax.set_ylabel("Kedalaman (m)", fontsize=8)
        ax.set_title(f"{kode} (Elev. {fmt_id(elev_val, 1)} mdpl)", fontsize=9, fontweight="bold")

    judul_utama = (
        "Komposit Log Konseptual 1D Zona Primer & Alterasi (RECON-01 s/d RECON-06)"
        if tipe_grup == "RECON"
        else "Komposit Log Konseptual 1D Endapan Aluvial & Batuan Dasar (TRAP-01 s/d TRAP-04)"
    )
    fig.suptitle(judul_utama, fontsize=11, fontweight="bold", y=0.99)
    plt.tight_layout(rect=[0, 0, 1, 0.96])

    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi, bbox_inches="tight")
    plt.close(fig)
    buf.seek(0)
    return buf.getvalue()


def ekspor_semua_peta_zip(
    nama_proyek, bounds, rasters,
    df_float=None, df_outcrop=None, df_recon=None, df_trap=None,
    jaringan_alur_dem=None, jaringan_osm=None, jalur_lacak=None,
    gdf_roi=None, tampilkan_target=True, dpi=300, teks_wilayah=None
):
    """Membungkus seluruh 12 jenis peta kartografi 300 DPI ke dalam 1 file ZIP."""
    zip_buf = io.BytesIO()
    prefix_proyek = nama_proyek.replace(" ", "_")
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for item_peta in DAFTAR_PILIHAN_PETA:
            png_bytes = render_peta_pilihan(
                item_peta, nama_proyek, bounds, rasters,
                df_float=df_float, df_outcrop=df_outcrop, df_recon=df_recon, df_trap=df_trap,
                jaringan_alur_dem=jaringan_alur_dem, jaringan_osm=jaringan_osm, jalur_lacak=jalur_lacak,
                gdf_roi=gdf_roi, tampilkan_target=tampilkan_target, format_file="png", dpi=dpi,
                teks_wilayah=teks_wilayah
            )
            slug = item_peta.split("(")[0].strip().replace(".", "").replace(" ", "_").replace("/", "-")
            zf.writestr(f"{prefix_proyek}_{slug}.png", png_bytes)
    zip_buf.seek(0)
    return zip_buf.getvalue()
