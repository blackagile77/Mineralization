import io
import zipfile
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.colors import ListedColormap, LinearSegmentedColormap
from matplotlib.patches import Patch, Rectangle
from matplotlib.lines import Line2D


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


def _gambar_bingkai_kartografi(ax, bounds, label_panel=None):
    """Menambahkan bingkai luar, koordinat DMS 4 sisi, panah utara, dan skala batang km."""
    outer_box = Rectangle(
        (-0.14, -0.25), 1.24, 1.35, transform=ax.transAxes,
        fill=False, edgecolor="black", linewidth=1.3, clip_on=False
    )
    ax.add_patch(outer_box)

    if label_panel:
        ax.text(
            -0.11, 1.05, label_panel, transform=ax.transAxes,
            fontsize=11, fontweight="bold", va="bottom", ha="left"
        )

    xticks = np.linspace(bounds.left, bounds.right, 5)
    yticks = np.linspace(bounds.bottom, bounds.top, 5)
    ax.set_xticks(xticks)
    ax.set_yticks(yticks)
    ax.set_xticklabels([format_dms(x, is_lat=False) for x in xticks], fontsize=7.8)
    ax.set_yticklabels([format_dms(y, is_lat=True) for y in yticks], fontsize=7.8, rotation=90, va="center")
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

    # Skala Batang Kilometer
    lat_tengah = (bounds.top + bounds.bottom) / 2.0
    km_per_deg_lon = max(111.320 * np.cos(np.radians(lat_tengah)), 1e-5)
    lebar_km = (bounds.right - bounds.left) * km_per_deg_lon
    pilihan_skala = [0.2, 0.5, 1, 2, 3, 5, 10, 20, 50]
    skala_km = min(pilihan_skala, key=lambda x: abs(x - lebar_km * 0.35))
    skala_deg = skala_km / km_per_deg_lon

    x0_sb = bounds.left
    y0_sb = bounds.bottom - (bounds.top - bounds.bottom) * 0.11
    h_sb = (bounds.top - bounds.bottom) * 0.015
    for seg in range(4):
        seg_w = skala_deg / 4.0
        warna_seg = "black" if seg % 2 == 0 else "white"
        ax.add_patch(Rectangle(
            (x0_sb + seg * seg_w, y0_sb), seg_w, h_sb,
            facecolor=warna_seg, edgecolor="black", linewidth=0.8, clip_on=False
        ))
    ax.text(x0_sb, y0_sb + h_sb * 1.4, "0", fontsize=7.5, ha="center", clip_on=False)
    ax.text(x0_sb + skala_deg / 2.0, y0_sb + h_sb * 1.4, f"{skala_km / 2:g}", fontsize=7.5, ha="center", clip_on=False)
    ax.text(x0_sb + skala_deg, y0_sb + h_sb * 1.4, f"{skala_km:g} Kilometers", fontsize=7.5, ha="left", clip_on=False)


def _plot_overlay_target(ax, gdf_roi=None, df_float=None, df_outcrop=None, df_recon=None, df_trap=None, mode_bintang=False):
    """Menambahkan batas SHP dan titik target ke atas peta."""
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

    if has_float:
        ax.scatter(df_float["lon"], df_float["lat"], c="#00e5ff", edgecolors="black", s=45, zorder=6, label="Sampel Float")
        if df_outcrop is not None and not df_outcrop.empty:
            ax.scatter(df_outcrop["lon_target"], df_outcrop["lat_target"], c="#ff1744", edgecolors="white", marker="^", s=85, zorder=7, label="Target Singkapan")
            for _, ro in df_outcrop.iterrows():
                ax.annotate(str(ro["kode_target"]), (ro["lon_target"], ro["lat_target"]), xytext=(4, 4), textcoords="offset points",
                            fontsize=7, fontweight="bold", bbox=dict(boxstyle="round,pad=0.12", fc="white", alpha=0.85, lw=0.4), zorder=8)
    else:
        if df_recon is not None and not df_recon.empty:
            ax.scatter(df_recon["lon"], df_recon["lat"], c="#ff1744", edgecolors="white", marker="^", s=85, zorder=7, label="Target Primer (RECON)")
            for _, rc in df_recon.iterrows():
                ax.annotate(str(rc["kode_target"]), (rc["lon"], rc["lat"]), xytext=(4, 4), textcoords="offset points",
                            fontsize=7, fontweight="bold", bbox=dict(boxstyle="round,pad=0.12", fc="white", alpha=0.85, lw=0.4), zorder=8)
        if df_trap is not None and not df_trap.empty:
            ax.scatter(df_trap["lon"], df_trap["lat"], c="#00e5ff", edgecolors="black", marker="o", s=50, zorder=6, label="Jebakan Aluvial (TRAP)")


def render_peta_pilihan(
    pilihan_peta, nama_proyek, bounds, rasters,
    df_float=None, df_outcrop=None, df_recon=None, df_trap=None,
    jaringan_alur_dem=None, jaringan_osm=None, jalur_lacak=None,
    gdf_roi=None, tampilkan_target=True, format_file="png", dpi=300
):
    """
    Menghasilkan bytes gambar (PNG 300 DPI atau PDF Vektor) sesuai jenis peta yang dipilih.
    """
    extent = [bounds.left, bounds.right, bounds.bottom, bounds.top]
    mpi_arr = np.nan_to_num(rasters["mpi"], nan=0.0)
    struct_arr = np.nan_to_num(rasters["struct"], nan=0.0)
    dem_arr = np.nan_to_num(rasters["dem"], nan=0.0)

    # 1. PETA PERBANDINGAN JURNAL (a) & (b)
    if pilihan_peta.startswith("1."):
        fig, axes = plt.subplots(1, 2, figsize=(15, 7.8), dpi=dpi)
        fig.patch.set_facecolor("white")

        kelas_mpi = np.zeros_like(mpi_arr, dtype=int)
        kelas_mpi[mpi_arr >= 0.35] = 1
        kelas_mpi[mpi_arr >= 0.55] = 2
        kelas_mpi[mpi_arr >= 0.72] = 3
        cmap_4kelas = ListedColormap(["#3b78b8", "#8ec657", "#f4e842", "#d73027"])
        cmap_kontinu = LinearSegmentedColormap.from_list("gold_pot", ["#2c7bb6", "#7fbc41", "#ffffbf", "#fdae61", "#d7191c"])

        rows, cols = mpi_arr.shape
        X, Y = np.meshgrid(np.linspace(bounds.left, bounds.right, cols), np.linspace(bounds.top, bounds.bottom, rows))

        for idx, ax in enumerate(axes):
            _gambar_bingkai_kartografi(ax, bounds, label_panel=f"({'a' if idx == 0 else 'b'})")
            if idx == 0:
                ax.imshow(kelas_mpi, extent=extent, cmap=cmap_4kelas, vmin=0, vmax=3, aspect="auto")
            else:
                ax.imshow(mpi_arr, extent=extent, cmap=cmap_kontinu, vmin=0, vmax=1, aspect="auto")
                ambang = np.percentile(struct_arr, 88)
                ax.contour(X, Y, struct_arr, levels=[ambang], colors=["#3b3528"], linewidths=1.3, linestyles="--", alpha=0.85)
            if tampilkan_target:
                _plot_overlay_target(ax, gdf_roi, df_float, df_outcrop, df_recon, df_trap, mode_bintang=True)
            elif gdf_roi is not None:
                gdf_roi.boundary.plot(ax=ax, edgecolor="black", linewidth=1.2)

        axes[0].legend(
            handles=[
                Line2D([0], [0], marker="*", color="w", label="Gold Mineralisation", markerfacecolor="black", markersize=12),
                Patch(facecolor="#3b78b8", edgecolor="gray", label="Very Low"),
                Patch(facecolor="#8ec657", edgecolor="gray", label="Low"),
                Patch(facecolor="#f4e842", edgecolor="gray", label="High"),
                Patch(facecolor="#d73027", edgecolor="gray", label="Very High"),
            ],
            title="Legend — Gold Potential", loc="upper center", bbox_to_anchor=(0.68, -0.07), frameon=False, fontsize=8.5
        )
        axes[1].legend(
            handles=[
                Line2D([0], [0], marker="*", color="w", label="Gold Mineralisation", markerfacecolor="black", markersize=12),
                Line2D([0], [0], color="#3b3528", lw=1.4, linestyle="--", label="Lineaments / Struktur"),
                Patch(facecolor="#d7191c", edgecolor="gray", label=f"High ({np.max(mpi_arr):.2f})"),
                Patch(facecolor="#2c7bb6", edgecolor="gray", label=f"Low ({np.min(mpi_arr):.2f})"),
            ],
            title="Legend — Gold Potential & Structure", loc="upper center", bbox_to_anchor=(0.68, -0.07), frameon=False, fontsize=8.5
        )
        plt.subplots_adjust(left=0.08, right=0.93, top=0.90, bottom=0.22, wspace=0.26)

    # 2. PETA PROSPEKSI MINERAL TERPADU (MPI) LENGKAP
    elif pilihan_peta.startswith("2."):
        fig, ax = plt.subplots(figsize=(9.5, 8.2), dpi=dpi)
        fig.patch.set_facecolor("white")
        _gambar_bingkai_kartografi(ax, bounds, label_panel=f"PETA PROSPEKSI EMAS (MPI) — {nama_proyek.upper()}")
        im = ax.imshow(mpi_arr, extent=extent, cmap="turbo", vmin=0, vmax=1, aspect="auto")
        ax.contour(np.linspace(bounds.left, bounds.right, dem_arr.shape[1]), np.linspace(bounds.top, bounds.bottom, dem_arr.shape[0]), dem_arr, levels=12, colors="black", linewidths=0.45, alpha=0.45)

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
        ax.legend(loc="upper center", bbox_to_anchor=(0.68, -0.07), ncol=2, frameon=False, fontsize=8)
        plt.subplots_adjust(left=0.14, right=0.86, top=0.88, bottom=0.22)

    # 3. PETA GEOLOGI SATELIT & SATUAN BATUAN
    elif pilihan_peta.startswith("3."):
        fig, ax = plt.subplots(figsize=(9.5, 8.2), dpi=dpi)
        fig.patch.set_facecolor("white")
        _gambar_bingkai_kartografi(ax, bounds, label_panel=f"PETA GEOLOGI & KELURUSAN STRUKTUR — {nama_proyek.upper()}")
        geo_grid = np.nan_to_num(rasters["geo"], nan=1.0)
        cmap_geo = ListedColormap(["#2ecc71", "#e67e22", "#e74c3c", "#f1c40f"])
        ax.imshow(geo_grid, extent=extent, cmap=cmap_geo, vmin=1, vmax=4, alpha=0.88, aspect="auto")
        ax.contour(np.linspace(bounds.left, bounds.right, struct_arr.shape[1]), np.linspace(bounds.top, bounds.bottom, struct_arr.shape[0]), struct_arr, levels=[0.55, 0.72], colors="black", linewidths=[0.8, 1.4], alpha=0.75)

        if tampilkan_target:
            _plot_overlay_target(ax, gdf_roi, df_float, df_outcrop, df_recon, df_trap, mode_bintang=False)
        elif gdf_roi is not None:
            gdf_roi.boundary.plot(ax=ax, edgecolor="black", linewidth=1.2)

        ax.legend(
            handles=[
                Patch(facecolor="#2ecc71", label="1. Batuan Intrusif Mafik–Intermediet (Diorit)"),
                Patch(facecolor="#e67e22", label="2. Batuan Vulkanik Silisik & Piroklastik"),
                Patch(facecolor="#e74c3c", label="3. Zona Alterasi Hidrotermal (Argilik / Gossan)"),
                Patch(facecolor="#f1c40f", label="4. Endapan Aluvial & Koluvial Lembah (Kuarter)"),
            ],
            title="Legend — Satuan Litologi & Struktur", loc="upper center", bbox_to_anchor=(0.68, -0.07), frameon=False, fontsize=8
        )
        plt.subplots_adjust(left=0.14, right=0.88, top=0.88, bottom=0.23)

    # 4. PETA MULTI-PANEL 4 ZONA (STRUKTUR + 3 ALTERASI)
    elif pilihan_peta.startswith("4."):
        fig, axes = plt.subplots(2, 2, figsize=(13.5, 11.5), dpi=dpi)
        fig.patch.set_facecolor("white")
        panels = [
            ("(a) Hierarki Sesar & Kelurusan (SAR)", rasters["struct"], "inferno"),
            ("(b) Indeks Gossan / Oksida Besi", rasters["iron"], "YlOrRd"),
            ("(c) Alterasi Argilik / Lempung", rasters["clay"], "YlOrBr"),
            ("(d) Indeks Kuarsa / Silika Termal", rasters["silica"], "plasma"),
        ]
        for ax, (judul_p, arr_p, cmap_p) in zip(axes.flatten(), panels):
            _gambar_bingkai_kartografi(ax, bounds, label_panel=judul_p)
            arr_c = np.nan_to_num(arr_p, nan=0.0)
            im_p = ax.imshow(arr_c, extent=extent, cmap=cmap_p, aspect="auto")
            if tampilkan_target:
                _plot_overlay_target(ax, gdf_roi, df_float, df_outcrop, df_recon, df_trap, mode_bintang=True)
            elif gdf_roi is not None:
                gdf_roi.boundary.plot(ax=ax, edgecolor="black", linewidth=1.1)
            plt.colorbar(im_p, ax=ax, fraction=0.036, pad=0.09)
        plt.subplots_adjust(left=0.09, right=0.91, top=0.92, bottom=0.12, wspace=0.35, hspace=0.36)

    # 5 s.d. 12. PETA LAYER TUNGGAL SPESIFIK
    else:
        peta_map_cfg = {
            "5.": ("PETA HIERARKI STRUKTUR & KELURUSAN SESAR (SAR)", rasters["struct"], "inferno", "Indeks Kelurusan Sesar"),
            "6.": ("PETA KRONOLOGI LAHAN (BATUAN TUA VS MUDA)", rasters["history"], "viridis", "Indeks Batuan Tua Terdislokasi"),
            "7.": ("PETA INDEKS GOSSAN / OKSIDA BESI", rasters["iron"], "YlOrRd", "Indeks Oksida Besi (Fe-Oxide)"),
            "8.": ("PETA ALTERASI ARGILIK / MINERAL LEMPUNG", rasters["clay"], "YlOrBr", "Indeks Alterasi Argilik"),
            "9.": ("PETA INDEKS KUARSA / SILIKA TERMAL", rasters["silica"], "plasma", "Indeks Silika / Kuarsa"),
            "10.": ("PETA STRUKTUR TANAH & SAPROLIT (SOILGRIDS)", rasters["soil"], "YlOrBr", "Indeks Ketebalan Tanah/Lempung"),
            "11.": ("PETA POTENSI JEBAKAN ALUVIAL SUNGAI (SPI)", rasters["spi"], "Blues", "Stream Power Index (SPI)"),
            "12.": ("PETA TOPOGRAFI & KONTUR ELEVASI (DEM)", rasters["dem"], "terrain", "Elevasi (mdpl)"),
        }
        kode_prefix = pilihan_peta.split()[0]
        judul_l, arr_l, cmap_l, lbl_cbar = peta_map_cfg.get(
            kode_prefix, (pilihan_peta.upper(), mpi_arr, "turbo", "Nilai Indeks")
        )
        arr_clean = np.nan_to_num(arr_l, nan=0.0)

        fig, ax = plt.subplots(figsize=(9.5, 8.2), dpi=dpi)
        fig.patch.set_facecolor("white")
        _gambar_bingkai_kartografi(ax, bounds, label_panel=f"{judul_l} — {nama_proyek.upper()}")
        im = ax.imshow(arr_clean, extent=extent, cmap=cmap_l, aspect="auto")

        if kode_prefix == "12.":
            ax.contour(np.linspace(bounds.left, bounds.right, dem_arr.shape[1]), np.linspace(bounds.top, bounds.bottom, dem_arr.shape[0]), dem_arr, levels=15, colors="black", linewidths=0.55, alpha=0.55)

        if tampilkan_target:
            _plot_overlay_target(ax, gdf_roi, df_float, df_outcrop, df_recon, df_trap, mode_bintang=False)
        elif gdf_roi is not None:
            gdf_roi.boundary.plot(ax=ax, edgecolor="black", linewidth=1.2)

        cbar = plt.colorbar(im, ax=ax, fraction=0.036, pad=0.09)
        cbar.set_label(lbl_cbar, fontsize=8.5)
        if tampilkan_target:
            ax.legend(loc="upper center", bbox_to_anchor=(0.68, -0.07), ncol=2, frameon=False, fontsize=8)
        plt.subplots_adjust(left=0.14, right=0.86, top=0.88, bottom=0.22)

    buf = io.BytesIO()
    fig.savefig(buf, format=format_file, dpi=dpi, bbox_inches="tight")
    plt.close(fig)
    buf.seek(0)
    return buf.getvalue()


def ekspor_semua_peta_zip(
    nama_proyek, bounds, rasters,
    df_float=None, df_outcrop=None, df_recon=None, df_trap=None,
    jaringan_alur_dem=None, jaringan_osm=None, jalur_lacak=None,
    gdf_roi=None, tampilkan_target=True, dpi=300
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
                gdf_roi=gdf_roi, tampilkan_target=tampilkan_target, format_file="png", dpi=dpi
            )
            slug = item_peta.split("(")[0].strip().replace(".", "").replace(" ", "_").replace("/", "-")
            zf.writestr(f"{prefix_proyek}_{slug}.png", png_bytes)
    zip_buf.seek(0)
    return zip_buf.getvalue()
