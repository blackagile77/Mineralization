import io
import zipfile
import textwrap
import numpy as np
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.gridspec import GridSpec
from matplotlib.colors import ListedColormap, LinearSegmentedColormap
from matplotlib.patches import Patch, Rectangle
from matplotlib.lines import Line2D

from gee_engine import ekstrak_lineament_hough, hitung_ambang_zonasi_mpi

DAFTAR_PILIHAN_PETA = [
    "1a. Peta Potensi Emas 4 Kelas (MPI Diskrit)",
    "1b. Peta Potensi Emas Kontinu + Kelurusan Struktur (Lineaments)",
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


def _normalize_bounds(bounds):
    if hasattr(bounds, "left"):
        return float(bounds.left), float(bounds.right), float(bounds.bottom), float(bounds.top)
    left, right, bottom, top = [float(x) for x in bounds]
    return left, right, bottom, top


def fmt_id(val, dec=2):
    if val is None or (isinstance(val, (float, np.floating)) and np.isnan(val)):
        return "-"
    s = f"{float(val):,.{dec}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def format_dms(val, is_lat=True):
    arah = ("N" if val >= 0 else "S") if is_lat else ("E" if val >= 0 else "W")
    v = abs(float(val))
    deg = int(v)
    mnt_full = (v - deg) * 60.0
    mnt = int(mnt_full)
    sec = int(round((mnt_full - mnt) * 60.0))
    if sec == 60:
        sec = 0
        mnt += 1
    if mnt == 60:
        mnt = 0
        deg += 1
    return f"{deg}°{mnt}'{sec}\"{arah}"


def _as_float_2d(arr, shape_fallback=(10, 10)):
    if arr is None:
        return np.full(shape_fallback, np.nan, dtype=np.float64)
    a = np.asarray(arr, dtype=np.float64)
    if a.ndim == 3:
        a = a[:, :, 0]
    if a.ndim != 2 or a.size == 0:
        return np.full(shape_fallback, np.nan, dtype=np.float64)
    return a


def _siapkan_raster_transparan(arr, cmap_obj):
    masked = np.ma.masked_invalid(_as_float_2d(arr))
    cmap_copy = cmap_obj.copy() if hasattr(cmap_obj, "copy") else plt.get_cmap(cmap_obj).copy()
    cmap_copy.set_bad(alpha=0.0)
    return masked, cmap_copy


def _ekstrak_lineaments_aman(dem_arr, bounds, struct_arr=None):
    if dem_arr is None or not np.isfinite(dem_arr).any():
        return []
    left, right, bottom, top = _normalize_bounds(bounds)
    ext_or_b = bounds if hasattr(bounds, "left") else [left, right, bottom, top]
    try:
        if struct_arr is not None and np.asarray(struct_arr).shape == np.asarray(dem_arr).shape:
            return ekstrak_lineament_hough(
                dem_arr, ext_or_b,
                min_panjang_km=0.6, max_panjang_km=2.5, max_garis=28,
                struct_arr=struct_arr,
            )
        return ekstrak_lineament_hough(
            dem_arr, ext_or_b,
            min_panjang_km=0.6, max_panjang_km=2.5, max_garis=28,
        )
    except Exception:
        return []


def _format_graticule_main(ax, bounds):
    left, right, bottom, top = _normalize_bounds(bounds)
    ax.set_xlim(left, right)
    ax.set_ylim(bottom, top)
    xticks = np.linspace(left, right, 5)
    yticks = np.linspace(bottom, top, 5)
    ax.set_xticks(xticks)
    ax.set_yticks(yticks)
    ax.set_xticklabels([format_dms(x, is_lat=False) for x in xticks], fontsize=7.6)
    ax.set_yticklabels([format_dms(y, is_lat=True) for y in yticks], fontsize=7.6, rotation=90, va="center")
    ax.tick_params(
        top=True, bottom=True, left=True, right=True,
        labeltop=True, labelbottom=True, labelleft=True, labelright=True,
        direction="out", length=4.5, width=0.9
    )
    for sp in ax.spines.values():
        sp.set_linewidth(1.4)
        sp.set_color("black")


def _gambar_skala_batang_di_ax(ax, bounds, y_frac=0.22):
    left, right, bottom, top = _normalize_bounds(bounds)
    lat_tengah = 0.5 * (top + bottom)
    km_per_deg_lon = max(111.320 * np.cos(np.radians(lat_tengah)), 1e-5)
    lebar_km = (right - left) * km_per_deg_lon
    pilihan = [0.2, 0.5, 1, 2, 3, 5, 10, 20, 50]
    skala_km = min(pilihan, key=lambda x: abs(x - lebar_km * 0.35))

    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    x0, w_total, h_bar = 0.14, 0.72, 0.11
    for i in range(4):
        ax.add_patch(Rectangle(
            (x0 + i * (w_total / 4.0), y_frac), w_total / 4.0, h_bar,
            facecolor=("black" if i % 2 == 0 else "white"),
            edgecolor="black", linewidth=0.8
        ))
    ax.text(x0, y_frac + h_bar + 0.04, "0", fontsize=7.2, ha="center")
    ax.text(x0 + w_total / 2.0, y_frac + h_bar + 0.04, f"{skala_km / 2:g}", fontsize=7.2, ha="center")
    ax.text(x0 + w_total, y_frac + h_bar + 0.04, f"{skala_km:g} km", fontsize=7.2, ha="center", fontweight="bold")


def _gambar_inset_mini_map(ax_inset, bounds, gdf_roi=None):
    left, right, bottom, top = _normalize_bounds(bounds)
    cx, cy = 0.5 * (left + right), 0.5 * (bottom + top)
    span_lon = max(0.8, (right - left) * 8.0)
    span_lat = max(0.6, (top - bottom) * 8.0)
    ext_inset = [cx - span_lon / 2, cx + span_lon / 2, cy - span_lat / 2, cy + span_lat / 2]

    ax_inset.set_facecolor("#EAF2F8")
    if gdf_roi is not None and not getattr(gdf_roi, "empty", True):
        gdf_roi.boundary.plot(ax=ax_inset, edgecolor="#1B4F72", linewidth=0.8)
    ax_inset.add_patch(Rectangle(
        (left, bottom), right - left, top - bottom,
        fill=False, edgecolor="#C0392B", linewidth=1.8, zorder=10
    ))
    ax_inset.set_xlim(ext_inset[0], ext_inset[1])
    ax_inset.set_ylim(ext_inset[2], ext_inset[3])
    xticks = np.linspace(ext_inset[0], ext_inset[1], 3)
    yticks = np.linspace(ext_inset[2], ext_inset[3], 3)
    ax_inset.set_xticks(xticks)
    ax_inset.set_yticks(yticks)
    ax_inset.set_xticklabels([format_dms(x, is_lat=False) for x in xticks], fontsize=6.0)
    ax_inset.set_yticklabels([format_dms(y, is_lat=True) for y in yticks], fontsize=6.0, rotation=90, va="center")
    ax_inset.tick_params(top=True, bottom=True, left=True, right=True, labeltop=True, labelbottom=True, labelleft=True, labelright=True, labelsize=6.0)
    ax_inset.set_title("Mini Map / Lokasi AOI", fontsize=7.5, fontweight="bold", pad=3)


def _susun_layout_atlas(
    fig, bounds, judul_lembar, subjudul_lembar,
    plot_main_fn, legend_handles, gdf_roi=None,
    sumber_peta="GEE / Sentinel-1 & 2 / DEMNAS",
    digambar_oleh="Sistem Kartografi Otomatis"
):
    gs = GridSpec(6, 2, figure=fig, width_ratios=[3.65, 1.32], wspace=0.05, hspace=0.0)
    ax_main = fig.add_subplot(gs[:, 0])
    plot_main_fn(ax_main)
    _format_graticule_main(ax_main, bounds)

    ax_title = fig.add_subplot(gs[0, 1])
    ax_scale = fig.add_subplot(gs[1, 1])
    ax_inset = fig.add_subplot(gs[2:4, 1])
    ax_leg = fig.add_subplot(gs[4, 1])
    ax_foot = fig.add_subplot(gs[5, 1])

    for a in (ax_title, ax_scale, ax_leg, ax_foot):
        a.set_xticks([])
        a.set_yticks([])
        for sp in a.spines.values():
            sp.set_linewidth(1.0)

    ax_title.text(
        0.5, 0.64, "\n".join(textwrap.wrap(judul_lembar.upper(), width=28)),
        ha="center", va="center", fontsize=9.2, fontweight="bold"
    )
    ax_title.text(
        0.5, 0.22, "\n".join(textwrap.wrap(subjudul_lembar, width=36)),
        ha="center", va="center", fontsize=7.0, color="#333333"
    )

    ax_scale.annotate(
        "N", xy=(0.5, 0.96), xytext=(0.5, 0.56),
        ha="center", va="bottom", fontsize=9.5, fontweight="bold",
        arrowprops=dict(arrowstyle="-|>", color="black", lw=1.4, mutation_scale=12)
    )
    _gambar_skala_batang_di_ax(ax_scale, bounds, y_frac=0.14)

    _gambar_inset_mini_map(ax_inset, bounds, gdf_roi=gdf_roi)

    ax_leg.legend(handles=legend_handles, title="Keterangan", loc="center", frameon=False, fontsize=7.1, title_fontsize=7.8)

    ax_foot.text(0.04, 0.68, f"SUMBER: {sumber_peta}", fontsize=6.4, va="center")
    ax_foot.text(0.04, 0.28, f"Digambar Oleh: {digambar_oleh}", fontsize=7.4, fontweight="bold", va="center")


def _plot_lineaments_clip(ax, lineaments, color="#1f2421", label_first=None, zorder=12):
    for idx, seg in enumerate(lineaments or []):
        ax.plot(
            seg["lon"], seg["lat"],
            color=color, linestyle=(0, (4, 2)), linewidth=1.35, alpha=0.88,
            clip_on=True,
            label=(label_first if idx == 0 else None),
            zorder=zorder,
        )


def _plot_roi_dan_target(ax, gdf_roi=None, df_float=None, df_outcrop=None, df_recon=None, df_trap=None, tampilkan_target=True, mode_bintang=True):
    if gdf_roi is not None and not getattr(gdf_roi, "empty", True):
        gdf_roi.boundary.plot(ax=ax, edgecolor="black", linewidth=1.3, zorder=8)
    if not tampilkan_target:
        return

    has_float = df_float is not None and not getattr(df_float, "empty", True)
    if mode_bintang:
        src = df_outcrop if (has_float and df_outcrop is not None and not getattr(df_outcrop, "empty", True)) else df_recon
        if src is not None and not getattr(src, "empty", True):
            lon_col = "lon_target" if "lon_target" in src.columns else "lon"
            lat_col = "lat_target" if "lat_target" in src.columns else "lat"
            ax.scatter(src[lon_col], src[lat_col], marker="*", s=140, color="black", edgecolor="white", linewidth=0.45, zorder=14)
        return

    if has_float and df_outcrop is not None and not getattr(df_outcrop, "empty", True):
        ax.scatter(df_outcrop["lon_target"], df_outcrop["lat_target"], c="#ff1744", edgecolor="white", marker="^", s=85, zorder=14)
    elif df_recon is not None and not getattr(df_recon, "empty", True):
        ax.scatter(df_recon["lon"], df_recon["lat"], c="#ff1744", edgecolor="white", marker="^", s=85, zorder=14)


def render_peta_pilihan(
    pilihan_peta, nama_proyek, bounds, rasters,
    df_float=None, df_outcrop=None, df_recon=None, df_trap=None,
    jaringan_alur_dem=None, jaringan_osm=None, jalur_lacak=None,
    gdf_roi=None, tampilkan_target=True, format_file="png", dpi=300,
    teks_wilayah=None, mode_layout="atlas"
):
    left, right, bottom, top = _normalize_bounds(bounds)
    extent = [left, right, bottom, top]
    mpi_raw = _as_float_2d(rasters.get("mpi"))
    dem_raw = _as_float_2d(rasters.get("dem"), shape_fallback=mpi_raw.shape)
    struct_raw = (
        _as_float_2d(rasters.get("struct"), shape_fallback=mpi_raw.shape)
        if rasters.get("struct") is not None else None
    )
    lineaments = _ekstrak_lineaments_aman(dem_raw, bounds, struct_arr=struct_raw)

    info_mpi = hitung_ambang_zonasi_mpi(mpi_raw)
    t_low, t_mod, t_high = info_mpi["t_low"], info_mpi["t_mod"], info_mpi["t_high"]
    vmin_k = max(0.0, float(info_mpi.get("mpi_min", 0.0)))
    vmax_k = max(vmin_k + 1e-3, float(info_mpi.get("mpi_max", 1.0)))

    kode = pilihan_peta.split()[0].rstrip(".")
    subjudul = teks_wilayah or f"Blok {nama_proyek} — Sistem Kartografi Standar"

    fig = plt.figure(figsize=(13.6, 8.6), dpi=dpi)
    fig.patch.set_facecolor("white")

    if kode in ("1a", "1"):
        kelas_mpi = np.full_like(mpi_raw, np.nan)
        valid_m = np.isfinite(mpi_raw)
        kelas_mpi[valid_m & (mpi_raw < t_low)] = 0
        kelas_mpi[valid_m & (mpi_raw >= t_low) & (mpi_raw < t_mod)] = 1
        kelas_mpi[valid_m & (mpi_raw >= t_mod) & (mpi_raw < t_high)] = 2
        kelas_mpi[valid_m & (mpi_raw >= t_high)] = 3
        m_kelas, cm_4 = _siapkan_raster_transparan(kelas_mpi, ListedColormap(["#3b78b8", "#8ec657", "#f4e842", "#d73027"]))

        def _plot_1a(ax):
            ax.imshow(m_kelas, extent=extent, cmap=cm_4, vmin=0, vmax=3, aspect="auto")
            _plot_roi_dan_target(ax, gdf_roi, df_float, df_outcrop, df_recon, df_trap, tampilkan_target, mode_bintang=True)

        handles_1a = [
            Line2D([0], [0], marker="*", color="w", label="Gold Mineralisation", markerfacecolor="black", markersize=11),
            Patch(facecolor="#3b78b8", label=f"Very Low (< {fmt_id(t_low, 3)})"),
            Patch(facecolor="#8ec657", label=f"Low ({fmt_id(t_low, 3)}–{fmt_id(t_mod, 3)})"),
            Patch(facecolor="#f4e842", label=f"High ({fmt_id(t_mod, 3)}–{fmt_id(t_high, 3)})"),
            Patch(facecolor="#d73027", label=f"Very High (≥ {fmt_id(t_high, 3)})"),
        ]
        _susun_layout_atlas(
            fig, bounds, f"Lembar (a) Potensi Emas 4 Kelas — {nama_proyek}", subjudul,
            _plot_1a, handles_1a, gdf_roi=gdf_roi
        )

    elif kode == "1b":
        cmap_kontinu = LinearSegmentedColormap.from_list("gold_pot", ["#2c7bb6", "#7fbc41", "#ffffbf", "#fdae61", "#d7191c"])
        m_kontinu, cm_k = _siapkan_raster_transparan(mpi_raw, cmap_kontinu)

        def _plot_1b(ax):
            ax.imshow(m_kontinu, extent=extent, cmap=cm_k, vmin=vmin_k, vmax=vmax_k, aspect="auto")
            _plot_lineaments_clip(ax, lineaments, color="#1f2421", label_first="Lineaments / Struktur", zorder=12)
            _plot_roi_dan_target(ax, gdf_roi, df_float, df_outcrop, df_recon, df_trap, tampilkan_target, mode_bintang=True)

        handles_1b = [
            Line2D([0], [0], marker="*", color="w", label="Gold Mineralisation", markerfacecolor="black", markersize=11),
            Line2D([0], [0], color="#1f2421", lw=1.4, linestyle=(0, (4, 2)), label="Lineaments / Struktur"),
            Patch(facecolor="#d7191c", label=f"High ({fmt_id(vmax_k, 3)})"),
            Patch(facecolor="#2c7bb6", label=f"Low ({fmt_id(vmin_k, 3)})"),
        ]
        _susun_layout_atlas(
            fig, bounds, f"Lembar (b) Potensi Emas + Lineaments — {nama_proyek}", subjudul,
            _plot_1b, handles_1b, gdf_roi=gdf_roi
        )

    else:
        key_map = {"2": "mpi", "3": "geo", "4": "struct", "5": "struct", "6": "history", "7": "iron", "8": "clay", "9": "silica", "10": "soil", "11": "spi", "12": "dem"}
        cmap_map = {"2": "turbo", "3": "Set2", "4": "inferno", "5": "inferno", "6": "viridis", "7": "YlOrRd", "8": "YlOrBr", "9": "plasma", "10": "YlOrBr", "11": "Blues", "12": "terrain"}
        arr_l = _as_float_2d(rasters.get(key_map.get(kode, "mpi"), mpi_raw), shape_fallback=mpi_raw.shape)
        m_l, cm_l = _siapkan_raster_transparan(arr_l, cmap_map.get(kode, "turbo"))

        def _plot_lain(ax):
            ax.imshow(m_l, extent=extent, cmap=cm_l, aspect="auto")
            if kode in ("2", "3", "5"):
                _plot_lineaments_clip(ax, lineaments, color="#111111", zorder=12)
            _plot_roi_dan_target(ax, gdf_roi, df_float, df_outcrop, df_recon, df_trap, tampilkan_target, mode_bintang=False)

        handles_lain = [
            Patch(facecolor="#d73027", label="Anomali Tinggi / Prioritas"),
            Patch(facecolor="#3b78b8", label="Nilai Rendah / Dasar"),
            Line2D([0], [0], color="#111111", lw=1.3, linestyle=(0, (4, 2)), label="Lineaments / Struktur"),
        ]
        _susun_layout_atlas(
            fig, bounds, f"{pilihan_peta} — {nama_proyek}", subjudul,
            _plot_lain, handles_lain, gdf_roi=gdf_roi
        )

    buf = io.BytesIO()
    fig.savefig(buf, format=format_file, dpi=dpi, bbox_inches="tight")
    plt.close(fig)
    buf.seek(0)
    return buf.getvalue()


def ekspor_semua_peta_zip(
    nama_proyek, bounds, rasters,
    df_float=None, df_outcrop=None, df_recon=None, df_trap=None,
    jaringan_alur_dem=None, jaringan_osm=None, jalur_lacak=None,
    gdf_roi=None, tampilkan_target=True, dpi=300, teks_wilayah=None
):
    zip_buf = io.BytesIO()
    prefix_proyek = nama_proyek.replace(" ", "_")
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for item_peta in DAFTAR_PILIHAN_PETA:
            png_bytes = render_peta_pilihan(
                item_peta, nama_proyek, bounds, rasters,
                df_float=df_float, df_outcrop=df_outcrop, df_recon=df_recon, df_trap=df_trap,
                jaringan_alur_dem=jaringan_alur_dem, jaringan_osm=jaringan_osm, jalur_lacak=jalur_lacak,
                gdf_roi=gdf_roi, tampilkan_target=tampilkan_target, format_file="png", dpi=dpi,
                teks_wilayah=teks_wilayah, mode_layout="atlas",
            )
            slug = item_peta.split(".")[0].strip().replace(" ", "_")
            zf.writestr(f"{prefix_proyek}_{slug}.png", png_bytes)
    zip_buf.seek(0)
    return zip_buf.getvalue()
