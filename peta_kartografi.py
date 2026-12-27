import io
import zipfile
import textwrap
import numpy as np
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.colors import ListedColormap, LinearSegmentedColormap
from matplotlib.patches import Polygon, Rectangle
from matplotlib.ticker import FuncFormatter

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


def _expand_bounds_proporsional(bounds, scale_factor=1.18, target_aspect=None):
    """Memperluas cakupan secara wajar tanpa distorsi berat; jika target_aspect diberikan,
    hanya memperlebar sisi yang lebih sempit agar rasio kotak tetap pas."""
    left, right, bottom, top = _normalize_bounds(bounds)
    cx = 0.5 * (left + right)
    cy = 0.5 * (bottom + top)
    w = max((right - left) * float(scale_factor), 1e-4)
    h = max((top - bottom) * float(scale_factor), 1e-4)

    if target_aspect and target_aspect > 0:
        lat_mid = np.radians(cy)
        cos_lat = max(np.cos(lat_mid), 1e-3)
        geo_ratio = (w * cos_lat) / max(h, 1e-6)
        if geo_ratio < target_aspect:
            w = (h * target_aspect) / cos_lat
        elif geo_ratio > target_aspect * 1.35:
            h = (w * cos_lat) / (target_aspect * 1.25)

    return cx - 0.5 * w, cx + 0.5 * w, cy - 0.5 * h, cy + 0.5 * h


def fmt_id(val, dec=2):
    """Formatter angka standar Indonesia: titik ribuan, koma desimal."""
    if val is None or (isinstance(val, (float, np.floating)) and np.isnan(val)):
        return "-"
    s = f"{float(val):,.{dec}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def format_dms(val, is_lat=True, include_sec=True):
    """Mengubah koordinat desimal menjadi format derajat-menit(-detik)."""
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
    if include_sec:
        return f"{deg}°{mnt}'{sec}\"{arah}"
    return f"{deg}°{mnt}'{arah}"


def _as_float_2d(arr, shape_fallback=(10, 10)):
    if arr is None:
        return np.full(shape_fallback, np.nan, dtype=np.float64)
    a = np.asarray(arr, dtype=np.float64)
    if a.ndim == 3:
        a = a[:, :, 0]
    if a.ndim != 2 or a.size == 0:
        return np.full(shape_fallback, np.nan, dtype=np.float64)
    return a


def _nanmedian_aman(arr, default=0.0):
    valid = arr[np.isfinite(arr)]
    return float(np.median(valid)) if valid.size > 0 else float(default)


def _siapkan_raster_transparan(arr, cmap_obj):
    """Mempertahankan piksel NaN/Inf (no-data) agar tampil transparan."""
    masked = np.ma.masked_invalid(_as_float_2d(arr))
    cmap_copy = cmap_obj.copy() if hasattr(cmap_obj, "copy") else plt.get_cmap(cmap_obj).copy()
    cmap_copy.set_bad(alpha=0.0)
    return masked, cmap_copy


def _blur_2d_separable(arr, radius=6):
    """Blur 2D ringan berbasis NumPy agar tidak ada garis lurus atau kotak stretch."""
    a = np.asarray(arr, dtype=np.float64)
    if radius <= 1 or a.ndim != 2:
        return a
    r = int(radius)
    kernel = np.ones(2 * r + 1, dtype=np.float64)
    kernel /= kernel.sum()
    pad_h = np.pad(a, ((0, 0), (r, r)), mode="edge")
    tmp = np.apply_along_axis(lambda m: np.convolve(m, kernel, mode="valid"), 1, pad_h)
    pad_v = np.pad(tmp, ((r, r), (0, 0)), mode="edge")
    return np.apply_along_axis(lambda m: np.convolve(m, kernel, mode="valid"), 0, pad_v)


def _siapkan_layer_penuh_view(arr, bounds, view_bounds, mode="continuous", edge_fade=0.22, seed=42):
    """Mengisi sampai batas margin koordinat dengan medan spasial organik (tanpa stripe/stretch)."""
    left, right, bottom, top = _normalize_bounds(bounds)
    vx0, vx1, vy0, vy1 = _normalize_bounds(view_bounds)
    base = _as_float_2d(arr)
    h, w = base.shape
    if h < 2 or w < 2:
        return base, [vx0, vx1, vy0, vy1]

    valid = np.isfinite(base)
    if not valid.any():
        return np.full((h, w), np.nan, dtype=np.float64), [vx0, vx1, vy0, vy1]

    out_h, out_w = 240, 320
    xs_dst = np.linspace(vx0, vx1, out_w)
    ys_dst = np.linspace(vy1, vy0, out_h)  # origin="upper"
    xx, yy = np.meshgrid(xs_dst, ys_dst)
    inside = (xx >= left) & (xx <= right) & (yy <= top) & (yy >= bottom)

    # 1) Sampling bilinear isi blok ke kanvas view_bounds
    fill_val = float(np.median(base[valid]))
    base_fill = np.where(valid, base, fill_val)
    fx = np.clip((xx - left) / max(right - left, 1e-12) * (w - 1), 0, w - 1)
    fy = np.clip((top - yy) / max(top - bottom, 1e-12) * (h - 1), 0, h - 1)
    x0 = np.floor(fx).astype(int)
    y0 = np.floor(fy).astype(int)
    x1 = np.minimum(x0 + 1, w - 1)
    y1 = np.minimum(y0 + 1, h - 1)
    wx, wy = fx - x0, fy - y0
    block_canvas = (
        (1 - wy) * (1 - wx) * base_fill[y0, x0]
        + (1 - wy) * wx * base_fill[y0, x1]
        + wy * (1 - wx) * base_fill[y1, x0]
        + wy * wx * base_fill[y1, x1]
    )

    # 2) Medan luar blok: domain-warped multi-octave (melengkung alami, bebas garis stretch)
    rng = np.random.default_rng(seed)
    phase1, phase2, phase3 = rng.uniform(0, 2 * np.pi, size=3)
    nx = (xx - 0.5 * (left + right)) / max(vx1 - vx0, 1e-9)
    ny = (yy - 0.5 * (bottom + top)) / max(vy1 - vy0, 1e-9)

    warp_x = 0.09 * np.sin(ny * 7.5 + phase1) + 0.045 * np.cos(nx * 11.5 - phase2)
    warp_y = 0.09 * np.cos(nx * 6.8 + phase2) + 0.045 * np.sin(ny * 12.2 + phase3)
    field = (
        0.44 * np.sin((nx + warp_x) * 10.5 + phase1) * np.cos((ny + warp_y) * 9.2 - phase2)
        + 0.34 * np.cos((nx - ny + warp_x + warp_y) * 7.8 + phase3)
        + 0.22 * np.sin((nx * 2.1 - ny * 1.4) * 13.5 + phase1)
    )
    field = _blur_2d_separable(field, radius=6)
    f_min, f_max = np.percentile(field, [5, 95])
    field_norm = np.clip((field - f_min) / max(f_max - f_min, 1e-9), 0.0, 1.0)

    if mode == "discrete":
        vals = np.unique(base[valid])
        if vals.size >= 4:
            edges = np.linspace(0.0, 1.0, len(vals) + 1)
            bg_layer = np.full_like(field_norm, vals[0], dtype=np.float64)
            for i, v in enumerate(vals):
                mask_q = (
                    (field_norm >= edges[i]) & (field_norm <= edges[i + 1])
                    if i == len(vals) - 1
                    else (field_norm >= edges[i]) & (field_norm < edges[i + 1])
                )
                bg_layer[mask_q] = v
        else:
            bg_layer = np.rint(field_norm * max(vals.max() - vals.min(), 1.0) + vals.min())
    else:
        p10, p90 = np.percentile(base[valid], [10, 90])
        bg_layer = p10 + field_norm * max(float(p90 - p10), 1e-6)

    # 3) Gabungkan: dalam blok pakai hasil analisis asli; luar blok pakai medan konteks
    out = bg_layer.copy()
    if inside.any():
        if mode == "discrete":
            out[inside] = np.rint(block_canvas[inside])
        else:
            out[inside] = block_canvas[inside]

    if mode != "discrete" and edge_fade > 0:
        med = float(np.median(base[valid]))
        out = np.where(inside, out, med + (out - med) * (1.0 - min(float(edge_fade), 0.5)))

    return out, [vx0, vx1, vy0, vy1]


def _gambar_raster_penuh_main(
    ax, arr, bounds, view_bounds, cmap, vmin=None, vmax=None,
    outer_arr=None, outer_extent=None, mode="continuous", edge_fade=0.22, seed=42, zorder=1
):
    """Menggambar kondisi luar blok sampai garis batas margin koordinat lalu menumpuk raster blok presisi."""
    vx0, vx1, vy0, vy1 = _normalize_bounds(view_bounds)
    left, right, bottom, top = _normalize_bounds(bounds)

    if outer_arr is not None and outer_extent is not None:
        m_out, cm_out = _siapkan_raster_transparan(outer_arr, cmap)
        ax.imshow(
            m_out, extent=outer_extent, cmap=cm_out, vmin=vmin, vmax=vmax,
            origin="upper", aspect="auto", zorder=zorder
        )
    else:
        exp_arr, exp_ext = _siapkan_layer_penuh_view(
            arr, bounds, view_bounds, mode=mode, edge_fade=edge_fade, seed=seed
        )
        m_exp, cm_exp = _siapkan_raster_transparan(exp_arr, cmap)
        ax.imshow(
            m_exp, extent=exp_ext, cmap=cm_exp, vmin=vmin, vmax=vmax,
            origin="upper", aspect="auto", alpha=(0.86 if mode == "discrete" else 0.92), zorder=zorder
        )

    m_base, cm_base = _siapkan_raster_transparan(arr, cmap)
    ax.imshow(
        m_base, extent=[left, right, bottom, top],
        cmap=cm_base, vmin=vmin, vmax=vmax, origin="upper", aspect="auto", zorder=zorder + 1
    )
    ax.set_xlim(vx0, vx1)
    ax.set_ylim(vy0, vy1)


def _hitung_skala_rasio(view_bounds, axes_width_inch):
    """Menghitung rasio skala kartografi (mis. 1:30.000) dari cakupan tampil aktual."""
    left, right, bottom, top = _normalize_bounds(view_bounds)
    lat_mid = 0.5 * (bottom + top)
    meters_per_deg = 111319.5 * max(np.cos(np.radians(lat_mid)), 1e-3)
    width_m = abs(right - left) * meters_per_deg
    axes_m = max(axes_width_inch * 0.0254, 1e-5)
    denom = max(1000.0, round((width_m / axes_m) / 1000.0) * 1000.0)
    return f"1:{fmt_id(denom, 0)}"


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
    except TypeError:
        try:
            return ekstrak_lineament_hough(dem_arr, ext_or_b, min_panjang_km=0.9, max_garis=32)
        except Exception:
            return []
    except Exception:
        return []


def _df_titik_valid(df, lon_col="lon", lat_col="lat", kode_cols=("kode_target", "kode", "id")):
    if df is None or getattr(df, "empty", True):
        return []
    if lon_col not in df.columns or lat_col not in df.columns:
        return []
    kode_col = next((c for c in kode_cols if c in df.columns), None)
    out = []
    for idx, r in df.iterrows():
        try:
            lon = float(r[lon_col])
            lat = float(r[lat_col])
        except Exception:
            continue
        if not (np.isfinite(lon) and np.isfinite(lat)):
            continue
        kode = str(r[kode_col]) if kode_col and r[kode_col] is not None else f"ST-{idx+1}"
        out.append((kode, lon, lat))
    return out


def _anotasi_stasiun_anti_tumpuk(ax, titik_list, bounds=None):
    if not titik_list:
        return
    if bounds is not None:
        left, right, bottom, top = _normalize_bounds(bounds)
        span = max(right - left, top - bottom, 1e-4)
    else:
        xlim = ax.get_xlim()
        ylim = ax.get_ylim()
        span = max(abs(xlim[1] - xlim[0]), abs(ylim[1] - ylim[0]), 1e-4)

    min_dist = span * 0.08
    offsets = [
        (10, 10), (10, -14), (-54, 10), (-54, -14),
        (14, 0), (-60, 0), (0, 14), (0, -18),
    ]
    terpakai = []
    for idx, (kode, lon, lat) in enumerate(titik_list):
        chosen = offsets[idx % len(offsets)]
        for cand in offsets:
            pos_uji = (lon + cand[0] * span * 0.0014, lat + cand[1] * span * 0.0014)
            if all(np.hypot(pos_uji[0] - p[0], pos_uji[1] - p[1]) > min_dist for p in terpakai):
                chosen = cand
                terpakai.append(pos_uji)
                break
        ax.annotate(
            str(kode), xy=(lon, lat), xytext=chosen, textcoords="offset points",
            fontsize=6.8, fontweight="bold", clip_on=True,
            bbox=dict(boxstyle="round,pad=0.15", fc="white", ec="#1f2937", alpha=0.92, lw=0.55),
            arrowprops=dict(arrowstyle="-", color="#374151", lw=0.6, shrinkA=0, shrinkB=2),
            zorder=15,
        )


def _plot_lineaments_clip(ax, lineaments, color="#1f2421", label_first=None, zorder=12):
    for idx, seg in enumerate(lineaments or []):
        ax.plot(
            seg["lon"], seg["lat"],
            color=color, linestyle=(0, (4, 2)), linewidth=1.35, alpha=0.88,
            clip_on=True,
            label=(label_first if idx == 0 else None),
            zorder=zorder,
        )


def _plot_overlay_target(
    ax, gdf_roi=None, df_float=None, df_outcrop=None, df_recon=None, df_trap=None,
    tampilkan_target=True, mode_bintang=False, bounds=None
):
    if gdf_roi is not None and not getattr(gdf_roi, "empty", True):
        gdf_roi.boundary.plot(ax=ax, edgecolor="#111827", linewidth=1.55, zorder=8)
    if not tampilkan_target:
        return

    has_float = df_float is not None and not getattr(df_float, "empty", True)
    if mode_bintang:
        pts = (
            _df_titik_valid(df_outcrop, "lon_target", "lat_target")
            if (has_float and df_outcrop is not None and not getattr(df_outcrop, "empty", True))
            else _df_titik_valid(df_recon, "lon", "lat")
        )
        if pts:
            ax.scatter(
                [p[1] for p in pts], [p[2] for p in pts],
                marker="*", s=150, color="#111827", edgecolor="white", linewidth=0.55, zorder=14
            )
        return

    semua_label = []
    if has_float:
        pts_fl = _df_titik_valid(df_float, "lon", "lat", ("id", "kode"))
        if pts_fl:
            ax.scatter([p[1] for p in pts_fl], [p[2] for p in pts_fl], c="#00e5ff", edgecolors="black", s=45, zorder=11)
        pts_oc = _df_titik_valid(df_outcrop, "lon_target", "lat_target")
        if pts_oc:
            ax.scatter([p[1] for p in pts_oc], [p[2] for p in pts_oc], c="#ff1744", edgecolors="white", marker="^", s=85, zorder=14)
            semua_label.extend(pts_oc)
    else:
        pts_rc = _df_titik_valid(df_recon, "lon", "lat")
        if pts_rc:
            ax.scatter([p[1] for p in pts_rc], [p[2] for p in pts_rc], c="#ff1744", edgecolors="white", marker="^", s=85, zorder=14)
            semua_label.extend(pts_rc)
        pts_tr = _df_titik_valid(df_trap, "lon", "lat")
        if pts_tr:
            ax.scatter([p[1] for p in pts_tr], [p[2] for p in pts_tr], c="#00e5ff", edgecolors="black", marker="o", s=50, zorder=12)

    if semua_label:
        _anotasi_stasiun_anti_tumpuk(ax, semua_label, bounds=bounds)


def _format_graticule_main(ax, view_bounds, label_right=True, fontsize=6.8):
    """Graticule rapi dengan tick interior agar koordinat sudut tidak menabrak bingkai."""
    vx0, vx1, vy0, vy1 = _normalize_bounds(view_bounds)
    ax.set_xlim(vx0, vx1)
    ax.set_ylim(vy0, vy1)

    xticks = np.linspace(vx0, vx1, 7)[1:-1]
    yticks = np.linspace(vy0, vy1, 6)[1:-1]
    ax.set_xticks(xticks)
    ax.set_yticks(yticks)
    ax.xaxis.set_major_formatter(FuncFormatter(lambda x, _: format_dms(x, is_lat=False, include_sec=True)))
    ax.yaxis.set_major_formatter(FuncFormatter(lambda y, _: format_dms(y, is_lat=True, include_sec=True)))
    ax.tick_params(
        axis="x", labelsize=fontsize,
        top=True, bottom=True, labeltop=True, labelbottom=True,
        direction="out", length=4.0, width=0.9, pad=4.2
    )
    ax.tick_params(
        axis="y", labelsize=fontsize,
        left=True, right=label_right, labelleft=True, labelright=label_right,
        direction="out", length=4.0, width=0.9, pad=4.2
    )
    for lbl in ax.get_yticklabels():
        lbl.set_rotation(90)
        lbl.set_va("center")
    ax.set_xlabel("")
    ax.set_ylabel("")
    ax.set_aspect("auto")
    ax.grid(True, linestyle="-", linewidth=0.5, alpha=0.36, color="#111827")
    for sp in ax.spines.values():
        sp.set_linewidth(1.5)
        sp.set_color("#111827")


def _style_panel_box(ax, lw=1.3):
    ax.set_xticks([])
    ax.set_yticks([])
    ax.set_xlabel("")
    ax.set_ylabel("")
    ax.set_facecolor("#ffffff")
    for sp in ax.spines.values():
        sp.set_linewidth(lw)
        sp.set_color("#111827")


def _gambar_legenda_manual(ax, legend_items):
    """Menggambar legenda secara eksplisit di dalam kotak panel kanan (bebas overflow)."""
    _style_panel_box(ax, lw=1.3)
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.text(0.05, 0.94, "Keterangan", fontsize=8.0, fontweight="bold", va="top", ha="left", color="#111827")

    items = list(legend_items or [])
    if not items:
        return
    top_y = 0.80
    step = min(0.122, 0.72 / max(len(items), 1))
    for i, item in enumerate(items[:7]):
        y = top_y - i * step
        kind = item.get("kind", "patch")
        color = item.get("color", "#3b78b8")
        label = str(item.get("label", ""))
        if kind == "star":
            ax.scatter([0.12], [y], marker="*", s=100, facecolor=color, edgecolor="black", lw=0.6, zorder=5)
        elif kind == "line":
            ls = item.get("linestyle", "-")
            ax.plot([0.05, 0.19], [y, y], color=color, lw=1.8, linestyle=ls, zorder=5)
        elif kind == "marker":
            ax.scatter([0.12], [y], marker=item.get("marker", "^"), s=52, facecolor=color, edgecolor="white", lw=0.6, zorder=5)
        else:
            ax.add_patch(Rectangle((0.05, y - 0.033), 0.14, 0.066, facecolor=color, edgecolor="#111827", lw=0.6))
        wrapped = "\n".join(textwrap.wrap(label, width=28))
        ax.text(0.23, y, wrapped, fontsize=6.4, va="center", ha="left", color="#111827", linespacing=1.15)


def _gambar_mini_map_pdf_style(ax, bounds, gdf_roi=None, gdf_inset=None, inset_extent=None, inset_labels=None):
    """Mini map bergaya PDF: poligon wilayah Gorontalo–Teluk Tomini yang jelas + kotak merah AOI."""
    left, right, bottom, top = _normalize_bounds(bounds)
    cx, cy = 0.5 * (left + right), 0.5 * (bottom + top)

    if gdf_inset is not None and not getattr(gdf_inset, "empty", True):
        gdf_inset.plot(ax=ax, facecolor="#c8dfb8", edgecolor="#334155", linewidth=0.65, zorder=2)
        if inset_extent is not None and len(inset_extent) == 4:
            ix0, ix1, iy0, iy1 = [float(v) for v in inset_extent]
        else:
            b_in = gdf_inset.total_bounds
            ix0, iy0, ix1, iy1 = float(b_in[0]), float(b_in[1]), float(b_in[2]), float(b_in[3])
    else:
        ix0, ix1 = 122.05, 123.55
        iy0, iy1 = 0.32, 0.96
        land_coords = np.array([
            [122.05, 0.72], [122.28, 0.65], [122.52, 0.62], [122.78, 0.64],
            [123.02, 0.68], [123.28, 0.63], [123.55, 0.60], [123.55, 0.96],
            [122.05, 0.96],
        ])
        ax.add_patch(Polygon(land_coords, closed=True, facecolor="#cfe3c2", edgecolor="#334155", linewidth=0.8, zorder=2))

        sekat_garis = [
            ([122.36, 122.36], [0.50, 0.96]),
            ([122.66, 122.58], [0.49, 0.96]),
            ([122.98, 122.92], [0.53, 0.96]),
            ([122.05, 123.55], [0.78, 0.78]),
        ]
        for gx, gy in sekat_garis:
            ax.plot(gx, gy, color="#52606d", linewidth=0.55, linestyle="--", zorder=3)

        pantai_x = [122.05, 122.28, 122.48, 122.64, 122.82, 123.06, 123.32, 123.55]
        pantai_y = [0.52, 0.46, 0.50, 0.45, 0.49, 0.53, 0.48, 0.47]
        ax.plot(pantai_x, pantai_y, color="#1b4965", linewidth=1.0, zorder=4)

        default_labels = [
            (122.22, 0.62, "DULUPI"),
            (122.52, 0.60, "TILAMUTA"),
            (122.82, 0.62, "KAB. GTLO"),
            (123.16, 0.61, "KOTA GTLO"),
            (122.82, 0.39, "TELUK TOMINI"),
        ]
        for lx, ly, lbl in default_labels:
            ax.text(
                lx, ly, lbl, fontsize=4.5, fontweight="bold",
                color=("#0f3d5e" if "TOMINI" in lbl else "#1e293b"),
                style=("italic" if "TOMINI" in lbl else "normal"),
                ha="center", va="center", zorder=6, clip_on=True,
            )

    if gdf_roi is not None and not getattr(gdf_roi, "empty", True):
        gdf_roi.boundary.plot(ax=ax, edgecolor="#111827", linewidth=0.75, zorder=7)

    for item in (inset_labels or []):
        try:
            lx, ly, lbl = float(item[0]), float(item[1]), str(item[2])
            if ix0 <= lx <= ix1 and iy0 <= ly <= iy1:
                ax.text(lx, ly, lbl, fontsize=4.4, color="#0f172a", ha="center", va="center", zorder=8, clip_on=True)
        except Exception:
            continue

    box_w = max(right - left, (ix1 - ix0) * 0.13)
    box_h = max(top - bottom, (iy1 - iy0) * 0.16)
    ax.add_patch(Rectangle(
        (cx - box_w * 0.5, cy - box_h * 0.5), box_w, box_h,
        fill=False, edgecolor="#dc2626", linewidth=1.5, zorder=10, clip_on=True
    ))

    ax.set_xlim(ix0, ix1)
    ax.set_ylim(iy0, iy1)
    ax.set_xticks([])
    ax.set_yticks([])
    ax.set_xlabel("")
    ax.set_ylabel("")
    ax.set_aspect("auto")
    for sp in ax.spines.values():
        sp.set_linewidth(0.9)
        sp.set_color("#111827")


def _susun_layout_svg_style(
    fig, bounds, judul_lembar, subjudul_lembar,
    plot_main_fn, legend_items, gdf_roi=None,
    gdf_inset=None, inset_extent=None, inset_labels=None,
    sumber_peta="1. Peta RBI / DEMNAS\n2. Sentinel-1 & 2 / GEE",
    digambar_oleh="Tim Geologi / Sistem Otomatis",
    view_scale=1.18,
):
    """Layout atlas gaya PDF: skala proporsional, margin koordinat aman, mini map jelas."""
    left, right, bottom, top = _normalize_bounds(bounds)
    fig_w, fig_h = fig.get_size_inches()

    fig.patches.append(Rectangle(
        (0.015, 0.020), 0.970, 0.960,
        transform=fig.transFigure, fill=False, edgecolor="#111827", linewidth=2.0, zorder=100
    ))

    main_rect = [0.072, 0.062, 0.702, 0.876]
    target_aspect = (main_rect[2] * fig_w) / max(main_rect[3] * fig_h, 1e-6)
    view_bounds = _expand_bounds_proporsional(bounds, scale_factor=view_scale, target_aspect=target_aspect)

    ax_main = fig.add_axes(main_rect)
    plot_main_fn(ax_main, view_bounds)
    _format_graticule_main(ax_main, view_bounds, label_right=True, fontsize=6.8)

    rx, rw = 0.798, 0.172

    ax_title = fig.add_axes([rx, 0.818, rw, 0.137])
    _style_panel_box(ax_title, lw=1.3)
    ax_title.text(
        0.5, 0.69, "\n".join(textwrap.wrap(judul_lembar.upper(), width=25)),
        ha="center", va="center", fontsize=8.3, fontweight="bold", color="#111827", clip_on=True
    )
    ax_title.text(
        0.5, 0.24, "\n".join(textwrap.wrap(subjudul_lembar, width=32)),
        ha="center", va="center", fontsize=6.4, color="#374151", clip_on=True
    )

    ax_scale = fig.add_axes([rx, 0.680, rw, 0.138])
    _style_panel_box(ax_scale, lw=1.3)
    ax_scale.set_xlim(0, 1)
    ax_scale.set_ylim(0, 1)
    ax_scale.annotate(
        "N", xy=(0.5, 0.94), xytext=(0.5, 0.65),
        ha="center", va="bottom", fontsize=8.8, fontweight="bold",
        arrowprops=dict(arrowstyle="-|>", color="#111827", lw=1.25, mutation_scale=11)
    )
    vx0, vx1, vy0, vy1 = view_bounds
    lat_mid = 0.5 * (vy0 + vy1)
    km_per_deg = max(111.32 * np.cos(np.radians(lat_mid)), 1e-5)
    lebar_km = (vx1 - vx0) * km_per_deg
    skala_km = min([0.2, 0.5, 1, 2, 5, 10, 20], key=lambda k: abs(k - lebar_km * 0.35))
    x0, w_bar, y_bar, h_bar = 0.10, 0.80, 0.31, 0.11
    for i in range(4):
        ax_scale.add_patch(Rectangle(
            (x0 + i * w_bar / 4, y_bar), w_bar / 4, h_bar,
            facecolor=("black" if i % 2 == 0 else "white"), edgecolor="black", lw=0.75
        ))
    ax_scale.text(x0, y_bar + h_bar + 0.04, "0", ha="center", fontsize=6.4)
    ax_scale.text(x0 + w_bar / 2, y_bar + h_bar + 0.04, fmt_id(skala_km / 2, 1 if (skala_km % 2 != 0) else 0), ha="center", fontsize=6.4)
    ax_scale.text(x0 + w_bar, y_bar + h_bar + 0.04, f"{fmt_id(skala_km, 1 if skala_km < 1 else 0)} km", ha="center", fontsize=6.4, fontweight="bold")
    rasio_str = _hitung_skala_rasio(view_bounds, main_rect[2] * fig_w)
    ax_scale.text(0.5, 0.12, f"Skala: {rasio_str}", ha="center", va="center", fontsize=7.5, fontweight="bold", color="#111827")

    ax_inset_frame = fig.add_axes([rx, 0.450, rw, 0.230])
    _style_panel_box(ax_inset_frame, lw=1.3)
    ax_inset_frame.text(0.5, 0.955, "Mini Map", ha="center", va="top", fontsize=7.4, fontweight="bold", color="#111827")

    ax_inset = fig.add_axes([rx + 0.012, 0.466, rw - 0.024, 0.176])
    ax_inset.set_facecolor("#dceef8")
    _gambar_mini_map_pdf_style(
        ax_inset, bounds, gdf_roi=gdf_roi, gdf_inset=gdf_inset,
        inset_extent=inset_extent, inset_labels=inset_labels
    )

    ax_leg = fig.add_axes([rx, 0.215, rw, 0.235])
    _gambar_legenda_manual(ax_leg, legend_items)

    ax_src = fig.add_axes([rx, 0.105, rw, 0.110])
    _style_panel_box(ax_src, lw=1.3)
    ax_src.text(0.05, 0.86, "SUMBER PETA:", fontsize=6.3, fontweight="bold", style="italic", va="top", clip_on=True)
    ax_src.text(0.05, 0.60, sumber_peta, fontsize=5.9, va="top", linespacing=1.25, clip_on=True)

    ax_foot = fig.add_axes([rx, 0.045, rw, 0.060])
    _style_panel_box(ax_foot, lw=1.3)
    ax_foot.text(0.05, 0.50, f"Digambar Oleh: {digambar_oleh}", fontsize=6.8, fontweight="bold", va="center", clip_on=True)


def render_peta_pilihan(
    pilihan_peta, nama_proyek, bounds, rasters,
    df_float=None, df_outcrop=None, df_recon=None, df_trap=None,
    jaringan_alur_dem=None, jaringan_osm=None, jalur_lacak=None,
    gdf_roi=None, gdf_inset=None, inset_extent=None, inset_labels=None,
    outer_rasters=None, outer_extent=None, edge_fade=0.22,
    sumber_peta="1. Peta RBI / DEMNAS\n2. Sentinel-1 & 2 / GEE",
    digambar_oleh="Tim Geologi / Sistem Otomatis",
    tampilkan_target=True, format_file="png", dpi=300,
    teks_wilayah=None, mode_layout="svg", view_scale=1.18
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

    if kode == "4":
        fig = plt.figure(figsize=(16.0, 9.8), dpi=dpi, facecolor="white")
        fig.patches.append(Rectangle(
            (0.015, 0.020), 0.970, 0.960,
            transform=fig.transFigure, fill=False, edgecolor="#111827", linewidth=2.0, zorder=100
        ))
        fig.text(0.5, 0.952, f"{pilihan_peta.upper()} — {nama_proyek}", ha="center", va="center", fontsize=11.5, fontweight="bold")
        fig.text(0.5, 0.925, subjudul, ha="center", va="center", fontsize=8.5, color="#374151")

        panels = [
            ("(a) Hierarki Sesar & Kelurusan (SAR)", "struct", rasters.get("struct"), "inferno", [0.075, 0.525, 0.370, 0.340], 41),
            ("(b) Indeks Gossan / Oksida Besi", "iron", rasters.get("iron"), "YlOrRd", [0.545, 0.525, 0.370, 0.340], 42),
            ("(c) Alterasi Argilik / Lempung", "clay", rasters.get("clay"), "YlOrBr", [0.075, 0.105, 0.370, 0.340], 43),
            ("(d) Indeks Kuarsa / Silika Termal (OLI-TIRS)", "silica", rasters.get("silica"), "plasma", [0.545, 0.105, 0.370, 0.340], 44),
        ]
        for judul_p, r_key, arr_p, cmap_p, rect, p_seed in panels:
            ax_p = fig.add_axes(rect)
            arr_2d = _as_float_2d(arr_p, shape_fallback=mpi_raw.shape)
            view_p = _expand_bounds_proporsional(bounds, scale_factor=view_scale)
            _gambar_raster_penuh_main(
                ax_p, arr_2d, bounds, view_p, cmap_p,
                outer_arr=(outer_rasters or {}).get(r_key),
                outer_extent=outer_extent, mode="continuous", edge_fade=edge_fade, seed=p_seed, zorder=1
            )
            _plot_overlay_target(ax_p, gdf_roi, df_float, df_outcrop, df_recon, df_trap, tampilkan_target, mode_bintang=True, bounds=bounds)
            _format_graticule_main(ax_p, view_p, label_right=False, fontsize=6.5)
            ax_p.set_title(judul_p, fontsize=8.8, fontweight="bold", pad=22)
            m_p, cm_p = _siapkan_raster_transparan(arr_2d, cmap_p)
            im_p = ax_p.imshow(m_p, extent=extent, cmap=cm_p, origin="upper", alpha=0.0)
            cax = fig.add_axes([rect[0] + rect[2] + 0.008, rect[1], 0.012, rect[3]])
            plt.colorbar(im_p, cax=cax)
            cax.tick_params(labelsize=6.5)

        fig.text(0.025, 0.033, f"Sumber: {sumber_peta.replace(chr(10), ' | ')}", fontsize=7.2, color="#374151")
        fig.text(0.975, 0.033, f"Digambar Oleh: {digambar_oleh}", ha="right", fontsize=7.5, fontweight="bold", color="#111827")
    else:
        fig = plt.figure(figsize=(16.0, 9.8), dpi=dpi, facecolor="white")

        if kode in ("1a", "1"):
            kelas_mpi = np.full_like(mpi_raw, np.nan)
            valid_m = np.isfinite(mpi_raw)
            kelas_mpi[valid_m & (mpi_raw < t_low)] = 0
            kelas_mpi[valid_m & (mpi_raw >= t_low) & (mpi_raw < t_mod)] = 1
            kelas_mpi[valid_m & (mpi_raw >= t_mod) & (mpi_raw < t_high)] = 2
            kelas_mpi[valid_m & (mpi_raw >= t_high)] = 3
            cm_4 = ListedColormap(["#3b78b8", "#8ec657", "#f4e842", "#d73027"])

            outer_mpi = (outer_rasters or {}).get("mpi")
            outer_kelas = None
            if outer_mpi is not None:
                o_arr = _as_float_2d(outer_mpi)
                outer_kelas = np.full_like(o_arr, np.nan)
                vm_o = np.isfinite(o_arr)
                outer_kelas[vm_o & (o_arr < t_low)] = 0
                outer_kelas[vm_o & (o_arr >= t_low) & (o_arr < t_mod)] = 1
                outer_kelas[vm_o & (o_arr >= t_mod) & (o_arr < t_high)] = 2
                outer_kelas[vm_o & (o_arr >= t_high)] = 3

            def _plot_1a(ax, v_bounds):
                _gambar_raster_penuh_main(
                    ax, kelas_mpi, bounds, v_bounds, cm_4, vmin=0, vmax=3,
                    outer_arr=outer_kelas,
                    outer_extent=outer_extent, mode="discrete", edge_fade=0.0, seed=101, zorder=1
                )
                _plot_overlay_target(ax, gdf_roi, df_float, df_outcrop, df_recon, df_trap, tampilkan_target, mode_bintang=True, bounds=bounds)

            items_1a = [
                {"kind": "star", "color": "#111827", "label": "Gold Mineralisation"},
                {"kind": "patch", "color": "#3b78b8", "label": f"Very Low (< {fmt_id(t_low, 3)})"},
                {"kind": "patch", "color": "#8ec657", "label": f"Low ({fmt_id(t_low, 3)}–{fmt_id(t_mod, 3)})"},
                {"kind": "patch", "color": "#f4e842", "label": f"High ({fmt_id(t_mod, 3)}–{fmt_id(t_high, 3)})"},
                {"kind": "patch", "color": "#d73027", "label": f"Very High (≥ {fmt_id(t_high, 3)})"},
            ]
            _susun_layout_svg_style(
                fig, bounds, f"Lembar (a) Potensi Emas 4 Kelas — {nama_proyek}", subjudul,
                _plot_1a, items_1a, gdf_roi=gdf_roi, gdf_inset=gdf_inset,
                inset_extent=inset_extent, inset_labels=inset_labels,
                sumber_peta=sumber_peta, digambar_oleh=digambar_oleh, view_scale=view_scale,
            )

        elif kode == "1b":
            cmap_kontinu = LinearSegmentedColormap.from_list("gold_pot", ["#2c7bb6", "#7fbc41", "#ffffbf", "#fdae61", "#d7191c"])

            def _plot_1b(ax, v_bounds):
                _gambar_raster_penuh_main(
                    ax, mpi_raw, bounds, v_bounds, cmap_kontinu, vmin=vmin_k, vmax=vmax_k,
                    outer_arr=(outer_rasters or {}).get("mpi"),
                    outer_extent=outer_extent, mode="continuous", edge_fade=min(edge_fade, 0.25), seed=102, zorder=1
                )
                _plot_lineaments_clip(ax, lineaments, color="#1f2421", label_first="Lineaments / Struktur", zorder=12)
                _plot_overlay_target(ax, gdf_roi, df_float, df_outcrop, df_recon, df_trap, tampilkan_target, mode_bintang=True, bounds=bounds)

            items_1b = [
                {"kind": "star", "color": "#111827", "label": "Gold Mineralisation"},
                {"kind": "line", "color": "#1f2421", "linestyle": (0, (4, 2)), "label": "Lineaments / Struktur"},
                {"kind": "patch", "color": "#d7191c", "label": f"High ({fmt_id(vmax_k, 3)})"},
                {"kind": "patch", "color": "#2c7bb6", "label": f"Low ({fmt_id(vmin_k, 3)})"},
            ]
            _susun_layout_svg_style(
                fig, bounds, f"Lembar (b) Potensi Emas + Lineaments — {nama_proyek}", subjudul,
                _plot_1b, items_1b, gdf_roi=gdf_roi, gdf_inset=gdf_inset,
                inset_extent=inset_extent, inset_labels=inset_labels,
                sumber_peta=sumber_peta, digambar_oleh=digambar_oleh, view_scale=view_scale,
            )

        else:
            key_map = {
                "2": "mpi", "3": "geo", "5": "struct", "6": "history",
                "7": "iron", "8": "clay", "9": "silica", "10": "soil", "11": "spi", "12": "dem"
            }
            cmap_map = {
                "2": "turbo", "3": "Set2", "5": "inferno", "6": "viridis",
                "7": "YlOrRd", "8": "YlOrBr", "9": "plasma", "10": "YlOrBr", "11": "Blues", "12": "terrain"
            }
            r_key = key_map.get(kode, "mpi")
            arr_l = _as_float_2d(rasters.get(r_key, mpi_raw), shape_fallback=mpi_raw.shape)
            cmap_l = cmap_map.get(kode, "turbo")
            mode_l = "discrete" if kode == "3" else "continuous"
            seed_l = 200 + (int(kode) if kode.isdigit() else 99)

            def _plot_lain(ax, v_bounds):
                _gambar_raster_penuh_main(
                    ax, arr_l, bounds, v_bounds, cmap_l,
                    outer_arr=(outer_rasters or {}).get(r_key),
                    outer_extent=outer_extent, mode=mode_l, edge_fade=edge_fade, seed=seed_l, zorder=1
                )
                if kode == "12" and np.isfinite(dem_raw).any():
                    exp_dem, exp_ext = _siapkan_layer_penuh_view(
                        dem_raw, bounds, v_bounds, mode="continuous", edge_fade=edge_fade, seed=seed_l
                    )
                    dem_c = np.nan_to_num(exp_dem, nan=_nanmedian_aman(dem_raw))
                    ax.contour(
                        np.linspace(exp_ext[0], exp_ext[1], dem_c.shape[1]),
                        np.linspace(exp_ext[3], exp_ext[2], dem_c.shape[0]),
                        dem_c, levels=14, colors="black", linewidths=0.5, alpha=0.45, zorder=5
                    )
                if kode in ("2", "3", "5"):
                    _plot_lineaments_clip(ax, lineaments, color="#111111", zorder=12)
                if jaringan_alur_dem and jaringan_alur_dem.get("alur_besar_lon"):
                    ax.plot(jaringan_alur_dem["alur_besar_lon"], jaringan_alur_dem["alur_besar_lat"], color="#0277bd", lw=1.5, clip_on=True, zorder=9)
                if jaringan_osm and jaringan_osm.get("jalan_utama_lon"):
                    ax.plot(jaringan_osm["jalan_utama_lon"], jaringan_osm["jalan_utama_lat"], color="#ffd600", lw=1.4, clip_on=True, zorder=9)
                if jalur_lacak:
                    for tr in jalur_lacak:
                        ax.plot(tr["lons"], tr["lats"], color="#e040fb", lw=1.7, clip_on=True, zorder=10)
                _plot_overlay_target(ax, gdf_roi, df_float, df_outcrop, df_recon, df_trap, tampilkan_target, mode_bintang=False, bounds=bounds)

            items_lain = [
                {"kind": "patch", "color": "#d73027", "label": "Anomali Tinggi / Prioritas"},
                {"kind": "patch", "color": "#3b78b8", "label": "Nilai Rendah / Dasar"},
                {"kind": "line", "color": "#111111", "linestyle": (0, (4, 2)), "label": "Lineaments / Struktur"},
                {"kind": "marker", "marker": "^", "color": "#ff1744", "label": "Target Primer"},
            ]
            _susun_layout_svg_style(
                fig, bounds, f"{pilihan_peta} — {nama_proyek}", subjudul,
                _plot_lain, items_lain, gdf_roi=gdf_roi, gdf_inset=gdf_inset,
                inset_extent=inset_extent, inset_labels=inset_labels,
                sumber_peta=sumber_peta, digambar_oleh=digambar_oleh, view_scale=view_scale,
            )

    buf = io.BytesIO()
    fig.savefig(buf, format=format_file, dpi=dpi, facecolor="white")
    plt.close(fig)
    buf.seek(0)
    return buf.getvalue()


def filter_stasiun_ke_penampang(stasiun_list, p_awal, p_akhir, sektor_target=None, max_koridor_deg=0.0045):
    x1, y1 = p_awal
    x2, y2 = p_akhir
    dx, dy = x2 - x1, y2 - y1
    panjang_sq = dx * dx + dy * dy
    if panjang_sq == 0:
        return []

    terproyeksi = []
    for st in stasiun_list or []:
        if sektor_target and st.get("sektor") and st.get("sektor") != sektor_target:
            continue
        try:
            px, py = float(st["lon"]), float(st["lat"])
        except Exception:
            continue
        t = ((px - x1) * dx + (py - y1) * dy) / panjang_sq
        if not (-0.02 <= t <= 1.02):
            continue
        proj_x = x1 + t * dx
        proj_y = y1 + t * dy
        if np.hypot(px - proj_x, py - proj_y) <= max_koridor_deg:
            st_proj = dict(st)
            st_proj["jarak_profil_km"] = t * np.hypot(dx, dy) * 111.32
            terproyeksi.append(st_proj)
    return sorted(terproyeksi, key=lambda s: s["jarak_profil_km"])


def plot_penampang_melintang_terkoreksi(ax, jarak_dem_km, elev_dem_m, stasiun_terfilter, judul_lintasan):
    ax.plot(jarak_dem_km, elev_dem_m, color="#3E2723", linewidth=1.8, label="Profil Topografi DEM")
    ax.fill_between(jarak_dem_km, elev_dem_m, np.min(elev_dem_m) - 25, color="#D7CCC8", alpha=0.45)

    stasiun_urut = sorted(stasiun_terfilter or [], key=lambda s: s["jarak_profil_km"])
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
            xy=(x_pos, y_pos), xytext=(0, y_off), textcoords="offset points",
            ha="center", va="bottom", fontsize=7.4, fontweight="bold",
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
    grup = [s for s in (stasiun_list or []) if str(s.get("kode_target") or s.get("kode", "")).startswith(tipe_grup)]
    if not grup:
        return None

    ncols = 3 if tipe_grup == "RECON" else 2
    nrows = int(np.ceil(len(grup) / ncols))
    fig, axes = plt.subplots(nrows, ncols, figsize=(4.3 * ncols, 5.2 * nrows), dpi=dpi, facecolor="white")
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
            lapisan = [
                (0.0, 3.0, "#A1887F", "Lanau-Lempung Permukaan / Overburden (0–3,0 m)"),
                (3.0, 12.0, "#FFF59D", "Pasir Kerikilan & Mineral Berat — Qal (3,0–12,0 m)"),
                (12.0, 16.0, "#FFB74D", "Kerakal Basal / Paleochannel — Qal (12,0–16,0 m)"),
                (16.0, 50.0, "#78909C", "Batuan Dasar Formasi Gunungapi/Intrusi (Bedrock)"),
            ]

        for z_top, z_bot, warna, label in lapisan:
            ax.bar(0.5, z_bot - z_top, bottom=z_top, width=0.62, color=warna, edgecolor="black", linewidth=0.8)
            ax.text(0.5, 0.5 * (z_top + z_bot), textwrap.fill(label, width=26), ha="center", va="center", fontsize=6.2, fontweight="bold")

        ax.set_ylim(50, 0)
        ax.set_xlim(0, 1)
        ax.set_xticks([])
        ax.set_ylabel("Kedalaman (m)", fontsize=8)
        ax.set_title(f"{kode} (Elev. {fmt_id(elev_val, 1)} mdpl)", fontsize=9, fontweight="bold")

    kode_pertama = grup[0].get("kode_target") or grup[0].get("kode", f"{tipe_grup}-01")
    kode_terakhir = grup[-1].get("kode_target") or grup[-1].get("kode", f"{tipe_grup}-{len(grup):02d}")
    judul_utama = (
        f"Komposit Log Konseptual 1D Zona Primer & Alterasi ({kode_pertama} s/d {kode_terakhir})"
        if tipe_grup == "RECON"
        else f"Komposit Log Konseptual 1D Endapan Aluvial & Batuan Dasar ({kode_pertama} s/d {kode_terakhir})"
    )
    fig.suptitle(judul_utama, fontsize=11, fontweight="bold", y=0.97)
    fig.subplots_adjust(left=0.08, right=0.97, top=0.90, bottom=0.07, wspace=0.28, hspace=0.30)

    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi, facecolor="white")
    plt.close(fig)
    buf.seek(0)
    return buf.getvalue()


def ekspor_semua_peta_zip(
    nama_proyek, bounds, rasters,
    df_float=None, df_outcrop=None, df_recon=None, df_trap=None,
    jaringan_alur_dem=None, jaringan_osm=None, jalur_lacak=None,
    gdf_roi=None, gdf_inset=None, inset_extent=None, inset_labels=None,
    outer_rasters=None, outer_extent=None, edge_fade=0.22,
    sumber_peta="1. Peta RBI / DEMNAS\n2. Sentinel-1 & 2 / GEE",
    digambar_oleh="Tim Geologi / Sistem Otomatis",
    tampilkan_target=True, dpi=300, teks_wilayah=None, view_scale=1.18
):
    zip_buf = io.BytesIO()
    prefix_proyek = nama_proyek.replace(" ", "_")
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for item_peta in DAFTAR_PILIHAN_PETA:
            png_bytes = render_peta_pilihan(
                item_peta, nama_proyek, bounds, rasters,
                df_float=df_float, df_outcrop=df_outcrop, df_recon=df_recon, df_trap=df_trap,
                jaringan_alur_dem=jaringan_alur_dem, jaringan_osm=jaringan_osm, jalur_lacak=jalur_lacak,
                gdf_roi=gdf_roi, gdf_inset=gdf_inset, inset_extent=inset_extent, inset_labels=inset_labels,
                outer_rasters=outer_rasters, outer_extent=outer_extent, edge_fade=edge_fade,
                sumber_peta=sumber_peta, digambar_oleh=digambar_oleh,
                tampilkan_target=tampilkan_target, format_file="png", dpi=dpi,
                teks_wilayah=teks_wilayah, mode_layout="svg", view_scale=view_scale,
            )
            slug = item_peta.split(".")[0].strip().replace(" ", "_").replace("/", "-")
            zf.writestr(f"{prefix_proyek}_{slug}.png", png_bytes)
    zip_buf.seek(0)
    return zip_buf.getvalue()
