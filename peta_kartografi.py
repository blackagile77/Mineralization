import io
import os
import re
import zipfile
import urllib.request
import urllib.parse
import json
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import Polygon, Rectangle, FancyBboxPatch
from matplotlib.lines import Line2D
from matplotlib.colors import ListedColormap, BoundaryNorm
import matplotlib.ticker as mticker
import matplotlib.patheffects as pe

try:
    import geopandas as gpd
    from shapely.geometry import box
    HAS_GPD = True
except Exception:
    HAS_GPD = False


# ==============================================================================
# KONFIGURASI DAFTAR 12 PILIHAN PETA KARTOGRAFI
# ==============================================================================
DAFTAR_PILIHAN_PETA = [
    "1a. Peta Prospeksi Emas (MPI Terpadu)",
    "1b. Peta Geologi & Satuan Batuan (ESDM + Satelit)",
    "2. Peta Hierarki Sesar & Rekahan Urat",
    "3. Peta Kronologi Batuan Tua vs Penutup Muda",
    "4. Peta Anomali Besi / Gossan (Iron Oxide)",
    "5. Peta Alterasi Lempung Argilik (Clay Index)",
    "6. Peta Silika / Kuarsa Termal (TIRS + SWIR)",
    "7. Peta Ketebalan Tanah & Saprolit (SoilGrids)",
    "8. Peta Jebakan Aluvial & Hidrologi (SPI + Priority-Flood)",
    "9. Peta Morfologi DEM & Relief 3D",
    "10. Penampang Melintang Geologi (Cross-Section)",
    "11. Log Stratigrafi & Alterasi Komposit",
]

PALET_WARNA_KOTAK = {
    "meta_bg": "#FFFFFF",
    "title_bg": "#FFFFFF",
    "scale_bg": "#FFFFFF",
    "inset_bg": "#FFFFFF",
    "legend_bg": "#FFFFFF",
    "border": "#1F2937",
    "border_soft": "#475569",
    "text_dark": "#0F172A",
    "text_muted": "#475569",
    "grid_line": "#334155",
    "accent_navy": "#1E3A5F",
}


def fmt_id(val, desimal=2):
    try:
        v = float(val)
        if not np.isfinite(v):
            return "-"
        s = f"{v:,.{desimal}f}"
        return s.replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return str(val)


def _format_dms_lon(lon):
    hemi = "BT" if lon >= 0 else "BB"
    v = abs(float(lon))
    d = int(v)
    m = int((v - d) * 60)
    s = (v - d - m / 60.0) * 3600.0
    if s >= 59.95:
        s = 0.0
        m += 1
    if m >= 60:
        m = 0
        d += 1
    return f"{d}°{m:02d}'{s:04.1f}\"{hemi}"


def _format_dms_lat(lat):
    hemi = "LU" if lat >= 0 else "LS"
    v = abs(float(lat))
    d = int(v)
    m = int((v - d) * 60)
    s = (v - d - m / 60.0) * 3600.0
    if s >= 59.95:
        s = 0.0
        m += 1
    if m >= 60:
        m = 0
        d += 1
    return f"{d}°{m:02d}'{s:04.1f}\"{hemi}"


def _bounds_to_tuple(bounds):
    if hasattr(bounds, "left"):
        return float(bounds.left), float(bounds.bottom), float(bounds.right), float(bounds.top)
    if isinstance(bounds, (list, tuple)) and len(bounds) == 4:
        b = [float(x) for x in bounds]
        if b[0] < b[2] and b[1] < b[3]:
            return b[0], b[1], b[2], b[3]
        return b[0], b[2], b[1], b[3]
    raise ValueError("Format bounds tidak dikenali.")


def _hitung_view_bounds(bounds, gdf_roi=None, pad_ratio=0.05):
    minx, miny, maxx, maxy = _bounds_to_tuple(bounds)
    if HAS_GPD and gdf_roi is not None and not getattr(gdf_roi, "empty", True):
        try:
            rx0, ry0, rx1, ry1 = [float(v) for v in gdf_roi.total_bounds]
            if np.isfinite(rx0) and np.isfinite(ry0) and np.isfinite(rx1) and np.isfinite(ry1) and rx1 > rx0 and ry1 > ry0:
                dx = max((rx1 - rx0) * pad_ratio, 1e-4)
                dy = max((ry1 - ry0) * pad_ratio, 1e-4)
                minx = max(minx, rx0 - dx)
                maxx = min(maxx, rx1 + dx)
                miny = max(miny, ry0 - dy)
                maxy = min(maxy, ry1 + dy)
        except Exception:
            pass
    if maxx <= minx:
        maxx = minx + 0.01
    if maxy <= miny:
        maxy = miny + 0.01
    return minx, maxx, miny, maxy


def _hitung_skala_rasio(view_bounds, lebar_peta_inch):
    vx0, vx1, vy0, vy1 = view_bounds
    lat_mid = 0.5 * (vy0 + vy1)
    jarak_m = max((vx1 - vx0) * 111320.0 * np.cos(np.radians(lat_mid)), 1.0)
    lebar_m_kertas = max(lebar_peta_inch * 0.0254, 1e-4)
    rasio = int(round(jarak_m / lebar_m_kertas / 500.0) * 500)
    rasio = max(rasio, 1000)
    return f"1:{rasio:,}".replace(",", ".")


def _bersihkan_teks_alamat(teks):
    if not teks:
        return ""
    s = re.sub(r"\s+", " ", str(teks)).strip(" ,;:-")
    return s


def _ekstrak_alamat_dari_gdf(gdf_roi):
    if not HAS_GPD or gdf_roi is None or getattr(gdf_roi, "empty", True):
        return ""
    kandidat_kolom = [
        "alamat", "address", "lokasi", "location", "desa", "kelurahan",
        "kecamatan", "distrik", "kabupaten", "kota", "provinsi", "province",
        "wilayah", "blok", "nama_blok", "region", "area"
    ]
    cols_lower = {str(c).lower(): c for c in gdf_roi.columns}
    bagian = []
    for key in ["desa", "kelurahan", "kecamatan", "distrik", "kabupaten", "kota", "provinsi", "province", "alamat", "address", "lokasi", "location"]:
        if key in cols_lower:
            col = cols_lower[key]
            vals = [str(v).strip() for v in gdf_roi[col].dropna().unique() if str(v).strip() and str(v).strip().lower() not in ("nan", "none", "-", "null")]
            if vals:
                teks = ", ".join(vals[:2])
                if teks.lower() not in [b.lower() for b in bagian]:
                    bagian.append(teks)
    return _bersihkan_teks_alamat(", ".join(bagian))


def _geocode_nominatim_alamat(lat, lon, timeout=3.5):
    try:
        params = urllib.parse.urlencode({
            "format": "jsonv2",
            "lat": f"{float(lat):.6f}",
            "lon": f"{float(lon):.6f}",
            "zoom": "14",
            "addressdetails": "1",
        })
        url = f"https://nominatim.openstreetmap.org/reverse?{params}"
        req = urllib.request.Request(url, headers={"User-Agent": "PetaKartografiGeologi/1.0"})
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8", errors="ignore"))
        addr = data.get("address") or {}
        parts = []
        for k in ("village", "suburb", "hamlet", "district", "city_district", "county", "city", "state"):
            v = _bersihkan_teks_alamat(addr.get(k, ""))
            if v and v.lower() not in [p.lower() for p in parts]:
                parts.append(v)
        if parts:
            return ", ".join(parts[:4])
        disp = _bersihkan_teks_alamat(data.get("display_name", ""))
        if disp:
            return ", ".join([p.strip() for p in disp.split(",")[:4]])
    except Exception:
        pass
    return ""


def _resolve_alamat_otomatis_shp(nama_proyek, bounds, gdf_roi=None, alamat_lengkap=None):
    manual = _bersihkan_teks_alamat(alamat_lengkap)
    if manual:
        return manual

    dari_shp = _ekstrak_alamat_dari_gdf(gdf_roi)
    if dari_shp:
        return dari_shp

    vx0, vx1, vy0, vy1 = _bounds_to_tuple(bounds)
    lon_c, lat_c = 0.5 * (vx0 + vx1), 0.5 * (vy0 + vy1)
    if HAS_GPD and gdf_roi is not None and not getattr(gdf_roi, "empty", True):
        try:
            pt = gdf_roi.geometry.unary_union.representative_point()
            if pt is not None and np.isfinite(pt.x) and np.isfinite(pt.y):
                lon_c, lat_c = float(pt.x), float(pt.y)
        except Exception:
            pass

    geocoded = _geocode_nominatim_alamat(lat_c, lon_c)
    if geocoded:
        return geocoded

    nama_clean = _bersihkan_teks_alamat(nama_proyek)
    if "gorontalo" in nama_clean.lower():
        return "GORONTALO"
    return nama_clean.upper() if nama_clean else "GORONTALO"


def _bungkus_teks(teks, lebar_maks_char, maks_baris=3):
    s = _bersihkan_teks_alamat(teks)
    if not s:
        return []
    kata = s.split(" ")
    baris = []
    curr = ""
    for k in kata:
        calon = f"{curr} {k}".strip()
        if len(calon) <= lebar_maks_char:
            curr = calon
        else:
            if curr:
                baris.append(curr)
            curr = k
            if len(baris) >= maks_baris:
                break
    if curr and len(baris) < maks_baris:
        baris.append(curr)
    if len(baris) == maks_baris and kata:
        joined_used = " ".join(baris)
        if len(joined_used) < len(s) and not baris[-1].endswith("..."):
            baris[-1] = baris[-1][: max(1, lebar_maks_char - 3)].rstrip() + "..."
    return baris


def _gambar_teks_pas_kotak(ax, x, y, teks, max_w_axes, max_h_axes, fontsize_awal=8.2, fontsize_min=5.4,
                          fontweight="normal", color="#0F172A", ha="center", va="center", maks_baris=3):
    s = _bersihkan_teks_alamat(teks)
    if not s:
        return
    fs = float(fontsize_awal)
    baris = _bungkus_teks(s, max(10, int(max_w_axes * 56)), maks_baris=maks_baris)
    while fs > fontsize_min:
        chars_per_line = max(10, int((max_w_axes * 100) / max(fs * 1.15, 4.0)))
        baris = _bungkus_teks(s, chars_per_line, maks_baris=maks_baris)
        est_h = len(baris) * (fs / 72.0) * 1.32
        if est_h <= max_h_axes * 0.92:
            break
        fs -= 0.4
    fs = max(fs, fontsize_min)
    ax.text(
        x, y, "\n".join(baris),
        transform=ax.transAxes,
        ha=ha, va=va,
        fontsize=fs, fontweight=fontweight, color=color,
        linespacing=1.16
    )


def _style_panel_box(ax, facecolor="#FFFFFF", edgecolor="#1F2937", lw=1.25):
    ax.set_facecolor(facecolor)
    ax.set_xticks([])
    ax.set_yticks([])
    for sp in ax.spines.values():
        sp.set_visible(True)
        sp.set_color(edgecolor)
        sp.set_linewidth(lw)


def _gambar_grid_dan_bingkai_peta(ax, view_bounds, n_ticks=4, fontsize_tick=6.5):
    vx0, vx1, vy0, vy1 = view_bounds
    ax.set_xlim(vx0, vx1)
    ax.set_ylim(vy0, vy1)

    xticks = np.linspace(vx0, vx1, n_ticks)
    yticks = np.linspace(vy0, vy1, n_ticks)

    ax.set_xticks(xticks)
    ax.set_yticks(yticks)
    ax.set_xticklabels([_format_dms_lon(x) for x in xticks], fontsize=fontsize_tick, color="#111827")
    ax.set_yticklabels([_format_dms_lat(y) for y in yticks], fontsize=fontsize_tick, color="#111827")

    ax.tick_params(
        axis="both", which="both",
        top=True, bottom=True, left=True, right=True,
        labeltop=True, labelbottom=False, labelleft=False, labelright=True,
        length=3.5, width=0.8, color="#111827", pad=2.5
    )

    for x in xticks[1:-1]:
        ax.axvline(x, color="#CBD5E1", linestyle="--", linewidth=0.55, alpha=0.75, zorder=3)
    for y in yticks[1:-1]:
        ax.axhline(y, color="#CBD5E1", linestyle="--", linewidth=0.55, alpha=0.75, zorder=3)

    for sp in ax.spines.values():
        sp.set_visible(True)
        sp.set_color("#111827")
        sp.set_linewidth(1.5)


def _gambar_shp_polygon(ax, gdf_roi, edgecolor="#FFD600", facecolor="none", lw=2.0, linestyle="-", zorder=6):
    if not HAS_GPD or gdf_roi is None or getattr(gdf_roi, "empty", True):
        return
    try:
        for geom in gdf_roi.geometry:
            if geom is None or geom.is_empty:
                continue
            polys = [geom] if geom.geom_type == "Polygon" else (list(geom.geoms) if hasattr(geom, "geoms") else [])
            for poly in polys:
                if poly.exterior is not None:
                    px, py = poly.exterior.xy
                    ax.plot(px, py, color=edgecolor, lw=lw, linestyle=linestyle, zorder=zorder)
                    if facecolor != "none":
                        ax.fill(px, py, facecolor=facecolor, edgecolor="none", zorder=zorder - 1)
    except Exception:
        pass


def _gambar_jaringan_vektor(ax, jaringan_alur_dem, jaringan_osm, jalur_lacak, view_bounds):
    vx0, vx1, vy0, vy1 = view_bounds

    def _plot_lines(lons, lats, color, lw, alpha=0.85, linestyle="-", zorder=5):
        if not lons or not lats:
            return
        ax.plot(lons, lats, color=color, lw=lw, alpha=alpha, linestyle=linestyle, solid_capstyle="round", zorder=zorder)

    if isinstance(jaringan_alur_dem, dict):
        _plot_lines(jaringan_alur_dem.get("alur_kecil_lon"), jaringan_alur_dem.get("alur_kecil_lat"), "#7DD3FC", 0.75, alpha=0.7, zorder=4)
        _plot_lines(jaringan_alur_dem.get("alur_besar_lon"), jaringan_alur_dem.get("alur_besar_lat"), "#0284C7", 1.45, alpha=0.9, zorder=5)

    if isinstance(jaringan_osm, dict):
        _plot_lines(jaringan_osm.get("sungai_osm_lon"), jaringan_osm.get("sungai_osm_lat"), "#0EA5E9", 1.25, alpha=0.85, zorder=5)
        _plot_lines(jaringan_osm.get("jalan_lokal_lon"), jaringan_osm.get("jalan_lokal_lat"), "#F59E0B", 0.9, alpha=0.85, zorder=5)
        _plot_lines(jaringan_osm.get("jalan_utama_lon"), jaringan_osm.get("jalan_utama_lat"), "#DC2626", 1.5, alpha=0.9, zorder=6)

    if jalur_lacak:
        for tr in jalur_lacak:
            _plot_lines(tr.get("lons"), tr.get("lats"), "#D946EF", 1.6, alpha=0.92, linestyle="--", zorder=6)

    ax.set_xlim(vx0, vx1)
    ax.set_ylim(vy0, vy1)


def _gambar_titik_target(ax, df_float, df_outcrop, df_recon, df_trap, view_bounds):
    vx0, vx1, vy0, vy1 = view_bounds

    def _in_view(lon, lat):
        return (vx0 <= lon <= vx1) and (vy0 <= lat <= vy1)

    if df_float is not None and not getattr(df_float, "empty", True) and {"lon", "lat"}.issubset(df_float.columns):
        sub = df_float[df_float.apply(lambda r: _in_view(float(r["lon"]), float(r["lat"])), axis=1)]
        if not sub.empty:
            ax.scatter(
                sub["lon"], sub["lat"], s=28, c="#EF4444", marker="o",
                edgecolors="#FFFFFF", linewidths=0.8, zorder=8
            )

    if df_outcrop is not None and not getattr(df_outcrop, "empty", True) and {"lon_target", "lat_target"}.issubset(df_outcrop.columns):
        sub = df_outcrop[df_outcrop.apply(lambda r: _in_view(float(r["lon_target"]), float(r["lat_target"])), axis=1)]
        if not sub.empty:
            ax.scatter(
                sub["lon_target"], sub["lat_target"], s=58, c="#10B981", marker="D",
                edgecolors="#0F172A", linewidths=0.9, zorder=9
            )
            if "kode_target" in sub.columns:
                for _, r in sub.iterrows():
                    ax.text(
                        float(r["lon_target"]), float(r["lat_target"]), f" {r['kode_target']}",
                        fontsize=6.0, fontweight="bold", color="#FFFFFF", va="center", ha="left",
                        path_effects=[pe.withStroke(linewidth=2.0, foreground="#0F172A")], zorder=10
                    )

    if df_recon is not None and not getattr(df_recon, "empty", True) and {"lon", "lat"}.issubset(df_recon.columns):
        sub = df_recon[df_recon.apply(lambda r: _in_view(float(r["lon"]), float(r["lat"])), axis=1)]
        if not sub.empty:
            ax.scatter(
                sub["lon"], sub["lat"], s=62, c="#22C55E", marker="^",
                edgecolors="#0F172A", linewidths=0.9, zorder=9
            )

    if df_trap is not None and not getattr(df_trap, "empty", True) and {"lon", "lat"}.issubset(df_trap.columns):
        sub = df_trap[df_trap.apply(lambda r: _in_view(float(r["lon"]), float(r["lat"])), axis=1)]
        if not sub.empty:
            ax.scatter(
                sub["lon"], sub["lat"], s=44, c="#06B6D4", marker="s",
                edgecolors="#0F172A", linewidths=0.8, zorder=8
            )


def _gambar_inset_mini_map(ax_mini, view_bounds, gdf_roi=None):
    _style_panel_box(ax_mini, facecolor="#EAF4FC", edgecolor="#1F2937", lw=1.1)
    vx0, vx1, vy0, vy1 = view_bounds
    cx = 0.5 * (vx0 + vx1)
    cy = 0.5 * (vy0 + vy1)
    span_x = max((vx1 - vx0) * 6.5, 0.25)
    span_y = max((vy1 - vy0) * 5.0, 0.20)
    mx0, mx1 = cx - 0.5 * span_x, cx + 0.5 * span_x
    my0, my1 = cy - 0.5 * span_y, cy + 0.5 * span_y

    # Latar daratan & laut sederhana untuk inset
    ax_mini.add_patch(Rectangle((mx0, my0), span_x, span_y, facecolor="#DBEAFE", edgecolor="none", zorder=1))
    ax_mini.add_patch(Rectangle((mx0, my0 + span_y * 0.32), span_x, span_y * 0.68, facecolor="#D1FAE5", edgecolor="#86EFAC", lw=0.6, zorder=2))

    # Garis pantai / kontur referensi
    gx = np.linspace(mx0, mx1, 40)
    gy = my0 + span_y * (0.34 + 0.04 * np.sin(np.linspace(0, 2 * np.pi, 40)))
    ax_mini.plot(gx, gy, color="#0284C7", lw=0.9, zorder=3)

    if HAS_GPD and gdf_roi is not None and not getattr(gdf_roi, "empty", True):
        _gambar_shp_polygon(ax_mini, gdf_roi, edgecolor="#047857", facecolor="#6EE7B7", lw=0.8, zorder=4)

    rect_aoi = Rectangle(
        (vx0, vy0), max(vx1 - vx0, 1e-4), max(vy1 - vy0, 1e-4),
        fill=False, edgecolor="#DC2626", lw=1.6, zorder=6
    )
    ax_mini.add_patch(rect_aoi)

    ax_mini.text(mx0 + span_x * 0.05, my1 - span_y * 0.14, "INSET WILAYAH", fontsize=5.3, fontweight="bold", color="#1E3A5F", zorder=7)
    ax_mini.set_xlim(mx0, mx1)
    ax_mini.set_ylim(my0, my1)


def _susun_layout_kartografi(
    pilihan_peta,
    nama_proyek,
    bounds,
    arr,
    cmap,
    norm,
    legend_items,
    df_float=None,
    df_outcrop=None,
    df_recon=None,
    df_trap=None,
    jaringan_alur_dem=None,
    jaringan_osm=None,
    jalur_lacak=None,
    gdf_roi=None,
    tampilkan_target=True,
    tampilkan_polygon_shp=True,
    judul_project=None,
    nama_peta=None,
    alamat_lengkap=None,
    dpi=200,
    figsize=(15.6, 9.2),
):
    view_bounds = _hitung_view_bounds(bounds, gdf_roi=gdf_roi, pad_ratio=0.05)
    vx0, vx1, vy0, vy1 = view_bounds

    alamat_aktif = _resolve_alamat_otomatis_shp(nama_proyek, bounds, gdf_roi=gdf_roi, alamat_lengkap=alamat_lengkap)
    judul_aktif = _bersihkan_teks_alamat(judul_project) or f"Peta {_bersihkan_teks_alamat(nama_proyek)}"
    nama_peta_aktif = _bersihkan_teks_alamat(nama_peta) or pilihan_peta

    fig = plt.figure(figsize=figsize, dpi=dpi, facecolor="#FFFFFF")

    # Bingkai luar halaman
    outer = fig.add_axes([0.012, 0.015, 0.976, 0.970])
    outer.set_facecolor("#FFFFFF")
    outer.set_xticks([])
    outer.set_yticks([])
    for sp in outer.spines.values():
        sp.set_color("#0F172A")
        sp.set_linewidth(1.8)

    # Panel peta utama (kiri)
    main_rect = [0.042, 0.052, 0.692, 0.892]
    ax_map = fig.add_axes(main_rect)

    if arr is not None and getattr(arr, "size", 0) > 0:
        b_minx, b_miny, b_maxx, b_maxy = _bounds_to_tuple(bounds)
        ax_map.imshow(
            arr,
            extent=[b_minx, b_maxx, b_miny, b_maxy],
            origin="upper",
            cmap=cmap,
            norm=norm,
            interpolation="bilinear",
            zorder=1,
        )

    _gambar_jaringan_vektor(ax_map, jaringan_alur_dem, jaringan_osm, jalur_lacak, view_bounds)
    if tampilkan_polygon_shp:
        _gambar_shp_polygon(ax_map, gdf_roi, edgecolor="#FACC15", facecolor="none", lw=2.2, zorder=6)
    if tampilkan_target:
        _gambar_titik_target(ax_map, df_float, df_outcrop, df_recon, df_trap, view_bounds)
    _gambar_grid_dan_bingkai_peta(ax_map, view_bounds, n_ticks=5, fontsize_tick=6.8)

    # Panel kanan (metadata, mata angin + skala batang, mini map, legenda)
    rx = 0.764
    rw = 0.214

    # 1. Kotak Metadata & Judul
    ax_title = fig.add_axes([rx, 0.740, rw, 0.204])
    _style_panel_box(ax_title, lw=1.25)
    ax_title.set_xlim(0, 1)
    ax_title.set_ylim(0, 1)

    ax_title.text(0.5, 0.90, "NAMA PROYEK", ha="center", va="center", fontsize=5.8, fontweight="bold", color=PALET_WARNA_KOTAK["text_muted"])
    _gambar_teks_pas_kotak(ax_title, 0.5, 0.80, nama_proyek.upper(), 0.90, 0.14, fontsize_awal=7.8, fontsize_min=6.0, fontweight="bold")
    ax_title.plot([0.06, 0.94], [0.71, 0.71], color="#CBD5E1", lw=0.7)

    ax_title.text(0.5, 0.64, "JUDUL PROJECT", ha="center", va="center", fontsize=5.6, fontweight="bold", color=PALET_WARNA_KOTAK["text_muted"])
    _gambar_teks_pas_kotak(ax_title, 0.5, 0.53, judul_aktif, 0.90, 0.18, fontsize_awal=7.4, fontsize_min=5.6, fontweight="bold", maks_baris=2)
    ax_title.plot([0.06, 0.94], [0.43, 0.43], color="#CBD5E1", lw=0.7)

    ax_title.text(0.5, 0.37, "NAMA PETA", ha="center", va="center", fontsize=5.6, fontweight="bold", color=PALET_WARNA_KOTAK["text_muted"])
    _gambar_teks_pas_kotak(ax_title, 0.5, 0.285, nama_peta_aktif, 0.90, 0.13, fontsize_awal=6.5, fontsize_min=5.2, fontweight="bold", maks_baris=2)
    ax_title.plot([0.06, 0.94], [0.20, 0.20], color="#CBD5E1", lw=0.7)

    _gambar_teks_pas_kotak(ax_title, 0.5, 0.10, alamat_aktif.upper(), 0.92, 0.17, fontsize_awal=6.3, fontsize_min=5.0, fontweight="bold", color="#1E3A5F", maks_baris=2)

    # 2. Kotak Mata Angin (Compass Rose) + Skala Batang Estetik
    ax_scale = fig.add_axes([rx, 0.594, rw, 0.146])
    _style_panel_box(ax_scale, lw=1.25)
    ax_scale.set_xlim(0, 1)
    ax_scale.set_ylim(0, 1)

    # Header halus di dalam kotak skala
    ax_scale.add_patch(Rectangle((0.0, 0.87), 1.0, 0.13, facecolor="#F1F5F9", edgecolor="none", zorder=1))
    ax_scale.plot([0.0, 1.0], [0.87, 0.87], color="#CBD5E1", lw=0.7, zorder=2)
    ax_scale.text(0.5, 0.932, "ARAH & SKALA", ha="center", va="center", fontsize=5.6, fontweight="bold", color="#334155", zorder=3)

    # Kompas mata angin estetik (4-arah + cincin + panah Utara 2-sisi)
    cx_n, cy_n = 0.50, 0.695
    r_outer = 0.125
    r_inner = 0.038

    ax_scale.add_patch(matplotlib.patches.Circle(
        (cx_n, cy_n), radius=r_outer * 1.18,
        facecolor="#F8FAFC", edgecolor="#64748B", linewidth=0.75, zorder=3
    ))
    ax_scale.add_patch(matplotlib.patches.Circle(
        (cx_n, cy_n), radius=r_outer * 0.96,
        fill=False, edgecolor="#CBD5E1", linewidth=0.55, linestyle=":", zorder=4
    ))
    # Sayap samping (E-W & S)
    ax_scale.add_patch(Polygon(
        [[cx_n - r_outer * 1.05, cy_n], [cx_n, cy_n + r_inner], [cx_n + r_outer * 1.05, cy_n], [cx_n, cy_n - r_inner * 1.25]],
        closed=True, facecolor="#E2E8F0", edgecolor="#334155", linewidth=0.6, zorder=5
    ))
    # Panah Utara kiri (gelap) & kanan (terang)
    ax_scale.add_patch(Polygon(
        [[cx_n, cy_n + r_outer * 1.30], [cx_n - r_inner * 1.35, cy_n], [cx_n, cy_n + r_inner * 0.35]],
        closed=True, facecolor="#0F172A", edgecolor="#0F172A", linewidth=0.55, zorder=6
    ))
    ax_scale.add_patch(Polygon(
        [[cx_n, cy_n + r_outer * 1.30], [cx_n + r_inner * 1.35, cy_n], [cx_n, cy_n + r_inner * 0.35]],
        closed=True, facecolor="#FFFFFF", edgecolor="#0F172A", linewidth=0.55, zorder=6
    ))
    ax_scale.text(cx_n, cy_n + r_outer * 1.38, "N", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color="#0F172A", zorder=7)
    ax_scale.text(cx_n - r_outer * 1.34, cy_n, "W", ha="right", va="center", fontsize=5.3, fontweight="bold", color="#475569", zorder=7)
    ax_scale.text(cx_n + r_outer * 1.34, cy_n, "E", ha="left", va="center", fontsize=5.3, fontweight="bold", color="#475569", zorder=7)

    # Skala batang (4 segmen selang-seling + tick)
    lat_mid = 0.5 * (vy0 + vy1)
    km_per_deg = max(111.32 * np.cos(np.radians(lat_mid)), 1e-5)
    lebar_km = (vx1 - vx0) * km_per_deg
    skala_km = min([0.2, 0.5, 1, 2, 5, 10, 20], key=lambda k: abs(k - lebar_km * 0.35))

    x0, w_bar, y_bar, h_bar = 0.11, 0.78, 0.285, 0.082
    n_seg = 4
    seg_w = w_bar / n_seg
    ax_scale.add_patch(Rectangle(
        (x0 - 0.015, y_bar - 0.018), w_bar + 0.03, h_bar + 0.036,
        facecolor="#F8FAFC", edgecolor="#E2E8F0", lw=0.6, zorder=3
    ))
    for i in range(n_seg):
        ax_scale.add_patch(Rectangle(
            (x0 + i * seg_w, y_bar), seg_w, h_bar,
            facecolor=("#0F172A" if i % 2 == 0 else "#FFFFFF"),
            edgecolor="#0F172A", lw=0.75, zorder=5
        ))
    for i in range(n_seg + 1):
        xk = x0 + i * seg_w
        ax_scale.plot([xk, xk], [y_bar - 0.022, y_bar + h_bar + 0.022], color="#0F172A", lw=0.7, zorder=6)

    mid_val = skala_km / 2.0
    mid_str = fmt_id(mid_val, 1 if (mid_val % 1 != 0) else 0)
    end_str = f"{fmt_id(skala_km, 1 if skala_km < 1 else 0)} km"
    ax_scale.text(x0, y_bar + h_bar + 0.045, "0", ha="center", va="bottom", fontsize=5.9, color="#111827")
    ax_scale.text(x0 + w_bar * 0.5, y_bar + h_bar + 0.045, mid_str, ha="center", va="bottom", fontsize=5.9, color="#111827")
    ax_scale.text(x0 + w_bar, y_bar + h_bar + 0.045, end_str, ha="center", va="bottom", fontsize=5.9, fontweight="bold", color="#111827")

    # Rasio skala numerik
    ax_scale.plot([0.08, 0.92], [0.215, 0.215], color="#CBD5E1", lw=0.65)
    rasio_str = _hitung_skala_rasio(view_bounds, main_rect[2] * figsize[0])
    ax_scale.text(0.5, 0.105, f"Skala: {rasio_str}", ha="center", va="center", fontsize=6.8, fontweight="bold", color="#0F172A")

    # 3. Kotak Mini Map / Inset
    ax_mini = fig.add_axes([rx, 0.422, rw, 0.160])
    _gambar_inset_mini_map(ax_mini, view_bounds, gdf_roi=gdf_roi if tampilkan_polygon_shp else None)

    # 4. Kotak Keterangan / Legenda
    ax_leg = fig.add_axes([rx, 0.052, rw, 0.358])
    _style_panel_box(ax_leg, lw=1.25)
    ax_leg.set_xlim(0, 1)
    ax_leg.set_ylim(0, 1)
    ax_leg.add_patch(Rectangle((0.0, 0.91), 1.0, 0.09, facecolor="#F1F5F9", edgecolor="none", zorder=1))
    ax_leg.plot([0.0, 1.0], [0.91, 0.91], color="#CBD5E1", lw=0.7, zorder=2)
    ax_leg.text(0.06, 0.955, "Keterangan", ha="left", va="center", fontsize=7.4, fontweight="bold", color="#0F172A", zorder=3)

    handles = list(legend_items or [])
    if tampilkan_polygon_shp and HAS_GPD and gdf_roi is not None and not getattr(gdf_roi, "empty", True):
        handles.append(Line2D([0], [0], color="#FACC15", lw=2.2, label="Batas Tapak Proyek (SHP)"))
    if tampilkan_target:
        handles.append(Line2D([0], [0], marker="o", color="w", markerfacecolor="#EF4444", markersize=6.5, label="Sampel Float"))
        handles.append(Line2D([0], [0], marker="D", color="w", markerfacecolor="#10B981", markeredgecolor="#0F172A", markersize=6.5, label="Target Singkapan"))

    if handles:
        ax_leg.legend(
            handles=handles[:10],
            loc="upper left",
            bbox_to_anchor=(0.03, 0.89),
            frameon=False,
            fontsize=6.4,
            handlelength=1.8,
            labelspacing=0.55,
            borderaxespad=0.2,
        )

    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi, bbox_inches="tight", pad_inches=0.06, facecolor="#FFFFFF")
    plt.close(fig)
    buf.seek(0)
    return buf.getvalue()


def _konfigurasi_layer_peta(pilihan_peta, rasters):
    r = rasters or {}
    if pilihan_peta.startswith("1b."):
        arr = r.get("geo")
        cmap = ListedColormap(["#2ECC71", "#E67E22", "#EF4444", "#FACC15"])
        norm = BoundaryNorm([0.5, 1.5, 2.5, 3.5, 4.5], cmap.N)
        items = [
            mpatches.Patch(color="#2ECC71", label="Batuan Intrusif"),
            mpatches.Patch(color="#E67E22", label="Batuan Vulkanik"),
            mpatches.Patch(color="#EF4444", label="Zona Alterasi"),
            mpatches.Patch(color="#FACC15", label="Aluvial / Kuarter"),
        ]
        return arr, cmap, norm, items
    if pilihan_peta.startswith("2."):
        arr = r.get("struct")
        cmap = plt.get_cmap("inferno")
        norm = matplotlib.colors.Normalize(vmin=0, vmax=1)
        items = [mpatches.Patch(color=cmap(0.85), label="Intensitas Sesar Tinggi"), mpatches.Patch(color=cmap(0.25), label="Intensitas Sesar Rendah")]
        return arr, cmap, norm, items
    if pilihan_peta.startswith("3."):
        arr = r.get("history")
        cmap = plt.get_cmap("viridis")
        norm = matplotlib.colors.Normalize(vmin=0, vmax=1)
        items = [mpatches.Patch(color=cmap(0.85), label="Batuan Tua Terdislokasi"), mpatches.Patch(color=cmap(0.25), label="Penutup Muda")]
        return arr, cmap, norm, items
    if pilihan_peta.startswith("4."):
        arr = r.get("iron")
        cmap = plt.get_cmap("YlOrRd")
        norm = matplotlib.colors.Normalize(vmin=0, vmax=1)
        items = [mpatches.Patch(color=cmap(0.85), label="Anomali Gossan Tinggi")]
        return arr, cmap, norm, items
    if pilihan_peta.startswith("5."):
        arr = r.get("clay")
        cmap = plt.get_cmap("YlGnBu")
        norm = matplotlib.colors.Normalize(vmin=0, vmax=1)
        items = [mpatches.Patch(color=cmap(0.85), label="Alterasi Argilik Tinggi")]
        return arr, cmap, norm, items
    if pilihan_peta.startswith("6."):
        arr = r.get("silica")
        cmap = plt.get_cmap("plasma")
        norm = matplotlib.colors.Normalize(vmin=0, vmax=1)
        items = [mpatches.Patch(color=cmap(0.85), label="Silika / Kuarsa Tinggi")]
        return arr, cmap, norm, items
    if pilihan_peta.startswith("7."):
        arr = r.get("soil")
        cmap = plt.get_cmap("YlOrBr")
        norm = matplotlib.colors.Normalize(vmin=0, vmax=1)
        items = [mpatches.Patch(color=cmap(0.85), label="Saprolit / Lempung Tebal")]
        return arr, cmap, norm, items
    if pilihan_peta.startswith("8."):
        arr = r.get("spi")
        cmap = plt.get_cmap("Blues")
        norm = matplotlib.colors.Normalize(vmin=0, vmax=1)
        items = [mpatches.Patch(color=cmap(0.85), label="Jebakan Aluvial (SPI Tinggi)")]
        return arr, cmap, norm, items
    if pilihan_peta.startswith("9."):
        arr = r.get("dem")
        vmin = float(np.nanmin(arr)) if arr is not None and getattr(arr, "size", 0) else 0.0
        vmax = float(np.nanmax(arr)) if arr is not None and getattr(arr, "size", 0) else 100.0
        cmap = plt.get_cmap("terrain")
        norm = matplotlib.colors.Normalize(vmin=vmin, vmax=max(vmax, vmin + 1.0))
        items = [mpatches.Patch(color=cmap(0.85), label="Elevasi Tinggi"), mpatches.Patch(color=cmap(0.25), label="Lembah / Elevasi Rendah")]
        return arr, cmap, norm, items

    arr = r.get("mpi")
    cmap = plt.get_cmap("turbo")
    norm = matplotlib.colors.Normalize(vmin=0, vmax=1)
    items = [
        mpatches.Patch(color=cmap(0.92), label="Sangat Tinggi (MPI > 0,75)"),
        mpatches.Patch(color=cmap(0.68), label="Tinggi (0,55–0,75)"),
        mpatches.Patch(color=cmap(0.42), label="Sedang (0,35–0,55)"),
        mpatches.Patch(color=cmap(0.15), label="Rendah (< 0,35)"),
    ]
    return arr, cmap, norm, items


def _png_ke_pdf_bytes(png_bytes):
    from PIL import Image
    img = Image.open(io.BytesIO(png_bytes)).convert("RGB")
    buf = io.BytesIO()
    img.save(buf, format="PDF", resolution=200.0)
    buf.seek(0)
    return buf.getvalue()


def render_peta_pilihan(
    pilihan_peta,
    nama_proyek,
    bounds,
    rasters,
    df_float=None,
    df_outcrop=None,
    df_recon=None,
    df_trap=None,
    jaringan_alur_dem=None,
    jaringan_osm=None,
    jalur_lacak=None,
    gdf_roi=None,
    tampilkan_target=True,
    tampilkan_polygon_shp=True,
    format_file="png",
    dpi=200,
    judul_project=None,
    nama_peta=None,
    alamat_lengkap=None,
):
    arr, cmap, norm, items = _konfigurasi_layer_peta(pilihan_peta, rasters)
    png_bytes = _susun_layout_kartografi(
        pilihan_peta=pilihan_peta,
        nama_proyek=nama_proyek,
        bounds=bounds,
        arr=arr,
        cmap=cmap,
        norm=norm,
        legend_items=items,
        df_float=df_float,
        df_outcrop=df_outcrop,
        df_recon=df_recon,
        df_trap=df_trap,
        jaringan_alur_dem=jaringan_alur_dem,
        jaringan_osm=jaringan_osm,
        jalur_lacak=jalur_lacak,
        gdf_roi=gdf_roi,
        tampilkan_target=tampilkan_target,
        tampilkan_polygon_shp=tampilkan_polygon_shp,
        judul_project=judul_project,
        nama_peta=nama_peta,
        alamat_lengkap=alamat_lengkap,
        dpi=dpi,
    )
    if str(format_file).lower() == "pdf":
        return _png_ke_pdf_bytes(png_bytes)
    return png_bytes


def ekspor_semua_peta_zip(
    nama_proyek,
    bounds,
    rasters,
    df_float=None,
    df_outcrop=None,
    df_recon=None,
    df_trap=None,
    jaringan_alur_dem=None,
    jaringan_osm=None,
    jalur_lacak=None,
    gdf_roi=None,
    tampilkan_target=True,
    tampilkan_polygon_shp=True,
    dpi=200,
    judul_project=None,
    alamat_lengkap=None,
):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for idx, pilihan in enumerate(DAFTAR_PILIHAN_PETA, start=1):
            slug = re.sub(r"[^A-Za-z0-9_-]+", "_", pilihan).strip("_")
            png_bytes = render_peta_pilihan(
                pilihan_peta=pilihan,
                nama_proyek=nama_proyek,
                bounds=bounds,
                rasters=rasters,
                df_float=df_float,
                df_outcrop=df_outcrop,
                df_recon=df_recon,
                df_trap=df_trap,
                jaringan_alur_dem=jaringan_alur_dem,
                jaringan_osm=jaringan_osm,
                jalur_lacak=jalur_lacak,
                gdf_roi=gdf_roi,
                tampilkan_target=tampilkan_target,
                tampilkan_polygon_shp=tampilkan_polygon_shp,
                format_file="png",
                dpi=dpi,
                judul_project=judul_project,
                nama_peta=pilihan,
                alamat_lengkap=alamat_lengkap,
            )
            zf.writestr(f"{idx:02d}_{slug}.png", png_bytes)
    buf.seek(0)
    return buf.getvalue()
