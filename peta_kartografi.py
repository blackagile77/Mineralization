import io
import json
import math
import os
import zipfile
import textwrap
import urllib.parse
import urllib.request
import numpy as np
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.cm import ScalarMappable
from matplotlib.colors import ListedColormap, LinearSegmentedColormap, Normalize
from matplotlib.patches import Polygon, Rectangle
from matplotlib.ticker import FuncFormatter
from PIL import Image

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
    "13. Peta Kawasan Hutan",
    "14. Peta Kawasan Lain di Sekitar",
    "15. Peta PIAPS",
    "16. Peta PIPPIB",
    "17. Peta PPTPKH",
    "18. Peta RTRW",
]

KEY_MAP_REGULASI = {
    "13": "kawasan_hutan",
    "14": "kawasan_lain",
    "15": "piaps",
    "16": "pippib",
    "17": "pptpkh",
    "18": "rtrw",
}

FALLBACK_KEY_REGULASI = {
    "13": "geo",
    "14": "geo",
    "15": "history",
    "16": "struct",
    "17": "soil",
    "18": "geo",
}

CMAP_MAP_REGULASI = {
    "13": "Set1",
    "14": "Pastel1",
    "15": "PuBuGn",
    "16": "OrRd",
    "17": "YlGnBu",
    "18": "tab20",
}

WARNA_KAWASAN_HUTAN = {
    "hl": "#2e7d32",      # Hutan Lindung
    "hpt": "#8bc34a",     # Hutan Produksi Terbatas
    "hp": "#c0ca33",      # Hutan Produksi Tetap
    "hpk": "#dce775",     # Hutan Produksi Konversi
    "ca": "#6a1b9a",      # Cagar Alam
    "sm": "#8e24aa",      # Suaka Margasatwa
    "tn": "#4a148c",      # Taman Nasional
    "twa": "#ab47bc",     # Taman Wisata Alam
    "apl": "#f5f5f5",     # Areal Penggunaan Lain
}

PALET_REGULASI_LIST = {
    "13": ListedColormap(["#2e7d32", "#8bc34a", "#c0ca33", "#6a1b9a", "#f5f5f5"]),
    "14": ListedColormap(["#f5f5f5", "#e0e0e0", "#bcaaa4", "#90a4ae"]),
    "15": ListedColormap(["#0288d1", "#81d4fa", "#e1f5fe"]),
    "16": ListedColormap(["#d84315", "#ff8a65", "#fbe9e7"]),
    "17": ListedColormap(["#6a1b9a", "#ba68c8", "#f3e5f5"]),
    "18": ListedColormap(["#fbc02d", "#66bb6a", "#29b6f6", "#ef5350", "#8d6e63"]),
}

LEGENDA_REGULASI = {
    "13": [
        {"kind": "patch", "color": "#2e7d32", "label": "Hutan Lindung (HL)"},
        {"kind": "patch", "color": "#8bc34a", "label": "Hutan Produksi Terbatas (HPT)"},
        {"kind": "patch", "color": "#c0ca33", "label": "Hutan Produksi (HP/HPK)"},
        {"kind": "patch", "color": "#6a1b9a", "label": "Kawasan Konservasi"},
        {"kind": "patch", "color": "#f5f5f5", "label": "APL / Luar Kawasan"},
    ],
    "14": [
        {"kind": "patch", "color": "#f5f5f5", "label": "APL / Area Sekitar"},
        {"kind": "patch", "color": "#e0e0e0", "label": "Tutupan / Penggunaan Lain"},
        {"kind": "patch", "color": "#bcaaa4", "label": "Zona Penyangga"},
    ],
    "15": [
        {"kind": "patch", "color": "#0288d1", "label": "Indikasi PIAPS"},
        {"kind": "patch", "color": "#81d4fa", "label": "Zona Terkait PIAPS"},
        {"kind": "patch", "color": "#e1f5fe", "label": "Non-PIAPS / Buffer"},
    ],
    "16": [
        {"kind": "patch", "color": "#d84315", "label": "Indikasi PIPPIB"},
        {"kind": "patch", "color": "#ff8a65", "label": "Revisi / Penyesuaian"},
        {"kind": "patch", "color": "#fbe9e7", "label": "Luar PIPPIB"},
    ],
    "17": [
        {"kind": "patch", "color": "#6a1b9a", "label": "Usulan / Kawasan PPTPKH"},
        {"kind": "patch", "color": "#ba68c8", "label": "Pertimbangan Teknis"},
        {"kind": "patch", "color": "#f3e5f5", "label": "Zona Penyangga"},
    ],
    "18": [
        {"kind": "patch", "color": "#fbc02d", "label": "Kawasan Budidaya / RTRW"},
        {"kind": "patch", "color": "#66bb6a", "label": "Kawasan Lindung / RTRW"},
        {"kind": "patch", "color": "#29b6f6", "label": "Badan Air / Sempadan"},
        {"kind": "patch", "color": "#ef5350", "label": "Zona Khusus / KSN"},
    ],
}

_CACHE_ALAMAT_SHP = {}
_CACHE_BATAS_ADMIN = {}
_CACHE_BATAS_LOKAL = None
_CACHE_SATELIT_INSET = {}

# Perkiraan kotak batas administrasi Provinsi Gorontalo (fallback bila ROI berada di Gorontalo)
_BBOX_PROV_GORONTALO = (121.05, 123.55, 0.28, 1.08)

# Koordinat perkiraan pusat daratan kabupaten/kota di Provinsi Gorontalo (fallback label)
_LABEL_KAB_GORONTALO = [
    (121.48, 0.56, "POHUWATO"),
    (122.02, 0.55, "BOALEMO"),
    (122.42, 0.85, "GORONTALO UTARA"),
    (122.72, 0.65, "PROV. GORONTALO"),
    (123.06, 0.54, "KOTA GTLO"),
    (123.25, 0.72, "BONE BOLANGO"),
]


def _normalize_bounds(bounds):
    if hasattr(bounds, "left"):
        return float(bounds.left), float(bounds.right), float(bounds.bottom), float(bounds.top)
    left, right, bottom, top = [float(x) for x in bounds]
    return left, right, bottom, top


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


def _normalisasi_digambar_oleh(digambar_oleh):
    teks = " ".join(str(digambar_oleh or "").split()).strip()
    if not teks:
        return "Tim Geologi / Sistem Otomatis"
    low = teks.lower()
    if low.startswith("digambar oleh:"):
        teks = teks.split(":", 1)[1].strip()
    return teks or "Tim Geologi / Sistem Otomatis"


def _format_alamat_ala_gmaps(addr: dict, display_name: str = "") -> str:
    if not isinstance(addr, dict):
        return " ".join(str(display_name or "").split()).strip()
    desa = (
        addr.get("village")
        or addr.get("hamlet")
        or addr.get("suburb")
        or addr.get("neighbourhood")
        or ""
    )
    kec = (
        addr.get("district")
        or addr.get("subdistrict")
        or addr.get("city_district")
        or addr.get("county")
        or ""
    )
    kab = addr.get("city") or addr.get("regency") or addr.get("state_district") or ""
    prov = addr.get("state") or ""
    negara = addr.get("country") or "Indonesia"

    parts = []
    if desa:
        parts.append(str(desa).strip())
    if kec:
        k_str = str(kec).strip()
        parts.append(k_str if k_str.lower().startswith(("kec.", "kecamatan")) else f"Kec. {k_str}")
    if kab:
        parts.append(str(kab).strip())
    if prov:
        parts.append(str(prov).strip())
    if negara:
        parts.append(str(negara).strip())

    hasil = ", ".join(dict.fromkeys(p for p in parts if p))
    return hasil or " ".join(str(display_name or "").split()).strip()


def _ambil_alamat_atribut_shp(gdf_roi):
    if gdf_roi is None or getattr(gdf_roi, "empty", True):
        return ""
    kandidat = [
        "desa", "kelurahan", "desa_kel", "kecamatan", "distrik",
        "kabupaten", "kab_kota", "kota", "provinsi", "propinsi", "alamat", "lokasi",
    ]
    cols_map = {str(c).lower(): c for c in gdf_roi.columns}
    bagian = []
    for k in kandidat:
        if k in cols_map:
            vals = gdf_roi[cols_map[k]].dropna().astype(str).str.strip()
            vals = [v for v in vals.unique() if v and v.lower() not in ("nan", "none", "-")]
            if vals:
                bagian.append(", ".join(vals[:2]))
    return ", ".join(dict.fromkeys(bagian))


def _resolve_alamat_otomatis_shp(nama_proyek, bounds, gdf_roi=None, alamat_lengkap=None):
    explicit = " ".join(str(alamat_lengkap or "").split()).strip()
    if explicit:
        return explicit

    atribut = _ambil_alamat_atribut_shp(gdf_roi)
    if atribut:
        return atribut

    left, right, bottom, top = _normalize_bounds(bounds)
    titik = []
    if gdf_roi is not None and not getattr(gdf_roi, "empty", True):
        try:
            geom = gdf_roi.geometry.unary_union
            for pt in (geom.representative_point(), geom.centroid):
                if pt is not None and np.isfinite(pt.x) and np.isfinite(pt.y):
                    titik.append((float(pt.x), float(pt.y)))
        except Exception:
            pass
    titik.append((0.5 * (left + right), 0.5 * (bottom + top)))

    for lon_c, lat_c in titik:
        key = f"{round(lat_c, 3)}_{round(lon_c, 3)}"
        if key in _CACHE_ALAMAT_SHP:
            return _CACHE_ALAMAT_SHP[key]

        try:
            url_nom = (
                "https://nominatim.openstreetmap.org/reverse?"
                + urllib.parse.urlencode({
                    "lat": round(lat_c, 4),
                    "lon": round(lon_c, 4),
                    "format": "jsonv2",
                    "zoom": 10,
                    "addressdetails": 1,
                    "accept-language": "id",
                })
            )
            req = urllib.request.Request(
                url_nom,
                headers={"User-Agent": "GeoProspectKartografi/1.0 (contact@example.com)"},
            )
            with urllib.request.urlopen(req, timeout=3.5) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            alamat = _format_alamat_ala_gmaps(data.get("address") or {}, data.get("display_name") or "")
            if alamat:
                _CACHE_ALAMAT_SHP[key] = alamat
                return alamat
        except Exception:
            pass

        try:
            url_pho = (
                "https://photon.komoot.io/reverse?"
                + urllib.parse.urlencode({"lat": round(lat_c, 4), "lon": round(lon_c, 4)})
            )
            req = urllib.request.Request(url_pho, headers={"User-Agent": "GeoProspectKartografi/1.0"})
            with urllib.request.urlopen(req, timeout=3.5) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            feats = data.get("features") or []
            if feats:
                props = (feats[0] or {}).get("properties") or {}
                addr_p = {
                    "village": props.get("name") or props.get("locality"),
                    "district": props.get("district"),
                    "city": props.get("city") or props.get("county"),
                    "state": props.get("state"),
                    "country": props.get("country") or "Indonesia",
                }
                alamat = _format_alamat_ala_gmaps(addr_p)
                if alamat:
                    _CACHE_ALAMAT_SHP[key] = alamat
                    return alamat
        except Exception:
            pass

    lon_u, lat_u = titik[0]
    fallback = f"Blok {nama_proyek} ({format_dms(lat_u, True, False)}, {format_dms(lon_u, False, False)})"
    _CACHE_ALAMAT_SHP[f"{round(lat_u, 3)}_{round(lon_u, 3)}"] = fallback
    return fallback


def _ada_data_survei(
    df_float=None, df_outcrop=None, df_recon=None, df_trap=None, jalur_lacak=None
):
    for df in (df_float, df_outcrop, df_recon, df_trap):
        if df is not None and not getattr(df, "empty", True):
            return True
    if jalur_lacak:
        return True
    return False


def _daftar_sumber_peta(
    kode,
    gdf_roi=None,
    tampilkan_polygon_shp=True,
    ada_survei=False,
    jaringan_osm=None,
):
    """Menyusun daftar sumber peta (1 nama per baris) secara kondisional."""
    if kode in KEY_MAP_REGULASI:
        sumber = [
            "KLHK / Web SIGAP",
            "BIG RBI & DEMNAS",
            "Esri World Imagery",
        ]
        if kode == "18":
            sumber.insert(1, "ATR/BPN RTRW & GISTARU")
    else:
        sumber = [
            "BIG RBI & DEMNAS",
            "ESA Sentinel-1 SAR (GEE)",
            "ESA Sentinel-2 MSI (GEE)",
            "USGS Landsat 8/9 OLI-TIRS",
            "Esri World Imagery",
        ]
        if kode in ("3", "4"):
            sumber.insert(1, "ESDM Geologi Indonesia")
        elif kode == "10":
            sumber.append("ISRIC SoilGrids")

    if jaringan_osm and (jaringan_osm.get("jalan_utama_lon") or jaringan_osm.get("jalan_lon")):
        sumber.append("OpenStreetMap (OSM)")

    if tampilkan_polygon_shp and gdf_roi is not None and not getattr(gdf_roi, "empty", True):
        sumber.append("Polygon SHP Proyek")

    if ada_survei:
        sumber.append("Survei Lapangan (GPS/Sampel)")

    return sumber[:7]


def _ekstrak_rings_geojson(geom):
    if not isinstance(geom, dict):
        return []
    gtype = geom.get("type")
    coords = geom.get("coordinates") or []
    rings = []
    if gtype == "Polygon":
        if coords:
            rings.append([(float(x), float(y)) for x, y in coords[0] if len((x, y)) == 2])
    elif gtype == "MultiPolygon":
        for poly in coords:
            if poly:
                rings.append([(float(x), float(y)) for x, y in poly[0] if len((x, y)) == 2])
    return [r for r in rings if len(r) >= 3]


def _ring_memuat_atau_dekat_kotak(ring, x0, x1, y0, y1, cx, cy, margin_deg=0.12):
    arr = np.asarray(ring, dtype=np.float64)
    if arr.ndim != 2 or len(arr) < 3:
        return False
    rx0, rx1 = float(np.min(arr[:, 0])), float(np.max(arr[:, 0]))
    ry0, ry1 = float(np.min(arr[:, 1])), float(np.max(arr[:, 1]))
    overlap = not (rx1 < x0 - margin_deg or rx0 > x1 + margin_deg or ry1 < y0 - margin_deg or ry0 > y1 + margin_deg)
    if not overlap:
        return False
    inside = False
    n = len(arr)
    for i in range(n):
        x_a, y_a = arr[i, 0], arr[i, 1]
        x_b, y_b = arr[(i + 1) % n, 0], arr[(i + 1) % n, 1]
        if ((y_a > cy) != (y_b > cy)) and (cx < (x_b - x_a) * (cy - y_a) / ((y_b - y_a) or 1e-12) + x_a):
            inside = not inside
    return inside or (rx0 <= cx <= rx1 and ry0 <= cy <= ry1)


def _ambil_batas_lokal():
    global _CACHE_BATAS_LOKAL
    if _CACHE_BATAS_LOKAL is not None:
        return _CACHE_BATAS_LOKAL

    kandidat_file = [
        "data/batas_inset_gorontalo.geojson",
        "data/batas_admin.geojson",
        "assets/batas_inset.geojson",
        "batas_inset_gorontalo.geojson",
    ]
    for path in kandidat_file:
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    gj = json.load(f)
                polys = []
                for feat in (gj.get("features") or []):
                    props = feat.get("properties") or {}
                    nama = str(props.get("name") or props.get("NAMOBJ") or props.get("kab_kota") or "").strip()
                    rings = _ekstrak_rings_geojson(feat.get("geometry"))
                    if rings:
                        polys.append((nama, rings))
                if polys:
                    _CACHE_BATAS_LOKAL = polys
                    return polys
            except Exception:
                continue

    _CACHE_BATAS_LOKAL = []
    return []


def _ambil_batas_admin_provinsi(bbox, admin_levels="5|6"):
    w, e, s, n = [float(v) for v in bbox]
    key = f"prov_{round(w,2)}_{round(e,2)}_{round(s,2)}_{round(n,2)}_{admin_levels}"
    if key in _CACHE_BATAS_ADMIN:
        return _CACHE_BATAS_ADMIN[key]

    query = (
        "[out:json][timeout:8];"
        f'(relation["boundary"="administrative"]["admin_level"~"^({admin_levels})$"]({s},{w},{n},{e}););'
        "out geom;"
    )
    try:
        req = urllib.request.Request(
            "https://overpass-api.de/api/interpreter",
            data=urllib.parse.urlencode({"data": query}).encode("utf-8"),
            headers={"User-Agent": "GeoProspectKartografi/1.0"},
        )
        with urllib.request.urlopen(req, timeout=6.0) as resp:
            data = json.loads(resp.read().decode("utf-8"))

        polys = []
        for el in (data.get("elements") or []):
            tags = el.get("tags") or {}
            nama = str(tags.get("name") or "").strip()
            lvl = str(tags.get("admin_level") or "")
            coords = []
            for mem in (el.get("members") or []):
                if mem.get("role") in ("outer", "") and mem.get("geometry"):
                    ring = [(pt["lon"], pt["lat"]) for pt in mem["geometry"] if "lon" in pt and "lat" in pt]
                    if len(ring) >= 3:
                        coords.append(ring)
            if coords:
                polys.append((nama, lvl, coords))
        if polys:
            _CACHE_BATAS_ADMIN[key] = polys
            return polys
    except Exception:
        pass

    _CACHE_BATAS_ADMIN[key] = []
    return []


def _lonlat_to_tile(lon, lat, z):
    lat_c = max(min(lat, 85.05112878), -85.05112878)
    n = 2.0 ** z
    xtile = (lon + 180.0) / 360.0 * n
    lat_rad = math.radians(lat_c)
    ytile = (1.0 - math.asinh(math.tan(lat_rad)) / math.pi) / 2.0 * n
    return xtile, ytile


def _ambil_basemap_satelit_inset(ix0, ix1, iy0, iy1, zoom=7):
    key = f"{zoom}_{round(ix0, 2)}_{round(ix1, 2)}_{round(iy0, 2)}_{round(iy1, 2)}"
    if key in _CACHE_SATELIT_INSET:
        return _CACHE_SATELIT_INSET[key]

    x_min_f, y_max_f = _lonlat_to_tile(ix0, iy0, zoom)
    x_max_f, y_min_f = _lonlat_to_tile(ix1, iy1, zoom)

    x0 = int(math.floor(x_min_f))
    x1 = int(math.floor(x_max_f))
    y0 = int(math.floor(y_min_f))
    y1 = int(math.floor(y_max_f))

    if (x1 - x0 + 1) > 8 or (y1 - y0 + 1) > 8:
        zoom = max(6, zoom - 1)
        x_min_f, y_max_f = _lonlat_to_tile(ix0, iy0, zoom)
        x_max_f, y_min_f = _lonlat_to_tile(ix1, iy1, zoom)
        x0, x1 = int(math.floor(x_min_f)), int(math.floor(x_max_f))
        y0, y1 = int(math.floor(y_min_f)), int(math.floor(y_max_f))

    cols = x1 - x0 + 1
    rows = y1 - y0 + 1
    tile_sz = 256
    canvas = Image.new("RGB", (cols * tile_sz, rows * tile_sz), (200, 215, 226))
    berhasil = 0

    for ty in range(y0, y1 + 1):
        for tx in range(x0, x1 + 1):
            url = f"https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{zoom}/{ty}/{tx}"
            try:
                req = urllib.request.Request(url, headers={"User-Agent": "GeoProspectKartografi/1.0"})
                with urllib.request.urlopen(req, timeout=3.5) as resp:
                    im = Image.open(io.BytesIO(resp.read())).convert("RGB")
                canvas.paste(im, ((tx - x0) * tile_sz, (ty - y0) * tile_sz))
                berhasil += 1
            except Exception:
                continue

    if berhasil == 0:
        _CACHE_SATELIT_INSET[key] = None
        return None

    px0 = int(round((x_min_f - x0) * tile_sz))
    px1 = int(round((x_max_f - x0) * tile_sz))
    py0 = int(round((y_min_f - y0) * tile_sz))
    py1 = int(round((y_max_f - y0) * tile_sz))

    px0 = max(0, min(px0, canvas.width - 1))
    px1 = max(px0 + 1, min(px1, canvas.width))
    py0 = max(0, min(py0, canvas.height - 1))
    py1 = max(py0 + 1, min(py1, canvas.height))

    cropped = canvas.crop((px0, py0, px1, py1)).resize((640, 360), Image.Resampling.BILINEAR)
    arr = np.asarray(cropped, dtype=np.uint8)
    _CACHE_SATELIT_INSET[key] = arr
    return arr


def _mask_daratan_dari_satelit(sat_arr):
    if sat_arr is None:
        return None
    f = sat_arr.astype(np.float32) / 255.0
    r, g, b = f[:, :, 0], f[:, :, 1], f[:, :, 2]
    is_sea = (b > r + 0.04) & (b > g - 0.02) & (r < 0.42)
    return ~is_sea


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


def _minmax_aman(arr, default_min=0.0, default_max=1.0):
    a = _as_float_2d(arr)
    valid = a[np.isfinite(a)]
    if valid.size == 0:
        return float(default_min), float(default_max)
    vmin = float(np.percentile(valid, 2))
    vmax = float(np.percentile(valid, 98))
    if not np.isfinite(vmin) or not np.isfinite(vmax) or abs(vmax - vmin) < 1e-9:
        vmin = float(np.min(valid))
        vmax = float(np.max(valid))
    if abs(vmax - vmin) < 1e-9:
        vmax = vmin + 1.0
    return vmin, vmax


def _siapkan_raster_transparan(arr, cmap_obj):
    masked = np.ma.masked_invalid(_as_float_2d(arr))
    cmap_copy = cmap_obj.copy() if hasattr(cmap_obj, "copy") else plt.get_cmap(cmap_obj).copy()
    cmap_copy.set_bad(alpha=0.0)
    return masked, cmap_copy


def _gambar_raster_penuh_main(ax, arr, bounds, cmap, vmin=None, vmax=None, zorder=1):
    left, right, bottom, top = _normalize_bounds(bounds)
    m_base, cm_base = _siapkan_raster_transparan(arr, cmap)
    ax.imshow(
        m_base, extent=[left, right, bottom, top],
        cmap=cm_base, vmin=vmin, vmax=vmax, origin="upper", aspect="auto", zorder=zorder
    )
    ax.set_xlim(left, right)
    ax.set_ylim(bottom, top)


def _hitung_skala_rasio(view_bounds, axes_width_inch):
    left, right, bottom, top = _normalize_bounds(view_bounds)
    lat_mid = 0.5 * (bottom + top)
    meters_per_deg = 111319.5 * max(np.cos(np.radians(lat_mid)), 1e-3)
    width_m = abs(right - left) * meters_per_deg
    axes_m = max(axes_width_inch * 0.0254, 1e-5)
    denom = max(1000.0, round((width_m / axes_m) / 1000.0) * 1000.0)
    return f"1:{fmt_id(denom, 0)}"


def _get_renderer(fig):
    if hasattr(fig.canvas, "get_renderer"):
        return fig.canvas.get_renderer()
    fig.canvas.draw()
    return fig.canvas.get_renderer() if hasattr(fig.canvas, "get_renderer") else None


def _fit_text_in_box(
    fig, ax, text, x, y, box_w_axes, box_h_axes,
    max_fontsize=8.2, min_fontsize=4.2, max_lines=4,
    fontweight="normal", color="#111827", ha="center", va="center",
    linespacing=1.12, uppercase=False, pad_ratio=0.92
):
    raw = " ".join(str(text or "").split()) if "\n" not in str(text or "") else "\n".join(" ".join(ln.split()) for ln in str(text).splitlines())
    if not raw.strip():
        return
    if uppercase:
        raw = raw.upper()

    ax_pos = ax.get_position()
    fig_w, fig_h = fig.get_size_inches()
    box_w_px = max(ax_pos.width * box_w_axes * fig_w * fig.dpi * pad_ratio, 10.0)
    box_h_px = max(ax_pos.height * box_h_axes * fig_h * fig.dpi * pad_ratio, 8.0)
    renderer = _get_renderer(fig)

    best_lines = raw.splitlines()
    best_fs = min_fontsize

    steps = int(max((max_fontsize - min_fontsize) * 4 + 1, 2))
    for fs in np.linspace(max_fontsize, min_fontsize, steps):
        avg_char_px = max(fs * fig.dpi / 72.0 * (0.60 if uppercase else 0.52), 2.4)
        wrap_width = max(int(box_w_px / avg_char_px), 14)
        lines = []
        for para in raw.splitlines():
            wrapped = textwrap.wrap(para, width=wrap_width) or [para]
            lines.extend(wrapped)
        if len(lines) > max_lines:
            lines = lines[:max_lines]
            lines[-1] = lines[-1][: max(len(lines[-1]) - 1, 1)].rstrip() + "…"

        txt_str = "\n".join(lines)
        if renderer is not None:
            t_tmp = ax.text(
                x, y, txt_str, fontsize=fs, fontweight=fontweight,
                ha=ha, va=va, linespacing=linespacing, alpha=0.0, clip_on=True
            )
            bb = t_tmp.get_window_extent(renderer=renderer)
            t_tmp.remove()
            if bb.width <= box_w_px and bb.height <= box_h_px:
                best_lines = lines
                best_fs = float(fs)
                break
        else:
            est_h = len(lines) * (fs * fig.dpi / 72.0) * linespacing
            if est_h <= box_h_px:
                best_lines = lines
                best_fs = float(fs)
                break
        best_lines = lines
        best_fs = float(fs)

    ax.text(
        x, y, "\n".join(best_lines),
        fontsize=best_fs, fontweight=fontweight, color=color,
        ha=ha, va=va, linespacing=linespacing, clip_on=True
    )


def _gambar_digambar_oleh_adaptif(fig, ax_foot, nama_penulis, y_center=0.36, box_h_axes=0.66):
    bersih = _normalisasi_digambar_oleh(nama_penulis)
    ax_pos = ax_foot.get_position()
    fig_w, fig_h = fig.get_size_inches()
    box_w_px = max(ax_pos.width * 0.96 * fig_w * fig.dpi, 12.0)
    box_h_px = max(ax_pos.height * box_h_axes * fig_h * fig.dpi, 10.0)
    renderer = _get_renderer(fig)

    n = len(bersih)
    if n <= 8:
        max_fs, min_fs = 13.8, 8.5
    elif n <= 13:
        max_fs, min_fs = 12.2, 7.6
    elif n <= 20:
        max_fs, min_fs = 10.6, 6.8
    elif n <= 28:
        max_fs, min_fs = 9.0, 5.8
    else:
        max_fs, min_fs = 7.8, 5.0

    candidates = []
    if n <= 24:
        candidates.append([bersih])

    wrap_w = max(12, min(22, int(math.ceil(n / 1.7))))
    wrapped_2 = textwrap.wrap(bersih, width=wrap_w, break_long_words=True)
    if len(wrapped_2) >= 2:
        line1 = wrapped_2[0]
        line2 = " ".join(wrapped_2[1:])
        if len(line2) > 26:
            line2 = line2[:25].rstrip() + "…"
        candidates.append([line1, line2])

    if [bersih] not in candidates:
        candidates.append([bersih])

    best_str = bersih
    best_fs = min_fs
    found = False

    for lines in candidates:
        txt_cand = "\n".join(lines)
        linespacing = 1.02 if len(lines) == 2 else 1.0
        steps = int(max((max_fs - min_fs) * 5 + 1, 2))
        for fs in np.linspace(max_fs, min_fs, steps):
            if renderer is not None:
                t_tmp = ax_foot.text(
                    0.5, y_center, txt_cand,
                    fontsize=fs, fontweight="bold", fontfamily="DejaVu Sans",
                    ha="center", va="center", linespacing=linespacing, alpha=0.0, clip_on=False
                )
                bb = t_tmp.get_window_extent(renderer=renderer)
                t_tmp.remove()
                if bb.width <= box_w_px * 1.06 and bb.height <= box_h_px * 1.08:
                    best_str = txt_cand
                    best_fs = float(fs)
                    found = True
                    break
            else:
                est_w = len(max(lines, key=len)) * (fs * fig.dpi / 72.0) * 0.54
                est_h = len(lines) * (fs * fig.dpi / 72.0) * linespacing
                if est_w <= box_w_px and est_h <= box_h_px:
                    best_str = txt_cand
                    best_fs = float(fs)
                    found = True
                    break
        if found:
            break

    linespacing_final = 1.02 if "\n" in best_str else 1.0
    ax_foot.text(
        0.5, y_center, best_str,
        fontsize=best_fs, fontweight="bold", fontfamily="DejaVu Sans",
        color="#0f172a", ha="center", va="center",
        linespacing=linespacing_final, clip_on=True
    )


def _gambar_daftar_sumber_satu_baris(ax_src, items):
    """Menggambar daftar sumber peta: 1 nama per baris, jelas, tanpa tumpuk."""
    ax_src.set_xlim(0, 1)
    ax_src.set_ylim(0, 1)
    ax_src.text(
        0.045, 0.945, "SUMBER PETA",
        fontsize=7.6, fontweight="bold", fontfamily="DejaVu Sans",
        va="top", ha="left", color="#0f172a", clip_on=True
    )

    bersih = [" ".join(str(s).split()).strip() for s in (items or []) if str(s or "").strip()]
    if not bersih:
        return

    top_y = 0.79
    bot_y = 0.05
    step = (top_y - bot_y) / max(len(bersih), 1)
    fs = 7.1 if len(bersih) <= 5 else (6.6 if len(bersih) <= 6 else 6.2)

    for i, nama in enumerate(bersih):
        y = top_y - (i + 0.45) * step
        teks = f"{i + 1}. {nama}"
        if len(teks) > 36:
            teks = teks[:35].rstrip() + "…"
        ax_src.text(
            0.045, y, teks,
            fontsize=fs, fontweight="medium", fontfamily="DejaVu Sans",
            va="center", ha="left", color="#0f172a", clip_on=True
        )


def _render_metadata_blocks(fig, ax, blocks, pad_x=0.04, top_y=0.96, bot_y=0.04, gap=0.025):
    valid_blocks = [
        (str(lbl), " ".join(str(val or "").split()).strip(), opts)
        for lbl, val, opts in blocks
        if " ".join(str(val or "").split()).strip()
    ]
    if not valid_blocks:
        return

    avail_h = max(top_y - bot_y, 0.1)
    n = len(valid_blocks)
    total_gap = gap * max(n - 1, 0)
    base_h = (avail_h - total_gap) / n

    cur_y = top_y
    for idx, (lbl, val, opts) in enumerate(valid_blocks):
        y_bot = cur_y - base_h
        if idx > 0:
            ax.plot([pad_x, 1.0 - pad_x], [cur_y + gap * 0.5, cur_y + gap * 0.5], color="#cbd5e1", lw=0.6)

        lbl_h = min(0.065, base_h * 0.30)
        val_h = max(base_h - lbl_h, 0.04)
        ax.text(
            pad_x, cur_y - 0.01, lbl,
            fontsize=4.9, fontweight="bold", color="#64748b", ha="left", va="top", clip_on=True
        )
        _fit_text_in_box(
            fig, ax, val,
            x=0.5, y=y_bot + val_h * 0.52,
            box_w_axes=(1.0 - 2.0 * pad_x),
            box_h_axes=val_h * 0.92,
            max_fontsize=opts.get("max_fs", 7.2),
            min_fontsize=opts.get("min_fs", 4.1),
            max_lines=opts.get("max_lines", 3),
            fontweight=opts.get("weight", "normal"),
            color=opts.get("color", "#111827"),
            ha="center", va="center",
            linespacing=1.08,
            uppercase=opts.get("upper", False),
        )
        cur_y = y_bot - gap


def _gambar_kompas_dan_skala_estetik(ax_scale, view_bounds, rasio_str):
    ax_scale.set_xlim(0, 1)
    ax_scale.set_ylim(0, 1)

    cx_n = 0.50
    y_base = 0.67
    y_tip = 0.82
    half_w = 0.044

    ax_scale.plot([cx_n - 0.082, cx_n + 0.082], [y_base, y_base], color="#475569", lw=0.65, zorder=3)
    ax_scale.plot([cx_n, cx_n], [y_base - 0.028, y_tip], color="#111827", lw=0.7, zorder=3)

    ax_scale.add_patch(Polygon(
        [[cx_n, y_tip], [cx_n - half_w, y_base], [cx_n, y_base + 0.018]],
        closed=True, facecolor="#111827", edgecolor="#111827", lw=0.6, zorder=5
    ))
    ax_scale.add_patch(Polygon(
        [[cx_n, y_tip], [cx_n + half_w, y_base], [cx_n, y_base + 0.018]],
        closed=True, facecolor="#FFFFFF", edgecolor="#111827", lw=0.6, zorder=5
    ))
    ax_scale.text(cx_n, y_tip + 0.015, "N", ha="center", va="bottom", fontsize=7.0, fontweight="bold", color="#111827", zorder=6)

    vx0, vx1, vy0, vy1 = view_bounds
    lat_mid = 0.5 * (vy0 + vy1)
    km_per_deg = max(111.32 * np.cos(np.radians(lat_mid)), 1e-5)
    lebar_km = (vx1 - vx0) * km_per_deg
    skala_km = min([0.2, 0.5, 1, 2, 5, 10, 20], key=lambda k: abs(k - lebar_km * 0.35))

    x0, w_bar, y_bar, h_bar = 0.22, 0.56, 0.35, 0.062
    n_seg = 4
    seg_w = w_bar / n_seg
    for i in range(n_seg):
        ax_scale.add_patch(Rectangle(
            (x0 + i * seg_w, y_bar), seg_w, h_bar,
            facecolor=("#111827" if i % 2 == 0 else "#FFFFFF"),
            edgecolor="#111827", lw=0.65, zorder=5
        ))
    for i in range(n_seg + 1):
        xk = x0 + i * seg_w
        ax_scale.plot([xk, xk], [y_bar - 0.016, y_bar + h_bar + 0.016], color="#111827", lw=0.55, zorder=6)

    mid_val = skala_km / 2.0
    mid_str = fmt_id(mid_val, 1 if (mid_val % 1 != 0) else 0)
    end_str = f"{fmt_id(skala_km, 1 if skala_km < 1 else 0)} km"
    lbl_y = y_bar + h_bar + 0.036
    ax_scale.text(x0, lbl_y, "0", ha="center", va="bottom", fontsize=5.2, color="#111827")
    ax_scale.text(x0 + w_bar * 0.5, lbl_y, mid_str, ha="center", va="bottom", fontsize=5.2, color="#111827")
    ax_scale.text(x0 + w_bar, lbl_y, end_str, ha="center", va="bottom", fontsize=5.2, fontweight="bold", color="#111827")

    ax_scale.text(0.5, 0.14, f"Skala: {rasio_str}", ha="center", va="center", fontsize=6.4, fontweight="bold", color="#111827")


def _ekstrak_lineaments_aman(dem_arr, bounds, struct_arr=None):
    if dem_arr is None or not np.isfinite(dem_arr).any():
        return []
    left, right, bottom, top = _normalize_bounds(bounds)
    ext_or_b = bounds if hasattr(bounds, "left") else [left, bottom, right, top]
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
    tampilkan_target=True, mode_bintang=False, bounds=None, tampilkan_polygon_shp=True
):
    if tampilkan_polygon_shp and gdf_roi is not None and not getattr(gdf_roi, "empty", True):
        gdf_roi.boundary.plot(ax=ax, edgecolor="#111827", linewidth=1.6, zorder=8)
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
                marker="*", s=165, color="#dc2626", edgecolor="#111827", linewidth=0.75, zorder=14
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


def _format_graticule_main(ax, view_bounds, label_right=True, fontsize=6.8, keep_aspect=False):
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
    if keep_aspect:
        lat_mid = 0.5 * (vy0 + vy1)
        cos_lat = max(math.cos(math.radians(lat_mid)), 0.25)
        ax.set_aspect(1.0 / cos_lat, adjustable="box")
    else:
        ax.set_aspect("auto")
    ax.grid(True, linestyle="-", linewidth=0.5, alpha=0.36, color="#111827")
    for sp in ax.spines.values():
        sp.set_linewidth(1.5)
        sp.set_color("#111827")


def _style_panel_box(ax, lw=1.3, facecolor="#ffffff"):
    ax.set_xticks([])
    ax.set_yticks([])
    ax.set_xlabel("")
    ax.set_ylabel("")
    ax.set_facecolor(facecolor)
    for sp in ax.spines.values():
        sp.set_linewidth(lw)
        sp.set_color("#111827")


def _gambar_legenda_manual(ax, legend_items, colorbar_spec=None):
    """
    Menggambar kotak Keterangan dengan format 1 poin / 1 nama per baris,
    font diperbesar dan diperjelas, serta mini colorbar opsional di bagian atas.
    """
    _style_panel_box(ax, lw=1.3)
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.text(
        0.045, 0.955, "Keterangan",
        fontsize=8.4, fontweight="bold", fontfamily="DejaVu Sans",
        va="top", ha="left", color="#0f172a"
    )

    items = list(legend_items or [])
    has_cbar = isinstance(colorbar_spec, dict) and bool(colorbar_spec.get("colors"))

    if has_cbar:
        cbar_y0, cbar_h = 0.76, 0.068
        colors = colorbar_spec["colors"]
        cmap_bar = LinearSegmentedColormap.from_list("leg_cbar", colors, N=128)
        grad = np.linspace(0, 1, 128)[None, :]
        ax.imshow(grad, extent=[0.045, 0.955, cbar_y0, cbar_y0 + cbar_h], cmap=cmap_bar, aspect="auto", zorder=3)
        ax.add_patch(Rectangle((0.045, cbar_y0), 0.91, cbar_h, fill=False, edgecolor="#0f172a", lw=0.65, zorder=4))
        lbl_min = str(colorbar_spec.get("vmin_label", "Rendah"))
        lbl_max = str(colorbar_spec.get("vmax_label", "Tinggi"))
        lbl_mid = colorbar_spec.get("vmid_label")
        ax.text(0.045, cbar_y0 - 0.025, lbl_min, fontsize=5.8, fontfamily="DejaVu Sans", ha="left", va="top", color="#1e293b")
        if lbl_mid:
            ax.text(0.50, cbar_y0 - 0.025, str(lbl_mid), fontsize=5.8, fontfamily="DejaVu Sans", ha="center", va="top", color="#1e293b")
        ax.text(0.955, cbar_y0 - 0.025, lbl_max, fontsize=5.8, fontfamily="DejaVu Sans", ha="right", va="top", color="#1e293b")
        top_y = 0.645
        bot_y = 0.035
    else:
        top_y = 0.855
        bot_y = 0.035

    if not items:
        return

    max_items = 6 if has_cbar else 8
    shown = items[:max_items]
    avail = max(top_y - bot_y, 0.12)
    step = avail / max(len(shown), 1)
    fs = 7.5 if len(shown) <= 5 else (7.0 if len(shown) <= 7 else 6.6)

    for i, item in enumerate(shown):
        y = top_y - (i + 0.5) * step
        kind = item.get("kind", "patch")
        color = item.get("color", "#3b78b8")
        label = " ".join(str(item.get("label", "")).split()).strip()

        if kind == "star":
            ax.scatter([0.105], [y], marker="*", s=95, facecolor=color, edgecolor="#0f172a", lw=0.65, zorder=5)
        elif kind == "line":
            ls = item.get("linestyle", "-")
            ax.plot([0.045, 0.165], [y, y], color=color, lw=2.0, linestyle=ls, zorder=5)
        elif kind == "marker":
            mk = item.get("marker", "^")
            ec = item.get("edgecolor", "#0f172a")
            ax.scatter([0.105], [y], marker=mk, s=54, facecolor=color, edgecolor=ec, lw=0.65, zorder=5)
        else:
            sym_h = min(0.068, step * 0.56)
            ax.add_patch(Rectangle((0.045, y - sym_h * 0.5), 0.12, sym_h, facecolor=color, edgecolor="#0f172a", lw=0.65))

        ax.text(
            0.195, y, label,
            fontsize=fs, fontweight="medium", fontfamily="DejaVu Sans",
            va="center", ha="left", color="#0f172a", clip_on=True
        )


def _normalisasi_label_inset(nama_lbl: str, default_prov: str = "PROV. GORONTALO") -> str:
    bersih = " ".join(str(nama_lbl or "").split()).strip().upper()
    if not bersih:
        return default_prov
    if bersih in ("KAB. GORONTALO", "KABUPATEN GORONTALO", "PROVINSI"):
        return default_prov
    return bersih


def _gambar_mini_map_pdf_style(
    fig, frame_rect, bounds, gdf_roi=None, gdf_inset=None, inset_extent=None,
    inset_labels=None, tampilkan_polygon_shp=True
):
    fx, fy, fw, fh = frame_rect
    ax_frame = fig.add_axes(frame_rect)
    _style_panel_box(ax_frame, lw=1.3, facecolor="#f8fafc")
    ax_frame.set_xlim(0, 1)
    ax_frame.set_ylim(0, 1)

    pad_l, pad_r, pad_t, pad_b = 0.135, 0.135, 0.125, 0.125
    ax = fig.add_axes([fx + fw * pad_l, fy + fh * pad_b, fw * (1 - pad_l - pad_r), fh * (1 - pad_t - pad_b)])
    ax.set_facecolor("#c8d7e2")

    left, right, bottom, top = _normalize_bounds(bounds)
    cx, cy = 0.5 * (left + right), 0.5 * (bottom + top)

    if inset_extent is not None and len(inset_extent) == 4:
        ix0, ix1, iy0, iy1 = [float(v) for v in inset_extent]
    elif gdf_inset is not None and not getattr(gdf_inset, "empty", True):
        b_in = gdf_inset.total_bounds
        pad_x = max((b_in[2] - b_in[0]) * 0.04, (right - left) * 1.2)
        pad_y = max((b_in[3] - b_in[1]) * 0.06, (top - bottom) * 1.2)
        ix0, ix1 = float(b_in[0]) - pad_x, float(b_in[2]) + pad_x
        iy0, iy1 = float(b_in[1]) - pad_y, float(b_in[3]) + pad_y
    else:
        if 120.5 <= cx <= 124.2 and -0.2 <= cy <= 1.6:
            pw0, pe0, ps0, pn0 = _BBOX_PROV_GORONTALO
            ix0 = min(pw0, left - 0.08)
            ix1 = max(pe0, right + 0.08)
            iy0 = min(ps0, bottom - 0.05)
            iy1 = max(pn0, top + 0.05)
        else:
            span_x = max((right - left) * 13.0, 2.0)
            span_y = max((top - bottom) * 13.0, 1.0)
            ix0, ix1 = cx - span_x * 0.5, cx + span_x * 0.5
            iy0, iy1 = cy - span_y * 0.5, cy + span_y * 0.5

    lat_mid = 0.5 * (iy0 + iy1)
    cos_lat = max(math.cos(math.radians(lat_mid)), 0.25)
    fig_w, fig_h = fig.get_size_inches()
    box_w_in = max(fw * (1 - pad_l - pad_r) * fig_w, 1e-4)
    box_h_in = max(fh * (1 - pad_t - pad_b) * fig_h, 1e-4)
    box_ratio = box_w_in / box_h_in

    span_x = max(ix1 - ix0, 1e-6)
    span_y = max(iy1 - iy0, 1e-6)
    geo_ratio = (span_x * cos_lat) / span_y
    if geo_ratio < box_ratio:
        need_x = (span_y * box_ratio) / cos_lat
        pad = 0.5 * (need_x - span_x)
        ix0, ix1 = ix0 - pad, ix1 + pad
    else:
        need_y = (span_x * cos_lat) / box_ratio
        pad = 0.5 * (need_y - span_y)
        iy0, iy1 = iy0 - pad, iy1 + pad

    sat_arr = _ambil_basemap_satelit_inset(ix0, ix1, iy0, iy1, zoom=7)
    land_mask = _mask_daratan_dari_satelit(sat_arr)
    if sat_arr is not None:
        sat_f = sat_arr.astype(np.float32) / 255.0
        luma = 0.299 * sat_f[:, :, 0] + 0.587 * sat_f[:, :, 1] + 0.114 * sat_f[:, :, 2]
        sat_soft = sat_f * 0.68 + luma[:, :, None] * 0.32
        sat_soft = sat_soft * 0.72 + np.array([0.84, 0.88, 0.90], dtype=np.float32) * 0.28
        sat_soft = np.clip(sat_soft, 0.0, 1.0)
        ax.imshow(sat_soft, extent=[ix0, ix1, iy0, iy1], origin="upper", alpha=0.92, zorder=1)
    else:
        ax.set_facecolor("#d7e4d8")

    x_span = ix1 - ix0
    y_span = iy1 - iy0
    xticks = np.array([ix0 + 0.08 * x_span, ix0 + 0.50 * x_span, ix0 + 0.92 * x_span], dtype=np.float64)
    yticks = np.array([iy0 + 0.08 * y_span, iy0 + 0.50 * y_span, iy0 + 0.92 * y_span], dtype=np.float64)
    for xv in xticks:
        ax.plot([xv, xv], [iy0, iy1], color="#ffffff", linestyle="--", linewidth=0.45, alpha=0.45, zorder=3)
    for yv in yticks:
        ax.plot([ix0, ix1], [yv, yv], color="#ffffff", linestyle="--", linewidth=0.45, alpha=0.45, zorder=3)

    kab_roi_nama = ""
    if gdf_inset is not None and not getattr(gdf_inset, "empty", True):
        gdf_inset.boundary.plot(ax=ax, edgecolor="#9a6b2f", linewidth=0.50, linestyle="-", alpha=0.72, zorder=5)
        name_col = next((c for c in ("name", "NAMOBJ", "kab_kota", "KAB_KOTA", "WADMKK") if c in gdf_inset.columns), None)
        if name_col:
            for _, row in gdf_inset.iterrows():
                geom = row.geometry
                if geom is not None and not geom.is_empty:
                    try:
                        if geom.intersects(gdf_roi.geometry.unary_union) if (gdf_roi is not None and not gdf_roi.empty) else geom.contains(geom.centroid):
                            kab_roi_nama = _normalisasi_label_inset(row.get(name_col) or "")
                            break
                    except Exception:
                        b = geom.bounds
                        if b[0] <= cx <= b[2] and b[1] <= cy <= b[3]:
                            kab_roi_nama = _normalisasi_label_inset(row.get(name_col) or "")
                            break
    else:
        polys_lokal = _ambil_batas_lokal()
        if polys_lokal:
            for nama, rings in polys_lokal:
                for ring in rings:
                    arr = np.asarray(ring, dtype=np.float64)
                    if arr.ndim == 2 and len(arr) >= 2:
                        ax.plot(arr[:, 0], arr[:, 1], color="#9a6b2f", linewidth=0.50, linestyle="-", alpha=0.72, zorder=5, clip_on=True)
                    if nama and not kab_roi_nama and _ring_memuat_atau_dekat_kotak(ring, left, right, bottom, top, cx, cy):
                        kab_roi_nama = _normalisasi_label_inset(nama)
        else:
            polys_osm = _ambil_batas_admin_provinsi((ix0, ix1, iy0, iy1), admin_levels="5|6")
            for nama, lvl, rings in polys_osm:
                if lvl == "4":
                    continue
                for ring in rings:
                    arr = np.asarray(ring, dtype=np.float64)
                    if arr.ndim == 2 and len(arr) >= 2:
                        ax.plot(arr[:, 0], arr[:, 1], color="#9a6b2f", linewidth=0.45, linestyle="--", alpha=0.72, zorder=5, clip_on=True)
                    if nama and not kab_roi_nama and _ring_memuat_atau_dekat_kotak(ring, left, right, bottom, top, cx, cy):
                        kab_roi_nama = _normalisasi_label_inset(nama)

    if land_mask is not None and (gdf_inset is None or getattr(gdf_inset, "empty", True)):
        sea_mask = ~land_mask
        sea_img = np.zeros((sea_mask.shape[0], sea_mask.shape[1], 4), dtype=np.float32)
        sea_img[sea_mask, :3] = np.array([0.78, 0.84, 0.89], dtype=np.float32)
        sea_img[sea_mask, 3] = 0.72
        ax.imshow(sea_img, extent=[ix0, ix1, iy0, iy1], origin="upper", zorder=6)

    if not kab_roi_nama:
        if inset_labels:
            terdekat = min(
                (it for it in inset_labels if len(it) >= 3),
                key=lambda it: math.hypot(float(it[0]) - cx, float(it[1]) - cy),
                default=None,
            )
            if terdekat is not None:
                kab_roi_nama = _normalisasi_label_inset(terdekat[2])
        if not kab_roi_nama and 120.5 <= cx <= 124.2 and -0.2 <= cy <= 1.6:
            terdekat_g = min(_LABEL_KAB_GORONTALO, key=lambda it: math.hypot(it[0] - cx, it[1] - cy))
            kab_roi_nama = _normalisasi_label_inset(terdekat_g[2])

    if tampilkan_polygon_shp and gdf_roi is not None and not getattr(gdf_roi, "empty", True):
        gdf_roi.plot(ax=ax, facecolor="#ef4444", edgecolor="#ffffff", linewidth=0.80, alpha=0.60, zorder=8)

    box_w = max(right - left, (ix1 - ix0) * 0.085)
    box_h = max(top - bottom, (iy1 - iy0) * 0.115)
    ax.add_patch(Rectangle(
        (cx - box_w * 0.5, cy - box_h * 0.5), box_w, box_h,
        fill=False, edgecolor="#dc2626", linewidth=1.45, zorder=10, clip_on=True
    ))

    if kab_roi_nama:
        ly_lbl = float(np.clip(cy + box_h * 0.85, iy0 + (iy1 - iy0) * 0.14, iy1 - (iy1 - iy0) * 0.14))
        lx_lbl = float(np.clip(cx, ix0 + (ix1 - ix0) * 0.20, ix1 - (ix1 - ix0) * 0.20))
        ax.text(
            lx_lbl, ly_lbl, kab_roi_nama,
            fontsize=4.9, fontweight="bold", color="#1e293b",
            ha="center", va="bottom", zorder=12, clip_on=True,
            bbox=dict(boxstyle="round,pad=0.12", fc="#fef9c3", ec="#9a6b2f", lw=0.45, alpha=0.95),
        )

    ax.set_xlim(ix0, ix1)
    ax.set_ylim(iy0, iy1)
    ax.set_aspect(1.0 / cos_lat, adjustable="box")
    ax.set_anchor("C")
    ax.set_xlabel("")
    ax.set_ylabel("")
    ax.set_xticks([])
    ax.set_yticks([])
    ax.tick_params(
        axis="both", which="both",
        left=False, right=False, top=False, bottom=False,
        labelleft=False, labelright=False, labeltop=False, labelbottom=False
    )
    for sp in ax.spines.values():
        sp.set_linewidth(1.0)
        sp.set_color("#334155")

    for xv in xticks:
        tx = pad_l + (xv - ix0) / (ix1 - ix0) * (1 - pad_l - pad_r)
        lbl_x = format_dms(xv, is_lat=False, include_sec=False)
        ax_frame.plot([tx, tx], [1 - pad_t, 1 - pad_t + 0.030], color="#334155", lw=0.75)
        ax_frame.plot([tx, tx], [pad_b - 0.030, pad_b], color="#334155", lw=0.75)
        ax_frame.text(tx, 1 - pad_t + 0.044, lbl_x, fontsize=4.0, fontweight="bold", ha="center", va="bottom", color="#1e293b")
        ax_frame.text(tx, pad_b - 0.044, lbl_x, fontsize=4.0, fontweight="bold", ha="center", va="top", color="#1e293b")

    for yv in yticks:
        ty = pad_b + (yv - iy0) / (iy1 - iy0) * (1 - pad_t - pad_b)
        lbl_y = format_dms(yv, is_lat=True, include_sec=False)
        ax_frame.plot([pad_l - 0.030, pad_l], [ty, ty], color="#334155", lw=0.75)
        ax_frame.plot([1 - pad_r, 1 - pad_r + 0.030], [ty, ty], color="#334155", lw=0.75)
        ax_frame.text(pad_l - 0.044, ty, lbl_y, fontsize=4.0, fontweight="bold", ha="right", va="center", rotation=90, color="#1e293b")
        ax_frame.text(1 - pad_r + 0.044, ty, lbl_y, fontsize=4.0, fontweight="bold", ha="left", va="center", rotation=90, color="#1e293b")


def _susun_layout_svg_style(
    fig, bounds, judul_lembar, subjudul_lembar,
    plot_main_fn, legend_items, gdf_roi=None,
    gdf_inset=None, inset_extent=None, inset_labels=None,
    sumber_peta=None,
    digambar_oleh="Tim Geologi / Sistem Otomatis",
    nama_project=None, judul_project=None, nama_peta=None, alamat_lengkap=None,
    tampilkan_polygon_shp=True, colorbar_spec=None, kode_peta="",
    ada_survei=False, jaringan_osm=None,
    skip_main_graticule=False,
):
    view_bounds = _normalize_bounds(bounds)
    fig_w, fig_h = fig.get_size_inches()
    penulis_bersih = _normalisasi_digambar_oleh(digambar_oleh)

    fig.patches.append(Rectangle(
        (0.015, 0.020), 0.970, 0.960,
        transform=fig.transFigure, fill=False, edgecolor="#111827", linewidth=2.0, zorder=100
    ))

    main_rect = [0.072, 0.062, 0.702, 0.876]
    ax_main = fig.add_axes(main_rect)
    plot_main_fn(ax_main, view_bounds)
    if skip_main_graticule:
        ax_main.set_axis_off()
    else:
        _format_graticule_main(ax_main, view_bounds, label_right=True, fontsize=6.8, keep_aspect=False)

    rx, rw = 0.798, 0.172

    title_h = 0.192
    ax_title = fig.add_axes([rx, 0.746, rw, title_h])
    _style_panel_box(ax_title, lw=1.3)
    ax_title.set_xlim(0, 1)
    ax_title.set_ylim(0, 1)

    proj_val = nama_project or judul_lembar
    judul_val = judul_project or f"Blok {proj_val} — Sistem Kartografi Standar"
    peta_val = nama_peta or judul_lembar
    alamat_val = _resolve_alamat_otomatis_shp(proj_val, bounds, gdf_roi=gdf_roi, alamat_lengkap=alamat_lengkap or subjudul_lembar)

    _render_metadata_blocks(
        fig, ax_title,
        [
            ("NAMA PROJECT", proj_val, {"max_fs": 7.4, "min_fs": 4.4, "max_lines": 2, "weight": "bold", "upper": True}),
            ("JUDUL PROJECT", judul_val, {"max_fs": 6.6, "min_fs": 4.2, "max_lines": 2, "weight": "bold", "color": "#1f2937"}),
            ("NAMA PETA", peta_val, {"max_fs": 6.5, "min_fs": 4.2, "max_lines": 2, "color": "#111827"}),
            ("ALAMAT LENGKAP", alamat_val, {"max_fs": 5.8, "min_fs": 4.0, "max_lines": 3, "color": "#374151"}),
        ],
        pad_x=0.045, top_y=0.96, bot_y=0.04, gap=0.025,
    )

    ax_scale = fig.add_axes([rx, 0.651, rw, 0.095])
    _style_panel_box(ax_scale, lw=1.3)
    rasio_str = _hitung_skala_rasio(view_bounds, main_rect[2] * fig_w)
    _gambar_kompas_dan_skala_estetik(ax_scale, view_bounds, rasio_str)

    _gambar_mini_map_pdf_style(
        fig, [rx, 0.418, rw, 0.233], view_bounds,
        gdf_roi=gdf_roi, gdf_inset=gdf_inset,
        inset_extent=inset_extent, inset_labels=inset_labels,
        tampilkan_polygon_shp=tampilkan_polygon_shp,
    )

    ax_leg = fig.add_axes([rx, 0.262, rw, 0.156])
    _gambar_legenda_manual(ax_leg, legend_items, colorbar_spec=colorbar_spec)

    if isinstance(sumber_peta, (list, tuple)):
        daftar_sumber = list(sumber_peta)
    elif isinstance(sumber_peta, str) and sumber_peta.strip():
        daftar_sumber = [ln.strip() for ln in sumber_peta.splitlines() if ln.strip()]
    else:
        daftar_sumber = _daftar_sumber_peta(
            kode_peta,
            gdf_roi=gdf_roi,
            tampilkan_polygon_shp=tampilkan_polygon_shp,
            ada_survei=ada_survei,
            jaringan_osm=jaringan_osm,
        )

    ax_src = fig.add_axes([rx, 0.126, rw, 0.136])
    _style_panel_box(ax_src, lw=1.3)
    _gambar_daftar_sumber_satu_baris(ax_src, daftar_sumber)

    ax_foot = fig.add_axes([rx, 0.062, rw, 0.064])
    _style_panel_box(ax_foot, lw=1.3)
    ax_foot.set_xlim(0, 1)
    ax_foot.set_ylim(0, 1)
    ax_foot.text(
        0.5, 0.92, "DIGAMBAR OLEH",
        fontsize=5.0, fontweight="bold", fontfamily="DejaVu Sans",
        color="#64748b", ha="center", va="top", clip_on=True
    )
    _gambar_digambar_oleh_adaptif(fig, ax_foot, penulis_bersih, y_center=0.39, box_h_axes=0.70)


def _kumpulkan_items_overlay_aktif(
    gdf_roi=None, df_float=None, df_outcrop=None, df_recon=None, df_trap=None,
    jaringan_alur_dem=None, jaringan_osm=None, jalur_lacak=None,
    tampilkan_target=True, mode_bintang=False, tampilkan_polygon_shp=True,
    include_lineaments=False, lineament_label="Lineaments / Struktur",
):
    items = []
    if tampilkan_target:
        has_float = df_float is not None and not getattr(df_float, "empty", True)
        if mode_bintang:
            pts = (
                _df_titik_valid(df_outcrop, "lon_target", "lat_target")
                if (has_float and df_outcrop is not None and not getattr(df_outcrop, "empty", True))
                else _df_titik_valid(df_recon, "lon", "lat")
            )
            if pts:
                items.append({"kind": "star", "color": "#dc2626", "label": "Target Emas"})
        else:
            if has_float:
                if _df_titik_valid(df_outcrop, "lon_target", "lat_target"):
                    items.append({"kind": "marker", "marker": "^", "color": "#ff1744", "label": "Target Primer"})
                if _df_titik_valid(df_float, "lon", "lat", ("id", "kode")):
                    items.append({"kind": "marker", "marker": "o", "color": "#00e5ff", "edgecolor": "#111827", "label": "Sampel Float"})
            else:
                if _df_titik_valid(df_recon, "lon", "lat"):
                    items.append({"kind": "marker", "marker": "^", "color": "#ff1744", "label": "Target Primer"})
                if _df_titik_valid(df_trap, "lon", "lat"):
                    items.append({"kind": "marker", "marker": "o", "color": "#00e5ff", "edgecolor": "#111827", "label": "Jebakan Aluvial"})

    if include_lineaments:
        items.append({"kind": "line", "color": "#1f2421", "linestyle": (0, (4, 2)), "label": lineament_label})

    if jaringan_alur_dem and jaringan_alur_dem.get("alur_besar_lon"):
        items.append({"kind": "line", "color": "#0277bd", "linestyle": "-", "label": "Alur Sungai DEM"})
    if jaringan_osm and jaringan_osm.get("jalan_utama_lon"):
        items.append({"kind": "line", "color": "#ffd600", "linestyle": "-", "label": "Jalan Utama OSM"})
    if jalur_lacak:
        items.append({"kind": "line", "color": "#e040fb", "linestyle": "-", "label": "Jalur Survei"})

    if tampilkan_polygon_shp and gdf_roi is not None and not getattr(gdf_roi, "empty", True):
        items.append({"kind": "line", "color": "#111827", "linestyle": "-", "label": "Batas SHP"})
    return items


def _warna_dari_atribut_regulasi(val, kode: str):
    s = str(val or "").strip().lower()
    if kode == "13":
        if "lindung" in s or s == "hl":
            return WARNA_KAWASAN_HUTAN["hl"]
        if "produksi terbatas" in s or s == "hpt":
            return WARNA_KAWASAN_HUTAN["hpt"]
        if "konversi" in s or s == "hpk":
            return WARNA_KAWASAN_HUTAN["hpk"]
        if "produksi" in s or s == "hp":
            return WARNA_KAWASAN_HUTAN["hp"]
        if any(k in s for k in ("konservasi", "cagar", "suaka", "taman", "ca", "sm", "tn", "twa")):
            return WARNA_KAWASAN_HUTAN["ca"]
        if "apl" in s or "penggunaan lain" in s:
            return WARNA_KAWASAN_HUTAN["apl"]
    cmap = PALET_REGULASI_LIST.get(kode)
    if cmap is not None:
        idx = abs(hash(s)) % max(cmap.N, 1)
        return cmap(idx)
    return "#90a4ae"


def _plot_vektor_regulasi(ax, layers_vektor, kode, v_bounds):
    if not isinstance(layers_vektor, dict):
        return False
    gdf_layer = layers_vektor.get(kode) or layers_vektor.get(KEY_MAP_REGULASI.get(kode, ""))
    if gdf_layer is None or getattr(gdf_layer, "empty", True):
        return False

    left, right, bottom, top = _normalize_bounds(v_bounds)
    try:
        gdf_clip = gdf_layer.cx[left:right, bottom:top]
        if gdf_clip is None or getattr(gdf_clip, "empty", True):
            gdf_clip = gdf_layer
    except Exception:
        gdf_clip = gdf_layer

    kol_nama = next(
        (c for c in ("namobj", "NAMOBJ", "fungsi_kws", "fungsikws", "keterangan", "kelas", "nama") if c in gdf_clip.columns),
        None,
    )
    if kol_nama:
        for val, grp in gdf_clip.groupby(kol_nama, dropna=False):
            warna = _warna_dari_atribut_regulasi(val, kode)
            grp.plot(ax=ax, facecolor=warna, alpha=0.72, edgecolor="#111827", linewidth=0.85, zorder=4)
    else:
        warna = _warna_dari_atribut_regulasi("", kode)
        gdf_clip.plot(ax=ax, facecolor=warna, alpha=0.55, edgecolor="#111827", linewidth=0.90, zorder=4)
    return True


def render_peta_pilihan(
    pilihan_peta, nama_proyek, bounds, rasters,
    df_float=None, df_outcrop=None, df_recon=None, df_trap=None,
    jaringan_alur_dem=None, jaringan_osm=None, jalur_lacak=None,
    gdf_roi=None, gdf_inset=None, inset_extent=None, inset_labels=None,
    sumber_peta=None,
    digambar_oleh="Tim Geologi / Sistem Otomatis",
    tampilkan_target=True, format_file="png", dpi=300,
    teks_wilayah=None, mode_layout="svg",
    judul_project=None, nama_peta=None, alamat_lengkap=None,
    tampilkan_polygon_shp=True, layers_vektor=None,
):
    left, right, bottom, top = _normalize_bounds(bounds)
    rasters = rasters or {}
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
    alamat_final = _resolve_alamat_otomatis_shp(
        nama_proyek, bounds, gdf_roi=gdf_roi, alamat_lengkap=alamat_lengkap or teks_wilayah
    )
    subjudul = judul_project or alamat_final
    nama_peta_final = nama_peta or pilihan_peta
    ada_survei = _ada_data_survei(df_float, df_outcrop, df_recon, df_trap, jalur_lacak)
    penulis_bersih = _normalisasi_digambar_oleh(digambar_oleh)

    if isinstance(sumber_peta, (list, tuple)):
        sumber_list = list(sumber_peta)
    elif isinstance(sumber_peta, str) and sumber_peta.strip():
        sumber_list = [ln.strip() for ln in sumber_peta.splitlines() if ln.strip()]
    else:
        sumber_list = _daftar_sumber_peta(
            kode,
            gdf_roi=gdf_roi,
            tampilkan_polygon_shp=tampilkan_polygon_shp,
            ada_survei=ada_survei,
            jaringan_osm=jaringan_osm,
        )

    fig = plt.figure(figsize=(16.0, 9.8), dpi=dpi, facecolor="white")

    if kode == "4":
        def _plot_4_panel_grid(ax_host, v_bounds):
            pos = ax_host.get_position()
            specs = [
                ("(a) Hierarki Sesar & Kelurusan (SAR)", rasters.get("struct"), "inferno", 0, 0),
                ("(b) Indeks Gossan / Oksida Besi", rasters.get("iron"), "YlOrRd", 0, 1),
                ("(c) Alterasi Argilik / Lempung", rasters.get("clay"), "YlOrBr", 1, 0),
                ("(d) Indeks Kuarsa / Silika Termal", rasters.get("silica"), "plasma", 1, 1),
            ]

            col_w = pos.width * 0.435
            row_h = pos.height * 0.405
            gap_x = pos.width * 0.085
            gap_y = pos.height * 0.120
            x0_col0 = pos.x0 + pos.width * 0.025
            x0_col1 = x0_col0 + col_w + gap_x
            y0_row1 = pos.y0 + pos.height * 0.045
            y0_row0 = y0_row1 + row_h + gap_y

            for judul_p, arr_p, cmap_p, r_idx, c_idx in specs:
                px = x0_col0 if c_idx == 0 else x0_col1
                py = y0_row0 if r_idx == 0 else y0_row1
                ax_p = fig.add_axes([px, py, col_w, row_h])

                arr_2d = _as_float_2d(arr_p, shape_fallback=mpi_raw.shape)
                vmin_p, vmax_p = _minmax_aman(arr_2d, 0.0, 1.0)
                _gambar_raster_penuh_main(ax_p, arr_2d, v_bounds, cmap_p, vmin=vmin_p, vmax=vmax_p, zorder=1)
                _plot_overlay_target(
                    ax_p, gdf_roi, df_float, df_outcrop, df_recon, df_trap,
                    tampilkan_target, mode_bintang=True, bounds=v_bounds,
                    tampilkan_polygon_shp=tampilkan_polygon_shp,
                )
                _format_graticule_main(ax_p, v_bounds, label_right=False, fontsize=5.6, keep_aspect=True)
                ax_p.set_anchor("C")
                ax_p.set_title(judul_p, fontsize=7.6, fontweight="bold", pad=18, loc="center")

                cm_bar = plt.get_cmap(cmap_p).copy()
                cm_bar.set_bad("#e2e8f0")
                sm = ScalarMappable(norm=Normalize(vmin=vmin_p, vmax=vmax_p), cmap=cm_bar)
                sm.set_array([])
                cax = fig.add_axes([px + col_w + pos.width * 0.008, py, pos.width * 0.016, row_h])
                cbar = plt.colorbar(sm, cax=cax)
                cbar.ax.tick_params(labelsize=5.4)
                for sp in cax.spines.values():
                    sp.set_linewidth(0.75)
                    sp.set_color("#111827")

        items_4 = [
            {"kind": "star", "color": "#dc2626", "label": "Target Emas"},
            {"kind": "patch", "color": "#f59e0b", "label": "4 Zona Raster (a–d)"},
        ]
        if tampilkan_polygon_shp and gdf_roi is not None and not getattr(gdf_roi, "empty", True):
            items_4.append({"kind": "line", "color": "#111827", "linestyle": "-", "label": "Batas SHP"})

        _susun_layout_svg_style(
            fig, bounds, f"{nama_peta_final} — {nama_proyek}", subjudul,
            _plot_4_panel_grid, items_4,
            gdf_roi=gdf_roi, gdf_inset=gdf_inset,
            inset_extent=inset_extent, inset_labels=inset_labels,
            sumber_peta=sumber_list, digambar_oleh=penulis_bersih,
            nama_project=nama_proyek, judul_project=judul_project,
            nama_peta=nama_peta_final, alamat_lengkap=alamat_final,
            tampilkan_polygon_shp=tampilkan_polygon_shp, kode_peta=kode,
            ada_survei=ada_survei, jaringan_osm=jaringan_osm,
            skip_main_graticule=True,
        )

    elif kode in ("1a", "1"):
        kelas_mpi = np.full_like(mpi_raw, np.nan)
        valid_m = np.isfinite(mpi_raw)
        kelas_mpi[valid_m & (mpi_raw < t_low)] = 0
        kelas_mpi[valid_m & (mpi_raw >= t_low) & (mpi_raw < t_mod)] = 1
        kelas_mpi[valid_m & (mpi_raw >= t_mod) & (mpi_raw < t_high)] = 2
        kelas_mpi[valid_m & (mpi_raw >= t_high)] = 3
        cm_4 = ListedColormap(["#3b78b8", "#8ec657", "#f4e842", "#d73027"])

        def _plot_1a(ax, v_bounds):
            _gambar_raster_penuh_main(ax, kelas_mpi, v_bounds, cm_4, vmin=0, vmax=3, zorder=1)
            _plot_overlay_target(
                ax, gdf_roi, df_float, df_outcrop, df_recon, df_trap,
                tampilkan_target, mode_bintang=True, bounds=v_bounds,
                tampilkan_polygon_shp=tampilkan_polygon_shp,
            )

        items_1a = [
            {"kind": "patch", "color": "#3b78b8", "label": f"Sangat Rendah (<{fmt_id(t_low, 2)})"},
            {"kind": "patch", "color": "#8ec657", "label": f"Rendah ({fmt_id(t_low, 2)}–{fmt_id(t_mod, 2)})"},
            {"kind": "patch", "color": "#f4e842", "label": f"Tinggi ({fmt_id(t_mod, 2)}–{fmt_id(t_high, 2)})"},
            {"kind": "patch", "color": "#d73027", "label": f"Sangat Tinggi (≥{fmt_id(t_high, 2)})"},
        ]
        items_1a.extend(_kumpulkan_items_overlay_aktif(
            gdf_roi, df_float, df_outcrop, df_recon, df_trap,
            jaringan_alur_dem, jaringan_osm, jalur_lacak,
            tampilkan_target=tampilkan_target, mode_bintang=True,
            tampilkan_polygon_shp=tampilkan_polygon_shp, include_lineaments=False,
        ))
        _susun_layout_svg_style(
            fig, bounds, f"Lembar (a) Potensi Emas 4 Kelas — {nama_proyek}", subjudul,
            _plot_1a, items_1a, gdf_roi=gdf_roi, gdf_inset=gdf_inset,
            inset_extent=inset_extent, inset_labels=inset_labels,
            sumber_peta=sumber_list, digambar_oleh=penulis_bersih,
            nama_project=nama_proyek, judul_project=judul_project,
            nama_peta=nama_peta_final, alamat_lengkap=alamat_final,
            tampilkan_polygon_shp=tampilkan_polygon_shp, kode_peta=kode,
            ada_survei=ada_survei, jaringan_osm=jaringan_osm,
        )

    elif kode == "1b":
        cmap_kontinu = LinearSegmentedColormap.from_list("gold_pot", ["#2c7bb6", "#7fbc41", "#ffffbf", "#fdae61", "#d7191c"])

        def _plot_1b(ax, v_bounds):
            _gambar_raster_penuh_main(ax, mpi_raw, v_bounds, cmap_kontinu, vmin=vmin_k, vmax=vmax_k, zorder=1)
            _plot_lineaments_clip(ax, lineaments, color="#1f2421", label_first="Lineaments / Struktur", zorder=12)
            _plot_overlay_target(
                ax, gdf_roi, df_float, df_outcrop, df_recon, df_trap,
                tampilkan_target, mode_bintang=True, bounds=v_bounds,
                tampilkan_polygon_shp=tampilkan_polygon_shp,
            )

        items_1b = _kumpulkan_items_overlay_aktif(
            gdf_roi, df_float, df_outcrop, df_recon, df_trap,
            jaringan_alur_dem, jaringan_osm, jalur_lacak,
            tampilkan_target=tampilkan_target, mode_bintang=True,
            tampilkan_polygon_shp=tampilkan_polygon_shp,
            include_lineaments=bool(lineaments), lineament_label="Lineaments",
        )
        cbar_1b = {
            "colors": ["#2c7bb6", "#7fbc41", "#ffffbf", "#fdae61", "#d7191c"],
            "vmin_label": f"MPI {fmt_id(vmin_k, 2)}",
            "vmax_label": f"MPI {fmt_id(vmax_k, 2)}",
        }
        _susun_layout_svg_style(
            fig, bounds, f"Lembar (b) Potensi Emas + Lineaments — {nama_proyek}", subjudul,
            _plot_1b, items_1b, gdf_roi=gdf_roi, gdf_inset=gdf_inset,
            inset_extent=inset_extent, inset_labels=inset_labels,
            sumber_peta=sumber_list, digambar_oleh=penulis_bersih,
            nama_project=nama_proyek, judul_project=judul_project,
            nama_peta=nama_peta_final, alamat_lengkap=alamat_final,
            tampilkan_polygon_shp=tampilkan_polygon_shp, colorbar_spec=cbar_1b, kode_peta=kode,
            ada_survei=ada_survei, jaringan_osm=jaringan_osm,
        )

    else:
        key_map = {
            "2": "mpi", "3": "geo", "5": "struct", "6": "history",
            "7": "iron", "8": "clay", "9": "silica", "10": "soil", "11": "spi", "12": "dem",
            **KEY_MAP_REGULASI,
        }
        cmap_map = {
            "2": "turbo", "3": "Set2", "5": "inferno", "6": "viridis",
            "7": "YlOrRd", "8": "YlOrBr", "9": "plasma", "10": "YlOrBr", "11": "Blues", "12": "terrain",
            **CMAP_MAP_REGULASI,
        }
        r_key = key_map.get(kode, "mpi")
        is_regulasi = kode in KEY_MAP_REGULASI
        raster_reg_ada = is_regulasi and (rasters.get(r_key) is not None)

        if is_regulasi:
            arr_l = _as_float_2d(rasters.get(r_key), shape_fallback=mpi_raw.shape) if raster_reg_ada else None
        else:
            arr_l = _as_float_2d(rasters.get(r_key, mpi_raw), shape_fallback=mpi_raw.shape)

        cmap_l = PALET_REGULASI_LIST.get(kode, cmap_map.get(kode, "turbo"))
        vmin_l, vmax_l = _minmax_aman(arr_l, 0.0, 1.0) if arr_l is not None else (0.0, 1.0)

        def _plot_lain(ax, v_bounds):
            ax.set_facecolor("#f1f5f9" if is_regulasi else "#ffffff")
            if is_regulasi:
                has_vektor = _plot_vektor_regulasi(ax, layers_vektor, kode, v_bounds)
                if raster_reg_ada:
                    _gambar_raster_penuh_main(ax, arr_l, v_bounds, cmap_l, zorder=1 if not has_vektor else 0)
                    if has_vektor:
                        ax.images[-1].set_alpha(0.25)
                elif not has_vektor:
                    ax.text(
                        0.5 * (left + right), 0.5 * (bottom + top),
                        "Layer SIGAP / SHP belum dimuat\n(hubungkan layers_vektor di app.py)",
                        ha="center", va="center", fontsize=9.0, fontweight="bold",
                        color="#334155",
                        bbox=dict(boxstyle="round,pad=0.45", fc="#fef9c3", ec="#9a6b2f", lw=0.9, alpha=0.95),
                        zorder=11,
                    )
            else:
                _gambar_raster_penuh_main(ax, arr_l, v_bounds, cmap_l, zorder=1)

            if kode == "12" and np.isfinite(dem_raw).any():
                dem_c = np.nan_to_num(dem_raw, nan=_nanmedian_aman(dem_raw))
                ax.contour(
                    np.linspace(left, right, dem_c.shape[1]),
                    np.linspace(top, bottom, dem_c.shape[0]),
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
            _plot_overlay_target(
                ax, gdf_roi, df_float, df_outcrop, df_recon, df_trap,
                tampilkan_target, mode_bintang=False, bounds=v_bounds,
                tampilkan_polygon_shp=tampilkan_polygon_shp,
            )

        cbar_spec = None
        items_lain = []
        cm_ref = cmap_l if hasattr(cmap_l, "colors") else plt.get_cmap(cmap_l)
        bar_colors = [cm_ref(x) for x in np.linspace(0.05, 0.95, 7)]

        if kode == "2":
            cbar_spec = {"colors": bar_colors, "vmin_label": f"MPI {fmt_id(vmin_l, 2)}", "vmax_label": f"MPI {fmt_id(vmax_l, 2)}"}
            items_lain.append({"kind": "patch", "color": "#d73027", "label": "MPI Tinggi"})
        elif kode == "3":
            items_lain = [
                {"kind": "patch", "color": "#66c2a5", "label": "Satuan Batuan"},
                {"kind": "patch", "color": "#fc8d62", "label": "Zona Alterasi"},
            ]
        elif kode == "5":
            cbar_spec = {"colors": bar_colors, "vmin_label": "Lemah", "vmax_label": "Kuat"}
            items_lain.append({"kind": "patch", "color": "#fcae12", "label": "Densitas Sesar"})
        elif kode == "6":
            cbar_spec = {"colors": bar_colors, "vmin_label": "Batuan Tua", "vmax_label": "Penutup Muda"}
            items_lain.append({"kind": "patch", "color": "#21918c", "label": "Unit Lahan"})
        elif kode == "7":
            cbar_spec = {"colors": bar_colors, "vmin_label": f"{fmt_id(vmin_l, 2)}", "vmax_label": f"{fmt_id(vmax_l, 2)}"}
            items_lain.append({"kind": "patch", "color": "#e31a1c", "label": "Indeks Gossan"})
        elif kode == "8":
            cbar_spec = {"colors": bar_colors, "vmin_label": f"{fmt_id(vmin_l, 2)}", "vmax_label": f"{fmt_id(vmax_l, 2)}"}
            items_lain.append({"kind": "patch", "color": "#b15928", "label": "Alterasi Argilik"})
        elif kode == "9":
            cbar_spec = {"colors": bar_colors, "vmin_label": f"{fmt_id(vmin_l, 2)}", "vmax_label": f"{fmt_id(vmax_l, 2)}"}
            items_lain.append({"kind": "patch", "color": "#cc4c02", "label": "Indeks Silika"})
        elif kode == "10":
            cbar_spec = {"colors": bar_colors, "vmin_label": f"{fmt_id(vmin_l, 1)}", "vmax_label": f"{fmt_id(vmax_l, 1)}"}
            items_lain.append({"kind": "patch", "color": "#8c510a", "label": "Struktur Tanah"})
        elif kode == "11":
            cbar_spec = {"colors": bar_colors, "vmin_label": "Rendah", "vmax_label": "Tinggi"}
            items_lain.append({"kind": "patch", "color": "#2171b5", "label": "Jebakan SPI"})
        elif kode == "12":
            cbar_spec = {"colors": bar_colors, "vmin_label": f"{fmt_id(vmin_l, 0)} mdpl", "vmax_label": f"{fmt_id(vmax_l, 0)} mdpl"}
            items_lain.append({"kind": "line", "color": "#111827", "linestyle": "-", "label": "Kontur DEM"})
        elif kode in LEGENDA_REGULASI:
            items_lain = list(LEGENDA_REGULASI[kode])

        items_lain.extend(_kumpulkan_items_overlay_aktif(
            gdf_roi, df_float, df_outcrop, df_recon, df_trap,
            jaringan_alur_dem, jaringan_osm, jalur_lacak,
            tampilkan_target=tampilkan_target, mode_bintang=False,
            tampilkan_polygon_shp=tampilkan_polygon_shp,
            include_lineaments=(kode in ("2", "3", "5") and bool(lineaments)),
            lineament_label="Kelurusan Sesar",
        ))

        _susun_layout_svg_style(
            fig, bounds, f"{pilihan_peta} — {nama_proyek}", subjudul,
            _plot_lain, items_lain, gdf_roi=gdf_roi, gdf_inset=gdf_inset,
            inset_extent=inset_extent, inset_labels=inset_labels,
            sumber_peta=sumber_list, digambar_oleh=penulis_bersih,
            nama_project=nama_proyek, judul_project=judul_project,
            nama_peta=nama_peta_final, alamat_lengkap=alamat_final,
            tampilkan_polygon_shp=tampilkan_polygon_shp, colorbar_spec=cbar_spec, kode_peta=kode,
            ada_survei=ada_survei, jaringan_osm=jaringan_osm,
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
    sumber_peta=None,
    digambar_oleh="Tim Geologi / Sistem Otomatis",
    tampilkan_target=True, dpi=300, teks_wilayah=None,
    judul_project=None, nama_peta=None, alamat_lengkap=None,
    tampilkan_polygon_shp=True, layers_vektor=None,
):
    alamat_zip = _resolve_alamat_otomatis_shp(
        nama_proyek, bounds, gdf_roi=gdf_roi, alamat_lengkap=alamat_lengkap or teks_wilayah
    )
    penulis_bersih = _normalisasi_digambar_oleh(digambar_oleh)
    zip_buf = io.BytesIO()
    prefix_proyek = nama_proyek.replace(" ", "_")
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for idx_peta, item_peta in enumerate(DAFTAR_PILIHAN_PETA, start=1):
            png_bytes = render_peta_pilihan(
                item_peta, nama_proyek, bounds, rasters,
                df_float=df_float, df_outcrop=df_outcrop, df_recon=df_recon, df_trap=df_trap,
                jaringan_alur_dem=jaringan_alur_dem, jaringan_osm=jaringan_osm, jalur_lacak=jalur_lacak,
                gdf_roi=gdf_roi, gdf_inset=gdf_inset, inset_extent=inset_extent, inset_labels=inset_labels,
                sumber_peta=sumber_peta, digambar_oleh=penulis_bersih,
                tampilkan_target=tampilkan_target, format_file="png", dpi=dpi,
                teks_wilayah=teks_wilayah, mode_layout="svg",
                judul_project=judul_project, nama_peta=item_peta if nama_peta is None else nama_peta,
                alamat_lengkap=alamat_zip,
                tampilkan_polygon_shp=tampilkan_polygon_shp,
                layers_vektor=layers_vektor,
            )
            slug = item_peta.split(".")[0].strip().replace(" ", "_").replace("/", "-")
            zf.writestr(f"{prefix_proyek}_{idx_peta:02d}_{slug}.png", png_bytes)
    zip_buf.seek(0)
    return zip_buf.getvalue()
