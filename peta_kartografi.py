import glob
import io
import json
import math
import os
import shutil
import ssl
import subprocess
import tempfile
import time
import zipfile
import textwrap
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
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

try:
    import geopandas as gpd
except Exception:
    gpd = None

try:
    from osgeo import gdal as _gdal, osr as _osr
except Exception:
    _gdal = None
    _osr = None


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

ALIAS_TO_KODE_REGULASI = {
    "13": "13", "kawasan_hutan": "13", "kh": "13", "sigap": "13", "klhk": "13",
    "14": "14", "kawasan_lain": "14", "apl": "14", "sekitar": "14",
    "15": "15", "piaps": "15",
    "16": "16", "pippib": "16",
    "17": "17", "pptpkh": "17",
    "18": "18", "rtrw": "18", "pola_ruang": "18",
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
    "hl": "#2e7d32",
    "hpt": "#8bc34a",
    "hp": "#c0ca33",
    "hpk": "#dce775",
    "ca": "#6a1b9a",
    "sm": "#8e24aa",
    "tn": "#4a148c",
    "twa": "#ab47bc",
    "apl": "#ffffff",
}

_REF_WARNA_KH = [
    ("#2e7d32", "Hutan Lindung (HL)"),
    ("#1b5e20", "Hutan Lindung (HL)"),
    ("#8bc34a", "Hutan Produksi Terbatas (HPT)"),
    ("#c0ca33", "Hutan Produksi (HP)"),
    ("#cddc39", "Hutan Produksi Konversi (HPK)"),
    ("#d4e157", "Hutan Produksi Konversi (HPK)"),
    ("#fbc02d", "Zona Kawasan / APL Transisi"),
    ("#ffeb3b", "Zona Kawasan / APL Transisi"),
    ("#e53935", "Kawasan Khusus / KSA-KPA"),
    ("#6a1b9a", "Kawasan Konservasi"),
    ("#ffffff", "APL / Area Penggunaan Lain"),
]

PALET_REGULASI_LIST = {
    "13": ListedColormap(["#2e7d32", "#8bc34a", "#c0ca33", "#6a1b9a", "#ffffff"]),
    "14": ListedColormap(["#ffffff", "#e0e0e0", "#bcaaa4", "#90a4ae"]),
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
        {"kind": "patch", "color": "#ffffff", "label": "APL / Area Penggunaan Lain"},
    ],
    "14": [
        {"kind": "patch", "color": "#ffffff", "label": "APL / Area Sekitar"},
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

PLANOLOGI_REST_BASE = os.environ.get(
    "PLANOLOGI_REST_BASE",
    "https://geoportal.planologi.kehutanan.go.id/server/rest/services",
).rstrip("/")
SIGAP_KWSHUTAN_MAPSERVER = os.environ.get(
    "SIGAP_KWSHUTAN_MAPSERVER",
    f"{PLANOLOGI_REST_BASE}/Peta_Interaktif_2026/KWSHUTAN_AR_250K/MapServer",
).rstrip("/")
SIGAP_PPTPKH_MAPSERVER = os.environ.get(
    "SIGAP_PPTPKH_MAPSERVER",
    f"{PLANOLOGI_REST_BASE}/Peta_Interaktif_2026/PPTPKH_AR_250K_REV_IV/MapServer",
).rstrip("/")
SIGAP_TATAK_WMS_URL = os.environ.get(
    "SIGAP_TATAK_WMS_URL",
    "https://sigap.kehutanan.go.id/sigap-forge-geoserver-2026/tatak/wms",
)
GISTARU_REST_BASE = os.environ.get(
    "GISTARU_REST_BASE",
    "https://gistaru.atrbpn.go.id/arcgis/rest/services",
).rstrip("/")

ENDPOINT_WEB_REGULASI = {
    "13": [
        {"type": "arcgis_export", "url": SIGAP_KWSHUTAN_MAPSERVER, "layers": "show"},
        {"type": "arcgis_auto", "base": PLANOLOGI_REST_BASE, "keywords": ["kwshutan", "kawasan_hutan", "kawasan", "kh", "tkh", "forest"]},
        {"type": "arcgis_export", "url": os.environ.get("SIGAP_KH_EXPORT_URL", ""), "layers": "show"},
        {"type": "wms", "url": os.environ.get("SIGAP_KH_WMS_URL", SIGAP_TATAK_WMS_URL), "layers": os.environ.get("SIGAP_KH_LAYERS", "tatak:kawasan_hutan,kawasan_hutan,KH")},
    ],
    "14": [
        {"type": "arcgis_auto", "base": PLANOLOGI_REST_BASE, "keywords": ["apl", "non_kawasan", "tutupan", "landcover"]},
        {"type": "arcgis_export", "url": os.environ.get("SIGAP_APL_EXPORT_URL", ""), "layers": "show"},
        {"type": "wms", "url": os.environ.get("SIGAP_APL_WMS_URL", SIGAP_TATAK_WMS_URL), "layers": os.environ.get("SIGAP_APL_LAYERS", "tatak:apl,apl,APL")},
    ],
    "15": [
        {"type": "arcgis_auto", "base": PLANOLOGI_REST_BASE, "keywords": ["piaps"]},
        {"type": "arcgis_export", "url": os.environ.get("SIGAP_PIAPS_EXPORT_URL", ""), "layers": "show"},
        {"type": "wms", "url": os.environ.get("SIGAP_PIAPS_WMS_URL", SIGAP_TATAK_WMS_URL), "layers": os.environ.get("SIGAP_PIAPS_LAYERS", "tatak:piaps,piaps,PIAPS")},
    ],
    "16": [
        {"type": "arcgis_auto", "base": PLANOLOGI_REST_BASE, "keywords": ["pippib"]},
        {"type": "arcgis_export", "url": os.environ.get("SIGAP_PIPPIB_EXPORT_URL", ""), "layers": "show"},
        {"type": "wms", "url": os.environ.get("SIGAP_PIPPIB_WMS_URL", SIGAP_TATAK_WMS_URL), "layers": os.environ.get("SIGAP_PIPPIB_LAYERS", "tatak:pippib,pippib,PIPPIB")},
    ],
    "17": [
        {"type": "arcgis_export", "url": SIGAP_PPTPKH_MAPSERVER, "layers": "show"},
        {"type": "arcgis_auto", "base": PLANOLOGI_REST_BASE, "keywords": ["pptpkh", "tora"]},
        {"type": "arcgis_export", "url": os.environ.get("SIGAP_PPTPKH_EXPORT_URL", ""), "layers": "show"},
        {"type": "wms", "url": os.environ.get("SIGAP_PPTPKH_WMS_URL", SIGAP_TATAK_WMS_URL), "layers": os.environ.get("SIGAP_PPTPKH_LAYERS", "tatak:pptpkh,pptpkh,PPTPKH")},
    ],
    "18": [
        {"type": "arcgis_auto", "base": GISTARU_REST_BASE, "keywords": ["rtrw", "pola_ruang", "provinsi", "kabupaten"]},
        {"type": "arcgis_export", "url": os.environ.get("RTRW_EXPORT_URL", ""), "layers": "show"},
        {"type": "wms", "url": os.environ.get("GISTARU_WMS_URL", ""), "layers": os.environ.get("GISTARU_WMS_LAYERS", "rtrw")},
    ],
}

_CACHE_WEB_REGULASI = {}
_CACHE_WMS_CAPABILITIES = {}
_CACHE_ARCGIS_DIR = {}
_CACHE_IDENTIFY_KH = {}
_TTL_WEB_DETIK = 6 * 3600

_CACHE_ALAMAT_SHP = {}
_CACHE_BATAS_ADMIN = {}
_CACHE_BATAS_LOKAL = None
_CACHE_SATELIT_INSET = {}

_BBOX_PROV_GORONTALO = (121.05, 123.55, 0.28, 1.08)

_LABEL_KAB_GORONTALO = [
    (121.48, 0.56, "POHUWATO"),
    (122.02, 0.55, "BOALEMO"),
    (122.42, 0.85, "GORONTALO UTARA"),
    (122.72, 0.65, "PROV. GORONTALO"),
    (123.06, 0.54, "KOTA GTLO"),
    (123.25, 0.72, "BONE BOLANGO"),
]

_WKT_WGS84 = (
    'GEOGCS["WGS 84",DATUM["WGS_1984",SPHEROID["WGS 84",6378137,298.257223563]],'
    'PRIMEM["Greenwich",0],UNIT["degree",0.0174532925199433]]'
)


def clear_cache_web_regulasi():
    _CACHE_WEB_REGULASI.clear()
    _CACHE_WMS_CAPABILITIES.clear()
    _CACHE_ARCGIS_DIR.clear()
    _CACHE_IDENTIFY_KH.clear()


def _normalize_bounds(bounds):
    if hasattr(bounds, "left"):
        return float(bounds.left), float(bounds.right), float(bounds.bottom), float(bounds.top)
    left, right, bottom, top = [float(x) for x in bounds]
    return left, right, bottom, top


def _compute_main_map_bounds(view_bounds, main_rect=(0.072, 0.062, 0.702, 0.876)):
    vx0, vx1, vy0, vy1 = _normalize_bounds(view_bounds)
    # Di _susun_layout_svg_style, ax_main memakai aspect="auto" sehingga bbox penuhnya
    # terpetakan langsung ke main_rect.
    return vx0, vx1, vy0, vy1


def _build_pgw_text(bounds, width_px, height_px):
    left, right, bottom, top = _normalize_bounds(bounds)
    px_w = (right - left) / max(float(width_px), 1.0)
    px_h = -abs(top - bottom) / max(float(height_px), 1.0)
    cx = left + 0.5 * px_w
    cy = top + 0.5 * px_h
    return "\n".join([
        f"{px_w:.12f}",
        "0.000000000000",
        "0.000000000000",
        f"{px_h:.12f}",
        f"{cx:.12f}",
        f"{cy:.12f}",
    ]) + "\n"


def _build_pam_aux_xml(bounds, nama_proyek="", kode_peta="", epsg="EPSG:4326"):
    left, right, bottom, top = _normalize_bounds(bounds)
    return (
        "<PAMDataset>\n"
        f'  <SRS dataAxisMapping="enu">{_WKT_WGS84}</SRS>\n'
        '  <Metadata domain="GEOREFERENCE">\n'
        f'    <MDI key="CRS">{epsg}</MDI>\n'
        f'    <MDI key="PROYEK">{nama_proyek}</MDI>\n'
        f'    <MDI key="KODE_PETA">{kode_peta}</MDI>\n'
        f'    <MDI key="BBOX_WGS84">{left:.8f},{bottom:.8f},{right:.8f},{top:.8f}</MDI>\n'
        "  </Metadata>\n"
        "</PAMDataset>\n"
    )


def _tanam_georef_pdf(pdf_bytes, bounds, nama_proyek="", kode_peta="", dpi=300):
    """Mencoba menanamkan referensi spasial (GeoPDF) menggunakan GDAL jika tersedia.

    Jika binary GDAL / driver PDF tidak tersedia di lingkungan host, mengembalikan
    `pdf_bytes` asli tanpa memicu error.
    """
    if not pdf_bytes:
        return pdf_bytes
    left, right, bottom, top = _normalize_bounds(bounds)
    gdal_translate_bin = shutil.which("gdal_translate")

    with tempfile.TemporaryDirectory(prefix="geopdf_") as tmpdir:
        in_pdf = os.path.join(tmpdir, "input_map.pdf")
        out_pdf = os.path.join(tmpdir, "geo_map.pdf")
        with open(in_pdf, "wb") as f:
            f.write(pdf_bytes)

        # 1. Coba via GDAL CLI (jika driver PDF aktif di build GDAL)
        if gdal_translate_bin:
            cmd = [
                gdal_translate_bin,
                "-of", "PDF",
                "-a_srs", "EPSG:4326",
                "-a_ullr", str(left), str(top), str(right), str(bottom),
                "-co", f"DPI={int(max(dpi, 72))}",
                "-co", f"TITLE={nama_proyek or 'Peta Kartografi'}",
                "-co", f"SUBJECT=Peta {kode_peta}".strip(),
                in_pdf,
                out_pdf,
            ]
            try:
                proc = subprocess.run(cmd, capture_output=True, timeout=20, check=False)
                if proc.returncode == 0 and os.path.exists(out_pdf) and os.path.getsize(out_pdf) > 0:
                    with open(out_pdf, "rb") as f:
                        return f.read()
            except Exception:
                pass

        # 2. Coba via Python osgeo.gdal (bila driver PDF tersedia)
        if _gdal is not None and _osr is not None:
            try:
                drv = _gdal.GetDriverByName("PDF")
                if drv is not None:
                    srs = _osr.SpatialReference()
                    srs.ImportFromEPSG(4326)
                    opts = _gdal.TranslateOptions(
                        format="PDF",
                        outputSRS=srs.ExportToWkt(),
                        outputBounds=[left, bottom, right, top],
                        creationOptions=[f"DPI={int(max(dpi, 72))}"],
                    )
                    ds = _gdal.Translate(out_pdf, in_pdf, options=opts)
                    if ds is not None:
                        ds.FlushCache()
                        ds = None
                        if os.path.exists(out_pdf) and os.path.getsize(out_pdf) > 0:
                            with open(out_pdf, "rb") as f:
                                return f.read()
            except Exception:
                pass

    return pdf_bytes


def _fetch_bytes_aman(url: str, timeout: float = 8.0, allow_insecure_ssl: bool = False, referer: str = ""):
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) GeoProspectKartografi/1.0",
        "Accept": "image/png,image/*,application/json,*/*;q=0.8",
    }
    if referer:
        headers["Referer"] = referer
        headers["Origin"] = referer.rstrip("/")
    req = urllib.request.Request(url, headers=headers)
    ctx = ssl._create_unverified_context() if allow_insecure_ssl else None
    with urllib.request.urlopen(req, timeout=timeout, context=ctx) as resp:
        ctype = (resp.headers.get("Content-Type") or "").lower()
        data = resp.read()
        if "image" not in ctype and not data.startswith(b"\x89PNG"):
            return None
        return data


def _fetch_json_aman(url: str, timeout: float = 6.5, allow_insecure_ssl: bool = False, referer: str = ""):
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) GeoProspectKartografi/1.0",
        "Accept": "application/json,*/*;q=0.8",
    }
    if referer:
        headers["Referer"] = referer
    req = urllib.request.Request(url, headers=headers)
    ctx = ssl._create_unverified_context() if allow_insecure_ssl else None
    with urllib.request.urlopen(req, timeout=timeout, context=ctx) as resp:
        raw = resp.read().decode("utf-8", errors="ignore")
        return json.loads(raw)


def _discover_arcgis_services(base_url: str, keywords, max_services: int = 4):
    clean_base = (base_url or "").strip().rstrip("/")
    if not clean_base:
        return []
    now = time.time()
    cached = _CACHE_ARCGIS_DIR.get(clean_base)
    if cached and (now - cached["ts"]) < _TTL_WEB_DETIK:
        services = cached["services"]
    else:
        services = []
        queue = [clean_base]
        visited = set()
        while queue and len(visited) < 20:
            cur = queue.pop(0)
            if cur in visited:
                continue
            visited.add(cur)
            sep = "&" if "?" in cur else "?"
            data = None
            for insecure in (False, True):
                try:
                    data = _fetch_json_aman(f"{cur}{sep}f=json", timeout=6.5, allow_insecure_ssl=insecure, referer=clean_base)
                    if isinstance(data, dict):
                        break
                except Exception:
                    continue
            if not isinstance(data, dict):
                continue
            for svc in (data.get("services") or []):
                name = str(svc.get("name") or "").strip()
                stype = str(svc.get("type") or "").strip()
                if name and stype in ("MapServer", "ImageServer"):
                    if cur == clean_base:
                        services.append(f"{clean_base}/{name}/{stype}")
                    else:
                        prefix = cur.split("/services/", 1)[-1].strip("/")
                        full_name = name if name.startswith(prefix + "/") else f"{prefix}/{name}"
                        services.append(f"{clean_base}/{full_name}/{stype}")
            for folder in (data.get("folders") or [])[:12]:
                f_clean = str(folder).strip("/")
                if f_clean:
                    queue.append(f"{clean_base}/{urllib.parse.quote(f_clean)}")
        services = list(dict.fromkeys(services))
        _CACHE_ARCGIS_DIR[clean_base] = {"ts": now, "services": services}

    kws = [str(k).lower() for k in (keywords or []) if str(k).strip()]
    matched = [s for s in services if any(k in s.lower() for k in kws)]
    return matched[:max_services]


def _discover_wms_layers(base_url: str, keyword: str):
    key = base_url.strip()
    now = time.time()
    cached = _CACHE_WMS_CAPABILITIES.get(key)
    if cached and (now - cached["ts"]) < _TTL_WEB_DETIK:
        names = cached["names"]
    else:
        sep = "&" if "?" in key else "?"
        cap_url = f"{key}{sep}SERVICE=WMS&REQUEST=GetCapabilities"
        names = []
        for insecure in (False, True):
            try:
                req = urllib.request.Request(cap_url, headers={"User-Agent": "GeoProspectKartografi/1.0"})
                ctx = ssl._create_unverified_context() if insecure else None
                with urllib.request.urlopen(req, timeout=6.0, context=ctx) as resp:
                    xml_bytes = resp.read()
                root = ET.fromstring(xml_bytes)
                for elem in root.iter():
                    if elem.tag.endswith("Name") and elem.text:
                        t = elem.text.strip()
                        if t and t not in names:
                            names.append(t)
                break
            except Exception:
                continue
        _CACHE_WMS_CAPABILITIES[key] = {"ts": now, "names": names}

    kw = (keyword or "").lower()
    matched = [n for n in names if kw and kw in n.lower()]
    return matched[:2] if matched else names[:1]


def _validasi_overlay_ada_isi(rgba_arr, min_opaque_ratio: float = 0.002) -> bool:
    if rgba_arr is None or not isinstance(rgba_arr, np.ndarray) or rgba_arr.ndim != 3 or rgba_arr.shape[2] < 4:
        return False
    alpha = rgba_arr[:, :, 3]
    opaque_ratio = float(np.count_nonzero(alpha > 20)) / float(max(alpha.size, 1))
    return opaque_ratio >= min_opaque_ratio


def _build_arcgis_export_urls(base_url: str, bbox_str: str, width: int, height: int, layers_cfg: str = ""):
    clean = base_url.strip().rstrip("/")
    if not clean or clean.endswith("/rest/services"):
        return []
    export_base = clean if clean.endswith(("/export", "/exportImage")) else (
        f"{clean}/exportImage" if clean.endswith("/ImageServer") else f"{clean}/export"
    )
    layer_opts = [layers_cfg] if layers_cfg else ["show"]
    if not clean.endswith("/ImageServer"):
        layer_opts = list(dict.fromkeys([*layer_opts, "show", "show:0", ""]))
    urls = []
    for lyr in layer_opts:
        params = {
            "bbox": bbox_str,
            "bboxSR": "4326",
            "imageSR": "4326",
            "size": f"{width},{height}",
            "format": "png32",
            "transparent": "true",
            "f": "image",
        }
        if lyr:
            params["layers"] = lyr
        sep = "&" if "?" in export_base else "?"
        urls.append(f"{export_base}{sep}{urllib.parse.urlencode(params)}")
    return urls


def _ambil_layer_web_regulasi(kode: str, bounds, width: int = 1200, height: int = 900, ttl_detik: int = _TTL_WEB_DETIK):
    left, right, bottom, top = _normalize_bounds(bounds)
    key = f"{kode}_{round(left, 4)}_{round(right, 4)}_{round(bottom, 4)}_{round(top, 4)}_{width}x{height}"
    now = time.time()
    cached = _CACHE_WEB_REGULASI.get(key)
    if cached and (now - cached["ts"]) < ttl_detik:
        return cached["img"], cached["status"]

    bbox_str = f"{left},{bottom},{right},{top}"
    keyword_kode = {
        "13": "kawasan",
        "14": "apl",
        "15": "piaps",
        "16": "pippib",
        "17": "pptpkh",
        "18": "rtrw",
    }.get(kode, "")

    candidates = []
    for cfg in ENDPOINT_WEB_REGULASI.get(kode, []):
        kind = cfg.get("type", "wms")
        if kind == "arcgis_auto":
            svcs = _discover_arcgis_services(cfg.get("base", ""), cfg.get("keywords") or [])
            for svc_url in svcs:
                for exp_url in _build_arcgis_export_urls(svc_url, bbox_str, width, height, "show"):
                    candidates.append((exp_url, svc_url))
            continue

        base_url = (cfg.get("url") or "").strip()
        if not base_url:
            continue
        if kind == "arcgis_export":
            for exp_url in _build_arcgis_export_urls(base_url, bbox_str, width, height, str(cfg.get("layers") or "")):
                candidates.append((exp_url, base_url))
        else:
            raw_layers = [x.strip() for x in str(cfg.get("layers") or "").split(",") if x.strip()]
            discovered = _discover_wms_layers(base_url, keyword_kode)
            layer_candidates = raw_layers + [d for d in discovered if d not in raw_layers]
            for lyr in layer_candidates[:4]:
                for ver, crs_key, bbox_val in [
                    ("1.3.0", "CRS", f"{bottom},{left},{top},{right}"),
                    ("1.1.1", "SRS", f"{left},{bottom},{right},{top}"),
                ]:
                    params = {
                        "SERVICE": "WMS", "VERSION": ver, "REQUEST": "GetMap",
                        "LAYERS": lyr, "STYLES": "", crs_key: "EPSG:4326",
                        "BBOX": bbox_val, "WIDTH": str(width), "HEIGHT": str(height),
                        "FORMAT": "image/png", "TRANSPARENT": "TRUE",
                    }
                    sep = "&" if "?" in base_url else "?"
                    candidates.append((f"{base_url}{sep}{urllib.parse.urlencode(params)}", base_url))

    last_err = "no-endpoint"
    for url, ref_url in candidates:
        for insecure in (False, True):
            try:
                raw = _fetch_bytes_aman(url, timeout=8.0, allow_insecure_ssl=insecure, referer=ref_url)
                if raw:
                    arr = np.asarray(Image.open(io.BytesIO(raw)).convert("RGBA"), dtype=np.uint8)
                    if _validasi_overlay_ada_isi(arr):
                        status = "live_insecure_ssl" if insecure else "live_ok"
                        _CACHE_WEB_REGULASI[key] = {"ts": now, "img": arr, "status": status}
                        return arr, status
                    last_err = "empty_png"
            except Exception as exc:
                last_err = type(exc).__name__
                continue

    status_err = f"unavailable:{last_err}"
    _CACHE_WEB_REGULASI[key] = {"ts": now, "img": None, "status": status_err}
    return None, status_err


def _rgb_to_hex(rgb):
    r, g, b = [int(np.clip(v, 0, 255)) for v in rgb[:3]]
    return f"#{r:02x}{g:02x}{b:02x}"


def _identify_label_kh_ringan(bounds, ttl_detik: int = _TTL_WEB_DETIK):
    left, right, bottom, top = _normalize_bounds(bounds)
    cx, cy = 0.5 * (left + right), 0.5 * (bottom + top)
    key = f"id_kh_{round(cx, 3)}_{round(cy, 3)}"
    now = time.time()
    cached = _CACHE_IDENTIFY_KH.get(key)
    if cached and (now - cached["ts"]) < ttl_detik:
        return cached["labels"]

    params = {
        "f": "json",
        "geometry": f"{cx},{cy}",
        "geometryType": "esriGeometryPoint",
        "sr": "4326",
        "layers": "all",
        "tolerance": "3",
        "mapExtent": f"{left},{bottom},{right},{top}",
        "imageDisplay": "800,600,96",
        "returnGeometry": "false",
    }
    url = f"{SIGAP_KWSHUTAN_MAPSERVER}/identify?{urllib.parse.urlencode(params)}"
    labels = []
    for insecure in (False, True):
        try:
            data = _fetch_json_aman(url, timeout=4.5, allow_insecure_ssl=insecure, referer=SIGAP_KWSHUTAN_MAPSERVER)
            results = (data or {}).get("results") or []
            for res in results[:6]:
                attrs = res.get("attributes") or {}
                for k_attr in ("FUNGSI", "KAWASAN", "REMARK", "NAMOBJ", "KET", "KETERANGAN", "STATUS"):
                    for ak, av in attrs.items():
                        if k_attr in str(ak).upper() and av:
                            txt = str(av).strip()
                            if txt and txt not in labels:
                                labels.append(txt)
            break
        except Exception:
            continue
    _CACHE_IDENTIFY_KH[key] = {"ts": now, "labels": labels}
    return labels


def _ekstrak_legenda_dari_overlay_kh(rgba_arr, bounds=None, kode: str = "13", max_items: int = 6):
    if rgba_arr is None or not isinstance(rgba_arr, np.ndarray) or rgba_arr.ndim != 3 or rgba_arr.shape[2] < 4:
        return []
    alpha = rgba_arr[:, :, 3]
    mask = alpha > 40
    if not np.any(mask):
        return []

    px_all = rgba_arr[mask, :3].astype(np.float32)
    total_all = max(float(px_all.shape[0]), 1.0)

    white_mask = (px_all[:, 0] >= 238) & (px_all[:, 1] >= 238) & (px_all[:, 2] >= 238)
    white_ratio = float(np.count_nonzero(white_mask)) / total_all

    spread = np.max(px_all, axis=1) - np.min(px_all, axis=1)
    px_zona = px_all[spread > 20]
    if px_zona.shape[0] < 10:
        px_zona = np.empty((0, 3), dtype=np.float32)

    ref_rgb = np.array(
        [[int(h[1:3], 16), int(h[3:5], 16), int(h[5:7], 16)] for h, _ in _REF_WARNA_KH],
        dtype=np.float32,
    )
    id_labels = _identify_label_kh_ringan(bounds) if (bounds is not None and kode == "13") else []

    items = []
    seen_labels = set()

    if px_zona.shape[0] >= 10:
        q = np.clip(px_zona // 32, 0, 7).astype(np.int32)
        keys, counts = np.unique(q[:, 0] * 64 + q[:, 1] * 8 + q[:, 2], return_counts=True)
        order = np.argsort(-counts)
        total_zona = max(float(px_zona.shape[0]), 1.0)
        for idx in order:
            if len(items) >= max_items:
                break
            if (counts[idx] / total_zona) < 0.025:
                continue
            k = int(keys[idx])
            qr, qg, qb = (k // 64) * 32 + 16, ((k % 64) // 8) * 32 + 16, (k % 8) * 32 + 16
            rgb_vec = np.array([qr, qg, qb], dtype=np.float32)
            dists = np.linalg.norm(ref_rgb - rgb_vec, axis=1)
            best_i = int(np.argmin(dists))
            ref_hex, ref_label = _REF_WARNA_KH[best_i]
            if ref_hex == "#ffffff":
                continue
            hex_aktual = _rgb_to_hex(rgb_vec) if dists[best_i] > 55 else ref_hex
            if dists[best_i] <= 95:
                label_final = ref_label
            elif len(items) < len(id_labels):
                label_final = id_labels[len(items)][:34]
            else:
                label_final = f"Zona ({hex_aktual.upper()})"
            if label_final in seen_labels:
                continue
            seen_labels.add(label_final)
            items.append({"kind": "patch", "color": hex_aktual, "label": label_final})

    if kode in ("13", "14") and white_ratio >= 0.015 and len(items) < max_items:
        lbl_apl = "APL / Area Penggunaan Lain" if kode == "13" else "APL / Area Sekitar"
        if lbl_apl not in seen_labels:
            items.append({"kind": "patch", "color": "#ffffff", "edgecolor": "#0f172a", "label": lbl_apl})

    return items


def _siapkan_gdf_4326(gdf):
    if gdf is None or getattr(gdf, "empty", True):
        return None
    out = gdf[gdf.geometry.notnull() & ~gdf.geometry.is_empty].copy()
    if out.empty:
        return None
    try:
        if out.crs is None:
            out = out.set_crs("EPSG:4326")
        elif str(out.crs).upper() not in ("EPSG:4326", "OGC:CRS84"):
            out = out.to_crs("EPSG:4326")
    except Exception:
        pass
    return out


def _muat_gdf_regulasi_lokal(kode: str, layers_vektor=None):
    key_reg = KEY_MAP_REGULASI.get(kode, "")
    if layers_vektor is not None:
        if gpd is not None and hasattr(layers_vektor, "empty"):
            gdf = _siapkan_gdf_4326(layers_vektor)
            if gdf is not None:
                return gdf
        elif isinstance(layers_vektor, dict):
            for k in (kode, key_reg, ALIAS_TO_KODE_REGULASI.get(key_reg, "")):
                val = layers_vektor.get(k)
                if val is not None and hasattr(val, "empty"):
                    gdf = _siapkan_gdf_4326(val)
                    if gdf is not None:
                        return gdf
        elif isinstance(layers_vektor, (list, tuple)):
            for item in layers_vektor:
                if hasattr(item, "empty"):
                    gdf = _siapkan_gdf_4326(item)
                    if gdf is not None:
                        return gdf

    if gpd is None:
        return None
    folder = os.environ.get("REGULASI_LOCAL_DIR", "data/regulasi")
    if not os.path.isdir(folder):
        return None
    keywords = {
        "13": ["kawasan_hutan", "kwshutan", "kh", "hutan", "sigap"],
        "14": ["apl", "kawasan_lain", "sekitar"],
        "15": ["piaps"],
        "16": ["pippib"],
        "17": ["pptpkh"],
        "18": ["rtrw", "pola_ruang", "gistaru"],
    }.get(kode, [])
    kandidat_files = []
    for ext in ("*.shp", "*.geojson", "*.json", "*.gpkg"):
        kandidat_files.extend(glob.glob(os.path.join(folder, ext)))
    for fp in kandidat_files:
        low = os.path.basename(fp).lower()
        if any(kw in low for kw in keywords):
            try:
                gdf = _siapkan_gdf_4326(gpd.read_file(fp))
                if gdf is not None:
                    return gdf
            except Exception:
                continue
    return None


def _warna_kelas_regulasi(kode: str, label_val: str, idx: int):
    low = str(label_val or "").lower()
    if "apl" in low or "penggunaan lain" in low or "non kawasan" in low:
        return "#ffffff"
    if kode == "13":
        for k, hex_c in WARNA_KAWASAN_HUTAN.items():
            if k in low:
                return hex_c
        if "lindung" in low:
            return "#2e7d32"
        if "terbatas" in low:
            return "#8bc34a"
        if "produksi" in low:
            return "#c0ca33"
        if "konservasi" in low or "cagar" in low or "suaka" in low or "taman" in low:
            return "#6a1b9a"
    palet = ["#2e7d32", "#8bc34a", "#fbc02d", "#0288d1", "#d84315", "#6a1b9a", "#8d6e63", "#90a4ae"]
    return palet[idx % len(palet)]


def _plot_gdf_regulasi_berwarna(ax, gdf_reg, kode: str, bounds):
    if gdf_reg is None or getattr(gdf_reg, "empty", True):
        return []
    left, right, bottom, top = _normalize_bounds(bounds)
    try:
        gdf_clip = gdf_reg.cx[left:right, bottom:top]
        if gdf_clip.empty:
            return []
    except Exception:
        gdf_clip = gdf_reg

    kol_kandidat = ["keterangan", "namobj", "fungsi", "kawasan", "status", "remark", "jenis", "pola_ruang", "kelas"]
    cols_lower = {str(c).lower(): c for c in gdf_clip.columns}
    kol_aktif = next((cols_lower[k] for k in kol_kandidat if k in cols_lower), None)

    legend_items = []
    if kol_aktif:
        vals = [v for v in gdf_clip[kol_aktif].dropna().astype(str).str.strip().unique() if v and v.lower() not in ("nan", "none", "-")]
        for i, val in enumerate(vals[:7]):
            sub = gdf_clip[gdf_clip[kol_aktif].astype(str).str.strip() == val]
            if sub.empty:
                continue
            warna = _warna_kelas_regulasi(kode, val, i)
            try:
                sub.plot(ax=ax, facecolor=warna, edgecolor="#1f2937", linewidth=0.55, alpha=0.72, zorder=3)
            except Exception:
                continue
            legend_items.append({"kind": "patch", "color": warna, "edgecolor": "#0f172a", "label": val[:34]})
    else:
        warna = _warna_kelas_regulasi(kode, "", 0)
        try:
            gdf_clip.plot(ax=ax, facecolor=warna, edgecolor="#1f2937", linewidth=0.65, alpha=0.65, zorder=3)
            legend_items.append({"kind": "patch", "color": warna, "edgecolor": "#0f172a", "label": "Zona Regulasi"})
        except Exception:
            pass
    return legend_items


def _bangun_legenda_regulasi_sinkron(kode: str, web_status: str, ada_overlay_isi: bool, gdf_items: list, web_img=None, bounds=None):
    if gdf_items:
        return list(gdf_items[:6])

    if web_status.startswith("live") and ada_overlay_isi and web_img is not None:
        detected = _ekstrak_legenda_dari_overlay_kh(web_img, bounds=bounds, kode=kode, max_items=5)
        return list(detected)

    if web_status.startswith("live") and not ada_overlay_isi:
        return [{"kind": "patch", "color": "#f59e0b", "label": "Status: SIGAP Kosong"}]
    return [{"kind": "patch", "color": "#dc2626", "label": "Status: SIGAP Offline"}]


def fmt_id(val, dec=2):
    if val is None or (isinstance(val, (float, np.floating)) and np.isnan(val)):
        return "-"
    s = f"{float(val):,.{dec}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def format_dms(val, is_lat=True, include_sec=True):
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
        return "Alwi Assalam (Misal)"
    if teks.lower().startswith("digambar oleh:"):
        teks = teks.split(":", 1)[1].strip()
    if teks.lower() in ("tim geologi / sistem otomatis", "tim geologi", "sistem otomatis"):
        return "Alwi Assalam (Misal)"
    return teks


def _format_alamat_ala_gmaps(addr: dict, display_name: str = "") -> str:
    if not isinstance(addr, dict):
        return " ".join(str(display_name or "").split()).strip()
    desa = addr.get("village") or addr.get("hamlet") or addr.get("suburb") or addr.get("neighbourhood") or ""
    kec = addr.get("district") or addr.get("subdistrict") or addr.get("city_district") or addr.get("county") or ""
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
                    "lat": round(lat_c, 4), "lon": round(lon_c, 4),
                    "format": "jsonv2", "zoom": 10, "addressdetails": 1, "accept-language": "id",
                })
            )
            req = urllib.request.Request(url_nom, headers={"User-Agent": "GeoProspectKartografi/1.0"})
            with urllib.request.urlopen(req, timeout=3.5) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            alamat = _format_alamat_ala_gmaps(data.get("address") or {}, data.get("display_name") or "")
            if alamat:
                _CACHE_ALAMAT_SHP[key] = alamat
                return alamat
        except Exception:
            pass

    lon_u, lat_u = titik[0]
    fallback = f"Blok {nama_proyek} ({format_dms(lat_u, True, False)}, {format_dms(lon_u, False, False)})"
    _CACHE_ALAMAT_SHP[f"{round(lat_u, 3)}_{round(lon_u, 3)}"] = fallback
    return fallback


def _ada_data_survei(df_float=None, df_outcrop=None, df_recon=None, df_trap=None, jalur_lacak=None):
    for df in (df_float, df_outcrop, df_recon, df_trap):
        if df is not None and not getattr(df, "empty", True):
            return True
    return bool(jalur_lacak)


def _daftar_sumber_peta(kode, gdf_roi=None, tampilkan_polygon_shp=True, ada_survei=False, jaringan_osm=None, ada_reg_lokal=False):
    sumber = []
    if kode in KEY_MAP_REGULASI:
        if ada_reg_lokal:
            sumber.append("Layer Regulasi SHP/GeoJSON")
        elif kode == "17":
            sumber.append("Kemenhut PPTPKH REV IV")
        else:
            sumber.append("Kemenhut SIGAP / KWSHUTAN")
        if kode == "18":
            sumber.append("ATR/BPN RTRW & GISTARU")
    else:
        if kode in ("3", "4"):
            sumber.append("ESDM Geologi Indonesia")

    sumber.extend([
        "BIG RBI & DEMNAS",
        "ESA Sentinel-1 SAR (GEE)",
        "ESA Sentinel-2 MSI (GEE)",
        "USGS Landsat 8/9 OLI-TIRS",
        "Esri World Imagery",
    ])
    if kode == "10":
        sumber.append("ISRIC SoilGrids")

    if jaringan_osm and (jaringan_osm.get("jalan_utama_lon") or jaringan_osm.get("jalan_lokal_lon") or jaringan_osm.get("jalan_lon")):
        sumber.append("OpenStreetMap (OSM)")
    if tampilkan_polygon_shp and gdf_roi is not None and not getattr(gdf_roi, "empty", True):
        sumber.append("Polygon SHP Tapak Proyek")
    if ada_survei:
        sumber.append("Survei Lapangan (GPS/Sampel)")

    out = []
    seen = set()
    for s in sumber:
        st = " ".join(str(s or "").split()).strip()
        if st and st.lower() not in seen:
            seen.add(st.lower())
            out.append(st)
    return out[:9]


def _ekstrak_rings_geojson(geom):
    if not isinstance(geom, dict):
        return []
    gtype = geom.get("type")
    coords = geom.get("coordinates") or []
    rings = []
    if gtype == "Polygon" and coords:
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
    if rx1 < x0 - margin_deg or rx0 > x1 + margin_deg or ry1 < y0 - margin_deg or ry0 > y1 + margin_deg:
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
    for path in (
        "data/batas_inset_gorontalo.geojson",
        "data/batas_admin.geojson",
        "assets/batas_inset.geojson",
        "batas_inset_gorontalo.geojson",
    ):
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
            coords = [
                [(pt["lon"], pt["lat"]) for pt in mem["geometry"] if "lon" in pt and "lat" in pt]
                for mem in (el.get("members") or [])
                if mem.get("role") in ("outer", "") and mem.get("geometry")
            ]
            coords = [c for c in coords if len(c) >= 3]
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
    x0, x1 = int(math.floor(x_min_f)), int(math.floor(x_max_f))
    y0, y1 = int(math.floor(y_min_f)), int(math.floor(y_max_f))
    if (x1 - x0 + 1) > 8 or (y1 - y0 + 1) > 8:
        zoom = max(6, zoom - 1)
        x_min_f, y_max_f = _lonlat_to_tile(ix0, iy0, zoom)
        x_max_f, y_min_f = _lonlat_to_tile(ix1, iy1, zoom)
        x0, x1 = int(math.floor(x_min_f)), int(math.floor(x_max_f))
        y0, y1 = int(math.floor(y_min_f)), int(math.floor(y_max_f))
    cols, rows, tile_sz = x1 - x0 + 1, y1 - y0 + 1, 256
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
    px0 = max(0, min(int(round((x_min_f - x0) * tile_sz)), canvas.width - 1))
    px1 = max(px0 + 1, min(int(round((x_max_f - x0) * tile_sz)), canvas.width))
    py0 = max(0, min(int(round((y_min_f - y0) * tile_sz)), canvas.height - 1))
    py1 = max(py0 + 1, min(int(round((y_max_f - y0) * tile_sz)), canvas.height))
    arr = np.asarray(canvas.crop((px0, py0, px1, py1)).resize((640, 360), Image.Resampling.BILINEAR), dtype=np.uint8)
    _CACHE_SATELIT_INSET[key] = arr
    return arr


def _mask_daratan_dari_satelit(sat_arr):
    if sat_arr is None:
        return None
    f = sat_arr.astype(np.float32) / 255.0
    r, g, b = f[:, :, 0], f[:, :, 1], f[:, :, 2]
    return ~((b > r + 0.04) & (b > g - 0.02) & (r < 0.42))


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
        vmin, vmax = float(np.min(valid)), float(np.max(valid))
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
    meters_per_deg = 111319.5 * max(np.cos(np.radians(0.5 * (bottom + top))), 1e-3)
    width_m = abs(right - left) * meters_per_deg
    denom = max(1000.0, round((width_m / max(axes_width_inch * 0.0254, 1e-5)) / 1000.0) * 1000.0)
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
    best_lines, best_fs = raw.splitlines(), min_fontsize
    for fs in np.linspace(max_fontsize, min_fontsize, int(max((max_fontsize - min_fontsize) * 4 + 1, 2))):
        avg_char_px = max(fs * fig.dpi / 72.0 * (0.60 if uppercase else 0.52), 2.4)
        wrap_width = max(int(box_w_px / avg_char_px), 14)
        lines = []
        for para in raw.splitlines():
            lines.extend(textwrap.wrap(para, width=wrap_width) or [para])
        if len(lines) > max_lines:
            lines = lines[:max_lines]
            lines[-1] = lines[-1][: max(len(lines[-1]) - 1, 1)].rstrip() + "…"
        txt_str = "\n".join(lines)
        if renderer is not None:
            t_tmp = ax.text(x, y, txt_str, fontsize=fs, fontweight=fontweight, ha=ha, va=va, linespacing=linespacing, alpha=0.0, clip_on=True)
            bb = t_tmp.get_window_extent(renderer=renderer)
            t_tmp.remove()
            if bb.width <= box_w_px and bb.height <= box_h_px:
                best_lines, best_fs = lines, float(fs)
                break
        best_lines, best_fs = lines, float(fs)
    ax.text(x, y, "\n".join(best_lines), fontsize=best_fs, fontweight=fontweight, color=color, ha=ha, va=va, linespacing=linespacing, clip_on=True)


def _gambar_digambar_oleh_adaptif(fig, ax_foot, nama_penulis, y_center=0.35, box_h_axes=0.62, target_fontsize=7.6):
    raw = " ".join(str(nama_penulis or "").split()).strip()
    if raw.lower().startswith("digambar oleh:"):
        raw = raw.split(":", 1)[1].strip()
    is_fallback = (not raw) or (raw.lower() in ("tim geologi / sistem otomatis", "tim geologi", "sistem otomatis"))
    nama_tampil = "Alwi Assalam (Misal)" if is_fallback else raw
    label_kecil = "Digambar Oleh:"

    ax_foot.text(
        0.5, 0.90, label_kecil,
        fontsize=4.9, fontweight="bold", fontfamily="DejaVu Sans",
        color="#475569", ha="center", va="top", clip_on=True,
    )

    ax_pos = ax_foot.get_position()
    fig_w, fig_h = fig.get_size_inches()
    box_w_px = max(ax_pos.width * 0.95 * fig_w * fig.dpi, 12.0)
    renderer = _get_renderer(fig)

    fs = float(target_fontsize)
    lines = textwrap.wrap(nama_tampil, width=26) or [nama_tampil]
    if len(lines) > 2:
        lines = [lines[0], " ".join(lines[1:])]
    teks_nama = "\n".join(lines)

    if renderer is not None:
        t_tmp = ax_foot.text(
            0.5, y_center, teks_nama, fontsize=fs, fontweight="bold",
            fontfamily="DejaVu Sans", ha="center", va="center",
            linespacing=0.98, alpha=0.0, clip_on=True,
        )
        bb = t_tmp.get_window_extent(renderer=renderer)
        t_tmp.remove()
        if bb.width > box_w_px * 1.12 and len(lines) == 1 and len(nama_tampil) > 16:
            wrapped = textwrap.wrap(nama_tampil, width=max(12, len(nama_tampil) // 2 + 2))
            if len(wrapped) >= 2:
                teks_nama = "\n".join([wrapped[0], " ".join(wrapped[1:])])

    ax_foot.text(
        0.5, y_center, teks_nama, fontsize=fs, fontweight="bold",
        fontfamily="DejaVu Sans", color="#0f172a", ha="center", va="center",
        linespacing=0.98, clip_on=True,
    )


def _gambar_daftar_sumber_satu_baris(ax_src, items):
    ax_src.set_xlim(0, 1)
    ax_src.set_ylim(0, 1)
    ax_src.text(
        0.035, 0.965, "SUMBER PETA",
        fontsize=7.6, fontweight="bold", fontfamily="DejaVu Sans",
        va="top", ha="left", color="#0f172a", clip_on=True,
    )
    bersih = [" ".join(str(s).split()).strip() for s in (items or []) if str(s or "").strip()][:9]
    if not bersih:
        return

    half = (len(bersih) + 1) // 2
    col_left = bersih[:half]
    col_right = bersih[half:]

    ax_src.plot([0.502, 0.502], [0.04, 0.85], color="#cbd5e1", lw=0.65, zorder=2)

    def _build_wrapped_entries(col_items, start_num, wrap_chars):
        entries = []
        for idx, nama in enumerate(col_items):
            num = start_num + idx
            prefix = f"{num}. "
            wrapped = textwrap.wrap(nama, width=wrap_chars) or [nama]
            first = prefix + wrapped[0]
            rest = ["   " + ln for ln in wrapped[1:]]
            entries.append("\n".join([first, *rest]))
        return entries

    left_entries = _build_wrapped_entries(col_left, 1, 21)
    right_entries = _build_wrapped_entries(col_right, half + 1, 21)

    total_lines = max(
        sum(e.count("\n") + 1 for e in left_entries),
        sum(e.count("\n") + 1 for e in right_entries),
        1,
    )
    fs = 5.4 if total_lines <= 8 else (4.95 if total_lines <= 10 else 4.55)
    usable_h = 0.80
    step = usable_h / max(total_lines, 1)

    def _draw_entries(entries, x_start):
        cur_y = 0.83
        for ent in entries:
            n_ln = ent.count("\n") + 1
            block_h = n_ln * step
            y_mid = cur_y - block_h * 0.5
            ax_src.text(
                x_start, y_mid, ent,
                fontsize=fs, fontweight="medium", fontfamily="DejaVu Sans",
                va="center", ha="left", color="#0f172a", linespacing=1.04, clip_on=True,
            )
            cur_y -= block_h

    _draw_entries(left_entries, 0.025)
    _draw_entries(right_entries, 0.520)


def _render_metadata_blocks(fig, ax, blocks, pad_x=0.04, top_y=0.96, bot_y=0.04, gap=0.025):
    valid_blocks = [(str(lbl), " ".join(str(val or "").split()).strip(), opts) for lbl, val, opts in blocks if " ".join(str(val or "").split()).strip()]
    if not valid_blocks:
        return
    n = len(valid_blocks)
    base_h = (max(top_y - bot_y, 0.1) - gap * max(n - 1, 0)) / n
    cur_y = top_y
    for idx, (lbl, val, opts) in enumerate(valid_blocks):
        y_bot = cur_y - base_h
        if idx > 0:
            ax.plot([pad_x, 1.0 - pad_x], [cur_y + gap * 0.5, cur_y + gap * 0.5], color="#cbd5e1", lw=0.6)
        lbl_h = min(0.065, base_h * 0.30)
        val_h = max(base_h - lbl_h, 0.04)
        ax.text(pad_x, cur_y - 0.01, lbl, fontsize=4.9, fontweight="bold", color="#64748b", ha="left", va="top", clip_on=True)
        _fit_text_in_box(
            fig, ax, val, x=0.5, y=y_bot + val_h * 0.52,
            box_w_axes=(1.0 - 2.0 * pad_x), box_h_axes=val_h * 0.92,
            max_fontsize=opts.get("max_fs", 7.2), min_fontsize=opts.get("min_fs", 4.1),
            max_lines=opts.get("max_lines", 3), fontweight=opts.get("weight", "normal"),
            color=opts.get("color", "#111827"), ha="center", va="center",
            linespacing=1.08, uppercase=opts.get("upper", False),
        )
        cur_y = y_bot - gap


def _gambar_kompas_dan_skala_estetik(ax_scale, view_bounds, rasio_str):
    ax_scale.set_xlim(0, 1)
    ax_scale.set_ylim(0, 1)
    cx_n, y_base, y_tip, half_w = 0.50, 0.67, 0.82, 0.044
    ax_scale.plot([cx_n - 0.082, cx_n + 0.082], [y_base, y_base], color="#475569", lw=0.65, zorder=3)
    ax_scale.plot([cx_n, cx_n], [y_base - 0.028, y_tip], color="#111827", lw=0.7, zorder=3)
    ax_scale.add_patch(Polygon([[cx_n, y_tip], [cx_n - half_w, y_base], [cx_n, y_base + 0.018]], closed=True, facecolor="#111827", edgecolor="#111827", lw=0.6, zorder=5))
    ax_scale.add_patch(Polygon([[cx_n, y_tip], [cx_n + half_w, y_base], [cx_n, y_base + 0.018]], closed=True, facecolor="#FFFFFF", edgecolor="#111827", lw=0.6, zorder=5))
    ax_scale.text(cx_n, y_tip + 0.015, "N", ha="center", va="bottom", fontsize=7.0, fontweight="bold", color="#111827", zorder=6)

    vx0, vx1, vy0, vy1 = view_bounds
    lebar_km = (vx1 - vx0) * max(111.32 * np.cos(np.radians(0.5 * (vy0 + vy1))), 1e-5)
    skala_km = min([0.2, 0.5, 1, 2, 5, 10, 20], key=lambda k: abs(k - lebar_km * 0.35))
    x0, w_bar, y_bar, h_bar = 0.22, 0.56, 0.35, 0.062
    seg_w = w_bar / 4
    for i in range(4):
        ax_scale.add_patch(Rectangle((x0 + i * seg_w, y_bar), seg_w, h_bar, facecolor=("#111827" if i % 2 == 0 else "#FFFFFF"), edgecolor="#111827", lw=0.65, zorder=5))
    for i in range(5):
        xk = x0 + i * seg_w
        ax_scale.plot([xk, xk], [y_bar - 0.016, y_bar + h_bar + 0.016], color="#111827", lw=0.55, zorder=6)
    mid_val = skala_km / 2.0
    lbl_y = y_bar + h_bar + 0.036
    ax_scale.text(x0, lbl_y, "0", ha="center", va="bottom", fontsize=5.2, color="#111827")
    ax_scale.text(x0 + w_bar * 0.5, lbl_y, fmt_id(mid_val, 1 if (mid_val % 1 != 0) else 0), ha="center", va="bottom", fontsize=5.2, color="#111827")
    ax_scale.text(x0 + w_bar, lbl_y, f"{fmt_id(skala_km, 1 if skala_km < 1 else 0)} km", ha="center", va="bottom", fontsize=5.2, fontweight="bold", color="#111827")
    ax_scale.text(0.5, 0.14, f"Skala: {rasio_str}", ha="center", va="center", fontsize=6.4, fontweight="bold", color="#111827")


def _ekstrak_lineaments_aman(dem_arr, bounds, struct_arr=None):
    if dem_arr is None or not np.isfinite(dem_arr).any():
        return []
    left, right, bottom, top = _normalize_bounds(bounds)
    ext_or_b = bounds if hasattr(bounds, "left") else [left, bottom, right, top]
    try:
        if struct_arr is not None and np.asarray(struct_arr).shape == np.asarray(dem_arr).shape:
            return ekstrak_lineament_hough(dem_arr, ext_or_b, min_panjang_km=0.6, max_panjang_km=2.5, max_garis=28, struct_arr=struct_arr)
        return ekstrak_lineament_hough(dem_arr, ext_or_b, min_panjang_km=0.6, max_panjang_km=2.5, max_garis=28)
    except TypeError:
        try:
            return ekstrak_lineament_hough(dem_arr, ext_or_b, min_panjang_km=0.9, max_garis=32)
        except Exception:
            return []
    except Exception:
        return []


def _df_titik_valid(df, lon_col="lon", lat_col="lat", kode_cols=("kode_target", "kode", "id")):
    if df is None or getattr(df, "empty", True) or lon_col not in df.columns or lat_col not in df.columns:
        return []
    kode_col = next((c for c in kode_cols if c in df.columns), None)
    out = []
    for idx, r in df.iterrows():
        try:
            lon, lat = float(r[lon_col]), float(r[lat_col])
        except Exception:
            continue
        if np.isfinite(lon) and np.isfinite(lat):
            out.append((str(r[kode_col]) if kode_col and r[kode_col] is not None else f"ST-{idx+1}", lon, lat))
    return out


def _anotasi_stasiun_anti_tumpuk(ax, titik_list, bounds=None):
    if not titik_list:
        return
    if bounds is not None:
        left, right, bottom, top = _normalize_bounds(bounds)
        span = max(right - left, top - bottom, 1e-4)
    else:
        xlim, ylim = ax.get_xlim(), ax.get_ylim()
        span = max(abs(xlim[1] - xlim[0]), abs(ylim[1] - ylim[0]), 1e-4)
    min_dist = span * 0.08
    offsets = [(10, 10), (10, -14), (-54, 10), (-54, -14), (14, 0), (-60, 0), (0, 14), (0, -18)]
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
        ax.plot(seg["lon"], seg["lat"], color=color, linestyle=(0, (4, 2)), linewidth=1.35, alpha=0.88, clip_on=True, label=(label_first if idx == 0 else None), zorder=zorder)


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
        pts = _df_titik_valid(df_outcrop, "lon_target", "lat_target") if (has_float and df_outcrop is not None and not getattr(df_outcrop, "empty", True)) else _df_titik_valid(df_recon, "lon", "lat")
        if pts:
            ax.scatter([p[1] for p in pts], [p[2] for p in pts], marker="*", s=165, color="#dc2626", edgecolor="#111827", linewidth=0.75, zorder=14)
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
    ax.set_xticks(np.linspace(vx0, vx1, 7)[1:-1])
    ax.set_yticks(np.linspace(vy0, vy1, 6)[1:-1])
    ax.xaxis.set_major_formatter(FuncFormatter(lambda x, _: format_dms(x, is_lat=False, include_sec=True)))
    ax.yaxis.set_major_formatter(FuncFormatter(lambda y, _: format_dms(y, is_lat=True, include_sec=True)))
    ax.tick_params(axis="x", labelsize=fontsize, top=True, bottom=True, labeltop=True, labelbottom=True, direction="out", length=4.0, width=0.9, pad=4.2)
    ax.tick_params(axis="y", labelsize=fontsize, left=True, right=label_right, labelleft=True, labelright=label_right, direction="out", length=4.0, width=0.9, pad=4.2)
    for lbl in ax.get_yticklabels():
        lbl.set_rotation(90)
        lbl.set_va("center")
    ax.set_xlabel("")
    ax.set_ylabel("")
    if keep_aspect:
        ax.set_aspect(1.0 / max(math.cos(math.radians(0.5 * (vy0 + vy1))), 0.25), adjustable="box")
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
    _style_panel_box(ax, lw=1.3)
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.text(0.045, 0.96, "Keterangan", fontsize=8.4, fontweight="bold", fontfamily="DejaVu Sans", va="top", ha="left", color="#0f172a")
    items = list(legend_items or [])
    has_cbar = isinstance(colorbar_spec, dict) and bool(colorbar_spec.get("colors"))
    if has_cbar:
        cbar_y0, cbar_h = 0.77, 0.064
        cmap_bar = LinearSegmentedColormap.from_list("leg_cbar", colorbar_spec["colors"], N=128)
        ax.imshow(np.linspace(0, 1, 128)[None, :], extent=[0.045, 0.955, cbar_y0, cbar_y0 + cbar_h], cmap=cmap_bar, aspect="auto", zorder=3)
        ax.add_patch(Rectangle((0.045, cbar_y0), 0.91, cbar_h, fill=False, edgecolor="#0f172a", lw=0.65, zorder=4))
        ax.text(0.045, cbar_y0 - 0.024, str(colorbar_spec.get("vmin_label", "Rendah")), fontsize=5.8, fontfamily="DejaVu Sans", ha="left", va="top", color="#1e293b")
        if colorbar_spec.get("vmid_label"):
            ax.text(0.50, cbar_y0 - 0.024, str(colorbar_spec["vmid_label"]), fontsize=5.8, fontfamily="DejaVu Sans", ha="center", va="top", color="#1e293b")
        ax.text(0.955, cbar_y0 - 0.024, str(colorbar_spec.get("vmax_label", "Tinggi")), fontsize=5.8, fontfamily="DejaVu Sans", ha="right", va="top", color="#1e293b")
        top_y, bot_y = 0.66, 0.03
    else:
        top_y, bot_y = 0.87, 0.03
    if not items:
        return
    max_shown = 8 if has_cbar else 11
    shown = items[:max_shown]
    step = max(top_y - bot_y, 0.12) / max(len(shown), 1)
    fs = 7.3 if len(shown) <= 6 else (6.6 if len(shown) <= 8 else (6.0 if len(shown) <= 10 else 5.6))
    for i, item in enumerate(shown):
        y = top_y - (i + 0.5) * step
        kind, color = item.get("kind", "patch"), item.get("color", "#3b78b8")
        edgecolor = item.get("edgecolor", "#0f172a")
        label = " ".join(str(item.get("label", "")).split()).strip()
        if kind == "star":
            ax.scatter([0.105], [y], marker="*", s=86, facecolor=color, edgecolor=edgecolor, lw=0.65, zorder=5)
        elif kind == "line":
            ax.plot([0.045, 0.165], [y, y], color=color, lw=2.0, linestyle=item.get("linestyle", "-"), zorder=5)
        elif kind == "marker":
            ax.scatter([0.105], [y], marker=item.get("marker", "^"), s=48, facecolor=color, edgecolor=edgecolor, lw=0.65, zorder=5)
        else:
            sym_h = min(0.062, step * 0.62)
            ax.add_patch(Rectangle((0.045, y - sym_h * 0.5), 0.12, sym_h, facecolor=color, edgecolor=edgecolor, lw=0.75))
        ax.text(0.195, y, label, fontsize=fs, fontweight="medium", fontfamily="DejaVu Sans", va="center", ha="left", color="#0f172a", clip_on=True)


def _normalisasi_label_inset(nama_lbl: str, default_prov: str = "PROV. GORONTALO") -> str:
    bersih = " ".join(str(nama_lbl or "").split()).strip().upper()
    if not bersih or bersih in ("KAB. GORONTALO", "KABUPATEN GORONTALO", "PROVINSI"):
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
        pad_x, pad_y = max((b_in[2] - b_in[0]) * 0.04, (right - left) * 1.2), max((b_in[3] - b_in[1]) * 0.06, (top - bottom) * 1.2)
        ix0, ix1, iy0, iy1 = float(b_in[0]) - pad_x, float(b_in[2]) + pad_x, float(b_in[1]) - pad_y, float(b_in[3]) + pad_y
    elif 120.5 <= cx <= 124.2 and -0.2 <= cy <= 1.6:
        pw0, pe0, ps0, pn0 = _BBOX_PROV_GORONTALO
        ix0, ix1 = min(pw0, left - 0.08), max(pe0, right + 0.08)
        iy0, iy1 = min(ps0, bottom - 0.05), max(pn0, top + 0.05)
    else:
        span_x, span_y = max((right - left) * 13.0, 2.0), max((top - bottom) * 13.0, 1.0)
        ix0, ix1, iy0, iy1 = cx - span_x * 0.5, cx + span_x * 0.5, cy - span_y * 0.5, cy + span_y * 0.5

    lat_mid = 0.5 * (iy0 + iy1)
    cos_lat = max(math.cos(math.radians(lat_mid)), 0.25)
    fig_w, fig_h = fig.get_size_inches()
    box_ratio = max(fw * (1 - pad_l - pad_r) * fig_w, 1e-4) / max(fh * (1 - pad_t - pad_b) * fig_h, 1e-4)
    span_x, span_y = max(ix1 - ix0, 1e-6), max(iy1 - iy0, 1e-6)
    geo_ratio = (span_x * cos_lat) / span_y
    if geo_ratio < box_ratio:
        pad = 0.5 * ((span_y * box_ratio) / cos_lat - span_x)
        ix0, ix1 = ix0 - pad, ix1 + pad
    else:
        pad = 0.5 * ((span_x * cos_lat) / box_ratio - span_y)
        iy0, iy1 = iy0 - pad, iy1 + pad

    sat_arr = _ambil_basemap_satelit_inset(ix0, ix1, iy0, iy1, zoom=7)
    land_mask = _mask_daratan_dari_satelit(sat_arr)
    if sat_arr is not None:
        sat_f = sat_arr.astype(np.float32) / 255.0
        luma = 0.299 * sat_f[:, :, 0] + 0.587 * sat_f[:, :, 1] + 0.114 * sat_f[:, :, 2]
        sat_soft = np.clip((sat_f * 0.68 + luma[:, :, None] * 0.32) * 0.72 + np.array([0.84, 0.88, 0.90]) * 0.28, 0.0, 1.0)
        ax.imshow(sat_soft, extent=[ix0, ix1, iy0, iy1], origin="upper", alpha=0.92, zorder=1)
    else:
        ax.set_facecolor("#d7e4d8")

    xticks = np.array([ix0 + 0.08 * (ix1 - ix0), ix0 + 0.50 * (ix1 - ix0), ix0 + 0.92 * (ix1 - ix0)], dtype=np.float64)
    yticks = np.array([iy0 + 0.08 * (iy1 - iy0), iy0 + 0.50 * (iy1 - iy0), iy0 + 0.92 * (iy1 - iy0)], dtype=np.float64)
    for xv in xticks:
        ax.plot([xv, xv], [iy0, iy1], color="#ffffff", linestyle="--", linewidth=0.45, alpha=0.45, zorder=3)
    for yv in yticks:
        ax.plot([ix0, ix1], [yv, yv], color="#ffffff", linestyle="--", linewidth=0.45, alpha=0.45, zorder=3)

    kab_roi_nama = ""
    if gdf_inset is not None and not getattr(gdf_inset, "empty", True):
        gdf_inset.boundary.plot(ax=ax, edgecolor="#9a6b2f", linewidth=0.50, linestyle="-", alpha=0.72, zorder=5)
    else:
        polys_lokal = _ambil_batas_lokal()
        if polys_lokal:
            for nama, rings in polys_lokal:
                for ring in rings:
                    arr = np.asarray(ring, dtype=np.float64)
                    if arr.ndim == 2 and len(arr) >= 2:
                        ax.plot(arr[:, 0], arr[:, 1], color="#9a6b2f", linewidth=0.50, alpha=0.72, zorder=5, clip_on=True)
                    if nama and not kab_roi_nama and _ring_memuat_atau_dekat_kotak(ring, left, right, bottom, top, cx, cy):
                        kab_roi_nama = _normalisasi_label_inset(nama)
        else:
            for nama, lvl, rings in _ambil_batas_admin_provinsi((ix0, ix1, iy0, iy1), admin_levels="5|6"):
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

    if not kab_roi_nama and 120.5 <= cx <= 124.2 and -0.2 <= cy <= 1.6:
        terdekat_g = min(_LABEL_KAB_GORONTALO, key=lambda it: math.hypot(it[0] - cx, it[1] - cy))
        kab_roi_nama = _normalisasi_label_inset(terdekat_g[2])

    if tampilkan_polygon_shp and gdf_roi is not None and not getattr(gdf_roi, "empty", True):
        gdf_roi.plot(ax=ax, facecolor="#ef4444", edgecolor="#ffffff", linewidth=0.80, alpha=0.60, zorder=8)

    box_w, box_h = max(right - left, (ix1 - ix0) * 0.085), max(top - bottom, (iy1 - iy0) * 0.115)
    ax.add_patch(Rectangle((cx - box_w * 0.5, cy - box_h * 0.5), box_w, box_h, fill=False, edgecolor="#dc2626", linewidth=1.45, zorder=10, clip_on=True))

    if kab_roi_nama:
        ax.text(
            float(np.clip(cx, ix0 + (ix1 - ix0) * 0.20, ix1 - (ix1 - ix0) * 0.20)),
            float(np.clip(cy + box_h * 0.85, iy0 + (iy1 - iy0) * 0.14, iy1 - (iy1 - iy0) * 0.14)),
            kab_roi_nama, fontsize=4.9, fontweight="bold", color="#1e293b", ha="center", va="bottom", zorder=12, clip_on=True,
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
    sumber_peta=None, digambar_oleh="Alwi Assalam (Misal)",
    nama_project=None, judul_project=None, nama_peta=None, alamat_lengkap=None,
    tampilkan_polygon_shp=True, colorbar_spec=None, kode_peta="",
    ada_survei=False, jaringan_osm=None, skip_main_graticule=False, ada_reg_lokal=False,
):
    view_bounds = _normalize_bounds(bounds)
    fig_w, fig_h = fig.get_size_inches()
    penulis_bersih = _normalisasi_digambar_oleh(digambar_oleh)

    fig.patches.append(Rectangle((0.015, 0.020), 0.970, 0.960, transform=fig.transFigure, fill=False, edgecolor="#111827", linewidth=2.0, zorder=100))

    main_rect = [0.072, 0.062, 0.702, 0.876]
    ax_main = fig.add_axes(main_rect)
    plot_main_fn(ax_main, view_bounds)
    if skip_main_graticule:
        ax_main.set_axis_off()
    else:
        _format_graticule_main(ax_main, view_bounds, label_right=True, fontsize=6.8, keep_aspect=False)

    rx, rw = 0.798, 0.172
    ax_title = fig.add_axes([rx, 0.746, rw, 0.192])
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
    _gambar_kompas_dan_skala_estetik(ax_scale, view_bounds, _hitung_skala_rasio(view_bounds, main_rect[2] * fig_w))

    _gambar_mini_map_pdf_style(
        fig, [rx, 0.418, rw, 0.233], view_bounds,
        gdf_roi=gdf_roi, gdf_inset=gdf_inset, inset_extent=inset_extent,
        inset_labels=inset_labels, tampilkan_polygon_shp=tampilkan_polygon_shp,
    )

    ax_leg = fig.add_axes([rx, 0.244, rw, 0.174])
    _gambar_legenda_manual(ax_leg, legend_items, colorbar_spec=colorbar_spec)

    if isinstance(sumber_peta, (list, tuple)):
        daftar_sumber = list(sumber_peta)[:9]
    elif isinstance(sumber_peta, str) and sumber_peta.strip():
        daftar_sumber = [ln.strip() for ln in sumber_peta.splitlines() if ln.strip()][:9]
    else:
        daftar_sumber = _daftar_sumber_peta(kode_peta, gdf_roi=gdf_roi, tampilkan_polygon_shp=tampilkan_polygon_shp, ada_survei=ada_survei, jaringan_osm=jaringan_osm, ada_reg_lokal=ada_reg_lokal)

    ax_src = fig.add_axes([rx, 0.106, rw, 0.138])
    _style_panel_box(ax_src, lw=1.3)
    _gambar_daftar_sumber_satu_baris(ax_src, daftar_sumber)

    ax_foot = fig.add_axes([rx, 0.062, rw, 0.044])
    _style_panel_box(ax_foot, lw=1.3)
    ax_foot.set_xlim(0, 1)
    ax_foot.set_ylim(0, 1)
    _gambar_digambar_oleh_adaptif(fig, ax_foot, penulis_bersih, y_center=0.35, box_h_axes=0.62, target_fontsize=7.6)


def _kumpulkan_items_overlay_aktif(
    gdf_roi=None, df_float=None, df_outcrop=None, df_recon=None, df_trap=None,
    jaringan_alur_dem=None, jaringan_osm=None, jalur_lacak=None,
    tampilkan_target=True, mode_bintang=False, tampilkan_polygon_shp=True,
    include_lineaments=False, lineament_label="Lineaments / Struktur",
):
    items = []
    if tampilkan_polygon_shp and gdf_roi is not None and not getattr(gdf_roi, "empty", True):
        items.append({"kind": "line", "color": "#111827", "linestyle": "-", "label": "Batas SHP"})
    if tampilkan_target:
        has_float = df_float is not None and not getattr(df_float, "empty", True)
        if mode_bintang:
            pts = _df_titik_valid(df_outcrop, "lon_target", "lat_target") if (has_float and df_outcrop is not None and not getattr(df_outcrop, "empty", True)) else _df_titik_valid(df_recon, "lon", "lat")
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
    if jaringan_osm:
        if jaringan_osm.get("jalan_utama_lon"):
            items.append({"kind": "line", "color": "#ffd600", "linestyle": "-", "label": "Jalan Utama OSM"})
        if jaringan_osm.get("jalan_lokal_lon"):
            items.append({"kind": "line", "color": "#f59e0b", "linestyle": "--", "label": "Jalan Lokal OSM"})
    if jalur_lacak:
        items.append({"kind": "line", "color": "#e040fb", "linestyle": "-", "label": "Jalur Survei"})
    return items


def render_peta_pilihan(
    pilihan_peta, nama_proyek, bounds, rasters,
    df_float=None, df_outcrop=None, df_recon=None, df_trap=None,
    jaringan_alur_dem=None, jaringan_osm=None, jalur_lacak=None,
    gdf_roi=None, gdf_inset=None, inset_extent=None, inset_labels=None,
    sumber_peta=None, digambar_oleh="Alwi Assalam (Misal)",
    tampilkan_target=True, format_file="png", dpi=300,
    teks_wilayah=None, mode_layout="svg",
    judul_project=None, nama_peta=None, alamat_lengkap=None,
    tampilkan_polygon_shp=True, layers_vektor=None,
):
    left, right, bottom, top = _normalize_bounds(bounds)
    rasters = rasters or {}
    gdf_roi_4326 = _siapkan_gdf_4326(gdf_roi)
    mpi_raw = _as_float_2d(rasters.get("mpi"))
    dem_raw = _as_float_2d(rasters.get("dem"), shape_fallback=mpi_raw.shape)
    struct_raw = _as_float_2d(rasters.get("struct"), shape_fallback=mpi_raw.shape) if rasters.get("struct") is not None else None
    lineaments = _ekstrak_lineaments_aman(dem_raw, bounds, struct_arr=struct_raw)

    info_mpi = hitung_ambang_zonasi_mpi(mpi_raw)
    t_low, t_mod, t_high = info_mpi["t_low"], info_mpi["t_mod"], info_mpi["t_high"]
    vmin_k = max(0.0, float(info_mpi.get("mpi_min", 0.0)))
    vmax_k = max(vmin_k + 1e-3, float(info_mpi.get("mpi_max", 1.0)))

    kode = pilihan_peta.split()[0].rstrip(".")
    alamat_final = _resolve_alamat_otomatis_shp(nama_proyek, bounds, gdf_roi=gdf_roi_4326, alamat_lengkap=alamat_lengkap or teks_wilayah)
    subjudul = judul_project or alamat_final
    nama_peta_final = nama_peta or pilihan_peta
    ada_survei = _ada_data_survei(df_float, df_outcrop, df_recon, df_trap, jalur_lacak)
    penulis_bersih = _normalisasi_digambar_oleh(digambar_oleh)

    is_regulasi = kode in KEY_MAP_REGULASI
    gdf_reg_lokal = _muat_gdf_regulasi_lokal(kode, layers_vektor=layers_vektor) if is_regulasi else None
    ada_reg_lokal = gdf_reg_lokal is not None and not getattr(gdf_reg_lokal, "empty", True)

    if isinstance(sumber_peta, (list, tuple)):
        sumber_list = list(sumber_peta)[:9]
    elif isinstance(sumber_peta, str) and sumber_peta.strip():
        sumber_list = [ln.strip() for ln in sumber_peta.splitlines() if ln.strip()][:9]
    else:
        sumber_list = _daftar_sumber_peta(kode, gdf_roi=gdf_roi_4326, tampilkan_polygon_shp=tampilkan_polygon_shp, ada_survei=ada_survei, jaringan_osm=jaringan_osm, ada_reg_lokal=ada_reg_lokal)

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
            col_w, row_h = pos.width * 0.435, pos.height * 0.405
            gap_x, gap_y = pos.width * 0.085, pos.height * 0.120
            x0_col0, x0_col1 = pos.x0 + pos.width * 0.025, pos.x0 + pos.width * 0.025 + col_w + gap_x
            y0_row1, y0_row0 = pos.y0 + pos.height * 0.045, pos.y0 + pos.height * 0.045 + row_h + gap_y
            for judul_p, arr_p, cmap_p, r_idx, c_idx in specs:
                px, py = (x0_col0 if c_idx == 0 else x0_col1), (y0_row0 if r_idx == 0 else y0_row1)
                ax_p = fig.add_axes([px, py, col_w, row_h])
                arr_2d = _as_float_2d(arr_p, shape_fallback=mpi_raw.shape)
                vmin_p, vmax_p = _minmax_aman(arr_2d, 0.0, 1.0)
                _gambar_raster_penuh_main(ax_p, arr_2d, v_bounds, cmap_p, vmin=vmin_p, vmax=vmax_p, zorder=1)
                _plot_overlay_target(ax_p, gdf_roi_4326, df_float, df_outcrop, df_recon, df_trap, tampilkan_target, mode_bintang=True, bounds=v_bounds, tampilkan_polygon_shp=tampilkan_polygon_shp)
                _format_graticule_main(ax_p, v_bounds, label_right=False, fontsize=5.6, keep_aspect=True)
                ax_p.set_title(judul_p, fontsize=7.6, fontweight="bold", pad=18, loc="center")
                cm_bar = plt.get_cmap(cmap_p).copy()
                cm_bar.set_bad("#e2e8f0")
                sm = ScalarMappable(norm=Normalize(vmin=vmin_p, vmax=vmax_p), cmap=cm_bar)
                sm.set_array([])
                cax = fig.add_axes([px + col_w + pos.width * 0.008, py, pos.width * 0.016, row_h])
                plt.colorbar(sm, cax=cax).ax.tick_params(labelsize=5.4)
        items_4 = []
        if tampilkan_polygon_shp and gdf_roi_4326 is not None:
            items_4.append({"kind": "line", "color": "#111827", "linestyle": "-", "label": "Batas SHP"})
        items_4.extend([{"kind": "star", "color": "#dc2626", "label": "Target Emas"}, {"kind": "patch", "color": "#f59e0b", "label": "4 Zona Raster (a–d)"}])
        _susun_layout_svg_style(fig, bounds, f"{nama_peta_final} — {nama_proyek}", subjudul, _plot_4_panel_grid, items_4, gdf_roi=gdf_roi_4326, gdf_inset=gdf_inset, inset_extent=inset_extent, inset_labels=inset_labels, sumber_peta=sumber_list, digambar_oleh=penulis_bersih, nama_project=nama_proyek, judul_project=judul_project, nama_peta=nama_peta_final, alamat_lengkap=alamat_final, tampilkan_polygon_shp=tampilkan_polygon_shp, kode_peta=kode, ada_survei=ada_survei, jaringan_osm=jaringan_osm, skip_main_graticule=True, ada_reg_lokal=ada_reg_lokal)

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
            _plot_overlay_target(ax, gdf_roi_4326, df_float, df_outcrop, df_recon, df_trap, tampilkan_target, mode_bintang=True, bounds=v_bounds, tampilkan_polygon_shp=tampilkan_polygon_shp)
        items_1a = [
            {"kind": "patch", "color": "#3b78b8", "label": f"Sangat Rendah (<{fmt_id(t_low, 2)})"},
            {"kind": "patch", "color": "#8ec657", "label": f"Rendah ({fmt_id(t_low, 2)}–{fmt_id(t_mod, 2)})"},
            {"kind": "patch", "color": "#f4e842", "label": f"Tinggi ({fmt_id(t_mod, 2)}–{fmt_id(t_high, 2)})"},
            {"kind": "patch", "color": "#d73027", "label": f"Sangat Tinggi (≥{fmt_id(t_high, 2)})"},
        ] + _kumpulkan_items_overlay_aktif(gdf_roi_4326, df_float, df_outcrop, df_recon, df_trap, jaringan_alur_dem, jaringan_osm, jalur_lacak, tampilkan_target=tampilkan_target, mode_bintang=True, tampilkan_polygon_shp=tampilkan_polygon_shp)
        _susun_layout_svg_style(fig, bounds, f"Lembar (a) Potensi Emas 4 Kelas — {nama_proyek}", subjudul, _plot_1a, items_1a, gdf_roi=gdf_roi_4326, gdf_inset=gdf_inset, inset_extent=inset_extent, inset_labels=inset_labels, sumber_peta=sumber_list, digambar_oleh=penulis_bersih, nama_project=nama_proyek, judul_project=judul_project, nama_peta=nama_peta_final, alamat_lengkap=alamat_final, tampilkan_polygon_shp=tampilkan_polygon_shp, kode_peta=kode, ada_survei=ada_survei, jaringan_osm=jaringan_osm, ada_reg_lokal=ada_reg_lokal)

    elif kode == "1b":
        cmap_kontinu = LinearSegmentedColormap.from_list("gold_pot", ["#2c7bb6", "#7fbc41", "#ffffbf", "#fdae61", "#d7191c"])
        def _plot_1b(ax, v_bounds):
            _gambar_raster_penuh_main(ax, mpi_raw, v_bounds, cmap_kontinu, vmin=vmin_k, vmax=vmax_k, zorder=1)
            _plot_lineaments_clip(ax, lineaments, color="#1f2421", label_first="Lineaments / Struktur", zorder=12)
            _plot_overlay_target(ax, gdf_roi_4326, df_float, df_outcrop, df_recon, df_trap, tampilkan_target, mode_bintang=True, bounds=v_bounds, tampilkan_polygon_shp=tampilkan_polygon_shp)
        items_1b = _kumpulkan_items_overlay_aktif(gdf_roi_4326, df_float, df_outcrop, df_recon, df_trap, jaringan_alur_dem, jaringan_osm, jalur_lacak, tampilkan_target=tampilkan_target, mode_bintang=True, tampilkan_polygon_shp=tampilkan_polygon_shp, include_lineaments=bool(lineaments), lineament_label="Lineaments")
        cbar_1b = {"colors": ["#2c7bb6", "#7fbc41", "#ffffbf", "#fdae61", "#d7191c"], "vmin_label": f"MPI {fmt_id(vmin_k, 2)}", "vmax_label": f"MPI {fmt_id(vmax_k, 2)}"}
        _susun_layout_svg_style(fig, bounds, f"Lembar (b) Potensi Emas + Lineaments — {nama_proyek}", subjudul, _plot_1b, items_1b, gdf_roi=gdf_roi_4326, gdf_inset=gdf_inset, inset_extent=inset_extent, inset_labels=inset_labels, sumber_peta=sumber_list, digambar_oleh=penulis_bersih, nama_project=nama_proyek, judul_project=judul_project, nama_peta=nama_peta_final, alamat_lengkap=alamat_final, tampilkan_polygon_shp=tampilkan_polygon_shp, colorbar_spec=cbar_1b, kode_peta=kode, ada_survei=ada_survei, jaringan_osm=jaringan_osm, ada_reg_lokal=ada_reg_lokal)

    else:
        key_map = {"2": "mpi", "3": "geo", "5": "struct", "6": "history", "7": "iron", "8": "clay", "9": "silica", "10": "soil", "11": "spi", "12": "dem", **KEY_MAP_REGULASI}
        cmap_map = {"2": "turbo", "3": "Set2", "5": "inferno", "6": "viridis", "7": "YlOrRd", "8": "YlOrBr", "9": "plasma", "10": "YlOrBr", "11": "Blues", "12": "terrain", **CMAP_MAP_REGULASI}
        r_key = key_map.get(kode, "mpi")
        arr_l = _as_float_2d(rasters.get(r_key, mpi_raw), shape_fallback=mpi_raw.shape)
        cmap_l = PALET_REGULASI_LIST.get(kode, cmap_map.get(kode, "turbo"))
        vmin_l, vmax_l = _minmax_aman(arr_l, 0.0, 1.0)
        web_img, web_status = _ambil_layer_web_regulasi(kode, bounds) if (is_regulasi and not ada_reg_lokal) else (None, "n/a")
        ada_overlay_isi = _validasi_overlay_ada_isi(web_img)
        gdf_leg_items = []

        def _plot_lain(ax, v_bounds):
            nonlocal gdf_leg_items
            ax.set_facecolor("#f8fafc" if is_regulasi else "#ffffff")
            if is_regulasi:
                if ada_reg_lokal:
                    gdf_leg_items = _plot_gdf_regulasi_berwarna(ax, gdf_reg_lokal, kode, v_bounds)
                elif web_img is not None and ada_overlay_isi:
                    ax.imshow(web_img, extent=[left, right, bottom, top], origin="upper", aspect="auto", zorder=3)
                else:
                    alasan = web_status.split(":", 1)[1] if ":" in web_status else web_status
                    ax.text(
                        0.5 * (left + right), 0.5 * (bottom + top),
                        f"Layer regulasi ({kode}) kosong/tidak tersedia di bbox ini\n[{alasan}] — unggah SHP/GeoJSON regulasi",
                        ha="center", va="center", fontsize=8.4, fontweight="bold",
                        color="#0f172a",
                        bbox=dict(boxstyle="round,pad=0.4", fc="#ffffff", ec="#d97706", lw=0.9, alpha=0.94),
                        zorder=11,
                    )
            else:
                _gambar_raster_penuh_main(ax, arr_l, v_bounds, cmap_l, zorder=1)

            if kode == "12" and np.isfinite(dem_raw).any():
                dem_c = np.nan_to_num(dem_raw, nan=_nanmedian_aman(dem_raw))
                ax.contour(np.linspace(left, right, dem_c.shape[1]), np.linspace(top, bottom, dem_c.shape[0]), dem_c, levels=14, colors="black", linewidths=0.5, alpha=0.45, zorder=5)
            if kode in ("2", "3", "5"):
                _plot_lineaments_clip(ax, lineaments, color="#111111", zorder=12)
            if jaringan_alur_dem and jaringan_alur_dem.get("alur_besar_lon"):
                ax.plot(jaringan_alur_dem["alur_besar_lon"], jaringan_alur_dem["alur_besar_lat"], color="#0277bd", lw=1.5, clip_on=True, zorder=9)
            if jaringan_osm:
                if jaringan_osm.get("jalan_utama_lon"):
                    ax.plot(jaringan_osm["jalan_utama_lon"], jaringan_osm["jalan_utama_lat"], color="#ffd600", lw=1.4, clip_on=True, zorder=9)
                if jaringan_osm.get("jalan_lokal_lon"):
                    ax.plot(jaringan_osm["jalan_lokal_lon"], jaringan_osm["jalan_lokal_lat"], color="#f59e0b", lw=0.9, linestyle="--", clip_on=True, zorder=9)
            if jalur_lacak:
                for tr in jalur_lacak:
                    ax.plot(tr["lons"], tr["lats"], color="#e040fb", lw=1.7, clip_on=True, zorder=10)
            _plot_overlay_target(ax, gdf_roi_4326, df_float, df_outcrop, df_recon, df_trap, tampilkan_target, mode_bintang=False, bounds=v_bounds, tampilkan_polygon_shp=tampilkan_polygon_shp)

        cbar_spec = None
        items_lain = []
        cm_ref = cmap_l if hasattr(cmap_l, "colors") else plt.get_cmap(cmap_l)
        bar_colors = [cm_ref(x) for x in np.linspace(0.05, 0.95, 7)]
        if kode == "2":
            cbar_spec = {"colors": bar_colors, "vmin_label": f"MPI {fmt_id(vmin_l, 2)}", "vmax_label": f"MPI {fmt_id(vmax_l, 2)}"}
            items_lain.append({"kind": "patch", "color": "#d73027", "label": "MPI Tinggi"})
        elif kode == "3":
            items_lain = [{"kind": "patch", "color": "#66c2a5", "label": "Satuan Batuan"}, {"kind": "patch", "color": "#fc8d62", "label": "Zona Alterasi"}]
        elif kode == "5":
            cbar_spec = {"colors": bar_colors, "vmin_label": "Lemah", "vmax_label": "Kuat"}
            items_lain.append({"kind": "patch", "color": "#fcae12", "label": "Densitas Sesar"})
        elif kode == "6":
            cbar_spec = {"colors": bar_colors, "vmin_label": "Batuan Tua", "vmax_label": "Penutup Muda"}
            items_lain.append({"kind": "patch", "color": "#21918c", "label": "Unit Lahan"})
        elif kode == "7":
            cbar_spec = {"colors": bar_colors, "vmin_label": fmt_id(vmin_l, 2), "vmax_label": fmt_id(vmax_l, 2)}
            items_lain.append({"kind": "patch", "color": "#e31a1c", "label": "Indeks Gossan"})
        elif kode == "8":
            cbar_spec = {"colors": bar_colors, "vmin_label": fmt_id(vmin_l, 2), "vmax_label": fmt_id(vmax_l, 2)}
            items_lain.append({"kind": "patch", "color": "#b15928", "label": "Alterasi Argilik"})
        elif kode == "9":
            cbar_spec = {"colors": bar_colors, "vmin_label": fmt_id(vmin_l, 2), "vmax_label": fmt_id(vmax_l, 2)}
            items_lain.append({"kind": "patch", "color": "#cc4c02", "label": "Indeks Silika"})
        elif kode == "10":
            cbar_spec = {"colors": bar_colors, "vmin_label": fmt_id(vmin_l, 1), "vmax_label": fmt_id(vmax_l, 1)}
            items_lain.append({"kind": "patch", "color": "#8c510a", "label": "Struktur Tanah"})
        elif kode == "11":
            cbar_spec = {"colors": bar_colors, "vmin_label": "Rendah", "vmax_label": "Tinggi"}
            items_lain.append({"kind": "patch", "color": "#2171b5", "label": "Jebakan SPI"})
        elif kode == "12":
            cbar_spec = {"colors": bar_colors, "vmin_label": f"{fmt_id(vmin_l, 0)} mdpl", "vmax_label": f"{fmt_id(vmax_l, 0)} mdpl"}
            items_lain.append({"kind": "line", "color": "#111827", "linestyle": "-", "label": "Kontur DEM"})
        elif is_regulasi:
            if ada_reg_lokal:
                try:
                    gdf_clip_leg = gdf_reg_lokal.cx[left:right, bottom:top]
                except Exception:
                    gdf_clip_leg = gdf_reg_lokal
                kol_kandidat = ["keterangan", "namobj", "fungsi", "kawasan", "status", "remark", "jenis", "pola_ruang", "kelas"]
                cols_lower = {str(c).lower(): c for c in gdf_clip_leg.columns}
                kol_aktif = next((cols_lower[k] for k in kol_kandidat if k in cols_lower), None)
                if kol_aktif and not gdf_clip_leg.empty:
                    vals = [v for v in gdf_clip_leg[kol_aktif].dropna().astype(str).str.strip().unique() if v and v.lower() not in ("nan", "none", "-")]
                    gdf_leg_items = [{"kind": "patch", "color": _warna_kelas_regulasi(kode, v, i), "edgecolor": "#0f172a", "label": v[:34]} for i, v in enumerate(vals[:6])]
            items_lain = _bangun_legenda_regulasi_sinkron(kode, web_status, ada_overlay_isi, gdf_leg_items, web_img=web_img, bounds=bounds)

        overlay_items = _kumpulkan_items_overlay_aktif(gdf_roi_4326, df_float, df_outcrop, df_recon, df_trap, jaringan_alur_dem, jaringan_osm, jalur_lacak, tampilkan_target=tampilkan_target, mode_bintang=False, tampilkan_polygon_shp=tampilkan_polygon_shp, include_lineaments=(kode in ("2", "3", "5") and bool(lineaments)), lineament_label="Kelurusan Sesar")
        items_lain = overlay_items + items_lain
        _susun_layout_svg_style(fig, bounds, f"{pilihan_peta} — {nama_proyek}", subjudul, _plot_lain, items_lain, gdf_roi=gdf_roi_4326, gdf_inset=gdf_inset, inset_extent=inset_extent, inset_labels=inset_labels, sumber_peta=sumber_list, digambar_oleh=penulis_bersih, nama_project=nama_proyek, judul_project=judul_project, nama_peta=nama_peta_final, alamat_lengkap=alamat_final, tampilkan_polygon_shp=tampilkan_polygon_shp, colorbar_spec=cbar_spec, kode_peta=kode, ada_survei=ada_survei, jaringan_osm=jaringan_osm, ada_reg_lokal=ada_reg_lokal)

    buf = io.BytesIO()
    fmt_clean = (format_file or "png").lower()
    fig.savefig(buf, format=fmt_clean, dpi=dpi, facecolor="white")
    plt.close(fig)
    buf.seek(0)
    raw_bytes = buf.getvalue()

    if fmt_clean == "pdf":
        main_bounds = _compute_main_map_bounds(bounds)
        return _tanam_georef_pdf(raw_bytes, main_bounds, nama_proyek=nama_proyek, kode_peta=kode, dpi=dpi)
    return raw_bytes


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
        if np.hypot(px - (x1 + t * dx), py - (y1 + t * dy)) <= max_koridor_deg:
            st_proj = dict(st)
            st_proj["jarak_profil_km"] = t * np.hypot(dx, dy) * 111.32
            terproyeksi.append(st_proj)
    return sorted(terproyeksi, key=lambda s: s["jarak_profil_km"])


def plot_penampang_melintang_terkoreksi(ax, jarak_dem_km, elev_dem_m, stasiun_terfilter, judul_lintasan):
    ax.plot(jarak_dem_km, elev_dem_m, color="#3E2723", linewidth=1.8, label="Profil Topografi DEM")
    ax.fill_between(jarak_dem_km, elev_dem_m, np.min(elev_dem_m) - 25, color="#D7CCC8", alpha=0.45)
    tangga_offset_y = [22, 44, 66, 28, 52]
    for idx, st in enumerate(sorted(stasiun_terfilter or [], key=lambda s: s["jarak_profil_km"])):
        kode = st.get("kode_target") or st.get("kode", "ST")
        x_pos = float(st["jarak_profil_km"])
        y_pos = float(np.interp(x_pos, jarak_dem_km, elev_dem_m))
        is_trap = str(kode).startswith("TRAP")
        warna_titik = "#1565C0" if is_trap else "#C62828"
        ax.scatter([x_pos], [y_pos], color=warna_titik, marker=("v" if is_trap else "^"), s=75, edgecolor="black", zorder=12)
        ax.annotate(
            f"{kode}\n({fmt_id(y_pos, 1)} mdpl)", xy=(x_pos, y_pos), xytext=(0, tangga_offset_y[idx % len(tangga_offset_y)]),
            textcoords="offset points", ha="center", va="bottom", fontsize=7.4, fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.22", fc="white", ec=warna_titik, lw=0.9, alpha=0.92),
            arrowprops=dict(arrowstyle="-|>", color=warna_titik, lw=0.8, shrinkA=0, shrinkB=3), zorder=15,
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
    fig.suptitle(
        f"Komposit Log Konseptual 1D Zona Primer & Alterasi ({kode_pertama} s/d {kode_terakhir})" if tipe_grup == "RECON" else f"Komposit Log Konseptual 1D Endapan Aluvial & Batuan Dasar ({kode_pertama} s/d {kode_terakhir})",
        fontsize=11, fontweight="bold", y=0.97,
    )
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
    sumber_peta=None, digambar_oleh="Alwi Assalam (Misal)",
    tampilkan_target=True, dpi=300, teks_wilayah=None,
    judul_project=None, nama_peta=None, alamat_lengkap=None,
    tampilkan_polygon_shp=True, layers_vektor=None,
):
    alamat_zip = _resolve_alamat_otomatis_shp(nama_proyek, bounds, gdf_roi=gdf_roi, alamat_lengkap=alamat_lengkap or teks_wilayah)
    penulis_bersih = _normalisasi_digambar_oleh(digambar_oleh)
    main_bounds = _compute_main_map_bounds(bounds)
    fig_w_px = int(round(16.0 * dpi))
    fig_h_px = int(round(9.8 * dpi))
    pgw_text = _build_pgw_text(main_bounds, fig_w_px, fig_h_px)

    zip_buf = io.BytesIO()
    prefix_proyek = nama_proyek.replace(" ", "_")
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for idx_peta, item_peta in enumerate(DAFTAR_PILIHAN_PETA, start=1):
            kode_peta = item_peta.split()[0].rstrip(".")
            png_bytes = render_peta_pilihan(
                item_peta, nama_proyek, bounds, rasters,
                df_float=df_float, df_outcrop=df_outcrop, df_recon=df_recon, df_trap=df_trap,
                jaringan_alur_dem=jaringan_alur_dem, jaringan_osm=jaringan_osm, jalur_lacak=jalur_lacak,
                gdf_roi=gdf_roi, gdf_inset=gdf_inset, inset_extent=inset_extent, inset_labels=inset_labels,
                sumber_peta=sumber_peta, digambar_oleh=penulis_bersih,
                tampilkan_target=tampilkan_target, format_file="png", dpi=dpi,
                teks_wilayah=teks_wilayah, mode_layout="svg",
                judul_project=judul_project, nama_peta=item_peta,
                alamat_lengkap=alamat_zip,
                tampilkan_polygon_shp=tampilkan_polygon_shp,
                layers_vektor=layers_vektor,
            )
            slug = item_peta.split(".")[0].strip().replace(" ", "_").replace("/", "-")
            base_name = f"{prefix_proyek}_{idx_peta:02d}_{slug}"
            zf.writestr(f"{base_name}.png", png_bytes)
            zf.writestr(f"{base_name}.pgw", pgw_text)
            zf.writestr(f"{base_name}.prj", _WKT_WGS84 + "\n")
            zf.writestr(f"{base_name}.png.aux.xml", _build_pam_aux_xml(main_bounds, nama_proyek=nama_proyek, kode_peta=kode_peta))
    zip_buf.seek(0)
    return zip_buf.getvalue()
