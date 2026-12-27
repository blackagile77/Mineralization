import streamlit as st
import ee
import numpy as np
import pandas as pd
import geopandas as gpd
from shapely.geometry import Point, LineString
from scipy.ndimage import maximum_filter
import matplotlib
from matplotlib.colors import ListedColormap
from PIL import Image
import os, zipfile, tempfile, urllib.request, urllib.parse, json, io, base64, heapq

from vision_ai import standarisasi_kebulatan, analisis_visual_foto_batuan, ekstrak_excel_dengan_gambar

# ==============================================================================
# KONSTANTA & PARAMETER PEMODELAN (SINGLE SOURCE OF TRUTH)
# ==============================================================================
PROJECT_ID_DEFAULT = "mineralization-518205"
BUFFER_M = 600
RESOLUSI_M = 10
AZ1, AZ2, JARAK_HULU = 135.0, 202.5, 200
Z_EXAG = 1.8

VERSI_KOMPOSIT_L89 = "L89_C02_T1_L2_QA_v1"
SAPROLIT_BASE_M = 4.0
SAPROLIT_SOIL_SCALE_M = 12.0
BEDROCK_BASE_M = 18.0
BEDROCK_MPI_SPAN_M = 35.0

W_IRON = 0.16
W_CLAY = 0.16
W_SILICA = 0.11
W_STRUCT = 0.15
W_HISTORY = 0.12
W_DEFORM = 0.08
W_SOIL = 0.08
W_KONTAK = 0.07
W_PROX = 0.07

RADIUS_KEBULATAN_M = {
    "Angular": 120.0,
    "Sub-Angular": 220.0,
    "Sub-Rounded": 350.0,
    "Rounded": 500.0,
}

# Spesifikasi Formula Sensor Satelit Terkoreksi (Tabel 1 Laporan)
FORMULA_SENSOR_TERKOREKSI = [
    {
        "sensor": "Sentinel-2 MSI Level-2A",
        "parameter": "Indeks Oksida Besi (Gossan) & Alterasi Argilik",
        "formula": "Ferik = B4 / B2; Argilik (OH) = B11 / B12",
        "resolusi": "10 m – 20 m",
    },
    {
        "sensor": "Landsat 8/9 OLI-TIRS Collection 2 L2",
        "parameter": "Indeks Silisifikasi & Anomali Termal",
        "formula": "Silisifikasi SWIR OLI = SR_B6 / SR_B7; Anomali Termal TIRS = ST_B10 (Kelvin)",
        "resolusi": "30 m (OLI) / 100 m resampled 30 m (TIRS)",
    },
    {
        "sensor": "Sentinel-1 GRD (C-Band SAR)",
        "parameter": "Kelurusan Struktur & Kekasaran Morfologi",
        "formula": "Backscatter VV/VH + Filter Tekstur Gradien",
        "resolusi": "10 m",
    },
    {
        "sensor": "Copernicus DEM GLO-30 & ISRIC SoilGrids v2.0",
        "parameter": "Morfometri Lereng, Alur Sungai & Ketebalan Saprolit",
        "formula": "Slope (°), Stream Power Index (SPI), & Depth-to-Bedrock (BDRICM)",
        "resolusi": "30 m (DEM) / 250 m (SoilGrids)",
    },
]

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
            "peran": "Batuan dasar (basement) mafik terdislokasi.",
        },
        {
            "kode": "Teot / Tmd",
            "nama": "Formasi Tinombo & Formasi Dolokapa",
            "umur": "Eosen – Miosen Tengah",
            "litologi": "Lava basal spilitan, andesit, breksi gunungapi, batupasir wacke, dan batulanau.",
            "peran": "Batuan samping (host rock) utama yang diterobos intrusi pembawa mineralisasi.",
        },
        {
            "kode": "Tmbo",
            "nama": "Diorit Boliyohuto",
            "umur": "Miosen Tengah – Miosen Akhir",
            "litologi": "Diorit hingga granodiorit mengandung kuarsa hingga 20%, feldspar, dan biotit.",
            "peran": "Intrusi pembawa panas (heat engine) utama sumber mineralisasi emas–tembaga.",
        },
        {
            "kode": "Tpb / Tppv",
            "nama": "Granodiorit Bumbulan & Batuan Gunungapi Pani",
            "umur": "Pliosen Awal",
            "litologi": "Granodiorit, granit, dasit, serta lava andesit–dasit porfiritik dan tuf.",
            "peran": "Kontrol magmatisme–vulkanisme pembentuk sistem transisi porfiri–epitermal Au-Cu.",
        },
        {
            "kode": "TQpv / Qal",
            "nama": "Batuan Gunungapi Pinogu & Endapan Aluvial",
            "umur": "Pliosen Akhir – Kuarter",
            "litologi": "Aglomerat, tuf, lava andesit–basal muda, serta endapan lepas sungai/pantai (< 50 mdpl, lereng < 5°).",
            "peran": "Batuan penutup muda dan zona akumulasi float serta emas aluvial lembah.",
        },
    ],
}


# ==============================================================================
# KONTRAK GRID, TRANSFORM, JARAK GEODESIK & RUMUS SAPROLIT TERPADU
# ==============================================================================
def _cek_transform_valid(transform) -> tuple[float, float, float, float]:
    """Memvalidasi affine transform dan memastikan orientasi utara-selatan (e < 0)."""
    a = float(getattr(transform, "a", 1.0))
    c = float(getattr(transform, "c", 0.0))
    e = float(getattr(transform, "e", -1.0))
    f = float(getattr(transform, "f", 0.0))
    if not np.isfinite(a) or abs(a) < 1e-12:
        raise ValueError("Transform affine tidak valid: komponen skala X (a) nol/non-finite.")
    if not np.isfinite(e) or abs(e) < 1e-12:
        raise ValueError("Transform affine tidak valid: komponen skala Y (e) nol/non-finite.")
    if e > 0:
        raise ValueError("Transform affine terbalik (e > 0): orientasi utara-selatan harus dikunci sebelum pelacakan.")
    return a, c, e, f


def _validasi_grid_dan_transform(dem_arr, transform, *arrays):
    """Mengunci shape seluruh raster ke dem_arr (float64 dengan NaN untuk no-data) & memvalidasi transform."""
    a, c, e, f = _cek_transform_valid(transform)
    dem_f = np.asarray(dem_arr, dtype=np.float64)
    if dem_f.ndim != 2 or dem_f.size == 0:
        raise ValueError("dem_arr harus berupa array 2D non-kosong.")
    target_shape = dem_f.shape
    dem_clean = np.where(np.isfinite(dem_f), dem_f, np.nan)

    hasil = [dem_clean]
    for idx_arr, arr in enumerate(arrays):
        if arr is None:
            hasil.append(np.full(target_shape, np.nan, dtype=np.float64))
            continue
        arr_f = np.asarray(arr, dtype=np.float64)
        if arr_f.shape != target_shape:
            raise ValueError(f"Shape raster ke-{idx_arr+1} {arr_f.shape} tidak sama dengan dem_arr {target_shape}.")
        hasil.append(np.where(np.isfinite(arr_f), arr_f, np.nan))
    return (a, c, e, f), tuple(hasil)


def indeks_ke_lonlat_pusat(transform, r: int, c: int) -> tuple[float, float]:
    """Mengonversi indeks raster (r, c) ke koordinat pusat piksel (c+0.5, r+0.5)."""
    a, c0, e, f0 = _cek_transform_valid(transform)
    lon = float(c0 + (float(c) + 0.5) * a)
    lat = float(f0 + (float(r) + 0.5) * e)
    return lon, lat


def lonlat_ke_indeks_pusat(transform, lon: float, lat: float, rows: int, cols: int) -> tuple[int, int]:
    """Mengonversi (lon, lat) ke indeks piksel (r, c) berbasis pusat piksel."""
    a, c0, e, f0 = _cek_transform_valid(transform)
    c = int(np.clip(np.floor((float(lon) - c0) / a), 0, cols - 1))
    r = int(np.clip(np.floor((float(lat) - f0) / e), 0, rows - 1))
    return r, c


def jarak_geodesik_m(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    """Menghitung jarak meter aktual (Haversine) antar dua koordinat WGS84."""
    r_bumi = 6371008.8
    lat1_r, lon1_r = np.radians(float(lat1)), np.radians(float(lon1))
    lat2_r, lon2_r = np.radians(float(lat2)), np.radians(float(lon2))
    dlat = lat2_r - lat1_r
    dlon = lon2_r - lon1_r
    h = np.sin(dlat * 0.5) ** 2 + np.cos(lat1_r) * np.cos(lat2_r) * (np.sin(dlon * 0.5) ** 2)
    return float(2.0 * r_bumi * np.arcsin(np.sqrt(np.clip(h, 0.0, 1.0))))


def hitung_kedalaman_saprolit_bedrock(soil_norm: float, mpi_norm: float, slope_deg: float = 12.0) -> tuple[float, float]:
    """Rumus tunggal ketebalan saprolit & zona bedrock (sinkron Web, Peta & Word)."""
    s_val = float(np.clip(soil_norm if np.isfinite(soil_norm) else 0.35, 0.0, 1.0))
    m_val = float(np.clip(mpi_norm if np.isfinite(mpi_norm) else 0.45, 0.0, 1.0))
    slp = float(np.clip(slope_deg if np.isfinite(slope_deg) else 12.0, 0.0, 65.0))
    faktor_lereng = max(0.55, 1.0 - (slp / 95.0))
    saprolit_m = round(max(3.5, (SAPROLIT_BASE_M + s_val * SAPROLIT_SOIL_SCALE_M) * faktor_lereng), 1)
    bedrock_m = round(max(saprolit_m + 6.0, BEDROCK_BASE_M + (1.0 - m_val) * BEDROCK_MPI_SPAN_M), 1)
    return saprolit_m, bedrock_m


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


def koneksi_gee(proj_id):
    if "gee_service_account" in st.secrets:
        creds_dict = dict(st.secrets["gee_service_account"])
        credentials = ee.ServiceAccountCredentials(
            creds_dict["client_email"],
            key_data=json.dumps(creds_dict),
        )
        ee.Initialize(credentials=credentials, project=creds_dict["project_id"])
    else:
        ee.Initialize(project=str(proj_id).strip())


# ==============================================================================
# TAHAP 1: MASKING RASTER GEE, LITOLOGI QAL, ZONASI MPI & SAPROLIT SOILGRIDS
# ==============================================================================
def siapkan_masker_landsat_tirs(aoi_geom: ee.Geometry, start_date: str, end_date: str) -> ee.Image:
    def mask_l89(img):
        qa = img.select("QA_PIXEL")
        fill_mask = qa.bitwiseAnd(1 << 0).eq(0)
        cloud_mask = (
            qa.bitwiseAnd(1 << 1).eq(0)
            .And(qa.bitwiseAnd(1 << 2).eq(0))
            .And(qa.bitwiseAnd(1 << 3).eq(0))
            .And(qa.bitwiseAnd(1 << 4).eq(0))
        )
        sr_bands = img.select(["SR_B2", "SR_B3", "SR_B4", "SR_B5", "SR_B6", "SR_B7"]).multiply(0.0000275).add(-0.2)
        st_kelvin = img.select("ST_B10").multiply(0.00341802).add(149.0)
        st_celsius = st_kelvin.subtract(273.15)

        valid_phys = (
            img.select("ST_B10").gt(0)
            .And(img.select("SR_B6").gt(0))
            .And(img.select("SR_B7").gt(0))
            .And(st_celsius.gt(-10.0))
            .And(st_celsius.lt(70.0))
        )

        silicification_l89 = sr_bands.select("SR_B6").divide(sr_bands.select("SR_B7").max(0.001)).rename("SILICA_L89")
        thermal_anomaly = st_kelvin.rename("LST_K")

        return (
            sr_bands.addBands([silicification_l89, thermal_anomaly])
            .updateMask(fill_mask.And(cloud_mask).And(valid_phys))
        )

    l8 = ee.ImageCollection("LANDSAT/LC08/C02/T1_L2").filterBounds(aoi_geom).filterDate(start_date, end_date).map(mask_l89)
    l9 = ee.ImageCollection("LANDSAT/LC09/C02/T1_L2").filterBounds(aoi_geom).filterDate(start_date, end_date).map(mask_l89)

    komposit = l8.merge(l9).median().clip(aoi_geom)
    return (
        komposit.updateMask(komposit.select("SILICA_L89").gt(0))
        .set({
            "versi_komposit": VERSI_KOMPOSIT_L89,
            "rentang_tanggal": f"{start_date}..{end_date}",
        })
    )


def klasifikasi_litologi_terkoreksi(dem: ee.Image, silica_idx: ee.Image, ferric_idx: ee.Image, aoi_geom: ee.Geometry) -> ee.Image:
    slope_deg = ee.Terrain.slope(dem)
    is_qal = dem.lt(50.0).And(slope_deg.lt(5.0))

    litologi = (
        ee.Image(2)
        .where(silica_idx.gt(0.65).And(is_qal.Not()), 3)
        .where(ferric_idx.gt(0.62).And(dem.gte(120.0)).And(is_qal.Not()), 1)
        .where(is_qal, 4)
        .clip(aoi_geom)
        .updateMask(dem.mask())
        .rename("LITOLOGI_KODE")
    )
    return litologi


def hitung_ambang_zonasi_mpi(mpi_arr: np.ndarray, area_km2: float = None) -> dict:
    arr = np.asarray(mpi_arr, dtype=np.float64)
    valid = arr[np.isfinite(arr) & (arr > 0)]
    if len(valid) == 0:
        return {
            "t_low": 0.35, "t_mod": 0.50, "t_high": 0.62,
            "mpi_min": 0.0, "mpi_max": 0.0, "kelas": [],
        }

    mpi_min = float(np.min(valid))
    mpi_max = float(np.max(valid))
    t_low = round(float(np.percentile(valid, 45)), 3)
    t_mod = round(float(np.percentile(valid, 75)), 3)
    t_high = round(min(float(np.percentile(valid, 94)), mpi_max * 0.92), 3)
    if t_high <= t_mod:
        t_high = round((t_mod + mpi_max) * 0.5, 3)

    total_px = len(valid)
    luas_total_ha = (area_km2 * 100.0) if area_km2 is not None else (total_px * 0.01)

    m_sangat_rendah = valid < t_low
    m_rendah = (valid >= t_low) & (valid < t_mod)
    m_moderat = (valid >= t_mod) & (valid < t_high)
    m_tinggi = valid >= t_high

    kelas_list = []
    for nama_k, mask_k in [
        ("Prospek Sangat Rendah", m_sangat_rendah),
        ("Prospek Rendah-Sedang", m_rendah),
        ("Prospek Moderat", m_moderat),
        ("Prospek Tinggi (Prioritas)", m_tinggi),
    ]:
        prop = float(np.sum(mask_k) / total_px)
        kelas_list.append({
            "nama": nama_k,
            "persen": round(prop * 100.0, 2),
            "luas_ha": round(prop * luas_total_ha, 2),
            "jumlah_piksel": int(np.sum(mask_k)),
        })

    return {
        "t_low": t_low,
        "t_mod": t_mod,
        "t_high": t_high,
        "mpi_min": round(mpi_min, 3),
        "mpi_max": round(mpi_max, 3),
        "total_luas_ha": round(luas_total_ha, 2),
        "kelas": kelas_list,
    }


def sinkronisasi_zonasi_dan_histogram_mpi(mpi_img: ee.Image, aoi_geom: ee.Geometry) -> dict:
    mpi_valid = mpi_img.clip(aoi_geom).updateMask(mpi_img.gt(0))
    stats = mpi_valid.reduceRegion(
        reducer=ee.Reducer.minMax().combine(ee.Reducer.percentile([45, 75, 94]), sharedInputs=True),
        geometry=aoi_geom,
        scale=15,
        maxPixels=1e9,
    ).getInfo() or {}

    mpi_min = float(stats.get("MPI_min", 0.0))
    mpi_max = float(stats.get("MPI_max", 0.697))
    t_low = round(float(stats.get("MPI_p45", 0.35)), 3)
    t_mod = round(float(stats.get("MPI_p75", 0.50)), 3)
    t_high = round(min(float(stats.get("MPI_p94", 0.62)), mpi_max * 0.92), 3)

    pixel_ha = ee.Image.pixelArea().divide(10000.0).updateMask(mpi_valid.mask())

    def luas_mask(m):
        res = pixel_ha.updateMask(m).reduceRegion(
            reducer=ee.Reducer.sum(), geometry=aoi_geom, scale=15, maxPixels=1e9
        ).getInfo() or {}
        return float(res.get("area", 0.0))

    l_sr = luas_mask(mpi_valid.lt(t_low))
    l_r = luas_mask(mpi_valid.gte(t_low).And(mpi_valid.lt(t_mod)))
    l_m = luas_mask(mpi_valid.gte(t_mod).And(mpi_valid.lt(t_high)))
    l_t = luas_mask(mpi_valid.gte(t_high))
    total_ha = max(l_sr + l_r + l_m + l_t, 1e-6)

    return {
        "t_low": t_low,
        "t_mod": t_mod,
        "t_high": t_high,
        "mpi_min": round(mpi_min, 3),
        "mpi_max": round(mpi_max, 3),
        "total_luas_ha": round(total_ha, 2),
        "kelas": [
            {"nama": "Prospek Sangat Rendah", "luas_ha": round(l_sr, 2), "persen": round(100.0 * l_sr / total_ha, 2)},
            {"nama": "Prospek Rendah-Sedang", "luas_ha": round(l_r, 2), "persen": round(100.0 * l_r / total_ha, 2)},
            {"nama": "Prospek Moderat", "luas_ha": round(l_m, 2), "persen": round(100.0 * l_m / total_ha, 2)},
            {"nama": "Prospek Tinggi (Prioritas)", "luas_ha": round(l_t, 2), "persen": round(100.0 * l_t / total_ha, 2)},
        ],
    }


def hitung_slope_derajat_dari_dem(dem_arr: np.ndarray, resolusi_m: float = 10.0) -> np.ndarray:
    arr = np.asarray(dem_arr, dtype=np.float64)
    valid = np.isfinite(arr)
    med = float(np.median(arr[valid])) if np.any(valid) else 0.0
    dem_clean = np.nan_to_num(arr, nan=med)
    dz_dy, dz_dx = np.gradient(dem_clean, max(float(resolusi_m), 1.0))
    slope_deg = np.degrees(np.arctan(np.hypot(dz_dx, dz_dy)))
    return np.where(valid, slope_deg, np.nan)


def ekstrak_ketebalan_saprolit_soilgrids(stasiun_list: list, dem: ee.Image) -> list:
    bdr_img = ee.Image("ISRIC/SoilGrids250m/v2_0/BDRICM_M_250m_ll").divide(100.0).rename("bdr_m")
    slope_img = ee.Terrain.slope(dem).rename("slope_deg")
    gabungan = bdr_img.addBands(dem.rename("elev_m")).addBands(slope_img)

    hasil = []
    for st_item in stasiun_list:
        pt = ee.Geometry.Point([float(st_item["lon"]), float(st_item["lat"])])
        samp = gabungan.reduceRegion(reducer=ee.Reducer.first(), geometry=pt, scale=250).getInfo() or {}
        elev = float(samp.get("elev_m") or st_item.get("elevasi_mdpl") or st_item.get("elevasi", 100.0))
        slope = float(samp.get("slope_deg") or st_item.get("lereng_deg", 12.0))
        bdr_raw = samp.get("bdr_m")

        if bdr_raw is not None and float(bdr_raw) > 0:
            faktor_lereng = max(0.45, 1.0 - (slope / 65.0))
            saprolit_m = round(float(bdr_raw) * faktor_lereng, 2)
            sumber = "ISRIC SoilGrids 250m (BDRICM) terkoreksi lereng DEM"
        else:
            saprolit_m, _ = hitung_kedalaman_saprolit_bedrock(0.35, 0.45, slope)
            sumber = "Estimasi morfometri lereng DEM (fallback SoilGrids)"

        st_baru = dict(st_item)
        st_baru["elevasi_mdpl"] = round(elev, 1)
        st_baru["lereng_deg"] = round(slope, 1)
        st_baru["ketebalan_saprolit_m"] = saprolit_m
        st_baru["sumber_saprolit"] = sumber
        hasil.append(st_baru)
    return hasil


def _erode_mask_np(mask: np.ndarray, iterasi: int = 3) -> np.ndarray:
    inner = np.asarray(mask, dtype=bool).copy()
    for _ in range(iterasi):
        mp = np.pad(inner, 1, mode="constant", constant_values=False)
        inner = mp[:-2, 1:-1] & mp[2:, 1:-1] & mp[1:-1, :-2] & mp[1:-1, 2:]
    return inner


def _gaussian_blur_np(arr: np.ndarray, sigma: float = 1.8) -> np.ndarray:
    radius = max(1, int(np.ceil(3.0 * sigma)))
    x = np.arange(-radius, radius + 1, dtype=np.float64)
    kernel = np.exp(-0.5 * (x / sigma) ** 2)
    kernel /= np.sum(kernel)

    pad_x = np.pad(arr, ((0, 0), (radius, radius)), mode="edge")
    temp = np.zeros_like(arr, dtype=np.float64)
    cols = arr.shape[1]
    for i, w in enumerate(kernel):
        temp += w * pad_x[:, i : i + cols]

    pad_y = np.pad(temp, ((radius, radius), (0, 0)), mode="edge")
    out = np.zeros_like(arr, dtype=np.float64)
    rows = arr.shape[0]
    for i, w in enumerate(kernel):
        out += w * pad_y[i : i + rows, :]
    return out


def _thin_ridges_nms(mag: np.ndarray, angle_deg: np.ndarray) -> np.ndarray:
    mp = np.pad(mag, 1, mode="constant", constant_values=0.0)
    c = mp[1:-1, 1:-1]
    a = angle_deg % 180.0

    d0 = (a < 22.5) | (a >= 157.5)
    d45 = (a >= 22.5) & (a < 67.5)
    d90 = (a >= 67.5) & (a < 112.5)
    d135 = (a >= 112.5) & (a < 157.5)

    keep = np.zeros_like(c, dtype=bool)
    keep[d0] = (c[d0] >= mp[1:-1, 2:][d0]) & (c[d0] >= mp[1:-1, :-2][d0])
    keep[d45] = (c[d45] >= mp[:-2, 2:][d45]) & (c[d45] >= mp[2:, :-2][d45])
    keep[d90] = (c[d90] >= mp[:-2, 1:-1][d90]) & (c[d90] >= mp[2:, 1:-1][d90])
    keep[d135] = (c[d135] >= mp[:-2, :-2][d135]) & (c[d135] >= mp[2:, 2:][d135])
    return np.where(keep, c, 0.0)


def ekstrak_lineament_hough(
    dem_grid: np.ndarray,
    bounds,
    min_panjang_km: float = 0.6,
    max_panjang_km: float = 2.5,
    max_garis: int = 28,
    struct_arr: np.ndarray = None,
) -> list:
    if hasattr(bounds, "left"):
        lon_min, lat_min, lon_max, lat_max = float(bounds.left), float(bounds.bottom), float(bounds.right), float(bounds.top)
    else:
        lon_min, lat_min, lon_max, lat_max = [float(x) for x in bounds]

    dem_arr = np.asarray(dem_grid, dtype=np.float64)
    if dem_arr.ndim != 2:
        return []
    ny, nx = dem_arr.shape
    if ny < 12 or nx < 12:
        return []

    valid_mask = np.isfinite(dem_arr)
    inner_mask = _erode_mask_np(valid_mask, iterasi=3)

    med_dem = float(np.median(dem_arr[valid_mask])) if np.any(valid_mask) else 0.0
    dem_valid = np.nan_to_num(dem_arr, nan=med_dem)
    dem_smooth = _gaussian_blur_np(dem_valid, sigma=1.8)

    p = np.pad(dem_smooth, 1, mode="edge")
    gx = (p[:-2, 2:] + 2.0 * p[1:-1, 2:] + p[2:, 2:]) - (p[:-2, :-2] + 2.0 * p[1:-1, :-2] + p[2:, :-2])
    gy = (p[2:, :-2] + 2.0 * p[2:, 1:-1] + p[2:, 2:]) - (p[:-2, :-2] + 2.0 * p[:-2, 1:-1] + p[:-2, 2:])
    grad_mag = np.hypot(gx, gy)
    grad_angle = np.rad2deg(np.arctan2(gy, gx))

    if struct_arr is not None and np.asarray(struct_arr).shape == dem_arr.shape:
        st_arr = np.asarray(struct_arr, dtype=np.float64)
        st_valid = st_arr[np.isfinite(st_arr)]
        st_clean = np.nan_to_num(st_arr, nan=0.0)
        g_p98 = float(np.percentile(grad_mag, 98)) if np.any(grad_mag > 0) else 1.0
        s_p98 = float(np.percentile(st_valid, 98)) if st_valid.size > 0 else 1.0
        g_norm = grad_mag / max(g_p98, 1e-6)
        s_norm = st_clean / max(s_p98, 1e-6)
        combined_mag = 0.65 * np.clip(g_norm, 0.0, 1.5) + 0.35 * np.clip(s_norm, 0.0, 1.5)
    else:
        combined_mag = grad_mag

    combined_mag = np.where(inner_mask, combined_mag, 0.0)
    ridges = _thin_ridges_nms(combined_mag, grad_angle)

    nonzero_ridges = ridges[ridges > 0]
    if len(nonzero_ridges) == 0:
        return []
    edges = ridges >= np.percentile(nonzero_ridges, 72)

    lat_mid = 0.5 * (lat_min + lat_max)
    lebar_km = (lon_max - lon_min) * 111.32 * max(np.cos(np.radians(lat_mid)), 0.2)
    km_per_px = max(lebar_km / max(nx, 1), 1e-5)

    min_len_px = max(int(min_panjang_km / km_per_px), 8)
    max_len_px = max(int(max_panjang_km / km_per_px), min_len_px + 8)
    max_gap_px = max(int(0.15 / km_per_px), 4)

    segmen_px = []
    ys, xs = np.nonzero(edges)
    if len(xs) > 0:
        thetas = np.deg2rad(np.arange(0, 180, 1))
        cos_t, sin_t = np.cos(thetas), np.sin(thetas)
        diag = int(np.ceil(np.hypot(nx, ny)))
        acc = np.zeros((2 * diag, len(thetas)), dtype=np.int32)

        rhos = np.round(xs[:, None] * cos_t[None, :] + ys[:, None] * sin_t[None, :]).astype(int) + diag
        for t_idx in range(len(thetas)):
            np.add.at(acc[:, t_idx], rhos[:, t_idx], 1)

        aktif = np.ones(len(xs), dtype=bool)
        for _ in range(max_garis * 3):
            if len(segmen_px) >= max_garis:
                break
            idx_max = np.argmax(acc)
            r_idx, t_idx = np.unravel_index(idx_max, acc.shape)
            if acc[r_idx, t_idx] < min_len_px:
                break

            rho_val = r_idx - diag
            theta_val = thetas[t_idx]
            dist = np.abs(xs * np.cos(theta_val) + ys * np.sin(theta_val) - rho_val)
            inliers = np.where(aktif & (dist <= 1.5))[0]

            if len(inliers) >= min_len_px:
                pts = np.column_stack([xs[inliers], ys[inliers]])
                arah = np.array([-np.sin(theta_val), np.cos(theta_val)])
                proj = pts @ arah
                order = np.argsort(proj)
                pts_urut = pts[order]
                proj_urut = proj[order]

                split_idx = np.where(np.diff(proj_urut) > max_gap_px)[0] + 1
                for grp in np.split(pts_urut, split_idx):
                    if len(grp) < 4:
                        continue
                    p1, p2 = grp[0], grp[-1]
                    panjang_px = np.hypot(p2[0] - p1[0], p2[1] - p1[1])
                    if min_len_px <= panjang_px <= max_len_px:
                        segmen_px.append(((int(p1[0]), int(p1[1])), (int(p2[0]), int(p2[1]))))
                        if len(segmen_px) >= max_garis:
                            break
                aktif[inliers] = False

            acc[max(0, r_idx - 14) : r_idx + 15, max(0, t_idx - 7) : t_idx + 8] = 0

    hasil_lineaments = []
    dx_deg = (lon_max - lon_min) / max(nx, 1)
    dy_deg = (lat_max - lat_min) / max(ny, 1)
    for (x1, y1), (x2, y2) in segmen_px:
        lon1 = float(np.clip(lon_min + (x1 + 0.5) * dx_deg, lon_min, lon_max))
        lon2 = float(np.clip(lon_min + (x2 + 0.5) * dx_deg, lon_min, lon_max))
        lat1 = float(np.clip(lat_max - (y1 + 0.5) * dy_deg, lat_min, lat_max))
        lat2 = float(np.clip(lat_max - (y2 + 0.5) * dy_deg, lat_min, lat_max))

        panjang_km = jarak_geodesik_m(lat1, lon1, lat2, lon2) / 1000.0
        dx_km = (lon2 - lon1) * 111.32 * max(np.cos(np.radians(lat_mid)), 0.2)
        dy_km = (lat2 - lat1) * 110.57
        azimut_deg = float((np.degrees(np.arctan2(dx_km, dy_km)) + 360.0) % 180.0)

        hasil_lineaments.append({
            "lon": [lon1, lon2],
            "lat": [lat1, lat2],
            "panjang_km": round(panjang_km, 2),
            "azimut_deg": round(azimut_deg, 1),
        })

    return hasil_lineaments


# ==============================================================================
# UTILITAS HIDROLOGI, VEKTOR & INPUT LAPANGAN
# ==============================================================================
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
            new_x.extend([0.75 * p0x + 0.25 * p1x, 0.25 * p0x + 0.75 * p1x])
            new_y.extend([0.75 * p0y + 0.25 * p1y, 0.25 * p0y + 0.75 * p1y])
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
    south, west, north, east = bounds.bottom - pad, bounds.left - pad, bounds.top + pad, bounds.right + pad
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
        "https://overpass.kumi.systems/api/interpreter",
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
        "sungai_osm_lat": sungai_osm_lat,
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
    _cek_transform_valid(transform)
    dem_f = np.asarray(dem_arr, dtype=np.float64)
    rows, cols = dem_f.shape
    if rows < 12 or cols < 12:
        return {"alur_besar_lon": [], "alur_besar_lat": [], "alur_kecil_lon": [], "alur_kecil_lat": []}

    water_clean = np.nan_to_num(np.asarray(water_arr, dtype=np.float64), nan=0.0)
    med = float(np.median(dem_f[np.isfinite(dem_f)])) if np.isfinite(dem_f).any() else 0.0
    dem_smooth = np.nan_to_num(dem_f, nan=med).copy()
    for _ in range(2):
        dem_pad = np.pad(dem_smooth, 1, mode="edge")
        dem_smooth = (
            dem_pad[:-2, :-2] + dem_pad[:-2, 1:-1] + dem_pad[:-2, 2:]
            + dem_pad[1:-1, :-2] + dem_pad[1:-1, 1:-1] * 2.0 + dem_pad[1:-1, 2:]
            + dem_pad[2:, :-2] + dem_pad[2:, 1:-1] + dem_pad[2:, 2:]
        ) / 10.0

    dem_filled = priority_flood_fill(dem_smooth - (water_clean * 14.0))

    next_r = np.full((rows, cols), -1, dtype=np.int32)
    next_c = np.full((rows, cols), -1, dtype=np.int32)
    dirs = [
        (-1, -1, 1.414), (-1, 0, 1.0), (-1, 1, 1.414),
        (0, -1, 1.0),                  (0, 1, 1.0),
        (1, -1, 1.414),  (1, 0, 1.0),  (1, 1, 1.414),
    ]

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
    for idx_flat in np.argsort(dem_filled.ravel())[::-1]:
        r, c = divmod(int(idx_flat), cols)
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

    start_nodes = [
        (float(acc[r, c]), r, c)
        for r in range(1, rows - 1)
        for c in range(1, cols - 1)
        if acc[r, c] >= ambang_kecil and (in_deg[r, c] == 0 or in_deg[r, c] >= 2)
    ]
    start_nodes.sort(key=lambda x: (x[0], x[1], x[2]))

    for _, sr, sc in start_nodes:
        curr_r, curr_c = sr, sc
        seg_lons, seg_lats, seg_acc = [], [], []
        while 0 <= curr_r < rows and 0 <= curr_c < cols and acc[curr_r, curr_c] >= ambang_kecil:
            lon_p, lat_p = indeks_ke_lonlat_pusat(transform, curr_r, curr_c)
            seg_lons.append(lon_p)
            seg_lats.append(lat_p)
            seg_acc.append(float(acc[curr_r, curr_c]))

            nr, nc = next_r[curr_r, curr_c], next_c[curr_r, curr_c]
            if nr < 0 or nc < 0 or (curr_r, curr_c, nr, nc) in visited_edge:
                break
            visited_edge.add((curr_r, curr_c, nr, nc))
            curr_r, curr_c = nr, nc
            if in_deg[curr_r, curr_c] >= 2:
                lon_p2, lat_p2 = indeks_ke_lonlat_pusat(transform, curr_r, curr_c)
                seg_lons.append(lon_p2)
                seg_lats.append(lat_p2)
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
        "alur_kecil_lat": alur_kecil_lat,
    }


def klasterisasi_spasial_otomatis(df, jarak_pisah_m=500.0):
    """Klasterisasi deterministik berbasis jarak meter aktual (independen urutan baris)."""
    if df is None or df.empty:
        return []
    coords = [
        (i, float(r["lat"]), float(r["lon"]), str(r.get("id", "")))
        for i, r in df.iterrows()
    ]
    coords_sorted = sorted(coords, key=lambda x: (round(x[1], 6), round(x[2], 6), x[3]))
    centers = []
    label_by_idx = {}
    for orig_idx, lat, lon, _ in coords_sorted:
        assigned = next(
            (idx_c for idx_c, (clat, clon) in enumerate(centers) if jarak_geodesik_m(lat, lon, clat, clon) <= jarak_pisah_m),
            None,
        )
        if assigned is None:
            centers.append((lat, lon))
            assigned = len(centers) - 1
        label_by_idx[orig_idx] = f"Klaster {assigned + 1}"
    return [label_by_idx[i] for i in df.index]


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
        if df.empty:
            return pd.DataFrame(), gpd.GeoDataFrame()

        df["id"] = df["id"].fillna(pd.Series([f"FLT-{i+1}" for i in range(len(df))])) if "id" in df.columns else [f"FLT-{i+1}" for i in range(len(df))]
        auto_k = klasterisasi_spasial_otomatis(df)
        df["klaster"] = auto_k if ("klaster" not in df.columns or df["klaster"].dropna().empty) else df["klaster"].fillna(pd.Series(auto_k))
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


def ambil_geologi_otomatis_esdm_dan_satelit(
    bounds, area_km2, lit_arr, clay_arr, silica_arr, spi_arr, history_arr,
    dem_arr=None, resolusi_m=10.0
):
    baris_esdm = []
    endpoints_esdm = [
        "https://georima.esdm.go.id/arcgis/rest/services/Geologi/Peta_Geologi_Regional/MapServer/0/query",
        "https://georima.esdm.go.id/arcgis/rest/services/Geologi/Geologi_Indonesia/MapServer/0/query",
        "https://geologi.esdm.go.id/arcgis/rest/services/Peta_Geologi/MapServer/0/query",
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
        "f": "json",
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
                                "Peran Geologi & Mineralisasi": "Formasi Regional Resmi ESDM",
                            })
                    break
        except Exception:
            continue

    lit_f = np.asarray(lit_arr, dtype=np.float64)
    clay_f = np.asarray(clay_arr, dtype=np.float64)
    silica_f = np.asarray(silica_arr, dtype=np.float64)
    spi_f = np.asarray(spi_arr, dtype=np.float64)
    hist_f = np.asarray(history_arr, dtype=np.float64)

    valid_mask = np.isfinite(lit_f)
    geo_grid = np.where(lit_f == 1, 1.0, 2.0)
    mask_alterasi = (np.nan_to_num(clay_f, nan=-1.0) > 0.62) | (np.nan_to_num(silica_f, nan=-1.0) > 0.65)

    if dem_arr is not None:
        dem_f = np.asarray(dem_arr, dtype=np.float64)
        slope_deg = hitung_slope_derajat_dari_dem(dem_f, resolusi_m=resolusi_m)
        mask_aluvial = np.isfinite(dem_f) & (dem_f < 50.0) & (slope_deg < 5.0) & (np.nan_to_num(spi_f, nan=-1.0) > 0.55)
    else:
        mask_aluvial = (np.nan_to_num(spi_f, nan=-1.0) > 0.85) & (np.nan_to_num(hist_f, nan=1.0) < 0.35)

    geo_grid = np.where(mask_alterasi & (~mask_aluvial), 3.0, geo_grid)
    geo_grid = np.where(mask_aluvial, 4.0, geo_grid)
    geo_grid = np.where(valid_mask, geo_grid, np.nan)

    daftar_satuan = [
        (1, "Satuan Batuan Intrusif Mafik–Intermediet (Diorit / Granodiorit)", "Tersier (Miosen–Pliosen)", "Batuan pembawa utama (host rock) intrusi pembentuk sistem Au-Cu"),
        (2, "Satuan Batuan Vulkanik Silisik & Piroklastik (Dasit / Tuf)", "Pliosen–Plistosen", "Batuan tudung vulkanik; kaya silika dan rekahan hidrotermal"),
        (3, "Zona Alterasi Hidrotermal (Argilik – Silisifikasi – Gossan)", "Sin-Mineralisasi", "Zona ubahan larutan hidrotermal (prioritas utama singkapan & bor)"),
        (4, "Endapan Aluvial & Koluvial Lembah Sungai (< 50 mdpl, Lereng < 5°)", "Kuarter (Holosen)", "Material rombakan lembah rendah; zona akumulasi float & emas aluvial"),
    ]

    valid_cells = geo_grid[np.isfinite(geo_grid)]
    denom = max(len(valid_cells), 1)
    baris_satelit = []
    for kode_id, nama_sat, umur_sat, peran_sat in daftar_satuan:
        persen = float(np.sum(valid_cells == kode_id) / denom * 100.0)
        luas_sat = persen / 100.0 * area_km2
        baris_satelit.append({
            "Sumber Data": "Multi-Satelit (Sentinel-2 + Landsat OLI-TIRS + DEM)",
            "Satuan / Formasi Batuan": nama_sat,
            "Umur / Simbol": umur_sat,
            "Proporsi Area": f"{persen:.1f} % ({luas_sat:.2f} km²)".replace(".", ","),
            "Peran Geologi & Mineralisasi": peran_sat,
        })

    return geo_grid, pd.DataFrame(baris_esdm + baris_satelit)


def hitung_klasifikasi_van_zuidam(dem_arr, area_km2):
    arr = np.asarray(dem_arr, dtype=np.float64)
    valid_dem = arr[np.isfinite(arr)]
    total_px = len(valid_dem)
    if total_px == 0:
        return []
    kelas = [
        ("Dataran (< 50 mdpl)", valid_dem < 50, "Dataran Fluvial / Aluvial Lembah"),
        ("Perbukitan Rendah (50 – 200 mdpl)", (valid_dem >= 50) & (valid_dem < 200), "Perbukitan Bergelombang / Kaki Intrusi"),
        ("Perbukitan Sedang (200 – 500 mdpl)", (valid_dem >= 200) & (valid_dem < 500), "Perbukitan Intrusi & Aliran Lava"),
        ("Perbukitan Tinggi (500 – 1.000 mdpl)", (valid_dem >= 500) & (valid_dem < 1000), "Punggungan Struktural Terjal"),
        ("Pegunungan (> 1.000 mdpl)", valid_dem >= 1000, "Pegunungan Volkano-Plutonik"),
    ]
    rows = []
    for nama_k, mask, satuan_g in kelas:
        prop = float(np.sum(mask) / total_px)
        rows.append([
            nama_k,
            satuan_g,
            f"{prop * area_km2:.2f} km²".replace(".", ","),
            f"{prop * 100.0:.1f} %".replace(".", ","),
        ])
    return rows


def prediksi_mineral_target(row_float, skor_mpi, skor_gossan_sat, skor_clay_sat, skor_silica_sat, skor_struct_sat, skor_hist_sat, satuan_batuan):
    teks_lit = str(row_float.get("litologi", "")).lower()
    vg = float(row_float.get("vis_gossan", 0.0))
    vq = float(row_float.get("vis_quartz", 0.0))
    vs = float(row_float.get("vis_sulfide", 0.0))
    vc = float(row_float.get("vis_cu_chl", 0.0))
    ada_foto = (row_float.get("foto_b64") is not None) or bool(row_float.get("foto_makro"))

    if (vc > 0.18) or ("malakit" in teks_lit) or ("kalkopirit" in teks_lit) or ("tembaga" in teks_lit) or ("Mafik" in satuan_batuan and skor_gossan_sat > 0.58):
        tipe_endapan = "Transisi Porfiri–Epitermal Sulfidasi Menengah (Au-Cu)"
        mineral_target = "Emas (Au) - Tembaga (Kalkopirit, Bornit, Kalkosit Supergen, Pirit)"
    elif (vg > 0.25) or ("gossan" in teks_lit) or ("hematit" in teks_lit) or ("limonit" in teks_lit):
        if skor_clay_sat > 0.55 or "argilik" in teks_lit or "vuggy" in teks_lit:
            tipe_endapan = "Transisi Porfiri–Epitermal Sulfidasi Menengah / Gossan Cap (Au-Cu-Ag)"
            mineral_target = "Emas (Au) & Tembaga Oksida/Supergen dalam Zona Hematit-Goetit & Kuarsa Vuggy"
        else:
            tipe_endapan = "Zona Oksidasi Sulfida / Iron Cap Porfiri-Epitermal (Au-Cu)"
            mineral_target = "Emas Bebas (Free Gold) & Tembaga Sekunder Terasosiasi Gossan Hematit-Limonit"
    elif (vq > 0.28) or (vs > 0.12) or (skor_silica_sat > 0.65) or ("quartz" in teks_lit) or ("kuarsa" in teks_lit) or ("silika" in teks_lit):
        tipe_endapan = "Epitermal Sulfidasi Menengah / Urat Kuarsa-Sulfida (Au-Cu ± Ag)"
        mineral_target = "Emas (Au), Tembaga (Kalkopirit), & Perak dalam Urat Kuarsa-Karbonat-Sulfida"
    else:
        if skor_struct_sat > 0.62 and skor_hist_sat > 0.58:
            tipe_endapan = "Simpul Sesar Transisi Porfiri–Epitermal (Au-Cu)"
            mineral_target = "Emas (Au) - Tembaga (Kalkopirit-Pirit) pada Perpotongan Sesar Utama"
        elif "Mafik" in satuan_batuan:
            tipe_endapan = "Mineralisasi Terkontrol Intrusi / Struktur (Au-Cu)"
            mineral_target = "Emas (Au) - Sulfida Tembaga (Kalkopirit/Pirit) pada Rekahan Batuan Intrusif"
        else:
            tipe_endapan = "Epitermal Sulfidasi Menengah / Urat Kuarsa Hidrotermal (Au-Cu)"
            mineral_target = "Emas (Au) & Kalkopirit dalam Urat Silika/Kuarsa Batuan Vulkanik"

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


def pilih_puncak_mpi_nms(
    mpi_c: np.ndarray,
    dem_c: np.ndarray,
    transform,
    resolusi_m: float,
    max_titik: int = 6,
    min_jarak_m: float = 350.0,
    skor_minimum_absolut: float = 0.0,
    persentil_prioritas: float = 90.0,
    sertakan_kontrol_jika_kurang: bool = False,
):
    """Memilih puncak lokal MPI tertinggi secara terurut lalu menyaring jarak minimum (NMS)."""
    rows, cols = dem_c.shape
    min_jarak_px = max(4, int(min_jarak_m / max(resolusi_m, 10)))
    valid_aoi = np.isfinite(mpi_c) & np.isfinite(dem_c) & (mpi_c > 0)
    if not np.any(valid_aoi):
        return [], 0.0

    valid_vals = mpi_c[valid_aoi]
    mpi_max_valid = float(np.max(valid_vals))
    p_thresh = float(np.nanpercentile(valid_vals, persentil_prioritas))
    ambang_aktif = max(float(skor_minimum_absolut), min(p_thresh, mpi_max_valid * 0.90))

    skor_grid = np.where(valid_aoi, mpi_c, -np.inf).copy()
    skor_grid[:2, :] = -np.inf
    skor_grid[-2:, :] = -np.inf
    skor_grid[:, :2] = -np.inf
    skor_grid[:, -2:] = -np.inf

    footprint = max(3, min_jarak_px * 2 + 1)
    lokal_max = (skor_grid == maximum_filter(skor_grid, size=footprint, mode="nearest")) & np.isfinite(skor_grid)
    r_idx, c_idx = np.where(lokal_max)

    kandidat = sorted(
        [(float(mpi_c[r, c]), int(r), int(c)) for r, c in zip(r_idx, c_idx) if float(mpi_c[r, c]) > 0.1],
        key=lambda x: (-x[0], x[1], x[2]),
    )

    terpilih = []
    for skor_v, r_v, c_v in kandidat:
        if all(np.hypot(r_v - tr, c_v - tc) >= min_jarak_px for _, tr, tc in terpilih):
            terpilih.append((skor_v, r_v, c_v))
            if len(terpilih) >= max_titik * 2:
                break

    prioritas = [t for t in terpilih if t[0] >= ambang_aktif][:max_titik]
    if not prioritas and terpilih:
        prioritas = [terpilih[0]]

    hasil = [(skor_v, r_v, c_v, "Prioritas Tinggi (Sesuai Ambang)") for skor_v, r_v, c_v in prioritas]
    if sertakan_kontrol_jika_kurang and len(hasil) < max_titik:
        prior_set = {(r, c) for _, r, c, _ in hasil}
        for skor_v, r_v, c_v in terpilih:
            if (r_v, c_v) not in prior_set:
                hasil.append((skor_v, r_v, c_v, "Kontrol / Latar Belakang"))
                if len(hasil) >= max_titik:
                    break

    return hasil, round(ambang_aktif, 3)


def deteksi_target_belum_survei(
    dem_arr, mpi_arr, iron_arr, clay_arr, silica_arr, struct_arr, hist_arr, spi_arr, lit_arr,
    transform, resolusi_m, soil_arr=None,
    skor_minimum_absolut: float = 0.0,
    persentil_prioritas: float = 90.0,
    sertakan_kontrol_jika_kurang: bool = False,
    df_observasi: pd.DataFrame | None = None,
):
    _, (dem_c, mpi_c, iron_c, clay_c, silica_c, struct_c, hist_c, spi_c, lit_c, soil_c) = _validasi_grid_dan_transform(
        dem_arr, transform, mpi_arr, iron_arr, clay_arr, silica_arr, struct_arr, hist_arr, spi_arr, lit_arr, soil_arr
    )
    rows, cols = dem_c.shape
    min_jarak_px = max(4, int(350 / max(resolusi_m, 10)))
    slope_arr = hitung_slope_derajat_dari_dem(dem_c, resolusi_m=resolusi_m)

    puncak_terpilih, _ = pilih_puncak_mpi_nms(
        mpi_c=mpi_c,
        dem_c=dem_c,
        transform=transform,
        resolusi_m=resolusi_m,
        max_titik=6,
        min_jarak_m=350.0,
        skor_minimum_absolut=skor_minimum_absolut,
        persentil_prioritas=persentil_prioritas,
        sertakan_kontrol_jika_kurang=sertakan_kontrol_jika_kurang,
    )

    recon_rows, koordinat_terpakai = [], []
    for i, (max_val, r_best, c_best, kelas_prioritas) in enumerate(puncak_terpilih):
        koordinat_terpakai.append((r_best, c_best))
        lon_pt, lat_pt = indeks_ke_lonlat_pusat(transform, r_best, c_best)
        elev_pt = float(dem_c[r_best, c_best])
        slope_pt = float(slope_arr[r_best, c_best]) if np.isfinite(slope_arr[r_best, c_best]) else 12.0
        satuan_batuan = "Mafik / Intrusif" if int(np.nan_to_num(lit_c[r_best, c_best], nan=2)) == 1 else "Silisik / Vulkanik"

        soil_val = float(soil_c[r_best, c_best]) if np.isfinite(soil_c[r_best, c_best]) else 0.35
        saprolit_m, _ = hitung_kedalaman_saprolit_bedrock(soil_val, max_val, slope_pt)

        tipe_endapan, mineral_target, status_kronologi, _ = prediksi_mineral_target(
            {}, max_val,
            float(np.nan_to_num(iron_c[r_best, c_best], nan=0.0)),
            float(np.nan_to_num(clay_c[r_best, c_best], nan=0.0)),
            float(np.nan_to_num(silica_c[r_best, c_best], nan=0.0)),
            float(np.nan_to_num(struct_c[r_best, c_best], nan=0.0)),
            float(np.nan_to_num(hist_c[r_best, c_best], nan=0.0)),
            satuan_batuan,
        )

        is_ctrl = kelas_prioritas.startswith("Kontrol")
        recon_rows.append({
            "kode_target": f"CTRL-{i+1:02d}" if is_ctrl else f"RECON-{i+1:02d}",
            "klaster_zona": f"Zona Prospek {i+1} ({satuan_batuan.split('/')[0].strip()})",
            "jenis_titik": kelas_prioritas,
            "lat": round(lat_pt, 6),
            "lon": round(lon_pt, 6),
            "elevasi_mdpl": round(elev_pt, 1),
            "lereng_deg": round(slope_pt, 1),
            "ketebalan_saprolit_m": saprolit_m,
            "skor_mpi": round(max_val, 3),
            "kontrol_struktur": round(float(np.nan_to_num(struct_c[r_best, c_best], nan=0.0)), 3),
            "indeks_gossan": round(float(np.nan_to_num(iron_c[r_best, c_best], nan=0.0)), 3),
            "indeks_argilik": round(float(np.nan_to_num(clay_c[r_best, c_best], nan=0.0)), 3),
            "indeks_silika": round(float(np.nan_to_num(silica_c[r_best, c_best], nan=0.0)), 3),
            "kronologi_lahan": status_kronologi,
            "litologi_lokal": satuan_batuan,
            "tipe_endapan": tipe_endapan,
            "potensi_mineral": mineral_target,
        })

    # Mask NaN terpisah agar piksel sungai valid (spi_c finite) tidak terbuang bila mpi_c NaN
    valid_trap = np.isfinite(spi_c) & np.isfinite(dem_c)
    mpi_safe = np.where(np.isfinite(mpi_c), mpi_c, 0.0)
    skor_trap = np.where(valid_trap, spi_c * 0.80 + mpi_safe * 0.20, -1.0)
    skor_trap[:2, :] = -1.0; skor_trap[-2:, :] = -1.0
    skor_trap[:, :2] = -1.0; skor_trap[:, -2:] = -1.0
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
        lon_tr, lat_tr = indeks_ke_lonlat_pusat(transform, rt, ct)
        elev_tr = float(dem_c[rt, ct])
        slope_tr = float(slope_arr[rt, ct]) if np.isfinite(slope_arr[rt, ct]) else 12.0
        satuan_tr = "Endapan Aluvial Kuarter (Qal)" if (elev_tr < 50.0 and slope_tr < 5.0) else "Endapan Lembah / Koluvial Sungai"

        trap_rows.append({
            "kode_target": f"TRAP-{j+1:02d}",
            "klaster_zona": f"Jebakan Sungai {j+1}",
            "jenis_titik": "Titik Sungai / Jebakan Float & Pendulangan",
            "lat": round(lat_tr, 6),
            "lon": round(lon_tr, 6),
            "elevasi_mdpl": round(elev_tr, 1),
            "lereng_deg": round(slope_tr, 1),
            "ketebalan_saprolit_m": 0.0,
            "skor_mpi": round(float(np.nan_to_num(mpi_c[rt, ct], nan=0.0)), 3),
            "kontrol_struktur": round(float(np.nan_to_num(struct_c[rt, ct], nan=0.0)), 3),
            "indeks_gossan": round(float(np.nan_to_num(iron_c[rt, ct], nan=0.0)), 3),
            "indeks_argilik": round(float(np.nan_to_num(clay_c[rt, ct], nan=0.0)), 3),
            "indeks_silika": round(float(np.nan_to_num(silica_c[rt, ct], nan=0.0)), 3),
            "kronologi_lahan": "Jalur Erosi & Transportasi Aluvial",
            "litologi_lokal": satuan_tr,
            "tipe_endapan": "Endapan Aluvial / Rombakan Hulu",
            "potensi_mineral": "Jejak Float Kuarsa/Gossan & Butiran Emas Dulang (Panning)",
        })

        r0, r1 = max(0, rt - min_jarak_px), min(rows, rt + min_jarak_px + 1)
        c0, c1 = max(0, ct - min_jarak_px), min(cols, ct + min_jarak_px + 1)
        skor_trap[r0:r1, c0:c1] = -1.0

    # Anchor titik observasi lapangan (jika ada) tanpa menimpa daftar RECON/TRAP
    obs_rows = []
    if df_observasi is not None and not df_observasi.empty and {"lat", "lon"}.issubset(df_observasi.columns):
        for idx, row_o in df_observasi.iterrows():
            lat_o = pd.to_numeric(row_o.get("lat"), errors="coerce")
            lon_o = pd.to_numeric(row_o.get("lon"), errors="coerce")
            if not (np.isfinite(lat_o) and np.isfinite(lon_o)):
                continue
            ro, co = lonlat_ke_indeks_pusat(transform, float(lon_o), float(lat_o), rows, cols)
            elev_o = float(dem_c[ro, co]) if np.isfinite(dem_c[ro, co]) else 0.0
            slope_o = float(slope_arr[ro, co]) if np.isfinite(slope_arr[ro, co]) else 12.0
            mpi_o = float(mpi_c[ro, co]) if np.isfinite(mpi_c[ro, co]) else 0.0
            obs_rows.append({
                "kode_target": str(row_o.get("id", f"OBS-{idx+1:02d}")),
                "klaster_zona": str(row_o.get("klaster", "Observasi Lapangan")),
                "jenis_titik": "Observasi Lapangan (Terukur)",
                "lat": round(float(lat_o), 6),
                "lon": round(float(lon_o), 6),
                "elevasi_mdpl": round(elev_o, 1),
                "lereng_deg": round(slope_o, 1),
                "ketebalan_saprolit_m": 0.0,
                "skor_mpi": round(mpi_o, 3),
                "kontrol_struktur": round(float(np.nan_to_num(struct_c[ro, co], nan=0.0)), 3),
                "indeks_gossan": round(float(np.nan_to_num(iron_c[ro, co], nan=0.0)), 3),
                "indeks_argilik": round(float(np.nan_to_num(clay_c[ro, co], nan=0.0)), 3),
                "indeks_silika": round(float(np.nan_to_num(silica_c[ro, co], nan=0.0)), 3),
                "kronologi_lahan": "Terverifikasi GPS Lapangan",
                "litologi_lokal": str(row_o.get("litologi", "Sampel Lapangan")),
                "tipe_endapan": "Observasi Lapangan",
                "potensi_mineral": "Verifikasi Langsung Lapangan",
            })

    df_recon = pd.DataFrame(recon_rows)
    df_trap = pd.DataFrame(trap_rows)
    df_all_targets = pd.concat([pd.DataFrame(obs_rows), df_recon, df_trap], ignore_index=True)
    if df_all_targets.empty:
        return df_recon, df_trap, df_all_targets, gpd.GeoDataFrame()
    gdf_all_targets = gpd.GeoDataFrame(
        df_all_targets,
        geometry=gpd.points_from_xy(df_all_targets["lon"], df_all_targets["lat"]),
        crs="EPSG:4326",
    )
    return df_recon, df_trap, df_all_targets, gdf_all_targets


def gabungkan_outcrop_berdekatan(df_mentah, radius_gabung_m=40.0):
    if df_mentah is None or df_mentah.empty:
        return pd.DataFrame()
    df_sorted = df_mentah.sort_values(
        by=["skor_mpi", "sumber_float", "lat_target", "lon_target"],
        ascending=[False, True, True, True],
    ).reset_index(drop=True)

    hasil_unik = []
    terpakai = [False] * len(df_sorted)

    for i in range(len(df_sorted)):
        if terpakai[i]:
            continue
        base = df_sorted.iloc[i].to_dict()
        lat0, lon0 = float(base["lat_target"]), float(base["lon_target"])

        sumber_list = [str(base["sumber_float"])]
        foto_terbaik = base.get("foto_b64")
        terpakai[i] = True

        for j in range(i + 1, len(df_sorted)):
            if terpakai[j]:
                continue
            cand = df_sorted.iloc[j]
            if str(cand["klaster"]) != str(base["klaster"]):
                continue
            jarak_m = jarak_geodesik_m(lat0, lon0, float(cand["lat_target"]), float(cand["lon_target"]))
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
    _, (dem_c, mpi_c, iron_c, clay_c, silica_c, struct_c, hist_c, lit_c) = _validasi_grid_dan_transform(
        dem_arr, transform, mpi_arr, iron_arr, clay_arr, silica_arr, struct_arr, hist_arr, lit_arr
    )
    rows, cols = dem_c.shape
    hasil_mentah, jalur_lacak = [], []

    for _, row in df_float.iterrows():
        kebulatan_batu = standarisasi_kebulatan(row.get("kebulatan"), row.get("litologi"))
        radius_cari_m = RADIUS_KEBULATAN_M.get(kebulatan_batu, 220.0)
        radius_px = max(3, int(np.ceil(radius_cari_m / max(resolusi_m, 10))))

        lat_asal, lon_asal = float(row["lat"]), float(row["lon"])
        r0, c0 = lonlat_ke_indeks_pusat(transform, lon_asal, lat_asal, rows, cols)
        elev_awal = float(dem_c[r0, c0]) if np.isfinite(dem_c[r0, c0]) else 0.0

        r_curr, c_curr = r0, c0
        lon_curr, lat_curr = indeks_ke_lonlat_pusat(transform, r_curr, c_curr)
        path_lon = [lon_curr]
        path_lat = [lat_curr]
        visited = {(r_curr, c_curr)}

        def _skor_pt(rr, cc):
            if not (np.isfinite(mpi_c[rr, cc]) and np.isfinite(dem_c[rr, cc])):
                return -1.0
            return (
                float(mpi_c[rr, cc]) * 0.45
                + float(np.nan_to_num(struct_c[rr, cc], nan=0.0)) * 0.25
                + float(np.nan_to_num(iron_c[rr, cc], nan=0.0)) * 0.15
                + max(float(np.nan_to_num(clay_c[rr, cc], nan=0.0)), float(np.nan_to_num(silica_c[rr, cc], nan=0.0))) * 0.15
            )

        best_score = _skor_pt(r0, c0)
        best_r, best_c = r0, c0

        for _ in range(max(12, radius_px + 4)):
            kandidat = []
            for dr in (-1, 0, 1):
                for dc in (-1, 0, 1):
                    if dr == 0 and dc == 0:
                        continue
                    nr, nc = r_curr + dr, c_curr + dc
                    if 0 <= nr < rows and 0 <= nc < cols and (nr, nc) not in visited:
                        lon_n, lat_n = indeks_ke_lonlat_pusat(transform, nr, nc)
                        dist_m = jarak_geodesik_m(lat_asal, lon_asal, lat_n, lon_n)
                        if dist_m <= radius_cari_m:
                            sk_n = _skor_pt(nr, nc)
                            if sk_n > 0:
                                kandidat.append((sk_n, -dist_m, -nr, -nc, nr, nc))
            if not kandidat:
                break
            kandidat.sort(reverse=True)
            skor_step, _, _, _, r_next, c_next = kandidat[0]
            if skor_step < best_score - 0.03:
                break
            visited.add((r_next, c_next))
            r_curr, c_curr = r_next, c_next
            lon_n, lat_n = indeks_ke_lonlat_pusat(transform, r_curr, c_curr)
            path_lon.append(lon_n)
            path_lat.append(lat_n)
            if skor_step > best_score + 1e-6:
                best_score, best_r, best_c = skor_step, r_curr, c_curr

        r_min, r_max = max(0, r0 - radius_px), min(rows, r0 + radius_px + 1)
        c_min, c_max = max(0, c0 - radius_px), min(cols, c0 + radius_px + 1)
        best_cand = (best_score, -jarak_geodesik_m(lat_asal, lon_asal, *indeks_ke_lonlat_pusat(transform, best_r, best_c)), -best_r, -best_c, best_r, best_c)
        for rr in range(r_min, r_max):
            for cc in range(c_min, c_max):
                lon_c, lat_c = indeks_ke_lonlat_pusat(transform, rr, cc)
                dist_c = jarak_geodesik_m(lat_asal, lon_asal, lat_c, lon_c)
                if dist_c <= radius_cari_m:
                    sk_c = _skor_pt(rr, cc)
                    if sk_c > 0:
                        cand_key = (sk_c, -dist_c, -rr, -cc, rr, cc)
                        if cand_key > best_cand:
                            best_cand = cand_key

        cand_r, cand_c = best_cand[4], best_cand[5]
        metode_lacak = "Hill-Climbing Terarah"
        alasan_lompatan = "Puncak lokal terbaik tercapai via gradien bertahap"
        if (cand_r, cand_c) != (best_r, best_c) and best_cand[0] > best_score + 0.06:
            delta_skor = round(best_cand[0] - best_score, 3)
            best_r, best_c = cand_r, cand_c
            target_lon_tmp, target_lat_tmp = indeks_ke_lonlat_pusat(transform, best_r, best_c)
            mid_lon = (path_lon[-1] + target_lon_tmp) * 0.5 + (target_lat_tmp - path_lat[-1]) * 0.12
            mid_lat = (path_lat[-1] + target_lat_tmp) * 0.5 - (target_lon_tmp - path_lon[-1]) * 0.12
            path_lon.extend([mid_lon, target_lon_tmp])
            path_lat.extend([mid_lat, target_lat_tmp])
            metode_lacak = "Koreksi Puncak Radius (Tercatat)"
            alasan_lompatan = f"Puncak lokal +{delta_skor} dalam radius {int(radius_cari_m)}m"

        target_lon, target_lat = indeks_ke_lonlat_pusat(transform, best_r, best_c)
        target_elev = float(dem_c[best_r, best_c]) if np.isfinite(dem_c[best_r, best_c]) else elev_awal
        jarak_m = jarak_geodesik_m(lat_asal, lon_asal, target_lat, target_lon)
        satuan_batuan = "Mafik / Intrusif" if int(np.nan_to_num(lit_c[best_r, best_c], nan=2)) == 1 else "Silisik / Vulkanik"

        skor_mpi_pt = float(np.nan_to_num(mpi_c[best_r, best_c], nan=0.0))
        tipe_endapan, mineral_target, status_kronologi, sumber_bukti = prediksi_mineral_target(
            row, skor_mpi_pt,
            float(np.nan_to_num(iron_c[best_r, best_c], nan=0.0)),
            float(np.nan_to_num(clay_c[best_r, best_c], nan=0.0)),
            float(np.nan_to_num(silica_c[best_r, best_c], nan=0.0)),
            float(np.nan_to_num(struct_c[best_r, best_c], nan=0.0)),
            float(np.nan_to_num(hist_c[best_r, best_c], nan=0.0)),
            satuan_batuan,
        )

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
            "naik_elevasi_m": round(target_elev - elev_awal, 1),
            "skor_mpi": round(skor_mpi_pt, 3),
            "kontrol_struktur": round(float(np.nan_to_num(struct_c[best_r, best_c], nan=0.0)), 3),
            "metode_lacak": metode_lacak,
            "alasan_lompatan": alasan_lompatan,
            "kronologi_lahan": status_kronologi,
            "litologi_target": satuan_batuan,
            "tipe_endapan": tipe_endapan,
            "mineral_target": mineral_target,
            "dasar_analisis": sumber_bukti,
            "foto_b64": row.get("foto_b64"),
        })

    df_outcrop = gabungkan_outcrop_berdekatan(pd.DataFrame(hasil_mentah), radius_gabung_m=40.0)
    if df_outcrop.empty:
        return df_outcrop, gpd.GeoDataFrame(), jalur_lacak
    gdf_outcrop = gpd.GeoDataFrame(
        df_outcrop.drop(columns=["foto_b64"], errors="ignore"),
        geometry=gpd.points_from_xy(df_outcrop["lon_target"], df_outcrop["lat_target"]),
        crs="EPSG:4326",
    )
    return df_outcrop, gdf_outcrop, jalur_lacak


def raster_ke_base64_png(arr, mode_layer):
    arr_f = np.asarray(arr, dtype=np.float64)
    nan_mask = ~np.isfinite(arr_f)
    valid_vals = arr_f[~nan_mask]
    fill_val = float(np.median(valid_vals)) if len(valid_vals) > 0 else 0.0
    arr_clean = np.where(nan_mask, fill_val, arr_f)

    cmap_cfg = {
        "Peta Geologi & Satuan Batuan Otomatis (ESDM + Satelit)": ListedColormap(["#2ecc71", "#e67e22", "#e74c3c", "#f1c40f"]),
        "Sejarah Struktur: Hierarki Sesar Utama & Rekahan Urat": matplotlib.colormaps["inferno"],
        "Kronologi Lahan: Batuan Tua Terdislokasi vs Penutup Muda": matplotlib.colormaps["viridis"],
        "Indeks Gossan (Iron Oxide)": matplotlib.colormaps["YlOrRd"],
        "Struktur Tanah & Saprolit Lempung (SoilGrids)": matplotlib.colormaps["YlOrBr"],
        "Perubahan Bentuk Bumi & Dinamika Sesar (SAR + TPI)": matplotlib.colormaps["magma"],
        "Indeks Kuarsa / Silika Termal (TIRS + SWIR)": matplotlib.colormaps["plasma"],
        "Jebakan Aluvial (SPI)": matplotlib.colormaps["Blues"],
    }

    if mode_layer == "Peta Geologi & Satuan Batuan Otomatis (ESDM + Satelit)":
        norm = np.clip((arr_clean - 1.0) / 3.0, 0.0, 1.0)
        cmap = cmap_cfg[mode_layer]
    else:
        vmin = float(np.min(valid_vals)) if len(valid_vals) > 0 else 0.0
        vmax = float(np.max(valid_vals)) if len(valid_vals) > 0 else 1.0
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = cmap_cfg.get(mode_layer, matplotlib.colormaps["turbo"])

    rgba = (cmap(np.clip(norm, 0.0, 1.0)) * 255).astype(np.uint8)
    rgba[..., 3] = np.where(nan_mask, 0, 255)
    img = Image.fromarray(rgba, mode="RGBA")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return f"data:image/png;base64,{base64.b64encode(buf.getvalue()).decode('utf-8')}"
