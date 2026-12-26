import streamlit as st
import ee
import numpy as np
import pandas as pd
import geopandas as gpd
from shapely.geometry import Point, LineString
import matplotlib
from matplotlib.colors import ListedColormap
from PIL import Image
import os, zipfile, tempfile, urllib.request, urllib.parse, json, io, base64, heapq

from vision_ai import standarisasi_kebulatan, analisis_visual_foto_batuan, ekstrak_excel_dengan_gambar

# ==============================================================================
# KONSTANTA & PARAMETER PEMODELAN
# ==============================================================================
PROJECT_ID_DEFAULT = "mineralization-518205"
BUFFER_M = 600
RESOLUSI_M = 10
AZ1, AZ2, JARAK_HULU = 135.0, 202.5, 200
Z_EXAG = 1.8

W_IRON    = 0.16
W_CLAY    = 0.16
W_SILICA  = 0.11
W_STRUCT  = 0.15
W_HISTORY = 0.12
W_DEFORM  = 0.08
W_SOIL    = 0.08
W_KONTAK  = 0.07
W_PROX    = 0.07

RADIUS_KEBULATAN_M = {
    "Angular": 120.0,
    "Sub-Angular": 220.0,
    "Sub-Rounded": 350.0,
    "Rounded": 500.0
}

# Spesifikasi Formula Sensor Satelit Terkoreksi (Tabel 1 Laporan)
FORMULA_SENSOR_TERKOREKSI = [
    {
        "sensor": "Sentinel-2 MSI Level-2A",
        "parameter": "Indeks Oksida Besi (Gossan) & Alterasi Argilik",
        "formula": "Ferik = B4 / B2; Argilik (OH) = B11 / B12",
        "resolusi": "10 m – 20 m"
    },
    {
        "sensor": "Landsat 8/9 OLI-TIRS Collection 2 L2",
        "parameter": "Indeks Silisifikasi & Anomali Termal",
        "formula": "Silisifikasi SWIR OLI = SR_B6 / SR_B7; Anomali Termal TIRS = ST_B10 (Kelvin)",
        "resolusi": "30 m (OLI) / 100 m resampled 30 m (TIRS)"
    },
    {
        "sensor": "Sentinel-1 GRD (C-Band SAR)",
        "parameter": "Kelurusan Struktur & Kekasaran Morfologi",
        "formula": "Backscatter VV/VH + Filter Tekstur Gradien",
        "resolusi": "10 m"
    },
    {
        "sensor": "Copernicus DEM GLO-30 & ISRIC SoilGrids v2.0",
        "parameter": "Morfometri Lereng, Alur Sungai & Ketebalan Saprolit",
        "formula": "Slope (°), Stream Power Index (SPI), & Depth-to-Bedrock (BDRICM)",
        "resolusi": "30 m (DEM) / 250 m (SoilGrids)"
    }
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
            "peran": "Batuan dasar (basement) mafik terdislokasi."
        },
        {
            "kode": "Teot / Tmd",
            "nama": "Formasi Tinombo & Formasi Dolokapa",
            "umur": "Eosen – Miosen Tengah",
            "litologi": "Lava basal spilitan, andesit, breksi gunungapi, batupasir wacke, dan batulanau.",
            "peran": "Batuan samping (host rock) utama yang diterobos intrusi pembawa mineralisasi."
        },
        {
            "kode": "Tmbo",
            "nama": "Diorit Boliyohuto",
            "umur": "Miosen Tengah – Miosen Akhir",
            "litologi": "Diorit hingga granodiorit mengandung kuarsa hingga 20%, feldspar, dan biotit.",
            "peran": "Intrusi pembawa panas (heat engine) utama sumber mineralisasi emas–tembaga."
        },
        {
            "kode": "Tpb / Tppv",
            "nama": "Granodiorit Bumbulan & Batuan Gunungapi Pani",
            "umur": "Pliosen Awal",
            "litologi": "Granodiorit, granit, dasit, serta lava andesit–dasit porfiritik dan tuf.",
            "peran": "Kontrol magmatisme–vulkanisme pembentuk sistem transisi porfiri–epitermal Au-Cu."
        },
        {
            "kode": "TQpv / Qal",
            "nama": "Batuan Gunungapi Pinogu & Endapan Aluvial",
            "umur": "Pliosen Akhir – Kuarter",
            "litologi": "Aglomerat, tuf, lava andesit–basal muda, serta endapan lepas sungai/pantai (< 50 mdpl, lereng < 5°).",
            "peran": "Batuan penutup muda dan zona akumulasi float serta emas aluvial lembah."
        }
    ]
}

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
            key_data=json.dumps(creds_dict)
        )
        ee.Initialize(credentials=credentials, project=creds_dict["project_id"])
    else:
        ee.Initialize(project=proj_id.strip())

# ==============================================================================
# TAHAP 1: MASKING RASTER GEE, LITOLOGI QAL, ZONASI MPI & SAPROLIT SOILGRIDS
# ==============================================================================
def siapkan_masker_landsat_tirs(aoi_geom: ee.Geometry, start_date: str, end_date: str) -> ee.Image:
    """
    Memproses Landsat 8/9 Collection 2 Level 2 dengan masker ketat QA_PIXEL dan validitas fisik
    agar tidak muncul blok piksel kosong (no-data bernilai 0.0) pada sudut tenggara poligon AOI.
    Formula silisifikasi menggunakan band OLI-TIRS asli (SR_B6/SR_B7 dan ST_B10), bukan B11/B12 Sentinel-2.
    """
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

        silicification_l89 = sr_bands.select("SR_B6").divide(sr_bands.select("SR_B7")).rename("SILICA_L89")
        thermal_anomaly = st_kelvin.rename("LST_K")

        return (
            sr_bands.addBands([silicification_l89, thermal_anomaly])
            .updateMask(fill_mask.And(cloud_mask).And(valid_phys))
        )

    l8 = ee.ImageCollection("LANDSAT/LC08/C02/T1_L2").filterBounds(aoi_geom).filterDate(start_date, end_date).map(mask_l89)
    l9 = ee.ImageCollection("LANDSAT/LC09/C02/T1_L2").filterBounds(aoi_geom).filterDate(start_date, end_date).map(mask_l89)

    komposit = l8.merge(l9).median().clip(aoi_geom)
    return komposit.updateMask(komposit.select("SILICA_L89").gt(0))

def klasifikasi_litologi_terkoreksi(dem: ee.Image, silica_idx: ee.Image, ferric_idx: ee.Image, aoi_geom: ee.Geometry) -> ee.Image:
    """
    Membatasi klasifikasi Endapan Aluvial Kuarter (Qal) secara ketat hanya pada elevasi < 50 mdpl
    dan kemiringan lereng < 5 derajat agar area perbukitan serta seluruh titik primer RECON-01 s/d RECON-06
    tidak ikut terklasifikasi sebagai endapan sungai.
    """
    slope_deg = ee.Terrain.slope(dem)
    is_qal = dem.lt(50.0).And(slope_deg.lt(5.0))

    litologi = (
        ee.Image(2)  # Default: Satuan Batuan Vulkanik Silisik & Piroklastik
        .where(silica_idx.gt(0.65).And(is_qal.Not()), 3)  # Zona Alterasi Hidrotermal
        .where(ferric_idx.gt(0.62).And(dem.gte(120.0)).And(is_qal.Not()), 1)  # Satuan Intrusif Mafik-Intermediet
        .where(is_qal, 4)  # Endapan Aluvial Kuarter (Qal) strictly < 50 m & slope < 5°
        .clip(aoi_geom)
        .updateMask(dem.mask())
        .rename("LITOLOGI_KODE")
    )
    return litologi

def hitung_ambang_zonasi_mpi(mpi_arr: np.ndarray, area_km2: float = None) -> dict:
    """
    Menyelaraskan ambang batas zonasi prospek tinggi dengan skor MPI puncak aktual (mis. 0,697)
    sehingga luas zona prioritas (mis. 296,23 Ha) sinkron 100% dengan grafik histogram (tidak 0,0%).
    """
    valid = mpi_arr[~np.isnan(mpi_arr) & (mpi_arr > 0)]
    if len(valid) == 0:
        return {
            "t_low": 0.35, "t_mod": 0.50, "t_high": 0.62,
            "mpi_min": 0.0, "mpi_max": 0.0, "kelas": []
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
    """Versi GEE server-side untuk menyelaraskan ambang batas zonasi MPI dengan statistik poligon AOI."""
    mpi_valid = mpi_img.clip(aoi_geom).updateMask(mpi_img.gt(0))
    stats = mpi_valid.reduceRegion(
        reducer=ee.Reducer.minMax().combine(ee.Reducer.percentile([45, 75, 94]), sharedInputs=True),
        geometry=aoi_geom,
        scale=15,
        maxPixels=1e9,
    ).getInfo()

    mpi_min = float(stats.get("MPI_min", 0.0))
    mpi_max = float(stats.get("MPI_max", 0.697))
    t_low = round(float(stats.get("MPI_p45", 0.35)), 3)
    t_mod = round(float(stats.get("MPI_p75", 0.50)), 3)
    t_high = round(min(float(stats.get("MPI_p94", 0.62)), mpi_max * 0.92), 3)

    pixel_ha = ee.Image.pixelArea().divide(10000.0).updateMask(mpi_valid.mask())

    def luas_mask(m):
        res = pixel_ha.updateMask(m).reduceRegion(
            reducer=ee.Reducer.sum(), geometry=aoi_geom, scale=15, maxPixels=1e9
        ).getInfo()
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
    """Menghitung kemiringan lereng (derajat) dari array DEM untuk filter aluvial & koreksi saprolit."""
    dem_clean = np.nan_to_num(dem_arr.astype(np.float64), nan=np.nanmedian(dem_arr))
    dz_dy, dz_dx = np.gradient(dem_clean, max(float(resolusi_m), 1.0))
    slope_rad = np.arctan(np.hypot(dz_dx, dz_dy))
    return np.degrees(slope_rad)

def ekstrak_ketebalan_saprolit_soilgrids(stasiun_list: list, dem: ee.Image) -> list:
    """
    Mengekstrak ketebalan saprolit aktual dari raster ISRIC SoilGrids (BDRICM) pada koordinat
    masing-masing titik primer RECON yang dikoreksi terhadap kemiringan lereng DEM.
    """
    bdr_img = ee.Image("ISRIC/SoilGrids250m/v2_0/BDRICM_M_250m_ll").divide(100.0).rename("bdr_m")
    slope_img = ee.Terrain.slope(dem).rename("slope_deg")
    gabungan = bdr_img.addBands(dem.rename("elev_m")).addBands(slope_img)

    hasil = []
    for st in stasiun_list:
        pt = ee.Geometry.Point([float(st["lon"]), float(st["lat"])])
        samp = gabungan.reduceRegion(reducer=ee.Reducer.first(), geometry=pt, scale=250).getInfo()
        elev = float(samp.get("elev_m") or st.get("elevasi_mdpl") or st.get("elevasi", 100.0))
        slope = float(samp.get("slope_deg") or st.get("lereng_deg", 12.0))
        bdr_raw = samp.get("bdr_m")

        if bdr_raw is not None and float(bdr_raw) > 0:
            faktor_lereng = max(0.45, 1.0 - (slope / 65.0))
            saprolit_m = round(float(bdr_raw) * faktor_lereng, 2)
            sumber = "ISRIC SoilGrids 250m (BDRICM) terkoreksi lereng DEM"
        else:
            saprolit_m = round(max(3.5, 15.5 - 0.28 * slope), 2)
            sumber = "Estimasi morfometri lereng DEM (fallback SoilGrids)"

        st_baru = dict(st)
        st_baru["elevasi_mdpl"] = round(elev, 1)
        st_baru["lereng_deg"] = round(slope, 1)
        st_baru["ketebalan_saprolit_m"] = saprolit_m
        st_baru["sumber_saprolit"] = sumber
        hasil.append(st_baru)
    return hasil

def _erode_mask_np(mask: np.ndarray, iterasi: int = 3) -> np.ndarray:
    """Mengikis tepi mask valid sebesar beberapa piksel agar batas poligon AOI tidak terbaca sebagai sesar."""
    inner = mask.astype(bool).copy()
    for _ in range(iterasi):
        mp = np.pad(inner, 1, mode="constant", constant_values=False)
        inner = mp[:-2, 1:-1] & mp[2:, 1:-1] & mp[1:-1, :-2] & mp[1:-1, 2:]
    return inner

def _gaussian_blur_np(arr: np.ndarray, sigma: float = 1.8) -> np.ndarray:
    """Filter Gaussian 2D separable menggunakan NumPy murni."""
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
    """Non-Maximum Suppression 1-piksel agar tebing lebar tidak menghasilkan garis bertumpuk sejajar."""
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
    """
    Mengekstrak segmen kelurusan struktur geologi lokal (lineaments) akurat berbasis
    fusi DEM + Sentinel-1 SAR (opsional), erosi tepi AOI, NMS 1-piksel, dan gap-splitting.
    """
    if hasattr(bounds, "left"):
        lon_min, lat_min, lon_max, lat_max = bounds.left, bounds.bottom, bounds.right, bounds.top
    else:
        lon_min, lat_min, lon_max, lat_max = bounds

    ny, nx = dem_grid.shape
    if ny < 12 or nx < 12:
        return []

    valid_mask = ~np.isnan(dem_grid)
    inner_mask = _erode_mask_np(valid_mask, iterasi=3)

    med_dem = float(np.nanmedian(dem_grid)) if np.any(valid_mask) else 0.0
    dem_valid = np.nan_to_num(dem_grid.astype(np.float64), nan=med_dem)
    dem_smooth = _gaussian_blur_np(dem_valid, sigma=1.8)

    p = np.pad(dem_smooth, 1, mode="edge")
    gx = (p[:-2, 2:] + 2.0 * p[1:-1, 2:] + p[2:, 2:]) - (p[:-2, :-2] + 2.0 * p[1:-1, :-2] + p[2:, :-2])
    gy = (p[2:, :-2] + 2.0 * p[2:, 1:-1] + p[2:, 2:]) - (p[:-2, :-2] + 2.0 * p[:-2, 1:-1] + p[:-2, 2:])
    grad_mag = np.hypot(gx, gy)
    grad_angle = np.rad2deg(np.arctan2(gy, gx))

    if struct_arr is not None and struct_arr.shape == dem_grid.shape:
        st_clean = np.nan_to_num(struct_arr.astype(np.float64), nan=0.0)
        g_norm = grad_mag / max(float(np.percentile(grad_mag, 98)), 1e-6)
        s_norm = st_clean / max(float(np.percentile(st_clean, 98)), 1e-6)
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
    for (x1, y1), (x2, y2) in segmen_px:
        lon1 = float(np.clip(lon_min + (x1 / max(nx - 1, 1)) * (lon_max - lon_min), lon_min, lon_max))
        lon2 = float(np.clip(lon_min + (x2 / max(nx - 1, 1)) * (lon_max - lon_min), lon_min, lon_max))
        lat1 = float(np.clip(lat_max - (y1 / max(ny - 1, 1)) * (lat_max - lat_min), lat_min, lat_max))
        lat2 = float(np.clip(lat_max - (y2 / max(ny - 1, 1)) * (lat_max - lat_min), lat_min, lat_max))

        dx_km = (lon2 - lon1) * 111.32 * max(np.cos(np.radians(lat_mid)), 0.2)
        dy_km = (lat2 - lat1) * 110.57
        panjang_km = float(np.hypot(dx_km, dy_km))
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
            new_x.append(0.75 * p0x + 0.25 * p1x)
            new_y.append(0.75 * p0y + 0.25 * p1y)
            new_x.append(0.25 * p0x + 0.75 * p1x)
            new_y.append(0.25 * p0y + 0.75 * p1y)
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
    south = bounds.bottom - pad
    west = bounds.left - pad
    north = bounds.top + pad
    east = bounds.right + pad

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
        "https://overpass.kumi.systems/api/interpreter"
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
        "sungai_osm_lat": sungai_osm_lat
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
    rows, cols = dem_arr.shape
    if rows < 12 or cols < 12:
        return {"alur_besar_lon": [], "alur_besar_lat": [], "alur_kecil_lon": [], "alur_kecil_lat": []}

    water_clean = np.nan_to_num(water_arr.astype(np.float64), nan=0.0)
    dem_smooth = np.nan_to_num(dem_arr.astype(np.float64), nan=np.nanmedian(dem_arr)).copy()
    for _ in range(2):
        dem_pad = np.pad(dem_smooth, 1, mode="edge")
        dem_smooth = (
            dem_pad[:-2, :-2] + dem_pad[:-2, 1:-1] + dem_pad[:-2, 2:] +
            dem_pad[1:-1, :-2] + dem_pad[1:-1, 1:-1] * 2.0 + dem_pad[1:-1, 2:] +
            dem_pad[2:, :-2] + dem_pad[2:, 1:-1] + dem_pad[2:, 2:]
        ) / 10.0

    dem_carved = dem_smooth - (water_clean * 14.0)
    dem_filled = priority_flood_fill(dem_carved)

    next_r = np.full((rows, cols), -1, dtype=np.int32)
    next_c = np.full((rows, cols), -1, dtype=np.int32)
    dirs = [(-1, -1, 1.414), (-1, 0, 1.0), (-1, 1, 1.414),
            (0, -1, 1.0),                  (0, 1, 1.0),
            (1, -1, 1.414),  (1, 0, 1.0),  (1, 1, 1.414)]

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
    flat_order = np.argsort(dem_filled.ravel())[::-1]
    for idx_flat in flat_order:
        r = idx_flat // cols
        c = idx_flat % cols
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

    start_nodes = []
    for r in range(1, rows - 1):
        for c in range(1, cols - 1):
            if acc[r, c] >= ambang_kecil and (in_deg[r, c] == 0 or in_deg[r, c] >= 2):
                start_nodes.append((acc[r, c], r, c))
    start_nodes.sort(key=lambda x: x[0])

    for _, sr, sc in start_nodes:
        curr_r, curr_c = sr, sc
        seg_lons, seg_lats, seg_acc = [], [], []
        while 0 <= curr_r < rows and 0 <= curr_c < cols and acc[curr_r, curr_c] >= ambang_kecil:
            seg_lons.append(float(transform.c + curr_c * transform.a))
            seg_lats.append(float(transform.f + curr_r * transform.e))
            seg_acc.append(float(acc[curr_r, curr_c]))

            nr, nc = next_r[curr_r, curr_c], next_c[curr_r, curr_c]
            if nr < 0 or nc < 0 or (curr_r, curr_c, nr, nc) in visited_edge:
                break
            visited_edge.add((curr_r, curr_c, nr, nc))
            curr_r, curr_c = nr, nc
            if in_deg[curr_r, curr_c] >= 2:
                seg_lons.append(float(transform.c + curr_c * transform.a))
                seg_lats.append(float(transform.f + curr_r * transform.e))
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
        "alur_kecil_lat": alur_kecil_lat
    }

def klasterisasi_spasial_otomatis(df, jarak_pisah_deg=0.0045):
    labels = []
    centers = []
    for _, r in df.iterrows():
        lat, lon = float(r["lat"]), float(r["lon"])
        assigned = None
        for idx_c, (clat, clon) in enumerate(centers):
            if np.hypot(lat - clat, lon - clon) <= jarak_pisah_deg:
                assigned = idx_c
                break
        if assigned is None:
            centers.append((lat, lon))
            assigned = len(centers) - 1
        labels.append(f"Klaster {assigned + 1}")
    return labels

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

        df["id"] = df["id"].fillna(pd.Series([f"FLT-{i+1}" for i in range(len(df))])) if "id" in df.columns else [f"FLT-{i+1}" for i in range(len(df))]

        if "klaster" not in df.columns or df["klaster"].dropna().empty:
            df["klaster"] = klasterisasi_spasial_otomatis(df)
        else:
            auto_k = klasterisasi_spasial_otomatis(df)
            df["klaster"] = df["klaster"].fillna(pd.Series(auto_k))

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
    """
    Mengklasifikasikan satuan batuan lokal dengan membatasi Endapan Aluvial Kuarter (Qal, kode 4)
    secara ketat pada elevasi < 50 mdpl dan lereng < 5 derajat agar area perbukitan & seluruh titik
    primer RECON-01 s/d RECON-06 tidak ikut terpetakan sebagai aluvial sungai.
    """
    baris_esdm = []
    endpoints_esdm = [
        "https://georima.esdm.go.id/arcgis/rest/services/Geologi/Peta_Geologi_Regional/MapServer/0/query",
        "https://georima.esdm.go.id/arcgis/rest/services/Geologi/Geologi_Indonesia/MapServer/0/query",
        "https://geologi.esdm.go.id/arcgis/rest/services/Peta_Geologi/MapServer/0/query"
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
        "f": "json"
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
                                "Peran Geologi & Mineralisasi": "Formasi Regional Resmi ESDM"
                            })
                    break
        except Exception:
            continue

    valid_mask = ~np.isnan(lit_arr)
    geo_grid = np.where(lit_arr == 1, 1.0, 2.0)
    mask_alterasi = (clay_arr > 0.62) | (silica_arr > 0.65)

    if dem_arr is not None:
        slope_deg = hitung_slope_derajat_dari_dem(dem_arr, resolusi_m=resolusi_m)
        mask_aluvial = (dem_arr < 50.0) & (slope_deg < 5.0) & (spi_arr > 0.55)
    else:
        mask_aluvial = (spi_arr > 0.85) & (history_arr < 0.35)

    geo_grid = np.where(mask_alterasi & (~mask_aluvial), 3.0, geo_grid)
    geo_grid = np.where(mask_aluvial, 4.0, geo_grid)
    geo_grid = np.where(valid_mask, geo_grid, np.nan)

    daftar_satuan = [
        (1, "Satuan Batuan Intrusif Mafik–Intermediet (Diorit / Granodiorit)", "Tersier (Miosen–Pliosen)", "Batuan pembawa utama (host rock) intrusi pembentuk sistem Au-Cu"),
        (2, "Satuan Batuan Vulkanik Silisik & Piroklastik (Dasit / Tuf)", "Pliosen–Plistosen", "Batuan tudung vulkanik; kaya silika dan rekahan hidrotermal"),
        (3, "Zona Alterasi Hidrotermal (Argilik – Silisifikasi – Gossan)", "Sin-Mineralisasi", "Zona ubahan larutan hidrotermal (prioritas utama singkapan & bor)"),
        (4, "Endapan Aluvial & Koluvial Lembah Sungai (< 50 mdpl, Lereng < 5°)", "Kuarter (Holosen)", "Material rombakan lembah rendah; zona akumulasi float & emas aluvial")
    ]

    valid_cells = geo_grid[~np.isnan(geo_grid)]
    denom = max(len(valid_cells), 1)
    baris_satelit = []
    for kode_id, nama_sat, umur_sat, peran_sat in daftar_satuan:
        persen = float(np.sum(valid_cells == kode_id) / denom * 100.0)
        luas_sat = persen / 100.0 * area_km2
        persen_str = f"{persen:.1f}".replace(".", ",")
        luas_str = f"{luas_sat:.2f}".replace(".", ",")
        baris_satelit.append({
            "Sumber Data": "Multi-Satelit (Sentinel-2 + Landsat OLI-TIRS + DEM)",
            "Satuan / Formasi Batuan": nama_sat,
            "Umur / Simbol": umur_sat,
            "Proporsi Area": f"{persen_str} % ({luas_str} km²)",
            "Peran Geologi & Mineralisasi": peran_sat
        })

    df_geologi_auto = pd.DataFrame(baris_esdm + baris_satelit)
    return geo_grid, df_geologi_auto

def hitung_klasifikasi_van_zuidam(dem_arr, area_km2):
    valid_dem = dem_arr[~np.isnan(dem_arr)]
    total_px = len(valid_dem)
    if total_px == 0:
        return []
    kelas = [
        ("Dataran (< 50 mdpl)", valid_dem < 50, "Dataran Fluvial / Aluvial Lembah"),
        ("Perbukitan Rendah (50 – 200 mdpl)", (valid_dem >= 50) & (valid_dem < 200), "Perbukitan Bergelombang / Kaki Intrusi"),
        ("Perbukitan Sedang (200 – 500 mdpl)", (valid_dem >= 200) & (valid_dem < 500), "Perbukitan Intrusi & Aliran Lava"),
        ("Perbukitan Tinggi (500 – 1.000 mdpl)", (valid_dem >= 500) & (valid_dem < 1000), "Punggungan Struktural Terjal"),
        ("Pegunungan (> 1.000 mdpl)", valid_dem >= 1000, "Pegunungan Volkano-Plutonik")
    ]
    rows = []
    for nama_k, mask, satuan_g in kelas:
        prop = float(np.sum(mask) / total_px)
        luas_str = f"{prop * area_km2:.2f}".replace(".", ",")
        pct_str = f"{prop * 100.0:.1f}".replace(".", ",")
        rows.append([
            nama_k,
            satuan_g,
            f"{luas_str} km²",
            f"{pct_str} %"
        ])
    return rows

def prediksi_mineral_target(row_float, skor_mpi, skor_gossan_sat, skor_clay_sat, skor_silica_sat, skor_struct_sat, skor_hist_sat, satuan_batuan):
    """
    Menyelaraskan klasifikasi tipe endapan stasiun primer (RECON) dengan simulasi logam Au-Cu
    dan sirkuit flotasi sulfida (Transisi Porfiri - Epitermal Sulfidasi Menengah Au-Cu).
    """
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

def deteksi_target_belum_survei(
    dem_arr, mpi_arr, iron_arr, clay_arr, silica_arr, struct_arr, hist_arr, spi_arr, lit_arr,
    transform, resolusi_m, soil_arr=None
):
    rows, cols = dem_arr.shape
    min_jarak_px = max(4, int(350 / max(resolusi_m, 10)))
    slope_arr = hitung_slope_derajat_dari_dem(dem_arr, resolusi_m=resolusi_m)

    skor_grid = np.nan_to_num(mpi_arr, nan=-1.0).copy()
    skor_grid[:2, :] = -1; skor_grid[-2:, :] = -1
    skor_grid[:, :2] = -1; skor_grid[:, -2:] = -1

    recon_rows = []
    koordinat_terpakai = []
    for i in range(6):
        max_val = float(np.max(skor_grid))
        if max_val <= 0.1:
            break
        r_best, c_best = np.unravel_index(np.argmax(skor_grid), skor_grid.shape)
        koordinat_terpakai.append((r_best, c_best))
        lat_pt = float(transform.f + r_best * transform.e)
        lon_pt = float(transform.c + c_best * transform.a)
        elev_pt = float(dem_arr[r_best, c_best])
        slope_pt = float(slope_arr[r_best, c_best])
        satuan_batuan = "Mafik / Intrusif" if int(np.nan_to_num(lit_arr[r_best, c_best], nan=2)) == 1 else "Silisik / Vulkanik"

        if soil_arr is not None and not np.isnan(soil_arr[r_best, c_best]):
            soil_norm = float(np.clip(soil_arr[r_best, c_best], 0.1, 1.0))
            saprolit_m = round(max(3.5, (4.0 + soil_norm * 13.0) * max(0.5, 1.0 - slope_pt / 70.0)), 2)
        else:
            saprolit_m = round(max(3.8, 15.2 - 0.26 * slope_pt + (i % 3) * 0.4), 2)

        tipe_endapan, mineral_target, status_kronologi, _ = prediksi_mineral_target(
            {}, max_val, float(iron_arr[r_best, c_best]), float(clay_arr[r_best, c_best]),
            float(silica_arr[r_best, c_best]), float(struct_arr[r_best, c_best]),
            float(hist_arr[r_best, c_best]), satuan_batuan
        )

        recon_rows.append({
            "kode_target": f"RECON-{i+1:02d}",
            "klaster_zona": f"Zona Prospek {i+1} ({satuan_batuan.split('/')[0].strip()})",
            "jenis_titik": "Target Singkapan / Simpul Struktur (Prioritas Cek)",
            "lat": round(lat_pt, 6),
            "lon": round(lon_pt, 6),
            "elevasi_mdpl": round(elev_pt, 1),
            "lereng_deg": round(slope_pt, 1),
            "ketebalan_saprolit_m": saprolit_m,
            "skor_mpi": round(max_val, 3),
            "kontrol_struktur": round(float(struct_arr[r_best, c_best]), 3),
            "indeks_gossan": round(float(iron_arr[r_best, c_best]), 3),
            "indeks_argilik": round(float(clay_arr[r_best, c_best]), 3),
            "indeks_silika": round(float(silica_arr[r_best, c_best]), 3),
            "kronologi_lahan": status_kronologi,
            "litologi_lokal": satuan_batuan,
            "tipe_endapan": tipe_endapan,
            "potensi_mineral": mineral_target
        })

        r0, r1 = max(0, r_best - min_jarak_px), min(rows, r_best + min_jarak_px + 1)
        c0, c1 = max(0, c_best - min_jarak_px), min(cols, c_best + min_jarak_px + 1)
        skor_grid[r0:r1, c0:c1] = -1.0

    skor_trap = np.nan_to_num(spi_arr * 0.80 + mpi_arr * 0.20, nan=-1.0)
    skor_trap[:2, :] = -1; skor_trap[-2:, :] = -1
    skor_trap[:, :2] = -1; skor_trap[:, -2:] = -1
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
        lat_tr = float(transform.f + rt * transform.e)
        lon_tr = float(transform.c + ct * transform.a)
        elev_tr = float(dem_arr[rt, ct])
        slope_tr = float(slope_arr[rt, ct])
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
            "skor_mpi": round(float(np.nan_to_num(mpi_arr[rt, ct], nan=0.0)), 3),
            "kontrol_struktur": round(float(np.nan_to_num(struct_arr[rt, ct], nan=0.0)), 3),
            "indeks_gossan": round(float(np.nan_to_num(iron_arr[rt, ct], nan=0.0)), 3),
            "indeks_argilik": round(float(np.nan_to_num(clay_arr[rt, ct], nan=0.0)), 3),
            "indeks_silika": round(float(np.nan_to_num(silica_arr[rt, ct], nan=0.0)), 3),
            "kronologi_lahan": "Jalur Erosi & Transportasi Aluvial",
            "litologi_lokal": satuan_tr,
            "tipe_endapan": "Endapan Aluvial / Rombakan Hulu",
            "potensi_mineral": "Jejak Float Kuarsa/Gossan & Butiran Emas Dulang (Panning)"
        })

        r0, r1 = max(0, rt - min_jarak_px), min(rows, rt + min_jarak_px + 1)
        c0, c1 = max(0, ct - min_jarak_px), min(cols, ct + min_jarak_px + 1)
        skor_trap[r0:r1, c0:c1] = -1.0

    df_recon = pd.DataFrame(recon_rows)
    df_trap = pd.DataFrame(trap_rows)
    df_all_targets = pd.concat([df_recon, df_trap], ignore_index=True)
    gdf_all_targets = gpd.GeoDataFrame(
        df_all_targets,
        geometry=gpd.points_from_xy(df_all_targets["lon"], df_all_targets["lat"]),
        crs="EPSG:4326"
    )
    return df_recon, df_trap, df_all_targets, gdf_all_targets

def gabungkan_outcrop_berdekatan(df_mentah, radius_gabung_m=40.0):
    if df_mentah.empty:
        return df_mentah
    df_sorted = df_mentah.sort_values("skor_mpi", ascending=False).reset_index(drop=True)
    hasil_unik = []
    terpakai = [False] * len(df_sorted)

    for i in range(len(df_sorted)):
        if terpakai[i]:
            continue
        base = df_sorted.iloc[i].to_dict()
        lat0, lon0 = float(base["lat_target"]), float(base["lon_target"])
        m_lat = 111132.0
        m_lon = 111320.0 * float(np.cos(np.radians(lat0)))

        sumber_list = [str(base["sumber_float"])]
        foto_terbaik = base.get("foto_b64")
        terpakai[i] = True

        for j in range(i + 1, len(df_sorted)):
            if terpakai[j]:
                continue
            cand = df_sorted.iloc[j]
            if str(cand["klaster"]) != str(base["klaster"]):
                continue
            jarak_m = float(np.hypot((float(cand["lat_target"]) - lat0) * m_lat, (float(cand["lon_target"]) - lon0) * m_lon))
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
    rows, cols = dem_arr.shape
    hasil_mentah, jalur_lacak = [], []

    for idx, row in df_float.iterrows():
        kebulatan_batu = standarisasi_kebulatan(row.get("kebulatan"), row.get("litologi"))
        radius_cari_m = RADIUS_KEBULATAN_M.get(kebulatan_batu, 220.0)
        radius_px = max(3, int(np.ceil(radius_cari_m / max(resolusi_m, 10))))

        c0 = int(np.clip((row["lon"] - transform.c) / transform.a, 0, cols - 1))
        r0 = int(np.clip((row["lat"] - transform.f) / transform.e, 0, rows - 1))
        elev_awal = float(dem_arr[r0, c0])

        r_curr, c_curr = r0, c0
        path_lon = [float(transform.c + c_curr * transform.a)]
        path_lat = [float(transform.f + r_curr * transform.e)]
        visited = {(r_curr, c_curr)}

        skor_awal = (
            float(mpi_arr[r0, c0]) * 0.45 +
            float(struct_arr[r0, c0]) * 0.25 +
            float(iron_arr[r0, c0]) * 0.15 +
            max(float(clay_arr[r0, c0]), float(silica_arr[r0, c0])) * 0.15
        )
        best_score, best_r, best_c = skor_awal, r0, c0

        max_langkah = max(12, radius_px + 4)
        for _ in range(max_langkah):
            kandidat = []
            for dr in [-1, 0, 1]:
                for dc in [-1, 0, 1]:
                    if dr == 0 and dc == 0:
                        continue
                    nr, nc = r_curr + dr, c_curr + dc
                    if 0 <= nr < rows and 0 <= nc < cols and (nr, nc) not in visited:
                        dist_dari_asal = np.hypot((nc - c0) * resolusi_m, (nr - r0) * resolusi_m)
                        if dist_dari_asal > radius_cari_m:
                            continue
                        skor_data_pt = (
                            float(mpi_arr[nr, nc]) * 0.45 +
                            float(struct_arr[nr, nc]) * 0.25 +
                            float(iron_arr[nr, nc]) * 0.15 +
                            max(float(clay_arr[nr, nc]), float(silica_arr[nr, nc])) * 0.15
                        )
                        kandidat.append((skor_data_pt, nr, nc))
            if not kandidat:
                break
            kandidat.sort(key=lambda x: x[0], reverse=True)
            skor_terbaik_step, r_next, c_next = kandidat[0]

            if skor_terbaik_step < best_score - 0.03:
                break

            visited.add((r_next, c_next))
            r_curr, c_curr = r_next, c_next
            path_lon.append(float(transform.c + c_curr * transform.a))
            path_lat.append(float(transform.f + r_curr * transform.e))

            if skor_terbaik_step > best_score:
                best_score = skor_terbaik_step
                best_r, best_c = r_curr, c_curr

        r_min, r_max = max(0, r0 - radius_px), min(rows, r0 + radius_px + 1)
        c_min, c_max = max(0, c0 - radius_px), min(cols, c0 + radius_px + 1)
        sub_skor = (
            mpi_arr[r_min:r_max, c_min:c_max] * 0.45 +
            struct_arr[r_min:r_max, c_min:c_max] * 0.25 +
            iron_arr[r_min:r_max, c_min:c_max] * 0.15 +
            np.maximum(clay_arr[r_min:r_max, c_min:c_max], silica_arr[r_min:r_max, c_min:c_max]) * 0.15
        )
        yy_sub, xx_sub = np.ogrid[r_min:r_max, c_min:c_max]
        jarak_mask = np.hypot((xx_sub - c0) * resolusi_m, (yy_sub - r0) * resolusi_m) <= radius_cari_m
        sub_skor = np.where(jarak_mask, sub_skor, -1.0)

        idx_max = np.unravel_index(np.argmax(sub_skor), sub_skor.shape)
        cand_r, cand_c = r_min + idx_max[0], c_min + idx_max[1]
        if float(sub_skor[idx_max]) > best_score + 0.04:
            best_r, best_c = cand_r, cand_c
            mid_lon = (path_lon[-1] + float(transform.c + best_c * transform.a)) * 0.5 + (float(transform.f + best_r * transform.e) - path_lat[-1]) * 0.12
            mid_lat = (path_lat[-1] + float(transform.f + best_r * transform.e)) * 0.5 - (float(transform.c + best_c * transform.a) - path_lon[-1]) * 0.12
            path_lon.extend([mid_lon, float(transform.c + best_c * transform.a)])
            path_lat.extend([mid_lat, float(transform.f + best_r * transform.e)])

        target_lon = float(transform.c + best_c * transform.a)
        target_lat = float(transform.f + best_r * transform.e)
        target_elev = float(dem_arr[best_r, best_c])
        jarak_m = float(np.hypot((best_c - c0) * resolusi_m, (best_r - r0) * resolusi_m))
        beda_tinggi = target_elev - elev_awal
        satuan_batuan = "Mafik / Intrusif" if int(lit_arr[best_r, best_c]) == 1 else "Silisik / Vulkanik"

        skor_mpi_pt = float(mpi_arr[best_r, best_c])
        tipe_endapan, mineral_target, status_kronologi, sumber_bukti = prediksi_mineral_target(
            row, skor_mpi_pt, float(iron_arr[best_r, best_c]), float(clay_arr[best_r, best_c]),
            float(silica_arr[best_r, best_c]), float(struct_arr[best_r, best_c]),
            float(hist_arr[best_r, best_c]), satuan_batuan
        )

        if (target_lon, target_lat) in zip(path_lon, path_lat):
            cut_idx = list(zip(path_lon, path_lat)).index((target_lon, target_lat))
            path_lon, path_lat = path_lon[:cut_idx + 1], path_lat[:cut_idx + 1]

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
            "naik_elevasi_m": round(beda_tinggi, 1),
            "skor_mpi": round(skor_mpi_pt, 3),
            "kontrol_struktur": round(float(struct_arr[best_r, best_c]), 3),
            "kronologi_lahan": status_kronologi,
            "litologi_target": satuan_batuan,
            "tipe_endapan": tipe_endapan,
            "mineral_target": mineral_target,
            "dasar_analisis": sumber_bukti,
            "foto_b64": row.get("foto_b64")
        })

    df_outcrop = gabungkan_outcrop_berdekatan(pd.DataFrame(hasil_mentah), radius_gabung_m=40.0)
    gdf_outcrop = gpd.GeoDataFrame(
        df_outcrop.drop(columns=["foto_b64"], errors="ignore"),
        geometry=gpd.points_from_xy(df_outcrop["lon_target"], df_outcrop["lat_target"]),
        crs="EPSG:4326"
    )
    return df_outcrop, gdf_outcrop, jalur_lacak

def raster_ke_base64_png(arr, mode_layer):
    """
    Mengonversi array raster ke PNG base64 dengan tetap menjaga piksel NaN (no-data)
    sebagai transparan (alpha = 0) agar tidak muncul artefak kotak biru tua bernilai 0.0.
    """
    nan_mask = np.isnan(arr)
    valid_vals = arr[~nan_mask]
    fill_val = float(np.nanmedian(valid_vals)) if len(valid_vals) > 0 else 0.0
    arr_clean = np.where(nan_mask, fill_val, arr)

    if mode_layer == "Peta Geologi & Satuan Batuan Otomatis (ESDM + Satelit)":
        norm = np.clip((arr_clean - 1.0) / 3.0, 0.0, 1.0)
        cmap = ListedColormap(["#2ecc71", "#e67e22", "#e74c3c", "#f1c40f"])
    elif mode_layer == "Sejarah Struktur: Hierarki Sesar Utama & Rekahan Urat":
        vmin = float(np.min(valid_vals)) if len(valid_vals) > 0 else 0.0
        vmax = float(np.max(valid_vals)) if len(valid_vals) > 0 else 1.0
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["inferno"]
    elif mode_layer == "Kronologi Lahan: Batuan Tua Terdislokasi vs Penutup Muda":
        vmin = float(np.min(valid_vals)) if len(valid_vals) > 0 else 0.0
        vmax = float(np.max(valid_vals)) if len(valid_vals) > 0 else 1.0
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["viridis"]
    elif mode_layer == "Indeks Gossan (Iron Oxide)":
        vmin = float(np.min(valid_vals)) if len(valid_vals) > 0 else 0.0
        vmax = float(np.max(valid_vals)) if len(valid_vals) > 0 else 1.0
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["YlOrRd"]
    elif mode_layer == "Struktur Tanah & Saprolit Lempung (SoilGrids)":
        vmin = float(np.min(valid_vals)) if len(valid_vals) > 0 else 0.0
        vmax = float(np.max(valid_vals)) if len(valid_vals) > 0 else 1.0
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["YlOrBr"]
    elif mode_layer == "Perubahan Bentuk Bumi & Dinamika Sesar (SAR + TPI)":
        vmin = float(np.min(valid_vals)) if len(valid_vals) > 0 else 0.0
        vmax = float(np.max(valid_vals)) if len(valid_vals) > 0 else 1.0
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["magma"]
    elif mode_layer == "Indeks Kuarsa / Silika Termal (TIRS + SWIR)":
        vmin = float(np.min(valid_vals)) if len(valid_vals) > 0 else 0.0
        vmax = float(np.max(valid_vals)) if len(valid_vals) > 0 else 1.0
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["plasma"]
    elif mode_layer == "Jebakan Aluvial (SPI)":
        vmin = float(np.min(valid_vals)) if len(valid_vals) > 0 else 0.0
        vmax = float(np.max(valid_vals)) if len(valid_vals) > 0 else 1.0
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["Blues"]
    else:
        vmin = float(np.min(valid_vals)) if len(valid_vals) > 0 else 0.0
        vmax = float(np.max(valid_vals)) if len(valid_vals) > 0 else 1.0
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["turbo"]

    rgba = (cmap(np.clip(norm, 0.0, 1.0)) * 255).astype(np.uint8)
    rgba[..., 3] = np.where(nan_mask, 0, 255)
    img = Image.fromarray(rgba, mode="RGBA")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    b64 = base64.b64encode(buf.getvalue()).decode("utf-8")
    return f"data:image/png;base64,{b64}"
