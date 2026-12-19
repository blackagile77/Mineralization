import streamlit as st
import ee
import geemap
import numpy as np
import pandas as pd
import geopandas as gpd
from shapely.geometry import Point, LineString
import rasterio
import plotly.graph_objects as go
import matplotlib
from matplotlib.colors import ListedColormap
from PIL import Image
import openpyxl
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
import os, zipfile, tempfile, urllib.request, urllib.parse, json, io, base64, heapq
from datetime import datetime

st.set_page_config(page_title="3D Prospeksi Emas, Sejarah Struktur & Geologi Satelit", layout="wide")
st.title("⛏️ Pemodelan Prospeksi Emas 2D/3D, Sejarah Struktur Bumi & Geologi Satelit")
st.caption("Integrasi Multi-Sensor: Resolusi Tinggi 10–15 m, Hidrologi Priority-Flood & Spektral, Kebulatan Float, Geologi Otomatis & Laporan Word (.docx)")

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

def standarisasi_kebulatan(val_kebulatan, teks_litologi=""):
    gabung = f"{str(val_kebulatan or '')} {str(teks_litologi or '')}".lower()
    if "sub-angular" in gabung or "subangular" in gabung or "agak menyudut" in gabung:
        return "Sub-Angular"
    if "sub-rounded" in gabung or "subrounded" in gabung or "agak membulat" in gabung:
        return "Sub-Rounded"
    if "rounded" in gabung or "membulat" in gabung or "bulat" in gabung:
        return "Rounded"
    if "angular" in gabung or "menyudut" in gabung or "tajam" in gabung or "<100" in gabung or "breccia" in gabung:
        return "Angular"
    return "Sub-Angular"

with st.sidebar:
    st.header("📂 Data Proyek & Survei")
    nama_proyek = st.text_input("Nama Blok / Proyek", value="Blok Dulupi (Acuan Awal)")
    uploaded_zip = st.file_uploader("1. Upload Tapak_Proyek.zip (.shp)", type=["zip"])

    mode_float = st.radio(
        "2. Status Survei / Data Float:",
        ["Acuan Dulupi", "Upload File Float (.xlsx / .csv / .geojson)", "Belum Survei (Cari Target Otomatis dari Satelit)"]
    )
    uploaded_float = None
    if mode_float == "Upload File Float (.xlsx / .csv / .geojson)":
        uploaded_float = st.file_uploader(
            "Upload Titik Float (Kolom: id, lat, lon, litologi, kebulatan)",
            type=["xlsx", "xls", "csv", "geojson", "json"]
        )

    st.divider()
    uploaded_sungai = st.file_uploader(
        "Opsional: Upload Sungai (.zip .shp / .geojson) dari DEMNAS / BIG",
        type=["zip", "geojson", "json"]
    )

    st.divider()
    layer_pilihan = st.selectbox(
        "Layer Peta 2D & 3D",
        [
            "Mineral Prospectivity Index (MPI Terpadu)",
            "Peta Geologi & Satuan Batuan Otomatis (ESDM + Satelit)",
            "Sejarah Struktur: Hierarki Sesar Utama & Rekahan Urat",
            "Kronologi Lahan: Batuan Tua Terdislokasi vs Penutup Muda",
            "Struktur Tanah & Saprolit Lempung (SoilGrids)",
            "Perubahan Bentuk Bumi & Dinamika Sesar (SAR + TPI)",
            "Indeks Kuarsa / Silika Termal (TIRS + SWIR)",
            "Indeks Gossan (Iron Oxide)",
            "Jebakan Aluvial (SPI)"
        ]
    )
    opasitas_2d = st.slider("Opasitas Overlay Peta 2D", 0.0, 1.0, 0.55, 0.05)

    st.subheader("🗺️ Overlay Jaringan Sungai & Jalan")
    tampilkan_sungai = st.checkbox("🌊 Tampilkan Sungai Utama & Anak Sungai (Lembah + Optik)", value=True)
    tampilkan_jalan = st.checkbox("🛣️ Tampilkan Jalan Utama, Jalan Lokal & Setapak", value=True)

    jalankan = st.button("🚀 Jalankan Analisis Presisi 10–15 m", type="primary", use_container_width=True)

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

def haluskan_poliline_koordinat(lons, lats, iterasi=2):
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
                            sm_lons, sm_lats = haluskan_poliline_koordinat(raw_lons, raw_lats, iterasi=1)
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
    dem_pad = np.pad(dem_arr.astype(np.float64), 1, mode="edge")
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

        sm_lons, sm_lats = haluskan_poliline_koordinat(seg_lons, seg_lats, iterasi=2)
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

def analisis_visual_foto_batuan(pil_img):
    img_rgb = pil_img.convert("RGB").resize((160, 160))
    arr = np.asarray(img_rgb, dtype=np.float32) / 255.0
    h, w, _ = arr.shape
    core = arr[int(h*0.2):int(h*0.8), int(w*0.2):int(w*0.8), :]
    R, G, B = core[:, :, 0], core[:, :, 1], core[:, :, 2]
    brightness = (R + G + B) / 3.0
    max_c = np.maximum(np.maximum(R, G), B)
    min_c = np.minimum(np.minimum(R, G), B)
    sat = np.where(max_c > 0, (max_c - min_c) / np.maximum(max_c, 1e-5), 0)

    return {
        "vis_gossan": float(np.mean((R > G * 1.15) & (G > B * 1.05) & (sat > 0.18))),
        "vis_quartz": float(np.mean((brightness > 0.62) & (sat < 0.22))),
        "vis_sulfide": float(np.mean((R > 0.50) & (G > 0.42) & (B < G * 0.72) & (sat > 0.25))),
        "vis_cu_chl": float(np.mean((G > R * 1.08) & (G > B * 1.05) & (sat > 0.15)))
    }

def ekstrak_excel_dengan_gambar(file_bytes):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active
    rows_val = list(ws.iter_rows(values_only=True))
    if not rows_val:
        return pd.DataFrame()

    raw_headers = [str(h).strip().lower() if h is not None else f"col_{i}" for i, h in enumerate(rows_val[0])]
    data_rows, excel_row_numbers = [], []
    for r_idx, r_vals in enumerate(rows_val[1:], start=2):
        if any(v is not None for v in r_vals):
            data_rows.append(dict(zip(raw_headers, r_vals)))
            excel_row_numbers.append(r_idx)

    df = pd.DataFrame(data_rows)
    gambar_per_baris = {}
    for img in getattr(ws, "_images", []):
        try:
            row_anchor = img.anchor._from.row + 1
            pil_img = Image.open(io.BytesIO(img._data()))
            gambar_per_baris[row_anchor] = pil_img
        except Exception:
            continue

    foto_b64_list, vis_metrics_list = [], []
    for r_num in excel_row_numbers:
        if r_num in gambar_per_baris:
            pil_im = gambar_per_baris[r_num]
            vis_res = analisis_visual_foto_batuan(pil_im)
            thumb = pil_im.convert("RGB")
            thumb.thumbnail((180, 180))
            buf = io.BytesIO()
            thumb.save(buf, format="JPEG", quality=80)
            b64_str = "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode("utf-8")
            foto_b64_list.append(b64_str)
            vis_metrics_list.append(vis_res)
        else:
            foto_b64_list.append(None)
            vis_metrics_list.append({"vis_gossan": 0.0, "vis_quartz": 0.0, "vis_sulfide": 0.0, "vis_cu_chl": 0.0})

    df["foto_b64"] = foto_b64_list
    df = pd.concat([df.reset_index(drop=True), pd.DataFrame(vis_metrics_list).reset_index(drop=True)], axis=1)
    return df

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

    if mode == "Upload File Float (.xlsx / .csv / .geojson)" and file_up is not None:
        fname = file_up.name.lower()
        if fname.endswith((".xlsx", ".xls")):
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

        df = df.dropna(subset=["lat", "lon"]).reset_index(drop=True)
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

def ambil_geologi_otomatis_esdm_dan_satelit(bounds, area_km2, lit_arr, clay_arr, silica_arr, spi_arr, history_arr):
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

    geo_grid = np.where(lit_arr == 1, 1, 2)
    mask_alterasi = (clay_arr > 0.62) | (silica_arr > 0.65)
    mask_aluvial = (spi_arr > 0.72) & (history_arr < 0.45)
    geo_grid = np.where(mask_alterasi, 3, geo_grid)
    geo_grid = np.where(mask_aluvial, 4, geo_grid)

    daftar_satuan = [
        (1, "Satuan Batuan Intrusif Mafik–Intermediet (Diorit / Granodiorit)", "Tersier (Miosen–Pliosen)", "Batuan pembawa utama (host rock) intrusi pembentuk urat emas–tembaga"),
        (2, "Satuan Batuan Vulkanik Silisik & Piroklastik (Dasit / Tuf)", "Pliosen–Plistosen", "Batuan tudung vulkanik; kaya silika dan rekahan epitermal"),
        (3, "Zona Alterasi Hidrotermal (Argilik – Silisifikasi – Gossan)", "Sin-Mineralisasi", "Zona ubahan larutan hidrotermal (prioritas utama singkapan & bor)"),
        (4, "Endapan Aluvial & Koluvial Lembah Sungai", "Kuarter (Holosen)", "Material rombakan erosi hulu; zona akumulasi float & emas aluvial")
    ]

    baris_satelit = []
    for kode_id, nama_sat, umur_sat, peran_sat in daftar_satuan:
        persen = float(np.mean(geo_grid == kode_id) * 100.0)
        luas_sat = persen / 100.0 * area_km2
        baris_satelit.append({
            "Sumber Data": "Multi-Satelit (Sentinel-2 + Landsat + DEM)",
            "Satuan / Formasi Batuan": nama_sat,
            "Umur / Simbol": umur_sat,
            "Proporsi Area": f"{persen:.1f} % ({luas_sat:.2f} km²)",
            "Peran Geologi & Mineralisasi": peran_sat
        })

    df_geologi_auto = pd.DataFrame(baris_esdm + baris_satelit)
    return geo_grid, df_geologi_auto

def prediksi_mineral_target(row_float, skor_mpi, skor_gossan_sat, skor_clay_sat, skor_silica_sat, skor_struct_sat, skor_hist_sat, satuan_batuan):
    teks_lit = str(row_float.get("litologi", "")).lower()
    vg = float(row_float.get("vis_gossan", 0.0))
    vq = float(row_float.get("vis_quartz", 0.0))
    vs = float(row_float.get("vis_sulfide", 0.0))
    vc = float(row_float.get("vis_cu_chl", 0.0))
    ada_foto = row_float.get("foto_b64") is not None

    if (vc > 0.18) or ("malakit" in teks_lit) or ("kalkopirit" in teks_lit) or ("tembaga" in teks_lit):
        tipe_endapan = "Porfiri / Skarn (Cu-Au)"
        mineral_target = "Emas (Au) - Tembaga (Kalkopirit, Malakit, Pirit)"
    elif (vg > 0.25) or ("gossan" in teks_lit) or ("hematit" in teks_lit) or ("limonit" in teks_lit):
        if skor_clay_sat > 0.55 or "argilik" in teks_lit or "vuggy" in teks_lit:
            tipe_endapan = "Epitermal Sulfidasi Tinggi / Gossan Cap (Au-Ag-Cu)"
            mineral_target = "Emas Primer (Au) dalam Zona Oksida Besi (Hematit-Goetit) & Kuarsa Vuggy"
        else:
            tipe_endapan = "Zona Oksidasi Sulfida / Iron Cap (Au)"
            mineral_target = "Emas Bebas (Free Gold) Terasosiasi Gossan Hematit-Limonit"
    elif (vq > 0.28) or (vs > 0.12) or (skor_silica_sat > 0.65) or ("quartz" in teks_lit) or ("kuarsa" in teks_lit) or ("silika" in teks_lit):
        tipe_endapan = "Epitermal Sulfidasi Rendah / Urat Silika (Au-Ag)"
        mineral_target = "Emas (Au) - Perak (Elektrum) dalam Urat Kuarsa & Pirit"
    else:
        if skor_struct_sat > 0.62 and skor_hist_sat > 0.58:
            tipe_endapan = "Simpul Sesar Tua-Muda / Dilational Jog (Au)"
            mineral_target = "Emas Primer (Au) pada Perpotongan Sesar Utama & Rekahan Sekunder"
        elif "Mafik" in satuan_batuan:
            tipe_endapan = "Mineralisasi Terkontrol Intrusi / Struktur (Au-Cu)"
            mineral_target = "Emas (Au) - Sulfida (Pirit/Kalkopirit) pada Rekahan Batuan Intrusif"
        else:
            tipe_endapan = "Urat Kuarsa Hidrotermal (Au)"
            mineral_target = "Emas (Au) dalam Urat Silika/Kuarsa Batuan Vulkanik"

    status_kronologi = "Batuan Dasar Tua Terdislokasi (Terbuka)" if skor_hist_sat >= 0.52 else "Zona Transisi / Batuan Penutup Muda"
    sumber_bukti = "Foto + Multi-Satelit + Struktur" if ada_foto else ("Litologi + Multi-Satelit + Struktur" if teks_lit else "Satelit Geologi + Sejarah Struktur")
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

def deteksi_target_belum_survei(dem_arr, mpi_arr, iron_arr, clay_arr, silica_arr, struct_arr, hist_arr, spi_arr, lit_arr, transform, resolusi_m):
    rows, cols = dem_arr.shape
    min_jarak_px = max(4, int(350 / max(resolusi_m, 10)))

    skor_grid = mpi_arr.copy()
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
        satuan_batuan = "Mafik / Intrusif" if int(lit_arr[r_best, c_best]) == 1 else "Silisik / Vulkanik"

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
            "skor_mpi": round(max_val, 3),
            "kontrol_struktur": round(float(struct_arr[r_best, c_best]), 3),
            "kronologi_lahan": status_kronologi,
            "litologi_lokal": satuan_batuan,
            "tipe_endapan": tipe_endapan,
            "potensi_mineral": mineral_target
        })

        r0, r1 = max(0, r_best - min_jarak_px), min(rows, r_best + min_jarak_px + 1)
        c0, c1 = max(0, c_best - min_jarak_px), min(cols, c_best + min_jarak_px + 1)
        skor_grid[r0:r1, c0:c1] = -1.0

    skor_trap = (spi_arr * 0.80 + mpi_arr * 0.20)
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
        satuan_tr = "Mafik / Intrusif" if int(lit_arr[rt, ct]) == 1 else "Silisik / Vulkanik"

        trap_rows.append({
            "kode_target": f"TRAP-{j+1:02d}",
            "klaster_zona": f"Jebakan Sungai {j+1}",
            "jenis_titik": "Titik Sungai / Jebakan Float & Pendulangan",
            "lat": round(lat_tr, 6),
            "lon": round(lon_tr, 6),
            "elevasi_mdpl": round(elev_tr, 1),
            "skor_mpi": round(float(mpi_arr[rt, ct]), 3),
            "kontrol_struktur": round(float(struct_arr[rt, ct]), 3),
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
            path_lon.append(float(transform.c + best_c * transform.a))
            path_lat.append(float(transform.f + best_r * transform.e))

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

        jalur_lacak.append({"id": row["id"], "lons": path_lon, "lats": path_lat})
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
    arr_clean = np.nan_to_num(arr, nan=0.0)
    if mode_layer == "Peta Geologi & Satuan Batuan Otomatis (ESDM + Satelit)":
        norm = np.clip((arr_clean - 1.0) / 3.0, 0.0, 1.0)
        cmap = ListedColormap(["#2ecc71", "#e67e22", "#e74c3c", "#f1c40f"])
    elif mode_layer == "Sejarah Struktur: Hierarki Sesar Utama & Rekahan Urat":
        vmin, vmax = float(np.min(arr_clean)), float(np.max(arr_clean))
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["inferno"]
    elif mode_layer == "Kronologi Lahan: Batuan Tua Terdislokasi vs Penutup Muda":
        vmin, vmax = float(np.min(arr_clean)), float(np.max(arr_clean))
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["viridis"]
    elif mode_layer == "Indeks Gossan (Iron Oxide)":
        vmin, vmax = float(np.min(arr_clean)), float(np.max(arr_clean))
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["YlOrRd"]
    elif mode_layer == "Struktur Tanah & Saprolit Lempung (SoilGrids)":
        vmin, vmax = float(np.min(arr_clean)), float(np.max(arr_clean))
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["YlOrBr"]
    elif mode_layer == "Perubahan Bentuk Bumi & Dinamika Sesar (SAR + TPI)":
        vmin, vmax = float(np.min(arr_clean)), float(np.max(arr_clean))
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["magma"]
    elif mode_layer == "Indeks Kuarsa / Silika Termal (TIRS + SWIR)":
        vmin, vmax = float(np.min(arr_clean)), float(np.max(arr_clean))
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["plasma"]
    elif mode_layer == "Jebakan Aluvial (SPI)":
        vmin, vmax = float(np.min(arr_clean)), float(np.max(arr_clean))
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["Blues"]
    else:
        vmin, vmax = float(np.min(arr_clean)), float(np.max(arr_clean))
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["turbo"]

    rgba = (cmap(norm) * 255).astype(np.uint8)
    img = Image.fromarray(rgba, mode="RGBA")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    b64 = base64.b64encode(buf.getvalue()).decode("utf-8")
    return f"data:image/png;base64,{b64}"

def buat_laporan_word_dan_sintesis(
    nama_proyek, area_km2, auto_scale, dem_arr, mpi_arr, lit_arr, iron_arr, clay_arr,
    silica_arr, struct_arr, history_arr, soil_arr, spi_arr,
    df_geologi_auto, df_float, df_outcrop, df_recon, df_trap
):
    """Menyusun sintesis geologi lengkap serta menghasilkan file dokumen Microsoft Word (.docx)."""
    elev_min = float(np.nanmin(dem_arr))
    elev_max = float(np.nanmax(dem_arr))
    elev_mean = float(np.nanmean(dem_arr))
    relief = elev_max - elev_min

    mpi_mean = float(np.nanmean(mpi_arr))
    mpi_p90 = float(np.nanpercentile(mpi_arr, 90))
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
        status_blok = "SANGAT PROSPEKTIF (TIER-1 — PRIORITAS DETAIL & TRENCHING)"
        warna_status = "success"
    elif mpi_p90 >= 0.58 or persen_prioritas >= 5.0:
        status_blok = "PROSPEKTIF MENENGAH (TIER-2 — PERLU VERIFIKASI SINGKAPAN & SAMPLING)"
        warna_status = "warning"
    else:
        status_blok = "EKSPLORASI AWAL / REKONESANS (TIER-3 — PEMETAAN DETAIL & STREAM SEDIMENT)"
        warna_status = "info"

    formasi_esdm = []
    if df_geologi_auto is not None and not df_geologi_auto.empty:
        sub_esdm = df_geologi_auto[df_geologi_auto["Sumber Data"].str.contains("ESDM", na=False)]
        formasi_esdm = sub_esdm["Satuan / Formasi Batuan"].unique().tolist()
    teks_esdm = ", ".join(formasi_esdm) if formasi_esdm else "Klasifikasi Spektral Multi-Satelit (Sentinel-2 + Landsat + DEM)"

    skor_alterasi = {
        "Oksida Besi / Gossan Cap (Hematit–Limonit)": persen_gossan,
        "Alterasi Argilik (Lempung Hidrotermal)": persen_argilik,
        "Silisifikasi / Urat Kuarsa Termal": persen_silika
    }
    alterasi_utama = max(skor_alterasi, key=skor_alterasi.get)

    # Ringkasan Markdown untuk tampilan layar Streamlit
    md_lines = [
        f"### 1. Ringkasan Eksekutif & Karakteristik Tapak",
        f"Berdasarkan integrasi analisis multi-sensor resolusi **{auto_scale} m** pada area seluas **{area_km2:.2f} km²** "
        f"(elevasi **{elev_min:.1f} – {elev_max:.1f} mdpl**, rata-rata **{elev_mean:.1f} mdpl**, relief **{relief:.1f} m**), "
        f"blok ini memiliki skor *Mineral Prospectivity Index* (MPI) rata-rata **{mpi_mean:.3f}** dengan persentil atas (P90) **{mpi_p90:.3f}**. "
        f"Zona anomali prioritas tinggi (`MPI > 0.65`) mencakup **{luas_prioritas_tinggi:.2f} km²** dan prioritas menengah (`MPI 0.50–0.65`) seluas **{luas_prioritas_sedang:.2f} km²** (**{persen_prioritas:.1f}%** total tapak).",
        f"### 2. Geologi, Alterasi & Kontrol Struktur",
        f"- **Litologi & Formasi:** {teks_esdm}. Komposisi spektral terdiri atas **{persen_mafik:.1f}%** batuan intrusif mafik–intermediet dan **{persen_silisik:.1f}%** batuan vulkanik silisik.",
        f"- **Kronologi & Pelapukan:** **{persen_batuan_tua:.1f}%** merupakan jendela batuan dasar tua terdislokasi dengan tebal lapisan tanah/saprolit rata-rata **{rata_saprolit_m:.1f} m**.",
        f"- **Kontrol Struktur & Alterasi:** **{persen_sesar_kuat:.1f}%** area dipengaruhi perpotongan sesar Orde-1 & rekahan Orde-2. Zonasi alterasi paling dominan adalah **{alterasi_utama}** (Gossan **{persen_gossan:.1f}%**, Argilik **{persen_argilik:.1f}%**, Silika **{persen_silika:.1f}%**)."
    ]

    # Bangun Dokumen Microsoft Word (.docx)
    doc = Document()
    style_normal = doc.styles["Normal"]
    style_normal.font.name = "Calibri"
    style_normal.font.size = Pt(11)

    # Kop / Judul Laporan
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_t = p_title.add_run("LAPORAN TEKNIS EVALUASI GEOLOGI, STRUKTUR & PROSPEKSI MINERAL\n")
    run_t.bold = True
    run_t.font.size = Pt(15)
    run_t.font.color.rgb = RGBColor(20, 45, 85)

    run_sub = p_title.add_run(f"BLOK / WILAYAH PROYEK: {nama_proyek.upper()}\n")
    run_sub.bold = True
    run_sub.font.size = Pt(12)
    run_sub.font.color.rgb = RGBColor(160, 82, 0)

    run_dt = p_title.add_run(f"Tanggal Analisis: {datetime.now().strftime('%d %B %Y')} | Resolusi Pemodelan Multi-Sensor: {auto_scale} meter")
    run_dt.font.size = Pt(9.5)
    run_dt.font.color.rgb = RGBColor(100, 100, 100)

    # Kotak Status Kelayakan
    tbl_status = doc.add_table(rows=1, cols=1)
    tbl_status.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell_st = tbl_status.cell(0, 0)
    p_st = cell_st.paragraphs[0]
    p_st.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_st = p_st.add_run(f"KESIMPULAN KELAYAKAN BLOK: {status_blok}")
    r_st.bold = True
    r_st.font.size = Pt(11)
    r_st.font.color.rgb = RGBColor(0, 95, 45) if warna_status == "success" else RGBColor(150, 75, 0)

    doc.add_paragraph()

    # BAB I
    doc.add_heading("I. RINGKASAN EKSEKUTIF & PARAMETER FISIK TAPAK", level=1)
    p_b1 = doc.add_paragraph(
        f"Evaluasi prospeksi mineral pada {nama_proyek} dilakukan melalui integrasi citra satelit optik multi-spektral "
        f"(Sentinel-2 SR, Landsat 8/9 TIRS-SWIR), radar apertur sintetis (Sentinel-1 SAR VV/VH), model elevasi digital "
        f"(Copernicus DEM 30 m yang dihaluskan ke {auto_scale} m), jaringan hidrologi Priority-Flood, serta basis data tanah SoilGrids."
    )
    p_b1.paragraph_format.space_after = Pt(6)

    tbl_m = doc.add_table(rows=1, cols=3)
    tbl_m.style = "Table Grid"
    hdr_m = tbl_m.rows[0].cells
    hdr_m[0].text = "Parameter Teknis"
    hdr_m[1].text = "Nilai Terukur"
    hdr_m[2].text = "Keterangan Interpretasi"
    for c in hdr_m:
        c.paragraphs[0].runs[0].bold = True

    data_metrik_doc = [
        ("Luas Wilayah Evaluasi", f"{area_km2:.2f} km²", "Sesuai batas poligon tapak proyek yang dianalisis"),
        ("Rentang Elevasi & Relief", f"{elev_min:.1f} – {elev_max:.1f} mdpl", f"Elevasi rata-rata {elev_mean:.1f} mdpl; relief lokal {relief:.1f} m"),
        ("Skor MPI Rata-Rata / P90", f"{mpi_mean:.3f} / {mpi_p90:.3f}", "Indeks komposit potensi mineralisasi (skala 0 – 1)"),
        ("Luas Zona Prioritas Tinggi", f"{luas_prioritas_tinggi:.2f} km² ({persen_prioritas:.1f}%)", "Zona dengan skor MPI > 0.65 (target utama lapangan)"),
        ("Komposisi Litologi Satelit", f"Mafik {persen_mafik:.1f}% | Silisik {persen_silisik:.1f}%", "Kontak intrusi mafik–intermediet dan vulkanik silisik"),
        ("Batuan Tua & Saprolit", f"{persen_batuan_tua:.1f}% terbuka | ±{rata_saprolit_m:.1f} m", "Jendela batuan dasar terdislokasi & rata-rata tebal lapukan")
    ]
    for param, val, ket in data_metrik_doc:
        row_c = tbl_m.add_row().cells
        row_c[0].text = param
        row_c[1].text = val
        row_c[2].text = ket

    doc.add_paragraph()

    # BAB II
    doc.add_heading("II. KONDISI GEOLOGI, ALTERASI HIDROTERMAL & KONTROL STRUKTUR", level=1)
    doc.add_paragraph(
        f"1. Tatanan Litologi & Formasi: Berdasarkan rujukan geologi regional ({teks_esdm}) dan pemetaan spektral multi-sensor, "
        f"wilayah ini didominasi oleh satuan batuan intrusif mafik–intermediet sebesar {persen_mafik:.1f}% yang bertindak sebagai "
        f"batuan pembawa (host rock) utama sistem hidrotermal, serta satuan vulkanik silisik/piroklastik sebesar {persen_silisik:.1f}%."
    )
    doc.add_paragraph(
        f"2. Kontrol Struktur Tektonik: Analisis kelurusan radar SAR menunjukkan {persen_sesar_kuat:.1f}% area memiliki intensitas "
        f"struktur tinggi akibat perpotongan sesar utama Orde-1 (jalur naik larutan hidrotermal) dengan rekahan bukaan sekunder Orde-2 "
        f"(dilational jog) yang berfungsi sebagai ruang pengendapan urat kuarsa dan mineral sulfida."
    )
    doc.add_paragraph(
        f"3. Zonasi Alterasi Hidrotermal: Indikasi ubahan hidrotermal paling dominan pada tapak ini adalah {alterasi_utama}, "
        f"dengan sebaran anomali kuat masing-masing: Oksida Besi/Gossan ({persen_gossan:.1f}%), Alterasi Argilik ({persen_argilik:.1f}%), "
        f"dan Silisifikasi/Kuarsa Termal ({persen_silika:.1f}%)."
    )

    if df_geologi_auto is not None and not df_geologi_auto.empty:
        doc.add_heading("Tabel Satuan Batuan & Formasi Geologi Teridentifikasi", level=2)
        tbl_g = doc.add_table(rows=1, cols=4)
        tbl_g.style = "Table Grid"
        hg = tbl_g.rows[0].cells
        hg[0].text = "Sumber Data"
        hg[1].text = "Satuan / Formasi Batuan"
        hg[2].text = "Proporsi Area"
        hg[3].text = "Peran Geologi & Mineralisasi"
        for c in hg:
            c.paragraphs[0].runs[0].bold = True
        for _, rg in df_geologi_auto.iterrows():
            rc = tbl_g.add_row().cells
            rc[0].text = str(rg.get("Sumber Data", ""))
            rc[1].text = str(rg.get("Satuan / Formasi Batuan", ""))
            rc[2].text = str(rg.get("Proporsi Area", ""))
            rc[3].text = str(rg.get("Peran Geologi & Mineralisasi", ""))

    doc.add_paragraph()

    # BAB III
    doc.add_heading("III. EVALUASI TITIK FLOAT LAPANGAN & TARGET SINGKAPAN PRIMER", level=1)
    if df_float is not None and not df_float.empty and df_outcrop is not None and not df_outcrop.empty:
        jml_float = len(df_float)
        jml_outcrop = len(df_outcrop)
        jml_klaster = df_float["klaster"].nunique()
        dist_keb = df_float["kebulatan"].value_counts().to_dict()
        teks_keb = ", ".join([f"{k}: {v} titik" for k, v in dist_keb.items()])
        top_oc = df_outcrop.sort_values("skor_mpi", ascending=False).iloc[0]
        jarak_rata = float(df_outcrop["jarak_hulu_m"].mean())
        naik_rata = float(df_outcrop["naik_elevasi_m"].mean())
        tipe_dom = df_outcrop["tipe_endapan"].mode()[0]

        md_lines.append("### 3. Sintesis Data Float & Target Singkapan Primer")
        md_lines.append(
            f"Dari **{jml_float} sampel float** pada **{jml_klaster} klaster** ({teks_keb}), pelacakan hulu menghasilkan **{jml_outcrop} titik singkapan primer unik** "
            f"(jarak rata-rata **{jarak_rata:.0f} m** ke hulu, kenaikan elevasi rata-rata **{naik_rata:+.1f} m**). "
            f"Target prioritas #1 adalah **`{top_oc['kode_target']}`** (`{top_oc['lat_target']:.6f}, {top_oc['lon_target']:.6f}`, elevasi **{top_oc['elev_target']:.1f} mdpl**, MPI **{top_oc['skor_mpi']:.3f}**) dengan potensi **{top_oc['mineral_target']}**."
        )

        doc.add_paragraph(
            f"Berdasarkan {jml_float} titik temuan float lapangan yang terbagi dalam {jml_klaster} klaster ({teks_keb}), "
            f"pemodelan pelacakan balik ke arah hulu (upstream tracing) yang dikalibrasi dengan tingkat kebulatan batuan, arah lereng DEM, "
            f"dan gradien anomali satelit menghasilkan {jml_outcrop} titik target singkapan primer unik. Rata-rata jarak sumber singkapan "
            f"dari titik temuan float adalah {jarak_rata:.0f} meter dengan kenaikan elevasi rata-rata {naik_rata:+.1f} meter."
        )
        doc.add_paragraph(
            f"Tipe endapan mineral dominan pada blok ini adalah {tipe_dom}. Target singkapan prioritas pertama adalah "
            f"{top_oc['kode_target']} pada koordinat {top_oc['lat_target']:.6f}, {top_oc['lon_target']:.6f} (elevasi {top_oc['elev_target']:.1f} mdpl, "
            f"skor MPI {top_oc['skor_mpi']:.3f}) yang dilacak dari sampel {top_oc['sumber_float']} dengan target mineral {top_oc['mineral_target']}."
        )

        doc.add_heading("Tabel Koordinat Target Singkapan Primer (Prioritas Cek Lapangan)", level=2)
        tbl_oc = doc.add_table(rows=1, cols=6)
        tbl_oc.style = "Table Grid"
        hoc = tbl_oc.rows[0].cells
        hoc[0].text = "Kode Target"
        hoc[1].text = "Sumber Float"
        hoc[2].text = "Koordinat (Lat, Lon)"
        hoc[3].text = "Elevasi & Jarak Hulu"
        hoc[4].text = "Skor MPI"
        hoc[5].text = "Tipe Endapan & Potensi Mineral"
        for c in hoc:
            c.paragraphs[0].runs[0].bold = True

        for _, ro in df_outcrop.sort_values("skor_mpi", ascending=False).iterrows():
            rc = tbl_oc.add_row().cells
            rc[0].text = str(ro["kode_target"])
            rc[1].text = f"{ro['sumber_float']} ({ro['kebulatan_float']})"
            rc[2].text = f"{ro['lat_target']:.6f}, {ro['lon_target']:.6f}"
            rc[3].text = f"{ro['elev_target']:.1f} mdpl\n(Jarak {ro['jarak_hulu_m']:.0f} m, ΔZ {ro['naik_elevasi_m']:+.1f} m)"
            rc[4].text = f"{ro['skor_mpi']:.3f}"
            rc[5].text = f"{ro['tipe_endapan']}\nTarget: {ro['mineral_target']}"

        # Lampirkan foto sampel batuan jika ada di Excel
        df_foto_ada = df_outcrop[df_outcrop["foto_b64"].notna()]
        if not df_foto_ada.empty:
            doc.add_heading("Dokumentasi Visual Sampel Float Terkait Target Singkapan", level=2)
            for _, rft in df_foto_ada.iterrows():
                try:
                    b64_data = rft["foto_b64"].split(",", 1)[1]
                    img_stream = io.BytesIO(base64.b64decode(b64_data))
                    p_img = doc.add_paragraph()
                    p_img.add_run(f"Sampel {rft['sumber_float']} ➡️ Target {rft['kode_target']} ({rft['mineral_target']})\n").bold = True
                    p_img.add_run().add_picture(img_stream, width=Inches(2.2))
                except Exception:
                    continue
    else:
        md_lines.append("### 3. Target Survei Awal Otomatis (Satelit & Hidrologi)")
        md_lines.append(
            "Karena belum ada data *float* lapangan yang diunggah, sistem memetakan **6 titik prioritas cek singkapan (`RECON`)** pada simpul struktur/alterasi dan **4 titik jebakan sungai (`TRAP`)** untuk pencarian *float* & pendulangan."
        )
        doc.add_paragraph(
            "Belum terdapat data titik float lapangan yang diunggah. Sistem secara otomatis mengidentifikasi titik prioritas cek singkapan "
            "(RECON) pada zona anomali alterasi dan simpul sesar tertinggi, serta titik jebakan sungai (TRAP) untuk pengambilan sampel "
            "sedimen aktif (stream sediment) dan pendulangan (panning)."
        )
        tbl_rc = doc.add_table(rows=1, cols=5)
        tbl_rc.style = "Table Grid"
        hrc = tbl_rc.rows[0].cells
        hrc[0].text = "Kode Target"
        hrc[1].text = "Kategori Titik"
        hrc[2].text = "Koordinat (Lat, Lon)"
        hrc[3].text = "Elevasi & MPI"
        hrc[4].text = "Potensi Mineral & Rekomendasi"
        for c in hrc:
            c.paragraphs[0].runs[0].bold = True

        df_gabung_tgt = pd.concat([df_recon, df_trap], ignore_index=True)
        for _, rtg in df_gabung_tgt.iterrows():
            rc = tbl_rc.add_row().cells
            rc[0].text = str(rtg["kode_target"])
            rc[1].text = str(rtg["jenis_titik"])
            rc[2].text = f"{rtg['lat']:.6f}, {rtg['lon']:.6f}"
            rc[3].text = f"{rtg['elevasi_mdpl']:.1f} mdpl (MPI {rtg['skor_mpi']:.3f})"
            rc[4].text = f"{rtg['tipe_endapan']}: {rtg['potensi_mineral']}"

    doc.add_paragraph()

    # BAB IV
    doc.add_heading("IV. KESIMPULAN AKHIR & REKOMENDASI TAHAPAN EKSPLORASI", level=1)
    rekomendasi_list = [
        f"Kelayakan Eksplorasi: {nama_proyek} diklasifikasikan sebagai {status_blok} dengan luasan zona prioritas tinggi sebesar {luas_prioritas_tinggi:.2f} km² yang layak ditindaklanjuti ke tahap verifikasi detail.",
        "Pemetaan Singkapan & Chip Sampling: Lakukan navigasi GPS langsung ke koordinat target prioritas untuk mengidentifikasi jurus dan kemiringan (strike/dip) urat kuarsa, zona silisifikasi, atau gossan insitu, disertai pengambilan sampel batuan (chip/channel sampling).",
        f"Pembuatan Parit Uji (Trenching): Pada zona target yang tertutup tanah pelapukan, lakukan penggalian parit uji tegak lurus arah struktur dengan kedalaman ±{max(2.0, rata_saprolit_m * 0.45):.1f} hingga {rata_saprolit_m:.1f} meter untuk menembus lapisan saprolit dan menyingkap batuan segar (bedrock).",
        "Pengujian Laboratorium Geokimia: Lakukan analisis kadar emas metode Fire Assay (Au) serta unsur ikutan (Ag, Cu, Pb, Zn, As) menggunakan ICP-OES/AAS pada sampel urat dan gossan terpilih sebagai dasar penentuan titik pemboran eksplorasi (core drilling)."
    ]
    md_lines.append("### 4. Kesimpulan & Rekomendasi Langkah Lapangan")
    for idx_r, teks_rek in enumerate(rekomendasi_list, start=1):
        doc.add_paragraph(f"{idx_r}. {teks_rek}")
        md_lines.append(f"{idx_r}. {teks_rek}")

    buf_docx = io.BytesIO()
    doc.save(buf_docx)
    docx_bytes = buf_docx.getvalue()

    return {
        "status_blok": status_blok,
        "warna_status": warna_status,
        "teks_markdown": "\n\n".join(md_lines),
        "mpi_mean": mpi_mean,
        "mpi_p90": mpi_p90,
        "luas_prioritas_tinggi": luas_prioritas_tinggi,
        "alterasi_utama": alterasi_utama,
        "rata_saprolit_m": rata_saprolit_m,
        "docx_bytes": docx_bytes
    }

if jalankan:
    if uploaded_zip is None and mode_float == "Belum Survei (Cari Target Otomatis dari Satelit)":
        st.error("Unggah file Tapak_Proyek.zip terlebih dahulu agar sistem bisa memindai geologi & sejarah struktur di dalam wilayah konsesi.")
        st.stop()
    if mode_float == "Upload File Float (.xlsx / .csv / .geojson)" and uploaded_float is None:
        st.error("Silakan unggah file Excel (.xlsx), .csv, atau .geojson titik float pada panel sebelah kiri.")
        st.stop()

    with st.spinner(f"Memproses analisis resolusi tinggi (10–15 m), hidrologi Priority-Flood & menyusun laporan Word untuk {nama_proyek}..."):
        koneksi_gee(PROJECT_ID_DEFAULT)

        df_float, gdf_float = proses_input_float(mode_float, uploaded_float)
        line_1, target_1 = buat_proyeksi_hulu(gdf_float, AZ1, JARAK_HULU)
        line_2, target_2 = buat_proyeksi_hulu(gdf_float, AZ2, JARAK_HULU)

        tmp_dir = tempfile.mkdtemp()
        if uploaded_zip is not None:
            zip_path = os.path.join(tmp_dir, "tapak.zip")
            with open(zip_path, "wb") as f:
                f.write(uploaded_zip.read())
            with zipfile.ZipFile(zip_path, "r") as z:
                z.extractall(tmp_dir)
            shp_list = [
                os.path.join(root, f)
                for root, _, files in os.walk(tmp_dir)
                for f in files if f.lower().endswith(".shp") and not f.startswith("._")
            ]
            if not shp_list:
                st.error("File .shp tidak ditemukan di dalam arsip .zip yang diunggah.")
                st.stop()
            gdf_roi = gpd.read_file(shp_list[0]).to_crs("EPSG:4326")
            gdf_roi = gdf_roi[gdf_roi.geometry.notnull() & ~gdf_roi.geometry.is_empty].copy()
            gdf_roi["geometry"] = gpd.GeoSeries.from_wkb(gdf_roi.geometry.to_wkb(output_dimension=2), crs="EPSG:4326").simplify(0.0001)
            minx, miny, maxx, maxy = gdf_roi.total_bounds
            roi = ee.Geometry.Rectangle([float(minx), float(miny), float(maxx), float(maxy)])
            info_roi = f"✅ **{nama_proyek}** — Menggunakan batas poligon dari `{uploaded_zip.name}`"
        else:
            roi = geemap.gdf_to_ee(gdf_float).geometry().bounds().buffer(BUFFER_M)
            info_roi = f"ℹ️ **{nama_proyek}** — Menggunakan area fokus klaster sampel (buffer {BUFFER_M} m, resolusi 10 m)."

        area_km2 = roi.area(10).divide(1e6).getInfo()
        auto_scale = 10 if area_km2 <= 45.0 else min(15, max(RESOLUSI_M, int(np.ceil(np.sqrt((area_km2 * 1e6) / 650000)))))

        roi_hydro = roi.buffer(1200)

        dem = ee.ImageCollection("COPERNICUS/DEM/GLO30").filterBounds(roi_hydro).select("DEM").mosaic().clip(roi_hydro).unmask(0)
        slope = ee.Terrain.slope(dem)
        dem_mean_nb = dem.focal_mean(radius=200, units="meters")
        tpi_ridge = dem.subtract(dem_mean_nb).abs().rename("TPI_Morfotektonik")
        terrain_dissection = dem.subtract(dem.focal_mean(radius=90, units="meters")).abs().add(slope.divide(45.0))

        valley_concavity = dem.focal_mean(radius=180, units="meters").subtract(dem).max(0)
        slope_inv = ee.Image(1.0).divide(slope.add(1.0))
        spi = valley_concavity.multiply(slope_inv).add(1.0).log().rename("SPI")

        s1_all = (ee.ImageCollection("COPERNICUS/S1_GRD")
                  .filterBounds(roi)
                  .filter(ee.Filter.eq("instrumentMode", "IW")))
        s1_recent = s1_all.filterDate("2024-01-01", "2026-12-20").select(["VV", "VH"])
        s1_past   = s1_all.filterDate("2018-01-01", "2021-12-31").select(["VV"])

        s1_med = ee.Image(ee.Algorithms.If(
            s1_recent.size().gt(0),
            s1_recent.median(),
            ee.Image.constant([-10, -16]).rename(["VV", "VH"])
        )).clip(roi).unmask(-10)

        s1_old_vv = ee.Image(ee.Algorithms.If(
            s1_past.size().gt(0),
            s1_past.median(),
            s1_med.select("VV")
        )).clip(roi).unmask(-10)

        fault_major_orde1 = s1_med.select("VV").focal_mean(radius=360, units="meters").convolve(ee.Kernel.laplacian8()).abs()
        fracture_minor_orde2 = s1_med.select("VV").focal_mean(radius=60, units="meters").convolve(ee.Kernel.laplacian8()).abs()
        sar_change = s1_med.select("VV").subtract(s1_old_vv).abs().rename("SAR_Earth_Change")
        sar_soil_roughness = s1_med.select("VH").subtract(s1_med.select("VV")).rename("SAR_Soil_Structure")

        try:
            sg_clay = ee.Image("projects/soilgrids-isric/clay_mean").clip(roi).unmask(0)
            soil_clay_deep = sg_clay.select("clay_60-100cm_mean").add(sg_clay.select("clay_15-30cm_mean")).divide(2.0)
        except Exception:
            soil_clay_deep = ee.Image.constant(0).clip(roi)

        def mask_s2_scl(img):
            scl = img.select("SCL")
            mask = scl.gte(4).And(scl.lte(7))
            return img.updateMask(mask).divide(10000)

        s2_col = (ee.ImageCollection("COPERNICUS/S2_SR_HARMONIZED")
                  .filterBounds(roi_hydro)
                  .filterDate("2024-01-01", "2026-12-20")
                  .filter(ee.Filter.lt("CLOUDY_PIXEL_PERCENTAGE", 45))
                  .map(mask_s2_scl))
        s2_wide = ee.Image(ee.Algorithms.If(
            s2_col.size().gt(0),
            s2_col.median(),
            ee.Image.constant([0.1, 0.1, 0.1, 0.1, 0.2, 0.2, 0.2, 0.2]).rename(["B2", "B3", "B4", "B8", "B8A", "B11", "B12", "SCL"])
        )).clip(roi_hydro).unmask(0.1)
        s2 = s2_wide.clip(roi)

        mndwi_w = s2_wide.normalizedDifference(["B3", "B11"])
        ndvi_w  = s2_wide.normalizedDifference(["B8", "B4"])
        jrc_w   = ee.Image("JRC/GSW1_4/GlobalSurfaceWater").select("occurrence").clip(roi_hydro).unmask(0)
        valley_w = dem_mean_nb.subtract(dem).gt(1.0).And(slope.lt(14.0))
        water_wide = (valley_w.And(ndvi_w.lt(0.50).Or(mndwi_w.gt(-0.22)))).Or(mndwi_w.gt(-0.08)).Or(jrc_w.gt(5)).toFloat()
        water_mask = water_wide.clip(roi).rename("WATER_MASK")

        iron_oxide = s2.select("B4").divide(s2.select("B2").max(0.001)).rename("Iron_Oxide")
        clay_index = s2.select("B11").divide(s2.select("B12").max(0.001)).rename("Clay_Argillic")
        indeks_mafik = s2.select("B11").divide(s2.select("B8").max(0.001)).rename("Mafik_Intrusif")
        indeks_silisik = s2.select("B12").divide(s2.select("B8A").max(0.001)).rename("Silisik_Vulkanik")

        def prep_l89(img):
            qa = img.select("QA_PIXEL")
            mask = qa.bitwiseAnd(1 << 3).eq(0).And(qa.bitwiseAnd(1 << 4).eq(0))
            optical = img.select(["SR_B6", "SR_B7"]).multiply(0.0000275).add(-0.2)
            thermal = img.select(["ST_B10"]).multiply(0.00341802).add(149.0)
            return optical.addBands(thermal).updateMask(mask)

        l89_col = (ee.ImageCollection("LANDSAT/LC08/C02/T1_L2")
                   .merge(ee.ImageCollection("LANDSAT/LC09/C02/T1_L2"))
                   .filterBounds(roi)
                   .filterDate("2023-01-01", "2026-12-20")
                   .filter(ee.Filter.lt("CLOUD_COVER", 50))
                   .map(prep_l89))
        l89 = ee.Image(ee.Algorithms.If(
            l89_col.size().gt(0),
            l89_col.median(),
            ee.Image.constant([0.2, 0.2, 298.0]).rename(["SR_B6", "SR_B7", "ST_B10"])
        )).clip(roi).unmask(0.2)
        silica_thermal = l89.select("SR_B7").divide(l89.select("SR_B6").max(0.001)).multiply(l89.select("ST_B10").divide(300.0)).rename("Silica_Thermal")

        def norm_ee(img, region, scale=auto_scale):
            img_clean = img.rename("val").unmask(0)
            stats = img_clean.reduceRegion(ee.Reducer.percentile([2, 98]), region, scale, maxPixels=1e8, bestEffort=True)
            p2 = ee.Number(ee.Algorithms.If(stats.contains("val_p2"), stats.get("val_p2"), 0))
            p98 = ee.Number(ee.Algorithms.If(stats.contains("val_p98"), stats.get("val_p98"), 1))
            diff = p98.subtract(p2)
            safe_diff = ee.Number(ee.Algorithms.If(diff.abs().lt(1e-6), 1.0, diff))
            return img_clean.subtract(p2).divide(safe_diff).clamp(0, 1)

        iron_n    = norm_ee(iron_oxide, roi)
        clay_n    = norm_ee(clay_index, roi)
        silica_n  = norm_ee(silica_thermal, roi)
        f1_n      = norm_ee(fault_major_orde1, roi)
        f2_n      = norm_ee(fracture_minor_orde2, roi)
        struct_n  = f1_n.multiply(0.45).add(f2_n.multiply(0.35)).add(f1_n.multiply(f2_n).sqrt().multiply(0.20))
        deform_n  = norm_ee(sar_change, roi).multiply(0.6).add(norm_ee(tpi_ridge, roi).multiply(0.4))
        soil_n    = norm_ee(soil_clay_deep, roi).multiply(0.65).add(norm_ee(sar_soil_roughness, roi).multiply(0.35))
        history_n = norm_ee(terrain_dissection, roi).multiply(0.65).add(soil_n.multiply(0.35))

        spi_n     = norm_ee(spi.clip(roi).add(water_mask.multiply(1.5)), roi)
        mafik_n   = norm_ee(indeks_mafik, roi)
        silisik_n = norm_ee(indeks_silisik, roi)

        peta_litologi = mafik_n.lt(silisik_n).add(1).rename("Litologi").clip(roi)
        zona_kontak = peta_litologi.convolve(ee.Kernel.laplacian8()).abs().gt(0).focal_max(radius=45, units="meters")
        kontak_n = zona_kontak.unmask(0).toFloat()

        if not gdf_float.empty:
            ee_targets = geemap.gdf_to_ee(pd.concat([target_1, target_2]))
            dist_target = ee_targets.distance(500).unmask(500)
            prox_n = ee.Image(500).subtract(dist_target).divide(500).clamp(0, 1)
            eff_w_prox = W_PROX
        else:
            prox_n = ee.Image.constant(0)
            eff_w_prox = 0.0

        total_w = max(W_IRON + W_CLAY + W_SILICA + W_STRUCT + W_HISTORY + W_DEFORM + W_SOIL + W_KONTAK + eff_w_prox, 0.001)
        mpi = (iron_n.multiply(W_IRON)
               .add(clay_n.multiply(W_CLAY))
               .add(silica_n.multiply(W_SILICA))
               .add(struct_n.multiply(W_STRUCT))
               .add(history_n.multiply(W_HISTORY))
               .add(deform_n.multiply(W_DEFORM))
               .add(soil_n.multiply(W_SOIL))
               .add(kontak_n.multiply(W_KONTAK))
               .add(prox_n.multiply(eff_w_prox))).divide(total_w).rename("MPI").clip(roi)

        stack = ee.Image.cat([
            dem.clip(roi).toFloat().rename("DEM"),
            mpi.toFloat().rename("MPI"),
            peta_litologi.toFloat().rename("LITOLOGI"),
            iron_n.toFloat().rename("IRON"),
            spi_n.toFloat().rename("SPI"),
            clay_n.toFloat().rename("CLAY"),
            silica_n.toFloat().rename("SILICA"),
            deform_n.toFloat().rename("DEFORM"),
            soil_n.toFloat().rename("SOIL"),
            struct_n.toFloat().rename("STRUCT_HIER"),
            history_n.toFloat().rename("CHRONO_AGE"),
            f1_n.toFloat().rename("FAULT_ORDE1"),
            water_mask.toFloat().rename("WATER_MASK")
        ]).unmask(0)

        tif_path = os.path.join(tmp_dir, "Hasil_Prospeksi_Geologi_Presisi10m.tif")
        geemap.ee_export_image(stack, filename=tif_path, scale=auto_scale, region=roi, file_per_band=False)

        if not os.path.exists(tif_path):
            url = stack.getDownloadURL({"scale": max(15, auto_scale), "region": roi, "format": "GEO_TIFF"})
            urllib.request.urlretrieve(url, tif_path)

        hydro_stack = ee.Image.cat([dem.toFloat().rename("DEM_W"), water_wide.toFloat().rename("WAT_W")]).unmask(0)
        hydro_tif = os.path.join(tmp_dir, "Hydro_Buffer.tif")
        geemap.ee_export_image(hydro_stack, filename=hydro_tif, scale=max(15, auto_scale), region=roi_hydro, file_per_band=False)

        with rasterio.open(tif_path) as src:
            dem_arr     = src.read(1)
            mpi_arr     = src.read(2)
            lit_arr     = src.read(3)
            iron_arr    = src.read(4)
            spi_arr     = src.read(5)
            clay_arr    = src.read(6)
            silica_arr  = src.read(7)
            deform_arr  = src.read(8)
            soil_arr    = src.read(9)
            struct_arr  = src.read(10)
            history_arr = src.read(11)
            fault1_arr  = src.read(12)
            water_arr   = src.read(13)
            transform   = src.transform
            bounds      = src.bounds

        with open(tif_path, "rb") as f_tif:
            tif_bytes = f_tif.read()

        geo_grid, df_geologi_auto = ambil_geologi_otomatis_esdm_dan_satelit(
            bounds, area_km2, lit_arr, clay_arr, silica_arr, spi_arr, history_arr
        )

        jaringan_osm = ambil_jaringan_jalan_dan_sungai_osm(bounds)
        if os.path.exists(hydro_tif):
            with rasterio.open(hydro_tif) as hsrc:
                jaringan_alur_dem = ekstrak_alur_sungai_dem_halus(hsrc.read(1), hsrc.read(2), hsrc.transform, max(15, auto_scale))
        else:
            jaringan_alur_dem = ekstrak_alur_sungai_dem_halus(dem_arr, water_arr, transform, auto_scale)

        if not df_float.empty:
            df_outcrop, gdf_outcrop, jalur_lacak = lacak_singkapan_berbasis_data(
                df_float, dem_arr, mpi_arr, iron_arr, clay_arr, silica_arr, struct_arr, history_arr, lit_arr, transform, auto_scale
            )
            df_recon, df_trap, df_all_targets, gdf_all_targets = pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), gpd.GeoDataFrame()
        else:
            df_outcrop, gdf_outcrop, jalur_lacak = pd.DataFrame(), gpd.GeoDataFrame(), []
            df_recon, df_trap, df_all_targets, gdf_all_targets = deteksi_target_belum_survei(
                dem_arr, mpi_arr, iron_arr, clay_arr, silica_arr, struct_arr, history_arr, spi_arr, lit_arr, transform, auto_scale
            )

        st.session_state["hasil_prospeksi"] = {
            "nama_proyek": nama_proyek,
            "info_roi": info_roi,
            "area_km2": area_km2,
            "auto_scale": auto_scale,
            "dem_arr": dem_arr,
            "mpi_arr": mpi_arr,
            "lit_arr": lit_arr,
            "geo_grid": geo_grid,
            "df_geologi_auto": df_geologi_auto,
            "iron_arr": iron_arr,
            "spi_arr": spi_arr,
            "clay_arr": clay_arr,
            "silica_arr": silica_arr,
            "deform_arr": deform_arr,
            "soil_arr": soil_arr,
            "struct_arr": struct_arr,
            "history_arr": history_arr,
            "water_arr": water_arr,
            "jaringan_osm": jaringan_osm,
            "jaringan_alur_pflood_v4": jaringan_alur_dem,
            "transform": transform,
            "bounds": bounds,
            "df_float": df_float,
            "gdf_float": gdf_float,
            "df_outcrop": df_outcrop,
            "gdf_outcrop": gdf_outcrop,
            "jalur_lacak": jalur_lacak,
            "df_recon": df_recon,
            "df_trap": df_trap,
            "df_all_targets": df_all_targets,
            "gdf_all_targets": gdf_all_targets,
            "tif_bytes": tif_bytes
        }

if "hasil_prospeksi" in st.session_state:
    res = st.session_state["hasil_prospeksi"]
    st.info(res["info_roi"])
    st.caption(f"Luas area analisis: **{res['area_km2']:.2f} km²** | Resolusi efektif presisi tinggi: **{res['auto_scale']} m** | 13-Band Geologi Otomatis, Hidrologi Priority-Flood & Multi-Satelit")

    dem_arr         = res["dem_arr"]
    mpi_arr         = res["mpi_arr"]
    lit_arr         = res["lit_arr"]
    iron_arr        = res["iron_arr"]
    spi_arr         = res["spi_arr"]
    clay_arr        = res.get("clay_arr", np.zeros_like(dem_arr))
    silica_arr      = res["silica_arr"]
    deform_arr      = res["deform_arr"]
    soil_arr        = res["soil_arr"]
    struct_arr      = res["struct_arr"]
    history_arr     = res["history_arr"]
    water_arr       = res.get("water_arr", np.zeros_like(dem_arr))
    transform       = res["transform"]
    bounds          = res["bounds"]
    df_float        = res["df_float"].copy()
    gdf_float       = res["gdf_float"]
    df_outcrop      = res["df_outcrop"].copy()
    gdf_outcrop     = res["gdf_outcrop"]
    jalur_lacak     = res["jalur_lacak"]
    df_recon        = res["df_recon"].copy()
    df_trap         = res["df_trap"].copy()
    df_all_targets  = res["df_all_targets"].copy()
    gdf_all_targets = res["gdf_all_targets"]

    jaringan_osm = res.get("jaringan_osm") or ambil_jaringan_jalan_dan_sungai_osm(bounds)
    jaringan_alur_dem = res.get("jaringan_alur_pflood_v4") or ekstrak_alur_sungai_dem_halus(dem_arr, water_arr, transform, res["auto_scale"])
    sungai_up_lon, sungai_up_lat = baca_sungai_upload(uploaded_sungai)

    if "geo_grid" in res and "df_geologi_auto" in res:
        geo_grid = res["geo_grid"]
        df_geologi_auto = res["df_geologi_auto"]
    else:
        geo_grid, df_geologi_auto = ambil_geologi_otomatis_esdm_dan_satelit(
            bounds, res["area_km2"], lit_arr, clay_arr, silica_arr, spi_arr, history_arr
        )

    if not df_outcrop.empty:
        df_outcrop = gabungkan_outcrop_berdekatan(df_outcrop, radius_gabung_m=40.0)
        gdf_outcrop = gpd.GeoDataFrame(
            df_outcrop.drop(columns=["foto_b64"], errors="ignore"),
            geometry=gpd.points_from_xy(df_outcrop["lon_target"], df_outcrop["lat_target"]),
            crs="EPSG:4326"
        )

    rows, cols = dem_arr.shape
    xs = np.arange(cols) * transform.a + transform.c
    ys = np.arange(rows) * transform.e + transform.f
    X, Y = np.meshgrid(xs, ys)

    persen_mafik = float(np.mean(lit_arr == 1) * 100.0)
    persen_silisik = float(np.mean(lit_arr == 2) * 100.0)
    persen_batuan_tua = float(np.mean(history_arr >= 0.52) * 100.0)
    persen_simpul_sesar = float(np.mean(struct_arr >= 0.60) * 100.0)

    if layer_pilihan == "Mineral Prospectivity Index (MPI Terpadu)":
        color_arr, cscale, clabel = mpi_arr, "Turbo", "Skor Prospeksi Terpadu (MPI)"
    elif layer_pilihan == "Peta Geologi & Satuan Batuan Otomatis (ESDM + Satelit)":
        color_arr, cscale, clabel = geo_grid, [[0, "#2ecc71"], [0.33, "#e67e22"], [0.66, "#e74c3c"], [1.0, "#f1c40f"]], "1:Intrusif | 2:Vulkanik | 3:Alterasi | 4:Aluvial"
    elif layer_pilihan == "Sejarah Struktur: Hierarki Sesar Utama & Rekahan Urat":
        color_arr, cscale, clabel = struct_arr, "Inferno", "Intensitas Sesar Orde-1 & Orde-2"
    elif layer_pilihan == "Kronologi Lahan: Batuan Tua Terdislokasi vs Penutup Muda":
        color_arr, cscale, clabel = history_arr, "Viridis", "Indeks Umur Dislokasi Batuan"
    elif layer_pilihan == "Struktur Tanah & Saprolit Lempung (SoilGrids)":
        color_arr, cscale, clabel = soil_arr, "YlOrBr", "Indeks Saprolit / Lempung Tanah"
    elif layer_pilihan == "Perubahan Bentuk Bumi & Dinamika Sesar (SAR + TPI)":
        color_arr, cscale, clabel = deform_arr, "Magma", "Anomali Perubahan Bentuk Bumi & Sesar"
    elif layer_pilihan == "Indeks Kuarsa / Silika Termal (TIRS + SWIR)":
        color_arr, cscale, clabel = silica_arr, "Plasma", "Indeks Silika / Kuarsa Dalam"
    elif layer_pilihan == "Indeks Gossan (Iron Oxide)":
        color_arr, cscale, clabel = iron_arr, "YlOrRd", "Indeks Gossan"
    else:
        color_arr, cscale, clabel = spi_arr, "Blues", "Indeks Jebakan Aluvial (SPI)"

    def ambil_elevasi_murni(lons, lats):
        z_vals = []
        for lo, la in zip(lons, lats):
            if lo is None or la is None:
                z_vals.append(None)
                continue
            c = int(np.clip((lo - transform.c) / transform.a, 0, cols - 1))
            r = int(np.clip((la - transform.f) / transform.e, 0, rows - 1))
            z_vals.append(float(dem_arr[r, c]))
        return z_vals

    has_float = not df_float.empty
    if has_float:
        if "kebulatan" not in df_float.columns:
            df_float["kebulatan"] = [standarisasi_kebulatan(None, l) for l in df_float["litologi"]]
        df_float["elev_dem"] = ambil_elevasi_murni(df_float["lon"], df_float["lat"])
        df_float["elev_z"] = df_float["elev_dem"] + 4.0
        df_outcrop["elev_z"] = df_outcrop["elev_target"] + 4.0
        center_lat = float(df_float["lat"].mean())
        center_lon = float(df_float["lon"].mean())
        mineral_dominan = df_outcrop["tipe_endapan"].mode()[0] if not df_outcrop.empty else "-"
    else:
        center_lat = float((bounds.top + bounds.bottom) / 2.0)
        center_lon = float((bounds.left + bounds.right) / 2.0)
        mineral_dominan = df_recon["tipe_endapan"].mode()[0] if not df_recon.empty else "Anomali Satelit"

    titik_sorot_tabel = None
    if has_float and "tabel_target_outcrop" in st.session_state:
        sel_rows = st.session_state["tabel_target_outcrop"].get("selection", {}).get("rows", [])
        if sel_rows and sel_rows[0] < len(df_outcrop):
            r_sel = df_outcrop.iloc[sel_rows[0]]
            titik_sorot_tabel = {
                "kode": str(r_sel["kode_target"]),
                "lat": float(r_sel["lat_target"]),
                "lon": float(r_sel["lon_target"]),
                "elev": float(r_sel["elev_target"]),
                "ket": f"{r_sel['mineral_target']} (dari {r_sel['sumber_float']})"
            }
    elif (not has_float) and "tabel_target_recon" in st.session_state:
        sel_rows = st.session_state["tabel_target_recon"].get("selection", {}).get("rows", [])
        if sel_rows and sel_rows[0] < len(df_all_targets):
            r_sel = df_all_targets.iloc[sel_rows[0]]
            titik_sorot_tabel = {
                "kode": str(r_sel["kode_target"]),
                "lat": float(r_sel["lat"]),
                "lon": float(r_sel["lon"]),
                "elev": float(r_sel["elevasi_mdpl"]),
                "ket": f"{r_sel['jenis_titik']} — {r_sel['potensi_mineral']}"
            }

    if titik_sorot_tabel is not None:
        st.success(
            f"📍 **Titik Terpilih dari Tabel:** **{titik_sorot_tabel['kode']}** | "
            f"Koordinat: `{titik_sorot_tabel['lat']:.6f}, {titik_sorot_tabel['lon']:.6f}` | "
            f"Elevasi: **{titik_sorot_tabel['elev']:.1f} mdpl** — {titik_sorot_tabel['ket']} "
            f"*(Ditandai ⭐ kuning terang pada Peta 2D & Model 3D di bawah)*"
        )

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Batuan Tua Terdislokasi (Terbuka)", f"{persen_batuan_tua:.1f} % Area")
    m2.metric("Zona Simpul Sesar Orde-1 & Orde-2", f"{persen_simpul_sesar:.1f} % Area")
    m3.metric("Luas Zona Prioritas (MPI > 0.60)", f"{float(np.mean(mpi_arr > 0.60) * res['area_km2']):.2f} km²")
    m4.metric("Tipe Mineralisasi Dominan", mineral_dominan)

    st.subheader("📐 Penampang Melintang (Cross-Section) & Alat Ukur Jarak / Kedalaman (Meter)")

    opsi_fokus = {}
    meta_fokus = {}
    if has_float:
        for kl in df_float["klaster"].dropna().unique().tolist():
            sub_k = df_float[df_float["klaster"] == kl]
            sub_o = df_outcrop[df_outcrop["klaster"] == kl]
            label_opsi = f"Klaster: {kl} ({len(sub_k)} float, {len(sub_o)} singkapan unik)"
            opsi_fokus[label_opsi] = (float(sub_k["lat"].mean()), float(sub_k["lon"].mean()))
            meta_fokus[label_opsi] = {"tipe": "klaster", "nilai": kl}
        for _, r_oc in df_outcrop.iterrows():
            label_opsi = f"Target Singkapan: {r_oc['kode_target']} (dari {r_oc['sumber_float']})"
            opsi_fokus[label_opsi] = (float(r_oc["lat_target"]), float(r_oc["lon_target"]))
            meta_fokus[label_opsi] = {"tipe": "outcrop", "nilai": r_oc["kode_target"], "klaster": r_oc["klaster"]}
    else:
        for _, r_rc in df_recon.iterrows():
            label_opsi = f"{r_rc['kode_target']} — {r_rc['klaster_zona']}"
            opsi_fokus[label_opsi] = (float(r_rc["lat"]), float(r_rc["lon"]))
            meta_fokus[label_opsi] = {"tipe": "recon", "nilai": r_rc["kode_target"]}
        for _, r_tr in df_trap.iterrows():
            label_opsi = f"{r_tr['kode_target']} — {r_tr['klaster_zona']}"
            opsi_fokus[label_opsi] = (float(r_tr["lat"]), float(r_tr["lon"]))
            meta_fokus[label_opsi] = {"tipe": "trap", "nilai": r_tr["kode_target"]}

    opsi_fokus["Geser Garis Sayatan Bebas (Manual Slider)"] = (center_lat, center_lon)
    meta_fokus["Geser Garis Sayatan Bebas (Manual Slider)"] = {"tipe": "semua", "nilai": None}

    col_cs1, col_cs2, col_cs3 = st.columns([1.8, 1.3, 1.1])
    with col_cs1:
        pilihan_sayatan = st.selectbox(
            "Pilih Klaster / Titik Target untuk Disayat:",
            list(opsi_fokus.keys())
        )
    with col_cs2:
        arah_sayatan = st.radio(
            "Mode Garis Sayatan:",
            ["Sayatan Langsung Titik A ➡️ Titik B (Akurat Morfologi)", "Barat ↔ Timur (Potong Latitude)", "Selatan ↔ Utara (Potong Longitude)"]
        )
    with col_cs3:
        mode_zoom_cs = st.radio(
            "🔍 Fokus Zoom:",
            ["Zoom Detail ke Titik Terpilih", "Seluruh Panjang Tapak"]
        )

    lat_fokus, lon_fokus = opsi_fokus[pilihan_sayatan]
    info_pilihan = meta_fokus[pilihan_sayatan]

    if pilihan_sayatan == "Geser Garis Sayatan Bebas (Manual Slider)" and arah_sayatan != "Sayatan Langsung Titik A ➡️ Titik B (Akurat Morfologi)":
        if arah_sayatan == "Barat ↔ Timur (Potong Latitude)":
            lat_fokus = st.slider(
                "Geser Posisi Garis Sayatan (Selatan ↔ Utara):",
                float(bounds.bottom), float(bounds.top), center_lat, format="%.5f"
            )
        else:
            lon_fokus = st.slider(
                "Geser Posisi Garis Sayatan (Barat ↔ Timur):",
                float(bounds.left), float(bounds.right), center_lon, format="%.5f"
            )

    meter_per_deg_lat = 111132.0
    meter_per_deg_lon = 111320.0 * float(np.cos(np.radians(lat_fokus)))

    semua_titik_ukur = {}
    if has_float:
        if info_pilihan["tipe"] == "klaster":
            df_flt_plot = df_float[df_float["klaster"] == info_pilihan["nilai"]].copy()
            df_out_plot = df_outcrop[df_outcrop["klaster"] == info_pilihan["nilai"]].copy()
        elif info_pilihan["tipe"] == "outcrop":
            df_flt_plot = df_float[df_float["klaster"] == info_pilihan["klaster"]].copy()
            df_out_plot = df_outcrop[df_outcrop["klaster"] == info_pilihan["klaster"]].copy()
        else:
            df_flt_plot = df_float.copy()
            df_out_plot = df_outcrop.copy()

        for _, rf in df_flt_plot.iterrows():
            c_idx = int(np.clip((rf["lon"] - transform.c) / transform.a, 0, cols - 1))
            r_idx = int(np.clip((rf["lat"] - transform.f) / transform.e, 0, rows - 1))
            elev_pt = float(dem_arr[r_idx, c_idx])
            soil_pt = float(soil_arr[r_idx, c_idx])
            mpi_pt  = float(mpi_arr[r_idx, c_idx])
            semua_titik_ukur[f"🔴 {rf['id']} ({rf['kebulatan']} — {elev_pt:.1f} mdpl)"] = {
                "kode": rf["id"],
                "jenis": "Float",
                "lat": float(rf["lat"]),
                "lon": float(rf["lon"]),
                "elev_dem": elev_pt,
                "sap_m": round(4.0 + soil_pt * 12.0, 1),
                "bed_m": round(18.0 + (1.0 - mpi_pt) * 35.0, 1)
            }
        for _, ro in df_out_plot.iterrows():
            c_idx = int(np.clip((ro["lon_target"] - transform.c) / transform.a, 0, cols - 1))
            r_idx = int(np.clip((ro["lat_target"] - transform.f) / transform.e, 0, rows - 1))
            elev_pt = float(dem_arr[r_idx, c_idx])
            soil_pt = float(soil_arr[r_idx, c_idx])
            mpi_pt  = float(mpi_arr[r_idx, c_idx])
            semua_titik_ukur[f"🎯 {ro['kode_target']} (Singkapan {elev_pt:.1f} mdpl — dari {ro['sumber_float']})"] = {
                "kode": ro["kode_target"],
                "jenis": "Singkapan",
                "lat": float(ro["lat_target"]),
                "lon": float(ro["lon_target"]),
                "elev_dem": elev_pt,
                "sap_m": round(4.0 + soil_pt * 12.0, 1),
                "bed_m": round(18.0 + (1.0 - mpi_pt) * 35.0, 1)
            }
    else:
        if info_pilihan["tipe"] == "recon" and not df_recon.empty:
            df_tgt_plot = df_recon[df_recon["kode_target"] == info_pilihan["nilai"]].copy()
        elif info_pilihan["tipe"] == "trap" and not df_trap.empty:
            df_tgt_plot = df_trap[df_trap["kode_target"] == info_pilihan["nilai"]].copy()
        else:
            df_tgt_plot = df_all_targets.copy()

        for _, rtg in df_tgt_plot.iterrows():
            c_idx = int(np.clip((rtg["lon"] - transform.c) / transform.a, 0, cols - 1))
            r_idx = int(np.clip((rtg["lat"] - transform.f) / transform.e, 0, rows - 1))
            elev_pt = float(dem_arr[r_idx, c_idx])
            soil_pt = float(soil_arr[r_idx, c_idx])
            mpi_pt  = float(mpi_arr[r_idx, c_idx])
            semua_titik_ukur[f"🎯 {rtg['kode_target']} ({elev_pt:.1f} mdpl)"] = {
                "kode": rtg["kode_target"],
                "jenis": "Target Survei",
                "lat": float(rtg["lat"]),
                "lon": float(rtg["lon"]),
                "elev_dem": elev_pt,
                "sap_m": round(4.0 + soil_pt * 12.0, 1),
                "bed_m": round(18.0 + (1.0 - mpi_pt) * 35.0, 1)
            }

    daftar_label_titik = list(semua_titik_ukur.keys())
    hasil_ukur_bebas = None
    if len(daftar_label_titik) >= 2:
        col_u1, col_u2 = st.columns(2)
        with col_u1:
            titik_a_label = st.selectbox("📏 Ukur Dari Titik Awal (A):", daftar_label_titik, index=0)
        with col_u2:
            default_idx_b = min(len(daftar_label_titik) - 1, len(df_flt_plot) if has_float and len(df_flt_plot) < len(daftar_label_titik) else 1)
            titik_b_label = st.selectbox("📏 Hingga Titik Tujuan (B):", daftar_label_titik, index=default_idx_b)

        pt_a = semua_titik_ukur[titik_a_label]
        pt_b = semua_titik_ukur[titik_b_label]

        d_lat_m = (pt_b["lat"] - pt_a["lat"]) * meter_per_deg_lat
        d_lon_m = (pt_b["lon"] - pt_a["lon"]) * meter_per_deg_lon
        jarak_peta_m = float(np.hypot(d_lat_m, d_lon_m))
        dz_elev_m = pt_b["elev_dem"] - pt_a["elev_dem"]
        jarak_3d_m = float(np.hypot(jarak_peta_m, dz_elev_m))
        sudut_kemiringan = float(np.degrees(np.arctan2(dz_elev_m, max(jarak_peta_m, 0.1))))

        hasil_ukur_bebas = {
            "pt_a": pt_a,
            "pt_b": pt_b,
            "jarak_peta_m": jarak_peta_m,
            "dz_elev_m": dz_elev_m,
            "jarak_3d_m": jarak_3d_m,
            "sudut_kemiringan": sudut_kemiringan
        }

    if arah_sayatan == "Sayatan Langsung Titik A ➡️ Titik B (Akurat Morfologi)" and hasil_ukur_bebas is not None:
        pa, pb = hasil_ukur_bebas["pt_a"], hasil_ukur_bebas["pt_b"]
        dlat = pb["lat"] - pa["lat"]
        dlon = pb["lon"] - pa["lon"]
        norm_deg = max(float(np.hypot(dlat, dlon)), 1e-7)
        ux, uy = dlon / norm_deg, dlat / norm_deg

        pad_deg = 250.0 / 111132.0
        lon_start, lat_start = pa["lon"] - ux * pad_deg, pa["lat"] - uy * pad_deg
        lon_end, lat_end     = pb["lon"] + ux * pad_deg, pb["lat"] + uy * pad_deg

        n_steps = 160
        lons_line = np.linspace(lon_start, lon_end, n_steps)
        lats_line = np.linspace(lat_start, lat_end, n_steps)

        profil_sumbu_m = np.hypot((lons_line - lon_start) * meter_per_deg_lon, (lats_line - lat_start) * meter_per_deg_lat)
        profil_elev, profil_mpi, profil_soil = [], [], []
        for lo, la in zip(lons_line, lats_line):
            ci = int(np.clip((lo - transform.c) / transform.a, 0, cols - 1))
            ri = int(np.clip((la - transform.f) / transform.e, 0, rows - 1))
            profil_elev.append(float(dem_arr[ri, ci]))
            profil_mpi.append(float(mpi_arr[ri, ci]))
            profil_soil.append(float(soil_arr[ri, ci]))

        profil_elev = np.array(profil_elev)
        profil_mpi  = np.array(profil_mpi)
        profil_soil = np.array(profil_soil)

        label_sumbu_x = f"Jarak Penampang Miring {pa['kode']} ➡️ {pb['kode']} (meter)"
        sayatan_lons = [lon_start, lon_end]
        sayatan_lats = [lat_start, lat_end]

        def proyeksi_titik_ke_sayatan_m(lat_p, lon_p):
            vx = (lon_p - lon_start) * meter_per_deg_lon
            vy = (lat_p - lat_start) * meter_per_deg_lat
            dx_ab = (pb["lon"] - pa["lon"]) * meter_per_deg_lon
            dy_ab = (pb["lat"] - pa["lat"]) * meter_per_deg_lat
            len_ab = max(float(np.hypot(dx_ab, dy_ab)), 1e-5)
            return float((vx * dx_ab + vy * dy_ab) / len_ab)

    elif arah_sayatan == "Barat ↔ Timur (Potong Latitude)":
        row_idx = int(np.clip((lat_fokus - transform.f) / transform.e, 0, rows - 1))
        profil_deg = xs
        deg_asal = float(xs.min())
        skala_m = meter_per_deg_lon
        profil_sumbu_m = (profil_deg - deg_asal) * skala_m
        profil_elev = dem_arr[row_idx, :]
        profil_mpi = mpi_arr[row_idx, :]
        profil_soil = soil_arr[row_idx, :]
        label_sumbu_x = f"Jarak Sayatan Barat ➡️ Timur (meter) | Latitude {lat_fokus:.5f}°"
        sayatan_lons = [float(bounds.left), float(bounds.right)]
        sayatan_lats = [lat_fokus, lat_fokus]

        def proyeksi_titik_ke_sayatan_m(lat_p, lon_p):
            return float((lon_p - deg_asal) * skala_m)
    else:
        col_idx = int(np.clip((lon_fokus - transform.c) / transform.a, 0, cols - 1))
        profil_deg = ys[::-1] if ys[0] > ys[-1] else ys
        deg_asal = float(profil_deg.min())
        skala_m = meter_per_deg_lat
        profil_sumbu_m = (profil_deg - deg_asal) * skala_m
        profil_elev = dem_arr[::-1, col_idx] if ys[0] > ys[-1] else dem_arr[:, col_idx]
        profil_mpi = mpi_arr[::-1, col_idx] if ys[0] > ys[-1] else mpi_arr[:, col_idx]
        profil_soil = soil_arr[::-1, col_idx] if ys[0] > ys[-1] else soil_arr[:, col_idx]
        label_sumbu_x = f"Jarak Sayatan Selatan ➡️ Utara (meter) | Longitude {lon_fokus:.5f}°"
        sayatan_lons = [lon_fokus, lon_fokus]
        sayatan_lats = [float(bounds.bottom), float(bounds.top)]

        def proyeksi_titik_ke_sayatan_m(lat_p, lon_p):
            return float((lat_p - deg_asal) * skala_m)

    batas_kiri_m, batas_kanan_m = float(profil_sumbu_m.min()), float(profil_sumbu_m.max())
    batas_saprolit = profil_elev - (4.0 + profil_soil * 12.0)
    estimasi_zona_bawah = profil_elev - (18.0 + (1.0 - profil_mpi) * 35.0)

    fig_cs = go.Figure()
    fig_cs.add_trace(go.Scatter(
        x=profil_sumbu_m, y=profil_elev, fill="tozeroy",
        name="Permukaan Topografi (mdpl)",
        line=dict(color="#2c3e50", width=3),
        hovertemplate="Jarak: %{x:.1f} m<br>Elevasi: %{y:.1f} mdpl<extra></extra>"
    ))
    fig_cs.add_trace(go.Scatter(
        x=profil_sumbu_m, y=batas_saprolit,
        name="Dasar Tanah / Saprolit (SoilGrids)",
        line=dict(color="#d35400", width=2, dash="dash"),
        hovertemplate="Jarak: %{x:.1f} m<br>Dasar Saprolit: %{y:.1f} mdpl<extra></extra>"
    ))
    fig_cs.add_trace(go.Scatter(
        x=profil_sumbu_m, y=estimasi_zona_bawah,
        name="Zona Target Bedrock Termineralisasi",
        line=dict(color="#e74c3c", width=2, dash="dot"),
        hovertemplate="Jarak: %{x:.1f} m<br>Zona Bedrock: %{y:.1f} mdpl<extra></extra>"
    ))

    kumpulan_x_m = []

    if has_float:
        if not df_flt_plot.empty:
            x_flt_m = [proyeksi_titik_ke_sayatan_m(r["lat"], r["lon"]) for _, r in df_flt_plot.iterrows()]
            y_flt = df_flt_plot["elev_dem"].tolist()
            kumpulan_x_m.extend(x_flt_m)
            fig_cs.add_trace(go.Scatter(
                x=x_flt_m,
                y=y_flt,
                mode="markers+text",
                text=df_flt_plot["id"],
                textposition="bottom center",
                textfont=dict(color="#ff5252", size=11),
                marker=dict(size=10, color="#ff3b30", symbol="circle", line=dict(color="white", width=1.5)),
                customdata=np.stack((df_flt_plot["klaster"], df_flt_plot["litologi"], df_flt_plot["kebulatan"]), axis=-1),
                hovertemplate=(
                    "<b>🔴 Sampel Float: %{text}</b> (%{customdata[2]})<br>"
                    "<b>Klaster:</b> %{customdata[0]}<br>"
                    "<b>Litologi:</b> %{customdata[1]}<br>"
                    "<b>Jarak:</b> %{x:.1f} m | Elevasi DEM: %{y:.1f} mdpl<extra></extra>"
                ),
                name="🔴 Titik Float Terpilih"
            ))

        if not df_out_plot.empty:
            x_out_m = [proyeksi_titik_ke_sayatan_m(r["lat_target"], r["lon_target"]) for _, r in df_out_plot.iterrows()]
            y_out = df_out_plot["elev_target"].tolist()
            kumpulan_x_m.extend(x_out_m)
            fig_cs.add_trace(go.Scatter(
                x=x_out_m,
                y=y_out,
                mode="markers+text",
                text=df_out_plot["kode_target"],
                textposition="top center",
                textfont=dict(color="#00ff88", size=11),
                marker=dict(size=11, color="#00ff88", symbol="diamond", line=dict(color="black", width=1)),
                customdata=np.stack((df_out_plot["sumber_float"], df_out_plot["mineral_target"]), axis=-1),
                hovertemplate=(
                    "<b>🎯 Target Singkapan: %{text}</b> (dari %{customdata[0]})<br>"
                    "<b>Potensi Mineral:</b> %{customdata[1]}<br>"
                    "<b>Jarak:</b> %{x:.1f} m | Elevasi DEM: %{y:.1f} mdpl<extra></extra>"
                ),
                name="🎯 Target Singkapan (Grid 10–15 m)"
            ))
    else:
        if not df_tgt_plot.empty:
            x_tgt_m = [proyeksi_titik_ke_sayatan_m(r["lat"], r["lon"]) for _, r in df_tgt_plot.iterrows()]
            y_tgt = df_tgt_plot["elevasi_mdpl"].tolist()
            kumpulan_x_m.extend(x_tgt_m)
            fig_cs.add_trace(go.Scatter(
                x=x_tgt_m,
                y=y_tgt,
                mode="markers+text",
                text=df_tgt_plot["kode_target"],
                textposition="top center",
                textfont=dict(color="#00ff88", size=11),
                marker=dict(size=11, color="#00ff88", symbol="diamond", line=dict(color="black", width=1)),
                customdata=np.stack((df_tgt_plot["klaster_zona"], df_tgt_plot["potensi_mineral"]), axis=-1),
                hovertemplate=(
                    "<b>🎯 Target Survei: %{text}</b><br>"
                    "<b>Zona:</b> %{customdata[0]}<br>"
                    "<b>Jarak:</b> %{x:.1f} m | Elevasi: %{y:.1f} mdpl<extra></extra>"
                ),
                name="🎯 Titik Target Terpilih"
            ))

    if hasil_ukur_bebas is not None:
        pa, pb = hasil_ukur_bebas["pt_a"], hasil_ukur_bebas["pt_b"]
        xa_m = proyeksi_titik_ke_sayatan_m(pa["lat"], pa["lon"])
        xb_m = proyeksi_titik_ke_sayatan_m(pb["lat"], pb["lon"])
        ya_m = pa["elev_dem"]
        yb_m = pb["elev_dem"]
        dx_sayatan_m = abs(xb_m - xa_m)

        fig_cs.add_trace(go.Scatter(
            x=[xa_m, xb_m],
            y=[ya_m, yb_m],
            mode="lines",
            line=dict(color="#00e5ff", width=2.8, dash="dashdot"),
            name=f"📏 Garis Ukur {pa['kode']} ➡️ {pb['kode']} ({hasil_ukur_bebas['jarak_peta_m']:.1f} m)",
            hovertemplate=(
                f"<b>{pa['kode']} ➡️ {pb['kode']}</b><br>"
                f"Jarak Mendatar Peta: {hasil_ukur_bebas['jarak_peta_m']:.1f} m<br>"
                f"Jarak Miring 3D: {hasil_ukur_bebas['jarak_3d_m']:.1f} m<br>"
                f"Beda Tinggi (ΔZ): {hasil_ukur_bebas['dz_elev_m']:+.1f} m ({hasil_ukur_bebas['sudut_kemiringan']:+.1f}°)<extra></extra>"
            )
        ))
        fig_cs.add_trace(go.Scatter(
            x=[xa_m, xb_m, xb_m],
            y=[ya_m, ya_m, yb_m],
            mode="lines",
            line=dict(color="rgba(255,255,255,0.45)", width=1.5, dash="dot"),
            name=f"📐 Proyeksi ΔX={dx_sayatan_m:.1f}m | ΔZ={hasil_ukur_bebas['dz_elev_m']:+.1f}m"
        ))
        y_bed_b = yb_m - pb["bed_m"]
        fig_cs.add_trace(go.Scatter(
            x=[xb_m, xb_m],
            y=[yb_m, y_bed_b],
            mode="lines+markers",
            marker=dict(size=7, color="#ffd600", symbol="triangle-down"),
            line=dict(color="#ffd600", width=2.5),
            name=f"⬇️ Kedalaman di {pb['kode']}: Saprolit {pb['sap_m']:.1f}m | Bedrock {pb['bed_m']:.1f}m"
        ))

        fig_cs.add_annotation(
            x=(xa_m + xb_m) / 2.0,
            y=max(ya_m, yb_m) + 7.0,
            text=f"📏 {pa['kode']} ➡️ {pb['kode']}: Jarak {hasil_ukur_bebas['jarak_peta_m']:.1f} m | 3D: {hasil_ukur_bebas['jarak_3d_m']:.1f} m | ΔZ: {hasil_ukur_bebas['dz_elev_m']:+.1f} m",
            showarrow=False,
            font=dict(color="#00e5ff", size=11),
            bgcolor="rgba(0,0,0,0.75)"
        )
        fig_cs.add_annotation(
            x=xb_m,
            y=(yb_m + y_bed_b) / 2.0,
            xshift=78,
            text=f"⬇️ Saprolit: {pb['sap_m']:.1f} m<br>⬇️ Bedrock: {pb['bed_m']:.1f} m",
            showarrow=True,
            arrowhead=2,
            arrowcolor="#ffd600",
            font=dict(color="#ffd600", size=11),
            bgcolor="rgba(0,0,0,0.75)"
        )

    elev_max_full = max(float(np.max(profil_elev)), max([pt["elev_dem"] for pt in semua_titik_ukur.values()]) if semua_titik_ukur else 50.0) * 1.18

    if mode_zoom_cs == "Zoom Detail ke Titik Terpilih":
        if kumpulan_x_m:
            x_min_pt, x_max_pt = float(np.min(kumpulan_x_m)), float(np.max(kumpulan_x_m))
            span_pt = max(x_max_pt - x_min_pt, 180.0)
            pad_x = span_pt * 0.9
            x_range_zoom = [max(batas_kiri_m, x_min_pt - pad_x), min(batas_kanan_m, x_max_pt + pad_x)]
        else:
            x_range_zoom = [batas_kiri_m, batas_kanan_m]
    else:
        x_range_zoom = [batas_kiri_m, batas_kanan_m]

    fig_cs.update_layout(
        height=460,
        xaxis=dict(
            title=label_sumbu_x,
            range=x_range_zoom,
            ticksuffix=" m",
            rangeslider=dict(visible=True, thickness=0.06)
        ),
        yaxis=dict(
            title="Elevasi (mdpl)",
            range=[0, elev_max_full],
            ticksuffix=" m",
            fixedrange=False
        ),
        newshape=dict(line=dict(color="#00e5ff", width=2)),
        dragmode="zoom",
        hovermode="closest"
    )
    st.plotly_chart(
        fig_cs,
        use_container_width=True,
        config={
            "scrollZoom": True,
            "displayModeBar": True,
            "modeBarButtonsToAdd": ["drawline", "eraseshape"]
        }
    )

    if hasil_ukur_bebas is not None:
        pa, pb = hasil_ukur_bebas["pt_a"], hasil_ukur_bebas["pt_b"]
        u1, u2, u3, u4 = st.columns(4)
        u1.metric(f"Jarak Datar ({pa['kode']} ➡️ {pb['kode']})", f"{hasil_ukur_bebas['jarak_peta_m']:.1f} m", f"Jarak 3D: {hasil_ukur_bebas['jarak_3d_m']:.1f} m")
        u2.metric(f"Beda Tinggi ({pa['kode']} ➡️ {pb['kode']})", f"{hasil_ukur_bebas['dz_elev_m']:+.1f} m", f"Lereng: {hasil_ukur_bebas['sudut_kemiringan']:+.1f}°")
        u3.metric(f"Tebal Saprolit di {pb['kode']}", f"{pb['sap_m']:.1f} m", f"Di {pa['kode']}: {pa['sap_m']:.1f} m")
        u4.metric(f"Kedalaman Bedrock di {pb['kode']}", f"{pb['bed_m']:.1f} m", f"Di {pa['kode']}: {pa['bed_m']:.1f} m")

    # 1. PETA 2D INTERAKTIF BASEMAP SATELIT
    st.subheader(f"🛰️ Peta 2D Citra Satelit & Analisis Geologi — {layer_pilihan}")
    img_b64 = raster_ke_base64_png(color_arr, layer_pilihan)
    koordinat_sudut = [
        [bounds.left, bounds.top],
        [bounds.right, bounds.top],
        [bounds.right, bounds.bottom],
        [bounds.left, bounds.bottom]
    ]

    fig2d = go.Figure()

    if tampilkan_sungai:
        if jaringan_alur_dem["alur_kecil_lon"]:
            fig2d.add_trace(go.Scattermap(
                lon=jaringan_alur_dem["alur_kecil_lon"],
                lat=jaringan_alur_dem["alur_kecil_lat"],
                mode="lines",
                line=dict(color="rgba(129, 212, 250, 0.72)", width=1.1),
                name="💧 Anak Sungai Kecil / Alur Lembah"
            ))
        if jaringan_alur_dem["alur_besar_lon"]:
            fig2d.add_trace(go.Scattermap(
                lon=jaringan_alur_dem["alur_besar_lon"],
                lat=jaringan_alur_dem["alur_besar_lat"],
                mode="lines",
                line=dict(color="rgba(41, 182, 246, 0.94)", width=2.6),
                name="🌊 Sungai Utama (Priority-Flood + Spektral)"
            ))
        if jaringan_osm["sungai_osm_lon"]:
            fig2d.add_trace(go.Scattermap(
                lon=jaringan_osm["sungai_osm_lon"],
                lat=jaringan_osm["sungai_osm_lat"],
                mode="lines",
                line=dict(color="rgba(0, 229, 255, 0.88)", width=2.0),
                name="🌊 Sungai Terpetakan (OSM)"
            ))
        if sungai_up_lon:
            fig2d.add_trace(go.Scattermap(
                lon=sungai_up_lon,
                lat=sungai_up_lat,
                mode="lines",
                line=dict(color="rgba(0, 255, 255, 0.95)", width=2.8),
                name="🌊 Sungai DEMNAS / BIG Upload"
            ))

    if tampilkan_jalan:
        if jaringan_osm["jalan_lokal_lon"]:
            fig2d.add_trace(go.Scattermap(
                lon=jaringan_osm["jalan_lokal_lon"],
                lat=jaringan_osm["jalan_lokal_lat"],
                mode="lines",
                line=dict(color="rgba(255, 171, 64, 0.85)", width=1.5),
                name="🛤️ Jalan Lokal / Jalan Kebun / Setapak"
            ))
        if jaringan_osm["jalan_utama_lon"]:
            fig2d.add_trace(go.Scattermap(
                lon=jaringan_osm["jalan_utama_lon"],
                lat=jaringan_osm["jalan_utama_lat"],
                mode="lines",
                line=dict(color="rgba(255, 214, 0, 0.92)", width=2.6),
                name="🛣️ Jalan Utama / Kolektor"
            ))

    fig2d.add_trace(go.Scattermap(
        lon=sayatan_lons, lat=sayatan_lats,
        mode="lines",
        line=dict(color="#ffff00", width=2),
        name="✂️ Garis Sayatan Penampang Aktif"
    ))

    if hasil_ukur_bebas is not None:
        pa, pb = hasil_ukur_bebas["pt_a"], hasil_ukur_bebas["pt_b"]
        fig2d.add_trace(go.Scattermap(
            lon=[pa["lon"], pb["lon"]],
            lat=[pa["lat"], pb["lat"]],
            mode="lines",
            line=dict(color="#00e5ff", width=3.5),
            name=f"📏 Garis Ukur {pa['kode']} ➡️ {pb['kode']} ({hasil_ukur_bebas['jarak_peta_m']:.1f} m)"
        ))

    if has_float:
        for idx_j, tr in enumerate(jalur_lacak):
            fig2d.add_trace(go.Scattermap(
                lon=tr["lons"], lat=tr["lats"],
                mode="lines",
                line=dict(color="#ff00ff", width=3),
                name="Jalur Pelacakan Anomali (Float ➡️ Singkapan)",
                showlegend=(idx_j == 0)
            ))

        fig2d.add_trace(go.Scattermap(
            lon=df_float["lon"], lat=df_float["lat"],
            mode="markers+text",
            text=df_float["id"],
            textposition="bottom center",
            textfont=dict(color="white", size=10),
            marker=dict(size=9, color="#ff3b30"),
            customdata=np.stack((df_float["klaster"], df_float["litologi"], df_float["kebulatan"], df_float["elev_dem"].round(1)), axis=-1),
            hovertemplate="<b>Float: %{text}</b> (%{customdata[2]})<br>%{customdata[0]}<br>Litologi: %{customdata[1]}<br>Elevasi: %{customdata[3]} mdpl<extra></extra>",
            name="Sampel Float Lapangan"
        ))

        fig2d.add_trace(go.Scattermap(
            lon=df_outcrop["lon_target"], lat=df_outcrop["lat_target"],
            mode="markers+text",
            text=df_outcrop["kode_target"],
            textposition="top center",
            textfont=dict(color="#00ff88", size=11),
            marker=dict(size=13, color="#00ff88"),
            customdata=np.stack((
                df_outcrop["sumber_float"],
                df_outcrop["kebulatan_float"],
                df_outcrop["tipe_endapan"],
                df_outcrop["mineral_target"],
                df_outcrop["elev_target"],
                df_outcrop["jarak_hulu_m"],
                df_outcrop["naik_elevasi_m"]
            ), axis=-1),
            hovertemplate=(
                "<b>🎯 Target Singkapan: %{text}</b> (dari %{customdata[0]} — %{customdata[1]})<br>"
                "<b>Tipe Endapan:</b> %{customdata[2]}<br>"
                "<b>Potensi Mineral:</b> %{customdata[3]}<br>"
                "<b>Elevasi Target:</b> %{customdata[4]} mdpl (ΔZ: %{customdata[6]:+.1f} m | Jarak %{customdata[5]} m)<extra></extra>"
            ),
            name="🎯 Target Singkapan Primer (Unik)"
        ))
    else:
        if not df_recon.empty:
            fig2d.add_trace(go.Scattermap(
                lon=df_recon["lon"], lat=df_recon["lat"],
                mode="markers+text",
                text=df_recon["kode_target"],
                textposition="top center",
                textfont=dict(color="#00ff88", size=11),
                marker=dict(size=13, color="#00ff88"),
                customdata=np.stack((
                    df_recon["tipe_endapan"],
                    df_recon["potensi_mineral"],
                    df_recon["kronologi_lahan"],
                    df_recon["elevasi_mdpl"],
                    df_recon["skor_mpi"]
                ), axis=-1),
                hovertemplate=(
                    "<b>🎯 Target Survei Awal: %{text}</b><br>"
                    "<b>Tipe Endapan:</b> %{customdata[0]}<br>"
                    "<b>Potensi Mineral:</b> %{customdata[1]}<br>"
                    "<b>Kronologi Lahan:</b> %{customdata[2]}<br>"
                    "<b>Elevasi:</b> %{customdata[3]} mdpl | Skor MPI: %{customdata[4]}<extra></extra>"
                ),
                name="🎯 Target Singkapan (RECON)"
            ))

        if not df_trap.empty:
            fig2d.add_trace(go.Scattermap(
                lon=df_trap["lon"], lat=df_trap["lat"],
                mode="markers+text",
                text=df_trap["kode_target"],
                textposition="bottom center",
                textfont=dict(color="#00e5ff", size=11),
                marker=dict(size=11, color="#00e5ff"),
                customdata=np.stack((df_trap["elevasi_mdpl"], df_trap["potensi_mineral"]), axis=-1),
                hovertemplate=(
                    "<b>🌊 Titik Jebakan Sungai: %{text}</b><br>"
                    "<b>Rekomendasi:</b> %{customdata[1]}<br>"
                    "<b>Elevasi Sungai:</b> %{customdata[0]} mdpl<extra></extra>"
                ),
                name="🌊 Titik Sungai Cari Float & Dulang (TRAP)"
            ))

    if titik_sorot_tabel is not None:
        fig2d.add_trace(go.Scattermap(
            lon=[titik_sorot_tabel["lon"]],
            lat=[titik_sorot_tabel["lat"]],
            mode="markers+text",
            text=[f"⭐ {titik_sorot_tabel['kode']}"],
            textposition="top center",
            textfont=dict(color="#ffd600", size=14),
            marker=dict(size=22, color="#ffd600", opacity=0.9),
            hovertemplate=(
                f"<b>⭐ TITIK DIPILIH DARI TABEL: {titik_sorot_tabel['kode']}</b><br>"
                f"<b>Keterangan:</b> {titik_sorot_tabel['ket']}<br>"
                f"<b>Koordinat:</b> {titik_sorot_tabel['lat']:.6f}, {titik_sorot_tabel['lon']:.6f}<br>"
                f"<b>Elevasi:</b> {titik_sorot_tabel['elev']:.1f} mdpl<extra></extra>"
            ),
            name=f"⭐ Terpilih di Tabel ({titik_sorot_tabel['kode']})"
        ))
        map_center_lat = titik_sorot_tabel["lat"]
        map_center_lon = titik_sorot_tabel["lon"]
        map_zoom_level = 16.0
    else:
        map_center_lat = lat_fokus
        map_center_lon = lon_fokus
        map_zoom_level = 14.8 if mode_zoom_cs == "Zoom Detail ke Titik Terpilih" else 13.0

    map_layers = [
        {
            "below": "traces",
            "sourcetype": "raster",
            "sourceattribution": "Esri World Imagery",
            "source": [
                "https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}"
            ]
        }
    ]
    if opasitas_2d > 0:
        map_layers.append({
            "below": "traces",
            "sourcetype": "image",
            "source": img_b64,
            "coordinates": koordinat_sudut,
            "opacity": float(opasitas_2d)
        })

    fig2d.update_layout(
        height=620,
        margin=dict(l=0, r=0, b=0, t=10),
        map=dict(
            style="white-bg",
            layers=map_layers,
            center=dict(lat=map_center_lat, lon=map_center_lon),
            zoom=map_zoom_level
        ),
        legend=dict(bgcolor="rgba(0,0,0,0.7)", font=dict(color="white"), x=0.01, y=0.99)
    )
    st.plotly_chart(fig2d, use_container_width=True)

    # 2. MODEL MEDAN 3D INTERAKTIF
    st.subheader(f"🌐 Model Medan 3D Interaktif — {layer_pilihan}")
    fig3d = go.Figure()

    fig3d.add_trace(go.Surface(
        x=X, y=Y, z=dem_arr,
        surfacecolor=color_arr,
        colorscale=cscale,
        colorbar=dict(title=clabel, len=0.6),
        opacity=0.95,
        name="Permukaan Topografi"
    ))

    if tampilkan_sungai:
        if jaringan_alur_dem["alur_kecil_lon"]:
            z_ak = [z + 1.2 if z is not None else None for z in ambil_elevasi_murni(jaringan_alur_dem["alur_kecil_lon"], jaringan_alur_dem["alur_kecil_lat"])]
            fig3d.add_trace(go.Scatter3d(
                x=jaringan_alur_dem["alur_kecil_lon"],
                y=jaringan_alur_dem["alur_kecil_lat"],
                z=z_ak,
                mode="lines",
                line=dict(color="rgba(129, 212, 250, 0.78)", width=1.8),
                name="💧 Anak Sungai Kecil / Alur Lembah"
            ))
        if jaringan_alur_dem["alur_besar_lon"]:
            z_ab = [z + 1.5 if z is not None else None for z in ambil_elevasi_murni(jaringan_alur_dem["alur_besar_lon"], jaringan_alur_dem["alur_besar_lat"])]
            fig3d.add_trace(go.Scatter3d(
                x=jaringan_alur_dem["alur_besar_lon"],
                y=jaringan_alur_dem["alur_besar_lat"],
                z=z_ab,
                mode="lines",
                line=dict(color="rgba(41, 182, 246, 0.94)", width=3.6),
                name="🌊 Sungai Utama (Priority-Flood + Spektral)"
            ))
        if jaringan_osm["sungai_osm_lon"]:
            z_so = [z + 1.6 if z is not None else None for z in ambil_elevasi_murni(jaringan_osm["sungai_osm_lon"], jaringan_osm["sungai_osm_lat"])]
            fig3d.add_trace(go.Scatter3d(
                x=jaringan_osm["sungai_osm_lon"],
                y=jaringan_osm["sungai_osm_lat"],
                z=z_so,
                mode="lines",
                line=dict(color="rgba(0, 229, 255, 0.90)", width=3.0),
                name="🌊 Sungai Terpetakan (OSM)"
            ))
        if sungai_up_lon:
            z_su = [z + 1.8 if z is not None else None for z in ambil_elevasi_murni(sungai_up_lon, sungai_up_lat)]
            fig3d.add_trace(go.Scatter3d(
                x=sungai_up_lon,
                y=sungai_up_lat,
                z=z_su,
                mode="lines",
                line=dict(color="rgba(0, 255, 255, 0.95)", width=4.0),
                name="🌊 Sungai DEMNAS / BIG Upload"
            ))

    if tampilkan_jalan:
        if jaringan_osm["jalan_lokal_lon"]:
            z_jl = [z + 2.0 if z is not None else None for z in ambil_elevasi_murni(jaringan_osm["jalan_lokal_lon"], jaringan_osm["jalan_lokal_lat"])]
            fig3d.add_trace(go.Scatter3d(
                x=jaringan_osm["jalan_lokal_lon"],
                y=jaringan_osm["jalan_lokal_lat"],
                z=z_jl,
                mode="lines",
                line=dict(color="#ffab40", width=2.5),
                name="🛤️ Jalan Lokal / Kebun / Setapak"
            ))
        if jaringan_osm["jalan_utama_lon"]:
            z_ju = [z + 2.5 if z is not None else None for z in ambil_elevasi_murni(jaringan_osm["jalan_utama_lon"], jaringan_osm["jalan_utama_lat"])]
            fig3d.add_trace(go.Scatter3d(
                x=jaringan_osm["jalan_utama_lon"],
                y=jaringan_osm["jalan_utama_lat"],
                z=z_ju,
                mode="lines",
                line=dict(color="#ffd600", width=4.5),
                name="🛣️ Jalan Utama / Kolektor"
            ))

    if has_float:
        fig3d.add_trace(go.Scatter3d(
            x=df_float["lon"], y=df_float["lat"], z=df_float["elev_z"],
            mode="markers+text",
            text=df_float["id"],
            textposition="bottom center",
            marker=dict(size=5, color="red", symbol="circle"),
            hovertext=df_float["litologi"] + " (" + df_float["kebulatan"] + ")",
            name="Sampel Float Lapangan"
        ))

        fig3d.add_trace(go.Scatter3d(
            x=df_outcrop["lon_target"], y=df_outcrop["lat_target"], z=df_outcrop["elev_z"] + 3.0,
            mode="markers+text",
            text=df_outcrop["kode_target"],
            textposition="top center",
            marker=dict(size=7, color="#00ff88", symbol="diamond", line=dict(color="black", width=1)),
            hovertext=df_outcrop["mineral_target"],
            name="🎯 Target Singkapan Primer"
        ))

        for idx_j, tr in enumerate(jalur_lacak):
            lz = [z + 4.0 for z in ambil_elevasi_murni(tr["lons"], tr["lats"])]
            fig3d.add_trace(go.Scatter3d(
                x=tr["lons"], y=tr["lats"], z=lz,
                mode="lines",
                line=dict(color="#ff00ff", width=5),
                name="Jalur Pelacakan Anomali",
                showlegend=(idx_j == 0)
            ))
    else:
        if not df_recon.empty:
            z_rec = ambil_elevasi_murni(df_recon["lon"], df_recon["lat"])
            fig3d.add_trace(go.Scatter3d(
                x=df_recon["lon"], y=df_recon["lat"], z=[z + 4.0 for z in z_rec],
                mode="markers+text",
                text=df_recon["kode_target"],
                textposition="top center",
                marker=dict(size=7, color="#00ff88", symbol="diamond"),
                hovertext=df_recon["potensi_mineral"],
                name="🎯 Target Singkapan (RECON)"
            ))
        if not df_trap.empty:
            z_trp = ambil_elevasi_murni(df_trap["lon"], df_trap["lat"])
            fig3d.add_trace(go.Scatter3d(
                x=df_trap["lon"], y=df_trap["lat"], z=[z + 3.0 for z in z_trp],
                mode="markers+text",
                text=df_trap["kode_target"],
                textposition="bottom center",
                marker=dict(size=6, color="#00e5ff", symbol="circle"),
                hovertext=df_trap["potensi_mineral"],
                name="🌊 Titik Jebakan Sungai (TRAP)"
            ))

    if titik_sorot_tabel is not None:
        z_base = titik_sorot_tabel["elev"]
        z_top  = z_base + max(45.0, float(np.ptp(dem_arr)) * 0.18)
        fig3d.add_trace(go.Scatter3d(
            x=[titik_sorot_tabel["lon"], titik_sorot_tabel["lon"]],
            y=[titik_sorot_tabel["lat"], titik_sorot_tabel["lat"]],
            z=[z_base, z_top],
            mode="lines+markers+text",
            text=["", f"⭐ {titik_sorot_tabel['kode']} ({z_base:.1f} mdpl)"],
            textposition="top center",
            textfont=dict(color="#ffd600", size=13),
            line=dict(color="#ffd600", width=7),
            marker=dict(size=[6, 13], color="#ffd600", symbol="diamond"),
            hovertext=titik_sorot_tabel["ket"],
            name=f"⭐ Terpilih di Tabel ({titik_sorot_tabel['kode']})"
        ))

    fig3d.update_layout(
        height=680,
        margin=dict(l=0, r=0, b=0, t=30),
        scene=dict(
            xaxis_title="Longitude",
            yaxis_title="Latitude",
            zaxis_title="Elevasi (mdpl)",
            aspectmode="manual",
            aspectratio=dict(x=1, y=1, z=0.25 * Z_EXAG)
        )
    )
    st.plotly_chart(fig3d, use_container_width=True)

    # 3. TABEL TARGET INTERAKTIF
    nama_file_aman = res["nama_proyek"].replace(" ", "_")
    if has_float:
        st.subheader("🎯 Hasil Analisis Mineral Target & Koordinat Singkapan Primer (Klik Baris untuk Sorot di Peta 2D & 3D)")
        kolom_tampil = [
            "kode_target", "sumber_float", "klaster", "kebulatan_float", "tipe_endapan", "mineral_target",
            "kronologi_lahan", "kontrol_struktur", "dasar_analisis",
            "lat_target", "lon_target", "elev_target", "jarak_hulu_m", "naik_elevasi_m", "skor_mpi"
        ]
        kolom_ada = [c for c in kolom_tampil if c in df_outcrop.columns]
        st.dataframe(
            df_outcrop[kolom_ada],
            use_container_width=True,
            on_select="rerun",
            selection_mode="single-row",
            key="tabel_target_outcrop"
        )

        with st.expander("📋 Lihat Data Input Sampel Float & Parameter Kebulatan Batu (Angularity)"):
            st.dataframe(
                df_float[["id", "klaster", "lat", "lon", "elev_dem", "litologi", "kebulatan", "bobot"]],
                use_container_width=True
            )

        df_dengan_foto = df_outcrop[df_outcrop["foto_b64"].notna()]
        if not df_dengan_foto.empty:
            st.subheader("📷 Hasil Analisis Visual Foto Sampel Float")
            cols_foto = st.columns(min(4, len(df_dengan_foto)))
            for idx_f, (_, r_f) in enumerate(df_dengan_foto.iterrows()):
                with cols_foto[idx_f % len(cols_foto)]:
                    st.image(r_f["foto_b64"], caption=f"{r_f['sumber_float']} ➡️ {r_f['kode_target']}", use_container_width=True)
                    st.markdown(f"**Potensi:** {r_f['mineral_target']}")
                    st.caption(f"Kronologi: {r_f['kronologi_lahan']} | Elevasi: {r_f['elev_target']} mdpl")
    else:
        st.subheader("🧭 Panduan Titik Survei Awal (Klik Baris untuk Sorot di Peta 2D & 3D)")
        st.dataframe(
            df_all_targets[[
                "kode_target", "klaster_zona", "jenis_titik", "lat", "lon", "elevasi_mdpl",
                "skor_mpi", "kontrol_struktur", "kronologi_lahan", "litologi_lokal", "tipe_endapan", "potensi_mineral"
            ]],
            use_container_width=True,
            on_select="rerun",
            selection_mode="single-row",
            key="tabel_target_recon"
        )

    # 4. HASIL PETA GEOLOGI OTOMATIS & SEJARAH STRUKTUR BUMI
    st.subheader("🪨 Peta Geologi Otomatis (ESDM & Multi-Satelit) & Sejarah Tektonik")
    st.dataframe(df_geologi_auto, use_container_width=True)

    df_sejarah_sintesis = pd.DataFrame([
        {
            "Fase Evolusi Geologi": "1. Pra-Mineralisasi (Batuan Dasar Tua)",
            "Indikator Satelit & Morfometri": f"Dislokasi lembah dalam & pelapukan lanjut ({persen_batuan_tua:.1f}% area terbuka)",
            "Implikasi Eksplorasi Emas": "Bertindak sebagai batuan samping (host rock) tempat jalur fluida naik; singkapan urat segar tersingkap di tebing erosi."
        },
        {
            "Fase Evolusi Geologi": "2. Sin-Mineralisasi (Intrusi & Sesar Utama Orde-1)",
            "Indikator Satelit & Morfometri": f"Kelurusan struktur makro & kontak Mafik ({persen_mafik:.0f}%) vs Silisik ({persen_silisik:.0f}%)",
            "Implikasi Eksplorasi Emas": "Jalur utama (feeder fault) naiknya larutan hidrotermal pembawa emas–tembaga dari magma intrusif."
        },
        {
            "Fase Evolusi Geologi": "3. Bukaan Urat & Reaktivasi (Rekahan Orde-2)",
            "Indikator Satelit & Morfometri": f"Simpul perpotongan sesar sekunder ({persen_simpul_sesar:.1f}% area) + anomali silika/gossan",
            "Implikasi Eksplorasi Emas": "Zona dilatasi (dilational jog) tempat pengendapan urat kuarsa & sulfida berkadar tinggi (prioritas trenching/bor)."
        },
        {
            "Fase Evolusi Geologi": "4. Pasca-Mineralisasi (Batuan Penutup Muda & Aluvial)",
            "Indikator Satelit & Morfometri": f"Punggungan/dataran muda mulus ({100.0 - persen_batuan_tua:.1f}% area) + alur SPI sungai",
            "Implikasi Eksplorasi Emas": "Menutupi urat primer di bawahnya; prospeksi difokuskan pada jendela erosi sungai & jebakan aluvial (TRAP)."
        }
    ])
    st.dataframe(df_sejarah_sintesis, use_container_width=True)

    col1, col2, col3, col4 = st.columns(4)
    with col1:
        st.download_button(
            label="⬇️ Download 13-Band GeoTIFF (ArcGIS/QGIS)",
            data=res["tif_bytes"],
            file_name=f"Prospeksi_Presisi10m_{nama_file_aman}.tif",
            mime="image/tiff",
            use_container_width=True
        )
    with col2:
        st.download_button(
            label="⬇️ Download Tabel Geologi & Struktur (.CSV)",
            data=df_geologi_auto.to_csv(index=False).encode("utf-8"),
            file_name=f"Peta_Geologi_Otomatis_{nama_file_aman}.csv",
            mime="text/csv",
            use_container_width=True
        )
    with col3:
        if has_float:
            st.download_button(
                label="⬇️ Download Titik Float (.GeoJSON)",
                data=gdf_float.to_json(),
                file_name=f"Titik_Float_{nama_file_aman}.geojson",
                mime="application/json",
                use_container_width=True
            )
    with col4:
        target_geojson = gdf_outcrop.to_json() if has_float else gdf_all_targets.to_json()
        label_btn = "🎯 Download Target Singkapan (.GeoJSON)" if has_float else "🧭 Download Target Survei (.GeoJSON)"
        st.download_button(
            label=label_btn,
            data=target_geojson,
            file_name=f"Target_Eksplorasi_{nama_file_aman}.geojson",
            mime="application/json",
            use_container_width=True
        )

    # 5. KESIMPULAN OTOMATIS & EKSPOR DOKUMEN WORD (.DOCX)
    st.divider()
    st.subheader("📑 Kesimpulan Otomatis & Laporan Evaluasi Potensi Blok (Word .DOCX)")

    hasil_laporan = buat_laporan_word_dan_sintesis(
        nama_proyek=res["nama_proyek"],
        area_km2=res["area_km2"],
        auto_scale=res["auto_scale"],
        dem_arr=dem_arr,
        mpi_arr=mpi_arr,
        lit_arr=lit_arr,
        iron_arr=iron_arr,
        clay_arr=clay_arr,
        silica_arr=silica_arr,
        struct_arr=struct_arr,
        history_arr=history_arr,
        soil_arr=soil_arr,
        spi_arr=spi_arr,
        df_geologi_auto=df_geologi_auto,
        df_float=df_float,
        df_outcrop=df_outcrop,
        df_recon=df_recon,
        df_trap=df_trap
    )

    if hasil_laporan["warna_status"] == "success":
        st.success(f"**HASIL PENILAIAN KELAYAKAN BLOK:** {hasil_laporan['status_blok']}")
    elif hasil_laporan["warna_status"] == "warning":
        st.warning(f"**HASIL PENILAIAN KELAYAKAN BLOK:** {hasil_laporan['status_blok']}")
    else:
        st.info(f"**HASIL PENILAIAN KELAYAKAN BLOK:** {hasil_laporan['status_blok']}")

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("MPI Rata-Rata / P90", f"{hasil_laporan['mpi_mean']:.3f} / {hasil_laporan['mpi_p90']:.3f}")
    k2.metric("Zona Anomali Tinggi (>0.65)", f"{hasil_laporan['luas_prioritas_tinggi']:.2f} km²")
    k3.metric("Alterasi Dominan Tapak", hasil_laporan["alterasi_utama"].split("(")[0].strip())
    k4.metric("Estimasi Tebal Saprolit", f"{hasil_laporan['rata_saprolit_m']:.1f} m")

    with st.container(border=True):
        st.markdown(hasil_laporan["teks_markdown"])

    st.download_button(
        label="📘 Download Laporan Kesimpulan & Analisis Lengkap (.DOCX / Word)",
        data=hasil_laporan["docx_bytes"],
        file_name=f"Laporan_Evaluasi_Prospeksi_{nama_file_aman}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
        use_container_width=True
    )
