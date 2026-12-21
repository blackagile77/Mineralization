import streamlit as st
import ee
import numpy as np
import pandas as pd
import geopandas as gpd
from shapely.geometry import Point, LineString
import rasterio
import openpyxl
from PIL import Image
import os, zipfile, tempfile, urllib.request, urllib.parse, json, io, base64, heapq
from vision_ai import standarisasi_kebulatan

AZ1, AZ2, JARAK_HULU = 135.0, 202.5, 200
W_IRON, W_CLAY, W_SILICA, W_STRUCT = 0.16, 0.16, 0.11, 0.15
W_HISTORY, W_DEFORM, W_SOIL, W_KONTAK, W_PROX = 0.12, 0.08, 0.08, 0.07, 0.07

RADIUS_KEBULATAN_M = {
    "Angular": 120.0,
    "Sub-Angular": 220.0,
    "Sub-Rounded": 350.0,
    "Rounded": 500.0
}

class ProyeksiPenampang:
    def __init__(self, m_lon, mean_x, half_span, max_sumbu):
        self.m_lon = float(m_lon)
        self.mean_x = float(mean_x)
        self.half_span = float(half_span)
        self.max_sumbu = float(max_sumbu)

    def __call__(self, lat_pt, lon_pt):
        return float(np.clip((float(lon_pt) * self.m_lon - self.mean_x) + self.half_span, 0.0, self.max_sumbu))

@st.cache_data
def muat_data_float_default():
    return pd.DataFrame([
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
    ])

def koneksi_gee(proj_id):
    if "gee_service_account" in st.secrets:
        creds_dict = dict(st.secrets["gee_service_account"])
        credentials = ee.ServiceAccountCredentials(creds_dict["client_email"], key_data=json.dumps(creds_dict))
        ee.Initialize(credentials=credentials, project=creds_dict["project_id"])
    else:
        ee.Initialize(project=proj_id.strip())

def haluskan_poliline_koordinat(lons, lats, iterasi=3):
    if len(lons) < 3:
        return lons, lats
    xs_arr, ys_arr = np.array(lons, dtype=float), np.array(lats, dtype=float)
    for _ in range(iterasi):
        if len(xs_arr) < 3:
            break
        new_x, new_y = [xs_arr[0]], [ys_arr[0]]
        for i in range(len(xs_arr) - 1):
            p0x, p0y, p1x, p1y = xs_arr[i], ys_arr[i], xs_arr[i + 1], ys_arr[i + 1]
            new_x.extend([0.75 * p0x + 0.25 * p1x, 0.25 * p0x + 0.75 * p1x])
            new_y.extend([0.75 * p0y + 0.25 * p1y, 0.25 * p0y + 0.75 * p1y])
        new_x.append(xs_arr[-1]); new_y.append(ys_arr[-1])
        xs_arr, ys_arr = np.array(new_x), np.array(new_y)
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
            shps = [os.path.join(r, f) for r, _, fs in os.walk(tmp_s) for f in fs if f.lower().endswith(".shp") and not f.startswith("._")]
            if not shps:
                return [], []
            gdf_s = gpd.read_file(shps[0]).to_crs("EPSG:4326")
        else:
            gdf_s = gpd.read_file(file_sungai).to_crs("EPSG:4326")
        s_lon, s_lat = [], []
        for geom in gdf_s.geometry:
            if geom is None or geom.is_empty:
                continue
            for g in (list(geom.geoms) if hasattr(geom, "geoms") else [geom]):
                if hasattr(g, "coords"):
                    pts = list(g.coords)
                    s_lon.extend([p[0] for p in pts] + [None])
                    s_lat.extend([p[1] for p in pts] + [None])
        return s_lon, s_lat
    except Exception:
        return [], []

def ambil_jaringan_jalan_dan_sungai_osm(bounds):
    pad = 0.025
    query = f"""[out:json][timeout:18];(way["highway"]({bounds.bottom-pad},{bounds.left-pad},{bounds.top+pad},{bounds.right+pad});way["waterway"]({bounds.bottom-pad},{bounds.left-pad},{bounds.top+pad},{bounds.right+pad}););out geom;"""
    ju_lon, ju_lat, jl_lon, jl_lat, so_lon, so_lat = [], [], [], [], [], []
    kelas_utama = {"motorway", "trunk", "primary", "secondary", "tertiary", "primary_link", "secondary_link", "tertiary_link"}
    for url_ep in ["https://overpass-api.de/api/interpreter", "https://overpass.kumi.systems/api/interpreter"]:
        try:
            req = urllib.request.Request(url_ep, data=urllib.parse.urlencode({"data": query}).encode("utf-8"), headers={"User-Agent": "GeoProspeksiApp/1.0"})
            with urllib.request.urlopen(req, timeout=15) as resp:
                for el in json.loads(resp.read().decode("utf-8")).get("elements", []):
                    tags = el.get("tags", {})
                    geom = el.get("geometry", [])
                    if len(geom) < 2:
                        continue
                    lons, lats = [pt["lon"] for pt in geom], [pt["lat"] for pt in geom]
                    if "highway" in tags:
                        if str(tags.get("highway", "")).lower() in kelas_utama:
                            ju_lon.extend(lons + [None]); ju_lat.extend(lats + [None])
                        else:
                            jl_lon.extend(lons + [None]); jl_lat.extend(lats + [None])
                    elif "waterway" in tags:
                        sl, sla = haluskan_poliline_koordinat(lons, lats, 2)
                        so_lon.extend(sl + [None]); so_lat.extend(sla + [None])
                break
        except Exception:
            continue
    return {"jalan_utama_lon": ju_lon, "jalan_utama_lat": ju_lat, "jalan_lokal_lon": jl_lon, "jalan_lokal_lat": jl_lat, "sungai_osm_lon": so_lon, "sungai_osm_lat": so_lat}

def priority_flood_fill(dem_in):
    rows, cols = dem_in.shape
    filled = np.full((rows, cols), np.inf, dtype=np.float64)
    visited = np.zeros((rows, cols), dtype=bool)
    pq = []
    for r in range(rows):
        for c in (0, cols - 1):
            filled[r, c] = dem_in[r, c]; visited[r, c] = True; heapq.heappush(pq, (filled[r, c], r, c))
    for c in range(1, cols - 1):
        for r in (0, rows - 1):
            filled[r, c] = dem_in[r, c]; visited[r, c] = True; heapq.heappush(pq, (filled[r, c], r, c))
    dirs = [(-1,-1),(-1,0),(-1,1),(0,-1),(0,1),(1,-1),(1,0),(1,1)]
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

def ekstrak_alur_sungai_dem_halus(dem_arr, water_arr, transform):
    rows, cols = dem_arr.shape
    if rows < 12 or cols < 12:
        return {"alur_besar_lon": [], "alur_besar_lat": [], "alur_kecil_lon": [], "alur_kecil_lat": []}
    water_clean = np.nan_to_num(water_arr.astype(np.float64), nan=0.0)
    dem_smooth = dem_arr.astype(np.float64).copy()
    for _ in range(2):
        p = np.pad(dem_smooth, 1, mode="edge")
        dem_smooth = (p[:-2,:-2]+p[:-2,1:-1]+p[:-2,2:]+p[1:-1,:-2]+p[1:-1,1:-1]*2.0+p[1:-1,2:]+p[2:,:-2]+p[2:,1:-1]+p[2:,2:]) / 10.0
    dem_filled = priority_flood_fill(dem_smooth - (water_clean * 14.0))

    next_r = np.full((rows, cols), -1, dtype=np.int32)
    next_c = np.full((rows, cols), -1, dtype=np.int32)
    dirs = [(-1,-1,1.414),(-1,0,1.0),(-1,1,1.414),(0,-1,1.0),(0,1,1.0),(1,-1,1.414),(1,0,1.0),(1,1,1.414)]
    for r in range(1, rows - 1):
        for c in range(1, cols - 1):
            z0, best_s, br, bc = dem_filled[r, c], 0.0, -1, -1
            for dr, dc, dw in dirs:
                slp = (z0 - dem_filled[r + dr, c + dc]) / dw
                if slp > best_s:
                    best_s, br, bc = slp, r + dr, c + dc
            next_r[r, c], next_c[r, c] = br, bc

    acc = np.ones((rows, cols), dtype=np.float32) + (water_clean.astype(np.float32) * 3.0)
    for idx_flat in np.argsort(dem_filled.ravel())[::-1]:
        r, c = idx_flat // cols, idx_flat % cols
        nr, nc = next_r[r, c], next_c[r, c]
        if nr >= 0 and nc >= 0:
            acc[nr, nc] += acc[r, c]

    ambang_kecil = max(65.0, rows * cols * 0.0022)
    ambang_besar = max(420.0, rows * cols * 0.015)
    in_deg = np.zeros((rows, cols), dtype=np.int32)
    for r in range(1, rows - 1):
        for c in range(1, cols - 1):
            if acc[r, c] >= ambang_kecil:
                nr, nc = next_r[r, c], next_c[r, c]
                if nr >= 0 and nc >= 0 and acc[nr, nc] >= ambang_kecil:
                    in_deg[nr, nc] += 1

    ab_lon, ab_lat, ak_lon, ak_lat, visited_edge = [], [], [], [], set()
    nodes = [(acc[r, c], r, c) for r in range(1, rows - 1) for c in range(1, cols - 1) if acc[r, c] >= ambang_kecil and (in_deg[r, c] == 0 or in_deg[r, c] >= 2)]
    nodes.sort(key=lambda x: x[0])

    for _, sr, sc in nodes:
        cr, cc = sr, sc
        slons, slats, sacc = [], [], []
        while 0 <= cr < rows and 0 <= cc < cols and acc[cr, cc] >= ambang_kecil:
            slons.append(float(transform.c + cc * transform.a))
            slats.append(float(transform.f + cr * transform.e))
            sacc.append(float(acc[cr, cc]))
            nr, nc = next_r[cr, cc], next_c[cr, cc]
            if nr < 0 or nc < 0 or (cr, cc, nr, nc) in visited_edge:
                break
            visited_edge.add((cr, cc, nr, nc))
            cr, cc = nr, nc
            if in_deg[cr, cc] >= 2:
                slons.append(float(transform.c + cc * transform.a))
                slats.append(float(transform.f + cr * transform.e))
                sacc.append(float(acc[cr, cc]))
                break
        if len(slons) >= 5:
            sml, smla = haluskan_poliline_koordinat(slons, slats, 3)
            if float(np.percentile(sacc, 75)) >= ambang_besar:
                ab_lon.extend(sml + [None]); ab_lat.extend(smla + [None])
            else:
                ak_lon.extend(sml + [None]); ak_lat.extend(smla + [None])
    return {"alur_besar_lon": ab_lon, "alur_besar_lat": ab_lat, "alur_kecil_lon": ak_lon, "alur_kecil_lat": ak_lat}

def analisis_visual_foto_batuan(pil_img):
    arr = np.asarray(pil_img.convert("RGB").resize((160, 160)), dtype=np.float32) / 255.0
    core = arr[32:128, 32:128, :]
    R, G, B = core[:, :, 0], core[:, :, 1], core[:, :, 2]
    bright = (R + G + B) / 3.0
    max_c, min_c = np.maximum(np.maximum(R, G), B), np.minimum(np.minimum(R, G), B)
    sat = np.where(max_c > 0, (max_c - min_c) / np.maximum(max_c, 1e-5), 0)
    return {
        "vis_gossan": float(np.mean((R > G * 1.15) & (G > B * 1.05) & (sat > 0.18))),
        "vis_quartz": float(np.mean((bright > 0.62) & (sat < 0.22))),
        "vis_sulfide": float(np.mean((R > 0.50) & (G > 0.42) & (B < G * 0.72) & (sat > 0.25))),
        "vis_cu_chl": float(np.mean((G > R * 1.08) & (G > B * 1.05) & (sat > 0.15)))
    }

def ekstrak_excel_dengan_gambar(file_bytes):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active
    rows_val = list(ws.iter_rows(values_only=True))
    if not rows_val:
        return pd.DataFrame()
    headers = [str(h).strip().lower() if h is not None else f"col_{i}" for i, h in enumerate(rows_val[0])]
    data_rows, row_nums = [], []
    for r_idx, r_vals in enumerate(rows_val[1:], start=2):
        if any(v is not None for v in r_vals):
            data_rows.append(dict(zip(headers, r_vals)))
            row_nums.append(r_idx)
    df = pd.DataFrame(data_rows)
    gambar_baris = {}
    for img in getattr(ws, "_images", []):
        try:
            gambar_baris[img.anchor._from.row + 1] = Image.open(io.BytesIO(img._data()))
        except Exception:
            continue
    b64_list, vis_list = [], []
    for rn in row_nums:
        if rn in gambar_baris:
            vis_list.append(analisis_visual_foto_batuan(gambar_baris[rn]))
            th = gambar_baris[rn].convert("RGB")
            th.thumbnail((320, 320))
            buf = io.BytesIO()
            th.save(buf, format="JPEG", quality=88)
            b64_list.append("data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode("utf-8"))
        else:
            b64_list.append(None)
            vis_list.append({"vis_gossan": 0.0, "vis_quartz": 0.0, "vis_sulfide": 0.0, "vis_cu_chl": 0.0})
    df["foto_b64"] = b64_list
    return pd.concat([df.reset_index(drop=True), pd.DataFrame(vis_list).reset_index(drop=True)], axis=1)

def klasterisasi_spasial_otomatis(df, jarak_deg=0.0045):
    labels, centers = [], []
    for _, r in df.iterrows():
        lat, lon = float(r["lat"]), float(r["lon"])
        assigned = next((i for i, (cl, clo) in enumerate(centers) if np.hypot(lat - cl, lon - clo) <= jarak_deg), None)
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
            df = st.session_state["paket_data_tabs"].get("1_Data_Float", pd.DataFrame()).copy()
            foto_map = st.session_state.get("paket_foto_map", {})
            if df.empty:
                return pd.DataFrame(), gpd.GeoDataFrame()
            vis_list = [analisis_visual_foto_batuan(foto_map[str(r.get("foto_makro", "")).strip().lower()]["pil"]) if str(r.get("foto_makro", "")).strip().lower() in foto_map else {"vis_gossan": 0.0, "vis_quartz": 0.0, "vis_sulfide": 0.0, "vis_cu_chl": 0.0} for _, r in df.iterrows()]
            df["foto_b64"] = None
            df = pd.concat([df.reset_index(drop=True), pd.DataFrame(vis_list).reset_index(drop=True)], axis=1)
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
        df["klaster"] = klasterisasi_spasial_otomatis(df) if ("klaster" not in df.columns or df["klaster"].dropna().empty) else df["klaster"].fillna(pd.Series(klasterisasi_spasial_otomatis(df)))
        df["litologi"] = df["litologi"].fillna("Sampel Lapangan") if "litologi" in df.columns else "Sampel Lapangan"
        kolom_keb = next((c for c in ["kebulatan", "angularity", "bentuk", "roundness"] if c in df.columns), None)
        df["kebulatan"] = [standarisasi_kebulatan(v, l) for v, l in zip(df[kolom_keb], df["litologi"])] if kolom_keb else [standarisasi_kebulatan(None, l) for l in df["litologi"]]
        df["bobot"] = pd.to_numeric(df["bobot"], errors="coerce").fillna(1.0) if "bobot" in df.columns else 1.0
        return df, gpd.GeoDataFrame(df.drop(columns=["foto_b64"], errors="ignore"), geometry=gpd.points_from_xy(df["lon"], df["lat"]), crs="EPSG:4326")

    df = muat_data_float_default()
    df["foto_b64"] = None
    df["vis_gossan"] = df["vis_quartz"] = df["vis_sulfide"] = df["vis_cu_chl"] = 0.0
    return df, gpd.GeoDataFrame(df.drop(columns=["foto_b64"], errors="ignore"), geometry=gpd.points_from_xy(df.lon, df.lat), crs="EPSG:4326")

def ambil_geologi_otomatis_esdm_dan_satelit(bounds, area_km2, lit_arr, clay_arr, silica_arr, spi_arr, history_arr):
    geo_grid = np.where(lit_arr == 1, 1, 2)
    geo_grid = np.where((clay_arr > 0.62) | (silica_arr > 0.65), 3, geo_grid)
    geo_grid = np.where((spi_arr > 0.72) & (history_arr < 0.45), 4, geo_grid)
    daftar = [
        (1, "Satuan Batuan Intrusif Mafik–Intermediet (Diorit / Granodiorit)", "Tersier (Miosen–Pliosen)", "Batuan pembawa utama (host rock) intrusi pembentuk urat emas–tembaga"),
        (2, "Satuan Batuan Vulkanik Silisik & Piroklastik (Dasit / Tuf)", "Pliosen–Plistosen", "Batuan tudung vulkanik; kaya silika dan rekahan epitermal"),
        (3, "Zona Alterasi Hidrotermal (Argilik – Silisifikasi – Gossan)", "Sin-Mineralisasi", "Zona ubahan larutan hidrotermal (prioritas utama singkapan & bor)"),
        (4, "Endapan Aluvial & Koluvial Lembah Sungai", "Kuarter (Holosen)", "Material rombakan erosi hulu; zona akumulasi float & emas aluvial")
    ]
    rows = [{"Sumber Data": "Multi-Satelit (Sentinel-2 + Landsat 1984–2026 + DEM)", "Satuan / Formasi Batuan": n, "Umur / Simbol": u, "Proporsi Area": f"{np.mean(geo_grid==k)*100:.1f} % ({np.mean(geo_grid==k)*area_km2:.2f} km²)", "Peran Geologi & Mineralisasi": p} for k, n, u, p in daftar]
    return geo_grid, pd.DataFrame(rows)

def prediksi_mineral_target(row_float, skor_mpi, skor_gossan, skor_clay, skor_silica, skor_struct, skor_hist, satuan_batuan):
    teks = str(row_float.get("litologi", "")).lower()
    if row_float.get("vis_cu_chl", 0) > 0.18 or "malakit" in teks or "kalkopirit" in teks:
        tipe, min_t = "Porfiri / Skarn (Cu-Au)", "Emas (Au) - Tembaga (Kalkopirit, Malakit, Pirit)"
    elif row_float.get("vis_gossan", 0) > 0.25 or "gossan" in teks or "hematit" in teks:
        tipe, min_t = "Zona Oksidasi Sulfida / Iron Cap (Au)", "Emas Bebas (Free Gold) Terasosiasi Gossan Hematit-Limonit"
    elif row_float.get("vis_quartz", 0) > 0.28 or skor_silica > 0.65 or "kuarsa" in teks or "quartz" in teks:
        tipe, min_t = "Epitermal Sulfidasi Rendah / Urat Silika (Au-Ag)", "Emas (Au) - Perak (Elektrum) dalam Urat Kuarsa & Pirit"
    else:
        tipe, min_t = "Mineralisasi Terkontrol Struktur / Intrusi (Au)", "Emas Primer (Au) pada Perpotongan Sesar & Rekahan Kuarsa"
    kron = "Batuan Dasar Tua Terdislokasi (Terbuka)" if skor_hist >= 0.52 else "Zona Transisi / Batuan Penutup Muda"
    return tipe, min_t, kron, "Multi-Sensor Satelit + Lapangan"

def buat_proyeksi_hulu(gdf, azimuth_deg, jarak_m=200):
    if gdf.empty:
        return gpd.GeoDataFrame(), gpd.GeoDataFrame()
    epsg_utm = gdf.estimate_utm_crs()
    gdf_utm = gdf.to_crs(epsg_utm)
    rad = np.radians(azimuth_deg)
    dx, dy = jarak_m * np.sin(rad), jarak_m * np.cos(rad)
    lines = [LineString([(pt.x, pt.y), (pt.x + dx, pt.y + dy)]) for pt in gdf_utm.geometry]
    targets = [Point(pt.x + dx, pt.y + dy) for pt in gdf_utm.geometry]
    return gpd.GeoDataFrame(gdf_utm[["id", "klaster"]], geometry=lines, crs=epsg_utm).to_crs("EPSG:4326"), gpd.GeoDataFrame(gdf_utm[["id", "klaster"]], geometry=targets, crs=epsg_utm).to_crs("EPSG:4326")

def deteksi_target_belum_survei(dem_arr, mpi_arr, iron_arr, clay_arr, silica_arr, struct_arr, hist_arr, spi_arr, lit_arr, transform, resolusi_m):
    rows, cols = dem_arr.shape
    min_px = max(4, int(350 / max(resolusi_m, 10)))
    skor_grid = mpi_arr.copy()
    skor_grid[:2, :] = skor_grid[-2:, :] = skor_grid[:, :2] = skor_grid[:, -2:] = -1
    recon_rows, terpakai = [], []
    for i in range(6):
        if float(np.max(skor_grid)) <= 0.1:
            break
        rb, cb = np.unravel_index(np.argmax(skor_grid), skor_grid.shape)
        terpakai.append((rb, cb))
        sat = "Mafik / Intrusif" if int(lit_arr[rb, cb]) == 1 else "Silisik / Vulkanik"
        tipe, min_t, kron, _ = prediksi_mineral_target({}, float(mpi_arr[rb, cb]), float(iron_arr[rb, cb]), float(clay_arr[rb, cb]), float(silica_arr[rb, cb]), float(struct_arr[rb, cb]), float(hist_arr[rb, cb]), sat)
        recon_rows.append({"kode_target": f"RECON-{i+1:02d}", "klaster_zona": f"Zona Prospek {i+1}", "jenis_titik": "Target Singkapan Satelit", "lat": round(float(transform.f + rb * transform.e), 6), "lon": round(float(transform.c + cb * transform.a), 6), "elevasi_mdpl": round(float(dem_arr[rb, cb]), 1), "skor_mpi": round(float(mpi_arr[rb, cb]), 3), "kontrol_struktur": round(float(struct_arr[rb, cb]), 3), "kronologi_lahan": kron, "litologi_lokal": sat, "tipe_endapan": tipe, "potensi_mineral": min_t})
        skor_grid[max(0, rb-min_px):min(rows, rb+min_px+1), max(0, cb-min_px):min(cols, cb+min_px+1)] = -1.0

    skor_trap = spi_arr * 0.80 + mpi_arr * 0.20
    skor_trap[:2, :] = skor_trap[-2:, :] = skor_trap[:, :2] = skor_trap[:, -2:] = -1
    for rr, cc in terpakai:
        skor_trap[max(0, rr-min_px):min(rows, rr+min_px+1), max(0, cc-min_px):min(cols, cc+min_px+1)] = -1.0
    trap_rows = []
    for j in range(4):
        if float(np.max(skor_trap)) <= 0.1:
            break
        rt, ct = np.unravel_index(np.argmax(skor_trap), skor_trap.shape)
        sat = "Mafik / Intrusif" if int(lit_arr[rt, ct]) == 1 else "Silisik / Vulkanik"
        trap_rows.append({"kode_target": f"TRAP-{j+1:02d}", "klaster_zona": f"Jebakan Sungai {j+1}", "jenis_titik": "Titik Jebakan Sungai & Panning", "lat": round(float(transform.f + rt * transform.e), 6), "lon": round(float(transform.c + ct * transform.a), 6), "elevasi_mdpl": round(float(dem_arr[rt, ct]), 1), "skor_mpi": round(float(mpi_arr[rt, ct]), 3), "kontrol_struktur": round(float(struct_arr[rt, ct]), 3), "kronologi_lahan": "Jalur Transportasi Aluvial", "litologi_lokal": sat, "tipe_endapan": "Endapan Aluvial / Rombakan Hulu", "potensi_mineral": "Jejak Float Kuarsa & Butiran Emas Dulang"})
        skor_trap[max(0, rt-min_px):min(rows, rt+min_px+1), max(0, ct-min_px):min(cols, ct+min_px+1)] = -1.0

    df_r, df_t = pd.DataFrame(recon_rows), pd.DataFrame(trap_rows)
    df_all = pd.concat([df_r, df_t], ignore_index=True)
    return df_r, df_t, df_all, gpd.GeoDataFrame(df_all, geometry=gpd.points_from_xy(df_all["lon"], df_all["lat"]), crs="EPSG:4326")

def lacak_singkapan_berbasis_data(df_float, dem_arr, mpi_arr, iron_arr, clay_arr, silica_arr, struct_arr, hist_arr, lit_arr, transform, resolusi_m):
    rows, cols = dem_arr.shape
    hasil, jalur = [], []
    for _, row in df_float.iterrows():
        keb = standarisasi_kebulatan(row.get("kebulatan"), row.get("litologi"))
        rad_m = RADIUS_KEBULATAN_M.get(keb, 220.0)
        rad_px = max(3, int(np.ceil(rad_m / max(resolusi_m, 10))))
        c0 = int(np.clip((row["lon"] - transform.c) / transform.a, 0, cols - 1))
        r0 = int(np.clip((row["lat"] - transform.f) / transform.e, 0, rows - 1))
        elev_awal = float(dem_arr[r0, c0])

        r_min, r_max = max(0, r0 - rad_px), min(rows, r0 + rad_px + 1)
        c_min, c_max = max(0, c0 - rad_px), min(cols, c0 + rad_px + 1)
        sub_skor = mpi_arr[r_min:r_max, c_min:c_max] * 0.55 + struct_arr[r_min:r_max, c_min:c_max] * 0.25 + iron_arr[r_min:r_max, c_min:c_max] * 0.20
        yy, xx = np.ogrid[r_min:r_max, c_min:c_max]
        sub_skor = np.where(np.hypot((xx - c0) * resolusi_m, (yy - r0) * resolusi_m) <= rad_m, sub_skor, -1.0)
        idx_max = np.unravel_index(np.argmax(sub_skor), sub_skor.shape)
        br, bc = r_min + idx_max[0], c_min + idx_max[1]

        tlon, tlat, telev = float(transform.c + bc * transform.a), float(transform.f + br * transform.e), float(dem_arr[br, bc])
        sm_lon, sm_lat = haluskan_poliline_koordinat([float(row["lon"]), (float(row["lon"]) + tlon) / 2, tlon], [float(row["lat"]), (float(row["lat"]) + tlat) / 2, tlat], 2)
        jalur.append({"id": row["id"], "klaster": row["klaster"], "lons": sm_lon, "lats": sm_lat})

        sat = "Mafik / Intrusif" if int(lit_arr[br, bc]) == 1 else "Silisik / Vulkanik"
        tipe, min_t, kron, bukti = prediksi_mineral_target(row, float(mpi_arr[br, bc]), float(iron_arr[br, bc]), float(clay_arr[br, bc]), float(silica_arr[br, bc]), float(struct_arr[br, bc]), float(hist_arr[br, bc]), sat)
        hasil.append({
            "sumber_float": row["id"], "klaster": row["klaster"], "kebulatan_float": f"{keb} (≤{int(rad_m)}m)",
            "lat_target": round(tlat, 6), "lon_target": round(tlon, 6), "elev_target": round(telev, 1),
            "jarak_hulu_m": round(float(np.hypot((bc - c0) * resolusi_m, (br - r0) * resolusi_m)), 0),
            "naik_elevasi_m": round(telev - elev_awal, 1), "skor_mpi": round(float(mpi_arr[br, bc]), 3),
            "kontrol_struktur": round(float(struct_arr[br, bc]), 3), "kronologi_lahan": kron,
            "litologi_target": sat, "tipe_endapan": tipe, "mineral_target": min_t, "dasar_analisis": bukti, "foto_b64": row.get("foto_b64")
        })
    df_out = pd.DataFrame(hasil).sort_values("skor_mpi", ascending=False).reset_index(drop=True)
    df_out["kode_target"] = [f"OUTCROP-{k+1:02d}" for k in range(len(df_out))]
    return df_out, gpd.GeoDataFrame(df_out.drop(columns=["foto_b64"], errors="ignore"), geometry=gpd.points_from_xy(df_out["lon_target"], df_out["lat_target"]), crs="EPSG:4326"), jalur

def _buat_koleksi_landsat_40tahun(aoi_geom):
    def prep_l57(img):
        qa = img.select("QA_PIXEL")
        mask = qa.bitwiseAnd(1 << 3).eq(0).And(qa.bitwiseAnd(1 << 4).eq(0))
        optical = img.select(["SR_B1", "SR_B2", "SR_B3", "SR_B4", "SR_B5", "SR_B7"]).multiply(0.0000275).add(-0.2)
        return optical.rename(["BLUE", "GREEN", "RED", "NIR", "SWIR1", "SWIR2"]).updateMask(mask)

    def prep_l89(img):
        qa = img.select("QA_PIXEL")
        mask = qa.bitwiseAnd(1 << 3).eq(0).And(qa.bitwiseAnd(1 << 4).eq(0))
        optical = img.select(["SR_B2", "SR_B3", "SR_B4", "SR_B5", "SR_B6", "SR_B7"]).multiply(0.0000275).add(-0.2)
        return optical.rename(["BLUE", "GREEN", "RED", "NIR", "SWIR1", "SWIR2"]).updateMask(mask)

    l5 = ee.ImageCollection("LANDSAT/LT05/C02/T1_L2").filterBounds(aoi_geom).filter(ee.Filter.lt("CLOUD_COVER", 50)).map(prep_l57)
    l7 = ee.ImageCollection("LANDSAT/LE07/C02/T1_L2").filterBounds(aoi_geom).filter(ee.Filter.lt("CLOUD_COVER", 50)).map(prep_l57)
    l8 = ee.ImageCollection("LANDSAT/LC08/C02/T1_L2").filterBounds(aoi_geom).filter(ee.Filter.lt("CLOUD_COVER", 50)).map(prep_l89)
    l9 = ee.ImageCollection("LANDSAT/LC09/C02/T1_L2").filterBounds(aoi_geom).filter(ee.Filter.lt("CLOUD_COVER", 50)).map(prep_l89)
    ls_merged = l5.merge(l7).merge(l8).merge(l9)
    fallback_ls = ee.Image.constant([0.05, 0.06, 0.05, 0.25, 0.15, 0.10]).rename(["BLUE", "GREEN", "RED", "NIR", "SWIR1", "SWIR2"]).clip(aoi_geom)
    return ee.Image(ee.Algorithms.If(ls_merged.size().gt(0), ls_merged.median().clip(aoi_geom), fallback_ls))

@st.cache_data(show_spinner=False)
def jalankan_pemodelan_gee(proj_id, geojson_str, mode_float_val, file_float_bytes, file_float_name, paket_tabs_serial, paket_foto_serial, file_sungai_bytes, file_sungai_name):
    koneksi_gee(proj_id)
    gdf_tapak = gpd.read_file(io.StringIO(geojson_str)).to_crs("EPSG:4326")
    geom_union = gdf_tapak.geometry.union_all()
    if geom_union.geom_type == "MultiPolygon":
        aoi_geom = ee.Geometry.MultiPolygon([[[[float(x), float(y)] for x, y in p.exterior.coords]] for p in geom_union.geoms])
    else:
        aoi_geom = ee.Geometry.Polygon([[[float(x), float(y)] for x, y in geom_union.exterior.coords]])

    area_km2 = float(gdf_tapak.to_crs(gdf_tapak.estimate_utm_crs()).area.sum() / 1e6)
    auto_scale = 10 if area_km2 <= 30 else (15 if area_km2 <= 80 else 20)

    class DummyFile:
        def __init__(self, b, n): self._b, self.name = b, n
        def read(self): return self._b

    if paket_tabs_serial is not None: st.session_state["paket_data_tabs"] = paket_tabs_serial
    if paket_foto_serial is not None: st.session_state["paket_foto_map"] = paket_foto_serial
    df_float, gdf_float = proses_input_float(mode_float_val, DummyFile(file_float_bytes, file_float_name) if file_float_bytes else None)

    if not gdf_float.empty:
        gdf_h1, gdf_t1 = buat_proyeksi_hulu(gdf_float, AZ1, JARAK_HULU)
        gdf_h2, gdf_t2 = buat_proyeksi_hulu(gdf_float, AZ2, JARAK_HULU)
        feats = [ee.Feature(ee.Geometry.Point([float(r["lon"]), float(r["lat"])]).buffer(RADIUS_KEBULATAN_M.get(standarisasi_kebulatan(r.get("kebulatan"), r.get("litologi")), 220.0)), {"bobot": float(r["bobot"])}) for _, r in gdf_float.iterrows()]
        prox_raw = ee.FeatureCollection(feats).reduceToImage(["bobot"], ee.Reducer.sum()).unmask(0).clip(aoi_geom)
        w_i, w_c, w_s, w_st, w_h, w_d, w_so, w_k, w_p = W_IRON, W_CLAY, W_SILICA, W_STRUCT, W_HISTORY, W_DEFORM, W_SOIL, W_KONTAK, W_PROX
    else:
        gdf_h1 = gdf_t1 = gdf_h2 = gdf_t2 = gpd.GeoDataFrame()
        prox_raw = ee.Image.constant(0).rename("prox").clip(aoi_geom)
        fk = 1.0 / (1.0 - W_PROX)
        w_i, w_c, w_s, w_st, w_h, w_d, w_so, w_k, w_p = W_IRON*fk, W_CLAY*fk, W_SILICA*fk, W_STRUCT*fk, W_HISTORY*fk, W_DEFORM*fk, W_SOIL*fk, W_KONTAK*fk, 0.0

    def norm_p(img, bname):
        stats = img.reduceRegion(reducer=ee.Reducer.percentile([2, 98]), geometry=aoi_geom, scale=max(auto_scale * 2, 20), maxPixels=1e8, bestEffort=True)
        raw_p2 = stats.get(f"{bname}_p2")
        raw_p98 = stats.get(f"{bname}_p98")
        p2 = ee.Number(ee.Algorithms.If(raw_p2, raw_p2, 0))
        p98 = ee.Number(ee.Algorithms.If(raw_p98, raw_p98, 1))
        return img.unmask(p2).subtract(p2).divide(p98.subtract(p2).max(1e-6)).clamp(0, 1).rename(bname)

    def mask_s2(image):
        scl = image.select("SCL")
        return image.updateMask(scl.neq(3).And(scl.neq(8)).And(scl.neq(9)).And(scl.neq(10)).And(scl.neq(11))).divide(10000)

    s2_col = (ee.ImageCollection("COPERNICUS/S2_SR_HARMONIZED")
              .filterBounds(aoi_geom)
              .filter(ee.Filter.lt("CLOUDY_PIXEL_PERCENTAGE", 45))
              .map(mask_s2))
    s2 = ee.Image(ee.Algorithms.If(s2_col.size().gt(0), s2_col.median().clip(aoi_geom), ee.Image.constant([0.05,0.06,0.05,0.25,0.15,0.10]).rename(["B2","B3","B4","B8","B11","B12"]).clip(aoi_geom)))
    veg_f = ee.Image.constant(1).subtract(s2.normalizedDifference(["B8", "B4"]).clamp(0.2, 0.9).subtract(0.2).divide(0.7).multiply(0.45))
    water_prob = s2.normalizedDifference(["B3", "B11"]).max(s2.normalizedDifference(["B3", "B8"])).subtract(0.02).divide(0.35).clamp(0, 1).rename("water_prob")

    ls_40th = _buat_koleksi_landsat_40tahun(aoi_geom)
    ls_bare_idx = norm_p(ls_40th.select("SWIR1").divide(ls_40th.select("NIR").max(0.01)).rename("ls_bare"), "ls_bare")

    iron_idx = norm_p(s2.select("B4").divide(s2.select("B2").max(0.001)).multiply(veg_f).rename("iron"), "iron")
    clay_idx = norm_p(s2.select("B11").divide(s2.select("B12").max(0.001)).multiply(veg_f).rename("clay"), "clay")
    silica_idx = norm_p(s2.select("B11").divide(s2.select("B8").max(0.01)).rename("silica"), "silica")

    dem = ee.ImageCollection("COPERNICUS/DEM/GLO30").filterBounds(aoi_geom).select("DEM").mosaic().clip(aoi_geom).rename("dem")
    slope_rad = ee.Terrain.slope(dem).max(0.5).multiply(np.pi / 180.0)
    merit_acc = ee.Image("MERIT/Hydro/v1_0_1").select("upa").clip(aoi_geom).unmask(0.01)
    spi = norm_p(merit_acc.add(0.01).log().multiply(slope_rad.tan().add(0.001).log()).rename("spi"), "spi")

    s1 = (ee.ImageCollection("COPERNICUS/S1_GRD")
          .filterBounds(aoi_geom)
          .filter(ee.Filter.eq("instrumentMode", "IW"))
          .filter(ee.Filter.listContains("transmitterReceiverPolarisation", "VV"))
          .select(["VV"])
          .median()
          .clip(aoi_geom)
          .unmask(0))
    vv_grad = s1.select("VV").focalMean(1.5, "circle", "pixels").gradient()
    struct_all = norm_p(vv_grad.select("x").hypot(vv_grad.select("y")).focalMax(30, "circle", "meters").rename("struct"), "struct")
    deform_idx = norm_p(dem.subtract(dem.focalMean(150, "circle", "meters")).abs().rename("deform"), "deform")

    soil_clay = ee.Image("projects/soilgrids-isric/clay_mean").select("clay_15-30cm_mean").clip(aoi_geom).unmask(250)
    soil_bdod = ee.Image("projects/soilgrids-isric/bdod_mean").select("bdod_15-30cm_mean").clip(aoi_geom).unmask(130)
    soil_idx = norm_p(soil_clay, "clay_15-30cm_mean").rename("soil")
    history_idx = norm_p(dem, "dem").multiply(0.45).add(norm_p(soil_bdod, "bdod_15-30cm_mean").multiply(0.35)).add(ls_bare_idx.multiply(0.20)).rename("history")

    litologi = iron_idx.gt(silica_idx).add(1).rename("litologi")
    kontak_zona = litologi.focalMax(30, "circle", "meters").neq(litologi.focalMin(30, "circle", "meters")).rename("kontak")
    prox_norm = norm_p(prox_raw.rename("prox"), "prox") if not gdf_float.empty else prox_raw

    mpi = (iron_idx.multiply(w_i).add(clay_idx.multiply(w_c)).add(silica_idx.multiply(w_s))
           .add(struct_all.multiply(w_st)).add(history_idx.multiply(w_h)).add(deform_idx.multiply(w_d))
           .add(soil_idx.multiply(w_so)).add(kontak_zona.multiply(w_k)).add(prox_norm.multiply(w_p)).rename("mpi"))

    stack = ee.Image.cat([dem, mpi, iron_idx, clay_idx, silica_idx, struct_all, history_idx, deform_idx, soil_idx, spi, litologi, water_prob]).toFloat()
    tif_path = os.path.join(tempfile.mkdtemp(), "stack_10m.tif")

    ekspor_ok, err_msg = False, ""
    for sk in [auto_scale, auto_scale * 1.5, auto_scale * 2.0, 30]:
        try:
            url_dl = stack.getDownloadURL({"scale": sk, "crs": "EPSG:4326", "region": aoi_geom.bounds(1), "format": "GEO_TIFF"})
            urllib.request.urlretrieve(url_dl, tif_path)
            if os.path.exists(tif_path) and os.path.getsize(tif_path) > 1024:
                auto_scale = int(round(sk))
                ekspor_ok = True
                break
        except Exception as e:
            err_msg = str(e)
    if not ekspor_ok:
        raise RuntimeError(f"Gagal mengunduh GeoTIFF dari GEE: {err_msg}")

    with rasterio.open(tif_path) as src:
        dem_arr, mpi_arr, iron_arr, clay_arr, silica_arr, struct_arr, history_arr, deform_arr, soil_arr, spi_arr, lit_arr, water_arr = [src.read(i) for i in range(1, 13)]
        bounds, transform = src.bounds, src.transform

    geo_grid, df_geologi_auto = ambil_geologi_otomatis_esdm_dan_satelit(bounds, area_km2, lit_arr, clay_arr, silica_arr, spi_arr, history_arr)
    jaringan_alur_dem = ekstrak_alur_sungai_dem_halus(dem_arr, water_arr, transform)
    jaringan_osm = ambil_jaringan_jalan_dan_sungai_osm(bounds)
    s_up_lon, s_up_lat = baca_sungai_upload(DummyFile(file_sungai_bytes, file_sungai_name) if file_sungai_bytes else None)
    jaringan_osm["sungai_up_lon"], jaringan_osm["sungai_up_lat"] = s_up_lon, s_up_lat

    rows_d, cols_d = dem_arr.shape
    if not gdf_float.empty:
        df_float["elev_dem"] = [round(float(dem_arr[int(np.clip((r["lat"]-transform.f)/transform.e,0,rows_d-1)), int(np.clip((r["lon"]-transform.c)/transform.a,0,cols_d-1))]), 1) for _, r in df_float.iterrows()]
        df_outcrop, gdf_outcrop, jalur_lacak = lacak_singkapan_berbasis_data(df_float, dem_arr, mpi_arr, iron_arr, clay_arr, silica_arr, struct_arr, history_arr, lit_arr, transform, auto_scale)
        df_recon = df_trap = pd.DataFrame()
    else:
        df_outcrop, gdf_outcrop, jalur_lacak = pd.DataFrame(), gpd.GeoDataFrame(), []
        df_recon, df_trap, _, _ = deteksi_target_belum_survei(dem_arr, mpi_arr, iron_arr, clay_arr, silica_arr, struct_arr, history_arr, spi_arr, lit_arr, transform, auto_scale)

    center_lat = (bounds.bottom + bounds.top) / 2.0
    m_lat, m_lon = 111132.0, 111320.0 * float(np.cos(np.radians(center_lat)))
    mean_x, mean_y = (bounds.left + bounds.right) / 2.0 * m_lon, center_lat * m_lat
    half_span = max((bounds.right - bounds.left) * m_lon * 0.45, 300.0)
    s_samples = np.linspace(-half_span, half_span, 180)
    sayatan_lons = np.clip((mean_x + s_samples) / m_lon, bounds.left, bounds.right)
    sayatan_lats = np.full_like(sayatan_lons, center_lat)

    c_line = np.clip(((sayatan_lons - transform.c) / transform.a).astype(int), 0, cols_d - 1)
    r_line = np.clip(((sayatan_lats - transform.f) / transform.e).astype(int), 0, rows_d - 1)
    profil_sumbu_m = s_samples + half_span
    profil_elev = dem_arr[r_line, c_line]
    batas_saprolit = profil_elev - (4.0 + soil_arr[r_line, c_line] * 12.0)
    estimasi_zona_bawah = batas_saprolit - (10.0 + mpi_arr[r_line, c_line] * 24.0)

    proyeksi_fn = ProyeksiPenampang(m_lon, mean_x, half_span, float(np.max(profil_sumbu_m)))

    return {
        "area_km2": area_km2, "auto_scale": auto_scale, "bounds": bounds,
        "dem": dem_arr, "mpi": mpi_arr, "geologi_otomatis": geo_grid, "df_geologi_auto": df_geologi_auto,
        "struktur_sejarah": struct_arr, "kronologi_lahan": history_arr, "tanah_saprolit": soil_arr,
        "perubahan_bumi": deform_arr, "silika": silica_arr, "gossan": iron_arr, "aluvial": spi_arr,
        "lit_arr": lit_arr, "df_float": df_float, "df_outcrop": df_outcrop, "jalur_lacak": jalur_lacak,
        "df_recon": df_recon, "df_trap": df_trap, "jaringan_alur_dem": jaringan_alur_dem, "jaringan_osm": jaringan_osm,
        "profil_sumbu_m": profil_sumbu_m, "profil_elev": profil_elev, "batas_saprolit": batas_saprolit,
        "estimasi_zona_bawah": estimasi_zona_bawah, "label_sumbu_x": "Jarak Lintasan Barat–Timur (meter)",
        "sayatan_lons": sayatan_lons, "sayatan_lats": sayatan_lats, "proyeksi_fn": proyeksi_fn
    }
