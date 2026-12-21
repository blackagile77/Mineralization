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
            "peran": "Kontrol magmatisme–vulkanisme pembentuk sistem epitermal sulfidasi rendah–tinggi."
        },
        {
            "kode": "TQpv / Qal",
            "nama": "Batuan Gunungapi Pinogu & Endapan Aluvial",
            "umur": "Pliosen Akhir – Kuarter",
            "litologi": "Aglomerat, tuf, lava andesit–basal muda, serta endapan lepas sungai/pantai.",
            "peran": "Batuan penutup muda dan zona akumulasi float serta emas aluvial."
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
    dem_smooth = dem_arr.astype(np.float64).copy()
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
        rows.append([
            nama_k,
            satuan_g,
            f"{prop * area_km2:.2f} km²",
            f"{prop * 100.0:.1f} %"
        ])
    return rows

def prediksi_mineral_target(row_float, skor_mpi, skor_gossan_sat, skor_clay_sat, skor_silica_sat, skor_struct_sat, skor_hist_sat, satuan_batuan):
    teks_lit = str(row_float.get("litologi", "")).lower()
    vg = float(row_float.get("vis_gossan", 0.0))
    vq = float(row_float.get("vis_quartz", 0.0))
    vs = float(row_float.get("vis_sulfide", 0.0))
    vc = float(row_float.get("vis_cu_chl", 0.0))
    ada_foto = (row_float.get("foto_b64") is not None) or bool(row_float.get("foto_makro"))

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
