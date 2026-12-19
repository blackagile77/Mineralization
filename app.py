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
import os, zipfile, tempfile, urllib.request, json, io, base64

st.set_page_config(page_title="3D Prospeksi Emas & Analisis Mineral", layout="wide")
st.title("⛏️ Pemodelan Prospeksi Emas 2D/3D, Pelacakan Singkapan & Identifikasi Mineral")
st.caption("Platform Evaluasi Eksplorasi Dinamis (Integrasi Satelit Multi-Sensor, DEM & Analisis Visual Sampel Float)")

@st.cache_data
def muat_data_float_default():
    data_float = [
        {"id": "DLP-1", "klaster": "Klaster 1 (Diorit)", "lat": 0.540902, "lon": 122.441890, "litologi": "Gossan - Kuarsa Limonitik", "bobot": 0.75},
        {"id": "DLP-2", "klaster": "Klaster 1 (Diorit)", "lat": 0.540784, "lon": 122.442004, "litologi": "Gossan / Iron Cap (Hematit)", "bobot": 0.85},
        {"id": "DLP-3", "klaster": "Klaster 1 (Diorit)", "lat": 0.540716, "lon": 122.442025, "litologi": "Gossan Argilik (Angular)", "bobot": 0.95},
        {"id": "DLP-4", "klaster": "Klaster 1 (Diorit)", "lat": 0.540646, "lon": 122.442069, "litologi": "Gossan Hematit-Magnetit (<100m)", "bobot": 1.00},
        {"id": "DLP-5", "klaster": "Klaster 1 (Diorit)", "lat": 0.540596, "lon": 122.442086, "litologi": "Gossan Vuggy Eks-Sulfida", "bobot": 0.95},
        {"id": "DLP-6", "klaster": "Klaster 1 (Diorit)", "lat": 0.540686, "lon": 122.442044, "litologi": "Quartz Vein Breccia", "bobot": 1.00},
        {"id": "DLP-1-A", "klaster": "Klaster 2 (Pinogu)", "lat": 0.525398, "lon": 122.424415, "litologi": "Milky Quartz Vein", "bobot": 0.80},
        {"id": "DLP-2-A", "klaster": "Klaster 2 (Pinogu)", "lat": 0.525199, "lon": 122.424814, "litologi": "Alterasi Silika Kuat", "bobot": 0.85},
        {"id": "DLP-3-A", "klaster": "Klaster 2 (Pinogu)", "lat": 0.524881, "lon": 122.424679, "litologi": "Vuggy Quartz Vein Epitermal", "bobot": 1.00},
        {"id": "DLP-4-A", "klaster": "Klaster 2 (Pinogu)", "lat": 0.524469, "lon": 122.424661, "litologi": "Oxidized Quartz Vein", "bobot": 0.95},
        {"id": "DLP-5-A", "klaster": "Klaster 2 (Pinogu)", "lat": 0.524444, "lon": 122.424795, "litologi": "Gossan Hematit-Limonitik", "bobot": 0.85},
    ]
    return pd.DataFrame(data_float)

PROJECT_ID_DEFAULT = "mineralization-518205"
BUFFER_M = 600
RESOLUSI_M = 30
AZ1, AZ2, JARAK_HULU = 135.0, 202.5, 200
W_IRON, W_CLAY, W_S1, W_KONTAK, W_PROX, W_NDMI = 0.22, 0.23, 0.15, 0.15, 0.15, 0.10
Z_EXAG = 1.8

with st.sidebar:
    st.header("📂 Data Proyek & Tampilan")
    nama_proyek = st.text_input("Nama Blok / Proyek", value="Blok Dulupi (Acuan Awal)")
    uploaded_zip = st.file_uploader("Upload Tapak_Proyek.zip (.shp)", type=["zip"])

    mode_float = st.radio(
        "Data Sampel Float:",
        ["Acuan Dulupi", "Upload File Float (.xlsx / .csv / .geojson)", "Tanpa Titik Float"]
    )
    uploaded_float = None
    if mode_float == "Upload File Float (.xlsx / .csv / .geojson)":
        uploaded_float = st.file_uploader(
            "Upload Titik Float (Excel .xlsx bergambar / .csv / .geojson)",
            type=["xlsx", "xls", "csv", "geojson", "json"]
        )

    st.divider()
    layer_pilihan = st.selectbox(
        "Layer Peta 2D & 3D",
        ["Mineral Prospectivity Index (MPI)", "Peta Sebaran Litologi Lokal (Mafik vs Silisik)", "Indeks Gossan (Iron Oxide)", "Jebakan Aluvial (SPI)"]
    )
    opasitas_2d = st.slider("Opasitas Overlay Peta 2D", 0.0, 1.0, 0.55, 0.05)
    jalankan = st.button("🚀 Jalankan Analisis & Cari Singkapan", type="primary", use_container_width=True)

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

def analisis_visual_foto_batuan(pil_img):
    """Menganalisis indeks warna mineralogi (Oksida Besi, Kuarsa/Silika, Sulfida, Tembaga/Klorit) dari foto sampel."""
    img_rgb = pil_img.convert("RGB").resize((160, 160))
    arr = np.asarray(img_rgb, dtype=np.float32) / 255.0
    # Ambil area tengah (60% inti foto) untuk mengurangi pengaruh latar tangan/tanah di tepi
    h, w, _ = arr.shape
    core = arr[int(h*0.2):int(h*0.8), int(w*0.2):int(w*0.8), :]
    R, G, B = core[:, :, 0], core[:, :, 1], core[:, :, 2]
    brightness = (R + G + B) / 3.0
    max_c = np.maximum(np.maximum(R, G), B)
    min_c = np.minimum(np.minimum(R, G), B)
    sat = np.where(max_c > 0, (max_c - min_c) / np.maximum(max_c, 1e-5), 0)

    # 1. Skor Gossan / Oksida Besi (merah-cokelat-oranye karat: R dominan di atas G dan B)
    mask_gossan = (R > G * 1.15) & (G > B * 1.05) & (sat > 0.18)
    skor_gossan_img = float(np.mean(mask_gossan))

    # 2. Skor Kuarsa / Silika Terang (putih susu / abu-abu terang bertekstur)
    mask_quartz = (brightness > 0.62) & (sat < 0.22)
    skor_quartz_img = float(np.mean(mask_quartz))

    # 3. Skor Sulfida / Kuning Keemasan (Pirit / Kalkopirit: R dan G tinggi, B rendah)
    mask_sulfide = (R > 0.50) & (G > 0.42) & (B < G * 0.72) & (sat > 0.25)
    skor_sulfide_img = float(np.mean(mask_sulfide))

    # 4. Skor Mineral Sekunder Tembaga / Alterasi Propilitik (Malakit / Klorit-Epidot: G dominan)
    mask_cu_chl = (G > R * 1.08) & (G > B * 1.05) & (sat > 0.15)
    skor_cu_img = float(np.mean(mask_cu_chl))

    return {
        "vis_gossan": skor_gossan_img,
        "vis_quartz": skor_quartz_img,
        "vis_sulfide": skor_sulfide_img,
        "vis_cu_chl": skor_cu_img
    }

def ekstrak_excel_dengan_gambar(file_bytes):
    """Membaca tabel koordinat dari Excel (.xlsx) sekaligus mengekstrak gambar yang ditempel pada tiap baris."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active

    rows_val = list(ws.iter_rows(values_only=True))
    if not rows_val:
        return pd.DataFrame(), {}

    raw_headers = [str(h).strip().lower() if h is not None else f"col_{i}" for i, h in enumerate(rows_val[0])]
    data_rows = []
    excel_row_numbers = []
    for r_idx, r_vals in enumerate(rows_val[1:], start=2):
        if any(v is not None for v in r_vals):
            data_rows.append(dict(zip(raw_headers, r_vals)))
            excel_row_numbers.append(r_idx)

    df = pd.DataFrame(data_rows)
    # Ekstrak gambar tersemat berdasarkan nomor baris (1-based)
    gambar_per_baris = {}
    for img in getattr(ws, "_images", []):
        try:
            row_anchor = img.anchor._from.row + 1  # openpyxl row 0-based -> 1-based
            img_bytes = img._data()
            pil_img = Image.open(io.BytesIO(img_bytes))
            gambar_per_baris[row_anchor] = pil_img
        except Exception:
            continue

    foto_b64_list = []
    vis_metrics_list = []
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
    vis_df = pd.DataFrame(vis_metrics_list)
    df = pd.concat([df.reset_index(drop=True), vis_df.reset_index(drop=True)], axis=1)
    return df

def proses_input_float(mode, file_up):
    if mode == "Tanpa Titik Float":
        return pd.DataFrame(), gpd.GeoDataFrame()

    if mode == "Upload File Float (.xlsx / .csv / .geojson)" and file_up is not None:
        fname = file_up.name.lower()
        if fname.endswith((".xlsx", ".xls")):
            df = ekstrak_excel_dengan_gambar(file_up.read())
        elif fname.endswith(".csv"):
            df = pd.read_csv(file_up, sep=None, engine="python")
            df.columns = [c.strip().lower() for c in df.columns]
            df["foto_b64"] = None
            df["vis_gossan"] = 0.0
            df["vis_quartz"] = 0.0
            df["vis_sulfide"] = 0.0
            df["vis_cu_chl"] = 0.0
        else:
            gdf = gpd.read_file(file_up).to_crs("EPSG:4326")
            gdf["lon"] = gdf.geometry.x
            gdf["lat"] = gdf.geometry.y
            df = pd.DataFrame(gdf.drop(columns="geometry"))
            df.columns = [c.strip().lower() for c in df.columns]
            df["foto_b64"] = None
            df["vis_gossan"] = 0.0
            df["vis_quartz"] = 0.0
            df["vis_sulfide"] = 0.0
            df["vis_cu_chl"] = 0.0

        # Normalisasi kolom wajib & opsional
        df = df.dropna(subset=["lat", "lon"]).reset_index(drop=True)
        df["lat"] = pd.to_numeric(df["lat"], errors="coerce")
        df["lon"] = pd.to_numeric(df["lon"], errors="coerce")
        df = df.dropna(subset=["lat", "lon"]).reset_index(drop=True)

        if "id" not in df.columns:
            df["id"] = [f"FLT-{i+1}" for i in range(len(df))]
        else:
            df["id"] = df["id"].fillna(pd.Series([f"FLT-{i+1}" for i in range(len(df))]))

        if "klaster" not in df.columns:
            df["klaster"] = "Klaster Utama"
        else:
            df["klaster"] = df["klaster"].fillna("Klaster Utama")

        if "litologi" not in df.columns:
            df["litologi"] = "Sampel Lapangan"
        else:
            df["litologi"] = df["litologi"].fillna("Sampel Lapangan")

        if "bobot" not in df.columns:
            df["bobot"] = 1.0
        else:
            df["bobot"] = pd.to_numeric(df["bobot"], errors="coerce").fillna(1.0)

        gdf = gpd.GeoDataFrame(
            df.drop(columns=["foto_b64"], errors="ignore"),
            geometry=gpd.points_from_xy(df["lon"], df["lat"]),
            crs="EPSG:4326"
        )
        return df, gdf

    df = muat_data_float_default()
    df["foto_b64"] = None
    df["vis_gossan"] = 0.0
    df["vis_quartz"] = 0.0
    df["vis_sulfide"] = 0.0
    df["vis_cu_chl"] = 0.0
    gdf = gpd.GeoDataFrame(
        df.drop(columns=["foto_b64"], errors="ignore"),
        geometry=gpd.points_from_xy(df.lon, df.lat),
        crs="EPSG:4326"
    )
    return df, gdf

def prediksi_mineral_target(row_float, skor_mpi, skor_gossan_sat, skor_clay_sat, satuan_batuan):
    """Menggabungkan analisis visual foto sampel, deskripsi litologi, dan spektral satelit titik singkapan."""
    teks_lit = str(row_float.get("litologi", "")).lower()
    vg = float(row_float.get("vis_gossan", 0.0))
    vq = float(row_float.get("vis_quartz", 0.0))
    vs = float(row_float.get("vis_sulfide", 0.0))
    vc = float(row_float.get("vis_cu_chl", 0.0))

    ada_foto = row_float.get("foto_b64") is not None

    # Deteksi asosiasi mineral dari foto + teks + satelit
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
    elif (vq > 0.28) or (vs > 0.12) or ("quartz" in teks_lit) or ("kuarsa" in teks_lit) or ("silika" in teks_lit):
        tipe_endapan = "Epitermal Sulfidasi Rendah (Au-Ag)"
        mineral_target = "Emas (Au) - Perak (Elektrum) dalam Urat Kuarsa & Pirit"
    else:
        if skor_gossan_sat > 0.60 and skor_clay_sat > 0.55:
            tipe_endapan = "Sistem Hidrotermal Alterasi Argilik-Oksida (Au)"
            mineral_target = "Emas Primer (Au) pada Zona Kontak Alterasi Lempung & Oksida Besi"
        elif "Mafik" in satuan_batuan:
            tipe_endapan = "Mineralisasi Terkontrol Intrusi / Struktur (Au-Cu)"
            mineral_target = "Emas (Au) - Sulfida (Pirit/Kalkopirit) pada Rekahan Batuan Intrusif"
        else:
            tipe_endapan = "Urat Kuarsa Hidrotermal (Au)"
            mineral_target = "Emas (Au) dalam Urat Silika/Kuarsa Batuan Vulkanik"

    sumber_bukti = "Foto Sampel + Satelit" if ada_foto else "Deskripsi Litologi + Satelit"
    return tipe_endapan, mineral_target, sumber_bukti

def buat_proyeksi_hulu(gdf, azimuth_deg, jarak_m=200):
    if gdf.empty:
        return gpd.GeoDataFrame(), gpd.GeoDataFrame()
    epsg_utm = gdf.estimate_utm_crs()
    gdf_utm = gdf.to_crs(epsg_utm)
    rad = np.radians(azimuth_deg)
    dx = jarak_m * np.sin(rad)
    dy = jarak_m * np.cos(rad)
    lines = [LineString([(pt.x, pt.y), (pt.x + dx, pt.y + dy)]) for pt in gdf_utm.geometry]
    targets = [Point(pt.x + dx, pt.y + dy) for pt in gdf_utm.geometry]
    gdf_lines = gpd.GeoDataFrame(gdf_utm[["id", "klaster"]], geometry=lines, crs=epsg_utm).to_crs("EPSG:4326")
    gdf_targets = gpd.GeoDataFrame(gdf_utm[["id", "klaster"]], geometry=targets, crs=epsg_utm).to_crs("EPSG:4326")
    return gdf_lines, gdf_targets

def lacak_singkapan_hulu(df_float, dem_arr, mpi_arr, iron_arr, clay_arr, lit_arr, transform, resolusi_m, radius_cari_m=350):
    rows, cols = dem_arr.shape
    radius_px = max(3, int(radius_cari_m / max(resolusi_m, 10)))
    hasil_singkapan = []
    jalur_lacak = []

    for idx, row in df_float.iterrows():
        c0 = int(np.clip((row["lon"] - transform.c) / transform.a, 0, cols - 1))
        r0 = int(np.clip((row["lat"] - transform.f) / transform.e, 0, rows - 1))
        elev_awal = float(dem_arr[r0, c0])

        r_curr, c_curr = r0, c0
        path_lon = [float(transform.c + c_curr * transform.a)]
        path_lat = [float(transform.f + r_curr * transform.e)]
        visited = {(r_curr, c_curr)}

        best_score = -1.0
        best_r, best_c = r0, c0

        for _ in range(15):
            kandidat = []
            for dr in [-1, 0, 1]:
                for dc in [-1, 0, 1]:
                    if dr == 0 and dc == 0:
                        continue
                    nr, nc = r_curr + dr, c_curr + dc
                    if 0 <= nr < rows and 0 <= nc < cols and (nr, nc) not in visited:
                        dz = float(dem_arr[nr, nc] - dem_arr[r_curr, c_curr])
                        dist_step = np.hypot(dr, dc) * resolusi_m
                        if dz >= -1.5:
                            skor_langkah = (dz / max(dist_step, 1.0)) * 0.4 + float(mpi_arr[nr, nc]) * 1.2 + float(iron_arr[nr, nc]) * 0.6
                            kandidat.append((skor_langkah, nr, nc))
            if not kandidat:
                break
            kandidat.sort(key=lambda x: x[0], reverse=True)
            _, r_next, c_next = kandidat[0]
            visited.add((r_next, c_next))
            r_curr, c_curr = r_next, c_next

            lon_pt = float(transform.c + c_curr * transform.a)
            lat_pt = float(transform.f + r_curr * transform.e)
            path_lon.append(lon_pt)
            path_lat.append(lat_pt)

            elev_pt = float(dem_arr[r_curr, c_curr])
            if elev_pt > elev_awal + 3.0:
                skor_target = float(mpi_arr[r_curr, c_curr]) * 0.65 + float(iron_arr[r_curr, c_curr]) * 0.35
                if skor_target > best_score:
                    best_score = skor_target
                    best_r, best_c = r_curr, c_curr

        if best_r == r0 and best_c == c0:
            r_min, r_max = max(0, r0 - radius_px), min(rows, r0 + radius_px + 1)
            c_min, c_max = max(0, c0 - radius_px), min(cols, c0 + radius_px + 1)
            sub_mpi = mpi_arr[r_min:r_max, c_min:c_max]
            sub_dem = dem_arr[r_min:r_max, c_min:c_max]
            mask_hulu = sub_dem >= elev_awal
            if np.any(mask_hulu):
                masked_scores = np.where(mask_hulu, sub_mpi, -1.0)
                idx_max = np.unravel_index(np.argmax(masked_scores), masked_scores.shape)
                best_r, best_c = r_min + idx_max[0], c_min + idx_max[1]
                path_lon.append(float(transform.c + best_c * transform.a))
                path_lat.append(float(transform.f + best_r * transform.e))

        target_lon = float(transform.c + best_c * transform.a)
        target_lat = float(transform.f + best_r * transform.e)
        target_elev = float(dem_arr[best_r, best_c])
        jarak_m = float(np.hypot((best_c - c0) * resolusi_m, (best_r - r0) * resolusi_m))
        beda_tinggi = target_elev - elev_awal
        satuan_batuan = "Mafik / Intrusif" if int(lit_arr[best_r, best_c]) == 1 else "Silisik / Vulkanik"

        skor_mpi_pt = float(mpi_arr[best_r, best_c])
        skor_iron_pt = float(iron_arr[best_r, best_c])
        skor_clay_pt = float(clay_arr[best_r, best_c])

        tipe_endapan, mineral_target, sumber_bukti = prediksi_mineral_target(
            row, skor_mpi_pt, skor_iron_pt, skor_clay_pt, satuan_batuan
        )

        if (target_lon, target_lat) in zip(path_lon, path_lat):
            cut_idx = list(zip(path_lon, path_lat)).index((target_lon, target_lat))
            path_lon = path_lon[:cut_idx + 1]
            path_lat = path_lat[:cut_idx + 1]

        jalur_lacak.append({"id": row["id"], "lons": path_lon, "lats": path_lat})
        hasil_singkapan.append({
            "kode_target": f"OUTCROP-{idx+1:02d}",
            "sumber_float": row["id"],
            "klaster": row["klaster"],
            "lat_target": round(target_lat, 6),
            "lon_target": round(target_lon, 6),
            "elev_target": round(target_elev, 1),
            "jarak_hulu_m": round(jarak_m, 0),
            "naik_elevasi_m": round(beda_tinggi, 1),
            "skor_mpi": round(skor_mpi_pt, 3),
            "litologi_target": satuan_batuan,
            "tipe_endapan": tipe_endapan,
            "mineral_target": mineral_target,
            "dasar_analisis": sumber_bukti,
            "foto_b64": row.get("foto_b64")
        })

    df_outcrop = pd.DataFrame(hasil_singkapan)
    gdf_outcrop = gpd.GeoDataFrame(
        df_outcrop.drop(columns=["foto_b64"], errors="ignore"),
        geometry=gpd.points_from_xy(df_outcrop["lon_target"], df_outcrop["lat_target"]),
        crs="EPSG:4326"
    )
    return df_outcrop, gdf_outcrop, jalur_lacak

def raster_ke_base64_png(arr, mode_layer):
    arr_clean = np.nan_to_num(arr, nan=0.0)
    if mode_layer == "Peta Sebaran Litologi Lokal (Mafik vs Silisik)":
        norm = np.clip((arr_clean - 1.0), 0.0, 1.0)
        cmap = ListedColormap(["#2ecc71", "#e67e22"])
    elif mode_layer == "Indeks Gossan (Iron Oxide)":
        vmin, vmax = float(np.min(arr_clean)), float(np.max(arr_clean))
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap = matplotlib.colormaps["YlOrRd"]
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

if jalankan:
    if uploaded_zip is None and mode_float == "Tanpa Titik Float":
        st.error("Unggah file Tapak_Proyek.zip terlebih dahulu jika menjalankan analisis tanpa titik sampel float.")
        st.stop()
    if mode_float == "Upload File Float (.xlsx / .csv / .geojson)" and uploaded_float is None:
        st.error("Silakan unggah file Excel (.xlsx), .csv, atau .geojson titik float pada panel sebelah kiri.")
        st.stop()

    with st.spinner(f"Memproses satelit, mengekstrak foto float & memprediksi mineral target untuk {nama_proyek}..."):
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
            shp_list = [f for f in os.listdir(tmp_dir) if f.endswith(".shp")]
            gdf_roi = gpd.read_file(os.path.join(tmp_dir, shp_list[0])).to_crs("EPSG:4326")
            gdf_roi["geometry"] = gdf_roi.geometry.simplify(0.0001)
            roi = geemap.gdf_to_ee(gdf_roi).geometry().bounds()
            info_roi = f"✅ **{nama_proyek}** — Menggunakan batas poligon dari `{uploaded_zip.name}`"
        else:
            roi = geemap.gdf_to_ee(gdf_float).geometry().bounds().buffer(BUFFER_M)
            info_roi = f"ℹ️ **{nama_proyek}** — Menggunakan area fokus klaster sampel (buffer {BUFFER_M} m)."

        area_km2 = roi.area(10).divide(1e6).getInfo()
        auto_scale = max(RESOLUSI_M, int(np.ceil(np.sqrt((area_km2 * 1e6) / 350000))))

        dem = ee.ImageCollection("COPERNICUS/DEM/GLO30").filterBounds(roi).select("DEM").mosaic().clip(roi).unmask(0)
        slope = ee.Terrain.slope(dem)
        flow_acc = ee.Image("WWF/HydroSHEDS/15ACC").clip(roi).unmask(1)
        slope_rad = slope.multiply(np.pi / 180.0).tan().max(0.001)
        spi = flow_acc.multiply(slope_rad).log().rename("SPI")

        s1_col = (ee.ImageCollection("COPERNICUS/S1_GRD")
                  .filterBounds(roi)
                  .filterDate("2024-01-01", "2026-12-19")
                  .filter(ee.Filter.eq("instrumentMode", "IW"))
                  .select("VV"))
        s1 = ee.Image(ee.Algorithms.If(s1_col.size().gt(0), s1_col.median(), ee.Image.constant(0))).clip(roi).unmask(0)
        lineament_s1 = s1.convolve(ee.Kernel.laplacian8()).abs().rename("S1_Lineament")

        def mask_s2_scl(img):
            scl = img.select("SCL")
            mask = scl.gte(4).And(scl.lte(7))
            return img.updateMask(mask).divide(10000)

        s2_col = (ee.ImageCollection("COPERNICUS/S2_SR_HARMONIZED")
                  .filterBounds(roi)
                  .filterDate("2024-01-01", "2026-12-19")
                  .filter(ee.Filter.lt("CLOUDY_PIXEL_PERCENTAGE", 45))
                  .map(mask_s2_scl))
        s2 = ee.Image(ee.Algorithms.If(
            s2_col.size().gt(0),
            s2_col.median(),
            ee.Image.constant([0.1, 0.1, 0.1, 0.2, 0.2, 0.2, 0.2]).rename(["B2", "B4", "B8", "B8A", "B11", "B12", "SCL"])
        )).clip(roi).unmask(0.1)

        iron_oxide = s2.select("B4").divide(s2.select("B2").max(0.001)).rename("Iron_Oxide")
        clay_index = s2.select("B11").divide(s2.select("B12").max(0.001)).rename("Clay_Argillic")
        ndmi = s2.normalizedDifference(["B8", "B11"]).rename("NDMI")

        indeks_mafik = s2.select("B11").divide(s2.select("B8").max(0.001)).rename("Mafik_Intrusif")
        indeks_silisik = s2.select("B12").divide(s2.select("B8A").max(0.001)).rename("Silisik_Vulkanik")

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
        s1_n      = norm_ee(lineament_s1, roi)
        ndmi_n    = norm_ee(ndmi, roi)
        spi_n     = norm_ee(spi, roi)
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

        total_w = max(W_IRON + W_CLAY + W_S1 + W_KONTAK + eff_w_prox + W_NDMI, 0.001)
        mpi = (iron_n.multiply(W_IRON)
               .add(clay_n.multiply(W_CLAY))
               .add(s1_n.multiply(W_S1))
               .add(kontak_n.multiply(W_KONTAK))
               .add(prox_n.multiply(eff_w_prox))
               .add(ndmi_n.multiply(W_NDMI))).divide(total_w).rename("MPI").clip(roi)

        stack = ee.Image.cat([
            dem.toFloat().rename("DEM"),
            mpi.toFloat().rename("MPI"),
            peta_litologi.toFloat().rename("LITOLOGI"),
            iron_n.toFloat().rename("IRON"),
            spi_n.toFloat().rename("SPI"),
            clay_n.toFloat().rename("CLAY")
        ]).unmask(0)

        tif_path = os.path.join(tmp_dir, "Hasil_Prospeksi_MultiSatelit.tif")
        geemap.ee_export_image(stack, filename=tif_path, scale=auto_scale, region=roi, file_per_band=False)

        if not os.path.exists(tif_path):
            url = stack.getDownloadURL({"scale": auto_scale * 2, "region": roi, "format": "GEO_TIFF"})
            urllib.request.urlretrieve(url, tif_path)

        with rasterio.open(tif_path) as src:
            dem_arr   = src.read(1)
            mpi_arr   = src.read(2)
            lit_arr   = src.read(3)
            iron_arr  = src.read(4)
            spi_arr   = src.read(5)
            clay_arr  = src.read(6)
            transform = src.transform
            bounds    = src.bounds

        with open(tif_path, "rb") as f_tif:
            tif_bytes = f_tif.read()

        if not df_float.empty:
            df_outcrop, gdf_outcrop, jalur_lacak = lacak_singkapan_hulu(
                df_float, dem_arr, mpi_arr, iron_arr, clay_arr, lit_arr, transform, auto_scale
            )
        else:
            df_outcrop, gdf_outcrop, jalur_lacak = pd.DataFrame(), gpd.GeoDataFrame(), []

        st.session_state["hasil_prospeksi"] = {
            "nama_proyek": nama_proyek,
            "info_roi": info_roi,
            "area_km2": area_km2,
            "auto_scale": auto_scale,
            "dem_arr": dem_arr,
            "mpi_arr": mpi_arr,
            "lit_arr": lit_arr,
            "iron_arr": iron_arr,
            "spi_arr": spi_arr,
            "transform": transform,
            "bounds": bounds,
            "df_float": df_float,
            "gdf_float": gdf_float,
            "df_outcrop": df_outcrop,
            "gdf_outcrop": gdf_outcrop,
            "jalur_lacak": jalur_lacak,
            "tif_bytes": tif_bytes
        }

if "hasil_prospeksi" in st.session_state:
    res = st.session_state["hasil_prospeksi"]
    st.info(res["info_roi"])
    st.caption(f"Luas area analisis: **{res['area_km2']:.2f} km²** | Resolusi pemrosesan efektif: **{res['auto_scale']} meter**")

    dem_arr     = res["dem_arr"]
    mpi_arr     = res["mpi_arr"]
    lit_arr     = res["lit_arr"]
    iron_arr    = res["iron_arr"]
    spi_arr     = res["spi_arr"]
    transform   = res["transform"]
    bounds      = res["bounds"]
    df_float    = res["df_float"].copy()
    gdf_float   = res["gdf_float"]
    df_outcrop  = res["df_outcrop"].copy()
    gdf_outcrop = res["gdf_outcrop"]
    jalur_lacak = res["jalur_lacak"]

    rows, cols = dem_arr.shape
    xs = np.arange(cols) * transform.a + transform.c
    ys = np.arange(rows) * transform.e + transform.f
    X, Y = np.meshgrid(xs, ys)

    persen_mafik = float(np.mean(lit_arr == 1) * 100.0)
    persen_silisik = float(np.mean(lit_arr == 2) * 100.0)

    if layer_pilihan == "Mineral Prospectivity Index (MPI)":
        color_arr, cscale, clabel = mpi_arr, "Turbo", "Skor Prospeksi (MPI)"
    elif layer_pilihan == "Peta Sebaran Litologi Lokal (Mafik vs Silisik)":
        color_arr, cscale, clabel = lit_arr, [[0, "#2ecc71"], [1, "#e67e22"]], f"1: Mafik ({persen_mafik:.0f}%) | 2: Silisik ({persen_silisik:.0f}%)"
    elif layer_pilihan == "Indeks Gossan (Iron Oxide)":
        color_arr, cscale, clabel = iron_arr, "YlOrRd", "Indeks Gossan"
    else:
        color_arr, cscale, clabel = spi_arr, "Blues", "Indeks Jebakan Aluvial (SPI)"

    def ambil_elevasi(lons, lats):
        z_vals = []
        for lo, la in zip(lons, lats):
            c = int(np.clip((lo - transform.c) / transform.a, 0, cols - 1))
            r = int(np.clip((la - transform.f) / transform.e, 0, rows - 1))
            z_vals.append(float(dem_arr[r, c]) + 4.0)
        return z_vals

    has_float = not df_float.empty
    if has_float:
        df_float["elev_z"] = ambil_elevasi(df_float["lon"], df_float["lat"])
        df_outcrop["elev_z"] = ambil_elevasi(df_outcrop["lon_target"], df_outcrop["lat_target"])
        center_lat = float(df_float["lat"].mean())
        center_lon = float(df_float["lon"].mean())
        mineral_dominan = df_outcrop["tipe_endapan"].mode()[0] if not df_outcrop.empty else "-"
    else:
        center_lat = float((bounds.top + bounds.bottom) / 2.0)
        center_lon = float((bounds.left + bounds.right) / 2.0)
        mineral_dominan = "Perlu Sampel Float"

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Batuan Mafik / Intrusif", f"{persen_mafik:.1f} %")
    m2.metric("Batuan Silisik / Vulkanik", f"{persen_silisik:.1f} %")
    m3.metric("Luas Zona Prioritas (MPI > 0.60)", f"{float(np.mean(mpi_arr > 0.60) * res['area_km2']):.2f} km²")
    m4.metric("Tipe Mineralisasi Utama", mineral_dominan)

    # 1. PETA 2D INTERAKTIF BASEMAP SATELIT + PELACAKAN SINGKAPAN + PREDIKSI MINERAL
    st.subheader(f"🛰️ Peta 2D Citra Satelit, Pelacakan Singkapan & Prediksi Mineral — {layer_pilihan}")
    img_b64 = raster_ke_base64_png(color_arr, layer_pilihan)
    koordinat_sudut = [
        [bounds.left, bounds.top],
        [bounds.right, bounds.top],
        [bounds.right, bounds.bottom],
        [bounds.left, bounds.bottom]
    ]

    fig2d = go.Figure()

    if has_float:
        for idx_j, tr in enumerate(jalur_lacak):
            fig2d.add_trace(go.Scattermap(
                lon=tr["lons"], lat=tr["lats"],
                mode="lines",
                line=dict(color="#ff00ff", width=3),
                name="Jalur Pelacakan Hulu (Float ➡️ Singkapan)",
                showlegend=(idx_j == 0)
            ))

        fig2d.add_trace(go.Scattermap(
            lon=df_float["lon"], lat=df_float["lat"],
            mode="markers+text",
            text=df_float["id"],
            textposition="bottom center",
            textfont=dict(color="white", size=10),
            marker=dict(size=9, color="#ff3b30"),
            customdata=np.stack((df_float["klaster"], df_float["litologi"], df_float["elev_z"].round(1)), axis=-1),
            hovertemplate="<b>Float: %{text}</b><br>%{customdata[0]}<br>Litologi: %{customdata[1]}<br>Elevasi: %{customdata[2]} mdpl<extra></extra>",
            name="Sampel Float (Lembah/Sungai)"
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
                df_outcrop["tipe_endapan"],
                df_outcrop["mineral_target"],
                df_outcrop["elev_target"],
                df_outcrop["jarak_hulu_m"],
                df_outcrop["naik_elevasi_m"]
            ), axis=-1),
            hovertemplate=(
                "<b>🎯 Target Singkapan: %{text}</b> (dari %{customdata[0]})<br>"
                "<b>Tipe Endapan:</b> %{customdata[1]}<br>"
                "<b>Potensi Mineral:</b> %{customdata[2]}<br>"
                "<b>Elevasi Target:</b> %{customdata[3]} mdpl (+%{customdata[5]} m | Jarak %{customdata[4]} m)<extra></extra>"
            ),
            name="🎯 Target Singkapan Primer & Potensi Mineral"
        ))
    else:
        fig2d.add_trace(go.Scattermap(
            lon=[center_lon], lat=[center_lat],
            mode="markers",
            marker=dict(size=8, color="white"),
            name="Pusat Tapak Proyek"
        ))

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
            center=dict(lat=center_lat, lon=center_lon),
            zoom=13.5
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

    if has_float:
        fig3d.add_trace(go.Scatter3d(
            x=df_float["lon"], y=df_float["lat"], z=df_float["elev_z"],
            mode="markers+text",
            text=df_float["id"],
            textposition="bottom center",
            marker=dict(size=5, color="red", symbol="circle"),
            hovertext=df_float["litologi"],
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
            lz = ambil_elevasi(tr["lons"], tr["lats"])
            fig3d.add_trace(go.Scatter3d(
                x=tr["lons"], y=tr["lats"], z=lz,
                mode="lines",
                line=dict(color="#ff00ff", width=5),
                name="Jalur Pelacakan Hulu",
                showlegend=(idx_j == 0)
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

    # 3. PENAMPANG MELINTANG DINAMIS
    st.subheader("📐 Penampang Melintang (Cross-Section) & Estimasi Kedalaman Target")
    if has_float:
        daftar_klaster = df_float["klaster"].dropna().unique().tolist()
        klaster_pilih = st.radio("Pilih Penampang Klaster:", daftar_klaster, horizontal=True)
        sub_df = df_float[df_float["klaster"] == klaster_pilih]
        lat_tengah = float(sub_df["lat"].mean()) if not sub_df.empty else center_lat
    else:
        lat_tengah = st.slider(
            "Geser Garis Sayatan Latitude (Utara ↔ Selatan):",
            float(bounds.bottom), float(bounds.top), center_lat, format="%.5f"
        )

    row_idx = int(np.clip((lat_tengah - transform.f) / transform.e, 0, rows - 1))
    profil_x = xs
    profil_elev = dem_arr[row_idx, :]
    profil_mpi = mpi_arr[row_idx, :]
    estimasi_zona_bawah = profil_elev - (15.0 + (1.0 - profil_mpi) * 35.0)

    fig_cs = go.Figure()
    fig_cs.add_trace(go.Scatter(x=profil_x, y=profil_elev, fill="tozeroy", name="Permukaan Topografi (mdpl)", line=dict(color="#2c3e50", width=3)))
    fig_cs.add_trace(go.Scatter(x=profil_x, y=estimasi_zona_bawah, name="Estimasi Batas Bedrock / Zona Target Bawah Permukaan", line=dict(color="#e74c3c", width=2, dash="dot")))
    fig_cs.update_layout(
        height=340,
        xaxis_title="Longitude (Barat ➡️ Timur)",
        yaxis_title="Elevasi (mdpl)",
        hovermode="x unified"
    )
    st.plotly_chart(fig_cs, use_container_width=True)

    # 4. TABEL TARGET SINGKAPAN, PREDIKSI MINERAL & GALERI FOTO SAMPEL
    nama_file_aman = res["nama_proyek"].replace(" ", "_")
    if has_float:
        st.subheader("🎯 Hasil Analisis Mineral Target & Koordinat Singkapan Primer")
        st.dataframe(
            df_outcrop[[
                "kode_target", "sumber_float", "tipe_endapan", "mineral_target",
                "dasar_analisis", "lat_target", "lon_target", "elev_target",
                "jarak_hulu_m", "naik_elevasi_m", "skor_mpi"
            ]],
            use_container_width=True
        )

        # Tampilkan galeri foto sampel float jika ada foto yang disisipkan di Excel
        df_dengan_foto = df_outcrop[df_outcrop["foto_b64"].notna()]
        if not df_dengan_foto.empty:
            st.subheader("📷 Hasil Analisis Visual Foto Sampel Float")
            cols_foto = st.columns(min(4, len(df_dengan_foto)))
            for idx_f, (_, r_f) in enumerate(df_dengan_foto.iterrows()):
                with cols_foto[idx_f % len(cols_foto)]:
                    st.image(r_f["foto_b64"], caption=f"{r_f['sumber_float']} ➡️ {r_f['kode_target']}", use_container_width=True)
                    st.markdown(f"**Potensi:** {r_f['mineral_target']}")
                    st.caption(f"Tipe: {r_f['tipe_endapan']} | Elevasi Target: {r_f['elev_target']} mdpl")

    col1, col2, col3 = st.columns(3)
    with col1:
        st.download_button(
            label="⬇️ Download Multi-Band GeoTIFF (ArcGIS/QGIS)",
            data=res["tif_bytes"],
            file_name=f"Prospeksi_{nama_file_aman}.tif",
            mime="image/tiff",
            use_container_width=True
        )
    with col2:
        if has_float:
            st.download_button(
                label="⬇️ Download Titik Float (.GeoJSON)",
                data=gdf_float.to_json(),
                file_name=f"Titik_Float_{nama_file_aman}.geojson",
                mime="application/json",
                use_container_width=True
            )
    with col3:
        if has_float:
            st.download_button(
                label="🎯 Download Target Singkapan (.GeoJSON)",
                data=gdf_outcrop.to_json(),
                file_name=f"Target_Singkapan_{nama_file_aman}.geojson",
                mime="application/json",
                use_container_width=True
            )
