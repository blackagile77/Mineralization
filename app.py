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
import os, zipfile, tempfile, urllib.request, json, io, base64

st.set_page_config(page_title="3D Prospeksi Emas Multi-Lokasi", layout="wide")
st.title("⛏️ Pemodelan Prospeksi Emas 2D & 3D Multi-Satelit (GEE + DEM + Kalibrasi Float)")
st.caption("Platform Evaluasi Eksplorasi Dinamis (Multi-Tapak Proyek & Kalibrasi Sampel Lapangan)")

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

with st.sidebar:
    st.header("⚙️ Pengaturan & Koneksi GEE")
    project_id = st.text_input("Google Cloud / GEE Project ID", value="mineralization-518205")
    nama_proyek = st.text_input("Nama Blok / Proyek", value="Blok Dulupi (Acuan Awal)")

    st.subheader("📂 1. Input Tapak Proyek Baru")
    uploaded_zip = st.file_uploader("Upload Tapak_Proyek.zip (.shp, .shx, .dbf, .prj)", type=["zip"])
    buffer_m = st.slider("Radius Buffer jika tanpa SHP (meter)", 300, 2000, 600, step=100)
    resolusi_m = st.slider("Resolusi Grid Raster (meter)", 15, 60, 30, step=5)

    st.subheader("📍 2. Input Sampel Float Baru (Opsional)")
    mode_float = st.radio(
        "Sumber Data Float:",
        ["Gunakan Data Acuan (Dulupi)", "Upload File Float Baru (.csv / .geojson)", "Tanpa Titik Float (Hanya Satelit & Tapak)"]
    )
    uploaded_float = None
    if mode_float == "Upload File Float Baru (.csv / .geojson)":
        uploaded_float = st.file_uploader("Upload Titik Float (.csv atau .geojson)", type=["csv", "geojson", "json"])
        template_csv = muat_data_float_default().to_csv(index=False).encode("utf-8")
        st.download_button(
            label="📄 Download Template CSV Float",
            data=template_csv,
            file_name="Template_Input_Float_Baru.csv",
            mime="text/csv",
            use_container_width=True
        )

    st.subheader("🧭 3. Vektor Hulu & Pembobotan (MPI)")
    az1 = st.number_input("Azimuth Proyeksi Hulu 1 (°)", min_value=0.0, max_value=360.0, value=135.0, step=2.5)
    az2 = st.number_input("Azimuth Proyeksi Hulu 2 (°)", min_value=0.0, max_value=360.0, value=202.5, step=2.5)
    jarak_hulu = st.slider("Jarak Proyeksi Hulu (meter)", 50, 500, 200, step=25)

    w_iron   = st.slider("Bobot Oksida Besi / Gossan (S2)", 0.0, 0.5, 0.22, 0.01)
    w_clay   = st.slider("Bobot Alterasi Lempung / Argilik (S2)", 0.0, 0.5, 0.23, 0.01)
    w_s1     = st.slider("Bobot Struktur Sesar Radar (Sentinel-1)", 0.0, 0.5, 0.15, 0.01)
    w_kontak = st.slider("Bobot Zona Kontak Litologi Lokal (S2)", 0.0, 0.5, 0.15, 0.01)
    w_prox   = st.slider("Bobot Proyeksi Hulu Float", 0.0, 0.5, 0.15, 0.01)
    w_ndmi   = st.slider("Bobot Paleochannel / Kelembapan (NDMI)", 0.0, 0.5, 0.10, 0.01)

    st.subheader("🎛️ Tampilan Peta 2D, 3D & Penampang")
    z_exag = st.slider("Vertical Exaggeration (Z-Scale 3D)", 1.0, 4.0, 1.8, 0.1)
    layer_pilihan = st.selectbox(
        "Layer Permukaan 2D & 3D",
        ["Mineral Prospectivity Index (MPI)", "Peta Sebaran Litologi Lokal (Mafik vs Silisik)", "Indeks Gossan (Iron Oxide)", "Jebakan Aluvial (SPI)"]
    )
    opasitas_2d = st.slider("Opasitas Overlay Layer pada Peta 2D", 0.0, 1.0, 0.55, 0.05)
    jalankan = st.button("🚀 Jalankan Analisis & Render Peta", type="primary", use_container_width=True)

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

def proses_input_float(mode, file_up):
    if mode == "Tanpa Titik Float (Hanya Satelit & Tapak)":
        return pd.DataFrame(), gpd.GeoDataFrame()
    if mode == "Upload File Float Baru (.csv / .geojson)" and file_up is not None:
        if file_up.name.endswith(".csv"):
            df = pd.read_csv(file_up)
            df.columns = [c.strip().lower() for c in df.columns]
            if "id" not in df.columns:
                df["id"] = [f"FLT-{i+1}" for i in range(len(df))]
            if "klaster" not in df.columns:
                df["klaster"] = "Klaster Utama"
            if "litologi" not in df.columns:
                df["litologi"] = "Sampel Lapangan"
            if "bobot" not in df.columns:
                df["bobot"] = 1.0
            gdf = gpd.GeoDataFrame(df, geometry=gpd.points_from_xy(df["lon"], df["lat"]), crs="EPSG:4326")
            return df, gdf
        else:
            gdf = gpd.read_file(file_up).to_crs("EPSG:4326")
            gdf["lon"] = gdf.geometry.x
            gdf["lat"] = gdf.geometry.y
            if "id" not in gdf.columns:
                gdf["id"] = [f"FLT-{i+1}" for i in range(len(gdf))]
            if "klaster" not in gdf.columns:
                gdf["klaster"] = "Klaster Utama"
            if "litologi" not in gdf.columns:
                gdf["litologi"] = "Sampel Lapangan"
            if "bobot" not in gdf.columns:
                gdf["bobot"] = 1.0
            df = pd.DataFrame(gdf.drop(columns="geometry"))
            return df, gdf
    df = muat_data_float_default()
    gdf = gpd.GeoDataFrame(df, geometry=gpd.points_from_xy(df.lon, df.lat), crs="EPSG:4326")
    return df, gdf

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
    if uploaded_zip is None and mode_float == "Tanpa Titik Float (Hanya Satelit & Tapak)":
        st.error("Unggah file Tapak_Proyek.zip terlebih dahulu jika menjalankan analisis tanpa titik sampel float.")
        st.stop()
    if mode_float == "Upload File Float Baru (.csv / .geojson)" and uploaded_float is None:
        st.error("Silakan unggah file .csv atau .geojson titik float baru pada panel sebelah kiri.")
        st.stop()

    with st.spinner(f"Menghubungkan ke GEE & memproses sebaran geologi untuk {nama_proyek}..."):
        koneksi_gee(project_id)

        df_float, gdf_float = proses_input_float(mode_float, uploaded_float)
        line_1, target_1 = buat_proyeksi_hulu(gdf_float, az1, jarak_hulu)
        line_2, target_2 = buat_proyeksi_hulu(gdf_float, az2, jarak_hulu)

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
            roi = geemap.gdf_to_ee(gdf_float).geometry().bounds().buffer(buffer_m)
            info_roi = f"ℹ️ **{nama_proyek}** — Menggunakan area fokus klaster sampel (buffer {buffer_m} m)."

        area_km2 = roi.area(10).divide(1e6).getInfo()
        auto_scale = max(resolusi_m, int(np.ceil(np.sqrt((area_km2 * 1e6) / 350000))))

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

        # Indeks adaptif satuan batuan lokal (Mafik/Intrusif vs Silisik/Vulkanik-Sedimen)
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

        # Klasifikasi sebaran litologi yang menyesuaikan tapak proyek
        peta_litologi = mafik_n.lt(silisik_n).add(1).rename("Litologi").clip(roi)
        zona_kontak = peta_litologi.convolve(ee.Kernel.laplacian8()).abs().gt(0).focal_max(radius=45, units="meters")
        kontak_n = zona_kontak.unmask(0).toFloat()

        if not gdf_float.empty:
            ee_targets = geemap.gdf_to_ee(pd.concat([target_1, target_2]))
            dist_target = ee_targets.distance(500).unmask(500)
            prox_n = ee.Image(500).subtract(dist_target).divide(500).clamp(0, 1)
            eff_w_prox = w_prox
        else:
            prox_n = ee.Image.constant(0)
            eff_w_prox = 0.0

        total_w = max(w_iron + w_clay + w_s1 + w_kontak + eff_w_prox + w_ndmi, 0.001)
        mpi = (iron_n.multiply(w_iron)
               .add(clay_n.multiply(w_clay))
               .add(s1_n.multiply(w_s1))
               .add(kontak_n.multiply(w_kontak))
               .add(prox_n.multiply(eff_w_prox))
               .add(ndmi_n.multiply(w_ndmi))).divide(total_w).rename("MPI").clip(roi)

        stack = ee.Image.cat([
            dem.toFloat().rename("DEM"),
            mpi.toFloat().rename("MPI"),
            peta_litologi.toFloat().rename("LITOLOGI"),
            iron_n.toFloat().rename("IRON"),
            spi_n.toFloat().rename("SPI")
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
            transform = src.transform
            bounds    = src.bounds

        with open(tif_path, "rb") as f_tif:
            tif_bytes = f_tif.read()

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
            "line_1": line_1,
            "line_2": line_2,
            "az1": az1,
            "az2": az2,
            "jarak_hulu": jarak_hulu,
            "tif_bytes": tif_bytes
        }

if "hasil_prospeksi" in st.session_state:
    res = st.session_state["hasil_prospeksi"]
    st.info(res["info_roi"])
    st.caption(f"Luas area analisis: **{res['area_km2']:.2f} km²** | Resolusi pemrosesan efektif: **{res['auto_scale']} meter**")

    dem_arr   = res["dem_arr"]
    mpi_arr   = res["mpi_arr"]
    lit_arr   = res["lit_arr"]
    iron_arr  = res["iron_arr"]
    spi_arr   = res["spi_arr"]
    transform = res["transform"]
    bounds    = res["bounds"]
    df_float  = res["df_float"].copy()
    gdf_float = res["gdf_float"]
    line_1    = res["line_1"]
    line_2    = res["line_2"]

    rows, cols = dem_arr.shape
    xs = np.arange(cols) * transform.a + transform.c
    ys = np.arange(rows) * transform.e + transform.f
    X, Y = np.meshgrid(xs, ys)

    # Hitung persentase sebaran litologi otomatis di tapak proyek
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
        center_lat = float(df_float["lat"].mean())
        center_lon = float(df_float["lon"].mean())
    else:
        center_lat = float((bounds.top + bounds.bottom) / 2.0)
        center_lon = float((bounds.left + bounds.right) / 2.0)

    # Ringkasan Proporsi Geologi & Zona Target di Tapak Baru
    m1, m2, m3 = st.columns(3)
    m1.metric("Sebaran Batuan Mafik / Intrusif", f"{persen_mafik:.1f} %")
    m2.metric("Sebaran Batuan Silisik / Vulkanik", f"{persen_silisik:.1f} %")
    m3.metric("Luas Zona Prioritas (MPI > 0.60)", f"{float(np.mean(mpi_arr > 0.60) * res['area_km2']):.2f} km²")

    # 1. PETA 2D INTERAKTIF BASEMAP SATELIT
    st.subheader(f"🛰️ Peta 2D Citra Satelit & Overlay Prospeksi — {layer_pilihan}")
    img_b64 = raster_ke_base64_png(color_arr, layer_pilihan)
    koordinat_sudut = [
        [bounds.left, bounds.top],
        [bounds.right, bounds.top],
        [bounds.right, bounds.bottom],
        [bounds.left, bounds.bottom]
    ]

    fig2d = go.Figure()

    if has_float:
        for label_arah, gdf_l, warna_l in [
            (f"Proyeksi Hulu {res['az1']}° ({res['jarak_hulu']}m)", line_1, "yellow"),
            (f"Proyeksi Hulu {res['az2']}° ({res['jarak_hulu']}m)", line_2, "cyan")
        ]:
            for idx, row_l in gdf_l.iterrows():
                lx, ly = row_l.geometry.xy
                fig2d.add_trace(go.Scattermap(
                    lon=list(lx), lat=list(ly),
                    mode="lines",
                    line=dict(color=warna_l, width=3),
                    name=label_arah,
                    showlegend=(idx == 0)
                ))

        fig2d.add_trace(go.Scattermap(
            lon=df_float["lon"], lat=df_float["lat"],
            mode="markers+text",
            text=df_float["id"],
            textposition="top center",
            textfont=dict(color="white", size=11),
            marker=dict(size=10, color="red"),
            customdata=np.stack((df_float["klaster"], df_float["litologi"], df_float["elev_z"].round(1)), axis=-1),
            hovertemplate="<b>%{text}</b><br>%{customdata[0]}<br>Litologi: %{customdata[1]}<br>Elevasi: %{customdata[2]} mdpl<extra></extra>",
            name="Sampel Float Lapangan"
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
        height=600,
        margin=dict(l=0, r=0, b=0, t=10),
        map=dict(
            style="white-bg",
            layers=map_layers,
            center=dict(lat=center_lat, lon=center_lon),
            zoom=13.0
        ),
        legend=dict(bgcolor="rgba(0,0,0,0.65)", font=dict(color="white"), x=0.01, y=0.99)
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
            textposition="top center",
            marker=dict(size=6, color="red", symbol="diamond", line=dict(color="white", width=1)),
            hovertext=df_float["litologi"],
            name="Sampel Float Lapangan"
        ))

        for label_arah, gdf_l, warna_l in [
            (f"Proyeksi Hulu {res['az1']}° ({res['jarak_hulu']}m)", line_1, "yellow"),
            (f"Proyeksi Hulu {res['az2']}° ({res['jarak_hulu']}m)", line_2, "cyan")
        ]:
            for idx, row_l in gdf_l.iterrows():
                lx, ly = row_l.geometry.xy
                lz = ambil_elevasi(lx, ly)
                fig3d.add_trace(go.Scatter3d(
                    x=list(lx), y=list(ly), z=lz,
                    mode="lines",
                    line=dict(color=warna_l, width=4, dash="dash"),
                    name=label_arah,
                    showlegend=(idx == 0)
                ))

    fig3d.update_layout(
        height=680,
        margin=dict(l=0, r=0, b=0, t=30),
        scene=dict(
            xaxis_title="Longitude",
            yaxis_title="Latitude",
            zaxis_title="Elevasi (mdpl)",
            aspectmode="manual",
            aspectratio=dict(x=1, y=1, z=0.25 * z_exag)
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

    # 4. TABEL & EKSPOR DATA
    col1, col2 = st.columns([2, 1])
    with col1:
        if has_float:
            st.subheader("📋 Tabel Kalibrasi Sampel Float Lapangan")
            st.dataframe(df_float[["id", "klaster", "lat", "lon", "litologi", "bobot", "elev_z"]], use_container_width=True)
        else:
            st.subheader("ℹ️ Ringkasan Pemrosesan Tapak")
            st.write("Analisis dijalankan berbasis pemrosesan multi-satelit penuh pada poligon tapak proyek tanpa kalibrasi titik *float* lapangan.")
    with col2:
        st.subheader("💾 Ekspor Data Spasial")
        nama_file_aman = res["nama_proyek"].replace(" ", "_")
        st.download_button(
            label="⬇️ Download Multi-Band GeoTIFF (ArcGIS/QGIS)",
            data=res["tif_bytes"],
            file_name=f"Prospeksi_{nama_file_aman}.tif",
            mime="image/tiff",
            use_container_width=True
        )
        if has_float:
            st.download_button(
                label="⬇️ Download Titik Kalibrasi (.GeoJSON)",
                data=gdf_float.to_json(),
                file_name=f"Titik_Float_{nama_file_aman}.geojson",
                mime="application/json",
                use_container_width=True
            )
