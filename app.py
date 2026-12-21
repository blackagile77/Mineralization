import streamlit as st
import numpy as np
import pandas as pd
import geopandas as gpd
import plotly.graph_objects as go
import matplotlib
from matplotlib.colors import ListedColormap
from PIL import Image
import os, zipfile, tempfile, io, base64

from vision_ai import (
    buat_template_paket_lapangan_zip,
    ekstrak_paket_lapangan_zip,
    tampilkan_panel_hasil_excel_dan_ai
)
from gee_engine import jalankan_pemodelan_gee
from laporan_word import buat_laporan_teknis_docx, buat_laporan_investasi_docx

st.set_page_config(page_title="3D Prospeksi Emas, Sejarah Struktur & Geologi Satelit", layout="wide")
st.title("⛏️ Pemodelan Prospeksi Emas 2D/3D, Sejarah Struktur Bumi & Geologi Satelit")
st.caption("Arsitektur Modular: Multi-Sensor Satelit 10–15 m, Hidrologi Priority-Flood, Vision AI + Garmin 76S & Laporan Word")

PROJECT_ID_DEFAULT = "mineralization-518205"
Z_EXAG = 1.8

def raster_ke_base64_png(arr, mode_layer):
    arr_clean = np.nan_to_num(arr, nan=0.0)
    if mode_layer == "Peta Geologi & Satuan Batuan Otomatis (ESDM + Satelit)":
        norm = np.clip((arr_clean - 1.0) / 3.0, 0.0, 1.0)
        cmap = ListedColormap(["#2ecc71", "#e67e22", "#e74c3c", "#f1c40f"])
    else:
        vmin, vmax = float(np.min(arr_clean)), float(np.max(arr_clean))
        norm = (arr_clean - vmin) / max(vmax - vmin, 1e-6)
        cmap_dict = {
            "Sejarah Struktur: Hierarki Sesar Utama & Rekahan Urat": "inferno",
            "Kronologi Lahan: Batuan Tua Terdislokasi vs Penutup Muda": "viridis",
            "Indeks Gossan (Iron Oxide)": "YlOrRd",
            "Struktur Tanah & Saprolit Lempung (SoilGrids)": "YlOrBr",
            "Perubahan Bentuk Bumi & Dinamika Sesar (SAR + TPI)": "magma",
            "Indeks Kuarsa / Silika Termal (TIRS + SWIR)": "plasma",
            "Jebakan Aluvial (SPI)": "Blues"
        }
        cmap = matplotlib.colormaps[cmap_dict.get(mode_layer, "turbo")]

    img = Image.fromarray((cmap(norm) * 255).astype(np.uint8), mode="RGBA")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode("utf-8")

# SIDEBAR
with st.sidebar:
    st.header("📂 Data Proyek & Survei")
    nama_proyek = st.text_input("Nama Blok / Proyek", value="Blok Dulupi (Acuan Awal)")
    uploaded_zip = st.file_uploader("1. Upload Tapak_Proyek.zip (.shp)", type=["zip"])
    mode_float = st.radio(
        "2. Status Survei / Data Lapangan:",
        ["Acuan Dulupi", "Upload Paket Lapangan (.zip / .xlsx / .csv / .geojson)", "Belum Survei (Cari Target Otomatis dari Satelit)"]
    )

    uploaded_float = None
    if mode_float == "Upload Paket Lapangan (.zip / .xlsx / .csv / .geojson)":
        st.download_button("📥 Unduh Template Paket 3-Tab (.zip)", data=buat_template_paket_lapangan_zip(), file_name="Template_Paket_Lapangan_3Tab.zip", mime="application/zip", use_container_width=True)
        uploaded_float = st.file_uploader("Upload Paket .zip / Float (.xlsx/.csv/.geojson)", type=["zip", "xlsx", "xls", "csv", "geojson", "json"])

    uploaded_sungai = st.file_uploader("Opsional: Upload Sungai (.zip .shp / .geojson)", type=["zip", "geojson", "json"])
    st.divider()
    st.subheader("💼 Parameter Dokumen Investasi")
    nama_investor = st.text_input("Calon Mitra / Investor", value="Calon Mitra Strategis & Investor Pertambangan")
    harga_emas_usd = st.number_input("Acuan Harga Emas (USD/Oz)", min_value=1000.0, max_value=10000.0, value=2650.0, step=50.0)
    st.divider()
    layer_pilihan = st.selectbox("Layer Peta 2D & 3D", [
        "Mineral Prospectivity Index (MPI Terpadu)",
        "Peta Geologi & Satuan Batuan Otomatis (ESDM + Satelit)",
        "Sejarah Struktur: Hierarki Sesar Utama & Rekahan Urat",
        "Kronologi Lahan: Batuan Tua Terdislokasi vs Penutup Muda",
        "Struktur Tanah & Saprolit Lempung (SoilGrids)",
        "Perubahan Bentuk Bumi & Dinamika Sesar (SAR + TPI)",
        "Indeks Kuarsa / Silika Termal (TIRS + SWIR)",
        "Indeks Gossan (Iron Oxide)",
        "Jebakan Aluvial (SPI)"
    ])
    opasitas_2d = st.slider("Opasitas Overlay Peta 2D", 0.0, 1.0, 0.55, 0.05)
    tampilkan_sungai = st.checkbox("🌊 Tampilkan Sungai Utama & Anak Sungai", value=True)
    tampilkan_jalan = st.checkbox("🛣️ Tampilkan Jalan Utama & Lokal", value=True)
    jalankan = st.button("🚀 Jalankan Analisis Presisi 10–15 m", type="primary", use_container_width=True)

# EKSTRAKSI PAKET .ZIP LAPANGAN
if mode_float == "Upload Paket Lapangan (.zip / .xlsx / .csv / .geojson)" and uploaded_float is not None and uploaded_float.name.lower().endswith(".zip"):
    if st.session_state.get("last_lapangan_zip") != uploaded_float.name:
        tabs_ai, fotos_map = ekstrak_paket_lapangan_zip(uploaded_float.read())
        st.session_state["paket_data_tabs"] = tabs_ai
        st.session_state["paket_foto_map"] = fotos_map
        st.session_state["last_lapangan_zip"] = uploaded_float.name

# EKSEKUSI PEMODELAN
if jalankan:
    if not uploaded_zip:
        st.error("⚠️ Harap unggah file `Tapak_Proyek.zip` (.shp) terlebih dahulu.")
        st.stop()
    with st.spinner("Mengolah Multi-Sensor Satelit & Hidrologi Priority-Flood..."):
        try:
            tmp_shp = tempfile.mkdtemp()
            zp = os.path.join(tmp_shp, "tapak.zip")
            with open(zp, "wb") as f:
                f.write(uploaded_zip.read())
            with zipfile.ZipFile(zp, "r") as z:
                z.extractall(tmp_shp)
            shps = [os.path.join(r, f) for r, _, fs in os.walk(tmp_shp) for f in fs if f.lower().endswith(".shp") and not f.startswith("._")]
            if not shps:
                st.error("⚠️ File `.shp` tidak ditemukan di dalam ZIP.")
                st.stop()
            gdf_raw = gpd.read_file(shps[0]).to_crs("EPSG:4326")
            st.session_state["hasil_model"] = jalankan_pemodelan_gee(
                PROJECT_ID_DEFAULT, gdf_raw.to_json(), mode_float,
                uploaded_float.getvalue() if uploaded_float else None,
                uploaded_float.name if uploaded_float else "",
                st.session_state.get("paket_data_tabs"),
                st.session_state.get("paket_foto_map"),
                uploaded_sungai.getvalue() if uploaded_sungai else None,
                uploaded_sungai.name if uploaded_sungai else ""
            )
            st.session_state["gdf_tapak"] = gdf_raw
        except Exception as e:
            st.error(f"❌ Terjadi kesalahan pemrosesan: {e}")
            st.stop()

tampilkan_panel_hasil_excel_dan_ai()

if "hasil_model" in st.session_state:
    res = st.session_state["hasil_model"]
    gdf_tapak = st.session_state["gdf_tapak"]
    bounds = res["bounds"]

    map_layers = {
        "Mineral Prospectivity Index (MPI Terpadu)": (res["mpi"], "Turbo", "Skor MPI"),
        "Peta Geologi & Satuan Batuan Otomatis (ESDM + Satelit)": (res["geologi_otomatis"], [[0.0, "#2ecc71"], [0.33, "#e67e22"], [0.66, "#e74c3c"], [1.0, "#f1c40f"]], "Satuan Batuan"),
        "Sejarah Struktur: Hierarki Sesar Utama & Rekahan Urat": (res["struktur_sejarah"], "Inferno", "Struktur"),
        "Kronologi Lahan: Batuan Tua Terdislokasi vs Penutup Muda": (res["kronologi_lahan"], "Viridis", "Kronologi"),
        "Struktur Tanah & Saprolit Lempung (SoilGrids)": (res["tanah_saprolit"], "YlOrBr", "Saprolit"),
        "Perubahan Bentuk Bumi & Dinamika Sesar (SAR + TPI)": (res["perubahan_bumi"], "Magma", "Deformasi"),
        "Indeks Kuarsa / Silika Termal (TIRS + SWIR)": (res["silika"], "Plasma", "Silika"),
        "Indeks Gossan (Iron Oxide)": (res["gossan"], "YlOrRd", "Gossan"),
        "Jebakan Aluvial (SPI)": (res["aluvial"], "Blues", "Aluvial")
    }
    arr_aktif, colorscale_3d, judul_colorbar = map_layers[layer_pilihan]

    st.success(f"✅ **Pemodelan Selesai** — Luas Blok: **{res['area_km2']:.2f} km²** | Resolusi: **{res['auto_scale']} m** | Elevasi: **{np.nanmin(res['dem']):.0f} – {np.nanmax(res['dem']):.0f} mdpl**")

    c_dl1, c_dl2 = st.columns(2)
    with c_dl1:
        if st.button("📄 Siapkan Laporan Evaluasi Teknis (.docx)", use_container_width=True):
            st.session_state["doc_teknis_ready"] = buat_laporan_teknis_docx(res, nama_proyek, st.session_state.get("paket_data_tabs"), st.session_state.get("paket_foto_map"))
        if "doc_teknis_ready" in st.session_state:
            st.download_button("📥 Klik untuk Unduh Laporan Teknis (.docx)", data=st.session_state["doc_teknis_ready"], file_name=f"Laporan_Teknis_{nama_proyek.replace(' ', '_')}.docx", use_container_width=True)

    with c_dl2:
        if st.button("💼 Siapkan Dokumen Penawaran Investasi (.docx)", use_container_width=True):
            st.session_state["doc_inv_ready"] = buat_laporan_investasi_docx(res, nama_proyek, nama_investor, float(harga_emas_usd))
        if "doc_inv_ready" in st.session_state:
            st.download_button("📥 Klik untuk Unduh Penawaran Investasi (.docx)", data=st.session_state["doc_inv_ready"], file_name=f"Penawaran_Investasi_{nama_proyek.replace(' ', '_')}.docx", type="primary", use_container_width=True)

    col_2d, col_cs = st.columns([1.25, 1.0])
    with col_2d:
        st.subheader("🗺️ Peta 2D Geologi, Sungai & Akses")
        fig_2d = go.Figure()
        if opasitas_2d > 0:
            fig_2d.add_layout_image(dict(source=raster_ke_base64_png(arr_aktif, layer_pilihan), xref="x", yref="y", x=bounds.left, y=bounds.top, sizex=bounds.right - bounds.left, sizey=bounds.top - bounds.bottom, sizing="stretch", opacity=opasitas_2d, layer="above"))
        if tampilkan_sungai and res["jaringan_alur_dem"].get("alur_besar_lon"):
            fig_2d.add_trace(go.Scattermap(lon=res["jaringan_alur_dem"]["alur_besar_lon"], lat=res["jaringan_alur_dem"]["alur_besar_lat"], mode="lines", line=dict(color="#0277bd", width=3.2), name="Sungai Utama"))
        if tampilkan_jalan and res["jaringan_osm"].get("jalan_utama_lon"):
            fig_2d.add_trace(go.Scattermap(lon=res["jaringan_osm"]["jalan_utama_lon"], lat=res["jaringan_osm"]["jalan_utama_lat"], mode="lines", line=dict(color="#ffd600", width=3.0), name="Jalan Utama"))
        for geom in gdf_tapak.geometry:
            for poly in (list(geom.geoms) if hasattr(geom, "geoms") else [geom]):
                xs, ys = poly.exterior.xy
                fig_2d.add_trace(go.Scattermap(lon=list(xs), lat=list(ys), mode="lines", line=dict(color="#00e5ff", width=2.5), name="Batas Blok"))
        if not res["df_float"].empty:
            fig_2d.add_trace(go.Scattermap(lon=res["df_float"]["lon"], lat=res["df_float"]["lat"], mode="markers+text", text=res["df_float"]["id"], marker=dict(size=10, color="#ff1744"), name="Titik Float"))
            fig_2d.add_trace(go.Scattermap(lon=res["df_outcrop"]["lon_target"], lat=res["df_outcrop"]["lat_target"], mode="markers+text", text=res["df_outcrop"]["kode_target"], marker=dict(size=13, color="#00e676"), name="Target Singkapan"))
        elif not res["df_recon"].empty:
            fig_2d.add_trace(go.Scattermap(lon=res["df_recon"]["lon"], lat=res["df_recon"]["lat"], mode="markers+text", text=res["df_recon"]["kode_target"], marker=dict(size=13, color="#00e676"), name="Target Satelit (RECON)"))

        fig_2d.update_layout(map=dict(style="white-bg", layers=[dict(below="traces", sourcetype="raster", source=["https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}"])], center=dict(lat=(bounds.bottom + bounds.top) / 2, lon=(bounds.left + bounds.right) / 2), zoom=13.5), margin=dict(l=0, r=0, t=0, b=0), height=520)
        st.plotly_chart(fig_2d, use_container_width=True)

    with col_cs:
        st.subheader("📐 Penampang Melintang Topografi")
        fig_cs = go.Figure()
        fig_cs.add_trace(go.Scatter(x=res["profil_sumbu_m"], y=res["profil_elev"], mode="lines", line=dict(color="#e2e8f0", width=2.5), name="Topografi (mdpl)"))
        fig_cs.add_trace(go.Scatter(x=res["profil_sumbu_m"], y=res["batas_saprolit"], mode="lines", line=dict(color="#f59e0b", dash="dash"), fill="tonexty", name="Saprolit"))
        fig_cs.add_trace(go.Scatter(x=res["profil_sumbu_m"], y=res["estimasi_zona_bawah"], mode="lines", line=dict(color="#ef4444", dash="dot"), fill="tonexty", name="Bedrock"))
        fig_cs.update_layout(xaxis_title=res["label_sumbu_x"], yaxis_title="Elevasi (mdpl)", height=520, margin=dict(l=10, r=10, t=20, b=10))
        st.plotly_chart(fig_cs, use_container_width=True)

    st.subheader("🏔️ Model Medan 3D Interaktif")
    dem_3d = res["dem"]
    step_3d = max(1, max(dem_3d.shape) // 160)
    z_sub, c_sub = dem_3d[::step_3d, ::step_3d], arr_aktif[::step_3d, ::step_3d]
    fig_3d = go.Figure(data=[go.Surface(x=np.linspace(bounds.left, bounds.right, z_sub.shape[1]), y=np.linspace(bounds.top, bounds.bottom, z_sub.shape[0]), z=z_sub, surfacecolor=c_sub, colorscale=colorscale_3d, colorbar=dict(title=judul_colorbar, len=0.65))])
    fig_3d.update_layout(scene=dict(xaxis_title="Longitude", yaxis_title="Latitude", zaxis_title="Elevasi (mdpl)", aspectmode="manual", aspectratio=dict(x=1.2, y=1.2, z=0.45 * Z_EXAG)), height=600, margin=dict(l=0, r=0, t=10, b=0))
    st.plotly_chart(fig_3d, use_container_width=True)

    st.subheader("📋 Rekapitulasi Target & Geologi Otomatis")
    t_tgt, t_geo = st.tabs(["🎯 Daftar Titik Target", "🪨 Klasifikasi Geologi"])
    with t_tgt:
        st.dataframe(res["df_outcrop"].drop(columns=["foto_b64"], errors="ignore") if not res["df_outcrop"].empty else pd.concat([res["df_recon"], res["df_trap"]], ignore_index=True), use_container_width=True)
    with t_geo:
        st.dataframe(res["df_geologi_auto"], use_container_width=True)
