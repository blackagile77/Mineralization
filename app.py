import streamlit as st
import hmac
import inspect
import ee
import geemap
import numpy as np
import pandas as pd
import geopandas as gpd
import fiona
import rasterio
from rasterio.io import MemoryFile
import plotly.graph_objects as go
import os, io, glob, time, random, hashlib, zipfile, tempfile, urllib.request, urllib.error, importlib
from PIL import Image
from google import genai
from google.genai import types

import laporan_word
import vision_ai
import peta_kartografi
from peta_kartografi import (
    DAFTAR_PILIHAN_PETA,
    render_peta_pilihan,
    ekspor_semua_peta_zip
)
from vision_ai import (
    buat_template_paket_lapangan_zip,
    ekspor_paket_tabs_ke_excel,
    ekspor_paket_tabs_ke_zip,
    ekstrak_paket_lapangan_zip,
    kolom_perlu_ai,
    proses_ulang_ai_paket_tabs,
    render_form_input_lapangan_web,
    sel_kosong,
    standarisasi_kebulatan
)
from gee_engine import (
    PROJECT_ID_DEFAULT, BUFFER_M, RESOLUSI_M, AZ1, AZ2, JARAK_HULU, Z_EXAG,
    W_IRON, W_CLAY, W_SILICA, W_STRUCT, W_HISTORY, W_DEFORM, W_SOIL, W_KONTAK, W_PROX,
    koneksi_gee,
    siapkan_masker_landsat_tirs,
    klasifikasi_litologi_terkoreksi,
    hitung_kedalaman_saprolit_bedrock,
    jarak_geodesik_m,
    baca_sungai_upload,
    ambil_jaringan_jalan_dan_sungai_osm,
    ekstrak_alur_sungai_dem_halus,
    proses_input_float,
    ambil_geologi_otomatis_esdm_dan_satelit,
    buat_proyeksi_hulu,
    deteksi_target_belum_survei,
    gabungkan_outcrop_berdekatan,
    lacak_singkapan_berbasis_data,
    raster_ke_base64_png
)

# 1. Konfigurasi Halaman (Wajib pertama kali dipanggil)
st.set_page_config(page_title="3D Prospeksi Emas, Sejarah Struktur & Geologi Satelit", layout="wide")


def _panggil_dengan_opsional(func, *args, **kwargs):
    """Memanggil fungsi dengan keyword argument opsional hanya jika didukung signature-nya."""
    sig = inspect.signature(func)
    params = sig.parameters
    accepts_var_kw = any(p.kind == inspect.Parameter.VAR_KEYWORD for p in params.values())
    filtered_kwargs = kwargs if accepts_var_kw else {k: v for k, v in kwargs.items() if k in params}
    return func(*args, **filtered_kwargs)


def _baca_vektor_terstandar(path_file):
    ext = os.path.splitext(path_file)[1].lower()
    if ext == ".kml":
        try:
            layers_kml = fiona.listlayers(path_file)
            gdfs = []
            for lyr in layers_kml:
                try:
                    g_part = gpd.read_file(path_file, driver="KML", layer=lyr)
                    if g_part is not None and not g_part.empty:
                        gdfs.append(g_part)
                except Exception:
                    continue
            gdf = pd.concat(gdfs, ignore_index=True) if gdfs else gpd.read_file(path_file)
        except Exception:
            gdf = gpd.read_file(path_file)
    else:
        gdf = gpd.read_file(path_file)

    if gdf is None or gdf.empty:
        return None
    gdf = gdf[gdf.geometry.notnull() & ~gdf.geometry.is_empty].copy()
    if gdf.empty:
        return None
    if gdf.crs is None:
        gdf = gdf.set_crs("EPSG:4326")
    elif str(gdf.crs).upper() not in ("EPSG:4326", "OGC:CRS84"):
        gdf = gdf.to_crs("EPSG:4326")
    return gdf


def _muat_tapak_proyek_upload(uploaded_files, tmp_dir):
    """
    Membaca batas tapak proyek dari:
    - .zip (berisi .shp/.shx/.dbf/.prj atau .kml/.kmz)
    - .kml
    - .kmz
    - .shp (tunggal maupun multi-file bersama .shx, .dbf, .prj, .cpg)
    Mengembalikan tuple (gdf_roi, nama_sumber_display).
    """
    if not uploaded_files:
        return None, ""

    files_list = uploaded_files if isinstance(uploaded_files, list) else [uploaded_files]
    files_list = [f for f in files_list if f is not None]
    if not files_list:
        return None, ""

    tapak_dir = os.path.join(tmp_dir, "tapak_input")
    os.makedirs(tapak_dir, exist_ok=True)

    saved_paths = []
    for uf in files_list:
        safe_name = os.path.basename(uf.name)
        dst = os.path.join(tapak_dir, safe_name)
        with open(dst, "wb") as f:
            f.write(uf.getvalue())
        saved_paths.append(dst)

    # Ekstrak jika ada .zip atau .kmz
    for idx_p, p_file in enumerate(list(saved_paths)):
        low = p_file.lower()
        if low.endswith(".zip") or low.endswith(".kmz"):
            sub_dir = os.path.join(tapak_dir, f"ekstrak_{idx_p}")
            os.makedirs(sub_dir, exist_ok=True)
            with zipfile.ZipFile(p_file, "r") as zf:
                zf.extractall(sub_dir)
            for root, _, fns in os.walk(sub_dir):
                for fn in fns:
                    if not fn.startswith("._"):
                        saved_paths.append(os.path.join(root, fn))

    kandidat_shp = [p for p in saved_paths if p.lower().endswith(".shp") and not os.path.basename(p).startswith("._")]
    kandidat_kml = [p for p in saved_paths if p.lower().endswith(".kml") and not os.path.basename(p).startswith("._")]

    target_path = None
    if kandidat_shp:
        target_path = kandidat_shp[0]
        # Peringatan jika .shp diunggah sendirian tanpa .shx / .dbf
        base_no_ext = os.path.splitext(target_path)[0]
        if not os.path.exists(base_no_ext + ".shx"):
            os.environ["SHAPE_RESTORE_SHX"] = "YES"
    elif kandidat_kml:
        target_path = kandidat_kml[0]
    else:
        raise ValueError(
            "File vektor valid (.shp, .kml, .kmz, atau .zip berisi SHP/KML) tidak ditemukan pada unggahan."
        )

    gdf_roi = _baca_vektor_terstandar(target_path)
    if gdf_roi is None or gdf_roi.empty:
        raise ValueError(f"Geometri di dalam `{os.path.basename(target_path)}` kosong atau tidak valid.")

    # Konversi geometri 3D (Z) ke 2D & sederhanakan ringan agar GEE stabil
    gdf_roi["geometry"] = gpd.GeoSeries.from_wkb(
        gdf_roi.geometry.to_wkb(output_dimension=2),
        crs="EPSG:4326"
    ).simplify(0.0001)
    gdf_roi = gdf_roi[gdf_roi.geometry.notnull() & ~gdf_roi.geometry.is_empty].copy()

    # Jika pengguna hanya mengunggah titik/garis di KML/KMZ/SHP, beri buffer kecil agar punya poligon area
    if gdf_roi.geom_type.isin(["Point", "MultiPoint", "LineString", "MultiLineString"]).all():
        gdf_utm = gdf_roi.to_crs(gdf_roi.estimate_utm_crs())
        gdf_utm["geometry"] = gdf_utm.geometry.buffer(150.0)
        gdf_roi = gdf_utm.to_crs("EPSG:4326")

    nama_sumber = ", ".join([f.name for f in files_list[:3]])
    if len(files_list) > 3:
        nama_sumber += f" (+{len(files_list) - 3} file)"
    return gdf_roi, nama_sumber


@st.cache_data(show_spinner=False)
def muat_layers_regulasi_lokal(folder_candidates=("data/regulasi", "regulasi", "assets/regulasi")):
    """Memuat layer vektor regulasi (13-18) dari folder lokal jika tersedia."""
    pola_map = {
        "13": ["*kawasan*hutan*", "*kh*", "*sk_kh*", "*sigap*"],
        "14": ["*kawasan*lain*", "*apl*", "*sekitar*"],
        "15": ["*piaps*"],
        "16": ["*pippib*"],
        "17": ["*pptpkh*"],
        "18": ["*rtrw*", "*pola_ruang*"],
    }
    layers = {}
    for folder in folder_candidates:
        if not os.path.isdir(folder):
            continue
        for kode, polas in pola_map.items():
            if kode in layers:
                continue
            berkas = []
            for p in polas:
                for ext in ("shp", "geojson", "json", "gpkg", "kml"):
                    berkas.extend(glob.glob(os.path.join(folder, f"{p}.{ext}")))
            berkas = [b for b in berkas if not os.path.basename(b).startswith("._")]
            for b_path in berkas:
                try:
                    gdf = _baca_vektor_terstandar(b_path)
                    if gdf is not None:
                        layers[kode] = gdf
                        break
                except Exception:
                    continue
    return layers


def _ekstrak_layers_regulasi_upload(uploaded_reg_zip):
    """Mengekstrak arsip .zip/.kmz atau .kml layer regulasi (opsional) ke dict kode '13'..'18'."""
    if uploaded_reg_zip is None:
        return {}
    layers = {}
    pola_map = {
        "13": ("kawasan", "hutan", "kh", "sigap"),
        "14": ("kawasan_lain", "lain", "apl"),
        "15": ("piaps",),
        "16": ("pippib",),
        "17": ("pptpkh",),
        "18": ("rtrw", "pola_ruang"),
    }
    with tempfile.TemporaryDirectory() as tdir:
        raw_path = os.path.join(tdir, os.path.basename(uploaded_reg_zip.name))
        with open(raw_path, "wb") as f:
            f.write(uploaded_reg_zip.getvalue())
        if raw_path.lower().endswith((".zip", ".kmz")):
            with zipfile.ZipFile(raw_path, "r") as zf:
                zf.extractall(tdir)
        kandidat = [
            os.path.join(root, fn)
            for root, _, files in os.walk(tdir)
            for fn in files
            if not fn.startswith("._") and fn.lower().endswith((".shp", ".geojson", ".json", ".gpkg", ".kml"))
        ]
        for kode, keys in pola_map.items():
            for path_f in kandidat:
                low = os.path.basename(path_f).lower()
                if any(k in low for k in keys):
                    try:
                        gdf = _baca_vektor_terstandar(path_f)
                        if gdf is not None:
                            layers[kode] = gdf
                            break
                    except Exception:
                        continue
    return layers


def _ambil_titik_referensi_shp(gdf_roi, bounds):
    """Mengambil titik representatif dari poligon tapak (fallback ke titik tengah bounds)."""
    if gdf_roi is not None and not getattr(gdf_roi, "empty", True):
        try:
            geom = gdf_roi.geometry.unary_union
            pt = geom.representative_point()
            if pt is not None and np.isfinite(pt.x) and np.isfinite(pt.y):
                return float(pt.x), float(pt.y)
        except Exception:
            pass
    if hasattr(bounds, "left"):
        left, right, bottom, top = float(bounds.left), float(bounds.right), float(bounds.bottom), float(bounds.top)
    else:
        left, right, bottom, top = [float(x) for x in bounds]
    return 0.5 * (left + right), 0.5 * (bottom + top)


def _siapkan_alamat_kartografi_sesi(nama_proyek, bounds, gdf_roi=None, alamat_manual=""):
    """Menyelesaikan dan men-cache alamat lengkap dari tapak / geocode di session_state."""
    manual_clean = " ".join(str(alamat_manual or "").split()).strip()
    if manual_clean:
        return manual_clean

    lon_c, lat_c = _ambil_titik_referensi_shp(gdf_roi, bounds)
    cache_key = f"_alamat_shp_{nama_proyek}_{round(lat_c, 3)}_{round(lon_c, 3)}"
    if cache_key not in st.session_state:
        resolver = getattr(peta_kartografi, "_resolve_alamat_otomatis_shp", None)
        if callable(resolver):
            st.session_state[cache_key] = resolver(nama_proyek, bounds, gdf_roi=gdf_roi, alamat_lengkap=None)
        else:
            st.session_state[cache_key] = None
    return st.session_state[cache_key]


def hitung_extent_analisis_penuh(minx, miny, maxx, maxy, scale_factor=1.18):
    """Memperluas kotak analisis GEE agar pas 1:1 dengan bingkai main map kartografi (16 x 9.8 in)."""
    cx = 0.5 * (float(minx) + float(maxx))
    cy = 0.5 * (float(miny) + float(maxy))
    w = max((float(maxx) - float(minx)) * float(scale_factor), 1e-4)
    h = max((float(maxy) - float(miny)) * float(scale_factor), 1e-4)

    target_aspect = (0.702 * 16.0) / (0.876 * 9.8)
    cos_lat = max(float(np.cos(np.radians(cy))), 1e-3)
    geo_ratio = (w * cos_lat) / max(h, 1e-6)
    if geo_ratio < target_aspect:
        w = (h * target_aspect) / cos_lat
    elif geo_ratio > target_aspect * 1.35:
        h = (w * cos_lat) / (target_aspect * 1.25)

    return [cx - 0.5 * w, cy - 0.5 * h, cx + 0.5 * w, cy + 0.5 * h]


def potong_raster_ke_bounds_blok(arr, transform_full, bounds_blok):
    """Memotong array raster analisis penuh ke bounding box blok asli untuk statistik / 3D / profil."""
    rows, cols = arr.shape
    c0 = int(np.clip(np.floor((bounds_blok.left - transform_full.c) / transform_full.a), 0, cols - 1))
    c1 = int(np.clip(np.ceil((bounds_blok.right - transform_full.c) / transform_full.a), c0 + 2, cols))
    r0 = int(np.clip(np.floor((bounds_blok.top - transform_full.f) / transform_full.e), 0, rows - 1))
    r1 = int(np.clip(np.ceil((bounds_blok.bottom - transform_full.f) / transform_full.e), r0 + 2, rows))
    sub = arr[r0:r1, c0:c1]
    sub_transform = rasterio.Affine(
        transform_full.a, transform_full.b, transform_full.c + c0 * transform_full.a,
        transform_full.d, transform_full.e, transform_full.f + r0 * transform_full.e,
    )
    return sub, sub_transform


def _kumpulkan_observasi_lapangan_aktif() -> pd.DataFrame:
    """Menggabungkan koordinat observasi lapangan dari paket 3-tab (Float/Tebing/Profil Tanah) jika tersedia."""
    tabs_obs = st.session_state.get("paket_data_tabs", {})
    if not tabs_obs:
        return pd.DataFrame()
    kumpulan = []
    for k_tab, label_klaster, col_lit in [
        ("1_Data_Float", "Observasi Float", "litologi"),
        ("2_Singkapan_Tebing", "Singkapan Tebing", "litologi"),
        ("3_Profil_Tanah", "Profil Tanah", "warna_tanah"),
    ]:
        df_sub = tabs_obs.get(k_tab, pd.DataFrame())
        if isinstance(df_sub, pd.DataFrame) and not df_sub.empty and {"lat", "lon"}.issubset(df_sub.columns):
            tmp = df_sub.copy()
            tmp["lat"] = pd.to_numeric(tmp["lat"], errors="coerce")
            tmp["lon"] = pd.to_numeric(tmp["lon"], errors="coerce")
            tmp = tmp.dropna(subset=["lat", "lon"])
            for _, r_o in tmp.iterrows():
                kumpulan.append({
                    "id": str(r_o.get("id", f"OBS-{len(kumpulan)+1:02d}")),
                    "klaster": str(r_o.get("klaster", label_klaster)),
                    "lat": float(r_o["lat"]),
                    "lon": float(r_o["lon"]),
                    "litologi": str(r_o.get(col_lit, label_klaster)),
                })
    return pd.DataFrame(kumpulan)


# ==============================================================================
# HELPER MODE HEMAT TOKEN, CACHING & ANTI-ERROR 503/404 UNTUK VISION AI
# ==============================================================================
def siapkan_gambar_hemat_token(pil_img, max_sisi=768, kualitas_jpeg=75):
    if pil_img is None:
        return None
    img_copy = pil_img.convert("RGB").copy()
    img_copy.thumbnail((max_sisi, max_sisi), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    img_copy.save(buf, format="JPEG", quality=kualitas_jpeg, optimize=True)
    buf.seek(0)
    return Image.open(buf)


def _buat_kunci_cache_ai(prompt_teks, daftar_gambar):
    hasher = hashlib.md5(prompt_teks.encode("utf-8"))
    for img in daftar_gambar:
        if img is not None:
            buf = io.BytesIO()
            img.save(buf, format="JPEG", quality=60)
            hasher.update(buf.getvalue())
    return hasher.hexdigest()


def panggil_gemini_hemat(prompt_teks, daftar_gambar=None, client=None, max_retries=3):
    if "cache_respon_ai" not in st.session_state:
        st.session_state["cache_respon_ai"] = {}

    if client is None:
        api_key = st.secrets.get("GEMINI_API_KEY") or os.environ.get("GEMINI_API_KEY", "")
        if not api_key:
            raise RuntimeError("GEMINI_API_KEY belum diatur pada st.secrets atau environment variable.")
        client = genai.Client(api_key=api_key)

    mode_hemat_aktif = st.session_state.get("ai_mode_hemat", True)
    max_sisi = 768 if mode_hemat_aktif else 1024
    kualitas_jpg = 75 if mode_hemat_aktif else 85
    max_out_tokens = 320 if mode_hemat_aktif else 650

    daftar_gambar = [g for g in (daftar_gambar or []) if g is not None]
    gambar_siap = [siapkan_gambar_hemat_token(g, max_sisi=max_sisi, kualitas_jpeg=kualitas_jpg) for g in daftar_gambar]

    cache_key = _buat_kunci_cache_ai(f"{mode_hemat_aktif}:{prompt_teks}", gambar_siap)
    if cache_key in st.session_state["cache_respon_ai"]:
        return st.session_state["cache_respon_ai"][cache_key]

    if mode_hemat_aktif:
        prompt_final = (
            f"{prompt_teks.strip()}\n\n"
            "ATURAN OUTPUT HEMAT TOKEN: Jawab langsung dalam 3-4 kalimat padat bahasa Indonesia baku "
            "(1: litologi & tekstur megaskopis, 2: mineral bijih/sulfida/urat, "
            "3: alterasi & pelapukan, 4: implikasi jarak sumber & rekomendasi). "
            "Tanpa pembuka, tanpa poin-poin, maksimal 90 kata."
        )
        model_standar = [
            "gemini-2.5-flash-lite",
            "gemini-2.5-flash",
            "gemini-3-flash-preview",
            "gemini-3.8-flash",
        ]
    else:
        prompt_final = prompt_teks.strip()
        model_standar = [
            "gemini-2.5-flash",
            "gemini-3-flash-preview",
            "gemini-3.8-flash",
            "gemini-2.5-flash-lite",
        ]

    model_dinamis = []
    try:
        for m in client.models.list():
            nama = getattr(m, "name", "").replace("models/", "")
            aksi = getattr(m, "supported_actions", []) or []
            if "gemini" in nama.lower() and "flash" in nama.lower() and ("generateContent" in aksi or not aksi):
                if not any(x in nama.lower() for x in ["2.0", "1.5", "embedding", "imagen", "veo", "tts", "audio", "live"]):
                    model_dinamis.append(nama)
    except Exception:
        pass

    daftar_model = list(dict.fromkeys(model_standar + model_dinamis))
    contents = [prompt_final] + gambar_siap

    konfigurasi_ai = types.GenerateContentConfig(
        temperature=0.2,
        max_output_tokens=max_out_tokens,
        thinking_config=types.ThinkingConfig(thinking_budget=0),
    )

    error_terakhir = None
    for model_name in daftar_model:
        for attempt in range(max_retries):
            try:
                response = client.models.generate_content(
                    model=model_name,
                    contents=contents,
                    config=konfigurasi_ai,
                )
                if response and getattr(response, "text", None):
                    hasil_bersih = response.text.strip()
                    st.session_state["cache_respon_ai"][cache_key] = hasil_bersih
                    return hasil_bersih
            except Exception as e:
                error_terakhir = e
                err_str = str(e)
                if any(k in err_str for k in ["503", "UNAVAILABLE", "429", "RESOURCE_EXHAUSTED", "high demand"]):
                    if attempt < max_retries - 1:
                        time.sleep((2 ** attempt) + random.uniform(0.5, 1.3))
                        continue
                    break
                if any(k in err_str for k in ["404", "NOT_FOUND", "400", "INVALID_ARGUMENT"]):
                    break
                raise e

    raise RuntimeError(f"Semua model Gemini aktif sedang sibuk sementara: {error_terakhir}")


vision_ai.panggil_gemini_hemat = panggil_gemini_hemat
vision_ai.siapkan_gambar_hemat_token = siapkan_gambar_hemat_token


# ==============================================================================
# HELPER PEMOTONG GARIS SUNGAI / JALAN KE DALAM BOUNDS AGAR 3D RAPI
# ==============================================================================
def potong_garis_ke_bounds(lons, lats, bounds):
    if not lons or not lats:
        return [], []
    out_lon, out_lat = [], []
    for lo, la in zip(lons, lats):
        if lo is None or la is None:
            if out_lon and out_lon[-1] is not None:
                out_lon.append(None)
                out_lat.append(None)
            continue
        if bounds.left <= lo <= bounds.right and bounds.bottom <= la <= bounds.top:
            out_lon.append(lo)
            out_lat.append(la)
        else:
            if out_lon and out_lon[-1] is not None:
                out_lon.append(None)
                out_lat.append(None)
    return out_lon, out_lat


# ==============================================================================
# SISTEM AUTENTIKASI / GERBANG PASSWORD MASUK WEB
# ==============================================================================
def cek_password():
    def verifikasi_password():
        password_target = st.secrets.get("APP_PASSWORD", "geologi2026")
        if hmac.compare_digest(st.session_state["input_password"], password_target):
            st.session_state["terautentikasi"] = True
            del st.session_state["input_password"]
        else:
            st.session_state["terautentikasi"] = False

    if st.session_state.get("terautentikasi", False):
        return True

    st.markdown("<br><br>", unsafe_allow_html=True)
    col_kiri, col_tengah, col_kanan = st.columns([1, 1.4, 1])
    with col_tengah:
        st.markdown("## 🔒 Akses Terbatas")
        st.markdown("#### ⛏️ Sistem Pemodelan Prospeksi Emas & Geologi Satelit")
        st.info("Masukkan kata sandi untuk mengakses dashboard analisis, pemodelan 2D/3D, dan Vision AI.")

        with st.form("form_login_geologi"):
            st.text_input(
                "Kata Sandi (Password)",
                type="password",
                key="input_password",
                placeholder="Masukkan kata sandi..."
            )
            tombol_masuk = st.form_submit_button("Masuk ke Aplikasi", type="primary", use_container_width=True)

        if tombol_masuk:
            verifikasi_password()
            if st.session_state.get("terautentikasi"):
                st.rerun()
            else:
                st.error("❌ Kata sandi salah. Silakan periksa kembali dan coba lagi.")

    return False


if not cek_password():
    st.stop()

# ==============================================================================
# JUDUL UTAMA APLIKASI
# ==============================================================================
st.title("⛏️ Pemodelan Prospeksi Emas 2D/3D, Sejarah Struktur Bumi & Geologi Satelit")
st.caption("Integrasi Multi-Sensor: Resolusi Tinggi 10–15 m, Hidrologi Priority-Flood & Spektral, Input Form Web / Paket 3-Tab + Auto-Fill Vision AI + Garmin 76S & Laporan Word Lengkap")


# ==============================================================================
# PANEL TAMPILAN HASIL DATA, GALERI FOTO & ANALISIS AI LANGSUNG DI WEB
# ==============================================================================
def tampilkan_panel_hasil_excel_dan_ai():
    if "paket_data_tabs" not in st.session_state or not st.session_state["paket_data_tabs"]:
        return

    tabs_ai = st.session_state["paket_data_tabs"]
    foto_map = st.session_state.get("paket_foto_map", {})

    ada_isi = any(
        (k in tabs_ai and isinstance(tabs_ai[k], pd.DataFrame) and not tabs_ai[k].empty)
        for k in ["1_Data_Float", "2_Singkapan_Tebing", "3_Profil_Tanah"]
    )
    if not ada_isi:
        return

    jml_perlu_retry = 0
    for k_tab in ["1_Data_Float", "2_Singkapan_Tebing", "3_Profil_Tanah"]:
        df_cek = tabs_ai.get(k_tab, pd.DataFrame())
        if not df_cek.empty and "interpretasi_ai" in df_cek.columns:
            jml_perlu_retry += sum(kolom_perlu_ai(v) for v in df_cek["interpretasi_ai"])

    st.subheader("🤖 Hasil Data Lapangan & Interpretasi Vision AI + Garmin 76S")
    st.caption("Seluruh koordinat & foto tersimpan aman di sesi ini. Gunakan tombol **Unduh Paket Lengkap (.zip + Foto)** di bawah untuk menyimpan seluruh tabel, foto, dan hasil AI agar siap diunggah kembali kapan saja tanpa generate ulang.")

    if jml_perlu_retry > 0:
        st.warning(f"⚠️ Terdapat **{jml_perlu_retry}** baris data yang hasil Vision AI-nya gagal/dilewati. Klik tombol **Generate Ulang AI (Gagal / Kosong)** untuk mencoba ulang menggunakan foto & koordinat yang sudah tersimpan.")

    col_ai_btn1, col_ai_btn2, col_ai_btn3 = st.columns([1.4, 1.4, 1.2])
    with col_ai_btn1:
        if st.button("🔄 Generate Ulang AI (Gagal / Kosong)", type="primary", use_container_width=True, key="btn_retry_gagal"):
            tabs_baru, ok, gagal = proses_ulang_ai_paket_tabs(tabs_ai, foto_map, paksa_semua=False)
            st.session_state["paket_data_tabs"] = tabs_baru
            st.session_state.pop("docx_bytes_siap", None)
            if gagal > 0:
                st.error(f"Selesai: {ok} berhasil, masih ada {gagal} gagal. Silakan coba ulang beberapa detik lagi.")
            else:
                st.success("✅ Semua data berhasil dianalisis ulang oleh Vision AI!")
            st.rerun()

    with col_ai_btn2:
        if st.button("♻️ Generate Ulang Semua Analisis AI", use_container_width=True, key="btn_retry_semua"):
            tabs_baru, ok, gagal = proses_ulang_ai_paket_tabs(tabs_ai, foto_map, paksa_semua=True)
            st.session_state["paket_data_tabs"] = tabs_baru
            st.session_state.pop("docx_bytes_siap", None)
            if gagal > 0:
                st.warning(f"Selesai: {ok} berhasil, {gagal} gagal.")
            else:
                st.success(f"✅ Seluruh {ok} baris data berhasil di-generate ulang!")
            st.rerun()

    with col_ai_btn3:
        if st.button("🧹 Bersihkan Cache AI", use_container_width=True, key="btn_clear_cache_ai"):
            st.session_state["cache_respon_ai"] = {}
            st.toast("Cache AI dibersihkan. Klik Generate Ulang untuk meminta respons baru dari Gemini.")

    t1, t2, t3 = st.tabs([
        "1️⃣ Data Float & Lup 10x",
        "2️⃣ Singkapan Tebing & Garmin 76S",
        "3️⃣ Profil Tanah (Munsell)"
    ])

    with t1:
        if "1_Data_Float" in tabs_ai and not tabs_ai["1_Data_Float"].empty:
            tabs_ai["1_Data_Float"] = st.data_editor(tabs_ai["1_Data_Float"], use_container_width=True, key="web_ed_t1")
            for idx_r, r in tabs_ai["1_Data_Float"].iterrows():
                fn_m = str(r.get("foto_makro", "")).strip().lower()
                fn_l = str(r.get("foto_lup", "")).strip().lower()
                gagal_baris = kolom_perlu_ai(r.get("interpretasi_ai"))
                if fn_m in foto_map or fn_l in foto_map or not sel_kosong(r.get("interpretasi_ai")):
                    ikon_status = "⚠️" if gagal_baris else "🔍"
                    with st.expander(f"{ikon_status} Detail Float & AI: {r.get('id', '-')} — {r.get('litologi', '-')} ({r.get('kebulatan', '-')})", expanded=gagal_baris):
                        c_img1, c_img2, c_txt = st.columns([1, 1, 2])
                        if fn_m in foto_map:
                            c_img1.image(foto_map[fn_m]["pil"], caption=f"Makro: {fn_m}", use_container_width=True)
                        if fn_l in foto_map:
                            c_img2.image(foto_map[fn_l]["pil"], caption=f"Lup 10x: {fn_l}", use_container_width=True)
                        c_txt.markdown(
                            f"**Koordinat:** `{r.get('lat', '-')}, {r.get('lon', '-')}` | **Bobot:** `{r.get('bobot', '-')}`\n\n"
                            f"**Interpretasi Geologi AI:**\n\n{r.get('interpretasi_ai', '-')}"
                        )
                        if c_txt.button(f"🔄 Coba Ulang AI untuk {r.get('id', idx_r)}", key=f"retry_t1_{idx_r}"):
                            tabs_baru, _, _ = proses_ulang_ai_paket_tabs(tabs_ai, foto_map, target_tab="1_Data_Float", target_idx=idx_r)
                            st.session_state["paket_data_tabs"] = tabs_baru
                            st.session_state.pop("docx_bytes_siap", None)
                            st.rerun()
        else:
            st.info("Belum ada baris data pada Tab 1 (1_Data_Float).")

    with t2:
        if "2_Singkapan_Tebing" in tabs_ai and not tabs_ai["2_Singkapan_Tebing"].empty:
            tabs_ai["2_Singkapan_Tebing"] = st.data_editor(tabs_ai["2_Singkapan_Tebing"], use_container_width=True, key="web_ed_t2")
            for idx_r, r in tabs_ai["2_Singkapan_Tebing"].iterrows():
                fn_t = str(r.get("foto_tebing", "")).strip().lower()
                fn_u = str(r.get("foto_detail_urat", "")).strip().lower()
                fn_g = str(r.get("foto_garmin", "")).strip().lower()
                gagal_baris = kolom_perlu_ai(r.get("interpretasi_ai"))
                if any(k in foto_map for k in [fn_t, fn_u, fn_g]) or not sel_kosong(r.get("interpretasi_ai")):
                    ikon_status = "⚠️" if gagal_baris else "🧗"
                    with st.expander(f"{ikon_status} Detail Tebing & Garmin: {r.get('id', '-')} — {r.get('strike_dip', '-')} ({r.get('tipe_alterasi', '-')})", expanded=gagal_baris):
                        c_t1, c_t2, c_t3, c_ttxt = st.columns([1, 1, 1, 2])
                        if fn_t in foto_map:
                            c_t1.image(foto_map[fn_t]["pil"], caption="Singkapan Tebing", use_container_width=True)
                        if fn_u in foto_map:
                            c_t2.image(foto_map[fn_u]["pil"], caption="Detail Urat", use_container_width=True)
                        if fn_g in foto_map:
                            c_t3.image(foto_map[fn_g]["pil"], caption="Layar Garmin 76S", use_container_width=True)
                        c_ttxt.markdown(
                            f"**Koordinat Terbaca:** `{r.get('lat', '-')}, {r.get('lon', '-')}`\n\n"
                            f"**Litologi:** {r.get('litologi', '-')} | **Strike/Dip:** `{r.get('strike_dip', '-')}`\n\n"
                            f"**Analisis Struktur AI:**\n\n{r.get('interpretasi_ai', '-')}"
                        )
                        if c_ttxt.button(f"🔄 Coba Ulang AI untuk {r.get('id', idx_r)}", key=f"retry_t2_{idx_r}"):
                            tabs_baru, _, _ = proses_ulang_ai_paket_tabs(tabs_ai, foto_map, target_tab="2_Singkapan_Tebing", target_idx=idx_r)
                            st.session_state["paket_data_tabs"] = tabs_baru
                            st.session_state.pop("docx_bytes_siap", None)
                            st.rerun()
        else:
            st.info("Belum ada baris data pada Tab 2 (2_Singkapan_Tebing).")

    with t3:
        if "3_Profil_Tanah" in tabs_ai and not tabs_ai["3_Profil_Tanah"].empty:
            tabs_ai["3_Profil_Tanah"] = st.data_editor(tabs_ai["3_Profil_Tanah"], use_container_width=True, key="web_ed_t3")
            for idx_r, r in tabs_ai["3_Profil_Tanah"].iterrows():
                fn_p = str(r.get("foto_profil_tanah", "")).strip().lower()
                gagal_baris = kolom_perlu_ai(r.get("interpretasi_ai"))
                if fn_p in foto_map or not sel_kosong(r.get("interpretasi_ai")):
                    ikon_status = "⚠️" if gagal_baris else "🌱"
                    with st.expander(f"{ikon_status} Detail Profil Tanah: {r.get('id', '-')} — {r.get('warna_tanah', '-')} ({r.get('tekstur', '-')})", expanded=gagal_baris):
                        c_p1, c_ptxt = st.columns([1, 2.5])
                        if fn_p in foto_map:
                            c_p1.image(foto_map[fn_p]["pil"], caption=f"Profil Tanah: {fn_p}", use_container_width=True)
                        c_ptxt.markdown(
                            f"**Koordinat:** `{r.get('lat', '-')}, {r.get('lon', '-')}` | **Kedalaman:** `{r.get('kedalaman_cm', '-')} cm`\n\n"
                            f"**Warna Munsell:** {r.get('warna_tanah', '-')} | **Tekstur:** {r.get('tekstur', '-')}\n\n"
                            f"**Analisis Pedologi AI:**\n\n{r.get('interpretasi_ai', '-')}"
                        )
                        if c_ptxt.button(f"🔄 Coba Ulang AI untuk {r.get('id', idx_r)}", key=f"retry_t3_{idx_r}"):
                            tabs_baru, _, _ = proses_ulang_ai_paket_tabs(tabs_ai, foto_map, target_tab="3_Profil_Tanah", target_idx=idx_r)
                            st.session_state["paket_data_tabs"] = tabs_baru
                            st.session_state.pop("docx_bytes_siap", None)
                            st.rerun()
        else:
            st.info("Belum ada baris data pada Tab 3 (3_Profil_Tanah).")

    st.session_state["paket_data_tabs"] = tabs_ai
    sig_editor = str({
        k: tabs_ai[k].drop(columns=["foto_b64"], errors="ignore").to_dict()
        for k in ["1_Data_Float", "2_Singkapan_Tebing", "3_Profil_Tanah"]
        if k in tabs_ai and isinstance(tabs_ai[k], pd.DataFrame)
    })
    if st.session_state.get("_sig_editor_lama") != sig_editor:
        st.session_state["_sig_editor_lama"] = sig_editor
        st.session_state.pop("docx_bytes_siap", None)
        st.session_state.pop("zip_semua_peta", None)

    col_exp1, col_exp2, col_exp3 = st.columns([1.3, 1.3, 1])
    with col_exp1:
        st.download_button(
            label="📦 Unduh Paket Lengkap (.zip + Foto)",
            data=ekspor_paket_tabs_ke_zip(tabs_ai, foto_map),
            file_name="Paket_Data_Lapangan_Lengkap_AI.zip",
            mime="application/zip",
            type="primary",
            use_container_width=True
        )
    with col_exp2:
        st.download_button(
            label="📥 Unduh Excel Hasil Auto-Fill AI (.xlsx)",
            data=ekspor_paket_tabs_ke_excel(tabs_ai),
            file_name="Hasil_Data_Lapangan_AutoFill_AI.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
    with col_exp3:
        if st.button("🗑️ Kosongkan Semua Input Data Lapangan", use_container_width=True):
            for k_pop in ["paket_data_tabs", "paket_foto_map", "last_lapangan_zip", "docx_bytes_siap", "zip_semua_peta", "_sig_editor_lama"]:
                st.session_state.pop(k_pop, None)
            st.rerun()
    st.divider()


# ==============================================================================
# SIDEBAR UI
# ==============================================================================
OPSI_MODE_FORM_WEB = "Input Langsung di Web (Form + Foto Satu per Satu)"
OPSI_MODE_UPLOAD = "Upload Paket Lapangan (.zip / .xlsx / .csv / .geojson)"

with st.sidebar:
    st.header("📂 Data Proyek & Survei")
    nama_proyek = st.text_input("Nama Blok / Proyek", value="Blok Dulupi (Acuan Awal)")
    judul_project_input = st.text_input(
        "Judul Project (Kartografi)",
        value="",
        placeholder="Kosong = judul standar otomatis dari Nama Proyek"
    )
    alamat_manual_input = st.text_input(
        "Alamat Lengkap (Kartografi)",
        value="",
        placeholder="Kosong = otomatis dari atribut SHP / lokasi koordinat"
    )
    digambar_oleh_kartografi = st.text_input(
        "Digambar Oleh (Kartografi)",
        value=st.session_state.get("digambar_oleh_kartografi", "Alwi Assalam"),
        placeholder="Tulis nama siapa saja, misal: Alwi Assalam",
        key="digambar_oleh_kartografi",
        help="Tampil di kotak 'DIGAMBAR OLEH' pada seluruh peta kartografi."
    )
    uploaded_tapak_files = st.file_uploader(
        "1. Upload Tapak Proyek (.zip / .kml / .kmz / .shp)",
        type=["zip", "kml", "kmz", "shp", "shx", "dbf", "prj", "cpg"],
        accept_multiple_files=True,
        help="Bisa upload .zip (berisi SHP/KML), file .kml / .kmz langsung, atau pilih beberapa file .shp + .shx + .dbf + .prj sekaligus."
    )
    uploaded_regulasi_zip = st.file_uploader(
        "Opsional: Upload Layer Regulasi SIGAP/RTRW (.zip / .kmz / .kml)",
        type=["zip", "kmz", "kml"],
        help="Berisi SHP/GeoJSON/KML Kawasan Hutan, APL, PIAPS, PIPPIB, PPTPKH, atau RTRW (jika tidak ada, otomatis baca folder data/regulasi)."
    )

    mode_float = st.radio(
        "2. Status Survei / Data Lapangan:",
        [
            "Acuan Dulupi",
            OPSI_MODE_FORM_WEB,
            OPSI_MODE_UPLOAD,
            "Belum Survei (Cari Target Otomatis dari Satelit)"
        ]
    )

    uploaded_float = None
    if mode_float == OPSI_MODE_UPLOAD:
        st.download_button(
            label="📥 Unduh Template Paket 3-Tab (.zip)",
            data=buat_template_paket_lapangan_zip(),
            file_name="Template_Paket_Lapangan_3Tab.zip",
            mime="application/zip",
            use_container_width=True
        )
        uploaded_float = st.file_uploader(
            "Upload Paket .zip (Excel 3-Tab + Foto + Garmin) atau File Float (.xlsx/.csv/.geojson)",
            type=["zip", "xlsx", "xls", "csv", "geojson", "json"]
        )
    elif mode_float == OPSI_MODE_FORM_WEB:
        st.info("Isi titik Float, Tebing (+ foto layar Garmin 76S), atau Profil Tanah satu per satu pada form di layar utama sebelah kanan.")

    st.divider()
    st.subheader("⚡ Pengaturan Hemat Token & Kuota AI")
    st.toggle(
        "Aktifkan Mode Hemat AI & Anti-503",
        value=True,
        key="ai_mode_hemat",
        help="Mengompresi foto ke 768px, memakai model Flash-Lite, membatasi output padat (320 token), menyimpan cache lokal, serta retry otomatis saat server Gemini padat (503)."
    )
    jml_cache_ai = len(st.session_state.get("cache_respon_ai", {}))
    if jml_cache_ai > 0:
        st.caption(f"💾 Cache AI aktif: **{jml_cache_ai}** hasil tersimpan (0 token jika diproses ulang).")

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
    eksagerasi_3d = st.slider(
        "Skala Ketinggian 3D (1.0 = Proporsional Google Earth)",
        min_value=0.5,
        max_value=5.0,
        value=1.0,
        step=0.1,
        help="1.0x menampilkan tinggi kontur 1:1 sesuai jarak meter asli seperti Google Earth. Geser ke kanan jika ingin mempertegas relief bukit."
    )

    st.subheader("🗺️ Overlay Jaringan Sungai & Jalan")
    tampilkan_sungai = st.checkbox("🌊 Tampilkan Sungai Utama & Anak Sungai (Lembah + Optik)", value=True)
    tampilkan_jalan = st.checkbox("🛣️ Tampilkan Jalan Utama, Jalan Lokal & Setapak", value=True)

    jalankan = st.button("🚀 Jalankan Analisis Presisi 10–15 m", type="primary", use_container_width=True)

    st.divider()
    if st.button("🚪 Keluar / Kunci Aplikasi", use_container_width=True):
        st.session_state["terautentikasi"] = False
        st.session_state["akses_unduh_laporan"] = False
        st.rerun()

# Muat layer regulasi lokal + override upload ZIP/KML/KMZ jika ada
layers_vektor_regulasi = muat_layers_regulasi_lokal()
if uploaded_regulasi_zip is not None:
    sig_reg = f"{uploaded_regulasi_zip.name}_{uploaded_regulasi_zip.size}"
    if st.session_state.get("_sig_reg_zip") != sig_reg:
        st.session_state["_sig_reg_zip"] = sig_reg
        st.session_state["_layers_reg_upload"] = _ekstrak_layers_regulasi_upload(uploaded_regulasi_zip)
    layers_vektor_regulasi.update(st.session_state.get("_layers_reg_upload") or {})

# ==============================================================================
# PROSES EKSTRAKSI & AUTO-FILL PAKET .ZIP ATAU RENDER FORM INPUT WEB
# ==============================================================================
if mode_float == OPSI_MODE_UPLOAD and uploaded_float is not None:
    if uploaded_float.name.lower().endswith(".zip"):
        kunci_zip_unik = f"{uploaded_float.name}_{uploaded_float.size}"
        if st.session_state.get("last_lapangan_zip") != kunci_zip_unik:
            tabs_ai, fotos_map = ekstrak_paket_lapangan_zip(uploaded_float.read())
            st.session_state["paket_data_tabs"] = tabs_ai
            st.session_state["paket_foto_map"] = fotos_map
            st.session_state["last_lapangan_zip"] = kunci_zip_unik
elif mode_float == OPSI_MODE_FORM_WEB:
    render_form_input_lapangan_web()

tampilkan_panel_hasil_excel_dan_ai()

# ==============================================================================
# EKSEKUSI PIPELINE UTAMA
# ==============================================================================
if jalankan:
    ada_tapak_upload = bool(uploaded_tapak_files)
    if not ada_tapak_upload and mode_float == "Belum Survei (Cari Target Otomatis dari Satelit)":
        st.error("Unggah file batas tapak (.zip, .kml, .kmz, atau .shp) terlebih dahulu agar sistem bisa memindai geologi & sejarah struktur di dalam wilayah konsesi.")
        st.stop()
    if mode_float == OPSI_MODE_UPLOAD and uploaded_float is None:
        st.error("Silakan unggah paket lapangan (.zip) atau file titik float (.xlsx, .csv, .geojson) pada panel sebelah kiri.")
        st.stop()

    with st.spinner(f"Memproses analisis resolusi tinggi (10–15 m) sampai margin koordinat peta untuk {nama_proyek}..."):
        koneksi_gee(PROJECT_ID_DEFAULT)

        if mode_float == OPSI_MODE_FORM_WEB:
            tabs_web = st.session_state.get("paket_data_tabs", {})
            df_web_f = tabs_web.get("1_Data_Float", pd.DataFrame()).copy()
            has_tbg_tnh = (
                (not tabs_web.get("2_Singkapan_Tebing", pd.DataFrame()).empty)
                or (not tabs_web.get("3_Profil_Tanah", pd.DataFrame()).empty)
            )
            if df_web_f.empty and not (ada_tapak_upload and has_tbg_tnh):
                st.error("Belum ada titik Float yang dimasukkan pada Form Web. Silakan tambahkan minimal 1 titik Float terlebih dahulu (atau unggah batas tapak .zip/.kml/.kmz/.shp jika hanya memiliki data Singkapan Tebing / Profil Tanah).")
                st.stop()

            if not df_web_f.empty:
                df_web_f["lat"] = pd.to_numeric(df_web_f["lat"], errors="coerce")
                df_web_f["lon"] = pd.to_numeric(df_web_f["lon"], errors="coerce")
                df_float = df_web_f.dropna(subset=["lat", "lon"]).reset_index(drop=True)
                if df_float.empty:
                    st.error("Koordinat Latitude/Longitude pada titik Float di Form Web tidak valid.")
                    st.stop()
                df_float["foto_b64"] = None
                df_float["vis_gossan"] = df_float["vis_quartz"] = df_float["vis_sulfide"] = df_float["vis_cu_chl"] = 0.0
                gdf_float = gpd.GeoDataFrame(
                    df_float.drop(columns=["foto_b64"], errors="ignore"),
                    geometry=gpd.points_from_xy(df_float["lon"], df_float["lat"]),
                    crs="EPSG:4326"
                )
            else:
                df_float = pd.DataFrame()
                gdf_float = gpd.GeoDataFrame(geometry=[], crs="EPSG:4326")
        else:
            df_float, gdf_float = proses_input_float(mode_float, uploaded_float)

        line_1, target_1 = buat_proyeksi_hulu(gdf_float, AZ1, JARAK_HULU)
        line_2, target_2 = buat_proyeksi_hulu(gdf_float, AZ2, JARAK_HULU)

        tmp_dir = tempfile.mkdtemp()
        gdf_roi = None
        if ada_tapak_upload:
            try:
                gdf_roi, nama_sumber_tapak = _muat_tapak_proyek_upload(uploaded_tapak_files, tmp_dir)
            except Exception as err_tapak:
                st.error(f"Gagal membaca batas tapak proyek: {err_tapak}")
                st.stop()
            minx, miny, maxx, maxy = [float(v) for v in gdf_roi.total_bounds]
            roi_blok = ee.Geometry.Rectangle([minx, miny, maxx, maxy])
            info_roi = f"✅ **{nama_proyek}** — Menggunakan batas poligon dari `{nama_sumber_tapak}` (analisis satelit diperluas penuh hingga garis batas margin koordinat)"
        else:
            roi_blok = geemap.gdf_to_ee(gdf_float).geometry().bounds().buffer(BUFFER_M)
            b_info = roi_blok.bounds().getInfo()["coordinates"][0]
            xs_b = [p[0] for p in b_info]
            ys_b = [p[1] for p in b_info]
            minx, miny, maxx, maxy = float(min(xs_b)), float(min(ys_b)), float(max(xs_b)), float(max(ys_b))
            info_roi = f"ℹ️ **{nama_proyek}** — Menggunakan area fokus klaster sampel (analisis satelit penuh hingga margin koordinat)."

        rect_analisis = hitung_extent_analisis_penuh(minx, miny, maxx, maxy, scale_factor=1.18)
        roi = ee.Geometry.Rectangle(rect_analisis)

        area_km2 = roi_blok.area(10).divide(1e6).getInfo()
        area_analisis_km2 = roi.area(10).divide(1e6).getInfo()
        auto_scale = 10 if area_analisis_km2 <= 55.0 else min(15, max(RESOLUSI_M, int(np.ceil(np.sqrt((area_analisis_km2 * 1e6) / 650000)))))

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

        l89_masked = siapkan_masker_landsat_tirs(roi, "2023-01-01", "2026-12-20")
        l89_fallback = ee.Image.constant([1.0, 298.0]).rename(["SILICA_L89", "LST_K"]).clip(roi)
        l89 = l89_masked.select(["SILICA_L89", "LST_K"]).unmask(l89_fallback).clip(roi)
        silica_thermal = l89.select("SILICA_L89").multiply(l89.select("LST_K").divide(300.0)).rename("Silica_Thermal")

        def norm_ee(img, region, scale=auto_scale):
            img_clean = img.rename("val").unmask(0)
            stats = img_clean.reduceRegion(ee.Reducer.percentile([2, 98]), region, scale, maxPixels=1e8, bestEffort=True)
            p2 = ee.Number(ee.Algorithms.If(stats.contains("val_p2"), stats.get("val_p2"), 0))
            p98 = ee.Number(ee.Algorithms.If(stats.contains("val_p98"), stats.get("val_p98"), 1))
            diff = p98.subtract(p2)
            safe_diff = ee.Number(ee.Algorithms.If(diff.abs().lt(1e-6), 1.0, diff))
            return img_clean.subtract(p2).divide(safe_diff).clamp(0, 1)

        iron_n    = norm_ee(iron_oxide, roi_blok)
        clay_n    = norm_ee(clay_index, roi_blok)
        silica_n  = norm_ee(silica_thermal, roi_blok)
        f1_n      = norm_ee(fault_major_orde1, roi_blok)
        f2_n      = norm_ee(fracture_minor_orde2, roi_blok)
        struct_n  = f1_n.multiply(0.45).add(f2_n.multiply(0.35)).add(f1_n.multiply(f2_n).sqrt().multiply(0.20))
        deform_n  = norm_ee(sar_change, roi_blok).multiply(0.6).add(norm_ee(tpi_ridge, roi_blok).multiply(0.4))
        soil_n    = norm_ee(soil_clay_deep, roi_blok).multiply(0.65).add(norm_ee(sar_soil_roughness, roi_blok).multiply(0.35))
        history_n = norm_ee(terrain_dissection, roi_blok).multiply(0.65).add(soil_n.multiply(0.35))

        spi_n     = norm_ee(spi.clip(roi).add(water_mask.multiply(1.5)), roi_blok)
        mafik_n   = norm_ee(indeks_mafik, roi_blok)
        silisik_n = norm_ee(indeks_silisik, roi_blok)

        litologi_4kelas = klasifikasi_litologi_terkoreksi(dem.clip(roi), silica_n, iron_n, roi)
        peta_litologi = mafik_n.lt(silisik_n).add(1).where(litologi_4kelas.eq(4), 4).rename("Litologi").clip(roi)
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
        try:
            geemap.ee_export_image(stack, filename=tif_path, scale=auto_scale, region=roi, file_per_band=False)
        except Exception:
            pass

        if not os.path.exists(tif_path):
            berhasil_dl = False
            err_dl_terakhir = None
            for sc_try in [max(15, auto_scale), 25, 35, 50]:
                try:
                    url = stack.getDownloadURL({"scale": sc_try, "region": roi, "format": "GEO_TIFF"})
                    urllib.request.urlretrieve(url, tif_path)
                    auto_scale = sc_try
                    berhasil_dl = True
                    break
                except urllib.error.HTTPError as he:
                    err_dl_terakhir = f"HTTP {he.code} {he.reason} (scale={sc_try}m)"
                    continue
                except Exception as ex_dl:
                    err_dl_terakhir = f"{ex_dl} (scale={sc_try}m)"
                    continue
            if not berhasil_dl or not os.path.exists(tif_path):
                st.error(
                    f"❌ Gagal mengunduh raster GeoTIFF dari Google Earth Engine ({err_dl_terakhir}). "
                    "Periksa apakah wilayah tapak terlalu luas (>32 MB batas unduhan langsung GEE) atau koordinat KML/SHP berada di luar cakupan."
                )
                st.stop()

        hydro_stack = ee.Image.cat([dem.toFloat().rename("DEM_W"), water_wide.toFloat().rename("WAT_W")]).unmask(0)
        hydro_tif = os.path.join(tmp_dir, "Hydro_Buffer.tif")
        try:
            geemap.ee_export_image(hydro_stack, filename=hydro_tif, scale=max(15, auto_scale), region=roi_hydro, file_per_band=False)
        except Exception:
            pass

        with rasterio.open(tif_path) as src:
            dem_full     = src.read(1)
            mpi_full     = src.read(2)
            lit_full     = src.read(3)
            iron_full    = src.read(4)
            spi_full     = src.read(5)
            clay_full    = src.read(6)
            silica_full  = src.read(7)
            deform_full  = src.read(8)
            soil_full    = src.read(9)
            struct_full  = src.read(10)
            history_full = src.read(11)
            fault1_full  = src.read(12)
            water_full   = src.read(13)
            transform_full = src.transform
            bounds_full    = src.bounds

        with open(tif_path, "rb") as f_tif:
            tif_bytes = f_tif.read()

        bounds_blok = rasterio.coords.BoundingBox(minx, miny, maxx, maxy)
        dem_arr, transform = potong_raster_ke_bounds_blok(dem_full, transform_full, bounds_blok)
        mpi_arr, _         = potong_raster_ke_bounds_blok(mpi_full, transform_full, bounds_blok)
        lit_arr, _         = potong_raster_ke_bounds_blok(lit_full, transform_full, bounds_blok)
        iron_arr, _        = potong_raster_ke_bounds_blok(iron_full, transform_full, bounds_blok)
        spi_arr, _         = potong_raster_ke_bounds_blok(spi_full, transform_full, bounds_blok)
        clay_arr, _        = potong_raster_ke_bounds_blok(clay_full, transform_full, bounds_blok)
        silica_arr, _      = potong_raster_ke_bounds_blok(silica_full, transform_full, bounds_blok)
        deform_arr, _      = potong_raster_ke_bounds_blok(deform_full, transform_full, bounds_blok)
        soil_arr, _        = potong_raster_ke_bounds_blok(soil_full, transform_full, bounds_blok)
        struct_arr, _      = potong_raster_ke_bounds_blok(struct_full, transform_full, bounds_blok)
        history_arr, _     = potong_raster_ke_bounds_blok(history_full, transform_full, bounds_blok)
        water_arr, _       = potong_raster_ke_bounds_blok(water_full, transform_full, bounds_blok)

        geo_grid, df_geologi_auto = ambil_geologi_otomatis_esdm_dan_satelit(
            bounds_blok, area_km2, lit_arr, clay_arr, silica_arr, spi_arr, history_arr,
            dem_arr=dem_arr, resolusi_m=auto_scale
        )
        geo_grid_full, _ = ambil_geologi_otomatis_esdm_dan_satelit(
            bounds_full, area_analisis_km2, lit_full, clay_full, silica_full, spi_full, history_full,
            dem_arr=dem_full, resolusi_m=auto_scale
        )

        jaringan_osm = ambil_jaringan_jalan_dan_sungai_osm(bounds_full)
        if os.path.exists(hydro_tif):
            with rasterio.open(hydro_tif) as hsrc:
                jaringan_alur_dem = ekstrak_alur_sungai_dem_halus(hsrc.read(1), hsrc.read(2), hsrc.transform, max(15, auto_scale))
        else:
            jaringan_alur_dem = ekstrak_alur_sungai_dem_halus(dem_full, water_full, transform_full, auto_scale)

        if not isinstance(transform, rasterio.Affine) or transform.a == 0 or transform.e == 0:
            transform = rasterio.transform.from_bounds(
                bounds_blok.left, bounds_blok.bottom, bounds_blok.right, bounds_blok.top,
                dem_arr.shape[1], dem_arr.shape[0]
            )

        if not df_float.empty:
            df_outcrop, gdf_outcrop, jalur_lacak = _panggil_dengan_opsional(
                lacak_singkapan_berbasis_data,
                df_float, dem_arr, mpi_arr, iron_arr, clay_arr, silica_arr,
                struct_arr, history_arr, lit_arr, transform, auto_scale,
                gdf_roi=gdf_roi,
                soil_arr=soil_arr,
            )
            df_recon, df_trap, df_all_targets, gdf_all_targets = (
                pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), gpd.GeoDataFrame()
            )
        else:
            df_outcrop, gdf_outcrop, jalur_lacak = pd.DataFrame(), gpd.GeoDataFrame(), []
            df_obs_aktif = _kumpulkan_observasi_lapangan_aktif()
            df_recon, df_trap, df_all_targets, gdf_all_targets = _panggil_dengan_opsional(
                deteksi_target_belum_survei,
                dem_arr, mpi_arr, iron_arr, clay_arr, silica_arr,
                struct_arr, history_arr, spi_arr, lit_arr, transform, auto_scale,
                soil_arr=soil_arr,
                skor_minimum_absolut=0.50,
                persentil_prioritas=90.0,
                sertakan_kontrol_jika_kurang=False,
                df_observasi=df_obs_aktif if not df_obs_aktif.empty else None,
                gdf_roi=gdf_roi,
            )

        st.session_state.pop("docx_bytes_siap", None)
        st.session_state.pop("docx_filename_siap", None)
        st.session_state.pop("zip_semua_peta", None)

        st.session_state["hasil_prospeksi"] = {
            "nama_proyek": nama_proyek,
            "info_roi": info_roi,
            "gdf_roi": gdf_roi,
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
            "dem_full": dem_full,
            "mpi_full": mpi_full,
            "geo_grid_full": geo_grid_full,
            "iron_full": iron_full,
            "spi_full": spi_full,
            "clay_full": clay_full,
            "silica_full": silica_full,
            "soil_full": soil_full,
            "struct_full": struct_full,
            "history_full": history_full,
            "bounds_full": bounds_full,
            "jaringan_osm": jaringan_osm,
            "jaringan_alur_pflood_v5": jaringan_alur_dem,
            "transform": transform,
            "bounds": bounds_blok,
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

# ==============================================================================
# TAMPILAN VISUALISASI INTERAKTIF, PIN TEBING & TANAH DI 2D/3D & EKSPOR DOKUMEN
# ==============================================================================
if "hasil_prospeksi" in st.session_state:
    res = st.session_state["hasil_prospeksi"]
    st.info(res["info_roi"])
    st.caption(f"Luas area blok: **{res['area_km2']:.2f} km²** | Resolusi efektif presisi tinggi: **{res['auto_scale']} m** | 13-Band Geologi Otomatis, Hidrologi Priority-Flood & Auto-Fill Vision AI + Garmin 76S")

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
    bounds_full     = res.get("bounds_full", bounds)
    df_float        = res["df_float"].copy()
    gdf_float       = res["gdf_float"]
    df_outcrop      = res["df_outcrop"].copy()
    gdf_outcrop     = res["gdf_outcrop"]
    jalur_lacak     = res["jalur_lacak"]
    df_recon        = res["df_recon"].copy()
    df_trap         = res["df_trap"].copy()
    df_all_targets  = res["df_all_targets"].copy()
    gdf_all_targets = res["gdf_all_targets"]

    df_tebing_map = pd.DataFrame()
    df_tanah_map = pd.DataFrame()
    if "paket_data_tabs" in st.session_state and st.session_state["paket_data_tabs"]:
        tabs_ai_sync = st.session_state["paket_data_tabs"]
        if "1_Data_Float" in tabs_ai_sync and not df_float.empty and len(tabs_ai_sync["1_Data_Float"]) == len(df_float):
            for col_sync in ["litologi", "kebulatan", "bobot", "interpretasi_ai"]:
                if col_sync in tabs_ai_sync["1_Data_Float"].columns:
                    df_float[col_sync] = tabs_ai_sync["1_Data_Float"][col_sync].values
        if "2_Singkapan_Tebing" in tabs_ai_sync and not tabs_ai_sync["2_Singkapan_Tebing"].empty:
            df_tbg_tmp = tabs_ai_sync["2_Singkapan_Tebing"].copy()
            df_tbg_tmp["lat"] = pd.to_numeric(df_tbg_tmp["lat"], errors="coerce")
            df_tbg_tmp["lon"] = pd.to_numeric(df_tbg_tmp["lon"], errors="coerce")
            df_tebing_map = df_tbg_tmp.dropna(subset=["lat", "lon"]).reset_index(drop=True)
        if "3_Profil_Tanah" in tabs_ai_sync and not tabs_ai_sync["3_Profil_Tanah"].empty:
            df_tnh_tmp = tabs_ai_sync["3_Profil_Tanah"].copy()
            df_tnh_tmp["lat"] = pd.to_numeric(df_tnh_tmp["lat"], errors="coerce")
            df_tnh_tmp["lon"] = pd.to_numeric(df_tnh_tmp["lon"], errors="coerce")
            df_tanah_map = df_tnh_tmp.dropna(subset=["lat", "lon"]).reset_index(drop=True)

    jaringan_osm = res.get("jaringan_osm") or ambil_jaringan_jalan_dan_sungai_osm(bounds_full)
    jaringan_alur_dem = res.get("jaringan_alur_pflood_v5") or ekstrak_alur_sungai_dem_halus(dem_arr, water_arr, transform, res["auto_scale"])
    sungai_up_lon, sungai_up_lat = baca_sungai_upload(uploaded_sungai)

    if "geo_grid" in res and "df_geologi_auto" in res:
        geo_grid = res["geo_grid"]
        df_geologi_auto = res["df_geologi_auto"]
    else:
        geo_grid, df_geologi_auto = ambil_geologi_otomatis_esdm_dan_satelit(
            bounds, res["area_km2"], lit_arr, clay_arr, silica_arr, spi_arr, history_arr,
            dem_arr=dem_arr, resolusi_m=res["auto_scale"]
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

    persen_batuan_tua = float(np.nanmean(history_arr >= 0.52) * 100.0)
    persen_simpul_sesar = float(np.nanmean(struct_arr >= 0.60) * 100.0)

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

    if not df_tebing_map.empty:
        df_tebing_map["elev_dem"] = ambil_elevasi_murni(df_tebing_map["lon"], df_tebing_map["lat"])
    if not df_tanah_map.empty:
        df_tanah_map["elev_dem"] = ambil_elevasi_murni(df_tanah_map["lon"], df_tanah_map["lat"])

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
    m3.metric("Luas Zona Prioritas (MPI > 0.60)", f"{float(np.nanmean(mpi_arr > 0.60) * res['area_km2']):.2f} km²")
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
            sap_m_pt, bed_m_pt = hitung_kedalaman_saprolit_bedrock(soil_pt, mpi_pt)
            semua_titik_ukur[f"🔴 {rf['id']} ({rf['kebulatan']} — {elev_pt:.1f} mdpl)"] = {
                "kode": rf["id"],
                "jenis": "Float",
                "lat": float(rf["lat"]),
                "lon": float(rf["lon"]),
                "elev_dem": elev_pt,
                "sap_m": sap_m_pt,
                "bed_m": bed_m_pt
            }
        for _, ro in df_out_plot.iterrows():
            c_idx = int(np.clip((ro["lon_target"] - transform.c) / transform.a, 0, cols - 1))
            r_idx = int(np.clip((ro["lat_target"] - transform.f) / transform.e, 0, rows - 1))
            elev_pt = float(dem_arr[r_idx, c_idx])
            soil_pt = float(soil_arr[r_idx, c_idx])
            mpi_pt  = float(mpi_arr[r_idx, c_idx])
            sap_m_pt, bed_m_pt = hitung_kedalaman_saprolit_bedrock(soil_pt, mpi_pt)
            semua_titik_ukur[f"🎯 {ro['kode_target']} (Singkapan {elev_pt:.1f} mdpl — dari {ro['sumber_float']})"] = {
                "kode": ro["kode_target"],
                "jenis": "Singkapan",
                "lat": float(ro["lat_target"]),
                "lon": float(ro["lon_target"]),
                "elev_dem": elev_pt,
                "sap_m": sap_m_pt,
                "bed_m": bed_m_pt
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
            slope_pt = float(rtg.get("lereng_deg", 12.0))
            sap_m_pt, bed_m_pt = hitung_kedalaman_saprolit_bedrock(soil_pt, mpi_pt, slope_pt)
            semua_titik_ukur[f"🎯 {rtg['kode_target']} ({elev_pt:.1f} mdpl)"] = {
                "kode": rtg["kode_target"],
                "jenis": "Target Survei",
                "lat": float(rtg["lat"]),
                "lon": float(rtg["lon"]),
                "elev_dem": elev_pt,
                "sap_m": sap_m_pt,
                "bed_m": bed_m_pt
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

        jarak_peta_m = jarak_geodesik_m(pt_a["lat"], pt_a["lon"], pt_b["lat"], pt_b["lon"])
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
    kedalaman_profil = [
        hitung_kedalaman_saprolit_bedrock(s_v, m_v)
        for s_v, m_v in zip(profil_soil, profil_mpi)
    ]
    batas_saprolit = profil_elev - np.array([k[0] for k in kedalaman_profil])
    estimasi_zona_bawah = profil_elev - np.array([k[1] for k in kedalaman_profil])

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

    elev_max_full = max(float(np.nanmax(profil_elev)), max([pt["elev_dem"] for pt in semua_titik_ukur.values()]) if semua_titik_ukur else 50.0) * 1.18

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

    if res.get("gdf_roi") is not None:
        shown_legend = False
        for geom in res["gdf_roi"].geometry:
            polys = [geom] if geom.geom_type == "Polygon" else list(geom.geoms)
            for poly in polys:
                px, py = poly.exterior.xy
                fig2d.add_trace(go.Scattermap(
                    lon=list(px), lat=list(py),
                    mode="lines",
                    line=dict(color="#FFD600", width=2.8),
                    name="📐 Batas Poligon Tapak Proyek",
                    showlegend=(not shown_legend)
                ))
                shown_legend = True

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
                df_outcrop["skor_mpi"],
                df_outcrop["elev_target"]
            ), axis=-1),
            hovertemplate=(
                "<b>🎯 Target Singkapan: %{text}</b> (dari %{customdata[0]})<br>"
                "<b>Bentuk Batu:</b> %{customdata[1]}<br>"
                "<b>Model Endapan:</b> %{customdata[2]}<br>"
                "<b>Potensi Mineral:</b> %{customdata[3]}<br>"
                "<b>Skor MPI:</b> %{customdata[4]} | Elevasi: %{customdata[5]} mdpl<extra></extra>"
            ),
            name="🎯 Target Singkapan Unik (Grid 10–15 m)"
        ))
    else:
        if not df_recon.empty:
            fig2d.add_trace(go.Scattermap(
                lon=df_recon["lon"], lat=df_recon["lat"],
                mode="markers+text",
                text=df_recon["kode_target"],
                textposition="top center",
                textfont=dict(color="#00ff88", size=11),
                marker=dict(size=14, color="#00ff88"),
                customdata=np.stack((df_recon["klaster_zona"], df_recon["tipe_endapan"], df_recon["potensi_mineral"], df_recon["skor_mpi"], df_recon["elevasi_mdpl"]), axis=-1),
                hovertemplate=(
                    "<b>🎯 Target Singkapan: %{text}</b><br>"
                    "<b>Zona:</b> %{customdata[0]}<br>"
                    "<b>Model Endapan:</b> %{customdata[1]}<br>"
                    "<b>Potensi Mineral:</b> %{customdata[2]}<br>"
                    "<b>Skor MPI:</b> %{customdata[3]} | Elevasi: %{customdata[4]} mdpl<extra></extra>"
                ),
                name="🎯 Target Singkapan & Simpul Struktur (Prioritas Cek)"
            ))
        if not df_trap.empty:
            fig2d.add_trace(go.Scattermap(
                lon=df_trap["lon"], lat=df_trap["lat"],
                mode="markers+text",
                text=df_trap["kode_target"],
                textposition="bottom center",
                textfont=dict(color="#00e5ff", size=10),
                marker=dict(size=12, color="#00e5ff"),
                customdata=np.stack((df_trap["klaster_zona"], df_trap["potensi_mineral"], df_trap["elevasi_mdpl"]), axis=-1),
                hovertemplate=(
                    "<b>🌊 Jebakan Sungai: %{text}</b><br>"
                    "<b>Lokasi:</b> %{customdata[0]}<br>"
                    "<b>Target Survei:</b> %{customdata[1]}<br>"
                    "<b>Elevasi:</b> %{customdata[2]} mdpl<extra></extra>"
                ),
                name="🌊 Titik Sungai / Jebakan Float & Pendulangan"
            ))

    if not df_tebing_map.empty:
        fig2d.add_trace(go.Scattermap(
            lon=df_tebing_map["lon"], lat=df_tebing_map["lat"],
            mode="markers+text",
            text=df_tebing_map["id"],
            textposition="top right",
            textfont=dict(color="#ff9100", size=11),
            marker=dict(size=13, color="#ff9100"),
            customdata=np.stack((df_tebing_map["litologi"].fillna("-"), df_tebing_map["strike_dip"].fillna("-"), df_tebing_map["tipe_alterasi"].fillna("-")), axis=-1),
            hovertemplate="<b>🧗 Singkapan Tebing: %{text}</b><br>Litologi: %{customdata[0]}<br>Strike/Dip: %{customdata[1]}<br>Alterasi: %{customdata[2]}<extra></extra>",
            name="🧗 Singkapan Tebing & Garmin 76S"
        ))

    if not df_tanah_map.empty:
        fig2d.add_trace(go.Scattermap(
            lon=df_tanah_map["lon"], lat=df_tanah_map["lat"],
            mode="markers+text",
            text=df_tanah_map["id"],
            textposition="bottom right",
            textfont=dict(color="#d7ccc8", size=10),
            marker=dict(size=11, color="#8d6e63"),
            customdata=np.stack((df_tanah_map["warna_tanah"].fillna("-"), df_tanah_map["tekstur"].fillna("-")), axis=-1),
            hovertemplate="<b>🌱 Profil Tanah: %{text}</b><br>Munsell: %{customdata[0]}<br>Tekstur: %{customdata[1]}<extra></extra>",
            name="🌱 Titik Profil Tanah (Munsell)"
        ))

    if titik_sorot_tabel is not None:
        fig2d.add_trace(go.Scattermap(
            lon=[titik_sorot_tabel["lon"]],
            lat=[titik_sorot_tabel["lat"]],
            mode="markers+text",
            text=[f"⭐ {titik_sorot_tabel['kode']}"],
            textposition="top center",
            textfont=dict(color="#ffff00", size=13),
            marker=dict(size=20, color="#ffd600"),
            name=f"⭐ Titik Terpilih Tabel ({titik_sorot_tabel['kode']})"
        ))
        map_center_lat, map_center_lon, map_zoom = titik_sorot_tabel["lat"], titik_sorot_tabel["lon"], 15.8
    else:
        map_center_lat, map_center_lon, map_zoom = center_lat, center_lon, 13.8

    fig2d.update_layout(
        map=dict(
            style="white-bg",
            center=dict(lat=map_center_lat, lon=map_center_lon),
            zoom=map_zoom,
            layers=[
                dict(
                    below="traces",
                    sourcetype="raster",
                    source=["https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}"]
                ),
                dict(
                    below="traces",
                    sourcetype="image",
                    source=img_b64,
                    coordinates=koordinat_sudut,
                    opacity=opasitas_2d
                )
            ]
        ),
        margin=dict(l=0, r=0, t=0, b=0),
        height=620,
        legend=dict(yanchor="top", y=0.99, xanchor="left", x=0.01, bgcolor="rgba(0,0,0,0.68)", font=dict(color="white"))
    )
    st.plotly_chart(fig2d, use_container_width=True, config={"scrollZoom": True})

    # ==========================================================================
    # PUSAT UNDUH PETA KARTOGRAFI (18 PILIHAN PETA: PNG 300 DPI, PDF & ZIP)
    # ==========================================================================
    with st.expander("🗺️ Pusat Unduh Peta Kartografi (Pilih Jenis Peta, Format PNG 300 DPI / PDF, atau Semua Peta ZIP)", expanded=False):
        importlib.reload(peta_kartografi)
        col_p1, col_p2, col_p3, col_p4 = st.columns([2.2, 0.95, 0.95, 1.05])
        with col_p1:
            pilihan_peta_dl = st.selectbox(
                "Pilih Jenis Peta yang Ingin Ditampilkan & Diunduh:",
                options=peta_kartografi.DAFTAR_PILIHAN_PETA,
                key="pilih_peta_kartografi_dl"
            )
        with col_p2:
            format_peta_dl = st.selectbox(
                "Format File:",
                options=["png", "pdf"],
                format_func=lambda x: "PNG (300 DPI)" if x == "png" else "PDF (Vektor Cetak)",
                key="format_peta_dl"
            )
        with col_p3:
            st.markdown("<br>", unsafe_allow_html=True)
            tampil_titik_dl = st.checkbox("Tampilkan Titik Target", value=True, key="chk_titik_peta_dl")
        with col_p4:
            st.markdown("<br>", unsafe_allow_html=True)
            tampil_polygon_dl = st.checkbox("Tampilkan Polygon Batas", value=True, key="chk_polygon_shp_dl")

        kode_reg_keys = tuple(sorted(layers_vektor_regulasi.keys()))
        if kode_reg_keys:
            st.caption(f"🗂️ Layer regulasi aktif (kode): `{', '.join(kode_reg_keys)}`")
        else:
            st.caption("🗂️ Layer regulasi lokal belum ditemukan — letakkan SHP/GeoJSON/KML di `data/regulasi/` atau unggah regulasi di sidebar.")

        sig_opt_peta = (tampil_titik_dl, tampil_polygon_dl, digambar_oleh_kartografi, kode_reg_keys)
        if st.session_state.get("_last_opt_peta_dl") != sig_opt_peta:
            st.session_state["_last_opt_peta_dl"] = sig_opt_peta
            st.session_state.pop("zip_semua_peta", None)

        judul_project_kartografi = " ".join(str(judul_project_input or "").split()).strip() or None
        alamat_lengkap_kartografi = _siapkan_alamat_kartografi_sesi(
            res["nama_proyek"],
            bounds_full,
            gdf_roi=res.get("gdf_roi"),
            alamat_manual=alamat_manual_input,
        )
        if alamat_lengkap_kartografi:
            st.caption(f"📍 **Alamat Kartografi Aktif:** {alamat_lengkap_kartografi}")

        rasters_peta_penuh = {
            "mpi": res.get("mpi_full", mpi_arr),
            "geo": res.get("geo_grid_full", geo_grid),
            "struct": res.get("struct_full", struct_arr),
            "history": res.get("history_full", history_arr),
            "iron": res.get("iron_full", iron_arr),
            "clay": res.get("clay_full", clay_arr),
            "silica": res.get("silica_full", silica_arr),
            "soil": res.get("soil_full", soil_arr),
            "spi": res.get("spi_full", spi_arr),
            "dem": res.get("dem_full", dem_arr),
        }

        preview_bytes = _panggil_dengan_opsional(
            peta_kartografi.render_peta_pilihan,
            pilihan_peta_dl, res["nama_proyek"], bounds_full, rasters_peta_penuh,
            df_float=df_float if has_float else None,
            df_outcrop=df_outcrop if has_float else None,
            df_recon=df_recon if not has_float else None,
            df_trap=df_trap if not has_float else None,
            jaringan_alur_dem=jaringan_alur_dem,
            jaringan_osm=jaringan_osm,
            jalur_lacak=jalur_lacak if has_float else None,
            gdf_roi=res.get("gdf_roi"),
            digambar_oleh=digambar_oleh_kartografi,
            tampilkan_target=tampil_titik_dl,
            tampilkan_polygon_shp=tampil_polygon_dl,
            layers_vektor=layers_vektor_regulasi,
            format_file="png",
            dpi=150,
            judul_project=judul_project_kartografi,
            nama_peta=pilihan_peta_dl,
            alamat_lengkap=alamat_lengkap_kartografi,
        )
        st.image(preview_bytes, caption=f"Pratinjau: {pilihan_peta_dl}", use_container_width=True)

        col_btn1, col_btn2 = st.columns(2)
        with col_btn1:
            file_unduh_bytes = _panggil_dengan_opsional(
                peta_kartografi.render_peta_pilihan,
                pilihan_peta_dl, res["nama_proyek"], bounds_full, rasters_peta_penuh,
                df_float=df_float if has_float else None,
                df_outcrop=df_outcrop if has_float else None,
                df_recon=df_recon if not has_float else None,
                df_trap=df_trap if not has_float else None,
                jaringan_alur_dem=jaringan_alur_dem,
                jaringan_osm=jaringan_osm,
                jalur_lacak=jalur_lacak if has_float else None,
                gdf_roi=res.get("gdf_roi"),
                digambar_oleh=digambar_oleh_kartografi,
                tampilkan_target=tampil_titik_dl,
                tampilkan_polygon_shp=tampil_polygon_dl,
                layers_vektor=layers_vektor_regulasi,
                format_file=format_peta_dl,
                dpi=300,
                judul_project=judul_project_kartografi,
                nama_peta=pilihan_peta_dl,
                alamat_lengkap=alamat_lengkap_kartografi,
            )
            slug_nama = pilihan_peta_dl.split("(")[0].strip().replace(".", "").replace(" ", "_")
            st.download_button(
                label=f"📥 Unduh Peta Terpilih ({format_peta_dl.upper()} 300 DPI)",
                data=file_unduh_bytes,
                file_name=f"{res['nama_proyek'].replace(' ', '_')}_{slug_nama}.{format_peta_dl}",
                mime="application/pdf" if format_peta_dl == "pdf" else "image/png",
                use_container_width=True
            )
        with col_btn2:
            if st.button("📦 Siapkan Paket Semua Peta (.ZIP)", use_container_width=True, key="btn_siapkan_zip_peta"):
                with st.spinner("Merender seluruh peta kartografi resolusi 300 DPI ke dalam ZIP..."):
                    st.session_state["zip_semua_peta"] = _panggil_dengan_opsional(
                        peta_kartografi.ekspor_semua_peta_zip,
                        res["nama_proyek"], bounds_full, rasters_peta_penuh,
                        df_float=df_float if has_float else None,
                        df_outcrop=df_outcrop if has_float else None,
                        df_recon=df_recon if not has_float else None,
                        df_trap=df_trap if not has_float else None,
                        jaringan_alur_dem=jaringan_alur_dem,
                        jaringan_osm=jaringan_osm,
                        jalur_lacak=jalur_lacak if has_float else None,
                        gdf_roi=res.get("gdf_roi"),
                        digambar_oleh=digambar_oleh_kartografi,
                        tampilkan_target=tampil_titik_dl,
                        tampilkan_polygon_shp=tampil_polygon_dl,
                        layers_vektor=layers_vektor_regulasi,
                        dpi=300,
                        judul_project=judul_project_kartografi,
                        alamat_lengkap=alamat_lengkap_kartografi,
                    )
            if "zip_semua_peta" in st.session_state:
                st.download_button(
                    label="⬇️ Download Semua Peta (.ZIP)",
                    data=st.session_state["zip_semua_peta"],
                    file_name=f"Semua_Peta_Kartografi_{res['nama_proyek'].replace(' ', '_')}.zip",
                    mime="application/zip",
                    type="primary",
                    use_container_width=True
                )

    # 2. MODEL 3D TOPOGRAFI INTERAKTIF (PROPORSIONAL 1:1 SEPERTI GOOGLE EARTH)
    st.subheader(f"🏔️ Model Medan 3D Interaktif — {layer_pilihan} (Skala {eksagerasi_3d:.1f}x)")
    fig3d = go.Figure()
    fig3d.add_trace(go.Surface(
        x=X, y=Y, z=dem_arr,
        surfacecolor=color_arr,
        colorscale=cscale,
        colorbar=dict(title=clabel, len=0.7),
        opacity=0.96,
        hovertemplate="Lon: %{x:.5f}<br>Lat: %{y:.5f}<br>Elevasi: %{z:.1f} m<br>Nilai: %{surfacecolor:.2f}<extra></extra>"
    ))

    if tampilkan_sungai:
        ak_lon, ak_lat = potong_garis_ke_bounds(jaringan_alur_dem["alur_kecil_lon"], jaringan_alur_dem["alur_kecil_lat"], bounds)
        if ak_lon:
            fig3d.add_trace(go.Scatter3d(
                x=ak_lon,
                y=ak_lat,
                z=[z + 1.8 if z is not None else None for z in ambil_elevasi_murni(ak_lon, ak_lat)],
                mode="lines",
                line=dict(color="#81d4fa", width=2),
                name="💧 Anak Sungai Kecil"
            ))
        ab_lon, ab_lat = potong_garis_ke_bounds(jaringan_alur_dem["alur_besar_lon"], jaringan_alur_dem["alur_besar_lat"], bounds)
        if ab_lon:
            fig3d.add_trace(go.Scatter3d(
                x=ab_lon,
                y=ab_lat,
                z=[z + 2.5 if z is not None else None for z in ambil_elevasi_murni(ab_lon, ab_lat)],
                mode="lines",
                line=dict(color="#00b0ff", width=5),
                name="🌊 Sungai Utama"
            ))
        so_lon, so_lat = potong_garis_ke_bounds(jaringan_osm["sungai_osm_lon"], jaringan_osm["sungai_osm_lat"], bounds)
        if so_lon:
            fig3d.add_trace(go.Scatter3d(
                x=so_lon,
                y=so_lat,
                z=[z + 2.2 if z is not None else None for z in ambil_elevasi_murni(so_lon, so_lat)],
                mode="lines",
                line=dict(color="#00e5ff", width=4),
                name="🌊 Sungai OSM"
            ))
        if sungai_up_lon:
            su_lon, su_lat = potong_garis_ke_bounds(sungai_up_lon, sungai_up_lat, bounds)
            if su_lon:
                fig3d.add_trace(go.Scatter3d(
                    x=su_lon,
                    y=su_lat,
                    z=[z + 2.8 if z is not None else None for z in ambil_elevasi_murni(su_lon, su_lat)],
                    mode="lines",
                    line=dict(color="#00ffff", width=5),
                    name="🌊 Sungai DEMNAS / BIG Upload"
                ))

    if tampilkan_jalan:
        jl_lon, jl_lat = potong_garis_ke_bounds(jaringan_osm["jalan_lokal_lon"], jaringan_osm["jalan_lokal_lat"], bounds)
        if jl_lon:
            fig3d.add_trace(go.Scatter3d(
                x=jl_lon,
                y=jl_lat,
                z=[z + 2.8 if z is not None else None for z in ambil_elevasi_murni(jl_lon, jl_lat)],
                mode="lines",
                line=dict(color="#ffab40", width=3),
                name="🛤️ Jalan Lokal / Setapak"
            ))
        ju_lon, ju_lat = potong_garis_ke_bounds(jaringan_osm["jalan_utama_lon"], jaringan_osm["jalan_utama_lat"], bounds)
        if ju_lon:
            fig3d.add_trace(go.Scatter3d(
                x=ju_lon,
                y=ju_lat,
                z=[z + 3.2 if z is not None else None for z in ambil_elevasi_murni(ju_lon, ju_lat)],
                mode="lines",
                line=dict(color="#ffd600", width=5),
                name="🛣️ Jalan Utama"
            ))

    z_sayatan = [z + 4.5 if z is not None else None for z in ambil_elevasi_murni(sayatan_lons, sayatan_lats)]
    fig3d.add_trace(go.Scatter3d(
        x=sayatan_lons, y=sayatan_lats, z=z_sayatan,
        mode="lines",
        line=dict(color="#ffff00", width=4),
        name="✂️ Garis Sayatan Penampang"
    ))

    if hasil_ukur_bebas is not None:
        pa, pb = hasil_ukur_bebas["pt_a"], hasil_ukur_bebas["pt_b"]
        fig3d.add_trace(go.Scatter3d(
            x=[pa["lon"], pb["lon"]],
            y=[pa["lat"], pb["lat"]],
            z=[pa["elev_dem"] + 6.5, pb["elev_dem"] + 6.5],
            mode="lines",
            line=dict(color="#00e5ff", width=6),
            name=f"📏 Garis Ukur 3D ({hasil_ukur_bebas['jarak_3d_m']:.1f} m)"
        ))

    if has_float:
        for idx_j, tr in enumerate(jalur_lacak):
            tr_z = [z + 3.5 for z in ambil_elevasi_murni(tr["lons"], tr["lats"])]
            fig3d.add_trace(go.Scatter3d(
                x=tr["lons"], y=tr["lats"], z=tr_z,
                mode="lines",
                line=dict(color="#ff00ff", width=5),
                name="Jalur Pelacakan Anomali",
                showlegend=(idx_j == 0)
            ))

        fig3d.add_trace(go.Scatter3d(
            x=df_float["lon"], y=df_float["lat"], z=df_float["elev_z"],
            mode="markers+text", text=df_float["id"],
            textposition="bottom center",
            marker=dict(size=6, color="#ff3b30"),
            name="Sampel Float"
        ))
        fig3d.add_trace(go.Scatter3d(
            x=df_outcrop["lon_target"], y=df_outcrop["lat_target"], z=df_outcrop["elev_z"],
            mode="markers+text", text=df_outcrop["kode_target"],
            textposition="top center",
            marker=dict(size=9, color="#00ff88", symbol="diamond"),
            name="🎯 Target Singkapan Unik (Grid 10–15 m)"
        ))
    else:
        if not df_recon.empty:
            fig3d.add_trace(go.Scatter3d(
                x=df_recon["lon"], y=df_recon["lat"], z=df_recon["elevasi_mdpl"] + 4.0,
                mode="markers+text", text=df_recon["kode_target"],
                textposition="top center",
                marker=dict(size=9, color="#00ff88", symbol="diamond"),
                name="🎯 Target Singkapan & Simpul Struktur"
            ))
        if not df_trap.empty:
            fig3d.add_trace(go.Scatter3d(
                x=df_trap["lon"], y=df_trap["lat"], z=df_trap["elevasi_mdpl"] + 4.0,
                mode="markers+text", text=df_trap["kode_target"],
                textposition="bottom center",
                marker=dict(size=7, color="#00e5ff", symbol="circle"),
                name="🌊 Titik Sungai / Jebakan Float"
            ))

    if not df_tebing_map.empty:
        fig3d.add_trace(go.Scatter3d(
            x=df_tebing_map["lon"], y=df_tebing_map["lat"], z=df_tebing_map["elev_dem"] + 5.0,
            mode="markers+text", text=df_tebing_map["id"],
            textposition="top center",
            marker=dict(size=8, color="#ff9100", symbol="square"),
            name="🧗 Singkapan Tebing & Garmin 76S"
        ))

    if not df_tanah_map.empty:
        fig3d.add_trace(go.Scatter3d(
            x=df_tanah_map["lon"], y=df_tanah_map["lat"], z=df_tanah_map["elev_dem"] + 4.5,
            mode="markers+text", text=df_tanah_map["id"],
            textposition="bottom center",
            marker=dict(size=7, color="#8d6e63", symbol="circle"),
            name="🌱 Profil Tanah (Munsell)"
        ))

    if titik_sorot_tabel is not None:
        fig3d.add_trace(go.Scatter3d(
            x=[titik_sorot_tabel["lon"]],
            y=[titik_sorot_tabel["lat"]],
            z=[titik_sorot_tabel["elev"] + 12.0],
            mode="markers+text",
            text=[f"⭐ {titik_sorot_tabel['kode']}"],
            textposition="top center",
            marker=dict(size=13, color="#ffd600", symbol="diamond"),
            name=f"⭐ Titik Terpilih Tabel ({titik_sorot_tabel['kode']})"
        ))

    lat_tengah_3d = float((bounds.top + bounds.bottom) / 2.0)
    lebar_x_m = max(float((bounds.right - bounds.left) * 111320.0 * np.cos(np.radians(lat_tengah_3d))), 1.0)
    panjang_y_m = max(float((bounds.top - bounds.bottom) * 111132.0), 1.0)
    tinggi_z_m = max(float(np.nanmax(dem_arr) - np.nanmin(dem_arr)), 1.0)

    rasio_y_3d = panjang_y_m / lebar_x_m
    rasio_z_3d = max((tinggi_z_m / lebar_x_m) * float(eksagerasi_3d), 0.035)

    fig3d.update_layout(
        scene=dict(
            xaxis_title="Longitude",
            yaxis_title="Latitude",
            zaxis_title="Elevasi (mdpl)",
            aspectmode="manual",
            aspectratio=dict(x=1.0, y=rasio_y_3d, z=rasio_z_3d),
            camera=dict(
                eye=dict(x=1.45, y=-1.45, z=0.85)
            )
        ),
        margin=dict(l=0, r=0, t=20, b=0),
        height=650
    )
    st.plotly_chart(fig3d, use_container_width=True, config={"scrollZoom": True})

    # 3. TABEL GEOLOGI & REKOMENDASI TITIK TARGET
    st.subheader("🪨 Komposisi Satuan Batuan & Formasi Geologi Otomatis (ESDM + Multi-Satelit)")
    st.dataframe(df_geologi_auto, use_container_width=True)

    st.subheader("🎯 Rekomendasi Titik Target Lapangan & Potensi Mineral (Klik Baris untuk Sorot di Peta)")
    if has_float:
        st.caption("💡 **Tips Interaktif:** Klik salah satu kotak centang di sebelah kiri baris tabel untuk langsung menyorot posisi titik target tersebut (⭐) pada Peta 2D dan Model 3D di atas.")
        cols_tampil = [c for c in df_outcrop.columns if c != "elev_z"]
        col_cfg = {}
        if "foto_b64" in cols_tampil:
            col_cfg["foto_b64"] = st.column_config.ImageColumn("Foto Sampel Batuan", help="Foto batuan dari Excel", width="medium")

        st.dataframe(
            df_outcrop[cols_tampil],
            column_config=col_cfg,
            use_container_width=True,
            on_select="rerun",
            selection_mode="single-row",
            key="tabel_target_outcrop"
        )

        c1, c2, c3, c4 = st.columns(4)
        c1.download_button("📥 Unduh Target Singkapan (.csv)", df_outcrop.drop(columns=["elev_z", "foto_b64"], errors="ignore").to_csv(index=False), "Target_Singkapan_Terlacak.csv")
        c2.download_button("📥 Unduh GIS Singkapan (.geojson)", gdf_outcrop.to_json(), "Target_Singkapan_Terlacak.geojson")
        c3.download_button("📥 Unduh GeoTIFF 13-Band (10–15 m)", res["tif_bytes"], "Hasil_Prospeksi_Geologi_Presisi10m.tif")
        c4.download_button("📥 Unduh Geologi ESDM (.csv)", df_geologi_auto.to_csv(index=False), "Komposisi_Geologi_Otomatis.csv")
    else:
        st.caption("💡 **Tips Interaktif:** Klik salah satu baris tabel di bawah untuk menyorot titik target survei awal (⭐) pada Peta 2D dan Model 3D.")
        st.dataframe(
            df_all_targets,
            use_container_width=True,
            on_select="rerun",
            selection_mode="single-row",
            key="tabel_target_recon"
        )
        c1, c2, c3, c4 = st.columns(4)
        c1.download_button("📥 Unduh Target Survei Awal (.csv)", df_all_targets.to_csv(index=False), "Target_Survei_Otomatis_Satelit.csv")
        c2.download_button("📥 Unduh GIS Target Survei (.geojson)", gdf_all_targets.to_json(), "Target_Survei_Otomatis_Satelit.geojson")
        c3.download_button("📥 Unduh GeoTIFF 13-Band (10–15 m)", res["tif_bytes"], "Hasil_Prospeksi_Geologi_Presisi10m.tif")
        c4.download_button("📥 Unduh Geologi ESDM (.csv)", df_geologi_auto.to_csv(index=False), "Komposisi_Geologi_Otomatis.csv")

    # ==========================================================================
    # PEMBUATAN & UNDUHAN LAPORAN WORD (.DOCX) DENGAN KUNCI PASSWORD DOKUMEN
    # ==========================================================================
    st.divider()
    st.subheader("📄 Laporan Teknis Geologi & Kartografi Lengkap (.docx)")
    col_doc1, col_doc2 = st.columns([1.2, 2])
    with col_doc1:
        buat_ulang_word = st.button("🔄 Buat / Perbarui Laporan Word (.docx)", type="primary", use_container_width=True)

    if buat_ulang_word or "docx_bytes_siap" not in st.session_state:
        with st.spinner("Menyusun Peta Kartografi Resolusi Tinggi (Inset Gorontalo Akurat) & Laporan Teknis Word (.docx)..."):
            importlib.reload(laporan_word)
            gambar_laporan = laporan_word.buat_gambar_peta_dan_grafik_laporan(
                res["nama_proyek"], bounds, dem_arr, mpi_arr, geo_grid, iron_arr, clay_arr, silica_arr,
                struct_arr, jaringan_alur_dem, jaringan_osm, jalur_lacak, df_float, df_outcrop, df_recon, df_trap,
                profil_sumbu_m, profil_elev, batas_saprolit, estimasi_zona_bawah, label_sumbu_x,
                sayatan_lons, sayatan_lats, proyeksi_titik_ke_sayatan_m,
                gdf_aoi=res.get("gdf_roi")
            )
            st.session_state["docx_bytes_siap"] = laporan_word.buat_dokumen_word_lengkap(
                res["nama_proyek"], res["area_km2"], res["auto_scale"], bounds, dem_arr, mpi_arr, lit_arr,
                iron_arr, clay_arr, silica_arr, struct_arr, history_arr, soil_arr, spi_arr,
                df_geologi_auto, df_float, df_outcrop, df_recon, df_trap, gambar_laporan,
                paket_data_tabs=st.session_state.get("paket_data_tabs"),
                paket_foto_map=st.session_state.get("paket_foto_map"),
                gdf_aoi=res.get("gdf_roi")
            )
            st.session_state["docx_filename_siap"] = f"Laporan_Kajian_Geologi_Prospeksi_{res['nama_proyek'].replace(' ', '_')}.docx"

    with col_doc2:
        if not st.session_state.get("akses_unduh_laporan", False):
            with st.form("form_password_laporan"):
                pw_laporan = st.text_input(
                    "🔐 Masukkan Password Dokumen untuk Membuka Unduhan Laporan (.docx):",
                    type="password",
                    placeholder="Password khusus unduh laporan..."
                )
                buka_laporan = st.form_submit_button("🔓 Buka Kunci Unduhan Laporan", use_container_width=True)

            if buka_laporan:
                target_pw_doc = st.secrets.get("DOC_PASSWORD", "laporan2026")
                if hmac.compare_digest(pw_laporan, target_pw_doc):
                    st.session_state["akses_unduh_laporan"] = True
                    st.rerun()
                else:
                    st.error("❌ Password dokumen salah. Unduhan laporan tetap terkunci.")
        else:
            c_dl, c_lock = st.columns([3, 1])
            with c_dl:
                st.download_button(
                    label="📥 Unduh Laporan Teknis Lengkap (.docx)",
                    data=st.session_state["docx_bytes_siap"],
                    file_name=st.session_state["docx_filename_siap"],
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True
                )
            with c_lock:
                if st.button("🔒 Kunci Lagi", use_container_width=True):
                    st.session_state["akses_unduh_laporan"] = False
                    st.rerun()
