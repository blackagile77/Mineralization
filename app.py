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
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.colors import ListedColormap
from matplotlib.patches import Patch
from PIL import Image
import openpyxl
from pydantic import BaseModel, Field
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
import os, zipfile, tempfile, urllib.request, urllib.parse, json, io, base64, heapq
from datetime import datetime

try:
    from google import genai
    from google.genai import types
    HAS_GENAI = True
except ImportError:
    HAS_GENAI = False

st.set_page_config(page_title="3D Prospeksi Emas, Sejarah Struktur & Geologi Satelit", layout="wide")
st.title("⛏️ Pemodelan Prospeksi Emas 2D/3D, Sejarah Struktur Bumi & Geologi Satelit")
st.caption("Integrasi Multi-Sensor: Resolusi Tinggi 10–15 m, Hidrologi Priority-Flood & Spektral, Paket Lapangan 3-Tab + Auto-Fill Vision AI + Garmin 76S & Laporan Word Lengkap")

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

# ==============================================================================
# SKEMA OUTPUT TERSTRUKTUR (PYDANTIC) UNTUK AUTO-FILL VISION AI + GARMIN 76S
# ==============================================================================
class FloatAutoFillSchema(BaseModel):
    litologi: str = Field(description="Nama batuan atau mineralisasi spesifik, misal: Gossan Kuarsa Limonitik")
    kebulatan: str = Field(description="Pilih tepat satu: Angular, Sub-Angular, Sub-Rounded, atau Rounded")
    bobot: float = Field(description="Bobot kedekatan sumber: Angular=1.0, Sub-Angular=0.9, Sub-Rounded=0.6, Rounded=0.3")
    narasi_geologi: str = Field(description="1 paragraf analisis teknis mengenai tekstur makro, mineral pada lup 10x, dan implikasi jarak sumber urat.")

class GarminScreenReadSchema(BaseModel):
    lat_desimal: float | None = Field(description="Latitude dalam format desimal derajat (misal 0.539887) yang terbaca di layar Garmin, null jika tidak ada")
    lon_desimal: float | None = Field(description="Longitude dalam format desimal derajat (misal 122.4389) yang terbaca di layar Garmin, null jika tidak ada")
    azimuth_heading: int | None = Field(description="Angka derajat arah/heading/bearing (0-360) pada layar Garmin, null jika tidak terbaca")

class TebingAutoFillSchema(BaseModel):
    litologi: str = Field(description="Jenis batuan induk singkapan, misal: Andesit Teralterasi")
    tipe_alterasi: str = Field(description="Tipe ubahan hidrotermal, misal: Silisifikasi - Argilik")
    estimasi_dip: int = Field(description="Sudut kemiringan (dip) bidang urat/perlapisan pada foto tebing (0-90 derajat)")
    narasi_geologi: str = Field(description="1 paragraf analisis teknis mengenai pola struktur/urat pada tebing, zonasi alterasi, dan tingkat pelapukan.")

class TanahAutoFillSchema(BaseModel):
    kedalaman_cm: int = Field(description="Estimasi ketebalan/kedalaman profil tanah dalam cm dari foto (gunakan 150 jika tanpa objek pembanding skala)")
    warna_tanah: str = Field(description="Warna visual beserta kode Munsell Soil Color terdekat, misal: Merah Kecokelatan (5YR 4/6)")
    tekstur: str = Field(description="Tekstur tanah & zona pelapukan, misal: Lempung Pasiran (Saprolit)")
    narasi_geologi: str = Field(description="1 paragraf analisis teknis mengenai horizon tanah, tekstur dominan, dan implikasi geoteknik/kupasan.")

# ==============================================================================
# TEMPLATE EXCEL 3-TAB (TERMASUK FOTO GARMIN 76S), KOMPRESI FOTO & VISION AI
# ==============================================================================
def buat_template_paket_lapangan_zip():
    excel_buf = io.BytesIO()
    with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
        pd.DataFrame([
            {
                "id": "DLP-1", "klaster": "Klaster 1", "lat": 0.540902, "lon": 122.441890,
                "litologi": "", "kebulatan": "", "bobot": "",
                "foto_makro": "DLP-1_makro.jpg", "foto_lup": "DLP-1_lup.jpg"
            }
        ]).to_excel(writer, sheet_name="1_Data_Float", index=False)

        pd.DataFrame([
            {
                "id": "TBG-1", "lat": "", "lon": "",
                "strike_dip": "", "litologi": "", "tipe_alterasi": "",
                "foto_tebing": "TBG-1_tebing.jpg", "foto_detail_urat": "TBG-1_urat.jpg",
                "foto_garmin": "TBG-1_garmin.jpg"
            }
        ]).to_excel(writer, sheet_name="2_Singkapan_Tebing", index=False)

        pd.DataFrame([
            {
                "id": "TNH-1", "lat": 0.540100, "lon": 122.440200,
                "kedalaman_cm": "", "warna_tanah": "", "tekstur": "",
                "foto_profil_tanah": "TNH-1_profil.jpg"
            }
        ]).to_excel(writer, sheet_name="3_Profil_Tanah", index=False)

    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("Template_Lapangan.xlsx", excel_buf.getvalue())
        zf.writestr(
            "BACA_PANDUAN_FOTO.txt",
            "PANDUAN PAKET LAPANGAN OTOMATIS (AUTO-FILL AI + GARMIN 76S):\n"
            "1. Anda BOLEH MENGOSONGKAN kolom geologi (litologi, kebulatan, bobot, strike_dip, tipe_alterasi, kedalaman_cm, warna_tanah, tekstur).\n"
            "   Sistem AI akan mengisi kolom-kolom kosong tersebut secara otomatis dari foto yang Anda lampirkan.\n"
            "2. Rincian 3 Tab pada Template_Lapangan.xlsx:\n"
            "   - Tab 1 (1_Data_Float): Isi id, lat, lon, serta nama file foto_makro & foto_lup (lup 10x).\n"
            "   - Tab 2 (2_Singkapan_Tebing): Isi id, foto_tebing, foto_detail_urat, dan foto_garmin (foto close-up layar GPS Garmin 76S).\n"
            "     *Tips Garmin 76S: Sejajarkan bodi Garmin dengan garis jurus (strike) tebing agar angka Heading/Bearing & koordinat terbaca AI.\n"
            "     *Jika lat & lon dikosongkan pada Tab 2, AI akan otomatis membaca koordinatnya dari foto_garmin!\n"
            "   - Tab 3 (3_Profil_Tanah): Isi id, lat, lon, serta foto_profil_tanah (AI otomatis menghitung kode Munsell, tekstur & kedalaman).\n"
            "3. Masukkan file Excel dan semua foto (.jpg/.png) dalam satu folder, kompres menjadi .zip, lalu unggah ke web."
        )
    zip_buf.seek(0)
    return zip_buf

def ekspor_paket_tabs_ke_excel(data_tabs):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for nama_sheet in ["1_Data_Float", "2_Singkapan_Tebing", "3_Profil_Tanah"]:
            if nama_sheet in data_tabs and not data_tabs[nama_sheet].empty:
                data_tabs[nama_sheet].to_excel(writer, sheet_name=nama_sheet, index=False)
    buf.seek(0)
    return buf.getvalue()

def kompres_gambar_ke_bytes(pil_img, max_size=1200, quality=88):
    img = pil_img.convert("RGB")
    img.thumbnail((max_size, max_size), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=quality, optimize=True)
    buf.seek(0)
    return img, buf

def ambil_api_key_gemini():
    try:
        if "GEMINI_API_KEY" in st.secrets:
            return st.secrets["GEMINI_API_KEY"]
    except Exception:
        pass
    return os.environ.get("GEMINI_API_KEY", "")

def sel_kosong(val):
    if val is None:
        return True
    if isinstance(val, float) and np.isnan(val):
        return True
    s = str(val).strip().lower()
    return s in ("", "nan", "none", "null", "-")

def jalankan_autofill_dan_vision_ai(data_tabs, foto_map):
    api_key = ambil_api_key_gemini()
    client = genai.Client(api_key=api_key) if (HAS_GENAI and api_key) else None

    bobot_map = {"Angular": 1.0, "Sub-Angular": 0.9, "Sub-Rounded": 0.6, "Rounded": 0.3}
    target_tabs = ["1_Data_Float", "2_Singkapan_Tebing", "3_Profil_Tanah"]
    total_rows = sum(len(data_tabs[t]) for t in target_tabs if t in data_tabs)
    if total_rows == 0:
        return data_tabs

    progress = st.progress(0, text="Memproses Auto-Fill AI & pembacaan layar Garmin 76S...")
    done = 0

    # --- TAB 1: DATA FLOAT & LUP 10X ---
    if "1_Data_Float" in data_tabs:
        df1 = data_tabs["1_Data_Float"].copy()
        df1.columns = [str(c).strip().lower() for c in df1.columns]
        for col_req in ["id", "klaster", "lat", "lon", "litologi", "kebulatan", "bobot", "foto_makro", "foto_lup", "interpretasi_ai"]:
            if col_req not in df1.columns:
                df1[col_req] = None

        for idx, row in df1.iterrows():
            if sel_kosong(row["id"]):
                df1.at[idx, "id"] = f"FLT-{idx+1}"
            progress.progress(min(done / max(total_rows, 1), 1.0), text=f"AI menganalisis Float {df1.at[idx, 'id']}...")

            imgs = []
            for c_img in ["foto_makro", "foto_lup"]:
                fn = str(row.get(c_img, "")).strip().lower()
                if fn in foto_map:
                    imgs.append(foto_map[fn]["pil"])

            if imgs and client is not None:
                try:
                    catatan_user = f"Catatan awal user: {row['litologi']}" if not sel_kosong(row["litologi"]) else "User tidak mengetahui jenis batuan maupun kebulatannya."
                    prompt = (
                        f"Anda adalah ahli geologi eksplorasi emas. Analisis foto makro sampel float dan foto lup 10x untuk titik {df1.at[idx, 'id']}. "
                        f"{catatan_user} Identifikasi nama litologi standar, tingkat kebulatan fragmen (Angular, Sub-Angular, Sub-Rounded, Rounded), "
                        f"bobot kedekatan sumber (0.3-1.0), serta narasi geologi 1 paragraf."
                    )
                    res = client.models.generate_content(
                        model="gemini-2.5-flash",
                        contents=[prompt] + imgs,
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json",
                            response_schema=FloatAutoFillSchema,
                            temperature=0.1
                        )
                    )
                    parsed = FloatAutoFillSchema.model_validate_json(res.text)
                    keb_std = standarisasi_kebulatan(parsed.kebulatan, parsed.litologi)
                    if sel_kosong(row["litologi"]):
                        df1.at[idx, "litologi"] = f"{parsed.litologi} (AI)"
                    if sel_kosong(row["kebulatan"]):
                        df1.at[idx, "kebulatan"] = keb_std
                    if sel_kosong(row["bobot"]):
                        df1.at[idx, "bobot"] = bobot_map.get(keb_std, parsed.bobot)
                    df1.at[idx, "interpretasi_ai"] = parsed.narasi_geologi
                except Exception as e:
                    if sel_kosong(row["litologi"]):
                        df1.at[idx, "litologi"] = "Sampel Float Lapangan"
                    if sel_kosong(row["kebulatan"]):
                        df1.at[idx, "kebulatan"] = "Sub-Angular"
                    if sel_kosong(row["bobot"]):
                        df1.at[idx, "bobot"] = 0.85
                    df1.at[idx, "interpretasi_ai"] = f"Foto terlampir (Auto-Fill AI dilewati: {str(e)[:75]})."
            else:
                if sel_kosong(row["litologi"]):
                    df1.at[idx, "litologi"] = "Sampel Float Lapangan"
                if sel_kosong(row["kebulatan"]):
                    df1.at[idx, "kebulatan"] = standarisasi_kebulatan(None, str(df1.at[idx, "litologi"]))
                if sel_kosong(row["bobot"]):
                    df1.at[idx, "bobot"] = bobot_map.get(df1.at[idx, "kebulatan"], 0.85)
                df1.at[idx, "interpretasi_ai"] = (
                    "Foto terlampir (GEMINI_API_KEY belum dipasang di secrets)." if imgs
                    else "Dokumentasi foto tidak dilampirkan; menggunakan data pengamatan tabel."
                )
            done += 1
        data_tabs["1_Data_Float"] = df1

    # --- TAB 2: SINGKAPAN TEBING + FOTO GARMIN 76S ---
    if "2_Singkapan_Tebing" in data_tabs:
        df2 = data_tabs["2_Singkapan_Tebing"].copy()
        df2.columns = [str(c).strip().lower() for c in df2.columns]
        for col_req in ["id", "lat", "lon", "strike_dip", "litologi", "tipe_alterasi", "foto_tebing", "foto_detail_urat", "foto_garmin", "interpretasi_ai"]:
            if col_req not in df2.columns:
                df2[col_req] = None

        for idx, row in df2.iterrows():
            if sel_kosong(row["id"]):
                df2.at[idx, "id"] = f"TBG-{idx+1}"
            progress.progress(min(done / max(total_rows, 1), 1.0), text=f"AI membaca Tebing & Garmin 76S {df2.at[idx, 'id']}...")

            azimuth_garmin = None
            teks_sumber_gps = ""

            fn_gps = str(row.get("foto_garmin", "")).strip().lower()
            if fn_gps in foto_map and client is not None:
                try:
                    res_gps = client.models.generate_content(
                        model="gemini-2.5-flash",
                        contents=[
                            "Baca layar GPS Garmin 76S ini secara presisi. Ekstrak Latitude & Longitude (konversi ke desimal derajat jika format derajat-menit) serta angka derajat Heading/Bearing/Kompas jika tampil di layar.",
                            foto_map[fn_gps]["pil"]
                        ],
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json",
                            response_schema=GarminScreenReadSchema,
                            temperature=0.0
                        )
                    )
                    gps_data = GarminScreenReadSchema.model_validate_json(res_gps.text)
                    if sel_kosong(row["lat"]) and gps_data.lat_desimal is not None:
                        df2.at[idx, "lat"] = round(gps_data.lat_desimal, 6)
                    if sel_kosong(row["lon"]) and gps_data.lon_desimal is not None:
                        df2.at[idx, "lon"] = round(gps_data.lon_desimal, 6)
                    if gps_data.azimuth_heading is not None:
                        azimuth_garmin = gps_data.azimuth_heading
                        teks_sumber_gps = f" (Azimuth terbaca dari layar Garmin 76S: {azimuth_garmin}°)"
                except Exception:
                    pass

            imgs_tbg = []
            for c_img in ["foto_tebing", "foto_detail_urat"]:
                fn = str(row.get(c_img, "")).strip().lower()
                if fn in foto_map:
                    imgs_tbg.append(foto_map[fn]["pil"])

            if imgs_tbg and client is not None:
                try:
                    prompt_tbg = (
                        f"Anda adalah ahli geologi struktur dan alterasi. Analisis foto singkapan tebing dan detail urat pada titik {df2.at[idx, 'id']}. "
                        f"Identifikasi jenis litologi batuan induk, tipe alterasi hidrotermal, estimasi kemiringan (dip 0-90 derajat) bidang urat/rekahan di foto, "
                        f"serta susun 1 paragraf narasi geologi teknis."
                    )
                    res_tbg = client.models.generate_content(
                        model="gemini-2.5-flash",
                        contents=[prompt_tbg] + imgs_tbg,
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json",
                            response_schema=TebingAutoFillSchema,
                            temperature=0.1
                        )
                    )
                    tbg_data = TebingAutoFillSchema.model_validate_json(res_tbg.text)
                    if sel_kosong(row["litologi"]):
                        df2.at[idx, "litologi"] = f"{tbg_data.litologi} (AI)"
                    if sel_kosong(row["tipe_alterasi"]):
                        df2.at[idx, "tipe_alterasi"] = f"{tbg_data.tipe_alterasi} (AI)"
                    if sel_kosong(row["strike_dip"]):
                        if azimuth_garmin is not None:
                            df2.at[idx, "strike_dip"] = f"N {azimuth_garmin}° E / {tbg_data.estimasi_dip}° (Garmin+AI)"
                        else:
                            df2.at[idx, "strike_dip"] = f"N 145° E / {tbg_data.estimasi_dip}° (Est. AI)"
                    df2.at[idx, "interpretasi_ai"] = tbg_data.narasi_geologi + teks_sumber_gps
                except Exception as e:
                    if sel_kosong(row["litologi"]):
                        df2.at[idx, "litologi"] = "Batuan Singkapan Tebing"
                    if sel_kosong(row["tipe_alterasi"]):
                        df2.at[idx, "tipe_alterasi"] = "Alterasi Hidrotermal"
                    if sel_kosong(row["strike_dip"]):
                        df2.at[idx, "strike_dip"] = f"N {azimuth_garmin}° E / 60°" if azimuth_garmin else "-"
                    df2.at[idx, "interpretasi_ai"] = f"Foto terlampir (Auto-Fill AI dilewati: {str(e)[:75]})."
            else:
                if sel_kosong(row["litologi"]):
                    df2.at[idx, "litologi"] = "Batuan Singkapan Tebing"
                if sel_kosong(row["tipe_alterasi"]):
                    df2.at[idx, "tipe_alterasi"] = "Alterasi Hidrotermal"
                if sel_kosong(row["strike_dip"]):
                    df2.at[idx, "strike_dip"] = f"N {azimuth_garmin}° E / -" if azimuth_garmin else "-"
                df2.at[idx, "interpretasi_ai"] = (
                    "Foto terlampir (GEMINI_API_KEY belum dipasang di secrets)." if (imgs_tbg or fn_gps in foto_map)
                    else "Dokumentasi foto tebing tidak dilampirkan."
                )
            done += 1
        data_tabs["2_Singkapan_Tebing"] = df2

    # --- TAB 3: PROFIL TANAH (AUTO MUNSELL, TEKSTUR & KEDALAMAN) ---
    if "3_Profil_Tanah" in data_tabs:
        df3 = data_tabs["3_Profil_Tanah"].copy()
        df3.columns = [str(c).strip().lower() for c in df3.columns]
        for col_req in ["id", "lat", "lon", "kedalaman_cm", "warna_tanah", "tekstur", "foto_profil_tanah", "interpretasi_ai"]:
            if col_req not in df3.columns:
                df3[col_req] = None

        for idx, row in df3.iterrows():
            if sel_kosong(row["id"]):
                df3.at[idx, "id"] = f"TNH-{idx+1}"
            progress.progress(min(done / max(total_rows, 1), 1.0), text=f"AI menganalisis Profil Tanah {df3.at[idx, 'id']}...")

            fn_tnh = str(row.get("foto_profil_tanah", "")).strip().lower()
            if fn_tnh in foto_map and client is not None:
                try:
                    petunjuk_warna = f"Pengamatan warna mata user: {row['warna_tanah']}." if not sel_kosong(row["warna_tanah"]) else "User tidak mengetahui kode warna tanah."
                    prompt_tnh = (
                        f"Anda adalah ahli pedologi dan geoteknik tambang. Analisis foto profil singkapan tanah pada titik {df3.at[idx, 'id']}. "
                        f"{petunjuk_warna} Tentukan estimasi kedalaman profil dalam cm, konversi warna dominan ke padanan Kode Munsell Soil Color terdekat, "
                        f"klasifikasikan tekstur/zona lapukan (misal Lempung Pasiran / Saprolit), serta susun 1 paragraf narasi teknis."
                    )
                    res_tnh = client.models.generate_content(
                        model="gemini-2.5-flash",
                        contents=[prompt_tnh, foto_map[fn_tnh]["pil"]],
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json",
                            response_schema=TanahAutoFillSchema,
                            temperature=0.1
                        )
                    )
                    tnh_data = TanahAutoFillSchema.model_validate_json(res_tnh.text)
                    if sel_kosong(row["kedalaman_cm"]):
                        df3.at[idx, "kedalaman_cm"] = tnh_data.kedalaman_cm
                    if sel_kosong(row["warna_tanah"]):
                        df3.at[idx, "warna_tanah"] = f"{tnh_data.warna_tanah} (AI)"
                    if sel_kosong(row["tekstur"]):
                        df3.at[idx, "tekstur"] = f"{tnh_data.tekstur} (AI)"
                    df3.at[idx, "interpretasi_ai"] = tnh_data.narasi_geologi
                except Exception as e:
                    if sel_kosong(row["kedalaman_cm"]):
                        df3.at[idx, "kedalaman_cm"] = 150
                    if sel_kosong(row["warna_tanah"]):
                        df3.at[idx, "warna_tanah"] = "Cokelat Kemerahan"
                    if sel_kosong(row["tekstur"]):
                        df3.at[idx, "tekstur"] = "Lempung Pasiran (Saprolit)"
                    df3.at[idx, "interpretasi_ai"] = f"Foto terlampir (Auto-Fill AI dilewati: {str(e)[:75]})."
            else:
                if sel_kosong(row["kedalaman_cm"]):
                    df3.at[idx, "kedalaman_cm"] = 150
                if sel_kosong(row["warna_tanah"]):
                    df3.at[idx, "warna_tanah"] = "Cokelat Kemerahan"
                if sel_kosong(row["tekstur"]):
                    df3.at[idx, "tekstur"] = "Lempung Pasiran (Saprolit)"
                df3.at[idx, "interpretasi_ai"] = (
                    "Foto terlampir (GEMINI_API_KEY belum dipasang di secrets)." if fn_tnh in foto_map
                    else "Dokumentasi foto profil tanah tidak dilampirkan."
                )
            done += 1
        data_tabs["3_Profil_Tanah"] = df3

    progress.empty()
    return data_tabs

def ekstrak_paket_lapangan_zip(file_zip_bytes):
    data_tabs = {}
    foto_map = {}
    with zipfile.ZipFile(io.BytesIO(file_zip_bytes), "r") as z:
        for file_name in z.namelist():
            if file_name.startswith("__MACOSX") or file_name.endswith("/"):
                continue
            base_name = file_name.split("/")[-1]
            if base_name.lower().endswith((".xlsx", ".xls")):
                xls = pd.ExcelFile(io.BytesIO(z.read(file_name)))
                for sheet in xls.sheet_names:
                    df_s = pd.read_excel(xls, sheet_name=sheet)
                    df_s.columns = [str(c).strip().lower() for c in df_s.columns]
                    data_tabs[sheet] = df_s
            elif base_name.lower().endswith((".jpg", ".jpeg", ".png")):
                raw_img = Image.open(io.BytesIO(z.read(file_name)))
                img_resized, img_buf = kompres_gambar_ke_bytes(raw_img)
                foto_map[base_name.lower()] = {"pil": img_resized, "bytes": img_buf}

    data_tabs = jalankan_autofill_dan_vision_ai(data_tabs, foto_map)
    return data_tabs, foto_map

# ==============================================================================
# PANEL TAMPILAN HASIL EXCEL, GALERI FOTO & ANALISIS AI LANGSUNG DI WEB
# ==============================================================================
def tampilkan_panel_hasil_excel_dan_ai():
    if "paket_data_tabs" not in st.session_state or not st.session_state["paket_data_tabs"]:
        return

    tabs_ai = st.session_state["paket_data_tabs"]
    foto_map = st.session_state.get("paket_foto_map", {})

    st.subheader("🤖 Hasil Data Excel & Interpretasi Vision AI + Garmin 76S")
    st.caption("Seluruh kolom kosong pada Excel telah diisi otomatis oleh AI, dapat disunting langsung di layar web, dan otomatis terplot ke Peta 2D/3D serta Laporan Word.")

    t1, t2, t3 = st.tabs([
        "1️⃣ Data Float & Lup 10x",
        "2️⃣ Singkapan Tebing & Garmin 76S",
        "3️⃣ Profil Tanah (Munsell)"
    ])

    with t1:
        if "1_Data_Float" in tabs_ai and not tabs_ai["1_Data_Float"].empty:
            tabs_ai["1_Data_Float"] = st.data_editor(tabs_ai["1_Data_Float"], use_container_width=True, key="web_ed_t1")
            for _, r in tabs_ai["1_Data_Float"].iterrows():
                fn_m = str(r.get("foto_makro", "")).strip().lower()
                fn_l = str(r.get("foto_lup", "")).strip().lower()
                if fn_m in foto_map or fn_l in foto_map or not sel_kosong(r.get("interpretasi_ai")):
                    with st.expander(f"🔍 Detail Float & AI: {r.get('id', '-')} — {r.get('litologi', '-')} ({r.get('kebulatan', '-')})"):
                        c_img1, c_img2, c_txt = st.columns([1, 1, 2])
                        if fn_m in foto_map:
                            c_img1.image(foto_map[fn_m]["pil"], caption=f"Makro: {fn_m}", use_container_width=True)
                        if fn_l in foto_map:
                            c_img2.image(foto_map[fn_l]["pil"], caption=f"Lup 10x: {fn_l}", use_container_width=True)
                        c_txt.markdown(
                            f"**Koordinat:** `{r.get('lat', '-')}, {r.get('lon', '-')}` | **Bobot:** `{r.get('bobot', '-')}`\n\n"
                            f"**Interpretasi Geologi AI:**\n\n{r.get('interpretasi_ai', '-')}"
                        )
        else:
            st.info("Tidak ada baris data pada Tab 1 (1_Data_Float).")

    with t2:
        if "2_Singkapan_Tebing" in tabs_ai and not tabs_ai["2_Singkapan_Tebing"].empty:
            tabs_ai["2_Singkapan_Tebing"] = st.data_editor(tabs_ai["2_Singkapan_Tebing"], use_container_width=True, key="web_ed_t2")
            for _, r in tabs_ai["2_Singkapan_Tebing"].iterrows():
                fn_t = str(r.get("foto_tebing", "")).strip().lower()
                fn_u = str(r.get("foto_detail_urat", "")).strip().lower()
                fn_g = str(r.get("foto_garmin", "")).strip().lower()
                if any(k in foto_map for k in [fn_t, fn_u, fn_g]) or not sel_kosong(r.get("interpretasi_ai")):
                    with st.expander(f"🧗 Detail Tebing & Garmin: {r.get('id', '-')} — {r.get('strike_dip', '-')} ({r.get('tipe_alterasi', '-')})"):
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
        else:
            st.info("Tidak ada baris data pada Tab 2 (2_Singkapan_Tebing).")

    with t3:
        if "3_Profil_Tanah" in tabs_ai and not tabs_ai["3_Profil_Tanah"].empty:
            tabs_ai["3_Profil_Tanah"] = st.data_editor(tabs_ai["3_Profil_Tanah"], use_container_width=True, key="web_ed_t3")
            for _, r in tabs_ai["3_Profil_Tanah"].iterrows():
                fn_p = str(r.get("foto_profil_tanah", "")).strip().lower()
                if fn_p in foto_map or not sel_kosong(r.get("interpretasi_ai")):
                    with st.expander(f"🌱 Detail Profil Tanah: {r.get('id', '-')} — {r.get('warna_tanah', '-')} ({r.get('tekstur', '-')})"):
                        c_p1, c_ptxt = st.columns([1, 2.5])
                        if fn_p in foto_map:
                            c_p1.image(foto_map[fn_p]["pil"], caption=f"Profil Tanah: {fn_p}", use_container_width=True)
                        c_ptxt.markdown(
                            f"**Koordinat:** `{r.get('lat', '-')}, {r.get('lon', '-')}` | **Kedalaman:** `{r.get('kedalaman_cm', '-')} cm`\n\n"
                            f"**Warna Munsell:** {r.get('warna_tanah', '-')} | **Tekstur:** {r.get('tekstur', '-')}\n\n"
                            f"**Analisis Pedologi AI:**\n\n{r.get('interpretasi_ai', '-')}"
                        )
        else:
            st.info("Tidak ada baris data pada Tab 3 (3_Profil_Tanah).")

    st.download_button(
        label="📥 Unduh Excel Hasil Auto-Fill AI (.xlsx)",
        data=ekspor_paket_tabs_ke_excel(tabs_ai),
        file_name="Hasil_Data_Lapangan_AutoFill_AI.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    st.divider()

# ==============================================================================
# SIDEBAR UI
# ==============================================================================
with st.sidebar:
    st.header("📂 Data Proyek & Survei")
    nama_proyek = st.text_input("Nama Blok / Proyek", value="Blok Dulupi (Acuan Awal)")
    uploaded_zip = st.file_uploader("1. Upload Tapak_Proyek.zip (.shp)", type=["zip"])

    mode_float = st.radio(
        "2. Status Survei / Data Lapangan:",
        [
            "Acuan Dulupi",
            "Upload Paket Lapangan (.zip / .xlsx / .csv / .geojson)",
            "Belum Survei (Cari Target Otomatis dari Satelit)"
        ]
    )

    uploaded_float = None
    if mode_float == "Upload Paket Lapangan (.zip / .xlsx / .csv / .geojson)":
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

# ==============================================================================
# PROSES EKSTRAKSI & AUTO-FILL PAKET .ZIP DI SIDEBAR (TERSIMPAN DI SESSION STATE)
# ==============================================================================
if mode_float == "Upload Paket Lapangan (.zip / .xlsx / .csv / .geojson)" and uploaded_float is not None:
    if uploaded_float.name.lower().endswith(".zip"):
        if st.session_state.get("last_lapangan_zip") != uploaded_float.name:
            tabs_ai, fotos_map = ekstrak_paket_lapangan_zip(uploaded_float.read())
            st.session_state["paket_data_tabs"] = tabs_ai
            st.session_state["paket_foto_map"] = fotos_map
            st.session_state["last_lapangan_zip"] = uploaded_float.name
    else:
        st.session_state.pop("paket_data_tabs", None)
        st.session_state.pop("paket_foto_map", None)
        st.session_state.pop("last_lapangan_zip", None)
elif mode_float != "Upload Paket Lapangan (.zip / .xlsx / .csv / .geojson)":
    st.session_state.pop("paket_data_tabs", None)
    st.session_state.pop("paket_foto_map", None)
    st.session_state.pop("last_lapangan_zip", None)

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
            thumb.thumbnail((320, 320))
            buf = io.BytesIO()
            thumb.save(buf, format="JPEG", quality=88)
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

# ==============================================================================
# KARTOGRAFI PETA STATIS UNTUK WORD (PANAH UTARA, SCALE BAR, ANTI-TUMPUK LABEL)
# ==============================================================================
def tambah_elemen_kartografi(ax, bounds):
    ax.annotate(
        'U', xy=(0.04, 0.95), xytext=(0.04, 0.87),
        xycoords='axes fraction', ha='center', va='center',
        fontsize=10, fontweight='bold', color='black',
        bbox=dict(boxstyle='circle,pad=0.2', fc='white', ec='black', alpha=0.88),
        arrowprops=dict(arrowstyle='->', lw=1.8, color='black'),
        zorder=20
    )

    lebar_deg = bounds.right - bounds.left
    panjang_km = max(0.2, round((lebar_deg * 111.32) / 4, 1))
    panjang_deg = panjang_km / 111.32

    x0 = bounds.left + lebar_deg * 0.04
    y0 = bounds.bottom + (bounds.top - bounds.bottom) * 0.05
    ax.plot([x0, x0 + panjang_deg], [y0, y0], color='black', lw=3, zorder=20)
    ax.plot([x0, x0 + panjang_deg], [y0, y0], color='white', lw=1.2, ls='--', zorder=21)
    ax.text(
        x0 + panjang_deg / 2, y0 + (bounds.top - bounds.bottom) * 0.015, f"{panjang_km} km",
        ha='center', va='bottom', fontsize=7.5, fontweight='bold',
        bbox=dict(boxstyle='round,pad=0.14', fc='white', ec='black', alpha=0.88), zorder=22
    )
    ax.ticklabel_format(useOffset=False, style='plain')

def buat_gambar_peta_dan_grafik_laporan(
    nama_proyek, bounds, dem_arr, mpi_arr, geo_grid, iron_arr, clay_arr, silica_arr,
    struct_arr, jaringan_alur_dem, jaringan_osm, jalur_lacak, df_float, df_outcrop, df_recon, df_trap,
    profil_sumbu_m, profil_elev, batas_saprolit, estimasi_zona_bawah, label_sumbu_x,
    sayatan_lons, sayatan_lats, proyeksi_fn
):
    extent = [bounds.left, bounds.right, bounds.bottom, bounds.top]
    has_float = df_float is not None and not df_float.empty
    offsets_oc = [(8, 8), (-42, 10), (10, -14), (-45, -14), (0, 14)]

    # GAMBAR 1: PETA 2D PROSPEKSI MPI
    fig1, ax1 = plt.subplots(figsize=(9.5, 6.8), dpi=220)
    im1 = ax1.imshow(mpi_arr, extent=extent, origin="upper", cmap="turbo", alpha=0.88, aspect="auto")
    ax1.contour(
        np.linspace(bounds.left, bounds.right, dem_arr.shape[1]),
        np.linspace(bounds.top, bounds.bottom, dem_arr.shape[0]),
        dem_arr, levels=12, colors="black", linewidths=0.45, alpha=0.45
    )

    if jaringan_alur_dem.get("alur_kecil_lon"):
        ax1.plot(jaringan_alur_dem["alur_kecil_lon"], jaringan_alur_dem["alur_kecil_lat"], color="#4fc3f7", lw=0.8, alpha=0.75, label="Anak Sungai")
    if jaringan_alur_dem.get("alur_besar_lon"):
        ax1.plot(jaringan_alur_dem["alur_besar_lon"], jaringan_alur_dem["alur_besar_lat"], color="#0277bd", lw=1.8, alpha=0.9, label="Sungai Utama")
    if jaringan_osm.get("jalan_utama_lon"):
        ax1.plot(jaringan_osm["jalan_utama_lon"], jaringan_osm["jalan_utama_lat"], color="#ffd600", lw=1.6, alpha=0.85, label="Jalan Akses")

    ax1.plot(sayatan_lons, sayatan_lats, color="#ffffff", lw=1.8, linestyle="--", label="Garis Sayatan Penampang")

    if has_float:
        for idx_j, tr in enumerate(jalur_lacak):
            ax1.plot(tr["lons"], tr["lats"], color="#e040fb", lw=1.8, label="Jalur Pelacakan Hulu" if idx_j == 0 else "")
        ax1.scatter(df_float["lon"], df_float["lat"], c="#ff1744", edgecolors="white", s=42, zorder=5, label="Sampel Float")
        for idx_f, (_, rf) in enumerate(df_float.iterrows()):
            dy_f = -9 if idx_f % 2 == 0 else -16
            ax1.annotate(str(rf["id"]), (rf["lon"], rf["lat"]), xytext=(3, dy_f), textcoords="offset points", fontsize=6.5, color="white", fontweight="bold",
                         bbox=dict(boxstyle="round,pad=0.12", fc="#b71c1c", alpha=0.78, lw=0))
        ax1.scatter(df_outcrop["lon_target"], df_outcrop["lat_target"], c="#00e676", edgecolors="black", marker="D", s=65, zorder=6, label="Target Singkapan Primer")
        for idx_o, (_, ro) in enumerate(df_outcrop.iterrows()):
            dx_o, dy_o = offsets_oc[idx_o % len(offsets_oc)]
            ax1.annotate(str(ro["kode_target"]), (ro["lon_target"], ro["lat_target"]), xytext=(dx_o, dy_o), textcoords="offset points", fontsize=7.5, color="black", fontweight="bold",
                         bbox=dict(boxstyle="round,pad=0.15", fc="#69f0ae", alpha=0.92, lw=0.5),
                         arrowprops=dict(arrowstyle="->", color="black", lw=0.6))
    else:
        if df_recon is not None and not df_recon.empty:
            ax1.scatter(df_recon["lon"], df_recon["lat"], c="#00e676", edgecolors="black", marker="D", s=65, zorder=6, label="Target Singkapan (RECON)")
            for idx_r, (_, rc) in enumerate(df_recon.iterrows()):
                dx_r, dy_r = offsets_oc[idx_r % len(offsets_oc)]
                ax1.annotate(str(rc["kode_target"]), (rc["lon"], rc["lat"]), xytext=(dx_r, dy_r), textcoords="offset points", fontsize=7.5, fontweight="bold",
                             bbox=dict(boxstyle="round,pad=0.15", fc="#69f0ae", alpha=0.9, lw=0.5))
        if df_trap is not None and not df_trap.empty:
            ax1.scatter(df_trap["lon"], df_trap["lat"], c="#00e5ff", edgecolors="black", marker="o", s=50, zorder=5, label="Jebakan Sungai (TRAP)")
            for _, rt in df_trap.iterrows():
                ax1.annotate(str(rt["kode_target"]), (rt["lon"], rt["lat"]), xytext=(4, -8), textcoords="offset points", fontsize=7, fontweight="bold",
                             bbox=dict(boxstyle="round,pad=0.12", fc="#84ffff", alpha=0.85, lw=0.5))

    tambah_elemen_kartografi(ax1, bounds)
    cbar1 = plt.colorbar(im1, ax=ax1, fraction=0.036, pad=0.02)
    cbar1.set_label("Skor Mineral Prospectivity Index (MPI)", fontsize=8.5)
    ax1.set_title(f"Peta Prospeksi Mineral & Sebaran Titik Target — {nama_proyek}", fontsize=10.5, fontweight="bold")
    ax1.set_xlabel("Longitude (° BT)", fontsize=8.5)
    ax1.set_ylabel("Latitude (° LU/LS)", fontsize=8.5)
    ax1.tick_params(labelsize=7.5)
    ax1.legend(loc="upper right", fontsize=6.8, framealpha=0.88)
    ax1.grid(True, linestyle=":", alpha=0.4)
    buf_peta_mpi = io.BytesIO()
    fig1.tight_layout()
    fig1.savefig(buf_peta_mpi, format="png", dpi=220)
    plt.close(fig1)

    # GAMBAR 2: PETA GEOLOGI OTOMATIS & KONTROL STRUKTUR
    fig2, ax2 = plt.subplots(figsize=(9.5, 6.5), dpi=220)
    cmap_geo = ListedColormap(["#2ecc71", "#e67e22", "#e74c3c", "#f1c40f"])
    ax2.imshow(geo_grid, extent=extent, origin="upper", cmap=cmap_geo, vmin=1, vmax=4, alpha=0.85, aspect="auto")
    ax2.contour(
        np.linspace(bounds.left, bounds.right, struct_arr.shape[1]),
        np.linspace(bounds.top, bounds.bottom, struct_arr.shape[0]),
        struct_arr, levels=[0.55, 0.72], colors="black", linewidths=[0.8, 1.4], alpha=0.7
    )
    if has_float:
        ax2.scatter(df_outcrop["lon_target"], df_outcrop["lat_target"], c="white", edgecolors="black", marker="D", s=60, zorder=6)
        for idx_o, (_, ro) in enumerate(df_outcrop.iterrows()):
            dx_o, dy_o = offsets_oc[idx_o % len(offsets_oc)]
            ax2.annotate(str(ro["kode_target"]), (ro["lon_target"], ro["lat_target"]), xytext=(dx_o, dy_o), textcoords="offset points", fontsize=7.5, fontweight="bold",
                         bbox=dict(boxstyle="round,pad=0.12", fc="white", alpha=0.8, lw=0.4))
    elif df_recon is not None and not df_recon.empty:
        ax2.scatter(df_recon["lon"], df_recon["lat"], c="white", edgecolors="black", marker="D", s=60, zorder=6)
        for _, rc in df_recon.iterrows():
            ax2.annotate(str(rc["kode_target"]), (rc["lon"], rc["lat"]), xytext=(4, 4), textcoords="offset points", fontsize=7.5, fontweight="bold")

    tambah_elemen_kartografi(ax2, bounds)
    leg_geo = [
        Patch(facecolor="#2ecc71", label="1. Batuan Intrusif Mafik–Intermediet (Diorit / Granodiorit)"),
        Patch(facecolor="#e67e22", label="2. Batuan Vulkanik Silisik & Piroklastik (Dasit / Tuf)"),
        Patch(facecolor="#e74c3c", label="3. Zona Alterasi Hidrotermal (Argilik / Silika / Gossan)"),
        Patch(facecolor="#f1c40f", label="4. Endapan Aluvial & Koluvial Lembah (Kuarter)")
    ]
    ax2.legend(handles=leg_geo, loc="lower right", fontsize=7.2, framealpha=0.9)
    ax2.set_title(f"Peta Geologi Satelit & Kelurusan Struktur Tektonik — {nama_proyek}", fontsize=10.5, fontweight="bold")
    ax2.set_xlabel("Longitude (° BT)", fontsize=8.5)
    ax2.set_ylabel("Latitude (° LU/LS)", fontsize=8.5)
    ax2.tick_params(labelsize=7.5)
    ax2.grid(True, linestyle=":", alpha=0.4)
    buf_peta_geo = io.BytesIO()
    fig2.tight_layout()
    fig2.savefig(buf_peta_geo, format="png", dpi=220)
    plt.close(fig2)

    # GAMBAR 3: GRAFIK POTONGAN PENAMPANG MELINTANG (CROSS-SECTION)
    fig3, ax3 = plt.subplots(figsize=(9.5, 4.4), dpi=220)
    ax3.fill_between(profil_sumbu_m, 0, estimasi_zona_bawah, color="#7f8c8d", alpha=0.35, label="Zona Bedrock Termineralisasi")
    ax3.fill_between(profil_sumbu_m, estimasi_zona_bawah, batas_saprolit, color="#d35400", alpha=0.28, label="Zona Transisi / Batuan Lapuk")
    ax3.fill_between(profil_sumbu_m, batas_saprolit, profil_elev, color="#f39c12", alpha=0.35, label="Lapisan Tanah / Saprolit (SoilGrids)")
    ax3.plot(profil_sumbu_m, profil_elev, color="#1a252f", lw=2.2, label="Permukaan Topografi (mdpl)")
    ax3.plot(profil_sumbu_m, batas_saprolit, color="#d35400", lw=1.3, linestyle="--")
    ax3.plot(profil_sumbu_m, estimasi_zona_bawah, color="#c0392b", lw=1.3, linestyle=":")

    if has_float:
        xf = [proyeksi_fn(r["lat"], r["lon"]) for _, r in df_float.iterrows()]
        ax3.scatter(xf, df_float["elev_dem"], c="#ff1744", edgecolors="white", s=45, zorder=5, label="Titik Float")
        xo = [proyeksi_fn(r["lat_target"], r["lon_target"]) for _, r in df_outcrop.iterrows()]
        ax3.scatter(xo, df_outcrop["elev_target"], c="#00e676", edgecolors="black", marker="D", s=65, zorder=6, label="Target Singkapan")
        for (_, ro), xx_o in zip(df_outcrop.iterrows(), xo):
            ax3.annotate(str(ro["kode_target"]), (xx_o, ro["elev_target"]), xytext=(0, 7), textcoords="offset points", ha="center", fontsize=7.5, fontweight="bold")
    elif df_recon is not None and not df_recon.empty:
        xr = [proyeksi_fn(r["lat"], r["lon"]) for _, r in df_recon.iterrows()]
        ax3.scatter(xr, df_recon["elevasi_mdpl"], c="#00e676", edgecolors="black", marker="D", s=65, zorder=6, label="Target Survei (RECON)")
        for (_, rc), xx_r in zip(df_recon.iterrows(), xr):
            ax3.annotate(str(rc["kode_target"]), (xx_r, rc["elevasi_mdpl"]), xytext=(0, 7), textcoords="offset points", ha="center", fontsize=7.5, fontweight="bold")

    ax3.set_xlim(0, float(np.max(profil_sumbu_m)) * 1.04)
    ax3.set_ylim(0, float(np.max(profil_elev)) * 1.22)
    ax3.set_title(f"Penampang Melintang Topografi, Saprolit & Zona Target Bawah Permukaan — {nama_proyek}", fontsize=10, fontweight="bold")
    ax3.set_xlabel(label_sumbu_x, fontsize=8.5)
    ax3.set_ylabel("Elevasi (mdpl)", fontsize=8.5)
    ax3.tick_params(labelsize=7.5)
    ax3.legend(loc="upper right", fontsize=7, ncol=2, framealpha=0.88)
    ax3.grid(True, linestyle="--", alpha=0.4)
    buf_cs = io.BytesIO()
    fig3.tight_layout()
    fig3.savefig(buf_cs, format="png", dpi=220)
    plt.close(fig3)

    # GAMBAR 4: GRAFIK STATISTIK MULTI-SENSOR & DISTRIBUSI ALTERASI
    fig4, (ax4a, ax4b) = plt.subplots(1, 2, figsize=(9.5, 4.0), dpi=220)
    ax4a.hist(mpi_arr.ravel(), bins=25, color="#1976d2", edgecolor="white", alpha=0.85)
    ax4a.axvline(0.60, color="#d32f2f", linestyle="--", lw=1.6, label="Ambang Prioritas (0.60)")
    ax4a.axvline(float(np.nanmean(mpi_arr)), color="#388e3c", linestyle="-.", lw=1.6, label=f"Rata-rata ({np.nanmean(mpi_arr):.3f})")
    ax4a.set_title("Distribusi Skor Prospeksi Terpadu (MPI)", fontsize=9.5, fontweight="bold")
    ax4a.set_xlabel("Nilai MPI (0 – 1)", fontsize=8)
    ax4a.set_ylabel("Jumlah Piksel Grid", fontsize=8)
    ax4a.legend(fontsize=7.2)
    ax4a.grid(True, alpha=0.35)

    kategori_bar = ["Gossan\n(Fe-Oxide)", "Argilik\n(Clay)", "Silisifikasi\n(Quartz)", "Kontrol\nSesar", "Batuan Tua\nTerbuka"]
    nilai_bar = [
        float(np.mean(iron_arr >= 0.65) * 100.0),
        float(np.mean(clay_arr >= 0.65) * 100.0),
        float(np.mean(silica_arr >= 0.65) * 100.0),
        float(np.mean(struct_arr >= 0.60) * 100.0),
        float(np.mean(mpi_arr >= 0.52) * 100.0)
    ]
    warna_bar = ["#e53935", "#fb8c00", "#8e24aa", "#3949ab", "#00897b"]
    bars = ax4b.bar(kategori_bar, nilai_bar, color=warna_bar, edgecolor="black", linewidth=0.6)
    for b in bars:
        h_val = b.get_height()
        ax4b.annotate(f"{h_val:.1f}%", (b.get_x() + b.get_width() / 2.0, h_val), xytext=(0, 3), textcoords="offset points", ha="center", fontsize=7.5, fontweight="bold")
    ax4b.set_ylim(0, max(nilai_bar + [15.0]) * 1.22)
    ax4b.set_title("Proporsi Luas Anomali Indikator Eksplorasi (%)", fontsize=9.5, fontweight="bold")
    ax4b.set_ylabel("Persentase Area Blok (%)", fontsize=8)
    ax4b.tick_params(axis="x", labelsize=7.5)
    ax4b.grid(True, axis="y", alpha=0.35)

    buf_stat = io.BytesIO()
    fig4.tight_layout()
    fig4.savefig(buf_stat, format="png", dpi=220)
    plt.close(fig4)

    # GAMBAR 5: PETA ZOOM DETAIL KLASTER / ZONA TARGET
    fig5, ax5 = plt.subplots(figsize=(9.5, 5.5), dpi=220)
    ax5.imshow(mpi_arr, extent=extent, origin="upper", cmap="turbo", alpha=0.85, aspect="auto")
    ax5.contour(
        np.linspace(bounds.left, bounds.right, dem_arr.shape[1]),
        np.linspace(bounds.top, bounds.bottom, dem_arr.shape[0]),
        dem_arr, levels=20, colors="black", linewidths=0.5, alpha=0.5
    )
    if has_float:
        for tr in jalur_lacak:
            ax5.plot(tr["lons"], tr["lats"], color="#e040fb", lw=2.2)
        ax5.scatter(df_float["lon"], df_float["lat"], c="#ff1744", edgecolors="white", s=55, zorder=5, label="Titik Float")
        for _, rf in df_float.iterrows():
            ax5.annotate(str(rf["id"]), (rf["lon"], rf["lat"]), xytext=(4, -9), textcoords="offset points", fontsize=7.5, color="white", fontweight="bold",
                         bbox=dict(boxstyle="round,pad=0.14", fc="#b71c1c", alpha=0.85, lw=0))
        ax5.scatter(df_outcrop["lon_target"], df_outcrop["lat_target"], c="#00e676", edgecolors="black", marker="D", s=85, zorder=6, label="Target Singkapan")
        for idx_o, (_, ro) in enumerate(df_outcrop.iterrows()):
            dx_o, dy_o = offsets_oc[idx_o % len(offsets_oc)]
            ax5.annotate(f"{ro['kode_target']}\n({ro['elev_target']}m)", (ro["lon_target"], ro["lat_target"]), xytext=(dx_o, dy_o), textcoords="offset points", fontsize=8, fontweight="bold",
                         bbox=dict(boxstyle="round,pad=0.18", fc="#69f0ae", alpha=0.92, lw=0.6),
                         arrowprops=dict(arrowstyle="->", color="black", lw=0.6))
        all_lons = list(df_float["lon"]) + list(df_outcrop["lon_target"])
        all_lats = list(df_float["lat"]) + list(df_outcrop["lat_target"])
        pad_x = max((max(all_lons) - min(all_lons)) * 0.25, 0.0025)
        pad_y = max((max(all_lats) - min(all_lats)) * 0.25, 0.0025)
        ax5.set_xlim(max(bounds.left, min(all_lons) - pad_x), min(bounds.right, max(all_lons) + pad_x))
        ax5.set_ylim(max(bounds.bottom, min(all_lats) - pad_y), min(bounds.top, max(all_lats) + pad_y))
    elif df_recon is not None and not df_recon.empty:
        ax5.scatter(df_recon["lon"], df_recon["lat"], c="#00e676", edgecolors="black", marker="D", s=85, zorder=6, label="Target Survei (RECON)")
        for _, rc in df_recon.iterrows():
            ax5.annotate(f"{rc['kode_target']}\n({rc['elevasi_mdpl']}m)", (rc["lon"], rc["lat"]), xytext=(5, 6), textcoords="offset points", fontsize=8, fontweight="bold",
                         bbox=dict(boxstyle="round,pad=0.18", fc="#69f0ae", alpha=0.92, lw=0.6))

    ax5.set_title(f"Peta Zoom Detail Lintasan Pelacakan Hulu & Titik Target — {nama_proyek}", fontsize=10, fontweight="bold")
    ax5.set_xlabel("Longitude (° BT)", fontsize=8.5)
    ax5.set_ylabel("Latitude (° LU/LS)", fontsize=8.5)
    ax5.legend(loc="upper right", fontsize=7.5)
    ax5.grid(True, linestyle=":", alpha=0.45)
    buf_zoom = io.BytesIO()
    fig5.tight_layout()
    fig5.savefig(buf_zoom, format="png", dpi=220)
    plt.close(fig5)

    return {
        "peta_mpi": buf_peta_mpi,
        "peta_geo": buf_peta_geo,
        "cross_section": buf_cs,
        "statistik": buf_stat,
        "peta_zoom": buf_zoom
    }

# ==============================================================================
# GENERATOR DOKUMEN WORD LENGKAP (KOLASE FOTO 3-TAB + GARMIN, VAN ZUIDAM, PUSTAKA)
# ==============================================================================
def sisipkan_kolase_dua_foto(doc, kode_gambar, judul_caption, foto_kiri_key, foto_kanan_key, foto_map):
    if not foto_map:
        return
    k1 = str(foto_kiri_key).strip().lower() if foto_kiri_key else ""
    k2 = str(foto_kanan_key).strip().lower() if foto_kanan_key else ""
    has_kiri = k1 in foto_map
    has_kanan = k2 in foto_map
    if not has_kiri and not has_kanan:
        return

    table = doc.add_table(rows=1, cols=2)
    table.autofit = False
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none"/><w:left w:val="none"/>'
        '<w:bottom w:val="none"/><w:right w:val="none"/>'
        '<w:insideH w:val="none"/><w:insideV w:val="none"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)

    c_kiri, c_kanan = table.rows[0].cells
    c_kiri.width = Inches(3.1)
    c_kanan.width = Inches(3.1)

    if has_kiri:
        buf_kiri = foto_map[k1]["bytes"]
        buf_kiri.seek(0)
        p = c_kiri.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(buf_kiri, width=Inches(2.9))

    if has_kanan:
        buf_kanan = foto_map[k2]["bytes"]
        buf_kanan.seek(0)
        p = c_kanan.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(buf_kanan, width=Inches(2.9))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p_cap.add_run(f"{kode_gambar}. {judul_caption}")
    run.italic = True
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(70, 70, 70)

def buat_dokumen_word_lengkap(
    nama_proyek, area_km2, auto_scale, bounds, dem_arr, mpi_arr, lit_arr, iron_arr, clay_arr,
    silica_arr, struct_arr, history_arr, soil_arr, spi_arr,
    df_geologi_auto, df_float, df_outcrop, df_recon, df_trap, gambar_dict,
    paket_data_tabs=None, paket_foto_map=None
):
    elev_min = float(np.nanmin(dem_arr))
    elev_max = float(np.nanmax(dem_arr))
    elev_mean = float(np.nanmean(dem_arr))
    relief = elev_max - elev_min

    mpi_mean = float(np.nanmean(mpi_arr))
    mpi_p90 = float(np.nanpercentile(mpi_arr, 90))
    mpi_max = float(np.nanmax(mpi_arr))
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
        status_blok = "SANGAT PROSPEKTIF (TIER-1 — PRIORITAS DETAIL, TRENCHING & UJI BOR)"
    elif mpi_p90 >= 0.58 or persen_prioritas >= 5.0 or (not df_outcrop.empty and float(df_outcrop["skor_mpi"].max()) >= 0.60):
        status_blok = "PROSPEKTIF MENENGAH (TIER-2 — LAYAK VERIFIKASI SINGKAPAN & CHANNEL SAMPLING)"
    else:
        status_blok = "EKSPLORASI AWAL / REKONESANS (TIER-3 — PEMETAAN DETAIL & STREAM SEDIMENT)"

    formasi_esdm = []
    if df_geologi_auto is not None and not df_geologi_auto.empty:
        sub_esdm = df_geologi_auto[df_geologi_auto["Sumber Data"].str.contains("ESDM", na=False)]
        formasi_esdm = sub_esdm["Satuan / Formasi Batuan"].unique().tolist()
    teks_esdm = ", ".join(formasi_esdm) if formasi_esdm else "Peta Geologi Regional Lembar Tilamuta (Bachri dkk., 1993) & Multi-Satelit"

    skor_alterasi = {
        "Oksida Besi / Gossan Cap (Hematit–Limonit)": persen_gossan,
        "Alterasi Argilik (Lempung Hidrotermal)": persen_argilik,
        "Silisifikasi / Urat Kuarsa Termal": persen_silika
    }
    alterasi_utama = max(skor_alterasi, key=skor_alterasi.get)

    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.85)
        sec.bottom_margin = Inches(0.85)
        sec.left_margin = Inches(0.95)
        sec.right_margin = Inches(0.95)

    normal_st = doc.styles["Normal"]
    normal_st.font.name = "Calibri"
    normal_st.font.size = Pt(11)
    normal_st.paragraph_format.line_spacing = 1.2
    normal_st.paragraph_format.space_after = Pt(6)

    def tambah_tabel_rapi(headers, rows_data):
        tbl = doc.add_table(rows=1, cols=len(headers))
        tbl.style = "Table Grid"
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        hdr_cells = tbl.rows[0].cells
        for idx_h, text_h in enumerate(headers):
            hdr_cells[idx_h].text = text_h
            for run in hdr_cells[idx_h].paragraphs[0].runs:
                run.bold = True
                run.font.size = Pt(10)
        for row_vals in rows_data:
            row_cells = tbl.add_row().cells
            for idx_c, val_c in enumerate(row_vals):
                row_cells[idx_c].text = str(val_c)
                for run in row_cells[idx_c].paragraphs[0].runs:
                    run.font.size = Pt(9.5)
        doc.add_paragraph()

    def sisip_gambar(buf_img, lebar_inci, keterangan):
        buf_img.seek(0)
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.add_run().add_picture(buf_img, width=Inches(lebar_inci))
        p_cap = doc.add_paragraph(keterangan)
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.runs[0].italic = True
        p_cap.runs[0].font.size = Pt(9.5)
        p_cap.runs[0].font.color.rgb = RGBColor(70, 70, 70)

    # =========================================================================
    # HALAMAN SAMPUL (COVER PAGE)
    # =========================================================================
    doc.add_paragraph("\n\n")
    p_cov1 = doc.add_paragraph()
    p_cov1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rc1 = p_cov1.add_run("DOKUMEN KAJIAN TEKNIS TERPADU\n")
    rc1.bold = True
    rc1.font.size = Pt(13)
    rc1.font.color.rgb = RGBColor(100, 100, 100)

    p_cov2 = doc.add_paragraph()
    p_cov2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rc2 = p_cov2.add_run(
        "EVALUASI GEOLOGI, SEJARAH STRUKTUR TEKTONIK,\n"
        "PROSPEKSI MINERAL LOGAM (EMAS & ASOSIASINYA),\n"
        "SERTA KAJIAN KELAYAKAN PERTAMBANGAN & INVESTASI\n"
    )
    rc2.bold = True
    rc2.font.size = Pt(18)
    rc2.font.color.rgb = RGBColor(18, 43, 78)

    doc.add_paragraph("\n")
    p_cov3 = doc.add_paragraph()
    p_cov3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rc3 = p_cov3.add_run(f"LOKASI KAJIAN:\n{nama_proyek.upper()}\n")
    rc3.bold = True
    rc3.font.size = Pt(15)
    rc3.font.color.rgb = RGBColor(179, 89, 0)

    doc.add_paragraph("\n")
    tbl_cov = doc.add_table(rows=5, cols=2)
    tbl_cov.style = "Table Grid"
    tbl_cov.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_cov = [
        ("Cakupan Koordinat Geografis", f"{bounds.bottom:.5f}° – {bounds.top:.5f}° LU/LS | {bounds.left:.5f}° – {bounds.right:.5f}° BT"),
        ("Luas Wilayah Evaluasi", f"{area_km2:.2f} km² ({area_km2 * 100:.1f} Hektar)"),
        ("Resolusi Pemodelan Spasial", f"{auto_scale} meter (Multi-Sensor Satelit + DEM + Auto-Fill Vision AI & Garmin 76S)"),
        ("Status Klasifikasi Prospek", status_blok),
        ("Tanggal Penyusunan Laporan", datetime.now().strftime("%d %B %Y"))
    ]
    for idx_m, (k_m, v_m) in enumerate(meta_cov):
        c0, c1 = tbl_cov.rows[idx_m].cells
        c0.text = k_m
        c1.text = v_m
        c0.paragraphs[0].runs[0].bold = True

    doc.add_paragraph("\n\n")
    p_cov_foot = doc.add_paragraph()
    p_cov_foot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rcf = p_cov_foot.add_run(
        "Disusun sebagai Acuan Teknis Terpadu bagi:\n"
        "Tim Eksplorasi & Ahli Geologi • Insinyur Perencanaan Tambang • Investor & Pelaku Usaha • Pemangku Kepentingan Masyarakat"
    )
    rcf.italic = True
    rcf.font.size = Pt(10)
    doc.add_page_break()

    # =========================================================================
    # BAB I. RINGKASAN EKSEKUTIF & PANDUAN PEMAHAMAN MULTI-PEMANGKU KEPENTINGAN
    # =========================================================================
    doc.add_heading("BAB I. RINGKASAN EKSEKUTIF & PANDUAN PEMAHAMAN LAPORAN", level=1)

    doc.add_heading("1.1. Gambaran Umum & Tujuan Penyusunan Dokumen", level=2)
    doc.add_paragraph(
        f"Dokumen ini menyajikan hasil pemodelan geologi dan evaluasi potensi mineral logam secara menyeluruh pada {nama_proyek} "
        f"yang mencakup area seluas {area_km2:.2f} km² (setara dengan {area_km2 * 100:.1f} hektar). Laporan ini dirancang agar "
        f"dapat dibaca dan dimanfaatkan secara langsung oleh empat kelompok pemangku kepentingan utama dengan kebutuhan yang berbeda:"
    )
    tambah_tabel_rapi(
        ["Kelompok Pengguna", "Fokus Informasi Utama dalam Dokumen Ini", "Manfaat Pengambilan Keputusan"],
        [
            ("Ahli Geologi & Tim Eksplorasi", "Tatanan batuan, hierarki sesar Orde-1 & Orde-2, zonasi alterasi hidrotermal, analisis makro/lup 10x, singkapan tebing, dan koordinat presisi.", "Menentukan lintasan pemetaan lapangan, lokasi parit uji (trenching), dan titik pemboran eksplorasi."),
            ("Insinyur Pertambangan & Metalurgi", "Ketebalan lapisan tanah penutup (saprolit), verifikasi profil tanah lapangan, kedalaman batuan induk (bedrock), serta karakteristik bijih.", "Merancang metode penambangan (terbuka/bawah tanah), rasio kupasan tanah, dan alur pengolahan bijih."),
            ("Pengusaha & Calon Investor", "Tingkat kelayakan blok (Tier-1/2/3), luas zona prospektif, tahapan investasi bertahap, serta mitigasi risiko geologi dan perizinan.", "Mengalokasikan anggaran modal secara bertahap dan terukur sesuai tingkat keyakinan data geologi."),
            ("Masyarakat Awam & Pemerintah Daerah", "Penjelasan sederhana mengenai kondisi batuan dan tanah di wilayah setempat, potensi sumber daya alam, serta pengelolaan lingkungan.", "Memberikan transparansi ilmiah mengenai potensi wilayah dan standar perlindungan air serta lahan.")
        ]
    )

    doc.add_heading("1.2. Ringkasan Temuan Utama & Status Kelayakan Blok", level=2)
    doc.add_paragraph(
        f"Berdasarkan integrasi data penginderaan jauh resolusi tinggi ({auto_scale} meter) dan verifikasi data lapangan, "
        f"{nama_proyek} diklasifikasikan pada status: {status_blok}. Secara spasial, nilai rata-rata Mineral Prospectivity Index (MPI) "
        f"mencapai {mpi_mean:.3f} dengan nilai persentil ke-90 (P90) sebesar {mpi_p90:.3f} dan nilai puncak tertinggi {mpi_max:.3f}. "
        f"Zona dengan tingkat prospek tinggi (MPI > 0.65) mencakup luas {luas_prioritas_tinggi:.2f} km² ({luas_prioritas_tinggi * 100:.1f} ha), "
        f"sedangkan zona prospek menengah (MPI 0.50–0.65) mencakup {luas_prioritas_sedang:.2f} km² ({luas_prioritas_sedang * 100:.1f} ha)."
    )

    doc.add_heading("1.3. Kamus Istilah Teknis untuk Masyarakat Awam & Pengusaha", level=2)
    doc.add_paragraph(
        "Agar tidak terjadi kesalahpahaman dalam membaca istilah kebumian di dalam laporan ini, berikut adalah penjelasan singkat "
        "istilah geologi dan pertambangan dalam bahasa sehari-hari:"
    )
    tambah_tabel_rapi(
        ["Istilah Teknis", "Arti Sederhana (Bahasa Awam)", "Relevansi terhadap Potensi Tambang"],
        [
            ("Float (Batu Apung/Rombakan)", "Potongan batu yang lepas dari bukit/gunung lalu terbawa air hujan atau sungai ke bagian bawah lembah.", "Menjadi petunjuk alami adanya urat emas di bagian hulu bukit. Semakin tajam sudut batunya, semakin dekat jaraknya dari sumber."),
            ("Singkapan (Outcrop)", "Batuan asli yang muncul atau menyembul langsung di permukaan tanah dan belum berpindah tempat.", "Titik utama tempat ahli geologi mengambil sampel batu asli untuk diuji kadar emasnya di laboratorium."),
            ("Gossan (Tudung Besi)", "Batuan berkarat berwarna merah kecokelatan atau kuning akibat mineral logam (pirit/sulfida) terkena air dan udara.", "Sering kali merupakan bagian atas dari urat emas yang teroksidasi di permukaan."),
            ("Urat Kuarsa (Quartz Vein)", "Lapisan batuan berwarna putih susu atau bening yang mengisi celah retakan bumi akibat air panas dari dalam bumi.", "Wadah utama tempat butiran emas dan perak mengendap bersama mineral sulfida."),
            ("Saprolit & Bedrock", "Saprolit adalah tanah/batuan lapuk di bagian atas; Bedrock adalah batuan keras segar di bagian bawah.", "Menentukan seberapa dalam alat berat atau parit uji harus digali sebelum mencapai batuan keras pembawa bijih."),
            ("Sesar / Patahan (Fault)", "Retakan besar pada kerak bumi akibat pergerakan lempeng tektonik di masa lampau.", "Berfungsi seperti 'pipa alami' tempat naiknya cairan panas pembawa emas dari dalam bumi.")
        ]
    )

    doc.add_heading("1.4. Metodologi Multi-Sensor & Bobot Parameter Pemodelan", level=2)
    doc.add_paragraph(
        "Pemodelan dilakukan menggunakan sembilan lapis parameter geofisika-spektral satelit dan morfometri permukaan yang dinormalisasi "
        "pada rentang persentil 2% hingga 98% untuk menghilangkan gangguan tutupan awan maupun bayangan lereng:"
    )
    tambah_tabel_rapi(
        ["Lapisan Parameter", "Sumber Sensor Satelit", "Bobot", "Fungsi Deteksi Geologi"],
        [
            ("Indeks Oksida Besi (Gossan)", "Sentinel-2 (Band 4 / Band 2)", "16%", "Mendeteksi tudung karat besi (hematit/goetit) hasil pelapukan sulfida."),
            ("Indeks Alterasi Argilik", "Sentinel-2 (Band 11 / Band 12)", "16%", "Mendeteksi zona lempung ubahan hidrotermal di sekitar tubuh urat."),
            ("Hierarki Struktur & Sesar", "Sentinel-1 SAR Radar VV (Orde 1 & 2)", "15%", "Memetakan jalur sesar utama dan rekahan tempat pengendapan urat."),
            ("Kronologi Dislokasi Batuan", "Copernicus DEM + SoilGrids", "12%", "Membedakan batuan tua terangkat dengan endapan penutup muda."),
            ("Indeks Silika & Kuarsa Termal", "Landsat 8/9 SWIR + Thermal TIRS", "11%", "Mengidentifikasi zona silisifikasi dan urat kuarsa berdensitas tinggi."),
            ("Deformasi Morfotektonik", "Sentinel-1 SAR Multi-Tahun + TPI", "8%", "Menganalisis tonjolan punggungan struktural dan dinamika permukaan."),
            ("Struktur Tanah & Saprolit", "SoilGrids ISRIC + SAR VH-VV", "8%", "Mengestimasi ketebalan lapisan tanah lapuk di atas batuan segar."),
            ("Zona Kontak Litologi", "Rasio Spektral Mafik vs Silisik", "7%", "Mendeteksi batas sentuhan batuan intrusi dengan batuan samping vulkanik."),
            ("Proksimitas Proyeksi Hulu", "Analisis Vektor & Kebulatan Float", "7%", "Menghubungkan temuan batuan di sungai dengan lereng sumbernya.")
        ]
    )
    doc.add_page_break()

    # =========================================================================
    # BAB II. FISIOGRAFI, MORFOMETRI, HIDROLOGI & PENAMPANG MELINTANG
    # =========================================================================
    doc.add_heading("BAB II. FISIOGRAFI, MORFOMETRI, HIDROLOGI & PENAMPANG MELINTANG", level=1)

    doc.add_heading("2.1. Kondisi Topografi, Ketinggian & Klasifikasi Morfologi (van Zuidam)", level=2)
    doc.add_paragraph(
        f"Berdasarkan analisis Digital Elevation Model (Copernicus GLO-30 yang diresample presisi ke {auto_scale} m), "
        f"{nama_proyek} memiliki rentang ketinggian mulai dari {elev_min:.1f} mdpl pada dasar lembah sungai hingga mencapai "
        f"{elev_max:.1f} mdpl pada puncak punggungan tertinggi, dengan ketinggian rata-rata {elev_mean:.1f} mdpl. "
        f"Perbedaan ketinggian vertikal (relief lokal) sebesar {relief:.1f} meter mencerminkan morfologi perbukitan struktural "
        f"yang telah mengalami proses pengangkatan tektonik dan pengikisan (erosi) sungai secara intensif."
    )
    rows_vz = hitung_klasifikasi_van_zuidam(dem_arr, area_km2)
    if rows_vz:
        tambah_tabel_rapi(
            ["Kelas Morfologi (van Zuidam, 1985)", "Satuan Geomorfologi (Brahmantyo)", "Luas Wilayah", "Proporsi (%)"],
            rows_vz
        )

    doc.add_heading("2.2. Pola Aliran Sungai (Priority-Flood) & Dinamika Transportasi Material", level=2)
    doc.add_paragraph(
        "Ekstraksi jaringan hidrologi menggunakan algoritma Priority-Flood yang digabungkan dengan indeks kebasahan spektral (MNDWI) "
        "memperlihatkan bahwa sistem sungai utama dan anak-anak sungai di wilayah kajian mengalir mengikuti pola kontrol struktur "
        "(rektangular hingga dendritik). Belokan-belokan tajam pada alur anak sungai sering kali berimpit dengan jalur patahan batuan "
        "yang lebih mudah tererosi oleh air."
    )

    doc.add_heading("2.3. Ketebalan Tanah Penutup (Saprolit), Profil Penampang & Verifikasi Tanah Lapangan", level=2)
    doc.add_paragraph(
        f"Pemodelan lapisan bawah permukaan dangkal menunjukkan bahwa ketebalan zona tanah penutup dan batuan lapuk (saprolit) "
        f"di {nama_proyek} berkisar antara 4,0 meter pada punggungan tererosi hingga 16,0 meter pada lembah landai, dengan ketebalan "
        f"rata-rata {rata_saprolit_m:.1f} meter. Zona transisi menuju batuan keras segar (bedrock) berada di bawah batas saprolit tersebut."
    )
    sisip_gambar(
        gambar_dict["cross_section"], 6.4,
        "Gambar 2.1. Penampang Melintang (Cross-Section) Topografi Permukaan, Batas Lapisan Saprolit (SoilGrids), dan Zona Target Bedrock."
    )

    if paket_data_tabs and "3_Profil_Tanah" in paket_data_tabs and not paket_data_tabs["3_Profil_Tanah"].empty:
        doc.add_heading("2.4. Kalibrasi Profil Singkapan Tanah Lapangan (Tab 3 & Auto-Fill Vision AI)", level=2)
        for idx_tnh, (_, r_tnh) in enumerate(paket_data_tabs["3_Profil_Tanah"].iterrows(), start=1):
            p_tnh = doc.add_paragraph()
            p_tnh.add_run(
                f"Titik Pengamatan Tanah {r_tnh.get('id', f'TNH-{idx_tnh}')} "
                f"(Kedalaman: {r_tnh.get('kedalaman_cm', '-')} cm | Warna Munsell: {r_tnh.get('warna_tanah', '-')} | Tekstur: {r_tnh.get('tekstur', '-')}): "
            ).bold = True
            p_tnh.add_run(str(r_tnh.get("interpretasi_ai", "")))
            sisipkan_kolase_dua_foto(
                doc,
                f"Gambar 2.{idx_tnh + 1}",
                f"Profil vertikal lapisan tanah/saprolit pada titik {r_tnh.get('id', f'TNH-{idx_tnh}')}.",
                r_tnh.get("foto_profil_tanah"),
                None,
                paket_foto_map
            )
    doc.add_page_break()

    # =========================================================================
    # BAB III. GEOLOGI REGIONAL, LITOLOGI OTOMATIS & SEJARAH STRUKTUR TEKTONIK
    # =========================================================================
    doc.add_heading("BAB III. GEOLOGI REGIONAL, LITOLOGI OTOMATIS & SEJARAH STRUKTUR TEKTONIK", level=1)

    doc.add_heading("3.1. Tatanan Geologi Regional & Klasifikasi Satuan Batuan", level=2)
    doc.add_paragraph(
        f"Berdasarkan sinkronisasi data geologi regional ({teks_esdm}) yang dipadukan dengan analisis rasio spektral batuan multi-satelit, "
        f"tatanan litologi pada {nama_proyek} tersusun atas empat kelompok satuan batuan utama yang berperan berbeda dalam sistem "
        f"pembentukan endapan mineral. {GEOLOGI_REGIONAL_GORONTALO['fisiografi']}"
    )

    tambah_tabel_rapi(
        ["Simbol", "Formasi Regional (Lembar Tilamuta)", "Umur Geologi", "Ciri Litologi Regional", "Peran dalam Sistem Mineralisasi"],
        [[f["kode"], f["nama"], f["umur"], f["litologi"], f["peran"]] for f in GEOLOGI_REGIONAL_GORONTALO["formasi_tilamuta"]]
    )

    if df_geologi_auto is not None and not df_geologi_auto.empty:
        rows_geo = [
            [
                str(rg.get("Sumber Data", "")),
                str(rg.get("Satuan / Formasi Batuan", "")),
                str(rg.get("Umur / Simbol", "-")),
                str(rg.get("Proporsi Area", "")),
                str(rg.get("Peran Geologi & Mineralisasi", ""))
            ]
            for _, rg in df_geologi_auto.iterrows()
        ]
        tambah_tabel_rapi(
            ["Sumber Data Lokal", "Satuan / Formasi Batuan Terpetakan", "Umur Geologi", "Proporsi Area Blok", "Peran dalam Sistem Mineralisasi"],
            rows_geo
        )

    doc.add_paragraph(
        f"Secara khusus, keberadaan batuan intrusif mafik–intermediet (diorit/granodiorit) seluas {persen_mafik:.1f}% yang menerobos "
        f"batuan vulkanik silisik/piroklastik (dasit/tuf) seluas {persen_silisik:.1f}% merupakan tatanan geologi yang sangat ideal bagi "
        f"terbentuknya sistem mineralisasi hidrotermal (baik tipe epitermal maupun porfiri/skarn). Magma intrusif bertindak sebagai "
        f"'mesin pemanas' (heat engine) yang menggerakkan sirkulasi fluida panas kaya logam melalui rekahan-rekahan batuan di sekitarnya."
    )

    doc.add_heading("3.2. Sejarah Evolusi Tektonik & Kontrol Struktur Patahan", level=2)
    doc.add_paragraph(
        f"Analisis radar Sentinel-1 SAR menunjukkan bahwa sekitar {persen_sesar_kuat:.1f}% dari total luas blok dipengaruhi oleh "
        f"zona kelurusan struktur yang kuat. Rekonstruksi sejarah geologi pada wilayah ini terbagi ke dalam empat tahapan kronologis:"
    )
    tambah_tabel_rapi(
        ["Tahap Evolusi Geologi", "Proses Tektonik & Magmatik", "Manifestasi di Lapangan & Implikasi Eksplorasi"],
        [
            ("Tahap 1: Pra-Mineralisasi", "Pembentukan batuan dasar vulkanik-sedimen tua yang mengalami kompresi tektonik dan pengangkatan.", f"Sekitar {persen_batuan_tua:.1f}% area merupakan jendela batuan dasar tua yang telah terdislokasi dan tersingkap akibat erosi."),
            ("Tahap 2: Sin-Mineralisasi (Orde-1)", "Penerobosan tubuh intrusi diorit/granodiorit memicu sesar utama (feeder fault) berarah regional.", "Menjadi jalur migrasi utama fluida hidrotermal bertemperatur tinggi dari kedalaman menuju zona dangkal."),
            ("Tahap 3: Bukaan Urat (Orde-2)", "Reaktivasi sesar membentuk zona tarikan lokal (dilational jog) dan rekahan ekstensi sekunder.", "Ruang terbuka tempat pengendapan urat kuarsa, pirit, kalkopirit, serta konsentrasi emas-perak ekonomis."),
            ("Tahap 4: Pasca-Mineralisasi", "Pelapukan kimiawi intensif (oksidasi sulfida menjadi gossan) dan erosi sungai pada zaman Kuarter.", "Menghasilkan tudung oksida besi di bukit serta endapan aluvial dan sebaran float di lembah sungai.")
        ]
    )

    sisip_gambar(
        gambar_dict["peta_geo"], 6.3,
        "Gambar 3.1. Peta Sebaran Satuan Batuan Otomatis (Intrusif, Vulkanik, Zona Alterasi, Aluvial) dan Kontur Intensitas Kelurusan Struktur."
    )

    if paket_data_tabs and "2_Singkapan_Tebing" in paket_data_tabs and not paket_data_tabs["2_Singkapan_Tebing"].empty:
        doc.add_heading("3.3. Verifikasi Struktur Singkapan Tebing & Pembacaan Garmin 76S (Tab 2 & Auto-Fill AI)", level=2)
        for idx_tbg, (_, r_tbg) in enumerate(paket_data_tabs["2_Singkapan_Tebing"].iterrows(), start=1):
            p_tbg = doc.add_paragraph()
            p_tbg.add_run(
                f"Singkapan Tebing {r_tbg.get('id', f'TBG-{idx_tbg}')} "
                f"(Koordinat: {r_tbg.get('lat', '-')}, {r_tbg.get('lon', '-')} | Litologi: {r_tbg.get('litologi', '-')} | "
                f"Strike/Dip: {r_tbg.get('strike_dip', '-')} | Alterasi: {r_tbg.get('tipe_alterasi', '-')}): "
            ).bold = True
            p_tbg.add_run(str(r_tbg.get("interpretasi_ai", "")))
            sisipkan_kolase_dua_foto(
                doc,
                f"Gambar 3.{idx_tbg + 1}",
                f"Kenampakan singkapan tebing {r_tbg.get('id', f'TBG-{idx_tbg}')} (kiri) dan detail struktur/urat alterasi (kanan).",
                r_tbg.get("foto_tebing"),
                r_tbg.get("foto_detail_urat"),
                paket_foto_map
            )
    doc.add_page_break()

    # =========================================================================
    # BAB IV. ZONASI ALTERASI HIDROTERMAL & ANOMALI GEOKIMIA MULTI-SENSOR
    # =========================================================================
    doc.add_heading("BAB IV. ZONASI ALTERASI HIDROTERMAL & ANOMALI GEOKIMIA MULTI-SENSOR", level=1)

    doc.add_heading("4.1. Karakteristik Mineral Ubahan (Alterasi Hidrotermal)", level=2)
    doc.add_paragraph(
        "Ketika larutan hidrotermal panas naik melalui rekahan batuan, larutan tersebut bereaksi secara kimiawi dengan dinding batuan "
        "yang dilewatinya dan mengubah mineral asli batuan menjadi kumpulan mineral baru yang disebut zona alterasi. Pemetaan spektral "
        f"memperlihatkan bahwa zona alterasi yang paling dominan berkembang di {nama_proyek} adalah {alterasi_utama}."
    )
    tambah_tabel_rapi(
        ["Zona Alterasi Terdeteksi", "Luas Sebaran (%)", "Himpunan Mineral Penciri", "Arti Geologi terhadap Keberadaan Emas"],
        [
            ("Zona Oksida Besi / Gossan Cap", f"{persen_gossan:.1f} % area", "Hematit, Goetit, Limonit, Jarosit", "Menandakan adanya tubuh mineral sulfida (pirit/kalkopirit) di bagian bawah yang telah teroksidasi air permukaan."),
            ("Zona Alterasi Argilik", f"{persen_argilik:.1f} % area", "Kaolinit, Ilit, Smektit, Montmorilonit", "Selubung ubahan suhu menengah–rendah yang mengapit urat kuarsa utama pada sistem epitermal."),
            ("Zona Silisifikasi & Urat Kuarsa", f"{persen_silika:.1f} % area", "Kuarsa Kristalin, Kalsedon, Silika Vuggy", "Inti jalur fluida hidrotermal; sangat resisten terhadap erosi dan berasosiasi langsung dengan pengendapan emas.")
        ]
    )

    doc.add_heading("4.2. Evaluasi Kuantitatif Indeks Prospeksi Terpadu (MPI)", level=2)
    doc.add_paragraph(
        f"Hasil penggabungan seluruh parameter spektral, struktur, dan morfometri ke dalam indeks MPI menghasilkan distribusi nilai "
        f"rata-rata {mpi_mean:.3f} dengan nilai maksimum {mpi_max:.3f}. Sebaran piksel dengan skor di atas ambang batas 0,60 "
        f"terkonsentrasi secara spasial pada perpotongan antara zona silisifikasi/gossan dengan kelurusan struktur sesar Orde-1 dan Orde-2, "
        f"bukan tersebar secara acak. Pola pengelompokan (clustering) anomali ini merupakan indikator kuat bahwa anomali berasal dari "
        f"sistem hidrotermal terfokus."
    )

    sisip_gambar(
        gambar_dict["statistik"], 6.4,
        "Gambar 4.1. Histogram Distribusi Skor Mineral Prospectivity Index (MPI) dan Grafik Perbandingan Persentase Area Indikator Eksplorasi."
    )
    doc.add_page_break()

    # =========================================================================
    # BAB V. EVALUASI SAMPEL FLOAT, PELACAKAN HULU & PROFIL TIAP TITIK TARGET
    # =========================================================================
    doc.add_heading("BAB V. EVALUASI SAMPEL FLOAT, PELACAKAN HULU & PROFIL TIAP TITIK TARGET", level=1)

    sisip_gambar(
        gambar_dict["peta_mpi"], 6.4,
        "Gambar 5.1. Peta Prospeksi Mineral Terpadu (MPI), Jaringan Aliran Sungai, Akses Jalan, Jalur Pelacakan Hulu, dan Koordinat Titik Target."
    )

    if df_float is not None and not df_float.empty and df_outcrop is not None and not df_outcrop.empty:
        jml_float = len(df_float)
        jml_outcrop = len(df_outcrop)
        jml_klaster = df_float["klaster"].nunique()
        dist_keb = df_float["kebulatan"].value_counts().to_dict()
        teks_keb = ", ".join([f"{k}: {v} sampel" for k, v in dist_keb.items()])
        jarak_rata = float(df_outcrop["jarak_hulu_m"].mean())
        naik_rata = float(df_outcrop["naik_elevasi_m"].mean())

        doc.add_heading("5.1. Analisis Kinematika Transportasi Float & Tingkat Kebulatan Batu", level=2)
        doc.add_paragraph(
            f"Pada {nama_proyek}, tercatat sebanyak {jml_float} sampel float batuan yang terdistribusi pada {jml_klaster} klaster "
            f"survei dengan variasi bentuk butir/fragmen: {teks_keb}. Dalam kaidah eksplorasi geologi lapangan, tingkat kebulatan "
            f"(angularity) fragmen batuan merupakan indikator jarak transportasi yang sangat akurat:"
        )
        tambah_tabel_rapi(
            ["Kelas Kebulatan Batuan", "Radius Pencarian Hulu", "Interpretasi Jarak & Mekanisme Transportasi"],
            [
                ("Angular (Menyudut Tajam)", "≤ 120 meter", "Fragmen baru terlepas dari urat/singkapan di lereng tepat di atasnya (talus/colluvial); belum tergerus arus sungai."),
                ("Sub-Angular (Agak Menyudut)", "≤ 220 meter", "Mengalami transportasi lereng jarak pendek atau hanyut pada anak sungai orde pertama."),
                ("Sub-Rounded (Agak Membulat)", "≤ 350 meter", "Sudah mengalami pengikisan arus sungai menengah dari bagian hulu lembah."),
                ("Rounded (Membulat)", "≤ 500 meter", "Telah terbawa arus sungai utama cukup jauh dari sumber singkapan primernya.")
            ]
        )

        doc.add_paragraph(
            f"Berdasarkan penelusuran gradien topografi dan anomali multi-sensor ke arah hulu dari masing-masing titik float, "
            f"sistem memetakan {jml_outcrop} titik target singkapan primer unik dengan jarak rata-rata {jarak_rata:.0f} meter ke arah hulu "
            f"dan kenaikan elevasi rata-rata sebesar {naik_rata:+.1f} meter."
        )

        sisip_gambar(
            gambar_dict["peta_zoom"], 6.3,
            "Gambar 5.2. Peta Zoom Detail Lintasan Pelacakan Hulu (Float ke Singkapan Primer) beserta Elevasi Target."
        )

        doc.add_heading("5.2. Tabel Rekapitulasi Koordinat Target Singkapan Primer", level=2)
        rows_oc_tbl = []
        for _, ro in df_outcrop.sort_values("skor_mpi", ascending=False).iterrows():
            rows_oc_tbl.append([
                str(ro["kode_target"]),
                f"{ro['klaster']}\n(Dari: {ro['sumber_float']})",
                f"{ro['lat_target']:.6f},\n{ro['lon_target']:.6f}",
                f"{ro['elev_target']:.1f} mdpl\n(Jarak {ro['jarak_hulu_m']:.0f}m, ΔZ {ro['naik_elevasi_m']:+.1f}m)",
                f"{ro['skor_mpi']:.3f}",
                f"{ro['tipe_endapan']}\n{ro['mineral_target']}"
            ])
        tambah_tabel_rapi(
            ["Kode Target", "Klaster & Sampel Asal", "Koordinat GPS", "Elevasi & Posisi Hulu", "Skor MPI", "Model Endapan & Target Mineral"],
            rows_oc_tbl
        )

        doc.add_heading("5.3. Evaluasi Teknis Detail per Titik Target Singkapan", level=2)
        for idx_t, (_, ro) in enumerate(df_outcrop.sort_values("skor_mpi", ascending=False).iterrows(), start=1):
            p_sub = doc.add_paragraph()
            r_sub = p_sub.add_run(f"{idx_t}. Profil Target {ro['kode_target']} — {ro['klaster']} (Skor MPI: {ro['skor_mpi']:.3f})")
            r_sub.bold = True
            r_sub.font.size = Pt(11.5)
            r_sub.font.color.rgb = RGBColor(18, 43, 78)

            doc.add_paragraph(
                f"• Koordinat & Posisi Morfologi: Terletak pada koordinat {ro['lat_target']:.6f}° LU/LS, {ro['lon_target']:.6f}° BT "
                f"pada ketinggian {ro['elev_target']:.1f} mdpl. Titik ini berada sejauh {ro['jarak_hulu_m']:.0f} meter ke arah hulu "
                f"dengan selisih kenaikan elevasi {ro['naik_elevasi_m']:+.1f} meter dari titik temuan sampel {ro['sumber_float']} "
                f"({ro['kebulatan_float']}).\n"
                f"• Tatanan Geologi & Kontrol Struktur: Berada pada satuan batuan {ro['litologi_target']} dengan kondisi "
                f"{ro['kronologi_lahan']} dan indeks kontrol struktur sebesar {ro['kontrol_struktur']:.3f}.\n"
                f"• Model Mineralisasi & Rekomendasi Tindakan: Mengindikasikan tipe endapan {ro['tipe_endapan']} dengan target utama "
                f"{ro['mineral_target']}. Disarankan melakukan pembersihan singkapan (stripping) dan pengambilan sampel channel "
                f"tegak lurus jurus rekahan pada koordinat ini."
            )

        doc.add_heading("5.4. Tabel Inventaris Data Sampel Float Lapangan", level=2)
        rows_fl_tbl = [
            [
                str(rf["id"]),
                str(rf["klaster"]),
                f"{rf['lat']:.6f}, {rf['lon']:.6f}",
                f"{rf.get('elev_dem', 0):.1f} mdpl",
                str(rf["litologi"]),
                str(rf["kebulatan"])
            ]
            for _, rf in df_float.iterrows()
        ]
        tambah_tabel_rapi(
            ["ID Sampel", "Klaster", "Koordinat GPS", "Elevasi DEM", "Deskripsi Litologi", "Kebulatan"],
            rows_fl_tbl
        )

        if "interpretasi_ai" in df_float.columns or ("foto_makro" in df_float.columns):
            doc.add_heading("5.5. Dokumentasi Makroskopik Sampel Float & Pengamatan Lup 10x (Auto-Fill AI)", level=2)
            for idx_fl, (_, rf) in enumerate(df_float.iterrows(), start=1):
                teks_ai_fl = str(rf.get("interpretasi_ai", "")).strip()
                fn_m = rf.get("foto_makro")
                fn_l = rf.get("foto_lup")
                if teks_ai_fl or fn_m or fn_l:
                    p_fl_ai = doc.add_paragraph()
                    p_fl_ai.add_run(f"Sampel {rf['id']} ({rf['litologi']} — {rf['kebulatan']}): ").bold = True
                    p_fl_ai.add_run(teks_ai_fl)
                    sisipkan_kolase_dua_foto(
                        doc,
                        f"Gambar 5.{idx_fl + 2}",
                        f"Contoh sampel batuan float {rf['id']} (kiri) dan kenampakan mineral pada perbesaran lup 10x (kanan).",
                        fn_m,
                        fn_l,
                        paket_foto_map
                    )
    else:
        doc.add_heading("5.1. Pemindaian Target Awal Tanpa Data Float (Mode Rekonesans Satelit)", level=2)
        doc.add_paragraph(
            "Karena data titik float lapangan belum diunggah pada sesi pemodelan ini, sistem menetapkan dua kategori titik panduan "
            "eksplorasi awal: (1) 6 Titik Target Singkapan & Simpul Struktur (RECON) pada punggungan/lereng dengan anomali tertinggi, "
            "dan (2) 4 Titik Jebakan Sedimen Sungai (TRAP) untuk kegiatan pendulangan (panning) dan pencarian float pertama."
        )
        df_gabung_tgt = pd.concat([df_recon, df_trap], ignore_index=True)
        rows_rc_tbl = [
            [
                str(rtg["kode_target"]),
                str(rtg["jenis_titik"]),
                f"{rtg['lat']:.6f}, {rtg['lon']:.6f}",
                f"{rtg['elevasi_mdpl']:.1f} mdpl",
                f"{rtg['skor_mpi']:.3f}",
                f"{rtg['tipe_endapan']} — {rtg['potensi_mineral']}"
            ]
            for _, rtg in df_gabung_tgt.iterrows()
        ]
        tambah_tabel_rapi(
            ["Kode Target", "Kategori Titik", "Koordinat GPS", "Elevasi", "Skor MPI", "Potensi Mineral & Rekomendasi"],
            rows_rc_tbl
        )

    doc.add_page_break()

    # =========================================================================
    # BAB VI. KAJIAN TEKNIS PERTAMBANGAN, GEOTEKNIK & PENGOLAHAN BIJIH
    # =========================================================================
    doc.add_heading("BAB VI. KAJIAN TEKNIS PERTAMBANGAN, GEOTEKNIK & PENGOLAHAN BIJIH", level=1)

    doc.add_heading("6.1. Evaluasi Metode Penambangan Berdasarkan Geometri Endapan", level=2)
    doc.add_paragraph(
        f"Pemilihan metode penambangan di {nama_proyek} sangat ditentukan oleh kedalaman lapisan tanah lapuk/saprolit "
        f"(rata-rata {rata_saprolit_m:.1f} m) serta kemiringan (dip) dan ketebalan urat kuarsa/zona mineralisasi yang nantinya "
        f"terukur dari hasil parit uji dan pemboran inti:"
    )
    tambah_tabel_rapi(
        ["Skenario Geometri Endapan", "Metode Penambangan Direkomendasikan", "Pertimbangan Teknis & Geoteknik"],
        [
            ("Zona Oksida / Stockwork Dangkal (Kedalaman 0–35 m)", "Tambang Terbuka (Open Pit / Selective Quarry)", "Memerlukan pengupasan lapisan saprolit dan tanah pucuk (topsoil) secara terpisah untuk reklamasi; kemiringan jenjang (bench slope) disesuaikan dengan kestabilan batuan lapuk."),
            ("Urat Kuarsa Curam & Menerus ke Dalam (>35 m)", "Tambang Bawah Tanah (Underground Drift / Adit)", "Mengurangi volume pengupasan batuan penutup (waste rock) di lereng curam dan menjaga tutupan hutan/vegetasi permukaan tetap utuh."),
            ("Endapan Aluvial di Kelokan Lembah Sungai", "Penambangan Aluvial Terkendali (Sluice & Jig)", "Dilakukan pada teras sungai di luar badan aliran aktif utama dengan kolam pengendap lumpur (settling pond) bertingkat.")
        ]
    )

    doc.add_heading("6.2. Karakteristik Metalurgi & Rekomendasi Jalur Pengolahan Bijih", level=2)
    doc.add_paragraph(
        "Berdasarkan dominasi tipe alterasi dan mineralisasi yang teridentifikasi, bijih pada wilayah ini terbagi menjadi dua zona "
        "metalurgi yang memerlukan perlakuan pengolahan berbeda:"
    )
    doc.add_paragraph(
        "1. Zona Oksida Permukaan (Gossan / Kuarsa Teroksidasi): Emas umumnya berada dalam kondisi butiran bebas (free-milling gold) "
        "yang terlepas dari matriks oksida besi. Bijih zona ini sangat cocok diolah menggunakan metode fisik ramah lingkungan tanpa "
        "merkuri, yaitu melalui tahap peremukan (crushing), penggerusan (ball mill / trommel), konsentrasi gravitasi (shaking table, "
        "knelson concentrator, atau sluice box berkarpet khusus), serta pelindian sianidasi terkendali dalam tangki tertutup (CIL/CIP) "
        "jika skala produksi sudah memenuhi kelayakan industri.\n"
        "2. Zona Sulfida Segar di Kedalaman (Fresh Bedrock): Emas sering kali terperangkap di dalam kisi kristal mineral sulfida "
        "(pirit, kalkopirit, arsenopirit). Pengolahan bijih sulfida memerlukan tahap flotasi untuk menghasilkan konsentrat sulfida "
        "berkadar tinggi atau proses oksidasi awal sebelum ekstraksi logam."
    )
    doc.add_page_break()

    # =========================================================================
    # BAB VII. ANALISIS KELAYAKAN INVESTASI, SOSIAL & PENGELOLAAN LINGKUNGAN
    # =========================================================================
    doc.add_heading("BAB VII. ANALISIS KELAYAKAN INVESTASI, SOSIAL & PENGELOLAAN LINGKUNGAN", level=1)

    doc.add_heading("7.1. Strategi Tahapan Investasi Berbasis Pengurangan Risiko (De-Risking)", level=2)
    doc.add_paragraph(
        "Bagi pelaku usaha dan investor pertambangan, risiko terbesar terletak pada pengeluaran modal besar sebelum kepastian "
        "cadangan terukur. Oleh karena itu, pengembangan proyek disarankan mengikuti empat gerbang keputusan (stage-gate investment):"
    )
    tambah_tabel_rapi(
        ["Tahap Investasi", "Fokus Kegiatan Utama", "Target Luaran & Syarat Lanjut ke Tahap Berikutnya"],
        [
            ("Tahap 1: Verifikasi Permukaan & Geokimia", "Navigasi ke titik target prioritas, pemetaan singkapan detail, channel sampling, dan uji lab Fire Assay.", "Ditemukan urat/zona mineralisasi insitu dengan kadar emas ekonomis (cut-off grade terpenuhi)."),
            ("Tahap 2: Eksplorasi Sub-Permukaan Awal", "Pembukaan parit uji (trenching), sumur uji (test pit), dan survei geofisika tahanan jenis/polaritas terimbas (IP).", "Terpetakannya panjang jurus (strike length) dan ketebalan sebenarnya (true thickness) badan bijih."),
            ("Tahap 3: Pemboran Inti (Core Drilling)", "Pemboran miring memotong zona urat pada beberapa kedalaman untuk menghitung estimasi sumber daya (JORC/KCMI).", "Terhitungnya tonase dan kadar rata-rata sumber daya tertunjuk (Indicated Resource)."),
            ("Tahap 4: Studi Kelayakan (FS) & Konstruksi", "Penyusunan dokumen AMDAL/UKL-UPL, RKAB, desain tambang, dan pembangunan pabrik pengolahan.", "Izin operasi produksi lengkap dan kelayakan finansial (NPV positif & IRR kompetitif).")
        ]
    )

    doc.add_heading("7.2. Pengelolaan Lingkungan Hidup & Kemitraan Masyarakat", level=2)
    doc.add_paragraph(
        "Keberlanjutan operasional pertambangan sangat bergantung pada tata kelola lingkungan dan hubungan harmonis dengan masyarakat "
        "sekitar wilayah izin usaha:"
    )
    doc.add_paragraph(
        "• Pencegahan Air Asam Tambang (Acid Mine Drainage): Karena wilayah kajian memiliki zona gossan dan mineral sulfida, "
        "batuan sisa yang mengandung pirit wajib dikelola dengan sistem enkapsulasi dan kolam penetralan pH agar air limpasan yang "
        "keluar ke sungai tetap memenuhi baku mutu lingkungan.\n"
        "• Larangan Penggunaan Merkuri (Air Raksa): Seluruh proses pengolahan wajib menerapkan teknologi bebas merkuri guna melindungi "
        "kesehatan masyarakat, ekosistem sungai, dan lahan pertanian di bagian hilir.\n"
        "• Pemberdayaan Masyarakat Lokal: Prioritas penyerapan tenaga kerja lokal, penyediaan logistik dari masyarakat sekitar, "
        "serta transparansi batas wilayah kerja dan reklamasi lahan pascatambang."
    )
    doc.add_page_break()

    # =========================================================================
    # BAB VIII. KESIMPULAN AKHIR, MATRIKS RISIKO & RENCANA KERJA LAPANGAN
    # =========================================================================
    doc.add_heading("BAB VIII. KESIMPULAN AKHIR, MATRIKS RISIKO & RENCANA KERJA LAPANGAN", level=1)

    doc.add_heading("8.1. Kesimpulan Sintesis Geologi & Potensi Sumber Daya", level=2)
    doc.add_paragraph(
        f"1. Kelayakan Wilayah: {nama_proyek} seluas {area_km2:.2f} km² memiliki status {status_blok}, didukung oleh kesesuaian "
        f"antara tatanan batuan intrusif mafik–intermediet ({persen_mafik:.1f}%), batuan vulkanik silisik ({persen_silisik:.1f}%), "
        f"serta intensitas struktur sesar yang kuat ({persen_sesar_kuat:.1f}% area).\n"
        f"2. Zonasi Prospek Utama: Zona prioritas tinggi (MPI > 0.65) mencakup {luas_prioritas_tinggi:.2f} km² dengan dominasi "
        f"{alterasi_utama} dan puncak skor anomali mencapai {mpi_max:.3f}.\n"
        f"3. Kesiapan Eksekusi Lapangan: Seluruh titik target koordinat telah dipetakan secara presisi pada resolusi {auto_scale} meter "
        f"sehingga tim survei lapangan dapat langsung menuju koordinat target tanpa pemindaian buta."
    )

    doc.add_heading("8.2. Matriks Risiko Teknis & Langkah Mitigasi", level=2)
    tambah_tabel_rapi(
        ["Jenis Risiko", "Tingkat Risiko", "Dampak Potensial", "Langkah Mitigasi Teknis"],
        [
            ("Ketebalan Saprolit Lokal", "Sedang", "Singkapan urat segar tertutup tanah lapuk sedalam 4–16 m.", "Fokuskan survei awal pada dinding lembah sungai tererosi, lalu gunakan trenching/ekskavator mini pada punggungan."),
            ("Variabilitas Kadar (Nugget Effect)", "Sedang–Tinggi", "Kadar emas pada urat kuarsa tidak merata antar titik sampel.", "Gunakan metode channel sampling menerus melintang urat dengan berat sampel minimal 3–5 kg per meter."),
            ("Aksesibilitas & Cuaca", "Sedang", "Lereng curam licin dan debit sungai meningkat saat hujan.", "Jadwalkan survei lapangan pada pagi hari dan gunakan jalur punggungan kering sebagai akses utama.")
        ]
    )

    doc.add_heading("8.3. Rencana Kerja Operasional Lapangan (Action Plan 30 Hari Pertama)", level=2)
    tahapan_kerja = [
        ("Minggu 1 — Navigasi GPS & Pemetaan Geologi Detail:",
         "Melakukan peninjauan langsung ke seluruh koordinat target prioritas (OUTCROP / RECON) untuk mengukur jurus dan kemiringan (strike/dip) urat kuarsa, zona silisifikasi, maupun tudung gossan, serta memetakan batas kontak batuan."),
        ("Minggu 2 — Pengambilan Sampel Batuan Insitu (Chip & Channel Sampling):",
         "Mengambil sampel potong melintang secara sistematis pada setiap singkapan terverifikasi dan mencatat deskripsi megaskopis mineral (pirit, kalkopirit, hematit, tekstur kuarsa vuggy/colloform)."),
        ("Minggu 3 — Pembukaan Parit Uji (Trenching):",
         f"Menggali parit uji tegak lurus arah struktur sedalam ±{max(2.0, rata_saprolit_m * 0.45):.1f} hingga {rata_saprolit_m:.1f} meter pada zona target yang tertutup tanah lapuk untuk menyingkap batuan segar."),
        ("Minggu 4 — Analisis Laboratorium & Evaluasi Titik Bor:",
         "Mengirimkan sampel terpilih ke laboratorium terakreditasi untuk uji Fire Assay (Au) dan ICP-OES (Ag, Cu, Pb, Zn, As, Sb), kemudian memutakhirkan model 3D untuk penentuan titik pemboran inti.")
    ]
    for judul_t, isi_t in tahapan_kerja:
        p_t = doc.add_paragraph()
        r_jt = p_t.add_run(judul_t + " ")
        r_jt.bold = True
        p_t.add_run(isi_t)

    if df_outcrop is not None and not df_outcrop.empty and "foto_b64" in df_outcrop.columns:
        df_foto_ada = df_outcrop[df_outcrop["foto_b64"].notna()]
        if not df_foto_ada.empty:
            doc.add_page_break()
            doc.add_heading("LAMPIRAN. DOKUMENTASI VISUAL SAMPEL BATUAN LAPANGAN", level=1)
            for _, rft in df_foto_ada.iterrows():
                try:
                    b64_data = rft["foto_b64"].split(",", 1)[1]
                    img_stream = io.BytesIO(base64.b64decode(b64_data))
                    p_img = doc.add_paragraph()
                    p_img.add_run(f"Sampel {rft['sumber_float']} ➡️ Target {rft['kode_target']} — {rft['mineral_target']}\n").bold = True
                    p_img.add_run().add_picture(img_stream, width=Inches(2.8))
                except Exception:
                    continue

    doc.add_page_break()
    doc.add_heading("DAFTAR PUSTAKA", level=1)
    referensi = [
        "Bachri, S., Sukido, & Ratman, N. (1993). Peta Geologi Lembar Tilamuta, Sulawesi, Skala 1:250.000. Pusat Penelitian dan Pengembangan Geologi (P3G), Bandung.",
        "Brahmantyo, B., & Bandono. (2006). Klasifikasi Bentuk Muka Bumi (Landform) untuk Pemetaan Geomorfologi pada Skala 1:25.000. Jurnal Geoaplika, 1(2), 71–78.",
        "European Space Agency (ESA). (2021). Copernicus Digital Elevation Model (GLO-30) & Sentinel-1/2 Multi-Spectral Earth Observation Dataset.",
        "Hall, R., & Wilson, M. E. J. (2000). Neogene sutures in eastern Indonesia. Journal of Asian Earth Sciences, 18(6), 781–808.",
        "Hengl, T., et al. (2017). SoilGrids250m: Global gridded soil information based on machine learning. PLoS ONE, 12(2), e0169748.",
        "Lindsay, J. B. (2016). Efficient hybrid breaching-filling sink removal methods for flow path enforcement in digital elevation models. Hydrological Processes, 30(6), 846–857.",
        "Pirajno, F. (2009). Hydrothermal Processes and Mineral Systems. Springer Science & Business Media, Dordrecht.",
        "Sompotan, A. F. (2012). Struktur Geologi Sulawesi. Perpustakaan Sains Kebumian Institut Teknologi Bandung, Bandung.",
        "van Bemmelen, R. W. (1949). The Geology of Indonesia, Vol. IA: General Geology of Indonesia and Adjacent Archipelagoes. Government Printing Office, The Hague.",
        "van Zuidam, R. A. (1985). Aerial Photo-Interpretation in Terrain Analysis and Geomorphologic Mapping. Smits Publishers, The Hague."
    ]
    for ref in referensi:
        p = doc.add_paragraph(ref)
        p.paragraph_format.left_indent = Inches(0.4)
        p.paragraph_format.first_line_indent = Inches(-0.4)
        p.paragraph_format.space_after = Pt(4)

    buf_docx = io.BytesIO()
    doc.save(buf_docx)
    return buf_docx.getvalue()

# ==============================================================================
# TAMPILKAN HASIL EXCEL & AUTO-FILL AI LANGSUNG DI WEB SAAT FILE DIUNGGAH
# ==============================================================================
tampilkan_panel_hasil_excel_dan_ai()

# ==============================================================================
# EKSEKUSI PIPELINE UTAMA
# ==============================================================================
if jalankan:
    if uploaded_zip is None and mode_float == "Belum Survei (Cari Target Otomatis dari Satelit)":
        st.error("Unggah file Tapak_Proyek.zip terlebih dahulu agar sistem bisa memindai geologi & sejarah struktur di dalam wilayah konsesi.")
        st.stop()
    if mode_float == "Upload Paket Lapangan (.zip / .xlsx / .csv / .geojson)" and uploaded_float is None:
        st.error("Silakan unggah paket lapangan (.zip) atau file titik float (.xlsx, .csv, .geojson) pada panel sebelah kiri.")
        st.stop()

    with st.spinner(f"Memproses analisis resolusi tinggi (10–15 m), hidrologi Priority-Flood & menyusun laporan Word lengkap untuk {nama_proyek}..."):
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
            "jaringan_alur_pflood_v5": jaringan_alur_dem,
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

# ==============================================================================
# TAMPILAN VISUALISASI INTERAKTIF, PIN TEBING & TANAH DI 2D/3D & EKSPOR DOKUMEN
# ==============================================================================
if "hasil_prospeksi" in st.session_state:
    res = st.session_state["hasil_prospeksi"]
    st.info(res["info_roi"])
    st.caption(f"Luas area analisis: **{res['area_km2']:.2f} km²** | Resolusi efektif presisi tinggi: **{res['auto_scale']} m** | 13-Band Geologi Otomatis, Hidrologi Priority-Flood & Auto-Fill Vision AI + Garmin 76S")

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

    # Sinkronisasi hasil suntingan web_ed_t1 ke df_float dan ambil koordinat Tebing (TBG) & Tanah (TNH)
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

    jaringan_osm = res.get("jaringan_osm") or ambil_jaringan_jalan_dan_sungai_osm(bounds)
    jaringan_alur_dem = res.get("jaringan_alur_pflood_v5") or ekstrak_alur_sungai_dem_halus(dem_arr, water_arr, transform, res["auto_scale"])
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
                    "<b>Elevasi:</b> %{customdata[0]} mdpl<extra></extra>"
                ),
                name="🌊 Jebakan Float & Pendulangan (TRAP)"
            ))

    # Plot Pin Singkapan Tebing (TBG) dari Excel Tab 2 + Garmin 76S
    if not df_tebing_map.empty:
        fig2d.add_trace(go.Scattermap(
            lon=df_tebing_map["lon"], lat=df_tebing_map["lat"],
            mode="markers+text",
            text=df_tebing_map["id"],
            textposition="top center",
            textfont=dict(color="#ffab00", size=11),
            marker=dict(size=12, color="#ffab00"),
            customdata=np.stack((
                df_tebing_map["litologi"].fillna("-"),
                df_tebing_map["strike_dip"].fillna("-"),
                df_tebing_map["tipe_alterasi"].fillna("-"),
                df_tebing_map["elev_dem"].round(1)
            ), axis=-1),
            hovertemplate=(
                "<b>🧗 Singkapan Tebing: %{text}</b><br>"
                "<b>Litologi:</b> %{customdata[0]}<br>"
                "<b>Strike/Dip:</b> %{customdata[1]}<br>"
                "<b>Alterasi:</b> %{customdata[2]}<br>"
                "<b>Elevasi DEM:</b> %{customdata[3]} mdpl<extra></extra>"
            ),
            name="🧗 Singkapan Tebing (Excel + Garmin 76S)"
        ))

    # Plot Pin Profil Tanah (TNH) dari Excel Tab 3
    if not df_tanah_map.empty:
        fig2d.add_trace(go.Scattermap(
            lon=df_tanah_map["lon"], lat=df_tanah_map["lat"],
            mode="markers+text",
            text=df_tanah_map["id"],
            textposition="bottom center",
            textfont=dict(color="#d7ccc8", size=10),
            marker=dict(size=10, color="#8d6e63"),
            customdata=np.stack((
                df_tanah_map["warna_tanah"].fillna("-"),
                df_tanah_map["tekstur"].fillna("-"),
                df_tanah_map["kedalaman_cm"].fillna("-"),
                df_tanah_map["elev_dem"].round(1)
            ), axis=-1),
            hovertemplate=(
                "<b>🌱 Profil Tanah: %{text}</b><br>"
                "<b>Warna Munsell:</b> %{customdata[0]}<br>"
                "<b>Tekstur:</b> %{customdata[1]}<br>"
                "<b>Kedalaman:</b> %{customdata[2]} cm | Elevasi: %{customdata[3]} mdpl<extra></extra>"
            ),
            name="🌱 Profil Tanah (Munsell AI)"
        ))

    if titik_sorot_tabel is not None:
        fig2d.add_trace(go.Scattermap(
            lon=[titik_sorot_tabel["lon"]],
            lat=[titik_sorot_tabel["lat"]],
            mode="markers+text",
            text=[f"⭐ {titik_sorot_tabel['kode']}"],
            textposition="top center",
            textfont=dict(color="#ffd600", size=13),
            marker=dict(size=20, color="#ffd600", opacity=0.95),
            hovertemplate=(
                f"<b>⭐ TITIK TERPILIH: {titik_sorot_tabel['kode']}</b><br>"
                f"Koordinat: {titik_sorot_tabel['lat']:.6f}, {titik_sorot_tabel['lon']:.6f}<br>"
                f"Elevasi: {titik_sorot_tabel['elev']:.1f} mdpl<br>"
                f"{titik_sorot_tabel['ket']}<extra></extra>"
            ),
            name=f"⭐ Terpilih di Tabel ({titik_sorot_tabel['kode']})"
        ))

    fig2d.update_layout(
        map=dict(
            style="white-bg",
            center=dict(lat=center_lat, lon=center_lon),
            zoom=14.0 if has_float else 12.2,
            layers=[
                {
                    "below": "traces",
                    "sourcetype": "raster",
                    "source": [
                        "https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}"
                    ],
                    "sourceattribution": "Esri World Imagery"
                },
                {
                    "below": "traces",
                    "sourcetype": "image",
                    "source": img_b64,
                    "coordinates": koordinat_sudut,
                    "opacity": opasitas_2d
                }
            ]
        ),
        margin=dict(l=0, r=0, t=10, b=0),
        height=640,
        legend=dict(yanchor="top", y=0.99, xanchor="left", x=0.01, bgcolor="rgba(0,0,0,0.68)", font=dict(color="white"))
    )
    st.plotly_chart(fig2d, use_container_width=True)

    # 2. MODEL MEDAN 3D & PELACAKAN ANOMALI
    st.subheader(f"🏔️ Model Medan 3D & Pelacakan Geologi — {layer_pilihan}")
    fig3d = go.Figure()
    fig3d.add_trace(go.Surface(
        x=X, y=Y, z=dem_arr, surfacecolor=color_arr,
        colorscale=cscale, colorbar=dict(title=clabel, len=0.7),
        opacity=0.96, name="Permukaan 3D"
    ))

    if tampilkan_sungai:
        if jaringan_alur_dem["alur_kecil_lon"]:
            fig3d.add_trace(go.Scatter3d(
                x=jaringan_alur_dem["alur_kecil_lon"],
                y=jaringan_alur_dem["alur_kecil_lat"],
                z=[(v + 1.5) if v is not None else None for v in ambil_elevasi_murni(jaringan_alur_dem["alur_kecil_lon"], jaringan_alur_dem["alur_kecil_lat"])],
                mode="lines",
                line=dict(color="#81d4fa", width=2),
                name="💧 Anak Sungai 3D"
            ))
        if jaringan_alur_dem["alur_besar_lon"]:
            fig3d.add_trace(go.Scatter3d(
                x=jaringan_alur_dem["alur_besar_lon"],
                y=jaringan_alur_dem["alur_besar_lat"],
                z=[(v + 2.2) if v is not None else None for v in ambil_elevasi_murni(jaringan_alur_dem["alur_besar_lon"], jaringan_alur_dem["alur_besar_lat"])],
                mode="lines",
                line=dict(color="#29b6f6", width=4),
                name="🌊 Sungai Utama 3D"
            ))
        if jaringan_osm["sungai_osm_lon"]:
            fig3d.add_trace(go.Scatter3d(
                x=jaringan_osm["sungai_osm_lon"],
                y=jaringan_osm["sungai_osm_lat"],
                z=[(v + 2.0) if v is not None else None for v in ambil_elevasi_murni(jaringan_osm["sungai_osm_lon"], jaringan_osm["sungai_osm_lat"])],
                mode="lines",
                line=dict(color="#00e5ff", width=3),
                name="🌊 Sungai OSM 3D"
            ))
        if sungai_up_lon:
            fig3d.add_trace(go.Scatter3d(
                x=sungai_up_lon,
                y=sungai_up_lat,
                z=[(v + 2.5) if v is not None else None for v in ambil_elevasi_murni(sungai_up_lon, sungai_up_lat)],
                mode="lines",
                line=dict(color="#00ffff", width=5),
                name="🌊 Sungai Upload 3D"
            ))

    if tampilkan_jalan:
        if jaringan_osm["jalan_lokal_lon"]:
            fig3d.add_trace(go.Scatter3d(
                x=jaringan_osm["jalan_lokal_lon"],
                y=jaringan_osm["jalan_lokal_lat"],
                z=[(v + 2.0) if v is not None else None for v in ambil_elevasi_murni(jaringan_osm["jalan_lokal_lon"], jaringan_osm["jalan_lokal_lat"])],
                mode="lines",
                line=dict(color="#ffab40", width=2.5),
                name="🛤️ Jalan Lokal / Setapak 3D"
            ))
        if jaringan_osm["jalan_utama_lon"]:
            fig3d.add_trace(go.Scatter3d(
                x=jaringan_osm["jalan_utama_lon"],
                y=jaringan_osm["jalan_utama_lat"],
                z=[(v + 2.5) if v is not None else None for v in ambil_elevasi_murni(jaringan_osm["jalan_utama_lon"], jaringan_osm["jalan_utama_lat"])],
                mode="lines",
                line=dict(color="#ffd600", width=4.5),
                name="🛣️ Jalan Utama 3D"
            ))

    z_sayatan = ambil_elevasi_murni(sayatan_lons, sayatan_lats)
    fig3d.add_trace(go.Scatter3d(
        x=sayatan_lons, y=sayatan_lats, z=[v + 5.0 for v in z_sayatan],
        mode="lines",
        line=dict(color="#ffff00", width=4),
        name="✂️ Garis Sayatan Aktif"
    ))

    if hasil_ukur_bebas is not None:
        pa, pb = hasil_ukur_bebas["pt_a"], hasil_ukur_bebas["pt_b"]
        fig3d.add_trace(go.Scatter3d(
            x=[pa["lon"], pb["lon"]],
            y=[pa["lat"], pb["lat"]],
            z=[pa["elev_dem"] + 6.0, pb["elev_dem"] + 6.0],
            mode="lines",
            line=dict(color="#00e5ff", width=6, dash="dash"),
            name=f"📏 Ukur 3D {pa['kode']} ➡️ {pb['kode']} ({hasil_ukur_bebas['jarak_3d_m']:.1f} m)"
        ))

    if has_float:
        for idx_j, tr in enumerate(jalur_lacak):
            tr_z = [v + 3.0 for v in ambil_elevasi_murni(tr["lons"], tr["lats"])]
            fig3d.add_trace(go.Scatter3d(
                x=tr["lons"], y=tr["lats"], z=tr_z, mode="lines",
                line=dict(color="#ff00ff", width=5),
                name="Jalur Pelacakan Hulu",
                showlegend=(idx_j == 0)
            ))

        fig3d.add_trace(go.Scatter3d(
            x=df_float["lon"], y=df_float["lat"], z=df_float["elev_z"],
            mode="markers+text", text=df_float["id"], textposition="bottom center",
            marker=dict(size=6, color="#ff3b30"), name="Sampel Float"
        ))
        fig3d.add_trace(go.Scatter3d(
            x=df_outcrop["lon_target"], y=df_outcrop["lat_target"], z=df_outcrop["elev_z"],
            mode="markers+text", text=df_outcrop["kode_target"], textposition="top center",
            marker=dict(size=9, color="#00ff88", symbol="diamond"), name="🎯 Target Singkapan Primer"
        ))
    else:
        if not df_recon.empty:
            fig3d.add_trace(go.Scatter3d(
                x=df_recon["lon"], y=df_recon["lat"], z=df_recon["elevasi_mdpl"] + 4.0,
                mode="markers+text", text=df_recon["kode_target"], textposition="top center",
                marker=dict(size=9, color="#00ff88", symbol="diamond"), name="🎯 Target Singkapan (RECON)"
            ))
        if not df_trap.empty:
            fig3d.add_trace(go.Scatter3d(
                x=df_trap["lon"], y=df_trap["lat"], z=df_trap["elevasi_mdpl"] + 4.0,
                mode="markers+text", text=df_trap["kode_target"], textposition="bottom center",
                marker=dict(size=7, color="#00e5ff", symbol="circle"), name="🌊 Jebakan Sungai (TRAP)"
            ))

    if not df_tebing_map.empty:
        fig3d.add_trace(go.Scatter3d(
            x=df_tebing_map["lon"], y=df_tebing_map["lat"], z=df_tebing_map["elev_dem"] + 4.5,
            mode="markers+text", text=df_tebing_map["id"], textposition="top center",
            marker=dict(size=8, color="#ffab00", symbol="square"), name="🧗 Singkapan Tebing (TBG)"
        ))

    if not df_tanah_map.empty:
        fig3d.add_trace(go.Scatter3d(
            x=df_tanah_map["lon"], y=df_tanah_map["lat"], z=df_tanah_map["elev_dem"] + 4.0,
            mode="markers+text", text=df_tanah_map["id"], textposition="bottom center",
            marker=dict(size=7, color="#8d6e63", symbol="cross"), name="🌱 Profil Tanah (TNH)"
        ))

    if titik_sorot_tabel is not None:
        fig3d.add_trace(go.Scatter3d(
            x=[titik_sorot_tabel["lon"]],
            y=[titik_sorot_tabel["lat"]],
            z=[titik_sorot_tabel["elev"] + 10.0],
            mode="markers+text",
            text=[f"⭐ {titik_sorot_tabel['kode']}"],
            textposition="top center",
            marker=dict(size=13, color="#ffd600", symbol="diamond", line=dict(color="black", width=2)),
            name=f"⭐ Terpilih di Tabel ({titik_sorot_tabel['kode']})"
        ))

    fig3d.update_layout(
        scene=dict(
            xaxis_title="Longitude", yaxis_title="Latitude", zaxis_title="Elevasi (mdpl)",
            aspectmode="manual", aspectratio=dict(x=1, y=1, z=0.45 * Z_EXAG)
        ),
        margin=dict(l=0, r=0, t=10, b=0), height=660
    )
    st.plotly_chart(fig3d, use_container_width=True)

    # 3. TABEL GEOLOGI OTOMATIS (SERVER ESDM + SATELIT)
    st.subheader("🪨 Peta Geologi & Inventaris Satuan Batuan Otomatis (Server ESDM + Multi-Satelit)")
    st.dataframe(df_geologi_auto, use_container_width=True, hide_index=True)

    # 4. TABEL PREDIKSI TITIK TARGET & JENIS MINERAL (KLIK BARIS UNTUK SOROT DI PETA)
    if has_float:
        st.subheader("📋 Daftar Koordinat Target Singkapan Primer Unik & Prediksi Mineral (Klik Baris untuk Sorot di Peta)")
        kolom_tampil = [
            "kode_target", "klaster", "sumber_float", "kebulatan_float", "lat_target", "lon_target",
            "elev_target", "jarak_hulu_m", "naik_elevasi_m", "skor_mpi", "kronologi_lahan",
            "litologi_target", "tipe_endapan", "mineral_target", "dasar_analisis"
        ]
        if df_outcrop["foto_b64"].notna().any():
            kolom_tampil.append("foto_b64")
            st.dataframe(
                df_outcrop[kolom_tampil],
                column_config={
                    "foto_b64": st.column_config.ImageColumn("Foto Sampel Batuan", help="Foto sampel dari Excel")
                },
                use_container_width=True,
                hide_index=True,
                on_select="rerun",
                selection_mode="single-row",
                key="tabel_target_outcrop"
            )
        else:
            st.dataframe(
                df_outcrop[kolom_tampil],
                use_container_width=True,
                hide_index=True,
                on_select="rerun",
                selection_mode="single-row",
                key="tabel_target_outcrop"
            )
    else:
        st.subheader("🧭 Panduan Titik Survei Lapangan Pertama — Mode Belum Survei (Klik Baris untuk Sorot di Peta)")
        st.dataframe(
            df_all_targets,
            use_container_width=True,
            hide_index=True,
            on_select="rerun",
            selection_mode="single-row",
            key="tabel_target_recon"
        )

    # 5. EKSPOR GIS, GEOJSON & LAPORAN WORD KOMPREHENSIF (LENGKAP PETA, GRAFIK, KOLASE & PUSTAKA)
    st.subheader("💾 Unduh Laporan Kajian Teknis Lengkap (Word .docx) & Data GIS")
    gambar_laporan = buat_gambar_peta_dan_grafik_laporan(
        res["nama_proyek"], bounds, dem_arr, mpi_arr, geo_grid, iron_arr, clay_arr, silica_arr,
        struct_arr, jaringan_alur_dem, jaringan_osm, jalur_lacak, df_float, df_outcrop, df_recon, df_trap,
        profil_sumbu_m, profil_elev, batas_saprolit, estimasi_zona_bawah, label_sumbu_x,
        sayatan_lons, sayatan_lats, proyeksi_titik_ke_sayatan_m
    )

    docx_bytes = buat_dokumen_word_lengkap(
        res["nama_proyek"], res["area_km2"], res["auto_scale"], bounds, dem_arr, mpi_arr, lit_arr, iron_arr, clay_arr,
        silica_arr, struct_arr, history_arr, soil_arr, spi_arr,
        df_geologi_auto, df_float, df_outcrop, df_recon, df_trap, gambar_laporan,
        paket_data_tabs=st.session_state.get("paket_data_tabs"),
        paket_foto_map=st.session_state.get("paket_foto_map")
    )

    c1, c2, c3, c4 = st.columns(4)
    c1.download_button(
        "📄 Unduh Laporan Kajian Teknis (.docx)",
        data=docx_bytes,
        file_name=f"Laporan_Kajian_Geologi_Tambang_{res['nama_proyek'].replace(' ', '_')}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
        use_container_width=True
    )
    c2.download_button(
        "📥 Unduh GeoTIFF 13-Band (.tif)",
        data=res["tif_bytes"],
        file_name="Hasil_Prospeksi_Geologi_Presisi10m.tif",
        mime="image/tiff",
        use_container_width=True
    )
    if has_float:
        c3.download_button(
            "📥 Unduh Titik Float (.geojson)",
            data=gdf_float.to_json(),
            file_name="Titik_Float_Lapangan.geojson",
            mime="application/geo+json",
            use_container_width=True
        )
        c4.download_button(
            "📥 Unduh Target Singkapan (.geojson)",
            data=gdf_outcrop.to_json(),
            file_name="Target_Singkapan_Primer.geojson",
            mime="application/geo+json",
            use_container_width=True
        )
    else:
        c3.download_button(
            "📥 Unduh Target Survei Awal (.geojson)",
            data=gdf_all_targets.to_json(),
            file_name="Target_Survei_Otomatis_Satelit.geojson",
            mime="application/geo+json",
            use_container_width=True
        )
        c4.download_button(
            "📥 Unduh Tabel Target (.csv)",
            data=df_all_targets.to_csv(index=False),
            file_name="Panduan_Titik_Survei_Awal.csv",
            mime="text/csv",
            use_container_width=True
        )
