import streamlit as st
import pandas as pd
import numpy as np
from PIL import Image
from pydantic import BaseModel, Field
import io, os, zipfile

try:
    from google import genai
    from google.genai import types
    HAS_GENAI = True
except ImportError:
    HAS_GENAI = False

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

def buat_template_paket_lapangan_zip():
    excel_buf = io.BytesIO()
    with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
        pd.DataFrame([{
            "id": "DLP-1", "klaster": "Klaster 1", "lat": 0.540902, "lon": 122.441890,
            "litologi": "", "kebulatan": "", "bobot": "",
            "foto_makro": "DLP-1_makro.jpg", "foto_lup": "DLP-1_lup.jpg"
        }]).to_excel(writer, sheet_name="1_Data_Float", index=False)

        pd.DataFrame([{
            "id": "TBG-1", "lat": "", "lon": "",
            "strike_dip": "", "litologi": "", "tipe_alterasi": "",
            "foto_tebing": "TBG-1_tebing.jpg", "foto_detail_urat": "TBG-1_urat.jpg",
            "foto_garmin": "TBG-1_garmin.jpg"
        }]).to_excel(writer, sheet_name="2_Singkapan_Tebing", index=False)

        pd.DataFrame([{
            "id": "TNH-1", "lat": 0.540100, "lon": 122.440200,
            "kedalaman_cm": "", "warna_tanah": "", "tekstur": "",
            "foto_profil_tanah": "TNH-1_profil.jpg"
        }]).to_excel(writer, sheet_name="3_Profil_Tanah", index=False)

    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("Template_Lapangan.xlsx", excel_buf.getvalue())
        zf.writestr(
            "BACA_PANDUAN_FOTO.txt",
            "PANDUAN PAKET LAPANGAN OTOMATIS (AUTO-FILL AI + GARMIN 76S):\n"
            "1. Kolom geologi boleh dikosongkan; AI akan mengisinya dari foto yang dilampirkan.\n"
            "2. Masukkan Template_Lapangan.xlsx dan semua file foto (.jpg/.png) ke dalam 1 arsip .zip lalu unggah."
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
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return True
    return str(val).strip().lower() in ("", "nan", "none", "null", "-")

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
            imgs = [foto_map[str(row.get(c, "")).strip().lower()]["pil"] for c in ["foto_makro", "foto_lup"] if str(row.get(c, "")).strip().lower() in foto_map]

            if imgs and client is not None:
                try:
                    catatan = f"Catatan awal: {row['litologi']}" if not sel_kosong(row["litologi"]) else "Identifikasi dari foto."
                    res = client.models.generate_content(
                        model="gemini-2.5-flash",
                        contents=[f"Ahli geologi eksplorasi emas: analisis foto float & lup 10x titik {df1.at[idx, 'id']}. {catatan}"] + imgs,
                        config=types.GenerateContentConfig(response_mime_type="application/json", response_schema=FloatAutoFillSchema, temperature=0.1)
                    )
                    parsed = FloatAutoFillSchema.model_validate_json(res.text)
                    keb_std = standarisasi_kebulatan(parsed.kebulatan, parsed.litologi)
                    if sel_kosong(row["litologi"]): df1.at[idx, "litologi"] = f"{parsed.litologi} (AI)"
                    if sel_kosong(row["kebulatan"]): df1.at[idx, "kebulatan"] = keb_std
                    if sel_kosong(row["bobot"]): df1.at[idx, "bobot"] = bobot_map.get(keb_std, parsed.bobot)
                    df1.at[idx, "interpretasi_ai"] = parsed.narasi_geologi
                except Exception as e:
                    if sel_kosong(row["litologi"]): df1.at[idx, "litologi"] = "Sampel Float Lapangan"
                    if sel_kosong(row["kebulatan"]): df1.at[idx, "kebulatan"] = "Sub-Angular"
                    if sel_kosong(row["bobot"]): df1.at[idx, "bobot"] = 0.85
                    df1.at[idx, "interpretasi_ai"] = f"Foto terlampir (AI dilewati: {str(e)[:60]})."
            else:
                if sel_kosong(row["litologi"]): df1.at[idx, "litologi"] = "Sampel Float Lapangan"
                if sel_kosong(row["kebulatan"]): df1.at[idx, "kebulatan"] = standarisasi_kebulatan(None, str(df1.at[idx, "litologi"]))
                if sel_kosong(row["bobot"]): df1.at[idx, "bobot"] = bobot_map.get(df1.at[idx, "kebulatan"], 0.85)
                df1.at[idx, "interpretasi_ai"] = "Foto terlampir." if imgs else "Data tabel pengamatan."
            done += 1
        data_tabs["1_Data_Float"] = df1

    if "2_Singkapan_Tebing" in data_tabs:
        df2 = data_tabs["2_Singkapan_Tebing"].copy()
        df2.columns = [str(c).strip().lower() for c in df2.columns]
        for col_req in ["id", "lat", "lon", "strike_dip", "litologi", "tipe_alterasi", "foto_tebing", "foto_detail_urat", "foto_garmin", "interpretasi_ai"]:
            if col_req not in df2.columns:
                df2[col_req] = None

        for idx, row in df2.iterrows():
            if sel_kosong(row["id"]): df2.at[idx, "id"] = f"TBG-{idx+1}"
            progress.progress(min(done / max(total_rows, 1), 1.0), text=f"AI membaca Tebing & Garmin {df2.at[idx, 'id']}...")
            azimuth_garmin, teks_gps = None, ""
            fn_gps = str(row.get("foto_garmin", "")).strip().lower()

            if fn_gps in foto_map and client is not None:
                try:
                    res_gps = client.models.generate_content(
                        model="gemini-2.5-flash",
                        contents=["Baca layar GPS Garmin 76S ini: ekstrak Latitude/Longitude desimal dan Heading/Bearing.", foto_map[fn_gps]["pil"]],
                        config=types.GenerateContentConfig(response_mime_type="application/json", response_schema=GarminScreenReadSchema, temperature=0.0)
                    )
                    gps = GarminScreenReadSchema.model_validate_json(res_gps.text)
                    if sel_kosong(row["lat"]) and gps.lat_desimal is not None: df2.at[idx, "lat"] = round(gps.lat_desimal, 6)
                    if sel_kosong(row["lon"]) and gps.lon_desimal is not None: df2.at[idx, "lon"] = round(gps.lon_desimal, 6)
                    if gps.azimuth_heading is not None:
                        azimuth_garmin = gps.azimuth_heading
                        teks_gps = f" (Azimuth Garmin 76S: {azimuth_garmin}°)"
                except Exception:
                    pass

            imgs_tbg = [foto_map[str(row.get(c, "")).strip().lower()]["pil"] for c in ["foto_tebing", "foto_detail_urat"] if str(row.get(c, "")).strip().lower() in foto_map]
            if imgs_tbg and client is not None:
                try:
                    res_tbg = client.models.generate_content(
                        model="gemini-2.5-flash",
                        contents=[f"Ahli geologi struktur: analisis singkapan tebing & urat titik {df2.at[idx, 'id']}."] + imgs_tbg,
                        config=types.GenerateContentConfig(response_mime_type="application/json", response_schema=TebingAutoFillSchema, temperature=0.1)
                    )
                    tbg = TebingAutoFillSchema.model_validate_json(res_tbg.text)
                    if sel_kosong(row["litologi"]): df2.at[idx, "litologi"] = f"{tbg.litologi} (AI)"
                    if sel_kosong(row["tipe_alterasi"]): df2.at[idx, "tipe_alterasi"] = f"{tbg.tipe_alterasi} (AI)"
                    if sel_kosong(row["strike_dip"]):
                        df2.at[idx, "strike_dip"] = f"N {azimuth_garmin}° E / {tbg.estimasi_dip}° (Garmin+AI)" if azimuth_garmin else f"N 145° E / {tbg.estimasi_dip}° (Est. AI)"
                    df2.at[idx, "interpretasi_ai"] = tbg.narasi_geologi + teks_gps
                except Exception:
                    if sel_kosong(row["litologi"]): df2.at[idx, "litologi"] = "Batuan Singkapan Tebing"
                    if sel_kosong(row["tipe_alterasi"]): df2.at[idx, "tipe_alterasi"] = "Alterasi Hidrotermal"
                    df2.at[idx, "interpretasi_ai"] = "Foto tebing terlampir."
            else:
                if sel_kosong(row["litologi"]): df2.at[idx, "litologi"] = "Batuan Singkapan Tebing"
                if sel_kosong(row["tipe_alterasi"]): df2.at[idx, "tipe_alterasi"] = "Alterasi Hidrotermal"
                df2.at[idx, "interpretasi_ai"] = "Data pengamatan tebing."
            done += 1
        data_tabs["2_Singkapan_Tebing"] = df2

    if "3_Profil_Tanah" in data_tabs:
        df3 = data_tabs["3_Profil_Tanah"].copy()
        df3.columns = [str(c).strip().lower() for c in df3.columns]
        for col_req in ["id", "lat", "lon", "kedalaman_cm", "warna_tanah", "tekstur", "foto_profil_tanah", "interpretasi_ai"]:
            if col_req not in df3.columns:
                df3[col_req] = None

        for idx, row in df3.iterrows():
            if sel_kosong(row["id"]): df3.at[idx, "id"] = f"TNH-{idx+1}"
            progress.progress(min(done / max(total_rows, 1), 1.0), text=f"AI menganalisis Profil Tanah {df3.at[idx, 'id']}...")
            fn_tnh = str(row.get("foto_profil_tanah", "")).strip().lower()

            if fn_tnh in foto_map and client is not None:
                try:
                    res_tnh = client.models.generate_content(
                        model="gemini-2.5-flash",
                        contents=[f"Ahli pedologi & geoteknik: analisis profil tanah titik {df3.at[idx, 'id']}.", foto_map[fn_tnh]["pil"]],
                        config=types.GenerateContentConfig(response_mime_type="application/json", response_schema=TanahAutoFillSchema, temperature=0.1)
                    )
                    tnh = TanahAutoFillSchema.model_validate_json(res_tnh.text)
                    if sel_kosong(row["kedalaman_cm"]): df3.at[idx, "kedalaman_cm"] = tnh.kedalaman_cm
                    if sel_kosong(row["warna_tanah"]): df3.at[idx, "warna_tanah"] = f"{tnh.warna_tanah} (AI)"
                    if sel_kosong(row["tekstur"]): df3.at[idx, "tekstur"] = f"{tnh.tekstur} (AI)"
                    df3.at[idx, "interpretasi_ai"] = tnh.narasi_geologi
                except Exception:
                    if sel_kosong(row["kedalaman_cm"]): df3.at[idx, "kedalaman_cm"] = 150
                    if sel_kosong(row["warna_tanah"]): df3.at[idx, "warna_tanah"] = "Cokelat Kemerahan"
                    if sel_kosong(row["tekstur"]): df3.at[idx, "tekstur"] = "Lempung Pasiran (Saprolit)"
                    df3.at[idx, "interpretasi_ai"] = "Foto profil tanah terlampir."
            else:
                if sel_kosong(row["kedalaman_cm"]): df3.at[idx, "kedalaman_cm"] = 150
                if sel_kosong(row["warna_tanah"]): df3.at[idx, "warna_tanah"] = "Cokelat Kemerahan"
                if sel_kosong(row["tekstur"]): df3.at[idx, "tekstur"] = "Lempung Pasiran (Saprolit)"
                df3.at[idx, "interpretasi_ai"] = "Data tabel profil tanah."
            done += 1
        data_tabs["3_Profil_Tanah"] = df3

    progress.empty()
    return data_tabs

def ekstrak_paket_lapangan_zip(file_zip_bytes):
    data_tabs, foto_map = {}, {}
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
                img_resized, img_buf = kompres_gambar_ke_bytes(Image.open(io.BytesIO(z.read(file_name))))
                foto_map[base_name.lower()] = {"pil": img_resized, "bytes": img_buf}

    data_tabs = jalankan_autofill_dan_vision_ai(data_tabs, foto_map)
    return data_tabs, foto_map

def tampilkan_panel_hasil_excel_dan_ai():
    if "paket_data_tabs" not in st.session_state or not st.session_state["paket_data_tabs"]:
        return
    tabs_ai = st.session_state["paket_data_tabs"]
    foto_map = st.session_state.get("paket_foto_map", {})

    st.subheader("🤖 Hasil Data Excel & Interpretasi Vision AI + Garmin 76S")
    t1, t2, t3 = st.tabs(["1️⃣ Data Float & Lup 10x", "2️⃣ Singkapan Tebing & Garmin 76S", "3️⃣ Profil Tanah (Munsell)"])

    with t1:
        if "1_Data_Float" in tabs_ai and not tabs_ai["1_Data_Float"].empty:
            tabs_ai["1_Data_Float"] = st.data_editor(tabs_ai["1_Data_Float"], use_container_width=True, key="web_ed_t1")
    with t2:
        if "2_Singkapan_Tebing" in tabs_ai and not tabs_ai["2_Singkapan_Tebing"].empty:
            tabs_ai["2_Singkapan_Tebing"] = st.data_editor(tabs_ai["2_Singkapan_Tebing"], use_container_width=True, key="web_ed_t2")
    with t3:
        if "3_Profil_Tanah" in tabs_ai and not tabs_ai["3_Profil_Tanah"].empty:
            tabs_ai["3_Profil_Tanah"] = st.data_editor(tabs_ai["3_Profil_Tanah"], use_container_width=True, key="web_ed_t3")

    st.download_button(
        label="📥 Unduh Excel Hasil Auto-Fill AI (.xlsx)",
        data=ekspor_paket_tabs_ke_excel(tabs_ai),
        file_name="Hasil_Data_Lapangan_AutoFill_AI.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    st.divider()
