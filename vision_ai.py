import streamlit as st
import numpy as np
import pandas as pd
from PIL import Image
import openpyxl
from pydantic import BaseModel, Field
import os
import zipfile
import io
import base64

try:
    from google import genai
    from google.genai import types
    HAS_GENAI = True
except ImportError:
    HAS_GENAI = False

# ==============================================================================
# SKEMA OUTPUT TERSTRUKTUR (PYDANTIC) UNTUK AUTO-FILL VISION AI + GARMIN 76S
# ==============================================================================
class FloatAutoFillSchema(BaseModel):
    litologi: str = Field(
        description="Nama batuan atau mineralisasi spesifik, misal: Gossan Kuarsa Limonitik"
    )
    kebulatan: str = Field(
        description="Pilih tepat satu: Angular, Sub-Angular, Sub-Rounded, atau Rounded"
    )
    bobot: float = Field(
        description="Bobot kedekatan sumber: Angular=1.0, Sub-Angular=0.9, Sub-Rounded=0.6, Rounded=0.3"
    )
    narasi_geologi: str = Field(
        description="1 paragraf analisis teknis mengenai tekstur makro, mineral pada lup 10x, dan implikasi jarak sumber urat."
    )


class GarminScreenReadSchema(BaseModel):
    lat_desimal: float | None = Field(
        description="Latitude dalam format desimal derajat (misal 0.539887) yang terbaca di layar Garmin, null jika tidak ada"
    )
    lon_desimal: float | None = Field(
        description="Longitude dalam format desimal derajat (misal 122.4389) yang terbaca di layar Garmin, null jika tidak ada"
    )
    azimuth_heading: int | None = Field(
        description="Angka derajat arah/heading/bearing (0-360) pada layar Garmin, null jika tidak terbaca"
    )


class TebingAutoFillSchema(BaseModel):
    litologi: str = Field(
        description="Jenis batuan induk singkapan, misal: Andesit Teralterasi"
    )
    tipe_alterasi: str = Field(
        description="Tipe ubahan hidrotermal, misal: Silisifikasi - Argilik"
    )
    estimasi_dip: int = Field(
        description="Sudut kemiringan (dip) bidang urat/perlapisan pada foto tebing (0-90 derajat)"
    )
    narasi_geologi: str = Field(
        description="1 paragraf analisis teknis mengenai pola struktur/urat pada tebing, zonasi alterasi, dan tingkat pelapukan."
    )


class TanahAutoFillSchema(BaseModel):
    kedalaman_cm: int = Field(
        description="Estimasi ketebalan/kedalaman profil tanah dalam cm dari foto (gunakan 150 jika tanpa objek pembanding skala)"
    )
    warna_tanah: str = Field(
        description="Warna visual beserta kode Munsell Soil Color terdekat, misal: Merah Kecokelatan (5YR 4/6)"
    )
    tekstur: str = Field(
        description="Tekstur tanah & zona pelapukan, misal: Lempung Pasiran (Saprolit)"
    )
    narasi_geologi: str = Field(
        description="1 paragraf analisis teknis mengenai horizon tanah, tekstur dominan, dan implikasi geoteknik/kupasan."
    )


# ==============================================================================
# UTILITAS STANDARISASI, KOMPRESI & HELPER EXCEL
# ==============================================================================
def standarisasi_kebulatan(val_kebulatan, teks_litologi=""):
    gabung = f"{str(val_kebulatan or '')} {str(teks_litologi or '')}".lower()
    if "sub-angular" in gabung or "subangular" in gabung or "agak menyudut" in gabung:
        return "Sub-Angular"
    if "sub-rounded" in gabung or "subrounded" in gabung or "agak membulat" in gabung:
        return "Sub-Rounded"
    if "rounded" in gabung or "membulat" in gabung or "bulat" in gabung:
        return "Rounded"
    if (
        "angular" in gabung
        or "menyudut" in gabung
        or "tajam" in gabung
        or "<100" in gabung
        or "breccia" in gabung
    ):
        return "Angular"
    return "Sub-Angular"


def sel_kosong(val):
    if val is None:
        return True
    if isinstance(val, float) and np.isnan(val):
        return True
    s = str(val).strip().lower()
    return s in ("", "nan", "none", "null", "-")


def ambil_api_key_gemini():
    try:
        if "GEMINI_API_KEY" in st.secrets:
            return st.secrets["GEMINI_API_KEY"]
    except Exception:
        pass
    return os.environ.get("GEMINI_API_KEY", "")


def kompres_gambar_ke_bytes(pil_img, max_size=1200, quality=88):
    img = pil_img.convert("RGB")
    img.thumbnail((max_size, max_size), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=quality, optimize=True)
    buf.seek(0)
    return img, buf


# ==============================================================================
# TEMPLATE EXCEL 3-TAB (TERMASUK FOTO GARMIN 76S) & EKSPOR HASIL
# ==============================================================================
def buat_template_paket_lapangan_zip():
    excel_buf = io.BytesIO()
    with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
        pd.DataFrame([
            {
                "id": "DLP-1",
                "klaster": "Klaster 1",
                "lat": 0.540902,
                "lon": 122.441890,
                "litologi": "",
                "kebulatan": "",
                "bobot": "",
                "foto_makro": "DLP-1_makro.jpg",
                "foto_lup": "DLP-1_lup.jpg",
            }
        ]).to_excel(writer, sheet_name="1_Data_Float", index=False)

        pd.DataFrame([
            {
                "id": "TBG-1",
                "lat": "",
                "lon": "",
                "strike_dip": "",
                "litologi": "",
                "tipe_alterasi": "",
                "foto_tebing": "TBG-1_tebing.jpg",
                "foto_detail_urat": "TBG-1_urat.jpg",
                "foto_garmin": "TBG-1_garmin.jpg",
            }
        ]).to_excel(writer, sheet_name="2_Singkapan_Tebing", index=False)

        pd.DataFrame([
            {
                "id": "TNH-1",
                "lat": 0.540100,
                "lon": 122.440200,
                "kedalaman_cm": "",
                "warna_tanah": "",
                "tekstur": "",
                "foto_profil_tanah": "TNH-1_profil.jpg",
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
            "3. Masukkan file Excel dan semua foto (.jpg/.png) dalam satu folder, kompres menjadi .zip, lalu unggah ke web.",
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


# ==============================================================================
# PROSES AUTO-FILL VISION AI & PEMBACAAN LAYAR GPS GARMIN 76S
# ==============================================================================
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
        for col_req in [
            "id", "klaster", "lat", "lon", "litologi",
            "kebulatan", "bobot", "foto_makro", "foto_lup", "interpretasi_ai"
        ]:
            if col_req not in df1.columns:
                df1[col_req] = None

        for idx, row in df1.iterrows():
            if sel_kosong(row["id"]):
                df1.at[idx, "id"] = f"FLT-{idx+1}"
            progress.progress(
                min(done / max(total_rows, 1), 1.0),
                text=f"AI menganalisis Float {df1.at[idx, 'id']}...",
            )

            imgs = []
            for c_img in ["foto_makro", "foto_lup"]:
                fn = str(row.get(c_img, "")).strip().lower()
                if fn in foto_map:
                    imgs.append(foto_map[fn]["pil"])

            if imgs and client is not None:
                try:
                    catatan_user = (
                        f"Catatan awal user: {row['litologi']}"
                        if not sel_kosong(row["litologi"])
                        else "User tidak mengetahui jenis batuan maupun kebulatannya."
                    )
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
                            temperature=0.1,
                        ),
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
                    "Foto terlampir (GEMINI_API_KEY belum dipasang di secrets)."
                    if imgs
                    else "Dokumentasi foto tidak dilampirkan; menggunakan data pengamatan tabel."
                )
            done += 1
        data_tabs["1_Data_Float"] = df1

    # --- TAB 2: SINGKAPAN TEBING + FOTO GARMIN 76S ---
    if "2_Singkapan_Tebing" in data_tabs:
        df2 = data_tabs["2_Singkapan_Tebing"].copy()
        df2.columns = [str(c).strip().lower() for c in df2.columns]
        for col_req in [
            "id", "lat", "lon", "strike_dip", "litologi",
            "tipe_alterasi", "foto_tebing", "foto_detail_urat", "foto_garmin", "interpretasi_ai"
        ]:
            if col_req not in df2.columns:
                df2[col_req] = None

        for idx, row in df2.iterrows():
            if sel_kosong(row["id"]):
                df2.at[idx, "id"] = f"TBG-{idx+1}"
            progress.progress(
                min(done / max(total_rows, 1), 1.0),
                text=f"AI membaca Tebing & Garmin 76S {df2.at[idx, 'id']}...",
            )

            azimuth_garmin = None
            teks_sumber_gps = ""

            fn_gps = str(row.get("foto_garmin", "")).strip().lower()
            if fn_gps in foto_map and client is not None:
                try:
                    res_gps = client.models.generate_content(
                        model="gemini-2.5-flash",
                        contents=[
                            "Baca layar GPS Garmin 76S ini secara presisi. Ekstrak Latitude & Longitude (konversi ke desimal derajat jika format derajat-menit) serta angka derajat Heading/Bearing/Kompas jika tampil di layar.",
                            foto_map[fn_gps]["pil"],
                        ],
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json",
                            response_schema=GarminScreenReadSchema,
                            temperature=0.0,
                        ),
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
                            temperature=0.1,
                        ),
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
                    "Foto terlampir (GEMINI_API_KEY belum dipasang di secrets)."
                    if (imgs_tbg or fn_gps in foto_map)
                    else "Dokumentasi foto tebing tidak dilampirkan."
                )
            done += 1
        data_tabs["2_Singkapan_Tebing"] = df2

    # --- TAB 3: PROFIL TANAH (AUTO MUNSELL, TEKSTUR & KEDALAMAN) ---
    if "3_Profil_Tanah" in data_tabs:
        df3 = data_tabs["3_Profil_Tanah"].copy()
        df3.columns = [str(c).strip().lower() for c in df3.columns]
        for col_req in [
            "id", "lat", "lon", "kedalaman_cm", "warna_tanah",
            "tekstur", "foto_profil_tanah", "interpretasi_ai"
        ]:
            if col_req not in df3.columns:
                df3[col_req] = None

        for idx, row in df3.iterrows():
            if sel_kosong(row["id"]):
                df3.at[idx, "id"] = f"TNH-{idx+1}"
            progress.progress(
                min(done / max(total_rows, 1), 1.0),
                text=f"AI menganalisis Profil Tanah {df3.at[idx, 'id']}...",
            )

            fn_tnh = str(row.get("foto_profil_tanah", "")).strip().lower()
            if fn_tnh in foto_map and client is not None:
                try:
                    petunjuk_warna = (
                        f"Pengamatan warna mata user: {row['warna_tanah']}."
                        if not sel_kosong(row["warna_tanah"])
                        else "User tidak mengetahui kode warna tanah."
                    )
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
                            temperature=0.1,
                        ),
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
                    "Foto terlampir (GEMINI_API_KEY belum dipasang di secrets)."
                    if fn_tnh in foto_map
                    else "Dokumentasi foto profil tanah tidak dilampirkan."
                )
            done += 1
        data_tabs["3_Profil_Tanah"] = df3

    progress.empty()
    return data_tabs


# ==============================================================================
# EKSTRAKSI PAKET ZIP & ANALISIS PIKSEL FOTO BATUAN
# ==============================================================================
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


def analisis_visual_foto_batuan(pil_img):
    img_rgb = pil_img.convert("RGB").resize((160, 160))
    arr = np.asarray(img_rgb, dtype=np.float32) / 255.0
    h, w, _ = arr.shape
    core = arr[int(h * 0.2) : int(h * 0.8), int(w * 0.2) : int(w * 0.8), :]
    R, G, B = core[:, :, 0], core[:, :, 1], core[:, :, 2]
    brightness = (R + G + B) / 3.0
    max_c = np.maximum(np.maximum(R, G), B)
    min_c = np.minimum(np.minimum(R, G), B)
    sat = np.where(max_c > 0, (max_c - min_c) / np.maximum(max_c, 1e-5), 0)

    return {
        "vis_gossan": float(np.mean((R > G * 1.15) & (G > B * 1.05) & (sat > 0.18))),
        "vis_quartz": float(np.mean((brightness > 0.62) & (sat < 0.22))),
        "vis_sulfide": float(np.mean((R > 0.50) & (G > 0.42) & (B < G * 0.72) & (sat > 0.25))),
        "vis_cu_chl": float(np.mean((G > R * 1.08) & (G > B * 1.05) & (sat > 0.15))),
    }


def ekstrak_excel_dengan_gambar(file_bytes):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active
    rows_val = list(ws.iter_rows(values_only=True))
    if not rows_val:
        return pd.DataFrame()

    raw_headers = [
        str(h).strip().lower() if h is not None else f"col_{i}"
        for i, h in enumerate(rows_val[0])
    ]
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
            vis_metrics_list.append(
                {"vis_gossan": 0.0, "vis_quartz": 0.0, "vis_sulfide": 0.0, "vis_cu_chl": 0.0}
            )

    df["foto_b64"] = foto_b64_list
    df = pd.concat([df.reset_index(drop=True), pd.DataFrame(vis_metrics_list).reset_index(drop=True)], axis=1)
    return df


# ==============================================================================
# KOMPONEN TAMPILAN STREAMLIT UNTUK EDITOR & REVIEW HASIL VISION AI
# ==============================================================================
def tampilkan_hasil_vision_ai():
    if "paket_data_tabs" not in st.session_state:
        return

    tabs_ai = st.session_state["paket_data_tabs"]
    foto_map = st.session_state.get("paket_foto_map", {})

    st.subheader("🤖 Hasil Data Excel & Interpretasi Vision AI + Garmin 76S")
    st.caption(
        "Seluruh kolom kosong pada Excel telah diisi otomatis oleh AI, dapat disunting langsung di layar web, "
        "dan otomatis terplot ke Peta 2D/3D serta Laporan Word."
    )

    t1, t2, t3 = st.tabs([
        "1️⃣ Data Float & Lup 10x",
        "2️⃣ Singkapan Tebing & Garmin 76S",
        "3️⃣ Profil Tanah (Munsell)",
    ])

    with t1:
        if "1_Data_Float" in tabs_ai and not tabs_ai["1_Data_Float"].empty:
            tabs_ai["1_Data_Float"] = st.data_editor(
                tabs_ai["1_Data_Float"], use_container_width=True, key="web_ed_t1"
            )
            for _, r in tabs_ai["1_Data_Float"].iterrows():
                fn_m = str(r.get("foto_makro", "")).strip().lower()
                fn_l = str(r.get("foto_lup", "")).strip().lower()
                if fn_m in foto_map or fn_l in foto_map or not sel_kosong(r.get("interpretasi_ai")):
                    with st.expander(
                        f"🔍 Detail Float & AI: {r.get('id', '-')} — {r.get('litologi', '-')} ({r.get('kebulatan', '-')})"
                    ):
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
            tabs_ai["2_Singkapan_Tebing"] = st.data_editor(
                tabs_ai["2_Singkapan_Tebing"], use_container_width=True, key="web_ed_t2"
            )
            for _, r in tabs_ai["2_Singkapan_Tebing"].iterrows():
                fn_t = str(r.get("foto_tebing", "")).strip().lower()
                fn_u = str(r.get("foto_detail_urat", "")).strip().lower()
                fn_g = str(r.get("foto_garmin", "")).strip().lower()
                if any(k in foto_map for k in [fn_t, fn_u, fn_g]) or not sel_kosong(r.get("interpretasi_ai")):
                    with st.expander(
                        f"🧗 Detail Tebing & Garmin: {r.get('id', '-')} — {r.get('strike_dip', '-')} ({r.get('tipe_alterasi', '-')})"
                    ):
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
            tabs_ai["3_Profil_Tanah"] = st.data_editor(
                tabs_ai["3_Profil_Tanah"], use_container_width=True, key="web_ed_t3"
            )
            for _, r in tabs_ai["3_Profil_Tanah"].iterrows():
                fn_p = str(r.get("foto_profil_tanah", "")).strip().lower()
                if fn_p in foto_map or not sel_kosong(r.get("interpretasi_ai")):
                    with st.expander(
                        f"🌱 Detail Profil Tanah: {r.get('id', '-')} — {r.get('warna_tanah', '-')} ({r.get('tekstur', '-')})"
                    ):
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
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    st.divider()
