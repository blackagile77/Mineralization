import streamlit as st
import numpy as np
import pandas as pd
from PIL import Image
import openpyxl
from pydantic import BaseModel, Field
import os, zipfile, io, base64, time, random, hashlib, re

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
    litologi: str = Field(description="Nama batuan atau mineralisasi spesifik, misal: Gossan Kuarsa Limonitik")
    kebulatan: str = Field(description="Pilih tepat satu: Angular, Sub-Angular, Sub-Rounded, atau Rounded")
    bobot: float = Field(description="Bobot kedekatan sumber: Angular=1.0, Sub-Angular=0.9, Sub-Rounded=0.6, Rounded=0.3")
    narasi_geologi: str = Field(description="1 paragraf singkat (maks 85 kata) analisis teknis tekstur sampel yang terlihat pada foto yang dilampirkan dan estimasi jarak sumber urat.")

class GarminScreenReadSchema(BaseModel):
    lat_desimal: float | None = Field(
        description="Latitude desimal derajat dari layar Garmin. WAJIB NEGATIF jika diawali huruf S (South/Lintang Selatan, misal S 01°23.456' -> -1.390933), POSITIF jika N (North, misal N 00°32.393' -> 0.539883). Null jika tidak ada."
    )
    lon_desimal: float | None = Field(
        description="Longitude desimal derajat dari layar Garmin (misal E 122°26.334' -> 122.4389). Null jika tidak ada."
    )
    azimuth_heading: int | None = Field(
        description="Angka derajat arah/heading/bearing (0-360) pada layar Garmin, null jika tidak terbaca."
    )

class TebingAutoFillSchema(BaseModel):
    litologi: str = Field(description="Jenis batuan induk singkapan, misal: Andesit Teralterasi")
    tipe_alterasi: str = Field(description="Tipe ubahan hidrotermal, misal: Silisifikasi - Argilik")
    estimasi_dip: int = Field(description="Sudut kemiringan (dip) bidang urat/perlapisan pada foto tebing (0-90 derajat)")
    narasi_geologi: str = Field(description="1 paragraf singkat (maks 85 kata) analisis teknis pola struktur/urat tebing, zonasi alterasi, dan pelapukan.")

class TanahAutoFillSchema(BaseModel):
    kedalaman_cm: int = Field(description="Estimasi ketebalan/kedalaman profil tanah dalam cm dari foto (gunakan 150 jika tanpa objek pembanding skala)")
    warna_tanah: str = Field(description="Warna visual beserta kode Munsell Soil Color terdekat, misal: Merah Kecokelatan (5YR 4/6)")
    tekstur: str = Field(description="Tekstur tanah & zona pelapukan, misal: Lempung Pasiran (Saprolit)")
    narasi_geologi: str = Field(description="1 paragraf singkat (maks 85 kata) analisis teknis horizon tanah, tekstur dominan, dan implikasi geoteknik/kupasan.")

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

def _buat_id_unik(df_existing, prefix="DLP", reserved_ids=None):
    """Mencegah duplikasi ID meskipun user pernah menghapus baris sebelumnya."""
    existing_ids = set(reserved_ids or [])
    if isinstance(df_existing, pd.DataFrame) and not df_existing.empty and "id" in df_existing.columns:
        existing_ids.update(str(x).strip().upper() for x in df_existing["id"].dropna() if not sel_kosong(x))
    nomor = max(len(existing_ids), 0) + 1
    # Mulai dari 1 agar rapi jika ada celah nomor di tengah
    kandidat = 1
    while f"{prefix}-{kandidat}".upper() in existing_ids:
        kandidat += 1
    return f"{prefix}-{kandidat}"

def _sanitasi_klaim_lup_palsu(teks, ada_foto_lup=True):
    """Menghapus klaim pengamatan lup 10x apabila foto_lup sebenarnya tidak dilampirkan."""
    if not teks or ada_foto_lup:
        return teks
    s = str(teks)
    s = re.sub(r"(?i)\bdan\s+(evaluasi\s+|pengamatan\s+)?(petrografi\s+)?lup\s*10x\b", "", s)
    s = re.sub(r"(?i)\b(pada\s+|melalui\s+)?(pengamatan\s+|petrografi\s+)?lup\s*10x\b", "pengamatan megaskopis permukaan", s)
    s = re.sub(r"\s{2,}", " ", s).strip()
    return s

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
            "   - Tab 1 (1_Data_Float): Isi id, lat, lon, serta nama file foto_makro & foto_lup (lup 10x, opsional).\n"
            "   - Tab 2 (2_Singkapan_Tebing): Isi id, foto_tebing, foto_detail_urat, dan foto_garmin (foto close-up layar GPS Garmin 76S).\n"
            "     *Tips Garmin 76S: Sejajarkan bodi Garmin dengan garis jurus (strike) tebing agar angka Heading/Bearing & koordinat terbaca AI.\n"
            "     *Jika lat & lon dikosongkan pada Tab 2, AI akan otomatis membaca koordinatnya dari foto_garmin (S = negatif, N = positif)!\n"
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

def ekspor_paket_tabs_ke_zip(tabs_dict, foto_map=None):
    """Membungkus Excel 3-Tab hasil AI beserta seluruh foto di foto_map ke dalam 1 arsip .zip."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("Data_Lapangan_Hasil_AI.xlsx", ekspor_paket_tabs_ke_excel(tabs_dict))
        if isinstance(foto_map, dict):
            for nama_file, item_foto in foto_map.items():
                if not isinstance(item_foto, dict):
                    continue
                img_bytes = item_foto.get("bytes")
                if isinstance(img_bytes, io.BytesIO):
                    img_bytes = img_bytes.getvalue()
                if img_bytes:
                    z.writestr(os.path.basename(nama_file), img_bytes)
    buf.seek(0)
    return buf.getvalue()

def kompres_gambar_ke_bytes(pil_img, max_size=None, quality=None):
    """Mengompresi gambar sesuai mode hemat token (768px/75%) atau standar (960px/85%)."""
    mode_hemat = True
    try:
        mode_hemat = st.session_state.get("ai_mode_hemat", True)
    except Exception:
        pass
    target_size = max_size or (768 if mode_hemat else 960)
    target_qual = quality or (75 if mode_hemat else 85)

    img = pil_img.convert("RGB").copy()
    img.thumbnail((target_size, target_size), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=target_qual, optimize=True)
    buf.seek(0)
    return Image.open(buf), buf

def ambil_daftar_api_key_gemini():
    raw_keys = ""
    try:
        if "GEMINI_API_KEYS" in st.secrets:
            raw_keys = str(st.secrets["GEMINI_API_KEYS"])
        elif "GEMINI_API_KEY" in st.secrets:
            raw_keys = str(st.secrets["GEMINI_API_KEY"])
    except Exception:
        pass
    if not raw_keys:
        raw_keys = os.environ.get("GEMINI_API_KEYS") or os.environ.get("GEMINI_API_KEY", "")
    return [k.strip() for k in raw_keys.replace("\n", ",").split(",") if k.strip()]

def ambil_api_key_gemini():
    keys = ambil_daftar_api_key_gemini()
    return keys[0] if keys else ""

def sel_kosong(val):
    if val is None:
        return True
    if isinstance(val, float) and np.isnan(val):
        return True
    s = str(val).strip().lower()
    return s in ("", "nan", "none", "null", "-")

def kolom_perlu_ai(val):
    """Mengecek apakah kolom masih kosong ATAU berisi pesan gagal/dilewati dari percobaan sebelumnya."""
    if sel_kosong(val):
        return True
    s = str(val).strip().lower()
    tanda_gagal = [
        "dilewati",
        "gagal",
        "503",
        "429",
        "404",
        "unavailable",
        "belum dipasang",
        "sibuk",
        "error",
        "timeout",
    ]
    return any(t in s for t in tanda_gagal)

def _narasi_sudah_valid(teks):
    """Mengecek apakah kolom interpretasi_ai sudah terisi hasil valid agar tidak membuang kuota API."""
    if sel_kosong(teks):
        return False
    s = str(teks).lower()
    tanda_gagal = ["dilewati", "gagal", "503", "429", "404", "unavailable", "belum dipasang", "tidak dilampirkan", "sibuk", "error", "timeout"]
    return not any(t in s for t in tanda_gagal)

def _buat_kunci_cache_vision(contents, schema_name=""):
    """Membuat hash MD5 dari prompt + foto + nama skema untuk mencegah pemanggilan API berulang."""
    hasher = hashlib.md5(schema_name.encode("utf-8"))
    for item in contents:
        if isinstance(item, str):
            hasher.update(item.encode("utf-8"))
        elif isinstance(item, Image.Image):
            buf = io.BytesIO()
            item.convert("RGB").save(buf, format="JPEG", quality=60)
            hasher.update(buf.getvalue())
    return hasher.hexdigest()

def panggil_gemini_vision_aman(client, contents, config, max_retries=3, bypass_cache=False):
    """
    Pemanggilan Gemini Vision Mode Hemat Token & Anti-503/404:
    - Cache lokal berbasis MD5 (0 token jika foto + prompt sudah pernah diproses, bisa di-bypass saat retry)
    - Kompresi otomatis gambar sesuai toggle Mode Hemat
    - Deteksi dinamis model Flash aktif dari API key + fallback model generasi terbaru (tanpa 2.0 yang deprecated)
    - Mematikan thinking_budget (0 token penalaran tersembunyi) & membatasi max_output_tokens
    - Retry otomatis (exponential backoff) saat error 503 / 429 / high demand
    """
    daftar_keys = ambil_daftar_api_key_gemini()
    if not daftar_keys:
        raise RuntimeError("GEMINI_API_KEY belum diatur di secrets.")

    mode_hemat = True
    try:
        mode_hemat = st.session_state.get("ai_mode_hemat", True)
        if "cache_respon_ai" not in st.session_state:
            st.session_state["cache_respon_ai"] = {}
    except Exception:
        pass

    max_sisi = 768 if mode_hemat else 1024
    kualitas_jpg = 75 if mode_hemat else 85
    contents_hemat = []
    for item in contents:
        if isinstance(item, Image.Image):
            img_kecil, _ = kompres_gambar_ke_bytes(item, max_size=max_sisi, quality=kualitas_jpg)
            contents_hemat.append(img_kecil)
        elif isinstance(item, str) and mode_hemat:
            contents_hemat.append(
                f"{item.strip()} (ATURAN HEMAT TOKEN: Jawab padat, langsung ke inti teknis, maksimal 85 kata)."
            )
        else:
            contents_hemat.append(item)

    schema_obj = getattr(config, "response_schema", None)
    schema_name = getattr(schema_obj, "__name__", str(schema_obj or ""))
    cache_key = _buat_kunci_cache_vision(contents_hemat, f"{mode_hemat}:{schema_name}")

    class _CachedResponse:
        def __init__(self, text):
            self.text = text

    if not bypass_cache:
        try:
            if cache_key in st.session_state.get("cache_respon_ai", {}):
                return _CachedResponse(st.session_state["cache_respon_ai"][cache_key])
        except Exception:
            pass

    max_out = 350 if mode_hemat else 650
    try:
        config_hemat = types.GenerateContentConfig(
            response_mime_type=getattr(config, "response_mime_type", "application/json"),
            response_schema=schema_obj,
            temperature=getattr(config, "temperature", 0.1),
            max_output_tokens=max_out,
            thinking_config=types.ThinkingConfig(thinking_budget=0),
        )
    except Exception:
        config_hemat = config

    if mode_hemat:
        model_standar = [
            "gemini-2.5-flash-lite",
            "gemini-2.5-flash",
            "gemini-3-flash-preview",
            "gemini-3.8-flash",
        ]
    else:
        model_standar = [
            "gemini-2.5-flash",
            "gemini-3-flash-preview",
            "gemini-3.8-flash",
            "gemini-2.5-flash-lite",
        ]

    error_terakhir = None
    for idx_key, api_key in enumerate(daftar_keys):
        klien_aktif = client if (idx_key == 0 and client is not None) else genai.Client(api_key=api_key)

        model_dinamis = []
        try:
            for m in klien_aktif.models.list():
                nama = getattr(m, "name", "").replace("models/", "")
                aksi = getattr(m, "supported_actions", []) or []
                if "gemini" in nama.lower() and "flash" in nama.lower() and ("generateContent" in aksi or not aksi):
                    if not any(x in nama.lower() for x in ["2.0", "1.5", "embedding", "imagen", "veo", "tts", "audio", "live"]):
                        model_dinamis.append(nama)
        except Exception:
            pass

        kandidat_model = list(dict.fromkeys(model_standar + model_dinamis))

        for nama_model in kandidat_model:
            for attempt in range(max_retries):
                try:
                    resp = klien_aktif.models.generate_content(
                        model=nama_model,
                        contents=contents_hemat,
                        config=config_hemat
                    )
                    if resp and getattr(resp, "text", None):
                        try:
                            st.session_state["cache_respon_ai"][cache_key] = resp.text
                        except Exception:
                            pass
                        return resp
                except Exception as e:
                    error_terakhir = e
                    err_str = str(e)
                    if any(kode in err_str for kode in ["503", "UNAVAILABLE", "429", "RESOURCE_EXHAUSTED", "high demand"]):
                        if attempt < max_retries - 1:
                            time.sleep((1.5 * (2 ** attempt)) + random.uniform(0.3, 1.0))
                            continue
                        break
                    if any(kode in err_str for kode in ["404", "NOT_FOUND", "400", "INVALID_ARGUMENT"]):
                        break
                    raise e

    raise RuntimeError(f"Semua model Gemini aktif sedang sibuk/limit. Detail: {error_terakhir}")


def _rapikan_id_dataframe(df, prefix_default):
    """Memastikan tidak ada ID kosong atau ID kembar pada satu tabel."""
    seen = set()
    for idx, row in df.iterrows():
        raw_id = str(row.get("id", "")).strip()
        if sel_kosong(raw_id) or raw_id.upper() in seen:
            id_baru = _buat_id_unik(df, prefix=prefix_default, reserved_ids=seen)
            df.at[idx, "id"] = id_baru
            seen.add(id_baru.upper())
        else:
            seen.add(raw_id.upper())
    return df


def jalankan_autofill_dan_vision_ai(
    data_tabs,
    foto_map,
    target_tab=None,
    target_idx=None,
    paksa_ulang=False,
    kembalikan_statistik=False
):
    """
    Menjalankan Auto-Fill Vision AI + Garmin 76S.
    - Jika target_tab & target_idx diisi: hanya memproses ulang 1 baris spesifik tersebut (untuk tombol Try Ulang per baris).
    - Jika paksa_ulang=True: memproses ulang seluruh baris meskipun sebelumnya sudah terisi.
    - Jika default (paksa_ulang=False): hanya memproses baris yang masih kosong atau sebelumnya gagal/dilewati.
    """
    daftar_keys = ambil_daftar_api_key_gemini()
    client = genai.Client(api_key=daftar_keys[0]) if (HAS_GENAI and daftar_keys) else None

    bobot_map = {"Angular": 1.0, "Sub-Angular": 0.9, "Sub-Rounded": 0.6, "Rounded": 0.3}
    target_tabs = ["1_Data_Float", "2_Singkapan_Tebing", "3_Profil_Tanah"]
    total_rows = sum(len(data_tabs[t]) for t in target_tabs if t in data_tabs and not data_tabs[t].empty)
    if total_rows == 0:
        return (data_tabs, 0, 0) if kembalikan_statistik else data_tabs

    progress = st.progress(0, text="Memproses Auto-Fill AI & pembacaan layar Garmin 76S...")
    done = 0
    jml_sukses = 0
    jml_gagal = 0
    bypass_cache = paksa_ulang or (target_idx is not None)

    # --- TAB 1: DATA FLOAT & LUP 10X ---
    if "1_Data_Float" in data_tabs and not data_tabs["1_Data_Float"].empty and (target_tab in (None, "1_Data_Float")):
        df1 = data_tabs["1_Data_Float"].copy()
        df1.columns = [str(c).strip().lower() for c in df1.columns]
        for col_req in ["id", "klaster", "lat", "lon", "litologi", "kebulatan", "bobot", "foto_makro", "foto_lup", "interpretasi_ai"]:
            if col_req not in df1.columns:
                df1[col_req] = None
        df1 = _rapikan_id_dataframe(df1, "FLT")

        for idx, row in df1.iterrows():
            if target_idx is not None and idx != target_idx:
                done += 1
                continue

            is_baris_target = paksa_ulang or (target_idx is not None and idx == target_idx)
            if not is_baris_target and _narasi_sudah_valid(row.get("interpretasi_ai")) and not sel_kosong(row.get("litologi")):
                done += 1
                continue

            progress.progress(min(done / max(total_rows, 1), 1.0), text=f"AI menganalisis Float {df1.at[idx, 'id']}...")

            imgs = []
            ada_foto_makro, ada_foto_lup = False, False

            fn_makro = str(row.get("foto_makro", "")).strip().lower()
            if fn_makro in foto_map:
                imgs.append(foto_map[fn_makro]["pil"])
                ada_foto_makro = True

            fn_lup = str(row.get("foto_lup", "")).strip().lower()
            if fn_lup in foto_map:
                imgs.append(foto_map[fn_lup]["pil"])
                ada_foto_lup = True

            if imgs and client is not None:
                try:
                    lit_ada = not sel_kosong(row["litologi"]) and str(row["litologi"]).strip() != "Sampel Float Lapangan"
                    catatan_user = f"Catatan awal user: {row['litologi']}" if lit_ada else "User tidak mengetahui jenis batuan maupun kebulatannya."

                    if ada_foto_makro and ada_foto_lup:
                        konteks_foto = "foto makro sampel float dan foto pembesaran lup 10x"
                        instruksi_lup = "analisis tekstur makro, mineral pada pengamatan lup 10x, dan estimasi jarak sumber urat."
                    elif ada_foto_makro:
                        konteks_foto = "foto makro sampel float saja (TANPA foto lup 10x)"
                        instruksi_lup = (
                            "analisis tekstur megaskopis permukaan sampel dan estimasi jarak sumber urat. "
                            "DILARANG menyebut pengamatan lup 10x atau mikroskop karena foto lup tidak dilampirkan."
                        )
                    else:
                        konteks_foto = "foto pembesaran lup 10x sampel float"
                        instruksi_lup = "analisis mineral pada pengamatan lup 10x dan estimasi jarak sumber urat."

                    prompt = (
                        f"Ahli geologi eksplorasi emas. Analisis {konteks_foto} untuk titik {df1.at[idx, 'id']}. "
                        f"{catatan_user} Identifikasi nama litologi standar, tingkat kebulatan fragmen (Angular, Sub-Angular, Sub-Rounded, Rounded), "
                        f"bobot kedekatan sumber (0.3-1.0), serta narasi geologi 1 paragraf singkat berisi {instruksi_lup}"
                    )
                    res = panggil_gemini_vision_aman(
                        client=client,
                        contents=[prompt] + imgs,
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json",
                            response_schema=FloatAutoFillSchema,
                            temperature=0.1
                        ),
                        bypass_cache=bypass_cache
                    )
                    parsed = FloatAutoFillSchema.model_validate_json(res.text)
                    keb_std = standarisasi_kebulatan(parsed.kebulatan, parsed.litologi)
                    if is_baris_target or sel_kosong(row["litologi"]) or str(row["litologi"]).strip() == "Sampel Float Lapangan":
                        df1.at[idx, "litologi"] = f"{parsed.litologi} (AI)"
                    if is_baris_target or sel_kosong(row["kebulatan"]):
                        df1.at[idx, "kebulatan"] = keb_std
                    if is_baris_target or sel_kosong(row["bobot"]):
                        df1.at[idx, "bobot"] = bobot_map.get(keb_std, parsed.bobot)
                    df1.at[idx, "interpretasi_ai"] = _sanitasi_klaim_lup_palsu(parsed.narasi_geologi, ada_foto_lup=ada_foto_lup)
                    jml_sukses += 1
                except Exception as e:
                    if sel_kosong(row["litologi"]):
                        df1.at[idx, "litologi"] = "Sampel Float Lapangan"
                    if sel_kosong(row["kebulatan"]):
                        df1.at[idx, "kebulatan"] = "Sub-Angular"
                    if sel_kosong(row["bobot"]):
                        df1.at[idx, "bobot"] = 0.85
                    df1.at[idx, "interpretasi_ai"] = f"Foto terlampir (Auto-Fill AI dilewati: {str(e)[:250]})."
                    jml_gagal += 1
            else:
                if sel_kosong(row["litologi"]):
                    df1.at[idx, "litologi"] = "Sampel Float Lapangan"
                if sel_kosong(row["kebulatan"]):
                    df1.at[idx, "kebulatan"] = standarisasi_kebulatan(None, str(df1.at[idx, "litologi"]))
                if sel_kosong(row["bobot"]):
                    df1.at[idx, "bobot"] = bobot_map.get(df1.at[idx, "kebulatan"], 0.85)
                if imgs:
                    df1.at[idx, "interpretasi_ai"] = "Foto terlampir (GEMINI_API_KEY belum dipasang di secrets)."
                    jml_gagal += 1
                else:
                    df1.at[idx, "interpretasi_ai"] = "Dokumentasi foto tidak dilampirkan; menggunakan data pengamatan tabel."
                    jml_sukses += 1
            done += 1
        data_tabs["1_Data_Float"] = df1

    # --- TAB 2: SINGKAPAN TEBING + FOTO GARMIN 76S ---
    if "2_Singkapan_Tebing" in data_tabs and not data_tabs["2_Singkapan_Tebing"].empty and (target_tab in (None, "2_Singkapan_Tebing")):
        df2 = data_tabs["2_Singkapan_Tebing"].copy()
        df2.columns = [str(c).strip().lower() for c in df2.columns]
        for col_req in ["id", "lat", "lon", "strike_dip", "litologi", "tipe_alterasi", "foto_tebing", "foto_detail_urat", "foto_garmin", "interpretasi_ai"]:
            if col_req not in df2.columns:
                df2[col_req] = None
        df2 = _rapikan_id_dataframe(df2, "TBG")

        for idx, row in df2.iterrows():
            if target_idx is not None and idx != target_idx:
                done += 1
                continue

            is_baris_target = paksa_ulang or (target_idx is not None and idx == target_idx)
            if not is_baris_target and _narasi_sudah_valid(row.get("interpretasi_ai")) and not sel_kosong(row.get("lat")) and not sel_kosong(row.get("lon")):
                done += 1
                continue

            progress.progress(min(done / max(total_rows, 1), 1.0), text=f"AI membaca Tebing & Garmin 76S {df2.at[idx, 'id']}...")

            azimuth_garmin = None
            teks_sumber_gps = ""
            garmin_gagal = False

            fn_gps = str(row.get("foto_garmin", "")).strip().lower()
            perlu_baca_garmin = (
                fn_gps in foto_map
                and client is not None
                and (is_baris_target or sel_kosong(row["lat"]) or sel_kosong(row["lon"]) or sel_kosong(row["strike_dip"]))
            )
            if perlu_baca_garmin:
                try:
                    res_gps = panggil_gemini_vision_aman(
                        client=client,
                        contents=[
                            "Baca layar GPS Garmin 76S ini. Ekstrak Latitude & Longitude dalam derajat desimal (PENTING: tanda NEGATIF wajib untuk huruf S / Lintang Selatan, tanda POSITIF untuk huruf N / Lintang Utara) serta angka derajat Heading/Bearing/Kompas (0-360) jika tampil di layar.",
                            foto_map[fn_gps]["pil"]
                        ],
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json",
                            response_schema=GarminScreenReadSchema,
                            temperature=0.0
                        ),
                        bypass_cache=bypass_cache
                    )
                    gps_data = GarminScreenReadSchema.model_validate_json(res_gps.text)
                    if (is_baris_target or sel_kosong(row["lat"])) and gps_data.lat_desimal is not None:
                        df2.at[idx, "lat"] = round(gps_data.lat_desimal, 6)
                    if (is_baris_target or sel_kosong(row["lon"])) and gps_data.lon_desimal is not None:
                        df2.at[idx, "lon"] = round(gps_data.lon_desimal, 6)
                    if gps_data.azimuth_heading is not None:
                        azimuth_garmin = gps_data.azimuth_heading
                        teks_sumber_gps = f" (Azimuth Garmin 76S: {azimuth_garmin}°)"
                except Exception:
                    garmin_gagal = True

            imgs_tbg = []
            for c_img in ["foto_tebing", "foto_detail_urat"]:
                fn = str(row.get(c_img, "")).strip().lower()
                if fn in foto_map:
                    imgs_tbg.append(foto_map[fn]["pil"])

            if imgs_tbg and client is not None:
                try:
                    prompt_tbg = (
                        f"Ahli geologi struktur dan alterasi. Analisis foto singkapan tebing dan detail urat pada titik {df2.at[idx, 'id']}. "
                        f"Identifikasi jenis litologi batuan induk, tipe alterasi hidrotermal, estimasi kemiringan (dip 0-90 derajat) bidang urat/rekahan di foto, "
                        f"serta susun 1 paragraf narasi geologi teknis singkat."
                    )
                    res_tbg = panggil_gemini_vision_aman(
                        client=client,
                        contents=[prompt_tbg] + imgs_tbg,
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json",
                            response_schema=TebingAutoFillSchema,
                            temperature=0.1
                        ),
                        bypass_cache=bypass_cache
                    )
                    tbg_data = TebingAutoFillSchema.model_validate_json(res_tbg.text)
                    if is_baris_target or sel_kosong(row["litologi"]) or str(row["litologi"]).strip() == "Batuan Singkapan Tebing":
                        df2.at[idx, "litologi"] = f"{tbg_data.litologi} (AI)"
                    if is_baris_target or sel_kosong(row["tipe_alterasi"]) or str(row["tipe_alterasi"]).strip() == "Alterasi Hidrotermal":
                        df2.at[idx, "tipe_alterasi"] = f"{tbg_data.tipe_alterasi} (AI)"
                    if is_baris_target or sel_kosong(row["strike_dip"]):
                        if azimuth_garmin is not None:
                            df2.at[idx, "strike_dip"] = f"N {azimuth_garmin}° E / {tbg_data.estimasi_dip}° (Garmin+AI)"
                        else:
                            df2.at[idx, "strike_dip"] = f"N 145° E / {tbg_data.estimasi_dip}° (Est. AI)"
                    df2.at[idx, "interpretasi_ai"] = tbg_data.narasi_geologi + teks_sumber_gps
                    if garmin_gagal and (sel_kosong(df2.at[idx, "lat"]) or sel_kosong(df2.at[idx, "lon"])):
                        df2.at[idx, "interpretasi_ai"] += " (Koordinat Garmin belum terbaca — klik Coba Ulang AI)."
                        jml_gagal += 1
                    else:
                        jml_sukses += 1
                except Exception as e:
                    if sel_kosong(row["litologi"]):
                        df2.at[idx, "litologi"] = "Batuan Singkapan Tebing"
                    if sel_kosong(row["tipe_alterasi"]):
                        df2.at[idx, "tipe_alterasi"] = "Alterasi Hidrotermal"
                    if sel_kosong(row["strike_dip"]):
                        df2.at[idx, "strike_dip"] = f"N {azimuth_garmin}° E / 60°" if azimuth_garmin else "-"
                    df2.at[idx, "interpretasi_ai"] = f"Foto terlampir (Auto-Fill AI dilewati: {str(e)[:250]})."
                    jml_gagal += 1
            else:
                if sel_kosong(row["litologi"]):
                    df2.at[idx, "litologi"] = "Batuan Singkapan Tebing"
                if sel_kosong(row["tipe_alterasi"]):
                    df2.at[idx, "tipe_alterasi"] = "Alterasi Hidrotermal"
                if sel_kosong(row["strike_dip"]):
                    df2.at[idx, "strike_dip"] = f"N {azimuth_garmin}° E / -" if azimuth_garmin else "-"
                if fn_gps in foto_map and client is not None and not garmin_gagal:
                    df2.at[idx, "interpretasi_ai"] = f"Koordinat Garmin 76S berhasil dibaca{teks_sumber_gps}."
                    jml_sukses += 1
                elif imgs_tbg or fn_gps in foto_map:
                    df2.at[idx, "interpretasi_ai"] = "Foto terlampir (Auto-Fill AI dilewati / API Key belum dipasang)."
                    jml_gagal += 1
                else:
                    df2.at[idx, "interpretasi_ai"] = "Dokumentasi foto tebing tidak dilampirkan."
                    jml_sukses += 1
            done += 1
        data_tabs["2_Singkapan_Tebing"] = df2

    # --- TAB 3: PROFIL TANAH (AUTO MUNSELL, TEKSTUR & KEDALAMAN) ---
    if "3_Profil_Tanah" in data_tabs and not data_tabs["3_Profil_Tanah"].empty and (target_tab in (None, "3_Profil_Tanah")):
        df3 = data_tabs["3_Profil_Tanah"].copy()
        df3.columns = [str(c).strip().lower() for c in df3.columns]
        for col_req in ["id", "lat", "lon", "kedalaman_cm", "warna_tanah", "tekstur", "foto_profil_tanah", "interpretasi_ai"]:
            if col_req not in df3.columns:
                df3[col_req] = None
        df3 = _rapikan_id_dataframe(df3, "TNH")

        for idx, row in df3.iterrows():
            if target_idx is not None and idx != target_idx:
                done += 1
                continue

            is_baris_target = paksa_ulang or (target_idx is not None and idx == target_idx)
            if not is_baris_target and _narasi_sudah_valid(row.get("interpretasi_ai")) and not sel_kosong(row.get("warna_tanah")):
                done += 1
                continue

            progress.progress(min(done / max(total_rows, 1), 1.0), text=f"AI menganalisis Profil Tanah {df3.at[idx, 'id']}...")

            fn_tnh = str(row.get("foto_profil_tanah", "")).strip().lower()
            if fn_tnh in foto_map and client is not None:
                try:
                    warna_ada = not sel_kosong(row["warna_tanah"]) and str(row["warna_tanah"]).strip() != "Cokelat Kemerahan"
                    petunjuk_warna = f"Pengamatan warna mata user: {row['warna_tanah']}." if warna_ada else "User tidak mengetahui kode warna tanah."
                    prompt_tnh = (
                        f"Ahli pedologi dan geoteknik tambang. Analisis foto profil singkapan tanah pada titik {df3.at[idx, 'id']}. "
                        f"{petunjuk_warna} Tentukan estimasi kedalaman profil dalam cm, konversi warna dominan ke padanan Kode Munsell Soil Color terdekat, "
                        f"klasifikasikan tekstur/zona lapukan (misal Lempung Pasiran / Saprolit), serta susun 1 paragraf narasi teknis singkat."
                    )
                    res_tnh = panggil_gemini_vision_aman(
                        client=client,
                        contents=[prompt_tnh, foto_map[fn_tnh]["pil"]],
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json",
                            response_schema=TanahAutoFillSchema,
                            temperature=0.1
                        ),
                        bypass_cache=bypass_cache
                    )
                    tnh_data = TanahAutoFillSchema.model_validate_json(res_tnh.text)
                    if is_baris_target or sel_kosong(row["kedalaman_cm"]):
                        df3.at[idx, "kedalaman_cm"] = tnh_data.kedalaman_cm
                    if is_baris_target or sel_kosong(row["warna_tanah"]) or str(row["warna_tanah"]).strip() == "Cokelat Kemerahan":
                        df3.at[idx, "warna_tanah"] = f"{tnh_data.warna_tanah} (AI)"
                    if is_baris_target or sel_kosong(row["tekstur"]) or str(row["tekstur"]).strip() == "Lempung Pasiran (Saprolit)":
                        df3.at[idx, "tekstur"] = f"{tnh_data.tekstur} (AI)"
                    df3.at[idx, "interpretasi_ai"] = tnh_data.narasi_geologi
                    jml_sukses += 1
                except Exception as e:
                    if sel_kosong(row["kedalaman_cm"]):
                        df3.at[idx, "kedalaman_cm"] = 150
                    if sel_kosong(row["warna_tanah"]):
                        df3.at[idx, "warna_tanah"] = "Cokelat Kemerahan"
                    if sel_kosong(row["tekstur"]):
                        df3.at[idx, "tekstur"] = "Lempung Pasiran (Saprolit)"
                    df3.at[idx, "interpretasi_ai"] = f"Foto terlampir (Auto-Fill AI dilewati: {str(e)[:250]})."
                    jml_gagal += 1
            else:
                if sel_kosong(row["kedalaman_cm"]):
                    df3.at[idx, "kedalaman_cm"] = 150
                if sel_kosong(row["warna_tanah"]):
                    df3.at[idx, "warna_tanah"] = "Cokelat Kemerahan"
                if sel_kosong(row["tekstur"]):
                    df3.at[idx, "tekstur"] = "Lempung Pasiran (Saprolit)"
                if fn_tnh in foto_map:
                    df3.at[idx, "interpretasi_ai"] = "Foto terlampir (GEMINI_API_KEY belum dipasang di secrets)."
                    jml_gagal += 1
                else:
                    df3.at[idx, "interpretasi_ai"] = "Dokumentasi foto profil tanah tidak dilampirkan."
                    jml_sukses += 1
            done += 1
        data_tabs["3_Profil_Tanah"] = df3

    progress.empty()
    if kembalikan_statistik:
        return data_tabs, jml_sukses, jml_gagal
    return data_tabs


def proses_ulang_ai_paket_tabs(tabs_dict, foto_map, target_tab=None, target_idx=None, paksa_semua=False):
    """
    Wrapper publik untuk tombol 'Generate Ulang AI' & 'Coba Ulang AI' di app.py.
    Memproses ulang data & foto yang sudah tersimpan di st.session_state tanpa perlu input ulang.
    """
    return jalankan_autofill_dan_vision_ai(
        data_tabs=tabs_dict,
        foto_map=foto_map,
        target_tab=target_tab,
        target_idx=target_idx,
        paksa_ulang=paksa_semua,
        kembalikan_statistik=True,
    )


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

# ==============================================================================
# INPUT FORM LANGSUNG DI WEB (SIMPAN DULU KE SESSION STATE SEBELUM PROSES AI)
# ==============================================================================
def _simpan_upload_ke_session_map(uploaded_file, kode_id, suffix_nama):
    if uploaded_file is None:
        return ""
    if "paket_foto_map" not in st.session_state or not isinstance(st.session_state["paket_foto_map"], dict):
        st.session_state["paket_foto_map"] = {}
    nama_file = f"{kode_id}_{suffix_nama}.jpg".lower()
    raw_img = Image.open(uploaded_file)
    img_resized, img_buf = kompres_gambar_ke_bytes(raw_img)
    st.session_state["paket_foto_map"][nama_file] = {"pil": img_resized, "bytes": img_buf}
    return nama_file


def render_form_input_lapangan_web():
    """
    Merender komponen Form Input Satuan di Web (Float, Singkapan Tebing + Garmin 76S, Profil Tanah).
    Koordinat dan foto langsung disimpan ke st.session_state sebelum AI dipanggil, sehingga
    jika AI gagal/503/429 pengguna tidak perlu menginput ulang koordinat maupun mengunggah ulang foto.
    """
    if "paket_data_tabs" not in st.session_state or not isinstance(st.session_state["paket_data_tabs"], dict):
        st.session_state["paket_data_tabs"] = {
            "1_Data_Float": pd.DataFrame(),
            "2_Singkapan_Tebing": pd.DataFrame(),
            "3_Profil_Tanah": pd.DataFrame()
        }
    if "paket_foto_map" not in st.session_state or not isinstance(st.session_state["paket_foto_map"], dict):
        st.session_state["paket_foto_map"] = {}

    tabs_aktif = st.session_state["paket_data_tabs"]

    st.subheader("📝 Input Data Lapangan Satu per Satu (Form Web + Vision AI)")
    st.caption("Koordinat & foto langsung tersimpan ke memori sesi begitu tombol diklik. Jika AI gagal/sibuk, klik tombol Generate Ulang AI di panel bawah tanpa perlu mengisi form atau upload foto ulang.")

    tab_f1, tab_f2, tab_f3 = st.tabs([
        "➕ Tambah Float & Lup 10x",
        "➕ Tambah Singkapan Tebing & Garmin 76S",
        "➕ Tambah Profil Tanah (Munsell)"
    ])

    # --- FORM TAB 1: FLOAT ---
    with tab_f1:
        default_id_flt = _buat_id_unik(tabs_aktif.get("1_Data_Float"), "DLP")
        with st.form("form_web_float", clear_on_submit=True):
            c1, c2, c3, c4 = st.columns([1, 1.2, 1, 1])
            id_flt = c1.text_input("ID Titik Float *", value=default_id_flt)
            klaster_flt = c2.text_input("Klaster / Sungai", value="Klaster 1")
            lat_flt = c3.number_input("Latitude (Desimal) *", value=0.540902, format="%.6f")
            lon_flt = c4.number_input("Longitude (Desimal) *", value=122.441890, format="%.6f")

            catatan_flt = st.text_input("Catatan Awal Litologi (Opsional — kosongkan agar diisi AI)", placeholder="Contoh: Kuarsa berkarat / gossan")
            cf1, cf2 = st.columns(2)
            foto_makro = cf1.file_uploader("📸 Foto Makro Sampel Float", type=["jpg", "jpeg", "png"], key="up_flt_makro")
            foto_lup = cf2.file_uploader("🔬 Foto Lup 10x (Opsional)", type=["jpg", "jpeg", "png"], key="up_flt_lup")

            submit_flt = st.form_submit_button("🤖 Simpan, Analisis AI & Tambahkan Titik Float", type="primary", use_container_width=True)

        if submit_flt:
            if not id_flt.strip():
                st.warning("ID Titik Float wajib diisi.")
            else:
                df_lama = tabs_aktif.get("1_Data_Float", pd.DataFrame())
                kode = id_flt.strip()
                if not df_lama.empty and "id" in df_lama.columns and kode.upper() in {str(x).strip().upper() for x in df_lama["id"].dropna()}:
                    kode = _buat_id_unik(df_lama, "DLP")
                fn_makro = _simpan_upload_ke_session_map(foto_makro, kode, "makro")
                fn_lup = _simpan_upload_ke_session_map(foto_lup, kode, "lup")

                idx_baru = len(df_lama)
                df_baris = pd.DataFrame([{
                    "id": kode,
                    "klaster": klaster_flt.strip() if klaster_flt.strip() else "Klaster 1",
                    "lat": float(lat_flt),
                    "lon": float(lon_flt),
                    "litologi": catatan_flt.strip() if catatan_flt.strip() else None,
                    "kebulatan": None,
                    "bobot": None,
                    "foto_makro": fn_makro,
                    "foto_lup": fn_lup,
                    "interpretasi_ai": None
                }])
                # Simpan dulu ke session_state sebelum memanggil AI
                tabs_gabung = dict(st.session_state["paket_data_tabs"])
                tabs_gabung["1_Data_Float"] = pd.concat([df_lama, df_baris], ignore_index=True)
                st.session_state["paket_data_tabs"] = tabs_gabung
                st.session_state.pop("docx_bytes_siap", None)

                tabs_hasil, _, jml_gagal = jalankan_autofill_dan_vision_ai(
                    tabs_gabung,
                    st.session_state["paket_foto_map"],
                    target_tab="1_Data_Float",
                    target_idx=idx_baru,
                    kembalikan_statistik=True
                )
                st.session_state["paket_data_tabs"] = tabs_hasil
                if jml_gagal > 0:
                    st.warning(f"⚠️ Titik **{kode}** & foto sudah tersimpan, tetapi AI dilewati/gagal. Klik **Generate Ulang AI** di panel bawah.")
                else:
                    st.success(f"✅ Titik **{kode}** berhasil dianalisis AI dan ditambahkan ke tabel!")
                st.rerun()

    # --- FORM TAB 2: SINGKAPAN TEBING & GARMIN 76S ---
    with tab_f2:
        default_id_tbg = _buat_id_unik(tabs_aktif.get("2_Singkapan_Tebing"), "TBG")
        with st.form("form_web_tebing", clear_on_submit=True):
            c1, c2, c3 = st.columns([1, 1, 1])
            id_tbg = c1.text_input("ID Singkapan Tebing *", value=default_id_tbg)
            lat_tbg = c2.text_input("Latitude (Kosongkan jika upload foto Garmin)", value="")
            lon_tbg = c3.text_input("Longitude (Kosongkan jika upload foto Garmin)", value="")

            catatan_tbg = st.text_input("Catatan Awal Batuan/Urat (Opsional — kosongkan agar diisi AI)", placeholder="Contoh: Urat kuarsa pada andesit teralterasi")
            ct1, ct2, ct3 = st.columns(3)
            foto_tebing = ct1.file_uploader("📸 Foto Singkapan Tebing", type=["jpg", "jpeg", "png"], key="up_tbg_main")
            foto_urat = ct2.file_uploader("🔍 Foto Detail Urat (Opsional)", type=["jpg", "jpeg", "png"], key="up_tbg_urat")
            foto_garmin = ct3.file_uploader("📟 Foto Layar GPS Garmin 76S", type=["jpg", "jpeg", "png"], key="up_tbg_garmin")

            submit_tbg = st.form_submit_button("🤖 Simpan, Baca Garmin + Analisis AI & Tambahkan Tebing", type="primary", use_container_width=True)

        if submit_tbg:
            if not id_tbg.strip():
                st.warning("ID Singkapan Tebing wajib diisi.")
            else:
                df_lama = tabs_aktif.get("2_Singkapan_Tebing", pd.DataFrame())
                kode = id_tbg.strip()
                if not df_lama.empty and "id" in df_lama.columns and kode.upper() in {str(x).strip().upper() for x in df_lama["id"].dropna()}:
                    kode = _buat_id_unik(df_lama, "TBG")
                fn_tebing = _simpan_upload_ke_session_map(foto_tebing, kode, "tebing")
                fn_urat = _simpan_upload_ke_session_map(foto_urat, kode, "urat")
                fn_garmin = _simpan_upload_ke_session_map(foto_garmin, kode, "garmin")

                val_lat = float(lat_tbg) if lat_tbg.strip() else None
                val_lon = float(lon_tbg) if lon_tbg.strip() else None
                idx_baru = len(df_lama)
                df_baris = pd.DataFrame([{
                    "id": kode,
                    "lat": val_lat,
                    "lon": val_lon,
                    "strike_dip": None,
                    "litologi": catatan_tbg.strip() if catatan_tbg.strip() else None,
                    "tipe_alterasi": None,
                    "foto_tebing": fn_tebing,
                    "foto_detail_urat": fn_urat,
                    "foto_garmin": fn_garmin,
                    "interpretasi_ai": None
                }])
                # Simpan dulu ke session_state sebelum memanggil AI
                tabs_gabung = dict(st.session_state["paket_data_tabs"])
                tabs_gabung["2_Singkapan_Tebing"] = pd.concat([df_lama, df_baris], ignore_index=True)
                st.session_state["paket_data_tabs"] = tabs_gabung
                st.session_state.pop("docx_bytes_siap", None)

                tabs_hasil, _, jml_gagal = jalankan_autofill_dan_vision_ai(
                    tabs_gabung,
                    st.session_state["paket_foto_map"],
                    target_tab="2_Singkapan_Tebing",
                    target_idx=idx_baru,
                    kembalikan_statistik=True
                )
                st.session_state["paket_data_tabs"] = tabs_hasil
                if jml_gagal > 0:
                    st.warning(f"⚠️ Singkapan **{kode}** & foto sudah tersimpan, tetapi AI/Garmin dilewati/gagal. Klik **Generate Ulang AI** di panel bawah.")
                else:
                    st.success(f"✅ Singkapan **{kode}** berhasil diproses AI & Garmin 76S!")
                st.rerun()

    # --- FORM TAB 3: PROFIL TANAH ---
    with tab_f3:
        default_id_tnh = _buat_id_unik(tabs_aktif.get("3_Profil_Tanah"), "TNH")
        with st.form("form_web_tanah", clear_on_submit=True):
            c1, c2, c3 = st.columns([1, 1, 1])
            id_tnh = c1.text_input("ID Profil Tanah *", value=default_id_tnh)
            lat_tnh = c2.number_input("Latitude (Desimal) *", value=0.540100, format="%.6f")
            lon_tnh = c3.number_input("Longitude (Desimal) *", value=122.440200, format="%.6f")

            catatan_tnh = st.text_input("Pengamatan Warna Tanah (Opsional — kosongkan agar AI hitung kode Munsell)", placeholder="Contoh: Merah kecokelatan")
            foto_tanah = st.file_uploader("📸 Foto Profil Tanah / Singkapan Lapukan", type=["jpg", "jpeg", "png"], key="up_tnh_main")

            submit_tnh = st.form_submit_button("🤖 Simpan, Hitung Munsell + Analisis AI & Tambahkan Tanah", type="primary", use_container_width=True)

        if submit_tnh:
            if not id_tnh.strip():
                st.warning("ID Profil Tanah wajib diisi.")
            else:
                df_lama = tabs_aktif.get("3_Profil_Tanah", pd.DataFrame())
                kode = id_tnh.strip()
                if not df_lama.empty and "id" in df_lama.columns and kode.upper() in {str(x).strip().upper() for x in df_lama["id"].dropna()}:
                    kode = _buat_id_unik(df_lama, "TNH")
                fn_tanah = _simpan_upload_ke_session_map(foto_tanah, kode, "profil")

                idx_baru = len(df_lama)
                df_baris = pd.DataFrame([{
                    "id": kode,
                    "lat": float(lat_tnh),
                    "lon": float(lon_tnh),
                    "kedalaman_cm": None,
                    "warna_tanah": catatan_tnh.strip() if catatan_tnh.strip() else None,
                    "tekstur": None,
                    "foto_profil_tanah": fn_tanah,
                    "interpretasi_ai": None
                }])
                # Simpan dulu ke session_state sebelum memanggil AI
                tabs_gabung = dict(st.session_state["paket_data_tabs"])
                tabs_gabung["3_Profil_Tanah"] = pd.concat([df_lama, df_baris], ignore_index=True)
                st.session_state["paket_data_tabs"] = tabs_gabung
                st.session_state.pop("docx_bytes_siap", None)

                tabs_hasil, _, jml_gagal = jalankan_autofill_dan_vision_ai(
                    tabs_gabung,
                    st.session_state["paket_foto_map"],
                    target_tab="3_Profil_Tanah",
                    target_idx=idx_baru,
                    kembalikan_statistik=True
                )
                st.session_state["paket_data_tabs"] = tabs_hasil
                if jml_gagal > 0:
                    st.warning(f"⚠️ Profil Tanah **{kode}** & foto sudah tersimpan, tetapi AI dilewati/gagal. Klik **Generate Ulang AI** di panel bawah.")
                else:
                    st.success(f"✅ Profil Tanah **{kode}** berhasil dianalisis AI!")
                st.rerun()
