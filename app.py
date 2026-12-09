import io
import json
import random
import time
from datetime import date, datetime, timedelta

import gspread
import pandas as pd
import plotly.express as px
import requests
import streamlit as st
from fpdf import FPDF
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload

# ==========================================
# KONFIGURASI HALAMAN & GAYA VISUAL
# ==========================================
st.set_page_config(
    page_title="Laporan Keuangan OSIS SMP N 56 Bandung",
    page_icon="💰",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .kpi-card {
        background: linear-gradient(135deg, #ffffff 0%, #f8fafc 100%);
        border: 1px solid #e2e8f0;
        border-left: 5px solid #2563eb;
        border-radius: 12px;
        padding: 16px 18px;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04);
        margin-bottom: 10px;
    }
    .kpi-card.masuk { border-left-color: #16a34a; }
    .kpi-card.keluar { border-left-color: #dc2626; }
    .kpi-card.saldo { border-left-color: #0f172a; }
    .kpi-title {
        font-size: 0.82rem;
        color: #64748b;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.04em;
    }
    .kpi-value {
        font-size: 1.45rem;
        font-weight: 700;
        color: #0f172a;
        margin-top: 4px;
    }
    .badge-masuk {
        background-color: #dcfce7;
        color: #166534;
        padding: 3px 10px;
        border-radius: 999px;
        font-weight: 600;
        font-size: 0.8rem;
    }
    .badge-keluar {
        background-color: #fee2e2;
        color: #991b1b;
        padding: 3px 10px;
        border-radius: 999px;
        font-weight: 600;
        font-size: 0.8rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def format_rp(nilai) -> str:
    try:
        val = float(nilai or 0)
    except (ValueError, TypeError):
        val = 0.0
    return f"Rp {val:,.0f}".replace(",", ".")


def parse_nominal(nilai) -> float:
    if nilai is None or nilai == "":
        return 0.0
    if isinstance(nilai, (int, float)):
        return float(nilai)
    s = str(nilai).replace("Rp", "").replace("rp", "").strip()
    # Tangani format ribuan titik atau koma
    if "." in s and "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif "." in s:
        parts = s.split(".")
        if len(parts[-1]) == 3:
            s = s.replace(".", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts[-1]) == 3:
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


# ==========================================
# KONEKSI GOOGLE SHEETS & GOOGLE DRIVE
# ==========================================
DEFAULT_KEGIATAN_ID = "KGT-0001"
DEFAULT_KEGIATAN_NAMA = "Kas OSIS 2026"
MASTER_COLS = [
    "No_Transaksi",
    "Tanggal",
    "Jenis",
    "Keterangan_Utama",
    "Nominal_Total",
    "Ref_Transaksi",
    "Link_Foto_Utama",
    "ID_Kegiatan",
]
KEGIATAN_COLS = ["ID_Kegiatan", "Nama_Kegiatan", "Tanggal", "Saldo_Awal", "Keterangan"]

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]


@st.cache_resource
def get_google_clients():
    sa_info = st.secrets["gcp_service_account"]
    if isinstance(sa_info, str):
        sa_info = json.loads(sa_info)
    else:
        sa_info = dict(sa_info)
    creds = service_account.Credentials.from_service_account_info(sa_info, scopes=SCOPES)
    gc = gspread.authorize(creds)
    drive_service = build("drive", "v3", credentials=creds, cache_discovery=False)
    return gc, drive_service


def get_spreadsheet():
    gc, _ = get_google_clients()
    return gc.open_by_key(st.secrets["spreadsheet_id"])


def ensure_headers(ws, headers: list):
    existing = ws.row_values(1)
    if not existing:
        ws.append_row(headers)
        return
    # Migrasi: tambahkan kolom baru (misal ID_Kegiatan) di ujung baris header bila belum ada
    for h in headers:
        if h not in existing:
            existing.append(h)
            ws.update_cell(1, len(existing), h)


@st.cache_data(ttl=15)
def load_all_data():
    sh = get_spreadsheet()

    ws_master = sh.worksheet("Master_Transaksi")
    ensure_headers(ws_master, MASTER_COLS)
    df_master = pd.DataFrame(ws_master.get_all_records())
    for col in MASTER_COLS:
        if col not in df_master.columns:
            df_master[col] = ""
    df_master["No_Transaksi"] = df_master["No_Transaksi"].astype(str).str.strip()
    df_master["Jenis"] = df_master["Jenis"].astype(str).str.upper().str.strip()
    df_master["Keterangan_Utama"] = df_master["Keterangan_Utama"].astype(str)
    df_master["Ref_Transaksi"] = df_master["Ref_Transaksi"].astype(str).str.strip()
    df_master["Link_Foto_Utama"] = df_master["Link_Foto_Utama"].astype(str).str.strip()
    df_master["ID_Kegiatan"] = df_master["ID_Kegiatan"].astype(str).str.strip()
    df_master["Nominal_Total"] = df_master["Nominal_Total"].apply(parse_nominal).astype(float)
    df_master["Tgl_Parsed"] = pd.to_datetime(df_master["Tanggal"], errors="coerce").dt.date
    df_master = df_master[df_master["No_Transaksi"] != ""].copy()

    ws_detail = sh.worksheet("Detail_Transaksi")
    ensure_headers(
        ws_detail,
        ["ID_Detail", "No_Transaksi", "Nama_Item", "Nominal_Item", "Link_Foto_Item"],
    )
    detail_records = ws_detail.get_all_records()
    df_detail = pd.DataFrame(detail_records)
    if df_detail.empty:
        df_detail = pd.DataFrame(
            columns=["ID_Detail", "No_Transaksi", "Nama_Item", "Nominal_Item", "Link_Foto_Item"]
        )
    else:
        for col in ["ID_Detail", "No_Transaksi", "Nama_Item", "Nominal_Item", "Link_Foto_Item"]:
            if col not in df_detail.columns:
                df_detail[col] = ""
        df_detail["ID_Detail"] = df_detail["ID_Detail"].astype(str).str.strip()
        df_detail["No_Transaksi"] = df_detail["No_Transaksi"].astype(str).str.strip()
        df_detail["Nama_Item"] = df_detail["Nama_Item"].astype(str)
        df_detail["Link_Foto_Item"] = df_detail["Link_Foto_Item"].astype(str).str.strip()
        df_detail["Nominal_Item"] = df_detail["Nominal_Item"].apply(parse_nominal)

    ws_config = sh.worksheet("Config")
    config_rows = ws_config.get_all_values()
    saldo_awal = 0.0
    password_bendahara = st.secrets.get("password_bendahara", "admin123")
    for row in config_rows:
        if len(row) >= 2:
            k = str(row[0]).strip().lower()
            v = str(row[1]).strip()
            if k == "saldo_awal":
                saldo_awal = parse_nominal(v)
            elif k == "password_bendahara" and v:
                password_bendahara = v

    # --- Sheet Kegiatan (dibuat otomatis bila belum ada) ---
    try:
        ws_keg = sh.worksheet("Kegiatan")
    except gspread.exceptions.WorksheetNotFound:
        ws_keg = sh.add_worksheet(title="Kegiatan", rows=200, cols=len(KEGIATAN_COLS))
    ensure_headers(ws_keg, KEGIATAN_COLS)
    keg_records = ws_keg.get_all_records()
    if not keg_records:
        # Kegiatan pertama = Kas OSIS 2026, saldo awal diambil dari Config (data lama aman)
        ws_keg.append_row(
            [
                DEFAULT_KEGIATAN_ID,
                DEFAULT_KEGIATAN_NAMA,
                "2026-01-01",
                float(saldo_awal),
                "Kas utama OSIS selama 1 tahun kepengurusan",
            ]
        )
        keg_records = ws_keg.get_all_records()
    df_kegiatan = pd.DataFrame(keg_records)
    for col in KEGIATAN_COLS:
        if col not in df_kegiatan.columns:
            df_kegiatan[col] = ""
    df_kegiatan["ID_Kegiatan"] = df_kegiatan["ID_Kegiatan"].astype(str).str.strip()
    df_kegiatan["Nama_Kegiatan"] = df_kegiatan["Nama_Kegiatan"].astype(str).str.strip()
    df_kegiatan["Keterangan"] = df_kegiatan["Keterangan"].astype(str)
    df_kegiatan["Saldo_Awal"] = df_kegiatan["Saldo_Awal"].apply(parse_nominal).astype(float)
    df_kegiatan["Tgl_Parsed"] = pd.to_datetime(df_kegiatan["Tanggal"], errors="coerce").dt.date
    df_kegiatan = df_kegiatan[df_kegiatan["ID_Kegiatan"] != ""].reset_index(drop=True)

    # Transaksi lama (tanpa ID_Kegiatan) otomatis masuk ke Kas OSIS 2026
    valid_ids = set(df_kegiatan["ID_Kegiatan"])
    df_master.loc[~df_master["ID_Kegiatan"].isin(valid_ids), "ID_Kegiatan"] = DEFAULT_KEGIATAN_ID

    return df_master, df_detail, df_kegiatan, str(password_bendahara)


def upload_foto_to_drive(uploaded_file, filename_base: str) -> str:
    if uploaded_file is None:
        return ""
    _, drive_service = get_google_clients()
    folder_id = st.secrets["drive_folder_id"]

    file_bytes = uploaded_file.getvalue()
    mime_type = uploaded_file.type or "image/jpeg"
    ext = "jpg"
    if "png" in mime_type:
        ext = "png"
    elif "webp" in mime_type:
        ext = "webp"

    safe_name = f"{filename_base}_{int(time.time())}.{ext}"
    file_metadata = {"name": safe_name, "parents": [folder_id]}
    media = MediaIoBaseUpload(io.BytesIO(file_bytes), mimetype=mime_type, resumable=True)
    created = (
        drive_service.files()
        .create(body=file_metadata, media_body=media, fields="id, webViewLink")
        .execute()
    )
    file_id = created.get("id")
    # Buka akses lihat untuk link agar mudah dibuka di browser / PDF
    try:
        drive_service.permissions().create(
            fileId=file_id, body={"role": "reader", "type": "anyone"}
        ).execute()
    except Exception:
        pass

    return created.get("webViewLink") or f"https://drive.google.com/file/d/{file_id}/view"


def drive_link_to_direct_url(link: str) -> str:
    if not link:
        return ""
    if "/d/" in link:
        try:
            file_id = link.split("/d/")[1].split("/")[0]
            return f"https://drive.google.com/uc?export=view&id={file_id}"
        except Exception:
            return link
    if "id=" in link:
        try:
            file_id = link.split("id=")[1].split("&")[0]
            return f"https://drive.google.com/uc?export=view&id={file_id}"
        except Exception:
            return link
    return link


def generate_next_trx_no(df_master: pd.DataFrame) -> str:
    today_str = date.today().strftime("%Y%m%d")
    prefix = f"TRX-{today_str}-"
    max_num = 0
    if not df_master.empty and "No_Transaksi" in df_master.columns:
        for no in df_master["No_Transaksi"]:
            if str(no).startswith(prefix):
                try:
                    num = int(str(no).replace(prefix, ""))
                    if num > max_num:
                        max_num = num
                except ValueError:
                    pass
    return f"{prefix}{max_num + 1:03d}"


def generate_next_detail_id(df_detail: pd.DataFrame) -> str:
    max_num = 0
    if not df_detail.empty and "ID_Detail" in df_detail.columns:
        for val in df_detail["ID_Detail"]:
            s = str(val)
            if s.startswith("DTL-"):
                try:
                    num = int(s.replace("DTL-", ""))
                    if num > max_num:
                        max_num = num
                except ValueError:
                    pass
    return f"DTL-{max_num + 1:04d}"


# ==========================================
# FUNGSI OPERASI DATABASE (CRUD)
# ==========================================
def tambah_master_transaksi(
    no_trx, tgl_obj, jenis, ket, nominal, ref_trx, foto_file, id_kegiatan
):
    sh = get_spreadsheet()
    ws = sh.worksheet("Master_Transaksi")
    link_foto = upload_foto_to_drive(foto_file, f"{no_trx}_utama")
    row = [
        no_trx,
        tgl_obj.strftime("%Y-%m-%d"),
        jenis,
        ket.strip(),
        float(nominal),
        ref_trx.strip() if ref_trx else "",
        link_foto,
        id_kegiatan,
    ]
    ws.append_row(row)
    load_all_data.clear()


def update_master_transaksi(
    no_trx, tgl_obj, jenis, ket, nominal, ref_trx, foto_file, existing_link, id_kegiatan
):
    sh = get_spreadsheet()
    ws = sh.worksheet("Master_Transaksi")
    cell = ws.find(no_trx, in_column=1)
    if not cell:
        raise ValueError(f"Nomor transaksi {no_trx} tidak ditemukan.")
    link_foto = existing_link
    if foto_file is not None:
        link_foto = upload_foto_to_drive(foto_file, f"{no_trx}_utama")
    row_num = cell.row
    ws.update(
        f"A{row_num}:H{row_num}",
        [
            [
                no_trx,
                tgl_obj.strftime("%Y-%m-%d"),
                jenis,
                ket.strip(),
                float(nominal),
                ref_trx.strip() if ref_trx else "",
                link_foto,
                id_kegiatan,
            ]
        ],
    )
    load_all_data.clear()


def hapus_master_transaksi(no_trx: str):
    sh = get_spreadsheet()
    ws_m = sh.worksheet("Master_Transaksi")
    cell = ws_m.find(no_trx, in_column=1)
    if cell:
        ws_m.delete_rows(cell.row)

    # Hapus juga detail terkait
    ws_d = sh.worksheet("Detail_Transaksi")
    all_d = ws_d.get_all_values()
    if len(all_d) > 1:
        rows_to_delete = []
        for idx, r in enumerate(all_d[1:], start=2):
            if len(r) >= 2 and str(r[1]).strip() == no_trx:
                rows_to_delete.append(idx)
        for r_idx in reversed(rows_to_delete):
            ws_d.delete_rows(r_idx)
    load_all_data.clear()


def tambah_detail_item(no_trx: str, nama_item: str, nominal_item: float, foto_file, df_detail: pd.DataFrame):
    sh = get_spreadsheet()
    ws_d = sh.worksheet("Detail_Transaksi")
    dtl_id = generate_next_detail_id(df_detail)
    link_foto = upload_foto_to_drive(foto_file, f"{no_trx}_{dtl_id}")
    ws_d.append_row([dtl_id, no_trx, nama_item.strip(), float(nominal_item), link_foto])
    load_all_data.clear()


def update_detail_item(dtl_id: str, nama_item: str, nominal_item: float, foto_file, existing_link: str):
    sh = get_spreadsheet()
    ws_d = sh.worksheet("Detail_Transaksi")
    cell = ws_d.find(dtl_id, in_column=1)
    if not cell:
        raise ValueError(f"ID Detail {dtl_id} tidak ditemukan.")
    link_foto = existing_link
    if foto_file is not None:
        link_foto = upload_foto_to_drive(foto_file, f"{dtl_id}_edit")
    ws_d.update_cell(cell.row, 3, nama_item.strip())
    ws_d.update_cell(cell.row, 4, float(nominal_item))
    ws_d.update_cell(cell.row, 5, link_foto)
    load_all_data.clear()


def hapus_detail_item(dtl_id: str):
    sh = get_spreadsheet()
    ws_d = sh.worksheet("Detail_Transaksi")
    cell = ws_d.find(dtl_id, in_column=1)
    if cell:
        ws_d.delete_rows(cell.row)
    load_all_data.clear()


# ==========================================
# FUNGSI OPERASI KEGIATAN
# ==========================================
def generate_next_kegiatan_id(df_kegiatan: pd.DataFrame) -> str:
    max_num = 0
    for val in df_kegiatan["ID_Kegiatan"]:
        s = str(val)
        if s.startswith("KGT-"):
            try:
                max_num = max(max_num, int(s.replace("KGT-", "")))
            except ValueError:
                pass
    return f"KGT-{max_num + 1:04d}"


def tambah_kegiatan(nama, tgl_obj, saldo_awal, keterangan, df_kegiatan):
    sh = get_spreadsheet()
    ws = sh.worksheet("Kegiatan")
    new_id = generate_next_kegiatan_id(df_kegiatan)
    ws.append_row(
        [new_id, nama.strip(), tgl_obj.strftime("%Y-%m-%d"), float(saldo_awal), keterangan.strip()]
    )
    load_all_data.clear()
    return new_id


def update_kegiatan(id_kegiatan, nama, tgl_obj, saldo_awal, keterangan):
    sh = get_spreadsheet()
    ws = sh.worksheet("Kegiatan")
    cell = ws.find(id_kegiatan, in_column=1)
    if not cell:
        raise ValueError(f"Kegiatan {id_kegiatan} tidak ditemukan.")
    ws.update_cell(cell.row, 2, nama.strip())
    ws.update_cell(cell.row, 3, tgl_obj.strftime("%Y-%m-%d"))
    ws.update_cell(cell.row, 4, float(saldo_awal))
    ws.update_cell(cell.row, 5, keterangan.strip())
    load_all_data.clear()


def hapus_kegiatan(id_kegiatan):
    sh = get_spreadsheet()
    ws = sh.worksheet("Kegiatan")
    cell = ws.find(id_kegiatan, in_column=1)
    if cell:
        ws.delete_rows(cell.row)
    load_all_data.clear()


# ==========================================
# FILTER & PERHITUNGAN KAS AWAL DINAMIS
# ==========================================
def filter_dan_hitung_saldo(df_master: pd.DataFrame, saldo_awal_dasar: float, filter_mode: str, filter_val):
    if df_master.empty:
        return (
            df_master.copy(),
            saldo_awal_dasar,
            0.0,
            0.0,
            saldo_awal_dasar,
            "Semua Waktu",
        )

    valid_df = df_master.dropna(subset=["Tgl_Parsed"]).copy()
    periode_label = "Semua Waktu"

    if filter_mode == "Per Tahun":
        tahun = int(filter_val)
        periode_label = f"Tahun {tahun}"
        sebelum_mask = valid_df["Tgl_Parsed"] < date(tahun, 1, 1)
        aktif_mask = valid_df["Tgl_Parsed"].apply(lambda d: d.year == tahun)
    elif filter_mode == "Per Bulan":
        tahun, bulan = filter_val  # (int, int)
        awal_bulan = date(tahun, bulan, 1)
        periode_label = awal_bulan.strftime("%B %Y")
        sebelum_mask = valid_df["Tgl_Parsed"] < awal_bulan
        aktif_mask = valid_df["Tgl_Parsed"].apply(lambda d: d.year == tahun and d.month == bulan)
    elif filter_mode == "Rentang Tanggal":
        tgl_mulai, tgl_akhir = filter_val
        periode_label = f"{tgl_mulai.strftime('%d/%m/%Y')} s/d {tgl_akhir.strftime('%d/%m/%Y')}"
        sebelum_mask = valid_df["Tgl_Parsed"] < tgl_mulai
        aktif_mask = (valid_df["Tgl_Parsed"] >= tgl_mulai) & (valid_df["Tgl_Parsed"] <= tgl_akhir)
    else:
        sebelum_mask = pd.Series([False] * len(valid_df), index=valid_df.index)
        aktif_mask = pd.Series([True] * len(valid_df), index=valid_df.index)

    df_sebelum = valid_df[sebelum_mask]
    masuk_sebelum = df_sebelum[df_sebelum["Jenis"] == "MASUK"]["Nominal_Total"].sum()
    keluar_sebelum = df_sebelum[df_sebelum["Jenis"] == "KELUAR"]["Nominal_Total"].sum()
    kas_awal = saldo_awal_dasar + masuk_sebelum - keluar_sebelum

    df_filtered = valid_df[aktif_mask].sort_values(by=["Tgl_Parsed", "No_Transaksi"], ascending=[False, False])
    total_masuk = df_filtered[df_filtered["Jenis"] == "MASUK"]["Nominal_Total"].sum()
    total_keluar = df_filtered[df_filtered["Jenis"] == "KELUAR"]["Nominal_Total"].sum()
    saldo_akhir = kas_awal + total_masuk - total_keluar

    return df_filtered, kas_awal, total_masuk, total_keluar, saldo_akhir, periode_label


def label_periode(filter_mode: str, filter_val) -> str:
    if filter_mode == "Per Tahun":
        return f"Tahun {int(filter_val)}"
    if filter_mode == "Per Bulan":
        tahun, bulan = filter_val
        return date(tahun, bulan, 1).strftime("%B %Y")
    if filter_mode == "Rentang Tanggal":
        tgl_mulai, tgl_akhir = filter_val
        return f"{tgl_mulai.strftime('%d/%m/%Y')} s/d {tgl_akhir.strftime('%d/%m/%Y')}"
    return "Semua Waktu"


def hitung_laporan_semua_kegiatan(df_master, df_kegiatan, filter_mode, filter_val):
    laporan = []
    for _, k in df_kegiatan.iterrows():
        df_k = df_master[df_master["ID_Kegiatan"] == k["ID_Kegiatan"]]
        df_f, kas_awal, masuk, keluar, saldo, _ = filter_dan_hitung_saldo(
            df_k, float(k["Saldo_Awal"]), filter_mode, filter_val
        )
        laporan.append(
            {
                "id": k["ID_Kegiatan"],
                "nama": k["Nama_Kegiatan"],
                "keterangan": str(k.get("Keterangan", "") or "").strip(),
                "kas_awal": kas_awal,
                "total_masuk": masuk,
                "total_keluar": keluar,
                "saldo_akhir": saldo,
                "df": df_f,
            }
        )
    return laporan, label_periode(filter_mode, filter_val)


# ==========================================
# FONNTE WHATSAPP & GENERATOR PDF
# ==========================================
def kirim_wa_fonnte(target_phone: str, message: str) -> tuple[bool, str]:
    token = st.secrets.get("fonnte_token", "")
    if not token or not target_phone:
        return False, "Token Fonnte atau nomor WA tujuan belum dikonfigurasi di Secrets."
    try:
        resp = requests.post(
            "https://api.fonnte.com/send",
            headers={"Authorization": token},
            data={"target": str(target_phone).strip(), "message": message},
            timeout=15,
        )
        if resp.status_code == 200:
            res_json = resp.json() if resp.text else {}
            if res_json.get("status") is False:
                return False, res_json.get("reason", "Gagal mengirim pesan lewat Fonnte.")
            return True, "Pesan WhatsApp berhasil dikirim."
        return False, f"HTTP {resp.status_code}: {resp.text}"
    except Exception as e:
        return False, str(e)


def safe_pdf_text(text: str) -> str:
    if not text:
        return "-"
    return str(text).encode("latin-1", errors="replace").decode("latin-1")


def build_pdf_bytes(periode_label: str, laporan: list, df_detail: pd.DataFrame) -> bytes:
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()
    usable_w = max(40.0, pdf.w - pdf.l_margin - pdf.r_margin)

    def write_line(text: str, h: float = 5.0, fill: bool = False):
        pdf.set_x(pdf.l_margin)
        clean = safe_pdf_text(text)
        # Cegah kata tanpa spasi yang sangat panjang memicu error lebar sel di fpdf2
        parts = []
        for token in clean.split(" "):
            while len(token) > 65:
                parts.append(token[:65])
                token = token[65:]
            parts.append(token)
        pdf.multi_cell(usable_w, h, " ".join(parts), fill=fill)

    def write_trx(row):
        no_trx = str(row["No_Transaksi"])
        tgl_str = str(row["Tgl_Parsed"])
        jenis = str(row["Jenis"])
        ket = str(row["Keterangan_Utama"])
        nom = format_rp(row["Nominal_Total"])
        ref_trx = str(row.get("Ref_Transaksi", "") or "").strip()
        link_utama = str(row.get("Link_Foto_Utama", "") or "").strip()

        pdf.set_fill_color(248, 250, 252)
        pdf.set_font("Helvetica", "B", 9.5)
        header_line = f"[{no_trx}] {tgl_str} | {jenis} | {nom}"
        if ref_trx:
            header_line += f" | Ref: {ref_trx}"
        write_line(header_line, h=5.5, fill=True)

        pdf.set_font("Helvetica", "", 9)
        write_line(f"   Keterangan: {ket}", h=5.0)
        if link_utama:
            write_line(f"   Foto Rekapan: {link_utama}", h=5.0)

        sub_dtl = df_detail[df_detail["No_Transaksi"] == no_trx]
        if not sub_dtl.empty:
            pdf.set_font("Helvetica", "B", 8.5)
            write_line("   Rincian Detail:", h=5.0)
            pdf.set_font("Helvetica", "", 8.5)
            for _, drow in sub_dtl.iterrows():
                d_line = f"     - {drow['Nama_Item']}: {format_rp(drow['Nominal_Item'])}"
                if str(drow.get("Link_Foto_Item", "")).strip():
                    d_line += f" (Foto: {drow['Link_Foto_Item']})"
                write_line(d_line, h=4.5)
        pdf.ln(2)

    pdf.set_font("Helvetica", "B", 14)
    write_line("LAPORAN KEUANGAN OSIS SMP N 56 BANDUNG", h=7.5)
    pdf.set_font("Helvetica", "", 9.5)
    write_line(
        f"Periode Filter: {periode_label} | Dicetak: {datetime.now().strftime('%d/%m/%Y %H:%M')}",
        h=5.5,
    )
    pdf.ln(3)

    half_w = usable_w / 2.0
    for lap in laporan:
        pdf.set_fill_color(226, 232, 240)
        pdf.set_font("Helvetica", "B", 11.5)
        write_line(f"KEGIATAN: {lap['nama']}", h=7.0, fill=True)

        pdf.set_font("Helvetica", "", 9.5)
        pdf.set_x(pdf.l_margin)
        pdf.cell(half_w, 6, safe_pdf_text(f"Kas Awal         : {format_rp(lap['kas_awal'])}"))
        pdf.cell(half_w, 6, safe_pdf_text(f"Total Uang Masuk : {format_rp(lap['total_masuk'])}"), ln=True)
        pdf.set_x(pdf.l_margin)
        pdf.cell(half_w, 6, safe_pdf_text(f"Total Uang Keluar: {format_rp(lap['total_keluar'])}"))
        pdf.cell(half_w, 6, safe_pdf_text(f"Saldo Akhir      : {format_rp(lap['saldo_akhir'])}"), ln=True)
        pdf.ln(2)

        df_f = lap["df"]
        for jenis, judul in [("MASUK", "UANG MASUK"), ("KELUAR", "UANG KELUAR")]:
            pdf.set_font("Helvetica", "B", 10.5)
            write_line(judul, h=6.0)
            sub = df_f[df_f["Jenis"] == jenis] if not df_f.empty else df_f
            if sub.empty:
                pdf.set_font("Helvetica", "I", 9)
                write_line("   Tidak ada transaksi pada periode ini.", h=5.0)
                pdf.ln(1)
            else:
                for _, row in sub.iterrows():
                    write_trx(row)
        pdf.ln(4)

    out = pdf.output()
    if isinstance(out, (bytes, bytearray)):
        return bytes(out)
    return str(out).encode("latin-1")
    
# ==========================================
# KOMPONEN TAMPILAN BERSAMA
# ==========================================
def render_kpi_cards(kas_awal, total_masuk, total_keluar, saldo_akhir):
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.markdown(
            f'<div class="kpi-card"><div class="kpi-title">Kas Awal</div><div class="kpi-value">{format_rp(kas_awal)}</div></div>',
            unsafe_allow_html=True,
        )
    with c2:
        st.markdown(
            f'<div class="kpi-card masuk"><div class="kpi-title">Total Uang Masuk</div><div class="kpi-value">{format_rp(total_masuk)}</div></div>',
            unsafe_allow_html=True,
        )
    with c3:
        st.markdown(
            f'<div class="kpi-card keluar"><div class="kpi-title">Total Uang Keluar</div><div class="kpi-value">{format_rp(total_keluar)}</div></div>',
            unsafe_allow_html=True,
        )
    with c4:
        st.markdown(
            f'<div class="kpi-card saldo"><div class="kpi-title">Saldo Akhir</div><div class="kpi-value">{format_rp(saldo_akhir)}</div></div>',
            unsafe_allow_html=True,
        )


def render_filter_controls(df_master: pd.DataFrame, key_prefix: str):
    col_f1, col_f2 = st.columns([1.3, 2.7])
    with col_f1:
        filter_mode = st.selectbox(
            "Filter Periode",
            ["Semua Waktu", "Per Bulan", "Per Tahun", "Rentang Tanggal"],
            key=f"{key_prefix}_mode",
        )

    years = sorted(
        {d.year for d in df_master["Tgl_Parsed"].dropna()} if not df_master.empty else {date.today().year},
        reverse=True,
    )
    if not years:
        years = [date.today().year]

    filter_val = None
    with col_f2:
        if filter_mode == "Per Tahun":
            filter_val = st.selectbox("Pilih Tahun", years, key=f"{key_prefix}_year")
        elif filter_mode == "Per Bulan":
            b_col1, b_col2 = st.columns(2)
            with b_col1:
                thn = st.selectbox("Tahun", years, key=f"{key_prefix}_m_year")
            with b_col2:
                bulan_nama = [
                    "Januari", "Februari", "Maret", "April", "Mei", "Juni",
                    "Juli", "Agustus", "September", "Oktober", "November", "Desember",
                ]
                bln_idx = st.selectbox(
                    "Bulan",
                    range(1, 13),
                    index=date.today().month - 1,
                    format_func=lambda x: bulan_nama[x - 1],
                    key=f"{key_prefix}_m_month",
                )
            filter_val = (thn, bln_idx)
        elif filter_mode == "Rentang Tanggal":
            d_col1, d_col2 = st.columns(2)
            default_start = date.today().replace(day=1)
            with d_col1:
                t_awal = st.date_input("Dari Tanggal", value=default_start, key=f"{key_prefix}_start")
            with d_col2:
                t_akhir = st.date_input("Sampai Tanggal", value=date.today(), key=f"{key_prefix}_end")
            if t_awal > t_akhir:
                st.warning("Tanggal mulai lebih besar dari tanggal akhir, otomatis disesuaikan.")
                t_awal, t_akhir = t_akhir, t_awal
            filter_val = (t_awal, t_akhir)

    return filter_mode, filter_val


def render_detail_dan_foto(no_trx: str, df_master: pd.DataFrame, df_detail: pd.DataFrame):
    row_m = df_master[df_master["No_Transaksi"] == no_trx]
    if row_m.empty:
        st.info("Transaksi tidak ditemukan.")
        return
    m = row_m.iloc[0]
    jenis = m["Jenis"]
    badge = '<span class="badge-masuk">MASUK</span>' if jenis == "MASUK" else '<span class="badge-keluar">KELUAR</span>'

    st.markdown(f"### Detail Transaksi: `{no_trx}` {badge}", unsafe_allow_html=True)
    info1, info2, info3 = st.columns(3)
    info1.write(f"**Tanggal:** {m['Tgl_Parsed']}")
    info2.write(f"**Nominal Rekapan:** {format_rp(m['Nominal_Total'])}")
    ref_val = str(m.get("Ref_Transaksi", "") or "").strip()
    info3.write(f"**Ref Transaksi:** `{ref_val}`" if ref_val else "**Ref Transaksi:** -")

    st.write(f"**Keterangan:** {m['Keterangan_Utama']}")

    # Cek apakah transaksi ini direferensikan oleh transaksi lain (misal kembalian)
    linked_from = df_master[df_master["Ref_Transaksi"] == no_trx]
    if not linked_from.empty:
        links_txt = ", ".join(
            [f"`{r['No_Transaksi']}` ({r['Jenis']} {format_rp(r['Nominal_Total'])})" for _, r in linked_from.iterrows()]
        )
        st.info(f"🔗 Transaksi terkait / lanjutan: {links_txt}")

    link_utama = str(m.get("Link_Foto_Utama", "") or "").strip()
    if link_utama:
        st.markdown("**Foto Rekapan:**")
        st.image(drive_link_to_direct_url(link_utama), caption=f"Foto Rekapan {no_trx}", width=340)
        st.caption(f"Link Drive: {link_utama}")

    st.markdown("#### Rincian Item")
    sub_d = df_detail[df_detail["No_Transaksi"] == no_trx]
    if sub_d.empty:
        st.caption("Belum ada rincian item yang diinput untuk transaksi ini.")
    else:
        for _, d in sub_d.iterrows():
            with st.container(border=True):
                dc1, dc2 = st.columns([2, 1])
                with dc1:
                    st.write(f"**{d['Nama_Item']}** (`{d['ID_Detail']}`)")
                    st.write(f"Nominal: **{format_rp(d['Nominal_Item'])}**")
                with dc2:
                    lf = str(d.get("Link_Foto_Item", "") or "").strip()
                    if lf:
                        st.image(drive_link_to_direct_url(lf), caption=d["Nama_Item"], width=180)
                        st.caption(f"[Buka di Drive]({lf})")


# ==========================================
# KOMPONEN LAPORAN PER KEGIATAN
# ==========================================
def render_laporan_kegiatan(lap: dict, df_master: pd.DataFrame, df_detail: pd.DataFrame, key_prefix: str):
    if lap["keterangan"]:
        st.caption(lap["keterangan"])
    render_kpi_cards(lap["kas_awal"], lap["total_masuk"], lap["total_keluar"], lap["saldo_akhir"])

    df_f = lap["df"]
    if df_f.empty:
        st.info("Belum ada transaksi pada periode yang dipilih untuk kegiatan ini.")
        return

    df_chart = df_f.groupby(["Tgl_Parsed", "Jenis"], as_index=False)["Nominal_Total"].sum()
    fig = px.bar(
        df_chart,
        x="Tgl_Parsed",
        y="Nominal_Total",
        color="Jenis",
        barmode="group",
        title="Pergerakan Uang Masuk vs Keluar",
        labels={"Tgl_Parsed": "Tanggal", "Nominal_Total": "Nominal (Rp)"},
        color_discrete_map={"MASUK": "#16a34a", "KELUAR": "#dc2626"},
    )
    fig.update_layout(height=280, margin=dict(l=10, r=10, t=40, b=10))
    st.plotly_chart(fig, use_container_width=True, key=f"{key_prefix}_chart")

    for jenis, judul, total in [
        ("MASUK", "🟢 Laporan Uang Masuk", lap["total_masuk"]),
        ("KELUAR", "🔴 Laporan Uang Keluar", lap["total_keluar"]),
    ]:
        st.markdown(f"#### {judul}")
        sub = df_f[df_f["Jenis"] == jenis]
        if sub.empty:
            st.caption("Belum ada transaksi.")
            continue
        tampil_df = sub[["No_Transaksi", "Tgl_Parsed", "Keterangan_Utama", "Nominal_Total", "Ref_Transaksi"]].copy()
        tampil_df.columns = ["No Transaksi", "Tanggal", "Keterangan", "Nominal", "Ref"]
        tampil_df["Nominal"] = tampil_df["Nominal"].apply(format_rp)
        st.dataframe(tampil_df, use_container_width=True, hide_index=True)
        st.caption(f"Total: **{format_rp(total)}**")

    label_map = {
        r["No_Transaksi"]: f"{r['No_Transaksi']} | {r['Jenis']} | {r['Keterangan_Utama']} ({format_rp(r['Nominal_Total'])})"
        for _, r in df_f.iterrows()
    }
    pilihan_trx = st.selectbox(
        "Pilih Nomor Transaksi untuk melihat detail & foto:",
        options=list(label_map.keys()),
        format_func=lambda x: label_map[x],
        key=f"{key_prefix}_select_trx",
    )
    if pilihan_trx:
        st.divider()
        render_detail_dan_foto(pilihan_trx, df_master, df_detail)


# ==========================================
# MENU 1: VIEW LAPORAN (TANPA PASSWORD)
# ==========================================
def halaman_view(df_master, df_detail, df_kegiatan):
    st.title("📊 Laporan Keuangan OSIS SMP N 56 Bandung")
    st.caption("Akses transparansi kas terbuka tanpa password. Buka tiap kegiatan untuk melihat uang masuk, uang keluar, detail & foto bukti.")

    filter_mode, filter_val = render_filter_controls(df_master, "view")
    laporan, periode_label = hitung_laporan_semua_kegiatan(df_master, df_kegiatan, filter_mode, filter_val)

    st.subheader(f"Periode: {periode_label}")
    st.markdown("### 📁 Daftar Kegiatan")
    for i, lap in enumerate(laporan):
        judul = f"📁 {lap['nama']}  —  Saldo Akhir {format_rp(lap['saldo_akhir'])}"
        with st.expander(judul, expanded=(i == 0)):
            render_laporan_kegiatan(lap, df_master, df_detail, key_prefix=f"view_{lap['id']}")

    # Export to PDF dengan Password Unik 1 Jam via Fonnte ke WA Bendahara/Admin
    st.divider()
    st.markdown("### 📄 Export to PDF (Akses Password Unik 1 Jam)")
    otp_state = st.session_state.get("view_pdf_otp")

    if st.button("Minta Akses Export to PDF", type="primary", key="btn_minta_otp_pdf"):
        kode_unik = f"{random.randint(100000, 999999)}"
        expired_at = datetime.now() + timedelta(hours=1)
        st.session_state["view_pdf_otp"] = {"code": kode_unik, "expires": expired_at}

        admin_wa = st.secrets.get("admin_wa_target", "")
        pesan_wa = (
            f"*[KAS OSIS - PERMINTAAN EXPORT PDF]*\n"
            f"Ada permintaan export laporan PDF untuk periode: *{periode_label}*.\n"
            f"Password unik (berlaku 1 jam sampai {expired_at.strftime('%H:%M')}): *{kode_unik}*"
        )
        ok, info_wa = kirim_wa_fonnte(admin_wa, pesan_wa)
        if ok:
            st.success("Silakan minta password ke bendahara dalam waktu 1 jam.")
        else:
            st.error(f"Gagal mengirim notifikasi WA: {info_wa}")

    otp_state = st.session_state.get("view_pdf_otp")
    if otp_state:
        if datetime.now() > otp_state["expires"]:
            st.warning("Password sebelumnya sudah melewati batas waktu 1 jam. Silakan klik tombol di atas untuk meminta password baru.")
        else:
            sisa_menit = int((otp_state["expires"] - datetime.now()).total_seconds() // 60) + 1
            st.caption(f"Status: Menunggu verifikasi password (berlaku ±{sisa_menit} menit lagi).")
            input_code = st.text_input("Masukkan Password Unik dari Bendahara", type="password", key="view_otp_input")
            if input_code.strip() == otp_state["code"]:
                pdf_bytes = build_pdf_bytes(periode_label, laporan, df_detail)
                st.success("Password valid! Silakan unduh file PDF di bawah ini.")
                st.download_button(
                    label="⬇️ Download Laporan PDF (Rekapan & Detail)",
                    data=pdf_bytes,
                    file_name=f"Kas_OSIS_{periode_label.replace(' ', '_')}.pdf",
                    mime="application/pdf",
                    key="btn_dl_pdf_view",
                )
            elif input_code:
                st.error("Password salah. Silakan cek kembali password dari bendahara.")


# ==========================================
# MENU 2: INPUT TRANSAKSI (WAJIB PASSWORD)
# ==========================================
def halaman_input(df_master, df_detail, df_kegiatan, password_bendahara):
    st.title("✍️ Input & Kelola Transaksi Kas OSIS")

    if not st.session_state.get("is_bendahara_auth", False):
        st.info("Menu Input Transaksi (kegiatan, tambah, edit, hapus, detail, dan export langsung) dilindungi password bendahara.")
        with st.form("form_login_bendahara"):
            pwd_in = st.text_input("Masukkan Password Bendahara", type="password")
            submitted = st.form_submit_button("Masuk Menu Input")
            if submitted:
                if pwd_in == password_bendahara:
                    st.session_state["is_bendahara_auth"] = True
                    st.rerun()
                else:
                    st.error("Password bendahara salah.")
        return

    top_bar1, top_bar2 = st.columns([4, 1])
    with top_bar1:
        st.success("Terautentikasi sebagai Bendahara.")
    with top_bar2:
        if st.button("Keluar / Lock", key="btn_logout_bendahara"):
            st.session_state["is_bendahara_auth"] = False
            st.rerun()

    keg_ids = df_kegiatan["ID_Kegiatan"].tolist()
    keg_nama = dict(zip(df_kegiatan["ID_Kegiatan"], df_kegiatan["Nama_Kegiatan"]))

    def fmt_keg(x):
        return keg_nama.get(x, x)

    kegiatan_aktif = st.selectbox(
        "📁 Kegiatan yang sedang dikelola",
        options=keg_ids,
        format_func=fmt_keg,
        key="input_kegiatan_aktif",
    )
    row_keg = df_kegiatan[df_kegiatan["ID_Kegiatan"] == kegiatan_aktif].iloc[0]
    df_k = df_master[df_master["ID_Kegiatan"] == kegiatan_aktif]

    filter_mode, filter_val = render_filter_controls(df_master, "input")
    df_filtered, kas_awal, total_masuk, total_keluar, saldo_akhir, periode_label = filter_dan_hitung_saldo(
        df_k, float(row_keg["Saldo_Awal"]), filter_mode, filter_val
    )
    render_kpi_cards(kas_awal, total_masuk, total_keluar, saldo_akhir)

    # Tombol Export to PDF langsung tanpa OTP di menu Input (semua kegiatan)
    laporan, periode_pdf = hitung_laporan_semua_kegiatan(df_master, df_kegiatan, filter_mode, filter_val)
    pdf_direct = build_pdf_bytes(periode_pdf, laporan, df_detail)
    st.download_button(
        label=f"📄 Export to PDF Langsung - Semua Kegiatan ({periode_pdf})",
        data=pdf_direct,
        file_name=f"Laporan_Keuangan_OSIS_{periode_pdf.replace(' ', '_').replace('/', '-')}.pdf",
        mime="application/pdf",
        key="btn_dl_pdf_input",
    )

    tab_keg, tab_tambah, tab_detail, tab_kelola = st.tabs(
        [
            "🗂️ Kegiatan",
            "➕ Tambah Rekapan Transaksi",
            "🧾 Detail & Foto Item",
            "✏️ Edit / Hapus Rekapan",
        ]
    )

    # --- TAB 0: KEGIATAN (BUAT / EDIT / HAPUS) ---
    with tab_keg:
        st.subheader("Buat Kegiatan Baru")
        with st.form("form_tambah_kegiatan", clear_on_submit=True):
            kc1, kc2, kc3 = st.columns([2, 1, 1])
            with kc1:
                nama_keg = st.text_input("Nama Kegiatan", placeholder="Contoh: Pentas Seni / Class Meeting")
            with kc2:
                tgl_keg = st.date_input("Tanggal Kegiatan", value=date.today())
            with kc3:
                saldo_keg = st.number_input("Saldo Awal (Rp)", min_value=0.0, step=1000.0, format="%.0f")
            ket_keg = st.text_input("Keterangan (Opsional)")
            if st.form_submit_button("Simpan Kegiatan Baru", type="primary"):
                nama_ada = [n.strip().lower() for n in df_kegiatan["Nama_Kegiatan"].tolist()]
                if not nama_keg.strip():
                    st.error("Nama kegiatan wajib diisi.")
                elif nama_keg.strip().lower() in nama_ada:
                    st.error("Nama kegiatan sudah ada. Gunakan nama lain.")
                else:
                    with st.spinner("Menyimpan kegiatan..."):
                        tambah_kegiatan(nama_keg, tgl_keg, saldo_keg, ket_keg, df_kegiatan)
                    st.success(f"Kegiatan '{nama_keg.strip()}' berhasil dibuat. Pilih di menu 'Kegiatan yang dikelola' di atas.")
                    st.rerun()

        st.divider()
        st.subheader("Edit / Hapus Kegiatan")
        edit_keg_id = st.selectbox("Pilih Kegiatan", keg_ids, format_func=fmt_keg, key="edit_keg_select")
        cur_k = df_kegiatan[df_kegiatan["ID_Kegiatan"] == edit_keg_id].iloc[0]
        with st.form("form_edit_kegiatan"):
            ek1, ek2, ek3 = st.columns([2, 1, 1])
            with ek1:
                e_nama_keg = st.text_input("Nama Kegiatan", value=str(cur_k["Nama_Kegiatan"]))
            with ek2:
                e_tgl_keg = st.date_input(
                    "Tanggal Kegiatan",
                    value=cur_k["Tgl_Parsed"] if pd.notna(cur_k["Tgl_Parsed"]) else date.today(),
                )
            with ek3:
                e_saldo_keg = st.number_input(
                    "Saldo Awal (Rp)", value=float(cur_k["Saldo_Awal"]), min_value=0.0, step=1000.0, format="%.0f"
                )
            e_ket_keg = st.text_input("Keterangan", value=str(cur_k["Keterangan"]))
            yakin_hapus = st.checkbox("Ya, saya yakin ingin menghapus kegiatan ini")
            eb1, eb2 = st.columns(2)
            with eb1:
                simpan_keg = st.form_submit_button("Simpan Perubahan Kegiatan", type="primary")
            with eb2:
                hapus_keg = st.form_submit_button("Hapus Kegiatan Ini")

            if simpan_keg:
                if not e_nama_keg.strip():
                    st.error("Nama kegiatan wajib diisi.")
                else:
                    with st.spinner("Menyimpan perubahan..."):
                        update_kegiatan(edit_keg_id, e_nama_keg, e_tgl_keg, e_saldo_keg, e_ket_keg)
                    st.success("Kegiatan diperbarui.")
                    st.rerun()

            if hapus_keg:
                jumlah_trx = int((df_master["ID_Kegiatan"] == edit_keg_id).sum())
                if edit_keg_id == DEFAULT_KEGIATAN_ID:
                    st.error("Kegiatan utama (Kas OSIS 2026) tidak bisa dihapus.")
                elif jumlah_trx > 0:
                    st.error(f"Masih ada {jumlah_trx} transaksi di kegiatan ini. Hapus atau pindahkan transaksinya dulu.")
                elif not yakin_hapus:
                    st.warning("Centang konfirmasi hapus terlebih dahulu.")
                else:
                    with st.spinner("Menghapus kegiatan..."):
                        hapus_kegiatan(edit_keg_id)
                    st.success("Kegiatan dihapus.")
                    st.rerun()

    # --- TAB 1: TAMBAH REKAPAN ---
    with tab_tambah:
        st.subheader("Tambah Rekapan Uang Masuk / Uang Keluar")
        next_no = generate_next_trx_no(df_master)

        with st.form("form_tambah_rekapan", clear_on_submit=True):
            c1, c2, c3 = st.columns(3)
            with c1:
                st.text_input("No Transaksi (Otomatis)", value=next_no, disabled=True)
            with c2:
                tgl_input = st.date_input("Tanggal", value=date.today())
            with c3:
                jenis_input = st.selectbox("Jenis Transaksi", ["MASUK", "KELUAR"])

            kegiatan_input = st.selectbox(
                "Kegiatan",
                options=keg_ids,
                index=keg_ids.index(kegiatan_aktif),
                format_func=fmt_keg,
            )
            ket_input = st.text_input("Keterangan Rekapan", placeholder="Contoh: Kas mingguan kelas / Beli perlengkapan")
            nom_input = st.number_input("Nominal Rekapan (Rp)", min_value=0.0, step=1000.0, format="%.0f")

            keluar_options = [""] + (
                df_master[df_master["Jenis"] == "KELUAR"]["No_Transaksi"].tolist() if not df_master.empty else []
            )
            ref_input = st.selectbox(
                "Link Ref Transaksi (Opsional, misal kembalian dari transaksi KELUAR)",
                options=keluar_options,
            )

            foto_utama = st.file_uploader(
                "Upload Foto Rekapan (Opsional, bisa foto struk/uang/bukti)",
                type=["jpg", "jpeg", "png", "webp"],
            )

            simpan_btn = st.form_submit_button("Simpan Rekapan", type="primary")
            if simpan_btn:
                if not ket_input.strip():
                    st.error("Keterangan rekapan wajib diisi.")
                elif nom_input <= 0:
                    st.error("Nominal harus lebih dari 0.")
                else:
                    with st.spinner("Menyimpan ke Google Sheets & mengunggah foto ke Drive..."):
                        tambah_master_transaksi(
                            next_no, tgl_input, jenis_input, ket_input, nom_input, ref_input, foto_utama, kegiatan_input
                        )
                    st.success(f"Rekapan `{next_no}` berhasil disimpan!")
                    st.rerun()

    # --- TAB 2: DETAIL & FOTO ITEM ---
    with tab_detail:
        st.subheader("Kelola Rincian Detail & Foto per Item")
        if df_k.empty:
            st.info("Belum ada rekapan transaksi di kegiatan ini. Tambahkan rekapan terlebih dahulu.")
        else:
            list_no = df_k.sort_values(by=["Tgl_Parsed", "No_Transaksi"], ascending=[False, False])["No_Transaksi"].tolist()
            selected_no = st.selectbox(
                "Pilih Nomor Transaksi untuk Ditambahkan / Dikelola Detailnya",
                options=list_no,
                format_func=lambda x: f"{x} | {df_master[df_master['No_Transaksi']==x].iloc[0]['Jenis']} | {df_master[df_master['No_Transaksi']==x].iloc[0]['Keterangan_Utama']} ({format_rp(df_master[df_master['No_Transaksi']==x].iloc[0]['Nominal_Total'])})",
                key="dtl_select_trx",
            )

            with st.form("form_tambah_detail", clear_on_submit=True):
                st.markdown(f"**Tambah Item Detail ke `{selected_no}`**")
                d_col1, d_col2 = st.columns(2)
                with d_col1:
                    nama_item = st.text_input("Nama Item / Rincian", placeholder="Contoh: Kertas HVS A4 / Kas Kelas 7A")
                with d_col2:
                    nom_item = st.number_input("Nominal Item (Rp)", min_value=0.0, step=500.0, format="%.0f")
                foto_item = st.file_uploader(
                    "Foto Item / Bukti Rincian (Opsional)",
                    type=["jpg", "jpeg", "png", "webp"],
                )
                add_dtl_btn = st.form_submit_button("Tambah Item Detail")
                if add_dtl_btn:
                    if not nama_item.strip():
                        st.error("Nama item wajib diisi.")
                    elif nom_item <= 0:
                        st.error("Nominal item harus lebih dari 0.")
                    else:
                        with st.spinner("Menyimpan rincian item..."):
                            tambah_detail_item(selected_no, nama_item, nom_item, foto_item, df_detail)
                        st.success("Item detail berhasil ditambahkan!")
                        st.rerun()

            st.divider()
            render_detail_dan_foto(selected_no, df_master, df_detail)

            sub_items = df_detail[df_detail["No_Transaksi"] == selected_no]
            if not sub_items.empty:
                st.markdown("#### Edit / Hapus Item Detail")
                dtl_ids = sub_items["ID_Detail"].tolist()
                chosen_dtl = st.selectbox("Pilih ID Detail", dtl_ids, key="edit_dtl_id")
                cur_d = sub_items[sub_items["ID_Detail"] == chosen_dtl].iloc[0]

                with st.form("form_edit_detail"):
                    en_col1, en_col2 = st.columns(2)
                    with en_col1:
                        new_nama = st.text_input("Nama Item Baru", value=str(cur_d["Nama_Item"]))
                    with en_col2:
                        new_nom = st.number_input("Nominal Baru (Rp)", value=float(cur_d["Nominal_Item"]), min_value=0.0, step=500.0, format="%.0f")
                    new_foto = st.file_uploader("Ganti Foto Item (Opsional)", type=["jpg", "jpeg", "png", "webp"], key="upd_foto_dtl")

                    b_upd, b_del = st.columns(2)
                    with b_upd:
                        do_upd_dtl = st.form_submit_button("Simpan Perubahan Item")
                    with b_del:
                        do_del_dtl = st.form_submit_button("Hapus Item Ini")

                    if do_upd_dtl:
                        with st.spinner("Mengupdate item detail..."):
                            update_detail_item(chosen_dtl, new_nama, new_nom, new_foto, str(cur_d["Link_Foto_Item"]))
                        st.success("Item detail diperbarui.")
                        st.rerun()
                    if do_del_dtl:
                        with st.spinner("Menghapus item detail..."):
                            hapus_detail_item(chosen_dtl)
                        st.success("Item detail dihapus.")
                        st.rerun()

    # --- TAB 3: EDIT / HAPUS REKAPAN ---
    with tab_kelola:
        st.subheader("Edit atau Hapus Rekapan Transaksi")
        if df_k.empty:
            st.info("Belum ada data rekapan di kegiatan ini.")
        else:
            all_nos = df_k.sort_values(by=["Tgl_Parsed", "No_Transaksi"], ascending=[False, False])["No_Transaksi"].tolist()
            edit_no = st.selectbox("Pilih Nomor Transaksi", all_nos, key="kelola_select_no")
            cur_m = df_master[df_master["No_Transaksi"] == edit_no].iloc[0]

            with st.form("form_edit_master"):
                ec1, ec2, ec3 = st.columns(3)
                with ec1:
                    st.text_input("No Transaksi", value=edit_no, disabled=True)
                with ec2:
                    default_tgl = cur_m["Tgl_Parsed"] if pd.notna(cur_m["Tgl_Parsed"]) else date.today()
                    e_tgl = st.date_input("Tanggal", value=default_tgl)
                with ec3:
                    e_jenis = st.selectbox(
                        "Jenis",
                        ["MASUK", "KELUAR"],
                        index=0 if cur_m["Jenis"] == "MASUK" else 1,
                    )

                cur_keg = str(cur_m["ID_Kegiatan"])
                e_keg = st.selectbox(
                    "Kegiatan",
                    options=keg_ids,
                    index=keg_ids.index(cur_keg) if cur_keg in keg_ids else 0,
                    format_func=fmt_keg,
                )
                e_ket = st.text_input("Keterangan", value=str(cur_m["Keterangan_Utama"]))
                e_nom = st.number_input("Nominal Rekapan (Rp)", value=float(cur_m["Nominal_Total"]), min_value=0.0, step=1000.0, format="%.0f")

                keluar_opts = [""] + [n for n in df_master[df_master["Jenis"] == "KELUAR"]["No_Transaksi"].tolist() if n != edit_no]
                cur_ref = str(cur_m.get("Ref_Transaksi", "") or "").strip()
                ref_idx = keluar_opts.index(cur_ref) if cur_ref in keluar_opts else 0
                e_ref = st.selectbox("Link Ref Transaksi", options=keluar_opts, index=ref_idx)

                e_foto = st.file_uploader("Ganti Foto Rekapan (Opsional)", type=["jpg", "jpeg", "png", "webp"], key="upd_foto_master")

                sb1, sb2 = st.columns(2)
                with sb1:
                    save_edit = st.form_submit_button("Simpan Perubahan Rekapan", type="primary")
                with sb2:
                    del_master = st.form_submit_button("Hapus Rekapan & Detailnya")

                if save_edit:
                    with st.spinner("Menyimpan perubahan rekapan..."):
                        update_master_transaksi(
                            edit_no, e_tgl, e_jenis, e_ket, e_nom, e_ref, e_foto, str(cur_m["Link_Foto_Utama"]), e_keg
                        )
                    st.success(f"Rekapan `{edit_no}` berhasil diperbarui.")
                    st.rerun()

                if del_master:
                    with st.spinner("Menghapus rekapan..."):
                        hapus_master_transaksi(edit_no)
                    st.success(f"Rekapan `{edit_no}` beserta detailnya berhasil dihapus.")
                    st.rerun()


# ==========================================
# ENTRY POINT UTAMA
# ==========================================
def main():
    st.sidebar.title("🏛️ Kas OSIS")
    menu = st.sidebar.radio(
        "Navigasi Menu",
        ["View Transaksi", "Input Transaksi"],
        index=0,
    )

    if st.sidebar.button("🔄 Refresh Data Sheets"):
        load_all_data.clear()
        st.rerun()

    try:
        df_master, df_detail, df_kegiatan, password_bendahara = load_all_data()
    except Exception as e:
        st.error(f"Gagal memuat data dari Google Sheets/Drive. Periksa konfigurasi Secrets & izin akses: {e}")
        return

    if menu == "View Transaksi":
        halaman_view(df_master, df_detail, df_kegiatan)
    else:
        halaman_input(df_master, df_detail, df_kegiatan, password_bendahara)


if __name__ == "__main__":
    main()
