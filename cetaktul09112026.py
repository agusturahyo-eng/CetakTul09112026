import streamlit as st
import pandas as pd
import io
import zipfile
import re
import json
import os
import math
import openpyxl
from datetime import datetime, timedelta, timezone

# Library PDF (ReportLab untuk cetak LaserJet A4 2-Up)
try:
    from reportlab.pdfgen import canvas as rl_canvas
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib.utils import simpleSplit
    REPORTLAB_SUPPORT = True
except ImportError:
    REPORTLAB_SUPPORT = False

# --- PENGATURAN HALAMAN ---
st.set_page_config(page_title="Aplikasi Cetak TUL VI-01", layout="wide")

# --- SISTEM PENYIMPANAN MULTI-UNIT (AUTO-SAVE) ---
DB_CONFIG_FILE = "db_profil_unit_tul.json"

DEFAULT_MAPPING_TULUNG = {
    "JCA": "c01", "TAA": "c02", "JCB": "c03", "JCC": "c04", "NCD": "c05",
    "KBA": "c06", "TAB": "c07", "JCE": "c08", "TAC": "c09", "MBB": "c10",
    "KAD": "c11", "TAE": "c12", "KCF": "c13", "JCG": "c14", "TAF": "c15",
    "KAG": "c16", "BBC": "c17", "TAH": "c18", "BCK": "c19", "NCH": "c20",
    "JBE": "c21", "MBF": "c22", "MBG": "c23", "KBH": "c24", "KBI": "c25",
    "KAI": "c26", "MCI": "c27", "KBJ": "c28", "JCJ": "c29", "TAJ": "c30",
    "MBK": "c31", "KBL": "c32", "TAK": "c33", "KAL": "c34", "JCL": "c35",
    "MBD": "c36", "KCJ": "c29", "NBJ": "c28", "TAI": "c26", "BBD": "c19",
    "KCG": "c29", "MBM": "c23"
}

DEFAULT_IDPEL_TULUNG = {
    "524051069054": "c28", "524051263717": "c36", "524051265123": "c36",
    "524051104194": "c04", "524051000615": "c08", "524050867033": "c08"
}

def buat_profil_standar(nama_ulp="ULP BARU", is_tulung=False):
    return {
        "up3": "UP3 KLATEN",
        "ulp": nama_ulp,
        "mode_cetak": "Tahap 2: Isi Blangko Saja",
        "tipe_printer": "Epson LQ-2190 (Standar Blangko 15 CPI - ESC g)",
        "geser_kanan": 0.0,
        "geser_bawah": 0.0,
        "tinggi_halaman": 44,
        "geser_koked": 0,
        "geser_rptag": 0,
        "geser_bk": 0,
        "geser_total": 0,
        "cetak_kota": False,
        "kota_cetak": nama_ulp.replace("ULP ", ""),
        "geser_kota_x": 0.0,
        "cetak_tgl": True,
        "pakai_tgl_file": True,
        "geser_tgl": 8.0,
        "geser_kota_tgl_y": 0,
        "cetak_jab": False,
        "jabatan": "MANAGER",
        "geser_jab_x": 0.0,
        "geser_jab_y": 0,
        "cetak_mgr": True,
        "pakai_mgr_file": True,
        "nama_manager": "MARTONO AJI PRABOWO" if is_tulung else "NAMA MANAGER ULP",
        "geser_mgr_x": 0.0,
        "geser_mgr_y": 0,
        "pdf_font": "Helvetica (Rapi / LaserJet)",
        "pdf_garis_potong": True,
        "pdf_margin_kiri": 0.0,
        "pdf_margin_atas": 0.0,
        "batas_daya_pln": 33000,
        "posisi_kddk_awal": 4,
        "posisi_kddk_akhir": 6,
        "map_kddk": DEFAULT_MAPPING_TULUNG.copy() if is_tulung else {},
        "map_idpel": DEFAULT_IDPEL_TULUNG.copy() if is_tulung else {}
    }

def load_all_profiles():
    default_db = {"ULP TULUNG": buat_profil_standar("ULP TULUNG", is_tulung=True)}
    if os.path.exists(DB_CONFIG_FILE):
        try:
            with open(DB_CONFIG_FILE, "r", encoding="utf-8") as f:
                saved = json.load(f)
                if isinstance(saved, dict) and len(saved) > 0:
                    for k, v in saved.items():
                        base = buat_profil_standar(k, is_tulung=(k == "ULP TULUNG"))
                        base.update(v)
                        saved[k] = base
                    return saved
        except Exception:
            pass
    return default_db

def save_all_profiles(db):
    try:
        with open(DB_CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(db, f, indent=4, ensure_ascii=False)
    except Exception:
        pass

if "db_unit" not in st.session_state:
    st.session_state.db_unit = load_all_profiles()
if "unit_aktif" not in st.session_state:
    st.session_state.unit_aktif = list(st.session_state.db_unit.keys())[0]


# --- FUNGSI EXPORT CSV & EXCEL RAPI ---
def siapkan_df_export(df):
    df_exp = df.copy()
    if "_petugas_auto" in df_exp.columns:
        if "petugas" not in df_exp.columns:
            df_exp = df_exp.rename(columns={"_petugas_auto": "petugas"})
        else:
            df_exp = df_exp.rename(columns={"_petugas_auto": "petugas_aturan_unit"})
    return df_exp

def buat_csv_bytes(df):
    df_exp = siapkan_df_export(df)
    return df_exp.to_csv(index=False).encode("utf-8-sig")

def buat_excel_rapi_bytes(df, sheet_name="Data_TUL"):
    df_exp = siapkan_df_export(df)
    out = io.BytesIO()
    kolom_teks = ("idpel", "pelanggan", "meter", "kwh", "kddk", "koked", "tul", "nik", "hp", "tanggal", "tgl")

    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        df_exp.to_excel(writer, index=False, sheet_name=sheet_name[:31])
        ws = writer.sheets[sheet_name[:31]]

        for col_cells in ws.columns:
            header_low = str(col_cells[0].value or "").strip().lower()
            is_text_col = any(k in header_low for k in kolom_teks)
            max_len = len(str(col_cells[0].value or ""))
            col_letter = openpyxl.utils.get_column_letter(col_cells[0].column)

            for cell in col_cells[1:]:
                if cell.value is not None and str(cell.value).strip() != "":
                    if is_text_col:
                        val_str = str(cell.value).strip()
                        if val_str.endswith(".0"):
                            val_str = val_str[:-2]
                        cell.value = val_str
                        cell.data_type = "s"
                        cell.number_format = "@"
                    max_len = max(max_len, len(str(cell.value)))

            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 45)

    return out.getvalue()


# --- LOGIKA PENENTUAN PETUGAS BERJENJANG ---
def ekstrak_kode_rbm(kddk, pos_awal=4, pos_akhir=6):
    s = str(kddk).strip().upper()
    idx_start = max(0, int(pos_awal) - 1)
    idx_end = int(pos_akhir)
    if len(s) >= idx_end and idx_end > idx_start:
        return s[idx_start:idx_end]
    return ""

def tentukan_petugas_universal(idpel, tarif_daya, kddk, cfg):
    idpel_clean = str(idpel).replace('.0', '').strip()
    map_idpel = cfg.get("map_idpel", {})
    map_kddk = cfg.get("map_kddk", {})
    
    # PRIORITAS 1: Cek IDPEL Khusus (Mengalahkan aturan Daya > 33.000 VA & aturan KDDK)
    if idpel_clean in map_idpel and str(map_idpel[idpel_clean]).strip() != "":
        return str(map_idpel[idpel_clean]).strip()

    # PRIORITAS 2: Cek Batas Daya PLN (> 33.000 VA otomatis masuk PLN)
    daya = 0
    match_daya = re.search(r'/(\d+)', str(tarif_daya))
    if match_daya:
        daya = int(match_daya.group(1))
    else:
        bersih_angka = re.sub(r'[^\d]', '', str(tarif_daya))
        if bersih_angka.isdigit():
            daya = int(bersih_angka)
            
    batas_pln = int(cfg.get("batas_daya_pln", 33000))
    if batas_pln > 0 and daya > batas_pln:
        return "PLN"
        
    # PRIORITAS 3: Cek Kode KDDK (Default digit ke-4 s/d ke-6)
    pos_awal = cfg.get("posisi_kddk_awal", 4)
    pos_akhir = cfg.get("posisi_kddk_akhir", 6)
    kode_mid = ekstrak_kode_rbm(kddk, pos_awal, pos_akhir)
    if kode_mid:
        if kode_mid in map_kddk and str(map_kddk[kode_mid]).strip() != "":
            return str(map_kddk[kode_mid]).strip()
        return f"RBM_{kode_mid}"
        
    return "TANPA_KDDK"


# --- FUNGSI BACA FILE ICONPRN (TERMASUK TGL CETAK & NAMA MANAGER) ---
def bersihkan_escp(teks):
    t = re.sub(r'\x1b\$..', '', teks)
    t = re.sub(r'\x1b[CJ\-!].', '', t)
    t = re.sub(r'\x1b.', '', t)
    t = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', t)
    return t

def ekstrak_tgl_dan_manager_iconprn(blok):
    teks_bersih = bersihkan_escp(blok)
    idx_footer = -1
    for marker in ("KEPADA PETUGAS", "TIDAK TITIP PEMBAYARAN", "Jumlah Tunggakan"):
        pos = teks_bersih.upper().find(marker.upper())
        if pos != -1:
            idx_footer = pos
            break
    footer = teks_bersih[idx_footer:] if idx_footer != -1 else teks_bersih
    lines = footer.splitlines()

    tgl_cetak = ""
    nama_manager = ""

    bulan_pat = (
        r'(?:JAN(?:UARI)?|FEB(?:RUARI)?|MAR(?:ET)?|APR(?:IL)?|MEI|MAY|'
        r'JUN(?:I)?|JUL(?:I)?|AGU(?:STUS)?|AGT|AUG(?:UST)?|SEP(?:TEMBER)?|'
        r'OKT(?:OBER)?|OCT(?:OBER)?|NOV(?:EMBER)?|NOP(?:EMBER)?|DES(?:EMBER)?|DEC(?:EMBER)?)'
    )
    regex_kota_tgl_num = re.compile(r'([A-Za-z][A-Za-z\s\.\-]{1,30}?)\s*,\s*(\d{1,2}[-/\.]\d{1,2}[-/\.]\d{2,4})')
    regex_kota_tgl_bln = re.compile(rf'([A-Za-z][A-Za-z\s\.\-]{{1,30}}?)\s*,\s*(\d{{1,2}}[\s\-]+{bulan_pat}[\s\-]+\d{{2,4}})', re.IGNORECASE)
    regex_tgl_num = re.compile(r'\b(\d{1,2}[-/\.]\d{1,2}[-/\.]\d{2,4})\b')
    regex_tgl_bln = re.compile(rf'\b(\d{{1,2}}[\s\-]+{bulan_pat}[\s\-]+\d{{2,4}})\b', re.IGNORECASE)

    # 1. Ekstrak Tanggal Cetak
    for line in lines:
        u = line.upper()
        if "STAND PUTUS" in u or "A5 TUL" in u or "ABAIKAN" in u:
            break
        m = regex_kota_tgl_num.search(line) or regex_kota_tgl_bln.search(line)
        if m:
            tgl_cetak = m.group(2).strip()
            break

    if not tgl_cetak:
        for line in lines:
            u = line.upper()
            if "STAND PUTUS" in u or "A5 TUL" in u or "ABAIKAN" in u:
                break
            m = regex_tgl_num.search(line) or regex_tgl_bln.search(line)
            if m:
                tgl_cetak = m.group(1).strip()
                break

    # 2. Ekstrak Nama Manager
    frasa_larangan = (
        "PADA WAKTU", "MENUNJUKKAN", "STAND PUTUS", "PETUGAS PEMUTUS", "KEPADA PETUGAS",
        "ABAIKAN", "A5 TUL", "PEMBAYARAN DIMOHON", "SURAT PEMBERITAHUAN",
        "UNTUK MENGHINDARI", "TIDAK TITIP", "PELANGGAN"
    )

    def valid_nama_mgr(kandidat):
        s = kandidat.strip(" _-:=|()[]{}\t")
        if len(s) < 3:
            return ""
        if not re.search(r'[A-Za-z]{2,}', s):
            return ""
        if regex_tgl_num.search(s) or regex_tgl_bln.search(s):
            return ""
        u = s.upper()
        if any(k in u for k in frasa_larangan):
            return ""
        if re.search(r'\b(MANAGER|MANAJER)\b', u):
            return ""
        return s

    for line in lines:
        m_box = re.search(r'[|+][^|+\n]{10,}[|+]\s+(\S.*)$', line)
        if m_box:
            cand = valid_nama_mgr(m_box.group(1))
            if cand:
                nama_manager = cand

    if not nama_manager:
        idx_jab = -1
        idx_batas_bawah = len(lines)
        for i, line in enumerate(lines):
            u = line.upper()
            if re.search(r'\b(MANAGER|MANAJER|ASMAN|KEPALA|PLH|PLT)\b', u):
                idx_jab = i
            if "STAND PUTUS" in u or "A5 TUL" in u or "ABAIKAN" in u:
                idx_batas_bawah = i
                break

        if idx_jab != -1 and idx_jab < idx_batas_bawah:
            for line in lines[idx_jab + 1 : idx_batas_bawah]:
                if '|' in line or '+' in line:
                    continue
                cand = valid_nama_mgr(line)
                if cand:
                    nama_manager = cand
                    break

    if not nama_manager:
        for line in lines:
            m_st = re.search(r'PELANGGAN\s{3,}(\S.*)$', line, re.IGNORECASE)
            if m_st:
                cand = valid_nama_mgr(m_st.group(1))
                if cand:
                    nama_manager = cand
                    break

    return tgl_cetak, nama_manager

def baca_data_dari_iconprn_tul(teks_mentah, cfg):
    hasil = []
    blok_halaman = re.split(r'PEMBERITAHUAN PELAKSANAAN PEMUTUSAN', teks_mentah)
    for blok in blok_halaman:
        if "ID. Pelanggan" not in blok: continue
        
        data = {
            'IDPEL': "", 'Nomor TUL': "", 'Nama': "", 'KDDK': "", 'Gardu/Tiang': "",
            'Loket': "", 'Alamat': "", 'Nomor Meter': "", 'Tarif/Daya': "", 'Kelompok': "",
            'Bulan Rekening': "", 'Bulan Keterlambatan': "", 'Jumlah Rekening': 0,
            'Jumlah Denda': 0, 'Jumlah Tunggakan': 0,
            'Tanggal Cetak': "", 'Nama Manager': "", 'petugas': ""
        }
        
        idpel = re.search(r'ID\. Pelanggan\s*:\s*[^0-9]*(\d{11,13})', blok)
        if idpel: data['IDPEL'] = str(idpel.group(1).strip())

        tul = re.search(r'NO\. TUL\s*:\s*([A-Z0-9/\-]+)', blok)
        if tul: data['Nomor TUL'] = tul.group(1).strip()

        nama = re.search(r'Nama\s*:\s*(.+)', blok)
        if nama: data['Nama'] = nama.group(1).strip()

        kddk = re.search(r'Kode Kedudukan\s*:\s*([A-Z0-9]+)', blok)
        if kddk: data['KDDK'] = kddk.group(1).strip()

        gardu = re.search(r'Gardu\s*/?\s*Tiang\s*:\s*(.*?)(?=\s{2,}|\s+Loket\s*:|\n|\r|$)', blok, re.IGNORECASE)
        if gardu: data['Gardu/Tiang'] = gardu.group(1).strip()

        loket = re.search(r'Loket\s*:\s*(.*?)(?=\s{2,}|\s+Tarip|\s+Tarif|\s+Alamat|\s+Kelompok|\n|\r|$)', blok, re.IGNORECASE)
        if loket: 
            val_loket = loket.group(1).strip()
            if "Tarip" in val_loket or "Kelompok" in val_loket or "Daya" in val_loket: val_loket = ""
            data['Loket'] = val_loket

        alamat = re.search(r'Alamat\s*:\s*(.+)', blok)
        if alamat: data['Alamat'] = alamat.group(1).strip()

        meter = re.search(r'Nomor Meter\s*:\s*([A-Z0-9]+)', blok, re.IGNORECASE)
        if meter: data['Nomor Meter'] = str(meter.group(1).strip())

        tarif_match = re.search(r'Tarip / Daya\s*:\s*(.+?)\s+Kelompok\s*:\s*([^\n]+)', blok)
        if tarif_match:
            data['Tarif/Daya'] = tarif_match.group(1).strip()
            data['Kelompok'] = tarif_match.group(2).strip()
        else:
            tarif = re.search(r'Tarip / Daya\s*:\s*([A-Z0-9/ ]+)', blok)
            if tarif: data['Tarif/Daya'] = tarif.group(1).strip()
            data['Kelompok'] = "1"

        rek = re.search(r'Rekening\s*:\s*(.+?)\s*Rp\.\s*:\s*[^0-9]*([\d,]+)', blok)
        if rek:
            data['Bulan Rekening'] = rek.group(1).strip()
            val_rek = rek.group(2).replace(',', '').replace('.', '').strip()
            data['Jumlah Rekening'] = int(val_rek) if val_rek.isdigit() else 0

        denda = re.search(r'Jumlah Biaya Keterlambatan s\.d bulan\s*:\s*(.+?)\s*Rp\.\s*:\s*[^0-9]*([\d,]+)', blok)
        if denda:
            data['Bulan Keterlambatan'] = denda.group(1).strip()
            val_denda = denda.group(2).replace(',', '').replace('.', '').strip()
            data['Jumlah Denda'] = int(val_denda) if val_denda.isdigit() else 0

        tunggakan = re.search(r'Jumlah Tunggakan.*?Rp\.\s*:\s*[^0-9]*([\d,]+)', blok)
        if tunggakan:
            val_tung = tunggakan.group(1).replace(',', '').replace('.', '').strip()
            data['Jumlah Tunggakan'] = int(val_tung) if val_tung.isdigit() else 0

        tgl_file, mgr_file = ekstrak_tgl_dan_manager_iconprn(blok)
        data['Tanggal Cetak'] = tgl_file
        data['Nama Manager'] = mgr_file

        data['petugas'] = tentukan_petugas_universal(data['IDPEL'], data['Tarif/Daya'], data['KDDK'], cfg)
        hasil.append(data)
    return hasil

STANDAR_KOLOM_TUL = {
    "IDPEL": ["idpel", "id pelanggan", "id_pelanggan", "no pelanggan"],
    "Nomor TUL": ["nomor tul", "no tul", "no. tul", "nomor_tul"],
    "Nama": ["nama", "nama pelanggan", "nama_pelanggan"],
    "KDDK": ["kddk", "kode kedudukan", "kedudukan", "koked"],
    "Gardu/Tiang": ["gardu/tiang", "gardu", "nama gardu/tiang", "gardutiang", "tiang"],
    "Loket": ["loket", "kode loket"],
    "Alamat": ["alamat", "alamat pelanggan"],
    "Nomor Meter": ["nomor meter", "no meter", "nomor_meter", "nomormeter", "nomorkwh"],
    "Tarif/Daya": ["tarif/daya", "tarip / daya", "tarifdaya", "tarif", "daya"],
    "Kelompok": ["kelompok", "klp"],
    "Bulan Rekening": ["bulan rekening", "bulan_rekening", "rekening", "blth"],
    "Bulan Keterlambatan": ["bulan keterlambatan", "bulan_keterlambatan", "keterlambatan"],
    "Jumlah Rekening": ["jumlah rekening", "jumlah_rekening", "jumlah_rekening_", "rp rekening", "tagihan", "rptag"],
    "Jumlah Denda": ["jumlah denda", "jumlah_denda", "jumlah_denda_", "denda", "bk", "biaya keterlambatan"],
    "Jumlah Tunggakan": ["jumlah tunggakan", "jumlah_tunggakan", "jumlah_tunggakan_", "total", "total tunggakan"],
    "Tanggal Cetak": ["tanggal cetak", "tgl cetak", "tgl_cetak", "tanggal_cetak"],
    "Nama Manager": ["nama manager", "nama_manager", "nama pejabat", "pejabat", "manager", "manajer"],
    "petugas": ["petugas", "kode petugas", "nama petugas", "cater", "rbm"]
}

def deteksi_kolom_otomatis(df_cols):
    mapping = {}
    cols_lower = {c.strip().lower(): c for c in df_cols}
    for target, kandidat_list in STANDAR_KOLOM_TUL.items():
        found = None
        for k in kandidat_list:
            if k in cols_lower:
                found = cols_lower[k]
                break
        if not found:
            for c_low, c_orig in cols_lower.items():
                if any(k in c_low for k in kandidat_list):
                    found = c_orig
                    break
        mapping[target] = found
    return mapping

# --- FUNGSI GENERATOR ESC/P DOT MATRIX ---
def get_printer_init_code(printer_choice, page_lines=44):
    ESC = "\x1b"
    base = ""
    if "LQ-2190" in printer_choice: base = f"{ESC}g{ESC}0"
    elif "17 CPI" in printer_choice: base = f"{ESC}P\x0f{ESC}0"
    else: base = f"{ESC}M\x12{ESC}0"
    return f"{base}{ESC}C{chr(page_lines)}"

def format_rupiah(val):
    try:
        if pd.isna(val) or str(val).strip() == "": return "0"
        bersih = str(val).replace(".", "").replace(",", "").strip()
        return f"{int(float(bersih)):,}".replace(",", ".")
    except Exception:
        return str(val)

def get_cpi_value(printer_choice):
    if "LQ-2190" in printer_choice: return 15.0
    elif "17 CPI" in printer_choice: return 17.14
    else: return 12.0

def shift_line(text, offset_x, cpi=15.0):
    if not text: return ""
    int_shift = math.floor(float(offset_x))
    frac_shift = float(offset_x) - int_shift
    
    if int_shift > 0: shifted = (" " * int_shift) + text
    elif int_shift < 0:
        leading = len(text) - len(text.lstrip(" "))
        shifted = text[min(abs(int_shift), leading):]
    else: shifted = text

    if frac_shift > 1e-6:
        units = int(round(frac_shift * (60.0 / cpi)))
        if units > 0:
            nL = units % 256
            nH = units // 256
            shifted = f"\x1b${chr(nL)}{chr(nH)}" + shifted
    return shifted

def ambil_nilai(row, col_map, key, default=""):
    if col_map is None:
        val = row.get(key, default)
        if pd.isna(val): return default
        return str(val).strip()
    nama_kolom = col_map.get(key)
    if nama_kolom and nama_kolom in row and pd.notna(row[nama_kolom]):
        return str(row[nama_kolom]).strip()
    return default

def buat_isian_blangko(
    row, col_map, init_code, kota, tgl, jab, manager,
    cetak_kota=False, cetak_tgl=True, cetak_jab=False, cetak_mgr=True,
    geser_kota_x=0.0, geser_tgl=8.0, geser_kota_tgl_y=0,
    geser_jab_x=0.0, geser_jab_y=0,
    geser_mgr_x=0.0, geser_mgr_y=0,
    offset_x=0.0, offset_y=0.0, page_lines=44, printer_choice="", page_idx=0,
    geser_koked=0, geser_rptag=0, geser_bk=0, geser_total=0
):
    ESC = "\x1b"
    BOLD_ON = f"{ESC}E"
    BOLD_OFF = f"{ESC}F"
    cpi = get_cpi_value(printer_choice)

    no_tul = ambil_nilai(row, col_map, "Nomor TUL")
    nama = ambil_nilai(row, col_map, "Nama")[:33]
    idpel = ambil_nilai(row, col_map, "IDPEL")
    kddk = ambil_nilai(row, col_map, "KDDK")
    alamat = ambil_nilai(row, col_map, "Alamat")[:50]
    no_meter = ambil_nilai(row, col_map, "Nomor Meter")
    gardu = ambil_nilai(row, col_map, "Gardu/Tiang")
    loket = ambil_nilai(row, col_map, "Loket")
    tarif = ambil_nilai(row, col_map, "Tarif/Daya")
    kelompok = ambil_nilai(row, col_map, "Kelompok", "0")
    bln_rek = ambil_nilai(row, col_map, "Bulan Rekening")
    bln_lambat = ambil_nilai(row, col_map, "Bulan Keterlambatan")

    rp_rek = format_rupiah(ambil_nilai(row, col_map, "Jumlah Rekening", "0")).rjust(15)
    rp_denda = format_rupiah(ambil_nilai(row, col_map, "Jumlah Denda", "0")).rjust(15)
    rp_total = format_rupiah(ambil_nilai(row, col_map, "Jumlah Tunggakan", "0")).rjust(15)

    raw_lines = [""] * page_lines
    int_y = math.floor(float(offset_y))
    frac_y = float(offset_y) - int_y

    def set_line(idx, content, extra_x=0.0):
        target = idx + int_y
        if 0 <= target < page_lines:
            raw_lines[target] = shift_line(content, float(offset_x) + float(extra_x), cpi=cpi)

    w_koked = max(1, 58 + int(geser_koked))
    w_rptag = max(1, 62 + int(geser_rptag))
    w_bk    = max(1, 35 + int(geser_bk))
    w_total = max(0, 74 + int(geser_total))

    set_line(1,  f"{'':<73}{no_tul}")
    set_line(7,  f"{'':<21}{nama}")
    set_line(8,  f"{'':<21}{idpel:<{w_koked}}{kddk}")
    set_line(9,  f"{'':<21}{alamat}")
    set_line(10, f"{'':<21}{no_meter}")
    set_line(11, f"{'':<21}{gardu:<53}{loket}")
    set_line(12, f"{'':<21}{tarif:<53}{kelompok}")
    
    set_line(14, f"{'':<12}{bln_rek:<{w_rptag}}{rp_rek}")
    set_line(15, f"{'':<39}{bln_lambat:<{w_bk}}{rp_denda}")
    set_line(17, f"{'':<{w_total}}{rp_total}")
    
    if cetak_kota and cetak_tgl:
        teks_kota_tgl = f"{kota}, {tgl}"
        x_kota_tgl = float(geser_kota_x) + float(geser_tgl)
    elif cetak_kota and not cetak_tgl:
        teks_kota_tgl = f"{kota}"
        x_kota_tgl = float(geser_kota_x)
    elif not cetak_kota and cetak_tgl:
        teks_kota_tgl = f"{tgl}"
        x_kota_tgl = float(geser_tgl)
    else:
        teks_kota_tgl = ""
        x_kota_tgl = 0.0

    if teks_kota_tgl:
        set_line(30 + int(geser_kota_tgl_y), f"{'':<64}{teks_kota_tgl}", extra_x=x_kota_tgl)
        
    if cetak_jab and str(jab).strip():
        set_line(31 + int(geser_jab_y), f"{'':<69}{jab}", extra_x=geser_jab_x)
        
    if cetak_mgr and str(manager).strip():
        set_line(36 + int(geser_mgr_y), f"{'':<64}{BOLD_ON}{manager}{BOLD_OFF}", extra_x=geser_mgr_x)

    last_idx = 0
    for i in range(page_lines - 1, -1, -1):
        if raw_lines[i] != "":
            last_idx = i
            break
            
    output_lines = raw_lines[:last_idx + 1]

    if frac_y > 1e-6:
        if "LQ-2190" in printer_choice: line_units = 23
        else: line_units = 27
            
        n_down = int(round(frac_y * line_units))
        if n_down > 0:
            output_lines[0] = f"{ESC}J{chr(n_down)}" + output_lines[0]

    output_lines[0] = init_code + output_lines[0]
    
    return "\r\n".join(output_lines) + "\r\x0C"

def buat_blangko_dan_isi(
    row, col_map, init_code, up3, ulp, kota, tgl, jab, manager, page_lines=44,
    cetak_kota=True, cetak_tgl=True, cetak_jab=True, cetak_mgr=True
):
    ESC = "\x1b"
    BOLD_ON = f"{ESC}E"
    BOLD_OFF = f"{ESC}F"

    no_tul = ambil_nilai(row, col_map, "Nomor TUL")
    nama = ambil_nilai(row, col_map, "Nama")[:33]
    idpel = ambil_nilai(row, col_map, "IDPEL")
    kddk = ambil_nilai(row, col_map, "KDDK")
    alamat = ambil_nilai(row, col_map, "Alamat")[:50]
    no_meter = ambil_nilai(row, col_map, "Nomor Meter")
    gardu = ambil_nilai(row, col_map, "Gardu/Tiang")
    loket = ambil_nilai(row, col_map, "Loket")
    tarif = ambil_nilai(row, col_map, "Tarif/Daya")
    kelompok = ambil_nilai(row, col_map, "Kelompok", "0")
    bln_rek = ambil_nilai(row, col_map, "Bulan Rekening")
    bln_lambat = ambil_nilai(row, col_map, "Bulan Keterlambatan")

    rp_rek = format_rupiah(ambil_nilai(row, col_map, "Jumlah Rekening", "0")).rjust(15)
    rp_denda = format_rupiah(ambil_nilai(row, col_map, "Jumlah Denda", "0")).rjust(15)
    rp_total = format_rupiah(ambil_nilai(row, col_map, "Jumlah Tunggakan", "0")).rjust(15)

    if cetak_kota and cetak_tgl: baris_kota_tgl = f"                                                                {kota}, {tgl}"
    elif cetak_kota: baris_kota_tgl = f"                                                                {kota}"
    elif cetak_tgl: baris_kota_tgl = f"                                                                {tgl}"
    else: baris_kota_tgl = ""

    baris_jab = f"                                                                     {jab}" if cetak_jab else ""
    baris_mgr = f"|------------------------------------------------------|        {BOLD_ON}{manager}{BOLD_OFF}" if cetak_mgr else "|------------------------------------------------------|"

    lines = [
        f"{init_code}PT. PLN (PERSERO) UID JAWA TENGAH DAN DIY",
        f"{up3:<62}NO. TUL :  {no_tul}",
        f"{ulp}",
        "",
        "             PEMBERITAHUAN PELAKSANAAN PEMUTUSAN SEMENTARA SAMBUNGAN TENAGA LISTRIK             ",
        "             ======================================================================             ",
        "Kepada Yth. ",
        f"Nama              :  {nama}",
        f"ID. Pelanggan     :  {idpel:<42}Kode Kedudukan : {kddk}",
        f"Alamat            :  {alamat}",
        f"Nomor Meter       :  {no_meter}",
        f"Nama Gardu/Tiang  :  {gardu:<44}Loket    : {loket}",
        f"Tarip / Daya      :  {tarif:<42}Kelompok : {kelompok}",
        "",
        f"Rekening :  {bln_rek:<55}Rp. : {rp_rek}",
        f"Jumlah Biaya Keterlambatan s.d bulan : {bln_lambat:<28}Rp. : {rp_denda}",
        "                                                                       ---------------",
        f"Jumlah Tunggakan (belum termasuk biaya Administrasi)               Rp. : {rp_total}",
        "",
        "   Dengan ini diberitahukan dengan hormat bahwa pada hari ini aliran listrik di rumah/alamat seperti tersebut diatas   ",
        "terpaksa diputus untuk sementara karena rekening listrik belum dilunasi pada waktu yang telah ditetapkan.",
        "Penyambungan kembali akan dilakukan pada setiap hari jam kerja apabila rekening serta biaya keterlambatan dilunasi",
        "di tempat penerimaan pembayaran rekening listrik, kantor pos, atau bank yang ditunjuk oleh PLN.                       ",
        "   Apabila dalam jangka waktu 60 hari terhitung sejak dilakukan pemutusan sementara tunggakan belum dilunasi,         ",
        "maka instalasi milik PLN akan dibongkar, dan penyambungan kembali dapat dilaksanakan setelah Saudara menyelesaikan    ",
        "Biaya Penyambungan yang diperlakukan sebagai sambungan baru serta tetap diwajibkan membayar tagihan listrik           ",
        "yang belum dilunasi beserta dendanya.                     ",
        "",
        "UNTUK MENGHINDARI RESIKO, MOHON TIDAK TITIP PEMBAYARAN REKENING KEPADA PETUGAS",
        "",
        baris_kota_tgl,
        baris_jab,
        "",
        "|------------------------------------------------------|",
        "|       PADA WAKTU MELAKUKAN PEMBAYARAN DIMOHON        |",
        "|         MENUNJUKKAN SURAT PEMBERITAHUAN INI          |",
        baris_mgr,
        "                              TGL  STAND PUTUS  PELANGGAN        ",
        "",
        "A5 TUL VI-01/PETUGAS PEMUTUS...... ... ... ... ...........                   ",
        "ABAIKAN PEMBERITAHUAN INI JIKA SUDAH MEMBAYAR TAGIHAN"
    ]
    
    while lines and lines[-1].strip() == "":
        lines.pop()
        
    return "\r\n".join(lines) + "\r\x0C"

def buat_blangko_kosong(init_code, up3, ulp, jml_lembar=50, page_lines=44):
    lines = [
        f"{init_code}PT. PLN (PERSERO) UID JAWA TENGAH DAN DIY",
        f"{up3:<62}NO. TUL :  ",
        f"{ulp}", "",
        "             PEMBERITAHUAN PELAKSANAAN PEMUTUSAN SEMENTARA SAMBUNGAN TENAGA LISTRIK             ",
        "             ======================================================================             ",
        "Kepada Yth. ",
        "Nama              :                                                  ",
        "ID. Pelanggan     :  \t\t                              Kode Kedudukan :     ",
        "Alamat            :                                                  ",
        "Nomor Meter       :                                                                ",
        "Nama Gardu/Tiang  :  \t                                      Loket    :              ",
        "Tarip / Daya      :  \t                                      Kelompok :               ", "",
        "Rekening :        \t\t\t\t                   Rp. :  ",
        "Jumlah Biaya Keterlambatan s.d bulan :                             Rp. :  ",
        "                                                                        ---------------",
        "Jumlah Tunggakan (belum termasuk biaya Administrasi)               Rp. :  ", "",
        "   Dengan ini diberitahukan dengan hormat bahwa pada hari ini aliran listrik di rumah/alamat seperti tersebut diatas   ",
        "terpaksa diputus untuk sementara karena rekening listrik belum dilunasi pada waktu yang telah ditetapkan.",
        "Penyambungan kembali akan dilakukan pada setiap hari jam kerja apabila rekening serta biaya keterlambatan dilunasi",
        "di tempat penerimaan pembayaran rekening listrik, kantor pos, atau bank yang ditunjuk oleh PLN.                       ",
        "   Apabila dalam jangka waktu 60 hari terhitung sejak dilakukan pemutusan sementara tunggakan belum dilunasi,         ",
        "maka instalasi milik PLN akan dibongkar, dan penyambungan kembali dapat dilaksanakan setelah Saudara menyelesaikan    ",
        "Biaya Penyambungan yang diperlakukan sebagai sambungan baru serta tetap diwajibkan membayar tagihan listrik           ",
        "yang belum dilunasi beserta dendanya.                     ", "",
        "UNTUK MENGHINDARI RESIKO, MOHON TIDAK TITIP PEMBAYARAN REKENING KEPADA PETUGAS", "",
        "                                                                           ",
        "                                                                               ", "",
        "|------------------------------------------------------|",
        "|       PADA WAKTU MELAKUKAN PEMBAYARAN DIMOHON        |",
        "|         MENUNJUKKAN SURAT PEMBERITAHUAN INI          |",
        "|------------------------------------------------------|",
        "                              TGL  STAND PUTUS  PELANGGAN        ", "",
        "A5 TUL VI-01/PETUGAS PEMUTUS...... ... ... ... ...........                   ",
        "ABAIKAN PEMBERITAHUAN INI JIKA SUDAH MEMBAYAR TAGIHAN"
    ]
    
    while lines and lines[-1].strip() == "":
        lines.pop()
        
    single_page = "\r\n".join(lines) + "\r\x0C"
    return single_page * jml_lembar


# --- FUNGSI GENERATOR PDF LASERJET (A4: 1 LEMBAR = 2 BAGIAN ATAS & BAWAH) ---
def gambar_satu_tul_pdf(
    c, y_top_mm, row, col_map, up3, ulp, kota, tgl, jab, manager,
    mode_pdf="lengkap",
    cetak_kota=True, cetak_tgl=True, cetak_jab=True, cetak_mgr=True,
    cfg=None
):
    cfg = cfg or {}
    pakai_courier = str(cfg.get("pdf_font", "")).startswith("Courier")
    font_reg = "Courier" if pakai_courier else "Helvetica"
    font_bold = "Courier-Bold" if pakai_courier else "Helvetica-Bold"

    cetak_template = mode_pdf in ("lengkap", "kosong")
    cetak_isi = mode_pdf in ("lengkap", "isi_saja")

    mx = float(cfg.get("pdf_margin_kiri", 0.0))
    my = float(cfg.get("pdf_margin_atas", 0.0))

    if mode_pdf == "isi_saja":
        mx += float(cfg.get("geser_kanan", 0.0)) * 1.693
        my += float(cfg.get("geser_bawah", 0.0)) * 3.175

    def px(x_mm):
        return (x_mm + mx) * mm

    def py(dy_mm):
        return (y_top_mm - (dy_mm + my)) * mm

    if cetak_isi and row is not None:
        no_tul = ambil_nilai(row, col_map, "Nomor TUL")
        nama = ambil_nilai(row, col_map, "Nama")[:45]
        idpel = ambil_nilai(row, col_map, "IDPEL")
        kddk = ambil_nilai(row, col_map, "KDDK")
        alamat = ambil_nilai(row, col_map, "Alamat")[:65]
        no_meter = ambil_nilai(row, col_map, "Nomor Meter")
        gardu = ambil_nilai(row, col_map, "Gardu/Tiang")[:35]
        loket = ambil_nilai(row, col_map, "Loket")[:20]
        tarif = ambil_nilai(row, col_map, "Tarif/Daya")[:30]
        kelompok = ambil_nilai(row, col_map, "Kelompok", "0")
        bln_rek = ambil_nilai(row, col_map, "Bulan Rekening")
        bln_lambat = ambil_nilai(row, col_map, "Bulan Keterlambatan")

        rp_rek = format_rupiah(ambil_nilai(row, col_map, "Jumlah Rekening", "0"))
        rp_denda = format_rupiah(ambil_nilai(row, col_map, "Jumlah Denda", "0"))
        rp_total = format_rupiah(ambil_nilai(row, col_map, "Jumlah Tunggakan", "0"))
    else:
        no_tul = nama = idpel = kddk = alamat = no_meter = gardu = loket = tarif = kelompok = bln_rek = bln_lambat = ""
        rp_rek = rp_denda = rp_total = ""

    # Offset kolom khusus (aktif di semua mode PDF: lengkap & isi_saja, 1 spasi = 1.693 mm)
    off_koked = float(cfg.get("geser_koked", 0)) * 1.693
    off_rptag = float(cfg.get("geser_rptag", 0)) * 1.693
    off_bk    = float(cfg.get("geser_bk", 0)) * 1.693
    off_total = float(cfg.get("geser_total", 0)) * 1.693

    # --- 1. KOP & NO TUL ---
    if cetak_template:
        c.setFont(font_bold, 8.5)
        c.drawString(px(10), py(8.0), "PT. PLN (PERSERO) UID JAWA TENGAH DAN DIY")
        c.setFont(font_reg, 8.5)
        c.drawString(px(10), py(11.5), str(up3))
        c.drawString(px(10), py(15.0), str(ulp))
        c.drawString(px(126), py(11.5), "NO. TUL :")
    if cetak_isi:
        c.setFont(font_bold, 8.5)
        c.drawString(px(143), py(11.5), no_tul)

    # --- 2. JUDUL SURAT ---
    if cetak_template:
        c.setFont(font_bold, 9.0 if pakai_courier else 9.5)
        c.drawCentredString(px(105), py(21.0), "PEMBERITAHUAN PELAKSANAAN PEMUTUSAN SEMENTARA SAMBUNGAN TENAGA LISTRIK")
        c.setLineWidth(0.7)
        c.line(px(24), py(22.3), px(186), py(22.3))
        c.setLineWidth(0.4)
        c.line(px(24), py(23.1), px(186), py(23.1))

    # --- 3. DATA PELANGGAN ---
    c.setFont(font_reg, 8.0)
    if cetak_template:
        c.drawString(px(10), py(27.5), "Kepada Yth.")
        c.drawString(px(10), py(31.2), "Nama")
        c.drawString(px(40), py(31.2), ":")
        c.drawString(px(10), py(34.9), "ID. Pelanggan")
        c.drawString(px(40), py(34.9), ":")
        c.drawString(px(120), py(34.9), "Kode Kedudukan")
        c.drawString(px(146), py(34.9), ":")
        c.drawString(px(10), py(38.6), "Alamat")
        c.drawString(px(40), py(38.6), ":")
        c.drawString(px(10), py(42.3), "Nomor Meter")
        c.drawString(px(40), py(42.3), ":")
        c.drawString(px(10), py(46.0), "Nama Gardu/Tiang")
        c.drawString(px(40), py(46.0), ":")
        c.drawString(px(120), py(46.0), "Loket")
        c.drawString(px(146), py(46.0), ":")
        c.drawString(px(10), py(49.7), "Tarip / Daya")
        c.drawString(px(40), py(49.7), ":")
        c.drawString(px(120), py(49.7), "Kelompok")
        c.drawString(px(146), py(49.7), ":")

    if cetak_isi:
        c.setFont(font_bold, 8.0)
        c.drawString(px(43), py(31.2), nama)
        c.drawString(px(43), py(34.9), idpel)
        c.setFont(font_reg, 8.0)
        c.drawString(px(149 + off_koked), py(34.9), kddk)
        c.drawString(px(43), py(38.6), alamat)
        c.drawString(px(43), py(42.3), no_meter)
        c.drawString(px(43), py(46.0), gardu)
        c.drawString(px(149), py(46.0), loket)
        c.drawString(px(43), py(49.7), tarif)
        c.drawString(px(149), py(49.7), kelompok)

    # --- 4. RINCIAN TAGIHAN ---
    if cetak_template:
        c.setFont(font_reg, 8.0)
        c.drawString(px(10), py(55.0), "Rekening :")
        c.drawString(px(146), py(55.0), "Rp. :")
        c.drawString(px(10), py(58.8), "Jumlah Biaya Keterlambatan s.d bulan :")
        c.drawString(px(146), py(58.8), "Rp. :")
        c.setLineWidth(0.5)
        line_x2 = max(164.0, 192.0 + off_total)
        line_x1 = max(154.0, line_x2 - 36.0)
        c.line(px(line_x1), py(60.4), px(line_x2), py(60.4))
        c.drawString(px(10), py(64.2), "Jumlah Tunggakan (belum termasuk biaya Administrasi)")
        c.drawString(px(146), py(64.2), "Rp. :")

    if cetak_isi:
        c.setFont(font_reg, 8.0)
        c.drawString(px(29), py(55.0), bln_rek)
        c.drawRightString(px(192 + off_rptag), py(55.0), rp_rek)
        c.drawString(px(76), py(58.8), bln_lambat)
        c.drawRightString(px(192 + off_bk), py(58.8), rp_denda)
        c.setFont(font_bold, 8.5)
        c.drawRightString(px(192 + off_total), py(64.2), rp_total)

    # --- 5. PARAGRAF PEMBERITAHUAN ---
    if cetak_template:
        c.setFont(font_reg, 7.5)
        p1 = (
            "     Dengan ini diberitahukan dengan hormat bahwa pada hari ini aliran listrik di rumah/alamat seperti tersebut diatas "
            "terpaksa diputus untuk sementara karena rekening listrik belum dilunasi pada waktu yang telah ditetapkan. "
            "Penyambungan kembali akan dilakukan pada setiap hari jam kerja apabila rekening serta biaya keterlambatan dilunasi "
            "di tempat penerimaan pembayaran rekening listrik, kantor pos, atau bank yang ditunjuk oleh PLN."
        )
        p2 = (
            "     Apabila dalam jangka waktu 60 hari terhitung sejak dilakukan pemutusan sementara tunggakan belum dilunasi, "
            "maka instalasi milik PLN akan dibongkar, dan penyambungan kembali dapat dilaksanakan setelah Saudara menyelesaikan "
            "Biaya Penyambungan yang diperlakukan sebagai sambungan baru serta tetap diwajibkan membayar tagihan listrik "
            "yang belum dilunasi beserta dendanya."
        )
        curr_y = 69.5
        for line in simpleSplit(p1, font_reg, 7.5, 182 * mm):
            c.drawString(px(10), py(curr_y), line)
            curr_y += 3.1
        curr_y += 1.2
        for line in simpleSplit(p2, font_reg, 7.5, 182 * mm):
            c.drawString(px(10), py(curr_y), line)
            curr_y += 3.1

        c.setFont(font_bold, 7.6)
        c.drawString(px(10), py(max(curr_y + 2.0, 98.5)), "UNTUK MENGHINDARI RESIKO, MOHON TIDAK TITIP PEMBAYARAN REKENING KEPADA PETUGAS")

    # --- 6. KOTAK PERHATIAN & TANDA TANGAN ---
    if cetak_template:
        c.setLineWidth(0.6)
        c.rect(px(10), py(126.5), 100 * mm, 14.5 * mm)
        c.setFont(font_bold, 7.5)
        c.drawCentredString(px(60), py(117.5), "PADA WAKTU MELAKUKAN PEMBAYARAN DIMOHON")
        c.drawCentredString(px(60), py(122.2), "MENUNJUKKAN SURAT PEMBERITAHUAN INI")

    if cetak_isi:
        if cetak_kota and cetak_tgl:
            teks_kota_tgl = f"{kota}, {tgl}"
            x_kt_off = (float(cfg.get("geser_kota_x", 0.0)) + float(cfg.get("geser_tgl", 0.0))) * 1.693 if mode_pdf == "isi_saja" else 0.0
        elif cetak_kota:
            teks_kota_tgl = f"{kota}"
            x_kt_off = float(cfg.get("geser_kota_x", 0.0)) * 1.693 if mode_pdf == "isi_saja" else 0.0
        elif cetak_tgl:
            teks_kota_tgl = f"{tgl}"
            x_kt_off = float(cfg.get("geser_tgl", 0.0)) * 1.693 if mode_pdf == "isi_saja" else 0.0
        else:
            teks_kota_tgl = ""
            x_kt_off = 0.0

        dy_kt_off = float(cfg.get("geser_kota_tgl_y", 0)) * 3.175 if mode_pdf == "isi_saja" else 0.0
        x_jb_off  = float(cfg.get("geser_jab_x", 0.0)) * 1.693 if mode_pdf == "isi_saja" else 0.0
        dy_jb_off = float(cfg.get("geser_jab_y", 0)) * 3.175 if mode_pdf == "isi_saja" else 0.0
        x_mg_off  = float(cfg.get("geser_mgr_x", 0.0)) * 1.693 if mode_pdf == "isi_saja" else 0.0
        dy_mg_off = float(cfg.get("geser_mgr_y", 0)) * 3.175 if mode_pdf == "isi_saja" else 0.0

        c.setFont(font_reg, 8.0)
        if teks_kota_tgl:
            c.drawCentredString(px(156 + x_kt_off), py(105.0 + dy_kt_off), teks_kota_tgl)
        if cetak_jab and str(jab).strip():
            c.drawCentredString(px(156 + x_jb_off), py(109.0 + dy_jb_off), str(jab))
        if cetak_mgr and str(manager).strip():
            c.setFont(font_bold, 8.5)
            c.drawCentredString(px(156 + x_mg_off), py(125.0 + dy_mg_off), str(manager))

    # --- 7. FOOTER PETUGAS PEMUTUS ---
    if cetak_template:
        c.setFont(font_reg, 7.5)
        dots_tgl = "." * (14 if pakai_courier else 30)
        dots_stand = "." * (16 if pakai_courier else 35)
        dots_plg = "." * (16 if pakai_courier else 35)

        c.drawCentredString(px(71), py(132.5), "TGL")
        c.drawCentredString(px(103), py(132.5), "STAND PUTUS")
        c.drawCentredString(px(137), py(132.5), "PELANGGAN")

        c.drawString(px(10), py(137.5), "A5 TUL VI-01/PETUGAS PEMUTUS")
        c.drawCentredString(px(71), py(137.5), dots_tgl)
        c.drawCentredString(px(103), py(137.5), dots_stand)
        c.drawCentredString(px(137), py(137.5), dots_plg)

        c.setFont(font_bold, 7.5)
        c.drawString(px(10), py(142.0), "ABAIKAN PEMBERITAHUAN INI JIKA SUDAH MEMBAYAR TAGIHAN")


def buat_pdf_tul_a4_2up(
    df_target, col_map, up3, ulp, kota, tgl, jab, manager,
    mode_pdf="lengkap",
    cetak_kota=True, cetak_tgl=True, cetak_jab=True, cetak_mgr=True,
    cfg=None
):
    cfg = cfg or {}
    buf = io.BytesIO()
    c = rl_canvas.Canvas(buf, pagesize=A4)
    garis_potong = bool(cfg.get("pdf_garis_potong", True)) and (mode_pdf != "isi_saja")
    pakai_tgl_file = bool(cfg.get("pakai_tgl_file", True))
    pakai_mgr_file = bool(cfg.get("pakai_mgr_file", True))

    rows_list = [r for _, r in df_target.iterrows()]
    total = len(rows_list)

    for i, baris in enumerate(rows_list):
        is_top = (i % 2 == 0)
        y_top_mm = 297.0 if is_top else 148.5

        tgl_row = ambil_nilai(baris, col_map, "Tanggal Cetak")
        mgr_row = ambil_nilai(baris, col_map, "Nama Manager")
        tgl_pakai = tgl_row if (pakai_tgl_file and tgl_row) else tgl
        mgr_pakai = mgr_row if (pakai_mgr_file and mgr_row) else manager

        gambar_satu_tul_pdf(
            c, y_top_mm, baris, col_map, up3, ulp, kota, tgl_pakai, jab, mgr_pakai,
            mode_pdf=mode_pdf,
            cetak_kota=cetak_kota, cetak_tgl=cetak_tgl, cetak_jab=cetak_jab, cetak_mgr=cetak_mgr,
            cfg=cfg
        )

        if is_top and garis_potong:
            c.saveState()
            c.setStrokeColorRGB(0.55, 0.55, 0.55)
            c.setLineWidth(0.5)
            c.setDash(4, 3)
            c.line(5 * mm, 148.5 * mm, 205 * mm, 148.5 * mm)
            c.restoreState()

        if (not is_top) or (i == total - 1):
            c.showPage()

    c.save()
    return buf.getvalue()


def buat_pdf_blangko_kosong_a4_2up(jml_bagian, up3, ulp, cfg=None):
    cfg = cfg or {}
    buf = io.BytesIO()
    c = rl_canvas.Canvas(buf, pagesize=A4)
    garis_potong = bool(cfg.get("pdf_garis_potong", True))

    for i in range(int(jml_bagian)):
        is_top = (i % 2 == 0)
        y_top_mm = 297.0 if is_top else 148.5

        gambar_satu_tul_pdf(
            c, y_top_mm, None, None, up3, ulp, "", "", "", "",
            mode_pdf="kosong",
            cetak_kota=False, cetak_tgl=False, cetak_jab=False, cetak_mgr=False,
            cfg=cfg
        )

        if is_top and garis_potong:
            c.saveState()
            c.setStrokeColorRGB(0.55, 0.55, 0.55)
            c.setLineWidth(0.5)
            c.setDash(4, 3)
            c.line(5 * mm, 148.5 * mm, 205 * mm, 148.5 * mm)
            c.restoreState()

        if (not is_top) or (i == int(jml_bagian) - 1):
            c.showPage()

    c.save()
    return buf.getvalue()


# ==========================================
# HEADER & PEMILIHAN PROFIL UNIT (ULP)
# ==========================================
st.title("🖨️ Aplikasi Cetak TUL VI-01 (Dot Matrix & LaserJet PDF A4)")

col_top1, col_top2, col_top3 = st.columns([2, 1.5, 1])
with col_top1:
    daftar_unit = list(st.session_state.db_unit.keys())
    idx_unit = daftar_unit.index(st.session_state.unit_aktif) if st.session_state.unit_aktif in daftar_unit else 0
    pilihan_unit = st.selectbox("🏢 Pilih Profil Unit (ULP):", daftar_unit, index=idx_unit)
    if pilihan_unit != st.session_state.unit_aktif:
        st.session_state.unit_aktif = pilihan_unit
        st.rerun()

with col_top2:
    nama_unit_baru = st.text_input("➕ Buat Profil Unit Baru (Misal: ULP KLATEN KOTA):", placeholder="Ketik nama ULP lalu klik Tambah")
with col_top3:
    st.write("")
    st.write("")
    if st.button("Tambah Unit Baru", use_container_width=True):
        nama_bersih = nama_unit_baru.strip().upper()
        if nama_bersih:
            if not nama_bersih.startswith("ULP "):
                nama_bersih = "ULP " + nama_bersih
            if nama_bersih not in st.session_state.db_unit:
                st.session_state.db_unit[nama_bersih] = buat_profil_standar(nama_bersih, is_tulung=False)
                save_all_profiles(st.session_state.db_unit)
            st.session_state.unit_aktif = nama_bersih
            st.rerun()

st.markdown("---")

cfg = st.session_state.db_unit[st.session_state.unit_aktif]
u_key = st.session_state.unit_aktif.replace(" ", "_")

col_kiri, col_kanan = st.columns([1.15, 2])

# ==========================================
# PANEL KIRI: PENGATURAN CETAK & KALIBRASI
# ==========================================
with col_kiri:
    st.subheader(f"⚙️ Pengaturan {st.session_state.unit_aktif}")
    
    opsi_mode = ["Tahap 2: Isi Blangko Saja", "Tahap 1 & 2 Sekaligus", "Tahap 1 Saja: Cetak Blangko Kosong"]
    idx_mode = opsi_mode.index(cfg["mode_cetak"]) if cfg["mode_cetak"] in opsi_mode else 0
    mode_cetak = st.radio("Pilih Tahap Pencetakan:", opsi_mode, index=idx_mode, key=f"mode_{u_key}")

    opsi_printer = [
        "Epson LQ-2190 (Standar Blangko 15 CPI - ESC g)",
        "Epson LX-310 / LX-300+II (9-Pin Condensed 17 CPI)",
        "Epson LX-310 / LX-300+II (9-Pin Elite 12 CPI)"
    ]
    idx_prt = opsi_printer.index(cfg["tipe_printer"]) if cfg["tipe_printer"] in opsi_printer else 0
    tipe_printer = st.selectbox("Pilih Printer Dot Matrix (Untuk .iconprn):", opsi_printer, index=idx_prt, key=f"prt_{u_key}")

    # 1. PENGATURAN UNIT & TANDA TANGAN
    with st.expander("✍️ Pengaturan Unit, Kota, Tgl, Jabatan & Pejabat", expanded=True):
        c_u1, c_u2 = st.columns(2)
        with c_u1: up3 = st.text_input("Nama UP3", value=cfg.get("up3", "UP3 KLATEN"), key=f"up3_{u_key}")
        with c_u2: ulp = st.text_input("Nama ULP", value=cfg.get("ulp", st.session_state.unit_aktif), key=f"ulp_{u_key}")
        
        st.markdown("---")
        st.caption("**1. Pengaturan Kota & Tanggal Cetak:**")
        c_kt1, c_kt2 = st.columns(2)
        with c_kt1:
            cetak_kota = st.checkbox("Cetak Kota", value=bool(cfg.get("cetak_kota", False)), key=f"ckota_{u_key}")
            kota_cetak = st.text_input("Nama Kota", value=cfg.get("kota_cetak", "TULUNG"), key=f"kota_{u_key}")
            geser_kota_x = st.number_input("Geser Kiri/Kanan Kota (Spasi):", min_value=-30.0, max_value=30.0, value=float(cfg.get("geser_kota_x", 0.0)), step=0.5, format="%.2f", key=f"gkx_{u_key}")
        with c_kt2:
            cetak_tgl = st.checkbox("Cetak Tanggal", value=bool(cfg.get("cetak_tgl", True)), key=f"ctgl_{u_key}")
            pakai_tgl_file = st.checkbox("Pakai Tgl Cetak dari file (jika ada)", value=bool(cfg.get("pakai_tgl_file", True)), key=f"ptglf_{u_key}")
            zona_wib = timezone(timedelta(hours=7))
            tgl_hari_ini = datetime.now(zona_wib).strftime("%d-%m-%Y")
            tgl_cetak = st.text_input("Tanggal Cetak (Fallback/Manual)", value=tgl_hari_ini, key=f"tgl_{u_key}")
            geser_tgl = st.number_input("Geser Kiri/Kanan Tgl (Spasi):", min_value=-30.0, max_value=30.0, value=float(cfg.get("geser_tgl", 8.0)), step=0.5, format="%.2f", key=f"gtgl_{u_key}")
        geser_kota_tgl_y = st.number_input("Geser Turun/Naik Baris Kota & Tgl (Baris):", min_value=-10, max_value=10, value=int(cfg.get("geser_kota_tgl_y", 0)), step=1, key=f"gkty_{u_key}")

        st.markdown("---")
        st.caption("**2. Pengaturan Jabatan:**")
        cetak_jab = st.checkbox("Cetak Jabatan", value=bool(cfg.get("cetak_jab", False)), key=f"cjab_{u_key}")
        jabatan = st.text_input("Nama Jabatan", value=cfg.get("jabatan", "MANAGER"), key=f"jab_{u_key}")
        c_jb1, c_jb2 = st.columns(2)
        with c_jb1:
            geser_jab_x = st.number_input("Geser Kiri/Kanan Jabatan (Spasi):", min_value=-30.0, max_value=30.0, value=float(cfg.get("geser_jab_x", 0.0)), step=0.5, format="%.2f", key=f"gjx_{u_key}")
        with c_jb2:
            geser_jab_y = st.number_input("Geser Turun/Naik Jabatan (Baris):", min_value=-10, max_value=10, value=int(cfg.get("geser_jab_y", 0)), step=1, key=f"gjy_{u_key}")

        st.markdown("---")
        st.caption("**3. Pengaturan Nama Pejabat / Manager:**")
        c_cm1, c_cm2 = st.columns(2)
        with c_cm1:
            cetak_mgr = st.checkbox("Cetak Nama Pejabat", value=bool(cfg.get("cetak_mgr", True)), key=f"cmgr_{u_key}")
        with c_cm2:
            pakai_mgr_file = st.checkbox("Pakai Nama Manager dari file", value=bool(cfg.get("pakai_mgr_file", True)), key=f"pmgrf_{u_key}")
        nama_manager = st.text_input("Nama Pejabat / Manager (Fallback/Manual)", value=cfg.get("nama_manager", "MARTONO AJI PRABOWO"), key=f"mgr_{u_key}")
        c_mg1, c_mg2 = st.columns(2)
        with c_mg1:
            geser_mgr_x = st.number_input("Geser Kiri/Kanan Nama (Spasi):", min_value=-30.0, max_value=30.0, value=float(cfg.get("geser_mgr_x", 0.0)), step=0.5, format="%.2f", key=f"gmx_{u_key}")
        with c_mg2:
            geser_mgr_y = st.number_input("Geser Turun/Naik Nama (Baris):", min_value=-10, max_value=10, value=int(cfg.get("geser_mgr_y", 0)), step=1, key=f"gmy_{u_key}")

    # 2. PENGATURAN PDF LASERJET (A4 2 BAGIAN)
    with st.expander("📄 Pengaturan PDF LaserJet (Kertas A4 - 2 Bagian)"):
        opsi_font_pdf = ["Helvetica (Rapi / LaserJet)", "Courier (Monospace / Klasik)"]
        idx_fpdf = opsi_font_pdf.index(cfg.get("pdf_font")) if cfg.get("pdf_font") in opsi_font_pdf else 0
        pdf_font = st.selectbox("Jenis Font PDF:", opsi_font_pdf, index=idx_fpdf, key=f"pfnt_{u_key}")
        pdf_garis_potong = st.checkbox("Tampilkan Garis Potong Tengah (Putus-Putus)", value=bool(cfg.get("pdf_garis_potong", True)), key=f"pgpt_{u_key}")
        c_pm1, c_pm2 = st.columns(2)
        with c_pm1:
            pdf_margin_kiri = st.number_input("Geser Kanan/Kiri PDF (mm):", min_value=-20.0, max_value=20.0, value=float(cfg.get("pdf_margin_kiri", 0.0)), step=0.5, format="%.1f", key=f"pmk_{u_key}")
        with c_pm2:
            pdf_margin_atas = st.number_input("Geser Turun/Naik PDF (mm):", min_value=-20.0, max_value=20.0, value=float(cfg.get("pdf_margin_atas", 0.0)), step=0.5, format="%.1f", key=f"pma_{u_key}")
        st.caption("💡 Untuk cetak di kertas A4 polos via LaserJet, pilih **Tahap 1 & 2 Sekaligus** agar blangko dan isi tercetak lengkap (2 surat per 1 lembar A4).")

    # 3. KALIBRASI POSISI KERTAS & KOLOM (DOT MATRIX & PDF)
    with st.expander("📐 Kalibrasi Posisi Kertas & Kolom Khusus"):
        geser_kanan = st.number_input("Geser Kanan/Kiri Semua Teks (Spasi):", min_value=-15.0, max_value=30.0, value=float(cfg.get("geser_kanan", 0.0)), step=0.5, format="%.2f", key=f"gkanan_{u_key}")
        geser_bawah = st.number_input("Geser Turun/Naik Semua Teks (Baris):", min_value=-5.0, max_value=10.0, value=float(cfg.get("geser_bawah", 0.0)), step=0.5, format="%.2f", key=f"gbawah_{u_key}")
        tinggi_halaman = st.number_input("Jumlah Baris per Lembar:", min_value=30, max_value=66, value=int(cfg.get("tinggi_halaman", 44)), key=f"tinggi_{u_key}")
        st.markdown("---")
        st.caption("**Pengaturan Posisi Kolom Khusus (Spasi Kiri/Kanan — Aktif di Dot Matrix & PDF):**")
        geser_koked = st.number_input("Geser Posisi Koked (KDDK):", min_value=-30, max_value=30, value=int(cfg.get("geser_koked", 0)), step=1, key=f"gkoked_{u_key}")
        geser_rptag = st.number_input("Geser Posisi RpTag (Jumlah Rekening):", min_value=-30, max_value=30, value=int(cfg.get("geser_rptag", 0)), step=1, key=f"grptag_{u_key}")
        geser_bk = st.number_input("Geser Posisi Biaya Keterlambatan:", min_value=-30, max_value=30, value=int(cfg.get("geser_bk", 0)), step=1, key=f"gbk_{u_key}")
        geser_total = st.number_input("Geser Posisi Jumlah Total:", min_value=-30, max_value=30, value=int(cfg.get("geser_total", 0)), step=1, key=f"gtot_{u_key}")

    # Update perubahan pengaturan dasar secara otomatis
    cfg.update({
        "up3": up3, "ulp": ulp,
        "mode_cetak": mode_cetak, "tipe_printer": tipe_printer,
        "geser_kanan": geser_kanan, "geser_bawah": geser_bawah, "tinggi_halaman": tinggi_halaman,
        "geser_koked": geser_koked, "geser_rptag": geser_rptag, "geser_bk": geser_bk, "geser_total": geser_total,
        "cetak_kota": cetak_kota, "kota_cetak": kota_cetak, "geser_kota_x": geser_kota_x,
        "cetak_tgl": cetak_tgl, "pakai_tgl_file": pakai_tgl_file, "geser_tgl": geser_tgl, "geser_kota_tgl_y": geser_kota_tgl_y,
        "cetak_jab": cetak_jab, "jabatan": jabatan, "geser_jab_x": geser_jab_x, "geser_jab_y": geser_jab_y,
        "cetak_mgr": cetak_mgr, "pakai_mgr_file": pakai_mgr_file, "nama_manager": nama_manager, "geser_mgr_x": geser_mgr_x, "geser_mgr_y": geser_mgr_y,
        "pdf_font": pdf_font, "pdf_garis_potong": pdf_garis_potong,
        "pdf_margin_kiri": pdf_margin_kiri, "pdf_margin_atas": pdf_margin_atas,
    })
    save_all_profiles(st.session_state.db_unit)

    # 4. BACKUP / RESTORE PROFIL JSON
    with st.expander("💾 Download / Upload Backup Pengaturan (.json)"):
        st.caption("Cadangkan pengaturan unit Anda ke komputer agar aman kapan saja:")
        st.download_button(
            f"⬇️ Download Profil {st.session_state.unit_aktif} (.json)",
            data=json.dumps(cfg, indent=4, ensure_ascii=False).encode("utf-8"),
            file_name=f"Profil_{u_key}.json",
            mime="application/json",
            use_container_width=True
        )
        file_profil = st.file_uploader("⬆️ Pulihkan dari File Profil (.json)", type=["json"], key=f"up_prof_{u_key}")
        if file_profil is not None:
            try:
                loaded_prof = json.load(file_profil)
                st.session_state.db_unit[st.session_state.unit_aktif].update(loaded_prof)
                save_all_profiles(st.session_state.db_unit)
                st.success("✅ Profil berhasil dipulihkan!")
                st.rerun()
            except Exception as e:
                st.error(f"Gagal memuat profil: {e}")


# ==========================================
# PANEL KANAN: UPLOAD DATA, ATUR PETUGAS & CETAK
# ==========================================
with col_kanan:
    init_esc = get_printer_init_code(tipe_printer, tinggi_halaman)
    
    if "Tahap 1 Saja" in mode_cetak:
        st.subheader("📄 Cetak Blangko Kosong (.iconprn & PDF A4)")
        jml = st.number_input("Jumlah Bagian/Surat Blangko:", min_value=1, max_value=1000, value=50)
        jml_a4_kosong = math.ceil(jml / 2)
        raw_blanko = buat_blangko_kosong(init_esc, up3, ulp, jml, tinggi_halaman)

        cb1, cb2 = st.columns(2)
        with cb1:
            st.download_button(
                label=f"🖨️ Dot Matrix: BLANKO_{jml}_LBR.iconprn",
                data=raw_blanko.encode("latin1", errors="replace"),
                file_name=f"BLANKO_{jml}_LEMBAR.iconprn",
                mime="application/octet-stream",
                use_container_width=True
            )
        with cb2:
            if REPORTLAB_SUPPORT:
                pdf_blanko = buat_pdf_blangko_kosong_a4_2up(jml, up3, ulp, cfg)
                st.download_button(
                    label=f"📄 LaserJet PDF A4 ({jml_a4_kosong} Lembar A4 / {jml} Bagian)",
                    data=pdf_blanko,
                    file_name=f"BLANKO_TUL_A4_{jml}_BAGIAN.pdf",
                    mime="application/pdf",
                    type="primary",
                    use_container_width=True
                )
            else:
                st.error("⚠️ Library `reportlab` belum terpasang. Tambahkan `reportlab` di file `requirements.txt`.")
    else:
        st.subheader("📂 1. Upload File Tagihan (.iconprn / .xlsx / .zip)")
        uploaded_files = st.file_uploader(
            "Upload File Data (Bisa langsung banyak file .iconprn, .zip, atau .xlsx)",
            type=["xlsx", "xls", "iconprn", "prn", "zip"],
            accept_multiple_files=True
        )

        # Ekstrak daftar kode KDDK unik dari file yang di-upload untuk memudahkan pengisian tabel petugas
        kddk_terdeteksi_di_file = set()
        df_t12 = None
        col_map_final = None
        semua_data_iconprn = []
        excel_uploaded = False

        if uploaded_files:
            with st.spinner("Memproses file masukan..."):
                for uploaded_file in uploaded_files:
                    nama_file = uploaded_file.name.lower()
                    if nama_file.endswith(('.xlsx', '.xls')):
                        excel_uploaded = True
                    elif nama_file.endswith('.zip'):
                        with zipfile.ZipFile(uploaded_file, 'r') as z:
                            for z_name in z.namelist():
                                if z_name.lower().endswith(('.iconprn', '.prn', '.txt')):
                                    teks_mentah = z.read(z_name).decode('latin1', errors='ignore')
                                    semua_data_iconprn.extend(baca_data_dari_iconprn_tul(teks_mentah, cfg))
                    else:
                        teks_mentah = uploaded_file.getvalue().decode('latin1', errors='ignore')
                        semua_data_iconprn.extend(baca_data_dari_iconprn_tul(teks_mentah, cfg))

            if semua_data_iconprn:
                for d in semua_data_iconprn:
                    kd = ekstrak_kode_rbm(d.get("KDDK", ""), cfg.get("posisi_kddk_awal", 4), cfg.get("posisi_kddk_akhir", 6))
                    if kd: kddk_terdeteksi_di_file.add(kd)

        # ==========================================
        # PENGATURAN TABEL PEMBAGIAN PETUGAS & IDPEL KHUSUS
        # ==========================================
        with st.expander("👷 2. Atur Pembagian Kode Petugas & IDPEL Khusus (Auto-Save)", expanded=False):
            st.info(
                "📌 **Urutan Prioritas Penentuan Petugas:**\n"
                "1. **Tabel IDPEL Khusus** *(Prioritas Tertinggi — Meskipun daya > 33.000 VA / dibaca PLN atau KDDK berbeda, jika IDPEL terdaftar di tabel ini maka otomatis masuk ke petugas yang ditentukan)*.\n"
                "2. **Daya > Batas Daya PLN (33.000 VA)** otomatis masuk kelompok **`PLN`**.\n"
                "3. **Tabel Kode KDDK** *(Otomatis mendeteksi kode tengah KDDK dari file yang Anda upload — tinggal ketik nama/kode petugasnya di kolom kanan)*."
            )

            c_rule1, c_rule2, c_rule3 = st.columns(3)
            with c_rule1:
                batas_daya_pln = st.number_input("Batas Daya PLN (VA):", min_value=0, max_value=1000000, value=int(cfg.get("batas_daya_pln", 33000)), step=1000, key=f"bdaya_{u_key}")
            with c_rule2:
                pos_awal = st.number_input("Ambil KDDK dari Huruf ke-:", min_value=1, max_value=12, value=int(cfg.get("posisi_kddk_awal", 4)), step=1, key=f"pawal_{u_key}")
            with c_rule3:
                pos_akhir = st.number_input("Sampai Huruf ke-:", min_value=1, max_value=12, value=int(cfg.get("posisi_kddk_akhir", 6)), step=1, key=f"pakhir_{u_key}")

            tab_map_kddk, tab_map_idpel = st.tabs([
                f"📋 Tabel Kode KDDK ke Petugas ({len(kddk_terdeteksi_di_file)} Terdeteksi di File)",
                "⭐ Tabel IDPEL Khusus (Termasuk Daya > 33.000 VA yg Ikut Petugas)"
            ])

            with tab_map_kddk:
                st.caption("Ketik/ubah **Kode Petugas** di kolom sebelah kanan. Anda juga bisa menambah baris baru di paling bawah tabel:")
                map_kddk_saved = cfg.get("map_kddk", {}).copy()
                semua_kode_kddk = sorted(set(list(map_kddk_saved.keys()) + list(kddk_terdeteksi_di_file)))
                
                rows_kddk = []
                for k in semua_kode_kddk:
                    status_file = "✅ Ada di File" if k in kddk_terdeteksi_di_file else "Tersimpan"
                    rows_kddk.append({
                        "Kode KDDK": k,
                        "Kode Petugas": map_kddk_saved.get(k, f"RBM_{k}"),
                        "Status": status_file
                    })
                if not rows_kddk:
                    rows_kddk = [{"Kode KDDK": "", "Kode Petugas": "", "Status": "Baru"}]

                df_editor_kddk = pd.DataFrame(rows_kddk)
                edited_kddk = st.data_editor(
                    df_editor_kddk,
                    num_rows="dynamic",
                    use_container_width=True,
                    height=260,
                    disabled=["Status"],
                    key=f"ed_kddk_{u_key}_{len(kddk_terdeteksi_di_file)}"
                )

            with tab_map_idpel:
                st.caption("Masukkan **IDPEL** yang pembagian petugasnya khusus (atau pelanggan daya > 33.000 VA / bacaan PLN yang tagihannya diserahkan ke petugas tertentu):")
                map_idpel_saved = cfg.get("map_idpel", {}).copy()
                rows_idpel = [{"IDPEL Khusus": k, "Kode Petugas": v} for k, v in map_idpel_saved.items()]
                if not rows_idpel:
                    rows_idpel = [{"IDPEL Khusus": "", "Kode Petugas": ""}]

                df_editor_idpel = pd.DataFrame(rows_idpel)
                edited_idpel = st.data_editor(
                    df_editor_idpel,
                    num_rows="dynamic",
                    use_container_width=True,
                    height=240,
                    key=f"ed_idpel_{u_key}"
                )

            if st.button("💾 Simpan Pengaturan Petugas & Terapkan ke Data", type="primary", use_container_width=True):
                new_map_kddk = {}
                for _, r in edited_kddk.iterrows():
                    k_val = str(r.get("Kode KDDK", "")).strip().upper()
                    p_val = str(r.get("Kode Petugas", "")).strip()
                    if k_val and p_val and k_val != "NAN":
                        new_map_kddk[k_val] = p_val

                new_map_idpel = {}
                for _, r in edited_idpel.iterrows():
                    id_val = str(r.get("IDPEL Khusus", "")).replace('.0', '').strip()
                    pt_val = str(r.get("Kode Petugas", "")).strip()
                    if id_val and pt_val and id_val != "NAN":
                        new_map_idpel[id_val] = pt_val

                cfg["batas_daya_pln"] = batas_daya_pln
                cfg["posisi_kddk_awal"] = pos_awal
                cfg["posisi_kddk_akhir"] = pos_akhir
                cfg["map_kddk"] = new_map_kddk
                cfg["map_idpel"] = new_map_idpel
                save_all_profiles(st.session_state.db_unit)
                st.success("✅ Pembagian Kode KDDK dan IDPEL Khusus berhasil disimpan & diterapkan!")
                st.rerun()

        # ==========================================
        # TAMPILKAN DATA & TOMBOL CETAK
        # ==========================================
        if uploaded_files:
            if excel_uploaded:
                file_excel = next(f for f in uploaded_files if f.name.lower().endswith(('.xlsx', '.xls')))
                xls = pd.ExcelFile(file_excel)
                pilih_sheet = st.selectbox("Pilih Sheet Excel:", xls.sheet_names) if len(xls.sheet_names) > 1 else xls.sheet_names[0]
                df_excel = pd.read_excel(file_excel, sheet_name=pilih_sheet, dtype=str)
                
                auto_map = deteksi_kolom_otomatis(df_excel.columns.tolist())
                kolom_hilang = [k for k, v in auto_map.items() if v is None and k not in ("petugas", "Tanggal Cetak", "Nama Manager")]

                with st.expander("🔗 Pengaturan Pencocokan Kolom Excel", expanded=len(kolom_hilang) > 0):
                    if kolom_hilang: 
                        st.warning(f"⚠️ Ada nama kolom yang belum cocok otomatis: **{', '.join(kolom_hilang)}**. Silakan sesuaikan:")
                    else: 
                        st.success("✅ Semua kolom Excel otomatis dikenali!")

                    opsi_kolom = ["(Hitung Otomatis dari Aturan Unit / Kosongkan)"] + df_excel.columns.tolist()
                    col_map_final = {}
                    cols_ui = st.columns(3)
                    for idx, (field_blangko, terdeteksi) in enumerate(auto_map.items()):
                        with cols_ui[idx % 3]:
                            idx_default = opsi_kolom.index(terdeteksi) if terdeteksi in opsi_kolom else 0
                            pilihan_kol = st.selectbox(f"[{field_blangko}]:", opsi_kolom, index=idx_default, key=f"map_{field_blangko}")
                            col_map_final[field_blangko] = None if pilihan_kol == "(Hitung Otomatis dari Aturan Unit / Kosongkan)" else pilihan_kol

                pakai_aturan_unit = st.checkbox(
                    "Gunakan Aturan Pembagian Petugas & IDPEL Khusus Unit Ini (Abaikan kolom petugas bawaan Excel)",
                    value=(col_map_final.get("petugas") is None)
                )

                if pakai_aturan_unit or col_map_final.get("petugas") is None:
                    df_excel["_petugas_auto"] = df_excel.apply(
                        lambda r: tentukan_petugas_universal(
                            ambil_nilai(r, col_map_final, "IDPEL"),
                            ambil_nilai(r, col_map_final, "Tarif/Daya"),
                            ambil_nilai(r, col_map_final, "KDDK"),
                            cfg
                        ), axis=1
                    )
                    col_map_final["petugas"] = "_petugas_auto"

                df_t12 = df_excel
            else:
                if semua_data_iconprn: 
                    df_t12 = pd.DataFrame(semua_data_iconprn)
                    
            if df_t12 is not None and len(df_t12) > 0:
                c_info1, c_info2, c_info3 = st.columns([2, 1, 1])
                with c_info1:
                    st.success(f"✅ Berhasil memuat **{len(df_t12)} lembar** tagihan pelanggan!")
                with c_info2:
                    st.download_button(
                        "📥 Semua Data (.csv)",
                        data=buat_csv_bytes(df_t12),
                        file_name=f"Rekap_Semua_TUL_{u_key}.csv",
                        mime="text/csv",
                        use_container_width=True,
                        key=f"dl_all_csv_{u_key}_{len(df_t12)}"
                    )
                with c_info3:
                    st.download_button(
                        "📊 Semua Data (.xlsx)",
                        data=buat_excel_rapi_bytes(df_t12, sheet_name="Rekap_Semua"),
                        file_name=f"Rekap_Semua_TUL_{u_key}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key=f"dl_all_xlsx_{u_key}_{len(df_t12)}"
                    )
                
                kol_petugas = col_map_final.get("petugas") if col_map_final else "petugas"
                
                if kol_petugas and kol_petugas in df_t12.columns:
                    df_t12[kol_petugas] = df_t12[kol_petugas].fillna("TANPA_PETUGAS").astype(str)
                    daftar_ptg = sorted(df_t12[kol_petugas].unique().tolist())

                    st.subheader("🖨️ 3. Pilih Petugas & Urutan Cetak")
                    c_p1, c_p2 = st.columns([3, 1])
                    with c_p2:
                        pilih_semua_ptg = st.checkbox("Pilih Semua Petugas", value=False)
                    with c_p1:
                        default_ptg = daftar_ptg if pilih_semua_ptg else ([daftar_ptg[0]] if daftar_ptg else [])
                        ptg_terpilih = st.multiselect("Pilih Kode Petugas / RBM:", daftar_ptg, default=default_ptg)
                    df_saring = df_t12[df_t12[kol_petugas].isin(ptg_terpilih)].reset_index(drop=True)
                else:
                    st.subheader("🖨️ 3. Rentang Urutan Cetak")
                    ptg_terpilih = ["SEMUA"]
                    df_saring = df_t12.reset_index(drop=True)

                total_data = len(df_saring)
                dynamic_key = f"{'_'.join(ptg_terpilih[:3])}_{total_data}"
                
                c2, c3 = st.columns(2)
                with c2: 
                    urut_awal = st.number_input("Mulai Urutan ke-:", min_value=1, max_value=max(1, total_data), value=1, key=f"awal_{dynamic_key}")
                with c3: 
                    urut_akhir = st.number_input("Sampai Urutan ke-:", min_value=1, max_value=max(1, total_data), value=max(1, total_data), key=f"akhir_{dynamic_key}")

                df_cetak = df_saring.iloc[urut_awal - 1 : urut_akhir]
                jml_hal_a4 = math.ceil(len(df_cetak) / 2)
                label_ptg_info = ", ".join(ptg_terpilih[:5]) + ("..." if len(ptg_terpilih) > 5 else "")
                st.info(
                    f"Siap mencetak **{len(df_cetak)} surat TUL** (Petugas: **{label_ptg_info}**, Urutan {urut_awal} s/d {urut_akhir}) "
                    f"— setara **{jml_hal_a4} lembar kertas A4** (2 bagian/lembar)."
                )
                st.dataframe(df_cetak, use_container_width=True, height=240)

                if len(df_cetak) > 0:
                    nama_ptg_file = "_".join(ptg_terpilih[:3])
                    dl_key = f"{dynamic_key}_{urut_awal}_{urut_akhir}"

                    # --- TOMBOL DOWNLOAD DATA TABEL PREVIEW (CSV & XLSX) ---
                    d_tbl1, d_tbl2 = st.columns(2)
                    with d_tbl1:
                        st.download_button(
                            label=f"📥 Download Data Tabel Ini (.csv) — {len(df_cetak)} Baris",
                            data=buat_csv_bytes(df_cetak),
                            file_name=f"DATA_TUL_{nama_ptg_file}_{urut_awal}_{urut_akhir}.csv",
                            mime="text/csv",
                            use_container_width=True,
                            key=f"dl_tbl_csv_{dl_key}"
                        )
                    with d_tbl2:
                        st.download_button(
                            label=f"📊 Download Data Tabel Ini (.xlsx) — {len(df_cetak)} Baris",
                            data=buat_excel_rapi_bytes(df_cetak, sheet_name="Data_Terpilih"),
                            file_name=f"DATA_TUL_{nama_ptg_file}_{urut_awal}_{urut_akhir}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                            key=f"dl_tbl_xlsx_{dl_key}"
                        )

                    st.markdown("---")

                    # --- BAGIAN A: OUTPUT PRINTER DOT MATRIX (.iconprn) ---
                    st.markdown("**🖨️ Cetak Printer Dot Matrix (.iconprn)**")
                    hasil_iconprn = ""
                    for page_idx, (_, baris) in enumerate(df_cetak.iterrows()):
                        tgl_row = ambil_nilai(baris, col_map_final, "Tanggal Cetak")
                        mgr_row = ambil_nilai(baris, col_map_final, "Nama Manager")
                        tgl_pakai = tgl_row if (pakai_tgl_file and tgl_row) else tgl_cetak
                        mgr_pakai = mgr_row if (pakai_mgr_file and mgr_row) else nama_manager

                        if "Tahap 2" in mode_cetak:
                            hasil_iconprn += buat_isian_blangko(
                                baris, col_map_final, init_esc, kota_cetak, tgl_pakai, jabatan, mgr_pakai,
                                cetak_kota, cetak_tgl, cetak_jab, cetak_mgr,
                                geser_kota_x, geser_tgl, geser_kota_tgl_y,
                                geser_jab_x, geser_jab_y,
                                geser_mgr_x, geser_mgr_y,
                                geser_kanan, geser_bawah, tinggi_halaman, tipe_printer, page_idx,
                                geser_koked, geser_rptag, geser_bk, geser_total
                            )
                        else:
                            hasil_iconprn += buat_blangko_dan_isi(
                                baris, col_map_final, init_esc, up3, ulp, kota_cetak, tgl_pakai, jabatan, mgr_pakai, tinggi_halaman,
                                cetak_kota, cetak_tgl, cetak_jab, cetak_mgr
                            )

                    b1, b2 = st.columns(2)
                    with b1:
                        st.download_button(
                            label=f"🖨️ DOWNLOAD ICONPRN ({len(df_cetak)} Lbr)",
                            data=hasil_iconprn.encode("latin1", errors="replace"),
                            file_name=f"CETAK_TUL_{nama_ptg_file}_{urut_awal}_{urut_akhir}.iconprn",
                            mime="application/octet-stream",
                            use_container_width=True,
                            key=f"dl_cetak_{dl_key}"
                        )
                    with b2:
                        if kol_petugas and kol_petugas in df_cetak.columns:
                            buf = io.BytesIO()
                            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
                                for kode_p, grp in df_cetak.groupby(kol_petugas):
                                    teks_p = ""
                                    for p_idx, (_, r) in enumerate(grp.iterrows()):
                                        tgl_r = ambil_nilai(r, col_map_final, "Tanggal Cetak")
                                        mgr_r = ambil_nilai(r, col_map_final, "Nama Manager")
                                        tgl_p = tgl_r if (pakai_tgl_file and tgl_r) else tgl_cetak
                                        mgr_p = mgr_r if (pakai_mgr_file and mgr_r) else nama_manager

                                        if "Tahap 2" in mode_cetak:
                                            teks_p += buat_isian_blangko(
                                                r, col_map_final, init_esc, kota_cetak, tgl_p, jabatan, mgr_p,
                                                cetak_kota, cetak_tgl, cetak_jab, cetak_mgr,
                                                geser_kota_x, geser_tgl, geser_kota_tgl_y,
                                                geser_jab_x, geser_jab_y,
                                                geser_mgr_x, geser_mgr_y,
                                                geser_kanan, geser_bawah, tinggi_halaman, tipe_printer, p_idx,
                                                geser_koked, geser_rptag, geser_bk, geser_total
                                            )
                                        else:
                                            teks_p += buat_blangko_dan_isi(
                                                r, col_map_final, init_esc, up3, ulp, kota_cetak, tgl_p, jabatan, mgr_p, tinggi_halaman,
                                                cetak_kota, cetak_tgl, cetak_jab, cetak_mgr
                                            )
                                    zf.writestr(f"TUL_{kode_p}_{len(grp)}lembar.iconprn", teks_p.encode("latin1", errors="replace"))
                            
                            st.download_button(
                                label="📦 PAKET ICONPRN PER PETUGAS (.ZIP)",
                                data=buf.getvalue(),
                                file_name=f"PAKET_ICONPRN_{u_key}_{urut_awal}_sd_{urut_akhir}.zip",
                                mime="application/zip",
                                use_container_width=True,
                                key=f"dl_zip_{dl_key}"
                            )

                    # --- BAGIAN B: OUTPUT PRINTER LASERJET (PDF A4 - 2 BAGIAN/LEMBAR) ---
                    st.markdown("**📄 Cetak Printer LaserJet (PDF Kertas A4 — 1 Lembar 2 Bagian)**")
                    if not REPORTLAB_SUPPORT:
                        st.error("⚠️ Library `reportlab` belum terpasang! Tambahkan baris `reportlab` ke file `requirements.txt` di GitHub Anda lalu reboot aplikasi.")
                    else:
                        mode_pdf_aktif = "isi_saja" if "Tahap 2" in mode_cetak else "lengkap"
                        if mode_pdf_aktif == "isi_saja":
                            st.caption("ℹ️ Mode aktif saat ini: **Tahap 2: Isi Blangko Saja** (PDF hanya berisi teks isian). Jika mencetak di kertas A4 polos, ubah ke **Tahap 1 & 2 Sekaligus** di panel kiri.")

                        pdf_gabungan = buat_pdf_tul_a4_2up(
                            df_cetak, col_map_final, up3, ulp, kota_cetak, tgl_cetak, jabatan, nama_manager,
                            mode_pdf=mode_pdf_aktif,
                            cetak_kota=cetak_kota, cetak_tgl=cetak_tgl, cetak_jab=cetak_jab, cetak_mgr=cetak_mgr,
                            cfg=cfg
                        )

                        p1, p2 = st.columns(2)
                        with p1:
                            st.download_button(
                                label=f"📄 DOWNLOAD PDF A4 ({len(df_cetak)} Surat / {jml_hal_a4} Hal A4)",
                                data=pdf_gabungan,
                                file_name=f"CETAK_TUL_A4_{nama_ptg_file}_{urut_awal}_{urut_akhir}.pdf",
                                mime="application/pdf",
                                type="primary",
                                use_container_width=True,
                                key=f"dl_pdf_{dl_key}"
                            )
                        with p2:
                            if kol_petugas and kol_petugas in df_cetak.columns:
                                buf_pdf_zip = io.BytesIO()
                                with zipfile.ZipFile(buf_pdf_zip, "w", zipfile.ZIP_DEFLATED) as zf_pdf:
                                    for kode_p, grp in df_cetak.groupby(kol_petugas):
                                        pdf_p = buat_pdf_tul_a4_2up(
                                            grp, col_map_final, up3, ulp, kota_cetak, tgl_cetak, jabatan, nama_manager,
                                            mode_pdf=mode_pdf_aktif,
                                            cetak_kota=cetak_kota, cetak_tgl=cetak_tgl, cetak_jab=cetak_jab, cetak_mgr=cetak_mgr,
                                            cfg=cfg
                                        )
                                        zf_pdf.writestr(f"TUL_A4_{kode_p}_{len(grp)}surat.pdf", pdf_p)

                                st.download_button(
                                    label="📦 PAKET PDF A4 PER PETUGAS (.ZIP)",
                                    data=buf_pdf_zip.getvalue(),
                                    file_name=f"PAKET_PDF_A4_{u_key}_{urut_awal}_sd_{urut_akhir}.zip",
                                    mime="application/zip",
                                    use_container_width=True,
                                    key=f"dl_pdf_zip_{dl_key}"
                                )
