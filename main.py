"""
Lampiran 7C ASPI Automation Script
===================================
Script untuk mengotomasi pembuatan dokumen Lampiran 7C ASPI (format Word)
dari sumber data UAT Script (format Excel).

Fungsi utama:
- Membaca file UAT Script.xlsx dari folder input/
- Menyalin seluruh isi kolom Remarks langsung ke kolom Request di Lampiran 7C
- Membuat dokumen Word Lampiran 7C dari scratch dengan format yang sesuai
- Menyimpan hasil ke folder output/
"""

import os
import re
import sys
from pathlib import Path

from openpyxl import load_workbook
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ============================================================
# STYLING TABEL (disesuaikan dengan contoh Lampiran 7C)
# ============================================================

# Font default seluruh dokumen
FONT_NAME = "Calibri"

# Label pada kolom Request/Response yang dibuat BOLD (hanya labelnya, isi normal)
BOLD_LABELS = ["URL Endpoint:", "Header Request:", "Request Body:", "Response Body:"]

# Warna latar header tabel (oranye) - hex tanpa tanda pagar
HEADER_FILL_COLOR = "ED7D31"

# Warna blok (shading) untuk baris yang Tidak dites / Belum dites (N/A) - kuning
NA_FILL_COLOR = "FFFF00"

# Lebar tiap kolom dalam TWIPS (1/20 poin), urut: No, Service, Scenario,
# Expected Result, Request, Response, Result, Notes.
# Lebar kolom PERSIS seperti contoh Lampiran 7C (total 15168 twips ~26.7 cm),
# cocok untuk halaman LANDSCAPE.
COLUMN_WIDTHS_TWIPS = [700, 1418, 1984, 1701, 4829, 1975, 851, 1710]

# Kolom yang isinya di-rata-tengah (selain itu rata kiri).
# Indeks: 0=No, 1=Service, 2=Scenario, 3=Expected Result, 6=Result
CENTER_ALIGNED_COLUMNS = {0, 1, 2, 3, 6}

# Catatan/ketentuan resmi ASPI yang WAJIB muncul di akhir dokumen (setelah
# tabel terakhir) dan TIDAK BOLEH dihapus. Struktur:
#   - level 0 : butir utama (penanda "-")
#   - level 1 : sub-poin (penanda "a.", "b.", ...)
FOOTER_NOTES = [
    (0, "Lampiran Skenario hasil uji fungsional sekurangnya 1 Pengguna Layanan atas 1 sub API unverified, dengan ketentuan sebagai berikut:"),
    (1, "a.\tPada kolom request diisi dengan request yang dilakukan Pengguna layanan, sedangkan pada kolom response diisi dengan respon yang diberikan Penyedia. Sementara pada kolom result diisi dengan hasil PASS atau NOT PASS yang harus sesuai dengan expected result."),
    (1, "b.\tPengisian pada dokumen skenario hasil uji fungsional tidak dilakukan dengan cara screen capture, melainkan dilakukan dengan cara copy paste payload request dan response dari log API server ke kolom tabel skenario hasil uji fungsional"),
    (1, "c.\tSeluruh skenario diujikan dan tidak boleh dihapus atau diubah. Dalam hal terdapat skenario yang tidak diujikan dapat dikosongkan pengisiannya, namun diberikan catatan pada kolom Notes yang akan kami review lebih lanjut apakah skenario diperkenankan untuk tidak diujikan."),
    (1, "d.\tDalam hal terdapat penambahan skenario pengujian, maka penambahan tersebut dilakukan pada baris paling bawah, sehingga tidak mengubah susunan atau urutan template skenario."),
    (0, "Dalam hal SELURUH sub API yang diajukan telah verified, tidak perlu menyampaikan dokumen skenario uji fungsional."),
]


# ============================================================
# KONFIGURASI & KONSTANTA
# ============================================================

# Logo Bank Sahabat Sampoerna (header UAT Result & aplikasi)
LOGO_BSS = Path(__file__).resolve().parent / "assets" / "logo_bss.png"
LOGO_BSS_LEBAR_CM = 4.5      # sesuai contoh UAT Result (4,5 x 1,63 cm)

# Path konfigurasi
INPUT_DIR = Path("input")
OUTPUT_DIR = Path("output")
UAT_SCRIPT_FILENAME = "UAT Script.xlsx"
OUTPUT_FILENAME = "Lampiran 7C - Hasil UAT.docx"

# Sheet name di file UAT Script
UAT_SHEET_NAME = "UAT Script"

# Info header dokumen Lampiran 7.C
NAMA_PENYEDIA_LAYANAN = "Bank Sahabat Sampoerna"
# Nilai default bila tidak diberikan saat membangun dokumen. Pada alur normal
# (aplikasi & CLI) keduanya diisi OTOMATIS: Nama Pengguna Layanan dari nama PT
# di judul UAT Script, Tanggal Pengujian dari tanggal yang dipilih / hari ini.
NAMA_PENGGUNA_LAYANAN = ""
TANGGAL_PENGUJIAN = ""

BULAN_ID = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
            "Agustus", "September", "Oktober", "November", "Desember"]

# Kolom index di UAT Script (0-based, dengan kolom A kosong)
# Kolom A (index 0): KOSONG
# Kolom B (index 1): Kategori Tes
# Kolom C (index 2): Nama Modul
# Kolom D (index 3): Nomor Skenario
# Kolom E (index 4): Nomor Kasus Tes (contoh: 1.1, 2.3, 7.15)
# Kolom F (index 5): Langkah Tes
# Kolom G (index 6): Hasil yang diharapkan
# Kolom H (index 7): Hasil Aktual
# Kolom I (index 8): Remarks (berisi log URL, Headers, Request Body, Response)
# Kolom J (index 9): Tanggal Pelaksanaan
# Kolom K (index 10): Jenis Script
# Kolom L (index 11): Pelaksana

COL_KATEGORI_TES = 1
COL_NAMA_MODUL = 2
COL_NOMOR_SKENARIO = 3
COL_NOMOR_KASUS_TES = 4
COL_LANGKAH_TES = 5
COL_HASIL_DIHARAPKAN = 6
COL_HASIL_AKTUAL = 7
COL_REMARKS = 8
COL_TANGGAL = 9
COL_JENIS_SCRIPT = 10
COL_PELAKSANA = 11

# ------------------------------------------------------------
# PROFIL PRODUK
# ------------------------------------------------------------
# Tool ini mendukung LEBIH DARI SATU produk (mis. Fund Transfer/VA dan QRIS).
# Tiap produk punya:
#   - sections : daftar (nama_lampiran, jumlah_baris) section di Lampiran 7C
#   - mapping  : (header_uat, prefix, target_section, is_fill_empty_only)
#   - renumber : True  -> kolom No dinomori ULANG mengikuti urutan section yang
#                          tampil di Lampiran 7C (mis. FT/VA: RTGS jadi 4.x)
#                False -> kolom No PAKAI nomor kasus ASLI dari script apa adanya
#                          (mis. QRIS: 1.x, 2.x, 3.x)
# Produk dipilih otomatis lewat detect_product() berdasarkan isi file.

# --- Produk: Fund Transfer / Virtual Account (default, perilaku lama) ---
FT_VA_SECTIONS = [
    ("API Balance Inquiry", 11),
    ("Intrabank Transfer", 12),
    ("Interbank Transfer", 13),
    ("API RTGS Transfer", 13),
    ("API SKNBI Transfer", 13),
    ("API Virtual Account", 33),
]

FT_VA_MAPPING = [
    ("Balance Services", "1", "API Balance Inquiry", False),
    ("Intrabank Transfer", "2", "Intrabank Transfer", False),
    ("Interbank Transfer", "3", "Interbank Transfer", False),
    # Catatan: "Interbank Transfer via BI FAST" (skenario 4.x) SENGAJA TIDAK
    # dipindahkan ke Lampiran 7C sesuai keputusan bisnis.
    ("RTGS Transfer", "5", "API RTGS Transfer", False),
    ("SKNBI Transfer", "6", "API SKNBI Transfer", False),
    ("Transfer VA", "7", "API Virtual Account", False),
    # Catatan: "Transfer VA Prima" (skenario 8.x) dan "Transfer VA BI FAST"
    # (skenario 9.x) SENGAJA TIDAK dipindahkan ke Lampiran 7C sesuai keputusan
    # bisnis (sama seperti Interbank Transfer via BI FAST).
]

# --- Produk: QRIS ---
# Hanya 3 section yang dipindah ke Lampiran 7C. Section "PENGECEKAN MUTASI DAN
# JURNAL" (skenario 4.x-10.x) SENGAJA TIDAK dipindahkan sesuai keputusan bisnis.
# Kolom No memakai nomor kasus ASLI dari script (renumber=False).
QRIS_SECTIONS = [
    ("Balance Inquiry", 11),
    ("API Transaction History List", 8),
    ("QR MPM", 19),
]

QRIS_MAPPING = [
    ("Balance Services", "1", "Balance Inquiry", False),
    ("API Transaction History List", "2", "API Transaction History List", False),
    ("QR MPM", "3", "QR MPM", False),
    # Catatan: "PENGECEKAN MUTASI DAN JURNAL" (skenario 4.x-10.x) SENGAJA TIDAK
    # dipindahkan ke Lampiran 7C sesuai keputusan bisnis.
]

# Registry profil produk
PRODUCT_PROFILES = {
    "FT_VA": {
        "sections": FT_VA_SECTIONS,
        "mapping": FT_VA_MAPPING,
        "renumber": True,
        "output_name": "Lampiran 7C - Hasil UAT VA-FT.docx",
        "result_output_name": "UAT Result - VA-FT.docx",
    },
    "QRIS": {
        "sections": QRIS_SECTIONS,
        "mapping": QRIS_MAPPING,
        "renumber": False,
        # QRIS: parser khusus format "raw HTTP" -> deteksi otomatis URL
        # Endpoint, Header Request, dan Request Body (disusun seperti VA).
        "request_mode": "qris",
        "output_name": "Lampiran 7C - Hasil UAT QRIS.docx",
        "result_output_name": "UAT Result - QRIS.docx",
    },
}

# Backward compatibility: konstanta lama tetap menunjuk ke profil FT/VA agar
# kode & test yang mengimpor nama ini tidak rusak.
LAMPIRAN_SECTIONS = FT_VA_SECTIONS
UAT_TO_LAMPIRAN_MAPPING = FT_VA_MAPPING




# ============================================================
# EXCEL READER
# ============================================================

def get_cell_value(row, index):
    """Safely get cell value from a row tuple by index."""
    if index < len(row) and row[index] is not None:
        return str(row[index]).strip()
    return ""


def detect_section_header(row):
    """
    Detect if a row is a section header.

    Section header rules:
    - Kolom E (Nomor Kasus Tes, index 4) HARUS KOSONG
    - Kolom F (Langkah Tes, index 5) HARUS KOSONG
    - Teks section muncul di kolom B (index 1) atau kolom C (index 2)

    Returns:
        str: Detected section name, or None if not a section header
    """
    # Kolom E (Nomor Kasus Tes) harus kosong
    nomor_kasus = get_cell_value(row, COL_NOMOR_KASUS_TES)
    if nomor_kasus:
        return None

    # Kolom F (Langkah Tes) harus kosong
    langkah_tes = get_cell_value(row, COL_LANGKAH_TES)
    if langkah_tes:
        return None

    # Cek teks di kolom B atau C (gabung untuk pemeriksaan toleran)
    kategori_tes = get_cell_value(row, COL_KATEGORI_TES)
    nama_modul = get_cell_value(row, COL_NAMA_MODUL)
    t = (kategori_tes + " " + nama_modul).lower()

    # Deteksi TOLERAN berbasis sub-kata kunci (tidak terpaku string persis),
    # supaya variasi penulisan antar mitra tetap terdeteksi. Contoh yang kini
    # dikenali untuk Virtual Account: "Transfer VA", "Virtual Account",
    # "Transfer Virtual Account", "VA Transfer", dsb.
    # Urutan pengecekan: dari yang PALING SPESIFIK ke umum.

    has_bifast = ("bi fast" in t) or ("bifast" in t) or ("bi-fast" in t)
    has_prima = "prima" in t
    # "va" sebagai kata utuh, atau frasa "virtual account"
    has_va = ("virtual account" in t) or bool(re.search(r"\bva\b", t))

    # 1) Virtual Account - varian (paling spesifik dulu)
    if has_va and has_prima:
        return "Transfer VA Prima"
    if has_va and has_bifast:
        return "Transfer VA BI FAST"
    if has_va:
        return "Transfer VA"

    # 2) Interbank - varian
    if "interbank" in t and has_bifast:
        return "Interbank Transfer via BI FAST"
    if "interbank" in t:
        return "Interbank Transfer"

    # 3) Section khusus QRIS
    #    - "QR MPM" (Merchant Presented Mode) -> section QR MPM
    #    - "Transaction History List" -> riwayat transaksi
    #    - "Pengecekan Mutasi dan Jurnal" -> dikenali agar terkelompok, namun
    #      SENGAJA tidak dipetakan ke Lampiran 7C (lihat QRIS_MAPPING).
    if "qr mpm" in t or re.search(r"\bmpm\b", t):
        return "QR MPM"
    if "transaction history" in t or "history list" in t:
        return "API Transaction History List"
    if ("pengecekan mutasi" in t) or ("mutasi dan jurnal" in t) or ("mutasi & jurnal" in t):
        return "PENGECEKAN MUTASI DAN JURNAL"

    # 4) Section lain (kata kunci inti)
    if "balance" in t:
        return "Balance Services"
    if "intrabank" in t:
        return "Intrabank Transfer"
    if "rtgs" in t:
        return "RTGS Transfer"
    if "sknbi" in t or re.search(r"\bskn\b", t):
        return "SKNBI Transfer"

    return None


def detect_product(uat_data):
    """
    Tentukan profil produk (kunci di PRODUCT_PROFILES) berdasarkan section yang
    ditemukan di UAT Script.

    Aturan (FT/VA diprioritaskan karena penandanya paling khas):
      - Jika ada section khas FT/VA ("Transfer VA", "RTGS Transfer",
        "SKNBI Transfer", "Interbank Transfer", "Intrabank Transfer") -> "FT_VA".
      - Selain itu, jika ada section khas QRIS ("QR MPM" atau
        "API Transaction History List") -> "QRIS".
      - Default aman -> "FT_VA" (perilaku lama).

    Catatan: "PENGECEKAN MUTASI DAN JURNAL" TIDAK dipakai sebagai penanda
    produk apa pun karena section ini umum muncul di berbagai UAT Script
    (baik FT/VA maupun QRIS), sehingga bukan pembeda yang andal.

    Args:
        uat_data: dict hasil read_uat_script() (kunci = nama section)

    Returns:
        str: kunci profil produk pada PRODUCT_PROFILES
    """
    sections = set(uat_data.keys())

    # 1) FT/VA diprioritaskan (penanda kuat & spesifik)
    ft_va_markers = {"Transfer VA", "Transfer VA Prima", "Transfer VA BI FAST",
                     "RTGS Transfer", "SKNBI Transfer", "Interbank Transfer",
                     "Interbank Transfer via BI FAST", "Intrabank Transfer"}
    if sections & ft_va_markers:
        return "FT_VA"

    # 2) QRIS - penanda paling khas adalah "QR MPM"
    qris_markers = {"QR MPM", "API Transaction History List"}
    if sections & qris_markers:
        return "QRIS"

    # 3) Default: perilaku lama (FT/VA)
    return "FT_VA"


def nama_pt_dari_judul(judul):
    """
    Ambil nama PT mitra dari judul UAT Script, contoh:
      "<Penambahan Layanan Fund Transfer Host to Host PT Ezeelink Indonesia - SM-26-04-001-BSS-IS>"
        -> "PT Ezeelink Indonesia"
      "<... PT Sender Integrasi Digital (Kirimo) (SM-26-07-004-BSS-IS)>"
        -> "PT Sender Integrasi Digital"
    Hanya NAMA mitra yang diambil: nomor SM dan semua keterangan dalam kurung
    (singkatan / nama brand) dibuang. Dikenali yang diawali PT, BPR, CV, KSP,
    atau Koperasi (mis. "BPR Karyajatnika Sadaya (BPR KS)" -> "BPR Karyajatnika
    Sadaya"). Mengembalikan "" bila tidak ada.
    """
    teks = re.sub(r"\s+", " ", str(judul or "").replace("<", " ").replace(">", " ")).strip()
    m = re.search(r"\b(?:PT|BPR|CV|KSP|Koperasi)\b.*$", teks)
    if not m:
        return ""
    nama = m.group(0).strip()
    # Buang nomor SM di akhir: " - SM-..." atau " (SM-...)"
    nama = re.sub(r"\s*[-–]\s*SM-[\w-]+.*$", "", nama)
    # Buang semua keterangan dalam kurung (singkatan/nama brand/nomor SM)
    nama = re.sub(r"\s*\([^()]*\)", "", nama)
    nama = re.sub(r"\s+", " ", nama)
    return nama.strip(" -–")


def read_nama_pengguna(source):
    """Nama PT mitra dari judul (baris paling atas) sheet UAT Script."""
    import io
    if isinstance(source, (bytes, bytearray)):
        source = io.BytesIO(source)
    elif hasattr(source, "seek"):
        source.seek(0)
    wb = load_workbook(source, read_only=True, data_only=True)
    try:
        ws = wb[UAT_SHEET_NAME] if UAT_SHEET_NAME in wb.sheetnames else wb.active
        for row in ws.iter_rows(min_row=1, max_row=12, values_only=True):
            for v in row or ():
                if v and "user acceptance test" in str(v).lower():
                    nama = nama_pt_dari_judul(v)
                    if nama:
                        return nama
        return ""
    finally:
        wb.close()


def format_tanggal_7c(tgl):
    """Tanggal Pengujian Lampiran 7C, mis. date(2026, 9, 4) -> '04 September 2026'."""
    return f"{tgl.day:02d} {BULAN_ID[tgl.month - 1]} {tgl.year}"


def read_uat_script(filepath):
    """
    Membaca file UAT Script.xlsx dan mengembalikan data terstruktur.

    Kolom di UAT Script dimulai dari kolom B (kolom A kosong):
    - B (1): Kategori Tes
    - C (2): Nama Modul
    - D (3): Nomor Skenario
    - E (4): Nomor Kasus Tes
    - F (5): Langkah Tes
    - G (6): Hasil yang diharapkan
    - H (7): Hasil Aktual
    - I (8): Remarks
    - J (9): Tanggal Pelaksanaan
    - K (10): Jenis Script
    - L (11): Pelaksana

    Returns:
        dict: {
            section_header: [
                {
                    'nama_modul': str,
                    'nomor_skenario': str,
                    'nomor_kasus_tes': str,
                    'langkah_tes': str,
                    'hasil_diharapkan': str,
                    'hasil_aktual': str,
                    'remarks': str,
                }
            ]
        }
    """
    wb = load_workbook(filepath, read_only=True, data_only=True)

    if UAT_SHEET_NAME not in wb.sheetnames:
        # Coba cari sheet dengan nama yang mirip
        for sheet_name in wb.sheetnames:
            if "uat" in sheet_name.lower() or "script" in sheet_name.lower():
                ws = wb[sheet_name]
                break
        else:
            ws = wb.active
            print(f"  [WARNING] Sheet '{UAT_SHEET_NAME}' tidak ditemukan. Menggunakan sheet: {ws.title}")
    else:
        ws = wb[UAT_SHEET_NAME]

    data = {}
    current_section = None
    rows_list = list(ws.iter_rows(min_row=1, values_only=True))

    # Identifikasi header row (baris dengan label kolom TABEL sebenarnya).
    # PENTING: jangan sampai tertukar dengan blok metadata di atas tabel yang
    # juga memakai kata "Kategori" (mis. baris "Kategori | Simulasi").
    # Header tabel sejati dikenali bila kolom B = "Kategori/No" DAN kolom C
    # memuat "Nama Modul" DAN kolom E memuat "Nomor Kasus Tes" (atau mirip).
    header_row_idx = 0
    for idx, row in enumerate(rows_list):
        if not row or len(row) <= COL_KATEGORI_TES:
            continue
        b = get_cell_value(row, COL_KATEGORI_TES).lower()
        c = get_cell_value(row, COL_NAMA_MODUL).lower()
        e = get_cell_value(row, COL_NOMOR_KASUS_TES).lower()
        f = get_cell_value(row, COL_LANGKAH_TES).lower()
        # Header sejati: label kolom lengkap muncul bersama pada satu baris.
        is_real_header = (
            b in ("kategori", "kategori tes", "no")
            and "nama modul" in c
            and ("nomor kasus" in e or "no kasus" in e)
        )
        if is_real_header:
            header_row_idx = idx
            break
        # Fallback longgar: minimal ada "nomor kasus" + "langkah tes" di baris.
        if ("nomor kasus" in e) and ("langkah" in f):
            header_row_idx = idx
            break

    # Process data rows (after header)
    for idx in range(header_row_idx + 1, len(rows_list)):
        row = rows_list[idx]
        if not row or all(cell is None or str(cell).strip() == '' for cell in row):
            continue

        # Cek apakah ini section header
        detected_section = detect_section_header(row)
        if detected_section:
            current_section = detected_section
            if current_section not in data:
                data[current_section] = []
            continue

        # Jika belum ada section, skip
        if current_section is None:
            continue

        # Parse data row - harus punya Nomor Kasus Tes (kolom E, index 4)
        nomor_kasus = get_cell_value(row, COL_NOMOR_KASUS_TES)
        if not nomor_kasus:
            continue

        row_data = {
            'nama_modul': get_cell_value(row, COL_NAMA_MODUL),
            'nomor_skenario': get_cell_value(row, COL_NOMOR_SKENARIO),
            'nomor_kasus_tes': nomor_kasus,
            'langkah_tes': get_cell_value(row, COL_LANGKAH_TES),
            'hasil_diharapkan': get_cell_value(row, COL_HASIL_DIHARAPKAN),
            'hasil_aktual': get_cell_value(row, COL_HASIL_AKTUAL),
            'remarks': get_cell_value(row, COL_REMARKS),
        }

        data[current_section].append(row_data)

    wb.close()
    return data


# ============================================================
# REMARKS PARSER
# ============================================================

import json


# Parser Remarks dibuat FLEKSIBEL: hanya berpatokan pada KATA KUNCI inti
# (url / header / request / response), tidak terpaku pada kata pengiring.
# Jadi semua variasi mitra dikenali, contoh:
#   URL:  |  URL Endpoint:  |  Request URL:  |  URL Request:
#   Headers:  |  Header:  |  Header Request:  |  Request headers:
#   Request Body:  |  Request body:  |  Body:  |  Payload:
#   Response:  |  Response Body:  |  Response body:

# Batas panjang sebuah baris agar masih dianggap "label" (bukan isi data).
_LABEL_MAX_LEN = 40

# Penanda blok yang kadang MENEMPEL di tengah/akhir baris (mis. "}Response body:").
# Kita sisipkan newline sebelum penanda ini agar terbaca sebagai label terpisah.
_INLINE_MARKER_REGEX = re.compile(
    r"(?i)(?<=[}\]])"
    r"(?=(?:request|url|endpoint|header|headers|body|payload|response)"
    r"(?:[ \t]+\w+){0,2}[ \t]*:)"
)


# Remarks berisi perintah curl (salinan dari full log), mis.
#   curl --request POST \\
#     --url https://host/path \\
#     --header 'Key: Value' \\
#     --data '{...}'
#   Response: {...}
_CURL_AWAL_RE = re.compile(r"(?im)^[ \t]*curl\b")
_CURL_AKHIR_RE = re.compile(r"(?im)^[ \t]*response(?:[ \t]+body)?[ \t]*:?[ \t]*(?=$|[{\[])")
_CURL_URL_RE = re.compile(r"(?:--url|--location)?[ \t]*['\"]?(https?://[^\s'\"\\]+)")
_CURL_HEADER_RE = re.compile(r"(?:--header|-H)[ \t]+(?:'([^']*)'|\"([^\"]*)\")")
_CURL_DATA_RE = re.compile(r"(?:--data-raw|--data-binary|--data-urlencode|--data|-d)[ \t]+(['\"])")


def _curl_ke_label(text):
    """
    Ubah Remarks berformat curl menjadi format berlabel standar
    (URL: / Headers: / Request Body: / Response:) agar diproses parser biasa.
    Isi URL, value header, body, dan response disalin APA ADANYA. Teks tanpa
    perintah curl dikembalikan tanpa perubahan.
    """
    m_awal = _CURL_AWAL_RE.search(text)
    if not m_awal:
        return text
    m_akhir = _CURL_AKHIR_RE.search(text, m_awal.end())
    curl = text[m_awal.start():m_akhir.start() if m_akhir else len(text)]
    sisa = text[m_akhir.start():] if m_akhir else ""
    awal = text[:m_awal.start()]

    # --data: isi di antara kutip pembuka dan kutip penutup TERAKHIR perintah
    body = ""
    m_data = _CURL_DATA_RE.search(curl)
    if m_data:
        kutip = m_data.group(1)
        akhir = curl.rfind(kutip)
        if akhir > m_data.end():
            body = curl[m_data.end():akhir]
        else:
            body = curl[m_data.end():]
        curl = curl[:m_data.start()]

    m_url = _CURL_URL_RE.search(curl)
    url = m_url.group(1) if m_url else ""
    headers = [a if a is not None else b for a, b in _CURL_HEADER_RE.findall(curl)]

    bagian = []
    if url:
        bagian.append(f"URL:\n{url}")
    if headers:
        bagian.append("Headers:\n" + "\n".join(h.strip() for h in headers))
    if body.strip():
        bagian.append(f"Request Body:\n{body.strip()}")
    hasil = "\n\n".join(bagian)
    if sisa:
        hasil += "\n\n" + sisa.strip()
    return (awal.rstrip() + "\n\n" if awal.strip() else "") + hasil


def _normalize_inline_markers(text):
    """
    Sisipkan newline sebelum penanda blok yang menempel di akhir baris
    sebelumnya, contoh: '...}Response body: {...}' -> '...}\nResponse body: {...}'.
    Ini membuat parser per-baris dapat mengenalinya sebagai label.
    """
    text = _curl_ke_label(text)
    text = _INLINE_MARKER_REGEX.sub("\n", text)
    return _fix_response_label(text)


# Label "Response"/"Response Body" yang ditulis TANPA titik dua, mis.
#   "Response Body{"  /  "Response {"  /  "Response Body" (JSON di baris berikutnya)
_RESP_LABEL_INLINE_RE = re.compile(r"(?im)^([ \t]*response(?:[ \t]+body)?)[ \t]*(?=[{\[])")
_RESP_LABEL_NEXTLINE_RE = re.compile(r"(?im)^([ \t]*response(?:[ \t]+body)?)[ \t]*\n(?=[ \t]*[{\[])")


# Label Header / Request Body yang MENEMPEL ke isinya tanpa titik dua, mis.
#   "Header{Authorization=Bearer x, ...}"  /  "Headers [ ... ]"  /  "Request Body{...}"
_REQ_LABEL_INLINE_RE = re.compile(
    r"(?im)^([ \t]*(?:(?:request[ \t]+)?headers?(?:[ \t]+request)?|(?:request[ \t]+)?body|payload|request))"
    r"[ \t]*(?=[{\[])")


def _fix_response_label(text):
    """
    Kenali label Response / Header / Request Body yang ditulis tanpa titik dua
    dan menempel ke isinya (mis. 'Response Body{', 'Header{Authorization=...}')
    dengan MENAMBAHKAN titik dua + enter pada label saja, agar isinya masuk ke
    bagian yang benar. Isi/value data TIDAK diubah.
    """
    text = _RESP_LABEL_INLINE_RE.sub(lambda m: m.group(1) + ":\n", text)
    text = _RESP_LABEL_NEXTLINE_RE.sub(lambda m: m.group(1) + ":\n", text)
    text = _REQ_LABEL_INLINE_RE.sub(lambda m: m.group(1) + ":\n", text)
    return text


# Label yang ditulis TANPA titik dua, satu baris penuh (case-insensitive).
_STANDALONE_LABELS = {
    "request url": "url", "url": "url", "url endpoint": "url", "endpoint": "url",
    "request method": "method", "method": "method",
    "request headers": "headers", "request header": "headers",
    "header request": "headers", "headers": "headers", "header": "headers",
    "request body": "request_body", "body": "request_body", "payload": "request_body",
    "request": "request_body", "request payload": "request_body", "body request": "request_body",
    "response body": "response", "response": "response",
}

# Header berbentuk TABEL (mis. salinan dari DevTools browser):
#   Name        Value
#   content-type        application/json
#   Cookie        Path=/
_HEADER_TABLE_TITLE_RE = re.compile(r"(?i)^name\s+value$")
_HEADER_TABLE_ROW_RE = re.compile(r'^([^\s=:"\[\]{}]+)(?:\t+|[ \t]{2,})(\S.*)$')


def _header_table_row(s):
    """
    Jika baris s berbentuk 'Key<tab/2+ spasi>Value', kembalikan (key, value)
    dengan value APA ADANYA. Selain itu kembalikan None.
    """
    m_row = _HEADER_TABLE_ROW_RE.match(s)
    if m_row:
        return m_row.group(1), m_row.group(2)
    return None


def _classify_label(line):
    """
    Klasifikasikan sebuah baris label penanda ke salah satu blok:
    'url', 'headers', 'request_body', 'response'. Mengembalikan (nama, sisa_teks)
    di mana sisa_teks adalah teks setelah tanda ':' pada baris yang sama
    (biasanya kosong, tapi kadang URL menempel: "URL: https://...").

    Aturan (urut prioritas agar tidak salah klasifikasi):
      1. mengandung "response"           -> response
      2. mengandung "url" atau "endpoint"-> url
      3. mengandung "header"             -> headers
      4. mengandung "request"/"body"/"payload" -> request_body

    Baris hanya dianggap label jika:
      - mengandung tanda ':'
      - bagian SEBELUM ':' pendek (<= _LABEL_MAX_LEN) dan tidak berisi '{'/'['
        (supaya baris data JSON tidak salah dikira label).

    Jika bukan label, kembalikan (None, None).
    """
    if ":" not in line:
        # Label TANPA titik dua yang berdiri sendiri satu baris, mis.
        # "Request Headers", "Request Body", "Response Body" (format sebagian
        # mitra). Hanya frasa label yang dikenal agar baris data tidak salah
        # dikira label.
        key = line.strip().lower()
        if key in _STANDALONE_LABELS:
            return (_STANDALONE_LABELS[key], "")
        return (None, None)

    before, after = line.split(":", 1)
    # Titik dua milik "https://" bukan pemisah label: "Endpoint https://..."
    # -> label "Endpoint", isi "https://..." (URL tidak terpotong).
    m_url = re.match(r"(?i)^(.*?)\b(https?)$", before)
    if m_url and after.startswith("//"):
        before, after = m_url.group(1), m_url.group(2) + ":" + after
        if not before.strip():
            return (None, None)          # baris URL tanpa label
    key = before.strip().lower()

    # Tolak kalau bagian sebelum ':' terlalu panjang atau tampak seperti data
    if len(key) == 0 or len(key) > _LABEL_MAX_LEN:
        return (None, None)
    if "{" in key or "[" in key or '"' in key:
        return (None, None)

    # Label gabungan yang memuat URL (mis. "URL Response:") -> URL.
    if "url" in key or "endpoint" in key:
        return ("url", after.strip())
    # Judul gabungan "Request/Response:" / "Request & Response:" bukan label
    # blok -> diabaikan agar isi di bawahnya (URL) tidak masuk ke Response.
    if "request" in key and "response" in key:
        return ("judul", after.strip())
    if "response" in key:
        return ("response", after.strip())
    if "method" in key:
        # "Request Method: POST" -> blok tersendiri (bukan Request Body)
        return ("method", after.strip())
    if "url" in key or "endpoint" in key:
        return ("url", after.strip())
    if "header" in key:
        return ("headers", after.strip())
    if "request" in key or "body" in key or "payload" in key:
        return ("request_body", after.strip())

    return (None, None)


_RE_BARIS_URL = re.compile(r"(?i)^\s*((GET|POST|PUT|PATCH|DELETE)\s+)?https?://\S+\s*$")


def _mirip_json(teks):
    """True bila teks diawali JSON ({ / [) atau respons HTTP mentah."""
    t = (teks or "").lstrip()
    return t[:1] in ("{", "[") or t[:5].upper() == "HTTP/"


def _parse_remarks_blocks(text):
    """
    Pecah isi Remarks menjadi dict blok: {url, headers, request_body, response}.

    Bekerja per-baris: cari baris yang merupakan LABEL (via _classify_label),
    lalu kumpulkan semua baris berikutnya sebagai isi blok sampai ketemu label
    berikutnya. Pendekatan berbasis kata kunci ini tahan terhadap variasi
    penamaan antar mitra.
    """
    lines = text.split("\n")

    # Temukan indeks baris yang merupakan label + jenis bloknya
    label_positions = []  # list of (idx, name, inline_rest)
    for idx, line in enumerate(lines):
        name, rest = _classify_label(line)
        if name is not None:
            label_positions.append((idx, name, rest))

    # Judul gabungan ("Request/Response:") tidak membentuk blok; teks inline
    # setelahnya (jika ada) diperlakukan sebagai baris biasa.
    judul_idx = {idx: rest for idx, name, rest in label_positions if name == "judul"}
    label_positions = [x for x in label_positions if x[1] != "judul"]
    for idx, rest in judul_idx.items():
        lines[idx] = rest or ""

    blocks = {}
    for i, (idx, name, inline_rest) in enumerate(label_positions):
        start = idx + 1
        end = label_positions[i + 1][0] if i + 1 < len(label_positions) else len(lines)
        # Label bertumpuk di satu baris, mis. "Response Body: URL: https://..."
        # -> label yang berlaku adalah label TERAKHIR (URL), bukan Response.
        for _ in range(3):
            if not inline_rest:
                break
            inner, inner_rest = _classify_label(inline_rest)
            if inner in (None, "judul"):
                break
            name, inline_rest = inner, inner_rest
        body_lines = lines[start:end]
        content = "\n".join(body_lines).strip()
        # Jika ada teks menempel di baris label (mis. "URL: https://..."),
        # gabungkan di depan.
        if inline_rest:
            content = (inline_rest + ("\n" + content if content else "")).strip()
        if not content:
            continue
        # Ambil kemunculan pertama tiap blok, KECUALI untuk Request Body /
        # Response: bila kemunculan pertama bukan JSON/HTTP sedangkan yang
        # berikutnya JSON/HTTP, pakai yang berikutnya (mis. label "Response
        # Code: 2001100" di atas, Response Body JSON asli di bawah).
        if name not in blocks:
            blocks[name] = content
        elif name in ("response", "request_body") and not _mirip_json(blocks[name]) and _mirip_json(content):
            lama = blocks[name]
            blocks[name] = content
            # Isi lama yang berupa URL (mis. "Request:\nhttps://...") jangan hilang.
            if not blocks.get("url") and _RE_BARIS_URL.match(lama.split("\n")[0]):
                blocks["url"] = lama.split("\n")[0].strip()
                blocks["_url_dari"] = name

    # Request Body / Response yang ternyata hanya berisi URL -> blok URL.
    if not blocks.get("url"):
        for nama_blok in ("request_body", "response"):
            isi = blocks.get(nama_blok, "")
            if isi and not _mirip_json(isi) and _RE_BARIS_URL.match(isi.split("\n")[0]):
                baris = isi.split("\n")
                blocks["url"] = baris[0].strip()
                blocks["_url_dari"] = nama_blok
                sisa = "\n".join(baris[1:]).strip()
                if sisa:
                    blocks[nama_blok] = sisa
                else:
                    del blocks[nama_blok]
                break

    # Fallback URL tanpa label: sebagian mitra menaruh URL di baris paling awal
    # TANPA penanda "URL:" (langsung "https://..." atau request line HTTP).
    # Bila blok 'url' belum terisi, ambil dari teks sebelum label pertama.
    if not blocks.get("url"):
        first_label_idx = label_positions[0][0] if label_positions else len(lines)
        head_lines = [ln.strip() for ln in lines[:first_label_idx] if ln.strip()]
        for ln in head_lines:
            if re.match(r"(?i)^https?://", ln) or re.match(r"^[A-Z]+\s+\S+\s+HTTP/\d", ln):
                blocks["url"] = ln
                break

    # URL tanpa label yang terselip di dalam blok Header -> pindah ke URL
    # (baris yang sama dipindah apa adanya; tidak diubah).
    if not blocks.get("url") and blocks.get("headers"):
        h_lines = blocks["headers"].split("\n")
        for j, ln in enumerate(h_lines):
            if re.match(r"(?i)^\s*((GET|POST|PUT|PATCH|DELETE)\s+)?https?://\S+\s*$", ln):
                blocks["url"] = ln.strip()
                blocks["headers"] = "\n".join(h_lines[:j] + h_lines[j + 1:]).strip()
                break

    return blocks


_LOG_MARKER_RE = re.compile(
    r"https?://"                                              # URL endpoint
    r"|^\s*(GET|POST|PUT|PATCH|DELETE)\s+\S"                  # request line HTTP
    r"|^\s*(url|endpoint|header|headers|request|response)\b"  # label log
    r"|^\s*[{\[]",                                            # body JSON
    re.IGNORECASE | re.MULTILINE,
)


def _remark_berisi_log(remarks_text):
    """True bila Remark berisi log request/response (URL, header, body JSON);
    False bila hanya catatan/notifikasi teks biasa."""
    return bool(_LOG_MARKER_RE.search(remarks_text or ""))


_STATUS_TIDAK_DITES = ("tidak dites", "belum dites", "siap dites", "butuh konfirmasi")

_STATUS_PASS = {"berhasil", "pass", "passed", "sesuai", "ok", "success", "sukses"}
_STATUS_NOT_PASS = {"gagal", "fail", "failed", "notpass", "tidaksesuai", "tidakberhasil"}
_STATUS_NA_LAIN = {"n/a", "na", "nottested", "nottest", "notapplicable", "skip", "skipped"}
_RE_NA_TES = re.compile(r"^(tidak|tdk|belum|blm|siap)(di)?(tes|test|testing|tested|dites|ditest)$")
_RE_NA_KONFIRMASI = re.compile(r"^(butuh|perlu|menunggu)konfirmasi")


def _norm_status(hasil_aktual):
    """'Tidak  di-test ' / 'N/A' / 'Tidak dites\xa0' -> 'tidakditest' / 'n/a' / 'tidakdites'."""
    teks = str(hasil_aktual or "").replace("\xa0", " ").lower()
    return re.sub(r"[\s_\-.]+", "", teks)


def kategori_status(hasil_aktual):
    """
    Kategori Hasil Aktual, TOLERAN terhadap variasi penulisan:
      "PASS"     : Berhasil / Pass / Sesuai ...
      "NOT PASS" : Gagal / Fail / Tidak sesuai ...
      "N/A"      : Tidak dites / Tidak di test / Tidak ditest / Belum di test /
                   Siap dites / Butuh konfirmasi / N/A / NA / Not Tested / Skip ...
      ""         : kosong;  None : tidak dikenali
    """
    s = _norm_status(hasil_aktual)
    if not s:
        return ""
    if s in _STATUS_PASS:
        return "PASS"
    if s in _STATUS_NOT_PASS:
        return "NOT PASS"
    if s in _STATUS_NA_LAIN or _RE_NA_TES.match(s) or _RE_NA_KONFIRMASI.match(s):
        return "N/A"
    return None


# Remarks berisi alasan tidak/belum dites: "Tidak ditest karena ...", "Tidak di test", "Belum dites" ...
_RE_REMARK_TIDAK_DITES = re.compile(
    r"\b(tidak|tdk|belum|blm)\s*di\s*-?\s*(tes|test|testing)\b|\bnot\s+tested\b", re.IGNORECASE)


def status_menunggu(hasil_aktual):
    """True untuk Siap dites / Butuh konfirmasi (log di Remarks tetap dilampirkan)."""
    s = _norm_status(hasil_aktual)
    return bool(_RE_NA_KONFIRMASI.match(s) or re.match(r"^siap(di)?(tes|test)", s))


def status_tidak_dites(hasil_aktual):
    """True untuk semua status N/A (tidak dites, belum dites, N/A, dst.)."""
    return kategori_status(hasil_aktual) == "N/A"


def _alasan_level_api(rows):
    """
    Alasan tidak dites level API = Remarks case PERTAMA sebuah API/section bila
    case itu berstatus tidak dites (Tidak/Belum/Siap dites, Butuh konfirmasi)
    dan Remarks-nya berupa catatan (bukan log). Contoh UAT Script Sinaptiq:
      1.1 Belum dites | "Tidak dites karena Mitra tidak menggunakan Balance Services"
      1.2 Belum dites | (kosong)  -> Notes 7C memakai alasan 1.1
    Mengembalikan "" bila tidak ada.
    """
    if not rows:
        return ""
    first = rows[0]
    hasil = str(first.get("hasil_aktual", "") or "").strip().lower()
    remarks = str(first.get("remarks", "") or "").strip()
    if not status_tidak_dites(hasil) or not remarks or remarks.lower() == "none":
        return ""
    if _remark_berisi_log(remarks):
        return ""
    return remarks


# Referensi Notes dari UAT Script acuan (Veloka / PT Integrasi Sinaptiq), dibuat
# oleh buat_referensi_notes.py. Dipakai untuk case tidak dites yang Remarks-nya
# kosong di UAT Script mitra.
REFERENSI_NOTES = Path(__file__).resolve().parent / "referensi" / "notes_veloka.json"
_cache_referensi = {}


def _muat_referensi_notes(path=None):
    path = Path(path or REFERENSI_NOTES)
    if path not in _cache_referensi:
        try:
            _cache_referensi[path] = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            _cache_referensi[path] = {}
    return _cache_referensi[path]


def _norm_langkah(teks):
    """'3,1 Access Token Invalid' -> 'access token invalid' (buang nomor di depan)."""
    s = str(teks or "").replace("\xa0", " ").lower()
    s = re.sub(r"^\s*\d+\s*[,.]\s*\d+\s*", "", s)
    return re.sub(r"\s+", " ", s).strip()


def _cari_kasus_referensi(kasus_ref, row):
    """Kasus referensi yang cocok: nomor sama + judul skenario mirip; bila tidak,
    judul skenario sama persis. None bila tidak ada yang cocok."""
    import difflib
    langkah = _norm_langkah(row.get("langkah_tes", ""))
    nomor = str(row.get("nomor_kasus_tes", "")).strip()
    if not langkah:
        return None
    for k in kasus_ref:
        if str(k.get("no", "")).strip() == nomor:
            if difflib.SequenceMatcher(None, _norm_langkah(k.get("langkah")), langkah).ratio() >= 0.85:
                return k
            break
    for k in kasus_ref:
        if _norm_langkah(k.get("langkah")) == langkah:
            return k
    return None


def notes_dari_referensi(section, row, semua_na, referensi=None):
    """
    Notes untuk case tidak dites yang Remarks-nya kosong, diambil dari UAT
    Script acuan (Veloka). Teks disalin apa adanya.
      - Remarks case yang cocok di acuan (selain alasan level API);
      - alasan level API acuan ("Mitra tidak menggunakan ...") HANYA bila
        semua case API ini di UAT Script mitra memang tidak dites.
    Mengembalikan "" bila tidak ada referensi yang cocok.
    """
    ref = referensi if referensi is not None else _muat_referensi_notes()
    sec = (ref.get("section") or {}).get(section)
    if not sec:
        return ""
    alasan_api = str(sec.get("alasan_api") or "").strip()
    k = _cari_kasus_referensi(sec.get("kasus") or [], row)
    if k is None:
        return ""
    teks = str(k.get("remarks") or "").strip()
    if teks and teks != alasan_api:
        return teks
    if semua_na and alasan_api:
        return alasan_api
    return ""


# Nama Modul yang BUKAN API dan tidak boleh masuk tabel API Lampiran 7C.
MODUL_BUKAN_API = ("cashback",)


def _nomor_depan(nomor_kasus_tes):
    """'6.12' -> '6'; '' bila tidak berformat x.y."""
    bagian = str(nomor_kasus_tes or "").strip().split(".")
    return bagian[0].strip() if len(bagian) >= 2 and bagian[0].strip().isdigit() else ""


def _saring_case_section(rows):
    """
    Pisahkan case milik section dari case 'nyasar':
      - Nama Modul bukan API (mis. Cashback);
      - nomor depan berbeda dari nomor depan mayoritas section
        (mis. 10.1 di dalam section SKNBI 6.x).
    Mengembalikan (rows_dipakai, rows_dibuang).
    """
    from collections import Counter
    hitung = Counter(_nomor_depan(r.get("nomor_kasus_tes")) for r in rows)
    hitung.pop("", None)
    utama = hitung.most_common(1)[0][0] if hitung else ""
    dipakai, dibuang = [], []
    for r in rows:
        modul = re.sub(r"\s+", " ", str(r.get("nama_modul") or "")).strip().lower()
        depan = _nomor_depan(r.get("nomor_kasus_tes"))
        if modul in MODUL_BUKAN_API or (utama and depan and depan != utama):
            dibuang.append(r)
        else:
            dipakai.append(r)
    return dipakai, dibuang


_RE_MAP_PEMISAH = re.compile(r",\s*(?=[A-Za-z0-9_\-]+=)")


def _pecah_header_map(s):
    """
    '{A=1,  B=x y, C=z}' (atau tanpa kurung kurawal / dengan kurung siku) ->
    ['A=1', 'B=x y', 'C=z']. Hanya untuk baris berisi >= 2 pasangan Key=Value
    tanpa tanda kutip. Value TIDAK diubah (hanya spasi pemisah antar item).
    None bila bukan format ini.
    """
    t = s.strip()
    if len(t) >= 2 and (t[0], t[-1]) in (("{", "}"), ("[", "]")):
        t = t[1:-1].strip()
    if not t or '"' in t or "\u201c" in t or "\u201d" in t:
        return None
    if not re.match(r"^[A-Za-z0-9_\-]+=", t):
        return None
    items = [x.strip() for x in _RE_MAP_PEMISAH.split(t)]
    if len(items) < 2 or not all(re.match(r"^[A-Za-z0-9_\-]+=", x) for x in items):
        return None
    return items


def _format_headers(headers_raw):
    """
    Format blok Headers dari UAT Script ke format array Lampiran 7C.

    Mendukung 2 bentuk input:
      Bentuk A (list baris polos):
        [
        Content-Type: application/json
        Authorization: Bearer xxx
        ]
      Bentuk B (JSON object, nilai berupa array):
        {
          "Authorization": ["Bearer xxx"],
          "Content-Type": ["application/json"]
        }

    Output (format Lampiran 7C, beautify - satu header per baris):
        [
          "Content-Type=application/json",
          "Authorization=Bearer xxx"
        ]
    """
    pairs = []
    raw = headers_raw.strip()

    # Coba parse sebagai JSON dulu (bisa object ATAU array of strings)
    parsed = None
    try:
        parsed = json.loads(raw)
    except (ValueError, TypeError):
        parsed = None

    if isinstance(parsed, dict):
        # Bentuk B: {"Authorization": ["Bearer xxx"], ...}
        for key, val in parsed.items():
            if isinstance(val, list):
                val = ", ".join(str(v) for v in val)
            pairs.append(f'{key}={val}')
    elif isinstance(parsed, list):
        # Bentuk C: ["Content-Type=application/json", "Authorization=Bearer xxx"]
        # Item sudah "Key=Value" -> pakai apa adanya (jangan bungkus kutip lagi).
        for item in parsed:
            pairs.append(str(item))
    else:
        # Bentuk A: parsing per baris polos
        # PRINSIP: VALUE TIDAK BOLEH DIUBAH. Hanya sintaks pembungkus yang
        # dibuang (kutip pembungkus item, koma pemisah antar item); isi value
        # (termasuk koma/kutip/huruf besar-kecil/tanda '=' di dalamnya) tetap.
        # Map {Key=Value, ...} yang terpecah ke beberapa baris -> gabung dulu.
        if raw.startswith("{") and raw.endswith("}") and "\n" in raw:
            items_map = _pecah_header_map(re.sub(r"\s*\n\s*", " ", raw))
            if items_map:
                pairs.extend(items_map)
                raw = ""
        for line in raw.split("\n"):
            s = line.strip()
            if not s or s in ("[", "]", "{", "}"):
                continue
            # Format tabel: lewati judul "Name  Value", ubah baris jadi Key=Value
            if _HEADER_TABLE_TITLE_RE.match(s):
                continue
            row = _header_table_row(s)
            if row:
                pairs.append(f"{row[0]}={row[1]}")
                continue
            # Format map satu baris (mis. log Java):
            #   {Authorization=Bearer x,  X-EXTERNAL-ID=123, Content-Type=application/json}
            # -> pecah per header di koma yang diikuti "Key=". Value apa adanya.
            items_map = _pecah_header_map(s)
            if items_map:
                pairs.extend(items_map)
                continue
            # Koma pemisah antar item dibuang HANYA bila item terbungkus kutip
            # ("...",). Koma pada baris tanpa kutip dianggap bagian value.
            if s.endswith('",'):
                s = s[:-1]
            # Anggota JSON satu baris: "Key": "Value"
            m_member = re.match(r'^"([^"]*)"\s*:\s*"(.*)"$', s)
            if m_member:
                pairs.append(f"{m_member.group(1)}={m_member.group(2)}")
                continue
            # Item terbungkus kutip: "Key=Value" -> buang HANYA sepasang kutip luar.
            if len(s) >= 2 and s[0] == '"' and s[-1] == '"':
                s = s[1:-1]
            if "=" in s and ":" not in s.split("=", 1)[0]:
                # Sudah format Key=Value
                pairs.append(s)
            elif ":" in s:
                key, val = s.split(":", 1)
                pairs.append(f"{key.strip()}={val.strip()}")
            else:
                pairs.append(s)

    if not pairs:
        return ""

    # PRETTIFY (permintaan user): satu header per baris, indentasi 2 spasi.
    #   [
    #     "Key=Value",
    #     "Key=Value"
    #   ]
    # Value tetap apa adanya; hanya pembungkus kutip & koma yang ditambahkan.
    out = ["["]
    for i, p in enumerate(pairs):
        comma = "," if i < len(pairs) - 1 else ""
        out.append(f'  "{p}"{comma}')
    out.append("]")
    return "\n".join(out)


def _json_loads_toleran(raw):
    """
    Parse JSON secara TOLERAN terhadap spasi/enter: karakter kontrol (mis. enter
    di dalam string) tidak dianggap kesalahan. Spasi & enter tidak divalidasi.
    """
    return json.loads(raw, strict=False)


def _json_tokens(raw):
    """
    Pecah teks JSON menjadi token APA ADANYA (tanpa mengubah isi):
    string (lengkap dengan kutip), karakter struktur { } [ ] , :, serta
    literal/angka (ditulis persis seperti di sumber). Spasi/enter DI LUAR
    string dibuang; isi di dalam string tidak disentuh.
    """
    tokens = []
    i, n = 0, len(raw)
    structural = "{}[],:"
    while i < n:
        ch = raw[i]
        if ch.isspace():
            i += 1
        elif ch == '"':
            j = i + 1
            while j < n:
                if raw[j] == "\\":
                    j += 2
                    continue
                if raw[j] == '"':
                    break
                j += 1
            tokens.append(raw[i:j + 1])
            i = j + 1
        elif ch in structural:
            tokens.append(ch)
            i += 1
        else:
            j = i
            while j < n and not raw[j].isspace() and raw[j] not in structural and raw[j] != '"':
                j += 1
            tokens.append(raw[i:j])
            i = j
    return tokens


def _pretty_json(raw):
    """
    Beautify JSON (indentasi 2 spasi) tanpa mengubah isi: token ditulis persis
    seperti di sumber (angka, escape, urutan key tidak berubah). Jika bukan
    JSON valid, kembalikan teks ASLI apa adanya (spasi/enter tidak diubah).
    """
    raw = raw.strip()
    if not raw:
        return ""
    raw, _n = revisi_kutip_miring(raw)    # revisi kutip miring (disetujui user)
    try:
        _json_loads_toleran(raw)
    except (ValueError, TypeError):
        # JSON tidak valid tapi berbentuk JSON -> tetap disusun ke bawah secara
        # aman (isi tidak diubah). Teks bukan JSON dibiarkan apa adanya.
        if raw[0] in "{[":
            return _pretty_json_rusak(raw)
        return raw

    toks = _json_tokens(raw)
    out, indent = [], 0
    for idx, t in enumerate(toks):
        nxt = toks[idx + 1] if idx + 1 < len(toks) else ""
        if t in "{[":
            if (t == "{" and nxt == "}") or (t == "[" and nxt == "]"):
                out.append(t)           # container kosong: {} / []
            else:
                indent += 1
                out.append(t + "\n" + "  " * indent)
        elif t in "}]":
            prev = toks[idx - 1] if idx > 0 else ""
            if prev in ("{", "["):
                out.append(t)
            else:
                indent -= 1
                out.append("\n" + "  " * indent + t)
        elif t == ",":
            out.append(",\n" + "  " * indent)
        elif t == ":":
            out.append(": ")
        else:
            out.append(t)
    return "".join(out)


_KUTIP_GANDA = "\"\u201c\u201d"      # " dan kutip miring “ ” (autocorrect Word/Excel)


_KUTIP_MIRING_GANDA = "\u201c\u201d\u201e\u201f\u2033"   # “ ” „ ‟ ″


def revisi_kutip_miring(raw):
    """
    REVISI YANG DISETUJUI USER: bila JSON tidak valid HANYA karena tanda kutip
    miring (“ ”, biasanya autocorrect Word/Excel), ganti dengan kutip
    biasa ". Revisi hanya dipakai bila hasilnya menjadi JSON valid; selain itu
    teks dikembalikan apa adanya (tidak direvisi).
    Mengembalikan (teks, jumlah_tanda_diganti).
    """
    t = (raw or "").strip()
    if not t or t[0] not in "{[" or not any(c in t for c in _KUTIP_MIRING_GANDA):
        return raw, 0
    try:
        _json_loads_toleran(t)
        return raw, 0                     # sudah valid: kutip miring bagian isi teks
    except (ValueError, TypeError):
        pass
    baru = t
    for c in _KUTIP_MIRING_GANDA:
        baru = baru.replace(c, '"')
    try:
        _json_loads_toleran(baru)
    except (ValueError, TypeError):
        return raw, 0                     # masalahnya bukan hanya kutip miring
    return baru, sum(t.count(c) for c in _KUTIP_MIRING_GANDA)


def _pretty_json_rusak(raw):
    """
    Susun ke bawah (indentasi 2 spasi) teks berbentuk JSON yang TIDAK valid,
    mis. koma di akhir {"a":"1",} atau kutip tunggal {'a':'1'}.
    ISI TIDAK DIUBAH: semua karakter selain spasi/enter di luar teks berkutip
    tetap sama & berurutan; teks di dalam kutip ("..." / '...') tidak disentuh.
    """
    out, indent = [], 0
    i, n = 0, len(raw)

    def baris_baru():
        while out and out[-1] == " ":
            out.pop()
        # Hindari baris kosong (mis. koma di akhir lalu '}'): ganti indent sebelumnya.
        if out and out[-1].startswith("\n") and not out[-1].strip():
            out.pop()
        out.append("\n" + "  " * max(indent, 0))

    while i < n:
        ch = raw[i]
        if ch in _KUTIP_GANDA or ch == "'":
            # Kutip biasa (") dan kutip miring (“ ”) dianggap SATU jenis:
            # pasangan campuran mis. “123" tetap dikenali. Karakter tidak diubah.
            penutup = _KUTIP_GANDA if ch in _KUTIP_GANDA else "'"
            j = i + 1
            while j < n:
                if raw[j] == "\\":
                    j += 2
                    continue
                if raw[j] in penutup:
                    break
                j += 1
            out.append(raw[i:j + 1])
            i = j + 1
            continue
        if ch.isspace():
            j = i
            while j < n and raw[j].isspace():
                j += 1
            sebelum = out[-1][-1] if out and out[-1] else ""
            sesudah = raw[j] if j < n else ""
            if sebelum and sesudah and sebelum not in "{}[],: \n" and sesudah not in "{}[],:":
                out.append(" ")          # spasi di antara dua kata biasa
            i = j
            continue
        if ch in "{[":
            # container kosong {} / [] tetap satu baris
            j = i + 1
            while j < n and raw[j].isspace():
                j += 1
            if j < n and raw[j] == ("}" if ch == "{" else "]"):
                out.append(ch + raw[j])
                i = j + 1
                continue
            out.append(ch)
            indent += 1
            baris_baru()
        elif ch in "}]":
            indent -= 1
            baris_baru()
            out.append(ch)
        elif ch == ",":
            out.append(",")
            baris_baru()
        elif ch == ":":
            out.append(": ")
        else:
            out.append(ch)
        i += 1
    return "".join(out).strip()


def _rapatkan_json_rusak(raw):
    """
    Rapatkan teks berbentuk JSON yang TIDAK valid menjadi satu baris tanpa
    mengubah isi: hanya spasi/enter DI LUAR teks berkutip yang diatur.
      - spasi/enter yang menempel pada { } [ ] , :  -> dibuang
      - spasi/enter di antara dua kata biasa       -> jadi satu spasi
    Isi di dalam tanda kutip (termasuk spasi/enter di dalamnya) tidak disentuh.
    """
    struktur = "{}[],:"
    out = []
    i, n = 0, len(raw)
    while i < n:
        ch = raw[i]
        if ch in _KUTIP_GANDA:
            j = i + 1
            while j < n:
                if raw[j] == "\\":
                    j += 2
                    continue
                if raw[j] in _KUTIP_GANDA:
                    break
                j += 1
            out.append(raw[i:j + 1])
            i = j + 1
        elif ch.isspace():
            j = i
            while j < n and raw[j].isspace():
                j += 1
            sebelum = out[-1][-1] if out and out[-1] else ""
            sesudah = raw[j] if j < n else ""
            if sebelum and sesudah and sebelum not in struktur and sesudah not in struktur:
                out.append(" ")
            i = j
        else:
            out.append(ch)
            i += 1
    return "".join(out).strip()


def _compress_json(raw):
    """
    Compress JSON menjadi satu baris tanpa mengubah isi (token persis seperti
    sumber; hanya spasi/enter di luar string yang dibuang).
    Bila JSON tidak valid tetapi berbentuk JSON (diawali '{' / '['), teks tetap
    dirapatkan jadi satu baris secara aman (lihat _rapatkan_json_rusak) dan
    notifikasi tetap diberikan terpisah. Teks bukan JSON dibiarkan apa adanya.
    """
    raw = raw.strip()
    if not raw:
        return ""
    raw, _n = revisi_kutip_miring(raw)    # revisi kutip miring (disetujui user)
    try:
        _json_loads_toleran(raw)
    except (ValueError, TypeError):
        if raw[:1] in ("{", "["):
            return _rapatkan_json_rusak(raw)
        return raw
    return "".join(_json_tokens(raw))


def _compress_response(raw):
    """
    Compress isi Response untuk kolom Response / UAT Result.
    - Response raw HTTP (diawali "HTTP/", mis. QRIS Kirimo): dipadatkan jadi
      satu baris seperti sebelumnya (format ini bukan JSON).
    - Selain itu: _compress_json (isi JSON tidak diubah; JSON rusak dibiarkan
      persis seperti sumber).
    """
    s = (raw or "").strip()
    if s[:5].upper() == "HTTP/":
        return re.sub(r"\s+", " ", s).strip()
    return _compress_json(s)


def split_request_response(remarks_text):
    """
    Memisahkan DAN memformat isi kolom Remarks menjadi bagian Request dan
    Response sesuai format Lampiran 7C.

    Format Remarks (sumber, dari UAT Script):
        URL:
        <url>

        Headers:
        [ Key: Value ... ]

        Request Body:
        { ... }

        Response:
        { ... }

    Format hasil (Lampiran 7C):
        Request:
            URL Endpoint:
            <url>

            Header Request:
            [
              "Key=Value",
              ...
            ]

            Request Body:
            { ...pretty... }

        Response:
            Response Body:
            { ... }

    Returns:
        tuple: (request_content, response_content) keduanya sudah di-strip.
    """
    if not remarks_text or remarks_text.strip().lower() == "none":
        return "", ""

    text = remarks_text.replace("\r\n", "\n").replace("\r", "\n")
    text = _normalize_inline_markers(text)

    blocks = _parse_remarks_blocks(text)

    url_raw = blocks.get("url", "")
    headers_raw = blocks.get("headers", "")
    body_raw = blocks.get("request_body", "")
    response_raw = blocks.get("response", "")

    # URL kadang diawali HTTP method (contoh: "POST https://..."). Ambil apa
    # adanya, hanya bersihkan whitespace.
    url_raw = url_raw.strip()

    # Susun bagian Request
    request_blocks = []
    if url_raw:
        request_blocks.append(f"URL Endpoint:\n{url_raw}")
    if headers_raw:
        request_blocks.append(f"Header Request:\n{_format_headers(headers_raw)}")
    if body_raw:
        request_blocks.append(f"Request Body:\n{_pretty_json(body_raw)}")

    request_part = "\n\n".join(request_blocks).strip()

    # Susun bagian Response (Response Body di-compress, satu baris)
    if response_raw:
        response_part = f"Response Body:\n{_compress_response(response_raw)}"
    else:
        response_part = ""

    # Fallback: jika format tidak dikenali sama sekali, pisahkan sederhana
    # pada penanda "Response" agar data tidak hilang.
    if not request_part and not response_part:
        m = re.search(r"(?i)response(?:\s*body)?\s*:", text)
        if m:
            request_part = text[:m.start()].strip()
            response_part = text[m.end():].strip()
        else:
            request_part = text.strip()

    return request_part, response_part


def _parse_qris_request_block(request_raw):
    """
    Parse blok Request QRIS (format "raw HTTP") menjadi (url, headers_list, body).

    Menangani 2 variasi:
      Variasi A (raw HTTP):
        Request:
        POST /snap-qris/v1.1/qr/qr-mpm-generate HTTP/1.1
        Host: ob-sandbox.banksampoerna.co.id
        Authorization: Bearer xxx
        Content-Type: application/json
        ...
        <baris kosong>
        {JSON body}
      Variasi B (pakai label URL:):
        URL: https://api-staging.kirimo.dev/provider/v1.0/qr/qr-mpm-notify
        Authorization: Bearer xxx
        Content-Type: application/json
        ...
        <baris kosong>
        {JSON body}

    Returns:
        tuple: (url, headers_list, body)
            url          : str URL endpoint (bisa "" jika tak ditemukan)
            headers_list : list[str] item "Key: Value" (apa adanya)
            body         : str isi body (bisa "")
    """
    text = request_raw.replace("\r\n", "\n").replace("\r", "\n")
    lines = text.split("\n")

    # Buang label pembuka "Request:" bila berdiri sendiri di awal.
    while lines and lines[0].strip().lower().rstrip(":") == "request":
        lines = lines[1:]

    # Pisahkan header-area dan body: body dimulai setelah BARIS KOSONG pertama.
    # (Konvensi HTTP: header dan body dipisah baris kosong.)
    body = ""
    header_area = lines
    for i, ln in enumerate(lines):
        if ln.strip() == "":
            header_area = lines[:i]
            body = "\n".join(lines[i + 1:]).strip()
            break

    url_label = ""        # dari baris "URL: ..." bila ada
    request_line = ""     # baris "METHOD /path HTTP/x" apa adanya
    host_line = ""        # baris "Host: ..." apa adanya
    headers_list = []

    for ln in header_area:
        s = ln.strip()
        if not s:
            continue
        # Baris label URL eksplisit
        m_url = re.match(r"(?i)^url\s*:\s*(.+)$", s)
        if m_url:
            url_label = m_url.group(1).strip()
            continue
        # Request line HTTP: "METHOD /path HTTP/x.y" -> disimpan APA ADANYA
        if re.match(r"^([A-Z]+)\s+(\S+)\s+HTTP/\d(?:\.\d)?$", s):
            request_line = s
            continue
        # Header "Key: Value"
        if ":" in s:
            key, val = s.split(":", 1)
            key = key.strip()
            val = val.strip()
            if key.lower() == "host":
                # Host dipakai untuk URL Endpoint, TIDAK dimasukkan ke Header.
                host_line = s
            else:
                headers_list.append(f"{key}: {val}")

    # Susun URL Endpoint:
    #  - Jika ada label "URL:" -> pakai nilainya apa adanya.
    #  - Jika ada request line -> tampilkan PERSIS: request line + baris Host.
    if url_label:
        url = url_label
    elif request_line:
        url = request_line + (("\n" + host_line) if host_line else "")
    else:
        url = ""

    return url, headers_list, body


def split_request_response_qris(remarks_text):
    """
    Parser QRIS: deteksi otomatis URL Endpoint, Header Request, dan Request Body
    dari kolom Remark (format raw HTTP), lalu susun ke format Lampiran 7C yang
    sama seperti VA. Bagian Response dipisah & di-compress.

    Returns:
        tuple: (request_content, response_content)
    """
    if not remarks_text or remarks_text.strip().lower() == "none":
        return "", ""

    text = _fix_response_label(remarks_text.replace("\r\n", "\n").replace("\r", "\n"))

    # DETEKSI FORMAT:
    # Sebagian mitra QRIS memakai format BERLABEL (mis. "Request headers:" /
    # "Request body:" / "Response body:" dengan header berbentuk JSON object),
    # PERSIS seperti format VA. Bila terdeteksi, gunakan parser VA yang sudah
    # menangani label & header JSON dengan benar (menghindari header salah
    # masuk ke Request Body).
    if re.search(r"(?im)^\s*request\s+header", text) or re.search(r"(?im)^\s*request\s+body", text):
        return split_request_response(remarks_text)

    # Selain itu: format "raw HTTP" (mis. Kirimo) -> parser QRIS khusus.
    # Pisahkan Request vs Response pada penanda "Response:" (utamakan baris utuh).
    matches = list(re.finditer(r"(?im)^\s*response(?:\s*body)?\s*:\s*$", text))
    if not matches:
        matches = list(re.finditer(r"(?i)\bresponse(?:\s*body)?\s*:", text))

    if matches:
        m = matches[-1]
        request_raw = text[:m.start()].strip()
        response_raw = text[m.end():].strip()
    else:
        request_raw = text.strip()
        response_raw = ""

    url, headers_list, body = _parse_qris_request_block(request_raw)

    request_blocks = []
    if url:
        request_blocks.append(f"URL Endpoint:\n{url}")
    if headers_list:
        # Susun jadi array seperti VA: satu header per baris, "Key=Value".
        headers_raw = "\n".join(headers_list)
        request_blocks.append(f"Header Request:\n{_format_headers(headers_raw)}")
    if body:
        request_blocks.append(f"Request Body:\n{_pretty_json(body)}")

    request_part = "\n\n".join(request_blocks).strip()

    # Fallback: jika tidak ada satupun blok terdeteksi, pakai request mentah.
    if not request_part:
        request_part = request_raw

    if response_raw:
        response_part = f"Response Body:\n{_compress_response(response_raw)}"
    else:
        response_part = ""

    return request_part, response_part


def split_request_response_raw(remarks_text):
    """
    Varian untuk produk QRIS: SELURUH isi Remark selain bagian Response
    dimasukkan APA ADANYA ke kolom Request (tanpa di-parse jadi URL Endpoint/
    Header/Request Body). Bagian Response dipisah dan di-compress.

    Aturan pemisahan:
      - Cari penanda "Response:" / "Response Body:" (case-insensitive).
      - Teks SEBELUM penanda -> kolom Request (mentah, apa adanya).
      - Teks SETELAH penanda  -> kolom Response (di-compress bila JSON).
      - Jika tidak ada penanda Response -> seluruh teks masuk ke Request,
        Response kosong.

    Catatan: label pembuka "Request:" di awal (jika ada) dipertahankan apa
    adanya sesuai permintaan (tidak diubah/dihapus).

    Returns:
        tuple: (request_content, response_content)
    """
    if not remarks_text or remarks_text.strip().lower() == "none":
        return "", ""

    text = remarks_text.replace("\r\n", "\n").replace("\r", "\n")

    # Cari penanda Response (ambil kemunculan terakhir agar tak salah tangkap
    # kata 'response' di dalam body request). Umumnya penanda berdiri di awal
    # baris.
    matches = list(re.finditer(r"(?im)^\s*response(?:\s*body)?\s*:\s*$", text))
    if not matches:
        # fallback: penanda 'Response:' di mana saja
        matches = list(re.finditer(r"(?i)\bresponse(?:\s*body)?\s*:", text))

    if matches:
        m = matches[-1]
        request_raw = text[:m.start()].strip()
        response_raw = text[m.end():].strip()
    else:
        request_raw = text.strip()
        response_raw = ""

    # Request: apa adanya (mentah). Response: compress bila JSON.
    request_part = request_raw
    if response_raw:
        response_part = f"Response Body:\n{_compress_response(response_raw)}"
    else:
        response_part = ""

    return request_part, response_part


# ============================================================
# MAPPING LOGIC
# ============================================================

def extract_sub_number(nomor_kasus_tes):
    """
    Extract sub-number dari Nomor Kasus Tes.
    Contoh: "2.3" -> 3, "7.15" -> 15, "1.1" -> 1

    Args:
        nomor_kasus_tes: String nomor kasus (e.g., "2.3")

    Returns:
        int: Sub-number (1-based index untuk baris di Lampiran 7C)
    """
    parts = nomor_kasus_tes.split('.')
    if len(parts) >= 2:
        try:
            return int(parts[1])
        except ValueError:
            return None
    return None


def map_result_value(hasil_aktual):
    """
    Map Hasil Aktual ke Result value di Lampiran 7C.

    Mengacu pada legend "KET" di UAT Script:
    - "Berhasil"          -> "PASS"     (sesuai hasil yang diharapkan)
    - "Gagal"             -> "NOT PASS" (tidak sesuai hasil yang diharapkan)
    - "Tidak dites"       -> "N/A"      (di luar scope / tidak ada alat pendukung)
    - "Belum dites"       -> "N/A"      (script belum waktunya dites)
    - "Siap dites"        -> "N/A"      (menunggu update fixing dari vendor)
    - "Butuh Konfirmasi"  -> "N/A"      (butuh konfirmasi user/vendor)
    - Lainnya             -> nilai asli
    """
    if not hasil_aktual:
        return ""
    kategori = kategori_status(hasil_aktual)
    if kategori:
        return kategori
    return hasil_aktual


def _is_valid_json(raw):
    """True jika teks bisa di-parse sebagai JSON."""
    raw = (raw or "").strip()
    if not raw:
        return False
    try:
        _json_loads_toleran(raw)
        return True
    except (ValueError, TypeError):
        return False


def _masalah_json_lain(teks):
    """Uraian singkat kesalahan JSON (selain kutip miring); '' bila valid."""
    try:
        _json_loads_toleran(teks)
        return ""
    except (ValueError, TypeError):
        pass
    if re.search(r'"\s*=\s*["{\[\d]', teks):
        return "pemisah key & value memakai '=' (seharusnya ':')"
    try:
        json.loads(teks, strict=False)
    except json.JSONDecodeError as e:
        return f"{e.msg} (baris {e.lineno} kolom {e.colno})"
    except (ValueError, TypeError):
        pass
    return "format/syntax JSON tidak valid"


PREFIX_REVISI = "DIREVISI"


def _pesan_json(nama_bagian, raw):
    """Pesan JSON tidak valid; bila hanya karena kutip miring -> pesan revisi."""
    baru, n = revisi_kutip_miring(raw)
    if n:
        return (f"{PREFIX_REVISI} - {nama_bagian}: {n} tanda kutip miring \u201c \u201d diganti "
                f"kutip biasa \" (isi lain tidak diubah). Mohon perbaiki juga di UAT Script.")
    return _describe_json_problem(nama_bagian, raw)


def _describe_json_problem(nama_bagian, raw):
    """
    Susun pesan notifikasi untuk JSON yang tidak valid (TIDAK mengubah data).

    - Bila ada lebih dari satu blok JSON berurutan (mis. JSON Response menempel
      setelah Request Body tanpa label "Response:"), pesan menjelaskan hal itu.
    - Selain itu, pesan menyebut jenis kesalahan serta baris & kolomnya.
    """
    text = (raw or "").strip()
    if "\u201c" in text or "\u201d" in text:
        pesan = (f"{nama_bagian} bukan JSON valid: memakai tanda kutip miring \u201c \u201d "
                 f"(biasanya akibat autocorrect Word/Excel), seharusnya kutip biasa \"")
        biasa = text
        for c in "\u201c\u201d\u201e\u201f\u2033":
            biasa = biasa.replace(c, '"')
        lain = _masalah_json_lain(biasa)
        if lain:
            pesan += f"; selain itu {lain}"
        return pesan + " - mohon cek & perbaiki di UAT Script (isi tidak diubah oleh aplikasi)."
    try:
        decoder = json.JSONDecoder(strict=False)
        _, end = decoder.raw_decode(text)
        sisa = text[end:].strip()
        if sisa:
            cuplikan = re.sub(r"\s+", " ", sisa)[:45]
            return (
                f"{nama_bagian} bukan JSON valid (format/syntax): ada teks/blok tambahan setelah "
                f"JSON pertama, diawali \"{cuplikan}\" (kemungkinan label Response tanpa titik dua "
                f"atau Response menempel) - mohon cek manual."
            )
    except (ValueError, TypeError):
        pass
    try:
        _json_loads_toleran(text)
        return f"{nama_bagian} bukan JSON valid (format/syntax) - mohon cek manual."
    except json.JSONDecodeError as e:
        return (
            f"{nama_bagian} bukan JSON valid (format/syntax): {e.msg}, "
            f"baris {e.lineno} kolom {e.colno} - mohon cek manual."
        )
    except (ValueError, TypeError):
        return f"{nama_bagian} bukan JSON valid (format/syntax) - mohon cek manual."


def detect_anomalies(row_data, display_no=None, request_mode="default"):
    """
    Deteksi kondisi ABNORMAL pada satu baris UAT agar bisa ditampilkan sebagai
    peringatan (tidak mengubah data apa pun - hanya memberi tahu).

    PENTING: fungsi ini TIDAK mengubah data apa pun. Hanya melaporkan lokasi
    potensi masalah agar bisa di-cross-check manual oleh pengguna.

    Kondisi yang dideteksi (khusus baris dengan Hasil Aktual = "Berhasil"):
      1. Remarks kosong padahal hasil Berhasil
      2. Ada bagian log yang hilang (URL / Header / Request Body / Response)
      3. Request Body atau Response Body bukan JSON valid (syntax rusak)
      4. Response Body kosong padahal hasil Berhasil
      5. Ada item Header yang tidak berbentuk "Key=Value" (tidak wajar)

    Args:
        row_data: dict baris UAT (punya 'nomor_kasus_tes', 'hasil_aktual', 'remarks')
        display_no: (opsional) nomor kasus SESUAI penomoran Lampiran 7C yang
            tampil di dokumen (mis. "6.2"). Jika diberikan, nomor inilah yang
            dipakai pada pesan peringatan agar konsisten dengan tabel. Jika
            None, dipakai 'nomor_kasus_tes' asli dari file UAT.

    Returns:
        list[str]: daftar pesan peringatan (kosong jika tidak ada anomali)
    """
    warnings = []
    kasus = display_no if display_no is not None else row_data.get('nomor_kasus_tes', '?')
    hasil = str(row_data.get('hasil_aktual', '')).strip().lower()
    remarks = row_data.get('remarks', '') or ""

    if kategori_status(hasil) is None:
        warnings.append(
            f"Kasus {kasus}: status Hasil Aktual '{str(row_data.get('hasil_aktual', '')).strip()}' "
            f"tidak dikenali (bukan Berhasil/Gagal/Tidak dites/Belum dites/N/A) — mohon cek; "
            f"Remarks diproses sebagai log Request/Response.")
        return warnings

    # Baris N/A tanpa alasan di Remarks -> beri tahu.
    if status_tidak_dites(hasil):
        if not remarks.strip() or remarks.strip().lower() == "none":
            warnings.append(
                f"Kasus {kasus}: '{str(row_data.get('hasil_aktual', '')).strip()}' tetapi kolom "
                f"Remarks kosong (tidak ada alasan) — Notes kosong (case pertama API ini juga tanpa alasan).")
        return warnings

    # Hanya periksa baris yang seharusnya punya log (Berhasil)
    if kategori_status(hasil) != "PASS":
        return warnings

    if not remarks.strip() or remarks.strip().lower() == "none":
        warnings.append(f"Kasus {kasus}: hasil 'Berhasil' tetapi kolom Remarks kosong.")
        return warnings

    # Status 'Berhasil' tetapi Remarks berisi alasan tidak dites (bukan log)
    # -> kemungkinan Hasil Aktual salah isi. Hanya notifikasi; data tidak diubah.
    if _RE_REMARK_TIDAK_DITES.search(remarks) and not _remark_berisi_log(remarks):
        ringkas = re.sub(r"\s+", " ", remarks.strip())[:80]
        status_asli = str(row_data.get('hasil_aktual', '')).strip()
        warnings.append(
            f"Kasus {kasus}: Hasil Aktual '{status_asli}' tetapi "
            f"Remarks berisi \"{ringkas}\" — sepertinya "
            f"seharusnya 'Tidak dites'. Mohon cek UAT Script (Remarks saat ini masuk ke kolom Request).")
        return warnings

    text = _fix_response_label(remarks.replace("\r\n", "\n").replace("\r", "\n"))

    # Bila QRIS tapi formatnya BERLABEL (Request headers:/Request body:),
    # perlakukan seperti format default (parser VA) agar deteksi akurat.
    if request_mode == "qris" and (
        re.search(r"(?im)^\s*request\s+header", text) or re.search(r"(?im)^\s*request\s+body", text)
    ):
        request_mode = "default"

    if request_mode == "qris":
        # Ekstrak bagian memakai parser QRIS (format raw HTTP).
        rmatch = list(re.finditer(r"(?im)^\s*response(?:\s*body)?\s*:\s*$", text))
        if not rmatch:
            rmatch = list(re.finditer(r"(?i)\bresponse(?:\s*body)?\s*:", text))
        if rmatch:
            mm = rmatch[-1]
            req_raw = text[:mm.start()].strip()
            resp_raw = text[mm.end():].strip()
        else:
            req_raw, resp_raw = text.strip(), ""
        q_url, q_headers, q_body = _parse_qris_request_block(req_raw)
        blocks = {
            "url": q_url,
            "headers": "\n".join(q_headers),
            "request_body": q_body,
            "response": resp_raw,
        }
    else:
        text = _normalize_inline_markers(text)
        blocks = _parse_remarks_blocks(text)

    # (1b) URL Endpoint berisi teks lain selain URL (mis. label Header yang
    # tidak dikenali ikut terbawa) -> beri tahu.
    baris_url = [b.strip() for b in blocks.get("url", "").split("\n") if b.strip()]
    lain = [b for b in baris_url[1:] if not re.match(r"(?i)^host\s*:", b)]
    if lain:
        cuplikan = re.sub(r"\s+", " ", lain[0])[:50]
        warnings.append(f"Kasus {kasus}: bagian URL Endpoint berisi teks lain selain URL "
                        f"(\"{cuplikan}\") - mohon cek label di UAT Script.")

    # (2) Bagian yang hilang
    if not blocks.get("url", "").strip():
        warnings.append(f"Kasus {kasus}: bagian URL tidak ditemukan pada Remarks.")
    if not blocks.get("headers", "").strip():
        warnings.append(f"Kasus {kasus}: bagian Header tidak ditemukan pada Remarks.")
    if not blocks.get("request_body", "").strip():
        warnings.append(f"Kasus {kasus}: bagian Request Body tidak ditemukan pada Remarks.")
    if not blocks.get("response", "").strip():
        warnings.append(f"Kasus {kasus}: bagian Response tidak ditemukan pada Remarks.")

    # (3) JSON tidak valid (hanya cek jika bagiannya ada).
    # Spasi/enter TIDAK divalidasi (parser toleran). Yang dilaporkan hanyalah
    # kesalahan struktur JSON, lengkap dengan lokasi atau penyebab dugaan.
    # Isi data TIDAK diubah - hanya diberi tahu agar bisa dicek manual.
    body_raw = blocks.get("request_body", "")
    if body_raw.strip() and not _is_valid_json(body_raw):
        warnings.append(f"Kasus {kasus}: " + _pesan_json("Request Body", body_raw))

    resp_raw = blocks.get("response", "")
    if resp_raw.strip():
        if request_mode == "qris" and resp_raw.lstrip()[:5].upper() == "HTTP/":
            # Response QRIS berupa raw HTTP: cek JSON pada bagian body
            # (setelah baris kosong pertama), bila ada.
            parts = re.split(r"\n[ \t]*\n", resp_raw.strip(), maxsplit=1)
            http_body = parts[1].strip() if len(parts) > 1 else ""
            if http_body and not _is_valid_json(http_body):
                warnings.append(
                    f"Kasus {kasus}: " + _describe_json_problem("Response Body (setelah header HTTP)", http_body)
                )
        elif not _is_valid_json(resp_raw):
            warnings.append(f"Kasus {kasus}: " + _pesan_json("Response Body", resp_raw))
        if re.match(r"(?i)^\s*((GET|POST|PUT|PATCH|DELETE)\s+)?https?://", resp_raw):
            warnings.append(f"Kasus {kasus}: kolom Response diawali URL - mohon cek label "
                            f"Remarks di UAT Script (URL seharusnya di bagian Request).")
    else:
        # (4) Response kosong padahal Berhasil
        warnings.append(
            f"Kasus {kasus}: hasil 'Berhasil' tetapi Response Body kosong - mohon cek manual."
        )

    if blocks.get("_url_dari"):
        asal = "Response" if blocks["_url_dari"] == "response" else "Request Body"
        warnings.append(f"Kasus {kasus}: URL tertulis di bawah label {asal} pada Remarks - "
                        f"ditampilkan di bagian URL Endpoint (isi URL tidak diubah). Mohon cek label di UAT Script.")

    # (5) Header ada item yang tidak berbentuk Key=Value
    headers_raw = blocks.get("headers", "")
    if headers_raw.strip():
        for item in _iter_header_items(headers_raw):
            # Item wajar bila mengandung pemisah ':' atau '=' antara key & value
            if ("=" not in item) and (":" not in item):
                preview = item[:40] + ("..." if len(item) > 40 else "")
                warnings.append(
                    f"Kasus {kasus}: ada Header tidak wajar (bukan Key=Value): '{preview}' - mohon cek manual."
                )
                break  # cukup satu peringatan header per kasus

        # (6) Periksa hasil yang TAMPIL di 7C (hanya notifikasi, data tidak diubah)
        for pesan in _cek_header_tampil(_format_headers(headers_raw.strip())):
            warnings.append(f"Kasus {kasus}: {pesan} - mohon cek manual (tidak diubah).")

    return warnings


def _cek_header_tampil(header_7c):
    """Daftar masalah pada Header yang tampil di Lampiran 7C:
    value kosong, kutip tidak berpasangan, atau key mengandung spasi."""
    masalah = []
    for baris in (header_7c or "").split("\n")[1:-1]:
        item = re.sub(r'^\s*"', "", baris.rstrip())
        item = re.sub(r'",?$', "", item)
        if "=" not in item:
            continue                      # sudah dinotifikasi di (5)
        key, val = item.split("=", 1)
        nama = key.strip()[:30] or "(tanpa nama)"
        if not val.strip():
            masalah.append(f"Header '{nama}' value-nya kosong")
        if (item.count('"') % 2) or (item.count("\u201c") != item.count("\u201d")):
            masalah.append(f"Header '{nama}' tanda kutipnya tidak berpasangan")
        if re.match(r"(?i)^(request|response|body|payload|url|endpoint)\b", key.strip()):
            masalah.append(f"Header '{nama}' tampak seperti label lain (Request/Response) yang ikut masuk ke Header")
        elif " " in key.strip():
            masalah.append(f"Nama header '{nama}' mengandung spasi")
    return masalah


def _iter_header_items(headers_raw):
    """
    Kembalikan daftar item header (string) dari blok Header mentah, mendukung
    JSON object, JSON array, maupun baris polos. Hanya untuk PEMERIKSAAN
    (tidak mengubah data).
    """
    raw = headers_raw.strip()
    items = []
    parsed = None
    try:
        parsed = json.loads(raw)
    except (ValueError, TypeError):
        parsed = None

    if isinstance(parsed, dict):
        for k, v in parsed.items():
            if isinstance(v, list):
                v = ", ".join(str(x) for x in v)
            items.append(f"{k}: {v}")
    elif isinstance(parsed, list):
        items = [str(x) for x in parsed]
    else:
        for line in raw.split("\n"):
            s = line.strip().rstrip(",")
            if not s or s in ("[", "]", "{", "}"):
                continue
            if _HEADER_TABLE_TITLE_RE.match(s):
                continue
            row = _header_table_row(s)
            if row:
                items.append(f"{row[0]}={row[1]}")
                continue
            if len(s) >= 2 and s[0] == '"' and s[-1] == '"':
                s = s[1:-1]
            items.append(s)
    return items


def map_uat_to_lampiran(uat_data, collect_warnings=False, profile=None,
                        pakai_referensi_notes=True, sembunyikan_api_tidak_digunakan=True):
    """
    Map data dari UAT Script ke struktur Lampiran 7C.

    Mengimplementasikan logika "fill empty only" untuk section yang di-share.

    Args:
        uat_data: Dict hasil dari read_uat_script()
        collect_warnings: jika True, kembalikan tuple (lampiran_data, warnings)
        profile: dict profil produk dari PRODUCT_PROFILES (punya 'sections',
            'mapping', 'renumber'). Jika None, dipakai profil FT/VA (perilaku
            lama) demi kompatibilitas.

    Returns:
        dict: {
            section_name: [
                {
                    'no': int,
                    'service': str,
                    'scenario': str,
                    'expected_result': str,
                    'request': str,
                    'response': str,
                    'result': str,
                    'notes': str,
                }
                atau None (jika row belum terisi)
            ]
        }
    """
    # Pilih profil produk (default: FT/VA demi kompatibilitas)
    if profile is None:
        profile = PRODUCT_PROFILES["FT_VA"]
    sections_def = profile["sections"]
    mapping_def = profile["mapping"]
    request_mode = profile.get("request_mode", "default")
    skip_warnings = profile.get("skip_warnings", False)

    # Inisialisasi struktur Lampiran 7C dengan None untuk setiap row
    lampiran_data = {}
    for section_name, count in sections_def:
        lampiran_data[section_name] = [None] * count

    warnings = []
    # Tunda pengumpulan peringatan: simpan (target_section, sub_num, row_data)
    # dulu. Setelah semua mapping selesai, kita tahu section mana saja yang
    # terisi -> prefix Lampiran 7C bisa dihitung akurat, lalu peringatan dibuat
    # dengan nomor kasus SESUAI penomoran dokumen (mis. VA -> 6.x).
    pending_anomaly_checks = []
    pending_notes_ref = []      # case yang Notes-nya diambil dari referensi Veloka
    case_dibuang = []           # (section UAT, row) yang bukan milik API tsb

    # Proses mapping berdasarkan urutan prioritas
    for uat_section, _, target_section, fill_empty_only in mapping_def:
        if uat_section not in uat_data:
            continue

        rows = uat_data[uat_section]
        target_count = None
        for sec_name, sec_count in sections_def:
            if sec_name == target_section:
                target_count = sec_count
                break

        if target_count is None:
            continue

        # Alasan level API: Remarks case pertama (x.1) yang tidak dites, mis.
        # "Tidak dites karena Mitra tidak menggunakan Balance Services". Alasan
        # ini dipakai sebagai Notes case lain di API yang sama yang Remarks-nya
        # kosong (teks disalin apa adanya dari UAT Script).
        alasan_api = _alasan_level_api(rows)
        # Semua case API ini tidak dites? (syarat memakai alasan level API acuan)
        # Buang case yang BUKAN milik API ini (mis. Cashback 10.x yang terbaca
        # di bawah SKNBI 6.x karena tidak ada judul section) agar tidak menimpa
        # case asli API (6.1-6.3).
        rows, dibuang = _saring_case_section(rows)
        for r in dibuang:
            case_dibuang.append((uat_section, r))
        semua_na = bool(rows) and all(status_tidak_dites(r.get('hasil_aktual')) for r in rows)

        for row_data in rows:
            sub_num = extract_sub_number(row_data['nomor_kasus_tes'])
            if sub_num is None or sub_num < 1 or sub_num > target_count:
                continue

            row_idx = sub_num - 1  # Convert ke 0-based index

            # Cek apakah harus fill empty only
            if fill_empty_only and lampiran_data[target_section][row_idx] is not None:
                continue

            # Parse remarks
            hasil_aktual = row_data['hasil_aktual']
            remarks_text = row_data['remarks']

            request_content = ""
            response_content = ""
            notes = ""
            result_value = map_result_value(hasil_aktual)

            # Service diambil dari kolom Nama Modul
            service = row_data.get('nama_modul', '') or target_section

            # Cek kondisi khusus
            if status_tidak_dites(hasil_aktual) and not status_menunggu(hasil_aktual):
                # Tidak dites / Belum dites: baris tetap ditampilkan (Result N/A).
                # Kolom Request & Response dikosongkan, dan isi Remark dipindahkan
                # ke kolom Notes (apa adanya).
                request_content = ""
                response_content = ""
                if remarks_text and remarks_text.strip().lower() != "none":
                    notes = remarks_text.strip()
                else:
                    # Remark kosong: pakai alasan level API (Remarks case x.1)
                    # bila ada; bila tidak, Notes kosong.
                    notes = alasan_api
            elif not remarks_text or remarks_text.lower() == "none":
                # Remarks kosong: Request & Response kosong. Untuk status N/A
                # Notes memakai alasan level API (Remarks case x.1) bila ada.
                notes = alasan_api if result_value == "N/A" else ""
            elif (status_menunggu(hasil_aktual)
                  and not _remark_berisi_log(remarks_text)):
                # Siap dites / Butuh konfirmasi TANPA log: Remark hanya berupa
                # catatan/notifikasi -> dilampirkan ke kolom Notes (apa adanya).
                # Bila ADA log, diproses seperti biasa ke Request/Response.
                notes = remarks_text.strip()
            elif request_mode == "qris":
                # QRIS: parser khusus raw HTTP -> URL/Header/Body terdeteksi
                # otomatis dan disusun seperti VA. Response dipisah & compress.
                request_content, response_content = split_request_response_qris(remarks_text)
            else:
                # Pisahkan Remarks menjadi Request (URL+Headers+Request Body)
                # dan Response (isi setelah penanda "Response:")
                request_content, response_content = split_request_response(remarks_text)

            # Masih kosong & N/A -> ambil Notes dari referensi UAT Script Veloka.
            notes_ref = False
            if (result_value == "N/A" and not notes and not request_content
                    and not response_content and pakai_referensi_notes):
                notes = notes_dari_referensi(uat_section, row_data, semua_na)
                notes_ref = bool(notes)

            # Tunda pemeriksaan anomali sampai penomoran final diketahui.
            pending_anomaly_checks.append((target_section, sub_num, row_data))
            if notes_ref:
                pending_notes_ref.append((target_section, sub_num, row_data))

            lampiran_data[target_section][row_idx] = {
                'no': sub_num,
                'no_full': row_data['nomor_kasus_tes'],
                'service': service,
                'scenario': row_data.get('langkah_tes', '') or f"Skenario {row_data['nomor_kasus_tes']}",
                'expected_result': row_data.get('hasil_diharapkan', ''),
                'request': request_content,
                'response': response_content,
                'result': result_value,
                'notes': notes,
            }

    # API yang TIDAK DIGUNAKAN (semua case-nya N/A / tidak dites) tidak
    # ditampilkan di Lampiran 7C: blok info (Nama Penyedia/Pengguna/Layanan
    # API/Tanggal) & tabelnya dihilangkan. Penomoran section berikutnya ikut
    # bergeser (sama seperti section yang tidak dipindah ke 7C).
    api_disembunyikan = []
    if sembunyikan_api_tidak_digunakan:
        for section_name, _count in sections_def:
            baris = [r for r in lampiran_data.get(section_name, []) if r is not None]
            if baris and all(str(r.get("result", "")).strip().upper() == "N/A" for r in baris):
                api_disembunyikan.append((section_name, len(baris)))
                lampiran_data[section_name] = [None] * len(lampiran_data[section_name])

    renumber = profile.get("renumber", True)

    # Hitung prefix Lampiran 7C per section BERDASARKAN urutan section yang
    # benar-benar terisi (logika identik dengan render dokumen). Section tanpa
    # data tidak ditampilkan sehingga prefix bergeser. Contoh: bila Interbank
    # BI FAST (4.x sumber) dilewati, maka RTGS menjadi section ke-4 -> prefix 4.
    section_prefix_map = {}
    prefix = 0
    for section_name, _count in sections_def:
        rows = lampiran_data.get(section_name, [])
        if any(r is not None for r in rows):
            prefix += 1
            section_prefix_map[section_name] = prefix

    # Bangun peringatan dengan nomor kasus SESUAI penomoran Lampiran 7C.
    #   - renumber=True  (FT/VA) : nomor = {prefix_section}.{sub_num}
    #   - renumber=False (QRIS)  : nomor = nomor kasus ASLI dari script
    # Jika profil menandai skip_warnings (mis. QRIS), lewati sama sekali.
    for target_section, sub_num, row_data in (
        [] if skip_warnings else pending_anomaly_checks
    ):
        section_prefix = section_prefix_map.get(target_section)
        if section_prefix is None:
            # Section ini akhirnya tidak ditampilkan -> lewati peringatannya.
            continue
        if renumber:
            display_no = f"{section_prefix}.{sub_num}"
        else:
            display_no = row_data['nomor_kasus_tes']
        w = detect_anomalies(row_data, display_no=display_no, request_mode=request_mode)
        # Remarks kosong tapi Notes sudah terisi alasan level API -> tidak perlu
        # notifikasi "tidak ada alasan".
        terisi = lampiran_data[target_section][sub_num - 1]
        if terisi and terisi.get("notes"):
            w = [x for x in w if "Remarks kosong (tidak ada alasan)" not in x]
        warnings.extend(w)

    # Notifikasi: case yang tidak dimasukkan ke 7C karena bukan milik API-nya.
    if not skip_warnings:
        for uat_section, r in case_dibuang:
            warnings.append(
                f"Kasus {r.get('nomor_kasus_tes', '?')} ({r.get('nama_modul', '') or '-'}: "
                f"{str(r.get('langkah_tes', '')).strip()[:40]}) terbaca di bawah section "
                f"'{uat_section}' tetapi bukan bagian API tersebut — tidak dimasukkan ke Lampiran 7C.")

    for section_name, n in api_disembunyikan:
        warnings.append(
            f"API '{section_name}' tidak digunakan (semua {n} case tidak dites/N/A) - "
            f"tabel & keterangannya tidak ditampilkan di Lampiran 7C.")

    # Satu notifikasi ringkas: Notes yang diisi dari referensi UAT Script Veloka.
    nomor_ref = []
    for target_section, sub_num, row_data in pending_notes_ref:
        section_prefix = section_prefix_map.get(target_section)
        if section_prefix is None:
            continue
        nomor_ref.append(f"{section_prefix}.{sub_num}" if renumber else row_data['nomor_kasus_tes'])
    if nomor_ref:
        warnings.append(
            f"Notes {len(nomor_ref)} case tidak dites diisi dari referensi UAT Script Veloka "
            f"(Remarks di UAT Script ini kosong) — mohon dicek: kasus {', '.join(nomor_ref)}.")

    if collect_warnings:
        return lampiran_data, warnings
    return lampiran_data


# ============================================================
# WORD DOCUMENT GENERATOR
# ============================================================

def _set_page(section):
    """
    Set halaman LANDSCAPE dengan ukuran & margin sesuai contoh Lampiran 7C
    (Letter landscape: 27.94 x 21.59 cm).
    """
    from docx.enum.section import WD_ORIENT

    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width = Cm(27.94)
    section.page_height = Cm(21.59)
    # Margin sesuai contoh
    section.left_margin = Cm(0.9)
    section.right_margin = Cm(1.27)
    section.top_margin = Cm(1.27)
    section.bottom_margin = Cm(1.27)


def _set_table_fixed_layout(table, col_widths_twips):
    """
    Kunci lebar kolom tabel agar Word TIDAK meng-autofit (yang menyebabkan
    teks pecah vertikal). Caranya:
      1. Set tblLayout = fixed
      2. Set lebar total tabel (tblW)
      3. Definisikan <w:tblGrid> berisi lebar tiap kolom (twips)

    Args:
        table: objek tabel docx
        col_widths_twips: list lebar kolom dalam twips
    """
    tbl = table._tbl
    tblPr = tbl.tblPr

    # 1. Layout fixed (bukan autofit)
    layout = tblPr.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tblPr.append(layout)
    layout.set(qn("w:type"), "fixed")

    # 2. Lebar total tabel
    total = sum(col_widths_twips)
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(total))
    tblW.set(qn("w:type"), "dxa")

    # 3. Definisikan grid kolom (buang yang lama jika ada)
    old_grid = tbl.find(qn("w:tblGrid"))
    if old_grid is not None:
        tbl.remove(old_grid)
    grid = OxmlElement("w:tblGrid")
    for w in col_widths_twips:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(w))
        grid.append(gc)
    # tblGrid harus diletakkan tepat setelah tblPr
    tblPr.addnext(grid)


def _set_cell_background(cell, hex_color):
    """
    Memberi warna latar (shading) pada sebuah sel tabel.

    python-docx tidak menyediakan API langsung untuk shading sel, jadi kita
    menyisipkan elemen <w:shd> ke properti sel (tcPr) secara manual.

    Args:
        cell: objek sel tabel (docx table cell)
        hex_color: warna hex tanpa '#', contoh "ED7D31"
    """
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def _izinkan_putus_tengah_kata(paragraph):
    """
    Aktifkan pengaturan paragraf Word "Allow Latin text to wrap in the middle
    of a word" (<w:wordWrap w:val="0"/>).

    Tanpa ini, nilai panjang tanpa spasi (mis. token pada
    "Authorization=Bearer <token>") dipindah utuh ke baris baru oleh Word,
    sehingga tampak seperti ada ENTER setelah "Bearer". Dengan pengaturan ini
    teks disambung di baris yang sama dan dipotong per karakter di tepi kolom.
    TIDAK ada karakter yang ditambah/diubah — hanya cara Word membungkus baris.
    """
    pPr = paragraph._p.get_or_add_pPr()
    el = pPr.find(qn("w:wordWrap"))
    if el is None:
        el = OxmlElement("w:wordWrap")
        # urutan skema pPr: wordWrap berada sebelum spacing/ind/jc/... -> taruh
        # sebelum elemen pertama yang posisinya setelah wordWrap, bila ada.
        sesudah = ("w:overflowPunct", "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN",
                   "w:bidi", "w:adjustRightInd", "w:snapToGrid", "w:spacing", "w:ind",
                   "w:contextualSpacing", "w:mirrorIndents", "w:suppressOverlap", "w:jc",
                   "w:textDirection", "w:textAlignment", "w:textboxTightWrap",
                   "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange")
        anchor = next((pPr.find(qn(t)) for t in sesudah if pPr.find(qn(t)) is not None), None)
        if anchor is not None:
            anchor.addprevious(el)
        else:
            pPr.append(el)
    el.set(qn("w:val"), "0")


def _write_cell_rich(cell, text):
    """
    Menulis teks ke sel, di mana LABEL tertentu (URL Endpoint:, Header Request:,
    Request Body:, Response Body:) dibuat BOLD sedangkan isinya normal.

    Teks multi-baris: setiap baris jadi satu paragraf. Jika suatu baris diawali
    salah satu label, bagian label dicetak tebal dan sisanya (jika ada di baris
    yang sama) normal.
    """
    # Kosongkan paragraf default sel
    cell.text = ""
    lines = text.split("\n")

    first = True
    for line in lines:
        p = cell.paragraphs[0] if first else cell.add_paragraph()
        first = False
        _izinkan_putus_tengah_kata(p)

        matched_label = None
        for label in BOLD_LABELS:
            if line.strip() == label or line.startswith(label):
                matched_label = label
                break

        if matched_label:
            run_label = p.add_run(matched_label)
            run_label.font.bold = True
            run_label.font.name = FONT_NAME
            sisa = line[len(matched_label):]
            if sisa:
                run_rest = p.add_run(sisa)
                run_rest.font.name = FONT_NAME
        else:
            run = p.add_run(line)
            run.font.name = FONT_NAME


def _add_footer_notes(doc):
    """
    Menambahkan catatan/ketentuan resmi ASPI di akhir dokumen (sekali saja).
    Font Calibri ukuran 10. Butir utama diberi penanda "-", sub-poin (a-d)
    diberi indentasi. Teks ini WAJIB ada dan tidak boleh dihapus.
    """
    # Beri sedikit jarak dari tabel terakhir
    doc.add_paragraph()

    for level, text in FOOTER_NOTES:
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(2)
        pf.line_spacing = 1.0
        if level == 0:
            # Butir utama: penanda "-"
            marker = "-\t"
            pf.left_indent = Cm(0.5)
        else:
            # Sub-poin: indentasi lebih dalam, penanda huruf sudah termasuk teks
            marker = ""
            pf.left_indent = Cm(1.2)
        run = p.add_run(marker + text)
        run.font.name = FONT_NAME
        run.font.size = Pt(10)


def build_lampiran_document(lampiran_data, profile=None, pengguna_layanan=None,
                            tanggal_pengujian=None):
    """
    Membangun dokumen Word Lampiran 7C dari data hasil mapping dan
    mengembalikan objek Document (tanpa menyimpan ke disk).

    Fungsi ini dipakai bersama oleh CLI (main.py) maupun aplikasi web (app.py).

    Args:
        lampiran_data: Dict hasil dari map_uat_to_lampiran()
        profile: dict profil produk dari PRODUCT_PROFILES. Menentukan urutan
            section yang dirender dan cara penomoran kolom No. Jika None,
            dipakai profil FT/VA (perilaku lama).
        pengguna_layanan: isi "Nama Pengguna Layanan" (None = NAMA_PENGGUNA_LAYANAN)
        tanggal_pengujian: isi "Tanggal Pengujian" — datetime.date (diformat
            mis. "04 September 2026") atau str apa adanya (None = TANGGAL_PENGUJIAN)

    Returns:
        docx.Document: dokumen yang siap disimpan.
    """
    if profile is None:
        profile = PRODUCT_PROFILES["FT_VA"]
    sections_def = profile["sections"]
    renumber = profile.get("renumber", True)

    nama_pengguna = NAMA_PENGGUNA_LAYANAN if pengguna_layanan is None else str(pengguna_layanan).strip()
    if tanggal_pengujian is None:
        teks_tanggal = TANGGAL_PENGUJIAN
    elif hasattr(tanggal_pengujian, "strftime"):
        teks_tanggal = format_tanggal_7c(tanggal_pengujian)
    else:
        teks_tanggal = str(tanggal_pengujian).strip()

    doc = Document()

    # Halaman landscape dengan margin sesuai contoh
    _set_page(doc.sections[0])

    # Set default font seluruh dokumen (Calibri)
    style = doc.styles['Normal']
    font = style.font
    font.name = FONT_NAME
    font.size = Pt(9)
    # Pastikan berlaku untuk semua jenis skrip (latin, cs, dll.)
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn("w:ascii"), FONT_NAME)
    rfonts.set(qn("w:hAnsi"), FONT_NAME)
    rfonts.set(qn("w:cs"), FONT_NAME)

    # Hanya render section yang benar-benar punya data hasil tes.
    # Section yang seluruh barisnya kosong (None) tidak ditampilkan.
    sections_to_render = []
    for section_name, section_count in sections_def:
        section_data = lampiran_data.get(section_name, [])
        filled_rows = [r for r in section_data if r is not None]
        if filled_rows:
            sections_to_render.append((section_name, filled_rows))

    if not sections_to_render:
        # Tidak ada satupun layanan yang dites
        doc.add_paragraph("Tidak ada data hasil UAT yang ditemukan pada UAT Script.")
        return doc

    # Judul dokumen (format resmi Lampiran 7.C) - HANYA DITAMPILKAN SEKALI
    # di halaman 1 (sebelum section pertama), tidak diulang tiap section.
    title1 = doc.add_paragraph()
    title1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run1 = title1.add_run("Lampiran 7.C")
    run1.font.name = FONT_NAME
    run1.font.size = Pt(12)
    run1.font.bold = True

    title2 = doc.add_paragraph()
    title2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run2 = title2.add_run("Skenario dan Hasil Uji Fungsionalitas")
    run2.font.name = FONT_NAME
    run2.font.size = Pt(11)
    run2.font.bold = True

    doc.add_paragraph()

    # Buat setiap section yang ada datanya
    for section_idx, (section_name, filled_rows) in enumerate(sections_to_render):
        # Tambah page break sebelum section (kecuali section pertama)
        if section_idx > 0:
            doc.add_page_break()

        # Info penyedia & layanan - paragraf SINGLE (spacing 1.0), font
        # Calibri ukuran 10. Nama Pengguna Layanan & Tanggal Pengujian diisi
        # otomatis (nama PT dari judul UAT / tanggal pilihan); Nama Layanan
        # API mengikuti nama section.
        info_lines = [
            f"Nama Penyedia Layanan : {NAMA_PENYEDIA_LAYANAN}",
            f"Nama Pengguna Layanan : {nama_pengguna}",
            f"Nama Layanan API      : {section_name}",
            f"Tanggal Pengujian     : {teks_tanggal}",
        ]
        for line in info_lines:
            p = doc.add_paragraph()
            pf = p.paragraph_format
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.line_spacing = 1.0  # single
            run = p.add_run(line)
            run.font.name = FONT_NAME
            run.font.size = Pt(10)

        doc.add_paragraph()

        # Buat tabel
        # Kolom: No, Service, Scenario, Expected Result, Request, Response, Result, Notes
        table = doc.add_table(rows=1, cols=8)
        table.style = 'Table Grid'
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        # Matikan auto-fit (Word: "Fixed column width")
        table.autofit = False
        # Kunci lebar kolom (fixed layout) agar teks tidak pecah vertikal
        _set_table_fixed_layout(table, COLUMN_WIDTHS_TWIPS)

        # Header row - latar oranye, teks bold, rata tengah
        header_cells = table.rows[0].cells
        headers = ['No', 'Service', 'Scenario', 'Expected Result',
                   'Request', 'Response', 'Result', 'Notes']
        for i, header_text in enumerate(headers):
            cell = header_cells[i]
            cell.text = header_text
            _set_cell_background(cell, HEADER_FILL_COLOR)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            for paragraph in cell.paragraphs:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in paragraph.runs:
                    run.font.bold = True
                    run.font.name = FONT_NAME

        # Data rows - hanya baris yang benar-benar dites (skip baris kosong)
        # Kolom No menampilkan nomor kasus dengan PREFIX = urutan section di
        # Lampiran 7C (1..6), sedangkan sub-nomor mengikuti nomor kasus asli.
        # Contoh: RTGS Transfer adalah section ke-4 yang tampil, maka barisnya
        # dinomori 4.1, 4.2, ... meskipun di file UAT bernomor 5.x.
        # Jika renumber=False (QRIS), kolom No memakai nomor kasus ASLI dari
        # script (mis. 1.1, 2.5, 3.19) apa adanya.
        section_prefix = section_idx + 1
        for row_data in filled_rows:
            row_cells = table.add_row().cells
            if renumber:
                no_value = f"{section_prefix}.{row_data['no']}"
            else:
                no_value = str(row_data.get('no_full', row_data['no']))
            values = [
                no_value,
                row_data['service'],
                row_data['scenario'],
                row_data['expected_result'],
                row_data['request'],
                row_data['response'],
                row_data['result'],
                row_data['notes'],
            ]
            # Baris Tidak dites / Belum dites (Result = N/A) diblok kuning
            is_na = str(row_data.get('result', '')).strip().upper() == "N/A"

            for ci, val in enumerate(values):
                cell = row_cells[ci]
                # Kolom Request (4) & Response (5): label dibuat bold, isi normal
                if ci in (4, 5):
                    _write_cell_rich(cell, val)
                else:
                    cell.text = val
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                if is_na:
                    _set_cell_background(cell, NA_FILL_COLOR)
                # Kolom tertentu rata tengah, sisanya rata kiri
                align = (WD_ALIGN_PARAGRAPH.CENTER
                         if ci in CENTER_ALIGNED_COLUMNS
                         else WD_ALIGN_PARAGRAPH.LEFT)
                for paragraph in cell.paragraphs:
                    paragraph.alignment = align

        # Set lebar kolom di tiap sel (memperkuat fixed layout dari tblGrid).
        # docx.Cm butuh EMU; twips -> cm: twips / 567
        for row in table.rows:
            for ci, width_twips in enumerate(COLUMN_WIDTHS_TWIPS):
                row.cells[ci].width = Cm(width_twips / 567.0)

    # Catatan/ketentuan resmi ASPI di akhir dokumen (setelah tabel terakhir).
    _add_footer_notes(doc)

    return doc


def create_lampiran_document(lampiran_data, output_path, profile=None,
                             pengguna_layanan=None, tanggal_pengujian=None):
    """
    Membuat dokumen Word Lampiran 7C dan menyimpannya ke output_path.
    (Wrapper tipis di atas build_lampiran_document untuk pemakaian CLI.)
    """
    doc = build_lampiran_document(lampiran_data, profile=profile,
                                  pengguna_layanan=pengguna_layanan,
                                  tanggal_pengujian=tanggal_pengujian)
    doc.save(str(output_path))
    print(f"  [OK] Dokumen berhasil disimpan: {output_path}")


# ============================================================
# UAT RESULT DOCUMENT GENERATOR
# ============================================================

def _add_toc_field(doc):
    """
    Sisipkan field Daftar Isi (TOC) Word yang otomatis ter-update.

    Word tidak mengisi TOC saat dibuat via python-docx; pengguna cukup membuka
    dokumen lalu klik "Update Table" (atau tekan F9). Kita set field TOC untuk
    heading level 1-2.
    """
    p = doc.add_paragraph()
    run = p.add_run()

    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")

    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = 'TOC \\o "1-2" \\h \\z \\u'

    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")

    placeholder = OxmlElement("w:t")
    placeholder.text = "Klik kanan di sini lalu pilih 'Update Field' untuk menampilkan Daftar Isi."

    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")

    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_sep)
    run._r.append(placeholder)
    run._r.append(fld_end)


def _style_heading(paragraph, size_pt, bold=True):
    """Terapkan font Calibri + ukuran pada run heading."""
    for run in paragraph.runs:
        run.font.name = FONT_NAME
        run.font.size = Pt(size_pt)
        run.font.bold = bold


def _compress_headers_inline(headers_raw):
    """
    Padatkan blok Header menjadi SATU baris array, contoh:
      [Content-Type=application/json, "Authorization=Bearer xxx", X-TIMESTAMP=...]
    Item diambil apa adanya (tanpa mengubah isi), hanya dipadatkan.
    """
    items = []
    for line in headers_raw.split("\n"):
        s = line.strip().rstrip(",")
        if not s or s in ("[", "]", "{", "}"):
            continue
        if _HEADER_TABLE_TITLE_RE.match(s):
            continue
        row = _header_table_row(s)
        if row:
            items.append(f"{row[0]}={row[1]}")
            continue
        items.append(s)
    return "[" + ", ".join(items) + "]"


def _build_uat_result_case_text(remarks_text, request_mode="default"):
    """
    Susun isi satu case untuk UAT Result dengan aturan compress:
      - URL     : biarkan apa adanya (per baris)
      - Header  : di-compress menjadi satu baris array [...]
      - Request Body & Response Body (JSON) : di-compress satu baris

    Mendukung dua sumber:
      - default (VA/FT): Remark berlabel URL:/Header:/Request:/Response:
      - qris          : Remark format raw HTTP (parser QRIS)

    Mengembalikan list baris (str) siap ditulis ke dokumen.
    """
    lines_out = []

    if request_mode == "qris":
        text = _fix_response_label((remarks_text or "").replace("\r\n", "\n").replace("\r", "\n"))
        # Bila format BERLABEL (Request headers:/Request body:) -> pakai jalur
        # parser VA (mendukung header JSON object), lalu susun dgn compress.
        if re.search(r"(?im)^\s*request\s+header", text) or re.search(r"(?im)^\s*request\s+body", text):
            return _build_uat_result_case_text(remarks_text, request_mode="default")
        # Format raw HTTP (Kirimo): pisahkan Request vs Response, parse blok.
        rmatch = list(re.finditer(r"(?im)^\s*response(?:\s*body)?\s*:\s*$", text))
        if not rmatch:
            rmatch = list(re.finditer(r"(?i)\bresponse(?:\s*body)?\s*:", text))
        if rmatch:
            mm = rmatch[-1]
            req_raw = text[:mm.start()].strip()
            resp_raw = text[mm.end():].strip()
        else:
            req_raw, resp_raw = text.strip(), ""
        url, headers_list, body = _parse_qris_request_block(req_raw)
        if url:
            lines_out.append("URL :")
            lines_out.extend(url.split("\n"))
        if headers_list:
            # Beautify: satu header per baris (value apa adanya).
            lines_out.append("Header :")
            lines_out.extend(_format_headers("\n".join(headers_list)).split("\n"))
        if body:
            # Beautify JSON Request (token/value tidak diubah).
            lines_out.append("Request:")
            lines_out.extend(_pretty_json(body).split("\n"))
        if resp_raw:
            lines_out.append("Response :")
            lines_out.append(_compress_response(resp_raw))
        return lines_out

    # Default (VA/FT): pakai parser blok berlabel.
    text = remarks_text.replace("\r\n", "\n").replace("\r", "\n")
    text = _normalize_inline_markers(text)
    blocks = _parse_remarks_blocks(text)

    url_raw = blocks.get("url", "").strip()
    headers_raw = blocks.get("headers", "").strip()
    body_raw = blocks.get("request_body", "").strip()
    response_raw = blocks.get("response", "").strip()

    if url_raw:
        lines_out.append("URL :")
        lines_out.extend(url_raw.split("\n"))
    if headers_raw:
        # Beautify: satu header per baris (value apa adanya), sama dengan 7C.
        lines_out.append("Header :")
        lines_out.extend(_format_headers(headers_raw).split("\n"))
    if body_raw:
        # Beautify JSON Request (token/value tidak diubah), sama dengan 7C.
        lines_out.append("Request:")
        lines_out.extend(_pretty_json(body_raw).split("\n"))
    if response_raw:
        lines_out.append("Response :")
        lines_out.append(_compress_response(response_raw))

    # Fallback: kalau tidak ada blok terdeteksi, tampilkan apa adanya.
    if not lines_out:
        lines_out = text.strip().split("\n")

    return lines_out


def _add_case_body(doc, remarks_text, request_mode="default", tidak_dites=False):
    """
    Tulis isi satu case ke dokumen UAT Result, font Calibri 10.

    - Jika tidak_dites: tampilkan teks Remark apa adanya (alasan tidak dites).
    - Selain itu: URL apa adanya, Header & Request Body di-beautify (satu
      baris per item), Response di-compress via _build_uat_result_case_text.
    """
    if tidak_dites:
        # Alasan "Tidak dites" dijadikan SATU baris/paragraf yang mengalir:
        # gabungkan line break jadi spasi, lalu rapikan spasi ganda.
        alasan = (remarks_text or "").replace("\r\n", " ").replace("\r", " ").replace("\n", " ")
        alasan = re.sub(r"\s+", " ", alasan).strip()
        out_lines = [alasan]
    else:
        out_lines = _build_uat_result_case_text(remarks_text, request_mode=request_mode)

    for line in out_lines:
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.line_spacing = 1.0
        run = p.add_run(line)
        run.font.name = FONT_NAME
        run.font.size = Pt(10)


def _clean_case_title(langkah_tes, product_key):
    """
    Bersihkan judul case untuk UAT Result.

    Untuk QRIS, kolom Langkah Tes kadang diawali prefix nomor pengiring seperti
    "18,1 " atau "3,1 " -> dibuang agar judul rapi (mis. "Access Token Invalid").
    Untuk FT/VA, Langkah Tes sudah bersih -> dipakai apa adanya.
    """
    judul = (langkah_tes or "").strip()
    if product_key == "QRIS":
        # Buang prefix pola "<angka>,<angka> " atau "<angka>.<angka> " di awal.
        judul = re.sub(r"^\d+[.,]\d+\s+", "", judul).strip()
    return judul


def _pasang_logo_header(doc, logo=None, lebar_cm=LOGO_BSS_LEBAR_CM):
    """
    Pasang logo BSS rata kanan pada header (berlaku di semua halaman).
    Bila file logo tidak ada, dokumen tetap dibuat tanpa logo.
    """
    logo = Path(logo) if logo else LOGO_BSS
    if not logo.exists():
        return False
    for section in doc.sections:
        header = section.header
        header.is_linked_to_previous = False
        p = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.add_run().add_picture(str(logo), width=Cm(lebar_cm))
    return True


def build_uat_result_document(uat_data, title=None, product_key="FT_VA"):
    """
    Bangun dokumen UAT Result (.docx) dari data mentah UAT Script.

    Format (mengikuti contoh):
      - Judul dokumen
      - Daftar Isi otomatis (TOC field Word)
      - Untuk SETIAP section (semua, tanpa skip):
          * Heading 1 = nama section
          * Untuk SETIAP case:
              - Heading 2 = "{nomor_kasus} {langkah_tes}"
              - Isi Remark APA ADANYA (URL/Header/Request/Response) atau, bila
                Tidak dites, teks alasannya (juga dari Remark).

    Args:
        uat_data: dict hasil read_uat_script() (kunci = nama section)
        title: judul dokumen (opsional)

    Returns:
        docx.Document
    """
    doc = Document()

    # Font default dokumen (Calibri)
    style = doc.styles['Normal']
    style.font.name = FONT_NAME
    style.font.size = Pt(10)
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn("w:ascii"), FONT_NAME)
    rfonts.set(qn("w:hAnsi"), FONT_NAME)
    rfonts.set(qn("w:cs"), FONT_NAME)

    # Logo BSS di header kanan atas setiap halaman (seperti contoh UAT Result)
    _pasang_logo_header(doc)

    # Judul dokumen
    doc_title = title or "UAT Result"
    tp = doc.add_paragraph()
    tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tr = tp.add_run(doc_title)
    tr.font.name = FONT_NAME
    tr.font.size = Pt(14)
    tr.font.bold = True

    # Daftar Isi
    toc_head = doc.add_paragraph()
    tch = toc_head.add_run("Daftar Isi")
    tch.font.name = FONT_NAME
    tch.font.size = Pt(12)
    tch.font.bold = True
    _add_toc_field(doc)

    doc.add_page_break()

    # Body: setiap section & case
    # Mode parsing Remark mengikuti produk (QRIS: raw HTTP; lainnya: berlabel).
    request_mode = PRODUCT_PROFILES.get(product_key, {}).get("request_mode", "default")

    for section_name, rows in uat_data.items():
        if not rows:
            continue
        # Heading 1 = section
        h1 = doc.add_heading(section_name, level=1)
        _style_heading(h1, 13)

        for row in rows:
            nomor = row.get('nomor_kasus_tes', '')
            judul = _clean_case_title(row.get('langkah_tes', ''), product_key)
            heading_text = f"{nomor} {judul}".strip()

            h2 = doc.add_heading(heading_text, level=2)
            _style_heading(h2, 11)

            remarks = row.get('remarks', '') or ""
            hasil = str(row.get('hasil_aktual', '')).strip().lower()
            tidak_dites = status_tidak_dites(hasil)

            if remarks.strip() and remarks.strip().lower() != "none":
                _add_case_body(doc, remarks, request_mode=request_mode, tidak_dites=tidak_dites)
            else:
                # Tidak ada Remark: beri catatan singkat
                p = doc.add_paragraph()
                run = p.add_run("(Tidak ada data)")
                run.font.name = FONT_NAME
                run.font.size = Pt(10)
                run.italic = True

    return doc


# ============================================================
# API REUSABLE (dipakai aplikasi web)
# ============================================================

def convert_uat_to_lampiran(source, product=None, pengguna_layanan=None,
                            tanggal_pengujian=None):
    """
    Konversi UAT Script (Excel) menjadi dokumen Lampiran 7C.

    Fungsi tingkat tinggi yang menyatukan 3 langkah: baca -> mapping -> bangun
    dokumen. Cocok dipanggil dari aplikasi web.

    Args:
        source: path file (str/Path) ATAU objek file-like/bytes berisi .xlsx
        product: (opsional) kunci produk pada PRODUCT_PROFILES ("FT_VA" atau
            "QRIS") untuk MEMAKSA profil tertentu. Jika None/"AUTO", produk
            dideteksi otomatis dari isi file.
        pengguna_layanan: "Nama Pengguna Layanan"; None = OTOMATIS dari nama PT
            di judul UAT Script
        tanggal_pengujian: "Tanggal Pengujian" (date/str); None = hari ini

    Returns:
        tuple: (doc, stats, warnings, product_key)
            doc         : docx.Document hasil konversi (belum disimpan)
            stats       : dict {section_name: jumlah_baris_terisi}
            warnings    : list[str] daftar peringatan anomali (bisa kosong)
            product_key : str kunci produk yang dipakai ("FT_VA" / "QRIS")
    """
    import io

    # openpyxl menerima path maupun file-like object. Jika berupa bytes,
    # bungkus dengan BytesIO.
    if isinstance(source, (bytes, bytearray)):
        source = io.BytesIO(source)

    uat_data = read_uat_script(source)

    # Tentukan profil: dipaksa (product) atau deteksi otomatis.
    if product and product != "AUTO" and product in PRODUCT_PROFILES:
        product_key = product
    else:
        product_key = detect_product(uat_data)
    profile = PRODUCT_PROFILES[product_key]

    lampiran_data, warnings = map_uat_to_lampiran(
        uat_data, collect_warnings=True, profile=profile
    )

    stats = {}
    # Rincian status hasil per section: jumlah PASS / NOT PASS / N/A.
    status_counts = {}
    for section_name, rows in lampiran_data.items():
        stats[section_name] = sum(1 for r in rows if r is not None)
        pass_n = not_pass_n = na_n = 0
        for r in rows:
            if r is None:
                continue
            val = str(r.get("result", "")).strip().upper()
            if val == "PASS":
                pass_n += 1
            elif val == "NOT PASS":
                not_pass_n += 1
            elif val == "N/A":
                na_n += 1
        status_counts[section_name] = {
            "PASS": pass_n,
            "NOT PASS": not_pass_n,
            "N/A": na_n,
        }

    if pengguna_layanan is None:
        try:
            pengguna_layanan = read_nama_pengguna(source)
        except Exception:  # noqa: BLE001 - judul tak terbaca -> kosong
            pengguna_layanan = ""
    if tanggal_pengujian is None:
        from datetime import date
        tanggal_pengujian = date.today()

    doc = build_lampiran_document(lampiran_data, profile=profile,
                                  pengguna_layanan=pengguna_layanan,
                                  tanggal_pengujian=tanggal_pengujian)
    return doc, stats, warnings, product_key, status_counts


def convert_uat_to_lampiran_bytes(source, product=None, pengguna_layanan=None,
                                  tanggal_pengujian=None):
    """
    Sama seperti convert_uat_to_lampiran(), tetapi mengembalikan dokumen dalam
    bentuk bytes (siap dikirim sebagai unduhan di aplikasi web).

    Returns:
        tuple: (docx_bytes, stats, warnings, product_key, output_name, status_counts)
            output_name   : nama file .docx yang disarankan sesuai produk
            status_counts : dict {section: {PASS, NOT PASS, N/A}} untuk chart
    """
    import io

    doc, stats, warnings, product_key, status_counts = convert_uat_to_lampiran(
        source, product=product, pengguna_layanan=pengguna_layanan,
        tanggal_pengujian=tanggal_pengujian)
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    output_name = PRODUCT_PROFILES[product_key].get("output_name", OUTPUT_FILENAME)
    return buffer.getvalue(), stats, warnings, product_key, output_name, status_counts


def convert_uat_to_result(source, product=None):
    """
    Konversi UAT Script (Excel) menjadi dokumen UAT Result (Word).

    Berbeda dari Lampiran 7C: UAT Result menampilkan SEMUA case & SEMUA section
    apa adanya (dokumen naratif per-case + Daftar Isi), tanpa skip section.

    Args:
        source: path file (str/Path) ATAU bytes/file-like berisi .xlsx
        product: "FT_VA"/"QRIS"/None (untuk penamaan output & judul; isi dokumen
            tetap SEMUA section dari file).

    Returns:
        tuple: (doc, product_key)
    """
    import io

    if isinstance(source, (bytes, bytearray)):
        source = io.BytesIO(source)

    uat_data = read_uat_script(source)

    if product and product != "AUTO" and product in PRODUCT_PROFILES:
        product_key = product
    else:
        product_key = detect_product(uat_data)

    title = "UAT Result"
    doc = build_uat_result_document(uat_data, title=title, product_key=product_key)
    return doc, product_key


def convert_uat_to_result_bytes(source, product=None):
    """
    Sama seperti convert_uat_to_result(), tetapi mengembalikan bytes .docx.

    Returns:
        tuple: (docx_bytes, product_key, output_name)
    """
    import io

    doc, product_key = convert_uat_to_result(source, product=product)
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    output_name = PRODUCT_PROFILES[product_key].get("result_output_name", "UAT Result.docx")
    return buffer.getvalue(), product_key, output_name


# ============================================================
# MAIN ENTRY POINT
# ============================================================

def main():
    """Fungsi utama untuk menjalankan automation Lampiran 7C."""
    print("=" * 60)
    print("  AUTOMATION LAMPIRAN 7C ASPI")
    print("  Konversi UAT Script (Excel) -> Lampiran 7C (Word)")
    print("=" * 60)
    print()

    # Cek file input
    uat_script_path = INPUT_DIR / UAT_SCRIPT_FILENAME
    if not uat_script_path.exists():
        print(f"  [ERROR] File UAT Script tidak ditemukan!")
        print(f"  Lokasi yang dicari: {uat_script_path.resolve()}")
        print()
        print("  Langkah yang harus dilakukan:")
        print(f"  1. Copy file UAT Script Anda ke folder: {INPUT_DIR.resolve()}")
        print(f"  2. Pastikan nama file: {UAT_SCRIPT_FILENAME}")
        print("  3. Jalankan ulang script ini")
        print()
        sys.exit(1)

    # Pastikan folder output ada
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    # Baca UAT Script
    print(f"  [1/3] Membaca file UAT Script: {uat_script_path}")
    try:
        uat_data = read_uat_script(uat_script_path)
    except Exception as e:
        print(f"  [ERROR] Gagal membaca file UAT Script: {e}")
        sys.exit(1)

    print(f"        Ditemukan {len(uat_data)} section:")
    for section_name, rows in uat_data.items():
        print(f"        - {section_name}: {len(rows)} baris data")
    print()

    # Deteksi produk otomatis (FT/VA atau QRIS)
    product_key = detect_product(uat_data)
    profile = PRODUCT_PROFILES[product_key]
    print(f"        Produk terdeteksi: {product_key}")
    print()

    # Mapping data
    print("  [2/3] Memproses mapping UAT Script -> Lampiran 7C...")
    lampiran_data = map_uat_to_lampiran(uat_data, profile=profile)

    # Hitung statistik
    total_filled = 0
    for section_name, rows in lampiran_data.items():
        filled = sum(1 for r in rows if r is not None)
        total_filled += filled
        section_count = next(c for n, c in profile["sections"] if n == section_name)
        print(f"        - {section_name}: {filled}/{section_count} baris terisi")
    print()

    # Generate dokumen Word
    output_path = OUTPUT_DIR / OUTPUT_FILENAME
    print(f"  [3/3] Membuat dokumen Lampiran 7C: {output_path}")
    from datetime import date
    nama_pengguna = read_nama_pengguna(uat_script_path)
    print(f"        Nama Pengguna Layanan : {nama_pengguna or '(tidak ditemukan di judul UAT)'}")
    print(f"        Tanggal Pengujian     : {format_tanggal_7c(date.today())}")
    try:
        create_lampiran_document(lampiran_data, output_path, profile=profile,
                                 pengguna_layanan=nama_pengguna,
                                 tanggal_pengujian=date.today())
    except Exception as e:
        print(f"  [ERROR] Gagal membuat dokumen Word: {e}")
        sys.exit(1)

    print()
    print("  " + "=" * 56)
    print(f"  SELESAI! Total {total_filled} baris data berhasil dipindahkan.")
    print(f"  File output: {output_path.resolve()}")
    print("  " + "=" * 56)


if __name__ == "__main__":
    main()
