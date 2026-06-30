# -*- coding: utf-8 -*-
"""
Streamlit App - Converter Faktur Pajak PDF -> Excel
Versi: Streamlit v5 / Converter v9 auto-detect + pilihan output pisah/gabung + login

Fitur:
1. Bisa dijalankan dengan double-click.
2. Otomatis mendeteksi file PDF di folder yang sama dengan script.
3. Menampilkan daftar PDF.
4. Bisa convert PDF terpilih atau semua PDF.
5. Mendukung PDF banyak halaman dan faktur dengan lebih dari 1 baris barang/jasa.
6. Nilai Uang Muka/Termin, Dikurangi Uang Muka, DPP, dan PPN hanya diisi pada item pertama per faktur agar tidak double.
7. Otomatis deteksi format e-Faktur lama atau Coretax, dengan pilihan manual override.
8. Menampilkan proses konversi.
9. Setelah selesai, ada pilihan kembali ke menu atau keluar.
10. Ada halaman login sederhana agar hanya user tertentu yang bisa mengakses aplikasi.

Library yang dibutuhkan, install sekali saja:
    pip install pymupdf openpyxl
"""

import os
import re
import sys
import traceback
import zipfile
import hashlib
import hmac
from datetime import datetime
from io import BytesIO

import streamlit as st

try:
    import pandas as pd
except Exception:
    pd = None

try:
    import fitz  # PyMuPDF
except Exception:
    fitz = None

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
except Exception:
    Workbook = None

try:
    import tkinter as tk
    from tkinter import messagebox
except Exception:
    tk = None
    messagebox = None

MONEY_RE = re.compile(r"^\d{1,3}(?:\.\d{3})*,\d{2}$")

HEADERS = [
    "Kode dan Nomor Seri Faktur Pajak",
    "Nama Pengusaha Kena Pajak",
    "NPWP Pengusaha Kena Pajak",
    "Nama Pembeli Barang Kena Pajak / Penerima Jasa Kena Pajak",
    "NPWP Pembeli Barang Kena Pajak / Penerima Jasa Kena Pajak",
    "No.",
    "Nama Barang Kena Pajak / Jasa Kena Pajak",
    "Harga Jual/Penggantian/Uang Muka/Termin",
    "Uang Muka / Termin",
    "Dikurangi Potongan Harga",
    "Dikurangi Uang Muka",
    "Dasar Pengenaan Pajak",
    "Total PPN",
    "Tanggal",
    "Referensi",
]

SOURCE_HEADER = "Nama File PDF"


MONTHS_ID = {
    "januari": 1,
    "februari": 2,
    "maret": 3,
    "april": 4,
    "mei": 5,
    "juni": 6,
    "juli": 7,
    "agustus": 8,
    "september": 9,
    "oktober": 10,
    "november": 11,
    "desember": 12,
}



# ============================================================
# AUTH / LOGIN SETTING
# ============================================================
# Rekomendasi produksi: simpan user di Streamlit Secrets, bukan di script.
# Contoh .streamlit/secrets.toml atau menu Secrets di Streamlit Cloud:
#
# [users]
# admin = "sha256$b1dcd9ff7c622d9ab4594e3f96699e9ef6befc03ee267909a0f6b10454a48c6e"
# user1 = "sha256$ISI_HASH_PASSWORD_USER1"
#
# Cara membuat hash password:
# python -c "import hashlib; print(hashlib.sha256('password_anda'.encode()).hexdigest())"
#
# Fallback di bawah hanya untuk testing lokal. Jika aplikasi sudah online,
# sebaiknya kosongkan SCRIPT_USERS lalu pakai Streamlit Secrets.
SCRIPT_USERS = {
    # username: "sha256$hash_password"
    # Password default contoh ini: GantiPassword123!
    # WAJIB diganti sebelum aplikasi dipublish.
    "admin": "sha256$b1dcd9ff7c622d9ab4594e3f96699e9ef6befc03ee267909a0f6b10454a48c6e",
}

MAX_LOGIN_ATTEMPTS = 5


def make_password_hash(password):
    return "sha256$" + hashlib.sha256(password.encode("utf-8")).hexdigest()


def verify_password(password, stored_hash):
    if not stored_hash or not isinstance(stored_hash, str):
        return False
    if stored_hash.startswith("sha256$"):
        expected = stored_hash.split("sha256$", 1)[1]
    else:
        # fallback lama bila user tidak sengaja memasukkan hash tanpa prefix
        expected = stored_hash
    actual = hashlib.sha256(password.encode("utf-8")).hexdigest()
    return hmac.compare_digest(actual, expected)


def get_auth_users():
    """Ambil daftar user dari Streamlit Secrets jika tersedia; jika tidak, pakai SCRIPT_USERS."""
    try:
        secret_users = dict(st.secrets.get("users", {}))
        if secret_users:
            return secret_users, "Streamlit Secrets"
    except Exception:
        pass
    return SCRIPT_USERS, "SCRIPT_USERS"


def logout():
    st.session_state["authenticated"] = False
    st.session_state.pop("username", None)
    st.session_state.pop("download_data", None)
    st.session_state.pop("records", None)
    st.session_state.pop("summary", None)


def require_login():
    """Tampilkan login form. Return True jika sudah login, False jika belum."""
    if st.session_state.get("authenticated"):
        with st.sidebar:
            st.success(f"Login sebagai: {st.session_state.get('username', '-')}")
            if st.button("Logout"):
                logout()
                st.rerun()
        return True

    users, source = get_auth_users()
    if "login_attempts" not in st.session_state:
        st.session_state["login_attempts"] = 0

    st.title("🔐 Login Converter Faktur Pajak")
    st.caption("Masukkan username dan password untuk mengakses converter.")

    if not users:
        st.error("Belum ada user yang diset. Tambahkan user di Streamlit Secrets atau SCRIPT_USERS.")
        st.stop()

    if st.session_state["login_attempts"] >= MAX_LOGIN_ATTEMPTS:
        st.error("Terlalu banyak percobaan login gagal. Refresh aplikasi untuk mencoba lagi.")
        st.stop()

    with st.form("login_form", clear_on_submit=False):
        username = st.text_input("Username")
        password = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Login", type="primary")

    with st.expander("Panduan admin", expanded=False):
        st.write(
            "Daftar akun bisa disimpan di Streamlit Secrets. Untuk testing lokal, script ini juga memiliki SCRIPT_USERS. "
            "Sumber user yang sedang dipakai: **%s**." % source
        )
        st.code(
            "[users]\nadmin = \"sha256$HASH_PASSWORD_ANDA\"\n\n"
            "# membuat hash:\n"
            "python -c \"import hashlib; print(hashlib.sha256('password_anda'.encode()).hexdigest())\"",
            language="toml",
        )

    if submitted:
        username = username.strip()
        stored_hash = users.get(username)
        if stored_hash and verify_password(password, stored_hash):
            st.session_state["authenticated"] = True
            st.session_state["username"] = username
            st.session_state["login_attempts"] = 0
            st.rerun()
        else:
            st.session_state["login_attempts"] += 1
            remaining = MAX_LOGIN_ATTEMPTS - st.session_state["login_attempts"]
            st.error(f"Username atau password salah. Sisa percobaan: {remaining}")

    return False


def script_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def clean_text(text):
    return (
        text.replace("\ufeff", "")
        .replace("￾", "-")
        .replace("\u00a0", " ")
        .replace("\xad", "")
    )


def parse_money(value):
    if value is None:
        return None
    value = str(value).strip()
    if not MONEY_RE.match(value):
        return None
    return float(value.replace(".", "").replace(",", "."))


def parse_indonesian_date(text_date):
    if not text_date:
        return None
    text_date = text_date.strip()
    m = re.match(r"^(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})$", text_date, re.I)
    if not m:
        return text_date
    day = int(m.group(1))
    month = MONTHS_ID.get(m.group(2).lower())
    year = int(m.group(3))
    if not month:
        return text_date
    return datetime(year, month, day)


def find_line(lines, contains):
    contains = contains.lower()
    for idx, line in enumerate(lines):
        if contains in line.lower():
            return idx
    return -1


def first_money_after(lines, idx, max_ahead=6):
    for j in range(idx + 1, min(len(lines), idx + 1 + max_ahead)):
        val = parse_money(lines[j])
        if val is not None:
            return val
    return None


def first_money_before(lines, idx, max_back=6):
    for j in range(idx - 1, max(-1, idx - 1 - max_back), -1):
        val = parse_money(lines[j])
        if val is not None:
            return val
    return None


def extract_references(lines):
    """Ambil referensi di bagian bawah faktur.

    Format lama biasanya berisi INV, sedangkan beberapa faktur lain bisa berisi
    referensi SI/PO tanpa kata INV. Prioritas utama adalah baris referensi di
    bagian bawah setelah penandatangan, agar No PO yang ada di deskripsi item
    tidak ikut masuk sebagai referensi faktur.
    """
    refs = []
    stop_words = (
        "PEMBERITAHUAN:",
        "dengan ketentuan peraturan",
        "PERINGATAN:",
        "sesuai dengan Pasal",
    )
    ref_pattern = re.compile(r"(?:^|[\s:/.-])(?:INV|PO|SO|SPK|SI)(?:[\s:/.-]|$)", re.I)

    # Prioritas: ambil baris pendek setelah tanggal dan penandatangan sampai footer.
    idx_date = -1
    for i, line in enumerate(lines):
        if re.search(r",\s*\d{1,2}\s+[A-Za-z]+\s+\d{4}$", line):
            idx_date = i
            break
    if idx_date >= 0:
        for line in lines[idx_date + 2: idx_date + 8]:
            clean = line.strip()
            if not clean or any(clean.upper().startswith(sw) for sw in stop_words):
                break
            if re.match(r"^\d+\s*dari$", clean, re.I) or re.match(r"^\d+$", clean):
                continue
            if ("/" in clean and ref_pattern.search(clean)) or re.search(r"Referensi\s*:", clean, re.I):
                clean = clean_ref_text(clean)
                if clean and clean not in refs:
                    refs.append(clean)

    # Fallback kalau posisi bawah tidak terbaca: cari INV di seluruh halaman.
    if not refs:
        for line in lines:
            clean = line.strip()
            if any(clean.upper().startswith(sw) for sw in stop_words):
                continue
            if ("/" in clean and re.search(r"(?:^|[\s:/.-])(?:INV|SI|PO|SO|SPK)(?:[\s:/.-]|$)", clean, re.I)) or re.search(r"Referensi\s*:", clean, re.I):
                clean = clean_ref_text(clean)
                if clean and clean not in refs:
                    refs.append(clean)

    return "\n".join(refs)

def amount_for_label(lines, label, direction="after"):
    idx = find_line(lines, label)
    if idx < 0:
        return None
    if direction == "before":
        return first_money_before(lines, idx)
    return first_money_after(lines, idx)


def normalize_spaces(s):
    return re.sub(r"\s+", " ", str(s or "")).strip()


def is_table_header_continuation(line):
    l = normalize_spaces(line).lower()
    return l in {
        "harga jual / penggantian /",
        "(rp)",
        "kode",
        "barang/",
        "jasa",
        "no.",
    }


def is_stop_line(line):
    l = normalize_spaces(line).lower()
    stop_labels = (
        "harga jual / penggantian / uang muka / termin",
        "harga jual / penggantian",
        "uang muka / termin",
        "dikurangi potongan harga",
        "dikurangi uang muka",
        "total ppn",
        "jumlah ppn",
        "total ppnbm",
        "jumlah ppnbm",
        "dasar pengenaan pajak",
        "sesuai dengan ketentuan",
        "pemberitahuan:",
        "peringatan:",
    )
    if is_table_header_continuation(line):
        return False
    if re.match(r"^\d+\s+dari(?:\s+\d+)?$", l, re.I) or re.match(r"^\d+\s+dari$", l, re.I):
        return True
    # Header tabel format baru terpecah menjadi:
    # Harga Jual / Penggantian /
    # Uang Muka / Termin
    # (Rp)
    # Baris "Uang Muka / Termin" dalam konteks ini bukan total.
    if l == "uang muka / termin":
        # Tidak bisa cek tetangga di fungsi ini, pengecekan konteks dilakukan di
        # is_total_label_candidate. Untuk stop line umum, label ini tetap total
        # pada format lama. Header baru dilompati di find_item_block_stop karena
        # belum ada item yang terlihat.
        return True
    return any(l.startswith(lbl) for lbl in stop_labels)


def find_next_item_pair_old(lines, start, end):
    """Pola lama: amount lalu nomor item pada baris berikutnya."""
    for i in range(start, max(start, end - 1)):
        if parse_money(lines[i]) is not None and re.match(r"^\d+$", lines[i + 1]):
            return i
    return -1


def extract_items_old(lines, idx_header, idx_stop):
    items = []
    pos = idx_header + 1
    while pos < idx_stop:
        idx_amount = find_next_item_pair_old(lines, pos, idx_stop)
        if idx_amount < 0:
            break

        amount = parse_money(lines[idx_amount])
        item_no = int(lines[idx_amount + 1])
        desc_start = idx_amount + 2
        next_amount = find_next_item_pair_old(lines, desc_start, idx_stop)
        desc_end = next_amount if next_amount >= 0 else idx_stop

        desc_lines = []
        for line in lines[desc_start:desc_end]:
            if is_stop_line(line):
                break
            desc_lines.append(line)

        description = "\n".join(desc_lines).strip()
        items.append({
            "No.": item_no,
            "Nama Barang Kena Pajak / Jasa Kena Pajak": description,
            "Harga Jual/Penggantian/Uang Muka/Termin": amount,
        })
        pos = desc_end
    return items


def is_new_item_start(lines, i, end):
    """Pola baru e-Faktur 2026: nomor item, kode barang/jasa, deskripsi, lalu amount."""
    if i + 2 >= end:
        return False
    if not re.match(r"^\d+$", lines[i]):
        return False
    # Baris setelah nomor biasanya kode barang/jasa, misalnya 000000.
    if not re.match(r"^[A-Za-z0-9._/-]+$", lines[i + 1]):
        return False
    # Baris ketiga harus mulai deskripsi, bukan angka murni.
    if parse_money(lines[i + 2]) is not None:
        return False
    return True


def extract_items_new(lines, idx_header, idx_stop):
    items = []
    pos = idx_header + 1
    while pos < idx_stop:
        # Lewati pecahan header tabel seperti Kode / Barang / Jasa / (Rp).
        while pos < idx_stop and is_table_header_continuation(lines[pos]):
            pos += 1
        if pos >= idx_stop:
            break

        if not is_new_item_start(lines, pos, idx_stop):
            pos += 1
            continue

        item_no = int(lines[pos])
        # kode_barang = lines[pos + 1]  # belum dibuatkan kolom di template output
        desc_start = pos + 2

        # Nilai item pada format baru muncul di akhir blok item sebagai angka murni.
        amount_idx = -1
        j = desc_start
        while j < idx_stop:
            if is_stop_line(lines[j]):
                break
            val = parse_money(lines[j])
            if val is not None:
                # Ini amount item, bukan baris Rp satuan karena baris Rp diawali teks "Rp".
                amount_idx = j
                break
            j += 1

        if amount_idx < 0:
            break

        amount = parse_money(lines[amount_idx])
        description = "\n".join(lines[desc_start:amount_idx]).strip()
        items.append({
            "No.": item_no,
            "Nama Barang Kena Pajak / Jasa Kena Pajak": description,
            "Harga Jual/Penggantian/Uang Muka/Termin": amount,
        })
        pos = amount_idx + 1
    return items


def find_item_block_stop(lines, idx_header):
    """Cari batas bawah tabel item.

    Batas dipilih setelah minimal satu item terdeteksi, agar header tabel format
    baru yang berisi "Uang Muka / Termin" tidak salah dianggap sebagai total.
    """
    start = idx_header + 1
    seen_item = False
    for i in range(start, len(lines)):
        if find_next_item_pair_old(lines, i, min(len(lines), i + 3)) == i or is_new_item_start(lines, i, len(lines)):
            seen_item = True
        if seen_item and is_stop_line(lines[i]):
            return i
    return len(lines)


def extract_items(lines, parser_format="auto"):
    idx_header = find_line(lines, "Nama Barang Kena Pajak")
    if idx_header < 0:
        return [{"No.": None, "Nama Barang Kena Pajak / Jasa Kena Pajak": "", "Harga Jual/Penggantian/Uang Muka/Termin": None}]

    idx_stop = find_item_block_stop(lines, idx_header)

    parser_format = normalize_mode(parser_format)
    if parser_format == "coretax":
        items = extract_items_new(lines, idx_header, idx_stop)
    elif parser_format == "efaktur_lama":
        items = extract_items_old(lines, idx_header, idx_stop)
    else:
        # Coba format baru dan lama; pilih hasil dengan deskripsi terbanyak/non-kosong.
        items_new = extract_items_new(lines, idx_header, idx_stop)
        items_old = extract_items_old(lines, idx_header, idx_stop)

        def score(items):
            return sum(1 for it in items if str(it.get("Nama Barang Kena Pajak / Jasa Kena Pajak", "")).strip())

        items = items_new if score(items_new) >= score(items_old) and items_new else items_old

    if not items:
        return [{"No.": None, "Nama Barang Kena Pajak / Jasa Kena Pajak": "", "Harga Jual/Penggantian/Uang Muka/Termin": None}]
    return items


def clean_ref_text(clean):
    clean = clean.strip()
    clean = re.sub(r"^\(?\s*Referensi\s*:\s*", "", clean, flags=re.I)
    clean = re.sub(r"^\(?\s*(No|NO)\s*:\s*", "", clean).strip()
    clean = clean.rstrip(")").strip()
    return clean


def amount_same_line(line):
    matches = re.findall(r"\d{1,3}(?:\.\d{3})*,\d{2}", line or "")
    if matches:
        return parse_money(matches[-1])
    return None


def is_total_label_candidate(lines, idx, label):
    """Hindari header tabel format baru yang terpecah menjadi beberapa baris."""
    l = normalize_spaces(lines[idx]).lower()
    label_l = normalize_spaces(label).lower()
    if label_l not in l:
        return False
    # Header tabel baru:
    # Harga Jual / Penggantian /
    # Uang Muka / Termin
    # (Rp)
    if l == "uang muka / termin":
        prev_l = normalize_spaces(lines[idx - 1]).lower() if idx > 0 else ""
        next_l = normalize_spaces(lines[idx + 1]).lower() if idx + 1 < len(lines) else ""
        if prev_l == "harga jual / penggantian /" and next_l == "(rp)":
            return False
    return True


def nearest_money_after_label(lines, idx, max_ahead=6):
    for j in range(idx + 1, min(len(lines), idx + 1 + max_ahead)):
        # Jangan lompat melewati label total lain. Contoh format baru:
        # "Dikurangi Uang Muka yang telah diterima" lalu langsung
        # "Dasar Pengenaan Pajak" tanpa nilai; hasilnya harus kosong, bukan DPP.
        if is_stop_line(lines[j]):
            return None
        val = parse_money(lines[j])
        if val is not None:
            return val
    return None


def nearest_money_before_label(lines, idx, max_back=6):
    for j in range(idx - 1, max(-1, idx - 1 - max_back), -1):
        if is_stop_line(lines[j]):
            return None
        val = parse_money(lines[j])
        if val is not None:
            return val
    return None


def amount_for_labels(lines, labels, preferred="after"):
    if isinstance(labels, str):
        labels = [labels]
    for label in labels:
        for idx, line in enumerate(lines):
            if not is_total_label_candidate(lines, idx, label):
                continue
            same = amount_same_line(line)
            if same is not None:
                return same
            if preferred == "before":
                before = nearest_money_before_label(lines, idx)
                if before is not None:
                    return before
                after = nearest_money_after_label(lines, idx)
                if after is not None:
                    return after
            else:
                after = nearest_money_after_label(lines, idx)
                if after is not None:
                    return after
                before = nearest_money_before_label(lines, idx)
                if before is not None:
                    return before
    return None

def amount_dikurangi_uang_muka(lines):
    for idx, line in enumerate(lines):
        if not is_total_label_candidate(lines, idx, "Dikurangi Uang Muka"):
            continue
        same = amount_same_line(line)
        if same is not None:
            return same
        after = nearest_money_after_label(lines, idx)
        if after is not None:
            return after
        # Pada format e-Faktur baru, label berbunyi "Dikurangi Uang Muka yang telah diterima"
        # dan kolom nilainya dapat kosong. Jangan ambil angka potongan harga di baris sebelumnya.
        if re.search(r"yang\s+telah\s+diterima", line, re.I):
            return None
        return nearest_money_before_label(lines, idx)
    return None


def extract_party_new_layout(lines):
    """Ambil PKP dan pembeli berdasarkan blok section pada format e-Faktur baru."""
    pkp = {"name": "", "npwp": ""}
    buyer = {"name": "", "npwp": ""}
    idx_pkp = find_line(lines, "Pengusaha Kena Pajak:")
    idx_buyer = find_line(lines, "Pembeli Barang Kena Pajak")
    if idx_pkp < 0 or idx_buyer < 0 or idx_pkp > idx_buyer:
        return None

    def section_extract(start, end):
        name = ""
        npwp = ""
        for line in lines[start:end]:
            m = re.match(r"^Nama\s*:\s*(.*)$", line, re.I)
            if m and not name:
                name = m.group(1).strip()
            m = re.match(r"^NPWP\s*:\s*(.*)$", line, re.I)
            if m and not npwp:
                npwp = m.group(1).strip()
        return {"name": name, "npwp": npwp}

    pkp = section_extract(idx_pkp + 1, idx_buyer)
    buyer = section_extract(idx_buyer + 1, len(lines))
    return pkp, buyer

def extract_date(lines):
    for line in lines:
        # Contoh: JAKARTA PUSAT, 03 April 2023 atau KAB. TANGERANG, 17 Desember 2024
        m = re.search(r",\s*(\d{1,2}\s+[A-Za-z]+\s+\d{4})$", line, re.I)
        if m:
            return m.group(1).strip()
    return ""


FORMAT_LABELS = {
    "auto": "Deteksi otomatis",
    "efaktur_lama": "e-Faktur Lama",
    "coretax": "Coretax",
}


def detect_format_from_text(text):
    """Deteksi jenis format faktur dari teks PDF."""
    t = clean_text(text or "")
    low = t.lower()

    # Coretax: nomor faktur panjang tanpa titik-strip, ada kode barang/jasa,
    # dan label PPN baru memakai kata "Jumlah".
    if "kode\nbarang/" in low or "kode barang" in low or "jumlah ppn" in low:
        return "coretax"
    if re.search(r"Kode dan Nomor Seri Faktur Pajak\s*:\s*\d{14,}", t, re.I):
        return "coretax"
    if re.search(r"#\d{18,22}", t) and "Ditandatangani secara elektronik" in t:
        return "coretax"

    # e-Faktur lama: nomor faktur memakai pola 010.005-24.45001069,
    # label total lama memakai Total PPN.
    if re.search(r"\d{3}\.\d{3}-\d{2}\.\d+", t):
        return "efaktur_lama"
    if "total ppn" in low or "total ppnbm" in low:
        return "efaktur_lama"

    return "unknown"


def normalize_mode(mode):
    mode = (mode or "auto").strip().lower()
    aliases = {
        "lama": "efaktur_lama",
        "efaktur": "efaktur_lama",
        "e-faktur": "efaktur_lama",
        "efaktur_lama": "efaktur_lama",
        "old": "efaktur_lama",
        "baru": "coretax",
        "format_baru": "coretax",
        "coretax": "coretax",
        "ct": "coretax",
        "auto": "auto",
        "otomatis": "auto",
    }
    return aliases.get(mode, "auto")


def format_display(mode):
    return FORMAT_LABELS.get(mode, mode or "unknown")


def is_total_only_continuation(rows):
    if len(rows) != 1:
        return False
    row = rows[0]
    has_no_identity = not row.get("Kode dan Nomor Seri Faktur Pajak") and not row.get("Nama Pengusaha Kena Pajak") and not row.get("Nama Pembeli Barang Kena Pajak / Penerima Jasa Kena Pajak")
    has_no_item = not row.get("No.") and not row.get("Nama Barang Kena Pajak / Jasa Kena Pajak") and row.get("Harga Jual/Penggantian/Uang Muka/Termin") is None
    has_total = any(row.get(k) is not None and row.get(k) != "" for k in ["Uang Muka / Termin", "Dikurangi Potongan Harga", "Dikurangi Uang Muka", "Dasar Pengenaan Pajak", "Total PPN", "Tanggal", "Referensi"])
    return has_no_identity and has_no_item and has_total


def merge_faktur_level_values(target_rows, continuation_row):
    """Gabungkan nilai total dari halaman lanjutan ke baris item pertama faktur."""
    if not target_rows:
        return
    first = target_rows[0]
    for key in ["Uang Muka / Termin", "Dikurangi Potongan Harga", "Dikurangi Uang Muka", "Dasar Pengenaan Pajak", "Total PPN", "Tanggal", "Referensi"]:
        val = continuation_row.get(key)
        if val is not None and val != "":
            first[key] = val

def parse_page(text, page_number, parser_format="auto"):
    text = clean_text(text)
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    parser_format = normalize_mode(parser_format)
    detected_format = detect_format_from_text(text)
    active_format = detected_format if parser_format == "auto" and detected_format != "unknown" else parser_format
    if active_format == "auto":
        active_format = "auto"

    names = []
    npwps = []
    for line in lines:
        m = re.match(r"^Nama\s*:\s*(.*)$", line, re.I)
        if m:
            names.append(m.group(1).strip())
        m = re.match(r"^NPWP\s*:\s*(.*)$", line, re.I)
        if m:
            npwps.append(m.group(1).strip())

    kode = ""
    m = re.search(r"Kode dan Nomor Seri Faktur Pajak\s*:\s*([^\n]+)", text, re.I)
    if m:
        kode = m.group(1).strip()

    # Support dua layout:
    # 1) Layout lama: pembeli lebih dulu, lalu PKP.
    # 2) Layout e-Faktur baru: ada section "Pengusaha Kena Pajak:" lalu "Pembeli...".
    parties_new = extract_party_new_layout(lines)
    if active_format == "coretax" and parties_new:
        pkp_info, buyer_info = parties_new
    elif active_format == "efaktur_lama":
        pkp_info = {"name": names[1] if len(names) > 1 else "", "npwp": npwps[1] if len(npwps) > 1 else ""}
        buyer_info = {"name": names[0] if len(names) > 0 else "", "npwp": npwps[0] if len(npwps) > 0 else ""}
    elif parties_new:
        pkp_info, buyer_info = parties_new
    else:
        pkp_info = {"name": names[1] if len(names) > 1 else "", "npwp": npwps[1] if len(npwps) > 1 else ""}
        buyer_info = {"name": names[0] if len(names) > 0 else "", "npwp": npwps[0] if len(npwps) > 0 else ""}

    # Pada hasil ekstraksi PyMuPDF, nilai bisa muncul sebelum label, setelah label,
    # atau di baris yang sama. Fungsi amount_for_labels dibuat fleksibel untuk semua.
    uang_muka_termin = amount_for_labels(lines, [
        "Harga Jual / Penggantian / Uang Muka / Termin",
        "Uang Muka / Termin",
        "Harga Jual / Penggantian",
    ], "after")
    potongan_harga = amount_for_labels(lines, "Dikurangi Potongan Harga", "after")
    dikurangi_uang_muka = amount_dikurangi_uang_muka(lines)
    dpp = amount_for_labels(lines, "Dasar Pengenaan Pajak", "after")
    ppn = amount_for_labels(lines, ["Total PPN", "Jumlah PPN"], "after")

    tanggal = extract_date(lines)
    refs = extract_references(lines)
    items = extract_items(lines, active_format)

    base = {
        "Kode dan Nomor Seri Faktur Pajak": kode,
        "Nama Pengusaha Kena Pajak": pkp_info.get("name", ""),
        "NPWP Pengusaha Kena Pajak": pkp_info.get("npwp", ""),
        "Nama Pembeli Barang Kena Pajak / Penerima Jasa Kena Pajak": buyer_info.get("name", ""),
        "NPWP Pembeli Barang Kena Pajak / Penerima Jasa Kena Pajak": buyer_info.get("npwp", ""),
        "Uang Muka / Termin": uang_muka_termin,
        "Dikurangi Potongan Harga": potongan_harga,
        "Dikurangi Uang Muka": dikurangi_uang_muka,
        "Dasar Pengenaan Pajak": dpp,
        "Total PPN": ppn,
        "Tanggal": parse_indonesian_date(tanggal),
        "Referensi": refs,
    }

    # Untuk faktur dengan lebih dari satu item, beberapa nilai level faktur
    # tidak boleh diulang di setiap baris item agar tidak terhitung double
    # saat dijumlahkan di Excel. Nilai ini hanya diisi pada item pertama
    # di setiap halaman/faktur.
    faktur_level_only_first_item = [
        "Uang Muka / Termin",
        "Dikurangi Uang Muka",
        "Dasar Pengenaan Pajak",
        "Total PPN",
    ]

    rows = []
    for idx_item, item in enumerate(items):
        row = dict(base)
        row.update(item)
        if idx_item > 0:
            for key in faktur_level_only_first_item:
                row[key] = None
        rows.append(row)

    return rows



def parse_pdf_bytes(pdf_bytes, file_name="uploaded.pdf", log_callback=None, mode="auto"):
    if fitz is None:
        raise RuntimeError("Library PyMuPDF belum terinstall. Jalankan: pip install pymupdf")

    mode = normalize_mode(mode)
    records = []
    pending_rows = []
    pending_format = "unknown"

    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    total_pages = len(doc)

    for idx, page in enumerate(doc, start=1):
        text = page.get_text()
        detected = detect_format_from_text(text)
        active_mode = mode
        if mode == "auto":
            if detected != "unknown":
                active_mode = detected
                pending_format = detected
            elif pending_format != "unknown":
                active_mode = pending_format
            else:
                active_mode = "auto"

        if log_callback:
            log_callback(
                f"Membaca halaman {idx} dari {total_pages}: {file_name} | "
                f"format: {format_display(active_mode if active_mode != 'auto' else detected)}"
            )

        page_records = parse_page(text, idx, active_mode)

        if is_total_only_continuation(page_records) and pending_rows:
            merge_faktur_level_values(pending_rows, page_records[0])
            continue

        if pending_rows:
            records.extend(pending_rows)
            pending_rows = []

        pending_rows = page_records
        if active_mode != "auto":
            pending_format = active_mode

    if pending_rows:
        records.extend(pending_rows)

    doc.close()
    return records, total_pages


def build_workbook(records, include_source_pdf=False):
    if Workbook is None:
        raise RuntimeError("Library openpyxl belum terinstall. Jalankan: pip install openpyxl")

    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    headers = HEADERS + ([SOURCE_HEADER] if include_source_pdf else [])

    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=col_idx, value=header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row_idx, record in enumerate(records, start=4):
        for col_idx, header in enumerate(headers, start=1):
            value = record.get(header)
            ws.cell(row=row_idx, column=col_idx, value=value)

    thin = Side(style="thin", color="D9E2F3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    max_row = max(3 + len(records), 4)
    max_col = len(headers)

    for row in ws.iter_rows(min_row=3, max_row=max_row, min_col=1, max_col=max_col):
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    money_cols = [8, 9, 10, 11, 12, 13]
    for col_idx in money_cols:
        for row_idx in range(4, max_row + 1):
            ws.cell(row=row_idx, column=col_idx).number_format = '#,##0.00'

    for row_idx in range(4, max_row + 1):
        ws.cell(row=row_idx, column=14).number_format = "dd/mm/yyyy"

    widths = {
        1: 24,
        2: 28,
        3: 28,
        4: 36,
        5: 28,
        6: 8,
        7: 52,
        8: 20,
        9: 18,
        10: 18,
        11: 18,
        12: 20,
        13: 18,
        14: 16,
        15: 28,
        16: 26,
    }
    for col_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.row_dimensions[3].height = 42
    for row_idx in range(4, max_row + 1):
        ws.row_dimensions[row_idx].height = 72

    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:{get_column_letter(max_col)}{max_row}"

    ws["A1"] = "Hasil Convert Faktur Pajak"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = f"Total baris item: {len(records)}"
    ws["A2"].font = Font(italic=True, color="666666")
    return wb


def write_excel_to_bytes(records, include_source_pdf=False):
    wb = build_workbook(records, include_source_pdf=include_source_pdf)
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


def safe_xlsx_name(name):
    base = os.path.splitext(os.path.basename(name))[0]
    base = re.sub(r"[^A-Za-z0-9_. -]+", "_", base).strip() or "hasil_convert"
    return f"{base}_converted.xlsx"


def make_zip_outputs(file_outputs):
    zip_buffer = BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        used_names = set()
        for file_name, data in file_outputs:
            arcname = file_name
            if arcname in used_names:
                base, ext = os.path.splitext(arcname)
                counter = 2
                while f"{base}_{counter}{ext}" in used_names:
                    counter += 1
                arcname = f"{base}_{counter}{ext}"
            used_names.add(arcname)
            zf.writestr(arcname, data)
    zip_buffer.seek(0)
    return zip_buffer


def money_sum(records, column_name):
    total = 0
    for record in records:
        value = record.get(column_name)
        if isinstance(value, (int, float)):
            total += value
    return total


def main():
    st.set_page_config(
        page_title="Converter Faktur Pajak Auto Detect",
        page_icon="📄",
        layout="wide",
    )

    if not require_login():
        return

    st.title("📄 Converter Faktur Pajak PDF ke Excel v9")
    st.caption("Support e-Faktur Lama dan Coretax. Bisa pilih output dipisah per PDF atau digabung menjadi 1 Excel. Akses dilindungi login.")

    with st.expander("Catatan format", expanded=False):
        st.write(
            "Aplikasi ini menggabungkan dua parser: format lama e-Faktur dan format baru Coretax. "
            "Untuk faktur multi-item, Uang Muka / Termin, Dikurangi Uang Muka, DPP, dan PPN "
            "hanya diisi pada item No. 1 agar tidak double saat dijumlahkan."
        )

    mode_label = st.radio(
        "Pilih mode convert",
        options=["Deteksi otomatis", "Paksa e-Faktur Lama", "Paksa Coretax"],
        horizontal=True,
        index=0,
    )
    mode_map = {
        "Deteksi otomatis": "auto",
        "Paksa e-Faktur Lama": "efaktur_lama",
        "Paksa Coretax": "coretax",
    }
    mode = mode_map[mode_label]

    output_label = st.radio(
        "Pilih output Excel",
        options=["Gabungkan semua PDF menjadi 1 Excel", "Pisahkan menjadi 1 Excel per PDF"],
        horizontal=True,
        index=0,
    )
    output_mode = "combined" if output_label.startswith("Gabungkan") else "separate"

    uploaded_files = st.file_uploader(
        "Upload satu atau beberapa file PDF Faktur Pajak",
        type=["pdf"],
        accept_multiple_files=True,
    )

    if not uploaded_files:
        st.info("Silakan upload file PDF terlebih dahulu.")
        return

    st.write(f"Jumlah file terupload: **{len(uploaded_files)}**")

    if st.button("Convert ke Excel", type="primary"):
        logs = []
        progress = st.progress(0)
        status = st.empty()
        log_box = st.empty()
        all_records = []
        per_file_outputs = []
        total_pages = 0
        failed = []

        def add_log(message):
            logs.append(message)
            log_box.code("\n".join(logs[-40:]), language="text")

        for file_idx, uploaded_file in enumerate(uploaded_files, start=1):
            try:
                status.write(f"Memproses {uploaded_file.name} ({file_idx}/{len(uploaded_files)})")
                pdf_bytes = uploaded_file.read()
                records, pages = parse_pdf_bytes(pdf_bytes, uploaded_file.name, log_callback=add_log, mode=mode)
                for record in records:
                    record[SOURCE_HEADER] = uploaded_file.name
                all_records.extend(records)
                total_pages += pages
                add_log(f"Selesai {uploaded_file.name}: {pages} halaman, {len(records)} baris item")

                if output_mode == "separate":
                    # Untuk output pisah, kolom Nama File PDF tidak perlu dimunculkan karena sudah 1 file per PDF.
                    separate_records = [{k: v for k, v in r.items() if k != SOURCE_HEADER} for r in records]
                    excel_file = write_excel_to_bytes(separate_records, include_source_pdf=False)
                    per_file_outputs.append((safe_xlsx_name(uploaded_file.name), excel_file.getvalue()))
            except Exception as exc:
                failed.append((uploaded_file.name, str(exc)))
                add_log(f"ERROR {uploaded_file.name}: {exc}")
            progress.progress(file_idx / len(uploaded_files))

        if not all_records:
            st.error("Tidak ada data yang berhasil dikonversi.")
            if failed:
                st.write("File gagal:", failed)
            return

        if output_mode == "combined":
            excel_file = write_excel_to_bytes(all_records, include_source_pdf=True)
            st.session_state["download_type"] = "xlsx"
            st.session_state["download_data"] = excel_file.getvalue()
            st.session_state["download_name"] = "hasil_convert_faktur_pajak_gabungan.xlsx"
        else:
            if len(per_file_outputs) == 1:
                st.session_state["download_type"] = "xlsx"
                st.session_state["download_data"] = per_file_outputs[0][1]
                st.session_state["download_name"] = per_file_outputs[0][0]
            else:
                zip_file = make_zip_outputs(per_file_outputs)
                st.session_state["download_type"] = "zip"
                st.session_state["download_data"] = zip_file.getvalue()
                st.session_state["download_name"] = "hasil_convert_faktur_pajak_per_pdf.zip"

        st.session_state["records"] = all_records
        st.session_state["summary"] = {
            "files": len(uploaded_files),
            "pages": total_pages,
            "rows": len(all_records),
            "failed": failed,
            "dpp": money_sum(all_records, "Dasar Pengenaan Pajak"),
            "ppn": money_sum(all_records, "Total PPN"),
            "mode": mode_label,
            "output": output_label,
        }
        status.success("Convert selesai.")

    if "download_data" in st.session_state:
        summary = st.session_state["summary"]
        st.success(f"Mode: {summary['mode']} | Output: {summary.get('output', 'Gabungan')}")
        col1, col2, col3, col4 = st.columns(4)
        col1.metric("File diproses", summary["files"])
        col2.metric("Total halaman", summary["pages"])
        col3.metric("Baris item", summary["rows"])
        col4.metric("File gagal", len(summary["failed"]))

        col5, col6 = st.columns(2)
        col5.metric("Total DPP", f"{summary['dpp']:,.2f}")
        col6.metric("Total PPN", f"{summary['ppn']:,.2f}")

        mime = "application/zip" if st.session_state.get("download_type") == "zip" else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        label = "Download ZIP Hasil Convert" if st.session_state.get("download_type") == "zip" else "Download Excel Hasil Convert"
        st.download_button(
            label=label,
            data=st.session_state["download_data"],
            file_name=st.session_state["download_name"],
            mime=mime,
        )

        if summary["failed"]:
            st.warning("Ada file yang gagal dikonversi.")
            st.write(summary["failed"])

        with st.expander("Preview data hasil convert", expanded=True):
            records = st.session_state["records"]
            if pd is not None:
                st.dataframe(pd.DataFrame(records, columns=HEADERS + ([SOURCE_HEADER] if records and SOURCE_HEADER in records[0] else [])), use_container_width=True)
            else:
                st.write(records[:10])


if __name__ == "__main__":
    main()
