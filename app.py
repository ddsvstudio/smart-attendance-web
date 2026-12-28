from functools import wraps
from io import BytesIO
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
import base64
import csv
import json
import math
import os
import random
import re
import time
import threading

from flask import (
    Flask,
    flash,
    make_response,
    redirect,
    render_template,
    request,
    send_file,
    send_from_directory,
    session,
    url_for,
)
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image, ImageDraw, ImageFont


# ==============================================================================
# 1. KONFIGURASI APLIKASI & KONSTANTA
# ==============================================================================
app = Flask(__name__)
app.secret_key = os.environ.get("ABSENSI_SECRET_KEY") or os.urandom(32)
app.permanent_session_lifetime = timedelta(days=30)
app.config["MAX_CONTENT_LENGTH"] = 5 * 1024 * 1024
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_FILE = os.path.join(BASE_DIR, "ABSEN_DEMO.xlsx")
CSV_FILE = os.path.join(BASE_DIR, "absensi.csv")
PIN_FILE = os.path.join(BASE_DIR, "pin_siswa.json")
LOKASI_FILE = os.path.join(BASE_DIR, "lokasi_sekolah.json")
SERAGAM_FILE = os.path.join(BASE_DIR, "seragam_pin.json")
JADWAL_FILE = os.path.join(BASE_DIR, "jadwal_kelas.json")
BUKTI_DIR = os.path.join(BASE_DIR, "static", "bukti_absen")

os.makedirs(BUKTI_DIR, exist_ok=True)

DEFAULT_KELAS = "XI RPL 1 (Demo)"
WIB = ZoneInfo("Asia/Jakarta")
RETENSI_FOTO_HARI = 7
PIN_TERLARANG = {"1234", "0000", "1111", "2222"}

# Untuk produksi, wajib ubah lewat environment variable
AKUN_SEKRE = {
    "sekre": os.environ.get("ABSENSI_PASSWORD_SEKRE", "demo1234"),
    "wakilsekre": os.environ.get("ABSENSI_PASSWORD_WAKIL_SEKRE", "demo1234"),
}

DATA_LOCK = threading.RLock()

TANTANGAN_POSE = [
    "Selfie sambil acungkan 2 jari (V)",
    "Selfie sambil acungkan 3 jari",
    "Selfie sambil acungkan jempol ke atas",
    "Selfie sambil acungkan 1 jari telunjuk",
    "Selfie sambil melambaikan telapak tangan",
    "Selfie sambil hormat / tangan di pelipis",
]

DEFAULT_LOKASI = {
    "radius_meter": 120,
    "gedung_a": {
        "nama": "Gedung A (Kampus Utama)",
        "alamat": "Jl. Pendidikan Contoh No. 10, Kota Contoh, 12345",
        "lat": -6.200000,
        "lon": 106.816666,
    },
    "gedung_b": {
        "nama": "Gedung B (Kampus Cabang)",
        "alamat": "Jl. Teknologi Contoh No. 25, Kota Contoh, 12346",
        "lat": -6.210000,
        "lon": 106.825000,
    },
}

DEFAULT_JADWAL = {
    "0": {
        "hari": "Senin",
        "lokasi": "Gedung A",
        "jam": "06.30 - 14.50",
        "seragam": "Seragam OSIS",
        "pelajaran": [
            {"jam": "06.30 - 07.10", "mapel": "Upacara", "guru": "-", "tipe": "kegiatan"},
            {"jam": "07.10 - 09.50", "mapel": "Bahasa Inggris", "guru": "Bu Kusuma", "tipe": "mapel"},
            {"jam": "09.50 - 10.10", "mapel": "Istirahat", "guru": "-", "tipe": "istirahat"},
            {"jam": "10.10 - 10.50", "mapel": "BK", "guru": "Bu Lestari", "tipe": "mapel"},
            {"jam": "10.50 - 12.10", "mapel": "Pemrograman Web", "guru": "Pak Santoso", "tipe": "mapel"},
            {"jam": "12.10 - 12.50", "mapel": "Ishoma", "guru": "-", "tipe": "istirahat"},
            {"jam": "12.50 - 14.50", "mapel": "Matematika", "guru": "Bu Rahayu", "tipe": "mapel"},
        ],
        "piket": ["Andi", "Citra", "Dimas", "Eka", "Gita", "Hendra", "Intan", "Joko"],
        "catatan": "Jangan lupa menghubungi wali kelas apabila berhalangan hadir.",
    },
    "1": {
        "hari": "Selasa",
        "lokasi": "Gedung A",
        "jam": "06.30 - 14.50",
        "seragam": "Seragam Jurusan",
        "pelajaran": [
            {"jam": "06.30 - 07.50", "mapel": "PKN", "guru": "Bu Hartini", "tipe": "mapel"},
            {"jam": "07.50 - 09.10", "mapel": "Jaringan Dasar", "guru": "Pak Pratama", "tipe": "mapel"},
            {"jam": "09.10 - 09.50", "mapel": "Pemrograman Web", "guru": "Pak Santoso", "tipe": "mapel"},
            {"jam": "09.50 - 10.10", "mapel": "Istirahat", "guru": "-", "tipe": "istirahat"},
            {"jam": "10.10 - 12.10", "mapel": "Pemrograman Web", "guru": "Pak Santoso", "tipe": "mapel"},
            {"jam": "12.10 - 12.50", "mapel": "Ishoma", "guru": "-", "tipe": "istirahat"},
            {"jam": "12.50 - 14.50", "mapel": "Bahasa Indonesia", "guru": "Bu Wulandari", "tipe": "mapel"},
        ],
        "piket": ["Kartika", "Lukman", "Maya", "Nadia", "Oki", "Putri", "Rina"],
        "catatan": "Jangan lupa menghubungi wali kelas apabila berhalangan hadir.",
    },
    "2": {
        "hari": "Rabu",
        "lokasi": "Gedung A",
        "jam": "06.30 - 14.50",
        "seragam": "Seragam Pramuka",
        "pelajaran": [
            {"jam": "06.30 - 09.10", "mapel": "Basis Data", "guru": "Pak Santoso", "tipe": "mapel"},
            {"jam": "09.10 - 09.50", "mapel": "Pendidikan Agama", "guru": "Pak Gunawan", "tipe": "mapel"},
            {"jam": "09.50 - 10.10", "mapel": "Istirahat", "guru": "-", "tipe": "istirahat"},
            {"jam": "10.10 - 10.50", "mapel": "Pendidikan Agama", "guru": "Pak Gunawan", "tipe": "mapel"},
            {"jam": "10.50 - 12.10", "mapel": "Sistem Operasi", "guru": "Pak Wibowo", "tipe": "mapel"},
            {"jam": "12.10 - 12.50", "mapel": "Ishoma", "guru": "-", "tipe": "istirahat"},
            {"jam": "12.50 - 14.50", "mapel": "Sistem Operasi", "guru": "Pak Wibowo", "tipe": "mapel"},
        ],
        "piket": ["Sandi", "Tania", "Vino", "Wulan", "Yoga", "Zahra", "Bayu", "Dina"],
        "catatan": "Jangan lupa menghubungi wali kelas apabila berhalangan hadir.",
    },
    "3": {
        "hari": "Kamis",
        "lokasi": "Gedung A",
        "jam": "06.30 - 14.50",
        "seragam": "Seragam Batik",
        "pelajaran": [
            {"jam": "06.30 - 07.50", "mapel": "Bahasa Asing", "guru": "Bu Kusuma", "tipe": "mapel"},
            {"jam": "07.50 - 09.50", "mapel": "Jaringan Dasar", "guru": "Pak Pratama", "tipe": "mapel"},
            {"jam": "09.50 - 10.10", "mapel": "Istirahat", "guru": "-", "tipe": "istirahat"},
            {"jam": "10.10 - 12.10", "mapel": "Jaringan Dasar", "guru": "Pak Pratama", "tipe": "mapel"},
            {"jam": "12.10 - 12.50", "mapel": "Ishoma", "guru": "-", "tipe": "istirahat"},
            {"jam": "12.50 - 14.50", "mapel": "Administrasi Server", "guru": "Pak Wibowo", "tipe": "mapel"},
        ],
        "piket": ["Feri", "Hani", "Ilham", "Kiki", "Mila", "Nova", "Rangga", "Sari"],
        "catatan": "Jangan lupa menghubungi wali kelas apabila berhalangan hadir.",
    },
    "4": {
        "hari": "Jumat",
        "lokasi": "Gedung A",
        "jam": "06.30 - 11.10",
        "seragam": "Seragam Hari Jumat",
        "pelajaran": [
            {"jam": "06.30 - 07.10", "mapel": "Pembinaan Wali Kelas", "guru": "-", "tipe": "kegiatan"},
            {"jam": "07.10 - 09.10", "mapel": "Praktik Kejuruan", "guru": "Pak Nugroho", "tipe": "mapel"},
            {"jam": "09.10 - 09.50", "mapel": "Istirahat", "guru": "-", "tipe": "istirahat"},
            {"jam": "09.50 - 11.10", "mapel": "Praktik Kejuruan", "guru": "Pak Nugroho", "tipe": "mapel"},
        ],
        "piket": ["Taufik", "Vina", "Wahyu", "Yuni", "Arif", "Bella", "Candra", "Desi"],
        "catatan": "Jangan lupa menghubungi wali kelas apabila berhalangan hadir.",
    },
}

CSV_HEADER = [
    "Nama",
    "Kelas",
    "Tanggal",
    "Status",
    "Jam Masuk",
    "Jam Pulang",
    "Lokasi",
    "Foto",
    "Pose",
    "DeviceID",
]


# ==============================================================================
# 2. HELPER AUTENTIKASI & WAKTU
# ==============================================================================
def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if not session.get("logged_in"):
            return redirect(url_for("login"))
        return f(*args, **kwargs)

    return decorated_function


def sekarang_wib():
    return datetime.now(WIB)


# ==============================================================================
# 3. HELPER KONFIGURASI JSON (JADWAL & LOKASI)
# ==============================================================================
def load_jadwal_config():
    if not os.path.isfile(JADWAL_FILE):
        save_jadwal_config(DEFAULT_JADWAL)
        return DEFAULT_JADWAL
    try:
        with open(JADWAL_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return DEFAULT_JADWAL


def save_jadwal_config(cfg):
    with open(JADWAL_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2, ensure_ascii=False)


def load_lokasi_config():
    if not os.path.isfile(LOKASI_FILE):
        save_lokasi_config(DEFAULT_LOKASI)
        return DEFAULT_LOKASI
    try:
        with open(LOKASI_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return DEFAULT_LOKASI


def save_lokasi_config(cfg):
    with open(LOKASI_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2)


# ==============================================================================
# 4. HELPER GEOLOCATION GPS
# ==============================================================================
def hitung_jarak_meter(lat1, lon1, lat2, lon2):
    radius_bumi = 6371000.0
    phi1, phi2 = math.radians(lat1), math.radians(lat2)
    dphi = math.radians(lat2 - lat1)
    dlambda = math.radians(lon2 - lon1)
    a = (
        math.sin(dphi / 2) ** 2
        + math.cos(phi1) * math.cos(phi2) * math.sin(dlambda / 2) ** 2
    )
    return radius_bumi * 2 * math.atan2(math.sqrt(a), math.sqrt(1 - a))


def cek_lokasi_sekolah(lat_siswa, lon_siswa):
    if not (-90 <= lat_siswa <= 90 and -180 <= lon_siswa <= 180):
        return False, "Koordinat tidak valid", "Koordinat GPS berada di luar rentang lintang/bujur yang valid."

    cfg = load_lokasi_config()
    radius = float(cfg.get("radius_meter", 120))
    ga = cfg["gedung_a"]
    gb = cfg["gedung_b"]

    jarak_a = hitung_jarak_meter(lat_siswa, lon_siswa, float(ga["lat"]), float(ga["lon"]))
    jarak_b = hitung_jarak_meter(lat_siswa, lon_siswa, float(gb["lat"]), float(gb["lon"]))

    if jarak_a <= jarak_b:
        terdekat_nama = ga["nama"]
        jarak_terdekat = round(jarak_a)
    else:
        terdekat_nama = gb["nama"]
        jarak_terdekat = round(jarak_b)

    valid = jarak_terdekat <= radius
    info = f"{terdekat_nama} ({jarak_terdekat}m)"
    detail_gagal = (
        f"Lokasi di luar area sekolah! Jarak terdekat ke {terdekat_nama} adalah {jarak_terdekat} meter "
        f"(maksimal {int(radius)} meter)."
    )
    return valid, info, detail_gagal


# ==============================================================================
# 5. HELPER BACA / TULIS EXCEL & CSV
# ==============================================================================
def baca_excel_lengkap():
    siswa_list = []
    seen = set()
    riwayat = []
    raw_codes = {}  # {(nama_lower, tgl_iso): "P" | "SAKIT" | "IZIN" | "DISPEN" | "ALFA"}
    excel_dates = set()

    if not os.path.isfile(EXCEL_FILE):
        # Fallback: baca daftar siswa dari pin_siswa.json jika file Excel demo belum tersedia
        if os.path.isfile(PIN_FILE):
            try:
                with open(PIN_FILE, "r", encoding="utf-8") as f:
                    siswa_list = sorted(json.load(f).keys())
            except Exception:
                siswa_list = []
        return siswa_list, riwayat, raw_codes, excel_dates

    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
    status_map = {
        "P": "Masuk",
        "SAKIT": "Sakit",
        "IZIN": "Izin",
        "IZN": "Izin",
        "DISPEN": "Izin",
        "ALFA": "Alpha",
        "ALPHA": "Alpha",
    }

    for sheet_name in wb.sheetnames:
        if sheet_name.strip().lower() == "rekapitulasi":
            continue

        ws = wb[sheet_name]
        rows_list = list(ws.iter_rows(values_only=True))
        current_dates = {}

        for r_idx, row in enumerate(rows_list):
            if not row:
                continue

            col0 = str(row[0]).strip() if row[0] is not None else ""
            col1 = str(row[1]).strip() if row[1] is not None else ""

            if col0 == "NO." and col1 in ("NAMA", "NAMA SISWA"):
                current_dates = {}
                candidate_rows = [row]

                if r_idx + 1 < len(rows_list) and rows_list[r_idx + 1]:
                    next_r = rows_list[r_idx + 1]
                    next_c0 = str(next_r[0]).strip() if next_r[0] is not None else ""
                    if not next_c0.isdigit():
                        candidate_rows.append(next_r)

                for hdr_row in candidate_rows:
                    for c_idx in range(2, len(hdr_row)):
                        val = hdr_row[c_idx]
                        if val is None:
                            continue
                        val_str = str(val).strip()
                        if val_str == "NO.":
                            break
                        if "," in val_str or any(ch.isdigit() for ch in val_str):
                            raw_date = val_str.split(",", 1)[1].strip() if "," in val_str else val_str
                            digits = re.sub(r"\D", "", raw_date)
                            if len(digits) == 8:
                                dd, mm, yyyy = digits[:2], digits[2:4], digits[4:]
                                tgl_iso = f"{yyyy}-{mm}-{dd}"
                                current_dates[c_idx] = tgl_iso
                                excel_dates.add(tgl_iso)
                continue

            if col0.isdigit() and col1:
                if col1 not in seen:
                    seen.add(col1)
                    siswa_list.append(col1)

                for c_idx, tgl_iso in current_dates.items():
                    if c_idx < len(row) and row[c_idx] is not None:
                        raw_status = str(row[c_idx]).strip().upper()
                        if raw_status == "IZN":
                            raw_status = "IZIN"
                        elif raw_status == "ALPHA":
                            raw_status = "ALFA"

                        if raw_status in status_map:
                            raw_codes[(col1.lower(), tgl_iso)] = raw_status
                            riwayat.append(
                                [col1, DEFAULT_KELAS, tgl_iso, status_map[raw_status], "-", "-", "-", "", "", ""]
                            )

    return siswa_list, riwayat, raw_codes, excel_dates


def baca_data_excel():
    siswa_list, riwayat, _, _ = baca_excel_lengkap()
    return siswa_list, riwayat


def baca_semua_csv():
    with DATA_LOCK:
        rows = []
        if not os.path.isfile(CSV_FILE):
            return rows
        with open(CSV_FILE, "r", newline="", encoding="utf-8") as file:
            reader = csv.reader(file)
            next(reader, None)
            for row in reader:
                if not row or len(row) < 3:
                    continue
                padded = list(row) + [""] * max(0, 10 - len(row))
                rows.append(padded[:10])
        return rows


def tulis_semua_csv(rows):
    with DATA_LOCK:
        tmp_file = CSV_FILE + ".tmp"
        with open(tmp_file, "w", newline="", encoding="utf-8") as file:
            writer = csv.writer(file)
            writer.writerow(CSV_HEADER)
            for row in rows:
                padded = list(row) + [""] * max(0, 10 - len(row))
                writer.writerow(padded[:10])
        os.replace(tmp_file, CSV_FILE)


def sinkron_excel_ke_csv():
    _, riwayat_excel = baca_data_excel()
    if not riwayat_excel:
        return 0

    rows = baca_semua_csv()
    existing_keys = {(r[0].strip().lower(), r[2].strip()) for r in rows}

    ditambahkan = 0
    for item in riwayat_excel:
        key = (item[0].strip().lower(), item[2].strip())
        if key not in existing_keys:
            rows.append(item)
            existing_keys.add(key)
            ditambahkan += 1

    if ditambahkan > 0 or not os.path.isfile(CSV_FILE):
        tulis_semua_csv(rows)

    return ditambahkan


# ==============================================================================
# 6. HELPER PIN SISWA, FOTO BUKTI, SERAGAM & ABSEN PULANG
# ==============================================================================
def buat_pin_unik(terpakai):
    rng = random.SystemRandom()
    while True:
        kandidat = str(rng.randint(1000, 9999))
        if kandidat not in terpakai and kandidat not in PIN_TERLARANG:
            return kandidat


def sinkron_pin_siswa(daftar_siswa):
    pins = {}
    if os.path.isfile(PIN_FILE):
        try:
            with open(PIN_FILE, "r", encoding="utf-8") as f:
                pins = json.load(f)
        except Exception:
            pins = {}

    terpakai = set()
    berubah = False

    for siswa, pin in list(pins.items()):
        pin = str(pin).strip()
        if not re.fullmatch(r"[0-9]{4}", pin) or pin in PIN_TERLARANG or pin in terpakai:
            pins.pop(siswa, None)
            berubah = True
        else:
            terpakai.add(pin)

    for siswa in daftar_siswa:
        if siswa not in pins:
            pin_baru = buat_pin_unik(terpakai)
            pins[siswa] = pin_baru
            terpakai.add(pin_baru)
            berubah = True

    if berubah or not os.path.isfile(PIN_FILE):
        with open(PIN_FILE, "w", encoding="utf-8") as f:
            json.dump(pins, f, indent=2, ensure_ascii=False)

    return pins


def ganti_pin_setelah_dipakai(nama):
    with DATA_LOCK:
        pins = {}
        if os.path.isfile(PIN_FILE):
            try:
                with open(PIN_FILE, "r", encoding="utf-8") as f:
                    pins = json.load(f)
            except Exception:
                pins = {}

        terpakai = {
            str(pin).strip()
            for pin in pins.values()
            if re.fullmatch(r"[0-9]{4}", str(pin).strip())
        }
        pin_baru = buat_pin_unik(terpakai)
        pins[nama] = pin_baru

        with open(PIN_FILE, "w", encoding="utf-8") as f:
            json.dump(pins, f, indent=2, ensure_ascii=False)

    return pin_baru


def bersihkan_foto_lama():
    batas_detik = time.time() - (RETENSI_FOTO_HARI * 86400)
    if not os.path.isdir(BUKTI_DIR):
        return
    for fname in os.listdir(BUKTI_DIR):
        if not fname.lower().endswith((".jpg", ".jpeg", ".png")):
            continue
        fpath = os.path.join(BUKTI_DIR, fname)
        try:
            if os.path.isfile(fpath) and os.path.getmtime(fpath) < batas_detik:
                os.remove(fpath)
        except Exception:
            pass


def simpan_foto_watermark(foto_base64, nama, status, waktu_str, lokasi_str, pose_str):
    if not foto_base64 or "," not in foto_base64:
        return None

    try:
        _, encoded = foto_base64.split(",", 1)
        img_bytes = base64.b64decode(encoded)
        img = Image.open(BytesIO(img_bytes)).convert("RGB")
    except Exception:
        return None

    target_w = 480
    if img.width > target_w:
        ratio = target_w / float(img.width)
        target_h = int(float(img.height) * ratio)
        img = img.resize((target_w, target_h), Image.Resampling.LANCZOS)

    overlay = Image.new("RGBA", img.size, (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay)
    bar_h = 74
    y0 = max(0, img.height - bar_h)
    draw.rectangle([(0, y0), (img.width, img.height)], fill=(15, 23, 42, 205))

    font = ImageFont.load_default()
    nama_pendek = nama[:28] + "..." if len(nama) > 31 else nama
    baris1 = f"{nama_pendek} ({DEFAULT_KELAS}) - {status.upper()}"
    baris2 = f"{waktu_str} WIB | {lokasi_str}"
    baris3 = f"Verifikasi: {pose_str}"

    draw.text((10, y0 + 8), baris1, fill=(255, 255, 255, 255), font=font)
    draw.text((10, y0 + 28), baris2, fill=(125, 211, 252, 255), font=font)
    draw.text((10, y0 + 48), baris3, fill=(167, 243, 208, 255), font=font)

    final_img = Image.alpha_composite(img.convert("RGBA"), overlay).convert("RGB")

    slug = re.sub(r"[^a-zA-Z0-9]+", "_", nama.lower()).strip("_")[:20]
    waktu_now = sekarang_wib()
    filename = f"{waktu_now.strftime('%Y-%m-%d')}_{slug}_{waktu_now.strftime('%H%M%S')}.jpg"
    filepath = os.path.join(BUKTI_DIR, filename)

    final_img.save(filepath, "JPEG", quality=68, optimize=True)
    bersihkan_foto_lama()
    return filename


def ambil_contoh_seragam(rows, jadwal_cfg):
    now = sekarang_wib()
    hari_ini = now.strftime("%Y-%m-%d")
    minggu_lalu = (now - timedelta(days=7)).strftime("%Y-%m-%d")
    wd = now.weekday()

    if str(wd) in jadwal_cfg:
        j_hari = jadwal_cfg[str(wd)]
        nama_hari = j_hari["hari"]
        info_jadwal = f"{j_hari['seragam']} • Lokasi {j_hari['lokasi']} ({j_hari['jam']} WIB)"
    else:
        j_senin = jadwal_cfg.get("0", {})
        nama_hari = "Akhir Pekan"
        info_jadwal = f"Libur Sekolah • Persiapan Senin: {j_senin.get('seragam', 'Seragam OSIS')}"

    if os.path.isfile(SERAGAM_FILE):
        try:
            with open(SERAGAM_FILE, "r", encoding="utf-8") as f:
                pin_data = json.load(f)
            if pin_data.get("tanggal") == hari_ini and pin_data.get("foto"):
                if os.path.isfile(os.path.join(BUKTI_DIR, pin_data["foto"])):
                    return {
                        "ada_foto": True,
                        "foto": pin_data["foto"],
                        "sumber": f"Dipilih Sekretaris ({nama_hari})",
                        "siswa": pin_data.get("siswa", "Siswa Contoh"),
                        "jadwal": info_jadwal,
                    }
        except Exception:
            pass

    for row in rows:
        if row[2] == minggu_lalu and row[3] == "Masuk" and row[7]:
            if os.path.isfile(os.path.join(BUKTI_DIR, row[7])):
                return {
                    "ada_foto": True,
                    "foto": row[7],
                    "sumber": f"Contoh {nama_hari} Minggu Lalu ({minggu_lalu})",
                    "siswa": row[0],
                    "jadwal": info_jadwal,
                }

    for row in rows:
        if row[2] == hari_ini and row[3] == "Masuk" and row[7]:
            if os.path.isfile(os.path.join(BUKTI_DIR, row[7])):
                return {
                    "ada_foto": True,
                    "foto": row[7],
                    "sumber": f"Absen Masuk Pertama Hari Ini ({row[4]} WIB)",
                    "siswa": row[0],
                    "jadwal": info_jadwal,
                }

    return {
        "ada_foto": False,
        "foto": "",
        "sumber": f"Jadwal {nama_hari}",
        "siswa": "",
        "jadwal": info_jadwal,
    }


def ambil_siswa_belum_pulang(tanggal, daftar_siswa, rows):
    belum_pulang_map = {}
    for row in rows:
        if row[2] == tanggal and row[3] == "Masuk" and row[5].strip() in ("", "-"):
            belum_pulang_map[row[0].strip().lower()] = row[0].strip()

    hasil = []
    sudah_ada = set()
    for siswa in daftar_siswa:
        key = siswa.strip().lower()
        if key in belum_pulang_map:
            hasil.append(belum_pulang_map[key])
            sudah_ada.add(key)

    for key, nama_asli in belum_pulang_map.items():
        if key not in sudah_ada:
            hasil.append(nama_asli)

    return hasil


def hitung_durasi_sekolah(jam_masuk_str, jam_pulang_str):
    jm = jam_masuk_str.strip()
    jp = jam_pulang_str.strip()
    if len(jm) < 5 or len(jp) < 5 or jm == "-" or jp == "-":
        return "-"
    try:
        fmt_m = "%H:%M:%S" if len(jm) >= 8 else "%H:%M"
        fmt_p = "%H:%M:%S" if len(jp) >= 8 else "%H:%M"
        t_m = datetime.strptime(jm[:8], fmt_m)
        t_p = datetime.strptime(jp[:8], fmt_p)
        diff = int((t_p - t_m).total_seconds())
        if diff <= 0:
            return "-"
        jam = diff // 3600
        menit = (diff % 3600) // 60
        return f"{jam} jam {menit} mnt"
    except Exception:
        return "-"


# ==============================================================================
# 7. GENERATOR LAPORAN EXCEL PROFESIONAL (.XLSX)
# ==============================================================================
def buat_workbook_rekap_profesional(daftar_siswa, rows, filter_tahun="all"):
    wb = openpyxl.Workbook()
    nama_hari_id = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]
    nama_bulan_id = {
        1: "Januari",
        2: "Februari",
        3: "Maret",
        4: "April",
        5: "Mei",
        6: "Juni",
        7: "Juli",
        8: "Agustus",
        9: "September",
        10: "Oktober",
        11: "November",
        12: "Desember",
    }

    if filter_tahun and filter_tahun != "all":
        filtered_rows = [r for r in rows if r[2].strip().startswith(filter_tahun)]
    else:
        filtered_rows = list(rows)

    # Susun urutan siswa sesuai daftar input
    semua_siswa = list(daftar_siswa)
    known_lower = {s.strip().lower() for s in semua_siswa}
    for r in filtered_rows:
        nama_r = r[0].strip()
        if nama_r and nama_r.lower() not in known_lower:
            semua_siswa.append(nama_r)
            known_lower.add(nama_r.lower())

    # Gabungkan data dasar dari file Excel input + pembaruan terbaru dari CSV
    _, _, excel_raw_codes, excel_dates = baca_excel_lengkap()
    status_to_code = {
        "Masuk": "P",
        "Sakit": "SAKIT",
        "Izin": "IZIN",
        "Dispen": "DISPEN",
        "Alpha": "ALFA",
        "Alfa": "ALFA",
    }

    cell_codes = {}
    all_dates = set()

    for (nama_l, tgl_iso), kode in excel_raw_codes.items():
        if filter_tahun != "all" and not tgl_iso.startswith(filter_tahun):
            continue
        cell_codes[(nama_l, tgl_iso)] = kode
        all_dates.add(tgl_iso)

    for tgl_iso in excel_dates:
        if filter_tahun == "all" or tgl_iso.startswith(filter_tahun):
            all_dates.add(tgl_iso)

    for r in filtered_rows:
        nama_l = r[0].strip().lower()
        tgl_iso = r[2].strip()
        st_csv = r[3].strip()
        if not tgl_iso or st_csv not in status_to_code:
            continue
        all_dates.add(tgl_iso)
        kode_baru = status_to_code[st_csv]
        # Pertahankan DISPEN asli dari Excel jika status di CSV masih hasil impor "Izin"
        if kode_baru == "IZIN" and cell_codes.get((nama_l, tgl_iso)) == "DISPEN":
            continue
        cell_codes[(nama_l, tgl_iso)] = kode_baru

    # Kelompokkan tanggal per (tahun, bulan) secara kronologis
    dates_by_ym = {}
    for tgl_iso in sorted(all_dates):
        try:
            dt = datetime.strptime(tgl_iso, "%Y-%m-%d")
            dates_by_ym.setdefault((dt.year, dt.month), []).append(dt)
        except ValueError:
            continue

    if not dates_by_ym:
        now_dt = sekarang_wib()
        dates_by_ym[(now_dt.year, now_dt.month)] = [now_dt]

    months_ordered = sorted(dates_by_ym.keys())
    first_yr, first_mo = months_ordered[0]
    last_yr, last_mo = months_ordered[-1]
    periode_str = f"{nama_bulan_id[first_mo]} {first_yr} – {nama_bulan_id[last_mo]} {last_yr}"
    ta_str = f"{first_yr}/{last_yr}" if first_yr != last_yr else f"{first_yr}/{first_yr + 1}"

    # Gaya sel template laporan absensi
    font_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_subtitle = Font(name="Calibri", size=10, italic=True, color="E2E8F0")
    font_legend = Font(name="Calibri", size=9, italic=True, color="475569")
    font_th_main = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_th_sub = Font(name="Calibri", size=9.5, bold=True, color="FFFFFF")
    font_th_m_sub = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
    font_th_date = Font(name="Calibri", size=9, bold=True, color="1E3A5F")
    font_kpi_lbl = Font(name="Calibri", size=8.5, bold=True, color="475569")
    font_kpi_val = Font(name="Calibri", size=12, bold=True, color="1E3A5F")
    font_data = Font(name="Calibri", size=10, bold=False, color="1E293B")
    font_data_bold = Font(name="Calibri", size=10, bold=True, color="1E293B")
    font_code_p = Font(name="Calibri", size=9, bold=False, color="334155")
    font_code_empty = Font(name="Calibri", size=9, italic=True, color="92400E")
    font_total = Font(name="Calibri", size=10, bold=True, color="1E3A5F")

    fill_navy = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
    fill_grp1 = PatternFill(start_color="2B547E", end_color="2B547E", fill_type="solid")
    fill_grp2 = PatternFill(start_color="34657F", end_color="34657F", fill_type="solid")
    fill_grp3 = PatternFill(start_color="2C5E6B", end_color="2C5E6B", fill_type="solid")
    fill_sub1 = PatternFill(start_color="2E5B88", end_color="2E5B88", fill_type="solid")
    fill_sub2 = PatternFill(start_color="3B6E9C", end_color="3B6E9C", fill_type="solid")
    fill_date_hdr = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
    fill_kpi = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    fill_empty = PatternFill(start_color="FEF9C3", end_color="FEF9C3", fill_type="solid")
    fill_total = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")

    badge_styles = {
        "SAKIT": (
            PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid"),
            Font(name="Calibri", size=9, bold=True, color="92400E"),
        ),
        "IZIN": (
            PatternFill(start_color="E0F2FE", end_color="E0F2FE", fill_type="solid"),
            Font(name="Calibri", size=9, bold=True, color="075985"),
        ),
        "DISPEN": (
            PatternFill(start_color="EDE9FE", end_color="EDE9FE", fill_type="solid"),
            Font(name="Calibri", size=9, bold=True, color="5B21B6"),
        ),
        "ALFA": (
            PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid"),
            Font(name="Calibri", size=9, bold=True, color="991B1B"),
        ),
    }

    footer_fills = [
        ("Total Hadir (P)", PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")),
        ("Total Sakit", PatternFill(start_color="FFFBEB", end_color="FFFBEB", fill_type="solid")),
        ("Total Izin", PatternFill(start_color="F0F9FF", end_color="F0F9FF", fill_type="solid")),
        ("Total Dispen", PatternFill(start_color="F5F3FF", end_color="F5F3FF", fill_type="solid")),
        ("Total Alfa", PatternFill(start_color="FEF2F2", end_color="FEF2F2", fill_type="solid")),
    ]

    side_thin_gray = Side(style="thin", color="CBD5E1")
    side_thin_navy = Side(style="thin", color="1E3A5F")
    side_med_navy = Side(style="medium", color="1E3A5F")
    side_dbl_navy = Side(style="double", color="1E3A5F")

    border_data = Border(left=side_thin_gray, right=side_thin_gray, top=side_thin_gray, bottom=side_thin_gray)
    border_th = Border(left=side_thin_navy, right=side_thin_navy, top=side_med_navy, bottom=side_med_navy)
    border_total = Border(left=side_thin_navy, right=side_thin_navy, top=side_med_navy, bottom=side_dbl_navy)

    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    # Sheet 1 disiapkan lebih dulu agar urutan tab tetap Rekapitulasi -> Bulan-bulan
    ws_rekap = wb.active
    ws_rekap.title = "Rekapitulasi"

    n_students = len(semua_siswa)
    month_meta = []

    # --------------------------------------------------------------------------
    # A. BUAT SHEET BULANAN (Juli 2025, Agustus 2025, ..., dst.)
    # --------------------------------------------------------------------------
    for yr, mo in months_ordered:
        sheet_title = f"{nama_bulan_id[mo]} {yr}"
        ws_m = wb.create_sheet(title=sheet_title)
        dt_list = dates_by_ym[(yr, mo)]
        n_days = len(dt_list)

        c_p = 3 + n_days
        c_sakit = 4 + n_days
        c_izin = 5 + n_days
        c_dispen = 6 + n_days
        c_alfa = 7 + n_days
        c_terisi = 8 + n_days
        c_pct = 9 + n_days
        total_cols_m = c_pct

        last_date_col = get_column_letter(2 + n_days)
        col_p = get_column_letter(c_p)
        col_sakit = get_column_letter(c_sakit)
        col_izin = get_column_letter(c_izin)
        col_dispen = get_column_letter(c_dispen)
        col_alfa = get_column_letter(c_alfa)
        col_terisi = get_column_letter(c_terisi)
        col_pct = get_column_letter(c_pct)
        last_col_m = get_column_letter(total_cols_m)

        # Baris 1-3: Banner & Keterangan Kode
        ws_m.merge_cells(f"A1:{last_col_m}1")
        ws_m["A1"] = f"DAFTAR HADIR SISWA — KELAS {DEFAULT_KELAS}"
        ws_m["A1"].font = font_title
        ws_m["A1"].fill = fill_navy
        ws_m["A1"].alignment = align_left
        ws_m.row_dimensions[1].height = 26.1

        ws_m.merge_cells(f"A2:{last_col_m}2")
        ws_m["A2"] = f"Periode: {sheet_title} ({n_days} Hari Efektif)  •  Tahun Pelajaran {ta_str}"
        ws_m["A2"].font = font_subtitle
        ws_m["A2"].fill = fill_navy
        ws_m["A2"].alignment = align_left
        ws_m.row_dimensions[2].height = 18.0

        ws_m.merge_cells(f"A3:{last_col_m}3")
        ws_m["A3"] = (
            "Keterangan Kode:  P = Hadir   |   SAKIT = Sakit   |   IZIN = Izin   |   "
            "DISPEN = Dispensasi   |   ALFA = Tanpa Keterangan   |   Sel Kuning Kosong = Belum Terisi"
        )
        ws_m["A3"].font = font_legend
        ws_m["A3"].alignment = align_left
        ws_m.row_dimensions[3].height = 18.0

        # Baris 4-5: Header Tabel Bulanan
        ws_m.row_dimensions[4].height = 21.95
        ws_m.row_dimensions[5].height = 32.1

        ws_m.merge_cells("A4:A5")
        ws_m["A4"] = "NO."
        ws_m.merge_cells("B4:B5")
        ws_m["B4"] = "NAMA SISWA"
        for r_h in (4, 5):
            for c_h in (1, 2):
                cell = ws_m.cell(row=r_h, column=c_h)
                cell.font = font_th_main
                cell.fill = fill_navy
                cell.alignment = align_center
                cell.border = border_th

        ws_m.merge_cells(f"C4:{last_date_col}4")
        ws_m["C4"] = f"TANGGAL PERTEMUAN ({sheet_title.upper()})"
        for c_h in range(3, 3 + n_days):
            cell = ws_m.cell(row=4, column=c_h)
            cell.font = font_th_main
            cell.fill = fill_sub1
            cell.alignment = align_center
            cell.border = border_th

        ws_m.merge_cells(f"{col_p}4:{last_col_m}4")
        ws_m[f"{col_p}4"] = "REKAP BULANAN"
        for c_h in range(c_p, total_cols_m + 1):
            cell = ws_m.cell(row=4, column=c_h)
            cell.font = font_th_main
            cell.fill = fill_grp3
            cell.alignment = align_center
            cell.border = border_th

        for d_idx, dt_obj in enumerate(dt_list):
            c_h = 3 + d_idx
            tgl_label = f"{nama_hari_id[dt_obj.weekday()]}, {dt_obj.strftime('%d-%m-%Y')}"
            cell = ws_m.cell(row=5, column=c_h, value=tgl_label)
            cell.font = font_th_date
            cell.fill = fill_date_hdr
            cell.alignment = align_center
            cell.border = border_th

        rekap_m_headers = ["Hadir (P)", "Sakit", "Izin", "Dispen", "Alfa", "Terisi", "% Hadir"]
        for r_idx_h, h_lbl in enumerate(rekap_m_headers):
            c_h = c_p + r_idx_h
            cell = ws_m.cell(row=5, column=c_h, value=h_lbl)
            cell.font = font_th_m_sub
            cell.fill = fill_navy if h_lbl == "% Hadir" else fill_sub2
            cell.alignment = align_center
            cell.border = border_th

        # Baris Data Siswa (mulai baris 6)
        start_sr = 6
        end_sr = 5 + n_students
        for s_idx, nama_s in enumerate(semua_siswa):
            r_num = start_sr + s_idx
            ws_m.row_dimensions[r_num].height = 20.1
            row_fill = fill_zebra if s_idx % 2 == 1 else fill_white

            c_no = ws_m.cell(row=r_num, column=1, value=s_idx + 1)
            c_no.font = font_data
            c_no.fill = row_fill
            c_no.alignment = align_center
            c_no.border = border_data

            c_nm = ws_m.cell(row=r_num, column=2, value=nama_s)
            c_nm.font = font_data
            c_nm.fill = row_fill
            c_nm.alignment = align_left
            c_nm.border = border_data

            nama_l = nama_s.strip().lower()
            for d_idx, dt_obj in enumerate(dt_list):
                c_d = 3 + d_idx
                tgl_iso = dt_obj.strftime("%Y-%m-%d")
                kode = cell_codes.get((nama_l, tgl_iso))
                cell = ws_m.cell(row=r_num, column=c_d, value=kode)
                cell.alignment = align_center
                cell.border = border_data
                if kode == "P":
                    cell.fill = row_fill
                    cell.font = font_code_p
                elif kode in badge_styles:
                    b_fill, b_font = badge_styles[kode]
                    cell.fill = b_fill
                    cell.font = b_font
                else:
                    cell.fill = fill_empty
                    cell.font = font_code_empty

            rekap_formulas = [
                (f'=COUNTIF(C{r_num}:{last_date_col}{r_num},"P")', font_data_bold, "#,##0"),
                (f'=COUNTIF(C{r_num}:{last_date_col}{r_num},"SAKIT")', font_data, "#,##0"),
                (f'=COUNTIF(C{r_num}:{last_date_col}{r_num},"IZIN")', font_data, "#,##0"),
                (f'=COUNTIF(C{r_num}:{last_date_col}{r_num},"DISPEN")', font_data, "#,##0"),
                (f'=COUNTIF(C{r_num}:{last_date_col}{r_num},"ALFA")', font_data_bold, "#,##0"),
                (f"=SUM({col_p}{r_num}:{col_alfa}{r_num})", font_data, "#,##0"),
                (f"=IF({col_terisi}{r_num}>0,{col_p}{r_num}/{col_terisi}{r_num},0)", font_data_bold, "0.0%"),
            ]
            for f_idx, (f_str, f_font, f_fmt) in enumerate(rekap_formulas):
                cell = ws_m.cell(row=r_num, column=c_p + f_idx, value=f_str)
                cell.font = f_font
                cell.fill = row_fill
                cell.alignment = align_center
                cell.border = border_data
                cell.number_format = f_fmt

        # 6 Baris Ringkasan Harian di Bawah Tabel
        r_tot_p = end_sr + 1
        r_tot_alfa = end_sr + 5
        r_pct_harian = end_sr + 6

        status_codes_footer = ["P", "SAKIT", "IZIN", "DISPEN", "ALFA"]
        for f_row_idx, ((lbl_f, fill_f), st_code) in enumerate(zip(footer_fills, status_codes_footer)):
            r_f = r_tot_p + f_row_idx
            ws_m.row_dimensions[r_f].height = 20.1
            ws_m.merge_cells(start_row=r_f, start_column=1, end_row=r_f, end_column=2)
            ws_m.cell(row=r_f, column=1, value=lbl_f)

            for c_i in range(1, total_cols_m + 1):
                cell = ws_m.cell(row=r_f, column=c_i)
                cell.font = font_total
                cell.fill = fill_f
                cell.border = border_data
                cell.alignment = align_right if c_i <= 2 else align_center

            for d_idx in range(n_days):
                c_let = get_column_letter(3 + d_idx)
                cell = ws_m.cell(row=r_f, column=3 + d_idx)
                cell.value = f'=COUNTIF({c_let}{start_sr}:{c_let}{end_sr},"{st_code}")' if n_students else 0
                cell.number_format = "#,##0"

            for r_col_offset in range(7):
                c_curr = c_p + r_col_offset
                c_let = get_column_letter(c_curr)
                cell = ws_m.cell(row=r_f, column=c_curr)
                if r_col_offset == f_row_idx:
                    cell.value = f"=SUM({c_let}{start_sr}:{c_let}{end_sr})" if n_students else 0
                    cell.number_format = "#,##0"
                else:
                    cell.value = "-"

        # Baris % Kehadiran Harian
        ws_m.row_dimensions[r_pct_harian].height = 20.1
        ws_m.merge_cells(start_row=r_pct_harian, start_column=1, end_row=r_pct_harian, end_column=2)
        ws_m.cell(row=r_pct_harian, column=1, value="% Kehadiran Harian")
        for c_i in range(1, total_cols_m + 1):
            cell = ws_m.cell(row=r_pct_harian, column=c_i)
            cell.font = font_total
            cell.fill = fill_total
            cell.border = border_total
            cell.alignment = align_right if c_i <= 2 else align_center

        for d_idx in range(n_days):
            c_let = get_column_letter(3 + d_idx)
            cell = ws_m.cell(row=r_pct_harian, column=3 + d_idx)
            cell.value = (
                f"=IF(SUM({c_let}{r_tot_p}:{c_let}{r_tot_alfa})>0,"
                f"{c_let}{r_tot_p}/SUM({c_let}{r_tot_p}:{c_let}{r_tot_alfa}),0)"
            )
            cell.number_format = "0.0%"

        for r_col_offset in range(5):
            ws_m.cell(row=r_pct_harian, column=c_p + r_col_offset, value="-")

        c_tot_terisi = ws_m.cell(
            row=r_pct_harian,
            column=c_terisi,
            value=f"=SUM({col_terisi}{start_sr}:{col_terisi}{end_sr})" if n_students else 0,
        )
        c_tot_terisi.number_format = "#,##0"
        c_avg_pct = ws_m.cell(
            row=r_pct_harian,
            column=c_pct,
            value=f"=AVERAGE({col_pct}{start_sr}:{col_pct}{end_sr})" if n_students else 0,
        )
        c_avg_pct.number_format = "0.0%"

        # Lebar kolom & freeze panes identik
        ws_m.column_dimensions["A"].width = 5.43
        ws_m.column_dimensions["B"].width = 32.0
        for d_idx in range(n_days):
            ws_m.column_dimensions[get_column_letter(3 + d_idx)].width = 16.43
        rekap_m_widths = [10.43, 8.43, 8.43, 9.0, 8.43, 9.0, 10.43]
        for w_idx, w_val in enumerate(rekap_m_widths):
            ws_m.column_dimensions[get_column_letter(c_p + w_idx)].width = w_val
        ws_m.freeze_panes = "C6"

        month_meta.append(
            {
                "ym": (yr, mo),
                "title": sheet_title,
                "n_days": n_days,
                "col_p": col_p,
                "col_sakit": col_sakit,
                "col_izin": col_izin,
                "col_dispen": col_dispen,
                "col_alfa": col_alfa,
                "r_tot_p": r_tot_p,
                "r_tot_sakit": r_tot_p + 1,
                "r_tot_izin": r_tot_p + 2,
                "r_tot_dispen": r_tot_p + 3,
                "r_tot_alfa": r_tot_p + 4,
            }
        )

    # --------------------------------------------------------------------------
    # B. ISI SHEET 1: REKAPITULASI (TERHUBUNG OTOMATIS KE SHEET BULANAN)
    # --------------------------------------------------------------------------
    ws_rekap.merge_cells("A1:R1")
    ws_rekap["A1"] = f"REKAPITULASI KEHADIRAN SISWA — KELAS {DEFAULT_KELAS}"
    ws_rekap["A1"].font = font_title
    ws_rekap["A1"].fill = fill_navy
    ws_rekap["A1"].alignment = align_left
    ws_rekap.row_dimensions[1].height = 27.95

    ws_rekap.merge_cells("A2:R2")
    ws_rekap["A2"] = f"Tahun Pelajaran {ta_str}  •  Periode {periode_str} (Terhubung Otomatis dengan Sheet Bulanan)"
    ws_rekap["A2"].font = font_subtitle
    ws_rekap["A2"].fill = fill_navy
    ws_rekap["A2"].alignment = align_left
    ws_rekap.row_dimensions[2].height = 18.0
    ws_rekap.row_dimensions[3].height = 8.1

    end_r_rekap = 8 + n_students
    tot_r_rekap = 9 + n_students
    r_ringkasan_title = tot_r_rekap + 3
    r_ringkasan_hdr = tot_r_rekap + 4
    m_start_r = tot_r_rekap + 5
    m_end_r = m_start_r + len(month_meta) - 1
    r_ringkasan_tot = m_end_r + 1

    # Kartu KPI (Baris 4-5)
    ws_rekap.row_dimensions[4].height = 18.0
    ws_rekap.row_dimensions[5].height = 24.0
    ws_rekap.row_dimensions[6].height = 9.95

    kpi_cards = [
        (1, 2, "JUMLAH SISWA", f"=COUNTA(B9:B{end_r_rekap})" if n_students else 0, '#,##0" Siswa"'),
        (3, 5, "TOTAL HARI EFEKTIF", f"=SUM(C{m_start_r}:C{m_end_r})", '#,##0" Hari"'),
        (6, 8, "RATA-RATA KEHADIRAN", f"=AVERAGE(R9:R{end_r_rekap})" if n_students else 0, "0.0%"),
        (
            9,
            11,
            "TOTAL SAKIT (1 TAHUN)" if filter_tahun == "all" else f"TOTAL SAKIT ({filter_tahun})",
            f"=M{tot_r_rekap}",
            '#,##0" Hari"',
        ),
        (12, 14, "TOTAL IZIN & DISPEN", f"=N{tot_r_rekap}+O{tot_r_rekap}", '#,##0" Hari"'),
        (
            15,
            18,
            "TOTAL ALFA (1 TAHUN)" if filter_tahun == "all" else f"TOTAL ALFA ({filter_tahun})",
            f"=P{tot_r_rekap}",
            '#,##0" Hari"',
        ),
    ]
    for sc, ec, lbl_k, formula_k, num_fmt_k in kpi_cards:
        ws_rekap.merge_cells(start_row=4, start_column=sc, end_row=4, end_column=ec)
        ws_rekap.merge_cells(start_row=5, start_column=sc, end_row=5, end_column=ec)
        ws_rekap.cell(row=4, column=sc, value=lbl_k)
        ws_rekap.cell(row=5, column=sc, value=formula_k)
        for c_i in range(sc, ec + 1):
            c4 = ws_rekap.cell(row=4, column=c_i)
            c4.font = font_kpi_lbl
            c4.fill = fill_kpi
            c4.alignment = align_center
            c4.border = border_data

            c5 = ws_rekap.cell(row=5, column=c_i)
            c5.font = font_kpi_val
            c5.fill = fill_kpi
            c5.alignment = align_center
            c5.border = border_data
            c5.number_format = num_fmt_k

    # Pengelompokan 3 blok periode (C:E, F:H, I:K)
    if filter_tahun != "all" and first_mo <= 6:
        grp1_m = [m for m in month_meta if m["ym"][1] <= 3]
        grp2_m = [m for m in month_meta if 4 <= m["ym"][1] <= 6]
        grp3_m = [m for m in month_meta if m["ym"][1] >= 7]
    else:
        grp1_m = [m for m in month_meta if m["ym"][0] == first_yr and 7 <= m["ym"][1] <= 9]
        grp2_m = [m for m in month_meta if m["ym"][0] == first_yr and 10 <= m["ym"][1] <= 12]
        grp3_m = [m for m in month_meta if m not in grp1_m and m not in grp2_m]

    def judul_blok(blist, fallback):
        if not blist:
            return fallback
        y1, m1 = blist[0]["ym"]
        y2, m2 = blist[-1]["ym"]
        if y1 == y2:
            return f"{nama_bulan_id[m1].upper()} – {nama_bulan_id[m2].upper()} {y1}"
        return f"{nama_bulan_id[m1].upper()} {y1} – {nama_bulan_id[m2].upper()} {y2}"

    period_blocks = [
        (3, 5, grp1_m, judul_blok(grp1_m, "PERIODE 1"), fill_grp1, fill_sub1),
        (6, 8, grp2_m, judul_blok(grp2_m, "PERIODE 2"), fill_grp2, fill_sub2),
        (9, 11, grp3_m, judul_blok(grp3_m, "PERIODE 3"), fill_grp3, fill_sub1),
    ]

    # Header Tabel Utama Rekapitulasi (Baris 7-8)
    ws_rekap.row_dimensions[7].height = 21.95
    ws_rekap.row_dimensions[8].height = 26.1

    ws_rekap.merge_cells("A7:A8")
    ws_rekap["A7"] = "NO."
    ws_rekap.merge_cells("B7:B8")
    ws_rekap["B7"] = "NAMA SISWA"
    for r_h in (7, 8):
        for c_h in (1, 2):
            cell = ws_rekap.cell(row=r_h, column=c_h)
            cell.font = font_th_main
            cell.fill = fill_navy
            cell.alignment = align_center
            cell.border = border_th

    for sc, ec, _, title_blk, f_top, f_sub in period_blocks:
        ws_rekap.merge_cells(start_row=7, start_column=sc, end_row=7, end_column=ec)
        ws_rekap.cell(row=7, column=sc, value=title_blk)
        for c_h in range(sc, ec + 1):
            c7 = ws_rekap.cell(row=7, column=c_h)
            c7.font = font_th_main
            c7.fill = f_top
            c7.alignment = align_center
            c7.border = border_th

        for sub_i, sub_lbl in enumerate(["Sakit", "Izin/Dispen", "Alfa"]):
            c8 = ws_rekap.cell(row=8, column=sc + sub_i, value=sub_lbl)
            c8.font = font_th_sub
            c8.fill = f_sub
            c8.alignment = align_center
            c8.border = border_th

    ws_rekap.merge_cells("L7:R7")
    ws_rekap["L7"] = f"TOTAL KESELURUHAN ({periode_str.upper()})"
    for c_h in range(12, 19):
        c7 = ws_rekap.cell(row=7, column=c_h)
        c7.font = font_th_main
        c7.fill = fill_navy
        c7.alignment = align_center
        c7.border = border_th

    tot_headers = ["Hadir (P)", "Sakit", "Izin", "Dispen", "Alfa", "Terisi", "% Hadir"]
    for t_i, t_lbl in enumerate(tot_headers):
        c8 = ws_rekap.cell(row=8, column=12 + t_i, value=t_lbl)
        c8.font = font_th_sub
        c8.fill = fill_navy
        c8.alignment = align_center
        c8.border = border_th

    # Baris Data Siswa di Rekapitulasi (mulai baris 9)
    for s_idx, nama_s in enumerate(semua_siswa):
        r_rek = 9 + s_idx
        r_mon = 6 + s_idx
        ws_rekap.row_dimensions[r_rek].height = 20.1
        row_fill = fill_zebra if s_idx % 2 == 1 else fill_white

        c_no = ws_rekap.cell(row=r_rek, column=1, value=s_idx + 1)
        c_no.font = font_data
        c_no.fill = row_fill
        c_no.alignment = align_center
        c_no.border = border_data

        c_nm = ws_rekap.cell(row=r_rek, column=2, value=nama_s)
        c_nm.font = font_data
        c_nm.fill = row_fill
        c_nm.alignment = align_left
        c_nm.border = border_data

        for sc, _, blist, _, _, _ in period_blocks:
            if blist:
                f_sakit = "=" + "+".join(f"'{m['title']}'!{m['col_sakit']}{r_mon}" for m in blist)
                f_izdis = "=" + "+".join(
                    f"'{m['title']}'!{m['col_izin']}{r_mon}+'{m['title']}'!{m['col_dispen']}{r_mon}"
                    for m in blist
                )
                f_alfa = "=" + "+".join(f"'{m['title']}'!{m['col_alfa']}{r_mon}" for m in blist)
            else:
                f_sakit = f_izdis = f_alfa = 0

            for offset_b, val_b in enumerate([f_sakit, f_izdis, f_alfa]):
                cb = ws_rekap.cell(row=r_rek, column=sc + offset_b, value=val_b)
                cb.font = font_data
                cb.fill = row_fill
                cb.alignment = align_center
                cb.border = border_data
                cb.number_format = "#,##0"

        f_all_p = "=" + "+".join(f"'{m['title']}'!{m['col_p']}{r_mon}" for m in month_meta)
        f_all_izin = "=" + "+".join(f"'{m['title']}'!{m['col_izin']}{r_mon}" for m in month_meta)
        f_all_dispen = "=" + "+".join(f"'{m['title']}'!{m['col_dispen']}{r_mon}" for m in month_meta)

        tot_cells = [
            (12, f_all_p, font_data_bold, "#,##0"),
            (13, f"=C{r_rek}+F{r_rek}+I{r_rek}", font_data, "#,##0"),
            (14, f_all_izin, font_data, "#,##0"),
            (15, f_all_dispen, font_data, "#,##0"),
            (16, f"=E{r_rek}+H{r_rek}+K{r_rek}", font_data_bold, "#,##0"),
            (17, f"=SUM(L{r_rek}:P{r_rek})", font_data, "#,##0"),
            (18, f"=IF(Q{r_rek}>0,L{r_rek}/Q{r_rek},0)", font_data_bold, "0.0%"),
        ]
        for col_t, val_t, font_t, fmt_t in tot_cells:
            ct = ws_rekap.cell(row=r_rek, column=col_t, value=val_t)
            ct.font = font_t
            ct.fill = row_fill
            ct.alignment = align_center
            ct.border = border_data
            ct.number_format = fmt_t

    # Baris TOTAL / RATA-RATA KELAS
    ws_rekap.row_dimensions[tot_r_rekap].height = 21.95
    ws_rekap.merge_cells(start_row=tot_r_rekap, start_column=1, end_row=tot_r_rekap, end_column=2)
    ws_rekap.cell(row=tot_r_rekap, column=1, value="TOTAL / RATA-RATA KELAS")
    for c_i in range(1, 19):
        cell = ws_rekap.cell(row=tot_r_rekap, column=c_i)
        cell.font = font_total
        cell.fill = fill_total
        cell.border = border_total
        cell.alignment = align_right if c_i <= 2 else align_center

    for c_i in range(3, 18):
        c_let = get_column_letter(c_i)
        cell = ws_rekap.cell(
            row=tot_r_rekap,
            column=c_i,
            value=f"=SUM({c_let}9:{c_let}{end_r_rekap})" if n_students else 0,
        )
        cell.number_format = "#,##0"
    c_avg_all = ws_rekap.cell(
        row=tot_r_rekap,
        column=18,
        value=f"=AVERAGE(R9:R{end_r_rekap})" if n_students else 0,
    )
    c_avg_all.number_format = "0.0%"

    # Tabel Bawah: RINGKASAN KEHADIRAN PER BULAN
    ws_rekap.row_dimensions[r_ringkasan_title].height = 21.95
    ws_rekap.merge_cells(
        start_row=r_ringkasan_title,
        start_column=1,
        end_row=r_ringkasan_title,
        end_column=9,
    )
    ws_rekap.cell(
        row=r_ringkasan_title,
        column=1,
        value=f"RINGKASAN KEHADIRAN PER BULAN ({periode_str.upper()})",
    )
    for c_i in range(1, 10):
        c = ws_rekap.cell(row=r_ringkasan_title, column=c_i)
        c.font = font_th_main
        c.fill = fill_navy
        c.alignment = align_left
        c.border = border_th

    ws_rekap.row_dimensions[r_ringkasan_hdr].height = 21.95
    ringkasan_headers = ["No.", "Bulan", "Hari Efektif", "Total Hadir", "Sakit", "Izin", "Dispen", "Alfa", "% Kehadiran"]
    for h_i, h_lbl in enumerate(ringkasan_headers, start=1):
        c = ws_rekap.cell(row=r_ringkasan_hdr, column=h_i, value=h_lbl)
        c.font = font_th_sub
        c.fill = fill_sub1
        c.alignment = align_center
        c.border = border_th

    for m_idx, m_info in enumerate(month_meta):
        r_m = m_start_r + m_idx
        ws_rekap.row_dimensions[r_m].height = 18.95
        m_fill = fill_zebra if m_idx % 2 == 1 else fill_white
        sh_t = m_info["title"]

        row_vals_m = [
            (1, m_idx + 1, font_data, align_center, "General"),
            (2, sh_t, font_data, align_left, "General"),
            (3, m_info["n_days"], font_data, align_center, "#,##0"),
            (4, f"='{sh_t}'!{m_info['col_p']}{m_info['r_tot_p']}", font_data, align_center, "#,##0"),
            (5, f"='{sh_t}'!{m_info['col_sakit']}{m_info['r_tot_sakit']}", font_data, align_center, "#,##0"),
            (6, f"='{sh_t}'!{m_info['col_izin']}{m_info['r_tot_izin']}", font_data, align_center, "#,##0"),
            (7, f"='{sh_t}'!{m_info['col_dispen']}{m_info['r_tot_dispen']}", font_data, align_center, "#,##0"),
            (8, f"='{sh_t}'!{m_info['col_alfa']}{m_info['r_tot_alfa']}", font_data, align_center, "#,##0"),
            (9, f"=IF(SUM(D{r_m}:H{r_m})>0,D{r_m}/SUM(D{r_m}:H{r_m}),0)", font_data_bold, align_center, "0.0%"),
        ]
        for col_m, val_m, fnt_m, aln_m, fmt_m in row_vals_m:
            cm = ws_rekap.cell(row=r_m, column=col_m, value=val_m)
            cm.font = fnt_m
            cm.fill = m_fill
            cm.alignment = aln_m
            cm.border = border_data
            cm.number_format = fmt_m

    ws_rekap.row_dimensions[r_ringkasan_tot].height = 21.0
    ws_rekap.merge_cells(start_row=r_ringkasan_tot, start_column=1, end_row=r_ringkasan_tot, end_column=2)
    ws_rekap.cell(row=r_ringkasan_tot, column=1, value="TOTAL KESELURUHAN")
    for c_i in range(1, 10):
        cell = ws_rekap.cell(row=r_ringkasan_tot, column=c_i)
        cell.font = font_total
        cell.fill = fill_total
        cell.border = border_total
        cell.alignment = align_right if c_i <= 2 else align_center

    for c_i in range(3, 9):
        c_let = get_column_letter(c_i)
        cell = ws_rekap.cell(row=r_ringkasan_tot, column=c_i, value=f"=SUM({c_let}{m_start_r}:{c_let}{m_end_r})")
        cell.number_format = "#,##0"
    c_pct_tot = ws_rekap.cell(
        row=r_ringkasan_tot,
        column=9,
        value=f"=IF(SUM(D{r_ringkasan_tot}:H{r_ringkasan_tot})>0,D{r_ringkasan_tot}/SUM(D{r_ringkasan_tot}:H{r_ringkasan_tot}),0)",
    )
    c_pct_tot.number_format = "0.0%"

    rekap_widths = [
        5.43, 32.0, 9.0, 11.43, 8.43, 9.0, 11.43, 8.43, 9.0,
        11.43, 8.43, 10.43, 8.43, 8.43, 9.0, 8.43, 9.0, 11.43,
    ]
    for w_idx, w_val in enumerate(rekap_widths, start=1):
        ws_rekap.column_dimensions[get_column_letter(w_idx)].width = w_val
    ws_rekap.freeze_panes = "C9"

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


# ==============================================================================
# 8. ROUTES: ASET PWA, HALAMAN SISWA & ABSENSI MANDIRI
# ==============================================================================
@app.route("/sw.js")
def service_worker():
    return send_from_directory(os.path.join(BASE_DIR, "static"), "sw.js", mimetype="application/javascript")


@app.route("/.well-known/assetlinks.json")
def assetlinks():
    return send_from_directory(os.path.join(BASE_DIR, "static"), "assetlinks.json", mimetype="application/json")


@app.route("/")
def index():
    bersihkan_foto_lama()
    daftar_siswa, _ = baca_data_excel()
    sinkron_pin_siswa(daftar_siswa)
    rows = baca_semua_csv()
    now = sekarang_wib()
    tanggal_hari_ini = now.strftime("%Y-%m-%d")

    device_id_cookie = request.cookies.get("ddsv_device_id", "").strip()
    siswa_pulang_saya = None
    if device_id_cookie:
        for row in reversed(rows):
            if (
                row[2] == tanggal_hari_ini
                and row[3] == "Masuk"
                and row[5].strip() in ("", "-")
                and row[9].strip() == device_id_cookie
            ):
                siswa_pulang_saya = row[0].strip()
                break

    jadwal_cfg = load_jadwal_config()
    wd = now.weekday()
    hari_aktif_key = str(wd) if str(wd) in jadwal_cfg else "0"
    is_weekend = wd >= 5

    contoh_seragam = ambil_contoh_seragam(rows, jadwal_cfg)
    tantangan = random.SystemRandom().choice(TANTANGAN_POSE)
    lokasi_cfg = load_lokasi_config()
    hadir_hari_ini = sum(1 for r in rows if r[2] == tanggal_hari_ini and r[3] == "Masuk")

    return render_template(
        "index.html",
        daftar_siswa=daftar_siswa,
        siswa_pulang_saya=siswa_pulang_saya,
        contoh_seragam=contoh_seragam,
        jadwal_cfg=jadwal_cfg,
        jadwal_json=json.dumps(jadwal_cfg, ensure_ascii=False),
        hari_aktif_key=hari_aktif_key,
        is_weekend=is_weekend,
        tantangan=tantangan,
        lokasi_cfg=lokasi_cfg,
        hadir_hari_ini=hadir_hari_ini,
        kelas_default=DEFAULT_KELAS,
        is_sekre=bool(session.get("logged_in")),
    )


@app.route("/absen", methods=["POST"])
def absen():
    nama = request.form.get("nama", "").strip()
    pin_input = request.form.get("pin", "").strip()
    kelas = request.form.get("kelas", DEFAULT_KELAS).strip()
    status = request.form.get("status", "Masuk").strip()
    pose = request.form.get("pose", "").strip()
    foto_base64 = request.form.get("foto_base64", "").strip()
    device_id = request.form.get("device_id", "").strip()[:64]
    lat_str = request.form.get("lat", "").strip()
    lon_str = request.form.get("lon", "").strip()

    if not nama or not pin_input:
        flash("Pilih nama siswa dan masukkan 4 digit PIN pribadi!", "error")
        return redirect(url_for("index"))

    if status not in ("Masuk", "Izin", "Sakit"):
        flash("Status kehadiran tidak valid!", "error")
        return redirect(url_for("index"))

    if status == "Izin":
        pose = "Bukti Izin: Screenshot WhatsApp"
    elif status == "Sakit":
        pose = "Bukti Sakit: Foto Surat Dokter"

    daftar_siswa, _ = baca_data_excel()
    pins = sinkron_pin_siswa(daftar_siswa)

    if pins.get(nama) != pin_input:
        flash(f"PIN salah untuk {nama}! Minta PIN pribadimu ke Sekretaris Kelas.", "error")
        return redirect(url_for("index"))

    if not foto_base64 or not foto_base64.startswith("data:image/"):
        if status == "Izin":
            flash("Wajib unggah screenshot bukti izin WhatsApp!", "error")
        elif status == "Sakit":
            flash("Wajib unggah foto surat dokter!", "error")
        else:
            flash("Wajib ambil foto selfie langsung lewat kamera sebelum absen!", "error")
        return redirect(url_for("index"))

    waktu = sekarang_wib()
    tanggal = waktu.strftime("%Y-%m-%d")
    jam_masuk = waktu.strftime("%H:%M:%S")
    waktu_stamp = waktu.strftime("%d-%m-%Y %H:%M:%S")

    rows = baca_semua_csv()

    for row in rows:
        if row[0].strip().lower() == nama.lower() and row[2] == tanggal:
            flash(f"{nama} sudah melakukan absen hari ini!", "error")
            return redirect(url_for("index"))

    if device_id and not session.get("logged_in"):
        for row in rows:
            if row[2] == tanggal and row[9] == device_id and row[0].strip().lower() != nama.lower():
                flash(
                    f"Perangkat ini sudah dipakai absen oleh {row[0]} hari ini! Tidak boleh titip absen.",
                    "error",
                )
                return redirect(url_for("index"))

    if status == "Masuk":
        try:
            lat_val = float(lat_str)
            lon_val = float(lon_str)
        except ValueError:
            flash("Lokasi GPS belum terdeteksi! Izinkan akses lokasi (GPS) di browser HP lalu coba lagi.", "error")
            return redirect(url_for("index"))

        valid_lokasi, info_lokasi, pesan_gagal = cek_lokasi_sekolah(lat_val, lon_val)
        if not valid_lokasi:
            flash(pesan_gagal, "error")
            return redirect(url_for("index"))
        lokasi_label = info_lokasi
    else:
        try:
            lat_val = float(lat_str)
            lon_val = float(lon_str)
            _, info_lokasi, _ = cek_lokasi_sekolah(lat_val, lon_val)
            lokasi_label = f"Rumah/Luar ({info_lokasi})"
        except ValueError:
            lokasi_label = "Rumah/Luar Sekolah"

    nama_file_foto = simpan_foto_watermark(
        foto_base64=foto_base64,
        nama=nama,
        status=status,
        waktu_str=waktu_stamp,
        lokasi_str=lokasi_label,
        pose_str=pose or "Verifikasi Live",
    )

    if not nama_file_foto:
        flash("Gagal memproses foto kamera. Silakan ambil foto ulang.", "error")
        return redirect(url_for("index"))

    rows.append([nama, kelas, tanggal, status, jam_masuk, "", lokasi_label, nama_file_foto, pose, device_id])
    tulis_semua_csv(rows)

    pin_baru = ganti_pin_setelah_dipakai(nama)
    flash(
        f"Absen {status} berhasil untuk {nama} pukul {jam_masuk} WIB ({lokasi_label}). "
        f"PIN lama sudah tidak berlaku. PIN baru Anda: {pin_baru}",
        "success",
    )
    resp = make_response(redirect(url_for("index")))
    if device_id:
        resp.set_cookie("ddsv_device_id", device_id, max_age=31536000, samesite="Lax")
    return resp


@app.route("/pulang-siswa", methods=["POST"])
def pulang_siswa():
    nama = request.form.get("nama", "").strip()
    pin_input = request.form.get("pin", "").strip()
    device_id = request.form.get("device_id", "").strip() or request.cookies.get("ddsv_device_id", "").strip()
    lat_str = request.form.get("lat", "").strip()
    lon_str = request.form.get("lon", "").strip()

    if not nama or not pin_input:
        flash("Masukkan PIN pribadimu untuk mencatat jam pulang!", "error")
        return redirect(url_for("index"))

    daftar_siswa, _ = baca_data_excel()
    pins = sinkron_pin_siswa(daftar_siswa)

    if pins.get(nama) != pin_input:
        flash(f"PIN salah untuk {nama}!", "error")
        return redirect(url_for("index"))

    try:
        lat_val = float(lat_str)
        lon_val = float(lon_str)
    except ValueError:
        flash("Aktifkan GPS HP terlebih dahulu sebelum mencatat jam pulang!", "error")
        return redirect(url_for("index"))

    valid_lokasi, info_lokasi, pesan_gagal = cek_lokasi_sekolah(lat_val, lon_val)
    if not valid_lokasi:
        flash(pesan_gagal, "error")
        return redirect(url_for("index"))

    waktu = sekarang_wib()
    tanggal = waktu.strftime("%Y-%m-%d")
    jam_pulang = waktu.strftime("%H:%M:%S")
    rows = baca_semua_csv()

    ketemu = False
    for row in rows:
        if row[0].strip().lower() == nama.lower() and row[2] == tanggal and row[3] == "Masuk":
            if row[9].strip() and device_id and row[9].strip() != device_id:
                flash("Absen pulang mandiri harus dilakukan dari perangkat HP yang sama saat Absen Masuk!", "error")
                return redirect(url_for("index"))
            row[5] = jam_pulang
            ketemu = True
            break

    if not ketemu:
        flash(f"Data absen masuk hari ini untuk {nama} tidak ditemukan!", "error")
        return redirect(url_for("index"))

    tulis_semua_csv(rows)
    pin_baru = ganti_pin_setelah_dipakai(nama)
    flash(
        f"Jam pulang {nama} berhasil dicatat pukul {jam_pulang} WIB dari {info_lokasi}. "
        f"PIN lama sudah tidak berlaku. PIN baru Anda: {pin_baru}",
        "success",
    )
    return redirect(url_for("index"))


# ==============================================================================
# 9. ROUTES: AUTENTIKASI & PANEL SEKRETARIS KELAS
# ==============================================================================
@app.route("/login", methods=["GET", "POST"])
def login():
    if session.get("logged_in"):
        return redirect(url_for("rekap"))

    if request.method == "POST":
        username = request.form.get("username", "").strip().lower()
        password = request.form.get("password", "").strip()

        if username in AKUN_SEKRE and AKUN_SEKRE[username] == password:
            session.permanent = True
            session["logged_in"] = True
            session["username"] = username
            flash("Berhasil masuk ke Panel Sekretaris Kelas.", "success")
            return redirect(url_for("rekap"))

        flash("Username atau password salah!", "error")

    return render_template("login.html", kelas_default=DEFAULT_KELAS)


@app.route("/logout")
def logout():
    session.clear()
    flash("Anda telah keluar dari mode Sekretaris.", "success")
    return redirect(url_for("index"))


@app.route("/pulang-massal", methods=["POST"])
@login_required
def pulang_massal():
    nama_dipilih = [n.strip() for n in request.form.getlist("nama") if n.strip()]
    if not nama_dipilih:
        flash("Centang minimal satu siswa terlebih dahulu!", "error")
        return redirect(url_for("rekap"))

    waktu = sekarang_wib()
    tanggal = waktu.strftime("%Y-%m-%d")
    jam_pulang = waktu.strftime("%H:%M:%S")
    target_set = {n.lower() for n in nama_dipilih}

    rows = baca_semua_csv()
    jumlah_update = 0

    for row in rows:
        if (
            row[0].strip().lower() in target_set
            and row[2] == tanggal
            and row[3] == "Masuk"
            and row[5].strip() in ("", "-")
        ):
            row[5] = jam_pulang
            jumlah_update += 1

    if jumlah_update == 0:
        flash("Tidak ada siswa yang perlu dicatat jam pulangnya.", "error")
        return redirect(url_for("rekap"))

    tulis_semua_csv(rows)
    flash(f"Berhasil mencatat jam pulang ({jam_pulang} WIB) untuk {jumlah_update} siswa!", "success")
    return redirect(url_for("rekap"))


@app.route("/pin-seragam", methods=["POST"])
@login_required
def pin_seragam():
    foto = request.form.get("foto", "").strip()
    siswa = request.form.get("siswa", "").strip()
    if foto and os.path.isfile(os.path.join(BUKTI_DIR, foto)):
        data = {
            "tanggal": sekarang_wib().strftime("%Y-%m-%d"),
            "foto": foto,
            "siswa": siswa,
        }
        with open(SERAGAM_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
        flash(f"Foto {siswa} berhasil dipasang sebagai Contoh Seragam Hari Ini!", "success")
    return redirect(url_for("rekap"))


@app.route("/update-lokasi", methods=["POST"])
@login_required
def update_lokasi():
    cfg = load_lokasi_config()
    target = request.form.get("target", "").strip()
    radius_baru = request.form.get("radius_meter", "").strip()

    if radius_baru.isdigit():
        radius_int = int(radius_baru)
        if 20 <= radius_int <= 500:
            cfg["radius_meter"] = radius_int
        else:
            flash("Radius harus berada pada rentang 20 sampai 500 meter.", "error")
            return redirect(url_for("rekap"))

    if target in ("gedung_a", "gedung_b"):
        try:
            lat_baru = float(request.form.get("lat", ""))
            lon_baru = float(request.form.get("lon", ""))
            if not (-90 <= lat_baru <= 90 and -180 <= lon_baru <= 180):
                raise ValueError
            cfg[target]["lat"] = lat_baru
            cfg[target]["lon"] = lon_baru
            flash(
                f"Titik koordinat {cfg[target]['nama']} berhasil diperbarui ({lat_baru:.6f}, {lon_baru:.6f})!",
                "success",
            )
        except ValueError:
            flash("Gagal membaca koordinat GPS perangkat.", "error")
            return redirect(url_for("rekap"))
    else:
        flash(f"Batas radius sekolah diubah menjadi {cfg['radius_meter']} meter.", "success")

    save_lokasi_config(cfg)
    return redirect(url_for("rekap"))


@app.route("/update-jadwal", methods=["POST"])
@login_required
def update_jadwal():
    cfg = load_jadwal_config()
    hari_key = request.form.get("hari_key", "").strip()
    if hari_key not in ("0", "1", "2", "3", "4"):
        flash("Hari jadwal tidak valid!", "error")
        return redirect(url_for("rekap"))

    lokasi = request.form.get("lokasi", "").strip() or cfg[hari_key]["lokasi"]
    jam = request.form.get("jam", "").strip() or cfg[hari_key]["jam"]
    seragam = request.form.get("seragam", "").strip() or cfg[hari_key]["seragam"]
    catatan = request.form.get("catatan", "").strip()
    piket_raw = request.form.get("piket_text", "").strip()
    pelajaran_raw = request.form.get("pelajaran_text", "").strip()

    piket_list = [p.strip() for p in re.split(r"[,\n]+", piket_raw) if p.strip()]

    pelajaran_list = []
    for line in pelajaran_raw.splitlines():
        line = line.strip()
        if not line:
            continue
        parts = [p.strip() for p in line.split("|")]
        jam_p = parts[0] if len(parts) > 0 else "-"
        mapel_p = parts[1] if len(parts) > 1 else "-"
        guru_p = parts[2] if len(parts) > 2 and parts[2] else "-"

        low_m = mapel_p.lower()
        if "istirahat" in low_m or "ishoma" in low_m:
            tipe_p = "istirahat"
        elif guru_p == "-":
            tipe_p = "kegiatan"
        else:
            tipe_p = "mapel"

        pelajaran_list.append(
            {
                "jam": jam_p,
                "mapel": mapel_p,
                "guru": guru_p,
                "tipe": tipe_p,
            }
        )

    cfg[hari_key]["lokasi"] = lokasi
    cfg[hari_key]["jam"] = jam
    cfg[hari_key]["seragam"] = seragam
    cfg[hari_key]["catatan"] = catatan
    if piket_list:
        cfg[hari_key]["piket"] = piket_list
    if pelajaran_list:
        cfg[hari_key]["pelajaran"] = pelajaran_list

    save_jadwal_config(cfg)
    flash(f"Jadwal & seragam hari {cfg[hari_key]['hari']} berhasil diperbarui ({seragam} • {lokasi})!", "success")
    return redirect(url_for("rekap"))


@app.route("/reset-pin", methods=["POST"])
@login_required
def reset_pin():
    nama = request.form.get("nama", "").strip()
    daftar_siswa, _ = baca_data_excel()
    pins = sinkron_pin_siswa(daftar_siswa)
    if nama in pins:
        pins[nama] = buat_pin_unik(set(pins.values()))
        with open(PIN_FILE, "w", encoding="utf-8") as f:
            json.dump(pins, f, indent=2, ensure_ascii=False)
        flash(f"PIN baru untuk {nama}: {pins[nama]}", "success")
    return redirect(url_for("rekap"))


@app.route("/import-excel", methods=["POST"])
@login_required
def import_excel():
    _, riwayat_excel = baca_data_excel()
    if not riwayat_excel:
        flash("File ABSEN_DEMO.xlsx tidak ditemukan atau kosong.", "error")
        return redirect(url_for("rekap"))

    rows = baca_semua_csv()
    existing_keys = {(r[0].strip().lower(), r[2].strip()) for r in rows}

    ditambahkan = 0
    for item in riwayat_excel:
        key = (item[0].strip().lower(), item[2].strip())
        if key not in existing_keys:
            rows.append(item)
            existing_keys.add(key)
            ditambahkan += 1

    tulis_semua_csv(rows)
    flash(f"Berhasil mengimpor {ditambahkan} catatan riwayat dari Excel.", "success")
    return redirect(url_for("rekap"))


@app.route("/export-excel")
@login_required
def export_excel():
    tahun_param = request.args.get("tahun", "all").strip()
    if tahun_param != "all" and not (len(tahun_param) == 4 and tahun_param.isdigit()):
        tahun_param = "all"

    daftar_siswa, _ = baca_data_excel()
    rows = baca_semua_csv()
    excel_stream = buat_workbook_rekap_profesional(daftar_siswa, rows, filter_tahun=tahun_param)
    kelas_slug = DEFAULT_KELAS.replace(" ", "_")

    if tahun_param == "all":
        detected_years = sorted(
            {r[2].strip()[:4] for r in rows if len(r[2].strip()) >= 4 and r[2].strip()[:4].isdigit()}
        )
        label_file = f"{detected_years[0]}-{detected_years[-1]}" if len(detected_years) >= 2 else "2025-2026"
    else:
        label_file = f"Tahun_{tahun_param}"

    nama_file = f"Rekap_Absensi_{kelas_slug}_{label_file}.xlsx"

    return send_file(
        excel_stream,
        as_attachment=True,
        download_name=nama_file,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/rekap")
@login_required
def rekap():
    bersihkan_foto_lama()
    daftar_siswa, _ = baca_data_excel()
    pins = sinkron_pin_siswa(daftar_siswa)
    rows = baca_semua_csv()
    lokasi_cfg = load_lokasi_config()
    jadwal_cfg = load_jadwal_config()
    now = sekarang_wib()
    tanggal_hari_ini = now.strftime("%Y-%m-%d")
    wd = now.weekday()
    hari_aktif_key = str(wd) if str(wd) in jadwal_cfg else "0"

    belum_pulang = ambil_siswa_belum_pulang(tanggal_hari_ini, daftar_siswa, rows)
    tahun_set = {"2025", "2026"}
    for r in rows:
        if len(r[2].strip()) >= 4 and r[2].strip()[:4].isdigit():
            tahun_set.add(r[2].strip()[:4])
    tahun_tersedia = sorted(tahun_set)

    masuk = izin = sakit = alpha = 0
    data_tampil = []

    urutan_siswa = {nama.strip().lower(): idx for idx, nama in enumerate(daftar_siswa)}
    rows_urut_nama = sorted(
        rows,
        key=lambda r: (urutan_siswa.get(r[0].strip().lower(), 9999), r[0].strip().lower()),
    )
    rows_tampil = sorted(rows_urut_nama, key=lambda r: r[2].strip(), reverse=True)

    for row in rows_tampil:
        if row[3] == "Masuk":
            masuk += 1
        elif row[3] == "Izin":
            izin += 1
        elif row[3] == "Sakit":
            sakit += 1
        elif row[3] == "Alpha":
            alpha += 1

        foto_ada = bool(row[7] and os.path.isfile(os.path.join(BUKTI_DIR, row[7])))
        data_tampil.append(
            {
                "nama": row[0],
                "kelas": row[1],
                "tanggal": row[2],
                "status": row[3],
                "jam_masuk": row[4],
                "jam_pulang": row[5],
                "lokasi": row[6] or "-",
                "foto": row[7] if foto_ada else "",
                "pose": row[8] or "-",
            }
        )

    return render_template(
        "rekap.html",
        data=data_tampil,
        total=len(data_tampil),
        masuk=masuk,
        izin=izin,
        sakit=sakit,
        alpha=alpha,
        belum_pulang=belum_pulang,
        pins=pins,
        daftar_siswa=daftar_siswa,
        lokasi_cfg=lokasi_cfg,
        jadwal_cfg=jadwal_cfg,
        jadwal_json=json.dumps(jadwal_cfg, ensure_ascii=False),
        hari_aktif_key=hari_aktif_key,
        tahun_tersedia=tahun_tersedia,
        kelas_default=DEFAULT_KELAS,
    )


sinkron_excel_ke_csv()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=False)