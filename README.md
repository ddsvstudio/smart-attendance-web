# Smart Attendance Web App (PWA)

Aplikasi absensi siswa berbasis web yang dibangun menggunakan **Python Flask**. Mendukung tampilan **Dark/Light Mode**, instalasi di perangkat layaknya aplikasi (**PWA**), validasi lokasi GPS, tantangan pose selfie anti-titip absen, upload bukti kehadiran dengan watermark otomatis, serta rekap laporan ke **CSV & Excel (`.xlsx`)** multi-sheet berformula.

> *Catatan: Repository ini merupakan versi demo/umum menggunakan data fiktif. Versi produksi telah diimplementasikan dan aktif digunakan di lingkungan kelas.*

## 📸 Preview Aplikasi

> *Tampilan gambar otomatis menyesuaikan tema **Dark / Light Mode** GitHub kamu.*

### 1. Halaman Absensi & Jadwal Siswa

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/home-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="assets/home-light.png">
  <img alt="Halaman Absensi dan Jadwal Siswa" src="assets/home-light.png" width="100%">
</picture>

### 2. Halaman Login Sekretaris

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/login-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="assets/login-light.png">
  <img alt="Halaman Login Sekretaris" src="assets/login-light.png" width="100%">
</picture>

### 3. Panel Sekretaris & Rekap Absensi

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/rekap-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="assets/rekap-light.png">
  <img alt="Panel Sekretaris dan Rekap Absensi" src="assets/rekap-light.png" width="100%">
</picture>

## ✨ Fitur Utama
- **Autentikasi Siswa dengan PIN Sekali Pakai** — PIN 4-digit otomatis dirotasi setelah digunakan (`pin_siswa.example.json`)
- **Proteksi Anti-Titip Absen** — validasi *device ID* harian + tantangan pose selfie acak
- **Validasi Lokasi GPS (Haversine)** — pengecekan radius otomatis terhadap titik gedung sekolah (`lokasi_sekolah.example.json`)
- **Upload Bukti Absen & Watermark Otomatis** — pemrosesan dan kompresi foto dengan **Pillow** + auto-hapus foto lama (retensi 7 hari)
- **Progressive Web App (PWA)** — dilengkapi `manifest.json` dan Service Worker (`sw.js`) agar bisa di-install di layar utama HP
- **Dark & Light Mode** — pengaturan tema tersimpan otomatis (`theme.css` & `theme.js`)
- **Panel Sekretaris & Rekap Lengkap** — pulang massal, manajemen jadwal & seragam harian, kalibrasi koordinat GPS, reset PIN, serta export laporan **Excel (`.xlsx`)** multi-sheet dengan rumus otomatis menggunakan **OpenPyXL**

## 🛠️ Tech Stack
- **Backend:** Python, Flask, Gunicorn
- **Frontend:** HTML (Jinja2), Tailwind CSS, Vanilla JavaScript
- **Data & Media:** OpenPyXL, Pillow (PIL), CSV & JSON
- **PWA:** Web App Manifest & Service Worker

## 📂 Struktur Proyek
```text
smart-attendance-web/
├── static/
│   ├── bukti_absen/
│   │   └── .gitkeep
│   ├── foto-kelas.jpeg
│   ├── icon-192.png
│   ├── icon-512.png
│   ├── manifest.json
│   ├── sw.js
│   ├── theme.css
│   └── theme.js
├── templates/
│   ├── index.html
│   ├── login.html
│   └── rekap.html
├── app.py
├── jadwal_kelas.example.json
├── lokasi_sekolah.example.json
├── pin_siswa.example.json
├── requirements.txt
├── .gitignore
└── README.md
```

## 🚀 Cara Menjalankan di Lokal

1. **Clone repository:**
   ```bash
   git clone https://github.com/ddsv-studio/smart-attendance-web.git
   cd smart-attendance-web
   ```

2. **Buat dan aktifkan virtual environment:**
   ```bash
   python -m venv venv
   # Windows:
   venv\Scripts\activate
   # Linux / macOS:
   source venv/bin/activate
   ```

3. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

4. **Siapkan file konfigurasi contoh:**
   Salin ketiga file berikut dan hapus akhiran `.example`:
   - `jadwal_kelas.example.json` → `jadwal_kelas.json`
   - `lokasi_sekolah.example.json` → `lokasi_sekolah.json`
   - `pin_siswa.example.json` → `pin_siswa.json`

   *(Jika file `ABSEN_DEMO.xlsx` tidak tersedia, daftar siswa otomatis dibaca dari `pin_siswa.json`.)*

5. **Jalankan aplikasi:**
   ```bash
   python app.py
   ```
   Akses di browser melalui `http://localhost:5000`.
   - **Login Panel Sekretaris (Demo):** username `sekre` / password `demo1234` *(untuk produksi, wajib ubah lewat environment variable `ABSENSI_PASSWORD_SEKRE`, `ABSENSI_PASSWORD_WAKIL_SEKRE`, dan `ABSENSI_SECRET_KEY`)*.
   - Untuk deployment produksi, jalankan menggunakan **Gunicorn**.

## 📄 Catatan Keamanan
Repository ini tidak menyertakan data pribadi siswa, PIN asli, foto bukti kehadiran, file Excel produksi, maupun koordinat lokasi asli. Seluruh file sensitif dikecualikan melalui `.gitignore`.

---

Developed by **[DDSV Studio](https://github.com/ddsv-studio)**
