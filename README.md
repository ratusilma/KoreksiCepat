# KoreksiCepat

Aplikasi web responsif *mobile-first* berbahasa Indonesia untuk memeriksa lembar jawaban ujian kertas (30 soal: **25 Pilihan Ganda + 5 Esai**) menggunakan **Gemini Vision API** dan database **Google Sheets** (melalui Google Apps Script).

## Fitur Utama

1. **Tab "Atur Kunci"**
   - Input Nama Ujian, Kelas, Bobot PG (default 70%), dan Bobot Esai (default 30%) dengan penyeimbang otomatis ke 100%.
   - Grid interaktif 25 soal Pilihan Ganda (nomor 1–25) dengan tombol pilihan **A, B, C, D, E**.
   - Form 5 soal Esai (nomor 26–30): Kata Kunci/Jawaban Benar dan Poin Maksimal (default 20 poin per soal, total 100).
   - Penyimpanan draf otomatis di browser & tombol **Simpan Kunci ke Sheets** (`POST` dengan `action: "simpan_kunci"`).

2. **Tab "Scan Ujian"**
   - Pilih ujian tersimpan (`GET ?action=get_kunci`).
   - Input Nama Siswa (opsional, dapat terbaca otomatis oleh AI dari foto).
   - Dukungan kamera HP langsung (`accept="image/*" capture="environment"`) dan galeri/file untuk **banyak foto sekaligus tanpa batas** dalam satu berkas ujian siswa (mendukung JPG, PNG, WEBP, dan HEIC/HEIF).
   - Kompresi foto otomatis di browser sebelum dikirim ke Gemini API (`gemini-3.5-flash-lite` atau `gemini-flash-latest`).
   - **Halaman Verifikasi (Human-in-the-Loop)**:
     - Ringkasan skor PG & grid 25 nomor benar/salah (ketuk nomor untuk koreksi manual bila AI salah membaca).
     - Daftar 5 soal esai dengan transkripsi tulisan siswa, alasan AI, dan input skor manual (+/- stepper) yang bisa diubah guru sebelum disimpan.
     - Kalkulasi **Nilai Akhir** otomatis *real-time*.
   - Tombol **Simpan Nilai ke Rekap** (`POST` dengan `action: "simpan_nilai"`).

3. **Tab "Rekap Nilai"**
   - Tabel rekap siswa (`GET ?action=get_rekap`) dengan kolom: Nama Siswa, Kelas, Ujian, PG, Esai, Nilai Akhir.
   - Ringkasan statistik (Total Siswa, Rata-rata, Tertinggi, Terendah), pencarian, dan filter Kelas/Ujian.
   - Tombol **Export CSV** (format UTF-8 BOM, rapi saat dibuka di Microsoft Excel & Google Sheets).

4. **Pengaturan (ikon gear di pojok kanan atas)**
   - Simpan **Google Apps Script Web App URL**, **Gemini API Key**, dan pilihan model Gemini di `localStorage` browser.
   - Dilengkapi tombol **Tes Koneksi** dan panduan salin kode `Code.gs` langsung dari aplikasi.

## Cara Setup

### 1. Siapkan Google Sheets & Apps Script
1. Buat Google Spreadsheet baru di Google Drive.
2. Buka menu **Extensions → Apps Script**.
3. Hapus kode default, salin isi file [Code.gs](google-apps-script/Code.gs), tempel, lalu klik **Save**.
4. Klik **Deploy → New deployment**, pilih jenis **Web app**.
5. Atur **Execute as**: `Me` dan **Who has access**: `Anyone`.
6. Klik **Deploy**, berikan izin akses, lalu salin **Web app URL** (`https://script.google.com/macros/s/.../exec`).

### 2. Dapatkan Gemini API Key
1. Buka Google AI Studio dan buat API Key.
2. Tempel API Key pada menu **Pengaturan** (ikon gear) di KoreksiCepat.

### 3. Jalankan Aplikasi
Karena menggunakan HTML, CSS, dan JavaScript murni (tanpa proses build):
- Anda bisa langsung membuka `index.html` di browser, atau menjalankannya melalui server lokal:
  ```bash
  python3 -m http.server 8080
  ```
  lalu buka `http://localhost:8080`.
- Untuk akses dari HP (agar kamera langsung berfungsi mulus di browser seluler), unggah folder ini ke hosting statis HTTPS seperti GitHub Pages, Netlify, atau Vercel.

## Struktur File
- `index.html` — Struktur halaman, 3 tab navigasi, modal pengaturan, modal panduan Apps Script, dan lightbox foto.
- `styles.css` — Desain responsif *mobile-first* (navigasi bawah di HP, navigasi atas di desktop).
- `app.js` — Logika aplikasi, integrasi Gemini Vision API, verifikasi real-time, koneksi Google Apps Script, dan export CSV.
- `google-apps-script/Code.gs` — Kode backend siap tempel untuk Google Sheets.

