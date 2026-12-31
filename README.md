# HematUwang
# HematKu Pro — Panduan Pengecekan, Google Sheets Sync & Deploy

Folder proyek siap deploy ini berada di `c:\laragon\www\hematku-pro\` (file asli Anda `hematku_pro_pencatat_keuangan_anti_boros.html` tetap aman dan tidak diubah).

JANGAN LUPA KLO DAH MASUK WEBSITENYA RESET TERLEBIH DAHULU BARU KONFIGURASIKAN KE GOOGLE SHEET KALIAN MASING-MASING. #ADIOS

## 1. Struktur File Proyek

| File / Folder | Fungsi |
| :--- | :--- |
| `index.html` | Aplikasi utama HematKu Pro (sudah mencakup perbaikan bug, PWA, Google Sheets Sync, dan opsi Kunci PIN lokal). |
| `manifest.json` | Konfigurasi PWA agar bisa di-install ke layar utama HP (Android/iOS) dalam mode fullscreen. |
| `sw.js` | Service Worker agar aplikasi bisa dibuka saat offline (tidak men-cache endpoint Google Apps Script). |
| `icons/icon-192.png`, `icons/icon-512.png`, `icons/icon.svg` | Ikon aplikasi untuk Home Screen & tab browser. |
| `google-apps-script/Code.gs` | Kode backend pribadi untuk dipasang di Google Sheets Anda (tidak dijalankan di browser, hanya disalin ke Google Apps Script). |


## 2. Cara Test Lokal di Laragon

1. Pastikan Laragon berjalan.
2. Buka di browser: `http://localhost/hematku-pro/`
3. Cek beberapa hal berikut:
   - **Perbaikan Edit Pemasukan 1 Pos**: Catat pemasukan -> pilih *Masuk 1 Pos Saja* -> simpan -> buka Riwayat -> klik Edit -> pastikan mode tetap di *Masuk 1 Pos Saja*.
   - **Perbaikan Hapus Pos**: Buka *Bagi Dana* -> hapus salah satu pos -> akan muncul modal memilih pos pengganti agar saldo tetap 100% cocok dengan Total Saldo Bersih.
   - **Urutan Tanggal**: Coba catat transaksi dengan tanggal mundur (misal 5 hari lalu) -> pastikan posisinya di Riwayat urut kronologis berdasarkan tanggal.
   - **PWA**: Buka DevTools (`F12`) -> tab **Application** -> cek **Manifest** dan **Service Workers** (harus muncul *activated and is running*).

## 3. Cara Setup Integrasi Google Sheets (Langkah yang Perlu Anda Lakukan)

1. Buka [Google Sheets](https://sheets.google.com) dan buat spreadsheet baru (misal beri nama: **`HematKu Pro Database`**).
2. Di menu atas, klik **Ekstensi (Extensions)** -> **Apps Script**.
3. Hapus seluruh isi editor bawaan (`function myFunction() {}`), lalu salin & tempel seluruh isi file `google-apps-script/Code.gs`.
4. **WAJIB**: Ubah baris `SECRET_TOKEN` dengan password/token rahasia pilihan Anda (minimal 12 karakter kombinasi huruf & angka), contoh:
   javascript
   const SECRET_TOKEN = 'RahasiaDompetKu_9821_Aman';
5. Tekan **Ctrl + S** untuk menyimpan.
6. Klik tombol **Terapkan (Deploy)** -> **Deployment baru (New deployment)**:
   - Klik ikon roda gigi di samping *Pilih jenis* -> pilih **Aplikasi web (Web app)**.
   - **Deskripsi**: `HematKu Pro Sync v1`
   - **Jalankan sebagai (Execute as)**: **Saya (Me)**
   - **Yang memiliki akses (Who has access)**: **Siapa saja (Anyone)** *(aman karena setiap request wajib mencocokkan `SECRET_TOKEN` di body POST)*.
7. Klik **Terapkan (Deploy)** -> klik **Izinkan akses (Authorize access)** -> pilih akun Google Anda -> jika muncul peringatan *"Google hasn't verified this app"*, klik **Advanced (Lanjutan)** -> **Go to ... (unsafe)** -> **Allow**.
8. Salin **URL Aplikasi Web** yang muncul (format: `https://script.google.com/macros/s/...../exec`).
9. Buka aplikasi **HematKu Pro** -> tab **Riwayat & Sync** -> scroll ke kotak **Sinkronisasi Google Sheets**:
   - Tempel **URL Web App** dan masukkan **Secret Token** yang sama.
   - Klik **Simpan & Test** -> pastikan muncul toast hijau *"Terhubung ke HematKu Pro Database!"*.
   - Klik **Kirim ke Sheets** -> buka kembali tab Google Sheets Anda, maka otomatis akan terbuat sheet **`Ringkasan`**, **`Transaksi`**, **`Pos_Kantong`**, **`Transfer_Pos`**, dan **`Wishlist`**.

> **Catatan Keamanan:** URL & Token hanya disimpan di `localStorage` perangkat Anda dan **tidak pernah ditulis** ke dalam file `index.html` maupun file Backup JSON.


## 4. Cara Install ke HP (PWA)

* **Android (Chrome):** Buka URL GitHub Pages -> klik tombol **"Install"** yang muncul di banner atas aplikasi (atau menu titik tiga Chrome -> *Add to Home screen / Install app*).
* **iPhone / iOS (Safari):** Buka URL GitHub Pages di Safari -> tekan tombol **Share** (ikon kotak dengan panah ke atas) -> pilih **Add to Home Screen**.
* Setelah terpasang di HP, buka tab **Riwayat & Sync** -> masukkan **URL Web App** & **Secret Token** yang sama -> klik **Tarik dari Sheets** untuk memuat data dari laptop Anda!
