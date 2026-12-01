# Tanda Terima Permintaan dan Pemeriksaan Berkas

Aplikasi web berbasis spreadsheet dan formulir interaktif untuk pencatatan **Tanda Terima Permintaan dan Pemeriksaan Berkas** pada **BPR Modern Expres Cabang Luwuk**, dilengkapi tanda tangan digital langsung di layar serta sinkronisasi otomatis ke **Google Sheets** dan **Google Drive**.

---

## Struktur Folder Proyek

```text
tanda-terima-bpr-luwuk/
├── index.html      # Halaman utama aplikasi (HTML)
├── README.md       # Dokumentasi & panduan penggunaan proyek
├── css/
│   └── style.css   # Styling tampilan tabel, canvas tanda tangan, & cetak A4
└── js/
    └── app.js      # Logika form, spreadsheet, tanda tangan, & auto-sync Google Drive/Sheets
```

---

## Fitur Utama
- **Tampilan Sheet & Form Responsif:** Mendukung pengisian langsung di tabel spreadsheet maupun melalui form khusus yang nyaman digunakan di komputer maupun ponsel Android.
- **Tanda Tangan Digital (Canvas Pad):** Mendukung goresan tanda tangan langsung untuk pihak yang menyerahkan dan menerima berkas (saat diterima maupun dikembalikan).
- **Entri Tanpa Batas & Pencarian Cepat:** Baris kosong otomatis bertambah seiring pengisian data dan dilengkapi fitur pencarian dokumen/nama secara instan.
- **Auto-Sync Google Sheets & Backup Google Drive:** Terhubung ke Google Apps Script Web App maupun Google OAuth 2.0 sehingga data dapat diakses dan disinkronkan lintas perangkat.
- **Ekspor & Cetak:** Mendukung ekspor ke format Excel (`.xlsx`), cadangan `JSON`, serta tata letak cetak lanskap (`A4 Landscape`) yang rapi.

---

## Cara Menggunakan & Hosting di GitHub Pages
1. Simpan keempat file sesuai struktur folder di atas (`index.html`, `README.md`, `css/style.css`, dan `js/app.js`).
2. Buat repository **Public** di GitHub, lalu unggah seluruh folder dan file tersebut (atau kompres menjadi `.zip` untuk arsip lokal, lalu ekstrak sebelum diunggah ke GitHub karena GitHub Pages membaca file langsung dari struktur repository).
3. Buka **Settings → Pages** di repository GitHub Anda, pilih branch **`main`** dan folder **`/ (root)`**, lalu klik **Save**.
4. Buka tautan GitHub Pages di browser laptop atau HP Android, lalu klik **Drive & Sheet** untuk menempelkan **Google Apps Script Web App URL** (`/exec`).