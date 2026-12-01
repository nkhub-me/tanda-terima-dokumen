# Tanda Terima Permintaan dan Pemeriksaan Berkas

Aplikasi web berbasis spreadsheet dan formulir interaktif untuk pencatatan **Tanda Terima Permintaan dan Pemeriksaan Berkas**, dilengkapi tanda tangan digital langsung di layar serta sinkronisasi otomatis ke **Google Sheets**.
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
