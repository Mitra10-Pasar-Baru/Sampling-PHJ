# Sampling Price Tag PHJ – Mitra10 Pasar Baru

Tampilan aplikasi sampling price tag PHJ (perubahan harga jual).

- Aplikasi: https://mitra10-pasar-baru.github.io/Sampling-PHJ/
- Data dan foto tersimpan di Google Sheet/Drive milik Store Manager melalui Google Apps Script (`API_URL` di `index.html`).
- Masuk memakai nama, peran (TL Commercial / MOD / Store Manager) dan PIN.

## Tanda stok 0 otomatis
Di tab **Data tarikan**, upload laporan "Stock Qty and Value" (semua kategori, tanggal hari ini). Item PHJ minggu ini yang stoknya 0 atau tidak tercantum di laporan ditandai "Tidak ada stok" atas nama `Otomatis (stok sistem)`. Item yang sudah dicek petugas tidak diubah, stok minus tidak ditandai, dan laporan yang tidak lengkap ditolak. Panel ini baru muncul setelah `Kode.gs` versi terbaru dipasang di Apps Script.

## Isi repo
- `index.html`, ikon, `manifest.webmanifest`, `sw.js`: tampilan aplikasi (GitHub Pages). `sw.js` menyimpan tampilan di HP supaya cepat dibuka dan tetap terbuka saat sinyal lemah.
- `apps-script/`: salinan kode server Google Apps Script (`Kode.gs`, `Index.html` versi Apps Script, `appsscript.json`). Kode yang berjalan tetap yang ada di editor Apps Script; folder ini cadangan dan acuan perubahan. Setelah mengubah kode di sini, tempel ke editor lalu **Terapkan → Kelola deployment → Versi baru**.

Repo ini tidak berisi data atau PIN (PIN disimpan di sheet Settings).
