# Sampling Price Tag PHJ – Mitra10 Pasar Baru

Tampilan aplikasi sampling price tag PHJ (perubahan harga jual).

- Aplikasi: https://mitra10-pasar-baru.github.io/Sampling-PHJ/
- Data dan foto tersimpan di Google Sheet/Drive milik Store Manager melalui Google Apps Script (`API_URL` di `index.html`).
- Masuk memakai nama, peran (TL Commercial / MOD / Store Manager) dan PIN.

## Isi repo
- `index.html`, ikon, `manifest.webmanifest`, `sw.js`: tampilan aplikasi (GitHub Pages). `sw.js` menyimpan tampilan di HP supaya cepat dibuka dan tetap terbuka saat sinyal lemah.
- `apps-script/`: salinan kode server Google Apps Script (`Kode.gs`, `Index.html` versi Apps Script, `appsscript.json`). Kode yang berjalan tetap yang ada di editor Apps Script; folder ini cadangan dan acuan perubahan. Setelah mengubah kode di sini, tempel ke editor lalu **Terapkan → Kelola deployment → Versi baru**.

Repo ini tidak berisi data atau PIN (PIN disimpan di sheet Settings).
