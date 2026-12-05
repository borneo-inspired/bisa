# Borneo Inspire

Satu repo untuk dua layanan Borneo Inspire, dengan halaman depan berisi dua kartu pilihan.

| Alamat | Isi |
|---|---|
| `/` (`index.html`) | Halaman depan: pilih Sepak Bola atau Air & Sawit |
| `/sepakbola/` | Portal Borneo Inspire Soccer Academy: login pemain, daftar pemain baru, dasbor pelatih, pengingat iuran WhatsApp |
| `/air/` | Borneo Inspired: konsultasi air bersih, sanitasi, produk & instalasi, layanan kebun sawit |
| `/air/admin.html` | Admin booking & penawaran air/sawit |

## Backend

Kedua website memakai Google Sheet + Apps Script masing-masing:

- **Sepak bola:** `Code.gs` di folder utama repo ini. URL Web App diisi di `sepakbola/index.html` (`API_URL`).
- **Air & sawit:** kode Apps Script ada di repo `jauharisaputra/borneo_inspired` (`apps-script/Code.gs`). URL Web App diisi di `air/js/config.js`.

Jika `Code.gs` diubah, buat versi baru di Apps Script: **Terapkan → Kelola deployment → Edit → Versi baru**.

## GitHub Pages

Repo harus **Public** (paket gratis), lalu **Settings → Pages → Deploy from a branch → main / (root)**.
Alamat: https://borneo-inspired.github.io/bisa/
