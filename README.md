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

Pemasangan baru portal sepak bola: jalankan `setup()` sekali dari editor. PIN pelatih dibuat acak dan tampil di Log eksekusi. Nama, nomor HP, dan PIN tidak ditulis di kode; data pemain diisi lewat dasbor pelatih atau langsung di Google Sheet.

### PIN member

- Pelatih menekan **Buat kode**, lalu **Kirim kode** di daftar pemain. Orang tua membuka link di WhatsApp, mengisi nomor HP, dan membuat PIN.
- Satu kode untuk satu nomor HP (saudara ikut), berlaku 7 hari, sekali pakai.
- **Reset PIN** berlaku untuk semua pemain di nomor yang sama. Setelah itu kirim kode baru.

### Foto, name tag, tim, dan sertifikat

- **Foto:** opsional saat daftar; keluarga dan pelatih bisa menambah atau menggantinya nanti. Diperkecil di HP, disimpan di tab `Gambar` pada Google Sheet yang privat, tanpa link publik.
- **Name tag:** 5,4 x 8,6 cm dengan kode QR acak. Hasil scan tanpa login hanya memuat terdaftar atau tidak, nama depan, inisial, dan nama SSB. **Ganti kode QR** membuat name tag lama tidak berlaku.
- **Tim:** head coach, medis, dan official per tim.
- **Sertifikat:** hanya PIN pelatih yang bisa menerbitkan, setelah pemain tercatat bermain minimal 11 kali dalam satu turnamen (`MIN_MAIN`). Aturan diperiksa di `Code.gs`.
- Tab dan kolom Sheet yang baru dibuat otomatis. `setup()` tidak perlu dijalankan lagi dan tidak ada izin Google baru.

## GitHub Pages

Repo harus **Public** (paket gratis), lalu **Settings → Pages → Deploy from a branch → main / (root)**.
Alamat: https://borneo-inspired.github.io/bisa/
