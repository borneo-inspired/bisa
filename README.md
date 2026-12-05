# Portal Pelatih SSB

Website untuk pelatih sepak bola: login member (nomor HP + PIN), pendaftaran pemain baru dengan verifikasi pelatih, daftar pemain, status iuran per bulan, dan pengingat pembayaran lewat WhatsApp.

## Aturan "satu pemain, satu klub"

- Saat mendaftar, pemain wajib memilih status klub sebelumnya dan mencentang pernyataan.
- Jika memilih **masih terdaftar di klub lain atau di sistem PSSI**, pendaftaran **langsung ditolak** dan tercatat di sheet `Pemain` dengan status `ditolak`.
- Jika **pernah** di klub lain dan sudah keluar resmi, pendaftaran masuk antrean `menunggu`. Pelatih diminta mengecek surat keluar atau mutasi.
- Nama yang sama dengan nomor HP atau tanggal lahir yang sama ditolak sebagai pendaftaran ganda.
- Semua pendaftaran baru baru aktif setelah pelatih menekan **Setujui**.

Catatan: data PSSI dan klub lain tidak terbuka untuk umum, jadi pengecekan ke sistem PSSI dilakukan manual oleh pelatih. Website ini mencatat pernyataan pemain sebagai bukti.

## Cara memasang (sekitar 10 menit)

1. Buat Google Sheet baru, misalnya **Data SSB**.
2. Di Sheet: **Ekstensi → Apps Script**. Hapus isi `Code.gs`, lalu tempel isi file [`apps-script/Code.gs`](apps-script/Code.gs).
3. Ganti `PIN_PELATIH_AWAL` di baris atas (6 angka, jangan pakai contoh).
4. Pilih fungsi `setup` di toolbar, klik **Run**, lalu izinkan akses. Sheet `Pemain`, `Bayar`, `Terkirim`, dan `Pengaturan` akan terbentuk, berisi 29 pemain awal.
5. **Deploy → New deployment → Web app**
   - Execute as: **Me**
   - Who has access: **Anyone**
   Salin URL yang berakhiran `/exec`.
6. Buka `index.html`, cari `const API_URL = 'TEMPEL_URL_WEB_APP_DI_SINI';`, ganti dengan URL tadi, lalu commit.
7. Aktifkan GitHub Pages: **Settings → Pages → Deploy from a branch → main / (root)**.

Website: https://jauharisaputra.github.io/sepakbola/

Jika `Code.gs` diubah, lakukan **Deploy → Manage deployments → Edit → New version** agar perubahan aktif di URL yang sama.

## Cara pakai

- **Pemain lama (29 pemain awal):** buka tab *Masuk*, isi nomor HP, lalu buat PIN 6 angka saat pertama kali. Saudara dengan nomor yang sama (misalnya Raja & Zakir) masuk dalam satu akun keluarga.
- **Pemain baru:** tab *Daftar baru*, lalu tunggu persetujuan pelatih.
- **Pelatih:** tab *Pelatih*, masuk dengan PIN pelatih. Di sana pelatih bisa memverifikasi pendaftaran, menandai lunas, mengirim pengingat WhatsApp, menambah atau mengubah pemain, mereset PIN member, dan mengubah pengaturan.

## Keamanan

- PIN disimpan sebagai hash (SHA-256 + salt), bukan angka asli.
- Lima kali PIN salah akan mengunci percobaan selama 15 menit.
- Sesi login berlaku 6 jam.
- Jangan bagikan link Google Sheet ke member. Mereka cukup memakai website.
