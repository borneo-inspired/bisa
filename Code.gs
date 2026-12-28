/**
 * Portal Pelatih SSB — backend Google Apps Script + Google Sheet
 * Cara pasang: lihat README.md di repo.
 *
 * Pasang baru: jalankan setup() sekali dari editor Apps Script. PIN pelatih dibuat acak dan
 * tampil di Log eksekusi. Lalu Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
 * Perbarui: tempel kode ini, lalu Deploy > Manage deployments > Edit > New version. setup() tidak perlu dijalankan lagi.
 *
 * Jangan tulis nama, nomor HP, atau PIN di file ini. Data pemain hanya disimpan di Google Sheet.
 */
/* PIN developer (pembuat website), terpisah dari PIN pelatih. Isi sementara, jalankan pasangPinDeveloper(), lalu kosongkan lagi. */
const PIN_DEVELOPER = '';
const TZ = 'Asia/Jakarta';
const KODE_HARI = 7; // masa berlaku kode aktivasi
const FITUR = 2; // dibaca halaman web untuk tahu fitur apa yang sudah ada di server
const MIN_MAIN = 11; // syarat sertifikat: jumlah pertandingan dalam satu turnamen
const PERAN = ['Head Coach', 'Medis', 'Official'];
const MAX_GAMBAR = 180000, POTONG = 45000; // satu sel Sheet paling banyak 50.000 huruf, jadi gambar dibagi beberapa sel

const HEAD = {
  Pemain: ['id', 'nama', 'hp', 'tgl_lahir', 'posisi', 'pin_hash', 'status', 'klub_lain', 'pernyataan', 'tgl_daftar', 'catatan',
    'tempat_lahir', 'nik', 'tahun_gabung', 'surat_keluar', 'kode_tag', 'tim', 'foto'],
  Bayar: ['bulan', 'id', 'tgl'],
  Terkirim: ['bulan', 'hp', 'tgl'],
  Pengaturan: ['kunci', 'nilai'],
  Tim: ['id', 'nama', 'kategori'],
  Staf: ['id', 'tim', 'peran', 'nama'],
  Turnamen: ['id', 'nama', 'tahun'],
  Pertandingan: ['id', 'turnamen', 'tgl', 'lawan', 'ket', 'pemain'],
  Sertifikat: ['id', 'nomor', 'pemain', 'nama', 'turnamen', 'nama_turnamen', 'jumlah', 'tgl', 'pelatih', 'ttd', 'status'],
  Gambar: ['id', 'tgl', 'd1', 'd2', 'd3', 'd4']
};

const CFG0 = {
  ssb: 'Sekolah Sepak Bola',
  coach: '',
  coach_hp: '',
  fee: 100000,
  due: 10,
  tpl: 'Halo Bapak/Ibu, kami mengingatkan iuran latihan {tim} atas nama {nama} untuk bulan {bulan} sebesar {iuran}, jatuh tempo tanggal {tempo}. Pembayaran dapat diserahkan kepada {pelatih}. Jika sudah membayar, mohon abaikan pesan ini. Terima kasih.'
};

/* ---------- utilitas ---------- */
function ss() { return SpreadsheetApp.getActiveSpreadsheet(); }
function today() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function dig(p) { let d = String(p || '').replace(/\D/g, ''); if (d.charAt(0) === '0') d = '62' + d.slice(1); return d; }
function norm(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]/g, ''); }
function str(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v == null ? '' : v); }
function props() { return PropertiesService.getScriptProperties(); }
function hash(pin) {
  const salt = props().getProperty('SALT');
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pin));
}
function okPin(pin) { if (!/^\d{6}$/.test(String(pin || ''))) throw new Error('PIN harus 6 angka.'); }

function lembar(name) { // tab baru dibuat sendiri saat pertama dipakai
  let sh = ss().getSheetByName(name);
  if (!sh) {
    sh = ss().insertSheet(name);
    sh.getRange('A:Z').setNumberFormat('@');
    sh.appendRow(HEAD[name]); sh.setFrozenRows(1);
  }
  return sh;
}
function tab(name) {
  const sh = lembar(name);
  const v = sh.getDataRange().getValues();
  const h = v.shift().map(String);
  return { sh: sh, h: h, list: v.map(function (r, i) {
    const o = { _r: i + 2 };
    h.forEach(function (k, j) { o[k] = str(r[j]); });
    if (o.bulan) o.bulan = o.bulan.slice(0, 7); // Sheets kadang mengubah "2026-12" jadi tanggal
    return o;
  }) };
}
/* tulis sebagai teks agar Sheets tidak mengubah "2026-12" jadi tanggal atau "+62..." jadi rumus */
function writeRow(t, r, o) {
  t.sh.getRange(r, 1, 1, t.h.length).setNumberFormat('@')
    .setValues([t.h.map(function (k) { return o[k] == null ? '' : String(o[k]); })]);
}
function add(name, o) { const t = tab(name); writeRow(t, t.sh.getLastRow() + 1, o); }
function setRow(t, o) { writeRow(t, o._r, o); }
function delRows(t, list) { list.map(function (o) { return o._r; }).sort(function (a, b) { return b - a; }).forEach(function (r) { t.sh.deleteRow(r); }); }

function cfg() {
  const c = {};
  tab('Pengaturan').list.forEach(function (r) { c[r.kunci] = r.nilai; });
  Object.keys(CFG0).forEach(function (k) { if (c[k] == null || c[k] === '') c[k] = String(CFG0[k]); });
  c.fee = Number(c.fee) || 0; c.due = Number(c.due) || 10;
  return c;
}
function maskNik(n) { n = String(n || ''); return n.length === 16 ? n.slice(0, 4) + '********' + n.slice(12) : ''; }
function pub(p, admin) {
  const o = { id: p.id, nama: p.nama, hp: p.hp, tgl_lahir: p.tgl_lahir, posisi: p.posisi, status: p.status,
    klub_lain: p.klub_lain, pernyataan: p.pernyataan, tgl_daftar: p.tgl_daftar, catatan: p.catatan, punya_pin: !!p.pin_hash,
    tempat_lahir: p.tempat_lahir || '', tahun_gabung: p.tahun_gabung || '', surat_keluar: p.surat_keluar || '',
    nik_mask: maskNik(p.nik), punya_nik: !!p.nik,
    kode_tag: p.status === 'aktif' ? p.kode_tag || '' : '', tim: p.tim || '', foto: p.foto || '' };
  if (admin) o.nik = p.nik || '';
  return o;
}

/* ---------- NIK: 16 angka, tanggal lahir di digit 7-12 (perempuan +40 pada tanggal) ---------- */
function cekNik(nik, lahir) {
  nik = String(nik || '').replace(/\D/g, '');
  if (!/^\d{16}$/.test(nik)) throw new Error('NIK harus 16 angka.');
  let dd = Number(nik.substr(6, 2)); const mm = Number(nik.substr(8, 2)), yy = nik.substr(10, 2);
  if (dd > 40) dd -= 40;
  if (dd < 1 || dd > 31 || mm < 1 || mm > 12) throw new Error('NIK tidak valid: bagian tanggal lahir di NIK tidak benar.');
  const m = String(lahir || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m && (Number(m[3]) !== dd || Number(m[2]) !== mm || m[1].slice(2) !== yy))
    throw new Error('NIK tidak cocok dengan tanggal lahir. Periksa kembali NIK di Kartu Keluarga.');
  return nik;
}
function nikDipakai(list, nik, kecualiId) {
  return nik && list.find(function (p) { return p.nik === nik && p.status !== 'ditolak' && p.id !== kecualiId; });
}
function tglIndo(d) {
  const m = String(d || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? Number(m[3]) + ' ' + ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'][Number(m[2]) - 1] + ' ' + m[1] : d;
}
/* pesan bentrok NIK; nama pemain lain hanya ditampilkan ke pelatih */
function pesanNik(x, untuk) {
  const hp6 = dig(x.hp).slice(-6), tgl = tglIndo(x.tgl_daftar);
  if (untuk === 'pelatih') {
    return x.status === 'menunggu'
      ? 'NIK ini sudah dipakai pendaftaran "' + x.nama + '" (menunggu verifikasi, HP ...' + hp6 + ', daftar ' + tgl + '). Jika anaknya sama, tolak pendaftaran itu dulu di menu Verifikasi, lalu simpan lagi.'
      : 'NIK ini sudah dipakai pemain aktif "' + x.nama + '". Periksa kembali NIK di Kartu Keluarga.';
  }
  if (x.status === 'menunggu') {
    if (untuk === 'member') return 'NIK ini sudah dipakai di pendaftaran baru yang masih menunggu verifikasi pelatih (nomor HP berakhiran ' + hp6 + ', didaftarkan ' + tgl +
      '). Kemungkinan anak ini juga didaftarkan lewat "Daftar baru". Hubungi pelatih agar pendaftaran ganda itu ditolak, lalu simpan data diri lagi.';
    return 'NIK ini sudah dipakai di pendaftaran lain yang masih menunggu verifikasi pelatih. Kemungkinan anak ini sudah didaftarkan, jadi tidak perlu mendaftar lagi. Hubungi pelatih bila ada yang keliru.';
  }
  return 'NIK ini sudah terdaftar atas nama pemain aktif lain di akademi ini. Periksa kembali NIK di Kartu Keluarga. Jika NIK sudah benar, hubungi pelatih.';
}
/* tambah kolom baru di sheet Pemain lama tanpa menghapus data */
function pastikanKolom() {
  const sh = ss().getSheetByName('Pemain');
  if (!sh) return;
  const n = Math.max(sh.getLastColumn(), 1), h = sh.getRange(1, 1, 1, n).getValues()[0].map(String);
  const kurang = HEAD.Pemain.filter(function (k) { return h.indexOf(k) < 0; });
  if (kurang.length) {
    sh.getRange(1, n + 1, 1, kurang.length).setValues([kurang]);
    sh.getRange(1, n + 1, sh.getMaxRows(), kurang.length).setNumberFormat('@');
  }
}

/* ---------- gambar (foto pemain, tanda tangan) ----------
   Disimpan di tab Gambar pada Sheet yang privat. Tidak ada link publik; hanya keluar lewat sesi yang berhak. */
function cekGambar(d, jenis) {
  d = String(d || '').replace(/^data:image\/(jpeg|png);base64,/, '');
  if (!/^[A-Za-z0-9+\/]+={0,2}$/.test(d) || d.indexOf(jenis === 'png' ? 'iVBORw0KGgo' : '/9j/') !== 0) throw new Error('Gambar tidak valid.');
  if (d.length > MAX_GAMBAR) throw new Error('Ukuran gambar terlalu besar.');
  return d;
}
function barisGambar(id) { // hanya kolom id yang dibaca, supaya cepat
  const sh = lembar('Gambar'), n = sh.getLastRow();
  if (n < 2) return 0;
  const v = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === id) return i + 2;
  return 0;
}
function hapusGambar(id) { const r = barisGambar(id); if (r) lembar('Gambar').deleteRow(r); }
function simpanGambar(id, d) {
  const sh = lembar('Gambar'), r = barisGambar(id) || sh.getLastRow() + 1, v = [id, today()];
  for (let i = 0; i < 4; i++) { const x = d.slice(i * POTONG, (i + 1) * POTONG); v.push(x ? '#' + x : ''); } // '#' agar "+" atau "=" di awal potongan tidak dianggap rumus
  sh.getRange(r, 1, 1, v.length).setNumberFormat('@').setValues([v]);
}
function bacaGambar(id) { return isiGambar(barisGambar(id)); }
function isiGambar(r) {
  return r ? lembar('Gambar').getRange(r, 3, 1, 4).getValues()[0].map(function (x) { return String(x).replace(/^#/, ''); }).join('') : '';
}
function setFoto(t, p, foto) {
  if (foto) { simpanGambar('f_' + p.id, cekGambar(foto, 'jpeg')); p.foto = String(Date.now()); }
  else { hapusGambar('f_' + p.id); p.foto = ''; }
  setRow(t, p);
}

/* ---------- name tag: kode acak 24 huruf-angka, tidak berasal dari data pemain ---------- */
function kodeTag() { return Utilities.getUuid().replace(/-/g, '').slice(0, 12) + Utilities.getUuid().replace(/-/g, '').slice(0, 12); }
function pastikanKodeTag(t) { // pemain lama: isi kolom kode_tag sekaligus
  if (!t.list.some(function (p) { return p.id && !p.kode_tag; })) return;
  t.list.forEach(function (p) { if (p.id && !p.kode_tag) p.kode_tag = kodeTag(); });
  tulisKolom(t, 'kode_tag');
}
function tulisKolom(t, k) {
  if (t.list.length) t.sh.getRange(2, t.h.indexOf(k) + 1, t.list.length, 1).setNumberFormat('@').setValues(t.list.map(function (p) { return [p[k] || '']; }));
}
/* halaman cek hanya memuat nama depan dan inisial, cukup untuk mencocokkan dengan name tag */
function namaSingkat(n) {
  return String(n || '').trim().split(/\s+/).map(function (w, i) { return i ? w.charAt(0).toUpperCase() + '.' : w; }).join(' ');
}

/* ---------- tim, turnamen, sertifikat ---------- */
function idBaru(x) { return x + Date.now().toString(36) + Utilities.getUuid().slice(0, 4); }
function teks(v, min, label) { const s = String(v == null ? '' : v).trim().slice(0, 80); if (s.length < min) throw new Error('Isi ' + label + '.'); return s; }
function cari(t, id, label) { const x = t.list.find(function (r) { return r.id === id; }); if (!x) throw new Error(label + ' tidak ditemukan.'); return x; }
function daftarId(s) { return String(s || '').split(',').filter(String); }
function jumlahMain(list, turnamen, pemain) {
  return list.filter(function (m) { return m.turnamen === turnamen && daftarId(m.pemain).indexOf(pemain) >= 0; }).length;
}
/* sertifikat yang sudah terbit tidak boleh kehilangan dasarnya */
function cekSertifikat(list, turnamen) {
  const x = tab('Sertifikat').list.find(function (s) { return s.status === 'terbit' && s.turnamen === turnamen && jumlahMain(list, turnamen, s.pemain) < MIN_MAIN; });
  if (x) throw new Error('Sertifikat ' + x.nomor + ' (' + x.nama + ') sudah terbit dari catatan ini. Cabut sertifikatnya dulu, lalu ubah pertandingan.');
}
function hanyaPelatih(b) {
  const s = sess(b.token, 'admin');
  if (s.who !== 'pelatih') throw new Error('Tanda tangan dan sertifikat hanya bisa diurus dengan PIN pelatih.');
}
function setelan(k, v) {
  const t = tab('Pengaturan'), r = t.list.find(function (x) { return x.kunci === k; });
  if (r) { r.nilai = v; setRow(t, r); } else add('Pengaturan', { kunci: k, nilai: v });
}
function dataTim() {
  return { tim: tab('Tim').list, staf: tab('Staf').list, turnamen: tab('Turnamen').list, pertandingan: tab('Pertandingan').list,
    sertifikat: tab('Sertifikat').list, ttd: cfg().ttd || '', min_main: MIN_MAIN, peran: PERAN, fitur: FITUR };
}

/* ---------- sesi & batas percobaan ---------- */
function newSess(o) { const t = Utilities.getUuid(); CacheService.getScriptCache().put('s' + t, JSON.stringify(o), 21600); return t; }
function sess(token, role) {
  const v = token && CacheService.getScriptCache().get('s' + token);
  if (!v) throw new Error('SESI');
  const o = JSON.parse(v);
  if (role && o.role !== role) throw new Error('Akses ditolak.');
  return o;
}
function guard(key) {
  const c = CacheService.getScriptCache(), n = Number(c.get('f' + key) || 0);
  if (n >= 5) throw new Error('Terlalu banyak percobaan salah. Coba lagi 15 menit lagi.');
  return { fail: function () { c.put('f' + key, String(n + 1), 900); }, ok: function () { c.remove('f' + key); } };
}

/* ---------- kode aktivasi: satu kode per nomor HP, dibuat pelatih, sekali pakai ----------
   Disimpan sebagai hash di Script Properties, bukan di Sheet. */
function angkaAcak(n) {
  let d = '';
  while (d.length < n) {
    const u = Utilities.getUuid().replace(/-/g, '');
    [0, 17, 24].forEach(function (i) { // potongan UUID v4 yang seluruhnya acak
      const x = parseInt(u.substr(i, 7), 16);
      if (d.length < n && x < 268000000) d += ('00000' + x % 1000000).slice(-6);
    });
  }
  return d.slice(0, n);
}
function hapusKode(hp) { props().deleteProperty('AKT_' + hp); }
function kodeCocok(hp, kode) {
  const v = props().getProperty('AKT_' + hp);
  if (!v) return false;
  const o = JSON.parse(v);
  if (Date.now() > o.exp) { hapusKode(hp); return false; }
  return o.h === hash('aktivasi|' + hp + '|' + String(kode || '').replace(/\D/g, ''));
}
function aktifDi(list, hp) { return list.filter(function (p) { return dig(p.hp) === hp && p.status === 'aktif'; }); }
/* sesi putus begitu PIN pemain direset */
function milikSesi(s, p) { return s.ids.indexOf(p.id) >= 0 && p.status === 'aktif' && (!s.h || p.pin_hash === s.h); }

/* ---------- setup sekali ---------- */
function setup() {
  const s = ss();
  Object.keys(HEAD).forEach(function (n) {
    const sh = s.getSheetByName(n) || s.insertSheet(n);
    sh.getRange('A:Z').setNumberFormat('@');
    if (sh.getLastRow() === 0) { sh.appendRow(HEAD[n]); sh.setFrozenRows(1); }
  });
  const p = props();
  if (!p.getProperty('SALT')) p.setProperty('SALT', Utilities.getUuid());
  if (!p.getProperty('ADMIN_HASH')) buatPinPelatihBaru();
  const cf = s.getSheetByName('Pengaturan');
  if (cf.getLastRow() === 1) {
    const k = Object.keys(CFG0);
    cf.getRange(2, 1, k.length, 2).setValues(k.map(function (x) { return [x, String(CFG0[x])]; }));
  }
  const def = s.getSheetByName('Sheet1') || s.getSheetByName('Lembar1');
  if (def && def.getLastRow() === 0 && s.getSheets().length > 1) s.deleteSheet(def);
}

/* PIN pelatih acak; hanya tampil di Log eksekusi. Jalankan juga dari editor bila PIN pelatih lupa atau perlu diganti. */
function buatPinPelatihBaru() {
  let pin;
  do { pin = angkaAcak(6); } while (hash(pin) === props().getProperty('DEV_HASH') || hash(pin) === props().getProperty('ADMIN_HASH'));
  props().setProperty('ADMIN_HASH', hash(pin));
  console.log('PIN pelatih baru: ' + pin + ' (catat, lalu ganti di Pengaturan > Ganti PIN pelatih)');
}

function pasangPinDeveloper() {
  if (!/^\d{6}$/.test(PIN_DEVELOPER)) throw new Error('Isi PIN_DEVELOPER dengan 6 angka dulu.');
  if (hash(PIN_DEVELOPER) === props().getProperty('ADMIN_HASH')) throw new Error('PIN developer harus berbeda dari PIN pelatih.');
  props().setProperty('DEV_HASH', hash(PIN_DEVELOPER));
}

/* ---------- web app ---------- */
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet() { return out({ ok: true, info: 'Portal Pelatih SSB API aktif' }); }
function doPost(e) {
  let b = {};
  try { b = JSON.parse(e.postData.contents); } catch (x) {}
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    pastikanKolom();
    const f = A[b.action];
    if (!f) throw new Error('Aksi tidak dikenal.');
    return out(Object.assign({ ok: true }, f(b)));
  } catch (err) {
    const o = { ok: false, error: String(err && err.message || err) };
    if (err && err.kode) o.kode = err.kode;
    return out(o);
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

const A = {
  info: function () { const c = cfg(); return { ssb: c.ssb, coach: c.coach, fitur: FITUR }; },

  /* scan name tag, tanpa login: hanya terdaftar atau tidak, dan nama singkat */
  cek: function (b) {
    const kode = String(b.kode || ''), c = cfg();
    const p = /^[0-9a-f]{24}$/.test(kode) && tab('Pemain').list.find(function (x) { return x.kode_tag === kode && x.status === 'aktif'; });
    return p ? { terdaftar: true, nama: namaSingkat(p.nama), ssb: c.ssb } : { terdaftar: false, ssb: c.ssb };
  },

  /* member masuk dengan nomor HP + PIN; saudara dengan nomor & PIN sama masuk bersama */
  login: function (b) {
    const hp = dig(b.hp), pin = String(b.pin || ''), g = guard(hp);
    const t = tab('Pemain'), all = t.list.filter(function (p) { return dig(p.hp) === hp; });
    if (!all.length) { g.fail(); throw new Error('Nomor HP belum terdaftar. Silakan daftar dulu.'); }
    const akt = all.filter(function (p) { return p.status === 'aktif'; });
    if (!akt.length) {
      throw new Error(all.some(function (p) { return p.status === 'menunggu'; })
        ? 'Pendaftaran Anda masih menunggu persetujuan pelatih.'
        : 'Pendaftaran dengan nomor ini ditolak. Hubungi pelatih.');
    }
    if (akt.every(function (p) { return !p.pin_hash; })) {
      const e = new Error('Akun ini belum punya PIN. Minta kode aktivasi ke pelatih, lalu buat PIN dengan kode itu.');
      e.kode = 'AKTIVASI';
      throw e;
    }
    okPin(pin);
    const h = hash(pin), cocok = akt.filter(function (p) { return p.pin_hash === h; });
    if (!cocok.length) { g.fail(); throw new Error('PIN salah.'); }
    akt.filter(function (p) { return !p.pin_hash; }).forEach(function (p) { p.pin_hash = h; setRow(t, p); cocok.push(p); });
    g.ok();
    return { role: 'member', token: newSess({ role: 'member', h: h, ids: cocok.map(function (p) { return p.id; }) }) };
  },

  /* PIN pertama atau setelah reset: hanya dengan kode dari pelatih */
  aktivasi: function (b) {
    const hp = dig(b.hp), g = guard('akt' + hp); okPin(b.pin);
    if (!kodeCocok(hp, b.kode)) { g.fail(); throw new Error('Nomor HP atau kode aktivasi salah, atau kode sudah tidak berlaku. Minta kode baru ke pelatih.'); }
    const t = tab('Pemain'), list = aktifDi(t.list, hp).filter(function (p) { return !p.pin_hash; });
    if (!list.length) { hapusKode(hp); throw new Error('Akun ini sudah punya PIN. Silakan masuk dengan PIN itu.'); }
    const h = hash(b.pin);
    list.forEach(function (p) { p.pin_hash = h; setRow(t, p); });
    hapusKode(hp); g.ok();
    return { role: 'member', token: newSess({ role: 'member', h: h, ids: list.map(function (p) { return p.id; }) }) };
  },

  /* pendaftaran baru: wajib pernyataan, masih terdaftar di klub lain = ditolak */
  daftar: function (b) {
    const nama = String(b.nama || '').trim(), hp = String(b.hp || '').trim(), lahir = String(b.tgl_lahir || '');
    if (nama.length < 2 || dig(hp).length < 10 || !/^\d{4}-\d{2}-\d{2}$/.test(lahir)) throw new Error('Lengkapi nama, tanggal lahir, dan nomor HP dengan benar.');
    okPin(b.pin);
    if (b.setuju !== true) throw new Error('Anda harus menyetujui pernyataan pendaftaran.');
    if (['tidak', 'pernah', 'masih'].indexOf(b.klub_status) < 0) throw new Error('Pilih status klub sebelumnya.');
    if (b.klub_status === 'pernah' && b.setuju_keluar !== true) throw new Error('Centang pernyataan surat keluar dari SSB sebelumnya.');
    const tempat = String(b.tempat_lahir || '').trim();
    if (tempat.length < 2) throw new Error('Isi tempat lahir.');
    const nik = cekNik(b.nik, lahir);
    const t = tab('Pemain');
    const bentrok = nikDipakai(t.list, nik);
    if (bentrok) throw new Error(pesanNik(bentrok, 'publik'));
    const dup = t.list.find(function (p) {
      return p.status !== 'ditolak' && norm(p.nama) === norm(nama) && (dig(p.hp) === dig(hp) || (p.tgl_lahir && p.tgl_lahir === lahir));
    });
    if (dup) throw new Error('Pemain dengan nama ini sudah terdaftar di klub ini. Hubungi pelatih jika lupa PIN.');
    const klub = String(b.klub_nama || '').trim();
    const base = { id: 'p' + Date.now().toString(36), nama: nama, hp: hp, tgl_lahir: lahir, posisi: String(b.posisi || ''),
      pin_hash: hash(b.pin), klub_lain: b.klub_status, tgl_daftar: today(), tempat_lahir: tempat, nik: nik,
      tahun_gabung: String(b.tahun_gabung || new Date().getFullYear()).replace(/\D/g, '').slice(0, 4),
      surat_keluar: b.klub_status === 'pernah' ? 'Diserahkan' : 'Tidak perlu' };
    const foto = b.foto ? cekGambar(b.foto, 'jpeg') : '';
    base.kode_tag = kodeTag();
    if (b.klub_status === 'masih') {
      add('Pemain', Object.assign(base, { status: 'ditolak', pernyataan: 'Mengaku masih terdaftar di klub lain / sistem PSSI',
        catatan: 'Ditolak otomatis: masih terdaftar di ' + (klub || 'klub lain') }));
      throw new Error('Pendaftaran ditolak. Pemain yang masih terdaftar di klub lain atau di sistem PSSI tidak bisa bergabung, agar tidak merebut pemain klub lain. Selesaikan dulu surat keluar atau mutasi dari klub lama.');
    }
    add('Pemain', Object.assign(base, { status: 'menunggu',
      pernyataan: 'Menyatakan tidak sedang berlatih di SSB lain maupun terdaftar di sistem PSSI' +
        (b.klub_status === 'pernah' ? ', dan sudah menyerahkan surat pernyataan keluar dari SSB sebelumnya kepada manajemen' : '') + ' (' + today() + ')',
      catatan: b.klub_status === 'pernah' ? 'Pernah di ' + (klub || 'SSB lain') + '; menyatakan surat pernyataan keluar sudah diserahkan ke manajemen.' : '' }));
    if (foto) { const t2 = tab('Pemain'); setFoto(t2, t2.list.find(function (p) { return p.id === base.id; }), foto); }
    return { pesan: 'Pendaftaran terkirim. Akun aktif setelah pelatih memverifikasi.' };
  },

  me: function (b) {
    const s = sess(b.token, 'member');
    const tp = tab('Pemain'); pastikanKodeTag(tp);
    const ps = tp.list.filter(function (p) { return milikSesi(s, p); });
    if (s.h && !ps.length) throw new Error('SESI');
    const pay = {};
    const punya = ps.map(function (p) { return p.id; });
    tab('Bayar').list.forEach(function (r) { if (punya.indexOf(r.id) >= 0) (pay[r.bulan] = pay[r.bulan] || {})[r.id] = r.tgl; });
    const c = cfg();
    const nt = {}; tab('Tim').list.forEach(function (x) { nt[x.id] = x.nama; });
    return { players: ps.map(function (p) { return Object.assign(pub(p), { tim: nt[p.tim] || '' }); }), pay: pay, fitur: FITUR, cfg: { ssb: c.ssb, coach: c.coach, coach_hp: c.coach_hp, fee: c.fee, due: c.due } };
  },

  /* foto: keluarga hanya anaknya sendiri, pelatih semua pemain. foto kosong = hapus */
  me_foto: function (b) {
    const s = sess(b.token, 'member'), t = tab('Pemain'), p = cari(t, b.id, 'Pemain');
    if (!milikSesi(s, p)) throw new Error('Akses ditolak.');
    setFoto(t, p, b.foto);
    return { foto: p.foto };
  },
  foto: function (b) {
    const s = sess(b.token), ids = (b.ids || []).slice(0, 12).map(String), o = {}, sh = lembar('Gambar'), n = sh.getLastRow();
    const baris = {}; if (n > 1) sh.getRange(2, 1, n - 1, 1).getValues().forEach(function (r, i) { baris[r[0]] = i + 2; });
    tab('Pemain').list.forEach(function (p) {
      if (ids.indexOf(p.id) >= 0 && p.foto && (s.role === 'admin' || milikSesi(s, p))) o[p.id] = isiGambar(baris['f_' + p.id]);
    });
    return { foto: o };
  },

  /* member melengkapi data diri yang masih kosong */
  me_update: function (b) {
    const s = sess(b.token, 'member');
    if (s.ids.indexOf(b.id) < 0) throw new Error('Akses ditolak.');
    const t = tab('Pemain'), p = t.list.find(function (x) { return x.id === b.id; });
    if (!p) throw new Error('Pemain tidak ditemukan.');
    if (!milikSesi(s, p)) throw new Error('SESI');
    const lahir = String(b.tgl_lahir || p.tgl_lahir || '');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(lahir)) throw new Error('Isi tanggal lahir.');
    const tempat = String(b.tempat_lahir || p.tempat_lahir || '').trim();
    if (tempat.length < 2) throw new Error('Isi tempat lahir.');
    if (!p.nik || b.nik) {
      const nik = cekNik(b.nik || p.nik, lahir);
      if (p.nik && nik !== p.nik) throw new Error('NIK yang sudah tersimpan hanya bisa diubah pelatih.');
      const bentrok = nikDipakai(t.list, nik, p.id);
      if (bentrok) throw new Error(pesanNik(bentrok, 'member'));
      p.nik = nik;
    } else cekNik(p.nik, lahir);
    p.tgl_lahir = lahir; p.tempat_lahir = tempat;
    if (b.posisi) p.posisi = String(b.posisi);
    setRow(t, p);
    return { player: pub(p) };
  },

  admin_login: function (b) {
    const g = guard('admin'); okPin(b.pin);
    const h = hash(b.pin), dev = props().getProperty('DEV_HASH');
    const who = h === props().getProperty('ADMIN_HASH') ? 'pelatih' : (dev && h === dev ? 'developer' : '');
    if (!who) { g.fail(); throw new Error('PIN pelatih salah.'); }
    g.ok();
    return { role: 'admin', token: newSess({ role: 'admin', who: who }) };
  },

  admin_data: function (b) {
    sess(b.token, 'admin');
    const pay = {}, sent = {};
    tab('Bayar').list.forEach(function (r) { (pay[r.bulan] = pay[r.bulan] || {})[r.id] = r.tgl; });
    tab('Terkirim').list.forEach(function (r) { (sent[r.bulan] = sent[r.bulan] || {})[r.hp] = r.tgl; });
    const tp = tab('Pemain'); pastikanKodeTag(tp);
    return Object.assign({ players: tp.list.map(function (p) { return pub(p, true); }), pay: pay, sent: sent, cfg: cfg() }, dataTim());
  },

  admin_pay: function (b) {
    sess(b.token, 'admin');
    const t = tab('Bayar'), ex = t.list.filter(function (r) { return r.bulan === b.bulan && r.id === b.id; });
    if (b.paid && !ex.length) add('Bayar', { bulan: b.bulan, id: b.id, tgl: today() });
    if (!b.paid && ex.length) delRows(t, ex);
    return { tgl: b.paid ? (ex[0] ? ex[0].tgl : today()) : '' };
  },

  admin_sent: function (b) {
    sess(b.token, 'admin');
    if (b.reset) { const t = tab('Terkirim'); delRows(t, t.list.filter(function (r) { return r.bulan === b.bulan; })); return {}; }
    add('Terkirim', { bulan: b.bulan, hp: dig(b.hp), tgl: today() });
    return { tgl: today() };
  },

  admin_player: function (b) {
    sess(b.token, 'admin');
    const nama = String(b.nama || '').trim(), hp = String(b.hp || '').trim();
    if (nama.length < 2 || dig(hp).length < 10) throw new Error('Nama dan nomor HP wajib diisi dengan benar.');
    const t = tab('Pemain'), lahir = String(b.tgl_lahir || '');
    const nik = b.nik ? cekNik(b.nik, lahir) : '';
    const bentrok = nikDipakai(t.list, nik, b.id || '');
    if (bentrok) throw new Error(pesanNik(bentrok, 'pelatih'));
    const isi = function (p) {
      p.tgl_lahir = lahir; p.posisi = String(b.posisi || ''); p.tempat_lahir = String(b.tempat_lahir || '').trim(); p.nik = nik;
      p.tahun_gabung = String(b.tahun_gabung || '').replace(/\D/g, '').slice(0, 4);
      if (b.surat_keluar) p.surat_keluar = String(b.surat_keluar);
    };
    if (b.id) {
      const p = t.list.find(function (x) { return x.id === b.id; });
      if (!p) throw new Error('Pemain tidak ditemukan.');
      p.nama = nama; p.hp = hp; isi(p);
      setRow(t, p);
      return { player: pub(p, true) };
    }
    if (t.list.some(function (p) { return p.status !== 'ditolak' && norm(p.nama) === norm(nama) && dig(p.hp) === dig(hp); })) throw new Error('Pemain ini sudah ada.');
    const o = { id: 'p' + Date.now().toString(36), nama: nama, hp: hp, tgl_lahir: String(b.tgl_lahir || ''), posisi: String(b.posisi || ''),
      pin_hash: '', status: 'aktif', klub_lain: 'tidak', pernyataan: 'Didaftarkan pelatih', tgl_daftar: today(), catatan: '', kode_tag: kodeTag() };
    isi(o);
    if (!o.surat_keluar) o.surat_keluar = 'Tidak perlu';
    add('Pemain', o);
    return { player: pub(o, true) };
  },

  admin_delete: function (b) {
    sess(b.token, 'admin');
    const t = tab('Pemain'); delRows(t, t.list.filter(function (p) { return p.id === b.id; }));
    hapusGambar('f_' + b.id);
    const bt = tab('Bayar'); delRows(bt, bt.list.filter(function (r) { return r.id === b.id; }));
    return {};
  },

  admin_status: function (b) {
    sess(b.token, 'admin');
    if (['aktif', 'ditolak'].indexOf(b.status) < 0) throw new Error('Status tidak valid.');
    const t = tab('Pemain'), p = t.list.find(function (x) { return x.id === b.id; });
    if (!p) throw new Error('Pemain tidak ditemukan.');
    /* nomor sudah dipakai pemain aktif lain: PIN dari formulir tidak dipakai, ikut PIN keluarga atau kode aktivasi */
    if (b.status === 'aktif' && p.status !== 'aktif' && aktifDi(t.list, dig(p.hp)).some(function (x) { return x.pin_hash !== p.pin_hash; })) p.pin_hash = '';
    p.status = b.status;
    if (b.catatan) p.catatan = String(b.catatan);
    if (b.status === 'ditolak' && p.foto) { hapusGambar('f_' + p.id); p.foto = ''; } // foto anak yang ditolak tidak disimpan
    if (b.status === 'aktif' && p.surat_keluar === 'Diserahkan') p.surat_keluar = 'Diterima manajemen';
    setRow(t, p);
    return { player: pub(p, true) };
  },

  /* satu nomor = satu akun keluarga: reset berlaku untuk semua pemain aktif di nomor itu */
  admin_reset_pin: function (b) {
    sess(b.token, 'admin');
    const t = tab('Pemain'), p = t.list.find(function (x) { return x.id === b.id; });
    if (!p) throw new Error('Pemain tidak ditemukan.');
    const hp = dig(p.hp), kel = aktifDi(t.list, hp);
    if (kel.indexOf(p) < 0) kel.push(p);
    kel.forEach(function (x) { if (x.pin_hash) { x.pin_hash = ''; setRow(t, x); } });
    hapusKode(hp);
    return { player: pub(p, true), players: kel.map(function (x) { return pub(x, true); }) };
  },

  /* pelatih membuka aktivasi untuk satu nomor; kode hanya ditampilkan sekali, kode lama gugur */
  admin_kode: function (b) {
    sess(b.token, 'admin');
    const t = tab('Pemain'), p = t.list.find(function (x) { return x.id === b.id; });
    if (!p || p.status !== 'aktif') throw new Error('Pemain aktif tidak ditemukan.');
    const hp = dig(p.hp);
    if (aktifDi(t.list, hp).some(function (x) { return x.pin_hash; }))
      throw new Error('Nomor ini sudah punya PIN dari saudaranya. Masuk dengan PIN itu, atau tekan Reset PIN di saudaranya bila lupa.');
    const kode = angkaAcak(8), exp = Date.now() + KODE_HARI * 864e5;
    props().setProperty('AKT_' + hp, JSON.stringify({ h: hash('aktivasi|' + hp + '|' + kode), exp: exp }));
    return { hp: hp, kode: kode, sampai: Utilities.formatDate(new Date(exp), TZ, 'yyyy-MM-dd') };
  },

  admin_foto: function (b) {
    sess(b.token, 'admin');
    const t = tab('Pemain'), p = cari(t, b.id, 'Pemain');
    setFoto(t, p, b.foto);
    return { player: pub(p, true) };
  },
  /* name tag hilang: kode lama langsung tidak berlaku */
  admin_tag_baru: function (b) {
    sess(b.token, 'admin');
    const t = tab('Pemain'), p = cari(t, b.id, 'Pemain');
    p.kode_tag = kodeTag(); setRow(t, p);
    return { player: pub(p, true) };
  },

  /* tim: nama bebas, anggota dipilih pelatih; satu pemain di satu tim. Satu peran boleh diisi beberapa orang */
  admin_tim: function (b) {
    sess(b.token, 'admin');
    const nama = teks(b.nama, 2, 'nama tim'), t = tab('Tim');
    if (t.list.some(function (x) { return x.id !== b.id && norm(x.nama) === norm(nama); })) throw new Error('Nama tim ini sudah ada.');
    const staf = (b.staf || []).map(function (x) {
      if (PERAN.indexOf(x.peran) < 0) throw new Error('Peran staf tidak valid.');
      return { peran: x.peran, nama: teks(x.nama, 2, 'nama ' + x.peran) };
    });
    let tim = b.id ? cari(t, b.id, 'Tim') : { id: idBaru('t') };
    tim.nama = nama; tim.kategori = String(b.kategori || '').slice(0, 20);
    if (b.id) setRow(t, tim); else add('Tim', tim);
    const ts = tab('Staf'); delRows(ts, ts.list.filter(function (x) { return x.tim === tim.id; }));
    staf.forEach(function (x) { add('Staf', { id: idBaru('s'), tim: tim.id, peran: x.peran, nama: x.nama }); });
    const tp = tab('Pemain'), ids = (b.pemain || []).map(String);
    tp.list.forEach(function (p) {
      const masuk = p.status === 'aktif' && ids.indexOf(p.id) >= 0;
      if (masuk) p.tim = tim.id; else if (p.tim === tim.id) p.tim = '';
    });
    tulisKolom(tp, 'tim');
    return Object.assign(dataTim(), { players: tp.list.map(function (p) { return pub(p, true); }) });
  },
  admin_tim_hapus: function (b) {
    sess(b.token, 'admin');
    const t = tab('Tim'); cari(t, b.id, 'Tim'); delRows(t, t.list.filter(function (x) { return x.id === b.id; }));
    const ts = tab('Staf'); delRows(ts, ts.list.filter(function (x) { return x.tim === b.id; }));
    const tp = tab('Pemain'); tp.list.forEach(function (p) { if (p.tim === b.id) p.tim = ''; }); tulisKolom(tp, 'tim');
    return Object.assign(dataTim(), { players: tp.list.map(function (p) { return pub(p, true); }) });
  },

  admin_turnamen: function (b) {
    sess(b.token, 'admin');
    const t = tab('Turnamen'), nama = teks(b.nama, 3, 'nama turnamen'), tahun = String(b.tahun || '').replace(/\D/g, '').slice(0, 4);
    if (tahun.length !== 4) throw new Error('Isi tahun turnamen.');
    if (t.list.some(function (x) { return x.id !== b.id && norm(x.nama) === norm(nama) && x.tahun === tahun; })) throw new Error('Turnamen ini sudah ada.');
    let x = { id: idBaru('k'), nama: nama, tahun: tahun };
    if (b.id) { x = cari(t, b.id, 'Turnamen'); x.nama = nama; x.tahun = tahun; setRow(t, x); } else add('Turnamen', x);
    return Object.assign(dataTim(), { id: x.id });
  },
  admin_turnamen_hapus: function (b) {
    sess(b.token, 'admin');
    const t = tab('Turnamen'); cari(t, b.id, 'Turnamen');
    if (tab('Pertandingan').list.some(function (m) { return m.turnamen === b.id; })) throw new Error('Turnamen ini masih punya catatan pertandingan. Hapus pertandingannya dulu.');
    delRows(t, t.list.filter(function (x) { return x.id === b.id; }));
    return dataTim();
  },

  /* satu baris per pertandingan, berisi pemain yang ikut bermain */
  admin_main: function (b) {
    sess(b.token, 'admin');
    cari(tab('Turnamen'), b.turnamen, 'Turnamen');
    const t = tab('Pertandingan'), lawan = teks(b.lawan, 2, 'nama lawan'), ket = String(b.ket || '').trim().slice(0, 60), tgl = String(b.tgl || '');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(tgl)) throw new Error('Isi tanggal pertandingan.');
    if (tgl > today()) throw new Error('Tanggal pertandingan belum lewat. Catat setelah pertandingan selesai.');
    if (t.list.some(function (m) { return m.id !== b.id && m.turnamen === b.turnamen && m.tgl === tgl && norm(m.lawan) === norm(lawan) && norm(m.ket) === norm(ket); }))
      throw new Error('Pertandingan ini sudah dicatat. Jika memang bertanding dua kali di hari yang sama, bedakan di kolom keterangan.');
    const lama = b.id ? cari(t, b.id, 'Pertandingan') : null;
    if (lama && lama.turnamen !== b.turnamen) throw new Error('Turnamen pada catatan ini tidak bisa diganti.');
    const aktif = {}; tab('Pemain').list.forEach(function (p) { aktif[p.id] = p.status === 'aktif'; });
    const dulu = lama ? daftarId(lama.pemain) : [];
    const ids = (b.pemain || []).map(String).filter(function (x, i, a) { return a.indexOf(x) === i && (aktif[x] || dulu.indexOf(x) >= 0); });
    if (!ids.length) throw new Error('Pilih pemain yang ikut bermain.');
    const m = lama || { id: idBaru('m'), turnamen: b.turnamen };
    m.tgl = tgl; m.lawan = lawan; m.ket = ket; m.pemain = ids.join(',');
    if (lama) { cekSertifikat(t.list, b.turnamen); setRow(t, m); } else add('Pertandingan', m);
    return dataTim();
  },
  admin_main_hapus: function (b) {
    sess(b.token, 'admin');
    const t = tab('Pertandingan'), m = cari(t, b.id, 'Pertandingan');
    cekSertifikat(t.list.filter(function (x) { return x !== m; }), m.turnamen);
    delRows(t, [m]);
    return dataTim();
  },

  /* tanda tangan: disimpan pelatih, hanya keluar ke sesi pelatih. Versi lama disimpan selama masih dipakai sertifikat */
  admin_ttd: function (b) {
    hanyaPelatih(b);
    const d = cekGambar(b.gambar, 'png'), lama = cfg().ttd, id = 'ttd_' + Date.now().toString(36);
    simpanGambar(id, d); setelan('ttd', id);
    if (lama && !tab('Sertifikat').list.some(function (s) { return s.ttd === lama; })) hapusGambar(lama);
    return { ttd: id };
  },
  admin_ttd_baca: function (b) {
    sess(b.token, 'admin');
    const id = String(b.id || '');
    return { gambar: /^ttd_/.test(id) ? bacaGambar(id) : '' };
  },

  /* syarat diperiksa di sini, bukan hanya di halaman web */
  admin_sertifikat: function (b) {
    hanyaPelatih(b);
    const p = cari(tab('Pemain'), b.pemain, 'Pemain'), k = cari(tab('Turnamen'), b.turnamen, 'Turnamen'), c = cfg(), t = tab('Sertifikat');
    if (p.status !== 'aktif') throw new Error('Pemain ini tidak aktif.');
    const n = jumlahMain(tab('Pertandingan').list, k.id, p.id);
    if (n < MIN_MAIN) throw new Error(p.nama + ' baru bermain ' + n + ' kali di ' + k.nama + '. Sertifikat terbit setelah minimal ' + MIN_MAIN + ' pertandingan.');
    if (t.list.some(function (s) { return s.status === 'terbit' && s.pemain === p.id && s.turnamen === k.id; })) throw new Error('Sertifikat pemain ini untuk turnamen itu sudah terbit.');
    if (!c.ttd || !barisGambar(c.ttd)) throw new Error('Simpan tanda tangan pelatih dulu.');
    if (!c.coach) throw new Error('Isi nama pelatih di Pengaturan dulu.');
    const th = today().slice(0, 4), akhir = Math.max.apply(null, [0].concat(t.list.map(function (s) { const m = s.nomor.match(/^SERT-(\d{4})-(\d+)$/); return m && m[1] === th ? Number(m[2]) : 0; })));
    add('Sertifikat', { id: idBaru('c'), nomor: 'SERT-' + th + '-' + ('000' + (akhir + 1)).slice(-Math.max(3, String(akhir + 1).length)), pemain: p.id, nama: p.nama,
      turnamen: k.id, nama_turnamen: k.nama + (k.nama.indexOf(k.tahun) < 0 ? ' ' + k.tahun : ''), jumlah: n, tgl: today(), pelatih: c.coach, ttd: c.ttd, status: 'terbit' });
    return dataTim();
  },
  admin_sertifikat_cabut: function (b) {
    hanyaPelatih(b);
    const t = tab('Sertifikat'), s = cari(t, b.id, 'Sertifikat');
    s.status = 'dicabut'; setRow(t, s);
    return dataTim();
  },

  admin_cfg: function (b) {
    sess(b.token, 'admin');
    const t = tab('Pengaturan'), c = b.cfg || {};
    Object.keys(CFG0).forEach(function (k) {
      if (c[k] == null) return;
      const r = t.list.find(function (x) { return x.kunci === k; });
      if (r) { r.nilai = String(c[k]); setRow(t, r); } else add('Pengaturan', { kunci: k, nilai: String(c[k]) });
    });
    return { cfg: cfg() };
  },

  admin_pin: function (b) {
    const s = sess(b.token, 'admin'); okPin(b.lama); okPin(b.baru);
    const key = s.who === 'developer' ? 'DEV_HASH' : 'ADMIN_HASH'; // tiap orang hanya mengganti PIN-nya sendiri
    if (hash(b.lama) !== props().getProperty(key)) throw new Error('PIN lama salah.');
    props().setProperty(key, hash(b.baru));
    return {};
  }
};
