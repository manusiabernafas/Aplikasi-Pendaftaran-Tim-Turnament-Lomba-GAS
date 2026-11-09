/**
 * Turnamen & Bagan Pertandingan — pendaftaran tim, verifikasi, bagan gugur otomatis, skor live.
 * Google Apps Script + Google Sheets. Dibuat oleh Papicode (papicode.id).
 *
 *   <url web app>             halaman publik: bagan, jadwal, pendaftaran, cek status
 *   <url web app>?page=admin  panel panitia (password)
 */

var SH = { cfg: 'Pengaturan', kat: 'Kategori', tim: 'Tim', match: 'Pertandingan' };
var KOL_KAT = ['Kode', 'Nama Kategori', 'Slot Maksimal', 'Biaya', 'Keterangan', 'Status'];
var KOL_TIM = ['ID', 'Dibuat', 'Kategori', 'Nama Tim', 'Kapten', 'No WA', 'Asal', 'Anggota', 'Status', 'Seed', 'Kunci', 'Catatan'];
var KOL_MATCH = ['ID', 'Kategori', 'Babak', 'No', 'Tim A', 'Tim B', 'Skor A', 'Skor B', 'Pemenang', 'Jadwal', 'Lokasi', 'Status'];
var STATUS_KAT = ['Buka', 'Tutup', 'Berjalan', 'Selesai'];
var TERPAKAI = ['Menunggu', 'Terverifikasi'];
var TZ = 'Asia/Jakarta';
var HURUF = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

function doGet(e) {
  var p = (e && e.parameter) || {};
  var page = p.page === 'admin' ? 'Admin' : 'Index';
  var t = HtmlService.createTemplateFromFile(page);
  t.urlApp = ScriptApp.getService().getUrl();
  var cfg = bacaPengaturan_();
  return t.evaluate()
    .setTitle((page === 'Admin' ? 'Panitia · ' : '') + (cfg.nama_event || 'Turnamen'))
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(nama) { return HtmlService.createHtmlOutputFromFile(nama).getContent(); }

// ========================= Setup =========================

function setup() {
  var ss = SpreadsheetApp.getActive();
  var cfg = ss.getSheetByName(SH.cfg) || ss.insertSheet(SH.cfg);
  if (cfg.getLastRow() === 0) {
    var isi = [
      ['Kunci', 'Nilai', 'Keterangan'],
      ['nama_event', 'Piala Merdeka Cup 2026', 'Judul besar di halaman publik'],
      ['penyelenggara', 'Karang Taruna Sukamaju', 'Nama panitia / penyelenggara'],
      ['lokasi', 'GOR Satria, Purwokerto', 'Lokasi utama turnamen'],
      ['tanggal_event', '2026-11-07', 'Tanggal mulai (yyyy-mm-dd)'],
      ['rekening', 'BRI 0123-01-000123-50-1 a.n. Panitia Merdeka Cup', 'Tujuan transfer biaya pendaftaran'],
      ['wa_admin', '6281234567890', 'Nomor WA panitia (format 62...)'],
      ['maks_anggota', '12', 'Jumlah maksimal nama anggota per tim'],
      ['password_admin', 'admin123', 'WAJIB DIGANTI. Untuk ?page=admin'],
    ];
    cfg.getRange(1, 1, isi.length, 3).setNumberFormat('@').setValues(isi);
    cfg.getRange('A1:C1').setFontWeight('bold').setBackground('#0a0f0b').setFontColor('#3dff7f');
    cfg.setFrozenRows(1);
  }
  [[SH.kat, KOL_KAT], [SH.tim, KOL_TIM], [SH.match, KOL_MATCH]].forEach(function (h) {
    var sh = ss.getSheetByName(h[0]) || ss.insertSheet(h[0]);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, h[1].length).setValues([h[1]]).setFontWeight('bold').setBackground('#0a0f0b').setFontColor('#3dff7f');
      sh.setFrozenRows(1);
    }
  });
  ss.getSheetByName(SH.kat).getRange('A:B').setNumberFormat('@');
  ss.getSheetByName(SH.tim).getRange('A:I').setNumberFormat('@');
  ss.getSheetByName(SH.tim).getRange('K:L').setNumberFormat('@');
  ss.getSheetByName(SH.match).getRange('A:F').setNumberFormat('@');
  ss.getSheetByName(SH.match).getRange('I:L').setNumberFormat('@');
  rahasia_();
  return 'Setup selesai. Isi Pengaturan dan Kategori, lalu Deploy sebagai Web app.';
}

// ========================= Data =========================

function bacaPengaturan_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.cfg), cfg = {};
  if (!sh || sh.getLastRow() < 2) return cfg;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) { if (r[0]) cfg[String(r[0]).trim()] = teks_(r[1]); });
  return cfg;
}

/** Sel yang terlanjur diubah Sheets menjadi tanggal/jam dikembalikan ke teks. */
function teks_(v) {
  if (v instanceof Date) return v.getFullYear() < 1901 ? Utilities.formatDate(v, TZ, 'HH:mm') : Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v == null ? '' : v).trim();
}

function bacaKategori_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.kat);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_KAT.length).getValues().map(function (r, i) {
    var st = teks_(r[5]);
    return { baris: i + 2, kode: teks_(r[0]).toUpperCase(), nama: teks_(r[1]), slot: Math.max(2, Math.min(64, Number(r[2]) || 16)), biaya: Number(r[3]) || 0, ket: teks_(r[4]), status: STATUS_KAT.indexOf(st) >= 0 ? st : 'Tutup' };
  }).filter(function (k) { return k.kode && k.nama; });
}

function bacaTim_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.tim);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_TIM.length).getValues().map(function (r, i) {
    return {
      baris: i + 2, id: teks_(r[0]), dibuat: teks_(r[1]), kat: teks_(r[2]), nama: teks_(r[3]), kapten: teks_(r[4]), wa: teks_(r[5]),
      asal: teks_(r[6]), anggota: teks_(r[7]), status: teks_(r[8]), seed: Number(r[9]) || 0, kunci: teks_(r[10]), catatan: teks_(r[11]),
    };
  }).filter(function (t) { return t.id; });
}

function bacaMatch_(kat) {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.match);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_MATCH.length).getValues().map(function (r, i) {
    return {
      baris: i + 2, id: teks_(r[0]), kat: teks_(r[1]), babak: Number(r[2]) || 0, no: Number(r[3]) || 0, a: teks_(r[4]), b: teks_(r[5]),
      skorA: r[6] === '' ? null : Number(r[6]), skorB: r[7] === '' ? null : Number(r[7]), menang: teks_(r[8]), jadwal: teks_(r[9]), lokasi: teks_(r[10]), status: teks_(r[11]) || 'Belum',
    };
  }).filter(function (m) { return m.id && (!kat || m.kat === kat); });
}

function hariIni_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function tambahHari_(tgl, n) { return Utilities.formatDate(new Date(new Date(tgl + 'T12:00:00+07:00').getTime() + n * 86400000), TZ, 'yyyy-MM-dd'); }
function bersih_(v, maks) { return String(v == null ? '' : v).replace(/[\u0000-\u001f<>]/g, '').replace(/\s+/g, ' ').trim().slice(0, maks); }
function acakKode_(n) { var s = ''; for (var i = 0; i < n; i++) s += HURUF.charAt(Math.floor(Math.random() * HURUF.length)); return s; }
function kunciNama_(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]/g, ''); }
function waValid_(v) { var w = String(v || '').replace(/\D/g, '').replace(/^0/, '62'); return /^62\d{8,13}$/.test(w) ? w : ''; }

/** Nama babak dihitung dari jarak ke final. */
function namaBabak_(babak, total) {
  var sisa = total - babak;
  return sisa === 0 ? 'Final' : sisa === 1 ? 'Semifinal' : sisa === 2 ? 'Perempat Final' : sisa === 3 ? '16 Besar' : 'Babak ' + babak;
}

/** Urutan seed standar: unggulan 1 dan 2 baru bertemu di final, BYE jatuh ke unggulan teratas. */
function urutSeed_(n) {
  var a = [1];
  while (a.length < n) { var m = a.length * 2 + 1, b = []; a.forEach(function (x) { b.push(x, m - x); }); a = b; }
  return a;
}

// ========================= Publik =========================

function getPublik() {
  var cfg = bacaPengaturan_(), tim = bacaTim_(), semua = bacaMatch_();
  return {
    event: cfg.nama_event || 'Turnamen', penyelenggara: cfg.penyelenggara || '', lokasi: cfg.lokasi || '', tanggal: cfg.tanggal_event || '',
    rekening: cfg.rekening || '', waAdmin: String(cfg.wa_admin || '').replace(/\D/g, ''), maksAnggota: Number(cfg.maks_anggota) || 12, hariIni: hariIni_(),
    kategori: bacaKategori_().map(function (k) {
      var ms = semua.filter(function (m) { return m.kat === k.kode; });
      return {
        kode: k.kode, nama: k.nama, slot: k.slot, biaya: k.biaya, ket: k.ket, status: k.status,
        terisi: tim.filter(function (t) { return t.kat === k.kode && TERPAKAI.indexOf(t.status) >= 0; }).length,
        adaBagan: ms.length > 0, dimainkan: ms.filter(function (m) { return m.status === 'Selesai'; }).length,
        total: ms.filter(function (m) { return m.status !== 'BYE'; }).length,
      };
    }),
  };
}

/** Bagan satu kategori. Hanya nama tim & asal yang keluar, tanpa nomor WA / kapten. */
function getBagan(kode) {
  var k = bacaKategori_().filter(function (x) { return x.kode === String(kode || '').toUpperCase(); })[0];
  if (!k) throw new Error('Kategori tidak ditemukan.');
  var nm = {}, peserta = [];
  bacaTim_().forEach(function (t) {
    if (t.kat !== k.kode) return;
    nm[t.id] = { nama: t.nama, asal: t.asal };
    if (t.status === 'Terverifikasi') peserta.push(nm[t.id]);
  });
  var ms = bacaMatch_(k.kode), total = ms.reduce(function (a, m) { return Math.max(a, m.babak); }, 0), babak = [];
  for (var r = 1; r <= total; r++) {
    babak.push({
      nama: namaBabak_(r, total),
      match: ms.filter(function (m) { return m.babak === r; }).sort(function (a, b) { return a.no - b.no; }).map(function (m) { return matchPublik_(m, nm); }),
    });
  }
  var fin = ms.filter(function (m) { return m.babak === total; })[0];
  var juara = null;
  if (fin && fin.status === 'Selesai') {
    var semi = ms.filter(function (m) { return m.babak === total - 1 && m.status === 'Selesai'; });
    juara = {
      satu: (nm[fin.menang] || {}).nama || '', dua: (nm[fin.menang === fin.a ? fin.b : fin.a] || {}).nama || '',
      tiga: semi.map(function (m) { return (nm[m.menang === m.a ? m.b : m.a] || {}).nama || ''; }).filter(String),
    };
  }
  var jadwal = ms.filter(function (m) { return m.status !== 'BYE' && (m.a || m.b); }).map(function (m) { var x = matchPublik_(m, nm); x.babakNama = namaBabak_(m.babak, total); return x; })
    .sort(function (a, b) { return (a.jadwal || '9999') < (b.jadwal || '9999') ? -1 : (a.jadwal || '9999') > (b.jadwal || '9999') ? 1 : a.id < b.id ? -1 : 1; });
  return {
    kode: k.kode, nama: k.nama, status: k.status, babak: babak, juara: juara, jadwal: jadwal,
    peserta: peserta,
  };
}

function matchPublik_(m, nm) {
  var tA = nm[m.a], tB = nm[m.b];
  return {
    id: m.id, babak: m.babak, no: m.no, a: tA ? tA.nama : '', asalA: tA ? tA.asal : '', b: tB ? tB.nama : '', asalB: tB ? tB.asal : '',
    skorA: m.skorA, skorB: m.skorB, menang: m.menang ? (m.menang === m.a ? 'A' : 'B') : '', jadwal: m.jadwal, lokasi: m.lokasi, status: m.status,
  };
}

function daftar(data) {
  data = data || {};
  if (data.situs) throw new Error('Permintaan ditolak.'); // honeypot
  var cfg = bacaPengaturan_();
  var k = bacaKategori_().filter(function (x) { return x.kode === String(data.kategori || '').toUpperCase(); })[0];
  if (!k) throw new Error('Kategori tidak ditemukan.');
  if (k.status !== 'Buka') throw new Error('Pendaftaran ' + k.nama + ' sudah ditutup.');
  var nama = bersih_(data.nama, 40), kapten = bersih_(data.kapten, 60), asal = bersih_(data.asal, 60), wa = waValid_(data.wa);
  var maks = Number(cfg.maks_anggota) || 12;
  var anggota = String(data.anggota || '').split(/[\n,]/).map(function (s) { return bersih_(s, 40); }).filter(String);
  if (nama.length < 3) throw new Error('Nama tim minimal 3 huruf.');
  if (kapten.length < 3) throw new Error('Isi nama kapten / penanggung jawab.');
  if (!wa) throw new Error('Nomor WhatsApp tidak valid.');
  if (asal.length < 2) throw new Error('Isi asal tim (sekolah / desa / komunitas).');
  if (anggota.length > maks) throw new Error('Maksimal ' + maks + ' anggota per tim.');

  var cache = CacheService.getScriptCache(), kc = 'daftar_' + wa, n = Number(cache.get(kc) || 0);
  if (n >= 5) throw new Error('Terlalu banyak pendaftaran dari nomor ini. Coba lagi 1 jam lagi.');

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var semua = bacaTim_(), dipakai = semua.filter(function (t) { return t.kat === k.kode && TERPAKAI.indexOf(t.status) >= 0; });
    if (dipakai.length >= k.slot) throw new Error('Slot ' + k.nama + ' sudah penuh (' + k.slot + ' tim).');
    if (dipakai.some(function (t) { return kunciNama_(t.nama) === kunciNama_(nama); })) throw new Error('Nama tim "' + nama + '" sudah terdaftar di kategori ini.');
    if (dipakai.some(function (t) { return t.wa === wa; })) throw new Error('Nomor WA ini sudah mendaftarkan tim di kategori ini.');
    var ada = {}, id;
    semua.forEach(function (t) { ada[t.id] = true; });
    do { id = 'TM-' + acakKode_(5); } while (ada[id]);
    var kunci = acakKode_(6);
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.tim);
    sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_TIM.length).setNumberFormat('@').setValues([[
      id, Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'), k.kode, nama, kapten, wa, asal, anggota.join(', '), 'Menunggu', '', tanda_(kunci, id), '',
    ]]);
    SpreadsheetApp.flush();
    cache.put(kc, String(n + 1), 3600);
    return { id: id, kunci: kunci, nama: nama, kategori: k.nama, biaya: k.biaya, rekening: cfg.rekening || '', waAdmin: String(cfg.wa_admin || '').replace(/\D/g, '') };
  } finally {
    lock.releaseLock();
  }
}

function cekTim(id, kunci) {
  var cache = CacheService.getScriptCache(), kc = 'cek_' + String(id || '').slice(0, 20), n = Number(cache.get(kc) || 0);
  if (n >= 6) throw new Error('Terlalu banyak percobaan. Coba lagi 15 menit lagi.');
  id = String(id || '').trim().toUpperCase(); kunci = String(kunci || '').trim().toUpperCase();
  var t = bacaTim_().filter(function (x) { return x.id === id; })[0];
  if (!t || t.kunci !== tanda_(kunci, id)) { cache.put(kc, String(n + 1), 900); throw new Error('Kode tim atau kode akses tidak cocok.'); }
  var k = bacaKategori_().filter(function (x) { return x.kode === t.kat; })[0] || { nama: t.kat, biaya: 0 };
  var nm = {}; bacaTim_().forEach(function (x) { nm[x.id] = x.nama; });
  var ms = bacaMatch_(t.kat), total = ms.reduce(function (a, m) { return Math.max(a, m.babak); }, 0);
  var main = ms.filter(function (m) { return (m.a === t.id || m.b === t.id) && m.status !== 'BYE'; }).sort(function (a, b) { return a.babak - b.babak; }).map(function (m) {
    var lawan = m.a === t.id ? m.b : m.a;
    return {
      babak: namaBabak_(m.babak, total), lawan: nm[lawan] || 'Menunggu lawan', jadwal: m.jadwal, lokasi: m.lokasi, status: m.status,
      skor: m.status === 'Selesai' ? (m.a === t.id ? m.skorA + ' - ' + m.skorB : m.skorB + ' - ' + m.skorA) : '', menang: m.status === 'Selesai' ? m.menang === t.id : null,
    };
  });
  return { id: t.id, nama: t.nama, kapten: t.kapten, asal: t.asal, anggota: t.anggota, kategori: k.nama, biaya: k.biaya, status: t.status, catatan: t.catatan, pertandingan: main };
}

// ========================= Token admin =========================

function rahasia_() {
  var props = PropertiesService.getScriptProperties(), r = props.getProperty('RAHASIA');
  if (!r) { r = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('RAHASIA', r); }
  return r;
}

function tanda_(isi, extra) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(isi + '|' + extra, rahasia_())); }

function masukAdmin(password) {
  var cache = CacheService.getScriptCache(), gagal = Number(cache.get('gagal_admin') || 0);
  if (gagal >= 8) throw new Error('Terlalu banyak percobaan. Tunggu 15 menit.');
  if (String(password || '') !== String(bacaPengaturan_().password_admin || '')) { cache.put('gagal_admin', String(gagal + 1), 900); throw new Error('Password salah.'); }
  cache.remove('gagal_admin');
  var isi = 'admin.' + (Date.now() + 12 * 3600000);
  return isi + '.' + tanda_(isi, bacaPengaturan_().password_admin);
}

/** Password ikut ditandatangani: mengganti password di sheet langsung membatalkan sesi lama. */
function cek_(token) {
  var b = String(token || '').split('.');
  if (b.length !== 3 || b[0] !== 'admin' || tanda_(b[0] + '.' + b[1], bacaPengaturan_().password_admin) !== b[2]) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  if (Number(b[1]) < Date.now()) throw new Error('Sesi berakhir. Silakan masuk lagi.');
}

// ========================= Admin =========================

function getAdmin(token) {
  cek_(token);
  var cfg = bacaPengaturan_(), tim = bacaTim_(), ms = bacaMatch_();
  var kat = bacaKategori_().map(function (k) {
    var t = tim.filter(function (x) { return x.kat === k.kode; }), m = ms.filter(function (x) { return x.kat === k.kode && x.status !== 'BYE'; });
    return {
      kode: k.kode, nama: k.nama, slot: k.slot, biaya: k.biaya, status: k.status, adaBagan: m.length > 0 || ms.some(function (x) { return x.kat === k.kode; }),
      verif: t.filter(function (x) { return x.status === 'Terverifikasi'; }).length, menunggu: t.filter(function (x) { return x.status === 'Menunggu'; }).length,
      main: m.filter(function (x) { return x.status === 'Selesai'; }).length, total: m.length,
    };
  });
  var verif = tim.filter(function (t) { return t.status === 'Terverifikasi'; });
  return {
    event: cfg.nama_event || 'Turnamen', hariIni: hariIni_(), lokasi: cfg.lokasi || '', kategori: kat,
    angka: {
      tim: tim.filter(function (t) { return TERPAKAI.indexOf(t.status) >= 0; }).length, menunggu: tim.filter(function (t) { return t.status === 'Menunggu'; }).length,
      pemasukan: verif.reduce(function (a, t) { var k = kat.filter(function (x) { return x.kode === t.kat; })[0]; return a + (k ? k.biaya : 0); }, 0),
      sisaMatch: ms.filter(function (m) { return m.status === 'Belum' && m.a && m.b; }).length,
    },
    tim: tim.sort(function (a, b) { return a.dibuat < b.dibuat ? 1 : -1; }).map(function (t) {
      return { id: t.id, dibuat: t.dibuat, kat: t.kat, nama: t.nama, kapten: t.kapten, wa: t.wa, asal: t.asal, anggota: t.anggota, status: t.status, seed: t.seed, catatan: t.catatan };
    }),
  };
}

function setStatusTim(token, id, status, catatan) {
  cek_(token);
  if (['Terverifikasi', 'Ditolak', 'Menunggu'].indexOf(status) < 0) throw new Error('Status tidak valid.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var semua = bacaTim_(), t = semua.filter(function (x) { return x.id === id; })[0];
    if (!t) throw new Error('Tim tidak ditemukan.');
    if (bacaMatch_(t.kat).length) throw new Error('Bagan ' + t.kat + ' sudah dibuat. Reset bagan dulu untuk mengubah peserta.');
    if (status !== 'Ditolak' && TERPAKAI.indexOf(t.status) < 0) {
      var k = bacaKategori_().filter(function (x) { return x.kode === t.kat; })[0];
      var isi = semua.filter(function (x) { return x.kat === t.kat && TERPAKAI.indexOf(x.status) >= 0; }).length;
      if (k && isi >= k.slot) throw new Error('Slot kategori sudah penuh.');
    }
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.tim);
    sh.getRange(t.baris, 9).setValue(status);
    sh.getRange(t.baris, 12).setValue(bersih_(catatan, 160));
    SpreadsheetApp.flush();
    return { id: id, status: status };
  } finally {
    lock.releaseLock();
  }
}

function setSeed(token, id, seed) {
  cek_(token);
  var t = bacaTim_().filter(function (x) { return x.id === id; })[0];
  if (!t) throw new Error('Tim tidak ditemukan.');
  var s = Math.floor(Number(seed) || 0);
  if (s < 0 || s > 64) throw new Error('Seed 0 - 64 (0 = tanpa unggulan).');
  SpreadsheetApp.getActive().getSheetByName(SH.tim).getRange(t.baris, 10).setValue(s || '');
  return { id: id, seed: s };
}

function setStatusKategori_(kode, status) {
  var k = bacaKategori_().filter(function (x) { return x.kode === kode; })[0];
  if (k) SpreadsheetApp.getActive().getSheetByName(SH.kat).getRange(k.baris, 6).setValue(status);
}

function bukaTutup(token, kode, buka) {
  cek_(token);
  var k = bacaKategori_().filter(function (x) { return x.kode === kode; })[0];
  if (!k) throw new Error('Kategori tidak ditemukan.');
  if (k.status === 'Berjalan' || k.status === 'Selesai') throw new Error('Turnamen kategori ini sudah berjalan.');
  setStatusKategori_(kode, buka ? 'Buka' : 'Tutup');
  return { kode: kode, status: buka ? 'Buka' : 'Tutup' };
}

/**
 * Bagan gugur: tim terverifikasi diurutkan unggulan dulu, sisanya diacak.
 * Jumlah slot dibulatkan ke 2^n, kekurangan diisi BYE yang otomatis meloloskan lawannya.
 */
function buatBagan(token, kode) {
  cek_(token);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var k = bacaKategori_().filter(function (x) { return x.kode === kode; })[0];
    if (!k) throw new Error('Kategori tidak ditemukan.');
    if (bacaMatch_(kode).length) throw new Error('Bagan ' + k.nama + ' sudah ada.');
    var tim = bacaTim_().filter(function (t) { return t.kat === kode && t.status === 'Terverifikasi'; });
    if (tim.length < 2) throw new Error('Minimal 2 tim terverifikasi untuk membuat bagan.');
    var unggul = tim.filter(function (t) { return t.seed > 0; }).sort(function (a, b) { return a.seed - b.seed; });
    var lain = tim.filter(function (t) { return !(t.seed > 0); });
    for (var i = lain.length - 1; i > 0; i--) { var j = Math.floor(Math.random() * (i + 1)), x = lain[i]; lain[i] = lain[j]; lain[j] = x; }
    var urut = unggul.concat(lain), P = 2;
    while (P < urut.length) P *= 2;
    var total = Math.round(Math.log(P) / Math.LN2), pos = urutSeed_(P), rows = [], peta = {};
    for (var r = 1; r <= total; r++) {
      for (var no = 1; no <= P / Math.pow(2, r); no++) {
        var a = '', b = '';
        if (r === 1) { var sa = urut[pos[(no - 1) * 2] - 1], sb = urut[pos[(no - 1) * 2 + 1] - 1]; a = sa ? sa.id : ''; b = sb ? sb.id : ''; }
        var row = [kode + '-' + r + '-' + no, kode, r, no, a, b, '', '', '', '', '', 'Belum'];
        peta[r + '-' + no] = row; rows.push(row);
      }
    }
    // BYE babak 1 langsung meloloskan tim yang ada
    for (var n1 = 1; n1 <= P / 2; n1++) {
      var m = peta['1-' + n1];
      if (m[4] && m[5]) continue;
      m[11] = 'BYE'; m[8] = m[4] || m[5];
      var nx = peta['2-' + Math.ceil(n1 / 2)];
      if (nx && m[8]) nx[n1 % 2 ? 4 : 5] = m[8];
    }
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.match);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, KOL_MATCH.length).setNumberFormat('@').setValues(rows.map(function (x) { return x.map(String); }));
    setStatusKategori_(kode, 'Berjalan');
    SpreadsheetApp.flush();
    return { kode: kode, tim: tim.length, slot: P, babak: total, bye: P - tim.length };
  } finally {
    lock.releaseLock();
  }
}

/** Reset hanya diizinkan sebelum ada pertandingan yang dimainkan. */
function resetBagan(token, kode) {
  cek_(token);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ms = bacaMatch_(kode);
    if (!ms.length) throw new Error('Belum ada bagan.');
    if (ms.some(function (m) { return m.status === 'Selesai'; })) throw new Error('Sudah ada hasil pertandingan, bagan tidak bisa direset.');
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.match);
    ms.sort(function (a, b) { return b.baris - a.baris; }).forEach(function (m) { sh.deleteRow(m.baris); });
    setStatusKategori_(kode, 'Tutup');
    SpreadsheetApp.flush();
    return { kode: kode, dihapus: ms.length };
  } finally {
    lock.releaseLock();
  }
}

function getBaganAdmin(token, kode) {
  cek_(token);
  var b = getBagan(kode);
  b.babak.forEach(function (r) { r.match.forEach(function (m) { m.lokasiDefault = bacaPengaturan_().lokasi || ''; }); });
  return b;
}

/** Simpan skor; pemenang otomatis maju ke slot babak berikutnya. */
function setSkor(token, id, skorA, skorB, jadwal, lokasi) {
  cek_(token);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var m = bacaMatch_().filter(function (x) { return x.id === id; })[0];
    if (!m) throw new Error('Pertandingan tidak ditemukan.');
    if (m.status === 'BYE') throw new Error('Pertandingan BYE tidak punya skor.');
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.match);
    var jd = String(jadwal || '').trim();
    if (jd && !/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(jd)) throw new Error('Format jadwal: yyyy-mm-dd HH:mm.');
    sh.getRange(m.baris, 10, 1, 2).setValues([[jd, bersih_(lokasi, 60)]]);
    var kosong = (skorA === '' || skorA == null) && (skorB === '' || skorB == null);
    if (kosong) { SpreadsheetApp.flush(); return { id: id, status: m.status, jadwal: jd }; }
    if (!m.a || !m.b) throw new Error('Lawan belum lengkap.');
    var sa = Number(skorA), sb = Number(skorB);
    if (!(sa >= 0 && sb >= 0 && sa % 1 === 0 && sb % 1 === 0 && sa < 1000 && sb < 1000)) throw new Error('Skor harus angka bulat 0 atau lebih.');
    if (sa === sb) throw new Error('Sistem gugur tidak boleh seri. Masukkan hasil akhir termasuk adu penalti / perpanjangan.');
    var menang = sa > sb ? m.a : m.b;
    var semua = bacaMatch_(m.kat), total = semua.reduce(function (a, x) { return Math.max(a, x.babak); }, 0);
    var nx = semua.filter(function (x) { return x.babak === m.babak + 1 && x.no === Math.ceil(m.no / 2); })[0];
    if (nx && m.menang && m.menang !== menang && nx.status === 'Selesai') throw new Error('Babak berikutnya sudah dimainkan, pemenang tidak bisa diganti.');
    sh.getRange(m.baris, 7, 1, 3).setValues([[String(sa), String(sb), menang]]);
    sh.getRange(m.baris, 12).setValue('Selesai');
    if (nx) sh.getRange(nx.baris, m.no % 2 ? 5 : 6).setValue(menang);
    if (m.babak === total) setStatusKategori_(m.kat, 'Selesai');
    SpreadsheetApp.flush();
    return { id: id, status: 'Selesai', pemenang: menang, final: m.babak === total };
  } finally {
    lock.releaseLock();
  }
}

function eksporTim(token, kode) {
  cek_(token);
  var sel = function (v) { var s = String(v == null ? '' : v); if (/^[=+\-@]/.test(s)) s = "'" + s; return '"' + s.replace(/"/g, '""') + '"'; };
  var out = [['ID', 'Didaftarkan', 'Kategori', 'Nama Tim', 'Kapten', 'No WA', 'Asal', 'Anggota', 'Status', 'Seed', 'Catatan'].map(sel).join(';')];
  bacaTim_().filter(function (t) { return !kode || t.kat === kode; }).forEach(function (t) {
    out.push([t.id, t.dibuat, t.kat, t.nama, t.kapten, t.wa, t.asal, t.anggota, t.status, t.seed || '', t.catatan].map(sel).join(';'));
  });
  return out.join('\r\n');
}

// ========================= Data contoh =========================

function buatDataContoh() {
  setup();
  var ss = SpreadsheetApp.getActive(), shK = ss.getSheetByName(SH.kat), shT = ss.getSheetByName(SH.tim);
  if (shK.getLastRow() < 2) {
    shK.getRange(2, 1, 3, KOL_KAT.length).setValues([
      ['FUT', 'Futsal Pelajar SMA', 16, 250000, 'Maks 12 pemain, 2 x 15 menit', 'Tutup'],
      ['MLBB', 'Mobile Legends 5v5', 8, 100000, 'Best of 3, final Best of 5', 'Tutup'],
      ['BDM', 'Bulutangkis Ganda Putra', 16, 75000, 'Sistem rally point 21, rubber set', 'Buka'],
    ]);
  }
  var data = {
    FUT: [['SMAN 1 Purwokerto', 'Raka Aditya', 'Purwokerto'], ['SMAN 2 Purwokerto', 'Bima Santoso', 'Purwokerto'], ['SMA Muhammadiyah', 'Fikri Ramadhan', 'Purwokerto'],
      ['SMKN 1 Banyumas', 'Gilang Saputra', 'Banyumas'], ['SMAN 1 Sokaraja', 'Dafa Maulana', 'Sokaraja'], ['SMA Bruderan', 'Kevin Wijaya', 'Purwokerto'],
      ['SMAN 1 Baturraden', 'Rizky Hidayat', 'Baturraden'], ['SMK Telkom', 'Naufal Akbar', 'Purwokerto'], ['SMAN 1 Ajibarang', 'Yusuf Firmansyah', 'Ajibarang'],
      ['MAN 1 Banyumas', 'Hafiz Nur', 'Sokaraja'], ['SMAN 4 Purwokerto', 'Andre Kurniawan', 'Purwokerto'], ['SMKN 2 Purwokerto', 'Arya Pamungkas', 'Purwokerto']],
    MLBB: [['Garuda Esports', 'Dimas Prakoso', 'Purwokerto'], ['Satria Gaming', 'Ilham Fauzi', 'Banyumas'], ['Kopi Senja Squad', 'Bagas Wicaksono', 'Sokaraja'],
      ['Rajawali Muda', 'Rendi Saputra', 'Purbalingga'], ['Tempe Mendoan EVOS', 'Galih Permana', 'Purwokerto'], ['Baturraden Legends', 'Teguh Santoso', 'Baturraden'],
      ['Nusa Kambangan', 'Fajar Setiawan', 'Cilacap'], ['Serayu Five', 'Aldi Nugraha', 'Banjarnegara']],
    BDM: [['Rizal / Hendra', 'Rizal Maulana', 'PB Satria'], ['Agus / Bayu', 'Agus Salim', 'PB Jaya Raya'], ['Joko / Wahyu', 'Joko Susilo', 'PB Serayu'],
      ['Eko / Dedi', 'Eko Prasetyo', 'PB Garuda'], ['Ilham / Rafi', 'Ilham Ramadhan', 'PB Satria'], ['Yoga / Tegar', 'Yoga Pratama', 'PB Mandala'],
      ['Arif / Rudi', 'Arif Budiman', 'Karang Taruna Ledug'], ['Sigit / Anton', 'Sigit Purnomo', 'PB Wijaya'], ['Hadi / Fauzan', 'Hadi Kusuma', 'PB Kembaran']],
  };
  var rows = [], s = 11, hari = hariIni_();
  var rnd = function (n) { s = (Math.imul(s, 1103515245) + 12345) >>> 0; return (s >>> 8) % n; };
  Object.keys(data).forEach(function (kode) {
    data[kode].forEach(function (t, i) {
      var st = kode === 'BDM' && i >= 6 ? 'Menunggu' : 'Terverifikasi';
      rows.push(['TM-' + kode.charAt(0) + acakKode_(4), tambahHari_(hari, -18 + i) + ' 1' + rnd(10) + ':' + ('0' + rnd(60)).slice(-2), kode, t[0], t[1],
        '62813' + (2000000 + rnd(7999999)), t[2], kode === 'BDM' ? t[0].replace(' / ', ', ') : '', st, i < 4 && kode === 'FUT' ? String(i + 1) : '', tanda_('CONTOH', 'x'), '']);
    });
  });
  shT.getRange(shT.getLastRow() + 1, 1, rows.length, KOL_TIM.length).setNumberFormat('@').setValues(rows);
  SpreadsheetApp.flush();
  var tok = masukAdmin(bacaPengaturan_().password_admin);
  buatBagan(tok, 'FUT');
  buatBagan(tok, 'MLBB');
  // Hasil pertandingan contoh: FUT babak 1 selesai + 2 perempat final, MLBB sampai semifinal
  var main = function (kode, babak, hari) {
    bacaMatch_(kode).filter(function (m) { return m.babak === babak && m.status === 'Belum' && m.a && m.b; }).forEach(function (m, i) {
      var a = rnd(kode === 'MLBB' ? 3 : 6), b = rnd(kode === 'MLBB' ? 3 : 6);
      if (a === b) a++;
      setSkor(tok, m.id, a, b, hari + ' ' + (8 + i * 2 < 10 ? '0' : '') + (8 + i * 2) + ':00', kode === 'MLBB' ? 'Panggung Esports' : 'Lapangan ' + (i % 2 + 1));
    });
  };
  main('FUT', 1, tambahHari_(hari, -3));
  var pf = bacaMatch_('FUT').filter(function (m) { return m.babak === 2; });
  pf.slice(0, 2).forEach(function (m, i) { setSkor(tok, m.id, 2 + i, 1, tambahHari_(hari, -1) + ' 0' + (8 + i) + ':00', 'Lapangan 1'); });
  pf.slice(2).forEach(function (m, i) { setSkor(tok, m.id, '', '', hari + ' ' + (13 + i * 2) + ':00', 'Lapangan ' + (i + 1)); });
  main('MLBB', 1, tambahHari_(hari, -2));
  main('MLBB', 2, tambahHari_(hari, -1));
  bacaMatch_('MLBB').filter(function (m) { return m.babak === 3; }).forEach(function (m) { setSkor(tok, m.id, '', '', tambahHari_(hari, 5) + ' 19:00', 'Panggung Esports'); });
  return '3 kategori, ' + rows.length + ' tim, dan 2 bagan contoh dibuat.';
}
