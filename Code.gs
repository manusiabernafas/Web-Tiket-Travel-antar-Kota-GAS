/**
 * Travel Shuttle — landing page, cari jadwal, pilih kursi di denah armada, e-tiket boarding pass, manifest sopir.
 * Google Apps Script + Google Sheets. Dibuat oleh Papicode (papicode.id).
 *
 *   <url web app>             landing page + cari jadwal + pilih kursi + cek tiket
 *   <url web app>?page=admin  panel operator (password)
 */

var SH = { cfg: 'Pengaturan', rute: 'Rute', jadwal: 'Jadwal', armada: 'Armada', titik: 'Titik Jemput', book: 'Booking' };
var KOL_RUTE = ['Kode', 'Asal', 'Tujuan', 'Durasi Menit', 'Harga', 'Aktif'];
var KOL_JADWAL = ['Kode', 'Rute', 'Jam', 'Armada', 'Hari', 'Aktif'];
var KOL_ARMADA = ['Kode', 'Nama', 'Layout', 'Plat', 'Fasilitas'];
var KOL_TITIK = ['Kota', 'Nama Titik', 'Alamat'];
var KOL_BOOK = ['ID', 'Dibuat', 'Tanggal', 'Jadwal', 'Kursi', 'Penumpang', 'Pemesan', 'No HP', 'Titik Jemput', 'Total', 'Metode', 'Status', 'Naik', 'Catatan'];
var TZ = 'Asia/Jakarta';
var HURUF = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

function doGet(e) {
  var p = (e && e.parameter) || {};
  var page = p.page === 'admin' ? 'Admin' : 'Index';
  var t = HtmlService.createTemplateFromFile(page);
  t.urlApp = ScriptApp.getService().getUrl();
  var cfg = bacaPengaturan_();
  return t.evaluate()
    .setTitle((page === 'Admin' ? 'Operator · ' : '') + (cfg.nama_travel || 'Travel'))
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
      ['nama_travel', 'Arunika Shuttle', 'Nama travel'],
      ['tagline', 'Antar-kota nyaman, duduk di kursi pilihanmu.', 'Kalimat pendek di landing page'],
      ['wa_admin', '6281234567890', 'Nomor WA operator (format 62...)'],
      ['rekening', 'Mandiri 1370012345678 a.n. PT Arunika Trans', 'Tujuan transfer'],
      ['tutup_menit', '60', 'Pemesanan ditutup sekian menit sebelum berangkat'],
      ['batas_bayar_menit', '60', 'Kursi ditahan sekian menit untuk pembayaran'],
      ['maks_hari', '30', 'Bisa memesan sampai sekian hari ke depan'],
      ['maks_kursi', '6', 'Kursi maksimal per pemesanan'],
      ['password_admin', 'admin123', 'WAJIB DIGANTI. Untuk ?page=admin'],
    ];
    cfg.getRange(1, 1, isi.length, 3).setNumberFormat('@').setValues(isi);
    cfg.getRange('A1:C1').setFontWeight('bold').setBackground('#14213d').setFontColor('#fca311');
    cfg.setFrozenRows(1);
  }
  [[SH.rute, KOL_RUTE], [SH.jadwal, KOL_JADWAL], [SH.armada, KOL_ARMADA], [SH.titik, KOL_TITIK], [SH.book, KOL_BOOK]].forEach(function (h) {
    var sh = ss.getSheetByName(h[0]) || ss.insertSheet(h[0]);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, h[1].length).setValues([h[1]]).setFontWeight('bold').setBackground('#14213d').setFontColor('#fca311');
      sh.setFrozenRows(1);
    }
  });
  ss.getSheetByName(SH.rute).getRange('A:C').setNumberFormat('@');
  ss.getSheetByName(SH.jadwal).getRange('A:F').setNumberFormat('@');
  ss.getSheetByName(SH.armada).getRange('A:E').setNumberFormat('@');
  ss.getSheetByName(SH.titik).getRange('A:C').setNumberFormat('@');
  ss.getSheetByName(SH.book).getRange('A:I').setNumberFormat('@');
  ss.getSheetByName(SH.book).getRange('K:N').setNumberFormat('@');
  rahasia_();
  return 'Setup selesai. Isi Rute, Armada, Jadwal, dan Titik Jemput, lalu Deploy sebagai Web app.';
}

// ========================= Data =========================

function bacaPengaturan_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.cfg), cfg = {};
  if (!sh || sh.getLastRow() < 2) return cfg;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) { if (r[0]) cfg[String(r[0]).trim()] = teks_(r[1]); });
  return cfg;
}

function teks_(v) {
  if (v instanceof Date) return v.getFullYear() < 1901 ? Utilities.formatDate(v, TZ, 'HH:mm') : Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v == null ? '' : v).trim();
}

function baca_(nama, n) {
  var sh = SpreadsheetApp.getActive().getSheetByName(nama);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, n).getValues().map(function (r, i) { r.baris = i + 2; return r; });
}

function bacaRute_() { return baca_(SH.rute, KOL_RUTE.length).map(function (r) { return { kode: teks_(r[0]).toUpperCase(), asal: teks_(r[1]), tujuan: teks_(r[2]), durasi: Number(r[3]) || 0, harga: Number(r[4]) || 0, aktif: String(r[5]).toUpperCase() !== 'TIDAK' }; }).filter(function (x) { return x.kode && x.asal && x.tujuan && x.harga > 0; }); }
function bacaArmada_() { return baca_(SH.armada, KOL_ARMADA.length).map(function (r) { var l = parseLayout_(teks_(r[2])); return { kode: teks_(r[0]).toUpperCase(), nama: teks_(r[1]), layout: l.baris, kursi: l.kursi, plat: teks_(r[3]), fasilitas: teks_(r[4]) }; }).filter(function (x) { return x.kode && x.kursi.length; }); }
function bacaTitik_() { return baca_(SH.titik, KOL_TITIK.length).map(function (r) { return { kota: teks_(r[0]), nama: teks_(r[1]), alamat: teks_(r[2]) }; }).filter(function (x) { return x.kota && x.nama; }); }
function bacaJadwal_() {
  return baca_(SH.jadwal, KOL_JADWAL.length).map(function (r) {
    return { kode: teks_(r[0]).toUpperCase(), rute: teks_(r[1]).toUpperCase(), jam: teks_(r[2]), armada: teks_(r[3]).toUpperCase(),
      hari: String(teks_(r[4]) || '1,2,3,4,5,6,7').split(',').map(Number).filter(function (h) { return h >= 1 && h <= 7; }), aktif: String(r[5]).toUpperCase() !== 'TIDAK' };
  }).filter(function (x) { return x.kode && x.rute && /^\d{2}:\d{2}$/.test(x.jam); });
}
function bacaBooking_() {
  return baca_(SH.book, KOL_BOOK.length).map(function (r) {
    var p = []; try { p = JSON.parse(r[5] || '[]'); } catch (e) {}
    return { baris: r.baris, id: teks_(r[0]), dibuat: teks_(r[1]), tanggal: teks_(r[2]), jadwal: teks_(r[3]), kursi: teks_(r[4]).split(',').filter(String), penumpang: p,
      pemesan: teks_(r[6]), hp: teks_(r[7]), titik: teks_(r[8]), total: Number(r[9]) || 0, metode: teks_(r[10]), status: teks_(r[11]) || 'Menunggu', naik: teks_(r[12]).split(',').filter(String), catatan: teks_(r[13]) };
  }).filter(function (b) { return b.id; });
}

/** Layout armada: baris dipisah "|", sel dipisah ",". S = sopir, _ = lorong/kosong, angka = nomor kursi. */
function parseLayout_(s) {
  var baris = String(s || '').split('|').map(function (b) { return b.split(',').map(function (c) { return c.trim(); }); }).filter(function (b) { return b.length && b.join(''); });
  var kursi = [];
  baris.forEach(function (b) { b.forEach(function (c) { if (/^\d{1,2}[A-Z]?$/.test(c)) kursi.push(c); }); });
  return { baris: baris, kursi: kursi };
}

function hariIni_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function sekarang_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function tambahHari_(tgl, n) { return Utilities.formatDate(new Date(new Date(tgl + 'T12:00:00+07:00').getTime() + n * 86400000), TZ, 'yyyy-MM-dd'); }
function hariKe_(tgl) { return Number(Utilities.formatDate(new Date(tgl + 'T12:00:00+07:00'), TZ, 'u')); }
function waktuMs_(tgl, jam) { return new Date(tgl + 'T' + jam + ':00+07:00').getTime(); }
function jamTambah_(jam, menit) { var m = (+jam.slice(0, 2)) * 60 + (+jam.slice(3)) + menit; return { jam: ('0' + Math.floor(m / 60) % 24).slice(-2) + ':' + ('0' + m % 60).slice(-2), hariPlus: Math.floor(m / 1440) }; }
function bersih_(v, maks) { return String(v == null ? '' : v).replace(/[\u0000-\u001f<>]/g, '').replace(/\s+/g, ' ').trim().slice(0, maks); }
function acakKode_(n) { var s = ''; for (var i = 0; i < n; i++) s += HURUF.charAt(Math.floor(Math.random() * HURUF.length)); return s; }
function rp_(n) { return 'Rp' + String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }

/** Booking yang menahan kursi: Lunas, atau Menunggu yang belum lewat batas bayar. */
function menahan_(b, cfg) {
  if (b.status === 'Lunas') return true;
  if (b.status !== 'Menunggu') return false;
  return Date.now() - new Date(b.dibuat.replace(' ', 'T') + ':00+07:00').getTime() <= Math.max(5, Number(cfg.batas_bayar_menit) || 60) * 60000;
}
function statusTampil_(b, cfg) { return b.status === 'Menunggu' && !menahan_(b, cfg) ? 'Kedaluwarsa' : b.status; }

function terisi_(tanggal, jadwal, books, cfg) {
  var o = {};
  books.forEach(function (b) { if (b.tanggal === tanggal && b.jadwal === jadwal && menahan_(b, cfg)) b.kursi.forEach(function (k) { o[k] = b.status; }); });
  return o;
}

function perjalanan_(j, tanggal, rute, armada, books, cfg) {
  var r = rute[j.rute], a = armada[j.armada];
  if (!r || !a) return null;
  var isi = terisi_(tanggal, j.kode, books, cfg), tiba = jamTambah_(j.jam, r.durasi);
  var tutup = waktuMs_(tanggal, j.jam) - Math.max(0, Number(cfg.tutup_menit) || 60) * 60000;
  return {
    jadwal: j.kode, tanggal: tanggal, rute: r.kode, asal: r.asal, tujuan: r.tujuan, berangkat: j.jam, tiba: tiba.jam, tibaBesok: tiba.hariPlus > 0, durasi: r.durasi, harga: r.harga,
    armada: a.nama, fasilitas: a.fasilitas, totalKursi: a.kursi.length, sisa: a.kursi.filter(function (k) { return !isi[k]; }).length, buka: Date.now() < tutup,
  };
}

// ========================= Publik =========================

function getLanding() {
  var cfg = bacaPengaturan_(), rute = bacaRute_().filter(function (r) { return r.aktif; }), jadwal = bacaJadwal_().filter(function (j) { return j.aktif; });
  var kota = []; rute.forEach(function (r) { [r.asal, r.tujuan].forEach(function (k) { if (kota.indexOf(k) < 0) kota.push(k); }); });
  var books = bacaBooking_(), bulan = hariIni_().slice(0, 7);
  return {
    nama: cfg.nama_travel || 'Travel', tagline: cfg.tagline || '', wa: String(cfg.wa_admin || '').replace(/\D/g, ''), hariIni: hariIni_(), maksHari: Math.max(1, Number(cfg.maks_hari) || 30),
    maksKursi: Math.max(1, Number(cfg.maks_kursi) || 6), tutupMenit: Number(cfg.tutup_menit) || 60, kota: kota.sort(),
    rute: rute.map(function (r) {
      var js = jadwal.filter(function (j) { return j.rute === r.kode; }).map(function (j) { return j.jam; }).sort();
      return { kode: r.kode, asal: r.asal, tujuan: r.tujuan, durasi: r.durasi, harga: r.harga, jadwal: js };
    }).filter(function (r) { return r.jadwal.length; }),
    armada: bacaArmada_().map(function (a) { return { nama: a.nama, kursi: a.kursi.length, fasilitas: a.fasilitas }; }),
    titik: bacaTitik_(),
    angka: { penumpangBulan: books.filter(function (b) { return b.status === 'Lunas' && b.tanggal.slice(0, 7) === bulan; }).reduce(function (a, b) { return a + b.kursi.length; }, 0), rute: rute.length, keberangkatan: jadwal.length },
  };
}

function cariJadwal(asal, tujuan, tanggal) {
  var cfg = bacaPengaturan_(), hari = hariIni_();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(tanggal)) || tambahHari_(tanggal, 0) !== tanggal) throw new Error('Tanggal tidak valid.');
  if (tanggal < hari) throw new Error('Tanggal sudah lewat.');
  if (tanggal > tambahHari_(hari, Math.max(1, Number(cfg.maks_hari) || 30))) throw new Error('Pemesanan paling lambat ' + (Number(cfg.maks_hari) || 30) + ' hari ke depan.');
  var rute = {}, armada = {}, books = bacaBooking_(), hk = hariKe_(tanggal);
  bacaRute_().forEach(function (r) { if (r.aktif) rute[r.kode] = r; }); bacaArmada_().forEach(function (a) { armada[a.kode] = a; });
  return bacaJadwal_().filter(function (j) { var r = rute[j.rute]; return j.aktif && r && r.asal === asal && r.tujuan === tujuan && j.hari.indexOf(hk) >= 0; })
    .map(function (j) { return perjalanan_(j, tanggal, rute, armada, books, cfg); }).filter(Boolean).sort(function (a, b) { return a.berangkat < b.berangkat ? -1 : 1; });
}

/** Denah kursi: hanya status terisi, tanpa nama penumpang. */
function getDenah(tanggal, jadwal) {
  var cfg = bacaPengaturan_(), j = bacaJadwal_().filter(function (x) { return x.kode === jadwal && x.aktif; })[0];
  if (!j) throw new Error('Jadwal tidak ditemukan.');
  if (j.hari.indexOf(hariKe_(tanggal)) < 0) throw new Error('Jadwal ini tidak berangkat di tanggal tersebut.');
  var rute = {}, armada = {}; bacaRute_().forEach(function (r) { rute[r.kode] = r; }); bacaArmada_().forEach(function (a) { armada[a.kode] = a; });
  var books = bacaBooking_(), info = perjalanan_(j, tanggal, rute, armada, books, cfg);
  if (!info) throw new Error('Armada atau rute jadwal ini belum diatur.');
  var isi = terisi_(tanggal, j.kode, books, cfg);
  info.layout = armada[j.armada].layout; info.terisi = Object.keys(isi);
  info.titik = bacaTitik_().filter(function (t) { return t.kota === info.asal; });
  return info;
}

function pesan(data) {
  data = data || {};
  if (data.situs) throw new Error('Permintaan ditolak.'); // honeypot
  var cfg = bacaPengaturan_(), hari = hariIni_(), tanggal = String(data.tanggal || ''), jadwal = String(data.jadwal || '').toUpperCase();
  var kursi = (Array.isArray(data.kursi) ? data.kursi : []).map(String), maks = Math.max(1, Number(cfg.maks_kursi) || 6);
  var nama = bersih_(data.nama, 60), hp = String(data.hp || '').replace(/\D/g, '').replace(/^0/, '62'), metode = ['Transfer', 'QRIS', 'Bayar di loket'].indexOf(data.metode) >= 0 ? data.metode : '';
  if (!kursi.length) throw new Error('Pilih minimal satu kursi.');
  if (kursi.length > maks) throw new Error('Maksimal ' + maks + ' kursi per pemesanan.');
  if (kursi.some(function (k, i) { return kursi.indexOf(k) !== i; })) throw new Error('Kursi dobel.');
  if (nama.length < 3) throw new Error('Isi nama pemesan.');
  if (!/^62\d{8,13}$/.test(hp)) throw new Error('Nomor WhatsApp tidak valid.');
  if (!metode) throw new Error('Pilih metode pembayaran.');
  var penumpang = kursi.map(function (k, i) {
    var p = (data.penumpang || [])[i] || {}, n = bersih_(p.nama, 60);
    if (n.length < 2) throw new Error('Isi nama penumpang kursi ' + k + '.');
    return { kursi: k, nama: n };
  });
  var cache = CacheService.getScriptCache(), kc = 'pesan_' + hp, n = Number(cache.get(kc) || 0);
  if (n >= 5) throw new Error('Terlalu banyak pemesanan dari nomor ini. Hubungi operator lewat WhatsApp.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var denah = getDenah(tanggal, jadwal);
    if (tanggal < hari || !denah.buka) throw new Error('Pemesanan untuk keberangkatan ini sudah ditutup (' + (Number(cfg.tutup_menit) || 60) + ' menit sebelum berangkat).');
    if (tanggal > tambahHari_(hari, Math.max(1, Number(cfg.maks_hari) || 30))) throw new Error('Tanggal terlalu jauh.');
    var semua = []; denah.layout.forEach(function (b) { b.forEach(function (c) { if (/^\d/.test(c)) semua.push(c); }); });
    kursi.forEach(function (k) {
      if (semua.indexOf(k) < 0) throw new Error('Kursi ' + bersih_(k, 4) + ' tidak ada di armada ini.');
      if (denah.terisi.indexOf(k) >= 0) throw new Error('Kursi ' + k + ' baru saja dipesan orang lain. Pilih kursi lain.');
    });
    var titik = denah.titik.filter(function (t) { return t.nama === data.titik; })[0];
    if (denah.titik.length && !titik) throw new Error('Pilih titik jemput.');
    var ada = {}, id; bacaBooking_().forEach(function (b) { ada[b.id] = 1; });
    do { id = 'TR' + acakKode_(6); } while (ada[id]);
    var total = denah.harga * kursi.length, sh = SpreadsheetApp.getActive().getSheetByName(SH.book);
    sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_BOOK.length).setNumberFormat('@').setValues([[
      id, sekarang_(), tanggal, jadwal, kursi.join(','), JSON.stringify(penumpang), nama, hp, titik ? titik.nama : '', String(total), metode, 'Menunggu', '', bersih_(data.catatan, 160),
    ]]);
    SpreadsheetApp.flush();
    cache.put(kc, String(n + 1), 3600);
    return { id: id, tiket: tiketPublik_(bacaBooking_().filter(function (b) { return b.id === id; })[0], cfg), batasMenit: Math.max(5, Number(cfg.batas_bayar_menit) || 60), rekening: metode === 'Transfer' ? cfg.rekening || '' : '', wa: String(cfg.wa_admin || '').replace(/\D/g, '') };
  } finally {
    lock.releaseLock();
  }
}

function tiketPublik_(b, cfg) {
  var j = bacaJadwal_().filter(function (x) { return x.kode === b.jadwal; })[0] || {}, r = bacaRute_().filter(function (x) { return x.kode === j.rute; })[0] || {}, a = bacaArmada_().filter(function (x) { return x.kode === j.armada; })[0] || {};
  var t = bacaTitik_().filter(function (x) { return x.nama === b.titik; })[0];
  var tiba = j.jam ? jamTambah_(j.jam, r.durasi || 0) : { jam: '', hariPlus: 0 };
  return { id: b.id, tanggal: b.tanggal, berangkat: j.jam || '', tiba: tiba.jam, tibaBesok: tiba.hariPlus > 0, asal: r.asal || '', tujuan: r.tujuan || '', armada: a.nama || '', plat: b.status === 'Lunas' ? a.plat || '' : '',
    penumpang: b.penumpang, pemesan: b.pemesan.split(' ')[0], titik: t ? t.nama + (t.alamat ? ' (' + t.alamat + ')' : '') : b.titik, total: b.total, metode: b.metode, status: statusTampil_(b, cfg), naik: b.naik };
}

/** Cek tiket: kode booking + 4 digit HP. */
function cekTiket(id, empat) {
  id = String(id || '').trim().toUpperCase(); empat = String(empat || '').replace(/\D/g, '');
  var cache = CacheService.getScriptCache(), kc = 'cek_' + id.slice(0, 20), n = Number(cache.get(kc) || 0);
  if (n >= 6) throw new Error('Terlalu banyak percobaan. Coba lagi 15 menit lagi.');
  var b = bacaBooking_().filter(function (x) { return x.id === id; })[0];
  if (!b || empat.length !== 4 || b.hp.slice(-4) !== empat) { cache.put(kc, String(n + 1), 900); throw new Error('Kode booking atau 4 digit HP tidak cocok.'); }
  return tiketPublik_(b, bacaPengaturan_());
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

// ========================= Operator =========================

/** Semua keberangkatan di satu tanggal + manifest penumpang. */
function getOperator(token, tanggal) {
  cek_(token);
  var cfg = bacaPengaturan_(), hari = hariIni_();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(tanggal || ''))) tanggal = hari;
  var rute = {}, armada = {}, books = bacaBooking_(), hk = hariKe_(tanggal);
  bacaRute_().forEach(function (r) { rute[r.kode] = r; }); bacaArmada_().forEach(function (a) { armada[a.kode] = a; });
  var trips = bacaJadwal_().filter(function (j) { return j.aktif && j.hari.indexOf(hk) >= 0; }).map(function (j) {
    var info = perjalanan_(j, tanggal, rute, armada, books, cfg);
    if (!info) return null;
    info.plat = armada[j.armada].plat;
    info.manifest = books.filter(function (b) { return b.tanggal === tanggal && b.jadwal === j.kode && (b.status === 'Lunas' || b.status === 'Menunggu'); }).map(function (b) {
      return { id: b.id, pemesan: b.pemesan, hp: b.hp, titik: b.titik, penumpang: b.penumpang, total: b.total, metode: b.metode, status: statusTampil_(b, cfg), naik: b.naik, catatan: b.catatan, dibuat: b.dibuat };
    }).sort(function (a, b) { return a.titik === b.titik ? (a.penumpang[0].kursi - b.penumpang[0].kursi) : (a.titik < b.titik ? -1 : 1); });
    info.terisiLunas = info.manifest.filter(function (m) { return m.status === 'Lunas'; }).reduce(function (a, m) { return a + m.penumpang.length; }, 0);
    return info;
  }).filter(Boolean).sort(function (a, b) { return a.berangkat === b.berangkat ? (a.rute < b.rute ? -1 : 1) : (a.berangkat < b.berangkat ? -1 : 1); });
  var semua = trips.reduce(function (a, t) { return a + t.totalKursi; }, 0), lunas = trips.reduce(function (a, t) { return a + t.terisiLunas; }, 0);
  return {
    nama: cfg.nama_travel || 'Travel', hariIni: hari, tanggal: tanggal, trips: trips,
    angka: {
      keberangkatan: trips.length, penumpang: lunas, okupansi: semua ? Math.round(lunas / semua * 100) : 0,
      omzet: books.filter(function (b) { return b.tanggal === tanggal && b.status === 'Lunas'; }).reduce(function (a, b) { return a + b.total; }, 0),
      menunggu: books.filter(function (b) { return b.status === 'Menunggu' && menahan_(b, cfg); }).length,
    },
  };
}

function setBooking(token, id, aksi) {
  cek_(token);
  var cfg = bacaPengaturan_();
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var all = bacaBooking_(), b = all.filter(function (x) { return x.id === id; })[0];
    if (!b) throw new Error('Booking tidak ditemukan.');
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.book);
    if (aksi === 'lunas') {
      if (b.status === 'Lunas') throw new Error('Sudah lunas.');
      if (b.status !== 'Menunggu') throw new Error('Booking ini sudah ' + b.status.toLowerCase() + '.');
      if (!menahan_(b, cfg)) {
        // Kursi sudah dilepas: pastikan tidak diambil orang lain sebelum melunasi
        var isi = terisi_(b.tanggal, b.jadwal, all.filter(function (x) { return x.id !== b.id; }), cfg);
        var tabrak = b.kursi.filter(function (k) { return isi[k]; });
        if (tabrak.length) throw new Error('Kursi ' + tabrak.join(', ') + ' sudah dipesan orang lain setelah booking ini kedaluwarsa.');
      }
      sh.getRange(b.baris, 12).setValue('Lunas');
    } else if (aksi === 'batal') {
      if (b.status === 'Batal') throw new Error('Sudah dibatalkan.');
      sh.getRange(b.baris, 12).setValue('Batal');
    } else throw new Error('Aksi tidak valid.');
    SpreadsheetApp.flush();
    return { id: id, status: aksi === 'lunas' ? 'Lunas' : 'Batal' };
  } finally {
    lock.releaseLock();
  }
}

/** Check-in penumpang per kursi (sopir menandai yang sudah naik). */
function naik(token, id, kursi, ya) {
  cek_(token);
  var b = bacaBooking_().filter(function (x) { return x.id === id; })[0];
  if (!b) throw new Error('Booking tidak ditemukan.');
  if (b.status !== 'Lunas') throw new Error('Hanya penumpang lunas yang bisa check-in.');
  if (b.kursi.indexOf(String(kursi)) < 0) throw new Error('Kursi bukan milik booking ini.');
  var set = b.naik.filter(function (k) { return k !== String(kursi); });
  if (ya) set.push(String(kursi));
  SpreadsheetApp.getActive().getSheetByName(SH.book).getRange(b.baris, 13).setValue(set.join(','));
  return { id: id, naik: set };
}

function getLaporan(token) {
  cek_(token);
  var hari = hariIni_(), dari = tambahHari_(hari, -29), books = bacaBooking_().filter(function (b) { return b.status === 'Lunas' && b.tanggal >= dari && b.tanggal <= hari; });
  var jd = {}; bacaJadwal_().forEach(function (j) { jd[j.kode] = j; });
  var rt = {}; bacaRute_().forEach(function (r) { rt[r.kode] = r; });
  var perHari = [], t = dari;
  while (t <= hari) { var tt = t; perHari.push({ tanggal: t, penumpang: books.filter(function (b) { return b.tanggal === tt; }).reduce(function (a, b) { return a + b.kursi.length; }, 0), omzet: books.filter(function (b) { return b.tanggal === tt; }).reduce(function (a, b) { return a + b.total; }, 0) }); t = tambahHari_(t, 1); }
  var perRute = {};
  books.forEach(function (b) { var j = jd[b.jadwal] || {}, r = rt[j.rute] || {}; var k = perRute[j.rute] || (perRute[j.rute] = { rute: (r.asal || '?') + ' - ' + (r.tujuan || '?'), penumpang: 0, omzet: 0 }); k.penumpang += b.kursi.length; k.omzet += b.total; });
  var jam = {};
  books.forEach(function (b) { var j = jd[b.jadwal]; if (j) jam[j.jam] = (jam[j.jam] || 0) + b.kursi.length; });
  return {
    perHari: perHari, angka: { penumpang: perHari.reduce(function (a, d) { return a + d.penumpang; }, 0), omzet: perHari.reduce(function (a, d) { return a + d.omzet; }, 0), booking: books.length },
    rute: Object.keys(perRute).map(function (k) { return perRute[k]; }).sort(function (a, b) { return b.omzet - a.omzet; }),
    jam: Object.keys(jam).sort().map(function (k) { return { jam: k, penumpang: jam[k] }; }),
  };
}

function eksporManifest(token, tanggal) {
  cek_(token);
  var sel = function (v) { var s = String(v == null ? '' : v); if (/^[=+\-@]/.test(s)) s = "'" + s; return '"' + s.replace(/"/g, '""') + '"'; };
  var o = getOperator(token, tanggal), out = [['Tanggal', 'Berangkat', 'Rute', 'Armada', 'Plat', 'Kode Booking', 'Kursi', 'Penumpang', 'Pemesan', 'No HP', 'Titik Jemput', 'Status', 'Naik', 'Catatan'].map(sel).join(';')];
  o.trips.forEach(function (t) { t.manifest.forEach(function (m) { m.penumpang.forEach(function (p) { out.push([o.tanggal, t.berangkat, t.asal + ' - ' + t.tujuan, t.armada, t.plat, m.id, p.kursi, p.nama, m.pemesan, m.hp, m.titik, m.status, m.naik.indexOf(p.kursi) >= 0 ? 'Ya' : '', m.catatan].map(sel).join(';')); }); }); });
  return out.join('\r\n');
}

// ========================= Data contoh =========================

function buatDataContoh() {
  setup();
  var ss = SpreadsheetApp.getActive(), hari = hariIni_(), s = 29;
  var rnd = function (n) { s = (Math.imul(s, 1103515245) + 12345) >>> 0; return (s >>> 8) % n; };
  var put = function (nama, rows, n) { var sh = ss.getSheetByName(nama); if (sh.getLastRow() < 2) sh.getRange(2, 1, rows.length, n).setNumberFormat('@').setValues(rows.map(function (r) { return r.map(String); })); };
  put(SH.armada, [
    ['HIACE', 'Toyota Hiace Premio', 'S,_,1|2,_,3|4,5,6|7,8,9|10,11,12|13,14,_', 'AB 7123 KL', 'AC, reclining seat, USB charger, bagasi 15 kg'],
    ['ELF', 'Isuzu Elf Long', 'S,_,1|2,3,_,4|5,6,_,7|8,9,_,10|11,12,_,13|14,15,16,17', 'H 7541 OP', 'AC, kursi lega, bagasi 20 kg'],
    ['VIP', 'Hiace Luxury 9 Kursi', 'S,_,1|2,_,3|4,_,5|6,_,7|8,9,_', 'AB 1001 VIP', 'Captain seat, WiFi, snack, air mineral'],
  ], KOL_ARMADA.length);
  put(SH.rute, [
    ['YK-SMG', 'Yogyakarta', 'Semarang', 210, 110000, 'YA'], ['SMG-YK', 'Semarang', 'Yogyakarta', 210, 110000, 'YA'],
    ['YK-SOL', 'Yogyakarta', 'Solo', 120, 75000, 'YA'], ['SOL-YK', 'Solo', 'Yogyakarta', 120, 75000, 'YA'],
    ['YK-JKT', 'Yogyakarta', 'Jakarta', 540, 260000, 'YA'], ['JKT-YK', 'Jakarta', 'Yogyakarta', 540, 260000, 'YA'],
    ['SMG-SOL', 'Semarang', 'Solo', 150, 85000, 'YA'], ['SOL-SMG', 'Solo', 'Semarang', 150, 85000, 'YA'],
  ], KOL_RUTE.length);
  put(SH.jadwal, [
    ['YS06', 'YK-SMG', '06:00', 'HIACE', '1,2,3,4,5,6,7', 'YA'], ['YS10', 'YK-SMG', '10:00', 'HIACE', '1,2,3,4,5,6,7', 'YA'], ['YS15', 'YK-SMG', '15:00', 'ELF', '1,2,3,4,5,6,7', 'YA'], ['YS19', 'YK-SMG', '19:00', 'VIP', '5,6,7', 'YA'],
    ['SY07', 'SMG-YK', '07:00', 'HIACE', '1,2,3,4,5,6,7', 'YA'], ['SY13', 'SMG-YK', '13:00', 'ELF', '1,2,3,4,5,6,7', 'YA'], ['SY18', 'SMG-YK', '18:00', 'HIACE', '1,2,3,4,5,6,7', 'YA'],
    ['YO08', 'YK-SOL', '08:00', 'HIACE', '1,2,3,4,5,6,7', 'YA'], ['YO14', 'YK-SOL', '14:00', 'HIACE', '1,2,3,4,5,6,7', 'YA'], ['OY09', 'SOL-YK', '09:00', 'HIACE', '1,2,3,4,5,6,7', 'YA'], ['OY16', 'SOL-YK', '16:00', 'HIACE', '1,2,3,4,5,6,7', 'YA'],
    ['YJ19', 'YK-JKT', '19:00', 'VIP', '1,2,3,4,5,6,7', 'YA'], ['JY20', 'JKT-YK', '20:00', 'VIP', '1,2,3,4,5,6,7', 'YA'],
    ['SO09', 'SMG-SOL', '09:00', 'HIACE', '1,2,3,4,5,6,7', 'YA'], ['OS15', 'SOL-SMG', '15:00', 'HIACE', '1,2,3,4,5,6,7', 'YA'],
  ], KOL_JADWAL.length);
  put(SH.titik, [
    ['Yogyakarta', 'Pool Jombor', 'Jl. Magelang Km 6'], ['Yogyakarta', 'Tugu Station', 'Depan Stasiun Tugu sisi utara'], ['Yogyakarta', 'Bandara YIA', 'Area drop-off terminal'],
    ['Semarang', 'Pool Banyumanik', 'Jl. Setiabudi 120'], ['Semarang', 'Simpang Lima', 'Depan Matahari Simpang Lima'],
    ['Solo', 'Pool Kartasura', 'Jl. Ahmad Yani 45'], ['Solo', 'Stasiun Balapan', 'Pintu selatan'],
    ['Jakarta', 'Pool Cawang', 'Jl. MT Haryono Kav. 9'], ['Jakarta', 'Blok M', 'Terminal Blok M jalur 2'],
  ], KOL_TITIK.length);
  var jadwal = bacaJadwal_(), rute = {}, armada = {}, titik = bacaTitik_(); bacaRute_().forEach(function (r) { rute[r.kode] = r; }); bacaArmada_().forEach(function (a) { armada[a.kode] = a; });
  var depan = ['Andi', 'Bella', 'Citra', 'Dodi', 'Eka', 'Fajar', 'Gita', 'Hadi', 'Intan', 'Joko', 'Kiki', 'Lina', 'Made', 'Nina', 'Oscar', 'Putri', 'Rangga', 'Sari', 'Tono', 'Uli', 'Vina', 'Wawan', 'Yudi', 'Zahra'];
  var blk = ['Saputra', 'Lestari', 'Wijaya', 'Kusuma', 'Pratama', 'Santoso', 'Wulandari', 'Nugroho', 'Hidayat', 'Permata'];
  var rows = [], kini = sekarang_();
  for (var d = -29; d <= 6; d++) {
    var tgl = tambahHari_(hari, d), hk = hariKe_(tgl);
    jadwal.filter(function (j) { return j.hari.indexOf(hk) >= 0; }).forEach(function (j) {
      var a = armada[j.armada], r = rute[j.rute], kursi = a.kursi.slice();
      var target = Math.round(kursi.length * (d > 0 ? Math.max(0.15, 0.7 - d * 0.1) : 0.55 + rnd(40) / 100) * (hk >= 5 ? 1.1 : 1));
      var pakai = 0, guard = 0;
      while (pakai < Math.min(target, kursi.length) && guard++ < 30) {
        var n = Math.min(1 + rnd(3), kursi.length - pakai), ambil = [];
        for (var i = 0; i < n; i++) { var idx = rnd(kursi.length); ambil.push(kursi.splice(idx, 1)[0]); }
        pakai += n;
        var p0 = depan[rnd(depan.length)] + ' ' + blk[rnd(blk.length)], tk = titik.filter(function (t) { return t.kota === r.asal; });
        var dibuat = tambahHari_(tgl, -1 - rnd(5)) + ' ' + ('0' + (7 + rnd(14))).slice(-2) + ':' + ('0' + rnd(60)).slice(-2);
        if (dibuat > kini) dibuat = Utilities.formatDate(new Date(Date.now() - (5 + rnd(50)) * 60000), TZ, 'yyyy-MM-dd HH:mm');
        var status = d < 0 ? (rnd(25) === 0 ? 'Batal' : 'Lunas') : (rnd(5) === 0 ? 'Menunggu' : 'Lunas');
        var pen = ambil.map(function (k, x) { return { kursi: k, nama: x === 0 ? p0 : depan[rnd(depan.length)] + ' ' + p0.split(' ')[1] }; });
        rows.push(['TR' + acakKode_(6), dibuat, tgl, j.kode, ambil.join(','), JSON.stringify(pen), p0, '62812' + (5500000 + rows.length * 271), tk.length ? tk[rnd(tk.length)].nama : '', String(r.harga * ambil.length),
          ['Transfer', 'Transfer', 'QRIS', 'Bayar di loket'][rnd(4)], status, d < 0 && status === 'Lunas' ? ambil.join(',') : '', rnd(8) === 0 ? 'Bawa koper besar' : '']);
      }
    });
  }
  var shB = ss.getSheetByName(SH.book);
  if (rows.length) shB.getRange(shB.getLastRow() + 1, 1, rows.length, KOL_BOOK.length).setNumberFormat('@').setValues(rows);
  SpreadsheetApp.flush();
  return Object.keys(rute).length + ' rute, ' + jadwal.length + ' jadwal, ' + Object.keys(armada).length + ' armada, dan ' + rows.length + ' booking contoh dibuat.';
}
