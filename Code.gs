/**
 * Lapakita — marketplace multi-toko, checkout langsung ke WhatsApp penjual.
 * Google Apps Script + Google Sheets. Dibuat oleh Papicode (papicode.id).
 *
 *   <url web app>                halaman pasar: cari produk, kategori, lapak, keranjang per toko, cek pesanan, daftar jadi penjual
 *   <url web app>?toko=<id>      langsung membuka halaman satu lapak
 *   <url web app>?page=penjual   panel penjual (ID toko + PIN): produk, stok, pesanan masuk, profil lapak
 *   <url web app>?page=admin     panel pengelola pasar (password): setujui lapak, unggulan, semua pesanan, CSV
 */

var SH = { cfg: 'Pengaturan', kat: 'Kategori', toko: 'Toko', produk: 'Produk', order: 'Pesanan' };
var KOL_KAT = ['Kode', 'Nama', 'Ikon', 'Warna', 'Urut'];
var KOL_TOKO = ['ID', 'Nama Toko', 'Pemilik', 'No WA', 'Kota', 'Kecamatan', 'Deskripsi', 'Kategori', 'Jam Buka', 'Layanan', 'Logo', 'PIN Hash', 'Status', 'Unggulan', 'Terdaftar'];
var KOL_PRODUK = ['ID', 'Toko', 'Nama', 'Kategori', 'Harga', 'Harga Coret', 'Satuan', 'Stok', 'Varian', 'Deskripsi', 'Gambar', 'Aktif', 'Dibuat'];
var KOL_ORDER = ['ID', 'Dibuat', 'Toko', 'Nama', 'No HP', 'Pengambilan', 'Alamat', 'Catatan', 'Item', 'Total', 'Status', 'Diperbarui'];
var STATUS = ['Baru', 'Diproses', 'Selesai', 'Batal'];
var LAYANAN = ['Antar', 'Ambil di tempat', 'Kirim ekspedisi', 'COD'];
var IKON = ['makanan', 'minuman', 'kue', 'fashion', 'kerajinan', 'kecantikan', 'tanaman', 'rumah', 'gadget', 'anak', 'jasa', 'lainnya'];
var TZ = 'Asia/Jakarta';
var HURUF = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

function doGet(e) {
  var p = (e && e.parameter) || {};
  var page = p.page === 'admin' ? 'Admin' : p.page === 'penjual' ? 'Penjual' : 'Index';
  var t = HtmlService.createTemplateFromFile(page);
  t.urlApp = ScriptApp.getService().getUrl();
  t.tokoAwal = String(p.toko || '').toLowerCase().replace(/[^a-z0-9-]/g, '').slice(0, 40);
  t.cekAwal = String(p.cek || '').toUpperCase().replace(/[^A-Z0-9-]/g, '').slice(0, 12);
  var cfg = bacaPengaturan_();
  return t.evaluate()
    .setTitle((page === 'Admin' ? 'Pengelola · ' : page === 'Penjual' ? 'Panel Penjual · ' : '') + (cfg.nama_pasar || 'Lapakita'))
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
      ['nama_pasar', 'Lapakita', 'Nama marketplace'],
      ['tagline', 'Belanja dari lapak tetangga, pesan langsung ke WhatsApp penjualnya.', 'Kalimat utama di halaman depan'],
      ['wilayah', 'Yogyakarta & sekitarnya', 'Wilayah layanan pasar'],
      ['wa_admin', '6281234567890', 'Nomor WA pengelola (format 62...) untuk pertanyaan & pendaftaran'],
      ['maks_produk_toko', '60', 'Batas jumlah produk per lapak'],
      ['setujui_otomatis', 'TIDAK', 'YA = lapak baru langsung aktif tanpa persetujuan admin'],
      ['password_admin', 'admin123', 'WAJIB DIGANTI. Untuk ?page=admin'],
    ];
    cfg.getRange(1, 1, isi.length, 3).setNumberFormat('@').setValues(isi);
    cfg.getRange('A1:C1').setFontWeight('bold').setBackground('#1c1a17').setFontColor('#ffd23f');
    cfg.setFrozenRows(1);
  }
  [[SH.kat, KOL_KAT], [SH.toko, KOL_TOKO], [SH.produk, KOL_PRODUK], [SH.order, KOL_ORDER]].forEach(function (h) {
    var sh = ss.getSheetByName(h[0]) || ss.insertSheet(h[0]);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, h[1].length).setValues([h[1]]).setFontWeight('bold').setBackground('#1c1a17').setFontColor('#ffd23f');
      sh.setFrozenRows(1);
    }
  });
  ss.getSheetByName(SH.kat).getRange('A:D').setNumberFormat('@');
  ss.getSheetByName(SH.toko).getRange('A:O').setNumberFormat('@');
  ss.getSheetByName(SH.produk).getRange('A:D').setNumberFormat('@');
  ss.getSheetByName(SH.produk).getRange('G:G').setNumberFormat('@');
  ss.getSheetByName(SH.produk).getRange('I:M').setNumberFormat('@');
  ss.getSheetByName(SH.order).getRange('A:I').setNumberFormat('@');
  ss.getSheetByName(SH.order).getRange('K:L').setNumberFormat('@');
  var shK = ss.getSheetByName(SH.kat);
  if (shK.getLastRow() < 2) shK.getRange(2, 1, 10, KOL_KAT.length).setNumberFormat('@').setValues([
    ['MKN', 'Makanan', 'makanan', '#e8553a', '1'], ['MNM', 'Minuman', 'minuman', '#2f6db0', '2'], ['KUE', 'Kue & Camilan', 'kue', '#f2a93b', '3'],
    ['FSH', 'Fashion', 'fashion', '#7a3e65', '4'], ['KRJ', 'Kerajinan', 'kerajinan', '#a0612e', '5'], ['KCN', 'Kecantikan', 'kecantikan', '#d9677f', '6'],
    ['TNM', 'Tanaman', 'tanaman', '#3f7d3a', '7'], ['RMH', 'Rumah Tangga', 'rumah', '#47606e', '8'], ['GDG', 'Gadget & Aksesori', 'gadget', '#2b2b2b', '9'],
    ['JSA', 'Jasa', 'jasa', '#1f7a6d', '10'],
  ]);
  rahasia_();
  return 'Setup selesai. Isi Pengaturan & Kategori, lalu Deploy sebagai Web app.';
}

// ========================= Baca data =========================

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

function baca_(nama, kol) {
  var sh = SpreadsheetApp.getActive().getSheetByName(nama);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, kol.length).getValues();
}

function bacaKategori_() {
  return baca_(SH.kat, KOL_KAT).map(function (r) {
    var ikon = teks_(r[2]).toLowerCase();
    return { kode: teks_(r[0]).toUpperCase(), nama: teks_(r[1]), ikon: IKON.indexOf(ikon) >= 0 ? ikon : 'lainnya', warna: /^#[0-9a-f]{6}$/i.test(teks_(r[3])) ? teks_(r[3]) : '#47606e', urut: Number(r[4]) || 99 };
  }).filter(function (k) { return k.kode && k.nama; }).sort(function (a, b) { return a.urut - b.urut; });
}

function bacaToko_() {
  return baca_(SH.toko, KOL_TOKO).map(function (r, i) {
    return { baris: i + 2, id: teks_(r[0]).toLowerCase(), nama: teks_(r[1]), pemilik: teks_(r[2]), wa: teks_(r[3]).replace(/\D/g, ''), kota: teks_(r[4]), kecamatan: teks_(r[5]), deskripsi: teks_(r[6]),
      kategori: teks_(r[7]).toUpperCase(), jam: teks_(r[8]), layanan: teks_(r[9]).split(',').map(function (x) { return x.trim(); }).filter(function (x) { return LAYANAN.indexOf(x) >= 0; }),
      logo: gambar_(r[10]), pin: teks_(r[11]), status: teks_(r[12]) || 'Menunggu', unggulan: String(r[13]).toUpperCase() === 'YA', terdaftar: teks_(r[14]) };
  }).filter(function (t) { return t.id && t.nama; });
}

function bacaProduk_() {
  return baca_(SH.produk, KOL_PRODUK).map(function (r, i) {
    return { baris: i + 2, id: teks_(r[0]).toUpperCase(), toko: teks_(r[1]).toLowerCase(), nama: teks_(r[2]), kategori: teks_(r[3]).toUpperCase(), harga: Math.round(Number(r[4]) || 0), coret: Math.round(Number(r[5]) || 0),
      satuan: teks_(r[6]) || 'pcs', stok: Math.max(0, Math.floor(Number(r[7]) || 0)), varian: teks_(r[8]).split(',').map(function (x) { return x.trim(); }).filter(String).slice(0, 12),
      deskripsi: teks_(r[9]), gambar: gambar_(r[10]), aktif: String(r[11]).toUpperCase() !== 'TIDAK', dibuat: teks_(r[12]) };
  }).filter(function (p) { return p.id && p.toko && p.nama && p.harga > 0; });
}

function bacaOrder_() {
  return baca_(SH.order, KOL_ORDER).map(function (r, i) {
    var it = []; try { it = JSON.parse(r[8] || '[]'); } catch (e) {}
    return { baris: i + 2, id: teks_(r[0]), dibuat: teks_(r[1]), toko: teks_(r[2]).toLowerCase(), nama: teks_(r[3]), hp: teks_(r[4]), ambil: teks_(r[5]), alamat: teks_(r[6]), catatan: teks_(r[7]),
      item: it, total: Number(r[9]) || 0, status: teks_(r[10]) || 'Baru', diperbarui: teks_(r[11]) };
  }).filter(function (o) { return o.id; });
}

/** Link gambar: https biasa, atau link berbagi Google Drive diubah ke alamat gambar langsung. */
function gambar_(v) {
  var s = teks_(v);
  var m = s.match(/drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?(?:export=view&)?id=)([A-Za-z0-9_-]{20,})/);
  if (m) return 'https://lh3.googleusercontent.com/d/' + m[1] + '=w800';
  return /^https:\/\/[^\s"'<>()]+$/.test(s) ? s : '';
}

function hariIni_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function kini_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function tambahHari_(tgl, n) { return Utilities.formatDate(new Date(new Date(tgl + 'T12:00:00+07:00').getTime() + n * 86400000), TZ, 'yyyy-MM-dd'); }
function bersih_(v, maks) { return String(v == null ? '' : v).replace(/[\u0000-\u001f<>]/g, ' ').replace(/[ \t]+/g, ' ').trim().slice(0, maks); }
function acakKode_(n) { var s = ''; for (var i = 0; i < n; i++) s += HURUF.charAt(Math.floor(Math.random() * HURUF.length)); return s; }
function rp_(n) { return 'Rp' + String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
function hp_(v) { return String(v || '').replace(/\D/g, '').replace(/^0/, '62').replace(/^8/, '628'); }
function slug_(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 30); }

/** Jumlah terjual per produk dari pesanan Diproses & Selesai. */
function terjual_(orders) {
  var o = {};
  orders.forEach(function (x) { if (x.status !== 'Diproses' && x.status !== 'Selesai') return; x.item.forEach(function (i) { o[i.id] = (o[i.id] || 0) + i.qty; }); });
  return o;
}

function publikProduk_(p, laku, toko) {
  return { id: p.id, toko: p.toko, tokoNama: toko ? toko.nama : '', kota: toko ? toko.kota : '', nama: p.nama, kategori: p.kategori, harga: p.harga, coret: p.coret > p.harga ? p.coret : 0, satuan: p.satuan,
    stok: p.stok, varian: p.varian, deskripsi: p.deskripsi, gambar: p.gambar, terjual: laku[p.id] || 0, baru: p.dibuat >= tambahHari_(hariIni_(), -14) };
}

function publikToko_(t, produk, laku) {
  var milik = produk.filter(function (p) { return p.toko === t.id; });
  return { id: t.id, nama: t.nama, kota: t.kota, kecamatan: t.kecamatan, deskripsi: t.deskripsi, kategori: t.kategori, jam: t.jam, layanan: t.layanan, logo: t.logo, unggulan: t.unggulan,
    sejak: t.terdaftar.slice(0, 7), produk: milik.length, terjual: milik.reduce(function (a, p) { return a + (laku[p.id] || 0); }, 0) };
}

// ========================= Publik =========================

/** Data halaman pasar. Nomor WA penjual, PIN, dan data pembeli tidak pernah ikut. */
function getPasar() {
  var cfg = bacaPengaturan_(), orders = bacaOrder_(), laku = terjual_(orders), toko = {}, aktif = bacaToko_().filter(function (t) { return t.status === 'Aktif'; });
  aktif.forEach(function (t) { toko[t.id] = t; });
  var produk = bacaProduk_().filter(function (p) { return p.aktif && toko[p.toko]; });
  var kat = bacaKategori_();
  return {
    nama: cfg.nama_pasar || 'Lapakita', tagline: cfg.tagline || '', wilayah: cfg.wilayah || '', wa: String(cfg.wa_admin || '').replace(/\D/g, ''), layanan: LAYANAN,
    kategori: kat.map(function (k) { return { kode: k.kode, nama: k.nama, ikon: k.ikon, warna: k.warna, jumlah: produk.filter(function (p) { return p.kategori === k.kode; }).length }; }),
    toko: aktif.map(function (t) { return publikToko_(t, produk, laku); }).sort(function (a, b) { return (b.unggulan - a.unggulan) || (b.terjual - a.terjual); }),
    produk: produk.map(function (p) { return publikProduk_(p, laku, toko[p.toko]); }),
    angka: { toko: aktif.length, produk: produk.length, pesanan: orders.filter(function (o) { return o.status === 'Selesai'; }).length, kota: aktif.map(function (t) { return t.kota; }).filter(function (k, i, a) { return k && a.indexOf(k) === i; }).length },
  };
}

/** Nomor WA lapak hanya diberikan saat pembeli menekan "Chat penjual" (tidak dikirim massal di getPasar). */
function kontakToko(id, produkId) {
  var t = bacaToko_().filter(function (x) { return x.id === String(id || '').toLowerCase() && x.status === 'Aktif'; })[0];
  if (!t || !t.wa) throw new Error('Lapak tidak ditemukan.');
  var p = produkId ? bacaProduk_().filter(function (x) { return x.id === String(produkId).toUpperCase() && x.toko === t.id && x.aktif; })[0] : null;
  var cfg = bacaPengaturan_();
  return { wa: t.wa, teks: 'Halo ' + t.nama + ', saya lihat ' + (p ? '*' + p.nama + '* (' + rp_(p.harga) + ')' : 'lapak Anda') + ' di ' + (cfg.nama_pasar || 'Lapakita') + '. Masih tersedia?' };
}

/**
 * Checkout satu lapak. Browser hanya mengirim id produk, varian, dan jumlah;
 * harga dan stok diambil dari sheet. Stok dikurangi di dalam LockService.
 */
function pesan(data) {
  data = data || {};
  if (data.situs) throw new Error('Permintaan ditolak.'); // honeypot
  var cfg = bacaPengaturan_();
  var t = bacaToko_().filter(function (x) { return x.id === String(data.toko || '').toLowerCase() && x.status === 'Aktif'; })[0];
  if (!t) throw new Error('Lapak tidak ditemukan atau sedang tutup.');
  var nama = bersih_(data.nama, 60), hp = hp_(data.hp), cat = bersih_(data.catatan, 200), alamat = bersih_(data.alamat, 200);
  var ambil = t.layanan.indexOf(data.ambil) >= 0 ? data.ambil : '';
  if (nama.length < 3) throw new Error('Isi nama pembeli.');
  if (!/^62\d{8,13}$/.test(hp)) throw new Error('Nomor WhatsApp tidak valid.');
  if (!ambil) throw new Error('Pilih cara pengambilan yang dilayani lapak ini.');
  if (ambil !== 'Ambil di tempat' && alamat.length < 10) throw new Error('Alamat terlalu singkat. Sertakan patokan.');
  if (ambil === 'Ambil di tempat') alamat = '';
  var items = Array.isArray(data.items) ? data.items : [];
  if (!items.length) throw new Error('Keranjang lapak ini masih kosong.');
  if (items.length > 30) throw new Error('Terlalu banyak item dalam satu pesanan.');
  var cache = CacheService.getScriptCache(), kc = 'pesan_' + hp, n = Number(cache.get(kc) || 0);
  if (n >= 8) throw new Error('Terlalu banyak pesanan dari nomor ini dalam 1 jam. Coba lagi nanti.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var produk = {}, gabung = {}, urut = [];
    bacaProduk_().forEach(function (p) { produk[p.id] = p; });
    items.forEach(function (it) {
      var p = produk[String(it.id || '').toUpperCase()], q = Math.floor(Number(it.qty)), v = bersih_(it.varian, 40);
      if (!p || !p.aktif || p.toko !== t.id) throw new Error('Ada produk yang sudah tidak dijual di lapak ini. Muat ulang halaman.');
      if (p.varian.length && p.varian.indexOf(v) < 0) throw new Error('Pilih varian untuk ' + p.nama + '.');
      if (!p.varian.length) v = '';
      if (!(q >= 1 && q <= 99)) throw new Error('Jumlah ' + p.nama + ' harus 1 - 99.');
      var k = p.id + '|' + v;
      if (!gabung[k]) { gabung[k] = 0; urut.push(k); }
      gabung[k] += q;
    });
    var perProduk = {};
    urut.forEach(function (k) { var id = k.split('|')[0]; perProduk[id] = (perProduk[id] || 0) + gabung[k]; });
    Object.keys(perProduk).forEach(function (id) {
      var p = produk[id];
      if (perProduk[id] > p.stok) throw new Error(p.stok > 0 ? p.nama + ' tinggal ' + p.stok + ' ' + p.satuan + '.' : p.nama + ' sedang habis.');
    });
    var out = urut.map(function (k) { var b = k.split('|'), p = produk[b[0]], q = gabung[k]; return { id: p.id, nama: p.nama, varian: b[1], harga: p.harga, satuan: p.satuan, qty: q, subtotal: p.harga * q }; });
    var total = out.reduce(function (a, i) { return a + i.subtotal; }, 0), ada = {}, id;
    bacaOrder_().forEach(function (o) { ada[o.id] = 1; });
    do { id = 'LK-' + acakKode_(5); } while (ada[id]);
    var ss = SpreadsheetApp.getActive(), shP = ss.getSheetByName(SH.produk), shO = ss.getSheetByName(SH.order);
    Object.keys(perProduk).forEach(function (pid) { shP.getRange(produk[pid].baris, 8).setValue(produk[pid].stok - perProduk[pid]); });
    shO.getRange(shO.getLastRow() + 1, 1, 1, KOL_ORDER.length).setNumberFormat('@').setValues([[id, kini_(), t.id, nama, hp, ambil, alamat, cat, JSON.stringify(out), String(total), 'Baru', kini_()]]);
    SpreadsheetApp.flush();
    cache.put(kc, String(n + 1), 3600);
    var urlApp = ScriptApp.getService().getUrl();
    var teks = ['Halo *' + t.nama + '*, saya mau pesan lewat ' + (cfg.nama_pasar || 'Lapakita') + ':', '', 'Kode pesanan: *' + id + '*']
      .concat(out.map(function (i, x) { return (x + 1) + '. ' + i.nama + (i.varian ? ' (' + i.varian + ')' : '') + ' x' + i.qty + ' = ' + rp_(i.subtotal); }))
      .concat(['', 'Total: *' + rp_(total) + '*', 'Nama: ' + nama, 'Pengambilan: ' + ambil]).concat(alamat ? ['Alamat: ' + alamat] : []).concat(cat ? ['Catatan: ' + cat] : [])
      .concat(['', 'Cek status: ' + urlApp + '?cek=' + id]).join('\n');
    return { id: id, toko: t.nama, item: out, total: total, ambil: ambil, wa: t.wa, teks: teks };
  } finally {
    lock.releaseLock();
  }
}

/** Cek pesanan: kode + 4 digit terakhir HP. Alamat & nomor tidak dikirim balik. */
function cekPesanan(id, empat) {
  id = String(id || '').trim().toUpperCase(); empat = String(empat || '').replace(/\D/g, '');
  var cache = CacheService.getScriptCache(), kc = 'cek_' + id.slice(0, 20), n = Number(cache.get(kc) || 0);
  if (n >= 6) throw new Error('Terlalu banyak percobaan. Coba lagi 15 menit lagi.');
  var o = bacaOrder_().filter(function (x) { return x.id === id; })[0];
  if (!o || empat.length !== 4 || o.hp.slice(-4) !== empat) { cache.put(kc, String(n + 1), 900); throw new Error('Kode pesanan atau 4 digit HP tidak cocok.'); }
  var t = bacaToko_().filter(function (x) { return x.id === o.toko; })[0];
  return { id: o.id, nama: o.nama.split(' ')[0], dibuat: o.dibuat, toko: t ? t.nama : o.toko, tokoId: o.toko, item: o.item, total: o.total, ambil: o.ambil, status: o.status, diperbarui: o.diperbarui };
}

/** Pendaftaran lapak baru (status Menunggu, kecuali setujui_otomatis = YA). */
function daftarToko(data) {
  data = data || {};
  if (data.situs) throw new Error('Permintaan ditolak.');
  var cfg = bacaPengaturan_();
  var nama = bersih_(data.nama, 50), pemilik = bersih_(data.pemilik, 60), wa = hp_(data.wa), kota = bersih_(data.kota, 40), kec = bersih_(data.kecamatan, 40), des = bersih_(data.deskripsi, 300);
  var pin = String(data.pin || ''), kat = bacaKategori_().filter(function (k) { return k.kode === String(data.kategori || '').toUpperCase(); })[0];
  var lay = (Array.isArray(data.layanan) ? data.layanan : []).filter(function (x) { return LAYANAN.indexOf(x) >= 0; });
  if (nama.length < 3) throw new Error('Nama lapak minimal 3 huruf.');
  if (pemilik.length < 3) throw new Error('Isi nama pemilik.');
  if (!/^62\d{8,13}$/.test(wa)) throw new Error('Nomor WhatsApp tidak valid.');
  if (kota.length < 3) throw new Error('Isi kota lapak.');
  if (!kat) throw new Error('Pilih kategori utama lapak.');
  if (!lay.length) throw new Error('Pilih minimal satu cara pengambilan.');
  if (!/^\d{6}$/.test(pin) || /^(\d)\1{5}$/.test(pin) || pin === '123456' || pin === '654321') throw new Error('PIN harus 6 angka dan tidak mudah ditebak.');
  var cache = CacheService.getScriptCache(), kc = 'daftar_' + wa;
  if (cache.get(kc)) throw new Error('Nomor ini baru saja mendaftar. Tunggu konfirmasi pengelola.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var semua = bacaToko_();
    if (semua.some(function (t) { return t.wa === wa && t.status !== 'Nonaktif'; })) throw new Error('Nomor WhatsApp ini sudah terdaftar sebagai lapak.');
    var dasar = slug_(nama) || 'lapak', id = dasar, i = 2, ada = {};
    semua.forEach(function (t) { ada[t.id] = 1; });
    while (ada[id] || ['admin', 'penjual'].indexOf(id) >= 0) id = dasar.slice(0, 26) + '-' + i++;
    var otomatis = String(cfg.setujui_otomatis || '').toUpperCase() === 'YA';
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.toko);
    sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_TOKO.length).setNumberFormat('@').setValues([[id, nama, pemilik, wa, kota, kec, des, kat.kode, bersih_(data.jam, 40), lay.join(', '), '', hashPin_(id, pin), otomatis ? 'Aktif' : 'Menunggu', 'TIDAK', hariIni_()]]);
    SpreadsheetApp.flush();
    cache.put(kc, '1', 3600);
    return { id: id, nama: nama, status: otomatis ? 'Aktif' : 'Menunggu', waAdmin: String(cfg.wa_admin || '').replace(/\D/g, '') };
  } finally {
    lock.releaseLock();
  }
}

// ========================= Token =========================

function rahasia_() {
  var props = PropertiesService.getScriptProperties(), r = props.getProperty('RAHASIA');
  if (!r) { r = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('RAHASIA', r); }
  return r;
}
function tanda_(isi, extra) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(isi + '|' + extra, rahasia_())); }
function hashPin_(id, pin) { return tanda_('pin.' + id, String(pin)); }

function masukAdmin(password) {
  var cache = CacheService.getScriptCache(), gagal = Number(cache.get('gagal_admin') || 0);
  if (gagal >= 8) throw new Error('Terlalu banyak percobaan. Tunggu 15 menit.');
  if (String(password || '') !== String(bacaPengaturan_().password_admin || '')) { cache.put('gagal_admin', String(gagal + 1), 900); throw new Error('Password salah.'); }
  cache.remove('gagal_admin');
  var isi = 'admin.' + (Date.now() + 12 * 3600000);
  return isi + '.' + tanda_(isi, bacaPengaturan_().password_admin);
}

/** Password ikut ditandatangani: mengganti password di sheet langsung membatalkan sesi lama. */
function cekAdmin_(token) {
  var b = String(token || '').split('.');
  if (b.length !== 3 || b[0] !== 'admin' || tanda_(b[0] + '.' + b[1], bacaPengaturan_().password_admin) !== b[2]) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  if (Number(b[1]) < Date.now()) throw new Error('Sesi berakhir. Silakan masuk lagi.');
}

function masukPenjual(id, pin) {
  id = String(id || '').trim().toLowerCase();
  var cache = CacheService.getScriptCache(), kc = 'gagal_toko_' + id.slice(0, 40), gagal = Number(cache.get(kc) || 0);
  if (gagal >= 6) throw new Error('Terlalu banyak percobaan. Tunggu 15 menit.');
  var t = bacaToko_().filter(function (x) { return x.id === id; })[0];
  if (!t || !t.pin || hashPin_(t.id, pin) !== t.pin) { cache.put(kc, String(gagal + 1), 900); throw new Error('ID lapak atau PIN salah.'); }
  if (t.status === 'Menunggu') throw new Error('Lapak masih menunggu persetujuan pengelola.');
  if (t.status !== 'Aktif') throw new Error('Lapak sedang dinonaktifkan. Hubungi pengelola.');
  cache.remove(kc);
  var isi = 'toko.' + t.id + '.' + (Date.now() + 12 * 3600000);
  return isi + '.' + tanda_(isi, t.pin);
}

/** PIN ikut ditandatangani: ganti/reset PIN membatalkan sesi lama. */
function cekToko_(token) {
  var b = String(token || '').split('.');
  var t = b.length === 4 && b[0] === 'toko' ? bacaToko_().filter(function (x) { return x.id === b[1]; })[0] : null;
  if (!t || tanda_(b[0] + '.' + b[1] + '.' + b[2], t.pin) !== b[3]) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  if (Number(b[2]) < Date.now()) throw new Error('Sesi berakhir. Silakan masuk lagi.');
  if (t.status !== 'Aktif') throw new Error('Lapak sedang dinonaktifkan. Hubungi pengelola.');
  return t;
}

// ========================= Panel penjual =========================

function getPanelToko(token) {
  var t = cekToko_(token), cfg = bacaPengaturan_(), orders = bacaOrder_(), laku = terjual_(orders), hari = hariIni_(), bulan = hari.slice(0, 7);
  var milik = bacaProduk_().filter(function (p) { return p.toko === t.id; });
  var masuk = orders.filter(function (o) { return o.toko === t.id; }).sort(function (a, b) { return a.dibuat < b.dibuat ? 1 : -1; });
  var perHari = [];
  for (var d = 13; d >= 0; d--) {
    var tg = tambahHari_(hari, -d);
    perHari.push({ tanggal: tg, omzet: masuk.filter(function (o) { return o.status === 'Selesai' && o.dibuat.slice(0, 10) === tg; }).reduce(function (a, o) { return a + o.total; }, 0) });
  }
  var selesaiBulan = masuk.filter(function (o) { return o.status === 'Selesai' && o.dibuat.slice(0, 7) === bulan; });
  return {
    pasar: cfg.nama_pasar || 'Lapakita', maksProduk: Math.max(1, Number(cfg.maks_produk_toko) || 60), layananOpsi: LAYANAN, hariIni: hari,
    kategori: bacaKategori_().map(function (k) { return { kode: k.kode, nama: k.nama, ikon: k.ikon, warna: k.warna }; }),
    toko: { id: t.id, nama: t.nama, pemilik: t.pemilik, wa: t.wa, kota: t.kota, kecamatan: t.kecamatan, deskripsi: t.deskripsi, kategori: t.kategori, jam: t.jam, layanan: t.layanan, logo: t.logo, unggulan: t.unggulan },
    produk: milik.map(function (p) { var x = publikProduk_(p, laku, t); x.aktif = p.aktif; x.coret = p.coret; x.gambarAsli = p.gambar; return x; }),
    pesanan: masuk.slice(0, 120).map(function (o) { return { id: o.id, dibuat: o.dibuat, nama: o.nama, hp: o.hp, ambil: o.ambil, alamat: o.alamat, catatan: o.catatan, item: o.item, total: o.total, status: o.status, diperbarui: o.diperbarui }; }),
    angka: {
      baru: masuk.filter(function (o) { return o.status === 'Baru'; }).length, diproses: masuk.filter(function (o) { return o.status === 'Diproses'; }).length,
      omzetBulan: selesaiBulan.reduce(function (a, o) { return a + o.total; }, 0), selesaiBulan: selesaiBulan.length,
      habis: milik.filter(function (p) { return p.aktif && p.stok === 0; }).length, menipis: milik.filter(function (p) { return p.aktif && p.stok > 0 && p.stok <= 5; }).length,
      pembeli: masuk.map(function (o) { return o.hp; }).filter(function (h, i, a) { return a.indexOf(h) === i; }).length,
    },
    perHari: perHari,
  };
}

function simpanProduk(token, data) {
  var t = cekToko_(token); data = data || {};
  var cfg = bacaPengaturan_(), nama = bersih_(data.nama, 70), harga = Math.round(Number(data.harga)), coret = Math.round(Number(data.coret) || 0), stok = Math.floor(Number(data.stok));
  var kat = bacaKategori_().filter(function (k) { return k.kode === String(data.kategori || '').toUpperCase(); })[0];
  var varian = bersih_(data.varian, 300).split(',').map(function (x) { return bersih_(x, 40); }).filter(String).filter(function (x, i, a) { return a.indexOf(x) === i; }).slice(0, 12);
  var gbr = String(data.gambar || '').trim();
  if (nama.length < 3) throw new Error('Nama produk minimal 3 huruf.');
  if (!kat) throw new Error('Pilih kategori produk.');
  if (!(harga >= 100 && harga <= 100000000)) throw new Error('Harga tidak valid.');
  if (coret && coret <= harga) throw new Error('Harga coret harus lebih besar dari harga jual (atau kosongkan).');
  if (!(stok >= 0 && stok <= 99999)) throw new Error('Stok 0 - 99999.');
  if (gbr && !gambar_(gbr)) throw new Error('Link gambar harus diawali https:// atau link berbagi Google Drive.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.produk), semua = bacaProduk_(), id = String(data.id || '').toUpperCase();
    var baris = [nama, kat.kode, String(harga), coret ? String(coret) : '', bersih_(data.satuan, 15) || 'pcs', String(stok), varian.join(', '), bersih_(data.deskripsi, 600), gbr, data.aktif === false ? 'TIDAK' : 'YA'];
    if (id) {
      var p = semua.filter(function (x) { return x.id === id; })[0];
      if (!p || p.toko !== t.id) throw new Error('Produk tidak ditemukan di lapak Anda.');
      sh.getRange(p.baris, 3, 1, 10).setValues([baris]);
    } else {
      if (semua.filter(function (x) { return x.toko === t.id; }).length >= Math.max(1, Number(cfg.maks_produk_toko) || 60)) throw new Error('Jumlah produk sudah mencapai batas lapak.');
      var ada = {}; semua.forEach(function (x) { ada[x.id] = 1; });
      do { id = 'P' + acakKode_(6); } while (ada[id]);
      sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_PRODUK.length).setNumberFormat('@').setValues([[id, t.id].concat(baris).concat([hariIni_()])]);
    }
    SpreadsheetApp.flush();
    return { id: id };
  } finally {
    lock.releaseLock();
  }
}

/** Ubah cepat stok / tampil-sembunyi dari daftar produk. */
function setStok(token, id, stok, aktif) {
  var t = cekToko_(token), p = bacaProduk_().filter(function (x) { return x.id === String(id || '').toUpperCase(); })[0];
  if (!p || p.toko !== t.id) throw new Error('Produk tidak ditemukan di lapak Anda.');
  var s = Math.floor(Number(stok));
  if (!(s >= 0 && s <= 99999)) throw new Error('Stok 0 - 99999.');
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.produk);
  sh.getRange(p.baris, 8).setValue(s);
  sh.getRange(p.baris, 12).setValue(aktif === false ? 'TIDAK' : 'YA');
  return { id: p.id, stok: s, aktif: aktif !== false };
}

/** Alur status: Baru -> Diproses -> Selesai; Baru/Diproses -> Batal (stok dikembalikan). */
function setStatusPesanan(token, id, status) {
  var t = cekToko_(token);
  return ubahStatus_(id, status, function (o) { if (o.toko !== t.id) throw new Error('Pesanan tidak ditemukan.'); });
}

function ubahStatus_(id, status, cek) {
  if (['Diproses', 'Selesai', 'Batal'].indexOf(status) < 0) throw new Error('Status tidak valid.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var o = bacaOrder_().filter(function (x) { return x.id === String(id || '').toUpperCase(); })[0];
    if (!o) throw new Error('Pesanan tidak ditemukan.');
    cek(o);
    var boleh = { Baru: ['Diproses', 'Selesai', 'Batal'], Diproses: ['Selesai', 'Batal'], Selesai: [], Batal: [] }[o.status] || [];
    if (boleh.indexOf(status) < 0) throw new Error('Pesanan berstatus ' + o.status + ' tidak bisa diubah ke ' + status + '.');
    var ss = SpreadsheetApp.getActive();
    if (status === 'Batal') {
      var shP = ss.getSheetByName(SH.produk), produk = {};
      bacaProduk_().forEach(function (p) { produk[p.id] = p; });
      var kembali = {};
      o.item.forEach(function (i) { kembali[i.id] = (kembali[i.id] || 0) + i.qty; });
      Object.keys(kembali).forEach(function (pid) { if (produk[pid]) shP.getRange(produk[pid].baris, 8).setValue(produk[pid].stok + kembali[pid]); });
    }
    ss.getSheetByName(SH.order).getRange(o.baris, 11, 1, 2).setValues([[status, kini_()]]);
    SpreadsheetApp.flush();
    return { id: o.id, status: status };
  } finally {
    lock.releaseLock();
  }
}

function simpanProfilToko(token, data) {
  var t = cekToko_(token); data = data || {};
  var wa = hp_(data.wa), kota = bersih_(data.kota, 40), lay = (Array.isArray(data.layanan) ? data.layanan : []).filter(function (x) { return LAYANAN.indexOf(x) >= 0; });
  var kat = bacaKategori_().filter(function (k) { return k.kode === String(data.kategori || '').toUpperCase(); })[0], logo = String(data.logo || '').trim();
  if (!/^62\d{8,13}$/.test(wa)) throw new Error('Nomor WhatsApp tidak valid.');
  if (kota.length < 3) throw new Error('Isi kota lapak.');
  if (!kat) throw new Error('Pilih kategori utama.');
  if (!lay.length) throw new Error('Pilih minimal satu cara pengambilan.');
  if (logo && !gambar_(logo)) throw new Error('Link logo harus diawali https:// atau link berbagi Google Drive.');
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.toko);
  sh.getRange(t.baris, 4, 1, 8).setValues([[wa, kota, bersih_(data.kecamatan, 40), bersih_(data.deskripsi, 300), kat.kode, bersih_(data.jam, 40), lay.join(', '), logo]]);
  SpreadsheetApp.flush();
  return { ok: true };
}

function gantiPin(token, lama, baru) {
  var t = cekToko_(token);
  if (hashPin_(t.id, lama) !== t.pin) throw new Error('PIN lama salah.');
  baru = String(baru || '');
  if (!/^\d{6}$/.test(baru) || /^(\d)\1{5}$/.test(baru) || baru === '123456' || baru === '654321') throw new Error('PIN baru harus 6 angka dan tidak mudah ditebak.');
  SpreadsheetApp.getActive().getSheetByName(SH.toko).getRange(t.baris, 12).setValue(hashPin_(t.id, baru));
  SpreadsheetApp.flush();
  return masukPenjual(t.id, baru);
}

// ========================= Panel pengelola =========================

function getAdmin(token) {
  cekAdmin_(token);
  var cfg = bacaPengaturan_(), orders = bacaOrder_(), laku = terjual_(orders), produk = bacaProduk_(), hari = hariIni_(), bulan = hari.slice(0, 7), kat = {};
  bacaKategori_().forEach(function (k) { kat[k.kode] = k.nama; });
  var toko = bacaToko_().map(function (t) {
    var o = orders.filter(function (x) { return x.toko === t.id; }), sel = o.filter(function (x) { return x.status === 'Selesai'; });
    return { id: t.id, nama: t.nama, pemilik: t.pemilik, wa: t.wa, kota: t.kota, kecamatan: t.kecamatan, deskripsi: t.deskripsi, kategori: kat[t.kategori] || t.kategori, layanan: t.layanan, status: t.status, unggulan: t.unggulan, terdaftar: t.terdaftar,
      produk: produk.filter(function (p) { return p.toko === t.id; }).length, pesanan: o.length, omzet: sel.reduce(function (a, x) { return a + x.total; }, 0) };
  });
  var nama = {}; toko.forEach(function (t) { nama[t.id] = t.nama; });
  var perHari = [];
  for (var d = 29; d >= 0; d--) {
    var tg = tambahHari_(hari, -d), h = orders.filter(function (o) { return o.dibuat.slice(0, 10) === tg && o.status !== 'Batal'; });
    perHari.push({ tanggal: tg, pesanan: h.length, nilai: h.reduce(function (a, o) { return a + o.total; }, 0) });
  }
  var top = Object.keys(laku).map(function (id) { var p = produk.filter(function (x) { return x.id === id; })[0]; return p ? { nama: p.nama, toko: nama[p.toko] || p.toko, qty: laku[id] } : null; }).filter(Boolean).sort(function (a, b) { return b.qty - a.qty; }).slice(0, 8);
  var bulanIni = orders.filter(function (o) { return o.dibuat.slice(0, 7) === bulan; });
  return {
    pasar: cfg.nama_pasar || 'Lapakita', hariIni: hari, toko: toko, perHari: perHari, top: top,
    pesanan: orders.sort(function (a, b) { return a.dibuat < b.dibuat ? 1 : -1; }).slice(0, 150).map(function (o) { return { id: o.id, dibuat: o.dibuat, toko: nama[o.toko] || o.toko, nama: o.nama, hp: o.hp, ambil: o.ambil, item: o.item, total: o.total, status: o.status }; }),
    angka: {
      tokoAktif: toko.filter(function (t) { return t.status === 'Aktif'; }).length, menunggu: toko.filter(function (t) { return t.status === 'Menunggu'; }).length,
      produk: produk.filter(function (p) { return p.aktif; }).length, pesananBulan: bulanIni.length,
      nilaiBulan: bulanIni.filter(function (o) { return o.status === 'Selesai'; }).reduce(function (a, o) { return a + o.total; }, 0),
      konversi: bulanIni.length ? Math.round(bulanIni.filter(function (o) { return o.status === 'Selesai'; }).length / bulanIni.length * 100) : 0,
    },
  };
}

/** aksi: setujui | nonaktif | aktifkan | unggulan | resetpin */
function setToko(token, id, aksi) {
  cekAdmin_(token);
  var t = bacaToko_().filter(function (x) { return x.id === String(id || '').toLowerCase(); })[0];
  if (!t) throw new Error('Lapak tidak ditemukan.');
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.toko), hasil = { id: t.id };
  if (aksi === 'setujui') { if (t.status !== 'Menunggu') throw new Error('Lapak ini tidak sedang menunggu persetujuan.'); sh.getRange(t.baris, 13).setValue('Aktif'); hasil.status = 'Aktif'; }
  else if (aksi === 'nonaktif') { if (t.status === 'Nonaktif') throw new Error('Lapak sudah nonaktif.'); sh.getRange(t.baris, 13).setValue('Nonaktif'); hasil.status = 'Nonaktif'; }
  else if (aksi === 'aktifkan') { if (t.status === 'Aktif') throw new Error('Lapak sudah aktif.'); sh.getRange(t.baris, 13).setValue('Aktif'); hasil.status = 'Aktif'; }
  else if (aksi === 'unggulan') { sh.getRange(t.baris, 14).setValue(t.unggulan ? 'TIDAK' : 'YA'); hasil.unggulan = !t.unggulan; }
  else if (aksi === 'resetpin') {
    var pin; do { pin = String(100000 + Math.floor(Math.random() * 900000)); } while (/^(\d)\1{5}$/.test(pin) || pin === '123456' || pin === '654321');
    sh.getRange(t.baris, 12).setValue(hashPin_(t.id, pin)); hasil.pin = pin; hasil.wa = t.wa;
  } else throw new Error('Aksi tidak valid.');
  SpreadsheetApp.flush();
  return hasil;
}

/** Pengelola bisa membatalkan pesanan bermasalah (misal penjual tidak merespons). */
function batalkanPesananAdmin(token, id) {
  cekAdmin_(token);
  return ubahStatus_(id, 'Batal', function () {});
}

function eksporPesanan(token) {
  cekAdmin_(token);
  var sel = function (v) { var s = String(v == null ? '' : v); if (/^[=+\-@\t\r]/.test(s)) s = "'" + s; return '"' + s.replace(/"/g, '""') + '"'; };
  var nama = {}; bacaToko_().forEach(function (t) { nama[t.id] = t.nama; });
  var out = [['Kode', 'Dibuat', 'Lapak', 'Pembeli', 'No HP', 'Pengambilan', 'Alamat', 'Produk', 'Varian', 'Qty', 'Harga', 'Subtotal', 'Total Pesanan', 'Status', 'Catatan'].map(sel).join(';')];
  bacaOrder_().forEach(function (o) {
    o.item.forEach(function (i) { out.push([o.id, o.dibuat, nama[o.toko] || o.toko, o.nama, o.hp, o.ambil, o.alamat, i.nama, i.varian, i.qty, i.harga, i.subtotal, o.total, o.status, o.catatan].map(sel).join(';')); });
  });
  return out.join('\r\n');
}

// ========================= Data contoh =========================

function buatDataContoh() {
  setup();
  var ss = SpreadsheetApp.getActive(), hari = hariIni_(), s = 7;
  var rnd = function (n) { s = (Math.imul(s, 1103515245) + 12345) >>> 0; return (s >>> 8) % n; };
  var shT = ss.getSheetByName(SH.toko), shP = ss.getSheetByName(SH.produk), shO = ss.getSheetByName(SH.order);
  if (shT.getLastRow() >= 2) return 'Data contoh sudah ada.';
  var toko = [
    ['dapur-mbok-sri', 'Dapur Mbok Sri', 'Sri Wahyuni', 'Yogyakarta', 'Kotagede', 'Gudeg kering, bakpia, dan lauk rumahan khas Kotagede. Dimasak pagi, siap kirim siang.', 'MKN', '07.00 - 15.00', 'Antar, Ambil di tempat, Kirim ekspedisi', 'YA', -160],
    ['kopi-tepi-sawah', 'Kopi Tepi Sawah', 'Rizky Pratama', 'Sleman', 'Ngaglik', 'Roastery kecil. Biji kopi Menoreh & Merapi disangrai tiap Senin dan Kamis.', 'MNM', '09.00 - 21.00', 'Antar, Kirim ekspedisi', 'YA', -140],
    ['rajut-ibu-ana', 'Rajut Bu Ana', 'Ana Kurniasih', 'Bantul', 'Kasihan', 'Tas, dompet, dan boneka rajut buatan tangan. Bisa pesan warna sesuai keinginan.', 'KRJ', '08.00 - 17.00', 'Kirim ekspedisi, Ambil di tempat', 'YA', -120],
    ['batik-laras', 'Batik Laras', 'Larasati Putri', 'Yogyakarta', 'Mantrijeron', 'Kemeja dan outer batik cap & tulis, potongan modern untuk kerja dan kondangan.', 'FSH', '10.00 - 20.00', 'Kirim ekspedisi, COD', 'TIDAK', -100],
    ['kebun-mungil', 'Kebun Mungil', 'Dimas Nugroho', 'Sleman', 'Depok', 'Tanaman hias indoor, sukulen, dan media tanam racikan sendiri.', 'TNM', '08.00 - 16.00', 'Antar, Ambil di tempat', 'TIDAK', -80],
    ['kue-nastiti', 'Kue Nastiti', 'Nastiti Rahayu', 'Yogyakarta', 'Umbulharjo', 'Kue kering, brownies panggang, dan snack box untuk acara. PO H-2.', 'KUE', '08.00 - 18.00', 'Antar, Ambil di tempat, COD', 'YA', -60],
    ['sabun-alam', 'Sabun Alam Jogja', 'Fitri Handayani', 'Bantul', 'Sewon', 'Sabun mandi cold process, lilin aromaterapi, dan lip balm bahan alami.', 'KCN', '09.00 - 17.00', 'Kirim ekspedisi, Ambil di tempat', 'TIDAK', -45],
    ['servis-hp-anto', 'Gadget Anto', 'Anto Wibowo', 'Sleman', 'Mlati', 'Aksesori HP, kabel data, dan servis ringan ganti baterai/LCD.', 'GDG', '10.00 - 21.00', 'Ambil di tempat, COD', 'TIDAK', -30],
    ['rumah-rapi', 'Rumah Rapi', 'Yusuf Hidayat', 'Yogyakarta', 'Gondokusuman', 'Perabot rotan & kayu kecil, rak, keranjang, dan perlengkapan dapur.', 'RMH', '09.00 - 17.00', 'Antar, Kirim ekspedisi', 'TIDAK', -20],
  ];
  var tunggu = [
    ['sambal-bu-tum', 'Sambal Bu Tum', 'Tumini', 'Klaten', 'Prambanan', 'Sambal bawang, sambal cumi, dan sambal teri botolan tahan 2 minggu.', 'MKN', '08.00 - 16.00', 'Kirim ekspedisi', 'TIDAK', -2, 'Menunggu'],
    ['jahit-mas-eko', 'Jahit Mas Eko', 'Eko Saputro', 'Sleman', 'Gamping', 'Permak celana, kecilkan baju, dan jahit seragam sekolah.', 'JSA', '08.00 - 20.00', 'Ambil di tempat', 'TIDAK', -1, 'Menunggu'],
  ];
  var rowsT = toko.concat(tunggu).map(function (x, i) {
    return [x[0], x[1], x[2], '6281' + (234500100 + i * 7919), x[3], x[4], x[5], x[6], x[7], x[8], '', hashPin_(x[0], '246810'), x[11] || 'Aktif', x[9], tambahHari_(hari, x[10])];
  });
  shT.getRange(2, 1, rowsT.length, KOL_TOKO.length).setNumberFormat('@').setValues(rowsT);
  var P = {
    'dapur-mbok-sri': [['Gudeg Kering Kendil', 'MKN', 85000, 95000, 'kendil', 'Original, Pedas', 'Gudeg kering tahan 3 hari, lengkap krecek, telur, dan ayam kampung.'], ['Bakpia Kacang Hijau isi 20', 'KUE', 35000, 0, 'kotak', 'Kacang hijau, Keju, Coklat', 'Bakpia lembut panggang pagi hari.'],
      ['Oseng Mercon Daging', 'MKN', 45000, 0, 'porsi', 'Level 1, Level 3, Level 5', 'Tetelan sapi dengan cabai rawit melimpah. Siap santap.'], ['Krecek Sambal Goreng', 'MKN', 25000, 0, 'toples', '', 'Krecek kulit sapi bumbu sambal goreng manis gurih.'], ['Wedang Uwuh Sachet', 'MNM', 20000, 0, 'pak', '', '10 sachet rempah secang, cengkih, jahe, kayu manis.']],
    'kopi-tepi-sawah': [['Arabika Menoreh 200 g', 'MNM', 68000, 75000, 'pak', 'Biji utuh, Giling V60, Giling Tubruk', 'Rasa gula aren, jeruk, dan cokelat. Roast medium.'], ['Robusta Merapi 250 g', 'MNM', 52000, 0, 'pak', 'Biji utuh, Giling halus', 'Body tebal, cocok untuk kopi susu.'],
      ['Kopi Susu Literan', 'MNM', 85000, 0, 'botol', 'Gula aren, Less sugar', 'Kopi susu 1 liter, tahan 3 hari di kulkas.'], ['Cold Brew 250 ml', 'MNM', 25000, 0, 'botol', '', 'Diseduh dingin 16 jam, segar tanpa pahit.'], ['Drip Bag isi 10', 'MNM', 55000, 0, 'kotak', 'Arabika, Robusta, Campur', 'Tinggal seduh air panas, praktis untuk kantor.']],
    'rajut-ibu-ana': [['Tas Rajut Tote Pantai', 'KRJ', 145000, 175000, 'pcs', 'Krem, Sage, Terakota', 'Tali katun tebal, muat laptop 13 inci.'], ['Dompet Rajut Koin', 'KRJ', 35000, 0, 'pcs', 'Merah bata, Biru tua, Kuning', 'Dompet kecil dengan resleting.'],
      ['Boneka Amigurumi Kucing', 'KRJ', 95000, 0, 'pcs', '', 'Tinggi 20 cm, isi dakron, aman untuk anak.'], ['Tatakan Gelas Rajut isi 6', 'RMH', 48000, 0, 'set', 'Natural, Warna-warni', 'Tatakan bulat diameter 10 cm.']],
    'batik-laras': [['Kemeja Batik Parang Slim', 'FSH', 189000, 230000, 'pcs', 'S, M, L, XL', 'Batik cap katun primisima, lengan pendek.'], ['Outer Batik Kawung', 'FSH', 165000, 0, 'pcs', 'All size', 'Outer kimono ringan untuk kerja.'],
      ['Kain Batik Tulis Truntum', 'FSH', 450000, 0, 'lembar', '', 'Kain 2 meter pewarna alam, cocok untuk seserahan.'], ['Masker Batik isi 3', 'FSH', 30000, 0, 'pak', '', 'Tiga lapis, motif acak.']],
    'kebun-mungil': [['Monstera Adansonii Pot 15', 'TNM', 75000, 0, 'pot', '', 'Daun berlubang, cocok di dalam ruangan.'], ['Paket Sukulen Mini isi 5', 'TNM', 60000, 70000, 'paket', '', 'Lima sukulen berbeda dengan pot tanah liat.'],
      ['Media Tanam Aroid 5 L', 'TNM', 35000, 0, 'karung', '', 'Campuran sekam, cocopeat, pakis, dan kompos.'], ['Pot Gerabah Kasongan', 'RMH', 25000, 0, 'pcs', 'Kecil, Sedang, Besar', 'Pot tanah liat buatan pengrajin Kasongan.']],
    'kue-nastiti': [['Nastar Wisman 500 g', 'KUE', 120000, 135000, 'toples', '', 'Selai nanas homemade, mentega Wijsman.'], ['Brownies Panggang Sekat', 'KUE', 65000, 0, 'loyang', 'Original, Keju, Almond', 'Brownies fudgy loyang 20 x 20.'],
      ['Snack Box Rapat', 'KUE', 15000, 0, 'box', 'Isi 3 kue, Isi 4 kue', 'Minimal 20 box, isi kue basah pilihan.'], ['Kastengel Keju 500 g', 'KUE', 115000, 0, 'toples', '', 'Keju edam dan cheddar, gurih renyah.'], ['Bolu Pandan Gulung', 'KUE', 55000, 0, 'pcs', '', 'Bolu pandan lembut isi selai srikaya.']],
    'sabun-alam': [['Sabun Kopi Arang', 'KCN', 25000, 0, 'batang', '', 'Scrub lembut ampas kopi, cocok untuk kulit berminyak.'], ['Lilin Aromaterapi Kaleng', 'KCN', 45000, 55000, 'pcs', 'Lavender, Sereh, Vanila', 'Soy wax 120 g, menyala sekitar 25 jam.'],
      ['Lip Balm Madu', 'KCN', 20000, 0, 'pcs', '', 'Beeswax dan madu hutan.'], ['Paket Hampers Mandi', 'KCN', 135000, 0, 'paket', '', 'Dua sabun, satu lilin, dan lip balm dalam kotak kado.']],
    'servis-hp-anto': [['Kabel Data Type-C 1 m', 'GDG', 35000, 45000, 'pcs', '', 'Fast charging 3A, kabel nilon kuat.'], ['Ganti Baterai HP', 'JSA', 150000, 0, 'layanan', 'Android, iPhone', 'Harga mulai, sudah termasuk pemasangan & garansi 3 bulan.'],
      ['Tempered Glass Anti Gores', 'GDG', 25000, 0, 'pcs', '', 'Pasang gratis di tempat.'], ['Powerbank 10.000 mAh', 'GDG', 165000, 0, 'pcs', 'Hitam, Putih', 'Dua port USB, indikator digital.']],
    'rumah-rapi': [['Keranjang Rotan Serbaguna', 'RMH', 85000, 0, 'pcs', 'Kecil, Sedang', 'Rotan sintetis anyaman rapat untuk baju kotor atau mainan.'], ['Rak Bumbu Kayu Jati 3 Susun', 'RMH', 120000, 150000, 'pcs', '', 'Kayu jati belanda, finishing natural.'],
      ['Talenan Kayu Sonokeling', 'RMH', 65000, 0, 'pcs', '', 'Ukuran 35 x 22 cm, tidak mudah berjamur.'], ['Tudung Saji Bambu', 'RMH', 40000, 0, 'pcs', '', 'Anyaman bambu diameter 50 cm.']],
  };
  var rowsP = [], urut = 0;
  Object.keys(P).forEach(function (tid, ti) {
    P[tid].forEach(function (p, j) {
      urut++;
      var stok = [24, 15, 8, 40, 4, 0, 30, 12][(ti + j) % 8];
      rowsP.push(['P' + ('00000' + (urut * 37)).slice(-6), tid, p[0], p[1], String(p[2]), p[3] ? String(p[3]) : '', p[4], String(stok + rnd(10)), p[5], p[6], '', 'YA', tambahHari_(hari, Math.min(-1 - j, toko[ti][10] + 2 + j * 9))]);
    });
  });
  rowsP[5][7] = '0'; rowsP[17][7] = '3';
  shP.getRange(2, 1, rowsP.length, KOL_PRODUK.length).setNumberFormat('@').setValues(rowsP);
  var produk = bacaProduk_();
  var orang = ['Andini Putri', 'Bayu Saputra', 'Citra Lestari', 'Dimas Prakoso', 'Erna Wati', 'Fajar Nugroho', 'Gilang Ramadhan', 'Hesti Wulandari', 'Indra Kusuma', 'Joko Santoso', 'Kartika Sari', 'Lukman Hakim',
    'Maya Anggraini', 'Nanda Pratiwi', 'Oktaviani Rahma', 'Putra Mahendra', 'Rina Marlina', 'Sinta Dewi', 'Teguh Wibowo', 'Umi Kalsum'];
  var jalan = ['Jl. Kaliurang Km 7 No. ', 'Jl. Parangtritis Km 4 No. ', 'Jl. Gejayan Gg. Kenari No. ', 'Jl. Kusumanegara No. ', 'Perum Griya Asri Blok C-', 'Jl. Wates Km 5 No. '];
  var rowsO = [];
  for (var d = -40; d <= 0; d++) {
    var n = 2 + rnd(4);
    for (var k = 0; k < n; k++) {
      var t = toko[rnd(toko.length)], milik = produk.filter(function (p) { return p.toko === t[0]; }), pi = rnd(orang.length), items = [], dipakai = {};
      var jml = 1 + rnd(3);
      for (var j = 0; j < jml; j++) {
        var p = milik[rnd(milik.length)]; if (dipakai[p.id]) continue; dipakai[p.id] = 1;
        var q = p.kategori === 'KUE' && p.nama.indexOf('Snack') === 0 ? 20 + rnd(20) : 1 + rnd(3), v = p.varian.length ? p.varian[rnd(p.varian.length)] : '';
        items.push({ id: p.id, nama: p.nama, varian: v, harga: p.harga, satuan: p.satuan, qty: q, subtotal: p.harga * q });
      }
      var lay = t[8].split(', '), ambil = lay[rnd(lay.length)], total = items.reduce(function (a, i) { return a + i.subtotal; }, 0);
      var st = d < -2 ? (rnd(9) === 0 ? 'Batal' : 'Selesai') : d < 0 ? ['Selesai', 'Diproses', 'Selesai'][rnd(3)] : ['Baru', 'Baru', 'Diproses'][rnd(3)];
      var jam = ('0' + (d === 0 ? 7 + rnd(3) : 7 + rnd(14))).slice(-2) + ':' + ('0' + rnd(60)).slice(-2), tg = tambahHari_(hari, d);
      rowsO.push(['LK-' + acakKode_(5), tg + ' ' + jam, t[0], orang[pi], '62857' + (2100000 + pi * 7919), ambil, ambil === 'Ambil di tempat' ? '' : jalan[pi % jalan.length] + (2 + pi * 3) + ', ' + ['pagar hitam', 'sebelah masjid', 'depan warung', 'rumah cat hijau'][pi % 4],
        rnd(6) === 0 ? 'Tolong dibungkus rapi buat kado' : '', JSON.stringify(items), String(total), st, st === 'Baru' ? tg + ' ' + jam : tambahHari_(tg, st === 'Selesai' ? 1 : 0) + ' 16:00']);
    }
  }
  shO.getRange(2, 1, rowsO.length, KOL_ORDER.length).setNumberFormat('@').setValues(rowsO);
  SpreadsheetApp.flush();
  return rowsT.length + ' lapak, ' + rowsP.length + ' produk, dan ' + rowsO.length + ' pesanan contoh dibuat. PIN semua lapak contoh: 246810.';
}
