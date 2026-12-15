/**
 * SISTEM STOK OPNAME KDKMP v2 - Backend (Google Apps Script, bound ke Spreadsheet)
 * Langkah awal: jalankan setup() satu kali, lalu ganti PIN dengan setPin('xxxx').
 *
 * Mengikuti Praktik Terbaik Apps Script:
 *  - panggilan ke layanan Spreadsheet diminimalkan (baca/tulis batch, tanpa baca-tulis bergantian)
 *  - CacheService untuk master produk, target sesi, status sesi, dan peta baris
 *  - tidak memakai library eksternal (google.script.run dipanggil sesering mungkin tanpa beban startup)
 *  - kunci (LockService) hanya membungkus bagian yang menulis
 */

const TZ = Session.getScriptTimeZone();

// true  = produk rusak ikut dihitung dalam TOTAL STOK FISIK
// false = produk rusak dikeluarkan dari total fisik (jadi masuk selisih)
const RUSAK_MASUK_TOTAL = true;

// true = buat sheet LAPORAN_<id> tiap sesi disetujui. false = hemat sel (data tetap ada di ARSIP_SO)
const BUAT_SHEET_LAPORAN_HARIAN = false;

const VERSI = '1.3.0';
const MASTER_TTL = 600;     // detik, master produk di cache
const SESI_TTL = 21600;     // detik, data sesi di cache (maksimum CacheService)

const HEAD = {
  MASTER_PRODUK: ['SKU / BARCODE', 'NAMA PRODUK', 'PRODUSEN / PRINCIPLE', 'PT', 'PCS IN CTN', 'ON HAND / STOK SISTEM', 'AKTIF'],
  PETUGAS: ['NAMA', 'PERAN', 'AKTIF'],
  SESI_SO: ['ID', 'TANGGAL', 'MODE', 'JUMLAH SKU', 'STATUS', 'DIBUAT OLEH', 'DISETUJUI OLEH', 'TGL APPROVAL', 'CATATAN'],
  TARGET_SO: ['ID SESI', 'SKU'],
  HASIL_SO: ['ID SESI', 'SKU', 'TGL PO', 'CTN', 'PCS', 'STOK GROCERY', 'PRODUK RUSAK', 'TGL EXPIRED', 'KETERANGAN', 'PETUGAS', 'WAKTU', 'ON HAND SNAPSHOT', 'STOK AWAL'],
  STOK_TERAKHIR: ['SKU', 'TOTAL FISIK TERAKHIR', 'ID SESI', 'TGL HITUNG TERAKHIR']
};

const REPORT_HEAD = ['PRODUSEN / PRINCIPLE', 'TGL PO', 'NAMA PRODUK', 'PT', 'SKU / BARCODE', 'PCS IN CTN', 'CTN', 'PCS',
  'STOK AWAL (PCS)', 'STOK GROCERY (PCS)', 'GUDANG (PCS)', 'PRODUK RUSAK (PCS)', 'TOTAL STOK FISIK',
  'ON HAND / STOK SISTEM', 'SELISIH', 'TGL EXPIRED', 'HILANG (PCS)', 'KETERANGAN / STATUS'];

/* ================= Setup ================= */

function setup() {
  hanyaPemilik_();
  const ss = SpreadsheetApp.getActive();
  Object.keys(HEAD).forEach(function (n) {
    const sh = ss.getSheetByName(n) || ss.insertSheet(n);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, HEAD[n].length).setValues([HEAD[n]]).setFontWeight('bold').setBackground('#d9ead3');
      sh.setFrozenRows(1);
    }
  });
  const pg = ss.getSheetByName('PENGATURAN');
  if (pg.getLastRow() < 2) pg.getRange(2, 1, 5, 2).setValues([['JENIS', 'Desa'], ['NAMA', ''], ['KECAMATAN', ''], ['KABUPATEN', ''], ['WA', '']]);
  // SKU/barcode harus teks agar angka panjang tidak berubah jadi notasi ilmiah
  [['MASTER_PRODUK', 1], ['TARGET_SO', 2], ['HASIL_SO', 2], ['STOK_TERAKHIR', 1]].forEach(function (x) {
    const sh = ss.getSheetByName(x[0]);
    sh.getRange(2, x[1], sh.getMaxRows() - 1, 1).setNumberFormat('@');
  });
}

// Hanya pemilik skrip. Tombol Run di editor tidak bisa mengirim argumen: pakai menu SIMOP > Atur PIN admin.
function setPin(newPin) {
  hanyaPemilik_();
  simpanPin_(newPin);
}

// Trigger sederhana: edit manual master produk di sheet langsung membersihkan cache
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    const n = e.range.getSheet().getName();
    if (n === 'MASTER_PRODUK') cdel_('master');
    else if (n === 'PENGATURAN') cdel_('cfg');
    else if (n === 'PETUGAS') cdel_('pet');
  } catch (err) { /* dipanggil dari luar editor: abaikan */ }
}

/* ================= Helper umum ================= */

function sh_(n) {
  const s = SpreadsheetApp.getActive().getSheetByName(n);
  if (!s) throw new Error('Sheet ' + n + ' tidak ditemukan. Jalankan setup() terlebih dahulu.');
  return s;
}
function s_(v) { return String(v == null ? '' : v).trim(); }
function n_(v) { return Number(v) || 0; }
function d_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : s_(v); }

// Baca seluruh sheet KECIL (PETUGAS, SESI_SO) dalam satu panggilan
function rows_(name) {
  const v = sh_(name).getDataRange().getValues();
  const h = v.shift();
  const out = [];
  v.forEach(function (r, i) {
    if (r.some(function (c) { return c !== ''; })) {
      const o = { _row: i + 2 };
      h.forEach(function (k, j) { o[k] = r[j]; });
      out.push(o);
    }
  });
  return out;
}

// Pastikan sheet punya cukup baris sebelum setValues (setValues tidak menambah baris otomatis)
function ensureRows_(sh, lastRowNeeded) {
  const max = sh.getMaxRows();
  if (max < lastRowNeeded) sh.insertRowsAfter(max, lastRowNeeded - max);
}

// Ambil blok baris milik satu sesi dari sheet besar (kolom ID SESI di kolom A): 2 panggilan saja
function block_(name, ncols, id) {
  const sh = sh_(name);
  const last = sh.getLastRow();
  if (last < 2) return { start: 0, rows: [] };
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  let a = -1, b = -1;
  for (let i = 0; i < ids.length; i++) {
    if (s_(ids[i][0]) === id) { if (a < 0) a = i; b = i; }
  }
  if (a < 0) return { start: 0, rows: [] };
  return { start: a + 2, rows: sh.getRange(a + 2, 1, b - a + 1, ncols).getValues() };
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) { throw new Error('Server sedang sibuk. Coba lagi sebentar.'); }
  // flush: tulisan harus sudah masuk sheet sebelum giliran pengguna berikutnya
  try { const hasil = fn(); SpreadsheetApp.flush(); return hasil; } finally { lock.releaseLock(); }
}

// PIN dikirim klien sebagai "pin\u0001idPerangkat". Kunci 5x salah berlaku per perangkat; 30x salah dari semua perangkat mengunci global.
function pinMentah_(raw) {
  const x = String(raw == null ? '' : raw).split('\u0001');
  return { pin: s_(x[0]), dev: String(x[1] || 'x').replace(/[^a-zA-Z0-9]/g, '').slice(0, 32) || 'x' };
}

function checkPin_(raw) {
  const q = pinMentah_(raw), sp = PropertiesService.getScriptProperties();
  const utama = s_(sp.getProperty('PIN')), akun = akunAdmin_();
  if (!utama && !Object.keys(akun).length) throw new Error('PIN admin belum diatur. Pemilik: buka web app lalu kartu Penyiapan awal, atau menu SIMOP > Atur PIN admin.');
  if (utama === 'undefined') throw new Error('PIN admin tidak valid (pernah tersimpan sebagai kata "undefined"). Pemilik: di spreadsheet buka menu SIMOP > Atur PIN admin.');
  const c = CacheService.getScriptCache(), kd = 'pf_' + q.dev;
  const fd = Number(c.get(kd)) || 0, fg = Number(c.get('pinfail')) || 0;
  if (fd >= 5 || fg >= 30) throw new Error('Terlalu banyak PIN salah. Akses admin dikunci 10 menit untuk perangkat ini.');
  let siapa = null;
  Object.keys(akun).forEach(function (n) { if (!siapa && cocokPin_(q.pin, akun[n])) siapa = n; });
  if (!siapa && utama && cocokPin_(q.pin, utama)) {
    siapa = 'Admin utama';
    if (utama.indexOf('h1$') !== 0 && q.pin.length >= 6) sp.setProperty('PIN', hashPin_(q.pin));
  }
  if (!siapa) {
    c.put(kd, String(fd + 1), 600); c.put('pinfail', String(fg + 1), 600);
    const sisa = 4 - fd;
    throw new Error(sisa > 0 ? 'PIN salah. Sisa percobaan: ' + sisa + '.' : 'PIN salah. Akses admin dikunci 10 menit untuk perangkat ini.');
  }
  if (fd) c.remove(kd);
  ADMIN_AKTIF_ = siapa;
}

function shuffle_(a) {
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    const t = a[i]; a[i] = a[j]; a[j] = t;
  }
  return a;
}

/* ================= Cache (dipecah per 40 KB karena batas 100 KB/kunci) ================= */

function cget_(key) {
  const c = CacheService.getScriptCache();
  const n = Number(c.get(key + '#n'));
  if (!n) return null;
  const keys = [];
  for (let i = 0; i < n; i++) keys.push(key + '#' + i);
  const m = c.getAll(keys);
  let s = '';
  for (let i = 0; i < keys.length; i++) {
    if (m[keys[i]] == null) return null;
    s += m[keys[i]];
  }
  try { return JSON.parse(s); } catch (e) { return null; }
}

function cput_(key, obj, ttl) {
  const s = JSON.stringify(obj);
  const size = 40000;
  const n = Math.max(1, Math.ceil(s.length / size));
  const m = {};
  for (let i = 0; i < n; i++) m[key + '#' + i] = s.substr(i * size, size);
  m[key + '#n'] = String(n);
  CacheService.getScriptCache().putAll(m, ttl);
}

function cdel_(key) {
  const c = CacheService.getScriptCache();
  const n = Number(c.get(key + '#n')) || 0;
  const keys = [key + '#n'];
  for (let i = 0; i < n; i++) keys.push(key + '#' + i);
  c.removeAll(keys);
}

/* ================= Data terkait cache ================= */

// Master produk TANPA on hand (on hand sering berubah, dibaca langsung bila perlu)
function master_() {
  let m = cget_('master');
  if (m) return m;
  const sh = sh_('MASTER_PRODUK');
  const last = sh.getLastRow();
  m = [];
  if (last >= 2) {
    sh.getRange(2, 1, last - 1, 7).getValues().forEach(function (r) {
      const sku = s_(r[0]);
      if (!sku) return;
      m.push({ sku: sku, nama: s_(r[1]), principal: s_(r[2]), pt: s_(r[3]), isi: n_(r[4]) || 1, aktif: s_(r[6]).toUpperCase() !== 'TIDAK' });
    });
  }
  cput_('master', m, MASTER_TTL);
  return m;
}

function masterMap_() {
  const o = {};
  master_().forEach(function (p) { o[p.sku] = p; });
  return o;
}

function targets_(id) {
  let t = cget_('tgt_' + id);
  if (t) return t;
  t = block_('TARGET_SO', 2, id).rows.map(function (r) { return s_(r[1]); });
  cput_('tgt_' + id, t, SESI_TTL);
  return t;
}

// Peta SKU -> nomor baris di HASIL_SO untuk satu sesi (agar simpan = 1 tulis, tanpa baca ulang sheet)
function rowMap_(id) {
  let m = cget_('row_' + id);
  if (m) return m;
  m = {};
  const blk = block_('HASIL_SO', 2, id);
  blk.rows.forEach(function (r, i) { if (s_(r[0]) === id) m[s_(r[1])] = blk.start + i; });
  cput_('row_' + id, m, SESI_TTL);
  return m;
}

function stokTerakhir_() {
  const sh = sh_('STOK_TERAKHIR');
  const last = sh.getLastRow();
  const out = {};
  if (last >= 2) {
    sh.getRange(2, 1, last - 1, 4).getValues().forEach(function (r) {
      if (s_(r[0])) out[s_(r[0])] = { total: n_(r[1]), id: s_(r[2]), tgl: d_(r[3]) };
    });
  }
  return out;
}

/* ================= Sesi ================= */

function sesObj_(r) {
  return {
    id: s_(r.ID), tanggal: d_(r.TANGGAL), mode: s_(r.MODE), jumlah: n_(r['JUMLAH SKU']),
    status: s_(r.STATUS), dibuat: s_(r['DIBUAT OLEH']), disetujui: s_(r['DISETUJUI OLEH']), catatan: s_(r.CATATAN)
  };
}

function findSesi_(id) {
  const r = rows_('SESI_SO').find(function (x) { return s_(x.ID) === id; });
  if (!r) throw new Error('Sesi tidak ditemukan.');
  return r;
}

function sesStatus_(id) {
  const c = CacheService.getScriptCache();
  let v = c.get('st_' + id);
  if (v) return v;
  v = s_(findSesi_(id).STATUS);
  c.put('st_' + id, v, SESI_TTL);
  return v;
}

// Satu tulis untuk kolom STATUS..CATATAN
function setSesi_(r, p) {
  const vals = [[
    p.status !== undefined ? p.status : r.STATUS,
    r['DIBUAT OLEH'],
    p.approver !== undefined ? p.approver : r['DISETUJUI OLEH'],
    p.tgl !== undefined ? p.tgl : r['TGL APPROVAL'],
    p.catatan !== undefined ? p.catatan : r.CATATAN
  ]];
  sh_('SESI_SO').getRange(r._row, 5, 1, 5).setValues(vals);
  if (p.status !== undefined) CacheService.getScriptCache().put('st_' + s_(r.ID), p.status, SESI_TTL);
}

function calc_(ctn, pcs, grocery, rusak, isi, onhand) {
  const gudang = n_(ctn) * isi + n_(pcs);
  const total = n_(grocery) + gudang + (RUSAK_MASUK_TOTAL ? n_(rusak) : 0);
  const selisih = total - onhand;
  return { gudang: gudang, total: total, selisih: selisih, hilang: selisih < 0 ? -selisih : 0 };
}

/* ================= Web app ================= */

// Nama berakhiran _ agar tidak bisa dipanggil dari browser.
function include_(nama) {
  return HtmlService.createHtmlOutputFromFile(nama).getContent();
}

function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle(cfg_().judul)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

function getInit_() {
  const petugas = rows_('PETUGAS')
    .filter(function (p) { return s_(p.AKTIF).toUpperCase() !== 'TIDAK' && s_(p.NAMA); })
    .map(function (p) { return { nama: s_(p.NAMA), peran: s_(p.PERAN).toUpperCase() }; });
  const sesi = rows_('SESI_SO').map(sesObj_).reverse();
  return { petugas: petugas, sesi: sesi, cfg: cfg_(), versi: VERSI,
    ohTs: PropertiesService.getScriptProperties().getProperty('OH_TS') || '' };
}

// Satu panggilan untuk memuat semuanya saat halaman dibuka (mengurangi bolak-balik google.script.run)
function getBootstrap(kode) {
  cekKode_(kode);
  const st = statusSistem_();
  if (!st.siap) return { sistem: st, petugas: [], sesi: [], cfg: cfg_(), versi: VERSI, ohTs: '', count: null };
  const d = getInit_();
  d.sistem = st;
  const act = d.sesi.find(function (s) { return s.status === 'BERJALAN'; });
  d.count = act ? countList_(act) : null;
  return d;
}

/* ================= Petugas hitung (blind count: tanpa stok sistem) ================= */

function countList_(sesi) {
  const id = sesi.id;
  const mm = masterMap_();
  const hasil = {};
  block_('HASIL_SO', 13, id).rows.forEach(function (r) {
    if (s_(r[0]) === id) hasil[s_(r[1])] = r;
  });
  const items = [];
  targets_(id).forEach(function (sku) {
    const p = mm[sku];
    if (!p) return;
    const h = hasil[sku];
    items.push({
      sku: sku, nama: p.nama, principal: p.principal, pt: p.pt, isi: p.isi, done: !!h,
      rec: h ? rec_(h) : null
    });
  });
  return { sesi: sesi, items: items };
}

function saveCount(id, petugas, r, kode, pinP) {
  cekKode_(kode);
  if (!petugas_().some(function (p) { return s_(p.NAMA) === s_(petugas) && s_(p.AKTIF).toUpperCase() !== 'TIDAK'; })) throw new Error('Petugas tidak terdaftar atau nonaktif.');
  cekPinPetugas_(petugas, pinP);
  if (!s_(petugas)) throw new Error('Pilih nama petugas dulu.');
  ['ctn', 'pcs', 'grocery', 'rusak'].forEach(function (k) {
    const v = Number(r[k] === '' || r[k] == null ? 0 : r[k]);
    if (!isFinite(v) || v < 0 || Math.floor(v) !== v) throw new Error('Angka harus bilangan bulat 0 atau lebih.');
  });
  const sku = s_(r.sku);
  return withLock_(function () {
    if (sesStatus_(id) !== 'BERJALAN') throw new Error('Sesi tidak sedang berjalan.');
    if (targets_(id).indexOf(sku) < 0) throw new Error('SKU tidak ada di sesi ini.');
    const waktu = new Date(Math.floor(Date.now() / 1000) * 1000);
    const vals = [id, sku, tglOk_(r.tglPo), n_(r.ctn), n_(r.pcs), n_(r.grocery), n_(r.rusak), tglOk_(r.exp),
      aman_(r.ket, 200), aman_(petugas, 60), waktu, '', ''];
    const sh = sh_('HASIL_SO');
    let map = rowMap_(id), lama = null;
    if (map[sku]) {
      lama = sh.getRange(map[sku], 1, 1, 13).getValues()[0];
      if (s_(lama[0]) !== id || s_(lama[1]) !== sku) { // peta baris basi: bangun ulang
        cdel_('row_' + id);
        map = rowMap_(id);
        lama = map[sku] ? sh.getRange(map[sku], 1, 1, 13).getValues()[0] : null;
      }
    }
    if (lama) {
      const a = rec_(lama), b = rec_(vals);
      const sama = ['tglPo', 'ctn', 'pcs', 'grocery', 'rusak', 'exp', 'ket', 'oleh'].every(function (k) { return String(a[k]).replace(/^'/, '') === String(b[k]).replace(/^'/, ''); });
      if (sama) return { rec: a }; // kirim ulang setelah koneksi putus
      // Data sudah diubah orang lain sejak form dibuka: jangan ditimpa diam-diam
      if (!r.timpa && a.versi !== Number(r.versi || 0)) return { konflik: true, rec: a };
    }
    const row = map[sku] || sh.getLastRow() + 1;
    ensureRows_(sh, row);
    sh.getRange(row, 1, 1, 13).setValues([vals]);
    if (!map[sku]) { map[sku] = row; cput_('row_' + id, map, SESI_TTL); }
    CacheService.getScriptCache().remove('rev_' + id);
    return { rec: rec_(vals) };
  });
}

// Penanda versi hasil sesi; kedaluwarsa 2 menit agar edit manual di sheet tetap terbawa
function rev_(id) {
  const c = CacheService.getScriptCache();
  let v = c.get('rev_' + id);
  if (!v) { v = Utilities.getUuid(); c.put('rev_' + id, v, 120); }
  return v;
}

// Daftar petugas di-cache: dibaca pada setiap simpan hitungan
function petugas_() {
  let p = cget_('pet');
  if (!p) { p = rows_('PETUGAS'); cput_('pet', p, 300); }
  return p;
}

function rec_(h) {
  return { tglPo: d_(h[2]), ctn: n_(h[3]), pcs: n_(h[4]), grocery: n_(h[5]), rusak: n_(h[6]), exp: d_(h[7]), ket: s_(h[8]), oleh: s_(h[9]),
    versi: h[10] instanceof Date ? Math.round(h[10].getTime() / 1000) : 0 };
}

// Dipanggil berkala oleh HP petugas agar hasil rekan ikut tampil
function getProgress(id, rev, kode) {
  cekKode_(kode);
  const status = sesStatus_(id);
  const kini = rev_(id); // diambil sebelum membaca data agar tulisan bersamaan tidak terlewat
  if (status === 'BERJALAN' && rev === kini) return { status: status, rev: kini, hasil: null };
  const hasil = {};
  if (status === 'BERJALAN') block_('HASIL_SO', 13, id).rows.forEach(function (r) { if (s_(r[0]) === id) hasil[s_(r[1])] = rec_(r); });
  return { status: status, rev: kini, hasil: hasil };
}

/* ================= Admin (butuh PIN) ================= */

function startSession(mode, jumlah, pembuat, pin) {
  checkPin_(pin);
  mode = mode === 'ACAK' ? 'ACAK' : 'FULL';
  return withLock_(function () {
    const aktif = rows_('SESI_SO').some(function (r) {
      return ['BERJALAN', 'MENUNGGU APPROVAL'].indexOf(s_(r.STATUS)) >= 0;
    });
    if (aktif) throw new Error('Masih ada sesi yang belum selesai.');
    let skus = master_().filter(function (p) { return p.aktif; }).map(function (p) { return p.sku; });
    if (!skus.length) throw new Error('Master produk masih kosong.');
    const dup = duplikatSku_();
    if (dup.length) throw new Error('SKU ganda di master: ' + dup.slice(0, 5).join(', ') + '. Perbaiki dulu.');
    if (mode === 'ACAK') {
      const n = Math.max(1, Math.min(Number(jumlah) || 1, skus.length));
      const last = stokTerakhir_();
      const key = function (k) { return last[k] ? last[k].tgl : ''; };
      // SKU yang belum pernah / paling lama tidak dihitung diprioritaskan; urutan di dalamnya acak
      skus = shuffle_(skus).sort(function (a, b) {
        const x = key(a), y = key(b);
        return x < y ? -1 : (x > y ? 1 : 0);
      }).slice(0, n);
    }
    const now = new Date();
    let id = 'SO-' + Utilities.formatDate(now, TZ, 'yyyyMMdd-HHmmss');
    const dipakai = rows_('SESI_SO').map(function (r) { return s_(r.ID); });
    while (dipakai.indexOf(id) >= 0) id += 'b';
    const ses = sh_('SESI_SO');
    const r1 = ses.getLastRow() + 1;
    ensureRows_(ses, r1);
    ses.getRange(r1, 1, 1, 9).setValues([[id, Utilities.formatDate(now, TZ, 'yyyy-MM-dd'), mode, skus.length, 'BERJALAN', aman_(pembuat, 60), '', '', '']]);
    const t = sh_('TARGET_SO');
    const r2 = t.getLastRow() + 1;
    ensureRows_(t, r2 + skus.length - 1);
    t.getRange(r2, 1, skus.length, 2).setValues(skus.map(function (s) { return [id, s]; }));
    cput_('tgt_' + id, skus, SESI_TTL);
    CacheService.getScriptCache().put('st_' + id, 'BERJALAN', SESI_TTL);
    catat_('MULAI SESI', id, pembuat, mode + ', ' + skus.length + ' SKU');
    return id;
  });
}

// Selesai hitung: kunci ON HAND & STOK AWAL ke hasil, lalu kirim ke approval
function finalizeSession(id, pin) {
  checkPin_(pin);
  return withLock_(function () {
    const sesi = findSesi_(id);
    if (s_(sesi.STATUS) !== 'BERJALAN') throw new Error('Sesi tidak sedang berjalan.');
    const blk = block_('HASIL_SO', 13, id);
    const done = {};
    blk.rows.forEach(function (r) { if (s_(r[0]) === id) done[s_(r[1])] = true; });
    const belum = targets_(id).filter(function (sku) { return !done[sku]; }).length;
    if (belum) throw new Error(belum + ' SKU belum dihitung.');
    const m = sh_('MASTER_PRODUK');
    const last = m.getLastRow();
    const onhand = {};
    if (last >= 2) m.getRange(2, 1, last - 1, 6).getValues().forEach(function (r) { onhand[s_(r[0])] = n_(r[5]); });
    const prev = stokTerakhir_();
    blk.rows.forEach(function (r) {
      if (s_(r[0]) === id) {
        const sku = s_(r[1]);
        r[11] = onhand[sku] || 0;
        r[12] = prev[sku] ? prev[sku].total : '';
      }
    });
    sh_('HASIL_SO').getRange(blk.start, 1, blk.rows.length, 13).setValues(blk.rows);
    setSesi_(sesi, { status: 'MENUNGGU APPROVAL' });
    catat_('SELESAI HITUNG', id, '', blk.rows.length + ' baris dikunci');
    return true;
  });
}

function approveSession(id, pin, approver, keputusan, catatan) {
  checkPin_(pin);
  return withLock_(function () {
    const sesi = findSesi_(id);
    if (s_(sesi.STATUS) !== 'MENUNGGU APPROVAL') throw new Error('Sesi belum menunggu approval.');
    if (!rows_('PETUGAS').some(function (p) { return s_(p.NAMA) === s_(approver) && s_(p.PERAN).toUpperCase() === 'APPROVER' && s_(p.AKTIF).toUpperCase() !== 'TIDAK'; })) throw new Error('Pilih approver yang terdaftar dan aktif.');
    if (keputusan !== 'SETUJU' && keputusan !== 'TOLAK') keputusan = 'TOLAK';
    const tgl = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
    if (keputusan === 'SETUJU') {
      const rep = buildReport_(id);
      if (BUAT_SHEET_LAPORAN_HARIAN) writeReportSheet_(id, rep);
      updateStokTerakhir_(id, rep);
      arsipkan_(id, d_(sesi.TANGGAL), rep);
      setSesi_(sesi, { status: 'SELESAI', approver: aman_(approver, 60), tgl: tgl, catatan: aman_(catatan, 200) });
      catat_('DISETUJUI', id, approver, catatan);
    } else {
      setSesi_(sesi, { status: 'BERJALAN', approver: aman_(approver, 60), tgl: tgl, catatan: 'DITOLAK: ' + aman_(catatan, 200) });
      catat_('DITOLAK', id, approver, catatan);
    }
    return true;
  });
}

function buildReport_(id, final) {
  const mm = masterMap_();
  const rows = [];
  (final ? [] : block_('HASIL_SO', 13, id).rows).forEach(function (h) {
    if (s_(h[0]) !== id) return;
    const sku = s_(h[1]);
    const p = mm[sku] || { nama: '', principal: '', pt: '', isi: 1 };
    const onhand = n_(h[11]);
    const c = calc_(h[3], h[4], h[5], h[6], p.isi, onhand);
    const status = c.selisih === 0 ? 'SESUAI' : (c.selisih < 0 ? 'KURANG' : 'LEBIH');
    rows.push([p.principal, d_(h[2]), p.nama, p.pt, sku, p.isi, n_(h[3]), n_(h[4]),
      h[12] === '' ? '' : n_(h[12]), n_(h[5]), c.gudang, n_(h[6]), c.total, onhand, c.selisih, d_(h[7]), c.hilang,
      status + (s_(h[8]) ? ' - ' + s_(h[8]) : '')]);
  });
  if (!rows.length) { // laporan final, atau data mentah sudah dibersihkan: ambil dari ARSIP_SO
    const tgl = d_(findSesi_(id).TANGGAL);
    arsipQuery_(tgl, tgl, 'SEMUA').forEach(function (r) { if (s_(r[1]) === id) rows.push(r.slice(AR)); });
  }
  if (final && !rows.length) return buildReport_(id);
  rows.sort(function (a, b) { return String(a[2]).localeCompare(String(b[2])); });
  const sum = { totalSku: rows.length, sesuai: 0, kurang: 0, lebih: 0, totalHilang: 0, totalSelisih: 0 };
  rows.forEach(function (r) {
    if (r[14] === 0) sum.sesuai++; else if (r[14] < 0) sum.kurang++; else sum.lebih++;
    sum.totalHilang += r[16];
    sum.totalSelisih += r[14];
  });
  return { head: REPORT_HEAD, rows: rows, summary: sum };
}

function getReport(id, pin) {
  checkPin_(pin);
  const sesi = findSesi_(id);
  if (s_(sesi.STATUS) === 'BERJALAN') throw new Error('Sesi masih berjalan, laporan belum tersedia.');
  if (s_(sesi.STATUS) === 'DIBATALKAN') throw new Error('Sesi ini dibatalkan, tidak ada laporan.');
  const rep = buildReport_(id, s_(sesi.STATUS) === 'SELESAI');
  rep.sesi = sesObj_(sesi);
  rep.wa = teksWA_(rep);
  rep.url = SpreadsheetApp.getActive().getUrl();
  return rep;
}

function writeReportSheet_(id, rep) {
  const ss = SpreadsheetApp.getActive();
  const name = 'LAPORAN_' + id;
  const old = ss.getSheetByName(name);
  if (old) ss.deleteSheet(old);
  const sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, REPORT_HEAD.length).setValues([REPORT_HEAD]).setFontWeight('bold').setBackground('#d9ead3').setWrap(true);
  if (rep.rows.length) {
    ensureRows_(sh, rep.rows.length + 1);
    sh.getRange(2, 5, rep.rows.length, 1).setNumberFormat('@');
    sh.getRange(2, 1, rep.rows.length, REPORT_HEAD.length).setValues(rep.rows);
  }
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, REPORT_HEAD.length);
}

// Ringkasan total fisik terakhir per SKU: dasar STOK AWAL dan prioritas cycle count
function updateStokTerakhir_(id, rep) {
  const sh = sh_('STOK_TERAKHIR');
  const cur = stokTerakhir_();
  const tgl = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  rep.rows.forEach(function (r) { cur[r[4]] = { total: r[12], id: id, tgl: tgl }; });
  const out = Object.keys(cur).map(function (k) { return [k, cur[k].total, cur[k].id, cur[k].tgl]; });
  sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), 4).clearContent();
  if (out.length) {
    ensureRows_(sh, out.length + 1);
    sh.getRange(2, 1, out.length, 1).setNumberFormat('@');
    sh.getRange(2, 1, out.length, 4).setValues(out);
  }
}

/* ================= Stok sistem & master produk (butuh PIN) ================= */

function getOnHand(pin) {
  checkPin_(pin);
  const sh = sh_('MASTER_PRODUK');
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 6).getValues()
    .filter(function (r) { return s_(r[0]); })
    .map(function (r) { return { sku: s_(r[0]), nama: s_(r[1]), principal: s_(r[2]), onhand: n_(r[5]) }; });
}

// Hanya menerima SKU yang berubah; tulis kolom ON HAND dalam satu perintah
function saveOnHand(pin, list) {
  checkPin_(pin);
  return withLock_(function () {
    const sh = sh_('MASTER_PRODUK');
    const last = sh.getLastRow();
    if (last < 2) return 0;
    const skus = sh.getRange(2, 1, last - 1, 1).getValues();
    const col = sh.getRange(2, 6, last - 1, 1).getValues();
    if (!Array.isArray(list)) throw new Error('Data tidak valid.');
    const map = Object.create(null);
    list.forEach(function (x) {
      const v = x.onhand === '' || x.onhand == null ? NaN : Number(x.onhand);
      if (!isFinite(v) || v < 0 || Math.floor(v) !== v) throw new Error('On hand harus bilangan bulat 0 atau lebih.');
      map[s_(x.sku)] = v;
    });
    // Tulis hanya baris yang berubah (baris berurutan digabung) agar rumus di baris lain tetap utuh
    let changed = 0, mulai = 0, blok = [];
    const tulis = function () {
      if (blok.length) sh.getRange(mulai, 6, blok.length, 1).setValues(blok);
      blok = [];
    };
    skus.forEach(function (r, i) {
      const k = s_(r[0]);
      if (k in map && col[i][0] !== map[k]) {
        if (!blok.length) mulai = i + 2;
        blok.push([map[k]]); changed++;
      } else tulis();
    });
    tulis();
    PropertiesService.getScriptProperties().setProperty('OH_TS', Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'));
    catat_('UBAH ON HAND', '', '', changed + ' produk');
    return changed;
  });
}

function addProduct(pin, p) {
  checkPin_(pin);
  return withLock_(function () {
    const sku = aman_(p.sku, 60);
    if (!sku || !s_(p.nama)) throw new Error('SKU dan nama produk wajib diisi.');
    if (master_().some(function (x) { return x.sku === sku; })) throw new Error('SKU sudah ada.');
    const sh = sh_('MASTER_PRODUK');
    const row = sh.getLastRow() + 1;
    ensureRows_(sh, row);
    sh.getRange(row, 1).setNumberFormat('@');
    sh.getRange(row, 1, 1, 7).setValues([[sku, aman_(p.nama, 120), aman_(p.principal, 80), aman_(p.pt, 80), Math.max(1, Math.floor(Number(p.isi)) || 1), Math.max(0, Math.floor(Number(p.onhand) || 0)), 'YA']]);
    cdel_('master');
    return true;
  });
}

/* ================= Arsip harian & laporan Agrinas (Senin/Jumat) ================= */

HEAD.ARSIP_SO = ['TANGGAL SO', 'ID SESI'].concat(REPORT_HEAD);
HEAD.LAPORAN_AGRINAS = ['ID LAPORAN', 'DARI TANGGAL', 'SAMPAI TANGGAL', 'JUMLAH SKU', 'DIBUAT OLEH', 'WAKTU'];
HEAD.LOG_SISTEM = ['WAKTU', 'AKSI', 'ID SESI', 'OLEH', 'DETAIL'];
HEAD.PENGATURAN = ['KUNCI', 'NILAI'];

const AR = 2; // geser kolom: ARSIP_SO = [TANGGAL, ID SESI] + kolom laporan

function addDay_(s, n) {
  const d = Utilities.parseDate(s, TZ, 'yyyy-MM-dd');
  d.setDate(d.getDate() + n);
  return Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
}

function cekTgl_(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s_(s))) throw new Error('Format tanggal tidak valid.');
  return s_(s);
}

// Dipanggil saat sesi disetujui: salinan permanen (append-only) hasil SO per tanggal
function arsipkan_(id, tgl, rep) {
  if (!rep.rows.length) return;
  const sh = sh_('ARSIP_SO');
  const last = sh.getLastRow();
  const ada = last >= 2 ? sh.getRange(2, 2, last - 1, 1).getValues().map(function (r) { return s_(r[0]); }).indexOf(id) : -1;
  const start = ada >= 0 ? ada + 2 : last + 1;
  ensureRows_(sh, start + rep.rows.length - 1);
  sh.getRange(start, 1, rep.rows.length, 1).setNumberFormat('@');
  sh.getRange(start, 1 + AR + 4, rep.rows.length, 1).setNumberFormat('@'); // kolom SKU
  sh.getRange(start, 1, rep.rows.length, HEAD.ARSIP_SO.length)
    .setValues(rep.rows.map(function (r) { return [tgl, id].concat(r); }));
}

// mode: SEMUA = semua hasil per tanggal; TERBARU = hasil terakhir tiap SKU dalam rentang
function arsipQuery_(dari, sampai, mode) {
  const sh = sh_('ARSIP_SO');
  const last = sh.getLastRow();
  if (last < 2) return [];
  const tg = sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return d_(r[0]); });
  let a = -1, b = -1;
  tg.forEach(function (t, i) { if (t >= dari && t <= sampai) { if (a < 0) a = i; b = i; } });
  if (a < 0) return [];
  let rows = sh.getRange(a + 2, 1, b - a + 1, HEAD.ARSIP_SO.length).getValues()
    .filter(function (r, i) { const t = tg[a + i]; return t >= dari && t <= sampai; })
    .map(function (r) { return r.map(function (v) { return v instanceof Date ? d_(v) : v; }); });
  if (mode === 'TERBARU') {
    const best = {};
    rows.forEach(function (r) {
      const k = s_(r[AR + 4]);
      if (!best[k] || String(r[0] + r[1]) >= String(best[k][0] + best[k][1])) best[k] = r;
    });
    rows = Object.keys(best).map(function (k) { return best[k]; });
  }
  rows.sort(function (x, y) { return String(x[0]).localeCompare(String(y[0])) || String(x[AR + 2]).localeCompare(String(y[AR + 2])); });
  return rows;
}

function getArsip(pin, dari, sampai, mode) {
  checkPin_(pin);
  const rows = arsipQuery_(cekTgl_(dari), cekTgl_(sampai), mode === 'TERBARU' ? 'TERBARU' : 'SEMUA');
  const g = {}, ringkas = [];
  rows.forEach(function (r) {
    const k = r[0] + '|' + r[1];
    if (!g[k]) { g[k] = { tgl: r[0], id: r[1], sku: 0, kurang: 0, lebih: 0, hilang: 0 }; ringkas.push(g[k]); }
    const o = g[k], sel = n_(r[AR + 14]);
    o.sku++; if (sel < 0) o.kurang++; else if (sel > 0) o.lebih++;
    o.hilang += n_(r[AR + 16]);
  });
  return { head: HEAD.ARSIP_SO, rows: rows, ringkas: ringkas };
}

function writeTable_(name, head, rows, skuCol) {
  const ss = SpreadsheetApp.getActive();
  const old = ss.getSheetByName(name);
  if (old) ss.deleteSheet(old);
  const sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#d9ead3').setWrap(true);
  ensureRows_(sh, rows.length + 1);
  sh.getRange(2, skuCol, rows.length, 1).setNumberFormat('@');
  sh.getRange(2, 1, rows.length, head.length).setValues(rows);
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, head.length);
}

// Membekukan SO satu tanggal (Senin/Jumat) sebagai laporan Agrinas: sheet AGRINAS_yyyymmdd (18 kolom) + catatan
function catatAgrinas(pin, tgl, oleh) {
  checkPin_(pin);
  tgl = cekTgl_(tgl);
  return withLock_(function () {
    const rows = arsipQuery_(tgl, tgl, 'TERBARU'); // bila ada hitung ulang di hari itu, ambil yang terakhir
    if (!rows.length) throw new Error('Tidak ada SO yang disetujui pada tanggal ' + tgl + '.');
    const id = 'AG-' + tgl.replace(/-/g, '');
    const name = 'AGRINAS_' + tgl.replace(/-/g, '');
    writeTable_(name, REPORT_HEAD, rows.map(function (r) { return r.slice(AR); }), 5);
    const lg = sh_('LAPORAN_AGRINAS');
    const last = lg.getLastRow();
    let row = last + 1;
    if (last >= 2) lg.getRange(2, 1, last - 1, 1).getValues().forEach(function (r, i) { if (s_(r[0]) === id) row = i + 2; });
    ensureRows_(lg, row);
    lg.getRange(row, 1, 1, 6).setValues([[id, tgl, tgl, rows.length, aman_(oleh, 60), new Date()]]);
    catat_('LAPORAN AGRINAS', '', oleh, tgl + ': ' + rows.length + ' SKU');
    return { sheet: name, jumlah: rows.length };
  });
}
