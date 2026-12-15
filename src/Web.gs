/**
 * WEB.GS - Tugas yang dulu harus dikerjakan di spreadsheet, kini bisa dari web app.
 * Penyiapan awal & atur ulang PIN: khusus pemilik skrip. Selebihnya: cukup PIN admin.
 */

function pemilik_() { try { hanyaPemilik_(); return true; } catch (e) { return false; } }

function statusSistem_() {
  const ss = SpreadsheetApp.getActive();
  const siap = Object.keys(HEAD).every(function (n) { return !!ss.getSheetByName(n); });
  const p = s_(PropertiesService.getScriptProperties().getProperty('PIN'));
  return { siap: siap, pinAda: (p.length >= 6 && p !== 'undefined') || Object.keys(akunAdmin_()).length > 0, pemilik: pemilik_() };
}

/* ---------- Pemilik: penyiapan awal tanpa menu spreadsheet ---------- */
function webSiapkan() { hanyaPemilik_(); setup(); catat_('SIAPKAN SISTEM (web)', '', '', ''); return statusSistem_(); }
function webAturPin(pinBaru) { hanyaPemilik_(); simpanPin_(pinBaru); catat_('ATUR PIN (web)', '', '', ''); return true; }

/* ---------- Petugas ---------- */
function getPetugasAdmin(pin) {
  checkPin_(pin);
  return rows_('PETUGAS').filter(function (p) { return s_(p.NAMA); }).map(function (p) {
    return { row: p._row, nama: s_(p.NAMA), peran: s_(p.PERAN).toUpperCase() === 'APPROVER' ? 'APPROVER' : 'PENGHITUNG', aktif: s_(p.AKTIF).toUpperCase() !== 'TIDAK' };
  });
}

function simpanPetugas(pin, p) {
  checkPin_(pin);
  const nama = bersih_(p.nama, 60), peran = p.peran === 'APPROVER' ? 'APPROVER' : 'PENGHITUNG';
  if (!nama) throw new Error('Nama wajib diisi.');
  return withLock_(function () {
    const sh = sh_('PETUGAS'), ada = rows_('PETUGAS'), row = Number(p.row) || 0;
    if (row && !ada.some(function (x) { return x._row === row; })) throw new Error('Data berubah. Muat ulang daftar petugas.');
    if (ada.some(function (x) { return x._row !== row && s_(x.NAMA).toLowerCase() === nama.toLowerCase(); })) throw new Error('Nama sudah ada.');
    const baris = row || sh.getLastRow() + 1;
    ensureRows_(sh, baris);
    sh.getRange(baris, 1, 1, 3).setValues([[aman_(nama, 60), peran, p.aktif === false ? 'TIDAK' : 'YA']]);
    cdel_('pet');
    catat_('UBAH PETUGAS', '', '', nama + ' / ' + peran + (p.aktif === false ? ' / nonaktif' : ''));
    return true;
  });
}

/* ---------- Produk: daftar, ubah, impor ---------- */
function getMasterAdmin(pin) {
  checkPin_(pin);
  const sh = sh_('MASTER_PRODUK'), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 7).getValues().map(function (r, i) {
    return { row: i + 2, sku: s_(r[0]), nama: s_(r[1]), principal: s_(r[2]), pt: s_(r[3]), isi: n_(r[4]) || 1, onhand: n_(r[5]), aktif: s_(r[6]).toUpperCase() !== 'TIDAK' };
  }).filter(function (p) { return p.sku || p.nama; });
}

// SKU tidak diubah di sini (kuncinya sesi dan arsip). Untuk produk yang tidak dipakai lagi: nonaktifkan.
function ubahProduk(pin, p) {
  checkPin_(pin);
  const row = Number(p.row);
  if (!(row >= 2) || !s_(p.nama)) throw new Error('Nama produk wajib diisi.');
  return withLock_(function () {
    const sh = sh_('MASTER_PRODUK');
    if (s_(sh.getRange(row, 1).getValue()) !== s_(p.sku)) throw new Error('Data berubah. Muat ulang daftar produk.');
    sh.getRange(row, 2, 1, 4).setValues([[aman_(p.nama, 120), aman_(p.principal, 80), aman_(p.pt, 80), Math.max(1, Math.floor(Number(p.isi)) || 1)]]);
    sh.getRange(row, 7).setValue(p.aktif === false ? 'TIDAK' : 'YA');
    cdel_('master');
    catat_('UBAH PRODUK', '', '', s_(p.sku));
    return true;
  });
}

function tulisRuns_(sh, col, peta) {
  const baris = Object.keys(peta).map(Number).sort(function (a, b) { return a - b; });
  let i = 0;
  while (i < baris.length) {
    let j = i;
    while (j + 1 < baris.length && baris[j + 1] === baris[j] + 1) j++;
    sh.getRange(baris[i], col, j - i + 1, 1).setValues(baris.slice(i, j + 1).map(function (r) { return [peta[r]]; }));
    i = j + 1;
  }
}

// Upsert massal: SKU yang sudah ada diperbarui, yang baru ditambahkan. On hand hanya ditimpa bila diisi.
function importProduk(pin, list) {
  checkPin_(pin);
  if (!Array.isArray(list) || !list.length) throw new Error('Tidak ada data untuk diimpor.');
  return withLock_(function () {
    const sh = sh_('MASTER_PRODUK'), last = sh.getLastRow();
    const data = last >= 2 ? sh.getRange(2, 1, last - 1, 5).getValues() : [];
    const g = last >= 2 ? sh.getRange(2, 7, last - 1, 1).getValues() : [];
    const idx = Object.create(null);
    data.forEach(function (r, i) { if (s_(r[0])) idx[s_(r[0])] = i; });
    const baruRows = [], ohMap = {};
    let baru = 0, ubah = 0;
    list.forEach(function (x) {
      const sku = aman_(x.sku, 60), nama = aman_(x.nama, 120);
      if (!sku || !nama) return;
      const aktif = x.aktif === false ? 'TIDAK' : 'YA';
      const adaOh = x.onhand !== '' && x.onhand != null && Number(x.onhand) >= 0;
      const oh = adaOh ? Math.floor(Number(x.onhand)) : 0;
      const nilai = [sku, nama, aman_(x.principal, 80), aman_(x.pt, 80), Math.max(1, Math.floor(Number(x.isi)) || 1)];
      const k = sku in idx ? idx[sku] : -1;
      if (k >= 0 && k < data.length) { data[k] = nilai; g[k] = [aktif]; if (adaOh) ohMap[k + 2] = oh; ubah++; }
      else if (k >= data.length) baruRows[k - data.length] = nilai.concat([oh, aktif]);
      else { idx[sku] = data.length + baruRows.length; baruRows.push(nilai.concat([oh, aktif])); baru++; }
    });
    if (data.length) {
      sh.getRange(2, 1, data.length, 1).setNumberFormat('@');
      sh.getRange(2, 1, data.length, 5).setValues(data);
      sh.getRange(2, 7, data.length, 1).setValues(g);
      tulisRuns_(sh, 6, ohMap);
    }
    if (baruRows.length) {
      const r0 = Math.max(last, 1) + 1;
      ensureRows_(sh, r0 + baruRows.length - 1);
      sh.getRange(r0, 1, baruRows.length, 1).setNumberFormat('@');
      sh.getRange(r0, 1, baruRows.length, 7).setValues(baruRows);
    }
    cdel_('master');
    catat_('IMPOR PRODUK', '', '', baru + ' baru, ' + ubah + ' diperbarui');
    return { baru: baru, ubah: ubah };
  });
}

/* ---------- Perawatan dari web (cukup PIN admin) ---------- */
function cadangWeb(pin) { checkPin_(pin); return cadangkan_(); }
function jadwalWeb(pin) { checkPin_(pin); pasangTrigger_(); catat_('PASANG JADWAL (web)', '', '', ''); return true; }

/* ---------- Keamanan PIN: simpan hash bersalt, bukan teks biasa ---------- */
function hashPin_(p) {
  const salt = Utilities.getUuid().replace(/-/g, '');
  return 'h1$' + salt + '$' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + p));
}
function cocokPin_(pin, tersimpan) {
  if (tersimpan.indexOf('h1$') !== 0) return s_(pin) === tersimpan; // PIN lama (teks biasa): dimigrasikan saat masuk berikutnya
  const x = tersimpan.split('$');
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, x[1] + ':' + s_(pin))) === x[2];
}

/* ---------- Kesiapan operasional dan riwayat aktivitas ---------- */
function kesiapan(pin) {
  checkPin_(pin);
  const c = [], add = function (nama, ok, saran, bobot) { c.push({ nama: nama, ok: !!ok, saran: saran, bobot: bobot }); };
  const sp = PropertiesService.getScriptProperties();
  add('PIN admin kuat dan tersimpan terenkripsi', s_(sp.getProperty('PIN')).indexOf('h1$') === 0, 'Ganti PIN (min. 6 karakter) di Admin → Ganti PIN admin.', 3);
  add('Identitas koperasi terisi', !!cfg_().nama, 'Admin → Identitas koperasi.', 1);
  const pet = rows_('PETUGAS').filter(function (x) { return s_(x.AKTIF).toUpperCase() !== 'TIDAK' && s_(x.NAMA); });
  add('Ada petugas penghitung', pet.some(function (x) { return s_(x.PERAN).toUpperCase() !== 'APPROVER'; }), 'Admin → Petugas.', 3);
  add('Ada approver', pet.some(function (x) { return s_(x.PERAN).toUpperCase() === 'APPROVER'; }), 'Admin → Petugas.', 3);
  add('Produk aktif sudah terisi', master_().some(function (x) { return x.aktif; }), 'Admin → Produk → Impor dari Excel atau CSV.', 3);
  add('Tidak ada SKU ganda', !duplikatSku_().length, 'Admin → Kesehatan sistem → Periksa data master.', 3);
  add('Stok sistem pernah diisi lewat aplikasi', !!sp.getProperty('OH_TS'), 'Admin → Stok sistem.', 2);
  add('Kode tim aktif', !!sp.getProperty('KODE'), 'Spreadsheet: menu SIMOP → Atur kode tim.', 3);
  add('Semua penghitung punya PIN', pet.every(function (x) { return s_(x.PERAN).toUpperCase() === 'APPROVER' || !!akunPet_()[s_(x.NAMA)]; }), 'Admin → PIN petugas.', 3);
  const trg = ScriptApp.getProjectTriggers().map(function (t) { return t.getHandlerFunction(); });
  add('Jadwal cadangan dan pembersihan terpasang', trg.indexOf('cadanganMingguan') >= 0 && trg.indexOf('pembersihanOtomatis') >= 0, 'Admin → Kesehatan sistem → Pasang jadwal otomatis.', 2);
  const lg = sh_('LOG_SISTEM'), last = lg.getLastRow();
  let bak = null, uji = null;
  if (last >= 2) lg.getRange(Math.max(2, last - 299), 1, Math.min(300, last - 1), 5).getValues().forEach(function (r) {
    if (!(r[0] instanceof Date)) return;
    if (s_(r[1]) === 'CADANGAN') bak = r[0];
    if (s_(r[1]) === 'UJI CADANGAN' && s_(r[4]).indexOf('LULUS') === 0) uji = r[0];
  });
  add('Cadangan dibuat dalam 8 hari terakhir', bak && Date.now() - bak.getTime() < 8 * 86400000, 'Admin → Kesehatan sistem → Cadangkan sekarang.', 3);
  add('Uji pemulihan cadangan lulus dalam 35 hari', uji && Date.now() - uji.getTime() < 35 * 86400000, 'Admin → Kesehatan sistem → Uji pemulihan cadangan.', 3);
  add('Setiap admin punya akun PIN sendiri', Object.keys(akunAdmin_()).length > 0, 'Admin → Akun admin.', 2);
  const uat = uatSimpan_();
  add('UAT lulus semua butir', UAT_ITEM.every(function (x) { return !!uat[x[0]]; }), 'Admin → Uji penerimaan (UAT).', 3);
  let tot = 0;
  SpreadsheetApp.getActive().getSheets().forEach(function (s) { tot += s.getMaxRows() * s.getMaxColumns(); });
  add('Kapasitas spreadsheet di bawah 70%', tot < 7000000, 'Admin → Kesehatan sistem → Bersihkan data lama.', 2);
  const maks = c.reduce(function (a, x) { return a + x.bobot; }, 0), dapat = c.reduce(function (a, x) { return a + (x.ok ? x.bobot : 0); }, 0);
  return { skor: Math.round(dapat * 100 / maks), item: c };
}

function getLog(pin) {
  checkPin_(pin);
  const sh = sh_('LOG_SISTEM'), last = sh.getLastRow();
  if (last < 2) return [];
  const n = Math.min(300, last - 1);
  return sh.getRange(last - n + 1, 1, n, 5).getValues().map(function (r) {
    return { waktu: r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd HH:mm') : s_(r[0]), aksi: s_(r[1]), sesi: s_(r[2]), oleh: s_(r[3]), detail: s_(r[4]) };
  }).reverse();
}

/* ===== v1.3: akun admin per orang, kunci per perangkat, uji cadangan, UAT ===== */
var ADMIN_AKTIF_ = '';

function akunAdmin_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('ADM') || '{}'); } catch (e) { return {}; } }
function simpanAkun_(a) { PropertiesService.getScriptProperties().setProperty('ADM', JSON.stringify(a)); }

function getAdminAkun(pin) {
  checkPin_(pin);
  const l = Object.keys(akunAdmin_());
  if (s_(PropertiesService.getScriptProperties().getProperty('PIN'))) l.unshift('Admin utama');
  return l.map(function (n) { return { nama: n, saya: n === ADMIN_AKTIF_ }; });
}
function tambahAdmin(pin, nama, pinBaru) {
  checkPin_(pin);
  const n = bersih_(nama, 40);
  if (!n || n === 'Admin utama') throw new Error('Nama admin tidak valid.');
  const hash = hashPin_(pinKuat_(pinBaru));
  return withLock_(function () {
    const a = akunAdmin_();
    if (a[n]) throw new Error('Nama admin sudah ada.');
    a[n] = hash; simpanAkun_(a);
    catat_('TAMBAH AKUN ADMIN', '', '', n);
    return true;
  });
}
function hapusAdmin(pin, nama) {
  checkPin_(pin);
  if (nama === ADMIN_AKTIF_) throw new Error('Tidak bisa menghapus akun yang sedang dipakai.');
  return withLock_(function () {
    const a = akunAdmin_();
    if (!a[nama]) throw new Error('Akun tidak ditemukan.');
    delete a[nama]; simpanAkun_(a);
    catat_('HAPUS AKUN ADMIN', '', '', nama);
    return true;
  });
}

// Uji pemulihan: buka cadangan terbaru di Drive dan periksa sheet serta kepala kolomnya
function ujiCadangan(pin) {
  checkPin_(pin);
  const it = DriveApp.getFoldersByName('SIMOP Cadangan');
  if (!it.hasNext()) throw new Error('Folder cadangan belum ada. Tekan Cadangkan sekarang dulu.');
  const awalan = 'Cadangan ' + cfg_().judul + ' ', fi = it.next().getFiles();
  let f = null;
  while (fi.hasNext()) { const x = fi.next(); if (x.getName().indexOf(awalan) === 0 && (!f || x.getDateCreated() > f.getDateCreated())) f = x; }
  if (!f) throw new Error('Belum ada berkas cadangan. Tekan Cadangkan sekarang dulu.');
  const b = SpreadsheetApp.openById(f.getId()), now = SpreadsheetApp.getActive(), hasil = [];
  let ok = true;
  Object.keys(HEAD).forEach(function (n) {
    const sb = b.getSheetByName(n);
    if (!sb) { ok = false; hasil.push({ ok: false, t: 'Sheet ' + n + ' tidak ada di cadangan' }); return; }
    const kepala = sb.getRange(1, 1, 1, HEAD[n].length).getValues()[0].join('|') === HEAD[n].join('|');
    if (!kepala) ok = false;
    const sn = now.getSheetByName(n);
    hasil.push({ ok: kepala, t: n + ': ' + (kepala ? 'kolom sesuai' : 'kolom TIDAK sesuai') + ', ' + Math.max(sb.getLastRow() - 1, 0) + ' baris data (saat ini ' + (sn ? Math.max(sn.getLastRow() - 1, 0) : 0) + ')' });
  });
  catat_('UJI CADANGAN', '', '', (ok ? 'LULUS ' : 'GAGAL ') + f.getName());
  return { nama: f.getName(), dibuat: Utilities.formatDate(f.getDateCreated(), TZ, 'yyyy-MM-dd HH:mm'), ok: ok, hasil: hasil };
}

// Uji penerimaan (UAT): daftar butir dan status lulusnya disimpan di server
const UAT_ITEM = [
  ['m1', 'Periksa data master: tidak ada status Perbaiki'],
  ['h1', 'Hitung 10 SKU dari HP dan 10 SKU dari PC oleh 2 petugas bersamaan; semua tersimpan'],
  ['o1', 'Putus Wi-Fi saat menyimpan: pesan muncul, setelah tersambung terkirim otomatis'],
  ['s1', 'Selisih laporan cocok dengan hitungan manual untuk 5 SKU (termasuk SKU berkarton)'],
  ['t1', 'Tolak sesi lalu hitung ulang berjalan; batalkan sesi berjalan normal'],
  ['a1', 'Setujui sesi: data muncul di tab Arsip untuk tanggal itu'],
  ['g1', 'Catat laporan Agrinas, bandingkan CSV dengan format asli Agrinas'],
  ['w1', 'Kirim ringkasan WhatsApp dari HP dan dari PC'],
  ['d1', 'Mode gelap dan terang terbaca; cetak laporan menampilkan kop identitas'],
  ['b1', 'Cadangan dibuat dan lulus Uji pemulihan cadangan'],
  ['p1', 'Tiap admin memakai akun PIN sendiri; PIN bersama lama diganti'],
  ['k1', 'Keypad diuji di Android dan iPhone yang dipakai petugas'],
  ['k2', 'Mode pesawat: 3 SKU dihitung offline, semua terkirim setelah online']
];
function uatSimpan_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('UAT') || '{}'); } catch (e) { return {}; } }
function getUat(pin) {
  checkPin_(pin);
  const s = uatSimpan_();
  return UAT_ITEM.map(function (x) { const v = s[x[0]]; return { id: x[0], t: x[1], ok: !!v, oleh: v ? v.oleh : '', waktu: v ? v.waktu : '' }; });
}
function setUat(pin, id, ok) {
  checkPin_(pin);
  if (!UAT_ITEM.some(function (x) { return x[0] === id; })) throw new Error('Butir uji tidak dikenal.');
  return withLock_(function () {
    const s = uatSimpan_();
    if (ok) s[id] = { oleh: ADMIN_AKTIF_, waktu: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm') }; else delete s[id];
    PropertiesService.getScriptProperties().setProperty('UAT', JSON.stringify(s));
    catat_(ok ? 'UAT LULUS' : 'UAT BATAL', '', '', id);
    return true;
  });
}

/* ---------- PIN per petugas (disimpan sebagai hash) ---------- */
function akunPet_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('PP') || '{}'); } catch (e) { return {}; } }

function cekPinPetugas_(nama, p) {
  const n = s_(nama), h = akunPet_()[n], c = CacheService.getScriptCache(), k = 'pp_' + n, gagal = Number(c.get(k)) || 0;
  if (!h) throw new Error('PINP: PIN ' + n + ' belum dibuat. Minta admin.');
  if (gagal >= 5) throw new Error('PINP: terlalu banyak PIN salah. Tunggu 10 menit.');
  if (!p || !cocokPin_(p, h)) {
    if (p) c.put(k, String(gagal + 1), 600);
    throw new Error('PINP: PIN petugas salah.');
  }
}

function masukPetugas(nama, pinP, kode) { cekKode_(kode); cekPinPetugas_(nama, pinP); return true; }

function aturPinPetugas(pin, nama, pinBaru) {
  checkPin_(pin);
  const n = s_(nama);
  if (!rows_('PETUGAS').some(function (x) { return s_(x.NAMA) === n; })) throw new Error('Petugas tidak ditemukan.');
  const hash = hashPin_(pinKuat_(pinBaru));
  return withLock_(function () {
    const a = akunPet_();
    a[n] = hash;
    PropertiesService.getScriptProperties().setProperty('PP', JSON.stringify(a));
    CacheService.getScriptCache().remove('pp_' + n);
    catat_('ATUR PIN PETUGAS', '', '', n);
    return true;
  });
}
