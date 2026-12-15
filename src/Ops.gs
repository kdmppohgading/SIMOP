/**
 * OPERASIONAL: log audit, pemeriksaan data, kapasitas, pembatalan sesi, pembersihan data lama.
 * File ini hanya berisi fungsi (tanpa kode top-level) agar aman dimuat dalam urutan file apa pun.
 */

// Jejak audit: siapa melakukan apa dan kapan (sheet LOG_SISTEM)
function catat_(aksi, sesi, oleh, detail) {
  try {
    const sh = sh_('LOG_SISTEM');
    const r = sh.getLastRow() + 1;
    ensureRows_(sh, r);
    sh.getRange(r, 1, 1, 5).setValues([[new Date(), aman_(aksi, 60), aman_(sesi, 60), aman_(ADMIN_AKTIF_ ? ADMIN_AKTIF_ + (oleh ? ' / ' + oleh : '') : oleh, 60), aman_(detail, 300)]]);
  } catch (e) { console.error('Log gagal: ' + e.message); }
}

function duplikatSku_() {
  const seen = {}, dup = [];
  master_().forEach(function (p) { if (seen[p.sku]) dup.push(p.sku); seen[p.sku] = true; });
  return dup;
}

function cancelSession(id, pin, alasan, oleh) {
  checkPin_(pin);
  return withLock_(function () {
    const sesi = findSesi_(id);
    if (['BERJALAN', 'MENUNGGU APPROVAL'].indexOf(s_(sesi.STATUS)) < 0) throw new Error('Sesi ini tidak bisa dibatalkan.');
    setSesi_(sesi, { status: 'DIBATALKAN', catatan: 'DIBATALKAN: ' + (alasan || '') });
    catat_('BATAL SESI', id, oleh, alasan);
    return true;
  });
}

// Pemeriksaan sebelum go-live dan berkala
function cekMaster(pin) {
  checkPin_(pin);
  const m = [];
  const add = function (t, p) { m.push({ tingkat: t, pesan: p }); };
  const sh = sh_('MASTER_PRODUK');
  const last = sh.getLastRow();
  const data = last >= 2 ? sh.getRange(2, 1, last - 1, 7).getValues().filter(function (r) { return s_(r[0]) || s_(r[1]); }) : [];
  if (!data.length) add('galat', 'Master produk masih kosong.');
  const seen = {}, dup = [], tanpaSku = [], tanpaNama = [], isiKosong = [];
  let aktif = 0;
  data.forEach(function (r, i) {
    const sku = s_(r[0]), baris = i + 2;
    if (!sku) tanpaSku.push(baris); else { if (seen[sku]) dup.push(sku); seen[sku] = true; }
    if (!s_(r[1])) tanpaNama.push(baris);
    if (!(Number(r[4]) >= 1)) isiKosong.push(baris);
    if (s_(r[6]).toUpperCase() !== 'TIDAK') aktif++;
  });
  const cuplik = function (a) { return a.slice(0, 5).join(', ') + (a.length > 5 ? ', …' : ''); };
  if (dup.length) add('galat', 'SKU ganda: ' + cuplik(dup));
  if (tanpaSku.length) add('galat', 'Baris tanpa SKU: ' + cuplik(tanpaSku));
  if (tanpaNama.length) add('peringatan', 'Baris tanpa nama produk: ' + cuplik(tanpaNama));
  if (isiKosong.length) add('peringatan', '"PCS IN CTN" kosong atau kurang dari 1 (dianggap 1): baris ' + cuplik(isiKosong));
  const pet = rows_('PETUGAS').filter(function (p) { return s_(p.AKTIF).toUpperCase() !== 'TIDAK' && s_(p.NAMA); });
  if (!pet.some(function (p) { return s_(p.PERAN).toUpperCase() !== 'APPROVER'; })) add('galat', 'Belum ada petugas penghitung di sheet PETUGAS.');
  if (!pet.some(function (p) { return s_(p.PERAN).toUpperCase() === 'APPROVER'; })) add('galat', 'Belum ada approver di sheet PETUGAS (PERAN = APPROVER).');
  const sp = s_(PropertiesService.getScriptProperties().getProperty('PIN'));
  if (sp.length < 6 || sp === 'undefined') add('galat', 'PIN admin lemah atau tidak valid. Ganti lewat Admin > Ganti PIN admin atau menu SIMOP > Atur PIN admin.');
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  if (tz !== TZ) add('peringatan', 'Zona waktu spreadsheet (' + tz + ') berbeda dengan skrip (' + TZ + '). Samakan agar tanggal tidak bergeser.');
  const trg = ScriptApp.getProjectTriggers().map(function (t) { return t.getHandlerFunction(); });
  if (trg.indexOf('cadanganMingguan') < 0 || trg.indexOf('pembersihanOtomatis') < 0) add('peringatan', 'Cadangan otomatis / pembersihan bulanan belum dipasang. Jalankan pasangTrigger() di editor Apps Script.');
  if (!cfg_().nama) add('peringatan', 'Nama desa/kelurahan belum diatur (Admin → Identitas koperasi).');
  return { masalah: m, ringkas: data.length + ' produk, ' + aktif + ' aktif.' };
}

// Google membatasi 10 juta sel per spreadsheet (termasuk sel kosong pada grid)
function kapasitas(pin) {
  checkPin_(pin);
  let total = 0;
  const per = SpreadsheetApp.getActive().getSheets().map(function (s) {
    const c = s.getMaxRows() * s.getMaxColumns();
    total += c;
    return { nama: s.getName(), sel: c };
  });
  per.sort(function (a, b) { return b.sel - a.sel; });
  return { total: total, batas: 10000000, persen: Math.round(total / 100000) / 10, teratas: per.slice(0, 4) };
}

// Hapus data mentah sesi lama (SELESAI/DIBATALKAN). ARSIP_SO tidak disentuh.
function rapikanData_(hari) {
  const sesi = rows_('SESI_SO');
  if (sesi.some(function (r) { return ['BERJALAN', 'MENUNGGU APPROVAL'].indexOf(s_(r.STATUS)) >= 0; })) {
    throw new Error('Masih ada sesi aktif. Pembersihan hanya bisa saat tidak ada sesi berjalan.');
  }
  const batas = addDay_(Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), -hari);
  const lama = {};
  sesi.forEach(function (r) {
    if (['SELESAI', 'DIBATALKAN'].indexOf(s_(r.STATUS)) >= 0 && d_(r.TANGGAL) < batas) lama[s_(r.ID)] = true;
  });
  let hapus = 0;
  ['HASIL_SO', 'TARGET_SO'].forEach(function (n) {
    const sh = sh_(n);
    const last = sh.getLastRow();
    if (last < 2) return;
    const ids = sh.getRange(2, 1, last - 1, 1).getValues();
    const runs = [];
    let cur = null;
    ids.forEach(function (r, i) {
      if (!lama[s_(r[0])]) return;
      if (cur && cur.end === i - 1) cur.end = i; else { cur = { start: i, end: i }; runs.push(cur); }
    });
    const tot = runs.reduce(function (a, x) { return a + x.end - x.start + 1; }, 0);
    if (sh.getMaxRows() - tot < 2) sh.insertRowsAfter(sh.getMaxRows(), 10); // sheet tidak boleh kehilangan semua baris non-beku
    for (let k = runs.length - 1; k >= 0; k--) sh.deleteRows(runs[k].start + 2, runs[k].end - runs[k].start + 1);
    hapus += tot;
  });
  const ids = Object.keys(lama);
  ids.forEach(function (id) { cdel_('row_' + id); cdel_('tgt_' + id); });
  catat_('RAPIKAN DATA', '', '', 'lebih lama dari ' + batas + ': ' + ids.length + ' sesi, ' + hapus + ' baris');
  return { sesi: ids.length, baris: hapus, batas: batas };
}

function rapikanData(pin, hari) {
  checkPin_(pin);
  const h = Math.max(30, Number(hari) || 60);
  return withLock_(function () { return rapikanData_(h); });
}

// Dijalankan trigger bulanan (pasang sekali dengan pasangTriggerBulanan)
function pembersihanOtomatis(e) {
  dariTrigger_(e);
  if (!sekaliPer_('rpk', 21600)) return; // pagar: fungsi publik, jangan bisa dipicu berulang dari luar
  try { withLock_(function () { rapikanData_(60); }); }
  catch (e) { catat_('RAPIKAN GAGAL', '', '', e.message); }
}

// Cadangan salinan spreadsheet ke Drive (folder "SIMOP Cadangan"), simpan 8 terbaru per koperasi
function cadangkan_() {
  const file = DriveApp.getFileById(SpreadsheetApp.getActive().getId());
  const it = DriveApp.getFoldersByName('SIMOP Cadangan');
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder('SIMOP Cadangan');
  const awalan = 'Cadangan ' + cfg_().judul + ' ';
  const nama = awalan + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HHmm');
  file.makeCopy(nama, folder);
  const files = [], fi = folder.getFiles();
  while (fi.hasNext()) { const f = fi.next(); if (f.getName().indexOf(awalan) === 0) files.push(f); }
  files.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  files.slice(8).forEach(function (f) { f.setTrashed(true); });
  catat_('CADANGAN', '', '', nama);
  return nama;
}

function cadanganMingguan(e) {
  dariTrigger_(e);
  if (!sekaliPer_('bak', 21600)) return;
  try { cadangkan_(); } catch (e) { catat_('CADANGAN GAGAL', '', '', e.message); }
}

// Pasang sekali: cadangan tiap Minggu 03:00, pembersihan data lama tiap tanggal 1 pukul 02:00
function pasangTrigger() { hanyaPemilik_(); pasangTrigger_(); }
function pasangTrigger_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    const f = t.getHandlerFunction();
    if (f === 'pembersihanOtomatis' || f === 'cadanganMingguan') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('pembersihanOtomatis').timeBased().onMonthDay(1).atHour(2).create();
  ScriptApp.newTrigger('cadanganMingguan').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(3).create();
}
function pasangTriggerBulanan() { pasangTrigger(); }

/* ---------- Identitas koperasi (satu spreadsheet = satu KDKMP) ---------- */

function bersih_(v, max) {
  return s_(v).replace(/[\u0000-\u001f<>]/g, '').replace(/\s+/g, ' ').slice(0, max);
}

function judul_(c) {
  return 'SIMOP KDKMP' + (c.nama ? ' – ' + c.jenis + ' ' + c.nama : '');
}

// Dibaca dari sheet PENGATURAN dan di-cache; aman dipanggil dari doGet meskipun setup belum dijalankan
function cfg_() {
  let c = cget_('cfg');
  if (c) return c;
  c = { jenis: 'Desa', nama: '', kecamatan: '', kabupaten: '', wa: '' };
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName('PENGATURAN');
    if (sh && sh.getLastRow() >= 2) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
        const k = s_(r[0]).toUpperCase(), v = bersih_(r[1], 60);
        if (k === 'JENIS') c.jenis = v === 'Kelurahan' ? 'Kelurahan' : 'Desa';
        else if (k === 'NAMA') c.nama = v;
        else if (k === 'KECAMATAN') c.kecamatan = v;
        else if (k === 'KABUPATEN') c.kabupaten = v;
        else if (k === 'WA') c.wa = waNomor_(v, true);
      });
    }
  } catch (e) { console.error('Baca pengaturan gagal: ' + e.message); }
  c.judul = judul_(c);
  cput_('cfg', c, SESI_TTL);
  return c;
}

function simpanIdentitas(pin, jenis, nama, kecamatan, kabupaten, wa) {
  checkPin_(pin);
  const n = bersih_(nama, 60);
  if (!n) throw new Error('Nama desa/kelurahan wajib diisi.');
  const nomor = waNomor_(wa, false);
  return withLock_(function () {
    const sh = sh_('PENGATURAN');
    ensureRows_(sh, 6);
    sh.getRange(2, 1, 5, 2).setValues([['JENIS', jenis === 'Kelurahan' ? 'Kelurahan' : 'Desa'], ['NAMA', aman_(n, 60)],
      ['KECAMATAN', aman_(bersih_(kecamatan, 60), 60)], ['KABUPATEN', aman_(bersih_(kabupaten, 60), 60)], ['WA', nomor]]);
    cdel_('cfg');
    const c = cfg_();
    catat_('UBAH IDENTITAS', '', '', c.judul);
    return c;
  });
}

/* ---------- Keamanan input ---------- */

// Mencegah "formula injection": teks berawalan = + - @ dipaksa menjadi teks biasa di Sheets
function aman_(v, max) {
  const t = s_(v).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').slice(0, max || 200);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

function tglOk_(v) {
  const t = s_(v);
  return /^\d{4}-\d{2}-\d{2}$/.test(t) ? t : '';
}

/* ---------- Ringkasan WhatsApp ---------- */

// 0812... / 812... / +62812... -> 62812...
function waNomor_(v, longgar) {
  let d = String(v == null ? '' : v).replace(/\D/g, '');
  if (!d) return '';
  if (d.charAt(0) === '0') d = '62' + d.slice(1);
  else if (d.charAt(0) === '8') d = '62' + d;
  if (!/^62\d{8,13}$/.test(d)) {
    if (longgar) return '';
    throw new Error('Nomor WhatsApp tidak valid. Contoh: 081234567890');
  }
  return d;
}

function tglID_(s) {
  const bln = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
  const hr = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
  const d = Utilities.parseDate(s, TZ, 'yyyy-MM-dd');
  return hr[d.getDay()] + ', ' + d.getDate() + ' ' + bln[d.getMonth()] + ' ' + d.getFullYear();
}

// Format singkat untuk dibaca cepat di WhatsApp (rep = hasil buildReport_ + sesi)
function teksWA_(rep) {
  const c = cfg_(), s = rep.summary, ses = rep.sesi;
  const kurang = rep.rows.filter(function (r) { return n_(r[16]) > 0; })
    .sort(function (a, b) { return n_(b[16]) - n_(a[16]); }).slice(0, 3);
  const rusak = rep.rows.reduce(function (a, r) { return a + n_(r[11]); }, 0);
  const L = ['*SO ' + tglID_(ses.tanggal) + '*', 'KDKMP ' + (c.nama ? c.jenis + ' ' + c.nama : '-')];
  L.push('SKU dihitung: ' + s.totalSku);
  L.push('Sesuai ' + s.sesuai + ' | Kurang ' + s.kurang + ' | Lebih ' + s.lebih);
  L.push('Hilang: ' + s.totalHilang + ' pcs' + (rusak ? ' | Rusak: ' + rusak + ' pcs' : ''));
  if (kurang.length) {
    L.push('Kurang terbanyak:');
    kurang.forEach(function (r) { L.push('- ' + String(r[2]).slice(0, 30) + ': -' + r[16]); });
  }
  L.push(ses.status === 'SELESAI' ? 'Status: Disetujui' + (ses.disetujui ? ' (' + ses.disetujui + ')' : '') : 'Status: BELUM FINAL');
  return L.join('\n');
}

/* ---------- PIN, hak pemilik, dan menu spreadsheet ---------- */

// Semua fungsi publik (tanpa akhiran _) bisa dipanggil dari browser oleh siapa pun yang punya URL web app.
// Fungsi perawatan harus memastikan pemanggilnya adalah pemilik skrip (editor atau menu), bukan pengunjung.
function hanyaPemilik_() {
  const aktif = Session.getActiveUser().getEmail();
  if (!aktif || aktif !== Session.getEffectiveUser().getEmail()) {
    throw new Error('Hanya pemilik skrip yang boleh menjalankan fungsi ini.');
  }
}

// Mengembalikan true bila belum ada panggilan dalam detik terakhir (pembatas frekuensi sederhana)
function sekaliPer_(kunci, detik) {
  const c = CacheService.getScriptCache();
  if (c.get(kunci)) return false;
  c.put(kunci, '1', detik);
  return true;
}

function pinKuat_(p) {
  const t = String(p == null ? '' : p).trim();
  if (t.length < 6) throw new Error('PIN minimal 6 karakter.');
  const lemah = ['123456', '1234567', '12345678', '654321', '000000', '111111', 'undefined', 'password', 'admin123', 'null'];
  if (lemah.indexOf(t.toLowerCase()) >= 0 || /^(.)\1+$/.test(t)) throw new Error('PIN terlalu mudah ditebak.');
  return t;
}

function simpanPin_(p) {
  PropertiesService.getScriptProperties().setProperty('PIN', hashPin_(pinKuat_(p)));
  CacheService.getScriptCache().remove('pinfail');
}

// Langkah "Masuk" di halaman Admin: memastikan PIN benar sebelum panel admin dibuka
function masukAdmin(pin) {
  checkPin_(pin);
  return true;
}

// Dipanggil dari halaman Admin (butuh PIN lama)
function gantiPin(pinLama, pinBaru) {
  checkPin_(pinLama);
  if (ADMIN_AKTIF_ && ADMIN_AKTIF_ !== 'Admin utama') { const a = akunAdmin_(); a[ADMIN_AKTIF_] = hashPin_(pinKuat_(pinBaru)); simpanAkun_(a); }
  else simpanPin_(pinBaru);
  catat_('GANTI PIN', '', '', '');
  return true;
}

function statusPin_() {
  const p = s_(PropertiesService.getScriptProperties().getProperty('PIN'));
  const gagal = Number(CacheService.getScriptCache().get('pinfail')) || 0;
  let st;
  if (!p) st = 'PIN BELUM DIATUR. Pilih menu SIMOP > Atur PIN admin.';
  else if (p === 'undefined') st = 'PIN saat ini berupa KATA "undefined" (setPin pernah dijalankan tanpa argumen). Segera ganti lewat menu SIMOP > Atur PIN admin.';
  else if (p.length < 6) st = 'PIN terpasang tetapi lemah (' + p.length + ' karakter). Disarankan diganti.';
  else st = p.indexOf('h1$') === 0 ? 'PIN terpasang (tersimpan terenkripsi).' : 'PIN terpasang (' + p.length + ' karakter, belum terenkripsi; dienkripsi saat masuk admin berikutnya).';
  return st + '\nPercobaan salah saat ini: ' + gagal + ' dari 30 (kunci global)' + (gagal >= 30 ? ' (TERKUNCI, tunggu 10 menit atau pilih Buka kunci PIN)' : '') + '.';
}

function info_(teks) {
  try { SpreadsheetApp.getUi().alert(teks); } catch (e) { console.log(teks); }
}

function menuAturPin() {
  hanyaPemilik_();
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Atur PIN admin', 'PIN baru (minimal 6 karakter). PIN terlihat saat diketik, pastikan tidak ada yang melihat layar.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  try { simpanPin_(r.getResponseText()); ui.alert('PIN admin berhasil diatur. Catat dan simpan di tempat aman.'); }
  catch (e) { ui.alert(e.message); }
}

function menuDiagnosaPin() { hanyaPemilik_(); info_(statusPin_()); }

function bukaKunciPin() {
  hanyaPemilik_();
  CacheService.getScriptCache().remove('pinfail');
  info_('Kunci PIN dibuka. Percobaan salah diulang dari 0.');
}

function cadanganSekarang() {
  hanyaPemilik_();
  info_('Cadangan dibuat: ' + cadangkan_());
}

function menuSetup() { hanyaPemilik_(); setup(); info_('Sheet siap. Berikutnya pilih Atur PIN admin lalu Pasang jadwal otomatis.'); }

function onOpen() {
  SpreadsheetApp.getUi().createMenu('SIMOP')
    .addItem('1. Siapkan sheet', 'menuSetup')
    .addItem('2. Atur PIN admin…', 'menuAturPin')
    .addItem('3. Pasang jadwal otomatis', 'pasangTrigger')
    .addSeparator()
    .addItem('Atur kode tim…', 'menuAturKode')
    .addItem('Diagnosa PIN', 'menuDiagnosaPin')
    .addItem('Buka kunci PIN', 'bukaKunciPin')
    .addItem('Cadangkan sekarang', 'cadanganSekarang')
    .addToUi();
}

// Fungsi jadwal bersifat publik: hanya terima pemicu asli, selain itu wajib pemilik.
function dariTrigger_(e) {
  const uid = e && String(e.triggerUid || '');
  if (uid && ScriptApp.getProjectTriggers().some(function (t) { return t.getUniqueId() === uid; })) return;
  hanyaPemilik_();
}

/* ---------- Kode tim: pagar untuk halaman hitung (opsional, sangat disarankan) ---------- */
function cekKode_(kode) {
  const h = PropertiesService.getScriptProperties().getProperty('KODE');
  if (!h) return;
  const c = CacheService.getScriptCache(), gagal = Number(c.get('kodefail')) || 0;
  if (gagal >= 50) throw new Error('KODE: terlalu banyak percobaan salah. Coba lagi 10 menit.');
  if (kode && cocokPin_(kode, h)) return;
  if (kode) c.put('kodefail', String(gagal + 1), 600);
  throw new Error('KODE: masukkan kode tim yang benar.');
}

function menuAturKode() {
  hanyaPemilik_();
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Kode tim', 'Minimal 6 karakter. Kosongkan untuk mematikan.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const k = r.getResponseText().trim(), sp = PropertiesService.getScriptProperties();
  if (k && k.length < 6) return info_('Kode minimal 6 karakter.');
  if (k) sp.setProperty('KODE', hashPin_(k)); else sp.deleteProperty('KODE');
  CacheService.getScriptCache().remove('kodefail');
  info_(k ? 'Kode tim aktif. Bagikan hanya ke petugas.' : 'Kode tim dimatikan.');
}
