// Uji alur server dengan Sheets tiruan, 2.000 SKU. Jalankan: node tests/alur.js
const fs = require('fs'), vm = require('vm'), assert = require('assert'), crypto = require('crypto');
let baca = 0;
function sheet(rows) {
  const range = (r, c, nr = 1, nc = 1) => ({
    getValues: () => { baca++; return Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => (rows[r - 1 + i] || [])[c - 1 + j] ?? '')); },
    setValues: v => v.forEach((x, i) => { const t = rows[r - 1 + i] || (rows[r - 1 + i] = []); x.forEach((y, j) => { t[c - 1 + j] = y; }); }),
    setNumberFormat() {}
  });
  return { getRange: range, getLastRow: () => rows.length, getMaxRows: () => 100000, insertRowsAfter() {},
    getDataRange: () => range(1, 1, rows.length, rows[0].length) };
}
const toko = m => ({ get: k => m[k] ?? null, put: (k, v) => { m[k] = v; }, remove: k => { delete m[k]; },
  getAll: ks => Object.fromEntries(ks.filter(k => k in m).map(k => [k, m[k]])), putAll: o => Object.assign(m, o), removeAll: ks => ks.forEach(k => delete m[k]) });
const cache = toko({}), props = {};
const N = 2000, skus = Array.from({ length: N }, (_, i) => 'SKU' + i);
const sheets = {
  PETUGAS: sheet([['NAMA', 'PERAN', 'AKTIF'], ['Ani', 'PENGHITUNG', 'YA']]),
  SESI_SO: sheet([['ID', 'TANGGAL', 'MODE', 'JUMLAH', 'STATUS'], ['S1', '2026-12-15', 'FULL', N, 'BERJALAN']]),
  TARGET_SO: sheet([['ID', 'SKU'], ...skus.map(s => ['S1', s])]),
  HASIL_SO: sheet([Array(13).fill('h')])
};
const ctx = vm.createContext({
  console,
  Session: { getScriptTimeZone: () => 'Asia/Jakarta' },
  CacheService: { getScriptCache: () => cache },
  PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] ?? null, setProperty: (k, v) => { props[k] = v; } }) },
  LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
  SpreadsheetApp: { getActive: () => ({ getSheetByName: n => sheets[n] }), flush() {} },
  Utilities: { getUuid: () => crypto.randomUUID(), DigestAlgorithm: {}, computeDigest: (_, s) => crypto.createHash('sha256').update(s).digest(),
    base64Encode: b => b.toString('base64'), formatDate: d => d.toISOString().slice(0, 10) }
});
vm.runInContext(['Code', 'Ops', 'Web'].map(n => fs.readFileSync('src/' + n + '.gs', 'utf8')).join('\n'), ctx);
props.PP = JSON.stringify({ Ani: ctx.hashPin_('246810') });
const isi = { sku: 'SKU5', ctn: 1, pcs: 2, grocery: 3, rusak: 0 };
assert.throws(() => ctx.saveCount('S1', 'Ani', isi, '', '000000'), /PINP/);
assert.throws(() => ctx.saveCount('S1', 'Budi', isi, '', '246810'), /tidak terdaftar/);
assert.strictEqual(ctx.saveCount('S1', 'Ani', isi, '', '246810').rec.ctn, 1);
assert(ctx.saveCount('S1', 'Ani', { ...isi, ctn: 9 }, '', '246810').konflik, 'konflik harus terdeteksi');
const a = ctx.getProgress('S1', '', '');
assert.strictEqual(Object.keys(a.hasil).length, 1);
baca = 0;
assert.strictEqual(ctx.getProgress('S1', a.rev, '').hasil, null);
assert.strictEqual(baca, 0, 'sinkron tanpa perubahan tidak boleh membaca sheet');
ctx.saveCount('S1', 'Ani', { ...isi, sku: 'SKU1999' }, '', '246810');
assert.strictEqual(Object.keys(ctx.getProgress('S1', a.rev, '').hasil).length, 2);
console.log('Alur server lulus (' + N + ' SKU)');
