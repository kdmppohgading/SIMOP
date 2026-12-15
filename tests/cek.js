// Jalankan: node tests/cek.js
const fs = require('fs'), vm = require('vm'), assert = require('assert');
const gs = ['Code', 'Ops', 'Web'].map(n => fs.readFileSync('src/' + n + '.gs', 'utf8')).join('\n');
new vm.Script(gs);
new vm.Script(fs.readFileSync('src/App.html', 'utf8').replace(/<\/?script>/g, ''));
// Setiap fungsi publik harus punya pagar akses
const bebas = ['doGet', 'onEdit', 'onOpen', 'pasangTriggerBulanan'];
for (const b of gs.split(/^(?=function )/m)) {
  const m = b.match(/^function (\w+)/);
  if (m && !m[1].endsWith('_') && !bebas.includes(m[1])) assert(/checkPin_|hanyaPemilik_|cekKode_|dariTrigger_/.test(b), 'Tanpa pagar: ' + m[1]);
}
const ctx = vm.createContext({ Session: { getScriptTimeZone: () => 'Asia/Jakarta' } });
vm.runInContext(gs, ctx);
assert.strictEqual(ctx.aman_('=1+1'), "'=1+1");
const c = ctx.calc_(2, 3, 4, 0, 10, 30);
assert.strictEqual(c.gudang, 23); assert.strictEqual(c.selisih, -3); assert.strictEqual(c.hilang, 3);
console.log('Semua cek lulus');
