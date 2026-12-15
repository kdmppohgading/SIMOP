# SIMOP KDKMP

Aplikasi web stok opname (Google Apps Script + Google Sheets). SOP: [docs/PANDUAN.md](docs/PANDUAN.md).

## Struktur
- `src/Code.gs`, `Ops.gs`, `Web.gs`: server
- `src/Index.html`: kerangka halaman
- `src/Css.html`: gaya
- `src/App.html`: JavaScript browser

## GitHub Desktop
1. Ekstrak folder ini. **File → Add local repository**, pilih folder, lalu klik **create a repository**.
2. **Commit to main**, lalu **Publish repository** dan centang **Keep this code private**.

## Kirim kode ke Apps Script (clasp)
1. Pasang Node.js, lalu jalankan `npm install -g @google/clasp`.
2. Aktifkan **Google Apps Script API** di https://script.google.com/home/usersettings.
3. Jalankan `clasp login`.
4. Salin `.clasp.json.example` menjadi `.clasp.json`, isi Script ID (Project Settings di editor).
5. Di GitHub Desktop: **Repository → Open in Command Prompt**, jalankan `clasp push`.
6. Di editor: **Deploy → Manage deployments → Edit → New version**.

**Perhatian:** `clasp push` menimpa isi proyek Apps Script. Cadangkan atau uji di salinan spreadsheet dulu. GitHub tidak otomatis memperbarui Apps Script.

## Produksi
Setelah deploy, buka spreadsheet: **SIMOP → Atur kode tim**. Ikuti [docs/PRODUKSI.md](docs/PRODUKSI.md). Cek otomatis: `node tests/cek.js`.
