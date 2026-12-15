# Panduan Operasional Stok Opname KDKMP

## A. Pemasangan (sekali saja)

1. Buat Google Sheet baru. Buka **File → Settings** dan set zona waktu **(GMT+07:00) Jakarta**.
2. **Extensions → Apps Script**, lalu unggah kode dari folder `src/` dengan clasp (lihat `README.md`).
3. Pastikan `Code`, `Ops`, `Web`, `Index`, `Css`, `App`, dan `appsscript.json` sudah muncul di editor.
4. **Muat ulang spreadsheet**. Menu **SIMOP** muncul di bilah menu. Pilih **1. Siapkan sheet** (izinkan akses), lalu **2. Atur PIN admin** (minimal 6 karakter). Tidak ada PIN bawaan.
   - Jangan menjalankan `setPin` dari tombol Run di editor. Tombol itu tidak bisa mengirim argumen, dan fungsi sekarang menolak PIN kosong.
5. Isi sheet **PETUGAS** (`NAMA`, `PERAN` = PENGHITUNG atau APPROVER, `AKTIF` = YA) dan **MASTER_PRODUK**.
   - `SKU / BARCODE` harus unik. `PCS IN CTN` minimal 1. `AKTIF` = YA atau TIDAK.
6. Buka web app → **Admin → Identitas koperasi**: pilih Desa/Kelurahan dan isi namanya (contoh: *SIMOP KDKMP – Desa Sukamaju*). Nama ini jadi judul tab browser, header, laporan cetak, dan nama file CSV.
7. Pilih menu **SIMOP → 3. Pasang jadwal otomatis** sekali (cadangan otomatis tiap Minggu 03:00 dan pembersihan data tiap tanggal 1). Izinkan akses Google Drive saat diminta, karena cadangan disimpan di folder *SIMOP Cadangan*.
8. **Deploy → New deployment → Web app**. *Execute as: Me*, *Who has access: Anyone with Google account*. Bagikan URL hanya ke petugas.
9. Buka web app → tab **Admin** → isi PIN lalu tekan **Masuk** → **Kesehatan sistem → Periksa data master**. Perbaiki semua yang berstatus "Perbaiki" sebelum mulai.

### Menambah koperasi lain
Satu koperasi = satu spreadsheet dan satu web app. Simpan satu salinan **template bersih** (belum pernah dipakai, `MASTER_PRODUK`, `PETUGAS`, dan semua sheet data kosong). Untuk koperasi baru: File → Make a copy, ulangi langkah 4 sampai 9 (PIN, Identitas, trigger, deploy). Jangan menyalin dari spreadsheet yang sudah berisi data operasional.

Setiap mengubah kode: **Deploy → Manage deployments → Edit → New version** agar URL tetap sama.

## B. SOP harian

| Langkah | Siapa | Di mana |
|---|---|---|
| 1. Isi stok sistem (on hand dari kasir) | Admin | Admin → Stok sistem |
| 2. Mulai sesi (Full, atau Acak bila SKU banyak) | Admin | Admin → Mulai sesi baru |
| 3. Hitung fisik per SKU | Petugas | Hitung (pilih nama, "Simpan & lanjut") |
| 4. Pastikan semua SKU berstatus "Sudah", lalu "Selesai hitung" | Admin | Admin |
| 5. Periksa selisih | Approver | Laporan |
| 6. Setujui atau tolak (tolak = hitung ulang) | Approver | Admin |

Salah mulai sesi? **Admin → Salah mulai? Batalkan sesi**. Sesi batal tidak diarsipkan.

## C. SOP Senin dan Jumat (Agrinas)

1. Tab **Arsip** → tanggal laporan (Senin/Jumat) → **Tampilkan data tanggal ini**.
2. Periksa angkanya → **Catat sebagai laporan Agrinas**.
3. Tarik data dari sheet `AGRINAS_yyyymmdd` (18 kolom sesuai format Agrinas).

## D. Perawatan

- **Kapasitas:** Admin → Kesehatan sistem → *Cek kapasitas*, sebulan sekali. Di atas 70%, jalankan *Bersihkan data lama* atau pindahkan arsip tahun lalu (File → Make a copy, lalu kosongkan `ARSIP_SO`).
- **Cadangan:** sebulan sekali, File → Make a copy.
- **Jejak audit:** sheet `LOG_SISTEM` mencatat mulai sesi, selesai hitung, persetujuan, perubahan on hand, laporan Agrinas, dan pembersihan.
- **Ganti PIN:** Admin → **Ganti PIN admin** (butuh PIN lama), atau menu **SIMOP → Atur PIN admin** jika PIN lama lupa.

## E. Masalah umum

| Gejala | Penyebab / solusi |
|---|---|
| "Sheet … tidak ditemukan" | `setup()` belum dijalankan. |
| "SKU ganda di master" | Hapus atau ubah SKU kembar (cek lewat Periksa data master). |
| "PIN admin tidak valid (… undefined)" | PIN tersimpan sebagai kata "undefined" akibat `setPin` dijalankan tanpa argumen. Pemilik: menu **SIMOP → Atur PIN admin**. |
| "PIN salah" padahal yakin benar | Menu **SIMOP → Diagnosa PIN** menunjukkan status PIN tanpa membukanya. Jika ragu, pilih **Atur PIN admin** untuk mengganti tanpa PIN lama. |
| "Terlalu banyak PIN salah" | Terkunci 10 menit setelah 5 kali salah. Menu **SIMOP → Buka kunci PIN** membukanya segera. |
| Produk baru belum muncul | Cache master maksimal 10 menit. Tambahkan lewat form Admin agar langsung muncul. |
| Stok sistem salah setelah "Selesai hitung" | Tolak sesi, perbaiki on hand, lalu "Selesai hitung" lagi. |
| Jangan | Menghapus baris di `HASIL_SO` atau `TARGET_SO` saat sesi berjalan. |

## F. Kirim ringkasan ke WhatsApp

Tab **Laporan** → pilih sesi → **Tampilkan laporan** → kartu *Ringkasan untuk WhatsApp* → **Kirim ke WhatsApp** (atau **Salin teks**). Contoh isi:

```
*SO Sabtu, 12 Des 2026*
KDKMP Desa Sukamaju
SKU dihitung: 500
Sesuai 480 | Kurang 12 | Lebih 8
Hilang: 35 pcs | Rusak: 5 pcs
Kurang terbanyak:
- Beras SPHP 5KG: -8
- LPG 3KG: -8
- Minyak Goreng 2L: -7
Status: Disetujui (Sari)
```

Jika nomor tujuan diisi di *Identitas koperasi*, pesan langsung ke nomor itu. Jika kosong, Anda memilih kontak atau grup di WhatsApp. Sesi yang belum disetujui diberi tanda **BELUM FINAL**.

## G. Uji penerimaan sebelum launching (UAT)

Lakukan dengan data contoh di salinan spreadsheet, bukan di data asli. Centang semua sebelum SO resmi pertama.

- [ ] Periksa data master: tidak ada status "Perbaiki"
- [ ] Hitung 10 SKU dari **HP** dan 10 SKU dari **PC** oleh 2 petugas bersamaan; semua tersimpan, tidak ada yang hilang
- [ ] Putus Wi-Fi saat menyimpan: pesan error muncul, setelah tersambung simpan ulang berhasil
- [ ] Selisih di laporan cocok dengan hitungan manual untuk 5 SKU (termasuk SKU berkarton)
- [ ] Tolak sesi lalu hitung ulang berjalan normal; batalkan sesi berjalan normal
- [ ] Setujui sesi: data muncul di tab Arsip untuk tanggal itu
- [ ] Tab Arsip → Tampilkan → Catat laporan Agrinas; **bandingkan sheet `AGRINAS_…` dengan format asli Agrinas**
- [ ] Kirim ringkasan WhatsApp ke nomor sendiri dari HP dan dari PC
- [ ] Mode gelap dan terang terbaca jelas; cetak laporan menampilkan kop identitas
- [ ] Cadangan: menu **SIMOP → Cadangkan sekarang**; salinan muncul di folder *SIMOP Cadangan*
- [ ] PIN sudah diganti dan hanya diketahui admin dan approver

## H. Catatan keamanan

- URL web app adalah satu-satunya pintu halaman Hitung. Bagikan hanya ke petugas dan jangan dipublikasikan.
- Fungsi perawatan (`setup`, `setPin`, jadwal, cadangan) hanya bisa dijalankan pemilik skrip. Pengunjung web app yang memanggilnya dari konsol browser ditolak.
- Tindakan admin dan laporan dilindungi PIN. PIN salah 5 kali mengunci 10 menit untuk semua orang.
- Semua teks bebas (keterangan, nama) dinetralkan agar tidak dieksekusi sebagai rumus Sheets.
- Jejak audit ada di `LOG_SISTEM`. Riwayat versi spreadsheet tetap tersedia di File → Version history.

## I. Masuk admin

Tab **Admin** hanya menampilkan kotak PIN sampai Anda menekan **Masuk**. PIN diperiksa sekali; setelah itu panel admin, Laporan, dan Arsip terbuka tanpa mengetik ulang. Sesi berakhir otomatis setelah 15 menit tidak dipakai, atau saat menekan **Keluar**. Tombol **Lihat** menampilkan PIN yang sedang diketik untuk memastikan tidak ada salah ketik. Setiap PIN salah menampilkan sisa percobaan (maksimal 5 sebelum dikunci 10 menit).

## J. Menghitung bersama (2 petugas atau lebih)

1. Semua petugas membuka URL web app yang sama, lalu memilih nama masing-masing.
2. Di **Bagian saya**, sepakati pembagian: *Bagian 1 dari 2*, *Bagian 2 dari 2*, atau per produsen.
3. Hasil rekan muncul otomatis sekitar 20 detik sekali. Jika dua orang menghitung SKU yang sama, muncul konfirmasi sebelum data diganti.
4. Uji sebelum dipakai: buka SKU yang sama di dua HP, simpan di HP pertama, lalu di HP kedua. HP kedua harus menampilkan konfirmasi.

## K. Cara hitung cepat (satuan pcs)

1. Pilih nama, lalu tekan **Mulai hitung**. Produk terbuka berurutan.
2. Isi **Stok grocery**, **Gudang**, **Produk rusak**. Kolom kosong dihitung 0. **Total fisik** dijumlah otomatis.
3. Tumpukan bisa diketik langsung: `24×3+5` berarti 77 pcs. Tombol **+1 karton** muncul bila isi karton lebih dari 1.
4. **Simpan & lanjut** pindah ke produk berikutnya tanpa menunggu server. **Stok habis** (ketuk 2 kali) menyimpan 0.
5. Tgl PO dan expired opsional, ketik angkanya saja: `150327` = 15 Maret 2027.
6. Barcode: scan atau ketik di kolom cari lalu Enter.
7. Sebelum admin menekan **Selesai hitung**, pastikan di tiap HP tidak ada tulisan "menunggu dikirim" atau "Perlu dicek".

Di laporan dan format Agrinas, kolom `CTN` bernilai 0 dan seluruh stok gudang masuk ke kolom `PCS`.

### Uji tambahan (UAT)
- [ ] Hitung 3 SKU dengan mode pesawat aktif, nyalakan lagi: semua terkirim
- [ ] Coba keypad di Android dan iPhone yang dipakai petugas

## L. Pembaruan v1.1: kelola semuanya dari web app

Spreadsheet tetap menjadi tempat data tersimpan, tetapi Anda tidak perlu membukanya lagi untuk pekerjaan harian maupun perawatan.

**Pemasangan baru (disingkat).** Buat Google Sheet, lalu Apps Script: tempel `Code.gs`, `Ops.gs`, `Web.gs`, `Index.html`, dan `appsscript.json`. Deploy sebagai web app. Buka URL-nya dengan akun Google pemilik, lalu di tab **Admin** ikuti kartu **Penyiapan awal**: *Siapkan sistem*, lalu buat PIN. Setelah itu semuanya lewat web app. Menu SIMOP di spreadsheet tetap ada sebagai cadangan bila tombol pemilik ditolak.

| Dulu (buka spreadsheet) | Sekarang (di web app, tab Admin) |
|---|---|
| Menu Siapkan sheet, Atur PIN | Kartu Penyiapan awal (khusus pemilik) |
| Mengisi sheet PETUGAS | Petugas: tambah, ubah peran, nonaktifkan |
| Mengisi dan memperbaiki MASTER_PRODUK | Produk: ubah, nonaktifkan, impor Excel/CSV, templat CSV |
| Mengetik stok sistem satu per satu | Stok sistem: Isi massal dari Excel/CSV kasir |
| Menarik data dari sheet AGRINAS_… | Arsip: Unduh data Agrinas (CSV 18 kolom) |
| Menu Cadangkan sekarang, Pasang jadwal | Kesehatan sistem: dua tombol yang sama |
| Menu Diagnosa/Buka kunci PIN | Pemilik: Atur ulang PIN tanpa PIN lama |

Catatan: tombol pemilik hanya bekerja bila Anda membuka web app dengan akun yang sama dengan pemilik skrip. SKU produk tidak bisa diubah dari web (dipakai arsip); untuk produk yang tidak dijual lagi, pilih status Nonaktif.

## M. Kesiapan operasional (v1.2)

Admin → **Kesiapan operasional** menampilkan skor 0–100% dan daftar yang masih perlu dibereskan: PIN terenkripsi, identitas, penghitung dan approver, produk, SKU ganda, stok sistem, jadwal otomatis, cadangan 8 hari terakhir, dan kapasitas. Targetnya 100% sebelum SO resmi pertama. PIN lama (teks biasa) otomatis dienkripsi saat admin masuk berikutnya. **Riwayat aktivitas** menampilkan jejak audit tanpa membuka spreadsheet.

## N. Keamanan dan pemulihan (v1.3)

- **Akun admin per orang:** Admin → Akun admin. Setiap admin dan approver membuat PIN sendiri; riwayat aktivitas mencatat namanya. Setelah semua punya akun, ganti PIN bersama (Admin utama) atau biarkan hanya pemilik yang tahu.
- **Kunci PIN:** salah 5 kali mengunci perangkat itu saja selama 10 menit. Total 30 kali salah dari semua perangkat mengunci semua. Pemilik membukanya lewat menu SIMOP → Buka kunci PIN.
- **Uji pemulihan:** Admin → Kesehatan sistem → Uji pemulihan cadangan. Lakukan sebulan sekali; hasilnya masuk skor kesiapan.
- **Pemulihan saat data rusak:** (1) buka folder *SIMOP Cadangan* di Drive, (2) buka berkas terbaru, File → Make a copy, (3) di salinan itu Deploy web app baru, (4) pemilik membuka URL baru: PIN dan jadwal otomatis umumnya tidak ikut tersalin, atur lagi lewat kartu Penyiapan awal dan Pasang jadwal otomatis, (5) bagikan URL baru ke petugas. Data setelah cadangan terakhir hilang: hitung ulang bila perlu.
- **UAT:** Admin → Uji penerimaan (UAT). Tandai tiap butir setelah dicoba di salinan spreadsheet.
