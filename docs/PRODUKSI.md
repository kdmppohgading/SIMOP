# Sebelum dipakai operasional

## Uji di salinan spreadsheet (deploy terpisah)
- [ ] Menu SIMOP → Atur kode tim; halaman meminta kode, kode salah ditolak
- [ ] Admin → PIN petugas untuk tiap penghitung; PIN salah ditolak, hitungan tertahan terkirim setelah PIN benar
- [ ] Uji bertahap 33, 500, lalu 2.000 SKU dengan beberapa HP
- [ ] Mulai sesi, hitung dari 2 HP, termasuk SKU yang sama (muncul peringatan konflik)
- [ ] Matikan data saat menyimpan, nyalakan lagi, pastikan hitungan masuk
- [ ] Selesai hitung, tolak, hitung ulang, setujui
- [ ] Cek laporan, arsip, CSV, laporan Agrinas
- [ ] Pasang jadwal, Cadangkan sekarang, Uji cadangan

## Deploy
- [ ] Jalankan `node tests/cek.js` dan `node tests/alur.js`
- [ ] Pasang ulang jadwal otomatis
- [ ] Deploy → Manage deployments → New version
- [ ] Admin → Kesehatan sistem: semua hijau

## Batasan yang diketahui
- Kode tim dipakai bersama: ganti bila ada petugas keluar. Nama petugas tidak terbukti identitasnya.
- 50 kali kode salah mengunci semua perangkat 10 menit.
- Penyetujuan menulis beberapa sheet tanpa transaksi. Jika gagal di tengah, ulangi Setujui.
- Kapasitas dibatasi kuota Apps Script dan Sheets.
