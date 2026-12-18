# Managemen Keuangan — Template Pembukuan Google Sheets & Apps Script

Template pembukuan berpasangan (debit–kredit) untuk satu entitas (PT atau Yayasan) dan satu tahun buku sesuai standar laporan keuangan Indonesia (SAK / ISAK 335).

## Arsitektur Kode (`src/`)

- `config.js`: Pembacaan dinamis sheet tersembunyi `_Config` dan resolusi kolom berbasis nama header (bukan huruf kolom).
- `id.js`: Pembuatan ID unik tetap (`TRX`+7, `KI`+15, `JM`+7, `AST`+7) memakai `LockService` + cek keunikan.
- `persetujuan.js`: Pengisian otomatis `Diajukan Oleh`, validasi pemisahan pengaju vs penyetuju, pengisian `Disetujui Oleh` & `Tanggal Persetujuan`.
- `kunci.js`: Penguncian baris menggunakan **rentang gabungan** (*contiguous range protection*) dan validasi tanggal `> Periode Terkunci s.d.`.
- `log.js`: Pencatatan audit trail (`Log`) dan error (`Error`) ke spreadsheet log terpisah milik pemilik.
- `form.js`: Pembuatan otomatis 2 Google Form (`Daftar Rekening` & `Log Rekening Koran`) dan handler `onFormSubmit`.
- `folder.js`: Pembuatan otomatis folder Drive per transaksi `ID TRX`.
- `tutup_buku.js`: Pengecekan sheet `Kontrol`, penguncian periode, dan pembuatan salinan arsip Drive.
- `migrasi.js`: Migrasi struktur bertahap yang idempoten lewat menu **Perbarui Struktur**.
- `menu.js`: Menu **Managemen Keuangan**, pemasangan trigger installable, dan router event.

## Panduan Deploy dengan `clasp`

1. Pastikan Node.js (>= 18) terpasang, lalu install dependensi:
   ```bash
   npm install
   ```
2. Login ke akun Google pemilik template:
   ```bash
   npx clasp login
   ```
   *(Pastikan Google Apps Script API diaktifkan di `https://script.google.com/home/usersettings`.)*
3. Catat **Script ID** dari masing-masing spreadsheet (*Extensions → Apps Script → Project Settings → Script ID*), lalu masukkan ke `scripts-registry.json`.
4. **Selalu deploy ke file uji lebih dulu**, verifikasi berjalan baik, baru deploy ke template utama & file entitas:
   ```bash
   npm run deploy:test
   npm run deploy:prod
   # atau semua sekaligus (otomatis mendahulukan target test):
   npm run deploy:all
   ```
5. Setelah pertama kali push ke spreadsheet baru, buka spreadsheet → refresh → klik menu **Managemen Keuangan**:
   - **Setup Awal Google Form** (membuat dan menautkan 2 Google Form ke spreadsheet)
   - **Pasang/Perbarui Trigger** (memasang trigger installable `onEdit`, `onChange`, `onFormSubmit` atas nama pemilik)
