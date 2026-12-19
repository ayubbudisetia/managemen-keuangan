# Managemen Keuangan — Template Pembukuan Google Sheets & Apps Script

Template pembukuan berpasangan (debit–kredit) untuk satu entitas (PT atau Yayasan) dan satu tahun buku sesuai standar laporan keuangan Indonesia (SAK / ISAK 335).

## Daftar Resource Terkait

- **Spreadsheet Template Utama**: `16kR20RSdlQcJFU-a3G9EOGbXJg7ul6r3eF4NRFXoczw` ([Buka Sheet](https://docs.google.com/spreadsheets/d/16kR20RSdlQcJFU-a3G9EOGbXJg7ul6r3eF4NRFXoczw/edit))
- **Spreadsheet Uji (7 Transaksi)**: `1iS0sKUeIcJiGS1ppzw2LdGjqeAI4ESLddtfDWmkfdKA` ([Buka Sheet Uji](https://docs.google.com/spreadsheets/d/1iS0sKUeIcJiGS1ppzw2LdGjqeAI4ESLddtfDWmkfdKA/edit))
- **Spreadsheet Log Perubahan & Error**: `1EsH27w43YF4Fvdr9djuCI8rdE3Tg3jZ0sUqqKFi-1Nw` ([Buka Log](https://docs.google.com/spreadsheets/d/1EsH27w43YF4Fvdr9djuCI8rdE3Tg3jZ0sUqqKFi-1Nw/edit))
- **Folder Drive Induk (`Managemen Keuangan`)**: `1wA_amE1FESnriQdOSKduwlh4X0auvWEB`
  - **Folder Lampiran TRX**: `1AO_DIdb2D5nm7N5mrG5bmcV1SJWluLsZ`
  - **Folder Arsip Tutup Buku**: `1C323X6j2WA8nwxsmRxHDmn6jh7uzDppq`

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
   *(Aktifkan Google Apps Script API di `https://script.google.com/home/usersettings`.)*
3. Jalankan deploy ke file uji terlebih dulu, lalu ke template utama (script otomatis membuat bound Apps Script baru dan menyimpan Script ID ke `scripts-registry.json` bila belum ada):
   ```bash
   npm run deploy:test
   npm run deploy:prod
   # atau semua sekaligus (otomatis mendahulukan target test):
   npm run deploy:all
   ```
4. Jika sudah memiliki bound script sebelumnya, isi `scriptId` masing-masing di `scripts-registry.json` (*Extensions → Apps Script → Project Settings → Script ID*) sebelum menjalankan `npm run deploy:all`.
5. Setelah pertama kali push ke spreadsheet, buka spreadsheet → refresh → buka menu **Managemen Keuangan**:
   - **Setup Awal Google Form** (membuat & menautkan Form *Daftar Rekening* dan Form *Log Rekening Koran*, memproteksi tab respons mentah sebagai arsip, dan menyimpan URL form di `_Config`)
   - **Pasang/Perbarui Trigger** (memasang trigger installable `onEdit`, `onChange`, `onFormSubmit` atas nama pemilik)
