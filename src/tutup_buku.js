/**
 * @fileoverview Cek Kontrol dan prosedur Tutup Buku (validasi OK, kunci periode,
 * proteksi rentang gabungan, dan pembuatan arsip Drive).
 */

function jalankanCekKontrol(ss, cfg) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const c = cfg || getConfig(spreadsheet);
  const kontrolSheet = getSheetByKey(spreadsheet, 'KONTROL', c);
  const lastRow = kontrolSheet.getLastRow();
  if (lastRow < 2) return { ok: true, errors: [], totalChecks: 0 };

  const map = getHeaderMap(kontrolSheet);
  const namaCol = getColIndex(kontrolSheet, 'KONTROL', 'NAMA_CEK', c, map);
  const statusCol = getColIndex(kontrolSheet, 'KONTROL', 'STATUS', c, map);
  const detailCol = getColIndexOptional(kontrolSheet, 'KONTROL', 'KETERANGAN', c, map);

  const values = kontrolSheet.getRange(2, 1, lastRow - 1, kontrolSheet.getLastColumn()).getDisplayValues();
  const errors = [];
  let totalChecks = 0;

  for (let i = 0; i < values.length; i++) {
    const nama = String(values[i][namaCol - 1] || '').trim();
    const status = String(values[i][statusCol - 1] || '').trim().toUpperCase();
    const detail = detailCol ? String(values[i][detailCol - 1] || '').trim() : '';
    if (!nama) continue;
    totalChecks++;
    if (status !== 'OK') {
      errors.push({ row: i + 2, nama: nama, status: status || 'KOSONG', detail: detail });
    }
  }

  return { ok: errors.length === 0, errors: errors, totalChecks: totalChecks };
}

function jalankanCekKontrolUI() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    SpreadsheetApp.flush();
    const res = jalankanCekKontrol(ss);
    const ui = SpreadsheetApp.getUi();
    if (res.ok) {
      ui.alert('Cek Kontrol: SEMUA OK (' + res.totalChecks + ' pemeriksaan lulus).');
    } else {
      const lines = res.errors.map((e) => '- ' + e.nama + ' [' + e.status + ']: ' + e.detail);
      ui.alert('Cek Kontrol MENEMUKAN ERROR:\n\n' + lines.join('\n'));
    }
  } catch (err) {
    logError('tutup_buku.jalankanCekKontrolUI', err, '', ss);
    SpreadsheetApp.getUi().alert('Gagal menjalankan Cek Kontrol: ' + err.message);
  }
}

/**
 * Menjalankan Tutup Buku:
 * 1. Menjalankan Cek Kontrol (wajib semua OK).
 * 2. Mengisi Periode Terkunci s.d. di sheet Pengaturan.
 * 3. Mengunci baris periode tersebut (rentang gabungan) & memperbarui validasi tanggal.
 * 4. Membuat salinan arsip spreadsheet di folder arsip Drive.
 */
function tutupBuku() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  try {
    const cfg = getConfig(ss);
    SpreadsheetApp.flush();

    const kontrol = jalankanCekKontrol(ss, cfg);
    if (!kontrol.ok) {
      const lines = kontrol.errors.map((e) => '- ' + e.nama + ' [' + e.status + ']: ' + e.detail);
      ui.alert('Tutup Buku DIBATALKAN karena ada error di sheet Kontrol:\n\n' + lines.join('\n'));
      return;
    }

    const activePeriod = String(getPengaturanValue(ss, 'Periode Laporan Aktif (YYYY-MM)', cfg) || '').trim();
    let defaultCloseDate = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
    if (/^\d{4}-\d{2}$/.test(activePeriod)) {
      const parts = activePeriod.split('-');
      const lastDay = new Date(Number(parts[0]), Number(parts[1]), 0);
      defaultCloseDate = Utilities.formatDate(lastDay, 'Asia/Jakarta', 'yyyy-MM-dd');
    }

    const prompt = ui.prompt(
      'Tutup Buku Periode',
      'Semua cek Kontrol OK.\nMasukkan tanggal akhir Periode Terkunci s.d. (format YYYY-MM-DD):',
      ui.ButtonSet.OK_CANCEL
    );
    if (prompt.getSelectedButton() !== ui.Button.OK) return;

    const inputStr = String(prompt.getResponseText() || defaultCloseDate).trim();
    if (!/^\d{4}-\d{2}-\d{2}$/.test(inputStr)) {
      ui.alert('Format tanggal tidak valid. Gunakan YYYY-MM-DD (mis. ' + defaultCloseDate + ').');
      return;
    }
    const closeDate = new Date(inputStr + 'T00:00:00+07:00');
    if (isNaN(closeDate.getTime())) {
      ui.alert('Tanggal tidak valid.');
      return;
    }

    setPengaturanValue(ss, 'Periode Terkunci s.d. (Tanggal)', inputStr, cfg);
    updateDateLockValidation(ss, closeDate, cfg);
    syncAllLocks(ss, cfg);
    SpreadsheetApp.flush();

    // Buat salinan arsip di folder arsip Drive
    const archiveFolderId = String(getSetting(cfg, 'DRIVE_ARCHIVE_FOLDER_ID', '')).trim();
    let archiveUrl = '';
    if (archiveFolderId) {
      const entityName = String(getPengaturanValue(ss, 'Nama Entitas', cfg) || ss.getName()).trim();
      const archiveName = entityName + ' - Arsip Tutup Buku ' + inputStr;
      const folder = DriveApp.getFolderById(archiveFolderId);
      const copyFile = DriveApp.getFileById(ss.getId()).makeCopy(archiveName, folder);
      archiveUrl = copyFile.getUrl();
    }

    logChange({
      ss: ss,
      cfg: cfg,
      sheetName: 'Pengaturan',
      rangeA1: 'Periode Terkunci s.d.',
      rowId: inputStr,
      oldValue: '',
      newValue: 'Tutup Buku s.d. ' + inputStr + (archiveUrl ? ' | Arsip: ' + archiveUrl : ''),
      jenis: 'Script',
    });

    ui.alert(
      'Tutup Buku berhasil!\n\n' +
      'Periode Terkunci s.d.: ' + inputStr + '\n' +
      (archiveUrl ? 'Arsip Drive dibuat:\n' + archiveUrl : 'Folder arsip belum diisi di _Config.')
    );
  } catch (err) {
    logError('tutup_buku.tutupBuku', err, '', ss);
    ui.alert('Gagal menjalankan Tutup Buku: ' + err.message);
  }
}
