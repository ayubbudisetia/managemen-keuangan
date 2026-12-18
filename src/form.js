/**
 * @fileoverview Pembuatan otomatis kedua Google Form (Daftar Rekening dan Log Rekening Koran)
 * serta pemrosesan onFormSubmit ke sheet utama (tab respons mentah menjadi arsip).
 */

function handleFormSubmit(e) {
  const ss = (e && e.range) ? e.range.getSheet().getParent() : SpreadsheetApp.getActiveSpreadsheet();
  try {
    const cfg = getConfig(ss);
    if (!e || !e.range) return;
    const respSheet = e.range.getSheet();
    const respName = respSheet.getName();

    const respRekName = String(getSetting(cfg, 'FORM_REKENING_RESP_SHEET', '_Resp Daftar Rekening')).trim();
    const respKoranName = String(getSetting(cfg, 'FORM_KORAN_RESP_SHEET', '_Resp Log Rekening Koran')).trim();

    if (respName === respRekName) {
      processDaftarRekeningSubmit_(ss, cfg, e);
    } else if (respName === respKoranName) {
      processLogKoranSubmit_(ss, cfg, e);
    }
  } catch (err) {
    logError('form.handleFormSubmit', err, '', ss);
  }
}

function processDaftarRekeningSubmit_(ss, cfg, e) {
  const named = e.namedValues || {};
  const targetSheet = getSheetByKey(ss, 'DAFTAR_REKENING', cfg);
  const map = getHeaderMap(targetSheet);

  const lock = LockService.getDocumentLock();
  lock.waitLock(15000);
  try {
    const idCol = getColIndex(targetSheet, 'DAFTAR_REKENING', 'ID_REKENING', cfg, map);
    const existingSet = collectExistingIds_(targetSheet, idCol);
    const rekId = generateUniqueId_(existingSet, 'REK', 5);

    const rowData = new Array(targetSheet.getLastColumn()).fill('');
    const setField = (headerKey, val) => {
      const col = getColIndexOptional(targetSheet, 'DAFTAR_REKENING', headerKey, cfg, map);
      if (col > 0) rowData[col - 1] = val;
    };

    const getAns = (label) => (named[label] && named[label][0]) ? named[label][0] : '';

    setField('ID_REKENING', rekId);
    setField('NAMA_BANK', getAns('Nama Bank/Kas'));
    setField('NO_REKENING', getAns('No. Rekening'));
    setField('ATAS_NAMA', getAns('Atas Nama'));
    setField('MATA_UANG', getAns('Mata Uang') || 'IDR');
    setField('KEPEMILIKAN', getAns('Kepemilikan') || 'Milik Sendiri');
    setField('KODE_AKUN', getAns('Kode Akun (COA)'));
    setField('STATUS', getAns('Status') || 'Aktif');
    setField('CATATAN', getAns('Catatan'));
    setField('WAKTU_INPUT', getAns('Timestamp') || Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss'));

    const nextRow = Math.max(targetSheet.getLastRow() + 1, 2);
    targetSheet.getRange(nextRow, 1, 1, rowData.length).setValues([rowData]);

    logChange({
      ss: ss,
      cfg: cfg,
      sheetName: targetSheet.getName(),
      rangeA1: 'Baris ' + nextRow,
      rowId: rekId,
      oldValue: '',
      newValue: getAns('Nama Bank/Kas') + ' (' + getAns('No. Rekening') + ')',
      jenis: 'Form',
    });
  } finally {
    lock.releaseLock();
  }
}

function processLogKoranSubmit_(ss, cfg, e) {
  const named = e.namedValues || {};
  const targetSheet = getSheetByKey(ss, 'LOG_KORAN', cfg);
  const map = getHeaderMap(targetSheet);

  const rowData = new Array(targetSheet.getLastColumn()).fill('');
  const setField = (headerKey, val) => {
    const col = getColIndexOptional(targetSheet, 'LOG_KORAN', headerKey, cfg, map);
    if (col > 0) rowData[col - 1] = val;
  };
  const getAns = (label) => (named[label] && named[label][0]) ? named[label][0] : '';

  const tgl = getAns('Tanggal');
  const rek = getAns('Rekening');
  const ket = getAns('Keterangan');
  const debit = Number(String(getAns('Debit') || '0').replace(/[^\d.-]/g, '')) || 0;
  const kredit = Number(String(getAns('Kredit') || '0').replace(/[^\d.-]/g, '')) || 0;
  const saldo = Number(String(getAns('Saldo') || '0').replace(/[^\d.-]/g, '')) || 0;

  setField('TANGGAL', tgl);
  setField('REKENING', rek);
  setField('KETERANGAN', ket);
  setField('DEBIT', debit);
  setField('KREDIT', kredit);
  setField('SALDO', saldo);
  setField('LINK_STATEMENT', getAns('Link File Statement'));
  setField('WAKTU_INPUT', getAns('Timestamp') || Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss'));

  const nextRow = Math.max(targetSheet.getLastRow() + 1, 2);
  targetSheet.getRange(nextRow, 1, 1, rowData.length).setValues([rowData]);

  logChange({
    ss: ss,
    cfg: cfg,
    sheetName: targetSheet.getName(),
    rangeA1: 'Baris ' + nextRow,
    rowId: rek + ' | ' + tgl,
    oldValue: '',
    newValue: ket + ' (D:' + debit + ' K:' + kredit + ')',
    jenis: 'Form',
  });
}

/**
 * Membuat kedua Google Form (Daftar Rekening & Log Rekening Koran), menautkannya
 * ke spreadsheet ini, memproteksi tab respons mentah sebagai arsip, dan menyimpan
 * URL form ke _Config.
 */
function setupGoogleForms() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    const cfg = getConfig(ss);
    const parentId = String(getSetting(cfg, 'DRIVE_PARENT_FOLDER_ID', '')).trim();
    const ssFolder = parentId ? DriveApp.getFolderById(parentId).getParents() : null;
    const rootFolder = (ssFolder && ssFolder.hasNext()) ? ssFolder.next() : null;

    // 1. Form Daftar Rekening
    const fRek = FormApp.create('Form Daftar Rekening - ' + ss.getName());
    fRek.setDescription('Input master rekening bank/kas baru. Respons mentah diarsipkan otomatis dan diproses ke sheet Daftar Rekening.');
    fRek.addTextItem().setTitle('Nama Bank/Kas').setRequired(true);
    fRek.addTextItem().setTitle('No. Rekening').setRequired(false);
    fRek.addTextItem().setTitle('Atas Nama').setRequired(true);
    fRek.addListItem().setTitle('Mata Uang').setChoiceValues(getList(cfg, 'MATA_UANG').length ? getList(cfg, 'MATA_UANG') : ['IDR', 'USD', 'SGD', 'EUR']).setRequired(true);
    fRek.addListItem().setTitle('Kepemilikan').setChoiceValues(getList(cfg, 'KEPEMILIKAN_REKENING').length ? getList(cfg, 'KEPEMILIKAN_REKENING') : ['Milik Sendiri', 'Dipantau']).setRequired(true);
    fRek.addTextItem().setTitle('Kode Akun (COA)').setHelpText('Contoh: 1102 (kosongkan jika Dipantau)').setRequired(false);
    fRek.addListItem().setTitle('Status').setChoiceValues(getList(cfg, 'STATUS_REKENING').length ? getList(cfg, 'STATUS_REKENING') : ['Aktif', 'Tutup']).setRequired(true);
    fRek.addParagraphTextItem().setTitle('Catatan').setRequired(false);

    fRek.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
    SpreadsheetApp.flush();

    const respRekName = String(getSetting(cfg, 'FORM_REKENING_RESP_SHEET', '_Resp Daftar Rekening')).trim();
    renameLatestFormResponseSheet_(ss, respRekName);

    // 2. Form Log Rekening Koran
    const fKoran = FormApp.create('Form Log Rekening Koran - ' + ss.getName());
    fKoran.setDescription('Input mutasi rekening koran untuk rekonsiliasi bank. Respons mentah diarsipkan dan diproses ke sheet Log Rekening Koran.');
    fKoran.addDateItem().setTitle('Tanggal').setRequired(true);

    // Isi pilihan rekening aktif dari sheet Daftar Rekening jika sudah ada
    const rekSheet = getSheetByKey(ss, 'DAFTAR_REKENING', cfg);
    const rekLast = rekSheet.getLastRow();
    const rekChoices = [];
    if (rekLast >= 2) {
      const map = getHeaderMap(rekSheet);
      const idCol = getColIndex(rekSheet, 'DAFTAR_REKENING', 'ID_REKENING', cfg, map);
      const nmCol = getColIndex(rekSheet, 'DAFTAR_REKENING', 'NAMA_BANK', cfg, map);
      const rows = rekSheet.getRange(2, 1, rekLast - 1, rekSheet.getLastColumn()).getDisplayValues();
      for (const r of rows) {
        if (r[idCol - 1]) rekChoices.push(r[idCol - 1] + ' - ' + r[nmCol - 1]);
      }
    }
    if (rekChoices.length > 0) {
      fKoran.addListItem().setTitle('Rekening').setChoiceValues(rekChoices).setRequired(true);
    } else {
      fKoran.addTextItem().setTitle('Rekening').setHelpText('Masukkan ID atau Nama Rekening sesuai Daftar Rekening').setRequired(true);
    }

    fKoran.addTextItem().setTitle('Keterangan').setRequired(true);
    fKoran.addTextItem().setTitle('Debit').setHelpText('Angka tanpa pemisah ribuan (uang keluar/biaya bank di mutasi rekening, atau sesuaikan posisi bank)').setRequired(false);
    fKoran.addTextItem().setTitle('Kredit').setHelpText('Angka tanpa pemisah ribuan (uang masuk di mutasi rekening)').setRequired(false);
    fKoran.addTextItem().setTitle('Saldo').setHelpText('Saldo akhir setelah mutasi').setRequired(false);
    fKoran.addTextItem().setTitle('Link File Statement').setRequired(false);

    fKoran.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
    SpreadsheetApp.flush();

    const respKoranName = String(getSetting(cfg, 'FORM_KORAN_RESP_SHEET', '_Resp Log Rekening Koran')).trim();
    renameLatestFormResponseSheet_(ss, respKoranName);

    if (rootFolder) {
      try {
        DriveApp.getFileById(fRek.getId()).moveTo(rootFolder);
        DriveApp.getFileById(fKoran.getId()).moveTo(rootFolder);
      } catch (moveErr) {
        // ignore move error
      }
    }

    setConfigSetting(ss, 'FORM_REKENING_ID', fRek.getId());
    setConfigSetting(ss, 'FORM_REKENING_URL', fRek.getPublishedUrl());
    setConfigSetting(ss, 'FORM_KORAN_ID', fKoran.getId());
    setConfigSetting(ss, 'FORM_KORAN_URL', fKoran.getPublishedUrl());

    logChange({
      ss: ss,
      cfg: cfg,
      sheetName: '_Config',
      rangeA1: 'FORM_REKENING / FORM_KORAN',
      rowId: '',
      oldValue: '',
      newValue: fRek.getPublishedUrl() + ' | ' + fKoran.getPublishedUrl(),
      jenis: 'Script',
    });

    SpreadsheetApp.getUi().alert(
      'Kedua Google Form berhasil dibuat dan ditautkan!\n\n' +
      'Form Daftar Rekening:\n' + fRek.getPublishedUrl() + '\n\n' +
      'Form Log Rekening Koran:\n' + fKoran.getPublishedUrl() + '\n\n' +
      'URL sudah disimpan di _Config. Jangan lupa jalankan menu "Pasang/Perbarui Trigger".'
    );
  } catch (err) {
    logError('form.setupGoogleForms', err, '', ss);
    SpreadsheetApp.getUi().alert('Gagal membuat Google Form: ' + err.message);
  }
}

function renameLatestFormResponseSheet_(ss, targetName) {
  const existing = ss.getSheetByName(targetName);
  if (existing) return existing;
  const sheets = ss.getSheets();
  for (let i = sheets.length - 1; i >= 0; i--) {
    const s = sheets[i];
    if (/^Form Responses/i.test(s.getName()) || /^Respons Formulir/i.test(s.getName())) {
      s.setName(targetName);
      const prot = s.protect().setDescription('Arsip respons mentah Google Form (jangan diedit)');
      prot.setWarningOnly(false);
      const editors = prot.getEditors();
      if (editors.length) prot.removeEditors(editors);
      return s;
    }
  }
  return null;
}
