/**
 * @fileoverview Menu kustom "Managemen Keuangan", installer trigger installable,
 * dan handler terpusat untuk onEditInstallable & onChangeInstallable.
 */

function onOpen(e) {
  try {
    SpreadsheetApp.getUi()
      .createMenu('Managemen Keuangan')
      .addItem('Pasang/Perbarui Trigger', 'pasangTrigger')
      .addItem('Setup Awal Google Form', 'setupGoogleForms')
      .addSeparator()
      .addItem('Isi ID yang Kosong', 'isiIdYangKosong')
      .addItem('Sinkronkan Kunci Proteksi', 'sinkronkanSemuaKunci')
      .addItem('Jalankan Cek Kontrol', 'jalankanCekKontrolUI')
      .addSeparator()
      .addItem('Tutup Buku', 'tutupBuku')
      .addItem('Perbarui Struktur', 'perbaruiStruktur')
      .addItem('Buka Log', 'bukaLog')
      .addToUi();
  } catch (err) {
    console.error('onOpen error:', err);
  }
}

function pasangTrigger() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    const cfg = getConfig(ss);
    const triggers = ScriptApp.getUserTriggers(ss);
    for (const t of triggers) {
      ScriptApp.deleteTrigger(t);
    }

    ScriptApp.newTrigger('onEditInstallable').forSpreadsheet(ss).onEdit().create();
    ScriptApp.newTrigger('onChangeInstallable').forSpreadsheet(ss).onChange().create();
    ScriptApp.newTrigger('onFormSubmitInstallable').forSpreadsheet(ss).onFormSubmit().create();

    logChange({
      ss: ss,
      cfg: cfg,
      sheetName: 'Script Triggers',
      rangeA1: 'All',
      rowId: '',
      oldValue: '',
      newValue: 'Terpasang: onEditInstallable, onChangeInstallable, onFormSubmitInstallable',
      jenis: 'Script',
    });

    SpreadsheetApp.getUi().alert('Trigger installable berhasil dipasang/diperbarui (onEdit, onChange, onFormSubmit).');
  } catch (err) {
    logError('menu.pasangTrigger', err, '', ss);
    SpreadsheetApp.getUi().alert('Gagal memasang trigger: ' + err.message);
  }
}

function onEditInstallable(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const ss = sheet.getParent();

  try {
    const cfg = getConfig(ss);
    const sheetName = sheet.getName();
    const sheetKey = cfg.sheetKeyByName[sheetName] || '';
    const startRow = e.range.getRow();
    const numRows = e.range.getNumRows();
    const numCols = e.range.getNumColumns();

    // Catat log perubahan (nilai lama hanya tersedia saat edit 1 sel)
    const isSingleCell = numRows === 1 && numCols === 1;
    const rowId = isSingleCell ? resolveRowIdForLog_(sheet, startRow, cfg) : '';
    const newVal = isSingleCell ? (e.value !== undefined ? e.value : e.range.getDisplayValue()) : '(edit multi-sel)';
    const oldVal = isSingleCell ? (e.oldValue !== undefined ? e.oldValue : '') : '(edit multi-sel)';

    if (sheetName !== getSetting(cfg, 'CONFIG_SHEET_NAME', '_Config')) {
      logChange({
        ss: ss,
        cfg: cfg,
        sheetName: sheetName,
        rangeA1: e.range.getA1Notation(),
        rowId: rowId,
        oldValue: oldVal,
        newValue: newVal,
        jenis: 'Edit',
      });
    }

    // Proses event per baris yang diedit
    const endRow = Math.min(startRow + numRows - 1, sheet.getLastRow());
    for (let r = startRow; r <= endRow; r++) {
      if (r < 2) continue;

      if (sheetKey === 'TRX') {
        handleIdOnEdit_(ss, sheet, 'TRX', r, cfg);
        if (isSingleCell) {
          handleApprovalEdit_(ss, sheet, r, e.range.getColumn(), e.oldValue, newVal, cfg);
        }
      } else if (sheetKey === 'RINCIAN_TRX') {
        handleIdOnEdit_(ss, sheet, 'RINCIAN_TRX', r, cfg);
      } else if (sheetKey === 'JURNAL_MEMORIAL') {
        handleIdOnEdit_(ss, sheet, 'JURNAL_MEMORIAL', r, cfg);
      } else if (sheetKey === 'ASET') {
        handleIdOnEdit_(ss, sheet, 'ASET', r, cfg);
      }
    }
  } catch (err) {
    logError('menu.onEditInstallable', err, 'range=' + e.range.getA1Notation(), ss);
  }
}

function onChangeInstallable(e) {
  if (!e) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    const cfg = getConfig(ss);
    const activeSheet = ss.getActiveSheet();
    const changeType = e.changeType || 'OTHER';
    // Perubahan nilai sel biasa sudah ditangani onEditInstallable
    if (changeType === 'EDIT') return;

    logChange({
      ss: ss,
      cfg: cfg,
      sheetName: activeSheet ? activeSheet.getName() : '',
      rangeA1: changeType,
      rowId: '',
      oldValue: '',
      newValue: changeType,
      jenis: 'Struktur',
    });
  } catch (err) {
    logError('menu.onChangeInstallable', err, 'changeType=' + (e.changeType || ''), ss);
  }
}

function onFormSubmitInstallable(e) {
  handleFormSubmit(e);
}

function bukaLog() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    const cfg = getConfig(ss);
    const logId = String(getSetting(cfg, 'LOG_SPREADSHEET_ID', '')).trim();
    if (!logId) {
      SpreadsheetApp.getUi().alert('ID file log (LOG_SPREADSHEET_ID) belum diisi di sheet _Config.');
      return;
    }
    const url = 'https://docs.google.com/spreadsheets/d/' + logId + '/edit';
    const html = HtmlService.createHtmlOutput(
      '<div style="font-family:sans-serif;padding:12px;">' +
      '<p>Buka spreadsheet Log Perubahan &amp; Error di tab baru:</p>' +
      '<p><a href="' + url + '" target="_blank" rel="noopener" style="display:inline-block;padding:8px 14px;background:#1B365D;color:#fff;text-decoration:none;border-radius:4px;">Buka Spreadsheet Log</a></p>' +
      '<p style="font-size:12px;color:#555;">' + url + '</p>' +
      '</div>'
    ).setWidth(420).setHeight(170);
    SpreadsheetApp.getUi().showModalDialog(html, 'Log Perubahan');
  } catch (err) {
    logError('menu.bukaLog', err, '', ss);
    SpreadsheetApp.getUi().alert('Gagal membuka link log: ' + err.message);
  }
}
