/**
 * @fileoverview Pencatatan log perubahan dan error ke spreadsheet log terpisah milik pemilik.
 * Kegagalan logging tidak pernah menghalangi input pengguna.
 */

function getActorEmail_() {
  try {
    const active = Session.getActiveUser().getEmail();
    if (active) return active;
  } catch (e) {
    // ignore
  }
  try {
    const effective = Session.getEffectiveUser().getEmail();
    if (effective) return effective;
  } catch (e) {
    // ignore
  }
  return 'tidak diketahui';
}

function getLogSpreadsheet_(ss, cfg) {
  const c = cfg || getConfig(ss);
  const logId = String(getSetting(c, 'LOG_SPREADSHEET_ID', '')).trim();
  if (!logId) return null;
  return SpreadsheetApp.openById(logId);
}

/**
 * Mencatat satu baris ke tab Log pada spreadsheet log terpisah.
 * Kolom: Waktu, Pengguna, File, Sheet, Sel/Rentang, ID Baris, Nilai Lama, Nilai Baru, Jenis
 */
function logChange(params) {
  try {
    const ss = params.ss || SpreadsheetApp.getActiveSpreadsheet();
    const cfg = params.cfg || getConfig(ss);
    const logSs = getLogSpreadsheet_(ss, cfg);
    if (!logSs) return;

    const logTabName = String(getSetting(cfg, 'LOG_SHEET_NAME', 'Log')).trim();
    const logSheet = logSs.getSheetByName(logTabName) || logSs.getSheets()[0];
    if (!logSheet) return;

    const now = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
    const user = params.user || getActorEmail_();
    const fileName = ss.getName();

    logSheet.appendRow([
      now,
      user,
      fileName,
      params.sheetName || '',
      params.rangeA1 || '',
      params.rowId || '',
      params.oldValue !== undefined && params.oldValue !== null ? String(params.oldValue) : '',
      params.newValue !== undefined && params.newValue !== null ? String(params.newValue) : '',
      params.jenis || 'Edit',
    ]);
  } catch (err) {
    // Jangan blokir input pengguna jika log gagal (mis. izin akses saat editor menulis)
    console.error('logChange error:', err);
  }
}

/**
 * Mencatat error script ke tab Error di spreadsheet log.
 */
function logError(modul, err, context, ss) {
  try {
    const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
    const cfg = getConfig(spreadsheet);
    const logSs = getLogSpreadsheet_(spreadsheet, cfg);
    if (!logSs) {
      console.error(modul, err);
      return;
    }

    const errTabName = String(getSetting(cfg, 'ERROR_SHEET_NAME', 'Error')).trim();
    const errSheet = logSs.getSheetByName(errTabName);
    if (!errSheet) return;

    const now = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
    const user = getActorEmail_();
    const msg = err && err.message ? err.message : String(err);
    const stack = err && err.stack ? err.stack : '';

    errSheet.appendRow([
      now,
      user,
      spreadsheet.getName(),
      modul || '',
      msg,
      stack,
      context || '',
    ]);
  } catch (innerErr) {
    console.error('logError failed:', innerErr, 'original:', err);
  }
}

/**
 * Mengambil ID Baris (ID TRX / Kode Item / ID Jurnal / Kode Aset / ID Rekening)
 * pada baris terkait untuk kebutuhan audit log.
 */
function resolveRowIdForLog_(sheet, row, cfg) {
  try {
    const sheetKey = cfg.sheetKeyByName[sheet.getName()];
    if (!sheetKey || row <= 1) return '';
    const map = getHeaderMap(sheet);
    const candidateKeys = {
      TRX: 'ID_TRX',
      RINCIAN_TRX: 'KODE_ITEM',
      JURNAL_MEMORIAL: 'ID_JURNAL',
      ASET: 'KODE_ASET',
      DAFTAR_REKENING: 'ID_REKENING',
      KONTAK: 'ID_KONTAK',
      KONTEKS: 'ID_KONTEKS',
    };
    const hKey = candidateKeys[sheetKey];
    if (!hKey) return '';
    const col = getColIndexOptional(sheet, sheetKey, hKey, cfg, map);
    if (!col) return '';
    return String(sheet.getRange(row, col).getDisplayValue() || '').trim();
  } catch (e) {
    return '';
  }
}
