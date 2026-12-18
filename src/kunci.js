/**
 * @fileoverview Penguncian baris menggunakan rentang gabungan (merged contiguous ranges)
 * untuk TRX yang Disetujui, Rincian TRX terkait, dan seluruh transaksi pada periode terkunci.
 */

const AUTO_LOCK_PREFIX = '[AUTO-LOCK] ';

function parseDateSafe_(val) {
  if (!val) return null;
  if (val instanceof Date && !isNaN(val.getTime())) return val;
  const str = String(val).trim();
  if (!str) return null;
  const d = new Date(str);
  return isNaN(d.getTime()) ? null : d;
}

function stripTime_(d) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

/**
 * Menggabungkan nomor baris berurutan menjadi interval [startRow, endRow].
 */
function mergeRowIntervals_(rows) {
  if (!rows || rows.length === 0) return [];
  const sorted = Array.from(new Set(rows)).sort((a, b) => a - b);
  const intervals = [];
  let start = sorted[0];
  let end = sorted[0];
  for (let i = 1; i < sorted.length; i++) {
    if (sorted[i] === end + 1) {
      end = sorted[i];
    } else {
      intervals.push([start, end]);
      start = sorted[i];
      end = sorted[i];
    }
  }
  intervals.push([start, end]);
  return intervals;
}

function applyMergedRowProtections_(sheet, lockRows, tag) {
  const fullDesc = AUTO_LOCK_PREFIX + tag;
  const existing = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE);
  for (const p of existing) {
    if (p.getDescription() === fullDesc) {
      p.remove();
    }
  }

  const intervals = mergeRowIntervals_(lockRows);
  const maxCols = sheet.getMaxColumns();
  const owner = sheet.getParent().getOwner();
  const ownerEmail = owner ? owner.getEmail() : '';

  for (const [startRow, endRow] of intervals) {
    const numRows = endRow - startRow + 1;
    const range = sheet.getRange(startRow, 1, numRows, maxCols);
    const prot = range.protect().setDescription(fullDesc);
    prot.setWarningOnly(false);
    const editors = prot.getEditors();
    if (editors.length > 0) {
      prot.removeEditors(editors);
    }
    if (ownerEmail) {
      prot.addEditor(ownerEmail);
    }
  }
}

/**
 * Menyinkronkan semua kunci proteksi pada TRX, Rincian TRX, dan Jurnal Memorial
 * berdasarkan Status Persetujuan = Disetujui dan Periode Terkunci s.d.
 */
function syncAllLocks(ss, cfg) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const c = cfg || getConfig(spreadsheet);
  const lockDateRaw = getPengaturanValue(spreadsheet, 'Periode Terkunci s.d. (Tanggal)', c)
    || getPengaturanValue(spreadsheet, 'Periode Terkunci s.d.', c);
  const lockDate = parseDateSafe_(lockDateRaw);
  const lockDay = lockDate ? stripTime_(lockDate) : null;
  const approvedLabel = String(getSetting(c, 'STATUS_DISETUJUI', 'Disetujui')).trim();

  // 1. TRX
  const trxSheet = getSheetByKey(spreadsheet, 'TRX', c);
  const trxMap = getHeaderMap(trxSheet);
  const trxLast = trxSheet.getLastRow();
  const lockedTrxIds = new Set();
  const trxLockRows = [];

  if (trxLast >= 2) {
    const idCol = getColIndex(trxSheet, 'TRX', 'ID_TRX', c, trxMap);
    const tglCol = getColIndex(trxSheet, 'TRX', 'TANGGAL', c, trxMap);
    const stCol = getColIndex(trxSheet, 'TRX', 'STATUS_PERSETUJUAN', c, trxMap);
    const data = trxSheet.getRange(2, 1, trxLast - 1, trxSheet.getLastColumn()).getValues();
    for (let i = 0; i < data.length; i++) {
      const rowNum = i + 2;
      const trxId = String(data[i][idCol - 1] || '').trim();
      const status = String(data[i][stCol - 1] || '').trim();
      const dt = parseDateSafe_(data[i][tglCol - 1]);
      const isApproved = status === approvedLabel;
      const isLockedPeriod = Boolean(lockDay && dt && stripTime_(dt) <= lockDay);
      if (isApproved || isLockedPeriod) {
        trxLockRows.push(rowNum);
        if (trxId) lockedTrxIds.add(trxId);
      }
    }
  }
  applyMergedRowProtections_(trxSheet, trxLockRows, 'TRX');

  // 2. Rincian TRX (baris milik TRX yang Disetujui atau di periode terkunci)
  const rinSheet = getSheetByKey(spreadsheet, 'RINCIAN_TRX', c);
  const rinMap = getHeaderMap(rinSheet);
  const rinLast = rinSheet.getLastRow();
  const rinLockRows = [];
  if (rinLast >= 2 && lockedTrxIds.size > 0) {
    const rinTrxCol = getColIndex(rinSheet, 'RINCIAN_TRX', 'ID_TRX', c, rinMap);
    const ids = rinSheet.getRange(2, rinTrxCol, rinLast - 1, 1).getDisplayValues();
    for (let i = 0; i < ids.length; i++) {
      if (lockedTrxIds.has(String(ids[i][0] || '').trim())) {
        rinLockRows.push(i + 2);
      }
    }
  }
  applyMergedRowProtections_(rinSheet, rinLockRows, 'RINCIAN_TRX');

  // 3. Jurnal Memorial (periode terkunci)
  const jmSheet = getSheetByKey(spreadsheet, 'JURNAL_MEMORIAL', c);
  const jmMap = getHeaderMap(jmSheet);
  const jmLast = jmSheet.getLastRow();
  const jmLockRows = [];
  if (jmLast >= 2 && lockDay) {
    const jmTglCol = getColIndex(jmSheet, 'JURNAL_MEMORIAL', 'TANGGAL', c, jmMap);
    const dates = jmSheet.getRange(2, jmTglCol, jmLast - 1, 1).getValues();
    for (let i = 0; i < dates.length; i++) {
      const dt = parseDateSafe_(dates[i][0]);
      if (dt && stripTime_(dt) <= lockDay) {
        jmLockRows.push(i + 2);
      }
    }
  }
  applyMergedRowProtections_(jmSheet, jmLockRows, 'JURNAL_MEMORIAL');
}

/**
 * Memasang validasi data pada kolom Tanggal di TRX dan Jurnal Memorial
 * agar menolak tanggal <= Periode Terkunci s.d.
 */
function updateDateLockValidation(ss, lockDate, cfg) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const c = cfg || getConfig(spreadsheet);
  if (!lockDate) return;
  const minAllowed = stripTime_(lockDate);

  const rule = SpreadsheetApp.newDataValidation()
    .requireDateAfter(minAllowed)
    .setAllowInvalid(false)
    .setHelpText('Tanggal transaksi harus setelah Periode Terkunci s.d. (' + Utilities.formatDate(minAllowed, 'Asia/Jakarta', 'yyyy-MM-dd') + ').')
    .build();

  const targets = [
    { sheetKey: 'TRX', headerKey: 'TANGGAL' },
    { sheetKey: 'JURNAL_MEMORIAL', headerKey: 'TANGGAL' },
  ];

  for (const t of targets) {
    const sheet = getSheetByKey(spreadsheet, t.sheetKey, c);
    const col = getColIndex(sheet, t.sheetKey, t.headerKey, c);
    const maxRows = Math.max(sheet.getMaxRows() - 1, 1);
    sheet.getRange(2, col, maxRows, 1).setDataValidation(rule);
  }
}

function sinkronkanSemuaKunci() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    const cfg = getConfig(ss);
    syncAllLocks(ss, cfg);
    logChange({
      ss: ss,
      cfg: cfg,
      sheetName: 'TRX / Rincian TRX / Jurnal Memorial',
      rangeA1: 'Semua baris terkunci',
      rowId: '',
      oldValue: '',
      newValue: 'Sinkronisasi kunci selesai',
      jenis: 'Script',
    });
    ss.toast('Kunci proteksi rentang gabungan berhasil disinkronkan.', 'Managemen Keuangan', 5);
  } catch (err) {
    logError('kunci.sinkronkanSemuaKunci', err, '', ss);
    SpreadsheetApp.getUi().alert('Gagal menyinkronkan kunci: ' + err.message);
  }
}
