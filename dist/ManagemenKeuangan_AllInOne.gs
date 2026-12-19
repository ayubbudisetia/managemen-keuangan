/**
 * Managemen Keuangan — Bundel 1 File (All-in-One) untuk pemasangan manual
 * melalui Extensions -> Apps Script apabila clasp / localhost tidak dapat digunakan.
 * Sumber modular tetap berada di folder src/ pada repo GitHub.
 */

// =============================================================================
// MODULE: src/config.js
// =============================================================================
/**
 * @fileoverview Pembacaan konfigurasi dinamis dari sheet tersembunyi "_Config"
 * dan pencarian kolom berbasis nama header (bukan huruf kolom).
 */

const CONFIG_BOOTSTRAP_SHEET = '_Config';
let _cachedConfig = null;

function clearConfigCache() {
  _cachedConfig = null;
}

/**
 * Membaca seluruh tabel konfigurasi dari sheet _Config:
 * - A:C -> settings (Kunci, Nilai)
 * - E:G -> sheets (Key Sheet, Nama Sheet)
 * - I:K -> lists (Kategori, Nilai)
 * - M:O -> headers (Sheet Key, Header Key, Nama Header)
 */
function getConfig(ss) {
  if (_cachedConfig) return _cachedConfig;
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const cfgSheet = spreadsheet.getSheetByName(CONFIG_BOOTSTRAP_SHEET);
  if (!cfgSheet) {
    throw new Error('Sheet _Config tidak ditemukan.');
  }

  const lastRow = cfgSheet.getLastRow();
  const cfg = {
    settings: {},
    sheets: {},
    lists: {},
    headers: {},
    sheetKeyByName: {},
  };

  if (lastRow < 2) {
    _cachedConfig = cfg;
    return cfg;
  }

  const values = cfgSheet.getRange(2, 1, lastRow - 1, 15).getValues();
  for (let i = 0; i < values.length; i++) {
    const row = values[i];

    // Section A: Settings (A:B)
    const setKey = String(row[0] || '').trim();
    if (setKey) {
      cfg.settings[setKey] = row[1];
    }

    // Section B: Sheet names (E:F -> index 4,5)
    const shKey = String(row[4] || '').trim();
    const shName = String(row[5] || '').trim();
    if (shKey && shName) {
      cfg.sheets[shKey] = shName;
      cfg.sheetKeyByName[shName] = shKey;
    }

    // Section C: Status / dropdown lists (I:J -> index 8,9)
    const listCat = String(row[8] || '').trim();
    const listVal = String(row[9] || '').trim();
    if (listCat && listVal) {
      if (!cfg.lists[listCat]) cfg.lists[listCat] = [];
      cfg.lists[listCat].push(listVal);
    }

    // Section D: Header mappings (M:O -> index 12,13,14)
    const hSheetKey = String(row[12] || '').trim();
    const hKey = String(row[13] || '').trim();
    const hName = String(row[14] || '').trim();
    if (hSheetKey && hKey && hName) {
      if (!cfg.headers[hSheetKey]) cfg.headers[hSheetKey] = {};
      cfg.headers[hSheetKey][hKey] = hName;
    }
  }

  _cachedConfig = cfg;
  return cfg;
}

function getSetting(cfg, key, fallback) {
  if (cfg && cfg.settings && Object.prototype.hasOwnProperty.call(cfg.settings, key)) {
    const val = cfg.settings[key];
    return val !== '' && val !== null && val !== undefined ? val : fallback;
  }
  return fallback;
}

function getList(cfg, category) {
  return (cfg && cfg.lists && cfg.lists[category]) ? cfg.lists[category] : [];
}

function getSheetByKey(ss, sheetKey, cfg) {
  const c = cfg || getConfig(ss);
  const sheetName = c.sheets[sheetKey];
  if (!sheetName) {
    throw new Error('Key sheet tidak ada di _Config: ' + sheetKey);
  }
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error('Sheet "' + sheetName + '" tidak ditemukan.');
  }
  return sheet;
}

function getHeaderName(cfg, sheetKey, headerKey) {
  const map = cfg.headers[sheetKey];
  if (!map || !map[headerKey]) {
    throw new Error('Header key tidak ada di _Config: ' + sheetKey + '.' + headerKey);
  }
  return map[headerKey];
}

/**
 * Mengembalikan peta { namaHeaderNormalized: colIndex1Based } dari baris 1.
 */
function getHeaderMap(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol < 1) return {};
  const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  const map = {};
  for (let c = 0; c < headers.length; c++) {
    const norm = normalizeHeader_(headers[c]);
    if (norm && !(norm in map)) {
      map[norm] = c + 1;
    }
  }
  return map;
}

function getColIndex(sheet, sheetKey, headerKey, cfg, headerMap) {
  const c = cfg || getConfig(sheet.getParent());
  const expectedName = getHeaderName(c, sheetKey, headerKey);
  const map = headerMap || getHeaderMap(sheet);
  const idx = map[normalizeHeader_(expectedName)];
  if (!idx) {
    throw new Error(
      'Kolom "' + expectedName + '" (' + sheetKey + '.' + headerKey + ') tidak ditemukan di sheet "' + sheet.getName() + '".'
    );
  }
  return idx;
}

function getColIndexOptional(sheet, sheetKey, headerKey, cfg, headerMap) {
  try {
    return getColIndex(sheet, sheetKey, headerKey, cfg, headerMap);
  } catch (e) {
    return 0;
  }
}

function normalizeHeader_(val) {
  return String(val || '').replace(/\s+/g, ' ').trim().toLowerCase();
}

/**
 * Membaca nilai parameter dari sheet Pengaturan berdasarkan label di kolom A.
 */
function getPengaturanValue(ss, label, cfg) {
  const sheet = getSheetByKey(ss, 'PENGATURAN', cfg);
  const lastRow = sheet.getLastRow();
  if (lastRow < 1) return '';
  const data = sheet.getRange(1, 1, lastRow, 2).getValues();
  const target = normalizeHeader_(label);
  for (let i = 0; i < data.length; i++) {
    if (normalizeHeader_(data[i][0]) === target) {
      return data[i][1];
    }
  }
  return '';
}

function setPengaturanValue(ss, label, value, cfg) {
  const sheet = getSheetByKey(ss, 'PENGATURAN', cfg);
  const lastRow = sheet.getLastRow();
  const target = normalizeHeader_(label);
  const data = lastRow > 0 ? sheet.getRange(1, 1, lastRow, 2).getValues() : [];
  for (let i = 0; i < data.length; i++) {
    if (normalizeHeader_(data[i][0]) === target) {
      sheet.getRange(i + 1, 2).setValue(value);
      return true;
    }
  }
  return false;
}

function setConfigSetting(ss, key, value) {
  const cfgSheet = ss.getSheetByName(CONFIG_BOOTSTRAP_SHEET);
  if (!cfgSheet) return false;
  const lastRow = cfgSheet.getLastRow();
  const data = lastRow >= 2 ? cfgSheet.getRange(2, 1, lastRow - 1, 2).getValues() : [];
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0] || '').trim() === key) {
      cfgSheet.getRange(i + 2, 2).setValue(value);
      clearConfigCache();
      return true;
    }
  }
  cfgSheet.getRange(lastRow + 1, 1, 1, 2).setValues([[key, value]]);
  clearConfigCache();
  return true;
}

// =============================================================================
// MODULE: src/log.js
// =============================================================================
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

// =============================================================================
// MODULE: src/id.js
// =============================================================================
/**
 * @fileoverview Generator ID otomatis (nilai tetap, LockService + cek keunikan).
 * - Kode TRX         = "TRX" + 7 karakter acak
 * - Kode Item        = "KI"  + 15 karakter acak
 * - ID Jurnal        = "JM"  + 7 karakter acak
 * - Kode Aset        = "AST" + 7 karakter acak
 */

const ID_CHARSET = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789';

function generateRandomCode_(prefix, length) {
  let out = prefix;
  for (let i = 0; i < length; i++) {
    out += ID_CHARSET.charAt(Math.floor(Math.random() * ID_CHARSET.length));
  }
  return out;
}

function collectExistingIds_(sheet, colIndex) {
  const lastRow = sheet.getLastRow();
  const set = new Set();
  if (lastRow < 2) return set;
  const vals = sheet.getRange(2, colIndex, lastRow - 1, 1).getDisplayValues();
  for (let i = 0; i < vals.length; i++) {
    const v = String(vals[i][0] || '').trim();
    if (v) set.add(v);
  }
  return set;
}

function generateUniqueId_(existingSet, prefix, length) {
  let candidate = '';
  let attempts = 0;
  do {
    candidate = generateRandomCode_(prefix, length);
    attempts++;
    if (attempts > 1000) {
      throw new Error('Gagal menghasilkan ID unik setelah 1000 percobaan untuk prefix ' + prefix);
    }
  } while (existingSet.has(candidate));
  existingSet.add(candidate);
  return candidate;
}

/**
 * Mengisi ID otomatis untuk satu baris jika kolom pemicu terisi dan kolom ID masih kosong.
 * Mengembalikan ID baru jika dibuat, atau null jika tidak ada perubahan.
 */
function ensureRowId_(ss, sheet, sheetKey, row, idHeaderKey, triggerHeaderKey, prefixSettingKey, lenSettingKey, defaultPrefix, defaultLen, cfg) {
  if (row < 2) return null;
  const c = cfg || getConfig(ss);
  const headerMap = getHeaderMap(sheet);
  const idCol = getColIndex(sheet, sheetKey, idHeaderKey, c, headerMap);
  const triggerCol = getColIndex(sheet, sheetKey, triggerHeaderKey, c, headerMap);

  const lock = LockService.getDocumentLock();
  lock.waitLock(15000);
  try {
    const currentId = String(sheet.getRange(row, idCol).getDisplayValue() || '').trim();
    const triggerVal = sheet.getRange(row, triggerCol).getValue();
    if (currentId !== '' || triggerVal === '' || triggerVal === null) {
      return null;
    }

    const prefix = String(getSetting(c, prefixSettingKey, defaultPrefix));
    const len = Number(getSetting(c, lenSettingKey, defaultLen));
    const existingSet = collectExistingIds_(sheet, idCol);
    const newId = generateUniqueId_(existingSet, prefix, len);

    const idCell = sheet.getRange(row, idCol);
    idCell.setValue(newId);

    logChange({
      ss: ss,
      cfg: c,
      sheetName: sheet.getName(),
      rangeA1: idCell.getA1Notation(),
      rowId: newId,
      oldValue: '',
      newValue: newId,
      jenis: 'Script',
    });

    return newId;
  } finally {
    lock.releaseLock();
  }
}

function handleIdOnEdit_(ss, sheet, sheetKey, row, cfg) {
  if (sheetKey === 'TRX') {
    const newId = ensureRowId_(ss, sheet, 'TRX', row, 'ID_TRX', 'TANGGAL', 'ID_TRX_PREFIX', 'ID_TRX_LEN', 'TRX', 7, cfg);
    if (newId) {
      ensureSubmitterAndStatus_(ss, sheet, row, cfg);
      ensureTrxDriveFolder_(ss, sheet, row, newId, cfg);
    }
    return newId;
  }
  if (sheetKey === 'RINCIAN_TRX') {
    return ensureRowId_(ss, sheet, 'RINCIAN_TRX', row, 'KODE_ITEM', 'ID_TRX', 'ID_ITEM_PREFIX', 'ID_ITEM_LEN', 'KI', 15, cfg);
  }
  if (sheetKey === 'JURNAL_MEMORIAL') {
    return ensureRowId_(ss, sheet, 'JURNAL_MEMORIAL', row, 'ID_JURNAL', 'TANGGAL', 'ID_JURNAL_PREFIX', 'ID_JURNAL_LEN', 'JM', 7, cfg);
  }
  if (sheetKey === 'ASET') {
    return ensureRowId_(ss, sheet, 'ASET', row, 'KODE_ASET', 'KODE_ITEM', 'ID_ASET_PREFIX', 'ID_ASET_LEN', 'AST', 7, cfg);
  }
  return null;
}

/**
 * Menu cadangan: mengisi semua ID yang masih kosong pada TRX, Rincian TRX,
 * Jurnal Memorial, dan Aset (termasuk membuat Folder Drive TRX jika belum ada).
 */
function isiIdYangKosong() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    const cfg = getConfig(ss);
    let totalFilled = 0;

    const specs = [
      { sheetKey: 'TRX', idKey: 'ID_TRX', trigKey: 'TANGGAL', pKey: 'ID_TRX_PREFIX', lKey: 'ID_TRX_LEN', defP: 'TRX', defL: 7 },
      { sheetKey: 'RINCIAN_TRX', idKey: 'KODE_ITEM', trigKey: 'ID_TRX', pKey: 'ID_ITEM_PREFIX', lKey: 'ID_ITEM_LEN', defP: 'KI', defL: 15 },
      { sheetKey: 'JURNAL_MEMORIAL', idKey: 'ID_JURNAL', trigKey: 'TANGGAL', pKey: 'ID_JURNAL_PREFIX', lKey: 'ID_JURNAL_LEN', defP: 'JM', defL: 7 },
      { sheetKey: 'ASET', idKey: 'KODE_ASET', trigKey: 'KODE_ITEM', pKey: 'ID_ASET_PREFIX', lKey: 'ID_ASET_LEN', defP: 'AST', defL: 7 },
    ];

    const lock = LockService.getDocumentLock();
    lock.waitLock(25000);
    try {
      for (const spec of specs) {
        const sheet = getSheetByKey(ss, spec.sheetKey, cfg);
        const lastRow = sheet.getLastRow();
        if (lastRow < 2) continue;

        const map = getHeaderMap(sheet);
        const idCol = getColIndex(sheet, spec.sheetKey, spec.idKey, cfg, map);
        const trigCol = getColIndex(sheet, spec.sheetKey, spec.trigKey, cfg, map);
        const prefix = String(getSetting(cfg, spec.pKey, spec.defP));
        const len = Number(getSetting(cfg, spec.lKey, spec.defL));

        const existingSet = collectExistingIds_(sheet, idCol);
        const idRange = sheet.getRange(2, idCol, lastRow - 1, 1);
        const idVals = idRange.getValues();
        const trigVals = sheet.getRange(2, trigCol, lastRow - 1, 1).getValues();
        let changed = false;

        for (let i = 0; i < idVals.length; i++) {
          const curId = String(idVals[i][0] || '').trim();
          const trig = trigVals[i][0];
          if (curId === '' && trig !== '' && trig !== null) {
            const newId = generateUniqueId_(existingSet, prefix, len);
            idVals[i][0] = newId;
            changed = true;
            totalFilled++;
            logChange({
              ss: ss,
              cfg: cfg,
              sheetName: sheet.getName(),
              rangeA1: sheet.getRange(i + 2, idCol).getA1Notation(),
              rowId: newId,
              oldValue: '',
              newValue: newId,
              jenis: 'Script',
            });
          }
        }
        if (changed) {
          idRange.setValues(idVals);
        }

        // Khusus TRX: pastikan Diajukan Oleh & Folder Drive juga terisi
        if (spec.sheetKey === 'TRX') {
          for (let i = 0; i < idVals.length; i++) {
            const trxId = String(idVals[i][0] || '').trim();
            if (trxId) {
              ensureSubmitterAndStatus_(ss, sheet, i + 2, cfg);
              ensureTrxDriveFolder_(ss, sheet, i + 2, trxId, cfg);
            }
          }
        }
      }
    } finally {
      lock.releaseLock();
    }

    ss.toast('Selesai mengisi ID yang kosong: ' + totalFilled + ' ID dibuat.', 'Managemen Keuangan', 5);
  } catch (err) {
    logError('id.isiIdYangKosong', err, '', ss);
    SpreadsheetApp.getUi().alert('Gagal mengisi ID: ' + err.message);
  }
}

// =============================================================================
// MODULE: src/folder.js
// =============================================================================
/**
 * @fileoverview Pembuatan folder Drive per transaksi TRX di dalam folder induk dari _Config.
 */

function ensureTrxDriveFolder_(ss, trxSheet, row, trxId, cfg) {
  try {
    if (!trxId || row < 2) return '';
    const c = cfg || getConfig(ss);
    const headerMap = getHeaderMap(trxSheet);
    const folderCol = getColIndex(trxSheet, 'TRX', 'FOLDER_DRIVE', c, headerMap);
    const cell = trxSheet.getRange(row, folderCol);
    const currentUrl = String(cell.getDisplayValue() || '').trim();
    if (currentUrl) return currentUrl;

    const parentId = String(getSetting(c, 'DRIVE_PARENT_FOLDER_ID', '')).trim();
    if (!parentId) return '';

    const parentFolder = DriveApp.getFolderById(parentId);
    const existing = parentFolder.getFoldersByName(trxId);
    const folder = existing.hasNext() ? existing.next() : parentFolder.createFolder(trxId);
    const url = folder.getUrl();

    cell.setValue(url);
    logChange({
      ss: ss,
      cfg: c,
      sheetName: trxSheet.getName(),
      rangeA1: cell.getA1Notation(),
      rowId: trxId,
      oldValue: '',
      newValue: url,
      jenis: 'Script',
    });
    return url;
  } catch (err) {
    logError('folder.ensureTrxDriveFolder_', err, 'trxId=' + trxId + ', row=' + row, ss);
    return '';
  }
}

// =============================================================================
// MODULE: src/persetujuan.js
// =============================================================================
/**
 * @fileoverview Alur persetujuan TRX, pemisahan tugas pengaju vs penyetuju,
 * dan penguncian otomatis baris yang sudah Disetujui.
 */

function ensureSubmitterAndStatus_(ss, trxSheet, row, cfg) {
  if (row < 2) return;
  const c = cfg || getConfig(ss);
  const map = getHeaderMap(trxSheet);
  const submitterCol = getColIndex(trxSheet, 'TRX', 'DIAJUKAN_OLEH', c, map);
  const statusCol = getColIndex(trxSheet, 'TRX', 'STATUS_PERSETUJUAN', c, map);
  const idCol = getColIndex(trxSheet, 'TRX', 'ID_TRX', c, map);
  const trxId = String(trxSheet.getRange(row, idCol).getDisplayValue() || '').trim();

  const subCell = trxSheet.getRange(row, submitterCol);
  if (!String(subCell.getDisplayValue() || '').trim()) {
    const email = getActorEmail_();
    subCell.setValue(email);
    logChange({
      ss: ss,
      cfg: c,
      sheetName: trxSheet.getName(),
      rangeA1: subCell.getA1Notation(),
      rowId: trxId,
      oldValue: '',
      newValue: email,
      jenis: 'Script',
    });
  }

  const statusCell = trxSheet.getRange(row, statusCol);
  if (!String(statusCell.getDisplayValue() || '').trim()) {
    const statuses = getList(c, 'STATUS_PERSETUJUAN');
    const draftStatus = statuses[0] || 'Draft';
    statusCell.setValue(draftStatus);
  }
}

/**
 * Menangani perubahan Status Persetujuan di sheet TRX.
 * Menolak persetujuan jika penyetuju sama dengan pengaju.
 */
function handleApprovalEdit_(ss, trxSheet, row, col, oldValue, newValue, cfg) {
  const c = cfg || getConfig(ss);
  const map = getHeaderMap(trxSheet);
  const statusCol = getColIndex(trxSheet, 'TRX', 'STATUS_PERSETUJUAN', c, map);
  if (col !== statusCol || row < 2) return false;

  const approvedLabel = String(getSetting(c, 'STATUS_DISETUJUI', 'Disetujui')).trim();
  if (String(newValue || '').trim() !== approvedLabel) {
    return true;
  }

  const idCol = getColIndex(trxSheet, 'TRX', 'ID_TRX', c, map);
  const subCol = getColIndex(trxSheet, 'TRX', 'DIAJUKAN_OLEH', c, map);
  const appByCol = getColIndex(trxSheet, 'TRX', 'DISETUJUI_OLEH', c, map);
  const appDateCol = getColIndex(trxSheet, 'TRX', 'TANGGAL_PERSETUJUAN', c, map);

  const trxId = String(trxSheet.getRange(row, idCol).getDisplayValue() || '').trim();
  const submitter = String(trxSheet.getRange(row, subCol).getDisplayValue() || '').trim().toLowerCase();
  const approver = getActorEmail_().trim().toLowerCase();

  if (!approver || approver === 'tidak diketahui' || (submitter && approver === submitter)) {
    // Tolak persetujuan sendiri / akun tidak teridentifikasi
    const revertVal = oldValue || 'Menunggu';
    trxSheet.getRange(row, statusCol).setValue(revertVal);
    logChange({
      ss: ss,
      cfg: c,
      sheetName: trxSheet.getName(),
      rangeA1: trxSheet.getRange(row, statusCol).getA1Notation(),
      rowId: trxId,
      oldValue: newValue,
      newValue: revertVal + ' (DITOLAK: penyetuju = pengaju)',
      jenis: 'Script',
    });
    ss.toast(
      'Persetujuan ditolak: penyetuju tidak boleh sama dengan pengaju (' + (submitter || '-') + ').',
      'Persetujuan Ditolak',
      8
    );
    return true;
  }

  const nowStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
  trxSheet.getRange(row, appByCol).setValue(approver);
  trxSheet.getRange(row, appDateCol).setValue(nowStr);

  logChange({
    ss: ss,
    cfg: c,
    sheetName: trxSheet.getName(),
    rangeA1: trxSheet.getRange(row, appByCol).getA1Notation() + ':' + trxSheet.getRange(row, appDateCol).getA1Notation(),
    rowId: trxId,
    oldValue: '',
    newValue: approver + ' @ ' + nowStr,
    jenis: 'Script',
  });

  // Kunci baris TRX & Rincian TRX terkait menggunakan rentang gabungan
  syncAllLocks(ss, c);
  return true;
}

// =============================================================================
// MODULE: src/kunci.js
// =============================================================================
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

// =============================================================================
// MODULE: src/form.js
// =============================================================================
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
      const nmCol = getColIndex(rekSheet, 'DAFTAR_REKENING', 'NAMA_BANK', cfg, map);
      const rows = rekSheet.getRange(2, 1, rekLast - 1, rekSheet.getLastColumn()).getDisplayValues();
      for (const r of rows) {
        if (r[nmCol - 1]) rekChoices.push(r[nmCol - 1]);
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

// =============================================================================
// MODULE: src/tutup_buku.js
// =============================================================================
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

// =============================================================================
// MODULE: src/migrasi.js
// =============================================================================
/**
 * @fileoverview Migrasi struktur bertahap (mis. v1 -> v2) yang idempoten dan aman dijalankan ulang.
 * Dipanggil dari menu "Perbarui Struktur".
 */

const LATEST_TEMPLATE_VERSION = '1.0.0';

const MIGRATIONS = [
  {
    version: '1.0.0',
    description: 'Inisialisasi dasar struktur v1.0.0',
    up: function (ss, cfg) {
      ensureConfiguredHeadersExist_(ss, cfg);
    },
  },
  // Contoh migrasi berikutnya:
  // {
  //   version: '1.1.0',
  //   description: 'Contoh penambahan kolom baru tanpa merusak data lama',
  //   up: function (ss, cfg) { ... },
  // },
];

function compareSemver_(a, b) {
  const pa = String(a || '0.0.0').split('.').map(Number);
  const pb = String(b || '0.0.0').split('.').map(Number);
  for (let i = 0; i < 3; i++) {
    const na = pa[i] || 0;
    const nb = pb[i] || 0;
    if (na > nb) return 1;
    if (na < nb) return -1;
  }
  return 0;
}

/**
 * Memastikan setiap kolom yang didefinisikan di _Config bagian Header Map
 * tersedia pada baris 1 sheet terkait (menambahkan kolom baru di ujung kanan jika belum ada).
 */
function ensureConfiguredHeadersExist_(ss, cfg) {
  let added = 0;
  for (const sheetKey in cfg.headers) {
    if (!Object.prototype.hasOwnProperty.call(cfg.headers, sheetKey)) continue;
    const sheetName = cfg.sheets[sheetKey];
    if (!sheetName) continue;
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) continue;

    const map = getHeaderMap(sheet);
    const headerObj = cfg.headers[sheetKey];
    for (const hKey in headerObj) {
      if (!Object.prototype.hasOwnProperty.call(headerObj, hKey)) continue;
      const expected = headerObj[hKey];
      if (!map[normalizeHeader_(expected)]) {
        const nextCol = sheet.getLastColumn() + 1;
        sheet.getRange(1, nextCol).setValue(expected);
        map[normalizeHeader_(expected)] = nextCol;
        added++;
      }
    }
  }
  return added;
}

function perbaruiStruktur() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  try {
    clearConfigCache();
    const cfg = getConfig(ss);
    const currentVer = String(getPengaturanValue(ss, 'Versi Template', cfg) || '1.0.0').trim();
    const applied = [];

    for (const mig of MIGRATIONS) {
      if (compareSemver_(mig.version, currentVer) >= 0) {
        mig.up(ss, cfg);
        applied.push(mig.version);
      }
    }

    setPengaturanValue(ss, 'Versi Template', LATEST_TEMPLATE_VERSION, cfg);
    setConfigSetting(ss, 'TEMPLATE_VERSION', LATEST_TEMPLATE_VERSION);

    logChange({
      ss: ss,
      cfg: cfg,
      sheetName: 'Pengaturan',
      rangeA1: 'Versi Template',
      rowId: LATEST_TEMPLATE_VERSION,
      oldValue: currentVer,
      newValue: LATEST_TEMPLATE_VERSION + ' (migrasi: ' + applied.join(', ') + ')',
      jenis: 'Script',
    });

    ui.alert(
      'Pembaruan struktur selesai.\n' +
      'Versi sebelumnya: ' + currentVer + '\n' +
      'Versi saat ini: ' + LATEST_TEMPLATE_VERSION
    );
  } catch (err) {
    logError('migrasi.perbaruiStruktur', err, '', ss);
    ui.alert('Gagal memperbarui struktur: ' + err.message);
  }
}

// =============================================================================
// MODULE: src/menu.js
// =============================================================================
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
