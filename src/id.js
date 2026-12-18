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
