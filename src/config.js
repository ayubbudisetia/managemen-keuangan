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
