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
