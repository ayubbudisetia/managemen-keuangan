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
