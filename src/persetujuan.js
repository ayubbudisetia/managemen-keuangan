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
