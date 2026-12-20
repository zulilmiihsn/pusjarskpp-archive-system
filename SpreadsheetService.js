'use strict';

// Konstanta layout sheet Detail & Rekap didefinisikan di ConfigConstants.js.
// Helper publik lintas-modul (sanitizeCellValue_, openSpreadsheetById_, refreshArchiveRekap_)
// dipertahankan pada namespace global Apps Script untuk kompatibilitas penuh.

function sanitizeCellValue_(value) {
  if (value === null || value === undefined) return '';
  const str = String(value);
  if (/^[=+\-@]/.test(str)) return "'" + str;
  return str;
}

// Memo handle Spreadsheet per-eksekusi. openById adalah RPC penuh; state modul GAS
// direset antar-eksekusi sehingga memo per-id aman dan tidak basi lintas-request.
const _ssHandleCache_ = {};
function openSpreadsheetById_(id) {
  const key = String(id);
  let ss = _ssHandleCache_[key];
  if (!ss) {
    ss = SpreadsheetApp.openById(id);
    _ssHandleCache_[key] = ss;
  }
  return ss;
}

// Rekap dapat dibangun ulang dari detail. Kegagalannya tidak membatalkan perubahan detail.
function refreshArchiveRekap_(activity, subActivity, metadata) {
  try {
    const result = SpreadsheetService.updateRekapSummary(activity, subActivity, metadata);
    if (!result) throw new Error('Lembar rekap tidak ditemukan.');
    SpreadsheetApp.flush();
    return { result: result, warning: '' };
  } catch (error) {
    console.warn('Pembaruan rekap tertunda: ' + error.message);
    return { result: null, warning: 'Perubahan sudah tersimpan. Rekap belum diperbarui. Jalankan sinkronisasi ulang.' };
  }
}

/**
 * Facade utama layanan Google Sheets (detail arsip, rekap, nomor global, cleanup).
 * Mendelegasikan seluruh operasi ke modul Spreadsheet*Service.js yang terpisah.
 */
const SpreadsheetService = {
  getNextItemNumber: function (activity, subActivity) {
    return SpreadsheetArchiveWriteImpl_.getNextItemNumber.apply(this, arguments);
  },

  appendArchiveRow: function (activity, subActivity, metadata) {
    return SpreadsheetArchiveWriteImpl_.appendArchiveRow.apply(this, arguments);
  },

  appendArchiveRowsBulk: function (activity, subActivity, metadataList) {
    return SpreadsheetArchiveWriteImpl_.appendArchiveRowsBulk.apply(this, arguments);
  },

  getArchiveRow: function (activity, subActivity, rowIndex) {
    return SpreadsheetQueryImpl_.getArchiveRow.apply(this, arguments);
  },

  getArchiveRowByFileId: function (activity, subActivity, fileId, fallbackRowIndex) {
    return SpreadsheetQueryImpl_.getArchiveRowByFileId.apply(this, arguments);
  },

  updateArchiveRow: function (activity, subActivity, rowIndex, metadata) {
    return SpreadsheetArchiveWriteImpl_.updateArchiveRow.apply(this, arguments);
  },

  ensureSubActivitySheet: function (activity, subActivity) {
    return SpreadsheetArchiveWriteImpl_.ensureSubActivitySheet.apply(this, arguments);
  },

  getDetailMetadataDefaults: function (activity, subActivity, forceCalculate) {
    return SpreadsheetQueryImpl_.getDetailMetadataDefaults.apply(this, arguments);
  },

  listExistingItemNumbers: function (activity, subActivity) {
    return SpreadsheetQueryImpl_.listExistingItemNumbers.apply(this, arguments);
  },

  listExistingArchiveRows: function (activity, subActivity) {
    return SpreadsheetQueryImpl_.listExistingArchiveRows.apply(this, arguments);
  },

  appendRekapRowIfPresent: function (activity, subActivity) {
    return SpreadsheetRekapImpl_.appendRekapRowIfPresent.apply(this, arguments);
  },

  updateRekapSummary: function (activity, subActivity, metadata) {
    return SpreadsheetRekapImpl_.updateRekapSummary.apply(this, arguments);
  },

  deleteArchiveRowAndReorder: function (activity, subActivity, rowNumber, fileId) {
    return SpreadsheetArchiveWriteImpl_.deleteArchiveRowAndReorder.apply(this, arguments);
  },

  updateRekapSubActivityIdentity: function (activity, previousSubActivity, nextSubActivity) {
    return SpreadsheetRekapSyncImpl_.updateRekapSubActivityIdentity.apply(this, arguments);
  },

  reconcileRekapSubActivities: function (activity, subActivities) {
    return SpreadsheetRekapSyncImpl_.reconcileRekapSubActivities.apply(this, arguments);
  },

  planGlobalArchiveNumbers: function (year) {
    return SpreadsheetGlobalNumberImpl_.planGlobalArchiveNumbers.apply(this, arguments);
  },

  reconcileGlobalArchiveNumbers: function (year, options) {
    return SpreadsheetGlobalNumberImpl_.reconcileGlobalArchiveNumbers.apply(this, arguments);
  },

  markRekapSubActivityInactive: function (activity, subActivity, reason) {
    return SpreadsheetRekapSyncImpl_.markRekapSubActivityInactive.apply(this, arguments);
  },

  clearRekapSubActivityInactiveMark: function (activity, subActivity) {
    return SpreadsheetRekapSyncImpl_.clearRekapSubActivityInactiveMark.apply(this, arguments);
  },

  updateArchiveDocumentLink: function (activity, subActivity, categoryName, file) {
    return SpreadsheetRekapSyncImpl_.updateArchiveDocumentLink.apply(this, arguments);
  },

  clearArchiveDocumentLink: function (activity, subActivity, categoryName) {
    return SpreadsheetRekapSyncImpl_.clearArchiveDocumentLink.apply(this, arguments);
  },

  updateRekapDocumentMetadata: function (activity, subActivity, metadata, locks) {
    return SpreadsheetRekapImpl_.updateRekapDocumentMetadata.apply(this, arguments);
  },

  renameSubActivitySheet: function (activity, oldName, newName, subActivity) {
    return SpreadsheetArchiveWriteImpl_.renameSubActivitySheet.apply(this, arguments);
  },

  cleanupOrphanedLainLainSheets: function (year) {
    return SpreadsheetOrphanCleanupImpl_.cleanupOrphanedLainLainSheets.apply(this, arguments);
  },

  cleanupAllOrphanedSheets: function (year) {
    return SpreadsheetOrphanCleanupImpl_.cleanupAllOrphanedSheets.apply(this, arguments);
  },

  _cleanupOrphanedSheets_: function (year, onlyActivityId) {
    return SpreadsheetOrphanCleanupImpl_._cleanupOrphanedSheets_.apply(this, arguments);
  }
};
