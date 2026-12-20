'use strict';

/** @private Archive document shortcut link CRUD and batch operations. */
const ArchiveDocLinkImpl_ = {
  bulkAddArchiveDocumentLinks: function (payload) {
    payload = payload || {};
    const actor = requireAuth_(payload);
    const items = payload.items || [];
    if (!items.length) return { successCount: 0, failCount: 0, errors: [] };

    const target = _archiveResolveOptionalDocLinkTarget_(payload);
    const activity = target.activity;
    const subActivity = target.subActivity;
    const verifiedFolders = {};
    const batchState = { rekapCtx: null };

    let successCount = 0;
    let failCount = 0;
    const errors = [];
    const files = [];

    items.forEach(function (item) {
      let createdFile = null;
      try {
        requireSafeUrl_(item.url, 'URL dokumen' + (item.name ? ' ' + item.name : ''));
        if (item.parentFolderId) {
          const folderKey = cleanId_(item.parentFolderId);
          if (!verifiedFolders[folderKey]) {
            requireWithinWorkspace_(item.parentFolderId, payload.year);
            verifiedFolders[folderKey] = true;
          }
        }
        createdFile = DriveService.addArchiveDocumentLink(item);
        if (activity && subActivity) {
          const linkFile = { name: createdFile.name, url: item.url || createdFile.url };
          _archiveWriteBulkRekapDocumentLink_(batchState, activity, subActivity, item.name, linkFile);
        }
        files.push(createdFile);
        successCount++;
      } catch (e) {
        if (createdFile && createdFile.id) {
          try {
            DriveApp.getFileById(createdFile.id).setTrashed(true);
          } catch (cleanupError) {
            console.warn(
              'bulkAddArchiveDocumentLinks: gagal membersihkan shortcut yatim: ' + cleanupError.message
            );
          }
        }
        failCount++;
        errors.push(item.name + ': ' + e.message);
      }
    });

    bumpVersion();
    auditAction_(actor, 'DOCLINK_BULK_ADDED', {
      year: payload.year,
      activityId: payload.activityId,
      subActivityId: payload.subActivityId,
      message: 'Tambah tautan dokumen massal: ' + successCount + ' sukses, ' + failCount + ' gagal'
    });
    return { successCount: successCount, failCount: failCount, errors: errors, files: files };
  },

  addArchiveDocumentLink: function (payload) {
    payload = payload || {};
    const actor = requireAuth_(payload);
    Validator.requireId(payload.parentFolderId, 'Folder induk');
    Validator.requireString(payload.name, 'Kategori dokumen');
    requireSafeUrl_(payload.url, 'Link Google Drive');
    requireWithinWorkspace_(payload.parentFolderId, payload.year);
    const file = DriveService.addArchiveDocumentLink(payload);
    let spreadsheet = null;
    if (payload.activityId && payload.subActivityId) {
      try {
        const target = _archiveResolveOptionalDocLinkTarget_(payload);
        const linkFile = { name: file.name, url: payload.url || file.url };
        spreadsheet = SpreadsheetService.updateArchiveDocumentLink(
          target.activity, target.subActivity, payload.name, linkFile
        );
      } catch (linkError) {
        if (file && file.id) {
          try {
            DriveApp.getFileById(file.id).setTrashed(true);
          } catch (cleanupError) {
            console.warn(
              'addArchiveDocumentLink: gagal membersihkan shortcut yatim: ' + cleanupError.message
            );
          }
        }
        throw linkError;
      }
    }
    bumpVersion();
    auditAction_(actor, 'DOCLINK_ADDED', {
      year: payload.year,
      activityId: payload.activityId,
      subActivityId: payload.subActivityId,
      folderId: payload.parentFolderId,
      message: 'Menambah tautan dokumen: ' + payload.name
    });
    return Object.assign({}, file, { spreadsheet: spreadsheet });
  },

  getShortcutTargetInfo: function (payload) {
    payload = payload || {};
    requireAuth_(payload);
    if (payload.fileId) requireWithinWorkspace_(payload.fileId, payload.year);
    return DriveService.getShortcutTargetInfo(payload);
  },

  updateArchiveDocumentLink: function (payload) {
    payload = payload || {};
    const actor = requireAuth_(payload);
    Validator.requireId(payload.fileId, 'File ID');
    requireSafeUrl_(payload.url, 'URL Drive');
    requireWithinWorkspace_(payload.fileId, payload.year);
    const result = DriveService.updateArchiveDocumentLink(payload);
    if (payload.activityId && payload.subActivityId && payload.categoryName) {
      const target = _archiveResolveOptionalDocLinkTarget_(payload);
      const linkFile = { name: result.name, url: payload.url || result.url };
      SpreadsheetService.updateArchiveDocumentLink(
        target.activity, target.subActivity, payload.categoryName, linkFile
      );
    }
    bumpVersion();
    auditAction_(actor, 'DOCLINK_UPDATED', {
      year: payload.year,
      activityId: payload.activityId,
      subActivityId: payload.subActivityId,
      folderId: payload.fileId,
      message: 'Memperbarui tautan dokumen: ' + (payload.categoryName || '-')
    });
    return result;
  }
};

function _archiveResolveOptionalDocLinkTarget_(payload) {
  if (!payload.activityId || !payload.subActivityId) {
    return { activity: null, subActivity: null };
  }
  const year = Validator.requireYear(
    payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR
  );
  const config = CacheHelper.getConfig(year);
  const activity = ConfigService.findActivity(config, payload.activityId);
  if (!activity) throw new Error('Kegiatan tidak ditemukan.');
  const subActivity = ConfigService.findSubActivity(config, payload.activityId, payload.subActivityId);
  if (!subActivity) throw new Error('Sub-kegiatan tidak ditemukan.');
  return { activity: activity, subActivity: subActivity };
}

function _archiveCanUseBatchRekapWrite_() {
  return typeof openSpreadsheetById_ === 'function' &&
    typeof getArchiveSpreadsheetId_ === 'function' &&
    typeof findRekapSheet_ === 'function' &&
    typeof ensureRekapDocumentColumns_ === 'function' &&
    typeof getRekapHeaderMap_ === 'function' &&
    typeof findOrCreateRekapRow_ === 'function' &&
    typeof resolveRekapDocumentCategory_ === 'function' &&
    typeof findRekapHeaderColumnFromMap_ === 'function' &&
    typeof sanitizeCellValue_ === 'function';
}

/**
 * Reuse one opened spreadsheet, rekap sheet, header map, and target row across all items in a bulk batch.
 */
function _archiveWriteBulkRekapDocumentLink_(batchState, activity, subActivity, categoryName, linkFile) {
  if (!_archiveCanUseBatchRekapWrite_()) {
    return SpreadsheetService.updateArchiveDocumentLink(activity, subActivity, categoryName, linkFile);
  }
  if (!batchState.rekapCtx) {
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
    const sheet = findRekapSheet_(ss);
    if (!sheet) throw new Error('Sheet rekap "' + REKAP_SHEET_NAME + '" tidak ditemukan.');
    ensureRekapDocumentColumns_(sheet);
    batchState.rekapCtx = {
      ss: ss,
      sheet: sheet,
      headerMap: getRekapHeaderMap_(sheet),
      rowIndex: findOrCreateRekapRow_(sheet, activity, subActivity),
      hsep: typeof formulaSep_ === 'function' ? formulaSep_(ss) : ';'
    };
  }
  const ctx = batchState.rekapCtx;
  const category = resolveRekapDocumentCategory_(categoryName);
  if (!category) throw new Error('Kategori dokumen tidak dikenal: ' + categoryName);
  const column = findRekapHeaderColumnFromMap_(ctx.headerMap, category.match);
  if (!column) throw new Error('Kolom "' + category.label + '" tidak ditemukan di sheet rekap.');

  const displayName = linkFile && linkFile.name ? linkFile.name : category.label;
  const linkUrl = linkFile && linkFile.url ? linkFile.url : '';
  const cell = ctx.sheet.getRange(ctx.rowIndex, column);
  if (linkUrl) {
    const safeUrl = linkUrl.replace(/"/g, '%22');
    const escapedDisplay = displayName.replace(/"/g, '""').replace(/\n/g, '" & CHAR(10) & "');
    cell.setFormula('=HYPERLINK("' + safeUrl + '"' + ctx.hsep + ' "' + escapedDisplay + '")');
  } else {
    cell.setValue(sanitizeCellValue_(linkUrl || displayName));
  }
  cell.setWrap(true).setVerticalAlignment('middle').setFontFamily('Bookman Old Style').setFontSize(11);
}
