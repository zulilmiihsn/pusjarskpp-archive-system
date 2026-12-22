'use strict';

/** @private Archive field validation and metadata editing operations. */
const ArchiveEditImpl_ = {
  validateArchiveFields: function (payload) {
    payload = payload || {};
    requireAuth_(payload);
    const ctx = _resolveArchiveContext_(payload);
    const activity = ctx.activity;
    const subActivity = ctx.subActivity;

    const existingData = SpreadsheetService.listExistingArchiveRows(activity, subActivity);
    const errors = [];

    let currentRowNumber = null;
    let originalItemNumber = null;
    if (payload.archiveId) {
      const log = ConfigRepository.getArchiveLog(payload.archiveId);
      if (log) {
        const resolved = _archiveResolveEditableRow_(activity, subActivity, log);
        currentRowNumber = resolved.currentRowNumber;
        originalItemNumber = resolved.originalItemNumber;
      }
    }

    const incomingItem = String(
      payload.nomor_item_arsip || (payload.metadata && payload.metadata.nomor_item_arsip) || ''
    ).trim();
    if (incomingItem) {
      const normalizedItem = incomingItem.replace(/^0+/, '').padStart(2, '0');
      const normalizedOriginal = originalItemNumber
        ? String(originalItemNumber).trim().replace(/^0+/, '').padStart(2, '0')
        : null;

      if (!normalizedOriginal || normalizedItem !== normalizedOriginal) {
        existingData.rows.forEach(function (row) {
          if (currentRowNumber && row.rowNumber === currentRowNumber) return;
          const existingItem = String(row.metadata.nomor_item_arsip || '').trim();
          const normalizedExisting = existingItem ? existingItem.replace(/^0+/, '').padStart(2, '0') : '';
          if (normalizedExisting === normalizedItem) {
            errors.push({
              field: 'nomor_item_arsip',
              message: 'Nomor Item Arsip "' + incomingItem + '" sudah digunakan.'
            });
          }
        });
      }
    }

    return { valid: errors.length === 0, errors: errors };
  },

  editMetadata: function (payload) {
    payload = payload || {};
    requireAuth_(payload);
    const ctx = _resolveArchiveContext_(payload);
    const year = ctx.year;
    const config = ctx.config;
    const activity = ctx.activity;
    const subActivity = ctx.subActivity;
    Validator.requireString(payload.archiveId, 'Archive ID');

    const fields = config.fields.filter(function (field) {
      return field.activity_id === payload.activityId && isTrue_(field.is_visible_in_form);
    });
    Validator.requireMetadata(payload.metadata, fields);

    const log = ConfigRepository.getArchiveLog(payload.archiveId);
    if (!log) throw new Error('Log arsip tidak ditemukan.');
    if (log.final_file_id) requireWithinWorkspace_(log.final_file_id, year);

    return withLock_(function () {
      const freshLog = ConfigRepository.getArchiveLog(payload.archiveId);
      if (!freshLog || freshLog.final_file_id !== log.final_file_id ||
          freshLog.activity_id !== activity.activity_id || freshLog.sub_activity_id !== subActivity.sub_activity_id) {
        throw new Error('Riwayat arsip berubah. Segarkan halaman sebelum mengedit.');
      }
      const resolved = _archiveResolveEditableRow_(activity, subActivity, freshLog);
      const currentRowNumber = resolved.strictRowNumber;
      if (!currentRowNumber) {
        throw new Error(
          'Baris detail surat tidak dapat dipastikan. Periksa tautan Drive di spreadsheet sebelum mengedit.'
        );
      }

      ArchiveController._validateUniqueMetadata(
        payload, activity, subActivity, currentRowNumber, resolved.originalItemNumber
      );

      const metadata = ArchiveController._prepareMetadata(
        payload, activity, subActivity, freshLog.final_file_name
      );
      const renameState = _archiveRenameFileIfNeeded_(freshLog, metadata);

      let updatedRow;
      try {
        updatedRow = SpreadsheetService.updateArchiveRow(activity, subActivity, currentRowNumber, metadata);
      } catch (sheetError) {
        if (renameState.renamedFile) {
          try {
            renameState.renamedFile.setName(freshLog.final_file_name);
          } catch (restoreError) {
            console.warn('editMetadata: gagal mengembalikan nama file setelah error sheet: ' + restoreError.message);
          }
        }
        throw sheetError;
      }

      const rekap = refreshArchiveRekap_(activity, subActivity, metadata);
      const newMetadataJson = _archiveBuildUpdatedMetadataJson_(
        freshLog.metadata_json, metadata, renameState.finalFileName
      );

      ConfigRepository.updateArchiveLog(payload.archiveId, {
        metadata_json: newMetadataJson,
        final_file_name: renameState.finalFileName,
        spreadsheet_row_number: updatedRow.rowNumber
      });
      CacheHelper.invalidate(year);

      const editWarning = _archiveAuditMetadataUpdate_(
        payload, year, log, renameState.finalFileName
      );

      return {
        archiveId: payload.archiveId,
        status: STATUS.COMPLETED,
        finalFile: renameState.finalFileDto || { id: log.final_file_id, name: renameState.finalFileName },
        metadata: metadata,
        warning: [updatedRow.warning, rekap.warning, editWarning].filter(Boolean).join(' ')
      };
    }, 30000);
  }
};

function _archiveResolveEditableRow_(activity, subActivity, log) {
  const rowHint = log.spreadsheet_row_number ? Number(log.spreadsheet_row_number) : null;
  let existingRowData = {};
  if (log.final_file_id || rowHint) {
    existingRowData = SpreadsheetService.getArchiveRowByFileId(
      activity, subActivity, log.final_file_id, rowHint
    ) || {};
  }
  const strictRowNumber = log.final_file_id ? existingRowData._resolved_row_number || 0 : 0;
  const currentRowNumber = strictRowNumber || rowHint;
  let originalItemNumber = existingRowData.nomor_item_arsip || '';
  if (!originalItemNumber) {
    originalItemNumber = _archiveExtractSavedItemNumber_(log.metadata_json);
  }
  return {
    strictRowNumber: strictRowNumber,
    currentRowNumber: currentRowNumber,
    originalItemNumber: originalItemNumber
  };
}

function _archiveRenameFileIfNeeded_(freshLog, metadata) {
  let finalFileDto = null;
  let finalFileName = freshLog.final_file_name;
  let fileUrl = '';
  let renamedFile = null;

  if (freshLog.final_file_id) {
    try {
      const file = DriveApp.getFileById(freshLog.final_file_id);
      fileUrl = file.getUrl();
      if (metadata.lokasi_simpan !== freshLog.final_file_name) {
        file.setName(metadata.lokasi_simpan);
        renamedFile = file;
        finalFileDto = DriveService.fileToDto(file);
        finalFileName = file.getName();
      }
    } catch (e) {
      console.warn('Failed to handle drive file: ' + e.message);
      metadata.lokasi_simpan = freshLog.final_file_name;
    }
  }
  metadata._lokasi_simpan_url = fileUrl;

  return {
    renamedFile: renamedFile,
    finalFileDto: finalFileDto,
    finalFileName: finalFileName
  };
}

function _archiveBuildUpdatedMetadataJson_(rawJson, metadata, finalFileName) {
  try {
    const draftStateObj = JSON.parse(rawJson);
    draftStateObj.metadata = metadata;
    draftStateObj.finalFileName = finalFileName;
    return JSON.stringify(draftStateObj);
  } catch (e) {
    Logger.log('editMetadata metadata_json reset: ' + e.message);
    return JSON.stringify({ metadata: metadata, finalFileName: finalFileName });
  }
}

function _archiveAuditMetadataUpdate_(payload, year, log, finalFileName) {
  try {
    const editUser = AuthService.getCurrentUser(payload);
    const editCreatedBy = editUser.displayName || editUser.username || 'unknown';
    ConfigRepository.appendAdminAudit({
      created_at: new Date().toISOString(),
      actor: editCreatedBy,
      action: 'METADATA_UPDATED',
      year: year,
      activity_id: payload.activityId,
      sub_activity_id: payload.subActivityId,
      folder_id: log.final_file_id || '',
      status: 'SUCCESS',
      message: 'Mengubah metadata arsip ID: ' + payload.archiveId + ' (' + finalFileName + ')'
    });
    return '';
  } catch (auditError) {
    console.error('Failed to log metadata edit in audit: ' + auditError.message);
    return 'Metadata tersimpan tetapi log audit gagal dicatat.';
  }
}
