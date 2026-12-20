'use strict';

/** @private Single-call archive finalization and shared completion helpers. */
const ArchiveFinalizeImpl_ = {
  _prepareMetadata: function (payload, activity, subActivity, sourceFileName) {
    const metadata = MetadataService.normalize(payload.metadata, activity, subActivity, sourceFileName);
    metadata.lokasi_simpan = MetadataService.buildFinalFileName(metadata, sourceFileName);
    return metadata;
  },

  _validateUniqueMetadata: function (payload, activity, subActivity, currentRowNumber, currentOriginalItemNumber) {
    const existingPairs = SpreadsheetService.listExistingItemNumbers(activity, subActivity);
    const rawIncomingItem = String(
      (payload.metadata && payload.metadata.nomor_item_arsip) || payload.nomor_item_arsip || ''
    ).trim();
    const incomingItemNumber = rawIncomingItem ? rawIncomingItem.replace(/^0+/, '').padStart(2, '0') : '';
    if (!incomingItemNumber) return;

    if (currentOriginalItemNumber) {
      const normalizedOriginal = String(currentOriginalItemNumber).trim().replace(/^0+/, '').padStart(2, '0');
      if (incomingItemNumber === normalizedOriginal) return;
    }

    existingPairs.forEach(function (pair) {
      if (currentRowNumber && pair.rowNumber === currentRowNumber) return;
      const existingItem = String(pair.nomor_item_arsip || '').trim();
      const existingItemNumber = existingItem ? existingItem.replace(/^0+/, '').padStart(2, '0') : '';
      if (incomingItemNumber && existingItemNumber === incomingItemNumber) {
        throw new Error(
          'Nomor Item Arsip "' + rawIncomingItem +
          '" sudah digunakan. Biarkan kosong agar sistem mengisi otomatis angka selanjutnya.'
        );
      }
    });
  },

  _processArchiveInLock: function (payload, activity, subActivity, metadata, sourceFile, logContext) {
    return withLock_(function () {
      ArchiveController._validateUniqueMetadata(payload, activity, subActivity, null);
      if (!metadata.nomor_item_arsip) {
        const nextNum = SpreadsheetService.getNextItemNumber(activity, subActivity);
        metadata.nomor_item_arsip = String(nextNum).padStart(2, '0');
        metadata.lokasi_simpan = MetadataService.buildFinalFileName(metadata, sourceFile.getName());
      }
      const targetFolderId = payload.targetFolderId || subActivity.folder_id;
      const targetFolder = DriveApp.getFolderById(cleanId_(targetFolderId));
      const targetFolderInfo = getArchiveTargetFolderInfo_(targetFolder);
      requireWithinWorkspace_(targetFolderId, logContext.year, [subActivity.folder_id]);
      const source = inspectArchiveFile_(sourceFile.getId(), targetFolderId);
      if (source.inTarget) verifyArchiveDestination_(source, targetFolderId, activity, subActivity);
      else checkArchiveContent_(source, targetFolderId);

      const finalFile = DriveService.copyToFinalFolder(
        sourceFile, targetFolderId, metadata.lokasi_simpan, payload.year
      );
      metadata.lokasi_simpan = finalFile.getName();
      metadata._lokasi_simpan_url = finalFile.getUrl();

      let writeResult;
      try {
        writeResult = SpreadsheetService.appendArchiveRow(activity, subActivity, metadata);
      } catch (sheetError) {
        if (sheetError.errorCode === 'ARCHIVE_WRITE_UNCERTAIN' || finalFile.getId() === sourceFile.getId()) {
          throw sheetError;
        }
        try {
          finalFile.setTrashed(true);
        } catch (cleanupError) {
          console.warn('finalizeArchive: gagal membersihkan file salinan yatim: ' + cleanupError.message);
        }
        throw sheetError;
      }

      const rekap = refreshArchiveRekap_(activity, subActivity, metadata);
      let logWarning = '';
      if (logContext) {
        logWarning = ArchiveController._logArchiveCompletion(
          logContext.archiveId, logContext.year, activity, subActivity,
          logContext.sourceFileId, finalFile, writeResult, logContext.createdBy,
          targetFolderInfo, metadata
        );
      }

      return {
        finalFile: finalFile,
        writeResult: writeResult,
        rekapResult: rekap.result,
        metadata: metadata,
        targetFolder: targetFolderInfo,
        logWarning: [writeResult.warning, rekap.warning, logWarning].filter(Boolean).join(' ')
      };
    }, 30000);
  },

  _logArchiveCompletion: function (
    archiveId, year, activity, subActivity, sourceFileId,
    finalFile, writeResult, createdBy, targetFolder, metadata
  ) {
    try {
      ConfigRepository.appendArchiveLog({
        archive_id: archiveId,
        year: year,
        activity_id: activity.activity_id,
        sub_activity_id: subActivity.sub_activity_id,
        source_file_id: sourceFileId,
        final_file_id: finalFile.getId(),
        final_file_name: finalFile.getName(),
        target_folder_id: targetFolder ? targetFolder.id : '',
        target_folder_name: targetFolder ? targetFolder.name : '',
        target_folder_path: targetFolder ? targetFolder.path : '',
        spreadsheet_file_id: writeResult.spreadsheetId,
        spreadsheet_row_number: writeResult.rowNumber,
        status: STATUS.COMPLETED,
        created_at: new Date().toISOString(),
        created_by: createdBy || '',
        error_message: '',
        metadata_json: JSON.stringify({ metadata: metadata })
      });
      CacheHelper.invalidate(year);
      return '';
    } catch (logError) {
      console.error('Failed to write archive error log: ' + logError.message);
      return 'Arsip tersimpan tetapi riwayat gagal dicatat: ' + logError.message;
    }
  },

  finalizeArchive: function (payload) {
    payload = payload || {};
    requireAuth_(payload);
    if (payload.repairHistoryOnly === true) {
      return repairArchiveHistory_(payload, _resolveArchiveContext_(payload));
    }
    const ctx = _resolveArchiveContext_(payload);
    const year = ctx.year;
    const config = ctx.config;
    const activity = ctx.activity;
    const subActivity = ctx.subActivity;

    const fields = config.fields.filter(function (field) {
      return field.activity_id === payload.activityId && isTrue_(field.is_visible_in_form);
    });
    Validator.requireMetadata(payload.metadata, fields);

    const archiveId = 'ARC-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    const sourceFile = DriveService.getFileFromInput(payload);
    const archiveUser = AuthService.getCurrentUser(payload);
    const archiveCreatedBy = archiveUser.displayName || archiveUser.username || '';

    let result;
    let logWarning = '';
    try {
      const initialMetadata = ArchiveController._prepareMetadata(
        payload, activity, subActivity, sourceFile.getName()
      );
      result = ArchiveController._processArchiveInLock(
        payload, activity, subActivity, initialMetadata, sourceFile, {
          archiveId: archiveId,
          year: year,
          sourceFileId: sourceFile.getId(),
          createdBy: archiveCreatedBy
        }
      );
      logWarning = result.logWarning || '';
    } catch (error) {
      _archiveLogFailure_({
        archive_id: archiveId,
        year: year,
        activity_id: activity.activity_id,
        sub_activity_id: subActivity.sub_activity_id,
        source_file_id: sourceFile.getId(),
        final_file_id: '',
        final_file_name: '',
        target_folder_id: payload.targetFolderId || subActivity.folder_id || '',
        created_by: archiveCreatedBy,
        error_message: error.message || String(error),
        metadata_json: JSON.stringify({
          failedPayload: payload.metadata || {},
          sourceFileName: sourceFile.getName()
        })
      }, year);
      throw error;
    }

    return {
      archiveId: archiveId,
      status: STATUS.COMPLETED,
      finalFile: DriveService.fileToDto(result.finalFile),
      spreadsheet: result.writeResult,
      rekapSpreadsheet: result.rekapResult,
      metadata: result.metadata,
      warning: logWarning || ''
    };
  }
};
