'use strict';

/**
 * @private Three-step archive finalization flow (validate -> copyFile -> writeAndLog).
 * Atomicity is enforced by LockService in step 3; pending copy markers guard orphan cleanup.
 */
const ArchiveStepImpl_ = {
  archiveStep_validate: function (payload) {
    payload = payload || {};
    requireAuth_(payload);
    const ctx = _resolveArchiveContext_(payload);
    const config = ctx.config;
    const activity = ctx.activity;
    const subActivity = ctx.subActivity;

    const fields = config.fields.filter(function (field) {
      return field.activity_id === payload.activityId && isTrue_(field.is_visible_in_form);
    });
    Validator.requireMetadata(payload.metadata, fields);
    const autoItemNumber = !payload.metadata.nomor_item_arsip || getArchiveItemNumberMode_(payload.metadata) === 'AUTO';
    if (!autoItemNumber) ArchiveController._validateUniqueMetadata(payload, activity, subActivity, null);

    const sourceFile = DriveService.getFileFromInput(payload);
    const metadata = ArchiveController._prepareMetadata(payload, activity, subActivity, sourceFile.getName());

    if (autoItemNumber) {
      const nextNum = SpreadsheetService.getNextItemNumber(activity, subActivity);
      metadata.nomor_item_arsip = String(nextNum).padStart(2, '0');
      metadata.lokasi_simpan = MetadataService.buildFinalFileName(metadata, sourceFile.getName());
    }

    const archiveId = 'ARC-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    const archiveUser = AuthService.getCurrentUser(payload);

    return {
      archiveId: archiveId,
      metadata: metadata,
      autoItemNumber: autoItemNumber,
      sourceFileName: sourceFile.getName(),
      sourceFileId: sourceFile.getId(),
      createdBy: archiveUser.displayName || archiveUser.username || ''
    };
  },

  archiveStep_copyFile: function (payload) {
    payload = payload || {};
    requireAuth_(payload);
    Validator.requireString(payload.sourceFileId, 'Source File ID');
    Validator.requireString(payload.targetFolderId, 'Target Folder ID');
    Validator.requireString(payload.finalFileName, 'Final File Name');

    const sourceFile = requireReadableArchiveSource_(payload.sourceFileId);
    requireWithinWorkspace_(payload.targetFolderId, payload.year);
    if (payload.activityId || payload.subActivityId || payload.recoverExisting) {
      const ctx = _resolveArchiveContext_(payload);
      requireWithinWorkspace_(payload.targetFolderId, ctx.year, [ctx.subActivity.folder_id]);
    }

    const info = inspectArchiveFile_(sourceFile.getId(), payload.targetFolderId);
    if (payload.recoverExisting && !info.inTarget) {
      throw new Error('Berkas sudah berpindah. Segarkan folder arsip.');
    }
    if (!info.inTarget) checkArchiveContent_(info, payload.targetFolderId);

    const finalFile = info.inTarget
      ? sourceFile
      : DriveService.copyToFinalFolder(
        sourceFile, payload.targetFolderId, payload.finalFileName, payload.year || ''
      );

    _recordPendingCopy_(finalFile.getId(), sourceFile.getId());

    return {
      finalFileId: finalFile.getId(),
      finalFileName: finalFile.getName(),
      finalFileUrl: finalFile.getUrl()
    };
  },

  archiveStep_writeAndLog: function (payload) {
    payload = payload || {};
    requireAuth_(payload);
    const ctx = _resolveArchiveContext_(payload);
    const year = ctx.year;
    const activity = ctx.activity;
    const subActivity = ctx.subActivity;

    Validator.requireString(payload.archiveId, 'Archive ID');
    Validator.requireString(payload.finalFileId, 'Final File ID');
    Validator.requireString(payload.sourceFileId, 'Source File ID');

    const targetFolderId = payload.targetFolderId || subActivity.folder_id;
    requireWithinWorkspace_(targetFolderId, year, [subActivity.folder_id]);
    _requirePendingCopy_(payload.finalFileId);

    const finalFile = DriveApp.getFileById(cleanId_(payload.finalFileId));
    const metadata = payload.metadata || {};
    const archiveUser = AuthService.getCurrentUser(payload);
    const createdBy = archiveUser.displayName || archiveUser.username || '';
    const autoItemNumber = payload.autoItemNumber === true || getArchiveItemNumberMode_(metadata) === 'AUTO';
    metadata._nomor_item_arsip_mode = autoItemNumber ? 'AUTO' : 'MANUAL';

    const state = { claimed: false, disposable: false };
    let result;
    try {
      result = withLock_(function () {
        return _archiveExecuteSteppedWriteInLock_(
          payload, ctx, targetFolderId, finalFile, metadata, createdBy, autoItemNumber, state
        );
      }, 30000);
    } catch (error) {
      if (!state.claimed) {
        if (/lock timeout/i.test(String(error.message || error))) {
          const busy = new Error(
            'Penyimpanan masih antre. File sudah ada di Drive, tetapi detail belum ditulis.'
          );
          busy.errorCode = 'ARCHIVE_LOCK_BUSY';
          throw busy;
        }
        throw error;
      }
      if (state.disposable && error.errorCode !== 'ARCHIVE_WRITE_UNCERTAIN') {
        try {
          finalFile.setTrashed(true);
        } catch (cleanupErr) {
          console.warn('archiveStep_writeAndLog: rollback trash gagal: ' + cleanupErr.message);
        }
      }
      _archiveLogFailure_({
        archive_id: payload.archiveId,
        year: year,
        activity_id: activity.activity_id,
        sub_activity_id: subActivity.sub_activity_id,
        source_file_id: payload.sourceFileId,
        final_file_id: payload.finalFileId,
        final_file_name: finalFile.getName(),
        target_folder_id: payload.targetFolderId || subActivity.folder_id || '',
        created_by: createdBy,
        error_message: error.message || String(error),
        metadata_json: JSON.stringify({ failedPayload: metadata })
      }, year);
      throw error;
    }

    return {
      archiveId: payload.archiveId,
      status: STATUS.COMPLETED,
      finalFile: DriveService.fileToDto(result.finalFile),
      spreadsheet: result.writeResult,
      rekapSpreadsheet: result.rekapResult,
      metadata: result.metadata,
      warning: result.logWarning || ''
    };
  }
};

function _archiveExecuteSteppedWriteInLock_(
  payload, ctx, targetFolderId, finalFile, metadata, createdBy, autoItemNumber, state
) {
  const activity = ctx.activity;
  const subActivity = ctx.subActivity;
  const marker = _requirePendingCopy_(payload.finalFileId);
  const info = inspectArchiveFile_(finalFile.getId(), targetFolderId);
  const allowIdentical = payload.recoverExisting === true &&
    payload.sourceFileId === payload.finalFileId &&
    payload.allowIdenticalContent === true;
  verifyArchiveDestination_(info, targetFolderId, activity, subActivity, allowIdentical);

  const fields = ctx.config.fields.filter(function (field) {
    return field.activity_id === activity.activity_id && isTrue_(field.is_visible_in_form);
  });
  Validator.requireMetadata(metadata, fields);
  PropertiesService.getScriptProperties().deleteProperty(PENDING_COPY_PREFIX + finalFile.getId());
  state.claimed = true;
  state.disposable = marker.startsWith('copy:');

  const previewItemNumber = metadata.nomor_item_arsip;
  if (autoItemNumber) {
    metadata.nomor_item_arsip = SpreadsheetService.getNextItemNumber(activity, subActivity);
  } else {
    metadata.nomor_item_arsip = Validator.requireArchiveItemNumber(metadata.nomor_item_arsip);
    ArchiveController._validateUniqueMetadata({ metadata: metadata }, activity, subActivity, null);
  }

  Object.assign(metadata, buildArchiveLocationMetadata_(activity, subActivity));
  const targetFolder = DriveApp.getFolderById(cleanId_(targetFolderId));
  const requestedName = MetadataService.buildFinalFileName(metadata, finalFile.getName());
  const expectedFileName = getUniqueFileName_(targetFolder, requestedName, finalFile.getId());

  if (finalFile.getName() !== expectedFileName) {
    try {
      finalFile.setName(expectedFileName);
    } catch (renameErr) {
      throw new Error(
        'Gagal menyelaraskan nama file dengan Nomor Item Arsip final' +
        (previewItemNumber ? ' (preview ' + previewItemNumber + ', final ' + metadata.nomor_item_arsip + ')' : '') +
        ': ' + renameErr.message
      );
    }
  }

  metadata.lokasi_simpan = finalFile.getName();
  metadata._lokasi_simpan_url = finalFile.getUrl();

  const targetFolderInfo = getArchiveTargetFolderInfo_(targetFolder);
  const writeResult = SpreadsheetService.appendArchiveRow(activity, subActivity, metadata);
  state.disposable = false;
  const rekap = refreshArchiveRekap_(activity, subActivity, metadata);
  const logWarning = ArchiveController._logArchiveCompletion(
    payload.archiveId, ctx.year, activity, subActivity,
    payload.sourceFileId, finalFile, writeResult, createdBy,
    targetFolderInfo, metadata
  );

  return {
    finalFile: finalFile,
    writeResult: writeResult,
    rekapResult: rekap.result,
    metadata: metadata,
    targetFolder: targetFolderInfo,
    logWarning: [writeResult.warning, rekap.warning, logWarning].filter(Boolean).join(' ')
  };
}
