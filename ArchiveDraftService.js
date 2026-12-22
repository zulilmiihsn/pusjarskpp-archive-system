'use strict';

/** @private Archive upload, draft, metadata read, and deletion operations. */
const ArchiveDraftImpl_ = {
  initInboxResumableUpload: function (payload) {
    payload = payload || {};
    requireAuth_(payload);
    const safeName = validateFilePayloadForResumable_(payload);
    const settings = ConfigService.getSettings();
    const year = Number(payload.year || settings.currentYear || DEFAULT_YEAR);
    const config = CacheHelper.getConfig(year);
    const yearConfig = ConfigService.getYearConfig(config, year);
    const rootFolder = DriveApp.getFolderById(yearConfig.root_folder_id);
    const systemFolder = DriveService.resolveSystemFolder(settings, rootFolder);
    const inbox = yearConfig.inbox_folder_id
      ? DriveApp.getFolderById(cleanId_(yearConfig.inbox_folder_id))
      : DriveService.getOrCreateChildFolder(systemFolder, 'Inbox Dokumen Masuk');
    const target = DriveService.getOrCreateChildFolder(inbox, chooseInboxSubfolder_(safeName));

    const mimeType = payload.mimeType || 'application/octet-stream';
    const totalSize = Number(payload.totalSize);
    if (!totalSize || totalSize < 1) throw new Error('Ukuran file tidak valid.');

    return resumableUploadInit_(safeName, mimeType, totalSize, target.getId());
  },

  uploadSourceFile: function (payload) {
    payload = payload || {};
    requireAuth_(payload);
    Validator.requireString(payload.name, 'Nama file');
    Validator.requireLongString(payload.dataUrl, 'Data URL berkas');

    return DriveService.uploadToInbox(payload);
  },

  getArchiveMetadata: function (payload) {
    payload = payload || {};
    requireAuth_(payload);
    Validator.requireString(payload.archiveId, 'Archive ID');
    const year = Validator.requireYear(payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    const log = ConfigRepository.getArchiveLog(payload.archiveId);
    if (!log) throw new Error('Log arsip tidak ditemukan.');
    if (log.final_file_id) requireWithinWorkspace_(log.final_file_id, year);

    const config = CacheHelper.getConfig(year);
    const activity = ConfigService.findActivity(config, log.activity_id);
    const subActivity = activity ? ConfigService.findSubActivity(config, log.activity_id, log.sub_activity_id) : null;
    const fields = activity
      ? config.fields.filter(function (field) {
        return field.activity_id === log.activity_id && isTrue_(field.is_visible_in_form);
      })
      : [];

    const metadata = _archiveMergeSavedLogMetadata_(activity, subActivity, log);
    const sf = {
      id: log.final_file_id || log.source_file_id || '',
      name: log.final_file_name || '',
      url: log.final_file_id ? 'https://drive.google.com/file/d/' + log.final_file_id + '/view' : '',
      fileSize: 0
    };

    return {
      archiveId: log.archive_id,
      year: year,
      activity: activity || null,
      subActivity: subActivity || null,
      fields: fields,
      metadata: metadata,
      sourceFile: sf,
      finalFileName: log.final_file_name || '',
      targetFolderId: log.target_folder_id || '',
      targetFolderName: log.target_folder_name || '',
      targetLocked: true,
      folderBreadcrumb: [
        activity ? activity.activity_name : '',
        subActivity ? subActivity.sub_activity_name : ''
      ].filter(Boolean)
    };
  },

  getArchiveMetadataDefaults: function (payload) {
    payload = payload || {};
    requireAuth_(payload);
    const ctx = _resolveArchiveContext_(payload);

    return {
      year: ctx.year,
      activityId: ctx.activity.activity_id,
      subActivityId: ctx.subActivity.sub_activity_id,
      metadata: SpreadsheetService.getDetailMetadataDefaults(
        ctx.activity, ctx.subActivity, payload.forceCalculate === true
      )
    };
  },

  saveDraftToLog: function (payload) {
    payload = payload || {};
    requireAuth_(payload);
    const year = Validator.requireYear(payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    Validator.requireString(payload.activityId, 'Activity ID');
    Validator.requireString(payload.subActivityId, 'Sub Activity ID');
    Validator.requireLongString(payload.draftState, 'Draft State JSON');

    let draftStateObj;
    try {
      draftStateObj = JSON.parse(payload.draftState);
    } catch (e) {
      Logger.log('saveDraftToLog invalid JSON: ' + e.message);
      throw new Error('Format draft state tidak valid');
    }

    const draftSourceId = draftStateObj.sourceFile && draftStateObj.sourceFile.id;
    if (draftSourceId) requireWithinWorkspace_(draftSourceId, year);
    if (draftStateObj.targetFolderId) requireWithinWorkspace_(draftStateObj.targetFolderId, year);

    const draftUser = AuthService.getCurrentUser(payload);
    const draftCreatedBy = draftUser.displayName || draftUser.username || '';
    const archiveId = 'DRF-' + Utilities.getUuid().slice(0, 8).toUpperCase();

    ConfigRepository.appendArchiveLog({
      archive_id: archiveId,
      year: year,
      activity_id: payload.activityId,
      sub_activity_id: payload.subActivityId,
      source_file_id: draftStateObj.sourceFile ? draftStateObj.sourceFile.id || '' : '',
      final_file_id: '',
      final_file_name: draftStateObj.finalFileName || '',
      target_folder_id: draftStateObj.targetFolderId || '',
      target_folder_name: draftStateObj.targetFolderName || '',
      target_folder_path: Array.isArray(draftStateObj.folderBreadcrumb)
        ? draftStateObj.folderBreadcrumb.join(' > ')
        : '',
      spreadsheet_file_id: '',
      spreadsheet_row_number: '',
      status: STATUS.DRAFT,
      created_at: new Date().toISOString(),
      created_by: draftCreatedBy,
      error_message: '',
      metadata_json: payload.draftState
    });
    CacheHelper.invalidate(year);

    return { archiveId: archiveId, status: STATUS.DRAFT };
  },

  deleteDraft: function (payload) {
    payload = payload || {};
    requireAuth_(payload);
    Validator.requireString(payload.archiveId, 'Archive ID');

    return withLock_(function () {
      const year = payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR;
      const sourceFileId = ConfigRepository.deleteDraftLog(payload.archiveId);
      CacheHelper.invalidate(year);
      if (sourceFileId && DriveService._isFileUnderInbox_(sourceFileId, year)) {
        try {
          DriveApp.getFileById(sourceFileId).setTrashed(true);
        } catch (e) {
          console.error('deleteDraft: failed to trash source file ' + sourceFileId + ': ' + e.message);
        }
      }
      return { success: true };
    }, 30000);
  },

  deleteArchive: function (payload) {
    payload = payload || {};
    const actor = requireArchiveDeletionRole_(payload);
    const result = ArchiveController._deleteArchiveCore_(payload);
    auditAction_(actor, 'ARCHIVE_DELETED', {
      year: payload.year,
      message: 'Menghapus arsip melalui portal: ' + payload.archiveId
    });
    bumpVersion();
    return result;
  },

  _deleteArchiveCore_: function (payload) {
    payload = payload || {};
    Validator.requireString(payload.archiveId, 'Archive ID');

    return withLock_(function () {
      const year = payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR;
      const log = ConfigRepository.getArchiveLog(payload.archiveId);
      if (!log) throw new Error('Log arsip tidak ditemukan.');

      const config = CacheHelper.getConfig(year);
      const activity = ConfigService.findActivity(config, log.activity_id);
      const subActivity = ConfigService.findSubActivity(config, log.activity_id, log.sub_activity_id);
      if (!activity || !subActivity) {
        throw new Error('Konfigurasi kegiatan/sub-kegiatan arsip tidak ditemukan.');
      }

      let rekapWarning = '';
      if (log.spreadsheet_row_number || log.final_file_id) {
        if (!log.final_file_id) {
          throw new Error('ID berkas tidak tersedia. Periksa riwayat sebelum menghapus arsip.');
        }
        const actualDeletedRow = SpreadsheetService.deleteArchiveRowAndReorder(
          activity, subActivity, Number(log.spreadsheet_row_number) || 0, log.final_file_id
        );
        if (!actualDeletedRow) {
          throw new Error('Baris detail tidak dapat dihapus. File dan riwayat dipertahankan. Periksa tautan Drive.');
        }
        rekapWarning = refreshArchiveRekap_(activity, subActivity, {}).warning;
        ConfigRepository.decrementArchiveLogRows(
          log.spreadsheet_file_id, actualDeletedRow, log.activity_id, log.sub_activity_id
        );
      }

      ConfigRepository.deleteArchiveLog(payload.archiveId);
      if (log.final_file_id) {
        try {
          DriveApp.getFileById(log.final_file_id).setTrashed(true);
        } catch (e) {
          console.warn('deleteArchive: failed to trash final file ' + log.final_file_id + ': ' + e.message);
        }
      }

      CacheHelper.invalidate(year);
      return { success: true, warning: rekapWarning };
    }, 30000);
  },

  getArchiveLogByFileId: function (payload) {
    payload = payload || {};
    requireAuth_(payload);
    Validator.requireId(payload.fileId, 'File ID');
    requireWithinWorkspace_(payload.fileId, payload.year);
    const log = ConfigRepository.getArchiveLogByFileId(payload.fileId);
    return log || null;
  }
};

function _archiveMergeSavedLogMetadata_(activity, subActivity, log) {
  let metadata = {};
  if (activity && subActivity && (log.final_file_id || log.spreadsheet_row_number)) {
    const rowHint = log.spreadsheet_row_number ? parseInt(log.spreadsheet_row_number, 10) : null;
    metadata = SpreadsheetService.getArchiveRowByFileId(activity, subActivity, log.final_file_id, rowHint);
    if (log.metadata_json) {
      try {
        const savedMeta = JSON.parse(log.metadata_json);
        if (savedMeta.metadata) {
          const m = savedMeta.metadata;
          if (!metadata.nomor_surat && m.nomor_surat) metadata.nomor_surat = m.nomor_surat;
          if (!metadata.jenis_naskah && m.jenis_naskah) metadata.jenis_naskah = m.jenis_naskah;
          if (!metadata.satuan && m.satuan) metadata.satuan = m.satuan;
          if (!metadata.ket && m.ket) metadata.ket = m.ket;
          if (m.uraian_informasi_item) metadata.uraian_informasi_item = m.uraian_informasi_item;
          if (m.kepada) metadata.kepada = m.kepada;
          if (m.dari) metadata.dari = m.dari;
        }
      } catch (e) {
        console.warn('getArchiveMetadata: failed to parse metadata_json: ' + e.message);
      }
    }
  } else if (log.metadata_json) {
    try {
      const draftObj = JSON.parse(log.metadata_json);
      if (draftObj.metadata) metadata = draftObj.metadata;
    } catch (e) {
      console.warn('getArchiveMetadata: failed to parse draft metadata_json: ' + e.message);
    }
  }

  if (metadata.lokasi_simpan &&
    (metadata.lokasi_simpan.startsWith('http://') || metadata.lokasi_simpan.startsWith('https://'))) {
    metadata._lokasi_simpan_url = metadata.lokasi_simpan;
    metadata.lokasi_simpan = log.final_file_name || '';
  }
  return metadata;
}
