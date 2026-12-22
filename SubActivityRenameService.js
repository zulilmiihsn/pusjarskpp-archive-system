'use strict';

function applyRenameFolderInDrive_(activity, existingSub, year, newName, targetSheetName, formalArchiveName) {
  if (!existingSub.folder_id) {
    return { targetSheetName: targetSheetName, formalArchiveName: formalArchiveName };
  }
  try {
    const folder = DriveApp.getFolderById(existingSub.folder_id);
    const oldFolderName = folder.getName();
    folder.setName(newName);
    if (!targetSheetName || targetSheetName === oldFolderName) {
      const resolvedSs = wsResolveSpreadsheetForSubActivity_(activity, newName, year, null, existingSub.parent_folder_name);
      targetSheetName = wsSuggestDetailSheetName_(activity, newName, resolvedSs, existingSub.parent_folder_name);
    }
    if (!formalArchiveName || formalArchiveName === oldFolderName) {
      formalArchiveName = wsSuggestFormalArchiveName_(activity, newName);
    }
    renameDokumenMirrorSubActivity_(activity.target_folder_id, oldFolderName, newName, existingSub.parent_folder_name);
    return { targetSheetName: targetSheetName, formalArchiveName: formalArchiveName };
  } catch (e) {
    throw new Error('Gagal mengganti nama folder di Google Drive: ' + e.message);
  }
}

/** @private Sub-activity rename and rekap metadata update operations. */
const SubActivityRenameImpl_ = {
  renameSubActivity: function (payload) {
    payload = payload || {};
    const actor = requireAuth_(payload);
    const year = Validator.requireYear(payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    Validator.requireString(payload.activityId, 'Activity ID');
    Validator.requireString(payload.subActivityId, 'Sub Activity ID');
    Validator.requireString(payload.newName, 'Nama baru');
    sanitizeNameForSheetAndDrive_(payload.newName, 'Nama baru');

    return withLock_(() => {
      const config = CacheHelper.getConfig(year);
      const activity = ConfigService.findActivity(config, payload.activityId);
      if (!activity) throw new Error('Kegiatan tidak ditemukan.');

      const newName = String(payload.newName || '').trim();
      const existingSub = config.subActivities.find(function (sub) { return sub.sub_activity_id === payload.subActivityId; });
      if (!existingSub) throw new Error('Sub-kegiatan tidak ditemukan.');
      const previousSub = Object.assign({}, existingSub);

      let targetSheetName = payload.targetSheetName !== undefined
        ? String(payload.targetSheetName || '').trim()
        : existingSub.target_sheet_name;
      let formalArchiveName = payload.formalArchiveName !== undefined
        ? String(payload.formalArchiveName || '').trim()
        : existingSub.formal_archive_name;
      const noFolder = payload.noFolder !== undefined
        ? String(payload.noFolder || '').trim()
        : existingSub.no_folder;
      const rekapRowNumber = payload.rekapRowNumber !== undefined
        ? String(payload.rekapRowNumber || '').trim()
        : existingSub.rekap_row_number;
      const mappingStatus = payload.mappingStatus !== undefined
        ? String(payload.mappingStatus || '').trim()
        : existingSub.mapping_status;

      const renamedNames = applyRenameFolderInDrive_(activity, existingSub, year, newName, targetSheetName, formalArchiveName);
      targetSheetName = renamedNames.targetSheetName;
      formalArchiveName = renamedNames.formalArchiveName;

      if (targetSheetName !== existingSub.target_sheet_name) {
        const renameSpreadsheet = wsResolveSpreadsheetForSubActivity_(activity, newName, year, null, existingSub.parent_folder_name);
        if (renameSpreadsheet && renameSpreadsheet.getId() !== existingSub.spreadsheet_file_id) {
          existingSub.spreadsheet_file_id = renameSpreadsheet.getId();
        }
        SpreadsheetService.renameSubActivitySheet(activity, existingSub.target_sheet_name, targetSheetName, existingSub);
      }

      const updatedSub = ConfigRepository.updateSubActivityMapping({
        year: year,
        activityId: activity.activity_id,
        subActivityId: existingSub.sub_activity_id,
        folderId: existingSub.folder_id,
        folderPath: existingSub.parent_folder_name ? existingSub.parent_folder_name + ' > ' + newName : newName,
        targetSheetName: targetSheetName,
        formalArchiveName: formalArchiveName,
        noFolder: noFolder,
        rekapRowNumber: rekapRowNumber,
        mappingStatus: mappingStatus || wsInferMappingStatus_(newName, formalArchiveName, targetSheetName),
        subActivityName: newName,
        parentFolderId: existingSub.parent_folder_id,
        parentFolderName: existingSub.parent_folder_name,
        parentFolderPath: existingSub.parent_folder_path,
        spreadsheetFileId: existingSub.spreadsheet_file_id
      });
      SpreadsheetService.updateRekapSubActivityIdentity(activity, previousSub, updatedSub);

      CacheHelper.invalidate(year);
      auditAction_(actor, 'SUBACT_RENAMED', {
        year: year,
        activityId: activity.activity_id,
        subActivityId: existingSub.sub_activity_id,
        folderId: existingSub.folder_id,
        message: 'Mengganti nama sub-kegiatan menjadi: ' + newName
      });
      return { success: true, bootstrap: WorkspaceController.getBootstrap() };
    }, 30000);
  },

  updateSubActivityMetadata: function (payload) {
    payload = payload || {};
    const actor = requireAuth_(payload);
    const year = Validator.requireYear(payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    Validator.requireString(payload.activityId, 'Activity ID');
    Validator.requireString(payload.subActivityId, 'Sub Activity ID');

    return withLock_(() => {
      const config = CacheHelper.getConfig(year);
      const activity = ConfigService.findActivity(config, payload.activityId);
      if (!activity) throw new Error('Kegiatan tidak ditemukan.');
      const subActivity = ConfigService.findSubActivity(config, payload.activityId, payload.subActivityId);
      if (!subActivity) throw new Error('Sub-kegiatan tidak ditemukan.');

      if (payload.metadataLocks !== undefined || payload.kodeKlasifikasi !== undefined) {
        const updates = {
          year: year,
          activityId: payload.activityId,
          subActivityId: payload.subActivityId
        };
        if (payload.metadataLocks !== undefined) updates.metadataLocks = payload.metadataLocks;
        if (payload.kodeKlasifikasi !== undefined) updates.defaultKodeKlasifikasi = payload.kodeKlasifikasi;

        ConfigRepository.updateSubActivityMapping(updates);
        if (payload.kodeKlasifikasi !== undefined) subActivity.default_kode_klasifikasi = payload.kodeKlasifikasi;
      }

      const rekapResult = SpreadsheetService.updateRekapDocumentMetadata(activity, subActivity, {
        nomorBerkas: payload.nomorBerkas,
        kodeKlasifikasi: payload.kodeKlasifikasi,
        kurunWaktu: payload.kurunWaktu,
        noFilingCabinet: payload.noFilingCabinet,
        noLaci: payload.noLaci,
        noFolder: payload.noFolder,
        klasifikasiAkses: payload.klasifikasiAkses,
        ket: payload.ket,
        jumlah: payload.jumlah
      }, payload.metadataLocks ? JSON.parse(payload.metadataLocks) : {});

      CacheHelper.invalidate(year);
      auditAction_(actor, 'SUBACT_METADATA_UPDATED', {
        year: year,
        activityId: payload.activityId,
        subActivityId: payload.subActivityId,
        message: 'Memperbarui metadata sub-kegiatan'
      });
      return { success: true, rekap: rekapResult, bootstrap: WorkspaceController.getBootstrap() };
    }, 30000);
  }
};
