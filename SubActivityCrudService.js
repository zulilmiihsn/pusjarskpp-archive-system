'use strict';

/**
 * Extensibility point: resolves a parent grouping folder for a new sub-activity.
 * Currently returns null (sub-activities are created directly under the target folder).
 * @param {GoogleAppsScript.Drive.Folder} targetFolder - The activity's target folder in Drive.
 * @param {Object} activity - The activity configuration row.
 * @param {string} subActivityName - The name of the new sub-activity.
 * @returns {GoogleAppsScript.Drive.Folder|null} Parent folder, or null to use targetFolder directly.
 */
function resolveSubActivityParentFolder_(targetFolder, activity, subActivityName) {
  return null;
}

function syncNewSubActivityRekapAndNumbers_(year, activity, subRow) {
  SpreadsheetService.ensureSubActivitySheet(activity, subRow);
  const rekap = subRow.rekap_row_number
    ? SpreadsheetService.updateRekapSubActivityIdentity(activity, null, subRow)
    : SpreadsheetService.appendRekapRowIfPresent(activity, subRow);
  subRow = persistRekapRowNumber_(year, activity, subRow, rekap) || subRow;
  const numberingRepair = SpreadsheetService.reconcileGlobalArchiveNumbers(year, { apply: true });
  const assignedNumber = numberingRepair.assignments.find(function (assignment) {
    return assignment.subActivityId === subRow.sub_activity_id;
  });
  if (assignedNumber) {
    subRow.sort_order = assignedNumber.globalNumber;
    subRow.local_sort_order = assignedNumber.localSortOrder;
  }
  return { subRow: subRow, rekap: rekap, numberingRepair: numberingRepair };
}

function mirrorConvertParentInDokumen_(year, activity, existingSub, parentFolderName, newSubName) {
  try {
    const docTargetFolder = resolveDokumenActivityFolder_(year, activity.targetFolderName || activity.activity_name);
    if (!docTargetFolder) return;
    let docParentFolder = null;
    if (existingSub.parent_folder_name) {
      const docGroup = docTargetFolder.getFoldersByName(existingSub.parent_folder_name).next();
      docParentFolder = docGroup.getFoldersByName(parentFolderName).next();
    } else {
      docParentFolder = docTargetFolder.getFoldersByName(parentFolderName).next();
    }
    if (docParentFolder) {
      const docParentFolderId = docParentFolder.getId();
      const docNewChildFolder = DriveService.createSubFolder(docParentFolderId, newSubName);
      moveDriveFilesToNewFolder_(docParentFolderId, docNewChildFolder.getId());
    }
  } catch (e) {
    console.warn('Skipped Dokumen mirror during parent conversion: ' + e.message);
  }
}

/** @private CRUD and folder-hierarchy conversion operations for sub-activities. */
const SubActivityCrudImpl_ = {
  addSubActivity: function (payload) {
    payload = payload || {};
    const actor = requireAuth_(payload);
    const year = Validator.requireYear(payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    Validator.requireString(payload.activityId, 'Activity ID');
    Validator.requireString(payload.subActivityName, 'Nama sub-kegiatan');
    sanitizeNameForSheetAndDrive_(payload.subActivityName, 'Nama sub-kegiatan');

    return withLock_(() => {
      const config = CacheHelper.getConfig(year);
      const activity = ConfigService.findActivity(config, payload.activityId);
      if (!activity) throw new Error('Kegiatan tidak ditemukan.');

      let subActivityName = String(payload.subActivityName || '').trim();
      if (activity.activity_id === 'latsar_cpns') {
        const lowerName = subActivityName.toLowerCase();
        if (!lowerName.startsWith('angkatan') && !lowerName.startsWith('latsar')) {
          subActivityName = 'Angkatan ' + subActivityName;
        }
      }

      const targetFolder = DriveApp.getFolderById(activity.target_folder_id);
      const parentFolder = resolveSubActivityParentFolder_(targetFolder, activity, subActivityName);
      const folder = DriveService.createSubFolder(parentFolder ? parentFolder.getId() : activity.target_folder_id, subActivityName);
      const parentFolderName = parentFolder ? parentFolder.getName() : '';
      const spreadsheet = wsResolveSpreadsheetForSubActivity_(activity, subActivityName, year, null, parentFolderName);
      const formalArchiveName = payload.formalArchiveName || wsSuggestFormalArchiveName_(activity, subActivityName);
      const targetSheetName = payload.targetSheetName || wsSuggestDetailSheetName_(activity, subActivityName, spreadsheet);

      let subRow = ConfigRepository.addSubActivityRow({
        year: year,
        activityId: activity.activity_id,
        subActivityId: parentFolderName ? slug_(parentFolderName + '_' + subActivityName) : slug_(subActivityName),
        subActivityName: subActivityName,
        formalArchiveName: formalArchiveName,
        noFolder: payload.noFolder || WorkspaceSetupService.parseLeadingNumber(subActivityName) || activity.folder_no,
        defaultKodeKlasifikasi: payload.defaultKodeKlasifikasi !== undefined
          ? payload.defaultKodeKlasifikasi
          : getDefaultKodeKlasifikasiForActivity_(activity.activity_id, subActivityName),
        allowNonLetterDocument: payload.allowNonLetterDocument,
        targetSheetName: targetSheetName,
        mappingStatus: payload.mappingStatus || wsInferMappingStatus_(subActivityName, formalArchiveName, targetSheetName),
        mappingNote: payload.mappingNote,
        folderPath: parentFolderName ? parentFolderName + ' > ' + folder.getName() : folder.getName(),
        parentFolderId: parentFolder ? cleanId_(parentFolder.getId()) : '',
        laciFolderId: payload.laciFolderId ? cleanId_(payload.laciFolderId) : undefined,
        parentFolderName: parentFolderName,
        parentFolderPath: parentFolderName,
        spreadsheetFileId: spreadsheet ? spreadsheet.getId() : activity.spreadsheet_file_id
      }, folder);

      const synced = syncNewSubActivityRekapAndNumbers_(year, activity, subRow);
      subRow = synced.subRow;

      ensureDokumenMirrorSubActivity_(activity.target_folder_id, subActivityName, parentFolderName);

      CacheHelper.invalidate(year);
      auditAction_(actor, 'SUBACT_CREATED', {
        year: year,
        activityId: activity.activity_id,
        subActivityId: subRow.sub_activity_id,
        folderId: folder.getId(),
        message: 'Menambah sub-kegiatan: ' + subActivityName
      });
      return {
        subActivity: subRow,
        newSubId: subRow.sub_activity_id,
        folder: DriveService.folderToDto(folder),
        rekap: synced.rekap,
        numberingRepair: synced.numberingRepair,
        bootstrap: WorkspaceController.getBootstrap()
      };
    }, 30000);
  },

  createParentFolder: function (payload) {
    payload = payload || {};
    const actor = requireAuth_(payload);
    const year = Validator.requireYear(payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    Validator.requireString(payload.activityId, 'Activity ID');
    Validator.requireString(payload.folderName, 'Nama Folder Utama');
    sanitizeNameForSheetAndDrive_(payload.folderName, 'Nama Folder Utama');

    return withLock_(() => {
      const config = CacheHelper.getConfig(year);
      const activity = ConfigService.findActivity(config, payload.activityId);
      if (!activity) throw new Error('Kegiatan tidak ditemukan.');

      const targetFolder = DriveApp.getFolderById(activity.target_folder_id);
      const folderName = String(payload.folderName).trim();
      const newParentFolder = DriveService.createSubFolder(targetFolder.getId(), folderName);
      const docTargetFolder = resolveDokumenActivityFolder_(year, targetFolder.getName());
      const docNewParentFolder = docTargetFolder ? DriveService.createSubFolder(docTargetFolder.getId(), folderName) : null;

      const subActivityIds = payload.subActivityIds || [];
      const subsToMove = config.subActivities.filter(function (s) {
        return s.activity_id === activity.activity_id && subActivityIds.indexOf(s.sub_activity_id) !== -1;
      });

      subsToMove.forEach(function (sub) {
        if (sub.folder_id) {
          try {
            DriveApp.getFolderById(sub.folder_id).moveTo(newParentFolder);
          } catch (e) {
            console.warn('Failed to move sub-activity folder ' + sub.folder_id + ': ' + e.message);
          }
        }
        if (docTargetFolder && docNewParentFolder) {
          try {
            docTargetFolder.getFoldersByName(sub.sub_activity_name).next().moveTo(docNewParentFolder);
          } catch (e) {
            console.warn('Failed to move Dokumen mirror folder ' + sub.sub_activity_name + ': ' + e.message);
          }
        }
      });

      auditAction_(actor, 'SUBACT_PARENT_CREATED', {
        year: year,
        activityId: activity.activity_id,
        folderId: newParentFolder.getId(),
        message: 'Membuat folder utama: ' + folderName
      });
      return SubActivityController.syncSubActivities({
        year: year,
        activityId: activity.activity_id,
        _sessionId: payload._sessionId
      });
    }, 30000);
  },

  convertSubActivityToParent: function (payload) {
    payload = payload || {};
    const actor = requireAuth_(payload);
    const year = Validator.requireYear(payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    Validator.requireString(payload.activityId, 'Activity ID');
    Validator.requireString(payload.subActivityId, 'Sub Activity ID');
    Validator.requireString(payload.newSubActivityName, 'Nama Anak Baru');

    return withLock_(() => {
      const config = CacheHelper.getConfig(year);
      const activity = ConfigService.findActivity(config, payload.activityId);
      if (!activity) throw new Error('Kegiatan tidak ditemukan.');

      const existingSub = config.subActivities.find(function (sub) { return sub.sub_activity_id === payload.subActivityId; });
      if (!existingSub) throw new Error('Sub-kegiatan tidak ditemukan.');
      if (!existingSub.folder_id) throw new Error('Sub-kegiatan belum punya folder Drive.');

      const newSubName = String(payload.newSubActivityName).trim();
      const parentFolderName = existingSub.sub_activity_name;
      const parentFolderId = existingSub.folder_id;

      const newChildFolder = DriveService.createSubFolder(parentFolderId, newSubName);
      const newChildFolderId = newChildFolder.getId();
      moveDriveFilesToNewFolder_(parentFolderId, newChildFolderId);
      mirrorConvertParentInDokumen_(year, activity, existingSub, parentFolderName, newSubName);

      const oldSheetName = existingSub.target_sheet_name || existingSub.sub_activity_name;
      const renameOk = SpreadsheetService.renameSubActivitySheet(
        activity, oldSheetName, newSubName, { spreadsheet_file_id: existingSub.spreadsheet_file_id }
      );
      const effectiveSheetName = renameOk ? newSubName : oldSheetName;

      const updatedSub = ConfigRepository.updateSubActivityMapping({
        year: year,
        activityId: activity.activity_id,
        subActivityId: existingSub.sub_activity_id,
        folderId: newChildFolderId,
        folderPath: existingSub.parent_folder_name
          ? existingSub.parent_folder_name + ' > ' + parentFolderName + ' > ' + newSubName
          : parentFolderName + ' > ' + newSubName,
        targetSheetName: effectiveSheetName,
        formalArchiveName: wsSuggestFormalArchiveName_(activity, newSubName),
        subActivityName: newSubName,
        parentFolderId: parentFolderId,
        parentFolderName: parentFolderName,
        parentFolderPath: existingSub.parent_folder_name
          ? existingSub.parent_folder_name + ' > ' + parentFolderName
          : parentFolderName,
        spreadsheetFileId: existingSub.spreadsheet_file_id
      });

      SpreadsheetService.ensureSubActivitySheet(activity, updatedSub);
      SpreadsheetService.updateRekapSubActivityIdentity(activity, existingSub, updatedSub);

      CacheHelper.invalidate(year);
      auditAction_(actor, 'SUBACT_CONVERTED', {
        year: year,
        activityId: activity.activity_id,
        subActivityId: existingSub.sub_activity_id,
        folderId: newChildFolderId,
        message: 'Mengubah sub-kegiatan jadi folder induk; anak baru: ' + newSubName
      });
      return { success: true, bootstrap: WorkspaceController.getBootstrap() };
    }, 30000);
  }
};
