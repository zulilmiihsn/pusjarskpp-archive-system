'use strict';

/**
 * SubActivitySyncEntryService — Parent-to-leaf migration and per-entry sync
 * processing (add, restore, update) for Drive sub-activity synchronization.
 */

function _syncFindHeirEntry_(parentFolder, activity, entryByFolderId) {
  const leaves = wsBuildLeafSubActivityEntries_('', [], parentFolder, activity);
  for (let i = 0; i < leaves.length; i++) {
    const id = leaves[i].folder.getId();
    if (entryByFolderId[id]) return entryByFolderId[id];
  }
  return null;
}

function _syncMigrateSingleParent_(sub, activity, year, existingSubs, entryByFolderId, migratedHeirIds) {
  let folder = null;
  try {
    folder = DriveApp.getFolderById(sub.folder_id);
  } catch (e) {
    console.warn('Sync: folder lookup failed during parent migration check for ' + sub.folder_id + ': ' + e.message);
    return false;
  }
  if (!folder || folder.isTrashed()) return false;
  if (wsListChildFolders_(folder).length === 0) return false;

  const heirEntry = _syncFindHeirEntry_(folder, activity, entryByFolderId);
  if (!heirEntry) {
    console.warn('Sync: folder "' + sub.sub_activity_name + '" jadi parent tapi belum ada leaf; data dibiarkan.');
    return false;
  }

  const heirFolder = heirEntry.folder;
  const heirFolderId = heirFolder.getId();
  if (migratedHeirIds[heirFolderId]) return false;

  const heirAlreadyTracked = existingSubs.some(function (other) {
    return other !== sub && isTrue_(other.is_active) && other.folder_id === heirFolderId;
  });
  if (heirAlreadyTracked) {
    console.warn('Sync: heir "' + heirFolder.getName() + '" sudah punya sub-kegiatan; migrasi "' + sub.sub_activity_name + '" dilewati.');
    return false;
  }

  const heirName = heirFolder.getName();
  const oldSheetName = sub.target_sheet_name || sub.sub_activity_name;
  const spreadsheetFileId = sub.spreadsheet_file_id;
  const newSheetName = (wsActivityId_(activity) === 'latsar_cpns' && sub.target_sheet_name) ||
    wsSuggestDetailSheetName_(activity, heirName, null, heirEntry.groupName || heirEntry.parentFolderName) || heirName;
  const renameOk = (oldSheetName && newSheetName && oldSheetName !== newSheetName)
    ? SpreadsheetService.renameSubActivitySheet(activity, oldSheetName, newSheetName, { spreadsheet_file_id: spreadsheetFileId })
    : true;
  const effectiveSheetName = renameOk ? newSheetName : oldSheetName;

  const updatedSub = ConfigRepository.updateSubActivityMapping({
    year: year,
    activityId: activity.activity_id,
    subActivityId: sub.sub_activity_id,
    folderId: heirFolderId,
    folderPath: heirEntry.folderPath,
    targetSheetName: effectiveSheetName,
    formalArchiveName: sub.formal_archive_name || wsSuggestFormalArchiveName_(activity, heirName),
    noFolder: WorkspaceSetupService.parseLeadingNumber(heirName) || sub.no_folder,
    defaultKodeKlasifikasi: sub.default_kode_klasifikasi,
    mappingStatus: sub.mapping_status,
    subActivityName: heirName,
    parentFolderId: heirEntry.parentFolderId,
    parentFolderName: heirEntry.parentFolderName,
    parentFolderPath: heirEntry.parentFolderPath,
    spreadsheetFileId: spreadsheetFileId,
    rekapRowNumber: sub.rekap_row_number
  });

  SpreadsheetService.ensureSubActivitySheet(activity, updatedSub);
  SpreadsheetService.updateRekapSubActivityIdentity(activity, sub, updatedSub);

  Object.assign(sub, updatedSub);
  migratedHeirIds[heirFolderId] = true;
  console.info('Sync: migrasi "' + oldSheetName + '" -> leaf "' + heirName + '" (data dipertahankan).');
  return true;
}

function _syncMigrateParents_(activity, year, existingSubs, liveFolderIds, entryByFolderId, migratedHeirIds) {
  let changed = false;
  existingSubs.forEach(function (sub) {
    if (!sub.folder_id || !isTrue_(sub.is_active)) return;
    if (liveFolderIds.indexOf(sub.folder_id) !== -1) return;
    if (_syncMigrateSingleParent_(sub, activity, year, existingSubs, entryByFolderId, migratedHeirIds)) {
      changed = true;
    }
  });
  return changed;
}

function _syncProcessEntry_(entry, activity, year, existingSubs) {
  const folder = entry.folder;
  const folderId = folder.getId();
  const folderName = folder.getName();
  const existingSub = existingSubs.find(function (sub) { return sub.folder_id === folderId; });
  const spreadsheet = wsResolveSpreadsheetForSubActivity_(activity, folderName, year, null, entry.groupName || entry.parentFolderName);
  const spreadsheetFileId = spreadsheet ? spreadsheet.getId() : activity.spreadsheet_file_id;

  if (!existingSub) return _syncAddNewEntry_(entry, folder, folderName, activity, year, spreadsheet, spreadsheetFileId);
  if (!isTrue_(existingSub.is_active)) return _syncRestoreEntry_(entry, folder, folderName, existingSub, activity, year, spreadsheet, spreadsheetFileId);
  return _syncUpdateEntry_(entry, folderName, existingSub, activity, year, spreadsheet, spreadsheetFileId);
}

function _syncAddNewEntry_(entry, folder, folderName, activity, year, spreadsheet, spreadsheetFileId) {
  const formalArchiveName = wsSuggestFormalArchiveName_(activity, folderName);
  const targetSheetName = wsSuggestDetailSheetName_(activity, folderName, spreadsheet, entry.groupName || entry.parentFolderName);
  const subRow = ConfigRepository.addSubActivityRow({
    year: year,
    activityId: activity.activity_id,
    subActivityId: entry.subActivityId,
    subActivityName: folderName,
    formalArchiveName: formalArchiveName,
    noFolder: WorkspaceSetupService.parseLeadingNumber(folderName) || activity.folder_no,
    defaultKodeKlasifikasi: '',
    allowNonLetterDocument: activity.allowNonLetter,
    targetSheetName: targetSheetName,
    mappingStatus: wsInferMappingStatus_(folderName, formalArchiveName, targetSheetName),
    mappingNote: '',
    folderPath: entry.folderPath,
    parentFolderId: entry.parentFolderId,
    parentFolderName: entry.parentFolderName,
    parentFolderPath: entry.parentFolderPath,
    spreadsheetFileId: spreadsheetFileId
  }, folder);

  SpreadsheetService.ensureSubActivitySheet(activity, subRow);
  const rekap = SpreadsheetService.appendRekapRowIfPresent(activity, subRow);
  persistRekapRowNumber_(year, activity, subRow, rekap);
  ensureDokumenMirrorSubActivity_(activity.target_folder_id, folderName, entry.parentFolderName);
  return true;
}

function _syncRestoreEntry_(entry, folder, folderName, existingSub, activity, year, spreadsheet, spreadsheetFileId) {
  if (!canRestoreSyncedSub_(existingSub) || folder.isTrashed()) return false;
  const formalArchiveName = existingSub.formal_archive_name || wsSuggestFormalArchiveName_(activity, folderName);
  const targetSheetName = existingSub.target_sheet_name ||
    wsSuggestDetailSheetName_(activity, folderName, spreadsheet, entry.groupName || entry.parentFolderName);
  const restoredSub = ConfigRepository.updateSubActivityMapping({
    year: year,
    activityId: activity.activity_id,
    subActivityId: existingSub.sub_activity_id,
    folderId: folder.getId(),
    folderPath: entry.folderPath,
    targetSheetName: targetSheetName,
    formalArchiveName: formalArchiveName,
    mappingStatus: existingSub.mapping_status || wsInferMappingStatus_(folderName, formalArchiveName, targetSheetName),
    subActivityName: folderName,
    parentFolderId: entry.parentFolderId,
    parentFolderName: entry.parentFolderName,
    parentFolderPath: entry.parentFolderPath,
    spreadsheetFileId: spreadsheetFileId,
    isActive: true,
    inactiveReason: '',
    inactiveAt: ''
  });
  SpreadsheetService.ensureSubActivitySheet(activity, Object.assign({}, existingSub, restoredSub, {
    sub_activity_name: folderName
  }));
  SpreadsheetService.updateRekapSubActivityIdentity(activity, existingSub, restoredSub);
  SpreadsheetService.clearRekapSubActivityInactiveMark(activity, restoredSub);
  return true;
}

function _syncUpdateEntry_(entry, folderName, existingSub, activity, year, spreadsheet, spreadsheetFileId) {
  if (existingSub.sub_activity_name === folderName &&
      existingSub.folder_path === entry.folderPath &&
      existingSub.parent_folder_id === entry.parentFolderId &&
      existingSub.spreadsheet_file_id === spreadsheetFileId) {
    return false;
  }
  const formalArchiveName = existingSub.formal_archive_name || wsSuggestFormalArchiveName_(activity, folderName);
  const targetSheetName = existingSub.target_sheet_name ||
    wsSuggestDetailSheetName_(activity, folderName, spreadsheet, entry.groupName || entry.parentFolderName);
  const updatedSub = ConfigRepository.updateSubActivityMapping({
    year: year,
    activityId: activity.activity_id,
    subActivityId: existingSub.sub_activity_id,
    folderId: existingSub.folder_id,
    folderPath: entry.folderPath,
    targetSheetName: targetSheetName,
    formalArchiveName: formalArchiveName,
    mappingStatus: existingSub.mapping_status || wsInferMappingStatus_(folderName, formalArchiveName, targetSheetName),
    subActivityName: folderName,
    parentFolderId: entry.parentFolderId,
    parentFolderName: entry.parentFolderName,
    parentFolderPath: entry.parentFolderPath,
    spreadsheetFileId: spreadsheetFileId
  });
  SpreadsheetService.ensureSubActivitySheet(activity, updatedSub);
  SpreadsheetService.updateRekapSubActivityIdentity(activity, existingSub, updatedSub);
  return true;
}
