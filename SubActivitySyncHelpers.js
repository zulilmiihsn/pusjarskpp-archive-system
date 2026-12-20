'use strict';

/**
 * SubActivitySyncHelpers — Shared global helper functions for sub-activity sync,
 * folder membership verification, rekap pointer persistence, and missing-folder deactivation.
 */

function buildSyncSubActivityEntries_(targetFolder, activity) {
  return wsBuildLeafSubActivityEntries_('', [], targetFolder, activity).map(function (entry) {
    return Object.assign({}, entry, {
      folderPath: String(entry.folderPath || '').replace(/^\s*>\s*/, ''),
      parentFolderPath: String(entry.parentFolderPath || '').replace(/^\s*>\s*/, '')
    });
  });
}

function persistRekapRowNumber_(year, activity, subActivity, rekapResult) {
  if (!rekapResult || !rekapResult.rowNumber || !subActivity || subActivity.rekap_row_number) return null;
  return ConfigRepository.updateSubActivityMapping({
    year: year,
    activityId: activity.activity_id,
    subActivityId: subActivity.sub_activity_id,
    folderId: subActivity.folder_id,
    folderPath: subActivity.folder_path,
    targetSheetName: subActivity.target_sheet_name,
    formalArchiveName: subActivity.formal_archive_name,
    noFolder: subActivity.no_folder,
    defaultKodeKlasifikasi: subActivity.default_kode_klasifikasi,
    mappingStatus: subActivity.mapping_status,
    mappingNote: subActivity.mapping_note,
    rekapRowNumber: rekapResult.rowNumber,
    subActivityName: subActivity.sub_activity_name,
    parentFolderId: subActivity.parent_folder_id,
    parentFolderName: subActivity.parent_folder_name,
    parentFolderPath: subActivity.parent_folder_path,
    spreadsheetFileId: subActivity.spreadsheet_file_id
  });
}

function _syncResolveSpreadsheet_(activity, year) {
  const ss = wsResolveSpreadsheetForSubActivity_(activity, '', year, null, '');
  if (ss && ss.getId() !== activity.spreadsheet_file_id) {
    ConfigRepository.updateActivityMapping({
      year: year,
      activityId: activity.activity_id,
      spreadsheetFileId: ss.getId()
    });
    activity.spreadsheet_file_id = ss.getId();
    return true;
  }
  return false;
}

function confirmedOutsideActivity_(folderId, targetId) {
  if (!folderId || !targetId || folderId === targetId) return false;
  try {
    let folder = DriveApp.getFolderById(folderId);
    const visited = new Set();
    while (folder) {
      const id = folder.getId();
      if (id === targetId || visited.has(id)) return false;
      if (folder.isTrashed()) return true;
      visited.add(id);
      const parents = folder.getParents();
      if (!parents.hasNext()) return id === DriveApp.getRootFolder().getId();
      folder = parents.next();
      if (parents.hasNext()) return false;
    }
  } catch (error) {
    console.warn('Status folder belum terkonfirmasi. Pemetaan dipertahankan.');
  }
  return false;
}

function _syncDeactivateMissing_(year, activity, existingSubs, liveFolderIds, migratedHeirIds) {
  migratedHeirIds = migratedHeirIds || {};
  const deletedIds = existingSubs
    .filter(function (sub) {
      if (!sub.folder_id) return false;
      if (!isTrue_(sub.is_active)) return false;
      if (liveFolderIds.indexOf(sub.folder_id) !== -1) return false;
      if (migratedHeirIds[sub.folder_id]) return false;
      return confirmedOutsideActivity_(sub.folder_id, activity.target_folder_id);
    })
    .map(function (sub) { return sub.folder_id; });
  if (deletedIds.length === 0) return false;

  const removed = ConfigRepository.deactivateSubActivityRows(
    year, activity.activity_id, deletedIds, SUB_ACTIVITY_INACTIVE_REASON.DRIVE_MISSING
  );
  existingSubs.forEach(function (sub) {
    if (deletedIds.indexOf(sub.folder_id) !== -1) {
      SpreadsheetService.markRekapSubActivityInactive(activity, sub, SUB_ACTIVITY_INACTIVE_REASON.DRIVE_MISSING);
    }
  });
  return removed > 0;
}

function canRestoreSyncedSub_(sub) {
  const inactiveReason = String(sub.inactive_reason || '');
  return inactiveReason === SUB_ACTIVITY_INACTIVE_REASON.DRIVE_MISSING ||
    inactiveReason === SUB_ACTIVITY_INACTIVE_REASON.DRIVE_TRASHED ||
    inactiveReason === 'MANUAL_REPAIR' ||
    inactiveReason === 'RE_LINKED';
}

function resolveDokumenActivityFolder_(year, targetFolderName) {
  try {
    const persuratan = DriveApp.getFolderById(CacheHelper.getConfig(year).years[0].persuratan_year_folder_id)
      .getParents().next();
    const naskahDinas = persuratan.getParents().next();
    const docRoot = naskahDinas.getFoldersByName('2. Dokumen').next();
    const docYear = docRoot.getFoldersByName('Tahun ' + year).next();
    return docYear.getFoldersByName(targetFolderName).next();
  } catch (e) {
    console.warn('Dokumen mirror folder not resolved for "' + targetFolderName + '": ' + e.message);
    return null;
  }
}

function moveDriveFilesToNewFolder_(oldParentId, newParentId) {
  let pageToken = null;
  do {
    let result;
    try {
      result = Drive.Files.list({
        q: "'" + oldParentId + "' in parents and mimeType != 'application/vnd.google-apps.folder' and trashed = false",
        fields: 'nextPageToken, files(id)',
        pageSize: 1000,
        pageToken: pageToken,
        supportsAllDrives: true,
        includeItemsFromAllDrives: true
      });
    } catch (e) {
      console.warn('Failed to list files in folder ' + oldParentId + ': ' + e.message);
      break;
    }
    const items = result.files || [];
    for (let i = 0; i < items.length; i++) {
      try {
        Drive.Files.update({}, items[i].id, null, {
          addParents: newParentId,
          removeParents: oldParentId,
          supportsAllDrives: true
        });
      } catch (e) {
        console.warn('Failed to move file ' + items[i].id + ': ' + e.message);
      }
    }
    pageToken = result.nextPageToken;
  } while (pageToken);
}
