'use strict';

/** @private Existing spreadsheet archive adoption operations. */
const ArchiveAdoptImpl_ = {
  adoptExistingArchives: function (payload) {
    payload = payload || {};
    requireAuth_(payload);
    const dryRun = !!payload.dryRun;
    const year = Validator.requireYear(payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    const config = CacheHelper.getConfig(year);
    const archiveUser = AuthService.getCurrentUser(payload);
    const createdBy = archiveUser.displayName || archiveUser.username || '';
    const existingKeys = ConfigRepository.getArchiveLogKeyMap(year);
    const activityFilter = payload.activityId || '';
    const subFilter = payload.subActivityId || '';
    const result = {
      year: year,
      scannedSheets: 0,
      scannedRows: 0,
      imported: 0,
      skippedExisting: 0,
      missingSheets: 0,
      missingFileMatches: 0,
      dryRun: dryRun,
      byActivity: []
    };

    config.activities.forEach(function (activity) {
      if (activityFilter && activity.activity_id !== activityFilter) return;
      const subActivities = config.subActivities.filter(function (sub) {
        return sub.activity_id === activity.activity_id &&
          (!subFilter || sub.sub_activity_id === subFilter);
      });
      const activityResult = {
        activityId: activity.activity_id,
        activityName: activity.activity_name,
        scannedRows: 0,
        imported: 0,
        skippedExisting: 0,
        missingSheets: 0,
        missingFileMatches: 0,
        subActivities: []
      };

      subActivities.forEach(function (subActivity) {
        const subResult = _adoptSubActivity_(
          activity, subActivity, result, activityResult, existingKeys, year, createdBy, dryRun
        );
        activityResult.subActivities.push(subResult);
      });

      result.byActivity.push(activityResult);
    });

    if (!dryRun) CacheHelper.invalidate(year);
    return result;
  }
};

function _adoptSubActivity_(activity, subActivity, result, activityResult, existingKeys, year, createdBy, dryRun) {
  const listing = SpreadsheetService.listExistingArchiveRows(activity, subActivity);
  result.scannedSheets++;
  const subResult = {
    subActivityId: subActivity.sub_activity_id,
    subActivityName: subActivity.sub_activity_name,
    sheetName: listing.sheetName || '',
    scannedRows: 0,
    importable: 0,
    skippedExisting: 0,
    missingFileMatches: 0,
    missingSheet: !!listing.missingSheet
  };
  if (listing.missingSheet) {
    result.missingSheets++;
    activityResult.missingSheets++;
    return subResult;
  }

  if (!dryRun) {
    try {
      SpreadsheetService.updateRekapSummary(activity, subActivity, {});
    } catch (summaryError) {
      console.warn(
        'adoptExistingArchives: gagal refresh rangkuman ' +
        subActivity.sub_activity_name + ': ' + summaryError.message
      );
    }
  }

  // Build file index once per sub-activity and batch log writes to avoid N+1 sheet appends.
  const fileIndex = listing.rows.length ? buildArchiveFileIndex_(subActivity.folder_id) : null;
  const pendingLogs = [];
  listing.rows.forEach(function (row) {
    _adoptRow_(
      row, listing, activity, subActivity, result, activityResult, subResult,
      existingKeys, year, createdBy, dryRun, fileIndex, pendingLogs
    );
  });

  if (!dryRun && pendingLogs.length > 0) {
    if (typeof ConfigRepository.appendArchiveLogsBulk === 'function') {
      ConfigRepository.appendArchiveLogsBulk(pendingLogs);
    } else {
      pendingLogs.forEach(function (logEntry) {
        ConfigRepository.appendArchiveLog(logEntry);
      });
    }
  }
  return subResult;
}

function _adoptRow_(
  row, listing, activity, subActivity, result, activityResult, subResult,
  existingKeys, year, createdBy, dryRun, fileIndex, pendingLogs
) {
  result.scannedRows++;
  activityResult.scannedRows++;
  subResult.scannedRows++;

  const sheetKey = detailArchiveRowKey_(
    listing.spreadsheetId, activity.activity_id, subActivity.sub_activity_id, row.rowNumber
  );
  const finalFileName = row.metadata.lokasi_simpan || row.metadata.uraian_informasi_item || '';
  const finalFileMatch = row.fileId
    ? (fileIndex && fileIndex.byId ? fileIndex.byId[row.fileId] : null)
    : lookupArchiveFile_(fileIndex, finalFileName);
  const fileId = row.fileId || (finalFileMatch ? finalFileMatch.file.getId() : '');
  if (fileId ? existingKeys['file:' + fileId] : existingKeys[sheetKey]) {
    result.skippedExisting++;
    activityResult.skippedExisting++;
    subResult.skippedExisting++;
    return;
  }

  const finalFile = finalFileMatch ? finalFileMatch.file : null;
  const targetFolderInfo = finalFileMatch ? finalFileMatch.folderInfo : null;
  if (!finalFile && finalFileName) {
    result.missingFileMatches++;
    activityResult.missingFileMatches++;
    subResult.missingFileMatches++;
    if (row.fileId) return;
  }
  subResult.importable++;
  result.imported++;
  activityResult.imported++;
  if (dryRun) return;

  const archiveId = 'IMP-' + Utilities.getUuid().slice(0, 8).toUpperCase();
  const logEntry = {
    archive_id: archiveId,
    year: year,
    activity_id: activity.activity_id,
    sub_activity_id: subActivity.sub_activity_id,
    source_file_id: '',
    final_file_id: finalFile ? finalFile.getId() : '',
    final_file_name: finalFile ? finalFile.getName() : finalFileName,
    target_folder_id: targetFolderInfo ? targetFolderInfo.id : '',
    target_folder_name: targetFolderInfo ? targetFolderInfo.name : '',
    target_folder_path: targetFolderInfo ? targetFolderInfo.path : '',
    spreadsheet_file_id: listing.spreadsheetId,
    spreadsheet_row_number: row.rowNumber,
    status: STATUS.COMPLETED,
    created_at: new Date().toISOString(),
    created_by: createdBy,
    error_message: '',
    metadata_json: JSON.stringify({
      importedFromExisting: true,
      metadata: row.metadata,
      finalFileName: finalFile ? finalFile.getName() : finalFileName,
      spreadsheet: {
        spreadsheetId: listing.spreadsheetId,
        spreadsheetUrl: listing.spreadsheetUrl,
        sheetName: listing.sheetName,
        rowNumber: row.rowNumber
      }
    })
  };

  if (Array.isArray(pendingLogs)) {
    pendingLogs.push(logEntry);
  } else {
    ConfigRepository.appendArchiveLog(logEntry);
  }
  existingKeys[sheetKey] = true;
  if (finalFile) existingKeys['file:' + finalFile.getId()] = true;
}

/**
 * Walk a sub-activity folder tree once (depth <= 6) and index files by ID, exact name, and normalized name.
 * @param {string} folderId
 * @return {{exact: Object, normalized: Object, byId: Object}}
 */
function buildArchiveFileIndex_(folderId) {
  const index = { exact: {}, normalized: {}, byId: Object.create(null) };
  if (!folderId) return index;

  let rootName = 'Unknown';
  try {
    const meta = Drive.Files.get(cleanId_(folderId), { fields: 'name', supportsAllDrives: true });
    rootName = meta.name;
  } catch (e) {
    Logger.log('buildArchiveFileIndex_ root lookup failed: ' + e.message);
  }

  const stack = [{ id: cleanId_(folderId), name: rootName, path: rootName, depth: 0 }];
  while (stack.length) {
    const cur = stack.pop();
    if (cur.depth > 6) continue;

    let pageToken = null;
    do {
      let result;
      try {
        result = Drive.Files.list({
          q: "'" + cur.id + "' in parents and trashed = false",
          fields: 'nextPageToken, files(id, name, mimeType)',
          pageSize: 1000,
          pageToken: pageToken,
          supportsAllDrives: true,
          includeItemsFromAllDrives: true
        });
      } catch (e) {
        Logger.log('buildArchiveFileIndex_ list failed for ' + cur.id + ': ' + e.message);
        break;
      }

      const items = result.files || [];
      for (let i = 0; i < items.length; i++) {
        const item = items[i];
        if (item.mimeType === 'application/vnd.google-apps.folder') {
          stack.push({
            id: item.id,
            name: item.name,
            path: cur.path + ' > ' + item.name,
            depth: cur.depth + 1
          });
        } else {
          const entry = {
            file: {
              getId: function () { return item.id; },
              getName: function () { return item.name; }
            },
            folderInfo: { id: cur.id, name: cur.name, path: cur.path }
          };
          index.byId[item.id] = entry;
          if (!(item.name in index.exact)) index.exact[item.name] = entry;
          const norm = normalizeFileLookupName_(item.name);
          if (norm && !(norm in index.normalized)) index.normalized[norm] = entry;
        }
      }
      pageToken = result.nextPageToken;
    } while (pageToken);
  }
  return index;
}

function lookupArchiveFile_(index, fileName) {
  if (!index || !fileName) return null;
  if (index.exact[fileName]) return index.exact[fileName];
  const norm = normalizeFileLookupName_(fileName);
  if (norm && index.normalized[norm]) return index.normalized[norm];
  return null;
}
