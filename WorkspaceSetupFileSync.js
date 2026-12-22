'use strict';

function isImportableExistingArchiveFileName_(fileName) {
  const name = String(fileName || '').replace(/\.[a-z0-9]+$/i, '').trim();
  return /^(?:\d{1,4}\.?\s*\([^)]+\)|\d{1,4}\.\s*\S)/.test(name);
}

function extractDriveFileIdFromDetailValue_(value) {
  const match = String(value || '').match(/(?:\/d\/|[?&]id=)([-\w]{25,})/);
  return match ? match[1] : '';
}

function buildExistingDetailSyncIndex_(listing) {
  const index = { byFileId: Object.create(null), byItemNumber: {}, unlinkedNames: new Set() };
  (listing && listing.rows || []).forEach(function (row) {
    const metadata = row.metadata || {};
    const fileId = row.fileId || extractDriveFileIdFromDetailValue_(metadata.lokasi_simpan);
    if (fileId) index.byFileId[fileId] = row;
    else if (metadata.lokasi_simpan) index.unlinkedNames.add(String(metadata.lokasi_simpan).trim());
    const rawItemNumber = String(metadata.nomor_item_arsip || '').trim();
    if (!rawItemNumber) return;
    try {
      index.byItemNumber[normalizeArchiveItemNumber_(rawItemNumber)] = row;
    } catch (e) {
      console.warn('Skipped non-numeric archive item number during index build:', rawItemNumber, e);
    }
  });
  return index;
}

function resolveExistingArchiveSyncAction_(existingLog, existingDetailRow) {
  if (existingLog && existingDetailRow) return 'SKIP';
  if (existingLog) return 'REPAIR_ROW';
  if (existingDetailRow) return 'REPAIR_LOG';
  return 'IMPORT_NEW';
}

function buildSyncedArchiveLog_(year, activity, subActivity, fileInfo, metadata, writeResult) {
  return {
    archive_id: 'SYNC-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
    year: year,
    activity_id: activity.activity_id,
    sub_activity_id: subActivity.sub_activity_id,
    source_file_id: '',
    final_file_id: fileInfo.id,
    final_file_name: fileInfo.name,
    target_folder_id: subActivity.folder_id,
    target_folder_name: subActivity.sub_activity_name || subActivity.folder_path,
    target_folder_path: '',
    spreadsheet_file_id: writeResult.spreadsheetId,
    spreadsheet_row_number: writeResult.rowNumber,
    status: STATUS.COMPLETED,
    created_at: new Date().toISOString(),
    created_by: 'system',
    error_message: '',
    metadata_json: JSON.stringify({
      importedFromExisting: true,
      metadata: metadata,
      finalFileName: fileInfo.name
    })
  };
}

function buildSyncedArchiveLogUpdates_(logRow) {
  return {
    year: logRow.year,
    activity_id: logRow.activity_id,
    sub_activity_id: logRow.sub_activity_id,
    final_file_id: logRow.final_file_id,
    final_file_name: logRow.final_file_name,
    target_folder_id: logRow.target_folder_id,
    target_folder_name: logRow.target_folder_name,
    target_folder_path: logRow.target_folder_path,
    spreadsheet_file_id: logRow.spreadsheet_file_id,
    spreadsheet_row_number: logRow.spreadsheet_row_number,
    status: logRow.status,
    error_message: '',
    metadata_json: logRow.metadata_json
  };
}

function wsSyncExistingFilesInFolder_(year, report, startTime) {
  const config = CacheHelper.getConfig(year);
  const existingKeys = ConfigRepository.getArchiveLogKeyMap(year);
  const linkedFiles = new Map();
  const allLogsToAppend = [];
  const allLogUpdates = [];
  const HARD_BUDGET_MS = 4.5 * 60 * 1000;
  let timeLimitReached = false;
  let totalSynced = 0;
  let imported = 0;
  let repairedRows = 0;
  let repairedLogs = 0;
  let skippedExisting = 0;
  let skippedInvalidName = 0;
  let conflicts = 0;
  let scanErrors = 0;

  config.activities.forEach(function (activity) {
    if (timeLimitReached) return;
    const subActivities = config.subActivities.filter(function (sub) {
      return sub.activity_id === activity.activity_id;
    });

    subActivities.forEach(function (subActivity) {
      if (timeLimitReached) return;
      if (startTime && (Date.now() - startTime) > HARD_BUDGET_MS) {
        timeLimitReached = true;
        return;
      }

      const detailListing = SpreadsheetService.listExistingArchiveRows(activity, subActivity);
      const detailIndex = buildExistingDetailSyncIndex_(detailListing);
      const pendingItemNumbers = Object.assign({}, detailIndex.byItemNumber);
      const hashes = new Set();
      let refreshSummary = false;
      let pageToken = null;

      do {
        if (startTime && (Date.now() - startTime) > HARD_BUDGET_MS) {
          timeLimitReached = true;
          break;
        }

        let result;
        try {
          result = Drive.Files.list({
            q: "'" + subActivity.folder_id + "' in parents and trashed = false and mimeType != 'application/vnd.google-apps.folder'",
            fields: 'nextPageToken, incompleteSearch, files(id, name, mimeType, webViewLink, sha256Checksum)',
            pageSize: 1000,
            pageToken: pageToken,
            supportsAllDrives: true,
            includeItemsFromAllDrives: true
          });
          if (result.incompleteSearch || !Array.isArray(result.files)) throw new Error('Daftar Drive belum lengkap.');
        } catch (error) {
          scanErrors++;
          wsPushReport_(report, 'warning', 'Gagal membaca folder ' + subActivity.sub_activity_name + ': ' + error.message);
          break;
        }

        const metadataList = [];
        const filesToWrite = [];
        const candidates = !pageToken && result.nextPageToken ? archiveFolderChecksums_(subActivity.folder_id) : result.files;
        candidates.forEach(file => {
          if (file.sha256Checksum && detailIndex.byFileId[file.id]) hashes.add(file.sha256Checksum);
        });
        (result.files || []).forEach(function (file) {
          if (file.mimeType === 'application/vnd.google-apps.shortcut') return;
          if (!isImportableExistingArchiveFileName_(file.name)) {
            skippedInvalidName++;
            return;
          }

          const metadata = MetadataService.parseExistingFileName(file.name, activity, subActivity);
          metadata.lokasi_simpan = file.name;
          metadata._lokasi_simpan_url = file.webViewLink || ('https://drive.google.com/file/d/' + file.id + '/view');
          if (String(metadata.uraian_informasi_item || '').trim().length < 3) {
            skippedInvalidName++;
            return;
          }

          let itemNumber;
          try {
            itemNumber = normalizeArchiveItemNumber_(metadata.nomor_item_arsip);
          } catch (error) {
            conflicts++;
            wsPushReport_(report, 'warning', file.name + ': ' + error.message);
            return;
          }

          const log = existingKeys['file:' + file.id];
          const existingLog = log && log.status !== STATUS.FAILED ? log : null;
          const existingDetailRow = detailIndex.byFileId[file.id] || null;
          const action = resolveExistingArchiveSyncAction_(existingLog, existingDetailRow);
          if (existingLog && (detailListing.missingSheet || log.syncConflict || !log.archive_id || Number(log.year) !== Number(year) ||
              !log.activity_id || log.activity_id !== activity.activity_id ||
              !log.sub_activity_id || log.sub_activity_id !== subActivity.sub_activity_id ||
              !log.target_folder_id || cleanId_(log.target_folder_id) !== cleanId_(subActivity.folder_id) ||
              !log.spreadsheet_file_id || cleanId_(log.spreadsheet_file_id) !== cleanId_(detailListing.spreadsheetId) ||
              (action === 'REPAIR_ROW' && !canRestoreDetailRow_(linkedFiles, detailListing.spreadsheetId, file.id)))) {
            conflicts++;
            wsPushReport_(report, 'warning', 'Tujuan arsip tidak dapat dipastikan. Periksa log berkas: ' + file.name);
            return;
          }
          if (action === 'SKIP') {
            skippedExisting++;
            return;
          }

          if (existingDetailRow) {
            const logRow = buildSyncedArchiveLog_(year, activity, subActivity, file, metadata, {
              spreadsheetId: detailListing.spreadsheetId,
              rowNumber: existingDetailRow.rowNumber
            });
            allLogsToAppend.push(logRow);
            existingKeys['file:' + file.id] = logRow;
            repairedLogs++;
            totalSynced++;
            refreshSummary = true;
            return;
          }

          if (detailIndex.unlinkedNames.has(file.name.trim()) ||
              (file.sha256Checksum && hashes.has(file.sha256Checksum))) {
            conflicts++;
            wsPushReport_(report, 'warning', 'Periksa berkas yang mungkin sudah tercatat: ' + file.name);
            return;
          }
          if (pendingItemNumbers[itemNumber]) {
            conflicts++;
            wsPushReport_(
              report,
              'warning',
              subActivity.sub_activity_name + ': Nomor Item Arsip ' + itemNumber +
                ' dipakai lebih dari satu file. File "' + file.name + '" tidak ditulis.'
            );
            return;
          }

          if (file.sha256Checksum) hashes.add(file.sha256Checksum);
          pendingItemNumbers[itemNumber] = { pendingFileId: file.id };
          metadataList.push(metadata);
          filesToWrite.push({ file: file, existingLog: existingLog, action: action });
        });

        if (metadataList.length) {
          const writeResults = withLock_(function () {
            const rows = SpreadsheetService.appendArchiveRowsBulk(activity, subActivity, metadataList);
            const rekap = refreshArchiveRekap_(activity, subActivity, {});
            if (rekap.warning) wsPushReport_(report, 'warning', subActivity.sub_activity_name + ': ' + rekap.warning);
            return rows;
          });

          filesToWrite.forEach(function (entry, index) {
            const logRow = buildSyncedArchiveLog_(
              year,
              activity,
              subActivity,
              entry.file,
              metadataList[index],
              writeResults[index]
            );
            if (entry.action === 'REPAIR_ROW') {
              allLogUpdates.push({
                archiveId: entry.existingLog.archive_id,
                updates: buildSyncedArchiveLogUpdates_(logRow)
              });
              repairedRows++;
            } else {
              allLogsToAppend.push(logRow);
              imported++;
            }
            existingKeys['file:' + entry.file.id] = logRow;
            totalSynced++;
          });
          refreshSummary = false;
        }

        pageToken = result.nextPageToken;
      } while (pageToken);

      if (refreshSummary) {
        withLock_(function () {
          const rekap = refreshArchiveRekap_(activity, subActivity, {});
          if (rekap.warning) wsPushReport_(report, 'warning', subActivity.sub_activity_name + ': ' + rekap.warning);
        });
      }
    });
  });

  if (allLogUpdates.length) ConfigRepository.updateArchiveLogsBulk(allLogUpdates);
  if (allLogsToAppend.length) ConfigRepository.appendArchiveLogsBulk(allLogsToAppend);

  if (timeLimitReached) {
    wsPushReport_(report, 'warning', 'Waktu eksekusi hampir habis. Jalankan sinkronisasi ulang untuk melanjutkan.');
  }
  if (totalSynced > 0) {
    wsPushReport_(
      report,
      'created',
      'Sinkronisasi selesai: ' + imported + ' file baru, ' + repairedRows +
        ' baris dipulihkan, ' + repairedLogs + ' log dipulihkan.'
    );
  }

  return {
    totalSynced: totalSynced,
    imported: imported,
    repairedRows: repairedRows,
    repairedLogs: repairedLogs,
    skippedExisting: skippedExisting,
    skippedInvalidName: skippedInvalidName,
    conflicts: conflicts,
    scanErrors: scanErrors,
    timeLimitReached: timeLimitReached
  };
}
