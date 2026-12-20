'use strict';

/** TTL for pending copy markers created in stepped archive uploads (1 hour). */
const PENDING_COPY_TTL_MS = 60 * 60 * 1000;
const PENDING_COPY_PREFIX = 'pendcopy_';

/**
 * Resolve year, config, activity, and subActivity from request payload.
 * @param {Object} payload
 * @return {{year: number, config: Object, activity: Object, subActivity: Object}}
 */
function _resolveArchiveContext_(payload) {
  payload = payload || {};
  const year = Validator.requireYear(payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
  Validator.requireString(payload.activityId, 'Activity ID');
  Validator.requireString(payload.subActivityId, 'Sub Activity ID');
  const config = CacheHelper.getConfig(year);
  const activity = ConfigService.findActivity(config, payload.activityId);
  if (!activity) throw new Error('Kegiatan tidak ditemukan.');
  const subActivity = ConfigService.findSubActivity(config, payload.activityId, payload.subActivityId);
  if (!subActivity) throw new Error('Sub-kegiatan tidak ditemukan.');
  return { year: year, config: config, activity: activity, subActivity: subActivity };
}

function getArchiveTargetFolderInfo_(folder) {
  if (!folder) return null;
  return {
    id: folder.getId(),
    name: folder.getName(),
    path: buildFolderPathForLog_(folder)
  };
}

function buildFolderPathForLog_(folder) {
  const names = [];
  let current = folder;
  let guard = 0;
  while (current && guard < 12) {
    names.unshift(current.getName());
    const parents = current.getParents();
    if (!parents.hasNext()) break;
    current = parents.next();
    guard++;
  }
  return names.join(' > ');
}

function normalizeFileLookupName_(value) {
  return String(value || '').toLowerCase().replace(/\s+/g, ' ').trim();
}

/**
 * Mark a file created in step 2 (copyFile) as pending so maintenance can sweep
 * unlogged orphans if step 3 (writeAndLog) never completes.
 */
function _recordPendingCopy_(fileId, sourceFileId) {
  if (!fileId) return;
  const kind = sourceFileId && fileId !== sourceFileId ? 'copy:' : 'source:';
  PropertiesService.getScriptProperties().setProperty(PENDING_COPY_PREFIX + fileId, kind + Date.now());
}

function _requirePendingCopy_(fileId) {
  const id = cleanId_(fileId);
  if (!id) throw accessDeniedError_('FINAL_COPY_ID', 'Salinan final tidak valid.');
  const marker = PropertiesService.getScriptProperties().getProperty(PENDING_COPY_PREFIX + id);
  if (!marker) {
    throw accessDeniedError_('FINAL_COPY_TOKEN', 'Salinan final tidak terdaftar sebagai hasil proses arsip.');
  }
  return marker;
}

/**
 * Sweep expired pending copies that were never logged in archive_log.
 * Logged files and non-copy source markers are never trashed.
 * @return {number} Count of trashed orphan copies.
 */
function sweepOrphanPendingCopies_() {
  const props = PropertiesService.getScriptProperties();
  const all = props.getProperties();
  const now = Date.now();
  let swept = 0;
  Object.keys(all).forEach(function (key) {
    if (key.indexOf(PENDING_COPY_PREFIX) !== 0) return;
    const marker = all[key];
    const ts = Number(marker.split(':').pop()) || 0;
    if (now - ts < PENDING_COPY_TTL_MS) return;
    const fileId = key.substring(PENDING_COPY_PREFIX.length);
    try {
      withLock_(function () {
        if (props.getProperty(key) !== marker) return;
        if (marker.startsWith('copy:') && ts > 0) {
          const logged = ConfigRepository.getArchiveLogByFileId(fileId);
          if (!logged || !logged.archive_id) {
            DriveApp.getFileById(fileId).setTrashed(true);
            swept++;
          }
        }
        props.deleteProperty(key);
      });
    } catch (e) {
      console.warn('sweepOrphanPendingCopies_: pembersihan ditunda: ' + e.message);
    }
  });
  return swept;
}

function archiveRegistrationIndex_(activity, subActivity) {
  const listing = SpreadsheetService.listExistingArchiveRows(activity, subActivity);
  const index = buildExistingDetailSyncIndex_(listing);
  index.logs = ConfigRepository.getArchiveLogFileIdMap(true);
  index.spreadsheetId = listing.spreadsheetId;
  index.missingSheet = !!listing.missingSheet;
  return index;
}

function archiveRegistrationState_(index, file) {
  if (index.missingSheet) return 'UNKNOWN';
  const logged = !!index.logs[file.id];
  if (index.byFileId[file.id]) return logged ? 'REGISTERED' : 'DETAIL_ONLY';
  if (logged || index.unlinkedNames.has(String(file.name || '').trim())) return 'CHECK';
  return 'MISSING';
}

function inspectArchiveFile_(fileId, targetFolderId) {
  const info = Drive.Files.get(cleanId_(fileId), {
    fields: 'id,name,parents,trashed,mimeType,sha256Checksum',
    supportsAllDrives: true
  });
  if (!info || info.trashed || !ALLOWED_MIME_TYPES.includes(info.mimeType)) {
    throw new Error('Berkas tidak tersedia atau jenisnya tidak didukung.');
  }
  return Object.assign(info, { inTarget: (info.parents || []).includes(cleanId_(targetFolderId)) });
}

function archiveFolderChecksums_(targetFolderId) {
  return listAllChildren_(
    "'" + cleanId_(targetFolderId) + "' in parents and trashed = false and mimeType != 'application/vnd.google-apps.folder'",
    'nextPageToken, files(id,sha256Checksum)'
  );
}

function checkArchiveContent_(info, targetFolderId, index) {
  if (!info.sha256Checksum) return;
  const files = archiveFolderChecksums_(targetFolderId);
  const duplicate = files.some(function (file) {
    return file.id !== info.id &&
      file.sha256Checksum === info.sha256Checksum &&
      (!index || index.byFileId[file.id] || index.logs[file.id]);
  });
  if (duplicate) {
    const duplicateError = new Error(
      'Isi berkas identik dengan file lain di folder ini. Periksa Riwayat atau pilih Pulihkan pada file yang belum tercatat.'
    );
    duplicateError.errorCode = 'ARCHIVE_DUPLICATE';
    throw duplicateError;
  }
}

function verifyArchiveDestination_(info, targetFolderId, activity, subActivity, allowIdenticalContent) {
  if (!info.inTarget) throw new Error('Lokasi berkas berubah. Segarkan folder arsip.');
  const index = archiveRegistrationIndex_(activity, subActivity);
  const status = archiveRegistrationState_(index, info);
  if (status !== 'MISSING') {
    const conflict = new Error(
      'Berkas sudah tercatat atau statusnya belum pasti. Periksa lembar detail dan Riwayat.'
    );
    conflict.errorCode = 'ARCHIVE_WRITE_UNCERTAIN';
    throw conflict;
  }
  if (!allowIdenticalContent) checkArchiveContent_(info, targetFolderId, index);
}

function repairArchiveHistory_(payload, ctx) {
  const actor = requireAuth_(payload);
  const activity = ctx.activity;
  const subActivity = ctx.subActivity;
  const year = ctx.year;
  const folderId = payload.targetFolderId || subActivity.folder_id;
  Validator.requireId(payload.sourceFileId, 'File ID');
  requireWithinWorkspace_(folderId, year, [subActivity.folder_id]);
  return withLock_(function () {
    const file = inspectArchiveFile_(payload.sourceFileId, folderId);
    const index = archiveRegistrationIndex_(activity, subActivity);
    if (!file.inTarget || archiveRegistrationState_(index, file) !== 'DETAIL_ONLY') {
      throw new Error('Status berkas berubah. Segarkan folder sebelum memulihkan riwayat.');
    }
    const row = index.byFileId[file.id];
    const log = buildSyncedArchiveLog_(year, activity, subActivity, file, row.metadata, {
      spreadsheetId: index.spreadsheetId,
      rowNumber: row.rowNumber
    });
    log.target_folder_id = folderId;
    log.target_folder_name = DriveApp.getFolderById(folderId).getName();
    log.created_by = actor.displayName || actor.username;
    ConfigRepository.appendArchiveLog(log);
    CacheHelper.invalidate(year);
    return { archiveId: log.archive_id, status: STATUS.COMPLETED };
  }, 30000);
}

function _archiveExtractSavedItemNumber_(metadataJson) {
  if (!metadataJson) return '';
  try {
    const parsed = JSON.parse(metadataJson);
    if (parsed && parsed.metadata && parsed.metadata.nomor_item_arsip) {
      return parsed.metadata.nomor_item_arsip;
    }
  } catch (e) {
    Logger.log('_archiveExtractSavedItemNumber_ parse failed: ' + e.message);
  }
  return '';
}

function _archiveLogFailure_(entry, year) {
  try {
    ConfigRepository.appendArchiveLog(Object.assign({
      target_folder_name: '',
      target_folder_path: '',
      spreadsheet_file_id: '',
      spreadsheet_row_number: '',
      status: STATUS.FAILED,
      created_at: new Date().toISOString()
    }, entry));
    CacheHelper.invalidate(year);
  } catch (logError) {
    console.warn('Pencatatan kegagalan arsip tertunda: ' + logError.message);
  }
}
