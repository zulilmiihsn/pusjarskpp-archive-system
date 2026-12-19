'use strict';
// Clasp sync trigger

/**
 * Entrypoint: serve SPA shell.
 * @return {GoogleAppsScript.HTML.HtmlOutput}
 */
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Portal Arsip PUSJARSKPP')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

/**
 * Load partial HTML file for <?!= include_() ?>.
 * @param {string} filename
 * @return {string} Raw HTML content
 */
function include_(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Strip internal infrastructure details from error messages.
 * Prevents leaking Drive IDs, spreadsheet IDs, stack traces, etc.
 * @param {string} message
 * @return {string}
 */
function sanitizeError_(message) {
  if (!message) return 'Terjadi kesalahan tidak dikenal.';
  let msg = String(message);
  // Strip Google Drive / Spreadsheet IDs (25+ char base64url-like strings).
  // Ambang disamakan dengan cleanId_ ({25,}) agar ID 25-32 char tidak lolos.
  msg = msg.replace(/\b[A-Za-z0-9_-]{25,}\b/g, '[ID]');
  // Strip URLs before file paths; otherwise "//host/path" could be
  // consumed by the path regex and leave the scheme visible.
  msg = msg.replace(/https?:\/\/[^\s"']+/g, '[URL]');
  // Strip file paths
  msg = msg.replace(/(?:\/|[A-Z]:\\)[^\s"']+/g, '[path]');
  // Strip stack traces
  msg = msg.replace(/\n\s*at\s+.+/g, '');
  if (msg.length > 500) msg = msg.slice(0, 500) + '...';
  return msg;
}

/**
 * Determine error code from error message content.
 * @param {string} msg
 * @return {string}
 */
function getErrorCode_(errorOrMessage) {
  if (errorOrMessage && errorOrMessage.errorCode) return errorOrMessage.errorCode;
  const raw = errorOrMessage && errorOrMessage.message ? errorOrMessage.message : errorOrMessage;
  const m = String(raw || '').toLowerCase();
  if (m.indexOf('sesi login') >= 0 || m.indexOf('sesi telah berakhir') >= 0) return 'AUTH_ERROR';
  if (m.indexOf('akses ditolak') >= 0 || m.indexOf('akses tidak ditemukan') >= 0 || m.indexOf('hanya admin') >= 0 || m.indexOf('access denied') >= 0 || m.indexOf('permission') >= 0 || m.indexOf('while accessing') >= 0) return 'ACCESS_DENIED';
  if (m.indexOf('terlalu banyak percobaan') >= 0) return 'RATE_LIMIT_ERROR';
  if (m.indexOf('wajib diisi') >= 0 || m.indexOf('tidak valid') >= 0 || m.indexOf('harus berupa teks') >= 0) return 'VALIDATION_ERROR';
  if (m.indexOf('tidak ditemukan') >= 0) return 'NOT_FOUND_ERROR';
  if (m.indexOf('sedang sibuk') >= 0 || m.indexOf('lock') >= 0) return 'LOCK_ERROR';
  if (m.indexOf('limit') >= 0 || m.indexOf('quota') >= 0 || m.indexOf('timeout') >= 0) return 'QUOTA_ERROR';
  return 'INTERNAL_ERROR';
}

/**
 * Wrap a GAS-callable action in {success, data|error, errorCode}.
 * Every public API function uses this for uniform error handling.
 * @param {function(): *} action
 * @return {{success: boolean, data?: *, error?: string, errorCode?: string}}
 */
function wrapApi_(action) {
  if (typeof resetRequestPortalUser_ === 'function') resetRequestPortalUser_();
  const requestContext = typeof beginApiRequestContext_ === 'function'
    ? beginApiRequestContext_()
    : null;
  try {
    const data = action();
    try { if (typeof logSlowApiRequest_ === 'function') logSlowApiRequest_(requestContext); } catch (_) {}
    return {
      success: true,
      data: data,
      requestId: requestContext && requestContext.requestId ? requestContext.requestId : ''
    };
  } catch (error) {
    console.error(error.message);
    const errorCode = getErrorCode_(error);
    let clientMessage = error.message;
    if (errorCode === 'ACCESS_DENIED' && typeof logAccessDiagnostic_ === 'function') {
      const diagnostic = logAccessDiagnostic_(error);
      clientMessage = formatAccessDeniedMessage_(error, diagnostic);
    }
    try {
      if (typeof logFailedApiRequest_ === 'function') {
        logFailedApiRequest_(requestContext, error, errorCode);
      }
    } catch (_) {}
    const sanitizedMsg = sanitizeError_(clientMessage);
    return {
      success: false,
      error: sanitizedMsg,
      errorCode: errorCode,
      requestId: requestContext && requestContext.requestId ? requestContext.requestId : ''
    };
  } finally {
    try { if (typeof finishApiRequestContext_ === 'function') finishApiRequestContext_(); } catch (_) {}
  }
}

function getBootstrap(payload) {
  return wrapApi_(() => WorkspaceController.getClientBootstrap(payload || {}));
}

/**
 * Lazy-load aset dekoratif berat (background gedung & ornamen) di luar payload
 * HTML awal. Dipanggil client hanya saat toggle background aktif.
 * @return {{success: boolean, data?: {gedungUtama: string, ornamen: string}, error?: string}}
 */
function getDecorativeAssets() {
  return wrapApi_(() => JSON.parse(HtmlService.createHtmlOutputFromFile('ClientAssetsHeavy').getContent()));
}

function saveSettings(payload) {
  return wrapApi_(() => WorkspaceController.saveSettings(payload));
}

function installMaintenanceTrigger(payload) {
  return wrapApi_(() => WorkspaceController.installMaintenanceTrigger(payload || {}));
}

function getArchiveMetadataDefaults(payload) {
  return wrapApi_(() => ArchiveController.getArchiveMetadataDefaults(payload || {}));
}

function getArchiveMetadata(payload) {
  return wrapApi_(() => ArchiveController.getArchiveMetadata(payload || {}));
}

function saveDraftToLog(payload) {
  return wrapApi_(() => ArchiveController.saveDraftToLog(payload));
}

function deleteDraft(payload) {
  return wrapApi_(() => ArchiveController.deleteDraft(payload));
}

function finalizeArchive(payload) {
  return wrapApi_(() => ArchiveController.finalizeArchive(payload));
}

function archiveStep_validate(payload) {
  return wrapApi_(() => ArchiveController.archiveStep_validate(payload || {}));
}

function archiveStep_copyFile(payload) {
  return wrapApi_(() => ArchiveController.archiveStep_copyFile(payload || {}));
}

function archiveStep_writeAndLog(payload) {
  return wrapApi_(() => ArchiveController.archiveStep_writeAndLog(payload || {}));
}

function validateArchiveFields(payload) {
  return wrapApi_(() => ArchiveController.validateArchiveFields(payload || {}));
}

function editMetadata(payload) {
  return wrapApi_(() => ArchiveController.editMetadata(payload || {}));
}

function adoptExistingArchives(payload) {
  return wrapApi_(() => ArchiveController.adoptExistingArchives(payload || {}));
}

function previewExistingArchives(payload) {
  payload = payload || {};
  payload.dryRun = true;
  return wrapApi_(() => ArchiveController.adoptExistingArchives(payload));
}

function initInboxResumableUpload(payload) {
  return wrapApi_(() => ArchiveController.initInboxResumableUpload(payload || {}));
}

function initTemplateResumableUpload(payload) {
  return wrapApi_(() => {
    requireAuth_(payload || {});
    return DriveService.initTemplateResumableUpload(payload || {});
  });
}

function uploadResumableChunk(payload) {
  return wrapApi_(() => {
    requireAuth_(payload || {});
    return DriveService.uploadResumableChunk(payload || {});
  });
}

function uploadSourceFile(payload) {
  return wrapApi_(() => ArchiveController.uploadSourceFile(payload));
}

function parseDocumentContent(payload) {
  return wrapApi_(() => ArchiveController.parseDocumentContent(payload));
}

function addSubActivity(payload) {
  return wrapApi_(() => SubActivityController.addSubActivity(payload));
}

function syncSubActivities(payload) {
  return wrapApi_(() => SubActivityController.syncSubActivities(payload));
}

function repairActivityMapping(payload) {
  return wrapApi_(() => SubActivityController.repairActivityMapping(payload || {}));
}

function getHistory(payload) {
  return wrapApi_(() => AccountController.getHistory(payload || {}));
}

function uploadTemplate(payload) {
  return wrapApi_(() => TemplateController.uploadTemplate(payload || {}));
}

function deleteTemplate(payload) {
  return wrapApi_(() => TemplateController.deleteTemplate(payload || {}));
}

function saveTemplateCategory(payload) {
  return wrapApi_(() => TemplateController.saveTemplateCategory(payload || {}));
}

function renameTemplateCategory(payload) {
  return wrapApi_(() => TemplateController.renameTemplateCategory(payload || {}));
}

function deleteTemplateCategory(payload) {
  return wrapApi_(() => TemplateController.deleteTemplateCategory(payload || {}));
}

function setTemplateCategory(payload) {
  return wrapApi_(() => TemplateController.setTemplateCategory(payload || {}));
}

function getTemplatesData(payload) {
  return wrapApi_(() => TemplateController.getTemplatesData(payload || {}));
}

function getTutorials(payload) {
  return wrapApi_(() => TutorialController.getTutorials(payload || {}));
}

function saveTutorial(payload) {
  return wrapApi_(() => TutorialController.saveTutorial(payload || {}));
}

function deleteTutorial(payload) {
  return wrapApi_(() => TutorialController.deleteTutorial(payload || {}));
}

function initializeWorkspace(payload) {
  return wrapApi_(() => WorkspaceController.initializeWorkspace(payload || {}));
}

function deleteYear(payload) {
  return wrapApi_(() => WorkspaceController.deleteYear(payload || {}));
}

function updateSubActivityMapping(payload) {
  return wrapApi_(() => WorkspaceController.updateSubActivityMapping(payload || {}));
}

function batchUpdateSubActivityMappings(payload) {
  return wrapApi_(() => WorkspaceController.batchUpdateSubActivityMappings(payload || {}));
}

function renameDriveItem(payload) {
  return wrapApi_(() => DriveController.renameDriveItem(payload || {}));
}

function listDriveFolders(payload) {
  return wrapApi_(() => DriveController.listDriveFolders(payload || {}));
}

function listArchiveFolder(payload) {
  return wrapApi_(() => DriveController.listArchiveFolder(payload || {}));
}

function addArchiveChildFolder(payload) {
  return wrapApi_(() => DriveController.addArchiveChildFolder(payload || {}));
}

function bulkAddArchiveDocumentLinks(payload) {
  return wrapApi_(() => ArchiveController.bulkAddArchiveDocumentLinks(payload || {}));
}

function addArchiveDocumentLink(payload) {
  return wrapApi_(() => ArchiveController.addArchiveDocumentLink(payload || {}));
}

function getShortcutTargetInfo(payload) {
  return wrapApi_(() => ArchiveController.getShortcutTargetInfo(payload || {}));
}

function updateArchiveDocumentLink(payload) {
  return wrapApi_(() => ArchiveController.updateArchiveDocumentLink(payload || {}));
}

function renameArchiveFolder(payload) {
  return wrapApi_(() => DriveController.renameArchiveFolder(payload || {}));
}

function trashArchiveFolder(payload) {
  return wrapApi_(() => DriveController.trashArchiveFolder(payload || {}));
}

function renameArchiveFile(payload) {
  return wrapApi_(() => DriveController.renameArchiveFile(payload || {}));
}

function trashArchiveFile(payload) {
  return wrapApi_(() => DriveController.trashArchiveFile(payload || {}));
}

function deleteSubActivity(payload) {
  return wrapApi_(() => SubActivityController.deleteSubActivity(payload || {}));
}

function trashSubActivityFolder(payload) {
  return wrapApi_(() => SubActivityController.trashSubActivityFolder(payload || {}));
}

function cleanupTrashedSubActivities(payload) {
  // Guard di sini (endpoint user), BUKAN di controller — sebab runArchiveMaintenance
  // (time-trigger, konteks owner tanpa sesi) memanggil controller-nya langsung.
  return wrapApi_(() => {
    requireAdmin_(payload || {});
    return SubActivityController.cleanupTrashedSubActivities(payload || {});
  });
}

/**
 * Handler maintenance harian yang dipanggil time-trigger (konteks owner, TANPA
 * sesi login). Sengaja TIDAK requireAuth_ dan terpisah dari endpoint
 * cleanupTrashedSubActivities (yang dipanggil user dan butuh sesi).
 */
function runArchiveMaintenance() {
  try {
    cleanupExpiredSessions_();
  } catch (error) {
    console.error('runArchiveMaintenance: session cleanup gagal: ' + error.message);
  }
  try {
    SubActivityController.cleanupTrashedSubActivities({});
    auditAction_({ displayName: 'Sistem' }, 'MAINTENANCE_CLEANUP', { message: 'Pembersihan harian sub-kegiatan terhapus (trigger)' });
  } catch (error) {
    console.error('runArchiveMaintenance: cleanup gagal: ' + error.message);
  }
  try {
    const swept = sweepOrphanPendingCopies_();
    if (swept > 0) {
      auditAction_({ displayName: 'Sistem' }, 'MAINTENANCE_ORPHAN_SWEEP', { message: 'Menyapu ' + swept + ' salinan yatim (trigger)' });
    }
  } catch (error) {
    console.error('runArchiveMaintenance: sweep orphan gagal: ' + error.message);
  }
  try {
    runSystemHealthMonitor_();
  } catch (error) {
    console.error('runArchiveMaintenance: health check gagal: ' + error.message);
  }
}

/**
 * Handler onEdit (installable) pada config spreadsheet. Saat admin menambah/
 * mengubah baris di sheet `config_document_types`, kolom dokumen di SEMUA
 * spreadsheet Rekap langsung disinkronkan. Konteks trigger (owner, TANPA sesi).
 */
function onConfigDocumentTypesEdit(e) {
  try {
    if (!e || !e.range) return;
    const sheet = e.range.getSheet();
    if (!sheet || sheet.getName() !== CONFIG_SHEETS.DOCUMENT_TYPES) return;

    // Debounce: rentetan edit (mis. isi banyak sel) cukup memicu satu sweep.
    const cache = CacheService.getScriptCache();
    if (cache.get('doctypes_sync_lock')) return;
    cache.put('doctypes_sync_lock', '1', 8);

    const year = ConfigService.getSettings().currentYear || DEFAULT_YEAR;
    const r = SettingsController.syncDocumentTypeColumns(year);
    auditAction_({ displayName: 'Sistem' }, 'DOCTYPES_SYNCED', { year: r.year, message: 'Sinkron otomatis tipe dokumen (onEdit): ' + r.spreadsheetsSynced + ' spreadsheet' });
  } catch (error) {
    console.error('onConfigDocumentTypesEdit gagal: ' + error.message);
  }
}

/**
 * Handler onEdit (installable) pada spreadsheet arsip (Activity Spreadsheet).
 * Sinkronisasi 2 arah: Jika admin/staff mengubah "Kode Klasifikasi" di sheet Rekap,
 * perubahan akan disimpan kembali ke config aplikasi.
 */
function onRekapSheetEdit(e) {
  try {
    if (!e || !e.range) return;
    const sheet = e.range.getSheet();
    if (sheet.getName() !== REKAP_SHEET_NAME) return;

    // Kolom Kode Klasifikasi di Rekap adalah kolom ke-3 (C)
    const col = e.range.getColumn();
    if (col !== 3) return;

    // Data Rekap dimulai dari baris 8
    const row = e.range.getRow();
    if (row < 8) return;

    const newValue = String(e.value || e.range.getValue() || '').trim();
    if (!newValue) return;

    // Uraian ada di kolom 4 (D)
    const uraian = String(sheet.getRange(row, 4).getValue() || '').trim();
    if (!uraian) return;

    const year = ConfigService.getSettings().currentYear || new Date().getFullYear();
    const activities = ConfigRepository.getActivities(year);
    
    let matchedSubActivity = null;
    let matchedActivityId = null;

    // Cari sub-kegiatan berdasarkan Uraian (sub_activity_name atau formal_archive_name)
    for (let i = 0; i < activities.length; i++) {
      const act = activities[i];
      const subActivities = ConfigRepository.getSubActivities(year, act.activity_id);
      for (let j = 0; j < subActivities.length; j++) {
        const sub = subActivities[j];
        const formalName = (sub.formal_archive_name || sub.sub_activity_name || '').trim();
        if (formalName.toLowerCase() === uraian.toLowerCase() || (sub.sub_activity_name || '').trim().toLowerCase() === uraian.toLowerCase()) {
          matchedSubActivity = sub;
          matchedActivityId = act.activity_id;
          break;
        }
      }
      if (matchedSubActivity) break;
    }

    if (matchedSubActivity) {
      if (matchedSubActivity.default_kode_klasifikasi !== newValue) {
        ConfigRepository.updateSubActivityMapping({
          year: year,
          activityId: matchedActivityId,
          subActivityId: matchedSubActivity.sub_activity_id,
          defaultKodeKlasifikasi: newValue
        });
        CacheHelper.invalidate(year);
      }
    }
  } catch (error) {
    console.error('onRekapSheetEdit gagal: ' + error.message);
  }
}

function getInactiveSubActivities(payload) {
  return wrapApi_(() => SubActivityController.getInactiveSubActivities(payload || {}));
}

function restoreSubActivity(payload) {
  return wrapApi_(() => SubActivityController.restoreSubActivity(payload || {}));
}

function purgeSubActivity(payload) {
  return wrapApi_(() => SubActivityController.purgeSubActivity(payload || {}));
}

function getSystemVersion() {
  return wrapApi_(() => WorkspaceController.getSystemVersion());
}

function getAdminAuditLogs(payload) {
  return wrapApi_(() => AccountController.getAdminAuditLogs(payload || {}));
}

function login(payload) {
  return wrapApi_(() => AccountController.login(payload || {}));
}

function logout(payload) {
  return wrapApi_(() => AccountController.logout(payload || {}));
}

function getCurrentUser(payload) {
  return wrapApi_(() => AccountController.getCurrentUser(payload || {}));
}

function resetWorkspace(payload) {
  return wrapApi_(() => WorkspaceController.resetWorkspace(payload || {}));
}

function renameSubActivity(payload) {
  return wrapApi_(() => SubActivityController.renameSubActivity(payload || {}));
}

function updateSubActivityMetadata(payload) {
  return wrapApi_(() => SubActivityController.updateSubActivityMetadata(payload || {}));
}

function listAccounts(payload) {
  return wrapApi_(() => AccountController.listAccounts(payload || {}));
}

function saveAccount(payload) {
  return wrapApi_(() => AccountController.saveAccount(payload || {}));
}

function deleteAccount(payload) {
  return wrapApi_(() => AccountController.deleteAccount(payload || {}));
}

function getArchiveLogByFileId(payload) {
  return wrapApi_(() => ArchiveController.getArchiveLogByFileId(payload || {}));
}

function createParentFolder(payload) {
  return wrapApi_(() => SubActivityController.createParentFolder(payload || {}));
}

function convertSubActivityToParent(payload) {
  return wrapApi_(() => SubActivityController.convertSubActivityToParent(payload || {}));
}

function syncExistingPhysicalFiles(payload) {
  return wrapApi_(() => ArchiveController.syncExistingPhysicalFiles(payload || {}));
}

function cleanupOrphanedLainLainSheets(payload) {
  return wrapApi_(() => SubActivityController.cleanupOrphanedLainLainSheets(payload || {}));
}

function sortSubActivityByDate(payload) {
  return wrapApi_(() => SubActivityController.sortSubActivityByDate(payload || {}));
}

function cleanupAllOrphanedSheets(payload) {
  return wrapApi_(() => SubActivityController.cleanupAllOrphanedSheets(payload || {}));
}

