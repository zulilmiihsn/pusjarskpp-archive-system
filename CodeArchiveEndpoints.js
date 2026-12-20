'use strict';

/**
 * Ambil nilai default metadata arsip berdasarkan konteks kegiatan/sub-kegiatan.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function getArchiveMetadataDefaults(payload) {
  return wrapApi_(() => ArchiveController.getArchiveMetadataDefaults(payload || {}));
}

/**
 * Ambil metadata lengkap satu entri arsip.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function getArchiveMetadata(payload) {
  return wrapApi_(() => ArchiveController.getArchiveMetadata(payload || {}));
}

/**
 * Simpan draf pengarsipan ke log konfigurasi.
 * @param {object} payload
 * @return {{success: boolean, data?: object, error?: string}}
 */
function saveDraftToLog(payload) {
  return wrapApi_(() => ArchiveController.saveDraftToLog(payload));
}

/**
 * Hapus draf pengarsipan.
 * @param {object} payload
 * @return {{success: boolean, data?: object, error?: string}}
 */
function deleteDraft(payload) {
  return wrapApi_(() => ArchiveController.deleteDraft(payload));
}

/**
 * Finalisasi pengarsipan dokumen secara lengkap.
 * @param {object} payload
 * @return {{success: boolean, data?: object, error?: string}}
 */
function finalizeArchive(payload) {
  return wrapApi_(() => ArchiveController.finalizeArchive(payload));
}

/**
 * Tahap 1 alur arsip: validasi field & izin.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function archiveStep_validate(payload) {
  return wrapApi_(() => ArchiveController.archiveStep_validate(payload || {}));
}

/**
 * Tahap 2 alur arsip: salin file ke folder tujuan.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function archiveStep_copyFile(payload) {
  return wrapApi_(() => ArchiveController.archiveStep_copyFile(payload || {}));
}

/**
 * Tahap 3 alur arsip: tulis ke spreadsheet dan catat log.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function archiveStep_writeAndLog(payload) {
  return wrapApi_(() => ArchiveController.archiveStep_writeAndLog(payload || {}));
}

/**
 * Validasi field metadata arsip sebelum submit.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function validateArchiveFields(payload) {
  return wrapApi_(() => ArchiveController.validateArchiveFields(payload || {}));
}

/**
 * Ubah metadata arsip yang sudah tercatat.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function editMetadata(payload) {
  return wrapApi_(() => ArchiveController.editMetadata(payload || {}));
}

/**
 * Adopsi baris arsip eksisting dari spreadsheet ke log aplikasi.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function adoptExistingArchives(payload) {
  return wrapApi_(() => ArchiveController.adoptExistingArchives(payload || {}));
}

/**
 * Pratinjau adopsi data arsip eksisting tanpa menulis perubahan (dryRun).
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function previewExistingArchives(payload) {
  payload = payload || {};
  Object.assign(payload, { dryRun: true });
  return wrapApi_(() => ArchiveController.adoptExistingArchives(payload));
}

/**
 * Inisialisasi sesi resumable upload ke folder Inbox.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function initInboxResumableUpload(payload) {
  return wrapApi_(() => ArchiveController.initInboxResumableUpload(payload || {}));
}

/**
 * Inisialisasi sesi resumable upload ke folder Template.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function initTemplateResumableUpload(payload) {
  return wrapApi_(() => {
    requireAuth_(payload || {});
    return DriveService.initTemplateResumableUpload(payload || {});
  });
}

/**
 * Unggah satu chunk ke sesi resumable upload Drive.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function uploadResumableChunk(payload) {
  return wrapApi_(() => {
    requireAuth_(payload || {});
    return DriveService.uploadResumableChunk(payload || {});
  });
}

/**
 * Unggah file sumber langsung ke folder Inbox.
 * @param {object} payload
 * @return {{success: boolean, data?: object, error?: string}}
 */
function uploadSourceFile(payload) {
  return wrapApi_(() => ArchiveController.uploadSourceFile(payload));
}

/**
 * Ekstrak teks dan metadata dokumen secara otomatis dengan ParseEngine.
 * @param {object} payload
 * @return {{success: boolean, data?: object, error?: string}}
 */
function parseDocumentContent(payload) {
  return wrapApi_(() => ArchiveController.parseDocumentContent(payload));
}

/**
 * Ambil log arsip berdasarkan ID file Drive.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function getArchiveLogByFileId(payload) {
  return wrapApi_(() => ArchiveController.getArchiveLogByFileId(payload || {}));
}

/**
 * Sinkronkan file fisik eksisting pada folder sub-kegiatan.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function syncExistingPhysicalFiles(payload) {
  return wrapApi_(() => ArchiveController.syncExistingPhysicalFiles(payload || {}));
}

/**
 * Tambahkan tautan dokumen ke entri arsip secara massal.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function bulkAddArchiveDocumentLinks(payload) {
  return wrapApi_(() => ArchiveController.bulkAddArchiveDocumentLinks(payload || {}));
}

/**
 * Tambahkan satu tautan dokumen ke arsip.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function addArchiveDocumentLink(payload) {
  return wrapApi_(() => ArchiveController.addArchiveDocumentLink(payload || {}));
}

/**
 * Ambil informasi target shortcut Drive.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function getShortcutTargetInfo(payload) {
  return wrapApi_(() => ArchiveController.getShortcutTargetInfo(payload || {}));
}

/**
 * Perbarui tautan dokumen arsip.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function updateArchiveDocumentLink(payload) {
  return wrapApi_(() => ArchiveController.updateArchiveDocumentLink(payload || {}));
}

/**
 * Ubah nama item Drive pada modul settings/mapping.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function renameDriveItem(payload) {
  return wrapApi_(() => DriveController.renameDriveItem(payload || {}));
}

/**
 * Daftar folder anak Drive untuk folder picker.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function listDriveFolders(payload) {
  return wrapApi_(() => DriveController.listDriveFolders(payload || {}));
}

/**
 * Daftar isi folder arsip (subfolder dan file).
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function listArchiveFolder(payload) {
  return wrapApi_(() => DriveController.listArchiveFolder(payload || {}));
}

/**
 * Tambah subfolder di dalam folder arsip.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function addArchiveChildFolder(payload) {
  return wrapApi_(() => DriveController.addArchiveChildFolder(payload || {}));
}

/**
 * Ubah nama folder arsip.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function renameArchiveFolder(payload) {
  return wrapApi_(() => DriveController.renameArchiveFolder(payload || {}));
}

/**
 * Pindahkan folder arsip ke Bin Drive.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function trashArchiveFolder(payload) {
  return wrapApi_(() => DriveController.trashArchiveFolder(payload || {}));
}

/**
 * Ubah nama file arsip.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function renameArchiveFile(payload) {
  return wrapApi_(() => DriveController.renameArchiveFile(payload || {}));
}

/**
 * Pindahkan file arsip ke Bin Drive.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function trashArchiveFile(payload) {
  return wrapApi_(() => DriveController.trashArchiveFile(payload || {}));
}
