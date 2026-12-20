'use strict';

/**
 * Tambah sub-kegiatan baru pada kegiatan dan tahun tertentu.
 * @param {object} payload
 * @return {{success: boolean, data?: object, error?: string}}
 */
function addSubActivity(payload) {
  return wrapApi_(() => SubActivityController.addSubActivity(payload));
}

/**
 * Sinkronkan daftar sub-kegiatan antara folder Drive dan konfigurasi.
 * @param {object} payload
 * @return {{success: boolean, data?: object, error?: string}}
 */
function syncSubActivities(payload) {
  return wrapApi_(() => SubActivityController.syncSubActivities(payload));
}

/**
 * Perbaiki pemetaan kegiatan dan sub-kegiatan yang tidak konsisten.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function repairActivityMapping(payload) {
  return wrapApi_(() => SubActivityController.repairActivityMapping(payload || {}));
}

/**
 * Nonaktifkan sub-kegiatan dari daftar aktif.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function deleteSubActivity(payload) {
  return wrapApi_(() => SubActivityController.deleteSubActivity(payload || {}));
}

/**
 * Pindahkan folder sub-kegiatan ke Bin Drive dan nonaktifkan konfigurasinya.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function trashSubActivityFolder(payload) {
  return wrapApi_(() => SubActivityController.trashSubActivityFolder(payload || {}));
}

/**
 * Bersihkan sub-kegiatan yang sudah masuk Bin Drive (khusus admin).
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function cleanupTrashedSubActivities(payload) {
  // Guard di sini (endpoint user), BUKAN di controller — sebab runArchiveMaintenance
  // (time-trigger, konteks owner tanpa sesi) memanggil controller-nya langsung.
  return wrapApi_(() => {
    requireAdmin_(payload || {});
    return SubActivityController.cleanupTrashedSubActivities(payload || {});
  });
}

/**
 * Ambil daftar sub-kegiatan nonaktif.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function getInactiveSubActivities(payload) {
  return wrapApi_(() => SubActivityController.getInactiveSubActivities(payload || {}));
}

/**
 * Pulihkan sub-kegiatan nonaktif kembali ke status aktif.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function restoreSubActivity(payload) {
  return wrapApi_(() => SubActivityController.restoreSubActivity(payload || {}));
}

/**
 * Hapus permanen entri sub-kegiatan nonaktif dari konfigurasi.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function purgeSubActivity(payload) {
  return wrapApi_(() => SubActivityController.purgeSubActivity(payload || {}));
}

/**
 * Ubah nama dan pemetaan sub-kegiatan.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function renameSubActivity(payload) {
  return wrapApi_(() => SubActivityController.renameSubActivity(payload || {}));
}

/**
 * Perbarui metadata rekap/detail untuk sub-kegiatan.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function updateSubActivityMetadata(payload) {
  return wrapApi_(() => SubActivityController.updateSubActivityMetadata(payload || {}));
}

/**
 * Buat folder induk baru untuk mengelompokkan sub-kegiatan.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function createParentFolder(payload) {
  return wrapApi_(() => SubActivityController.createParentFolder(payload || {}));
}

/**
 * Konversi folder sub-kegiatan menjadi folder induk.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function convertSubActivityToParent(payload) {
  return wrapApi_(() => SubActivityController.convertSubActivityToParent(payload || {}));
}

/**
 * Bersihkan sheet "Lain-lain" yatim yang sudah kosong.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function cleanupOrphanedLainLainSheets(payload) {
  return wrapApi_(() => SubActivityController.cleanupOrphanedLainLainSheets(payload || {}));
}

/**
 * Urutkan baris detail sub-kegiatan berdasarkan tanggal.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function sortSubActivityByDate(payload) {
  return wrapApi_(() => SubActivityController.sortSubActivityByDate(payload || {}));
}

/**
 * Bersihkan seluruh sheet yatim yang kosong pada workbook kegiatan.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function cleanupAllOrphanedSheets(payload) {
  return wrapApi_(() => SubActivityController.cleanupAllOrphanedSheets(payload || {}));
}

/**
 * Unggah file template baru.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function uploadTemplate(payload) {
  return wrapApi_(() => TemplateController.uploadTemplate(payload || {}));
}

/**
 * Hapus file template.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function deleteTemplate(payload) {
  return wrapApi_(() => TemplateController.deleteTemplate(payload || {}));
}

/**
 * Simpan kategori template baru atau perbarui yang ada.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function saveTemplateCategory(payload) {
  return wrapApi_(() => TemplateController.saveTemplateCategory(payload || {}));
}

/**
 * Ubah nama kategori template.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function renameTemplateCategory(payload) {
  return wrapApi_(() => TemplateController.renameTemplateCategory(payload || {}));
}

/**
 * Hapus kategori template.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function deleteTemplateCategory(payload) {
  return wrapApi_(() => TemplateController.deleteTemplateCategory(payload || {}));
}

/**
 * Tetapkan kategori untuk sebuah template.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function setTemplateCategory(payload) {
  return wrapApi_(() => TemplateController.setTemplateCategory(payload || {}));
}

/**
 * Ambil daftar template dan kategorinya.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function getTemplatesData(payload) {
  return wrapApi_(() => TemplateController.getTemplatesData(payload || {}));
}

/**
 * Ambil daftar video/panduan tutorial.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function getTutorials(payload) {
  return wrapApi_(() => TutorialController.getTutorials(payload || {}));
}

/**
 * Simpan tutorial baru atau pembaruan tutorial.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function saveTutorial(payload) {
  return wrapApi_(() => TutorialController.saveTutorial(payload || {}));
}

/**
 * Hapus entri tutorial.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function deleteTutorial(payload) {
  return wrapApi_(() => TutorialController.deleteTutorial(payload || {}));
}

/**
 * Ambil riwayat pengarsipan dengan paginasi/filter.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function getHistory(payload) {
  return wrapApi_(() => AccountController.getHistory(payload || {}));
}

/**
 * Ambil log audit admin.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function getAdminAuditLogs(payload) {
  return wrapApi_(() => AccountController.getAdminAuditLogs(payload || {}));
}

/**
 * Ambil daftar akun portal.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function listAccounts(payload) {
  return wrapApi_(() => AccountController.listAccounts(payload || {}));
}

/**
 * Simpan atau perbarui akun portal.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function saveAccount(payload) {
  return wrapApi_(() => AccountController.saveAccount(payload || {}));
}

/**
 * Hapus akun portal.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function deleteAccount(payload) {
  return wrapApi_(() => AccountController.deleteAccount(payload || {}));
}
