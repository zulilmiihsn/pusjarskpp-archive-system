'use strict';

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
 * @param {GoogleAppsScript.Events.SheetsOnEdit} e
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
 * @param {GoogleAppsScript.Events.SheetsOnEdit} e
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
