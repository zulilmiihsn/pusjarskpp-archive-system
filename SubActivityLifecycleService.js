'use strict';

/** @private Sub-activity deactivation, trashing, restoration, purging, sorting, and cleanup operations. */
const SubActivityLifecycleImpl_ = {
  deleteSubActivity: function (payload) {
    payload = payload || {};
    const actor = requireAdmin_(payload);
    const year = Validator.requireYear(payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    Validator.requireString(payload.activityId, 'Activity ID');
    Validator.requireString(payload.subActivityId, 'Sub Activity ID');

    return withLock_(() => {
      const config = CacheHelper.getConfig(year);
      const activity = ConfigService.findActivity(config, payload.activityId);
      if (!activity) throw new Error('Kegiatan tidak ditemukan.');

      const existingSub = config.subActivities.find(function (sub) { return sub.sub_activity_id === payload.subActivityId; });
      if (!existingSub) throw new Error('Sub-kegiatan tidak ditemukan.');

      const removed = ConfigRepository.deactivateSubActivity(
        year, activity.activity_id, existingSub.sub_activity_id, SUB_ACTIVITY_INACTIVE_REASON.MANUAL
      );
      let numberingRepair = null;
      if (removed > 0) {
        SpreadsheetService.markRekapSubActivityInactive(activity, existingSub, SUB_ACTIVITY_INACTIVE_REASON.MANUAL);
        numberingRepair = SpreadsheetService.reconcileGlobalArchiveNumbers(year, { apply: true });
        bumpVersion();
      }
      CacheHelper.invalidate(year);
      auditAction_(actor, 'SUBACT_DELETED', {
        year: year,
        activityId: activity.activity_id,
        subActivityId: existingSub.sub_activity_id,
        message: 'Menonaktifkan sub-kegiatan: ' + (existingSub.sub_activity_name || existingSub.sub_activity_id)
      });
      return { success: removed > 0, numberingRepair: numberingRepair, bootstrap: WorkspaceController.getBootstrap() };
    }, 30000);
  },

  trashSubActivityFolder: function (payload) {
    payload = payload || {};
    const actor = requireAdmin_(payload);
    const year = Validator.requireYear(payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    Validator.requireString(payload.activityId, 'Activity ID');
    Validator.requireString(payload.subActivityId, 'Sub Activity ID');

    return withLock_(() => {
      const config = CacheHelper.getConfig(year);
      const activity = ConfigService.findActivity(config, payload.activityId);
      if (!activity) throw new Error('Kegiatan tidak ditemukan.');

      const existingSub = ConfigRepository.getSubActivitiesForSync(year, activity.activity_id)
        .find(function (sub) { return sub.sub_activity_id === payload.subActivityId; });
      if (!existingSub) throw new Error('Sub-kegiatan tidak ditemukan.');
      if (!existingSub.folder_id) throw new Error('Sub-kegiatan belum punya folder Drive.');

      try {
        DriveApp.getFolderById(existingSub.folder_id).setTrashed(true);
      } catch (error) {
        CacheHelper.invalidate(year);
        throw new Error('Folder tidak bisa dipindahkan ke Bin: ' + error.message);
      }

      const removed = ConfigRepository.deactivateSubActivity(
        year, activity.activity_id, existingSub.sub_activity_id, SUB_ACTIVITY_INACTIVE_REASON.DRIVE_TRASHED
      );
      let numberingRepair = null;
      if (removed > 0) {
        SpreadsheetService.markRekapSubActivityInactive(activity, existingSub, SUB_ACTIVITY_INACTIVE_REASON.DRIVE_TRASHED);
        numberingRepair = SpreadsheetService.reconcileGlobalArchiveNumbers(year, { apply: true });
        bumpVersion();
      }
      CacheHelper.invalidate(year);
      auditAction_(actor, 'SUBACT_TRASHED', {
        year: year,
        activityId: activity.activity_id,
        subActivityId: existingSub.sub_activity_id,
        folderId: existingSub.folder_id,
        message: 'Memindahkan folder sub-kegiatan ke Tempat Sampah: ' + (existingSub.sub_activity_name || existingSub.sub_activity_id)
      });
      return {
        success: removed > 0,
        folderId: existingSub.folder_id,
        numberingRepair: numberingRepair,
        bootstrap: WorkspaceController.getBootstrap()
      };
    }, 30000);
  },

  cleanupTrashedSubActivities: function (payload) {
    payload = payload || {};
    const result = ConfigRepository.purgeInactiveSubActivities({
      reason: SUB_ACTIVITY_INACTIVE_REASON.DRIVE_TRASHED,
      retentionDays: payload.retentionDays || TRASHED_SUB_ACTIVITY_RETENTION_DAYS
    });
    if (result && result.removed > 0) bumpVersion();
    return result;
  },

  cleanupOrphanedLainLainSheets: function (payload) {
    payload = payload || {};
    requireAdmin_(payload);
    const year = Validator.requireYear(payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    return withLock_(() => {
      const result = SpreadsheetService.cleanupOrphanedLainLainSheets(year);
      return Object.assign({}, result, { bootstrap: WorkspaceController.getBootstrap() });
    }, 30000);
  },

  sortSubActivityByDate: function (payload) {
    payload = payload || {};
    const actor = requireAdmin_(payload);
    return withLock_(function () {
      const { config, year, activity, subActivity } = _resolveArchiveContext_(payload);
      assertArchiveContextMappingInvariant_(config, year, activity, subActivity);
      const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
      const sheet = ss.getSheetByName(getMappedDetailSheetName_(subActivity));
      if (!sheet) throw new Error('Tab rincian sesuai pemetaan tidak ditemukan.');
      const { sortedRows, warning } = sortDetailArchiveRows_(sheet, activity, subActivity);
      if (sortedRows) {
        CacheHelper.invalidate(year);
        auditAction_(actor, 'ARCHIVE_DETAIL_SORTED', {
          year: year,
          activityId: activity.activity_id,
          subActivityId: subActivity.sub_activity_id,
          message: 'Mengurutkan ' + sortedRows + ' baris rincian berdasarkan tanggal.'
        });
      }
      return { sortedRows, ...(warning ? { warning } : {}) };
    }, 1000);
  },

  cleanupAllOrphanedSheets: function (payload) {
    payload = payload || {};
    requireAdmin_(payload);
    const year = Validator.requireYear(payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    return withLock_(() => {
      const result = SpreadsheetService.cleanupAllOrphanedSheets(year);
      return Object.assign({}, result, { bootstrap: WorkspaceController.getBootstrap() });
    }, 30000);
  },

  getInactiveSubActivities: function (payload) {
    payload = payload || {};
    requireAuth_(payload);
    const year = Validator.requireYear(payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    return ConfigRepository.getInactiveSubActivities(year);
  },

  restoreSubActivity: function (payload) {
    payload = payload || {};
    const actor = requireAuth_(payload);
    const year = Validator.requireYear(payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    Validator.requireString(payload.activityId, 'Activity ID');
    Validator.requireString(payload.subActivityId, 'Sub Activity ID');

    const restored = withLock_(() => {
      const config = CacheHelper.getConfig(year);
      const activity = ConfigService.findActivity(config, payload.activityId);
      const subActivity = ConfigService.findSubActivity(config, payload.activityId, payload.subActivityId) ||
        ConfigRepository.getSubActivitiesForSync(year, payload.activityId).find(function (sub) {
          return sub.sub_activity_id === payload.subActivityId;
        });
      const result = ConfigRepository.restoreSubActivity(year, payload.activityId, payload.subActivityId);
      if (!(result > 0)) return { success: false, numberingRepair: null };
      const numberingRepair = SpreadsheetService.reconcileGlobalArchiveNumbers(year, { apply: true });
      if (activity && subActivity) SpreadsheetService.clearRekapSubActivityInactiveMark(activity, subActivity);
      CacheHelper.invalidate(year);
      bumpVersion();
      auditAction_(actor, 'SUBACT_RESTORED', {
        year: year,
        activityId: payload.activityId,
        subActivityId: payload.subActivityId,
        message: 'Memulihkan sub-kegiatan'
      });
      return { success: true, numberingRepair: numberingRepair };
    });
    return Object.assign(restored, { bootstrap: WorkspaceController.getBootstrap() });
  },

  purgeSubActivity: function (payload) {
    payload = payload || {};
    const actor = requireAdmin_(payload);
    const year = Validator.requireYear(payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    Validator.requireString(payload.activityId, 'Activity ID');
    Validator.requireString(payload.subActivityId, 'Sub Activity ID');

    const purged = withLock_(() => {
      const result = ConfigRepository.purgeSubActivity(year, payload.activityId, payload.subActivityId);
      if (!(result > 0)) return { success: false, numberingRepair: null };
      const numberingRepair = SpreadsheetService.reconcileGlobalArchiveNumbers(year, { apply: true });
      CacheHelper.invalidate(year);
      bumpVersion();
      auditAction_(actor, 'SUBACT_PURGED', {
        year: year,
        activityId: payload.activityId,
        subActivityId: payload.subActivityId,
        message: 'Menghapus permanen sub-kegiatan dari config'
      });
      return { success: true, numberingRepair: numberingRepair };
    });
    return Object.assign(purged, { bootstrap: WorkspaceController.getBootstrap() });
  }
};
