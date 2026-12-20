'use strict';

/**
 * SubActivitySyncService — Drive folder synchronization and activity mapping repair.
 */

function checkSubActivitiesNeedSync_(year, activityId, visibleIds) {
  const config = CacheHelper.getConfig(year);
  const activity = ConfigService.findActivity(config, activityId);
  if (!activity) throw new Error('Kegiatan tidak ditemukan.');

  const target = DriveApp.getFolderById(activity.target_folder_id);
  const entries = buildSyncSubActivityEntries_(target, activity);
  const existing = ConfigRepository.getSubActivitiesForSync(year, activity.activity_id);
  const byFolder = new Map(existing.map(function (sub) { return [sub.folder_id, sub]; }));
  const seen = new Set();

  const changed = entries.some(function (entry) {
    const id = entry.folder.getId();
    seen.add(id);
    const sub = byFolder.get(id);
    if (!sub) return true;
    if (!isTrue_(sub.is_active)) return canRestoreSyncedSub_(sub) && !entry.folder.isTrashed();
    const path = String(sub.folder_path || '');
    return sub.sub_activity_name !== entry.folder.getName() ||
      (sub.parent_folder_id || '') !== (entry.parentFolderId || '') ||
      (path !== entry.folderPath && !path.endsWith(' > ' + entry.folderPath));
  });
  const missing = existing.some(function (sub) {
    return isTrue_(sub.is_active) && sub.folder_id && !seen.has(sub.folder_id);
  });
  if (!changed && !missing && Array.isArray(visibleIds)) {
    const active = new Set(existing.filter(sub => isTrue_(sub.is_active)).map(sub => sub.sub_activity_id));
    if (active.size !== visibleIds.length || visibleIds.some(id => !active.has(id))) {
      // Drive and Sheets agree, but a tab still displays an older snapshot.
      CacheHelper.invalidate(year);
      return { needsSync: false, bootstrap: SettingsController.getBootstrap(year, ConfigRepository.loadAll(year)) };
    }
  }
  return { needsSync: changed || missing };
}

function autoRepairLainLainTargetFolder_(config, year, activity, targetFolder) {
  if (activity.activity_id !== 'lain_lain' || !targetFolder || targetFolder.getName().indexOf('Folder 3') < 0) {
    return targetFolder;
  }
  try {
    const yearConfig = (config.years || []).find(function (y) { return Number(y.year) === Number(year); }) || (config.years || [])[0];
    const tahunFolder = yearConfig && yearConfig.persuratan_year_folder_id
      ? DriveApp.getFolderById(yearConfig.persuratan_year_folder_id)
      : null;
    const correctFolder = tahunFolder
      ? wsFindChildFolder_(tahunFolder, ['Folder 4 (Lain-lain)', 'Folder 4', 'Lain-lain'])
      : null;
    if (correctFolder && correctFolder.getId() !== targetFolder.getId()) {
      activity.target_folder_id = correctFolder.getId();
      ConfigRepository.updateActivityMapping({
        year: year,
        activityId: activity.activity_id,
        targetFolderId: correctFolder.getId()
      });
      return correctFolder;
    }
  } catch (e) {
    console.warn('Auto-repair targetFolder failed: ' + e.message);
  }
  return targetFolder;
}

/** @private Synchronization and activity mapping repair implementation. */
const SubActivitySyncImpl_ = {
  syncSubActivities: function (payload) {
    payload = payload || {};
    const actor = requireAuth_(payload);
    const year = Validator.requireYear(payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    Validator.requireString(payload.activityId, 'Activity ID');

    if (payload.checkOnly === true) {
      return checkSubActivitiesNeedSync_(year, payload.activityId, payload.visibleIds);
    }

    return withLock_(() => {
      const config = CacheHelper.getConfig(year);
      const activity = ConfigService.findActivity(config, payload.activityId);
      if (!activity) throw new Error('Kegiatan tidak ditemukan.');

      let targetFolder = DriveApp.getFolderById(activity.target_folder_id);
      targetFolder = autoRepairLainLainTargetFolder_(config, year, activity, targetFolder);

      const subFolderEntries = buildSyncSubActivityEntries_(targetFolder, activity);
      const liveFolderIds = subFolderEntries.map(function (entry) { return entry.folder.getId(); });
      const entryByFolderId = {};
      subFolderEntries.forEach(function (entry) { entryByFolderId[entry.folder.getId()] = entry; });

      const existingSubs = ConfigRepository.getSubActivitiesForSync(year, activity.activity_id);
      let updated = _syncResolveSpreadsheet_(activity, year);

      const migratedHeirIds = {};
      if (_syncMigrateParents_(activity, year, existingSubs, liveFolderIds, entryByFolderId, migratedHeirIds)) {
        updated = true;
      }

      subFolderEntries.forEach(function (entry) {
        if (migratedHeirIds[entry.folder.getId()]) return;
        if (_syncProcessEntry_(entry, activity, year, existingSubs)) updated = true;
      });

      if (_syncDeactivateMissing_(year, activity, existingSubs, liveFolderIds, migratedHeirIds)) {
        updated = true;
      }

      const rekapRepair = SpreadsheetService.reconcileGlobalArchiveNumbers(year, { apply: true });
      const repairedCount = rekapRepair.configCellsUpdated +
        rekapRepair.detailRowsUpdated +
        rekapRepair.repairedPointers +
        rekapRepair.createdRows +
        rekapRepair.inactiveRowsCleared;
      if (repairedCount > 0) updated = true;

      if (updated) {
        CacheHelper.invalidate(year);
        bumpVersion();
        auditAction_(actor, 'SUBACT_SYNCED', {
          year: year,
          activityId: activity.activity_id,
          message: 'Sinkronisasi sub-kegiatan dari folder Drive; perbaikan rekap: ' + repairedCount
        });
      }
      return {
        updated: updated,
        rekapRepair: rekapRepair,
        bootstrap: WorkspaceController.getBootstrap()
      };
    }, 30000);
  },

  repairActivityMapping: function (payload) {
    payload = payload || {};
    const actor = requireAuth_(payload);
    const year = Validator.requireYear(payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    Validator.requireString(payload.activityId, 'Activity ID');

    return withLock_(() => {
      const config = CacheHelper.getConfig(year);
      const activity = ConfigService.findActivity(config, payload.activityId);
      if (!activity) throw new Error('Kegiatan tidak ditemukan.');

      const yearConfig = (config.years || []).find(function (y) { return Number(y.year) === Number(year); }) || (config.years || [])[0];
      if (!yearConfig || !yearConfig.persuratan_year_folder_id) {
        throw new Error('Folder tahun persuratan tidak dikonfigurasi.');
      }
      const tahunFolder = DriveApp.getFolderById(yearConfig.persuratan_year_folder_id);
      const actDef = WORKSPACE_ACTIVITIES.find(function (a) { return a.id === payload.activityId; });
      const candidates = actDef ? actDef.targetCandidates : ['Folder 4 (Lain-lain)', 'Folder 4', 'Lain-lain'];

      const correctFolder = wsFindChildFolder_(tahunFolder, candidates);
      if (!correctFolder) throw new Error('Folder target di Google Drive tidak ditemukan.');

      ConfigRepository.updateActivityMapping({
        year: year,
        activityId: payload.activityId,
        targetFolderId: correctFolder.getId()
      });

      const currentSubs = ConfigRepository.getSubActivitiesForSync(year, payload.activityId);
      activity.target_folder_id = correctFolder.getId();
      const liveEntries = buildSyncSubActivityEntries_(correctFolder, activity);
      const liveFolderIds = liveEntries.map(function (entry) { return entry.folder.getId(); });

      // Preserve sub_activity_id for valid folders; deactivate only confirmed stale rows.
      const staleFolderIds = currentSubs
        .filter(function (s) {
          return isTrue_(s.is_active) && s.folder_id && liveFolderIds.indexOf(s.folder_id) === -1 &&
            confirmedOutsideActivity_(s.folder_id, activity.target_folder_id);
        })
        .map(function (s) { return s.folder_id; });
      if (staleFolderIds.length > 0) {
        ConfigRepository.deactivateSubActivityRows(year, payload.activityId, staleFolderIds, 'MANUAL_REPAIR');
      }

      liveEntries.forEach(function (entry) {
        _syncProcessEntry_(entry, activity, year, currentSubs);
      });

      ConfigRepository.deduplicateSubActivitySheetRows(year, payload.activityId);
      CacheHelper.invalidate(year);
      bumpVersion();

      auditAction_(actor, 'ACTIVITY_REPAIRED', {
        year: year,
        activityId: payload.activityId,
        message: 'Memperbaiki pemetaan folder & sub-kegiatan: ' + correctFolder.getName()
      });

      return {
        success: true,
        repairedFolder: correctFolder.getName(),
        subCount: liveEntries.length,
        bootstrap: WorkspaceController.getBootstrap()
      };
    }, 30000);
  }
};
