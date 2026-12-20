'use strict';

/** @private Sub-activity lifecycle repository operations: deactivation, restore, purge, deduplication. */
const ConfigSubActivityLifecycleRepo_ = {
  deactivateSubActivity: function (year, activityId, subActivityId, reason) {
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = ss.getSheetByName(CONFIG_SHEETS.SUB_ACTIVITIES);
      if (!sheet) return 0;
      ensureSubActivityHeaders_(sheet);
      const rowIndex = findConfigRow_(sheet, {
        year: year,
        activity_id: activityId,
        sub_activity_id: subActivityId
      });
      if (!rowIndex) return 0;
      updateConfigRow_(sheet, rowIndex, {
        is_active: 'FALSE',
        inactive_reason: reason || SUB_ACTIVITY_INACTIVE_REASON.MANUAL,
        inactive_at: new Date().toISOString()
      });
      return 1;
    });
  },

  restoreSubActivity: function (year, activityId, subActivityId) {
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = ss.getSheetByName(CONFIG_SHEETS.SUB_ACTIVITIES);
      if (!sheet) return 0;
      ensureSubActivityHeaders_(sheet);
      const rowIndex = findConfigRow_(sheet, {
        year: year,
        activity_id: activityId,
        sub_activity_id: subActivityId
      });
      if (!rowIndex) return 0;
      updateConfigRow_(sheet, rowIndex, {
        is_active: 'TRUE',
        inactive_reason: '',
        inactive_at: ''
      });
      return 1;
    });
  },

  purgeSubActivity: function (year, activityId, subActivityId) {
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = ss.getSheetByName(CONFIG_SHEETS.SUB_ACTIVITIES);
      if (!sheet) return 0;
      ensureSubActivityHeaders_(sheet);
      const rowIndex = findConfigRow_(sheet, {
        year: year,
        activity_id: activityId,
        sub_activity_id: subActivityId
      });
      if (!rowIndex) return 0;
      sheet.deleteRow(rowIndex);
      return 1;
    });
  },

  deactivateSubActivityRows: function (year, activityId, folderIds, reason) {
    return withLock_(() => {
      if (!folderIds || !folderIds.length) return 0;
      const ss = this.getConfigSpreadsheet();
      const sheet = ss.getSheetByName(CONFIG_SHEETS.SUB_ACTIVITIES);
      if (!sheet) return 0;
      ensureSubActivityHeaders_(sheet);
      const values = sheet.getDataRange().getDisplayValues();
      if (values.length < 2) return 0;
      const headers = values[0].map(normalizeHeader_);
      const folderIdCol = headers.indexOf('folder_id');
      const yearCol = headers.indexOf('year');
      const activityCol = headers.indexOf('activity_id');
      if (folderIdCol === -1) return 0;

      let count = 0;
      for (let i = 1; i < values.length; i++) {
        const row = values[i];
        const rowYear = String(row[yearCol] || '');
        const rowActivity = String(row[activityCol] || '');
        const rowFolderId = String(row[folderIdCol] || '').trim();
        if (rowYear === String(year) && rowActivity === activityId && folderIds.indexOf(rowFolderId) !== -1) {
          updateConfigRow_(sheet, i + 1, {
            is_active: 'FALSE',
            inactive_reason: reason || SUB_ACTIVITY_INACTIVE_REASON.DRIVE_MISSING,
            inactive_at: new Date().toISOString()
          });
          count++;
        }
      }

      return count;
    });
  },

  deduplicateSubActivitySheetRows: function (year, activityId) {
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = ss.getSheetByName(CONFIG_SHEETS.SUB_ACTIVITIES);
      if (!sheet) return 0;
      ensureSubActivityHeaders_(sheet);
      const values = sheet.getDataRange().getDisplayValues();
      if (values.length < 2) return 0;
      const headers = values[0].map(normalizeHeader_);
      const yearCol = headers.indexOf('year');
      const activityCol = headers.indexOf('activity_id');
      const folderIdCol = headers.indexOf('folder_id');
      const subNameCol = headers.indexOf('sub_activity_name');
      const isActiveCol = headers.indexOf('is_active');
      if (folderIdCol === -1 || isActiveCol === -1) return 0;

      const seen = {};
      let deactivated = 0;
      for (let i = 1; i < values.length; i++) {
        const row = values[i];
        const rYear = String(row[yearCol] || '');
        const rAct = String(row[activityCol] || '');
        const rActive = String(row[isActiveCol] || '').toUpperCase();
        if (rYear !== String(year) || (activityId && rAct !== activityId) || rActive !== 'TRUE') continue;

        const fId = String(row[folderIdCol] || '').trim();
        const sName = String(row[subNameCol] || '').trim();
        const key = rAct + '::' + (fId || sName);
        if (seen[key]) {
          updateConfigRow_(sheet, i + 1, {
            is_active: 'FALSE',
            inactive_reason: 'DUPLICATE_CLEANUP',
            inactive_at: new Date().toISOString()
          });
          deactivated++;
        } else {
          seen[key] = true;
        }
      }
      return deactivated;
    });
  },

  purgeInactiveSubActivities: function (options) {
    return withLock_(() => {
      const opts = options || {};
      const reason = opts.reason || SUB_ACTIVITY_INACTIVE_REASON.DRIVE_TRASHED;
      const retentionDays = Number(opts.retentionDays || TRASHED_SUB_ACTIVITY_RETENTION_DAYS);
      const cutoffMs = new Date().getTime() - (retentionDays * 24 * 60 * 60 * 1000);

      const ss = this.getConfigSpreadsheet();
      const sheet = ss.getSheetByName(CONFIG_SHEETS.SUB_ACTIVITIES);
      if (!sheet) return { removed: 0, retentionDays: retentionDays };
      ensureSubActivityHeaders_(sheet);

      const values = sheet.getDataRange().getDisplayValues();
      if (values.length < 2) return { removed: 0, retentionDays: retentionDays };
      const headers = values[0].map(normalizeHeader_);
      const activeCol = headers.indexOf('is_active');
      const reasonCol = headers.indexOf('inactive_reason');
      const inactiveAtCol = headers.indexOf('inactive_at');
      if (activeCol === -1 || reasonCol === -1 || inactiveAtCol === -1) {
        return { removed: 0, retentionDays: retentionDays };
      }

      let removed = 0;
      for (let i = values.length - 1; i >= 1; i--) {
        const row = values[i];
        const inactiveAtMs = Date.parse(row[inactiveAtCol]);
        if (!inactiveAtMs) continue;
        if (!isTrue_(row[activeCol]) && row[reasonCol] === reason && inactiveAtMs <= cutoffMs) {
          sheet.deleteRow(i + 1);
          removed++;
        }
      }

      return {
        removed: removed,
        retentionDays: retentionDays,
        reason: reason,
        cutoff: new Date(cutoffMs).toISOString()
      };
    });
  }
};
