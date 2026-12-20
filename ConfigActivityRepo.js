'use strict';

/** @private Yearly config snapshot and activity mapping repository operations. */
const ConfigActivityRepo_ = {
  loadAll: function (year) {
    const selectedYear = Number(year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    const ss = this.getConfigSpreadsheet();
    const years = readSheetObjects_(ss, CONFIG_SHEETS.YEARS);
    const activities = readSheetObjects_(ss, CONFIG_SHEETS.ACTIVITIES)
      .filter(row => Number(row.year) === selectedYear && isTrue_(row.is_active))
      .sort((a, b) => Number(a.sort_order || 0) - Number(b.sort_order || 0));
    const subActivitiesRaw = readSheetObjects_(ss, CONFIG_SHEETS.SUB_ACTIVITIES)
      .filter(row => Number(row.year) === selectedYear && isTrue_(row.is_active))
      .sort(compareSubActivitiesByArchiveNumber_);
    const seenSubs = {};
    const subActivities = subActivitiesRaw.filter(row => {
      const key = (row.activity_id || '') + '::' + (row.folder_id || row.sub_activity_id || row.sub_activity_name);
      if (seenSubs[key]) return false;
      seenSubs[key] = true;
      return true;
    });
    subActivities.forEach(sub => {
      if (!isPelatihanActivity_(sub.activity_id, sub.sub_activity_name, sub.formal_archive_name) &&
          String(sub.default_kode_klasifikasi || '').trim() === 'PDP.07.1') {
        sub.default_kode_klasifikasi = '';
      }
    });
    const fields = readSheetObjects_(ss, CONFIG_SHEETS.METADATA_FIELDS)
      .filter(row => Number(row.year) === selectedYear)
      .sort((a, b) => Number(a.sort_order || 0) - Number(b.sort_order || 0));
    const activityById = {};
    activities.forEach(a => { activityById[a.activity_id] = a; });
    const subActivityById = {};
    subActivities.forEach(s => { subActivityById[s.sub_activity_id] = s; });
    const archiveLogAll = readSheetObjects_(ss, CONFIG_SHEETS.ARCHIVE_LOG)
      .filter(row => !row.year || Number(row.year) === selectedYear);

    const history = archiveLogAll
      .slice(-80)
      .reverse()
      .map(row => {
        const act = activityById[row.activity_id];
        const sub = subActivityById[row.sub_activity_id];
        return Object.assign({}, row, {
          activity_name: act ? act.activity_name : '',
          sub_activity_name: sub ? sub.sub_activity_name : ''
        });
      });

    return {
      selectedYear,
      years,
      activities,
      subActivities,
      fields,
      history,
      historyAll: archiveLogAll
    };
  },

  getActivities: function (year) {
    const ss = this.getConfigSpreadsheet();
    return readSheetObjects_(ss, CONFIG_SHEETS.ACTIVITIES)
      .filter(row => Number(row.year) === Number(year) && isTrue_(row.is_active))
      .sort((a, b) => Number(a.sort_order || 0) - Number(b.sort_order || 0));
  },

  updateActivityMapping: function (payload) {
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = ss.getSheetByName(CONFIG_SHEETS.ACTIVITIES);
      if (!sheet) throw new Error('Sheet config_activities tidak ditemukan.');
      const rowIndex = findConfigRow_(sheet, {
        year: payload.year,
        activity_id: payload.activityId
      });
      if (!rowIndex) throw new Error('Kegiatan tidak ditemukan di config.');

      updateConfigRow_(sheet, rowIndex, {
        spreadsheet_file_id: payload.spreadsheetFileId ? cleanId_(payload.spreadsheetFileId) : undefined,
        target_folder_id: payload.targetFolderId ? cleanId_(payload.targetFolderId) : undefined,
        laci_folder_id: payload.laciFolderId ? cleanId_(payload.laciFolderId) : undefined
      });
      return objectFromHeaders_(getHeaders_(sheet), sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn()).getDisplayValues()[0]);
    });
  }
};
