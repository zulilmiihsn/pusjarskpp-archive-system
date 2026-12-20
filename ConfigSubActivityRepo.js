'use strict';

/** @private Build normalized column update map for a sub-activity mapping payload. */
function buildSubActivityMappingUpdates_(payload) {
  return {
    folder_id: payload.folderId ? cleanId_(payload.folderId) : undefined,
    folder_path: payload.folderPath,
    target_sheet_name: payload.targetSheetName,
    formal_archive_name: payload.formalArchiveName,
    no_folder: payload.noFolder,
    mapping_status: payload.mappingStatus,
    mapping_note: payload.mappingNote,
    rekap_row_number: payload.rekapRowNumber,
    sub_activity_name: payload.subActivityName,
    parent_folder_id: payload.parentFolderId,
    parent_folder_name: payload.parentFolderName,
    parent_folder_path: payload.parentFolderPath,
    spreadsheet_file_id: payload.spreadsheetFileId ? cleanId_(payload.spreadsheetFileId) : undefined,
    is_active: payload.isActive === undefined ? undefined : (payload.isActive ? 'TRUE' : 'FALSE'),
    inactive_reason: payload.inactiveReason,
    inactive_at: payload.inactiveAt,
    metadata_locks: payload.metadataLocks,
    default_kode_klasifikasi: payload.defaultKodeKlasifikasi,
    sort_order: payload.sortOrder,
    local_sort_order: payload.localSortOrder
  };
}

/** @private Sub-activity query, creation, mapping update, and numbering repository operations. */
const ConfigSubActivityRepo_ = {
  getSubActivitiesForSync: function (year, activityId) {
    const ss = this.getConfigSpreadsheet();
    return readSheetObjects_(ss, CONFIG_SHEETS.SUB_ACTIVITIES)
      .filter(row => Number(row.year) === Number(year) && row.activity_id === activityId)
      .sort(compareSubActivitiesByArchiveNumber_);
  },

  getSubActivities: function (year, activityId) {
    return this.getSubActivitiesForSync(year, activityId);
  },

  getSubActivityById: function (year, activityId, subActivityId) {
    return this.getSubActivitiesForSync(year, activityId).find(function (sub) {
      return sub.sub_activity_id === subActivityId;
    }) || null;
  },

  getInactiveSubActivities: function (year) {
    const selectedYear = Number(year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    const ss = this.getConfigSpreadsheet();
    return readSheetObjects_(ss, CONFIG_SHEETS.SUB_ACTIVITIES)
      .filter(row => Number(row.year) === selectedYear && !isTrue_(row.is_active))
      .sort((a, b) => String(a.activity_id).localeCompare(String(b.activity_id)) || Number(a.sort_order || 0) - Number(b.sort_order || 0));
  },

  getAllSubActivitiesForYear: function (year) {
    const ss = this.getConfigSpreadsheet();
    return readSheetObjects_(ss, CONFIG_SHEETS.SUB_ACTIVITIES)
      .filter(function (row) { return Number(row.year) === Number(year); });
  },

  addSubActivityRow: function (payload, folder) {
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = getOrCreateSheet_(ss, CONFIG_SHEETS.SUB_ACTIVITIES);
      ensureSubActivityHeaders_(sheet);
      const headers = getHeaders_(sheet);

      const allRowsForYear = readSheetObjects_(ss, CONFIG_SHEETS.SUB_ACTIVITIES)
        .filter(row => Number(row.year) === Number(payload.year));
      const existingRows = allRowsForYear.filter(row => row.activity_id === payload.activityId);
      let subActivityId = payload.subActivityId || slug_(payload.subActivityName);
      // Prevent slug collisions so lookups/updates never target the wrong row.
      const existingIds = {};
      existingRows.forEach(function (r) { existingIds[String(r.sub_activity_id || '')] = true; });
      if (existingIds[subActivityId]) {
        let suffix = 2;
        while (existingIds[subActivityId + '_' + suffix]) suffix++;
        subActivityId = subActivityId + '_' + suffix;
      }

      // Final numbering is reconciled globally after mutation; provisional value avoids blank sort_order.
      const newSortOrder = allRowsForYear.reduce(function (max, row) {
        const number = Number(row.sort_order) || 0;
        return number > max ? number : max;
      }, 0) + 1;
      const maxLocalOrder = existingRows.reduce(function (max, row) {
        const number = Number(row.local_sort_order) || 0;
        return number > max ? number : max;
      }, 0);
      const localSortOrder = payload.localSortOrder || (maxLocalOrder + 1);
      const shiftedSubActivities = [];

      const values = {
        year: payload.year,
        activity_id: payload.activityId,
        sub_activity_id: subActivityId,
        sub_activity_name: payload.subActivityName,
        formal_archive_name: payload.formalArchiveName || payload.subActivityName,
        folder_id: folder.getId(),
        folder_path: payload.folderPath || folder.getName(),
        no_folder: payload.noFolder || '',
        default_kode_klasifikasi: payload.defaultKodeKlasifikasi || '',
        allow_non_letter_document: payload.allowNonLetterDocument ? 'TRUE' : 'FALSE',
        is_active: 'TRUE',
        sort_order: newSortOrder,
        target_sheet_name: payload.targetSheetName || payload.subActivityName,
        mapping_status: payload.mappingStatus || 'PERLU_REVIEW',
        mapping_note: payload.mappingNote || '',
        rekap_row_number: payload.rekapRowNumber || '',
        inactive_reason: '',
        inactive_at: '',
        parent_folder_id: payload.parentFolderId || '',
        parent_folder_name: payload.parentFolderName || '',
        parent_folder_path: payload.parentFolderPath || '',
        spreadsheet_file_id: payload.spreadsheetFileId ? cleanId_(payload.spreadsheetFileId) : '',
        metadata_locks: payload.metadataLocks || '',
        local_sort_order: localSortOrder
      };
      const row = mapRowByHeaders_(headers, values);
      sheet.appendRow(row);
      const resultObj = objectFromHeaders_(headers, row);
      resultObj._shiftedSubActivities = shiftedSubActivities;
      return resultObj;
    });
  },

  updateSubActivityMapping: function (payload) {
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = ss.getSheetByName(CONFIG_SHEETS.SUB_ACTIVITIES);
      if (!sheet) throw new Error('Sheet config_sub_activities tidak ditemukan.');
      ensureSubActivityHeaders_(sheet);
      const rowIndex = findConfigRow_(sheet, {
        year: payload.year,
        activity_id: payload.activityId,
        sub_activity_id: payload.subActivityId
      });
      if (!rowIndex) throw new Error('Sub-kegiatan tidak ditemukan di config.');

      updateConfigRow_(sheet, rowIndex, buildSubActivityMappingUpdates_(payload));
      return objectFromHeaders_(getHeaders_(sheet), sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn()).getDisplayValues()[0]);
    });
  },

  updateSubActivityMappingsBatch: function (items) {
    if (!items || !items.length) return true;
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = ss.getSheetByName(CONFIG_SHEETS.SUB_ACTIVITIES);
      if (!sheet) throw new Error('Sheet config_sub_activities tidak ditemukan.');
      ensureSubActivityHeaders_(sheet);

      const headers = getHeaders_(sheet);
      const data = sheet.getDataRange().getValues();
      if (data.length <= 1) return true;

      const itemMap = {};
      items.forEach(payload => {
        const key = [payload.year, payload.activityId, payload.subActivityId].join('|');
        itemMap[key] = payload;
      });

      const yearIdx = headers.indexOf('year');
      const actIdx = headers.indexOf('activity_id');
      const subIdx = headers.indexOf('sub_activity_id');
      let modified = false;

      for (let r = 1; r < data.length; r++) {
        const row = data[r];
        const key = [row[yearIdx], row[actIdx], row[subIdx]].join('|');
        const payload = itemMap[key];
        if (payload) {
          modified = true;
          const updates = buildSubActivityMappingUpdates_(payload);
          Object.keys(updates).forEach(field => {
            if (updates[field] !== undefined) {
              const c = headers.indexOf(field);
              if (c !== -1) row[c] = updates[field];
            }
          });
        }
      }

      if (modified) {
        sheet.getRange(1, 1, data.length, data[0].length).setValues(data);
      }
      return true;
    });
  },

  bulkUpdateSubActivityNumbering: function (year, assignments) {
    const rows = assignments || [];
    if (!rows.length) return 0;
    const ss = this.getConfigSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG_SHEETS.SUB_ACTIVITIES);
    if (!sheet) return 0;
    ensureSubActivityHeaders_(sheet);
    const values = sheet.getDataRange().getValues();
    if (values.length < 2) return 0;
    const headers = values[0].map(normalizeHeader_);
    const yearCol = headers.indexOf('year');
    const activityCol = headers.indexOf('activity_id');
    const subCol = headers.indexOf('sub_activity_id');
    const sortCol = headers.indexOf('sort_order');
    const localCol = headers.indexOf('local_sort_order');
    const rowCol = headers.indexOf('rekap_row_number');
    const byKey = {};
    rows.forEach(function (assignment) {
      byKey[String(assignment.activityId) + '|' + String(assignment.subActivityId)] = assignment;
    });

    let changed = 0;
    for (let index = 1; index < values.length; index++) {
      if (Number(values[index][yearCol]) !== Number(year)) continue;
      const key = String(values[index][activityCol]) + '|' + String(values[index][subCol]);
      const assignment = byKey[key];
      if (!assignment) continue;
      if (localCol !== -1 && assignment.localSortOrder !== undefined &&
          String(values[index][localCol]) !== String(assignment.localSortOrder)) {
        values[index][localCol] = assignment.localSortOrder;
        changed++;
      }
      if (sortCol !== -1 && assignment.globalNumber !== undefined &&
          String(values[index][sortCol]) !== String(assignment.globalNumber)) {
        values[index][sortCol] = assignment.globalNumber;
        changed++;
      }
      if (rowCol !== -1 && assignment.rekapRowNumber !== undefined &&
          String(values[index][rowCol]) !== String(assignment.rekapRowNumber)) {
        values[index][rowCol] = assignment.rekapRowNumber;
        changed++;
      }
    }
    if (changed) {
      sheet.getRange(2, 1, values.length - 1, values[0].length).setValues(values.slice(1));
    }
    return changed;
  }
};
