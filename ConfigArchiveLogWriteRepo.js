'use strict';

/** @private Build normalized archive_log row field map. */
function buildArchiveLogValues_(row, defaultEmptySource) {
  return {
    archive_id: row.archive_id,
    year: row.year,
    activity_id: row.activity_id,
    sub_activity_id: row.sub_activity_id,
    source_file_id: defaultEmptySource ? (row.source_file_id || '') : row.source_file_id,
    final_file_id: row.final_file_id,
    final_file_name: row.final_file_name,
    target_folder_id: row.target_folder_id || '',
    target_folder_name: row.target_folder_name || '',
    target_folder_path: row.target_folder_path || '',
    spreadsheet_file_id: row.spreadsheet_file_id,
    spreadsheet_row_number: row.spreadsheet_row_number,
    status: row.status,
    created_at: row.created_at,
    created_by: row.created_by,
    error_message: row.error_message || '',
    metadata_json: row.metadata_json || ''
  };
}

/** @private Archive log append and update write repository operations. */
const ConfigArchiveLogWriteRepo_ = {
  appendArchiveLog: function (row) {
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = getOrCreateSheet_(ss, CONFIG_SHEETS.ARCHIVE_LOG);
      ensureHeaders_(sheet, ARCHIVE_LOG_HEADERS);
      const values = buildArchiveLogValues_(row, false);
      sheet.appendRow(mapRowByHeaders_(getHeaders_(sheet), values));
    });
  },

  appendArchiveLogsBulk: function (logs) {
    if (!logs || logs.length === 0) return;
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = getOrCreateSheet_(ss, CONFIG_SHEETS.ARCHIVE_LOG);
      ensureHeaders_(sheet, ARCHIVE_LOG_HEADERS);
      const headers = getHeaders_(sheet);
      const newRows = logs.map(function (row) {
        return mapRowByHeaders_(headers, buildArchiveLogValues_(row, true));
      });
      sheet.getRange(sheet.getLastRow() + 1, 1, newRows.length, headers.length).setValues(newRows);
    });
  },

  updateArchiveLog: function (archiveId, updates) {
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = ss.getSheetByName(CONFIG_SHEETS.ARCHIVE_LOG);
      if (!sheet) return false;
      const ctx = this._scanArchiveLogColumn_(sheet, 'archive_id');
      if (!ctx) return false;
      for (let k = ctx.keyValues.length - 1; k >= 0; k--) {
        if (ctx.keyValues[k][0] === archiveId) {
          updateConfigRow_(sheet, k + 2, updates);
          return true;
        }
      }
      return false;
    });
  },

  updateArchiveLogsBulk: function (items) {
    if (!items || items.length === 0) return 0;
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = ss.getSheetByName(CONFIG_SHEETS.ARCHIVE_LOG);
      if (!sheet || sheet.getLastRow() < 2) return 0;
      const headers = getHeaders_(sheet);
      const archiveIdCol = headers.indexOf('archive_id');
      if (archiveIdCol === -1) return 0;
      const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues();
      const updatesById = {};
      items.forEach(function (item) {
        if (item && item.archiveId) updatesById[String(item.archiveId)] = item.updates || {};
      });
      let updated = 0;
      data.forEach(function (row) {
        const changes = updatesById[String(row[archiveIdCol] || '')];
        if (!changes) return;
        Object.keys(changes).forEach(function (field) {
          const column = headers.indexOf(field);
          if (column !== -1 && changes[field] !== undefined) row[column] = changes[field];
        });
        updated++;
      });
      if (updated) sheet.getRange(2, 1, data.length, headers.length).setValues(data);
      return updated;
    });
  }
};
