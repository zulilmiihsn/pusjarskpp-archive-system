'use strict';

/** @private Archive log read, map, delete, and row-pointer repository operations. */
const ConfigArchiveLogRepo_ = {
  // Scan only header + single key column; keyValues[k] maps to sheet row (k + 2).
  _scanArchiveLogColumn_: function (sheet, keyHeaderName) {
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 2) return null;
    const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(normalizeHeader_);
    const keyCol = headers.indexOf(keyHeaderName);
    if (keyCol === -1) return null;
    const keyValues = sheet.getRange(2, keyCol + 1, lastRow - 1, 1).getDisplayValues();
    return { headers: headers, lastRow: lastRow, lastCol: lastCol, keyCol: keyCol, keyValues: keyValues };
  },

  getArchiveLogKeyMap: function (year) {
    const selectedYear = Number(year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    const ss = this.getConfigSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG_SHEETS.ARCHIVE_LOG);
    if (!sheet) return {};
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 2) return {};
    const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(normalizeHeader_);
    const ssCol = headers.indexOf('spreadsheet_file_id');
    const rowCol = headers.indexOf('spreadsheet_row_number');
    const fileCol = headers.indexOf('final_file_id');
    const yearCol = headers.indexOf('year');
    const statusCol = headers.indexOf('status');
    const data = sheet.getRange(2, 1, lastRow - 1, lastCol).getDisplayValues();
    const map = {};
    const completed = new Set();
    data.forEach(function (r) {
      const otherYear = yearCol !== -1 && r[yearCol] && Number(r[yearCol]) !== selectedYear;
      const logEntry = otherYear ? null : objectFromHeaders_(headers, r);
      const finalFileId = fileCol !== -1 ? cleanId_(r[fileCol] || '') : '';
      const fileKey = 'file:' + finalFileId;
      const isCompleted = [STATUS.COMPLETED, 'SUCCESS'].includes(r[statusCol]);
      // Reserve completed Drive IDs across years without exposing another year's log.
      if (finalFileId && isCompleted) {
        map[fileKey] = otherYear || completed.has(fileKey) ? { syncConflict: true } : logEntry;
        completed.add(fileKey);
      } else if (logEntry && finalFileId && !completed.has(fileKey)) {
        map[fileKey] = logEntry;
      }
      if (!logEntry) return;
      const spreadsheetId = ssCol !== -1 ? cleanId_(r[ssCol] || '') : '';
      const rowNumber = rowCol !== -1 ? String(r[rowCol] || '').trim() : '';
      if (spreadsheetId && rowNumber) {
        const sheetKey = detailArchiveRowKey_(spreadsheetId, logEntry.activity_id, logEntry.sub_activity_id, rowNumber);
        map[sheetKey] = logEntry;
      }
    });
    return map;
  },

  getArchiveLogFileIdMap: function (completedOnly) {
    const ss = this.getConfigSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG_SHEETS.ARCHIVE_LOG);
    if (!sheet) return {};
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 2) return {};
    const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(normalizeHeader_);
    const fileCol = headers.indexOf('final_file_id');
    const archiveCol = headers.indexOf('archive_id');
    const yearCol = headers.indexOf('year');
    const statusCol = headers.indexOf('status');
    if (completedOnly && [fileCol, archiveCol, statusCol].includes(-1)) {
      throw new Error('Kolom riwayat arsip belum lengkap.');
    }
    if (fileCol === -1 || archiveCol === -1) return {};
    const width = Math.max(fileCol, archiveCol, yearCol, statusCol) + 1;
    const data = sheet.getRange(2, 1, lastRow - 1, width).getDisplayValues();
    const map = {};
    data.forEach(function (r) {
      if (statusCol !== -1 && r[statusCol] === STATUS.DRAFT) return;
      if (completedOnly && ![STATUS.COMPLETED, 'SUCCESS'].includes(r[statusCol])) return;
      const fid = cleanId_(r[fileCol] || '');
      if (!fid) return;
      map[fid] = { archive_id: r[archiveCol], year: yearCol !== -1 ? r[yearCol] : '' };
    });
    return map;
  },

  getArchiveLog: function (archiveId) {
    const ss = this.getConfigSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG_SHEETS.ARCHIVE_LOG);
    if (!sheet) return null;
    const ctx = this._scanArchiveLogColumn_(sheet, 'archive_id');
    if (!ctx) return null;
    for (let k = ctx.keyValues.length - 1; k >= 0; k--) {
      if (ctx.keyValues[k][0] === archiveId) {
        const rowVals = sheet.getRange(k + 2, 1, 1, ctx.lastCol).getDisplayValues()[0];
        return objectFromHeaders_(ctx.headers, rowVals);
      }
    }
    return null;
  },

  getArchiveLogByFileId: function (fileId) {
    if (!fileId) return null;
    const ss = this.getConfigSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG_SHEETS.ARCHIVE_LOG);
    if (!sheet) return null;
    const ctx = this._scanArchiveLogColumn_(sheet, 'final_file_id');
    if (!ctx) return null;
    const statusCol = ctx.headers.indexOf('status');
    const target = cleanId_(fileId);
    for (let k = ctx.keyValues.length - 1; k >= 0; k--) {
      if (cleanId_(ctx.keyValues[k][0]) === target) {
        const rowVals = sheet.getRange(k + 2, 1, 1, ctx.lastCol).getDisplayValues()[0];
        if (statusCol !== -1 && rowVals[statusCol] === STATUS.DRAFT) continue;
        return objectFromHeaders_(ctx.headers, rowVals);
      }
    }
    return null;
  },

  deleteDraftLog: function (archiveId) {
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = ss.getSheetByName(CONFIG_SHEETS.ARCHIVE_LOG);
      if (!sheet) return null;
      const ctx = this._scanArchiveLogColumn_(sheet, 'archive_id');
      if (!ctx) return null;
      const statusCol = ctx.headers.indexOf('status');
      const sourceFileCol = ctx.headers.indexOf('source_file_id');
      if (statusCol === -1) return null;
      for (let k = ctx.keyValues.length - 1; k >= 0; k--) {
        if (ctx.keyValues[k][0] === archiveId) {
          const rowNum = k + 2;
          const rowVals = sheet.getRange(rowNum, 1, 1, ctx.lastCol).getDisplayValues()[0];
          if (rowVals[statusCol] === STATUS.DRAFT) {
            const sourceFileId = sourceFileCol !== -1 ? rowVals[sourceFileCol] : '';
            sheet.deleteRow(rowNum);
            return sourceFileId || null;
          }
        }
      }
      return null;
    });
  },

  deleteArchiveLog: function (archiveId) {
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = ss.getSheetByName(CONFIG_SHEETS.ARCHIVE_LOG);
      if (!sheet) return false;
      const ctx = this._scanArchiveLogColumn_(sheet, 'archive_id');
      if (!ctx) return false;
      for (let k = ctx.keyValues.length - 1; k >= 0; k--) {
        if (ctx.keyValues[k][0] === archiveId) {
          sheet.deleteRow(k + 2);
          return true;
        }
      }
      return false;
    });
  },

  updateArchiveLogRowPointers: function (spreadsheetId, activityId, subActivityId, rowByFile, rowByOriginalRow) {
    const sheet = this.getConfigSpreadsheet().getSheetByName(CONFIG_SHEETS.ARCHIVE_LOG);
    if (!sheet || sheet.getLastRow() < 2 || (!rowByFile.size && !(rowByOriginalRow && rowByOriginalRow.size))) return;
    const headers = getHeaders_(sheet);
    const columns = ['spreadsheet_file_id', 'activity_id', 'sub_activity_id', 'final_file_id', 'spreadsheet_row_number']
      .map(name => headers.indexOf(name));
    if (columns.some(col => col < 0)) throw new Error('Header riwayat arsip belum lengkap.');
    const [bookCol, actCol, subCol, fileCol, rowCol] = columns;
    const count = sheet.getLastRow() - 1;
    const data = sheet.getRange(2, 1, count, Math.max(...columns) + 1).getDisplayValues();
    let changed = false;
    const next = data.map(row => {
      let position = null;
      if (cleanId_(row[bookCol]) === spreadsheetId && row[actCol] === activityId && row[subCol] === subActivityId) {
        const fileId = cleanId_(row[fileCol]);
        // A stale row hint must never attach a known file to a different archive.
        position = fileId ? rowByFile.get(fileId) : rowByOriginalRow?.get(Number(row[rowCol]));
      }
      if (!position || position === Number(row[rowCol])) return [row[rowCol]];
      changed = true;
      return [position];
    });
    if (changed) sheet.getRange(2, rowCol + 1, count, 1).setValues(next);
  },

  decrementArchiveLogRows: function (spreadsheetFileId, thresholdRow, activityId, subActivityId) {
    if (!spreadsheetFileId || !thresholdRow) return 0;
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = ss.getSheetByName(CONFIG_SHEETS.ARCHIVE_LOG);
      if (!sheet) return 0;
      const lastRow = sheet.getLastRow();
      const lastCol = sheet.getLastColumn();
      if (lastRow < 2) return 0;
      const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(normalizeHeader_);
      const ssCol = headers.indexOf('spreadsheet_file_id');
      const rowCol = headers.indexOf('spreadsheet_row_number');
      const activityCol = headers.indexOf('activity_id');
      const subActivityCol = headers.indexOf('sub_activity_id');
      if (ssCol < 0 || rowCol < 0 || activityCol < 0 || subActivityCol < 0) return 0;

      const n = lastRow - 1;
      const maxCol = Math.max(ssCol, rowCol, activityCol, subActivityCol) + 1;
      const rows = sheet.getRange(2, 1, n, maxCol).getDisplayValues();
      const targetSs = cleanId_(spreadsheetFileId);
      let updatedCount = 0;
      const newColumn = [];
      for (let i = 0; i < n; i++) {
        const row = rows[i];
        let cell = row[rowCol];
        if (cleanId_(row[ssCol]) === targetSs &&
            row[activityCol] === activityId && row[subActivityCol] === subActivityId) {
          const rowNum = parseInt(row[rowCol], 10);
          if (!isNaN(rowNum) && rowNum > thresholdRow) {
            cell = rowNum - 1;
            updatedCount++;
          }
        }
        newColumn.push([cell]);
      }
      if (updatedCount > 0) {
        sheet.getRange(2, rowCol + 1, newColumn.length, 1).setValues(newColumn);
      }
      return updatedCount;
    });
  }
};
