'use strict';

function deleteContiguousRekapRows_(rekapSheet, startRow, runLength) {
  if (runLength <= 0) return 0;
  if (runLength > 1 && typeof rekapSheet.deleteRows === 'function') {
    rekapSheet.deleteRows(startRow, runLength);
  } else {
    for (let r = startRow + runLength - 1; r >= startRow; r--) {
      rekapSheet.deleteRow(r);
    }
  }
  return runLength;
}

/** @private Pembersihan sheet detail yatim yang kosong dan baris Rekap yatim yang kosong. */
const SpreadsheetOrphanCleanupImpl_ = {
  cleanupOrphanedLainLainSheets: function (year) {
    return this._cleanupOrphanedSheets_(year, 'lain_lain');
  },

  cleanupAllOrphanedSheets: function (year) {
    return this._cleanupOrphanedSheets_(year, '');
  },

  _cleanupOrphanedSheets_: function (year, onlyActivityId) {
    const resolvedYear = Validator.requireYear(year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
    const config = CacheHelper.getConfig(resolvedYear);
    const activities = (config.activities || []).filter(function (activity) {
      return activity && activity.activity_id;
    });

    const subsBySpreadsheet = Object.create(null);
    const activityBySpreadsheet = Object.create(null);
    const shared = new Set();
    function register(id, activity) {
      if (!subsBySpreadsheet[id]) {
        subsBySpreadsheet[id] = [];
        activityBySpreadsheet[id] = activity;
      } else if (activityBySpreadsheet[id].activity_id !== activity.activity_id) {
        shared.add(id);
      }
    }

    activities.forEach(function (activity) {
      const rootSsId = cleanId_(activity.spreadsheet_file_id || '');
      if (rootSsId) register(rootSsId, activity);
      const actSubs = ConfigRepository.getSubActivitiesForSync(resolvedYear, activity.activity_id);
      actSubs.forEach(function (sub) {
        const ssId = cleanId_(sub.spreadsheet_file_id || activity.spreadsheet_file_id || '');
        if (!ssId) return;
        register(ssId, activity);
        subsBySpreadsheet[ssId].push(sub);
      });
    });

    const removedSheets = [];
    let removedRows = 0;
    let skippedNonEmptySheets = 0;
    let spreadsheetsChecked = 0;

    function addValidSheetName_(set, name) {
      const raw = String(name || '').trim();
      if (!raw) return;
      set[raw.toLowerCase()] = true;
      const norm = normalizeSheetName_(raw);
      if (norm) set[norm.toLowerCase()] = true;
    }

    // Nilai 0, false, rumus dengan hasil kosong, dan catatan tetap merupakan data.
    function hasContent_(row) {
      return row.some(function (cell) { return cell !== ''; });
    }

    function isEmptySheet_(sheet) {
      // Termasuk judul dan kolom tambahan di luar format standar arsip.
      if (sheet.getLastRow() !== 0 || sheet.getLastColumn() !== 0) return false;
      if (sheet.getCharts().length || sheet.getImages().length || sheet.getDrawings().length) return false;
      // Catatan saja tidak selalu memperluas rentang data.
      const range = sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns());
      return range.isBlank() && !range.getNotes().some(hasContent_);
    }

    Object.keys(subsBySpreadsheet).forEach(function (ssId) {
      const activity = activityBySpreadsheet[ssId];
      if (onlyActivityId && activity.activity_id !== onlyActivityId) return;
      // Jangan menebak kepemilikan saat konfigurasi tidak lengkap atau dipakai bersama.
      if (shared.has(ssId) || !subsBySpreadsheet[ssId].length) return;
      const ss = openSpreadsheetById_(ssId);
      spreadsheetsChecked++;

      const subs = subsBySpreadsheet[ssId] || [];
      const activeSubs = subs.filter(function (sub) { return isTrue_(sub.is_active); });
      const protectedSubs = subs.filter(function (sub) {
        if (isTrue_(sub.is_active)) return true;
        const reason = String(sub.inactive_reason || '').trim();
        // Pertahankan sheet sub-kegiatan yang hanya dinonaktifkan secara manual (bukan terhapus/re-mapped)
        return !reason || reason === SUB_ACTIVITY_INACTIVE_REASON.MANUAL;
      });

      const validSheetNames = Object.create(null);
      addValidSheetName_(validSheetNames, REKAP_SHEET_NAME);
      addValidSheetName_(validSheetNames, DEFAULT_DETAIL_SHEET_NAME);
      const rekapSheet = findRekapSheet_(ss);
      if (rekapSheet) addValidSheetName_(validSheetNames, rekapSheet.getName());

      protectedSubs.forEach(function (sub) {
        addValidSheetName_(validSheetNames, sub.target_sheet_name);
        addValidSheetName_(validSheetNames, sub.sub_activity_name);
        addValidSheetName_(validSheetNames, sub.formal_archive_name);
      });

      // 1. Hapus sheet detail yatim yang kosong (jangan pernah hapus sheet terakhir atau sheet berisi data)
      if (!rekapSheet) return;
      const sheets = ss.getSheets().slice();
      let remainingSheetCount = sheets.length;
      for (let i = 0; i < sheets.length; i++) {
        if (remainingSheetCount <= 1) break;
        const sheet = sheets[i];
        const sName = String(sheet.getName() || '').trim();
        if (validSheetNames[sName.toLowerCase()]) continue;
        if (!isEmptySheet_(sheet)) {
          skippedNonEmptySheets++;
          continue;
        }
        ss.deleteSheet(sheet);
        remainingSheetCount--;
        removedSheets.push(sName);
      }

      // 2. Hapus baris Rekap yatim yang kosong memakai array bulk values/notes/formulas
      const count = rekapSheet.getLastRow() - REKAP_DATA_START_ROW + 1;
      if (count <= 0) return;
      const lookup = buildRekapRowLookup_(rekapSheet);
      const claimed = new Set();
      protectedSubs.forEach(function (sub) {
        claimed.add(Number(sub.rekap_row_number));
        claimed.add(findRekapRowForSubActivityFromLookup_(lookup, sub));
      });
      const width = rekapSheet.getMaxColumns();
      const range = rekapSheet.getRange(REKAP_DATA_START_ROW, 1, count, width);
      const values = range.getValues();
      const notes = range.getNotes();
      const formulas = range.getFormulas();
      const before = removedRows;
      try {
        let runStart = 0;
        let runLength = 0;
        for (let i = count - 1; i >= 0; i--) {
          const row = REKAP_DATA_START_ROW + i;
          const isBlankUnclaimed = !claimed.has(row) &&
            !hasContent_(values[i]) &&
            !hasContent_(notes[i]) &&
            !hasContent_(formulas[i]);
          if (isBlankUnclaimed) {
            runStart = row;
            runLength++;
          } else if (runLength > 0) {
            removedRows += deleteContiguousRekapRows_(rekapSheet, runStart, runLength);
            runStart = 0;
            runLength = 0;
          }
        }
        if (runLength > 0) {
          removedRows += deleteContiguousRekapRows_(rekapSheet, runStart, runLength);
        }
      } finally {
        if (removedRows > before && activeSubs.length) {
          SpreadsheetService.reconcileRekapSubActivities(activity, activeSubs);
        }
      }
    });

    CacheHelper.invalidate(resolvedYear);
    return {
      success: true,
      year: resolvedYear,
      removedSheets: removedSheets,
      removedRows: removedRows,
      skippedNonEmptySheets: skippedNonEmptySheets,
      spreadsheetsChecked: spreadsheetsChecked
    };
  }
};
