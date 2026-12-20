'use strict';

function spreadsheetColumnToLetter_(column) {
  let num = Number(column);
  let letter = '';
  while (num > 0) {
    const rem = (num - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    num = Math.floor((num - 1) / 26);
  }
  return letter;
}

// Bersihkan nomor berkas & no folder baris nonaktif memakai headerMap yang sudah
// di-hoist serta nilai tampilan dari lookup bulk untuk menghindari N+1 RPC.
function clearInactiveRekapNumbers_(rekapSheet, headerMap, inactiveAssignments) {
  if (!inactiveAssignments.length) return 0;
  const nomorBerkasCol = findRekapHeaderColumnFromMap_(headerMap, REKAP_SUMMARY_COLUMNS.nomorBerkas);
  const noFolderCol = findRekapHeaderColumnFromMap_(headerMap, REKAP_SUMMARY_COLUMNS.noFolder);
  const targetCols = [nomorBerkasCol, noFolderCol].filter(Boolean);
  if (!targetCols.length) return 0;

  const lookup = buildRekapRowLookup_(rekapSheet);
  const cellsToClear = [];
  let clearedRows = 0;

  inactiveAssignments.forEach(function (assignment) {
    const rowIndex = findRekapRowForSubActivityFromLookup_(lookup, assignment.subActivity);
    if (!rowIndex) return;
    const offset = rowIndex - lookup.startRow;
    const rowValues = (offset >= 0 && offset < lookup.values.length) ? lookup.values[offset] : null;
    let cleared = false;

    targetCols.forEach(function (column) {
      const displayVal = (rowValues && column - 1 < rowValues.length)
        ? rowValues[column - 1]
        : rekapSheet.getRange(rowIndex, column).getDisplayValue();
      if (!String(displayVal || '').trim()) return;
      if (rowValues && column - 1 < rowValues.length) rowValues[column - 1] = '';
      cellsToClear.push({ row: rowIndex, col: column });
      cleared = true;
    });

    if (cleared) clearedRows++;
  });

  if (cellsToClear.length) {
    if (typeof rekapSheet.getRangeList === 'function') {
      const a1List = cellsToClear.map(function (pos) {
        return spreadsheetColumnToLetter_(pos.col) + pos.row;
      });
      rekapSheet.getRangeList(a1List).clearContent();
    } else {
      cellsToClear.forEach(function (pos) {
        rekapSheet.getRange(pos.row, pos.col).clearContent();
      });
    }
  }

  return clearedRows;
}

/** @private Perencanaan dan rekonsiliasi nomor arsip global lintas kegiatan. */
const SpreadsheetGlobalNumberImpl_ = {
  /**
   * Menyusun nomor arsip global lintas seluruh kegiatan pada satu tahun.
   * Urutan lokal dipulihkan dari detail/rekap hanya saat local_sort_order belum ada.
   */
  planGlobalArchiveNumbers: function (year) {
    const activities = ConfigRepository.getActivities(year);
    const activityById = {};
    activities.forEach(function (activity) {
      activityById[String(activity.activity_id || '')] = activity;
    });

    const contexts = {};
    const errors = [];
    function getContext_(spreadsheetId) {
      const id = String(spreadsheetId || '');
      if (!id) return null;
      if (contexts[id] !== undefined) return contexts[id];
      try {
        const ss = openSpreadsheetById_(id);
        const rekapSheet = findRekapSheet_(ss);
        contexts[id] = {
          ss: ss,
          rekapSheet: rekapSheet,
          rekapLookup: rekapSheet ? buildRekapRowLookup_(rekapSheet) : null
        };
      } catch (error) {
        contexts[id] = null;
        errors.push({ spreadsheetId: id, message: error.message });
      }
      return contexts[id];
    }

    const subActivities = ConfigRepository.getAllSubActivitiesForYear(year).map(function (source) {
      const subActivity = Object.assign({}, source);
      if (Number(subActivity.local_sort_order) > 0) return subActivity;

      const activity = activityById[String(subActivity.activity_id || '')];
      if (!activity) return subActivity;
      const spreadsheetId = subActivity.spreadsheet_file_id || activity.spreadsheet_file_id;
      const context = getContext_(spreadsheetId);
      if (!context) return subActivity;

      let detailNumber = '';
      let rekapNumber = '';
      let rekapFolderNumber = '';
      try {
        detailNumber = getDetailArchiveNumberForSubActivity_(context.ss, subActivity);
        if (context.rekapLookup) {
          const rowIndex = findRekapRowForSubActivityFromLookup_(context.rekapLookup, subActivity);
          if (rowIndex) {
            const offset = rowIndex - context.rekapLookup.startRow;
            const row = context.rekapLookup.values[offset] || [];
            rekapNumber = String(row[context.rekapLookup.nomorBerkasCol - 1] || '').trim();
            rekapFolderNumber = String(row[context.rekapLookup.noFolderCol - 1] || '').trim();
          }
        }
      } catch (error) {
        errors.push({ spreadsheetId: String(spreadsheetId || ''), subActivityId: subActivity.sub_activity_id, message: error.message });
      }
      subActivity._observed_archive_number = detailNumber || rekapNumber || rekapFolderNumber || '';
      return subActivity;
    });

    const plan = buildGlobalArchiveNumberPlan_(activities, subActivities);
    plan.errors = errors;
    return plan;
  },

  /**
   * Menerapkan satu sumber nomor global ke Config, Rekap, dan semua baris Detail.
   * Rekap: Nomor Berkas = No Folder = nomor global.
   * Detail: Nomor Berkas = nomor global; No Folder tetap Nomor Item Arsip.
   */
  reconcileGlobalArchiveNumbers: function (year, options) {
    options = options || {};
    const applyChanges = options.apply !== false;
    const plan = this.planGlobalArchiveNumbers(year);
    const report = {
      year: Number(year),
      applied: applyChanges,
      totalActive: plan.totalActive,
      configCellsUpdated: 0,
      rekapRowsUpdated: 0,
      detailRowsUpdated: 0,
      createdRows: 0,
      repairedPointers: 0,
      inactiveRowsCleared: 0,
      ambiguousRows: [],
      errors: (plan.errors || []).slice(),
      assignments: plan.activeAssignments.map(function (assignment) {
        return {
          activityId: assignment.activityId,
          subActivityId: assignment.subActivityId,
          subActivityName: assignment.subActivity.sub_activity_name,
          localSortOrder: assignment.localSortOrder,
          globalNumber: assignment.globalNumber
        };
      })
    };
    if (!applyChanges) return report;

    const grouped = {};
    plan.assignments.forEach(function (assignment) {
      const spreadsheetId = String(
        assignment.subActivity.spreadsheet_file_id || assignment.activity.spreadsheet_file_id || ''
      );
      if (!spreadsheetId) {
        if (assignment.isActive) {
          report.errors.push({ subActivityId: assignment.subActivityId, message: 'Spreadsheet arsip belum dipetakan.' });
        }
        return;
      }
      if (!grouped[spreadsheetId]) grouped[spreadsheetId] = [];
      grouped[spreadsheetId].push(assignment);
    });

    Object.keys(grouped).forEach(function (spreadsheetId) {
      let ss;
      let rekapSheet;
      try {
        ss = openSpreadsheetById_(spreadsheetId);
        rekapSheet = findRekapSheet_(ss);
        if (!rekapSheet) throw new Error('Sheet rekap tidak ditemukan.');
        ensureRekapDocumentColumns_(rekapSheet);
      } catch (error) {
        report.errors.push({ spreadsheetId: spreadsheetId, message: error.message });
        return;
      }

      const headerMap = getRekapHeaderMap_(rekapSheet);
      let lookup = buildRekapRowLookup_(rekapSheet);
      const activeAssignments = grouped[spreadsheetId].filter(function (a) { return a.isActive; });
      const inactiveAssignments = grouped[spreadsheetId].filter(function (a) { return !a.isActive; });

      activeAssignments.forEach(function (assignment) {
        const activity = assignment.activity;
        const subActivity = Object.assign({}, assignment.subActivity, {
          sort_order: assignment.globalNumber,
          local_sort_order: assignment.localSortOrder
        });
        const stableRows = findStableRekapRowsFromLookup_(lookup, subActivity);
        if (stableRows.length > 1) {
          report.ambiguousRows.push({ subActivityId: assignment.subActivityId, spreadsheetId: spreadsheetId, rows: stableRows.slice(), reason: 'duplicate_stable_identity' });
          return;
        }

        let rowIndex = findRekapRowForSubActivityFromLookup_(lookup, subActivity);
        let createdNow = false;
        if (!rowIndex) {
          const possibleRows = findPossibleRekapRowsFromLookup_(lookup, subActivity);
          if (possibleRows.length) {
            report.ambiguousRows.push({ subActivityId: assignment.subActivityId, spreadsheetId: spreadsheetId, rows: possibleRows, reason: 'ambiguous_candidates' });
            return;
          }
          try {
            const created = SpreadsheetService.appendRekapRowIfPresent(activity, subActivity);
            if (!created || !created.rowNumber) throw new Error('Baris rekap tidak dapat dibuat.');
            rowIndex = created.rowNumber;
            createdNow = true;
            report.createdRows++;
            lookup = buildRekapRowLookup_(rekapSheet);
          } catch (error) {
            report.errors.push({ spreadsheetId: spreadsheetId, subActivityId: assignment.subActivityId, message: error.message });
            return;
          }
        }

        try {
          writeRekapIdentity_(rekapSheet, rowIndex, activity, subActivity, { respectManualLocks: true });
          setRekapStaticCell_(rekapSheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.nomorBerkas, assignment.globalNumber);
          setRekapStaticCell_(rekapSheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.noFolder, assignment.globalNumber);
          writeRekapIdentityMarker_(rekapSheet, rowIndex, subActivity);
          report.rekapRowsUpdated++;

          const detailSheet = ensureDetailSheet_(ss, activity, subActivity);
          report.detailRowsUpdated += writeDetailArchiveNumber_(detailSheet, assignment.globalNumber).changedRows;
          if (createdNow) {
            SpreadsheetService.updateRekapSummary(activity, subActivity, {});
            lookup = buildRekapRowLookup_(rekapSheet);
          }
        } catch (error) {
          report.errors.push({ spreadsheetId: spreadsheetId, subActivityId: assignment.subActivityId, message: error.message });
        }
      });

      report.inactiveRowsCleared += clearInactiveRekapNumbers_(rekapSheet, headerMap, inactiveAssignments);

      sortRekapSheetByNomorBerkas_(rekapSheet);
      lookup = buildRekapRowLookup_(rekapSheet);
      activeAssignments.forEach(function (assignment) {
        const subActivity = Object.assign({}, assignment.subActivity, { sort_order: assignment.globalNumber });
        const actualRow = findRekapRowForSubActivityFromLookup_(lookup, subActivity);
        if (!actualRow) return;
        assignment.rekapRowNumber = actualRow;
        if (Number(assignment.subActivity.rekap_row_number) !== Number(actualRow)) {
          report.repairedPointers++;
        }
      });
    });

    report.configCellsUpdated = ConfigRepository.bulkUpdateSubActivityNumbering(
      year,
      plan.assignments.map(function (a) {
        return { activityId: a.activityId, subActivityId: a.subActivityId, localSortOrder: a.localSortOrder, globalNumber: a.globalNumber, rekapRowNumber: a.rekapRowNumber };
      })
    );
    CacheHelper.invalidate(year);
    return report;
  }
};
