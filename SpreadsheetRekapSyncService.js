'use strict';

/** @private Identitas sub-kegiatan, rekonsiliasi Rekap, status nonaktif, dan tautan dokumen. */
const SpreadsheetRekapSyncImpl_ = {
  updateRekapSubActivityIdentity: function (activity, previousSubActivity, nextSubActivity) {
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, nextSubActivity || previousSubActivity));
    const sheet = findRekapSheet_(ss);
    if (!sheet) return null;

    ensureRekapDocumentColumns_(sheet);
    const rowIndex = findRekapRowForSubActivity_(sheet, nextSubActivity) ||
      findRekapRowForSubActivity_(sheet, previousSubActivity);
    if (!rowIndex) return null;

    writeRekapIdentity_(sheet, rowIndex, activity, nextSubActivity || previousSubActivity);
    sortRekapSheetByNomorBerkas_(sheet);
    const resolvedRowIndex = findRekapRowForSubActivity_(sheet, nextSubActivity || previousSubActivity) || rowIndex;

    return {
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      sheetName: sheet.getName(),
      rowNumber: resolvedRowIndex
    };
  },

  /**
   * Rekonsiliasi non-destruktif antara config sub-kegiatan dan baris rekap.
   * Tidak menghapus baris ambigu. Identitas yang bisa dibuktikan lewat marker,
   * folder_id, atau nama unik diperbaiki dan rekap_row_number disegarkan.
   */
  reconcileRekapSubActivities: function (activity, subActivities) {
    const report = {
      repairedIdentities: 0,
      repairedPointers: 0,
      createdRows: 0,
      duplicateStableRows: [],
      missingSubActivityIds: []
    };
    const rows = (subActivities || []).filter(function (sub) {
      return sub && sub.sub_activity_id;
    });
    if (!rows.length) return report;

    const grouped = {};
    rows.forEach(function (sub) {
      const spreadsheetId = String(sub.spreadsheet_file_id || activity.spreadsheet_file_id || '');
      if (!spreadsheetId) return;
      if (!grouped[spreadsheetId]) grouped[spreadsheetId] = [];
      grouped[spreadsheetId].push(sub);
    });

    Object.keys(grouped).forEach(function (spreadsheetId) {
      const ss = openSpreadsheetById_(spreadsheetId);
      const sheet = findRekapSheet_(ss);
      if (!sheet) return;
      ensureRekapDocumentColumns_(sheet);

      let lookup = buildRekapRowLookup_(sheet);
      grouped[spreadsheetId].forEach(function (sub) {
        const stableRows = findStableRekapRowsFromLookup_(lookup, sub);
        if (stableRows.length > 1) {
          report.duplicateStableRows.push({
            subActivityId: sub.sub_activity_id,
            rows: stableRows.slice()
          });
        }

        let rowIndex = findRekapRowForSubActivityFromLookup_(lookup, sub);
        if (!rowIndex) {
          const possibleRows = findPossibleRekapRowsFromLookup_(lookup, sub);
          if (possibleRows.length) {
            // Ada baris lama yang mungkin milik sub-kegiatan ini. Jangan menebak
            // atau membuat duplikat; laporkan agar diperiksa manual.
            report.duplicateStableRows.push({
              subActivityId: sub.sub_activity_id,
              rows: possibleRows,
              reason: 'ambiguous_candidates'
            });
            return;
          }

          // Tidak ada marker, folder, nama, atau nomor yang cocok. Baris benar-benar
          // hilang, jadi aman dibuat ulang lalu dihitung dari sheet rincian.
          const created = SpreadsheetService.appendRekapRowIfPresent(activity, sub);
          if (!created || !created.rowNumber) {
            report.missingSubActivityIds.push(sub.sub_activity_id);
            return;
          }
          report.createdRows++;
          const summaryResult = SpreadsheetService.updateRekapSummary(activity, sub, {});
          rowIndex = summaryResult && summaryResult.rowNumber
            ? summaryResult.rowNumber
            : created.rowNumber;
          lookup = buildRekapRowLookup_(sheet);
        }

        if (rekapIdentityNeedsRepair_(lookup, rowIndex, activity, sub)) {
          writeRekapIdentity_(sheet, rowIndex, activity, sub, { respectManualLocks: true });
          report.repairedIdentities++;
          lookup = buildRekapRowLookup_(sheet);
        }
      });

      if (report.repairedIdentities || report.createdRows) {
        sortRekapSheetByNomorBerkas_(sheet);
      }

      lookup = buildRekapRowLookup_(sheet);
      grouped[spreadsheetId].forEach(function (sub) {
        const actualRow = findRekapRowForSubActivityFromLookup_(lookup, sub);
        if (!actualRow) return;
        if (Number(sub.rekap_row_number) === Number(actualRow)) return;
        ConfigRepository.updateSubActivityMapping({
          year: sub.year || activity.year,
          activityId: sub.activity_id || activity.activity_id,
          subActivityId: sub.sub_activity_id,
          rekapRowNumber: actualRow
        });
        sub.rekap_row_number = actualRow;
        report.repairedPointers++;
      });
    });

    return report;
  },

  markRekapSubActivityInactive: function (activity, subActivity, reason) {
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
    const sheet = findRekapSheet_(ss);
    if (!sheet) return null;

    ensureRekapDocumentColumns_(sheet);
    const rowIndex = findRekapRowForSubActivity_(sheet, subActivity);
    if (!rowIndex) return null;

    const headerMap = getRekapHeaderMap_(sheet);
    const message = reason ? 'Nonaktif: ' + reason : 'Nonaktif';
    setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.ket, message, true);

    return {
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      sheetName: sheet.getName(),
      rowNumber: rowIndex
    };
  },

  clearRekapSubActivityInactiveMark: function (activity, subActivity) {
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
    const sheet = findRekapSheet_(ss);
    if (!sheet) return null;

    const rowIndex = findRekapRowForSubActivity_(sheet, subActivity);
    if (!rowIndex) return null;

    const column = findRekapHeaderColumn_(sheet, REKAP_SUMMARY_COLUMNS.ket);
    if (column) {
      const cell = sheet.getRange(rowIndex, column);
      const value = String(cell.getDisplayValue() || '');
      if (value.toLowerCase().indexOf('nonaktif') === 0) cell.clearContent();
    }

    return {
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      sheetName: sheet.getName(),
      rowNumber: rowIndex
    };
  },

  updateArchiveDocumentLink: function (activity, subActivity, categoryName, file) {
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
    const sheet = findRekapSheet_(ss);
    if (!sheet) throw new Error('Sheet rekap "' + REKAP_SHEET_NAME + '" tidak ditemukan.');

    const category = resolveRekapDocumentCategory_(categoryName);
    if (!category) throw new Error('Kategori dokumen tidak dikenal: ' + categoryName);

    ensureRekapDocumentColumns_(sheet);
    const column = findRekapHeaderColumn_(sheet, category.match);
    if (!column) throw new Error('Kolom "' + category.label + '" tidak ditemukan di sheet rekap.');

    const rowIndex = findOrCreateRekapRow_(sheet, activity, subActivity);
    const displayName = file && file.name ? file.name : category.label;
    const linkUrl = file && file.url ? file.url : '';
    const cell = sheet.getRange(rowIndex, column);

    if (linkUrl) {
      const hsep = typeof formulaSep_ === 'function' ? formulaSep_(ss) : ';';
      cell.setFormula('=HYPERLINK("' + linkUrl + '"' + hsep + ' "' + displayName.replace(/"/g, '""').replace(/\n/g, '" & CHAR(10) & "') + '")');
    } else {
      cell.setValue(sanitizeCellValue_(linkUrl || displayName));
    }
    cell.setWrap(true).setVerticalAlignment('middle').setFontFamily('Bookman Old Style').setFontSize(11);

    return {
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      sheetName: sheet.getName(),
      rowNumber: rowIndex,
      columnNumber: column,
      category: category.label
    };
  },

  clearArchiveDocumentLink: function (activity, subActivity, categoryName) {
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
    const sheet = findRekapSheet_(ss);
    if (!sheet) return null;

    const category = resolveRekapDocumentCategory_(categoryName);
    if (!category) return null;

    const column = findRekapHeaderColumn_(sheet, category.match);
    if (!column) return null;

    const rowIndex = findRekapRowForSubActivity_(sheet, subActivity);
    if (!rowIndex) return null;

    sheet.getRange(rowIndex, column).clearContent();

    return {
      spreadsheetId: ss.getId(),
      rowNumber: rowIndex,
      columnNumber: column,
      category: category.label
    };
  }
};
