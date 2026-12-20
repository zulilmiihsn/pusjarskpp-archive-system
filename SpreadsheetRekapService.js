'use strict';

/** @private Operasi baris Rekap: penambahan baris, ringkasan, dan metadata dokumen. */
const SpreadsheetRekapImpl_ = {
  appendRekapRowIfPresent: function (activity, subActivity) {
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
    const sheet = findRekapSheet_(ss);
    if (!sheet) return null;

    ensureRekapDocumentColumns_(sheet);
    const existingRow = findRekapRowForSubActivity_(sheet, subActivity);
    if (existingRow) {
      writeRekapIdentityMarker_(sheet, existingRow, subActivity);
      return { sheetName: sheet.getName(), rowNumber: existingRow, existing: true };
    }

    const noteRow = findNoteRow_(sheet) || sheet.getLastRow() + 1;
    const rowIndex = findFirstBlankInRange_(sheet, REKAP_DATA_START_ROW, noteRow - 1, 4) || noteRow;
    if (rowIndex === noteRow) {
      sheet.insertRowBefore(noteRow);
      invalidateNoteRowCache_(sheet);
    }

    const nomorBerkas = getNextAvailableRekapArchiveNumber_(buildRekapRowLookup_(sheet));

    const rawFcText = activity.laci_no + '. Laci ' + activity.activity_name;
    const fcText = rawFcText.replace(/"/g, '""');
    const rawLaciText = subActivity.sub_activity_name || '';
    const laciText = rawLaciText.replace(/"/g, '""');

    const row = [
      sanitizeCellValue_(nomorBerkas),
      sanitizeCellValue_(''),
      sanitizeCellValue_(getSubActivityFormalName_(subActivity) || ''),
      '',
      '',
      sanitizeCellValue_(rawFcText),
      sanitizeCellValue_(rawLaciText),
      sanitizeCellValue_(nomorBerkas),
      'Terbuka',
      '',
      '',
      '',
      '',
      ''
    ];
    sheet.getRange(rowIndex, 2, 1, row.length).setValues([row]);

    const hsep = typeof formulaSep_ === 'function' ? formulaSep_(sheet.getParent()) : ';';
    if (activity.laci_folder_id) {
      sheet.getRange(rowIndex, 7).setFormula('=HYPERLINK("https://drive.google.com/drive/folders/' + activity.laci_folder_id + '"' + hsep + ' "' + fcText.replace(/"/g, '""').replace(/\n/g, '" & CHAR(10) & "') + '")');
    }
    if (subActivity.folder_id) {
      sheet.getRange(rowIndex, 8).setFormula('=HYPERLINK("https://drive.google.com/drive/folders/' + subActivity.folder_id + '"' + hsep + ' "' + laciText.replace(/"/g, '""').replace(/\n/g, '" & CHAR(10) & "') + '")');
    }
    writeRekapIdentityMarker_(sheet, rowIndex, subActivity);

    sheet.getRange(rowIndex, 2, 1, row.length)
      .setBorder(true, true, true, true, true, true)
      .setWrap(true)
      .setVerticalAlignment('middle')
      .setFontFamily('Bookman Old Style')
      .setFontSize(11);

    return { sheetName: sheet.getName(), rowNumber: rowIndex };
  },

  updateRekapSummary: function (activity, subActivity, metadata) {
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
    const sheet = findRekapSheet_(ss);
    if (!sheet) return null;

    ensureRekapDocumentColumns_(sheet);
    const rowIndex = findOrCreateRekapRow_(sheet, activity, subActivity);
    const summary = buildRekapSummary_(ss, activity, subActivity, metadata || {});

    let locks = {};
    try {
      locks = subActivity && subActivity.metadata_locks ? JSON.parse(subActivity.metadata_locks) : {};
    } catch (e) {
      console.warn('updateRekapSummary: failed to parse metadata_locks: ' + e.message);
    }

    const detailSheet = ensureDetailSheet_(ss, activity, subActivity);
    const headerMap = getRekapHeaderMap_(sheet);
    const archiveNumber = getRekapArchiveNumber_(
      sheet,
      rowIndex,
      resolveSubActivityArchiveNumber_(subActivity, activity)
    );
    writeDetailArchiveNumber_(detailSheet, archiveNumber);
    summary.nomorBerkas = archiveNumber;
    summary.noFolder = archiveNumber;

    setRekapStaticCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.nomorBerkas, archiveNumber);

    if (locks.kurunWaktu !== false) {
      setRekapFormulaCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.kurunWaktu, buildKurunWaktuFormula_(detailSheet));
      delete summary.kurunWaktu;
    } else {
      setRekapStaticCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.kurunWaktu, summary.kurunWaktu);
      delete summary.kurunWaktu;
    }

    if (locks.jumlah !== false) {
      setRekapFormulaCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.jumlah, buildJumlahFormula_(detailSheet));
      delete summary.jumlah;
    } else {
      setRekapStaticCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.jumlah, summary.jumlah);
      delete summary.jumlah;
    }

    if (locks.akses !== false) {
      setRekapFormulaCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.akses, buildAksesFormula_(detailSheet));
      delete summary.akses;
    } else {
      setRekapStaticCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.akses, summary.akses);
      delete summary.akses;
    }

    // Filing cabinet: hyperlink nama laci -> folder Drive (mode manual dibiarkan apa adanya).
    if (locks.filingCabinet !== false) {
      setRekapFilingCabinetCell_(sheet, rowIndex, headerMap, activity, true);
    }
    delete summary.filingCabinet;

    writeRekapSummary_(sheet, rowIndex, summary);
    sortRekapSheetByNomorBerkas_(sheet);
    const resolvedRowIndex = findRekapRowForSubActivity_(sheet, subActivity) || rowIndex;

    return {
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      sheetName: sheet.getName(),
      rowNumber: resolvedRowIndex
    };
  },

  updateRekapDocumentMetadata: function (activity, subActivity, metadata, locks) {
    metadata = metadata || {};
    locks = locks || {};
    const summaryResult = SpreadsheetService.updateRekapSummary(activity, subActivity, {});
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
    const sheet = findRekapSheet_(ss);
    if (!sheet) throw new Error('Sheet rekap "' + REKAP_SHEET_NAME + '" tidak ditemukan.');

    ensureRekapDocumentColumns_(sheet);
    const rowIndex = findOrCreateRekapRow_(sheet, activity, subActivity);
    const headerMap = getRekapHeaderMap_(sheet);
    const detailSheet = ensureDetailSheet_(ss, activity, subActivity);
    const summary = summarizeDetailSheet_(detailSheet, subActivity);
    const computedJumlah = summary.sumLembar ? summary.sumLembar + ' lembar' : '';

    const archiveNumber = getRekapArchiveNumber_(
      sheet,
      rowIndex,
      resolveSubActivityArchiveNumber_(subActivity, activity)
    );
    setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.nomorBerkas, archiveNumber, true);
    setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.kodeKlasifikasi, metadata.kodeKlasifikasi, true);

    if (locks.kurunWaktu === false) {
      setRekapStaticCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.kurunWaktu, metadata.kurunWaktu || formatDateRange_(summary.startDate, summary.endDate));
    } else {
      setRekapFormulaCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.kurunWaktu, buildKurunWaktuFormula_(detailSheet));
    }

    if (locks.jumlah === false) {
      setRekapStaticCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.jumlah, metadata.jumlah || computedJumlah);
    } else {
      setRekapFormulaCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.jumlah, buildJumlahFormula_(detailSheet));
    }

    if (locks.filingCabinet === false && metadata.noFilingCabinet !== undefined) {
      setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.filingCabinet, metadata.noFilingCabinet, true);
    } else if (locks.filingCabinet !== false) {
      setRekapFilingCabinetCell_(sheet, rowIndex, headerMap, activity, true);
    }

    if (locks.noLaci === false && metadata.noLaci !== undefined) {
      setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.noLaci, metadata.noLaci, true);
    } else if (locks.noLaci !== false) {
      const rawLaciText = subActivity.sub_activity_name || '';
      const laciText = rawLaciText.replace(/"/g, '""');
      const laciCol = findRekapHeaderColumnFromMap_(headerMap, REKAP_SUMMARY_COLUMNS.noLaci);
      if (laciCol) {
        if (subActivity.folder_id) {
          const hsep = typeof formulaSep_ === 'function' ? formulaSep_(sheet.getParent()) : ';';
          sheet.getRange(rowIndex, laciCol).setFormula('=HYPERLINK("https://drive.google.com/drive/folders/' + subActivity.folder_id + '"' + hsep + ' "' + laciText.replace(/"/g, '""').replace(/\n/g, '" & CHAR(10) & "') + '")');
        } else {
          const laciCell = sheet.getRange(rowIndex, laciCol);
          if (!laciCell.getFormula()) laciCell.setValue(sanitizeCellValue_(rawLaciText));
        }
      }
    }

    setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.noFolder, archiveNumber, false);

    if (locks.akses === false) {
      setRekapStaticCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.akses, metadata.klasifikasiAkses || summary.akses);
    } else {
      setRekapFormulaCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.akses, buildAksesFormula_(detailSheet));
    }

    setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.ket, metadata.ket, true);

    return Object.assign({}, summaryResult || {}, {
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      sheetName: sheet.getName(),
      rowNumber: rowIndex
    });
  }
};
