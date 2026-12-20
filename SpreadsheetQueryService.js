'use strict';

/** @private Operasi baca baris detail, metadata default, dan daftar nomor item. */
const SpreadsheetQueryImpl_ = {
  getArchiveRow: function (activity, subActivity, rowIndex) {
    if (!rowIndex) return {};
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
    const sheet = ensureDetailSheet_(ss, activity, subActivity);
    const startCol = getDetailStartColumn_(sheet);
    const rowValues = sheet.getRange(rowIndex, startCol, 1, DETAIL_FIELD_ORDER.length).getValues()[0];
    return extractMetadataFromRow_(rowValues, ss.getSpreadsheetTimeZone());
  },

  getArchiveRowByFileId: function (activity, subActivity, fileId, fallbackRowIndex) {
    if (!fileId && !fallbackRowIndex) return {};
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
    const sheet = findExistingDetailSheet_(ss, subActivity);
    if (!sheet) return {};
    const startCol = getDetailStartColumn_(sheet);
    const linkedRow = fileId ? locateDetailRowByUrl_(sheet, fileId) : 0;
    const rowIndex = linkedRow || fallbackRowIndex;
    if (!rowIndex || rowIndex < DETAIL_DATA_START_ROW) return {};
    if (fileId && !linkedRow) {
      // Baris lama boleh memakai petunjuk riwayat jika nama file cocok dan belum tertaut ke berkas lain.
      const col = startCol + DETAIL_FIELD_ORDER.indexOf('lokasi_simpan');
      const target = sheet.getRange(rowIndex, col);
      const hintFile = extractDriveFileIdFromDetailValue_(target.getRichTextValue()?.getLinkUrl()) ||
        extractDriveFileIdFromDetailValue_(target.getFormula()) ||
        extractDriveFileIdFromDetailValue_(target.getDisplayValue());
      if (hintFile || target.getDisplayValue() !== DriveApp.getFileById(fileId).getName()) return {};
    }

    const rowValues = sheet.getRange(rowIndex, startCol, 1, DETAIL_FIELD_ORDER.length).getValues()[0];
    const metadata = extractMetadataFromRow_(rowValues, ss.getSpreadsheetTimeZone());
    metadata._resolved_row_number = rowIndex;
    return metadata;
  },

  getDetailMetadataDefaults: function (activity, subActivity, forceCalculate) {
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));

    let locks = {};
    try {
      locks = subActivity && subActivity.metadata_locks ? JSON.parse(subActivity.metadata_locks) : {};
    } catch (e) {
      console.warn('getDetailMetadataDefaults: failed to parse metadata_locks: ' + e.message);
    }

    const needSummary = forceCalculate || (locks.kurunWaktu === false) || (locks.jumlah === false) || (locks.akses === false);

    const sheet = findExistingDetailSheet_(ss, subActivity);
    const summary = (sheet && needSummary)
      ? summarizeDetailSheet_(sheet, subActivity)
      : { count: 0, startDate: null, endDate: null, akses: '' };

    let rekapKode = '';
    let rekapAkses = '';
    let rekapNomorBerkas = '';
    let rekapKurunWaktu = '';
    let rekapJumlah = '';
    let rekapKet = '';
    let rekapSheet;
    let rowIndex;
    let docCols = [];
    try {
      rekapSheet = findRekapSheet_(ss);
      if (rekapSheet) {
        rowIndex = findRekapRowForSubActivity_(rekapSheet, subActivity);
        if (rowIndex) {
          const headerMap = getRekapHeaderMap_(rekapSheet);
          // Resolusi kolom URL untuk semua tipe dokumen aktif (data-driven).
          docCols = getRekapDocColumns_().map(function (c) {
            return { key: c.key, col: findRekapHeaderColumnFromMap_(headerMap, c.match) };
          });
          const kodeCol = findRekapHeaderColumnFromMap_(headerMap, REKAP_SUMMARY_COLUMNS.kodeKlasifikasi);
          const aksesCol = findRekapHeaderColumnFromMap_(headerMap, REKAP_SUMMARY_COLUMNS.akses);
          const nomorBerkasCol = findRekapHeaderColumnFromMap_(headerMap, REKAP_SUMMARY_COLUMNS.nomorBerkas);
          const kurunWaktuCol = findRekapHeaderColumnFromMap_(headerMap, REKAP_SUMMARY_COLUMNS.kurunWaktu);
          const jumlahCol = findRekapHeaderColumnFromMap_(headerMap, REKAP_SUMMARY_COLUMNS.jumlah);
          const ketCol = findRekapHeaderColumnFromMap_(headerMap, REKAP_SUMMARY_COLUMNS.ket);

          const docColNums = docCols.map(function (d) { return d.col; });
          const allCols = docColNums
            .concat([kodeCol, aksesCol, nomorBerkasCol, kurunWaktuCol, jumlahCol, ketCol])
            .filter(Boolean);
          if (allCols.length) {
            const maxCol = Math.max.apply(null, allCols);
            const rowValues = rekapSheet.getRange(rowIndex, 1, 1, maxCol).getDisplayValues()[0];
            const cell = function (col) { return col ? String(rowValues[col - 1] || '').trim() : ''; };

            rekapKode = cell(kodeCol);
            rekapAkses = cell(aksesCol);
            rekapNomorBerkas = cell(nomorBerkasCol);
            rekapKurunWaktu = cell(kurunWaktuCol);
            rekapJumlah = cell(jumlahCol);
            rekapKet = cell(ketCol);
          }
        }
      }
    } catch (e) {
      console.warn('Failed to get rekap metadata: ' + e.message);
    }

    const showJsComputed = forceCalculate;
    const nextItemNum = SpreadsheetService.getNextItemNumber(activity, subActivity);
    const location = buildArchiveLocationMetadata_(activity, subActivity);
    const meta = Object.assign({
      no_berkas: rekapNomorBerkas || resolveSubActivityArchiveNumber_(subActivity, activity),
      kode_klasifikasi: (showJsComputed ? '' : rekapKode) || (subActivity && subActivity.default_kode_klasifikasi) || '',
      kurun_waktu: (showJsComputed ? '' : rekapKurunWaktu) || formatDateRange_(summary.startDate, summary.endDate),
      jumlah: (showJsComputed ? '' : rekapJumlah) || ((summary.sumLembar || 0) + ' lembar'),
      klasifikasi_akses: (showJsComputed ? '' : rekapAkses) || summary.akses || 'Terbuka',
      ket: rekapKet || '',
      next_item_number: nextItemNum
    }, location);

    if (rekapSheet && rowIndex) {
      const urlCols = docCols.map(function (d) { return d.col; }).filter(Boolean);
      if (urlCols.length) {
        const urlMaxCol = Math.max.apply(null, urlCols);
        const formulas = rekapSheet.getRange(rowIndex, 1, 1, urlMaxCol).getFormulas()[0];
        const extractUrl = function (col) {
          if (!col) return '';
          const formula = formulas[col - 1] || '';
          const match = formula.match(/=HYPERLINK\(\s*["']([^"']+)["']/i);
          return match && match[1] ? match[1] : '';
        };
        docCols.forEach(function (d) {
          if (d.col) meta['url_' + d.key] = extractUrl(d.col);
        });
      }
    }

    return meta;
  },

  listExistingItemNumbers: function (activity, subActivity) {
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
    const sheet = findExistingDetailSheet_(ss, subActivity);
    if (!sheet) return [];

    const noteRow = findNoteRow_(sheet) || sheet.getLastRow() + 1;
    if (noteRow <= DETAIL_DATA_START_ROW) return [];

    const width = Math.max(sheet.getLastColumn(), DETAIL_FALLBACK_START_COL + DETAIL_FIELD_ORDER.length);
    const headerColumns = getDetailColumnMap_(sheet, width);
    const itemCol = headerColumns.nomor_item_arsip || (DETAIL_FALLBACK_START_COL + 1);

    const rowCount = noteRow - DETAIL_DATA_START_ROW;
    const itemValues = sheet.getRange(DETAIL_DATA_START_ROW, itemCol, rowCount, 1).getDisplayValues();

    const pairs = [];
    for (let i = 0; i < rowCount; i++) {
      const item = String(itemValues[i][0] || '').trim();
      if (!item) continue;
      pairs.push({
        rowNumber: DETAIL_DATA_START_ROW + i,
        nomor_item_arsip: item
      });
    }
    return pairs;
  },

  listExistingArchiveRows: function (activity, subActivity) {
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
    const sheet = findExistingDetailSheet_(ss, subActivity);
    if (!sheet) {
      return {
        spreadsheetId: ss.getId(),
        spreadsheetUrl: ss.getUrl(),
        sheetName: '',
        rows: [],
        missingSheet: true
      };
    }

    const noteRow = findNoteRow_(sheet) || sheet.getLastRow() + 1;
    const startRow = DETAIL_DATA_START_ROW;
    if (noteRow <= startRow) {
      return {
        spreadsheetId: ss.getId(),
        spreadsheetUrl: ss.getUrl(),
        sheetName: sheet.getName(),
        rows: []
      };
    }

    const width = Math.max(sheet.getLastColumn(), DETAIL_FALLBACK_START_COL + DETAIL_FIELD_ORDER.length);
    const headerColumns = getDetailColumnMap_(sheet, width);
    const rowCount = noteRow - startRow;
    const values = sheet.getRange(startRow, 1, rowCount, width).getDisplayValues();
    // Nama tampilan kolom Lokasi Simpan sering berbeda dari URL berkas.
    const locationCol = headerColumns.lokasi_simpan || DETAIL_FALLBACK_START_COL + DETAIL_FIELD_ORDER.indexOf('lokasi_simpan');
    const locations = sheet.getRange(startRow, locationCol, rowCount, 1);
    const links = locations.getRichTextValues();
    const formulas = locations.getFormulas();
    const rows = [];

    values.forEach(function (row, index) {
      const metadata = {};
      DETAIL_FIELD_ORDER.forEach(function (field, fallbackIndex) {
        const col = headerColumns[field] || (DETAIL_FALLBACK_START_COL + fallbackIndex);
        metadata[field] = sanitizeCellValue_(row[col - 1] || '');
      });
      const link = links[index][0];
      const fileId = extractDriveFileIdFromDetailValue_(link && link.getLinkUrl()) ||
        extractDriveFileIdFromDetailValue_(formulas[index][0]) ||
        extractDriveFileIdFromDetailValue_(metadata.lokasi_simpan);
      if (!fileId && !hasMeaningfulDetailData_(metadata)) return;

      rows.push({
        rowNumber: startRow + index,
        fileId: fileId,
        metadata: metadata
      });
    });

    return {
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      sheetName: sheet.getName(),
      rows: rows
    };
  }
};
