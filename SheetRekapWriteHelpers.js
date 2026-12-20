'use strict';

/**
 * SheetRekapWriteHelpers.js
 * Rekap summary/identity writers, cell helpers, cross-sheet formulas, and Rekap sorting.
 * Internal helpers for SpreadsheetService (trailing-underscore convention).
 */

function buildRekapSummary_(ss, activity, subActivity, metadata) {
  const detailSheet = ensureDetailSheet_(ss, activity, subActivity);
  const detailSummary = summarizeDetailSheet_(detailSheet, subActivity);
  const fallbackDate = parseDateCell_(metadata.tanggal);
  const startDate = detailSummary.startDate || fallbackDate;
  const endDate = detailSummary.endDate || fallbackDate;

  return {
    nomorBerkas: resolveSubActivityArchiveNumber_(subActivity, activity),
    kodeKlasifikasi: subActivity.default_kode_klasifikasi !== undefined && subActivity.default_kode_klasifikasi !== null && subActivity.default_kode_klasifikasi !== ''
      ? subActivity.default_kode_klasifikasi
      : getDefaultKodeKlasifikasiForActivity_(activity && activity.activity_id, subActivity && subActivity.sub_activity_name),
    uraian: getSubActivityFormalName_(subActivity) || metadata.uraian_informasi_item || '',
    kurunWaktu: formatDateRange_(startDate, endDate),
    jumlah: detailSummary.sumLembar ? detailSummary.sumLembar + ' lembar' : '',
    noLaci: metadata.no_laci || activity.laci_no || '',
    noFolder: resolveSubActivityArchiveNumber_(subActivity, activity),
    akses: detailSummary.akses || metadata.klasifikasi_akses || 'Terbuka',
    ket: metadata.ket || ''
  };
}

function styleRekapDataRow_(sheet, rowIndex) {
  const colCount = Math.max(findLastRekapHeaderColumn_(sheet) - REKAP_FALLBACK_START_COL + 1, 1);
  sheet.getRange(rowIndex, REKAP_FALLBACK_START_COL, 1, colCount)
    .setBorder(true, true, true, true, true, true)
    .setWrap(true)
    .setVerticalAlignment('middle')
    .setFontFamily('Bookman Old Style')
    .setFontSize(11);
}

function writeRekapSummary_(sheet, rowIndex, summary) {
  const headerMap = getRekapHeaderMap_(sheet);
  if (summary.nomorBerkas !== undefined) setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.nomorBerkas, summary.nomorBerkas, false);
  if (summary.kodeKlasifikasi !== undefined) setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.kodeKlasifikasi, summary.kodeKlasifikasi, true);
  if (summary.uraian !== undefined) setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.uraian, summary.uraian, true);
  if (summary.kurunWaktu !== undefined) setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.kurunWaktu, summary.kurunWaktu, true);
  if (summary.jumlah !== undefined) setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.jumlah, summary.jumlah, true);
  if (summary.filingCabinet !== undefined) setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.filingCabinet, summary.filingCabinet, true);
  if (summary.noLaci !== undefined) setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.noLaci, summary.noLaci, true);
  if (summary.noFolder !== undefined) setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.noFolder, summary.noFolder, true);
  if (summary.akses !== undefined) setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.akses, summary.akses, true);
  if (summary.ket !== undefined) setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.ket, summary.ket, false);
  styleRekapDataRow_(sheet, rowIndex);
}

function writeRekapIdentity_(sheet, rowIndex, activity, subActivity, options) {
  const headerMap = getRekapHeaderMap_(sheet);
  const respectManualLocks = !!(options && options.respectManualLocks);
  const locks = parseMetadataLocks_(subActivity);
  const noFolder = getRekapArchiveNumber_(
    sheet,
    rowIndex,
    resolveSubActivityArchiveNumber_(subActivity, activity)
  );
  const identity = {
    nomorBerkas: noFolder,
    kodeKlasifikasi: (subActivity && subActivity.default_kode_klasifikasi) || getDefaultKodeKlasifikasiForActivity_(activity && activity.activity_id, subActivity && subActivity.sub_activity_name),
    uraian: getSubActivityFormalName_(subActivity),
    noLaci: activity && activity.laci_no ? activity.laci_no : '',
    noFolder: noFolder,
    akses: 'Terbuka'
  };

  setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.nomorBerkas, identity.nomorBerkas, true);
  setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.kodeKlasifikasi, identity.kodeKlasifikasi, true);
  setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.uraian, identity.uraian, true);
  if (!respectManualLocks || locks.filingCabinet !== false) {
    setRekapFilingCabinetCell_(sheet, rowIndex, headerMap, activity, false);
  }
  if (!respectManualLocks || locks.noLaci !== false) {
    const noLaciCol = findRekapHeaderColumnFromMap_(headerMap, REKAP_SUMMARY_COLUMNS.noLaci);
    if (noLaciCol && subActivity && subActivity.folder_id) {
      const displayText = String(subActivity.sub_activity_name || '').replace(/"/g, '""').replace(/\n/g, '" & CHAR(10) & "');
      const hsep = typeof formulaSep_ === 'function' ? formulaSep_(sheet.getParent()) : ';';
      sheet.getRange(rowIndex, noLaciCol).setFormula(
        '=HYPERLINK("https://drive.google.com/drive/folders/' + subActivity.folder_id + '"' + hsep + ' "' + displayText + '")'
      );
    } else {
      setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.noLaci, identity.noLaci, true);
    }
  }
  setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.noFolder, identity.noFolder, false);
  if (!respectManualLocks || locks.akses !== false) {
    setRekapSummaryCell_(sheet, rowIndex, headerMap, REKAP_SUMMARY_COLUMNS.akses, identity.akses, false);
  }
  writeRekapIdentityMarker_(sheet, rowIndex, subActivity);
  styleRekapDataRow_(sheet, rowIndex);
}

// Sel "No. Filing Cabinet" di Rekap = hyperlink: teks "<laci_no>. Laci <nama kegiatan>",
// link ke folder Drive laci. (Menggantikan angka lemari statis '02' yang lama.)
function buildFilingCabinetFormula_(activity, sheet) {
  if (!activity || !activity.laci_no || !activity.laci_folder_id) return null;
  const text = (activity.laci_no + '. Laci ' + activity.activity_name).replace(/"/g, '""').replace(/\n/g, '" & CHAR(10) & "');
  const s = formulaSep_(sheet);
  return '=HYPERLINK("https://drive.google.com/drive/folders/' + activity.laci_folder_id + '"' + s + ' "' + text + '")';
}

function setRekapFilingCabinetCell_(sheet, rowIndex, headerMap, activity, overwrite) {
  const column = findRekapHeaderColumnFromMap_(headerMap, REKAP_SUMMARY_COLUMNS.filingCabinet);
  if (!column) return;
  const cell = sheet.getRange(rowIndex, column);
  const formula = buildFilingCabinetFormula_(activity, sheet);
  if (formula) {
    if (!overwrite && cell.getFormula()) return;
    cell.setFormula(formula);
    return;
  }
  // Tanpa folder id: tulis teks polos nama laci, jangan timpa formula/hyperlink yang sudah ada.
  if (cell.getFormula()) return;
  if (!overwrite && cell.getDisplayValue()) return;
  const text = activity && activity.laci_no ? activity.laci_no + '. Laci ' + activity.activity_name : '';
  if (text) cell.setValue(sanitizeCellValue_(text));
}

function setRekapSummaryCell_(sheet, rowIndex, headerMap, aliases, value, overwrite) {
  if (value === null || value === undefined || value === '') return;
  const column = findRekapHeaderColumnFromMap_(headerMap, aliases);
  if (!column) return;
  const cell = sheet.getRange(rowIndex, column);
  if (!overwrite && cell.getDisplayValue()) return;
  if (cell.getFormula()) return; // preserve formulas (gembok tertutup / auto mode)
  cell.setValue(sanitizeCellValue_(value));
}

function setRekapFormulaCell_(sheet, rowIndex, headerMap, aliases, formula) {
  const column = findRekapHeaderColumnFromMap_(headerMap, aliases);
  if (!column) return;
  sheet.getRange(rowIndex, column).setFormula(formula);
}

function setRekapStaticCell_(sheet, rowIndex, headerMap, aliases, value) {
  if (value === null || value === undefined || value === '') return;
  const column = findRekapHeaderColumnFromMap_(headerMap, aliases);
  if (!column) return;
  sheet.getRange(rowIndex, column).setValue(sanitizeCellValue_(value));
}

function sortRekapSheetByNomorBerkas_(sheet) {
  try {
    const noteRow = findNoteRow_(sheet) || sheet.getLastRow() + 1;
    const lastDataRow = noteRow - 1;
    if (lastDataRow < REKAP_DATA_START_ROW) return;
    const lastCol = findLastRekapHeaderColumn_(sheet);
    const numRows = lastDataRow - REKAP_DATA_START_ROW + 1;
    const numCols = lastCol - REKAP_FALLBACK_START_COL + 1;
    coerceColumnNumeric_(sheet, REKAP_DATA_START_ROW, 2, numRows);
    const range = sheet.getRange(REKAP_DATA_START_ROW, REKAP_FALLBACK_START_COL, numRows, numCols);
    range.sort({ column: 2, ascending: true });
  } catch (e) {
    console.warn('sortRekapSheetByNomorBerkas_: ' + e.message);
  }
}

function detailSheetFormulaRef_(detailSheet) {
  const name = detailSheet.getName();
  const escaped = name.replace(/'/g, "''");
  return "'" + escaped + "'";
}

function getDetailColumnLetter_(sheet, field, fallbackLetter) {
  try {
    const width = Math.max(sheet.getLastColumn(), DETAIL_FALLBACK_START_COL + DETAIL_FIELD_ORDER.length);
    const colMap = getDetailColumnMap_(sheet, width);
    const col = colMap[field];
    if (col) return colNumToLetter_(col);
  } catch (e) {
    console.warn('getDetailColumnLetter_ error for ' + field + ': ' + e.message);
  }
  return fallbackLetter;
}

function buildKurunWaktuFormula_(detailSheet) {
  const ref = detailSheetFormulaRef_(detailSheet);
  const colLetter = getDetailColumnLetter_(detailSheet, 'tanggal', 'F');
  const rangeRef = ref + '!' + colLetter + '9:' + colLetter;
  const s = formulaSep_(detailSheet);
  return '=IF(COUNT(' + rangeRef + ')>0' + s + ' TEXT(MIN(' + rangeRef + ')' + s + ' "d mmmm yyyy") & " - " & TEXT(MAX(' + rangeRef + ')' + s + ' "d mmmm yyyy")' + s + ' "")';
}

// Jumlah = SUM kolom "jumlah" (lembar) tiap dokumen, bukan hitungan baris.
function buildJumlahFormula_(detailSheet) {
  const ref = detailSheetFormulaRef_(detailSheet);
  const jumlahLetter = getDetailColumnLetter_(detailSheet, 'jumlah', 'H');
  const sumRange = ref + '!' + jumlahLetter + '9:' + jumlahLetter;
  const s = formulaSep_(detailSheet);
  return '=IF(COUNT(' + sumRange + ')>0' + s + ' SUM(' + sumRange + ') & " lembar"' + s + ' "")';
}

function buildAksesFormula_(detailSheet) {
  const ref = detailSheetFormulaRef_(detailSheet);
  const colLetter = getDetailColumnLetter_(detailSheet, 'klasifikasi_akses', 'M');
  const rangeRef = ref + '!' + colLetter + '9:' + colLetter;
  const s = formulaSep_(detailSheet);
  return '=IF(COUNTIF(' + rangeRef + s + ' "*Terbuka*")>0' + s + ' "Terbuka"' + s +
         'IF(COUNTIF(' + rangeRef + s + ' "*Biasa*")>0' + s + ' "Terbuka"' + s +
         'IF(COUNTIF(' + rangeRef + s + ' "*Terbatas*")>0' + s + ' "Terbatas"' + s +
         'IF(COUNTIF(' + rangeRef + s + ' "*Rahasia*")>0' + s + ' "Rahasia"' + s +
         ' "Terbuka"))))';
}
