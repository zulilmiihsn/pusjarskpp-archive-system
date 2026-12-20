'use strict';

/**
 * SheetRekapDocHelpers.js
 * Dynamic Rekap document-type columns, Rekap sheet discovery, and header mapping.
 * Internal helpers for SpreadsheetService (trailing-underscore convention).
 */

// Akses tipe dokumen (dinamis dari sheet, memo per-eksekusi).
// GAS membuat scope global baru tiap request, jadi `let` modul = cache 1 request.
let _docTypesActiveMemo_ = null;
let _docTypesRemovedMemo_ = null;

function getRekapDocColumns_() {
  if (_docTypesActiveMemo_) return _docTypesActiveMemo_;
  try {
    _docTypesActiveMemo_ = ConfigRepository.getDocumentTypes();
  } catch (e) {
    console.warn('getRekapDocColumns_ fallback ke default: ' + e.message);
    _docTypesActiveMemo_ = null;
  }
  if (!_docTypesActiveMemo_ || !_docTypesActiveMemo_.length) _docTypesActiveMemo_ = REKAP_DOC_COLUMNS.slice();
  return _docTypesActiveMemo_;
}

function getRemovedRekapDocColumns_() {
  if (_docTypesRemovedMemo_) return _docTypesRemovedMemo_;
  try {
    _docTypesRemovedMemo_ = ConfigRepository.getRemovedDocumentTypes() || [];
  } catch (e) {
    console.warn('getRemovedRekapDocColumns_ gagal: ' + e.message);
    _docTypesRemovedMemo_ = [];
  }
  return _docTypesRemovedMemo_;
}

function resolveRekapDocumentCategory_(categoryName) {
  const normalized = normalizeHeaderKey_(categoryName);
  if (!normalized) return null;
  // Cocokkan terhadap setiap tipe dokumen via alias-nya (substring).
  // Pakai frasa penuh di `match` agar tidak bentrok antar-tipe
  // (mis. "Evaluasi Peserta" tidak nyangkut ke "Data Fix Peserta").
  const docTypes = getRekapDocColumns_();
  for (let i = 0; i < docTypes.length; i++) {
    const column = docTypes[i];
    const aliases = column.match || [];
    for (let j = 0; j < aliases.length; j++) {
      if (normalized.indexOf(normalizeHeaderKey_(aliases[j])) >= 0) return column;
    }
  }
  return null;
}

function removeInactiveRekapDocColumns_(sheet, activeTypes, activeKeys) {
  const removedTypes = getRemovedRekapDocColumns_();
  if (!removedTypes.length) return { deletedAny: false, headerMap: null };

  const summaryMap = getRekapHeaderMap_(sheet);
  let summaryMaxCol = REKAP_FALLBACK_START_COL;
  Object.keys(REKAP_SUMMARY_COLUMNS).forEach(function (k) {
    const c = findRekapHeaderColumnFromMap_(summaryMap, REKAP_SUMMARY_COLUMNS[k]);
    if (c) summaryMaxCol = Math.max(summaryMaxCol, c);
  });

  const activeLabelKeys = {};
  activeTypes.forEach(function (t) { activeLabelKeys[normalizeHeaderKey_(t.label)] = true; });

  let deletedAny = false;
  removedTypes.forEach(function (removed) {
    if (activeKeys[removed.key]) return;
    if (activeLabelKeys[normalizeHeaderKey_(removed.label)]) return;
    const col = deletedAny
      ? findRekapHeaderColumn_(sheet, [removed.label])
      : findRekapHeaderColumnFromMap_(summaryMap, [removed.label]);
    if (col && col > summaryMaxCol) {
      sheet.deleteColumn(col);
      deletedAny = true;
    }
  });

  return { deletedAny: deletedAny, headerMap: deletedAny ? null : summaryMap };
}

function appendMissingRekapDocColumns_(sheet, activeTypes, existingMap) {
  const startCol = Math.max(findLastRekapHeaderColumn_(sheet) + 1, REKAP_FALLBACK_START_COL + 10);
  let nextCol = startCol;
  const headerLabels = [];
  const subheaders = [];
  const colNumbers = [];

  activeTypes.forEach(function (column) {
    if (findRekapHeaderColumnFromMap_(existingMap, column.match)) return;
    headerLabels.push(column.label);
    subheaders.push('');
    colNumbers.push(nextCol - REKAP_FALLBACK_START_COL + 1);
    existingMap[normalizeHeaderKey_(column.label)] = nextCol;
    nextCol++;
  });

  const addedColsCount = headerLabels.length;
  if (!addedColsCount) return { startCol: startCol, addedColsCount: 0 };

  sheet.getRange(REKAP_HEADER_ROW, startCol, 3, addedColsCount)
    .setValues([headerLabels, subheaders, colNumbers])
    .setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setFontFamily('Bookman Old Style')
    .setFontSize(11)
    .setWrap(true);
  sheet.getRange(REKAP_HEADER_ROW, startCol, 2, addedColsCount)
    .setFontWeight('normal')
    .setBackground('#bfbfbf');
  sheet.getRange(REKAP_NUMBERING_ROW, startCol, 1, addedColsCount)
    .setBackground('#ffffff')
    .setFontSize(7)
    .setFontWeight('normal');

  for (let i = 0; i < addedColsCount; i++) {
    const col = startCol + i;
    sheet.getRange(REKAP_HEADER_ROW, col, 2, 1).merge();
    sheet.setColumnWidth(col, 90);
  }

  return { startCol: startCol, addedColsCount: addedColsCount };
}

function styleAddedRekapDocDataRange_(sheet, startCol, addedColsCount) {
  if (addedColsCount <= 0) return;
  const noteRow = findNoteRow_(sheet);
  const dataRowsCount = (noteRow && noteRow > REKAP_DATA_START_ROW)
    ? noteRow - REKAP_DATA_START_ROW
    : 14;
  sheet.getRange(REKAP_DATA_START_ROW, startCol, dataRowsCount, addedColsCount)
    .setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID)
    .setFontFamily('Bookman Old Style')
    .setFontSize(11)
    .setVerticalAlignment('middle')
    .setWrap(true);
}

function expandRekapTitleMerge_(sheet) {
  const finalLastCol = findLastRekapHeaderColumn_(sheet);
  if (finalLastCol >= REKAP_FALLBACK_START_COL) {
    const titleRange = sheet.getRange(1, REKAP_FALLBACK_START_COL, 1, finalLastCol - REKAP_FALLBACK_START_COL + 1);
    titleRange.breakApart();
    titleRange.mergeAcross();
  }
}

function ensureRekapDocumentColumns_(sheet) {
  const activeTypes = getRekapDocColumns_();
  const activeKeys = {};
  activeTypes.forEach(function (t) { activeKeys[t.key] = true; });

  // 1) Hapus kolom milik tipe yang dinonaktifkan (is_active=FALSE di sheet).
  const removal = removeInactiveRekapDocColumns_(sheet, activeTypes, activeKeys);

  // 2) Tambah kolom untuk tipe aktif yang belum ada.
  const existingMap = removal.headerMap || getRekapHeaderMap_(sheet);
  const added = appendMissingRekapDocColumns_(sheet, activeTypes, existingMap);
  styleAddedRekapDocDataRange_(sheet, added.startCol, added.addedColsCount);

  // 3) Perluas merger title (baris 1) supaya tetap rata tengah ke seluruh tabel.
  expandRekapTitleMerge_(sheet);
}

/**
 * Normalisasi nama sheet Rekap untuk pencocokan toleran:
 * lowercase, samakan "aktif"/"aktip", buang semua non-alfanumerik.
 */
function normalizeRekapSheetName_(value) {
  return String(value || '')
    .toLowerCase()
    .replace(/aktif/g, 'aktip')
    .replace(/[^a-z0-9]/g, '');
}

/**
 * Cari sheet Rekap secara toleran: coba nama persis dulu, lalu cocokkan ternormalisasi.
 * Mengembalikan null jika workbook memang tak punya sheet Rekap.
 */
function findRekapSheet_(ss) {
  const sheet = ss.getSheetByName(REKAP_SHEET_NAME);
  if (sheet) return sheet;
  const target = normalizeRekapSheetName_(REKAP_SHEET_NAME);
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    if (normalizeRekapSheetName_(sheets[i].getName()) === target) return sheets[i];
  }
  return null;
}

function findRekapHeaderColumn_(sheet, aliases) {
  return findRekapHeaderColumnFromMap_(getRekapHeaderMap_(sheet), aliases);
}

function findRekapHeaderColumnFromMap_(headerMap, aliases) {
  for (let i = 0; i < aliases.length; i++) {
    const key = normalizeHeaderKey_(aliases[i]);
    if (headerMap[key]) return headerMap[key];
  }
  return null;
}

function getRekapHeaderMap_(sheet) {
  const width = Math.max(sheet.getLastColumn(), REKAP_FALLBACK_START_COL + 13);
  const headerRows = sheet.getRange(REKAP_HEADER_ROW, 1, 2, width).getDisplayValues();
  const map = {};
  for (let c = 0; c < width; c++) {
    const primary = normalizeHeaderKey_(headerRows[0][c]);
    const secondary = normalizeHeaderKey_(headerRows[1][c]);
    const combined = normalizeHeaderKey_([headerRows[0][c], headerRows[1][c]].filter(Boolean).join(' '));
    if (primary) map[primary] = c + 1;
    if (secondary) map[secondary] = c + 1;
    if (combined) map[combined] = c + 1;
  }
  return map;
}

function findLastRekapHeaderColumn_(sheet) {
  const width = Math.max(sheet.getLastColumn(), REKAP_FALLBACK_START_COL + 9);
  const headerRows = sheet.getRange(REKAP_HEADER_ROW, 1, 2, width).getDisplayValues();
  for (let c = width - 1; c >= 0; c--) {
    if (String(headerRows[0][c] || headerRows[1][c] || '').trim()) return c + 1;
  }
  return REKAP_FALLBACK_START_COL + 9;
}
