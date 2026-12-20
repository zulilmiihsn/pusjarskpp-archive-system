'use strict';

/**
 * SheetRekapLookupHelpers.js
 * Rekap row lookup, stable identity markers, archive number queries,
 * and identity repair checks.
 * Internal helpers for SpreadsheetService (trailing-underscore convention).
 */

function findOrCreateRekapRow_(sheet, activity, subActivity) {
  const existingRow = findRekapRowForSubActivity_(sheet, subActivity);
  if (existingRow) {
    writeRekapIdentityMarker_(sheet, existingRow, subActivity);
    return existingRow;
  }
  const created = SpreadsheetService.appendRekapRowIfPresent(activity, subActivity);
  if (created && created.rowNumber) return created.rowNumber;
  throw new Error('Baris rekap untuk sub-kegiatan tidak dapat dibuat.');
}

function buildRekapIdentityMarker_(subActivity) {
  const subActivityId = encodeURIComponent(String(subActivity && subActivity.sub_activity_id || ''));
  const folderId = encodeURIComponent(String(subActivity && subActivity.folder_id || ''));
  return 'PORTAL_ARSIP_ROW_ID|' + subActivityId + '|' + folderId;
}

function parseRekapIdentityMarker_(note) {
  const prefix = 'PORTAL_ARSIP_ROW_ID|';
  const line = String(note || '').split(/\r?\n/).find(function (item) {
    return item.indexOf(prefix) === 0;
  });
  if (!line) return null;
  const parts = line.split('|');
  try {
    return {
      subActivityId: decodeURIComponent(parts[1] || ''),
      folderId: decodeURIComponent(parts[2] || '')
    };
  } catch (e) {
    console.warn('parseRekapIdentityMarker_ gagal decode marker: ' + e.message);
    return null;
  }
}

function writeRekapIdentityMarker_(sheet, rowIndex, subActivity) {
  if (!sheet || !rowIndex || !subActivity) return;
  const headerMap = getRekapHeaderMap_(sheet);
  const uraianCol = findRekapHeaderColumnFromMap_(headerMap, ['uraian informasi arsip', 'uraian informasi']) || 4;
  const cell = sheet.getRange(rowIndex, uraianCol);
  const prefix = 'PORTAL_ARSIP_ROW_ID|';
  const existingLines = String(cell.getNote() || '').split(/\r?\n/).filter(function (line) {
    return line && line.indexOf(prefix) !== 0;
  });
  existingLines.push(buildRekapIdentityMarker_(subActivity));
  cell.setNote(existingLines.join('\n'));
}

function buildRekapRowLookup_(sheet) {
  const noteRow = findNoteRow_(sheet) || sheet.getLastRow() + 1;
  const headerMap = getRekapHeaderMap_(sheet);
  const nomorBerkasCol = findRekapHeaderColumnFromMap_(headerMap, ['nomor berkas']) || 2;
  const uraianCol = findRekapHeaderColumnFromMap_(headerMap, ['uraian informasi arsip', 'uraian informasi']) || 4;
  const noLaciCol = findRekapHeaderColumnFromMap_(headerMap, REKAP_SUMMARY_COLUMNS.noLaci) || 8;
  const noFolderCol = findRekapHeaderColumnFromMap_(headerMap, REKAP_SUMMARY_COLUMNS.noFolder) || 9;
  const width = Math.max(sheet.getLastColumn(), nomorBerkasCol, uraianCol, noFolderCol);
  if (noteRow <= REKAP_DATA_START_ROW) {
    return {
      startRow: REKAP_DATA_START_ROW,
      noteRow: noteRow,
      nomorBerkasCol: nomorBerkasCol,
      uraianCol: uraianCol,
      noLaciCol: noLaciCol,
      noFolderCol: noFolderCol,
      values: [],
      formulas: [],
      notes: []
    };
  }

  const range = sheet.getRange(REKAP_DATA_START_ROW, 1, noteRow - REKAP_DATA_START_ROW, width);
  const values = range.getDisplayValues();
  let formulas = [];
  let notes = [];
  try {
    formulas = range.getFormulas();
  } catch (e) {
    console.warn('buildRekapRowLookup_ gagal baca formulas: ' + e.message);
    formulas = values.map(function (row) { return row.map(function () { return ''; }); });
  }
  try {
    notes = range.getNotes();
  } catch (e) {
    console.warn('buildRekapRowLookup_ gagal baca notes: ' + e.message);
    notes = values.map(function (row) { return row.map(function () { return ''; }); });
  }
  return {
    startRow: REKAP_DATA_START_ROW,
    noteRow: noteRow,
    nomorBerkasCol: nomorBerkasCol,
    uraianCol: uraianCol,
    noLaciCol: noLaciCol,
    noFolderCol: noFolderCol,
    values: values,
    formulas: formulas,
    notes: notes
  };
}

function getRekapArchiveNumberFromLookup_(lookup, rowIndex, fallback) {
  const index = Number(rowIndex) - lookup.startRow;
  if (index >= 0 && index < lookup.values.length) {
    const noFolder = String((lookup.values[index] || [])[lookup.noFolderCol - 1] || '').trim();
    if (noFolder) return noFolder;
  }
  return String(fallback || '').trim();
}

function getRekapArchiveNumber_(sheet, rowIndex, fallback) {
  const headerMap = getRekapHeaderMap_(sheet);
  const noFolderCol = findRekapHeaderColumnFromMap_(headerMap, REKAP_SUMMARY_COLUMNS.noFolder);
  if (noFolderCol) {
    const noFolder = String(sheet.getRange(rowIndex, noFolderCol).getDisplayValue() || '').trim();
    if (noFolder) return noFolder;
  }
  return String(fallback || '').trim();
}

function getNextAvailableRekapArchiveNumber_(lookup) {
  const used = {};
  (lookup.values || []).forEach(function (row) {
    const value = String((row || [])[lookup.noFolderCol - 1] || '').trim();
    if (/^\d+$/.test(value) && Number(value) > 0) used[Number(value)] = true;
  });
  let next = 1;
  while (used[next]) next++;
  return String(next);
}

function rekapLookupRowHasFolderId_(lookup, index, folderId) {
  if (!folderId) return false;
  const formula = String((lookup.formulas[index] || [])[lookup.noLaciCol - 1] || '');
  const note = parseRekapIdentityMarker_(String((lookup.notes[index] || [])[lookup.uraianCol - 1] || ''));
  return formula.indexOf(folderId) >= 0 || !!(note && note.folderId === folderId);
}

function findStableRekapRowsFromLookup_(lookup, subActivity) {
  const targetSubActivityId = String(subActivity && subActivity.sub_activity_id || '');
  const targetFolderId = String(subActivity && subActivity.folder_id || '');
  const markerRows = [];
  const folderRows = [];

  for (let i = 0; i < lookup.values.length; i++) {
    const note = parseRekapIdentityMarker_(String((lookup.notes[i] || [])[lookup.uraianCol - 1] || ''));
    if (targetSubActivityId && note && note.subActivityId === targetSubActivityId) markerRows.push(lookup.startRow + i);
    if (targetFolderId && rekapLookupRowHasFolderId_(lookup, i, targetFolderId)) folderRows.push(lookup.startRow + i);
  }

  return markerRows.length ? markerRows : folderRows;
}

/**
 * Mengembalikan baris yang terbukti mungkin milik sub-kegiatan.
 * Fuzzy substring dilarang: "Angkatan I" bukan "Angkatan III/VIII/XII".
 */
function findPossibleRekapRowsFromLookup_(lookup, subActivity) {
  if (!lookup || !lookup.values.length) return [];

  const targetName = normalizeComparableText_(getSubActivityFormalName_(subActivity));
  const folderName = normalizeComparableText_(subActivity && subActivity.sub_activity_name);
  const possibleRows = {};

  findStableRekapRowsFromLookup_(lookup, subActivity).forEach(function (rowNumber) {
    possibleRows[rowNumber] = true;
  });

  for (let i = 0; i < lookup.values.length; i++) {
    const uraian = normalizeComparableText_((lookup.values[i] || [])[lookup.uraianCol - 1]);
    const exactName = !!((targetName && uraian === targetName) ||
      (folderName && uraian === folderName));
    if (exactName) {
      possibleRows[lookup.startRow + i] = true;
    }
  }

  return Object.keys(possibleRows).map(Number).sort(function (a, b) { return a - b; });
}

function findRekapRowForSubActivityFromLookup_(lookup, subActivity) {
  if (!lookup || !lookup.values.length) return null;

  const configuredRow = Number(subActivity && subActivity.rekap_row_number);
  const configuredIndex = configuredRow - lookup.startRow;
  const targetName = normalizeComparableText_(getSubActivityFormalName_(subActivity));
  const folderName = normalizeComparableText_(subActivity && subActivity.sub_activity_name);
  const stableRows = findStableRekapRowsFromLookup_(lookup, subActivity);

  if (stableRows.length) {
    if (stableRows.indexOf(configuredRow) !== -1) return configuredRow;
    if (stableRows.length === 1) return stableRows[0];
    const exactStableRows = stableRows.filter(function (rowNumber) {
      const i = rowNumber - lookup.startRow;
      const uraian = normalizeComparableText_((lookup.values[i] || [])[lookup.uraianCol - 1]);
      return !!(targetName && uraian === targetName);
    });
    return exactStableRows.length === 1 ? exactStableRows[0] : null;
  }

  // rekap_row_number hanyalah hint posisi. Sort/insert dapat memindahkan baris.
  // Percaya hint hanya jika identitas pada baris tersebut masih cocok dan tidak
  // membawa marker milik sub-kegiatan lain.
  if (configuredIndex >= 0 && configuredIndex < lookup.values.length) {
    const configuredNote = parseRekapIdentityMarker_(
      String((lookup.notes[configuredIndex] || [])[lookup.uraianCol - 1] || '')
    );
    const targetSubActivityId = String(subActivity && subActivity.sub_activity_id || '');
    const noteConflicts = !!(configuredNote && targetSubActivityId &&
      configuredNote.subActivityId && configuredNote.subActivityId !== targetSubActivityId);
    const configuredUraian = normalizeComparableText_(
      (lookup.values[configuredIndex] || [])[lookup.uraianCol - 1]
    );
    if (!noteConflicts && ((targetName && configuredUraian === targetName) ||
        (folderName && configuredUraian === folderName))) {
      return configuredRow;
    }
  }

  // Hanya kecocokan PERSIS. Nama angka/Romawi tidak boleh diperlakukan sebagai
  // substring: I berbeda dari III, V berbeda dari VIII, X berbeda dari XII.
  const exactTargetRows = [];
  const exactFolderRows = [];
  for (let i = 0; i < lookup.values.length; i++) {
    const uraian = normalizeComparableText_(lookup.values[i][lookup.uraianCol - 1]);
    if (targetName && uraian === targetName) exactTargetRows.push(lookup.startRow + i);
    if (folderName && uraian === folderName) exactFolderRows.push(lookup.startRow + i);
  }
  if (exactTargetRows.length === 1) return exactTargetRows[0];
  if (exactFolderRows.length === 1) return exactFolderRows[0];

  return null;
}

function findRekapRowForSubActivity_(sheet, subActivity) {
  return findRekapRowForSubActivityFromLookup_(buildRekapRowLookup_(sheet), subActivity);
}

function rekapIdentityNeedsRepair_(lookup, rowIndex, activity, subActivity) {
  const i = rowIndex - lookup.startRow;
  if (i < 0 || i >= lookup.values.length) return true;
  const values = lookup.values[i] || [];
  const notes = lookup.notes[i] || [];
  const marker = parseRekapIdentityMarker_(String(notes[lookup.uraianCol - 1] || ''));
  const expectedId = String(subActivity && subActivity.sub_activity_id || '');
  const expectedFolderId = String(subActivity && subActivity.folder_id || '');
  const expectedName = normalizeComparableText_(getSubActivityFormalName_(subActivity));
  const actualName = normalizeComparableText_(values[lookup.uraianCol - 1]);
  const actualFolderNumber = normalizeComparableText_(values[lookup.noFolderCol - 1]);
  const expectedNumber = actualFolderNumber ||
    normalizeComparableText_(resolveSubActivityArchiveNumber_(subActivity, activity));
  const actualNumber = normalizeComparableText_(values[lookup.nomorBerkasCol - 1]);
  const locks = parseMetadataLocks_(subActivity);

  if (!marker || marker.subActivityId !== expectedId || marker.folderId !== expectedFolderId) return true;
  if (expectedName && actualName !== expectedName) return true;
  if (expectedNumber && actualNumber !== expectedNumber) return true;
  if (locks.noLaci !== false && expectedFolderId && !rekapLookupRowHasFolderId_(lookup, i, expectedFolderId)) return true;
  return false;
}
