'use strict';

const formulaSepCache_ = {};

/**
 * SheetHelpers.js
 * Core shared sheet helpers: note-row cache, normalization, date formatting,
 * formula locale utilities, and low-level range primitives.
 * All functions use the trailing-underscore convention to signal internal use.
 */

// Global execution cache for note rows to prevent repeated spreadsheet reads.
const noteRowCache_ = {};

function invalidateNoteRowCache_(sheet) {
  const sheetId = sheet.getParent().getId() + ':' + sheet.getName();
  delete noteRowCache_[sheetId];
}

function findNoteRow_(sheet) {
  const sheetId = sheet.getParent().getId() + ':' + sheet.getName();
  if (noteRowCache_[sheetId] !== undefined) {
    return noteRowCache_[sheetId];
  }
  const lastRow = Math.max(sheet.getLastRow(), 1);
  const values = sheet.getRange(1, 1, lastRow, Math.max(1, Math.min(sheet.getLastColumn(), 6))).getValues();
  for (let r = 0; r < values.length; r++) {
    const rowStr = values[r].join(' ');
    if (rowStr.indexOf('Keterangan Petunjuk Pengisian') >= 0) {
      noteRowCache_[sheetId] = r + 1;
      return r + 1;
    }
  }
  noteRowCache_[sheetId] = null;
  return null;
}

function ensureInstructionNoteSpacing_(sheet) {
  if (!sheet) return false;
  invalidateNoteRowCache_(sheet);
  const noteRow = findNoteRow_(sheet);
  if (!noteRow) return false;

  const sheetName = sheet.getName();
  const isRekap = (sheetName === REKAP_SHEET_NAME || sheetName === 'Daftar Berkas Arsip Aktip' || sheetName === 'Daftar Berkas Arsip Aktif');
  if (noteRow < (isRekap ? REKAP_DATA_START_ROW : DETAIL_DATA_START_ROW)) {
    throw new Error('Posisi petunjuk pengisian berada sebelum area data.');
  }
  const isTouchingTableGrid = isRekap ? noteRow <= 22 : noteRow < DETAIL_NOTE_FALLBACK_ROW;
  const hasContentAbove = !sheet.getRange(noteRow - 1, 1, 1, sheet.getLastColumn()).isBlank();

  if (hasContentAbove || isTouchingTableGrid) {
    sheet.insertRowBefore(noteRow);
    try {
      sheet.getRange(noteRow, 1, 1, sheet.getLastColumn()).setBorder(false, false, false, false, false, false);
    } catch (e) {
      console.warn('ensureInstructionNoteSpacing_ gagal hapus border: ' + e.message);
    }
    invalidateNoteRowCache_(sheet);
    return true;
  }

  return false;
}

function findFirstBlankInRange_(sheet, startRow, endRow, col) {
  if (endRow < startRow) return null;
  const values = sheet.getRange(startRow, col, endRow - startRow + 1, 1).getDisplayValues();
  for (let i = 0; i < values.length; i++) {
    if (!String(values[i][0]).trim()) return startRow + i;
  }
  return null;
}

// Paksa sel angka-murni di kolom kunci jadi tipe Number, biar native sort
// numerik (1,2,10) bukan lexicographic teks (1,10,2). Sel kosong/non-angka/
// formula dibiarkan.
function coerceColumnNumeric_(sheet, startRow, col, numRows) {
  if (numRows < 1) return;
  const rng = sheet.getRange(startRow, col, numRows, 1);
  const vals = rng.getValues();
  const formulas = rng.getFormulas();
  let changed = false;
  const out = vals.map(function (r, i) {
    const v = r[0];
    if (formulas[i][0]) return [v];
    if (typeof v === 'number') return [v];
    const s = String(v).trim();
    if (s !== '' && /^\d+$/.test(s)) {
      changed = true;
      return [Number(s)];
    }
    return [v];
  });
  if (changed) rng.setValues(out);
}

function normalizeHeaderKey_(value) {
  return String(value || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
}

function normalizeComparableText_(value) {
  return normalizeHeaderKey_(value).replace(/\btahun\s+20\d{2}\b/g, '').replace(/\s+/g, ' ').trim();
}

function normalizeLooseLabel_(value) {
  return String(value || '')
    .toLowerCase()
    .replace(/&/g, ' ')
    .replace(/[^a-z0-9]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function parseMetadataLocks_(subActivity) {
  if (!subActivity || !subActivity.metadata_locks) return {};
  try {
    return JSON.parse(subActivity.metadata_locks) || {};
  } catch (e) {
    console.warn('parseMetadataLocks_ gagal parse metadata_locks: ' + e.message);
    return {};
  }
}

function getArchiveSpreadsheetId_(activity, subActivity) {
  const spreadsheetId = cleanId_(activity && activity.spreadsheet_file_id || subActivity && subActivity.spreadsheet_file_id || '');
  if (!spreadsheetId) throw new Error('Spreadsheet arsip belum dipetakan untuk kegiatan/sub-kegiatan ini.');
  return spreadsheetId;
}

function getSubActivityFormalName_(subActivity) {
  return (subActivity && (subActivity.formal_archive_name || subActivity.sub_activity_name)) || '';
}

function parseDateCell_(value) {
  if (!value) return null;
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    if (value.getFullYear() <= 1900) return null;
    return value;
  }
  const text = String(value).trim();
  if (!text) return null;
  const iso = text.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (iso) {
    const d = new Date(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]));
    if (d.getFullYear() <= 1900) return null;
    return d;
  }
  const parsed = new Date(text);
  if (isNaN(parsed.getTime()) || parsed.getFullYear() <= 1900) return null;
  return parsed;
}

function formatDateRange_(startDate, endDate) {
  if (!startDate && !endDate) return '';
  const start = startDate || endDate;
  const end = endDate || startDate;
  const startText = formatRekapDate_(start);
  const endText = formatRekapDate_(end);
  return startText === endText ? startText : startText + ' - ' + endText;
}

function formatRekapDate_(date) {
  if (!date) return '';
  const parsed = (date instanceof Date) ? date : parseDateCell_(date);
  if (!parsed || isNaN(parsed.getTime())) return String(date);
  const months = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  return parsed.getDate() + ' ' + months[parsed.getMonth()] + ' ' + parsed.getFullYear();
}

function colNumToLetter_(col) {
  let letter = '';
  while (col > 0) {
    col--;
    letter = String.fromCharCode(65 + (col % 26)) + letter;
    col = Math.floor(col / 26);
  }
  return letter;
}

// Pemisah argumen formula beda per locale spreadsheet: id_ID (& semua locale
// desimal-koma) pakai ';', US/desimal-titik pakai ','.
// Project ini standalone, jadi gunakan locale langsung dan memo per-eksekusi.
function formulaSep_(ssOrSheet) {
  let ss;
  if (!ssOrSheet) return ';';
  if (typeof ssOrSheet.getParent === 'function') {
    try { ss = ssOrSheet.getParent(); } catch (e) { return ';'; }
  } else {
    ss = ssOrSheet;
  }
  if (!ss || typeof ss.getId !== 'function') return ';';

  let ssId;
  try { ssId = ss.getId(); } catch (e) { return ';'; }
  if (formulaSepCache_[ssId] !== undefined) return formulaSepCache_[ssId];

  let sep = ';';
  try {
    const locale = String(ss.getSpreadsheetLocale() || '').toLowerCase();
    sep = /^(id|de|fr|it|nl|pt|es|ru|tr|pl|cs|da|fi|el|hu|nb|nn|ro|sk|sl|sv|uk|vi)(_|-|$)/.test(locale)
      ? ';'
      : ',';
  } catch (e) {
    console.warn('formulaSep_ locale gagal: ' + e.message);
  }
  formulaSepCache_[ssId] = sep;
  return sep;
}
