'use strict';

/**
 * SheetDetailRowHelpers.js
 * Detail sheet summarization, file-ID extraction, row location by URL, and chronological sorting.
 * Internal helpers for SpreadsheetService (trailing-underscore convention).
 */

function summarizeDetailSheet_(sheet, subActivity) {
  const data = getDetailDataValues_(sheet);
  if (!data) {
    return { sumLembar: 0, startDate: null, endDate: null, filingCabinet: '', noLaci: '', noFolder: '', akses: '', lastRow: null };
  }

  const values = data.values;
  const columnMap = data.columnMap;
  const dateCol = columnMap.tanggal || (DETAIL_FALLBACK_START_COL + 4);
  const spreadsheetTimeZone = sheet.getParent().getSpreadsheetTimeZone();
  const jumlahCol = columnMap.jumlah || (DETAIL_FALLBACK_START_COL + 6);

  let sumLembar = 0;
  let startDate = null;
  let endDate = null;
  let lastRow = null;
  const aksesByKey = {};

  values.forEach(function (row) {
    const metadata = {};
    DETAIL_FIELD_ORDER.forEach(function (field, fallbackIndex) {
      const col = columnMap[field] || (DETAIL_FALLBACK_START_COL + fallbackIndex);
      const val = row[col - 1];
      metadata[field] = (val === null || val === undefined) ? '' : String(val).trim();
    });

    const raw = row[jumlahCol - 1];
    const n = typeof raw === 'number' ? raw : parseFloat(String(raw).replace(/[^0-9.\-]/g, ''));
    if (!isNaN(n)) sumLembar += n;

    if (!hasMeaningfulDetailData_(metadata)) return;
    lastRow = metadata;

    const rawDate = row[dateCol - 1];
    const dateValue = parseDateCell_(rawDate instanceof Date
      ? Utilities.formatDate(rawDate, spreadsheetTimeZone, 'yyyy-MM-dd')
      : rawDate);
    if (dateValue) {
      if (!startDate || dateValue.getTime() < startDate.getTime()) startDate = dateValue;
      if (!endDate || dateValue.getTime() > endDate.getTime()) endDate = dateValue;
    }

    const akses = normalizeAccessSummaryValue_(metadata.klasifikasi_akses);
    if (akses) aksesByKey[normalizeLooseLabel_(akses)] = akses;
  });

  return {
    sumLembar: sumLembar,
    startDate: startDate,
    endDate: endDate,
    akses: formatAccessSummary_(aksesByKey),
    lastRow: lastRow
  };
}

function normalizeAccessSummaryValue_(value) {
  const text = String(value || '').trim();
  if (!text) return '';
  const key = normalizeLooseLabel_(text);
  if (key.indexOf('terbuka') >= 0) return 'Terbuka';
  if (key.indexOf('biasa') >= 0) return 'Terbuka';
  if (key.indexOf('terbatas') >= 0) return 'Terbatas';
  if (key.indexOf('rahasia') >= 0) return 'Rahasia';
  return text.replace(/\s+/g, ' ');
}

function formatAccessSummary_(aksesByKey) {
  if (aksesByKey['terbuka'] || aksesByKey['biasa']) return 'Terbuka';
  if (aksesByKey['terbatas']) return 'Terbatas';
  if (aksesByKey['rahasia']) return 'Rahasia';
  const keys = Object.keys(aksesByKey);
  return keys.length ? (aksesByKey[keys[0]] || 'Terbuka') : 'Terbuka';
}

// Cari nomor baris detail berdasarkan URL/ID file di kolom lokasi_simpan.
// Dipakai setelah sort agar nomor baris yang dicatat ke log tidak basi.
// Mengembalikan 0 jika tidak ketemu.
function detailArchiveRowKey_(spreadsheetId, activityId, subActivityId, rowNumber) {
  return JSON.stringify([cleanId_(spreadsheetId), activityId, subActivityId, Number(rowNumber)]);
}

function readDetailFileIds_(sheet, column, count) {
  if (count < 1) return [];
  const range = sheet.getRange(DETAIL_DATA_START_ROW, column, count, 1);
  const links = range.getRichTextValues();
  const formulas = range.getFormulas();
  const values = range.getDisplayValues();
  return links.map((row, i) => extractDriveFileIdFromDetailValue_(row[0]?.getLinkUrl()) ||
    extractDriveFileIdFromDetailValue_(formulas[i][0]) || extractDriveFileIdFromDetailValue_(values[i][0]));
}

// A changed tab mapping can hide a row that is still linked in this workbook.
function canRestoreDetailRow_(cache, spreadsheetId, fileId) {
  const id = cleanId_(spreadsheetId);
  if (!cache.has(id)) {
    const linked = new Set();
    try {
      openSpreadsheetById_(id).getSheets().forEach(function (sheet) {
        const count = sheet.getLastRow() - DETAIL_DATA_START_ROW + 1;
        const width = sheet.getLastColumn();
        if (count < 1 || !width) return;
        const columns = getDetailColumnMap_(sheet, width);
        const column = columns.lokasi_simpan || DETAIL_FALLBACK_START_COL + DETAIL_FIELD_ORDER.indexOf('lokasi_simpan');
        if (column > width) return;
        readDetailFileIds_(sheet, column, count).forEach(function (value) {
          if (value) linked.add(value);
        });
      });
      cache.set(id, linked);
    } catch (error) {
      console.warn('Tidak dapat memeriksa tautan detail: ' + error.message);
      cache.set(id, null);
    }
  }
  const links = cache.get(id);
  return !!links && !links.has(fileId);
}

function locateDetailRowByUrl_(sheet, url) {
  const fileId = extractDriveFileIdFromDetailValue_(url) || (/^[-\w]{25,}$/.test(url) ? url : '');
  if (!fileId) return 0;
  const columns = getDetailColumnMap_(sheet, sheet.getLastColumn());
  const column = columns.lokasi_simpan || getDetailStartColumn_(sheet) + DETAIL_FIELD_ORDER.indexOf('lokasi_simpan');
  const count = (findNoteRow_(sheet) || sheet.getLastRow() + 1) - DETAIL_DATA_START_ROW;
  const ids = readDetailFileIds_(sheet, column, count);
  const index = ids.indexOf(fileId);
  if (index < 0) return 0;
  if (ids.lastIndexOf(fileId) !== index) throw new Error('Lebih dari satu baris detail terhubung ke berkas ini.');
  return DETAIL_DATA_START_ROW + index;
}

function sortDetailArchiveRows_(sheet, activity, subActivity, skipIfOrdered = false) {
  const start = DETAIL_DATA_START_ROW;
  const last = (findNoteRow_(sheet) || sheet.getLastRow() + 1) - 1;
  const count = last - start + 1;
  if (count < 2) return { sortedRows: 0 };
  const lastCol = sheet.getLastColumn();
  const columns = getDetailColumnMap_(sheet, lastCol);
  if (!columns.tanggal || !columns.lokasi_simpan || !columns.nomor_item_arsip || !columns.uraian_informasi_item) {
    return { sortedRows: 0, warning: 'Tab dilewati karena header rincian belum lengkap.' };
  }
  const timeZone = sheet.getParent().getSpreadsheetTimeZone();
  const dates = sheet.getRange(start, columns.tanggal, count, 1).getValues();
  if (skipIfOrdered && detailDatesAlreadyOrdered_(dates, timeZone)) return { sortedRows: 0 };
  const ids = readDetailFileIds_(sheet, columns.lokasi_simpan, count);
  const rowValues = sheet.getRange(start, 1, count, lastCol).getDisplayValues();
  const occupied = rowValues.map(row => row.some(value => String(value || '').trim() !== ''));
  const filled = occupied.lastIndexOf(true) + 1;
  if (filled < 2) return { sortedRows: 0 };
  const sortKeyColumn = lastCol + 1;
  const originalRowColumn = lastCol + 2;
  const maxColumns = sheet.getMaxColumns();
  const insertedColumns = Math.max(0, originalRowColumn - maxColumns);
  if (insertedColumns) sheet.insertColumnsAfter(maxColumns, insertedColumns);
  const helperRange = sheet.getRange(start, sortKeyColumn, filled, 2);
  const rowByFile = new Map();
  const rowByOriginalRow = new Map();
  let sortCompleted = false;
  const unreadableDates = dates.slice(0, filled).filter(([value]) =>
    value !== '' && detailDateSortKey_(value, timeZone) === null
  ).length;
  try {
    helperRange.setValues(dates.slice(0, filled).map(([value], index) => [
      detailDateSortKey_(value, timeZone) ?? Number.MAX_SAFE_INTEGER,
      start + index
    ]));
    // Sort complete rows by normalized date. Legacy text dates and rows without
    // Drive links stay movable, with their old row numbers recorded for the log.
    sheet.getRange(start, 1, filled, originalRowColumn).sort([
      { column: sortKeyColumn, ascending: true },
      { column: columns.nomor_item_arsip, ascending: true },
      { column: originalRowColumn, ascending: true }
    ]);
    sortCompleted = true;
    SpreadsheetApp.flush();
    const sortedIds = readDetailFileIds_(sheet, columns.lokasi_simpan, filled);
    const sortedOriginalRows = sheet.getRange(start, originalRowColumn, filled, 1).getValues();
    const fileCounts = new Map();
    sortedIds.forEach(id => { if (id) fileCounts.set(id, (fileCounts.get(id) || 0) + 1); });
    sortedIds.forEach((id, index) => {
      if (id && fileCounts.get(id) === 1) rowByFile.set(id, start + index);
      const originalRow = Number(sortedOriginalRows[index][0]);
      if (originalRow) rowByOriginalRow.set(originalRow, start + index);
    });
    ConfigRepository.updateArchiveLogRowPointers(
      sheet.getParent().getId(), activity.activity_id, subActivity.sub_activity_id, rowByFile, rowByOriginalRow
    );
  } catch (error) {
    console.warn('Pengurutan rincian atau pembaruan posisi riwayat gagal: ' + error.message);
    return sortCompleted
      ? { sortedRows: filled, rowByFile, warning: 'Rincian sudah terurut. Posisi baris di riwayat belum tersinkron. Coba tindakan pengurutan lagi untuk memperbarui riwayat.' }
      : { sortedRows: 0, rowByFile, warning: 'Pengurutan tanggal belum berhasil. Periksa spreadsheet sebelum mencoba lagi.' };
  } finally {
    try {
      helperRange.clearContent();
    } catch (cleanupError) {
      console.warn('Kolom bantu pengurutan belum dibersihkan: ' + cleanupError.message);
    }
    if (insertedColumns) {
      try {
        sheet.deleteColumns(originalRowColumn - insertedColumns + 1, insertedColumns);
      } catch (cleanupError) {
        console.warn('Kolom tambahan pengurutan belum dihapus: ' + cleanupError.message);
      }
    }
  }
  return {
    sortedRows: filled,
    rowByFile,
    warning: unreadableDates ? unreadableDates + ' tanggal legacy tidak dikenali dan diletakkan di bawah.' : ''
  };
}

function detailDateSortKey_(value, timeZone) {
  if (value === '' || value === null || value === undefined) return null;
  if (typeof value === 'number') return value > 0 ? Math.floor(value) : null;
  if (value instanceof Date && !isNaN(value.getTime())) {
    const text = Utilities.formatDate(value, timeZone, 'yyyy-MM-dd');
    return detailIsoDateSortKey_(text);
  }
  const text = String(value).trim();
  const iso = detailIsoDateSortKey_(text);
  if (iso !== null) return iso;
  const numeric = text.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/);
  if (numeric) return detailCalendarDateSortKey_(Number(numeric[3]), Number(numeric[2]), Number(numeric[1]));
  const month = text.match(/^(\d{1,2})\s+([a-z]+)\.?\s+(\d{4})$/i);
  const months = {
    januari: 1, jan: 1, january: 1, februari: 2, feb: 2, february: 2, maret: 3, mar: 3, march: 3,
    april: 4, apr: 4, mei: 5, may: 5, juni: 6, jun: 6, june: 6, juli: 7, jul: 7, july: 7,
    agustus: 8, agu: 8, agt: 8, aug: 8, august: 8, september: 9, sep: 9, oktober: 10, okt: 10,
    oct: 10, october: 10, november: 11, nov: 11, desember: 12, des: 12, dec: 12, december: 12
  };
  if (month) return detailCalendarDateSortKey_(Number(month[3]), months[month[2].toLowerCase()], Number(month[1]));
  const english = text.match(/^([a-z]+)\s+(\d{1,2}),?\s+(\d{4})$/i);
  return english
    ? detailCalendarDateSortKey_(Number(english[3]), months[english[1].toLowerCase()], Number(english[2]))
    : null;
}

function detailIsoDateSortKey_(text) {
  const match = String(text || '').match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  return match ? detailCalendarDateSortKey_(Number(match[1]), Number(match[2]), Number(match[3])) : null;
}

function detailCalendarDateSortKey_(year, month, day) {
  if (!month || year < 1901 || day < 1 || day > 31) return null;
  const date = new Date(Date.UTC(year, month - 1, day));
  if (date.getUTCFullYear() !== year || date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) return null;
  return date.getTime() / 86400000 + 25569;
}

function detailDatesAlreadyOrdered_(dates, timeZone) {
  let previous = -Infinity;
  for (let i = 0; i < dates.length; i++) {
    const order = detailDateSortKey_(dates[i][0], timeZone) ?? Number.MAX_SAFE_INTEGER;
    if (order < previous) return false;
    previous = order;
  }
  return true;
}
