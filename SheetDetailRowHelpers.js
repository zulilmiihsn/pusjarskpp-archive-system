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
  const dates = sheet.getRange(start, columns.tanggal, count, 1).getValues();
  if (skipIfOrdered && detailDatesAlreadyOrdered_(dates)) return { sortedRows: 0 };

  const ids = readDetailFileIds_(sheet, columns.lokasi_simpan, count);
  const linkedIds = ids.filter(Boolean);
  if (linkedIds.length !== new Set(linkedIds).size) {
    return { sortedRows: 0, warning: 'Tab dilewati karena ada tautan berkas ganda.' };
  }
  const descriptions = sheet.getRange(start, columns.uraian_informasi_item, count, 1).getDisplayValues();
  const occupied = ids.map((id, i) => Boolean(id || descriptions[i][0] || dates[i][0]));
  const filled = occupied.lastIndexOf(true) + 1;
  if (filled < 2) return { sortedRows: 0 };
  // Baris lama tanpa tautan memiliki referensi nomor baris. Jangan geser baris tersebut.
  for (let i = 0; i < filled; i++) {
    const date = dates[i][0];
    if (!ids[i] || (date !== '' && !(date instanceof Date) && !(typeof date === 'number' && date > 0))) {
      return { sortedRows: 0, warning: 'Tab dilewati. Ada baris lama tanpa tautan berkas atau tanggal masih berupa teks.' };
    }
  }
  // Native sort memindahkan seluruh baris bersama rumus dan tautannya.
  sheet.getRange(start, 1, filled, lastCol).sort([
    { column: columns.tanggal, ascending: true },
    { column: columns.nomor_item_arsip, ascending: true }
  ]);
  SpreadsheetApp.flush();
  const sortedIds = readDetailFileIds_(sheet, columns.lokasi_simpan, filled);
  const rowByFile = new Map(sortedIds.flatMap((id, i) => id ? [[id, start + i]] : []));
  try {
    ConfigRepository.updateArchiveLogRowPointers(sheet.getParent().getId(), activity.activity_id, subActivity.sub_activity_id, rowByFile);
  } catch (error) {
    console.warn('Rincian terurut tetapi posisi riwayat gagal diperbarui: ' + error.message);
    return { sortedRows: filled, rowByFile, warning: 'Rincian sudah terurut. Posisi baris di riwayat belum tersinkron. Coba tindakan pengurutan lagi untuk memperbarui riwayat.' };
  }
  return { sortedRows: filled, rowByFile };
}

function detailDatesAlreadyOrdered_(dates) {
  let last = dates.length - 1;
  // Baris tanpa tanggal di akhir sudah berada setelah seluruh surat bertanggal.
  while (last >= 0 && dates[last][0] === '') last--;
  if (last < 0) return true;

  // Tanggal dari Sheets dapat berupa Date atau angka serial. Serahkan perbandingan
  // tipe campuran ke Sheets, agar jalur cepat tidak salah menilai urutannya.
  const dateObjects = dates[0][0] instanceof Date;
  let previous = -Infinity;
  for (let i = 0; i <= last; i++) {
    const value = dates[i][0];
    let order;
    if (dateObjects && value instanceof Date) order = value.getTime();
    if (!dateObjects && typeof value === 'number' && value > 0) order = value;
    if (!Number.isFinite(order) || order < previous) return false;
    previous = order;
  }
  return true;
}
