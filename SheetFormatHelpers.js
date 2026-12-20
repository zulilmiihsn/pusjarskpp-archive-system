'use strict';

/**
 * SheetFormatHelpers.js
 * Official B:N Detail sheet template layout, formatting, and instruction notes.
 * Internal helpers for SpreadsheetService (trailing-underscore convention).
 */

function writeBasicDetailHeaders_(sheet) {
  sheet.getRange('B2:N2').merge().setValue('Daftar Isi Berkas Arsip Aktip');
  sheet.getRange('B2:N2')
    .setFontFamily('Bookman Old Style')
    .setFontSize(10)
    .setFontWeight('normal')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.getRange('B4').setValue('Unit pengolah : Latbang');
  sheet.getRange('B4')
    .setFontFamily('Bookman Old Style')
    .setFontSize(10)
    .setFontWeight('normal');

  sheet.getRange('B6:B7').merge().setValue('No\nBerkas');
  sheet.getRange('C6:C7').merge().setValue('Nomor Item\nArsip');
  sheet.getRange('D6:D7').merge().setValue('Kode\nKlasifikasi');
  sheet.getRange('E6:E7').merge().setValue('Uraian Informasi Item');
  sheet.getRange('F6:F7').merge().setValue('Tgl');
  sheet.getRange('G6:G7').merge().setValue('Tingkat\nPengembangan');
  sheet.getRange('H6:I6').merge().setValue('Jumlah');
  sheet.getRange('J6:L6').merge().setValue('Lokasi');
  sheet.getRange('H7:L7').setValues([['Jumlah', 'Satuan', 'No Filing\nCabinet', 'No Laci', 'No Folder']]);
  sheet.getRange('M6:M7').merge().setValue('Klasifikasi\nKeamanan &\nAkses Arsip');
  sheet.getRange('N6:N7').merge().setValue('Ket.\nLokasi\nSimpan');
  sheet.getRange('B8:N8').setValues([[1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13]]);

  sheet.getRange('B6:N8')
    .setBackground('#b4c6e7')
    .setFontWeight('normal')
    .setFontFamily('Bookman Old Style')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID)
    .setWrap(true);
  sheet.getRange('B6:N7').setFontSize(11);
  sheet.getRange('B8:N8').setFontSize(7);
}

function formatBasicDetailDataGrid_(sheet, dataRows) {
  sheet.getRange(DETAIL_DATA_START_ROW, DETAIL_FALLBACK_START_COL, dataRows, DETAIL_FIELD_ORDER.length)
    .setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID)
    .setFontFamily('Bookman Old Style')
    .setFontSize(11)
    .setVerticalAlignment('middle')
    .setWrap(true);

  const emptyColumn = Array.from({ length: dataRows }, function () { return ['']; });
  sheet.getRange(DETAIL_DATA_START_ROW, DETAIL_FALLBACK_START_COL, dataRows, 1)
    .setValues(emptyColumn)
    .setHorizontalAlignment('center');
  sheet.getRange(DETAIL_DATA_START_ROW, DETAIL_FALLBACK_START_COL + DETAIL_ITEM_NUMBER_OFFSET, dataRows, 1)
    .setNumberFormat('00')
    .setValues(emptyColumn)
    .setHorizontalAlignment('center');
}

function applyBasicDetailDimensions_(sheet, dataRows) {
  sheet.setRowHeight(2, 22);
  sheet.setRowHeight(4, 22);
  sheet.setRowHeights(6, 2, 31);
  sheet.setRowHeight(8, 18);
  sheet.setRowHeights(DETAIL_DATA_START_ROW, dataRows, 18);
  [55, 86, 78, 270, 108, 90, 60, 84, 84, 84, 84, 100, 72].forEach(function (widthPx, index) {
    sheet.setColumnWidth(DETAIL_FALLBACK_START_COL + index, widthPx);
  });
}

function formatBasicDetailSheet_(sheet, activity, subActivity) {
  const dataRows = 24;
  sheet.clear();
  sheet.setFrozenRows(8);
  writeBasicDetailHeaders_(sheet);
  formatBasicDetailDataGrid_(sheet, dataRows);
  applyBasicDetailDimensions_(sheet, dataRows);
  writeBasicDetailNotes_(sheet, DETAIL_NOTE_FALLBACK_ROW);
}

function writeBasicDetailNotes_(sheet, startRow) {
  const notes = [
    ['Keterangan Petunjuk Pengisian:'],
    ['Kolom (9), diisi dengan nomor laci pada Filing Cabinet;'],
    ['Kolom (10), diisi dengan nomor folder Arsip;'],
    ['Kolom (11), diisi dengan klasifikasi keamanan seperti terbuka, terbatas, dan rahasia.'],
    ['Kolom (12), diisi dengan keterangan spesifik dari jenis Arsip, seperti tekstual, kartografi, audio visual, elektronik, dan digital.']
  ];
  sheet.getRange(startRow, 3, notes.length, 1)
    .setValues(notes)
    .setFontFamily('Bookman Old Style')
    .setFontSize(10)
    .setFontWeight('normal');
}
