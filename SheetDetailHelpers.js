'use strict';

/**
 * SheetDetailHelpers.js
 * Detail sheet lifecycle, column mapping, data reading, and archive number mirroring.
 * Internal helpers for SpreadsheetService (trailing-underscore convention).
 */

function getMappedDetailSheetName_(subActivity) {
  const raw = String(subActivity && subActivity.target_sheet_name || '').trim();
  return raw ? normalizeSheetName_(raw) : '';
}

function ensureDetailSheet_(ss, activity, subActivity) {
  const targetName = getMappedDetailSheetName_(subActivity) ||
    normalizeSheetName_(subActivity && subActivity.sub_activity_name || DEFAULT_DETAIL_SHEET_NAME);
  let sheet = ss.getSheetByName(targetName);
  if (sheet) return sheet;

  // Tangani TOCTOU race saat dua eksekusi bersamaan membuat sheet bernama sama.
  // Jangan pernah pakai sheet Rekap sebagai template Detail.
  const template = ss.getSheetByName('Template Detail Item') ||
    ss.getSheetByName(DEFAULT_DETAIL_SHEET_NAME) ||
    null;

  if (template && template.getName() !== REKAP_SHEET_NAME) {
    const copied = template.copyTo(ss);
    try {
      sheet = copied.setName(targetName);
    } catch (e) {
      try {
        ss.deleteSheet(copied);
      } catch (delErr) {
        console.warn('ensureDetailSheet_ gagal hapus salinan orphan: ' + delErr.message);
      }
      SpreadsheetApp.flush();
      const racedSheet = ss.getSheetByName(targetName);
      if (racedSheet) return racedSheet;
      throw e;
    }
    clearDetailRows_(sheet);
    const clearNoteRow = findNoteRow_(sheet) || DETAIL_NOTE_FALLBACK_ROW;
    const clearDataRows = Math.max(clearNoteRow - DETAIL_DATA_START_ROW, 24);
    sheet.getRange(DETAIL_DATA_START_ROW, getDetailStartColumn_(sheet) + DETAIL_ITEM_NUMBER_OFFSET, clearDataRows, 1)
      .setNumberFormat('00');
  } else {
    try {
      sheet = ss.insertSheet(targetName);
    } catch (e) {
      SpreadsheetApp.flush();
      const racedSheet = ss.getSheetByName(targetName);
      if (racedSheet) return racedSheet;
      throw e;
    }
    formatBasicDetailSheet_(sheet, activity, subActivity);
  }
  return sheet;
}

function findExistingDetailSheet_(ss, subActivity) {
  const targetName = getMappedDetailSheetName_(subActivity);
  if (targetName) {
    const sheet = ss.getSheetByName(targetName);
    if (sheet) return sheet;
  }
  const fallback = normalizeSheetName_(subActivity && subActivity.sub_activity_name || '');
  if (fallback) {
    const fallbackSheet = ss.getSheetByName(fallback);
    if (fallbackSheet) return fallbackSheet;
  }
  return null;
}

function clearDetailRows_(sheet) {
  const noteRow = findNoteRow_(sheet) || DETAIL_NOTE_FALLBACK_ROW;
  const maxRows = Math.max(noteRow - DETAIL_DATA_START_ROW, 1);
  sheet.getRange(
    DETAIL_DATA_START_ROW,
    getDetailStartColumn_(sheet),
    maxRows,
    DETAIL_FIELD_ORDER.length
  ).clearContent();
}

function findWritableDetailRow_(sheet) {
  ensureInstructionNoteSpacing_(sheet);
  const noteRow = findNoteRow_(sheet) || (sheet.getLastRow() + 1);
  const startCol = getDetailStartColumn_(sheet);
  const maxWritableRow = Math.max(noteRow - 2, DETAIL_DATA_START_ROW);
  const blank = findFirstBlankInRange_(
    sheet,
    DETAIL_DATA_START_ROW,
    maxWritableRow,
    startCol + DETAIL_WRITABLE_CHECK_OFFSET
  );
  if (blank) return blank;

  sheet.insertRowBefore(noteRow);
  invalidateNoteRowCache_(sheet);
  ensureInstructionNoteSpacing_(sheet);
  const newNoteRow = findNoteRow_(sheet) || (sheet.getLastRow() + 1);
  return Math.max(newNoteRow - 2, DETAIL_DATA_START_ROW);
}

function getDetailStartColumn_(sheet) {
  const width = Math.max(sheet.getLastColumn(), DETAIL_FALLBACK_START_COL + DETAIL_FIELD_ORDER.length);
  const headers = sheet.getRange(DETAIL_HEADER_ROW, 1, 1, width).getDisplayValues()[0];
  for (let i = 0; i < headers.length; i++) {
    if (String(headers[i]).trim().toLowerCase() === 'no berkas') return i + 1;
  }
  return DETAIL_FALLBACK_START_COL;
}

function getDetailColumnMap_(sheet, width) {
  const headerRows = sheet.getRange(DETAIL_HEADER_ROW, 1, 2, width).getDisplayValues();
  const top = headerRows[0] || [];
  const bottom = headerRows[1] || [];
  const labels = top.map(function (value, index) {
    return normalizeLooseLabel_(String(value || '') + ' ' + String(bottom[index] || ''));
  });
  const aliases = {
    no_berkas: ['no berkas'],
    nomor_item_arsip: ['nomor item arsip'],
    kode_klasifikasi: ['kode klasifikasi'],
    uraian_informasi_item: ['uraian informasi item', 'uraian informasi berkas', 'uraian informasi arsip', 'uraian informasi'],
    tanggal: ['tgl', 'tanggal'],
    tingkat_perkembangan: ['tingkat perkembangan', 'tingkat pengembangan'],
    jumlah: ['jumlah'],
    no_filing_cabinet: ['no filing cabinet', 'no. filing cabinet', 'no fc', 'no. fc'],
    no_laci: ['no laci', 'no. laci'],
    no_folder: ['no folder', 'no. folder'],
    klasifikasi_akses: ['klasifikasi keamanan akses arsip', 'keamanan akses arsip', 'klasifikasi akses'],
    lokasi_simpan: ['ket lokasi simpan', 'lokasi simpan'],
    jumlah_satuan: ['satuan']
  };
  const map = {};
  Object.keys(aliases).forEach(function (field) {
    const col = findDetailColumnByAliases_(labels, aliases[field]);
    if (col) map[field] = col;
  });
  return map;
}

function findDetailColumnByAliases_(labels, aliases) {
  const normalizedAliases = aliases.map(normalizeLooseLabel_);
  for (let i = 0; i < labels.length; i++) {
    const label = labels[i];
    if (!label) continue;
    for (let j = 0; j < normalizedAliases.length; j++) {
      if (label.indexOf(normalizedAliases[j]) >= 0) return i + 1;
    }
  }
  return null;
}

function hasMeaningfulDetailData_(metadata) {
  return !!(
    metadata.nomor_item_arsip ||
    metadata.kode_klasifikasi ||
    metadata.uraian_informasi_item ||
    metadata.tanggal ||
    metadata.jumlah ||
    metadata.lokasi_simpan
  );
}

function getDetailDataValues_(sheet) {
  const noteRow = findNoteRow_(sheet) || sheet.getLastRow() + 1;
  if (noteRow <= DETAIL_DATA_START_ROW) return null;
  const width = Math.max(sheet.getLastColumn(), DETAIL_FALLBACK_START_COL + DETAIL_FIELD_ORDER.length);
  const columnMap = getDetailColumnMap_(sheet, width);
  const rowCount = noteRow - DETAIL_DATA_START_ROW;
  const values = sheet.getRange(DETAIL_DATA_START_ROW, 1, rowCount, width).getValues();
  return { values: values, columnMap: columnMap };
}

function getDetailArchiveNumberForSubActivity_(ss, subActivity) {
  const detailSheet = findExistingDetailSheet_(ss, subActivity);
  if (!detailSheet) return '';
  const data = getDetailDataValues_(detailSheet);
  if (!data) return '';
  const noBerkasCol = data.columnMap.no_berkas;
  if (!noBerkasCol) return '';
  for (let index = 0; index < data.values.length; index++) {
    const value = String((data.values[index] || [])[noBerkasCol - 1] || '').trim();
    if (value) return value;
  }
  return '';
}

/**
 * Menyamakan Nomor Berkas pada semua baris rincian yang benar-benar berisi data.
 * No Folder rincian diselaraskan dengan format 2 digit Nomor Berkas.
 */
function writeDetailArchiveNumber_(sheet, archiveNumber) {
  const data = getDetailDataValues_(sheet);
  if (!data || !data.columnMap.no_berkas) return { changedRows: 0, dataRows: 0 };

  const numberCol = data.columnMap.no_berkas;
  const noFolderCol = data.columnMap.no_folder;
  const target = Number(archiveNumber);
  const formattedNoFolder = pad2_(target);
  const outputNumber = [];
  const outputFolder = [];
  let changedRows = 0;
  let meaningfulRows = 0;

  data.values.forEach(function (row) {
    const metadata = {};
    DETAIL_FIELD_ORDER.forEach(function (field, fallbackIndex) {
      const col = data.columnMap[field] || (DETAIL_FALLBACK_START_COL + fallbackIndex);
      metadata[field] = row[col - 1];
    });
    const currentNumber = row[numberCol - 1];
    const currentFolder = noFolderCol ? row[noFolderCol - 1] : '';

    if (!hasMeaningfulDetailData_(metadata)) {
      outputNumber.push([currentNumber]);
      if (noFolderCol) outputFolder.push([currentFolder]);
      return;
    }

    meaningfulRows++;
    if (String(currentNumber || '').trim() !== String(target) || String(currentFolder || '').trim() !== String(formattedNoFolder)) {
      changedRows++;
    }
    outputNumber.push([target]);
    if (noFolderCol) outputFolder.push([formattedNoFolder]);
  });

  if (changedRows) {
    sheet.getRange(DETAIL_DATA_START_ROW, numberCol, outputNumber.length, 1).setValues(outputNumber);
    if (noFolderCol) {
      sheet.getRange(DETAIL_DATA_START_ROW, noFolderCol, outputFolder.length, 1).setValues(outputFolder);
    }
  }
  return { changedRows: changedRows, dataRows: meaningfulRows };
}
