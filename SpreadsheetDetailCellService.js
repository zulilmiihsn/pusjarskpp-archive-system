'use strict';

// Helper serialisasi, pemformatan sel, dan penulisan batch lembar Detail arsip.
const DETAIL_LINK_FIELDS_ = [
  ['no_filing_cabinet', '_no_filing_cabinet_path', '_no_filing_cabinet_url'],
  ['no_laci', '_no_laci_path', '_no_laci_url'],
  ['no_folder', '_no_folder_path', '_no_folder_url']
];

function buildDetailRowValues_(metadata) {
  return DETAIL_FIELD_ORDER.map(function (key) {
    if (key === 'uraian_informasi_item') {
      const parts = [];
      const nomor = String(metadata.nomor_surat || '').trim();
      const jenis = String(metadata.jenis_naskah || '').trim();
      const uraian = String(metadata.uraian_informasi_item || '').trim();
      const kepada = String(metadata.kepada || '').trim();
      const dari = String(metadata.dari || '').trim();

      if (nomor) parts.push('No. Surat: ' + nomor);
      if (jenis) parts.push('Jenis Naskah: ' + jenis);
      if (uraian) parts.push('Uraian: ' + uraian);
      if (kepada) parts.push('Kepada: ' + kepada);
      if (dari) parts.push('Dari: ' + dari);

      return sanitizeCellValue_(parts.join('\n'));
    }
    if (key === 'lokasi_simpan' && metadata._lokasi_simpan_url) {
      return sanitizeCellValue_(metadata._lokasi_simpan_url);
    }
    if (key === 'no_filing_cabinet' && metadata._no_filing_cabinet_path) {
      return sanitizeCellValue_(metadata._no_filing_cabinet_path);
    }
    if (key === 'no_filing_cabinet' && !metadata._no_filing_cabinet_path) {
      return '';
    }
    if (key === 'jumlah_satuan') {
      return sanitizeCellValue_(metadata.satuan || metadata.jumlah_satuan || '');
    }
    if (key === 'no_berkas') {
      return sanitizeCellValue_(metadata.no_berkas || '');
    }
    if (key === 'tanggal') {
      return sanitizeCellValue_(metadata.tanggal ?? metadata.tanggal_naskah ?? '');
    }
    if (key === 'kode_klasifikasi') {
      return sanitizeCellValue_(metadata.kode_klasifikasi || 'PDP.07.1');
    }
    return sanitizeCellValue_(metadata[key]);
  });
}

// Bangun satu sel detail arsip: nilai + format (border SOLID, wrap, vertical middle),
// konversi tanggal -> serial DATE + format DATE, format '00' untuk nomor item, dan
// link sel bila ada *_url. Dipakai append/bulk/update agar formatnya konsisten.
function buildDetailCellData_(fieldName, val, metadata) {
  const isItem = fieldName === 'nomor_item_arsip';
  const isNumericField = fieldName === 'jumlah' || isItem;
  const numericVal = Number(val);
  let userEnteredValue;
  let numberFormat;

  if (fieldName === 'tanggal' && val) {
    const d = parseDateCell_(val);
    if (d) {
      const serialDate = 25569 + (Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) / 86400000);
      userEnteredValue = { numberValue: serialDate };
      numberFormat = { type: 'DATE', pattern: 'd mmmm yyyy' };
    } else {
      userEnteredValue = { stringValue: String(val) };
    }
  } else if (isNumericField && !isNaN(numericVal) && String(val).trim() !== '') {
    userEnteredValue = { numberValue: numericVal };
  } else {
    userEnteredValue = { stringValue: String(val) };
  }

  const textFormat = {
    fontFamily: 'Bookman Old Style',
    fontSize: 11
  };

  if (fieldName === 'lokasi_simpan' && metadata._lokasi_simpan_url) {
    textFormat.link = { uri: metadata._lokasi_simpan_url };
  }
  if (fieldName === 'no_filing_cabinet' && metadata._no_filing_cabinet_url) {
    textFormat.link = { uri: metadata._no_filing_cabinet_url };
  }
  if (fieldName === 'no_laci' && metadata._no_laci_url) {
    textFormat.link = { uri: metadata._no_laci_url };
  }
  if (fieldName === 'no_folder' && metadata._no_folder_url) {
    textFormat.link = { uri: metadata._no_folder_url };
  }

  const solidBorder = { style: 'SOLID', width: 1, color: { red: 0, green: 0, blue: 0 } };
  const cellData = {
    userEnteredValue: userEnteredValue,
    userEnteredFormat: {
      wrapStrategy: 'WRAP',
      verticalAlignment: 'MIDDLE',
      textFormat: textFormat,
      borders: { top: solidBorder, bottom: solidBorder, left: solidBorder, right: solidBorder }
    }
  };

  if (numberFormat) {
    cellData.userEnteredFormat.numberFormat = numberFormat;
  }
  if (isItem) {
    cellData.userEnteredFormat.numberFormat = { type: 'NUMBER', pattern: '00' };
  }

  return cellData;
}

// Dipanggil setelah penulisan berhasil. Gagal mengurutkan tidak membatalkan penyimpanan.
function orderSavedDetailRow_(sheet, activity, subActivity, metadata, rowNumber) {
  try {
    const { rowByFile, warning } = sortDetailArchiveRows_(sheet, activity, subActivity, true);
    if (!rowByFile) return { rowNumber: rowNumber, warning: warning };
    const sortedRow = rowByFile.get(extractDriveFileIdFromDetailValue_(metadata._lokasi_simpan_url));
    return {
      rowNumber: sortedRow || '',
      warning: warning || (!sortedRow ? 'Periksa posisi baris yang tersimpan di spreadsheet.' : '')
    };
  } catch (error) {
    console.warn('Pengurutan rincian setelah penyimpanan belum terkonfirmasi: ' + error.message);
    return {
      rowNumber: '',
      warning: 'Surat sudah tersimpan. Periksa urutan dan posisi baris di spreadsheet.'
    };
  }
}

function extractMetadataFromRow_(rowValues, spreadsheetTimeZone) {
  const metadata = {};
  DETAIL_FIELD_ORDER.forEach(function (key, i) {
    let val = rowValues[i];
    if (val instanceof Date) {
      val = Utilities.formatDate(val, spreadsheetTimeZone, 'yyyy-MM-dd');
    }
    metadata[key] = String(val || '');
  });
  const jenis = metadata.uraian_informasi_item.match(/^Jenis Naskah:[ \t]*([^\r\n]+)/im);
  if (jenis) metadata.jenis_naskah = jenis[1].trim();
  if (metadata.jumlah_satuan && !metadata.satuan) {
    metadata.satuan = metadata.jumlah_satuan;
  }
  return metadata;
}

function buildDetailLinkRichText_(path, url, textStyle) {
  const builder = SpreadsheetApp.newRichTextValue().setText(path).setLinkUrl(url);
  return (textStyle ? builder.setTextStyle(textStyle) : builder).build();
}

function createDetailLinkTextStyle_() {
  if (!SpreadsheetApp.newTextStyle) return null;
  return SpreadsheetApp.newTextStyle().setFontFamily('Bookman Old Style').setFontSize(11).build();
}

// RichText (teks berbeda dari URL) untuk kolom hyperlink agar nama folder tampil,
// bukan ID mentah. Dipakai untuk penulisan baris tunggal dan kompatibilitas langsung.
function applyDetailRichTextLinks_(sheet, rowIndex, startCol, metadata) {
  if (!SpreadsheetApp.newRichTextValue) return;
  const textStyle = createDetailLinkTextStyle_();
  DETAIL_LINK_FIELDS_.forEach(function (spec) {
    const idx = DETAIL_FIELD_ORDER.indexOf(spec[0]);
    const path = metadata[spec[1]];
    const url = metadata[spec[2]];
    if (idx >= 0 && path && url) {
      sheet.getRange(rowIndex, startCol + idx)
        .setRichTextValue(buildDetailLinkRichText_(path, url, textStyle));
    }
  });
}

// Menulis RichText hyperlink secara batch per run kolom untuk menghindari N+1 RPC saat bulk.
function applyDetailRichTextLinksBulk_(sheet, startRow, startCol, metadataList) {
  if (!SpreadsheetApp.newRichTextValue || !metadataList.length) return;
  if (metadataList.length === 1) {
    applyDetailRichTextLinks_(sheet, startRow, startCol, metadataList[0]);
    return;
  }
  const textStyle = createDetailLinkTextStyle_();
  DETAIL_LINK_FIELDS_.forEach(function (spec) {
    const idx = DETAIL_FIELD_ORDER.indexOf(spec[0]);
    if (idx < 0) return;
    const col = startCol + idx;
    let runStart = 0;
    let runValues = [];

    function flushRun_() {
      if (!runValues.length) return;
      if (runValues.length === 1) {
        sheet.getRange(runStart, col).setRichTextValue(runValues[0][0]);
      } else {
        sheet.getRange(runStart, col, runValues.length, 1).setRichTextValues(runValues);
      }
      runStart = 0;
      runValues = [];
    }

    for (let i = 0; i < metadataList.length; i++) {
      const meta = metadataList[i];
      const path = meta[spec[1]];
      const url = meta[spec[2]];
      if (path && url) {
        if (!runValues.length) runStart = startRow + i;
        runValues.push([buildDetailLinkRichText_(path, url, textStyle)]);
      } else {
        flushRun_();
      }
    }
    flushRun_();
  });
}

// Penulis sel detail terpadu (dipakai append/bulk/update). Membangun nilai+format
// via batchUpdate updateCells untuk semua baris sekaligus, lalu menerapkan RichText
// pada kolom FC/laci/folder per batch kolom.
function writeDetailRows_(sheet, startRow, startCol, metadataList) {
  const rowsData = metadataList.map(function (meta) {
    const rowVals = buildDetailRowValues_(meta);
    const values = [];
    for (let c = 0; c < DETAIL_FIELD_ORDER.length; c++) {
      values.push(buildDetailCellData_(DETAIL_FIELD_ORDER[c], rowVals[c] || '', meta));
    }
    return { values: values };
  });

  Sheets.Spreadsheets.batchUpdate({
    requests: [{
      updateCells: {
        rows: rowsData,
        fields: 'userEnteredValue,userEnteredFormat.wrapStrategy,userEnteredFormat.verticalAlignment,userEnteredFormat.borders,userEnteredFormat.numberFormat,userEnteredFormat.textFormat',
        range: {
          sheetId: sheet.getSheetId(),
          startRowIndex: startRow - 1,
          endRowIndex: startRow - 1 + metadataList.length,
          startColumnIndex: startCol - 1,
          endColumnIndex: startCol - 1 + DETAIL_FIELD_ORDER.length
        }
      }
    }]
  }, sheet.getParent().getId());

  applyDetailRichTextLinksBulk_(sheet, startRow, startCol, metadataList);
}

function collectPersistedArchiveItemNumbers_(sheet) {
  const data = getDetailDataValues_(sheet);
  if (!data) return [];
  const itemCol = data.columnMap.nomor_item_arsip || (DETAIL_FALLBACK_START_COL + DETAIL_ITEM_NUMBER_OFFSET);
  const pairs = [];
  data.values.forEach(function (row, index) {
    const metadata = {};
    DETAIL_FIELD_ORDER.forEach(function (field, fallbackIndex) {
      const col = data.columnMap[field] || (DETAIL_FALLBACK_START_COL + fallbackIndex);
      metadata[field] = row[col - 1];
    });
    const itemNumber = String(row[itemCol - 1] || '').trim();
    if (!itemNumber && !isPersistedArchiveDetailRow_(metadata)) return;
    if (!itemNumber) {
      throw new Error('Baris arsip ' + (DETAIL_DATA_START_ROW + index) + ' tidak memiliki Nomor Item Arsip.');
    }
    pairs.push({
      rowNumber: DETAIL_DATA_START_ROW + index,
      nomor_item_arsip: itemNumber
    });
  });
  return pairs;
}
