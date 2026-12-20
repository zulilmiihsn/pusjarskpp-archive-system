'use strict';

/** @private Operasi tulis, hapus, dan manajemen sheet detail arsip. */
const SpreadsheetArchiveWriteImpl_ = {
  getNextItemNumber: function (activity, subActivity) {
    try {
      const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
      const sheet = findExistingDetailSheet_(ss, subActivity);
      if (!sheet) {
        throw new Error('Sheet detail "' + getMappedDetailSheetName_(subActivity) + '" tidak ditemukan pada spreadsheet kegiatan.');
      }

      const pairs = collectPersistedArchiveItemNumbers_(sheet);
      return getNextArchiveItemNumberFromValues_(pairs.map(function (pair) {
        return pair.nomor_item_arsip;
      }));
    } catch (e) {
      throw new Error('Gagal menentukan Nomor Item Arsip berikutnya: ' + (e.message || e));
    }
  },

  appendArchiveRow: function (activity, subActivity, metadata) {
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
    const sheet = ensureDetailSheet_(ss, activity, subActivity);
    const rowIndex = findWritableDetailRow_(sheet);
    const startCol = getDetailStartColumn_(sheet);

    const result = {
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      sheetName: sheet.getName(),
      rowNumber: rowIndex
    };
    const url = metadata._lokasi_simpan_url;
    try {
      writeDetailRows_(sheet, rowIndex, startCol, [metadata]);
      SpreadsheetApp.flush();
    } catch (error) {
      // Google dapat menerima batch sebelum koneksi putus atau pemformatan gagal.
      // Jangan mengulang penulisan atau membuang file jika hasilnya belum pasti.
      console.warn('appendArchiveRow: ' + error.message);
      let located = 0;
      try {
        if (url) located = locateDetailRowByUrl_(sheet, url);
      } catch (readError) {
        console.warn('Verifikasi detail gagal: ' + readError.message);
      }
      if (!located) {
        const uncertain = new Error('File dipertahankan. Status penyimpanan belum pasti. Periksa lembar detail sebelum mengirim ulang.');
        uncertain.errorCode = 'ARCHIVE_WRITE_UNCERTAIN';
        throw uncertain;
      }
      result.rowNumber = located;
      result.warning = 'Detail sudah tercatat. Periksa format baris.';
    }
    const order = orderSavedDetailRow_(sheet, activity, subActivity, metadata, result.rowNumber);
    result.rowNumber = order.rowNumber;
    result.warning = [result.warning, order.warning].filter(Boolean).join(' ');
    return result;
  },

  appendArchiveRowsBulk: function (activity, subActivity, metadataList) {
    if (!metadataList || metadataList.length === 0) return [];
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
    const sheet = ensureDetailSheet_(ss, activity, subActivity);
    const startCol = getDetailStartColumn_(sheet);
    const checkCol = startCol + DETAIL_WRITABLE_CHECK_OFFSET;

    const noteRow = findNoteRow_(sheet) || sheet.getLastRow() + 1;
    let lastFilledRow = DETAIL_DATA_START_ROW - 1;

    const numCheckRows = noteRow - DETAIL_DATA_START_ROW;
    if (numCheckRows > 0) {
      const checkValues = sheet.getRange(DETAIL_DATA_START_ROW, checkCol, numCheckRows, 1).getValues();
      for (let i = numCheckRows - 1; i >= 0; i--) {
        if (String(checkValues[i][0]).trim() !== '') {
          lastFilledRow = DETAIL_DATA_START_ROW + i;
          break;
        }
      }
    }

    const rowIndex = lastFilledRow + 1;
    const blanksAvailable = noteRow - rowIndex;
    const numRows = metadataList.length;

    if (blanksAvailable < numRows) {
      sheet.insertRowsBefore(noteRow, numRows - blanksAvailable);
      invalidateNoteRowCache_(sheet);
    }

    writeDetailRows_(sheet, rowIndex, startCol, metadataList);
    SpreadsheetApp.flush();

    return metadataList.map(function (meta, i) {
      return {
        spreadsheetId: ss.getId(),
        spreadsheetUrl: ss.getUrl(),
        sheetName: sheet.getName(),
        rowNumber: rowIndex + i
      };
    });
  },

  updateArchiveRow: function (activity, subActivity, rowIndex, metadata) {
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
    const sheet = ensureDetailSheet_(ss, activity, subActivity);
    const startCol = getDetailStartColumn_(sheet);

    writeDetailRows_(sheet, rowIndex, startCol, [metadata]);
    SpreadsheetApp.flush();
    const order = orderSavedDetailRow_(sheet, activity, subActivity, metadata, rowIndex);

    return {
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      sheetName: sheet.getName(),
      rowNumber: order.rowNumber,
      warning: order.warning
    };
  },

  ensureSubActivitySheet: function (activity, subActivity) {
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
    const sheet = ensureDetailSheet_(ss, activity, subActivity);
    return {
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      sheetName: sheet.getName()
    };
  },

  deleteArchiveRowAndReorder: function (activity, subActivity, rowNumber, fileId) {
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
    const sheet = ensureDetailSheet_(ss, activity, subActivity);

    const targetRow = fileId ? locateDetailRowByUrl_(sheet, fileId) : rowNumber;

    if (!targetRow || targetRow < DETAIL_DATA_START_ROW) return null;

    try {
      sheet.deleteRow(targetRow);
      invalidateNoteRowCache_(sheet);
    } catch (e) {
      console.warn('deleteArchiveRowAndReorder failed: ' + (e.message || e));
      return null;
    }

    // Pertahankan nomor_item_arsip baris terisi agar sinkron dengan nama file di Drive;
    // hanya bersihkan kolom nomor pada baris kosong hingga baris catatan.
    const noteRow = findNoteRow_(sheet) || sheet.getLastRow() + 1;
    const maxRows = Math.max(noteRow - DETAIL_DATA_START_ROW, 0);

    if (maxRows > 0) {
      const startCol = getDetailStartColumn_(sheet);
      const itemNumberCol = startCol + DETAIL_ITEM_NUMBER_OFFSET;
      const writableCol = startCol + DETAIL_WRITABLE_CHECK_OFFSET;

      const firstBlank = findFirstBlankInRange_(sheet, DETAIL_DATA_START_ROW, noteRow - 1, writableCol);
      const filledRowsCount = firstBlank ? (firstBlank - DETAIL_DATA_START_ROW) : maxRows;

      const blankRowsCount = maxRows - filledRowsCount;
      if (blankRowsCount > 0) {
        sheet.getRange(DETAIL_DATA_START_ROW + filledRowsCount, itemNumberCol, blankRowsCount, 1).clearContent();
        sheet.getRange(DETAIL_DATA_START_ROW + filledRowsCount, startCol, blankRowsCount, 1).clearContent();
      }
    }

    return targetRow;
  },

  renameSubActivitySheet: function (activity, oldName, newName, subActivity) {
    if (!oldName || !newName || oldName === newName) return false;
    const ss = openSpreadsheetById_(getArchiveSpreadsheetId_(activity, subActivity));
    const safeOldName = normalizeSheetName_(oldName);
    const safeNewName = normalizeSheetName_(newName);

    const sheet = ss.getSheetByName(oldName) || ss.getSheetByName(safeOldName);
    if (!sheet) return false;

    if (ss.getSheetByName(newName) || ss.getSheetByName(safeNewName)) return false;

    try {
      sheet.setName(safeNewName);
      return true;
    } catch (e) {
      console.error('SpreadsheetService.renameSubActivitySheet failed: ' + e.message);
      return false;
    }
  }
};
