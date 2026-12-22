'use strict';

const assert = require('node:assert/strict');
const { integrationTest, createStubber } = require('./integration-helpers.js');

const activity = { spreadsheet_file_id: 'spreadsheet' };
const note = 'Keterangan Petunjuk Pengisian';

function withSheet(run, noteRow = DETAIL_NOTE_FALLBACK_ROW) {
  const stubs = createStubber();
  const ss = { getId: () => 'spreadsheet', getUrl: () => 'url' };
  const blank = () => Array(16).fill('');
  const rows = Array.from({ length: noteRow || 10 }, blank);
  rows[DETAIL_HEADER_ROW - 1][2] = 'No Berkas';
  if (noteRow) rows[noteRow - 1][1] = note;
  const sheet = {
    getParent: () => ss,
    getName: () => 'Detail',
    getLastRow: () => rows.reduce((last, row, i) => row.some(cell => cell !== '') ? i + 1 : last, 0),
    getLastColumn: () => 16,
    getMaxRows: () => rows.length,
    insertRowsBefore: (index, count) => rows.splice(index - 1, 0, ...Array.from({ length: count }, blank)),
    insertRowBefore: index => sheet.insertRowsBefore(index, 1),
    insertRowsAfter: (index, count) => sheet.insertRowsBefore(index + 1, count),
    deleteRow: index => rows.splice(index - 1, 1),
    getRange(row, col, height, width) {
      assert.ok(row > 0 && row + height - 1 <= rows.length && height > 0);
      const cells = rows.slice(row - 1, row - 1 + height).map(r => r.slice(col - 1, col - 1 + width));
      const read = transform => cells.map(r => r.map(transform));
      const values = () => read(cell => cell?.formula || cell?.getLinkUrl ? '' : cell);
      return {
        getValues: values,
        getDisplayValues: values,
        getFormulas: () => read(cell => cell?.formula || ''),
        getRichTextValues: () => read(cell => cell?.getLinkUrl ? cell : null),
        isBlank: () => cells.every(r => r.every(cell => cell === '')),
        setBorder() {}
      };
    }
  };
  try {
    invalidateNoteRowCache_(sheet);
    stubs.stub(SpreadsheetApp, 'flush', () => {});
    stubs.stub(global, 'openSpreadsheetById_', () => ss);
    stubs.stub(global, 'ensureDetailSheet_', () => sheet);
    stubs.stub(global, 'findExistingDetailSheet_', () => sheet);
    stubs.stub(global, 'orderSavedDetailRow_', (_sheet, _activity, _sub, _metadata, rowNumber) => ({ rowNumber }));
    stubs.stub(global, 'writeDetailRows_', (target, first, col, items) => {
      assert.equal(target, sheet);
      assert.equal(col, 3);
      items.forEach((item, index) => {
        const row = rows[first - 1 + index];
        assert.deepEqual(row, blank());
        row[col - 1] = item.no_berkas;
      });
    });
    run(sheet, rows);
  } finally {
    invalidateNoteRowCache_(sheet);
    stubs.restore();
  }
}

integrationTest('Simpan tunggal hanya mengisi celah yang benar-benar kosong', () => {
  withSheet((_sheet, rows) => {
    rows[8][14] = { getLinkUrl: () => 'https://drive.google.com/open?id=arsip' };
    rows[9][6] = new Date('2026-12-21');
    rows[10][3] = 1;
    rows[11][2] = 0;
    rows[12][7] = false;
    rows[13][14] = { formula: '=IF(TRUE,"","")' };
    rows[14][10] = 'Kabinet';
    rows[16][5] = 'Sudah ada';
    const result = SpreadsheetService.appendArchiveRow(activity, {}, { no_berkas: 'baru' });
    assert.equal(result.rowNumber, 16);
    assert.equal(rows[16][5], 'Sudah ada');
    assert.equal(rows.length, 34);
  });
});

integrationTest('Nomor otomatis memeriksa data lama sebelum menyalin berkas dan tidak memakai pratinjau usang', () => {
  const stubs = createStubber();
  try {
    stubs.stub(global, 'requireAuth_', () => ({}));
    stubs.stub(global, '_resolveArchiveContext_', () => ({ config: { fields: [] }, activity: {}, subActivity: {} }));
    stubs.stub(DriveService, 'getFileFromInput', () => ({ getId: () => 'src', getName: () => 'uji.pdf' }));
    stubs.stub(AuthService, 'getCurrentUser', () => ({ username: 'uji' }));
    stubs.stub(ArchiveController, '_prepareMetadata', payload => ({ ...payload.metadata }));
    stubs.stub(SpreadsheetService, 'listExistingItemNumbers', () => [{ rowNumber: 9, nomor_item_arsip: '01' }]);
    stubs.stub(global, 'findExistingDetailSheet_', () => ({}));
    stubs.stub(global, 'getArchiveSpreadsheetId_', () => 'book');
    stubs.stub(global, 'openSpreadsheetById_', () => ({}));
    const values = [['01', 'Surat', 'tautan-1'], ['', '', 'tautan-2'], ['08', '', '']];
    stubs.stub(global, 'getDetailDataValues_', () => ({
      columnMap: { nomor_item_arsip: 1, uraian_informasi_item: 2, lokasi_simpan: 3 }, values
    }));
    const payload = { metadata: { nomor_item_arsip: '01', _nomor_item_arsip_mode: 'AUTO' } };
    assert.throws(() => ArchiveController.archiveStep_validate(payload), /Baris arsip 10/);
    values[1][0] = '02';
    const result = ArchiveController.archiveStep_validate(payload);
    assert.equal(result.metadata.nomor_item_arsip, '09');
    assert.equal(result.autoItemNumber, true);
    payload.metadata._nomor_item_arsip_mode = 'MANUAL';
    assert.throws(() => ArchiveController.archiveStep_validate(payload), /sudah digunakan/);
  } finally { stubs.restore(); }
});

integrationTest('Riwayat yang menunjuk baris milik file lain tidak menghapus log atau file', () => {
  const stubs = createStubber();
  try {
    const log = { activity_id: 'A', sub_activity_id: 'S', final_file_id: 'file', spreadsheet_row_number: 10 };
    stubs.stub(ConfigRepository, 'getArchiveLog', () => log);
    stubs.stub(CacheHelper, 'getConfig', () => ({
      activities: [{ activity_id: 'A' }], subActivities: [{ activity_id: 'A', sub_activity_id: 'S' }]
    }));
    stubs.stub(SpreadsheetService, 'deleteArchiveRowAndReorder', () => null);
    stubs.stub(ConfigRepository, 'deleteArchiveLog', () => assert.fail('Log tidak boleh dihapus'));
    stubs.stub(DriveApp, 'getFileById', () => assert.fail('Berkas tidak boleh dibuang'));
    const remove = () => ArchiveController._deleteArchiveCore_({ year: 2026, archiveId: 'uji' });
    assert.throws(remove, /File dan riwayat dipertahankan/);
    log.final_file_id = '';
    assert.throws(remove, /ID berkas tidak tersedia/);
  } finally { stubs.restore(); }
});

integrationTest('Impor massal melewati celah dan menyisakan satu baris sebelum petunjuk', () => {
  withSheet((sheet, rows) => {
    rows[8][5] = 'Awal';
    rows[31][14] = { getLinkUrl: () => 'https://drive.google.com/open?id=arsip' };
    const results = SpreadsheetService.appendArchiveRowsBulk(activity, {}, [{ no_berkas: 2 }, { no_berkas: 3 }]);
    assert.deepEqual(results.map(result => result.rowNumber), [33, 34]);
    assert.equal(findNoteRow_(sheet), 36);
    assert.ok(rows[34].every(cell => cell === ''));
    assert.equal(rows[35][1], note);
  });
});

integrationTest('Rumus kosong yang menempel pada petunjuk tetap terlindungi', () => {
  withSheet((sheet, rows) => {
    rows[32][15] = { formula: '=""' };
    const results = SpreadsheetService.appendArchiveRowsBulk(activity, {}, [{ no_berkas: 2 }]);
    assert.equal(results[0].rowNumber, 34);
    assert.equal(rows[32][15].formula, '=""');
    assert.equal(findNoteRow_(sheet), 36);
    assert.ok(rows[34].every(cell => cell === ''));
  });
});

integrationTest('Tanpa petunjuk, penulisan menambah kapasitas setelah data terakhir', () => {
  withSheet((_sheet, rows) => {
    rows[8][3] = 4;
    rows[9][14] = { formula: '=""' };
    const result = SpreadsheetService.appendArchiveRow(activity, {}, { no_berkas: 5 });
    assert.equal(result.rowNumber, 11);
    assert.equal(rows.length, 11);
  }, null);
});

integrationTest('Hapus satu baris tidak mengubah nomor setelah celah atau menghapus petunjuk', () => {
  withSheet((_sheet, rows) => {
    rows[8][5] = 'Dihapus';
    rows[10][3] = 7;
    rows[11][2] = 9;
    rows[11][14] = { getLinkUrl: () => 'https://drive.google.com/open?id=arsip' };
    rows[12][3] = { formula: '=7+1' };
    assert.equal(SpreadsheetService.deleteArchiveRowAndReorder(activity, {}, 9), 9);
    assert.equal(rows[9][3], 7);
    assert.equal(rows[10][2], 9);
    assert.equal(rows[11][3].formula, '=7+1');
    assert.equal(SpreadsheetService.deleteArchiveRowAndReorder(activity, {}, 33), null);
    assert.equal(rows[32][1], note);
  });
});
