'use strict';

const assert = require('node:assert/strict');
const { integrationTest, createStubber } = require('./integration-helpers.js');

const fileId = 'file-1234567890123456789012345';
const completed = {
  archive_id: 'ARC-1', final_file_id: fileId, status: 'COMPLETED', year: '2026',
  activity_id: 'A', sub_activity_id: 'S', target_folder_id: 'folder',
  spreadsheet_file_id: 'book', spreadsheet_row_number: '12'
};

function runSync(logs, hasDetail, getSheets = () => []) {
  const stubs = createStubber();
  const headers = Object.keys(completed);
  const data = logs.map(log => headers.map(key => log[key]));
  const sheet = {
    getLastRow: () => 1 + data.length,
    getLastColumn: () => headers.length,
    getRange: row => ({ getDisplayValues: () => row === 1 ? [headers] : data })
  };
  const writes = [];
  const report = [];
  try {
    stubs.stub(ConfigRepository, 'getConfigSpreadsheet', () => ({ getSheetByName: () => sheet }));
    stubs.stub(global, 'openSpreadsheetById_', () => ({ getSheets }));
    stubs.stub(CacheHelper, 'getConfig', () => ({
      activities: [{ activity_id: 'A', spreadsheet_file_id: 'book' }],
      subActivities: [{ activity_id: 'A', sub_activity_id: 'S', folder_id: 'folder' }]
    }));
    stubs.stub(SpreadsheetService, 'listExistingArchiveRows', () => ({
      spreadsheetId: 'book', rows: hasDetail ? [{ rowNumber: 9, fileId, metadata: {} }] : []
    }));
    stubs.stub(Drive.Files, 'list', () => ({ files: [{ id: fileId, name: '01. Surat.pdf' }] }));
    stubs.stub(MetadataService, 'parseExistingFileName', () => ({
      nomor_item_arsip: '01', uraian_informasi_item: 'Surat'
    }));
    stubs.stub(global, 'refreshArchiveRekap_', () => { writes.push('rekap'); return {}; });
    stubs.stub(SpreadsheetService, 'appendArchiveRowsBulk', () => {
      writes.push('detail');
      return [{ spreadsheetId: 'book', rowNumber: 9 }];
    });
    stubs.stub(ConfigRepository, 'updateArchiveLogsBulk', rows => writes.push(rows[0].archiveId));
    stubs.stub(ConfigRepository, 'appendArchiveLogsBulk', rows => writes.push(rows[0].spreadsheet_row_number));
    const keys = ConfigRepository.getArchiveLogKeyMap(2026);
    const result = wsSyncExistingFilesInFolder_(2026, report);
    return { keys, result, report, writes };
  } finally {
    stubs.restore();
  }
}

integrationTest('Sinkronisasi tidak memindahkan log atau membuat detail lintas tujuan', () => {
  const failed = { ...completed, status: 'FAILED', archive_id: 'FAILED-1' };
  for (const changes of [
    { activity_id: 'B' }, { sub_activity_id: 'T' }, { target_folder_id: 'other-folder' },
    { spreadsheet_file_id: 'other-book' }, { sub_activity_id: '' }, { year: '2025' }
  ]) {
    const foreign = { ...completed, ...changes };
    for (const logs of [[foreign, failed], [failed, foreign], [foreign, completed], [completed, foreign]]) {
      for (const hasDetail of [true, false]) {
        const { result, writes, report } = runSync(logs, hasDetail);
        assert.equal(result.conflicts, 1);
        assert.equal(report[0].status, 'warning');
        assert.deepEqual(writes, []);
      }
    }
  }
});

integrationTest('ID berkas tahun lain tetap dicadangkan untuk adopsi tanpa menyalin data log', () => {
  const { keys } = runSync([{ ...completed, year: '2025', status: 'SUCCESS' }], true);
  assert.deepEqual(keys, { ['file:' + fileId]: { syncConflict: true } });
});

integrationTest('Sinkronisasi tetap memulihkan baris dan log pada tujuan yang sesuai', () => {
  const failed = { ...completed, status: 'FAILED', archive_id: 'FAILED-1' };
  const row = runSync([{ ...completed, status: 'SUCCESS' }, failed], false);
  assert.equal(row.result.repairedRows, 1);
  assert.deepEqual(row.writes, ['detail', 'rekap', 'ARC-1']);
  const log = runSync([failed], true);
  assert.equal(log.result.repairedLogs, 1);
  assert.deepEqual(log.writes, ['rekap', 9]);
  assert.equal(runSync([completed], true).result.skippedExisting, 1);
  assert.equal(runSync([], false).result.imported, 1);
});

integrationTest('Perbaikan berhenti jika tautan masih ada di tab lama atau pemeriksaan gagal', () => {
  let linkedId = fileId;
  const oldTab = {
    getLastRow: () => 9, getLastColumn: () => 2,
    getRange: row => ({
      getDisplayValues: () => row === 9 ? [['Surat']] : [['No Berkas', 'Lokasi Simpan'], ['', '']],
      getRichTextValues: () => [[{ getLinkUrl: () => 'https://drive.google.com/file/d/' + linkedId + '/view' }]],
      getFormulas: () => [['']]
    })
  };
  for (const getSheets of [() => [oldTab], () => { throw new Error('Tidak dapat membaca tab'); }]) {
    const { result, writes } = runSync([completed], false, getSheets);
    assert.equal(result.conflicts, 1);
    assert.deepEqual(writes, []);
  }
  linkedId = 'other-' + fileId;
  assert.equal(runSync([completed], false, () => [oldTab]).result.repairedRows, 1);
});
