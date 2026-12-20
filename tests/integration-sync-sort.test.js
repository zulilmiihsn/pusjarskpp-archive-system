'use strict';

const assert = require('node:assert/strict');
const { integrationTest, makeSession, createStubber, mockFiles } = require('./integration-helpers.js');

integrationTest('Pemeriksaan otomatis mendeteksi perubahan folder tanpa mengambil lock penulisan', () => {
  const stubs = createStubber();
  try {
    const activity = { activity_id: 'A', target_folder_id: 'root' };
    mockFiles.root = { getId: () => 'root' };
    const sub = { folder_id: 'F', sub_activity_name: 'Kelas', folder_path: 'Tahun > Kelas', is_active: true };
    stubs.stub(CacheHelper, 'getConfig', () => ({ activities: [activity] }));
    stubs.stub(ConfigRepository, 'getSubActivitiesForSync', () => [sub]);
    stubs.stub(global, 'buildSyncSubActivityEntries_', () => [{
      folder: { getId: () => 'F', getName: () => 'Kelas' }, folderPath: 'Kelas'
    }]);
    stubs.stub(LockService, 'getScriptLock', () => { throw new Error('Lock tidak boleh diminta'); });
    const request = { year: '2026', activityId: 'A', _sessionId: makeSession('user'), checkOnly: true };
    assert.strictEqual(SubActivityController.syncSubActivities(request).needsSync, false);
    sub.sub_activity_name = 'Nama lama';
    assert.strictEqual(SubActivityController.syncSubActivities(request).needsSync, true);
    assert.throws(() => SubActivityController.syncSubActivities({ ...request, _sessionId: '' }), /Sesi/);
    assert.throws(() => SubActivityController.syncSubActivities({ ...request, checkOnly: false }), /Lock tidak boleh/);
  } finally {
    stubs.restore();
  }
});

integrationTest('Sinkronisasi menjaga folder aktif saat listing Drive terlambat atau tidak lengkap', () => {
  const stubs = createStubber();
  try {
    stubs.stub(Drive.Files, 'list', ({ fields }) => {
      assert.ok(fields.includes('incompleteSearch'));
      return { incompleteSearch: true, files: [] };
    });
    assert.throws(() => listAllChildren_('trashed = false'), /belum lengkap/);
    const folder = (id, parent) => ({
      getId: () => id,
      isTrashed: () => id === 'trash',
      getParents() {
        let current = parent;
        return { hasNext: () => !!current, next: () => { const p = current; current = null; return p; } };
      }
    });
    stubs.stub(DriveApp, 'getFolderById', (id) => {
      if (id === 'offline') throw new Error('Drive offline');
      return folder(id, folder('group', folder('root')));
    });
    const subs = ['live', 'nested', 'offline', 'trash'].map((folder_id) => ({ folder_id, is_active: true }));
    const removed = [];
    stubs.stub(ConfigRepository, 'deactivateSubActivityRows', (_year, _activityId, ids) => removed.push(...ids));
    stubs.stub(SpreadsheetService, 'markRekapSubActivityInactive', () => {});
    _syncDeactivateMissing_('2026', { target_folder_id: 'root' }, subs, ['live']);
    assert.deepStrictEqual(removed, ['trash']);
  } finally {
    stubs.restore();
  }
});

integrationTest('cleanupAllOrphanedSheets hanya hapus sheet yatim kosong dan jaga sheet aktif/berisi data', () => {
  const stubs = createStubber();
  const deleted = [];
  const removedRows = [];
  let reconciled = 0;
  let mockSs = null;
  const makeMockSheet = (name, hasData) => ({
    getName: () => name,
    getParent: () => mockSs,
    getLastRow: () => (name === REKAP_SHEET_NAME ? 14 : hasData ? 10 : 0),
    getLastColumn: () => (name === REKAP_SHEET_NAME || hasData ? 14 : 0),
    getMaxRows: () => 20,
    getMaxColumns: () => 16,
    getImages: () => (name === 'Gambar' ? [{}] : []),
    getCharts: () => [],
    getDrawings: () => [],
    deleteRow: (row) => removedRows.push(row),
    getRange: (r, _c, nr, nc) => ({
      isBlank: () => !hasData,
      getValues: () => {
        if (name === REKAP_SHEET_NAME && r === REKAP_DATA_START_ROW && nc === 16) {
          const values = Array.from({ length: nr }, () => new Array(nc).fill(''));
          values[0][15] = 0;
          values[1][15] = false;
          values[2][15] = 'nonaktif';
          return values;
        }
        if (r === DETAIL_HEADER_ROW) {
          return [['', 'No Berkas', 'Nomor Item', 'Kode', 'Uraian Informasi Item', 'Tanggal', 'Tingkat', 'Jumlah', 'Satuan', 'Cabinet', 'Laci', 'Folder', 'Akses', 'Lokasi Simpan']];
        }
        if (!hasData) return Array.from({ length: nr || 1 }, () => new Array(nc || 14).fill(''));
        return [new Array(nc || 14).fill('').map((_, idx) => (idx === 6 ? 'Surat Penting' : ''))];
      },
      getDisplayValue: () => '',
      getDisplayValues: () => Array.from({ length: nr || 1 }, () => new Array(nc || 14).fill('')),
      getNotes: () => Array.from({ length: nr || 1 }, (_, i) => new Array(nc || 14).fill(
        name === 'Catatan' || (name === REKAP_SHEET_NAME && nc === 16 && r + i === 11) ? 'Catatan penting' : ''
      )),
      getFormulas: () => Array.from({ length: nr || 1 }, (_, i) => new Array(nc || 14).fill(
        name === REKAP_SHEET_NAME && nc === 16 && r + i === 12 ? '=IF(TRUE,"","")' : ''
      ))
    })
  });
  try {
    const sheets = [
      makeMockSheet(REKAP_SHEET_NAME, false),
      makeMockSheet('Sheet Aktif', false),
      makeMockSheet('Sheet Yatim Berisi', true),
      makeMockSheet('Catatan', false),
      makeMockSheet('Gambar', false),
      makeMockSheet('Sheet Manual', false),
      makeMockSheet('Sheet Yatim Kosong', false)
    ];
    mockSs = {
      getId: () => 'ss-clean-1',
      getSheets: () => sheets,
      getSheetByName: (n) => sheets.find((s) => s.getName() === n) || null,
      deleteSheet: (s) => {
        deleted.push(s.getName());
        const idx = sheets.indexOf(s);
        if (idx >= 0) sheets.splice(idx, 1);
      }
    };
    stubs.stub(CacheHelper, 'getConfig', () => ({ activities: [{ activity_id: 'lain_lain', spreadsheet_file_id: 'ss-clean-1' }] }));
    stubs.stub(CacheHelper, 'invalidate', () => {});
    stubs.stub(SpreadsheetService, 'reconcileRekapSubActivities', (activity, subs) => {
      assert.strictEqual(activity.activity_id, 'lain_lain');
      assert.strictEqual(subs.length, 1);
      reconciled++;
    });
    stubs.stub(ConfigRepository, 'getSubActivitiesForSync', (_year, activityId) => {
      assert.strictEqual(activityId, 'lain_lain');
      return [
        { activity_id: 'lain_lain', sub_activity_id: 'sub2', target_sheet_name: 'Sheet Manual', is_active: 'FALSE', inactive_reason: SUB_ACTIVITY_INACTIVE_REASON.MANUAL, rekap_row_number: 13 },
        { activity_id: 'lain_lain', sub_activity_id: 'sub1', target_sheet_name: 'Sheet Aktif', is_active: 'TRUE', spreadsheet_file_id: 'ss-clean-1' }
      ];
    });
    stubs.stub(SpreadsheetApp, 'openById', () => mockSs);

    const res = SpreadsheetService.cleanupAllOrphanedSheets('2026');
    assert.strictEqual(res.success, true);
    assert.deepStrictEqual(res.removedSheets, ['Sheet Yatim Kosong']);
    assert.strictEqual(res.skippedNonEmptySheets, 3);
    assert.deepStrictEqual(removedRows, [14]);
    assert.strictEqual(res.removedRows, 1);
    assert.strictEqual(reconciled, 1);
    assert.deepStrictEqual(deleted, ['Sheet Yatim Kosong']);
  } finally {
    stubs.restore();
  }
});

integrationTest('Pengurutan terpisah hanya untuk admin dan memakai tab dari pemetaan', () => {
  const stubs = createStubber();
  try {
    const sheet = {};
    const activity = { activity_id: 'A', spreadsheet_file_id: 'book' };
    const subActivity = { activity_id: 'A', sub_activity_id: 'S', folder_id: 'folder', target_sheet_name: 'Kutim' };
    const config = { activities: [activity], subActivities: [subActivity] };
    const savedSorts = [];
    stubs.stub(global, '_resolveArchiveContext_', () => ({ config, year: 2026, activity, subActivity }));
    stubs.stub(global, 'openSpreadsheetById_', (id) => {
      assert.equal(id, 'book');
      return { getSheetByName: (name) => { assert.equal(name, 'Kutim'); return sheet; } };
    });
    stubs.stub(global, 'sortDetailArchiveRows_', (sheetToSort, a, s) => {
      savedSorts.push([sheetToSort, a, s]);
      return { sortedRows: 2 };
    });
    stubs.stub(global, 'auditAction_', () => {});
    stubs.stub(CacheHelper, 'invalidate', () => {});
    const payload = { year: 2026, activityId: 'A', subActivityId: 'S', spreadsheetId: 'other', sheetName: 'Other' };
    assert.throws(() => SubActivityController.sortSubActivityByDate({ ...payload, _sessionId: makeSession('user') }), /admin/i);
    assert.equal(savedSorts.length, 0);
    assert.deepEqual(SubActivityController.sortSubActivityByDate({ ...payload, _sessionId: makeSession('admin') }), { sortedRows: 2 });
    assert.deepEqual(savedSorts, [[sheet, activity, subActivity]]);
  } finally {
    stubs.restore();
  }
});

integrationTest('Urutan tanggal memindahkan baris utuh dan memperbarui posisi berdasarkan ID Drive', () => {
  const stubs = createStubber();
  const a = 'a'.repeat(27);
  const b = 'b'.repeat(27);
  const first = ['01', 'Surat awal', new Date('2026-12-18'), 'https://drive.google.com/file/d/' + a + '/view'];
  const second = ['02', 'Surat berikut', new Date('2026-10-18'), 'https://drive.google.com/file/d/' + b + '/view'];
  const rows = [first, second];
  let sorted = 0;
  /** @type {unknown[]} */
  let pointers;
  const sheet = {
    getLastColumn: () => 4,
    getParent: () => ({ getId: () => 'book' }),
    getRange(start, column, count, width) {
      return {
        getDisplayValues: () => rows.slice(0, count).map((row) => [String(row[column - 1])]),
        getValues: () => rows.slice(0, count).map((row) => [row[column - 1]]),
        getRichTextValues: () => rows.slice(0, count).map((row) => [{ getLinkUrl: () => row[column - 1] }]),
        getFormulas: () => rows.slice(0, count).map(() => ['']),
        sort(order) {
          assert.deepEqual([start, column, count, width], [DETAIL_DATA_START_ROW, 1, rows.length, 4]);
          assert.deepEqual(order, [{ column: 3, ascending: true }, { column: 1, ascending: true }]);
          sorted++;
          rows.sort((left, right) => Number(left[2]) - Number(right[2]));
        }
      };
    }
  };
  try {
    stubs.stub(global, 'findNoteRow_', () => DETAIL_DATA_START_ROW + rows.length);
    stubs.stub(global, 'getDetailColumnMap_', () => ({ nomor_item_arsip: 1, uraian_informasi_item: 2, tanggal: 3, lokasi_simpan: 4 }));
    stubs.stub(SpreadsheetApp, 'flush', () => {});
    stubs.stub(ConfigRepository, 'updateArchiveLogRowPointers', (book, activity, sub, map) => {
      pointers = [book, activity, sub, [...map]];
    });
    const activity = { activity_id: 'A' };
    const subActivity = { sub_activity_id: 'S' };
    const thirdId = 'c'.repeat(27);
    const third = ['03', 'Surat di antara', new Date('2026-11-18'), 'https://drive.google.com/file/d/' + thirdId + '/view'];
    assert.equal(sortDetailArchiveRows_(sheet, activity, subActivity).sortedRows, 2);
    assert.deepEqual(rows, [second, first]);
    assert.deepEqual(pointers, ['book', 'A', 'S', [[b, DETAIL_DATA_START_ROW], [a, DETAIL_DATA_START_ROW + 1]]]);
    assert.equal(locateDetailRowByUrl_(sheet, a), DETAIL_DATA_START_ROW + 1);
    assert.deepEqual(sortDetailArchiveRows_(sheet, activity, subActivity, true), { sortedRows: 0 });
    assert.equal(sorted, 1);

    stubs.stub(global, 'openSpreadsheetById_', () => ({ getId: () => 'book', getUrl: () => 'url' }));
    stubs.stub(global, 'ensureDetailSheet_', () => sheet);
    sheet.getName = () => 'Kutim';
    stubs.stub(global, 'findWritableDetailRow_', () => DETAIL_DATA_START_ROW + rows.length);
    stubs.stub(global, 'getDetailStartColumn_', () => 1);
    stubs.stub(global, 'writeDetailRows_', (target, rowNumber, startColumn, metadata) => {
      assert.equal(target, sheet);
      assert.equal(rowNumber, DETAIL_DATA_START_ROW + 2);
      assert.equal(startColumn, 1);
      assert.equal(metadata[0]._lokasi_simpan_url, third[3]);
      rows.push(third);
    });
    const order = SpreadsheetService.appendArchiveRow(
      { ...activity, spreadsheet_file_id: 'book' }, subActivity, { _lokasi_simpan_url: third[3] }
    );
    assert.equal(order.rowNumber, DETAIL_DATA_START_ROW + 1);
    assert.deepEqual(rows, [second, third, first]);
    assert.deepEqual(pointers[3], [
      [b, DETAIL_DATA_START_ROW], [thirdId, DETAIL_DATA_START_ROW + 1], [a, DETAIL_DATA_START_ROW + 2]
    ]);
    assert.equal(sorted, 2);
    second[3] = '';
    assert.match(sortDetailArchiveRows_(sheet, activity, subActivity).warning, /baris lama/);
    assert.equal(sorted, 2);
  } finally {
    stubs.restore();
  }
});
