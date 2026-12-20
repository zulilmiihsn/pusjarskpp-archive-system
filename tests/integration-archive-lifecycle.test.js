'use strict';

const assert = require('node:assert/strict');
const { integrationTest, makeSession, createStubber, Properties, mockFiles } = require('./integration-helpers.js');

integrationTest('Arsip tetap utuh saat rekap gagal, hasil tulis tidak pasti, atau permintaan diulang', () => {
  const stubs = createStubber();
  const folderId = 'folder-archive-test';
  const finalId = 'file-archive-test';
  const activity = { activity_id: 'A', activity_name: 'Pelatihan' };
  const subActivity = { sub_activity_id: 'S', folder_id: folderId };
  const logs = [];
  let writes = 0;
  let trashed = 0;
  let located = 8;
  let failedBatch = false;
  const file = mockFiles[finalId] = {
    getId: () => finalId, getName: () => 'Uji.pdf', getUrl: () => 'https://example.invalid/file',
    setName: () => {}, setTrashed: () => { trashed++; }
  };
  mockFiles[folderId] = { getId: () => folderId, getName: () => 'Kelas', getParents: () => ({ hasNext: () => false }) };
  const payload = {
    _sessionId: makeSession('user'), year: '2026', archiveId: 'ARC-TEST', finalFileId: finalId,
    sourceFileId: 'source-archive-test', metadata: { nomor_item_arsip: '01', nomor_surat: 'UJI' }
  };
  try {
    stubs.stub(global, '_resolveArchiveContext_', () => ({ activity, subActivity, year: '2026', config: { fields: [] } }));
    stubs.stub(Drive.Files, 'get', (id) => ({ id, mimeType: 'application/pdf', parents: [folderId], name: 'Uji.pdf' }));
    stubs.stub(global, 'archiveRegistrationIndex_', () => ({ logs: {}, byFileId: {}, unlinkedNames: new Set() }));
    stubs.stub(global, 'getArchiveSpreadsheetId_', () => 'sheet');
    stubs.stub(global, 'openSpreadsheetById_', () => ({ getId: () => 'sheet', getUrl: () => 'url' }));
    stubs.stub(global, 'ensureDetailSheet_', () => ({ getName: () => 'Detail' }));
    stubs.stub(global, 'findWritableDetailRow_', () => 10);
    stubs.stub(global, 'getDetailStartColumn_', () => 1);
    stubs.stub(global, 'writeDetailRows_', () => { writes++; if (failedBatch) throw new Error('timeout'); });
    stubs.stub(global, 'sortDetailArchiveRows_', (_sheet, _act, _sub, skipIfOrdered) => {
      assert.equal(skipIfOrdered, true);
      return { sortedRows: 0 };
    });
    stubs.stub(global, 'locateDetailRowByUrl_', () => located);
    stubs.stub(SpreadsheetApp, 'flush', () => {});
    stubs.stub(SpreadsheetService, 'listExistingItemNumbers', () => []);
    stubs.stub(SpreadsheetService, 'getNextItemNumber', () => '01');
    stubs.stub(SpreadsheetService, 'updateRekapSummary', () => { throw new Error('rekap offline'); });
    stubs.stub(DriveService, 'fileToDto', () => ({ id: finalId }));
    stubs.stub(DriveService, 'copyToFinalFolder', () => file);
    stubs.stub(ConfigRepository, 'appendArchiveLog', (log) => logs.push(log));
    stubs.stub(CacheHelper, 'invalidate', () => {});

    _recordPendingCopy_(finalId, payload.sourceFileId);
    const originalLock = LockService.getScriptLock;
    stubs.stub(LockService, 'getScriptLock', () => ({
      hasLock: () => false,
      waitLock: () => { throw new Error('Lock timeout: another process was holding the lock for too long.'); }
    }));
    assert.throws(() => ArchiveController.archiveStep_writeAndLog(payload), { errorCode: 'ARCHIVE_LOCK_BUSY' });
    assert.ok(Properties[PENDING_COPY_PREFIX + finalId]);
    assert.deepStrictEqual([writes, trashed, logs.length], [0, 0, 0]);
    LockService.getScriptLock = originalLock;

    const saved = ArchiveController.archiveStep_writeAndLog(payload);
    assert.strictEqual(saved.status, STATUS.COMPLETED);
    assert.match(saved.warning, /Rekap belum/);
    assert.strictEqual(logs[0].spreadsheet_row_number, 10);
    assert.strictEqual(logs[0].status, STATUS.COMPLETED);
    assert.throws(() => ArchiveController.archiveStep_writeAndLog(payload), /tidak terdaftar/);
    assert.strictEqual(writes, 1);
    assert.strictEqual(trashed, 0);

    failedBatch = true;
    const legacy = ArchiveController._processArchiveInLock(payload, activity, subActivity, payload.metadata, file, {
      archiveId: 'ARC-LEGACY', year: '2026', sourceFileId: finalId, createdBy: 'user'
    });
    assert.match(legacy.logWarning, /Detail sudah tercatat/);
    assert.match(legacy.logWarning, /Rekap belum/);
    assert.strictEqual(logs[1].status, STATUS.COMPLETED);
    assert.strictEqual(writes, 2);

    located = 0;
    _recordPendingCopy_(finalId, payload.sourceFileId);
    assert.throws(() => ArchiveController.archiveStep_writeAndLog(payload), { errorCode: 'ARCHIVE_WRITE_UNCERTAIN' });
    assert.strictEqual(writes, 3);
    assert.strictEqual(trashed, 0);
    assert.strictEqual(Properties[PENDING_COPY_PREFIX + finalId], undefined);

    stubs.stub(global, 'findWritableDetailRow_', () => { throw new Error('preflight'); });
    _recordPendingCopy_(finalId, finalId);
    assert.throws(() => ArchiveController.archiveStep_writeAndLog(payload), /preflight/);
    assert.strictEqual(trashed, 0);
    _recordPendingCopy_(finalId, payload.sourceFileId);
    assert.throws(() => ArchiveController.archiveStep_writeAndLog(payload), /preflight/);
    assert.strictEqual(trashed, 1);
  } finally {
    stubs.restore();
  }
});

integrationTest('Penghapusan arsip menjaga file sumber terpisah dan tetap memperbarui log saat rekap gagal', () => {
  const stubs = createStubber();
  const changes = [];
  try {
    stubs.stub(ConfigRepository, 'getArchiveLog', () => ({
      final_file_id: 'final', source_file_id: 'source', activity_id: 'A', sub_activity_id: 'S'
    }));
    stubs.stub(ConfigRepository, 'decrementArchiveLogRows', (_, row) => changes.push(row));
    stubs.stub(ConfigRepository, 'deleteArchiveLog', (id) => changes.push(id));
    stubs.stub(CacheHelper, 'getConfig', () => ({
      activities: [{ activity_id: 'A' }], subActivities: [{ activity_id: 'A', sub_activity_id: 'S' }]
    }));
    stubs.stub(CacheHelper, 'invalidate', () => {});
    stubs.stub(SpreadsheetService, 'deleteArchiveRowAndReorder', () => 9);
    stubs.stub(SpreadsheetService, 'updateRekapSummary', () => null);
    mockFiles.final = { setTrashed: () => changes.push('final') };
    mockFiles.source = { setTrashed: () => changes.push('source') };
    const result = ArchiveController._deleteArchiveCore_({ archiveId: 'ARC-TEST', year: '2026' });
    assert.match(result.warning, /Rekap belum/);
    assert.deepStrictEqual(changes, [9, 'ARC-TEST', 'final']);
  } finally {
    stubs.restore();
  }
});

integrationTest('getHistory - paginasi membaca riwayat penuh, bukan hanya 80 terakhir', () => {
  const stubs = createStubber();
  try {
    stubs.stub(global, 'requireAuth_', () => ({ username: 'tester', role: 'admin' }));
    const historyAll = [];
    for (let i = 1; i <= 120; i++) {
      historyAll.push({
        archive_id: 'ARC-' + i, year: 2026, activity_id: 'kepemimpinan', sub_activity_id: 'sub-1', status: 'COMPLETED'
      });
    }
    stubs.stub(CacheHelper, 'getConfig', () => ({
      activities: [{ activity_id: 'kepemimpinan', activity_name: 'Kepemimpinan' }],
      subActivities: [{ sub_activity_id: 'sub-1', sub_activity_name: 'PKA Angkatan 1' }],
      history: historyAll.slice(-80).reverse().map((r) => Object.assign({}, r, {
        activity_name: 'Kepemimpinan', sub_activity_name: 'PKA Angkatan 1'
      })),
      historyAll
    }));
    const page1 = AccountController.getHistory({ year: 2026, page: 1, pageSize: 50 });
    assert.strictEqual(page1.total, 120);
    assert.strictEqual(page1.items[0].archive_id, 'ARC-120');
    assert.strictEqual(page1.items[0].activity_name, 'Kepemimpinan');
    assert.strictEqual(page1.items[0].sub_activity_name, 'PKA Angkatan 1');
    const page3 = AccountController.getHistory({ year: 2026, page: 3, pageSize: 50 });
    assert.strictEqual(page3.items.length, 20);
    assert.strictEqual(page3.items[page3.items.length - 1].archive_id, 'ARC-1');
    assert.strictEqual(page3.totalPages, 3);
  } finally {
    stubs.restore();
  }
});

integrationTest('WorkspaceController.resetWorkspace mencatat audit sebelum menghapus config', () => {
  const stubs = createStubber();
  const order = [];
  try {
    stubs.stub(global, 'requireAdmin_', () => ({ username: 'admin', displayName: 'Admin', role: 'admin' }));
    stubs.stub(global, 'auditAction_', (_, action) => order.push('audit:' + action));
    stubs.stub(SettingsController, 'resetWorkspace', () => { order.push('reset'); return { success: true, removed: 2 }; });
    stubs.stub(global, 'bumpVersion', () => order.push('bump'));
    const r = WorkspaceController.resetWorkspace({ _sessionId: 'ok' });
    assert.strictEqual(r.success, true);
    assert.deepStrictEqual(order, ['audit:WORKSPACE_RESET', 'reset', 'bump']);
  } finally {
    stubs.restore();
  }
});

integrationTest('deleteSubActivity menaikkan versi data agar cache client disegarkan', () => {
  const stubs = createStubber();
  let bumps = 0;
  try {
    stubs.stub(global, 'requireAdmin_', () => ({ username: 'admin', displayName: 'Admin', role: 'admin' }));
    stubs.stub(global, 'auditAction_', () => {});
    stubs.stub(global, 'bumpVersion', () => { bumps++; });
    stubs.stub(CacheHelper, 'getConfig', () => ({
      activities: [{ activity_id: 'lain_lain', activity_name: 'Lain-lain' }],
      subActivities: [{ sub_activity_id: '07_testing', sub_activity_name: '07. Testing', folder_id: 'folder-testing', is_active: 'TRUE' }]
    }));
    stubs.stub(CacheHelper, 'invalidate', () => {});
    stubs.stub(ConfigRepository, 'deactivateSubActivity', () => 1);
    stubs.stub(SpreadsheetService, 'markRekapSubActivityInactive', () => {});
    stubs.stub(SpreadsheetService, 'reconcileGlobalArchiveNumbers', () => ({}));
    stubs.stub(WorkspaceController, 'getBootstrap', () => ({}));
    const r = SubActivityController.deleteSubActivity({ activityId: 'lain_lain', subActivityId: '07_testing', year: 2026 });
    assert.strictEqual(r.success, true);
    assert.strictEqual(bumps, 1);
  } finally {
    stubs.restore();
  }
});

integrationTest('Migrasi tidak menimpa header yang A1-nya kosong tetapi kolom lain berisi', () => {
  let writes = 0;
  const sheet = {
    getLastRow: () => 2,
    getLastColumn: () => 2,
    getRange: () => ({
      getDisplayValues: () => [['', 'kolom_lama']],
      setValues: () => { writes++; }
    })
  };
  assert.throws(() => ensureHeaders_(sheet, ['account_id', 'username']), /Header konfigurasi tidak lengkap/);
  assert.equal(writes, 0);
});

integrationTest('Tanggal spreadsheet dan jenis surat bertahan saat metadata dibuka kembali', () => {
  const stubs = createStubber();
  try {
    stubs.stub(Utilities, 'formatDate', (date, tz) => new Intl.DateTimeFormat('sv-SE', { timeZone: tz }).format(date));
    const row = DETAIL_FIELD_ORDER.map((key) => ({
      tanggal: new Date('2026-12-17T16:00:00Z'),
      uraian_informasi_item: 'No. Surat: 16/2026\nJenis Naskah: Surat Keluar\nUraian: Undangan'
    }[key] || ''));
    const meta = extractMetadataFromRow_(row, 'Asia/Makassar');
    assert.equal(meta.tanggal, '2026-12-18');
    assert.equal(meta.jenis_naskah, 'Surat Keluar');
    const values = buildDetailRowValues_({ tanggal: '2026-12-18', tanggal_naskah: '2026-12-17' });
    assert.equal(values[DETAIL_FIELD_ORDER.indexOf('tanggal')], '2026-12-18');
  } finally {
    stubs.restore();
  }
});
