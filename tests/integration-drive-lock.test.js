'use strict';

const assert = require('node:assert/strict');
const { integrationTest, makeSession, createStubber, Properties, mockFiles } = require('./integration-helpers.js');

integrationTest('Drive menolak pemeriksaan gagal atau tidak lengkap dan memeriksa semua halaman', () => {
  const stubs = createStubber();
  const folder = { getId: () => 'folder' };
  try {
    stubs.stub(Drive.Files, 'list', () => { throw new Error('Drive unavailable'); });
    assert.throws(() => getUniqueFileName_(folder, 'Uji.pdf'), /belum bisa diperiksa/);
    Drive.Files.list = () => ({ files: [], incompleteSearch: true });
    assert.throws(() => getUniqueFileName_(folder, 'Uji.pdf'), /belum lengkap/);
    Drive.Files.list = ({ q = '', pageToken = '' } = {}) => {
      if (q.includes('(2)')) return { files: [] };
      if (pageToken) return { files: [{ id: 'other' }] };
      return { files: [{ id: 'self' }], nextPageToken: 'next' };
    };
    assert.strictEqual(getUniqueFileName_(folder, 'Uji.pdf', 'self'), 'Uji (2).pdf');
    Drive.Files.list = () => ({ files: [{ id: 'self' }] });
    assert.strictEqual(getUniqueFileName_(folder, 'Uji.pdf', 'self'), 'Uji.pdf');
  } finally {
    stubs.restore();
  }
});

integrationTest('Lock bertingkat hanya diambil sekali dan dilepas oleh pemanggil luar walau penulisan gagal', () => {
  const stubs = createStubber();
  let held = false;
  let acquisitions = 0;
  let releases = 0;
  try {
    stubs.stub(LockService, 'getScriptLock', () => {
      let owner = false;
      return {
        hasLock: () => owner,
        waitLock() {
          if (held) throw new Error('Lock timeout');
          held = owner = true;
          acquisitions++;
        },
        releaseLock() {
          assert.ok(owner);
          held = owner = false;
          releases++;
        }
      };
    });
    assert.throws(() => withLock_(() => {
      withLock_(() => assert.ok(held));
      assert.ok(held);
      withLock_(() => { throw new Error('gagal menulis'); });
    }), /gagal menulis/);
    assert.deepStrictEqual([acquisitions, releases, held], [1, 1, false]);
    withLock_(() => assert.ok(held));
    assert.deepStrictEqual([acquisitions, releases, held], [2, 2, false]);
  } finally {
    stubs.restore();
  }
});

integrationTest('Lock gagal tidak menjalankan aksi dan retry lock tidak mengulang aksi yang gagal', () => {
  const stubs = createStubber();
  let attempts = 0;
  let runs = 0;
  try {
    stubs.stub(LockService, 'getScriptLock', () => ({
      hasLock: () => false,
      waitLock: () => { if (++attempts !== 4) throw new Error('busy'); },
      releaseLock: () => {}
    }));
    const action = () => { runs++; throw new Error('write'); };
    assert.throws(() => withLock_(action), /busy/);
    assert.strictEqual(runs, 0);
    assert.throws(() => withLock_(action), /write/);
    assert.strictEqual(runs, 1);
  } finally {
    stubs.restore();
  }
});

integrationTest('Pembersihan otomatis hanya membuang salinan baru yang terbukti tanpa log', () => {
  const stubs = createStubber();
  const trashed = [];
  const old = String(Date.now() - PENDING_COPY_TTL_MS - 1000);
  try {
    for (const id of ['copy', 'source', 'legacy', 'logged', 'unknown']) {
      mockFiles[id] = { setTrashed: () => trashed.push(id) };
      Properties[PENDING_COPY_PREFIX + id] = id === 'legacy' ? old : (id === 'source' ? 'source:' : 'copy:') + old;
    }
    stubs.stub(ConfigRepository, 'getArchiveLogByFileId', (id) => {
      if (id === 'unknown') throw new Error('offline');
      return id === 'logged' ? { archive_id: 'A' } : null;
    });
    assert.strictEqual(sweepOrphanPendingCopies_(), 1);
    assert.deepStrictEqual(trashed, ['copy']);
    assert.ok(Properties[PENDING_COPY_PREFIX + 'unknown']);
  } finally {
    stubs.restore();
  }
});

integrationTest('Status folder membedakan ID di hyperlink, rumus, nama tanpa tautan dan berkas identik', () => {
  const stubs = createStubber();
  const ids = ['d', 'e', 'f', 'g', 'h'].map((s) => s.repeat(30));
  const files = ids.map((id, i) => ({
    id, mimeType: 'application/pdf', name: 'Surat ' + i + '.pdf', sha256Checksum: i === 2 ? 'sha0' : 'sha' + i
  }));
  const rows = [0, 1, 4].map((i) => ['01', files[i].name, 'Arsip']);
  const folderId = 't'.repeat(30);
  mockFiles[folderId] = { getId: () => folderId, getName: () => 'Folder Uji', getParents: () => ({ hasNext: () => false }) };
  try {
    stubs.stub(global, 'openSpreadsheetById_', () => ({ getId: () => 'sheet', getUrl: () => 'url' }));
    stubs.stub(global, 'findExistingDetailSheet_', () => ({
      getName: () => 'Detail',
      getLastColumn: () => 15,
      getRange: () => ({
        getDisplayValues: () => rows,
        getRichTextValues: () => [[{ getLinkUrl: () => 'https://drive.google.com/file/d/' + ids[0] + '/view' }], [null], [null]],
        getFormulas: () => [[''], ['=HYPERLINK("https://drive.google.com/open?id=' + ids[1] + '";"Surat")'], ['']]
      })
    }));
    stubs.stub(global, 'findNoteRow_', () => DETAIL_DATA_START_ROW + rows.length);
    stubs.stub(global, 'getDetailColumnMap_', () => ({ nomor_item_arsip: 1, lokasi_simpan: 2, uraian_informasi_item: 3 }));
    stubs.stub(global, 'getArchiveSpreadsheetId_', () => 'sheet');
    stubs.stub(ConfigRepository, 'getArchiveLogFileIdMap', () => ({ [ids[0]]: { archive_id: 'ARC' } }));
    stubs.stub(DriveService, 'listFolderContent', () => ({ files }));
    stubs.stub(global, 'requireWithinWorkspace_', () => {});
    stubs.stub(global, '_resolveArchiveContext_', () => ({ year: 2026, activity: {}, subActivity: { folder_id: 'folder' } }));
    const payload = { _sessionId: makeSession('user'), year: 2026, activityId: 'A', subActivityId: 'S', folderId };
    const result = DriveController.listArchiveFolder(payload);
    assert.deepStrictEqual(result.files.map((f) => f.archiveState), ['REGISTERED', 'DETAIL_ONLY', 'DUPLICATE', 'MISSING', 'CHECK']);
    assert.ok(result.files.every((f) => !f.sha256Checksum));
    global.findExistingDetailSheet_ = () => null;
    assert.ok(DriveController.listArchiveFolder(payload).files.every((f) => f.archiveState === 'UNKNOWN'));
  } finally {
    stubs.restore();
  }
});

integrationTest('Pemulihan riwayat hanya mencatat satu log untuk ID berkas pada baris yang sama', () => {
  const stubs = createStubber();
  const fileId = 'x'.repeat(32);
  const folderId = 'y'.repeat(32);
  const logs = {};
  const rows = { [fileId]: { rowNumber: 12, metadata: { nomor_item_arsip: '04' } } };
  const request = { _sessionId: makeSession('user'), repairHistoryOnly: true, sourceFileId: fileId, targetFolderId: folderId };
  let writes = 0;
  try {
    stubs.stub(global, '_resolveArchiveContext_', () => ({
      year: 2026, activity: { activity_id: 'A' }, subActivity: { folder_id: folderId, sub_activity_id: 'S' }
    }));
    stubs.stub(global, 'requireWithinWorkspace_', (id, _year, roots) => {
      assert.equal(id, folderId);
      assert.deepStrictEqual(roots, [folderId]);
    });
    stubs.stub(global, 'archiveRegistrationIndex_', () => ({ logs, byFileId: rows, spreadsheetId: 'test' }));
    mockFiles[folderId] = { getName: () => 'Kelas Uji' };
    stubs.stub(Drive.Files, 'get', (id) => ({ id, parents: [folderId], name: 'Surat.pdf', mimeType: 'application/pdf' }));
    stubs.stub(ConfigRepository, 'appendArchiveLog', (log) => { writes++; logs[fileId] = log; });
    stubs.stub(SpreadsheetService, 'appendArchiveRow', () => assert.fail('Detail tidak boleh ditulis ulang'));
    stubs.stub(CacheHelper, 'invalidate', () => {});
    assert.throws(() => ArchiveController.finalizeArchive({ ...request, _sessionId: '' }), /Sesi/);
    assert.equal(ArchiveController.finalizeArchive(request).status, STATUS.COMPLETED);
    assert.equal(logs[fileId].final_file_id, fileId);
    assert.equal(logs[fileId].spreadsheet_row_number, 12);
    assert.throws(() => ArchiveController.finalizeArchive(request), /Status berkas berubah/);
    assert.equal(writes, 1);
  } finally {
    stubs.restore();
  }
});

integrationTest('Pemulihan menolak duplikat, target berpindah dan perubahan status sebelum menulis', () => {
  const stubs = createStubber();
  const info = { id: 'test-id', name: 'Surat.pdf', inTarget: true, sha256Checksum: 'test-hash' };
  const index = { logs: {}, byFileId: {}, unlinkedNames: new Set() };
  try {
    stubs.stub(global, 'archiveRegistrationIndex_', () => index);
    stubs.stub(Drive.Files, 'list', ({ pageToken }) => (pageToken
      ? { files: [{ id: 'second', sha256Checksum: 'test-hash' }] }
      : { files: [info], nextPageToken: '2' }));
    assert.throws(() => checkArchiveContent_(info, 'folder'), /identik/);
    verifyArchiveDestination_(info, 'folder', {}, {});
    index.byFileId.second = { rowNumber: 11 };
    assert.throws(() => verifyArchiveDestination_(info, 'folder', {}, {}), /identik/);
    index.byFileId[info.id] = { rowNumber: 10 };
    assert.throws(() => verifyArchiveDestination_(info, 'folder', {}, {}), /sudah tercatat/);
    info.inTarget = false;
    assert.throws(() => verifyArchiveDestination_(info, 'folder', {}, {}), /Lokasi berkas berubah/);
  } finally {
    stubs.restore();
  }
});

integrationTest('File identik bisa dicatat setelah persetujuan tanpa mengabaikan ID yang sudah tercatat', () => {
  const stubs = createStubber();
  const info = { id: 'file-a', name: 'Lama.pdf', inTarget: true, sha256Checksum: 'same' };
  const index = { logs: {}, byFileId: { 'file-b': { rowNumber: 9 } }, unlinkedNames: new Set() };
  try {
    stubs.stub(global, 'archiveRegistrationIndex_', () => index);
    stubs.stub(Drive.Files, 'list', () => ({ files: [{ id: 'file-b', sha256Checksum: 'same' }] }));
    assert.throws(() => verifyArchiveDestination_(info, 'folder', {}, {}), /identik/);
    assert.doesNotThrow(() => verifyArchiveDestination_(info, 'folder', {}, {}, true));
    index.byFileId[info.id] = { rowNumber: 10 };
    assert.throws(() => verifyArchiveDestination_(info, 'folder', {}, {}, true), /sudah tercatat/);
  } finally {
    stubs.restore();
  }
});

integrationTest('File lama dengan baris spreadsheet tanpa riwayat dipulihkan sebelum dihapus', () => {
  const stubs = createStubber();
  const id = 'f'.repeat(30);
  const folder = 'd'.repeat(30);
  let repaired = 0;
  let deleted = 0;
  try {
    stubs.stub(ConfigRepository, 'getArchiveLogByFileId', () => null);
    stubs.stub(ConfigRepository, 'getArchiveLog', () => ({ archive_id: 'ARC-1', final_file_id: id }));
    stubs.stub(global, '_resolveArchiveContext_', () => ({ year: 2026, activity: {}, subActivity: { folder_id: folder } }));
    stubs.stub(global, 'requireWithinWorkspace_', () => {});
    stubs.stub(global, 'archiveRegistrationIndex_', () => ({ byFileId: { [id]: {} }, logs: {}, unlinkedNames: new Set() }));
    stubs.stub(global, 'repairArchiveHistory_', () => { repaired++; return { archiveId: 'ARC-1' }; });
    stubs.stub(Drive.Files, 'get', () => ({ id, name: 'lama.pdf', mimeType: 'application/pdf', parents: [folder] }));
    stubs.stub(ArchiveController, '_deleteArchiveCore_', () => { deleted++; return { success: true }; });
    stubs.stub(global, 'auditAction_', () => {});
    stubs.stub(global, 'bumpVersion', () => {});
    const result = DriveController.trashArchiveFile({
      _sessionId: makeSession('admin'), fileId: id, year: 2026, activityId: 'A', subActivityId: 'S'
    });
    assert.ok(result.success);
    assert.equal(repaired, 1);
    assert.equal(deleted, 1);
  } finally {
    stubs.restore();
  }
});
