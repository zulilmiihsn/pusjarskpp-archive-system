'use strict';

const assert = require('node:assert/strict');
const { test } = require('node:test');
const vm = require('node:vm');
const { createCache, loadHtmlGroup } = require('./client-cache-helpers.js');

test('Permintaan serentak hanya berbagi hasil untuk halaman dan parameter yang sama', async () => {
  const client = createCache();
  let calls = 0;
  const fetch = async () => ++calls;
  const results = await Promise.all([
    client.getCachedOrFetch('audit', { year: 2026, page: 1 }, fetch),
    client.getCachedOrFetch('audit', { page: 1, year: 2026 }, fetch),
    client.getCachedOrFetch('audit', { year: 2026, page: 2 }, fetch)
  ]);
  assert.deepEqual(results.map((result) => result.data), [1, 1, 2]);
  assert.equal((await client.getCachedOrFetch('audit', { year: 2026, page: 1 }, fetch)).source, 'cache');
  assert.equal(calls, 2);
});

test('File lama dan file identik tetap menyediakan pemulihan dan penghapusan', () => {
  const client = createCache();
  loadHtmlGroup(client, 'ClientArchiveFolder');
  client.isGuest = () => false;
  client.esc = (value) => String(value || '');
  client.formatDateTime = () => 'hari ini';
  for (const archiveState of ['MISSING', 'DUPLICATE', 'DETAIL_ONLY']) {
    const row = client.archiveFileRow({ id: 'id', name: 'lama.pdf', url: '', archiveState });
    assert.match(row, /data-edit-metadata/);
    assert.match(row, /data-trash-file/);
    assert.match(row, new RegExp('data-registration="' + archiveState + '"'));
  }
});

test('Permintaan gagal dapat dicoba lagi dan respons lama tidak menimpa sesi baru', async () => {
  const client = createCache();
  let attempts = 0;
  const fail = async () => { attempts++; throw new Error('offline'); };
  const tasks = [1, 2].map(() => client.getCachedOrFetch('templates', null, fail));
  await Promise.all(tasks.map((p) => assert.rejects(p, /offline/)));
  assert.equal(attempts, 1);
  /** @type {(value?: unknown) => void} */
  let finish;
  const pending = new Promise((resolve) => { finish = resolve; });
  const old = client.getCachedOrFetch('templates', null, () => pending);
  client.invalidateViewCache();
  await client.getCachedOrFetch('templates', null, async () => 'baru');
  finish('lama');
  await old;
  assert.equal(client.getCachedView('templates').data, 'baru');
});

test('Cache kedaluwarsa dimuat ulang sekali dan daftar 120 file tetap lengkap', async () => {
  const client = createCache();
  let calls = 0;
  const params = { pageSize: 60 };
  const fetch = async () => { calls++; return { files: ['baru'] }; };
  client.setCachedView('archive_folder', params, { files: ['lama'] }, null);
  client.getCachedView('archive_folder', params).ts = 0;
  const old = await Promise.all([1, 2].map(() => client.getCachedOrFetch('archive_folder', params, fetch)));
  assert.deepEqual(old.map((x) => x.data.files[0]), ['lama', 'lama']);
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(client.getCachedView('archive_folder', params).data.files[0], 'baru');
  client.setCachedView('archive_folder', params, { files: Array(120).fill({}) }, null);
  client.getCachedView('archive_folder', params).ts = 0;
  const result = await client.getCachedOrFetch('archive_folder', params, fetch);
  assert.equal(result.data.files.length, 120);
  assert.equal(calls, 1);
});

test('Startup version sync tidak membuang cache dan markViewCacheStale hanya menandai folder terkait', async () => {
  const client = createCache();
  /** @type {(value?: unknown) => void} */
  let finishA;
  const pendingA = new Promise((resolve) => { finishA = resolve; });
  const firstA = client.getCachedOrFetch('archive_folder', { folderId: 'A', pageSize: 60 }, () => pendingA);
  // Simulasi getSystemVersion baru selesai saat fetch Sub A masih berjalan (0 -> 15)
  vm.runInContext('_versionTracker.version = 15;', client);
  finishA({ files: [{ id: 'fA1' }] });
  await firstA;
  assert.ok(client.getCachedView('archive_folder', { folderId: 'A', pageSize: 60 }), 'Cache Sub A harus tersimpan meski version baru selesai saat startup');

  // Seed Sub B lalu tandai HANYA Sub B stale — Sub A harus tetap cache-hit 0 fetch
  client.setCachedView('archive_folder', { folderId: 'B', pageSize: 60 }, { files: [{ id: 'fB1' }] }, 15);
  client.markViewCacheStale('archive_folder', { folderId: 'B' });

  let callsA = 0;
  let callsB = 0;
  const resA = await client.getCachedOrFetch('archive_folder', { folderId: 'A', pageSize: 60 }, async () => { callsA++; return { files: [] }; });
  const resB = await client.getCachedOrFetch('archive_folder', { folderId: 'B', pageSize: 60 }, async () => { callsB++; return { files: [{ id: 'fB2' }] }; });
  assert.equal(resA.source, 'cache');
  assert.equal(callsA, 0);
  assert.equal(resB.source, 'stale-revalidated');
  assert.equal(resB.data.files[0].id, 'fB1');
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(callsB, 1);
  assert.equal(client.getCachedView('archive_folder', { folderId: 'B', pageSize: 60 }).data.files[0].id, 'fB2');
});

test('Operasi tulis tetap menunggu antrean server dan hanya mengirim satu permintaan', async () => {
  const client = createCache();
  loadHtmlGroup(client, 'ClientApi');
  /** @type {(value?: unknown) => void} */
  let finish;
  /** @type {() => void} */
  let timeout;
  /** @type {number} */
  let ms;
  let calls = 0;
  client.window.setTimeout = (fn, delay) => { timeout = fn; ms = delay; return 1; };
  client.window.clearTimeout = () => {};
  client.google = {
    script: {
      run: new Proxy({
        withSuccessHandler(fn) { finish = fn; return this; },
        withFailureHandler() { return this; }
      }, { get: (obj, key) => obj[key] || (() => { calls++; }) })
    }
  };
  for (const name of [
    'saveDraftToLog', 'deleteDraft', 'editMetadata', 'trashArchiveFile',
    'addSubActivity', 'restoreSubActivity', 'createParentFolder', 'cleanupAllOrphanedSheets'
  ]) {
    const before = calls;
    const result = client.api(name, {});
    assert.ok(ms > 70500, name);
    finish({ success: true, data: 'saved' });
    assert.equal(await result, 'saved');
    assert.equal(calls, before + 1);
  }
  const before = calls;
  const timedOut = client.api('saveDraftToLog', {});
  timeout();
  await assert.rejects(timedOut, { code: 'CLIENT_TIMEOUT', serverMayStillBeRunning: true });
  finish({ success: true, data: 'late' });
  assert.equal(calls, before + 1);
});

test('Riwayat halaman pertama dimuat ulang setelah draf berubah', async () => {
  const client = createCache();
  loadHtmlGroup(client, 'ClientHistory');
  client.document = { getElementById: () => ({ addEventListener() {} }), querySelectorAll: () => [] };
  client.showLoading = client.setContent = client.iconSvg = client.pageCardHtml = () => {};
  /** @type {{archive_id: string}[]} */
  let displayed;
  client.historyTable = (rows) => { displayed = rows; };
  vm.runInContext('state.bootstrap = {history: [], historyMeta: {page: 1}}; currentHistoryPage = 3;', client);
  let calls = 0;
  client.api = async (name, payload) => {
    calls++;
    assert.equal(name, 'getHistory');
    assert.equal(payload.page, 1);
    return { items: [{ archive_id: 'DRF-TEST' }] };
  };
  client.invalidateHistory_();
  await client.renderHistory();
  assert.equal(displayed[0].archive_id, 'DRF-TEST');
  await client.renderHistory();
  assert.equal(calls, 1);
});

test('Simpan surat hanya mengulang penulisan saat lock belum didapat', async () => {
  const client = createCache();
  loadHtmlGroup(client, 'ClientProcess');
  client.getAuthGeneration = () => 1;
  const snap = { year: 2026, activityId: 'A', subActivityId: 'S', targetFolderId: 'folder' };
  const submit = () => client.submitArchivePayloadStepped_(snap, {}, 'source', { advance() {} });
  for (const code of ['ARCHIVE_LOCK_BUSY', 'CLIENT_TIMEOUT', 'ARCHIVE_WRITE_UNCERTAIN']) {
    const calls = [];
    client.api = async (name, payload) => {
      calls.push({ name, payload });
      if (name === 'archiveStep_validate') {
        return { archiveId: 'ARC', sourceFileId: 'source', metadata: { lokasi_simpan: 'Uji.pdf' } };
      }
      if (name === 'archiveStep_copyFile') return { finalFileId: 'copy' };
      if (calls.length === 3) throw Object.assign(new Error(code), { code });
      return { status: 'COMPLETED' };
    };
    if (code === 'ARCHIVE_LOCK_BUSY') {
      assert.equal((await submit()).status, 'COMPLETED');
      assert.deepEqual(calls.map((c) => c.name), [
        'archiveStep_validate', 'archiveStep_copyFile', 'archiveStep_writeAndLog', 'archiveStep_writeAndLog'
      ]);
      assert.equal(calls[2].payload, calls[3].payload);
      assert.equal(calls[3].payload.finalFileId, 'copy');
    } else {
      await assert.rejects(submit(), { code });
      assert.equal(calls.length, 3);
    }
  }
});
