'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { test } = require('node:test');
const vm = require('node:vm');

function createCache() {
  const storage = new Map();
  const client = vm.createContext({
    window: {},
    sessionStorage: {
      getItem: key => storage.get(key) ?? null,
      setItem: (key, value) => storage.set(key, value),
      removeItem: key => storage.delete(key)
    }
  });
  for (const name of ['ClientState', 'ClientLifecycle']) {
    const html = fs.readFileSync(path.join(__dirname, '..', name + '.html'), 'utf8');
    vm.runInContext(html.replace(/<\/?script>/g, ''), client, { filename: name });
  }
  return client;
}

test('Permintaan serentak hanya berbagi hasil untuk halaman dan parameter yang sama', async () => {
  const client = createCache();
  let calls = 0;
  const fetch = async () => ++calls;
  const results = await Promise.all([
    client.getCachedOrFetch('audit', { year: 2026, page: 1 }, fetch),
    client.getCachedOrFetch('audit', { page: 1, year: 2026 }, fetch),
    client.getCachedOrFetch('audit', { year: 2026, page: 2 }, fetch)
  ]);
  assert.deepEqual(results.map(result => result.data), [1, 1, 2]);
  assert.equal((await client.getCachedOrFetch('audit', { year: 2026, page: 1 }, fetch)).source, 'cache');
  assert.equal(calls, 2);
});

test('File lama dan file identik tetap menyediakan pemulihan dan penghapusan', () => {
  const client = createCache();
  const html = fs.readFileSync(path.join(__dirname, '..', 'ClientArchiveFolder.html'), 'utf8');
  vm.runInContext(html.replace(/<\/?script>/g, ''), client, { filename: 'ClientArchiveFolder' });
  client.isGuest = () => false;
  client.esc = value => String(value || '');
  client.formatDateTime = () => 'hari ini';
  for (const archiveState of ['MISSING', 'DUPLICATE', 'DETAIL_ONLY']) {
    const row = client.archiveFileRow({ id: 'id', name: 'lama.pdf', url: '', archiveState });
    assert.match(row, /data-edit-metadata/);
    assert.match(row, /data-trash-file/);
    assert.match(row, new RegExp('data-registration="' + archiveState + '"'));
  }
});

test('Auto-parse menimpa default konteks tetapi tidak isian pengguna', () => {
  const fakeInput = value => ({
    value,
    classList: {
      _s: new Set(),
      contains(c) { return this._s.has(c); },
      add(c) { this._s.add(c); },
      remove(c) { this._s.delete(c); }
    },
    dispatchEvent() {}
  });
  const inputs = {
    kode_klasifikasi: fakeInput('PDP.07.1'),
    klasifikasi_akses: fakeInput('Terbuka'),
    jenis_naskah: fakeInput('Surat Masuk'),
    nomor_surat: fakeInput('999/XX/2025')
  };
  const client = vm.createContext({
    console,
    setTimeout,
    clearTimeout,
    Event: class { constructor(type) { this.type = type; } },
    document: {
      querySelector(sel) {
        const m = String(sel).match(/data-field="([^"]+)"/);
        return m ? inputs[m[1]] || null : null;
      },
      querySelectorAll() { return []; },
      getElementById() { return null; },
      addEventListener() {}
    },
    localStorage: { getItem: () => null, setItem() {}, removeItem() {} },
    sessionStorage: { getItem: () => null, setItem() {}, removeItem() {} }
  });
  client.window = client;
  client.state = {
    editMode: false,
    draft: { metadata: {}, subActivity: { default_kode_klasifikasi: 'PDP.07.1' } }
  };
  const html = fs.readFileSync(path.join(__dirname, '..', 'ClientProcess.html'), 'utf8');
  vm.runInContext(html.replace(/<\/?script>/g, ''), client, { filename: 'ClientProcess' });
  const filled = client.autoFillParseFields_({
    kode_klasifikasi: { value: 'HK.01' },
    klasifikasi_akses: { value: 'Terbatas' },
    jenis_naskah: { value: 'Surat Keluar' },
    nomor_surat: { value: '123/P.4/HK.01/2026' }
  });
  assert.equal(filled, 3);
  assert.equal(inputs.kode_klasifikasi.value, 'HK.01');
  assert.equal(inputs.klasifikasi_akses.value, 'Terbatas');
  assert.equal(inputs.jenis_naskah.value, 'Surat Keluar');
  // Nilai yang sudah diisi pengguna (bukan default konteks) tidak ditimpa.
  assert.equal(inputs.nomor_surat.value, '999/XX/2025');
  assert.equal(client.state.draft.metadata.nomor_surat, undefined);
});

test('Permintaan gagal dapat dicoba lagi dan respons lama tidak menimpa sesi baru', async () => {
  const client = createCache();
  let attempts = 0;
  const fail = async () => { attempts++; throw new Error('offline'); };
  const tasks = [1, 2].map(() => client.getCachedOrFetch('templates', null, fail));
  await Promise.all(tasks.map(p => assert.rejects(p, /offline/)));
  assert.equal(attempts, 1);
  let finish;
  const pending = new Promise(resolve => { finish = resolve; });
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
  assert.deepEqual(old.map(x => x.data.files[0]), ['lama', 'lama']);
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(client.getCachedView('archive_folder', params).data.files[0], 'baru');
  client.setCachedView('archive_folder', params, { files: Array(120).fill({}) }, null);
  client.getCachedView('archive_folder', params).ts = 0;
  const result = await client.getCachedOrFetch('archive_folder', params, fetch);
  assert.equal(result.data.files.length, 120);
  assert.equal(calls, 1);
});

test('Simpan surat hanya mengulang penulisan saat lock belum didapat', async () => {
  const client = createCache();
  const html = fs.readFileSync(path.join(__dirname, '..', 'ClientProcess.html'), 'utf8');
  vm.runInContext(html.replace(/<\/?script>/g, ''), client, { filename: 'ClientProcess' });
  client.getAuthGeneration = () => 1;
  const snap = { year: 2026, activityId: 'A', subActivityId: 'S', targetFolderId: 'folder' };
  const submit = () => client.submitArchivePayloadStepped_(snap, {}, 'source', { advance() {} });
  for (const code of ['ARCHIVE_LOCK_BUSY', 'CLIENT_TIMEOUT', 'ARCHIVE_WRITE_UNCERTAIN']) {
    const calls = [];
    client.api = async (name, payload) => {
      calls.push({ name, payload });
      if (name === 'archiveStep_validate') return { archiveId: 'ARC', sourceFileId: 'source', metadata: { lokasi_simpan: 'Uji.pdf' } };
      if (name === 'archiveStep_copyFile') return { finalFileId: 'copy' };
      if (calls.length === 3) throw Object.assign(new Error(code), { code });
      return { status: 'COMPLETED' };
    };
    if (code === 'ARCHIVE_LOCK_BUSY') {
      assert.equal((await submit()).status, 'COMPLETED');
      assert.deepEqual(calls.map(c => c.name), ['archiveStep_validate', 'archiveStep_copyFile',
        'archiveStep_writeAndLog', 'archiveStep_writeAndLog']);
      assert.equal(calls[2].payload, calls[3].payload);
      assert.equal(calls[3].payload.finalFileId, 'copy');
    } else {
      await assert.rejects(submit(), { code });
      assert.equal(calls.length, 3);
    }
  }
});

test('Operasi tulis tetap menunggu antrean server dan hanya mengirim satu permintaan', async () => {
  const client = createCache();
  const html = fs.readFileSync(path.join(__dirname, '..', 'ClientApi.html'), 'utf8');
  vm.runInContext(html.replace(/<\/?script>/g, ''), client, { filename: 'ClientApi' });
  let finish;
  let timeout;
  let ms;
  let calls = 0;
  client.window.setTimeout = (fn, delay) => { timeout = fn; ms = delay; return 1; };
  client.window.clearTimeout = () => {};
  client.google = { script: { run: new Proxy({
    withSuccessHandler(fn) { finish = fn; return this; },
    withFailureHandler() { return this; }
  }, { get: (obj, key) => obj[key] || (() => { calls++; }) }) } };
  for (const name of ['saveDraftToLog', 'deleteDraft', 'editMetadata', 'trashArchiveFile',
    'addSubActivity', 'restoreSubActivity', 'createParentFolder', 'cleanupAllOrphanedSheets']) {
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
  const html = fs.readFileSync(path.join(__dirname, '..', 'ClientHistory.html'), 'utf8');
  vm.runInContext(html.replace(/<\/?script>/g, ''), client, { filename: 'ClientHistory' });
  client.document = { getElementById: () => ({ addEventListener() {} }), querySelectorAll: () => [] };
  client.showLoading = client.setContent = client.iconSvg = client.pageCardHtml = () => {};
  let displayed;
  client.historyTable = rows => { displayed = rows; };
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
