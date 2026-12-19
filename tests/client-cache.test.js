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
  const utils = fs.readFileSync(path.join(__dirname, '..', 'ClientUtils.html'), 'utf8');
  vm.runInContext(utils.replace(/<\/?script>/g, ''), client, { filename: 'ClientUtils' });
  assert.equal(client.normalizeDateToIso('18/12/2026'), '2026-12-18');
  assert.equal(client.normalizeDateToIso('05/12/2026'), '2026-12-05');
  assert.equal(client.normalizeDateToIso('2026-12-18T00:00:00+08:00'), '2026-12-18');
  assert.equal(client.normalizeDateToIso(''), '');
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
  client.document.getElementById = id => id === 'meta-jenis_naskah' ? inputs.jenis_naskah : null;
  client.selectJenisNaskah_('Surat Masuk');
  assert.equal(client.autoFillParseFields_({ jenis_naskah: { value: 'Surat Keluar' } }), 0);
  assert.equal(inputs.jenis_naskah.value, 'Surat Masuk');
});

test('Nomor surat kosong atau validasi server gagal tidak mengosongkan form Kutim', async () => {
  const client = createCache();
  const file = fs.readFileSync(path.join(__dirname, '..', 'ClientProcess.html'), 'utf8');
  vm.runInContext(file.replace(/<\/?script>/g, ''), client);
  const button = { disabled: false, classList: { add() {}, remove() {} } };
  const draft = {
    fields: [{ field_name: 'nomor_surat', is_required: 'TRUE' }],
    metadata: { uraian_informasi_item: 'Surat Kutim' },
    sourceFile: { id: 'source' }
  };
  client.document = { getElementById: () => button };
  client.getAuthGeneration = () => 1;
  client.showFieldError_ = field => assert.equal(field, 'nomor_surat');
  client.collectMetadata = () => ({ ...draft.metadata });
  client.awaitSourceFileId_ = async () => 'source';
  client.snapshotDraftState_ = () => ({ draftCopy: draft });
  client.resetFormAfterSubmit_ = () => assert.fail('Form tidak boleh direset saat validasi gagal');
  client.showSteppedProcessToast = () => ({ error() {} });
  client.showToast = () => {};
  client.errorMessage = err => err.message;
  client.draftFixture = draft;
  vm.runInContext("state.view = 'process'; state.draft = draftFixture;", client);
  const calls = [];
  client.api = async name => { calls.push(name); throw new Error('Validasi gagal'); };
  await client.handleFinalize();
  assert.deepEqual(calls, []);
  draft.metadata.nomor_surat = '007/KUTIM/2026';
  await client.handleFinalize();
  assert.deepEqual(calls, ['archiveStep_validate']);
  assert.equal(vm.runInContext('state.draft', client), draft);
  assert.equal(draft.metadata.uraian_informasi_item, 'Surat Kutim');
  assert.equal(button.disabled, false);
});

test('Form berikutnya bisa diisi saat penulisan surat sebelumnya tertunda', async () => {
  const client = createCache();
  const file = fs.readFileSync(path.join(__dirname, '..', 'ClientProcess.html'), 'utf8');
  vm.runInContext(file.replace(/<\/?script>/g, ''), client);
  const button = { disabled: false, classList: { add() {}, remove() {} } };
  const getDraft = () => vm.runInContext('state.draft', client);
  client.document = { getElementById: () => button };
  client.getAuthGeneration = () => 1;
  client.collectMetadata = () => ({ ...getDraft().metadata });
  client.awaitSourceFileId_ = async () => 'source';
  client.snapshotDraftState_ = () => ({ draftCopy: getDraft() });
  client.resetFormAfterSubmit_ = () => vm.runInContext('state.draft = { fields: [], metadata: {} }', client);
  client.invalidateHistory_ = () => {};
  const messages = [];
  client.showToast = message => messages.push(message);
  client.showSteppedProcessToast = () => ({ advance() {}, complete() {}, error() {} });
  client.errorMessage = error => error.message;
  vm.runInContext("state.view = 'process'; state.draft = { fields: [], metadata: { nomor_surat: '101' } };", client);
  let markWriting;
  const writing = new Promise(resolve => { markWriting = resolve; });
  let finish;
  const pending = new Promise(resolve => { finish = resolve; });
  const calls = [];
  client.api = async (name, payload) => {
    calls.push(name);
    if (name === 'archiveStep_validate') return { metadata: payload.metadata, sourceFileId: 'source' };
    if (name === 'archiveStep_copyFile') return { finalFileId: 'final' };
    assert.equal(name, 'archiveStep_writeAndLog');
    assert.equal(payload.metadata.nomor_surat, '101');
    markWriting();
    return pending;
  };
  const save = client.handleFinalize();
  await Promise.race([writing, save.then(() => assert.fail('Penulisan harus masih berlangsung'))]);
  getDraft().metadata.nomor_surat = '102';
  await client.handleFinalize();
  assert.match(messages.at(-1), /Surat sebelumnya masih disimpan/);
  finish({});
  await save;
  assert.equal(getDraft().metadata.nomor_surat, '102');
  assert.deepEqual(calls, ['archiveStep_validate', 'archiveStep_copyFile', 'archiveStep_writeAndLog']);
});

function loadProcessClient(extra) {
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
  const client = vm.createContext(Object.assign({
    console,
    setTimeout,
    clearTimeout,
    Event: class { constructor(type) { this.type = type; } },
    document: {
      querySelector() { return null; },
      querySelectorAll() { return []; },
      getElementById() { return null; },
      addEventListener() {}
    },
    localStorage: { getItem: () => null, setItem() {}, removeItem() {} },
    sessionStorage: { getItem: () => null, setItem() {}, removeItem() {} }
  }, extra || {}));
  client.window = client;
  client.scrollTo = () => {};
  client.invalidateViewCache = () => {};
  client.updateFileName = () => {};
  const html = fs.readFileSync(path.join(__dirname, '..', 'ClientProcess.html'), 'utf8');
  vm.runInContext(html.replace(/<\/?script>/g, ''), client, { filename: 'ClientProcess' });
  return client;
}

test('Reset setelah simpan mempertahankan konteks kegiatan/sub/folder terakhir', () => {
  const client = loadProcessClient();
  client.state = {
    editMode: false,
    draft: { metadata: { nomor_item_arsip: '01' } },
    preselectedActivityId: '',
    preselectedSubActivityId: '',
    preselectedTargetFolderId: '',
    preselectedTargetFolderName: '',
    preselectedFolderBreadcrumb: []
  };
  client.renderProcess = () => {};
  client.resetFormAfterSubmit_({
    editMode: false,
    activityId: 'lain_lain',
    subActivityId: '07_testing',
    targetFolderId: 'folder-testing',
    prevNomorItemArsip: '01',
    draftCopy: {
      targetFolderName: '07. Testing',
      folderBreadcrumb: ['Lain-lain', '07. Testing']
    }
  });
  assert.equal(client.state.preselectedActivityId, 'lain_lain');
  assert.equal(client.state.preselectedSubActivityId, '07_testing');
  assert.equal(client.state.preselectedTargetFolderId, 'folder-testing');
  assert.deepEqual(client.state.preselectedFolderBreadcrumb, ['Lain-lain', '07. Testing']);
});

test('Ganti kegiatan/sub manual membuka kunci folder lama dan menyegarkan breadcrumb', () => {
  const selects = {
    'activity-id': { value: 'kepemimpinan' },
    'sub-activity-id': { value: 'sub-pkn' }
  };
  const client = loadProcessClient({
    document: {
      querySelector() { return null; },
      querySelectorAll() { return []; },
      getElementById(id) { return selects[id] || null; },
      addEventListener() {}
    }
  });
  client.state = {
    editMode: false,
    preselectedTargetFolderId: 'folder-testing',
    preselectedTargetFolderName: '07. Testing',
    preselectedFolderBreadcrumb: ['Lain-lain', '07. Testing'],
    bootstrap: {
      activities: [{
        activity_id: 'kepemimpinan',
        activity_name: 'Kepemimpinan',
        laci_no: '01',
        subActivities: [{
          sub_activity_id: 'sub-pkn',
          sub_activity_name: 'PKN Tk.II Angkatan X Tahun 2026',
          folder_id: 'folder-pkn',
          default_kode_klasifikasi: 'PDP.07.1'
        }]
      }],
      fields: []
    },
    draft: {
      targetLocked: true,
      targetFolderId: 'folder-testing',
      targetFolderName: '07. Testing',
      folderBreadcrumb: ['Lain-lain', '07. Testing'],
      metadata: { nomor_surat: '005/TES/I/2026' },
      activity: { activity_id: 'lain_lain' },
      subActivity: { sub_activity_id: '07_testing' }
    }
  };
  client.updateDraft(true);
  assert.equal(client.state.draft.targetFolderId, 'folder-pkn');
  assert.equal(client.state.draft.targetLocked, false);
  assert.equal(client.state.draft.folderBreadcrumb.join('/'), 'Kepemimpinan/PKN Tk.II Angkatan X Tahun 2026');
  assert.equal(client.state.preselectedTargetFolderId, '');
  assert.equal(client.state.preselectedFolderBreadcrumb.join('/'), 'Kepemimpinan/PKN Tk.II Angkatan X Tahun 2026');
});

test('Mulai Baru dari banner draf mempertahankan konteks kegiatan/sub/folder', () => {
  const handlers = {};
  const buttons = {
    'restore-draft-btn': { addEventListener: (ev, fn) => { handlers.restore = fn; } },
    'clear-draft-btn': { addEventListener: (ev, fn) => { handlers.clear = fn; } }
  };
  const client = loadProcessClient({
    document: {
      querySelector() { return null; },
      querySelectorAll() { return []; },
      getElementById(id) { return buttons[id] || null; },
      addEventListener() {}
    }
  });
  client.showToast = () => {};
  client.renderProcess = () => {};
  client.state = {
    draftPrompted: false,
    preselectedActivityId: null,
    preselectedSubActivityId: null,
    preselectedTargetFolderId: '',
    preselectedTargetFolderName: '',
    preselectedFolderBreadcrumb: [],
    draft: {
      activity: { activity_id: 'lain_lain' },
      subActivity: { sub_activity_id: '07_testing' },
      targetFolderId: 'folder-testing',
      targetFolderName: '07. Testing',
      folderBreadcrumb: ['Lain-lain', '07. Testing']
    }
  };
  client.bindDraftBanner();
  handlers.clear();
  assert.equal(client.state.draft, null);
  assert.equal(client.state.preselectedActivityId, 'lain_lain');
  assert.equal(client.state.preselectedSubActivityId, '07_testing');
  assert.equal(client.state.preselectedTargetFolderId, 'folder-testing');
  assert.equal(client.state.preselectedFolderBreadcrumb.join('/'), 'Lain-lain/07. Testing');
});

test('Draft segar mengabaikan preselect folder/breadcrumb yang tidak cocok sub terpilih', () => {
  const selects = {
    'activity-id': { value: 'kepemimpinan' },
    'sub-activity-id': { value: 'sub-pkn' }
  };
  const client = loadProcessClient({
    document: {
      querySelector() { return null; },
      querySelectorAll() { return []; },
      getElementById(id) { return selects[id] || null; },
      addEventListener() {}
    }
  });
  client.state = {
    editMode: false,
    preselectedActivityId: null,
    preselectedSubActivityId: null,
    preselectedTargetFolderId: 'folder-testing',
    preselectedTargetFolderName: '07. Testing',
    preselectedFolderBreadcrumb: ['Lain-lain', '07. Testing'],
    bootstrap: {
      activities: [{
        activity_id: 'kepemimpinan',
        activity_name: 'Kepemimpinan',
        laci_no: '01',
        subActivities: [{
          sub_activity_id: 'sub-pkn',
          sub_activity_name: 'PKN Tk.II Angkatan X Tahun 2026',
          folder_id: 'folder-pkn',
          default_kode_klasifikasi: 'PDP.07.1'
        }]
      }],
      fields: []
    },
    draft: null
  };
  client.updateDraft(false);
  assert.equal(client.state.draft.targetFolderId, 'folder-pkn');
  assert.equal(client.state.draft.targetLocked, false);
  assert.equal(client.state.draft.folderBreadcrumb.join('/'), 'Kepemimpinan/PKN Tk.II Angkatan X Tahun 2026');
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
