'use strict';

const assert = require('node:assert/strict');
const { test } = require('node:test');
const vm = require('node:vm');
const { createCache, fakeInput, loadHtmlGroup, loadProcessClient, makeProcessBootstrap } = require('./client-cache-helpers.js');

test('Auto-parse menimpa default konteks tetapi tidak isian pengguna', () => {
  const inputs = {
    kode_klasifikasi: fakeInput('PDP.07.1'),
    klasifikasi_akses: fakeInput('Terbuka'),
    jenis_naskah: fakeInput('Surat Masuk'),
    nomor_surat: fakeInput('999/XX/2025')
  };
  const client = loadProcessClient({
    document: {
      querySelector(sel) {
        const m = String(sel).match(/data-field="([^"]+)"/);
        return m ? inputs[m[1]] || null : null;
      },
      querySelectorAll() { return []; },
      getElementById() { return null; },
      addEventListener() {}
    }
  });
  client.state = {
    editMode: false,
    draft: { metadata: {}, subActivity: { default_kode_klasifikasi: 'PDP.07.1' } }
  };
  loadHtmlGroup(client, 'ClientUtils');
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
  assert.equal(inputs.nomor_surat.value, '999/XX/2025');
  assert.equal(client.state.draft.metadata.nomor_surat, undefined);
  client.document.getElementById = (id) => (id === 'meta-jenis_naskah' ? inputs.jenis_naskah : null);
  client.selectJenisNaskah_('Surat Masuk');
  assert.equal(client.autoFillParseFields_({ jenis_naskah: { value: 'Surat Keluar' } }), 0);
  assert.equal(inputs.jenis_naskah.value, 'Surat Masuk');
});

test('Nomor surat kosong atau validasi server gagal tidak mengosongkan form Kutim', async () => {
  const client = createCache();
  loadHtmlGroup(client, 'ClientProcess');
  const button = { disabled: false, classList: { add() {}, remove() {} } };
  const draft = {
    fields: [{ field_name: 'nomor_surat', is_required: 'TRUE' }],
    metadata: { uraian_informasi_item: 'Surat Kutim' },
    sourceFile: { id: 'source' }
  };
  client.document = { getElementById: () => button };
  client.getAuthGeneration = () => 1;
  client.showFieldError_ = (field) => assert.equal(field, 'nomor_surat');
  client.collectMetadata = () => ({ ...draft.metadata });
  client.awaitSourceFileId_ = async () => 'source';
  client.snapshotDraftState_ = () => ({ draftCopy: draft });
  client.resetFormAfterSubmit_ = () => assert.fail('Form tidak boleh direset saat validasi gagal');
  client.showSteppedProcessToast = () => ({ error() {} });
  client.showToast = () => {};
  client.errorMessage = (err) => err.message;
  client.draftFixture = draft;
  vm.runInContext("state.view = 'process'; state.draft = draftFixture;", client);
  const calls = [];
  client.api = async (name) => { calls.push(name); throw new Error('Validasi gagal'); };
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
  loadHtmlGroup(client, 'ClientProcess');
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
  client.showToast = (message) => messages.push(message);
  client.showSteppedProcessToast = () => ({ advance() {}, complete() {}, error() {} });
  client.errorMessage = (error) => error.message;
  vm.runInContext("state.view = 'process'; state.draft = { fields: [], metadata: { nomor_surat: '101' } };", client);
  let markWriting;
  const writing = new Promise((resolve) => { markWriting = resolve; });
  /** @type {(value?: unknown) => void} */
  let finish;
  const pending = new Promise((resolve) => { finish = resolve; });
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
  const selects = { 'activity-id': { value: 'kepemimpinan' }, 'sub-activity-id': { value: 'sub-pkn' } };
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
    bootstrap: makeProcessBootstrap(),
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
    'restore-draft-btn': { addEventListener: (_ev, fn) => { handlers.restore = fn; } },
    'clear-draft-btn': { addEventListener: (_ev, fn) => { handlers.clear = fn; } }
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
  const selects = { 'activity-id': { value: 'kepemimpinan' }, 'sub-activity-id': { value: 'sub-pkn' } };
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
    bootstrap: makeProcessBootstrap(),
    draft: null
  };
  client.updateDraft(false);
  assert.equal(client.state.draft.targetFolderId, 'folder-pkn');
  assert.equal(client.state.draft.targetLocked, false);
  assert.equal(client.state.draft.folderBreadcrumb.join('/'), 'Kepemimpinan/PKN Tk.II Angkatan X Tahun 2026');
});
