'use strict';

const assert = require('node:assert/strict');
const { integrationTest, createStubber, makeSession, mockFiles } = require('./integration-helpers.js');
const { createCache, loadHtmlGroup } = require('./client-cache-helpers.js');

integrationTest('Pembacaan lama tidak mengisi cache versi sesudah folder dihapus', () => {
  const stubs = createStubber();
  let reads = 0;
  try {
    stubs.stub(ConfigRepository, 'loadAll', () => {
      if (++reads === 1) {
        bumpVersion();
        return { selectedYear: 2026, subActivities: ['testing'] };
      }
      return { selectedYear: 2026, subActivities: [] };
    });
    CacheHelper.getConfig(2026);
    assert.deepEqual(CacheHelper.getConfig(2026).subActivities, []);
    assert.deepEqual(CacheHelper.getConfig(2026).subActivities, []);
    assert.equal(reads, 2);
  } finally { stubs.restore(); }
});

integrationTest('Daftar usang diperbarui walaupun Drive dan konfigurasi sudah cocok', () => {
  const stubs = createStubber();
  try {
    mockFiles.root = { getId: () => 'root' };
    stubs.stub(CacheHelper, 'getConfig', () => ({ activities: [{ activity_id: 'A', target_folder_id: 'root' }] }));
    stubs.stub(ConfigRepository, 'getSubActivitiesForSync', () => [{ sub_activity_id: 'testing', is_active: 'FALSE' }]);
    const entries = [];
    stubs.stub(global, 'buildSyncSubActivityEntries_', () => entries);
    stubs.stub(ConfigRepository, 'loadAll', () => ({ subActivities: [] }));
    stubs.stub(SettingsController, 'getBootstrap', (_, config) => config);
    const request = { year: 2026, activityId: 'A', _sessionId: makeSession('user'), checkOnly: true };
    const check = visibleIds => SubActivityController.syncSubActivities({ ...request, visibleIds });
    assert.deepEqual(check(['testing']), { needsSync: false, bootstrap: { subActivities: [] } });
    assert.deepEqual(check([]), { needsSync: false });
    const archived = { sub_activity_id: 'testing', folder_id: 'F', is_active: 'FALSE', inactive_reason: 'drive_trashed' };
    stubs.stub(ConfigRepository, 'getSubActivitiesForSync', () => [archived]);
    let trashed = true;
    entries.push({ folder: { getId: () => 'F', isTrashed: () => trashed } });
    assert.equal(check([]).needsSync, false);
    trashed = false;
    assert.equal(check([]).needsSync, true);
  } finally { stubs.restore(); }
});

integrationTest('Navigasi saat hapus dan respons sinkronisasi terlambat tidak memunculkan kartu lama', async () => {
  const client = createCache();
  const activity = { activity_id: 'A', subActivities: [{ sub_activity_id: 'testing' }] };
  const bootstrap = { settings: { currentYear: 2026 }, activities: [activity] };
  const state = require('node:vm').runInContext('state', client);
  Object.assign(state, { bootstrap, view: 'activity_detail', selectedActivityId: 'A' });
  const removed = { ...bootstrap, activities: [{ ...activity, subActivities: [] }] };
  const pending = {};
  let visible;
  const noop = () => {};
  Object.assign(client, {
    document: { addEventListener: noop, getElementById: noop, querySelector: noop, querySelectorAll: () => [] },
    getAuthGeneration: () => 1, getActivity: () => state.bootstrap.activities[0],
    getActivityColor: noop, setContent: noop, hideElementAnimated: noop, hideRowWithEmptyState_: () => noop,
    isGuest: () => true, errorMessage: String, populateDashboardNav: noop, showToast: noop,
    api: name => new Promise(resolve => {
      pending[name] = resolve;
    })
  });
  loadHtmlGroup(client, 'ClientActivityDetail');
  Object.assign(client, {
    activityDetailEmptySubsHtml_: noop, activityDetailHeaderHtml_: noop, activityDetailModalsHtml_: noop,
    bindActivityDetailEvents: noop, activityDetailSubsHtml_: (_, subs) => { visible = subs.length; }
  });
  const sync = client.syncDrive_(activity, false);
  const deletion = client.submitSubRemoval_(null, null, 'testing', true);
  client.window.renderActivityDetail();
  assert.equal(visible, 0);
  pending.trashSubActivityFolder({ success: true, bootstrap: removed });
  await deletion;
  pending.syncSubActivities({ bootstrap });
  await sync;
  assert.equal(state.bootstrap, removed);
});
