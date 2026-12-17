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
