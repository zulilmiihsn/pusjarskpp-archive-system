'use strict';

const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const ROOT_DIR = path.resolve(__dirname, '..');

function resolveHtmlGroupFiles(prefix) {
  const exact = prefix + '.html';
  return fs.readdirSync(ROOT_DIR)
    .filter((file) => (
      file === exact ||
      (file.startsWith(prefix) && file.endsWith('.html') && /[A-Z]/.test(file.charAt(prefix.length)))
    ))
    .sort((a, b) => {
      if (a === exact) return -1;
      if (b === exact) return 1;
      return a.localeCompare(b);
    });
}

function loadHtmlGroup(client, prefix) {
  const files = resolveHtmlGroupFiles(prefix);
  if (files.length === 0) {
    throw new Error('No HTML files found for prefix: ' + prefix);
  }
  for (const file of files) {
    const html = fs.readFileSync(path.join(ROOT_DIR, file), 'utf8');
    const code = html.replace(/<\/?script>/g, '').replace(/<\?!=[\s\S]*?\?>/g, '');
    vm.runInContext(code, client, { filename: file });
  }
  return files;
}

function createCache() {
  const storage = new Map();
  const client = vm.createContext({
    window: {},
    sessionStorage: {
      getItem: (key) => storage.get(key) ?? null,
      setItem: (key, value) => storage.set(key, value),
      removeItem: (key) => storage.delete(key)
    }
  });
  loadHtmlGroup(client, 'ClientState');
  loadHtmlGroup(client, 'ClientLifecycle');
  return client;
}

function fakeInput(value) {
  return {
    value,
    classList: {
      _s: new Set(),
      contains(c) { return this._s.has(c); },
      add(c) { this._s.add(c); },
      remove(c) { this._s.delete(c); }
    },
    dispatchEvent() {}
  };
}

function loadProcessClient(extra) {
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
  client.markViewCacheStale = () => {};
  loadHtmlGroup(client, 'ClientProcess');
  client.updateFileName = () => {};
  return client;
}

function makeProcessBootstrap() {
  return {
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
  };
}

module.exports = {
  loadHtmlGroup,
  createCache,
  fakeInput,
  loadProcessClient,
  makeProcessBootstrap
};
