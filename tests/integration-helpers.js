'use strict';

const { test } = require('node:test');
const { loadGasScripts, resetMocks, Properties, Cache, mockFiles } = require('./gas-mocks.js');

loadGasScripts();

function integrationTest(name, fn) {
  test(name, () => {
    resetMocks();
    return fn();
  });
}

function makeSession(role) {
  const id = 'test-session-' + role;
  Properties['sess_' + id] = JSON.stringify({
    accountId: 'acc-' + role,
    username: role === 'admin' ? 'admin' : 'user',
    role: role,
    displayName: role,
    expiresAt: Date.now() + 60 * 60 * 1000
  });
  return id;
}

function makeRekapLookup(rows) {
  return {
    startRow: 8,
    noteRow: 8 + rows.length,
    nomorBerkasCol: 2,
    uraianCol: 4,
    noLaciCol: 8,
    noFolderCol: 9,
    values: rows.map((row) => row.values),
    formulas: rows.map((row) => row.formulas || Array(9).fill('')),
    notes: rows.map((row) => row.notes || Array(9).fill(''))
  };
}

function fakeFile(id, sizeBytes) {
  return { getId: () => id, getSize: () => sizeBytes || 1000, getName: () => 'surat.pdf' };
}

function createStubber() {
  const restorers = [];
  return {
    stub(object, key, replacement) {
      const original = object[key];
      restorers.push(() => { object[key] = original; });
      object[key] = replacement;
    },
    restore() {
      restorers.reverse().forEach((fn) => fn());
      restorers.length = 0;
    }
  };
}

module.exports = {
  integrationTest,
  makeSession,
  makeRekapLookup,
  fakeFile,
  createStubber,
  Properties,
  Cache,
  mockFiles,
  resetMocks
};
