'use strict';

const assert = require('node:assert/strict');
const { integrationTest, createStubber } = require('./integration-helpers.js');

const latsar = { activity_id: 'latsar_cpns' };

function workbook(names) {
  return /** @type {GoogleAppsScript.Spreadsheet.Spreadsheet} */ ({
    getSheets: () => names.map((name) => ({ getName: () => name }))
  });
}

integrationTest('Tab Latsar cocok menurut wilayah dan angkatan, terlepas dari urutan tab', () => {
  const cases = [
    ['Latsar Bengkayang Angkatan I', 'Latsar Bengkayang Ak I'],
    ['Latsar Bengkayang Angkatan II', 'Latsar Bengkayang Ak II'],
    ['1. Latsar CPNS Angkatan I', 'Latsar Ak I'],
    ['2. Latsar CPNS Angkatan II', 'Latsar Ak II'],
    ['3. Latsar CPNS Angkatan III', 'Latsar Ak III'],
    ['1. Latsar Kutim Angkatan 1', 'Latsar Kutim Ak 1'],
    ['2. Latsar Kutim Angkatan 2', 'Latsar Kutim Ak 2']
  ];
  const names = cases.map(([, expected]) => expected);
  for (const [folder, expected] of cases) {
    for (const tabs of [names, names.slice().reverse(), names.filter((name) => name !== expected), []]) {
      assert.equal(wsSuggestDetailSheetName_(latsar, folder, workbook(tabs)), expected, folder);
    }
  }
});

integrationTest('Nama lama dan angka Romawi cocok hanya dalam wilayah yang sama', () => {
  const ss = workbook(['Angkatan I', 'Latsar Ak 10', 'Latsar Kutim 1', 'Latsar Bengkayang Ak I', 'PKN Ak II']);
  assert.equal(wsSuggestDetailSheetName_(latsar, 'Angkatan I', ss, '13. Latsar CPNS Kutai Timur (Kerjasama)'), 'Latsar Kutim 1');
  assert.equal(wsSuggestDetailSheetName_(latsar, 'Angkatan I', ss, '14. Bengkayang'), 'Latsar Bengkayang Ak I');
  const regularOnly = workbook(['Latsar Ak II', 'Latsar Bengkayang Ak I', 'Latsar Bengkayang Ak III']);
  assert.equal(wsSuggestDetailSheetName_(latsar, 'Latsar Angkatan II', regularOnly, 'Bengkayang'), 'Latsar Bengkayang Ak II');
  assert.equal(wsSuggestDetailSheetName_(latsar, 'Angkatan II', ss), 'Latsar Ak II');
  assert.equal(wsSuggestDetailSheetName_(latsar, 'Kutim 2', ss), 'Latsar Kutim Ak 2');
  assert.equal(wsSuggestDetailSheetName_(latsar, 'Angkatan 1', workbook(['Latsar Ak 10'])), 'Latsar Ak 1');
  assert.equal(wsSuggestDetailSheetName_({ id: 'kepemimpinan' }, 'PKN Ak II Tahun 2026', ss), 'PKN Ak II');
});

integrationTest('Sinkronisasi memakai grup wilayah di atas induk langsung dan menjaga target manual', () => {
  const stubs = createStubber();
  const folder = (name, children = []) => ({ getId: () => name, getName: () => name, children });
  const leaf = folder('Angkatan II');
  const root = folder('Latsar', [folder('Bengkayang', [folder('2026', [leaf])])]);
  const ss = workbook(['Latsar Ak II', 'Latsar Bengkayang Ak II']);
  try {
    stubs.stub(global, 'wsListChildFolders_', (parent) => parent.children);
    const [entry] = buildSyncSubActivityEntries_(root, latsar);
    const targets = [];
    stubs.stub(ConfigRepository, 'updateSubActivityMapping', (row) => { targets.push(row.targetSheetName); return row; });
    stubs.stub(SpreadsheetService, 'ensureSubActivitySheet', () => {});
    stubs.stub(SpreadsheetService, 'updateRekapSubActivityIdentity', () => {});
    for (const target of ['', 'Tab manual']) {
      _syncUpdateEntry_(entry, leaf.getName(), { target_sheet_name: target }, latsar, 2026, ss, 'file');
    }
    assert.deepEqual(targets, ['Latsar Bengkayang Ak II', 'Tab manual']);
  } finally {
    stubs.restore();
  }
});
