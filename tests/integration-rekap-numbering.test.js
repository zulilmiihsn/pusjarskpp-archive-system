'use strict';

const assert = require('node:assert/strict');
const { integrationTest, makeRekapLookup } = require('./integration-helpers.js');

integrationTest('rekap lookup - folder_id menang atas rekap_row_number basi dan nama duplikat', () => {
  const duplicateFormalName = 'Pelatihan Kepemimpinan Pengawas Angkatan 3 Tahun 2026';
  const lookup = makeRekapLookup([
    {
      values: ['', '7', '', duplicateFormalName, '', '', '', 'PKP Angkatan 1 Tahun 2026'],
      formulas: ['', '', '', '', '', '', '', '=HYPERLINK("https://drive.google.com/drive/folders/folder-1"; "PKP Angkatan 1")']
    },
    {
      values: ['', '7', '', duplicateFormalName, '', '', '', 'PKP Angkatan 3 Tahun 2026'],
      formulas: ['', '', '', '', '', '', '', '=HYPERLINK("https://drive.google.com/drive/folders/folder-3"; "PKP Angkatan 3")']
    }
  ]);
  const row = findRekapRowForSubActivityFromLookup_(lookup, {
    sub_activity_id: 'pkp_angkatan_3',
    sub_activity_name: 'PKP Angkatan 3 Tahun 2026',
    formal_archive_name: duplicateFormalName,
    folder_id: 'folder-3',
    sort_order: '7',
    rekap_row_number: '8'
  });
  assert.strictEqual(row, 9, 'hint baris 8 tidak boleh menimpa baris folder-1');
});

integrationTest('rekap lookup - marker stabil tetap menemukan baris setelah rename/sort', () => {
  const notes = Array(8).fill('');
  notes[3] = buildRekapIdentityMarker_({
    sub_activity_id: 'stable-sub',
    folder_id: 'stable-folder'
  });
  const lookup = makeRekapLookup([
    { values: ['', '1', '', 'Baris lain', '', '', '', 'Lain'], notes: Array(8).fill('') },
    { values: ['', '5', '', 'Nama lama sebelum rename', '', '', '', 'Manual'], notes }
  ]);
  const row = findRekapRowForSubActivityFromLookup_(lookup, {
    sub_activity_id: 'stable-sub',
    sub_activity_name: 'Nama baru',
    formal_archive_name: 'Nama Formal Baru',
    folder_id: 'stable-folder',
    sort_order: '5',
    rekap_row_number: '8'
  });
  assert.strictEqual(row, 9);
});

integrationTest('rekap lookup - nomor berkas duplikat tidak boleh dipakai untuk menebak', () => {
  const lookup = makeRekapLookup([
    { values: ['', '7', '', 'Sub A', '', '', '', 'A'] },
    { values: ['', '7', '', 'Sub B', '', '', '', 'B'] }
  ]);
  const row = findRekapRowForSubActivityFromLookup_(lookup, {
    sub_activity_id: 'missing-sub',
    sub_activity_name: 'Tidak Ditemukan',
    formal_archive_name: 'Tidak Ditemukan',
    sort_order: '7'
  });
  assert.strictEqual(row, null);
});

integrationTest('rekap reconcile - baris benar-benar hilang aman dibuat ulang', () => {
  const lookup = makeRekapLookup([
    { values: ['', '3', '', 'Pelatihan Kepemimpinan Nasional Tk.II Angkatan X Tahun 2026', '', '', '', 'PKN Tk.II Angkatan X'] },
    { values: ['', '5', '', 'Pelatihan Kepemimpinan Pengawas Angkatan 2 Tahun 2026', '', '', '', 'PKP Angkatan 2'] }
  ]);
  const possibleRows = findPossibleRekapRowsFromLookup_(lookup, {
    sub_activity_id: 'pkp_angkatan_1',
    sub_activity_name: 'PKP Angkatan 1 Tahun 2026',
    formal_archive_name: 'Pelatihan Kepemimpinan Pengawas Angkatan 1 Tahun 2026',
    folder_id: 'folder-pkp-1',
    sort_order: '4'
  });
  assert.deepStrictEqual(possibleRows, []);
});

integrationTest('rekap lookup - angka Romawi tidak boleh cocok sebagai substring', () => {
  const existingNumerals = ['III', 'IV', 'VIII', 'IX', 'XII'];
  const lookup = makeRekapLookup(existingNumerals.map((numeral) => ({
    values: ['', '', '', 'Pelatihan Dasar CPNS Angkatan ' + numeral, '', '', '', 'Latsar CPNS Angkatan ' + numeral]
  })));
  ['I', 'II', 'V', 'VI', 'VII', 'X', 'XI'].forEach((numeral) => {
    const subActivity = {
      sub_activity_id: 'latsar_' + numeral.toLowerCase(),
      sub_activity_name: 'Latsar CPNS Angkatan ' + numeral,
      formal_archive_name: 'Pelatihan Dasar CPNS Angkatan ' + numeral
    };
    assert.strictEqual(
      findRekapRowForSubActivityFromLookup_(lookup, subActivity),
      null,
      'Angkatan ' + numeral + ' tidak boleh memakai baris angka Romawi lain'
    );
    assert.deepStrictEqual(
      findPossibleRekapRowsFromLookup_(lookup, subActivity),
      [],
      'Angkatan ' + numeral + ' harus dianggap benar-benar belum punya baris'
    );
  });

  assert.strictEqual(findRekapRowForSubActivityFromLookup_(lookup, {
    sub_activity_id: 'latsar_iii',
    sub_activity_name: 'Latsar CPNS Angkatan III',
    formal_archive_name: 'Pelatihan Dasar CPNS Angkatan III'
  }), 8, 'nama persis Angkatan III tetap harus ditemukan');
});

integrationTest('formulaSep_ - standalone web app memakai locale tanpa Document Properties atau probe sel', () => {
  Object.keys(formulaSepCache_).forEach((key) => { delete formulaSepCache_[key]; });
  const idSpreadsheet = {
    getId: () => 'ss-id-locale',
    getSpreadsheetLocale: () => 'id_ID',
    getSheets: () => { throw new Error('probe sel tidak boleh dijalankan'); }
  };
  const usSpreadsheet = {
    getId: () => 'ss-us-locale',
    getSpreadsheetLocale: () => 'en_US',
    getSheets: () => { throw new Error('probe sel tidak boleh dijalankan'); }
  };
  assert.strictEqual(formulaSep_(idSpreadsheet), ';');
  assert.strictEqual(formulaSep_(usSpreadsheet), ',');
  assert.strictEqual(formulaSep_({ getParent: () => idSpreadsheet }), ';');
});

integrationTest('rekap reconcile - nomor berkas tidak boleh dipakai sebagai identitas baris', () => {
  const lookup = makeRekapLookup([
    { values: ['', '7', '', 'Sub A', '', '', '', 'A'] },
    { values: ['', '7', '', 'Sub B', '', '', '', 'B'] }
  ]);
  const query = {
    sub_activity_id: 'missing-sub',
    sub_activity_name: 'Tidak Ditemukan',
    formal_archive_name: 'Tidak Ditemukan',
    sort_order: '7'
  };
  assert.deepStrictEqual(findPossibleRekapRowsFromLookup_(lookup, query), []);
  assert.strictEqual(findRekapRowForSubActivityFromLookup_(lookup, query), null);
});

integrationTest('nomor berkas sub-kegiatan - no_folder config tidak boleh dipakai sebagai nomor rekap', () => {
  assert.strictEqual(
    resolveSubActivityArchiveNumber_({ sub_activity_id: 'pkp_angkatan_1', no_folder: '1', sort_order: '7' }),
    '7'
  );
});

integrationTest('urutan sub-kegiatan - mengikuti sort_order secara numerik', () => {
  const rows = [
    { no_folder: '10', sort_order: '1' },
    { no_folder: '2', sort_order: '9' },
    { no_folder: '1', sort_order: '8' }
  ].sort(compareSubActivitiesByArchiveNumber_);
  assert.deepStrictEqual(rows.map((row) => row.sort_order), ['1', '8', '9']);
});

integrationTest('nomor arsip global - Latsar mulai tepat setelah jumlah Kepemimpinan aktif', () => {
  const activities = [
    { year: 2026, activity_id: 'kepemimpinan', is_active: 'TRUE', sort_order: 1 },
    { year: 2026, activity_id: 'latsar_cpns', is_active: 'TRUE', sort_order: 2 }
  ];
  const leadership = Array.from({ length: 7 }, (_, index) => ({
    year: 2026,
    activity_id: 'kepemimpinan',
    sub_activity_id: 'p' + (index + 1),
    sub_activity_name: 'Program ' + (index + 1),
    local_sort_order: index + 1,
    is_active: 'TRUE'
  }));
  const latsar = [
    ['xii', 'Latsar CPNS Angkatan XII'], ['iii', 'Latsar CPNS Angkatan III'],
    ['ix', 'Latsar CPNS Angkatan IX'], ['i', 'Latsar CPNS Angkatan I'],
    ['vi', 'Latsar CPNS Angkatan VI'], ['kutim2', 'Latsar CPNS Kutim Angkatan 2'],
    ['xi', 'Latsar CPNS Angkatan XI'], ['iv', 'Latsar CPNS Angkatan IV'],
    ['ii', 'Latsar CPNS Angkatan II'], ['viii', 'Latsar CPNS Angkatan VIII'],
    ['v', 'Latsar CPNS Angkatan V'], ['x', 'Latsar CPNS Angkatan X'],
    ['vii', 'Latsar CPNS Angkatan VII'], ['kutim1', 'Latsar CPNS Kutim Angkatan 1']
  ].map((row) => ({
    year: 2026,
    activity_id: 'latsar_cpns',
    sub_activity_id: row[0],
    sub_activity_name: row[1],
    is_active: 'TRUE'
  }));

  const plan = buildGlobalArchiveNumberPlan_(activities, [...leadership, ...latsar]);
  const byId = {};
  plan.activeAssignments.forEach((assignment) => { byId[assignment.subActivityId] = assignment.globalNumber; });
  assert.strictEqual(byId.i, 8);
  assert.strictEqual(byId.ii, 9);
  assert.strictEqual(byId.iii, 10);
  assert.strictEqual(byId.xii, 19);
  assert.strictEqual(byId.kutim1, 20);
  assert.strictEqual(byId.kutim2, 21);
});

integrationTest('nomor arsip global - hapus merapatkan dan restore menggeser kembali', () => {
  const activities = [
    { year: 2026, activity_id: 'kepemimpinan', is_active: 'TRUE', sort_order: 1 },
    { year: 2026, activity_id: 'latsar_cpns', is_active: 'TRUE', sort_order: 2 }
  ];
  const rows = [
    { year: 2026, activity_id: 'kepemimpinan', sub_activity_id: 'p1', local_sort_order: 1, is_active: 'TRUE' },
    { year: 2026, activity_id: 'kepemimpinan', sub_activity_id: 'p2', local_sort_order: 2, is_active: 'FALSE' },
    { year: 2026, activity_id: 'kepemimpinan', sub_activity_id: 'p3', local_sort_order: 3, is_active: 'TRUE' },
    { year: 2026, activity_id: 'latsar_cpns', sub_activity_id: 'l1', sub_activity_name: 'Latsar CPNS Angkatan I', is_active: 'TRUE' }
  ];
  let plan = buildGlobalArchiveNumberPlan_(activities, rows);
  assert.deepStrictEqual(
    plan.activeAssignments.map((a) => a.subActivityId + ':' + a.globalNumber),
    ['p1:1', 'p3:2', 'l1:3']
  );

  rows[1].is_active = 'TRUE';
  plan = buildGlobalArchiveNumberPlan_(activities, rows);
  assert.deepStrictEqual(
    plan.activeAssignments.map((a) => a.subActivityId + ':' + a.globalNumber),
    ['p1:1', 'p2:2', 'p3:3', 'l1:4']
  );
});

integrationTest('rekap reconcile - nomor berkas berbeda dari No Folder harus diperbaiki', () => {
  const notes = Array(8).fill('');
  notes[3] = buildRekapIdentityMarker_({ sub_activity_id: 'pkp_angkatan_1', folder_id: 'folder-pkp-1' });
  const formulas = Array(8).fill('');
  formulas[7] = '=HYPERLINK("https://drive.google.com/drive/folders/folder-pkp-1"; "PKP Angkatan 1")';
  const lookup = makeRekapLookup([{
    values: ['', '7', '', 'Pelatihan Kepemimpinan Pengawas Angkatan 1', '', '', '', 'PKP Angkatan 1', '4'],
    formulas,
    notes
  }]);
  assert.strictEqual(rekapIdentityNeedsRepair_(lookup, 8, {}, {
    sub_activity_id: 'pkp_angkatan_1',
    folder_id: 'folder-pkp-1',
    formal_archive_name: 'Pelatihan Kepemimpinan Pengawas Angkatan 1',
    no_folder: '1',
    sort_order: '7'
  }), true);
});

integrationTest('rekap append - memilih nomor kosong terkecil dari kolom No Folder', () => {
  const lookup = makeRekapLookup([
    { values: ['', '1', '', 'A', '', '', '', 'A', '1'] },
    { values: ['', '2', '', 'B', '', '', '', 'B', '2'] },
    { values: ['', '3', '', 'C', '', '', '', 'C', '3'] },
    { values: ['', '5', '', 'D', '', '', '', 'D', '5'] }
  ]);
  assert.strictEqual(getNextAvailableRekapArchiveNumber_(lookup), '4');
});
