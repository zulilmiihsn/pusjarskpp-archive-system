const assert = require('assert');
const { loadGasScripts, resetMocks, Properties, mockFiles } = require('./gas-mocks.js');

console.log('Running Integration Tests with GAS Mocks...\n');

let passed = 0;
let failed = 0;

function test(name, fn) {
  try {
    resetMocks();
    fn();
    console.log(`  ✓ ${name}`);
    passed++;
  } catch (err) {
    console.error(`  ✗ ${name}`);
    console.error(err);
    failed++;
  }
}

// 1. Load the scripts into global scope
try {
  loadGasScripts();
  console.log('GAS Scripts loaded successfully.');
} catch (e) {
  console.error('Failed to load GAS scripts:', e);
  process.exit(1);
}

// --- Auth guard regression tests (hasil audit hardening 2026-06) ---

test('sha256Hex_ - kompatibel dengan SHA-256 standar', () => {
  assert.strictEqual(
    sha256Hex_('abc'),
    'ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad'
  );
});

test('workspace archive sharing - pemegang link hanya Restricted', () => {
  const sharingCalls = [];
  const folder = {
    getSharingAccess: function () { return 'ANYONE_WITH_LINK'; },
    setSharing: function (access, permission) {
      sharingCalls.push({ access, permission });
      return folder;
    }
  };
  const report = [];

  wsEnsureRestrictedSharing_(folder, report);

  assert.deepStrictEqual(sharingCalls, [{
    access: DriveApp.Access.PRIVATE,
    permission: DriveApp.Permission.NONE
  }]);
});

test('pbkdf2Like_ - hasil iterasi kompatibel dengan hash lama', () => {
  assert.strictEqual(
    pbkdf2Like_('pass', 'Admin', 'abc', 3),
    'dd70a2b952cafc7a7448224eaf98fb0ae66a0ab82077bf5080a86bace074f460abc'
  );
});

test('session helper - simpan durable dan cache baca cepat', () => {
  const session = { username: 'admin', role: 'admin', expiresAt: Date.now() + 60000 };
  saveSession_('cached-session', session);
  assert.ok(Properties['sess_cached-session']);
  assert.strictEqual(loadSession_('cached-session').username, 'admin');
  deleteSession_('cached-session');
  assert.strictEqual(loadSession_('cached-session'), null);
});

// Buat sesi valid langsung di Script Properties (meniru output login AuthService).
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

test('requireAuth_ - tolak tanpa _sessionId', () => {
  assert.throws(() => requireAuth_({}), /Sesi login tidak ditemukan/);
});

test('requireAuth_ - tolak sesi yang sudah kedaluwarsa', () => {
  Properties['sess_expired'] = JSON.stringify({ role: 'admin', expiresAt: Date.now() - 1000 });
  assert.throws(() => requireAuth_({ _sessionId: 'expired' }), /berakhir/);
});

test('requireAuth_ - lolos untuk sesi valid & kembalikan role', () => {
  const sid = makeSession('user');
  const user = requireAuth_({ _sessionId: sid });
  assert.strictEqual(user.role, 'user');
});

test('requireAuth_ - tidak mengikat sesi portal ke email Google', () => {
  Properties.sess_cross_google = JSON.stringify({
    accountId: 'acc-admin',
    username: 'admin',
    role: 'admin',
    displayName: 'Administrator',
    activeEmail: 'akun-lama@example.net',
    expiresAt: Date.now() + 60000
  });
  assert.strictEqual(requireAuth_({ _sessionId: 'cross_google' }).username, 'admin');
});

test('akses role ditolak bersifat nonfatal dan menyebut identitas portal', () => {
  const sid = makeSession('user');
  const response = wrapApi_(() => requireAdmin_({ _sessionId: sid }));
  assert.strictEqual(response.success, false);
  assert.strictEqual(response.errorCode, 'ACCESS_DENIED');
  assert.match(response.error, /username portal "user"/);
  assert.ok(Properties['sess_' + sid], 'sesi tidak boleh dihapus saat akses ditolak');
});

test('requireAdmin_ - tolak sesi non-admin', () => {
  const sid = makeSession('user');
  assert.throws(() => requireAdmin_({ _sessionId: sid }), /Hanya admin/);
});

test('requireAdmin_ - lolos untuk sesi admin', () => {
  const sid = makeSession('admin');
  const user = requireAdmin_({ _sessionId: sid });
  assert.strictEqual(user.role, 'admin');
});

test('deleteArchive - role user boleh menghapus melalui app, guest ditolak', () => {
  // Tanpa sesi: harus throw di guard SEBELUM operasi apa pun.
  assert.throws(() => ArchiveController.deleteArchive({ archiveId: 'ARC-1' }), /Sesi login/i);

  const originalDeleteCore = ArchiveController._deleteArchiveCore_;
  ArchiveController._deleteArchiveCore_ = () => ({ success: true });
  const sid = makeSession('user');
  try {
    assert.deepStrictEqual(
      ArchiveController.deleteArchive({ _sessionId: sid, archiveId: 'ARC-1', year: 2026 }),
      { success: true }
    );
  } finally {
    ArchiveController._deleteArchiveCore_ = originalDeleteCore;
  }

  const guestSid = makeSession('guest');
  assert.throws(
    () => ArchiveController.deleteArchive({ _sessionId: guestSid, archiveId: 'ARC-1' }),
    /Hanya petugas atau admin/
  );
});

test('B1 - deleteSubActivity & trashArchiveFolder admin-only', () => {
  const sid = makeSession('user');
  assert.throws(() => SubActivityController.deleteSubActivity({ _sessionId: sid, activityId: 'a', subActivityId: 's' }), /Hanya admin/);
  assert.throws(() => DriveController.trashArchiveFolder({ _sessionId: sid, folderId: 'f' }), /Hanya admin/);
});

test('B6 - requireAdminIfWorkspaceSecured_ fail-closed saat baca akun gagal', () => {
  // Workspace dianggap terpasang (configSpreadsheetId ada) tapi spreadsheet tak bisa dibuka
  // -> listAccounts melempar -> harus DITOLAK (throw), bukan diloloskan (return null).
  Properties['CONFIG_SPREADSHEET_ID'] = 'ss-yang-tidak-ada';
  const sid = makeSession('admin');
  assert.throws(() => requireAdminIfWorkspaceSecured_({ _sessionId: sid }), /Akses ditolak/);
});

function makeRekapLookup(rows) {
  return {
    startRow: 8,
    noteRow: 8 + rows.length,
    nomorBerkasCol: 2,
    uraianCol: 4,
    noLaciCol: 8,
    noFolderCol: 9,
    values: rows.map(row => row.values),
    formulas: rows.map(row => row.formulas || Array(9).fill('')),
    notes: rows.map(row => row.notes || Array(9).fill(''))
  };
}

test('rekap lookup - folder_id menang atas rekap_row_number basi dan nama duplikat', () => {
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

test('rekap lookup - marker stabil tetap menemukan baris setelah rename/sort', () => {
  const notes = Array(8).fill('');
  notes[3] = buildRekapIdentityMarker_({
    sub_activity_id: 'stable-sub',
    folder_id: 'stable-folder'
  });
  const lookup = makeRekapLookup([
    { values: ['', '1', '', 'Baris lain', '', '', '', 'Lain'], notes: Array(8).fill('') },
    { values: ['', '5', '', 'Nama lama sebelum rename', '', '', '', 'Manual'], notes: notes }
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

test('rekap lookup - nomor berkas duplikat tidak boleh dipakai untuk menebak', () => {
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

test('rekap reconcile - baris benar-benar hilang aman dibuat ulang', () => {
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

test('rekap lookup - angka Romawi tidak boleh cocok sebagai substring', () => {
  const existingNumerals = ['III', 'IV', 'VIII', 'IX', 'XII'];
  const lookup = makeRekapLookup(existingNumerals.map(function (numeral) {
    return {
      values: [
        '',
        '',
        '',
        'Pelatihan Dasar CPNS Angkatan ' + numeral,
        '',
        '',
        '',
        'Latsar CPNS Angkatan ' + numeral
      ]
    };
  }));
  ['I', 'II', 'V', 'VI', 'VII', 'X', 'XI'].forEach(function (numeral) {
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

test('formulaSep_ - standalone web app memakai locale tanpa Document Properties atau probe sel', () => {
  formulaSep_._m = {};
  const idSpreadsheet = {
    getId: function () { return 'ss-id-locale'; },
    getSpreadsheetLocale: function () { return 'id_ID'; },
    getSheets: function () { throw new Error('probe sel tidak boleh dijalankan'); }
  };
  const usSpreadsheet = {
    getId: function () { return 'ss-us-locale'; },
    getSpreadsheetLocale: function () { return 'en_US'; },
    getSheets: function () { throw new Error('probe sel tidak boleh dijalankan'); }
  };
  assert.strictEqual(formulaSep_(idSpreadsheet), ';');
  assert.strictEqual(formulaSep_(usSpreadsheet), ',');
  assert.strictEqual(formulaSep_({
    getParent: function () { return idSpreadsheet; }
  }), ';');
});

test('rekap reconcile - nomor berkas tidak boleh dipakai sebagai identitas baris', () => {
  const lookup = makeRekapLookup([
    { values: ['', '7', '', 'Sub A', '', '', '', 'A'] },
    { values: ['', '7', '', 'Sub B', '', '', '', 'B'] }
  ]);
  const possibleRows = findPossibleRekapRowsFromLookup_(lookup, {
    sub_activity_id: 'missing-sub',
    sub_activity_name: 'Tidak Ditemukan',
    formal_archive_name: 'Tidak Ditemukan',
    sort_order: '7'
  });
  assert.deepStrictEqual(possibleRows, []);
  assert.strictEqual(findRekapRowForSubActivityFromLookup_(lookup, {
    sub_activity_id: 'missing-sub',
    sub_activity_name: 'Tidak Ditemukan',
    formal_archive_name: 'Tidak Ditemukan',
    sort_order: '7'
  }), null);
});

test('nomor berkas sub-kegiatan - no_folder config tidak boleh dipakai sebagai nomor rekap', () => {
  const sub = {
    sub_activity_id: 'pkp_angkatan_1',
    no_folder: '1',
    sort_order: '7'
  };
  assert.strictEqual(resolveSubActivityArchiveNumber_(sub), '7');
});

test('urutan sub-kegiatan - mengikuti sort_order secara numerik', () => {
  const rows = [
    { no_folder: '10', sort_order: '1' },
    { no_folder: '2', sort_order: '9' },
    { no_folder: '1', sort_order: '8' }
  ].sort(compareSubActivitiesByArchiveNumber_);
  assert.deepStrictEqual(rows.map(row => row.sort_order), ['1', '8', '9']);
});

test('nomor arsip global - Latsar mulai tepat setelah jumlah Kepemimpinan aktif', () => {
  const activities = [
    { year: 2026, activity_id: 'kepemimpinan', is_active: 'TRUE', sort_order: 1 },
    { year: 2026, activity_id: 'latsar_cpns', is_active: 'TRUE', sort_order: 2 }
  ];
  const leadership = Array.from({ length: 7 }, function (_, index) {
    return {
      year: 2026,
      activity_id: 'kepemimpinan',
      sub_activity_id: 'p' + (index + 1),
      sub_activity_name: 'Program ' + (index + 1),
      local_sort_order: index + 1,
      is_active: 'TRUE'
    };
  });
  const latsar = [
    ['xii', 'Latsar CPNS Angkatan XII'],
    ['iii', 'Latsar CPNS Angkatan III'],
    ['ix', 'Latsar CPNS Angkatan IX'],
    ['i', 'Latsar CPNS Angkatan I'],
    ['vi', 'Latsar CPNS Angkatan VI'],
    ['kutim2', 'Latsar CPNS Kutim Angkatan 2'],
    ['xi', 'Latsar CPNS Angkatan XI'],
    ['iv', 'Latsar CPNS Angkatan IV'],
    ['ii', 'Latsar CPNS Angkatan II'],
    ['viii', 'Latsar CPNS Angkatan VIII'],
    ['v', 'Latsar CPNS Angkatan V'],
    ['x', 'Latsar CPNS Angkatan X'],
    ['vii', 'Latsar CPNS Angkatan VII'],
    ['kutim1', 'Latsar CPNS Kutim Angkatan 1']
  ].map(function (row) {
    return {
      year: 2026,
      activity_id: 'latsar_cpns',
      sub_activity_id: row[0],
      sub_activity_name: row[1],
      is_active: 'TRUE'
    };
  });

  const plan = buildGlobalArchiveNumberPlan_(activities, leadership.concat(latsar));
  const byId = {};
  plan.activeAssignments.forEach(function (assignment) {
    byId[assignment.subActivityId] = assignment.globalNumber;
  });
  assert.strictEqual(byId.i, 8);
  assert.strictEqual(byId.ii, 9);
  assert.strictEqual(byId.iii, 10);
  assert.strictEqual(byId.xii, 19);
  assert.strictEqual(byId.kutim1, 20);
  assert.strictEqual(byId.kutim2, 21);
});

test('nomor arsip global - hapus merapatkan dan restore menggeser kembali', () => {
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
    plan.activeAssignments.map(function (assignment) { return assignment.subActivityId + ':' + assignment.globalNumber; }),
    ['p1:1', 'p3:2', 'l1:3']
  );

  rows[1].is_active = 'TRUE';
  plan = buildGlobalArchiveNumberPlan_(activities, rows);
  assert.deepStrictEqual(
    plan.activeAssignments.map(function (assignment) { return assignment.subActivityId + ':' + assignment.globalNumber; }),
    ['p1:1', 'p2:2', 'p3:3', 'l1:4']
  );
});

test('rekap reconcile - nomor berkas berbeda dari No Folder harus diperbaiki', () => {
  const notes = Array(8).fill('');
  notes[3] = buildRekapIdentityMarker_({
    sub_activity_id: 'pkp_angkatan_1',
    folder_id: 'folder-pkp-1'
  });
  const formulas = Array(8).fill('');
  formulas[7] = '=HYPERLINK("https://drive.google.com/drive/folders/folder-pkp-1"; "PKP Angkatan 1")';
  const lookup = makeRekapLookup([{
    values: ['', '7', '', 'Pelatihan Kepemimpinan Pengawas Angkatan 1', '', '', '', 'PKP Angkatan 1', '4'],
    formulas: formulas,
    notes: notes
  }]);
  assert.strictEqual(rekapIdentityNeedsRepair_(lookup, 8, {}, {
    sub_activity_id: 'pkp_angkatan_1',
    folder_id: 'folder-pkp-1',
    formal_archive_name: 'Pelatihan Kepemimpinan Pengawas Angkatan 1',
    no_folder: '1',
    sort_order: '7'
  }), true);
});

test('rekap append - memilih nomor kosong terkecil dari kolom No Folder', () => {
  const lookup = makeRekapLookup([
    { values: ['', '1', '', 'A', '', '', '', 'A', '1'] },
    { values: ['', '2', '', 'B', '', '', '', 'B', '2'] },
    { values: ['', '3', '', 'C', '', '', '', 'C', '3'] },
    { values: ['', '5', '', 'D', '', '', '', 'D', '5'] }
  ]);
  assert.strictEqual(getNextAvailableRekapArchiveNumber_(lookup), '4');
});

// --- ParseEngine: deteksi arah surat masuk/keluar (autofill) ---

test('ParseEngine.detectDirection - KOP Lembaga Administrasi Negara = keluar', () => {
  assert.strictEqual(ParseEngine.detectDirection('PEMERINTAH\nLembaga Administrasi Negara\nNomor: 1', ''), 'keluar');
});

test('ParseEngine.detectDirection - toleran spasi/case OCR', () => {
  assert.strictEqual(ParseEngine.detectDirection('lembaga  administrasi   negara', ''), 'keluar');
});

test('ParseEngine.detectDirection - tanpa KOP itu = masuk', () => {
  assert.strictEqual(ParseEngine.detectDirection('Dinas Pendidikan Provinsi\nNomor: 2', ''), 'masuk');
});

test('ParseEngine.analyze - surat MASUK boleh mengisi kode_klasifikasi', () => {
  const txt = 'Dinas X\nNomor: 100/AB.02/2025\nKode: KP.01.02\nPerihal: Undangan rapat\n\nIsi surat...';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.strictEqual(r.documentDirection, 'masuk');
  assert.ok(r.fields.kode_klasifikasi && r.fields.kode_klasifikasi.value, 'kode_klasifikasi boleh terisi untuk surat masuk');
});

test('ParseEngine.analyze - surat KELUAR boleh mengisi kode_klasifikasi', () => {
  const txt = 'Lembaga Administrasi Negara\nNomor: 100/AB.02/2025\nKode: KP.01.02\nPerihal: Undangan rapat\n\nIsi surat...';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.strictEqual(r.documentDirection, 'keluar');
  assert.ok(r.fields.kode_klasifikasi && r.fields.kode_klasifikasi.value, 'kode_klasifikasi harus terisi untuk surat keluar');
});

test('ParseEngine.analyze - nomor surat diekstrak apa adanya tanpa paksa arah keluar', () => {
  const txt = 'Dinas X\nNomor: 273/P.3/PDP.07.1\nPerihal: Surat pemanggilan\n\nIsi surat...';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.strictEqual(r.documentDirection, 'masuk', 'Dinas X tanpa KOP LAN RI harus tetap surat masuk');
  assert.strictEqual(r.fields.nomor_surat.value, '273/P.3/PDP.07.1', 'Nomor Surat harus tetap full apa adanya');
});

test('ParseEngine.analyze - tanggal dateline header terbaca', () => {
  const txt = 'Lembaga Administrasi Negara\nNomor: 273/P.3/PDP.07.1\nSamarinda, 13 Desember 2025\nPerihal: Undangan\n\nIsi\n\nKepala\nBudi';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.ok(r.fields.tanggal, 'tanggal harus terisi');
  assert.strictEqual(r.fields.tanggal.value, '2025-12-13');
});

test('ParseEngine.analyze - tanggal berkata-kunci di body terbaca', () => {
  const txt = 'Dinas X\nNomor: 100/AB.02/2025\nPerihal: Rapat\n\nPada tanggal 17 Maret 2026 akan diadakan rapat.\n\nHormat kami,\nKepala';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.ok(r.fields.tanggal, 'tanggal di body (berkata-kunci) harus terbaca');
  assert.strictEqual(r.fields.tanggal.value, '2026-03-17');
});

test('ParseEngine.analyze - dateline kota di body walau tanpa blok tanda tangan', () => {
  const txt = 'Pemkot\nNomor: 5/X/2026\nPerihal: Edaran\nYth. Bapak\nSamarinda, 1 April 2026\n\nIsi surat panjang sekali di sini ya.';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.ok(r.fields.tanggal, 'dateline kota harus terbaca walau body tak punya tanda tangan');
  assert.strictEqual(r.fields.tanggal.value, '2026-04-01');
});

test('ParseEngine.analyze - dateline header menang atas tanggal lain di isi', () => {
  const txt = 'Pemkot\nNomor: 9/IX/2026\nSamarinda, 5 Februari 2026\nPerihal: Lap\nYth Bapak\n\nKegiatan berlangsung 20 Januari 2026 hingga selesai dengan lancar.';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.ok(r.fields.tanggal, 'tanggal harus terisi');
  assert.strictEqual(r.fields.tanggal.value, '2026-02-05', 'dateline (5 Feb) harus menang, bukan tanggal di isi (20 Jan)');
});

test('ParseEngine.analyze - tanggal polos di body (tanda tangan gambar) tetap terbaca', () => {
  // Tak ada blok tanda tangan teks; dateline polos jatuh ke body.
  const txt = 'Dinas X\nNomor: 100/AB.02/2025\nPerihal: Undangan\nYth. Bapak\n\nIsi undangan rapat di sini.\n\n13 Desember 2025';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.ok(r.fields.tanggal, 'tanggal polos di body harus terbaca');
  assert.strictEqual(r.fields.tanggal.value, '2025-12-13');
});

test('ParseEngine.analyze - uraian berhenti di label field berikutnya (export OCR tanpa baris kosong)', () => {
  // Export Google Drive menghilangkan baris kosong, jadi Perihal tidak boleh
  // menelan baris Kode/Sifat/isi surat sesudahnya.
  const txt = 'LEMBAGA ADMINISTRASI NEGARA\nNomor: 123/P.4/HK.01/2026\nPerihal: Undangan Rapat Koordinasi\nKode: HK.01\nSifat dokumen: Terbatas\nSehubungan dengan program pelatihan tahun 2026.';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.ok(r.fields.uraian_informasi_item, 'uraian harus terisi');
  assert.strictEqual(r.fields.uraian_informasi_item.value, 'Undangan Rapat Koordinasi');
});

test('ParseEngine.analyze - sifat dokumen terbaca sebagai klasifikasi akses', () => {
  const txt = 'Lembaga Administrasi Negara\nNomor: 123/P.4/HK.01/2026\nSifat dokumen: Terbatas\nPerihal: Undangan rapat';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.ok(r.fields.klasifikasi_akses, 'klasifikasi_akses harus terisi dari label Sifat dokumen');
  assert.strictEqual(r.fields.klasifikasi_akses.value, 'Terbatas');
});

test('ParseEngine.analyze - kepada tidak menelan baris di Tempat', () => {
  // Meniru export OCR Google: baris kosong hilang, "di Tempat" menempel di baris penerima.
  const txt = [
    'LEMBAGA ADMINISTRASI NEGARA',
    'PUSAT PENGEMBANGAN KOMPETENSI',
    'Nomor: 123/P.4/HK.01/2026',
    'Jakarta, 15 Januari 2026',
    'Kepada Yth. Kepala Bagian Umum di Tempat',
    'Perihal: Undangan Rapat Koordinasi Program Pelatihan',
    'Kode: HK.01',
    'Sifat dokumen: Terbatas',
    'Sehubungan dengan pelaksanaan program pelatihan tahun 2026,',
    'dengan ini dimohon kehadiran Bapak/Ibu pada rapat koordinasi',
    'yang akan dilaksanakan pada hari Senin, 26 Januari 2026 pukul 09.00 WIB.',
    'Demikian disampaikan, atas perhatian Bapak/Ibu diucapkan terima kasih.',
    'Kepala Pusat,',
    'Tanda tangan elektronik',
    'Dr. Uji Coba, S.E.'
  ].join('\n');
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.ok(r.fields.kepada, 'kepada harus terisi');
  assert.strictEqual(r.fields.kepada.value, 'Kepala Bagian Umum');
  assert.strictEqual(r.fields.uraian_informasi_item.value, 'Undangan Rapat Koordinasi Program Pelatihan');
});

test('ParseEngine.analyze - urutan baris OCR Google (dateline di bawah Kepada Yth.)', () => {
  // Teks persis hasil export OCR Google Drive dari PDF scan uji: baris
  // dateline berpindah ke bawah "Kepada Yth.", badan menjadi paragraf.
  const txt = [
    'LEMBAGA ADMINISTRASI NEGARA',
    'PUSAT PENGEMBANGAN KOMPETENSI',
    'Nomor: 123/P.4/HK.01/2026',
    'Kepada Yth.',
    'Jakarta, 15 Januari 2026',
    'Kepala Bagian Umum',
    'di Tempat',
    'Perihal: Undangan Rapat Koordinasi Program',
    'Pelatihan',
    'Kode: HK.01',
    'Sifat dokumen: Terbatas',
    'Sehubungan dengan pelaksanaan program pelatihan tahun 2026, dengan ini dimohon kehadiran Bapak/Ibu pada rapat koordinasi yang akan dilaksanakan pada hari Senin, 26 Januari 2026 pukul 09.00 WIB melalui ruang rapat utama.',
    'Demikian disampaikan, atas perhatian dan kehadiran Bapak/Ibu diucapkan terima kasih.',
    'Kepala Pusat,',
    'Tanda tangan elektronik',
    'Dr. Uji Coba, S.E.'
  ].join('\n');
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.strictEqual(r.fields.kepada && r.fields.kepada.value, 'Kepala Bagian Umum');
  assert.strictEqual(r.fields.uraian_informasi_item && r.fields.uraian_informasi_item.value, 'Undangan Rapat Koordinasi Program Pelatihan');
  assert.strictEqual(r.fields.klasifikasi_akses && r.fields.klasifikasi_akses.value, 'Terbatas');
  assert.strictEqual(r.fields.tanggal && r.fields.tanggal.value, '2026-01-15');
  assert.ok(r.fields.tanda_tangan && r.fields.tanda_tangan.value && r.fields.tanda_tangan.value.nama,
    'nama penandatangan harus terbaca dari blok tanda tangan');
  assert.strictEqual(r.fields.tanda_tangan.value.nama, 'Dr. Uji Coba, S.E');
});

// --- Ekstraksi isi dokumen via konversi (OCR/convert) untuk autofill ---

function fakeFile(id, sizeBytes) {
  return { getId: () => id, getSize: () => sizeBytes || 1000, getName: () => 'surat.pdf' };
}

test('extractTextViaConversion_ - PDF kecil dengan teks: jalur cepat text_id, hapus doc sementara', () => {
  global._driveMock.copyResult = { id: 'tmp-doc-1' };
  global._driveMock.exportText = 'LAN RI Kalimantan Timur\nNomor: 100/AB.02/2025';
  const out = extractTextViaConversion_(fakeFile('file-1'), 'application/pdf');
  assert.strictEqual(out.method, 'text_id');
  assert.ok(out.text.indexOf('Kalimantan Timur') >= 0, 'harus mengembalikan teks hasil export');
  assert.deepStrictEqual(global._driveMock.removed, ['tmp-doc-1'], 'doc sementara wajib dihapus');
});

test('extractTextViaConversion_ - PDF tanpa teks: fallback ke OCR id', () => {
  global._driveMock.copyResult = { id: 'tmp-doc-1b' };
  global._driveMock.exportText = '';
  const out = extractTextViaConversion_(fakeFile('file-1b'), 'application/pdf');
  assert.strictEqual(out.method, 'ocr_id');
  assert.strictEqual(out.text, '');
  assert.ok(global._driveMock.removed.length >= 2, 'kedua salinan sementara wajib dihapus');
});

test('extractTextViaConversion_ - Word: convert tanpa OCR', () => {
  global._driveMock.copyResult = { id: 'tmp-doc-2' };
  global._driveMock.exportText = 'Isi dokumen word';
  const out = extractTextViaConversion_(fakeFile('file-2'), 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
  assert.strictEqual(out.method, 'convert');
  assert.ok(out.text.indexOf('word') >= 0);
});

test('extractTextViaConversion_ - file terlalu besar dilewati (jaga kuota)', () => {
  const out = extractTextViaConversion_(fakeFile('file-3', 30 * 1024 * 1024), 'application/pdf');
  assert.strictEqual(out.method, 'skipped_too_large');
  assert.strictEqual(out.text, '');
});

// --- Hitung halaman PDF (jumlah lembar) ---

test('countPagesFromPdfChunk_ - ambil /Count milik /Pages, bukan outline', () => {
  // Outline /Count 99 muncul DULUAN; page-tree /Count 12 yang benar.
  const pdf = '/Type /Outlines /Count 99 /First 5 0 R\n<< /Type /Pages /Kids [3 0 R] /Count 12 >>';
  assert.strictEqual(countPagesFromPdfChunk_(pdf, true), 12);
});

test('countPagesFromPdfChunk_ - urutan key /Count sebelum /Type /Pages', () => {
  const pdf = '<< /Count 7 /Kids [1 0 R] /Type /Pages >>';
  assert.strictEqual(countPagesFromPdfChunk_(pdf, true), 7);
});

test('countPagesFromPdfChunk_ - PDF merge: ambil count terbesar (root), bukan sub-tree', () => {
  const pdf = '<< /Type /Pages /Count 10 >> ... << /Type /Pages /Count 50 /Kids [..] >>';
  assert.strictEqual(countPagesFromPdfChunk_(pdf, true), 50);
});

test('countPagesFromPdfChunk_ - fallback hitung /Type /Page hanya bila isi penuh', () => {
  const pdf = '/Type /Page x /Type /Page y /Type /Page z';
  assert.strictEqual(countPagesFromPdfChunk_(pdf, true), 3, 'isi penuh: boleh hitung /Type /Page');
  assert.strictEqual(countPagesFromPdfChunk_(pdf, false), 0, 'potongan: jangan hitung /Type /Page (undercount)');
});

test('countPagesFromPdfChunk_ - /Pages tak ketemu, fallback ke /Count apa pun', () => {
  const pdf = 'no page tree here /Count 4 somewhere';
  assert.strictEqual(countPagesFromPdfChunk_(pdf, false), 4);
});

test('Drive menolak pemeriksaan gagal atau tidak lengkap dan memeriksa semua halaman', () => {
  const original = Drive.Files.list;
  const folder = { getId: () => 'folder' };
  try {
    Drive.Files.list = () => { throw new Error('Drive unavailable'); };
    assert.throws(() => getUniqueFileName_(folder, 'Uji.pdf'), /belum bisa diperiksa/);
    Drive.Files.list = () => ({ files: [], incompleteSearch: true });
    assert.throws(() => getUniqueFileName_(folder, 'Uji.pdf'), /belum lengkap/);
    Drive.Files.list = ({ q, pageToken }) => {
      if (q.includes('(2)')) return { files: [] };
      if (pageToken) return { files: [{ id: 'other' }] };
      return { files: [{ id: 'self' }], nextPageToken: 'next' };
    };
    assert.strictEqual(getUniqueFileName_(folder, 'Uji.pdf', 'self'), 'Uji (2).pdf');
    Drive.Files.list = () => ({ files: [{ id: 'self' }] });
    assert.strictEqual(getUniqueFileName_(folder, 'Uji.pdf', 'self'), 'Uji.pdf');
  } finally {
    Drive.Files.list = original;
  }
});

test('Lock bertingkat hanya diambil sekali dan dilepas oleh pemanggil luar walau penulisan gagal', () => {
  const original = LockService.getScriptLock;
  let held = false;
  let acquisitions = 0;
  let releases = 0;
  try {
    LockService.getScriptLock = () => {
      let owner = false;
      return {
        hasLock: () => owner,
        waitLock() {
          if (held) throw new Error('Lock timeout');
          held = owner = true;
          acquisitions++;
        },
        releaseLock() {
          assert.ok(owner);
          held = owner = false;
          releases++;
        }
      };
    };
    assert.throws(() => withLock_(() => {
      withLock_(() => assert.ok(held));
      assert.ok(held);
      withLock_(() => { throw new Error('gagal menulis'); });
    }), /gagal menulis/);
    assert.deepStrictEqual([acquisitions, releases, held], [1, 1, false]);
    withLock_(() => assert.ok(held));
    assert.deepStrictEqual([acquisitions, releases, held], [2, 2, false]);
  } finally {
    LockService.getScriptLock = original;
  }
});

test('Lock gagal tidak menjalankan aksi dan retry lock tidak mengulang aksi yang gagal', () => {
  const original = LockService.getScriptLock;
  let attempts = 0;
  let runs = 0;
  try {
    LockService.getScriptLock = () => ({
      hasLock: () => false,
      waitLock: () => { if (++attempts !== 4) throw new Error('busy'); },
      releaseLock: () => {}
    });
    const action = () => { runs++; throw new Error('write'); };
    assert.throws(() => withLock_(action), /busy/);
    assert.strictEqual(runs, 0);
    assert.throws(() => withLock_(action), /write/);
    assert.strictEqual(runs, 1);
  } finally {
    LockService.getScriptLock = original;
  }
});

test('Pembersihan otomatis hanya membuang salinan baru yang terbukti tanpa log', () => {
  const original = ConfigRepository.getArchiveLogByFileId;
  const trashed = [];
  const old = String(Date.now() - PENDING_COPY_TTL_MS - 1000);
  try {
    for (const id of ['copy', 'source', 'legacy', 'logged', 'unknown']) {
      mockFiles[id] = { setTrashed: () => trashed.push(id) };
      Properties[PENDING_COPY_PREFIX + id] = id === 'legacy' ? old : (id === 'source' ? 'source:' : 'copy:') + old;
    }
    ConfigRepository.getArchiveLogByFileId = id => {
      if (id === 'unknown') throw new Error('offline');
      return id === 'logged' ? { archive_id: 'A' } : null;
    };
    assert.strictEqual(sweepOrphanPendingCopies_(), 1);
    assert.deepStrictEqual(trashed, ['copy']);
    assert.ok(Properties[PENDING_COPY_PREFIX + 'unknown']);
  } finally {
    ConfigRepository.getArchiveLogByFileId = original;
  }
});

test('Status folder membedakan ID di hyperlink, rumus, nama tanpa tautan dan berkas identik', () => {
  const original = [global.openSpreadsheetById_, global.findExistingDetailSheet_, global.findNoteRow_,
    global.getDetailColumnMap_, global.getArchiveSpreadsheetId_, ConfigRepository.getArchiveLogFileIdMap,
    DriveService.listFolderContent, global.requireWithinWorkspace_, global._resolveArchiveContext_];
  const ids = ['d', 'e', 'f', 'g', 'h'].map(s => s.repeat(30));
  const files = ids.map((id, i) => ({ id, mimeType: 'application/pdf', name: 'Surat ' + i + '.pdf', sha256Checksum: i === 2 ? 'sha0' : 'sha' + i }));
  const rows = [0, 1, 4].map(i => ['01', files[i].name, 'Arsip']);
  try {
    global.openSpreadsheetById_ = () => ({ getId: () => 'sheet', getUrl: () => 'url' });
    global.findExistingDetailSheet_ = () => ({
      getName: () => 'Detail', getLastColumn: () => 15,
      getRange: () => ({
        getDisplayValues: () => rows,
        getRichTextValues: () => [[{ getLinkUrl: () => 'https://drive.google.com/file/d/' + ids[0] + '/view' }], [null], [null]],
        getFormulas: () => [[''], ['=HYPERLINK("https://drive.google.com/open?id=' + ids[1] + '";"Surat")'], ['']]
      })
    });
    global.findNoteRow_ = () => DETAIL_DATA_START_ROW + rows.length;
    global.getDetailColumnMap_ = () => ({ nomor_item_arsip: 1, lokasi_simpan: 2, uraian_informasi_item: 3 });
    global.getArchiveSpreadsheetId_ = () => 'sheet';
    ConfigRepository.getArchiveLogFileIdMap = () => ({ [ids[0]]: { archive_id: 'ARC' } });
    DriveService.listFolderContent = () => ({ files });
    global.requireWithinWorkspace_ = () => {};
    global._resolveArchiveContext_ = () => ({ year: 2026, activity: {}, subActivity: { folder_id: 'folder' } });
    const payload = { _sessionId: makeSession('user'), year: 2026, activityId: 'A', subActivityId: 'S', folderId: 't'.repeat(30) };
    const result = DriveController.listArchiveFolder(payload);
    assert.deepStrictEqual(result.files.map(f => f.archiveState), ['REGISTERED', 'DETAIL_ONLY', 'DUPLICATE', 'MISSING', 'CHECK']);
    assert.ok(result.files.every(f => !f.sha256Checksum));
    global.findExistingDetailSheet_ = () => null;
    assert.ok(DriveController.listArchiveFolder(payload).files.every(f => f.archiveState === 'UNKNOWN'));
  } finally {
    [global.openSpreadsheetById_, global.findExistingDetailSheet_, global.findNoteRow_,
      global.getDetailColumnMap_, global.getArchiveSpreadsheetId_, ConfigRepository.getArchiveLogFileIdMap,
      DriveService.listFolderContent, global.requireWithinWorkspace_, global._resolveArchiveContext_] = original;
  }
});

test('Pemulihan riwayat hanya mencatat satu log untuk ID berkas pada baris yang sama', () => {
  const original = [global._resolveArchiveContext_, global.requireWithinWorkspace_, global.archiveRegistrationIndex_,
    Drive.Files.get, ConfigRepository.appendArchiveLog, CacheHelper.invalidate, SpreadsheetService.appendArchiveRow];
  const fileId = 'x'.repeat(32);
  const folderId = 'y'.repeat(32);
  const logs = {};
  const rows = { [fileId]: { rowNumber: 12, metadata: { nomor_item_arsip: '04' } } };
  const request = { _sessionId: makeSession('user'), repairHistoryOnly: true, sourceFileId: fileId, targetFolderId: folderId };
  let writes = 0;
  try {
    global._resolveArchiveContext_ = () => ({
      year: 2026, activity: { activity_id: 'A' }, subActivity: { folder_id: folderId, sub_activity_id: 'S' }
    });
    global.requireWithinWorkspace_ = (id, year, roots) => {
      assert.equal(id, folderId);
      assert.deepStrictEqual(roots, [folderId]);
    };
    global.archiveRegistrationIndex_ = () => ({ logs, byFileId: rows, spreadsheetId: 'test' });
    mockFiles[folderId] = { getName: () => 'Kelas Uji' };
    Drive.Files.get = id => ({ id, parents: [folderId], name: 'Surat.pdf', mimeType: 'application/pdf' });
    ConfigRepository.appendArchiveLog = log => { writes++; logs[fileId] = log; };
    SpreadsheetService.appendArchiveRow = () => assert.fail('Detail tidak boleh ditulis ulang');
    CacheHelper.invalidate = () => {};
    assert.throws(() => ArchiveController.finalizeArchive({ ...request, _sessionId: '' }), /Sesi/);
    assert.equal(ArchiveController.finalizeArchive(request).status, STATUS.COMPLETED);
    assert.equal(logs[fileId].final_file_id, fileId);
    assert.equal(logs[fileId].spreadsheet_row_number, 12);
    assert.throws(() => ArchiveController.finalizeArchive(request), /Status berkas berubah/);
    assert.equal(writes, 1);
  } finally {
    [global._resolveArchiveContext_, global.requireWithinWorkspace_, global.archiveRegistrationIndex_,
      Drive.Files.get, ConfigRepository.appendArchiveLog, CacheHelper.invalidate, SpreadsheetService.appendArchiveRow] = original;
  }
});

test('Pemulihan menolak duplikat, target berpindah dan perubahan status sebelum menulis', () => {
  const original = [Drive.Files.list, global.archiveRegistrationIndex_];
  const info = { id: 'test-id', name: 'Surat.pdf', inTarget: true, sha256Checksum: 'test-hash' };
  const index = { logs: {}, byFileId: {}, unlinkedNames: new Set() };
  try {
    global.archiveRegistrationIndex_ = () => index;
    Drive.Files.list = ({ pageToken }) => pageToken
      ? { files: [{ id: 'second', sha256Checksum: 'test-hash' }] }
      : { files: [info], nextPageToken: '2' };
    assert.throws(() => checkArchiveContent_(info, 'folder'), /identik/);
    verifyArchiveDestination_(info, 'folder', {}, {});
    index.byFileId.second = { rowNumber: 11 };
    assert.throws(() => verifyArchiveDestination_(info, 'folder', {}, {}), /identik/);
    index.byFileId[info.id] = { rowNumber: 10 };
    assert.throws(() => verifyArchiveDestination_(info, 'folder', {}, {}), /sudah tercatat/);
    info.inTarget = false;
    assert.throws(() => verifyArchiveDestination_(info, 'folder', {}, {}), /Lokasi berkas berubah/);
  } finally {
    [Drive.Files.list, global.archiveRegistrationIndex_] = original;
  }
});

test('Arsip tetap utuh saat rekap gagal, hasil tulis tidak pasti, atau permintaan diulang', () => {
  const restore = [];
  function stub(object, key, replacement) {
    const original = object[key];
    restore.push(() => { object[key] = original; });
    object[key] = replacement;
  }

  const folderId = 'folder-archive-test';
  const finalId = 'file-archive-test';
  const activity = { activity_id: 'A', activity_name: 'Pelatihan' };
  const subActivity = { sub_activity_id: 'S', folder_id: folderId };
  const logs = [];
  let writes = 0;
  let trashed = 0;
  let located = 8;
  let failedBatch = false;
  const file = mockFiles[finalId] = {
    getId: () => finalId, getName: () => 'Uji.pdf', getUrl: () => 'https://example.invalid/file',
    setName: () => {}, setTrashed: () => { trashed++; }
  };
  mockFiles[folderId] = { getId: () => folderId, getName: () => 'Kelas', getParents: () => ({ hasNext: () => false }) };
  const payload = {
    _sessionId: makeSession('user'), year: '2026', archiveId: 'ARC-TEST', finalFileId: finalId,
    sourceFileId: 'source-archive-test', metadata: { nomor_item_arsip: '01', nomor_surat: 'UJI' }
  };
  try {
    stub(global, '_resolveArchiveContext_', () => ({ activity, subActivity, year: '2026', config: { fields: [] } }));
    stub(Drive.Files, 'get', id => ({ id, mimeType: 'application/pdf', parents: [folderId], name: 'Uji.pdf' }));
    stub(global, 'archiveRegistrationIndex_', () => ({ logs: {}, byFileId: {}, unlinkedNames: new Set() }));
    stub(global, 'getArchiveSpreadsheetId_', () => 'sheet');
    stub(global, 'openSpreadsheetById_', () => ({ getId: () => 'sheet', getUrl: () => 'url' }));
    stub(global, 'ensureDetailSheet_', () => ({ getName: () => 'Detail' }));
    stub(global, 'findWritableDetailRow_', () => 10);
    stub(global, 'getDetailStartColumn_', () => 1);
    stub(global, 'writeDetailRows_', () => { writes++; if (failedBatch) throw new Error('timeout'); });
    stub(global, 'sortDetailArchiveRows_', (sheet, act, sub, skipIfOrdered) => {
      assert.equal(skipIfOrdered, true);
      return { sortedRows: 0 };
    });
    stub(global, 'locateDetailRowByUrl_', () => located);
    stub(SpreadsheetApp, 'flush', () => {});
    stub(SpreadsheetService, 'listExistingItemNumbers', () => []);
    stub(SpreadsheetService, 'getNextItemNumber', () => '01');
    stub(SpreadsheetService, 'updateRekapSummary', () => { throw new Error('rekap offline'); });
    stub(DriveService, 'fileToDto', () => ({ id: finalId }));
    stub(DriveService, 'copyToFinalFolder', () => file);
    stub(ConfigRepository, 'appendArchiveLog', log => logs.push(log));
    stub(CacheHelper, 'invalidate', () => {});

    _recordPendingCopy_(finalId, payload.sourceFileId);
    const originalLock = LockService.getScriptLock;
    stub(LockService, 'getScriptLock', () => ({
      hasLock: () => false,
      waitLock: () => { throw new Error('Lock timeout: another process was holding the lock for too long.'); }
    }));
    assert.throws(() => ArchiveController.archiveStep_writeAndLog(payload), { errorCode: 'ARCHIVE_LOCK_BUSY' });
    assert.ok(Properties[PENDING_COPY_PREFIX + finalId]);
    assert.deepStrictEqual([writes, trashed, logs.length], [0, 0, 0]);
    LockService.getScriptLock = originalLock;
    const saved = ArchiveController.archiveStep_writeAndLog(payload);
    assert.strictEqual(saved.status, STATUS.COMPLETED);
    assert.match(saved.warning, /Rekap belum/);
    assert.strictEqual(logs[0].spreadsheet_row_number, 10);
    assert.strictEqual(logs[0].status, STATUS.COMPLETED);
    assert.throws(() => ArchiveController.archiveStep_writeAndLog(payload), /tidak terdaftar/);
    assert.strictEqual(writes, 1);
    assert.strictEqual(trashed, 0);

    failedBatch = true;
    const legacy = ArchiveController._processArchiveInLock(payload, activity, subActivity, payload.metadata, file, {
      archiveId: 'ARC-LEGACY', year: '2026', sourceFileId: finalId, createdBy: 'user'
    });
    assert.match(legacy.logWarning, /Detail sudah tercatat/);
    assert.match(legacy.logWarning, /Rekap belum/);
    assert.strictEqual(logs[1].status, STATUS.COMPLETED);
    assert.strictEqual(writes, 2);

    located = 0;
    _recordPendingCopy_(finalId, payload.sourceFileId);
    assert.throws(() => ArchiveController.archiveStep_writeAndLog(payload), { errorCode: 'ARCHIVE_WRITE_UNCERTAIN' });
    assert.strictEqual(writes, 3);
    assert.strictEqual(trashed, 0);
    assert.strictEqual(Properties[PENDING_COPY_PREFIX + finalId], undefined);

    stub(global, 'findWritableDetailRow_', () => { throw new Error('preflight'); });
    _recordPendingCopy_(finalId, finalId);
    assert.throws(() => ArchiveController.archiveStep_writeAndLog(payload), /preflight/);
    assert.strictEqual(trashed, 0);
    _recordPendingCopy_(finalId, payload.sourceFileId);
    assert.throws(() => ArchiveController.archiveStep_writeAndLog(payload), /preflight/);
    assert.strictEqual(trashed, 1);
  } finally {
    restore.reverse().forEach(fn => fn());
  }
});

test('Penghapusan arsip menjaga file sumber terpisah dan tetap memperbarui log saat rekap gagal', () => {
  const original = [ConfigRepository.getArchiveLog, ConfigRepository.decrementArchiveLogRows,
    ConfigRepository.deleteArchiveLog, CacheHelper.getConfig, CacheHelper.invalidate,
    SpreadsheetService.deleteArchiveRowAndReorder, SpreadsheetService.updateRekapSummary];
  const changes = [];
  try {
    ConfigRepository.getArchiveLog = () => ({
      final_file_id: 'final', source_file_id: 'source', activity_id: 'A', sub_activity_id: 'S'
    });
    ConfigRepository.decrementArchiveLogRows = (_, row) => changes.push(row);
    ConfigRepository.deleteArchiveLog = id => changes.push(id);
    CacheHelper.getConfig = () => ({
      activities: [{ activity_id: 'A' }], subActivities: [{ activity_id: 'A', sub_activity_id: 'S' }]
    });
    CacheHelper.invalidate = () => {};
    SpreadsheetService.deleteArchiveRowAndReorder = () => 9;
    SpreadsheetService.updateRekapSummary = () => null;
    mockFiles.final = { setTrashed: () => changes.push('final') };
    mockFiles.source = { setTrashed: () => changes.push('source') };
    const result = ArchiveController._deleteArchiveCore_({ archiveId: 'ARC-TEST', year: '2026' });
    assert.match(result.warning, /Rekap belum/);
    assert.deepStrictEqual(changes, [9, 'ARC-TEST', 'final']);
  } finally {
    [ConfigRepository.getArchiveLog, ConfigRepository.decrementArchiveLogRows,
      ConfigRepository.deleteArchiveLog, CacheHelper.getConfig, CacheHelper.invalidate,
      SpreadsheetService.deleteArchiveRowAndReorder, SpreadsheetService.updateRekapSummary] = original;
  }
});

test('Pemeriksaan otomatis mendeteksi perubahan folder tanpa mengambil lock penulisan', () => {
  const original = [CacheHelper.getConfig, ConfigRepository.getSubActivitiesForSync,
    global.buildSyncSubActivityEntries_, LockService.getScriptLock];
  try {
    const activity = { activity_id: 'A', target_folder_id: 'root' };
    mockFiles.root = { getId: () => 'root' };
    const sub = { folder_id: 'F', sub_activity_name: 'Kelas', folder_path: 'Tahun > Kelas', is_active: true };
    CacheHelper.getConfig = () => ({ activities: [activity] });
    ConfigRepository.getSubActivitiesForSync = () => [sub];
    global.buildSyncSubActivityEntries_ = () => [{
      folder: { getId: () => 'F', getName: () => 'Kelas' }, folderPath: 'Kelas'
    }];
    LockService.getScriptLock = () => { throw new Error('Lock tidak boleh diminta'); };
    const request = { year: '2026', activityId: 'A', _sessionId: makeSession('user'), checkOnly: true };
    assert.strictEqual(SubActivityController.syncSubActivities(request).needsSync, false);
    sub.sub_activity_name = 'Nama lama';
    assert.strictEqual(SubActivityController.syncSubActivities(request).needsSync, true);
    assert.throws(() => SubActivityController.syncSubActivities({ ...request, _sessionId: '' }), /Sesi/);
    assert.throws(() => SubActivityController.syncSubActivities({ ...request, checkOnly: false }), /Lock tidak boleh/);
  } finally {
    [CacheHelper.getConfig, ConfigRepository.getSubActivitiesForSync,
      global.buildSyncSubActivityEntries_, LockService.getScriptLock] = original;
  }
});

test('Sinkronisasi menjaga folder aktif saat listing Drive terlambat atau tidak lengkap', () => {
  const list = Drive.Files.list;
  const lookup = DriveApp.getFolderById;
  const original = ConfigRepository.deactivateSubActivityRows;
  const mark = SpreadsheetService.markRekapSubActivityInactive;
  try {
    Drive.Files.list = ({ fields }) => {
      assert.ok(fields.includes('incompleteSearch'));
      return { incompleteSearch: true, files: [] };
    };
    assert.throws(() => listAllChildren_('trashed = false'), /belum lengkap/);
    const folder = (id, parent) => ({
      getId: () => id, isTrashed: () => id === 'trash',
      getParents() {
        let current = parent;
        return { hasNext: () => !!current, next: () => { const p = current; current = null; return p; } };
      }
    });
    DriveApp.getFolderById = id => {
      if (id === 'offline') throw new Error('Drive offline');
      return folder(id, folder('group', folder('root')));
    };
    const subs = ['live', 'nested', 'offline', 'trash'].map(folder_id => ({ folder_id, is_active: true }));
    const removed = [];
    ConfigRepository.deactivateSubActivityRows = (year, activityId, ids) => removed.push(...ids);
    SpreadsheetService.markRekapSubActivityInactive = () => {};
    _syncDeactivateMissing_('2026', { target_folder_id: 'root' }, subs, ['live']);
    assert.deepStrictEqual(removed, ['trash']);
  } finally {
    Drive.Files.list = list;
    DriveApp.getFolderById = lookup;
    ConfigRepository.deactivateSubActivityRows = original;
    SpreadsheetService.markRekapSubActivityInactive = mark;
  }
});

test('cleanupAllOrphanedSheets hanya hapus sheet yatim kosong dan jaga sheet aktif/berisi data', () => {
  const original = [CacheHelper.getConfig, CacheHelper.invalidate, ConfigRepository.getSubActivitiesForSync, SpreadsheetApp.openById];
  const deleted = [];
  const removedRows = [];
  let reconciled = 0;
  const reconcile = SpreadsheetService.reconcileRekapSubActivities;
  let mockSs = null;
  const makeMockSheet = (name, hasData) => ({
    getName: () => name,
    getParent: () => mockSs,
    getLastRow: () => name === REKAP_SHEET_NAME ? 14 : hasData ? 10 : 0,
    getLastColumn: () => name === REKAP_SHEET_NAME || hasData ? 14 : 0,
    getMaxRows: () => 20,
    getMaxColumns: () => 16,
    getImages: () => name === 'Gambar' ? [{}] : [],
    getCharts: () => [],
    getDrawings: () => [],
    deleteRow: row => removedRows.push(row),
    getRange: (r, c, nr, nc) => ({
      isBlank: () => !hasData,
      getValues: () => {
        if (name === REKAP_SHEET_NAME && r === REKAP_DATA_START_ROW && nc === 16) {
          const values = Array.from({ length: nr }, () => new Array(nc).fill(''));
          values[0][15] = 0;
          values[1][15] = false;
          values[2][15] = 'nonaktif';
          return values;
        }
        if (r === DETAIL_HEADER_ROW) return [['', 'No Berkas', 'Nomor Item', 'Kode', 'Uraian Informasi Item', 'Tanggal', 'Tingkat', 'Jumlah', 'Satuan', 'Cabinet', 'Laci', 'Folder', 'Akses', 'Lokasi Simpan']];
        if (!hasData) return Array.from({ length: nr || 1 }, () => new Array(nc || 14).fill(''));
        return [new Array(nc || 14).fill('').map((_, idx) => idx === 6 ? 'Surat Penting' : '')];
      },
      getDisplayValue: () => '',
      getDisplayValues: () => Array.from({ length: nr || 1 }, () => new Array(nc || 14).fill('')),
      getNotes: () => Array.from({ length: nr || 1 }, (_, i) => new Array(nc || 14).fill(
        name === 'Catatan' || (name === REKAP_SHEET_NAME && nc === 16 && r + i === 11) ? 'Catatan penting' : ''
      )),
      getFormulas: () => Array.from({ length: nr || 1 }, (_, i) => new Array(nc || 14).fill(
        name === REKAP_SHEET_NAME && nc === 16 && r + i === 12 ? '=IF(TRUE,"","")' : ''
      ))
    })
  });
  try {
    const sheets = [
      makeMockSheet(REKAP_SHEET_NAME, false),
      makeMockSheet('Sheet Aktif', false),
      makeMockSheet('Sheet Yatim Berisi', true),
      makeMockSheet('Catatan', false),
      makeMockSheet('Gambar', false),
      makeMockSheet('Sheet Manual', false),
      makeMockSheet('Sheet Yatim Kosong', false)
    ];
    mockSs = {
      getId: () => 'ss-clean-1',
      getSheets: () => sheets,
      getSheetByName: n => sheets.find(s => s.getName() === n) || null,
      deleteSheet: s => {
        deleted.push(s.getName());
        const idx = sheets.indexOf(s);
        if (idx >= 0) sheets.splice(idx, 1);
      }
    };
    CacheHelper.getConfig = () => ({ activities: [{ activity_id: 'lain_lain', spreadsheet_file_id: 'ss-clean-1' }] });
    CacheHelper.invalidate = () => {};
    SpreadsheetService.reconcileRekapSubActivities = (activity, subs) => {
      assert.strictEqual(activity.activity_id, 'lain_lain');
      assert.strictEqual(subs.length, 1);
      reconciled++;
    };
    ConfigRepository.getSubActivitiesForSync = (year, activityId) => {
      assert.strictEqual(activityId, 'lain_lain');
      return [
        { activity_id: 'lain_lain', sub_activity_id: 'sub2', target_sheet_name: 'Sheet Manual', is_active: 'FALSE', inactive_reason: SUB_ACTIVITY_INACTIVE_REASON.MANUAL, rekap_row_number: 13 },
        { activity_id: 'lain_lain', sub_activity_id: 'sub1', target_sheet_name: 'Sheet Aktif', is_active: 'TRUE', spreadsheet_file_id: 'ss-clean-1' }
      ];
    };
    SpreadsheetApp.openById = () => mockSs;

    const res = SpreadsheetService.cleanupAllOrphanedSheets('2026');
    assert.strictEqual(res.success, true);
    assert.deepStrictEqual(res.removedSheets, ['Sheet Yatim Kosong']);
    assert.strictEqual(res.skippedNonEmptySheets, 3);
    assert.deepStrictEqual(removedRows, [14]);
    assert.strictEqual(res.removedRows, 1);
    assert.strictEqual(reconciled, 1);
    assert.deepStrictEqual(deleted, ['Sheet Yatim Kosong']);
  } finally {
    SpreadsheetService.reconcileRekapSubActivities = reconcile;
    [CacheHelper.getConfig, CacheHelper.invalidate, ConfigRepository.getSubActivitiesForSync, SpreadsheetApp.openById] = original;
  }
});

test('getHistory - paginasi membaca riwayat penuh, bukan hanya 80 terakhir', () => {
  const originalRequireAuth = requireAuth_;
  const originalGetConfig = CacheHelper.getConfig;
  try {
    requireAuth_ = () => ({ username: 'tester', role: 'admin' });
    const historyAll = [];
    for (let i = 1; i <= 120; i++) {
      historyAll.push({ archive_id: 'ARC-' + i, year: 2026, activity_id: 'kepemimpinan', sub_activity_id: 'sub-1', status: 'COMPLETED' });
    }
    CacheHelper.getConfig = () => ({
      activities: [{ activity_id: 'kepemimpinan', activity_name: 'Kepemimpinan' }],
      subActivities: [{ sub_activity_id: 'sub-1', sub_activity_name: 'PKA Angkatan 1' }],
      history: historyAll.slice(-80).reverse().map(r => Object.assign({}, r, { activity_name: 'Kepemimpinan', sub_activity_name: 'PKA Angkatan 1' })),
      historyAll: historyAll
    });
    const page1 = AccountController.getHistory({ year: 2026, page: 1, pageSize: 50 });
    assert.strictEqual(page1.total, 120);
    assert.strictEqual(page1.items[0].archive_id, 'ARC-120');
    assert.strictEqual(page1.items[0].activity_name, 'Kepemimpinan');
    assert.strictEqual(page1.items[0].sub_activity_name, 'PKA Angkatan 1');
    const page3 = AccountController.getHistory({ year: 2026, page: 3, pageSize: 50 });
    assert.strictEqual(page3.items.length, 20);
    assert.strictEqual(page3.items[page3.items.length - 1].archive_id, 'ARC-1');
    assert.strictEqual(page3.totalPages, 3);
  } finally {
    requireAuth_ = originalRequireAuth;
    CacheHelper.getConfig = originalGetConfig;
  }
});

test('WorkspaceController.resetWorkspace mencatat audit sebelum menghapus config', () => {
  const order = [];
  const origAudit = global.auditAction_;
  const origReset = SettingsController.resetWorkspace;
  const origBump = global.bumpVersion;
  const origAdmin = global.requireAdmin_;
  try {
    global.requireAdmin_ = () => ({ username: 'admin', displayName: 'Admin', role: 'admin' });
    global.auditAction_ = (_, action) => order.push('audit:' + action);
    SettingsController.resetWorkspace = () => { order.push('reset'); return { success: true, removed: 2 }; };
    global.bumpVersion = () => order.push('bump');
    const r = WorkspaceController.resetWorkspace({ _sessionId: 'ok' });
    assert.strictEqual(r.success, true);
    assert.deepStrictEqual(order, ['audit:WORKSPACE_RESET', 'reset', 'bump']);
  } finally {
    global.auditAction_ = origAudit;
    SettingsController.resetWorkspace = origReset;
    global.bumpVersion = origBump;
    global.requireAdmin_ = origAdmin;
  }
});

test('File identik bisa dicatat setelah persetujuan tanpa mengabaikan ID yang sudah tercatat', () => {
  const original = [Drive.Files.list, global.archiveRegistrationIndex_];
  const info = { id: 'file-a', name: 'Lama.pdf', inTarget: true, sha256Checksum: 'same' };
  const index = { logs: {}, byFileId: { 'file-b': { rowNumber: 9 } }, unlinkedNames: new Set() };
  try {
    global.archiveRegistrationIndex_ = () => index;
    Drive.Files.list = () => ({ files: [{ id: 'file-b', sha256Checksum: 'same' }] });
    assert.throws(() => verifyArchiveDestination_(info, 'folder', {}, {}), /identik/);
    assert.doesNotThrow(() => verifyArchiveDestination_(info, 'folder', {}, {}, true));
    index.byFileId[info.id] = { rowNumber: 10 };
    assert.throws(() => verifyArchiveDestination_(info, 'folder', {}, {}, true), /sudah tercatat/);
  } finally {
    [Drive.Files.list, global.archiveRegistrationIndex_] = original;
  }
});

test('File lama dengan baris spreadsheet tanpa riwayat dipulihkan sebelum dihapus', () => {
  const original = [ConfigRepository.getArchiveLogByFileId, ConfigRepository.getArchiveLog,
    global._resolveArchiveContext_, global.requireWithinWorkspace_, global.archiveRegistrationIndex_,
    global.repairArchiveHistory_, Drive.Files.get, ArchiveController._deleteArchiveCore_, global.auditAction_, global.bumpVersion];
  const id = 'f'.repeat(30);
  const folder = 'd'.repeat(30);
  let repaired = 0;
  let deleted = 0;
  try {
    ConfigRepository.getArchiveLogByFileId = () => null;
    ConfigRepository.getArchiveLog = () => ({ archive_id: 'ARC-1', final_file_id: id });
    global._resolveArchiveContext_ = () => ({ year: 2026, activity: {}, subActivity: { folder_id: folder } });
    global.requireWithinWorkspace_ = () => {};
    global.archiveRegistrationIndex_ = () => ({ byFileId: { [id]: {} }, logs: {}, unlinkedNames: new Set() });
    global.repairArchiveHistory_ = () => { repaired++; return { archiveId: 'ARC-1' }; };
    Drive.Files.get = () => ({ id, name: 'lama.pdf', mimeType: 'application/pdf', parents: [folder] });
    ArchiveController._deleteArchiveCore_ = () => { deleted++; return { success: true }; };
    global.auditAction_ = global.bumpVersion = () => {};
    const result = DriveController.trashArchiveFile({ _sessionId: makeSession('admin'), fileId: id,
      year: 2026, activityId: 'A', subActivityId: 'S' });
    assert.ok(result.success);
    assert.equal(repaired, 1);
    assert.equal(deleted, 1);
  } finally {
    [ConfigRepository.getArchiveLogByFileId, ConfigRepository.getArchiveLog,
      global._resolveArchiveContext_, global.requireWithinWorkspace_, global.archiveRegistrationIndex_,
      global.repairArchiveHistory_, Drive.Files.get, ArchiveController._deleteArchiveCore_, global.auditAction_, global.bumpVersion] = original;
  }
});

test('Migrasi tidak menimpa header yang A1-nya kosong tetapi kolom lain berisi', () => {
  let writes = 0;
  const sheet = {
    getLastRow: () => 2,
    getLastColumn: () => 2,
    getRange: () => ({
      getDisplayValues: () => [['', 'kolom_lama']],
      setValues: () => { writes++; }
    })
  };
  assert.throws(() => ensureHeaders_(sheet, ['account_id', 'username']), /Header konfigurasi tidak lengkap/);
  assert.equal(writes, 0);
});

test('Tanggal spreadsheet dan jenis surat bertahan saat metadata dibuka kembali', () => {
  const original = Utilities.formatDate;
  try {
    Utilities.formatDate = (date, tz) => new Intl.DateTimeFormat('sv-SE', { timeZone: tz }).format(date);
    const row = DETAIL_FIELD_ORDER.map(key => ({
      tanggal: new Date('2026-12-17T16:00:00Z'),
      uraian_informasi_item: 'No. Surat: 16/2026\nJenis Naskah: Surat Keluar\nUraian: Undangan'
    }[key] || ''));
    const meta = extractMetadataFromRow_(row, 'Asia/Makassar');
    assert.equal(meta.tanggal, '2026-12-18');
    assert.equal(meta.jenis_naskah, 'Surat Keluar');
    const values = buildDetailRowValues_({ tanggal: '2026-12-18', tanggal_naskah: '2026-12-17' });
    assert.equal(values[DETAIL_FIELD_ORDER.indexOf('tanggal')], '2026-12-18');
  } finally {
    Utilities.formatDate = original;
  }
});

test('Pengurutan terpisah hanya untuk admin dan memakai tab dari pemetaan', () => {
  const undo = [];
  const stub = (object, key, value) => {
    const saved = object[key];
    undo.push(() => { object[key] = saved; });
    object[key] = value;
  };
  try {
    const sheet = {};
    const activity = { activity_id: 'A', spreadsheet_file_id: 'book' };
    const subActivity = { activity_id: 'A', sub_activity_id: 'S', folder_id: 'folder', target_sheet_name: 'Kutim' };
    const config = { activities: [activity], subActivities: [subActivity] };
    const savedSorts = [];
    stub(global, '_resolveArchiveContext_', () => ({ config, year: 2026, activity, subActivity }));
    stub(global, 'openSpreadsheetById_', id => {
      assert.equal(id, 'book');
      return { getSheetByName: name => { assert.equal(name, 'Kutim'); return sheet; } };
    });
    stub(global, 'sortDetailArchiveRows_', (sheetToSort, a, s) => {
      savedSorts.push([sheetToSort, a, s]);
      return { sortedRows: 2 };
    });
    stub(global, 'auditAction_', () => {});
    stub(CacheHelper, 'invalidate', () => {});
    const payload = { year: 2026, activityId: 'A', subActivityId: 'S', spreadsheetId: 'other', sheetName: 'Other' };
    assert.throws(() => SubActivityController.sortSubActivityByDate({ ...payload, _sessionId: makeSession('user') }), /admin/i);
    assert.equal(savedSorts.length, 0);
    assert.deepEqual(SubActivityController.sortSubActivityByDate({ ...payload, _sessionId: makeSession('admin') }), { sortedRows: 2 });
    assert.deepEqual(savedSorts, [[sheet, activity, subActivity]]);
  } finally {
    undo.reverse().forEach(restore => restore());
  }
});

test('Urutan tanggal memindahkan baris utuh dan memperbarui posisi berdasarkan ID Drive', () => {
  const original = [global.findNoteRow_, global.getDetailColumnMap_, SpreadsheetApp.flush,
    ConfigRepository.updateArchiveLogRowPointers, global.openSpreadsheetById_, global.ensureDetailSheet_,
    global.findWritableDetailRow_, global.getDetailStartColumn_, global.writeDetailRows_];
  const a = 'a'.repeat(27);
  const b = 'b'.repeat(27);
  const first = ['01', 'Surat awal', new Date('2026-12-18'), 'https://drive.google.com/file/d/' + a + '/view'];
  const second = ['02', 'Surat berikut', new Date('2026-10-18'), 'https://drive.google.com/file/d/' + b + '/view'];
  const rows = [first, second];
  let sorted = 0;
  let pointers;
  const sheet = {
    getLastColumn: () => 4,
    getParent: () => ({ getId: () => 'book' }),
    getRange(start, column, count, width) {
      return {
        getDisplayValues: () => rows.slice(0, count).map(row => [String(row[column - 1])]),
        getValues: () => rows.slice(0, count).map(row => [row[column - 1]]),
        getRichTextValues: () => rows.slice(0, count).map(row => [{ getLinkUrl: () => row[column - 1] }]),
        getFormulas: () => rows.slice(0, count).map(() => ['']),
        sort(order) {
          assert.deepEqual([start, column, count, width], [DETAIL_DATA_START_ROW, 1, rows.length, 4]);
          assert.deepEqual(order, [{ column: 3, ascending: true }, { column: 1, ascending: true }]);
          sorted++;
          rows.sort((left, right) => left[2] - right[2]);
        }
      };
    }
  };
  try {
    global.findNoteRow_ = () => DETAIL_DATA_START_ROW + rows.length;
    global.getDetailColumnMap_ = () => ({ nomor_item_arsip: 1, uraian_informasi_item: 2, tanggal: 3, lokasi_simpan: 4 });
    SpreadsheetApp.flush = () => {};
    ConfigRepository.updateArchiveLogRowPointers = (book, activity, sub, map) => { pointers = [book, activity, sub, [...map]]; };
    const activity = { activity_id: 'A' };
    const subActivity = { sub_activity_id: 'S' };
    const thirdId = 'c'.repeat(27);
    const third = ['03', 'Surat di antara', new Date('2026-11-18'), 'https://drive.google.com/file/d/' + thirdId + '/view'];
    assert.equal(sortDetailArchiveRows_(sheet, activity, subActivity).sortedRows, 2);
    assert.deepEqual(rows, [second, first]);
    assert.deepEqual(pointers, ['book', 'A', 'S', [[b, DETAIL_DATA_START_ROW], [a, DETAIL_DATA_START_ROW + 1]]]);
    assert.equal(locateDetailRowByUrl_(sheet, a), DETAIL_DATA_START_ROW + 1);
    assert.deepEqual(sortDetailArchiveRows_(sheet, activity, subActivity, true), { sortedRows: 0 });
    assert.equal(sorted, 1);

    global.openSpreadsheetById_ = () => ({ getId: () => 'book', getUrl: () => 'url' });
    global.ensureDetailSheet_ = () => sheet;
    sheet.getName = () => 'Kutim';
    global.findWritableDetailRow_ = () => DETAIL_DATA_START_ROW + rows.length;
    global.getDetailStartColumn_ = () => 1;
    global.writeDetailRows_ = (target, rowNumber, startColumn, metadata) => {
      assert.equal(target, sheet);
      assert.equal(rowNumber, DETAIL_DATA_START_ROW + 2);
      assert.equal(startColumn, 1);
      assert.equal(metadata[0]._lokasi_simpan_url, third[3]);
      rows.push(third);
    };
    const order = SpreadsheetService.appendArchiveRow({ ...activity, spreadsheet_file_id: 'book' },
      subActivity, { _lokasi_simpan_url: third[3] });
    assert.equal(order.rowNumber, DETAIL_DATA_START_ROW + 1);
    assert.deepEqual(rows, [second, third, first]);
    assert.deepEqual(pointers[3], [[b, DETAIL_DATA_START_ROW], [thirdId, DETAIL_DATA_START_ROW + 1], [a, DETAIL_DATA_START_ROW + 2]]);
    assert.equal(sorted, 2);
    second[3] = '';
    assert.match(sortDetailArchiveRows_(sheet, activity, subActivity).warning, /baris lama/);
    assert.equal(sorted, 2);
  } finally {
    [global.findNoteRow_, global.getDetailColumnMap_, SpreadsheetApp.flush,
      ConfigRepository.updateArchiveLogRowPointers, global.openSpreadsheetById_, global.ensureDetailSheet_,
      global.findWritableDetailRow_, global.getDetailStartColumn_, global.writeDetailRows_] = original;
  }
});

console.log(`\nIntegration Tests Finished: ${passed} passed, ${failed} failed.`);
if (failed > 0) {
  process.exit(1);
}
