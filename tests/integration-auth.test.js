'use strict';

const assert = require('node:assert/strict');
const { integrationTest, makeSession, Properties } = require('./integration-helpers.js');

integrationTest('sha256Hex_ - kompatibel dengan SHA-256 standar', () => {
  assert.strictEqual(
    sha256Hex_('abc'),
    'ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad'
  );
});

integrationTest('workspace archive sharing - pemegang link hanya Restricted', () => {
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

integrationTest('pbkdf2Like_ - hasil iterasi kompatibel dengan hash lama', () => {
  assert.strictEqual(
    pbkdf2Like_('pass', 'Admin', 'abc', 3),
    'dd70a2b952cafc7a7448224eaf98fb0ae66a0ab82077bf5080a86bace074f460abc'
  );
});

integrationTest('session helper - simpan durable dan cache baca cepat', () => {
  const session = { username: 'admin', role: 'admin', expiresAt: Date.now() + 60000 };
  saveSession_('cached-session', session);
  assert.ok(Properties['sess_cached-session']);
  assert.strictEqual(loadSession_('cached-session').username, 'admin');
  deleteSession_('cached-session');
  assert.strictEqual(loadSession_('cached-session'), null);
});

integrationTest('requireAuth_ - tolak tanpa _sessionId', () => {
  assert.throws(() => requireAuth_({}), /Sesi login tidak ditemukan/);
});

integrationTest('requireAuth_ - tolak sesi yang sudah kedaluwarsa', () => {
  Properties['sess_expired'] = JSON.stringify({ role: 'admin', expiresAt: Date.now() - 1000 });
  assert.throws(() => requireAuth_({ _sessionId: 'expired' }), /berakhir/);
});

integrationTest('requireAuth_ - lolos untuk sesi valid & kembalikan role', () => {
  const sid = makeSession('user');
  const user = requireAuth_({ _sessionId: sid });
  assert.strictEqual(user.role, 'user');
});

integrationTest('requireAuth_ - tidak mengikat sesi portal ke email Google', () => {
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

integrationTest('akses role ditolak bersifat nonfatal dan menyebut identitas portal', () => {
  const sid = makeSession('user');
  const response = wrapApi_(() => requireAdmin_({ _sessionId: sid }));
  assert.strictEqual(response.success, false);
  assert.strictEqual(response.errorCode, 'ACCESS_DENIED');
  assert.match(response.error, /username portal "user"/);
  assert.ok(Properties['sess_' + sid], 'sesi tidak boleh dihapus saat akses ditolak');
});

integrationTest('requireAdmin_ - tolak sesi non-admin', () => {
  const sid = makeSession('user');
  assert.throws(() => requireAdmin_({ _sessionId: sid }), /Hanya admin/);
});

integrationTest('requireAdmin_ - lolos untuk sesi admin', () => {
  const sid = makeSession('admin');
  const user = requireAdmin_({ _sessionId: sid });
  assert.strictEqual(user.role, 'admin');
});

integrationTest('deleteArchive - role user boleh menghapus melalui app, guest ditolak', () => {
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

integrationTest('B1 - deleteSubActivity & trashArchiveFolder admin-only', () => {
  const sid = makeSession('user');
  assert.throws(
    () => SubActivityController.deleteSubActivity({ _sessionId: sid, activityId: 'a', subActivityId: 's' }),
    /Hanya admin/
  );
  assert.throws(
    () => DriveController.trashArchiveFolder({ _sessionId: sid, folderId: 'f' }),
    /Hanya admin/
  );
});

integrationTest('B6 - requireAdminIfWorkspaceSecured_ fail-closed saat baca akun gagal', () => {
  Properties['CONFIG_SPREADSHEET_ID'] = 'ss-yang-tidak-ada';
  const sid = makeSession('admin');
  assert.throws(() => requireAdminIfWorkspaceSecured_({ _sessionId: sid }), /Akses ditolak/);
});
