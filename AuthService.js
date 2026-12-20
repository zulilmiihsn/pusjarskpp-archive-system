'use strict';

/**
 * Read active Google email strictly for access-denied diagnostic logs.
 * @return {string}
 */
function detectedGoogleEmailForDiagnostics_() {
  try {
    return String(Session.getActiveUser().getEmail() || '').toLowerCase();
  } catch (err) {
    console.warn('detectedGoogleEmailForDiagnostics_ gagal: ' + err.message);
    return '';
  }
}

/**
 * Record an authentication audit event without throwing on audit write failure.
 * @param {string} actor
 * @param {string} action
 * @param {string} status
 * @param {string} message
 */
function appendAuthAudit_(actor, action, status, message) {
  try {
    ConfigRepository.appendAdminAudit({
      created_at: new Date().toISOString(),
      actor: actor,
      action: action,
      status: status,
      message: message
    });
  } catch (e) {
    console.error('audit ' + action + ' gagal: ' + e.message);
  }
}

/**
 * Scan account rows (single batch read) for an active matching username & password.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {string} username
 * @param {string} password
 * @param {LoginMetrics} loginPerf
 * @return {(PortalIdentity & {rowIndex: number})|null}
 */
function authenticateAccountRow_(sheet, username, password, loginPerf) {
  const readStartedAt = Date.now();
  const values = sheet.getDataRange().getValues();
  loginPerf.readAccountsMs = Date.now() - readStartedAt;
  loginPerf.accountRows = Math.max(values.length - 1, 0);
  if (values.length < 2) throw new Error('Username atau password salah.');

  const headers = values[0].map(String);
  const idx = {
    username: headers.indexOf('username'),
    password: headers.indexOf('password_hash'),
    role: headers.indexOf('role'),
    displayName: headers.indexOf('display_name'),
    isActive: headers.indexOf('is_active'),
    id: headers.indexOf('account_id')
  };
  if (idx.username === -1 || idx.password === -1) throw new Error('Username atau password salah.');

  const targetUser = String(username).toLowerCase();
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (String(row[idx.username] || '').toLowerCase() !== targetUser) continue;
    if (String(row[idx.isActive] || '').toUpperCase() !== 'TRUE') continue;

    const storedHash = String(row[idx.password] || '');
    loginPerf.hashVersion = storedHash.indexOf(HASH_PREFIX_V3) === 0
      ? 'v3'
      : (storedHash.indexOf(HASH_PREFIX_V2) === 0 ? 'v2' : (storedHash.indexOf(HASH_PREFIX_V1) === 0 ? 'v1' : 'legacy'));
    const verifyStartedAt = Date.now();
    const passwordValid = verifyPassword_(password, row[idx.username], storedHash);
    loginPerf.verifyPasswordMs += Date.now() - verifyStartedAt;
    if (passwordValid) {
      return {
        rowIndex: i,
        accountId: row[idx.id] || '',
        username: row[idx.username],
        role: idx.role >= 0 ? (row[idx.role] || 'user') : 'user',
        displayName: idx.displayName >= 0 ? (row[idx.displayName] || row[idx.username]) : row[idx.username]
      };
    }
  }
  return null;
}

/**
 * Session-based authentication facade. Script Properties menyimpan sesi durable 2 hari;
 * CacheService 6 jam menjadi lapisan baca cepat untuk validasi setiap request.
 */
const AuthService = {
  /**
   * Authenticate user credentials and create a persistent portal session.
   * @param {AuthPayload} [payload]
   * @return {{sessionId: string, accountId: string, username: string, role: string, displayName: string, loggedInAt: string}}
   */
  login: function (payload) {
    const perfStartedAt = Date.now();
    payload = payload || {};
    Validator.requireString(payload.username, 'Username');
    Validator.requireString(payload.password, 'Kata Sandi');
    const loginPerf = {
      event: 'LOGIN_PERF', portalUsername: String(payload.username || ''), outcome: 'STARTED',
      accountRows: 0, hashVersion: 'unknown', rateLimitMs: 0, openSpreadsheetMs: 0,
      readAccountsMs: 0, verifyPasswordMs: 0, saveSessionMs: 0, auditMs: 0, totalMs: 0
    };

    let phaseStartedAt = Date.now();
    checkLoginRateLimit_(payload.username);
    loginPerf.rateLimitMs = Date.now() - phaseStartedAt;

    const ssId = PropertiesService.getScriptProperties().getProperty(PROP_KEYS.CONFIG_SPREADSHEET_ID);
    if (!ssId) throw new Error('Ruang Kerja belum dikonfigurasi.');

    phaseStartedAt = Date.now();
    const ss = openSpreadsheetById_(ssId);
    const sheet = ss.getSheetByName(CONFIG_SHEETS.ACCOUNTS);
    loginPerf.openSpreadsheetMs = Date.now() - phaseStartedAt;
    if (!sheet) throw new Error('Username atau password salah.');

    const found = authenticateAccountRow_(sheet, payload.username, payload.password, loginPerf);
    if (!found) {
      phaseStartedAt = Date.now();
      appendAuthAudit_(payload.username || 'unknown', 'LOGIN_FAILED', STATUS.FAILED, 'Login gagal untuk username: ' + (payload.username || 'unknown'));
      loginPerf.auditMs = Date.now() - phaseStartedAt;
      loginPerf.outcome = 'INVALID_CREDENTIALS';
      loginPerf.totalMs = Date.now() - perfStartedAt;
      console.info('LOGIN_PERF ' + JSON.stringify(loginPerf));
      throw new Error('Username atau password salah.');
    }

    clearLoginRateLimit_(found.username);

    phaseStartedAt = Date.now();
    const session = createUserSession_(found);
    loginPerf.saveSessionMs = Date.now() - phaseStartedAt;

    phaseStartedAt = Date.now();
    appendAuthAudit_(found.displayName || found.username, 'LOGIN_SUCCESS', 'SUCCESS', 'Login berhasil: ' + found.username);
    loginPerf.auditMs = Date.now() - phaseStartedAt;
    loginPerf.outcome = 'SUCCESS';
    loginPerf.totalMs = Date.now() - perfStartedAt;
    console.info('LOGIN_PERF ' + JSON.stringify(loginPerf));

    return {
      sessionId: session.sessionId,
      accountId: session.accountId,
      username: session.username,
      role: session.role,
      displayName: session.displayName,
      loggedInAt: session.loggedInAt
    };
  },

  /**
   * Invalidate an active session and record logout audit.
   * @param {AuthPayload} [payload]
   * @return {{loggedOut: boolean}}
   */
  logout: function (payload) {
    const sessionId = payload && payload._sessionId;
    if (sessionId) {
      let actorName = '';
      try {
        const s = loadSession_(sessionId);
        if (s) actorName = s.displayName || s.username || '';
      } catch (e) {
        console.warn('logout: gagal membaca sesi sebelum hapus: ' + e.message);
      }
      deleteSession_(sessionId);
      appendAuthAudit_(actorName || 'unknown', 'LOGOUT', 'SUCCESS', 'Logout');
    }
    return { loggedOut: true };
  },

  /**
   * Resolve active portal user from _sessionId or return guest identity.
   * @param {AuthPayload} [payload]
   * @return {{accountId?: string, username: string, role: string, displayName: string, loggedInAt?: string}}
   */
  getCurrentUser: function (payload) {
    const sessionId = payload && payload._sessionId;
    if (sessionId) {
      try {
        const session = loadSession_(sessionId);
        if (session) {
          if (session.expiresAt && Date.now() < session.expiresAt) {
            slideSession_(sessionId, session);
            const user = { accountId: session.accountId, username: session.username, role: session.role, displayName: session.displayName, loggedInAt: session.loggedInAt };
            setRequestPortalUser_(user);
            return user;
          }
          deleteSession_(sessionId);
        }
      } catch (err) {
        console.warn('getCurrentUser parse error: ' + err.message);
      }
    }
    return { role: 'guest', username: '', displayName: 'Tamu' };
  },

  /**
   * Create the initial default admin account during workspace setup if missing.
   * @return {{created: boolean, reason?: string, defaultPassword?: string, sessionId?: string}}
   */
  saveDefaultAdmin: function () {
    const ssId = PropertiesService.getScriptProperties().getProperty(PROP_KEYS.CONFIG_SPREADSHEET_ID);
    if (!ssId) return { created: false, reason: 'no_workspace' };

    const ss = openSpreadsheetById_(ssId);
    let sheet = ss.getSheetByName(CONFIG_SHEETS.ACCOUNTS);
    if (!sheet) sheet = ss.insertSheet(CONFIG_SHEETS.ACCOUNTS);

    const existing = sheet.getDataRange().getDisplayValues();
    if (existing.length > 1) {
      const hasAdmin = existing.slice(1).some(function (row) { return String(row[1] || '').trim() === 'admin'; });
      if (hasAdmin) return { created: false, reason: 'exists' };
      sheet.getRange(2, 1, existing.length - 1, existing[0].length).clearContent();
    }

    if (!sheet.getRange(1, 1).getValue()) {
      sheet.getRange(1, 1, 1, ACCOUNT_HEADERS.length).setValues([ACCOUNT_HEADERS]);
      sheet.getRange(1, 1, 1, ACCOUNT_HEADERS.length).setFontWeight('normal');
    }

    const password = generatePassword_();
    const hash = hashPasswordV3_(password, 'admin');
    sheet.appendRow([Utilities.getUuid(), 'admin', hash, 'admin', 'Administrator', 'TRUE', new Date().toISOString(), new Date().toISOString()]);

    const session = createUserSession_({
      accountId: 'admin',
      username: 'admin',
      role: 'admin',
      displayName: 'Administrator'
    });
    appendAuthAudit_('Sistem', 'ADMIN_INITIALIZED', 'SUCCESS', 'Membuat akun admin default');
    return { created: true, defaultPassword: password, sessionId: session.sessionId };
  }
};

/**
 * Validate session and return user object. Throws if session is invalid or expired.
 * @param {AuthPayload} payload - Must contain _sessionId.
 * @return {{accountId: string, username: string, role: string, displayName: string}}
 */
function requireAuth_(payload) {
  const sessionId = payload && payload._sessionId;
  if (!sessionId) throw new Error('Sesi login tidak ditemukan. Silakan login terlebih dahulu.');
  let session = null;
  try {
    session = loadSession_(sessionId);
  } catch (err) {
    console.warn('requireAuth_ loadSession_ gagal: ' + err.message);
    session = null;
  }
  if (session && session.expiresAt && Date.now() < session.expiresAt) {
    slideSession_(sessionId, session);
    const user = {
      accountId: session.accountId,
      username: session.username,
      role: session.role,
      displayName: session.displayName
    };
    setRequestPortalUser_(user);
    return user;
  }
  throw new Error('Sesi login telah berakhir. Silakan login kembali.');
}

/**
 * Validate session and require admin role. Throws if not admin.
 * @param {AuthPayload} payload - Must contain _sessionId.
 * @return {{accountId: string, username: string, role: string, displayName: string}}
 */
function requireAdmin_(payload) {
  const user = requireAuth_(payload);
  if (user.role !== 'admin') throw accessDeniedError_('PORTAL_ROLE_ADMIN', 'Akses ditolak. Hanya admin yang dapat melakukan tindakan ini.');
  return user;
}

/**
 * Penghapusan arsip melalui portal boleh dilakukan petugas (user) dan admin.
 * Role guest tetap read-only. Permission Viewer di Drive tidak berpengaruh karena
 * mutasi dijalankan web app sebagai akun deployer.
 * @param {AuthPayload} payload
 * @return {{accountId: string, username: string, role: string, displayName: string}}
 */
function requireArchiveDeletionRole_(payload) {
  const user = requireAuth_(payload);
  if (user.role !== 'admin' && user.role !== 'user') {
    throw accessDeniedError_(
      'PORTAL_ROLE_ARCHIVE_DELETE',
      'Akses ditolak. Hanya petugas atau admin yang dapat menghapus arsip.'
    );
  }
  return user;
}
