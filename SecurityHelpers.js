'use strict';

/**
 * Tulis satu baris audit. Tidak pernah melempar error — audit yang gagal tidak
 * boleh menggagalkan aksi utama.
 * @param {{displayName?:string,username?:string}|null} actor
 * @param {string} action
 * @param {{year?:*,activityId?:string,subActivityId?:string,folderId?:string,status?:string,count?:number,message?:string}} [opts]
 */
function auditAction_(actor, action, opts) {
  opts = opts || {};
  try {
    const context = typeof getApiRequestContext_ === 'function' ? getApiRequestContext_() : null;
    let message = opts.message || '';
    if (context && context.requestId) {
      message += (message ? ' | ' : '') + 'request_id=' + context.requestId;
    }
    ConfigRepository.appendAdminAudit({
      created_at: new Date().toISOString(),
      actor: (actor && (actor.displayName || actor.username)) || 'Sistem',
      action: action,
      year: opts.year || '',
      activity_id: opts.activityId || '',
      sub_activity_id: opts.subActivityId || '',
      folder_id: opts.folderId || '',
      status: opts.status || 'SUCCESS',
      message: message
    });
  } catch (error) {
    console.error('audit gagal (' + action + '): ' + error.message);
    try {
      SystemLogger.error('AUDIT_WRITE_FAILED', 'Audit gagal: ' + action, { message: error.message });
    } catch (logErr) {
      console.warn('SystemLogger.error gagal saat audit gagal: ' + logErr.message);
    }
  }
}

/**
 * Ambil user aktif dari sesi pada payload (untuk endpoint tanpa requireAuth_).
 * @param {object} payload
 * @return {PortalIdentity|null}
 */
function auditActor_(payload) {
  try {
    const user = AuthService.getCurrentUser(payload);
    return (user && user.role !== 'guest') ? user : null;
  } catch (error) {
    console.warn('auditActor_ gagal: ' + error.message);
    return null;
  }
}

/**
 * Create a structured ACCESS_DENIED error tagged with failed check identifier.
 * @param {string} failedCheck
 * @param {string} [message]
 * @return {Error}
 */
function accessDeniedError_(failedCheck, message) {
  const error = new Error(message || 'Akses ditolak.');
  error.errorCode = 'ACCESS_DENIED';
  error.accessCheck = failedCheck || 'UNKNOWN_ACCESS_CHECK';
  return error;
}

/**
 * Infer standardized access-check tag from an error object or message.
 * @param {Error|string} error
 * @return {string}
 */
function inferAccessCheck_(error) {
  if (error && typeof error !== 'string' && error.accessCheck) return error.accessCheck;
  const message = String(error && typeof error !== 'string' && error.message ? error.message : error || '').toLowerCase();
  if (message.indexOf('permission') >= 0 || message.indexOf('access') >= 0) return 'PLATFORM_RESOURCE_ACCESS';
  if (message.indexOf('tidak ditemukan') >= 0) return 'RESOURCE_NOT_FOUND_OR_HIDDEN';
  return 'UNKNOWN_ACCESS_CHECK';
}

/**
 * Check whether access-denial diagnostic logging is enabled.
 * @return {boolean}
 */
function accessDiagnosticsEnabled_() {
  try {
    return PropertiesService.getScriptProperties().getProperty('ACCESS_DIAGNOSTICS_ENABLED') !== 'false';
  } catch (err) {
    console.warn('accessDiagnosticsEnabled_ gagal: ' + err.message);
    return true;
  }
}

/**
 * Log access-denial diagnostic context to SystemLogger.
 * @param {Error|string} error
 * @return {{googleEmail: string, portalUsername: string, portalRole: string, failedCheck: string}}
 */
function logAccessDiagnostic_(error) {
  const portalUser = getRequestPortalUser_() || {};
  const diagnostic = {
    googleEmail: detectedGoogleEmailForDiagnostics_(),
    portalUsername: String(portalUser.username || ''),
    portalRole: String(portalUser.role || ''),
    failedCheck: inferAccessCheck_(error)
  };
  if (accessDiagnosticsEnabled_()) {
    SystemLogger.warn('ACCESS_DENIED', String(error && typeof error !== 'string' && error.message ? error.message : error || 'Akses ditolak.'), {
      googleEmail: diagnostic.googleEmail,
      portalUsername: diagnostic.portalUsername || '(tidak tersedia)',
      portalRole: diagnostic.portalRole || '(tidak tersedia)',
      failedCheck: diagnostic.failedCheck
    });
  }
  return diagnostic;
}

/**
 * Build user-facing access denied message enriched with diagnostic context.
 * @param {Error|string} error
 * @param {{portalUsername?: string, googleEmail?: string, failedCheck?: string}} diagnostic
 * @return {string}
 */
function formatAccessDeniedMessage_(error, diagnostic) {
  const username = diagnostic.portalUsername || '(tidak tersedia)';
  const googleEmail = diagnostic.googleEmail || '(tidak tersedia)';
  const check = diagnostic.failedCheck || 'UNKNOWN_ACCESS_CHECK';
  const detail = String(error && typeof error !== 'string' && error.message ? error.message : error || 'Akses ditolak.');
  return 'Akses ditolak untuk username portal "' + username + '" (email Google terdeteksi: "' + googleEmail + '"). Pemeriksaan gagal: ' + check + '. ' + detail;
}

/**
 * Validasi URL yang dikirim client. Hanya izinkan skema http(s) untuk mencegah
 * stored-XSS lewat skema berbahaya (javascript:, data:, vbscript:).
 * @param {string} value
 * @param {string} [fieldName]
 * @return {string} URL yang sudah dipangkas
 */
function requireSafeUrl_(value, fieldName) {
  const str = Validator.requireString(value, fieldName || 'URL');
  if (!/^https?:\/\//i.test(str)) {
    throw new Error((fieldName || 'URL') + ' harus diawali http:// atau https://.');
  }
  return str;
}

/**
 * Validasi nama yang akan dipakai sebagai nama folder Drive DAN nama sheet.
 * Menolak karakter terlarang Drive (\ / : * ? " < > |) plus karakter terlarang
 * nama sheet Google ([ ]). Mencegah operasi gagal di tengah jalan (folder ter-rename
 * tapi rename sheet melempar error -> desync).
 * @param {string} name
 * @param {string} [fieldName]
 * @return {string} nama yang sudah dipangkas
 */
function sanitizeNameForSheetAndDrive_(name, fieldName) {
  const trimmed = String(name || '').trim();
  if (!trimmed) throw new Error((fieldName || 'Nama') + ' wajib diisi.');
  if (/[\\/:*?"<>|[\]]/.test(trimmed)) {
    throw new Error((fieldName || 'Nama') + ' mengandung karakter terlarang ( \\ / : * ? " < > | [ ] ).');
  }
  return trimmed;
}

/**
 * Strip sensitive fields (password hash) from an account row before returning to client.
 * Internal callers (hasActiveAdminAccount_, deleteAccount) use ConfigService.listAccounts
 * directly and never expose the raw row to the client.
 * @param {Record<string, unknown>} account
 * @return {object}
 */
function stripAccountSecrets_(account) {
  const safe = Object.assign({}, account);
  delete safe.password_hash;
  return safe;
}

/**
 * Require admin session once workspace has an active admin account; fail-closed on lookup errors.
 * @param {object} [payload]
 * @return {object|null}
 */
function requireAdminIfWorkspaceSecured_(payload) {
  const settings = ConfigService.getSettings();
  if (!settings.configSpreadsheetId) return null;
  const sessionUser = AuthService.getCurrentUser(payload || {});
  if (sessionUser && sessionUser.role !== 'guest') setRequestPortalUser_(sessionUser);
  let hasAdmin;
  try {
    hasAdmin = ConfigService.listAccounts().some(function (account) {
      return String(account.role || '').trim().toLowerCase() === 'admin';
    });
  } catch (error) {
    // FAIL CLOSED: kegagalan membaca daftar akun TIDAK boleh diperlakukan sebagai
    // "boleh". Kalau dibiarkan return null, error transient bisa membuka jalan
    // mengubah configSpreadsheetId tanpa otorisasi.
    console.warn('Admin account check failed, denying for safety: ' + error.message);
    throw accessDeniedError_('ADMIN_ACCOUNT_LOOKUP', 'Akses ditolak. Verifikasi akun admin gagal, coba lagi.');
  }
  if (!hasAdmin) return null; // benar-benar belum ada admin (bootstrap awal)
  return requireAdmin_(payload);
}

/**
 * Return true if at least one admin account exists in config.
 * @return {boolean}
 */
function hasActiveAdminAccount_() {
  try {
    return ConfigService.listAccounts().some(function (account) {
      return String(account.role || '').trim().toLowerCase() === 'admin';
    });
  } catch (error) {
    console.warn('Admin account check failed: ' + error.message);
    return false;
  }
}
