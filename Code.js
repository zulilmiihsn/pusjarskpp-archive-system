'use strict';

/**
 * Entrypoint: serve SPA shell.
 * @return {GoogleAppsScript.HTML.HtmlOutput}
 */
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Portal Arsip PUSJARSKPP')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

/**
 * Load partial HTML file for <?!= include_() ?>.
 * @param {string} filename
 * @return {string} Raw HTML content
 */
function include_(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Strip internal infrastructure details from error messages.
 * Prevents leaking Drive IDs, spreadsheet IDs, stack traces, etc.
 * @param {string} message
 * @return {string}
 */
function sanitizeError_(message) {
  if (!message) return 'Terjadi kesalahan tidak dikenal.';
  let msg = String(message);
  // Strip Google Drive / Spreadsheet IDs (25+ char base64url-like strings).
  // Ambang disamakan dengan cleanId_ ({25,}) agar ID 25-32 char tidak lolos.
  msg = msg.replace(/\b[A-Za-z0-9_-]{25,}\b/g, '[ID]');
  // Strip URLs before file paths; otherwise "//host/path" could be
  // consumed by the path regex and leave the scheme visible.
  msg = msg.replace(/https?:\/\/[^\s"']+/g, '[URL]');
  // Strip file paths
  msg = msg.replace(/(?:\/|[A-Z]:\\)[^\s"']+/g, '[path]');
  // Strip stack traces
  msg = msg.replace(/\n\s*at\s+.+/g, '');
  if (msg.length > 500) msg = msg.slice(0, 500) + '...';
  return msg;
}

/**
 * Determine error code from error message content.
 * @param {Error|string} errorOrMessage
 * @return {string}
 */
function getErrorCode_(errorOrMessage) {
  if (errorOrMessage && typeof errorOrMessage !== 'string' && errorOrMessage.errorCode) return errorOrMessage.errorCode;
  const raw = errorOrMessage && typeof errorOrMessage !== 'string' && errorOrMessage.message ? errorOrMessage.message : errorOrMessage;
  const m = String(raw || '').toLowerCase();
  if (m.indexOf('sesi login') >= 0 || m.indexOf('sesi telah berakhir') >= 0) return 'AUTH_ERROR';
  if (m.indexOf('akses ditolak') >= 0 || m.indexOf('akses tidak ditemukan') >= 0 || m.indexOf('hanya admin') >= 0 || m.indexOf('access denied') >= 0 || m.indexOf('permission') >= 0 || m.indexOf('while accessing') >= 0) return 'ACCESS_DENIED';
  if (m.indexOf('terlalu banyak percobaan') >= 0) return 'RATE_LIMIT_ERROR';
  if (m.indexOf('wajib diisi') >= 0 || m.indexOf('tidak valid') >= 0 || m.indexOf('harus berupa teks') >= 0) return 'VALIDATION_ERROR';
  if (m.indexOf('tidak ditemukan') >= 0) return 'NOT_FOUND_ERROR';
  if (m.indexOf('sedang sibuk') >= 0 || m.indexOf('lock') >= 0) return 'LOCK_ERROR';
  if (m.indexOf('limit') >= 0 || m.indexOf('quota') >= 0 || m.indexOf('timeout') >= 0) return 'QUOTA_ERROR';
  return 'INTERNAL_ERROR';
}

/**
 * Wrap a GAS-callable action in {success, data|error, errorCode}.
 * Every public API function uses this for uniform error handling.
 * @param {() => *} action
 * @return {{success: boolean, data?: *, error?: string, errorCode?: string, requestId?: string}}
 */
function wrapApi_(action) {
  if (typeof resetRequestPortalUser_ === 'function') resetRequestPortalUser_();
  const requestContext = typeof beginApiRequestContext_ === 'function'
    ? beginApiRequestContext_()
    : null;
  try {
    const data = action();
    try {
      if (typeof logSlowApiRequest_ === 'function') logSlowApiRequest_(requestContext);
    } catch (logErr) {
      console.warn('logSlowApiRequest_ gagal: ' + logErr.message);
    }
    return {
      success: true,
      data: data,
      requestId: requestContext && requestContext.requestId ? requestContext.requestId : ''
    };
  } catch (error) {
    console.error(error.message);
    const errorCode = getErrorCode_(error);
    let clientMessage = error.message;
    if (errorCode === 'ACCESS_DENIED' && typeof logAccessDiagnostic_ === 'function') {
      const diagnostic = logAccessDiagnostic_(error);
      clientMessage = formatAccessDeniedMessage_(error, diagnostic);
    }
    try {
      if (typeof logFailedApiRequest_ === 'function') {
        logFailedApiRequest_(requestContext, error, errorCode);
      }
    } catch (logErr) {
      console.warn('logFailedApiRequest_ gagal: ' + logErr.message);
    }
    const sanitizedMsg = sanitizeError_(clientMessage);
    return {
      success: false,
      error: sanitizedMsg,
      errorCode: errorCode,
      requestId: requestContext && requestContext.requestId ? requestContext.requestId : ''
    };
  } finally {
    try {
      if (typeof finishApiRequestContext_ === 'function') finishApiRequestContext_();
    } catch (finErr) {
      console.warn('finishApiRequestContext_ gagal: ' + finErr.message);
    }
  }
}

/**
 * Muat data bootstrap awal aplikasi untuk client.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function getBootstrap(payload) {
  return wrapApi_(() => WorkspaceController.getClientBootstrap(payload || {}));
}

/**
 * Lazy-load aset dekoratif berat (background gedung & ornamen) di luar payload
 * HTML awal. Dipanggil client hanya saat toggle background aktif.
 * @return {{success: boolean, data?: {gedungUtama: string, ornamen: string}, error?: string}}
 */
function getDecorativeAssets() {
  return wrapApi_(() => JSON.parse(HtmlService.createHtmlOutputFromFile('ClientAssetsHeavy').getContent()));
}

/**
 * Simpan pengaturan workspace.
 * @param {object} payload
 * @return {{success: boolean, data?: object, error?: string}}
 */
function saveSettings(payload) {
  return wrapApi_(() => WorkspaceController.saveSettings(payload));
}

/**
 * Pasang trigger maintenance harian pada project script.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function installMaintenanceTrigger(payload) {
  return wrapApi_(() => WorkspaceController.installMaintenanceTrigger(payload || {}));
}

/**
 * Inisialisasi struktur workspace tahun aktif beserta spreadsheet & folder.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function initializeWorkspace(payload) {
  return wrapApi_(() => WorkspaceController.initializeWorkspace(payload || {}));
}

/**
 * Hapus data konfigurasi untuk tahun tertentu.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function deleteYear(payload) {
  return wrapApi_(() => WorkspaceController.deleteYear(payload || {}));
}

/**
 * Reset konfigurasi workspace.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function resetWorkspace(payload) {
  return wrapApi_(() => WorkspaceController.resetWorkspace(payload || {}));
}

/**
 * Perbarui pemetaan satu sub-kegiatan.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function updateSubActivityMapping(payload) {
  return wrapApi_(() => WorkspaceController.updateSubActivityMapping(payload || {}));
}

/**
 * Perbarui pemetaan beberapa sub-kegiatan secara batch.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function batchUpdateSubActivityMappings(payload) {
  return wrapApi_(() => WorkspaceController.batchUpdateSubActivityMappings(payload || {}));
}

/**
 * Ambil informasi versi aplikasi saat ini.
 * @return {{success: boolean, data?: object, error?: string}}
 */
function getSystemVersion() {
  return wrapApi_(() => WorkspaceController.getSystemVersion());
}

/**
 * Autentikasi user portal dan buat sesi login.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function login(payload) {
  return wrapApi_(() => AccountController.login(payload || {}));
}

/**
 * Akhiri sesi login aktif.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function logout(payload) {
  return wrapApi_(() => AccountController.logout(payload || {}));
}

/**
 * Ambil profil user aktif berdasarkan token sesi.
 * @param {object} [payload]
 * @return {{success: boolean, data?: object, error?: string}}
 */
function getCurrentUser(payload) {
  return wrapApi_(() => AccountController.getCurrentUser(payload || {}));
}
