'use strict';

const LOGIN_RATE_LIMIT_WINDOW_MS = 60000;
const LOGIN_RATE_LIMIT_MAX_ATTEMPTS = 10;

// Konteks request hanya diisi dari sesi login internal portal. Email Google tidak
// pernah dipakai untuk autentikasi/otorisasi; pembacaan Session hanya untuk log diagnosis.
let _requestPortalUser_ = null;

/**
 * Reset portal user state at the start of an API request.
 */
function resetRequestPortalUser_() {
  _requestPortalUser_ = null;
}

/**
 * Bind authenticated portal user to current request context.
 * @param {object|null} user
 */
function setRequestPortalUser_(user) {
  _requestPortalUser_ = user || null;
  if (typeof updateApiRequestActor_ === 'function') updateApiRequestActor_(_requestPortalUser_);
}

/**
 * Return current portal user bound to request context.
 * @return {Partial<PortalIdentity>|null}
 */
function getRequestPortalUser_() {
  return _requestPortalUser_;
}

/**
 * Build ScriptProperties key for login attempt tracking.
 * @param {string} username
 * @return {string}
 */
function loginRateLimitKey_(username) {
  return 'login_attempts_' + String(username || '').trim().toLowerCase();
}

/**
 * Enforce sliding-window login rate limiting per username.
 * @param {string} username
 */
function checkLoginRateLimit_(username) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) throw new Error('Layanan login sedang sibuk. Coba lagi beberapa saat.');
  try {
    const props = PropertiesService.getScriptProperties();
    const key = loginRateLimitKey_(username);
    const now = Date.now();
    let entries = [];
    const raw = props.getProperty(key);
    if (raw) {
      try {
        entries = JSON.parse(raw);
      } catch (err) {
        console.warn('checkLoginRateLimit_ parse error: ' + err.message);
        entries = [];
      }
    }
    entries = entries.filter(function (t) { return now - Number(t) < LOGIN_RATE_LIMIT_WINDOW_MS; });
    if (entries.length >= LOGIN_RATE_LIMIT_MAX_ATTEMPTS) {
      throw new Error('Terlalu banyak percobaan login. Coba lagi dalam 1 menit.');
    }
    entries.push(now);
    props.setProperty(key, JSON.stringify(entries));
  } finally {
    lock.releaseLock();
  }
}

/**
 * Clear recorded login attempts for a username after successful login.
 * @param {string} username
 */
function clearLoginRateLimit_(username) {
  try {
    PropertiesService.getScriptProperties().deleteProperty(loginRateLimitKey_(username));
  } catch (err) {
    console.warn('clearLoginRateLimit_ gagal: ' + err.message);
  }
}

/**
 * Create and persist a new portal session for an authenticated account.
 * @param {{accountId?: string, username: string, role: string, displayName?: string}} account
 * @return {{sessionId: string, accountId: string, username: string, role: string, displayName: string, loggedInAt: string, expiresAt: number}}
 */
function createUserSession_(account) {
  const sessionId = Utilities.getUuid();
  const now = new Date();
  const session = {
    sessionId: sessionId,
    accountId: account.accountId || '',
    username: account.username,
    role: account.role,
    displayName: account.displayName || account.username,
    loggedInAt: now.toISOString(),
    expiresAt: now.getTime() + SESSION_TTL_MS
  };
  saveSession_(sessionId, session);
  return session;
}

/**
 * Persist session payload to ScriptProperties and ScriptCache.
 * @param {string} sessionId
 * @param {PortalSession} session
 */
function saveSession_(sessionId, session) {
  const key = 'sess_' + sessionId;
  const serialized = JSON.stringify(session);
  PropertiesService.getScriptProperties().setProperty(key, serialized);
  try {
    CacheService.getScriptCache().put(key, serialized, SESSION_CACHE_TTL_SECONDS);
  } catch (err) {
    console.warn('saveSession_ cache put gagal: ' + err.message);
  }
}

/**
 * Load session from ScriptCache first, falling back to ScriptProperties.
 * @param {string} sessionId
 * @return {PortalSession|null}
 */
function loadSession_(sessionId) {
  if (!sessionId) return null;
  const key = 'sess_' + sessionId;
  let serialized = null;
  try {
    serialized = CacheService.getScriptCache().get(key);
  } catch (err) {
    console.warn('loadSession_ cache get gagal: ' + err.message);
  }
  if (!serialized) {
    serialized = PropertiesService.getScriptProperties().getProperty(key);
    if (serialized) {
      try {
        CacheService.getScriptCache().put(key, serialized, SESSION_CACHE_TTL_SECONDS);
      } catch (err) {
        console.warn('loadSession_ cache backfill gagal: ' + err.message);
      }
    }
  }
  if (!serialized) return null;
  try {
    return JSON.parse(serialized);
  } catch (err) {
    console.warn('loadSession_ JSON parse gagal, hapus sesi korup: ' + err.message);
    deleteSession_(sessionId);
    return null;
  }
}

/**
 * Remove a session from ScriptProperties and ScriptCache.
 * @param {string} sessionId
 */
function deleteSession_(sessionId) {
  if (!sessionId) return;
  const key = 'sess_' + sessionId;
  PropertiesService.getScriptProperties().deleteProperty(key);
  try {
    CacheService.getScriptCache().remove(key);
  } catch (err) {
    console.warn('deleteSession_ cache remove gagal: ' + err.message);
  }
}

/**
 * Sliding session: perpanjang masa berlaku selama user masih aktif. Hanya menulis
 * ulang ketika sudah melewati separuh TTL agar tidak boros tulis Script Properties.
 * @param {string} sessionId
 * @param {PortalSession} session
 */
function slideSession_(sessionId, session) {
  try {
    const remaining = session.expiresAt - Date.now();
    if (remaining < SESSION_TTL_MS / 2) {
      session.expiresAt = Date.now() + SESSION_TTL_MS;
      saveSession_(sessionId, session);
    }
  } catch (err) {
    console.warn('slideSession_ gagal: ' + err.message);
  }
}

/**
 * Delete all active sessions belonging to a specific accountId.
 * @param {string} accountId
 * @return {number} Number of deleted sessions
 */
function deleteSessionsForAccount_(accountId) {
  if (!accountId) return 0;
  const props = PropertiesService.getScriptProperties();
  const keys = props.getKeys();
  let deleted = 0;
  for (let i = 0; i < keys.length; i++) {
    const key = keys[i];
    if (key.indexOf('sess_') !== 0) continue;
    try {
      const raw = props.getProperty(key);
      const session = raw ? JSON.parse(raw) : null;
      if (session && session.accountId === accountId) {
        const sessionId = key.slice(5);
        deleteSession_(sessionId);
        deleted++;
      }
    } catch (err) {
      console.warn('deleteSessionsForAccount_ corrupt session removed: ' + err.message);
      props.deleteProperty(key);
      try {
        CacheService.getScriptCache().remove(key);
      } catch (cacheErr) {
        console.warn('deleteSessionsForAccount_ cache remove gagal: ' + cacheErr.message);
      }
    }
  }
  return deleted;
}

/**
 * Purge expired or malformed session entries from ScriptProperties and ScriptCache.
 */
function cleanupExpiredSessions_() {
  try {
    const props = PropertiesService.getScriptProperties();
    const keys = props.getKeys();
    const now = Date.now();
    for (let i = 0; i < keys.length; i++) {
      const key = keys[i];
      if (key.indexOf('sess_') !== 0) continue;
      try {
        const data = props.getProperty(key);
        if (data) {
          const session = JSON.parse(data);
          if (session.expiresAt && now > session.expiresAt) {
            props.deleteProperty(key);
            try {
              CacheService.getScriptCache().remove(key);
            } catch (cacheErr) {
              console.warn('cleanupExpiredSessions_ cache remove gagal: ' + cacheErr.message);
            }
          }
        }
      } catch (err) {
        console.warn('cleanupExpiredSessions_ corrupt entry removed: ' + err.message);
        props.deleteProperty(key);
      }
    }
  } catch (err) {
    console.error('cleanupExpiredSessions_ error:', err.message);
  }
}
