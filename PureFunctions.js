'use strict';

/**
 * Extract Google Drive file/folder ID from a full URL or raw ID.
 * @param {string} value
 * @return {string}
 */
function cleanId_(value) {
  const text = String(value || '').trim();
  const match = text.match(/[-\w]{25,}/);
  return match ? match[0] : text;
}

/**
 * Parse boolean from spreadsheet text or JS value.
 * @param {*} value
 * @return {boolean}
 */
function isTrue_(value) {
  return String(value).toUpperCase() === 'TRUE' || value === true;
}

/**
 * Normalize string into lowercase underscore slug.
 * @param {string} value
 * @return {string}
 */
function slug_(value) {
  return String(value || '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');
}

/**
 * Check whether an activity or sub-activity represents a training program.
 * @param {string} activityId
 * @param {string} subActivityName
 * @param {string} [formalArchiveName]
 * @return {boolean}
 */
function isPelatihanActivity_(activityId, subActivityName, formalArchiveName) {
  const act = String(activityId || '').toLowerCase();
  const name = (String(subActivityName || '') + ' ' + String(formalArchiveName || '')).toLowerCase();
  if (act === 'latsar_cpns' || act === 'kepemimpinan') return true;
  if (/\b(pelatihan|diklat|latsar|pkn|pka|pkp|kepemimpinan)\b/i.test(name)) return true;
  return false;
}

/**
 * Return default classification code for training-related activities.
 * @param {string} activityId
 * @param {string} subActivityName
 * @return {string}
 */
function getDefaultKodeKlasifikasiForActivity_(activityId, subActivityName) {
  return isPelatihanActivity_(activityId, subActivityName) ? 'PDP.07.1' : '';
}

/**
 * Zero-pad a 1-digit value to at least 2 characters.
 * @param {*} value
 * @return {string}
 */
function pad2_(value) {
  if (value === null || value === undefined) return '00';
  const text = String(value).trim();
  if (!text) return '00';
  return text.length === 1 ? '0' + text : text;
}

/**
 * Format filing cabinet label from activity metadata.
 * @param {ArchiveActivity} activity
 * @return {string}
 */
function formatFilingCabinetLabel_(activity) {
  if (!activity) return '';
  const laciNo = String(activity.laci_no || activity.laciNo || '').trim();
  const activityName = String(activity.activity_name || activity.label || '').trim();
  if (!laciNo) return '';
  const displayNo = /^\d+$/.test(laciNo) ? laciNo.padStart(2, '0') : laciNo;
  return displayNo + (activityName ? '. Laci ' + activityName : '');
}

/**
 * Build location hyperlink metadata fields for a sub-activity archive entry.
 * @param {ArchiveActivity} activity
 * @param {ArchiveSubActivity} subActivity
 * @return {object}
 */
function buildArchiveLocationMetadata_(activity, subActivity) {
  const filingCabinet = formatFilingCabinetLabel_(activity);
  const laci = String(subActivity && subActivity.sub_activity_name || '').trim();
  const archiveNumber = resolveSubActivityArchiveNumber_(subActivity, activity);
  return {
    no_filing_cabinet: filingCabinet,
    _no_filing_cabinet_path: filingCabinet,
    _no_filing_cabinet_url: activity && activity.laci_folder_id
      ? 'https://drive.google.com/drive/folders/' + activity.laci_folder_id
      : '',
    no_laci: laci,
    _no_laci_path: laci,
    _no_laci_url: subActivity && subActivity.folder_id
      ? 'https://drive.google.com/drive/folders/' + subActivity.folder_id
      : '',
    no_folder: archiveNumber ? pad2_(archiveNumber) : '',
    _no_folder_path: '',
    _no_folder_url: ''
  };
}

/**
 * Sanitize a string for safe use as part of a Drive filename.
 * @param {string} value
 * @return {string}
 */
function sanitizeFilePart_(value) {
  return String(value || '')
    .replace(/[\\:*?"<>|]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, MAX_FILE_PART_LENGTH);
}

/**
 * Normalize a string for safe use as a Google Sheets tab name.
 * @param {string} value
 * @return {string}
 */
function normalizeSheetName_(value) {
  return String(value || 'Sheet')
    .replace(/[:\\/?*\[\]]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, MAX_SHEET_NAME_LENGTH);
}

/**
 * Normalize hex color string or return fallback color.
 * @param {string} value
 * @param {string} [fallback]
 * @return {string}
 */
function normalizeHexColor_(value, fallback) {
  const candidate = String(value || '').trim().toUpperCase();
  if (/^#[0-9A-F]{6}$/.test(candidate)) return candidate;
  return String(fallback || DEFAULT_TEMPLATE_CATEGORY_COLOR || '#2563EB').trim().toUpperCase();
}

/**
 * Run action with exponential backoff retry for transient Google API errors.
 * Retries only on rate-limit, quota, timeout, or server errors.
 * @param {() => *} action
 * @param {number} [maxRetries]
 * @return {*}
 */
function withRetry_(action, maxRetries = RETRY_MAX_ATTEMPTS) {
  let attempt = 0;
  while (attempt < maxRetries) {
    try {
      return action();
    } catch (error) {
      const errStr = String(error).toLowerCase();
      if (errStr.includes('limit') || errStr.includes('quota') || errStr.includes('timeout') || errStr.includes('server')) {
        attempt++;
        if (attempt >= maxRetries) throw error;
        Utilities.sleep((Math.pow(2, attempt) * 1000) + Math.round(Math.random() * 1000));
      } else {
        throw error;
      }
    }
  }
}

// Apps Script mengisolasi setiap eksekusi. Panggilan bertingkat dalam satu eksekusi
// memakai objek lock yang sama dan hanya pemanggil terluar yang melepasnya.
let activeScriptLock_ = null;

/**
 * Run action inside LockService for concurrency safety.
 * @param {() => *} action
 * @param {number} [lockTimeoutMs]
 * @return {*}
 */
function withLock_(action, lockTimeoutMs = 60000) {
  if (activeScriptLock_ && activeScriptLock_.hasLock()) return action();
  const lock = LockService.getScriptLock();
  if (lock.hasLock()) return action();
  try {
    lock.waitLock(lockTimeoutMs);
  } catch (e) {
    Utilities.sleep(500);
    lock.waitLock(10000);
  }
  activeScriptLock_ = lock;
  try {
    return action();
  } finally {
    activeScriptLock_ = null;
    lock.releaseLock();
  }
}

/**
 * Invalidate cached template list for a given year.
 * @param {*} [year]
 */
function invalidateTemplatesCache_(year) {
  try {
    const y = year || ConfigService.getSettings().currentYear || DEFAULT_YEAR;
    CacheService.getScriptCache().remove('tpl_data_' + y);
  } catch (error) {
    console.warn('invalidateTemplatesCache_ gagal: ' + error.message);
  }
}

/**
 * Invalidate cached tutorials list.
 */
function invalidateTutorialsCache_() {
  try {
    CacheService.getScriptCache().remove('portal_tutorials_list');
  } catch (error) {
    console.warn('invalidateTutorialsCache_ gagal: ' + error.message);
  }
}

/**
 * Parse video URL to identify type (youtube, drive, direct) and construct embed URL + thumbnail.
 * @param {string} rawUrl
 * @return {{embedType: string, videoId: string, embedUrl: string, thumbnailUrl: string, valid: boolean}}
 */
function parseVideoEmbedInfo_(rawUrl) {
  const url = String(rawUrl || '').trim();
  if (!url) return { embedType: 'none', videoId: '', embedUrl: '', thumbnailUrl: '', valid: false };

  const ytMatch = url.match(/(?:youtu\.be\/|youtube\.com\/(?:embed\/|v\/|watch\?v=|watch\?.+&v=|shorts\/))([\w-]{11})/i);
  if (ytMatch) {
    const videoId = ytMatch[1];
    return {
      embedType: 'youtube',
      videoId: videoId,
      embedUrl: 'https://www.youtube-nocookie.com/embed/' + videoId + '?autoplay=1&rel=0',
      thumbnailUrl: 'https://img.youtube.com/vi/' + videoId + '/hqdefault.jpg',
      valid: true
    };
  }

  let driveId = '';
  const fileMatch = url.match(/\/file\/d\/([a-zA-Z0-9_-]{25,})/i);
  const idMatch = url.match(/[?&]id=([a-zA-Z0-9_-]{25,})/i);
  if (fileMatch) {
    driveId = fileMatch[1];
  } else if (idMatch) {
    driveId = idMatch[1];
  } else if (/drive\.google\.com/i.test(url)) {
    const genericMatch = url.match(/([a-zA-Z0-9_-]{25,})/);
    if (genericMatch) driveId = genericMatch[1];
  } else if (/^[a-zA-Z0-9_-]{25,50}$/.test(url)) {
    driveId = url;
  }

  if (driveId) {
    return {
      embedType: 'drive',
      videoId: driveId,
      embedUrl: 'https://drive.google.com/file/d/' + driveId + '/preview',
      thumbnailUrl: 'https://drive.google.com/thumbnail?id=' + driveId + '&sz=w800',
      valid: true
    };
  }

  if (/\.(mp4|webm|ogg|mov)(\?.*)?$/i.test(url) || url.startsWith('http://') || url.startsWith('https://')) {
    return {
      embedType: 'direct',
      videoId: '',
      embedUrl: url,
      thumbnailUrl: '',
      valid: true
    };
  }

  return { embedType: 'unknown', videoId: '', embedUrl: url, thumbnailUrl: '', valid: false };
}
