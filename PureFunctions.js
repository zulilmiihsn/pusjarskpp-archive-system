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

function slug_(value) {
  return String(value || '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');
}

function isPelatihanActivity_(activityId, subActivityName, formalArchiveName) {
  const act = String(activityId || '').toLowerCase();
  const name = (String(subActivityName || '') + ' ' + String(formalArchiveName || '')).toLowerCase();
  if (act === 'latsar_cpns' || act === 'kepemimpinan') return true;
  if (/\b(pelatihan|diklat|latsar|pkn|pka|pkp|kepemimpinan)\b/i.test(name)) return true;
  return false;
}

function getDefaultKodeKlasifikasiForActivity_(activityId, subActivityName) {
  return isPelatihanActivity_(activityId, subActivityName) ? 'PDP.07.1' : '';
}

function pad2_(value) {
  if (value === null || value === undefined) return '00';
  const text = String(value).trim();
  if (!text) return '00';
  return text.length === 1 ? '0' + text : text;
}

function formatFilingCabinetLabel_(activity) {
  if (!activity) return '';
  const laciNo = String(activity.laci_no || activity.laciNo || '').trim();
  const activityName = String(activity.activity_name || activity.label || '').trim();
  if (!laciNo) return '';
  const displayNo = /^\d+$/.test(laciNo) ? laciNo.padStart(2, '0') : laciNo;
  return displayNo + (activityName ? '. Laci ' + activityName : '');
}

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

function normalizeArchiveItemNumber_(value) {
  const raw = String(value === null || value === undefined ? '' : value).trim();
  if (!/^\d+$/.test(raw)) {
    throw new Error('Nomor Item Arsip harus berupa angka bulat positif.');
  }
  const numeric = Number(raw);
  if (!Number.isSafeInteger(numeric) || numeric < 1) {
    throw new Error('Nomor Item Arsip harus dimulai dari 1.');
  }
  return String(numeric).padStart(2, '0');
}

function getNextArchiveItemNumberFromValues_(values) {
  let maxNumber = 0;
  (values || []).forEach(function (value, index) {
    const raw = String(Array.isArray(value) ? value[0] : value || '').trim();
    if (!raw) return;
    let normalized;
    try {
      normalized = normalizeArchiveItemNumber_(raw);
    } catch (error) {
      throw new Error('Nomor Item Arsip tidak valid pada baris data ' + (index + 1) + ': "' + raw + '".');
    }
    maxNumber = Math.max(maxNumber, Number(normalized));
  });
  return normalizeArchiveItemNumber_(maxNumber + 1);
}

function getArchiveItemNumberMode_(metadata) {
  return String(metadata && metadata._nomor_item_arsip_mode || '').toUpperCase() === 'MANUAL'
    ? 'MANUAL'
    : 'AUTO';
}

function buildArchiveContextKey_(year, activity, subActivity) {
  return [
    String(year || ''),
    String(activity && activity.activity_id || ''),
    String(subActivity && subActivity.sub_activity_id || ''),
    cleanId_(activity && activity.spreadsheet_file_id || ''),
    normalizeSheetName_(subActivity && subActivity.target_sheet_name || ''),
    cleanId_(subActivity && subActivity.folder_id || '')
  ].join('|');
}

/**
 * Menjaga satu konteks arsip hanya memiliki satu sumber mapping yang tegas.
 * Config dapat diedit langsung di Spreadsheet, jadi invariant ini tetap harus
 * diperiksa saat runtime dan tidak boleh hanya mengandalkan UI Settings.
 */
function assertArchiveContextMappingInvariant_(config, year, activity, subActivity) {
  const activityId = String(activity && activity.activity_id || '');
  const subActivityId = String(subActivity && subActivity.sub_activity_id || '');
  const spreadsheetId = cleanId_(activity && activity.spreadsheet_file_id || '');
  const rawTargetSheetName = String(subActivity && subActivity.target_sheet_name || '').trim();
  const targetSheetName = rawTargetSheetName ? normalizeSheetName_(rawTargetSheetName) : '';
  const folderId = cleanId_(subActivity && subActivity.folder_id || '');

  if (!spreadsheetId) {
    throw new Error('Konfigurasi arsip tidak valid: spreadsheet_file_id kegiatan belum diisi.');
  }
  if (!targetSheetName) {
    throw new Error('Konfigurasi arsip tidak valid: target_sheet_name sub-kegiatan belum diisi.');
  }
  if (!folderId) {
    throw new Error('Konfigurasi arsip tidak valid: folder_id sub-kegiatan belum diisi.');
  }

  const configuredSubSpreadsheetId = cleanId_(subActivity && subActivity.spreadsheet_file_id || '');
  if (configuredSubSpreadsheetId && configuredSubSpreadsheetId !== spreadsheetId) {
    throw new Error(
      'Konfigurasi arsip tidak valid: spreadsheet_file_id sub-kegiatan berbeda dari mapping kegiatan.'
    );
  }

  const targetKey = targetSheetName.toLowerCase();
  const activeRows = (config && config.subActivities || []).filter(function (candidate) {
    if (!candidate) return false;
    if (candidate.is_active !== undefined && !isTrue_(candidate.is_active)) return false;
    return Number(candidate.year || year) === Number(year);
  });

  activeRows.forEach(function (candidate) {
    const candidateActivityId = String(candidate.activity_id || '');
    const candidateSubActivityId = String(candidate.sub_activity_id || '');
    if (candidate === subActivity) return;

    if (candidateActivityId === activityId && candidateSubActivityId === subActivityId) {
      throw new Error('Konfigurasi arsip ambigu: sub_activity_id aktif terduplikasi dalam kegiatan yang sama.');
    }

    const candidateFolderId = cleanId_(candidate.folder_id || '');
    if (candidateFolderId && candidateFolderId === folderId) {
      throw new Error(
        'Konfigurasi arsip ambigu: folder Drive dipakai oleh lebih dari satu sub-kegiatan aktif.'
      );
    }

    const rawCandidateSheetName = String(candidate.target_sheet_name || '').trim();
    const candidateSheetName = rawCandidateSheetName ? normalizeSheetName_(rawCandidateSheetName) : '';
    if (candidateActivityId === activityId && candidateSheetName && candidateSheetName.toLowerCase() === targetKey) {
      throw new Error(
        'Konfigurasi arsip ambigu: tab detail "' + targetSheetName +
        '" dipakai oleh sub-kegiatan aktif "' + String(candidate.sub_activity_name || candidateSubActivityId) +
        '" dan "' + String(subActivity.sub_activity_name || subActivityId) + '".'
      );
    }
  });

  return true;
}

function isPersistedArchiveDetailRow_(metadata) {
  return !!String(metadata && (
    metadata.uraian_informasi_item || metadata.lokasi_simpan
  ) || '').trim();
}

/**
 * Nomor urut sub-kegiatan disimpan di sort_order.
 * no_folder pada config adalah nomor folder tingkat kegiatan, bukan kolom
 * "No Folder" per baris pada sheet Rekap.
 */
function resolveSubActivityArchiveNumber_(subActivity, activity) {
  const sortOrder = String(subActivity && subActivity.sort_order || '').trim();
  if (sortOrder) return sortOrder;
  return String(activity && activity.folder_no || '').trim();
}

function compareSubActivitiesByArchiveNumber_(a, b) {
  const archiveCompare = resolveSubActivityArchiveNumber_(a).localeCompare(
    resolveSubActivityArchiveNumber_(b),
    'id',
    { numeric: true, sensitivity: 'base' }
  );
  return archiveCompare || Number(a && a.sort_order || 0) - Number(b && b.sort_order || 0);
}

function romanNumeralToInt_(value) {
  const text = String(value || '').toUpperCase().trim();
  if (!text || !/^[IVXLCDM]+$/.test(text)) return null;
  const values = { I: 1, V: 5, X: 10, L: 50, C: 100, D: 500, M: 1000 };
  let total = 0;
  let previous = 0;
  for (let index = text.length - 1; index >= 0; index--) {
    const current = values[text.charAt(index)] || 0;
    if (current < previous) total -= current;
    else {
      total += current;
      previous = current;
    }
  }
  return total > 0 ? total : null;
}

function extractSubActivityOrdinal_(value) {
  const text = String(value || '').trim();
  if (!text) return null;
  const match = text.match(/(?:angkatan|(?:^|\s)ak)\s*[-.]?\s*(\d+|[IVXLCDM]+)\b/i) ||
    text.match(/^\s*(\d+|[IVXLCDM]+)\s*[.)-]?\s+/i);
  if (!match) return null;
  if (/^\d+$/.test(match[1])) return Number(match[1]);
  return romanNumeralToInt_(match[1]);
}

function inferSubActivityLocalOrder_(subActivity, activity) {
  const explicit = Number(subActivity && subActivity.local_sort_order);
  if (explicit > 0) return explicit;

  const existingGlobal = Number(subActivity && subActivity.sort_order);
  if (existingGlobal > 0) return existingGlobal;

  const observed = Number(subActivity && subActivity._observed_archive_number);
  if (observed > 0) return observed;

  return Number.MAX_SAFE_INTEGER;
}

function compareSubActivitiesByLocalOrder_(a, b, activity) {
  const rankA = inferSubActivityLocalOrder_(a, activity);
  const rankB = inferSubActivityLocalOrder_(b, activity);
  if (rankA !== rankB) return rankA - rankB;
  const nameA = String(a && (a.sub_activity_name || a.formal_archive_name) || '');
  const nameB = String(b && (b.sub_activity_name || b.formal_archive_name) || '');
  return nameA.localeCompare(nameB, 'id', { numeric: true, sensitivity: 'base' }) ||
    String(a && a.sub_activity_id || '').localeCompare(String(b && b.sub_activity_id || ''));
}

/**
 * Membuat satu urutan global 1..N untuk seluruh sub-kegiatan aktif pada satu tahun.
 * Sub-kegiatan nonaktif tetap ikut urutan lokal agar restore kembali ke posisi lama,
 * tetapi tidak memperoleh nomor global.
 */
function buildGlobalArchiveNumberPlan_(activities, subActivities) {
  const activeActivities = (activities || []).filter(function (activity) {
    return activity && (activity.is_active === undefined || isTrue_(activity.is_active));
  }).slice().sort(function (a, b) {
    return Number(a.sort_order || 0) - Number(b.sort_order || 0) ||
      String(a.activity_id || '').localeCompare(String(b.activity_id || ''));
  });
  const activityById = {};
  activeActivities.forEach(function (activity) {
    activityById[String(activity.activity_id || '')] = activity;
  });

  const assignments = [];
  let globalNumber = 1;
  activeActivities.forEach(function (activity) {
    const rows = (subActivities || []).filter(function (subActivity) {
      return String(subActivity && subActivity.activity_id || '') === String(activity.activity_id || '');
    }).slice().sort(function (a, b) {
      return compareSubActivitiesByLocalOrder_(a, b, activity);
    });

    rows.forEach(function (subActivity, index) {
      const active = isTrue_(subActivity.is_active);
      assignments.push({
        year: subActivity.year || activity.year,
        activityId: activity.activity_id,
        subActivityId: subActivity.sub_activity_id,
        localSortOrder: index + 1,
        globalNumber: active ? globalNumber++ : undefined,
        isActive: active,
        subActivity: subActivity,
        activity: activity
      });
    });
  });

  const activeAssignments = assignments.filter(function (assignment) { return assignment.isActive; });
  return {
    assignments: assignments,
    activeAssignments: activeAssignments,
    totalActive: activeAssignments.length,
    activityById: activityById
  };
}

function sanitizeFilePart_(value) {
  return String(value || '')
    .replace(/[\\:*?"<>|]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, MAX_FILE_PART_LENGTH);
}

function normalizeSheetName_(value) {
  return String(value || 'Sheet')
    .replace(/[:\\/?*\[\]]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, MAX_SHEET_NAME_LENGTH);
}

/* ── Higher-level helpers built from primitives ── */

function normalizeHexColor_(value, fallback) {
  const candidate = String(value || '').trim().toUpperCase();
  if (/^#[0-9A-F]{6}$/.test(candidate)) return candidate;
  return String(fallback || DEFAULT_TEMPLATE_CATEGORY_COLOR || '#2563EB').trim().toUpperCase();
}

/**
 * Run action with exponential backoff retry for transient Google API errors.
 * Retries only on rate-limit, quota, timeout, or server errors.
 * @param {function(): *} action
 * @param {number} maxRetries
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
 * @param {function(): *} action
 * @param {number} lockTimeoutMs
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

function invalidateTemplatesCache_(year) {
  try {
    const y = year || ConfigService.getSettings().currentYear || DEFAULT_YEAR;
    CacheService.getScriptCache().remove('tpl_data_' + y);
  } catch (_) {}
}

function invalidateTutorialsCache_() {
  try {
    CacheService.getScriptCache().remove('portal_tutorials_list');
  } catch (_) {}
}

/**
 * Parse video URL to identify type (youtube, drive, direct) and construct embed URL + thumbnail.
 * @param {string} rawUrl
 * @return {{embedType: string, videoId: string, embedUrl: string, thumbnailUrl: string, valid: boolean}}
 */
function parseVideoEmbedInfo_(rawUrl) {
  const url = String(rawUrl || '').trim();
  if (!url) return { embedType: 'none', videoId: '', embedUrl: '', thumbnailUrl: '', valid: false };

  // 1. YouTube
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

  // 2. Google Drive Video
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

  // 3. Direct Video File (MP4, WebM, OGG) or generic web URL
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
