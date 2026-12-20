'use strict';

/**
 * Normalize archive item number as zero-padded positive integer string.
 * @param {*} value
 * @return {string}
 */
function normalizeArchiveItemNumber_(value) {
  const raw = String(value === null || value === undefined ? '' : value).trim();
  if (!/^\d+$/.test(raw)) throw new Error('Nomor Item Arsip harus berupa angka bulat positif.');
  const numeric = Number(raw);
  if (!Number.isSafeInteger(numeric) || numeric < 1) throw new Error('Nomor Item Arsip harus dimulai dari 1.');
  return String(numeric).padStart(2, '0');
}

/**
 * Compute next sequential archive item number from existing column values.
 * @param {Array<*>} values
 * @return {string}
 */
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

/**
 * Determine archive item numbering mode ('AUTO' or 'MANUAL').
 * @param {ArchiveMetadata} metadata
 * @return {string}
 */
function getArchiveItemNumberMode_(metadata) {
  return String(metadata && metadata._nomor_item_arsip_mode || '').toUpperCase() === 'MANUAL' ? 'MANUAL' : 'AUTO';
}

/**
 * Build canonical context key identifying a specific activity/sub-activity archive target.
 * @param {*} year
 * @param {ArchiveActivity} activity
 * @param {ArchiveSubActivity} subActivity
 * @return {string}
 */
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
 * @param {{subActivities?: ArchiveSubActivity[]}} config
 * @param {*} year
 * @param {ArchiveActivity} activity
 * @param {ArchiveSubActivity} subActivity
 * @return {boolean}
 */
function assertArchiveContextMappingInvariant_(config, year, activity, subActivity) {
  const activityId = String(activity && activity.activity_id || '');
  const subActivityId = String(subActivity && subActivity.sub_activity_id || '');
  const spreadsheetId = cleanId_(activity && activity.spreadsheet_file_id || '');
  const rawTargetSheetName = String(subActivity && subActivity.target_sheet_name || '').trim();
  const targetSheetName = rawTargetSheetName ? normalizeSheetName_(rawTargetSheetName) : '';
  const folderId = cleanId_(subActivity && subActivity.folder_id || '');

  if (!spreadsheetId) throw new Error('Konfigurasi arsip tidak valid: spreadsheet_file_id kegiatan belum diisi.');
  if (!targetSheetName) throw new Error('Konfigurasi arsip tidak valid: target_sheet_name sub-kegiatan belum diisi.');
  if (!folderId) throw new Error('Konfigurasi arsip tidak valid: folder_id sub-kegiatan belum diisi.');

  const configuredSubSpreadsheetId = cleanId_(subActivity && subActivity.spreadsheet_file_id || '');
  if (configuredSubSpreadsheetId && configuredSubSpreadsheetId !== spreadsheetId) {
    throw new Error('Konfigurasi arsip tidak valid: spreadsheet_file_id sub-kegiatan berbeda dari mapping kegiatan.');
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
      throw new Error('Konfigurasi arsip ambigu: folder Drive dipakai oleh lebih dari satu sub-kegiatan aktif.');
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

/**
 * Check whether metadata represents a persisted archive detail row.
 * @param {ArchiveMetadata} metadata
 * @return {boolean}
 */
function isPersistedArchiveDetailRow_(metadata) {
  return !!String(metadata && (metadata.uraian_informasi_item || metadata.lokasi_simpan) || '').trim();
}

/**
 * Nomor urut sub-kegiatan disimpan di sort_order.
 * no_folder pada config adalah nomor folder tingkat kegiatan, bukan kolom
 * "No Folder" per baris pada sheet Rekap.
 * @param {ArchiveSubActivity} subActivity
 * @param {ArchiveActivity} [activity]
 * @return {string}
 */
function resolveSubActivityArchiveNumber_(subActivity, activity) {
  const sortOrder = String(subActivity && subActivity.sort_order || '').trim();
  if (sortOrder) return sortOrder;
  return String(activity && activity.folder_no || '').trim();
}

/**
 * Comparator sorting sub-activities by archive number.
 * @param {ArchiveSubActivity} a
 * @param {ArchiveSubActivity} b
 * @return {number}
 */
function compareSubActivitiesByArchiveNumber_(a, b) {
  const archiveCompare = resolveSubActivityArchiveNumber_(a).localeCompare(
    resolveSubActivityArchiveNumber_(b),
    'id',
    { numeric: true, sensitivity: 'base' }
  );
  return archiveCompare || Number(a && a.sort_order || 0) - Number(b && b.sort_order || 0);
}

/**
 * Convert Roman numeral string to integer, or null if invalid.
 * @param {string} value
 * @return {number|null}
 */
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

/**
 * Extract numeric ordinal from sub-activity name (e.g. "Angkatan III").
 * @param {string} value
 * @return {number|null}
 */
function extractSubActivityOrdinal_(value) {
  const text = String(value || '').trim();
  if (!text) return null;
  const match = text.match(/(?:angkatan|(?:^|\s)ak)\s*[-.]?\s*(\d+|[IVXLCDM]+)\b/i) ||
    text.match(/^\s*(\d+|[IVXLCDM]+)\s*[.)-]?\s+/i);
  if (!match) return null;
  if (/^\d+$/.test(match[1])) return Number(match[1]);
  return romanNumeralToInt_(match[1]);
}

/**
 * Infer local ordering rank for a sub-activity within its activity.
 * @param {ArchiveSubActivity} subActivity
 * @param {ArchiveActivity} [activity]
 * @return {number}
 */
function inferSubActivityLocalOrder_(subActivity, activity) {
  const explicit = Number(subActivity && subActivity.local_sort_order);
  if (explicit > 0) return explicit;
  const existingGlobal = Number(subActivity && subActivity.sort_order);
  if (existingGlobal > 0) return existingGlobal;
  const observed = Number(subActivity && subActivity._observed_archive_number);
  if (observed > 0) return observed;
  return Number.MAX_SAFE_INTEGER;
}

/**
 * Comparator sorting sub-activities by local order and name.
 * @param {ArchiveSubActivity} a
 * @param {ArchiveSubActivity} b
 * @param {ArchiveActivity} [activity]
 * @return {number}
 */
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
 * @param {ArchiveActivity[]} activities
 * @param {ArchiveSubActivity[]} subActivities
 * @return {ArchiveNumberPlan}
 */
function buildGlobalArchiveNumberPlan_(activities, subActivities) {
  const activeActivities = (activities || []).filter(function (activity) {
    return activity && (activity.is_active === undefined || isTrue_(activity.is_active));
  }).slice().sort(function (a, b) {
    return Number(a.sort_order || 0) - Number(b.sort_order || 0) ||
      String(a.activity_id || '').localeCompare(String(b.activity_id || ''));
  });
  /** @type {Record<string, ArchiveActivity>} */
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
