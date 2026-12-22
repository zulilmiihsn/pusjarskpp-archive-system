'use strict';

/**
 * Build leaf sub-activity folder entries under an activity target folder.
 * @param {GoogleAppsScript.Drive.Folder} root
 * @param {GoogleAppsScript.Drive.Folder} naskahDinas
 * @param {GoogleAppsScript.Drive.Folder} persuratan
 * @param {GoogleAppsScript.Drive.Folder} tahunFolder
 * @param {GoogleAppsScript.Drive.Folder} targetFolder
 * @param {ArchiveActivity} activity
 * @return {WorkspaceEntry[]}
 */
function wsBuildSubActivityEntries_(root, naskahDinas, persuratan, tahunFolder, targetFolder, activity) {
  const rootParts = [naskahDinas.getName(), persuratan.getName(), tahunFolder.getName(), targetFolder.getName()];
  return wsBuildLeafSubActivityEntries_(root.getName(), rootParts, targetFolder, activity);
}

/**
 * Recursively traverse child folders and return only leaf folders as sub-activity entries.
 * @param {string} rootName
 * @param {string[]} rootParts
 * @param {GoogleAppsScript.Drive.Folder} targetFolder
 * @param {ArchiveActivity} activity
 * @return {WorkspaceEntry[]}
 */
function wsBuildLeafSubActivityEntries_(rootName, rootParts, targetFolder, activity) {
  const entries = [];
  const baseParts = rootParts || [];

  function findGroupName_(ancestors) {
    if (wsActivityId_(activity) === 'latsar_cpns') {
      for (let i = ancestors.length - 1; i >= 0; i--) {
        const name = ancestors[i].getName();
        if (wsLatsarRegion_(name)) return name;
      }
      return '';
    }
    if (wsActivityId_(activity) !== 'kepemimpinan') return '';
    for (let i = 0; i < ancestors.length; i++) {
      if (wsLeadershipGroupKey_(ancestors[i].getName())) return ancestors[i].getName();
    }
    return '';
  }

  function visit_(folder, ancestors) {
    const childFolders = wsListChildFolders_(folder);
    if (childFolders.length > 0) {
      childFolders.forEach(function (childFolder) {
        visit_(childFolder, ancestors.concat(folder));
      });
      return;
    }

    addLeaf_(folder, ancestors);
  }

  function addLeaf_(folder, ancestors) {
    const ancestorNames = ancestors.map(function (ancestor) { return ancestor.getName(); });
    const relativeParts = ancestorNames.concat(folder.getName());
    const parentFolder = ancestors.length ? ancestors[ancestors.length - 1] : null;
    entries.push({
      folder: folder,
      groupName: findGroupName_(ancestors),
      subActivityId: slug_(relativeParts.join('_')),
      folderPath: wsBuildPath_(rootName, baseParts.concat(relativeParts)),
      parentFolderId: parentFolder ? parentFolder.getId() : '',
      parentFolderName: parentFolder ? parentFolder.getName() : '',
      parentFolderPath: parentFolder ? wsBuildPath_(rootName, baseParts.concat(ancestorNames)) : ''
    });
  }

  wsListChildFolders_(targetFolder).forEach(function (folder) {
    visit_(folder, []);
  });

  return entries;
}

/**
 * Build lookup map of existing sub-activities in config spreadsheet for a year.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {number|string} year
 * @return {Record<string, ArchiveSubActivity>}
 */
function wsExistingSubActivityMap_(ss, year) {
  /** @type {Record<string, ArchiveSubActivity>} */
  const map = {};
  if (!ss || !ss.getSheetByName(CONFIG_SHEETS.SUB_ACTIVITIES)) return map;
  readSheetObjects_(ss, CONFIG_SHEETS.SUB_ACTIVITIES)
    .filter(function (row) { return Number(row.year) === Number(year); })
    .forEach(function (row) {
      if (row.activity_id && row.sub_activity_id) {
        map[row.activity_id + '|' + row.sub_activity_id] = row;
      }
    });
  return map;
}

/**
 * Suggest formal archive name for a sub-activity folder based on activity rules.
 * @param {ArchiveActivity} activity
 * @param {string} folderName
 * @return {string}
 */
function wsSuggestFormalArchiveName_(activity, folderName) {
  const name = wsStripLeadingIndex_(folderName);
  const activityId = wsActivityId_(activity);
  if (activityId === 'latsar_cpns') {
    return name
      .replace(/^Latsar\s+CPNS\b/i, 'Pelatihan Dasar CPNS')
      .replace(/^Latsar\b/i, 'Pelatihan Dasar CPNS')
      .trim();
  }
  if (activityId === 'kepemimpinan') {
    if (/^PKN\b/i.test(name)) return name.replace(/^PKN\b/i, 'Pelatihan Kepemimpinan Nasional').trim();
    if (/^PKA\b/i.test(name)) return name.replace(/^PKA\b/i, 'Pelatihan Kepemimpinan Administrator').trim();
    if (/^PKP\b/i.test(name)) return name.replace(/^PKP\b/i, 'Pelatihan Kepemimpinan Pengawas').trim();
  }
  return name || folderName;
}

/**
 * Suggest detail sheet tab name, preferring an existing matching sheet if present.
 * @param {ArchiveActivity} activity
 * @param {string} folderName
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet
 * @param {string} [groupName] Regional group for a nested Latsar folder.
 * @return {string}
 */
function wsSuggestDetailSheetName_(activity, folderName, spreadsheet, groupName) {
  const candidate = wsPreferredDetailSheetCandidate_(activity, folderName, groupName);
  const existing = wsFindMatchingSheetName_(spreadsheet, folderName, candidate);
  return existing || candidate || wsStripLeadingIndex_(folderName) || folderName;
}

function wsLatsarRegion_(name) {
  if (/\bbengkayang\b/i.test(name)) return 'Bengkayang';
  if (/\b(?:kutim|kutai[\s-]*timur)\b/i.test(name)) return 'Kutim';
  return '';
}

function wsLatsarSheetName_(name, groupName) {
  const text = wsNormalizeMappingText_(name);
  const region = wsLatsarRegion_(text) || wsLatsarRegion_(groupName);
  const ordinal = text.match(/\bak\s*(\d+|[ivxlcdm]+)\b/) ||
    text.match(/(?:^|\b(?:kutim|kutai timur|bengkayang) )(\d+|[ivxlcdm]+)$/);
  if (!ordinal && !region) return '';
  return 'Latsar' + (region ? ' ' + region : '') + (ordinal ? ' Ak ' + ordinal[1].toUpperCase() : '');
}

/**
 * Generate preferred candidate sheet tab name from folder name and activity type.
 * @param {ArchiveActivity} activity
 * @param {string} folderName
 * @param {string} [groupName] Regional group for a nested Latsar folder.
 * @return {string}
 */
function wsPreferredDetailSheetCandidate_(activity, folderName, groupName) {
  const name = wsStripLeadingIndex_(folderName);
  const activityId = wsActivityId_(activity);
  if (activityId === 'latsar_cpns') {
    return wsLatsarSheetName_(name, groupName) || name;
  }
  if (activityId === 'kepemimpinan') {
    return name.replace(/\s*Tahun\s+20\d{2}\b/i, '').trim();
  }
  return name;
}

/**
 * Search workbook sheets for an existing non-rekap sheet matching folder or candidate name.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet
 * @param {string} folderName
 * @param {string} candidate
 * @return {string}
 */
function wsFindMatchingSheetName_(spreadsheet, folderName, candidate) {
  if (!spreadsheet || !spreadsheet.getSheets) return '';
  const normalizedFolder = wsNormalizeMappingText_(folderName);
  const normalizedCandidate = wsNormalizeMappingText_(candidate);
  const rekapName = wsNormalizeMappingText_(REKAP_SHEET_NAME);
  const sheets = spreadsheet.getSheets();
  const latsar = /^latsar (?:ak |kutim\b|bengkayang\b)/.test(normalizedCandidate);
  let alternative = '';
  for (let i = 0; i < sheets.length; i++) {
    const sheetName = sheets[i].getName();
    const normalizedSheet = wsNormalizeMappingText_(sheetName);
    if (!normalizedSheet || normalizedSheet === rekapName) continue;
    if (normalizedCandidate && normalizedSheet === normalizedCandidate) return sheetName;
    if (latsar) {
      // A leaf named Angkatan I may belong to a regional group. Never match it by leaf alone.
      const label = wsNormalizeMappingText_(wsStripLeadingIndex_(sheetName));
      if (!/^(?:latsar )?(?:(?:kutim|kutai timur|bengkayang) )?(?:ak )?(?:\d+|[ivxlcdm]+)$/.test(label)) continue;
      const alias = wsLatsarSheetName_(label);
      if (alias && wsLatsarRegion_(alias) === wsLatsarRegion_(candidate) &&
          extractSubActivityOrdinal_(alias) === extractSubActivityOrdinal_(candidate)) {
        alternative = sheetName;
      }
    } else if (normalizedFolder && normalizedSheet === normalizedFolder) {
      return sheetName;
    } else if (normalizedCandidate && (normalizedSheet.indexOf(normalizedCandidate) >= 0 || normalizedCandidate.indexOf(normalizedSheet) >= 0)) {
      if (!alternative) alternative = sheetName;
    }
  }
  return alternative;
}

/**
 * Infer sub-activity mapping status ('AUTO_MATCHED' or 'PERLU_REVIEW').
 * @param {string} folderName
 * @param {string} formalArchiveName
 * @param {string} targetSheetName
 * @return {string}
 */
function wsInferMappingStatus_(folderName, formalArchiveName, targetSheetName) {
  const folderNorm = wsNormalizeMappingText_(folderName);
  const formalNorm = wsNormalizeMappingText_(formalArchiveName);
  const sheetNorm = wsNormalizeMappingText_(targetSheetName);
  if (!formalNorm || !sheetNorm) return 'PERLU_REVIEW';
  if (formalNorm === folderNorm || sheetNorm === folderNorm) return 'PERLU_REVIEW';
  return 'AUTO_MATCHED';
}

/**
 * Strip leading numeric index prefix (e.g. "01. ") from a folder name.
 * @param {string} value
 * @return {string}
 */
function wsStripLeadingIndex_(value) {
  return String(value || '').trim().replace(/^\d+\s*[\.\-\)]\s*/, '').trim();
}

/**
 * Normalize text for fuzzy sheet/folder mapping comparison.
 * @param {string} value
 * @return {string}
 */
function wsNormalizeMappingText_(value) {
  return String(value || '')
    .toLowerCase()
    .replace(/\btahun\s+20\d{2}\b/g, '')
    .replace(/\bcpns\b/g, '')
    .replace(/\bpelatihan\s+dasar\b/g, 'latsar')
    .replace(/\bangkatan\b/g, 'ak')
    .replace(/[^a-z0-9ivxlcdm]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Return canonical activity ID string from activity object.
 * @param {ArchiveActivity} activity
 * @return {string}
 */
function wsActivityId_(activity) {
  return String(activity.id || activity.activity_id || '');
}

/**
 * Detect leadership training group key ('pkn', 'pka', or 'pkp') from text.
 * @param {string} value
 * @return {string}
 */
function wsLeadershipGroupKey_(value) {
  const normalized = wsNormalize_(value);
  if (/\bpkn\b/.test(normalized)) return 'pkn';
  if (/\bpka\b/.test(normalized)) return 'pka';
  if (/\bpkp\b/.test(normalized)) return 'pkp';
  return '';
}

/**
 * Expand year placeholder in activity default sub-activity names.
 * @param {ArchiveActivity} activity
 * @param {number|string} year
 * @return {string[]}
 */
function wsDefaultSubActivityNames_(activity, year) {
  return (activity.defaultSubActivities || []).map(function (name) {
    return String(name).replace(/\{year\}/g, String(year || DEFAULT_YEAR));
  });
}
