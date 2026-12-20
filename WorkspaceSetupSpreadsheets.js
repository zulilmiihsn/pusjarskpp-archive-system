'use strict';

/**
 * Retrieve or create the central workspace configuration spreadsheet inside folder.
 * @param {GoogleAppsScript.Drive.Folder} folder
 * @return {GoogleAppsScript.Spreadsheet.Spreadsheet}
 */
function wsGetOrCreateConfigSpreadsheet_(folder) {
  const existing = wsGetFileByNameAndMime_(folder, WORKSPACE_CONFIG.configSpreadsheetName, MimeType.GOOGLE_SHEETS);
  if (existing) return openSpreadsheetById_(existing.getId());
  const ss = SpreadsheetApp.create(WORKSPACE_CONFIG.configSpreadsheetName);
  wsMoveFileToFolder_(ss.getId(), folder);
  return ss;
}

/**
 * Ensure an archive spreadsheet exists for the given laci folder and year.
 * @param {GoogleAppsScript.Drive.Folder} laciFolder
 * @param {ArchiveActivity} activity
 * @param {number|string} year
 * @param {Array<object>} report
 * @return {GoogleAppsScript.Spreadsheet.Spreadsheet}
 */
function wsEnsureArchiveSpreadsheet_(laciFolder, activity, year, report) {
  const laciNo = activity.laciNo || activity.laci_no || '';
  const spreadsheetName = 'Daftar Isi Berkas Arsip Laci No.' + laciNo + ' Th. ' + year + ' - Production';
  const companion = wsGetFileByNameAndMime_(laciFolder, spreadsheetName, MimeType.GOOGLE_SHEETS);
  if (companion) {
    return openSpreadsheetById_(companion.getId());
  }

  const native = wsFindFirstArchiveSheet_(laciFolder);
  if (native) {
    return openSpreadsheetById_(native.getId());
  }

  const office = wsFindFirstOfficeSpreadsheet_(laciFolder);
  if (office) {
    const converted = wsTryConvertOfficeSpreadsheet_(office, spreadsheetName, laciFolder);
    if (converted) {
      return converted;
    }
  }

  const ss = SpreadsheetApp.create(spreadsheetName);
  wsMoveFileToFolder_(ss.getId(), laciFolder);
  wsPrepareArchiveWorkbook_(ss, activity);
  wsPushReport_(report, 'created', 'Spreadsheet arsip dibuat: ' + spreadsheetName);
  return ss;
}

/**
 * No-op placeholder for per-spreadsheet rekap onEdit triggers.
 * Kept disabled due to the 20-trigger Apps Script project limit.
 * @param {string} spreadsheetId
 */
function wsInstallRekapTriggerIfMissing_(spreadsheetId) {
  // DINONAKTIFKAN: Google Apps Script memiliki batas maksimal 20 installable trigger per user per script.
  // Karena jumlah sub-kegiatan bisa lebih dari 20, memasang onEdit trigger pada setiap spreadsheet
  // akan menyebabkan error "This script has too many triggers" dan menyebabkan inisialisasi crash (INTERNAL ERROR).
  // Sinkronisasi Kode Klasifikasi 2 arah dari Spreadsheet ke App dihentikan. Gunakan antarmuka App untuk mengubah kode.
}

/**
 * Delete legacy onRekapSheetEdit installable triggers from the script project.
 */
function cleanupOldRekapTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'onRekapSheetEdit') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
}

/**
 * Delete legacy processOcrQueue installable triggers from the script project.
 */
function cleanupOcrTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  let deleted = 0;
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'processOcrQueue') {
      ScriptApp.deleteTrigger(triggers[i]);
      deleted++;
    }
  }
  console.log('Deleted ' + deleted + ' old processOcrQueue triggers.');
}

/**
 * Walk existing activity/sub-activity spreadsheets and invoke trigger setup hook.
 */
function installTriggersForExistingSpreadsheets() {
  const year = ConfigService.getSettings().currentYear || new Date().getFullYear();
  const activities = ConfigRepository.getActivities(year);
  activities.forEach(function (act) {
    if (act.spreadsheet_file_id) {
      wsInstallRekapTriggerIfMissing_(act.spreadsheet_file_id);
    }
    const subActivities = ConfigRepository.getSubActivities(year, act.activity_id);
    subActivities.forEach(function (sub) {
      if (sub.spreadsheet_file_id && sub.spreadsheet_file_id !== act.spreadsheet_file_id) {
        wsInstallRekapTriggerIfMissing_(sub.spreadsheet_file_id);
      }
    });
  });
}

/**
 * Resolve default and per-group spreadsheets for an activity during workspace setup.
 * @param {GoogleAppsScript.Drive.Folder} laciFolder
 * @param {ArchiveActivity} activity
 * @param {number|string} year
 * @param {Array<object>} report
 * @return {WorkspaceSpreadsheetContext}
 */
function wsResolveActivitySpreadsheetContext_(laciFolder, activity, year, report) {
  const context = {
    defaultSpreadsheet: null,
    byGroup: {}
  };

  if (activity.spreadsheetBySubActivity) {
    const groups = activity.spreadsheetGroups || ['PKN', 'PKA', 'PKP'];
    groups.forEach(function (groupName) {
      const groupFolder = wsFindOrCreateChildFolder_(laciFolder, [groupName], groupName, report);
      const groupSpreadsheet = wsEnsureArchiveSpreadsheet_(groupFolder, activity, year, report);
      const groupKey = wsLeadershipGroupKey_(groupName);
      if (groupKey) context.byGroup[groupKey] = groupSpreadsheet;
      if (!context.defaultSpreadsheet) context.defaultSpreadsheet = groupSpreadsheet;
    });
  }

  if (!context.defaultSpreadsheet) {
    context.defaultSpreadsheet = wsEnsureArchiveSpreadsheet_(laciFolder, activity, year, report);
  }

  return context;
}

/**
 * Pick the matching spreadsheet from an activity context for a sub-activity name.
 * @param {WorkspaceSpreadsheetContext} context
 * @param {ArchiveActivity} activity
 * @param {string} subActivityName
 * @return {GoogleAppsScript.Spreadsheet.Spreadsheet|null}
 */
function wsPickSpreadsheetForSubActivity_(context, activity, subActivityName) {
  if (!context) return null;
  const groupKey = wsActivityId_(activity) === 'kepemimpinan'
    ? wsLeadershipGroupKey_(subActivityName)
    : '';
  if (groupKey && context.byGroup && context.byGroup[groupKey]) return context.byGroup[groupKey];
  return context.defaultSpreadsheet || null;
}

/**
 * Resolve the target spreadsheet for a single sub-activity on demand.
 * @param {ArchiveActivity} activity
 * @param {string} subActivityName
 * @param {number|string} year
 * @param {Array<object>} report
 * @param {string} [parentGroupName]
 * @return {GoogleAppsScript.Spreadsheet.Spreadsheet|null}
 */
function wsResolveSpreadsheetForSubActivity_(activity, subActivityName, year, report, parentGroupName) {
  if (!activity || !activity.laci_folder_id) return null;
  const laciFolder = DriveApp.getFolderById(activity.laci_folder_id);
  if (!activity.spreadsheetBySubActivity) {
    return wsEnsureArchiveSpreadsheet_(laciFolder, activity, year || DEFAULT_YEAR, report);
  }

  const groupKey = wsLeadershipGroupKey_(parentGroupName) || wsLeadershipGroupKey_(subActivityName);
  if (!groupKey) return wsEnsureArchiveSpreadsheet_(laciFolder, activity, year || DEFAULT_YEAR, report);

  const groupFolderName = groupKey.toUpperCase();
  const groupFolder = wsFindOrCreateChildFolder_(laciFolder, [groupFolderName], groupFolderName, report);
  return wsEnsureArchiveSpreadsheet_(groupFolder, activity, year || DEFAULT_YEAR, report);
}

/**
 * Convert an Office Excel file in Drive into a native Google Spreadsheet.
 * @param {GoogleAppsScript.Drive.File} file
 * @param {string} targetName
 * @param {GoogleAppsScript.Drive.Folder} folder
 * @return {GoogleAppsScript.Spreadsheet.Spreadsheet|null}
 */
function wsTryConvertOfficeSpreadsheet_(file, targetName, folder) {
  try {
    const resource = {
      name: targetName,
      mimeType: MimeType.GOOGLE_SHEETS,
      parents: [folder.getId()]
    };
    const copied = Drive.Files.copy(resource, file.getId(), { supportsAllDrives: true });
    return openSpreadsheetById_(copied.id);
  } catch (error) {
    console.error('Office spreadsheet conversion failed; blank companion will be created. ' + error.message);
    return null;
  }
}

/**
 * Format newly created archive workbook and hide built-in template tabs.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {ArchiveActivity} activity
 */
function wsPrepareArchiveWorkbook_(ss, activity) {
  const first = ss.getSheets()[0];
  first.setName(activity.hasRekapSheet ? 'Daftar Berkas Arsip Aktip' : 'Daftar Isi Berkas Arsip Aktip');
  if (activity.hasRekapSheet) {
    wsFormatRekapSheet_(first);
  } else {
    wsFormatDetailSheet_(first);
  }

  // Sembunyikan sheet template bawaan agar tidak mengganggu
  ['Template Detail Item', 'Template Detail Kegiatan', 'Template Kegiatan'].forEach(function (name) {
    const tSheet = ss.getSheetByName(name);
    if (tSheet) tSheet.hideSheet();
  });
}
