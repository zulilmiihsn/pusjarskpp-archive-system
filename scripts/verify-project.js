'use strict';

const fs = require('fs');
const path = require('path');
const { verifyArchitecture } = require('./verify-architecture');

const root = path.resolve(__dirname, '..');

function read(file) {
  return fs.readFileSync(path.join(root, file), 'utf8');
}

function readMatching(predicate) {
  return fs.readdirSync(root)
    .filter(predicate)
    .sort()
    .map(read)
    .join('\n');
}

function assert(condition, message) {
  if (!condition) throw new Error(message);
}

const codeBundle = readMatching((f) => /^Code.*\.js$/.test(f));
const pureBundle = readMatching((f) => /^Pure.*\.js$/.test(f));
const authBundle = readMatching((f) => /^Auth.*\.js$/.test(f));
const securityBundle = readMatching((f) => /^Security.*\.js$/.test(f) && !f.endsWith('Tests.js'));
const metadataBundle = readMatching((f) => /^Metadata.*\.js$/.test(f));
const parseBundle = readMatching((f) => /^ParseEngine.*\.js$/.test(f));
const archiveBundle = readMatching((f) => /^Archive.*\.js$/.test(f));
const subActivityBundle = readMatching((f) => /^SubActivity.*\.js$/.test(f));
const spreadsheetBundle = readMatching((f) => /^Spreadsheet.*\.js$/.test(f));
const sheetHelpersBundle = readMatching((f) => /^Sheet.*Helpers\.js$/.test(f));
const spreadsheetService = spreadsheetBundle + '\n' + sheetHelpersBundle;
const workspaceSetup = readMatching((f) => /^WorkspaceSetup.*\.js$/.test(f));
const driveService = readMatching((f) => /^Drive.*\.js$/.test(f) && !f.endsWith('Tests.js'));
const configConstants = read('ConfigConstants.js');
const configHelpers = read('ConfigHelpers.js');
const configRepo = read('ConfigRepository.js') + '\n' + readMatching((f) => /^Config.*Repo\.js$/.test(f));
const config = configConstants + '\n' + configHelpers + '\n' + configRepo + '\n' + read('ConfigService.js');

const appController = [
  read('WorkspaceController.js'), read('DriveController.js'), read('TemplateController.js'),
  read('AccountController.js'), securityBundle, archiveBundle, subActivityBundle,
  read('SettingsController.js'), pureBundle
].join('\n');

const appsscript = JSON.parse(read('appsscript.json'));
const client = readMatching((f) => /^Client.*\.html$/.test(f) && !f.startsWith('ClientAssets'));
const clientApi = read('ClientApi.html');
const clientRouter = read('ClientRouter.html') + '\n' + read('ClientRouteState.html') + '\n' + read('ClientNavigation.html');
const clientLogin = readMatching((f) => /^ClientLogin.*\.html$/.test(f));
const clientSettings = readMatching((f) => /^ClientSettings.*\.html$/.test(f));
const clientProcess = readMatching((f) => /^ClientProcess.*\.html$/.test(f));
const clientArchiveFolder = readMatching((f) => /^ClientArchiveFolder.*\.html$/.test(f));
const clientEditSub = readMatching((f) => /^ClientEditSubActivity.*\.html$/.test(f));
const clientActivityDetail = readMatching((f) => /^ClientActivityDetail.*\.html$/.test(f));
const clientDocumentProcess = readMatching((f) => /^ClientDocumentProcess.*\.html$/.test(f));
const clientTemplates = readMatching((f) => /^ClientTemplates.*\.html$/.test(f));
const stylesAll = readMatching((f) => /^Styles.*\.html$/.test(f));
const indexAll = read('Index.html') + '\n' + read('IndexSidebar.html');
const readme = read('README.md');

// Parse every Client*.html script block cleanly
fs.readdirSync(root)
  .filter((f) => /^Client.*\.html$/.test(f) && !f.startsWith('ClientAssets'))
  .sort()
  .forEach((file) => {
    const html = read(file);
    for (const match of html.matchAll(/<script\b[^>]*>([\s\S]*?)<\/script>/gi)) {
      new Function(match[1]);
    }
  });

assert(workspaceSetup.includes("sheet.getRange('B2:N2').merge().setValue('Daftar Isi Berkas Arsip Aktip')"), 'Workspace detail template must use the B:N official detail layout.');
assert(!workspaceSetup.includes("sheet.getRange('C1:P1')"), 'Workspace detail template must not start at C:P.');
assert(configConstants.includes('DETAIL_NOTE_FALLBACK_ROW = 34'), 'Detail notes must start below the official 24-row table.');
assert(spreadsheetService.includes('function getDetailStartColumn_'), 'Spreadsheet writes must detect the detail start column.');
assert(configConstants.includes('DETAIL_FALLBACK_START_COL = 2'), 'Spreadsheet detail fallback column must be B.');
assert(!workspaceSetup.includes('hasRekapSheet: false'), 'Every laci workbook must include a rekap sheet.');
assert(workspaceSetup.includes("'error_message', 'metadata_json'"), 'Workspace setup must create archive_log with metadata_json.');
assert(/wsEnsureRestrictedSharing_\(daftarArsip, report\)[\s\S]*wsEnsureRestrictedSharing_\(naskahDinas, report\)/.test(workspaceSetup), 'Both archive branches must receive restricted access.');
assert(!/wsEnsureRestrictedSharing_\(systemFolder, report\)/.test(workspaceSetup), 'System/config folder must not be force restricted.');
assert(/deleteArchive: function \(payload\) \{[\s\S]*?requireArchiveDeletionRole_\(payload\)/.test(appController), 'Archive deletion must allow authenticated portal workers through the dedicated role guard.');
assert(/trashArchiveFile: function \(payload\) \{[\s\S]*?requireArchiveDeletionRole_\(payload\)/.test(appController), 'Archive item deletion must use the worker/admin role guard.');

const initWorkspaceBody = read('WorkspaceController.js').match(/initializeWorkspace: function \(payload\) \{([\s\S]*?)\n {2}\},/);
assert(!!initWorkspaceBody && /requireAdminIfWorkspaceSecured_\(payload\)/.test(initWorkspaceBody[1]) && !/requireAdmin_\(payload\)/.test(initWorkspaceBody[1]), 'First workspace initialization must not require an existing admin session.');
assert(securityBundle.includes('function requireAdminIfWorkspaceSecured_') && securityBundle.includes('hasActiveAdminAccount_'), 'Workspace auth guard must allow first-run or half-initialized recovery before an admin exists.');
assert(read('SettingsWorkspaceService.js').includes('const adminResult = AuthService.saveDefaultAdmin();'), 'Workspace initialization must create the default admin through the internal auth service.');
assert(!read('SettingsWorkspaceService.js').includes('AccountController.saveDefaultAdmin()'), 'Workspace initialization must not call the admin-protected saveDefaultAdmin endpoint.');

assert(appController.includes('LockService.getScriptLock()'), 'Archive finalization must use LockService.');
assert(appController.includes('SpreadsheetService.getNextItemNumber(activity, subActivity)'), 'Finalization must allocate item numbers inside the locked path.');
assert(appController.includes('STATUS.FAILED'), 'Finalization must write failed archive logs.');
assert(codeBundle.includes('function adoptExistingArchives'), 'Existing archive adoption must be exposed to Apps Script clients.');
assert(codeBundle.includes('function previewExistingArchives'), 'Existing archive adoption must support a preview endpoint.');
assert(appController.includes('adoptExistingArchives: function'), 'Existing archive adoption must have an application controller endpoint.');
assert(appController.includes('payload.dryRun'), 'Existing archive preview must avoid version bumping.');
assert(appController.includes('SpreadsheetService.listExistingArchiveRows'), 'Existing archive adoption must read filled detail rows.');
assert(configRepo.includes('getArchiveLogKeyMap'), 'Existing archive adoption must deduplicate previously imported rows.');
assert(spreadsheetService.includes('listExistingArchiveRows'), 'Spreadsheet service must expose a read-only existing row scan.');
assert(clientSettings.includes('preview-existing-archives'), 'Settings UI must expose the existing data preview action.');
assert(clientSettings.includes('Konfirmasi Adapt'), 'Settings UI must require confirmation before importing existing data.');

assert(driveService.includes('function getUniqueFileName_'), 'Drive copy must protect against duplicate final names.');
assert(appController.includes('trashSubActivityFolder'), 'There must be an explicit action for moving a Drive folder to Bin.');
assert(appController.includes('setTrashed(true)'), 'The explicit Bin action must move the Drive folder to Bin.');
assert(appController.includes('SUB_ACTIVITY_INACTIVE_REASON.MANUAL'), 'Manual deactivation must be tracked separately.');
assert(appController.includes('SUB_ACTIVITY_INACTIVE_REASON.DRIVE_TRASHED'), 'Drive Bin deactivation must be tracked separately.');
assert(appController.includes('inactiveReason === SUB_ACTIVITY_INACTIVE_REASON.DRIVE_MISSING'), 'Drive restore sync must only reactivate Drive-origin deactivations.');
assert(appController.includes('ensureArchiveMaintenanceTrigger'), 'Workspace setup must install the archive maintenance trigger.');
assert(appController.includes('cleanupTrashedSubActivities'), 'There must be a cleanup handler for trashed sub-activity config rows.');
assert(appController.includes('getInactiveSubActivities'), 'There must be an inactive sub-activity endpoint.');
assert(appController.includes('restoreSubActivity'), 'There must be a restore sub-activity endpoint.');
assert(appController.includes('purgeSubActivity'), 'There must be a purge sub-activity endpoint.');
assert(appController.includes('getAdminAuditLogs'), 'There must be an admin audit log endpoint.');
assert(!config.includes('deleteSubActivityRows'), 'Hard-delete config helper must not be present.');
assert(!workspaceSetup.includes('deleteSheet('), 'Workspace setup must not delete unknown config sheets.');
assert(config.includes('deactivateSubActivity'), 'Config must support soft-deactivating sub-activities.');
assert(config.includes('inactive_reason') && config.includes('inactive_at'), 'Sub-activity config must track inactive reason and timestamp.');
assert(config.includes('purgeInactiveSubActivities'), 'Config must support retention cleanup for inactive rows.');
assert(config.includes('ADMIN_AUDIT_LOG'), 'Config must define an admin audit log sheet.');
assert(config.includes('readRecentSheetObjects_'), 'History reads must be bounded for Apps Script performance.');
assert(config.includes("'category_id', 'name', 'color', 'sort_order', 'created_at', 'updated_at'"), 'Template category config must persist colors.');
assert(read('SettingsTemplateService.js').includes('normalizeHexColor_(meta.color'), 'Template data must merge stored category colors.');
assert(read('SettingsTemplateService.js').includes('ConfigRepository.setTemplateCategory'), 'Template category assignment must persist to config.');

assert(spreadsheetBundle.includes('updateRekapSubActivityIdentity'), 'Sub-activity mapping changes must update the rekap identity row.');
assert(spreadsheetBundle.includes('reconcileGlobalArchiveNumbers'), 'Sync Drive must reconcile one global archive sequence across the year.');
assert(spreadsheetBundle.includes('const existingRow = findRekapRowForSubActivity_'), 'Rekap row creation must be idempotent.');
assert(spreadsheetBundle.includes('findPossibleRekapRowsFromLookup_') && spreadsheetBundle.includes('SpreadsheetService.updateRekapSummary(activity, sub, {})'), 'Sync Drive must safely recreate truly missing rekap rows and calculate them from detail sheets.');
assert(sheetHelpersBundle.includes('PORTAL_ARSIP_ROW_ID|'), 'Rekap rows must carry a stable sub-activity identity marker.');
assert(sheetHelpersBundle.includes('findRekapRowForSubActivityFromLookup_'), 'Rekap lookup must validate stale row hints against stable identity.');
assert(!sheetHelpersBundle.includes('uraian.indexOf(targetName)') && !sheetHelpersBundle.includes('targetName.indexOf(uraian)'), 'Rekap identity must never use fuzzy substring matching.');
assert(!sheetHelpersBundle.includes('getDocumentProperties()') && !sheetHelpersBundle.includes("setFormula('=1/2')"), 'Formula separator detection must work in standalone web apps.');
assert(pureBundle.includes('buildGlobalArchiveNumberPlan_') && spreadsheetBundle.includes('planGlobalArchiveNumbers') && sheetHelpersBundle.includes('writeDetailArchiveNumber_'), 'Archive numbering must use one global plan and mirror it to rekap/detail sheets.');
assert(!pureBundle.includes('normalizeRekapArchiveSequence_') && !sheetHelpersBundle.includes('repairRekapArchiveSequence_'), 'Per-spreadsheet 1..N normalization must not return.');
assert(!spreadsheetBundle.includes('cascadeNomorBerkasShift'), 'Legacy per-activity numbering cascade must not return.');
assert(!sheetHelpersBundle.includes('locks.nomorBerkas !== false && expectedNumber'), 'Canonical Nomor Berkas repair must not be bypassed by manual metadata locks.');
assert(metadataBundle.includes('normalized.no_berkas = normalized.no_berkas || resolveSubActivityArchiveNumber_'), 'Existing detail Nomor Berkas must not be overwritten by a config fallback.');
assert(spreadsheetBundle.includes('REKAP_SUMMARY_COLUMNS.nomorBerkas') && spreadsheetBundle.includes('REKAP_SUMMARY_COLUMNS.noFolder'), 'Global archive number must be mirrored to both Rekap identity columns.');
assert(configRepo.includes('bulkUpdateSubActivityNumbering') && configRepo.includes('local_sort_order'), 'Global and local archive ordering must be persisted together in config.');
assert(subActivityBundle.includes('formalArchiveName') && subActivityBundle.includes('rekapRowNumber'), 'Sub-activity rename must accept mapping metadata.');
assert(clientArchiveFolder.includes("mode: 'edit-sub-activity'"), 'Mapped sub-activity folders must open the edit-sub-activity flow.');
assert(configRepo.includes('target_folder_id') && configRepo.includes('headers.map(function (header)'), 'Archive log writes must persist target folder fields by header name.');
assert(archiveBundle.includes('buildArchiveFileIndex_') && archiveBundle.includes('cur.depth + 1'), 'Existing archive adoption must search nested target folders.');
assert(subActivityBundle.includes('persistRekapRowNumber_') && subActivityBundle.includes('markRekapSubActivityInactive'), 'Sub-activity sync/deactivation must maintain rekap markers.');
assert(spreadsheetBundle.includes('clearRekapSubActivityInactiveMark'), 'Sub-activity restore must clear stale inactive rekap notes.');
assert(clientEditSub.includes('rename-sub-formal-name'), 'Add/edit sub-activity modal must expose optional formal rekap mapping.');
assert(clientEditSub.includes("api('addSubActivity'") && clientEditSub.includes("noFolder: (document.getElementById('rename-sub-no-folder')"), 'Add sub-activity submit must pass Nomor Folder into config.');
assert(read('ClientHistory.html').includes('Folder Tujuan'), 'History UI must show final target folder context.');
assert(spreadsheetService.includes("detailSummary.sumLembar ? detailSummary.sumLembar + ' lembar'") && spreadsheetService.includes('sumLembar += n') && spreadsheetService.includes('SUM('), 'Rekap Jumlah must sum detail jumlah (lembar).');
assert(!spreadsheetService.includes('detailSummary.filingCabinet'), 'Rekap location columns must strictly inherit top-down.');
assert(sheetHelpersBundle.includes('formatAccessSummary_') && sheetHelpersBundle.includes("return 'Terbuka'"), 'Rekap security access must use tier priority (Terbuka > Terbatas > Rahasia).');
assert(archiveBundle.includes('SpreadsheetService.updateRekapSummary(activity, subActivity, {})'), 'Existing-data adoption must refresh rekap summaries.');
assert(spreadsheetService.includes('getDetailMetadataDefaults') && codeBundle.includes('function getArchiveMetadataDefaults'), 'Archive form defaults must be exposed.');
assert(clientProcess.includes('ensureProcessRequiredFields_') && clientProcess.includes('applyArchiveMetadataDefaults_'), 'Archive form must always show and default location/access fields.');
assert(clientProcess.includes("key === 'lokasi_simpan'") && clientProcess.includes("' readonly'"), 'Archive form Lokasi Simpan must be read-only.');
assert(metadataBundle.includes('normalized.jumlah') && metadataBundle.includes('? metadata.jumlah : 1'), 'Archive metadata normalization must default Jumlah to 1.');
assert(clientEditSub.includes('rename-sub-no-filing-cabinet') && clientEditSub.includes('id="rename-sub-kurun-start"') && clientEditSub.includes('id="rename-sub-kurun-end"'), 'Edit metadata form must show location and date range inputs.');
assert(codeBundle.includes('function updateSubActivityMetadata') && spreadsheetBundle.includes('updateRekapDocumentMetadata'), 'Sub-activity metadata editor must update rekap sheet.');
assert(!clientDocumentProcess.includes('nomorBerkas') && !clientDocumentProcess.includes('formatKurunWaktuText_'), 'Document-process form must be link-only.');
assert(clientProcess.includes("['nomor_surat', 'Nomor Surat'") && clientProcess.includes('extractNomorSuratFromText_'), 'Archive-letter form must show editable Nomor Surat with filename parsing.');
assert(workspaceSetup.includes("['nomor_surat', 'Nomor Surat'") && read('ClientState.html').includes("nomor_surat: 'Nomor Surat'"), 'Nomor Surat must be available in metadata config and labels.');
assert(clientProcess.includes('Object.assign({}, state.draft && state.draft.metadata'), 'Archive-letter submit must preserve hidden automatic metadata.');
assert(clientProcess.includes('requiredMark') && clientProcess.includes('required-dot'), 'Archive-letter required fields must be marked with a visible star.');
assert(clientProcess.includes("if (f.field_name === 'klasifikasi_akses') val = 'Terbuka'") && read('WorkspaceSetupConfigWriter.js').includes("['klasifikasi_akses', 'Klasifikasi Keamanan & Akses Arsip', true, 'Terbuka'"), 'Archive-letter access classification must default to Terbuka.');
assert(workspaceSetup.includes('wsBuildLeafSubActivityEntries_') && subActivityBundle.includes('wsBuildLeafSubActivityEntries_') && subActivityBundle.includes('entry.groupName || entry.parentFolderName'), 'Workspace setup and sync must map leaf folders and preserve group context.');

assert(appsscript.webapp.executeAs === 'USER_DEPLOYING', 'Web app must execute as deploying user.');
assert(appsscript.webapp.access === 'ANYONE', 'Web app must allow signed-in users from any Google domain.');
assert(appsscript.oauthScopes.includes('https://www.googleapis.com/auth/script.external_request') && appsscript.oauthScopes.includes('https://www.googleapis.com/auth/script.scriptapp'), 'Manifest must include external_request and scriptapp scopes.');

assert(client.includes("result.warning || 'Selesai:"), 'Client must surface finalization warnings.');
assert(clientApi.includes('.withFailureHandler(') && clientApi.includes('API_TIMEOUT_MS') && clientApi.includes('CLIENT_TIMEOUT'), 'Client RPCs must have centralized failure handler and timeout.');
assert(clientApi.includes('API_TIMEOUTS_MS[name]') && read('ClientState.html').includes('initializeWorkspace: 330000'), 'Long-running workspace operations must use extended timeout.');
assert(authBundle.includes("console.info('LOGIN_PERF '") && read('SettingsBootstrapService.js').includes("console.info('BOOTSTRAP_PERF '"), 'Login and bootstrap must emit phase timing diagnostics.');
assert(!clientApi.includes("localStorage.getItem('portal_session_id')") && !clientLogin.includes("localStorage.setItem('portal_session_id'"), 'Auth token must stay in client memory.');
assert(clientRouter.includes('rememberPendingRoute_') && clientRouter.includes('state.pendingRoute') && clientRouter.includes('cancelGuestLoginPrompt_') && clientRouter.includes("classList.remove('auth-pending')"), 'Deep-link and guest login cancellation routes must be preserved.');
assert(clientRouter.includes('state.loginReturnRoute') && clientRouter.includes('google.script.history.replace') && clientRouter.includes('prepareRestrictedGuestRoute_') && clientRouter.includes("{ view: 'activity_detail', activityId: activityId }"), 'Guest route restoration must replace restricted history.');
assert(clientLogin.includes('close(true)') && clientLogin.includes('cancelGuestLoginPrompt_'), 'Login close actions must invoke guest-route recovery.');
assert(/if \(!isGuest\(\)\) \{[\s\S]*syncDrive_\(activity, true\)/.test(clientActivityDetail), 'Guest activity pages must not trigger authenticated silent Drive sync.');
assert(clientRouter.includes('requestGeneration !== getAuthGeneration()'), 'Stale auth responses must not overwrite a newer login.');
assert(indexAll.includes('auth-pending') && stylesAll.includes('.app-shell.auth-pending'), 'Main shell must stay hidden until authentication is validated.');
assert(clientLogin.includes('Memverifikasi...') && clientLogin.includes('Memuat data...'), 'Login must show staged progress labels.');
assert(authBundle.includes('saveSession_') && authBundle.includes('CacheService.getScriptCache()') && authBundle.includes('sheet.getDataRange().getValues()'), 'Server sessions must use durable properties, cache, and batched login scan.');
assert(!authBundle.includes('activeEmail:') && !authBundle.includes('session.activeEmail'), 'Portal authorization must not bind sessions to Google email.');
assert((authBundle.match(/Session\.getActiveUser\(\)\.getEmail\(\)/g) || []).length === 1 && authBundle.includes('detectedGoogleEmailForDiagnostics_'), 'Google active email may only be read once for diagnostics.');
assert(!read('SystemLogger.js').includes('Session.getActiveUser'), 'System logger identity must come from portal session context.');
assert(codeBundle.includes("return 'ACCESS_DENIED'") && codeBundle.includes("return 'AUTH_ERROR'"), 'Authorization denial must be distinct from invalid session.');
assert(clientApi.includes('if (isAccessDeniedError_(error)) return;') && clientApi.indexOf('if (isAccessDeniedError_(error)) return;') < clientApi.indexOf('clearSessionToken();', clientApi.indexOf('function handleSessionError_')), 'Client must preserve session on nonfatal access denial.');
assert(securityBundle.includes("SystemLogger.warn('ACCESS_DENIED'") && securityBundle.includes('failedCheck'), 'Access denials must write diagnostic context to system_logs.');
assert(configHelpers.includes('sha256Hex_(key) + activeSalt') && !/function pbkdf2Like_[\s\S]*?Utilities\.computeDigest/.test(configHelpers), 'Password verification must run SHA-256 rounds inside V8.');
assert(client.includes('install-maintenance-trigger') && client.includes('run-cleanup-now') && client.includes('renderInactiveSubActivities') && client.includes('renderAuditLog'), 'Admin maintenance/inactive/audit UI must be exposed.');
assert(clientTemplates.includes('TEMPLATE_CATEGORY_COLORS') && clientTemplates.includes('tall-card-template-cat'), 'Template UI must define category color presets and tall-card layout.');
assert(client.includes('tab-inactive') || indexAll.includes('data-view="inactive"'), 'Inactive page must be accessible.');
assert(client.includes('tab-audit') || indexAll.includes('data-view="audit"'), 'Audit page must be accessible.');
assert(archiveBundle.includes('parseDocumentContent') && archiveBundle.includes('ParseEngine.analyze') && codeBundle.includes('function parseDocumentContent'), 'Auto-parse backend endpoint and ParseEngine integration must exist.');
assert(parseBundle.includes('analyze') && parseBundle.includes('analyzeStructure') && parseBundle.includes('classifyDocumentType'), 'ParseEngine must expose analyze, analyzeStructure, and classifyDocumentType.');
assert(clientProcess.includes('triggerAutoParse_') && clientProcess.includes('autoFillParseFields_') && stylesAll.includes('auto-parse-filled') && metadataBundle.includes('extractKlasifikasiAkses_'), 'Auto-parse client flow, highlight CSS, and access extractor must exist.');
assert(!codeBundle.includes('AppController.') && !subActivityBundle.includes('AppController.'), 'Removed AppController must not be referenced.');
assert(read('ConfigRepository.js').includes('getActivities: function') && read('ConfigRepository.js').includes('getSubActivities: function') && read('ConfigRepository.js').includes('getSubActivityById: function'), 'ConfigRepository must define core activity/sub-activity methods.');
assert(configConstants.includes("DOCUMENT_TYPES: 'config_document_types'"), 'CONFIG_SHEETS.DOCUMENT_TYPES must be defined.');
assert(!readme.includes('apps-script/portal-arsip/README.md') && !readme.includes('scripts/google-apps-script'), 'README must not point to missing paths.');

const redundantRootMirrors = fs.readdirSync(root).filter((f) => f.endsWith('.gs') && fs.existsSync(path.join(root, f.replace(/\.gs$/, '.js'))));
assert(redundantRootMirrors.length === 0, 'Root-level .gs mirrors are redundant: ' + redundantRootMirrors.join(', '));
assert(!fs.existsSync(path.join(root, '_DebugAutofill.js')), 'Temporary debug helpers must not ship.');
assert(!fs.existsSync(path.join(root, 'scripts', 'html-splitter.js')), 'One-time HTML migration tooling must not return.');

verifyArchitecture(root, assert);
console.log('Portal Arsip verification passed.');
