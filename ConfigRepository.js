'use strict';

/** @private Canonical archive_log column order used for appends and schema checks. */
const ARCHIVE_LOG_HEADERS = [
  'archive_id', 'year', 'activity_id', 'sub_activity_id', 'source_file_id',
  'final_file_id', 'final_file_name', 'target_folder_id', 'target_folder_name',
  'target_folder_path', 'spreadsheet_file_id', 'spreadsheet_row_number',
  'status', 'created_at', 'created_by', 'error_message', 'metadata_json'
];

/** @private Map an object of column values into a sheet row ordered by headers. */
function mapRowByHeaders_(headers, values) {
  return headers.map(function (header) {
    return values[header] === undefined ? '' : values[header];
  });
}

/**
 * Clear memoized Spreadsheet handle(s) for the current execution.
 * @param {string} [id] Optional spreadsheet ID; clears all handles when omitted.
 */
function invalidateSpreadsheetHandle_(id) {
  if (typeof _ssHandleCache_ === 'undefined' || !_ssHandleCache_) return;
  if (id !== undefined && id !== null && id !== '') {
    delete _ssHandleCache_[String(id)];
    return;
  }
  Object.keys(_ssHandleCache_).forEach(function (key) {
    delete _ssHandleCache_[key];
  });
}

/**
 * Facade over domain-specific configuration spreadsheet repositories.
 * Delegates to ConfigActivityRepo_, ConfigSubActivityRepo_, ConfigSubActivityLifecycleRepo_,
 * ConfigArchiveLogRepo_, ConfigArchiveLogWriteRepo_, ConfigCatalogRepo_, and ConfigTutorialRepo_.
 */
const ConfigRepository = {
  /** Column schema for dynamic supporting document types. */
  DOCUMENT_TYPE_HEADERS: ['key', 'label', 'form_label', 'aliases', 'sort_order', 'is_active'],

  /** Open the configured production config spreadsheet via per-execution memo handle. */
  getConfigSpreadsheet: function () {
    const settings = ConfigService.getSettings();
    if (!settings.configSpreadsheetId) {
      throw new Error('CONFIG_SPREADSHEET_ID belum diisi. Pilih Folder Ruang Kerja di Pengaturan lalu bangun ruang kerja.');
    }
    // Per-execution handle memoization (openSpreadsheetById_ in SpreadsheetService.js).
    return openSpreadsheetById_(settings.configSpreadsheetId);
  },

  /** Load full yearly configuration snapshot (years, activities, sub-activities, fields, history). */
  loadAll: function (year) { return ConfigActivityRepo_.loadAll.apply(this, arguments); },

  /** Return active activities for a given year sorted by sort_order. */
  getActivities: function (year) { return ConfigActivityRepo_.getActivities.apply(this, arguments); },

  /** Update spreadsheet and Drive folder IDs for an activity row. */
  updateActivityMapping: function (payload) { return ConfigActivityRepo_.updateActivityMapping.apply(this, arguments); },

  /** Return all sub-activities for a year and activity (including inactive) for sync. */
  getSubActivitiesForSync: function (year, activityId) { return ConfigSubActivityRepo_.getSubActivitiesForSync.apply(this, arguments); },

  /** Return sub-activities for a year and activity (including inactive). */
  getSubActivities: function (year, activityId) { return ConfigSubActivityRepo_.getSubActivities.apply(this, arguments); },

  /** Find a single sub-activity by year, activityId, and subActivityId. */
  getSubActivityById: function (year, activityId, subActivityId) { return ConfigSubActivityRepo_.getSubActivityById.apply(this, arguments); },

  /** Return inactive sub-activities for a given year. */
  getInactiveSubActivities: function (year) { return ConfigSubActivityRepo_.getInactiveSubActivities.apply(this, arguments); },

  /** Return all sub-activity rows for a given year regardless of status. */
  getAllSubActivitiesForYear: function (year) { return ConfigSubActivityRepo_.getAllSubActivitiesForYear.apply(this, arguments); },

  /** Append a new sub-activity row with collision-safe slug and provisional sort order. */
  addSubActivityRow: function (payload, folder) { return ConfigSubActivityRepo_.addSubActivityRow.apply(this, arguments); },

  /** Update mapping and metadata columns for a single sub-activity row. */
  updateSubActivityMapping: function (payload) { return ConfigSubActivityRepo_.updateSubActivityMapping.apply(this, arguments); },

  /** Batch-update mapping fields for multiple sub-activities in a single sheet write. */
  updateSubActivityMappingsBatch: function (items) { return ConfigSubActivityRepo_.updateSubActivityMappingsBatch.apply(this, arguments); },

  /** Bulk-update global sort_order, local_sort_order, and rekap_row_number for a year. */
  bulkUpdateSubActivityNumbering: function (year, assignments) { return ConfigSubActivityRepo_.bulkUpdateSubActivityNumbering.apply(this, arguments); },

  /** Soft-deactivate a single sub-activity with reason and timestamp. */
  deactivateSubActivity: function (year, activityId, subActivityId, reason) { return ConfigSubActivityLifecycleRepo_.deactivateSubActivity.apply(this, arguments); },

  /** Reactivate a previously deactivated sub-activity and clear inactive metadata. */
  restoreSubActivity: function (year, activityId, subActivityId) { return ConfigSubActivityLifecycleRepo_.restoreSubActivity.apply(this, arguments); },

  /** Permanently delete a sub-activity row from config_sub_activities. */
  purgeSubActivity: function (year, activityId, subActivityId) { return ConfigSubActivityLifecycleRepo_.purgeSubActivity.apply(this, arguments); },

  /** Soft-deactivate multiple sub-activity rows matching given Drive folder IDs. */
  deactivateSubActivityRows: function (year, activityId, folderIds, reason) { return ConfigSubActivityLifecycleRepo_.deactivateSubActivityRows.apply(this, arguments); },

  /** Deactivate duplicate active sub-activity rows for a year/activity. */
  deduplicateSubActivitySheetRows: function (year, activityId) { return ConfigSubActivityLifecycleRepo_.deduplicateSubActivitySheetRows.apply(this, arguments); },

  /** Permanently purge inactive sub-activity rows older than the retention window. */
  purgeInactiveSubActivities: function (options) { return ConfigSubActivityLifecycleRepo_.purgeInactiveSubActivities.apply(this, arguments); },

  /** Scan a single key column in archive_log without reading the full sheet. */
  _scanArchiveLogColumn_: function (sheet, keyHeaderName) { return ConfigArchiveLogRepo_._scanArchiveLogColumn_.apply(this, arguments); },

  /** Build archive_log lookup map keyed by detail row key and final file ID for a year. */
  getArchiveLogKeyMap: function (year) { return ConfigArchiveLogRepo_.getArchiveLogKeyMap.apply(this, arguments); },

  /** Build map of clean final_file_id -> { archive_id, year } skipping DRAFT entries. */
  getArchiveLogFileIdMap: function (completedOnly) { return ConfigArchiveLogRepo_.getArchiveLogFileIdMap.apply(this, arguments); },

  /** Append a single archive_log row ordered by existing sheet headers. */
  appendArchiveLog: function (row) { return ConfigArchiveLogWriteRepo_.appendArchiveLog.apply(this, arguments); },

  /** Append multiple archive_log rows in a single batch write. */
  appendArchiveLogsBulk: function (logs) { return ConfigArchiveLogWriteRepo_.appendArchiveLogsBulk.apply(this, arguments); },

  /** Batch-update archive_log rows matched by archiveId. */
  updateArchiveLogsBulk: function (items) { return ConfigArchiveLogWriteRepo_.updateArchiveLogsBulk.apply(this, arguments); },

  /** Delete a DRAFT archive_log row and return its source_file_id if found. */
  deleteDraftLog: function (archiveId) { return ConfigArchiveLogRepo_.deleteDraftLog.apply(this, arguments); },

  /** Delete an archive_log row by archiveId. */
  deleteArchiveLog: function (archiveId) { return ConfigArchiveLogRepo_.deleteArchiveLog.apply(this, arguments); },

  /** Read a single archive_log entry by archiveId. */
  getArchiveLog: function (archiveId) { return ConfigArchiveLogRepo_.getArchiveLog.apply(this, arguments); },

  /** Read the latest non-DRAFT archive_log entry matching a final Drive file ID. */
  getArchiveLogByFileId: function (fileId) { return ConfigArchiveLogRepo_.getArchiveLogByFileId.apply(this, arguments); },

  /** Update fields on an existing archive_log row by archiveId. */
  updateArchiveLog: function (archiveId, updates) { return ConfigArchiveLogWriteRepo_.updateArchiveLog.apply(this, arguments); },

  /** Rewrite spreadsheet_row_number pointers after detail rows are reordered. */
  updateArchiveLogRowPointers: function (spreadsheetId, activityId, subActivityId, rowByFile) { return ConfigArchiveLogRepo_.updateArchiveLogRowPointers.apply(this, arguments); },

  /** Decrement spreadsheet_row_number pointers above a deleted detail row. */
  decrementArchiveLogRows: function (spreadsheetFileId, thresholdRow, activityId, subActivityId) { return ConfigArchiveLogRepo_.decrementArchiveLogRows.apply(this, arguments); },

  /** Read recent admin audit log entries in reverse chronological order. */
  getAdminAuditLogs: function (limit) { return ConfigCatalogRepo_.getAdminAuditLogs.apply(this, arguments); },

  /** Append an admin audit log entry. */
  appendAdminAudit: function (row) { return ConfigCatalogRepo_.appendAdminAudit.apply(this, arguments); },

  /** List template categories sorted by sort_order and Indonesian locale name. */
  getTemplateCategories: function () { return ConfigCatalogRepo_.getTemplateCategories.apply(this, arguments); },

  /** Create or update a template category row. */
  saveTemplateCategory: function (payload) { return ConfigCatalogRepo_.saveTemplateCategory.apply(this, arguments); },

  /** Delete a template category and clear its template mappings. */
  deleteTemplateCategory: function (categoryId) { return ConfigCatalogRepo_.deleteTemplateCategory.apply(this, arguments); },

  /** Return file_id -> category_id template mapping object. */
  getTemplateCategoryMap: function () { return ConfigCatalogRepo_.getTemplateCategoryMap.apply(this, arguments); },

  /** Assign or clear the category mapping for a template file ID. */
  setTemplateCategory: function (fileId, categoryId) { return ConfigCatalogRepo_.setTemplateCategory.apply(this, arguments); },

  /** Attach categoryId and categoryName metadata to a list of template DTOs. */
  enrichTemplatesWithCategories: function (templates) { return ConfigCatalogRepo_.enrichTemplatesWithCategories.apply(this, arguments); },

  /** Remove all template category map rows matching categoryId. */
  _clearCategoryMapping_: function (categoryId) { return ConfigCatalogRepo_._clearCategoryMapping_.apply(this, arguments); },

  /** Return active supporting document types. */
  getDocumentTypes: function () { return ConfigCatalogRepo_.getDocumentTypes.apply(this, arguments); },

  /** Return inactive/removed supporting document types. */
  getRemovedDocumentTypes: function () { return ConfigCatalogRepo_.getRemovedDocumentTypes.apply(this, arguments); },

  /** Read and auto-seed supporting document type definitions from config_document_types. */
  _readDocumentTypes_: function () { return ConfigCatalogRepo_._readDocumentTypes_.apply(this, arguments); },

  /** Seed missing default supporting document types into config_document_types. */
  _seedDocumentTypes_: function (sheet, docsToSeed, existingCount) { return ConfigCatalogRepo_._seedDocumentTypes_.apply(this, arguments); },

  /** List video tutorials with parsed embed metadata. */
  getTutorials: function (includeInactive) { return ConfigTutorialRepo_.getTutorials.apply(this, arguments); },

  /** Create or update a video tutorial entry. */
  saveTutorial: function (payload) { return ConfigTutorialRepo_.saveTutorial.apply(this, arguments); },

  /** Soft-delete a video tutorial entry by marking is_active FALSE. */
  deleteTutorial: function (tutorialId) { return ConfigTutorialRepo_.deleteTutorial.apply(this, arguments); }
};

/** Run idempotent schema migrations for all configuration sheets. */
function ensureSchemaMigrations_() {
  const props = PropertiesService.getScriptProperties();
  const settings = ConfigService.getSettings();
  if (!settings.configSpreadsheetId) return { migrated: false, version: 0, reason: 'no_workspace' };
  const current = Number(props.getProperty(PROP_KEYS.SCHEMA_VERSION) || 0);
  if (current >= CURRENT_SCHEMA_VERSION) return { migrated: false, version: current };
  return withLock_(function () {
    const lockedCurrent = Number(props.getProperty(PROP_KEYS.SCHEMA_VERSION) || 0);
    if (lockedCurrent >= CURRENT_SCHEMA_VERSION) return { migrated: false, version: lockedCurrent };
    const ss = ConfigRepository.getConfigSpreadsheet();
    ensureHeaders_(getOrCreateSheet_(ss, CONFIG_SHEETS.ACCOUNTS), ACCOUNT_HEADERS);
    ensureSubActivityHeaders_(getOrCreateSheet_(ss, CONFIG_SHEETS.SUB_ACTIVITIES));
    ensureHeaders_(getOrCreateSheet_(ss, CONFIG_SHEETS.ADMIN_AUDIT_LOG), [
      'created_at', 'actor', 'action', 'year', 'activity_id',
      'sub_activity_id', 'folder_id', 'status', 'message'
    ]);
    ensureHeaders_(getOrCreateSheet_(ss, CONFIG_SHEETS.TEMPLATE_CATEGORIES), [
      'category_id', 'name', 'color', 'sort_order', 'created_at', 'updated_at'
    ]);
    ensureHeaders_(getOrCreateSheet_(ss, CONFIG_SHEETS.TEMPLATE_CATEGORY_MAP), ['file_id', 'category_id']);
    ensureHeaders_(getOrCreateSheet_(ss, CONFIG_SHEETS.DOCUMENT_TYPES), ConfigRepository.DOCUMENT_TYPE_HEADERS);
    ensureHeaders_(getOrCreateSheet_(ss, CONFIG_SHEETS.TUTORIALS), TUTORIAL_HEADERS);
    props.setProperty(PROP_KEYS.SCHEMA_VERSION, String(CURRENT_SCHEMA_VERSION));
    CacheHelper.invalidateAll();
    console.info('SCHEMA_MIGRATION completed: v' + CURRENT_SCHEMA_VERSION);
    return { migrated: true, version: CURRENT_SCHEMA_VERSION };
  });
}
