'use strict';

/**
 * SubActivityController — Public facade for sub-activity CRUD, Drive sync,
 * lifecycle management, and rename/metadata updates.
 *
 * Delegates implementation to SubActivityCrudImpl_, SubActivitySyncImpl_,
 * SubActivityLifecycleImpl_, and SubActivityRenameImpl_.
 */
const SubActivityController = {
  /**
   * Create a new sub-activity folder, config row, detail sheet, and rekap entry.
   * @param {Object} payload - Sub-activity creation payload.
   * @returns {Object} Created sub-activity, Drive folder DTO, rekap result, and bootstrap.
   */
  addSubActivity: function (payload) {
    return SubActivityCrudImpl_.addSubActivity.apply(this, arguments);
  },

  /**
   * Create a grouping parent folder under an activity and move selected sub-activities into it.
   * @param {Object} payload - Parent folder creation payload.
   * @returns {Object} Sync result with refreshed bootstrap.
   */
  createParentFolder: function (payload) {
    return SubActivityCrudImpl_.createParentFolder.apply(this, arguments);
  },

  /**
   * Convert an existing leaf sub-activity folder into a parent container with a new child folder.
   * @param {Object} payload - Conversion payload containing subActivityId and newSubActivityName.
   * @returns {Object} Operation status and refreshed bootstrap.
   */
  convertSubActivityToParent: function (payload) {
    return SubActivityCrudImpl_.convertSubActivityToParent.apply(this, arguments);
  },

  /**
   * Synchronize sub-activity mappings against live Drive folders (or check if sync is needed).
   * @param {Object} payload - Sync payload ({ year, activityId, checkOnly }).
   * @returns {Object} Either { needsSync } when checkOnly=true, or sync/repair summary with bootstrap.
   */
  syncSubActivities: function (payload) {
    return SubActivitySyncImpl_.syncSubActivities.apply(this, arguments);
  },

  /**
   * Repair an activity's target folder mapping in Drive while preserving valid sub_activity_id rows.
   * @param {Object} payload - Repair payload ({ year, activityId }).
   * @returns {Object} Repair summary with refreshed bootstrap.
   */
  repairActivityMapping: function (payload) {
    return SubActivitySyncImpl_.repairActivityMapping.apply(this, arguments);
  },

  /**
   * Soft-deactivate a sub-activity in config and mark its rekap row inactive (admin only).
   * @param {Object} payload - Deactivation payload ({ year, activityId, subActivityId }).
   * @returns {Object} Result with global numbering repair and bootstrap.
   */
  deleteSubActivity: function (payload) {
    return SubActivityLifecycleImpl_.deleteSubActivity.apply(this, arguments);
  },

  /**
   * Move a sub-activity Drive folder to Trash and mark its mapping inactive (admin only).
   * @param {Object} payload - Trash payload ({ year, activityId, subActivityId }).
   * @returns {Object} Result with folderId, numbering repair, and bootstrap.
   */
  trashSubActivityFolder: function (payload) {
    return SubActivityLifecycleImpl_.trashSubActivityFolder.apply(this, arguments);
  },

  /**
   * Purge trashed inactive sub-activity config rows past retention window.
   * @param {Object} [payload] - Optional { retentionDays }.
   * @returns {Object} Purge summary.
   */
  cleanupTrashedSubActivities: function (payload) {
    return SubActivityLifecycleImpl_.cleanupTrashedSubActivities.apply(this, arguments);
  },

  /**
   * Remove orphaned empty sheets in the Lain-lain workbook (admin only).
   * @param {Object} payload - Cleanup payload ({ year }).
   * @returns {Object} Cleanup summary with bootstrap.
   */
  cleanupOrphanedLainLainSheets: function (payload) {
    return SubActivityLifecycleImpl_.cleanupOrphanedLainLainSheets.apply(this, arguments);
  },

  /**
   * Sort a sub-activity's detail archive rows chronologically by date (admin only).
   * @param {Object} payload - Archive context payload.
   * @returns {Object} Sorted row count and optional warning.
   */
  sortSubActivityByDate: function (payload) {
    return SubActivityLifecycleImpl_.sortSubActivityByDate.apply(this, arguments);
  },

  /**
   * Remove orphaned empty detail sheets across all activity workbooks for a year (admin only).
   * @param {Object} payload - Cleanup payload ({ year }).
   * @returns {Object} Cleanup summary with bootstrap.
   */
  cleanupAllOrphanedSheets: function (payload) {
    return SubActivityLifecycleImpl_.cleanupAllOrphanedSheets.apply(this, arguments);
  },

  /**
   * Rename a sub-activity folder, detail sheet, and optional rekap mapping metadata.
   * @param {Object} payload - Rename payload ({ year, activityId, subActivityId, newName, ... }).
   * @returns {Object} Operation status and refreshed bootstrap.
   */
  renameSubActivity: function (payload) {
    return SubActivityRenameImpl_.renameSubActivity.apply(this, arguments);
  },

  /**
   * List inactive (deactivated or trashed) sub-activities for a year.
   * @param {Object} payload - Query payload ({ year }).
   * @returns {Array<Object>} Inactive sub-activity rows.
   */
  getInactiveSubActivities: function (payload) {
    return SubActivityLifecycleImpl_.getInactiveSubActivities.apply(this, arguments);
  },

  /**
   * Restore an inactive sub-activity mapping and clear its inactive mark in Rekap.
   * @param {Object} payload - Restore payload ({ year, activityId, subActivityId }).
   * @returns {Object} Restore result with numbering repair and bootstrap.
   */
  restoreSubActivity: function (payload) {
    return SubActivityLifecycleImpl_.restoreSubActivity.apply(this, arguments);
  },

  /**
   * Permanently remove an inactive sub-activity row from config (admin only).
   * @param {Object} payload - Purge payload ({ year, activityId, subActivityId }).
   * @returns {Object} Purge result with numbering repair and bootstrap.
   */
  purgeSubActivity: function (payload) {
    return SubActivityLifecycleImpl_.purgeSubActivity.apply(this, arguments);
  },

  /**
   * Update rekap metadata and field locks for a sub-activity.
   * @param {Object} payload - Metadata update payload.
   * @returns {Object} Update status, rekap summary, and refreshed bootstrap.
   */
  updateSubActivityMetadata: function (payload) {
    return SubActivityRenameImpl_.updateSubActivityMetadata.apply(this, arguments);
  }
};
