'use strict';

/** Public archive controller facade delegating to domain archive services. */
const ArchiveController = {
  initInboxResumableUpload: function (payload) {
    return ArchiveDraftImpl_.initInboxResumableUpload.apply(this, arguments);
  },

  uploadSourceFile: function (payload) {
    return ArchiveDraftImpl_.uploadSourceFile.apply(this, arguments);
  },

  getArchiveMetadata: function (payload) {
    return ArchiveDraftImpl_.getArchiveMetadata.apply(this, arguments);
  },

  getArchiveMetadataDefaults: function (payload) {
    return ArchiveDraftImpl_.getArchiveMetadataDefaults.apply(this, arguments);
  },

  saveDraftToLog: function (payload) {
    return ArchiveDraftImpl_.saveDraftToLog.apply(this, arguments);
  },

  deleteDraft: function (payload) {
    return ArchiveDraftImpl_.deleteDraft.apply(this, arguments);
  },

  deleteArchive: function (payload) {
    return ArchiveDraftImpl_.deleteArchive.apply(this, arguments);
  },

  _deleteArchiveCore_: function (payload) {
    return ArchiveDraftImpl_._deleteArchiveCore_.apply(this, arguments);
  },

  _prepareMetadata: function (payload, activity, subActivity, sourceFileName) {
    return ArchiveFinalizeImpl_._prepareMetadata.apply(this, arguments);
  },

  _validateUniqueMetadata: function (payload, activity, subActivity, currentRowNumber, currentOriginalItemNumber) {
    return ArchiveFinalizeImpl_._validateUniqueMetadata.apply(this, arguments);
  },

  _processArchiveInLock: function (payload, activity, subActivity, metadata, sourceFile, logContext) {
    return ArchiveFinalizeImpl_._processArchiveInLock.apply(this, arguments);
  },

  _logArchiveCompletion: function (
    archiveId, year, activity, subActivity, sourceFileId,
    finalFile, writeResult, createdBy, targetFolder, metadata
  ) {
    return ArchiveFinalizeImpl_._logArchiveCompletion.apply(this, arguments);
  },

  finalizeArchive: function (payload) {
    return ArchiveFinalizeImpl_.finalizeArchive.apply(this, arguments);
  },

  archiveStep_validate: function (payload) {
    return ArchiveStepImpl_.archiveStep_validate.apply(this, arguments);
  },

  archiveStep_copyFile: function (payload) {
    return ArchiveStepImpl_.archiveStep_copyFile.apply(this, arguments);
  },

  archiveStep_writeAndLog: function (payload) {
    return ArchiveStepImpl_.archiveStep_writeAndLog.apply(this, arguments);
  },

  adoptExistingArchives: function (payload) {
    return ArchiveAdoptImpl_.adoptExistingArchives.apply(this, arguments);
  },

  validateArchiveFields: function (payload) {
    return ArchiveEditImpl_.validateArchiveFields.apply(this, arguments);
  },

  editMetadata: function (payload) {
    return ArchiveEditImpl_.editMetadata.apply(this, arguments);
  },

  parseDocumentContent: function (payload) {
    return ArchiveParseImpl_.parseDocumentContent.apply(this, arguments);
  },

  bulkAddArchiveDocumentLinks: function (payload) {
    return ArchiveDocLinkImpl_.bulkAddArchiveDocumentLinks.apply(this, arguments);
  },

  addArchiveDocumentLink: function (payload) {
    return ArchiveDocLinkImpl_.addArchiveDocumentLink.apply(this, arguments);
  },

  getShortcutTargetInfo: function (payload) {
    return ArchiveDocLinkImpl_.getShortcutTargetInfo.apply(this, arguments);
  },

  updateArchiveDocumentLink: function (payload) {
    return ArchiveDocLinkImpl_.updateArchiveDocumentLink.apply(this, arguments);
  },

  syncExistingPhysicalFiles: function (payload) {
    return ArchiveSyncImpl_.syncExistingPhysicalFiles.apply(this, arguments);
  },

  getArchiveLogByFileId: function (payload) {
    return ArchiveDraftImpl_.getArchiveLogByFileId.apply(this, arguments);
  }
};
