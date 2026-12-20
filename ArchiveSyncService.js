'use strict';

/** @private Physical Drive file synchronization operations. */
const ArchiveSyncImpl_ = {
  syncExistingPhysicalFiles: function (payload) {
    payload = payload || {};
    requireAuth_(payload);
    const actor = auditActor_(payload);
    const year = Validator.requireYear(
      payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR
    );

    const startTime = Date.now();
    const report = [];
    const result = wsSyncExistingFilesInFolder_(year, report, startTime);

    CacheHelper.invalidate(year);
    auditAction_(actor, 'FILES_SYNCED', {
      year: year,
      message: 'Sinkronisasi berkas fisik. Total tersinkronisasi: ' + result.totalSynced
    });

    return {
      success: true,
      year: year,
      totalSynced: result.totalSynced,
      timeLimitReached: result.timeLimitReached,
      report: report
    };
  }
};
