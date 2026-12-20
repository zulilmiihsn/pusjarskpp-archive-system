'use strict';

const TutorialController = {
  getTutorials: function (payload) {
    payload = payload || {};
    const cacheKey = 'portal_tutorials_list';
    try {
      const cached = CacheService.getScriptCache().get(cacheKey);
      if (cached) {
        const parsed = JSON.parse(cached);
        if (parsed && Array.isArray(parsed)) return parsed;
      }
    } catch (e) {
      console.warn('Tutorial cache read failed:', e);
    }

    const tutorials = ConfigRepository.getTutorials(false);
    try {
      const serialized = JSON.stringify(tutorials);
      if (serialized.length < 95000) {
        CacheService.getScriptCache().put(cacheKey, serialized, 600);
      }
    } catch (e) {
      console.warn('Tutorial cache write failed:', e);
    }
    return tutorials;
  },

  saveTutorial: function (payload) {
    payload = payload || {};
    const actor = requireAdmin_(payload);
    Validator.requireString(payload.title, 'Judul tutorial');
    Validator.requireString(payload.videoUrl, 'URL video tutorial');
    const embedInfo = parseVideoEmbedInfo_(payload.videoUrl);
    if (!embedInfo.valid) {
      throw new Error('Format URL video tidak valid. Masukkan link YouTube (youtu.be / youtube.com), Google Drive (/file/d/...), atau video langsung (.mp4).');
    }

    const result = ConfigRepository.saveTutorial(payload);
    invalidateTutorialsCache_();
    bumpVersion();
    auditAction_(actor, 'TUTORIAL_SAVED', {
      message: (payload.tutorialId ? 'Mengubah' : 'Menambahkan') + ' video tutorial: ' + payload.title
    });
    return result;
  },

  deleteTutorial: function (payload) {
    payload = payload || {};
    const actor = requireAdmin_(payload);
    Validator.requireId(payload.tutorialId, 'ID Tutorial');
    const result = ConfigRepository.deleteTutorial(payload.tutorialId);
    invalidateTutorialsCache_();
    bumpVersion();
    auditAction_(actor, 'TUTORIAL_DELETED', {
      message: 'Menghapus video tutorial: ' + (payload.title || payload.tutorialId)
    });
    return { success: result };
  }
};
