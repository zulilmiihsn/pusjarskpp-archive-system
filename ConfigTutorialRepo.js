'use strict';

/** @private Video tutorial CRUD repository operations. */
const ConfigTutorialRepo_ = {
  getTutorials: function (includeInactive) {
    const ss = this.getConfigSpreadsheet();
    const sheet = getOrCreateSheet_(ss, CONFIG_SHEETS.TUTORIALS);
    ensureHeaders_(sheet, TUTORIAL_HEADERS);
    return readSheetObjects_(ss, CONFIG_SHEETS.TUTORIALS)
      .filter(function (row) {
        return includeInactive ? true : isTrue_(row.is_active);
      })
      .map(function (row) {
        const embedInfo = parseVideoEmbedInfo_(row.video_url);
        return {
          tutorial_id: String(row.tutorial_id || ''),
          title: String(row.title || ''),
          description: String(row.description || ''),
          category: String(row.category || 'Umum'),
          video_url: String(row.video_url || ''),
          embed_type: embedInfo.embedType || String(row.embed_type || 'direct'),
          embed_url: embedInfo.embedUrl || String(row.video_url || ''),
          thumbnail_url: embedInfo.thumbnailUrl || '',
          duration: String(row.duration || ''),
          sort_order: Number(row.sort_order || 0),
          is_active: isTrue_(row.is_active),
          created_at: String(row.created_at || ''),
          updated_at: String(row.updated_at || '')
        };
      })
      .sort(function (a, b) {
        return (a.sort_order - b.sort_order) || String(a.created_at || '').localeCompare(String(b.created_at || ''));
      });
  },

  saveTutorial: function (payload) {
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = getOrCreateSheet_(ss, CONFIG_SHEETS.TUTORIALS);
      ensureHeaders_(sheet, TUTORIAL_HEADERS);
      const nowIso = new Date().toISOString();
      const embedInfo = parseVideoEmbedInfo_(payload.videoUrl);

      if (payload.tutorialId) {
        const rowIndex = findConfigRow_(sheet, { tutorial_id: payload.tutorialId });
        if (rowIndex) {
          const updates = {
            title: String(payload.title || '').trim(),
            description: String(payload.description || '').trim(),
            category: String(payload.category || 'Umum').trim(),
            video_url: String(payload.videoUrl || '').trim(),
            embed_type: embedInfo.embedType,
            duration: String(payload.duration || '').trim(),
            sort_order: payload.sortOrder !== undefined ? Number(payload.sortOrder) : 0,
            is_active: payload.isActive !== undefined ? (isTrue_(payload.isActive) ? 'TRUE' : 'FALSE') : 'TRUE',
            updated_at: nowIso
          };
          updateConfigRow_(sheet, rowIndex, updates);
          return Object.assign({ tutorial_id: payload.tutorialId }, updates, {
            embed_url: embedInfo.embedUrl,
            thumbnail_url: embedInfo.thumbnailUrl
          });
        }
      }

      const allRows = readSheetObjects_(ss, CONFIG_SHEETS.TUTORIALS);
      const sortOrder = payload.sortOrder !== undefined ? Number(payload.sortOrder) : (allRows.length + 1);
      const tutorialId = payload.tutorialId || Utilities.getUuid();
      const title = String(payload.title || '').trim();
      const description = String(payload.description || '').trim();
      const category = String(payload.category || 'Umum').trim();
      const videoUrl = String(payload.videoUrl || '').trim();
      const duration = String(payload.duration || '').trim();
      const isActive = payload.isActive !== undefined ? (isTrue_(payload.isActive) ? 'TRUE' : 'FALSE') : 'TRUE';

      sheet.appendRow([
        tutorialId,
        title,
        description,
        category,
        videoUrl,
        embedInfo.embedType,
        duration,
        sortOrder,
        isActive,
        nowIso,
        nowIso
      ]);

      return {
        tutorial_id: tutorialId,
        title: title,
        description: description,
        category: category,
        video_url: videoUrl,
        embed_type: embedInfo.embedType,
        embed_url: embedInfo.embedUrl,
        thumbnail_url: embedInfo.thumbnailUrl,
        duration: duration,
        sort_order: sortOrder,
        is_active: isActive === 'TRUE',
        created_at: nowIso,
        updated_at: nowIso
      };
    });
  },

  deleteTutorial: function (tutorialId) {
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = ss.getSheetByName(CONFIG_SHEETS.TUTORIALS);
      if (!sheet) return false;
      const rowIndex = findConfigRow_(sheet, { tutorial_id: tutorialId });
      if (!rowIndex) return false;
      updateConfigRow_(sheet, rowIndex, {
        is_active: 'FALSE',
        updated_at: new Date().toISOString()
      });
      return true;
    });
  }
};
