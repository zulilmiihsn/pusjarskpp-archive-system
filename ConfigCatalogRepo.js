'use strict';

/** @private Catalog repository operations: admin audit logs, template categories, and document types. */
const ConfigCatalogRepo_ = {
  getAdminAuditLogs: function (limit) {
    const ss = this.getConfigSpreadsheet();
    return readRecentSheetObjects_(ss, CONFIG_SHEETS.ADMIN_AUDIT_LOG, Number(limit || 100)).reverse();
  },

  appendAdminAudit: function (row) {
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = getOrCreateSheet_(ss, CONFIG_SHEETS.ADMIN_AUDIT_LOG);
      ensureHeaders_(sheet, [
        'created_at',
        'actor',
        'action',
        'year',
        'activity_id',
        'sub_activity_id',
        'folder_id',
        'status',
        'message'
      ]);
      sheet.appendRow([
        row.created_at || new Date().toISOString(),
        row.actor || '',
        row.action || '',
        row.year || '',
        row.activity_id || '',
        row.sub_activity_id || '',
        row.folder_id || '',
        row.status || '',
        row.message || ''
      ]);
    });
  },

  getTemplateCategories: function () {
    const ss = this.getConfigSpreadsheet();
    return readSheetObjects_(ss, CONFIG_SHEETS.TEMPLATE_CATEGORIES)
      .sort(function (a, b) {
        return Number(a.sort_order || 0) - Number(b.sort_order || 0) ||
          String(a.name || '').localeCompare(String(b.name || ''), 'id', { sensitivity: 'base' });
      });
  },

  saveTemplateCategory: function (payload) {
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = getOrCreateSheet_(ss, CONFIG_SHEETS.TEMPLATE_CATEGORIES);
      ensureHeaders_(sheet, ['category_id', 'name', 'color', 'sort_order', 'created_at', 'updated_at']);
      const color = normalizeHexColor_(payload.color, DEFAULT_TEMPLATE_CATEGORY_COLOR);
      const nowIso = new Date().toISOString();

      if (payload.categoryId) {
        const rowIndex = findConfigRow_(sheet, { category_id: payload.categoryId });
        if (rowIndex) {
          updateConfigRow_(sheet, rowIndex, {
            name: payload.name,
            color: color,
            updated_at: nowIso
          });
          return {
            category_id: payload.categoryId,
            name: payload.name,
            color: color
          };
        }
      }

      const allRows = readSheetObjects_(ss, CONFIG_SHEETS.TEMPLATE_CATEGORIES);
      const sortOrder = allRows.length + 1;
      const categoryId = payload.categoryId || Utilities.getUuid();
      sheet.appendRow([categoryId, payload.name, color, sortOrder, nowIso, nowIso]);
      return {
        category_id: categoryId,
        name: payload.name,
        color: color,
        sort_order: sortOrder
      };
    });
  },

  deleteTemplateCategory: function (categoryId) {
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = ss.getSheetByName(CONFIG_SHEETS.TEMPLATE_CATEGORIES);
      if (!sheet) return false;
      const rowIndex = findConfigRow_(sheet, { category_id: categoryId });
      if (!rowIndex) return false;
      sheet.deleteRow(rowIndex);
      this._clearCategoryMapping_(categoryId);
      return true;
    });
  },

  getTemplateCategoryMap: function () {
    const ss = this.getConfigSpreadsheet();
    const rows = readSheetObjects_(ss, CONFIG_SHEETS.TEMPLATE_CATEGORY_MAP);
    const map = {};
    rows.forEach(function (row) { if (row.file_id) map[row.file_id] = row.category_id; });
    return map;
  },

  setTemplateCategory: function (fileId, categoryId) {
    return withLock_(() => {
      const ss = this.getConfigSpreadsheet();
      const sheet = getOrCreateSheet_(ss, CONFIG_SHEETS.TEMPLATE_CATEGORY_MAP);
      ensureHeaders_(sheet, ['file_id', 'category_id']);

      const existingRowIndex = findConfigRow_(sheet, { file_id: fileId });
      if (existingRowIndex) {
        if (categoryId) {
          updateConfigRow_(sheet, existingRowIndex, { category_id: categoryId });
          return { file_id: fileId, category_id: categoryId };
        }
        sheet.deleteRow(existingRowIndex);
        return { file_id: fileId, category_id: '' };
      }

      if (categoryId) {
        sheet.appendRow([fileId, categoryId]);
        return { file_id: fileId, category_id: categoryId };
      }
      return { file_id: fileId, category_id: '' };
    });
  },

  enrichTemplatesWithCategories: function (templates) {
    if (!templates || !templates.length) return templates || [];
    const mapping = this.getTemplateCategoryMap();
    const categories = this.getTemplateCategories();
    const catById = {};
    categories.forEach(function (c) { catById[c.category_id] = c; });
    return templates.map(function (t) {
      const catId = mapping[t.id] || '';
      const catName = catId && catById[catId] ? catById[catId].name : '';
      return Object.assign({}, t, { categoryId: catId, categoryName: catName });
    });
  },

  _clearCategoryMapping_: function (categoryId) {
    return withLock_(() => {
      const sheet = this.getConfigSpreadsheet().getSheetByName(CONFIG_SHEETS.TEMPLATE_CATEGORY_MAP);
      if (!sheet) return;
      const values = sheet.getDataRange().getDisplayValues();
      if (values.length < 2) return;
      const headers = values[0].map(normalizeHeader_);
      const catCol = headers.indexOf('category_id');
      if (catCol === -1) return;
      for (let i = values.length - 1; i >= 1; i--) {
        if (values[i][catCol] === categoryId) sheet.deleteRow(i + 1);
      }
    });
  },

  getDocumentTypes: function () {
    return this._readDocumentTypes_().filter(function (t) { return t.is_active; });
  },

  getRemovedDocumentTypes: function () {
    return this._readDocumentTypes_().filter(function (t) { return !t.is_active; });
  },

  _readDocumentTypes_: function () {
    const ss = this.getConfigSpreadsheet();
    const sheet = getOrCreateSheet_(ss, CONFIG_SHEETS.DOCUMENT_TYPES);
    ensureHeaders_(sheet, this.DOCUMENT_TYPE_HEADERS);
    let rows = readSheetObjects_(ss, CONFIG_SHEETS.DOCUMENT_TYPES);

    let seededAny = false;
    const existingKeys = {};
    rows.forEach(r => { if (r.key) existingKeys[r.key] = true; });

    const missingDocs = REKAP_DOC_COLUMNS.filter(t => !existingKeys[t.key]);
    if (missingDocs.length > 0) {
      this._seedDocumentTypes_(sheet, missingDocs, rows.length);
      seededAny = true;
    }

    if (seededAny) {
      rows = readSheetObjects_(ss, CONFIG_SHEETS.DOCUMENT_TYPES);
    }

    return rows
      .filter(function (r) { return String(r.key || '').trim() && String(r.label || '').trim(); })
      .map(function (r) {
        const key = String(r.key).trim();
        const label = String(r.label).trim();
        const formLabel = String(r.form_label || '').trim();
        const aliases = String(r.aliases || '')
          .split(/[;,]/)
          .map(function (s) { return s.trim(); })
          .filter(Boolean);
        return {
          key: key,
          label: label,
          formLabel: formLabel || undefined,
          match: [label].concat(aliases),
          sort_order: Number(r.sort_order || 0),
          is_active: isTrue_(r.is_active)
        };
      })
      .sort(function (a, b) { return a.sort_order - b.sort_order; });
  },

  _seedDocumentTypes_: function (sheet, docsToSeed, existingCount) {
    const toSeed = docsToSeed || REKAP_DOC_COLUMNS;
    const startIndex = existingCount || 0;
    const rows = toSeed.map(function (t, i) {
      const labelKey = normalizeHeaderKey_(t.label);
      const extraAliases = (t.match || []).filter(function (m) {
        return normalizeHeaderKey_(m) !== labelKey;
      });
      return [t.key, t.label, t.formLabel || '', extraAliases.join('; '), startIndex + i + 1, 'TRUE'];
    });
    if (rows.length) {
      sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, this.DOCUMENT_TYPE_HEADERS.length).setValues(rows);
    }
  }
};
