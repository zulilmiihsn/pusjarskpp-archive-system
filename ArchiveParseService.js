'use strict';

/** MIME types eligible for OCR or Drive text extraction. */
const PARSEABLE_MIME_TYPES = {
  'application/pdf': true,
  'application/msword': true,
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document': true,
  'application/vnd.oasis.opendocument.text': true,
  'application/rtf': true,
  'text/plain': true
};

/** Max file size for text extraction to protect GAS quota and execution time (25MB). */
const PARSE_EXTRACT_MAX_BYTES = 25 * 1024 * 1024;

/** @private Document content auto-parsing service. */
const ArchiveParseImpl_ = {
  parseDocumentContent: function (payload) {
    payload = payload || {};
    requireAuth_(payload);
    Validator.requireString(payload.fileId, 'File ID');
    const psYear = Validator.requireYear(
      payload.year || ConfigService.getSettings().currentYear || DEFAULT_YEAR
    );
    requireWithinWorkspace_(payload.fileId, psYear);

    const fileId = cleanId_(payload.fileId);
    const parseCacheKey = 'parsecache_v26_' + fileId;
    const parseLockKey = 'parselock_v26_' + fileId;
    const cachedResult = _archiveGetCachedParseResult_(parseCacheKey, parseLockKey);
    if (cachedResult) return cachedResult;

    const startTime = Date.now();
    const file = DriveApp.getFileById(fileId);
    const mimeType = file.getMimeType();
    const fileName = file.getName();

    if (!PARSEABLE_MIME_TYPES[mimeType]) {
      return {
        fields: {},
        rawTextLength: 0,
        parseDuration: Date.now() - startTime,
        fieldCount: 0,
        totalFields: 6,
        skipped: true,
        skipReason: 'Tipe file tidak didukung untuk parsing otomatis (' + (mimeType || 'unknown') + ').'
      };
    }

    try {
      CacheService.getScriptCache().put(parseLockKey, '1', 90);
    } catch (e) {
      Logger.log('parseDocumentContent sentinel put skipped: ' + e.message);
    }

    try {
      const extracted = _archiveExtractDocumentText_(file, mimeType, fileName);
      const engineResult = ParseEngine.analyze(extracted.text, fileName, { activity: {}, subActivity: {} });
      const fields = engineResult.fields;
      _archiveNormalizeParsedFields_(fields, file, extracted.pageCount);

      const debugInfo = {
        errors: extracted.errors,
        ocrTextLength: extracted.text ? extracted.text.length : 0,
        extractionMethods: extracted.methods,
        structure: engineResult.structure,
        documentType: engineResult.documentType,
        fieldsFound: Object.keys(fields),
        fieldsMissing: [
          'nomor_surat', 'kode_klasifikasi', 'tanggal', 'uraian_informasi_item',
          'klasifikasi_akses', 'dari', 'kepada', 'tanda_tangan', 'lampiran'
        ].filter(function (k) { return !fields[k]; })
      };

      const result = {
        fields: fields,
        rawTextLength: engineResult.rawTextLength || extracted.text.length,
        parseDuration: Date.now() - startTime,
        fieldCount: Object.keys(fields).length,
        totalFields: engineResult.totalFields || 9,
        documentType: engineResult.documentType || '',
        documentDirection: engineResult.documentDirection || 'masuk',
        extractionMethods: extracted.methods,
        structure: engineResult.structure || {},
        debug: debugInfo
      };

      try {
        CacheService.getScriptCache().put(parseCacheKey, JSON.stringify(result), 21600);
      } catch (e) {
        Logger.log('parseDocumentContent cache put skipped: ' + e.message);
      }
      return result;
    } finally {
      try {
        CacheService.getScriptCache().remove(parseLockKey);
      } catch (e) {
        Logger.log('parseDocumentContent lock release skipped: ' + e.message);
      }
    }
  }
};

function _archiveGetCachedParseResult_(parseCacheKey, parseLockKey) {
  try {
    const cache = CacheService.getScriptCache();
    const cachedParse = cache.get(parseCacheKey);
    if (cachedParse) {
      const parsed = JSON.parse(cachedParse);
      parsed.cached = true;
      return parsed;
    }
    for (let w = 0; w < 4 && cache.get(parseLockKey); w++) {
      Utilities.sleep(1500);
      const again = cache.get(parseCacheKey);
      if (again) {
        const parsed = JSON.parse(again);
        parsed.cached = true;
        return parsed;
      }
    }
  } catch (e) {
    Logger.log('parseDocumentContent cache lookup skipped: ' + e.message);
  }
  return null;
}

function _archiveExtractDocumentText_(file, mimeType, fileName) {
  let text = '';
  let pageCount = mimeType === 'application/pdf' ? extractPdfPageCount_(file) : 0;
  const methods = [];
  const errors = [];

  if (mimeType === 'text/plain') {
    try {
      text = file.getBlob().getDataAsString();
      methods.push('direct_text');
    } catch (e) {
      console.warn('Direct text extraction failed: ' + e.message);
    }
  }

  if (!text && mimeType !== 'text/plain') {
    const conv = extractTextViaConversion_(file, mimeType);
    if (conv.text && conv.text.trim()) {
      text = conv.text;
      methods.push(conv.method);
    } else if (conv.method) {
      errors.push('konversi: ' + conv.method);
    }
  }

  if (!text) {
    text = fileName;
    methods.push('filename_only');
  }

  if (pageCount === 0 && text) {
    const ffMatches = text.match(/\x0c/g);
    if (ffMatches && ffMatches.length > 0) {
      pageCount = ffMatches.length + 1;
    } else {
      pageCount = Math.max(1, Math.ceil(text.length / 1500));
    }
  }

  return { text: text, pageCount: pageCount, methods: methods, errors: errors };
}

function _archiveNormalizeParsedFields_(fields, file, pageCount) {
  if (!fields.tanggal) {
    try {
      const lastUpdated = file.getLastUpdated();
      const lastUpdatedStr = Utilities.formatDate(lastUpdated, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      fields.tanggal = {
        value: lastUpdatedStr,
        score: 0.5,
        confidence: 'medium',
        source: 'file_metadata_last_updated'
      };
    } catch (e) {
      console.warn('Gagal membaca lastUpdated berkas: ' + e.message);
    }
  }

  if (pageCount > 0) {
    fields.jumlah = {
      value: String(pageCount),
      score: 1.0,
      confidence: 'high',
      source: 'pdf_page_count'
    };
  }

  if (fields.tanda_tangan && fields.tanda_tangan.value) {
    const tt = fields.tanda_tangan.value;
    const ttParts = [];
    if (tt.jabatan) ttParts.push(tt.jabatan);
    if (tt.nama) ttParts.push(tt.nama);
    fields.tanda_tangan.value = ttParts.join(', ') || ttParts.join('');
  }
  if (fields.dari && typeof fields.dari.value === 'object') {
    delete fields.dari;
  }
}
