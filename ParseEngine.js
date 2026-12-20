'use strict';

/**
 * ParseEngine — Multi-pass metadata extraction facade for Indonesian archival documents.
 *
 * Delegates normalization, date, header, and party extraction to companion modules:
 *   ParseEngineNormalize.js, ParseEngineDateExtractors.js,
 *   ParseEngineHeaderExtractors.js, ParseEnginePartyExtractors.js.
 */

const PE_DOC_TYPE_KEYWORDS_ = {
  'Surat Keputusan': ['surat keputusan', 'keputusan kepala', 'keputusan direktur', 'keputusan ketua', 'keputusan rektor', 'menetapkan', 'mengingat', 'memutuskan', 'kesatu', 'kedua', 'ketiga'],
  'Surat Undangan': ['surat undangan', 'undangan', 'mengharapkan kehadiran', 'dimohon hadir', 'harap hadir', 'menghadiri'],
  'Surat Edaran': ['surat edaran', 'edaran', 'untuk diketahui', 'untuk menjadi perhatian'],
  'Surat Perintah': ['surat perintah', 'memerintahkan', 'diperintahkan'],
  'Nota Dinas': ['nota dinas'],
  'Berita Acara': ['berita acara', 'pada hari ini', 'bertanda tangan di bawah ini'],
  'Laporan': ['laporan', 'hasil laporan', 'laporan kegiatan', 'laporan bulanan', 'laporan tahunan'],
  'Surat Keterangan': ['surat keterangan', 'menerangkan bahwa', 'dengan ini menerangkan'],
  'Surat Permohonan': ['surat permohonan', 'memohon', 'permohonan', 'mengajukan permohonan'],
  'Surat Balasan': ['surat balasan', 'membalas surat', 'menanggapi surat', 'sehubungan dengan surat'],
  'Perjanjian': ['perjanjian', 'kesepakatan', 'pihak pertama', 'pihak kedua', 'pasal']
};

function peFindSignatureBlock_(lines, totalLines) {
  for (let i = totalLines - 1; i >= Math.floor(totalLines * 0.6); i--) {
    const lower = lines[i].toLowerCase();
    const isSigMarker = lower.indexOf('hormat') >= 0 || lower.indexOf('tanda tangan') >= 0 ||
      lower.indexOf('kepala') >= 0 || lower.indexOf('direktur') >= 0 ||
      lower.indexOf('ketua') >= 0 || lower.indexOf('sekretaris') >= 0 ||
      /ditetapkan\s+di/i.test(lines[i]) || /ditandatangani/i.test(lines[i]);
    if (!isSigMarker) continue;

    let sigStart = i;
    for (let k = i - 1; k >= Math.max(0, i - 3); k--) {
      const prev = lines[k].trim();
      if (!prev || /(?:kepala|direktur|ketua|sekretaris|jenderal|gubernur|bupati|walikota|menteri)\b/i.test(prev)) {
        sigStart = k;
      } else {
        break;
      }
    }
    return { start: sigStart, end: totalLines, lines: lines.slice(sigStart) };
  }
  return { start: 0, end: totalLines, lines: [] };
}

function peFindHeaderEnd_(lines, totalLines) {
  const scanLimit = Math.min(totalLines, Math.ceil(totalLines * 0.35));
  const salutationRe = /^(?:yth|kepada|kpd|dengan\s+hormat|menindaklanjuti|sehubungan|merujuk|berdasarkan)\b/i;
  let headerEnd = 0;

  for (let j = 0; j < scanLimit; j++) {
    const line = lines[j].trim();
    if (salutationRe.test(line)) break;
    if (/nomor|no\.|perihal|hal\s*:/i.test(line)) headerEnd = j + 1;
  }

  if (headerEnd > 0) return headerEnd;

  let salutationIndex = -1;
  for (let j = 0; j < scanLimit; j++) {
    if (salutationRe.test(lines[j].trim())) {
      salutationIndex = j;
      break;
    }
  }
  return salutationIndex > 0 ? salutationIndex : Math.min(totalLines, 10);
}

function peAnalyzeStructure_(text) {
  const lines = peGetLines_(text);
  const totalLines = lines.length;
  const signature = peFindSignatureBlock_(lines, totalLines);
  const headerEnd = peFindHeaderEnd_(lines, totalLines);
  const bodyEnd = signature.lines.length ? signature.start : totalLines;
  const footerStart = Math.max(signature.start, Math.floor(totalLines * 0.9));

  return {
    header: { start: 0, end: headerEnd, lines: lines.slice(0, headerEnd) },
    body: { start: headerEnd, end: bodyEnd, lines: lines.slice(headerEnd, bodyEnd) },
    signature: signature,
    footer: { start: footerStart, end: totalLines, lines: lines.slice(footerStart) }
  };
}

function peClassifyDocumentType_(text, fileName) {
  const combined = (String(text || '') + ' ' + String(fileName || '')).toLowerCase();
  const scores = {};
  const types = Object.keys(PE_DOC_TYPE_KEYWORDS_);

  for (let i = 0; i < types.length; i++) {
    const type = types[i];
    const keywords = PE_DOC_TYPE_KEYWORDS_[type];
    let score = 0;
    for (let j = 0; j < keywords.length; j++) {
      let count = 0;
      let pos = combined.indexOf(keywords[j]);
      while (pos >= 0) {
        count++;
        pos = combined.indexOf(keywords[j], pos + 1);
      }
      score += count * (j < 2 ? 3 : 1);
    }
    if (score > 0) scores[type] = score;
  }

  let bestType = '';
  let bestScore = 0;
  const keys = Object.keys(scores);
  for (let k = 0; k < keys.length; k++) {
    if (scores[keys[k]] > bestScore) {
      bestScore = scores[keys[k]];
      bestType = keys[k];
    }
  }

  return bestScore >= 3 ? bestType : '';
}

function peDetectDirection_(headerText, fullText) {
  const zone = String(headerText || '') + '\n' + String(fullText || '').substring(0, 150);
  return peIsInternalKop_(zone) ? 'keluar' : 'masuk';
}

function peAssembleFields_(extracted, meta) {
  const fields = {};
  if (extracted.nomorSurat) fields.nomor_surat = extracted.nomorSurat;
  if (extracted.kodeKlasifikasi) fields.kode_klasifikasi = extracted.kodeKlasifikasi;
  if (extracted.tanggal) fields.tanggal = extracted.tanggal;
  fields.jenis_naskah = {
    value: meta.direction === 'keluar' ? 'Surat Keluar' : 'Surat Masuk',
    confidence: 0.9
  };

  let uraianFallback = peBuildUraianFallback_(meta.fileName, extracted.nomorSurat);
  if (meta.docType === 'Nota Dinas') {
    if (extracted.uraian && extracted.uraian.value && !/^nota\s+dinas\b/i.test(extracted.uraian.value)) {
      extracted.uraian.value = 'Nota Dinas ' + extracted.uraian.value;
    }
    if (uraianFallback && !/^nota\s+dinas\b/i.test(uraianFallback)) {
      uraianFallback = 'Nota Dinas ' + uraianFallback;
    }
  }

  if (extracted.uraian && extracted.uraian.value) {
    fields.uraian_informasi_item = extracted.uraian;
  } else if (uraianFallback) {
    fields.uraian_informasi_item = { value: uraianFallback, score: 0.4, confidence: 'low', source: 'filename_fallback' };
  }

  if (extracted.klasifikasiAkses) fields.klasifikasi_akses = extracted.klasifikasiAkses;
  if (meta.direction === 'keluar' && meta.docType !== 'Nota Dinas') {
    fields.dari = { value: 'Pusjar SKPP LAN RI', score: 0.99, confidence: 'high', source: 'hardcoded_surat_keluar' };
  } else if (extracted.dari) {
    if (extracted.dari.value) extracted.dari.value = peApplyAliases_(extracted.dari.value);
    fields.dari = extracted.dari;
  }

  if (extracted.kepada) {
    if (extracted.kepada.value) extracted.kepada.value = peApplyAliases_(extracted.kepada.value);
    fields.kepada = extracted.kepada;
  }
  if (extracted.tandaTangan) fields.tanda_tangan = { value: extracted.tandaTangan, score: 0.6, confidence: 'medium' };
  if (extracted.lampiran !== null) fields.lampiran = { value: String(extracted.lampiran), score: 0.8, confidence: 'high' };
  fields.tingkat_perkembangan = extracted.tingkatPerkembangan;

  return fields;
}

function peAnalyzeDocument_(rawText, fileName, context) {
  const startTime = Date.now();
  context = context || {};

  const text = peNormalizeText_(rawText);
  const structure = peAnalyzeStructure_(text);
  const topLines = structure.header.lines.concat(structure.body.lines.slice(0, 12));
  const topText = topLines.join('\n');
  const bottomText = structure.signature.lines.join('\n');
  const optimizedText = topText + '\n\n' + bottomText;

  const direction = peDetectDirection_(structure.header.lines.join('\n'), text);
  const docType = peClassifyDocumentType_(topText, fileName);

  const fields = peAssembleFields_({
    nomorSurat: peExtractNomorSuratScored_(optimizedText, structure, fileName),
    kodeKlasifikasi: peExtractKodeKlasifikasiScored_(optimizedText, structure),
    tanggal: peExtractTanggalScored_(optimizedText, structure),
    uraian: peExtractUraianScored_(topText),
    klasifikasiAkses: peExtractKlasifikasiAksesScored_(topText),
    dari: peExtractDari_(topText, structure, docType),
    kepada: peExtractKepada_(topText),
    tandaTangan: peExtractTandaTangan_(optimizedText, structure),
    lampiran: peExtractLampiran_(topText, structure),
    tingkatPerkembangan: peDetectTingkatPerkembangan_(optimizedText)
  }, { direction: direction, docType: docType, fileName: fileName, context: context });

  return {
    fields: fields,
    rawTextLength: text.length,
    parseDuration: Date.now() - startTime,
    fieldCount: Object.keys(fields).length,
    totalFields: 9,
    documentType: docType,
    documentDirection: direction,
    structure: {
      headerLines: structure.header.lines.length,
      bodyLines: structure.body.lines.length,
      signatureLines: structure.signature.lines.length,
      totalLines: peGetLines_(text).length
    }
  };
}

const ParseEngine = {
  /**
   * Run multi-pass metadata extraction on OCR text.
   * @param {string} rawText - Raw OCR text from document.
   * @param {string} fileName - Original file name.
   * @param {Object} [context] - Optional context ({ activity, subActivity }).
   * @returns {Object} Scored fields, document classification, direction, and structure stats.
   */
  analyze: function (rawText, fileName, context) {
    return peAnalyzeDocument_(rawText, fileName, context);
  },

  /**
   * Normalize OCR text artifacts and line endings.
   * @param {string} raw - Raw OCR text.
   * @returns {string} Cleaned text.
   */
  normalizeText: function (raw) {
    return peNormalizeText_(raw);
  },

  /**
   * Split normalized document text into header, body, signature, and footer zones.
   * @param {string} text - Normalized text.
   * @returns {Object} Zone ranges and line arrays.
   */
  analyzeStructure: function (text) {
    return peAnalyzeStructure_(text);
  },

  /**
   * Classify Indonesian archival document type by weighted keyword frequency.
   * @param {string} text - Document text.
   * @param {string} [fileName] - Original file name.
   * @returns {string} Detected document type or empty string.
   */
  classifyDocumentType: function (text, fileName) {
    return peClassifyDocumentType_(text, fileName);
  },

  /**
   * Detect letter direction ('keluar' for internal LAN RI letterhead, else 'masuk').
   * @param {string} headerText - Document header text.
   * @param {string} fullText - Full document text.
   * @returns {string} 'keluar' or 'masuk'.
   */
  detectDirection: function (headerText, fullText) {
    return peDetectDirection_(headerText, fullText);
  }
};
