'use strict';

/**
 * ParseEngineHeaderExtractors — Scored extractors for header/classification fields:
 * nomor surat, kode klasifikasi, uraian (perihal), and klasifikasi akses.
 */

const PE_AKSES_PATTERNS_ = [
  { re: /(?:bersifat|sifat)\s*[:.]?\s*rahasia/i, value: 'Rahasia', score: 0.95 },
  { re: /(?:bersifat|sifat)\s*[:.]?\s*terbatas/i, value: 'Terbatas', score: 0.9 },
  { re: /(?:bersifat|sifat)\s*[:.]?\s*(?:biasa|umum|terbuka)/i, value: 'Terbuka', score: 0.9 },
  { re: /klasifikasi\s*(?:akses)?\s*[:.]?\s*rahasia/i, value: 'Rahasia', score: 0.95 },
  { re: /klasifikasi\s*(?:akses)?\s*[:.]?\s*terbatas/i, value: 'Terbatas', score: 0.9 },
  { re: /klasifikasi\s*(?:akses)?\s*[:.]?\s*(?:biasa|umum|terbuka)/i, value: 'Terbuka', score: 0.9 },
  { re: /sifat\s+dokumen\s*[:.]?\s*rahasia/i, value: 'Rahasia', score: 0.95 },
  { re: /sifat\s+dokumen\s*[:.]?\s*terbatas/i, value: 'Terbatas', score: 0.9 },
  { re: /sifat\s+dokumen\s*[:.]?\s*(?:biasa|umum|terbuka)/i, value: 'Terbuka', score: 0.9 },
  { re: /tingkat\s*akses\s*[:.]?\s*rahasia/i, value: 'Rahasia', score: 0.9 },
  { re: /tingkat\s*akses\s*[:.]?\s*terbatas/i, value: 'Terbatas', score: 0.85 },
  { re: /tidak\s+untuk\s+(?:disebarluaskan|umum|publik)/i, value: 'Terbatas', score: 0.7 },
  { re: /untuk\s+kalangan\s+terbatas/i, value: 'Terbatas', score: 0.75 },
  { re: /dokumen\s+(?:negara|resmi)\s+rahasia/i, value: 'Rahasia', score: 0.8 },
  { re: /\bRAHASIA\b/, value: 'Rahasia', score: 0.5 },
  { re: /\bTERBATAS\b/, value: 'Terbatas', score: 0.45 },
  { re: /\bBIASA\b|\bTERBUKA\b|\bUMUM\b/, value: 'Terbuka', score: 0.4 }
];

const PE_URAIAN_STOP_ = '\\b(?:Ke(?:pada)?|Kode|Klasifikasi|Sifat|Sehubungan|Lampiran|Yth|Nomor|Tanggal|Perihal|Hal|Lamp|Isi|Dengan)\\b';

const PE_NOMOR_PATTERNS_ = [
  { re: /(?:No(?:mor)?)\s*[:.\s]+.*?\n\s*([A-Z0-9][A-Z0-9.\/\-]{3,}\/[A-Z0-9.\/\-]+)/i, score: 0.97 },
  { re: /(?:No(?:mor)?)\s*[:.\s]+\s*([A-Z0-9][A-Z0-9.\/\-]+(?:\/[A-Z0-9.\-]+)*\/[12]\d{3}(?:\/[A-Z0-9.\-]+)?)/i, score: 0.95 },
  { re: /(?:No(?:mor)?)\s*[:.\s]+\s*([A-Z0-9][A-Z0-9.\/\-]+\/[A-Z0-9.\/\-]+)/i, score: 0.85 },
  { re: /(?:No(?:mor)?)\s*[:.\s]+\s*(\d{1,6})\s+Tahun\s+(20[12]\d)/i, score: 0.9 },
  { re: /\b(?:SK|SP|ST|SE)[\s\/\-:.]+(\d+[\-\/][A-Z0-9.\/\-]+(?:\/[12]\d{3})?(?:\/[A-Z0-9.\-]+)?)/i, score: 0.88 },
  { re: /(?:Surat\s+(?:Keputusan|Perintah|Tugas|Edaran))[\s\/\-:.]+([A-Z0-9][A-Z0-9.\/\-]+(?:\/[12]\d{3})?(?:\/[A-Z0-9.\-]+)?)/i, score: 0.88 },
  { re: /(?:No(?:mor)?)\s*[:.\-\s_]+\s*([A-Z0-9][A-Z0-9.\-\s_]+?[\-\s_][12]\d{3})\b/i, score: 0.85, isSpaceFormat: true },
  { re: /(?:^|\n)\s*([A-Z0-9][A-Z0-9.\/\-]{3,}\/[A-Z0-9.\/\-]+)\s*(?:\n|$)/i, score: 0.82 }
];

const PE_KODE_PATTERNS_ = [
  { re: /(?:Kode|Klasifikasi)\s*[:.\s]+\s*([A-Z]{1,4}\.\d{2}(?:\.\d{1,2})?|\d{3}\.\d{1,3}(?:\.\d{1,3})*)/i, score: 0.95 },
  { re: /Kode\s+Klasifikasi\s*[:.\s]+\s*([A-Z]{1,4}\.\d{2}(?:\.\d{1,2})?|\d{3}\.\d{1,3}(?:\.\d{1,3})*)/i, score: 0.98 },
  { re: /\b([A-Z]{1,4}\.\d{2}(?:\.\d{1,2})?|\d{3}\.\d{1,3}(?:\.\d{1,3})*)\b/i, score: 0.7 }
];

function peExtractNomorSuratScored_(text, structure, fileName) {
  const candidates = [];
  const searchZones = [
    { text: structure.header.lines.join('\n'), bonus: 1.3 },
    { text: text.substring(0, Math.floor(text.length * 0.3)), bonus: 1.0 },
    { text: String(fileName || ''), bonus: 1.5 }
  ];

  for (let z = 0; z < searchZones.length; z++) {
    const zone = searchZones[z];
    for (let i = 0; i < PE_NOMOR_PATTERNS_.length; i++) {
      const pattern = PE_NOMOR_PATTERNS_[i];
      const match = zone.text.match(pattern.re);
      if (!match || !match[1]) continue;
      let value = match[1].replace(/\s+/g, ' ').trim();
      if (value.indexOf('/') >= 0 || /\d+\s+Tahun/i.test(value) || pattern.isSpaceFormat) {
        if (pattern.isSpaceFormat) value = value.replace(/[\s_]+/g, '/');
        candidates.push({
          value: value,
          score: pattern.score * zone.bonus,
          source: 'keyword_nomor_' + i,
          zone: z
        });
      }
    }
  }

  return peRankCandidates_(candidates);
}

function peExtractKodeKlasifikasiScored_(text, structure) {
  const candidates = [];
  const headerText = structure.header.lines.join('\n');

  for (let i = 0; i < PE_KODE_PATTERNS_.length; i++) {
    const pattern = PE_KODE_PATTERNS_[i];
    const match = headerText.match(pattern.re);
    if (!match || !match[1]) continue;
    const value = match[1].toUpperCase().trim();
    if (/^[A-Z]{1,4}\.\d{2}/.test(value) || /^\d{3}/.test(value)) {
      candidates.push({
        value: value,
        score: pattern.score * 1.3,
        source: 'keyword_kode_' + i,
        zone: 0
      });
    }
  }

  return peRankCandidates_(candidates);
}

function peTrimUraianCandidate_(rawValue) {
  let value = peCleanValue_(rawValue);
  const cutIdx = value.search(/\s+(?:Kode|Klasifikasi|Sifat|Sehubungan|Lampiran)\s*[:.]?\s/i);
  if (cutIdx > 0) value = value.slice(0, cutIdx).trim();
  if (value.length > 140) {
    value = value.slice(0, 140);
    const sp = value.lastIndexOf(' ');
    if (sp > 80) value = value.slice(0, sp);
    value = value.trim().replace(/\s*[.:\-]+$/, '');
  }
  return value;
}

function peExtractUraianScored_(text) {
  const candidates = [];
  const upperHalfText = text.split('\n').slice(0, 14).join('\n');
  const patterns = [
    { re: new RegExp('(?:Perihal|Hal)\\s*[:.]?\\s*(.+?)(?=\\n' + PE_URAIAN_STOP_ + '|\\n\\n|$)', 'is'), score: 0.95, zone: upperHalfText },
    { re: /(?:Perihal|Hal)\s*[:.]?\s*(.+)/i, score: 0.85, zone: upperHalfText },
    { re: /\bTentang\s+(.+?)(?=\n|$)/i, score: 0.8, zone: text }
  ];

  for (let i = 0; i < patterns.length; i++) {
    const pattern = patterns[i];
    const match = pattern.zone.match(pattern.re);
    if (!match || !match[1]) continue;
    const value = peTrimUraianCandidate_(match[1]);
    if (value.length >= 5) {
      candidates.push({
        value: value,
        score: pattern.score,
        source: 'keyword_uraian_' + i,
        zone: 0
      });
    }
  }

  return peRankCandidates_(candidates, true);
}

function peExtractKlasifikasiAksesScored_(text) {
  const candidates = [];
  for (let i = 0; i < PE_AKSES_PATTERNS_.length; i++) {
    const pat = PE_AKSES_PATTERNS_[i];
    if (pat.re.test(text)) {
      candidates.push({ value: pat.value, score: pat.score, source: 'akses_pattern_' + i, zone: 0 });
    }
  }
  return peRankCandidates_(candidates);
}

function peDetectTingkatPerkembangan_(optimizedText) {
  const pat1 = /dokumen\s+ini\s+telah\s+ditandatangani\s+secara\s+elektronik\s+menggunakan\s+sertifikat\s+elektronik/i;
  const pat2 = /ditandatangani\s+secara\s+elektronik\s+menggunakan\s+sertifikat/i;
  if (pat1.test(optimizedText) || pat2.test(optimizedText)) {
    return { value: 'Asli', score: 0.99, confidence: 'high', source: 'electronic_signature_detection' };
  }
  return { value: 'Salinan', score: 0.99, confidence: 'high', source: 'default_salinan' };
}

function peBuildUraianFallback_(fileName, nomorSurat) {
  let uraianFallback = String(fileName || '')
    .replace(/\.[a-z0-9]+$/i, '')
    .replace(/[_-]+/g, ' ')
    .replace(/^\d{14,}\.?\s*(?:\([^)]+\)\s*)?/, '')
    .replace(/^\d{1,3}\.?\s*(?:\([^)]+\)\s*)?/, '');

  if (nomorSurat && nomorSurat.value) {
    const escNomor = nomorSurat.value.replace(/[-\/\\^$*+?.()|[\]{}]/g, '\\$&').replace(/\//g, '[\\s\\/\\-_]+');
    uraianFallback = uraianFallback.replace(new RegExp('(?:No(?:mor)?\\s*[:.]?\\s*)?' + escNomor, 'i'), '');
  }

  return uraianFallback.replace(/\s+/g, ' ').trim();
}
