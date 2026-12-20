'use strict';

/**
 * ParseEngineNormalize — Text preprocessing, institution alias expansion,
 * candidate ranking, and shared normalization helpers for ParseEngine.
 */

const PE_NL_ = String.fromCharCode(10);

/** @type {Array<[RegExp, string]>} */
const PE_OCR_FIXES_ = [
  [/[\u200B-\u200D\uFEFF]/g, ''],
  [/\r\n/g, PE_NL_],
  [/[ \t]{2,}/g, ' '],
  [new RegExp('(?:' + PE_NL_ + '){4,}', 'g'), PE_NL_ + PE_NL_ + PE_NL_],
  [/\u2018|\u2019/g, "'"],
  [/\u201C|\u201D/g, '"'],
  [/\u2013|\u2014/g, '-'],
  [/\u00A0/g, ' '],
  [/\u2026/g, '...'],
  [/[|]/g, 'I'],
  [/\u2022|\u25CF/g, '-']
];

const PE_INSTITUTION_ALIASES_ = [
  { re: /\bpusat\s+pembelajaran\s+dan\s+strat[a-z]*egi\s+kebijakan\s+(?:pengembangan\s+kompetensi|pelayanan\s+publik)?\b/ig, replace: 'Pusjar SKPP' },
  { re: /\blembaga\s+administrasi\s+negara(?:\s+republik\s+indonesia)?\b/ig, replace: 'LAN RI' },
  { re: /\bkajian\s+manajemen\s+pemerintahan\b/ig, replace: 'KMP' },
  { re: /\bkajian\s+hukum\s+administrasi\s+negara\b/ig, replace: 'KHAN' },
  { re: /\bpengembangan\s+kompetensi\s+dan\s+pemetaan\s+(?:asn|aparatur\s+sipil\s+negara)\b/ig, replace: 'PKASN' },
  { re: /\bpusat\s+inovasi\s+administrasi\s+negara\b/ig, replace: 'PIAN' },
  { re: /\bpusat\s+pembinaan\s+analis\s+kebijakan\b/ig, replace: 'Pusbin AK' },
  { re: /\bpusat\s+data\s+dan\s+informasi\b/ig, replace: 'Pusdatin' },
  { re: /\bpusat\s+kajian\s+dan\s+pendidikan\s+dan\s+pelatihan\s+aparatur\b/ig, replace: 'PKP2A' },
  { re: /\bsekolah\s+tinggi\s+ilmu\s+administrasi\b/ig, replace: 'STIA' },
  { re: /\bpusat\s+pelatihan\s+dasar\s+dan\s+core\s+values\s+asn\b/ig, replace: 'Puslatsar' },
  { re: /\bsekretaris\s+jenderal\b/ig, replace: 'Sekjen' },
  { re: /\bsekretaris\s+daerah\b/ig, replace: 'Sekda' },
  { re: /\bpemerintah\s+provinsi\b/ig, replace: 'Pemprov' },
  { re: /\bpemerintah\s+kabupaten\b/ig, replace: 'Pemkab' },
  { re: /\bpemerintah\s+kota\b/ig, replace: 'Pemkot' },
  { re: /\bkementerian\s+pendayagunaan\s+aparatur\s+negara\s+dan\s+reformasi\s+birokrasi\b/ig, replace: 'KemenPAN-RB' },
  { re: /\bbadan\s+kepegawaian\s+negara\b/ig, replace: 'BKN' }
];

const PE_INTERNAL_KOP_RE_ = /Lembaga\s+Administrasi\s+Negara/i;

function peNormalizeText_(raw) {
  let text = String(raw || '');
  for (let i = 0; i < PE_OCR_FIXES_.length; i++) {
    text = text.replace(PE_OCR_FIXES_[i][0], PE_OCR_FIXES_[i][1]);
  }
  return text;
}

function peApplyAliases_(text) {
  let result = String(text || '');
  for (let i = 0; i < PE_INSTITUTION_ALIASES_.length; i++) {
    result = result.replace(PE_INSTITUTION_ALIASES_[i].re, PE_INSTITUTION_ALIASES_[i].replace);
  }
  return result;
}

function peGetLines_(text) {
  return String(text || '').split('\n');
}

function peIsInternalKop_(text) {
  return PE_INTERNAL_KOP_RE_.test(String(text || ''));
}

function pePad2_(value) {
  if (value === null || value === undefined) return '00';
  const text = String(value).trim();
  if (!text) return '00';
  return text.length === 1 ? '0' + text : text;
}

function peCleanValue_(value) {
  return String(value || '')
    .replace(/\s+/g, ' ')
    .replace(/^_+|_+$/g, '')
    .replace(/\s*[.:\-]+$/, '')
    .trim()
    .slice(0, 260);
}

function peGetPositionBonus_(text, index) {
  if (index < 0) return 1.0;
  const totalLen = text.length;
  if (totalLen === 0) return 1.0;
  const ratio = index / totalLen;
  if (ratio < 0.1) return 1.4;
  if (ratio < 0.3) return 1.2;
  if (ratio < 0.5) return 1.0;
  return 0.9;
}

function peRankCandidates_(candidates, deduplicate) {
  if (!candidates || candidates.length === 0) return null;

  candidates.sort(function (a, b) { return b.score - a.score; });

  if (deduplicate) {
    const seen = {};
    const unique = [];
    for (let i = 0; i < candidates.length; i++) {
      const key = candidates[i].value.toLowerCase();
      if (!seen[key]) {
        seen[key] = true;
        unique.push(candidates[i]);
      }
    }
    candidates = unique;
  }

  const best = candidates[0];
  return {
    value: best.value,
    score: Math.round(best.score * 100) / 100,
    confidence: best.score >= 0.7 ? 'high' : best.score >= 0.4 ? 'medium' : 'low',
    source: best.source,
    candidateCount: candidates.length
  };
}
