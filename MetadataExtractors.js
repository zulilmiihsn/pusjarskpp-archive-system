'use strict';

const _MONTH_NAMES = {
  januari: '01', februari: '02', maret: '03', april: '04',
  mei: '05', juni: '06', juli: '07', agustus: '08',
  september: '09', oktober: '10', november: '11', desember: '12'
};
const _MONTH_RE = 'Januari|Februari|Maret|April|Mei|Juni|Juli|Agustus|September|Oktober|November|Desember';

/**
 * Extract official letter number from document text.
 * @param {string} text
 * @return {string}
 */
function extractNomorSurat_(text) {
  const str = String(text || '');
  const patterns = [
    // 0. "Nomor : B-123/DL.01/2026" or "No. 123/ABC/2026" (most explicit, highest priority)
    /(?:No(?:mor)?\.?)\s*[:.]?\s*([A-Z0-9][A-Z0-9.\/\-]+(?:\/[A-Z0-9.\-]+)+\/[12]\d{3}(?:\/[A-Z0-9.\-]+)?)/i,
    // 1. "No: 113/PDP" (explicit No: but without year)
    /(?:No(?:mor)?\.?)\s*[:.]\s*([A-Z0-9][A-Z0-9.\/\-]+(?:\/[A-Z0-9.\-]+)+)/i,
    // 2. Letter prefix: "B-123/DL.01/2026", "SP-456/KP.02/2025"
    /\b([A-Z]{1,3}-\d{1,6}(?:\/[A-Z0-9.]+)+\/[12]\d{3}(?:\/[A-Z0-9.\-]+)?)/i,
    // 3. Pure numeric segments with year: "123/DL.01/2026", "01/02/03/2026"
    /\b(\d{1,6}\/[A-Z0-9.\/\-]+\/[12]\d{3}(?:\/[A-Z0-9.\-]+)?)/i,
    // 4. Formal: "Nomor 45 Tahun 2025"
    /(?:No(?:mor)?\.?)\s*[:.]?\s*(\d{1,6})\s+Tahun\s+(\d{4})/i,
    // 5. Space/dash separated filename format with year
    /(?:No(?:mor)?)\s*[:.\-\s_]+\s*([A-Z0-9][A-Z0-9.\-\s_]+?[\-\s_][12]\d{3})\b/i,
    // 6. Strict Uppercase/Number without Year (e.g. 113/PDP, B-417/BKPSDM) - Case SENSITIVE
    new RegExp('\\b((?:[A-Z]{1,3}-\\d{1,6}|\\d{1,6})\\/[A-Z0-9.\\-]+(?:\\/[A-Z0-9.\\-]+)*)\\b')
  ];
  for (let i = 0; i < patterns.length; i++) {
    const match = str.match(patterns[i]);
    if (match) {
      if (i === 4) return match[1] + '/Tahun/' + match[2];
      if (i === 5) return match[1].replace(/[\s_]+/g, '/').trim();
      return match[1].replace(/\s+/g, ' ').trim();
    }
  }
  return '';
}

/**
 * Extract classification code (e.g. KP.01.02 or 400.1.2) from text.
 * @param {string} text
 * @return {string}
 */
function extractKodeKlasifikasi_(text) {
  const str = String(text || '');
  const ctx = str.match(/(?:Kode|Klasifikasi)\s*[:.]?\s*([A-Z]{1,4}\.\d{2}(?:\.\d{1,2})?)/i);
  if (ctx) return ctx[1].toUpperCase().trim();
  const raw = str.match(/\b([A-Z]{1,4}\.\d{2}(?:\.\d{1,2})?|\d{3}\.\d{1,3}(?:\.\d{1,3})*)\b/);
  return raw ? raw[1].trim() : '';
}

/**
 * Extract primary document date prioritizing header lines before salutation/body.
 * @param {string} text
 * @return {string} ISO date YYYY-MM-DD or empty string
 */
function extractDate_(text) {
  const str = String(text || '');
  const lines = str.split('\n');
  const headerLines = [];
  for (let i = 0; i < Math.min(lines.length, 30); i++) {
    const line = lines[i].trim();
    if (/^(?:yth|kepada|kpd|dengan\s+hormat|menindaklanjuti|sehubungan|merujuk|berdasarkan)\b/i.test(line)) {
      break;
    }
    headerLines.push(lines[i]);
  }
  const headerText = headerLines.join('\n');
  const date = extractDateFromText_(headerText);
  if (date) return date;
  return extractDateFromText_(str);
}

/**
 * Extract ISO-formatted date from a text snippet using contextual and Indonesian date patterns.
 * @param {string} str
 * @return {string}
 */
function extractDateFromText_(str) {
  const ctxRe = new RegExp(
    '(?:tanggal|ditetapkan|ditandatangani)\\D{0,20}?' +
    '(?:' +
      '(\\d{1,2})\\s+(' + _MONTH_RE + ')\\s+(20\\d{2})' +
      '|(20\\d{2})[-/.](\\d{1,2})[-/.](\\d{1,2})' +
    ')', 'i');
  const ctx = str.match(ctxRe);
  if (ctx) {
    if (ctx[1] && ctx[2] && ctx[3]) {
      return [ctx[3], _MONTH_NAMES[ctx[2].toLowerCase()], pad2_(ctx[1])].join('-');
    }
    if (ctx[4] && ctx[5] && ctx[6]) {
      return [ctx[4], pad2_(ctx[5]), pad2_(ctx[6])].join('-');
    }
  }
  const iso = str.match(/\b(20\d{2})[-/.](\d{1,2})[-/.](\d{1,2})\b/);
  if (iso) return [iso[1], pad2_(iso[2]), pad2_(iso[3])].join('-');
  const idRe = new RegExp('\\b(\\d{1,2})\\s+(' + _MONTH_RE + ')\\s+(20\\d{2})\\b', 'i');
  const id = str.match(idRe);
  if (id) return [id[3], _MONTH_NAMES[id[2].toLowerCase()], pad2_(id[1])].join('-');
  const myRe = new RegExp('\\b(' + _MONTH_RE + ')\\s+(20\\d{2})\\b', 'i');
  const my = str.match(myRe);
  if (my) return [my[2], _MONTH_NAMES[my[1].toLowerCase()], '01'].join('-');
  const dmy = str.match(/\b(\d{1,2})[.\-](\d{1,2})[.\-](20\d{2})\b/);
  if (dmy) return [dmy[3], pad2_(dmy[2]), pad2_(dmy[1])].join('-');
  return '';
}

/**
 * Infer document development level ('Asli' or 'Salinan') from filename.
 * @param {string} name
 * @return {string}
 */
function extractTingkatPerkembangan_(name) {
  const text = String(name || '').toLowerCase();
  // Hanya 2 tingkat: Asli (default/elektronik) dan Salinan (turunan/copy/cetak).
  if (text.indexOf('salinan') >= 0 || text.indexOf('copy') >= 0 || text.indexOf('cetak') >= 0) return 'Salinan';
  if (text.indexOf('asli') >= 0 || text.indexOf('srikandi') >= 0) return 'Asli';
  return '';
}

/**
 * Extract security/access classification ('Rahasia', 'Terbatas', or 'Terbuka') from text.
 * @param {string} text
 * @return {string}
 */
function extractKlasifikasiAkses_(text) {
  const str = String(text || '');
  const upper = str.toUpperCase();
  const ctx = str.match(/(?:bersifat|klasifikasi\s*akses|tingkat\s*akses|sifat\s*dokumen)\s*[:.]?\s*(Rahasia|Terbatas|Biasa|Terbuka|Umum)/i);
  if (ctx) {
    const val = ctx[1].toLowerCase();
    if (val === 'rahasia') return 'Rahasia';
    if (val === 'terbatas') return 'Terbatas';
    return 'Terbuka';
  }
  if (upper.indexOf('RAHASIA') >= 0) return 'Rahasia';
  if (upper.indexOf('TERBATAS') >= 0) return 'Terbatas';
  if (upper.indexOf('TERBUKA') >= 0 || upper.indexOf('UMUM') >= 0 || upper.indexOf('BIASA') >= 0) return 'Terbuka';
  return '';
}

/**
 * Extract item description (uraian) from text, falling back to cleaned source filename.
 * @param {string} text
 * @param {string} sourceName
 * @param {ArchiveActivity} activity
 * @param {ArchiveSubActivity} subActivity
 * @return {string}
 */
function extractUraian_(text, sourceName, activity, subActivity) {
  const str = String(text || '');
  const perihal = str.match(/(?:Perihal|Hal)\s*[:.]?\s*(.+?)(?=\n(?:Ke(?:pada)?|Lampiran|Yth|Nomor|Tanggal|$)|\n\n|$)/is);
  if (perihal && perihal[1].trim().length > 3) return cleanUraian_(perihal[1]);
  const perihalSimple = str.match(/(?:Perihal|Hal)\s*[:.]?\s*(.+)/i);
  if (perihalSimple && perihalSimple[1].trim().length > 3) return cleanUraian_(perihalSimple[1]);
  const tentang = str.match(/\b[Tt]entang\s+(.+?)(?=\n|$)/);
  if (tentang && tentang[1].trim().length > 3) return cleanUraian_(tentang[1]);
  const cleanedName = String(sourceName || '')
    .replace(/\.[a-z0-9]+$/i, '')
    .replace(/[_-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (cleanedName) return cleanUraian_(cleanedName);
  return ['Surat', activity.activity_name, subActivity.sub_activity_name].filter(Boolean).join(' - ');
}

/**
 * Normalize whitespace and truncate uraian text to MAX_URAIAN_LENGTH.
 * @param {string} value
 * @return {string}
 */
function cleanUraian_(value) {
  return String(value || '')
    .replace(/\s+/g, ' ')
    .replace(/^_+|_+$/g, '')
    .trim()
    .slice(0, MAX_URAIAN_LENGTH);
}
