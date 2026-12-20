'use strict';

/**
 * ParseEnginePartyExtractors — Scored extractors for sender (dari),
 * recipient (kepada), signer (tanda tangan), and attachment count (lampiran).
 */

function peIsKopCandidateLine_(line) {
  if (line.length < 10) return false;
  if (/^(NOMOR|NO\.|PERIHAL|HAL|LAMPIRAN|TANGGAL|YTH|KEPADA|SIFAT)/i.test(line)) return false;
  if (/[\d/.\-]{7,}/.test(line)) return false;
  if (/(?:Januari|Februari|Maret|April|Mei|Juni|Juli|Agustus|September|Oktober|November|Desember)\s+\d{4}/i.test(line)) return false;
  if (line.length < 40 && (line.includes('@') || /www\.|http|telp|fax|email|jalan|jln/i.test(line))) return false;
  return true;
}

function peExtractDari_(text, structure, docType) {
  const candidates = [];
  const headerText = structure.header.lines.join('\n');
  const sigText = structure.signature.lines.join('\n');

  if (docType !== 'Nota Dinas' && peIsInternalKop_(headerText)) {
    candidates.push({ value: 'Pusjar SKPP LAN RI', score: 0.95, source: 'internal_kop_rule', zone: 0 });
  }

  const headerLines = structure.header.lines;
  for (let i = 0; i < Math.min(headerLines.length, 10); i++) {
    const line = headerLines[i].trim();
    if (!peIsKopCandidateLine_(line)) continue;
    const isUpper = line === line.toUpperCase();
    candidates.push({
      value: line,
      score: (isUpper ? 0.6 : 0.55) - (i * 0.05),
      source: 'kop_line_' + i,
      zone: 0
    });
  }

  const dari = text.match(/(?:Dari|Pengirim|Asal)\s*[:.]?\s*(.+?)(?=\s+(?:Hal|Perihal|Tanggal|Yth|Nomor|Sifat|Lampiran)\b|\n|$)/i);
  if (dari && dari[1]) {
    candidates.push({ value: peCleanValue_(dari[1]), score: 0.85, source: 'dari_pattern', zone: 0 });
  }

  const sigMatch = sigText.match(/(?:Bupati|Gubernur|Walikota|Menteri|Panglima|Kapolri|Camat|Lurah|Kades|Kepala|Direktur|Ketua|Sekretaris|Rektor|Dekan|Wakil)\s+[\w\s]+/i);
  if (sigMatch) {
    candidates.push({ value: peCleanValue_(sigMatch[0]), score: 0.5, source: 'signature_jabatan', zone: 2 });
  }

  return peRankCandidates_(candidates);
}

function peCleanKepada_(value) {
  return peCleanValue_(value).replace(/\s+di\s+tempat\.?$/i, '').trim();
}

function peExtractKepadaFromLines_(text, candidates) {
  const lines = text.split('\n').map(function (s) { return s.trim(); });
  for (let i = 0; i < lines.length; i++) {
    if (!/(?:^|\s)(?:kepada|kpd)(?:\s+.*)?$/i.test(lines[i]) && !/^yth\.?\s*[:.]?\s*$/i.test(lines[i])) continue;
    const rest = lines[i]
      .replace(/^(?:kepada|kpd)\s*(?:yth\.?)?\s*[:.]?\s*/i, '')
      .replace(/^yth\.?\s*[:.]?\s*/i, '')
      .trim();
    if (rest.length >= 3 && !/^(yth|kepada|kpd)\.?$/i.test(rest)) {
      candidates.push({ value: peCleanKepada_(rest), score: 0.92, source: 'kepada_line', zone: 0 });
      return;
    }
    for (let j = i + 1; j < Math.min(lines.length, i + 4); j++) {
      const cand = lines[j];
      if (!cand) continue;
      if (/\b(?:januari|februari|maret|april|mei|juni|juli|agustus|september|oktober|november|desember)\b/i.test(cand) && /\d{4}/.test(cand)) continue;
      if (/^(di\s+tempat|perihal|hal|nomor|kode|sifat)\b/i.test(cand)) continue;
      candidates.push({ value: peCleanKepada_(cand), score: 0.92, source: 'kepada_next_line', zone: 0 });
      return;
    }
    return;
  }
}

function peExtractKepada_(text) {
  const candidates = [];

  const kepada = text.match(/(?:Kepada|Kpd)[ \t]*[:.]?[ \t]*([^\n]+)/i);
  if (kepada && kepada[1]) {
    candidates.push({ value: peCleanKepada_(kepada[1]), score: 0.85, source: 'kepada', zone: 0 });
  }

  const yth = text.match(/Yth\.?[ \t]*[:.]?[ \t]*([^\n]+)/i);
  if (yth && yth[1]) {
    candidates.push({ value: peCleanKepada_(yth[1]), score: 0.8, source: 'yth', zone: 0 });
  }

  const kepYth = text.match(/(?:Kepada|Kpd)[ \t]+Yth\.?[ \t]*[:.]?[ \t]*([^\n]+)/i);
  if (kepYth && kepYth[1]) {
    candidates.push({ value: peCleanKepada_(kepYth[1]), score: 0.9, source: 'kepada_yth', zone: 0 });
  }

  peExtractKepadaFromLines_(text, candidates);
  return peRankCandidates_(candidates);
}

function peExtractTandaTangan_(text, structure) {
  const sigLines = structure.signature.lines;
  if (sigLines.length === 0) return null;

  const result = { jabatan: '', nama: '', nip: '' };
  const jabRe = /(?:Kepala|Direktur|Ketua|Sekretaris|Rektor|Dekan|Wakil|Manager|Manajer|Camat|Lurah|Bupati|Walikota|Gubernur|Plt\.?|Pjs\.?)\s+[\w\s.]+/i;

  for (let i = 0; i < sigLines.length; i++) {
    const jabMatch = sigLines[i].trim().match(jabRe);
    if (!jabMatch) continue;
    result.jabatan = peCleanValue_(jabMatch[0]);
    for (let j = i + 2; j < Math.min(i + 6, sigLines.length); j++) {
      const nameLine = sigLines[j].trim();
      if (nameLine.length > 2 && nameLine.length < 80 &&
          !/^(NIP|NI[Pp]\.?\s)/i.test(nameLine) &&
          !/^(ttd|tandatangan|tanda\s+tangan)/i.test(nameLine) &&
          /^[A-Z]/.test(nameLine)) {
        result.nama = peCleanValue_(nameLine.replace(/[.,]+$/, ''));
        break;
      }
    }
    break;
  }

  const nipMatch = text.match(/(?:NIP|NI[Pp]\.?)\s*[:.]?\s*(\d{10,})/i);
  if (nipMatch) {
    result.nip = nipMatch[1].trim();
  }

  return (result.jabatan || result.nama) ? result : null;
}

function peExtractLampiran_(text, structure) {
  const headerText = structure.header.lines.join('\n');
  const match = headerText.match(/(?:Lampiran|Lamp)\s*[:.]?\s*(\d+)\s*(?:lembar|berkas|dokumen|halaman|eksemplar|lembar|copy)?/i);
  if (match && match[1]) return parseInt(match[1], 10);
  const match2 = headerText.match(/(?:Lampiran|Lamp)\s*[:.]?\s*(\d+)/i);
  if (match2 && match2[1]) return parseInt(match2[1], 10);
  return null;
}
