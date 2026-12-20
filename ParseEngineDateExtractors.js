'use strict';

/**
 * ParseEngineDateExtractors — Scored date extraction for Indonesian archival documents.
 */

const PE_INDONESIAN_MONTHS_ = {
  januari: '01', feb: '02', februari: '02', mar: '03', maret: '03',
  apr: '04', april: '04', mei: '05', may: '05', mel: '05', me1: '05', jun: '06', juni: '06',
  jul: '07', juli: '07', agu: '08', agustus: '08', agst: '08', aug: '08', august: '08',
  sep: '09', sept: '09', september: '09', okt: '10', oktober: '10', oct: '10', october: '10',
  nov: '11', november: '11', des: '12', desember: '12', dec: '12', december: '12'
};

const PE_MONTH_FULL_ = 'Januari|Februari|Maret|April|Mei|Juni|Juli|Agustus|September|Oktober|November|Desember|January|February|March|August|October|December';
const PE_MONTH_ABBR_ = 'Jan|Feb|Mar|Apr|Mei|May|Mel|Me1|Jun|Jul|Agu|Agst|Aug|Sep|Sept|Okt|Oct|Nov|Des|Dec';
const PE_MONTH_ALL_ = PE_MONTH_FULL_ + '|' + PE_MONTH_ABBR_;

function peResolveMonth_(name) {
  return PE_INDONESIAN_MONTHS_[String(name || '').toLowerCase().replace(/\.$/, '')] || null;
}

function peBuildDatePatterns_() {
  return [
    {
      re: new RegExp('(?:Tanggal|Ditetapkan|Ditandatangani|Berangka)[\\s:.,]+(?:[^\\n]{0,20}?)(\\d{1,2})\\s+(' + PE_MONTH_ALL_ + ')\\s+(20[12]\\d)', 'i'),
      score: 0.95
    },
    {
      re: new RegExp('(?:[A-Za-z\\s]+,\\s*)?(\\d{1,2})\\s+(' + PE_MONTH_ALL_ + ')\\s+(20[12]\\d)', 'i'),
      score: 0.85,
      bareDate: true
    },
    {
      re: /(?:Tanggal|Ditetapkan|Ditandatangani)\s*[:.,]?\s*(?:[^\n]{0,10}?)(20[12]\d)[\-\/.](\d{1,2})[\-\/.](\d{1,2})/i,
      score: 0.9
    },
    {
      re: new RegExp('(?:^|\\n)[ \\t]*[A-Za-z][A-Za-z. ]{1,24},[ \\t]*(\\d{1,2})\\s+(' + PE_MONTH_ALL_ + ')\\s+(20[12]\\d)', 'i'),
      score: 0.8
    }
  ];
}

function peParseDateMatch_(match) {
  if (!match || !match[1] || !match[2] || !match[3]) return null;
  if (match[1].length === 4) {
    return [match[1], pePad2_(match[2]), pePad2_(match[3])].join('-');
  }
  const month = peResolveMonth_(match[2]);
  return month ? [match[3], month, pePad2_(match[1])].join('-') : null;
}

function peExtractTanggalScored_(text, structure) {
  const candidates = [];
  const patterns = peBuildDatePatterns_();
  const searchZones = [
    { text: structure.header.lines.join('\n'), bonus: 1.8 },
    { text: structure.signature.lines.join('\n'), bonus: 1.0 },
    { text: structure.body.lines.join('\n'), bonus: 0.8 }
  ];

  for (let z = 0; z < searchZones.length; z++) {
    const zone = searchZones[z];
    for (let i = 0; i < patterns.length; i++) {
      const pattern = patterns[i];
      if (zone.keywordOnly && pattern.bareDate) continue;
      const match = zone.text.match(pattern.re);
      if (!match) continue;
      const dateVal = peParseDateMatch_(match);
      if (dateVal) {
        const indexInFullText = text.indexOf(match[0]);
        const posBonus = peGetPositionBonus_(text, indexInFullText);
        candidates.push({
          value: dateVal,
          score: pattern.score * zone.bonus * posBonus,
          source: 'keyword_tanggal_' + i,
          zone: z
        });
      }
    }
  }

  return peRankCandidates_(candidates, true);
}
