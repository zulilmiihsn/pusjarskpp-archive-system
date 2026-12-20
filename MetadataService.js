'use strict';

/**
 * Service for normalizing archive metadata and formatting/parsing archive filenames.
 */
const MetadataService = {
  /**
   * Normalize metadata fields and populate defaults and Drive location hyperlinks.
   * @param {ArchiveMetadata} metadata
   * @param {ArchiveActivity} activity
   * @param {ArchiveSubActivity} subActivity
   * @param {string} sourceName
   * @return {ArchiveMetadata}
   */
  normalize: function (metadata, activity, subActivity, sourceName) {
    const normalized = Object.assign({}, metadata);

    const uraian = String(normalized.uraian_informasi_item || '').trim();
    normalized.uraian_informasi_item = uraian;

    if (normalized.nomor_item_arsip) {
      normalized.nomor_item_arsip = String(normalized.nomor_item_arsip).padStart(2, '0');
    }
    normalized.no_berkas = normalized.no_berkas || resolveSubActivityArchiveNumber_(subActivity, activity);

    normalized.no_laci = normalized.no_laci || '';
    // Paksa No Folder agar selalu sinkron dengan Nomor Item Arsip sesuai permintaan user
    normalized.no_folder = normalized.nomor_item_arsip || '';
    normalized.no_filing_cabinet = normalized.no_filing_cabinet || '';

    // Inject hyperlink metadata supaya SpreadsheetService tahu ini link
    if (activity) {
      normalized._no_filing_cabinet_path = activity.laci_no ? String(activity.laci_no).padStart(2, '0') + '. Laci ' + activity.activity_name : '';
      normalized._no_filing_cabinet_url = activity.laci_folder_id ? 'https://drive.google.com/drive/folders/' + activity.laci_folder_id : '';
    }
    if (subActivity) {
      normalized._no_laci_path = subActivity.sub_activity_name || '';
      normalized._no_laci_url = subActivity.folder_id ? 'https://drive.google.com/drive/folders/' + subActivity.folder_id : '';
    }

    normalized.satuan = normalized.satuan || 'Lembar';
    normalized.tingkat_perkembangan = normalized.tingkat_perkembangan || 'Asli';
    normalized.jumlah = metadata.jumlah !== undefined ? metadata.jumlah : 1;
    normalized.jenis_naskah = normalized.jenis_naskah || 'Surat Masuk';
    normalized.klasifikasi_akses = normalized.klasifikasi_akses || 'Terbuka';
    normalized.lokasi_simpan = normalized.lokasi_simpan || this.buildFinalFileName(normalized, sourceName);
    return normalized;
  },

  buildFinalFileName: buildFinalFileName_
};

/**
 * Construct canonical Drive filename from normalized metadata and source filename extension.
 * @param {ArchiveMetadata} metadata
 * @param {string} sourceName
 * @return {string}
 */
function buildFinalFileName_(metadata, sourceName) {
  const extMatch = String(sourceName || '').match(/\.[a-z0-9]+$/i);
  const ext = extMatch ? extMatch[0].toLowerCase() : '.pdf';
  const item = pad2_(metadata.nomor_item_arsip || '01');
  const tingkat = metadata.tingkat_perkembangan || 'Asli';

  const nomor = String(metadata.nomor_surat || '').trim();
  let uraianStr = String(metadata.uraian_informasi_item || '').trim();
  const kepada = String(metadata.kepada || '').trim();
  const dari = String(metadata.dari || '').trim();

  // Hitung panjang bagian tetap: nomor, kepada, dari, plus separator-separatornya
  // Format target: "[nomor] / [uraianStr]_Kepada [kepada]_Dari [dari]"
  let fixedLength = 0;
  if (nomor) {
    fixedLength += nomor.length;
  }
  if (kepada) {
    fixedLength += (nomor ? 3 : 0) + 8 + kepada.length; // " / " (jika no) + "_Kepada " + kepada
  }
  if (dari) {
    fixedLength += (nomor || kepada ? 1 : 0) + 5 + dari.length; // "_" + "Dari " + dari
  }

  // Budget untuk Uraian adalah total 170 dikurangi fixedLength
  const separatorLength = nomor ? 3 : 0; // " / "
  const maxUraianBudget = 170 - fixedLength - separatorLength;

  if (uraianStr.length > maxUraianBudget) {
    // Potong uraian agar total string pas 170. Sisakan minimal 15 karakter agar tidak kosong
    const limit = Math.max(15, maxUraianBudget - 3);
    uraianStr = uraianStr.slice(0, limit) + '...';
  }

  const baseParts = [];
  if (nomor) baseParts.push(nomor);
  if (uraianStr) baseParts.push(uraianStr);

  let assembled = baseParts.join(' / ');

  if (kepada) assembled += (assembled ? '_' : '') + 'Kepada ' + kepada;
  if (dari) assembled += (assembled ? '_' : '') + 'Dari ' + dari;

  if (!assembled) assembled = 'Dokumen Surat';

  const safeUraian = sanitizeFilePart_(assembled);

  return item + '. (' + tingkat + ') ' + safeUraian + ext;
}

/**
 * Pemetaan tingkat perkembangan dari skema LAMA (nama file arsip legacy) ke
 * skema baru 2-nilai. Dipakai HANYA saat adopsi/scan file lama di init workspace.
 *   Srikandi (digital)        -> Asli
 *   Asli (fisik) / Copy / Cetak -> Salinan
 * Kosong/asing -> '' (pemanggil isi default 'Asli').
 * @param {string} value
 * @return {string}
 */
function normalizeLegacyTingkat_(value) {
  const t = String(value || '').toLowerCase();
  if (t.indexOf('srikandi') >= 0) return 'Asli';
  if (t.indexOf('salinan') >= 0 || t.indexOf('copy') >= 0 || t.indexOf('cetak') >= 0 || t.indexOf('asli') >= 0) return 'Salinan';
  return '';
}

/**
 * Parse structured metadata from an existing archive filename during physical sync/adoption.
 * @param {string} fileName
 * @param {ArchiveActivity} defaultActivity
 * @param {ArchiveSubActivity} defaultSubActivity
 * @return {object}
 */
function parseExistingFileName_(fileName, defaultActivity, defaultSubActivity) {
  const meta = {
    nomor_item_arsip: '',
    no_berkas: resolveSubActivityArchiveNumber_(defaultSubActivity, defaultActivity),
    tingkat_perkembangan: '',
    nomor_surat: '',
    uraian_informasi_item: '',
    lokasi_simpan: fileName,
    kode_klasifikasi: '',
    klasifikasi_akses: 'Terbuka',
    jumlah: 1,
    satuan: 'Lembar',
    tanggal: '',
    no_filing_cabinet: defaultActivity ? defaultActivity.laci_no + '. Laci ' + defaultActivity.activity_name : '',
    _no_filing_cabinet_path: defaultActivity ? defaultActivity.laci_no + '. Laci ' + defaultActivity.activity_name : '',
    _no_filing_cabinet_url: (defaultActivity && defaultActivity.laci_folder_id) ? 'https://drive.google.com/drive/folders/' + defaultActivity.laci_folder_id : '',
    no_laci: defaultSubActivity ? (defaultSubActivity.sub_activity_name || '') : '',
    _no_laci_path: defaultSubActivity ? (defaultSubActivity.sub_activity_name || '') : '',
    _no_laci_url: (defaultSubActivity && defaultSubActivity.folder_id) ? 'https://drive.google.com/drive/folders/' + defaultSubActivity.folder_id : '',
    no_folder: ''
  };

  const nameWithoutExt = fileName.replace(/\.[a-z0-9]+$/i, '').trim();

  const match = nameWithoutExt.match(/^(\d{1,4})\.\s*\(([^)]+)\)\s*(?:No:\s*([^]+?)_)?([^]+)$/);
  if (match) {
    meta.nomor_item_arsip = pad2_(match[1]);
    meta.tingkat_perkembangan = normalizeLegacyTingkat_(match[2].trim());
    if (match[3]) {
      meta.nomor_surat = match[3].trim();
    }
    meta.uraian_informasi_item = match[4].trim();
    meta.no_folder = meta.nomor_item_arsip;
  } else {
    meta.uraian_informasi_item = nameWithoutExt;
  }

  if (!meta.nomor_item_arsip) meta.nomor_item_arsip = '01';
  if (!meta.tingkat_perkembangan) meta.tingkat_perkembangan = 'Asli';

  // Fallback: Jika tidak ada nomor surat tapi ada teks uraian, coba ekstrak nomor surat dari uraian
  if (!meta.nomor_surat && meta.uraian_informasi_item) {
    const extNo = extractNomorSurat_(meta.uraian_informasi_item);
    // Guard (E3): jangan anggap token mirip tanggal/pecahan ("12/2025", "1/2")
    // sebagai nomor surat. Terima hanya bila ada huruf, atau punya >=2 pemisah,
    // atau memuat "Tahun".
    const looksLikeNomor = extNo && (/[A-Za-z]/.test(extNo) ||
      (extNo.match(/[\/\-]/g) || []).length >= 2 || /tahun/i.test(extNo));
    if (looksLikeNomor) {
      meta.nomor_surat = extNo;
      // Regex dinamis untuk menghapus nomor dari uraian. Escape dulu SEMUA
      // metakarakter regex (mis. '.'), lalu longgarkan HANYA pemisah - dan /.
      const escaped = extNo.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const rawPattern = escaped.replace(/[-\/]/g, '[\\s\\_\\-\\/]+');
      const removeRe = new RegExp('(?:No(?:mor)?\\s*[:.\\-\\s_]+)?' + rawPattern, 'i');
      let cleanUraian = meta.uraian_informasi_item.replace(removeRe, '');
      cleanUraian = cleanUraian.replace(/^_+|_+$/g, '').replace(/_/g, ' ').replace(/\s+/g, ' ').trim();
      meta.uraian_informasi_item = cleanUraian;
    }
  }

  const dariMatch = meta.uraian_informasi_item.match(/(?:_|\b)Dari\s+(.+)$/i);
  if (dariMatch) {
    meta.dari = dariMatch[1].trim();
    meta.uraian_informasi_item = meta.uraian_informasi_item.substring(0, dariMatch.index).trim();
  }

  const kepMatch = meta.uraian_informasi_item.match(/(?:_|\b)Kepada\s+(.+)$/i);
  if (kepMatch) {
    meta.kepada = kepMatch[1].trim();
    meta.uraian_informasi_item = meta.uraian_informasi_item.substring(0, kepMatch.index).trim();
  }

  meta.uraian_informasi_item = meta.uraian_informasi_item.replace(/[\/_\s]+$/, '').replace(/\s+/g, ' ').trim();

  // Sinkronkan no_folder dengan nomor_item_arsip (seperti logic di form)
  meta.no_folder = meta.nomor_item_arsip;

  return meta;
}

MetadataService.parseExistingFileName = parseExistingFileName_;
