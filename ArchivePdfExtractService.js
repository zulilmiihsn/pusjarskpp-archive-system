'use strict';

/** Approximate bytes per page for scanned PDF size-based estimation. */
const PDF_SIZE_PER_PAGE_BYTES = 81920;

/** Max PDF size for full blob read when counting pages; larger files use byte ranges. */
const PDF_PAGECOUNT_FULL_READ_MAX_BYTES = 25 * 1024 * 1024;

/**
 * Extract document text by converting via Drive to a temporary Google Doc and exporting plain text.
 * Uses Indonesian OCR for PDFs and plain conversion for Word/ODT/RTF. Always deletes temp docs.
 * @param {Pick<GoogleAppsScript.Drive.File, 'getId' | 'getSize'>} file
 * @param {string} mimeType
 * @return {{text: string, method: string}}
 */
function extractTextViaConversion_(file, mimeType) {
  function convertOnce_(useOcr) {
    const resource = { mimeType: 'application/vnd.google-apps.document', name: 'tmp_parse' };
    const optArgs = { supportsAllDrives: true };
    if (useOcr) optArgs.ocrLanguage = 'id';
    const copied = Drive.Files.copy(resource, cleanId_(file.getId()), optArgs);
    const docId = copied && copied.id;
    if (!docId) return '';
    let text = '';
    try {
      const token = ScriptApp.getOAuthToken();
      const url = 'https://www.googleapis.com/drive/v3/files/' + docId +
        '/export?mimeType=' + encodeURIComponent('text/plain');
      const resp = UrlFetchApp.fetch(url, {
        headers: { Authorization: 'Bearer ' + token },
        muteHttpExceptions: true
      });
      if (resp.getResponseCode() === 200) text = resp.getContentText();
    } finally {
      try {
        Drive.Files.remove(docId, { supportsAllDrives: true });
      } catch (e) {
        try {
          DriveApp.getFileById(docId).setTrashed(true);
        } catch (e2) {
          Logger.log('extractTextViaConversion_ temp doc cleanup failed: ' + e2.message);
        }
      }
    }
    return String(text || '');
  }

  try {
    const size = file.getSize ? file.getSize() : 0;
    if (size && size > PARSE_EXTRACT_MAX_BYTES) return { text: '', method: 'skipped_too_large' };

    const isPdf = mimeType === 'application/pdf';
    if (!isPdf) return { text: convertOnce_(false), method: 'convert' };

    // Small PDFs are often digital: try fast plain conversion first, then fall back to OCR.
    if (size && size <= 2 * 1024 * 1024) {
      const plain = convertOnce_(false);
      if (plain.trim().length >= 40) return { text: plain, method: 'text_id' };
    }
    return { text: convertOnce_(true), method: 'ocr_id' };
  } catch (e) {
    console.warn('extractTextViaConversion_ failed: ' + e.message);
    return { text: '', method: 'conversion_failed' };
  }
}

function extractPdfPageCount_(file) {
  try {
    const size = (file.getSize && file.getSize()) || 0;

    if (!size || size <= PDF_PAGECOUNT_FULL_READ_MAX_BYTES) {
      const pdfText = file.getBlob().getDataAsString('ISO-8859-1');
      return countPagesFromPdfChunk_(pdfText, true);
    }

    const CHUNK = 3 * 1024 * 1024;
    const head = fetchDriveBytesRange_(file.getId(), 0, CHUNK - 1);
    let count = countPagesFromPdfChunk_(head, false);
    if (count > 0) return count;

    const tailStart = Math.max(0, size - CHUNK);
    if (tailStart > 0) {
      const tail = fetchDriveBytesRange_(file.getId(), tailStart, size - 1);
      count = countPagesFromPdfChunk_(tail, false);
      if (count > 0) return count;
    }
  } catch (e) {
    console.warn('extractPdfPageCount_ failed: ' + e.message);
  }
  return 0;
}

/**
 * Count PDF pages from raw ISO-8859-1 text (full file or byte-range chunk).
 * @param {string} pdfText
 * @param {boolean} allowPageTypeCount Only true when pdfText contains the full file.
 * @return {number}
 */
function countPagesFromPdfChunk_(pdfText, allowPageTypeCount) {
  if (!pdfText) return 0;

  let best = 0;
  const W = 250;
  const patterns = [
    new RegExp('/Type\\s*/Pages\\b[^<>]{0,' + W + '}?/Count\\s+(\\d+)', 'g'),
    new RegExp('/Count\\s+(\\d+)[^<>]{0,' + W + '}?/Type\\s*/Pages\\b', 'g')
  ];
  for (let p = 0; p < patterns.length; p++) {
    let m;
    while ((m = patterns[p].exec(pdfText))) {
      const n = parseInt(m[1], 10);
      if (n > 0 && n < 5000 && n > best) best = n;
    }
  }
  if (best > 0) return best;

  const anyCount = pdfText.match(/\/Count\s+(\d+)/);
  if (anyCount && anyCount[1]) {
    const n = parseInt(anyCount[1], 10);
    if (n > 0 && n < 5000) return n;
  }

  if (allowPageTypeCount) {
    const pageMatch = pdfText.match(/\/Type\s*\/Page\b/g);
    if (pageMatch && pageMatch.length > 0) return pageMatch.length;
  }
  return 0;
}

function fetchDriveBytesRange_(fileId, start, end) {
  try {
    const token = ScriptApp.getOAuthToken();
    const url = 'https://www.googleapis.com/drive/v3/files/' + cleanId_(fileId) +
      '?alt=media&supportsAllDrives=true';
    const resp = UrlFetchApp.fetch(url, {
      headers: { Authorization: 'Bearer ' + token, Range: 'bytes=' + start + '-' + end },
      muteHttpExceptions: true
    });
    const code = resp.getResponseCode();
    if (code === 200 || code === 206) return resp.getBlob().getDataAsString('ISO-8859-1');
  } catch (e) {
    console.warn('fetchDriveBytesRange_ failed: ' + e.message);
  }
  return '';
}
