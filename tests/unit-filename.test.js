'use strict';

const assert = require('node:assert/strict');
const { test } = require('node:test');
const {
  buildFinalFileName_,
  parseExistingFileName_,
  sanitizeFilePart_,
  pad2_
} = require('./metadata.pure.js');

// --- buildFinalFileName_ ---
test('buildFinalFileName_ - with nomor_surat', () => {
  const metadata = {
    nomor_item_arsip: '15',
    tingkat_perkembangan: 'Asli',
    uraian_informasi_item: 'Undangan Rapat/Kepada Sekretaris Daerah/Dari Panitia Pusat'
  };
  assert.strictEqual(
    buildFinalFileName_(metadata, null),
    '15. (Asli) Undangan Rapat/Kepada Sekretaris Daerah/Dari Panitia Pusat.pdf'
  );
});

test('buildFinalFileName_ - without nomor_surat', () => {
  const metadata = {
    nomor_item_arsip: '15',
    tingkat_perkembangan: 'Copy',
    uraian_informasi_item: 'Laporan Bulanan'
  };
  assert.strictEqual(
    buildFinalFileName_(metadata, 'original.pdf'),
    '15. (Copy) Laporan Bulanan.pdf'
  );
});

test('buildFinalFileName_ - smart truncation of Uraian to protect Kepada and Dari', () => {
  const metadata = {
    nomor_item_arsip: '1',
    tingkat_perkembangan: 'Asli',
    nomor_surat: '123/ST/2026',
    uraian_informasi_item: 'Ini adalah deskripsi yang sengaja dibuat sangat panjang sekali agar melebihi batas 170 karakter sehingga memicu logika pemotongan otomatis yang cerdas pada bagian uraian naskah dinas ini',
    kepada: 'Penerima Surat Penting',
    dari: 'Pusjar SKPP LAN RI'
  };
  const result = buildFinalFileName_(metadata, 'original.pdf');
  assert.ok(
    result.endsWith('_Kepada Penerima Surat Penting_Dari Pusjar SKPP LAN RI.pdf'),
    'Kepada and Dari must be preserved at the end'
  );
  assert.ok(result.includes('...'), 'Uraian should have ellipsis indicating truncation');
  assert.ok(result.length <= 170 + 15, 'Total filename length should be within limits');
});

test('buildFinalFileName_ - handles 0 as nomor_item_arsip', () => {
  const metadata = {
    nomor_item_arsip: '0',
    tingkat_perkembangan: 'Asli',
    uraian_informasi_item: 'Test'
  };
  assert.strictEqual(buildFinalFileName_(metadata, 'file.pdf'), '00. (Asli) Test.pdf');
});

test('buildFinalFileName_ - no source extension defaults to pdf', () => {
  const metadata = {
    nomor_item_arsip: '1',
    tingkat_perkembangan: 'Copy',
    uraian_informasi_item: 'Doc'
  };
  assert.strictEqual(buildFinalFileName_(metadata, 'file'), '01. (Copy) Doc.pdf');
});

// --- parseExistingFileName_ ---
test('parseExistingFileName_ - standard compliant format with No', () => {
  const result = parseExistingFileName_('02. (Asli) No: B-123/2026_Undangan Rapat.pdf');
  assert.strictEqual(result.nomor_item_arsip, '02');
  assert.strictEqual(result.tingkat_perkembangan, 'Salinan');
  assert.strictEqual(result.nomor_surat, 'B-123/2026');
  assert.strictEqual(result.uraian_informasi_item, 'Undangan Rapat');
});

test('parseExistingFileName_ - standard compliant format without No', () => {
  const result = parseExistingFileName_('15. (Copy) Laporan Bulanan.docx');
  assert.strictEqual(result.nomor_item_arsip, '15');
  assert.strictEqual(result.tingkat_perkembangan, 'Salinan');
  assert.strictEqual(result.nomor_surat, '');
  assert.strictEqual(result.uraian_informasi_item, 'Laporan Bulanan');
});

test('parseExistingFileName_ - simple number prefix format without parenthesis falls back to default item number', () => {
  const result = parseExistingFileName_('03. Surat Tugas Panitia.pdf');
  assert.strictEqual(result.nomor_item_arsip, '01');
  assert.strictEqual(result.tingkat_perkembangan, 'Asli');
  assert.strictEqual(result.nomor_surat, '');
  assert.strictEqual(result.uraian_informasi_item, '03. Surat Tugas Panitia');
});

test('parseExistingFileName_ - simple number prefix format single digit falls back to default item number', () => {
  const result = parseExistingFileName_('5. Kuitansi Pembayaran.docx');
  assert.strictEqual(result.nomor_item_arsip, '01');
  assert.strictEqual(result.tingkat_perkembangan, 'Asli');
  assert.strictEqual(result.nomor_surat, '');
  assert.strictEqual(result.uraian_informasi_item, '5. Kuitansi Pembayaran');
});

test('parseExistingFileName_ - non-numbered format fallback', () => {
  const result = parseExistingFileName_('Dokumen Kegiatan Diklat.pdf');
  assert.strictEqual(result.nomor_item_arsip, '01');
  assert.strictEqual(result.tingkat_perkembangan, 'Asli');
  assert.strictEqual(result.nomor_surat, '');
  assert.strictEqual(result.uraian_informasi_item, 'Dokumen Kegiatan Diklat');
});

test('parseExistingFileName_ - legacy Srikandi menjadi Asli', () => {
  const result = parseExistingFileName_('06. (Srikandi) No: 85/P.3/PDP.07.1_Surat Pemanggilan.pdf');
  assert.strictEqual(result.tingkat_perkembangan, 'Asli');
});

// --- sanitizeFilePart_ & pad2_ ---
test('sanitizeFilePart_ - removes forbidden characters', () => {
  assert.strictEqual(sanitizeFilePart_('file:name*with?bad"chars<>|here'), 'filenamewithbadcharshere');
});

test('sanitizeFilePart_ - collapses multiple spaces', () => {
  assert.strictEqual(sanitizeFilePart_('too   many   spaces'), 'too many spaces');
});

test('pad2_ - zero value', () => {
  assert.strictEqual(pad2_(0), '00');
});

test('pad2_ - null value', () => {
  assert.strictEqual(pad2_(null), '00');
});

test('pad2_ - undefined returns 00', () => {
  assert.strictEqual(pad2_(undefined), '00');
});

test('pad2_ - single digit', () => {
  assert.strictEqual(pad2_('5'), '05');
});

test('pad2_ - double digit stays same', () => {
  assert.strictEqual(pad2_('12'), '12');
});

test('pad2_ - triple digit stays same', () => {
  assert.strictEqual(pad2_('123'), '123');
});
