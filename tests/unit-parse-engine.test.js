'use strict';

const assert = require('node:assert/strict');
const { test } = require('node:test');
const {
  classifyDocumentType_,
  normalizeTextPE_
} = require('./metadata.pure.js');

// --- ParseEngine: Document Type Classification ---
test('classifyDocumentType_ - Surat Keputusan', () => {
  const text = 'SURAT KEPUTUSAN\nNomor: 123/2025\nMenimbang:\nMengingat:\nMemutuskan:\nMenetapkan:';
  assert.strictEqual(classifyDocumentType_(text, 'SK.pdf'), 'Surat Keputusan');
});

test('classifyDocumentType_ - Surat Undangan', () => {
  const text = 'SURAT UNDANGAN\nNomor: 456/2025\nDengan ini mengharapkan kehadiran Bapak/Ibu';
  assert.strictEqual(classifyDocumentType_(text, 'undangan.pdf'), 'Surat Undangan');
});

test('classifyDocumentType_ - Berita Acara', () => {
  const text = 'BERITA ACARA\nPada hari ini Senin tanggal 15 Maret 2025, kami yang bertanda tangan di bawah ini';
  assert.strictEqual(classifyDocumentType_(text, 'BA.pdf'), 'Berita Acara');
});

test('classifyDocumentType_ - unknown type returns empty', () => {
  const text = 'Dokumen biasa tanpa indikator tipe khusus';
  assert.strictEqual(classifyDocumentType_(text, 'dokumen.pdf'), '');
});

test('classifyDocumentType_ - detects from filename', () => {
  const text = 'Nomor: 123/2025';
  assert.strictEqual(classifyDocumentType_(text, 'Surat_Undangan_Rapat.pdf'), 'Surat Undangan');
});

test('classifyDocumentType_ - Perjanjian', () => {
  const text = 'PERJANJIAN KERJA SAMA\nPIHAK PERTAMA:\nPIHAK KEDUA:\nPasal 1\nPasal 2';
  assert.strictEqual(classifyDocumentType_(text, 'PKS.pdf'), 'Perjanjian');
});

// --- ParseEngine: OCR Text Normalization ---
test('normalizeTextPE_ - collapses multiple spaces', () => {
  assert.strictEqual(normalizeTextPE_('hello    world'), 'hello world');
});

test('normalizeTextPE_ - normalizes CRLF to LF', () => {
  assert.strictEqual(normalizeTextPE_('line1\r\nline2'), 'line1\nline2');
});

test('normalizeTextPE_ - replaces smart quotes', () => {
  assert.strictEqual(normalizeTextPE_('\u201CHello\u201D'), '"Hello"');
});

test('normalizeTextPE_ - replaces em dash', () => {
  assert.strictEqual(normalizeTextPE_('word\u2014word'), 'word-word');
});

test('normalizeTextPE_ - removes zero-width chars', () => {
  assert.strictEqual(normalizeTextPE_('hello\u200Bworld'), 'helloworld');
});

test('normalizeTextPE_ - replaces bullet with dash', () => {
  assert.strictEqual(normalizeTextPE_('\u2022 item one'), '- item one');
});

test('normalizeTextPE_ - replaces pipe with I', () => {
  assert.strictEqual(normalizeTextPE_('No|123'), 'NoI123');
});

test('normalizeTextPE_ - empty string stays empty', () => {
  assert.strictEqual(normalizeTextPE_(''), '');
});

test('normalizeTextPE_ - replaces NBSP with space', () => {
  assert.strictEqual(normalizeTextPE_('hello\u00A0world'), 'hello world');
});
