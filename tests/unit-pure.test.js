'use strict';

const assert = require('node:assert/strict');
const { test } = require('node:test');
const {
  cleanId_,
  isTrue_,
  slug_,
  normalizeSheetName_,
  isEmpty_,
  safeJsonParse_,
  escapeDriveQueryValue_,
  normalizeHexColor_
} = require('./metadata.pure.js');

// --- cleanId_ ---
test('cleanId_ - extraction from URL', () => {
  const url = 'https://docs.google.com/spreadsheets/d/1aBcDeFgHiJkLmNoPqRsTuVwXyZ1234567890abcdef/edit';
  assert.strictEqual(cleanId_(url), '1aBcDeFgHiJkLmNoPqRsTuVwXyZ1234567890abcdef');
});

test('cleanId_ - raw ID stays same', () => {
  const rawId = '1aBcDeFgHiJkLmNoPqRsTuVwXyZ1234567890abcdef';
  assert.strictEqual(cleanId_(rawId), rawId);
});

test('cleanId_ - URL with long path', () => {
  const url = 'https://drive.google.com/open?id=1aBcDeFgHiJkLmNoPqRsTuVwXyZ1234567890abcdef';
  assert.strictEqual(cleanId_(url), '1aBcDeFgHiJkLmNoPqRsTuVwXyZ1234567890abcdef');
});

test('cleanId_ - empty string', () => {
  assert.strictEqual(cleanId_(''), '');
});

test('cleanId_ - special characters stripped from URL', () => {
  const url = 'https://drive.google.com/file/d/1aBcDeFgHiJkLmNoPqRsTuVwXyZ1234567890abcdef/view?usp=sharing';
  assert.strictEqual(cleanId_(url), '1aBcDeFgHiJkLmNoPqRsTuVwXyZ1234567890abcdef');
});

test('cleanId_ - short ID returned as-is', () => {
  assert.strictEqual(cleanId_('short'), 'short');
});

// --- isTrue_ ---
test('isTrue_ - TRUE is true', () => {
  assert.strictEqual(isTrue_('TRUE'), true);
});

test('isTrue_ - FALSE is false', () => {
  assert.strictEqual(isTrue_('FALSE'), false);
});

test('isTrue_ - lowercase true is true', () => {
  assert.strictEqual(isTrue_('true'), true);
});

test('isTrue_ - boolean true is true', () => {
  assert.strictEqual(isTrue_(true), true);
});

test('isTrue_ - number 1 is false', () => {
  assert.strictEqual(isTrue_(1), false);
});

test('isTrue_ - empty string is false', () => {
  assert.strictEqual(isTrue_(''), false);
});

// --- slug_ ---
test('slug_ - normal conversion', () => {
  assert.strictEqual(slug_('Angkatan 1 - Latsar CPNS'), 'angkatan_1_latsar_cpns');
});

test('slug_ - special characters', () => {
  assert.strictEqual(slug_('Unit/Bagian & Kepegawaian!'), 'unit_bagian_kepegawaian');
});

test('slug_ - leading/trailing special chars stripped', () => {
  assert.strictEqual(slug_('__hello__'), 'hello');
});

test('slug_ - empty string returns empty', () => {
  assert.strictEqual(slug_(''), '');
});

test('slug_ - numbers preserved', () => {
  assert.strictEqual(slug_('Kegiatan 2026'), 'kegiatan_2026');
});

// --- normalizeSheetName_ ---
test('normalizeSheetName_ - remove invalid characters', () => {
  assert.strictEqual(normalizeSheetName_('Daftar [Arsip] : Aktif / Inaktif?'), 'Daftar Arsip Aktif Inaktif');
});

test('normalizeSheetName_ - character length limit', () => {
  assert.strictEqual(normalizeSheetName_('A'.repeat(120)).length, 90);
});

test('normalizeSheetName_ - empty string defaults', () => {
  assert.strictEqual(normalizeSheetName_(''), 'Sheet');
});

test('normalizeSheetName_ - colons and brackets removed', () => {
  assert.strictEqual(normalizeSheetName_('Test [Sheet]: 2026'), 'Test Sheet 2026');
});

// --- isEmpty_ ---
test('isEmpty_ - null is empty', () => {
  assert.strictEqual(isEmpty_(null), true);
});

test('isEmpty_ - undefined is empty', () => {
  assert.strictEqual(isEmpty_(undefined), true);
});

test('isEmpty_ - empty string is empty', () => {
  assert.strictEqual(isEmpty_(''), true);
});

test('isEmpty_ - whitespace-only string is empty', () => {
  assert.strictEqual(isEmpty_('   '), true);
});

test('isEmpty_ - non-empty string is not empty', () => {
  assert.strictEqual(isEmpty_('hello'), false);
});

test('isEmpty_ - zero is not empty', () => {
  assert.strictEqual(isEmpty_(0), false);
});

test('isEmpty_ - false is not empty', () => {
  assert.strictEqual(isEmpty_(false), false);
});

// --- safeJsonParse_ ---
test('safeJsonParse_ - valid JSON object', () => {
  assert.deepStrictEqual(safeJsonParse_('{"a":1}'), { a: 1 });
});

test('safeJsonParse_ - valid JSON array', () => {
  assert.deepStrictEqual(safeJsonParse_('[1,2,3]'), [1, 2, 3]);
});

test('safeJsonParse_ - invalid JSON returns fallback', () => {
  assert.strictEqual(safeJsonParse_('not json', 'fallback'), 'fallback');
});

test('safeJsonParse_ - invalid JSON returns undefined fallback', () => {
  assert.strictEqual(safeJsonParse_('bad'), undefined);
});

test('safeJsonParse_ - null string returns null', () => {
  assert.strictEqual(safeJsonParse_('null'), null);
});

test('safeJsonParse_ - empty object', () => {
  assert.deepStrictEqual(safeJsonParse_('{}'), {});
});

// --- escapeDriveQueryValue_ ---
test('escapeDriveQueryValue_ - plain string unchanged', () => {
  assert.strictEqual(escapeDriveQueryValue_('hello'), 'hello');
});

test('escapeDriveQueryValue_ - single quotes escaped', () => {
  assert.strictEqual(escapeDriveQueryValue_("it's"), "it\\'s");
});

test('escapeDriveQueryValue_ - backslashes escaped', () => {
  assert.strictEqual(escapeDriveQueryValue_('path\\to'), 'path\\\\to');
});

test('escapeDriveQueryValue_ - both backslash and quote', () => {
  assert.strictEqual(escapeDriveQueryValue_("it\\'s"), "it\\\\\\'s");
});

test('escapeDriveQueryValue_ - empty string', () => {
  assert.strictEqual(escapeDriveQueryValue_(''), '');
});

test('escapeDriveQueryValue_ - null/undefined returns empty', () => {
  assert.strictEqual(escapeDriveQueryValue_(null), '');
  assert.strictEqual(escapeDriveQueryValue_(undefined), '');
});

// --- normalizeHexColor_ ---
test('normalizeHexColor_ - valid hex passes through', () => {
  assert.strictEqual(normalizeHexColor_('#ff0000'), '#FF0000');
});

test('normalizeHexColor_ - lowercase hex normalized to upper', () => {
  assert.strictEqual(normalizeHexColor_('#abcdef'), '#ABCDEF');
});

test('normalizeHexColor_ - invalid hex returns default', () => {
  assert.strictEqual(normalizeHexColor_('not-a-color'), '#2563EB');
});

test('normalizeHexColor_ - empty string returns default', () => {
  assert.strictEqual(normalizeHexColor_(''), '#2563EB');
});

test('normalizeHexColor_ - invalid with fallback uses fallback', () => {
  assert.strictEqual(normalizeHexColor_('bad', '#112233'), '#112233');
});

test('normalizeHexColor_ - shorthand hex invalid returns default', () => {
  assert.strictEqual(normalizeHexColor_('#fff'), '#2563EB');
});

test('normalizeHexColor_ - mixed case already valid', () => {
  assert.strictEqual(normalizeHexColor_('#aBcDeF'), '#ABCDEF');
});
