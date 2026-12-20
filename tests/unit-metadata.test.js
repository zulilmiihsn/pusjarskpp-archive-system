'use strict';

const assert = require('node:assert/strict');
const { test } = require('node:test');
const {
  extractNomorSurat_,
  extractKodeKlasifikasi_,
  extractDate_,
  extractTingkatPerkembangan_,
  extractKlasifikasiAkses_,
  extractUraian_,
  cleanUraian_
} = require('./metadata.pure.js');

// --- extractNomorSurat_ ---
test('extractNomorSurat_ - standard No format', () => {
  assert.strictEqual(extractNomorSurat_('Surat Keputusan No. 123/ABC/2026 tentang sesuatu'), '123/ABC/2026');
});

test('extractNomorSurat_ - Nomor format', () => {
  assert.strictEqual(extractNomorSurat_('Nomor: 456/DEF-G/2026'), '456/DEF-G/2026');
});

test('extractNomorSurat_ - B- prefix format', () => {
  assert.strictEqual(extractNomorSurat_('Surat Undangan B-789/XYZ/2026/Latbang'), 'B-789/XYZ/2026/Latbang');
});

test('extractNomorSurat_ - pure slash and digits format', () => {
  assert.strictEqual(extractNomorSurat_('No 01/02/03/2026'), '01/02/03/2026');
});

test('extractNomorSurat_ - empty string returns empty', () => {
  assert.strictEqual(extractNomorSurat_(''), '');
});

test('extractNomorSurat_ - no match returns empty', () => {
  assert.strictEqual(extractNomorSurat_('Plain text without number'), '');
});

test('extractNomorSurat_ - Nomor XX Tahun YYYY format', () => {
  assert.strictEqual(extractNomorSurat_('Nomor 45 Tahun 2025'), '45/Tahun/2025');
});

test('extractNomorSurat_ - No. XX Tahun YYYY format', () => {
  assert.strictEqual(extractNomorSurat_('No. 12 Tahun 2026'), '12/Tahun/2026');
});

test('extractNomorSurat_ - SP- prefix Surat Perintah', () => {
  assert.strictEqual(extractNomorSurat_('SP-123/SDM.01/2025'), 'SP-123/SDM.01/2025');
});

test('extractNomorSurat_ - R- prefix with trailing segment', () => {
  assert.strictEqual(extractNomorSurat_('R-456/KP.02/2026/Kepegawaian'), 'R-456/KP.02/2026/Kepegawaian');
});

test('extractNomorSurat_ - ignores 4-digit numbers that are not years', () => {
  assert.strictEqual(extractNomorSurat_('Kode pos 1234 dan angka 5678'), '');
});

test('extractNomorSurat_ - space separated from filename', () => {
  assert.strictEqual(extractNomorSurat_('No B 417 BKPSDM 800.2 12 2025 Permohonan'), 'B/417/BKPSDM/800.2/12/2025');
});

test('extractNomorSurat_ - strict uppercase code without year', () => {
  assert.strictEqual(extractNomorSurat_('113/PDP/Informasi Terkait Hal Baru'), '113/PDP');
  assert.strictEqual(extractNomorSurat_('Surat B-417/BKPSDM/800.2 permohonan'), 'B-417/BKPSDM/800.2');
});

test('extractNomorSurat_ - explicit No prefix without year', () => {
  assert.strictEqual(extractNomorSurat_('No: 113/Pdp / Informasi'), '113/Pdp');
});

// --- extractKodeKlasifikasi_ ---
test('extractKodeKlasifikasi_ - standard classification code', () => {
  assert.strictEqual(extractKodeKlasifikasi_('Klasifikasi KP.01.02 tentang kepegawaian'), 'KP.01.02');
});

test('extractKodeKlasifikasi_ - 2 digits code', () => {
  assert.strictEqual(extractKodeKlasifikasi_('Klasifikasi HM.02 tentang humas'), 'HM.02');
});

test('extractKodeKlasifikasi_ - empty string returns empty', () => {
  assert.strictEqual(extractKodeKlasifikasi_(''), '');
});

test('extractKodeKlasifikasi_ - no match returns empty', () => {
  assert.strictEqual(extractKodeKlasifikasi_('No code here'), '');
});

test('extractKodeKlasifikasi_ - contextual "Kode:" prefix', () => {
  assert.strictEqual(extractKodeKlasifikasi_('Kode: KP.01.02 tentang kepegawaian'), 'KP.01.02');
});

test('extractKodeKlasifikasi_ - contextual "Klasifikasi:" prefix', () => {
  assert.strictEqual(extractKodeKlasifikasi_('Klasifikasi: DL.01 tentang pelatihan'), 'DL.01');
});

test('extractKodeKlasifikasi_ - single letter code K.01', () => {
  assert.strictEqual(extractKodeKlasifikasi_('Kode K.01.03 tentang umum'), 'K.01.03');
});

test('extractKodeKlasifikasi_ - 3-level code KP.01.02', () => {
  assert.strictEqual(extractKodeKlasifikasi_('Berkas dengan kode KP.01.02 tentang kepegawaian'), 'KP.01.02');
});

test('extractKodeKlasifikasi_ - ignores bare 3 digit numbers', () => {
  assert.strictEqual(extractKodeKlasifikasi_('Tahun 595 yang lalu'), '');
});

test('extractKodeKlasifikasi_ - accepts 3 digit with dots', () => {
  assert.strictEqual(extractKodeKlasifikasi_('Surat 800.2.2 perihal'), '800.2.2');
});

// --- extractDate_ ---
test('extractDate_ - ISO format', () => {
  assert.strictEqual(extractDate_('Surat bertanggal 2026-05-30.'), '2026-05-30');
});

test('extractDate_ - Indonesian format', () => {
  assert.strictEqual(extractDate_('Jakarta, 30 Mei 2026'), '2026-05-30');
});

test('extractDate_ - Indonesian single digit day', () => {
  assert.strictEqual(extractDate_('Surat dibuat pada 9 Januari 2026'), '2026-01-09');
});

test('extractDate_ - empty string returns empty', () => {
  assert.strictEqual(extractDate_(''), '');
});

test('extractDate_ - slash separated date', () => {
  assert.strictEqual(extractDate_('2026/05/30'), '2026-05-30');
});

test('extractDate_ - contextual "ditetapkan" near Indonesian date', () => {
  assert.strictEqual(extractDate_('Ditetapkan di Jakarta pada tanggal 15 Maret 2025'), '2025-03-15');
});

test('extractDate_ - contextual "tanggal" near ISO date', () => {
  assert.strictEqual(extractDate_('tanggal: 2025-06-30'), '2025-06-30');
});

test('extractDate_ - month + year only defaults to 1st', () => {
  assert.strictEqual(extractDate_('Dokumen ini berlaku mulai Maret 2025'), '2025-03-01');
});

test('extractDate_ - DD.MM.YYYY dot-separated format', () => {
  assert.strictEqual(extractDate_('Surat bertanggal 15.03.2025 dikirim'), '2025-03-15');
});

test('extractDate_ - DD-MM-YYYY dash format', () => {
  assert.strictEqual(extractDate_('Ditandatangani 30-05-2026'), '2026-05-30');
});

test('extractDate_ - contextual "ditandatangani" near date', () => {
  assert.strictEqual(extractDate_('Ditandatangani pada 10 Januari 2026'), '2026-01-10');
});

// --- extractTingkatPerkembangan_ ---
test('extractTingkatPerkembangan_ - asli', () => {
  assert.strictEqual(extractTingkatPerkembangan_('Surat_Asli_Undangan.pdf'), 'Asli');
});

test('extractTingkatPerkembangan_ - copy menjadi Salinan', () => {
  assert.strictEqual(extractTingkatPerkembangan_('Copy_of_Undangan.pdf'), 'Salinan');
});

test('extractTingkatPerkembangan_ - default/none', () => {
  assert.strictEqual(extractTingkatPerkembangan_('Undangan.pdf'), '');
});

test('extractTingkatPerkembangan_ - cetak menjadi Salinan', () => {
  assert.strictEqual(extractTingkatPerkembangan_('Cetak_Surat.pdf'), 'Salinan');
});

test('extractTingkatPerkembangan_ - empty string returns empty', () => {
  assert.strictEqual(extractTingkatPerkembangan_(''), '');
});

// --- extractKlasifikasiAkses_ ---
test('extractKlasifikasiAkses_ - rahasia', () => {
  assert.strictEqual(extractKlasifikasiAkses_('Dokumen ini bersifat RAHASIA'), 'Rahasia');
});

test('extractKlasifikasiAkses_ - terbatas', () => {
  assert.strictEqual(extractKlasifikasiAkses_('Klasifikasi: Terbatas'), 'Terbatas');
});

test('extractKlasifikasiAkses_ - biasa maps to Terbuka', () => {
  assert.strictEqual(extractKlasifikasiAkses_('Untuk kalangan BIASA / umum'), 'Terbuka');
});

test('extractKlasifikasiAkses_ - terbuka', () => {
  assert.strictEqual(extractKlasifikasiAkses_('Dokumen TERBUKA'), 'Terbuka');
});

test('extractKlasifikasiAkses_ - no match returns empty', () => {
  assert.strictEqual(extractKlasifikasiAkses_('Surat Undangan Rapat'), '');
});

test('extractKlasifikasiAkses_ - empty string returns empty', () => {
  assert.strictEqual(extractKlasifikasiAkses_(''), '');
});

test('extractKlasifikasiAkses_ - contextual "bersifat Rahasia"', () => {
  assert.strictEqual(extractKlasifikasiAkses_('Dokumen ini bersifat Rahasia'), 'Rahasia');
});

test('extractKlasifikasiAkses_ - contextual "klasifikasi akses: Biasa" maps to Terbuka', () => {
  assert.strictEqual(extractKlasifikasiAkses_('klasifikasi akses: Biasa'), 'Terbuka');
});

test('extractKlasifikasiAkses_ - contextual "sifat dokumen: Terbatas"', () => {
  assert.strictEqual(extractKlasifikasiAkses_('sifat dokumen: Terbatas'), 'Terbatas');
});

test('extractKlasifikasiAkses_ - contextual Terbuka', () => {
  assert.strictEqual(extractKlasifikasiAkses_('bersifat Terbuka untuk umum'), 'Terbuka');
});

// --- extractUraian_ & cleanUraian_ ---
test('extractUraian_ - Perihal match', () => {
  const text = 'Nomor: 123\nPerihal: Rapat Evaluasi Portal Arsip\nTanggal: 30 Mei';
  assert.strictEqual(
    extractUraian_(text, 'surat.pdf', { activity_name: 'Kegiatan A' }, { sub_activity_name: 'Sub A' }),
    'Rapat Evaluasi Portal Arsip'
  );
});

test('extractUraian_ - filename fallback', () => {
  assert.strictEqual(
    extractUraian_('Random text without perihal', 'Surat-Undangan_Rapat.pdf', { activity_name: 'Kegiatan A' }, { sub_activity_name: 'Sub A' }),
    'Surat Undangan Rapat'
  );
});

test('extractUraian_ - Hal match', () => {
  assert.strictEqual(
    extractUraian_('Hal: Undangan Rapat Evaluasi', 'surat.pdf', { activity_name: 'A' }, { sub_activity_name: 'B' }),
    'Undangan Rapat Evaluasi'
  );
});

test('extractUraian_ - empty everything returns fallback', () => {
  assert.strictEqual(extractUraian_('', '', { activity_name: 'A' }, { sub_activity_name: 'B' }), 'Surat - A - B');
});

test('extractUraian_ - Tentang keyword', () => {
  const text = 'KEPUTUSAN\nTentang\nPenetapan Penerima Beasiswa\nMenimbang';
  assert.strictEqual(extractUraian_(text, 'sk.pdf', { activity_name: 'A' }, { sub_activity_name: 'B' }), 'Penetapan Penerima Beasiswa');
});

test('extractUraian_ - multi-line Perihal stops at next section', () => {
  const text = 'Perihal: Undangan Rapat Koordinasi\nKepada:\nYth. Kepala Bagian';
  assert.strictEqual(extractUraian_(text, 'surat.pdf', { activity_name: 'A' }, { sub_activity_name: 'B' }), 'Undangan Rapat Koordinasi');
});

test('extractUraian_ - Perihal stops at double newline', () => {
  const text = 'Perihal: Evaluasi Kinerja Tahunan\n\nIsi surat dimulai di sini';
  assert.strictEqual(extractUraian_(text, 'surat.pdf', { activity_name: 'A' }, { sub_activity_name: 'B' }), 'Evaluasi Kinerja Tahunan');
});

test('cleanUraian_ - trims and limits to 260 chars', () => {
  assert.strictEqual(cleanUraian_('x'.repeat(300)).length, 260);
});

test('cleanUraian_ - removes leading/trailing underscores', () => {
  assert.strictEqual(cleanUraian_('___hello___'), 'hello');
});
