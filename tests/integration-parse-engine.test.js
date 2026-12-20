'use strict';

const assert = require('node:assert/strict');
const { integrationTest, fakeFile } = require('./integration-helpers.js');

// --- ParseEngine: deteksi arah surat masuk/keluar (autofill) ---
integrationTest('ParseEngine.detectDirection - KOP Lembaga Administrasi Negara = keluar', () => {
  assert.strictEqual(ParseEngine.detectDirection('PEMERINTAH\nLembaga Administrasi Negara\nNomor: 1', ''), 'keluar');
});

integrationTest('ParseEngine.detectDirection - toleran spasi/case OCR', () => {
  assert.strictEqual(ParseEngine.detectDirection('lembaga  administrasi   negara', ''), 'keluar');
});

integrationTest('ParseEngine.detectDirection - tanpa KOP itu = masuk', () => {
  assert.strictEqual(ParseEngine.detectDirection('Dinas Pendidikan Provinsi\nNomor: 2', ''), 'masuk');
});

integrationTest('ParseEngine.analyze - surat MASUK boleh mengisi kode_klasifikasi', () => {
  const txt = 'Dinas X\nNomor: 100/AB.02/2025\nKode: KP.01.02\nPerihal: Undangan rapat\n\nIsi surat...';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.strictEqual(r.documentDirection, 'masuk');
  assert.ok(r.fields.kode_klasifikasi && r.fields.kode_klasifikasi.value);
});

integrationTest('ParseEngine.analyze - surat KELUAR boleh mengisi kode_klasifikasi', () => {
  const txt = 'Lembaga Administrasi Negara\nNomor: 100/AB.02/2025\nKode: KP.01.02\nPerihal: Undangan rapat\n\nIsi surat...';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.strictEqual(r.documentDirection, 'keluar');
  assert.ok(r.fields.kode_klasifikasi && r.fields.kode_klasifikasi.value);
});

integrationTest('ParseEngine.analyze - nomor surat diekstrak apa adanya tanpa paksa arah keluar', () => {
  const txt = 'Dinas X\nNomor: 273/P.3/PDP.07.1\nPerihal: Surat pemanggilan\n\nIsi surat...';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.strictEqual(r.documentDirection, 'masuk');
  assert.strictEqual(r.fields.nomor_surat.value, '273/P.3/PDP.07.1');
});

integrationTest('ParseEngine.analyze - tanggal dateline header terbaca', () => {
  const txt = 'Lembaga Administrasi Negara\nNomor: 273/P.3/PDP.07.1\nSamarinda, 13 Desember 2025\nPerihal: Undangan\n\nIsi\n\nKepala\nBudi';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.ok(r.fields.tanggal);
  assert.strictEqual(r.fields.tanggal.value, '2025-12-13');
});

integrationTest('ParseEngine.analyze - tanggal berkata-kunci di body terbaca', () => {
  const txt = 'Dinas X\nNomor: 100/AB.02/2025\nPerihal: Rapat\n\nPada tanggal 17 Maret 2026 akan diadakan rapat.\n\nHormat kami,\nKepala';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.ok(r.fields.tanggal);
  assert.strictEqual(r.fields.tanggal.value, '2026-03-17');
});

integrationTest('ParseEngine.analyze - dateline kota di body walau tanpa blok tanda tangan', () => {
  const txt = 'Pemkot\nNomor: 5/X/2026\nPerihal: Edaran\nYth. Bapak\nSamarinda, 1 April 2026\n\nIsi surat panjang sekali di sini ya.';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.ok(r.fields.tanggal);
  assert.strictEqual(r.fields.tanggal.value, '2026-04-01');
});

integrationTest('ParseEngine.analyze - dateline header menang atas tanggal lain di isi', () => {
  const txt = 'Pemkot\nNomor: 9/IX/2026\nSamarinda, 5 Februari 2026\nPerihal: Lap\nYth Bapak\n\nKegiatan berlangsung 20 Januari 2026 hingga selesai dengan lancar.';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.ok(r.fields.tanggal);
  assert.strictEqual(r.fields.tanggal.value, '2026-02-05');
});

integrationTest('ParseEngine.analyze - tanggal polos di body (tanda tangan gambar) tetap terbaca', () => {
  const txt = 'Dinas X\nNomor: 100/AB.02/2025\nPerihal: Undangan\nYth. Bapak\n\nIsi undangan rapat di sini.\n\n13 Desember 2025';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.ok(r.fields.tanggal);
  assert.strictEqual(r.fields.tanggal.value, '2025-12-13');
});

integrationTest('ParseEngine.analyze - uraian berhenti di label field berikutnya (export OCR tanpa baris kosong)', () => {
  const txt = 'LEMBAGA ADMINISTRASI NEGARA\nNomor: 123/P.4/HK.01/2026\nPerihal: Undangan Rapat Koordinasi\nKode: HK.01\nSifat dokumen: Terbatas\nSehubungan dengan program pelatihan tahun 2026.';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.ok(r.fields.uraian_informasi_item);
  assert.strictEqual(r.fields.uraian_informasi_item.value, 'Undangan Rapat Koordinasi');
});

integrationTest('ParseEngine.analyze - sifat dokumen terbaca sebagai klasifikasi akses', () => {
  const txt = 'Lembaga Administrasi Negara\nNomor: 123/P.4/HK.01/2026\nSifat dokumen: Terbatas\nPerihal: Undangan rapat';
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.ok(r.fields.klasifikasi_akses);
  assert.strictEqual(r.fields.klasifikasi_akses.value, 'Terbatas');
});

integrationTest('ParseEngine.analyze - kepada tidak menelan baris di Tempat', () => {
  const txt = [
    'LEMBAGA ADMINISTRASI NEGARA',
    'PUSAT PENGEMBANGAN KOMPETENSI',
    'Nomor: 123/P.4/HK.01/2026',
    'Jakarta, 15 Januari 2026',
    'Kepada Yth. Kepala Bagian Umum di Tempat',
    'Perihal: Undangan Rapat Koordinasi Program Pelatihan',
    'Kode: HK.01',
    'Sifat dokumen: Terbatas',
    'Sehubungan dengan pelaksanaan program pelatihan tahun 2026,',
    'dengan ini dimohon kehadiran Bapak/Ibu pada rapat koordinasi',
    'yang akan dilaksanakan pada hari Senin, 26 Januari 2026 pukul 09.00 WIB.',
    'Demikian disampaikan, atas perhatian Bapak/Ibu diucapkan terima kasih.',
    'Kepala Pusat,',
    'Tanda tangan elektronik',
    'Dr. Uji Coba, S.E.'
  ].join('\n');
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.ok(r.fields.kepada);
  assert.strictEqual(r.fields.kepada.value, 'Kepala Bagian Umum');
  assert.strictEqual(r.fields.uraian_informasi_item.value, 'Undangan Rapat Koordinasi Program Pelatihan');
});

integrationTest('ParseEngine.analyze - urutan baris OCR Google (dateline di bawah Kepada Yth.)', () => {
  const txt = [
    'LEMBAGA ADMINISTRASI NEGARA',
    'PUSAT PENGEMBANGAN KOMPETENSI',
    'Nomor: 123/P.4/HK.01/2026',
    'Kepada Yth.',
    'Jakarta, 15 Januari 2026',
    'Kepala Bagian Umum',
    'di Tempat',
    'Perihal: Undangan Rapat Koordinasi Program',
    'Pelatihan',
    'Kode: HK.01',
    'Sifat dokumen: Terbatas',
    'Sehubungan dengan pelaksanaan program pelatihan tahun 2026, dengan ini dimohon kehadiran Bapak/Ibu pada rapat koordinasi yang akan dilaksanakan pada hari Senin, 26 Januari 2026 pukul 09.00 WIB melalui ruang rapat utama.',
    'Demikian disampaikan, atas perhatian dan kehadiran Bapak/Ibu diucapkan terima kasih.',
    'Kepala Pusat,',
    'Tanda tangan elektronik',
    'Dr. Uji Coba, S.E.'
  ].join('\n');
  const r = ParseEngine.analyze(txt, 'surat.pdf', {});
  assert.strictEqual(r.fields.kepada && r.fields.kepada.value, 'Kepala Bagian Umum');
  assert.strictEqual(r.fields.uraian_informasi_item && r.fields.uraian_informasi_item.value, 'Undangan Rapat Koordinasi Program Pelatihan');
  assert.strictEqual(r.fields.klasifikasi_akses && r.fields.klasifikasi_akses.value, 'Terbatas');
  assert.strictEqual(r.fields.tanggal && r.fields.tanggal.value, '2026-01-15');
  assert.ok(r.fields.tanda_tangan && r.fields.tanda_tangan.value && r.fields.tanda_tangan.value.nama);
  assert.strictEqual(r.fields.tanda_tangan.value.nama, 'Dr. Uji Coba, S.E');
});

// --- Ekstraksi isi dokumen via konversi (OCR/convert) ---
integrationTest('extractTextViaConversion_ - PDF kecil dengan teks: jalur cepat text_id, hapus doc sementara', () => {
  global._driveMock.copyResult = { id: 'tmp-doc-1' };
  global._driveMock.exportText = 'LAN RI Kalimantan Timur\nNomor: 100/AB.02/2025';
  const out = extractTextViaConversion_(fakeFile('file-1'), 'application/pdf');
  assert.strictEqual(out.method, 'text_id');
  assert.ok(out.text.indexOf('Kalimantan Timur') >= 0);
  assert.deepStrictEqual(global._driveMock.removed, ['tmp-doc-1']);
});

integrationTest('extractTextViaConversion_ - PDF tanpa teks: fallback ke OCR id', () => {
  global._driveMock.copyResult = { id: 'tmp-doc-1b' };
  global._driveMock.exportText = '';
  const out = extractTextViaConversion_(fakeFile('file-1b'), 'application/pdf');
  assert.strictEqual(out.method, 'ocr_id');
  assert.strictEqual(out.text, '');
  assert.ok(global._driveMock.removed.length >= 2);
});

integrationTest('extractTextViaConversion_ - Word: convert tanpa OCR', () => {
  global._driveMock.copyResult = { id: 'tmp-doc-2' };
  global._driveMock.exportText = 'Isi dokumen word';
  const out = extractTextViaConversion_(
    fakeFile('file-2'),
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  );
  assert.strictEqual(out.method, 'convert');
  assert.ok(out.text.indexOf('word') >= 0);
});

integrationTest('extractTextViaConversion_ - file terlalu besar dilewati (jaga kuota)', () => {
  const out = extractTextViaConversion_(fakeFile('file-3', 30 * 1024 * 1024), 'application/pdf');
  assert.strictEqual(out.method, 'skipped_too_large');
  assert.strictEqual(out.text, '');
});

// --- Hitung halaman PDF (jumlah lembar) ---
integrationTest('countPagesFromPdfChunk_ - ambil /Count milik /Pages, bukan outline', () => {
  const pdf = '/Type /Outlines /Count 99 /First 5 0 R\n<< /Type /Pages /Kids [3 0 R] /Count 12 >>';
  assert.strictEqual(countPagesFromPdfChunk_(pdf, true), 12);
});

integrationTest('countPagesFromPdfChunk_ - urutan key /Count sebelum /Type /Pages', () => {
  assert.strictEqual(countPagesFromPdfChunk_('<< /Count 7 /Kids [1 0 R] /Type /Pages >>', true), 7);
});

integrationTest('countPagesFromPdfChunk_ - PDF merge: ambil count terbesar (root), bukan sub-tree', () => {
  const pdf = '<< /Type /Pages /Count 10 >> ... << /Type /Pages /Count 50 /Kids [..] >>';
  assert.strictEqual(countPagesFromPdfChunk_(pdf, true), 50);
});

integrationTest('countPagesFromPdfChunk_ - fallback hitung /Type /Page hanya bila isi penuh', () => {
  const pdf = '/Type /Page x /Type /Page y /Type /Page z';
  assert.strictEqual(countPagesFromPdfChunk_(pdf, true), 3);
  assert.strictEqual(countPagesFromPdfChunk_(pdf, false), 0);
});

integrationTest('countPagesFromPdfChunk_ - /Pages tak ketemu, fallback ke /Count apa pun', () => {
  assert.strictEqual(countPagesFromPdfChunk_('no page tree here /Count 4 somewhere', false), 4);
});
