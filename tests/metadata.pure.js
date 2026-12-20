'use strict';

// Loads real production GAS pure/extractor/parse-engine modules into an isolated
// VM context for Node.js unit tests without duplicating production logic.

const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const PURE_PROD_FILES = [
  'ConfigConstants.js',
  'ConfigHelpers.js',
  'PureFunctions.js',
  'PureNumberingHelpers.js',
  'DriveHelpers.js',
  'MetadataExtractors.js',
  'MetadataService.js',
  'ParseEngineNormalize.js',
  'ParseEngineDateExtractors.js',
  'ParseEngineHeaderExtractors.js',
  'ParseEnginePartyExtractors.js',
  'ParseEngine.js'
];

function loadPureSandbox() {
  const root = path.resolve(__dirname, '..');
  const context = vm.createContext({
    console,
    Date,
    Math,
    JSON,
    Array,
    Object,
    String,
    Number,
    Boolean,
    RegExp,
    Error,
    TypeError,
    RangeError,
    Map,
    Set,
    Utilities: {
      formatDate: (d) => d.toISOString().slice(0, 10),
      getUuid: () => '00000000-0000-4000-8000-000000000000',
      sleep: () => {}
    },
    Session: {
      getScriptTimeZone: () => 'Asia/Makassar'
    },
    Logger: {
      log: () => {}
    }
  });

  const source = PURE_PROD_FILES.map((file) => {
    const raw = fs.readFileSync(path.join(root, file), 'utf8');
    return '// === ' + file + ' ===\n' + raw.replace(/'use strict';/g, '');
  }).join('\n\n') + '\n\n({ ParseEngine, MetadataService });';

  const lexicalExports = new vm.Script(source, { filename: 'pure-prod-bundle.js' }).runInContext(context);
  return { context, lexicalExports };
}

const { context, lexicalExports } = loadPureSandbox();

// Legacy pure helper shims retained for existing unit test assertions.
function isEmpty_(value) {
  return value === undefined || value === null || String(value).trim() === '';
}

function safeJsonParse_(str, fallback) {
  try {
    return JSON.parse(str);
  } catch (err) {
    return err ? fallback : fallback;
  }
}

module.exports = {
  extractNomorSurat_: context.extractNomorSurat_,
  extractKodeKlasifikasi_: context.extractKodeKlasifikasi_,
  extractDate_: context.extractDate_,
  extractTingkatPerkembangan_: context.extractTingkatPerkembangan_,
  extractKlasifikasiAkses_: context.extractKlasifikasiAkses_,
  extractUraian_: context.extractUraian_,
  cleanUraian_: context.cleanUraian_,
  buildFinalFileName_: context.buildFinalFileName_,
  sanitizeFilePart_: context.sanitizeFilePart_,
  pad2_: context.pad2_,
  cleanId_: context.cleanId_,
  isTrue_: context.isTrue_,
  slug_: context.slug_,
  normalizeSheetName_: context.normalizeSheetName_,
  isEmpty_,
  safeJsonParse_,
  parseExistingFileName_: context.parseExistingFileName_,
  escapeDriveQueryValue_: context.escapeDriveQueryValue_,
  normalizeHexColor_: context.normalizeHexColor_,
  classifyDocumentType_: lexicalExports.ParseEngine.classifyDocumentType,
  normalizeTextPE_: lexicalExports.ParseEngine.normalizeText,
  ParseEngine: lexicalExports.ParseEngine,
  MetadataService: lexicalExports.MetadataService
};
