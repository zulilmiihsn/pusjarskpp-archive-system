'use strict';

const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const Properties = {};
global.PropertiesService = {
  getScriptProperties: () => ({
    getProperties: () => ({ ...Properties }),
    getProperty: (k) => Properties[k],
    setProperty: (k, v) => { Properties[k] = v; },
    deleteProperty: (k) => { delete Properties[k]; }
  })
};

const Cache = {};
global.CacheService = {
  getScriptCache: () => ({
    get: (k) => Cache[k] || null,
    put: (k, v) => { Cache[k] = v; },
    remove: (k) => { delete Cache[k]; }
  })
};

global.Utilities = {
  getUuid: () => Math.random().toString(36).substring(2, 15) + Math.random().toString(36).substring(2, 15),
  base64EncodeWebSafe: (str) => Buffer.from(str).toString('base64')
    .replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''),
  computeDigest: () => [1, 2, 3, 4, 5, 6, 7, 8, 9, 0, 1, 2, 3, 4, 5, 6],
  DigestAlgorithm: { SHA_256: 'SHA_256' },
  Charset: { UTF_8: 'UTF-8' },
  formatDate: (d) => d.toISOString(),
  sleep: () => {}
};

global.Session = {
  getEffectiveUser: () => ({ getEmail: () => 'admin@example.com' }),
  getActiveUser: () => ({ getEmail: () => 'admin@example.com' }),
  getScriptTimeZone: () => 'Asia/Makassar'
};

global.Logger = {
  log: console.log
};

const mockFiles = {};
global.DriveApp = {
  Access: {
    PRIVATE: 'PRIVATE',
    ANYONE_WITH_LINK: 'ANYONE_WITH_LINK'
  },
  Permission: {
    NONE: 'NONE',
    VIEW: 'VIEW'
  },
  getFileById: (id) => {
    if (!mockFiles[id]) throw new Error('File not found: ' + id);
    return mockFiles[id];
  },
  getFolderById: (id) => {
    if (!mockFiles[id]) throw new Error('Folder not found: ' + id);
    return mockFiles[id];
  },
  createFolder: (name) => {
    const id = global.Utilities.getUuid();
    mockFiles[id] = { id, name, getId: () => id, getName: () => name, setTrashed: () => {}, moveTo: () => {} };
    return mockFiles[id];
  }
};

global.SpreadsheetApp = {
  openById: (id) => {
    if (!mockFiles[id]) throw new Error('Spreadsheet not found');
    return mockFiles[id];
  },
  create: (name) => {
    const id = global.Utilities.getUuid();
    mockFiles[id] = { id, name, getId: () => id, getName: () => name };
    return mockFiles[id];
  }
};

global.HtmlService = {
  createHtmlOutputFromFile: () => ({ getContent: () => '{}' })
};

global.LockService = {
  getScriptLock: () => ({
    hasLock: () => false,
    waitLock: () => {},
    tryLock: () => true,
    releaseLock: () => {}
  })
};

global.ScriptApp = {
  getProjectTriggers: () => [],
  newTrigger: () => ({ timeBased: () => ({ everyHours: () => ({ create: () => ({}) }) }) }),
  getOAuthToken: () => 'mock-oauth-token'
};

const _driveMock = { copyResult: null, removed: [], exportText: '' };
global._driveMock = _driveMock;
global.Drive = {
  Files: {
    copy: (_resource, fileId) => _driveMock.copyResult || { id: 'tmp-doc-' + fileId },
    remove: (id) => { _driveMock.removed.push(id); },
    get: (id) => ({ id, parents: [] }),
    list: () => ({ files: [] })
  }
};

global.UrlFetchApp = {
  fetch: () => ({
    getResponseCode: () => 200,
    getContentText: () => _driveMock.exportText || ''
  })
};

const FOUNDATION_FILES = [
  'ConfigConstants.js',
  'ConfigHelpers.js',
  'PureFunctions.js',
  'PureNumberingHelpers.js',
  'SecurityHelpers.js',
  'SecurityWorkspaceScope.js',
  'AuthSessionStore.js',
  'SheetHelpers.js',
  'ParseEngineNormalize.js',
  'ParseEngineDateExtractors.js',
  'ParseEngineHeaderExtractors.js',
  'ParseEnginePartyExtractors.js',
  'ParseEngine.js',
  'MetadataExtractors.js',
  'MetadataService.js'
];

const FACADE_FILES = new Set([
  'ConfigRepository.js',
  'ConfigService.js',
  'CacheHelper.js',
  'DriveService.js',
  'SpreadsheetService.js',
  'AuthService.js',
  'WorkspaceSetup.js',
  'SystemLogger.js',
  'VersionService.js',
  'MonitoringService.js',
  'ObservabilityService.js',
  'Validator.js'
]);

function fileOrderBucket(name) {
  if (FACADE_FILES.has(name)) return 1;
  if (name.endsWith('Controller.js')) return 2;
  if (name === 'Code.js') return 4;
  if (name.startsWith('Code')) return 3;
  return 0;
}

function discoverGasScriptFiles(rootDir) {
  const all = fs.readdirSync(rootDir).filter((file) => (
    file.endsWith('.js') &&
    !file.endsWith('Tests.js') &&
    file !== 'eslint.config.js'
  ));
  const foundation = FOUNDATION_FILES.filter((file) => all.includes(file));
  const foundationSet = new Set(foundation);
  const remaining = all
    .filter((file) => !foundationSet.has(file))
    .sort((a, b) => fileOrderBucket(a) - fileOrderBucket(b) || a.localeCompare(b));
  return foundation.concat(remaining);
}

let gasScriptsLoaded = false;
let loadedScriptFiles = [];

function loadGasScripts() {
  if (gasScriptsLoaded) return loadedScriptFiles;
  const root = path.resolve(__dirname, '..');
  const files = discoverGasScriptFiles(root);
  const chunks = files.map((file) => {
    const content = fs.readFileSync(path.join(root, file), 'utf8').replace(/'use strict';/g, '');
    return '// === ' + file + ' ===\n' + content;
  });
  const script = new vm.Script(chunks.join('\n\n'), { filename: 'gas-bundle.js' });
  script.runInThisContext();
  gasScriptsLoaded = true;
  loadedScriptFiles = files;
  return loadedScriptFiles;
}

function resetMocks() {
  Object.keys(Properties).forEach((k) => { delete Properties[k]; });
  Object.keys(Cache).forEach((k) => { delete Cache[k]; });
  Object.keys(mockFiles).forEach((k) => { delete mockFiles[k]; });
  _driveMock.copyResult = null;
  _driveMock.removed = [];
  _driveMock.exportText = '';
}

module.exports = {
  loadGasScripts,
  discoverGasScriptFiles,
  Properties,
  Cache,
  mockFiles,
  resetMocks
};
