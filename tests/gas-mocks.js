const fs = require('fs');
const path = require('path');

// Basic GAS Mocks
const Properties = {};
global.PropertiesService = {
  getScriptProperties: () => ({
    getProperties: () => ({ ...Properties }),
    getProperty: (k) => Properties[k],
    setProperty: (k, v) => Properties[k] = v,
    deleteProperty: (k) => delete Properties[k]
  })
};

const Cache = {};
global.CacheService = {
  getScriptCache: () => ({
    get: (k) => Cache[k] || null,
    put: (k, v, exp) => Cache[k] = v,
    remove: (k) => delete Cache[k]
  })
};

global.Utilities = {
  getUuid: () => Math.random().toString(36).substring(2, 15) + Math.random().toString(36).substring(2, 15),
  base64EncodeWebSafe: (str) => Buffer.from(str).toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''),
  computeDigest: () => [1,2,3,4,5,6,7,8,9,0,1,2,3,4,5,6],
  DigestAlgorithm: { SHA_256: 'SHA_256' },
  Charset: { UTF_8: 'UTF-8' },
  formatDate: (d, tz, format) => d.toISOString(),
  sleep: (ms) => {}
};

global.Session = {
  getEffectiveUser: () => ({
    getEmail: () => 'admin@example.com'
  }),
  // Identitas Google aktif = owner mock.
  // Sesi via makeSession tak set activeEmail, jadi binding lunak requireAuth_ tetap dilewati.
  getActiveUser: () => ({
    getEmail: () => 'admin@example.com'
  })
};

global.Logger = {
  log: console.log
};

// Very basic Drive Mock
const mockFiles = {};
global.DriveApp = {
  Access: {
    PRIVATE: 'PRIVATE',
    ANYONE_WITH_LINK: 'ANYONE_WITH_LINK'
  },
  Permission: {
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
    const id = Utilities.getUuid();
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
    const id = Utilities.getUuid();
    mockFiles[id] = { id, name, getId: () => id, getName: () => name };
    return mockFiles[id];
  }
};

global.HtmlService = {
  createHtmlOutputFromFile: (name) => ({
    getContent: () => '{}'
  })
};

// Fake LockService
global.LockService = {
  getScriptLock: () => ({
    hasLock: () => false,
    waitLock: () => {},
    tryLock: () => true,
    releaseLock: () => {}
  })
};

// Fake ScriptApp
global.ScriptApp = {
  getProjectTriggers: () => [],
  newTrigger: () => ({ timeBased: () => ({ everyHours: () => ({ create: () => ({}) }) }) }),
  getOAuthToken: () => 'mock-oauth-token'
};

// Advanced Drive service mock (configurable per test via _driveMock)
const _driveMock = { copyResult: null, removed: [], exportText: '' };
global._driveMock = _driveMock;
global.Drive = {
  Files: {
    copy: (resource, fileId, optArgs) => _driveMock.copyResult || { id: 'tmp-doc-' + fileId },
    remove: (id) => { _driveMock.removed.push(id); },
    get: (id, opts) => ({ id: id, parents: [] }),
    list: () => ({ files: [] })
  }
};

// UrlFetchApp mock — returns _driveMock.exportText as the exported plain text
global.UrlFetchApp = {
  fetch: (url, opts) => ({
    getResponseCode: () => 200,
    getContentText: () => _driveMock.exportText || ''
  })
};

// Load actual GAS code into NodeJS sandbox (using eval)
function loadGasScripts() {
  const root = path.resolve(__dirname, '..');
  const files = [
    'ConfigConstants.js', 'ConfigHelpers.js', 'PureFunctions.js', 'Validator.js', 'ParseEngine.js', 'MetadataService.js', 'SecurityHelpers.js', 'ConfigRepository.js',
    'ConfigService.js', 'CacheHelper.js', 'DriveHelpers.js', 'DriveArchiveService.js', 'DriveService.js', 'SheetHelpers.js', 'SpreadsheetService.js',
    'WorkspaceSetupDriveHelpers.js', 'WorkspaceSetup.js', 'WorkspaceSetupFileSync.js', 'AuthService.js', 'SystemLogger.js', 'VersionService.js', 'AccountController.js', 'SettingsController.js',
    'WorkspaceController.js', 'TemplateController.js', 'TutorialController.js', 'SubActivityController.js', 'ArchiveController.js',
    'DriveController.js', 'Code.js'
  ];
  let fullCode = '';
  for (const f of files) {
    let content = fs.readFileSync(path.join(root, f), 'utf8');
    // strip out 'use strict'; at module level
    content = content.replace(/'use strict';/g, '');
    fullCode += content + '\n\n';
  }
  
  // We eval the combined code in global scope
  const script = new (require('vm').Script)(fullCode);
  script.runInThisContext();
}

module.exports = {
  loadGasScripts,
  Properties,
  Cache,
  mockFiles,
  resetMocks: () => {
    Object.keys(Properties).forEach(k => delete Properties[k]);
    Object.keys(Cache).forEach(k => delete Cache[k]);
    Object.keys(mockFiles).forEach(k => delete mockFiles[k]);
    _driveMock.copyResult = null;
    _driveMock.removed = [];
    _driveMock.exportText = '';
  }
};
