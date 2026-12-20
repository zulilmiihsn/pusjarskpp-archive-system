'use strict';

const fs = require('fs');
const path = require('path');

const MAX_LINES = 300;
const SKIP_LINE_LIMIT = new Set(['ClientAssets.html', 'ClientAssetsHeavy.html']);

function collectCodeFiles(root) {
  const results = [];
  for (const name of fs.readdirSync(root)) {
    if ((name.endsWith('.js') || name.endsWith('.html')) && !SKIP_LINE_LIMIT.has(name)) {
      results.push({ rel: name, abs: path.join(root, name) });
    }
  }
  for (const dir of ['scripts', 'tests']) {
    const absDir = path.join(root, dir);
    if (!fs.existsSync(absDir)) continue;
    for (const name of fs.readdirSync(absDir)) {
      if (name.endsWith('.js') || name.endsWith('.html')) {
        results.push({ rel: `${dir}/${name}`, abs: path.join(absDir, name) });
      }
    }
  }
  return results;
}

function verifyArchitecture(root, assert) {
  const files = collectCodeFiles(root);
  const tooLong = [];
  const crlfFiles = [];

  for (const file of files) {
    const raw = fs.readFileSync(file.abs, 'utf8');
    const lines = raw.split('\n').length;
    if (lines > MAX_LINES) tooLong.push(`${file.rel} (${lines}L)`);
    if (raw.includes('\r')) crlfFiles.push(file.rel);
  }
  assert(tooLong.length === 0, `Files exceeding ${MAX_LINES} lines: ${tooLong.join(', ')}`);
  assert(crlfFiles.length === 0, `Files with CRLF line endings: ${crlfFiles.join(', ')}`);

  // Verify zero duplicate top-level GAS function/const/let declarations across prod root .js files
  const prodJs = fs.readdirSync(root)
    .filter((f) => f.endsWith('.js') && !f.endsWith('Tests.js') && f !== 'eslint.config.js')
    .sort();
  const seen = new Map();
  const dupes = [];
  for (const file of prodJs) {
    const lines = fs.readFileSync(path.join(root, file), 'utf8').split('\n');
    for (const line of lines) {
      const m = line.match(/^(?:async\s+)?function\s+([A-Za-z_$][\w$]*)\s*\(/) ||
        line.match(/^(?:const|let|var)\s+([A-Za-z_$][\w$]*)\s*=/);
      if (!m) continue;
      if (seen.has(m[1])) {
        dupes.push(`${m[1]} (${seen.get(m[1])} & ${file})`);
      } else {
        seen.set(m[1], file);
      }
    }
  }
  assert(dupes.length === 0, `Duplicate top-level GAS declarations: ${dupes.join(', ')}`);

  // Verify Index.html include completeness & zero dangling references
  const idx = fs.readFileSync(path.join(root, 'Index.html'), 'utf8');
  const includes = [...idx.matchAll(/include_\('([^']+)'\)/g)].map((m) => `${m[1]}.html`);
  const missingIncludes = includes.filter((f) => !fs.existsSync(path.join(root, f)));
  assert(missingIncludes.length === 0, `Index.html references missing partials: ${missingIncludes.join(', ')}`);

  const allRootHtml = fs.readdirSync(root)
    .filter((f) => f.endsWith('.html') && f !== 'Index.html' && f !== 'ClientAssetsHeavy.html');
  const unincluded = allRootHtml.filter((f) => !includes.includes(f));
  assert(unincluded.length === 0, `Root HTML partials not included in Index.html: ${unincluded.join(', ')}`);

  // Ensure legacy renamed EditSubActivity.html does not return
  assert(!fs.existsSync(path.join(root, 'EditSubActivity.html')), 'Legacy EditSubActivity.html must stay renamed to ClientEditSubActivity*.html.');

  // Security & asset budget guards
  const clientApi = fs.readFileSync(path.join(root, 'ClientApi.html'), 'utf8');
  assert(clientApi.includes('function safeUrl_') && clientApi.includes('function safeImageUrl_'), 'ClientApi.html must define safeUrl_ and safeImageUrl_.');
  const heavyBytes = fs.statSync(path.join(root, 'ClientAssetsHeavy.html')).size;
  const lightBytes = fs.statSync(path.join(root, 'ClientAssets.html')).size;
  assert(heavyBytes <= 250 * 1024, `ClientAssetsHeavy.html exceeds 250KB budget (${Math.round(heavyBytes / 1024)}KB).`);
  assert(lightBytes <= 120 * 1024, `ClientAssets.html exceeds 120KB budget (${Math.round(lightBytes / 1024)}KB).`);

  // No eval, empty promise catch, or stale .gs comments in prod files
  const hygieneIssues = [];
  for (const file of files) {
    if (file.rel.startsWith('tests/') || file.rel.startsWith('scripts/')) continue;
    const raw = fs.readFileSync(file.abs, 'utf8');
    if (file.rel.startsWith('Client') && /\son[a-z]+\s*=\s*["']|\.(?:innerHTML|outerHTML)\s*\+?=|\.insertAdjacentHTML\s*\(/i.test(raw)) {
      hygieneIssues.push(file.rel + ': use delegated events and sanitized rendering');
    }
    if (/\beval\s*\(/.test(raw)) hygieneIssues.push(`${file.rel}: contains eval()`);
    if (/\.catch\s*\(\s*(?:function\s*\([^)]*\)\s*\{\s*\}|\([^)]*\)\s*=>\s*\{\s*\})\s*\)/.test(raw)) {
      hygieneIssues.push(`${file.rel}: contains empty promise .catch()`);
    }
    if (/\.gs\b/.test(raw)) hygieneIssues.push(`${file.rel}: contains stale .gs reference`);
    if (/\b(?:TODO|FIXME|HACK|XXX)\b/.test(raw)) hygieneIssues.push(`${file.rel}: contains TODO/FIXME marker`);
  }
  assert(hygieneIssues.length === 0, `Hygiene check failed: ${hygieneIssues.join(', ')}`);
}

module.exports = { verifyArchitecture };
