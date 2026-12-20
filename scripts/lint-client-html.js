'use strict';

const fs = require('fs');
const path = require('path');
const { ESLint } = require('eslint');

const ROOT = path.resolve(__dirname, '..');
const MAX_LINES = 300;
const SKIP_FILES = new Set(['ClientAssets.html', 'ClientAssetsHeavy.html']);

function extractScripts(html) {
  const blocks = [];
  const re = /<script\b[^>]*>([\s\S]*?)<\/script>/gi;
  let match;
  while ((match = re.exec(html)) !== null) {
    blocks.push(match[1]);
  }
  return blocks;
}

function collectTopLevelDecls(code) {
  const decls = [];
  const lines = code.split('\n');
  let baseIndent = null;
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    if (!line.trim() || /^\s*\/\//.test(line) || /^\s*\/\*/.test(line)) continue;
    const indentMatch = line.match(/^(\s*)/);
    const indent = indentMatch ? indentMatch[1].length : 0;
    if (baseIndent === null) baseIndent = indent;
    if (indent > baseIndent) continue;
    const trimmed = line.trim();
    const fnMatch = trimmed.match(/^(?:async\s+)?function\s+([A-Za-z_$][\w$]*)\s*\(/);
    if (fnMatch) {
      decls.push({ name: fnMatch[1], line: i + 1 });
      continue;
    }
    const varMatch = trimmed.match(/^(?:const|let|var)\s+([A-Za-z_$][\w$]*)\s*=/);
    if (varMatch) {
      decls.push({ name: varMatch[1], line: i + 1 });
    }
  }
  return decls;
}

async function main() {
  const files = fs.readdirSync(ROOT)
    .filter((f) => f.endsWith('.html') && f.startsWith('Client') && !SKIP_FILES.has(f))
    .sort();

  const eslint = new ESLint({
    overrideConfigFile: true,
    overrideConfig: [
      {
        languageOptions: {
          ecmaVersion: 2022,
          sourceType: 'script'
        },
        rules: {
          'no-undef': 'off',
          'no-redeclare': 'error',
          'no-constant-condition': ['error', { checkLoops: false }],
          'no-empty': ['error', { allowEmptyCatch: false }],
          'no-var': 'error',
          'prefer-const': ['warn', { destructuring: 'all' }],
          'eqeqeq': ['error', 'always', { null: 'ignore' }]
        }
      }
    ]
  });

  const errors = [];
  const seenDecls = new Map();

  for (const file of files) {
    const fullPath = path.join(ROOT, file);
    const raw = fs.readFileSync(fullPath, 'utf8');
    const lineCount = raw.split('\n').length;
    if (lineCount > MAX_LINES) {
      errors.push(`${file}: ${lineCount} lines (max ${MAX_LINES})`);
    }
    if (raw.includes('\r')) {
      errors.push(`${file}: contains CRLF line endings (expected LF)`);
    }

    const scripts = extractScripts(raw);
    for (let idx = 0; idx < scripts.length; idx++) {
      const body = scripts[idx];
      try {
        new Function(body);
      } catch (err) {
        errors.push(`${file} [script #${idx + 1}]: syntax error: ${err.message}`);
        continue;
      }

      if (/\.catch\s*\(\s*(?:function\s*\([^)]*\)\s*\{\s*\}|\([^)]*\)\s*=>\s*\{\s*\})\s*\)/.test(body)) {
        errors.push(`${file}: contains empty promise .catch()`);
      }

      const decls = collectTopLevelDecls(body);
      for (const decl of decls) {
        if (seenDecls.has(decl.name)) {
          errors.push(`${file}: duplicate top-level identifier "${decl.name}" (already in ${seenDecls.get(decl.name)})`);
        } else {
          seenDecls.set(decl.name, file);
        }
      }

      const results = await eslint.lintText(body, { filePath: path.join(ROOT, `${file}.script.js`) });
      for (const res of results) {
        for (const msg of res.messages) {
          if (msg.severity === 2) {
            errors.push(`${file}:${msg.line}:${msg.column} [${msg.ruleId || 'parse'}] ${msg.message}`);
          }
        }
      }
    }
  }

  if (errors.length > 0) {
    console.error(`Client HTML lint failed (${errors.length} issue(s)):`);
    for (const err of errors) {
      console.error('  - ' + err);
    }
    process.exit(1);
  }

  console.log(`Client HTML lint passed (${files.length} files, ${seenDecls.size} unique top-level symbols).`);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
