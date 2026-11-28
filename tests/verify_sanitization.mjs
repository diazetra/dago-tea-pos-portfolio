import fs from 'node:fs';
import path from 'node:path';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

// Forbidden production identifiers, private links, and local machine paths
const FORBIDDEN_PATTERNS = [
  { label: 'Production Spreadsheet ID', re: /19qbT-rKC1znnbqQczxbHxjRIXg_9bfNkKWWgftUYoaY/ },
  { label: 'Production Apps Script Deployment ID', re: /AKfycb[A-Za-z0-9_-]{30,}/ },
  { label: 'Production QRIS Drive ID', re: /19xgddumCJ5ZQOB5eoLKg7rbPYSgLxdm_/ },
  { label: 'Production Payment Folder ID', re: /1iAKJBDXufbMmqEau2Mj1S941Ado7aB2X/ },
  { label: 'Production Drive Asset IDs', re: /1wKOzD0BPMon-iRAnCzsHFeQeQ5OrBCsE|1NXtzGk7L5gWy27iiGd5ZcbhTLgiLZBIk|1CmsFuXnH7aqYYFRy2JvSzSivnR5ssa2K/ },
  { label: 'Private Figma File Key', re: /XQ3NG2zO05D4LcSuf7EWoX/ },
  { label: 'Real Halal Certificate ID', re: /ID32410029295160925/ },
  { label: 'Real Store Street Address', re: /Singosari/i },
  { label: 'Real Admin Phone Number', re: /081809998268/ },
  { label: 'Production Form URL', re: /VfFPcPyuYuHZYWn99/ },
  { label: 'Local Windows Machine Path', re: /C:[\\/]Users[\\/]/i },
  { label: 'Em Dash Character', re: /\u2014/ }
];

const TEXT_EXTS = new Set(['.js', '.mjs', '.gs', '.html', '.json', '.md', '.css', '.txt']);
const IGNORE_DIRS = new Set(['.git', 'node_modules', 'icons', 'screenshots']);

function walk(dir, out = []) {
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    if (IGNORE_DIRS.has(entry.name)) continue;
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) walk(full, out);
    else if (TEXT_EXTS.has(path.extname(entry.name).toLowerCase())) out.push(full);
  }
  return out;
}

const files = walk(ROOT);
assert.ok(files.length > 0, 'No text files discovered to scan');

const violations = [];
for (const file of files) {
  // Skip this check file itself because it contains the regex patterns
  if (path.resolve(file) === path.resolve(fileURLToPath(import.meta.url))) continue;
  const content = fs.readFileSync(file, 'utf8');
  for (const rule of FORBIDDEN_PATTERNS) {
    if (rule.re.test(content)) {
      violations.push(`${path.relative(ROOT, file)} matched ${rule.label}`);
    }
  }
}

assert.deepEqual(violations, [], `Sanitization audit failed:\n  - ${violations.join('\n  - ')}`);
console.log(`PASS Sanitization audit passed across ${files.length - 1} repository files (0 leaked IDs, 0 personal paths, 0 em dashes)`);
