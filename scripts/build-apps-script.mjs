import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const BASE_PATH = path.join(ROOT, 'src', 'apps-script', 'sheet_automation.gs');
const SERVER_PATH = path.join(ROOT, 'src', 'apps-script', 'webapp_server.gs');
const HTML_PATH = path.join(ROOT, 'src', 'apps-script', 'pos_webapp.html');
const OUT_DIR = path.join(ROOT, 'dist');
const OUT_PATH = path.join(OUT_DIR, 'WarungDagoTea_AppsScript.gs');

const baseGs = fs.readFileSync(BASE_PATH, 'utf8').replace(/\r\n/g, '\n').trimEnd();
const serverGs = fs.readFileSync(SERVER_PATH, 'utf8').replace(/\r\n/g, '\n').trim();
const htmlSrc = fs.readFileSync(HTML_PATH, 'utf8').replace(/\r\n/g, '\n');

const scriptMatch = htmlSrc.match(/<script>([\s\S]*?)<\/script>/);
if (!scriptMatch) {
  throw new Error('No inline <script> block found in src/apps-script/pos_webapp.html');
}
new vm.Script(scriptMatch[1], { filename: 'pos_webapp_client.js' });

const uiFn = [
  'function htmlPosWebApp_() {',
  '  return [',
  htmlSrc.split('\n').map((line) => '    ' + JSON.stringify(line)).join(',\n'),
  "  ].join('\\n');",
  '}'
].join('\n');

const finalGs = `${baseGs}\n\n${serverGs}\n\n${uiFn}\n`;

if (finalGs.includes('\u2014')) {
  throw new Error('Unexpected em dash character found in assembled Apps Script output.');
}

const fnNames = {};
for (const m of finalGs.matchAll(/^function\s+([A-Za-z0-9_]+)\s*\(/gm)) {
  const name = m[1];
  if (fnNames[name]) throw new Error(`Duplicate top-level function definition: ${name}`);
  fnNames[name] = true;
}

new vm.Script(finalGs, { filename: 'WarungDagoTea_AppsScript.gs' });

fs.mkdirSync(OUT_DIR, { recursive: true });
fs.writeFileSync(OUT_PATH, finalGs, 'utf8');

console.log(`Built ${path.relative(ROOT, OUT_PATH)}`);
console.log(`  Lines: ${finalGs.split('\n').length}`);
console.log(`  Top-level functions: ${Object.keys(fnNames).length}`);
