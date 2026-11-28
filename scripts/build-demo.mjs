import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const HTML_SRC_PATH = path.join(ROOT, 'src', 'apps-script', 'pos_webapp.html');
const DEMO_JS_PATH = path.join(ROOT, 'scripts', 'demo-backend.js');
const OUT_PATH = path.join(ROOT, 'index.html');

const posHtml = fs.readFileSync(HTML_SRC_PATH, 'utf8').replace(/\r\n/g, '\n');
const demoBackendJs = fs.readFileSync(DEMO_JS_PATH, 'utf8').replace(/\r\n/g, '\n');

// Validate syntax of demo backend JS
new vm.Script(demoBackendJs, { filename: 'demo-backend.js' });

const demoHeadAdditions = `  <meta name="description" content="Interactive live demo of Dago Téa POS: 10-module point of sale, kitchen display, 40-item HPP ingredient calculator, and period reporting built with Google Apps Script and PWA.">
  <link rel="icon" type="image/png" sizes="192x192" href="./src/pwa/icons/icon-192.png">
  <style>
    .demo-ribbon {
      position: sticky;
      top: 0;
      z-index: 50;
      background-color: #023B27;
      color: #F7F8F7;
      border-bottom: 1px solid #C89F52;
      padding: 8px 16px;
      font-size: 13px;
      line-height: 18px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      flex-wrap: wrap;
    }
    .demo-ribbon.hidden { display: none !important; }
    .demo-ribbon-left {
      display: flex;
      align-items: center;
      gap: 8px;
      flex-wrap: wrap;
    }
    .demo-pill {
      display: inline-flex;
      align-items: center;
      padding: 2px 8px;
      border-radius: 9999px;
      background-color: #C89F52;
      color: #181818;
      font-weight: 700;
      font-size: 11px;
      letter-spacing: 0.03em;
      text-transform: uppercase;
    }
    .demo-ribbon-actions {
      display: flex;
      align-items: center;
      gap: 6px;
      flex-wrap: wrap;
    }
    .demo-rbtn {
      min-height: 30px;
      padding: 4px 10px;
      border-radius: 6px;
      border: 1px solid rgba(247, 248, 247, 0.3);
      background-color: rgba(255, 255, 255, 0.08);
      color: #F7F8F7;
      font-size: 12px;
      font-weight: 600;
      cursor: pointer;
      text-decoration: none;
    }
    .demo-rbtn:hover { background-color: rgba(255, 255, 255, 0.18); }
    .demo-rbtn-gold {
      background-color: #FAEDC8;
      color: #181818;
      border-color: #C89F52;
    }
    .demo-rbtn-gold:hover { background-color: #F3DFA8; }
    @media (max-width: 640px) {
      .demo-ribbon { font-size: 12px; padding: 8px 12px; }
    }
  </style>
  <script>
${demoBackendJs}
  </script>`;

const demoRibbonHtml = `  <div id="portfolioDemoRibbon" class="demo-ribbon" role="region" aria-label="Interactive Portfolio Demo">
    <div class="demo-ribbon-left">
      <span class="demo-pill">Live Demo</span>
      <span>Interactive mock backend in your browser. Owner PIN: <strong class="num">123456</strong></span>
    </div>
    <div class="demo-ribbon-actions">
      <button type="button" id="demoSwitchStaff" class="demo-rbtn">Mode Kasir</button>
      <button type="button" id="demoSwitchOwner" class="demo-rbtn demo-rbtn-gold">Mode Pemilik</button>
      <button type="button" id="demoResetState" class="demo-rbtn">Reset Data</button>
      <button type="button" id="demoHideRibbon" class="demo-rbtn" aria-label="Tutup banner demo">Tutup</button>
    </div>
  </div>`;

let demoHtml = posHtml.replace('</head>', `${demoHeadAdditions}\n</head>`);
demoHtml = demoHtml.replace('<body>', `<body>\n${demoRibbonHtml}`);

// Update title cleanly for portfolio demo
demoHtml = demoHtml.replace(
  '<title>Dago Téa POS · Aplikasi Kasir &amp; Dapur</title>',
  '<title>Dago Téa POS · Interactive Portfolio Demo</title>'
);

if (demoHtml.includes('\u2014')) {
  throw new Error('Em dash detected in generated index.html');
}

fs.writeFileSync(OUT_PATH, demoHtml, 'utf8');
console.log(`Built interactive demo ${path.relative(ROOT, OUT_PATH)} (${demoHtml.length} bytes)`);
