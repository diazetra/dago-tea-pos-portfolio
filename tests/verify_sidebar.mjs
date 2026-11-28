import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const gsPath = path.join(ROOT, 'dist', 'WarungDagoTea_AppsScript.gs');
const gs = fs.readFileSync(gsPath, 'utf8');

new vm.Script(gs);
const ctx = vm.createContext({});
vm.runInContext(gs, ctx);
const html = ctx.htmlMonitorSuara_();

const scriptMatch = html.match(/<script>([\s\S]*?)<\/script>/);
if (!scriptMatch) throw new Error('No <script> found in sidebar HTML');
const inlineJs = scriptMatch[1];
new vm.Script(inlineJs);

const idsInJs = [...inlineJs.matchAll(/getElementById\("([^"]+)"\)/g)].map(m => m[1]);
const missingIds = idsInJs.filter(id => !html.includes(`id="${id}"`));
if (missingIds.length) throw new Error('Missing IDs in HTML: ' + missingIds.join(', '));

if (gs.includes('\u2014') || html.includes('\u2014')) throw new Error('Em dash found!');

for (const token of [
  '<html lang="id">', '<title>', '<header', '<main>', '<footer>',
  '<h1>', '<h2>', 'prefers-reduced-motion', 'cursor: pointer',
  'cursor: not-allowed', 'focus-visible'
]) {
  if (!html.includes(token)) throw new Error('Missing required token: ' + token);
}

if (/user-scalable\s*=\s*no|maximum-scale\s*=\s*1/i.test(html)) {
  throw new Error('Viewport blocks zoom!');
}

// Check all buttons have real listeners in JS
const btnIds = [...html.matchAll(/<button[^>]*id="([^"]+)"/g)].map(m => m[1]);
for (const bid of btnIds) {
  const varMatch = inlineJs.match(new RegExp(`var (\\w+) = document\\.getElementById\\("${bid}"\\)`));
  if (!varMatch) throw new Error('Button missing JS binding: ' + bid);
  if (!inlineJs.includes(varMatch[1] + '.addEventListener("click"')) {
    throw new Error('Button missing click handler: ' + bid);
  }
}

// Simulate DOM click-through for all 5 buttons and loading/empty/populated/error states (R-35)
const mkEl = (id) => ({
  id, textContent: '', innerHTML: '', className: '', value: '0.55', checked: true, disabled: false,
  children: [], listeners: {},
  classList: {
    _s: new Set(id === 'alertBox' || id === 'errorBox' || id === 'emptyBox' || id === 'orderList' ? ['hidden'] : []),
    add(c) { this._s.add(c); },
    remove(c) { this._s.delete(c); },
    contains(c) { return this._s.has(c); }
  },
  addEventListener(ev, fn) { this.listeners[ev] = fn; },
  appendChild(ch) { this.children.push(ch); return ch; },
  querySelectorAll() { return this.children.filter(c => c.classList && c.classList.contains('is-new')); },
  click() { if (this.listeners.click) this.listeners.click(); }
});
const els = {};
for (const id of new Set([...idsInJs, ...btnIds])) els[id] = mkEl(id);

let nextServerResponse = { type: 'ok', payload: { totalOrderHariIni: 0, totalBelumBungkus: 0, allIds: [], orders: [] } };
let chimePlayed = 0;
const docListeners = {};
const simCtx = vm.createContext({
  document: {
    getElementById: (id) => els[id] || (els[id] = mkEl(id)),
    createElement: (tag) => mkEl(tag),
    addEventListener: (ev, fn) => { docListeners[ev] = fn; }
  },
  window: {
    AudioContext: function () {
      this.state = 'running';
      this.currentTime = 0;
      this.resume = () => {};
      this.createOscillator = () => ({ type: '', frequency: { setValueAtTime() {} }, connect() {}, start() { chimePlayed++; }, stop() {} });
      this.createGain = () => ({ gain: { setValueAtTime() {}, exponentialRampToValueAtTime() {} }, connect() {} });
      this.destination = {};
    },
    speechSynthesis: { cancel() {}, speak() {} }
  },
  SpeechSynthesisUtterance: function (t) { this.text = t; },
  setInterval: () => 1,
  clearInterval: () => {},
  setTimeout: (fn) => { fn(); return 1; },
  google: {
    script: {
      run: {
        withSuccessHandler(okFn) {
          return {
            withFailureHandler(errFn) {
              return {
                cekPesananTerbaru() {
                  if (nextServerResponse.type === 'ok') okFn(nextServerResponse.payload);
                  else errFn({ message: nextServerResponse.message });
                }
              };
            }
          };
        }
      }
    }
  }
});
vm.runInContext(inlineJs, simCtx);

// 1. Initial load -> empty state visible
if (els.emptyBox.classList.contains('hidden')) throw new Error('Empty state did not show on 0 orders');
// 2. Click btnToggle -> activates monitor & updates badge
els.btnToggle.click();
if (els.statusText.textContent !== 'Aktif') throw new Error('btnToggle did not activate monitor');
// 3. Click btnTest -> plays chime
const beforeChime = chimePlayed;
els.btnTest.click();
if (chimePlayed <= beforeChime) throw new Error('btnTest did not trigger audio chime');
// 4. Simulate new incoming order via btnRefresh -> populates orderList & shows alertBox
nextServerResponse = {
  type: 'ok',
  payload: {
    totalOrderHariIni: 1,
    totalBelumBungkus: 1,
    allIds: ['row2'],
    orders: [{ id: 'row2', jam: '16:30', nama: 'Bu Rina', detail: '2x Lontong Sayur', catatan: '', layanan: 'Ambil Sendiri', total: 20000, statusBayar: 'Belum Bayar' }]
  }
};
els.btnRefresh.click();
if (els.orderList.classList.contains('hidden') || els.orderList.children.length !== 1) throw new Error('orderList did not render populated order');
if (els.alertBox.classList.contains('hidden')) throw new Error('alertBox did not appear on new order');
// 5. Click btnDismiss -> hides alertBox; verify Escape handler also registered
els.btnDismiss.click();
if (!els.alertBox.classList.contains('hidden')) throw new Error('btnDismiss did not hide alertBox');
if (typeof docListeners.keydown !== 'function') throw new Error('Missing Escape keydown handler');
els.alertBox.classList.remove('hidden');
docListeners.keydown({ key: 'Escape' });
if (!els.alertBox.classList.contains('hidden')) throw new Error('Escape key did not dismiss alertBox');
// 6. Simulate server failure -> errorBox visible, then click btnRetry -> recovers
nextServerResponse = { type: 'err', message: 'Koneksi terputus' };
els.btnRefresh.click();
if (els.errorBox.classList.contains('hidden')) throw new Error('errorBox did not show on failure');
nextServerResponse = { type: 'ok', payload: { totalOrderHariIni: 1, totalBelumBungkus: 1, allIds: ['row2'], orders: [{ id: 'row2', jam: '16:30', nama: 'Bu Rina', detail: '2x Lontong Sayur', catatan: '', layanan: 'Ambil Sendiri', total: 20000, statusBayar: 'Belum Bayar' }] } };
els.btnRetry.click();
if (!els.errorBox.classList.contains('hidden')) throw new Error('btnRetry did not recover from error');
// 7. Stop monitor via btnToggle
els.btnToggle.click();
if (els.statusText.textContent !== 'Nonaktif') throw new Error('btnToggle did not deactivate monitor');

console.log('ALL CHECKS PASSED!');
console.log('GS lines:', gs.split(/\r?\n/).length);
console.log('HTML bytes:', html.length);
console.log('Verified buttons (' + btnIds.length + '):', btnIds.join(', '));
console.log('Verified DOM IDs (' + idsInJs.length + '):', idsInJs.join(', '));
console.log('Simulated click-through: empty -> activate -> tes bunyi -> new order alert -> dismiss -> error -> retry -> deactivate: OK');
