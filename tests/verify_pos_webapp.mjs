import fs from 'node:fs';
import vm from 'node:vm';
import assert from 'node:assert/strict';

import path from 'node:path';
import { fileURLToPath } from 'node:url';
const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const GS_PATH = path.join(ROOT, 'dist', 'WarungDagoTea_AppsScript.gs');
const code = fs.readFileSync(GS_PATH, 'utf8');

// =========================================================================
// 1. WCAG 2.1 AA CONTRAST VERIFICATION
// =========================================================================
function hexToRgb(hex) {
  const h = hex.replace('#', '');
  return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];
}
function relLum(hex) {
  const [r, g, b] = hexToRgb(hex).map((c) => {
    const s = c / 255;
    return s <= 0.03928 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
  });
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}
function contrast(a, b) {
  const l1 = relLum(a), l2 = relLum(b);
  return (Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05);
}

const pairs = [
  ['Light Text/Primary on Surface/Primary', '#181818', '#FAF7F2', 4.5],
  ['Light Text/Primary on Surface/Secondary', '#181818', '#FFFFFF', 4.5],
  ['Light Text/Secondary on Surface/Secondary', '#4C5550', '#FFFFFF', 4.5],
  ['Light Text/Secondary on Sidebar Subtle', '#4C5550', '#EDF3EF', 4.5],
  ['Light Text/Inverted on Action/Primary', '#F7F8F7', '#034B32', 4.5],
  ['Light Text/Inverted on Action/Primary-Hover', '#F7F8F7', '#03593C', 4.5],
  ['Light Text/Primary on Action/Warning', '#181818', '#FAEDC8', 4.5],
  ['Light Text/Inverted on Action/Error', '#F7F8F7', '#991B1B', 4.5],
  ['Light Text/Info on Surface/Info-subtle', '#034B32', '#ECF6F1', 4.5],
  ['Light Text/Success on Surface/Success-subtle', '#0F5835', '#EEF9F2', 4.5],
  ['Light Text/Warning on Surface/Warning-subtle', '#63460D', '#FDF8EB', 4.5],
  ['Light Text/Error on Surface/Error-subtle', '#991B1B', '#FDF2F2', 4.5],
  ['Dark Text/Primary on Surface/Primary', '#F7F8F7', '#181818', 4.5],
  ['Dark Text/Secondary on Surface/Secondary', '#C5CCC8', '#272727', 4.5],
  ['Dark Text/Inverted on Action/Primary', '#F7F8F7', '#066343', 4.5],
  ['Dark Text/Primary on Action/Warning', '#181818', '#DFB55B', 4.5],
  ['Dark Text/Inverted on Action/Error', '#F7F8F7', '#A82626', 4.5],
  ['Dark Text/Info on Surface/Info-subtle', '#6AD2A5', '#163327', 4.5],
  ['Dark Text/Success on Surface/Success-subtle', '#6FD99F', '#163022', 4.5],
  ['Dark Text/Warning on Surface/Warning-subtle', '#F2CB78', '#332914', 4.5],
  ['Dark Text/Error on Surface/Error-subtle', '#F28B8B', '#3A1B1B', 4.5]
];

console.log('--- WCAG 2.1 AA CONTRAST CHECKS ---');
for (const [label, fg, bg, minRatio] of pairs) {
  const ratio = contrast(fg, bg);
  assert.ok(ratio >= minRatio, `WCAG FAIL: ${label} (${fg} on ${bg}) = ${ratio.toFixed(2)}:1 < ${minRatio}:1`);
  console.log(`  PASS ${ratio.toFixed(2)}:1  ${label}`);
}

// =========================================================================
// 2. STATIC CHECKS (NO EM DASH, ALL 10 VIEWS, VIEWPORT META)
// =========================================================================
assert.equal((code.match(/\u2014/g) || []).length, 0, 'Em dash found in GS file');

// =========================================================================
// 3. APPS SCRIPT VM MOCK + SECURITY & FUNCTIONAL TESTS
// =========================================================================
function colToIdx(colStr) {
  let n = 0;
  for (let i = 0; i < colStr.length; i++) n = n * 26 + (colStr.charCodeAt(i) - 64);
  return n;
}
function parseA1(a1) {
  const m = a1.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+)?)?$/);
  if (!m) throw new Error('Bad A1: ' + a1);
  const c1 = colToIdx(m[1]), r1 = parseInt(m[2], 10);
  const c2 = m[3] ? colToIdx(m[3]) : c1;
  const r2 = m[4] ? parseInt(m[4], 10) : (m[3] ? null : r1);
  return { r1, c1, r2, c2 };
}

class MockSheet {
  constructor(name, rows = 80, cols = 20) {
    this.name = name;
    this.cols = cols;
    this.grid = Array.from({ length: rows }, () => Array(cols).fill(''));
  }
  getName() { return this.name; }
  getMaxRows() { return this.grid.length; }
  getMaxColumns() { return this.cols; }
  insertRowAfter() { this.grid.push(Array(this.cols).fill('')); }
  insertRowsAfter(_, n) { for (let i = 0; i < n; i++) this.grid.push(Array(this.cols).fill('')); }
  insertColumnsAfter(_, n) {
    this.cols += n;
    for (let r = 0; r < this.grid.length; r++) {
      for (let i = 0; i < n; i++) this.grid[r].push('');
    }
  }
  getLastRow() {
    for (let r = this.grid.length - 1; r >= 0; r--) {
      if (this.grid[r].some((v) => v !== '' && v !== null && v !== undefined && v !== false)) return r + 1;
    }
    return 1;
  }
  getRange(a, b, numRows, numCols) {
    let r1, c1, r2, c2;
    if (typeof a === 'string') {
      const p = parseA1(a);
      r1 = p.r1; c1 = p.c1;
      r2 = p.r2 || this.grid.length;
      c2 = p.c2;
    } else {
      r1 = a; c1 = b;
      r2 = r1 + (numRows || 1) - 1;
      c2 = c1 + (numCols || 1) - 1;
    }
    const self = this;
    return {
      getValues() {
        const out = [];
        for (let r = r1 - 1; r < r2; r++) {
          const row = [];
          for (let c = c1 - 1; c < c2; c++) row.push(self.grid[r] ? self.grid[r][c] : '');
          out.push(row);
        }
        return out;
      },
      getValue() { return self.grid[r1 - 1]?.[c1 - 1] ?? ''; },
      getDisplayValue() { return String(self.grid[r1 - 1]?.[c1 - 1] ?? ''); },
      setValue(v) {
        while (self.grid.length < r1) self.grid.push(Array(16).fill(''));
        self.grid[r1 - 1][c1 - 1] = v;
      },
      setValues(vals) {
        for (let i = 0; i < vals.length; i++) {
          while (self.grid.length < r1 + i) self.grid.push(Array(16).fill(''));
          for (let j = 0; j < vals[i].length; j++) {
            self.grid[r1 - 1 + i][c1 - 1 + j] = vals[i][j];
          }
        }
      },
      setNumberFormat() {}
    };
  }
}

const sheets = {
  'Dashboard': new MockSheet('Dashboard'),
  'Menu Hari Ini': new MockSheet('Menu Hari Ini', 130),
  'Input Pesanan': new MockSheet('Input Pesanan', 120),
  'Bank Menu': new MockSheet('Bank Menu', 115),
  'Rekap Dapur': new MockSheet('Rekap Dapur', 60),
  'Pesanan Harian': new MockSheet('Pesanan Harian', 60),
  'Rekapitulasi Masakan Harian': new MockSheet('Rekapitulasi Masakan Harian', 115),
  'Omzet': new MockSheet('Omzet', 40),
  'Arsip Penjualan': new MockSheet('Arsip Penjualan', 40),
  'Panduan': new MockSheet('Panduan', 20)
};

// Seed realistic Dago Tea data
const mhi = sheets['Menu Hari Ini'];
mhi.getRange('E2').setValue('Dago Téa');
mhi.getRange('E3').setValue('081200000000');
mhi.getRange('E4').setValue('Jl. Contoh Raya No. 10');
mhi.getRange('E5').setValue('07.00 - 18.00 WIB');
mhi.getRange('E6').setValue('Cash / QRIS Dago Téa');
mhi.getRange('H3').setValue('BUKA');
mhi.getRange('H4').setValue('FORM_TEST_ID');
mhi.getRange('H5').setValue('https://forms.gle/example-form');
mhi.getRange('D113').setValue('*MENU DAGO TÉA HARI INI*\n\n*Menu Sarapan*\n- Lontong Sayur (11k)\n\n*Menu Utama*\n- Ayam Bakar (13.5k)\n- Lele Goreng Tepung (12k)\n- Bihun Cabe Hijau (10k)\n- Nasi Putih (5k)');

const seedMenus = [
  ['M01', true, 'Menu Sarapan', 'Lontong Sayur', 11000, 20, 8, 12, 'Tersedia', 5500],
  ['M02', true, 'Menu Sarapan', 'Kupat Tahu', 10000, 15, 3, 12, 'Tersedia', 5000],
  ['M03', true, 'Menu Utama', 'Nasi Putih', 5000, '', 6, '-', '', 2000],
  ['M04', true, 'Menu Utama', 'Bihun Cabe Hijau', 10000, 10, 6.5, 3.5, 'Hampir Habis', 4500],
  ['M05', true, 'Menu Utama', 'Lele Goreng Tepung', 12000, 10, 2, 8, 'Tersedia', 7000],
  ['M06', true, 'Menu Utama', 'Ayam Bakar', 13500, 15, 5, 10, 'Tersedia', 8000],
  ['M07', false, 'Menu Sayuran', 'Sayur Asem', 7000, '', 0, '-', '', 3000]
];
seedMenus.forEach((m, i) => {
  mhi.getRange(10 + i, 4, 1, 9).setValues([[m[0], m[1], m[2], m[3], m[4], m[5], m[6], m[7], m[8]]]);
  sheets['Bank Menu'].getRange(5 + i, 4, 1, 8).setValues([[m[0], m[2], m[3], m[4], m[9], m[4] - m[9], (m[4] - m[9]) / m[4], m[1] ? 'AKTIF' : '']]);
});

const today = new Date();
// Seed 2 real orders today
sheets['Pesanan Harian'].getRange(2, 4, 2, 11).setValues([
  [today, 'WA Manual', 'Pak Budi', '081234567890', '2x Ayam Bakar, 1x Nasi Putih', 'Sambal dipisah', 'Ambil Sendiri', '', 32000, false, 'Belum Bayar'],
  [today, 'Form PO', 'Teh Rina', '081987654321', '1.5x Bihun Cabe Hijau, 1x Lontong Sayur', '', 'Antar', 'Jl. Contoh Asri 4', 26000, true, 'Lunas Transfer/QRIS']
]);
sheets['Rekap Dapur'].getRange(6, 4, 4, 9).setValues([
  [2, 'M06', 'Menu Utama', 2, 'Ayam Bakar', 'Pak Budi', 'Sambal dipisah', 'Ambil Sendiri', false],
  [2, 'M03', 'Menu Utama', 1, 'Nasi Putih', 'Pak Budi', 'Sambal dipisah', 'Ambil Sendiri', true],
  [3, 'M04', 'Menu Utama', 1.5, 'Bihun Cabe Hijau', 'Teh Rina', '', 'Antar', true],
  [3, 'M01', 'Menu Sarapan', 1, 'Lontong Sayur', 'Teh Rina', '', 'Antar', true]
]);
sheets['Omzet'].getRange('G7').setValue(5000);
sheets['Panduan'].getRange(3, 4, 2, 2).setValues([
  ['1. Buka PO Pagi', 'Centang menu aktif di Menu Hari Ini lalu klik Update Form PO.'],
  ['2. Rekap & Siapkan Dapur', 'Pantau Rekap Dapur dan tandai Siap tiap item yang sudah dimasak.']
]);

const mockSS = {
  getSpreadsheetTimeZone: () => 'Asia/Jakarta',
  getSheetByName: (n) => sheets[n] || null,
  insertSheet: (n) => { sheets[n] = new MockSheet(n); return sheets[n]; },
  toast: () => {}
};

const scriptProps = {};
const scriptCache = {};
const menuItemsAdded = [];
let uuidCounter = 1;
let formClosedMsg = '';
let formAccepting = true;

const sandbox = {
  console, Date, Math, Number, String, Boolean, Array, Object, RegExp, Error, parseInt, parseFloat, isNaN, encodeURIComponent,
  SpreadsheetApp: {
    // Deliberately return null for getActiveSpreadsheet() to prove standalone Web App openById() works everywhere!
    getActiveSpreadsheet: () => null,
    openById: (id) => { assert.equal(id, 'YOUR_SPREADSHEET_ID'); return mockSS; },
    flush: () => {},
    getUi: () => ({
      createMenu: () => {
        const m = {
          addItem: (lbl, fn) => { menuItemsAdded.push({ lbl, fn }); return m; },
          addSeparator: () => m,
          addToUi: () => {}
        };
        return m;
      }
    })
  },
  PropertiesService: {
    getScriptProperties: () => ({
      getProperty: (k) => (k in scriptProps ? scriptProps[k] : null),
      setProperty: (k, v) => { scriptProps[k] = String(v); }
    })
  },
  CacheService: {
    getScriptCache: () => ({
      get: (k) => (k in scriptCache ? scriptCache[k] : null),
      put: (k, v) => { scriptCache[k] = String(v); },
      remove: (k) => { delete scriptCache[k]; }
    })
  },
  LockService: {
    getScriptLock: () => ({ waitLock: () => {}, releaseLock: () => {} })
  },
  Utilities: {
    getUuid: () => 'tok-uuid-' + (uuidCounter++),
    formatDate: (d, _tz, fmt) => {
      const pad = (x) => String(x).padStart(2, '0');
      const yyyy = d.getFullYear(), MM = pad(d.getMonth() + 1), dd = pad(d.getDate());
      const HH = pad(d.getHours()), mm = pad(d.getMinutes()), ss = pad(d.getSeconds());
      if (fmt === 'yyyy-MM-dd') return `${yyyy}-${MM}-${dd}`;
      if (fmt === 'dd/MM/yyyy') return `${dd}/${MM}/${yyyy}`;
      if (fmt === 'dd/MM') return `${dd}/${MM}`;
      if (fmt === 'yyyy') return String(yyyy);
      if (fmt === 'HH:mm') return `${HH}:${mm}`;
      if (fmt === 'HH:mm:ss') return `${HH}:${mm}:${ss}`;
      return `${dd}/${MM}/${yyyy}`;
    }
  },
  HtmlService: {
    XFrameOptionsMode: { ALLOWALL: 'ALLOWALL' },
    createHtmlOutput: (html) => {
      const out = {
        html, title: '', meta: [], xframe: '',
        setTitle(t) { this.title = t; return this; },
        addMetaTag(n, c) { this.meta.push({ n, c }); return this; },
        setXFrameOptionsMode(m) { this.xframe = m; return this; }
      };
      return out;
    }
  },
  FormApp: {
    openById: () => ({
      setAcceptingResponses: (v) => { formAccepting = v; },
      setCustomClosedFormMessage: (m) => { formClosedMsg = m; }
    })
  }
};

vm.createContext(sandbox);
vm.runInContext(code, sandbox);

console.log('--- SERVER VM & SECURITY TESTS ---');

// A. onOpen includes item 8
sandbox.onOpen();
assert.ok(menuItemsAdded.some((x) => x.fn === 'aturPinPemilikDariSheet'), 'Menu item 8 missing');
console.log('  PASS onOpen menu item 8 registered');

// B. doGet output check
const webOut = sandbox.doGet();
assert.equal(webOut.xframe, 'ALLOWALL');
assert.ok(webOut.meta.some((m) => m.n === 'viewport' && m.c.includes('viewport-fit=cover') && !m.c.includes('maximum-scale=1')));
for (const vid of ['dashboard', 'menu', 'input', 'bank', 'dapur', 'pesanan', 'rekap', 'omzet', 'arsip', 'panduan']) {
  assert.ok(webOut.html.includes(`id="view-${vid}"`), `Missing view-${vid}`);
}
assert.ok(webOut.html.includes('setInputSubmitBusy(false);'), 'Missing mobile submit button reset on order success');
assert.ok(webOut.html.includes('state.pendingRefresh = true;'), 'Missing queued refresh guard');
assert.ok(webOut.html.includes('var AUTO_REFRESH_MS = 60000;') && webOut.html.includes('canSafelyAutoRefresh'), 'Missing 1-minute smart auto-refresh');
assert.ok(webOut.html.includes('VOICE_PREF_KEY') && webOut.html.includes('unlockAudioOnce') && webOut.html.includes('id="chimeAudio"') && webOut.html.includes('processIncomingOrders') && webOut.html.includes('DAGOTEA_ORDER_ALERT'), 'Missing persistent audio element + unified detector + PWA relay');
assert.ok(webOut.html.includes('id="inMejaWrap"') && webOut.html.includes('id="inTanggal"') && webOut.html.includes('id="inDiskon"') && webOut.html.includes('id="eoMejaWrap"') && webOut.html.includes('id="eoDiskon"'), 'Missing meja/backdate/diskon UI controls');
assert.ok(webOut.html.includes('id="bkBahanList"') && webOut.html.includes('id="btnAddBahan"') && webOut.html.includes('var MAX_BAHAN_ITEMS = 40;'), 'Missing Bank Menu per-item HPP calculator UI');
assert.ok(webOut.html.includes('data-item-note=') && webOut.html.includes('data-eo-note=') && webOut.html.includes('renderDetailWithNotesHtml'), 'Missing per-menu note UI & detail renderer');
assert.ok(!webOut.html.includes('Aksi Cepat Operasional'), 'Aksi Cepat Operasional should be removed from Dashboard');
assert.ok(!webOut.html.includes('Update Form PO') && !webOut.html.includes('data-pos-action="syncForm"') && !webOut.html.includes('btnCopyFormUrl'), 'Google Form UI controls must be removed');
assert.ok(webOut.html.indexOf('id="mhiListWrap"') < webOut.html.indexOf('id="btnSaveMenuHariIni"'), 'Simpan Perubahan button must be at the very bottom below mhiListWrap');
assert.ok(webOut.html.includes("buildPeriodToolbarHtml('pesanan'") && webOut.html.includes("buildPeriodToolbarHtml('rekap'") && webOut.html.includes("buildPeriodToolbarHtml('omzet'"), 'Period filter toolbar missing on one of the 3 views');
assert.ok(webOut.html.indexOf('data-layanan=') < webOut.html.indexOf('id="inNama"'), 'Layanan field must appear above Nama Pembeli');
console.log('  PASS doGet returns all 10 views + bottom Simpan Perubahan + no Form PO + 3-view period filter');

// C. Unauthenticated staff view MUST mask sensitive data
const staffData = sandbox.ambilDataPosWebApp('', '');
assert.equal(staffData.isOwner, false);
assert.equal(staffData.bankMenu, null, 'bankMenu must be null for staff');
assert.equal(staffData.omzet, null, 'omzet must be null for staff');
assert.equal(staffData.arsip, null, 'arsip must be null for staff');
assert.equal(staffData.dashboard.keuangan, null, 'dashboard.keuangan must be null for staff');
assert.equal(staffData.dashboard.orderHariIni, 2);
assert.equal(staffData.rekapDapur.totalPorsi, 5.5);
// Verify Menu Utama sorting: Ayam -> Lele -> Bihun -> Nasi
const utamaOrder = Array.from(staffData.inputMenus.filter((x) => x.kategori === 'Menu Utama').map((x) => x.nama));
assert.deepEqual(utamaOrder, ['Ayam Bakar', 'Lele Goreng Tepung', 'Bihun Cabe Hijau', 'Nasi Putih']);
console.log('  PASS Staff mode strictly masks bankMenu/omzet/arsip/keuangan & sorts Menu Utama properly');

// D. Unauthenticated write attempts MUST throw
assert.throws(() => sandbox.simpanBankMenuItemWeb('', { nama: 'Hack', harga: 1000 }), /Akses khusus Pemilik/);
assert.throws(() => sandbox.simpanBiayaLainWeb('', 0), /Akses khusus Pemilik/);
assert.throws(() => sandbox.jalankanAksiPosWeb('', 'tutupPO'), /Akses khusus Pemilik/);
assert.throws(() => sandbox.jalankanAksiPosWeb('', 'simpanArsip'), /Akses khusus Pemilik/);
assert.throws(() => sandbox.ubahPinPemilik('', '123456', '9999'), /Akses khusus Pemilik/);
assert.throws(() => sandbox.hapusPesananWeb('', 2), /Akses khusus Pemilik/);
assert.throws(() => sandbox.hapusPesananWeb('invalid-tok', 2), /Akses khusus Pemilik/);
console.log('  PASS All 6 owner-only write/delete endpoints reject missing/invalid token');

// E. PIN brute-force rate limiting (5 fails -> 6th blocked)
for (let k = 1; k <= 5; k++) {
  assert.throws(() => sandbox.verifikasiPinPemilik('000000'), new RegExp(`\\(${k}/5 percobaan\\)`));
}
assert.throws(() => sandbox.verifikasiPinPemilik('123456'), /Terlalu banyak percobaan PIN salah/);
delete scriptCache['OWNER_PIN_FAILS']; // simulate 5-minute cooldown expiry
console.log('  PASS PIN brute-force rate limit (5 attempts -> lockout)');

// F. Owner unlock & exact HPP/Laba Bersih calculation
const authRes = sandbox.verifikasiPinPemilik('123456');
assert.equal(authRes.ok, true);
assert.ok(authRes.token);
const ownerData = sandbox.ambilDataPosWebApp(authRes.token, '');
assert.equal(ownerData.isOwner, true);
assert.ok(ownerData.bankMenu && ownerData.bankMenu.totalMenu === 7);
// Expected HPP today: 2*8000 (Ayam) + 1*2000 (Nasi) + 1.5*4500 (Bihun=6750) + 1*5500 (Lontong) = 30250
// Expected Omzet today: 32000 + 26000 = 58000; Biaya Lain = 5000; Laba Bersih = 58000 - 30250 - 5000 = 22750
assert.equal(ownerData.omzet.omzet, 58000);
assert.equal(ownerData.omzet.totalHpp, 30250);
assert.equal(ownerData.omzet.biayaLain, 5000);
assert.equal(ownerData.omzet.labaBersih, 22750);
assert.equal(ownerData.dashboard.keuangan.labaBersih, 22750);
console.log('  PASS Owner unlock returns exact HPP (Rp30.250) & Laba Bersih (Rp22.750)');

// G. Operational writes: Fractional order + Monitor Suara standalone + 2-way Dapur sync + Menu update
const newOrder = sandbox.simpanPesananMobile({
  nama: 'Bu Dewi',
  noWa: '081122334455',
  layanan: 'Ambil Sendiri',
  sumber: 'WA Manual',
  statusBayar: 'Lunas Cash',
  items: [{ kode: 'M04', qty: '0.5' }, { kode: 'M06', qty: '1' }]
});
assert.equal(newOrder.ok, true);
assert.equal(newOrder.totalHarga, 18500);
assert.equal(sheets['Pesanan Harian'].getRange(newOrder.idOrder, 7).getValue(), "'081122334455");

// cekPesananTerbaru works standalone (getActiveSpreadsheet() === null!)
const pollRes = sandbox.cekPesananTerbaru();
assert.equal(pollRes.totalOrderHariIni, 3);
assert.ok(pollRes.orders.some((o) => o.nama === 'Bu Dewi'));
// cekPingPesananCepat returns the instant CacheService ping without touching SpreadsheetApp!
const pingRes = sandbox.cekPingPesananCepat(1, 1);
assert.ok(pingRes.ts > 0 && pingRes.revTs > 0 && pingRes.changed === true && pingRes.orders.some((o) => o.nama === 'Bu Dewi'), 'Fast CacheService ping missing Bu Dewi');
const pingIdle = sandbox.cekPingPesananCepat(pingRes.ts, pingRes.revTs);
assert.equal(pingIdle.orders.length, 0, 'Fast ping should not re-emit already seen ts');
assert.equal(pingIdle.changed, false, 'Fast ping should report changed=false when no writes occurred');

// 2-way Dapur sync: mark row 6 (Pak Budi Ayam Bakar) ready -> row 7 already ready -> Pak Budi (row 2) becomes dibungkus=true!
const revBeforeDapur = pingIdle.revTs;
sandbox.ubahStatusSiapDapurWeb(6, true);
assert.equal(sheets['Pesanan Harian'].getRange(2, 13).getValue(), true, '2-way sync to Pesanan Harian failed');
const pingAfterDapur = sandbox.cekPingPesananCepat(pingRes.ts, revBeforeDapur - 1);
assert.equal(pingAfterDapur.orders.length, 0, 'Dapur toggle must NOT fire false new-order alarm');
assert.equal(pingAfterDapur.changed, true, 'Dapur toggle MUST signal silent instant auto-refresh');

// Reverse 2-way sync: mark Pak Budi dibungkus=false -> both dapur items become false!
sandbox.ubahStatusPesananWeb(2, 'dibungkus', false);
assert.equal(sheets['Rekap Dapur'].getRange(6, 12).getValue(), false);
assert.equal(sheets['Rekap Dapur'].getRange(7, 12).getValue(), false);
sandbox.ubahStatusPesananWeb(2, 'statusBayar', 'Lunas Cash');
assert.equal(sheets['Pesanan Harian'].getRange(2, 14).getValue(), 'Lunas Cash');
const pingAfterPay = sandbox.cekPingPesananCepat(pingRes.ts, pingAfterDapur.revTs - 1);
assert.equal(pingAfterPay.orders.length, 0, 'Payment toggle must NOT fire false new-order alarm');
assert.equal(pingAfterPay.changed, true, 'Payment toggle MUST signal silent instant auto-refresh');

// simpanMenuHariIniWeb allows kuota = 0
sandbox.simpanMenuHariIniWeb([{ row: 16, aktif: true, kuota: '0' }]);
assert.equal(sheets['Menu Hari Ini'].getRange('E16').getValue(), true);
assert.equal(sheets['Menu Hari Ini'].getRange('I16').getValue(), 0);
console.log('  PASS Fractional order (0.5), standalone Monitor Suara, 2-way Dapur sync, Menu Hari Ini kuota=0');

// H. Owner writes: Bank Menu add/edit, Biaya Lain, headless Tutup PO & Arsip, PIN change + Lock revocation
const addedBank = sandbox.simpanBankMenuItemWeb(authRes.token, {
  kategori: 'Menu Utama', nama: 'Empal Gepuk', harga: 18000, hpp: 11000, aktifkanHariIni: true
});
assert.equal(addedBank.row, 12); // first empty slot after 7 seeded items (5..11)
assert.equal(sheets['Bank Menu'].getRange('F12').getValue(), 'Empal Gepuk');
assert.equal(sheets['Menu Hari Ini'].getRange('E17').getValue(), true);

sandbox.simpanBiayaLainWeb(authRes.token, 10000);
assert.equal(sheets['Omzet'].getRange('G7').getValue(), 10000);

const arsipRes = sandbox.jalankanAksiPosWeb(authRes.token, 'simpanArsip');
assert.equal(arsipRes.ok, true);
// Verify Arsip Penjualan is strictly DAILY (non-cumulative) even when Rekap Dapur holds yesterday rows!
const yesterday = new Date(today.getTime() - 86400000);
sheets['Pesanan Harian'].getRange(25, 4, 1, 11).setValues([
  [yesterday, 'WA Manual', 'Order Kemarin', '', '50x Lontong Sayur', '', 'Ambil Sendiri', '', 550000, true, 'Lunas Cash']
]);
sheets['Rekap Dapur'].getRange(25, 4, 1, 9).setValues([
  [25, 'M01', 'Menu Sarapan', 50, 'Lontong Sayur', 'Order Kemarin', '', 'Ambil Sendiri', true]
]);
const arsipDaily = sandbox.jalankanAksiPosWeb(authRes.token, 'simpanArsip');
assert.equal(arsipDaily.ok, true);
assert.equal(sheets['Arsip Penjualan'].getRange('K4').getValue(), 7, 'Arsip Penjualan leaked yesterday portions! Expected 7 today portions only (2+1+1.5+1+0.5+1), NOT 57');
assert.equal(sheets['Arsip Penjualan'].getRange('J4').getValue(), 3, 'Arsip Penjualan order count must exclude yesterday');
// Clean up temporary row 25 so preview stays clean
sheets['Pesanan Harian'].getRange(25, 4, 1, 11).setValues([['', '', '', '', '', '', '', '', '', '', '']]);
sheets['Rekap Dapur'].getRange(25, 4, 1, 9).setValues([['', '', '', '', '', '', '', '', '']]);
console.log('  PASS Arsip Penjualan strictly daily (excludes yesterday rows in Rekap Dapur & Pesanan Harian)');
const tutupRes = sandbox.jalankanAksiPosWeb(authRes.token, 'tutupPO');
assert.equal(tutupRes.ok, true);
assert.equal(sheets['Menu Hari Ini'].getRange('H3').getValue(), 'TUTUP');

const bukaRes = sandbox.jalankanAksiPosWeb('', 'bukaPO');
assert.equal(bukaRes.ok, true);
assert.equal(sheets['Menu Hari Ini'].getRange('H3').getValue(), 'BUKA');
assert.throws(() => sandbox.jalankanAksiPosWeb(authRes.token, 'syncForm'), /Aksi tidak dikenali/);
assert.equal('formUrl' in ownerData.meta, false, 'formUrl must be removed from meta');

// Change PIN -> Lock -> Old token rejected -> New PIN works!
sandbox.ubahPinPemilik(authRes.token, '123456', '654321');
sandbox.kunciModePemilik(authRes.token);
const afterLock = sandbox.ambilDataPosWebApp(authRes.token, '');
assert.equal(afterLock.isOwner, false);
assert.equal(afterLock.omzet, null);
const reAuth = sandbox.verifikasiPinPemilik('654321');
assert.equal(reAuth.ok, true);
console.log('  PASS Bank Menu add/edit, Biaya Lain, headless PO/Arsip, PIN change & instant lock revocation');

// I. Partial Payment (Bayar Sebagian / DP / Cicilan -> Auto-Lunas) + Edit Pesanan (Edit Menu + Rekap Dapur Sync)
const dpOrder = sandbox.simpanPesananMobile({
  nama: 'Bu Sari DP',
  noWa: '081777888999',
  layanan: 'Ambil Sendiri',
  sumber: 'WA Manual',
  statusBayar: 'Bayar Sebagian (QRIS/TF)',
  sudahBayar: 10000,
  items: [{ kode: 'M06', qty: '2' }] // 2 * 13500 = 27000
});
assert.equal(dpOrder.ok, true);
assert.equal(dpOrder.totalHarga, 27000);
assert.equal(sheets['Pesanan Harian'].getRange(dpOrder.idOrder, 14).getValue(), 'Bayar Sebagian (QRIS/TF)');
assert.equal(sheets['Pesanan Harian'].getRange(dpOrder.idOrder, 19).getValue(), 10000);

const snapDp = sandbox.ambilDataPosWebApp(reAuth.token, '');
const foundDp = snapDp.pesananHarian.items.find((x) => x.row === dpOrder.idOrder);
assert.equal(foundDp.sudahBayar, 10000);
assert.equal(foundDp.sisaTagihan, 17000);
assert.ok(foundDp.waUrl.includes('sudah%20bayar%20Rp10.000') && foundDp.waUrl.includes('sisa%20Rp17.000'));
// Verify partial payment split in Omzet: +10000 in QRIS, +17000 in Belum Bayar
assert.equal(snapDp.omzet.lunasQris, 26000 + 10000);
assert.equal(snapDp.omzet.belumBayarHariIni, 17000);

// Add second installment (+7000 Cash) -> sudahBayar 17000, sisa 10000
const pay2 = sandbox.ubahStatusPesananWeb(dpOrder.idOrder, 'bayarSebagian', { jumlah: 7000, metode: 'Cash', mode: 'add' });
assert.equal(pay2.sudahBayar, 17000);
assert.equal(pay2.sisaTagihan, 10000);
assert.equal(pay2.statusBayar, 'Bayar Sebagian (Cash)');

// Edit Pesanan on Pak Budi (row 2): keep M03 (already ready=true in dapur? let's mark M03 ready first!) + swap M06 -> inactive M07 (Sayur Asem) + add 0.5 M04
sandbox.ubahStatusSiapDapurWeb(7, true); // Row 7 is Pak Budi M03 Nasi Putih
const editRes = sandbox.editPesananWeb({
  row: 2,
  nama: 'Pak Budi',
  noWa: '081234567890',
  layanan: 'Ambil Sendiri',
  catatan: 'Ganti sayur asem',
  sumber: 'WA Manual',
  items: [
    { kode: 'M03', qty: 1 },   // 5000 (was ready -> stays ready!)
    { kode: 'M07', qty: 1 },   // 7000 (inactive menu allowed!)
    { kode: 'M04', qty: 0.5 }  // 5000
  ]
});
assert.equal(editRes.ok, true);
assert.equal(editRes.totalHarga, 17000);
assert.ok(editRes.detail.includes('1x Sayur Asem') && editRes.detail.includes('0.5x Bihun Cabe Hijau'));

const afterEdit = sandbox.ambilDataPosWebApp(reAuth.token, '');
const enangDapur = afterEdit.rekapDapur.items.filter((x) => x.idOrder === 2);
assert.equal(enangDapur.length, 3);
assert.equal(enangDapur.find((x) => x.kode === 'M03').siap, true, 'Existing ready item should stay ready');
assert.equal(enangDapur.find((x) => x.kode === 'M07').siap, false, 'Newly swapped item should be not ready');
// Other customer Teh Rina (idOrder=3) still intact!
assert.equal(afterEdit.rekapDapur.items.filter((x) => x.idOrder === 3).length, 2);

// Now finish paying off Bu Sari DP (+10000 QRIS) -> auto-Lunas!
const pay3 = sandbox.ubahStatusPesananWeb(dpOrder.idOrder, 'bayarSebagian', { jumlah: 10000, metode: 'QRIS/TF', mode: 'add' });
assert.equal(pay3.statusBayar, 'Lunas Transfer/QRIS');
assert.equal(pay3.sisaTagihan, 0);
// Set Bu Sari DP back to partial 10000/27000 so preview screenshots display the live partial-payment badge nicely!
sandbox.ubahStatusPesananWeb(dpOrder.idOrder, 'bayarSebagian', { jumlah: 10000, metode: 'QRIS/TF', mode: 'set' });

// J. Owner-only Delete Pesanan (clears row safely without shifting IDs + removes Rekap Dapur items)
const tmpDel = sandbox.simpanPesananMobile({
  nama: 'Order Salah Input',
  layanan: 'Ambil Sendiri',
  sumber: 'WA Manual',
  statusBayar: 'Belum Bayar',
  items: [{ kode: 'M01', qty: '2' }]
});
assert.equal(tmpDel.ok, true);
assert.throws(() => sandbox.hapusPesananWeb('', tmpDel.idOrder), /Akses khusus Pemilik/);
const delRes = sandbox.hapusPesananWeb(reAuth.token, tmpDel.idOrder);
assert.equal(delRes.ok, true);
assert.equal(delRes.nama, 'Order Salah Input');
assert.equal(delRes.dapurRemoved, 1);
assert.equal(sheets['Pesanan Harian'].getRange(tmpDel.idOrder, 6).getValue(), '');
assert.equal(sheets['Pesanan Harian'].getRange(tmpDel.idOrder, 13).getValue(), false);
// Verify existing orders keep exact row IDs & dapur items intact
const afterDel = sandbox.ambilDataPosWebApp(reAuth.token, '');
assert.ok(!afterDel.pesananHarian.items.some((x) => x.nama === 'Order Salah Input'));
assert.ok(afterDel.pesananHarian.items.some((x) => x.row === 2 && x.nama === 'Pak Budi'));
assert.ok(afterDel.pesananHarian.items.some((x) => x.row === dpOrder.idOrder && x.nama === 'Bu Sari DP'));
assert.equal(afterDel.rekapDapur.items.filter((x) => x.idOrder === tmpDel.idOrder).length, 0);
assert.throws(() => sandbox.hapusPesananWeb(reAuth.token, tmpDel.idOrder), /tidak ditemukan atau sudah terhapus/);
console.log('  PASS Bayar Sebagian, Edit Pesanan & Owner-only Hapus Pesanan (zero row shift + dapur cleanup)');

// K. Makan di Tempat (Meja 1/2/3, Nama Opsional), Owner-only Diskon, & Owner-only Backdate
const mejaNoName = sandbox.simpanPesananMobile({
  layanan: 'Makan di Tempat',
  noMeja: '2',
  nama: '',
  sumber: 'Datang Langsung',
  statusBayar: 'Lunas Cash',
  items: [{ kode: 'M01', qty: '1' }]
});
assert.equal(mejaNoName.ok, true);
assert.equal(mejaNoName.nama, 'Meja 2');
const mejaWithName = sandbox.simpanPesananMobile({
  layanan: 'Makan di Tempat',
  noMeja: '3',
  nama: 'Pak Agus',
  sumber: 'Datang Langsung',
  statusBayar: 'Belum Bayar',
  items: [{ kode: 'M02', qty: '1' }]
});
assert.equal(mejaWithName.ok, true);
assert.equal(mejaWithName.nama, 'Meja 3 (Pak Agus)');
assert.throws(() => sandbox.simpanPesananMobile({
  layanan: 'Ambil Sendiri',
  nama: '',
  items: [{ kode: 'M01', qty: '1' }]
}), /Nama pembeli wajib diisi/);

// Diskon strictly owner-only
assert.throws(() => sandbox.simpanPesananMobile({
  nama: 'Staff Coba Diskon',
  layanan: 'Ambil Sendiri',
  diskon: 5000,
  items: [{ kode: 'M06', qty: '2' }]
}), /Akses khusus Pemilik/);

const discOrd = sandbox.simpanPesananMobile({
  nama: 'Langganan VIP',
  noWa: '081333444555',
  layanan: 'Ambil Sendiri',
  sumber: 'WA Manual',
  statusBayar: 'Lunas Cash',
  ownerToken: reAuth.token,
  diskon: 5000,
  items: [{ kode: 'M06', qty: '2' }] // 27000 - 5000 = 22000
});
assert.equal(discOrd.ok, true);
assert.equal(discOrd.subtotalHarga, 27000);
assert.equal(discOrd.diskon, 5000);
assert.equal(discOrd.totalHarga, 22000);
assert.equal(sheets['Pesanan Harian'].getRange(discOrd.idOrder, 12).getValue(), 22000);
assert.equal(sheets['Pesanan Harian'].getRange(discOrd.idOrder, 21).getValue(), 5000);
assert.equal(sheets['Pesanan Harian'].getRange(1, 21).getValue(), 'Diskon');

// Staff cannot modify discount via editPesananWeb, Owner can
assert.throws(() => sandbox.editPesananWeb({
  row: discOrd.idOrder,
  nama: 'Langganan VIP',
  layanan: 'Ambil Sendiri',
  diskon: 10000,
  items: [{ kode: 'M06', qty: '2' }]
}), /Akses khusus Pemilik/);
const discEdited = sandbox.editPesananWeb({
  row: discOrd.idOrder,
  nama: 'Langganan VIP',
  layanan: 'Ambil Sendiri',
  ownerToken: reAuth.token,
  diskon: 3000,
  items: [{ kode: 'M06', qty: '2' }]
});
assert.equal(discEdited.diskon, 3000);
assert.equal(discEdited.totalHarga, 24000);

// Backdate strictly owner-only, rejects future date, bypasses Rekap Dapur & alarm, updates Arsip & historical Omzet HPP!
const pad2 = (x) => String(x).padStart(2, '0');
const twoDaysAgo = new Date(today.getTime() - 2 * 86400000);
const twoDaysAgoIso = `${twoDaysAgo.getFullYear()}-${pad2(twoDaysAgo.getMonth() + 1)}-${pad2(twoDaysAgo.getDate())}`;
const tomorrow = new Date(today.getTime() + 86400000);
const tomorrowIso = `${tomorrow.getFullYear()}-${pad2(tomorrow.getMonth() + 1)}-${pad2(tomorrow.getDate())}`;

assert.throws(() => sandbox.simpanPesananMobile({
  nama: 'Staff Backdate',
  layanan: 'Ambil Sendiri',
  tanggalIso: twoDaysAgoIso,
  items: [{ kode: 'M01', qty: '1' }]
}), /Akses khusus Pemilik/);
assert.throws(() => sandbox.simpanPesananMobile({
  nama: 'Owner Masa Depan',
  layanan: 'Ambil Sendiri',
  ownerToken: reAuth.token,
  tanggalIso: tomorrowIso,
  items: [{ kode: 'M01', qty: '1' }]
}), /tidak boleh di masa depan/);

const pingPreBackdate = sandbox.cekPingPesananCepat(1, 1);
const dapurCountBefore = sandbox.ambilDataPosWebApp(reAuth.token, '').rekapDapur.items.length;
const backdateOrd = sandbox.simpanPesananMobile({
  nama: 'Lupa Input 2 Hari Lalu',
  layanan: 'Makan di Tempat',
  noMeja: '1',
  sumber: 'Datang Langsung',
  statusBayar: 'Lunas Cash',
  ownerToken: reAuth.token,
  tanggalIso: twoDaysAgoIso,
  diskon: 2000,
  items: [{ kode: 'M07', qty: '2' }] // inactive Sayur Asem: 2*7000=14000, HPP=2*3000=6000, net=12000
});
assert.equal(backdateOrd.ok, true);
assert.equal(backdateOrd.isBackdate, true);
assert.equal(backdateOrd.nama, 'Meja 1 (Lupa Input 2 Hari Lalu)');
assert.equal(backdateOrd.totalHarga, 12000);
assert.equal(sheets['Pesanan Harian'].getRange(backdateOrd.idOrder, 13).getValue(), true, 'Backdate order must default dibungkus=true');

const pingPostBackdate = sandbox.cekPingPesananCepat(pingPreBackdate.ts, pingPreBackdate.revTs - 1);
assert.equal(pingPostBackdate.orders.length, 0, 'Backdate must NOT trigger live new-order voice alarm');
assert.equal(pingPostBackdate.changed, true, 'Backdate MUST trigger silent data sync');

const pastSnap = sandbox.ambilDataPosWebApp(reAuth.token, twoDaysAgoIso);
assert.equal(pastSnap.rekapDapur.items.length, dapurCountBefore, 'Backdate must NOT pollute today Rekap Dapur');
assert.equal(pastSnap.omzet.transaksi, 1);
assert.equal(pastSnap.omzet.omzet, 12000);
assert.equal(pastSnap.omzet.totalDiskon, 2000);
assert.equal(pastSnap.omzet.totalHpp, 6000, 'Historical Omzet HPP fallback failed for backdated order');
const expectedPastDmy = `${pad2(twoDaysAgo.getDate())}/${pad2(twoDaysAgo.getMonth() + 1)}/${twoDaysAgo.getFullYear()}`;
const pastArsipRow = pastSnap.arsip.items.find((a) => a.tanggal === expectedPastDmy);
assert.ok(pastArsipRow && pastArsipRow.totalOrder === 1 && pastArsipRow.totalPorsi === 2 && pastArsipRow.totalOmzet === 12000, 'Arsip Penjualan auto-update failed for backdated date');
console.log('  PASS Makan di Tempat (Meja 1/2/3, nama opsional), Owner-only Diskon & Owner-only Backdate (+ Arsip & HPP fallback)');

// L. Bank Menu Per-Item HPP Ingredient Calculator (optional, 1..40 items, auto-sum, manual fallback)
const ayamOrigBahan = [
  { nama: 'Ayam Broiler', biaya: 5250 },
  { nama: 'Bawang Putih', biaya: 400 },
  { nama: 'Kunyit', biaya: 100 },
  { nama: 'Garam', biaya: 63 },
  { nama: 'Minyak Goreng', biaya: 250 },
  { nama: 'Air', biaya: 333 },
  { nama: 'Gas', biaya: 400 },
  { nama: 'Serundeng', biaya: 150 }
];
const savedWithBahan = sandbox.simpanBankMenuItemWeb(reAuth.token, {
  row: 10, // M06 Ayam Bakar -> update with 8-item recipe (total 6946)
  kategori: 'Menu Utama',
  nama: 'Ayam Bakar',
  harga: 13500,
  hpp: '',
  bahan: ayamOrigBahan,
  aktifkanHariIni: true
});
assert.equal(savedWithBahan.ok, true);
assert.equal(savedWithBahan.hpp, 6946);
assert.equal(savedWithBahan.bahanCount, 8);
assert.equal(sheets['Bank Menu'].getRange(10, 8).getValue(), 6946);
assert.equal(sheets['Bank Menu'].getRange(4, 12).getValue(), 'Rincian Bahan HPP');
assert.equal(sheets['Bank Menu'].getRange(4, 13).getValue(), 'Data Bahan HPP');

const ownerBankSnap = sandbox.ambilDataPosWebApp(reAuth.token, '');
const m06Item = ownerBankSnap.bankMenu.items.find((x) => x.row === 10);
assert.equal(m06Item.hpp, 6946);
assert.equal(m06Item.bahanCount, 8);
assert.equal(m06Item.bahan[3].nama, 'Garam');
assert.equal(m06Item.bahan[3].biaya, 63);
assert.equal(sandbox.ambilDataPosWebApp('', '').bankMenu, null, 'Staff must still never see Bank Menu / bahan HPP');

// Boundary test: 40 items allowed, 41 items rejected
const fortyBahan = Array.from({ length: 40 }, (_, i) => ({ nama: `Bahan ${i + 1}`, biaya: 100 }));
const fortyRes = sandbox.simpanBankMenuItemWeb(reAuth.token, {
  row: 12,
  kategori: 'Menu Utama',
  nama: 'Empal Gepuk',
  harga: 18000,
  bahan: fortyBahan
});
assert.equal(fortyRes.bahanCount, 40);
assert.equal(fortyRes.hpp, 4000);

const fortyOneBahan = Array.from({ length: 41 }, (_, i) => ({ nama: `Bahan ${i + 1}`, biaya: 100 }));
assert.throws(() => sandbox.simpanBankMenuItemWeb(reAuth.token, {
  row: 12,
  kategori: 'Menu Utama',
  nama: 'Empal Gepuk',
  harga: 18000,
  bahan: fortyOneBahan
}), /Maksimal 40 item bahan masakan/);

// Clearing bahan switches back cleanly to manual HPP
const manualBack = sandbox.simpanBankMenuItemWeb(reAuth.token, {
  row: 12,
  kategori: 'Menu Utama',
  nama: 'Empal Gepuk',
  harga: 18000,
  hpp: 11000,
  bahan: []
});
assert.equal(manualBack.bahanCount, 0);
assert.equal(manualBack.hpp, 11000);
assert.equal(sheets['Bank Menu'].getRange(12, 13).getValue(), '');
console.log('  PASS Bank Menu per-item HPP calculator (exact Rp6.946 from 8 bahan, 40-item max enforced, manual HPP fallback)');

// M. Per-Menu Request Notes (Input, Edit, Rekap Dapur per-item note, comma-safe Arsip & HPP fallback)
const noteOrd = sandbox.simpanPesananMobile({
  nama: 'Bu Maya Request',
  layanan: 'Ambil Sendiri',
  sumber: 'WA Manual',
  catatan: 'Bungkus terpisah',
  statusBayar: 'Belum Bayar',
  items: [
    { kode: 'M06', qty: '2', catatan: 'Paha + Dada, sambal pisah' },
    { kode: 'M01', qty: '1', catatan: 'Tidak pedas' }
  ]
});
assert.equal(noteOrd.ok, true);
assert.equal(noteOrd.detail, '2x Ayam Bakar [Paha + Dada, sambal pisah], 1x Lontong Sayur [Tidak pedas]');
const snapNote = sandbox.ambilDataPosWebApp(reAuth.token, '');
const nitaDapur = snapNote.rekapDapur.items.filter((x) => x.idOrder === noteOrd.idOrder);
assert.equal(nitaDapur.length, 2);
assert.equal(nitaDapur.find((x) => x.kode === 'M06').catatan, 'Paha + Dada, sambal pisah · Bungkus terpisah');
assert.equal(nitaDapur.find((x) => x.kode === 'M01').catatan, 'Tidak pedas · Bungkus terpisah');

// Edit per-menu note via editPesananWeb
const noteEdited = sandbox.editPesananWeb({
  row: noteOrd.idOrder,
  nama: 'Bu Maya Request',
  layanan: 'Ambil Sendiri',
  catatan: 'Bungkus terpisah',
  items: [
    { kode: 'M06', qty: '2', catatan: 'Paha saja, sambal ekstra' },
    { kode: 'M01', qty: '1', catatan: 'Kuah dipisah' }
  ]
});
assert.equal(noteEdited.detail, '2x Ayam Bakar [Paha saja, sambal ekstra], 1x Lontong Sayur [Kuah dipisah]');
const nitaDapurAfter = sandbox.ambilDataPosWebApp(reAuth.token, '').rekapDapur.items.filter((x) => x.idOrder === noteOrd.idOrder);
assert.equal(nitaDapurAfter.find((x) => x.kode === 'M01').catatan, 'Kuah dipisah · Bungkus terpisah');

// Comma-safe per-menu note on backdated order (verifies Arsip Penjualan & historical HPP fallback!)
const threeDaysAgo = new Date(today.getTime() - 3 * 86400000);
const threeDaysAgoIso = `${threeDaysAgo.getFullYear()}-${pad2(threeDaysAgo.getMonth() + 1)}-${pad2(threeDaysAgo.getDate())}`;
const bdNoteOrd = sandbox.simpanPesananMobile({
  nama: 'Backdate Note Test',
  layanan: 'Ambil Sendiri',
  statusBayar: 'Lunas Cash',
  ownerToken: reAuth.token,
  tanggalIso: threeDaysAgoIso,
  items: [{ kode: 'M07', qty: '2', catatan: 'kuah banyak, tidak pedas' }] // Sayur Asem HPP 3000*2 = 6000
});
assert.equal(bdNoteOrd.ok, true);
const bdNoteSnap = sandbox.ambilDataPosWebApp(reAuth.token, threeDaysAgoIso);
assert.equal(bdNoteSnap.omzet.totalHpp, 6000, 'Historical HPP fallback failed with comma inside per-menu note');
const bdNoteDmy = `${pad2(threeDaysAgo.getDate())}/${pad2(threeDaysAgo.getMonth() + 1)}/${threeDaysAgo.getFullYear()}`;
const bdNoteArsip = bdNoteSnap.arsip.items.find((a) => a.tanggal === bdNoteDmy);
assert.ok(bdNoteArsip && bdNoteArsip.totalPorsi === 2 && bdNoteArsip.totalOrder === 1, 'Arsip fallback failed with comma inside per-menu note');
console.log('  PASS Per-menu request notes (Input, Edit, Rekap Dapur per-item note, comma-safe Arsip & HPP fallback)');

// N. 100 Menu Slots (M51..M100 at Bank Menu rows 55..104 & Menu Hari Ini rows 60..109)
sheets['Bank Menu'].getRange(104, 4).setValue('M100');
const slot100Save = sandbox.simpanBankMenuItemWeb(reAuth.token, {
  row: 104,
  kategori: 'Paket Spesial',
  nama: 'Paket Liwet 100',
  harga: 35000,
  hpp: 21000,
  aktifkanHariIni: true
});
assert.equal(slot100Save.ok, true);
assert.equal(slot100Save.row, 104);
assert.equal(sheets['Bank Menu'].getRange('F104').getValue(), 'Paket Liwet 100');
assert.equal(sheets['Menu Hari Ini'].getRange('E109').getValue(), true);
// Sync mirror columns on MockSheet for row 109 (simulating formula ='Bank Menu'!D104..G104)
sheets['Menu Hari Ini'].getRange(109, 4, 1, 5).setValues([['M100', true, 'Paket Spesial', 'Paket Liwet 100', 35000]]);
sandbox.simpanMenuHariIniWeb([{ row: 109, aktif: true, kuota: '10' }]);
assert.equal(sheets['Menu Hari Ini'].getRange('I109').getValue(), 10);
const snap100 = sandbox.ambilDataPosWebApp(reAuth.token, '');
assert.equal(snap100.bankMenu.items.length, 100, 'Bank Menu must expose all 100 slots');
assert.ok(snap100.inputMenus.some((m) => m.kode === 'M100' && m.nama === 'Paket Liwet 100'), 'Slot M100 missing from inputMenus');
assert.ok(snap100.menuHariIni.broadcastText.includes('MENU DAGO'), 'Broadcast text from D113 missing');
const ord100 = sandbox.simpanPesananMobile({
  nama: 'Pelanggan Slot 100',
  layanan: 'Ambil Sendiri',
  statusBayar: 'Lunas Cash',
  items: [{ kode: 'M100', qty: '1' }]
});
assert.equal(ord100.ok, true);
assert.equal(ord100.totalHarga, 35000);
// Clean up temporary M100 test order/menu before preview generation? Keep clean!
sandbox.hapusPesananWeb(reAuth.token, ord100.idOrder);
sheets['Bank Menu'].getRange(104, 5, 1, 4).setValues([['', '', '', '']]);
sheets['Menu Hari Ini'].getRange(109, 4, 1, 6).setValues([['', false, '', '', '', '']]);
// Verify alphabetical sorting for Lauk & Tambahan, Menu Sayuran, and Paket Spesial in Input Pesanan
sheets['Menu Hari Ini'].getRange(60, 4, 6, 5).setValues([
  ['M51', true, 'Lauk & Tambahan', 'Tempe Bacem', 3000],
  ['M52', true, 'Lauk & Tambahan', 'Gorengan Udang', 5000],
  ['M53', true, 'Lauk & Tambahan', 'Perkedel Jagung', 2500],
  ['M54', true, 'Menu Sayuran', 'Tumis Paria', 8000],
  ['M55', true, 'Menu Sayuran', 'Balado Terong', 8000],
  ['M56', true, 'Paket Spesial', 'Paket Timbel', 18500]
]);
sheets['Menu Hari Ini'].getRange(66, 4, 1, 5).setValues([['M57', true, 'Paket Spesial', 'Nasi Rames 1', 15000]]);
const alphaSnap = sandbox.ambilDataPosWebApp(reAuth.token, '');
assert.deepEqual(
  Array.from(alphaSnap.inputMenus.filter((x) => x.kategori === 'Lauk & Tambahan').map((x) => x.nama)),
  ['Gorengan Udang', 'Perkedel Jagung', 'Tempe Bacem']
);
assert.deepEqual(
  Array.from(alphaSnap.inputMenus.filter((x) => x.kategori === 'Menu Sayuran').map((x) => x.nama)),
  ['Balado Terong', 'Sayur Asem', 'Tumis Paria']
);
assert.deepEqual(
  Array.from(alphaSnap.inputMenus.filter((x) => x.kategori === 'Paket Spesial').map((x) => x.nama)),
  ['Nasi Rames 1', 'Paket Timbel']
);
sheets['Menu Hari Ini'].getRange(60, 4, 7, 5).setValues(Array.from({ length: 7 }, () => ['', false, '', '', '']));
console.log('  PASS 100 menu slots (M51..M100 read/write/activate/kuota/order + D113 broadcast + A-Z Lauk/Sayuran/Paket)');

// O. Auto Daily Reset at 00:00 (Progres Dapur & Porsi count ONLY today while preserving historical rows in Rekap Dapur!)
const yday = new Date(today.getTime() - 86400000);
const ydayIso = `${yday.getFullYear()}-${pad2(yday.getMonth() + 1)}-${pad2(yday.getDate())}`;
const beforeYdaySnap = sandbox.ambilDataPosWebApp(reAuth.token, '');
const beforePorsi = beforeYdaySnap.dashboard.totalPorsiDapur;
const beforeDapurTot = beforeYdaySnap.dashboard.dapurTotal;
sheets['Pesanan Harian'].getRange(30, 4, 1, 11).setValues([
  [yday, 'WA Manual', 'Order Kemarin Dapur', '', '10x Lontong Sayur', '', 'Ambil Sendiri', '', 110000, true, 'Lunas Cash']
]);
sheets['Rekap Dapur'].getRange(30, 4, 1, 9).setValues([
  [30, 'M01', 'Menu Sarapan', 10, 'Lontong Sayur', 'Order Kemarin Dapur', '', 'Ambil Sendiri', true]
]);
const afterYdaySnap = sandbox.ambilDataPosWebApp(reAuth.token, '');
assert.equal(afterYdaySnap.dashboard.totalPorsiDapur, beforePorsi, 'Yesterday Rekap Dapur portions leaked into today dashboard!');
assert.equal(afterYdaySnap.dashboard.dapurTotal, beforeDapurTot, 'Yesterday Rekap Dapur items leaked into today Progres Dapur!');
assert.ok(!afterYdaySnap.rekapDapur.items.some((x) => x.idOrder === 30), 'Yesterday item should not appear in today Rekap Dapur');
assert.equal(sheets['Rekap Dapur'].getRange(30, 8).getValue(), 'Lontong Sayur', 'Yesterday row must remain saved in Google Sheet!');
const ydayOmzetSnap = sandbox.ambilDataPosWebApp(reAuth.token, ydayIso);
assert.equal(ydayOmzetSnap.omzet.totalHpp, 55000, 'Preserved yesterday Rekap Dapur row must still compute exact historical HPP');
// Clean up temporary test row 30
sheets['Pesanan Harian'].getRange(30, 4, 1, 11).setValues([['', '', '', '', '', '', '', '', '', false, '']]);
sheets['Rekap Dapur'].getRange(30, 4, 1, 9).setValues([['', '', '', '', '', '', '', '', false]]);
console.log('  PASS Daily 00:00 auto-reset (Progres Dapur & Porsi strictly today while preserving sheet history & HPP)');

// P. Period Filters (Hari Ini [default], Bulanan, Tanggal Tertentu) on Pesanan Harian, Rekapitulasi Masakan, and Omzet
const todayIsoStr = `${today.getFullYear()}-${pad2(today.getMonth() + 1)}-${pad2(today.getDate())}`;
const thisMonthIso = todayIsoStr.substring(0, 7);
const defaultTodaySnap = sandbox.ambilDataPosWebApp(reAuth.token, '');
assert.equal(defaultTodaySnap.pesananHarian.period.mode, 'today');
assert.equal(defaultTodaySnap.rekapMasakan.period.mode, 'today');
assert.equal(defaultTodaySnap.omzet.period.mode, 'today');
assert.ok(defaultTodaySnap.pesananHarian.items.every((p) => p.isToday), 'Default Pesanan Harian must show Hari Ini only');

// Monthly filter aggregates today + backdated orders in the same month, while Dashboard stays today-only!
const monthlySnap = sandbox.ambilDataPosWebApp(reAuth.token, {
  pesanan: thisMonthIso,
  rekap: thisMonthIso,
  omzet: thisMonthIso
});
assert.equal(monthlySnap.pesananHarian.period.mode, 'month');
assert.equal(monthlySnap.rekapMasakan.period.mode, 'month');
assert.equal(monthlySnap.omzet.period.mode, 'month');
assert.equal(monthlySnap.dashboard.orderHariIni, defaultTodaySnap.dashboard.orderHariIni, 'Dashboard must stay strictly today-only');
assert.equal(monthlySnap.dashboard.totalPorsiDapur, defaultTodaySnap.dashboard.totalPorsiDapur, 'Dashboard dapur porsi must stay today-only');
const extraPastInMonth = [twoDaysAgoIso, threeDaysAgoIso].filter((d) => d.startsWith(thisMonthIso)).length;
const extraPastRp = (twoDaysAgoIso.startsWith(thisMonthIso) ? 12000 : 0) + (threeDaysAgoIso.startsWith(thisMonthIso) ? 14000 : 0);
const extraPastPorsi = extraPastInMonth * 2;
const extraPastHpp = extraPastInMonth * 6000;
assert.equal(monthlySnap.pesananHarian.totalCount, defaultTodaySnap.pesananHarian.totalCount + extraPastInMonth);
assert.equal(monthlySnap.pesananHarian.totalRp, defaultTodaySnap.pesananHarian.totalRp + extraPastRp);
assert.equal(monthlySnap.rekapMasakan.totalPorsi, Math.round((defaultTodaySnap.rekapMasakan.totalPorsi + extraPastPorsi) * 100) / 100);
assert.equal(monthlySnap.omzet.transaksi, defaultTodaySnap.omzet.transaksi + extraPastInMonth);
assert.equal(monthlySnap.omzet.omzet, defaultTodaySnap.omzet.omzet + extraPastRp);
assert.equal(monthlySnap.omzet.totalHpp, defaultTodaySnap.omzet.totalHpp + extraPastHpp);

// Specific date filter returns ONLY that exact date across all 3 reports
const dateSnap = sandbox.ambilDataPosWebApp(reAuth.token, {
  pesanan: twoDaysAgoIso,
  rekap: twoDaysAgoIso,
  omzet: twoDaysAgoIso
});
assert.equal(dateSnap.pesananHarian.period.mode, 'date');
assert.equal(dateSnap.pesananHarian.totalCount, 1);
assert.equal(dateSnap.pesananHarian.totalRp, 12000);
assert.equal(dateSnap.pesananHarian.items[0].nama, 'Meja 1 (Lupa Input 2 Hari Lalu)');
assert.equal(dateSnap.rekapMasakan.period.mode, 'date');
assert.equal(dateSnap.rekapMasakan.totalPorsi, 2);
const m07DateRow = dateSnap.rekapMasakan.items.find((x) => x.kode === 'M07');
assert.equal(m07DateRow.totalPesan, 2);
assert.equal(m07DateRow.sudahSiap, 2);
assert.equal(m07DateRow.status, 'SELESAI');
assert.equal(dateSnap.omzet.period.mode, 'date');
assert.equal(dateSnap.omzet.transaksi, 1);
assert.equal(dateSnap.omzet.omzet, 12000);
assert.equal(dateSnap.omzet.totalDiskon, 2000);
assert.equal(dateSnap.omzet.totalHpp, 6000);

// Staff security check on monthly period query
const staffMonthly = sandbox.ambilDataPosWebApp('', { pesanan: thisMonthIso, rekap: thisMonthIso, omzet: thisMonthIso });
assert.equal(staffMonthly.pesananHarian.totalRp, null, 'Staff must NOT receive pesananHarian.totalRp');
assert.equal(staffMonthly.omzet, null, 'Staff must NOT receive monthly omzet');
assert.equal(staffMonthly.rekapMasakan.period.mode, 'month');
console.log('  PASS Period filters (Hari Ini default, Bulanan, Tanggal Tertentu) across Pesanan Harian, Rekapitulasi Masakan, and Omzet + Staff masking');

console.log('ALL POS WEB APP WCAG, VM, & SECURITY CHECKS PASSED!');
