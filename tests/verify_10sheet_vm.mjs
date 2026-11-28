import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const code = fs.readFileSync(path.join(ROOT, 'dist', 'WarungDagoTea_AppsScript.gs'), 'utf8');
const names = ['Dashboard', 'Menu Hari Ini', 'Input Pesanan', 'Bank Menu', 'Rekap Dapur', 'Pesanan Harian', 'Rekapitulasi Masakan Harian', 'Omzet', 'Arsip Penjualan', 'Panduan'];
const sheets = {};
let lastAlert = '', lastToast = '', activated = '', activeSheet = '', flushed = false;
let pesananWritten = null, dapurWritten = null, clearedList = null, f5Format = '';

const now = new Date();
const older = new Date(now.getTime() - 600000);
const newest = new Date(now.getTime() + 5000);

// Simulate 6 existing rows where Row 2 was reused with the NEWEST timestamp!
const mockPesananRows = [
  [newest, 'WA Manual', 'Order Reused Row2', "'08111", '2x Ayam Bakar', '', 'Antar', 'Jl. Dago', 27000, false, 'Belum Bayar'],
  [older,  'Form PO',   'Lama 1', "'08222", '1x Lontong', '', 'Ambil Sendiri', '', 11000, true, 'Lunas Cash'],
  [older,  'Form PO',   'Lama 2', "'08223", '1x Lontong', '', 'Ambil Sendiri', '', 11000, true, 'Lunas Cash'],
  [older,  'Form PO',   'Lama 3', "'08224", '1x Lontong', '', 'Ambil Sendiri', '', 11000, true, 'Lunas Cash'],
  [older,  'Form PO',   'Lama 4', "'08225", '1x Lontong', '', 'Ambil Sendiri', '', 11000, true, 'Lunas Cash'],
  [older,  'Form PO',   'Lama 5', "'08226", '1x Lontong', '', 'Ambil Sendiri', '', 11000, true, 'Lunas Cash']
];

for (const n of names) {
  const imgs = [], sets = [], heights = {};
  const cells = {
    F4: 'Bu Sari', F5: '081234567890', F6: 'Antar', F7: 'Jl. Dago No. 5', F8: 'kuah pisah',
    I4: 'WA Manual', I5: 'Belum Bayar'
  };
  let menuGrid = [
    ['M15', 'Menu Utama', 'Ayam Bakar', 13500, 2],
    ['M21', 'Menu Utama', 'Nasi Timbel', 5000, 1]
  ];
  sheets[n] = {
    name: n, imgs, sets, heights, cells,
    getImages: () => imgs,
    getRowHeight: (r) => heights[r] || 32,
    setRowHeight: (r, h) => { heights[r] = h; },
    getLastRow: () => n === 'Pesanan Harian' ? 7 : 20,
    getMaxRows: () => 200,
    insertRowAfter: () => {},
    insertRowsAfter: () => {},
    getRangeList: (list) => ({ clearContent: () => { clearedList = list; } }),
    getRange: (a, b, nr, nc) => ({
      getDisplayValue: () => cells[a] || '',
      getValue: () => cells[a] || '',
      getValues: () => {
        if (a === 'D12:H111') return menuGrid;
        if (a === 'F2:F') return [['Order Lama'], ['']];
        if (a === 'H6:H') return [['Ayam Lama'], ['']];
        if (n === 'Pesanan Harian' && a === 2 && b === 4) return mockPesananRows;
        return [['']];
      },
      setValue: (v) => { cells[a] = v; sets.push({ cell: b ? 'R'+a+'C'+b : a, val: v }); },
      setValues: (v) => {
        if (n === 'Pesanan Harian') pesananWritten = { row: a, col: b, vals: v };
        if (n === 'Rekap Dapur') dapurWritten = { row: a, col: b, vals: v };
      },
      setNumberFormat: (fmt) => { if (a === 'F5') f5Format = fmt; },
      clearContent: () => sets.push({ cell: b ? 'R'+a+'C'+b : a, cleared: true }),
      activate: () => { activated = a; }
    }),
    insertImage: (blob, col, row, ox, oy) => {
      const o = { col, row, ox, oy };
      o.setWidth = (w) => { o.w = w; return o; };
      o.setHeight = (h) => { o.h = h; return o; };
      o.setAltTextTitle = (t) => { o.alt = t; return o; };
      o.assignScript = (fn) => { o.fn = fn; return o; };
      imgs.push(o); return o;
    }
  };
}
const pad2 = (x) => String(x).padStart(2, '0');
const ctx = {
  ScriptApp: { AuthMode: { FULL: 'FULL' }, requireAllScopes: () => {} },
  LockService: { getScriptLock: () => ({ waitLock: () => {}, releaseLock: () => {} }) },
  DriveApp: { getFileById: (id) => ({ getBlob: () => ({ id, getContentType: () => 'image/png', getBytes: () => Buffer.from('x') }) }) },
  Utilities: {
    base64Encode: () => 'eA==',
    formatDate: (d, tz, fmt) => {
      if (fmt === 'yyyy-MM-dd') return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate());
      if (fmt === 'dd/MM/yyyy') return pad2(d.getDate()) + '/' + pad2(d.getMonth() + 1) + '/' + d.getFullYear();
      if (fmt === 'dd/MM') return pad2(d.getDate()) + '/' + pad2(d.getMonth() + 1);
      if (fmt === 'HH:mm') return pad2(d.getHours()) + ':' + pad2(d.getMinutes());
      if (fmt === 'HH:mm:ss') return pad2(d.getHours()) + ':' + pad2(d.getMinutes()) + ':' + pad2(d.getSeconds());
      return '';
    }
  },
  SpreadsheetApp: {
    flush: () => { flushed = true; },
    getActiveSpreadsheet: () => ({
      getSheetByName: (n) => sheets[n],
      setActiveSheet: (s) => { activeSheet = s.name; },
      getSpreadsheetTimeZone: () => 'Asia/Jakarta',
      toast: (msg, title) => { lastToast = title + ': ' + msg; }
    }),
    newCellImage: () => { const b = { setSourceUrl: () => b, setAltTextTitle: () => b, setAltTextDescription: () => b, build: () => '[CellImage]' }; return b; },
    getUi: () => ({ ButtonSet: { YES_NO: 'YN' }, Button: { YES: 'Y' }, alert: (m) => { lastAlert = m; return 'Y'; } })
  }
};
vm.runInNewContext(code, ctx);

// 1. Test 10-sheet logo & buttons
ctx.pasangLogoDanTombolSemuaSheet();
let navCount = 0, actCount = 0;
for (const n of names) {
  navCount += sheets[n].imgs.filter(i => i.fn.startsWith('nav')).length;
  actCount += sheets[n].imgs.filter(i => !i.fn.startsWith('nav')).length;
}
if (navCount !== 90 || actCount !== 21) throw new Error('Expected 90 nav & 21 act, got ' + navCount + ' & ' + actCount);
for (const fn of ['navDashboard','navMenuHariIni','navBankMenu','navPesanan','navInputPesanan','navRekapDapur','navTotalMasak','navOmzetKasbon','navArsipMenu','navPanduan']) {
  activeSheet = ''; ctx[fn]();
  if (!activeSheet) throw new Error('Nav failed: ' + fn);
}

// 2. Test simpanPesananManual uses non-blocking toast + flush + preserves F5 @ text format
ctx.simpanPesananManual();
if (!flushed || !lastToast.includes('Pesanan #3 Tersimpan') || f5Format !== '@') {
  throw new Error('Manual save non-blocking check failed: flushed=' + flushed + ' toast=' + lastToast + ' fmt=' + f5Format);
}
if (pesananWritten.vals[0][8] !== 32000 || dapurWritten.vals.length !== 2) {
  throw new Error('Write values mismatch');
}

// 3. Test cekPesananTerbaru picks up reused Row 2 as orders[0] with unique uid!
const res = ctx.cekPesananTerbaru();
if (res.totalOrderHariIni !== 6 || res.orders[0].nama !== 'Order Reused Row2' || !res.orders[0].id.includes('Order Reused Row2')) {
  throw new Error('Monitor Suara reused-row detection failed: ' + JSON.stringify(res.orders[0]));
}

console.log('ALL 10-SHEET, BANK_MENU, & MONITOR SUARA VM TESTS PASSED! nav=' + navCount + ' act=' + actCount + ' topOrder=' + res.orders[0].nama);
