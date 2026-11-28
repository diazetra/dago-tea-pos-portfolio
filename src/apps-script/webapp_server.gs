// =========================================================================
// APLIKASI DAGO TEA POS WEB APP (ALL 10 MODULES + KUNCI PIN PEMILIK)
// Deploy 1 kali: Deploy -> New deployment -> Web app -> Execute as: Me
// =========================================================================

var SPREADSHEET_POS_ID_ = 'YOUR_SPREADSHEET_ID';
var OWNER_PIN_PROP_KEY_ = 'DAGO_TEA_OWNER_PIN';
var DEFAULT_OWNER_PIN_  = '123456';
var ORDER_PING_CACHE_KEY_ = 'DAGO_ORDER_PING_LIST';
var DATA_REV_CACHE_KEY_   = 'DAGO_DATA_REV_TS';
var MAX_HPP_BAHAN_ITEMS_  = 40;
var MAX_MENU_SLOTS_       = 100;

function ensureBankMenuBahanCols_(bankSheet) {
  if (!bankSheet) return false;
  var maxCols = bankSheet.getMaxColumns();
  if (maxCols < 13) {
    bankSheet.insertColumnsAfter(maxCols, 13 - maxCols);
  }
  var h12 = String(bankSheet.getRange(4, 12).getValue() || '').trim();
  if (!h12) bankSheet.getRange(4, 12).setValue('Rincian Bahan HPP');
  var h13 = String(bankSheet.getRange(4, 13).getValue() || '').trim();
  if (!h13) bankSheet.getRange(4, 13).setValue('Data Bahan HPP');
  return true;
}

function parseBahanHppJson_(raw) {
  var s = String(raw || '').trim();
  if (!s || s.charAt(0) !== '[') return [];
  try {
    var arr = JSON.parse(s);
    if (Object.prototype.toString.call(arr) !== '[object Array]') return [];
    var out = [];
    for (var i = 0; i < arr.length && out.length < MAX_HPP_BAHAN_ITEMS_; i++) {
      var it = arr[i];
      if (!it || typeof it !== 'object') continue;
      var nm = String(it.nama || it.n || '').trim().substring(0, 80);
      var bi = Math.max(0, Math.round(Number(it.biaya !== undefined ? it.biaya : it.b) || 0));
      if (!nm && bi <= 0) continue;
      out.push({ nama: nm, biaya: bi });
    }
    return out;
  } catch (err) {
    return [];
  }
}

function sanitizeBahanHpp_(rawBahan) {
  if (!rawBahan || Object.prototype.toString.call(rawBahan) !== '[object Array]') {
    return { items: [], total: 0, summary: '' };
  }
  var items = [];
  var total = 0;
  var parts = [];
  for (var i = 0; i < rawBahan.length; i++) {
    var b = rawBahan[i];
    if (!b || typeof b !== 'object') continue;
    var nm = String(b.nama || '').trim().substring(0, 80);
    var bi = Math.max(0, Math.round(Number(b.biaya) || 0));
    if (!nm && bi <= 0) continue;
    if (!nm) throw new Error('Nama bahan masakan pada baris ke-' + (items.length + 1) + ' wajib diisi.');
    if (items.length >= MAX_HPP_BAHAN_ITEMS_) {
      throw new Error('Maksimal ' + MAX_HPP_BAHAN_ITEMS_ + ' item bahan masakan untuk 1 menu.');
    }
    items.push({ nama: nm, biaya: bi });
    total += bi;
    parts.push(nm + ' (Rp' + formatRibuan_(bi) + ')');
  }
  return { items: items, total: total, summary: parts.join(', ') };
}

function sentuhRevisiData_(tsMs) {
  try {
    var ts = Number(tsMs) || new Date().getTime();
    CacheService.getScriptCache().put(DATA_REV_CACHE_KEY_, String(ts), 21600);
  } catch (err) {}
}

function catatPingPesananBaru_(rowNum, nama, detail, jam, tsMs) {
  try {
    var cache = CacheService.getScriptCache();
    var list = [];
    var raw = cache.get(ORDER_PING_CACHE_KEY_);
    if (raw) {
      var parsed = JSON.parse(raw);
      if (Object.prototype.toString.call(parsed) === '[object Array]') list = parsed;
    }
    var ts = Number(tsMs) || new Date().getTime();
    var cleanNama = String(nama || '').trim();
    list.push({
      id: rowNum + '|' + ts + '|' + cleanNama,
      rowNum: Number(rowNum) || 0,
      tsMs: ts,
      jam: String(jam || ''),
      nama: cleanNama,
      detail: String(detail || '')
    });
    if (list.length > 15) list = list.slice(-15);
    cache.put(ORDER_PING_CACHE_KEY_, JSON.stringify(list), 21600);
    cache.put(DATA_REV_CACHE_KEY_, String(ts), 21600);
  } catch (err) {}
}

// Endpoint ultra cepat (~5ms): cek sinyal pesanan baru & revisi data di CacheService tanpa membuka SpreadsheetApp.
function cekPingPesananCepat(lastSeenTs, lastRevTs) {
  var since = Number(lastSeenTs) || 0;
  var sinceRev = Number(lastRevTs) || 0;
  var orders = [];
  var maxTs = since;
  var revTs = sinceRev;
  var changed = false;
  try {
    var cache = CacheService.getScriptCache();
    var raw = cache.get(ORDER_PING_CACHE_KEY_);
    if (raw) {
      var list = JSON.parse(raw);
      if (Object.prototype.toString.call(list) === '[object Array]') {
        for (var i = 0; i < list.length; i++) {
          var item = list[i];
          var t = Number(item && item.tsMs) || 0;
          if (t > maxTs) maxTs = t;
          if (since > 0 && t > since) orders.push(item);
        }
      }
    }
    var rawRev = Number(cache.get(DATA_REV_CACHE_KEY_)) || 0;
    if (rawRev > revTs) revTs = rawRev;
    if (sinceRev > 0 && rawRev > sinceRev) changed = true;
  } catch (err) {}
  var nowTs = new Date().getTime();
  return {
    ts: maxTs || nowTs,
    revTs: revTs || nowTs,
    changed: changed || orders.length > 0,
    orders: orders
  };
}

function bukaSpreadsheetPos_() {
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SPREADSHEET_POS_ID_);
}

function getOwnerPin_() {
  try {
    var saved = PropertiesService.getScriptProperties().getProperty(OWNER_PIN_PROP_KEY_);
    if (saved && String(saved).trim().length >= 4) return String(saved).trim();
  } catch (err) {}
  return DEFAULT_OWNER_PIN_;
}

function isValidOwnerToken_(token) {
  var tok = String(token || '').trim();
  if (!tok) return false;
  try {
    return CacheService.getScriptCache().get('OWNER_TOK_' + tok) === '1';
  } catch (err) {
    return false;
  }
}

function requireOwnerToken_(token) {
  if (!isValidOwnerToken_(token)) {
    throw new Error('Akses khusus Pemilik. Masukkan PIN Pemilik terlebih dahulu.');
  }
}

function verifikasiPinPemilik(pin) {
  var cache = CacheService.getScriptCache();
  var failKey = 'OWNER_PIN_FAILS';
  var fails = parseInt(cache.get(failKey) || '0', 10) || 0;
  if (fails >= 5) {
    throw new Error('Terlalu banyak percobaan PIN salah. Tunggu 5 menit lalu coba lagi.');
  }

  var input = String(pin || '').trim();
  var expected = getOwnerPin_();
  if (!input || input !== expected) {
    cache.put(failKey, String(fails + 1), 300);
    throw new Error('PIN Pemilik salah (' + (fails + 1) + '/5 percobaan).');
  }

  cache.remove(failKey);
  var token = Utilities.getUuid();
  cache.put('OWNER_TOK_' + token, '1', 28800);
  return { ok: true, token: token };
}

function kunciModePemilik(token) {
  var tok = String(token || '').trim();
  if (tok) {
    try { CacheService.getScriptCache().remove('OWNER_TOK_' + tok); } catch (err) {}
  }
  return { ok: true };
}

function ubahPinPemilik(token, pinLama, pinBaru) {
  requireOwnerToken_(token);
  var oldP = String(pinLama || '').trim();
  var newP = String(pinBaru || '').trim();
  if (oldP !== getOwnerPin_()) {
    throw new Error('PIN lama tidak cocok.');
  }
  if (!/^\d{4,8}$/.test(newP)) {
    throw new Error('PIN baru harus berupa 4 sampai 8 digit angka.');
  }
  PropertiesService.getScriptProperties().setProperty(OWNER_PIN_PROP_KEY_, newP);
  return { ok: true, pesan: 'PIN Pemilik berhasil diperbarui.' };
}

function aturPinPemilikDariSheet() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.prompt(
    'Atur PIN Pemilik Web App',
    'PIN saat ini: ' + getOwnerPin_() + '\n\nMasukkan PIN baru (4-8 digit angka) lalu klik OK:',
    ui.ButtonSet.OK_CANCEL
  );
  if (res.getSelectedButton() !== ui.Button.OK) return;
  var newPin = String(res.getResponseText() || '').trim();
  if (!/^\d{4,8}$/.test(newPin)) {
    ui.alert('PIN harus berupa 4 sampai 8 digit angka (tanpa spasi/huruf).');
    return;
  }
  PropertiesService.getScriptProperties().setProperty(OWNER_PIN_PROP_KEY_, newPin);
  ui.alert('PIN Pemilik Web App berhasil diubah menjadi: ' + newPin);
}

function prioritasMenuUtamaMobile_(nama) {
  var s = String(nama || '').toLowerCase();
  if (/\bnasi\b/.test(s)) return 4;
  if (/ayam/.test(s)) return 1;
  if (/ikan|lele|peda|tongkol|bawal|pindang|nila|gurame|kembung|patin|bandeng|mujair|kakap|cakalang|tuna|teri|cue|gabus|selar|tenggiri/.test(s)) return 2;
  return 3;
}

function doGet() {
  return HtmlService.createHtmlOutput(htmlPosWebApp_())
    .setTitle('Dago Téa POS - Aplikasi Kasir & Dapur')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function parseDateMatchKey_(tgl, tz) {
  var isDateObj = Object.prototype.toString.call(tgl) === '[object Date]' && !isNaN(tgl.getTime());
  if (isDateObj) {
    return {
      iso: Utilities.formatDate(tgl, tz, 'yyyy-MM-dd'),
      dmy: Utilities.formatDate(tgl, tz, 'dd/MM/yyyy'),
      jam: Utilities.formatDate(tgl, tz, 'HH:mm'),
      tsMs: tgl.getTime()
    };
  }
  var s = String(tgl || '').trim();
  var mIso = s.match(/^(\d{4}-\d{2}-\d{2})/);
  var mDmy = s.match(/^(\d{2})\/(\d{2})\/(\d{4})/);
  var mDm  = s.match(/^(\d{2})\/(\d{2})\b/);
  var mJam = s.match(/(\d{1,2}:\d{2})/);
  var iso = '';
  if (mIso) {
    iso = mIso[1];
  } else if (mDmy) {
    iso = mDmy[3] + '-' + mDmy[2] + '-' + mDmy[1];
  } else if (mDm) {
    var yr = Utilities.formatDate(new Date(), tz, 'yyyy');
    iso = yr + '-' + mDm[2] + '-' + mDm[1];
  }
  var dmy = mDmy ? mDmy[0] : iso;
  if (!mDmy && /^\d{4}-\d{2}-\d{2}$/.test(iso)) {
    dmy = iso.substring(8, 10) + '/' + iso.substring(5, 7) + '/' + iso.substring(0, 4);
  }
  return {
    iso: iso,
    dmy: dmy,
    jam: mJam ? mJam[1] : '',
    tsMs: 0
  };
}

function hitungBayarInfo_(total, status, rawSudahBayar) {
  var tot = Math.max(0, Math.round(Number(total) || 0));
  var st = String(status || 'Belum Bayar').trim();
  if (st.indexOf('Lunas') === 0) {
    return { status: st, sudahBayar: tot, sisaTagihan: 0, isPartial: false, isUnpaid: false };
  }
  if (st.indexOf('Bayar Sebagian') === 0) {
    var dp = Math.max(0, Math.min(tot, Math.round(Number(rawSudahBayar) || 0)));
    var sisa = Math.max(0, tot - dp);
    return { status: st, sudahBayar: dp, sisaTagihan: sisa, isPartial: true, isUnpaid: sisa > 0 };
  }
  return { status: st, sudahBayar: 0, sisaTagihan: tot, isPartial: false, isUnpaid: tot > 0 };
}

function sanitizeItemCatatan_(raw) {
  return String(raw || '').replace(/[\[\]\r\n]+/g, ' ').replace(/\s+/g, ' ').trim().substring(0, 120);
}

function gabungCatatanDapur_(itemCatatan, orderCatatan) {
  var a = sanitizeItemCatatan_(itemCatatan);
  var b = String(orderCatatan || '').trim();
  if (a && b) return a + ' · ' + b;
  return a || b;
}

// Pisahkan daftar item Detail Pesanan berdasarkan koma di luar tanda kurung siku [...]
function splitDetailParts_(detailStr) {
  var s = String(detailStr || '');
  var parts = [];
  var cur = '';
  var depth = 0;
  for (var i = 0; i < s.length; i++) {
    var ch = s.charAt(i);
    if (ch === '[') { depth++; cur += ch; }
    else if (ch === ']') { if (depth > 0) depth--; cur += ch; }
    else if (ch === ',' && depth === 0) {
      if (cur.trim()) parts.push(cur.trim());
      cur = '';
    } else {
      cur += ch;
    }
  }
  if (cur.trim()) parts.push(cur.trim());
  return parts;
}

function ensureColDiskon_(pesananSheet) {
  if (!pesananSheet) return false;
  var maxCols = pesananSheet.getMaxColumns();
  if (maxCols < 21) {
    pesananSheet.insertColumnsAfter(maxCols, 21 - maxCols);
  }
  var hdr = String(pesananSheet.getRange(1, 21).getValue() || '').trim();
  if (!hdr) pesananSheet.getRange(1, 21).setValue('Diskon');
  return true;
}

function formatNamaMeja_(layanan, rawNama, rawMeja) {
  var cleanNama = String(rawNama || '').trim();
  if (layanan === 'Makan di Tempat') {
    if (/^Meja\s*\d+/i.test(cleanNama)) return cleanNama;
    var mejaNum = String(rawMeja || '').replace(/[^0-9]/g, '');
    if (!mejaNum) mejaNum = '1';
    return cleanNama ? ('Meja ' + mejaNum + ' (' + cleanNama + ')') : ('Meja ' + mejaNum);
  }
  return cleanNama;
}

function parseBackdateTimestamp_(reqIso, tz, now) {
  var todayIso = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  var iso = String(reqIso || '').trim();
  if (!iso || iso === todayIso) {
    return {
      timestamp: now,
      isBackdate: false,
      iso: todayIso,
      dmy: Utilities.formatDate(now, tz, 'dd/MM/yyyy')
    };
  }
  var m = iso.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) throw new Error('Format tanggal pesanan tidak valid.');
  if (iso > todayIso) throw new Error('Tanggal pesanan tidak boleh di masa depan.');
  var y = parseInt(m[1], 10);
  var mo = parseInt(m[2], 10) - 1;
  var d = parseInt(m[3], 10);
  var ts = new Date(y, mo, d, now.getHours(), now.getMinutes(), now.getSeconds());
  if (isNaN(ts.getTime()) || ts.getFullYear() !== y || ts.getMonth() !== mo || ts.getDate() !== d) {
    throw new Error('Tanggal pesanan tidak valid.');
  }
  return {
    timestamp: ts,
    isBackdate: true,
    iso: iso,
    dmy: m[3] + '/' + m[2] + '/' + m[1]
  };
}

function formatWaLink_(waRaw, nama, detail, layanan, alamat, total, status, namaWarung, infoBayar, sudahBayar, sisaTagihan, diskon) {
  var digits = String(waRaw || '').replace(/[^0-9]/g, '');
  if (!digits) return '';
  var norm = digits.replace(/^(0|62)?/, '62');
  var bi = hitungBayarInfo_(total, status, sudahBayar);
  var sisa = sisaTagihan !== undefined ? sisaTagihan : bi.sisaTagihan;
  var disc = Math.max(0, Math.round(Number(diskon) || 0));
  var discNote = disc > 0 ? (' (termasuk diskon Rp' + formatRibuan_(disc) + ')') : '';
  var msg = '';
  if (bi.status === 'Kasbon') {
    msg = 'Halo ' + nama + ', izin mengingatkan tagihan kasbon ' + namaWarung + ' (' + detail + ') sebesar Rp' + formatRibuan_(sisa) + discNote + '. Pembayaran: ' + infoBayar + '. Terima kasih!';
  } else if (bi.isPartial) {
    msg = 'Halo ' + nama + ', pesanan ' + namaWarung + ' (' + detail + ') total Rp' + formatRibuan_(total) + discNote +
      ' (sudah bayar Rp' + formatRibuan_(bi.sudahBayar) + ', sisa Rp' + formatRibuan_(sisa) + '). Pembayaran: ' + infoBayar + '. Terima kasih!';
  } else {
    msg = 'Halo ' + nama + ', pesanan ' + namaWarung + ' (' + detail + ') sudah siap' +
      (layanan === 'Antar' && alamat ? (' diantar ke ' + alamat) : '') +
      '! Total Rp' + formatRibuan_(total) + discNote +
      (bi.status.indexOf('Lunas') === 0 ? ' (LUNAS)' : (' - Pembayaran: ' + infoBayar)) +
      '. Terima kasih!';
  }
  return 'https://wa.me/' + norm + '?text=' + encodeURIComponent(msg);
}

function normalizePeriodSpec_(rawVal, todayIso) {
  var s = String(rawVal || '').trim();
  var curMonth = todayIso.substring(0, 7);
  if (/^\d{4}-\d{2}$/.test(s)) {
    return { mode: 'month', key: s, monthIso: s, dateIso: todayIso };
  }
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
    return {
      mode: s === todayIso ? 'today' : 'date',
      key: s,
      monthIso: s.substring(0, 7),
      dateIso: s
    };
  }
  return { mode: 'today', key: todayIso, monthIso: curMonth, dateIso: todayIso };
}

function matchesPeriodSpec_(isoDate, spec) {
  var d = String(isoDate || '').trim();
  if (!d || !spec || !spec.key) return false;
  if (spec.mode === 'month') return d.indexOf(spec.key) === 0;
  return d === spec.key;
}

function ambilDataPosWebApp(ownerToken, targetPeriodOrOpts) {
  var ss = bukaSpreadsheetPos_();
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var isOwner = isValidOwnerToken_(ownerToken);
  var now = new Date();
  var todayIso = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  var isObjOpts = targetPeriodOrOpts && typeof targetPeriodOrOpts === 'object';
  var pesananPer = normalizePeriodSpec_(isObjOpts ? targetPeriodOrOpts.pesanan : '', todayIso);
  var rekapPer   = normalizePeriodSpec_(isObjOpts ? targetPeriodOrOpts.rekap : '', todayIso);
  var omzetPer   = normalizePeriodSpec_(isObjOpts ? targetPeriodOrOpts.omzet : targetPeriodOrOpts, todayIso);
  var todayDisplay = Utilities.formatDate(now, tz, 'dd/MM/yyyy');
  var jamSync = Utilities.formatDate(now, tz, 'HH:mm:ss');

  var menuSheet    = ss.getSheetByName('Menu Hari Ini');
  var bankSheet    = ss.getSheetByName('Bank Menu');
  var pesananSheet = ss.getSheetByName('Pesanan Harian');
  var dapurSheet   = ss.getSheetByName('Rekap Dapur');
  var omzetSheet   = ss.getSheetByName('Omzet');
  var arsipSheet   = ss.getSheetByName('Arsip Penjualan');
  var panduanSheet = ss.getSheetByName('Panduan');

  // 1. Metadata & Menu Hari Ini
  var namaWarung = menuSheet ? (menuSheet.getRange('E2').getDisplayValue().trim() || 'Dago Téa') : 'Dago Téa';
  var waAdmin    = menuSheet ? menuSheet.getRange('E3').getDisplayValue().trim() : '';
  var alamatW    = menuSheet ? menuSheet.getRange('E4').getDisplayValue().trim() : '';
  var jamBuka    = menuSheet ? menuSheet.getRange('E5').getDisplayValue().trim() : '';
  var infoBayar  = menuSheet ? menuSheet.getRange('E6').getDisplayValue().trim() : '';
  var statusPO   = menuSheet ? (menuSheet.getRange('H3').getDisplayValue().trim() || 'BUKA') : 'BUKA';
  var broadcastText = '';
  if (menuSheet) {
    broadcastText = (menuSheet.getMaxRows() >= 113 ? menuSheet.getRange('D113').getDisplayValue() : '') ||
      (menuSheet.getMaxRows() >= 63 ? menuSheet.getRange('D63').getDisplayValue() : '');
  }

  var catOrder = {
    'Menu Sarapan': 1,
    'Menu Utama': 2,
    'Lauk & Tambahan': 3,
    'Menu Sayuran': 4,
    'Paket Spesial': 5
  };

  var menuItems = [];
  var inputMenus = [];
  var menuAktifCount = 0;
  var stokHabisCount = 0;
  var stokTipisCount = 0;

  if (menuSheet) {
    var mVals = menuSheet.getRange(10, 4, MAX_MENU_SLOTS_, 9).getValues();
    for (var m = 0; m < mVals.length; m++) {
      var kode = String(mVals[m][0] || '').trim();
      var aktif = mVals[m][1] === true;
      var kat = String(mVals[m][2] || '').trim();
      var nama = String(mVals[m][3] || '').trim();
      var harga = Number(mVals[m][4]) || 0;
      var kuota = mVals[m][5] === '' ? '' : Number(mVals[m][5]);
      var terpesan = Number(mVals[m][6]) || 0;
      var sisaRaw = mVals[m][7];
      var statusStok = String(mVals[m][8] || '').trim();

      if (nama) {
        if (aktif) menuAktifCount++;
        if (statusStok === 'HABIS') stokHabisCount++;
        if (statusStok === 'Hampir Habis') stokTipisCount++;
        menuItems.push({
          row: 10 + m,
          kode: kode,
          aktif: aktif,
          kategori: kat,
          nama: nama,
          harga: harga,
          kuota: kuota,
          terpesan: terpesan,
          sisaStok: sisaRaw === '-' || sisaRaw === '' ? '' : Number(sisaRaw),
          statusStok: statusStok
        });
        if (aktif) {
          inputMenus.push({
            kode: kode,
            kategori: kat || 'Menu Utama',
            nama: nama,
            harga: harga,
            sisaStok: sisaRaw === '-' || sisaRaw === '' ? '' : Number(sisaRaw),
            statusStok: statusStok,
            catPrio: catOrder[kat] || 6,
            subPrio: kat === 'Menu Utama' ? prioritasMenuUtamaMobile_(nama) : 0,
            idx: m
          });
        }
      }
    }
  }
  var alphaInputCats = {
    'Lauk & Tambahan': true,
    'Menu Sayuran': true,
    'Paket Spesial': true
  };
  inputMenus.sort(function (a, b) {
    if (a.catPrio !== b.catPrio) return a.catPrio - b.catPrio;
    if (a.subPrio !== b.subPrio) return a.subPrio - b.subPrio;
    if (alphaInputCats[a.kategori] && a.kategori === b.kategori) {
      var cmp = String(a.nama || '').toLowerCase().localeCompare(String(b.nama || '').toLowerCase(), 'id');
      if (cmp !== 0) return cmp;
    }
    return a.idx - b.idx;
  });

  // 2. Pesanan Harian
  var pesananAll = [];
  var pesananDateById = {};
  var orderTodayCount = 0;
  var omzetToday = 0;
  var lunasToday = 0;
  var lunasCashToday = 0;
  var lunasQrisToday = 0;
  var belumToday = 0;
  var kasbonToday = 0;
  var belumLunasCountAll = 0;
  var piutangAllRp = 0;
  var perluDitagih = [];
  var orgBelumBungkusToday = 0;

  // Laporan Omzet for selected filterIso
  var omzTrans = 0, omzTotal = 0, omzCash = 0, omzQris = 0, omzBelum = 0, omzDiskon = 0, diskonToday = 0;

  if (pesananSheet) {
    var pLast = pesananSheet.getLastRow();
    if (pLast >= 2) {
      var maxCols = pesananSheet.getMaxColumns();
      var hasColS = maxCols >= 19;
      var hasColU = maxCols >= 21;
      var readCols = hasColU ? 18 : (hasColS ? 16 : 11);
      var pVals = pesananSheet.getRange(2, 4, pLast - 1, readCols).getValues();
      for (var p = 0; p < pVals.length; p++) {
        var r = pVals[p];
        var pNama = String(r[2] || '').trim();
        if (!pNama) continue;

        var rowNum = p + 2;
        var dt = parseDateMatchKey_(r[0], tz);
        pesananDateById[rowNum] = dt.iso;
        var isToday = dt.iso === todayIso;
        var isOmzetPeriod = matchesPeriodSpec_(dt.iso, omzetPer);
        var pSumber = String(r[1] || 'WA Manual').trim();
        var pWa = String(r[3] || '').replace(/^'+/, '').trim();
        var pDetail = String(r[4] || '').trim();
        var pCat = String(r[5] || '').trim();
        var pLay = String(r[6] || 'Ambil Sendiri').trim();
        var pAlm = String(r[7] || '').trim();
        var pTot = Number(r[8]) || 0;
        var pBung = r[9] === true;
        var pStat = String(r[10] || 'Belum Bayar').trim();
        var rawDp = hasColS ? r[15] : 0;
        var pDiskon = hasColU ? Math.max(0, Math.round(Number(r[17]) || 0)) : 0;
        var bi = hitungBayarInfo_(pTot, pStat, rawDp);
        var waUrl = formatWaLink_(pWa, pNama, pDetail, pLay, pAlm, pTot, pStat, namaWarung, infoBayar, bi.sudahBayar, bi.sisaTagihan, pDiskon);

        if (isToday) {
          orderTodayCount++;
          omzetToday += pTot;
          diskonToday += pDiskon;
          if (!pBung) orgBelumBungkusToday++;
          if (pStat === 'Lunas Cash') { lunasToday += pTot; lunasCashToday += pTot; }
          else if (pStat === 'Lunas Transfer/QRIS') { lunasToday += pTot; lunasQrisToday += pTot; }
          else if (pStat === 'Bayar Sebagian (QRIS/TF)') { lunasToday += bi.sudahBayar; lunasQrisToday += bi.sudahBayar; belumToday += bi.sisaTagihan; }
          else if (pStat.indexOf('Bayar Sebagian') === 0) { lunasToday += bi.sudahBayar; lunasCashToday += bi.sudahBayar; belumToday += bi.sisaTagihan; }
          else if (pStat === 'Kasbon') { kasbonToday += bi.sisaTagihan; }
          else { belumToday += bi.sisaTagihan; }
        }
        if (isOmzetPeriod) {
          omzTrans++;
          omzTotal += pTot;
          omzDiskon += pDiskon;
          if (pStat === 'Lunas Cash') omzCash += pTot;
          else if (pStat === 'Lunas Transfer/QRIS') omzQris += pTot;
          else if (pStat === 'Bayar Sebagian (QRIS/TF)') { omzQris += bi.sudahBayar; omzBelum += bi.sisaTagihan; }
          else if (pStat.indexOf('Bayar Sebagian') === 0) { omzCash += bi.sudahBayar; omzBelum += bi.sisaTagihan; }
          else omzBelum += bi.sisaTagihan;
        }
        if (bi.isUnpaid) {
          belumLunasCountAll++;
          piutangAllRp += bi.sisaTagihan;
          perluDitagih.push({
            row: rowNum,
            tglStr: dt.dmy + (dt.jam ? (' ' + dt.jam) : ''),
            nama: pNama,
            wa: pWa,
            detail: pDetail,
            catatan: pCat,
            total: pTot,
            diskon: pDiskon,
            sudahBayar: bi.sudahBayar,
            sisaTagihan: bi.sisaTagihan,
            statusBayar: pStat,
            waUrl: waUrl
          });
        }

        pesananAll.push({
          row: rowNum,
          tsMs: dt.tsMs || rowNum,
          isoDate: dt.iso,
          tglStr: dt.dmy,
          jam: dt.jam,
          isToday: isToday,
          sumber: pSumber,
          nama: pNama,
          wa: pWa,
          detail: pDetail,
          catatan: pCat,
          layanan: pLay,
          alamat: pAlm,
          subtotal: pTot + pDiskon,
          diskon: pDiskon,
          total: pTot,
          sudahBayar: bi.sudahBayar,
          sisaTagihan: bi.sisaTagihan,
          isPartial: bi.isPartial,
          dibungkus: pBung,
          statusBayar: pStat,
          waUrl: waUrl
        });
      }
    }
  }
  pesananAll.sort(function (a, b) {
    return b.tsMs !== a.tsMs ? (b.tsMs - a.tsMs) : (b.row - a.row);
  });

  // 3. Bank Menu HPP lookup (server-side only, HPP never leaked when !isOwner!)
  var hppByCode = {};
  var hppByName = {};
  var bankMenuData = null;
  if (bankSheet) {
    var hasBahanCols = bankSheet.getMaxColumns() >= 13;
    var bVals = bankSheet.getRange(5, 4, MAX_MENU_SLOTS_, hasBahanCols ? 10 : 8).getValues();
    var bankItems = [];
    var totalRegistered = 0;
    var hppFilled = 0;
    var sumMargin = 0;
    var marginCount = 0;
    var aktifBank = 0;

    for (var b = 0; b < bVals.length; b++) {
      var bKode = String(bVals[b][0] || ('M' + (b + 1 < 10 ? '0' : '') + (b + 1))).trim();
      var bKat  = String(bVals[b][1] || '').trim();
      var bNama = String(bVals[b][2] || '').trim();
      var bHrg  = bVals[b][3] === '' ? '' : (Number(bVals[b][3]) || 0);
      var bHpp  = bVals[b][4] === '' ? '' : (Number(bVals[b][4]) || 0);
      var bStat = String(bVals[b][7] || '').trim();
      var bBahan = (isOwner && hasBahanCols) ? parseBahanHppJson_(bVals[b][9]) : [];

      if (bKode && bHpp !== '') hppByCode[bKode] = bHpp;
      if (bNama && bHpp !== '') hppByName[bNama.toLowerCase()] = bHpp;
      if (isOwner) {
        var bLaba = (bNama && bHpp !== '') ? ((Number(bHrg) || 0) - bHpp) : '';
        var bMarg = (bNama && bHpp !== '' && Number(bHrg) > 0) ? (bLaba / Number(bHrg)) : '';
        if (bNama) {
          totalRegistered++;
          if (bHpp !== '' && bHpp > 0) hppFilled++;
          if (bMarg !== '') { sumMargin += bMarg; marginCount++; }
          if (bStat === 'AKTIF') aktifBank++;
        }
        bankItems.push({
          row: 5 + b,
          kode: bKode,
          kategori: bKat,
          nama: bNama,
          harga: bHrg,
          hpp: bHpp,
          laba: bLaba,
          margin: bMarg,
          statusHariIni: bStat,
          bahan: bBahan,
          bahanCount: bBahan.length
        });
      }
    }
    if (isOwner) {
      bankMenuData = {
        totalMenu: totalRegistered,
        hppTerisi: hppFilled,
        avgMargin: marginCount > 0 ? (sumMargin / marginCount) : 0,
        aktifCount: aktifBank,
        items: bankItems
      };
    }
  }

  // 4. Rekap Dapur (Hari Ini) & Rekapitulasi Masakan (sesuai periode: Hari Ini / Bulanan / Tanggal Tertentu)
  var dapurItems = [];
  var dapurTotalPorsi = 0;
  var dapurSiapItems = 0;
  var dapurBelumItems = 0;
  var pesanByCodeToday = {};
  var pesanByCodeRekap = {};
  var siapByCodeRekap = {};
  var dapurOrderIds = {};
  var hppToday = 0;
  var hppFilterDate = 0;
  var codeByName = {};
  for (var cn = 0; cn < menuItems.length; cn++) {
    if (menuItems[cn].kode && menuItems[cn].nama) {
      codeByName[menuItems[cn].nama.toLowerCase().trim()] = menuItems[cn].kode;
    }
  }

  if (dapurSheet) {
    var dLast = dapurSheet.getLastRow();
    if (dLast >= 6) {
      var dVals = dapurSheet.getRange(6, 4, dLast - 5, 9).getValues();
      for (var d = 0; d < dVals.length; d++) {
        var dr = dVals[d];
        var dNama = String(dr[4] || '').trim();
        if (!dNama) continue;
        var dId   = parseInt(dr[0], 10) || 0;
        var dKode = String(dr[1] || '').trim();
        var dKat  = String(dr[2] || '').trim();
        var dQty  = Math.round((Number(dr[3]) || 0) * 100) / 100;
        var dPemb = String(dr[5] || '').trim();
        var dCat  = String(dr[6] || '').trim();
        var dLay  = String(dr[7] || '').trim();
        var dSiap = dr[8] === true;

        if (dId >= 2) dapurOrderIds[dId] = true;
        var orderIso = pesananDateById[dId] || '';
        var isOrderToday = orderIso === todayIso;
        var isOrderRekap = matchesPeriodSpec_(orderIso, rekapPer);
        var isOrderOmzet = matchesPeriodSpec_(orderIso, omzetPer);
        var unitHpp = hppByCode[dKode] || 0;
        if (isOrderToday) hppToday += dQty * unitHpp;
        if (isOrderOmzet) hppFilterDate += dQty * unitHpp;

        if (isOrderRekap && dKode) {
          pesanByCodeRekap[dKode] = Math.round(((pesanByCodeRekap[dKode] || 0) + dQty) * 100) / 100;
          if (dSiap) siapByCodeRekap[dKode] = Math.round(((siapByCodeRekap[dKode] || 0) + dQty) * 100) / 100;
        }

        // Progres Dapur, Total Porsi, & Rekap Dapur otomatis reset harian jam 00:00 (hanya hari ini)
        if (!isOrderToday) continue;

        dapurTotalPorsi += dQty;
        if (dSiap) dapurSiapItems++; else dapurBelumItems++;
        if (dKode) {
          pesanByCodeToday[dKode] = Math.round(((pesanByCodeToday[dKode] || 0) + dQty) * 100) / 100;
        }

        dapurItems.push({
          row: 6 + d,
          idOrder: dId,
          kode: dKode,
          kategori: dKat,
          qty: dQty,
          nama: dNama,
          pembeli: dPemb,
          catatan: dCat,
          layanan: dLay,
          siap: dSiap
        });
      }
    }
  }
  dapurTotalPorsi = Math.round(dapurTotalPorsi * 100) / 100;

  // Fallback HPP & Rekap Masakan untuk pesanan backdate atau pesanan lama yg tidak ada di Rekap Dapur
  for (var hf = 0; hf < pesananAll.length; hf++) {
    var poH = pesananAll[hf];
    if (dapurOrderIds[poH.row] || !poH.detail) continue;
    var matchToday = poH.isoDate === todayIso;
    var matchOmz = matchesPeriodSpec_(poH.isoDate, omzetPer);
    var matchRkp = matchesPeriodSpec_(poH.isoDate, rekapPer);
    if (!matchToday && !matchOmz && !matchRkp) continue;
    var hParts = splitDetailParts_(poH.detail);
    for (var hp = 0; hp < hParts.length; hp++) {
      var hm = hParts[hp].trim().match(/^(\d+(?:[.,]\d+)?)\s*x\s+(.+?)(?:\s*\[[^\]]*\])?$/i);
      if (!hm) continue;
      var hq = Math.round((parseFloat(hm[1].replace(',', '.')) || 0) * 100) / 100;
      var nmLow = hm[2].trim().toLowerCase();
      var hUnit = hppByName[nmLow] || 0;
      if (hq > 0 && hUnit > 0) {
        if (matchToday) hppToday += hq * hUnit;
        if (matchOmz) hppFilterDate += hq * hUnit;
      }
      if (matchRkp && hq > 0) {
        var fCode = codeByName[nmLow];
        if (fCode) {
          pesanByCodeRekap[fCode] = Math.round(((pesanByCodeRekap[fCode] || 0) + hq) * 100) / 100;
          if (poH.dibungkus) {
            siapByCodeRekap[fCode] = Math.round(((siapByCodeRekap[fCode] || 0) + hq) * 100) / 100;
          }
        }
      }
    }
  }

  var rekapMasakanItems = [];
  var rmTotalPorsi = 0, rmBelumSiap = 0, rmSelesaiCount = 0, rmOrderedCount = 0;
  var katTotals = { 'Menu Sarapan': 0, 'Menu Utama': 0, 'Lauk & Tambahan': 0, 'Menu Sayuran': 0, 'Paket Spesial': 0 };
  var topCandidates = [];

  for (var rm = 0; rm < menuItems.length; rm++) {
    var mi = menuItems[rm];
    var tpToday = pesanByCodeToday[mi.kode] || 0;
    if (tpToday > 0) {
      if (katTotals.hasOwnProperty(mi.kategori)) {
        katTotals[mi.kategori] = Math.round((katTotals[mi.kategori] + tpToday) * 100) / 100;
      }
      topCandidates.push({ nama: mi.nama, porsi: tpToday });
    }
    var tp = pesanByCodeRekap[mi.kode] || 0;
    var ssQty = siapByCodeRekap[mi.kode] || 0;
    var blm = Math.round(Math.max(0, tp - ssQty) * 100) / 100;
    var stStr = tp === 0 ? '-' : (blm === 0 ? 'SELESAI' : ('Sisa ' + blm));
    rmTotalPorsi = Math.round((rmTotalPorsi + tp) * 100) / 100;
    rmBelumSiap = Math.round((rmBelumSiap + blm) * 100) / 100;
    if (tp > 0) {
      rmOrderedCount++;
      if (blm === 0) rmSelesaiCount++;
    }
    rekapMasakanItems.push({
      kode: mi.kode,
      kategori: mi.kategori,
      nama: mi.nama,
      totalPesan: tp,
      sudahSiap: ssQty,
      belumSiap: blm,
      status: stStr
    });
  }
  topCandidates.sort(function (a, b) { return b.porsi - a.porsi; });

  // 5. Omzet & Arsip (STRICTLY Owner-Only!)
  var biayaLain = omzetSheet ? (Number(omzetSheet.getRange('G7').getValue()) || 0) : 0;
  var labaToday = Math.round(omzetToday - hppToday - biayaLain);
  var omzetData = null;
  var arsipData = null;

  if (isOwner) {
    var labaFilter = Math.round(omzTotal - hppFilterDate - biayaLain);
    omzetData = {
      period: omzetPer,
      tanggalIso: omzetPer.key,
      transaksi: omzTrans,
      omzet: omzTotal,
      totalDiskon: omzDiskon,
      lunasCash: omzCash,
      lunasQris: omzQris,
      belumBayarHariIni: omzBelum,
      totalHpp: Math.round(hppFilterDate),
      biayaLain: biayaLain,
      labaBersih: labaFilter,
      marginPct: omzTotal > 0 ? (labaFilter / omzTotal) : 0,
      totalPiutangCount: belumLunasCountAll,
      totalPiutangRp: piutangAllRp,
      daftarKasbon: perluDitagih
    };

    var arsipRows = [];
    if (arsipSheet) {
      var aLast = arsipSheet.getLastRow();
      if (aLast >= 4) {
        var aVals = arsipSheet.getRange(4, 4, aLast - 3, 10).getValues();
        for (var a = 0; a < aVals.length; a++) {
          var ar = aVals[a];
          if (!ar[0] && !ar[6]) continue;
          var adt = parseDateMatchKey_(ar[0], tz);
          arsipRows.push({
            row: 4 + a,
            iso: adt.iso || '',
            tanggal: adt.dmy || String(ar[0]),
            sarapan: String(ar[1] || ''),
            utama: String(ar[2] || ''),
            lauk: String(ar[3] || ''),
            sayuran: String(ar[4] || ''),
            paket: String(ar[5] || ''),
            totalOrder: Number(ar[6]) || 0,
            totalPorsi: Number(ar[7]) || 0,
            totalOmzet: Number(ar[8]) || 0,
            status: String(ar[9] || '')
          });
        }
      }
    }
    arsipRows.sort(function (a, b) {
      if (a.iso && b.iso && a.iso !== b.iso) return a.iso < b.iso ? 1 : -1;
      return b.row - a.row;
    });
    arsipData = { items: arsipRows };
  }

  // 6. Panduan
  var panduanItems = [];
  if (panduanSheet) {
    var pdVals = panduanSheet.getRange('D3:E10').getValues();
    for (var pd = 0; pd < pdVals.length; pd++) {
      if (String(pdVals[pd][0] || '').trim()) {
        panduanItems.push({
          langkah: String(pdVals[pd][0]).trim(),
          penjelasan: String(pdVals[pd][1] || '').trim()
        });
      }
    }
  }

  var pesananHariIniList = [];
  var pesananFilteredList = [];
  var pesananFilteredTotalRp = 0;
  for (var ph = 0; ph < pesananAll.length; ph++) {
    if (pesananAll[ph].isToday) pesananHariIniList.push(pesananAll[ph]);
    if (matchesPeriodSpec_(pesananAll[ph].isoDate, pesananPer)) {
      pesananFilteredList.push(pesananAll[ph]);
      pesananFilteredTotalRp += pesananAll[ph].total;
    }
  }

  return {
    isOwner: isOwner,
    meta: {
      namaWarung: namaWarung,
      waAdmin: waAdmin,
      alamat: alamatW,
      jamBuka: jamBuka,
      infoBayar: infoBayar,
      statusPO: statusPO,
      tanggalDisplay: todayDisplay,
      tanggalIso: todayIso,
      bulanIso: todayIso.substring(0, 7),
      jamSync: jamSync
    },
    dashboard: {
      orderHariIni: orderTodayCount,
      dapurSiap: dapurSiapItems,
      dapurTotal: dapurSiapItems + dapurBelumItems,
      dapurBelumSiap: dapurBelumItems,
      totalPorsiDapur: dapurTotalPorsi,
      menuAktifCount: menuAktifCount,
      stokHabisCount: stokHabisCount,
      stokTipisCount: stokTipisCount,
      belumLunasCount: belumLunasCountAll,
      kategoriPorsi: [
        { label: 'Sarapan', porsi: katTotals['Menu Sarapan'] },
        { label: 'Utama',   porsi: katTotals['Menu Utama'] },
        { label: 'Lauk',    porsi: katTotals['Lauk & Tambahan'] },
        { label: 'Sayuran', porsi: katTotals['Menu Sayuran'] },
        { label: 'Paket',   porsi: katTotals['Paket Spesial'] }
      ],
      top5: topCandidates.slice(0, 5),
      pesananTerbaru: pesananHariIniList.slice(0, 10),
      keuangan: isOwner ? {
        omzetHariIni: omzetToday,
        diskonHariIni: diskonToday,
        lunasHariIni: lunasToday,
        totalHpp: Math.round(hppToday),
        biayaLain: biayaLain,
        labaBersih: labaToday,
        marginPct: omzetToday > 0 ? (labaToday / omzetToday) : 0,
        piutangTotal: piutangAllRp,
        komposisiBayar: [
          { label: 'Lunas Cash',    nominal: lunasCashToday },
          { label: 'Lunas QRIS/TF', nominal: lunasQrisToday },
          { label: 'Belum Bayar',   nominal: belumToday },
          { label: 'Kasbon',        nominal: kasbonToday }
        ],
        perluDitagih: perluDitagih.slice(0, 10)
      } : null
    },
    menuHariIni: {
      items: menuItems,
      broadcastText: broadcastText
    },
    inputMenus: inputMenus,
    rekapDapur: {
      totalOrder: orderTodayCount,
      totalPorsi: dapurTotalPorsi,
      belumSiapCount: dapurBelumItems,
      orgBelumCount: orgBelumBungkusToday,
      items: dapurItems
    },
    pesananHarian: {
      period: pesananPer,
      totalCount: pesananFilteredList.length,
      totalRp: isOwner ? pesananFilteredTotalRp : null,
      items: pesananFilteredList.slice(0, 500)
    },
    rekapMasakan: {
      period: rekapPer,
      totalPorsi: rmTotalPorsi,
      belumSiap: rmBelumSiap,
      selesaiCount: rmSelesaiCount,
      orderedCount: rmOrderedCount,
      items: rekapMasakanItems
    },
    bankMenu: bankMenuData,
    omzet: omzetData,
    arsip: arsipData,
    panduan: panduanItems
  };
}

function simpanPesananMobile(payload) {
  if (!payload || typeof payload !== 'object') {
    throw new Error('Data pesanan tidak valid.');
  }

  var layanan = String(payload.layanan || '').trim() || 'Ambil Sendiri';
  var nama = formatNamaMeja_(layanan, payload.nama, payload.noMeja);
  var noWa = String(payload.noWa || '').replace(/[^0-9+]/g, '').trim();
  var alamat = layanan === 'Antar' ? String(payload.alamat || '').trim() : '';
  var catatan = String(payload.catatan || '').trim();
  var sumber = String(payload.sumber || '').trim() || 'WA Manual';
  var statusBayar = String(payload.statusBayar || '').trim() || 'Belum Bayar';
  var ownerToken = String(payload.ownerToken || '').trim();
  var reqTanggalIso = String(payload.tanggalIso || '').trim();
  var rawDiskon = Math.max(0, Math.round(Number(payload.diskon) || 0));
  var rawItems = payload.items || [];

  if (!nama) throw new Error('Nama pembeli wajib diisi.');
  if (!rawItems || rawItems.length === 0) throw new Error('Pilih minimal 1 menu sebelum menyimpan.');
  if (rawDiskon > 0) requireOwnerToken_(ownerToken);

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = bukaSpreadsheetPos_();
    var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
    var tsInfo = parseBackdateTimestamp_(reqTanggalIso, tz, new Date());
    if (tsInfo.isBackdate) requireOwnerToken_(ownerToken);

    var menuMap = bacaMenuMap_(ss);
    var pesananSheet = ss.getSheetByName('Pesanan Harian');
    var dapurSheet = ss.getSheetByName('Rekap Dapur');
    if (!pesananSheet) throw new Error('Sheet Pesanan Harian tidak ditemukan.');

    var orderedItems = [];
    var detailParts = [];
    var subtotalHarga = 0;

    for (var i = 0; i < rawItems.length; i++) {
      var code = String(rawItems[i].kode || '').trim();
      var qty = parseFloat(String(rawItems[i].qty || '').replace(',', '.')) || 0;
      if (!code || qty <= 0) continue;
      qty = Math.round(qty * 100) / 100;

      var info = menuMap[code];
      if (!info || !info.nama) continue;
      var itemNote = sanitizeItemCatatan_(rawItems[i].catatan);

      orderedItems.push({
        kode: code,
        kategori: info.kategori,
        nama: info.nama,
        harga: info.harga,
        qty: qty,
        catatan: itemNote
      });
      detailParts.push(qty + 'x ' + info.nama + (itemNote ? (' [' + itemNote + ']') : ''));
      subtotalHarga += Math.round(qty * info.harga);
    }

    if (orderedItems.length === 0) throw new Error('Jumlah porsi harus lebih dari 0.');

    var diskon = Math.min(subtotalHarga, rawDiskon);
    var totalHarga = Math.max(0, subtotalHarga - diskon);

    var colNama = pesananSheet.getRange('F2:F').getValues();
    var targetRow = 2;
    for (var r = 0; r < colNama.length; r++) {
      if (String(colNama[r][0]).trim() === '') {
        targetRow = r + 2;
        break;
      }
      targetRow = r + 3;
    }
    if (targetRow > pesananSheet.getMaxRows()) {
      pesananSheet.insertRowAfter(pesananSheet.getMaxRows());
    }

    var timestamp = tsInfo.timestamp;
    var isBackdate = tsInfo.isBackdate;
    var paidVal = 0;
    var finalStatus = statusBayar;
    if (finalStatus.indexOf('Lunas') === 0) {
      paidVal = totalHarga;
    } else if (finalStatus.indexOf('Bayar Sebagian') === 0) {
      var dpIn = Math.max(0, Math.round(Number(payload.sudahBayar) || 0));
      if (dpIn <= 0) {
        finalStatus = 'Belum Bayar';
        paidVal = 0;
      } else if (dpIn >= totalHarga) {
        finalStatus = finalStatus.indexOf('QRIS') !== -1 ? 'Lunas Transfer/QRIS' : 'Lunas Cash';
        paidVal = totalHarga;
      } else {
        paidVal = dpIn;
      }
    }
    pesananSheet.getRange(targetRow, 4, 1, 11).setValues([[
      timestamp,
      sumber,
      nama,
      noWa ? ("'" + noWa) : '',
      detailParts.join(', '),
      catatan,
      layanan,
      alamat,
      totalHarga,
      isBackdate ? true : false,
      finalStatus
    ]]);
    if (pesananSheet.getMaxColumns() >= 19) {
      pesananSheet.getRange(targetRow, 19).setValue(paidVal);
    }
    if (diskon > 0) {
      ensureColDiskon_(pesananSheet);
      pesananSheet.getRange(targetRow, 21).setValue(diskon);
    } else if (pesananSheet.getMaxColumns() >= 21) {
      pesananSheet.getRange(targetRow, 21).setValue('');
    }

    if (!isBackdate && dapurSheet && orderedItems.length > 0) {
      var colMenu = dapurSheet.getRange('H6:H').getValues();
      var startDapur = 6;
      for (var d = 0; d < colMenu.length; d++) {
        if (String(colMenu[d][0]).trim() === '') {
          startDapur = d + 6;
          break;
        }
        startDapur = d + 7;
      }
      var dapurRows = [];
      for (var n = 0; n < orderedItems.length; n++) {
        var o = orderedItems[n];
        dapurRows.push([targetRow, o.kode, o.kategori, o.qty, o.nama, nama, gabungCatatanDapur_(o.catatan, catatan), layanan, false]);
      }
      if (startDapur + dapurRows.length - 1 > dapurSheet.getMaxRows()) {
        dapurSheet.insertRowsAfter(dapurSheet.getMaxRows(), dapurRows.length);
      }
      dapurSheet.getRange(startDapur, 4, dapurRows.length, 9).setValues(dapurRows);
    }

    var jamOrderStr = Utilities.formatDate(timestamp, tz, 'HH:mm');
    var detailJoin = detailParts.join(', ');
    if (isBackdate) {
      arsipkanHariIniInternal_(ss, tsInfo.iso);
      SpreadsheetApp.flush();
      sentuhRevisiData_();
    } else {
      SpreadsheetApp.flush();
      catatPingPesananBaru_(targetRow, nama, detailJoin, jamOrderStr, timestamp.getTime());
    }
    return {
      ok: true,
      idOrder: targetRow,
      jam: jamOrderStr,
      tanggalDisplay: tsInfo.dmy,
      tanggalIso: tsInfo.iso,
      isBackdate: isBackdate,
      nama: nama,
      detail: detailJoin,
      subtotalHarga: subtotalHarga,
      diskon: diskon,
      totalHarga: totalHarga
    };
  } finally {
    lock.releaseLock();
  }
}

function simpanMenuHariIniWeb(updates) {
  if (!updates || !updates.length) return { ok: true, updated: 0 };
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = bukaSpreadsheetPos_();
    var sh = ss.getSheetByName('Menu Hari Ini');
    if (!sh) throw new Error('Sheet Menu Hari Ini tidak ditemukan.');
    var aktifVals = sh.getRange(10, 5, MAX_MENU_SLOTS_, 1).getValues();
    var kuotaVals = sh.getRange(10, 9, MAX_MENU_SLOTS_, 1).getValues();
    var count = 0;
    for (var i = 0; i < updates.length; i++) {
      var u = updates[i];
      var idx = (parseInt(u.row, 10) || 0) - 10;
      if (idx < 0 || idx >= MAX_MENU_SLOTS_) continue;
      if (typeof u.aktif === 'boolean') aktifVals[idx][0] = u.aktif;
      if (u.kuota !== undefined) {
        var kv = String(u.kuota).trim();
        var kn = parseInt(kv, 10);
        kuotaVals[idx][0] = (kv === '' || isNaN(kn) || kn < 0) ? '' : kn;
      }
      count++;
    }
    sh.getRange(10, 5, MAX_MENU_SLOTS_, 1).setValues(aktifVals);
    sh.getRange(10, 9, MAX_MENU_SLOTS_, 1).setValues(kuotaVals);
    SpreadsheetApp.flush();
    sentuhRevisiData_();
    return { ok: true, updated: count };
  } finally {
    lock.releaseLock();
  }
}

function ubahStatusSiapDapurWeb(rowNum, isReady) {
  var r = parseInt(rowNum, 10) || 0;
  if (r < 6) throw new Error('Baris dapur tidak valid.');
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = bukaSpreadsheetPos_();
    var dapurSheet = ss.getSheetByName('Rekap Dapur');
    if (!dapurSheet) throw new Error('Sheet Rekap Dapur tidak ditemukan.');
    dapurSheet.getRange(r, 12).setValue(isReady === true);
    var idOrder = parseInt(dapurSheet.getRange(r, 4).getValue(), 10) || 0;
    if (idOrder >= 2) {
      sinkronStatusBungkusKePesanan_(ss, dapurSheet, idOrder);
    }
    SpreadsheetApp.flush();
    sentuhRevisiData_();
    return { ok: true, row: r, siap: isReady === true, idOrder: idOrder };
  } finally {
    lock.releaseLock();
  }
}

function ubahStatusPesananWeb(rowNum, field, value, extraAmount) {
  var r = parseInt(rowNum, 10) || 0;
  if (r < 2) throw new Error('Baris pesanan tidak valid.');
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = bukaSpreadsheetPos_();
    var sh = ss.getSheetByName('Pesanan Harian');
    if (!sh) throw new Error('Sheet Pesanan Harian tidak ditemukan.');
    var hasColS = sh.getMaxColumns() >= 19;
    if (field === 'dibungkus') {
      var valBool = value === true;
      sh.getRange(r, 13).setValue(valBool);
      setSemuaItemDapur_(ss, r, valBool);
    } else if (field === 'statusBayar') {
      var allowed = [
        'Belum Bayar',
        'Bayar Sebagian (Cash)',
        'Bayar Sebagian (QRIS/TF)',
        'Bayar Sebagian',
        'Lunas Cash',
        'Lunas Transfer/QRIS',
        'Kasbon'
      ];
      var st = String(value || '').trim();
      if (allowed.indexOf(st) === -1) throw new Error('Status bayar tidak valid.');
      var tot = Number(sh.getRange(r, 12).getValue()) || 0;
      sh.getRange(r, 14).setValue(st);
      if (hasColS) {
        if (st.indexOf('Lunas') === 0) {
          sh.getRange(r, 19).setValue(tot);
        } else if (st === 'Belum Bayar' || st === 'Kasbon') {
          sh.getRange(r, 19).setValue(0);
        } else if (extraAmount !== undefined && extraAmount !== null) {
          var dpVal = Math.max(0, Math.min(tot, Math.round(Number(extraAmount) || 0)));
          sh.getRange(r, 19).setValue(dpVal);
        }
      }
    } else if (field === 'bayarSebagian') {
      if (!value || typeof value !== 'object') throw new Error('Data pembayaran sebagian tidak valid.');
      var totalHarga = Number(sh.getRange(r, 12).getValue()) || 0;
      var curSt = String(sh.getRange(r, 14).getValue() || '').trim();
      var curPaid = hasColS ? (Number(sh.getRange(r, 19).getValue()) || 0) : 0;
      if (curSt.indexOf('Lunas') === 0) curPaid = totalHarga;

      var mode = value.mode === 'add' ? 'add' : 'set';
      var metode = value.metode === 'QRIS/TF' ? 'QRIS/TF' : 'Cash';
      var amt = Math.max(0, Math.round(Number(value.jumlah) || 0));
      var newPaid = mode === 'add' ? (curPaid + amt) : amt;

      var nextStatus = 'Belum Bayar';
      var finalPaid = 0;
      if (newPaid <= 0) {
        nextStatus = 'Belum Bayar';
        finalPaid = 0;
      } else if (totalHarga > 0 && newPaid >= totalHarga) {
        nextStatus = metode === 'QRIS/TF' ? 'Lunas Transfer/QRIS' : 'Lunas Cash';
        finalPaid = totalHarga;
      } else {
        nextStatus = metode === 'QRIS/TF' ? 'Bayar Sebagian (QRIS/TF)' : 'Bayar Sebagian (Cash)';
        finalPaid = newPaid;
      }

      sh.getRange(r, 14).setValue(nextStatus);
      if (hasColS) sh.getRange(r, 19).setValue(finalPaid);
      SpreadsheetApp.flush();
      sentuhRevisiData_();
      return {
        ok: true,
        row: r,
        field: field,
        statusBayar: nextStatus,
        sudahBayar: finalPaid,
        sisaTagihan: Math.max(0, totalHarga - finalPaid)
      };
    } else {
      throw new Error('Kolom tidak didukung.');
    }
    SpreadsheetApp.flush();
    sentuhRevisiData_();
    return { ok: true, row: r, field: field };
  } finally {
    lock.releaseLock();
  }
}

function editPesananWeb(payload) {
  if (!payload || typeof payload !== 'object') throw new Error('Data edit pesanan tidak valid.');
  var rowNum = parseInt(payload.row, 10) || 0;
  if (rowNum < 2) throw new Error('Baris pesanan tidak valid.');

  var layanan = String(payload.layanan || '').trim() || 'Ambil Sendiri';
  var nama = formatNamaMeja_(layanan, payload.nama, payload.noMeja);
  var noWa = String(payload.noWa || '').replace(/[^0-9+]/g, '').trim();
  var alamat = layanan === 'Antar' ? String(payload.alamat || '').trim() : '';
  var catatan = String(payload.catatan || '').trim();
  var sumber = String(payload.sumber || '').trim() || 'WA Manual';
  var ownerToken = String(payload.ownerToken || '').trim();
  var rawItems = payload.items || [];

  if (!nama) throw new Error('Nama pembeli wajib diisi.');
  if (!rawItems || rawItems.length === 0) throw new Error('Minimal 1 menu wajib ada di pesanan.');

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = bukaSpreadsheetPos_();
    var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
    var todayIso = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    var menuMap = bacaMenuMap_(ss);
    var pesananSheet = ss.getSheetByName('Pesanan Harian');
    var dapurSheet = ss.getSheetByName('Rekap Dapur');
    if (!pesananSheet) throw new Error('Sheet Pesanan Harian tidak ditemukan.');

    var orderedItems = [];
    var detailParts = [];
    var subtotalHarga = 0;

    for (var i = 0; i < rawItems.length; i++) {
      var code = String(rawItems[i].kode || '').trim();
      var qty = parseFloat(String(rawItems[i].qty || '').replace(',', '.')) || 0;
      if (!code || qty <= 0) continue;
      qty = Math.round(qty * 100) / 100;
      var info = menuMap[code];
      if (!info || !info.nama) continue;
      var itemNote = sanitizeItemCatatan_(rawItems[i].catatan);

      orderedItems.push({
        kode: code,
        kategori: info.kategori,
        nama: info.nama,
        harga: info.harga,
        qty: qty,
        catatan: itemNote
      });
      detailParts.push(qty + 'x ' + info.nama + (itemNote ? (' [' + itemNote + ']') : ''));
      subtotalHarga += Math.round(qty * info.harga);
    }

    if (orderedItems.length === 0) throw new Error('Jumlah porsi minimal harus lebih dari 0.');

    var maxCols = pesananSheet.getMaxColumns();
    var hasColS = maxCols >= 19;
    var hasColU = maxCols >= 21;
    var orderIso = parseDateMatchKey_(pesananSheet.getRange(rowNum, 4).getValue(), tz).iso;
    var curSt = String(pesananSheet.getRange(rowNum, 14).getValue() || 'Belum Bayar').trim();
    var curPaid = hasColS ? (Number(pesananSheet.getRange(rowNum, 19).getValue()) || 0) : 0;
    var curDiskon = hasColU ? Math.max(0, Math.round(Number(pesananSheet.getRange(rowNum, 21).getValue()) || 0)) : 0;

    var finalDiskon = Math.min(subtotalHarga, curDiskon);
    if (payload.diskon !== undefined && payload.diskon !== null && String(payload.diskon).trim() !== '') {
      var reqDiskon = Math.max(0, Math.round(Number(payload.diskon) || 0));
      if (reqDiskon !== curDiskon) {
        requireOwnerToken_(ownerToken);
      }
      finalDiskon = Math.min(subtotalHarga, reqDiskon);
    }
    var totalHarga = Math.max(0, subtotalHarga - finalDiskon);

    var nextSt = payload.statusBayar ? String(payload.statusBayar).trim() : curSt;
    var nextPaid = payload.sudahBayar !== undefined ? (Number(payload.sudahBayar) || 0) : curPaid;

    if (nextSt.indexOf('Lunas') === 0) {
      nextPaid = totalHarga;
    } else if (nextSt.indexOf('Bayar Sebagian') === 0) {
      nextPaid = Math.max(0, Math.round(nextPaid));
      if (nextPaid <= 0) {
        nextSt = 'Belum Bayar';
        nextPaid = 0;
      } else if (nextPaid >= totalHarga) {
        nextSt = nextSt.indexOf('QRIS') !== -1 ? 'Lunas Transfer/QRIS' : 'Lunas Cash';
        nextPaid = totalHarga;
      }
    } else {
      nextPaid = 0;
    }

    pesananSheet.getRange(rowNum, 5, 1, 8).setValues([[
      sumber,
      nama,
      noWa ? ("'" + noWa) : '',
      detailParts.join(', '),
      catatan,
      layanan,
      alamat,
      totalHarga
    ]]);
    pesananSheet.getRange(rowNum, 14).setValue(nextSt);
    if (hasColS) pesananSheet.getRange(rowNum, 19).setValue(nextPaid);
    if (finalDiskon > 0) {
      ensureColDiskon_(pesananSheet);
      pesananSheet.getRange(rowNum, 21).setValue(finalDiskon);
    } else if (pesananSheet.getMaxColumns() >= 21) {
      pesananSheet.getRange(rowNum, 21).setValue('');
    }

    // Reconcile Rekap Dapur rows hanya jika order hari ini atau memang sudah ada di Rekap Dapur
    if (dapurSheet) {
      var dLast = dapurSheet.getLastRow();
      var existingRows = dLast >= 6 ? dapurSheet.getRange(6, 4, dLast - 5, 9).getValues() : [];
      var prevReadyByCode = {};
      var prevQtyByCode = {};
      var insertPos = -1;
      var keptRows = [];

      for (var d = 0; d < existingRows.length; d++) {
        var er = existingRows[d];
        var dNama = String(er[4] || '').trim();
        if (!dNama) continue;
        var dId = parseInt(er[0], 10) || 0;
        if (dId === rowNum) {
          if (insertPos === -1) insertPos = keptRows.length;
          var eCode = String(er[1] || '').trim();
          var eQty = Math.round((Number(er[3]) || 0) * 100) / 100;
          prevQtyByCode[eCode] = Math.round(((prevQtyByCode[eCode] || 0) + eQty) * 100) / 100;
          if (er[8] === true) prevReadyByCode[eCode] = true;
        } else {
          keptRows.push(er);
        }
      }

      if (insertPos !== -1 || !orderIso || orderIso === todayIso) {
        var newDapurRows = [];
        for (var n = 0; n < orderedItems.length; n++) {
          var o = orderedItems[n];
          var keepReady = prevReadyByCode[o.kode] === true && o.qty <= (prevQtyByCode[o.kode] || 0);
          newDapurRows.push([rowNum, o.kode, o.kategori, o.qty, o.nama, nama, gabungCatatanDapur_(o.catatan, catatan), layanan, keepReady]);
        }

        if (insertPos === -1) insertPos = keptRows.length;
        var combined = keptRows.slice(0, insertPos).concat(newDapurRows).concat(keptRows.slice(insertPos));
        var oldCount = dLast >= 6 ? (dLast - 5) : 0;
        var writeLen = Math.max(oldCount, combined.length);
        if (writeLen > 0) {
          if (5 + writeLen > dapurSheet.getMaxRows()) {
            dapurSheet.insertRowsAfter(dapurSheet.getMaxRows(), (5 + writeLen) - dapurSheet.getMaxRows());
          }
          while (combined.length < writeLen) {
            combined.push(['', '', '', '', '', '', '', '', false]);
          }
          dapurSheet.getRange(6, 4, combined.length, 9).setValues(combined);
        }
        sinkronStatusBungkusKePesanan_(ss, dapurSheet, rowNum);
      }
    }

    if (orderIso && orderIso < todayIso) {
      arsipkanHariIniInternal_(ss, orderIso);
    }
    SpreadsheetApp.flush();
    sentuhRevisiData_();
    return {
      ok: true,
      row: rowNum,
      nama: nama,
      detail: detailParts.join(', '),
      subtotalHarga: subtotalHarga,
      diskon: finalDiskon,
      totalHarga: totalHarga,
      statusBayar: nextSt,
      sudahBayar: nextPaid,
      sisaTagihan: Math.max(0, totalHarga - nextPaid)
    };
  } finally {
    lock.releaseLock();
  }
}

function hapusPesananWeb(ownerToken, rowNum) {
  requireOwnerToken_(ownerToken);
  var r = parseInt(rowNum, 10) || 0;
  if (r < 2) throw new Error('Baris pesanan tidak valid.');

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = bukaSpreadsheetPos_();
    var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
    var todayIso = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    var pesananSheet = ss.getSheetByName('Pesanan Harian');
    var dapurSheet = ss.getSheetByName('Rekap Dapur');
    if (!pesananSheet) throw new Error('Sheet Pesanan Harian tidak ditemukan.');

    var namaLama = String(pesananSheet.getRange(r, 6).getValue() || '').trim();
    if (!namaLama) throw new Error('Pesanan tidak ditemukan atau sudah terhapus.');
    var orderIso = parseDateMatchKey_(pesananSheet.getRange(r, 4).getValue(), tz).iso;

    // Kosongkan isi baris D..N, S & U tanpa deleteRow agar Sidebar Kiri & ID Order lain tetap utuh.
    pesananSheet.getRange(r, 4, 1, 11).setValues([['', '', '', '', '', '', '', '', '', false, '']]);
    if (pesananSheet.getMaxColumns() >= 19) {
      pesananSheet.getRange(r, 19).setValue('');
    }
    if (pesananSheet.getMaxColumns() >= 21) {
      pesananSheet.getRange(r, 21).setValue('');
    }

    var dapurRemoved = 0;
    if (dapurSheet) {
      var dLast = dapurSheet.getLastRow();
      if (dLast >= 6) {
        var existingRows = dapurSheet.getRange(6, 4, dLast - 5, 9).getValues();
        var keptRows = [];
        for (var d = 0; d < existingRows.length; d++) {
          var er = existingRows[d];
          var dNama = String(er[4] || '').trim();
          if (!dNama) continue;
          if ((parseInt(er[0], 10) || 0) === r) {
            dapurRemoved++;
          } else {
            keptRows.push(er);
          }
        }
        if (dapurRemoved > 0) {
          var oldCount = dLast - 5;
          while (keptRows.length < oldCount) {
            keptRows.push(['', '', '', '', '', '', '', '', false]);
          }
          dapurSheet.getRange(6, 4, keptRows.length, 9).setValues(keptRows);
        }
      }
    }

    if (orderIso && orderIso < todayIso) {
      arsipkanHariIniInternal_(ss, orderIso);
    }
    SpreadsheetApp.flush();
    sentuhRevisiData_();
    return { ok: true, row: r, nama: namaLama, dapurRemoved: dapurRemoved };
  } finally {
    lock.releaseLock();
  }
}

function simpanBankMenuItemWeb(ownerToken, item) {
  requireOwnerToken_(ownerToken);
  if (!item || typeof item !== 'object') throw new Error('Data menu tidak valid.');
  var kat = String(item.kategori || 'Menu Utama').trim();
  var nama = String(item.nama || '').trim();
  var harga = Number(item.harga) || 0;
  var bahanRes = sanitizeBahanHpp_(item.bahan);
  var hppRaw = String(item.hpp === undefined || item.hpp === null ? '' : item.hpp).trim();
  var hpp = bahanRes.items.length > 0 ? bahanRes.total : (hppRaw === '' ? '' : Math.max(0, Math.round(Number(hppRaw) || 0)));
  if (!nama) throw new Error('Nama menu wajib diisi.');
  if (harga < 0) throw new Error('Harga jual tidak boleh negatif.');

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = bukaSpreadsheetPos_();
    var bankSheet = ss.getSheetByName('Bank Menu');
    if (!bankSheet) throw new Error('Sheet Bank Menu tidak ditemukan.');
    var targetRow = parseInt(item.row, 10) || 0;
    var maxBankRow = 4 + MAX_MENU_SLOTS_;
    if (targetRow < 5 || targetRow > maxBankRow) {
      var names = bankSheet.getRange(5, 6, MAX_MENU_SLOTS_, 1).getValues();
      targetRow = 0;
      for (var i = 0; i < names.length; i++) {
        if (!String(names[i][0] || '').trim()) {
          targetRow = 5 + i;
          break;
        }
      }
      if (!targetRow) throw new Error('Semua ' + MAX_MENU_SLOTS_ + ' slot Bank Menu sudah penuh.');
    }
    bankSheet.getRange(targetRow, 5, 1, 4).setValues([[kat, nama, harga, hpp]]);
    if (bahanRes.items.length > 0) {
      ensureBankMenuBahanCols_(bankSheet);
      bankSheet.getRange(targetRow, 12, 1, 2).setValues([[bahanRes.summary, JSON.stringify(bahanRes.items)]]);
    } else if (bankSheet.getMaxColumns() >= 13) {
      bankSheet.getRange(targetRow, 12, 1, 2).setValues([['', '']]);
    }
    if (item.aktifkanHariIni === true) {
      var mhi = ss.getSheetByName('Menu Hari Ini');
      if (mhi) mhi.getRange(targetRow + 5, 5).setValue(true);
    }
    SpreadsheetApp.flush();
    sentuhRevisiData_();
    return { ok: true, row: targetRow, nama: nama, hpp: hpp, bahanCount: bahanRes.items.length };
  } finally {
    lock.releaseLock();
  }
}

function simpanBiayaLainWeb(ownerToken, nominal) {
  requireOwnerToken_(ownerToken);
  var val = Math.max(0, Number(nominal) || 0);
  var ss = bukaSpreadsheetPos_();
  var omz = ss.getSheetByName('Omzet');
  if (!omz) throw new Error('Sheet Omzet tidak ditemukan.');
  omz.getRange('G7').setValue(val);
  SpreadsheetApp.flush();
  sentuhRevisiData_();
  return { ok: true, biayaLain: val };
}

function jalankanAksiPosWeb(ownerToken, action) {
  var ss = bukaSpreadsheetPos_();
  if (action === 'bukaPO') {
    togglePO_(true, true);
    SpreadsheetApp.flush();
    sentuhRevisiData_();
    return { ok: true, pesan: 'PO hari ini sekarang BUKA.' };
  }
  if (action === 'tutupPO') {
    requireOwnerToken_(ownerToken);
    togglePO_(false, true);
    var hTutup = arsipkanHariIniInternal_(ss);
    SpreadsheetApp.flush();
    sentuhRevisiData_();
    return { ok: true, pesan: 'PO DITUTUP & diarsipkan (' + hTutup.totalTransaksi + ' order, Rp' + formatRibuan_(hTutup.totalOmzet) + ').' };
  }
  if (action === 'simpanArsip') {
    requireOwnerToken_(ownerToken);
    var hArsip = arsipkanHariIniInternal_(ss);
    SpreadsheetApp.flush();
    sentuhRevisiData_();
    return { ok: true, pesan: 'Arsip hari ini tersimpan (' + hArsip.totalTransaksi + ' order, ' + hArsip.totalPorsi + ' porsi, Rp' + formatRibuan_(hArsip.totalOmzet) + ').' };
  }
  if (action === 'resetDapur') {
    var dapurSheet = ss.getSheetByName('Rekap Dapur');
    if (dapurSheet) {
      var lastRow = dapurSheet.getLastRow();
      if (lastRow >= 6) {
        var count = lastRow - 5;
        var blank = [];
        for (var i = 0; i < count; i++) blank.push(['', '', '', '', '', '', '', '', false]);
        dapurSheet.getRange(6, 4, count, 9).setValues(blank);
      }
    }
    SpreadsheetApp.flush();
    sentuhRevisiData_();
    return { ok: true, pesan: 'Checklist Rekap Dapur sudah dikosongkan untuk hari baru.' };
  }
  throw new Error('Aksi tidak dikenali.');
}
