/*
 * Stateful in-browser mock backend for the Dago Téa POS Interactive Portfolio Demo.
 * Implements the full google.script.run RPC surface in memory so visitors can test
 * all 10 modules (role-based PIN security, order entry with per-menu notes, 2-way
 * kitchen sync, 40-item HPP calculator, and Hari Ini / Bulanan / Tanggal Tertentu
 * reporting) without connecting to any live Google Sheet.
 */
(function () {
  var params = new URLSearchParams(window.location.search);
  var startMode = params.get('mode') || 'owner';
  var startView = params.get('view') || 'dashboard';
  var startPeriod = params.get('period') || '';
  var openModal = params.get('open') || '';
  var hideBanner = params.get('banner') === '0';

  function pad2(n) { return String(n).padStart(2, '0'); }
  function toIso(d) { return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()); }
  function toDmy(iso) {
    var m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
    return m ? (m[3] + '/' + m[2] + '/' + m[1]) : iso;
  }
  function fmtRibuan(n) {
    return String(Math.round(Number(n) || 0)).replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  }
  function fmtK(n) {
    var k = Math.round(Number(n) || 0) / 1000;
    return (k % 1 === 0 ? k.toFixed(0) : k.toFixed(1).replace(/\.0$/, '')) + 'k';
  }

  var now = new Date();
  var todayIso = toIso(now);
  var thisMonthIso = todayIso.substring(0, 7);
  // Keep past demo dates inside the current month so Bulanan always demonstrates multi-day aggregation
  var dayOfMonth = now.getDate();
  var pastDay1 = dayOfMonth >= 3 ? (dayOfMonth - 2) : Math.max(1, dayOfMonth - 1);
  var pastDay2 = dayOfMonth >= 5 ? (dayOfMonth - 4) : 1;
  var pastIso1 = thisMonthIso + '-' + pad2(pastDay1);
  var pastIso2 = thisMonthIso + '-' + pad2(pastDay2);

  var CAT_ORDER = {
    'Menu Sarapan': 1,
    'Menu Utama': 2,
    'Lauk & Tambahan': 3,
    'Menu Sayuran': 4,
    'Paket Spesial': 5
  };
  var ALPHA_CATS = { 'Lauk & Tambahan': true, 'Menu Sayuran': true, 'Paket Spesial': true };

  function prioritasMenuUtama(nama) {
    var s = String(nama || '').toLowerCase();
    if (/\bnasi\b/.test(s)) return 4;
    if (/ayam/.test(s)) return 1;
    if (/ikan|lele|peda|tongkol|bawal|pindang|nila|gurame|kembung|patin|bandeng/.test(s)) return 2;
    return 3;
  }

  function splitDetailParts(detailStr) {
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
      } else cur += ch;
    }
    if (cur.trim()) parts.push(cur.trim());
    return parts;
  }

  function sanitizeNote(raw) {
    return String(raw || '').replace(/[\[\]\r\n]+/g, ' ').replace(/\s+/g, ' ').trim().substring(0, 120);
  }
  function gabungCatatan(itemNote, orderNote) {
    var a = sanitizeNote(itemNote);
    var b = String(orderNote || '').trim();
    if (a && b) return a + ' · ' + b;
    return a || b;
  }
  function formatNamaMeja(layanan, rawNama, rawMeja) {
    var clean = String(rawNama || '').trim();
    if (layanan === 'Makan di Tempat') {
      if (/^Meja\s*\d+/i.test(clean)) return clean;
      var m = String(rawMeja || '1').replace(/[^0-9]/g, '') || '1';
      return clean ? ('Meja ' + m + ' (' + clean + ')') : ('Meja ' + m);
    }
    return clean;
  }
  function hitungBayar(total, status, rawDp) {
    var tot = Math.max(0, Math.round(Number(total) || 0));
    var st = String(status || 'Belum Bayar').trim();
    if (st.indexOf('Lunas') === 0) return { status: st, sudahBayar: tot, sisaTagihan: 0, isPartial: false, isUnpaid: false };
    if (st.indexOf('Bayar Sebagian') === 0) {
      var dp = Math.max(0, Math.min(tot, Math.round(Number(rawDp) || 0)));
      var sisa = Math.max(0, tot - dp);
      return { status: st, sudahBayar: dp, sisaTagihan: sisa, isPartial: true, isUnpaid: sisa > 0 };
    }
    return { status: st, sudahBayar: 0, sisaTagihan: tot, isPartial: false, isUnpaid: tot > 0 };
  }
  function normalizePeriod(rawVal) {
    var s = String(rawVal || '').trim();
    if (/^\d{4}-\d{2}$/.test(s)) return { mode: 'month', key: s, monthIso: s, dateIso: todayIso };
    if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
      return { mode: s === todayIso ? 'today' : 'date', key: s, monthIso: s.substring(0, 7), dateIso: s };
    }
    return { mode: 'today', key: todayIso, monthIso: thisMonthIso, dateIso: todayIso };
  }
  function matchPeriod(isoDate, spec) {
    if (!isoDate || !spec) return false;
    if (spec.mode === 'month') return isoDate.indexOf(spec.key) === 0;
    return isoDate === spec.key;
  }
  function buildWaUrl(wa, nama, detail, layanan, alamat, total, status, sudahBayar, sisa, diskon) {
    var digits = String(wa || '').replace(/[^0-9]/g, '');
    if (!digits) return '';
    var norm = digits.replace(/^(0|62)?/, '62');
    var discNote = diskon > 0 ? (' (termasuk diskon Rp' + fmtRibuan(diskon) + ')') : '';
    var msg = 'Halo ' + nama + ', pesanan Dago Téa (' + detail + ') total Rp' + fmtRibuan(total) + discNote +
      (status.indexOf('Lunas') === 0 ? ' (LUNAS)' : (' · Sisa Rp' + fmtRibuan(sisa))) + '. Terima kasih!';
    return 'https://wa.me/' + norm + '?text=' + encodeURIComponent(msg);
  }

  function createInitialDb() {
    var menus = [
      { kode: 'M01', kategori: 'Menu Sarapan', nama: 'Lontong Sayur', harga: 11000, hpp: 5761, aktif: true, kuota: 25, bahan: [
        { nama: 'Beras Lontong', biaya: 2000 }, { nama: 'Santan', biaya: 800 }, { nama: 'Telur Lontong', biaya: 1544 },
        { nama: 'Labu Siam', biaya: 600 }, { nama: 'Bawang Merah', biaya: 450 }, { nama: 'Gula Putih', biaya: 200 }, { nama: 'Garam & Gas', biaya: 167 }
      ] },
      { kode: 'M02', kategori: 'Menu Sarapan', nama: 'Kupat Tahu', harga: 10000, hpp: 5200, aktif: true, kuota: 15, bahan: [] },
      { kode: 'M03', kategori: 'Menu Sarapan', nama: 'Serabi Oncom Banjur', harga: 6000, hpp: 2900, aktif: true, kuota: 20, bahan: [] },
      { kode: 'M04', kategori: 'Menu Utama', nama: 'Ayam Bakar', harga: 13500, hpp: 6946, aktif: true, kuota: 25, bahan: [
        { nama: 'Ayam Broiler', biaya: 5250 }, { nama: 'Bawang Putih', biaya: 400 }, { nama: 'Kunyit', biaya: 100 },
        { nama: 'Garam', biaya: 63 }, { nama: 'Minyak Goreng', biaya: 250 }, { nama: 'Air', biaya: 333 },
        { nama: 'Gas', biaya: 400 }, { nama: 'Serundeng', biaya: 150 }
      ] },
      { kode: 'M05', kategori: 'Menu Utama', nama: 'Ayam Goreng Gurih', harga: 13500, hpp: 7071, aktif: true, kuota: 20, bahan: [
        { nama: 'Ayam Broiler', biaya: 5250 }, { nama: 'Bawang Putih', biaya: 400 }, { nama: 'Laja/Laos', biaya: 125 },
        { nama: 'Kunyit', biaya: 100 }, { nama: 'Garam', biaya: 63 }, { nama: 'Royco', biaya: 250 },
        { nama: 'Minyak Goreng', biaya: 250 }, { nama: 'Air', biaya: 333 }, { nama: 'Gas', biaya: 150 }, { nama: 'Serundeng', biaya: 150 }
      ] },
      { kode: 'M06', kategori: 'Menu Utama', nama: 'Pindang Ikan Mas Duri Lunak', harga: 14000, hpp: 8110, aktif: true, kuota: 15, bahan: [] },
      { kode: 'M07', kategori: 'Menu Utama', nama: 'Tumis Peda Cabe Ijo', harga: 12000, hpp: 6098, aktif: true, kuota: 12, bahan: [] },
      { kode: 'M08', kategori: 'Menu Utama', nama: 'Gepuk Serundeng', harga: 16000, hpp: 9899, aktif: true, kuota: 10, bahan: [] },
      { kode: 'M09', kategori: 'Menu Utama', nama: 'Bihun Cabe Hijau', harga: 10000, hpp: 4500, aktif: true, kuota: 10, bahan: [] },
      { kode: 'M10', kategori: 'Menu Utama', nama: 'Nasi Putih', harga: 5000, hpp: 2000, aktif: true, kuota: '', bahan: [] },
      { kode: 'M11', kategori: 'Lauk & Tambahan', nama: 'Gorengan Udang', harga: 5000, hpp: 2600, aktif: true, kuota: 20, bahan: [] },
      { kode: 'M12', kategori: 'Lauk & Tambahan', nama: 'Perkedel Kentang', harga: 3500, hpp: 1750, aktif: true, kuota: 20, bahan: [] },
      { kode: 'M13', kategori: 'Lauk & Tambahan', nama: 'Tempe Bacem', harga: 3000, hpp: 1450, aktif: true, kuota: 25, bahan: [] },
      { kode: 'M14', kategori: 'Menu Sayuran', nama: 'Sayur Asem', harga: 7000, hpp: 3200, aktif: true, kuota: 15, bahan: [] },
      { kode: 'M15', kategori: 'Menu Sayuran', nama: 'Tumis Capcay', harga: 10000, hpp: 4800, aktif: true, kuota: 15, bahan: [] },
      { kode: 'M16', kategori: 'Paket Spesial', nama: 'Paket Nasi Timbel Komplit', harga: 22000, hpp: 12500, aktif: true, kuota: 12, bahan: [] },
      { kode: 'M17', kategori: 'Menu Sayuran', nama: 'Balado Terong', harga: 8000, hpp: 3600, aktif: false, kuota: '', bahan: [] }
    ];

    var bankSlots = [];
    for (var i = 0; i < 100; i++) {
      var code = 'M' + (i + 1 < 10 ? '0' : '') + (i + 1);
      var src = menus[i];
      bankSlots.push(src ? {
        row: 5 + i,
        mhiRow: 10 + i,
        kode: src.kode,
        kategori: src.kategori,
        nama: src.nama,
        harga: src.harga,
        hpp: src.hpp,
        aktif: src.aktif,
        kuota: src.kuota,
        bahan: src.bahan.map(function (b) { return { nama: b.nama, biaya: b.biaya }; })
      } : {
        row: 5 + i,
        mhiRow: 10 + i,
        kode: code,
        kategori: '',
        nama: '',
        harga: '',
        hpp: '',
        aktif: false,
        kuota: '',
        bahan: []
      });
    }

    var orders = [
      {
        row: 2, isoDate: todayIso, jam: '07:25', sumber: 'WA Manual', nama: 'Bu Sari', wa: '081200001001',
        detail: '2x Ayam Bakar [Paha + Dada, sambal pisah], 1x Lontong Sayur [Tidak pedas]',
        catatan: 'Bungkus terpisah', layanan: 'Ambil Sendiri', alamat: '',
        diskon: 0, total: 38000, sudahBayar: 0, dibungkus: false, statusBayar: 'Belum Bayar'
      },
      {
        row: 3, isoDate: todayIso, jam: '07:40', sumber: 'WA Manual', nama: 'Pak Budi', wa: '081200001002',
        detail: '1x Pindang Ikan Mas Duri Lunak, 2x Nasi Putih, 1x Sayur Asem',
        catatan: 'Kuah sayur asem dipisah', layanan: 'Antar', alamat: 'Jl. Contoh Asri No. 4',
        diskon: 0, total: 31000, sudahBayar: 31000, dibungkus: true, statusBayar: 'Lunas Transfer/QRIS'
      },
      {
        row: 4, isoDate: todayIso, jam: '08:05', sumber: 'Datang Langsung', nama: 'Meja 2', wa: '',
        detail: '1x Lontong Sayur, 1x Kupat Tahu, 2x Perkedel Kentang',
        catatan: '', layanan: 'Makan di Tempat', alamat: '',
        diskon: 0, total: 28000, sudahBayar: 28000, dibungkus: true, statusBayar: 'Lunas Cash'
      },
      {
        row: 5, isoDate: todayIso, jam: '08:18', sumber: 'WA Manual', nama: 'Teh Rina', wa: '081200001003',
        detail: '2x Paket Nasi Timbel Komplit [Sambal ekstra], 1.5x Bihun Cabe Hijau',
        catatan: 'Diambil jam 11.30', layanan: 'Ambil Sendiri', alamat: '',
        diskon: 4000, total: 55000, sudahBayar: 25000, dibungkus: false, statusBayar: 'Bayar Sebagian (QRIS/TF)'
      },
      {
        row: 6, isoDate: todayIso, jam: '08:42', sumber: 'Datang Langsung', nama: 'Meja 1 (Pak Hendra)', wa: '081200001004',
        detail: '1x Gepuk Serundeng, 1x Tumis Capcay, 1x Nasi Putih',
        catatan: '', layanan: 'Makan di Tempat', alamat: '',
        diskon: 0, total: 31000, sudahBayar: 31000, dibungkus: true, statusBayar: 'Lunas Cash'
      },
      {
        row: 7, isoDate: pastIso1, jam: '09:10', sumber: 'WA Manual', nama: 'Bu Dewi', wa: '081200001005',
        detail: '3x Ayam Bakar [Sambal pisah], 2x Tumis Peda Cabe Ijo, 3x Nasi Putih',
        catatan: 'Pesanan rapat pagi', layanan: 'Antar', alamat: 'Jl. Contoh Raya No. 22',
        diskon: 5000, total: 74500, sudahBayar: 74500, dibungkus: true, statusBayar: 'Lunas Transfer/QRIS'
      },
      {
        row: 8, isoDate: pastIso1, jam: '10:05', sumber: 'Datang Langsung', nama: 'Meja 3', wa: '',
        detail: '2x Lontong Sayur, 2x Gorengan Udang, 2x Tempe Bacem',
        catatan: '', layanan: 'Makan di Tempat', alamat: '',
        diskon: 0, total: 38000, sudahBayar: 0, dibungkus: true, statusBayar: 'Kasbon'
      },
      {
        row: 9, isoDate: pastIso2, jam: '08:30', sumber: 'WA Manual', nama: 'Mas Fajar', wa: '081200001006',
        detail: '4x Ayam Goreng Gurih, 2x Sayur Asem, 4x Nasi Putih',
        catatan: '', layanan: 'Ambil Sendiri', alamat: '',
        diskon: 2000, total: 86000, sudahBayar: 86000, dibungkus: true, statusBayar: 'Lunas Cash'
      }
    ];

    var dapur = [
      { row: 6, idOrder: 2, kode: 'M04', kategori: 'Menu Utama', qty: 2, nama: 'Ayam Bakar', pembeli: 'Bu Sari', catatan: 'Paha + Dada, sambal pisah · Bungkus terpisah', layanan: 'Ambil Sendiri', siap: false },
      { row: 7, idOrder: 2, kode: 'M01', kategori: 'Menu Sarapan', qty: 1, nama: 'Lontong Sayur', pembeli: 'Bu Sari', catatan: 'Tidak pedas · Bungkus terpisah', layanan: 'Ambil Sendiri', siap: true },
      { row: 8, idOrder: 3, kode: 'M06', kategori: 'Menu Utama', qty: 1, nama: 'Pindang Ikan Mas Duri Lunak', pembeli: 'Pak Budi', catatan: 'Kuah sayur asem dipisah', layanan: 'Antar', siap: true },
      { row: 9, idOrder: 3, kode: 'M10', kategori: 'Menu Utama', qty: 2, nama: 'Nasi Putih', pembeli: 'Pak Budi', catatan: 'Kuah sayur asem dipisah', layanan: 'Antar', siap: true },
      { row: 10, idOrder: 3, kode: 'M14', kategori: 'Menu Sayuran', qty: 1, nama: 'Sayur Asem', pembeli: 'Pak Budi', catatan: 'Kuah sayur asem dipisah', layanan: 'Antar', siap: true },
      { row: 11, idOrder: 4, kode: 'M01', kategori: 'Menu Sarapan', qty: 1, nama: 'Lontong Sayur', pembeli: 'Meja 2', catatan: '', layanan: 'Makan di Tempat', siap: true },
      { row: 12, idOrder: 4, kode: 'M02', kategori: 'Menu Sarapan', qty: 1, nama: 'Kupat Tahu', pembeli: 'Meja 2', catatan: '', layanan: 'Makan di Tempat', siap: true },
      { row: 13, idOrder: 4, kode: 'M12', kategori: 'Lauk & Tambahan', qty: 2, nama: 'Perkedel Kentang', pembeli: 'Meja 2', catatan: '', layanan: 'Makan di Tempat', siap: true },
      { row: 14, idOrder: 5, kode: 'M16', kategori: 'Paket Spesial', qty: 2, nama: 'Paket Nasi Timbel Komplit', pembeli: 'Teh Rina', catatan: 'Sambal ekstra · Diambil jam 11.30', layanan: 'Ambil Sendiri', siap: false },
      { row: 15, idOrder: 5, kode: 'M09', kategori: 'Menu Utama', qty: 1.5, nama: 'Bihun Cabe Hijau', pembeli: 'Teh Rina', catatan: 'Diambil jam 11.30', layanan: 'Ambil Sendiri', siap: false },
      { row: 16, idOrder: 6, kode: 'M08', kategori: 'Menu Utama', qty: 1, nama: 'Gepuk Serundeng', pembeli: 'Meja 1 (Pak Hendra)', catatan: '', layanan: 'Makan di Tempat', siap: true },
      { row: 17, idOrder: 6, kode: 'M15', kategori: 'Menu Sayuran', qty: 1, nama: 'Tumis Capcay', pembeli: 'Meja 1 (Pak Hendra)', catatan: '', layanan: 'Makan di Tempat', siap: true },
      { row: 18, idOrder: 6, kode: 'M10', kategori: 'Menu Utama', qty: 1, nama: 'Nasi Putih', pembeli: 'Meja 1 (Pak Hendra)', catatan: '', layanan: 'Makan di Tempat', siap: true }
    ];

    var arsip = [
      {
        row: 4, iso: pastIso1, tanggal: toDmy(pastIso1),
        sarapan: 'Lontong Sayur (2)', utama: 'Ayam Bakar (3), Tumis Peda Cabe Ijo (2), Nasi Putih (3)',
        lauk: 'Gorengan Udang (2), Tempe Bacem (2)', sayuran: '(0 terjual)', paket: '(0 terjual)',
        totalOrder: 2, totalPorsi: 14, totalOmzet: 112500, status: 'Tersimpan 17:45'
      },
      {
        row: 5, iso: pastIso2, tanggal: toDmy(pastIso2),
        sarapan: '(0 terjual)', utama: 'Ayam Goreng Gurih (4), Nasi Putih (4)',
        lauk: '(0 terjual)', sayuran: 'Sayur Asem (2)', paket: '(0 terjual)',
        totalOrder: 1, totalPorsi: 10, totalOmzet: 86000, status: 'Tersimpan 17:30'
      }
    ];

    return {
      pin: '123456',
      pinFails: 0,
      validTokens: { 'demo-owner-tok': true },
      statusPO: 'BUKA',
      biayaLain: 15000,
      nextOrderRow: 10,
      nextDapurRow: 19,
      bankSlots: bankSlots,
      orders: orders,
      dapur: dapur,
      arsip: arsip,
      panduan: [
        { langkah: '1. Atur Menu Hari Ini', penjelasan: 'Centang menu yang dimasak hari ini, atur kuota bila perlu, lalu klik Simpan Perubahan di bagian paling bawah.' },
        { langkah: '2. Catat Pesanan (Kasir / WA / Meja)', penjelasan: 'Input porsi (bisa pecahan 0.5), tambahkan catatan khusus di tiap menu, pilih Meja 1/2/3 untuk Makan di Tempat, dan simpan.' },
        { langkah: '3. Pantau Checklist Dapur', penjelasan: 'Tandai item Siap di Rekap Dapur. Jika semua item milik 1 pembeli siap, status Sudah Dibungkus otomatis tercentang.' },
        { langkah: '4. Laporan Harian, Bulanan, & HPP Pemilik', penjelasan: 'Buka Mode Pemilik dengan PIN 123456 untuk mengakses Bank Menu (kalkulator HPP maks 40 bahan), Omzet, dan filter periode Hari Ini / Bulanan / Tanggal Tertentu.' }
      ]
    };
  }

  var db = createInitialDb();

  function isValidToken(tok) { return !!(tok && db.validTokens[String(tok).trim()]); }
  function requireOwner(tok) {
    if (!isValidToken(tok)) throw new Error('Akses khusus Pemilik. Masukkan PIN Pemilik terlebih dahulu.');
  }

  function generateBroadcastText() {
    var cats = ['Menu Sarapan', 'Menu Utama', 'Lauk & Tambahan', 'Menu Sayuran', 'Paket Spesial'];
    var grouped = {};
    for (var c = 0; c < cats.length; c++) grouped[cats[c]] = [];
    for (var i = 0; i < db.bankSlots.length; i++) {
      var m = db.bankSlots[i];
      if (m.aktif && m.nama && grouped[m.kategori]) grouped[m.kategori].push(m);
    }
    grouped['Menu Utama'].sort(function (a, b) {
      return prioritasMenuUtama(a.nama) - prioritasMenuUtama(b.nama);
    });
    var out = ['*MENU DAGO TÉA HARI INI*', ''];
    for (var g = 0; g < cats.length; g++) {
      var list = grouped[cats[g]];
      if (!list.length) continue;
      out.push('*' + cats[g] + '*');
      for (var j = 0; j < list.length; j++) {
        out.push('- ' + list[j].nama + ' (' + fmtK(list[j].harga) + ')');
      }
      out.push('');
    }
    return out.join('\n').trim();
  }

  function syncBungkusFromDapur(idOrder) {
    var items = db.dapur.filter(function (d) { return d.idOrder === idOrder; });
    if (!items.length) return;
    var allReady = items.every(function (d) { return d.siap === true; });
    var ord = db.orders.find(function (o) { return o.row === idOrder; });
    if (ord) ord.dibungkus = allReady;
  }

  function upsertArsipForDate(targetIso) {
    var byCode = {};
    var codeByName = {};
    var menuByCode = {};
    for (var m = 0; m < db.bankSlots.length; m++) {
      var sl = db.bankSlots[m];
      if (sl.nama) {
        codeByName[sl.nama.toLowerCase()] = sl.kode;
        menuByCode[sl.kode] = sl;
      }
    }
    var targetOrders = db.orders.filter(function (o) { return o.isoDate === targetIso; });
    var totalOrder = targetOrders.length;
    var totalOmzet = 0;
    var totalPorsi = 0;
    for (var i = 0; i < targetOrders.length; i++) {
      totalOmzet += targetOrders[i].total;
      var parts = splitDetailParts(targetOrders[i].detail);
      for (var p = 0; p < parts.length; p++) {
        var mt = parts[p].match(/^(\d+(?:[.,]\d+)?)\s*x\s+(.+?)(?:\s*\[[^\]]*\])?$/i);
        if (!mt) continue;
        var q = Math.round((parseFloat(mt[1].replace(',', '.')) || 0) * 100) / 100;
        var code = codeByName[mt[2].trim().toLowerCase()];
        if (code && q > 0) {
          byCode[code] = Math.round(((byCode[code] || 0) + q) * 100) / 100;
          totalPorsi = Math.round((totalPorsi + q) * 100) / 100;
        }
      }
    }
    var buckets = { 'Menu Sarapan': [], 'Menu Utama': [], 'Lauk & Tambahan': [], 'Menu Sayuran': [], 'Paket Spesial': [] };
    Object.keys(byCode).forEach(function (code) {
      var info = menuByCode[code];
      if (info && buckets[info.kategori]) buckets[info.kategori].push(info.nama + ' (' + byCode[code] + ')');
    });
    var nowD = new Date();
    var entry = {
      row: db.arsip.length + 4,
      iso: targetIso,
      tanggal: toDmy(targetIso),
      sarapan: buckets['Menu Sarapan'].join(', ') || '(0 terjual)',
      utama: buckets['Menu Utama'].join(', ') || '(0 terjual)',
      lauk: buckets['Lauk & Tambahan'].join(', ') || '(0 terjual)',
      sayuran: buckets['Menu Sayuran'].join(', ') || '(0 terjual)',
      paket: buckets['Paket Spesial'].join(', ') || '(0 terjual)',
      totalOrder: totalOrder,
      totalPorsi: totalPorsi,
      totalOmzet: totalOmzet,
      status: 'Tersimpan ' + pad2(nowD.getHours()) + ':' + pad2(nowD.getMinutes())
    };
    var idx = db.arsip.findIndex(function (a) { return a.iso === targetIso; });
    if (idx >= 0) db.arsip[idx] = entry;
    else db.arsip.unshift(entry);
    db.arsip.sort(function (a, b) { return a.iso < b.iso ? 1 : -1; });
    return { totalTransaksi: totalOrder, totalPorsi: totalPorsi, totalOmzet: totalOmzet };
  }

  function buildSnapshot(ownerToken, targetPeriodOrOpts) {
    var isOwner = isValidToken(ownerToken);
    var isObj = targetPeriodOrOpts && typeof targetPeriodOrOpts === 'object';
    var pesananPer = normalizePeriod(isObj ? targetPeriodOrOpts.pesanan : '');
    var rekapPer = normalizePeriod(isObj ? targetPeriodOrOpts.rekap : '');
    var omzetPer = normalizePeriod(isObj ? targetPeriodOrOpts.omzet : targetPeriodOrOpts);
    var curNow = new Date();
    var jamSync = pad2(curNow.getHours()) + ':' + pad2(curNow.getMinutes()) + ':' + pad2(curNow.getSeconds());

    var hppByCode = {};
    var hppByName = {};
    var codeByName = {};
    for (var b = 0; b < db.bankSlots.length; b++) {
      var sl = db.bankSlots[b];
      if (sl.nama) {
        codeByName[sl.nama.toLowerCase()] = sl.kode;
        if (sl.hpp !== '') {
          hppByCode[sl.kode] = Number(sl.hpp) || 0;
          hppByName[sl.nama.toLowerCase()] = Number(sl.hpp) || 0;
        }
      }
    }

    var orderDateById = {};
    var orderTodayCount = 0, omzetToday = 0, diskonToday = 0, lunasToday = 0, lunasCashToday = 0, lunasQrisToday = 0, belumToday = 0, kasbonToday = 0;
    var orgBelumBungkusToday = 0, belumLunasAll = 0, piutangAllRp = 0;
    var omzTrans = 0, omzTotal = 0, omzCash = 0, omzQris = 0, omzBelum = 0, omzDiskon = 0;
    var perluDitagih = [];
    var pesananAll = [];

    for (var p = 0; p < db.orders.length; p++) {
      var o = db.orders[p];
      orderDateById[o.row] = o.isoDate;
      var isToday = o.isoDate === todayIso;
      var isOmz = matchPeriod(o.isoDate, omzetPer);
      var bi = hitungBayar(o.total, o.statusBayar, o.sudahBayar);
      var waUrl = buildWaUrl(o.wa, o.nama, o.detail, o.layanan, o.alamat, o.total, o.statusBayar, bi.sudahBayar, bi.sisaTagihan, o.diskon);

      if (isToday) {
        orderTodayCount++;
        omzetToday += o.total;
        diskonToday += o.diskon;
        if (!o.dibungkus) orgBelumBungkusToday++;
        if (o.statusBayar === 'Lunas Cash') { lunasToday += o.total; lunasCashToday += o.total; }
        else if (o.statusBayar === 'Lunas Transfer/QRIS') { lunasToday += o.total; lunasQrisToday += o.total; }
        else if (o.statusBayar === 'Bayar Sebagian (QRIS/TF)') { lunasToday += bi.sudahBayar; lunasQrisToday += bi.sudahBayar; belumToday += bi.sisaTagihan; }
        else if (o.statusBayar.indexOf('Bayar Sebagian') === 0) { lunasToday += bi.sudahBayar; lunasCashToday += bi.sudahBayar; belumToday += bi.sisaTagihan; }
        else if (o.statusBayar === 'Kasbon') kasbonToday += bi.sisaTagihan;
        else belumToday += bi.sisaTagihan;
      }
      if (isOmz) {
        omzTrans++;
        omzTotal += o.total;
        omzDiskon += o.diskon;
        if (o.statusBayar === 'Lunas Cash') omzCash += o.total;
        else if (o.statusBayar === 'Lunas Transfer/QRIS') omzQris += o.total;
        else if (o.statusBayar === 'Bayar Sebagian (QRIS/TF)') { omzQris += bi.sudahBayar; omzBelum += bi.sisaTagihan; }
        else if (o.statusBayar.indexOf('Bayar Sebagian') === 0) { omzCash += bi.sudahBayar; omzBelum += bi.sisaTagihan; }
        else omzBelum += bi.sisaTagihan;
      }
      if (bi.isUnpaid) {
        belumLunasAll++;
        piutangAllRp += bi.sisaTagihan;
        perluDitagih.push({
          row: o.row, tglStr: toDmy(o.isoDate) + ' ' + o.jam, nama: o.nama, wa: o.wa, detail: o.detail,
          catatan: o.catatan, total: o.total, diskon: o.diskon, sudahBayar: bi.sudahBayar,
          sisaTagihan: bi.sisaTagihan, statusBayar: o.statusBayar, waUrl: waUrl
        });
      }
      pesananAll.push({
        row: o.row, tsMs: (new Date(o.isoDate + 'T' + (o.jam || '08:00') + ':00').getTime()) || o.row,
        isoDate: o.isoDate, tglStr: toDmy(o.isoDate), jam: o.jam, isToday: isToday,
        sumber: o.sumber, nama: o.nama, wa: o.wa, detail: o.detail, catatan: o.catatan,
        layanan: o.layanan, alamat: o.alamat, subtotal: o.total + o.diskon, diskon: o.diskon,
        total: o.total, sudahBayar: bi.sudahBayar, sisaTagihan: bi.sisaTagihan, isPartial: bi.isPartial,
        dibungkus: o.dibungkus, statusBayar: o.statusBayar, waUrl: waUrl
      });
    }
    pesananAll.sort(function (a, b) { return b.tsMs !== a.tsMs ? (b.tsMs - a.tsMs) : (b.row - a.row); });

    // Rekap Dapur (today) + Rekap Masakan (period) + HPP
    var dapurItems = [];
    var dapurTotalPorsi = 0, dapurSiap = 0, dapurBelum = 0;
    var pesanByCodeToday = {}, pesanByCodeRekap = {}, siapByCodeRekap = {}, dapurOrderIds = {};
    var hppToday = 0, hppFilter = 0;

    for (var d = 0; d < db.dapur.length; d++) {
      var dr = db.dapur[d];
      dapurOrderIds[dr.idOrder] = true;
      var oIso = orderDateById[dr.idOrder] || '';
      var isOrdToday = oIso === todayIso;
      var isOrdRekap = matchPeriod(oIso, rekapPer);
      var isOrdOmz = matchPeriod(oIso, omzetPer);
      var unitH = hppByCode[dr.kode] || 0;
      if (isOrdToday) hppToday += dr.qty * unitH;
      if (isOrdOmz) hppFilter += dr.qty * unitH;
      if (isOrdRekap && dr.kode) {
        pesanByCodeRekap[dr.kode] = Math.round(((pesanByCodeRekap[dr.kode] || 0) + dr.qty) * 100) / 100;
        if (dr.siap) siapByCodeRekap[dr.kode] = Math.round(((siapByCodeRekap[dr.kode] || 0) + dr.qty) * 100) / 100;
      }
      if (!isOrdToday) continue;
      dapurTotalPorsi = Math.round((dapurTotalPorsi + dr.qty) * 100) / 100;
      if (dr.siap) dapurSiap++; else dapurBelum++;
      pesanByCodeToday[dr.kode] = Math.round(((pesanByCodeToday[dr.kode] || 0) + dr.qty) * 100) / 100;
      dapurItems.push(Object.assign({}, dr));
    }

    for (var hf = 0; hf < pesananAll.length; hf++) {
      var po = pesananAll[hf];
      if (dapurOrderIds[po.row] || !po.detail) continue;
      var mToday = po.isoDate === todayIso;
      var mOmz = matchPeriod(po.isoDate, omzetPer);
      var mRkp = matchPeriod(po.isoDate, rekapPer);
      if (!mToday && !mOmz && !mRkp) continue;
      var parts = splitDetailParts(po.detail);
      for (var hp = 0; hp < parts.length; hp++) {
        var mt = parts[hp].match(/^(\d+(?:[.,]\d+)?)\s*x\s+(.+?)(?:\s*\[[^\]]*\])?$/i);
        if (!mt) continue;
        var hq = Math.round((parseFloat(mt[1].replace(',', '.')) || 0) * 100) / 100;
        var nmLow = mt[2].trim().toLowerCase();
        var hu = hppByName[nmLow] || 0;
        if (hq > 0 && hu > 0) {
          if (mToday) hppToday += hq * hu;
          if (mOmz) hppFilter += hq * hu;
        }
        if (mRkp && hq > 0) {
          var fc = codeByName[nmLow];
          if (fc) {
            pesanByCodeRekap[fc] = Math.round(((pesanByCodeRekap[fc] || 0) + hq) * 100) / 100;
            if (po.dibungkus) siapByCodeRekap[fc] = Math.round(((siapByCodeRekap[fc] || 0) + hq) * 100) / 100;
          }
        }
      }
    }

    // Menu Hari Ini, Input Menus, Bank Menu, Rekap Masakan
    var menuItems = [], inputMenus = [], bankItems = [], rekapMasakanItems = [];
    var menuAktifCount = 0, stokHabisCount = 0, stokTipisCount = 0;
    var totalReg = 0, hppFilled = 0, sumMargin = 0, marginCount = 0;
    var rmTotalPorsi = 0, rmBelumSiap = 0, rmSelesai = 0, rmOrdered = 0;
    var katTotals = { 'Menu Sarapan': 0, 'Menu Utama': 0, 'Lauk & Tambahan': 0, 'Menu Sayuran': 0, 'Paket Spesial': 0 };
    var topCandidates = [];

    for (var i = 0; i < db.bankSlots.length; i++) {
      var s = db.bankSlots[i];
      var terpesanToday = pesanByCodeToday[s.kode] || 0;
      var sisaStok = '';
      var statusStok = '';
      if (s.nama && s.aktif && s.kuota !== '') {
        sisaStok = Math.max(0, Math.round((Number(s.kuota) - terpesanToday) * 100) / 100);
        statusStok = sisaStok <= 0 ? 'HABIS' : (sisaStok <= 3 ? 'Hampir Habis' : 'Tersedia');
      } else if (s.nama && s.aktif) {
        statusStok = 'Tersedia';
      }

      if (s.nama) {
        totalReg++;
        if (s.aktif) menuAktifCount++;
        if (statusStok === 'HABIS') stokHabisCount++;
        if (statusStok === 'Hampir Habis') stokTipisCount++;
        menuItems.push({
          row: s.mhiRow, kode: s.kode, aktif: s.aktif, kategori: s.kategori, nama: s.nama,
          harga: s.harga, kuota: s.kuota, terpesan: terpesanToday, sisaStok: sisaStok, statusStok: statusStok
        });
        if (s.aktif) {
          inputMenus.push({
            kode: s.kode, kategori: s.kategori, nama: s.nama, harga: s.harga, sisaStok: sisaStok,
            statusStok: statusStok, catPrio: CAT_ORDER[s.kategori] || 6,
            subPrio: s.kategori === 'Menu Utama' ? prioritasMenuUtama(s.nama) : 0, idx: i
          });
        }
        if (terpesanToday > 0) {
          if (katTotals.hasOwnProperty(s.kategori)) katTotals[s.kategori] = Math.round((katTotals[s.kategori] + terpesanToday) * 100) / 100;
          topCandidates.push({ nama: s.nama, porsi: terpesanToday });
        }
        var tp = pesanByCodeRekap[s.kode] || 0;
        var sq = siapByCodeRekap[s.kode] || 0;
        var blm = Math.round(Math.max(0, tp - sq) * 100) / 100;
        rmTotalPorsi = Math.round((rmTotalPorsi + tp) * 100) / 100;
        rmBelumSiap = Math.round((rmBelumSiap + blm) * 100) / 100;
        if (tp > 0) { rmOrdered++; if (blm === 0) rmSelesai++; }
        rekapMasakanItems.push({
          kode: s.kode, kategori: s.kategori, nama: s.nama, totalPesan: tp,
          sudahSiap: sq, belumSiap: blm, status: tp === 0 ? '-' : (blm === 0 ? 'SELESAI' : ('Sisa ' + blm))
        });
      }

      if (isOwner) {
        var bLaba = (s.nama && s.hpp !== '') ? (s.harga - s.hpp) : '';
        var bMarg = (s.nama && s.hpp !== '' && s.harga > 0) ? (bLaba / s.harga) : '';
        if (s.nama && s.hpp !== '' && s.hpp > 0) hppFilled++;
        if (bMarg !== '') { sumMargin += bMarg; marginCount++; }
        bankItems.push({
          row: s.row, kode: s.kode, kategori: s.kategori, nama: s.nama, harga: s.harga,
          hpp: s.hpp, laba: bLaba, margin: bMarg, statusHariIni: s.aktif ? 'AKTIF' : '',
          bahan: s.bahan.map(function (x) { return { nama: x.nama, biaya: x.biaya }; }),
          bahanCount: s.bahan.length
        });
      }
    }

    inputMenus.sort(function (a, b) {
      if (a.catPrio !== b.catPrio) return a.catPrio - b.catPrio;
      if (a.subPrio !== b.subPrio) return a.subPrio - b.subPrio;
      if (ALPHA_CATS[a.kategori] && a.kategori === b.kategori) {
        var cmp = a.nama.toLowerCase().localeCompare(b.nama.toLowerCase(), 'id');
        if (cmp !== 0) return cmp;
      }
      return a.idx - b.idx;
    });
    topCandidates.sort(function (a, b) { return b.porsi - a.porsi; });

    var pesananToday = pesananAll.filter(function (x) { return x.isToday; });
    var pesananFiltered = pesananAll.filter(function (x) { return matchPeriod(x.isoDate, pesananPer); });
    var pesananFilteredRp = pesananFiltered.reduce(function (acc, x) { return acc + x.total; }, 0);
    var labaToday = Math.round(omzetToday - hppToday - db.biayaLain);
    var labaFilter = Math.round(omzTotal - hppFilter - db.biayaLain);

    return {
      isOwner: isOwner,
      meta: {
        namaWarung: 'Dago Téa',
        waAdmin: '081200000000',
        alamat: 'Jl. Contoh Raya No. 10',
        jamBuka: '07.00 - 18.00 WIB',
        infoBayar: 'Cash / QRIS Dago Téa',
        statusPO: db.statusPO,
        tanggalDisplay: toDmy(todayIso),
        tanggalIso: todayIso,
        bulanIso: thisMonthIso,
        jamSync: jamSync
      },
      dashboard: {
        orderHariIni: orderTodayCount,
        dapurSiap: dapurSiap,
        dapurTotal: dapurSiap + dapurBelum,
        dapurBelumSiap: dapurBelum,
        totalPorsiDapur: dapurTotalPorsi,
        menuAktifCount: menuAktifCount,
        stokHabisCount: stokHabisCount,
        stokTipisCount: stokTipisCount,
        belumLunasCount: belumLunasAll,
        kategoriPorsi: [
          { label: 'Sarapan', porsi: katTotals['Menu Sarapan'] },
          { label: 'Utama', porsi: katTotals['Menu Utama'] },
          { label: 'Lauk', porsi: katTotals['Lauk & Tambahan'] },
          { label: 'Sayuran', porsi: katTotals['Menu Sayuran'] },
          { label: 'Paket', porsi: katTotals['Paket Spesial'] }
        ],
        top5: topCandidates.slice(0, 5),
        pesananTerbaru: pesananToday.slice(0, 10),
        keuangan: isOwner ? {
          omzetHariIni: omzetToday,
          diskonHariIni: diskonToday,
          lunasHariIni: lunasToday,
          totalHpp: Math.round(hppToday),
          biayaLain: db.biayaLain,
          labaBersih: labaToday,
          marginPct: omzetToday > 0 ? (labaToday / omzetToday) : 0,
          piutangTotal: piutangAllRp,
          komposisiBayar: [
            { label: 'Lunas Cash', nominal: lunasCashToday },
            { label: 'Lunas QRIS/TF', nominal: lunasQrisToday },
            { label: 'Belum Bayar', nominal: belumToday },
            { label: 'Kasbon', nominal: kasbonToday }
          ],
          perluDitagih: perluDitagih.slice(0, 10)
        } : null
      },
      menuHariIni: { items: menuItems, broadcastText: generateBroadcastText() },
      inputMenus: inputMenus,
      rekapDapur: {
        totalOrder: orderTodayCount,
        totalPorsi: dapurTotalPorsi,
        belumSiapCount: dapurBelum,
        orgBelumCount: orgBelumBungkusToday,
        items: dapurItems
      },
      pesananHarian: {
        period: pesananPer,
        totalCount: pesananFiltered.length,
        totalRp: isOwner ? pesananFilteredRp : null,
        items: pesananFiltered
      },
      rekapMasakan: {
        period: rekapPer,
        totalPorsi: rmTotalPorsi,
        belumSiap: rmBelumSiap,
        selesaiCount: rmSelesai,
        orderedCount: rmOrdered,
        items: rekapMasakanItems
      },
      bankMenu: isOwner ? {
        totalMenu: totalReg,
        hppTerisi: hppFilled,
        avgMargin: marginCount > 0 ? (sumMargin / marginCount) : 0,
        aktifCount: menuAktifCount,
        items: bankItems
      } : null,
      omzet: isOwner ? {
        period: omzetPer,
        tanggalIso: omzetPer.key,
        transaksi: omzTrans,
        omzet: omzTotal,
        totalDiskon: omzDiskon,
        lunasCash: omzCash,
        lunasQris: omzQris,
        belumBayarHariIni: omzBelum,
        totalHpp: Math.round(hppFilter),
        biayaLain: db.biayaLain,
        labaBersih: labaFilter,
        marginPct: omzTotal > 0 ? (labaFilter / omzTotal) : 0,
        totalPiutangCount: belumLunasAll,
        totalPiutangRp: piutangAllRp,
        daftarKasbon: perluDitagih
      } : null,
      arsip: isOwner ? { items: db.arsip.slice() } : null,
      panduan: db.panduan
    };
  }

  // Server RPC implementations
  var api = {
    ambilDataPosWebApp: function (tok, opts) { return buildSnapshot(tok, opts); },
    cekPingPesananCepat: function (ts, revTs) {
      return { ts: ts || Date.now(), revTs: revTs || Date.now(), changed: false, orders: [] };
    },
    cekPesananTerbaru: function () {
      return { jamCek: '', totalOrderHariIni: db.orders.filter(function (o) { return o.isoDate === todayIso; }).length, allIds: [], orders: [] };
    },
    verifikasiPinPemilik: function (pin) {
      if (db.pinFails >= 5) throw new Error('Terlalu banyak percobaan PIN salah. Klik Reset Data untuk mengulang demo.');
      if (String(pin || '').trim() !== db.pin) {
        db.pinFails++;
        throw new Error('PIN Pemilik salah (' + db.pinFails + '/5 percobaan). Hint demo: ' + db.pin);
      }
      db.pinFails = 0;
      var tok = 'demo-tok-' + Date.now();
      db.validTokens[tok] = true;
      return { ok: true, token: tok };
    },
    kunciModePemilik: function (tok) {
      delete db.validTokens[String(tok || '').trim()];
      return { ok: true };
    },
    ubahPinPemilik: function (tok, oldP, newP) {
      requireOwner(tok);
      if (String(oldP || '').trim() !== db.pin) throw new Error('PIN lama tidak cocok.');
      if (!/^\d{4,8}$/.test(String(newP || '').trim())) throw new Error('PIN baru harus berupa 4 sampai 8 digit angka.');
      db.pin = String(newP).trim();
      return { ok: true, pesan: 'PIN Pemilik demo diubah menjadi ' + db.pin + '.' };
    },
    simpanPesananMobile: function (payload) {
      var layanan = String(payload.layanan || 'Ambil Sendiri').trim();
      var nama = formatNamaMeja(layanan, payload.nama, payload.noMeja);
      if (!nama) throw new Error('Nama pembeli wajib diisi.');
      var rawDiskon = Math.max(0, Math.round(Number(payload.diskon) || 0));
      if (rawDiskon > 0) requireOwner(payload.ownerToken);
      var reqIso = String(payload.tanggalIso || '').trim();
      var isBackdate = !!(reqIso && reqIso !== todayIso);
      if (isBackdate) {
        requireOwner(payload.ownerToken);
        if (reqIso > todayIso) throw new Error('Tanggal pesanan tidak boleh di masa depan.');
      }
      var targetIso = isBackdate ? reqIso : todayIso;
      var ordered = [], parts = [], subtotal = 0;
      (payload.items || []).forEach(function (it) {
        var sl = db.bankSlots.find(function (m) { return m.kode === it.kode && m.nama; });
        var q = Math.round((parseFloat(String(it.qty || '').replace(',', '.')) || 0) * 100) / 100;
        if (!sl || q <= 0) return;
        var nt = sanitizeNote(it.catatan);
        ordered.push({ kode: sl.kode, kategori: sl.kategori, nama: sl.nama, qty: q, catatan: nt });
        parts.push(q + 'x ' + sl.nama + (nt ? (' [' + nt + ']') : ''));
        subtotal += Math.round(q * sl.harga);
      });
      if (!ordered.length) throw new Error('Pilih minimal 1 menu sebelum menyimpan.');
      var diskon = Math.min(subtotal, rawDiskon);
      var total = Math.max(0, subtotal - diskon);
      var st = String(payload.statusBayar || 'Belum Bayar').trim();
      var paid = 0;
      if (st.indexOf('Lunas') === 0) paid = total;
      else if (st.indexOf('Bayar Sebagian') === 0) {
        var dp = Math.max(0, Math.round(Number(payload.sudahBayar) || 0));
        if (dp <= 0) { st = 'Belum Bayar'; paid = 0; }
        else if (dp >= total) { st = st.indexOf('QRIS') !== -1 ? 'Lunas Transfer/QRIS' : 'Lunas Cash'; paid = total; }
        else paid = dp;
      }
      var curD = new Date();
      var jam = pad2(curD.getHours()) + ':' + pad2(curD.getMinutes());
      var idOrder = db.nextOrderRow++;
      var detailJoin = parts.join(', ');
      db.orders.push({
        row: idOrder, isoDate: targetIso, jam: jam, sumber: payload.sumber || 'WA Manual',
        nama: nama, wa: String(payload.noWa || '').trim(), detail: detailJoin,
        catatan: String(payload.catatan || '').trim(), layanan: layanan,
        alamat: layanan === 'Antar' ? String(payload.alamat || '').trim() : '',
        diskon: diskon, total: total, sudahBayar: paid, dibungkus: isBackdate, statusBayar: st
      });
      if (!isBackdate) {
        ordered.forEach(function (o) {
          db.dapur.push({
            row: db.nextDapurRow++, idOrder: idOrder, kode: o.kode, kategori: o.kategori,
            qty: o.qty, nama: o.nama, pembeli: nama, catatan: gabungCatatan(o.catatan, payload.catatan),
            layanan: layanan, siap: false
          });
        });
      } else {
        upsertArsipForDate(targetIso);
      }
      return {
        ok: true, idOrder: idOrder, jam: jam, tanggalDisplay: toDmy(targetIso), tanggalIso: targetIso,
        isBackdate: isBackdate, nama: nama, detail: detailJoin, subtotalHarga: subtotal, diskon: diskon, totalHarga: total
      };
    },
    simpanMenuHariIniWeb: function (updates) {
      var cnt = 0;
      (updates || []).forEach(function (u) {
        var sl = db.bankSlots.find(function (m) { return m.mhiRow === Number(u.row); });
        if (!sl) return;
        if (typeof u.aktif === 'boolean') sl.aktif = u.aktif;
        if (u.kuota !== undefined) {
          var kv = String(u.kuota).trim();
          var kn = parseInt(kv, 10);
          sl.kuota = (kv === '' || isNaN(kn) || kn < 0) ? '' : kn;
        }
        cnt++;
      });
      return { ok: true, updated: cnt };
    },
    ubahStatusSiapDapurWeb: function (rowNum, isReady) {
      var item = db.dapur.find(function (d) { return d.row === Number(rowNum); });
      if (!item) throw new Error('Baris dapur tidak ditemukan.');
      item.siap = isReady === true;
      syncBungkusFromDapur(item.idOrder);
      return { ok: true, row: item.row, siap: item.siap, idOrder: item.idOrder };
    },
    ubahStatusPesananWeb: function (rowNum, field, value) {
      var ord = db.orders.find(function (o) { return o.row === Number(rowNum); });
      if (!ord) throw new Error('Pesanan tidak ditemukan.');
      if (field === 'dibungkus') {
        ord.dibungkus = value === true;
        db.dapur.forEach(function (d) { if (d.idOrder === ord.row) d.siap = ord.dibungkus; });
        return { ok: true, row: ord.row, field: field };
      }
      if (field === 'statusBayar') {
        ord.statusBayar = String(value || 'Belum Bayar').trim();
        ord.sudahBayar = ord.statusBayar.indexOf('Lunas') === 0 ? ord.total : 0;
        return { ok: true, row: ord.row, field: field };
      }
      if (field === 'bayarSebagian') {
        var curPaid = ord.statusBayar.indexOf('Lunas') === 0 ? ord.total : (ord.sudahBayar || 0);
        var amt = Math.max(0, Math.round(Number(value.jumlah) || 0));
        var nextPaid = value.mode === 'add' ? (curPaid + amt) : amt;
        if (nextPaid <= 0) { ord.statusBayar = 'Belum Bayar'; ord.sudahBayar = 0; }
        else if (ord.total > 0 && nextPaid >= ord.total) {
          ord.statusBayar = value.metode === 'QRIS/TF' ? 'Lunas Transfer/QRIS' : 'Lunas Cash';
          ord.sudahBayar = ord.total;
        } else {
          ord.statusBayar = value.metode === 'QRIS/TF' ? 'Bayar Sebagian (QRIS/TF)' : 'Bayar Sebagian (Cash)';
          ord.sudahBayar = nextPaid;
        }
        return { ok: true, row: ord.row, statusBayar: ord.statusBayar, sudahBayar: ord.sudahBayar, sisaTagihan: Math.max(0, ord.total - ord.sudahBayar) };
      }
      throw new Error('Kolom tidak didukung.');
    },
    editPesananWeb: function (payload) {
      var ord = db.orders.find(function (o) { return o.row === Number(payload.row); });
      if (!ord) throw new Error('Pesanan tidak ditemukan.');
      var layanan = String(payload.layanan || 'Ambil Sendiri').trim();
      var nama = formatNamaMeja(layanan, payload.nama, payload.noMeja);
      if (!nama) throw new Error('Nama pembeli wajib diisi.');
      var ordered = [], parts = [], subtotal = 0;
      (payload.items || []).forEach(function (it) {
        var sl = db.bankSlots.find(function (m) { return m.kode === it.kode && m.nama; });
        var q = Math.round((parseFloat(String(it.qty || '').replace(',', '.')) || 0) * 100) / 100;
        if (!sl || q <= 0) return;
        var nt = sanitizeNote(it.catatan);
        ordered.push({ kode: sl.kode, kategori: sl.kategori, nama: sl.nama, qty: q, catatan: nt });
        parts.push(q + 'x ' + sl.nama + (nt ? (' [' + nt + ']') : ''));
        subtotal += Math.round(q * sl.harga);
      });
      if (!ordered.length) throw new Error('Minimal 1 menu wajib ada di pesanan.');
      var finalDisc = Math.min(subtotal, ord.diskon || 0);
      if (payload.diskon !== undefined && payload.diskon !== null && String(payload.diskon).trim() !== '') {
        var reqD = Math.max(0, Math.round(Number(payload.diskon) || 0));
        if (reqD !== (ord.diskon || 0)) requireOwner(payload.ownerToken);
        finalDisc = Math.min(subtotal, reqD);
      }
      var total = Math.max(0, subtotal - finalDisc);
      ord.nama = nama;
      ord.wa = String(payload.noWa || '').trim();
      ord.layanan = layanan;
      ord.alamat = layanan === 'Antar' ? String(payload.alamat || '').trim() : '';
      ord.catatan = String(payload.catatan || '').trim();
      ord.detail = parts.join(', ');
      ord.diskon = finalDisc;
      ord.total = total;
      if (ord.statusBayar.indexOf('Lunas') === 0) ord.sudahBayar = total;
      else if (ord.statusBayar.indexOf('Bayar Sebagian') === 0 && ord.sudahBayar >= total) {
        ord.statusBayar = ord.statusBayar.indexOf('QRIS') !== -1 ? 'Lunas Transfer/QRIS' : 'Lunas Cash';
        ord.sudahBayar = total;
      }
      if (ord.isoDate === todayIso) {
        var prevReady = {};
        db.dapur.forEach(function (d) { if (d.idOrder === ord.row && d.siap) prevReady[d.kode] = true; });
        db.dapur = db.dapur.filter(function (d) { return d.idOrder !== ord.row; });
        ordered.forEach(function (o) {
          db.dapur.push({
            row: db.nextDapurRow++, idOrder: ord.row, kode: o.kode, kategori: o.kategori,
            qty: o.qty, nama: o.nama, pembeli: nama, catatan: gabungCatatan(o.catatan, ord.catatan),
            layanan: layanan, siap: prevReady[o.kode] === true
          });
        });
        syncBungkusFromDapur(ord.row);
      } else {
        upsertArsipForDate(ord.isoDate);
      }
      return { ok: true, row: ord.row, nama: ord.nama, detail: ord.detail, totalHarga: ord.total };
    },
    hapusPesananWeb: function (tok, rowNum) {
      requireOwner(tok);
      var idx = db.orders.findIndex(function (o) { return o.row === Number(rowNum); });
      if (idx === -1) throw new Error('Pesanan tidak ditemukan atau sudah terhapus.');
      var removed = db.orders.splice(idx, 1)[0];
      var beforeD = db.dapur.length;
      db.dapur = db.dapur.filter(function (d) { return d.idOrder !== removed.row; });
      if (removed.isoDate < todayIso) upsertArsipForDate(removed.isoDate);
      return { ok: true, row: removed.row, nama: removed.nama, dapurRemoved: beforeD - db.dapur.length };
    },
    simpanBankMenuItemWeb: function (tok, item) {
      requireOwner(tok);
      var nama = String(item.nama || '').trim();
      var harga = Math.max(0, Math.round(Number(item.harga) || 0));
      if (!nama) throw new Error('Nama menu wajib diisi.');
      var cleanBahan = [];
      var bahanSum = 0;
      (item.bahan || []).forEach(function (b) {
        var bn = String(b.nama || '').trim();
        var bb = Math.max(0, Math.round(Number(b.biaya) || 0));
        if (!bn && bb <= 0) return;
        if (cleanBahan.length >= 40) throw new Error('Maksimal 40 item bahan masakan untuk 1 menu.');
        cleanBahan.push({ nama: bn, biaya: bb });
        bahanSum += bb;
      });
      var hppRaw = String(item.hpp === undefined || item.hpp === null ? '' : item.hpp).trim();
      var hpp = cleanBahan.length > 0 ? bahanSum : (hppRaw === '' ? '' : Math.max(0, Math.round(Number(hppRaw) || 0)));
      var sl = item.row ? db.bankSlots.find(function (m) { return m.row === Number(item.row); }) : db.bankSlots.find(function (m) { return !m.nama; });
      if (!sl) throw new Error('Semua 100 slot Bank Menu sudah penuh.');
      sl.kategori = String(item.kategori || 'Menu Utama').trim();
      sl.nama = nama;
      sl.harga = harga;
      sl.hpp = hpp;
      sl.bahan = cleanBahan;
      if (item.aktifkanHariIni === true) sl.aktif = true;
      return { ok: true, row: sl.row, nama: sl.nama, hpp: sl.hpp, bahanCount: cleanBahan.length };
    },
    simpanBiayaLainWeb: function (tok, nominal) {
      requireOwner(tok);
      db.biayaLain = Math.max(0, Math.round(Number(nominal) || 0));
      return { ok: true, biayaLain: db.biayaLain };
    },
    jalankanAksiPosWeb: function (tok, action) {
      if (action === 'bukaPO') { db.statusPO = 'BUKA'; return { ok: true, pesan: 'PO hari ini sekarang BUKA.' }; }
      if (action === 'tutupPO') {
        requireOwner(tok);
        db.statusPO = 'TUTUP';
        var ht = upsertArsipForDate(todayIso);
        return { ok: true, pesan: 'PO DITUTUP & diarsipkan (' + ht.totalTransaksi + ' order, Rp' + fmtRibuan(ht.totalOmzet) + ').' };
      }
      if (action === 'simpanArsip') {
        requireOwner(tok);
        var ha = upsertArsipForDate(todayIso);
        return { ok: true, pesan: 'Arsip hari ini tersimpan (' + ha.totalTransaksi + ' order, ' + ha.totalPorsi + ' porsi, Rp' + fmtRibuan(ha.totalOmzet) + ').' };
      }
      if (action === 'resetDapur') {
        db.dapur = [];
        return { ok: true, pesan: 'Checklist Rekap Dapur sudah dikosongkan untuk hari baru.' };
      }
      throw new Error('Aksi tidak dikenali.');
    }
  };

  if (startMode === 'owner') {
    try { sessionStorage.setItem('dagotea_owner_tok', 'demo-owner-tok'); } catch (e) {}
  } else {
    try { sessionStorage.removeItem('dagotea_owner_tok'); } catch (e) {}
  }

  var initialBootApplied = false;
  function applyInitialDeepLink() {
    if (initialBootApplied) return;
    initialBootApplied = true;
    if (startView && startView !== 'dashboard') {
      var navBtn = document.querySelector('#sidebarNav [data-view="' + startView + '"]');
      if (navBtn) navBtn.click();
    }
    if (startPeriod) {
      setTimeout(function () {
        var pBtn = document.querySelector('[data-period-mode="' + startPeriod + '"]');
        if (pBtn) pBtn.click();
        if (startPeriod === 'date') {
          setTimeout(function () {
            var dInp = document.querySelector('[data-period-date]');
            if (dInp) {
              dInp.value = pastIso1;
              dInp.dispatchEvent(new Event('change', { bubbles: true }));
            }
          }, 40);
        }
      }, 30);
    }
    if (openModal) {
      setTimeout(function () {
        if (openModal === 'bank') {
          var bBtn = document.querySelector('[data-edit-bank="8"]');
          if (bBtn) bBtn.click();
        } else if (openModal === 'inputnote') {
          var plus1 = document.querySelector('[data-step="1"][data-kode="M04"]');
          if (plus1) plus1.click();
          var plus2 = document.querySelector('[data-step="1"][data-kode="M01"]');
          if (plus2) plus2.click();
          var n1 = document.querySelector('[data-item-note="M04"]');
          if (n1) { n1.value = 'Paha + sambal dipisah'; n1.dispatchEvent(new Event('input', { bubbles: true })); }
          var n2 = document.querySelector('[data-item-note="M01"]');
          if (n2) { n2.value = 'Tidak pedas, tanpa bawang goreng'; n2.dispatchEvent(new Event('input', { bubbles: true })); }
        }
      }, 60);
    }
  }

  function makeRunner(okCb, errCb) {
    var runner = {
      withSuccessHandler: function (fn) { return makeRunner(fn, errCb); },
      withFailureHandler: function (fn) { return makeRunner(okCb, fn); }
    };
    Object.keys(api).forEach(function (fnName) {
      runner[fnName] = function () {
        var args = Array.prototype.slice.call(arguments);
        setTimeout(function () {
          try {
            var res = api[fnName].apply(null, args);
            if (okCb) okCb(res);
            if (fnName === 'ambilDataPosWebApp') applyInitialDeepLink();
          } catch (err) {
            if (errCb) errCb(err);
          }
        }, 12);
      };
    });
    return runner;
  }

  window.google = { script: { run: makeRunner(null, null) } };

  window.addEventListener('DOMContentLoaded', function () {
    var ribbon = document.getElementById('portfolioDemoRibbon');
    if (ribbon && hideBanner) ribbon.classList.add('hidden');
    var btnHide = document.getElementById('demoHideRibbon');
    if (btnHide && ribbon) btnHide.addEventListener('click', function () { ribbon.classList.add('hidden'); });
    var btnStaff = document.getElementById('demoSwitchStaff');
    if (btnStaff) {
      btnStaff.addEventListener('click', function () {
        var curUrl = new URL(window.location.href);
        curUrl.searchParams.set('mode', 'staff');
        window.location.href = curUrl.toString();
      });
    }
    var btnOwner = document.getElementById('demoSwitchOwner');
    if (btnOwner) {
      btnOwner.addEventListener('click', function () {
        var curUrl = new URL(window.location.href);
        curUrl.searchParams.set('mode', 'owner');
        window.location.href = curUrl.toString();
      });
    }
    var btnReset = document.getElementById('demoResetState');
    if (btnReset) {
      btnReset.addEventListener('click', function () {
        db = createInitialDb();
        var ref = document.getElementById('btnRefreshAll');
        if (ref) ref.click();
      });
    }
  });
})();
