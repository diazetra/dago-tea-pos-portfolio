function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Warung Dago Tea')
    .addItem('1. Buka PO (Terima Pesanan)', 'bukaPO')
    .addItem('2. Tutup PO & Arsipkan Hari Ini', 'tutupPO')
    .addItem('3. Simpan / Perbarui Arsip Menu Hari Ini', 'arsipkanHariIni')
    .addItem('4. Bersihkan Checklist Dapur (Hari Baru)', 'resetDapurHariBaru')
    .addItem('5. Aktifkan Notifikasi Suara', 'bukaMonitorSuara')
    .addItem('6. Pasang Logo & Tombol di Semua Sheet', 'pasangLogoDanTombolSemuaSheet')
    .addItem('7. Atur PIN Pemilik Web App', 'aturPinPemilikDariSheet')
    .addSeparator()
    .addItem('Input Manual: Simpan Pesanan', 'simpanPesananManual')
    .addItem('Input Manual: Bersihkan Form', 'resetFormInputManual')
    .addToUi();
}

// Fungsi navigasi 1 klik dari tombol gambar di Sidebar Kiri (tanpa popup hyperlink).
function bukaSheet_(namaSheet) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var target = ss.getSheetByName(namaSheet);
  if (target) ss.setActiveSheet(target);
}
function navDashboard()    { bukaSheet_('Dashboard'); }
function navMenuHariIni()  { bukaSheet_('Menu Hari Ini'); }
function navBankMenu()     { bukaSheet_('Bank Menu'); }
function navPesanan()      { bukaSheet_('Pesanan Harian'); }
function navInputPesanan() { bukaSheet_('Input Pesanan'); }
function navRekapDapur()   { bukaSheet_('Rekap Dapur'); }
function navTotalMasak()   { bukaSheet_('Rekapitulasi Masakan Harian'); }
function navOmzetKasbon()  { bukaSheet_('Omzet'); }
function navArsipMenu()    { bukaSheet_('Arsip Penjualan'); }
function navPanduan()      { bukaSheet_('Panduan'); }

// Sinkronisasi 2 arah antara Checklist Dapur (per item) dan Tab Pesanan.
function onEdit(e) {
  if (!e || !e.range) return;
  var sheet = e.range.getSheet();
  var sheetName = sheet.getName();
  var row = e.range.getRow();
  var col = e.range.getColumn();
  if (e.range.getNumRows() > 1) return;

  var ss = e.source;

  if (sheetName === 'Rekap Dapur' && row >= 6 && col === 12) {
    var idOrder = parseInt(sheet.getRange(row, 4).getValue(), 10);
    if (!idOrder || idOrder < 2) {
      e.range.setValue(false);
      return;
    }
    sinkronStatusBungkusKePesanan_(ss, sheet, idOrder);
    return;
  }

  if (sheetName !== 'Pesanan Harian' || row < 2) return;

  if (col === 13) {
    setSemuaItemDapur_(ss, row, e.range.getValue() === true);
    return;
  }

  if (col === 6) {
    var namaVal = String(e.range.getValue() || '').trim();
    if (!namaVal) return;
    var r = sheet.getRange(row, 4, 1, 11).getValues()[0];
    if (!r[0]) sheet.getRange(row, 4).setValue(new Date());
    if (!String(r[1] || '').trim()) sheet.getRange(row, 5).setValue('WA Manual');
    if (!String(r[6] || '').trim()) sheet.getRange(row, 10).setValue('Ambil Sendiri');
    if (!String(r[10] || '').trim()) sheet.getRange(row, 14).setValue('Belum Bayar');
  }
}

function syncFormMenu() {
  // Pastikan semua izin termasuk Google Drive sudah dicentang di layar izin Google.
  if (typeof ScriptApp.requireAllScopes === 'function') {
    ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var menuSheet = ss.getSheetByName('Menu Hari Ini');
  var namaWarung = menuSheet.getRange('E2').getDisplayValue().trim() || 'Dago Téa';
  var waAdminRaw = menuSheet.getRange('E3').getDisplayValue().replace(/[^0-9]/g, '');
  var waAdmin = waAdminRaw.replace(/^(0|62)?/, '62');
  var alamat = menuSheet.getRange('E4').getDisplayValue().trim();
  var jamBuka = menuSheet.getRange('E5').getDisplayValue().trim();
  var infoBayar = menuSheet.getRange('E6').getDisplayValue().trim();
  var formId = menuSheet.getRange('H4').getDisplayValue().trim();
  var qrisHasil = ambilGambarQris_();
  var qrisLinkId = qrisHasil.fileId || 'YOUR_QRIS_DRIVE_FILE_ID';

  var form;
  if (formId) {
    try {
      form = FormApp.openById(formId);
    } catch (err) {
      form = null;
    }
  }
  if (!form) {
    form = FormApp.create('Menu & PO Harian - ' + namaWarung);
    formId = form.getId();
    menuSheet.getRange('H4').setValue(formId);
  }

  var formUrl = form.getPublishedUrl();
  try {
    formUrl = form.shortenFormUrl(formUrl);
  } catch (err) {
    // Tetap pakai URL penuh jika shortener FormApp gagal.
  }
  menuSheet.getRange('H5').setValue(formUrl);

  form.setTitle('MENU ' + namaWarung.toUpperCase());
  form.setDescription(
    'Siap untuk menu SARAPAN dan Makan Siang Anda.\n' +
    'Alamat: ' + alamat + ' | Jam Buka: ' + jamBuka + '\n' +
    'Pembayaran: ' + infoBayar + '\n\n' +
    'Pilih jumlah porsi pada menu yang diinginkan (biarkan kosong jika tidak pesan menu tersebut).'
  );
  form.setConfirmationMessage(
    'Terima kasih! Pesanan Anda di ' + namaWarung + ' sudah tercatat.\n' +
    'Pembayaran: ' + infoBayar + '\n\n' +
    'Buka gambar QRIS (jika belum sempat scan):\n' +
    'https://drive.google.com/file/d/' + qrisLinkId + '/view\n\n' +
    'Kirim bukti bayar QRIS atau catatan tambahan via WA:\n' +
    'https://wa.me/' + waAdmin
  );
  try {
    form.setCollectEmail(false);
  } catch (err) {
    // Akun personal kadang membatasi perubahan mode email saat form baru dibuat.
  }

  var existingItems = form.getItems();
  for (var i = existingItems.length - 1; i >= 0; i--) {
    form.deleteItem(existingItems[i]);
  }

  form.addTextItem().setTitle('Nama Pembeli').setRequired(true);
  form.addTextItem()
    .setTitle('Nomor WA')
    .setHelpText('Contoh: 081234567890 (untuk konfirmasi saat pesanan siap)')
    .setRequired(true);

  var menuRows = menuSheet.getRange('D10:I109').getValues();
  var categoriesOrder = ['Menu Sarapan', 'Menu Utama', 'Lauk & Tambahan', 'Menu Sayuran', 'Paket Spesial'];
  var grouped = {};
  for (var c = 0; c < categoriesOrder.length; c++) grouped[categoriesOrder[c]] = [];

  var activeCount = 0;
  for (var r = 0; r < menuRows.length; r++) {
    var kode = String(menuRows[r][0] || '').trim();
    var aktif = menuRows[r][1] === true;
    var kat = String(menuRows[r][2] || 'Menu Utama').trim();
    var namaMenu = String(menuRows[r][3] || '').trim();
    var harga = Number(menuRows[r][4]) || 0;

    if (aktif && namaMenu) {
      activeCount++;
      if (!grouped[kat]) {
        grouped[kat] = [];
        categoriesOrder.push(kat);
      }
      grouped[kat].push({ kode: kode, nama: namaMenu, harga: harga, idx: r });
    }
  }

  // Khusus Menu Utama: urutkan selalu Ayam -> Ikan -> Lainnya -> Nasi (paling terakhir).
  if (grouped['Menu Utama'] && grouped['Menu Utama'].length > 1) {
    var prioritasMenuUtama_ = function (nama) {
      var s = String(nama || '').toLowerCase();
      if (/\bnasi\b/.test(s)) return 4;
      if (/ayam/.test(s)) return 1;
      if (/ikan|lele|peda|tongkol|bawal|pindang|nila|gurame|kembung|patin|bandeng|mujair|kakap|cakalang|tuna|teri|cue|gabus|selar|tenggiri/.test(s)) return 2;
      return 3;
    };
    grouped['Menu Utama'].sort(function (a, b) {
      var diff = prioritasMenuUtama_(a.nama) - prioritasMenuUtama_(b.nama);
      return diff !== 0 ? diff : (a.idx - b.idx);
    });
  }

  var qtyChoices = ['1', '2', '3', '4', '5', '6', '7', '8', '9', '10'];
  for (var g = 0; g < categoriesOrder.length; g++) {
    var catName = categoriesOrder[g];
    var items = grouped[catName];
    if (!items || items.length === 0) continue;

    form.addSectionHeaderItem().setTitle(catName);
    for (var m = 0; m < items.length; m++) {
      var item = items[m];
      form.addListItem()
        .setTitle('[' + item.kode + '] ' + item.nama + ' (' + formatK_(item.harga) + ')')
        .setChoiceValues(qtyChoices)
        .setRequired(false);
    }
  }

  form.addSectionHeaderItem().setTitle('Catatan & Pengambilan');
  form.addTextItem()
    .setTitle('Catatan Khusus')
    .setHelpText('Opsional. Contoh: kuah pisah, ayam bakar paha, Indomie goreng pedas, jam ambil')
    .setRequired(false);

  form.addMultipleChoiceItem()
    .setTitle('Layanan')
    .setChoiceValues(['Ambil Sendiri', 'Antar', 'Makan di Tempat'])
    .setRequired(true);

  form.addParagraphTextItem()
    .setTitle('Alamat Pengantaran (khusus jika diantar)')
    .setHelpText('Isi alamat lengkap & patokan jika memilih layanan Antar. Biarkan kosong jika Ambil Sendiri atau Makan di Tempat.')
    .setRequired(false);

  // Buat Halaman 2 khusus gambar QRIS dari folder DAGO TEA/Payment tepat sebelum Submit.
  var qrisStatus = '';
  if (qrisHasil.blob) {
    var pageBreak = null;
    var imgItem = null;
    try {
      pageBreak = form.addPageBreakItem()
        .setTitle('Pembayaran QRIS (Opsional)')
        .setHelpText(
          'Bisa bayar tunai saat ambil/antar, atau scan/screenshot QRIS di bawah.\n' +
          'PENTING: Tetap klik tombol Submit / Kirim di bawah agar pesanan tercatat, lalu kirim bukti bayar ke WA kami.'
        );
      imgItem = form.addImageItem()
        .setTitle('QRIS ' + namaWarung)
        .setAlignment(FormApp.Alignment.CENTER);
      try {
        imgItem.setImage(qrisHasil.blob);
      } catch (jpgErr) {
        // Konversi ke PNG jika JPEG progresif ditolak FormApp.
        imgItem.setImage(qrisHasil.blob.getAs('image/png'));
      }
      qrisStatus = 'QRIS terpasang di Halaman 2';
    } catch (imgErr) {
      if (imgItem) {
        try { form.deleteItem(imgItem); } catch (ignore1) {}
      }
      if (pageBreak) {
        try { form.deleteItem(pageBreak); } catch (ignore2) {}
      }
      qrisStatus = 'QRIS gagal dipasang ke Form: ' + String(imgErr && imgErr.message ? imgErr.message : imgErr);
    }
  } else {
    qrisStatus = 'QRIS gagal dibaca dari Drive (' + qrisHasil.error + ')';
  }

  form.setAcceptingResponses(true);
  menuSheet.getRange('H3').setValue('BUKA');

  var triggers = ScriptApp.getProjectTriggers();
  for (var t = 0; t < triggers.length; t++) {
    if (triggers[t].getHandlerFunction() === 'onFormSubmitOrder') {
      ScriptApp.deleteTrigger(triggers[t]);
    }
  }
  ScriptApp.newTrigger('onFormSubmitOrder')
    .forForm(form)
    .onFormSubmit()
    .create();

  SpreadsheetApp.getUi().alert(
    'Form ' + namaWarung + ' berhasil diperbarui (' + activeCount + ' menu aktif).\n' +
    'Status QRIS: ' + qrisStatus + '\n\n' +
    'Link Form PO (sudah otomatis masuk ke Teks Broadcast WA di sel D113):\n' + formUrl
  );
}

function onFormSubmitOrder(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
    var menuMap = bacaMenuMap_(ss);
    var pesananSheet = ss.getSheetByName('Pesanan Harian');
    var dapurSheet = ss.getSheetByName('Rekap Dapur');

    var timestamp = e.response.getTimestamp();
    var itemResponses = e.response.getItemResponses();

    var nama = '';
    var noWa = '';
    var catatan = '';
    var layanan = 'Ambil Sendiri';
    var alamat = '';
    var orderedItems = [];

    for (var j = 0; j < itemResponses.length; j++) {
      var title = itemResponses[j].getItem().getTitle();
      var val = String(itemResponses[j].getResponse() || '').trim();

      if (title === 'Nama Pembeli') {
        nama = val;
      } else if (title === 'Nomor WA') {
        noWa = val;
      } else if (title === 'Catatan Khusus') {
        catatan = val;
      } else if (title === 'Layanan') {
        layanan = val || 'Ambil Sendiri';
      } else if (title.indexOf('Alamat Pengantaran') === 0) {
        alamat = val;
      } else {
        var match = title.match(/^\[(M\d{2,3})\]/);
        if (match) {
          var q = parseInt(val, 10) || 0;
          if (q > 0) {
            var code = match[1];
            var info = menuMap[code] || { kategori: 'Lainnya', nama: code, harga: 0 };
            orderedItems.push({
              kode: code,
              kategori: info.kategori,
              nama: info.nama,
              harga: info.harga,
              qty: q
            });
          }
        }
      }
    }

    var detailParts = [];
    var totalHarga = 0;
    for (var k = 0; k < orderedItems.length; k++) {
      var it = orderedItems[k];
      detailParts.push(it.qty + 'x ' + it.nama);
      totalHarga += it.qty * it.harga;
    }

    // Cari baris kosong pertama di kolom F (Nama Pembeli) karena checkbox kolom M terpasang hingga baris 200.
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

    pesananSheet.getRange(targetRow, 4, 1, 11).setValues([[
      timestamp,
      'Form PO',
      nama,
      "'" + noWa,
      detailParts.join(', '),
      catatan,
      layanan,
      alamat,
      totalHarga,
      false,
      'Belum Bayar'
    ]]);

    // Pecah per item menu ke tab Rekap Dapur mulai baris 6 (kolom D..L).
    if (dapurSheet && orderedItems.length > 0) {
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
        dapurRows.push([targetRow, o.kode, o.kategori, o.qty, o.nama, nama, catatan, layanan, false]);
      }
      if (startDapur + dapurRows.length - 1 > dapurSheet.getMaxRows()) {
        dapurSheet.insertRowsAfter(dapurSheet.getMaxRows(), dapurRows.length);
      }
      dapurSheet.getRange(startDapur, 4, dapurRows.length, 9).setValues(dapurRows);
    }
    SpreadsheetApp.flush();
    catatPingPesananBaru_(targetRow, nama, detailParts.join(', '), Utilities.formatDate(timestamp, tz, 'HH:mm'), timestamp.getTime());
  } finally {
    lock.releaseLock();
  }
}

// Simpan pesanan dari tab Input Pesanan ke tab Pesanan Harian dan Rekap Dapur (struktur identik dengan Google Form).
function simpanPesananManual() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var inSheet = ss.getSheetByName('Input Pesanan');
  if (!inSheet) {
    ui.alert('Tab Input Pesanan belum ditemukan.');
    return;
  }

  var nama = String(inSheet.getRange('F4').getDisplayValue() || '').trim();
  var noWa = String(inSheet.getRange('F5').getDisplayValue() || '').trim();
  var layanan = String(inSheet.getRange('F6').getDisplayValue() || '').trim() || 'Ambil Sendiri';
  var alamat = String(inSheet.getRange('F7').getDisplayValue() || '').trim();
  var catatan = String(inSheet.getRange('F8').getDisplayValue() || '').trim();
  var sumber = String(inSheet.getRange('I4').getDisplayValue() || '').trim() || 'WA Manual';
  var statusBayar = String(inSheet.getRange('I5').getDisplayValue() || '').trim() || 'Belum Bayar';

  if (!nama) {
    ui.alert('Nama Pembeli wajib diisi terlebih dahulu (sel F4).');
    inSheet.getRange('F4').activate();
    return;
  }

  var rows = inSheet.getRange('D12:H111').getValues();
  var orderedItems = [];
  var detailParts = [];
  var totalHarga = 0;

  for (var i = 0; i < rows.length; i++) {
    var kode = String(rows[i][0] || '').trim();
    var kategori = String(rows[i][1] || 'Menu Utama').trim();
    var namaMenu = String(rows[i][2] || '').trim();
    var harga = Number(rows[i][3]) || 0;
    var qty = parseFloat(String(rows[i][4] || '').replace(',', '.')) || 0;

    if (kode && namaMenu && qty > 0) {
      orderedItems.push({
        kode: kode,
        kategori: kategori,
        nama: namaMenu,
        harga: harga,
        qty: qty
      });
      detailParts.push(qty + 'x ' + namaMenu);
      totalHarga += qty * harga;
    }
  }

  if (orderedItems.length === 0) {
    ui.alert('Pilih minimal 1 menu (isi angka di kolom Qty H12:H111) sebelum menyimpan pesanan.');
    inSheet.getRange('H12').activate();
    return;
  }

  if (layanan === 'Antar' && !alamat) {
    var resp = ui.alert(
      'Konfirmasi Alamat Pengantaran',
      'Layanan dipilih "Antar", tetapi Alamat Pengantaran (sel F7) masih kosong.\n\nTetap simpan pesanan ini?',
      ui.ButtonSet.YES_NO
    );
    if (resp !== ui.Button.YES) {
      inSheet.getRange('F7').activate();
      return;
    }
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  var targetRow = 2;
  try {
    var pesananSheet = ss.getSheetByName('Pesanan Harian');
    var dapurSheet = ss.getSheetByName('Rekap Dapur');
    var timestamp = new Date();

    // Cari baris kosong pertama di kolom F (Nama Pembeli) karena checkbox kolom M terpasang hingga baris 200.
    var colNama = pesananSheet.getRange('F2:F').getValues();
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
      false,
      statusBayar
    ]]);

    // Pecah per item menu ke tab Rekap Dapur mulai baris 6 (kolom D..L).
    if (dapurSheet && orderedItems.length > 0) {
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
        dapurRows.push([targetRow, o.kode, o.kategori, o.qty, o.nama, nama, catatan, layanan, false]);
      }
      if (startDapur + dapurRows.length - 1 > dapurSheet.getMaxRows()) {
        dapurSheet.insertRowsAfter(dapurSheet.getMaxRows(), dapurRows.length);
      }
      dapurSheet.getRange(startDapur, 4, dapurRows.length, 9).setValues(dapurRows);
    }

    resetFormInputManual(true);
    SpreadsheetApp.flush();
    catatPingPesananBaru_(targetRow, nama, detailParts.join(', '), Utilities.formatDate(timestamp, ss.getSpreadsheetTimeZone() || 'Asia/Jakarta', 'HH:mm'), timestamp.getTime());
  } finally {
    lock.releaseLock();
  }

  // Gunakan toast non-blocking agar sidebar Monitor Suara tetap aktif dan langsung berbunyi!
  ss.toast(
    nama + ' | ' + detailParts.join(', ') + ' | Total Rp' + formatRibuan_(totalHarga) + ' (' + layanan + ')',
    'Pesanan #' + targetRow + ' Tersimpan!',
    6
  );
}

// Kosongkan isian di tab Input Pesanan dan kembalikan pilihan bawaan.
function resetFormInputManual(silent) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var inSheet = ss.getSheetByName('Input Pesanan');
  if (!inSheet) return;

  inSheet.getRangeList(['F4', 'F5', 'F7', 'F8', 'H12:H111']).clearContent();
  inSheet.getRange('F5').setNumberFormat('@');
  inSheet.getRange('F6').setValue('Ambil Sendiri');
  inSheet.getRange('I4').setValue('WA Manual');
  inSheet.getRange('I5').setValue('Belum Bayar');

  if (silent !== true) {
    ss.toast('Semua isian form sudah dikosongkan.', 'Form Input Dibersihkan', 4);
  }
}

function bukaPO() {
  togglePO_(true, false);
}

function tutupPO() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  togglePO_(false, true);
  var hasil = arsipkanHariIniInternal_(ss);
  SpreadsheetApp.getUi().alert(
    'PO hari ini sudah DITUTUP & DIARSIPKAN!\n\n' +
    '- Total transaksi hari ini: ' + hasil.totalTransaksi + '\n' +
    '- Total porsi di dapur: ' + hasil.totalPorsi + '\n' +
    '- Total omzet: Rp' + formatRibuan_(hasil.totalOmzet) + '\n\n' +
    'Riwayat per 5 kategori sudah tersimpan di tab Arsip Penjualan.'
  );
}

function arsipkanHariIni() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hasil = arsipkanHariIniInternal_(ss);
  SpreadsheetApp.getUi().alert(
    'Arsip Menu hari ini berhasil disimpan/diperbarui di tab Arsip Penjualan!\n\n' +
    '- Total transaksi: ' + hasil.totalTransaksi + '\n' +
    '- Total porsi: ' + hasil.totalPorsi + '\n' +
    '- Total omzet: Rp' + formatRibuan_(hasil.totalOmzet)
  );
}

function resetDapurHariBaru() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.alert(
    'Bersihkan Checklist Dapur untuk Hari Baru?',
    'Semua baris checklist di tab Rekap Dapur (mulai baris 6) akan dikosongkan. Data di tab Pesanan Harian dan Arsip Penjualan tetap aman.',
    ui.ButtonSet.YES_NO
  );
  if (res !== ui.Button.YES) return;

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dapurSheet = ss.getSheetByName('Rekap Dapur');
  var lastRow = dapurSheet.getLastRow();
  if (lastRow >= 6) {
    var count = lastRow - 5;
    var blank = [];
    for (var i = 0; i < count; i++) blank.push(['', '', '', '', '', '', '', '', false]);
    dapurSheet.getRange(6, 4, count, 9).setValues(blank);
  }
  ui.alert('Tab Rekap Dapur sudah bersih dan siap untuk PO hari baru.');
}

function bukaMonitorSuara() {
  var html = HtmlService.createHtmlOutput(htmlMonitorSuara_())
    .setTitle('Monitor Suara - Dago Téa');
  SpreadsheetApp.getUi().showSidebar(html);
}

function cekPesananTerbaru() {
  var ss = bukaSpreadsheetPos_();
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var now = new Date();
  var todayKey = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  var todayDMY = Utilities.formatDate(now, tz, 'dd/MM/yyyy');
  var todayDM  = Utilities.formatDate(now, tz, 'dd/MM');
  var tanggalDisplay = todayDMY;
  var jamCek = Utilities.formatDate(now, tz, 'HH:mm:ss');

  var pesananSheet = ss.getSheetByName('Pesanan Harian');
  if (!pesananSheet) {
    return {
      tanggal: tanggalDisplay,
      jamCek: jamCek,
      totalOrderHariIni: 0,
      totalBelumBungkus: 0,
      allIds: [],
      orders: []
    };
  }

  var lastRow = pesananSheet.getLastRow();
  var ordersToday = [];
  var belumBungkus = 0;

  if (lastRow >= 2) {
    var vals = pesananSheet.getRange(2, 4, lastRow - 1, 11).getValues();
    for (var i = 0; i < vals.length; i++) {
      var r = vals[i];
      var nama = String(r[2] || '').trim();
      if (!nama) continue;

      var tgl = r[0];
      var dt = parseDateMatchKey_(tgl, tz);
      var isToday = dt.iso === todayKey;
      var tsMs = dt.tsMs || 0;
      var jamOrder = dt.jam || '';
      if (!isToday) continue;

      var dibungkus = r[9] === true;
      if (!dibungkus) belumBungkus++;

      var detailStr = String(r[4] || '').trim();
      var uid = (i + 2) + '|' + (tsMs ? tsMs : (dt.iso + '_' + jamOrder)) + '|' + nama;

      ordersToday.push({
        id: uid,
        rowNum: i + 2,
        tsMs: tsMs,
        jam: jamOrder,
        sumber: String(r[1] || 'Form PO').trim(),
        nama: nama,
        detail: detailStr,
        catatan: String(r[5] || '').trim(),
        ambilAntar: String(r[6] || 'Ambil Sendiri').trim(),
        alamat: String(r[7] || '').trim(),
        total: Number(r[8]) || 0,
        dibungkus: dibungkus
      });
    }
  }

  // Urutkan berdasarkan waktu masuk agar baris atas yang dipakai ulang tetap terbaca paling baru.
  ordersToday.sort(function (a, b) {
    return a.tsMs !== b.tsMs ? (a.tsMs - b.tsMs) : (a.rowNum - b.rowNum);
  });

  var newestFirst = ordersToday.slice(-10).reverse();
  var allIds = [];
  for (var k = 0; k < ordersToday.length; k++) allIds.push(ordersToday[k].id);

  return {
    tanggal: tanggalDisplay,
    jamCek: jamCek,
    totalOrderHariIni: ordersToday.length,
    totalBelumBungkus: belumBungkus,
    allIds: allIds,
    orders: newestFirst
  };
}

function htmlMonitorSuara_() {
  return [
    '<!DOCTYPE html>',
    '<html lang="id">',
    '<head>',
    '<meta charset="utf-8">',
    '<meta name="viewport" content="width=device-width, initial-scale=1">',
    '<title>Monitor Suara - Dago Téa</title>',
    '<style>',
    ':root {',
    '  --canvas: #FAF7F2;',
    '  --surface: #FFFFFF;',
    '  --cream: #F8EFE4;',
    '  --cream-hero: #F4E0CE;',
    '  --ink: #16211C;',
    '  --muted: #4E5D55;',
    '  --brand: #023422;',
    '  --brand-hover: #035237;',
    '  --gold: #CD953F;',
    '  --accent: #7A4E10;',
    '  --alert-bg: #FDF3DF;',
    '  --alert-ink: #7A4E10;',
    '  --alert-border: #9A6518;',
    '  --danger: #991B1B;',
    '  --danger-hover: #7F1D1D;',
    '  --ok-bg: #E8F1ED;',
    '  --ok-ink: #035237;',
    '  --idle-bg: #EDE7DD;',
    '  --idle-ink: #3F3A32;',
    '  --err-bg: #FDF2F2;',
    '  --err-ink: #991B1B;',
    '  --border: #E5DDD2;',
    '  --input-border: #6F6A62;',
    '}',
    '* { box-sizing: border-box; }',
    'html, body {',
    '  margin: 0;',
    '  padding: 0;',
    '  background: var(--canvas);',
    '  color: var(--ink);',
    '  font-family: system-ui, -apple-system, "Segoe UI", Roboto, sans-serif;',
    '  font-size: 0.9375rem;',
    '  line-height: 1.45;',
    '  overflow-x: hidden;',
    '}',
    'button, select, input[type="checkbox"], label[for] { cursor: pointer; }',
    'button:disabled, select:disabled { cursor: not-allowed; opacity: 0.6; }',
    'button:focus-visible, select:focus-visible, input:focus-visible {',
    '  outline: 2px solid var(--accent);',
    '  outline-offset: 2px;',
    '}',
    '.shell { padding: 12px 12px 20px; max-width: 100%; }',
    '.brand-bar {',
    '  display: flex;',
    '  align-items: center;',
    '  justify-content: space-between;',
    '  gap: 8px;',
    '  background: var(--brand);',
    '  border-bottom: 3px solid var(--gold);',
    '  border-radius: 8px;',
    '  padding: 12px;',
    '  margin-bottom: 12px;',
    '}',
    'h1 {',
    '  margin: 0;',
    '  font-family: Georgia, "Times New Roman", serif;',
    '  font-size: 1.15rem;',
    '  font-weight: 700;',
    '  color: var(--gold);',
    '  letter-spacing: 0.01em;',
    '}',
    '.sub { margin: 2px 0 0; font-size: 0.78rem; color: var(--cream-hero); }',
    '.badge { display: inline-flex; align-items: center; gap: 6px; padding: 4px 8px; border-radius: 4px; font-size: 0.75rem; font-weight: 700; white-space: nowrap; flex-shrink: 0; }',
    '.badge-dot { width: 7px; height: 7px; border-radius: 50%; background: currentColor; }',
    '.badge-idle { background: var(--idle-bg); color: var(--idle-ink); }',
    '.badge-active { background: var(--ok-bg); color: var(--ok-ink); }',
    '.badge-error { background: var(--err-bg); color: var(--err-ink); }',
    '.panel { background: var(--surface); border: 1px solid var(--border); border-radius: 8px; padding: 12px; margin-bottom: 12px; }',
    '.btn { display: inline-flex; align-items: center; justify-content: center; width: 100%; min-height: 44px; padding: 10px 12px; border-radius: 6px; font-size: 0.9rem; font-weight: 600; border: 1px solid transparent; transition: background-color 120ms ease, border-color 120ms ease; }',
    '.btn-primary { background: var(--brand); color: #FFFFFF; }',
    '.btn-primary:hover:not(:disabled) { background: var(--brand-hover); }',
    '.btn-primary:active:not(:disabled) { background: #012418; }',
    '.btn-stop { background: var(--danger); color: #FFFFFF; }',
    '.btn-stop:hover:not(:disabled) { background: var(--danger-hover); }',
    '.btn-stop:active:not(:disabled) { background: #651414; }',
    '.btn-secondary { background: var(--surface); color: var(--brand); border-color: var(--input-border); }',
    '.btn-secondary:hover:not(:disabled) { background: var(--cream); border-color: var(--brand); }',
    '.btn-secondary:active:not(:disabled) { background: var(--cream-hero); }',
    '.btn-row { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; margin-top: 8px; }',
    '.controls { display: flex; flex-direction: column; gap: 10px; margin-top: 12px; padding-top: 12px; border-top: 1px solid var(--border); }',
    '.check-row { display: flex; align-items: center; gap: 10px; min-height: 44px; padding: 4px 2px; font-size: 0.875rem; color: var(--ink); }',
    '.check-row input[type="checkbox"] { width: 20px; height: 20px; accent-color: var(--brand); flex-shrink: 0; }',
    '.field label { display: block; font-size: 0.8rem; font-weight: 600; color: var(--muted); margin-bottom: 4px; }',
    '.field select { width: 100%; min-height: 44px; padding: 8px 10px; border: 1px solid var(--input-border); border-radius: 6px; background: var(--surface); color: var(--ink); font-size: 0.875rem; }',
    '.alert-box { background: var(--alert-bg); color: var(--alert-ink); border: 1px solid var(--alert-border); border-left: 4px solid var(--alert-border); border-radius: 6px; padding: 10px 12px; margin-bottom: 12px; }',
    '.alert-title { margin: 0 0 4px; font-size: 0.875rem; font-weight: 700; }',
    '.alert-text { margin: 0 0 8px; font-size: 0.85rem; }',
    '.btn-alert { min-height: 44px; padding: 6px 10px; width: 100%; border-radius: 6px; border: 1px solid var(--alert-border); background: var(--surface); color: var(--alert-ink); font-size: 0.82rem; font-weight: 700; }',
    '.btn-alert:hover { background: var(--cream); }',
    '.stats { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; margin-bottom: 12px; }',
    '.stat { background: var(--surface); border: 1px solid var(--border); border-radius: 8px; padding: 10px; }',
    '.stat-primary { background: var(--brand); border-color: var(--brand); border-top: 3px solid var(--gold); }',
    '.stat-label { font-size: 0.75rem; color: var(--muted); display: block; }',
    '.stat-primary .stat-label { color: var(--cream-hero); }',
    '.stat-val { font-size: 1.25rem; font-weight: 700; color: var(--brand); font-variant-numeric: tabular-nums; }',
    '.stat-primary .stat-val { color: #FFFFFF; }',
    '.slip-divider { border: 0; border-top: 1px solid var(--border); margin: 12px 0; }',
    '.section-head { display: flex; align-items: baseline; justify-content: space-between; gap: 8px; margin-bottom: 8px; }',
    'h2 { margin: 0; font-size: 0.875rem; font-weight: 700; color: var(--brand); }',
    '.sync-time { font-size: 0.75rem; color: var(--muted); font-variant-numeric: tabular-nums; }',
    '.state-box { background: var(--surface); border: 1px solid var(--border); border-radius: 8px; padding: 12px; font-size: 0.84rem; color: var(--muted); }',
    '.state-error { background: var(--err-bg); color: var(--err-ink); border-color: var(--danger); }',
    '.order-list { list-style: none; margin: 0; padding: 0; display: flex; flex-direction: column; gap: 8px; }',
    '.order-item { background: var(--surface); border: 1px solid var(--border); border-radius: 6px; padding: 10px; }',
    '.order-item.is-new { border-left: 4px solid var(--alert-border); background: #FFFDF8; }',
    '.order-top { display: flex; justify-content: space-between; align-items: baseline; gap: 6px; }',
    '.order-name { font-weight: 700; font-size: 0.9rem; color: var(--ink); }',
    '.order-meta { font-size: 0.75rem; color: var(--muted); font-variant-numeric: tabular-nums; }',
    '.order-detail { margin: 4px 0 0; font-size: 0.82rem; color: var(--ink); overflow-wrap: anywhere; }',
    '.order-note { margin: 4px 0 0; font-size: 0.78rem; color: var(--muted); }',
    '.order-bottom { margin-top: 6px; display: flex; justify-content: space-between; font-size: 0.8rem; font-weight: 700; color: var(--brand-hover); font-variant-numeric: tabular-nums; }',
    'footer { margin-top: 14px; font-size: 0.76rem; color: var(--muted); }',
    '.hidden { display: none; }',
    '@media (prefers-reduced-motion: reduce) { * { transition: none !important; } }',
    '@media (max-width: 240px) { .btn-row, .stats { grid-template-columns: 1fr; } }',
    '</style>',
    '</head>',
    '<body>',
    '<div class="shell">',
    '  <header class="brand-bar">',
    '    <div>',
    '      <h1>Dago téa</h1>',
    '      <p class="sub">Monitor Suara Pesanan</p>',
    '    </div>',
    '    <span id="statusBadge" class="badge badge-idle" role="status" aria-live="polite">',
    '      <span class="badge-dot" aria-hidden="true"></span>',
    '      <span id="statusText">Nonaktif</span>',
    '    </span>',
    '  </header>',
    '  <main>',
    '    <section class="panel" aria-label="Kontrol monitor suara">',
    '      <button type="button" id="btnToggle" class="btn btn-primary">Aktifkan Monitor Suara</button>',
    '      <div class="btn-row">',
    '        <button type="button" id="btnTest" class="btn btn-secondary">Tes Bunyi</button>',
    '        <button type="button" id="btnRefresh" class="btn btn-secondary">Cek Sekarang</button>',
    '      </div>',
    '      <div class="controls">',
    '        <label class="check-row" for="chkVoice">',
    '          <input type="checkbox" id="chkVoice" checked>',
    '          <span>Bacakan nama pembeli</span>',
    '        </label>',
    '        <div class="field">',
    '          <label for="selVolume">Volume lonceng</label>',
    '          <select id="selVolume">',
    '            <option value="0.9">Kencang</option>',
    '            <option value="0.55" selected>Normal</option>',
    '            <option value="0.25">Pelan</option>',
    '          </select>',
    '        </div>',
    '      </div>',
    '    </section>',
    '    <div id="alertBox" class="alert-box hidden" role="alert" aria-live="assertive">',
    '      <p class="alert-title">Pesanan baru masuk</p>',
    '      <p id="alertText" class="alert-text"></p>',
    '      <button type="button" id="btnDismiss" class="btn-alert">Tandai Terbaca</button>',
    '    </div>',
    '    <section class="stats" aria-label="Ringkasan hari ini">',
    '      <div class="stat stat-primary">',
    '        <span class="stat-label">Order hari ini</span>',
    '        <span id="statTotal" class="stat-val">-</span>',
    '      </div>',
    '      <div class="stat">',
    '        <span class="stat-label">Belum dibungkus</span>',
    '        <span id="statPending" class="stat-val">-</span>',
    '      </div>',
    '    </section>',
    '    <hr class="slip-divider">',
    '    <section aria-label="Pesanan terbaru hari ini">',
    '      <div class="section-head">',
    '        <h2>Pesanan terbaru</h2>',
    '        <span id="syncTime" class="sync-time">Belum dicek</span>',
    '      </div>',
    '      <div id="loadingBox" class="state-box">Memuat data pesanan hari ini...</div>',
    '      <div id="errorBox" class="state-box state-error hidden">',
    '        <p id="errorText" style="margin:0 0 8px;"></p>',
    '        <button type="button" id="btnRetry" class="btn btn-secondary">Coba Ulang</button>',
    '      </div>',
    '      <div id="emptyBox" class="state-box hidden">Belum ada pesanan hari ini. Saat ada pesanan baru dari Form PO atau WA Manual, lonceng akan berbunyi di sini.</div>',
    '      <ul id="orderList" class="order-list hidden"></ul>',
    '    </section>',
    '  </main>',
    '  <footer>',
    '    Biarkan tab Google Sheets ini tetap terbuka agar bunyi tetap terdengar saat Anda membuka tab WA Web.',
    '  </footer>',
    '</div>',
    '<script>',
    '  var isRunning = false;',
    '  var pollTimer = null;',
    '  var isFetching = false;',
    '  var initialized = false;',
    '  var knownIds = {};',
    '  var newestIds = {};',
    '  var audioCtx = null;',
    '',
    '  var elBtnToggle = document.getElementById("btnToggle");',
    '  var elBtnTest = document.getElementById("btnTest");',
    '  var elBtnRefresh = document.getElementById("btnRefresh");',
    '  var elBtnRetry = document.getElementById("btnRetry");',
    '  var elBtnDismiss = document.getElementById("btnDismiss");',
    '  var elChkVoice = document.getElementById("chkVoice");',
    '  var elSelVolume = document.getElementById("selVolume");',
    '  var elBadge = document.getElementById("statusBadge");',
    '  var elStatusText = document.getElementById("statusText");',
    '  var elAlertBox = document.getElementById("alertBox");',
    '  var elAlertText = document.getElementById("alertText");',
    '  var elStatTotal = document.getElementById("statTotal");',
    '  var elStatPending = document.getElementById("statPending");',
    '  var elSyncTime = document.getElementById("syncTime");',
    '  var elLoading = document.getElementById("loadingBox");',
    '  var elError = document.getElementById("errorBox");',
    '  var elErrorText = document.getElementById("errorText");',
    '  var elEmpty = document.getElementById("emptyBox");',
    '  var elList = document.getElementById("orderList");',
    '',
    '  function ensureAudio() {',
    '    var Ctx = window.AudioContext || window.webkitAudioContext;',
    '    if (!Ctx) return null;',
    '    if (!audioCtx) audioCtx = new Ctx();',
    '    if (audioCtx.state === "suspended") audioCtx.resume();',
    '    return audioCtx;',
    '  }',
    '',
    '  function playChime() {',
    '    var ctx = ensureAudio();',
    '    if (!ctx) return;',
    '    var startNotes = function() {',
    '      var vol = parseFloat(elSelVolume.value) || 0.55;',
    '      var now = ctx.currentTime;',
    '      var notes = [',
    '        { f: 880, t: 0.0, d: 0.22 },',
    '        { f: 1174.66, t: 0.18, d: 0.32 },',
    '        { f: 880, t: 0.58, d: 0.22 },',
    '        { f: 1174.66, t: 0.76, d: 0.36 }',
    '      ];',
    '      for (var i = 0; i < notes.length; i++) {',
    '        var osc = ctx.createOscillator();',
    '        var gain = ctx.createGain();',
    '        osc.type = "triangle";',
    '        osc.frequency.setValueAtTime(notes[i].f, now + notes[i].t);',
    '        gain.gain.setValueAtTime(0.001, now + notes[i].t);',
    '        gain.gain.exponentialRampToValueAtTime(vol, now + notes[i].t + 0.02);',
    '        gain.gain.exponentialRampToValueAtTime(0.001, now + notes[i].t + notes[i].d);',
    '        osc.connect(gain);',
    '        gain.connect(ctx.destination);',
    '        osc.start(now + notes[i].t);',
    '        osc.stop(now + notes[i].t + notes[i].d + 0.02);',
    '      }',
    '    };',
    '    if (ctx.state === "suspended" && typeof ctx.resume === "function") {',
    '      ctx.resume().then(startNotes).catch(startNotes);',
    '    } else {',
    '      startNotes();',
    '    }',
    '  }',
    '',
    '  function speakOrder(text) {',
    '    if (!elChkVoice.checked || !window.speechSynthesis) return;',
    '    try {',
    '      if (typeof window.speechSynthesis.resume === "function") window.speechSynthesis.resume();',
    '      window.speechSynthesis.cancel();',
    '      var u = new SpeechSynthesisUtterance(text);',
    '      u.lang = "id-ID";',
    '      u.rate = 1.0;',
    '      u.volume = Math.min(1, (parseFloat(elSelVolume.value) || 0.55) + 0.2);',
    '      window.speechSynthesis.speak(u);',
    '    } catch (err) {}',
    '  }',
    '',
    '  function setBadge(kind, label) {',
    '    elBadge.className = "badge badge-" + kind;',
    '    elStatusText.textContent = label;',
    '  }',
    '',
    '  function formatRp(n) {',
    '    return "Rp" + (Number(n) || 0).toString().replace(/\\B(?=(\\d{3})+(?!\\d))/g, ".");',
    '  }',
    '',
    '  function renderOrders(data) {',
    '    elStatTotal.textContent = String(data.totalOrderHariIni);',
    '    elStatPending.textContent = String(data.totalBelumBungkus);',
    '    elSyncTime.textContent = "Cek " + data.jamCek;',
    '    elLoading.classList.add("hidden");',
    '    elError.classList.add("hidden");',
    '',
    '    var orders = data.orders || [];',
    '    if (orders.length === 0) {',
    '      elList.classList.add("hidden");',
    '      elEmpty.classList.remove("hidden");',
    '      return;',
    '    }',
    '',
    '    elEmpty.classList.add("hidden");',
    '    elList.classList.remove("hidden");',
    '    elList.innerHTML = "";',
    '    for (var i = 0; i < orders.length; i++) {',
    '      var o = orders[i];',
    '      var li = document.createElement("li");',
    '      li.className = "order-item" + (newestIds[o.id] ? " is-new" : "");',
    '',
    '      var top = document.createElement("div");',
    '      top.className = "order-top";',
    '      var name = document.createElement("span");',
    '      name.className = "order-name";',
    '      name.textContent = o.nama;',
    '      var meta = document.createElement("span");',
    '      meta.className = "order-meta";',
    '      meta.textContent = (o.jam || "-") + " | " + o.sumber;',
    '      top.appendChild(name);',
    '      top.appendChild(meta);',
    '      li.appendChild(top);',
    '',
    '      var det = document.createElement("p");',
    '      det.className = "order-detail";',
    '      det.textContent = o.detail || "Menu belum diisi";',
    '      li.appendChild(det);',
    '',
    '      if (o.catatan) {',
    '        var note = document.createElement("p");',
    '        note.className = "order-note";',
    '        note.textContent = "Catatan: " + o.catatan;',
    '        li.appendChild(note);',
    '      }',
    '',
    '      if (o.alamat) {',
    '        var addr = document.createElement("p");',
    '        addr.className = "order-note";',
    '        addr.textContent = "Alamat: " + o.alamat;',
    '        li.appendChild(addr);',
    '      }',
    '',
    '      var bot = document.createElement("div");',
    '      bot.className = "order-bottom";',
    '      var total = document.createElement("span");',
    '      total.textContent = formatRp(o.total);',
    '      var st = document.createElement("span");',
    '      st.textContent = o.dibungkus ? "Sudah dibungkus" : o.ambilAntar;',
    '      bot.appendChild(total);',
    '      bot.appendChild(st);',
    '      li.appendChild(bot);',
    '      elList.appendChild(li);',
    '    }',
    '  }',
    '',
    '  function pollOrders(showLoading) {',
    '    if (isFetching) return;',
    '    isFetching = true;',
    '    elBtnRefresh.disabled = true;',
    '    elBtnRefresh.textContent = "Memeriksa...";',
    '    if (showLoading) {',
    '      elLoading.classList.remove("hidden");',
    '      elError.classList.add("hidden");',
    '    }',
    '    google.script.run',
    '      .withSuccessHandler(function(data) {',
    '        isFetching = false;',
    '        elBtnRefresh.disabled = false;',
    '        elBtnRefresh.textContent = "Cek Sekarang";',
    '        if (isRunning) setBadge("active", "Aktif");',
    '',
    '        var orders = data.orders || [];',
    '        var allIds = data.allIds || [];',
    '        var fresh = [];',
    '        if (!initialized) {',
    '          for (var i = 0; i < allIds.length; i++) knownIds[allIds[i]] = true;',
    '          initialized = true;',
    '        } else {',
    '          for (var j = 0; j < orders.length; j++) {',
    '            if (!knownIds[orders[j].id]) {',
    '              knownIds[orders[j].id] = true;',
    '              newestIds[orders[j].id] = true;',
    '              fresh.push(orders[j]);',
    '            }',
    '          }',
    '          for (var k = 0; k < allIds.length; k++) knownIds[allIds[k]] = true;',
    '        }',
    '',
    '        renderOrders(data);',
    '',
    '        if (fresh.length > 0 && isRunning) {',
    '          playChime();',
    '          var first = fresh[0];',
    '          var summary = fresh.length === 1',
    '            ? first.nama + " (" + (first.detail || "pesanan baru") + ")"',
    '            : fresh.length + " pesanan baru, termasuk " + first.nama;',
    '          elAlertText.textContent = summary;',
    '          elAlertBox.classList.remove("hidden");',
    '          var speechText = fresh.length === 1',
    '            ? "Pesanan baru masuk dari " + first.nama',
    '            : fresh.length + " pesanan baru masuk di Dago Tea";',
    '          setTimeout(function() { speakOrder(speechText); }, 1150);',
    '        }',
    '      })',
    '      .withFailureHandler(function(err) {',
    '        isFetching = false;',
    '        elBtnRefresh.disabled = false;',
    '        elBtnRefresh.textContent = "Cek Sekarang";',
    '        elLoading.classList.add("hidden");',
    '        elErrorText.textContent = "Gagal membaca pesanan: " + (err && err.message ? err.message : "koneksi terputus") + ". Sistem akan mencoba lagi otomatis.";',
    '        elError.classList.remove("hidden");',
    '        setBadge("error", "Gangguan");',
    '      })',
    '      .cekPesananTerbaru();',
    '  }',
    '',
    '  function startMonitor() {',
    '    ensureAudio();',
    '    isRunning = true;',
    '    elBtnToggle.textContent = "Jeda Monitor Suara";',
    '    elBtnToggle.className = "btn btn-stop";',
    '    setBadge("active", "Aktif");',
    '    playChime();',
    '    pollOrders(false);',
    '    if (pollTimer) clearInterval(pollTimer);',
    '    pollTimer = setInterval(function() { pollOrders(false); }, 4000);',
    '  }',
    '',
    '  function stopMonitor() {',
    '    isRunning = false;',
    '    if (pollTimer) { clearInterval(pollTimer); pollTimer = null; }',
    '    if (window.speechSynthesis) window.speechSynthesis.cancel();',
    '    elBtnToggle.textContent = "Aktifkan Monitor Suara";',
    '    elBtnToggle.className = "btn btn-primary";',
    '    setBadge("idle", "Nonaktif");',
    '  }',
    '',
    '  elBtnToggle.addEventListener("click", function() { if (isRunning) stopMonitor(); else startMonitor(); });',
    '  elBtnTest.addEventListener("click", function() {',
    '    playChime();',
    '    setTimeout(function() { speakOrder("Tes notifikasi suara Dago Tea aktif"); }, 1150);',
    '  });',
    '  elBtnRefresh.addEventListener("click", function() { pollOrders(false); });',
    '  elBtnRetry.addEventListener("click", function() { pollOrders(true); });',
    '  elBtnDismiss.addEventListener("click", function() {',
    '    elAlertBox.classList.add("hidden");',
    '    newestIds = {};',
    '    var items = elList.querySelectorAll(".is-new");',
    '    for (var i = 0; i < items.length; i++) items[i].classList.remove("is-new");',
    '  });',
    '  document.addEventListener("keydown", function(ev) {',
    '    if (ev.key === "Escape" && !elAlertBox.classList.contains("hidden")) elBtnDismiss.click();',
    '  });',
    '',
    '  pollOrders(true);',
    '</script>',
    '</body>',
    '</html>'
  ].join('\n');
}

// Fungsi bantu sinkronisasi dapur (Opsi B) dan pengarsipan per 5 kategori.
function sinkronStatusBungkusKePesanan_(ss, dapurSheet, idOrder) {
  var lastRow = dapurSheet.getLastRow();
  if (lastRow < 6) return;
  var rows = dapurSheet.getRange(6, 4, lastRow - 5, 9).getValues();
  var found = 0;
  var allReady = true;
  for (var i = 0; i < rows.length; i++) {
    if (parseInt(rows[i][0], 10) === idOrder && String(rows[i][4] || '').trim() !== '') {
      found++;
      if (rows[i][8] !== true) allReady = false;
    }
  }
  if (found > 0) {
    var pesananSheet = ss.getSheetByName('Pesanan Harian');
    if (pesananSheet) pesananSheet.getRange(idOrder, 13).setValue(allReady);
  }
}

function setSemuaItemDapur_(ss, idOrder, isReady) {
  var dapurSheet = ss.getSheetByName('Rekap Dapur');
  if (!dapurSheet) return;
  var lastRow = dapurSheet.getLastRow();
  if (lastRow < 6) return;
  var rows = dapurSheet.getRange(6, 4, lastRow - 5, 9).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (parseInt(rows[i][0], 10) === idOrder && String(rows[i][4] || '').trim() !== '') {
      dapurSheet.getRange(6 + i, 12).setValue(isReady);
    }
  }
}

function togglePO_(isOpen, silent) {
  var ss = bukaSpreadsheetPos_();
  var menuSheet = ss.getSheetByName('Menu Hari Ini');
  if (!menuSheet) return;
  menuSheet.getRange('H3').setValue(isOpen ? 'BUKA' : 'TUTUP');
  if (!silent) {
    SpreadsheetApp.getUi().alert('Status PO sekarang: ' + (isOpen ? 'BUKA (menerima pesanan)' : 'TUTUP'));
  }
}

function arsipkanHariIniInternal_(ss, optionalDateIso) {
  var tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  var now = new Date();
  var todayKey = optionalDateIso || Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  var jamSimpan = Utilities.formatDate(now, tz, 'HH:mm');

  var pesananSheet = ss.getSheetByName('Pesanan Harian');
  var dapurSheet = ss.getSheetByName('Rekap Dapur');
  var menuSheet = ss.getSheetByName('Menu Hari Ini');
  var arsipSheet = ss.getSheetByName('Arsip Penjualan') || ss.insertSheet('Arsip Penjualan');

  var menuRows = menuSheet ? menuSheet.getRange('D10:H109').getValues() : [];
  var codeByName = {};
  for (var mn = 0; mn < menuRows.length; mn++) {
    var mnCode = String(menuRows[mn][0] || '').trim();
    var mnName = String(menuRows[mn][3] || '').trim().toLowerCase();
    if (mnCode && mnName) codeByName[mnName] = mnCode;
  }

  // 1. Kumpulkan HANYA pesanan pada tanggal hari ini (non-kumulatif)
  var totalTransaksi = 0;
  var totalOmzet = 0;
  var todayRowMap = {};
  var todayOrders = [];
  var lastPesanan = pesananSheet ? pesananSheet.getLastRow() : 0;
  if (lastPesanan >= 2) {
    var pData = pesananSheet.getRange(2, 4, lastPesanan - 1, 11).getValues();
    for (var i = 0; i < pData.length; i++) {
      var nama = String(pData[i][2] || '').trim();
      if (!nama) continue;
      var tgl = pData[i][0];
      var rowKey = parseDateMatchKey_(tgl, tz).iso;
      if (rowKey !== todayKey) continue;
      var rowNum = i + 2;
      totalTransaksi++;
      totalOmzet += Number(pData[i][8]) || 0;
      todayRowMap[rowNum] = true;
      todayOrders.push({ rowNum: rowNum, detail: String(pData[i][4] || '') });
    }
  }

  // 2. Hitung porsi terjual per kode HANYA untuk ID Order hari ini (tidak ikut hari sebelumnya)
  var qtyByCode = {};
  var countedOrderIds = {};
  var totalPorsi = 0;
  var lastDapur = dapurSheet ? dapurSheet.getLastRow() : 0;
  if (lastDapur >= 6) {
    var dData = dapurSheet.getRange(6, 4, lastDapur - 5, 5).getValues();
    for (var d = 0; d < dData.length; d++) {
      var ordId = Number(dData[d][0]) || 0;
      if (!todayRowMap[ordId]) continue;
      var code = String(dData[d][1] || '').trim();
      var q = Number(dData[d][3]) || 0;
      if (code && q > 0) {
        countedOrderIds[ordId] = true;
        qtyByCode[code] = Math.round(((qtyByCode[code] || 0) + q) * 100) / 100;
        totalPorsi = Math.round((totalPorsi + q) * 100) / 100;
      }
    }
  }

  // Fallback: jika ada pesanan hari ini yang sudah tidak ada di Rekap Dapur (misal setelah Reset Dapur),
  // tetap baca rincian itemnya langsung dari kolom Detail Pesanan hari ini (aman untuk catatan per menu [...]).
  for (var o = 0; o < todayOrders.length; o++) {
    var ord = todayOrders[o];
    if (countedOrderIds[ord.rowNum] || !ord.detail) continue;
    var parts = splitDetailParts_(ord.detail);
    for (var p = 0; p < parts.length; p++) {
      var mMatch = parts[p].trim().match(/^(\d+(?:[.,]\d+)?)\s*x\s+(.+?)(?:\s*\[[^\]]*\])?$/i);
      if (!mMatch) continue;
      var pq = parseFloat(mMatch[1].replace(',', '.')) || 0;
      var pCode = codeByName[mMatch[2].trim().toLowerCase()];
      if (pCode && pq > 0) {
        qtyByCode[pCode] = Math.round(((qtyByCode[pCode] || 0) + pq) * 100) / 100;
        totalPorsi = Math.round((totalPorsi + pq) * 100) / 100;
      }
    }
  }

  var cats = ['Menu Sarapan', 'Menu Utama', 'Lauk & Tambahan', 'Menu Sayuran', 'Paket Spesial'];
  var linesByCat = {};
  for (var c = 0; c < cats.length; c++) linesByCat[cats[c]] = [];

  for (var m = 0; m < menuRows.length; m++) {
    var mCode = String(menuRows[m][0] || '').trim();
    var mKat = String(menuRows[m][2] || '').trim();
    var mNama = String(menuRows[m][3] || '').trim();
    var mHarga = Number(menuRows[m][4]) || 0;
    var sold = qtyByCode[mCode] || 0;
    if (sold > 0 && linesByCat[mKat]) {
      linesByCat[mKat].push('- ' + mNama + ' (' + formatK_(mHarga) + '): ' + sold);
    }
  }

  var arsipRow = [
    todayKey,
    linesByCat['Menu Sarapan'].join('\n') || '(0 terjual)',
    linesByCat['Menu Utama'].join('\n') || '(0 terjual)',
    linesByCat['Lauk & Tambahan'].join('\n') || '(0 terjual)',
    linesByCat['Menu Sayuran'].join('\n') || '(0 terjual)',
    linesByCat['Paket Spesial'].join('\n') || '(0 terjual)',
    totalTransaksi,
    totalPorsi,
    totalOmzet,
    'Tersimpan (' + jamSimpan + ')'
  ];

  var arsipLast = arsipSheet.getLastRow();
  var targetRow = Math.max(4, arsipLast + 1);
  if (arsipLast >= 4) {
    var tglCols = arsipSheet.getRange(4, 4, arsipLast - 3, 1).getValues();
    for (var a = 0; a < tglCols.length; a++) {
      var val = tglCols[a][0];
      var key = parseDateMatchKey_(val, tz).iso;
      if (key === todayKey || !String(val || '').trim()) {
        targetRow = a + 4;
        break;
      }
    }
  }

  arsipSheet.getRange(targetRow, 4, 1, 10).setValues([arsipRow]);
  return { totalTransaksi: totalTransaksi, totalPorsi: totalPorsi, totalOmzet: totalOmzet };
}

function bacaMenuMap_(ss) {
  var menuSheet = ss.getSheetByName('Menu Hari Ini');
  var rows = menuSheet.getRange('D10:H109').getValues();
  var map = {};
  for (var i = 0; i < rows.length; i++) {
    var code = String(rows[i][0] || '').trim();
    if (!code) continue;
    map[code] = {
      kategori: String(rows[i][2] || 'Menu Utama').trim(),
      nama: String(rows[i][3] || '').trim(),
      harga: Number(rows[i][4]) || 0
    };
  }
  return map;
}

function formatRibuan_(angka) {
  return (Number(angka) || 0).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

function formatK_(harga) {
  var n = Number(harga) || 0;
  if (n % 1000 === 0) return (n / 1000) + 'k';
  return (n / 1000).toFixed(1).replace(/\.0$/, '') + 'k';
}

// Ambil gambar QRIS dari DAGO TEA/Payment; fallback cari gambar pertama di folder Payment jika file diganti.
function ambilGambarQris_() {
  var qrisFileId = 'YOUR_QRIS_DRIVE_FILE_ID';
  var paymentFolderId = 'YOUR_PAYMENT_DRIVE_FOLDER_ID';
  var lastError = '';
  try {
    var file = DriveApp.getFileById(qrisFileId);
    if (!file.isTrashed()) {
      return { blob: file.getBlob(), fileId: file.getId(), error: '' };
    }
  } catch (err) {
    lastError = String(err && err.message ? err.message : err);
    if (lastError.toLowerCase().indexOf('permission') !== -1) {
      return { blob: null, fileId: qrisFileId, error: lastError };
    }
  }
  try {
    var folder = DriveApp.getFolderById(paymentFolderId);
    var files = folder.getFiles();
    while (files.hasNext()) {
      var f = files.next();
      if (String(f.getMimeType()).indexOf('image/') === 0) {
        return { blob: f.getBlob(), fileId: f.getId(), error: '' };
      }
    }
  } catch (err2) {
    lastError = String(err2 && err2.message ? err2.message : err2);
  }
  return { blob: null, fileId: qrisFileId, error: lastError || 'File gambar tidak ditemukan di folder Payment' };
}

// Pasang logo resmi Dago Tea (1.png), badge Halal (9.png), dan tombol klik aksi 1-6 di semua sheet.
function pasangLogoDanTombolSemuaSheet() {
  if (typeof ScriptApp.requireAllScopes === 'function') {
    ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Pasang logo resmi & badge Halal di Sidebar Kiri pada SEMUA 8 sheet
  var logoBlob = DriveApp.getFileById('YOUR_LOGO_DRIVE_FILE_ID').getBlob();
  var halalBlob = DriveApp.getFileById('YOUR_HALAL_DRIVE_FILE_ID').getBlob();

  var logoImg = SpreadsheetApp.newCellImage()
    .setSourceUrl('data:' + logoBlob.getContentType() + ';base64,' + Utilities.base64Encode(logoBlob.getBytes()))
    .setAltTextTitle('Logo Dago Téa')
    .setAltTextDescription('Logo resmi Dago Téa')
    .build();

  var halalImg = SpreadsheetApp.newCellImage()
    .setSourceUrl('data:' + halalBlob.getContentType() + ';base64,' + Utilities.base64Encode(halalBlob.getBytes()))
    .setAltTextTitle('Halal Indonesia ID00000000000000000')
    .setAltTextDescription('Sertifikat Halal Indonesia Dago Téa')
    .build();

  var sidebarLogoTargets = [
    { name: 'Dashboard',     logoCell: 'B1', halalCell: 'B26' },
    { name: 'Menu Hari Ini', logoCell: 'B1', halalCell: 'B26' },
    { name: 'Bank Menu',     logoCell: 'B1', halalCell: 'B26' },
    { name: 'Pesanan Harian',       logoCell: 'B1', halalCell: 'B26' },
    { name: 'Input Pesanan', logoCell: 'B1', halalCell: 'B26' },
    { name: 'Rekap Dapur',   logoCell: 'B1', halalCell: 'B26' },
    { name: 'Rekapitulasi Masakan Harian',   logoCell: 'B1', halalCell: 'B26' },
    { name: 'Omzet',  logoCell: 'B1', halalCell: 'B26' },
    { name: 'Arsip Penjualan',    logoCell: 'B1', halalCell: 'B26' },
    { name: 'Panduan',       logoCell: 'B1', halalCell: 'B26' }
  ];
  for (var t = 0; t < sidebarLogoTargets.length; t++) {
    var shLogo = ss.getSheetByName(sidebarLogoTargets[t].name);
    if (!shLogo) continue;
    shLogo.getRange(sidebarLogoTargets[t].logoCell).setValue(logoImg);
    shLogo.getRange(sidebarLogoTargets[t].halalCell).setValue(halalImg);
  }
  var dash = ss.getSheetByName('Dashboard');
  if (dash) dash.getRange('M2').clearContent();

  // 2. Muat 10 tombol navigasi sidebar kiri & tombol aksi (Menu 1-6 + Input Manual) dari folder Design Asset / POS Buttons
  var navDefs = [
    { sheet: 'Dashboard',                   label: 'Dashboard',                    row: 5,  h: 26, oy: 3, rowH: 32, id: 'YOUR_BTN_DASHBOARD_FILE_ID', fn: 'navDashboard' },
    { sheet: 'Menu Hari Ini',               label: 'Menu Hari Ini',                row: 6,  h: 26, oy: 3, rowH: 32, id: 'YOUR_BTN_MENU_HARI_INI_FILE_ID', fn: 'navMenuHariIni' },
    { sheet: 'Input Pesanan',               label: 'Input Pesanan',                row: 7,  h: 26, oy: 3, rowH: 32, id: 'YOUR_BTN_INPUT_PESANAN_FILE_ID', fn: 'navInputPesanan' },
    { sheet: 'Bank Menu',                   label: 'Bank Menu',                    row: 9,  h: 26, oy: 3, rowH: 32, id: 'YOUR_BTN_BANK_MENU_FILE_ID', fn: 'navBankMenu' },
    { sheet: 'Rekap Dapur',                 label: 'Rekap Dapur',                  row: 10, h: 26, oy: 3, rowH: 32, id: 'YOUR_BTN_REKAP_DAPUR_FILE_ID', fn: 'navRekapDapur' },
    { sheet: 'Pesanan Harian',              label: 'Pesanan Harian',               row: 11, h: 26, oy: 3, rowH: 32, id: 'YOUR_BTN_PESANAN_HARIAN_FILE_ID', fn: 'navPesanan' },
    { sheet: 'Rekapitulasi Masakan Harian', label: 'Rekapitulasi\nMasakan Harian', row: 13, h: 34, oy: 2, rowH: 38, id: 'YOUR_BTN_REKAP_MASAKAN_FILE_ID', fn: 'navTotalMasak' },
    { sheet: 'Omzet',                       label: 'Omzet',                        row: 14, h: 26, oy: 3, rowH: 32, id: 'YOUR_BTN_OMZET_FILE_ID', fn: 'navOmzetKasbon' },
    { sheet: 'Arsip Penjualan',             label: 'Arsip Penjualan',              row: 15, h: 26, oy: 3, rowH: 32, id: 'YOUR_BTN_ARSIP_FILE_ID', fn: 'navArsipMenu' },
    { sheet: 'Panduan',                     label: 'Panduan',                      row: 17, h: 26, oy: 3, rowH: 32, id: 'YOUR_BTN_PANDUAN_FILE_ID', fn: 'navPanduan' }
  ];
  var navBlobs = {};
  for (var nb = 0; nb < navDefs.length; nb++) {
    navBlobs[navDefs[nb].sheet] = DriveApp.getFileById(navDefs[nb].id).getBlob();
  }

  var btnDefs = {
    updateForm:    { id: 'YOUR_ACT_UPDATE_FORM_FILE_ID', fn: 'syncFormMenu', alt: '1. Update Form PO' },
    bukaPO:        { id: 'YOUR_ACT_BUKA_PO_FILE_ID', fn: 'bukaPO', alt: '2. Buka PO' },
    tutupPO:       { id: 'YOUR_ACT_TUTUP_PO_FILE_ID', fn: 'tutupPO', alt: '3. Tutup PO & Arsip' },
    simpanArsip:   { id: 'YOUR_ACT_SIMPAN_ARSIP_FILE_ID', fn: 'arsipkanHariIni', alt: '4. Simpan Arsip' },
    resetDapur:    { id: 'YOUR_ACT_RESET_DAPUR_FILE_ID', fn: 'resetDapurHariBaru', alt: '5. Reset Dapur' },
    suara:         { id: 'YOUR_ACT_SUARA_FILE_ID', fn: 'bukaMonitorSuara', alt: '6. Monitor Suara' },
    simpanManual:  { id: 'YOUR_ACT_SIMPAN_MANUAL_FILE_ID', fn: 'simpanPesananManual', alt: 'Simpan Pesanan Manual' },
    bersihkanForm: { id: 'YOUR_ACT_BERSIHKAN_FORM_FILE_ID', fn: 'resetFormInputManual', alt: 'Bersihkan Form Input' }
  };

  var blobs = {};
  var keys = Object.keys(btnDefs);
  for (var k = 0; k < keys.length; k++) {
    blobs[keys[k]] = DriveApp.getFileById(btnDefs[keys[k]].id).getBlob();
  }

  // 3. Peta penempatan tombol kontekstual per sheet (selaras dengan grid seragam 1.302px semua 9 sheet)
  var placements = {
    'Dashboard': [
      { key: 'updateForm',  col: 14, row: 3, ox: 16, oy: 8,   w: 216, h: 36 },
      { key: 'bukaPO',      col: 14, row: 3, ox: 16, oy: 51,  w: 216, h: 36 },
      { key: 'tutupPO',     col: 14, row: 3, ox: 16, oy: 94,  w: 216, h: 36 },
      { key: 'simpanArsip', col: 14, row: 3, ox: 16, oy: 137, w: 216, h: 36 },
      { key: 'resetDapur',  col: 14, row: 3, ox: 16, oy: 180, w: 216, h: 36 },
      { key: 'suara',       col: 14, row: 3, ox: 16, oy: 223, w: 216, h: 36 }
    ],
    'Menu Hari Ini': [
      { key: 'updateForm', col: 14, row: 3, ox: 12, oy: 8,  w: 188, h: 36 },
      { key: 'bukaPO',     col: 14, row: 3, ox: 12, oy: 51, w: 188, h: 36 },
      { key: 'tutupPO',    col: 14, row: 3, ox: 12, oy: 94, w: 188, h: 36 }
    ],
    'Pesanan Harian': [
      { key: 'suara',   col: 17, row: 3, ox: 8, oy: 14,  w: 174, h: 36 },
      { key: 'bukaPO',  col: 17, row: 3, ox: 8, oy: 62,  w: 174, h: 36 },
      { key: 'tutupPO', col: 17, row: 3, ox: 8, oy: 110, w: 174, h: 36 }
    ],
    'Input Pesanan': [
      { key: 'simpanManual',  col: 11, row: 6, ox: 16, oy: 24, w: 216, h: 38 },
      { key: 'bersihkanForm', col: 11, row: 6, ox: 16, oy: 82, w: 216, h: 38 }
    ],
    'Rekap Dapur': [
      { key: 'resetDapur', col: 9,  row: 3, ox: 6,  oy: 4, w: 176, h: 34 },
      { key: 'suara',      col: 11, row: 3, ox: 16, oy: 4, w: 176, h: 34 }
    ],
    'Rekapitulasi Masakan Harian': [
      { key: 'resetDapur', col: 8, row: 3, ox: 6, oy: 4, w: 184, h: 34 }
    ],
    'Omzet': [
      { key: 'simpanArsip', col: 8, row: 7, ox: 59, oy: 18, w: 196, h: 36 },
      { key: 'tutupPO',     col: 8, row: 7, ox: 59, oy: 70, w: 196, h: 36 }
    ],
    'Arsip Penjualan': [
      { key: 'simpanArsip', col: 15, row: 3, ox: 8, oy: 22, w: 174, h: 36 },
      { key: 'tutupPO',     col: 15, row: 3, ox: 8, oy: 74, w: 174, h: 36 }
    ],
    'Bank Menu': [],
    'Panduan': []
  };

  var totalNav = 0;
  var totalAksi = 0;
  var allSheets = ['Dashboard', 'Menu Hari Ini', 'Input Pesanan', 'Bank Menu', 'Rekap Dapur', 'Pesanan Harian', 'Rekapitulasi Masakan Harian', 'Omzet', 'Arsip Penjualan', 'Panduan'];

  for (var s = 0; s < allSheets.length; s++) {
    var sName = allSheets[s];
    var sheet = ss.getSheetByName(sName);
    if (!sheet) continue;

    // Bersihkan tombol gambar lama agar tidak menumpuk jika dijalankan ulang.
    var oldImgs = sheet.getImages();
    for (var o = 0; o < oldImgs.length; o++) {
      oldImgs[o].remove();
    }

    // Pasang 9 tombol navigasi 1-klik di Sidebar Kiri pada posisi baris seragam di semua 10 sheet.
    for (var n = 0; n < navDefs.length; n++) {
      var nd = navDefs[n];
      var rPos = nd.row;
      var targetH = nd.rowH || 32;
      if (sheet.getRowHeight(rPos) !== targetH) {
        sheet.setRowHeight(rPos, targetH);
      }
      if (nd.sheet === sName) {
        sheet.getRange(rPos, 2).setValue(nd.label);
      } else {
        sheet.getRange(rPos, 2).clearContent();
        var navImg = sheet.insertImage(navBlobs[nd.sheet], 2, rPos, 5, nd.oy || 3);
        navImg.setWidth(158).setHeight(nd.h || 26);
        navImg.setAltTextTitle('Buka ' + nd.sheet);
        navImg.assignScript(nd.fn);
        totalNav++;
      }
    }

    // Pasang tombol aksi kontekstual (Menu 1-6 & tombol form input manual).
    var list = placements[sName] || [];
    for (var i = 0; i < list.length; i++) {
      var p = list[i];
      var def = btnDefs[p.key];
      var img = sheet.insertImage(blobs[p.key], p.col, p.row, p.ox, p.oy);
      img.setWidth(p.w).setHeight(p.h);
      img.setAltTextTitle(def.alt);
      img.assignScript(def.fn);
      totalAksi++;
    }
  }

  SpreadsheetApp.getUi().alert(
    'Selesai! Terpasang di semua 10 sheet:\n' +
    '- Logo resmi Dago Téa & badge Halal Indonesia\n' +
    '- ' + totalNav + ' tombol navigasi 1-klik di Sidebar Kiri (tanpa popup)\n' +
    '- ' + totalAksi + ' tombol aksi cepat (Menu 1-6 & Input Pesanan Manual)\n\n' +
    'Sekarang klik 1 kali menu mana saja di Sidebar Kiri untuk langsung berpindah sheet!'
  );
}

// Alias agar panggilan lama tetap kompatibel.
function pasangLogoDashboard() {
  pasangLogoDanTombolSemuaSheet();
}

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

function htmlPosWebApp_() {
  return [
    "<!DOCTYPE html>",
    "<html lang=\"id\" data-theme=\"light\">",
    "<head>",
    "  <meta charset=\"UTF-8\">",
    "  <meta name=\"viewport\" content=\"width=device-width, initial-scale=1, viewport-fit=cover\">",
    "  <title>Dago Téa POS · Aplikasi Kasir &amp; Dapur</title>",
    "  <link rel=\"preconnect\" href=\"https://fonts.googleapis.com\">",
    "  <link rel=\"preconnect\" href=\"https://fonts.gstatic.com\" crossorigin>",
    "  <link href=\"https://fonts.googleapis.com/css2?family=Geist:wght@400;500;600;700&family=Geist+Mono:wght@400;500;600;700&display=swap\" rel=\"stylesheet\">",
    "  <style>",
    "    /* =========================================================================",
    "       DAGO TEA POS REDESIGN V2: TWO LAYER TOKEN SYSTEM (LIGHT & DARK)",
    "       Two-layer design token system (Light & Dark themes)",
    "       ========================================================================= */",
    "    :root {",
    "      /* Fixed Spacing Scale */",
    "      --sp-0: 0px;",
    "      --sp-25: 2px;",
    "      --sp-50: 4px;",
    "      --sp-75: 8px;",
    "      --sp-100: 12px;",
    "      --sp-200: 16px;",
    "      --sp-300: 24px;",
    "      --sp-400: 32px;",
    "      --sp-500: 40px;",
    "      --sp-600: 48px;",
    "",
    "      /* Fixed Radius Scale (Tailwind) */",
    "      --r-0: 0px;",
    "      --r-2: 2px;",
    "      --r-4: 4px;",
    "      --r-6: 6px;",
    "      --r-8: 8px;",
    "      --r-12: 12px;",
    "      --r-16: 16px;",
    "      --r-24: 24px;",
    "      --r-full: 9999px;",
    "",
    "      /* Motion: Weighted deceleration (never under 200ms) */",
    "      --ease-out: cubic-bezier(0.22, 1, 0.36, 1);",
    "      --dur-hover: 300ms;",
    "      --dur-layout: 500ms;",
    "",
    "      /* Typography */",
    "      --font-sans: 'Geist', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;",
    "      --font-mono: 'Geist Mono', ui-monospace, SFMono-Regular, Menlo, monospace;",
    "",
    "      /* Core Colors */",
    "      --core-primary-50: #ECF6F1;",
    "      --core-primary-150: #CFE8DC;",
    "      --core-primary-400: #2E8B64;",
    "      --core-primary-500: #046B48;",
    "      --core-primary-600: #03593C;",
    "      --core-primary-700: #034B32;",
    "      --core-primary-800: #023B27;",
    "",
    "      --core-accent-500: #C89F52;",
    "",
    "      --core-gray-00: #FFFFFF;",
    "      --core-gray-50: #FAF7F2;",
    "      --core-gray-150: #EAE3D7;",
    "      --core-gray-200: #E1DCD3;",
    "      --core-gray-300: #C7C1B6;",
    "      --core-gray-500: #66706A;",
    "      --core-gray-600: #4C5550;",
    "      --core-gray-750: #313131;",
    "      --core-gray-800: #272727;",
    "      --core-gray-850: #1F1F1F;",
    "      --core-gray-870: #181818;",
    "",
    "      --core-red-50: #FDF2F2;",
    "      --core-red-700: #991B1B;",
    "      --core-red-800: #7F1D1D;",
    "",
    "      --core-green-50: #EEF9F2;",
    "      --core-green-700: #0F5835;",
    "",
    "      --core-yellow-50: #FDF8EB;",
    "      --core-yellow-100: #FAEDC8;",
    "      --core-yellow-300: #DFB55B;",
    "      --core-yellow-800: #63460D;",
    "",
    "      --sidebar-w: 248px;",
    "      --topbar-h: 72px;",
    "      --bottomnav-h: 64px;",
    "    }",
    "",
    "    /* Layer 2: Semantic Color System (Light Mode) */",
    "    :root,",
    "    [data-theme=\"light\"] {",
    "      --surface-primary: var(--core-gray-50);",
    "      --surface-primary-subtle: #EDF3EF;",
    "      --surface-primary-hover: var(--core-gray-150);",
    "      --surface-secondary: var(--core-gray-00);",
    "      --surface-secondary-hover: #F5F2EC;",
    "      --surface-info-subtle: var(--core-primary-50);",
    "      --surface-success-subtle: var(--core-green-50);",
    "      --surface-warning-subtle: var(--core-yellow-50);",
    "      --surface-error-subtle: var(--core-red-50);",
    "      --surface-accent: var(--core-accent-500);",
    "",
    "      --border-primary: var(--core-gray-200);",
    "      --border-tertiary: var(--core-gray-300);",
    "      --border-action-primary: var(--core-primary-600);",
    "      --border-action-secondary: var(--core-gray-300);",
    "      --border-success: #9AD4B3;",
    "      --border-warning: var(--core-yellow-300);",
    "      --border-error: #E5A0A0;",
    "",
    "      --action-primary: var(--core-primary-700);",
    "      --action-primary-hover: var(--core-primary-600);",
    "      --action-primary-click: var(--core-primary-800);",
    "      --action-primary-sub: #065E40;",
    "      --action-warning: var(--core-yellow-100);",
    "      --action-warning-hover: #F3DFA8;",
    "      --action-error: var(--core-red-700);",
    "      --action-error-hover: var(--core-red-800);",
    "",
    "      --text-primary: var(--core-gray-870);",
    "      --text-secondary: var(--core-gray-600);",
    "      --text-tertiary: var(--core-gray-500);",
    "      --text-inverted: #F7F8F7;",
    "      --text-info: var(--core-primary-700);",
    "      --text-success: var(--core-green-700);",
    "      --text-warning: var(--core-yellow-800);",
    "      --text-error: var(--core-red-700);",
    "",
    "      --icon-default: var(--core-gray-870);",
    "      --icon-secondary: var(--core-gray-600);",
    "      --icon-subtle: var(--core-gray-500);",
    "      --icon-info: var(--core-primary-700);",
    "      --icon-success: var(--core-green-700);",
    "      --icon-warning: var(--core-yellow-800);",
    "      --icon-error: var(--core-red-700);",
    "      --icon-inverted: #F7F8F7;",
    "      --overlay-md: rgba(24, 24, 24, 0.45);",
    "",
    "      /* Legacy semantic aliases for full 10-module parity */",
    "      --emerald-900: var(--text-info);",
    "      --emerald-800: var(--action-primary-hover);",
    "      --gold-accent: var(--surface-accent);",
    "      --gold-light: var(--action-warning);",
    "      --gold-text: var(--text-warning);",
    "      --canvas: var(--surface-primary);",
    "      --surface: var(--surface-secondary);",
    "      --mint-bg: var(--surface-info-subtle);",
    "      --mint-border: var(--border-primary);",
    "      --cream-bg: var(--surface-warning-subtle);",
    "      --cream-border: var(--border-warning);",
    "      --success-bg: var(--surface-success-subtle);",
    "      --success-border: var(--border-success);",
    "      --success-text: var(--text-success);",
    "      --danger-bg: var(--surface-error-subtle);",
    "      --danger-border: var(--border-error);",
    "      --danger-text: var(--text-error);",
    "      --ink: var(--text-primary);",
    "      --muted: var(--text-secondary);",
    "      --border: var(--border-primary);",
    "      --input-border: var(--border-tertiary);",
    "      --btn-border: var(--border-primary);",
    "    }",
    "",
    "    /* Layer 2: Semantic Color System (Dark Mode: only allowed dark hexes) */",
    "    [data-theme=\"dark\"] {",
    "      --surface-primary: #181818;",
    "      --surface-primary-subtle: #1F1F1F;",
    "      --surface-primary-hover: #272727;",
    "      --surface-secondary: #272727;",
    "      --surface-secondary-hover: #313131;",
    "      --surface-info-subtle: #163327;",
    "      --surface-success-subtle: #163022;",
    "      --surface-warning-subtle: #332914;",
    "      --surface-error-subtle: #3A1B1B;",
    "      --surface-accent: var(--core-accent-500);",
    "",
    "      --border-primary: #313131;",
    "      --border-tertiary: #464B48;",
    "      --border-action-primary: #3DA67B;",
    "      --border-action-secondary: #464B48;",
    "      --border-success: #2C7A52;",
    "      --border-warning: #8A6A28;",
    "      --border-error: #A63C3C;",
    "",
    "      --action-primary: #066343;",
    "      --action-primary-hover: #087A53;",
    "      --action-primary-click: #044D34;",
    "      --action-primary-sub: #044B33;",
    "      --action-warning: #DFB55B;",
    "      --action-warning-hover: #EBC674;",
    "      --action-error: #A82626;",
    "      --action-error-hover: #C23131;",
    "",
    "      --text-primary: #F7F8F7;",
    "      --text-secondary: #C5CCC8;",
    "      --text-tertiary: #969E99;",
    "      --text-inverted: #F7F8F7;",
    "      --text-info: #6AD2A5;",
    "      --text-success: #6FD99F;",
    "      --text-warning: #F2CB78;",
    "      --text-error: #F28B8B;",
    "",
    "      --icon-default: #F7F8F7;",
    "      --icon-secondary: #C5CCC8;",
    "      --icon-subtle: #969E99;",
    "      --icon-info: #6AD2A5;",
    "      --icon-success: #6FD99F;",
    "      --icon-warning: #F2CB78;",
    "      --icon-error: #F28B8B;",
    "      --icon-inverted: #F7F8F7;",
    "      --overlay-md: rgba(0, 0, 0, 0.72);",
    "",
    "      --emerald-900: var(--text-info);",
    "      --emerald-800: var(--action-primary-hover);",
    "      --gold-accent: var(--surface-accent);",
    "      --gold-light: var(--action-warning);",
    "      --gold-text: var(--text-warning);",
    "      --canvas: var(--surface-primary);",
    "      --surface: var(--surface-secondary);",
    "      --mint-bg: var(--surface-info-subtle);",
    "      --mint-border: var(--border-primary);",
    "      --cream-bg: var(--surface-warning-subtle);",
    "      --cream-border: var(--border-warning);",
    "      --success-bg: var(--surface-success-subtle);",
    "      --success-border: var(--border-success);",
    "      --success-text: var(--text-success);",
    "      --danger-bg: var(--surface-error-subtle);",
    "      --danger-border: var(--border-error);",
    "      --danger-text: var(--text-error);",
    "      --ink: var(--text-primary);",
    "      --muted: var(--text-secondary);",
    "      --border: var(--border-primary);",
    "      --input-border: var(--border-tertiary);",
    "      --btn-border: var(--border-primary);",
    "    }",
    "",
    "    *, *::before, *::after { box-sizing: border-box; }",
    "    html, body {",
    "      margin: 0;",
    "      padding: 0;",
    "      background-color: var(--surface-primary);",
    "      color: var(--text-primary);",
    "      font-family: var(--font-sans);",
    "      font-size: 16px;",
    "      line-height: 24px;",
    "      -webkit-font-smoothing: antialiased;",
    "      overflow-x: hidden;",
    "    }",
    "    h1, h2, h3, h4 {",
    "      font-family: var(--font-sans);",
    "      font-weight: 600;",
    "      font-style: normal;",
    "      margin: 0;",
    "      color: var(--text-primary);",
    "      text-wrap: balance;",
    "    }",
    "    p { text-wrap: pretty; }",
    "    .num {",
    "      font-family: var(--font-mono);",
    "      font-variant-numeric: tabular-nums;",
    "    }",
    "    .hidden { display: none !important; }",
    "    .sr-only {",
    "      position: absolute; width: 1px; height: 1px; padding: 0; margin: -1px;",
    "      overflow: hidden; clip: rect(0,0,0,0); white-space: nowrap; border: 0;",
    "    }",
    "",
    "    /* Phosphor SVG icons (uniform 1.75px stroke) */",
    "    .ico {",
    "      width: 18px;",
    "      height: 18px;",
    "      flex-shrink: 0;",
    "      display: inline-block;",
    "      vertical-align: middle;",
    "      stroke: currentColor;",
    "      stroke-width: 1.75;",
    "      stroke-linecap: round;",
    "      stroke-linejoin: round;",
    "      fill: none;",
    "    }",
    "    .ico-sm { width: 14px; height: 14px; }",
    "    .ico-lg { width: 20px; height: 20px; }",
    "",
    "    /* 1px filled divider rectangle (replaces single-sided borders) */",
    "    .divider {",
    "      height: 1px;",
    "      width: 100%;",
    "      background-color: var(--border-primary);",
    "      border: none;",
    "      margin: 0;",
    "      display: block;",
    "    }",
    "",
    "    button, input, select, textarea, a { font-family: inherit; }",
    "    button:focus-visible, input:focus-visible, select:focus-visible, textarea:focus-visible, a:focus-visible {",
    "      outline: 2px solid var(--border-action-primary);",
    "      outline-offset: 2px;",
    "    }",
    "",
    "    /* Shell layout */",
    "    .app-shell {",
    "      display: flex;",
    "      min-height: 100vh;",
    "      width: 100%;",
    "    }",
    "",
    "    /* Sidebar (Desktop persistent, Mobile slide-over drawer) */",
    "    .sidebar {",
    "      width: var(--sidebar-w);",
    "      flex: 0 0 var(--sidebar-w);",
    "      background-color: var(--surface-primary-subtle);",
    "      display: flex;",
    "      flex-direction: column;",
    "      gap: var(--sp-200);",
    "      position: fixed;",
    "      top: 0;",
    "      left: 0;",
    "      bottom: 0;",
    "      z-index: 40;",
    "      overflow-y: auto;",
    "      padding: var(--sp-200);",
    "      transition: transform var(--dur-layout) var(--ease-out), background-color var(--dur-hover) var(--ease-out);",
    "    }",
    "    .sidebar-divider-v {",
    "      position: fixed;",
    "      top: 0;",
    "      bottom: 0;",
    "      left: var(--sidebar-w);",
    "      width: 1px;",
    "      background-color: var(--border-primary);",
    "      z-index: 39;",
    "    }",
    "    .sidebar-brand {",
    "      background-color: var(--action-primary);",
    "      color: var(--text-inverted);",
    "      border-radius: var(--r-16);",
    "      padding: var(--sp-100);",
    "      display: flex;",
    "      align-items: center;",
    "      gap: var(--sp-100);",
    "      border: 1px solid var(--border-action-primary);",
    "    }",
    "    .brand-mark {",
    "      width: 36px;",
    "      height: 36px;",
    "      border-radius: var(--r-8);",
    "      background-color: var(--surface-accent);",
    "      color: #181818;",
    "      display: flex;",
    "      align-items: center;",
    "      justify-content: center;",
    "      font-weight: 700;",
    "      font-size: 14px;",
    "      flex-shrink: 0;",
    "    }",
    "    .brand-title {",
    "      font-size: 16px;",
    "      line-height: 24px;",
    "      font-weight: 600;",
    "      color: var(--text-inverted);",
    "    }",
    "    .brand-sub {",
    "      font-size: 12px;",
    "      line-height: 16px;",
    "      color: rgba(247, 248, 247, 0.82);",
    "    }",
    "    .sidebar-close-btn {",
    "      display: none;",
    "      margin-left: auto;",
    "      background-color: var(--action-primary-sub);",
    "      color: var(--text-inverted);",
    "      border: 1px solid rgba(247, 248, 247, 0.24);",
    "      border-radius: var(--r-8);",
    "      min-width: 40px;",
    "      min-height: 40px;",
    "      align-items: center;",
    "      justify-content: center;",
    "      cursor: pointer;",
    "    }",
    "",
    "    .nav-group { margin-bottom: var(--sp-100); }",
    "    .nav-group-label {",
    "      font-size: 12px;",
    "      line-height: 16px;",
    "      font-weight: 600;",
    "      letter-spacing: 0.04em;",
    "      color: var(--text-tertiary);",
    "      padding: var(--sp-50) var(--sp-100);",
    "      text-transform: uppercase;",
    "    }",
    "    .nav-item {",
    "      width: 100%;",
    "      min-height: 40px;",
    "      display: flex;",
    "      align-items: center;",
    "      gap: var(--sp-100);",
    "      padding: var(--sp-75) var(--sp-100);",
    "      margin-bottom: var(--sp-25);",
    "      border-radius: var(--r-8);",
    "      border: 1px solid transparent;",
    "      background-color: transparent;",
    "      color: var(--text-secondary);",
    "      font-size: 14px;",
    "      line-height: 20px;",
    "      font-weight: 500;",
    "      text-align: left;",
    "      cursor: pointer;",
    "      transition: background-color var(--dur-hover) var(--ease-out),",
    "                  border-color var(--dur-hover) var(--ease-out),",
    "                  color var(--dur-hover) var(--ease-out),",
    "                  transform var(--dur-hover) var(--ease-out);",
    "    }",
    "    .nav-item .ico { color: var(--icon-secondary); }",
    "    .nav-item:hover {",
    "      background-color: var(--surface-primary-hover);",
    "      color: var(--text-primary);",
    "    }",
    "    .nav-item:active { transform: scale(0.98); }",
    "    .nav-item.active {",
    "      background-color: var(--surface-secondary);",
    "      color: var(--text-primary);",
    "      border-color: var(--border-primary);",
    "      font-weight: 600;",
    "    }",
    "    .nav-item.active .ico { color: var(--icon-info); }",
    "    .nav-label {",
    "      flex: 1;",
    "      min-width: 0;",
    "      line-height: 20px;",
    "    }",
    "    .nav-pill {",
    "      font-size: 12px;",
    "      line-height: 16px;",
    "      font-weight: 600;",
    "      padding: var(--sp-25) var(--sp-75);",
    "      border-radius: var(--r-full);",
    "      flex-shrink: 0;",
    "    }",
    "    .nav-pill-pin {",
    "      background-color: var(--surface-warning-subtle);",
    "      color: var(--text-warning);",
    "      border: 1px solid var(--border-warning);",
    "    }",
    "    .nav-pill-count {",
    "      background-color: var(--action-primary);",
    "      color: var(--text-inverted);",
    "      font-family: var(--font-mono);",
    "    }",
    "    .sidebar-foot {",
    "      margin-top: auto;",
    "      display: flex;",
    "      flex-direction: column;",
    "      gap: var(--sp-100);",
    "      padding-top: var(--sp-50);",
    "    }",
    "    .sidebar-halal {",
    "      padding: var(--sp-50) var(--sp-100);",
    "      font-size: 12px;",
    "      line-height: 16px;",
    "      color: var(--text-tertiary);",
    "    }",
    "    .sidebar-halal strong { color: var(--text-primary); display: block; font-weight: 600; }",
    "    .sidebar-halal .num { color: var(--text-secondary); }",
    "",
    "    .drawer-backdrop {",
    "      display: none;",
    "      position: fixed;",
    "      inset: 0;",
    "      background-color: var(--overlay-md);",
    "      z-index: 35;",
    "    }",
    "    .drawer-backdrop.open { display: block; }",
    "",
    "    /* Main workspace */",
    "    .main-wrap {",
    "      flex: 1;",
    "      min-width: 0;",
    "      margin-left: calc(var(--sidebar-w) + 1px);",
    "      display: flex;",
    "      flex-direction: column;",
    "      min-height: 100vh;",
    "    }",
    "",
    "    /* Compact Floating Topbar Card (Flat surface, 4-sided 1px border) */",
    "    .topbar-shell {",
    "      position: sticky;",
    "      top: 0;",
    "      z-index: 25;",
    "      background-color: var(--surface-primary);",
    "      padding: var(--sp-200) var(--sp-400) var(--sp-100);",
    "      max-width: 1260px;",
    "      width: 100%;",
    "      margin: 0 auto;",
    "    }",
    "    .topbar {",
    "      background-color: var(--surface-secondary);",
    "      color: var(--text-primary);",
    "      border: 1px solid var(--border-primary);",
    "      border-radius: var(--r-16);",
    "      display: flex;",
    "      align-items: center;",
    "      gap: var(--sp-100);",
    "      padding: var(--sp-100) var(--sp-200);",
    "    }",
    "    .btn-menu-mobile {",
    "      display: none;",
    "      align-items: center;",
    "      justify-content: center;",
    "      min-width: 44px;",
    "      min-height: 44px;",
    "      padding: 0;",
    "      border-radius: var(--r-8);",
    "      background-color: var(--surface-primary);",
    "      color: var(--text-primary);",
    "      border: 1px solid var(--border-primary);",
    "      cursor: pointer;",
    "      flex-shrink: 0;",
    "    }",
    "    .topbar-title-wrap {",
    "      flex: 1;",
    "      min-width: 0;",
    "      display: flex;",
    "      flex-direction: column;",
    "      gap: var(--sp-25);",
    "    }",
    "    .topbar-title-row {",
    "      display: flex;",
    "      align-items: center;",
    "      gap: var(--sp-75);",
    "      flex-wrap: wrap;",
    "    }",
    "    .topbar-title {",
    "      font-size: 20px;",
    "      line-height: 28px;",
    "      font-weight: 600;",
    "      color: var(--text-primary);",
    "      white-space: nowrap;",
    "      overflow: hidden;",
    "      text-overflow: ellipsis;",
    "    }",
    "    .topbar-meta {",
    "      font-size: 12px;",
    "      line-height: 16px;",
    "      color: var(--text-secondary);",
    "      white-space: nowrap;",
    "      overflow: hidden;",
    "      text-overflow: ellipsis;",
    "    }",
    "    .topbar-actions {",
    "      display: flex;",
    "      align-items: center;",
    "      gap: var(--sp-75);",
    "      flex-shrink: 0;",
    "    }",
    "    .tb-btn {",
    "      min-height: 40px;",
    "      padding: var(--sp-75) var(--sp-100);",
    "      border-radius: var(--r-8);",
    "      border: 1px solid var(--border-primary);",
    "      background-color: var(--surface-primary);",
    "      color: var(--text-primary);",
    "      font-size: 14px;",
    "      line-height: 20px;",
    "      font-weight: 600;",
    "      display: inline-flex;",
    "      align-items: center;",
    "      justify-content: center;",
    "      gap: var(--sp-75);",
    "      cursor: pointer;",
    "      white-space: nowrap;",
    "      transition: background-color var(--dur-hover) var(--ease-out),",
    "                  border-color var(--dur-hover) var(--ease-out),",
    "                  transform var(--dur-hover) var(--ease-out);",
    "    }",
    "    .tb-btn:hover { background-color: var(--surface-secondary-hover); border-color: var(--border-tertiary); }",
    "    .tb-btn:active { transform: scale(0.98); }",
    "    .tb-btn-icon { width: 40px; padding: 0; }",
    "    .tb-btn-voice-on {",
    "      background-color: var(--surface-info-subtle);",
    "      color: var(--text-info);",
    "      border-color: var(--border-action-primary);",
    "    }",
    "    .tb-btn-owner-on {",
    "      background-color: var(--action-warning);",
    "      color: #181818;",
    "      border-color: var(--border-warning);",
    "    }",
    "    .tb-btn-owner-on:hover { background-color: var(--action-warning-hover); }",
    "",
    "    /* Global Alert Banner for Voice Monitor */",
    "    .voice-banner {",
    "      max-width: 1196px;",
    "      width: calc(100% - 64px);",
    "      margin: var(--sp-75) auto 0;",
    "      background-color: var(--surface-warning-subtle);",
    "      border: 1px solid var(--border-warning);",
    "      border-radius: var(--r-16);",
    "      padding: var(--sp-100) var(--sp-200);",
    "      display: flex;",
    "      align-items: center;",
    "      justify-content: space-between;",
    "      gap: var(--sp-100);",
    "      flex-wrap: wrap;",
    "    }",
    "    .voice-banner-text { font-size: 14px; line-height: 20px; color: var(--text-primary); font-weight: 500; }",
    "    .voice-banner-text strong { color: var(--text-warning); }",
    "    .voice-banner-actions { display: flex; gap: var(--sp-75); flex-wrap: wrap; }",
    "",
    "    /* Main content container */",
    "    .content-area {",
    "      width: 100%;",
    "      max-width: 1260px;",
    "      margin: 0 auto;",
    "      padding: var(--sp-200) var(--sp-400) var(--sp-500);",
    "      flex: 1;",
    "    }",
    "    .view-section {",
    "      animation: viewFade var(--dur-layout) var(--ease-out);",
    "    }",
    "    @keyframes viewFade {",
    "      from { opacity: 0; transform: translateY(6px); }",
    "      to { opacity: 1; transform: translateY(0); }",
    "    }",
    "",
    "    /* Cards (Flat surfaces, 4-sided 1px borders, nested radius math) */",
    "    .card {",
    "      background-color: var(--surface-secondary);",
    "      border: 1px solid var(--border-primary);",
    "      border-radius: var(--r-24);",
    "      padding: var(--sp-300);",
    "      min-width: 0;",
    "    }",
    "    .card-compact {",
    "      background-color: var(--surface-secondary);",
    "      border: 1px solid var(--border-primary);",
    "      border-radius: var(--r-16);",
    "      padding: var(--sp-200);",
    "      min-width: 0;",
    "    }",
    "    .card-mint {",
    "      background-color: var(--surface-info-subtle);",
    "      border-color: var(--border-action-primary);",
    "    }",
    "    .card-cream {",
    "      background-color: var(--surface-warning-subtle);",
    "      border-color: var(--border-warning);",
    "    }",
    "    .card-hero {",
    "      background-color: var(--action-primary);",
    "      border-color: var(--border-action-primary);",
    "      color: var(--text-inverted);",
    "      border-radius: var(--r-24);",
    "      padding: var(--sp-300);",
    "      display: flex;",
    "      flex-direction: column;",
    "      justify-content: space-between;",
    "      gap: var(--sp-200);",
    "    }",
    "    .card-hero h2, .card-hero h3 { color: var(--text-inverted); }",
    "",
    "    .section-head {",
    "      display: flex;",
    "      align-items: center;",
    "      justify-content: space-between;",
    "      gap: var(--sp-100);",
    "      flex-wrap: wrap;",
    "      margin-bottom: var(--sp-200);",
    "    }",
    "    .section-title {",
    "      font-size: 18px;",
    "      line-height: 28px;",
    "      font-weight: 600;",
    "      color: var(--text-primary);",
    "    }",
    "    .section-sub {",
    "      font-size: 14px;",
    "      line-height: 20px;",
    "      color: var(--text-secondary);",
    "    }",
    "",
    "    /* Buttons (Padding 8px vertical, 12px horizontal, radius 8px) */",
    "    .btn {",
    "      min-height: 40px;",
    "      padding: var(--sp-75) var(--sp-100);",
    "      border-radius: var(--r-8);",
    "      font-size: 14px;",
    "      line-height: 20px;",
    "      font-weight: 600;",
    "      display: inline-flex;",
    "      align-items: center;",
    "      justify-content: center;",
    "      gap: var(--sp-75);",
    "      cursor: pointer;",
    "      border: 1px solid transparent;",
    "      text-decoration: none;",
    "      white-space: nowrap;",
    "      transition: background-color var(--dur-hover) var(--ease-out),",
    "                  border-color var(--dur-hover) var(--ease-out),",
    "                  color var(--dur-hover) var(--ease-out),",
    "                  transform var(--dur-hover) var(--ease-out);",
    "    }",
    "    .btn:active:not(:disabled) { transform: scale(0.98); }",
    "    .btn:disabled { opacity: 0.55; cursor: not-allowed; }",
    "    .btn-primary {",
    "      background-color: var(--action-primary);",
    "      color: var(--text-inverted);",
    "      border-color: var(--border-action-primary);",
    "    }",
    "    .btn-primary:hover:not(:disabled) { background-color: var(--action-primary-hover); }",
    "    .btn-secondary {",
    "      background-color: var(--surface-primary);",
    "      color: var(--text-primary);",
    "      border-color: var(--border-primary);",
    "    }",
    "    .btn-secondary:hover:not(:disabled) {",
    "      background-color: var(--surface-secondary-hover);",
    "      border-color: var(--border-tertiary);",
    "    }",
    "    .btn-gold {",
    "      background-color: var(--action-warning);",
    "      color: #181818;",
    "      border-color: var(--border-warning);",
    "    }",
    "    .btn-gold:hover:not(:disabled) { background-color: var(--action-warning-hover); }",
    "    .btn-danger {",
    "      background-color: var(--action-error);",
    "      color: var(--text-inverted);",
    "      border-color: var(--action-error);",
    "    }",
    "    .btn-danger:hover:not(:disabled) { background-color: var(--action-error-hover); }",
    "    .btn-wa {",
    "      background-color: var(--surface-success-subtle);",
    "      color: var(--text-success);",
    "      border-color: var(--border-success);",
    "    }",
    "    .btn-wa:hover:not(:disabled) { filter: brightness(0.96); }",
    "    .btn-sm {",
    "      min-height: 40px;",
    "      padding: var(--sp-75) var(--sp-100);",
    "      font-size: 14px;",
    "      line-height: 20px;",
    "      border-radius: var(--r-8);",
    "    }",
    "",
    "    /* Badges (Icon + label, never color alone) */",
    "    .badge {",
    "      display: inline-flex;",
    "      align-items: center;",
    "      gap: var(--sp-50);",
    "      padding: var(--sp-25) var(--sp-100);",
    "      border-radius: var(--r-full);",
    "      font-size: 12px;",
    "      line-height: 16px;",
    "      font-weight: 600;",
    "      border: 1px solid var(--border-primary);",
    "      white-space: nowrap;",
    "    }",
    "    .badge-success { background-color: var(--surface-success-subtle); color: var(--text-success); border-color: var(--border-success); }",
    "    .badge-warn { background-color: var(--surface-warning-subtle); color: var(--text-warning); border-color: var(--border-warning); }",
    "    .badge-danger { background-color: var(--surface-error-subtle); color: var(--text-error); border-color: var(--border-error); }",
    "    .badge-info { background-color: var(--surface-info-subtle); color: var(--text-info); border-color: var(--border-action-primary); }",
    "    .badge-neutral { background-color: var(--surface-primary); color: var(--text-secondary); border-color: var(--border-primary); }",
    "    .badge-emerald { background-color: var(--action-primary); color: var(--text-inverted); border-color: var(--border-action-primary); }",
    "",
    "    /* Form Controls (min 44px height) */",
    "    .field { display: flex; flex-direction: column; gap: var(--sp-50); min-width: 0; }",
    "    .field label { font-size: 14px; line-height: 20px; font-weight: 600; color: var(--text-primary); }",
    "    .input, .select, .textarea {",
    "      width: 100%;",
    "      min-width: 0;",
    "      min-height: 44px;",
    "      padding: var(--sp-100);",
    "      border-radius: var(--r-8);",
    "      border: 1px solid var(--border-tertiary);",
    "      background-color: var(--surface-primary);",
    "      color: var(--text-primary);",
    "      font-size: 14px;",
    "      line-height: 20px;",
    "      transition: border-color var(--dur-hover) var(--ease-out), background-color var(--dur-hover) var(--ease-out);",
    "    }",
    "    .textarea { min-height: 80px; resize: vertical; }",
    "    .input:focus, .select:focus, .textarea:focus {",
    "      border-color: var(--border-action-primary);",
    "      background-color: var(--surface-secondary);",
    "    }",
    "",
    "    /* Chips & Segmented Controls */",
    "    .chip-row {",
    "      display: flex;",
    "      gap: var(--sp-75);",
    "      flex-wrap: wrap;",
    "      align-items: center;",
    "    }",
    "    .chip {",
    "      min-height: 36px;",
    "      padding: var(--sp-50) var(--sp-200);",
    "      border-radius: var(--r-full);",
    "      border: 1px solid var(--border-primary);",
    "      background-color: var(--surface-secondary);",
    "      color: var(--text-primary);",
    "      font-size: 12px;",
    "      line-height: 16px;",
    "      font-weight: 600;",
    "      cursor: pointer;",
    "      white-space: nowrap;",
    "      transition: background-color var(--dur-hover) var(--ease-out),",
    "                  border-color var(--dur-hover) var(--ease-out),",
    "                  color var(--dur-hover) var(--ease-out),",
    "                  transform var(--dur-hover) var(--ease-out);",
    "    }",
    "    .chip:hover { background-color: var(--surface-secondary-hover); border-color: var(--border-tertiary); }",
    "    .chip:active { transform: scale(0.98); }",
    "    .chip.active {",
    "      background-color: var(--action-primary);",
    "      color: var(--text-inverted);",
    "      border-color: var(--border-action-primary);",
    "    }",
    "",
    "    .seg-control {",
    "      display: grid;",
    "      grid-template-columns: repeat(3, minmax(0, 1fr));",
    "      gap: var(--sp-50);",
    "      background-color: var(--surface-primary);",
    "      padding: var(--sp-50);",
    "      border-radius: var(--r-12);",
    "      border: 1px solid var(--border-primary);",
    "    }",
    "    .seg-control-4 { grid-template-columns: repeat(4, minmax(0, 1fr)); }",
    "    .seg-btn {",
    "      min-height: 40px;",
    "      padding: var(--sp-75) var(--sp-100);",
    "      border-radius: var(--r-8);",
    "      border: 1px solid transparent;",
    "      background-color: transparent;",
    "      color: var(--text-secondary);",
    "      font-size: 14px;",
    "      line-height: 20px;",
    "      font-weight: 600;",
    "      cursor: pointer;",
    "      text-align: center;",
    "      transition: background-color var(--dur-hover) var(--ease-out), color var(--dur-hover) var(--ease-out);",
    "    }",
    "    .seg-btn.active {",
    "      background-color: var(--action-primary);",
    "      color: var(--text-inverted);",
    "    }",
    "",
    "    /* Period Selector Toolbar (Hari Ini / Bulanan / Tanggal Tertentu) */",
    "    .period-card {",
    "      padding: var(--sp-200) var(--sp-300);",
    "      border-radius: var(--r-24);",
    "    }",
    "    .period-top {",
    "      display: flex;",
    "      align-items: center;",
    "      justify-content: space-between;",
    "      gap: var(--sp-200);",
    "      flex-wrap: wrap;",
    "    }",
    "    .period-controls {",
    "      display: flex;",
    "      align-items: center;",
    "      gap: var(--sp-100);",
    "      flex-wrap: wrap;",
    "    }",
    "    .period-seg {",
    "      min-width: 320px;",
    "    }",
    "    .period-seg .seg-btn {",
    "      font-size: 13px;",
    "      line-height: 18px;",
    "      padding: var(--sp-50) var(--sp-100);",
    "      white-space: nowrap;",
    "    }",
    "    .period-picker-row {",
    "      display: flex;",
    "      align-items: center;",
    "      gap: var(--sp-75);",
    "    }",
    "    .period-picker-lbl {",
    "      font-size: 12px;",
    "      line-height: 16px;",
    "      font-weight: 600;",
    "      color: var(--text-secondary);",
    "      white-space: nowrap;",
    "    }",
    "    .period-input {",
    "      width: auto;",
    "      min-width: 168px;",
    "    }",
    "",
    "    /* Menu Hari Ini Bottom Save Footer */",
    "    .mhi-save-bar {",
    "      display: flex;",
    "      align-items: center;",
    "      justify-content: space-between;",
    "      gap: var(--sp-100);",
    "      flex-wrap: wrap;",
    "      padding-top: var(--sp-200);",
    "      margin-top: var(--sp-50);",
    "      border-top: 1px solid var(--border-primary);",
    "    }",
    "",
    "    /* Grid utilities */",
    "    .grid-2 { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: var(--sp-200); }",
    "    .grid-3 { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: var(--sp-200); }",
    "    .grid-4 { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: var(--sp-200); }",
    "    .stack-12 { display: flex; flex-direction: column; gap: var(--sp-100); }",
    "    .stack-16 { display: flex; flex-direction: column; gap: var(--sp-200); }",
    "",
    "    /* Asymmetric Bento Dashboard */",
    "    .bento-top {",
    "      display: grid;",
    "      grid-template-columns: minmax(0, 1.85fr) minmax(300px, 1fr);",
    "      gap: var(--sp-200);",
    "      align-items: stretch;",
    "    }",
    "    .bento-lower {",
    "      display: grid;",
    "      grid-template-columns: minmax(0, 1.55fr) minmax(300px, 1fr);",
    "      gap: var(--sp-200);",
    "      align-items: start;",
    "    }",
    "    .kpi-stack {",
    "      display: flex;",
    "      flex-direction: column;",
    "      gap: var(--sp-200);",
    "    }",
    "    .kpi-tile {",
    "      flex: 1;",
    "      background-color: var(--surface-secondary);",
    "      border: 1px solid var(--border-primary);",
    "      border-radius: var(--r-16);",
    "      padding: var(--sp-200);",
    "      display: flex;",
    "      flex-direction: column;",
    "      justify-content: center;",
    "      gap: var(--sp-75);",
    "    }",
    "    .kpi-row-head {",
    "      display: flex;",
    "      align-items: center;",
    "      justify-content: space-between;",
    "      gap: var(--sp-75);",
    "    }",
    "    .hero-head {",
    "      display: flex;",
    "      align-items: center;",
    "      justify-content: space-between;",
    "      gap: var(--sp-100);",
    "      flex-wrap: wrap;",
    "    }",
    "    .hero-title-lbl {",
    "      font-size: 14px;",
    "      line-height: 20px;",
    "      font-weight: 600;",
    "      color: var(--text-inverted);",
    "    }",
    "    .hero-date-pill {",
    "      padding: var(--sp-50) var(--sp-100);",
    "      border-radius: var(--r-full);",
    "      background-color: var(--action-primary-sub);",
    "      color: var(--text-inverted);",
    "      font-size: 12px;",
    "      line-height: 16px;",
    "      font-weight: 600;",
    "    }",
    "    .hero-big {",
    "      font-family: var(--font-mono);",
    "      font-size: 36px;",
    "      line-height: 40px;",
    "      font-weight: 600;",
    "      color: var(--text-inverted);",
    "      margin: 0;",
    "    }",
    "    .hero-sub {",
    "      font-size: 14px;",
    "      line-height: 20px;",
    "      color: rgba(247, 248, 247, 0.84);",
    "      margin: var(--sp-75) 0 0;",
    "    }",
    "    .hero-metrics {",
    "      display: grid;",
    "      grid-template-columns: repeat(3, minmax(0, 1fr));",
    "      gap: var(--sp-100);",
    "    }",
    "    .hero-metric-box {",
    "      background-color: var(--action-primary-sub);",
    "      border-radius: var(--r-8);",
    "      padding: var(--sp-100) var(--sp-200);",
    "      display: flex;",
    "      flex-direction: column;",
    "      gap: var(--sp-25);",
    "    }",
    "    .hero-metric-lbl { font-size: 12px; line-height: 16px; color: rgba(247, 248, 247, 0.8); }",
    "    .hero-metric-val { font-size: 18px; line-height: 28px; font-weight: 600; color: var(--text-inverted); }",
    "",
    "    .kpi-lbl { font-size: 14px; line-height: 20px; font-weight: 500; color: var(--text-secondary); }",
    "    .kpi-val {",
    "      font-family: var(--font-mono);",
    "      font-size: 24px;",
    "      line-height: 32px;",
    "      font-weight: 600;",
    "      color: var(--text-primary);",
    "      margin: 0;",
    "    }",
    "    .kpi-sub { font-size: 12px; line-height: 16px; color: var(--text-tertiary); }",
    "    .prog-track {",
    "      height: 8px;",
    "      background-color: var(--surface-primary-hover);",
    "      border-radius: var(--r-full);",
    "      overflow: hidden;",
    "    }",
    "    .prog-fill {",
    "      height: 100%;",
    "      background-color: var(--action-primary);",
    "      border-radius: var(--r-full);",
    "      transition: width var(--dur-layout) var(--ease-out);",
    "    }",
    "",
    "    .action-dock {",
    "      display: grid;",
    "      grid-template-columns: repeat(6, minmax(0, 1fr));",
    "      gap: var(--sp-75);",
    "    }",
    "    .action-dock .btn {",
    "      font-size: 13px;",
    "      line-height: 18px;",
    "      padding: var(--sp-75) var(--sp-100);",
    "      white-space: normal;",
    "      text-align: center;",
    "      min-height: 44px;",
    "    }",
    "",
    "    /* Tables & Lists */",
    "    .table-wrap { width: 100%; overflow-x: auto; -webkit-overflow-scrolling: touch; }",
    "    table.data-table { width: 100%; border-collapse: collapse; font-size: 14px; line-height: 20px; }",
    "    table.data-table th {",
    "      text-align: left;",
    "      padding: var(--sp-100);",
    "      background-color: var(--surface-primary);",
    "      color: var(--text-secondary);",
    "      font-size: 12px;",
    "      line-height: 16px;",
    "      font-weight: 600;",
    "      text-transform: uppercase;",
    "      letter-spacing: 0.03em;",
    "      border-bottom: 1px solid var(--border-primary);",
    "      white-space: nowrap;",
    "    }",
    "    table.data-table td {",
    "      padding: var(--sp-100);",
    "      border-bottom: 1px solid var(--border-primary);",
    "      vertical-align: middle;",
    "    }",
    "    table.data-table tr:last-child td { border-bottom: none; }",
    "    .ta-right { text-align: right; }",
    "",
    "    /* Input Pesanan Layout */",
    "    .input-pos-grid {",
    "      display: grid;",
    "      grid-template-columns: minmax(0, 1.35fr) minmax(0, 0.95fr);",
    "      gap: var(--sp-200);",
    "      align-items: start;",
    "    }",
    "    .sticky-col { position: sticky; top: calc(var(--topbar-h) + 24px); }",
    "    .menu-pick-card {",
    "      display: flex;",
    "      align-items: center;",
    "      justify-content: space-between;",
    "      gap: var(--sp-100);",
    "      padding: var(--sp-100) var(--sp-200);",
    "      border: 1px solid var(--border-primary);",
    "      border-radius: var(--r-16);",
    "      background-color: var(--surface-secondary);",
    "      transition: border-color var(--dur-hover) var(--ease-out), background-color var(--dur-hover) var(--ease-out);",
    "    }",
    "    .menu-pick-card.has-qty {",
    "      background-color: var(--surface-info-subtle);",
    "      border-color: var(--border-action-primary);",
    "    }",
    "    .menu-pick-card-col {",
    "      flex-direction: column;",
    "      align-items: stretch;",
    "      gap: var(--sp-75);",
    "    }",
    "    .menu-pick-row {",
    "      display: flex;",
    "      align-items: center;",
    "      justify-content: space-between;",
    "      gap: var(--sp-100);",
    "      width: 100%;",
    "    }",
    "    .menu-pick-note-wrap {",
    "      width: 100%;",
    "      padding-top: var(--sp-75);",
    "      border-top: 1px dashed var(--border-primary);",
    "    }",
    "    .menu-note-input {",
    "      min-height: 38px;",
    "      padding: var(--sp-50) var(--sp-100);",
    "      font-size: 13px;",
    "      line-height: 18px;",
    "      background-color: var(--surface-secondary);",
    "    }",
    "    .btn-item-note-toggle {",
    "      display: inline-flex;",
    "      align-items: center;",
    "      gap: 4px;",
    "      min-height: 28px;",
    "      padding: 2px 9px;",
    "      border-radius: var(--r-full);",
    "      border: 1px solid var(--border-tertiary);",
    "      background-color: var(--surface-primary);",
    "      color: var(--text-secondary);",
    "      font-size: 12px;",
    "      line-height: 16px;",
    "      font-weight: 600;",
    "      cursor: pointer;",
    "      transition: background-color var(--dur-hover) var(--ease-out), border-color var(--dur-hover) var(--ease-out), color var(--dur-hover) var(--ease-out);",
    "    }",
    "    .btn-item-note-toggle:hover {",
    "      background-color: var(--surface-warning-subtle);",
    "      border-color: var(--border-warning);",
    "      color: var(--text-warning);",
    "    }",
    "    .btn-item-note-toggle.has-note {",
    "      background-color: var(--surface-warning-subtle);",
    "      border-color: var(--border-warning);",
    "      color: var(--text-warning);",
    "    }",
    "    .detail-note-chip {",
    "      display: inline-block;",
    "      margin-left: 4px;",
    "      padding: 1px 7px;",
    "      border-radius: var(--r-6, 6px);",
    "      background-color: var(--surface-warning-subtle);",
    "      border: 1px solid var(--border-warning);",
    "      color: var(--text-warning);",
    "      font-size: 12px;",
    "      line-height: 16px;",
    "      font-weight: 600;",
    "    }",
    "    .menu-pick-info { flex: 1; min-width: 0; }",
    "    .menu-pick-name {",
    "      font-weight: 600;",
    "      font-size: 14px;",
    "      line-height: 20px;",
    "      color: var(--text-primary);",
    "      word-break: break-word;",
    "    }",
    "    .menu-pick-meta {",
    "      font-size: 12px;",
    "      line-height: 16px;",
    "      color: var(--text-secondary);",
    "      margin-top: var(--sp-25);",
    "      display: flex;",
    "      flex-wrap: wrap;",
    "      gap: var(--sp-75);",
    "      align-items: center;",
    "    }",
    "    .stepper { display: inline-flex; align-items: center; gap: var(--sp-50); flex-shrink: 0; }",
    "    .step-btn {",
    "      width: 44px;",
    "      height: 44px;",
    "      border-radius: var(--r-8);",
    "      border: 1px solid var(--border-primary);",
    "      background-color: var(--surface-primary);",
    "      color: var(--text-primary);",
    "      font-size: 18px;",
    "      font-weight: 600;",
    "      cursor: pointer;",
    "      display: inline-flex;",
    "      align-items: center;",
    "      justify-content: center;",
    "      transition: background-color var(--dur-hover) var(--ease-out), transform var(--dur-hover) var(--ease-out);",
    "    }",
    "    .step-btn:hover { background-color: var(--surface-secondary-hover); }",
    "    .step-btn:active { transform: scale(0.96); }",
    "    .step-btn-plus {",
    "      background-color: var(--action-primary);",
    "      color: var(--text-inverted);",
    "      border-color: var(--border-action-primary);",
    "    }",
    "    .step-btn-plus:hover { background-color: var(--action-primary-hover); }",
    "    .qty-input {",
    "      width: 56px;",
    "      height: 44px;",
    "      text-align: center;",
    "      border-radius: var(--r-8);",
    "      border: 1px solid var(--border-tertiary);",
    "      font-size: 16px;",
    "      font-weight: 600;",
    "      color: var(--text-primary);",
    "      background-color: var(--surface-secondary);",
    "      padding: 0 var(--sp-50);",
    "    }",
    "",
    "    .mobile-checkout-dock { display: none; }",
    "",
    "    /* Order & Dapur Cards (Nested Radius: outer 24px - pad 16px = inner 8px!) */",
    "    .item-card {",
    "      background-color: var(--surface-secondary);",
    "      border: 1px solid var(--border-primary);",
    "      border-radius: var(--r-24);",
    "      padding: var(--sp-200);",
    "      display: flex;",
    "      flex-direction: column;",
    "      gap: var(--sp-100);",
    "      transition: border-color var(--dur-hover) var(--ease-out);",
    "    }",
    "    .item-card:hover { border-color: var(--border-tertiary); }",
    "    .item-card-done {",
    "      background-color: var(--surface-success-subtle);",
    "      border-color: var(--border-success);",
    "    }",
    "    .dapur-row { display: flex; align-items: center; gap: var(--sp-100); justify-content: space-between; }",
    "    .dapur-qty-box {",
    "      min-width: 56px;",
    "      min-height: 48px;",
    "      padding: var(--sp-50) var(--sp-75);",
    "      border-radius: var(--r-8);",
    "      background-color: var(--action-primary);",
    "      color: var(--text-inverted);",
    "      font-family: var(--font-mono);",
    "      font-size: 18px;",
    "      font-weight: 600;",
    "      display: flex;",
    "      align-items: center;",
    "      justify-content: center;",
    "      flex-shrink: 0;",
    "    }",
    "    .dapur-row.is-ready .dapur-qty-box {",
    "      background-color: var(--surface-secondary);",
    "      color: var(--text-success);",
    "      border: 1px solid var(--border-success);",
    "    }",
    "",
    "    /* Recent list rows inside Dashboard */",
    "    .recent-row {",
    "      display: flex;",
    "      align-items: center;",
    "      justify-content: space-between;",
    "      gap: var(--sp-100);",
    "      padding: var(--sp-75) var(--sp-100);",
    "      border-radius: var(--r-8);",
    "      transition: background-color var(--dur-hover) var(--ease-out);",
    "    }",
    "    .recent-row:hover { background-color: var(--surface-primary); }",
    "",
    "    /* Broadcast text preview */",
    "    .broadcast-box {",
    "      background-color: var(--surface-primary);",
    "      border: 1px solid var(--border-primary);",
    "      border-radius: var(--r-12);",
    "      padding: var(--sp-200);",
    "      font-size: 14px;",
    "      line-height: 20px;",
    "      white-space: pre-wrap;",
    "      max-height: 200px;",
    "      overflow-y: auto;",
    "      color: var(--text-primary);",
    "      font-family: var(--font-mono);",
    "    }",
    "",
    "    /* Skeleton Bones (No circular spinners!) */",
    "    @keyframes bonePulse {",
    "      0%, 100% { opacity: 1; }",
    "      50% { opacity: 0.45; }",
    "    }",
    "    .bone {",
    "      background-color: var(--surface-primary-hover);",
    "      border-radius: var(--r-8);",
    "      animation: bonePulse 1.6s var(--ease-out) infinite;",
    "    }",
    "",
    "    /* Locked Gate & Empty/Error States */",
    "    .lock-gate {",
    "      max-width: 480px;",
    "      margin: var(--sp-300) auto;",
    "      text-align: center;",
    "      padding: var(--sp-400) var(--sp-300);",
    "    }",
    "    .lock-icon-wrap {",
    "      width: 52px;",
    "      height: 52px;",
    "      border-radius: var(--r-12);",
    "      margin: 0 auto var(--sp-200);",
    "      background-color: var(--surface-warning-subtle);",
    "      border: 1px solid var(--border-warning);",
    "      color: var(--icon-warning);",
    "      display: flex;",
    "      align-items: center;",
    "      justify-content: center;",
    "    }",
    "    .state-empty {",
    "      background-color: var(--surface-primary);",
    "      border: 1px solid var(--border-primary);",
    "      border-radius: var(--r-16);",
    "      padding: var(--sp-400) var(--sp-300);",
    "      text-align: center;",
    "      display: flex;",
    "      flex-direction: column;",
    "      align-items: center;",
    "      gap: var(--sp-75);",
    "    }",
    "",
    "    /* Modals */",
    "    .modal-backdrop {",
    "      position: fixed;",
    "      inset: 0;",
    "      z-index: 60;",
    "      background-color: var(--overlay-md);",
    "      display: flex;",
    "      align-items: center;",
    "      justify-content: center;",
    "      padding: var(--sp-200);",
    "    }",
    "    .modal-box {",
    "      width: 100%;",
    "      max-width: 460px;",
    "      background-color: var(--surface-secondary);",
    "      border-radius: var(--r-24);",
    "      border: 1px solid var(--border-primary);",
    "      padding: var(--sp-300);",
    "      max-height: 90vh;",
    "      overflow-y: auto;",
    "      animation: modalIn var(--dur-layout) var(--ease-out);",
    "    }",
    "    @keyframes modalIn {",
    "      from { opacity: 0; transform: translateY(10px) scale(0.98); }",
    "      to { opacity: 1; transform: translateY(0) scale(1); }",
    "    }",
    "    .modal-box-lg { max-width: 640px; }",
    "    .pay-strip {",
    "      display: flex;",
    "      gap: var(--sp-75);",
    "      flex-wrap: wrap;",
    "      align-items: center;",
    "      justify-content: space-between;",
    "      background-color: var(--surface-warning-subtle);",
    "      border: 1px solid var(--border-warning);",
    "      color: var(--text-warning);",
    "      border-radius: var(--r-8);",
    "      padding: var(--sp-75) var(--sp-100);",
    "      font-size: 13px;",
    "      line-height: 18px;",
    "    }",
    "    .owner-addon-box {",
    "      background-color: var(--surface-warning-subtle);",
    "      border: 1px solid var(--border-warning);",
    "      border-radius: var(--r-16);",
    "      padding: var(--sp-200);",
    "      display: flex;",
    "      flex-direction: column;",
    "      gap: var(--sp-100);",
    "    }",
    "    .cart-disc-row {",
    "      display: flex;",
    "      justify-content: space-between;",
    "      align-items: center;",
    "      font-size: 12.5px;",
    "      color: var(--text-secondary);",
    "      margin-bottom: 6px;",
    "    }",
    "    .bahan-section {",
    "      background-color: var(--surface-primary);",
    "      border: 1px solid var(--border-primary);",
    "      border-radius: var(--r-16);",
    "      padding: var(--sp-100) var(--sp-200);",
    "      display: flex;",
    "      flex-direction: column;",
    "      gap: var(--sp-75);",
    "    }",
    "    .bahan-head {",
    "      display: flex;",
    "      align-items: center;",
    "      justify-content: space-between;",
    "      gap: var(--sp-75);",
    "      flex-wrap: wrap;",
    "    }",
    "    .bahan-scroll {",
    "      max-height: 200px;",
    "      overflow-y: auto;",
    "      display: flex;",
    "      flex-direction: column;",
    "      gap: var(--sp-50);",
    "      padding-right: 2px;",
    "    }",
    "    .bahan-row {",
    "      display: grid;",
    "      grid-template-columns: 26px minmax(0, 1fr) 128px 40px;",
    "      gap: var(--sp-75);",
    "      align-items: center;",
    "    }",
    "    .bahan-idx {",
    "      font-family: var(--font-mono);",
    "      font-size: 12px;",
    "      font-weight: 600;",
    "      color: var(--text-secondary);",
    "      text-align: right;",
    "    }",
    "    .bahan-row .input {",
    "      min-height: 40px;",
    "      padding: var(--sp-50) var(--sp-100);",
    "      font-size: 14px;",
    "    }",
    "    .bahan-del-btn {",
    "      width: 40px;",
    "      height: 40px;",
    "      padding: 0;",
    "      border-radius: var(--r-8);",
    "      border: 1px solid var(--border-primary);",
    "      background-color: var(--surface-secondary);",
    "      color: var(--text-secondary);",
    "      cursor: pointer;",
    "      display: inline-flex;",
    "      align-items: center;",
    "      justify-content: center;",
    "      transition: background-color var(--dur-hover) var(--ease-out), color var(--dur-hover) var(--ease-out), border-color var(--dur-hover) var(--ease-out);",
    "    }",
    "    .bahan-del-btn:hover {",
    "      background-color: var(--surface-error-subtle);",
    "      color: var(--text-error);",
    "      border-color: var(--border-error);",
    "    }",
    "    .hpp-preview-bar {",
    "      display: grid;",
    "      grid-template-columns: repeat(3, minmax(0, 1fr));",
    "      gap: var(--sp-75);",
    "      background-color: var(--surface-info-subtle);",
    "      border: 1px solid var(--border-primary);",
    "      border-radius: var(--r-12);",
    "      padding: var(--sp-100);",
    "    }",
    "    .hpp-preview-lbl { font-size: 12px; line-height: 16px; color: var(--text-secondary); font-weight: 500; }",
    "    .hpp-preview-val { font-family: var(--font-mono); font-size: 15px; line-height: 22px; font-weight: 600; color: var(--text-primary); margin-top: 2px; }",
    "    .owner-addon-head {",
    "      display: flex;",
    "      align-items: center;",
    "      justify-content: space-between;",
    "      gap: var(--sp-75);",
    "      flex-wrap: wrap;",
    "    }",
    "    .owner-addon-title {",
    "      font-size: 13px;",
    "      line-height: 18px;",
    "      font-weight: 700;",
    "      color: var(--text-warning);",
    "      display: inline-flex;",
    "      align-items: center;",
    "      gap: 6px;",
    "    }",
    "    .pay-summary-3 {",
    "      display: grid;",
    "      grid-template-columns: repeat(3, minmax(0, 1fr));",
    "      gap: var(--sp-75);",
    "      background-color: var(--surface-primary);",
    "      border: 1px solid var(--border-primary);",
    "      border-radius: var(--r-12);",
    "      padding: var(--sp-100);",
    "    }",
    "    .pay-summary-cell { min-width: 0; }",
    "    .pay-summary-lbl { font-size: 12px; line-height: 16px; color: var(--text-secondary); font-weight: 500; }",
    "    .pay-summary-val { font-size: 16px; line-height: 24px; font-weight: 600; color: var(--text-primary); margin-top: var(--sp-25); }",
    "    .edit-menu-scroll { max-height: 210px; overflow-y: auto; padding-right: 2px; }",
    "    .modal-head {",
    "      display: flex;",
    "      align-items: center;",
    "      justify-content: space-between;",
    "      gap: var(--sp-100);",
    "      margin-bottom: var(--sp-100);",
    "    }",
    "    .modal-head-close { min-width: 40px; min-height: 40px; padding: 0; border-radius: var(--r-8); }",
    "    .modal-actions {",
    "      display: flex;",
    "      justify-content: flex-end;",
    "      gap: var(--sp-75);",
    "      margin-top: var(--sp-200);",
    "      flex-wrap: wrap;",
    "    }",
    "    .inline-err {",
    "      background-color: var(--surface-error-subtle);",
    "      color: var(--text-error);",
    "      border: 1px solid var(--border-error);",
    "      border-radius: var(--r-8);",
    "      padding: var(--sp-75) var(--sp-100);",
    "      font-size: 13px;",
    "      font-weight: 600;",
    "      margin-top: var(--sp-100);",
    "    }",
    "",
    "    /* Toast */",
    "    .toast {",
    "      position: fixed;",
    "      right: var(--sp-300);",
    "      bottom: var(--sp-300);",
    "      z-index: 70;",
    "      max-width: 380px;",
    "      background-color: var(--action-primary);",
    "      color: var(--text-inverted);",
    "      border: 1px solid var(--border-action-primary);",
    "      border-radius: var(--r-12);",
    "      padding: var(--sp-100) var(--sp-200);",
    "      font-size: 14px;",
    "      line-height: 20px;",
    "      font-weight: 600;",
    "    }",
    "    .toast-error {",
    "      background-color: var(--action-error);",
    "      border-color: var(--border-error);",
    "    }",
    "",
    "    .bottom-nav { display: none; }",
    "",
    "    /* Checkbox touch pill */",
    "    .check-pill {",
    "      display: inline-flex;",
    "      align-items: center;",
    "      gap: var(--sp-75);",
    "      min-height: 40px;",
    "      padding: var(--sp-50) var(--sp-100);",
    "      border-radius: var(--r-8);",
    "      border: 1px solid var(--border-primary);",
    "      background-color: var(--surface-primary);",
    "      color: var(--text-primary);",
    "      cursor: pointer;",
    "      font-size: 14px;",
    "      line-height: 20px;",
    "      font-weight: 600;",
    "      user-select: none;",
    "      transition: background-color var(--dur-hover) var(--ease-out), border-color var(--dur-hover) var(--ease-out);",
    "    }",
    "    .check-pill.checked {",
    "      background-color: var(--surface-success-subtle);",
    "      border-color: var(--border-success);",
    "      color: var(--text-success);",
    "    }",
    "    .check-pill input[type=\"checkbox\"] {",
    "      width: 18px;",
    "      height: 18px;",
    "      accent-color: var(--action-primary);",
    "      margin: 0;",
    "    }",
    "",
    "    /* Chart bars (Flat fills, zero gradients) */",
    "    .bar-list { display: flex; flex-direction: column; gap: var(--sp-200); }",
    "    .bar-row-head {",
    "      display: flex;",
    "      justify-content: space-between;",
    "      font-size: 14px;",
    "      line-height: 20px;",
    "      margin-bottom: var(--sp-50);",
    "      gap: var(--sp-75);",
    "    }",
    "    .bar-track {",
    "      height: 8px;",
    "      background-color: var(--surface-primary-hover);",
    "      border-radius: var(--r-full);",
    "      overflow: hidden;",
    "    }",
    "    .bar-fill {",
    "      height: 100%;",
    "      background-color: var(--action-primary);",
    "      border-radius: var(--r-full);",
    "      transition: width var(--dur-layout) var(--ease-out);",
    "    }",
    "    .bar-fill-gold { background-color: var(--surface-accent); }",
    "",
    "    /* Responsive Breakpoints */",
    "    @media (max-width: 1120px) {",
    "      .bento-top, .bento-lower { grid-template-columns: minmax(0, 1fr); }",
    "      .action-dock { grid-template-columns: repeat(3, minmax(0, 1fr)); }",
    "    }",
    "",
    "    @media (max-width: 959px) {",
    "      .sidebar {",
    "        transform: translateX(-105%);",
    "        width: 276px;",
    "        max-width: 84vw;",
    "      }",
    "      .sidebar.open { transform: translateX(0); }",
    "      .sidebar-divider-v { display: none; }",
    "      .sidebar-close-btn { display: inline-flex; }",
    "      .main-wrap { margin-left: 0; }",
    "      .btn-menu-mobile { display: inline-flex; }",
    "      .topbar-shell { padding: var(--sp-100) var(--sp-200) var(--sp-50); }",
    "      .topbar { padding: var(--sp-100); gap: var(--sp-75); }",
    "      .topbar-actions { gap: var(--sp-50); }",
    "      .tb-label-desktop { display: none; }",
    "      .tb-btn { padding: 0; width: 44px; min-height: 44px; }",
    "      .tb-btn span { display: none; }",
    "      .topbar-title { font-size: 16px; line-height: 24px; }",
    "      .voice-banner { width: calc(100% - 32px); }",
    "      .content-area {",
    "        padding: var(--sp-100) var(--sp-200) calc(var(--bottomnav-h) + 32px + env(safe-area-inset-bottom));",
    "      }",
    "      body.on-input-view .content-area {",
    "        padding-bottom: calc(108px + env(safe-area-inset-bottom));",
    "      }",
    "      .card { padding: var(--sp-200); }",
    "      .grid-2, .grid-3, .input-pos-grid { grid-template-columns: minmax(0, 1fr); }",
    "      .grid-4 { grid-template-columns: repeat(2, minmax(0, 1fr)); }",
    "      .action-dock { grid-template-columns: repeat(2, minmax(0, 1fr)); }",
    "      .sticky-col { position: static; order: -1; }",
    "      .desktop-submit-box { display: none; }",
    "      .btn, .check-pill { min-height: 44px; }",
    "      .input, .select, .textarea { font-size: 16px; min-height: 44px; }",
    "",
    "      .bottom-nav {",
    "        display: grid;",
    "        grid-template-columns: repeat(5, minmax(0, 1fr));",
    "        gap: var(--sp-50);",
    "        position: fixed;",
    "        left: 0;",
    "        right: 0;",
    "        bottom: 0;",
    "        z-index: 30;",
    "        background-color: var(--surface-secondary);",
    "        border-top: 1px solid var(--border-primary);",
    "        padding: var(--sp-75) var(--sp-75) calc(var(--sp-75) + env(safe-area-inset-bottom));",
    "      }",
    "      body.on-input-view .bottom-nav { display: none; }",
    "      .bnav-btn {",
    "        min-height: 48px;",
    "        border: none;",
    "        background-color: transparent;",
    "        color: var(--text-secondary);",
    "        display: flex;",
    "        flex-direction: column;",
    "        align-items: center;",
    "        justify-content: center;",
    "        gap: var(--sp-25);",
    "        font-size: 12px;",
    "        line-height: 16px;",
    "        font-weight: 500;",
    "        cursor: pointer;",
    "        border-radius: var(--r-8);",
    "        padding: var(--sp-50) var(--sp-25);",
    "        transition: background-color var(--dur-hover) var(--ease-out), color var(--dur-hover) var(--ease-out);",
    "      }",
    "      .bnav-btn.active {",
    "        color: var(--text-info);",
    "        background-color: var(--surface-info-subtle);",
    "        font-weight: 600;",
    "      }",
    "",
    "      .mobile-checkout-dock {",
    "        display: none;",
    "        position: fixed;",
    "        left: 0;",
    "        right: 0;",
    "        bottom: 0;",
    "        z-index: 30;",
    "        background-color: var(--surface-secondary);",
    "        border-top: 1px solid var(--border-primary);",
    "        padding: var(--sp-100) var(--sp-200) calc(var(--sp-100) + env(safe-area-inset-bottom));",
    "        align-items: center;",
    "        justify-content: space-between;",
    "        gap: var(--sp-100);",
    "      }",
    "      body.on-input-view .mobile-checkout-dock { display: flex; }",
    "",
    "      .toast {",
    "        left: var(--sp-200);",
    "        right: var(--sp-200);",
    "        bottom: calc(var(--bottomnav-h) + 16px + env(safe-area-inset-bottom));",
    "        max-width: none;",
    "        text-align: center;",
    "      }",
    "      body.on-input-view .toast {",
    "        bottom: calc(84px + env(safe-area-inset-bottom));",
    "      }",
    "    }",
    "",
    "    @media (max-width: 520px) {",
    "      .topbar { flex-wrap: wrap; row-gap: var(--sp-75); }",
    "      .topbar-title-wrap { flex: 1 1 calc(100% - 56px); }",
    "      .topbar-actions {",
    "        width: 100%;",
    "        display: grid;",
    "        grid-template-columns: repeat(4, minmax(0, 1fr));",
    "        gap: var(--sp-75);",
    "      }",
    "      .tb-btn { width: 100%; }",
    "      .seg-control-4 { grid-template-columns: repeat(2, minmax(0, 1fr)); }",
    "      .hero-metrics { grid-template-columns: repeat(2, minmax(0, 1fr)); }",
    "      .hero-metrics > :last-child { grid-column: span 2; }",
    "      .hero-big { font-size: 30px; line-height: 36px; }",
    "      .bahan-row { grid-template-columns: 22px minmax(0, 1fr) 104px 40px; gap: 6px; }",
    "      .period-card { padding: var(--sp-200); }",
    "      .period-controls { width: 100%; flex-direction: column; align-items: stretch; }",
    "      .period-seg { min-width: 0; width: 100%; grid-template-columns: 0.85fr 0.85fr 1.3fr; }",
    "      .period-seg .seg-btn { font-size: 12px; padding: var(--sp-50) var(--sp-75); }",
    "      .period-picker-row { width: 100%; }",
    "      .period-input { flex: 1; width: 100%; min-width: 0; }",
    "      .mhi-save-bar { flex-direction: column; align-items: stretch; }",
    "      .mhi-save-bar .btn { width: 100%; }",
    "    }",
    "",
    "    @media (prefers-reduced-motion: reduce) {",
    "      *, *::before, *::after { transition: none !important; animation: none !important; }",
    "    }",
    "  </style>",
    "</head>",
    "<body>",
    "  <div class=\"app-shell\">",
    "    <div id=\"drawerBackdrop\" class=\"drawer-backdrop\" aria-hidden=\"true\"></div>",
    "",
    "    <!-- Sidebar / Mobile Navigation Drawer -->",
    "    <aside id=\"sidebar\" class=\"sidebar\" aria-label=\"Navigasi utama Dago Téa\">",
    "      <div class=\"sidebar-brand\">",
    "        <div class=\"brand-mark\" aria-hidden=\"true\">DT</div>",
    "        <div style=\"min-width:0;\">",
    "          <div class=\"brand-title\">Dago Téa</div>",
    "          <div class=\"brand-sub\">POS dan PO Harian</div>",
    "        </div>",
    "        <button type=\"button\" id=\"btnCloseDrawer\" class=\"sidebar-close-btn\" aria-label=\"Tutup menu\">",
    "          <svg class=\"ico\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M18 6L6 18M6 6l12 12\"/></svg>",
    "        </button>",
    "      </div>",
    "",
    "      <nav id=\"sidebarNav\">",
    "        <div class=\"nav-group\">",
    "          <div class=\"nav-group-label\">Utama</div>",
    "          <button type=\"button\" class=\"nav-item active\" data-view=\"dashboard\" aria-current=\"page\">",
    "            <svg class=\"ico\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M3 10.5L12 3l9 7.5V20a1 1 0 0 1-1 1h-5v-6h-6v6H4a1 1 0 0 1-1-1v-9.5Z\"/></svg>",
    "            <span class=\"nav-label\">Dashboard</span>",
    "          </button>",
    "          <button type=\"button\" class=\"nav-item\" data-view=\"menu\">",
    "            <svg class=\"ico\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M7 3v8M5 3v4a2 2 0 0 0 4 0V3M7 11v10M17 3v18M17 3a4 4 0 0 0-4 4v5h4\"/></svg>",
    "            <span class=\"nav-label\">Menu Hari Ini</span>",
    "          </button>",
    "          <button type=\"button\" class=\"nav-item\" data-view=\"input\">",
    "            <svg class=\"ico\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><circle cx=\"12\" cy=\"12\" r=\"9\"/><path d=\"M12 8v8M8 12h8\"/></svg>",
    "            <span class=\"nav-label\">Input Pesanan</span>",
    "          </button>",
    "        </div>",
    "",
    "        <div class=\"nav-group\">",
    "          <div class=\"nav-group-label\">Dapur</div>",
    "          <button type=\"button\" class=\"nav-item\" data-view=\"bank\">",
    "            <svg class=\"ico\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M2 6a3 3 0 0 1 3-3h5a2 2 0 0 1 2 2v14a2 2 0 0 0-2-2H5a3 3 0 0 0-3 3V6Z\"/><path d=\"M22 6a3 3 0 0 0-3-3h-5a2 2 0 0 0-2 2v14a2 2 0 0 1 2-2h5a3 3 0 0 1 3 3V6Z\"/></svg>",
    "            <span class=\"nav-label\">Bank Menu</span>",
    "            <span class=\"nav-pill nav-pill-pin\" data-pin-badge>PIN</span>",
    "          </button>",
    "          <button type=\"button\" class=\"nav-item\" data-view=\"dapur\">",
    "            <svg class=\"ico\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M4 11h16v6a4 4 0 0 1-4 4H8a4 4 0 0 1-4-4v-6Z\"/><path d=\"M2 11h20M9 4v3M12 3v4M15 4v3\"/></svg>",
    "            <span class=\"nav-label\">Rekap Dapur</span>",
    "            <span id=\"navDapurBadge\" class=\"nav-pill nav-pill-count hidden\">0</span>",
    "          </button>",
    "          <button type=\"button\" class=\"nav-item\" data-view=\"pesanan\">",
    "            <svg class=\"ico\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M5 3h14v18l-3-2-2 2-2-2-2 2-2-2-3 2V3Z\"/><path d=\"M8.5 8.5h7M8.5 12.5h7M8.5 16h4\"/></svg>",
    "            <span class=\"nav-label\">Pesanan Harian</span>",
    "          </button>",
    "        </div>",
    "",
    "        <div class=\"nav-group\">",
    "          <div class=\"nav-group-label\">Laporan</div>",
    "          <button type=\"button\" class=\"nav-item\" data-view=\"rekap\">",
    "            <svg class=\"ico\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M10 6h10M10 12h10M10 18h10M4 6l1.5 1.5L8 5M4 12l1.5 1.5L8 11M4 18l1.5 1.5L8 17\"/></svg>",
    "            <span class=\"nav-label\">Rekapitulasi Masakan</span>",
    "          </button>",
    "          <button type=\"button\" class=\"nav-item\" data-view=\"omzet\">",
    "            <svg class=\"ico\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M4 20h16M6 20v-7h3v7M11 20V8h3v12M16 20v-10h3v10\"/></svg>",
    "            <span class=\"nav-label\">Omzet</span>",
    "            <span class=\"nav-pill nav-pill-pin\" data-pin-badge>PIN</span>",
    "          </button>",
    "          <button type=\"button\" class=\"nav-item\" data-view=\"arsip\">",
    "            <svg class=\"ico\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><rect x=\"3\" y=\"4\" width=\"18\" height=\"4\" rx=\"1\"/><path d=\"M5 8v11a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1V8M10 12h4\"/></svg>",
    "            <span class=\"nav-label\">Arsip Penjualan</span>",
    "            <span class=\"nav-pill nav-pill-pin\" data-pin-badge>PIN</span>",
    "          </button>",
    "        </div>",
    "",
    "        <div class=\"nav-group\">",
    "          <div class=\"nav-group-label\">Informasi</div>",
    "          <button type=\"button\" class=\"nav-item\" data-view=\"panduan\">",
    "            <svg class=\"ico\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><circle cx=\"12\" cy=\"12\" r=\"9\"/><path d=\"M12 10v6M12 7h.01\"/></svg>",
    "            <span class=\"nav-label\">Panduan</span>",
    "          </button>",
    "        </div>",
    "      </nav>",
    "",
    "      <div class=\"sidebar-foot\">",
    "        <hr class=\"divider\">",
    "        <div class=\"sidebar-halal\">",
    "          <strong>Halal Indonesia</strong>",
    "          <span class=\"num\">ID00000000000000000</span><br>",
    "          <span id=\"sidebarAddr\">Jl. Contoh Raya No. 10</span>",
    "        </div>",
    "      </div>",
    "    </aside>",
    "    <div class=\"sidebar-divider-v\" aria-hidden=\"true\"></div>",
    "",
    "    <!-- Main Workspace -->",
    "    <div class=\"main-wrap\">",
    "      <div class=\"topbar-shell\">",
    "        <header class=\"topbar\">",
    "          <button type=\"button\" id=\"btnOpenDrawer\" class=\"btn-menu-mobile\" aria-label=\"Buka menu navigasi\" aria-expanded=\"false\">",
    "            <svg class=\"ico\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M4 7h16M4 12h16M4 17h16\"/></svg>",
    "          </button>",
    "",
    "          <div class=\"topbar-title-wrap\">",
    "            <div class=\"topbar-title-row\">",
    "              <div id=\"topbarTitle\" class=\"topbar-title\">Dashboard</div>",
    "              <span id=\"topbarPoBadge\" class=\"badge badge-info hidden\"></span>",
    "            </div>",
    "            <div id=\"topbarMeta\" class=\"topbar-meta\">Memuat data warung...</div>",
    "          </div>",
    "",
    "          <div class=\"topbar-actions\">",
    "            <button type=\"button\" id=\"btnThemeToggle\" class=\"tb-btn tb-btn-icon\" aria-label=\"Ganti tema terang atau gelap\" title=\"Mode Gelap atau Terang\">",
    "              <svg id=\"themeIconSvg\" class=\"ico\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M20 14.5A8 8 0 0 1 9.5 4a8 8 0 1 0 10.5 10.5Z\"/></svg>",
    "            </button>",
    "",
    "            <button type=\"button\" id=\"btnVoiceToggle\" class=\"tb-btn\" aria-pressed=\"false\" title=\"Aktifkan notifikasi suara pesanan baru\">",
    "              <svg class=\"ico\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M6 10a6 6 0 0 1 12 0c0 4 2 5 2 5H4s2-1 2-5Z\"/><path d=\"M10 19a2 2 0 0 0 4 0\"/></svg>",
    "              <span id=\"btnVoiceLabel\">Suara</span>",
    "            </button>",
    "",
    "            <button type=\"button\" id=\"btnOwnerToggle\" class=\"tb-btn\" title=\"Buka atau kunci Mode Pemilik\">",
    "              <svg class=\"ico\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><rect x=\"5\" y=\"11\" width=\"14\" height=\"10\" rx=\"2\"/><path d=\"M8 11V7a4 4 0 0 1 8 0v4\"/></svg>",
    "              <span id=\"btnOwnerLabel\">PIN</span>",
    "            </button>",
    "",
    "            <button type=\"button\" id=\"btnRefreshAll\" class=\"tb-btn\" aria-label=\"Segarkan data\">",
    "              <svg class=\"ico\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M20 11a8 8 0 0 0-14-5L4 8M4 4v4h4M4 13a8 8 0 0 0 14 5l2-2M20 20v-4h-4\"/></svg>",
    "              <span class=\"tb-label-desktop\">Segarkan</span>",
    "            </button>",
    "          </div>",
    "        </header>",
    "      </div>",
    "",
    "      <!-- Voice New Order Alert Banner -->",
    "      <div id=\"voiceBanner\" class=\"voice-banner hidden\" role=\"alert\" aria-live=\"assertive\">",
    "        <div id=\"voiceBannerText\" class=\"voice-banner-text\">Pesanan baru masuk!</div>",
    "        <div class=\"voice-banner-actions\">",
    "          <button type=\"button\" id=\"btnVoiceGoDapur\" class=\"btn btn-primary btn-sm\">Lihat Rekap Dapur</button>",
    "          <button type=\"button\" id=\"btnVoiceDismiss\" class=\"btn btn-secondary btn-sm\">Tandai Terbaca</button>",
    "        </div>",
    "      </div>",
    "",
    "      <main class=\"content-area\">",
    "        <!-- Content-shaped Loading Skeleton (No spinners!) -->",
    "        <div id=\"globalLoading\" class=\"stack-16\" aria-busy=\"true\" aria-label=\"Memuat data Google Sheets\">",
    "          <div class=\"bento-top\">",
    "            <div class=\"card\" style=\"display:flex; flex-direction:column; gap:16px;\">",
    "              <div class=\"bone\" style=\"width:180px; height:16px;\"></div>",
    "              <div class=\"bone\" style=\"width:240px; height:40px;\"></div>",
    "              <div class=\"grid-3\">",
    "                <div class=\"bone\" style=\"height:64px;\"></div>",
    "                <div class=\"bone\" style=\"height:64px;\"></div>",
    "                <div class=\"bone\" style=\"height:64px;\"></div>",
    "              </div>",
    "            </div>",
    "            <div class=\"kpi-stack\">",
    "              <div class=\"kpi-tile\"><div class=\"bone\" style=\"width:120px; height:14px;\"></div><div class=\"bone\" style=\"width:160px; height:28px;\"></div></div>",
    "              <div class=\"kpi-tile\"><div class=\"bone\" style=\"width:140px; height:14px;\"></div><div class=\"bone\" style=\"width:150px; height:28px;\"></div></div>",
    "            </div>",
    "          </div>",
    "          <div class=\"card stack-12\">",
    "            <div class=\"bone\" style=\"width:210px; height:20px;\"></div>",
    "            <div class=\"bone\" style=\"width:100%; height:56px;\"></div>",
    "            <div class=\"bone\" style=\"width:100%; height:56px;\"></div>",
    "          </div>",
    "        </div>",
    "",
    "        <div id=\"globalError\" class=\"card hidden\" style=\"border-color:var(--border-error); background-color:var(--surface-error-subtle);\">",
    "          <div style=\"display:flex; align-items:center; gap:10px; margin-bottom:8px; color:var(--text-error);\">",
    "            <svg class=\"ico ico-lg\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M12 4L3 19h18L12 4Z\"/><path d=\"M12 10v4M12 17h.01\"/></svg>",
    "            <h2 style=\"color:var(--text-error); font-size:18px;\">Gagal menyinkronkan Google Sheets</h2>",
    "          </div>",
    "          <p id=\"globalErrorText\" style=\"margin:0 0 16px; color:var(--text-primary); font-size:14px;\"></p>",
    "          <button type=\"button\" id=\"btnGlobalRetry\" class=\"btn btn-danger\">Coba Muat Ulang</button>",
    "        </div>",
    "",
    "        <!-- VIEW 1: DASHBOARD -->",
    "        <section id=\"view-dashboard\" class=\"view-section stack-16 hidden\" aria-label=\"Dashboard\"></section>",
    "",
    "        <!-- VIEW 2: MENU HARI INI -->",
    "        <section id=\"view-menu\" class=\"view-section stack-16 hidden\" aria-label=\"Menu Hari Ini\"></section>",
    "",
    "        <!-- VIEW 3: INPUT PESANAN -->",
    "        <section id=\"view-input\" class=\"view-section stack-16 hidden\" aria-label=\"Input Pesanan\"></section>",
    "",
    "        <!-- VIEW 4: BANK MENU (PIN) -->",
    "        <section id=\"view-bank\" class=\"view-section stack-16 hidden\" aria-label=\"Bank Menu\"></section>",
    "",
    "        <!-- VIEW 5: REKAP DAPUR -->",
    "        <section id=\"view-dapur\" class=\"view-section stack-16 hidden\" aria-label=\"Rekap Dapur\"></section>",
    "",
    "        <!-- VIEW 6: PESANAN HARIAN -->",
    "        <section id=\"view-pesanan\" class=\"view-section stack-16 hidden\" aria-label=\"Pesanan Harian\"></section>",
    "",
    "        <!-- VIEW 7: REKAPITULASI MASAKAN HARIAN -->",
    "        <section id=\"view-rekap\" class=\"view-section stack-16 hidden\" aria-label=\"Rekapitulasi Masakan Harian\"></section>",
    "",
    "        <!-- VIEW 8: OMZET (PIN) -->",
    "        <section id=\"view-omzet\" class=\"view-section stack-16 hidden\" aria-label=\"Omzet\"></section>",
    "",
    "        <!-- VIEW 9: ARSIP PENJUALAN (PIN) -->",
    "        <section id=\"view-arsip\" class=\"view-section stack-16 hidden\" aria-label=\"Arsip Penjualan\"></section>",
    "",
    "        <!-- VIEW 10: PANDUAN -->",
    "        <section id=\"view-panduan\" class=\"view-section stack-16 hidden\" aria-label=\"Panduan\"></section>",
    "      </main>",
    "    </div>",
    "  </div>",
    "",
    "  <!-- Mobile Bottom Navigation (5 Tabs, Phosphor 1.75px stroke) -->",
    "  <nav id=\"bottomNav\" class=\"bottom-nav\" aria-label=\"Navigasi cepat\">",
    "    <button type=\"button\" class=\"bnav-btn active\" data-view=\"dashboard\">",
    "      <svg class=\"ico ico-lg\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M3 10.5L12 3l9 7.5V20a1 1 0 0 1-1 1h-5v-6h-6v6H4a1 1 0 0 1-1-1v-9.5Z\"/></svg>",
    "      <span>Home</span>",
    "    </button>",
    "    <button type=\"button\" class=\"bnav-btn\" data-view=\"input\">",
    "      <svg class=\"ico ico-lg\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><circle cx=\"12\" cy=\"12\" r=\"9\"/><path d=\"M12 8v8M8 12h8\"/></svg>",
    "      <span>Input</span>",
    "    </button>",
    "    <button type=\"button\" class=\"bnav-btn\" data-view=\"dapur\">",
    "      <svg class=\"ico ico-lg\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M4 11h16v6a4 4 0 0 1-4 4H8a4 4 0 0 1-4-4v-6Z\"/><path d=\"M2 11h20M9 4v3M12 3v4M15 4v3\"/></svg>",
    "      <span>Dapur</span>",
    "    </button>",
    "    <button type=\"button\" class=\"bnav-btn\" data-view=\"pesanan\">",
    "      <svg class=\"ico ico-lg\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M5 3h14v18l-3-2-2 2-2-2-2 2-2-2-3 2V3Z\"/><path d=\"M8.5 8.5h7M8.5 12.5h7M8.5 16h4\"/></svg>",
    "      <span>Pesanan</span>",
    "    </button>",
    "    <button type=\"button\" class=\"bnav-btn\" data-view=\"rekap\">",
    "      <svg class=\"ico ico-lg\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M10 6h10M10 12h10M10 18h10M4 6l1.5 1.5L8 5M4 12l1.5 1.5L8 11M4 18l1.5 1.5L8 17\"/></svg>",
    "      <span>Rekap</span>",
    "    </button>",
    "  </nav>",
    "",
    "  <!-- Mobile Sticky Checkout Dock (Input Pesanan only) -->",
    "  <div id=\"mobileCheckoutDock\" class=\"mobile-checkout-dock\">",
    "    <div style=\"min-width:0;\">",
    "      <div id=\"dockSummaryMeta\" style=\"font-size:12px; color:var(--text-secondary); font-weight:500;\">0 menu dipilih</div>",
    "      <div id=\"dockTotalRp\" class=\"num\" style=\"font-size:20px; line-height:28px; font-weight:600; color:var(--text-primary);\">Rp0</div>",
    "    </div>",
    "    <div style=\"display:flex; gap:8px; flex-shrink:0;\">",
    "      <button type=\"button\" id=\"btnDockClear\" class=\"btn btn-secondary btn-sm\">Reset</button>",
    "      <button type=\"button\" id=\"btnDockSubmit\" class=\"btn btn-primary btn-sm\">Simpan Pesanan</button>",
    "    </div>",
    "  </div>",
    "",
    "  <!-- Owner PIN Modal -->",
    "  <div id=\"pinModal\" class=\"modal-backdrop hidden\" role=\"dialog\" aria-modal=\"true\" aria-labelledby=\"pinModalTitle\">",
    "    <div class=\"modal-box\">",
    "      <div class=\"modal-head\">",
    "        <h2 id=\"pinModalTitle\" style=\"font-size:18px; color:var(--emerald-900);\">Masukkan PIN Pemilik</h2>",
    "        <button type=\"button\" id=\"btnClosePinModal\" class=\"btn btn-secondary btn-sm modal-head-close\" aria-label=\"Tutup modal PIN\">",
    "          <svg width=\"18\" height=\"18\" viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2.4\" stroke-linecap=\"round\"><path d=\"M18 6L6 18M6 6l12 12\"/></svg>",
    "        </button>",
    "      </div>",
    "      <p style=\"margin:0 0 12px; font-size:13.5px; color:var(--muted);\">",
    "        Akses <strong>Bank Menu (HPP)</strong>, <strong>Omzet</strong>, <strong>Arsip Penjualan</strong>, dan total laba bersih khusus untuk Pemilik.",
    "      </p>",
    "      <form id=\"pinForm\">",
    "        <div class=\"field\">",
    "          <label for=\"pinInput\">PIN Pemilik (4 sampai 8 digit)</label>",
    "          <input id=\"pinInput\" class=\"input num\" type=\"password\" inputmode=\"numeric\" autocomplete=\"off\" maxlength=\"8\" placeholder=\"Contoh: 123456\" required>",
    "        </div>",
    "        <div id=\"pinError\" class=\"inline-err hidden\"></div>",
    "        <div class=\"modal-actions\">",
    "          <button type=\"button\" id=\"btnCancelPin\" class=\"btn btn-secondary\">Batal</button>",
    "          <button type=\"submit\" id=\"btnSubmitPin\" class=\"btn btn-primary\">Buka Mode Pemilik</button>",
    "        </div>",
    "      </form>",
    "    </div>",
    "  </div>",
    "",
    "  <!-- Add / Edit Bank Menu Modal -->",
    "  <div id=\"bankModal\" class=\"modal-backdrop hidden\" role=\"dialog\" aria-modal=\"true\" aria-labelledby=\"bankModalTitle\">",
    "    <div class=\"modal-box modal-box-lg\">",
    "      <div class=\"modal-head\">",
    "        <h2 id=\"bankModalTitle\" style=\"font-size:18px; color:var(--emerald-900);\">Edit Bank Menu</h2>",
    "        <button type=\"button\" id=\"btnCloseBankModal\" class=\"btn btn-secondary btn-sm modal-head-close\" aria-label=\"Tutup modal Bank Menu\">",
    "          <svg width=\"18\" height=\"18\" viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2.4\" stroke-linecap=\"round\"><path d=\"M18 6L6 18M6 6l12 12\"/></svg>",
    "        </button>",
    "      </div>",
    "      <form id=\"bankForm\" class=\"stack-12\">",
    "        <input type=\"hidden\" id=\"bkRow\" value=\"\">",
    "        <div class=\"grid-2\">",
    "          <div class=\"field\">",
    "            <label for=\"bkKat\">Kategori</label>",
    "            <select id=\"bkKat\" class=\"select\">",
    "              <option value=\"Menu Sarapan\">Menu Sarapan</option>",
    "              <option value=\"Menu Utama\">Menu Utama</option>",
    "              <option value=\"Lauk &amp; Tambahan\">Lauk &amp; Tambahan</option>",
    "              <option value=\"Menu Sayuran\">Menu Sayuran</option>",
    "              <option value=\"Paket Spesial\">Paket Spesial</option>",
    "            </select>",
    "          </div>",
    "          <div class=\"field\">",
    "            <label for=\"bkNama\">Nama Menu</label>",
    "            <input id=\"bkNama\" class=\"input\" type=\"text\" required placeholder=\"Contoh: Ayam Bakar Madu\">",
    "          </div>",
    "        </div>",
    "        <div class=\"grid-2\">",
    "          <div class=\"field\">",
    "            <label for=\"bkHarga\">Harga Jual (Rp)</label>",
    "            <input id=\"bkHarga\" class=\"input num\" type=\"number\" min=\"0\" step=\"100\" required placeholder=\"15000\">",
    "          </div>",
    "          <div class=\"field\">",
    "            <label for=\"bkHpp\">HPP / Modal Total (Rp)</label>",
    "            <input id=\"bkHpp\" class=\"input num\" type=\"number\" min=\"0\" step=\"1\" placeholder=\"Isi langsung atau hitung dari bahan\">",
    "            <div id=\"bkHppAutoNote\" class=\"hidden\" style=\"font-size:12px; color:var(--text-info); font-weight:600; margin-top:2px;\"></div>",
    "          </div>",
    "        </div>",
    "",
    "        <div class=\"bahan-section\">",
    "          <div class=\"bahan-head\">",
    "            <div>",
    "              <strong style=\"font-size:14px; color:var(--text-primary);\">Rincian Bahan Masakan (Opsional)</strong>",
    "              <div style=\"font-size:12px; color:var(--text-secondary);\">Tambahkan bahan satu per satu (maks 40 item) untuk menghitung HPP otomatis.</div>",
    "            </div>",
    "            <div style=\"display:flex; align-items:center; gap:6px;\">",
    "              <span id=\"bkBahanCountBadge\" class=\"badge badge-neutral\">0 / 40 bahan</span>",
    "              <button type=\"button\" id=\"btnClearBahan\" class=\"btn btn-secondary btn-sm hidden\">Kosongkan</button>",
    "            </div>",
    "          </div>",
    "",
    "          <div>",
    "            <div style=\"font-size:11.5px; font-weight:600; color:var(--text-secondary); margin-bottom:4px;\">Tambah cepat bumbu umum:</div>",
    "            <div id=\"bkQuickBahanRow\" class=\"chip-row\"></div>",
    "          </div>",
    "",
    "          <div id=\"bkBahanList\" class=\"bahan-scroll\"></div>",
    "          <datalist id=\"bkBahanSuggest\"></datalist>",
    "",
    "          <div style=\"display:flex; justify-content:space-between; align-items:center; gap:8px; flex-wrap:wrap;\">",
    "            <button type=\"button\" id=\"btnAddBahan\" class=\"btn btn-secondary btn-sm\">+ Tambah Bahan</button>",
    "            <span id=\"bkBahanSumMeta\" class=\"num\" style=\"font-size:13px; font-weight:600; color:var(--text-primary);\"></span>",
    "          </div>",
    "        </div>",
    "",
    "        <div id=\"bkHppPreview\" class=\"hpp-preview-bar\">",
    "          <div>",
    "            <div class=\"hpp-preview-lbl\">Total HPP</div>",
    "            <div id=\"bkPrevHpp\" class=\"hpp-preview-val\">-</div>",
    "          </div>",
    "          <div>",
    "            <div class=\"hpp-preview-lbl\">Laba / Porsi</div>",
    "            <div id=\"bkPrevLaba\" class=\"hpp-preview-val\">-</div>",
    "          </div>",
    "          <div>",
    "            <div class=\"hpp-preview-lbl\">Margin</div>",
    "            <div id=\"bkPrevMargin\" class=\"hpp-preview-val\">-</div>",
    "          </div>",
    "        </div>",
    "",
    "        <label class=\"check-pill\" id=\"bkAktifWrap\">",
    "          <input type=\"checkbox\" id=\"bkAktif\">",
    "          <span>Langsung aktifkan di Menu Hari Ini</span>",
    "        </label>",
    "        <div id=\"bankModalErr\" class=\"inline-err hidden\"></div>",
    "        <div class=\"modal-actions\">",
    "          <button type=\"button\" id=\"btnCancelBank\" class=\"btn btn-secondary\">Batal</button>",
    "          <button type=\"submit\" id=\"btnSaveBank\" class=\"btn btn-primary\">Simpan ke Bank Menu</button>",
    "        </div>",
    "      </form>",
    "    </div>",
    "  </div>",
    "",
    "  <!-- Edit Pesanan & Menu Modal -->",
    "  <div id=\"editOrderModal\" class=\"modal-backdrop hidden\" role=\"dialog\" aria-modal=\"true\" aria-labelledby=\"editOrderTitle\">",
    "    <div class=\"modal-box modal-box-lg\">",
    "      <div class=\"modal-head\">",
    "        <h2 id=\"editOrderTitle\" style=\"font-size:18px; color:var(--emerald-900);\">Edit Pesanan</h2>",
    "        <button type=\"button\" id=\"btnCloseEditOrder\" class=\"btn btn-secondary btn-sm modal-head-close\" aria-label=\"Tutup modal edit pesanan\">",
    "          <svg width=\"18\" height=\"18\" viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2.4\" stroke-linecap=\"round\"><path d=\"M18 6L6 18M6 6l12 12\"/></svg>",
    "        </button>",
    "      </div>",
    "      <form id=\"editOrderForm\" class=\"stack-12\">",
    "        <div class=\"field\">",
    "          <label>Layanan</label>",
    "          <div id=\"eoLayananSeg\" class=\"seg-control\">",
    "            <button type=\"button\" class=\"seg-btn active\" data-eo-layanan=\"Ambil Sendiri\">Ambil Sendiri</button>",
    "            <button type=\"button\" class=\"seg-btn\" data-eo-layanan=\"Antar\">Antar</button>",
    "            <button type=\"button\" class=\"seg-btn\" data-eo-layanan=\"Makan di Tempat\">Makan di Tempat</button>",
    "          </div>",
    "        </div>",
    "        <div id=\"eoMejaWrap\" class=\"field hidden\">",
    "          <label>Nomor Meja</label>",
    "          <div id=\"eoMejaSeg\" class=\"seg-control\">",
    "            <button type=\"button\" class=\"seg-btn active\" data-eo-meja=\"1\">Meja 1</button>",
    "            <button type=\"button\" class=\"seg-btn\" data-eo-meja=\"2\">Meja 2</button>",
    "            <button type=\"button\" class=\"seg-btn\" data-eo-meja=\"3\">Meja 3</button>",
    "          </div>",
    "        </div>",
    "        <div class=\"grid-2\">",
    "          <div class=\"field\">",
    "            <label id=\"eoNamaLabel\" for=\"eoNama\">Nama Pembeli *</label>",
    "            <input id=\"eoNama\" class=\"input\" type=\"text\">",
    "          </div>",
    "          <div class=\"field\">",
    "            <label for=\"eoWa\">Nomor WA (opsional)</label>",
    "            <input id=\"eoWa\" class=\"input num\" type=\"tel\" inputmode=\"tel\">",
    "          </div>",
    "        </div>",
    "        <div id=\"eoAlamatWrap\" class=\"field hidden\">",
    "          <label for=\"eoAlamat\">Alamat Pengantaran</label>",
    "          <input id=\"eoAlamat\" class=\"input\" type=\"text\" placeholder=\"Jl. Contoh Raya...\">",
    "        </div>",
    "        <div class=\"field\">",
    "          <label for=\"eoCatatan\">Catatan Khusus</label>",
    "          <input id=\"eoCatatan\" class=\"input\" type=\"text\" placeholder=\"Contoh: sambal dipisah\">",
    "        </div>",
    "        <div id=\"eoDiskonWrap\" class=\"field hidden\">",
    "          <label for=\"eoDiskon\">Diskon Khusus Pemilik (Rp)</label>",
    "          <input id=\"eoDiskon\" class=\"input num\" type=\"number\" min=\"0\" step=\"500\" placeholder=\"0\">",
    "        </div>",
    "",
    "        <hr class=\"divider\">",
    "        <div class=\"stack-12\">",
    "          <div style=\"display:flex; justify-content:space-between; align-items:center; gap:8px; flex-wrap:wrap;\">",
    "            <strong style=\"font-size:14px; color:var(--text-primary);\">Ubah / Tambah / Ganti Menu</strong>",
    "            <label class=\"check-pill\" id=\"eoShowAllWrap\" style=\"min-height:38px; padding:2px 10px; font-size:12.5px;\">",
    "              <input type=\"checkbox\" id=\"eoShowAll\">",
    "              <span>Tampilkan menu nonaktif</span>",
    "            </label>",
    "          </div>",
    "          <input id=\"eoMenuSearch\" class=\"input\" type=\"search\" placeholder=\"Cari menu untuk ditambah atau diganti (misal: babat, paru)...\">",
    "          <div id=\"eoMenuListWrap\" class=\"stack-12 edit-menu-scroll\"></div>",
    "        </div>",
    "",
    "        <div id=\"eoSummaryBox\" class=\"card card-mint\" style=\"padding:11px 12px;\">",
    "          <div style=\"display:flex; justify-content:space-between; align-items:baseline; gap:8px; flex-wrap:wrap;\">",
    "            <span id=\"eoSummaryMeta\" style=\"font-size:13px; font-weight:700; color:var(--muted);\">0 menu</span>",
    "            <strong id=\"eoSummaryRp\" class=\"num\" style=\"font-size:18px; color:var(--emerald-900);\">Rp0</strong>",
    "          </div>",
    "          <div id=\"eoSummaryDiff\" style=\"font-size:12.5px; color:var(--muted); margin-top:4px;\"></div>",
    "        </div>",
    "        <div id=\"eoErr\" class=\"inline-err hidden\"></div>",
    "        <div class=\"modal-actions\">",
    "          <button type=\"button\" id=\"btnCancelEditOrder\" class=\"btn btn-secondary\">Batal</button>",
    "          <button type=\"submit\" id=\"btnSaveEditOrder\" class=\"btn btn-primary\">Simpan Perubahan</button>",
    "        </div>",
    "      </form>",
    "    </div>",
    "  </div>",
    "",
    "  <!-- Bayar Sebagian / DP / Cicilan Modal -->",
    "  <div id=\"payModal\" class=\"modal-backdrop hidden\" role=\"dialog\" aria-modal=\"true\" aria-labelledby=\"payModalTitle\">",
    "    <div class=\"modal-box\">",
    "      <div class=\"modal-head\">",
    "        <h2 id=\"payModalTitle\" style=\"font-size:18px; color:var(--emerald-900);\">Pembayaran &amp; DP</h2>",
    "        <button type=\"button\" id=\"btnClosePayModal\" class=\"btn btn-secondary btn-sm modal-head-close\" aria-label=\"Tutup modal pembayaran\">",
    "          <svg width=\"18\" height=\"18\" viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2.4\" stroke-linecap=\"round\"><path d=\"M18 6L6 18M6 6l12 12\"/></svg>",
    "        </button>",
    "      </div>",
    "      <form id=\"payForm\" class=\"stack-12\">",
    "        <div id=\"payCustomerMeta\" style=\"font-size:13.5px; color:var(--muted);\"></div>",
    "        <div class=\"pay-summary-3\">",
    "          <div class=\"pay-summary-cell\">",
    "            <div class=\"pay-summary-lbl\">Total Tagihan</div>",
    "            <div id=\"payTotVal\" class=\"pay-summary-val num\">Rp0</div>",
    "          </div>",
    "          <div class=\"pay-summary-cell\">",
    "            <div class=\"pay-summary-lbl\">Sudah Bayar</div>",
    "            <div id=\"payPaidVal\" class=\"pay-summary-val num\" style=\"color:var(--success-text);\">Rp0</div>",
    "          </div>",
    "          <div class=\"pay-summary-cell\">",
    "            <div class=\"pay-summary-lbl\">Sisa Tagihan</div>",
    "            <div id=\"paySisaVal\" class=\"pay-summary-val num\" style=\"color:var(--gold-text);\">Rp0</div>",
    "          </div>",
    "        </div>",
    "",
    "        <div class=\"field\">",
    "          <label>Jenis Pencatatan</label>",
    "          <div class=\"seg-control\" style=\"grid-template-columns:repeat(2, minmax(0, 1fr));\">",
    "            <button type=\"button\" class=\"seg-btn active\" data-pay-mode=\"add\">+ Tambah Bayar / DP</button>",
    "            <button type=\"button\" class=\"seg-btn\" data-pay-mode=\"set\">Ubah Total Dibayar</button>",
    "          </div>",
    "        </div>",
    "",
    "        <div class=\"field\">",
    "          <label for=\"payAmountInput\" id=\"payAmountLabel\">Nominal Dibayar Sekarang (Rp)</label>",
    "          <input id=\"payAmountInput\" class=\"input num\" type=\"number\" min=\"0\" step=\"500\" required placeholder=\"Contoh: 20000\">",
    "        </div>",
    "",
    "        <div class=\"chip-row\" id=\"payQuickChips\">",
    "          <button type=\"button\" class=\"chip\" data-pay-quick=\"half\">DP 50%</button>",
    "          <button type=\"button\" class=\"chip\" data-pay-quick=\"full\" id=\"btnPayQuickFull\">Lunasi Sisa</button>",
    "        </div>",
    "",
    "        <div class=\"field\">",
    "          <label>Metode Pembayaran</label>",
    "          <div class=\"seg-control\" style=\"grid-template-columns:repeat(2, minmax(0, 1fr));\">",
    "            <button type=\"button\" class=\"seg-btn active\" data-pay-method=\"Cash\">Cash</button>",
    "            <button type=\"button\" class=\"seg-btn\" data-pay-method=\"QRIS/TF\">Transfer / QRIS</button>",
    "          </div>",
    "        </div>",
    "",
    "        <div id=\"payPreviewBox\" class=\"pay-strip\"></div>",
    "        <div id=\"payErr\" class=\"inline-err hidden\"></div>",
    "        <div class=\"modal-actions\">",
    "          <button type=\"button\" id=\"btnCancelPay\" class=\"btn btn-secondary\">Batal</button>",
    "          <button type=\"submit\" id=\"btnSavePay\" class=\"btn btn-primary\">Simpan Pembayaran</button>",
    "        </div>",
    "      </form>",
    "    </div>",
    "  </div>",
    "",
    "  <!-- Confirmation Modal (replaces native confirm inside iframe) -->",
    "  <div id=\"confirmModal\" class=\"modal-backdrop hidden\" role=\"dialog\" aria-modal=\"true\" aria-labelledby=\"confirmTitle\">",
    "    <div class=\"modal-box\">",
    "      <div class=\"modal-head\">",
    "        <h2 id=\"confirmTitle\" style=\"font-size:18px; color:var(--emerald-900);\">Konfirmasi</h2>",
    "      </div>",
    "      <p id=\"confirmBody\" style=\"margin:0; font-size:14px; color:var(--ink);\"></p>",
    "      <div class=\"modal-actions\">",
    "        <button type=\"button\" id=\"btnConfirmCancel\" class=\"btn btn-secondary\">Batal</button>",
    "        <button type=\"button\" id=\"btnConfirmOk\" class=\"btn btn-primary\">Ya, Lanjutkan</button>",
    "      </div>",
    "    </div>",
    "  </div>",
    "",
    "  <div id=\"toast\" class=\"toast hidden\" role=\"status\" aria-live=\"polite\"></div>",
    "  <audio id=\"chimeAudio\" preload=\"auto\" playsinline class=\"hidden\"></audio>",
    "",
    "  <script>",
    "    (function () {",
    "      var OWNER_TOKEN_KEY = 'dagotea_owner_tok';",
    "      var THEME_KEY = 'dagotea_pos_theme';",
    "      var VOICE_PREF_KEY = 'dagotea_pos_voice';",
    "      var AUTO_REFRESH_MS = 60000;",
    "      var VOICE_POLL_MS = 2000;",
    "      var LOCKED_VIEWS = { bank: true, omzet: true, arsip: true };",
    "      var VIEW_TITLES = {",
    "        dashboard: 'Dashboard',",
    "        menu: 'Menu Hari Ini',",
    "        input: 'Input Pesanan',",
    "        bank: 'Bank Menu',",
    "        dapur: 'Rekap Dapur',",
    "        pesanan: 'Pesanan Harian',",
    "        rekap: 'Rekapitulasi Masakan Harian',",
    "        omzet: 'Omzet & Laba Bersih',",
    "        arsip: 'Arsip Penjualan',",
    "        panduan: 'Panduan'",
    "      };",
    "",
    "      function applyTheme(mode, persist) {",
    "        var next = mode === 'dark' ? 'dark' : 'light';",
    "        document.documentElement.setAttribute('data-theme', next);",
    "        var svg = document.getElementById('themeIconSvg');",
    "        if (svg) {",
    "          svg.innerHTML = next === 'dark'",
    "            ? '<circle cx=\"12\" cy=\"12\" r=\"4\"/><path d=\"M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4\"/>'",
    "            : '<path d=\"M20 14.5A8 8 0 0 1 9.5 4a8 8 0 1 0 10.5 10.5Z\"/>';",
    "        }",
    "        var btn = document.getElementById('btnThemeToggle');",
    "        if (btn) btn.title = next === 'dark' ? 'Beralih ke Mode Terang' : 'Beralih ke Mode Gelap';",
    "        if (persist) {",
    "          try { localStorage.setItem(THEME_KEY, next); } catch (e) {}",
    "        }",
    "      }",
    "",
    "      (function initTheme() {",
    "        var initial = 'light';",
    "        try {",
    "          var qTheme = new URLSearchParams(window.location.search).get('theme');",
    "          if (qTheme === 'dark' || qTheme === 'light') initial = qTheme;",
    "          else {",
    "            var saved = localStorage.getItem(THEME_KEY);",
    "            if (saved === 'dark' || saved === 'light') initial = saved;",
    "          }",
    "        } catch (e) {}",
    "        applyTheme(initial, false);",
    "      })();",
    "",
    "      var state = {",
    "        data: null,",
    "        ownerToken: '',",
    "        view: 'dashboard',",
    "        pendingViewAfterPin: '',",
    "        periods: {",
    "          pesanan: { mode: 'today', date: '', month: '' },",
    "          rekap:   { mode: 'today', date: '', month: '' },",
    "          omzet:   { mode: 'today', date: '', month: '' }",
    "        },",
    "        loading: false,",
    "        pendingRefresh: false,",
    "        pendingRefreshManual: false,",
    "        inputSubmitting: false,",
    "        lastSyncAt: 0,",
    "        lastLocalDateKey: new Date().toDateString(),",
    "        autoRefreshTimer: null,",
    "        menuDirty: {},",
    "        menuSearch: '',",
    "        menuCat: 'Semua',",
    "        inputForm: {",
    "          nama: '',",
    "          noWa: '',",
    "          layanan: 'Ambil Sendiri',",
    "          noMeja: '1',",
    "          alamat: '',",
    "          catatan: '',",
    "          sumber: 'WA Manual',",
    "          sumberTouched: false,",
    "          statusBayar: 'Belum Bayar',",
    "          sudahBayar: '',",
    "          diskon: '',",
    "          tanggalIso: '',",
    "          showInactive: false,",
    "          search: '',",
    "          cat: 'Semua',",
    "          qtyMap: {},",
    "          noteMap: {},",
    "          lastReceipt: null",
    "        },",
    "        editOrder: {",
    "          row: 0,",
    "          nama: '',",
    "          noWa: '',",
    "          layanan: 'Ambil Sendiri',",
    "          noMeja: '1',",
    "          alamat: '',",
    "          catatan: '',",
    "          sumber: 'WA Manual',",
    "          statusBayar: 'Belum Bayar',",
    "          sudahBayar: 0,",
    "          diskon: '',",
    "          oldTotal: 0,",
    "          qtyMap: {},",
    "          noteMap: {},",
    "          search: '',",
    "          showAll: false",
    "        },",
    "        payModal: {",
    "          row: 0,",
    "          nama: '',",
    "          total: 0,",
    "          sudahBayar: 0,",
    "          sisa: 0,",
    "          mode: 'add',",
    "          metode: 'Cash'",
    "        },",
    "        bankSearch: '',",
    "        bankCat: 'Semua',",
    "        bankBahan: [],",
    "        dapurFilter: 'Belum',",
    "        dapurSearch: '',",
    "        pesananFilter: 'Semua',",
    "        pesananSearch: '',",
    "        rekapFilter: 'AUTO',",
    "        voice: {",
    "          active: true,",
    "          audioUnlocked: false,",
    "          timer: null,",
    "          fetching: false,",
    "          fetchStartedAt: 0,",
    "          initialized: false,",
    "          seededInitialData: false,",
    "          lastPingTs: 0,",
    "          lastRevTs: 0,",
    "          tickCount: 0,",
    "          knownIds: {},",
    "          selfOrderRows: {},",
    "          audioCtx: null,",
    "          chimeWavUrl: '',",
    "          lastPollTime: ''",
    "        },",
    "        confirmCallback: null",
    "      };",
    "",
    "      try {",
    "        state.ownerToken = sessionStorage.getItem(OWNER_TOKEN_KEY) || '';",
    "      } catch (e) {}",
    "",
    "      // Helpers",
    "      function esc(v) {",
    "        return String(v == null ? '' : v)",
    "          .replace(/&/g, '&amp;')",
    "          .replace(/</g, '&lt;')",
    "          .replace(/>/g, '&gt;')",
    "          .replace(/\"/g, '&quot;')",
    "          .replace(/'/g, '&#39;');",
    "      }",
    "      function fmtRp(n) {",
    "        var num = Math.round(Number(n) || 0);",
    "        var sign = num < 0 ? '-' : '';",
    "        return sign + 'Rp' + String(Math.abs(num)).replace(/\\B(?=(\\d{3})+(?!\\d))/g, '.');",
    "      }",
    "      function fmtQty(n) {",
    "        var v = Math.round((Number(n) || 0) * 100) / 100;",
    "        return String(v);",
    "      }",
    "      function fmtPct(n) {",
    "        if (n === '' || n === null || n === undefined || isNaN(Number(n))) return '-';",
    "        return (Number(n) * 100).toFixed(1).replace(/\\.0$/, '') + '%';",
    "      }",
    "      function statusBadgeClass(st) {",
    "        if (st === 'Lunas Cash' || st === 'Lunas Transfer/QRIS' || st === 'SELESAI' || st === 'AKTIF' || st === 'BUKA') return 'badge-success';",
    "        if (st === 'Kasbon' || st === 'Hampir Habis' || String(st).indexOf('Sisa') === 0 || String(st).indexOf('Bayar Sebagian') === 0) return 'badge-warn';",
    "        if (st === 'HABIS' || st === 'TUTUP' || st === 'Belum Bayar') return 'badge-danger';",
    "        return 'badge-neutral';",
    "      }",
    "      function statusIconSvg(st) {",
    "        var cls = statusBadgeClass(st);",
    "        if (cls === 'badge-success') return '<svg class=\"ico ico-sm\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><circle cx=\"12\" cy=\"12\" r=\"9\"/><path d=\"M8.5 12.5l2.5 2.5 4.5-5\"/></svg>';",
    "        if (cls === 'badge-warn') return '<svg class=\"ico ico-sm\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M4 7a2 2 0 0 1 2-2h12a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V7Z\"/><path d=\"M16 12h4v3h-4a1.5 1.5 0 0 1 0-3Z\"/></svg>';",
    "        if (cls === 'badge-danger') return '<svg class=\"ico ico-sm\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><circle cx=\"12\" cy=\"12\" r=\"9\"/><path d=\"M9.5 9.5l5 5M14.5 9.5l-5 5\"/></svg>';",
    "        return '<svg class=\"ico ico-sm\" viewBox=\"0 0 24 24\" aria-hidden=\"true\"><circle cx=\"12\" cy=\"12\" r=\"9\"/><path d=\"M12 10v4M12 7h.01\"/></svg>';",
    "      }",
    "      function renderStatusBadge(st, customLabel) {",
    "        return '<span class=\"badge ' + statusBadgeClass(st) + '\">' + statusIconSvg(st) + '<span>' + esc(customLabel || st) + '</span></span>';",
    "      }",
    "",
    "      var toastTimer = null;",
    "      function showToast(msg, isError) {",
    "        var el = document.getElementById('toast');",
    "        el.textContent = msg;",
    "        el.className = 'toast' + (isError ? ' toast-error' : '');",
    "        clearTimeout(toastTimer);",
    "        toastTimer = setTimeout(function () { el.classList.add('hidden'); }, 3600);",
    "      }",
    "",
    "      function copyText(text, okMsg) {",
    "        if (navigator.clipboard && navigator.clipboard.writeText) {",
    "          navigator.clipboard.writeText(text).then(function () {",
    "            showToast(okMsg || 'Teks berhasil disalin.');",
    "          }).catch(function () { fallbackCopy(text, okMsg); });",
    "        } else {",
    "          fallbackCopy(text, okMsg);",
    "        }",
    "      }",
    "      function fallbackCopy(text, okMsg) {",
    "        var ta = document.createElement('textarea');",
    "        ta.value = text;",
    "        ta.style.position = 'fixed';",
    "        ta.style.opacity = '0';",
    "        document.body.appendChild(ta);",
    "        ta.focus();",
    "        ta.select();",
    "        try {",
    "          document.execCommand('copy');",
    "          showToast(okMsg || 'Teks berhasil disalin.');",
    "        } catch (err) {",
    "          showToast('Salin manual dari kotak teks di atas.', true);",
    "        }",
    "        document.body.removeChild(ta);",
    "      }",
    "",
    "      // Server call helper",
    "      function callServer(fnName, args, onOk, onErr) {",
    "        if (typeof google === 'undefined' || !google.script || !google.script.run) {",
    "          if (onErr) onErr(new Error('Koneksi Apps Script tidak tersedia.'));",
    "          return;",
    "        }",
    "        var runner = google.script.run",
    "          .withSuccessHandler(function (res) { if (onOk) onOk(res); })",
    "          .withFailureHandler(function (err) {",
    "            var msg = (err && err.message) ? err.message : String(err || 'Terjadi gangguan koneksi.');",
    "            if (onErr) onErr(new Error(msg));",
    "            else showToast(msg, true);",
    "          });",
    "        runner[fnName].apply(runner, args || []);",
    "      }",
    "",
    "      // Drawer controls",
    "      function openDrawer() {",
    "        document.getElementById('sidebar').classList.add('open');",
    "        document.getElementById('drawerBackdrop').classList.add('open');",
    "        document.getElementById('btnOpenDrawer').setAttribute('aria-expanded', 'true');",
    "      }",
    "      function closeDrawer() {",
    "        document.getElementById('sidebar').classList.remove('open');",
    "        document.getElementById('drawerBackdrop').classList.remove('open');",
    "        document.getElementById('btnOpenDrawer').setAttribute('aria-expanded', 'false');",
    "      }",
    "",
    "      // Confirm modal",
    "      function openConfirm(title, body, okLabel, cb, isDanger) {",
    "        document.getElementById('confirmTitle').textContent = title;",
    "        document.getElementById('confirmBody').textContent = body;",
    "        var okBtn = document.getElementById('btnConfirmOk');",
    "        okBtn.textContent = okLabel || 'Ya, Lanjutkan';",
    "        okBtn.className = isDanger ? 'btn btn-danger' : 'btn btn-primary';",
    "        state.confirmCallback = cb;",
    "        document.getElementById('confirmModal').classList.remove('hidden');",
    "      }",
    "      function closeConfirm() {",
    "        document.getElementById('confirmModal').classList.add('hidden');",
    "        state.confirmCallback = null;",
    "      }",
    "",
    "      // PIN Modal",
    "      function openPinModal(targetView) {",
    "        state.pendingViewAfterPin = targetView || '';",
    "        document.getElementById('pinError').classList.add('hidden');",
    "        document.getElementById('pinInput').value = '';",
    "        document.getElementById('pinModal').classList.remove('hidden');",
    "        setTimeout(function () { document.getElementById('pinInput').focus(); }, 60);",
    "      }",
    "      function closePinModal() {",
    "        document.getElementById('pinModal').classList.add('hidden');",
    "        state.pendingViewAfterPin = '';",
    "      }",
    "",
    "      // Bank Menu Modal & Per-Item HPP Ingredient Calculator (max 40 items)",
    "      var MAX_BAHAN_ITEMS = 40;",
    "      var DEFAULT_BAHAN_PRESETS = [",
    "        { nama: 'Bawang Putih', biaya: 400 },",
    "        { nama: 'Bawang Merah', biaya: 450 },",
    "        { nama: 'Garam', biaya: 63 },",
    "        { nama: 'Royco', biaya: 250 },",
    "        { nama: 'Minyak Goreng', biaya: 250 },",
    "        { nama: 'Air', biaya: 333 },",
    "        { nama: 'Gas', biaya: 400 },",
    "        { nama: 'Kunyit', biaya: 100 },",
    "        { nama: 'Laja/Laos', biaya: 125 },",
    "        { nama: 'Ketumbar', biaya: 125 },",
    "        { nama: 'Kemiri', biaya: 300 },",
    "        { nama: 'Daun Salam', biaya: 100 },",
    "        { nama: 'Sereh', biaya: 214 },",
    "        { nama: 'Kecap', biaya: 600 },",
    "        { nama: 'Gula Pasir', biaya: 200 },",
    "        { nama: 'Tomat', biaya: 150 },",
    "        { nama: 'Cabe Merah', biaya: 250 },",
    "        { nama: 'Cengek Domba', biaya: 150 },",
    "        { nama: 'Kemangi', biaya: 750 },",
    "        { nama: 'Daun Pisang', biaya: 50 },",
    "        { nama: 'Serundeng', biaya: 150 }",
    "      ];",
    "",
    "      function getKnownBahanMap() {",
    "        var map = {};",
    "        var counts = {};",
    "        for (var d = 0; d < DEFAULT_BAHAN_PRESETS.length; d++) {",
    "          var p = DEFAULT_BAHAN_PRESETS[d];",
    "          map[p.nama.toLowerCase()] = { nama: p.nama, biaya: p.biaya, count: 0 };",
    "        }",
    "        var items = (state.data && state.data.bankMenu && state.data.bankMenu.items) || [];",
    "        for (var i = 0; i < items.length; i++) {",
    "          var bl = items[i].bahan || [];",
    "          for (var j = 0; j < bl.length; j++) {",
    "            var nm = String(bl[j].nama || '').trim();",
    "            var bi = Math.max(0, Math.round(Number(bl[j].biaya) || 0));",
    "            if (!nm) continue;",
    "            var key = nm.toLowerCase();",
    "            counts[key] = (counts[key] || 0) + 1;",
    "            map[key] = { nama: nm, biaya: bi, count: counts[key] };",
    "          }",
    "        }",
    "        return map;",
    "      }",
    "",
    "      function populateBahanSuggestions() {",
    "        var map = getKnownBahanMap();",
    "        var list = [];",
    "        var keys = Object.keys(map);",
    "        for (var i = 0; i < keys.length; i++) list.push(map[keys[i]]);",
    "        list.sort(function (a, b) {",
    "          if (b.count !== a.count) return b.count - a.count;",
    "          return a.nama.localeCompare(b.nama);",
    "        });",
    "        var dl = document.getElementById('bkBahanSuggest');",
    "        if (dl) {",
    "          var opts = '';",
    "          for (var k = 0; k < list.length; k++) {",
    "            opts += '<option value=\"' + esc(list[k].nama) + '\">';",
    "          }",
    "          dl.innerHTML = opts;",
    "        }",
    "        var quickRow = document.getElementById('bkQuickBahanRow');",
    "        if (quickRow) {",
    "          var topQuick = [];",
    "          var quickDefaults = ['Bawang Putih', 'Garam', 'Minyak Goreng', 'Air', 'Gas', 'Royco'];",
    "          var seenQ = {};",
    "          for (var q = 0; q < list.length && topQuick.length < 6; q++) {",
    "            if (list[q].count > 0) {",
    "              topQuick.push(list[q]);",
    "              seenQ[list[q].nama.toLowerCase()] = true;",
    "            }",
    "          }",
    "          for (var qd = 0; qd < quickDefaults.length && topQuick.length < 6; qd++) {",
    "            var dk = quickDefaults[qd].toLowerCase();",
    "            if (!seenQ[dk] && map[dk]) {",
    "              topQuick.push(map[dk]);",
    "              seenQ[dk] = true;",
    "            }",
    "          }",
    "          var qHtml = '';",
    "          for (var t = 0; t < topQuick.length; t++) {",
    "            qHtml += '<button type=\"button\" class=\"chip\" data-quick-bahan-nama=\"' + esc(topQuick[t].nama) + '\" data-quick-bahan-biaya=\"' + topQuick[t].biaya + '\">+ ' + esc(topQuick[t].nama) + '</button>';",
    "          }",
    "          quickRow.innerHTML = qHtml;",
    "        }",
    "      }",
    "",
    "      function syncBankHppPreview() {",
    "        var list = state.bankBahan || [];",
    "        var hasRows = list.length > 0;",
    "        var sum = 0;",
    "        var validCount = 0;",
    "        for (var i = 0; i < list.length; i++) {",
    "          var bi = Math.max(0, Math.round(Number(list[i].biaya) || 0));",
    "          if (String(list[i].nama || '').trim() || bi > 0) {",
    "            validCount++;",
    "            sum += bi;",
    "          }",
    "        }",
    "        var hppInp = document.getElementById('bkHpp');",
    "        var noteEl = document.getElementById('bkHppAutoNote');",
    "        var badgeEl = document.getElementById('bkBahanCountBadge');",
    "        var sumMeta = document.getElementById('bkBahanSumMeta');",
    "        var btnAdd = document.getElementById('btnAddBahan');",
    "        var btnClr = document.getElementById('btnClearBahan');",
    "",
    "        if (badgeEl) {",
    "          badgeEl.textContent = list.length + ' / ' + MAX_BAHAN_ITEMS + ' bahan';",
    "          badgeEl.className = 'badge ' + (list.length >= MAX_BAHAN_ITEMS ? 'badge-warn' : (list.length > 0 ? 'badge-info' : 'badge-neutral'));",
    "        }",
    "        if (btnAdd) {",
    "          btnAdd.disabled = list.length >= MAX_BAHAN_ITEMS;",
    "          btnAdd.textContent = list.length >= MAX_BAHAN_ITEMS ? 'Batas 40 bahan tercapai' : '+ Tambah Bahan';",
    "        }",
    "        if (btnClr) btnClr.classList.toggle('hidden', !hasRows);",
    "",
    "        if (hasRows) {",
    "          if (hppInp) {",
    "            hppInp.value = String(sum);",
    "            hppInp.readOnly = true;",
    "          }",
    "          if (noteEl) {",
    "            noteEl.textContent = 'Otomatis dihitung dari ' + validCount + ' item bahan masakan';",
    "            noteEl.classList.remove('hidden');",
    "          }",
    "          if (sumMeta) sumMeta.textContent = 'Total ' + validCount + ' bahan: ' + fmtRp(sum);",
    "        } else {",
    "          if (hppInp) hppInp.readOnly = false;",
    "          if (noteEl) noteEl.classList.add('hidden');",
    "          if (sumMeta) sumMeta.textContent = '';",
    "        }",
    "",
    "        var harga = Math.max(0, Math.round(Number(document.getElementById('bkHarga').value) || 0));",
    "        var hppStr = hppInp ? String(hppInp.value || '').trim() : '';",
    "        var hppVal = hppStr === '' ? null : Math.max(0, Math.round(Number(hppStr) || 0));",
    "        var prevHpp = document.getElementById('bkPrevHpp');",
    "        var prevLaba = document.getElementById('bkPrevLaba');",
    "        var prevMarg = document.getElementById('bkPrevMargin');",
    "        if (hppVal === null) {",
    "          if (prevHpp) prevHpp.textContent = '-';",
    "          if (prevLaba) { prevLaba.textContent = '-'; prevLaba.style.color = 'var(--text-primary)'; }",
    "          if (prevMarg) prevMarg.textContent = '-';",
    "        } else {",
    "          var laba = harga - hppVal;",
    "          var marg = harga > 0 ? (laba / harga) : 0;",
    "          if (prevHpp) prevHpp.textContent = fmtRp(hppVal);",
    "          if (prevLaba) {",
    "            prevLaba.textContent = fmtRp(laba);",
    "            prevLaba.style.color = laba < 0 ? 'var(--text-error)' : 'var(--text-success)';",
    "          }",
    "          if (prevMarg) prevMarg.textContent = harga > 0 ? fmtPct(marg) : '-';",
    "        }",
    "      }",
    "",
    "      function renderBankBahanList(focusIdx) {",
    "        var wrap = document.getElementById('bkBahanList');",
    "        if (!wrap) return;",
    "        var list = state.bankBahan || [];",
    "        if (list.length === 0) {",
    "          wrap.innerHTML = '<div style=\"font-size:13px; color:var(--text-secondary); padding:4px 0;\">Belum ada rincian bahan. Isi HPP langsung di atas, atau klik <strong>+ Tambah Bahan</strong> untuk menghitung per item bahan masakan.</div>';",
    "          syncBankHppPreview();",
    "          return;",
    "        }",
    "        var html = '';",
    "        for (var i = 0; i < list.length; i++) {",
    "          var b = list[i];",
    "          html += '' +",
    "            '<div class=\"bahan-row\">' +",
    "              '<span class=\"bahan-idx\">' + (i + 1) + '.</span>' +",
    "              '<input type=\"text\" class=\"input\" list=\"bkBahanSuggest\" data-bahan-nama=\"' + i + '\" aria-label=\"Nama bahan ke ' + (i + 1) + '\" placeholder=\"Nama bahan (misal: Bawang Putih)\" value=\"' + esc(b.nama) + '\">' +",
    "              '<input type=\"number\" min=\"0\" step=\"1\" class=\"input num\" data-bahan-biaya=\"' + i + '\" aria-label=\"Biaya bahan ke ' + (i + 1) + ' dalam rupiah\" placeholder=\"Rp / porsi\" value=\"' + esc(b.biaya === '' || b.biaya === undefined ? '' : b.biaya) + '\">' +",
    "              '<button type=\"button\" class=\"bahan-del-btn\" data-bahan-del=\"' + i + '\" aria-label=\"Hapus bahan baris ' + (i + 1) + '\">' +",
    "                '<svg width=\"16\" height=\"16\" viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2.2\" stroke-linecap=\"round\"><path d=\"M18 6L6 18M6 6l12 12\"/></svg>' +",
    "              '</button>' +",
    "            '</div>';",
    "        }",
    "        wrap.innerHTML = html;",
    "        syncBankHppPreview();",
    "        if (typeof focusIdx === 'number' && focusIdx >= 0 && focusIdx < list.length) {",
    "          var targetInp = wrap.querySelector('[data-bahan-nama=\"' + focusIdx + '\"]');",
    "          if (targetInp) {",
    "            targetInp.focus();",
    "            wrap.scrollTop = wrap.scrollHeight;",
    "          }",
    "        }",
    "      }",
    "",
    "      function addBankBahanRow(nama, biaya, shouldFocus) {",
    "        if (state.bankBahan.length >= MAX_BAHAN_ITEMS) {",
    "          showToast('Maksimal ' + MAX_BAHAN_ITEMS + ' item bahan masakan per menu.', true);",
    "          return;",
    "        }",
    "        state.bankBahan.push({",
    "          nama: nama || '',",
    "          biaya: (biaya !== undefined && biaya !== '') ? String(biaya) : ''",
    "        });",
    "        renderBankBahanList(shouldFocus ? (state.bankBahan.length - 1) : -1);",
    "      }",
    "",
    "      function openBankModal(item) {",
    "        document.getElementById('bankModalErr').classList.add('hidden');",
    "        var isEdit = item && item.row;",
    "        document.getElementById('bankModalTitle').textContent = isEdit ? ('Edit Menu & HPP (' + item.kode + ')') : 'Tambah Menu Baru ke Bank Menu';",
    "        document.getElementById('bkRow').value = isEdit ? item.row : '';",
    "        document.getElementById('bkKat').value = (item && item.kategori) || 'Menu Utama';",
    "        document.getElementById('bkNama').value = (item && item.nama) || '';",
    "        document.getElementById('bkHarga').value = (item && item.harga !== '') ? item.harga : '';",
    "        document.getElementById('bkHpp').value = (item && item.hpp !== '') ? item.hpp : '';",
    "        var srcBahan = (item && item.bahan && item.bahan.length) ? item.bahan : [];",
    "        state.bankBahan = srcBahan.map(function (x) {",
    "          return { nama: String(x.nama || ''), biaya: x.biaya !== undefined ? String(x.biaya) : '' };",
    "        });",
    "        var aktifChk = document.getElementById('bkAktif');",
    "        aktifChk.checked = !isEdit;",
    "        document.getElementById('bkAktifWrap').classList.toggle('checked', aktifChk.checked);",
    "        populateBahanSuggestions();",
    "        renderBankBahanList(-1);",
    "        document.getElementById('bankModal').classList.remove('hidden');",
    "        setTimeout(function () { document.getElementById('bkNama').focus(); }, 60);",
    "      }",
    "      function closeBankModal() {",
    "        document.getElementById('bankModal').classList.add('hidden');",
    "      }",
    "",
    "      function findOrderByRow(rowNum) {",
    "        if (!state.data) return null;",
    "        var list = (state.data.pesananHarian && state.data.pesananHarian.items) || [];",
    "        for (var i = 0; i < list.length; i++) {",
    "          if (list[i].row === rowNum) return list[i];",
    "        }",
    "        var kasbonList = (state.data.omzet && state.data.omzet.daftarKasbon) || [];",
    "        for (var j = 0; j < kasbonList.length; j++) {",
    "          if (kasbonList[j].row === rowNum) return kasbonList[j];",
    "        }",
    "        var dashList = (state.data.dashboard && state.data.dashboard.keuangan && state.data.dashboard.keuangan.perluDitagih) || [];",
    "        for (var k = 0; k < dashList.length; k++) {",
    "          if (dashList[k].row === rowNum) return dashList[k];",
    "        }",
    "        return null;",
    "      }",
    "",
    "      // Edit Pesanan & Menu Modal helpers",
    "      function getAllMenuItemsForEdit() {",
    "        var list = (state.data && state.data.menuHariIni && state.data.menuHariIni.items) || [];",
    "        return list.filter(function (m) { return !!m.nama; });",
    "      }",
    "      function splitDetailParts(detailStr) {",
    "        var s = String(detailStr || '');",
    "        var parts = [];",
    "        var cur = '';",
    "        var depth = 0;",
    "        for (var i = 0; i < s.length; i++) {",
    "          var ch = s.charAt(i);",
    "          if (ch === '[') { depth++; cur += ch; }",
    "          else if (ch === ']') { if (depth > 0) depth--; cur += ch; }",
    "          else if (ch === ',' && depth === 0) {",
    "            if (cur.trim()) parts.push(cur.trim());",
    "            cur = '';",
    "          } else {",
    "            cur += ch;",
    "          }",
    "        }",
    "        if (cur.trim()) parts.push(cur.trim());",
    "        return parts;",
    "      }",
    "      function renderDetailWithNotesHtml(detailStr) {",
    "        var parts = splitDetailParts(detailStr);",
    "        if (parts.length === 0) return esc(detailStr || '');",
    "        var out = [];",
    "        for (var i = 0; i < parts.length; i++) {",
    "          var m = parts[i].match(/^(.+?)\\s*\\[([^\\]]+)\\]$/);",
    "          if (m) {",
    "            out.push('<span>' + esc(m[1].trim()) + '<span class=\"detail-note-chip\">' + esc(m[2].trim()) + '</span></span>');",
    "          } else {",
    "            out.push('<span>' + esc(parts[i]) + '</span>');",
    "          }",
    "        }",
    "        return out.join(', ');",
    "      }",
    "      function parseDetailToQtyAndNotes(detailStr, allMenus) {",
    "        var qtyMap = {};",
    "        var noteMap = {};",
    "        if (!detailStr) return { qtyMap: qtyMap, noteMap: noteMap };",
    "        var byName = {};",
    "        for (var i = 0; i < allMenus.length; i++) {",
    "          byName[allMenus[i].nama.toLowerCase().trim()] = allMenus[i].kode;",
    "        }",
    "        var parts = splitDetailParts(detailStr);",
    "        for (var p = 0; p < parts.length; p++) {",
    "          var m = parts[p].trim().match(/^(\\d+(?:[.,]\\d+)?)\\s*x\\s+(.+?)(?:\\s*\\[([^\\]]*)\\])?$/i);",
    "          if (!m) continue;",
    "          var q = parseFloat(m[1].replace(',', '.')) || 0;",
    "          var code = byName[m[2].toLowerCase().trim()];",
    "          var note = String(m[3] || '').trim();",
    "          if (code && q > 0) {",
    "            var cur = parseFloat(String(qtyMap[code] || '0')) || 0;",
    "            qtyMap[code] = String(Math.round((cur + q) * 100) / 100);",
    "            if (note) noteMap[code] = noteMap[code] ? (noteMap[code] + '; ' + note) : note;",
    "          }",
    "        }",
    "        return { qtyMap: qtyMap, noteMap: noteMap };",
    "      }",
    "      function buildEditOrderMenuListHtml() {",
    "        var eo = state.editOrder;",
    "        var all = getAllMenuItemsForEdit();",
    "        var q = eo.search.toLowerCase();",
    "        var picked = [];",
    "        var others = [];",
    "        for (var i = 0; i < all.length; i++) {",
    "          var m = all[i];",
    "          var curVal = eo.qtyMap[m.kode] || '';",
    "          var curNum = parseFloat(String(curVal).replace(',', '.')) || 0;",
    "          if (!eo.showAll && !m.aktif && curNum <= 0) continue;",
    "          if (q && m.nama.toLowerCase().indexOf(q) === -1 && m.kode.toLowerCase().indexOf(q) === -1) continue;",
    "          if (curNum > 0) picked.push(m);",
    "          else others.push(m);",
    "        }",
    "        var merged = picked.concat(others);",
    "        if (merged.length === 0) {",
    "          return '<p style=\"margin:6px 0; color:var(--muted); font-size:13px;\">Menu tidak ditemukan. Centang \"Tampilkan menu nonaktif\" untuk mencari dari seluruh Bank Menu.</p>';",
    "        }",
    "        var html = '';",
    "        for (var j = 0; j < merged.length; j++) {",
    "          var item = merged[j];",
    "          var qv = eo.qtyMap[item.kode] || '';",
    "          var qn = parseFloat(String(qv).replace(',', '.')) || 0;",
    "          var sub = qn > 0 ? Math.round(qn * item.harga) : 0;",
    "          var noteVal = (eo.noteMap && eo.noteMap[item.kode]) || '';",
    "          html += '' +",
    "            '<div class=\"menu-pick-card menu-pick-card-col ' + (qn > 0 ? 'has-qty' : '') + '\">' +",
    "              '<div class=\"menu-pick-row\">' +",
    "                '<div class=\"menu-pick-info\">' +",
    "                  '<div class=\"menu-pick-name\">' + esc(item.nama) + (!item.aktif ? ' <span class=\"badge badge-neutral\">Nonaktif</span>' : '') + '</div>' +",
    "                  '<div class=\"menu-pick-meta\">' +",
    "                    '<strong class=\"num\" style=\"color:var(--emerald-900);\">' + esc(fmtRp(item.harga)) + '</strong>' +",
    "                    '<span>' + esc(item.kode) + '</span>' +",
    "                    (sub > 0 ? '<strong class=\"num\" style=\"color:var(--gold-text);\">Subtotal ' + esc(fmtRp(sub)) + '</strong>' : '') +",
    "                    (qn <= 0 ? '<button type=\"button\" class=\"btn-item-note-toggle\" data-eo-open-note=\"' + esc(item.kode) + '\">+ Catatan</button>' : '') +",
    "                  '</div>' +",
    "                '</div>' +",
    "                '<div class=\"stepper\">' +",
    "                  '<button type=\"button\" class=\"step-btn\" data-eo-step=\"-1\" data-kode=\"' + esc(item.kode) + '\" aria-label=\"Kurangi ' + esc(item.nama) + '\">-</button>' +",
    "                  '<input type=\"text\" inputmode=\"decimal\" class=\"qty-input num\" data-eo-qty=\"' + esc(item.kode) + '\" aria-label=\"Jumlah ' + esc(item.nama) + '\" placeholder=\"0\" value=\"' + esc(qv) + '\">' +",
    "                  '<button type=\"button\" class=\"step-btn step-btn-plus\" data-eo-step=\"1\" data-kode=\"' + esc(item.kode) + '\" aria-label=\"Tambah ' + esc(item.nama) + '\">+</button>' +",
    "                '</div>' +",
    "              '</div>' +",
    "              '<div class=\"menu-pick-note-wrap ' + (qn > 0 ? '' : 'hidden') + '\">' +",
    "                '<input type=\"text\" class=\"input menu-note-input\" data-eo-note=\"' + esc(item.kode) + '\" aria-label=\"Catatan untuk ' + esc(item.nama) + '\" placeholder=\"Catatan menu ini (opsional, misal: paha, sambal pisah, tidak pedas)...\" value=\"' + esc(noteVal) + '\">' +",
    "              '</div>' +",
    "            '</div>';",
    "        }",
    "        return html;",
    "      }",
    "      function fmtIsoToDmy(iso) {",
    "        var m = String(iso || '').match(/^(\\d{4})-(\\d{2})-(\\d{2})$/);",
    "        return m ? (m[3] + '/' + m[2] + '/' + m[1]) : String(iso || '');",
    "      }",
    "      function parseNamaMeja(nama, layanan) {",
    "        var s = String(nama || '').trim();",
    "        if (layanan === 'Makan di Tempat') {",
    "          var m = s.match(/^Meja\\s*([123])(?:\\s*\\((.*)\\))?$/i);",
    "          if (m) return { noMeja: m[1], cleanNama: String(m[2] || '').trim() };",
    "        }",
    "        return { noMeja: '1', cleanNama: s };",
    "      }",
    "      function syncEditOrderSummary() {",
    "        var eo = state.editOrder;",
    "        var all = getAllMenuItemsForEdit();",
    "        var count = 0, porsi = 0, subtotal = 0;",
    "        for (var i = 0; i < all.length; i++) {",
    "          var qn = parseFloat(String(eo.qtyMap[all[i].kode] || '').replace(',', '.')) || 0;",
    "          if (qn > 0) {",
    "            qn = Math.round(qn * 100) / 100;",
    "            count++;",
    "            porsi = Math.round((porsi + qn) * 100) / 100;",
    "            subtotal += Math.round(qn * all[i].harga);",
    "          }",
    "        }",
    "        var rawDisc = Math.max(0, Math.round(Number(eo.diskon) || 0));",
    "        var disc = Math.min(subtotal, rawDisc);",
    "        var total = Math.max(0, subtotal - disc);",
    "        document.getElementById('eoSummaryMeta').textContent = count + ' menu (' + fmtQty(porsi) + ' porsi)' + (disc > 0 ? (' · Diskon ' + fmtRp(disc)) : '');",
    "        document.getElementById('eoSummaryRp').textContent = fmtRp(total);",
    "        var diff = total - eo.oldTotal;",
    "        var diffStr = (disc > 0 ? ('Subtotal ' + fmtRp(subtotal) + ' · Diskon ' + fmtRp(disc) + ' | ') : '') +",
    "          'Total awal ' + fmtRp(eo.oldTotal) + (diff === 0 ? ' (tidak berubah)' : (diff > 0 ? (' (+' + fmtRp(diff) + ')') : (' (-' + fmtRp(Math.abs(diff)) + ')')));",
    "        if (eo.statusBayar.indexOf('Bayar Sebagian') === 0) {",
    "          var newSisa = Math.max(0, total - eo.sudahBayar);",
    "          diffStr += ' | Sudah bayar ' + fmtRp(eo.sudahBayar) + ' -> Sisa baru ' + fmtRp(newSisa);",
    "        }",
    "        document.getElementById('eoSummaryDiff').textContent = diffStr;",
    "      }",
    "      function syncEditOrderNamaUi() {",
    "        var isDineIn = state.editOrder.layanan === 'Makan di Tempat';",
    "        document.getElementById('eoMejaWrap').classList.toggle('hidden', !isDineIn);",
    "        document.getElementById('eoAlamatWrap').classList.toggle('hidden', state.editOrder.layanan !== 'Antar');",
    "        document.getElementById('eoNamaLabel').textContent = isDineIn ? 'Nama Pembeli (opsional)' : 'Nama Pembeli *';",
    "        document.getElementById('eoNama').placeholder = isDineIn ? ('Opsional (otomatis: Meja ' + state.editOrder.noMeja + ')') : 'Contoh: Bu Ani';",
    "        var mBtns = document.querySelectorAll('#eoMejaSeg [data-eo-meja]');",
    "        for (var k = 0; k < mBtns.length; k++) {",
    "          mBtns[k].classList.toggle('active', mBtns[k].getAttribute('data-eo-meja') === state.editOrder.noMeja);",
    "        }",
    "      }",
    "      function openEditOrderModal(rowNum) {",
    "        var ord = findOrderByRow(rowNum);",
    "        if (!ord) { showToast('Data pesanan tidak ditemukan.', true); return; }",
    "        var isOwner = !!(state.data && state.data.isOwner);",
    "        var all = getAllMenuItemsForEdit();",
    "        var parsedDetail = parseDetailToQtyAndNotes(ord.detail, all);",
    "        var qMap = {};",
    "        var nMap = parsedDetail.noteMap || {};",
    "        var dItems = (state.data.rekapDapur && state.data.rekapDapur.items) || [];",
    "        var foundInDapur = false;",
    "        for (var i = 0; i < dItems.length; i++) {",
    "          if (dItems[i].idOrder === rowNum && dItems[i].kode && dItems[i].qty > 0) {",
    "            foundInDapur = true;",
    "            var cur = parseFloat(String(qMap[dItems[i].kode] || '0')) || 0;",
    "            qMap[dItems[i].kode] = String(Math.round((cur + dItems[i].qty) * 100) / 100);",
    "          }",
    "        }",
    "        if (!foundInDapur) qMap = parsedDetail.qtyMap;",
    "",
    "        var parsedNm = parseNamaMeja(ord.nama, ord.layanan || 'Ambil Sendiri');",
    "        state.editOrder = {",
    "          row: ord.row,",
    "          nama: parsedNm.cleanNama,",
    "          noWa: ord.wa || '',",
    "          layanan: ord.layanan || 'Ambil Sendiri',",
    "          noMeja: parsedNm.noMeja,",
    "          alamat: ord.alamat || '',",
    "          catatan: ord.catatan || '',",
    "          sumber: ord.sumber || 'WA Manual',",
    "          statusBayar: ord.statusBayar || 'Belum Bayar',",
    "          sudahBayar: ord.sudahBayar || 0,",
    "          diskon: ord.diskon > 0 ? String(ord.diskon) : '',",
    "          oldTotal: ord.total || 0,",
    "          qtyMap: qMap,",
    "          noteMap: nMap,",
    "          search: '',",
    "          showAll: false",
    "        };",
    "        document.getElementById('editOrderTitle').textContent = 'Edit Pesanan #' + ord.row + ' (' + ord.nama + ')';",
    "        document.getElementById('eoNama').value = state.editOrder.nama;",
    "        document.getElementById('eoWa').value = state.editOrder.noWa;",
    "        document.getElementById('eoAlamat').value = state.editOrder.alamat;",
    "        document.getElementById('eoCatatan').value = state.editOrder.catatan;",
    "        document.getElementById('eoDiskon').value = state.editOrder.diskon;",
    "        document.getElementById('eoDiskonWrap').classList.toggle('hidden', !isOwner);",
    "        document.getElementById('eoMenuSearch').value = '';",
    "        document.getElementById('eoShowAll').checked = false;",
    "        document.getElementById('eoShowAllWrap').classList.remove('checked');",
    "        document.getElementById('eoErr').classList.add('hidden');",
    "",
    "        var lBtns = document.querySelectorAll('#eoLayananSeg [data-eo-layanan]');",
    "        for (var b = 0; b < lBtns.length; b++) {",
    "          lBtns[b].classList.toggle('active', lBtns[b].getAttribute('data-eo-layanan') === state.editOrder.layanan);",
    "        }",
    "        syncEditOrderNamaUi();",
    "        document.getElementById('eoMenuListWrap').innerHTML = buildEditOrderMenuListHtml();",
    "        syncEditOrderSummary();",
    "        document.getElementById('editOrderModal').classList.remove('hidden');",
    "      }",
    "      function closeEditOrderModal() {",
    "        document.getElementById('editOrderModal').classList.add('hidden');",
    "      }",
    "",
    "      // Pay / DP Modal helpers",
    "      function syncPayModalPreview() {",
    "        var pm = state.payModal;",
    "        var inp = document.getElementById('payAmountInput');",
    "        var rawAmt = Math.max(0, Math.round(Number(inp ? inp.value : 0) || 0));",
    "        var nextPaid = pm.mode === 'add' ? (pm.sudahBayar + rawAmt) : rawAmt;",
    "        var nextSisa = Math.max(0, pm.total - nextPaid);",
    "        var box = document.getElementById('payPreviewBox');",
    "        if (!box) return;",
    "        if (nextPaid <= 0) {",
    "          box.innerHTML = 'Status setelah simpan: <strong>Belum Bayar</strong> (Sisa ' + esc(fmtRp(pm.total)) + ')';",
    "        } else if (pm.total > 0 && nextPaid >= pm.total) {",
    "          var lunasLbl = pm.metode === 'QRIS/TF' ? 'Lunas Transfer/QRIS' : 'Lunas Cash';",
    "          box.innerHTML = 'Status setelah simpan: <strong style=\"color:var(--success-text);\">' + esc(lunasLbl) + '</strong> (Lunas 100%)';",
    "        } else {",
    "          var dpLbl = pm.metode === 'QRIS/TF' ? 'Bayar Sebagian (QRIS/TF)' : 'Bayar Sebagian (Cash)';",
    "          box.innerHTML = 'Status: <strong>' + esc(dpLbl) + '</strong> | Sudah bayar <strong class=\"num\">' + esc(fmtRp(nextPaid)) + '</strong> | Sisa <strong class=\"num\" style=\"color:var(--gold-text);\">' + esc(fmtRp(nextSisa)) + '</strong>';",
    "        }",
    "      }",
    "      function openPayModal(rowNum, presetMethod) {",
    "        var ord = findOrderByRow(rowNum);",
    "        if (!ord) { showToast('Data pesanan tidak ditemukan.', true); return; }",
    "        var defaultMet = presetMethod || (ord.statusBayar.indexOf('QRIS') !== -1 ? 'QRIS/TF' : 'Cash');",
    "        state.payModal = {",
    "          row: ord.row,",
    "          nama: ord.nama,",
    "          total: ord.total || 0,",
    "          sudahBayar: ord.sudahBayar || 0,",
    "          sisa: ord.sisaTagihan !== undefined ? ord.sisaTagihan : (ord.total || 0),",
    "          mode: 'add',",
    "          metode: defaultMet",
    "        };",
    "        document.getElementById('payModalTitle').textContent = 'Pembayaran & DP #' + ord.row;",
    "        document.getElementById('payCustomerMeta').innerHTML = '<strong>' + esc(ord.nama) + '</strong> | ' + esc(ord.detail);",
    "        document.getElementById('payTotVal').textContent = fmtRp(state.payModal.total);",
    "        document.getElementById('payPaidVal').textContent = fmtRp(state.payModal.sudahBayar);",
    "        document.getElementById('paySisaVal').textContent = fmtRp(state.payModal.sisa);",
    "        document.getElementById('payAmountLabel').textContent = 'Nominal Dibayar Sekarang (Rp)';",
    "        document.getElementById('payAmountInput').value = '';",
    "        document.getElementById('btnPayQuickFull').textContent = 'Lunasi Sisa (' + fmtRp(state.payModal.sisa) + ')';",
    "        document.getElementById('payErr').classList.add('hidden');",
    "",
    "        var mBtns = document.querySelectorAll('[data-pay-mode]');",
    "        for (var i = 0; i < mBtns.length; i++) mBtns[i].classList.toggle('active', mBtns[i].getAttribute('data-pay-mode') === 'add');",
    "        var tBtns = document.querySelectorAll('[data-pay-method]');",
    "        for (var j = 0; j < tBtns.length; j++) tBtns[j].classList.toggle('active', tBtns[j].getAttribute('data-pay-method') === defaultMet);",
    "",
    "        syncPayModalPreview();",
    "        document.getElementById('payModal').classList.remove('hidden');",
    "        setTimeout(function () { document.getElementById('payAmountInput').focus(); }, 60);",
    "      }",
    "      function closePayModal() {",
    "        document.getElementById('payModal').classList.add('hidden');",
    "      }",
    "",
    "      // Monitor Suara (Web Audio + HTML5 WAV Fallback + Indonesian SpeechSynthesis)",
    "      function buildChimeWavUrl() {",
    "        if (state.voice.chimeWavUrl) return state.voice.chimeWavUrl;",
    "        try {",
    "          var sr = 22050;",
    "          var dur = 0.95;",
    "          var totalSamples = Math.floor(sr * dur);",
    "          var buf = new ArrayBuffer(44 + totalSamples * 2);",
    "          var view = new DataView(buf);",
    "          var writeStr = function (off, s) {",
    "            for (var i = 0; i < s.length; i++) view.setUint8(off + i, s.charCodeAt(i));",
    "          };",
    "          writeStr(0, 'RIFF');",
    "          view.setUint32(4, 36 + totalSamples * 2, true);",
    "          writeStr(8, 'WAVE');",
    "          writeStr(12, 'fmt ');",
    "          view.setUint32(16, 16, true);",
    "          view.setUint16(20, 1, true);",
    "          view.setUint16(22, 1, true);",
    "          view.setUint32(24, sr, true);",
    "          view.setUint32(28, sr * 2, true);",
    "          view.setUint16(32, 2, true);",
    "          view.setUint16(34, 16, true);",
    "          writeStr(36, 'data');",
    "          view.setUint32(40, totalSamples * 2, true);",
    "          var notes = [",
    "            { f: 880, t0: 0.0, t1: 0.22 },",
    "            { f: 1174.66, t0: 0.16, t1: 0.44 },",
    "            { f: 880, t0: 0.48, t1: 0.68 },",
    "            { f: 1174.66, t0: 0.64, t1: 0.93 }",
    "          ];",
    "          for (var n = 0; n < totalSamples; n++) {",
    "            var t = n / sr;",
    "            var sample = 0;",
    "            for (var k = 0; k < notes.length; k++) {",
    "              var nt = notes[k];",
    "              if (t >= nt.t0 && t <= nt.t1) {",
    "                var env = Math.sin(Math.PI * ((t - nt.t0) / (nt.t1 - nt.t0)));",
    "                sample += Math.sin(2 * Math.PI * nt.f * t) * env * 0.55;",
    "              }",
    "            }",
    "            sample = Math.max(-1, Math.min(1, sample));",
    "            view.setInt16(44 + n * 2, Math.round(sample * 32767), true);",
    "          }",
    "          var bytes = new Uint8Array(buf);",
    "          var bin = '';",
    "          for (var b = 0; b < bytes.length; b++) bin += String.fromCharCode(bytes[b]);",
    "          state.voice.chimeWavUrl = 'data:audio/wav;base64,' + btoa(bin);",
    "        } catch (err) {}",
    "        return state.voice.chimeWavUrl;",
    "      }",
    "",
    "      function syncVoiceButtonUi() {",
    "        var btn = document.getElementById('btnVoiceToggle');",
    "        var lbl = document.getElementById('btnVoiceLabel');",
    "        if (!btn || !lbl) return;",
    "        btn.classList.remove('tb-btn-voice-on', 'tb-btn-owner-on');",
    "        if (!state.voice.active) {",
    "          btn.setAttribute('aria-pressed', 'false');",
    "          lbl.textContent = 'Suara Mati';",
    "          btn.title = 'Klik untuk mengaktifkan notifikasi suara pesanan baru';",
    "        } else if (!state.voice.audioUnlocked) {",
    "          btn.classList.add('tb-btn-owner-on');",
    "          btn.setAttribute('aria-pressed', 'true');",
    "          lbl.textContent = 'Ketuk Suara';",
    "          btn.title = 'Monitor aktif; ketuk sekali agar browser mengizinkan bunyi otomatis';",
    "        } else {",
    "          btn.classList.add('tb-btn-voice-on');",
    "          btn.setAttribute('aria-pressed', 'true');",
    "          lbl.textContent = 'Suara Aktif';",
    "          btn.title = 'Notifikasi suara pesanan baru aktif (klik untuk mematikan)';",
    "        }",
    "      }",
    "",
    "      function ensureAudio() {",
    "        var Ctx = window.AudioContext || window.webkitAudioContext;",
    "        if (!Ctx) return null;",
    "        if (!state.voice.audioCtx) state.voice.audioCtx = new Ctx();",
    "        if (state.voice.audioCtx.state === 'suspended' && typeof state.voice.audioCtx.resume === 'function') {",
    "          state.voice.audioCtx.resume().catch(function () {});",
    "        }",
    "        return state.voice.audioCtx;",
    "      }",
    "",
    "      function ensureChimeElement() {",
    "        var el = document.getElementById('chimeAudio');",
    "        if (!el) return null;",
    "        var url = buildChimeWavUrl();",
    "        if (url && el.getAttribute('src') !== url) {",
    "          el.setAttribute('src', url);",
    "          try { el.load(); } catch (e) {}",
    "        }",
    "        return el;",
    "      }",
    "",
    "      function unlockAudioOnce() {",
    "        try {",
    "          var el = ensureChimeElement();",
    "          if (el) {",
    "            el.muted = true;",
    "            el.volume = 1.0;",
    "            var pEl = el.play();",
    "            if (pEl && typeof pEl.then === 'function') {",
    "              pEl.then(function () {",
    "                el.pause();",
    "                el.currentTime = 0;",
    "                el.muted = false;",
    "                state.voice.audioUnlocked = true;",
    "                syncVoiceButtonUi();",
    "              }).catch(function () {",
    "                el.muted = false;",
    "              });",
    "            } else {",
    "              el.pause();",
    "              el.currentTime = 0;",
    "              el.muted = false;",
    "              state.voice.audioUnlocked = true;",
    "            }",
    "          }",
    "          var ctx = ensureAudio();",
    "          if (ctx) {",
    "            var silentBuf = ctx.createBuffer(1, 1, 22050);",
    "            var src = ctx.createBufferSource();",
    "            src.buffer = silentBuf;",
    "            src.connect(ctx.destination);",
    "            src.start(0);",
    "            if (typeof ctx.resume === 'function') {",
    "              ctx.resume().then(function () {",
    "                if (ctx.state === 'running') {",
    "                  state.voice.audioUnlocked = true;",
    "                  syncVoiceButtonUi();",
    "                }",
    "              }).catch(function () {});",
    "            } else if (ctx.state === 'running') {",
    "              state.voice.audioUnlocked = true;",
    "            }",
    "          }",
    "          if (window.speechSynthesis && typeof SpeechSynthesisUtterance !== 'undefined') {",
    "            var warm = new SpeechSynthesisUtterance('');",
    "            warm.volume = 0;",
    "            window.speechSynthesis.speak(warm);",
    "          }",
    "        } catch (err) {}",
    "        syncVoiceButtonUi();",
    "      }",
    "",
    "      function notifyParentAudio(payload) {",
    "        try {",
    "          if (window.parent && window.parent !== window) {",
    "            window.parent.postMessage(payload, '*');",
    "          }",
    "        } catch (err) {}",
    "      }",
    "",
    "      function playChime(onBlocked) {",
    "        var played = false;",
    "        try {",
    "          if (navigator.vibrate) navigator.vibrate([220, 110, 220]);",
    "        } catch (vErr) {}",
    "",
    "        // Engine 1: Persistent pre-unlocked HTML5 <audio> element (most reliable inside setInterval & mobile)",
    "        try {",
    "          var el = ensureChimeElement();",
    "          if (el) {",
    "            el.muted = false;",
    "            el.volume = 1.0;",
    "            el.currentTime = 0;",
    "            var pr = el.play();",
    "            if (pr && typeof pr.then === 'function') {",
    "              pr.then(function () {",
    "                state.voice.audioUnlocked = true;",
    "                syncVoiceButtonUi();",
    "              }).catch(function () {",
    "                // Fallback to Engine 2 Web Audio if <audio> blocked",
    "                playWebAudioChime(onBlocked);",
    "              });",
    "              played = true;",
    "            } else {",
    "              played = true;",
    "            }",
    "          }",
    "        } catch (e0) {}",
    "",
    "        if (!played) {",
    "          playWebAudioChime(onBlocked);",
    "        }",
    "      }",
    "",
    "      function playWebAudioChime(onBlocked) {",
    "        try {",
    "          var ctx = ensureAudio();",
    "          if (!ctx) {",
    "            if (onBlocked) onBlocked();",
    "            return;",
    "          }",
    "          var run = function () {",
    "            var now = ctx.currentTime;",
    "            var notes = [",
    "              { f: 880, t: 0.0, d: 0.24 },",
    "              { f: 1174.66, t: 0.18, d: 0.32 },",
    "              { f: 880, t: 0.56, d: 0.24 },",
    "              { f: 1174.66, t: 0.74, d: 0.36 }",
    "            ];",
    "            for (var i = 0; i < notes.length; i++) {",
    "              var osc = ctx.createOscillator();",
    "              var gain = ctx.createGain();",
    "              osc.type = 'triangle';",
    "              osc.frequency.setValueAtTime(notes[i].f, now + notes[i].t);",
    "              gain.gain.setValueAtTime(0.001, now + notes[i].t);",
    "              gain.gain.exponentialRampToValueAtTime(0.9, now + notes[i].t + 0.02);",
    "              gain.gain.exponentialRampToValueAtTime(0.001, now + notes[i].t + notes[i].d);",
    "              osc.connect(gain);",
    "              gain.connect(ctx.destination);",
    "              osc.start(now + notes[i].t);",
    "              osc.stop(now + notes[i].t + notes[i].d + 0.02);",
    "            }",
    "          };",
    "          if (ctx.state === 'suspended' && typeof ctx.resume === 'function') {",
    "            ctx.resume().then(function () {",
    "              if (ctx.state === 'running') run();",
    "              else if (onBlocked) onBlocked();",
    "            }).catch(function () {",
    "              if (onBlocked) onBlocked();",
    "            });",
    "          } else if (ctx.state === 'running') {",
    "            run();",
    "          } else if (onBlocked) {",
    "            onBlocked();",
    "          }",
    "        } catch (e1) {",
    "          if (onBlocked) onBlocked();",
    "        }",
    "      }",
    "",
    "      function speakOrder(text) {",
    "        if (!window.speechSynthesis) return;",
    "        try {",
    "          if (typeof window.speechSynthesis.resume === 'function') window.speechSynthesis.resume();",
    "          window.speechSynthesis.cancel();",
    "          var u = new SpeechSynthesisUtterance(text);",
    "          u.lang = 'id-ID';",
    "          u.rate = 1.0;",
    "          u.volume = 1.0;",
    "          window.speechSynthesis.speak(u);",
    "        } catch (err) {}",
    "      }",
    "",
    "      function orderVoiceKey(rowNum, nama, jam) {",
    "        return String(rowNum || 0) + '|' + String(nama || '').trim().toLowerCase() + '|' + String(jam || '').trim();",
    "      }",
    "",
    "      function processIncomingOrders(orders, triggerRefresh, isFastPing) {",
    "        var list = orders || [];",
    "        var nowMs = Date.now();",
    "        if (!state.voice.initialized && !isFastPing) {",
    "          for (var i = 0; i < list.length; i++) {",
    "            var initKey = orderVoiceKey(list[i].rowNum || list[i].row, list[i].nama, list[i].jam);",
    "            state.voice.knownIds[initKey] = true;",
    "            if (list[i].id) state.voice.knownIds[list[i].id] = true;",
    "          }",
    "          state.voice.initialized = true;",
    "          return;",
    "        }",
    "        if (isFastPing) state.voice.initialized = true;",
    "        var fresh = [];",
    "        for (var j = 0; j < list.length; j++) {",
    "          var ord = list[j];",
    "          var rNum = ord.rowNum || ord.row || 0;",
    "          var key = orderVoiceKey(rNum, ord.nama, ord.jam);",
    "          var seen = state.voice.knownIds[key] || (ord.id && state.voice.knownIds[ord.id]);",
    "          if (!seen) {",
    "            state.voice.knownIds[key] = true;",
    "            if (ord.id) state.voice.knownIds[ord.id] = true;",
    "            var selfAt = state.voice.selfOrderRows[rNum] || 0;",
    "            if (!selfAt || (nowMs - selfAt) > 30000) {",
    "              fresh.push(ord);",
    "            }",
    "          }",
    "        }",
    "        if (fresh.length === 0) return;",
    "",
    "        var first = fresh[0];",
    "        var msg = fresh.length === 1",
    "          ? ('Pesanan baru masuk: ' + first.nama + ' (' + (first.detail || 'order baru') + ')')",
    "          : (fresh.length + ' pesanan baru masuk, termasuk ' + first.nama);",
    "        document.getElementById('voiceBannerText').innerHTML = '<strong>Pesanan Baru!</strong> ' + esc(msg);",
    "        document.getElementById('voiceBanner').classList.remove('hidden');",
    "",
    "        var spoken = fresh.length === 1",
    "          ? ('Pesanan baru masuk dari ' + first.nama)",
    "          : (fresh.length + ' pesanan baru masuk di Dago Tea');",
    "",
    "        if (state.voice.active) {",
    "          playChime(function () {",
    "            state.voice.audioUnlocked = false;",
    "            syncVoiceButtonUi();",
    "            showToast('Pesanan baru masuk! Ketuk tombol Ketuk Suara sekali agar speaker browser aktif.');",
    "            notifyParentAudio({ type: 'DAGOTEA_ORDER_ALERT', nama: first.nama, detail: first.detail || '', spoken: spoken, audioBlocked: true });",
    "          });",
    "          notifyParentAudio({ type: 'DAGOTEA_ORDER_ALERT', nama: first.nama, detail: first.detail || '', spoken: spoken, audioBlocked: false });",
    "          setTimeout(function () { speakOrder(spoken); }, 1050);",
    "        }",
    "        if (triggerRefresh) {",
    "          refreshAllData(true, true);",
    "        }",
    "      }",
    "",
    "      function stopVoiceTimers() {",
    "        if (state.voice.timer) { clearTimeout(state.voice.timer); state.voice.timer = null; }",
    "      }",
    "",
    "      function scheduleNextVoiceTick() {",
    "        stopVoiceTimers();",
    "        // Loop 2 detik tetap jalan meski Suara Mati agar auto-refresh instan tiap ada pesanan masuk / update data tetap aktif!",
    "        state.voice.timer = setTimeout(pollVoiceOrders, VOICE_POLL_MS);",
    "      }",
    "",
    "      function startVoicePolling() {",
    "        stopVoiceTimers();",
    "        state.voice.tickCount = 0;",
    "        state.voice.fetching = false;",
    "        callServer('cekPingPesananCepat', [0, 0], function (pingRes) {",
    "          state.voice.lastPingTs = (pingRes && pingRes.ts) ? pingRes.ts : 0;",
    "          state.voice.lastRevTs = (pingRes && pingRes.revTs) ? pingRes.revTs : 0;",
    "          scheduleNextVoiceTick();",
    "        }, function () {",
    "          scheduleNextVoiceTick();",
    "        });",
    "      }",
    "",
    "      function pollVoiceSheetFallback() {",
    "        callServer('cekPesananTerbaru', [], function (res) {",
    "          if (!res) return;",
    "          state.voice.lastPollTime = res.jamCek || '';",
    "          processIncomingOrders(res.orders || [], true, false);",
    "        }, function () {});",
    "      }",
    "",
    "      function pollVoiceOrders() {",
    "        var curDateKey = new Date().toDateString();",
    "        if (state.lastLocalDateKey && curDateKey !== state.lastLocalDateKey) {",
    "          state.lastLocalDateKey = curDateKey;",
    "          state.voice.knownIds = {};",
    "          state.voice.seededInitialData = false;",
    "          refreshAllData(true, true);",
    "        }",
    "        if (state.voice.fetching && (Date.now() - state.voice.fetchStartedAt) < 10000) {",
    "          scheduleNextVoiceTick();",
    "          return;",
    "        }",
    "        state.voice.fetching = true;",
    "        state.voice.fetchStartedAt = Date.now();",
    "        state.voice.tickCount = (state.voice.tickCount || 0) + 1;",
    "",
    "        var since = state.voice.lastPingTs || 0;",
    "        var sinceRev = state.voice.lastRevTs || 0;",
    "        callServer('cekPingPesananCepat', [since, sinceRev], function (res) {",
    "          state.voice.fetching = false;",
    "          if (res) {",
    "            if (res.ts && res.ts > state.voice.lastPingTs) state.voice.lastPingTs = res.ts;",
    "            if (res.revTs && res.revTs > state.voice.lastRevTs) state.voice.lastRevTs = res.revTs;",
    "            if (res.orders && res.orders.length > 0) {",
    "              processIncomingOrders(res.orders, true, true);",
    "              scheduleNextVoiceTick();",
    "              return;",
    "            }",
    "            if (sinceRev > 0 && res.changed) {",
    "              refreshAllData(true, true);",
    "              scheduleNextVoiceTick();",
    "              return;",
    "            }",
    "          }",
    "          // Cadangan tiap ~15 detik: baca sheet jika ada input manual langsung di spreadsheet",
    "          if (state.voice.tickCount % 7 === 0) {",
    "            pollVoiceSheetFallback();",
    "          }",
    "          scheduleNextVoiceTick();",
    "        }, function () {",
    "          state.voice.fetching = false;",
    "          scheduleNextVoiceTick();",
    "        });",
    "      }",
    "",
    "      function toggleVoiceMonitor() {",
    "        var wasUnlocked = state.voice.audioUnlocked;",
    "        unlockAudioOnce();",
    "        if (!state.voice.active) {",
    "          state.voice.active = true;",
    "          try { localStorage.setItem(VOICE_PREF_KEY, '1'); } catch (e) {}",
    "          syncVoiceButtonUi();",
    "          playChime();",
    "          if (!state.voice.timer) startVoicePolling();",
    "          showToast('Monitor Suara aktif. Bunyi dan refresh otomatis saat ada pesanan baru.');",
    "        } else if (!wasUnlocked) {",
    "          state.voice.audioUnlocked = true;",
    "          syncVoiceButtonUi();",
    "          playChime();",
    "          showToast('Izin audio aktif. Bunyi otomatis siap untuk pesanan baru.');",
    "        } else {",
    "          state.voice.active = false;",
    "          try { localStorage.setItem(VOICE_PREF_KEY, '0'); } catch (e) {}",
    "          if (window.speechSynthesis) window.speechSynthesis.cancel();",
    "          syncVoiceButtonUi();",
    "          showToast('Suara dimatikan. Autorefresh saat pesanan masuk tetap aktif.');",
    "        }",
    "      }",
    "",
    "      // Navigation",
    "      function setView(viewName) {",
    "        closeDrawer();",
    "        if (LOCKED_VIEWS[viewName] && (!state.data || !state.data.isOwner)) {",
    "          state.view = viewName;",
    "          updateNavChrome();",
    "          renderActiveView();",
    "          openPinModal(viewName);",
    "          return;",
    "        }",
    "        state.view = viewName;",
    "        updateNavChrome();",
    "        renderActiveView();",
    "        window.scrollTo(0, 0);",
    "      }",
    "",
    "      function updateNavChrome() {",
    "        var isOwner = !!(state.data && state.data.isOwner);",
    "        document.body.classList.toggle('on-input-view', state.view === 'input');",
    "        document.getElementById('topbarTitle').textContent = VIEW_TITLES[state.view] || 'Dago Téa POS';",
    "",
    "        var navBtns = document.querySelectorAll('#sidebarNav .nav-item');",
    "        for (var i = 0; i < navBtns.length; i++) {",
    "          var v = navBtns[i].getAttribute('data-view');",
    "          var active = v === state.view;",
    "          navBtns[i].classList.toggle('active', active);",
    "          if (active) navBtns[i].setAttribute('aria-current', 'page');",
    "          else navBtns[i].removeAttribute('aria-current');",
    "        }",
    "        var bBtns = document.querySelectorAll('#bottomNav .bnav-btn');",
    "        for (var j = 0; j < bBtns.length; j++) {",
    "          var bv = bBtns[j].getAttribute('data-view');",
    "          bBtns[j].classList.toggle('active', bv === state.view);",
    "        }",
    "        var pinBadges = document.querySelectorAll('[data-pin-badge]');",
    "        for (var p = 0; p < pinBadges.length; p++) {",
    "          pinBadges[p].classList.toggle('hidden', isOwner);",
    "        }",
    "",
    "        var ownerBtn = document.getElementById('btnOwnerToggle');",
    "        var ownerLbl = document.getElementById('btnOwnerLabel');",
    "        if (isOwner) {",
    "          ownerBtn.classList.add('tb-btn-owner-on');",
    "          ownerLbl.textContent = 'Pemilik';",
    "          ownerBtn.title = 'Klik untuk mengunci kembali ke Mode Kasir';",
    "        } else {",
    "          ownerBtn.classList.remove('tb-btn-owner-on');",
    "          ownerLbl.textContent = 'PIN';",
    "          ownerBtn.title = 'Masukkan PIN Pemilik';",
    "        }",
    "",
    "        if (state.data && state.data.rekapDapur) {",
    "          var pending = state.data.rekapDapur.belumSiapCount || 0;",
    "          var db = document.getElementById('navDapurBadge');",
    "          db.textContent = String(pending);",
    "          db.classList.toggle('hidden', pending <= 0);",
    "        }",
    "        if (state.data && state.data.meta) {",
    "          var m = state.data.meta;",
    "          document.getElementById('topbarMeta').textContent = m.tanggalDisplay + ' · Sync ' + m.jamSync + ' · Auto live · 1 mnt';",
    "          var poBadge = document.getElementById('topbarPoBadge');",
    "          if (poBadge) {",
    "            var isOpen = String(m.statusPO || '').toUpperCase() === 'BUKA';",
    "            poBadge.className = 'badge ' + (isOpen ? 'badge-info' : 'badge-danger');",
    "            poBadge.innerHTML = statusIconSvg(isOpen ? 'BUKA' : 'TUTUP') + '<span>PO ' + esc(isOpen ? 'Buka' : 'Tutup') + '</span>';",
    "          }",
    "          if (m.alamat) document.getElementById('sidebarAddr').textContent = m.alamat;",
    "        }",
    "      }",
    "",
    "      function isAnyModalOpen() {",
    "        var ids = ['pinModal', 'bankModal', 'editOrderModal', 'payModal', 'confirmModal'];",
    "        for (var i = 0; i < ids.length; i++) {",
    "          var el = document.getElementById(ids[i]);",
    "          if (el && !el.classList.contains('hidden')) return true;",
    "        }",
    "        return false;",
    "      }",
    "      function isEditingInputField() {",
    "        var ae = document.activeElement;",
    "        if (!ae) return false;",
    "        var tag = String(ae.tagName || '').toUpperCase();",
    "        return tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT';",
    "      }",
    "      function hasUnsavedViewWork() {",
    "        if (state.view === 'menu' && Object.keys(state.menuDirty).length > 0) return true;",
    "        if (state.view === 'input') {",
    "          var f = state.inputForm;",
    "          var todayIso = (state.data && state.data.meta && state.data.meta.tanggalIso) || '';",
    "          if (String(f.nama || '').trim() || String(f.noWa || '').trim() || String(f.catatan || '').trim() || String(f.diskon || '').trim() || (f.tanggalIso && f.tanggalIso !== todayIso) || Object.keys(f.qtyMap || {}).length > 0) {",
    "            return true;",
    "          }",
    "        }",
    "        return false;",
    "      }",
    "      function canSafelyAutoRefresh() {",
    "        if (document.visibilityState === 'hidden') return false;",
    "        if (state.loading || state.inputSubmitting) return false;",
    "        if (isAnyModalOpen()) return false;",
    "        if (isEditingInputField()) return false;",
    "        return true;",
    "      }",
    "",
    "      // Period Filter Helpers (Hari Ini / Bulanan / Tanggal Tertentu)",
    "      var MONTH_NAMES_ID = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];",
    "      function fmtMonthId(ym) {",
    "        var m = String(ym || '').match(/^(\\d{4})-(\\d{2})$/);",
    "        if (!m) return String(ym || '');",
    "        var idx = parseInt(m[2], 10) - 1;",
    "        return (MONTH_NAMES_ID[idx] || m[2]) + ' ' + m[1];",
    "      }",
    "      function getPeriodParamForTab(tabKey) {",
    "        var p = state.periods[tabKey] || { mode: 'today', date: '', month: '' };",
    "        var meta = (state.data && state.data.meta) || {};",
    "        if (p.mode === 'month') return p.month || meta.bulanIso || '';",
    "        if (p.mode === 'date') return p.date || meta.tanggalIso || '';",
    "        return '';",
    "      }",
    "      function buildPeriodQueryPayload() {",
    "        return {",
    "          pesanan: getPeriodParamForTab('pesanan'),",
    "          rekap: getPeriodParamForTab('rekap'),",
    "          omzet: getPeriodParamForTab('omzet')",
    "        };",
    "      }",
    "      function getPeriodBadgeText(tabKey, serverPeriod) {",
    "        var p = state.periods[tabKey] || { mode: 'today', date: '', month: '' };",
    "        var meta = (state.data && state.data.meta) || {};",
    "        var todayIso = meta.tanggalIso || '';",
    "        var bulanIso = meta.bulanIso || (todayIso ? todayIso.substring(0, 7) : '');",
    "        if (p.mode === 'month') {",
    "          return 'Bulanan · ' + fmtMonthId(p.month || (serverPeriod && serverPeriod.monthIso) || bulanIso);",
    "        }",
    "        if (p.mode === 'date') {",
    "          return 'Tanggal · ' + fmtIsoToDmy(p.date || (serverPeriod && serverPeriod.dateIso) || todayIso);",
    "        }",
    "        return 'Hari Ini · ' + fmtIsoToDmy(todayIso);",
    "      }",
    "      function buildPeriodToolbarHtml(tabKey, title, subtitle, serverPeriod, extraBadgeHtml) {",
    "        var p = state.periods[tabKey] || { mode: 'today', date: '', month: '' };",
    "        var meta = (state.data && state.data.meta) || {};",
    "        var todayIso = meta.tanggalIso || '';",
    "        var bulanIso = meta.bulanIso || (todayIso ? todayIso.substring(0, 7) : '');",
    "        var curMonth = p.month || bulanIso;",
    "        var curDate = p.date || todayIso;",
    "        var badgeText = getPeriodBadgeText(tabKey, serverPeriod);",
    "",
    "        var pickerHtml = '';",
    "        if (p.mode === 'month') {",
    "          pickerHtml = '' +",
    "            '<div class=\"period-picker-row\">' +",
    "              '<label class=\"period-picker-lbl\" for=\"periodMonth_' + tabKey + '\">Bulan</label>' +",
    "              '<input id=\"periodMonth_' + tabKey + '\" class=\"input period-input\" type=\"month\" max=\"' + esc(bulanIso) + '\" data-period-month=\"' + tabKey + '\" value=\"' + esc(curMonth) + '\">' +",
    "            '</div>';",
    "        } else if (p.mode === 'date') {",
    "          pickerHtml = '' +",
    "            '<div class=\"period-picker-row\">' +",
    "              '<label class=\"period-picker-lbl\" for=\"periodDate_' + tabKey + '\">Tanggal</label>' +",
    "              '<input id=\"periodDate_' + tabKey + '\" class=\"input period-input\" type=\"date\" max=\"' + esc(todayIso) + '\" data-period-date=\"' + tabKey + '\" value=\"' + esc(curDate) + '\">' +",
    "            '</div>';",
    "        }",
    "",
    "        return '' +",
    "          '<div class=\"card card-compact period-card\">' +",
    "            '<div class=\"period-top\">' +",
    "              '<div style=\"min-width:0;\">' +",
    "                '<div style=\"display:flex; align-items:center; gap:8px; flex-wrap:wrap;\">' +",
    "                  '<h2 class=\"section-title\" style=\"font-size:16px; line-height:24px;\">' + esc(title) + '</h2>' +",
    "                  '<span class=\"badge badge-info\">' + esc(badgeText) + '</span>' +",
    "                  (extraBadgeHtml || '') +",
    "                '</div>' +",
    "                '<p class=\"section-sub\" style=\"margin:2px 0 0; font-size:13px;\">' + esc(subtitle) + '</p>' +",
    "              '</div>' +",
    "              '<div class=\"period-controls\">' +",
    "                '<div class=\"seg-control period-seg\" role=\"group\" aria-label=\"Pilih periode ' + esc(title) + '\">' +",
    "                  '<button type=\"button\" class=\"seg-btn ' + (p.mode === 'today' ? 'active' : '') + '\" data-period-tab=\"' + tabKey + '\" data-period-mode=\"today\">Hari Ini</button>' +",
    "                  '<button type=\"button\" class=\"seg-btn ' + (p.mode === 'month' ? 'active' : '') + '\" data-period-tab=\"' + tabKey + '\" data-period-mode=\"month\">Bulanan</button>' +",
    "                  '<button type=\"button\" class=\"seg-btn ' + (p.mode === 'date' ? 'active' : '') + '\" data-period-tab=\"' + tabKey + '\" data-period-mode=\"date\">Tanggal Tertentu</button>' +",
    "                '</div>' +",
    "                pickerHtml +",
    "              '</div>' +",
    "            '</div>' +",
    "          '</div>';",
    "      }",
    "",
    "      // Data Fetching",
    "      function refreshAllData(silent, isAuto) {",
    "        if (state.loading) {",
    "          state.pendingRefresh = true;",
    "          if (!isAuto) state.pendingRefreshManual = true;",
    "          return;",
    "        }",
    "        state.loading = true;",
    "        state.pendingRefresh = false;",
    "        state.pendingRefreshManual = false;",
    "        var btnRef = document.getElementById('btnRefreshAll');",
    "        if (!isAuto) btnRef.disabled = true;",
    "        if (!state.data && !silent) {",
    "          document.getElementById('globalLoading').classList.remove('hidden');",
    "          document.getElementById('globalError').classList.add('hidden');",
    "        }",
    "        callServer('ambilDataPosWebApp', [state.ownerToken, buildPeriodQueryPayload()], function (res) {",
    "          state.loading = false;",
    "          state.lastSyncAt = Date.now();",
    "          btnRef.disabled = false;",
    "          document.getElementById('globalLoading').classList.add('hidden');",
    "          document.getElementById('globalError').classList.add('hidden');",
    "          if (!res.isOwner && state.ownerToken) {",
    "            state.ownerToken = '';",
    "            try { sessionStorage.removeItem(OWNER_TOKEN_KEY); } catch (e) {}",
    "          }",
    "          state.data = res;",
    "          if (res) {",
    "            var todayMap = {};",
    "            var todayItems = [];",
    "            var phItems = (res.pesananHarian && res.pesananHarian.items) || [];",
    "            for (var ti = 0; ti < phItems.length; ti++) {",
    "              if (phItems[ti].isToday && !todayMap[phItems[ti].row]) {",
    "                todayMap[phItems[ti].row] = true;",
    "                todayItems.push(phItems[ti]);",
    "              }",
    "            }",
    "            var dashRecent = (res.dashboard && res.dashboard.pesananTerbaru) || [];",
    "            for (var dr = 0; dr < dashRecent.length; dr++) {",
    "              if (!todayMap[dashRecent[dr].row]) {",
    "                todayMap[dashRecent[dr].row] = true;",
    "                todayItems.push(dashRecent[dr]);",
    "              }",
    "            }",
    "            if (!state.voice.seededInitialData) {",
    "              for (var si = 0; si < todayItems.length; si++) {",
    "                var sKey = orderVoiceKey(todayItems[si].row, todayItems[si].nama, todayItems[si].jam);",
    "                state.voice.knownIds[sKey] = true;",
    "              }",
    "              state.voice.initialized = true;",
    "              state.voice.seededInitialData = true;",
    "            } else if (todayItems.length > 0) {",
    "              processIncomingOrders(todayItems, false);",
    "            }",
    "          }",
    "          if (res.meta && res.meta.tanggalIso) {",
    "            var defIso = res.meta.tanggalIso;",
    "            var defMo = res.meta.bulanIso || defIso.substring(0, 7);",
    "            var pTabs = ['pesanan', 'rekap', 'omzet'];",
    "            for (var pt = 0; pt < pTabs.length; pt++) {",
    "              if (!state.periods[pTabs[pt]].date) state.periods[pTabs[pt]].date = defIso;",
    "              if (!state.periods[pTabs[pt]].month) state.periods[pTabs[pt]].month = defMo;",
    "            }",
    "          }",
    "          if (state.rekapFilter === 'AUTO') {",
    "            state.rekapFilter = (res.rekapMasakan && res.rekapMasakan.orderedCount > 0) ? 'Sisa & Selesai' : 'Semua';",
    "          }",
    "          updateNavChrome();",
    "          if (!(isAuto && (isAnyModalOpen() || isEditingInputField() || hasUnsavedViewWork()))) {",
    "            renderActiveView();",
    "          }",
    "          if (!silent) showToast('Data diperbarui (' + res.meta.jamSync + ').');",
    "          if (state.pendingRefresh) {",
    "            var wasManualOk = state.pendingRefreshManual;",
    "            state.pendingRefresh = false;",
    "            state.pendingRefreshManual = false;",
    "            refreshAllData(true, !wasManualOk);",
    "          }",
    "        }, function (err) {",
    "          state.loading = false;",
    "          btnRef.disabled = false;",
    "          document.getElementById('globalLoading').classList.add('hidden');",
    "          if (!state.data) {",
    "            document.getElementById('globalErrorText').textContent = err.message;",
    "            document.getElementById('globalError').classList.remove('hidden');",
    "          } else if (!isAuto) {",
    "            showToast('Gagal memuat data: ' + err.message, true);",
    "          }",
    "          if (state.pendingRefresh) {",
    "            var wasManualErr = state.pendingRefreshManual;",
    "            state.pendingRefresh = false;",
    "            state.pendingRefreshManual = false;",
    "            refreshAllData(true, !wasManualErr);",
    "          }",
    "        });",
    "      }",
    "",
    "      function renderActiveView() {",
    "        var sections = document.querySelectorAll('.view-section');",
    "        for (var i = 0; i < sections.length; i++) sections[i].classList.add('hidden');",
    "        if (!state.data) return;",
    "        var activeEl = document.getElementById('view-' + state.view);",
    "        if (!activeEl) return;",
    "        activeEl.classList.remove('hidden');",
    "",
    "        if (state.view === 'dashboard') renderDashboard(activeEl);",
    "        else if (state.view === 'menu') renderMenuHariIni(activeEl);",
    "        else if (state.view === 'input') renderInputPesanan(activeEl);",
    "        else if (state.view === 'bank') renderBankMenu(activeEl);",
    "        else if (state.view === 'dapur') renderRekapDapur(activeEl);",
    "        else if (state.view === 'pesanan') renderPesananHarian(activeEl);",
    "        else if (state.view === 'rekap') renderRekapMasakan(activeEl);",
    "        else if (state.view === 'omzet') renderOmzet(activeEl);",
    "        else if (state.view === 'arsip') renderArsip(activeEl);",
    "        else if (state.view === 'panduan') renderPanduan(activeEl);",
    "      }",
    "",
    "      // Locked view reusable block",
    "      function renderLockGate(container, title, desc) {",
    "        container.innerHTML = '' +",
    "          '<div class=\"card lock-gate\">' +",
    "            '<div class=\"lock-icon-wrap\" aria-hidden=\"true\">' +",
    "              '<svg width=\"26\" height=\"26\" viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2.2\" stroke-linecap=\"round\" stroke-linejoin=\"round\"><rect x=\"3\" y=\"11\" width=\"18\" height=\"11\" rx=\"2\"/><path d=\"M7 11V7a5 5 0 0 1 10 0v4\"/></svg>' +",
    "            '</div>' +",
    "            '<h2 style=\"font-size:19px; color:var(--emerald-900);\">' + esc(title) + ' Terkunci</h2>' +",
    "            '<p style=\"margin:8px 0 18px; color:var(--muted); font-size:14px;\">' + esc(desc) + '</p>' +",
    "            '<button type=\"button\" class=\"btn btn-primary\" data-open-pin=\"' + esc(state.view) + '\">Masukkan PIN Pemilik</button>' +",
    "          '</div>';",
    "      }",
    "",
    "      // =================================================================",
    "      // 1. DASHBOARD",
    "      // =================================================================",
    "      function renderDashboard(el) {",
    "        var d = state.data.dashboard;",
    "        var m = state.data.meta;",
    "        var isOwner = state.data.isOwner;",
    "        var keu = d.keuangan;",
    "        var pctDapur = d.dapurTotal > 0 ? Math.round((d.dapurSiap / d.dapurTotal) * 100) : 0;",
    "",
    "        var heroHtml = '';",
    "        if (isOwner && keu) {",
    "          var avgOrder = d.orderHariIni > 0 ? Math.round(keu.omzetHariIni / d.orderHariIni) : 0;",
    "          heroHtml = '' +",
    "            '<div class=\"card card-hero\">' +",
    "              '<div class=\"hero-head\">' +",
    "                '<span class=\"hero-title-lbl\">Total Omzet Hari Ini</span>' +",
    "                '<span class=\"hero-date-pill\">' + esc(m.tanggalDisplay) + '</span>' +",
    "              '</div>' +",
    "              '<div>' +",
    "                '<div class=\"hero-big num\">' + esc(fmtRp(keu.omzetHariIni)) + '</div>' +",
    "                '<p class=\"hero-sub\">Total ' + d.orderHariIni + ' pesanan aktif · ' + esc(fmtQty(d.totalPorsiDapur)) + ' porsi di dapur hari ini.</p>' +",
    "              '</div>' +",
    "              '<div class=\"hero-metrics\">' +",
    "                '<div class=\"hero-metric-box\"><div class=\"hero-metric-lbl\">Uang Masuk Lunas</div><div class=\"hero-metric-val num\">' + esc(fmtRp(keu.lunasHariIni)) + '</div></div>' +",
    "                '<div class=\"hero-metric-box\"><div class=\"hero-metric-lbl\">Estimasi Laba (' + esc(fmtPct(keu.marginPct)) + ')</div><div class=\"hero-metric-val num\">' + esc(fmtRp(keu.labaBersih)) + '</div></div>' +",
    "                '<div class=\"hero-metric-box\"><div class=\"hero-metric-lbl\">Rata Rata per Order</div><div class=\"hero-metric-val num\">' + esc(fmtRp(avgOrder)) + '</div></div>' +",
    "              '</div>' +",
    "            '</div>';",
    "        } else {",
    "          heroHtml = '' +",
    "            '<div class=\"card card-hero\">' +",
    "              '<div class=\"hero-head\">' +",
    "                '<span class=\"hero-title-lbl\">Operasional Hari Ini (Mode Kasir)</span>' +",
    "                '<span class=\"hero-date-pill\">' + esc(m.tanggalDisplay) + '</span>' +",
    "              '</div>' +",
    "              '<div>' +",
    "                '<div class=\"hero-big num\">' + d.orderHariIni + ' Pesanan · ' + esc(fmtQty(d.totalPorsiDapur)) + ' Porsi</div>' +",
    "                '<p class=\"hero-sub\">Ringkasan omzet, HPP, dan laba bersih khusus untuk Mode Pemilik.</p>' +",
    "              '</div>' +",
    "              '<div style=\"display:flex; align-items:center; justify-content:space-between; gap:12px; flex-wrap:wrap;\">' +",
    "                '<div class=\"hero-metric-box\" style=\"flex:1; min-width:180px;\"><div class=\"hero-metric-lbl\">Menu Aktif Hari Ini</div><div class=\"hero-metric-val num\">' + d.menuAktifCount + ' menu</div></div>' +",
    "                '<button type=\"button\" class=\"btn btn-gold\" data-open-pin=\"dashboard\">Buka PIN Pemilik</button>' +",
    "              '</div>' +",
    "            '</div>';",
    "        }",
    "",
    "        // Chart 1: Porsi per Kategori (clean inline bars)",
    "        var maxKat = 1;",
    "        for (var i = 0; i < d.kategoriPorsi.length; i++) {",
    "          if (d.kategoriPorsi[i].porsi > maxKat) maxKat = d.kategoriPorsi[i].porsi;",
    "        }",
    "        var katBars = '';",
    "        for (var k = 0; k < d.kategoriPorsi.length; k++) {",
    "          var kp = d.kategoriPorsi[k];",
    "          var w = kp.porsi > 0 ? Math.max(4, Math.round((kp.porsi / maxKat) * 100)) : 0;",
    "          katBars += '' +",
    "            '<div>' +",
    "              '<div class=\"bar-row-head\"><span><strong>' + esc(kp.label) + '</strong></span><span class=\"num\">' + esc(fmtQty(kp.porsi)) + ' porsi</span></div>' +",
    "              '<div class=\"bar-track\"><div class=\"bar-fill\" style=\"width:' + w + '%;\"></div></div>' +",
    "            '</div>';",
    "        }",
    "",
    "        // Chart 2: Komposisi Pembayaran (Owner) or Top 5 Menu (Staff)",
    "        var rightChartHtml = '';",
    "        if (isOwner && keu) {",
    "          var payTotal = 0;",
    "          for (var p = 0; p < keu.komposisiBayar.length; p++) payTotal += keu.komposisiBayar[p].nominal;",
    "          var payRows = '';",
    "          for (var pb = 0; pb < keu.komposisiBayar.length; pb++) {",
    "            var pr = keu.komposisiBayar[pb];",
    "            var pw = payTotal > 0 ? Math.round((pr.nominal / payTotal) * 100) : 0;",
    "            var fillCls = pb < 2 ? 'bar-fill' : 'bar-fill bar-fill-gold';",
    "            payRows += '' +",
    "              '<div>' +",
    "                '<div class=\"bar-row-head\"><span><strong>' + esc(pr.label) + '</strong></span><span class=\"num\">' + esc(fmtRp(pr.nominal)) + ' (' + pw + '%)</span></div>' +",
    "                '<div class=\"bar-track\"><div class=\"' + fillCls + '\" style=\"width:' + (pr.nominal > 0 ? Math.max(4, pw) : 0) + '%;\"></div></div>' +",
    "              '</div>';",
    "          }",
    "          rightChartHtml = '' +",
    "            '<div class=\"card\">' +",
    "              '<div class=\"section-head\"><h3 class=\"section-title\">Komposisi Pembayaran Hari Ini</h3><span class=\"badge badge-success\">Mode Pemilik</span></div>' +",
    "              '<div class=\"bar-list\">' + payRows + '</div>' +",
    "            '</div>';",
    "        } else {",
    "          rightChartHtml = '' +",
    "            '<div class=\"card card-cream\">' +",
    "              '<div class=\"section-head\"><h3 class=\"section-title\">Komposisi Pembayaran</h3><span class=\"badge badge-warn\">PIN Pemilik</span></div>' +",
    "              '<p style=\"margin:0 0 12px; font-size:13.5px; color:var(--muted);\">Rincian uang masuk Cash, Transfer/QRIS, dan total piutang disembunyikan pada Mode Kasir.</p>' +",
    "              '<button type=\"button\" class=\"btn btn-primary btn-sm\" data-open-pin=\"dashboard\">Buka PIN Pemilik</button>' +",
    "            '</div>';",
    "        }",
    "",
    "        // Top 5 Menu",
    "        var topHtml = '';",
    "        if (!d.top5 || d.top5.length === 0) {",
    "          topHtml = '<p style=\"margin:0; font-size:13.5px; color:var(--muted);\">Belum ada pesanan menu hari ini.</p>';",
    "        } else {",
    "          var maxTop = d.top5[0].porsi || 1;",
    "          topHtml = '<div class=\"bar-list\">';",
    "          for (var t = 0; t < d.top5.length; t++) {",
    "            var ti = d.top5[t];",
    "            var tw = Math.max(8, Math.round((ti.porsi / maxTop) * 100));",
    "            topHtml += '' +",
    "              '<div>' +",
    "                '<div class=\"bar-row-head\"><span><strong>' + (t + 1) + '. ' + esc(ti.nama) + '</strong></span><span class=\"num\">' + esc(fmtQty(ti.porsi)) + ' porsi</span></div>' +",
    "                '<div class=\"bar-track\"><div class=\"bar-fill bar-fill-gold\" style=\"width:' + tw + '%;\"></div></div>' +",
    "              '</div>';",
    "          }",
    "          topHtml += '</div>';",
    "        }",
    "",
    "        // Pesanan Terbaru (Clean flat rows separated by 1px filled dividers)",
    "        var recentHtml = '';",
    "        if (!d.pesananTerbaru || d.pesananTerbaru.length === 0) {",
    "          recentHtml = '<div class=\"state-empty\"><div style=\"font-weight:600; color:var(--text-primary);\">Belum ada pesanan masuk hari ini</div><div style=\"font-size:13px; color:var(--text-secondary);\">Mulai catat pesanan pagi pelanggan dari kasir atau pesan WhatsApp.</div><button type=\"button\" class=\"btn btn-primary btn-sm\" data-nav=\"input\">Input Pesanan Baru</button></div>';",
    "        } else {",
    "          recentHtml = '<div style=\"display:flex; flex-direction:column; gap:8px;\">';",
    "          for (var r = 0; r < d.pesananTerbaru.length; r++) {",
    "            var po = d.pesananTerbaru[r];",
    "            recentHtml += '' +",
    "              '<div class=\"recent-row\">' +",
    "                '<div style=\"flex:1; min-width:0; display:flex; flex-direction:column; gap:2px;\">' +",
    "                  '<div style=\"display:flex; align-items:center; gap:8px; flex-wrap:wrap;\">' +",
    "                    '<strong style=\"font-size:14px; color:var(--text-primary);\">' + esc(po.nama) + '</strong>' +",
    "                    '<span style=\"font-size:12px; color:var(--text-secondary);\">' + esc(po.jam || '') + ' · ' + esc(po.layanan) + '</span>' +",
    "                    (po.dibungkus ? renderStatusBadge('SELESAI', 'Dibungkus') : '') +",
    "                  '</div>' +",
    "                  '<div style=\"font-size:13px; color:var(--text-secondary); white-space:nowrap; overflow:hidden; text-overflow:ellipsis;\">' + renderDetailWithNotesHtml(po.detail) + '</div>' +",
    "                '</div>' +",
    "                '<div style=\"display:flex; align-items:center; gap:10px; flex-shrink:0; flex-wrap:wrap; justify-content:flex-end;\">' +",
    "                  renderStatusBadge(po.statusBayar) +",
    "                  '<strong class=\"num\" style=\"font-size:14px; color:var(--text-primary); min-width:86px; text-align:right;\">' + esc(fmtRp(po.total)) + '</strong>' +",
    "                  (po.waUrl ? '<a class=\"btn btn-wa btn-sm\" href=\"' + esc(po.waUrl) + '\" target=\"_blank\" rel=\"noopener\">WA</a>' : '') +",
    "                '</div>' +",
    "              '</div>' +",
    "              (r < d.pesananTerbaru.length - 1 ? '<hr class=\"divider\">' : '');",
    "          }",
    "          recentHtml += '</div>';",
    "        }",
    "",
    "        // Perlu Ditagih (Owner)",
    "        var tagihHtml = '';",
    "        if (isOwner && keu) {",
    "          var tList = keu.perluDitagih || [];",
    "          var tBody = '';",
    "          if (tList.length === 0) {",
    "            tBody = '<p style=\"margin:0; font-size:14px; color:var(--text-success); font-weight:600;\">Semua pesanan sudah lunas.</p>';",
    "          } else {",
    "            tBody = '<div class=\"stack-12\">';",
    "            for (var x = 0; x < tList.length; x++) {",
    "              var it = tList[x];",
    "              tBody += '' +",
    "                '<div class=\"item-card\">' +",
    "                  '<div style=\"display:flex; justify-content:space-between; gap:8px; flex-wrap:wrap; align-items:center;\">' +",
    "                    '<div style=\"display:flex; align-items:center; gap:8px; flex-wrap:wrap;\"><strong>' + esc(it.nama) + '</strong> ' + renderStatusBadge(it.statusBayar) + '</div>' +",
    "                    '<strong class=\"num\" style=\"color:var(--text-warning);\">Sisa ' + esc(fmtRp(it.sisaTagihan !== undefined ? it.sisaTagihan : it.total)) + '</strong>' +",
    "                  '</div>' +",
    "                  '<div style=\"font-size:13px; color:var(--text-secondary);\">' + esc(it.tglStr) + ' · ' + esc(it.detail) + (it.sudahBayar > 0 ? (' · Sudah bayar ' + esc(fmtRp(it.sudahBayar)) + ' dari ' + esc(fmtRp(it.total))) : '') + '</div>' +",
    "                  '<hr class=\"divider\">' +",
    "                  '<div style=\"display:flex; gap:8px; flex-wrap:wrap;\">' +",
    "                    (it.waUrl ? '<a class=\"btn btn-wa btn-sm\" href=\"' + esc(it.waUrl) + '\" target=\"_blank\" rel=\"noopener\">Tagih WA</a>' : '') +",
    "                    '<button type=\"button\" class=\"btn btn-gold btn-sm\" data-open-pay=\"' + it.row + '\">Bayar DP</button>' +",
    "                    '<button type=\"button\" class=\"btn btn-secondary btn-sm\" data-quick-pay=\"' + it.row + '\" data-pay-status=\"Lunas Cash\">Lunas Cash</button>' +",
    "                    '<button type=\"button\" class=\"btn btn-secondary btn-sm\" data-quick-pay=\"' + it.row + '\" data-pay-status=\"Lunas Transfer/QRIS\">Lunas QRIS</button>' +",
    "                  '</div>' +",
    "                '</div>';",
    "            }",
    "            tBody += '</div>';",
    "          }",
    "          tagihHtml = '<div class=\"card\"><div class=\"section-head\"><h3 class=\"section-title\">Perlu Ditagih</h3>' + renderStatusBadge('Kasbon', tList.length + ' order') + '</div>' + tBody + '</div>';",
    "        }",
    "",
    "        el.innerHTML = '' +",
    "          '<div class=\"bento-top\">' +",
    "            heroHtml +",
    "            '<div class=\"kpi-stack\">' +",
    "              '<div class=\"kpi-tile\">' +",
    "                '<div class=\"kpi-row-head\">' +",
    "                  '<span class=\"kpi-lbl\">Progres Dapur</span>' +",
    "                  '<span class=\"num\" style=\"font-size:14px; font-weight:600; color:var(--text-info);\">' + pctDapur + '%</span>' +",
    "                '</div>' +",
    "                '<div class=\"kpi-val num\">' + d.dapurSiap + ' / ' + d.dapurTotal + ' item</div>' +",
    "                '<div class=\"prog-track\"><div class=\"prog-fill\" style=\"width:' + pctDapur + '%;\"></div></div>' +",
    "                '<div class=\"kpi-sub\">' + esc(fmtQty(d.totalPorsiDapur)) + ' porsi total · Menu aktif ' + d.menuAktifCount + ' (Habis ' + d.stokHabisCount + ', Tipis ' + d.stokTipisCount + ')</div>' +",
    "              '</div>' +",
    "              '<div class=\"kpi-tile\">' +",
    "                '<div class=\"kpi-row-head\">' +",
    "                  '<span class=\"kpi-lbl\">Piutang Belum Lunas</span>' +",
    "                  renderStatusBadge('Kasbon', d.belumLunasCount + ' order') +",
    "                '</div>' +",
    "                '<div class=\"kpi-val num\">' + (isOwner && keu ? esc(fmtRp(keu.piutangTotal)) : (d.belumLunasCount + ' order')) + '</div>' +",
    "                '<div class=\"kpi-sub\">' + (isOwner && keu ? 'Mencakup Belum Bayar, Bayar Sebagian (DP), dan Kasbon' : 'Nominal piutang khusus Mode Pemilik') + '</div>' +",
    "              '</div>' +",
    "            '</div>' +",
    "          '</div>' +",
    "",
    "          '<div class=\"bento-lower\">' +",
    "            '<div class=\"stack-16\">' +",
    "              '<div class=\"card\"><div class=\"section-head\"><div><h3 class=\"section-title\">Pesanan Terbaru Hari Ini</h3><div class=\"section-sub\">Antrean terbaru dari kasir dan pesan WhatsApp.</div></div><button type=\"button\" class=\"btn btn-secondary btn-sm\" data-nav=\"pesanan\">Lihat Semua</button></div>' + recentHtml + '</div>' +",
    "              tagihHtml +",
    "            '</div>' +",
    "            '<div class=\"stack-16\">' +",
    "              '<div class=\"card\"><div class=\"section-head\"><h3 class=\"section-title\">Porsi per Kategori</h3></div><div class=\"bar-list\">' + katBars + '</div></div>' +",
    "              rightChartHtml +",
    "              '<div class=\"card\"><div class=\"section-head\"><h3 class=\"section-title\">Top 5 Menu Terlaris</h3><button type=\"button\" class=\"btn btn-secondary btn-sm\" data-nav=\"rekap\">Lihat Rekap</button></div>' + topHtml + '</div>' +",
    "            '</div>' +",
    "          '</div>';",
    "      }",
    "",
    "      // =================================================================",
    "      // 2. MENU HARI INI",
    "      // =================================================================",
    "      function buildMenuHariIniListHtml() {",
    "        var items = state.data.menuHariIni.items || [];",
    "        var q = state.menuSearch.toLowerCase();",
    "        var rowsHtml = '';",
    "        var shown = 0;",
    "        for (var i = 0; i < items.length; i++) {",
    "          var it = items[i];",
    "          if (state.menuCat !== 'Semua' && it.kategori !== state.menuCat) continue;",
    "          if (q && (it.nama.toLowerCase().indexOf(q) === -1 && it.kode.toLowerCase().indexOf(q) === -1)) continue;",
    "          shown++;",
    "          var dirty = state.menuDirty[it.row];",
    "          var curAktif = dirty && typeof dirty.aktif === 'boolean' ? dirty.aktif : it.aktif;",
    "          var curKuota = dirty && dirty.kuota !== undefined ? dirty.kuota : it.kuota;",
    "",
    "          rowsHtml += '' +",
    "            '<div class=\"menu-pick-card ' + (curAktif ? 'has-qty' : '') + '\">' +",
    "              '<label class=\"check-pill ' + (curAktif ? 'checked' : '') + '\" style=\"flex-shrink:0;\">' +",
    "                '<input type=\"checkbox\" data-mhi-aktif=\"' + it.row + '\" ' + (curAktif ? 'checked' : '') + '>' +",
    "                '<span>' + (curAktif ? 'Aktif' : 'Off') + '</span>' +",
    "              '</label>' +",
    "              '<div class=\"menu-pick-info\">' +",
    "                '<div class=\"menu-pick-name\">' + esc(it.nama) + '</div>' +",
    "                '<div class=\"menu-pick-meta\">' +",
    "                  '<span>' + esc(it.kode) + '</span>' +",
    "                  '<span>' + esc(it.kategori) + '</span>' +",
    "                  '<strong class=\"num\" style=\"color:var(--emerald-900);\">' + esc(fmtRp(it.harga)) + '</strong>' +",
    "                  '<span>Terpesan: <strong class=\"num\">' + esc(fmtQty(it.terpesan)) + '</strong></span>' +",
    "                  (it.statusStok ? '<span class=\"badge ' + statusBadgeClass(it.statusStok) + '\">' + esc(it.statusStok) + '</span>' : '') +",
    "                '</div>' +",
    "              '</div>' +",
    "              '<div style=\"width:86px; flex-shrink:0;\">' +",
    "                '<label class=\"sr-only\" for=\"kuota_' + it.row + '\">Kuota ' + esc(it.nama) + '</label>' +",
    "                '<input id=\"kuota_' + it.row + '\" class=\"input num\" style=\"min-height:44px; padding:6px 8px; text-align:center;\" type=\"number\" min=\"0\" placeholder=\"Kuota\" data-mhi-kuota=\"' + it.row + '\" value=\"' + esc(curKuota === '' ? '' : curKuota) + '\">' +",
    "              '</div>' +",
    "            '</div>';",
    "        }",
    "        return shown > 0 ? rowsHtml : '<p style=\"color:var(--muted); margin:6px 0;\">Tidak ada menu cocok dengan pencarian.</p>';",
    "      }",
    "",
    "      function renderMenuHariIni(el) {",
    "        var m = state.data.meta;",
    "        var items = state.data.menuHariIni.items || [];",
    "        var bText = state.data.menuHariIni.broadcastText || '';",
    "        var cats = ['Semua', 'Menu Sarapan', 'Menu Utama', 'Lauk & Tambahan', 'Menu Sayuran', 'Paket Spesial'];",
    "        var dirtyCount = Object.keys(state.menuDirty).length;",
    "",
    "        var chips = '';",
    "        for (var c = 0; c < cats.length; c++) {",
    "          chips += '<button type=\"button\" class=\"chip ' + (state.menuCat === cats[c] ? 'active' : '') + '\" data-menu-cat=\"' + esc(cats[c]) + '\">' + esc(cats[c]) + '</button>';",
    "        }",
    "",
    "        el.innerHTML = '' +",
    "          '<div class=\"card\">' +",
    "            '<div class=\"section-head\">' +",
    "              '<div>' +",
    "                '<h2 class=\"section-title\">Teks Broadcast WhatsApp Hari Ini <span class=\"badge ' + statusBadgeClass(m.statusPO) + '\" style=\"margin-left:6px;\">PO ' + esc(m.statusPO) + '</span></h2>' +",
    "                '<p class=\"section-sub\" style=\"margin:2px 0 0;\">Otomatis tersusun Ayam, Ikan, Lainnya, Nasi terakhir sesuai menu aktif.</p>' +",
    "              '</div>' +",
    "              '<div style=\"display:flex; gap:8px; flex-wrap:wrap;\">' +",
    "                '<button type=\"button\" id=\"btnCopyBroadcast\" class=\"btn btn-primary btn-sm\">Salin Teks WA</button>' +",
    "                '<a class=\"btn btn-wa btn-sm\" href=\"https://wa.me/?text=' + encodeURIComponent(bText) + '\" target=\"_blank\" rel=\"noopener\">Bagikan ke WA</a>' +",
    "                '<button type=\"button\" class=\"btn btn-secondary btn-sm\" data-pos-action=\"' + (m.statusPO === 'BUKA' ? 'tutupPO' : 'bukaPO') + '\">' + (m.statusPO === 'BUKA' ? 'Tutup PO' : 'Buka PO') + '</button>' +",
    "              '</div>' +",
    "            '</div>' +",
    "            '<div class=\"broadcast-box\">' + esc(bText || 'Belum ada menu aktif untuk dibroadcast.') + '</div>' +",
    "          '</div>' +",
    "",
    "          '<div class=\"card stack-12\">' +",
    "            '<div class=\"section-head\" style=\"margin-bottom:0;\">' +",
    "              '<div><h2 class=\"section-title\">Atur Menu Aktif &amp; Kuota (' + items.length + ' menu)</h2><p class=\"section-sub\" style=\"margin:2px 0 0;\">Centang menu yang dimasak hari ini, lalu klik Simpan Perubahan di bagian bawah.</p></div>' +",
    "            '</div>' +",
    "            '<input id=\"mhiSearch\" class=\"input\" type=\"search\" placeholder=\"Cari nama menu atau kode (misal: Ayam, M01)...\" value=\"' + esc(state.menuSearch) + '\">' +",
    "            '<div class=\"chip-row\">' + chips + '</div>' +",
    "            '<div id=\"mhiListWrap\" class=\"stack-12\">' + buildMenuHariIniListHtml() + '</div>' +",
    "            '<div class=\"mhi-save-bar\">' +",
    "              '<div id=\"mhiDirtyStatus\" style=\"font-size:13.5px; color:var(--text-secondary); font-weight:500;\">' +",
    "                (dirtyCount > 0 ? (dirtyCount + ' menu diubah, siap disimpan.') : 'Belum ada perubahan menu atau kuota.') +",
    "              '</div>' +",
    "              '<button type=\"button\" id=\"btnSaveMenuHariIni\" class=\"btn btn-primary\" ' + (dirtyCount === 0 ? 'disabled' : '') + '>Simpan Perubahan' + (dirtyCount > 0 ? (' (' + dirtyCount + ')') : '') + '</button>' +",
    "            '</div>' +",
    "          '</div>';",
    "      }",
    "",
    "      // =================================================================",
    "      // 3. INPUT PESANAN",
    "      // =================================================================",
    "      function getInputMenuPool() {",
    "        var isOwner = !!(state.data && state.data.isOwner);",
    "        var active = (state.data && state.data.inputMenus) || [];",
    "        if (!(isOwner && state.inputForm.showInactive)) return active;",
    "        var activeSet = {};",
    "        for (var i = 0; i < active.length; i++) activeSet[active[i].kode] = true;",
    "        var all = (state.data && state.data.menuHariIni && state.data.menuHariIni.items) || [];",
    "        var merged = active.slice();",
    "        for (var j = 0; j < all.length; j++) {",
    "          var m = all[j];",
    "          if (m.nama && !activeSet[m.kode]) {",
    "            merged.push({",
    "              kode: m.kode,",
    "              kategori: m.kategori || 'Menu Utama',",
    "              nama: m.nama,",
    "              harga: m.harga,",
    "              sisaStok: '',",
    "              statusStok: '',",
    "              inactive: true",
    "            });",
    "          }",
    "        }",
    "        var alphaCats = { 'Lauk & Tambahan': true, 'Menu Sayuran': true, 'Paket Spesial': true };",
    "        var catOrder = { 'Menu Sarapan': 1, 'Menu Utama': 2, 'Lauk & Tambahan': 3, 'Menu Sayuran': 4, 'Paket Spesial': 5 };",
    "        merged.sort(function (a, b) {",
    "          var ca = catOrder[a.kategori] || 6;",
    "          var cb = catOrder[b.kategori] || 6;",
    "          if (ca !== cb) return ca - cb;",
    "          if (alphaCats[a.kategori] && a.kategori === b.kategori) {",
    "            return String(a.nama || '').toLowerCase().localeCompare(String(b.nama || '').toLowerCase(), 'id');",
    "          }",
    "          return 0;",
    "        });",
    "        return merged;",
    "      }",
    "",
    "      function buildInputMenuListHtml() {",
    "        var f = state.inputForm;",
    "        var menus = getInputMenuPool();",
    "        var q = f.search.toLowerCase();",
    "        var listHtml = '';",
    "        var shown = 0;",
    "        for (var i = 0; i < menus.length; i++) {",
    "          var m = menus[i];",
    "          if (f.cat !== 'Semua' && m.kategori !== f.cat) continue;",
    "          if (q && (m.nama.toLowerCase().indexOf(q) === -1 && m.kode.toLowerCase().indexOf(q) === -1)) continue;",
    "          shown++;",
    "          var qVal = f.qtyMap[m.kode] || '';",
    "          var qNum = parseFloat(String(qVal).replace(',', '.')) || 0;",
    "          var sub = qNum > 0 ? Math.round(qNum * m.harga) : 0;",
    "          var noteVal = (f.noteMap && f.noteMap[m.kode]) || '';",
    "",
    "          listHtml += '' +",
    "            '<div class=\"menu-pick-card menu-pick-card-col ' + (qNum > 0 ? 'has-qty' : '') + '\" data-card-kode=\"' + esc(m.kode) + '\">' +",
    "              '<div class=\"menu-pick-row\">' +",
    "                '<div class=\"menu-pick-info\">' +",
    "                  '<div class=\"menu-pick-name\">' + esc(m.nama) + (m.inactive ? ' <span class=\"badge badge-neutral\">Nonaktif</span>' : '') + '</div>' +",
    "                  '<div class=\"menu-pick-meta\">' +",
    "                    '<strong class=\"num\" style=\"color:var(--emerald-900);\">' + esc(fmtRp(m.harga)) + '</strong>' +",
    "                    '<span>' + esc(m.kategori) + '</span>' +",
    "                    (m.statusStok === 'HABIS' ? '<span class=\"badge badge-danger\">HABIS</span>' : (m.sisaStok !== '' ? '<span class=\"badge badge-warn\">Sisa ' + esc(fmtQty(m.sisaStok)) + '</span>' : '')) +",
    "                    (sub > 0 ? '<strong class=\"num\" style=\"color:var(--gold-text);\">Subtotal ' + esc(fmtRp(sub)) + '</strong>' : '') +",
    "                    (qNum <= 0 ? '<button type=\"button\" class=\"btn-item-note-toggle\" data-open-item-note=\"' + esc(m.kode) + '\">+ Catatan</button>' : '') +",
    "                  '</div>' +",
    "                '</div>' +",
    "                '<div class=\"stepper\">' +",
    "                  '<button type=\"button\" class=\"step-btn\" data-step=\"-1\" data-kode=\"' + esc(m.kode) + '\" aria-label=\"Kurangi ' + esc(m.nama) + '\">-</button>' +",
    "                  '<input type=\"text\" inputmode=\"decimal\" class=\"qty-input num\" data-qty-kode=\"' + esc(m.kode) + '\" aria-label=\"Jumlah ' + esc(m.nama) + '\" placeholder=\"0\" value=\"' + esc(qVal) + '\">' +",
    "                  '<button type=\"button\" class=\"step-btn step-btn-plus\" data-step=\"1\" data-kode=\"' + esc(m.kode) + '\" aria-label=\"Tambah ' + esc(m.nama) + '\">+</button>' +",
    "                '</div>' +",
    "              '</div>' +",
    "              '<div class=\"menu-pick-note-wrap ' + (qNum > 0 ? '' : 'hidden') + '\">' +",
    "                '<input type=\"text\" class=\"input menu-note-input\" data-item-note=\"' + esc(m.kode) + '\" aria-label=\"Catatan untuk ' + esc(m.nama) + '\" placeholder=\"Catatan menu ini (opsional, misal: paha, sambal pisah, tidak pedas)...\" value=\"' + esc(noteVal) + '\">' +",
    "              '</div>' +",
    "            '</div>';",
    "        }",
    "        return shown > 0 ? listHtml : '<p style=\"color:var(--muted); margin:6px 0;\">Tidak ada menu yang cocok.</p>';",
    "      }",
    "",
    "      function computeCartSummary() {",
    "        var isOwner = !!(state.data && state.data.isOwner);",
    "        var menus = getInputMenuPool();",
    "        var picked = [];",
    "        var subtotalRp = 0;",
    "        var totalPorsi = 0;",
    "        for (var i = 0; i < menus.length; i++) {",
    "          var m = menus[i];",
    "          var raw = state.inputForm.qtyMap[m.kode];",
    "          var qty = parseFloat(String(raw || '').replace(',', '.')) || 0;",
    "          if (qty > 0) {",
    "            qty = Math.round(qty * 100) / 100;",
    "            var sub = Math.round(qty * m.harga);",
    "            subtotalRp += sub;",
    "            totalPorsi = Math.round((totalPorsi + qty) * 100) / 100;",
    "            var note = String((state.inputForm.noteMap && state.inputForm.noteMap[m.kode]) || '').trim();",
    "            picked.push({ kode: m.kode, nama: m.nama, qty: qty, harga: m.harga, subtotal: sub, catatan: note });",
    "          }",
    "        }",
    "        var rawDisc = isOwner ? Math.max(0, Math.round(Number(state.inputForm.diskon) || 0)) : 0;",
    "        var diskonRp = Math.min(subtotalRp, rawDisc);",
    "        var totalRp = Math.max(0, subtotalRp - diskonRp);",
    "        return { picked: picked, subtotalRp: subtotalRp, diskonRp: diskonRp, totalRp: totalRp, totalPorsi: totalPorsi };",
    "      }",
    "",
    "      function syncInputCartTotalsDom() {",
    "        var cart = computeCartSummary();",
    "        var dockMeta = document.getElementById('dockSummaryMeta');",
    "        var dockRp = document.getElementById('dockTotalRp');",
    "        if (dockMeta) {",
    "          dockMeta.textContent = cart.picked.length + ' menu (' + fmtQty(cart.totalPorsi) + ' porsi)' + (cart.diskonRp > 0 ? (' · Diskon ' + fmtRp(cart.diskonRp)) : '');",
    "        }",
    "        if (dockRp) dockRp.textContent = fmtRp(cart.totalRp);",
    "",
    "        var deskMeta = document.getElementById('deskCartMeta');",
    "        var deskRp = document.getElementById('deskCartRp');",
    "        var deskDiscRow = document.getElementById('deskCartDiscRow');",
    "        var deskList = document.getElementById('deskCartList');",
    "        if (deskMeta) deskMeta.textContent = cart.picked.length + ' menu dipilih (' + fmtQty(cart.totalPorsi) + ' porsi)';",
    "        if (deskRp) deskRp.textContent = fmtRp(cart.totalRp);",
    "        if (deskDiscRow) {",
    "          if (cart.diskonRp > 0) {",
    "            deskDiscRow.innerHTML = '<span>Subtotal <span class=\"num\">' + esc(fmtRp(cart.subtotalRp)) + '</span></span>' +",
    "              '<strong class=\"num\" style=\"color:var(--text-warning);\">Diskon -' + esc(fmtRp(cart.diskonRp)) + '</strong>';",
    "            deskDiscRow.classList.remove('hidden');",
    "          } else {",
    "            deskDiscRow.innerHTML = '';",
    "            deskDiscRow.classList.add('hidden');",
    "          }",
    "        }",
    "        if (deskList) {",
    "          if (cart.picked.length === 0) {",
    "            deskList.innerHTML = '<div style=\"font-size:13px; color:var(--muted);\">Belum ada menu dipilih.</div>';",
    "          } else {",
    "            var h = '';",
    "            for (var i = 0; i < cart.picked.length; i++) {",
    "              var p = cart.picked[i];",
    "              h += '<div style=\"padding:4px 0; border-bottom:1px dashed var(--border);\">' +",
    "                '<div style=\"display:flex; justify-content:space-between; gap:8px; font-size:13.5px;\">' +",
    "                  '<span><strong>' + esc(fmtQty(p.qty)) + 'x</strong> ' + esc(p.nama) + '</span>' +",
    "                  '<span class=\"num\">' + esc(fmtRp(p.subtotal)) + '</span>' +",
    "                '</div>' +",
    "                (p.catatan ? '<div style=\"font-size:12px; color:var(--text-warning); margin-top:2px;\">Catatan: ' + esc(p.catatan) + '</div>' : '') +",
    "              '</div>';",
    "            }",
    "            deskList.innerHTML = h;",
    "          }",
    "        }",
    "      }",
    "",
    "      function renderInputPesanan(el) {",
    "        var f = state.inputForm;",
    "        var isOwner = !!(state.data && state.data.isOwner);",
    "        var todayIso = (state.data && state.data.meta && state.data.meta.tanggalIso) || '';",
    "        var activeTanggal = (isOwner && f.tanggalIso) ? f.tanggalIso : todayIso;",
    "        var isBackdate = !!(isOwner && activeTanggal && todayIso && activeTanggal < todayIso);",
    "        var isDineIn = f.layanan === 'Makan di Tempat';",
    "",
    "        var cats = ['Semua', 'Menu Sarapan', 'Menu Utama', 'Lauk & Tambahan', 'Menu Sayuran', 'Paket Spesial'];",
    "        var chips = '';",
    "        for (var c = 0; c < cats.length; c++) {",
    "          chips += '<button type=\"button\" class=\"chip ' + (f.cat === cats[c] ? 'active' : '') + '\" data-in-cat=\"' + esc(cats[c]) + '\">' + esc(cats[c]) + '</button>';",
    "        }",
    "",
    "        var receiptHtml = '';",
    "        if (f.lastReceipt) {",
    "          var rc = f.lastReceipt;",
    "          var rcTitle = rc.isBackdate",
    "            ? ('Pesanan Backdate #' + rc.idOrder + ' tersimpan (' + esc(rc.tanggalDisplay || '') + ')')",
    "            : ('Pesanan #' + rc.idOrder + ' tersimpan (' + esc(rc.jam) + ')');",
    "          receiptHtml = '' +",
    "            '<div class=\"card\" style=\"background:var(--success-bg); border-color:var(--success-border);\">' +",
    "              '<div style=\"display:flex; justify-content:space-between; align-items:center; gap:8px; flex-wrap:wrap;\">' +",
    "                '<strong style=\"color:var(--success-text);\">' + rcTitle + '</strong>' +",
    "                '<button type=\"button\" id=\"btnDismissReceipt\" class=\"btn btn-secondary btn-sm\">Tutup</button>' +",
    "              '</div>' +",
    "              '<div style=\"margin-top:6px; font-size:13.5px; color:var(--ink);\">' + esc(rc.nama) + ' | ' + esc(rc.detail) + ' | <strong class=\"num\">' + esc(fmtRp(rc.totalHarga)) + '</strong>' +",
    "                (rc.diskon > 0 ? (' <span style=\"color:var(--text-warning); font-weight:600;\">(Diskon ' + esc(fmtRp(rc.diskon)) + ')</span>') : '') +",
    "                (rc.isBackdate ? ' · Arsip Penjualan otomatis diperbarui' : '') +",
    "              '</div>' +",
    "            '</div>';",
    "        }",
    "",
    "        var layananOpts = ['Ambil Sendiri', 'Antar', 'Makan di Tempat'];",
    "        var layananHtml = '';",
    "        for (var l = 0; l < layananOpts.length; l++) {",
    "          layananHtml += '<button type=\"button\" class=\"seg-btn ' + (f.layanan === layananOpts[l] ? 'active' : '') + '\" data-layanan=\"' + esc(layananOpts[l]) + '\">' + esc(layananOpts[l]) + '</button>';",
    "        }",
    "",
    "        var mejaOpts = ['1', '2', '3'];",
    "        var mejaHtml = '';",
    "        for (var mj = 0; mj < mejaOpts.length; mj++) {",
    "          mejaHtml += '<button type=\"button\" class=\"seg-btn ' + (f.noMeja === mejaOpts[mj] ? 'active' : '') + '\" data-meja=\"' + mejaOpts[mj] + '\">Meja ' + mejaOpts[mj] + '</button>';",
    "        }",
    "",
    "        var ownerAddonHtml = '';",
    "        if (isOwner) {",
    "          ownerAddonHtml = '' +",
    "            '<div class=\"owner-addon-box\">' +",
    "              '<div class=\"owner-addon-head\">' +",
    "                '<span class=\"owner-addon-title\">Opsi Khusus Pemilik</span>' +",
    "                (isBackdate ? '<span class=\"badge badge-warn\">Backdate ' + esc(fmtIsoToDmy(activeTanggal)) + '</span>' : '<span class=\"badge badge-neutral\">Hari Ini</span>') +",
    "              '</div>' +",
    "              '<div class=\"field\">' +",
    "                '<label for=\"inTanggal\">Tanggal Pesanan (Backdate jika lupa input)</label>' +",
    "                '<div style=\"display:flex; gap:8px; align-items:center;\">' +",
    "                  '<input id=\"inTanggal\" class=\"input\" type=\"date\" max=\"' + esc(todayIso) + '\" value=\"' + esc(activeTanggal) + '\" style=\"flex:1;\">' +",
    "                  (isBackdate ? '<button type=\"button\" id=\"btnResetBackdate\" class=\"btn btn-secondary btn-sm\">Hari Ini</button>' : '') +",
    "                '</div>' +",
    "                (isBackdate ? '<div style=\"font-size:12px; line-height:17px; color:var(--text-warning); margin-top:4px;\">Pesanan tercatat pada ' + esc(fmtIsoToDmy(activeTanggal)) + ', langsung memperbarui Arsip Penjualan, dan tidak masuk antrean dapur hari ini.</div>' : '') +",
    "              '</div>' +",
    "              '<div class=\"field\">' +",
    "                '<label for=\"inDiskon\">Diskon / Potongan Khusus (Rp)</label>' +",
    "                '<input id=\"inDiskon\" class=\"input num\" type=\"number\" min=\"0\" step=\"500\" placeholder=\"0\" value=\"' + esc(f.diskon) + '\">' +",
    "                '<div class=\"chip-row\" style=\"margin-top:4px;\">' +",
    "                  '<button type=\"button\" class=\"chip\" data-disc-quick=\"0\">Rp0</button>' +",
    "                  '<button type=\"button\" class=\"chip\" data-disc-quick=\"2000\">Rp2.000</button>' +",
    "                  '<button type=\"button\" class=\"chip\" data-disc-quick=\"5000\">Rp5.000</button>' +",
    "                  '<button type=\"button\" class=\"chip\" data-disc-quick=\"10pct\">10%</button>' +",
    "                '</div>' +",
    "              '</div>' +",
    "            '</div>';",
    "        }",
    "",
    "        el.innerHTML = receiptHtml +",
    "          '<div class=\"input-pos-grid\">' +",
    "            '<div class=\"card stack-12\">' +",
    "              '<div class=\"section-head\" style=\"margin-bottom:0;\">' +",
    "                '<div><h2 class=\"section-title\">Pilih Menu ' + (isOwner && f.showInactive ? '(Semua Menu)' : 'Aktif Hari Ini') + '</h2><p class=\"section-sub\" style=\"margin:2px 0 0;\">Atur porsi (+/- atau pecahan 0.5) lalu isi catatan request detail di tiap menu.</p></div>' +",
    "                (isOwner ? ('<label class=\"check-pill ' + (f.showInactive ? 'checked' : '') + '\" style=\"min-height:38px; font-size:12.5px;\"><input type=\"checkbox\" id=\"inShowInactive\" ' + (f.showInactive ? 'checked' : '') + '><span>Menu nonaktif</span></label>') : '') +",
    "              '</div>' +",
    "              '<input id=\"inSearch\" class=\"input\" type=\"search\" placeholder=\"Cari menu cepat (misal: ayam, bihun, lontong)...\" value=\"' + esc(f.search) + '\">' +",
    "              '<div class=\"chip-row\">' + chips + '</div>' +",
    "              '<div id=\"inMenuListWrap\" class=\"stack-12\">' + buildInputMenuListHtml() + '</div>' +",
    "            '</div>' +",
    "",
    "            '<div class=\"card stack-12 sticky-col\">' +",
    "              '<h2 class=\"section-title\">Data Pembeli &amp; Ringkasan</h2>' +",
    "              '<div class=\"field\"><label>Layanan</label><div class=\"seg-control\">' + layananHtml + '</div></div>' +",
    "              '<div id=\"inMejaWrap\" class=\"field ' + (isDineIn ? '' : 'hidden') + '\"><label>Nomor Meja</label><div class=\"seg-control\">' + mejaHtml + '</div></div>' +",
    "              '<div class=\"field\"><label for=\"inNama\">' + (isDineIn ? 'Nama Pembeli (opsional)' : 'Nama Pembeli *') + '</label><input id=\"inNama\" class=\"input\" type=\"text\" placeholder=\"' + (isDineIn ? ('Opsional (otomatis: Meja ' + esc(f.noMeja) + ')') : 'Contoh: Bu Ani') + '\" value=\"' + esc(f.nama) + '\"></div>' +",
    "              '<div id=\"inAlamatWrap\" class=\"field ' + (f.layanan === 'Antar' ? '' : 'hidden') + '\"><label for=\"inAlamat\">Alamat Pengantaran</label><input id=\"inAlamat\" class=\"input\" type=\"text\" placeholder=\"Jl. Contoh Raya...\" value=\"' + esc(f.alamat) + '\"></div>' +",
    "              '<div class=\"field\"><label for=\"inWa\">Nomor WA (opsional)</label><input id=\"inWa\" class=\"input num\" type=\"tel\" inputmode=\"tel\" placeholder=\"0812xxxxxxxx\" value=\"' + esc(f.noWa) + '\"></div>' +",
    "              '<div class=\"field\"><label for=\"inCatatan\">Catatan Khusus (opsional)</label><input id=\"inCatatan\" class=\"input\" type=\"text\" placeholder=\"Contoh: sambal dipisah, tidak pedas\" value=\"' + esc(f.catatan) + '\"></div>' +",
    "              '<div class=\"grid-2\">' +",
    "                '<div class=\"field\"><label for=\"inSumber\">Sumber Order</label><select id=\"inSumber\" class=\"select\">' +",
    "                  '<option value=\"WA Manual\"' + (f.sumber === 'WA Manual' ? ' selected' : '') + '>WA Manual</option>' +",
    "                  '<option value=\"Datang Langsung\"' + (f.sumber === 'Datang Langsung' ? ' selected' : '') + '>Datang Langsung</option>' +",
    "                  '<option value=\"Telepon\"' + (f.sumber === 'Telepon' ? ' selected' : '') + '>Telepon</option>' +",
    "                '</select></div>' +",
    "                '<div class=\"field\"><label for=\"inStatusBayar\">Status Bayar</label><select id=\"inStatusBayar\" class=\"select\">' +",
    "                  '<option value=\"Belum Bayar\"' + (f.statusBayar === 'Belum Bayar' ? ' selected' : '') + '>Belum Bayar</option>' +",
    "                  '<option value=\"Bayar Sebagian (Cash)\"' + (f.statusBayar === 'Bayar Sebagian (Cash)' ? ' selected' : '') + '>Bayar Sebagian (Cash)</option>' +",
    "                  '<option value=\"Bayar Sebagian (QRIS/TF)\"' + (f.statusBayar === 'Bayar Sebagian (QRIS/TF)' ? ' selected' : '') + '>Bayar Sebagian (QRIS/TF)</option>' +",
    "                  '<option value=\"Lunas Cash\"' + (f.statusBayar === 'Lunas Cash' ? ' selected' : '') + '>Lunas Cash</option>' +",
    "                  '<option value=\"Lunas Transfer/QRIS\"' + (f.statusBayar === 'Lunas Transfer/QRIS' ? ' selected' : '') + '>Lunas Transfer/QRIS</option>' +",
    "                  '<option value=\"Kasbon\"' + (f.statusBayar === 'Kasbon' ? ' selected' : '') + '>Kasbon</option>' +",
    "                '</select></div>' +",
    "              '</div>' +",
    "              '<div id=\"inDpWrap\" class=\"field ' + (f.statusBayar.indexOf('Bayar Sebagian') === 0 ? '' : 'hidden') + '\">' +",
    "                '<label for=\"inSudahBayar\">Nominal Sudah Dibayar / DP (Rp)</label>' +",
    "                '<input id=\"inSudahBayar\" class=\"input num\" type=\"number\" min=\"0\" step=\"500\" placeholder=\"Contoh: 20000\" value=\"' + esc(f.sudahBayar) + '\">' +",
    "              '</div>' +",
    "              ownerAddonHtml +",
    "",
    "              '<div class=\"desktop-submit-box card card-mint\" style=\"padding:13px;\">' +",
    "                '<div style=\"display:flex; justify-content:space-between; align-items:baseline; margin-bottom:4px;\">' +",
    "                  '<span id=\"deskCartMeta\" style=\"font-size:13px; font-weight:700; color:var(--muted);\">0 menu</span>' +",
    "                  '<strong id=\"deskCartRp\" class=\"num\" style=\"font-size:20px; color:var(--emerald-900);\">Rp0</strong>' +",
    "                '</div>' +",
    "                '<div id=\"deskCartDiscRow\" class=\"cart-disc-row hidden\"></div>' +",
    "                '<div id=\"deskCartList\" style=\"margin-bottom:12px;\"></div>' +",
    "                '<div style=\"display:flex; gap:8px;\">' +",
    "                  '<button type=\"button\" id=\"btnDeskClear\" class=\"btn btn-secondary\" style=\"flex:0 0 auto;\">Bersihkan</button>' +",
    "                  '<button type=\"button\" id=\"btnDeskSubmit\" class=\"btn btn-primary\" style=\"flex:1;\">' + (isBackdate ? ('Simpan Backdate (' + esc(fmtIsoToDmy(activeTanggal)) + ')') : 'Simpan Pesanan') + '</button>' +",
    "                '</div>' +",
    "              '</div>' +",
    "            '</div>' +",
    "          '</div>';",
    "",
    "        syncInputCartTotalsDom();",
    "        if (!state.inputSubmitting) {",
    "          var btnDockReset = document.getElementById('btnDockSubmit');",
    "          if (btnDockReset) {",
    "            btnDockReset.disabled = false;",
    "            btnDockReset.textContent = isBackdate ? 'Simpan Backdate' : 'Simpan Pesanan';",
    "          }",
    "        }",
    "      }",
    "",
    "      function setInputSubmitBusy(busy) {",
    "        state.inputSubmitting = !!busy;",
    "        var isOwner = !!(state.data && state.data.isOwner);",
    "        var todayIso = (state.data && state.data.meta && state.data.meta.tanggalIso) || '';",
    "        var isBackdate = !!(isOwner && state.inputForm.tanggalIso && todayIso && state.inputForm.tanggalIso < todayIso);",
    "        var btnD = document.getElementById('btnDeskSubmit');",
    "        var btnM = document.getElementById('btnDockSubmit');",
    "        if (btnD) {",
    "          btnD.disabled = !!busy;",
    "          btnD.textContent = busy ? 'Menyimpan...' : (isBackdate ? ('Simpan Backdate (' + fmtIsoToDmy(state.inputForm.tanggalIso) + ')') : 'Simpan Pesanan');",
    "        }",
    "        if (btnM) {",
    "          btnM.disabled = !!busy;",
    "          btnM.textContent = busy ? 'Menyimpan...' : (isBackdate ? 'Simpan Backdate' : 'Simpan Pesanan');",
    "        }",
    "      }",
    "",
    "      function submitOrderFromInput() {",
    "        if (state.inputSubmitting) return;",
    "        var f = state.inputForm;",
    "        var isOwner = !!(state.data && state.data.isOwner);",
    "        var cart = computeCartSummary();",
    "        if (f.layanan !== 'Makan di Tempat' && !String(f.nama || '').trim()) {",
    "          showToast('Nama pembeli wajib diisi.', true);",
    "          var elNama = document.getElementById('inNama');",
    "          if (elNama) elNama.focus();",
    "          return;",
    "        }",
    "        if (cart.picked.length === 0) {",
    "          showToast('Pilih minimal 1 menu sebelum menyimpan.', true);",
    "          return;",
    "        }",
    "        setInputSubmitBusy(true);",
    "",
    "        var payload = {",
    "          nama: f.nama,",
    "          noWa: f.noWa,",
    "          layanan: f.layanan,",
    "          noMeja: f.layanan === 'Makan di Tempat' ? (f.noMeja || '1') : '',",
    "          alamat: f.layanan === 'Antar' ? f.alamat : '',",
    "          catatan: f.catatan,",
    "          sumber: f.sumber,",
    "          statusBayar: f.statusBayar,",
    "          sudahBayar: f.statusBayar.indexOf('Bayar Sebagian') === 0 ? (Number(f.sudahBayar) || 0) : 0,",
    "          ownerToken: isOwner ? state.ownerToken : '',",
    "          tanggalIso: (isOwner && f.tanggalIso) ? f.tanggalIso : '',",
    "          diskon: isOwner ? Math.max(0, Math.round(Number(f.diskon) || 0)) : 0,",
    "          items: cart.picked.map(function (p) { return { kode: p.kode, qty: p.qty, catatan: p.catatan || '' }; })",
    "        };",
    "        callServer('simpanPesananMobile', [payload], function (res) {",
    "          setInputSubmitBusy(false);",
    "          if (res && res.idOrder) state.voice.selfOrderRows[res.idOrder] = Date.now();",
    "          f.nama = '';",
    "          f.noWa = '';",
    "          f.layanan = 'Ambil Sendiri';",
    "          f.noMeja = '1';",
    "          f.alamat = '';",
    "          f.catatan = '';",
    "          f.sumber = 'WA Manual';",
    "          f.sumberTouched = false;",
    "          f.statusBayar = 'Belum Bayar';",
    "          f.sudahBayar = '';",
    "          f.diskon = '';",
    "          f.tanggalIso = '';",
    "          f.showInactive = false;",
    "          f.qtyMap = {};",
    "          f.noteMap = {};",
    "          f.lastReceipt = res;",
    "          showToast(res.isBackdate",
    "            ? ('Pesanan backdate #' + res.idOrder + ' (' + res.tanggalDisplay + ') tersimpan!')",
    "            : ('Pesanan #' + res.idOrder + ' (' + res.nama + ') berhasil disimpan!'));",
    "          renderInputPesanan(document.getElementById('view-input'));",
    "          refreshAllData(true);",
    "          window.scrollTo(0, 0);",
    "        }, function (err) {",
    "          setInputSubmitBusy(false);",
    "          showToast(err.message, true);",
    "        });",
    "      }",
    "",
    "      // =================================================================",
    "      // 4. BANK MENU (PIN)",
    "      // =================================================================",
    "      function buildBankMenuRowsHtml() {",
    "        var bm = state.data.bankMenu;",
    "        var q = state.bankSearch.toLowerCase();",
    "        var trs = '';",
    "        var shown = 0;",
    "        for (var i = 0; i < bm.items.length; i++) {",
    "          var it = bm.items[i];",
    "          if (!it.nama) continue;",
    "          if (state.bankCat !== 'Semua' && it.kategori !== state.bankCat) continue;",
    "          if (q && (it.nama.toLowerCase().indexOf(q) === -1 && it.kode.toLowerCase().indexOf(q) === -1)) continue;",
    "          shown++;",
    "          trs += '' +",
    "            '<tr>' +",
    "              '<td><strong>' + esc(it.kode) + '</strong></td>' +",
    "              '<td><strong>' + esc(it.nama) + '</strong><div style=\"font-size:12px; color:var(--muted);\">' + esc(it.kategori) + '</div></td>' +",
    "              '<td class=\"ta-right num\">' + esc(fmtRp(it.harga)) + '</td>' +",
    "              '<td class=\"ta-right num\">' + (it.hpp === '' ? '<span style=\"color:var(--muted);\">-</span>' : ('<div>' + esc(fmtRp(it.hpp)) + '</div>' + (it.bahanCount > 0 ? '<div style=\"font-size:11.5px; color:var(--text-info); font-weight:600;\">' + it.bahanCount + ' bahan</div>' : ''))) + '</td>' +",
    "              '<td class=\"ta-right num\">' + (it.laba === '' ? '-' : esc(fmtRp(it.laba))) + '</td>' +",
    "              '<td class=\"ta-right num\">' + esc(fmtPct(it.margin)) + '</td>' +",
    "              '<td>' + (it.statusHariIni === 'AKTIF' ? '<span class=\"badge badge-success\">AKTIF</span>' : '<span class=\"badge badge-neutral\">Nonaktif</span>') + '</td>' +",
    "              '<td class=\"ta-right\"><button type=\"button\" class=\"btn btn-secondary btn-sm\" data-edit-bank=\"' + it.row + '\">Edit / HPP</button></td>' +",
    "            '</tr>';",
    "        }",
    "        return shown > 0 ? trs : '<tr><td colspan=\"8\" style=\"color:var(--muted);\">Tidak ada menu ditemukan.</td></tr>';",
    "      }",
    "",
    "      function renderBankMenu(el) {",
    "        if (!state.data.isOwner || !state.data.bankMenu) {",
    "          renderLockGate(el, 'Bank Menu (Master & HPP)', 'Master menu, harga modal (HPP), dan margin laba hanya dapat dibuka menggunakan PIN Pemilik.');",
    "          return;",
    "        }",
    "        var bm = state.data.bankMenu;",
    "        var cats = ['Semua', 'Menu Sarapan', 'Menu Utama', 'Lauk & Tambahan', 'Menu Sayuran', 'Paket Spesial'];",
    "        var chips = '';",
    "        for (var c = 0; c < cats.length; c++) {",
    "          chips += '<button type=\"button\" class=\"chip ' + (state.bankCat === cats[c] ? 'active' : '') + '\" data-bank-cat=\"' + esc(cats[c]) + '\">' + esc(cats[c]) + '</button>';",
    "        }",
    "",
    "        el.innerHTML = '' +",
    "          '<div class=\"grid-4\">' +",
    "            '<div class=\"card card-mint\"><div class=\"kpi-lbl\">Total Menu</div><div class=\"kpi-val num\">' + bm.totalMenu + '</div><div class=\"kpi-sub\">Dari 100 slot master</div></div>' +",
    "            '<div class=\"card\"><div class=\"kpi-lbl\">HPP Terisi</div><div class=\"kpi-val num\">' + bm.hppTerisi + '</div><div class=\"kpi-sub\">Untuk hitung laba bersih</div></div>' +",
    "            '<div class=\"card card-cream\"><div class=\"kpi-lbl\">Rata rata Margin</div><div class=\"kpi-val num\">' + esc(fmtPct(bm.avgMargin)) + '</div><div class=\"kpi-sub\">Menu dengan HPP</div></div>' +",
    "            '<div class=\"card\"><div class=\"kpi-lbl\">Aktif Hari Ini</div><div class=\"kpi-val num\">' + bm.aktifCount + '</div><div class=\"kpi-sub\">Sinkron Menu Hari Ini</div></div>' +",
    "          '</div>' +",
    "",
    "          '<div class=\"card stack-12\">' +",
    "            '<div class=\"section-head\" style=\"margin-bottom:0;\">' +",
    "              '<div><h2 class=\"section-title\">Daftar Master Bank Menu</h2><p class=\"section-sub\" style=\"margin:2px 0 0;\">Perubahan nama, kategori, dan harga otomatis sinkron ke Menu Hari Ini &amp; Input Pesanan.</p></div>' +",
    "              '<button type=\"button\" id=\"btnAddBankMenu\" class=\"btn btn-primary\">+ Tambah Menu Baru</button>' +",
    "            '</div>' +",
    "            '<input id=\"bankSearch\" class=\"input\" type=\"search\" placeholder=\"Cari menu di Bank Menu...\" value=\"' + esc(state.bankSearch) + '\">' +",
    "            '<div class=\"chip-row\">' + chips + '</div>' +",
    "            '<div class=\"table-wrap\">' +",
    "              '<table class=\"data-table\"><thead><tr>' +",
    "                '<th>Kode</th><th>Nama Menu</th><th class=\"ta-right\">Harga Jual</th><th class=\"ta-right\">HPP</th><th class=\"ta-right\">Laba/Porsi</th><th class=\"ta-right\">Margin</th><th>Hari Ini</th><th class=\"ta-right\">Aksi</th>' +",
    "              '</tr></thead><tbody id=\"bankTableBody\">' +",
    "                buildBankMenuRowsHtml() +",
    "              '</tbody></table>' +",
    "            '</div>' +",
    "          '</div>';",
    "      }",
    "",
    "      // =================================================================",
    "      // 5. REKAP DAPUR",
    "      // =================================================================",
    "      function buildDapurListHtml() {",
    "        var items = state.data.rekapDapur.items || [];",
    "        var q = state.dapurSearch.toLowerCase();",
    "        var listHtml = '';",
    "        var shown = 0;",
    "        for (var i = 0; i < items.length; i++) {",
    "          var it = items[i];",
    "          if (state.dapurFilter === 'Belum' && it.siap) continue;",
    "          if (state.dapurFilter === 'Siap' && !it.siap) continue;",
    "          if (q && (it.nama.toLowerCase().indexOf(q) === -1 && it.pembeli.toLowerCase().indexOf(q) === -1)) continue;",
    "          shown++;",
    "          listHtml += '' +",
    "            '<div class=\"item-card ' + (it.siap ? 'item-card-done' : '') + '\">' +",
    "              '<div class=\"dapur-row ' + (it.siap ? 'is-ready' : '') + '\">' +",
    "                '<div class=\"dapur-qty-box num\">' + esc(fmtQty(it.qty)) + 'x</div>' +",
    "                '<div style=\"flex:1; min-width:0;\">' +",
    "                  '<div style=\"font-weight:800; font-size:15px; color:var(--ink);\">' + esc(it.nama) + '</div>' +",
    "                  '<div style=\"font-size:13px; color:var(--muted); margin-top:2px;\">' +",
    "                    '<strong>' + esc(it.pembeli) + '</strong> (#' + it.idOrder + ') | ' + esc(it.layanan) +",
    "                  '</div>' +",
    "                  (it.catatan ? '<div style=\"margin-top:4px; font-size:12.5px; font-weight:700; color:var(--gold-text); background:var(--cream-bg); padding:4px 8px; border-radius:6px; display:inline-block;\">Catatan: ' + esc(it.catatan) + '</div>' : '') +",
    "                '</div>' +",
    "                '<button type=\"button\" class=\"btn ' + (it.siap ? 'btn-wa' : 'btn-primary') + ' btn-sm\" data-toggle-siap=\"' + it.row + '\" data-cur-siap=\"' + (it.siap ? '1' : '0') + '\">' +",
    "                  (it.siap ? 'Siap (Batal)' : 'Tandai Siap') +",
    "                '</button>' +",
    "              '</div>' +",
    "            '</div>';",
    "        }",
    "        return shown > 0 ? listHtml : '<p style=\"color:var(--muted); margin:6px 0;\">Tidak ada item dapur pada filter ini.</p>';",
    "      }",
    "",
    "      function renderRekapDapur(el) {",
    "        var rd = state.data.rekapDapur;",
    "        var filters = ['Belum', 'Semua', 'Siap'];",
    "        var fLabels = { Belum: 'Belum Siap', Semua: 'Semua Item', Siap: 'Sudah Siap' };",
    "        var chips = '';",
    "        for (var f = 0; f < filters.length; f++) {",
    "          var key = filters[f];",
    "          chips += '<button type=\"button\" class=\"chip ' + (state.dapurFilter === key ? 'active' : '') + '\" data-dapur-filter=\"' + key + '\">' + fLabels[key] + '</button>';",
    "        }",
    "",
    "        el.innerHTML = '' +",
    "          '<div class=\"grid-4\">' +",
    "            '<div class=\"card card-mint\"><div class=\"kpi-lbl\">Total Order</div><div class=\"kpi-val num\">' + rd.totalOrder + '</div></div>' +",
    "            '<div class=\"card\"><div class=\"kpi-lbl\">Total Porsi</div><div class=\"kpi-val num\">' + esc(fmtQty(rd.totalPorsi)) + '</div></div>' +",
    "            '<div class=\"card card-cream\"><div class=\"kpi-lbl\">Item Belum Siap</div><div class=\"kpi-val num\">' + rd.belumSiapCount + '</div></div>' +",
    "            '<div class=\"card\"><div class=\"kpi-lbl\">Org Belum Bungkus</div><div class=\"kpi-val num\">' + rd.orgBelumCount + '</div></div>' +",
    "          '</div>' +",
    "",
    "          '<div class=\"card stack-12\">' +",
    "            '<div class=\"section-head\" style=\"margin-bottom:0;\">' +",
    "              '<div><h2 class=\"section-title\">Antrean Checklist Dapur Hari Ini</h2><p class=\"section-sub\" style=\"margin:2px 0 0;\">Otomatis reset tiap 00:00 (riwayat tetap tersimpan di Google Sheets). Jika semua item 1 pembeli siap, status Dibungkus otomatis tercentang.</p></div>' +",
    "              '<button type=\"button\" class=\"btn btn-danger btn-sm\" data-pos-action=\"resetDapur\">Reset Dapur (Hari Baru)</button>' +",
    "            '</div>' +",
    "            '<input id=\"dapurSearch\" class=\"input\" type=\"search\" placeholder=\"Cari menu atau nama pembeli...\" value=\"' + esc(state.dapurSearch) + '\">' +",
    "            '<div class=\"chip-row\">' + chips + '</div>' +",
    "            '<div id=\"dapurListWrap\" class=\"stack-12\">' + buildDapurListHtml() + '</div>' +",
    "          '</div>';",
    "      }",
    "",
    "      // =================================================================",
    "      // 6. PESANAN HARIAN",
    "      // =================================================================",
    "      function buildPesananListHtml() {",
    "        var items = state.data.pesananHarian.items || [];",
    "        var isOwner = !!(state.data && state.data.isOwner);",
    "        var q = state.pesananSearch.toLowerCase();",
    "        var cards = '';",
    "        var shown = 0;",
    "        for (var i = 0; i < items.length; i++) {",
    "          var p = items[i];",
    "          var isUnpaidOrder = p.statusBayar.indexOf('Lunas') !== 0;",
    "          if ((state.pesananFilter === 'Belum Lunas' || state.pesananFilter === 'Belum Bayar / Kasbon') && !isUnpaidOrder) continue;",
    "          if (state.pesananFilter === 'Lunas' && isUnpaidOrder) continue;",
    "          if (state.pesananFilter === 'Belum Dibungkus' && p.dibungkus) continue;",
    "          if (q && (p.nama.toLowerCase().indexOf(q) === -1 && p.detail.toLowerCase().indexOf(q) === -1 && p.wa.indexOf(q) === -1)) continue;",
    "          shown++;",
    "          var isPart = p.statusBayar.indexOf('Bayar Sebagian') === 0;",
    "          var partialHtml = '';",
    "          if (isPart) {",
    "            var pctPaid = p.total > 0 ? Math.min(99, Math.round((p.sudahBayar / p.total) * 100)) : 0;",
    "            partialHtml = '<div class=\"pay-strip\">' +",
    "              '<span style=\"display:inline-flex; align-items:center; gap:6px; font-weight:600;\">' +",
    "                statusIconSvg('Bayar Sebagian') +",
    "                '<span>Sudah dibayar <strong class=\"num\">' + esc(fmtRp(p.sudahBayar)) + '</strong> · Sisa tagihan <strong class=\"num\">' + esc(fmtRp(p.sisaTagihan)) + '</strong></span>' +",
    "              '</span>' +",
    "              '<span class=\"num\" style=\"font-size:12px; font-weight:600;\">' + pctPaid + '% lunas</span>' +",
    "            '</div>';",
    "          }",
    "          cards += '' +",
    "            '<article class=\"item-card ' + (p.dibungkus ? 'item-card-done' : '') + '\">' +",
    "              '<div style=\"display:flex; justify-content:space-between; gap:10px; flex-wrap:wrap; align-items:flex-start;\">' +",
    "                '<div style=\"display:flex; flex-direction:column; gap:3px; min-width:0;\">' +",
    "                  '<div style=\"display:flex; align-items:center; gap:8px; flex-wrap:wrap;\">' +",
    "                    '<strong style=\"font-size:16px; line-height:24px; color:var(--text-primary);\">' + esc(p.nama) + '</strong>' +",
    "                    renderStatusBadge(p.statusBayar) +",
    "                  '</div>' +",
    "                  '<span style=\"font-size:12px; line-height:16px; color:var(--text-secondary);\">#' + p.row + ' · ' + esc(p.tglStr) + (p.jam ? (' ' + esc(p.jam)) : '') + ' · ' + esc(p.sumber) + '</span>' +",
    "                '</div>' +",
    "                '<div style=\"text-align:right;\">' +",
    "                  '<strong class=\"num\" style=\"font-size:18px; line-height:28px; color:var(--text-primary);\">' + esc(fmtRp(p.total)) + '</strong>' +",
    "                  (p.diskon > 0 ? '<div class=\"num\" style=\"font-size:12px; line-height:16px; color:var(--text-warning); font-weight:600;\">Diskon -' + esc(fmtRp(p.diskon)) + '</div>' : '') +",
    "                '</div>' +",
    "              '</div>' +",
    "              '<div style=\"font-size:14px; line-height:22px; font-weight:500; color:var(--text-primary);\">' + renderDetailWithNotesHtml(p.detail) + '</div>' +",
    "              '<div style=\"font-size:12px; line-height:16px; color:var(--text-secondary); display:flex; gap:10px; flex-wrap:wrap;\">' +",
    "                '<span>Layanan: <strong style=\"color:var(--text-primary);\">' + esc(p.layanan) + '</strong></span>' +",
    "                (p.alamat ? '<span>Alamat: ' + esc(p.alamat) + '</span>' : '') +",
    "                (p.catatan ? '<span style=\"color:var(--text-warning); font-weight:600;\">Catatan: ' + esc(p.catatan) + '</span>' : '') +",
    "                (p.wa ? '<span class=\"num\">WA: ' + esc(p.wa) + '</span>' : '') +",
    "              '</div>' +",
    "              partialHtml +",
    "              '<hr class=\"divider\">' +",
    "              '<div style=\"display:flex; gap:8px; flex-wrap:wrap; align-items:center;\">' +",
    "                '<label class=\"check-pill ' + (p.dibungkus ? 'checked' : '') + '\">' +",
    "                  '<input type=\"checkbox\" data-order-bungkus=\"' + p.row + '\" ' + (p.dibungkus ? 'checked' : '') + '>' +",
    "                  '<span>' + (p.dibungkus ? 'Sudah Dibungkus' : 'Dibungkus?') + '</span>' +",
    "                '</label>' +",
    "                '<select class=\"select\" style=\"width:auto; min-width:170px; flex:1;\" aria-label=\"Status bayar ' + esc(p.nama) + '\" data-order-pay=\"' + p.row + '\">' +",
    "                  '<option value=\"Belum Bayar\"' + (p.statusBayar === 'Belum Bayar' ? ' selected' : '') + '>Belum Bayar</option>' +",
    "                  '<option value=\"Bayar Sebagian (Cash)\"' + (p.statusBayar === 'Bayar Sebagian (Cash)' || p.statusBayar === 'Bayar Sebagian' ? ' selected' : '') + '>Bayar Sebagian (Cash)</option>' +",
    "                  '<option value=\"Bayar Sebagian (QRIS/TF)\"' + (p.statusBayar === 'Bayar Sebagian (QRIS/TF)' ? ' selected' : '') + '>Bayar Sebagian (QRIS/TF)</option>' +",
    "                  '<option value=\"Lunas Cash\"' + (p.statusBayar === 'Lunas Cash' ? ' selected' : '') + '>Lunas Cash</option>' +",
    "                  '<option value=\"Lunas Transfer/QRIS\"' + (p.statusBayar === 'Lunas Transfer/QRIS' ? ' selected' : '') + '>Lunas Transfer/QRIS</option>' +",
    "                  '<option value=\"Kasbon\"' + (p.statusBayar === 'Kasbon' ? ' selected' : '') + '>Kasbon</option>' +",
    "                '</select>' +",
    "                '<button type=\"button\" class=\"btn btn-gold btn-sm\" data-open-pay=\"' + p.row + '\">' + (isPart ? 'Catat Cicilan' : 'Bayar DP') + '</button>' +",
    "                '<button type=\"button\" class=\"btn btn-secondary btn-sm\" data-edit-order=\"' + p.row + '\">Edit Menu</button>' +",
    "                (isOwner ? '<button type=\"button\" class=\"btn btn-danger btn-sm\" data-delete-order=\"' + p.row + '\">Hapus</button>' : '') +",
    "                (p.waUrl ? '<a class=\"btn btn-wa btn-sm\" href=\"' + esc(p.waUrl) + '\" target=\"_blank\" rel=\"noopener\">' + ((p.statusBayar === 'Kasbon' || isPart) ? 'Tagih WA' : 'Kirim WA') + '</a>' : '') +",
    "              '</div>' +",
    "            '</article>';",
    "        }",
    "        return shown > 0 ? cards : '<div class=\"state-empty\"><div style=\"font-weight:600; color:var(--text-primary);\">Belum ada pesanan pada filter ini</div><div style=\"font-size:13px; color:var(--text-secondary);\">Ubah kata kunci pencarian, pilih filter lain, atau tambah pesanan baru.</div><button type=\"button\" class=\"btn btn-primary btn-sm\" data-nav=\"input\">Input Pesanan Baru</button></div>';",
    "      }",
    "",
    "      function renderPesananHarian(el) {",
    "        var ph = state.data.pesananHarian || { items: [], totalCount: 0, totalRp: null };",
    "        var isOwner = !!(state.data && state.data.isOwner);",
    "        var filters = ['Semua', 'Belum Lunas', 'Lunas', 'Belum Dibungkus'];",
    "        if (filters.indexOf(state.pesananFilter) === -1) state.pesananFilter = 'Semua';",
    "        var chips = '';",
    "        for (var f = 0; f < filters.length; f++) {",
    "          chips += '<button type=\"button\" class=\"chip ' + (state.pesananFilter === filters[f] ? 'active' : '') + '\" data-pesanan-filter=\"' + esc(filters[f]) + '\">' + esc(filters[f]) + '</button>';",
    "        }",
    "        var totalBadge = '<span class=\"badge badge-neutral num\">' + (ph.totalCount || 0) + ' pesanan' + (isOwner && ph.totalRp !== null && ph.totalRp !== undefined ? (' · ' + esc(fmtRp(ph.totalRp))) : '') + '</span>';",
    "",
    "        el.innerHTML = '' +",
    "          buildPeriodToolbarHtml('pesanan', 'Periode Pesanan', 'Default Hari Ini. Pilih Bulanan atau Tanggal Tertentu untuk melihat riwayat pesanan.', ph.period, totalBadge) +",
    "          '<div class=\"card stack-12\">' +",
    "            '<div class=\"section-head\" style=\"margin-bottom:0;\">' +",
    "              '<div><h2 class=\"section-title\">Daftar Pesanan</h2><p class=\"section-sub\" style=\"margin:2px 0 0;\">Ubah menu pesanan, catat pembayaran sebagian / DP, atau kirim WA langsung.</p></div>' +",
    "              '<button type=\"button\" class=\"btn btn-primary btn-sm\" data-nav=\"input\">+ Input Pesanan</button>' +",
    "            '</div>' +",
    "            '<input id=\"pesananSearch\" class=\"input\" type=\"search\" placeholder=\"Cari nama pembeli, menu, atau nomor WA...\" value=\"' + esc(state.pesananSearch) + '\">' +",
    "            '<div class=\"chip-row\">' + chips + '</div>' +",
    "            '<div id=\"pesananListWrap\" class=\"stack-12\">' + buildPesananListHtml() + '</div>' +",
    "          '</div>';",
    "      }",
    "",
    "      // =================================================================",
    "      // 7. REKAPITULASI MASAKAN HARIAN",
    "      // =================================================================",
    "      function renderRekapMasakan(el) {",
    "        var rm = state.data.rekapMasakan;",
    "        var items = rm.items || [];",
    "        var opts = ['Semua', 'Sisa', 'Selesai', 'Sisa & Selesai'];",
    "        var segs = '';",
    "        for (var s = 0; s < opts.length; s++) {",
    "          segs += '<button type=\"button\" class=\"seg-btn ' + (state.rekapFilter === opts[s] ? 'active' : '') + '\" data-rekap-filter=\"' + esc(opts[s]) + '\">' + esc(opts[s]) + '</button>';",
    "        }",
    "",
    "        var trs = '';",
    "        var shown = 0;",
    "        for (var i = 0; i < items.length; i++) {",
    "          var it = items[i];",
    "          if (state.rekapFilter === 'Sisa' && !(it.belumSiap > 0)) continue;",
    "          if (state.rekapFilter === 'Selesai' && it.status !== 'SELESAI') continue;",
    "          if (state.rekapFilter === 'Sisa & Selesai' && !(it.totalPesan > 0)) continue;",
    "          shown++;",
    "          trs += '' +",
    "            '<tr>' +",
    "              '<td><strong>' + esc(it.kode) + '</strong></td>' +",
    "              '<td><strong>' + esc(it.nama) + '</strong><div style=\"font-size:12px; color:var(--muted);\">' + esc(it.kategori) + '</div></td>' +",
    "              '<td class=\"ta-right num\"><strong>' + esc(fmtQty(it.totalPesan)) + '</strong></td>' +",
    "              '<td class=\"ta-right num\">' + esc(fmtQty(it.sudahSiap)) + '</td>' +",
    "              '<td class=\"ta-right num\"><strong>' + esc(fmtQty(it.belumSiap)) + '</strong></td>' +",
    "              '<td><span class=\"badge ' + statusBadgeClass(it.status) + '\">' + esc(it.status) + '</span></td>' +",
    "            '</tr>';",
    "        }",
    "",
    "        el.innerHTML = '' +",
    "          buildPeriodToolbarHtml('rekap', 'Periode Rekapitulasi Masakan', 'Default Hari Ini. Pilih Bulanan atau Tanggal Tertentu untuk melihat total masakan per periode.', rm.period) +",
    "          '<div class=\"grid-3\">' +",
    "            '<div class=\"card card-mint\"><div class=\"kpi-lbl\">Total Porsi Dimasak</div><div class=\"kpi-val num\">' + esc(fmtQty(rm.totalPorsi)) + '</div></div>' +",
    "            '<div class=\"card card-cream\"><div class=\"kpi-lbl\">Porsi Belum Siap</div><div class=\"kpi-val num\">' + esc(fmtQty(rm.belumSiap)) + '</div></div>' +",
    "            '<div class=\"card\"><div class=\"kpi-lbl\">Progres Menu</div><div class=\"kpi-val num\">' + rm.selesaiCount + ' / ' + rm.orderedCount + '</div><div class=\"kpi-sub\">Menu selesai</div></div>' +",
    "          '</div>' +",
    "",
    "          '<div class=\"card stack-12\">' +",
    "            '<div class=\"section-head\" style=\"margin-bottom:0;\">' +",
    "              '<div><h2 class=\"section-title\">Rekapitulasi Masakan per Menu</h2><p class=\"section-sub\" style=\"margin:2px 0 0;\">Filter status selesai / sisa tanpa mengubah data mentah.</p></div>' +",
    "              '<button type=\"button\" class=\"btn btn-secondary btn-sm\" data-nav=\"dapur\">Buka Checklist Dapur</button>' +",
    "            '</div>' +",
    "            '<div class=\"seg-control seg-control-4\">' + segs + '</div>' +",
    "            '<div class=\"table-wrap\">' +",
    "              '<table class=\"data-table\"><thead><tr>' +",
    "                '<th>Kode</th><th>Nama Menu</th><th class=\"ta-right\">Total Pesan</th><th class=\"ta-right\">Sudah Siap</th><th class=\"ta-right\">Belum Siap</th><th>Status</th>' +",
    "              '</tr></thead><tbody>' +",
    "                (shown > 0 ? trs : '<tr><td colspan=\"6\" style=\"color:var(--muted);\">Tidak ada menu pada filter \"' + esc(state.rekapFilter) + '\".</td></tr>') +",
    "              '</tbody></table>' +",
    "            '</div>' +",
    "          '</div>';",
    "      }",
    "",
    "      // =================================================================",
    "      // 8. OMZET & LABA BERSIH (PIN)",
    "      // =================================================================",
    "      function renderOmzet(el) {",
    "        if (!state.data.isOwner || !state.data.omzet) {",
    "          renderLockGate(el, 'Laporan Omzet & Laba Bersih', 'Rincian omzet harian, total HPP, laba bersih, dan daftar kasbon khusus untuk Pemilik.');",
    "          return;",
    "        }",
    "        var o = state.data.omzet;",
    "        var kasbon = o.daftarKasbon || [];",
    "        var kHtml = '';",
    "        if (kasbon.length === 0) {",
    "          kHtml = '<p style=\"margin:0; color:var(--success-text); font-weight:600;\">Tidak ada tagihan belum bayar atau kasbon.</p>';",
    "        } else {",
    "          kHtml = '<div class=\"stack-12\">';",
    "          for (var i = 0; i < kasbon.length; i++) {",
    "            var k = kasbon[i];",
    "            kHtml += '' +",
    "              '<div class=\"item-card\">' +",
    "                '<div style=\"display:flex; justify-content:space-between; gap:8px; flex-wrap:wrap;\">' +",
    "                  '<div><strong>' + esc(k.nama) + '</strong> <span class=\"badge ' + statusBadgeClass(k.statusBayar) + '\">' + esc(k.statusBayar) + '</span></div>' +",
    "                  '<strong class=\"num\" style=\"color:var(--gold-text);\">Sisa ' + esc(fmtRp(k.sisaTagihan !== undefined ? k.sisaTagihan : k.total)) + '</strong>' +",
    "                '</div>' +",
    "                '<div style=\"font-size:13px; color:var(--muted);\">' + esc(k.tglStr) + ' | ' + esc(k.detail) + (k.sudahBayar > 0 ? (' | Sudah bayar ' + esc(fmtRp(k.sudahBayar)) + ' dari ' + esc(fmtRp(k.total))) : '') + '</div>' +",
    "                '<div style=\"display:flex; gap:8px; flex-wrap:wrap;\">' +",
    "                  (k.waUrl ? '<a class=\"btn btn-wa btn-sm\" href=\"' + esc(k.waUrl) + '\" target=\"_blank\" rel=\"noopener\">Tagih WA</a>' : '') +",
    "                  '<button type=\"button\" class=\"btn btn-gold btn-sm\" data-open-pay=\"' + k.row + '\">Bayar / DP</button>' +",
    "                  '<button type=\"button\" class=\"btn btn-secondary btn-sm\" data-quick-pay=\"' + k.row + '\" data-pay-status=\"Lunas Cash\">Tandai Lunas Cash</button>' +",
    "                  '<button type=\"button\" class=\"btn btn-secondary btn-sm\" data-quick-pay=\"' + k.row + '\" data-pay-status=\"Lunas Transfer/QRIS\">Tandai Lunas QRIS</button>' +",
    "                '</div>' +",
    "              '</div>';",
    "          }",
    "          kHtml += '</div>';",
    "        }",
    "",
    "        el.innerHTML = '' +",
    "          buildPeriodToolbarHtml('omzet', 'Periode Laporan Omzet', 'Default Hari Ini. Pilih Bulanan atau Tanggal Tertentu untuk menghitung omzet, diskon, HPP, dan laba bersih.', o.period) +",
    "",
    "          '<div class=\"grid-3\">' +",
    "            '<div class=\"card\">' +",
    "              '<h3 class=\"section-title\" style=\"margin-bottom:10px;\">Ringkasan Keuangan</h3>' +",
    "              '<table class=\"data-table\"><tbody>' +",
    "                '<tr><td>Jumlah Transaksi</td><td class=\"ta-right num\"><strong>' + o.transaksi + '</strong></td></tr>' +",
    "                '<tr><td>Total Omzet</td><td class=\"ta-right num\"><strong style=\"color:var(--emerald-900);\">' + esc(fmtRp(o.omzet)) + '</strong></td></tr>' +",
    "                (o.totalDiskon > 0 ? '<tr><td>Total Diskon Pemilik</td><td class=\"ta-right num\" style=\"color:var(--text-warning);\">-' + esc(fmtRp(o.totalDiskon)) + '</td></tr>' : '') +",
    "                '<tr><td>Lunas Cash</td><td class=\"ta-right num\">' + esc(fmtRp(o.lunasCash)) + '</td></tr>' +",
    "                '<tr><td>Lunas Transfer/QRIS</td><td class=\"ta-right num\">' + esc(fmtRp(o.lunasQris)) + '</td></tr>' +",
    "                '<tr><td>Belum Bayar / Kasbon</td><td class=\"ta-right num\" style=\"color:var(--gold-text);\">' + esc(fmtRp(o.belumBayarHariIni)) + '</td></tr>' +",
    "              '</tbody></table>' +",
    "            '</div>' +",
    "",
    "            '<div class=\"card card-mint\">' +",
    "              '<h3 class=\"section-title\" style=\"margin-bottom:10px;\">Laba Bersih &amp; HPP</h3>' +",
    "              '<table class=\"data-table\"><tbody>' +",
    "                '<tr><td>Total Omzet</td><td class=\"ta-right num\">' + esc(fmtRp(o.omzet)) + '</td></tr>' +",
    "                '<tr><td>Total HPP Menu</td><td class=\"ta-right num\">' + esc(fmtRp(o.totalHpp)) + '</td></tr>' +",
    "                '<tr><td colspan=\"2\">' +",
    "                  '<label for=\"inBiayaLain\" style=\"font-size:12.5px; font-weight:700; display:block; margin-bottom:4px;\">Biaya Lain / Operasional (Opsional)</label>' +",
    "                  '<div style=\"display:flex; gap:6px;\">' +",
    "                    '<input id=\"inBiayaLain\" class=\"input num\" type=\"number\" min=\"0\" step=\"1000\" value=\"' + esc(o.biayaLain) + '\">' +",
    "                    '<button type=\"button\" id=\"btnSaveBiayaLain\" class=\"btn btn-primary btn-sm\">Simpan</button>' +",
    "                  '</div>' +",
    "                '</td></tr>' +",
    "                '<tr><td><strong>Laba Bersih</strong></td><td class=\"ta-right num\"><strong style=\"font-size:17px; color:var(--emerald-900);\">' + esc(fmtRp(o.labaBersih)) + '</strong></td></tr>' +",
    "                '<tr><td>Margin Laba Bersih</td><td class=\"ta-right num\"><strong>' + esc(fmtPct(o.marginPct)) + '</strong></td></tr>' +",
    "              '</tbody></table>' +",
    "            '</div>' +",
    "",
    "            '<div class=\"card card-cream\">' +",
    "              '<h3 class=\"section-title\" style=\"margin-bottom:10px;\">Ringkasan Piutang (Semua Tanggal)</h3>' +",
    "              '<div class=\"kpi-lbl\">Belum Lunas / Kasbon</div>' +",
    "              '<div class=\"kpi-val num\">' + esc(fmtRp(o.totalPiutangRp)) + '</div>' +",
    "              '<div class=\"kpi-sub\">Dari ' + o.totalPiutangCount + ' transaksi yang belum lunas.</div>' +",
    "            '</div>' +",
    "          '</div>' +",
    "",
    "          '<div class=\"card stack-12\">' +",
    "            '<div class=\"section-head\" style=\"margin-bottom:0;\"><h3 class=\"section-title\">Daftar Kasbon &amp; Belum Bayar</h3><span class=\"badge badge-warn\">' + kasbon.length + ' transaksi</span></div>' +",
    "            kHtml +",
    "          '</div>';",
    "      }",
    "",
    "      // =================================================================",
    "      // 9. ARSIP PENJUALAN (PIN)",
    "      // =================================================================",
    "      function renderArsip(el) {",
    "        if (!state.data.isOwner || !state.data.arsip) {",
    "          renderLockGate(el, 'Arsip Penjualan', 'Riwayat penjualan harian dan total omzet per tanggal khusus untuk Pemilik.');",
    "          return;",
    "        }",
    "        var rows = state.data.arsip.items || [];",
    "        var listHtml = '';",
    "        if (rows.length === 0) {",
    "          listHtml = '<p style=\"margin:0; color:var(--muted);\">Belum ada data di Arsip Penjualan. Klik tombol Simpan Arsip Hari Ini di atas.</p>';",
    "        } else {",
    "          for (var i = 0; i < rows.length; i++) {",
    "            var a = rows[i];",
    "            listHtml += '' +",
    "              '<div class=\"item-card\">' +",
    "                '<div style=\"display:flex; justify-content:space-between; gap:8px; flex-wrap:wrap; align-items:center;\">' +",
    "                  '<div><strong style=\"font-size:16px; color:var(--emerald-900);\">' + esc(a.tanggal) + '</strong> <span class=\"badge badge-neutral\">' + esc(a.status || 'Tersimpan') + '</span></div>' +",
    "                  '<div class=\"num\" style=\"font-weight:800; color:var(--emerald-900); font-size:16px;\">' + esc(fmtRp(a.totalOmzet)) + ' <span style=\"font-weight:600; font-size:13px; color:var(--muted);\">(' + a.totalOrder + ' order | ' + esc(fmtQty(a.totalPorsi)) + ' porsi)</span></div>' +",
    "                '</div>' +",
    "                '<div class=\"grid-2\" style=\"font-size:12.5px; color:var(--ink);\">' +",
    "                  '<div><strong>Menu Sarapan:</strong><br>' + esc(a.sarapan || '-').replace(/\\n/g, '<br>') + '</div>' +",
    "                  '<div><strong>Menu Utama:</strong><br>' + esc(a.utama || '-').replace(/\\n/g, '<br>') + '</div>' +",
    "                  '<div><strong>Lauk &amp; Tambahan:</strong><br>' + esc(a.lauk || '-').replace(/\\n/g, '<br>') + '</div>' +",
    "                  '<div><strong>Sayuran &amp; Paket:</strong><br>' + esc([a.sayuran, a.paket].filter(function (x) { return x && x !== '(0 terjual)'; }).join('\\n') || '(0 terjual)').replace(/\\n/g, '<br>') + '</div>' +",
    "                '</div>' +",
    "              '</div>';",
    "          }",
    "        }",
    "",
    "        el.innerHTML = '' +",
    "          '<div class=\"card stack-12\">' +",
    "            '<div class=\"section-head\" style=\"margin-bottom:0;\">' +",
    "              '<div><h2 class=\"section-title\">Riwayat Arsip Penjualan Harian</h2><p class=\"section-sub\" style=\"margin:2px 0 0;\">Rekam jejak menu terjual per 5 kategori dan omzet setiap hari.</p></div>' +",
    "              '<button type=\"button\" class=\"btn btn-primary btn-sm\" data-pos-action=\"simpanArsip\">Simpan / Perbarui Arsip Hari Ini</button>' +",
    "            '</div>' +",
    "            '<div class=\"stack-12\">' + listHtml + '</div>' +",
    "          '</div>';",
    "      }",
    "",
    "      // =================================================================",
    "      // 10. PANDUAN & PENGATURAN PIN",
    "      // =================================================================",
    "      function renderPanduan(el) {",
    "        var list = state.data.panduan || [];",
    "        var isOwner = state.data.isOwner;",
    "        var stepsHtml = '';",
    "        for (var i = 0; i < list.length; i++) {",
    "          stepsHtml += '' +",
    "            '<div class=\"item-card\">' +",
    "              '<strong style=\"color:var(--emerald-900);\">' + esc(list[i].langkah) + '</strong>' +",
    "              '<div style=\"font-size:13.5px; color:var(--ink);\">' + esc(list[i].penjelasan) + '</div>' +",
    "            '</div>';",
    "        }",
    "",
    "        var pinCardHtml = '';",
    "        if (isOwner) {",
    "          pinCardHtml = '' +",
    "            '<div class=\"card card-mint stack-12\">' +",
    "              '<h3 class=\"section-title\">Ubah PIN Pemilik Web App</h3>' +",
    "              '<p class=\"section-sub\" style=\"margin:0;\">Gunakan 4 sampai 8 digit angka yang mudah diingat pemilik.</p>' +",
    "              '<form id=\"changePinForm\" class=\"grid-3\" style=\"align-items:end;\">' +",
    "                '<div class=\"field\"><label for=\"cpOld\">PIN Lama</label><input id=\"cpOld\" class=\"input num\" type=\"password\" inputmode=\"numeric\" maxlength=\"8\" required></div>' +",
    "                '<div class=\"field\"><label for=\"cpNew\">PIN Baru (4 sampai 8 digit)</label><input id=\"cpNew\" class=\"input num\" type=\"password\" inputmode=\"numeric\" maxlength=\"8\" required></div>' +",
    "                '<div><button type=\"submit\" id=\"btnChangePin\" class=\"btn btn-primary\" style=\"width:100%;\">Simpan PIN Baru</button></div>' +",
    "              '</form>' +",
    "            '</div>';",
    "        } else {",
    "          pinCardHtml = '' +",
    "            '<div class=\"card card-cream\">' +",
    "              '<h3 class=\"section-title\">Keamanan Akses Staff vs Pemilik</h3>' +",
    "              '<p style=\"margin:6px 0 12px; font-size:13.5px; color:var(--ink);\">Kasir dan tim dapur dapat memakai <strong>Input Pesanan</strong>, <strong>Menu Hari Ini</strong>, <strong>Rekap Dapur</strong>, <strong>Pesanan Harian</strong>, dan <strong>Rekapitulasi Masakan Harian</strong> tanpa PIN. Tab <strong>Bank Menu</strong>, <strong>Omzet</strong>, <strong>Arsip Penjualan</strong>, serta tombol <strong>Hapus Pesanan</strong> terkunci khusus PIN Pemilik.</p>' +",
    "              '<button type=\"button\" class=\"btn btn-primary btn-sm\" data-open-pin=\"panduan\">Buka Mode Pemilik untuk Ubah PIN</button>' +",
    "            '</div>';",
    "        }",
    "",
    "        el.innerHTML = '' +",
    "          pinCardHtml +",
    "          '<div class=\"card\">' +",
    "            '<h3 class=\"section-title\" style=\"margin-bottom:8px;\">Pasang di Layar Utama HP Android / Laptop</h3>' +",
    "            '<ol style=\"margin:0; padding-left:20px; font-size:13.5px; color:var(--ink); display:flex; flex-direction:column; gap:6px;\">' +",
    "              '<li>Buka tautan Web App ini di <strong>Google Chrome</strong>.</li>' +",
    "              '<li>Ketuk ikon titik tiga di kanan atas Chrome, lalu pilih <strong>Tambahkan ke Layar Utama (Add to Home Screen)</strong>.</li>' +",
    "              '<li>Beri nama <strong>Dago Téa POS</strong>. Ikon aplikasi akan muncul di layar utama dan bisa dibuka layar penuh seperti aplikasi Android.</li>' +",
    "            '</ol>' +",
    "          '</div>' +",
    "          '<div class=\"card stack-12\">' +",
    "            '<h2 class=\"section-title\">Alur Kerja Harian Dago Téa</h2>' +",
    "            (stepsHtml || '<p style=\"color:var(--muted);\">Belum ada catatan panduan di sheet Panduan.</p>') +",
    "          '</div>';",
    "      }",
    "",
    "      // =================================================================",
    "      // ACTIONS & EVENT DELEGATION",
    "      // =================================================================",
    "      function runPosAction(action) {",
    "        var needsOwner = (action === 'tutupPO' || action === 'simpanArsip');",
    "        if (needsOwner && (!state.data || !state.data.isOwner)) {",
    "          openPinModal(state.view);",
    "          return;",
    "        }",
    "        var execute = function () {",
    "          showToast('Memproses perintah...');",
    "          callServer('jalankanAksiPosWeb', [state.ownerToken, action], function (res) {",
    "            showToast((res && res.pesan) ? res.pesan : 'Selesai.');",
    "            refreshAllData(true);",
    "          }, function (err) {",
    "            showToast(err.message, true);",
    "          });",
    "        };",
    "        if (action === 'resetDapur') {",
    "          openConfirm(",
    "            'Reset Checklist Dapur?',",
    "            'Semua baris checklist di Rekap Dapur akan dikosongkan untuk hari baru. Data Pesanan Harian dan Arsip Penjualan tetap aman.',",
    "            'Ya, Kosongkan Dapur',",
    "            execute",
    "          );",
    "        } else if (action === 'tutupPO') {",
    "          openConfirm(",
    "            'Tutup PO & Arsipkan Hari Ini?',",
    "            'Status PO akan diubah menjadi TUTUP dan rekap hari ini akan disimpan ke Arsip Penjualan.',",
    "            'Ya, Tutup PO',",
    "            execute",
    "          );",
    "        } else {",
    "          execute();",
    "        }",
    "      }",
    "",
    "      // Global click delegation",
    "      document.addEventListener('click', function (ev) {",
    "        var target = ev.target.closest('button, a');",
    "        if (!target) return;",
    "",
    "        var viewBtn = target.getAttribute('data-view') || target.getAttribute('data-nav');",
    "        if (viewBtn) { setView(viewBtn); return; }",
    "",
    "        var openPinTarget = target.getAttribute('data-open-pin');",
    "        if (openPinTarget) { openPinModal(openPinTarget); return; }",
    "",
    "        var posAct = target.getAttribute('data-pos-action');",
    "        if (posAct) { runPosAction(posAct); return; }",
    "",
    "        if (target.id === 'btnDashTestVoice') {",
    "          unlockAudioOnce();",
    "          playChime();",
    "          setTimeout(function () { speakOrder('Tes notifikasi suara Dago Tea aktif'); }, 1050);",
    "          showToast('Bunyi lonceng tes diputar.');",
    "          return;",
    "        }",
    "        if (target.id === 'btnCopyBroadcast' && state.data && state.data.menuHariIni) {",
    "          copyText(state.data.menuHariIni.broadcastText || '', 'Teks Broadcast WA disalin! Siap paste ke WA.');",
    "          return;",
    "        }",
    "        if (target.id === 'btnSaveMenuHariIni') {",
    "          var keys = Object.keys(state.menuDirty);",
    "          if (keys.length === 0) return;",
    "          var updates = [];",
    "          for (var i = 0; i < keys.length; i++) {",
    "            var rNum = parseInt(keys[i], 10);",
    "            var u = state.menuDirty[keys[i]];",
    "            updates.push({ row: rNum, aktif: u.aktif, kuota: u.kuota });",
    "          }",
    "          target.disabled = true;",
    "          target.textContent = 'Menyimpan...';",
    "          callServer('simpanMenuHariIniWeb', [updates], function (res) {",
    "            state.menuDirty = {};",
    "            showToast(res.updated + ' menu diperbarui di Menu Hari Ini.');",
    "            refreshAllData(true);",
    "          }, function (err) {",
    "            target.disabled = false;",
    "            showToast(err.message, true);",
    "          });",
    "          return;",
    "        }",
    "",
    "        // Menu Hari Ini category filter",
    "        var mCat = target.getAttribute('data-menu-cat');",
    "        if (mCat) { state.menuCat = mCat; renderMenuHariIni(document.getElementById('view-menu')); return; }",
    "",
    "        // Input Pesanan category filter, layanan, stepper, clear, submit",
    "        var inCat = target.getAttribute('data-in-cat');",
    "        if (inCat) { state.inputForm.cat = inCat; renderInputPesanan(document.getElementById('view-input')); return; }",
    "",
    "        var lay = target.getAttribute('data-layanan');",
    "        if (lay) {",
    "          state.inputForm.layanan = lay;",
    "          if (!state.inputForm.sumberTouched) {",
    "            state.inputForm.sumber = (lay === 'Makan di Tempat') ? 'Datang Langsung' : 'WA Manual';",
    "          }",
    "          renderInputPesanan(document.getElementById('view-input'));",
    "          return;",
    "        }",
    "",
    "        var mejaPick = target.getAttribute('data-meja');",
    "        if (mejaPick) {",
    "          state.inputForm.noMeja = mejaPick;",
    "          renderInputPesanan(document.getElementById('view-input'));",
    "          return;",
    "        }",
    "",
    "        var discQuick = target.getAttribute('data-disc-quick');",
    "        if (discQuick !== null) {",
    "          var cartD = computeCartSummary();",
    "          var nextDisc = 0;",
    "          if (discQuick === '10pct') {",
    "            nextDisc = Math.round((cartD.subtotalRp * 0.1) / 500) * 500;",
    "          } else {",
    "            nextDisc = Math.max(0, parseInt(discQuick, 10) || 0);",
    "          }",
    "          state.inputForm.diskon = nextDisc > 0 ? String(nextDisc) : '';",
    "          var inpD = document.getElementById('inDiskon');",
    "          if (inpD) inpD.value = state.inputForm.diskon;",
    "          syncInputCartTotalsDom();",
    "          return;",
    "        }",
    "",
    "        if (target.id === 'btnResetBackdate') {",
    "          state.inputForm.tanggalIso = '';",
    "          state.inputForm.showInactive = false;",
    "          renderInputPesanan(document.getElementById('view-input'));",
    "          return;",
    "        }",
    "",
    "        var openItemNoteKode = target.getAttribute('data-open-item-note');",
    "        if (openItemNoteKode) {",
    "          var curQ = parseFloat(String(state.inputForm.qtyMap[openItemNoteKode] || '0').replace(',', '.')) || 0;",
    "          if (curQ <= 0) state.inputForm.qtyMap[openItemNoteKode] = '1';",
    "          var listWrapN = document.getElementById('inMenuListWrap');",
    "          if (listWrapN) listWrapN.innerHTML = buildInputMenuListHtml();",
    "          syncInputCartTotalsDom();",
    "          var inpN = document.querySelector('[data-item-note=\"' + openItemNoteKode + '\"]');",
    "          if (inpN) inpN.focus();",
    "          return;",
    "        }",
    "",
    "        var step = target.getAttribute('data-step');",
    "        if (step) {",
    "          var kode = target.getAttribute('data-kode');",
    "          var cur = parseFloat(String(state.inputForm.qtyMap[kode] || '0').replace(',', '.')) || 0;",
    "          var next = Math.max(0, Math.round((cur + parseFloat(step)) * 100) / 100);",
    "          if (next <= 0) {",
    "            delete state.inputForm.qtyMap[kode];",
    "            delete state.inputForm.noteMap[kode];",
    "          } else {",
    "            state.inputForm.qtyMap[kode] = String(next);",
    "          }",
    "          var listWrap = document.getElementById('inMenuListWrap');",
    "          if (listWrap) listWrap.innerHTML = buildInputMenuListHtml();",
    "          syncInputCartTotalsDom();",
    "          return;",
    "        }",
    "",
    "        if (target.id === 'btnDeskClear' || target.id === 'btnDockClear') {",
    "          state.inputForm.nama = '';",
    "          state.inputForm.noWa = '';",
    "          state.inputForm.layanan = 'Ambil Sendiri';",
    "          state.inputForm.noMeja = '1';",
    "          state.inputForm.alamat = '';",
    "          state.inputForm.catatan = '';",
    "          state.inputForm.sumber = 'WA Manual';",
    "          state.inputForm.sumberTouched = false;",
    "          state.inputForm.statusBayar = 'Belum Bayar';",
    "          state.inputForm.sudahBayar = '';",
    "          state.inputForm.diskon = '';",
    "          state.inputForm.tanggalIso = '';",
    "          state.inputForm.showInactive = false;",
    "          state.inputForm.qtyMap = {};",
    "          state.inputForm.noteMap = {};",
    "          setInputSubmitBusy(false);",
    "          renderInputPesanan(document.getElementById('view-input'));",
    "          showToast('Form pesanan dibersihkan.');",
    "          return;",
    "        }",
    "        if (target.id === 'btnDeskSubmit' || target.id === 'btnDockSubmit') {",
    "          submitOrderFromInput();",
    "          return;",
    "        }",
    "        if (target.id === 'btnDismissReceipt') {",
    "          state.inputForm.lastReceipt = null;",
    "          renderInputPesanan(document.getElementById('view-input'));",
    "          return;",
    "        }",
    "",
    "        // Bank Menu actions",
    "        var bCat = target.getAttribute('data-bank-cat');",
    "        if (bCat) { state.bankCat = bCat; renderBankMenu(document.getElementById('view-bank')); return; }",
    "        if (target.id === 'btnAddBankMenu') { openBankModal(null); return; }",
    "        if (target.id === 'btnAddBahan') { addBankBahanRow('', '', true); return; }",
    "        if (target.id === 'btnClearBahan') {",
    "          state.bankBahan = [];",
    "          renderBankBahanList(-1);",
    "          return;",
    "        }",
    "        var qBahanNama = target.getAttribute('data-quick-bahan-nama');",
    "        if (qBahanNama) {",
    "          var qBahanBiaya = target.getAttribute('data-quick-bahan-biaya') || '';",
    "          addBankBahanRow(qBahanNama, qBahanBiaya, false);",
    "          var listEl = document.getElementById('bkBahanList');",
    "          if (listEl) listEl.scrollTop = listEl.scrollHeight;",
    "          return;",
    "        }",
    "        var delBahanIdx = target.getAttribute('data-bahan-del');",
    "        if (delBahanIdx !== null) {",
    "          var idxNum = parseInt(delBahanIdx, 10);",
    "          if (!isNaN(idxNum) && idxNum >= 0 && idxNum < state.bankBahan.length) {",
    "            state.bankBahan.splice(idxNum, 1);",
    "            renderBankBahanList(-1);",
    "          }",
    "          return;",
    "        }",
    "        var editBankRow = target.getAttribute('data-edit-bank');",
    "        if (editBankRow && state.data && state.data.bankMenu) {",
    "          var listB = state.data.bankMenu.items;",
    "          for (var bi = 0; bi < listB.length; bi++) {",
    "            if (String(listB[bi].row) === editBankRow) { openBankModal(listB[bi]); break; }",
    "          }",
    "          return;",
    "        }",
    "",
    "        // Rekap Dapur actions",
    "        var df = target.getAttribute('data-dapur-filter');",
    "        if (df) { state.dapurFilter = df; renderRekapDapur(document.getElementById('view-dapur')); return; }",
    "        var toggleSiapRow = target.getAttribute('data-toggle-siap');",
    "        if (toggleSiapRow) {",
    "          var nextReady = target.getAttribute('data-cur-siap') !== '1';",
    "          target.disabled = true;",
    "          callServer('ubahStatusSiapDapurWeb', [parseInt(toggleSiapRow, 10), nextReady], function () {",
    "            showToast(nextReady ? 'Item ditandai SIAP.' : 'Status siap dibatalkan.');",
    "            refreshAllData(true);",
    "          }, function (err) {",
    "            target.disabled = false;",
    "            showToast(err.message, true);",
    "          });",
    "          return;",
    "        }",
    "",
    "        // Pesanan Harian filters & quick pay",
    "        var pf = target.getAttribute('data-pesanan-filter');",
    "        if (pf) { state.pesananFilter = pf; renderPesananHarian(document.getElementById('view-pesanan')); return; }",
    "",
    "        var editOrdRow = target.getAttribute('data-edit-order');",
    "        if (editOrdRow) { openEditOrderModal(parseInt(editOrdRow, 10)); return; }",
    "",
    "        var delOrdRow = target.getAttribute('data-delete-order');",
    "        if (delOrdRow) {",
    "          if (!state.data || !state.data.isOwner) {",
    "            showToast('Hapus pesanan khusus Mode Pemilik.', true);",
    "            openPinModal('pesanan');",
    "            return;",
    "          }",
    "          var delRowNum = parseInt(delOrdRow, 10);",
    "          var delOrd = findOrderByRow(delRowNum);",
    "          if (!delOrd) return;",
    "          openConfirm(",
    "            'Hapus Pesanan #' + delOrd.row + '?',",
    "            'Pesanan atas nama ' + delOrd.nama + ' (' + delOrd.detail + ' | ' + fmtRp(delOrd.total) + ') beserta seluruh item dapurnya akan dihapus permanen.',",
    "            'Ya, Hapus Permanen',",
    "            function () {",
    "              showToast('Menghapus pesanan #' + delOrd.row + '...');",
    "              callServer('hapusPesananWeb', [state.ownerToken, delOrd.row], function (res) {",
    "                showToast('Pesanan #' + res.row + ' (' + res.nama + ') berhasil dihapus.');",
    "                refreshAllData(true);",
    "              }, function (err) {",
    "                showToast(err.message, true);",
    "              });",
    "            },",
    "            true",
    "          );",
    "          return;",
    "        }",
    "",
    "        var openPayRow = target.getAttribute('data-open-pay');",
    "        if (openPayRow) { openPayModal(parseInt(openPayRow, 10)); return; }",
    "",
    "        // Edit Order modal controls",
    "        var eoLay = target.getAttribute('data-eo-layanan');",
    "        if (eoLay) {",
    "          state.editOrder.layanan = eoLay;",
    "          var btnsL = document.querySelectorAll('#eoLayananSeg [data-eo-layanan]');",
    "          for (var li = 0; li < btnsL.length; li++) btnsL[li].classList.toggle('active', btnsL[li].getAttribute('data-eo-layanan') === eoLay);",
    "          syncEditOrderNamaUi();",
    "          return;",
    "        }",
    "        var eoMeja = target.getAttribute('data-eo-meja');",
    "        if (eoMeja) {",
    "          state.editOrder.noMeja = eoMeja;",
    "          syncEditOrderNamaUi();",
    "          return;",
    "        }",
    "        var eoOpenNoteKode = target.getAttribute('data-eo-open-note');",
    "        if (eoOpenNoteKode) {",
    "          var eoCurQ = parseFloat(String(state.editOrder.qtyMap[eoOpenNoteKode] || '0').replace(',', '.')) || 0;",
    "          if (eoCurQ <= 0) state.editOrder.qtyMap[eoOpenNoteKode] = '1';",
    "          document.getElementById('eoMenuListWrap').innerHTML = buildEditOrderMenuListHtml();",
    "          syncEditOrderSummary();",
    "          var eoInpN = document.querySelector('[data-eo-note=\"' + eoOpenNoteKode + '\"]');",
    "          if (eoInpN) eoInpN.focus();",
    "          return;",
    "        }",
    "",
    "        var eoStep = target.getAttribute('data-eo-step');",
    "        if (eoStep) {",
    "          var eoKode = target.getAttribute('data-kode');",
    "          var eoCur = parseFloat(String(state.editOrder.qtyMap[eoKode] || '0').replace(',', '.')) || 0;",
    "          var eoNext = Math.max(0, Math.round((eoCur + parseFloat(eoStep)) * 100) / 100);",
    "          if (eoNext <= 0) {",
    "            delete state.editOrder.qtyMap[eoKode];",
    "            if (state.editOrder.noteMap) delete state.editOrder.noteMap[eoKode];",
    "          } else {",
    "            state.editOrder.qtyMap[eoKode] = String(eoNext);",
    "          }",
    "          document.getElementById('eoMenuListWrap').innerHTML = buildEditOrderMenuListHtml();",
    "          syncEditOrderSummary();",
    "          return;",
    "        }",
    "",
    "        // Pay Modal controls",
    "        var pMode = target.getAttribute('data-pay-mode');",
    "        if (pMode) {",
    "          state.payModal.mode = pMode;",
    "          var pmBtns = document.querySelectorAll('[data-pay-mode]');",
    "          for (var mi = 0; mi < pmBtns.length; mi++) pmBtns[mi].classList.toggle('active', pmBtns[mi].getAttribute('data-pay-mode') === pMode);",
    "          document.getElementById('payAmountLabel').textContent = pMode === 'add' ? 'Nominal Dibayar Sekarang (Rp)' : 'Total Sudah Dibayar Keseluruhan (Rp)';",
    "          document.getElementById('payAmountInput').value = pMode === 'set' ? String(state.payModal.sudahBayar || 0) : '';",
    "          syncPayModalPreview();",
    "          return;",
    "        }",
    "        var pMet = target.getAttribute('data-pay-method');",
    "        if (pMet) {",
    "          state.payModal.metode = pMet;",
    "          var ptBtns = document.querySelectorAll('[data-pay-method]');",
    "          for (var ti = 0; ti < ptBtns.length; ti++) ptBtns[ti].classList.toggle('active', ptBtns[ti].getAttribute('data-pay-method') === pMet);",
    "          syncPayModalPreview();",
    "          return;",
    "        }",
    "        var pQuick = target.getAttribute('data-pay-quick');",
    "        if (pQuick) {",
    "          var pm = state.payModal;",
    "          var qVal = 0;",
    "          if (pQuick === 'half') {",
    "            var targetHalf = Math.round(pm.total / 2 / 500) * 500;",
    "            qVal = pm.mode === 'add' ? Math.max(0, targetHalf - pm.sudahBayar) : targetHalf;",
    "          } else {",
    "            qVal = pm.mode === 'add' ? pm.sisa : pm.total;",
    "          }",
    "          document.getElementById('payAmountInput').value = String(qVal);",
    "          syncPayModalPreview();",
    "          return;",
    "        }",
    "",
    "        var quickPayRow = target.getAttribute('data-quick-pay');",
    "        if (quickPayRow) {",
    "          var newPay = target.getAttribute('data-pay-status');",
    "          target.disabled = true;",
    "          callServer('ubahStatusPesananWeb', [parseInt(quickPayRow, 10), 'statusBayar', newPay], function () {",
    "            showToast('Status bayar diubah menjadi ' + newPay + '.');",
    "            refreshAllData(true);",
    "          }, function (err) {",
    "            target.disabled = false;",
    "            showToast(err.message, true);",
    "          });",
    "          return;",
    "        }",
    "",
    "        // Rekapitulasi Masakan filter",
    "        var rf = target.getAttribute('data-rekap-filter');",
    "        if (rf) { state.rekapFilter = rf; renderRekapMasakan(document.getElementById('view-rekap')); return; }",
    "",
    "        // Period selector tabs (Pesanan Harian, Rekapitulasi Masakan, Omzet)",
    "        var periodTab = target.getAttribute('data-period-tab');",
    "        var periodMode = target.getAttribute('data-period-mode');",
    "        if (periodTab && periodMode && state.periods[periodTab]) {",
    "          var metaP = (state.data && state.data.meta) || {};",
    "          var prevMode = state.periods[periodTab].mode;",
    "          state.periods[periodTab].mode = periodMode;",
    "          if (!state.periods[periodTab].date && metaP.tanggalIso) state.periods[periodTab].date = metaP.tanggalIso;",
    "          if (!state.periods[periodTab].month && metaP.bulanIso) state.periods[periodTab].month = metaP.bulanIso;",
    "          if (periodTab === 'rekap') state.rekapFilter = 'AUTO';",
    "          renderActiveView();",
    "          if (periodMode === 'today' || periodMode === 'month' || (periodMode === 'date' && state.periods[periodTab].date !== metaP.tanggalIso) || prevMode !== periodMode) {",
    "            refreshAllData(true);",
    "          }",
    "          return;",
    "        }",
    "",
    "        // Omzet actions",
    "        if (target.id === 'btnSaveBiayaLain') {",
    "          var inpB = document.getElementById('inBiayaLain');",
    "          var valB = Number(inpB ? inpB.value : 0) || 0;",
    "          target.disabled = true;",
    "          callServer('simpanBiayaLainWeb', [state.ownerToken, valB], function () {",
    "            showToast('Biaya lain tersimpan (' + fmtRp(valB) + ').');",
    "            refreshAllData(true);",
    "          }, function (err) {",
    "            target.disabled = false;",
    "            showToast(err.message, true);",
    "          });",
    "          return;",
    "        }",
    "      });",
    "",
    "      // Input & change delegation (updates only list containers so search inputs keep focus!)",
    "      document.addEventListener('input', function (ev) {",
    "        var t = ev.target;",
    "        if (!t) return;",
    "        if (t.id === 'mhiSearch') {",
    "          state.menuSearch = t.value;",
    "          var w1 = document.getElementById('mhiListWrap');",
    "          if (w1) w1.innerHTML = buildMenuHariIniListHtml();",
    "          return;",
    "        }",
    "        if (t.id === 'inSearch') {",
    "          state.inputForm.search = t.value;",
    "          var w2 = document.getElementById('inMenuListWrap');",
    "          if (w2) w2.innerHTML = buildInputMenuListHtml();",
    "          return;",
    "        }",
    "        if (t.id === 'bankSearch') {",
    "          state.bankSearch = t.value;",
    "          var w3 = document.getElementById('bankTableBody');",
    "          if (w3) w3.innerHTML = buildBankMenuRowsHtml();",
    "          return;",
    "        }",
    "        if (t.id === 'dapurSearch') {",
    "          state.dapurSearch = t.value;",
    "          var w4 = document.getElementById('dapurListWrap');",
    "          if (w4) w4.innerHTML = buildDapurListHtml();",
    "          return;",
    "        }",
    "        if (t.id === 'pesananSearch') {",
    "          state.pesananSearch = t.value;",
    "          var w5 = document.getElementById('pesananListWrap');",
    "          if (w5) w5.innerHTML = buildPesananListHtml();",
    "          return;",
    "        }",
    "",
    "        if (t.id === 'bkHarga' || t.id === 'bkHpp') {",
    "          syncBankHppPreview();",
    "          return;",
    "        }",
    "        var bNamaIdx = t.getAttribute('data-bahan-nama');",
    "        if (bNamaIdx !== null) {",
    "          var biN = parseInt(bNamaIdx, 10);",
    "          if (!isNaN(biN) && state.bankBahan[biN]) {",
    "            state.bankBahan[biN].nama = t.value;",
    "            // Auto-isi estimasi biaya jika bahan cocok dg katalog & kolom biaya masih kosong",
    "            var curBi = String(state.bankBahan[biN].biaya || '').trim();",
    "            var known = getKnownBahanMap()[String(t.value || '').trim().toLowerCase()];",
    "            if (!curBi && known && known.biaya > 0) {",
    "              state.bankBahan[biN].biaya = String(known.biaya);",
    "              var biayaInp = document.querySelector('[data-bahan-biaya=\"' + biN + '\"]');",
    "              if (biayaInp) biayaInp.value = String(known.biaya);",
    "            }",
    "            syncBankHppPreview();",
    "          }",
    "          return;",
    "        }",
    "        var bBiayaIdx = t.getAttribute('data-bahan-biaya');",
    "        if (bBiayaIdx !== null) {",
    "          var biB = parseInt(bBiayaIdx, 10);",
    "          if (!isNaN(biB) && state.bankBahan[biB]) {",
    "            state.bankBahan[biB].biaya = t.value;",
    "            syncBankHppPreview();",
    "          }",
    "          return;",
    "        }",
    "        if (t.id === 'inNama') { state.inputForm.nama = t.value; return; }",
    "        if (t.id === 'inWa') { state.inputForm.noWa = t.value; return; }",
    "        if (t.id === 'inAlamat') { state.inputForm.alamat = t.value; return; }",
    "        if (t.id === 'inCatatan') { state.inputForm.catatan = t.value; return; }",
    "        if (t.id === 'inSudahBayar') { state.inputForm.sudahBayar = t.value; return; }",
    "        if (t.id === 'inDiskon') {",
    "          state.inputForm.diskon = t.value;",
    "          syncInputCartTotalsDom();",
    "          return;",
    "        }",
    "        if (t.id === 'eoDiskon') {",
    "          state.editOrder.diskon = t.value;",
    "          syncEditOrderSummary();",
    "          return;",
    "        }",
    "",
    "        if (t.id === 'eoMenuSearch') {",
    "          state.editOrder.search = t.value;",
    "          var wEo = document.getElementById('eoMenuListWrap');",
    "          if (wEo) wEo.innerHTML = buildEditOrderMenuListHtml();",
    "          return;",
    "        }",
    "        if (t.id === 'payAmountInput') { syncPayModalPreview(); return; }",
    "",
    "        var eoNoteKode = t.getAttribute('data-eo-note');",
    "        if (eoNoteKode) {",
    "          if (!state.editOrder.noteMap) state.editOrder.noteMap = {};",
    "          if (t.value) state.editOrder.noteMap[eoNoteKode] = t.value;",
    "          else delete state.editOrder.noteMap[eoNoteKode];",
    "          return;",
    "        }",
    "",
    "        var eoQtyKode = t.getAttribute('data-eo-qty');",
    "        if (eoQtyKode) {",
    "          var evStr = String(t.value || '').replace(/[^0-9.,]/g, '');",
    "          if (evStr === '') {",
    "            delete state.editOrder.qtyMap[eoQtyKode];",
    "            if (state.editOrder.noteMap) delete state.editOrder.noteMap[eoQtyKode];",
    "          } else {",
    "            state.editOrder.qtyMap[eoQtyKode] = evStr;",
    "          }",
    "          var eoCard = t.closest('.menu-pick-card');",
    "          var eoParsed = parseFloat(evStr.replace(',', '.')) || 0;",
    "          if (eoCard) {",
    "            eoCard.classList.toggle('has-qty', eoParsed > 0);",
    "            var eoNw = eoCard.querySelector('.menu-pick-note-wrap');",
    "            if (eoNw) eoNw.classList.toggle('hidden', !(eoParsed > 0));",
    "            var eoBt = eoCard.querySelector('.btn-item-note-toggle');",
    "            if (eoBt) eoBt.classList.toggle('hidden', eoParsed > 0);",
    "          }",
    "          syncEditOrderSummary();",
    "          return;",
    "        }",
    "",
    "        var itemNoteKode = t.getAttribute('data-item-note');",
    "        if (itemNoteKode) {",
    "          if (!state.inputForm.noteMap) state.inputForm.noteMap = {};",
    "          if (t.value) state.inputForm.noteMap[itemNoteKode] = t.value;",
    "          else delete state.inputForm.noteMap[itemNoteKode];",
    "          syncInputCartTotalsDom();",
    "          return;",
    "        }",
    "",
    "        var qKode = t.getAttribute('data-qty-kode');",
    "        if (qKode) {",
    "          var v = String(t.value || '').replace(/[^0-9.,]/g, '');",
    "          if (v === '') {",
    "            delete state.inputForm.qtyMap[qKode];",
    "            if (state.inputForm.noteMap) delete state.inputForm.noteMap[qKode];",
    "          } else {",
    "            state.inputForm.qtyMap[qKode] = v;",
    "          }",
    "          var card = t.closest('.menu-pick-card');",
    "          var parsed = parseFloat(v.replace(',', '.')) || 0;",
    "          if (card) {",
    "            card.classList.toggle('has-qty', parsed > 0);",
    "            var nw = card.querySelector('.menu-pick-note-wrap');",
    "            if (nw) nw.classList.toggle('hidden', !(parsed > 0));",
    "            var bt = card.querySelector('.btn-item-note-toggle');",
    "            if (bt) bt.classList.toggle('hidden', parsed > 0);",
    "          }",
    "          syncInputCartTotalsDom();",
    "          return;",
    "        }",
    "",
    "        var kRow = t.getAttribute('data-mhi-kuota');",
    "        if (kRow) {",
    "          if (!state.menuDirty[kRow]) state.menuDirty[kRow] = {};",
    "          state.menuDirty[kRow].kuota = t.value;",
    "          var cnt = Object.keys(state.menuDirty).length;",
    "          var btnSave = document.getElementById('btnSaveMenuHariIni');",
    "          if (btnSave) {",
    "            btnSave.disabled = cnt === 0;",
    "            btnSave.textContent = cnt > 0 ? ('Simpan Perubahan (' + cnt + ')') : 'Simpan Perubahan';",
    "          }",
    "          var dirtySt = document.getElementById('mhiDirtyStatus');",
    "          if (dirtySt) {",
    "            dirtySt.textContent = cnt > 0 ? (cnt + ' menu diubah, siap disimpan.') : 'Belum ada perubahan menu atau kuota.';",
    "          }",
    "        }",
    "      });",
    "",
    "      document.addEventListener('change', function (ev) {",
    "        var t = ev.target;",
    "        if (!t) return;",
    "        if (t.id === 'inSumber') {",
    "          state.inputForm.sumber = t.value;",
    "          state.inputForm.sumberTouched = true;",
    "          return;",
    "        }",
    "        if (t.id === 'inTanggal') {",
    "          var todayIsoVal = (state.data && state.data.meta && state.data.meta.tanggalIso) || '';",
    "          var pickedIso = String(t.value || '').trim();",
    "          if (pickedIso && todayIsoVal && pickedIso > todayIsoVal) {",
    "            showToast('Tanggal pesanan tidak boleh di masa depan.', true);",
    "            t.value = todayIsoVal;",
    "            pickedIso = '';",
    "          }",
    "          state.inputForm.tanggalIso = (pickedIso && pickedIso !== todayIsoVal) ? pickedIso : '';",
    "          if (state.inputForm.tanggalIso) state.inputForm.showInactive = true;",
    "          renderInputPesanan(document.getElementById('view-input'));",
    "          return;",
    "        }",
    "        if (t.id === 'inShowInactive') {",
    "          state.inputForm.showInactive = t.checked;",
    "          renderInputPesanan(document.getElementById('view-input'));",
    "          return;",
    "        }",
    "        if (t.id === 'inStatusBayar') {",
    "          state.inputForm.statusBayar = t.value;",
    "          var dpWrap = document.getElementById('inDpWrap');",
    "          if (dpWrap) dpWrap.classList.toggle('hidden', t.value.indexOf('Bayar Sebagian') !== 0);",
    "          return;",
    "        }",
    "        if (t.id === 'eoShowAll') {",
    "          state.editOrder.showAll = t.checked;",
    "          document.getElementById('eoShowAllWrap').classList.toggle('checked', t.checked);",
    "          document.getElementById('eoMenuListWrap').innerHTML = buildEditOrderMenuListHtml();",
    "          return;",
    "        }",
    "        if (t.id === 'bkAktif') {",
    "          document.getElementById('bkAktifWrap').classList.toggle('checked', t.checked);",
    "          return;",
    "        }",
    "        var pMonthTab = t.getAttribute('data-period-month');",
    "        if (pMonthTab && state.periods[pMonthTab] && t.value) {",
    "          var maxMo = (state.data && state.data.meta && state.data.meta.bulanIso) || '';",
    "          if (maxMo && t.value > maxMo) {",
    "            showToast('Bulan laporan tidak boleh di masa depan.', true);",
    "            t.value = maxMo;",
    "          }",
    "          state.periods[pMonthTab].mode = 'month';",
    "          state.periods[pMonthTab].month = t.value;",
    "          if (pMonthTab === 'rekap') state.rekapFilter = 'AUTO';",
    "          refreshAllData(false);",
    "          return;",
    "        }",
    "        var pDateTab = t.getAttribute('data-period-date');",
    "        if (pDateTab && state.periods[pDateTab] && t.value) {",
    "          var maxDt = (state.data && state.data.meta && state.data.meta.tanggalIso) || '';",
    "          if (maxDt && t.value > maxDt) {",
    "            showToast('Tanggal laporan tidak boleh di masa depan.', true);",
    "            t.value = maxDt;",
    "          }",
    "          state.periods[pDateTab].mode = 'date';",
    "          state.periods[pDateTab].date = t.value;",
    "          if (pDateTab === 'rekap') state.rekapFilter = 'AUTO';",
    "          refreshAllData(false);",
    "          return;",
    "        }",
    "",
    "        var mhiRow = t.getAttribute('data-mhi-aktif');",
    "        if (mhiRow) {",
    "          if (!state.menuDirty[mhiRow]) state.menuDirty[mhiRow] = {};",
    "          state.menuDirty[mhiRow].aktif = t.checked;",
    "          renderMenuHariIni(document.getElementById('view-menu'));",
    "          return;",
    "        }",
    "",
    "        var bungkusRow = t.getAttribute('data-order-bungkus');",
    "        if (bungkusRow) {",
    "          var checked = t.checked;",
    "          t.disabled = true;",
    "          callServer('ubahStatusPesananWeb', [parseInt(bungkusRow, 10), 'dibungkus', checked], function () {",
    "            showToast(checked ? 'Pesanan ditandai sudah dibungkus.' : 'Status bungkus dibatalkan.');",
    "            refreshAllData(true);",
    "          }, function (err) {",
    "            t.disabled = false;",
    "            t.checked = !checked;",
    "            showToast(err.message, true);",
    "          });",
    "          return;",
    "        }",
    "",
    "        var payRow = t.getAttribute('data-order-pay');",
    "        if (payRow) {",
    "          var val = t.value;",
    "          var pRowNum = parseInt(payRow, 10);",
    "          if (val.indexOf('Bayar Sebagian') === 0) {",
    "            var presetM = val.indexOf('QRIS') !== -1 ? 'QRIS/TF' : 'Cash';",
    "            renderPesananHarian(document.getElementById('view-pesanan'));",
    "            openPayModal(pRowNum, presetM);",
    "            return;",
    "          }",
    "          t.disabled = true;",
    "          callServer('ubahStatusPesananWeb', [pRowNum, 'statusBayar', val], function () {",
    "            showToast('Status bayar diperbarui: ' + val);",
    "            refreshAllData(true);",
    "          }, function (err) {",
    "            t.disabled = false;",
    "            showToast(err.message, true);",
    "          });",
    "        }",
    "      });",
    "",
    "      // Form submissions",
    "      document.getElementById('pinForm').addEventListener('submit', function (ev) {",
    "        ev.preventDefault();",
    "        var pin = document.getElementById('pinInput').value.trim();",
    "        var errBox = document.getElementById('pinError');",
    "        var btn = document.getElementById('btnSubmitPin');",
    "        errBox.classList.add('hidden');",
    "        btn.disabled = true;",
    "        btn.textContent = 'Memeriksa PIN...';",
    "        callServer('verifikasiPinPemilik', [pin], function (res) {",
    "          btn.disabled = false;",
    "          btn.textContent = 'Buka Mode Pemilik';",
    "          state.ownerToken = res.token;",
    "          try { sessionStorage.setItem(OWNER_TOKEN_KEY, res.token); } catch (e) {}",
    "          var nextView = state.pendingViewAfterPin || state.view;",
    "          closePinModal();",
    "          state.view = nextView;",
    "          showToast('Mode Pemilik aktif.');",
    "          refreshAllData(true);",
    "        }, function (err) {",
    "          btn.disabled = false;",
    "          btn.textContent = 'Buka Mode Pemilik';",
    "          errBox.textContent = err.message;",
    "          errBox.classList.remove('hidden');",
    "          document.getElementById('pinInput').select();",
    "        });",
    "      });",
    "",
    "      document.getElementById('bankForm').addEventListener('submit', function (ev) {",
    "        ev.preventDefault();",
    "        var errBox = document.getElementById('bankModalErr');",
    "        var btn = document.getElementById('btnSaveBank');",
    "        errBox.classList.add('hidden');",
    "        var cleanBahan = [];",
    "        for (var i = 0; i < state.bankBahan.length; i++) {",
    "          var bn = String(state.bankBahan[i].nama || '').trim();",
    "          var bb = Math.max(0, Math.round(Number(state.bankBahan[i].biaya) || 0));",
    "          if (!bn && bb <= 0) continue;",
    "          if (!bn) {",
    "            errBox.textContent = 'Nama bahan masakan pada baris ke-' + (i + 1) + ' wajib diisi.';",
    "            errBox.classList.remove('hidden');",
    "            return;",
    "          }",
    "          cleanBahan.push({ nama: bn, biaya: bb });",
    "        }",
    "        if (cleanBahan.length > MAX_BAHAN_ITEMS) {",
    "          errBox.textContent = 'Maksimal ' + MAX_BAHAN_ITEMS + ' item bahan masakan untuk 1 menu.';",
    "          errBox.classList.remove('hidden');",
    "          return;",
    "        }",
    "        btn.disabled = true;",
    "        btn.textContent = 'Menyimpan...';",
    "        var item = {",
    "          row: document.getElementById('bkRow').value ? parseInt(document.getElementById('bkRow').value, 10) : 0,",
    "          kategori: document.getElementById('bkKat').value,",
    "          nama: document.getElementById('bkNama').value.trim(),",
    "          harga: Number(document.getElementById('bkHarga').value) || 0,",
    "          hpp: document.getElementById('bkHpp').value.trim(),",
    "          bahan: cleanBahan,",
    "          aktifkanHariIni: document.getElementById('bkAktif').checked",
    "        };",
    "        callServer('simpanBankMenuItemWeb', [state.ownerToken, item], function (res) {",
    "          btn.disabled = false;",
    "          btn.textContent = 'Simpan ke Bank Menu';",
    "          closeBankModal();",
    "          showToast('Menu \"' + res.nama + '\" tersimpan' + (res.bahanCount > 0 ? (' (' + res.bahanCount + ' bahan, HPP ' + fmtRp(res.hpp) + ')') : '') + '.');",
    "          refreshAllData(true);",
    "        }, function (err) {",
    "          btn.disabled = false;",
    "          btn.textContent = 'Simpan ke Bank Menu';",
    "          errBox.textContent = err.message;",
    "          errBox.classList.remove('hidden');",
    "        });",
    "      });",
    "",
    "      document.addEventListener('submit', function (ev) {",
    "        if (ev.target && ev.target.id === 'changePinForm') {",
    "          ev.preventDefault();",
    "          var oldP = document.getElementById('cpOld').value.trim();",
    "          var newP = document.getElementById('cpNew').value.trim();",
    "          var btn = document.getElementById('btnChangePin');",
    "          btn.disabled = true;",
    "          callServer('ubahPinPemilik', [state.ownerToken, oldP, newP], function (res) {",
    "            btn.disabled = false;",
    "            document.getElementById('cpOld').value = '';",
    "            document.getElementById('cpNew').value = '';",
    "            showToast(res.pesan || 'PIN Pemilik berhasil diubah.');",
    "          }, function (err) {",
    "            btn.disabled = false;",
    "            showToast(err.message, true);",
    "          });",
    "        }",
    "      });",
    "",
    "      // Header & Modal controls",
    "      document.getElementById('btnThemeToggle').addEventListener('click', function () {",
    "        var cur = document.documentElement.getAttribute('data-theme') === 'dark' ? 'dark' : 'light';",
    "        var next = cur === 'dark' ? 'light' : 'dark';",
    "        applyTheme(next, true);",
    "        showToast(next === 'dark' ? 'Mode Gelap aktif.' : 'Mode Terang aktif.');",
    "      });",
    "      document.getElementById('btnOpenDrawer').addEventListener('click', openDrawer);",
    "      document.getElementById('btnCloseDrawer').addEventListener('click', closeDrawer);",
    "      document.getElementById('drawerBackdrop').addEventListener('click', closeDrawer);",
    "      document.getElementById('btnVoiceToggle').addEventListener('click', toggleVoiceMonitor);",
    "      document.getElementById('btnRefreshAll').addEventListener('click', function () { refreshAllData(false); });",
    "      document.getElementById('btnGlobalRetry').addEventListener('click', function () { refreshAllData(false); });",
    "      document.getElementById('btnVoiceDismiss').addEventListener('click', function () {",
    "        document.getElementById('voiceBanner').classList.add('hidden');",
    "      });",
    "      document.getElementById('btnVoiceGoDapur').addEventListener('click', function () {",
    "        document.getElementById('voiceBanner').classList.add('hidden');",
    "        setView('dapur');",
    "      });",
    "",
    "      document.getElementById('btnOwnerToggle').addEventListener('click', function () {",
    "        if (state.data && state.data.isOwner) {",
    "          var tok = state.ownerToken;",
    "          state.ownerToken = '';",
    "          try { sessionStorage.removeItem(OWNER_TOKEN_KEY); } catch (e) {}",
    "          callServer('kunciModePemilik', [tok], function () {",
    "            if (LOCKED_VIEWS[state.view]) state.view = 'dashboard';",
    "            showToast('Kembali ke Mode Kasir. Data keuangan dikunci.');",
    "            refreshAllData(true);",
    "          }, function () {",
    "            if (LOCKED_VIEWS[state.view]) state.view = 'dashboard';",
    "            refreshAllData(true);",
    "          });",
    "        } else {",
    "          openPinModal(state.view);",
    "        }",
    "      });",
    "",
    "      document.getElementById('editOrderForm').addEventListener('submit', function (ev) {",
    "        ev.preventDefault();",
    "        var eo = state.editOrder;",
    "        var errBox = document.getElementById('eoErr');",
    "        var btn = document.getElementById('btnSaveEditOrder');",
    "        errBox.classList.add('hidden');",
    "        var nama = document.getElementById('eoNama').value.trim();",
    "        var items = [];",
    "        var codes = Object.keys(eo.qtyMap);",
    "        for (var i = 0; i < codes.length; i++) {",
    "          var q = parseFloat(String(eo.qtyMap[codes[i]] || '').replace(',', '.')) || 0;",
    "          if (q > 0) {",
    "            items.push({",
    "              kode: codes[i],",
    "              qty: Math.round(q * 100) / 100,",
    "              catatan: (eo.noteMap && eo.noteMap[codes[i]]) ? String(eo.noteMap[codes[i]]).trim() : ''",
    "            });",
    "          }",
    "        }",
    "        if (eo.layanan !== 'Makan di Tempat' && !nama) {",
    "          errBox.textContent = 'Nama pembeli wajib diisi.';",
    "          errBox.classList.remove('hidden');",
    "          return;",
    "        }",
    "        if (items.length === 0) {",
    "          errBox.textContent = 'Pilih minimal 1 menu (qty > 0).';",
    "          errBox.classList.remove('hidden');",
    "          return;",
    "        }",
    "        btn.disabled = true;",
    "        btn.textContent = 'Menyimpan...';",
    "        var isOwnerEdit = !!(state.data && state.data.isOwner);",
    "        var payload = {",
    "          row: eo.row,",
    "          nama: nama,",
    "          noWa: document.getElementById('eoWa').value.trim(),",
    "          layanan: eo.layanan,",
    "          noMeja: eo.layanan === 'Makan di Tempat' ? (eo.noMeja || '1') : '',",
    "          alamat: eo.layanan === 'Antar' ? document.getElementById('eoAlamat').value.trim() : '',",
    "          catatan: document.getElementById('eoCatatan').value.trim(),",
    "          sumber: eo.sumber,",
    "          statusBayar: eo.statusBayar,",
    "          sudahBayar: eo.sudahBayar,",
    "          ownerToken: isOwnerEdit ? state.ownerToken : '',",
    "          items: items",
    "        };",
    "        if (isOwnerEdit) {",
    "          payload.diskon = Math.max(0, Math.round(Number(document.getElementById('eoDiskon').value) || 0));",
    "        }",
    "        callServer('editPesananWeb', [payload], function (res) {",
    "          btn.disabled = false;",
    "          btn.textContent = 'Simpan Perubahan';",
    "          closeEditOrderModal();",
    "          showToast('Pesanan #' + res.row + ' (' + res.nama + ') diperbarui: ' + fmtRp(res.totalHarga) + '.');",
    "          refreshAllData(true);",
    "        }, function (err) {",
    "          btn.disabled = false;",
    "          btn.textContent = 'Simpan Perubahan';",
    "          errBox.textContent = err.message;",
    "          errBox.classList.remove('hidden');",
    "        });",
    "      });",
    "",
    "      document.getElementById('payForm').addEventListener('submit', function (ev) {",
    "        ev.preventDefault();",
    "        var pm = state.payModal;",
    "        var errBox = document.getElementById('payErr');",
    "        var btn = document.getElementById('btnSavePay');",
    "        errBox.classList.add('hidden');",
    "        var jumlah = Math.max(0, Math.round(Number(document.getElementById('payAmountInput').value) || 0));",
    "        if (pm.mode === 'add' && jumlah <= 0) {",
    "          errBox.textContent = 'Masukkan nominal pembayaran yang lebih dari 0.';",
    "          errBox.classList.remove('hidden');",
    "          return;",
    "        }",
    "        btn.disabled = true;",
    "        btn.textContent = 'Menyimpan...';",
    "        callServer('ubahStatusPesananWeb', [pm.row, 'bayarSebagian', { jumlah: jumlah, metode: pm.metode, mode: pm.mode }], function (res) {",
    "          btn.disabled = false;",
    "          btn.textContent = 'Simpan Pembayaran';",
    "          closePayModal();",
    "          var msg = res.sisaTagihan <= 0",
    "            ? ('Pesanan #' + pm.row + ' sekarang LUNAS (' + res.statusBayar + ')!')",
    "            : ('Tercatat! Sudah bayar ' + fmtRp(res.sudahBayar) + ', sisa ' + fmtRp(res.sisaTagihan) + '.');",
    "          showToast(msg);",
    "          refreshAllData(true);",
    "        }, function (err) {",
    "          btn.disabled = false;",
    "          btn.textContent = 'Simpan Pembayaran';",
    "          errBox.textContent = err.message;",
    "          errBox.classList.remove('hidden');",
    "        });",
    "      });",
    "",
    "      document.getElementById('btnClosePinModal').addEventListener('click', closePinModal);",
    "      document.getElementById('btnCancelPin').addEventListener('click', closePinModal);",
    "      document.getElementById('btnCloseBankModal').addEventListener('click', closeBankModal);",
    "      document.getElementById('btnCancelBank').addEventListener('click', closeBankModal);",
    "      document.getElementById('btnCloseEditOrder').addEventListener('click', closeEditOrderModal);",
    "      document.getElementById('btnCancelEditOrder').addEventListener('click', closeEditOrderModal);",
    "      document.getElementById('btnClosePayModal').addEventListener('click', closePayModal);",
    "      document.getElementById('btnCancelPay').addEventListener('click', closePayModal);",
    "      document.getElementById('btnConfirmCancel').addEventListener('click', closeConfirm);",
    "      document.getElementById('btnConfirmOk').addEventListener('click', function () {",
    "        var cb = state.confirmCallback;",
    "        closeConfirm();",
    "        if (typeof cb === 'function') cb();",
    "      });",
    "",
    "      document.addEventListener('keydown', function (ev) {",
    "        if (ev.key === 'Enter' && ev.target && ev.target.getAttribute && ev.target.getAttribute('data-bahan-biaya') !== null) {",
    "          ev.preventDefault();",
    "          var curIdx = parseInt(ev.target.getAttribute('data-bahan-biaya'), 10);",
    "          if (curIdx === state.bankBahan.length - 1 && state.bankBahan.length < MAX_BAHAN_ITEMS) {",
    "            addBankBahanRow('', '', true);",
    "          } else {",
    "            var nextNm = document.querySelector('[data-bahan-nama=\"' + (curIdx + 1) + '\"]');",
    "            if (nextNm) nextNm.focus();",
    "          }",
    "          return;",
    "        }",
    "        if (ev.key === 'Escape') {",
    "          closeDrawer();",
    "          closePinModal();",
    "          closeBankModal();",
    "          closeEditOrderModal();",
    "          closePayModal();",
    "          closeConfirm();",
    "        }",
    "      });",
    "",
    "      // Boot + Monitor Suara otomatis (aktif secara default, unlock audio pada sentuhan pertama) + Auto Refresh 1 menit",
    "      (function bootVoiceMonitor() {",
    "        var pref = '1';",
    "        try {",
    "          var savedV = localStorage.getItem(VOICE_PREF_KEY);",
    "          if (savedV === '0' || savedV === '1') pref = savedV;",
    "        } catch (e) {}",
    "        state.voice.active = (pref !== '0');",
    "        syncVoiceButtonUi();",
    "        var onFirstGesture = function (ev) {",
    "          if (ev && ev.target && ev.target.closest && ev.target.closest('#btnVoiceToggle')) return;",
    "          unlockAudioOnce();",
    "          document.removeEventListener('pointerdown', onFirstGesture, true);",
    "          document.removeEventListener('keydown', onFirstGesture, true);",
    "        };",
    "        document.addEventListener('pointerdown', onFirstGesture, true);",
    "        document.addEventListener('keydown', onFirstGesture, true);",
    "        startVoicePolling();",
    "      })();",
    "",
    "      refreshAllData(true, false);",
    "      state.autoRefreshTimer = setInterval(function () {",
    "        if (canSafelyAutoRefresh()) refreshAllData(true, true);",
    "      }, AUTO_REFRESH_MS);",
    "      document.addEventListener('visibilitychange', function () {",
    "        if (document.visibilityState === 'visible') {",
    "          pollVoiceOrders();",
    "          if ((Date.now() - state.lastSyncAt) >= AUTO_REFRESH_MS && canSafelyAutoRefresh()) {",
    "            refreshAllData(true, true);",
    "          }",
    "        }",
    "      });",
    "    })();",
    "  </script>",
    "</body>",
    "</html>",
    ""
  ].join('\n');
}
