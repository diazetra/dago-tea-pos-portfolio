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
