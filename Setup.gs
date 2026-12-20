/**
 * ============================================================================
 * SCToKKu — SETUP.GS (Inisialisasi & Konfigurasi Database Google Spreadsheet)
 * ============================================================================
 * Cara Penggunaan:
 * 1. Buka Google Apps Script (https://script.google.com) atau dari Google Sheets
 *    (Extensions -> Apps Script).
 * 2. Buat file bernama Setup.gs, Code.gs, dan index.html.
 * 3. Jalankan fungsi `setupDatabase()` sekali dari editor Apps Script untuk
 *    membuat sheet & struktur kolom otomatis (dan menyimpan ID Spreadsheet).
 * 4. (Opsional) Jalankan `seedDemoData()` jika ingin mengisi data contoh awal.
 * ============================================================================
 */

var STOKKU_CONFIG = {
  SPREADSHEET_NAME: 'SCToKKu — Database Gudang',
  PROP_SPREADSHEET_ID: 'STOKKU_SPREADSHEET_ID',
  PROP_RESET_FLAG: 'STOKKU_USER_RESET',
  LOW_STOCK_LIMIT: 5,
  SHEETS: {
    TRANSAKSI: 'Transaksi',
    MASTER: 'Master_Barang',
    REKAP: 'Rekap_Stok',
    PENGATURAN: 'Pengaturan',
    OPNAME_LOG: 'Opname_Log'
  }
};

/**
 * Menu otomatis saat file Google Sheets dibuka di PC.
 */
function onOpen() {
  try {
    var ui = SpreadsheetApp.getUi();
    ui.createMenu('📦 SCToKKu')
      .addItem('1. Setup / Perbaiki Struktur Sheet', 'setupDatabase')
      .addItem('2. Sinkronkan Rekap Stok Sekarang', 'syncRekapSheet')
      .addSeparator()
      .addItem('Isi Data Contoh (Demo)', 'seedDemoData')
      .addItem('Reset Semua Transaksi', 'menuResetTransactionsOnly')
      .addToUi();
  } catch (err) {
    // Abaikan jika dijalankan dari Web App / standalone context tanpa UI Sheet
  }
}

/**
 * Mendapatkan atau membuat Spreadsheet database SCToKKu.
 * Mendukung Bound Script (menempel di Google Sheet) maupun Standalone Web App.
 */
function getOrCreateSpreadsheet_() {
  var props = PropertiesService.getScriptProperties();
  var savedId = props.getProperty(STOKKU_CONFIG.PROP_SPREADSHEET_ID);

  // 1. Cek jika ID sudah tersimpan di ScriptProperties
  if (savedId) {
    try {
      return SpreadsheetApp.openById(savedId);
    } catch (e) {
      // Lanjut cari active spreadsheet atau buat baru jika file lama terhapus
    }
  }

  // 2. Cek jika script menempel langsung pada Google Spreadsheet (Bound Script)
  try {
    var active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) {
      props.setProperty(STOKKU_CONFIG.PROP_SPREADSHEET_ID, active.getId());
      return active;
    }
  } catch (e) {
    // Standalone script
  }

  // 3. Buat Spreadsheet baru secara otomatis
  var created = SpreadsheetApp.create(STOKKU_CONFIG.SPREADSHEET_NAME);
  props.setProperty(STOKKU_CONFIG.PROP_SPREADSHEET_ID, created.getId());
  return created;
}

/**
 * Fungsi utama Setup Database: membuat seluruh sheet, header, formatting,
 * proteksi format teks untuk Kode Barang & No PO agar angka nol di belakang
 * (seperti 3012.080) tidak hilang.
 */
function setupDatabase() {
  var ss = getOrCreateSpreadsheet_();

  // 1. Sheet Transaksi (14 kolom: tambahan kolom Keterangan di N)
  var trxHeaders = [
    'ID Transaksi',
    'Tipe',
    'Saldo Awal?',
    'Tanggal Input',
    'No PO',
    'Nama Vendor',
    'Kode Barang',
    'Nama Barang',
    'Spesifikasi',
    'Qty',
    'Satuan',
    'CreatedAt',
    'UpdatedAt',
    'Keterangan'
  ];
  var trxSheet = ensureSheetWithHeaders_(
    ss,
    STOKKU_CONFIG.SHEETS.TRANSAKSI,
    trxHeaders,
    [170, 95, 95, 115, 130, 190, 125, 220, 210, 85, 95, 135, 135, 240],
    { textCols: [1, 4, 5, 7], numCols: [10], centerCols: [2, 3, 4, 11] }
  );

  // 2. Sheet Master_Barang
  var masterHeaders = [
    'Kode Barang',
    'Nama Barang',
    'Spesifikasi / Deskripsi',
    'Satuan',
    'UpdatedAt',
    'Min Stok'
  ];
  ensureSheetWithHeaders_(
    ss,
    STOKKU_CONFIG.SHEETS.MASTER,
    masterHeaders,
    [135, 250, 260, 110, 150, 100],
    { textCols: [1], numCols: [6], centerCols: [1, 4] }
  );

  // 3. Sheet Rekap_Stok (ringkasan otomatis untuk pantau langsung dari Google Sheets)
  var rekapHeaders = [
    'No',
    'Kode Barang',
    'Nama Barang',
    'Spesifikasi',
    'Vendor Terakhir',
    'No PO Terakhir',
    'Total Masuk',
    'Total Keluar',
    'Sisa Stok',
    'Satuan',
    'Status'
  ];
  ensureSheetWithHeaders_(
    ss,
    STOKKU_CONFIG.SHEETS.REKAP,
    rekapHeaders,
    [55, 130, 230, 220, 190, 130, 110, 110, 110, 95, 115],
    { textCols: [2, 6], numCols: [1, 7, 8, 9], centerCols: [1, 2, 10, 11] }
  );

  // 4. Sheet Pengaturan
  var cfgSheet = ensureSheetWithHeaders_(
    ss,
    STOKKU_CONFIG.SHEETS.PENGATURAN,
    ['Kunci', 'Nilai', 'Keterangan'],
    [180, 220, 340],
    { textCols: [1, 2], numCols: [], centerCols: [] }
  );

  if (cfgSheet.getLastRow() < 2) {
    cfgSheet.getRange(2, 1, 3, 3).setValues([
      ['APP_NAME', 'SCToKKu Gudang', 'Nama aplikasi pada header & laporan'],
      ['LOW_STOCK_LIMIT', String(STOKKU_CONFIG.LOW_STOCK_LIMIT), 'Batas stok menipis (default <= 5 unit)'],
      ['TIMEZONE', Session.getScriptTimeZone() || 'Asia/Jakarta', 'Zona waktu pencatatan tanggal']
    ]);
  }

  // 5. Sheet Opname_Log (bukti kontrol Stock Opname baik saat sama maupun selisih)
  var opnameLogHeaders = [
    'ID Opname',
    'Tanggal Opname',
    'Waktu Simpan',
    'PIC',
    'Total Dicek',
    'Sesuai',
    'Ada Selisih',
    'Status Kontrol',
    'Ringkasan',
    'DetailJSON'
  ];
  ensureSheetWithHeaders_(
    ss,
    STOKKU_CONFIG.SHEETS.OPNAME_LOG,
    opnameLogHeaders,
    [165, 115, 150, 120, 95, 90, 95, 150, 320, 180],
    { textCols: [1, 2, 3], numCols: [5, 6, 7], centerCols: [2, 5, 6, 7, 8] }
  );

  // Hapus Sheet1 bawaan yang kosong jika tidak terpakai
  var defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() === 0) {
    ss.deleteSheet(defaultSheet);
  }

  var props = PropertiesService.getScriptProperties();
  var wasReset = props.getProperty(STOKKU_CONFIG.PROP_RESET_FLAG) === 'true';
  if (!wasReset && trxSheet.getLastRow() <= 1 && ss.getSheetByName(STOKKU_CONFIG.SHEETS.MASTER).getLastRow() <= 1) {
    seedDemoData();
  } else {
    syncRekapSheet();
  }

  Logger.log('Setup SCToKKu selesai. URL Spreadsheet: ' + ss.getUrl());
  return {
    ok: true,
    spreadsheetId: ss.getId(),
    spreadsheetUrl: ss.getUrl()
  };
}

/**
 * Membuat sheet jika belum ada, menata header sage (#427360), freeze row 1,
 * dan memberi format kolom teks/angka.
 */
function ensureSheetWithHeaders_(ss, sheetName, headers, colWidths, formatCfg) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }

  var existingHeader = sheet.getLastRow() >= 1
    ? sheet.getRange(1, 1, 1, headers.length).getValues()[0]
    : [];
  var needsHeader =
    existingHeader.length < headers.length ||
    existingHeader.some(function (h) {
      return String(h || '').trim() === '';
    });

  if (needsHeader) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }

  var headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange
    .setBackground('#427360')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setFontSize(10)
    .setVerticalAlignment('middle')
    .setHorizontalAlignment('left');

  if (formatCfg && Array.isArray(formatCfg.centerCols)) {
    formatCfg.centerCols.forEach(function (colIdx) {
      sheet.getRange(1, colIdx).setHorizontalAlignment('center');
    });
  }
  if (formatCfg && Array.isArray(formatCfg.numCols)) {
    formatCfg.numCols.forEach(function (colIdx) {
      sheet.getRange(1, colIdx).setHorizontalAlignment('right');
    });
  }

  sheet.setFrozenRows(1);
  sheet.setRowHeight(1, 30);

  if (Array.isArray(colWidths)) {
    colWidths.forEach(function (w, idx) {
      sheet.setColumnWidth(idx + 1, w);
    });
  }

  // Format kolom teks (misal Kode Barang "3012.080" agar tidak jadi 3012.08)
  var maxRows = sheet.getMaxRows();
  if (maxRows > 1) {
    if (formatCfg && Array.isArray(formatCfg.textCols)) {
      formatCfg.textCols.forEach(function (colIdx) {
        sheet.getRange(2, colIdx, maxRows - 1, 1).setNumberFormat('@');
      });
    }
    if (formatCfg && Array.isArray(formatCfg.numCols)) {
      formatCfg.numCols.forEach(function (colIdx) {
        sheet.getRange(2, colIdx, maxRows - 1, 1).setNumberFormat('#,##0.##');
      });
    }
  }

  return sheet;
}

/**
 * Mengisi data contoh awal agar aplikasi langsung siap dicoba.
 */
function seedDemoData() {
  var ss = getOrCreateSpreadsheet_();
  var trxSheet = ss.getSheetByName(STOKKU_CONFIG.SHEETS.TRANSAKSI);
  var masterSheet = ss.getSheetByName(STOKKU_CONFIG.SHEETS.MASTER);
  if (!trxSheet || !masterSheet) {
    setupDatabase();
    ss = getOrCreateSpreadsheet_();
    trxSheet = ss.getSheetByName(STOKKU_CONFIG.SHEETS.TRANSAKSI);
    masterSheet = ss.getSheetByName(STOKKU_CONFIG.SHEETS.MASTER);
  }

  var now = Date.now();
  var tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  var isoOffset = function (offsetDays) {
    var d = new Date();
    d.setDate(d.getDate() + offsetDays);
    return Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  };
  var nowIso = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

  var demoMaster = [
    ['3012.080', 'SPIRITUS', '', 'liter(s)', nowIso, 5],
    ['3021.100', 'ELECTRODE, MILD STEEL', '3.20 MM, RD 460, NIKKO', 'kg', nowIso, 10],
    ['3022.002', 'FACE SHIELD, WELDING, HELMET', 'Kedok las', 'buah', nowIso, 5],
    ['3022.005', 'HAND GLOVES, WELDING, LEATHER', 'Sarung tangan kulit las', 'set', nowIso, 5],
    ['3024.002', 'OKSIGEN', '7.00 M3', 'botol', nowIso, 5],
    ['3024.051', 'SLANG BLANDER DOUBLE', 'Selang las twin', 'meter', nowIso, 10]
  ];

  var demoTrx = [
    ['TRX-INIT-1', 'masuk', 'FALSE', isoOffset(-5), 'PO-2026-001', 'PT Teknik Las Nusantara', '3021.100', 'ELECTRODE, MILD STEEL', '3.20 MM, RD 460, NIKKO', 50, 'kg', now - 50000, nowIso, 'Kedatangan stok awal proyek fabrikasi'],
    ['TRX-INIT-2', 'keluar', 'FALSE', isoOffset(-3), 'PO-2026-001', 'PT Teknik Las Nusantara', '3021.100', 'ELECTRODE, MILD STEEL', '3.20 MM, RD 460, NIKKO', 12, 'kg', now - 40000, nowIso, 'Diambil tim las Workshop A'],
    ['TRX-INIT-3', 'masuk', 'FALSE', isoOffset(-4), 'PO-2026-002', 'CV Sumber Gas Industri', '3024.002', 'OKSIGEN', '7.00 M3', 10, 'botol', now - 30000, nowIso, 'Pengisian rutin tabung gas'],
    ['TRX-INIT-4', 'keluar', 'FALSE', isoOffset(-2), 'PO-2026-002', 'CV Sumber Gas Industri', '3024.002', 'OKSIGEN', '7.00 M3', 7, 'botol', now - 20000, nowIso, 'Pemakaian line cutting & las'],
    ['TRX-INIT-5', 'masuk', 'FALSE', isoOffset(-4), 'PO-2026-003', 'PT Safety Mandiri', '3022.002', 'FACE SHIELD, WELDING, HELMET', 'Kedok las', 6, 'buah', now - 15000, nowIso, 'Stok APD baru'],
    ['TRX-INIT-6', 'keluar', 'FALSE', isoOffset(-1), 'PO-2026-003', 'PT Safety Mandiri', '3022.002', 'FACE SHIELD, WELDING, HELMET', 'Kedok las', 6, 'buah', now - 10000, nowIso, 'Dibagikan ke operator las'],
    ['TRX-INIT-7', 'masuk', 'FALSE', isoOffset(-1), 'PO-2026-004', 'PT Kimia Industri Jaya', '3012.080', 'SPIRITUS', '', 20, 'liter(s)', now - 5000, nowIso, 'Masuk gudang kimia']
  ];

  if (masterSheet.getLastRow() > 1) {
    masterSheet.getRange(2, 1, masterSheet.getLastRow() - 1, 6).clearContent();
  }
  masterSheet.getRange(2, 1, demoMaster.length, 5).setNumberFormat('@');
  masterSheet.getRange(2, 6, demoMaster.length, 1).setNumberFormat('#,##0.##');
  masterSheet.getRange(2, 1, demoMaster.length, 6).setValues(demoMaster);

  if (trxSheet.getLastRow() > 1) {
    trxSheet.getRange(2, 1, trxSheet.getLastRow() - 1, 14).clearContent();
  }
  trxSheet.getRange(2, 7, demoTrx.length, 1).setNumberFormat('@');
  trxSheet.getRange(2, 4, demoTrx.length, 2).setNumberFormat('@');
  trxSheet.getRange(2, 1, demoTrx.length, 14).setValues(demoTrx);

  PropertiesService.getScriptProperties().setProperty(STOKKU_CONFIG.PROP_RESET_FLAG, 'false');
  syncRekapSheet();

  return { ok: true, masterCount: demoMaster.length, trxCount: demoTrx.length };
}

/**
 * Menu UI Google Sheets untuk reset transaksi dengan konfirmasi.
 */
function menuResetTransactionsOnly() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.alert(
    'Konfirmasi Reset Transaksi',
    'Kosongkan seluruh baris pada sheet Transaksi? (Master_Barang tetap dipertahankan)',
    ui.ButtonSet.YES_NO
  );
  if (res === ui.Button.YES) {
    resetDatabase(false);
    ui.alert('Selesai', 'Data transaksi telah dikosongkan.', ui.ButtonSet.OK);
  }
}
