/**
 * ============================================================================
 * SCToKKu — CODE.GS (Web App Entry Point & API Backend Google Sheets)
 * ============================================================================
 * Bergantung pada konstanta & helper dari Setup.gs:
 * - STOKKU_CONFIG
 * - getOrCreateSpreadsheet_()
 * - setupDatabase()
 * ============================================================================
 */

var SCTOKKU_AUTH_PROPERTY_USER = 'SCTOKKU_ADMIN_USER';
var SCTOKKU_AUTH_PROPERTY_PASSWORD = 'SCTOKKU_ADMIN_PASSWORD';
var SCTOKKU_AUTH_PROPERTY_SECRET = 'SCTOKKU_AUTH_SECRET';
var SCTOKKU_AUTH_TOKEN_TTL_MS = 8 * 60 * 60 * 1000;

/**
 * Jalankan SATU KALI secara manual dari editor Apps Script sebelum deploy.
 * Password baru ditampilkan pada Execution log hanya saat pertama dibuat.
 * Jangan pernah membagikan log atau menyimpan password di source code.
 */
function initializeSecurityCredentials_() {
  var props = PropertiesService.getScriptProperties();
  var existingPassword = props.getProperty(SCTOKKU_AUTH_PROPERTY_PASSWORD);
  if (existingPassword) {
    Logger.log('Keamanan sudah diinisialisasi. Password tidak ditampilkan ulang.');
    return;
  }
  var password = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  var secret = Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid();
  props.setProperties({
    SCTOKKU_ADMIN_USER: 'ctgudang',
    SCTOKKU_ADMIN_PASSWORD: password,
    SCTOKKU_AUTH_SECRET: secret
  }, false);
  Logger.log('ADMIN USERNAME: ctgudang');
  Logger.log('ADMIN PASSWORD BARU (simpan sekarang): ' + password);
}

/** Membuat token Admin bertanda tangan HMAC yang diverifikasi pada setiap API mutasi. */
function createAdminToken_(username) {
  var props = PropertiesService.getScriptProperties();
  var secret = props.getProperty(SCTOKKU_AUTH_PROPERTY_SECRET);
  if (!secret) throw new Error('Keamanan belum diinisialisasi. Jalankan initializeSecurityCredentials_ dari editor Apps Script.');
  var now = Date.now();
  var payload = Utilities.base64EncodeWebSafe(JSON.stringify({
    sub: username,
    iat: now,
    exp: now + SCTOKKU_AUTH_TOKEN_TTL_MS
  }));
  var signature = Utilities.base64EncodeWebSafe(
    Utilities.computeHmacSha256Signature(payload, secret)
  );
  return payload + '.' + signature;
}

/** Memverifikasi tanda tangan, identitas, dan masa berlaku token Admin. */
function verifyAdminToken_(token) {
  try {
    if (typeof token !== 'string' || token.length > 2048) return false;
    var parts = token.split('.');
    if (parts.length !== 2) return false;
    var props = PropertiesService.getScriptProperties();
    var secret = props.getProperty(SCTOKKU_AUTH_PROPERTY_SECRET);
    var expectedUser = props.getProperty(SCTOKKU_AUTH_PROPERTY_USER);
    if (!secret || !expectedUser) return false;
    var expectedSignature = Utilities.base64EncodeWebSafe(
      Utilities.computeHmacSha256Signature(parts[0], secret)
    );
    if (expectedSignature.length !== parts[1].length) return false;
    var diff = 0;
    for (var i = 0; i < expectedSignature.length; i++) {
      diff |= expectedSignature.charCodeAt(i) ^ parts[1].charCodeAt(i);
    }
    if (diff !== 0) return false;
    var payload = JSON.parse(Utilities.newBlob(
      Utilities.base64DecodeWebSafe(parts[0])
    ).getDataAsString('UTF-8'));
    var now = Date.now();
    return payload && payload.sub === expectedUser &&
      typeof payload.iat === 'number' && typeof payload.exp === 'number' &&
      payload.iat <= now + 60000 && payload.exp > now &&
      payload.exp - payload.iat <= SCTOKKU_AUTH_TOKEN_TTL_MS;
  } catch (err) {
    return false;
  }
}

/** Menolak panggilan API Admin yang tidak membawa sesi server-side valid. */
function requireAdminSession_(token) {
  if (!verifyAdminToken_(token)) {
    return { ok: false, error: 'Sesi Admin tidak valid atau sudah kedaluwarsa. Silakan login kembali.' };
  }
  return null;
}

/**
 * Entry point Web App Google Apps Script.
 */
function doGet() {
  var template;
  try {
    template = HtmlService.createTemplateFromFile('index');
  } catch (err) {
    template = HtmlService.createTemplateFromFile('Index');
  }
  return template
    .evaluate()
    .setTitle('SCToKKu — Dashboard Stock Gudang & Pencatatan Barang')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=5, viewport-fit=cover')
    ;
}

/**
 * Helper untuk menyisipkan file HTML parsial jika dibutuhkan di masa depan.
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Verifikasi login Admin (Visitor tidak memerlukan password).
 */
function verifyAdminLogin(username, password) {
  var props = PropertiesService.getScriptProperties();
  var expectedUser = String(props.getProperty(SCTOKKU_AUTH_PROPERTY_USER) || '').trim().toLowerCase();
  var expectedPassword = props.getProperty(SCTOKKU_AUTH_PROPERTY_PASSWORD) || '';
  var u = String(username || '').trim().toLowerCase();
  var p = String(password || '');
  if (!expectedUser || !expectedPassword || !props.getProperty(SCTOKKU_AUTH_PROPERTY_SECRET)) {
    return { ok: false, error: 'Login belum dikonfigurasi. Administrator perlu menjalankan setup keamanan di Apps Script.' };
  }
  if (u === expectedUser && p === expectedPassword) {
    return { ok: true, role: 'admin', username: expectedUser, token: createAdminToken_(expectedUser) };
  }
  return { ok: false, error: 'Username atau password Admin salah.' };
}

// ============================================================================
// UTILITAS INTERNAL PEMBACAAN & PENULISAN SHEET
// ============================================================================

function ensureInitializedSpreadsheet_() {
  var ss = getOrCreateSpreadsheet_();
  var trxSheet = ss.getSheetByName(STOKKU_CONFIG.SHEETS.TRANSAKSI);
  var masterSheet = ss.getSheetByName(STOKKU_CONFIG.SHEETS.MASTER);
  var opnameSheet = ss.getSheetByName(STOKKU_CONFIG.SHEETS.OPNAME_LOG);
  if (!trxSheet || !masterSheet || !opnameSheet) {
    setupDatabase();
    ss = getOrCreateSpreadsheet_();
  } else if (trxSheet.getLastColumn() < 14) {
    trxSheet.getRange(1, 14).setValue('Keterangan')
      .setBackground('#427360')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setFontSize(10)
      .setVerticalAlignment('middle');
    trxSheet.setColumnWidth(14, 240);
  }
  return ss;
}

function formatDateCell_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    var tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  var s = String(val).trim();
  if (s.charAt(0) === "'") s = s.slice(1).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) {
    return s.slice(0, 10);
  }
  return s;
}

function cleanTextCell_(val) {
  if (val === null || val === undefined) return '';
  var s = String(val).trim();
  if (s.charAt(0) === "'") s = s.slice(1).trim();
  return s;
}

function nowIsoTimestamp_() {
  var tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  return Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
}

function readTransactionsFromSheet_(ss) {
  var sheet = ss.getSheetByName(STOKKU_CONFIG.SHEETS.TRANSAKSI);
  if (!sheet || sheet.getLastRow() < 2) return [];

  var lastRow = sheet.getLastRow();
  var readCols = Math.min(Math.max(sheet.getLastColumn(), 13), 14);
  var values = sheet.getRange(2, 1, lastRow - 1, readCols).getValues();
  var list = [];

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var id = cleanTextCell_(row[0]);
    var kode = cleanTextCell_(row[6]).toUpperCase();
    var nama = cleanTextCell_(row[7]);
    if (!id && !kode) continue;

    var qty = Number(row[9]);
    if (!isFinite(qty) || qty < 0) qty = 0;

    var createdVal = Number(row[11]);
    var isSaldoStr = String(row[2] || '').trim().toUpperCase();
    var isSaldo = isSaldoStr === 'TRUE' || isSaldoStr === 'YA' || id.indexOf('TRX-SALDO-') === 0;

    list.push({
      id: id || ('TRX-ROW-' + (i + 2)),
      type: String(row[1] || '').toLowerCase() === 'keluar' ? 'keluar' : 'masuk',
      isSaldoAwal: isSaldo,
      tglInput: formatDateCell_(row[3]),
      noPO: cleanTextCell_(row[4]).toUpperCase(),
      namaVendor: cleanTextCell_(row[5]),
      kodeBarang: kode,
      namaBarang: nama,
      spesifikasi: cleanTextCell_(row[8]),
      qty: qty,
      satuan: cleanTextCell_(row[10]) || 'pcs',
      keterangan: readCols >= 14 ? cleanTextCell_(row[13]) : '',
      createdAt: isFinite(createdVal) && createdVal > 0 ? createdVal : (Date.now() + i)
    });
  }

  return list;
}

function readMasterFromSheet_(ss) {
  var sheet = ss.getSheetByName(STOKKU_CONFIG.SHEETS.MASTER);
  if (!sheet || sheet.getLastRow() < 2) return [];

  var lastRow = sheet.getLastRow();
  var colCount = Math.max(sheet.getLastColumn(), 5);
  var readCols = Math.min(colCount, 6);
  var values = sheet.getRange(2, 1, lastRow - 1, readCols).getValues();
  var list = [];

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var kode = cleanTextCell_(row[0]).toUpperCase();
    var nama = cleanTextCell_(row[1]);
    if (!kode || !nama) continue;

    var rawMin = readCols >= 6 ? row[5] : '';
    var minStock = null;
    if (rawMin !== '' && rawMin !== null && rawMin !== undefined) {
      var parsedMin = Number(rawMin);
      if (isFinite(parsedMin) && parsedMin >= 0) {
        minStock = parsedMin;
      }
    }

    list.push({
      kodeBarang: kode,
      namaBarang: nama,
      spesifikasi: cleanTextCell_(row[2]),
      satuan: cleanTextCell_(row[3]) || 'pcs',
      minStock: minStock
    });
  }

  return list;
}

function readSettingsFromSheet_(ss) {
  var defaultLimit = STOKKU_CONFIG.LOW_STOCK_LIMIT;
  var sheet = ss.getSheetByName(STOKKU_CONFIG.SHEETS.PENGATURAN);
  if (!sheet || sheet.getLastRow() < 2) {
    return { defaultMinStock: defaultLimit };
  }
  var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  for (var i = 0; i < values.length; i++) {
    var key = String(values[i][0] || '').trim().toUpperCase();
    if (key === 'LOW_STOCK_LIMIT') {
      var parsed = Number(values[i][1]);
      if (isFinite(parsed) && parsed >= 0) {
        defaultLimit = parsed;
      }
      break;
    }
  }
  return { defaultMinStock: defaultLimit };
}

function readOpnameLogsFromSheet_(ss) {
  var sheet = ss.getSheetByName(STOKKU_CONFIG.SHEETS.OPNAME_LOG);
  if (!sheet || sheet.getLastRow() < 2) return [];

  var lastRow = sheet.getLastRow();
  var readCols = Math.min(Math.max(sheet.getLastColumn(), 9), 10);
  var values = sheet.getRange(2, 1, lastRow - 1, readCols).getValues();
  var logs = [];

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var id = cleanTextCell_(row[0]);
    if (!id) continue;

    var details = [];
    if (readCols >= 10 && row[9]) {
      try {
        var parsed = JSON.parse(String(row[9]));
        if (Array.isArray(parsed)) details = parsed;
      } catch (e) { /* abaikan */ }
    }

    logs.push({
      id: id,
      tglOpname: formatDateCell_(row[1]),
      waktuSimpan: cleanTextCell_(row[2]),
      pic: cleanTextCell_(row[3]) || 'Admin',
      totalChecked: Number(row[4]) || 0,
      matchCount: Number(row[5]) || 0,
      diffCount: Number(row[6]) || 0,
      statusLabel: cleanTextCell_(row[7]) || 'Selesai Kontrol',
      summary: cleanTextCell_(row[8]),
      details: details
    });
  }

  return logs;
}

function writeOpnameLogsToSheet_(ss, logs) {
  var sheet = ss.getSheetByName(STOKKU_CONFIG.SHEETS.OPNAME_LOG);
  if (!sheet) return;
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 10).clearContent();
  }
  if (!logs || logs.length === 0) return;

  var rows = logs.map(function (lg) {
    return [
      String(lg.id || ''),
      formatDateCell_(lg.tglOpname),
      String(lg.waktuSimpan || ''),
      String(lg.pic || 'Admin'),
      Number(lg.totalChecked) || 0,
      Number(lg.matchCount) || 0,
      Number(lg.diffCount) || 0,
      String(lg.statusLabel || ''),
      String(lg.summary || ''),
      lg.details ? JSON.stringify(lg.details) : '[]'
    ];
  });

  sheet.getRange(2, 1, rows.length, 3).setNumberFormat('@');
  sheet.getRange(2, 5, rows.length, 3).setNumberFormat('#,##0');
  sheet.getRange(2, 1, rows.length, 10).setValues(rows);
}

function writeDefaultMinStockToSheet_(ss, newLimit) {
  var sheet = ss.getSheetByName(STOKKU_CONFIG.SHEETS.PENGATURAN);
  if (!sheet) return;
  var val = Number(newLimit);
  if (!isFinite(val) || val < 0) val = STOKKU_CONFIG.LOW_STOCK_LIMIT;

  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    var keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < keys.length; i++) {
      if (String(keys[i][0] || '').trim().toUpperCase() === 'LOW_STOCK_LIMIT') {
        sheet.getRange(i + 2, 2).setNumberFormat('@').setValue(String(val));
        return;
      }
    }
  }
  sheet.appendRow(['LOW_STOCK_LIMIT', String(val), 'Batas minimum stok default untuk notifikasi']);
}

function writeTransactionsToSheet_(ss, transactions) {
  var sheet = ss.getSheetByName(STOKKU_CONFIG.SHEETS.TRANSAKSI);
  var maxRows = sheet.getMaxRows();
  if (maxRows > 1 && sheet.getLastRow() > 1) {
    var clearCols = Math.max(sheet.getLastColumn(), 14);
    sheet.getRange(2, 1, sheet.getLastRow() - 1, clearCols).clearContent();
  }

  if (!transactions || transactions.length === 0) return;

  var ts = nowIsoTimestamp_();
  var rows = transactions.map(function (t, idx) {
    var created = Number(t.createdAt);
    if (!isFinite(created) || created <= 0) created = Date.now() + idx;
    return [
      String(t.id || ('TRX-' + created + '-' + idx)),
      t.type === 'keluar' ? 'keluar' : 'masuk',
      t.isSaldoAwal ? 'TRUE' : 'FALSE',
      formatDateCell_(t.tglInput),
      String(t.noPO || '').trim().toUpperCase(),
      String(t.namaVendor || '').trim(),
      String(t.kodeBarang || '').trim().toUpperCase(),
      String(t.namaBarang || '').trim(),
      String(t.spesifikasi || '').trim(),
      Number(t.qty) || 0,
      String(t.satuan || 'pcs').trim() || 'pcs',
      created,
      ts,
      String(t.keterangan || '').trim()
    ];
  });

  sheet.getRange(2, 1, rows.length, 1).setNumberFormat('@');
  sheet.getRange(2, 4, rows.length, 2).setNumberFormat('@');
  sheet.getRange(2, 7, rows.length, 1).setNumberFormat('@');
  sheet.getRange(2, 10, rows.length, 1).setNumberFormat('#,##0.##');
  sheet.getRange(2, 1, rows.length, 14).setValues(rows);
}

function writeMasterToSheet_(ss, masterList) {
  var sheet = ss.getSheetByName(STOKKU_CONFIG.SHEETS.MASTER);
  if (sheet.getLastRow() > 1) {
    var clearCols = Math.max(sheet.getLastColumn(), 6);
    sheet.getRange(2, 1, sheet.getLastRow() - 1, clearCols).clearContent();
  }

  if (!masterList || masterList.length === 0) return;

  var ts = nowIsoTimestamp_();
  var rows = masterList.map(function (m) {
    var minVal = '';
    if (m.minStock !== null && m.minStock !== undefined && m.minStock !== '') {
      var parsed = Number(m.minStock);
      if (isFinite(parsed) && parsed >= 0) minVal = parsed;
    }
    return [
      String(m.kodeBarang || '').trim().toUpperCase(),
      String(m.namaBarang || '').trim(),
      String(m.spesifikasi || '').trim(),
      String(m.satuan || 'pcs').trim() || 'pcs',
      ts,
      minVal
    ];
  });

  sheet.getRange(2, 1, rows.length, 1).setNumberFormat('@');
  sheet.getRange(2, 6, rows.length, 1).setNumberFormat('#,##0.##');
  sheet.getRange(2, 1, rows.length, 6).setValues(rows);
}

/**
 * Sinkronisasi sheet Rekap_Stok agar pengguna yang membuka Google Sheets di PC
 * dapat langsung melihat saldo stok terkini beserta warna statusnya.
 */
function syncRekapSheet() {
  var ss = ensureInitializedSpreadsheet_();
  var transactions = readTransactionsFromSheet_(ss);
  var masterList = readMasterFromSheet_(ss);
  var settings = readSettingsFromSheet_(ss);
  var rekapSheet = ss.getSheetByName(STOKKU_CONFIG.SHEETS.REKAP);
  if (!rekapSheet) return;

  var minStockMap = {};
  masterList.forEach(function (m) {
    if (m.minStock !== null && m.minStock !== undefined && isFinite(Number(m.minStock))) {
      minStockMap[String(m.kodeBarang || '').toUpperCase()] = Number(m.minStock);
    }
  });

  if (rekapSheet.getLastRow() > 1) {
    rekapSheet.getRange(2, 1, rekapSheet.getLastRow() - 1, 11).clearContent().setBackground(null).setFontColor(null);
  }

  if (transactions.length === 0) return;

  var sorted = transactions.slice().sort(function (a, b) {
    return (a.createdAt || 0) - (b.createdAt || 0);
  });

  var map = {};
  sorted.forEach(function (trx) {
    var kode = String(trx.kodeBarang || '').trim().toUpperCase();
    if (!kode) return;
    var isOpname = String(trx.id || '').indexOf('TRX-OPNAME-') === 0;

    if (!map[kode]) {
      map[kode] = {
        kodeBarang: kode,
        namaBarang: trx.namaBarang || '-',
        spesifikasi: trx.spesifikasi || '',
        lastVendor: isOpname ? '-' : (trx.namaVendor || '-'),
        lastNoPO: isOpname ? '' : (trx.noPO || ''),
        totalMasuk: 0,
        totalKeluar: 0,
        sisaStok: 0,
        satuan: trx.satuan || 'pcs'
      };
    }

    var item = map[kode];
    var qty = Number(trx.qty) || 0;
    if (trx.type === 'masuk') item.totalMasuk += qty;
    else item.totalKeluar += qty;
    item.sisaStok = Math.round((item.totalMasuk - item.totalKeluar) * 1000) / 1000;

    if (trx.namaBarang) item.namaBarang = trx.namaBarang;
    if (trx.spesifikasi) item.spesifikasi = trx.spesifikasi;
    if (trx.satuan) item.satuan = trx.satuan;
    if (!isOpname) {
      if (trx.namaVendor) item.lastVendor = trx.namaVendor;
      if (trx.noPO) item.lastNoPO = trx.noPO;
    }
  });

  var keys = Object.keys(map).sort();
  if (keys.length === 0) return;

  var rows = [];
  var statusBgs = [];
  var statusColors = [];

  for (var i = 0; i < keys.length; i++) {
    var it = map[keys[i]];
    var itemMin = minStockMap.hasOwnProperty(it.kodeBarang) ? minStockMap[it.kodeBarang] : settings.defaultMinStock;
    var statusLabel = 'Tersedia';
    var bg = '#DCFCE7';
    var fg = '#15803D';

    if (it.sisaStok <= 0) {
      statusLabel = 'Stok Habis';
      bg = '#FFE4E6';
      fg = '#BE123C';
    } else if (itemMin > 0 && it.sisaStok <= itemMin) {
      statusLabel = 'Menipis';
      bg = '#FEF3C7';
      fg = '#B45309';
    }

    rows.push([
      i + 1,
      it.kodeBarang,
      it.namaBarang,
      it.spesifikasi || '-',
      it.lastVendor || '-',
      it.lastNoPO || '-',
      Math.round(it.totalMasuk * 1000) / 1000,
      Math.round(it.totalKeluar * 1000) / 1000,
      it.sisaStok,
      it.satuan,
      statusLabel
    ]);
    statusBgs.push([bg]);
    statusColors.push([fg]);
  }

  rekapSheet.getRange(2, 2, rows.length, 1).setNumberFormat('@');
  rekapSheet.getRange(2, 6, rows.length, 1).setNumberFormat('@');
  rekapSheet.getRange(2, 7, rows.length, 3).setNumberFormat('#,##0.##');
  rekapSheet.getRange(2, 1, rows.length, 11).setValues(rows);

  var statusRange = rekapSheet.getRange(2, 11, rows.length, 1);
  statusRange.setBackgrounds(statusBgs).setFontColors(statusColors).setFontWeight('bold').setHorizontalAlignment('center');
}

function getStockForCodeServer_(transactions, kodeBarang, excludeId) {
  var target = String(kodeBarang || '').trim().toUpperCase();
  var masuk = 0;
  var keluar = 0;
  for (var i = 0; i < transactions.length; i++) {
    var t = transactions[i];
    if (excludeId && t.id === excludeId) continue;
    if (String(t.kodeBarang || '').trim().toUpperCase() === target) {
      var q = Number(t.qty) || 0;
      if (t.type === 'masuk') masuk += q;
      else keluar += q;
    }
  }
  return Math.round((masuk - keluar) * 1000) / 1000;
}

function buildResponsePayload_(ss, extra) {
  var payload = {
    ok: true,
    transactions: readTransactionsFromSheet_(ss),
    masterDatabase: readMasterFromSheet_(ss),
    settings: readSettingsFromSheet_(ss),
    opnameLogs: readOpnameLogsFromSheet_(ss),
    meta: {
      lastSync: nowIsoTimestamp_()
    }
  };
  if (extra) {
    Object.keys(extra).forEach(function (k) {
      payload[k] = extra[k];
    });
  }
  return payload;
}

// ============================================================================
// API ENDPOINTS (DIPANGGIL DARI INDEX.HTML MELALUI google.script.run)
// ============================================================================

/**
 * Mengambil seluruh data transaksi, master barang, pengaturan & log opname.
 */
function getInitialData() {
  var ss = ensureInitializedSpreadsheet_();
  return buildResponsePayload_(ss);
}

/**
 * Menyimpan transaksi baru atau memperbarui transaksi yang sudah ada.
 */
function saveTransaction(payload, authToken) {
  var authError = requireAdminSession_(authToken);
  if (authError) return authError;
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    var ss = ensureInitializedSpreadsheet_();
    var transactions = readTransactionsFromSheet_(ss);
    var masterList = readMasterFromSheet_(ss);

    var editId = payload && payload.editId ? String(payload.editId).trim() : '';
    var type = payload && payload.type === 'keluar' ? 'keluar' : 'masuk';
    var tglInput = formatDateCell_(payload && payload.tglInput);
    var noPO = cleanTextCell_(payload && payload.noPO).toUpperCase();
    var namaVendor = cleanTextCell_(payload && payload.namaVendor);
    var kodeBarang = cleanTextCell_(payload && payload.kodeBarang).toUpperCase();
    var namaBarang = cleanTextCell_(payload && payload.namaBarang);
    var spesifikasi = cleanTextCell_(payload && payload.spesifikasi);
    var qty = Number(payload && payload.qty);
    var satuan = cleanTextCell_(payload && payload.satuan) || 'pcs';
    var keterangan = cleanTextCell_(payload && payload.keterangan);

    if (!tglInput || !namaVendor || !kodeBarang || !namaBarang || !isFinite(qty) || qty <= 0) {
      return { ok: false, error: 'Data transaksi tidak lengkap atau Qty tidak valid.' };
    }

    if (type === 'keluar') {
      var available = getStockForCodeServer_(transactions, kodeBarang, editId || null);
      if (qty > available) {
        return {
          ok: false,
          error: 'Stok tidak mencukupi di server! Sisa stok ' + kodeBarang + ' saat ini hanya ' + available + ' ' + satuan + '.'
        };
      }
    }

    var savedId = editId;
    var isUpdated = false;

    if (editId) {
      for (var i = 0; i < transactions.length; i++) {
        if (transactions[i].id === editId) {
          transactions[i].type = type;
          transactions[i].tglInput = tglInput;
          transactions[i].noPO = noPO;
          transactions[i].namaVendor = namaVendor;
          transactions[i].kodeBarang = kodeBarang;
          transactions[i].namaBarang = namaBarang;
          transactions[i].spesifikasi = spesifikasi;
          transactions[i].qty = qty;
          transactions[i].satuan = satuan;
          transactions[i].keterangan = keterangan;
          isUpdated = true;
          break;
        }
      }
    }

    if (!editId || !isUpdated) {
      var nowMs = Date.now();
      savedId = 'TRX-' + nowMs + '-' + Math.floor(Math.random() * 1000);
      transactions.push({
        id: savedId,
        type: type,
        isSaldoAwal: false,
        tglInput: tglInput,
        noPO: noPO,
        namaVendor: namaVendor,
        kodeBarang: kodeBarang,
        namaBarang: namaBarang,
        spesifikasi: spesifikasi,
        qty: qty,
        satuan: satuan,
        keterangan: keterangan,
        createdAt: nowMs
      });
    }

    var foundMasterIdx = -1;
    for (var m = 0; m < masterList.length; m++) {
      if (String(masterList[m].kodeBarang || '').toUpperCase() === kodeBarang) {
        foundMasterIdx = m;
        break;
      }
    }
    if (foundMasterIdx === -1) {
      masterList.push({
        kodeBarang: kodeBarang,
        namaBarang: namaBarang,
        spesifikasi: spesifikasi,
        satuan: satuan
      });
      writeMasterToSheet_(ss, masterList);
    } else if (spesifikasi && !String(masterList[foundMasterIdx].spesifikasi || '').trim()) {
      masterList[foundMasterIdx].spesifikasi = spesifikasi;
      writeMasterToSheet_(ss, masterList);
    }

    writeTransactionsToSheet_(ss, transactions);
    PropertiesService.getScriptProperties().setProperty(STOKKU_CONFIG.PROP_RESET_FLAG, 'false');
    syncRekapSheet();

    return buildResponsePayload_(ss, { savedId: savedId, isUpdated: isUpdated });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Menghapus satu transaksi berdasarkan ID.
 */
function deleteTransaction(trxId, authToken) {
  var authError = requireAdminSession_(authToken);
  if (authError) return authError;
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    var ss = ensureInitializedSpreadsheet_();
    var targetId = String(trxId || '').trim();
    if (!targetId) return { ok: false, error: 'ID Transaksi kosong.' };

    var transactions = readTransactionsFromSheet_(ss);
    var nextList = transactions.filter(function (t) {
      return t.id !== targetId;
    });

    if (nextList.length === transactions.length) {
      return { ok: false, error: 'Transaksi tidak ditemukan atau sudah dihapus.' };
    }

    writeTransactionsToSheet_(ss, nextList);
    syncRekapSheet();

    return buildResponsePayload_(ss);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Impor batch Master Barang (Kolom A–G) beserta Saldo Awal / Qty (termasuk Qty 0).
 */
function importMasterBatch(items, mode, authToken) {
  var authError = requireAdminSession_(authToken);
  if (authError) return authError;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);

  try {
    if (!Array.isArray(items) || items.length === 0) {
      return { ok: false, error: 'Tidak ada data impor yang dikirim.' };
    }

    var ss = ensureInitializedSpreadsheet_();
    var masterList = mode === 'replace' ? [] : readMasterFromSheet_(ss);
    var transactions = readTransactionsFromSheet_(ss);

    var masterMap = {};
    masterList.forEach(function (m) {
      masterMap[String(m.kodeBarang || '').toUpperCase()] = m;
    });

    var tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    var nowBase = Date.now();
    var syncedStockCount = 0;

    items.forEach(function (item, idx) {
      var kode = cleanTextCell_(item.kodeBarang).toUpperCase();
      var nama = cleanTextCell_(item.namaBarang);
      if (!kode || !nama) return;

      var spec = cleanTextCell_(item.spesifikasi);
      var satuan = cleanTextCell_(item.satuan) || 'pcs';

      var existingMaster = masterMap[kode];
      masterMap[kode] = {
        kodeBarang: kode,
        namaBarang: nama,
        spesifikasi: spec,
        satuan: satuan,
        minStock: item.minStock !== null && item.minStock !== undefined ? item.minStock : (existingMaster ? existingMaster.minStock : null)
      };

      if (item.includeInStock) {
        var qtyVal = Number(item.saldoAwal);
        if (isFinite(qtyVal) && qtyVal >= 0) {
          var initTrxId = 'TRX-SALDO-' + kode;
          var trxPayload = {
            id: initTrxId,
            type: 'masuk',
            isSaldoAwal: true,
            tglInput: today,
            noPO: cleanTextCell_(item.noPO).toUpperCase(),
            namaVendor: cleanTextCell_(item.namaVendor) || 'Saldo Awal Impor',
            kodeBarang: kode,
            namaBarang: nama,
            spesifikasi: spec,
            qty: qtyVal,
            satuan: satuan,
            keterangan: 'Saldo Awal Impor Excel',
            createdAt: nowBase + idx
          };

          var existingIdx = -1;
          for (var i = 0; i < transactions.length; i++) {
            if (transactions[i].id === initTrxId) {
              existingIdx = i;
              break;
            }
          }
          if (existingIdx !== -1) transactions[existingIdx] = trxPayload;
          else transactions.push(trxPayload);

          syncedStockCount += 1;
        }
      }
    });

    var finalMaster = Object.keys(masterMap).sort().map(function (k) {
      return masterMap[k];
    });

    writeMasterToSheet_(ss, finalMaster);
    if (syncedStockCount > 0) {
      writeTransactionsToSheet_(ss, transactions);
    }
    PropertiesService.getScriptProperties().setProperty(STOKKU_CONFIG.PROP_RESET_FLAG, 'false');
    syncRekapSheet();

    return buildResponsePayload_(ss, {
      syncedStockCount: syncedStockCount,
      masterCount: finalMaster.length
    });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Memulihkan database dari Backup JSON atau Excel.
 */
function restoreDatabase(payload, mode, authToken) {
  var authError = requireAdminSession_(authToken);
  if (authError) return authError;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);

  try {
    var ss = ensureInitializedSpreadsheet_();
    var incomingTrx = payload && Array.isArray(payload.transactions) ? payload.transactions : [];
    var incomingMaster = payload && Array.isArray(payload.masterDatabase) ? payload.masterDatabase : [];
    var incomingOpnameLogs = payload && Array.isArray(payload.opnameLogs) ? payload.opnameLogs : null;

    var finalTrx = [];
    var finalMaster = [];

    if (mode === 'merge') {
      var trxMap = {};
      readTransactionsFromSheet_(ss).forEach(function (t) { trxMap[t.id] = t; });
      incomingTrx.forEach(function (t) { if (t && t.id) trxMap[t.id] = t; });
      finalTrx = Object.keys(trxMap).map(function (k) { return trxMap[k]; });

      var mMap = {};
      readMasterFromSheet_(ss).forEach(function (m) {
        mMap[String(m.kodeBarang || '').toUpperCase()] = m;
      });
      incomingMaster.forEach(function (m) {
        var k = String(m.kodeBarang || '').toUpperCase();
        if (k) mMap[k] = m;
      });
      finalMaster = Object.keys(mMap).sort().map(function (k) { return mMap[k]; });
    } else {
      finalTrx = incomingTrx;
      finalMaster = incomingMaster;
    }

    writeTransactionsToSheet_(ss, finalTrx);
    writeMasterToSheet_(ss, finalMaster);
    if (incomingOpnameLogs) {
      if (mode === 'merge') {
        var logMap = {};
        readOpnameLogsFromSheet_(ss).forEach(function (l) { logMap[l.id] = l; });
        incomingOpnameLogs.forEach(function (l) { if (l && l.id) logMap[l.id] = l; });
        var mergedLogs = Object.keys(logMap).map(function (k) { return logMap[k]; });
        writeOpnameLogsToSheet_(ss, mergedLogs);
      } else {
        writeOpnameLogsToSheet_(ss, incomingOpnameLogs);
      }
    }
    PropertiesService.getScriptProperties().setProperty(STOKKU_CONFIG.PROP_RESET_FLAG, 'false');
    syncRekapSheet();

    return buildResponsePayload_(ss);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Mengosongkan sheet Transaksi & Opname_Log (dan Master_Barang jika resetMasterToo === true).
 */
function resetDatabase(resetMasterToo, authToken) {
  var authError = requireAdminSession_(authToken);
  if (authError) return authError;
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    var ss = ensureInitializedSpreadsheet_();
    writeTransactionsToSheet_(ss, []);
    writeOpnameLogsToSheet_(ss, []);
    if (resetMasterToo) {
      writeMasterToSheet_(ss, []);
    }
    PropertiesService.getScriptProperties().setProperty(STOKKU_CONFIG.PROP_RESET_FLAG, 'true');
    syncRekapSheet();

    return buildResponsePayload_(ss);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Menyimpan pengaturan Minimum Stock default & per-barang (tidak mengikat, hanya untuk peringatan/notifikasi).
 */
function saveSettings(payload, authToken) {
  var authError = requireAdminSession_(authToken);
  if (authError) return authError;
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    var ss = ensureInitializedSpreadsheet_();
    if (payload && payload.defaultMinStock !== undefined && payload.defaultMinStock !== null) {
      var defMin = Number(payload.defaultMinStock);
      if (isFinite(defMin) && defMin >= 0) {
        writeDefaultMinStockToSheet_(ss, defMin);
      }
    }

    if (payload && payload.itemMinStocks && typeof payload.itemMinStocks === 'object') {
      var masterList = readMasterFromSheet_(ss);
      var masterMap = {};
      masterList.forEach(function (m) {
        masterMap[String(m.kodeBarang || '').toUpperCase()] = m;
      });

      Object.keys(payload.itemMinStocks).forEach(function (kodeKey) {
        var kode = String(kodeKey || '').trim().toUpperCase();
        if (!kode) return;
        var entry = payload.itemMinStocks[kodeKey];
        var rawVal = entry && typeof entry === 'object' ? entry.minStock : entry;
        var parsed = rawVal === '' || rawVal === null || rawVal === undefined ? null : Number(rawVal);
        var finalMin = parsed !== null && isFinite(parsed) && parsed >= 0 ? parsed : null;

        if (masterMap[kode]) {
          masterMap[kode].minStock = finalMin;
        } else if (entry && typeof entry === 'object' && entry.namaBarang) {
          masterMap[kode] = {
            kodeBarang: kode,
            namaBarang: cleanTextCell_(entry.namaBarang),
            spesifikasi: cleanTextCell_(entry.spesifikasi),
            satuan: cleanTextCell_(entry.satuan) || 'pcs',
            minStock: finalMin
          };
        }
      });

      var updatedMaster = Object.keys(masterMap).sort().map(function (k) { return masterMap[k]; });
      writeMasterToSheet_(ss, updatedMaster);
    }

    syncRekapSheet();
    return buildResponsePayload_(ss);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Menyimpan hasil Stock Opname fisik:
 * - Item yang berselisih membuat transaksi penyesuaian stok di sheet Transaksi.
 * - Baik posisi sama (selisih = 0) maupun ada selisih tetap dicatat ke sheet Opname_Log
 *   sebagai bukti bahwa Stock Opname telah dikontrol.
 */
function saveStockOpnameBatch(items, tglOpname, picLabel, authToken) {
  var authError = requireAdminSession_(authToken);
  if (authError) return authError;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);

  try {
    if (!Array.isArray(items) || items.length === 0) {
      return { ok: false, error: 'Tidak ada data Stock Opname untuk disimpan.' };
    }

    var ss = ensureInitializedSpreadsheet_();
    var transactions = readTransactionsFromSheet_(ss);
    var tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    var today = formatDateCell_(tglOpname) || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    var poCode = 'OPNAME-' + today.replace(/-/g, '');
    var nowBase = Date.now();
    var nowTimeStr = nowIsoTimestamp_();

    var totalChecked = 0;
    var matchCount = 0;
    var diffCount = 0;
    var adjustedCount = 0;
    var logDetails = [];

    items.forEach(function (it, idx) {
      var kode = cleanTextCell_(it.kodeBarang).toUpperCase();
      var nama = cleanTextCell_(it.namaBarang);
      var physical = Number(it.physicalQty);
      if (!kode || !nama || !isFinite(physical) || physical < 0) return;

      var systemQty = getStockForCodeServer_(transactions, kode, null);
      var diff = Math.round((physical - systemQty) * 1000) / 1000;
      var note = cleanTextCell_(it.catatan);
      var satuan = cleanTextCell_(it.satuan) || 'pcs';

      totalChecked += 1;
      if (diff === 0) {
        matchCount += 1;
      } else {
        diffCount += 1;
        var labelInfo = 'Stock Opname (' + (diff > 0 ? '+' : '-') + ' | Fisik: ' + physical + ', Sistem: ' + systemQty + ')';
        transactions.push({
          id: 'TRX-OPNAME-' + nowBase + '-' + idx,
          type: diff > 0 ? 'masuk' : 'keluar',
          isSaldoAwal: false,
          tglInput: today,
          noPO: poCode,
          namaVendor: labelInfo,
          kodeBarang: kode,
          namaBarang: nama,
          spesifikasi: cleanTextCell_(it.spesifikasi),
          qty: Math.abs(diff),
          satuan: satuan,
          keterangan: note || ('Penyesuaian hasil kontrol Stock Opname ' + today),
          createdAt: nowBase + idx
        });
        adjustedCount += 1;
      }

      logDetails.push({
        kodeBarang: kode,
        namaBarang: nama,
        satuan: satuan,
        systemQty: systemQty,
        physicalQty: physical,
        diff: diff,
        catatan: note
      });
    });

    if (totalChecked === 0) {
      return { ok: false, error: 'Tidak ada item valid yang dicek pada Stock Opname.' };
    }

    var opnameLogId = 'OPN-' + nowBase;
    var statusLabel = diffCount === 0 ? 'Sesuai Semua (0 Selisih)' : 'Disesuaikan (' + diffCount + ' Selisih)';
    var summaryText = 'Dicek: ' + totalChecked + ' item • Sesuai: ' + matchCount + ' • Selisih: ' + diffCount;

    var logs = readOpnameLogsFromSheet_(ss);
    logs.push({
      id: opnameLogId,
      tglOpname: today,
      waktuSimpan: nowTimeStr,
      pic: cleanTextCell_(picLabel) || SCTOKKU_ADMIN_USER,
      totalChecked: totalChecked,
      matchCount: matchCount,
      diffCount: diffCount,
      statusLabel: statusLabel,
      summary: summaryText,
      details: logDetails
    });
    writeOpnameLogsToSheet_(ss, logs);

    if (adjustedCount > 0) {
      writeTransactionsToSheet_(ss, transactions);
      PropertiesService.getScriptProperties().setProperty(STOKKU_CONFIG.PROP_RESET_FLAG, 'false');
      syncRekapSheet();
    }

    return buildResponsePayload_(ss, {
      adjustedCount: adjustedCount,
      totalChecked: totalChecked,
      matchCount: matchCount,
      diffCount: diffCount,
      opnameLogId: opnameLogId
    });
  } finally {
    lock.releaseLock();
  }
}
