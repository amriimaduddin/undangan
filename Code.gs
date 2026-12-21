/**
 * ============================================================================
 * PAWIWAHAN AGENG - ROYAL JAVANESE DIGITAL WEDDING INVITATION
 * Backend Google Apps Script (Code.gs)
 * ============================================================================
 * Fitur Utama:
 * 1. Melayani file index.html melalui Web App dengan dukungan parameter ?to=Nama+Tamu
 * 2. Konfigurasi Viewport Mobile & ALLOWALL XFrameOptions untuk embed iframe/GitHub Pages
 * 3. Integrasi 2 arah ke Google Sheets (otomatis membuat sheet 'RSVP_Ucapan')
 * 4. Concurrency protection menggunakan LockService agar aman saat traffic tinggi
 * 5. Sanitasi input ketat untuk mencegah XSS dan Spreadsheet Formula Injection
 * ============================================================================
 */

// ----------------------------------------------------------------------------
// KONFIGURASI BACKEND (SESUAIKAN DENGAN KEBUTUHAN)
// ----------------------------------------------------------------------------
var CONFIG = {
  // Kosongkan string '' jika script ini terikat (bound) langsung ke Google Spreadsheet.
  // Jika standalone script, masukkan ID Spreadsheet dari URL:
  // https://docs.google.com/spreadsheets/d/[SPREADSHEET_ID]/edit
  SPREADSHEET_ID: '16S4Fd_H_FJkbbH6-QDgA_ybEOJH5o53uq4Lzr6WuG0w',
  SHEET_NAME: 'RSVP_Ucapan',
  PAGE_TITLE: 'Pawiwahan Ageng | Amri & Hardiyanti — Undangan Pernikahan Adat Jawa',
  MAX_WISHES_RETURNED: 200,
  // PIN rahasia untuk mengakses fitur Edit, Hapus, & Reset di /undangan/admin
  ADMIN_PIN: 'keraton2027'
};

/**
 * Helper membuat respons JSON untuk komunikasi API dari GitHub Pages (fetch).
 *
 * @param {Object} data
 * @returns {GoogleAppsScript.Content.TextOutput}
 */
function createJsonOutput_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Entry point HTTP GET untuk Web App Google Apps Script.
 * - Jika ada parameter ?action=getWishes -> kembalikan JSON daftar ucapan untuk GitHub Pages.
 * - Jika dibuka biasa -> kembalikan halaman HTML index.html dengan parameter ?to=Nama+Tamu.
 *
 * @param {Object} e - Event parameter dari request GET
 * @returns {GoogleAppsScript.HTML.HtmlOutput|GoogleAppsScript.Content.TextOutput}
 */
function doGet(e) {
  try {
    var params = (e && e.parameter) ? e.parameter : {};

    // Endpoint API GET untuk membaca daftar RSVP & Ucapan dari GitHub Pages
    if (params.action === 'getWishes') {
      return createJsonOutput_(getWishes());
    }

    var template = HtmlService.createTemplateFromFile('index');

    // Ambil parameter nama tamu (?to=Bapak+Budi+Santoso atau ?nama=... atau ?u=...)
    var rawGuest = params.to || params.nama || params.u || '';
    var cleanedGuest = sanitizeText_(String(rawGuest).replace(/\+/g, ' '), 100);

    template.guestName = cleanedGuest || 'Tamu Undangan';

    var output = template.evaluate()
      .setTitle(CONFIG.PAGE_TITLE)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);

    return output;
  } catch (err) {
    Logger.log('Error pada doGet: ' + err.message);
    return HtmlService.createHtmlOutput(
      '<div style="font-family:sans-serif;padding:24px;background:#1C120C;color:#FAF3E0;text-align:center;">' +
      '<h2>Mohon Maaf, Terjadi Kendala Teknis</h2>' +
      '<p>Silakan muat ulang halaman beberapa saat lagi.</p>' +
      '</div>'
    ).setTitle('Undangan Pernikahan');
  }
}

/**
 * Entry point HTTP POST untuk menerima pengiriman RSVP serta aksi Admin (Edit/Hapus/Reset)
 * secara lintas-domain dari GitHub Pages (https://amriimaduddin.github.io/undangan/).
 *
 * @param {Object} e
 * @returns {GoogleAppsScript.Content.TextOutput}
 */
function doPost(e) {
  try {
    var rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var body = JSON.parse(rawBody);
    var action = body && body.action ? String(body.action) : 'submit';

    if (action === 'submit') {
      return createJsonOutput_(submitRSVP(body));
    }
    if (action === 'verifyAdmin') {
      return createJsonOutput_(verifyAdminAccess(body.adminPin));
    }
    if (action === 'edit') {
      return createJsonOutput_(adminEditRSVP(body));
    }
    if (action === 'delete') {
      return createJsonOutput_(adminDeleteRSVP(body));
    }
    if (action === 'reset') {
      return createJsonOutput_(adminResetRSVP(body));
    }

    return createJsonOutput_({
      success: false,
      message: 'Aksi tidak dikenali.'
    });
  } catch (err) {
    Logger.log('Error pada doPost: ' + err.message);
    return createJsonOutput_({
      success: false,
      message: 'Terjadi kesalahan saat memproses permintaan: ' + err.message
    });
  }
}

/**
 * Mendapatkan atau membuat otomatis sheet 'RSVP_Ucapan' beserta header kolomnya.
 *
 * @returns {GoogleAppsScript.Spreadsheet.Sheet} Objek Sheet aktif
 */
function getOrCreateRsvpSheet_() {
  var ss;

  if (CONFIG.SPREADSHEET_ID && CONFIG.SPREADSHEET_ID.trim() !== '') {
    ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID.trim());
  } else {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  }

  if (!ss) {
    throw new Error(
      'Spreadsheet tidak ditemukan. Pastikan script terikat ke Spreadsheet atau isi CONFIG.SPREADSHEET_ID.'
    );
  }

  var sheet = ss.getSheetByName(CONFIG.SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_NAME);
    var headers = ['Timestamp', 'Nama', 'Jumlah_Tamu', 'Kehadiran', 'Ucapan', 'ID'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

    // Styling header agar rapi dan mudah dibaca di Google Sheets
    var headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#1C120C');
    headerRange.setFontColor('#F5E29A');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 170);
    sheet.setColumnWidth(2, 200);
    sheet.setColumnWidth(3, 110);
    sheet.setColumnWidth(4, 140);
    sheet.setColumnWidth(5, 420);
    sheet.setColumnWidth(6, 160);
  } else if (!sheet.getRange(1, 6).getValue()) {
    // Otomatis tambahkan header kolom ID jika sheet lama baru memiliki 5 kolom
    sheet.getRange(1, 6).setValue('ID').setFontWeight('bold').setBackground('#1C120C').setFontColor('#F5E29A');
  }

  return sheet;
}

/**
 * Validasi PIN Admin untuk seluruh operasi Edit, Hapus, dan Reset.
 *
 * @param {string} pin
 * @returns {boolean}
 */
function isValidAdminPin_(pin) {
  return String(pin || '').trim() === String(CONFIG.ADMIN_PIN || '').trim();
}

/**
 * Verifikasi login PIN Admin dari frontend.
 *
 * @param {string} pin
 * @returns {Object}
 */
function verifyAdminAccess(pin) {
  if (!isValidAdminPin_(pin)) {
    return {
      success: false,
      message: 'PIN Admin salah. Akses ditolak.'
    };
  }
  var latest = getWishes();
  return {
    success: true,
    message: 'Akses Admin terverifikasi.',
    wishes: latest.wishes,
    stats: latest.stats
  };
}

/**
 * Menyimpan data RSVP & Ucapan tamu ke Google Sheets dengan LockService.
 * Dipanggil dari frontend melalui google.script.run.submitRSVP(payload) atau API POST.
 *
 * @param {Object} payload - { nama, jumlahTamu, kehadiran, ucapan }
 * @returns {Object} Status penyimpanan beserta item baru dan daftar ucapan terbaru
 */
function submitRSVP(payload) {
  var lock = LockService.getScriptLock();

  try {
    // Tunggu antrean penulisan maksimal 15 detik jika banyak tamu submit bersamaan
    var hasLock = lock.tryLock(15000);
    if (!hasLock) {
      return {
        success: false,
        message: 'Server sedang sibuk menerima banyak ucapan. Silakan coba beberapa detik lagi.'
      };
    }

    if (!payload || typeof payload !== 'object') {
      return {
        success: false,
        message: 'Data konfirmasi tidak valid.'
      };
    }

    // Validasi & sanitasi input
    var nama = sanitizeText_(payload.nama, 80);
    var ucapan = sanitizeText_(payload.ucapan, 600);
    var jumlahNum = parseInt(payload.jumlahTamu, 10);
    if (isNaN(jumlahNum) || jumlahNum < 1) jumlahNum = 1;
    if (jumlahNum > 5) jumlahNum = 5;

    var allowedStatuses = ['Hadir', 'Tidak Hadir', 'Masih Ragu'];
    var rawStatus = sanitizeText_(payload.kehadiran, 30);
    var kehadiran = allowedStatuses.indexOf(rawStatus) !== -1 ? rawStatus : 'Hadir';

    if (!nama || nama.length < 2) {
      return {
        success: false,
        message: 'Mohon tuliskan nama lengkap Anda (minimal 2 karakter).'
      };
    }

    if (!ucapan || ucapan.length < 3) {
      return {
        success: false,
        message: 'Mohon tuliskan ucapan atau doa restu Anda.'
      };
    }

    var sheet = getOrCreateRsvpSheet_();
    var now = new Date();
    var isoTimestamp = now.toISOString();
    var entryId = 'w_' + now.getTime() + '_' + Math.floor(1000 + Math.random() * 9000);

    // Cegah formula injection sebelum menulis ke sel Google Sheets
    var safeNamaCell = preventFormulaInjection_(nama);
    var safeUcapanCell = preventFormulaInjection_(ucapan);

    sheet.appendRow([
      isoTimestamp,
      safeNamaCell,
      jumlahNum,
      kehadiran,
      safeUcapanCell,
      entryId
    ]);

    SpreadsheetApp.flush();

    var newEntry = {
      id: entryId,
      timestamp: isoTimestamp,
      nama: nama,
      jumlahTamu: jumlahNum,
      kehadiran: kehadiran,
      ucapan: ucapan
    };

    var latestResult = readWishesFromSheet_(sheet);

    return {
      success: true,
      message: 'Matur nuwun! Konfirmasi kehadiran dan doa restu Anda telah tersimpan.',
      entry: newEntry,
      wishes: latestResult.wishes,
      stats: latestResult.stats
    };
  } catch (err) {
    Logger.log('Error pada submitRSVP: ' + err.message);
    return {
      success: false,
      message: 'Gagal menyimpan data: ' + err.message
    };
  } finally {
    try {
      lock.releaseLock();
    } catch (e) {
      // Abaikan jika lock sudah dilepas
    }
  }
}

/**
 * KHUSUS ADMIN: Mengedit 1 baris RSVP & Ucapan berdasarkan ID.
 *
 * @param {Object} payload - { adminPin, id, nama, jumlahTamu, kehadiran, ucapan }
 * @returns {Object}
 */
function adminEditRSVP(payload) {
  var lock = LockService.getScriptLock();
  try {
    if (!payload || !isValidAdminPin_(payload.adminPin)) {
      return { success: false, message: 'Akses ditolak. PIN Admin tidak valid.' };
    }
    if (!lock.tryLock(15000)) {
      return { success: false, message: 'Server sibuk, coba beberapa detik lagi.' };
    }

    var targetId = String(payload.id || '').trim();
    if (!targetId) {
      return { success: false, message: 'ID ucapan tidak ditemukan.' };
    }

    var nama = sanitizeText_(payload.nama, 80);
    var ucapan = sanitizeText_(payload.ucapan, 600);
    var jumlahNum = parseInt(payload.jumlahTamu, 10);
    if (isNaN(jumlahNum) || jumlahNum < 1) jumlahNum = 1;
    if (jumlahNum > 5) jumlahNum = 5;

    var allowedStatuses = ['Hadir', 'Tidak Hadir', 'Masih Ragu'];
    var rawStatus = sanitizeText_(payload.kehadiran, 30);
    var kehadiran = allowedStatuses.indexOf(rawStatus) !== -1 ? rawStatus : 'Hadir';

    if (!nama || nama.length < 2 || !ucapan || ucapan.length < 2) {
      return { success: false, message: 'Nama dan ucapan wajib diisi dengan benar.' };
    }

    var sheet = getOrCreateRsvpSheet_();
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return { success: false, message: 'Data tidak ditemukan di spreadsheet.' };
    }

    var ids = sheet.getRange(2, 6, lastRow - 1, 1).getValues();
    var matchedRowIndex = -1;
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0] || '').trim() === targetId) {
        matchedRowIndex = i + 2;
        break;
      }
    }

    if (matchedRowIndex === -1) {
      return { success: false, message: 'Ucapan dengan ID tersebut tidak ditemukan.' };
    }

    sheet.getRange(matchedRowIndex, 2, 1, 4).setValues([[
      preventFormulaInjection_(nama),
      jumlahNum,
      kehadiran,
      preventFormulaInjection_(ucapan)
    ]]);
    SpreadsheetApp.flush();

    var latest = readWishesFromSheet_(sheet);
    return {
      success: true,
      message: 'Data ucapan berhasil diperbarui.',
      wishes: latest.wishes,
      stats: latest.stats
    };
  } catch (err) {
    Logger.log('Error pada adminEditRSVP: ' + err.message);
    return { success: false, message: 'Gagal memperbarui data: ' + err.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * KHUSUS ADMIN: Menghapus 1 baris RSVP & Ucapan berdasarkan ID.
 *
 * @param {Object} payload - { adminPin, id }
 * @returns {Object}
 */
function adminDeleteRSVP(payload) {
  var lock = LockService.getScriptLock();
  try {
    if (!payload || !isValidAdminPin_(payload.adminPin)) {
      return { success: false, message: 'Akses ditolak. PIN Admin tidak valid.' };
    }
    if (!lock.tryLock(15000)) {
      return { success: false, message: 'Server sibuk, coba beberapa detik lagi.' };
    }

    var targetId = String(payload.id || '').trim();
    if (!targetId) {
      return { success: false, message: 'ID ucapan tidak ditemukan.' };
    }

    var sheet = getOrCreateRsvpSheet_();
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return { success: false, message: 'Daftar ucapan sudah kosong.' };
    }

    var ids = sheet.getRange(2, 6, lastRow - 1, 1).getValues();
    var matchedRowIndex = -1;
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0] || '').trim() === targetId) {
        matchedRowIndex = i + 2;
        break;
      }
    }

    if (matchedRowIndex === -1) {
      return { success: false, message: 'Data yang ingin dihapus tidak ditemukan.' };
    }

    sheet.deleteRow(matchedRowIndex);
    SpreadsheetApp.flush();

    var latest = readWishesFromSheet_(sheet);
    return {
      success: true,
      message: 'Ucapan berhasil dihapus.',
      wishes: latest.wishes,
      stats: latest.stats
    };
  } catch (err) {
    Logger.log('Error pada adminDeleteRSVP: ' + err.message);
    return { success: false, message: 'Gagal menghapus data: ' + err.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * KHUSUS ADMIN: Mereset (menghapus semua baris data) di sheet RSVP_Ucapan sambil mempertahankan header.
 *
 * @param {Object} payload - { adminPin }
 * @returns {Object}
 */
function adminResetRSVP(payload) {
  var lock = LockService.getScriptLock();
  try {
    if (!payload || !isValidAdminPin_(payload.adminPin)) {
      return { success: false, message: 'Akses ditolak. PIN Admin tidak valid.' };
    }
    if (!lock.tryLock(15000)) {
      return { success: false, message: 'Server sibuk, coba beberapa detik lagi.' };
    }

    var sheet = getOrCreateRsvpSheet_();
    var lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.deleteRows(2, lastRow - 1);
      SpreadsheetApp.flush();
    }

    return {
      success: true,
      message: 'Seluruh data ucapan & RSVP berhasil direset bersih.',
      wishes: [],
      stats: { hadir: 0, tidakHadir: 0, ragu: 0, totalTamu: 0 }
    };
  } catch (err) {
    Logger.log('Error pada adminResetRSVP: ' + err.message);
    return { success: false, message: 'Gagal mereset data: ' + err.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * Mengambil seluruh daftar ucapan dan ringkasan kehadiran dari Google Sheets.
 * Dipanggil dari frontend melalui google.script.run.getWishes() atau GET ?action=getWishes.
 *
 * @returns {Object} Daftar ucapan terbaru dan statistik kehadiran
 */
function getWishes() {
  try {
    var sheet = getOrCreateRsvpSheet_();
    var result = readWishesFromSheet_(sheet);

    return {
      success: true,
      wishes: result.wishes,
      stats: result.stats
    };
  } catch (err) {
    Logger.log('Error pada getWishes: ' + err.message);
    return {
      success: false,
      message: 'Gagal memuat daftar ucapan.',
      wishes: [],
      stats: { hadir: 0, tidakHadir: 0, ragu: 0, totalTamu: 0 }
    };
  }
}

/**
 * Helper internal membaca baris sheet RSVP_Ucapan dan menghitung statistik.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @returns {Object} { wishes: Array, stats: Object }
 */
function readWishesFromSheet_(sheet) {
  var lastRow = sheet.getLastRow();
  var stats = {
    hadir: 0,
    tidakHadir: 0,
    ragu: 0,
    totalTamu: 0
  };

  if (lastRow <= 1) {
    return { wishes: [], stats: stats };
  }

  var values = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  var wishes = [];

  for (var i = values.length - 1; i >= 0; i--) {
    var row = values[i];
    var rawTime = row[0];
    var rawName = row[1];
    var rawCount = parseInt(row[2], 10) || 1;
    var rawStatus = String(row[3] || 'Hadir').trim();
    var rawWish = row[4];
    var rawId = String(row[5] || '').trim();

    if (!rawName && !rawWish) {
      continue;
    }

    // Jika baris lama belum punya ID, buatkan ID otomatis dan simpan ke kolom F
    if (!rawId) {
      rawId = 'w_legacy_' + (i + 2) + '_' + new Date().getTime();
      try {
        sheet.getRange(i + 2, 6).setValue(rawId);
      } catch (e) {}
    }

    if (rawStatus === 'Hadir') {
      stats.hadir += 1;
      stats.totalTamu += rawCount;
    } else if (rawStatus === 'Tidak Hadir') {
      stats.tidakHadir += 1;
    } else {
      stats.ragu += 1;
    }

    if (wishes.length < CONFIG.MAX_WISHES_RETURNED) {
      var timestampIso = '';
      if (rawTime instanceof Date) {
        timestampIso = rawTime.toISOString();
      } else {
        timestampIso = String(rawTime || new Date().toISOString());
      }

      wishes.push({
        id: rawId,
        timestamp: timestampIso,
        nama: sanitizeText_(String(rawName || '').replace(/^'/, ''), 80),
        jumlahTamu: rawCount,
        kehadiran: rawStatus,
        ucapan: sanitizeText_(String(rawWish || '').replace(/^'/, ''), 600)
      });
    }
  }

  return { wishes: wishes, stats: stats };
}

/**
 * Membersihkan teks dari tag HTML/script berbahaya (anti-XSS) dan membatasi panjang.
 *
 * @param {string} input
 * @param {number} maxLength
 * @returns {string}
 */
function sanitizeText_(input, maxLength) {
  if (input === null || input === undefined) return '';
  var str = String(input)
    .replace(/<[^>]*>/g, '')
    .replace(/javascript:/gi, '')
    .replace(/on\w+\s*=/gi, '')
    .replace(/\s+/g, ' ')
    .trim();

  if (maxLength && str.length > maxLength) {
    str = str.substring(0, maxLength).trim();
  }
  return str;
}

/**
 * Mencegah CSV / Spreadsheet Formula Injection saat menulis ke sel.
 *
 * @param {string} value
 * @returns {string}
 */
function preventFormulaInjection_(value) {
  if (!value) return '';
  var str = String(value);
  if (/^[=+\-@\t\r]/.test(str)) {
    return "'" + str;
  }
  return str;
}
