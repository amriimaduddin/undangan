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
  SPREADSHEET_ID: '',
  SHEET_NAME: 'RSVP_Ucapan',
  PAGE_TITLE: 'Pawiwahan Ageng | Aditya & Yasmine — Undangan Pernikahan Adat Jawa',
  MAX_WISHES_RETURNED: 100
};

/**
 * Entry point HTTP GET untuk Web App Google Apps Script.
 * Membaca parameter URL ?to=Nama+Tamu dan meneruskannya ke template index.html.
 *
 * @param {Object} e - Event parameter dari request GET
 * @returns {GoogleAppsScript.HTML.HtmlOutput} Halaman HTML siap tampil
 */
function doGet(e) {
  try {
    var template = HtmlService.createTemplateFromFile('index');

    // Ambil parameter nama tamu (?to=Bapak+Budi+Santoso atau ?nama=... atau ?u=...)
    var params = (e && e.parameter) ? e.parameter : {};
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
    var headers = ['Timestamp', 'Nama', 'Jumlah_Tamu', 'Kehadiran', 'Ucapan'];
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
  }

  return sheet;
}

/**
 * Menyimpan data RSVP & Ucapan tamu ke Google Sheets dengan LockService.
 * Dipanggil dari frontend melalui google.script.run.submitRSVP(payload).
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

    // Cegah formula injection sebelum menulis ke sel Google Sheets
    var safeNamaCell = preventFormulaInjection_(nama);
    var safeUcapanCell = preventFormulaInjection_(ucapan);

    sheet.appendRow([
      isoTimestamp,
      safeNamaCell,
      jumlahNum,
      kehadiran,
      safeUcapanCell
    ]);

    SpreadsheetApp.flush();

    var newEntry = {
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
 * Mengambil seluruh daftar ucapan dan ringkasan kehadiran dari Google Sheets.
 * Dipanggil dari frontend melalui google.script.run.getWishes().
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

  var values = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
  var wishes = [];

  for (var i = values.length - 1; i >= 0; i--) {
    var row = values[i];
    var rawTime = row[0];
    var rawName = row[1];
    var rawCount = parseInt(row[2], 10) || 1;
    var rawStatus = String(row[3] || 'Hadir').trim();
    var rawWish = row[4];

    if (!rawName && !rawWish) {
      continue;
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
