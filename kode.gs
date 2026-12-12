const DEFAULT_SPREADSHEET_ID = '1mvVxqqXnYlWMSS1axn8060HEDIHPcGL7t7cdfPwpeH0';
const DEFAULT_DATA_SHEET = 'datacacti';
const DEFAULT_LOG_SHEET = 'logcacti';
const ALLOWED_SHEETS = [DEFAULT_DATA_SHEET, DEFAULT_LOG_SHEET];

/**
 * Mengambil seluruh baris data beserta header kolom dari tab sheet tertentu.
 * Baris yang seluruh selnya kosong akan difilter keluar.
 *
 * @param {string} spreadsheetId ID Google Spreadsheet.
 * @param {string} sheetName Nama tab sheet (`datacacti` atau `logcacti`).
 * @return {{headers: string[], rows: string[][]}} Objek berisi header dan baris data.
 */
function getSheetPayload(spreadsheetId, sheetName) {
  const ss = SpreadsheetApp.openById(spreadsheetId);
  const sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    throw new Error('Sheet tab tidak ditemukan: ' + sheetName);
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();

  if (lastRow < 1 || lastCol < 1) {
    return { headers: [], rows: [] };
  }

  const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function (h) {
    return String(h).trim();
  });

  if (lastRow <= 1) {
    return { headers: headers, rows: [] };
  }

  const values = sheet.getRange(2, 1, lastRow - 1, lastCol).getDisplayValues();
  const rows = values.filter(function (row) {
    return row.some(function (cell) {
      return String(cell).trim() !== '';
    });
  });

  return {
    headers: headers,
    rows: rows
  };
}

/**
 * Mengambil seluruh baris data (mengabaikan baris header pertama) dari tab sheet tertentu.
 * Dipertahankan untuk kompatibilitas pemanggil yang hanya membutuhkan array `rows`.
 *
 * @param {string} spreadsheetId ID Google Spreadsheet.
 * @param {string} sheetName Nama tab sheet (`datacacti` atau `logcacti`).
 * @return {string[][]} Array dua dimensi berisi nilai tampilan tiap baris.
 */
function getSheetDataRows(spreadsheetId, sheetName) {
  return getSheetPayload(spreadsheetId, sheetName).rows;
}

/**
 * Mengambil payload gabungan dari tab `datacacti` dan `logcacti` untuk dashboard HTML `index.html`.
 *
 * @param {string} [overrideSpreadsheetId] Opsional ID spreadsheet kustom.
 * @return {Object} Objek status beserta headers dan rows untuk `datacacti` dan `logcacti`.
 */
function getDashboardPayload(overrideSpreadsheetId) {
  try {
    const spreadsheetId = sanitizeString(overrideSpreadsheetId) || DEFAULT_SPREADSHEET_ID;
    const dataPayload = getSheetPayload(spreadsheetId, DEFAULT_DATA_SHEET);
    const logPayload = getSheetPayload(spreadsheetId, DEFAULT_LOG_SHEET);

    return {
      ok: true,
      spreadsheetId: spreadsheetId,
      datacactiCount: dataPayload.rows.length,
      logcactiCount: logPayload.rows.length,
      dataHeaders: dataPayload.headers,
      logHeaders: logPayload.headers,
      dataRows: dataPayload.rows,
      logRows: logPayload.rows,
      timestamp: new Date().toISOString()
    };
  } catch (err) {
    return {
      ok: false,
      error: err && err.message ? err.message : String(err),
      datacactiCount: 0,
      logcactiCount: 0,
      dataHeaders: [],
      logHeaders: [],
      dataRows: [],
      logRows: [],
      timestamp: new Date().toISOString()
    };
  }
}

/**
 * Menangani request HTTP GET ke Google Apps Script Web App.
 * - Dengan parameter `?sheet=datacacti` atau `?sheet=logcacti`: mengembalikan JSON baris + header.
 * - Tanpa parameter `sheet`: merender halaman HTML `index` jika ada, atau mengembalikan payload JSON
 *   dari kedua tab `datacacti` dan `logcacti`.
 *
 * @param {GoogleAppsScript.Events.DoGet} e Event parameter dari request GET.
 * @return {GoogleAppsScript.Content.TextOutput | GoogleAppsScript.HTML.HtmlOutput}
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const spreadsheetId = sanitizeString(params.spreadsheetId) || DEFAULT_SPREADSHEET_ID;
    const sheetName = sanitizeString(params.sheet).toLowerCase();

    if (sheetName) {
      validateAllowedSheet(sheetName);
      const sheetPayload = getSheetPayload(spreadsheetId, sheetName);

      return jsonResponse({
        ok: true,
        sheet: sheetName,
        count: sheetPayload.rows.length,
        headers: sheetPayload.headers,
        rows: sheetPayload.rows,
        timestamp: new Date().toISOString()
      });
    }

    // Jika tidak ada parameter ?sheet=, coba tampilkan template/halaman HTML 'index' (fallback ke 'Index')
    try {
      return HtmlService.createTemplateFromFile('index')
        .evaluate()
        .setTitle('Monitoring MBTS IFORTE - 132 Site')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
        .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
    } catch (htmlErr) {
      try {
        return HtmlService.createHtmlOutputFromFile('Index')
          .setTitle('Cacti Tower NOC - Monitoring')
          .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
      } catch (altHtmlErr) {
        const dashboardData = getDashboardPayload(spreadsheetId);
        return jsonResponse({
          ok: true,
          message: 'Gunakan parameter ?sheet=datacacti atau ?sheet=logcacti',
          datacactiCount: dashboardData.datacactiCount,
          logcactiCount: dashboardData.logcactiCount,
          dataHeaders: dashboardData.dataHeaders,
          logHeaders: dashboardData.logHeaders,
          dataRows: dashboardData.dataRows,
          logRows: dashboardData.logRows,
          timestamp: dashboardData.timestamp
        });
      }
    }
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: err && err.message ? err.message : String(err),
      timestamp: new Date().toISOString()
    });
  }
}

/**
 * Menangani request HTTP POST untuk menambahkan baris baru ke `datacacti` atau `logcacti`.
 * Payload JSON yang diharapkan:
 * {
 *   "sheet": "logcacti", // opsional, default ke "logcacti"
 *   "row": ["2026-12-11 14:41:00", "Tower A", "UP", "..."],
 *   "spreadsheetId": "..." // opsional
 * }
 *
 * @param {GoogleAppsScript.Events.DoPost} e Event parameter dari request POST.
 * @return {GoogleAppsScript.Content.TextOutput}
 */
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('Body request POST kosong atau tidak valid.');
    }

    let payload;
    try {
      payload = JSON.parse(e.postData.contents);
    } catch (parseErr) {
      throw new Error('Format JSON pada body POST tidak valid.');
    }

    const spreadsheetId = sanitizeString(payload.spreadsheetId) || DEFAULT_SPREADSHEET_ID;
    const targetSheet = sanitizeString(payload.sheet).toLowerCase() || DEFAULT_LOG_SHEET;
    validateAllowedSheet(targetSheet);

    if (!Array.isArray(payload.row) || payload.row.length === 0) {
      throw new Error('Properti "row" harus berupa array non-kosong.');
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const sheet = ss.getSheetByName(targetSheet);
    if (!sheet) {
      throw new Error('Sheet tab tidak ditemukan: ' + targetSheet);
    }

    sheet.appendRow(payload.row);

    return jsonResponse({
      ok: true,
      message: 'Baris berhasil ditambahkan ke ' + targetSheet,
      sheet: targetSheet,
      appendedRow: payload.row,
      timestamp: new Date().toISOString()
    });
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: err && err.message ? err.message : String(err),
      timestamp: new Date().toISOString()
    });
  }
}

/**
 * Memastikan nama sheet berada dalam daftar tab yang diizinkan.
 *
 * @param {string} sheetName Nama sheet yang diminta.
 */
function validateAllowedSheet(sheetName) {
  if (ALLOWED_SHEETS.indexOf(sheetName) === -1) {
    throw new Error(
      'Sheet tidak diizinkan: "' + sheetName + '". Gunakan: ' + ALLOWED_SHEETS.join(', ')
    );
  }
}

/**
 * Membersihkan nilai string dari spasi berlebih secara aman.
 *
 * @param {*} value Nilai input mentah.
 * @return {string}
 */
function sanitizeString(value) {
  if (value === null || value === undefined) {
    return '';
  }
  return String(value).trim();
}

/**
 * Membungkus payload objek menjadi respons JSON standar Apps Script.
 *
 * @param {Object} payload Objek data yang akan diserialisasi.
 * @return {GoogleAppsScript.Content.TextOutput}
 */
function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}