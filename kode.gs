const DEFAULT_SPREADSHEET_ID = '1mvVxqqXnYlWMSS1axn8060HEDIHPcGL7t7cdfPwpeH0';
const DEFAULT_DATA_SHEET = 'datacacti';
const DEFAULT_LOG_SHEET = 'logcacti';
const ALLOWED_SHEETS = [DEFAULT_DATA_SHEET, DEFAULT_LOG_SHEET];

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

function getSheetDataRows(spreadsheetId, sheetName) {
  return getSheetPayload(spreadsheetId, sheetName).rows;
}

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
 * Menangani request HTTP GET.
 * - ?action=dashboard  -> Mengembalikan JSON gabungan datacacti + logcacti (untuk Localhost / Mobile App)
 * - ?sheet=datacacti   -> Mengembalikan JSON sheet tertentu
 * - Tanpa parameter    -> Menampilkan halaman HTML index.html
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const spreadsheetId = sanitizeString(params.spreadsheetId) || DEFAULT_SPREADSHEET_ID;
    const sheetName = sanitizeString(params.sheet).toLowerCase();
    const action = sanitizeString(params.action).toLowerCase();

    if (action === 'dashboard' || action === 'json') {
      return jsonResponse(getDashboardPayload(spreadsheetId));
    }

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
        return jsonResponse(getDashboardPayload(spreadsheetId));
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

function validateAllowedSheet(sheetName) {
  if (ALLOWED_SHEETS.indexOf(sheetName) === -1) {
    throw new Error(
      'Sheet tidak diizinkan: "' + sheetName + '". Gunakan: ' + ALLOWED_SHEETS.join(', ')
    );
  }
}

function sanitizeString(value) {
  if (value === null || value === undefined) {
    return '';
  }
  return String(value).trim();
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
