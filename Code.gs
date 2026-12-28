/**
 * Live LLM Benchmark Dashboard API
 *
 * Reads every populated tab in the configured Google Spreadsheet.
 * Each tab must use:
 *   - Row 1: headers
 *   - Column A: model names (header can be "Model", "Models/Benchmarks", etc.)
 *   - Columns B onward: benchmark names and scores
 *
 * Deploy as a Web App (Execute as: Me; Who has access: Anyone).
 * The endpoint uses JSONP so it can be called from GitHub Pages without CORS setup.
 */

const SPREADSHEET_ID = '16MdckpUDqeL6HwHQ_PRFm3FtwFM00ZooG_8NrYgTdEU';
const HEADER_ROW = 1;
const MODEL_COLUMN = 1;

function doGet(e) {
  try {
    const data = getDashboardData_();
    const payload = JSON.stringify(data);
    const callback = e && e.parameter && e.parameter.callback;

    // JSONP callback is optional; restrict it to a safe JavaScript identifier.
    if (callback) {
      if (!/^[A-Za-z_$][0-9A-Za-z_$\.]*$/.test(callback)) {
        return ContentService.createTextOutput(
          JSON.stringify({ error: 'Invalid callback parameter' })
        ).setMimeType(ContentService.MimeType.JSON);
      }
      return ContentService.createTextOutput(callback + '(' + payload + ');')
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }

    return ContentService.createTextOutput(payload)
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    const errorPayload = JSON.stringify({
      error: String(err && err.message ? err.message : err),
      generatedAt: new Date().toISOString()
    });
    return ContentService.createTextOutput(errorPayload)
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function getDashboardData_() {
  if (!SPREADSHEET_ID || SPREADSHEET_ID.indexOf('PASTE_') === 0) {
    throw new Error('Set SPREADSHEET_ID in Code.gs before deploying.');
  }

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheets = ss.getSheets();
  const benchmarks = [];

  sheets.forEach(function(sheet) {
    const values = sheet.getDataRange().getDisplayValues();
    if (!values || values.length < 2) return;

    const headers = values[HEADER_ROW - 1] || [];
    const modelHeader = String(headers[MODEL_COLUMN - 1] || '').trim();
    if (!modelHeader) return;

    const benchmarkHeaders = headers.slice(MODEL_COLUMN)
      .map(function(h) { return String(h || '').trim(); });

    const rows = [];
    for (let r = HEADER_ROW; r < values.length; r++) {
      const row = values[r] || [];
      const model = String(row[MODEL_COLUMN - 1] || '').trim();
      if (!model) continue;

      const scores = {};
      benchmarkHeaders.forEach(function(header, index) {
        if (!header) return;
        const raw = String(row[MODEL_COLUMN + index] || '').trim();
        if (raw !== '') scores[header] = raw;
      });
      if (Object.keys(scores).length) {
        rows.push({ model: model, scores: scores });
      }
    }

    if (rows.length && benchmarkHeaders.some(function(h) { return !!h; })) {
      benchmarks.push({
        sheetName: sheet.getName(),
        modelHeader: modelHeader,
        benchmarkNames: benchmarkHeaders.filter(function(h) { return !!h; }),
        rows: rows
      });
    }
  });

  return {
    spreadsheetName: ss.getName(),
    spreadsheetUrl: ss.getUrl(),
    generatedAt: new Date().toISOString(),
    benchmarkSheetCount: benchmarks.length,
    modelRowCount: benchmarks.reduce(function(n, b) { return n + b.rows.length; }, 0),
    benchmarks: benchmarks
  };
}

/** Run this once from the Apps Script editor to verify access and data shape. */
function testDashboardData() {
  const result = getDashboardData_();
  Logger.log(JSON.stringify(result, null, 2));
}
