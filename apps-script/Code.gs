/**
 * 台灣運動禁藥查詢系統 (TFDA × WADA 2027) — Google Apps Script 後端輔助程式
 * 功能：
 * 1. doGet(e)：提供 JSON / JSONP API 讀取五個工作表，即使 Google Sheet 維持私人權限亦可安全供前端讀取
 * 2. updateMetaTimestamp()：於工作表編輯後一鍵更新「系統設定與2027變動」之版本與更新時間
 */

const SHEET_NAMES = {
  config: '系統設定與2027變動',
  rules: 'WADA2027規則庫',
  drugs: '台灣TFDA禁藥與關注品項',
  alternatives: '常見症狀安全替代用藥',
  matrix: 'P1項目與Washout規範'
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🏅 運動禁藥資料庫管理')
    .addItem('更新系統同步日期與版本戳記', 'updateMetaTimestamp')
    .addToUi();
}

function updateMetaTimestamp() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAMES.config);
  if (!sh) return;
  const now = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][1] === 'tfda_sync_date') {
      sh.getRange(i + 1, 4).setValue(now);
    }
    if (data[i][1] === 'version') {
      sh.getRange(i + 1, 4).setValue('2027.01-TFDA-' + now);
    }
  }
  SpreadsheetApp.getUi().alert('已更新版本日期為：' + now);
}

function sheetToObjects(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh) return [];
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(h => String(h).trim());
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (r.every(cell => cell === '' || cell === null)) continue;
    const obj = {};
    for (let j = 0; j < headers.length; j++) {
      obj[headers[j]] = r[j] === undefined || r[j] === null ? '' : String(r[j]);
    }
    rows.push(obj);
  }
  return rows;
}

function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mode = (e && e.parameter && e.parameter.mode) || 'meta';
  let payload = {};

  if (mode === 'all') {
    payload = {
      ok: true,
      updatedAt: new Date().toISOString(),
      config: sheetToObjects(ss, SHEET_NAMES.config),
      rules: sheetToObjects(ss, SHEET_NAMES.rules),
      drugs: sheetToObjects(ss, SHEET_NAMES.drugs),
      alternatives: sheetToObjects(ss, SHEET_NAMES.alternatives),
      matrix: sheetToObjects(ss, SHEET_NAMES.matrix)
    };
  } else if (mode === 'drugs') {
    payload = {
      ok: true,
      drugs: sheetToObjects(ss, SHEET_NAMES.drugs)
    };
  } else {
    payload = {
      ok: true,
      updatedAt: new Date().toISOString(),
      config: sheetToObjects(ss, SHEET_NAMES.config),
      rules: sheetToObjects(ss, SHEET_NAMES.rules),
      alternatives: sheetToObjects(ss, SHEET_NAMES.alternatives),
      matrix: sheetToObjects(ss, SHEET_NAMES.matrix)
    };
  }

  const json = JSON.stringify(payload);
  const cb = e && e.parameter && e.parameter.callback;
  if (cb && /^[a-zA-Z0-9_$.]+$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}
