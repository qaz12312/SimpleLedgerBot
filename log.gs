const LEVEL = {
  DEBUG: 'DEBUG',
  INFO: 'INFO',
  WARN: 'WARN',
  ERROR: 'ERROR',
  EMERGENCY: 'EMERGENCY',
};

let logSheetCache = null;

function writeLog(logLevel, programName, action, state, info) {
  try {
    const timestamp = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    let programPath = '';
    let message = info;

    if (info instanceof Error) {
      programPath = info.stack || '';
      message = info.name + ': ' + info.message;
    }

    appendToLogSheet([
      timestamp,
      logLevel,
      programName,
      action,
      state,
      stringifyLogValue(message),
      stringifyLogValue(programPath),
    ]);
  } catch (error) {
    console.error('writeLog failed:', error.name, error.message, '| original log:', logLevel, programName, action, state);
  } finally {
    // 無需釋放的資源；日誌寫入失敗只輸出到 console，不影響呼叫端
  }
}

function appendToLogSheet(row) {
  getLogSheet().appendRow(row);
}

function getLogSheet() {
  if (logSheetCache) return logSheetCache;

  const spreadsheet = getSpreadsheet();
  let sheet = spreadsheet.getSheetByName(CONFIG.LOG_SHEET_NAME);
  if (!sheet) {
    let createError = null;
    try {
      sheet = spreadsheet.insertSheet(CONFIG.LOG_SHEET_NAME);
      sheet.appendRow(['Time', 'Level', 'Program', 'Action', 'State', 'Message', 'Stack']);
    } catch (error) {
      createError = error;
    } finally {
      // 建立失敗時，可能是另一個執行同時建立了同名工作表
      if (!sheet) sheet = spreadsheet.getSheetByName(CONFIG.LOG_SHEET_NAME);
    }
    if (!sheet) throw createError;
  }
  logSheetCache = sheet;
  return sheet;
}

function stringifyLogValue(value) {
  let text;
  if (value === undefined || value === null) {
    text = '';
  } else if (typeof value === 'string') {
    text = value;
  } else {
    let json;
    try {
      json = JSON.stringify(value);
    } catch (error) {
      json = undefined; // e.g. circular structure
    } finally {
      text = json === undefined ? String(value) : json;
    }
  }
  if (text.length > CONFIG.LOG_MAX_CELL_LENGTH) {
    text = text.substring(0, CONFIG.LOG_MAX_CELL_LENGTH) + '...(truncated)';
  }
  return /^[=+\-@]/.test(text) ? `'${text}` : text;
}