// ========== 檔案說明 ==========
// 提供格式化的日誌記錄功能，日誌寫入試算表的 Log 工作表（每筆一列）
// =============================

// 日誌等級常數
const LEVEL = {
  DEBUG: 'DEBUG',
  INFO: 'INFO',
  WARN: 'WARN',
  ERROR: 'ERROR',
  EMERGENCY: 'EMERGENCY',
};

// 同一次執行內快取 Log 工作表，避免每筆日誌都重新開啟試算表
let logSheetCache = null;

/**
 * 寫入日誌的主要函數。寫入失敗只輸出到 console，不會丟出例外，避免日誌問題中斷呼叫端。
 * @param {string} logLevel - 日誌等級 (DEBUG, INFO, WARN, ERROR, EMERGENCY)
 * @param {string} programName - 程式名稱
 * @param {string} action - 操作說明
 * @param {string} state - 執行結果的狀態
 * @param {string|Error} info - 額外資訊、錯誤
 */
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

/**
 * 將一筆日誌附加到 Log 工作表（append 不需要讀取既有內容）
 * @param {Array<string>} row - [時間, 等級, 程式, 操作, 狀態, 訊息, 呼叫堆疊]
 */
function appendToLogSheet(row) {
  getLogSheet().appendRow(row);
}

/**
 * 取得 Log 工作表，不存在時自動建立並加上標題列。
 * 不使用 getSheet()：getSheet 失敗時會呼叫 writeLog，會造成無限遞迴。
 * @return {Sheet}
 */
function getLogSheet() {
  if (logSheetCache) return logSheetCache;

  const spreadsheet = getSpreadsheet();
  let sheet = spreadsheet.getSheetByName(CONFIG.LOG_SHEET_NAME);
  if (!sheet) {
    let createError = null;
    try {
      sheet = spreadsheet.insertSheet(CONFIG.LOG_SHEET_NAME);
      sheet.appendRow(['時間', '等級', '程式', '動作', '狀態', '訊息', '堆疊']);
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

/**
 * 轉成可安全寫入儲存格的字串：物件轉 JSON、超過長度截斷（儲存格上限 50,000 字元），
 * 以 = + - @ 開頭時加上 ' 避免被當成公式
 * @param {*} value
 * @return {string}
 */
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
      json = undefined; // 例如循環參照的物件無法轉成 JSON
    } finally {
      text = json === undefined ? String(value) : json;
    }
  }
  if (text.length > CONFIG.LOG_MAX_CELL_LENGTH) {
    text = text.substring(0, CONFIG.LOG_MAX_CELL_LENGTH) + '...（已截斷）';
  }
  return /^[=+\-@]/.test(text) ? `'${text}` : text;
}