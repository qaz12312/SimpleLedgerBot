// ========== 檔案說明 ==========
// 共用工具：試算表與工作表存取（含快取）、文字與日期處理、金額格式化、公式跳脫、trigger 清理與腳本鎖。
// =============================

// 同一次執行內快取，試算表只開啟一次，而不是每次 getSheet 都開啟
let spreadsheetCache = null;
const sheetCache = {};

/**
 * 開啟記帳試算表（不寫日誌，writeLog 也能呼叫它而不會遞迴）
 * @return {Spreadsheet}
 */
function getSpreadsheet() {
	if (!spreadsheetCache) {
		spreadsheetCache = SpreadsheetApp.openById(CONFIG.SHEET_ID);
	}
	return spreadsheetCache;
}

/**
 * 依名稱取得工作表（結果會快取）
 * @param {string} sheetName
 * @return {Sheet|null} 開啟失敗或工作表不存在時為 null
 */
function getSheet(sheetName) {
	if (sheetCache[sheetName]) return sheetCache[sheetName];

	let sheet = null;
	try {
		sheet = getSpreadsheet().getSheetByName(sheetName);
	} catch (error) {
		writeLog(LEVEL.EMERGENCY, 'utils.gs:getSheet', `Open Sheet: ${sheetName}`, 'FAILED', error);
	} finally {
		if (sheet) sheetCache[sheetName] = sheet; // 找不到的工作表（null）不快取，下次會再查一次
	}
	return sheet;
}

/**
 * 正規化文字：全形字元轉半形、連續空白合併為一個空格、去除前後空白
 * @param {string} str - 輸入字串
 * @return {string} 正規化後的字串
 */
function normalizeText(str) {
	if (!str) return '';
	return str
		.replace(/[！-～]/g, s => String.fromCharCode(s.charCodeAt(0) - 65248)) // 全形轉半形
		.replace(/　/g, ' ') // 全形空格轉半形
		.replace(/\s+/g, ' ') // 連續空白合併為一個空格
		.trim();
}

/**
 * @param {Date} date
 * @return {string} 格式 yyyy-MM-dd HH:mm:ss（CONFIG.TIMEZONE）
 */
function formatTimestamp(date) {
	return formatDate(date, 'yyyy-MM-dd HH:mm:ss');
}

/**
 * 以 CONFIG.TIMEZONE 格式化日期
 * @param {Date} date
 * @param {string} format - 日期格式字串
 * @return {string}
 */
function formatDate(date, format) {
	return Utilities.formatDate(date, CONFIG.TIMEZONE, format);
}

/**
 * 以 CONFIG.TIMEZONE 把日期拆成年、月、日
 * @param {Date} date
 * @return {{year: number, month: number, day: number}}
 */
function toDateParts(date) {
	const [year, month, day] = formatDate(date, 'yyyy-MM-dd').split('-').map(Number);
	return { year, month, day };
}

/**
 * @param {number} year
 * @param {number} month - 1-12
 * @return {{year: number, month: number}} 前一個月（1 月會回到前一年的 12 月）
 */
function getPreviousMonth(year, month) {
	return month === 1 ? { year: year - 1, month: 12 } : { year, month: month - 1 };
}

/**
 * @param {number} year
 * @param {number} month - 1-12
 * @return {number} 該月的天數
 */
function getDaysInMonth(year, month) {
	// 以 UTC 運算：不受 Script 時區影響
	return new Date(Date.UTC(year, month, 0)).getUTCDate();
}

/**
 * 金額格式化：加上千分位，最多 2 位小數
 * @param {number} amount
 * @return {string}
 */
function formatMoney(amount) {
	return amount.toLocaleString('en-US', { maximumFractionDigits: 2 });
}

/**
 * @param {number} year
 * @param {number} month - 1-12
 * @param {number} [day]
 * @return {string} yyyy/MM 或 yyyy/MM/dd
 */
function formatYearMonthDay(year, month, day) {
	const mm = String(month).padStart(2, '0');
	if (day === undefined) return `${year}/${mm}`;
	return `${year}/${mm}/${String(day).padStart(2, '0')}`;
}

/**
 * 讓值可安全地用 appendRow / setValue 寫入：以 = + - @（或 tab、換行）開頭的文字會被當成公式執行，
 * 所以在前面加上 '（試算表會把後面的內容存成文字，並隱藏這個 '）。
 * @param {*} value
 * @return {string}
 */
function escapeFormula(value) {
	const text = String(value ?? '');
	return /^[=+\-@\t\r]/.test(text) ? `'${text}` : text;
}

/**
 * 刪除指定函式的所有 trigger
 * @param {string} functionName
 * @param {Array<Trigger>} [triggers] - 目前專案的 trigger；已取得時傳入，可省一次 ScriptApp 呼叫
 */
function cleanupTriggers(functionName, triggers = ScriptApp.getProjectTriggers()) {
	triggers
		.filter(trigger => trigger.getHandlerFunction() === functionName)
		.forEach(trigger => ScriptApp.deleteTrigger(trigger));
}

/**
 * 在持有整個 script 的鎖時執行函式（逾時取不到鎖會丟出例外）
 * @template T
 * @param {function(): T} fn
 * @param {number} [timeoutMs] - 等待鎖的最長時間（毫秒）
 * @return {T} fn 的回傳值
 */
function withScriptLock(fn, timeoutMs = CONFIG.LOCK_TIMEOUT_MS) {
	const lock = LockService.getScriptLock();
	lock.waitLock(timeoutMs);
	try {
		return fn();
	} finally {
		lock.releaseLock();
	}
}
