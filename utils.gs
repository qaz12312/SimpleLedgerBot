// Cached for the duration of one execution, so the spreadsheet is opened once instead of once per getSheet call
let spreadsheetCache = null;
const sheetCache = {};

/**
 * Open the accounting spreadsheet (no logging, so it can also be used by writeLog without recursion)
 * @return {Spreadsheet}
 */
function getSpreadsheet() {
	if (!spreadsheetCache) {
		spreadsheetCache = SpreadsheetApp.openById(CONFIG.SHEET_ID);
	}
	return spreadsheetCache;
}

/**
 * @param {string} sheetName
 * @return {Sheet|null}
 */
function getSheet(sheetName) {
	if (sheetCache[sheetName]) return sheetCache[sheetName];

	let sheet = null;
	try {
		sheet = getSpreadsheet().getSheetByName(sheetName);
	} catch (error) {
		writeLog(LEVEL.EMERGENCY, `${CONFIG.PROGRAM_NAME}:getSheet`, 'Open Sheet', 'FAILED', `Failed to open sheet: ${sheetName}`);
	} finally {
		if (sheet) sheetCache[sheetName] = sheet; // a missing sheet (null) is looked up again next time
	}
	return sheet;
}

/**
 * Normalize text by converting full-width characters to half-width, replacing multiple spaces with a single space and trimming.
 * @param {string} str - Input string
 * @return {string} Normalized string
 */
function normalizeText(str) {
	if (!str) return '';
	return str
		.replace(/[！-～]/g, s => String.fromCharCode(s.charCodeAt(0) - 65248)) // full-width to half-width
		.replace(/　/g, ' ') // full-width space to half-width
		.replace(/\s+/g, ' ') // multiple spaces to single space
		.trim();
}

/**
 * @param {Date} date
 * @return {string}
 */
function formatTimestamp(date) {
	return formatDate(date, 'yyyy-MM-dd HH:mm:ss');
}

/**
 * @param {Date} date
 * @param {string} format - Date format string
 * @return {string}
 */
function formatDate(date, format) {
	return Utilities.formatDate(date, CONFIG.TIMEZONE, format);
}

/**
 * Split a date into year / month / day in the configured timezone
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
 * @return {{year: number, month: number}} the month before the given one (January goes to December of the previous year)
 */
function getPreviousMonth(year, month) {
	return month === 1 ? { year: year - 1, month: 12 } : { year, month: month - 1 };
}

/**
 * @param {number} year
 * @param {number} month - 1-12
 * @return {number}
 */
function getDaysInMonth(year, month) {
	// UTC arithmetic: independent of the script timezone
	return new Date(Date.UTC(year, month, 0)).getUTCDate();
}

/**
 * Format amount with thousand separator (at most 2 decimals)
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
 * @return {string} yyyy/MM or yyyy/MM/dd
 */
function formatYearMonthDay(year, month, day) {
	const mm = String(month).padStart(2, '0');
	if (day === undefined) return `${year}/${mm}`;
	return `${year}/${mm}/${String(day).padStart(2, '0')}`;
}

/**
 * Make a value safe for appendRow / setValue: a text starting with = + - @ (or a tab / carriage return) would be
 * evaluated as a formula, so it gets a leading apostrophe (Sheets stores the rest as text and hides the apostrophe).
 * @param {*} value
 * @return {string}
 */
function escapeFormula(value) {
	const text = String(value ?? '');
	return /^[=+\-@\t\r]/.test(text) ? `'${text}` : text;
}

/**
 * @param {string} functionName
 * @param {Array<Trigger>} [triggers] - current project triggers; pass them when already fetched to save a ScriptApp call
 */
function cleanupTriggers(functionName, triggers = ScriptApp.getProjectTriggers()) {
	triggers
		.filter(trigger => trigger.getHandlerFunction() === functionName)
		.forEach(trigger => ScriptApp.deleteTrigger(trigger));
}


/**
 * Run a function while holding the script-wide lock (throws if the lock cannot be acquired in time)
 * @template T
 * @param {function(): T} fn
 * @param {number} [timeoutMs] - how long to wait for the lock
 * @return {T}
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
