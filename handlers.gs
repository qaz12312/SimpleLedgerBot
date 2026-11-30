/**
 * @param {Object} event
 * @param {string} userId
 */
function handleTextMessage(event, userId) {
	const userMsg = normalizeText(event.message.text);
	const sheet = getSheet(CONFIG.RECORD_SHEET_NAME);
	if (!sheet) {
		replyText(userId, 'X, cannot access accounting sheet');
		return;
	}

	let reply = 'X, cannot process your request at the moment. Please try again later.';
	try {
		const now = new Date();
		reply = handleRecordCommand(userMsg, sheet, now, event.message.id)
			|| handleQueryCommands(userMsg, sheet, now)
			|| getHelpText();
	} catch (error) {
		writeLog(LEVEL.EMERGENCY, 'handlers.gs:handleTextMessage', 'Process User Message', 'FAILED', error);
	} finally {
		// The user always gets an answer: the result, or the failure message set above
		replyText(userId, reply);
	}
}

/**
 * Save the record once per LINE message. The message ID is written to the sheet before the record itself,
 * so when the event is processed again (retry after a crash, LINE redelivery) the row of that message is reused:
 * a complete row is left as is, a row that only holds the ID is completed. No duplicate and no missing record.
 * @param {string} userMsg - User input message
 * @param {Sheet} sheet - Spreadsheet sheet for accounting
 * @param {Date} now - Current date and time
 * @param {string} [messageId] - LINE message ID
 * @return {string|null} Response message or null if the message is not a record
 */
function handleRecordCommand(userMsg, sheet, now, messageId) {
	const parsed = parseRecord(userMsg);
	if (!parsed) return null;
	// 極長的數字（如 400 位數）會被解析成 Infinity，不能寫入
	if (!Number.isFinite(parsed.amount)) return 'X, accounting failed: amount is too large.';
	// 金額為 0（如 "0 test"、"0.00 test"）若被記錄，會成為最低單筆支出
	if (!(parsed.amount > 0)) return 'X, accounting failed: amount must be greater than 0.';

	const storedMessageId = messageId ? `${CONFIG.MESSAGE_ID_PREFIX}${messageId}` : '';
	// The lookup and the writes must not interleave with another execution handling the same message
	const timestamp = withScriptLock(() => {
		const existingRow = storedMessageId ? findRecordRow(sheet, storedMessageId) : null;
		const row = existingRow || sheet.getLastRow() + 1;

		if (!existingRow && storedMessageId) {
			sheet.getRange(row, CONFIG.MESSAGE_ID_COLUMN).setValue(storedMessageId);
		}

		const savedTimestamp = existingRow ? sheet.getRange(row, 1).getValue() : '';
		if (savedTimestamp !== '') {
			return savedTimestamp instanceof Date ? formatTimestamp(savedTimestamp) : String(savedTimestamp);
		}

		const newTimestamp = formatTimestamp(now);
		writeRecordRow(sheet, row, [newTimestamp, parsed.amount, parsed.desc, parsed.category]);
		SpreadsheetApp.flush(); // make the row visible before the lock is released
		return newTimestamp;
	});

	const categoryText = parsed.category ? ` Category: ${parsed.category}` : '';
	return `V, accounting successful!\n💰 Amount: ${formatMoney(parsed.amount)}\n📝 Description: ${parsed.desc}${categoryText}\n⏰ Time: ${timestamp}`;
}

/**
 * Write [timestamp, amount, description, category] into columns A-D of a row; other columns are left untouched.
 * Description and category are written as plain text, otherwise Sheets would convert "2025" to a number,
 * drop leading zeros ("007") or evaluate a text starting with "=" as a formula.
 * @param {Sheet} sheet - Spreadsheet sheet for accounting
 * @param {number} row
 * @param {Array} values
 */
function writeRecordRow(sheet, row, values) {
	const range = sheet.getRange(row, 1, 1, values.length);
	range.offset(0, 2, 1, 2).setNumberFormat('@');
	range.setValues([values]);
}

/**
 * Only the last CONFIG.DUPLICATE_CHECK_ROWS rows are searched (see the config comment), so the cost does not grow with the sheet.
 * @param {Sheet} sheet - Spreadsheet sheet for accounting
 * @param {string} storedMessageId - message ID as stored in the sheet (with prefix)
 * @return {number|null} Row number holding that message ID, or null if there is none
 */
function findRecordRow(sheet, storedMessageId) {
	const lastRow = sheet.getLastRow();
	if (lastRow < 2) return null;

	const firstRow = Math.max(2, lastRow - CONFIG.DUPLICATE_CHECK_ROWS + 1);
	const ids = sheet.getRange(firstRow, CONFIG.MESSAGE_ID_COLUMN, lastRow - firstRow + 1, 1).getValues();
	const index = ids.findIndex(([id]) => id === storedMessageId);
	return index === -1 ? null : index + firstRow;
}

/**
 * Supported queries:
 *  - `:{year}`, `:{year}{sep}{month}`, `:{year}{sep}{month}{sep}{day}` (sep is `/`, `-` or none)
 *  - `:trend` (current month compared with previous periods)
 *  - `{category}` (all-time total of a category)
 * @param {string} userMsg - User input message
 * @param {Sheet} sheet - Spreadsheet sheet for accounting
 * @param {Date} now - Current date and time
 * @return {string|null} Response message or null if no query command matched
 */
function handleQueryCommands(userMsg, sheet, now) {
	if (!userMsg) return null;

	if (userMsg.toLowerCase() === CONFIG.TREND_COMMAND) {
		return buildTrendComparison(loadRecords(sheet), toDateParts(now));
	}

	if (userMsg.startsWith(':')) {
		const query = parseDateQuery(userMsg);
		if (!query) return null;

		const records = loadRecords(sheet);
		const nowParts = toDateParts(now);
		if (query.day) return buildDailyReport(records, query);
		if (query.month) return buildMonthlyReport(records, query.year, query.month, nowParts);
		return buildYearlyReport(records, query.year, nowParts);
	}

	return buildCategoryReport(loadRecords(sheet), userMsg);
}

/**
 * Parse `:2025`, `:2025/06`, `:2025-06`, `:202506`, `:2025/06/29`, `:2025-06-29`, `:20250629`
 * @param {string} text
 * @return {{year: number, month: (number|undefined), day: (number|undefined)}|null} null if the format or date is invalid
 */
function parseDateQuery(text) {
	const match = text.match(/^:(\d{4})(?:([/-])(\d{1,2})(?:\2(\d{1,2}))?)?$/)
		|| text.match(/^:(\d{4})(?:()(\d{2})(\d{2})?)?$/);
	if (!match) return null;

	const year = parseInt(match[1], 10);
	const month = match[3] ? parseInt(match[3], 10) : undefined;
	const day = match[4] ? parseInt(match[4], 10) : undefined;

	if (month !== undefined && (month < 1 || month > 12)) return null;
	if (day !== undefined && (day < 1 || day > getDaysInMonth(year, month))) return null;
	return { year, month, day };
}

/**
 * Parse user input message to extract record details
 * @param {string} text - User input message, already normalized with normalizeText
 * @return {Object|null} {amount, desc, category} or null if parsing fails
 */
function parseRecord(text) {
	const patterns = [
		/^(\d+(?:\.\d+)?)\s+(.+)\s+@(.+)$/, // Money Description @Category
		/^(\d+(?:\.\d+)?)\s+(.+)$/			// Money Description
	];

	for (const pattern of patterns) {
		const match = text.match(pattern);
		if (match) {
			return {
				amount: parseFloat(match[1]),
				desc: match[2].trim(),
				category: match[3]?.trim() || ''
			};
		}
	}
	return null;
}

/**
 * @return {string}
 */
function getHelpText() {
	return `Format Error!
1️⃣ Accounting Format:
▪️Amount Description @Category
▪️Amount Description
2️⃣ Query Statistics:
▪️:2025          ← Yearly Report
▪️:2025/06       ← Monthly Report (also :2025-06, :202506)
▪️:2025/06/29    ← Daily Details (also :2025-06-29, :20250629)
▪️:trend         ← This Month vs Same Days of Last Month / Last Year, Year-to-date
▪️Category       ← All-time Total of a Category`;
}
