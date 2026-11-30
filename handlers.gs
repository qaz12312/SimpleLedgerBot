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

	try {
		const now = new Date();
		const reply = handleRecordCommand(userMsg, sheet, now)
			|| handleQueryCommands(userMsg, sheet, now)
			|| getHelpText();
		replyText(userId, reply);
	} catch (error) {
		writeLog(LEVEL.EMERGENCY, `${CONFIG.PROGRAM_NAME}:handleTextMessage`, 'Process User Message', error);
		replyText(userId, 'X, cannot process your request at the moment. Please try again later.');
	}
}

/**
 * @param {string} userMsg - User input message
 * @param {Sheet} sheet - Spreadsheet sheet for accounting
 * @param {Date} now - Current date and time
 * @return {string|null} Response message or null if the message is not a record
 */
function handleRecordCommand(userMsg, sheet, now) {
	const parsed = parseRecord(userMsg);
	if (!parsed) return null;

	const timestamp = formatTimestamp(now);
	sheet.appendRow([timestamp, parsed.amount, parsed.desc, parsed.category]);

	const categoryText = parsed.category ? ` Category：${parsed.category}` : '';
	return `V, accounting successful!\n💰 Amount: ${formatMoney(parsed.amount)}\n📝 Description: ${parsed.desc}${categoryText}\n⏰ Time: ${timestamp}`;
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

	if (userMsg === CONFIG.TREND_COMMAND) {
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
 * @param {string} text - User input message
 * @return {Object|null} {amount, desc, category} or null if parsing fails
 */
function parseRecord(text) {
	const cleaned = normalizeText(text);

	const patterns = [
		/^(\d+(?:\.\d+)?)\s+(.+)\s+@(.+)$/, // Money Description @Category
		/^(\d+(?:\.\d+)?)\s+(.+)$/			// Money Description
	];

	for (const pattern of patterns) {
		const match = cleaned.match(pattern);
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
▪️:trend         ← This Month vs Last Month / Last Year, Year-to-date
▪️Category       ← All-time Total of a Category`;
}
