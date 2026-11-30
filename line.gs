/**
 * Send a text message to a specific user
 * @param {string} userId
 * @param {string} message - Message to send
 */
function replyText(userId, message) {
	const fullMessage = buildPushText(message, getSendUsage());

	try {
		const response = UrlFetchApp.fetch(CONFIG.PUSH_URL, {
			method: 'POST',
			headers: {
				'Content-Type': 'application/json; charset=UTF-8',
				'Authorization': `Bearer ${CONFIG.CHANNEL_ACCESS_TOKEN}`
			},
			payload: JSON.stringify({
				to: userId,
				messages: [{ type: 'text', text: fullMessage }]
			}),
			// Without this, a 4xx/5xx response throws and LINE's error body (reason of the failure) is lost
			muteHttpExceptions: true
		});
		if (response.getResponseCode() !== 200) {
			writeLog(LEVEL.ERROR, `${CONFIG.PROGRAM_NAME}:replyText`, 'Send LINE Message', 'FAILED', { statusCode: response.getResponseCode(), content: response.getContentText() });
			return;
		}
		recordSendTimes(`Reply Text Message:${message}`);
	} catch (error) {
		writeLog(LEVEL.EMERGENCY, `${CONFIG.PROGRAM_NAME}:replyText`, 'Send LINE Message', 'FAILED', error);
	} finally {
		// Nothing to release: the HTTP request is complete once fetch returns
	}
}

/**
 * Message followed by the usage line, limited to CONFIG.LINE_TEXT_MAX_LENGTH (LINE rejects longer texts with 400).
 * When too long, the message is cut at a line break and marked as truncated; the usage line is always kept.
 * @param {string} message
 * @param {string} usage - usage summary appended at the end
 * @return {string}
 */
function buildPushText(message, usage) {
	const suffix = `\n\n${usage}`;
	const fullMessage = `${message}${suffix}`;
	if (fullMessage.length <= CONFIG.LINE_TEXT_MAX_LENGTH) return fullMessage;

	const notice = '\n…(message truncated: too long for LINE)';
	let body = message.substring(0, Math.max(0, CONFIG.LINE_TEXT_MAX_LENGTH - suffix.length - notice.length));
	const lastLineBreak = body.lastIndexOf('\n');
	if (lastLineBreak > 0) body = body.substring(0, lastLineBreak);
	if (/[\uD800-\uDBFF]$/.test(body)) body = body.slice(0, -1); // do not leave half of an emoji

	writeLog(LEVEL.WARN, `${CONFIG.PROGRAM_NAME}:buildPushText`, 'Truncate Message', 'SUCCESS', { originalLength: message.length });
	return `${body}${notice}${suffix}`;
}

/**
 * @param {string} purpose - Purpose of the message sent
 */
function recordSendTimes(purpose) {
	const sheet = getSheet(CONFIG.USAGE_SHEET_NAME);
	if (!sheet) { return; }

	sheet.appendRow([formatTimestamp(new Date()), purpose]);
}

/**
 * Get the current month's message usage
 * @return {string} Message usage summary
 */
function getSendUsage() {
	const unavailable = 'X, Unable to retrieve information usage records.';
	let usage = unavailable;
	try {
		const sheet = getSheet(CONFIG.USAGE_SHEET_NAME);
		if (sheet) {
			const currentMonthCount = parseUsageCount(sheet.getRange(CONFIG.FIELD_GET_CURRENT_USAGE_COUNT).getValue())
				?? getCurrentMonthMessageCount(sheet);
			const currentCount = currentMonthCount + 1; // +1 for current message
			usage = `📤 This month has sent ${currentCount} / ${CONFIG.MONTHLY_MESSAGE_LIMIT} messages`;
		}
	} catch (error) {
		writeLog(LEVEL.EMERGENCY, `${CONFIG.PROGRAM_NAME}:getSendUsage`, 'Calculate Usage', 'FAILED', error);
	} finally {
		// Nothing to release: usage keeps the unavailable text unless it was calculated
	}
	return usage;
}

/**
 * Validate the usage count cell value
 * @param {*} rawValue
 * @return {number|null} Usage count, or null when the value is invalid
 */
function parseUsageCount(rawValue) {
	if (typeof rawValue === 'number' && !isNaN(rawValue) && rawValue >= 0) {
		return rawValue;
	}
	if (typeof rawValue === 'string') {
		const trimmed = rawValue.trim();
		if (/^\d+(\.\d+)?$/.test(trimmed)) {
			return parseFloat(trimmed);
		}
		writeLog(LEVEL.ERROR, `${CONFIG.PROGRAM_NAME}:getSendUsage`, 'Parse Usage Count', 'FAILED', `Invalid format in cell ${CONFIG.FIELD_GET_CURRENT_USAGE_COUNT}: "${rawValue}"`);
		return null;
	}
	writeLog(LEVEL.ERROR, `${CONFIG.PROGRAM_NAME}:getSendUsage`, 'Parse Usage Count', 'FAILED', `Invalid type in cell ${CONFIG.FIELD_GET_CURRENT_USAGE_COUNT}: ${typeof rawValue}`);
	return null;
}

/**
 * @param {Sheet} sheet - Spreadsheet sheet for counting messages
 * @return {number} Current month message count
 */
function getCurrentMonthMessageCount(sheet) {
	const lastRow = sheet.getLastRow();
	if (lastRow < 2) return 0;

	const data = sheet.getRange(2, 1, lastRow - 1).getValues();
	// Year and month are taken in CONFIG.TIMEZONE, the same timezone used for the records and reports
	const current = toDateParts(new Date());

	return data.reduce((count, [timestamp]) => {
		if (!timestamp) return count;
		const date = new Date(timestamp);
		if (isNaN(date.getTime())) return count;

		const { year, month } = toDateParts(date);
		return (year === current.year && month === current.month) ? count + 1 : count;
	}, 0);
}
