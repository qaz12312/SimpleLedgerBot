// ========== 檔案說明 ==========
// LINE 訊息發送與用量計算：以 Push API 發送文字訊息、控制長度上限、記錄並計算本月訊息用量。
// =============================

/**
 * 發送文字訊息給指定使用者（使用 Push API，每次成功發送都會計入用量）
 * @param {string} userId - 接收者的 LINE 使用者 ID
 * @param {string} message - 要發送的訊息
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
			// 不加此選項時，4xx/5xx 回應會丟出例外，LINE 回傳的錯誤內容（失敗原因）就遺失了
			muteHttpExceptions: true
		});
		if (response.getResponseCode() !== 200) {
			writeLog(LEVEL.ERROR, 'line.gs:replyText', 'Send LINE Message', 'FAILED', { statusCode: response.getResponseCode(), content: response.getContentText() });
			return;
		}
		recordSendTimes(`LINE 回覆訊息：${message}`);
	} catch (error) {
		writeLog(LEVEL.EMERGENCY, 'line.gs:replyText', 'Send LINE Message', 'FAILED', error);
	} finally {
		// 無需釋放的資源：fetch 回傳時 HTTP 請求已結束
	}
}

/**
 * 組出「訊息 + 用量行」，總長度限制在 CONFIG.LINE_TEXT_MAX_LENGTH 內（LINE 會以 400 拒絕過長的文字）。
 * 過長時，訊息在整行邊界截斷並加上標示；用量行一定保留。
 * @param {string} message
 * @param {string} usage - 附加在最後的用量摘要
 * @return {string}
 */
function buildPushText(message, usage) {
	const suffix = `\n\n${usage}`;
	const fullMessage = `${message}${suffix}`;
	if (fullMessage.length <= CONFIG.LINE_TEXT_MAX_LENGTH) return fullMessage;

	const notice = '\n…（訊息過長，已截斷）';
	let body = message.substring(0, Math.max(0, CONFIG.LINE_TEXT_MAX_LENGTH - suffix.length - notice.length));
	const lastLineBreak = body.lastIndexOf('\n');
	if (lastLineBreak > 0) body = body.substring(0, lastLineBreak);
	if (/[\uD800-\uDBFF]$/.test(body)) body = body.slice(0, -1); // 避免留下被截斷一半的 emoji（落單的高位代理）

	writeLog(LEVEL.WARN, 'line.gs:buildPushText', 'Truncate Message', 'SUCCESS', { originalLength: message.length });
	return `${body}${notice}${suffix}`;
}

/**
 * 在用量工作表附加一列發送紀錄
 * @param {string} purpose - 發送用途，與時間一起寫入
 */
function recordSendTimes(purpose) {
	const sheet = getSheet(CONFIG.USAGE_SHEET_NAME);
	if (!sheet) { return; }

	sheet.appendRow([formatTimestamp(new Date()), purpose]);
}

/**
 * 取得本月的訊息用量摘要
 * @return {string} 用量摘要；無法取得時為錯誤說明
 */
function getSendUsage() {
	const unavailable = '❌無法取得訊息用量紀錄';
	let usage = unavailable;
	try {
		const sheet = getSheet(CONFIG.USAGE_SHEET_NAME);
		if (sheet) {
			const currentMonthCount = parseUsageCount(sheet.getRange(CONFIG.FIELD_GET_CURRENT_USAGE_COUNT).getValue())
				?? getCurrentMonthMessageCount(sheet);
			const currentCount = currentMonthCount + 1; // +1：把這一則即將發送的訊息算進去
			usage = `📤本月已發送 ${currentCount} / ${CONFIG.MONTHLY_MESSAGE_LIMIT} 則訊息`;
		}
	} catch (error) {
		writeLog(LEVEL.EMERGENCY, 'line.gs:getSendUsage', 'Calculate Usage', 'FAILED', error);
	} finally {
		// 無需釋放的資源：沒算出用量時，usage 保持為無法取得的說明文字
	}
	return usage;
}

/**
 * 驗證用量儲存格的值
 * @param {*} rawValue - 儲存格的值
 * @return {number|null} 用量；值無效時為 null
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
		writeLog(LEVEL.ERROR, 'line.gs:parseUsageCount', 'Parse Usage Count', 'FAILED', `Invalid format in cell ${CONFIG.FIELD_GET_CURRENT_USAGE_COUNT}: "${rawValue}"`);
		return null;
	}
	writeLog(LEVEL.ERROR, 'line.gs:parseUsageCount', 'Parse Usage Count', 'FAILED', `Invalid type in cell ${CONFIG.FIELD_GET_CURRENT_USAGE_COUNT}: ${typeof rawValue}`);
	return null;
}

/**
 * 計算用量工作表 A 欄中屬於本月的列數（儲存格內容無效時用來代替）
 * @param {Sheet} sheet - 用量工作表
 * @return {number} 本月訊息數
 */
function getCurrentMonthMessageCount(sheet) {
	const lastRow = sheet.getLastRow();
	if (lastRow < 2) return 0;

	const data = sheet.getRange(2, 1, lastRow - 1).getValues();
	// 年月以 CONFIG.TIMEZONE 判斷，與記帳和報表使用同一個時區
	const current = toDateParts(new Date());

	return data.reduce((count, [timestamp]) => {
		if (!timestamp) return count;
		const date = new Date(timestamp);
		if (isNaN(date.getTime())) return count;

		const { year, month } = toDateParts(date);
		return (year === current.year && month === current.month) ? count + 1 : count;
	}, 0);
}
