// ========== 檔案說明 ==========
// 文字訊息處理：判斷訊息是記帳還是查詢，並產生回覆內容。
// 記帳格式：`金額 說明 [@分類]`；查詢格式：`:年[月[日]]`、`:trend`、`:分類名稱`
// =============================

/**
 * 處理使用者的文字訊息並回覆結果
 * @param {Object} event - LINE 事件
 * @param {string} userId
 */
function handleTextMessage(event, userId) {
	const userMsg = normalizeText(event.message.text);
	const sheet = getSheet(CONFIG.RECORD_SHEET_NAME);
	if (!sheet) {
		replyText(userId, '❌無法存取資料紀錄');
		return;
	}

	let reply = '❌目前無法處理您的請求，請稍後再重新嘗試';
	try {
		const now = new Date();
		reply = handleRecordCommand(userMsg, sheet, now, event.message.id)
			|| handleQueryCommands(userMsg, sheet, now)
			|| getHelpText();
	} catch (error) {
		writeLog(LEVEL.EMERGENCY, 'handlers.gs:handleTextMessage', 'Process User Message', 'FAILED', error);
	} finally {
		replyText(userId, reply);
	}
}

/**
 * 每則 LINE 訊息只記一筆帳。先把訊息 ID 寫入工作表，再寫入記帳內容；
 * 事件被重新處理時（當機後重試、LINE 重送）會沿用該訊息已有的列：
 * 資料完整的列不動，只有 ID 的列則補寫資料。因此不會重複記帳，也不會漏記。
 * @param {string} userMsg - 使用者輸入（已正規化）
 * @param {Sheet} sheet - 記帳工作表
 * @param {Date} now - 目前時間
 * @param {string} [messageId] - LINE 訊息 ID
 * @return {string|null} 回覆訊息；訊息不是記帳格式時為 null
 */
function handleRecordCommand(userMsg, sheet, now, messageId) {
	const parsed = parseRecord(userMsg);
	if (!parsed) return null;
	// 極數字（如 400 位數）會被解析成 Infinity，不能寫入
	if (!Number.isFinite(parsed.amount)) return '❌記帳失敗：金額過大';
	// 金額為 0（如 "0 test"、"0.00 test"）若被記錄，會成為最低單筆支出
	if (!(parsed.amount > 0)) return '❌記帳失敗：金額必須大於 0';

	const storedMessageId = messageId ? `${CONFIG.MESSAGE_ID_PREFIX}${messageId}` : '';
	// 查找與寫入不能和另一個處理同一則訊息的執行交錯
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
		SpreadsheetApp.flush(); // 釋放鎖之前先讓寫入生效，其他執行才讀得到
		return newTimestamp;
	});

	const categoryText = parsed.category ? ` 分類：${parsed.category}` : '';
	return `✅ 記帳成功！\n💰 金額：${formatMoney(parsed.amount)}\n📝 說明：${parsed.desc}${categoryText}\n⏰ 時間：${timestamp}`;
}

/**
 * 將 [時間, 金額, 說明, 分類] 寫入某一列的 A–D 欄，其他欄位不動。
 * 說明與分類以純文字寫入，否則試算表會把 "2025" 轉成數字、去掉 "007" 的前導 0，或把 "=" 開頭的文字當成公式執行。
 * @param {Sheet} sheet - 記帳工作表
 * @param {number} row - 列號
 * @param {Array} values - 依序對應 A–D 欄的值
 */
function writeRecordRow(sheet, row, values) {
	const range = sheet.getRange(row, 1, 1, values.length);
	range.offset(0, 2, 1, 2).setNumberFormat('@');
	range.setValues([values]);
}

/**
 * 只搜尋最後 CONFIG.DUPLICATE_CHECK_ROWS 列，讓成本不隨工作表變大而增加
 * @param {Sheet} sheet - 記帳工作表
 * @param {string} storedMessageId - 儲存在工作表中的訊息 ID（含前綴）
 * @return {number|null} 該訊息 ID 所在的列號；找不到為 null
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
 * 支援的查詢：
 *  - `:{年}`、`:{年}{分隔}{月}`、`:{年}{分隔}{月}{分隔}{日}`（分隔為 `/`、`-` 或不加）
 *  - `:trend`（本月與先前期間比較，不分大小寫）
 *  - `:{分類}`（該分類的歷年總額；分類不存在時回覆目前有的分類清單）
 * @param {string} userMsg - 使用者輸入（已正規化）
 * @param {Sheet} sheet - 記帳工作表
 * @param {Date} now - 目前時間
 * @return {string|null} 回覆訊息；沒有符合的查詢時為 null
 */
function handleQueryCommands(userMsg, sheet, now) {
	if (!userMsg) return null;

	if (userMsg.toLowerCase() === CONFIG.TREND_COMMAND) {
		return buildTrendComparison(loadRecords(sheet), toDateParts(now));
	}

	if (!userMsg.startsWith(':')) return null;

	const query = parseDateQuery(userMsg);
	// 長得像日期但無效（如 `:2025/02/30`）的輸入不當作分類，維持顯示操作說明；先判斷，避免無效輸入也讀取全表
	const categoryName = query ? '' : userMsg.slice(1).trim();
	if (!query && (!categoryName || /^[\d/-]+$/.test(categoryName))) return null;

	const records = loadRecords(sheet);
	if (query) {
		const nowParts = toDateParts(now);
		if (query.day) return buildDailyReport(records, query);
		if (query.month) return buildMonthlyReport(records, query.year, query.month, nowParts);
		return buildYearlyReport(records, query.year, nowParts);
	}

	return buildCategoryReport(records, categoryName) || buildCategoryNotFoundReply(records, categoryName);
}

/**
 * 解析 `:2025`、`:2025/06`、`:2025-06`、`:202506`、`:2025/06/29`、`:2025-06-29`、`:20250629`
 * @param {string} text
 * @return {{year: number, month: (number|undefined), day: (number|undefined)}|null} 格式或日期無效時為 null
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
 * 解析記帳訊息
 * @param {string} text - 使用者輸入，已用 normalizeText 正規化
 * @return {{amount: number, desc: string, category: string}|null} 解析失敗為 null
 */
function parseRecord(text) {
	const patterns = [
		/^(\d+(?:\.\d+)?)\s+(.+)\s+@(.+)$/, // 金額 說明 @分類
		/^(\d+(?:\.\d+)?)\s+(.+)$/			// 金額 說明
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
 * @return {string} 格式錯誤時回覆的操作說明
 */
function getHelpText() {
	return `格式錯誤！
1️⃣ 記帳格式：
▪️金額 說明 @分類
▪️金額 說明
2️⃣ 查詢統計：
▪️:2025       ← 年報
▪️:2025/06    ← 月報（也可用 :2025-06、:202506）
▪️:2025/06/29 ← 日明細（也可用 :2025-06-29、:20250629）
▪️:trend      ← 本月與上月、去年同月的同期比較，以及今年累計
▪️:分類名稱    ← 該分類的歷年總額（分類不存在時列出現有分類）`;
}
