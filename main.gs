// ========== 檔案說明 ==========
// LINE webhook 入口與事件佇列：
//   doPost 只負責把事件暫存到 Script Properties 並排程 trigger，立即回應 LINE（須在 2 秒內）；
//   processCachedEvents 由 trigger 觸發，領取暫存事件後交給 handleEventsAsync 處理。
// 可靠性機制：事件處理完才刪除、領取標記（claimedAt）、補處理 trigger（recoverCachedEvents）。
// =============================

/**
 * LINE webhook 的 POST 入口
 * @param {Object} e - Apps Script 的 doPost 事件物件
 * @return {TextOutput} HTTP 回應
 */
function doPost(e) {
	try {
		// Validate request structure
		if (!e || !e.postData || !e.postData.contents) {
			writeLog(LEVEL.ERROR, 'main.gs:doPost', 'Validate Request', 'FAILED', 'Missing postData or contents');
			return ContentService.createTextOutput('Invalid Request');
		}

		// 不驗證簽章：Apps Script 的事件物件沒有 headers，讀不到 x-line-signature（見 verifySignature）。
		// 改以 buildEventsToCache 限制可暫存的內容；非白名單使用者的事件只會寫入未授權紀錄工作表。
		// const signature = e.headers['x-line-signature'];
		// if (!verifySignature(e.postData.contents, signature)) {
		// 	writeLog(LEVEL.WARN, 'main.gs:doPost', 'Verify Signature', 'Signature verification failed');
		// 	return ContentService.createTextOutput('Invalid Signature');
		// }

		// 只暫存處理所需的欄位（Script Properties 單一值上限 9KB），之後由 trigger 非同步處理。
		// 沒有可用事件的請求（例如 LINE 後台的 Verify）不暫存也不建立 trigger。
		const events = buildEventsToCache(JSON.parse(e.postData.contents));
		if (events.length === 0) {
			return ContentService.createTextOutput('OK');
		}

		// 寫入不需要鎖：每個事件使用獨立的 key，即使下方取鎖逾時，事件也已保存
		const eventKey = `${CONFIG.EVENT_KEY_PREFIX}${Utilities.getUuid()}`;
		PropertiesService.getScriptProperties().setProperty(eventKey, serializeCachedEvents(events));
		let scheduled = false;
		try {
			// 加鎖，避免「檢查 trigger 是否存在 → 建立」與其他請求交錯。
			// 等待時間很短：鎖可能被記帳寫入或事件領取佔用，而 webhook 須在 2 秒內回應
			withScriptLock(scheduleProcessCachedEvents, CONFIG.DO_POST_LOCK_TIMEOUT_MS);
			scheduled = true;
		} catch (lockError) {
			writeLog(LEVEL.WARN, 'main.gs:doPost', 'Schedule Without Lock', 'FAILED', lockError);
		} finally {
			// 多建一個 trigger 無害（事件是原子領取的），少建則事件會停在暫存而不被處理
			if (!scheduled) scheduleProcessCachedEvents();
		}

		return ContentService.createTextOutput('OK');
	} catch (error) {
		writeLog(LEVEL.EMERGENCY, 'main.gs:doPost', 'Respond', 'FAILED', error);
		return ContentService.createTextOutput('Error');
	} finally {
		// 無需釋放的資源：回應已在上方的 try/catch 回傳
	}
}

/**
 * 將 webhook 事件精簡為 handleEventsAsync 會用到的欄位。
 * 因為沒有簽章驗證，任何人都能呼叫 doPost，所以暫存的內容要設上限：
 * 非白名單使用者只保留短文字，且每個請求最多 CONFIG.MAX_UNAUTHORIZED_EVENTS_PER_REQUEST 個事件（這些事件只會寫入未授權紀錄工作表）。
 * @param {Object} body - 解析後的請求內容
 * @return {Array<Object>} 精簡後的事件
 */
function buildEventsToCache(body) {
	const events = Array.isArray(body && body.events) ? body.events : [];
	const reduced = [];
	let unauthorizedCount = 0;

	for (const event of events) {
		const userId = event && event.source && event.source.userId;
		if (!isAcceptableUserId(userId) || !isValidEventType(event.type)) continue;

		const isAllowed = CONFIG.ALLOWED_USERS.has(userId);
		if (!isAllowed && ++unauthorizedCount > CONFIG.MAX_UNAUTHORIZED_EVENTS_PER_REQUEST) continue;

		const item = { type: event.type, source: { userId } };
		if (event.type === 'message' && event.message) {
			item.message = { type: isValidEventType(event.message.type) ? event.message.type : 'unknown', id: event.message.id };
			if (event.message.type === 'text') {
				const text = String(event.message.text ?? '');
				item.message.text = isAllowed ? text : text.substring(0, CONFIG.UNAUTHORIZED_TEXT_MAX_LENGTH);
			}
		}
		reduced.push(item);
	}
	return reduced;
}

/**
 * 檢查 userId 是否可接受。
 * 沒有簽章驗證時 userId 可被偽造，且會寫入未授權紀錄工作表的儲存格，以 "=" 開頭的值會被當成公式執行；
 * 因此只放行白名單使用者，或格式符合 CONFIG.USER_ID_PATTERN 的 LINE 使用者 ID。
 * @param {*} userId
 * @return {boolean}
 */
function isAcceptableUserId(userId) {
	if (typeof userId !== 'string') return false;
	return CONFIG.ALLOWED_USERS.has(userId) || CONFIG.USER_ID_PATTERN.test(userId);
}

/**
 * @param {*} type - webhook 事件的 event.type 或 message.type
 * @return {boolean} 是否符合 CONFIG.EVENT_TYPE_PATTERN
 */
function isValidEventType(type) {
	return typeof type === 'string' && CONFIG.EVENT_TYPE_PATTERN.test(type);
}

/**
 * 產生要存入 Script Properties 的字串（格式與舊版相同：請求內容以 JSON 字串放在 `contents`）。
 * 超過 CONFIG.EVENT_MAX_BYTES 時，先從最後一個開始丟棄非白名單使用者的事件，不動白名單使用者的事件。
 * @param {Array<Object>} events
 * @return {string}
 */
function serializeCachedEvents(events) {
	const serialize = list => JSON.stringify({ contents: JSON.stringify({ events: list }) });
	let kept = events;
	let value = serialize(kept);

	while (getUtf8Length(value) > CONFIG.EVENT_MAX_BYTES) {
		const dropIndex = kept.map(event => CONFIG.ALLOWED_USERS.has(event.source.userId)).lastIndexOf(false);
		if (dropIndex === -1) break; // 只剩白名單使用者的事件：不再丟棄，照原樣存入
		kept = kept.filter((_, index) => index !== dropIndex);
		value = serialize(kept);
	}
	return value;
}

/**
 * @param {string} text
 * @return {number} 以 UTF-8 編碼時的位元組數
 */
function getUtf8Length(text) {
	let bytes = 0;
	for (let i = 0; i < text.length; i++) {
		const code = text.charCodeAt(i);
		if (code < 0x80) bytes += 1;
		else if (code < 0x800) bytes += 2;
		else if (code >= 0xD800 && code <= 0xDBFF) { bytes += 4; i++; } // 代理對（surrogate pair）：兩個 UTF-16 單位合為 4 位元組
		else bytes += 3;
	}
	return bytes;
}

/**
 * 若尚無 processCachedEvents 的 trigger 才建立
 */
function scheduleProcessCachedEvents() {
	scheduleTriggerIfMissing(CONFIG.PROCESS_EVENTS_HANDLER, CONFIG.TRIGGER_DELAY);
}

/**
 * 執行中斷時的保險機制：在領取逾時（CONFIG.CLAIM_TIMEOUT_MS）後執行，
 * 讓逾時或中斷的執行所領取的事件重新被處理。
 */
function scheduleRecoveryTrigger() {
	scheduleTriggerIfMissing(CONFIG.RECOVERY_HANDLER, CONFIG.CLAIM_TIMEOUT_MS + CONFIG.TRIGGER_DELAY);
}

/**
 * 補處理 trigger 的進入點：刪除自己的 trigger 後重新處理暫存事件
 */
function recoverCachedEvents() {
	cleanupTriggers(CONFIG.RECOVERY_HANDLER);
	processCachedEvents();
}

/**
 * 若尚無指定函式的 trigger 才建立
 * @param {string} handlerName - trigger 要執行的函式名稱
 * @param {number} delayMs - 建立後多久執行（毫秒）
 * @param {Array<Trigger>} [triggers] - 目前專案的 trigger；已取得時傳入，可省一次 ScriptApp 呼叫
 */
function scheduleTriggerIfMissing(handlerName, delayMs, triggers = ScriptApp.getProjectTriggers()) {
	const hasTrigger = triggers.some(trigger => trigger.getHandlerFunction() === handlerName);
	if (!hasTrigger) {
		createDelayedTrigger(handlerName, delayMs);
	}
}

/**
 * @param {string} handlerName - trigger 要執行的函式名稱
 * @param {number} delayMs - 建立後多久執行（毫秒）
 */
function createDelayedTrigger(handlerName, delayMs) {
	ScriptApp.newTrigger(handlerName).timeBased().after(delayMs).create();
}

/**
 * @param {Object} properties - Script Properties 的 key-value 對照
 * @return {string[]} 暫存事件的 key
 */
function getCachedEventKeys(properties) {
	return Object.keys(properties).filter(key => key.startsWith(CONFIG.EVENT_KEY_PREFIX));
}

/**
 * @param {string} raw - 儲存的屬性值
 * @return {{contents: string, claimedAt: (number|undefined)}}
 */
function parseCachedEvent(raw) {
	const stored = JSON.parse(raw);
	// 舊版存的是整個 doPost 事件物件
	if (stored.postData) return { contents: stored.postData.contents };
	return stored;
}

/**
 * @param {{claimedAt: (number|undefined)}} event
 * @param {number} now - 目前時間（epoch 毫秒）
 * @return {boolean} 是否仍有其他執行正在處理此事件
 */
function isClaimActive(event, now) {
	return Boolean(event.claimedAt) && now - event.claimedAt < CONFIG.CLAIM_TIMEOUT_MS;
}

/**
 * 領取沒有人在處理的暫存事件（從未被領取，或領取已超過 CONFIG.CLAIM_TIMEOUT_MS）。
 * 事件在處理完成前一直留在 Script Properties，所以執行中途中斷不會遺失事件；
 * 處理具冪等性（見 handleRecordCommand），重試不會重複記帳。
 * @return {Array<{key: string, raw: string}>}
 */
function claimCachedEvents() {
	return withScriptLock(() => {
		const scriptProperties = PropertiesService.getScriptProperties();
		const allProperties = scriptProperties.getProperties();
		const now = Date.now();
		const claimed = [];
		const claimUpdates = {};

		for (const key of getCachedEventKeys(allProperties)) {
			const raw = allProperties[key];
			let event = null;
			try {
				event = parseCachedEvent(raw);
			} catch (error) {
				// 無法解析的資料永遠無法處理；由 finally 一併交出，讓後續流程記錄日誌並刪除
			} finally {
				if (!event) claimed.push({ key, raw });
			}
			if (!event || isClaimActive(event, now)) continue;

			claimUpdates[key] = JSON.stringify({ ...event, claimedAt: now });
			claimed.push({ key, raw });
		}

		// 所有領取標記一次寫入，而不是每個事件寫一次
		if (Object.keys(claimUpdates).length > 0) scriptProperties.setProperties(claimUpdates, false);
		if (claimed.length > 0) scheduleRecoveryTrigger();
		return claimed;
	});
}

/**
 * 處理完成後：為現在可領取的事件排程下一輪，
 * 並依其他執行是否仍持有領取標記，決定保留或刪除補處理 trigger。
 */
function rescheduleAfterProcessing() {
	withScriptLock(() => {
		// 只取一次，下方重複使用（每次 ScriptApp.getProjectTriggers 都是一次服務呼叫）
		const triggers = ScriptApp.getProjectTriggers();
		cleanupTriggers(CONFIG.PROCESS_EVENTS_HANDLER, triggers);

		const allProperties = PropertiesService.getScriptProperties().getProperties();
		const now = Date.now();
		let claimable = 0;
		let inProgress = 0;
		for (const key of getCachedEventKeys(allProperties)) {
			let active = false;
			try {
				active = isClaimActive(parseCachedEvent(allProperties[key]), now);
			} catch (error) {
				// 無法解析的資料視為可領取，讓它被記錄並刪除
			} finally {
				if (active) inProgress++; else claimable++;
			}
		}

		// processCachedEvents 的 trigger 剛才都已刪除，所以直接建立，不必再檢查是否已存在
		if (claimable > 0) createDelayedTrigger(CONFIG.PROCESS_EVENTS_HANDLER, CONFIG.TRIGGER_DELAY);
		if (inProgress > 0) {
			scheduleTriggerIfMissing(CONFIG.RECOVERY_HANDLER, CONFIG.CLAIM_TIMEOUT_MS + CONFIG.TRIGGER_DELAY, triggers);
		} else {
			cleanupTriggers(CONFIG.RECOVERY_HANDLER, triggers);
		}
	});
}

/**
 * 處理暫存的事件（由 doPost 排程的 trigger 執行）
 */
function processCachedEvents() {
	try {
		const cachedEvents = claimCachedEvents();

		if (cachedEvents.length === 0) {
			// 事件已被其他執行領走時屬正常情況
			return;
		}

		// 處理所有已領取的事件（此處不持有鎖，doPost 才能維持回應速度）
		const scriptProperties = PropertiesService.getScriptProperties();
		for (const { key, raw } of cachedEvents) {
			try {
				const event = parseCachedEvent(raw);
				const body = JSON.parse(event.contents);
				handleEventsAsync(body);
			} catch (error) {
				writeLog(LEVEL.ERROR, 'main.gs:processCachedEvents', `Process Event ${key}`, 'FAILED', error);
			} finally {
				// 處理完（含處理失敗並已記錄日誌）才刪除，避免壞事件被反覆重試；
				// 若執行在此行之前中斷，事件仍留著，之後由補處理重新領取
				scriptProperties.deleteProperty(key);
			}
		}
	} catch (error) {
		writeLog(LEVEL.ERROR, 'main.gs:processCachedEvents', 'Process Events', 'FAILED', error);
	} finally {
		try {
			rescheduleAfterProcessing();
		} catch (error) {
			writeLog(LEVEL.ERROR, 'main.gs:processCachedEvents', 'Reschedule Trigger', 'FAILED', error);
		} finally {
			// 無需釋放的資源：這是本次執行的最後一步
		}
	}
}

/**
 * 依序處理一個請求內容中的所有事件
 * @param {Object} body - 請求內容（含 events 陣列）
 */
function handleEventsAsync(body) {
	try {
		const events = body.events;
		if (!Array.isArray(events)) {
			writeLog(LEVEL.ERROR, 'main.gs:handleEventsAsync', 'Validate Events', 'FAILED', {
				message: 'Events is not an array',
				events: events || 'undefined'
			});
			return;
		}

		// 這裡再檢查一次：舊版暫存的事件沒有經過驗證
		const validEvents = events.filter(event => isAcceptableUserId(event?.source?.userId));

		for (const event of validEvents) {
			// 每個事件各自攔截例外，某一個事件失敗不會跳過後面的事件
			try {
				handleSingleEvent(event);
			} catch (error) {
				writeLog(LEVEL.ERROR, 'main.gs:handleEventsAsync', `Handle Event ${event.type}`, 'FAILED', error);
			}
		}
	} catch (error) {
		writeLog(LEVEL.EMERGENCY, 'main.gs:handleEventsAsync', 'Handle Events', 'FAILED', error);
	} finally {
		// 無需釋放的資源：工作表在每次執行內快取，鎖由各自的呼叫端釋放
	}
}

/**
 * 處理單一事件：非白名單使用者寫入未授權紀錄工作表；白名單使用者的文字訊息交給 handleTextMessage
 * @param {Object} event - 已通過 isAcceptableUserId 檢查的事件
 */
function handleSingleEvent(event) {
	const userId = event.source.userId;

	if (!CONFIG.ALLOWED_USERS.has(userId)) {
		// 有未授權使用者要記錄時才開啟此工作表
		const illegalAccessSheet = getSheet(CONFIG.ILLEGAL_SHEET_NAME);
		if (!illegalAccessSheet) return;
		const userAction = getUserActionDescription(event);
		illegalAccessSheet.appendRow([formatTimestamp(new Date()), escapeFormula(userId), escapeFormula(userAction)]);
		return;
	}

	if (event.type === 'message' && event.message?.type === 'text') {
		handleTextMessage(event, userId);
	}
}

/**
 * 【未使用】僅保留作為參考。
 * Apps Script 的 doPost 事件物件沒有 `headers`，讀不到 `x-line-signature`，因此無法驗證簽章。
 * @param {string} body - 原始請求內容
 * @param {string} signature - x-line-signature 標頭
 * @return {boolean} 簽章是否相符
 */
function verifySignature(body, signature) {
	const hash = Utilities.computeHmacSha256Signature(body, CONFIG.CHANNEL_SECRET);
	return Utilities.base64Encode(hash) === signature;
}

/**
 * 依事件類型產生寫入未授權紀錄工作表的動作描述
 * @param {Object} event
 * @return {string} 動作描述
 */
function getUserActionDescription(event) {
	if (event.type === 'message') {
		const messageType = event.message?.type;
		if (messageType === 'text') {
			return `send: ${event.message.text || 'no text'}`;
		}
		return `send: ${messageType || 'unknown message type'}`;
	}
	return event.type || 'unknown event type';
}
