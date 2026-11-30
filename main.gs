/**
 * POST request handler (LINE webhook)
 * @param {Object} e - event
 * @return {TextOutput} HTTP response
 */
function doPost(e) {
	try {
		// Validate request structure
		if (!e || !e.postData || !e.postData.contents) {
			writeLog(LEVEL.ERROR, 'main.gs:doPost', 'Validate Request', 'FAILED', 'Missing postData or contents');
			return ContentService.createTextOutput('Invalid Request');
		}

		// Signature verification is skipped: Apps Script does not expose request headers (see verifySignature).
		// Requests from users outside CONFIG.ALLOWED_USERS are only logged in handleEventsAsync.
		// // Verify LINE signature
		// const signature = e.headers['x-line-signature'];
		// if (!verifySignature(e.postData.contents, signature)) {
		// 	writeLog(LEVEL.WARN, 'main.gs:doPost', 'Verify Signature', 'Signature verification failed');
		// 	return ContentService.createTextOutput('Invalid Signature');
		// }

		// Save only the fields the handlers use (a property value is limited to 9KB) for later processing.
		// Requests without a usable event (e.g. the "Verify" request of the LINE console) store nothing and create no trigger.
		const events = buildEventsToCache(JSON.parse(e.postData.contents));
		if (events.length === 0) {
			return ContentService.createTextOutput('OK');
		}

		// The write needs no lock: every event has its own unique key, so the event is stored even if the lock below times out.
		const eventKey = `${CONFIG.EVENT_KEY_PREFIX}${Utilities.getUuid()}`;
		PropertiesService.getScriptProperties().setProperty(eventKey, serializeCachedEvents(events));
		let scheduled = false;
		try {
			// Lock so that the trigger check-then-create cannot interleave with another request.
			// Short wait: the lock can be held by a record write or a claim, and the webhook must answer within 2 seconds.
			withScriptLock(scheduleProcessCachedEvents, CONFIG.DO_POST_LOCK_TIMEOUT_MS);
			scheduled = true;
		} catch (lockError) {
			writeLog(LEVEL.WARN, 'main.gs:doPost', 'Schedule Without Lock', 'FAILED', lockError);
		} finally {
			// An extra trigger is harmless (events are claimed atomically), a missing one would leave the event unprocessed
			if (!scheduled) scheduleProcessCachedEvents();
		}

		return ContentService.createTextOutput('OK');
	} catch (error) {
		writeLog(LEVEL.EMERGENCY, 'main.gs:doPost', 'Respond', 'FAILED', error);
		return ContentService.createTextOutput('Error');
	} finally {
		// Nothing to release: the response is returned by the try/catch above
	}
}

/**
 * Reduce webhook events to the fields handleEventsAsync uses. Without signature verification anyone can post to
 * doPost, so what is stored is bounded: unauthorized users only get a short text and at most
 * CONFIG.MAX_UNAUTHORIZED_EVENTS_PER_REQUEST events (they are only written to the Illegal sheet).
 * @param {Object} body - parsed request body
 * @return {Array<Object>}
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
 * Without signature verification the userId is attacker-controlled and ends up in a spreadsheet cell (Illegal sheet),
 * where a value starting with "=" would be evaluated as a formula. Only allowed users or well-formed LINE IDs pass.
 * @param {*} userId
 * @return {boolean}
 */
function isAcceptableUserId(userId) {
	if (typeof userId !== 'string') return false;
	return CONFIG.ALLOWED_USERS.has(userId) || CONFIG.USER_ID_PATTERN.test(userId);
}

/**
 * @param {*} type - event.type or message.type of a webhook event
 * @return {boolean}
 */
function isValidEventType(type) {
	return typeof type === 'string' && CONFIG.EVENT_TYPE_PATTERN.test(type);
}

/**
 * Value stored in script properties (same format as before: the body is kept as a JSON string in `contents`).
 * When it would exceed CONFIG.EVENT_MAX_BYTES, unauthorized users' events are dropped (last first) before anything else.
 * @param {Array<Object>} events
 * @return {string}
 */
function serializeCachedEvents(events) {
	const serialize = list => JSON.stringify({ contents: JSON.stringify({ events: list }) });
	let kept = events;
	let value = serialize(kept);

	while (getUtf8Length(value) > CONFIG.EVENT_MAX_BYTES) {
		const dropIndex = kept.map(event => CONFIG.ALLOWED_USERS.has(event.source.userId)).lastIndexOf(false);
		if (dropIndex === -1) break; // only authorized events left: store as is
		kept = kept.filter((_, index) => index !== dropIndex);
		value = serialize(kept);
	}
	return value;
}

/**
 * @param {string} text
 * @return {number} size in bytes when encoded as UTF-8
 */
function getUtf8Length(text) {
	let bytes = 0;
	for (let i = 0; i < text.length; i++) {
		const code = text.charCodeAt(i);
		if (code < 0x80) bytes += 1;
		else if (code < 0x800) bytes += 2;
		else if (code >= 0xD800 && code <= 0xDBFF) { bytes += 4; i++; } // surrogate pair
		else bytes += 3;
	}
	return bytes;
}

/**
 * Create a trigger for processCachedEvents only if none exists
 */
function scheduleProcessCachedEvents() {
	scheduleTriggerIfMissing(CONFIG.PROCESS_EVENTS_HANDLER, CONFIG.TRIGGER_DELAY);
}

/**
 * Safety net for crashed executions: runs after the claim timeout so events claimed by an
 * execution that timed out or died are picked up again.
 */
function scheduleRecoveryTrigger() {
	scheduleTriggerIfMissing(CONFIG.RECOVERY_HANDLER, CONFIG.CLAIM_TIMEOUT_MS + CONFIG.TRIGGER_DELAY);
}

/**
 * Trigger entry point of the recovery safety net
 */
function recoverCachedEvents() {
	cleanupTriggers(CONFIG.RECOVERY_HANDLER);
	processCachedEvents();
}

/**
 * @param {string} handlerName
 * @param {number} delayMs
 * @param {Array<Trigger>} [triggers] - current project triggers; pass them when already fetched to save a ScriptApp call
 */
function scheduleTriggerIfMissing(handlerName, delayMs, triggers = ScriptApp.getProjectTriggers()) {
	const hasTrigger = triggers.some(trigger => trigger.getHandlerFunction() === handlerName);
	if (!hasTrigger) {
		createDelayedTrigger(handlerName, delayMs);
	}
}

/**
 * @param {string} handlerName
 * @param {number} delayMs
 */
function createDelayedTrigger(handlerName, delayMs) {
	ScriptApp.newTrigger(handlerName).timeBased().after(delayMs).create();
}

/**
 * @param {Object} properties - script properties key-value map
 * @return {string[]} keys of cached events
 */
function getCachedEventKeys(properties) {
	return Object.keys(properties).filter(key => key.startsWith(CONFIG.EVENT_KEY_PREFIX));
}

/**
 * @param {string} raw - stored property value
 * @return {{contents: string, claimedAt: (number|undefined)}}
 */
function parseCachedEvent(raw) {
	const stored = JSON.parse(raw);
	// Events stored by older versions hold the whole doPost event object
	if (stored.postData) return { contents: stored.postData.contents };
	return stored;
}

/**
 * @param {{claimedAt: (number|undefined)}} event
 * @param {number} now - epoch milliseconds
 * @return {boolean} true when another execution is still working on the event
 */
function isClaimActive(event, now) {
	return Boolean(event.claimedAt) && now - event.claimedAt < CONFIG.CLAIM_TIMEOUT_MS;
}

/**
 * Take the cached events that nobody is working on (never claimed, or claimed longer than CLAIM_TIMEOUT_MS ago).
 * Events stay in script properties until they are processed, so an execution that dies midway
 * does not lose them; processing is idempotent (see handleRecordCommand), so the retry cannot duplicate a record.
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
				// Unreadable data can never be processed; the finally block hands it over so it is logged and removed
			} finally {
				if (!event) claimed.push({ key, raw });
			}
			if (!event || isClaimActive(event, now)) continue;

			claimUpdates[key] = JSON.stringify({ ...event, claimedAt: now });
			claimed.push({ key, raw });
		}

		// One write for all claims instead of one per event
		if (Object.keys(claimUpdates).length > 0) scriptProperties.setProperties(claimUpdates, false);
		if (claimed.length > 0) scheduleRecoveryTrigger();
		return claimed;
	});
}

/**
 * After processing: schedule another run for events that can be claimed now,
 * and keep (or drop) the recovery trigger depending on whether other executions still hold claims.
 */
function rescheduleAfterProcessing() {
	withScriptLock(() => {
		// Listed once and reused below (each ScriptApp.getProjectTriggers call is a service call)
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
				// Unreadable data is claimable so that it gets logged and removed
			} finally {
				if (active) inProgress++; else claimable++;
			}
		}

		// Every processCachedEvents trigger was just deleted, so one is created without checking for an existing one
		if (claimable > 0) createDelayedTrigger(CONFIG.PROCESS_EVENTS_HANDLER, CONFIG.TRIGGER_DELAY);
		if (inProgress > 0) {
			scheduleTriggerIfMissing(CONFIG.RECOVERY_HANDLER, CONFIG.CLAIM_TIMEOUT_MS + CONFIG.TRIGGER_DELAY, triggers);
		} else {
			cleanupTriggers(CONFIG.RECOVERY_HANDLER, triggers);
		}
	});
}

/**
 * Handle cached events (Triggered by doPost)
 */
function processCachedEvents() {
	try {
		const cachedEvents = claimCachedEvents();

		if (cachedEvents.length === 0) {
			// Normal when another execution already took the events
			return;
		}

		// Process all claimed events (the lock is not held here, doPost stays responsive)
		const scriptProperties = PropertiesService.getScriptProperties();
		for (const { key, raw } of cachedEvents) {
			try {
				const event = parseCachedEvent(raw);
				const body = JSON.parse(event.contents);
				handleEventsAsync(body);
			} catch (error) {
				writeLog(LEVEL.ERROR, 'main.gs:processCachedEvents', `Process Event ${key}`, 'FAILED', error);
			} finally {
				// Removed only after processing; if the execution dies before this line the event is retried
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
			// Nothing to release: this is the last step of the execution
		}
	}
}

/**
 * @param {Object} body - request body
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

		// Checked again here: events cached by an older version were stored without validation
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
 * UNUSED: kept for reference only.
 * The doPost event object of Apps Script has no `headers` field, so `x-line-signature` cannot be read and the signature cannot be verified.
 * @param {string} body - raw request body
 * @param {string} signature - x-line-signature header
 * @return {boolean}
 */
function verifySignature(body, signature) {
	const hash = Utilities.computeHmacSha256Signature(body, CONFIG.CHANNEL_SECRET);
	return Utilities.base64Encode(hash) === signature;
}

/**
 * Get user action description based on event type
 * @param {Object} event
 * @return {string} action description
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
