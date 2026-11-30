/**
 * POST request handler (LINE webhook)
 * @param {Object} e - event
 * @return {TextOutput} HTTP response
 */
function doPost(e) {
	try {
		// Validate request structure
		if (!e || !e.postData || !e.postData.contents) {
			writeLog(LEVEL.ERROR, `${CONFIG.PROGRAM_NAME}:doPost`, 'Validate Request', 'FAILED', 'Missing postData or contents');
			return ContentService.createTextOutput('Invalid Request');
		}

		// Signature verification is skipped: Apps Script does not expose request headers (see verifySignature).
		// Requests from users outside CONFIG.ALLOWED_USERS are only logged in handleEventsAsync.
		// // Verify LINE signature
		// const signature = e.headers['x-line-signature'];
		// if (!verifySignature(e.postData.contents, signature)) {
		// 	writeLog(LEVEL.WARN, `${CONFIG.PROGRAM_NAME}:doPost`, 'Verify Signature', 'Signature verification failed');
		// 	return ContentService.createTextOutput('Invalid Signature');
		// }

		// Save only the request body (a property value is limited to 9KB) for later processing.
		// The write needs no lock: every event has its own unique key, so the event is stored even if the lock below times out.
		const eventKey = `${CONFIG.EVENT_KEY_PREFIX}${Utilities.getUuid()}`;
		PropertiesService.getScriptProperties().setProperty(eventKey, JSON.stringify({ contents: e.postData.contents }));
		let scheduled = false;
		try {
			// Lock so that the trigger check-then-create cannot interleave with another request
			withScriptLock(scheduleProcessCachedEvents);
			scheduled = true;
		} catch (lockError) {
			writeLog(LEVEL.WARN, `${CONFIG.PROGRAM_NAME}:doPost`, 'Schedule Without Lock', 'FAILED', lockError);
		} finally {
			// An extra trigger is harmless (events are claimed atomically), a missing one would leave the event unprocessed
			if (!scheduled) scheduleProcessCachedEvents();
		}

		return ContentService.createTextOutput('OK');
	} catch (error) {
		writeLog(LEVEL.EMERGENCY, `${CONFIG.PROGRAM_NAME}:doPost`, 'Respond', 'FAILED', error);
		return ContentService.createTextOutput('Error');
	} finally {
		// Nothing to release: the response is returned by the try/catch above
	}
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
 */
function scheduleTriggerIfMissing(handlerName, delayMs) {
	const hasTrigger = ScriptApp.getProjectTriggers()
		.some(trigger => trigger.getHandlerFunction() === handlerName);
	if (!hasTrigger) {
		ScriptApp.newTrigger(handlerName).timeBased().after(delayMs).create();
	}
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

			scriptProperties.setProperty(key, JSON.stringify({ ...event, claimedAt: now }));
			claimed.push({ key, raw });
		}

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
		cleanupTriggers(CONFIG.PROCESS_EVENTS_HANDLER);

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

		if (claimable > 0) scheduleProcessCachedEvents();
		if (inProgress > 0) scheduleRecoveryTrigger(); else cleanupTriggers(CONFIG.RECOVERY_HANDLER);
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
			writeLog(LEVEL.INFO, `${CONFIG.PROGRAM_NAME}:processCachedEvents`, 'Get Data From Properties', 'SUCCESS', 'No claimable cached events found in script properties');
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
				writeLog(LEVEL.ERROR, `${CONFIG.PROGRAM_NAME}:processCachedEvents`, `Process Event ${key}`, 'FAILED', error);
			} finally {
				// Removed only after processing; if the execution dies before this line the event is retried
				scriptProperties.deleteProperty(key);
			}
		}
	} catch (error) {
		writeLog(LEVEL.ERROR, `${CONFIG.PROGRAM_NAME}:processCachedEvents`, 'Process Events', 'FAILED', error);
	} finally {
		try {
			rescheduleAfterProcessing();
		} catch (error) {
			writeLog(LEVEL.ERROR, `${CONFIG.PROGRAM_NAME}:processCachedEvents`, 'Reschedule Trigger', 'FAILED', error);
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
			writeLog(LEVEL.ERROR, `${CONFIG.PROGRAM_NAME}:handleEventsAsync`, 'Validate Events', 'FAILED', {
				message: 'Events is not an array',
				events: events || 'undefined'
			});
			return;
		}

		const validEvents = events.filter(event => event?.source?.userId);

		for (const event of validEvents) {
			const userId = event.source.userId;

			if (!CONFIG.ALLOWED_USERS.has(userId)) {
				// Only opened when there is an unauthorized user to record
				const illegalAccessSheet = getSheet(CONFIG.ILLEGAL_SHEET_NAME);
				if (!illegalAccessSheet) { continue; }
				const userAction = getUserActionDescription(event);
				illegalAccessSheet.appendRow([formatTimestamp(new Date()), userId, userAction]);
				writeLog(LEVEL.INFO, `${CONFIG.PROGRAM_NAME}:handleEventsAsync`, 'Log Illegal Access', 'SUCCESS', { userId: userId, requestType: userAction });
				continue;
			}

			if (event.type === 'message' && event.message?.type === 'text') {
				handleTextMessage(event, userId);
			}
		}
	} catch (error) {
		writeLog(LEVEL.EMERGENCY, `${CONFIG.PROGRAM_NAME}:handleEventsAsync`, 'Handle Events', 'FAILED', error);
	} finally {
		// Nothing to release: sheets are cached per execution and locks are released by their own callers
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
