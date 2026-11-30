/**
 * POST request handler (LINE webhook)
 * @param {Object} e - event
 * @return {TextOutput} HTTP response
 */
function doPost(e) {
	try {
		// Validate request structure
		if (!e || !e.postData || !e.postData.contents) {
			writeLog(LEVEL.ERROR, `${CONFIG.PROGRAM_NAME}:doPost`, 'Validate Request', 'Missing postData or contents');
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

		// Save the event data to PropertiesService for later processing
		const eventKey = `${CONFIG.EVENT_KEY_PREFIX}${Utilities.getUuid()}`;
		PropertiesService.getScriptProperties().setProperty(eventKey, JSON.stringify(e));
		scheduleProcessCachedEvents();

		return ContentService.createTextOutput('OK');
	} catch (error) {
		writeLog(LEVEL.EMERGENCY, `${CONFIG.PROGRAM_NAME}:doPost`, 'Respond', error);
		return ContentService.createTextOutput('Error');
	}
}

/**
 * Create a trigger for processCachedEvents only if none exists
 */
function scheduleProcessCachedEvents() {
	const hasTrigger = ScriptApp.getProjectTriggers()
		.some(trigger => trigger.getHandlerFunction() === CONFIG.PROCESS_EVENTS_HANDLER);
	if (!hasTrigger) {
		ScriptApp.newTrigger(CONFIG.PROCESS_EVENTS_HANDLER).timeBased().after(CONFIG.TRIGGER_DELAY).create();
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
 * Handle cached events (Triggered by doPost)
 */
function processCachedEvents() {
	try {
		const scriptProperties = PropertiesService.getScriptProperties();
		const allProperties = scriptProperties.getProperties();
		const eventKeys = getCachedEventKeys(allProperties);

		if (eventKeys.length === 0) {
			writeLog(LEVEL.ERROR, `${CONFIG.PROGRAM_NAME}:processCachedEvents`, 'Get Data From Properties', 'No cached events found in script properties');
			return;
		}

		// Process all cached events
		for (const eventKey of eventKeys) {
			try {
				const event = JSON.parse(allProperties[eventKey]);
				const body = JSON.parse(event.postData.contents);
				handleEventsAsync(body);
			} catch (error) {
				writeLog(LEVEL.ERROR, `${CONFIG.PROGRAM_NAME}:processCachedEvents`, `Process Event ${eventKey}`, error);
			}
			scriptProperties.deleteProperty(eventKey);
		}
	} catch (error) {
		writeLog(LEVEL.ERROR, `${CONFIG.PROGRAM_NAME}:processCachedEvents`, 'Process Events', error);
	} finally {
		// Replace the current trigger; events added during processing need a new one
		cleanupTriggers(CONFIG.PROCESS_EVENTS_HANDLER);
		if (getCachedEventKeys(PropertiesService.getScriptProperties().getProperties()).length > 0) {
			scheduleProcessCachedEvents();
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
			writeLog(LEVEL.ERROR, `${CONFIG.PROGRAM_NAME}:handleEventsAsync`, 'Validate Events', {
				message: 'Events is not an array',
				events: events || 'undefined'
			});
			return;
		}

		const validEvents = events.filter(event => event?.source?.userId);
		const illegalAccessSheet = getSheet(CONFIG.ILLEGAL_SHEET_NAME);

		for (const event of validEvents) {
			const userId = event.source.userId;

			if (!CONFIG.ALLOWED_USERS.has(userId)) {
				if (!illegalAccessSheet) { continue; }
				const userAction = getUserActionDescription(event);
				illegalAccessSheet.appendRow([formatTimestamp(new Date()), userId, userAction]);
				writeLog(LEVEL.INFO, `${CONFIG.PROGRAM_NAME}:handleEventsAsync`, 'Log Illegal Access', { userId: userId, requestType: userAction });
				continue;
			}

			if (event.type === 'message' && event.message?.type === 'text') {
				handleTextMessage(event, userId);
			}
		}
	} catch (error) {
		writeLog(LEVEL.EMERGENCY, `${CONFIG.PROGRAM_NAME}:handleEventsAsync`, 'Handle Events', error);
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
