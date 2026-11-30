// ========== 檔案說明 ==========
// 全域設定。SHEET_ID、CHANNEL_ACCESS_TOKEN、CHANNEL_SECRET、ALLOWED_USERS 為佔位值，部署前需改成實際值。
// 工作表名稱與欄位對應請同步 README.md 的「Google sheet 架構」。
// =============================

const CONFIG = {
	// Google 試算表 ID
	SHEET_ID: 'YOUR_SHEET_ID_HERE',
	// 儲存記帳資料的工作表名稱
	RECORD_SHEET_NAME: 'Accounting',
	// 儲存每月統計的工作表名稱（不存在時自動建立）
	SUMMARY_SHEET_NAME: 'SummaryM',
	// 儲存訊息用量紀錄的工作表名稱
	USAGE_SHEET_NAME: 'Usage',
	// 儲存日誌的工作表名稱（不存在時自動建立）
	LOG_SHEET_NAME: 'Log',
	// 日誌單一欄位的最大字元數，超過會截斷（儲存格上限為 50,000）
	LOG_MAX_CELL_LENGTH: 10000,
	// 儲存未授權使用者存取紀錄的工作表名稱（有未授權事件時才會開啟）
	ILLEGAL_SHEET_NAME: 'Illegal',
	// 用量工作表中存放本月訊息數的儲存格位置（內容無效時改計算 A 欄中屬於本月的列數）
	FIELD_GET_CURRENT_USAGE_COUNT: 'A1',
	// LINE Messaging API 推播端點
	PUSH_URL: 'https://api.line.me/v2/bot/message/push',
	// LINE Messaging API 頻道存取權杖
	CHANNEL_ACCESS_TOKEN: 'YOUR_CHANNEL_ACCESS_TOKEN_HERE',
	// LINE 頻道密鑰（供 verifySignature 驗證 webhook 簽章；該函式目前未使用，見 main.gs）
	CHANNEL_SECRET: 'YOUR_CHANNEL_SECRET_HERE',
	// 允許使用 Bot 的 LINE 使用者 ID
	ALLOWED_USERS: new Set([
		'USER_ID_1',
	]),
	// 試算表日期格式化使用的時區
	TIMEZONE: 'Your_Timezone_Here',
	// 每月訊息用量上限（僅用於回覆顯示）
	MONTHLY_MESSAGE_LIMIT: 200,
	// webhook 事件排程處理前的等待時間（毫秒）
	TRIGGER_DELAY: 400,
	// 暫存 webhook 事件在 Script Properties 中使用的鍵名前綴
	EVENT_KEY_PREFIX: 'EVENT_',
	// 等待腳本鎖的最長時間（毫秒）
	LOCK_TIMEOUT_MS: 30000,
	// doPost 等待腳本鎖的最長時間（毫秒）；webhook 須在 2 秒內回應，取不到鎖就改走無鎖排程（事件已先存入，不會遺失）
	DO_POST_LOCK_TIMEOUT_MS: 1000,
	// 事件被領取後，超過此時間仍未處理完就視為執行中斷並重新領取（毫秒，需大於 Apps Script 單次執行上限 6 分鐘）
	CLAIM_TIMEOUT_MS: 420000,
	// 處理暫存 webhook 事件的 Apps Script 函式名稱
	PROCESS_EVENTS_HANDLER: 'processCachedEvents',
	// 單一暫存事件（Script Properties 單一值上限 9KB）的 UTF-8 位元組上限，預留 claimedAt 等欄位的空間
	EVENT_MAX_BYTES: 8500,
	// 可接受的 LINE 使用者 ID 格式（U + 32 位小寫十六進位）；非白名單使用者須符合，不符的事件直接丟棄，避免惡意內容寫入試算表
	USER_ID_PATTERN: /^U[0-9a-f]{32}$/,
	// webhook 事件類型（event.type、message.type）可接受的格式；不符的事件直接丟棄
	EVENT_TYPE_PATTERN: /^[A-Za-z]{1,30}$/,
	// 單一 webhook 請求最多暫存幾個未授權使用者的事件（只用於寫入未授權紀錄工作表）
	MAX_UNAUTHORIZED_EVENTS_PER_REQUEST: 5,
	// 暫存未授權使用者訊息文字時保留的字元數
	UNAUTHORIZED_TEXT_MAX_LENGTH: 100,
	// 執行中斷後補處理暫存事件的 Apps Script 函式名稱
	RECOVERY_HANDLER: 'recoverCachedEvents',
	// 記帳工作表中存放 LINE 訊息 ID 的欄位（1 = A 欄，7 = G 欄），用來避免重複記帳
	MESSAGE_ID_COLUMN: 7,
	// 查重複記帳時只檢查最後幾列（重複來自重送或執行中斷後補處理，都發生在剛寫入的列附近），避免每次記帳都讀整欄
	DUPLICATE_CHECK_ROWS: 120,
	// 讀取記帳資料的欄數（A–D：時間、金額、說明、分類），不讀取 MESSAGE_ID_COLUMN 等其他欄
	RECORD_DATA_COLUMNS: 4,
	// 訊息 ID 的前綴，避免純數字 ID 被試算表轉成數字而失去精度
	MESSAGE_ID_PREFIX: 'LINE:',
	// 本月趨勢比較指令（不分大小寫）
	TREND_COMMAND: ':trend',
	// 前後半月平均日支出的變動在此比例內時視為持平
	TREND_FLAT_THRESHOLD: 0.1,
	// 未指定分類的記帳在統計報表中顯示的名稱
	UNCATEGORIZED_LABEL: '未分類',
	// 每週統計與趨勢判斷使用的分段天數（依每月日期切分：1–7 日、8–14 日……，不是依星期幾）
	DAYS_PER_WEEK: 7,
	// 每日記帳提醒訊息的內容（含常用分類範例）
	REMINDER_TEXT: '✏️ 今天記帳了沒？\n\n🥬 @食｜菜市場、早/中/晚餐、全聯、水果\n💊 @醫藥｜掛號、拿藥、保健品\n👕 @衣｜買/改衣服\n🏠 @住｜1F瓦斯、北健電視、衛生紙日用品\n🚌 @行｜台鐵/高鐵\n⛽ @行-汽機車｜加油/機油、保險、停車、罰單\n✈️ @玩｜出遊、聚會\n🏃 @運動｜太鼓、學費、游泳\n📦 @其他｜拜拜、訂報紙、卡儲值',
	// LINE 單則文字訊息的字元上限（超過會被 API 以 400 拒絕）
	LINE_TEXT_MAX_LENGTH: 5000
};
