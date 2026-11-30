# Release Notes

## 更版紀錄

### 20261130

#### 新增
- 統計查詢改為 `:` 開頭 + 日期（`:2025`、`:2025/06`、`:2025-06`、`:202506`、`:2025/06/29`、`:2025-06-29`、`:20250629`），移除舊指令 `:0`、`:-1`、`:-7`、`:{月}`
- 月度報表（顯示：總支出、記帳次數、日均消費、最高/最低單筆、分類統計、每週支出、趨勢分析）
    - 趨勢判斷比「前後半月的平均日支出」，不完整的週（29–31 日、進行中月份最後一週）不與完整週直接比較避免誤報「下降」
- 年度報表（顯示：總支出、記帳次數、月均消費、最高單筆、分類統計、月度分解）
- `:trend` 趨勢比較（本月 vs 上月、本月 vs 去年同月、年度累計）
    - 同期比較（本月 1 日到今天 vs 上月、去年同月的同一段天數），避免月初拿「本月累計」對「上月整月」而一律顯示大幅下降；整月總額附在後面供參考
    - 指令不分大小寫（`:TREND`、`:Trend` 也可使用）
- 輸入 `{類別}` 得到歷年該類別的花費總金額與各年度分解

#### 變更
- 未指定分類的記帳在報表中改顯示 `Uncategorized`（`CONFIG.UNCATEGORIZED_LABEL`）
- 每日記帳提醒的內容移到 `CONFIG.REMINDER_TEXT`（原本寫死在 `job.gs` 的 `notifyToRecord`）

#### 修正
- 記帳可靠性
    - 記帳不漏也不重複：以 `LockService` 保護事件領取與 trigger 排程；事件處理完才刪除，執行逾時/中斷時由 `recoverCachedEvents` 補處理
    - 每筆記帳先在記帳工作表（`CONFIG.RECORD_SHEET_NAME`）的 `MESSAGE_ID_COLUMN` 欄寫入 `LINE:{message.id}` 再寫入資料，重跑時沿用同一列（缺資料則補寫），不會重複新增
    - webhook 暫存只存 request body（Script Properties 單一值上限約 9KB）；取不到鎖時仍會儲存事件並排程
    - `handleEventsAsync` 未定義變數 `userSend`、`replyText` 未定義變數 `result`；非白名單使用者不再中斷後續事件處理；每個事件各自攔截例外（`handleSingleEvent`），單一事件失敗不會跳過同批後面的事件
- 輸入處理
    - 金額為 0 的記帳（如 `0 test`）不再被記錄，改回覆錯誤訊息，避免成為最低單筆
    - 金額過大（如 400 位數，解析結果為 `Infinity`）的記帳不再被記錄，改回覆錯誤訊息
    - 記帳成功回覆的 `Category` 後面改用半形冒號，與其他欄位一致
    - 說明與分類以純文字寫入並在讀取時轉成字串，純數字分類（如 `2025`、`007`）不再導致分類查詢失敗；`=` 開頭的說明不會被當成公式
- webhook
    - `doPost` 不再讀取 `e.headers`（Apps Script 的事件物件沒有 `headers`，讀取會丟例外導致所有 webhook 失敗）；`verifySignature` 保留但標註未使用
- LINE 回覆與推播
    - LINE 推播加上 `muteHttpExceptions`，4xx/5xx 時可記錄回應狀態碼與 LINE 回傳的錯誤內容（原本只會丟出例外，原因遺失）
    - 回覆超過 LINE 單則文字上限（5000 字元）時改為截斷並標示，原本會被 LINE API 以 400 拒絕而使用者收不到回覆
- 統計與報表
    - 本月訊息數統計（`getCurrentMonthMessageCount`）改以 `CONFIG.TIMEZONE` 判斷年月，與記帳與報表一致；略過空白或無效的時間欄
    - `getDaysInMonth` 改用 UTC 運算，不受 Script 時區影響
    - 月報與年報的分類統計改為不分大小寫合併（與分類查詢一致），顯示第一筆紀錄的寫法
    - `formatChange` 先四捨五入到分再比較，浮點誤差不再顯示 `+0 (+0.0%)` 或 `-0`
- 日誌
    - 日誌改寫入試算表 `Log` 工作表（每筆一列，append 不再讀寫整個檔案；不存在時自動建立）、時區改用 `CONFIG.TIMEZONE`、移除未使用的 `LOG_FILE_ID`
    - `writeLog` 寫入失敗只輸出 console，不再丟出例外中斷呼叫端
    - `getSheet` 開啟工作表失敗時把錯誤物件傳給 `writeLog`（原本只記工作表名稱，失敗原因遺失）
    - `writeLog` 呼叫補上 `state` 參數（`log.gs` 簽名為 `level, programName, action, state, info`，原本少傳一個，錯誤物件被當成 `state`、`info` 變成 `undefined`，錯誤訊息與 stack 不會被記錄）

#### 安全性
- `doPost` 沒有簽章驗證，未授權請求的 `userId`、`event.type` 會原樣寫入未授權紀錄工作表（`CONFIG.ILLEGAL_SHEET_NAME`），`=` 開頭的內容會被當成公式執行（可用 `IMPORTDATA` 等函式外送同試算表的記帳資料）。改為：
    - `userId` 須是白名單使用者或符合 `CONFIG.USER_ID_PATTERN`、`event.type` 須符合 `CONFIG.EVENT_TYPE_PATTERN`，不符的事件在 `buildEventsToCache` 丟棄
    - `handleEventsAsync` 讀取時再檢查一次（涵蓋舊版已暫存的事件）
    - 寫入前以 `escapeFormula` 加上 `'` 前綴

#### 效能
- `doPost` 取鎖的等待時間由 30 秒縮短為 `CONFIG.DO_POST_LOCK_TIMEOUT_MS`（1 秒）
    - 原因：鎖被記帳寫入或事件領取佔用時，webhook 會等到超過 LINE 的 2 秒逾時
    - 現在取不到鎖就改走既有的無鎖排程（事件已先存入 Script Properties，不會遺失；多建一個 trigger 無害）
    - `withScriptLock` 新增可選的 `timeoutMs` 參數，其他呼叫端維持 30 秒
- 同一次執行內快取試算表與工作表（原本一則記帳訊息會 `openById` 4 次，現在 1 次）
- 未授權紀錄工作表改為有未授權使用者時才開啟
- `parseRecord` 不再重複 `normalizeText`
- `findRecordRow` 只讀最後 `CONFIG.DUPLICATE_CHECK_ROWS` 列；`loadRecords` 只讀 A–D 四欄

#### 重構
- 拆分為 `config.gs`、`main.gs`、`handlers.gs`、`stats.gs`、`line.gs`、`utils.gs`、`log.gs`

### 20260131
（未記錄）

### 20250629
（未記錄）

---

## 未來項目

### 功能
- 可以指定時間輸入 `{年月日} 金額 說明 @分類`，來記錄忘記填寫的非當日支出
- 可以刪除誤填的紀錄，根據 LINE 回覆訊息上的 `#id`，以輸入 `刪除#id` 來移除某一筆（如果紀錄有被動到怎麼辦？）
- 可以有收入，金額前面用 `+` 代表收入；`-` 代表支出
- 月度報表：顯示消費分析

### 修正
- 連續輸入多筆紀錄請求時，會有部分紀錄沒有被寫入

### 效能優化
- 能提早回復訊息就提前
- 改寫法：計算結果存入資料庫後重複使用
    - 計算某個月資料後，把結果存到資料庫，之後再查詢同一個月就直接取出，而不是重新計算；資料有更新時，刪除資料庫對應月份的資料
    - 計算某個類別的歷年資料後，把結果存到資料庫，之後再查詢同一個類別的歷年資料就直接取出；資料有更新時，刪除資料庫對應月份的資料
