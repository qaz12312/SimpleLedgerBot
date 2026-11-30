// ========== 檔案說明 ==========
// 只由使用者在 Apps Script 編輯器手動執行的函式（不會被 webhook 或觸發器呼叫）。
//   backfillMonthlySummary：把記帳工作表中所有已結束月份的統計補寫到 CONFIG.SUMMARY_SHEET_NAME
// =============================

/**
 * 補寫歷史月份統計：每個有記帳紀錄、且早於本月的月份寫入一列（已存在的月份會被覆蓋）。
 * 本月尚未結束，不寫入；之後由 checkAndSendLineMessage 每月補寫前一個月。
 */
function backfillMonthlySummary() {
  const programName = 'userManual.gs:backfillMonthlySummary';
  try {
    const sheet = getSheet(CONFIG.RECORD_SHEET_NAME);
    if (!sheet) {
      writeLog(LEVEL.ERROR, programName, '補寫每月統計', '失敗', '無法存取記帳工作表');
      return;
    }

    const records = loadRecords(sheet);
    const { year: nowYear, month: nowMonth } = toDateParts(new Date());
    const currentIndex = nowYear * 12 + nowMonth;

    // 以 year * 12 + month 當作月份序號，去重後由舊到新處理
    const monthIndexes = Array.from(new Set(records.map(r => r.year * 12 + r.month)))
      .filter(index => index < currentIndex)
      .sort((a, b) => a - b);

    const months = monthIndexes.map(index => {
      const year = Math.floor((index - 1) / 12);
      return { year, month: index - year * 12 };
    });
    writeMonthlySummaries(records, months);
    writeLog(LEVEL.INFO, programName, '補寫每月統計', '完成', `共 ${months.length} 個月`);
  } catch (error) {
    writeLog(LEVEL.EMERGENCY, programName, '補寫每月統計', '失敗', error);
  }
}
