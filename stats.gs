// ========== 檔案說明 ==========
// 統計與報表：從記帳工作表讀取紀錄，產生日明細、月報、年報、趨勢比較與分類歷年統計。
// 報表文字為 LINE 回覆內容（繁體中文）；所有年月日皆以 CONFIG.TIMEZONE 判斷。
// =============================

/**
 * 讀取工作表中的所有記帳紀錄（略過標題列）
 * @param {Sheet} sheet - 記帳工作表
 * @return {Array<{year: number, month: number, day: number, amount: number, desc: string, category: string}>}
 */
function loadRecords(sheet) {
	const lastRow = sheet.getLastRow();
	if (lastRow < 2) return [];

	// 只讀 A–D 欄：統計不需要訊息 ID 欄（及其右邊的任何欄位）
	const rows = sheet.getRange(2, 1, lastRow - 1, CONFIG.RECORD_DATA_COLUMNS).getValues();
	const records = [];
	for (const [timestamp, amount, desc, category] of rows) {
		if (!timestamp) continue;
		const date = new Date(timestamp);
		if (isNaN(date.getTime())) continue;
		records.push({
			...toDateParts(date),
			amount: parseFloat(amount) || 0,
			// 試算表會把純數字文字（如 "2025"）轉成數字；這裡統一轉回字串
			desc: String(desc ?? ''),
			category: String(category ?? '')
		});
	}
	return records;
}

/**
 * 彙總一批紀錄：總額、筆數、最高/最低單筆與分類統計
 * @param {Array} records
 * @return {{total: number, count: number, max: Object|null, min: Object|null, categories: Array<[string, number]>}}
 * categories 依金額由大到小排序。分類名稱不分大小寫合併（與分類查詢一致），顯示第一筆紀錄的寫法。
 */
function summarizeRecords(records) {
	const categoryTotals = new Map(); // 小寫名稱 -> {label, amount}
	let total = 0;
	let max = null;
	let min = null;

	for (const record of records) {
		total += record.amount;
		if (!max || record.amount > max.amount) max = record;
		if (!min || record.amount < min.amount) min = record;

		const category = record.category || CONFIG.UNCATEGORIZED_LABEL;
		const key = category.toLowerCase();
		const entry = categoryTotals.get(key) || { label: category, amount: 0 };
		entry.amount += record.amount;
		categoryTotals.set(key, entry);
	}

	const categories = Array.from(categoryTotals.values())
		.map(({ label, amount }) => [label, amount])
		.sort((a, b) => b[1] - a[1]);
	return { total, count: records.length, max, min, categories };
}

/**
 * @param {Array} records
 * @return {number} 金額總和
 */
function sumAmount(records) {
	return records.reduce((sum, record) => sum + record.amount, 0);
}

/**
 * @param {Array<[string, number]>} categories - [分類, 金額]
 * @param {number} total - 總額（用來計算占比）
 * @return {string} 每個分類一行：名稱、金額與占比
 */
function formatCategoryLines(categories, total) {
	return categories
		.map(([category, amount]) => `・${category}：${formatMoney(amount)} (${formatPercent(total ? amount / total : 0)})`)
		.join('\n');
}

/**
 * @param {Object} record
 * @return {string} 單筆紀錄的摘要：金額、說明與日期
 */
function formatSingleRecord(record) {
	return `${formatMoney(record.amount)} ${record.desc || '無說明'} (${formatYearMonthDay(record.year, record.month, record.day)})`;
}

/**
 * @param {number} ratio - 0.123 代表 12.3%
 * @return {string}
 */
function formatPercent(ratio) {
	return `${(ratio * 100).toFixed(1)}%`;
}

/**
 * @param {number} current - 目前值
 * @param {number} previous - 比較基準值
 * @return {string} 例如 "+1,200 (+12.5%)"；基準為 0 時百分比顯示 無
 */
function formatChange(current, previous) {
	// 四捨五入到分：浮點誤差（如 0.1 + 0.2 與 0.3）否則會顯示成 +0；`|| 0` 把 -0 轉成 0
	const diff = Math.round((current - previous) * 100) / 100 || 0;
	const sign = diff > 0 ? '+' : '';
	const percent = previous === 0 ? '無' : `${sign}${formatPercent(diff / previous)}`;
	return `${sign}${formatMoney(diff)} (${percent})`;
}

/**
 * 指定日期的記帳明細
 * @param {Array} records - 所有紀錄
 * @param {{year: number, month: number, day: number}} query
 * @return {string}
 */
function buildDailyReport(records, { year, month, day }) {
	const label = formatYearMonthDay(year, month, day);
	const dayRecords = records.filter(r => r.year === year && r.month === month && r.day === day);
	if (dayRecords.length === 0) {
		return `${label} 查無記帳紀錄。`;
	}

	const details = dayRecords.map(r => {
		const categoryText = r.category ? ` (@${r.category})` : '';
		return `・${r.desc || '無說明'}：${formatMoney(r.amount)}${categoryText}`;
	}).join('\n');
	return `${label} 總支出：${formatMoney(sumAmount(dayRecords))}\n明細：\n${details}`;
}

/**
 * 月報：總額、筆數、日均、最高/最低單筆、分類統計與每週趨勢
 * @param {Array} records - 所有紀錄
 * @param {number} year
 * @param {number} month - 1-12
 * @param {{year: number, month: number, day: number}} nowParts - 目前日期
 * @return {string}
 */
function buildMonthlyReport(records, year, month, nowParts) {
	const label = formatYearMonthDay(year, month);
	const monthRecords = records.filter(r => r.year === year && r.month === month);
	if (monthRecords.length === 0) {
		return `${label} 月報：查無記帳紀錄。`;
	}

	const { total, count, max, min, categories } = summarizeRecords(monthRecords);
	// 進行中的月份只計算到今天為止的天數
	const isCurrentMonth = year === nowParts.year && month === nowParts.month;
	const elapsedDays = isCurrentMonth ? nowParts.day : getDaysInMonth(year, month);
	const weekTotals = buildWeeklyTotals(monthRecords, elapsedDays);

	return [
		`${label} 月報`,
		`總支出：${formatMoney(total)}`,
		`記帳筆數：${count}`,
		`日均支出：${formatMoney(total / elapsedDays)}（${elapsedDays} 天）`,
		`最高單筆：${formatSingleRecord(max)}`,
		`最低單筆：${formatSingleRecord(min)}`,
		`分類統計：\n${formatCategoryLines(categories, total)}`,
		`每週支出：\n${formatWeeklyLines(weekTotals, elapsedDays)}`,
		`趨勢：${describeWeeklyTrend(weekTotals, elapsedDays)}`
	].join('\n');
}

/**
 * 依每 7 天一段加總當月支出（1–7 日、8–14 日……，不是依星期幾切分）
 * @param {Array} monthRecords - 當月的紀錄
 * @param {number} elapsedDays - 納入報表的天數
 * @return {number[]} 每段的支出總額
 */
function buildWeeklyTotals(monthRecords, elapsedDays) {
	const totals = new Array(Math.ceil(elapsedDays / CONFIG.DAYS_PER_WEEK)).fill(0);
	for (const record of monthRecords) {
		const index = Math.ceil(record.day / CONFIG.DAYS_PER_WEEK) - 1;
		if (index < totals.length) totals[index] += record.amount;
	}
	return totals;
}

/**
 * @param {number[]} weekTotals - 每段的支出總額
 * @param {number} elapsedDays - 納入報表的天數（決定最後一段的結束日）
 * @return {string} 每段一行：區段編號、日期範圍與金額
 */
function formatWeeklyLines(weekTotals, elapsedDays) {
	return weekTotals.map((amount, index) => {
		const startDay = index * CONFIG.DAYS_PER_WEEK + 1;
		const endDay = Math.min(startDay + CONFIG.DAYS_PER_WEEK - 1, elapsedDays);
		return `・第 ${index + 1} 週（${startDay}-${endDay} 日）：${formatMoney(amount)}`;
	}).join('\n');
}

/**
 * 比較前半段與後半段各週的平均日支出。
 * 用「總額 ÷ 涵蓋天數」的日均值，讓不完整的週（如 29–31 日或進行中的最後一週）不會被當成完整一週比較；
 * 週數為奇數時，中間那一週不納入比較。
 * @param {number[]} weekTotals - 每段的支出總額
 * @param {number} elapsedDays - 納入報表的天數
 * @return {string} 趨勢描述（上升、下降或持平）
 */
function describeWeeklyTrend(weekTotals, elapsedDays) {
	const half = Math.floor(weekTotals.length / 2);
	if (half < 1) return '資料不足（至少需要 2 週）';

	const dailyAverage = weekIndexes => {
		const total = weekIndexes.reduce((sum, i) => sum + weekTotals[i], 0);
		const days = weekIndexes.reduce((sum, i) => sum + getWeekDayCount(i, elapsedDays), 0);
		return total / days;
	};
	const indexes = Array.from(weekTotals.keys());
	const firstAvg = dailyAverage(indexes.slice(0, half));
	const secondAvg = dailyAverage(indexes.slice(weekTotals.length - half));
	const summary = `前半段日均 ${formatMoney(firstAvg)} → 後半段日均 ${formatMoney(secondAvg)}`;

	if (firstAvg === 0 && secondAvg === 0) return `持平 (${summary})`;
	const ratio = firstAvg === 0 ? Infinity : (secondAvg - firstAvg) / firstAvg;
	if (ratio > CONFIG.TREND_FLAT_THRESHOLD) return `上升 📈 (${summary})`;
	if (ratio < -CONFIG.TREND_FLAT_THRESHOLD) return `下降 📉 (${summary})`;
	return `持平 ➡️ (${summary})`;
}

/**
 * @param {number} weekIndex - 從 0 開始的週段索引
 * @param {number} elapsedDays - 納入報表的天數
 * @return {number} 該週段納入報表的天數（7 天，最後一段可能較少）
 */
function getWeekDayCount(weekIndex, elapsedDays) {
	return Math.min(CONFIG.DAYS_PER_WEEK, elapsedDays - weekIndex * CONFIG.DAYS_PER_WEEK);
}

/**
 * 年報：總額、筆數、月均、最高單筆、分類統計與各月分解
 * @param {Array} records - 所有紀錄
 * @param {number} year
 * @param {{year: number, month: number, day: number}} nowParts - 目前日期
 * @return {string}
 */
function buildYearlyReport(records, year, nowParts) {
	const yearRecords = records.filter(r => r.year === year);
	if (yearRecords.length === 0) {
		return `${year} 年報：查無記帳紀錄。`;
	}

	const { total, count, max, categories } = summarizeRecords(yearRecords);
	// 進行中的年度只計算到本月為止的月份數
	const elapsedMonths = year === nowParts.year ? nowParts.month : 12;

	const monthlyLines = [];
	for (let month = 1; month <= elapsedMonths; month++) {
		const monthTotal = sumAmount(yearRecords.filter(r => r.month === month));
		monthlyLines.push(`・${formatYearMonthDay(year, month)}：${formatMoney(monthTotal)}`);
	}

	return [
		`${year} 年報`,
		`總支出：${formatMoney(total)}`,
		`記帳筆數：${count}`,
		`月均支出：${formatMoney(total / elapsedMonths)}（${elapsedMonths} 個月）`,
		`最高單筆：${formatSingleRecord(max)}`,
		`分類統計：\n${formatCategoryLines(categories, total)}`,
		`各月支出：\n${monthlyLines.join('\n')}`
	].join('\n');
}

/**
 * 趨勢比較：本月累計，對照上個月與去年同月的同一段天數（1 日到今天，超過該月天數則到月底），
 * 並列出今年累計。各比較月份的整月總額僅供參考，不參與變動計算。
 * @param {Array} records - 所有紀錄
 * @param {{year: number, month: number, day: number}} nowParts - 目前日期
 * @return {string}
 */
function buildTrendComparison(records, nowParts) {
	const { year, month, day } = nowParts;
	const monthRecords = (y, m) => records.filter(r => r.year === y && r.month === m);
	const periodDays = (y, m) => Math.min(day, getDaysInMonth(y, m));
	const periodTotal = (y, m) => sumAmount(monthRecords(y, m).filter(r => r.day <= periodDays(y, m)));
	const describePeriod = (y, m) => `${formatYearMonthDay(y, m)} (第 1-${periodDays(y, m)} 日)`;
	const compareLine = (y, m, current) => {
		const total = periodTotal(y, m);
		return `對比 ${describePeriod(y, m)}：${formatMoney(total)}，變動 ${formatChange(current, total)} [整月：${formatMoney(sumAmount(monthRecords(y, m)))}]`;
	};

	const current = periodTotal(year, month);
	const { year: prevYear, month: prevMonth } = getPreviousMonth(year, month);
	const yearToDate = sumAmount(records.filter(r => r.year === year));

	return [
		`${formatYearMonthDay(year, month)} 趨勢比較`,
		`本月 (第 1-${day} 日)：${formatMoney(current)}`,
		compareLine(prevYear, prevMonth, current),
		compareLine(year - 1, month, current),
		`${year} 年累計總額：${formatMoney(yearToDate)}`
	].join('\n');
}

/**
 * 分類的歷年總額與各年度分解（分類比對不分大小寫）
 * @param {Array} records - 所有紀錄
 * @param {string} categoryName
 * @return {string|null} 該分類沒有紀錄時為 null
 */
function buildCategoryReport(records, categoryName) {
	const target = categoryName.toLowerCase();
	const categoryRecords = records.filter(r => r.category.toLowerCase() === target);
	if (categoryRecords.length === 0) return null;

	const yearTotals = new Map();
	for (const record of categoryRecords) {
		yearTotals.set(record.year, (yearTotals.get(record.year) || 0) + record.amount);
	}
	const yearLines = Array.from(yearTotals.entries())
		.sort((a, b) => a[0] - b[0])
		.map(([year, amount]) => `・${year}：${formatMoney(amount)}`)
		.join('\n');

	return [
		`分類「${categoryRecords[0].category}」歷年報表`,
		`總支出：${formatMoney(sumAmount(categoryRecords))}`,
		`記帳筆數：${categoryRecords.length}`,
		`各年度：\n${yearLines}`
	].join('\n');
}

/**
 * 目前有紀錄的分類清單（不分大小寫合併，顯示第一筆紀錄的寫法；不含未分類）
 * @param {Array} records - 所有紀錄
 * @return {string[]} 依分類名稱排序
 */
function listCategories(records) {
	const labels = new Map(); // 小寫名稱 -> 顯示名稱
	for (const record of records) {
		if (!record.category) continue;
		const key = record.category.toLowerCase();
		if (!labels.has(key)) labels.set(key, record.category);
	}
	return Array.from(labels.values()).sort((a, b) => a.localeCompare(b));
}

/**
 * 查詢的分類不存在時的回覆：列出目前有的分類
 * @param {Array} records - 所有紀錄
 * @param {string} categoryName - 使用者查詢的分類
 * @return {string}
 */
function buildCategoryNotFoundReply(records, categoryName) {
	const categories = listCategories(records);
	const list = categories.length > 0
		? categories.map(c => `・${c}`).join('\n')
		: '（目前沒有任何分類）';
	return `❌找不到分類「${categoryName}」\n目前有的分類：\n${list}`;
}
