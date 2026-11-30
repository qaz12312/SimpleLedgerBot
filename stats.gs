/**
 * Read all records from the sheet (header row skipped)
 * @param {Sheet} sheet - Spreadsheet sheet for accounting
 * @return {Array<{year: number, month: number, day: number, amount: number, desc: string, category: string}>}
 */
function loadRecords(sheet) {
	const lastRow = sheet.getLastRow();
	if (lastRow < 2) return [];

	// Only columns A-D: the message ID column (and anything else to the right) is not needed for statistics
	const rows = sheet.getRange(2, 1, lastRow - 1, CONFIG.RECORD_DATA_COLUMNS).getValues();
	const records = [];
	for (const [timestamp, amount, desc, category] of rows) {
		if (!timestamp) continue;
		const date = new Date(timestamp);
		if (isNaN(date.getTime())) continue;
		records.push({
			...toDateParts(date),
			amount: parseFloat(amount) || 0,
			// Sheets turns a purely numeric text (e.g. "2025") into a number; keep these fields as strings
			desc: String(desc ?? ''),
			category: String(category ?? '')
		});
	}
	return records;
}

/**
 * @param {Array} records
 * @return {{total: number, count: number, max: Object|null, min: Object|null, categories: Array<[string, number]>}}
 * categories are sorted by amount, descending. Category names are grouped case-insensitively (same as the
 * category query) and shown with the spelling of their first record.
 */
function summarizeRecords(records) {
	const categoryTotals = new Map(); // lower-cased name -> {label, amount}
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
 * @return {number}
 */
function sumAmount(records) {
	return records.reduce((sum, record) => sum + record.amount, 0);
}

/**
 * @param {Array<[string, number]>} categories
 * @param {number} total
 * @return {string}
 */
function formatCategoryLines(categories, total) {
	return categories
		.map(([category, amount]) => `・${category}：${formatMoney(amount)} (${formatPercent(total ? amount / total : 0)})`)
		.join('\n');
}

/**
 * @param {Object} record
 * @return {string}
 */
function formatSingleRecord(record) {
	return `${formatMoney(record.amount)} ${record.desc || 'no description'} (${formatYearMonthDay(record.year, record.month, record.day)})`;
}

/**
 * @param {number} ratio - 0.123 means 12.3%
 * @return {string}
 */
function formatPercent(ratio) {
	return `${(ratio * 100).toFixed(1)}%`;
}

/**
 * @param {number} current
 * @param {number} previous
 * @return {string} e.g. "+1,200 (+12.5%)"; percentage is N/A when previous is 0
 */
function formatChange(current, previous) {
	// 四捨五入到分：浮點誤差（如 0.1 + 0.2 與 0.3）否則會顯示成 +0；`|| 0` 把 -0 轉成 0
	const diff = Math.round((current - previous) * 100) / 100 || 0;
	const sign = diff > 0 ? '+' : '';
	const percent = previous === 0 ? 'N/A' : `${sign}${formatPercent(diff / previous)}`;
	return `${sign}${formatMoney(diff)} (${percent})`;
}

/**
 * Daily details for a specific date
 * @param {Array} records - all records
 * @param {{year: number, month: number, day: number}} query
 * @return {string}
 */
function buildDailyReport(records, { year, month, day }) {
	const label = formatYearMonthDay(year, month, day);
	const dayRecords = records.filter(r => r.year === year && r.month === month && r.day === day);
	if (dayRecords.length === 0) {
		return `${label} no accounting records found.`;
	}

	const details = dayRecords.map(r => {
		const categoryText = r.category ? ` (@${r.category})` : '';
		return `・${r.desc || 'no description'}：${formatMoney(r.amount)}${categoryText}`;
	}).join('\n');
	return `${label} Total Expenses: ${formatMoney(sumAmount(dayRecords))}\nDetails:\n${details}`;
}

/**
 * Monthly report: total, count, daily average, highest / lowest, categories and weekly trend
 * @param {Array} records - all records
 * @param {number} year
 * @param {number} month - 1-12
 * @param {{year: number, month: number, day: number}} nowParts
 * @return {string}
 */
function buildMonthlyReport(records, year, month, nowParts) {
	const label = formatYearMonthDay(year, month);
	const monthRecords = records.filter(r => r.year === year && r.month === month);
	if (monthRecords.length === 0) {
		return `${label} Monthly Report: no accounting records found.`;
	}

	const { total, count, max, min, categories } = summarizeRecords(monthRecords);
	// For the ongoing month only the days elapsed so far are counted
	const isCurrentMonth = year === nowParts.year && month === nowParts.month;
	const elapsedDays = isCurrentMonth ? nowParts.day : getDaysInMonth(year, month);
	const weekTotals = buildWeeklyTotals(monthRecords, elapsedDays);

	return [
		`${label} Monthly Report`,
		`Total Expenses: ${formatMoney(total)}`,
		`Records: ${count}`,
		`Daily Average: ${formatMoney(total / elapsedDays)} (${elapsedDays} days)`,
		`Highest: ${formatSingleRecord(max)}`,
		`Lowest: ${formatSingleRecord(min)}`,
		`Category Summary:\n${formatCategoryLines(categories, total)}`,
		`Weekly Totals:\n${formatWeeklyLines(weekTotals, elapsedDays)}`,
		`Trend: ${describeWeeklyTrend(weekTotals, elapsedDays)}`
	].join('\n');
}

/**
 * Sum the expenses of each 7-day block of the month (day 1-7, 8-14, ...)
 * @param {Array} monthRecords
 * @param {number} elapsedDays
 * @return {number[]}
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
 * @param {number[]} weekTotals
 * @param {number} elapsedDays
 * @return {string}
 */
function formatWeeklyLines(weekTotals, elapsedDays) {
	return weekTotals.map((amount, index) => {
		const startDay = index * CONFIG.DAYS_PER_WEEK + 1;
		const endDay = Math.min(startDay + CONFIG.DAYS_PER_WEEK - 1, elapsedDays);
		return `・Week ${index + 1} (${startDay}-${endDay}): ${formatMoney(amount)}`;
	}).join('\n');
}

/**
 * Compare the daily average expense of the first half of the weeks with the second half.
 * Daily averages (total / days covered) keep a short week, e.g. day 29-31 or the unfinished current week,
 * from being compared as if it were a full week. With an odd number of weeks the middle week is left out.
 * @param {number[]} weekTotals
 * @param {number} elapsedDays
 * @return {string}
 */
function describeWeeklyTrend(weekTotals, elapsedDays) {
	const half = Math.floor(weekTotals.length / 2);
	if (half < 1) return 'Not enough data (need at least 2 weeks)';

	const dailyAverage = weekIndexes => {
		const total = weekIndexes.reduce((sum, i) => sum + weekTotals[i], 0);
		const days = weekIndexes.reduce((sum, i) => sum + getWeekDayCount(i, elapsedDays), 0);
		return total / days;
	};
	const indexes = Array.from(weekTotals.keys());
	const firstAvg = dailyAverage(indexes.slice(0, half));
	const secondAvg = dailyAverage(indexes.slice(weekTotals.length - half));
	const summary = `first half daily avg ${formatMoney(firstAvg)} → second half daily avg ${formatMoney(secondAvg)}`;

	if (firstAvg === 0 && secondAvg === 0) return `Flat (${summary})`;
	const ratio = firstAvg === 0 ? Infinity : (secondAvg - firstAvg) / firstAvg;
	if (ratio > CONFIG.TREND_FLAT_THRESHOLD) return `Rising 📈 (${summary})`;
	if (ratio < -CONFIG.TREND_FLAT_THRESHOLD) return `Falling 📉 (${summary})`;
	return `Flat ➡️ (${summary})`;
}

/**
 * @param {number} weekIndex - 0-based
 * @param {number} elapsedDays
 * @return {number} days of that week block that are part of the report (7, or fewer for the last block)
 */
function getWeekDayCount(weekIndex, elapsedDays) {
	return Math.min(CONFIG.DAYS_PER_WEEK, elapsedDays - weekIndex * CONFIG.DAYS_PER_WEEK);
}

/**
 * Yearly report: total, count, monthly average, highest, categories and monthly breakdown
 * @param {Array} records - all records
 * @param {number} year
 * @param {{year: number, month: number, day: number}} nowParts
 * @return {string}
 */
function buildYearlyReport(records, year, nowParts) {
	const yearRecords = records.filter(r => r.year === year);
	if (yearRecords.length === 0) {
		return `${year} Yearly Report: no accounting records found.`;
	}

	const { total, count, max, categories } = summarizeRecords(yearRecords);
	// For the ongoing year only the months elapsed so far are counted
	const elapsedMonths = year === nowParts.year ? nowParts.month : 12;

	const monthlyLines = [];
	for (let month = 1; month <= elapsedMonths; month++) {
		const monthTotal = sumAmount(yearRecords.filter(r => r.month === month));
		monthlyLines.push(`・${formatYearMonthDay(year, month)}：${formatMoney(monthTotal)}`);
	}

	return [
		`${year} Yearly Report`,
		`Total Expenses: ${formatMoney(total)}`,
		`Records: ${count}`,
		`Monthly Average: ${formatMoney(total / elapsedMonths)} (${elapsedMonths} months)`,
		`Highest: ${formatSingleRecord(max)}`,
		`Category Summary:\n${formatCategoryLines(categories, total)}`,
		`Monthly Breakdown:\n${monthlyLines.join('\n')}`
	].join('\n');
}

/**
 * Compare the current month so far with the same days of the previous month and of the same month last year
 * (day 1 to today, limited to the length of the compared month), plus year-to-date total.
 * The full-month total of each compared month is shown for reference only.
 * @param {Array} records - all records
 * @param {{year: number, month: number, day: number}} nowParts
 * @return {string}
 */
function buildTrendComparison(records, nowParts) {
	const { year, month, day } = nowParts;
	const monthRecords = (y, m) => records.filter(r => r.year === y && r.month === m);
	const periodDays = (y, m) => Math.min(day, getDaysInMonth(y, m));
	const periodTotal = (y, m) => sumAmount(monthRecords(y, m).filter(r => r.day <= periodDays(y, m)));
	const describePeriod = (y, m) => `${formatYearMonthDay(y, m)} (day 1-${periodDays(y, m)})`;
	const compareLine = (y, m, current) => {
		const total = periodTotal(y, m);
		return `vs ${describePeriod(y, m)}: ${formatMoney(total)}, change ${formatChange(current, total)} [full month: ${formatMoney(sumAmount(monthRecords(y, m)))}]`;
	};

	const current = periodTotal(year, month);
	const { year: prevYear, month: prevMonth } = getPreviousMonth(year, month);
	const yearToDate = sumAmount(records.filter(r => r.year === year));

	return [
		`${formatYearMonthDay(year, month)} Trend Comparison`,
		`This Month (day 1-${day}): ${formatMoney(current)}`,
		compareLine(prevYear, prevMonth, current),
		compareLine(year - 1, month, current),
		`${year} Year-to-date Total: ${formatMoney(yearToDate)}`
	].join('\n');
}

/**
 * All-time total of a category, with yearly breakdown (category match is case-insensitive)
 * @param {Array} records - all records
 * @param {string} categoryName
 * @return {string|null} null if the category has no records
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
		`Category "${categoryRecords[0].category}" All-time Report`,
		`Total Expenses: ${formatMoney(sumAmount(categoryRecords))}`,
		`Records: ${categoryRecords.length}`,
		`By Year:\n${yearLines}`
	].join('\n');
}
