// google app script config_file
const CONFIG = Object.freeze({
	SPREADSHEET_ID: '',
	SHEET_NAME: '回答データ',
	ADMIN_EMAIL: 'admin@example.com',
	FORM_TITLE: 'お問い合わせフォーム',
	ENABLE_ADMIN_NOTIFY: true,
	LOCK_TIMEOUT_MS: 10000,

	// 年度付与の設定
	APPEND_FISCAL_YEAR: true,
	FISCAL_YEAR_START_MONTH: 4, // 4 = 日本の会計年度（4月始まり）、1 = 暦年
	FISCAL_YEAR_SEPARATOR: '_', // 例: "回答データ_2026年度"
	FISCAL_YEAR_SUFFIX: '年度', // 例: "2026年度"（空文字 "" なら "2026"）
});

/**
 * 基準日から年度（または年）を算出する
 * @param {Date} [date=new Date()]
 * @return {number}
 */
function getFiscalYear_(date) {
	const target = date || new Date();
	const tz = Session.getScriptTimeZone() || 'Asia/Tokyo';
	const year = Number(Utilities.formatDate(target, tz, 'yyyy'));
	const month = Number(Utilities.formatDate(target, tz, 'MM'));

	// 開始月より前なら前年を年度とする（4月始まりで1〜3月は前年）
	return month < CONFIG.FISCAL_YEAR_START_MONTH ? year - 1 : year;
}

/**
 * 年度を付与した実際のシート名を返す
 * @param {Date} [date=new Date()]
 * @return {string}
 */
function getResolvedSheetName_(date) {
	if (!CONFIG.APPEND_FISCAL_YEAR) {
		return CONFIG.SHEET_NAME;
	}
	const fy = getFiscalYear_(date);
	return `${CONFIG.SHEET_NAME}${CONFIG.FISCAL_YEAR_SEPARATOR}${fy}${CONFIG.FISCAL_YEAR_SUFFIX}`;
}


/**
 * 設定に応じたスプレッドシートを取得する
 * @return {GoogleAppsScript.Spreadsheet.Spreadsheet}
 */
function getTargetSpreadsheet_() {
	if (CONFIG.SPREADSHEET_ID) {
		return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
	}
	const ss = SpreadsheetApp.getActiveSpreadsheet();
	if (!ss) {
		throw new Error(
			'CONFIG.SPREADSHEET_ID が未設定です。スタンドアロンGASの場合はスプレッドシートIDを指定してください。'
		);
	}
	return ss;
}

