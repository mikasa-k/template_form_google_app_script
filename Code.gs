// google app script main_file

const HEADERS = ['送信日時', 'お名前', 'メールアドレス', '種別', '内容'];

// 厳密な未入力チェック
function not_empty(s=""){
	if(s===null||s===undefined) return false;
	return s.replace(" ","").replace(/　|\s|\r|\n|\r\n/g,"")!=="";
}
function is_email(a=""){
	return /^([a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,})$/.test(a);
}

/**
 * テンプレート複製後に1回実行する初期化処理
 * 対象年度シートとヘッダー行を作成し、権限承認を済ませる
 */
function setupTemplate() {
	const ss = getTargetSpreadsheet_();
	const sheetName = getResolvedSheetName_();
	const sheet = ensureSheetWithHeaders_(ss, sheetName, HEADERS);
	Logger.log('初期化完了: ' + ss.getName() + ' / ' + sheet.getName());
}

/**
 * Webアプリ表示
 */
function doGet() {
	return HtmlService.createHtmlOutputFromFile('index')
		.setTitle(CONFIG.FORM_TITLE)
		.setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * フォーム送信データの保存＋管理者通知
 * @param {Object} formData
 * @return {{ok: boolean, message: string}}
 */
function saveFormData(formData) {
	const lock = LockService.getScriptLock();
	lock.waitLock(CONFIG.LOCK_TIMEOUT_MS);

	try {
		const ss = getTargetSpreadsheet_();
		const submittedAt = new Date();
		const sheetName = getResolvedSheetName_(submittedAt);
		const sheet = ensureSheetWithHeaders_(ss, sheetName, HEADERS);

		const name = String((formData && formData.name) || '').trim();
		const email = String((formData && formData.email) || '').trim();
		const category = String((formData && formData.category) || '').trim();
		const message = String((formData && formData.message) || '').trim();

		if (!not_empty(name) || !not_empty(email) || !not_empty(message)) {
			throw new Error('名前、メールアドレス、または本文が入力されていません。');
		}
		if (!is_email(email)){
			throw new Error("メールアドレスの形式が正しくありません。");
		}

		sheet.appendRow([submittedAt, name, email, category, message]);

		if (CONFIG.ENABLE_ADMIN_NOTIFY && CONFIG.ADMIN_EMAIL) {
			notifyAdmin_(
				submittedAt,
				{ name, email, category, message },
				ss.getUrl(),
				sheetName
			);
		}

		return { ok: true, message: '送信が完了しました。ありがとうございます。' };
	} finally {
		lock.releaseLock();
	}
}

/**
 * シートとヘッダー行の存在を保証する
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} sheetName
 * @param {string[]} headers
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function ensureSheetWithHeaders_(ss, sheetName, headers) {
	let sheet = ss.getSheetByName(sheetName);
	if (!sheet) {
		sheet = ss.insertSheet(sheetName);
	}
	if (sheet.getLastRow() === 0) {
		sheet.appendRow(headers);
	}
	return sheet;
}

/**
 * 管理者へのメール通知
 * @param {Date} submittedAt
 * @param {{name: string, email: string, category: string, message: string}} data
 * @param {string} sheetUrl
 * @param {string} sheetName
 */
function notifyAdmin_(submittedAt, data, sheetUrl, sheetName) {
	const tz = Session.getScriptTimeZone() || 'Asia/Tokyo';
	const formattedDate = Utilities.formatDate(submittedAt, tz, 'yyyy-MM-dd HH:mm:ss');

	const subject = `【${CONFIG.FORM_TITLE}】新規送信: ${data.name}`;
	const body = [
		`${CONFIG.FORM_TITLE} に新しい送信がありました。`,
		'',
		`送信日時: ${formattedDate}`,
		`保存先シート: ${sheetName}`,
		`お名前: ${data.name}`,
		`メールアドレス: ${data.email}`,
		`種別: ${data.category}`,
		`内容:\n${data.message}`,
		'',
		`スプレッドシート: ${sheetUrl}`,
	].join('\n');

	try{
		MailApp.sendEmail({
			to: CONFIG.ADMIN_EMAIL,
			subject: subject,
			body: body,
		});
	} catch {}
}

