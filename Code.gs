/**
* 月謝・請求管理キット
* 生徒名簿から、その月の「請求一覧」を自動生成する体験版です。
*
*
* このサンプル版でできるのは「請求一覧の生成」だけです。
* ・未払いの生徒だけを抜き出す「未払い一覧」
* ・請求メールの下書きを Gmail に一括作成する機能
* は、製品版（BOOTH「塾事務自動化ラボ」）だけの機能です。
* 製品版: https://tomonakamura622.booth.pm/items/9238085
*
* 生徒名簿シート（シート名「生徒名簿」、1行目は見出し）:
* A列: 氏名 / B列: 保護者メールアドレス / C列: クラス / D列: 月謝（円・数値）
* E列: 追加費用（円・数値、教材費など今月分だけ。なければ空欄）
* F列: 状態（空欄＝在籍。「退会」と書いた生徒は請求対象から外れます）
*
* 請求一覧シート（シート名「請求一覧」、自動生成されます）:
* A列: 対象月 / B列: 氏名 / C列: クラス / D列: 月謝 / E列: 追加費用
* F列: 請求額（合計）
*/

// ===== 設定 =====
const CONFIG = {
ROSTER_SHEET: '生徒名簿',
BILLING_SHEET: '請求一覧',
};
// ================

function onOpen() {
SpreadsheetApp.getUi()
.createMenu('月謝・請求管理（サンプル）')
.addItem('今月分の請求一覧を作る', 'generateBilling')
.addToUi();
}

/** 金額を数値に変換します（空欄・不正な値は0）。 */
function toAmount_(v) {
const n = Number(v);
return isNaN(n)? 0: n;
}

/** 対象月文字列（yyyy年M月）を作ります。 */
function currentMonthLabel_() {
return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy年M月');
}

/**
* 名簿の値から、対象月の請求行を組み立てます（純粋計算）。
* 退会・月謝0円（未設定）の生徒は対象外です。
*/
function buildBillingRows_(values, monthLabel) {
const rows = [];
for (let i = 1; i < values.length; i++) {
const name = String(values[i][0] || '').trim();
const klass = String(values[i][2] || '').trim();
const fee = toAmount_(values[i][3]);
const extra = toAmount_(values[i][4]);
const status = String(values[i][5] || '').trim();
if (!name || status === '退会' || fee <= 0) continue;
rows.push({
month: monthLabel, name: name, klass: klass,
fee: fee, extra: extra, total: fee + extra,
});
}
return rows;
}

/** 既存の請求一覧に同じ「対象月×氏名」があるかを判定するためのキー集合を作ります。 */
function existingKeys_(values) {
const keys = {};
for (let i = 1; i < values.length; i++) {
keys[String(values[i][0]) + '|' + String(values[i][1])] = true;
}
return keys;
}

function getOrCreateSheet_(ss, name, headers) {
let sheet = ss.getSheetByName(name);
if (!sheet) {
sheet = ss.insertSheet(name);
sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
}
return sheet;
}

function generateBilling() {
const ss = SpreadsheetApp.getActiveSpreadsheet();
const roster = ss.getSheetByName(CONFIG.ROSTER_SHEET);
const monthLabel = currentMonthLabel_();
const billing = getOrCreateSheet_(ss, CONFIG.BILLING_SHEET,
['対象月', '氏名', 'クラス', '月謝', '追加費用', '請求額']);
const exists = existingKeys_(billing.getDataRange().getValues());
const rows = buildBillingRows_(roster.getDataRange().getValues(), monthLabel)
.filter(function (r) { return!exists[r.month + '|' + r.name];});
rows.forEach(function (r) {
billing.appendRow([r.month, r.name, r.klass, r.fee, r.extra, r.total]);
});
ss.toast(monthLabel + '分の請求を ' + rows.length + '件 追加しました（重複分は自動で除いています）。');
}
