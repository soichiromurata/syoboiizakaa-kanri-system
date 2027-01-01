/**
 * しょぼい居酒屋 murameshi 売上記録 API（Google Apps Script）
 *
 * スプレッドシートの「拡張機能 > Apps Script」に貼り付けて、ウェブアプリとしてデプロイする。
 * 月ごとのシート（例: 202611）に1日1行で記録する。シートがなければ自動で作る。
 * Excelから取り込んだ旧形式のシート（現金・現金以外・客数のみ）にも、見出しを見て書き込める。
 *
 * 初回だけ setup() を実行して合言葉（API_KEY）を作ること。
 * freee会計への月次の売上登録は Freee.gs（同じプロジェクトに別ファイルとして追加する）。
 */

const TITLE = 'しょぼい居酒屋 murameshi';
const PAYMENTS = [
  { key: 'cash', label: '現金' },
  { key: 'credit', label: 'クレジットカード' },
  { key: 'paypay', label: 'PayPay' },
  { key: 'aupay', label: 'au PAY' },
  { key: 'dbarai', label: 'd払い' },
  { key: 'merpay', label: 'メルペイ' },
];
const CASHLESS_KEYS = PAYMENTS.filter((p) => p.key !== 'cash').map((p) => p.key);
const WEEKDAYS = ['日', '月', '火', '水', '木', '金', '土'];

// 新しく作る月シートの列
const HEADERS = ['年月日', '曜日', ...PAYMENTS.map((p) => p.label), '現金以外', '客数', '店舗売上', '客単価', 'メモ', '更新日時'];
const HEADER_ROW = 2;
const FIRST_DAY_ROW = 3;

// ---------- 初期設定 ----------

/** 初回に1回だけ手動実行する。合言葉を作ってログに出す */
function setup() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('API_KEY');
  if (!key) {
    key = Utilities.getUuid().replace(/-/g, '').slice(0, 20);
    props.setProperty('API_KEY', key);
  }
  Logger.log('合言葉（アプリの設定画面に入力）: ' + key);
}

// ---------- 受け口 ----------

function doGet(e) {
  // freee で許可したあとに戻ってきたとき（Freee.gs）
  if (e.parameter && (e.parameter.code || e.parameter.error) && e.parameter.state) return freeeCallback_(e);
  return handle_(() => {
    const p = e.parameter || {};
    checkKey_(p.key);
    if (p.action === 'ping') return { name: SpreadsheetApp.getActive().getName() };
    if (p.action === 'month') return { days: readMonth_(p.ym) };
    throw new Error('不明な操作です');
  });
}

function doPost(e) {
  return handle_(() => {
    const body = JSON.parse(e.postData.contents);
    checkKey_(body.key);
    if (body.action === 'save') return saveDay_(body.entry);
    throw new Error('不明な操作です');
  });
}

function handle_(fn) {
  let result;
  try {
    result = { ok: true, ...fn() };
  } catch (err) {
    result = { ok: false, error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

function checkKey_(key) {
  const expected = PropertiesService.getScriptProperties().getProperty('API_KEY');
  if (!expected) throw new Error('スクリプトの setup() がまだ実行されていません');
  if (key !== expected) throw new Error('合言葉が違います');
}

// ---------- 書き込み ----------

function saveDay_(entry) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(entry.date || '')) throw new Error('日付が正しくありません');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getMonthSheet_(entry.date.slice(0, 7).replace('-', ''), true);
    const cols = headerMap_(sheet);
    const row = findDayRow_(sheet, cols, entry.date);
    if (!row) throw new Error(`${sheet.getName()} シートに ${entry.date} の行が見つかりません`);

    const num = (v) => Math.max(0, Math.round(Number(v) || 0));
    const values = { '曜日': WEEKDAYS[dateOf_(entry.date).getDay()], '客数': num(entry.guests), 'メモ': entry.memo || '' };
    PAYMENTS.forEach((p) => (values[p.label] = num(entry[p.key])));
    // 内訳の列がない旧形式のシートには、キャッシュレスの合計を「現金以外」に入れる
    const hasBreakdown = PAYMENTS.some((p) => p.key !== 'cash' && cols[p.label]);
    if (!hasBreakdown) {
      values['現金以外'] = entry.cashless != null ? num(entry.cashless) : CASHLESS_KEYS.reduce((s, k) => s + num(entry[k]), 0);
    }
    values['更新日時'] = new Date();

    Object.keys(values).forEach((label) => {
      const col = cols[label];
      if (!col) return;
      const cell = sheet.getRange(row, col);
      if (cell.getFormula()) return; // 数式の列（店舗売上など）は触らない
      cell.setValue(values[label]);
    });
    return { sheet: sheet.getName(), row };
  } finally {
    lock.releaseLock();
  }
}

// ---------- 読み込み ----------

function readMonth_(ym) {
  if (!/^\d{6}$/.test(ym || '')) throw new Error('年月が正しくありません');
  const sheet = getMonthSheet_(ym, false);
  if (!sheet) return [];
  const cols = headerMap_(sheet);
  const lastRow = sheet.getLastRow();
  if (lastRow < FIRST_DAY_ROW) return [];
  const data = sheet.getRange(1, 1, lastRow, sheet.getLastColumn()).getValues();
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const get = (r, label) => (cols[label] ? data[r][cols[label] - 1] : '');
  const n = (v) => (typeof v === 'number' ? v : Number(v) || 0);

  const days = [];
  for (let r = cols._headerRow; r < data.length; r++) {
    const d = data[r][cols['年月日'] - 1];
    if (!(d instanceof Date)) continue;
    const day = { date: Utilities.formatDate(d, tz, 'yyyy-MM-dd'), guests: n(get(r, '客数')), memo: String(get(r, 'メモ') || '') };
    PAYMENTS.forEach((p) => (day[p.key] = n(get(r, p.label))));
    day.cashless = cols['現金以外'] ? n(get(r, '現金以外')) : CASHLESS_KEYS.reduce((s, k) => s + day[k], 0);
    day.hasBreakdown = PAYMENTS.some((p) => p.key !== 'cash' && cols[p.label]);
    // 入力済みかどうか：アプリで記録した（更新日時がある）か、入力する欄に何か入っている（0も含む）。
    // 休みの日も 0 を入れれば入力済みになる。数式の列（現金以外・店舗売上など）は見ない
    const inputLabels = [...PAYMENTS.map((p) => p.label), '客数', ...(day.hasBreakdown ? [] : ['現金以外'])];
    const filled = inputLabels.some((label) => cols[label] && get(r, label) !== '' && get(r, label) !== null);
    day.recorded = get(r, '更新日時') !== '' || filled;
    days.push(day);
  }
  return days;
}

// ---------- シート操作 ----------

function getMonthSheet_(ym, create) {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(ym);
  if (sheet || !create) return sheet;
  return createMonthSheet_(ss, ym);
}

function createMonthSheet_(ss, ym) {
  const year = Number(ym.slice(0, 4));
  const month = Number(ym.slice(4, 6));
  const daysInMonth = new Date(year, month, 0).getDate();
  // 古い月→新しい月の順に並ぶよう、自分より前の月のシートの後ろに入れる
  const position = ss.getSheets().filter((s) => /^\d{6}$/.test(s.getName()) && s.getName() < ym).length;
  const sheet = ss.insertSheet(ym, position);
  const col = (label) => HEADERS.indexOf(label) + 1;
  const letter = (label) => columnLetter_(col(label));
  const lastDayRow = FIRST_DAY_ROW + daysInMonth - 1;

  sheet.getRange(1, 3).setValue(TITLE).setFontWeight('bold');
  sheet.getRange(HEADER_ROW, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold').setBackground('#f3ece2');

  const rows = [];
  for (let d = 1; d <= daysInMonth; d++) {
    const r = FIRST_DAY_ROW + d - 1;
    const date = new Date(year, month - 1, d);
    const row = HEADERS.map(() => '');
    row[0] = date;
    row[1] = WEEKDAYS[date.getDay()];
    row[col('現金以外') - 1] = `=SUM(${letter('クレジットカード')}${r}:${letter('メルペイ')}${r})`;
    row[col('店舗売上') - 1] = `=${letter('現金')}${r}+${letter('現金以外')}${r}`;
    row[col('客単価') - 1] = `=IFERROR(${letter('店舗売上')}${r}/${letter('客数')}${r},"")`;
    rows.push(row);
  }
  sheet.getRange(FIRST_DAY_ROW, 1, rows.length, HEADERS.length).setValues(rows);

  // 合計・平均（平均は客数が1人以上の日＝営業日だけで計算）
  const sumLabels = [...PAYMENTS.map((p) => p.label), '現金以外', '客数', '店舗売上'];
  const totalRow = lastDayRow + 1;
  const avgRow = lastDayRow + 2;
  const g = letter('客数');
  sheet.getRange(totalRow, 1).setValue('合計');
  sheet.getRange(avgRow, 1).setValue('平均(営業日)');
  sumLabels.forEach((label) => {
    const L = letter(label);
    sheet.getRange(totalRow, col(label)).setFormula(`=SUM(${L}${FIRST_DAY_ROW}:${L}${lastDayRow})`);
    sheet.getRange(avgRow, col(label)).setFormula(
      `=IFERROR(AVERAGEIF(${g}${FIRST_DAY_ROW}:${g}${lastDayRow},">0",${L}${FIRST_DAY_ROW}:${L}${lastDayRow}),"")`
    );
  });
  const s = letter('店舗売上');
  sheet.getRange(totalRow, col('客単価')).setFormula(`=IFERROR(${s}${totalRow}/${g}${totalRow},"")`);
  sheet.getRange(totalRow, 1, 2, HEADERS.length).setFontWeight('bold').setBackground('#f3ece2');

  // 書式
  sheet.getRange(FIRST_DAY_ROW, 1, daysInMonth, 1).setNumberFormat('yyyy/mm/dd');
  sheet.getRange(FIRST_DAY_ROW, col('現金'), daysInMonth + 2, col('客単価') - col('現金') + 1).setNumberFormat('#,##0');
  sheet.getRange(FIRST_DAY_ROW, col('更新日時'), daysInMonth, 1).setNumberFormat('m/d hh:mm');
  sheet.setFrozenRows(HEADER_ROW);
  sheet.setFrozenColumns(2);
  for (let r = FIRST_DAY_ROW; r <= lastDayRow; r++) {
    const wd = new Date(year, month - 1, r - FIRST_DAY_ROW + 1).getDay();
    if (wd === 0) sheet.getRange(r, 1, 1, 2).setFontColor('#c0392b');
    if (wd === 6) sheet.getRange(r, 1, 1, 2).setFontColor('#2c6fbb');
  }
  return sheet;
}

/** 見出し行を探して { 見出し名: 列番号, _headerRow: 行番号 } を返す */
function headerMap_(sheet) {
  const top = sheet.getRange(1, 1, Math.min(5, sheet.getMaxRows()), sheet.getLastColumn()).getValues();
  for (let r = 0; r < top.length; r++) {
    const idx = top[r].indexOf('年月日');
    if (idx === -1) continue;
    const map = { _headerRow: r + 1 };
    top[r].forEach((v, c) => {
      const label = String(v).trim();
      if (label && !map[label]) map[label] = c + 1; // 同じ名前が複数ある旧シートは左側（店舗分）を使う
    });
    return map;
  }
  throw new Error(`${sheet.getName()} シートに「年月日」の見出しが見つかりません`);
}

function findDayRow_(sheet, cols, dateStr) {
  const start = cols._headerRow + 1;
  const n = sheet.getLastRow() - start + 1;
  if (n < 1) return 0;
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const dates = sheet.getRange(start, cols['年月日'], n, 1).getValues();
  for (let i = 0; i < dates.length; i++) {
    const d = dates[i][0];
    if (d instanceof Date && Utilities.formatDate(d, tz, 'yyyy-MM-dd') === dateStr) return start + i;
  }
  return 0;
}

function dateOf_(dateStr) {
  const [y, m, d] = dateStr.split('-').map(Number);
  return new Date(y, m - 1, d);
}

function columnLetter_(n) {
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}
