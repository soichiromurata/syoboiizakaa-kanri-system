/**
 * freee会計への月次の売上登録（Google Apps Script）
 *
 * 毎月1日に、前月の月シート（例: 202611）を集計して freee会計 に取引を登録する。
 *   - 現金 …… 月末日付で1件、決済済（口座「現金」）。取引先「来店客(現金)」
 *   - クレジットカード・PayPay・メルペイ＋d払い・au PAY …… 月末日付で取引先ごとに1件ずつ、未決済（入金時に消し込む）
 * 登録した取引は「freee連携」シートに記録し、同じ月・同じ取引先を二重に登録しない。
 *
 * 使い方（初回）
 *   1. freee のアプリ管理で、コールバックURLにこのスクリプトのウェブアプリURLを入れたアプリを作る
 *   2. Apps Script の「プロジェクトの設定 > スクリプト プロパティ」に FREEE_CLIENT_ID と FREEE_CLIENT_SECRET を入れる
 *   3. スプレッドシートのメニュー「freee連携 > freeeと接続する」で許可する
 *   4. メニュー「freee連携 > 毎月1日の自動登録をオンにする」
 * Client ID・Secret はコードに書かない（リポジトリが公開のため）。
 */

const FREEE = {
  companyName: 'しょぼい居酒屋 murameshi', // freee の事業所名
  accountItem: '売上高', // 勘定科目
  taxName: '課税売上10%', // 税区分
  cashWallet: '現金', // 現金売上の決済口座
  runHour: 10, // 毎月1日の何時ごろに登録するか（深夜の入力が終わってから）
  logSheet: 'freee連携',
  // 取引先と、月シートのどの列を合計するか
  lines: [
    { partner: '来店客(現金)', keys: ['cash'], paid: true },
    { partner: '来店客(クレジットカード)', keys: ['credit'], paid: false },
    { partner: '来店客(PayPay)', keys: ['paypay'], paid: false },
    { partner: '来店客(メルペイ・d払い)', keys: ['merpay', 'dbarai'], paid: false },
    { partner: '来店客(auPAY)', keys: ['aupay'], paid: false },
  ],
};
const FREEE_AUTH_URL = 'https://accounts.secure.freee.co.jp/public_api/authorize';
const FREEE_TOKEN_URL = 'https://accounts.secure.freee.co.jp/public_api/token';
const FREEE_API = 'https://api.freee.co.jp/api/1';

// ---------- スプレッドシートのメニュー ----------

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('freee連携')
    .addItem('前月分をfreeeに登録する', 'menuRegisterLastMonth')
    .addItem('月を指定してfreeeに登録する', 'menuRegisterMonth')
    .addSeparator()
    .addItem('freeeと接続する（初回・つながらなくなったとき）', 'menuAuthorize')
    .addItem('毎月1日の自動登録をオンにする', 'installMonthlyTrigger')
    .addItem('接続の状態を確認する', 'menuStatus')
    .addToUi();
}

function menuRegisterLastMonth() {
  const ym = previousMonth_();
  const ui = SpreadsheetApp.getUi();
  const ok = ui.alert('freee連携', `${ymLabel_(ym)}分の売上をfreeeに登録します。よろしいですか？`, ui.ButtonSet.OK_CANCEL);
  if (ok !== ui.Button.OK) return;
  ui.alert('freee連携', resultText_(registerMonth_(ym)), ui.ButtonSet.OK);
}

function menuRegisterMonth() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('freee連携', '登録する月を入れてください（例：202611）', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const ym = res.getResponseText().trim().replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0));
  if (!/^\d{6}$/.test(ym)) return ui.alert('「202611」のように6桁の数字で入れてください');
  ui.alert('freee連携', resultText_(registerMonth_(ym)), ui.ButtonSet.OK);
}

function menuAuthorize() {
  const url = freeeAuthorizeUrl();
  const html = HtmlService.createHtmlOutput(
    `<p style="font-family:sans-serif">下のボタンから freee にログインし、事業所「${FREEE.companyName}」を選んで許可してください。</p>` +
      `<p><a href="${url}" target="_blank" style="font-family:sans-serif;font-size:16px">freeeで許可する</a></p>` +
      '<p style="font-family:sans-serif;color:#666;font-size:12px">「freee連携が完了しました」と出たら、この画面は閉じてかまいません。</p>'
  )
    .setWidth(420)
    .setHeight(180);
  SpreadsheetApp.getUi().showModalDialog(html, 'freeeと接続する');
}

function menuStatus() {
  SpreadsheetApp.getUi().alert('freee連携', freeeStatus(), SpreadsheetApp.getUi().ButtonSet.OK);
}

// ---------- 毎月の自動登録 ----------

/** 毎月1日に monthlyFreeeRegister を動かす予約を入れる（何度押しても1つだけ） */
function installMonthlyTrigger() {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'monthlyFreeeRegister')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('monthlyFreeeRegister').timeBased().onMonthDay(1).atHour(FREEE.runHour).create();
  const msg = `毎月1日の${FREEE.runHour}時ごろに、前月分をfreeeに自動で登録します。結果はメールでお知らせします。`;
  try {
    SpreadsheetApp.getUi().alert('freee連携', msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {
    Logger.log(msg);
  }
}

/** 毎月1日に自動で動く。前月分を登録して、結果をメールで知らせる */
function monthlyFreeeRegister() {
  const ym = previousMonth_();
  const result = registerMonth_(ym);
  const to = Session.getEffectiveUser().getEmail();
  const subject = result.errors.length
    ? `【要確認】freeeへの${ymLabel_(ym)}分の売上登録でエラーがありました`
    : `freeeに${ymLabel_(ym)}分の売上を登録しました`;
  if (to) MailApp.sendEmail(to, subject, resultText_(result) + `\n\nスプレッドシート：${SpreadsheetApp.getActive().getUrl()}`);
}

// ---------- 登録の本体 ----------

/**
 * 指定した月（'YYYYMM'）の売上を freee に登録する。
 * すでに「freee連携」シートに記録がある取引先は飛ばすので、何度実行しても二重にならない。
 * 戻り値: { ym, registered: [...], skipped: [...], errors: [...] }
 */
function registerMonth_(ym) {
  const result = { ym, registered: [], skipped: [], errors: [] };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sums = monthSums_(ym);
    const issueDate = monthEnd_(ym);
    const done = loggedPartners_(ym);
    const todo = FREEE.lines
      .map((line) => ({ ...line, amount: line.keys.reduce((s, k) => s + (sums[k] || 0), 0) }))
      .filter((line) => {
        if (done.has(line.partner)) return result.skipped.push({ partner: line.partner, reason: '登録済み' }), false;
        if (line.amount <= 0) return result.skipped.push({ partner: line.partner, reason: '売上なし' }), false;
        return true;
      });
    if (!todo.length) return result;

    const master = freeeMaster_();
    for (const line of todo) {
      try {
        const partnerId = master.partners[normalizeName_(line.partner)];
        if (!partnerId) throw new Error(`freeeに取引先「${line.partner}」が見つかりません`);
        const deal = {
          company_id: master.companyId,
          issue_date: issueDate,
          type: 'income',
          partner_id: partnerId,
          details: [
            {
              account_item_id: master.accountItemId,
              tax_code: master.taxCode,
              amount: line.amount,
              description: `${ymLabel_(ym)}分 店舗売上（${line.partner.replace(/^来店客\(|\)$/g, '')}）`,
            },
          ],
        };
        if (line.paid) {
          deal.payments = [
            { date: issueDate, from_walletable_type: 'wallet', from_walletable_id: master.cashWalletId, amount: line.amount },
          ];
        }
        const res = freeeFetch_('post', '/deals', deal);
        writeLog_(ym, line, res.deal.id, issueDate);
        result.registered.push({ partner: line.partner, amount: line.amount, paid: line.paid, dealId: res.deal.id });
      } catch (err) {
        result.errors.push({ partner: line.partner, amount: line.amount, message: err.message });
      }
    }
  } catch (err) {
    result.errors.push({ partner: '（全体）', amount: 0, message: err.message });
  } finally {
    lock.releaseLock();
  }
  return result;
}

/** 月シートを読んで支払い方法ごとの合計を出す */
function monthSums_(ym) {
  const sheet = getMonthSheet_(ym, false);
  if (!sheet) throw new Error(`「${ym}」のシートがありません`);
  const days = readMonth_(ym);
  const sums = {};
  PAYMENTS.forEach((p) => (sums[p.key] = days.reduce((s, d) => s + (d[p.key] || 0), 0)));
  const cashless = days.reduce((s, d) => s + (d.cashless || 0), 0);
  if (days.length && days[0].hasBreakdown === false && cashless > 0) {
    throw new Error(`「${ym}」は支払い方法の内訳がない旧形式のシートのため、キャッシュレスを取引先ごとに分けられません`);
  }
  return sums;
}

/** freee の事業所・取引先・勘定科目・税区分・現金口座の id をまとめて調べる */
function freeeMaster_() {
  const companyId = freeeCompanyId_();
  const q = `company_id=${companyId}`;

  const partners = {};
  freeeFetch_('get', `/partners?${q}&limit=3000`).partners.forEach((p) => (partners[normalizeName_(p.name)] = p.id));

  const account = freeeFetch_('get', `/account_items?${q}`).account_items.find((a) => a.name === FREEE.accountItem);
  if (!account) throw new Error(`freeeに勘定科目「${FREEE.accountItem}」が見つかりません`);

  const tax = freeeFetch_('get', `/taxes/companies/${companyId}`).taxes.find(
    (t) => normalizeName_(t.name_ja) === normalizeName_(FREEE.taxName)
  );
  if (!tax) throw new Error(`freeeに税区分「${FREEE.taxName}」が見つかりません`);

  const wallet = freeeFetch_('get', `/walletables?${q}`).walletables.find((w) => w.type === 'wallet' && w.name === FREEE.cashWallet);
  if (!wallet) throw new Error(`freeeに口座「${FREEE.cashWallet}」（現金）が見つかりません`);

  return { companyId, partners, accountItemId: account.id, taxCode: tax.code, cashWalletId: wallet.id };
}

function freeeCompanyId_() {
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty('FREEE_COMPANY_ID');
  if (saved) return Number(saved);
  const company = freeeFetch_('get', '/companies').companies.find(
    (c) => normalizeName_(c.display_name || c.name || '') === normalizeName_(FREEE.companyName)
  );
  if (!company) throw new Error(`freeeに事業所「${FREEE.companyName}」が見つかりません`);
  props.setProperty('FREEE_COMPANY_ID', String(company.id));
  return company.id;
}

// ---------- 「freee連携」シート（登録の記録） ----------

const LOG_HEADERS = ['対象月', '取引先', '金額', '決済', '取引日', 'freee取引ID', '登録日時'];

function logSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sheet = ss.getSheetByName(FREEE.logSheet);
  if (!sheet) {
    sheet = ss.insertSheet(FREEE.logSheet, ss.getSheets().length);
    sheet.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]).setFontWeight('bold').setBackground('#f3ece2');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function loggedPartners_(ym) {
  const sheet = logSheet_();
  const n = sheet.getLastRow() - 1;
  if (n < 1) return new Set();
  return new Set(
    sheet
      .getRange(2, 1, n, 2)
      .getValues()
      .filter((r) => String(r[0]) === ym)
      .map((r) => String(r[1]))
  );
}

function writeLog_(ym, line, dealId, issueDate) {
  const sheet = logSheet_();
  // 対象月は「202611」が数字にならないよう文字として入れる
  sheet.appendRow(["'" + ym, line.partner, line.amount, line.paid ? '決済済' : '未決済', issueDate, dealId, new Date()]);
}

// ---------- freee API ----------

function freeeFetch_(method, path, body) {
  const options = {
    method,
    headers: { Authorization: 'Bearer ' + freeeAccessToken_() },
    muteHttpExceptions: true,
  };
  if (body) {
    options.contentType = 'application/json';
    options.payload = JSON.stringify(body);
  }
  const res = UrlFetchApp.fetch(FREEE_API + path, options);
  const code = res.getResponseCode();
  const text = res.getContentText();
  if (code >= 200 && code < 300) return JSON.parse(text);
  if (code === 401) throw new Error('freeeの接続が切れています。メニュー「freee連携 > freeeと接続する」からつなぎ直してください');
  throw new Error(`freeeでエラーが起きました（${code}）：${freeeErrorText_(text)}`);
}

function freeeErrorText_(text) {
  try {
    const j = JSON.parse(text);
    const msgs = (j.errors || []).flatMap((e) => e.messages || []);
    return msgs.join(' ') || j.message || text;
  } catch (e) {
    return text.slice(0, 300);
  }
}

/** 有効なアクセストークンを返す。期限切れならリフレッシュトークンで取り直す */
function freeeAccessToken_() {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty('FREEE_ACCESS_TOKEN');
  const expiresAt = Number(props.getProperty('FREEE_EXPIRES_AT') || 0);
  if (token && Date.now() < expiresAt - 60 * 1000) return token;
  const refresh = props.getProperty('FREEE_REFRESH_TOKEN');
  if (!refresh) throw new Error('freeeとまだ接続していません。メニュー「freee連携 > freeeと接続する」から接続してください');
  return requestToken_({ grant_type: 'refresh_token', refresh_token: refresh });
}

function requestToken_(params) {
  const { id, secret } = freeeClient_();
  const res = UrlFetchApp.fetch(FREEE_TOKEN_URL, {
    method: 'post',
    payload: { ...params, client_id: id, client_secret: secret },
    muteHttpExceptions: true,
  });
  const j = JSON.parse(res.getContentText() || '{}');
  if (res.getResponseCode() !== 200 || !j.access_token) {
    throw new Error('freeeの接続に失敗しました。メニュー「freee連携 > freeeと接続する」からつなぎ直してください（' + (j.error_description || j.error || res.getResponseCode()) + '）');
  }
  const props = PropertiesService.getScriptProperties();
  props.setProperties({
    FREEE_ACCESS_TOKEN: j.access_token,
    FREEE_REFRESH_TOKEN: j.refresh_token, // freee はリフレッシュのたびに新しいものに変わる
    FREEE_EXPIRES_AT: String(Date.now() + (j.expires_in || 21600) * 1000),
  });
  if (j.company_id) props.setProperty('FREEE_COMPANY_ID', String(j.company_id));
  return j.access_token;
}

function freeeClient_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FREEE_CLIENT_ID');
  const secret = props.getProperty('FREEE_CLIENT_SECRET');
  if (!id || !secret) {
    throw new Error('スクリプト プロパティに FREEE_CLIENT_ID と FREEE_CLIENT_SECRET を入れてください');
  }
  return { id, secret };
}

// ---------- freee との接続（OAuth） ----------

/** ウェブアプリのURL（freee のアプリのコールバックURLにこれを入れる） */
function freeeRedirectUri_() {
  return ScriptApp.getService().getUrl();
}

/** freee の許可画面のURLを作る。エディタから実行した場合はログに出す */
function freeeAuthorizeUrl() {
  const { id } = freeeClient_();
  const state = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperty('FREEE_OAUTH_STATE', state);
  const url =
    FREEE_AUTH_URL +
    '?response_type=code&prompt=select_company' +
    '&client_id=' + encodeURIComponent(id) +
    '&redirect_uri=' + encodeURIComponent(freeeRedirectUri_()) +
    '&state=' + encodeURIComponent(state);
  Logger.log('freeeのアプリのコールバックURL: ' + freeeRedirectUri_());
  Logger.log('このURLを開いて許可してください: ' + url);
  return url;
}

/** freee で許可したあと、ウェブアプリ（doGet）に戻ってきたときの処理 */
function freeeCallback_(e) {
  const p = e.parameter;
  const props = PropertiesService.getScriptProperties();
  let message;
  try {
    if (p.error) throw new Error('freeeで許可されませんでした（' + p.error + '）');
    if (!p.state || p.state !== props.getProperty('FREEE_OAUTH_STATE')) {
      throw new Error('許可の確認に失敗しました。スプレッドシートのメニューから、もう一度やり直してください');
    }
    props.deleteProperty('FREEE_OAUTH_STATE');
    props.deleteProperty('FREEE_COMPANY_ID'); // 選んだ事業所で取り直す
    requestToken_({ grant_type: 'authorization_code', code: p.code, redirect_uri: freeeRedirectUri_() });
    const companyId = freeeCompanyId_();
    message = `freee連携が完了しました（事業所ID：${companyId}）。この画面は閉じてかまいません。`;
  } catch (err) {
    message = err.message;
  }
  return HtmlService.createHtmlOutput(
    `<meta name="viewport" content="width=device-width,initial-scale=1"><p style="font-family:sans-serif;font-size:16px;padding:16px">${escapeHtml_(message)}</p>`
  );
}

/** 接続の状態を文章で返す */
function freeeStatus() {
  const props = PropertiesService.getScriptProperties();
  const lines = [];
  lines.push('Client ID・Secret：' + (props.getProperty('FREEE_CLIENT_ID') && props.getProperty('FREEE_CLIENT_SECRET') ? '設定済み' : '未設定'));
  lines.push('freeeとの接続：' + (props.getProperty('FREEE_REFRESH_TOKEN') ? '接続済み' : '未接続'));
  lines.push('事業所ID：' + (props.getProperty('FREEE_COMPANY_ID') || '-'));
  const auto = ScriptApp.getProjectTriggers().some((t) => t.getHandlerFunction() === 'monthlyFreeeRegister');
  lines.push('毎月1日の自動登録：' + (auto ? `オン（${FREEE.runHour}時ごろ）` : 'オフ'));
  lines.push('freeeのアプリのコールバックURL：' + freeeRedirectUri_());
  if (props.getProperty('FREEE_REFRESH_TOKEN')) {
    try {
      freeeMaster_();
      lines.push('取引先・勘定科目・税区分・現金口座：すべて見つかりました');
    } catch (err) {
      lines.push('確認でエラー：' + err.message);
    }
  }
  return lines.join('\n');
}

// ---------- 小物 ----------

function previousMonth_() {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const now = new Date();
  const d = new Date(Number(Utilities.formatDate(now, tz, 'yyyy')), Number(Utilities.formatDate(now, tz, 'M')) - 2, 1);
  return d.getFullYear() + String(d.getMonth() + 1).padStart(2, '0');
}

function monthEnd_(ym) {
  const y = Number(ym.slice(0, 4));
  const m = Number(ym.slice(4, 6));
  return `${y}-${String(m).padStart(2, '0')}-${String(new Date(y, m, 0).getDate()).padStart(2, '0')}`;
}

function ymLabel_(ym) {
  return `${ym.slice(0, 4)}年${Number(ym.slice(4, 6))}月`;
}

// 全角・半角のかっこやスペースの違いを気にせず名前を比べる
function normalizeName_(s) {
  return String(s)
    .replace(/（/g, '(')
    .replace(/）/g, ')')
    .replace(/％/g, '%')
    .replace(/[\s　]/g, '');
}

function escapeHtml_(s) {
  return String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function resultText_(r) {
  const yen = (n) => Number(n).toLocaleString('ja-JP') + '円';
  const out = [`【${ymLabel_(r.ym)}分のfreee登録】`];
  if (r.registered.length) {
    out.push('', '登録しました：');
    r.registered.forEach((x) => out.push(`・${x.partner}　${yen(x.amount)}（${x.paid ? '決済済' : '未決済'}）`));
  }
  if (r.skipped.length) {
    out.push('', '登録しなかったもの：');
    r.skipped.forEach((x) => out.push(`・${x.partner}（${x.reason}）`));
  }
  if (r.errors.length) {
    out.push('', 'エラー：');
    r.errors.forEach((x) => out.push(`・${x.partner}：${x.message}`));
    out.push('', '直したあとで、メニュー「freee連携 > 月を指定してfreeeに登録する」から同じ月をもう一度登録してください（登録済みのものは二重になりません）。');
  }
  if (!r.registered.length && !r.errors.length) out.push('', '新しく登録するものはありませんでした。');
  return out.join('\n');
}
