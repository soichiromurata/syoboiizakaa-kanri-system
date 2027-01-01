/**
 * freee会計への月次の売上登録（Google Apps Script）
 *
 * 毎月1日に、前月の月シート（例: 202611）を読んで freee会計 に取引を登録する。
 * どの支払い方法も、売り上げた日ごとに、その日を取引日として1件ずつ登録する。
 *   - 現金 …… 決済済（口座「現金」）。取引先「来店客(現金)」
 *   - クレジットカード・PayPay・メルペイ＋d払い・au PAY …… 未決済（入金時に消し込む）
 * 登録した取引は「freee連携」シートに記録し、同じ取引先・同じ取引日を二重に登録しない。
 * 月の全部の日（休みで0円の日も含む）の入力がそろうまでは登録しない。自動登録は毎日10時ごろに
 * 前月分を確かめ、そろっていなければ未入力の日をメールで知らせ、そろった日に登録して月を確定する。
 *
 * 使い方（初回）
 *   1. freee のアプリ管理で、コールバックURLにこのスクリプトのウェブアプリURLを入れたアプリを作る
 *   2. Apps Script の「プロジェクトの設定 > スクリプト プロパティ」に FREEE_CLIENT_ID と FREEE_CLIENT_SECRET、
 *      FREEE_REDIRECT_URI（「デプロイを管理」に出るウェブアプリのURL）を入れる
 *   3. スプレッドシートのメニュー「freee連携 > freeeと接続する」で許可する
 *   4. メニュー「freee連携 > 自動登録をオンにする」
 * Client ID・Secret はコードに書かない（リポジトリが公開のため）。
 */

const FREEE = {
  companyName: 'しょぼい居酒屋 murameshi', // freee の事業所名
  accountItem: '売上高', // 勘定科目
  taxName: '課税売上10%', // 税区分
  cashWallet: '現金', // 現金売上の決済口座
  runHour: 10, // 毎日何時ごろに前月分を確かめるか（深夜の入力が終わってから）
  remindEveryDays: 3, // 未入力の日が同じままなら、お知らせは何日おきにするか
  logSheet: 'freee連携',
  // 取引先と、月シートのどの列を合計するか。
  // monthly: true は1ヶ月分をまとめて月末日に1件、false は売り上げた日ごとに1件
  lines: [
    { partner: '来店客(現金)', keys: ['cash'], paid: true, monthly: false },
    { partner: '来店客(クレジットカード)', keys: ['credit'], paid: false, monthly: false },
    { partner: '来店客(PayPay)', keys: ['paypay'], paid: false, monthly: false },
    { partner: '来店客(メルペイ・d払い)', keys: ['merpay', 'dbarai'], paid: false, monthly: false },
    { partner: '来店客(auPAY)', keys: ['aupay'], paid: false, monthly: false },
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
    .addItem('自動登録をオンにする（毎日10時に前月分を確認）', 'installMonthlyTrigger')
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

// ---------- 自動登録 ----------

/** 毎日10時ごろに monthlyFreeeRegister を動かす予約を入れる（何度押しても1つだけ） */
function installMonthlyTrigger() {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'monthlyFreeeRegister')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('monthlyFreeeRegister').timeBased().everyDays(1).atHour(FREEE.runHour).create();
  const msg =
    `毎日${FREEE.runHour}時ごろに前月分を確かめ、全部の日（休みで0円の日も含む）の入力がそろっていたら freee に登録します。` +
    'そろっていなければ、未入力の日をメールでお知らせします。';
  try {
    SpreadsheetApp.getUi().alert('freee連携', msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {
    Logger.log(msg);
  }
}

/**
 * 毎日自動で動く。前月分がまだ確定していなければ、入力がそろっているか確かめて登録する。
 *   そろっていない …… 未入力の日をメールで知らせる（同じ内容なら remindEveryDays 日おき）
 *   そろっている …… 登録して結果をメールで知らせ、エラーがなければその月を確定（次からは何もしない）
 */
function monthlyFreeeRegister() {
  const ym = previousMonth_();
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('FREEE_DONE_' + ym)) return;
  const result = registerMonth_(ym);
  const to = Session.getEffectiveUser().getEmail();
  const link = `\n\nスプレッドシート：${SpreadsheetApp.getActive().getUrl()}`;

  if (result.missing) {
    const sig = result.missing.join(',');
    const last = JSON.parse(props.getProperty('FREEE_REMIND_' + ym) || '{}');
    const days = (Date.now() - (last.at || 0)) / (24 * 60 * 60 * 1000);
    if (sig === last.sig && days < FREEE.remindEveryDays - 0.1) return;
    props.setProperty('FREEE_REMIND_' + ym, JSON.stringify({ sig, at: Date.now() }));
    if (to) MailApp.sendEmail(to, `【入力待ち】${ymLabel_(ym)}分に未入力の日があります（freeeにはまだ登録していません）`, resultText_(result) + link);
    return;
  }
  if (!result.errors.length) {
    props.setProperty('FREEE_DONE_' + ym, new Date().toISOString());
    props.deleteProperty('FREEE_REMIND_' + ym);
  }
  // 新しく登録したものもエラーもなければ（すでに全部登録済み）、メールは送らない
  if (!result.registered.length && !result.errors.length) return;
  const subject = result.errors.length
    ? `【要確認】freeeへの${ymLabel_(ym)}分の売上登録でエラーがありました`
    : `freeeに${ymLabel_(ym)}分の売上を登録しました（月の売上を確定）`;
  if (to) MailApp.sendEmail(to, subject, resultText_(result) + link);
}

// ---------- 登録の本体 ----------

/**
 * 指定した月（'YYYYMM'）の売上を freee に登録する。
 * すでに「freee連携」シートに記録がある取引（同じ取引先・同じ取引日）は飛ばすので、何度実行しても二重にならない。
 * 戻り値: { ym, registered: [...], skipped: [...], errors: [...] }（どれも1取引ずつ）
 */
function registerMonth_(ym) {
  const result = { ym, registered: [], skipped: [], errors: [] };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    // 全部の日の入力がそろうまでは登録しない（休みで0円の日も入力が必要）
    const missing = missingDays_(ym);
    if (missing.length) return { ...result, missing };
    const items = monthItems_(ym);
    const done = loggedDeals_(ym);
    const todo = items.filter((item) => {
      if (done.has(item.partner + '|' + item.date)) return result.skipped.push({ ...item, reason: '登録済み' }), false;
      return true;
    });
    FREEE.lines.forEach((line) => {
      if (!items.some((i) => i.partner === line.partner)) result.skipped.push({ partner: line.partner, amount: 0, reason: '売上なし' });
    });
    if (!todo.length) return result;

    const master = freeeMaster_();
    for (const item of todo) {
      try {
        const partnerId = master.partners[normalizeName_(item.partner)];
        if (!partnerId) throw new Error(`freeeに取引先「${item.partner}」が見つかりません`);
        const deal = {
          company_id: master.companyId,
          issue_date: item.date,
          type: 'income',
          partner_id: partnerId,
          details: [{ account_item_id: master.accountItemId, tax_code: master.taxCode, amount: item.amount, description: item.description }],
        };
        if (item.paid) {
          deal.payments = [{ date: item.date, from_walletable_type: 'wallet', from_walletable_id: master.cashWalletId, amount: item.amount }];
        }
        const res = freeeFetch_('post', '/deals', deal);
        writeLog_(ym, item, res.deal.id);
        result.registered.push({ ...item, dealId: res.deal.id });
      } catch (err) {
        result.errors.push({ ...item, message: err.message });
      }
    }
  } catch (err) {
    result.errors.push({ partner: '（全体）', date: '', amount: 0, message: err.message });
  } finally {
    lock.releaseLock();
  }
  return result;
}

/** その月でまだ入力されていない日（'YYYY-MM-DD' の一覧）。シートがなければ全部の日 */
function missingDays_(ym) {
  if (!getMonthSheet_(ym, false)) throw new Error(`「${ym}」のシートがありません`);
  return readMonth_(ym)
    .filter((d) => !d.recorded)
    .map((d) => d.date);
}

/**
 * 月シートを読んで、登録する取引の一覧を作る（金額が0円のものは入れない）。
 *   monthly: true の取引先 …… 1ヶ月の合計を月末日に1件
 *   monthly: false の取引先 …… 売り上げた日ごとに1件（今はすべてこちら）
 */
function monthItems_(ym) {
  const sheet = getMonthSheet_(ym, false);
  if (!sheet) throw new Error(`「${ym}」のシートがありません`);
  const days = readMonth_(ym);
  const cashless = days.reduce((s, d) => s + (d.cashless || 0), 0);
  if (days.length && days[0].hasBreakdown === false && cashless > 0) {
    throw new Error(`「${ym}」は支払い方法の内訳がない旧形式のシートのため、キャッシュレスを取引先ごとに分けられません`);
  }
  const amountOf = (line, d) => line.keys.reduce((s, k) => s + (d[k] || 0), 0);
  const name = (line) => line.partner.replace(/^来店客\(|\)$/g, '');
  const items = [];
  FREEE.lines.forEach((line) => {
    if (line.monthly) {
      const amount = days.reduce((s, d) => s + amountOf(line, d), 0);
      if (amount > 0) {
        items.push({ partner: line.partner, date: monthEnd_(ym), amount, paid: line.paid, description: `${ymLabel_(ym)}分 店舗売上（${name(line)}）` });
      }
    } else {
      days.forEach((d) => {
        const amount = amountOf(line, d);
        if (amount > 0) {
          items.push({ partner: line.partner, date: d.date, amount, paid: line.paid, description: `${dateLabel_(d.date)} 店舗売上（${name(line)}）` });
        }
      });
    }
  });
  return items;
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

// 事業所は名前で探す（ほかの事業所、たとえば法人のほうに登録してしまわないように）
function freeeCompanyId_() {
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty('FREEE_COMPANY_ID');
  if (saved) return Number(saved);
  const company = freeeFetch_('get', '/companies').companies.find(
    (c) => normalizeName_(c.display_name || c.name || '') === normalizeName_(FREEE.companyName)
  );
  if (!company) {
    throw new Error(
      `freeeの事業所「${FREEE.companyName}」につながっていません。` +
        `メニュー「freee連携 > freeeと接続する」から、許可するときに事業所「${FREEE.companyName}」を選んでつなぎ直してください`
    );
  }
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

/** その月に登録済みの取引を「取引先|取引日」の集合で返す */
function loggedDeals_(ym) {
  const sheet = logSheet_();
  const n = sheet.getLastRow() - 1;
  if (n < 1) return new Set();
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const dateText = (v) => (v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v));
  return new Set(
    sheet
      .getRange(2, 1, n, 5)
      .getValues()
      .filter((r) => String(r[0]) === ym)
      .map((r) => String(r[1]) + '|' + dateText(r[4]))
  );
}

function writeLog_(ym, item, dealId) {
  const sheet = logSheet_();
  // 対象月・取引日は数字や日付に変わらないよう文字として入れる
  sheet.appendRow(["'" + ym, item.partner, item.amount, item.paid ? '決済済' : '未決済', "'" + item.date, dealId, new Date()]);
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
  return j.access_token;
}

function freeeClient_() {
  const props = PropertiesService.getScriptProperties();
  // コピーしたときに前後の空白やカギカッコが入っても動くように取り除く
  const clean = (v) => (v || '').trim().replace(/^["'「]+|["'」]+$/g, '').trim();
  const id = clean(props.getProperty('FREEE_CLIENT_ID'));
  const secret = clean(props.getProperty('FREEE_CLIENT_SECRET'));
  if (!id || !secret) {
    throw new Error('スクリプト プロパティに FREEE_CLIENT_ID と FREEE_CLIENT_SECRET を入れてください');
  }
  return { id, secret };
}

// ---------- freee との接続（OAuth） ----------

/**
 * freee から戻ってくるURL（freee のアプリのコールバックURLにこれを入れる）。
 * スクリプト プロパティ FREEE_REDIRECT_URI があればそれを使う。
 * 会社の Google アカウントでは ScriptApp が「/a/macros/会社のドメイン/」入りのURLを返し、
 * 複数のアカウントでログインしていると開けないことがあるため、
 * 「デプロイを管理」に出るURL（…/macros/s/…/exec）を入れておくのが確実。
 */
function freeeRedirectUri_() {
  const saved = (PropertiesService.getScriptProperties().getProperty('FREEE_REDIRECT_URI') || '').trim();
  return saved || ScriptApp.getService().getUrl();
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
    let companyId;
    try {
      companyId = freeeCompanyId_();
    } catch (err) {
      // 違う事業所を選んだときは、その接続を使わないよう消しておく
      ['FREEE_ACCESS_TOKEN', 'FREEE_REFRESH_TOKEN', 'FREEE_EXPIRES_AT'].forEach((k) => props.deleteProperty(k));
      throw err;
    }
    message = `freee連携が完了しました（事業所「${FREEE.companyName}」・ID：${companyId}）。この画面は閉じてかまいません。`;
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
  lines.push('自動登録：' + (auto ? `オン（毎日${FREEE.runHour}時ごろ、前月分の入力がそろったら登録）` : 'オフ'));
  try {
    const ym = previousMonth_();
    if (props.getProperty('FREEE_DONE_' + ym)) lines.push(`${ymLabel_(ym)}分：確定済み（freeeに登録済み）`);
    else if (getMonthSheet_(ym, false)) {
      const missing = missingDays_(ym);
      lines.push(`${ymLabel_(ym)}分：` + (missing.length ? `未入力の日が${missing.length}日あります` : '入力はそろっています（次の自動登録で登録します）'));
    }
  } catch (err) {
    // シートがない月などは表示しない
  }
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

function dateLabel_(date) {
  return `${date.slice(0, 4)}年${Number(date.slice(5, 7))}月${Number(date.slice(8, 10))}日`;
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
  // 取引先ごとに「件数・合計」にまとめる
  const group = (list) => {
    const map = new Map();
    list.forEach((x) => {
      const g = map.get(x.partner) || { partner: x.partner, paid: x.paid, count: 0, amount: 0 };
      g.count++;
      g.amount += x.amount || 0;
      map.set(x.partner, g);
    });
    return [...map.values()];
  };
  const out = [`【${ymLabel_(r.ym)}分のfreee登録】`];
  if (r.missing) {
    const wd = ['日', '月', '火', '水', '木', '金', '土'];
    const label = (d) => `${Number(d.slice(5, 7))}/${Number(d.slice(8, 10))}（${wd[new Date(+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8, 10)).getDay()]}）`;
    out.push(
      '',
      `未入力の日が${r.missing.length}日あるため、まだfreeeに登録していません。`,
      '',
      '未入力の日：' + r.missing.map(label).join('、'),
      '',
      '休みなどで売上が0円の日も、アプリで0のまま「スプレッドシートに記録」を押すか、スプレッドシートのその日の欄に0を入れてください。',
      `全部の日がそろうと、次の${FREEE.runHour}時ごろに自動で登録します（メニューから手動で登録することもできます）。`
    );
    return out.join('\n');
  }
  if (r.registered.length) {
    out.push('', '登録しました：');
    group(r.registered).forEach((g) =>
      out.push(`・${g.partner}　${g.count}件　計${yen(g.amount)}（${g.paid ? '決済済' : '未決済'}）`)
    );
  }
  const already = r.skipped.filter((x) => x.reason === '登録済み');
  if (already.length) {
    out.push('', '登録済みのため飛ばしたもの：');
    group(already).forEach((g) => out.push(`・${g.partner}　${g.count}件`));
  }
  const none = r.skipped.filter((x) => x.reason === '売上なし');
  if (none.length) out.push('', '売上がなかった取引先：' + none.map((x) => x.partner).join('、'));
  if (r.errors.length) {
    out.push('', 'エラー：');
    r.errors.forEach((x) => out.push(`・${x.partner}${x.date ? '（' + dateLabel_(x.date) + '・' + yen(x.amount) + '）' : ''}：${x.message}`));
    out.push('', '直したあとで、メニュー「freee連携 > 月を指定してfreeeに登録する」から同じ月をもう一度登録してください（登録済みのものは二重になりません）。');
  }
  if (!r.registered.length && !r.errors.length) out.push('', '新しく登録するものはありませんでした。');
  return out.join('\n');
}
