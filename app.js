'use strict';

// 支払い方法。gas/Code.gs の PAYMENTS と key・label をそろえること
const PAYMENTS = [
  { key: 'cash', label: '現金' },
  { key: 'credit', label: 'クレジットカード' },
  { key: 'paypay', label: 'PayPay' },
  { key: 'aupay', label: 'au PAY' },
  { key: 'dbarai', label: 'd払い' },
  { key: 'merpay', label: 'メルペイ' },
];
const CASHLESS = PAYMENTS.filter((p) => p.key !== 'cash');
// 旧形式（Excelから取り込んだ月）のシートは「現金」「現金以外」しか列がない
const LEGACY_PAYMENTS = [
  { key: 'cash', label: '現金' },
  { key: 'cashless', label: '現金以外' },
];
// sw.js の VERSION と同じ値にする。設定画面に表示して、新しい版になっているか確かめられるように
const APP_VERSION = 'v15';
const DENOMS = [10000, 5000, 1000, 500, 100, 50, 10, 5, 1];
const WEEKDAYS = ['日', '月', '火', '水', '木', '金', '土'];
// この時刻より前は前日の営業日として扱う（深夜営業のため）
const DAY_CHANGE_HOUR = 5;

// ---------- 端末内の保存 ----------
const store = {
  get(name, fallback) {
    try {
      const v = JSON.parse(localStorage.getItem('mm-' + name));
      return v ?? fallback;
    } catch {
      return fallback;
    }
  },
  set(name, value) {
    try {
      localStorage.setItem('mm-' + name, JSON.stringify(value));
    } catch {
      // 保存できなくても画面は動かす
    }
  },
};
let settings = store.get('settings', { url: '', key: '', float: 50000 });
let months = store.get('months', {}); // { 'YYYYMM': { days: [...], fetchedAt } }
let queue = store.get('queue', []); // 未送信の記録
let register = store.get('register', {}); // { 金種: 枚数 }

// ---------- 共通 ----------
const $ = (id) => document.getElementById(id);
const yen = (n) => '¥' + Math.round(n).toLocaleString('ja-JP');
const toInt = (v) => {
  const n = parseInt(String(v).replace(/[^\d]/g, ''), 10);
  return Number.isFinite(n) ? n : 0;
};
const escapeHtml = (s) =>
  String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const kpi = (label, value, cls = '') =>
  `<div class="kpi ${cls}"><div class="label">${label}</div><div class="value">${value}</div></div>`;

function fmtDate(d) {
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}
function parseDate(s) {
  const [y, m, d] = s.split('-').map(Number);
  return new Date(y, m - 1, d);
}
function addDays(s, n) {
  const d = parseDate(s);
  d.setDate(d.getDate() + n);
  return fmtDate(d);
}
function businessToday() {
  const d = new Date();
  if (d.getHours() < DAY_CHANGE_HOUR) d.setDate(d.getDate() - 1);
  return fmtDate(d);
}
const ymOf = (date) => date.slice(0, 7).replace('-', '');
const salesOf = (day) => (day.cash || 0) + (day.cashless || 0);

// ---------- 計算式（Excelのように「=2000+3000」で計算） ----------
// 金額・人数・枚数の欄で使える。「=」はあってもなくてもよい。＋−×÷とかっこが使える
const CALC_INPUTS = '[data-pay], #e-guests, .reg-row input';
const hasFormula = (v) => /[=＝+＋\-－−ー*＊×xX/／÷]/.test(String(v));

// 式を計算して数を返す。式として正しくなければ null
function calc(text) {
  const src = String(text)
    .replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .replace(/[＋]/g, '+')
    .replace(/[－−ー]/g, '-')
    .replace(/[＊×xX]/g, '*')
    .replace(/[／÷]/g, '/')
    .replace(/（/g, '(')
    .replace(/）/g, ')')
    .replace(/[\s,，¥￥円]/g, '')
    .replace(/^[=＝]/, '');
  let i = 0;
  const peek = () => src[i];
  function expr() {
    let v = term();
    while (peek() === '+' || peek() === '-') v = src[i++] === '+' ? v + term() : v - term();
    return v;
  }
  function term() {
    let v = factor();
    while (peek() === '*' || peek() === '/') {
      if (src[i++] === '*') v *= factor();
      else {
        const d = factor();
        if (d === 0) throw new Error('0で割れません');
        v /= d;
      }
    }
    return v;
  }
  function factor() {
    if (peek() === '-') return i++, -factor();
    if (peek() === '(') {
      i++;
      const v = expr();
      if (src[i++] !== ')') throw new Error('かっこ');
      return v;
    }
    const m = /^\d+(\.\d+)?/.exec(src.slice(i));
    if (!m) throw new Error('数がありません');
    i += m[0].length;
    return Number(m[0]);
  }
  try {
    if (!src) return null;
    const v = expr();
    return i === src.length ? v : null;
  } catch {
    return null;
  }
}

// 欄の値を数にする。打っている途中の式（「2000+」など）は、計算できるところまでで計算する
function amountOf(v) {
  if (!hasFormula(v)) return toInt(v);
  let text = String(v);
  while (text) {
    const r = calc(text);
    if (r !== null) return Math.max(0, Math.round(r));
    text = text.slice(0, -1);
  }
  return 0;
}

// 式を計算して、欄を答えに置き換える
function commitFormula(input) {
  if (!input || !hasFormula(input.value)) return;
  const r = calc(input.value);
  if (r === null) return toast('計算式が正しくありません。打ち直してください');
  const v = Math.max(0, Math.round(r));
  const shown = input.value.replace(/^[=＝]/, '');
  input.value = v ? (input.dataset.pay !== undefined ? v.toLocaleString('ja-JP') : String(v)) : '';
  input.dispatchEvent(new Event('input', { bubbles: true }));
  toast(`${shown} = ${v.toLocaleString('ja-JP')}`);
}

// 「＋ − × ÷ ＝」のボタン。欄の上に移動させて使うので、画面を描き直しても消えないよう
// ここで一度だけ作って持っておく（id で探すと、描き直しで外れたあとは見つからない）
const calcBar = document.createElement('div');
calcBar.id = 'calc-bar';
calcBar.className = 'calc-bar';
calcBar.hidden = true;
calcBar.innerHTML = [
  ['+', '＋', 'たす'],
  ['-', '−', 'ひく'],
  ['*', '×', 'かける'],
  ['/', '÷', 'わる'],
  ['=', '＝', '計算する'],
]
  .map(([op, label, name]) => `<button type="button" data-op="${op}"${op === '=' ? ' class="eq"' : ''} aria-label="${name}">${label}</button>`)
  .join('');
document.body.append(calcBar);

let calcTarget = null;
document.addEventListener('focusin', (e) => {
  if (!e.target.matches(CALC_INPUTS)) return;
  calcTarget = e.target;
  // 欄の上に出す（下だとキーボードに隠れやすいため）
  e.target.closest('.pay-row, .reg-row, .guests').before(calcBar);
  calcBar.hidden = false;
});
document.addEventListener('focusout', (e) => {
  if (!e.target.matches(CALC_INPUTS)) return;
  commitFormula(e.target);
  setTimeout(() => {
    if (!document.activeElement || !document.activeElement.matches(CALC_INPUTS)) calcBar.hidden = true;
  }, 0);
});
document.addEventListener('keydown', (e) => {
  if (e.key !== 'Enter' || !e.target.matches(CALC_INPUTS) || !hasFormula(e.target.value)) return;
  e.preventDefault(); // 式のときはEnterで記録せず、計算だけする
  commitFormula(e.target);
});
// ボタンを押しても欄からカーソルが外れないように（マウスとタッチの両方）
calcBar.addEventListener('mousedown', (e) => e.preventDefault());
calcBar.addEventListener('touchstart', (e) => e.preventDefault(), { passive: false });
calcBar.addEventListener('click', (e) => {
  const b = e.target.closest('[data-op]');
  const input = calcTarget;
  if (!b || !input || !input.isConnected) return; // 描き直しで消えた欄には書かない
  if (b.dataset.op === '=') return commitFormula(input);
  // 欄を開いた直後は全体が選ばれているので、置き換えずに後ろに足す
  let start = input.selectionStart ?? input.value.length;
  let end = input.selectionEnd ?? input.value.length;
  if (start === 0 && end === input.value.length) start = end = input.value.length;
  if (document.activeElement !== input) {
    keepSelection = true;
    input.focus();
    keepSelection = false;
  }
  input.setRangeText(b.dataset.op, start, end, 'end');
  input.dispatchEvent(new Event('input', { bubbles: true }));
});

let toastTimer;
function toast(msg) {
  const el = $('toast');
  el.textContent = msg;
  el.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => el.classList.remove('show'), 2500);
}

// ---------- スプレッドシート連携（Apps Script） ----------
class ApiError extends Error {}

async function api(method, params) {
  if (!settings.url || !settings.key) throw new ApiError('「設定」でスプレッドシート連携URLと合言葉を入れてください');
  let res;
  try {
    if (method === 'GET') {
      const qs = new URLSearchParams({ ...params, key: settings.key });
      res = await fetch(`${settings.url}?${qs}`);
    } else {
      // Content-Type を付けない（text/plain になる）ことで、Apps Script でも CORS が通る
      res = await fetch(settings.url, { method: 'POST', body: JSON.stringify({ ...params, key: settings.key }) });
    }
  } catch {
    throw new Error('network');
  }
  let data;
  try {
    data = await res.json();
  } catch {
    throw new ApiError('スプレッドシートから正しい返事がありません。URLとデプロイ設定（アクセス：全員）を確認してください');
  }
  if (!data.ok) throw new ApiError(data.error || 'スプレッドシート側でエラーが起きました');
  return data;
}

async function fetchMonth(ym) {
  const data = await api('GET', { action: 'month', ym });
  months[ym] = { days: data.days, fetchedAt: Date.now() };
  store.set('months', months);
  return months[ym];
}

// その日のデータ（未送信 > スプレッドシートのキャッシュ の順）
function dayData(date) {
  const q = queue.find((e) => e.date === date);
  if (q) return { ...q, pending: true };
  const m = months[ymOf(date)];
  return m && m.days.find((d) => d.date === date);
}
function isLegacyMonth(ym) {
  const m = months[ym];
  return !!(m && m.days.length && m.days[0].hasBreakdown === false);
}

function enqueue(entry) {
  queue = queue.filter((e) => e.date !== entry.date).concat(entry);
  store.set('queue', queue);
}

let flushing = false;
async function flushQueue() {
  if (flushing || !queue.length) return updateBadge();
  flushing = true;
  let error = null;
  try {
    while (queue.length) {
      const entry = queue[0];
      await api('POST', { action: 'save', entry });
      // 送信中に同じ日の新しい記録が入っていても消さないよう、送った分だけを取り除く
      queue = queue.filter((e) => e !== entry);
      store.set('queue', queue);
      applyToCache(entry);
    }
  } catch (err) {
    error = err;
  } finally {
    flushing = false;
    updateBadge();
  }
  if (error instanceof ApiError) toast(error.message);
  return error;
}

// 送信できた記録を手元の月データにも反映する（読み直さなくても表示が合うように）
function applyToCache(entry) {
  const ym = ymOf(entry.date);
  const m = (months[ym] ||= { days: [], fetchedAt: 0 });
  let day = m.days.find((d) => d.date === entry.date);
  if (!day) {
    // 月シートがその場で作られた場合など
    day = { date: entry.date, hasBreakdown: !isLegacyMonth(ym) };
    m.days.push(day);
    m.days.sort((a, b) => a.date.localeCompare(b.date));
  }
  PAYMENTS.forEach((p) => (day[p.key] = entry[p.key] || 0));
  day.cashless = entry.cashless ?? CASHLESS.reduce((s, p) => s + (entry[p.key] || 0), 0);
  day.guests = entry.guests;
  day.memo = entry.memo;
  day.recorded = true;
  store.set('months', months);
}

function updateBadge() {
  const el = $('net-status');
  if (!navigator.onLine) el.textContent = 'オフライン';
  else if (queue.length) el.textContent = `未送信 ${queue.length}件`;
  else el.textContent = '';
  $('q-info').textContent = queue.length
    ? `未送信の記録が ${queue.length} 件あります（${queue.map((e) => e.date.slice(5)).join('、')}）`
    : '未送信の記録はありません';
  $('q-retry').disabled = !queue.length;
  if ($('view-event').classList.contains('active')) renderEventDay();
}

// ---------- 画面切り替え ----------
function showView(name) {
  document.querySelectorAll('.tab').forEach((t) => t.classList.toggle('active', t.dataset.view === name));
  document.querySelectorAll('.view').forEach((v) => v.classList.toggle('active', v.id === 'view-' + name));
  window.scrollTo(0, 0);
  if (name === 'month') renderMonth(true);
  if (name === 'register') renderRegister();
  if (name === 'event') renderEvent();
}
document.querySelectorAll('.tab').forEach((t) =>
  t.addEventListener('click', () => {
    if (t.dataset.view === 'month') viewYm = ymOf(currentDate);
    showView(t.dataset.view);
  })
);

// ---------- 売上入力 ----------
let currentDate = businessToday();
let dirty = false; // 入力途中ならスプレッドシートの値で上書きしない

function paymentsFor(date) {
  return isLegacyMonth(ymOf(date)) ? LEGACY_PAYMENTS : PAYMENTS;
}

function renderPayInputs(date) {
  $('pay-list').innerHTML = paymentsFor(date)
    .map(
      (p) => `<label class="pay-row"><span class="row-label">${p.label}</span>
        <span class="yen"><input type="text" inputmode="numeric" data-pay="${p.key}" placeholder="0"></span></label>`
    )
    .join('');
}

function readEntry() {
  const entry = { date: currentDate, guests: amountOf($('e-guests').value), memo: $('e-memo').value.trim() };
  PAYMENTS.forEach((p) => (entry[p.key] = 0));
  document.querySelectorAll('[data-pay]').forEach((el) => (entry[el.dataset.pay] = amountOf(el.value)));
  if (entry.cashless === undefined) entry.cashless = CASHLESS.reduce((s, p) => s + entry[p.key], 0);
  return entry;
}

function loadDay(force) {
  if (dirty && !force) return renderEntryState();
  const date = currentDate;
  const d = parseDate(date);
  $('e-date').value = date;
  $('e-date-text').textContent = `${d.getMonth() + 1}月${d.getDate()}日（${WEEKDAYS[d.getDay()]}）`;
  renderPayInputs(date);
  const day = dayData(date);
  const has = day && (day.recorded || day.pending);
  document.querySelectorAll('[data-pay]').forEach((el) => {
    const v = has ? day[el.dataset.pay] : 0;
    el.value = v ? Number(v).toLocaleString('ja-JP') : '';
  });
  $('e-guests').value = has && day.guests ? day.guests : '';
  $('e-memo').value = has ? day.memo || '' : '';
  dirty = false;
  renderEntryState();
  renderTotals();
}

function renderEntryState() {
  const el = $('e-state');
  const day = dayData(currentDate);
  const ym = ymOf(currentDate);
  let text = '', cls = '';
  if (day && day.pending) [text, cls] = ['未送信です（電波が戻ったら自動で送ります）', 'warn'];
  else if (day && day.recorded) [text, cls] = ['スプレッドシートに記録済み（直して記録し直せます）', 'ok'];
  else if (months[ym]) text = 'まだ記録されていません（休みの日も0のまま記録してください）';
  else text = settings.url ? 'スプレッドシートを確認中…' : '「設定」でスプレッドシートと接続してください';
  if (isLegacyMonth(ym)) text += ' ／ この月は旧形式のシートです';
  if (dirty) [text, cls] = ['入力中（まだ記録していません）', 'warn'];
  el.textContent = text;
  el.className = 'state ' + cls;
}

function renderTotals() {
  const e = readEntry();
  const sales = e.cash + e.cashless;
  $('e-totals').innerHTML =
    kpi('店舗売上', yen(sales), 'main') +
    kpi('現金', yen(e.cash)) +
    kpi('現金以外', yen(e.cashless)) +
    kpi('客単価', e.guests ? yen(sales / e.guests) : '-');
}

async function changeDate(date) {
  currentDate = date;
  dirty = false;
  loadDay(true);
  const ym = ymOf(date);
  const m = months[ym];
  if (settings.url && (!m || Date.now() - m.fetchedAt > 60 * 1000)) {
    try {
      await fetchMonth(ym);
    } catch (err) {
      if (err instanceof ApiError) toast(err.message);
    }
    if (currentDate === date) loadDay(false);
  }
}

document.querySelectorAll('[data-day]').forEach((b) =>
  b.addEventListener('click', () => changeDate(addDays(currentDate, Number(b.dataset.day))))
);
$('e-date').addEventListener('change', () => $('e-date').value && changeDate($('e-date').value));

$('entry-form').addEventListener('input', (e) => {
  if (e.target.dataset.pay !== undefined && !hasFormula(e.target.value)) {
    // 3桁区切りで見やすくする（計算式を打っている途中はそのまま）
    const n = toInt(e.target.value);
    e.target.value = e.target.value === '' ? '' : n.toLocaleString('ja-JP');
  }
  dirty = true;
  renderEntryState();
  renderTotals();
});
document.querySelectorAll('[data-guest]').forEach((b) =>
  b.addEventListener('click', () => {
    $('e-guests').value = Math.max(0, amountOf($('e-guests').value) + Number(b.dataset.guest)) || '';
    dirty = true;
    renderEntryState();
    renderTotals();
  })
);
// 金額欄をタップしたら全選択して、そのまま打ち直せるように
// （すでに打ち始めていたり、計算ボタンから戻ってきたときは選ばない）
let keepSelection = false;
document.addEventListener('focusin', (e) => {
  if (!e.target.matches(CALC_INPUTS) || keepSelection) return;
  const before = e.target.value;
  setTimeout(() => e.target.value === before && e.target.select(), 0);
});

$('entry-form').addEventListener('submit', async (e) => {
  e.preventDefault();
  document.querySelectorAll(CALC_INPUTS).forEach((el) => hasFormula(el.value) && commitFormula(el));
  const entry = readEntry();
  if (!settings.url) {
    toast('先に「設定」でスプレッドシートと接続してください');
    return showView('settings');
  }
  const btn = $('save-btn');
  btn.disabled = true;
  btn.textContent = '記録中…';
  enqueue(entry);
  const err = await flushQueue();
  btn.disabled = false;
  btn.textContent = 'スプレッドシートに記録';
  if (!err) {
    dirty = false;
    toast(`${entry.date.slice(5).replace('-', '/')} を記録しました（${yen(entry.cash + entry.cashless)}・${entry.guests}人）`);
  } else if (!(err instanceof ApiError)) {
    dirty = false;
    toast('電波がないので端末に保存しました。つながったら自動で送ります');
  }
  renderEntryState();
});

$('open-register').addEventListener('click', () => showView('register'));

// ---------- 月の記録 ----------
let viewYm = ymOf(currentDate);

async function renderMonth(refresh) {
  const ym = viewYm;
  $('m-title').textContent = `${ym.slice(0, 4)}年${Number(ym.slice(4))}月`;
  drawMonth(ym);
  if (!refresh || !settings.url) return;
  const m = months[ym];
  if (m && Date.now() - m.fetchedAt < 60 * 1000 && refresh !== 'force') return;
  $('m-state').textContent = 'スプレッドシートから読み込み中…';
  $('m-state').className = 'state';
  try {
    await fetchMonth(ym);
    if (viewYm === ym) drawMonth(ym);
  } catch (err) {
    $('m-state').textContent = err instanceof ApiError ? err.message : '電波がないため、前回読み込んだ内容を表示しています';
    $('m-state').className = 'state warn';
  }
}

function drawMonth(ym) {
  const m = months[ym];
  const state = $('m-state');
  if (!m) {
    state.textContent = settings.url ? 'この月のデータはまだ読み込んでいません' : '「設定」でスプレッドシートと接続してください';
    state.className = 'state';
    $('m-kpis').innerHTML = $('m-pays').innerHTML = '';
    $('m-days').innerHTML = '<div class="empty">データがありません</div>';
    $('m-missing-wrap').hidden = true;
    return;
  }
  // 未送信の記録も重ねて表示する
  const days = m.days.map((d) => dayData(d.date) || d);
  const open = days.filter((d) => salesOf(d) > 0 || d.guests > 0);
  const total = open.reduce((s, d) => s + salesOf(d), 0);
  const guests = open.reduce((s, d) => s + d.guests, 0);
  const pending = days.filter((d) => d.pending).length;

  state.textContent =
    `${new Date(m.fetchedAt).toLocaleString('ja-JP', { month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit' })} に読み込み` +
    (pending ? `（未送信 ${pending}件を含む）` : '');
  state.className = 'state' + (pending ? ' warn' : '');

  $('m-kpis').innerHTML =
    kpi('売上合計', yen(total), 'main') +
    kpi('客数', guests.toLocaleString('ja-JP') + '人') +
    kpi('客単価', guests ? yen(total / guests) : '-') +
    kpi('営業日数', open.length + '日') +
    kpi('1日平均売上', open.length ? yen(total / open.length) : '-');

  // まだ入力していない日（今日の営業日まで）。休みの日も0で記録しないと freee に登録されない
  const today = businessToday();
  const missing = days.filter((d) => d.date <= today && !d.recorded && !d.pending);
  $('m-missing-wrap').hidden = !missing.length;
  $('m-missing').innerHTML = missing
    .map((d) => {
      const dt = parseDate(d.date);
      return `<button type="button" data-date="${d.date}">${dt.getMonth() + 1}/${dt.getDate()}（${WEEKDAYS[dt.getDay()]}）</button>`;
    })
    .join('');

  const legacy = isLegacyMonth(ym);
  const pays = legacy ? LEGACY_PAYMENTS : PAYMENTS;
  const sums = pays.map((p) => days.reduce((s, d) => s + (d[p.key] || 0), 0));
  const max = Math.max(1, ...sums);
  $('m-pays').innerHTML =
    pays
      .map(
        (p, i) => `<div class="bar-row"><span>${p.label}</span>
          <div class="bar-track"><div class="bar" style="width:${(sums[i] / max) * 100}%"></div></div>
          <span class="num">${yen(sums[i])}<br><span class="sub">${total ? ((sums[i] / total) * 100).toFixed(1) : '0.0'}%</span></span></div>`
      )
      .join('') + (legacy ? '<p class="hint" style="padding:0 12px">この月は旧形式のため内訳はありません</p>' : '');

  $('m-days').innerHTML = open.length
    ? open
        .map((d) => {
          const dt = parseDate(d.date);
          const wd = dt.getDay();
          return `<button type="button" class="day" data-date="${d.date}">
            <span class="wd-${wd}">${dt.getMonth() + 1}/${dt.getDate()}（${WEEKDAYS[wd]}）</span>
            <span class="sub">${d.guests}人${d.guests ? '・単価' + yen(salesOf(d) / d.guests) : ''}${d.pending ? '・未送信' : ''}${d.memo ? '・' + escapeHtml(d.memo) : ''}</span>
            <span class="num"><b>${yen(salesOf(d))}</b></span></button>`;
        })
        .join('')
    : '<div class="empty">この月の記録はまだありません</div>';
}

document.querySelectorAll('[data-month]').forEach((b) =>
  b.addEventListener('click', () => {
    const d = parseDate(viewYm.slice(0, 4) + '-' + viewYm.slice(4) + '-01');
    d.setMonth(d.getMonth() + Number(b.dataset.month));
    viewYm = ymOf(fmtDate(d));
    renderMonth(true);
  })
);
$('m-reload').addEventListener('click', () => renderMonth('force'));
$('m-missing').addEventListener('click', (e) => {
  const btn = e.target.closest('[data-date]');
  if (!btn) return;
  showView('entry');
  changeDate(btn.dataset.date);
});
$('m-days').addEventListener('click', (e) => {
  const btn = e.target.closest('[data-date]');
  if (!btn) return;
  showView('entry');
  changeDate(btn.dataset.date);
});

// ---------- レジ金計算 ----------
$('reg-list').innerHTML = DENOMS.map(
  (d) => `<div class="reg-row">
    <span class="denom">${d.toLocaleString('ja-JP')}円</span>
    <div class="stepper">
      <button type="button" class="step" data-reg-step="-1" data-denom="${d}" aria-label="1枚減らす">−</button>
      <input type="text" inputmode="numeric" data-denom="${d}" placeholder="0">
      <button type="button" class="step" data-reg-step="1" data-denom="${d}" aria-label="1枚増やす">＋</button>
    </div>
    <span class="amount" id="reg-amt-${d}"></span>
  </div>`
).join('');

function registerTotal() {
  return DENOMS.reduce((s, d) => s + d * (register[d] || 0), 0);
}

function renderRegister() {
  DENOMS.forEach((d) => {
    const input = document.querySelector(`input[data-denom="${d}"]`);
    if (document.activeElement !== input) input.value = register[d] ? register[d] : '';
    $('reg-amt-' + d).textContent = register[d] ? yen(d * register[d]) : '';
  });
  const total = registerTotal();
  const float = Number(settings.float) || 0;
  const diff = total - float;
  const entered = readEntry().cash;
  $('reg-totals').innerHTML =
    kpi('レジの現金 合計', yen(total), 'main') +
    kpi('釣銭準備金', yen(float)) +
    kpi('差額（現金売上）', (diff < 0 ? '−' : '') + yen(Math.abs(diff))) +
    kpi('入力した現金売上との差', entered ? (diff - entered >= 0 ? '+' : '−') + yen(Math.abs(diff - entered)) : '-');
}

$('reg-list').addEventListener('input', (e) => {
  const d = e.target.dataset.denom;
  if (!d) return;
  register[d] = amountOf(e.target.value);
  store.set('register', register);
  renderRegister();
});
$('reg-list').addEventListener('click', (e) => {
  const b = e.target.closest('[data-reg-step]');
  if (!b) return;
  const d = b.dataset.denom;
  register[d] = Math.max(0, (register[d] || 0) + Number(b.dataset.regStep));
  store.set('register', register);
  renderRegister();
});
$('reg-clear').addEventListener('click', () => {
  if (!confirm('数えた枚数をすべて0に戻しますか？')) return;
  register = {};
  store.set('register', register);
  renderRegister();
});
$('reg-apply').addEventListener('click', () => {
  const diff = registerTotal() - (Number(settings.float) || 0);
  if (diff < 0) return toast('レジの現金が釣銭準備金より少ないです。枚数を確認してください');
  showView('entry');
  const input = document.querySelector('[data-pay="cash"]');
  input.value = diff.toLocaleString('ja-JP');
  dirty = true;
  renderEntryState();
  renderTotals();
  toast(`現金売上に ${yen(diff)} を入れました。確認して「スプレッドシートに記録」を押してください`);
});

// ---------- イベント（祭りなどでの販売） ----------
// 会計のたびに、その日の合計をスプレッドシートに記録する（全額現金、1回の会計＝客数1人）
let ev = store.get('event', {
  menu: [
    { name: '唐揚げ', price: 700 },
    { name: 'ビール', price: 500 },
    { name: 'ハイボール', price: 500 },
  ],
  days: {}, // { 'YYYY-MM-DD': [{ time, items: [{ name, price, qty }], total }] }
});
let cart = [];
const saveEv = () => store.set('event', ev);
// イベントの日付。null のあいだは「今日」（深夜5時までは前日）。アプリを開き直すと今日に戻る
let evDateSel = null;
const evDate = () => evDateSel || businessToday();
function setEvDate(date) {
  evDateSel = date === businessToday() ? null : date;
  renderEvent();
}
const sumItems = (items) => items.reduce((s, i) => s + i.price * i.qty, 0);
const sellable = () => ev.menu.filter((m) => m.name.trim() && m.price > 0);

function renderEvent() {
  const date = evDate();
  const d = parseDate(date);
  $('ev-title').textContent = `${d.getMonth() + 1}月${d.getDate()}日（${WEEKDAYS[d.getDay()]}）`;
  $('ev-date').value = date;
  $('ev-date-note').hidden = date === businessToday();
  const items = sellable();
  if (!items.length) $('ev-setup').hidden = false;
  if (!$('ev-setup').hidden) renderMenuEdit();
  const inCart = (name) => cart.filter((c) => c.name === name).reduce((s, c) => s + c.qty, 0);
  $('ev-items').innerHTML = items
    .map(
      (m, i) => `<button type="button" class="ev-item" data-item="${ev.menu.indexOf(m)}">
        <span class="name">${escapeHtml(m.name)}</span><span class="price">${yen(m.price)}</span>
        <span class="count">${inCart(m.name) ? `カゴに${inCart(m.name)}個` : '&nbsp;'}</span></button>`
    )
    .join('');
  renderCart();
  renderEventDay();
}

function renderCart() {
  $('ev-cart-lines').innerHTML = cart.length
    ? cart
        .map(
          (c, i) => `<div class="ev-line"><span><b>${escapeHtml(c.name)}</b><br><span class="sub">${yen(c.price)}</span></span>
          <div class="stepper"><button type="button" class="step" data-cart="${i}" data-step="-1" aria-label="1つ減らす">−</button>
          <input type="text" value="${c.qty}" readonly tabindex="-1">
          <button type="button" class="step" data-cart="${i}" data-step="1" aria-label="1つ増やす">＋</button></div>
          <span class="num"><b>${yen(c.price * c.qty)}</b></span></div>`
        )
        .join('')
    : '<div class="empty">メニューをタップして選んでください</div>';
  const total = sumItems(cart);
  $('ev-cart-total').textContent = yen(total);
  $('ev-checkout').disabled = !cart.length;
}

function renderEventDay() {
  const date = evDate();
  const txs = ev.days[date] || [];
  const total = txs.reduce((s, t) => s + t.total, 0);
  const sync = $('ev-sync');
  const day = dayData(date);
  const recorded = (ev.sent || {})[date];
  const changed = recorded !== undefined ? recorded !== eventSignature(txs) : txs.length > 0;
  if (!txs.length && recorded === undefined) [sync.textContent, sync.className] = ['まだ会計はありません', 'state'];
  else if (changed) {
    [sync.textContent, sync.className] = [
      recorded === undefined ? 'まだスプレッドシートに記録していません' : '記録したあとに会計・取消がありました。もう一度記録してください',
      'state warn',
    ];
  } else if (day && day.pending) [sync.textContent, sync.className] = ['未送信です（電波が戻ったら自動で送ります）', 'state warn'];
  else [sync.textContent, sync.className] = ['スプレッドシートに記録済み', 'state ok'];
  $('ev-record').disabled = !changed;

  $('ev-kpis').innerHTML =
    kpi('イベント売上', yen(total), 'main') + kpi('客数（会計数）', txs.length + '人') + kpi('客単価', txs.length ? yen(total / txs.length) : '-');

  const byItem = itemTotals(txs);
  $('ev-item-sum').innerHTML = byItem.length
    ? byItem.map((i) => `<div class="ev-sum-row"><span>${escapeHtml(i.label)}</span><span class="num">${i.qty}個</span><span class="num">${yen(i.amount)}</span></div>`).join('')
    : '<div class="empty">売れたメニューはまだありません</div>';

  $('ev-history').innerHTML = txs.length
    ? txs
        .map((t, i) => ({ t, i }))
        .reverse()
        .map(
          ({ t, i }) => `<div class="ev-hist"><span class="sub">${t.time}</span>
          <span>${t.items.map((x) => `${escapeHtml(x.name)}×${x.qty}`).join('、')}</span>
          <span class="num"><b>${yen(t.total)}</b></span>
          <button type="button" data-undo="${i}">取消</button></div>`
        )
        .join('')
    : '<div class="empty">まだ会計はありません</div>';
}

function itemTotals(txs) {
  const map = new Map();
  txs.forEach((t) =>
    t.items.forEach((x) => {
      const k = x.name + '@' + x.price;
      const cur = map.get(k) || { name: x.name, price: x.price, qty: 0, amount: 0 };
      cur.qty += x.qty;
      cur.amount += x.price * x.qty;
      map.set(k, cur);
    })
  );
  // 途中で値段を変えた（たたき売りなど）メニューは、値段ごとに分けて「唐揚げ(500円)」と表示する
  const rows = [...map.values()];
  const priceCount = rows.reduce((c, r) => ((c[r.name] = (c[r.name] || 0) + 1), c), {});
  rows.forEach((r) => (r.label = priceCount[r.name] > 1 ? `${r.name}(${r.price.toLocaleString('ja-JP')}円)` : r.name));
  return rows;
}

// その日のイベント売上をまとめてスプレッドシートに送る（同じ日の記録は上書き）
// 記録した内容の目印（会計数・合計・内訳）。今の会計と違えば「まだ記録していない」とわかる
function eventSignature(txs) {
  return `${txs.length}|${txs.reduce((s, t) => s + t.total, 0)}|${eventMemo(txs)}`;
}
function eventMemo(txs) {
  return txs.length ? 'イベント：' + itemTotals(txs).map((i) => `${i.label}×${i.qty}`).join('、') : '';
}

// その日のイベント売上をまとめてスプレッドシートに記録する（「スプレッドシートに記録」ボタン）。
// 全額現金・1回の会計＝客数1人で、その日の行を上書きする。入力画面でもその日が「記録済み」になる
async function recordEventDay(date) {
  const txs = ev.days[date] || [];
  const entry = { date, guests: txs.length, cashless: 0, memo: eventMemo(txs) };
  PAYMENTS.forEach((p) => (entry[p.key] = 0));
  entry.cash = txs.reduce((s, t) => s + t.total, 0);
  enqueue(entry);
  (ev.sent ||= {})[date] = eventSignature(txs);
  saveEv();
  renderEventDay();
  const err = await flushQueue();
  renderEventDay();
  if (currentDate === date && !dirty) loadDay(false);
  if (!err) toast(`${Number(date.slice(5, 7))}/${Number(date.slice(8, 10))} のイベント売上を記録しました（${yen(entry.cash)}・${entry.guests}人）`);
  else if (!(err instanceof ApiError)) toast('電波がないので端末に保存しました。つながったら自動で送ります');
}

// メニューをタップするたびにカゴに1個ずつ入れる（多すぎたらカゴの「−」で減らす）
$('ev-items').addEventListener('click', (e) => {
  const b = e.target.closest('[data-item]');
  if (!b) return;
  const item = ev.menu[Number(b.dataset.item)];
  const line = cart.find((c) => c.name === item.name && c.price === item.price);
  if (line) line.qty += 1;
  else cart.push({ name: item.name, price: item.price, qty: 1 });
  if (navigator.vibrate) navigator.vibrate(15);
  renderEvent();
});

$('ev-cart-lines').addEventListener('click', (e) => {
  const b = e.target.closest('[data-cart]');
  if (!b) return;
  const line = cart[Number(b.dataset.cart)];
  line.qty += Number(b.dataset.step);
  if (line.qty <= 0) cart.splice(Number(b.dataset.cart), 1);
  renderEvent();
});
$('ev-clear').addEventListener('click', () => {
  cart = [];
  renderEvent();
});

$('ev-checkout').addEventListener('click', () => {
  if (!cart.length) return;
  if (!settings.url) {
    toast('先に「設定」でスプレッドシートと接続してください');
    return showView('settings');
  }
  const date = evDate();
  const total = sumItems(cart);
  const now = new Date();
  (ev.days[date] ||= []).push({
    time: `${now.getHours()}:${String(now.getMinutes()).padStart(2, '0')}`,
    items: cart.map((c) => ({ ...c })),
    total,
  });
  saveEv();
  const count = ev.days[date].length;
  cart = [];
  renderEvent();
  toast(`会計しました ${yen(total)}・${evDateSel ? `${Number(date.slice(5, 7))}/${Number(date.slice(8, 10))}の` : '今日'}${count}人目`);
});

$('ev-history').addEventListener('click', (e) => {
  const b = e.target.closest('[data-undo]');
  if (!b) return;
  const date = evDate();
  const t = ev.days[date][Number(b.dataset.undo)];
  if (!confirm(`${t.time} の会計（${yen(t.total)}）を取り消しますか？`)) return;
  ev.days[date].splice(Number(b.dataset.undo), 1);
  saveEv();
  renderEvent();
});

$('ev-record').addEventListener('click', () => {
  if (!settings.url) {
    toast('先に「設定」でスプレッドシートと接続してください');
    return showView('settings');
  }
  const date = evDate();
  const txs = ev.days[date] || [];
  // その日に店舗の売上がすでに記録されていたら、上書きしてよいか確認する（イベントで記録した分は除く）
  const day = dayData(date);
  if ((ev.sent || {})[date] === undefined && day && (day.recorded || day.pending) && salesOf(day) > 0) {
    const ok = confirm(`この日はすでに ${yen(salesOf(day))} の売上が記録されています。\nイベントの売上で上書きしますか？`);
    if (!ok) return;
  }
  const total = txs.reduce((s, t) => s + t.total, 0);
  if (!confirm(`${Number(date.slice(5, 7))}/${Number(date.slice(8, 10))} のイベント売上をスプレッドシートに記録します。\n現金 ${yen(total)}・客数 ${txs.length}人\nよろしいですか？`)) return;
  recordEventDay(date);
});

document.querySelectorAll('[data-ev-day]').forEach((b) =>
  b.addEventListener('click', () => setEvDate(addDays(evDate(), Number(b.dataset.evDay))))
);
$('ev-date').addEventListener('change', () => $('ev-date').value && setEvDate($('ev-date').value));
$('ev-today').addEventListener('click', () => setEvDate(businessToday()));

// メニュー設定
function renderMenuEdit() {
  $('ev-menu-edit').innerHTML = ev.menu
    .map(
      (m, i) => `<div class="ev-edit-row">
        <input type="text" data-edit="${i}" data-field="name" value="${escapeHtml(m.name)}" placeholder="名前（例：唐揚げ）">
        <span class="yen"><input type="text" inputmode="numeric" data-edit="${i}" data-field="price" value="${m.price ? m.price.toLocaleString('ja-JP') : ''}" placeholder="値段"></span>
        <button type="button" data-del="${i}" aria-label="削除">✕</button></div>`
    )
    .join('');
}
$('ev-setup-toggle').addEventListener('click', () => {
  $('ev-setup').hidden = !$('ev-setup').hidden;
  renderEvent();
});
$('ev-menu-edit').addEventListener('input', (e) => {
  const i = e.target.dataset.edit;
  if (i === undefined) return;
  if (e.target.dataset.field === 'price') {
    ev.menu[i].price = toInt(e.target.value);
    e.target.value = e.target.value === '' ? '' : ev.menu[i].price.toLocaleString('ja-JP');
  } else {
    ev.menu[i].name = e.target.value;
  }
  saveEv();
});
$('ev-menu-edit').addEventListener('click', (e) => {
  const b = e.target.closest('[data-del]');
  if (!b) return;
  const m = ev.menu[Number(b.dataset.del)];
  if (m.name && !confirm(`「${m.name}」を削除しますか？`)) return;
  ev.menu.splice(Number(b.dataset.del), 1);
  saveEv();
  renderMenuEdit();
});
$('ev-add-item').addEventListener('click', () => {
  ev.menu.push({ name: '', price: 0 });
  saveEv();
  renderMenuEdit();
  const inputs = document.querySelectorAll('#ev-menu-edit [data-field="name"]');
  inputs[inputs.length - 1].focus();
});
$('ev-setup-done').addEventListener('click', () => {
  ev.menu = ev.menu.filter((m) => m.name.trim() || m.price);
  saveEv();
  if (!sellable().length) return toast('名前と値段の入ったメニューを1つ以上入れてください');
  $('ev-setup').hidden = true;
  renderEvent();
});

// ---------- 設定 ----------
function fillSettings() {
  $('s-url').value = settings.url;
  $('s-key').value = settings.key;
  $('s-float').value = settings.float;
}
$('settings-form').addEventListener('submit', async (e) => {
  e.preventDefault();
  settings = { url: $('s-url').value.trim(), key: $('s-key').value.trim(), float: toInt($('s-float').value) };
  store.set('settings', settings);
  const msg = $('s-msg');
  msg.textContent = '接続テスト中…';
  msg.className = 'state';
  try {
    const data = await api('GET', { action: 'ping' });
    msg.textContent = `接続できました：「${data.name}」`;
    msg.className = 'state ok';
    months = {};
    store.set('months', months);
    flushQueue();
    changeDate(currentDate);
  } catch (err) {
    msg.textContent = err instanceof ApiError ? err.message : '接続できません。電波とURLを確認してください';
    msg.className = 'state err';
  }
});
$('q-retry').addEventListener('click', async () => {
  const err = await flushQueue();
  if (!err) toast('未送信の記録を送りました');
  else if (!(err instanceof ApiError)) toast('まだ電波がつながりません');
  loadDay(false);
});

// ---------- 連打で画面が拡大されないようにする ----------
// iPhoneのSafariは素早い2回タップを「拡大」と受け取ってしまう（CSSの touch-action だけでは止まらない）。
// ボタンは指を離した時点でこちらでクリックとして処理し、拡大の動きを取り消す。
// 指を動かした（スクロールした）ときはタップとして扱わない。
let touchStart = null;
document.addEventListener(
  'touchstart',
  (e) => {
    const t = e.touches[0];
    touchStart = e.touches.length === 1 ? { x: t.clientX, y: t.clientY, button: e.target.closest('button') } : null;
  },
  { passive: true }
);
document.addEventListener(
  'touchend',
  (e) => {
    const start = touchStart;
    touchStart = null;
    const button = e.target.closest('button');
    if (!start || !button || button !== start.button || button.disabled) return;
    const t = e.changedTouches[0];
    if (Math.abs(t.clientX - start.x) > 10 || Math.abs(t.clientY - start.y) > 10) return;
    e.preventDefault(); // 拡大と、あとから来る通常のクリックを止める
    button.click();
  },
  { passive: false }
);
// 念のため、ダブルタップ（dblclick）による拡大も止める
document.addEventListener('dblclick', (e) => e.preventDefault(), { passive: false });

// ---------- 起動 ----------
window.addEventListener('online', () => flushQueue().then(() => loadDay(false)));
window.addEventListener('offline', updateBadge);
document.addEventListener('visibilitychange', () => {
  if (document.visibilityState === 'visible') flushQueue();
});
if ('serviceWorker' in navigator) {
  // 新しい版が届いたら1回だけ読み込み直して、すぐに新しい画面にする（初めて開いたときは除く）
  const hadController = !!navigator.serviceWorker.controller;
  let reloaded = false;
  navigator.serviceWorker.addEventListener('controllerchange', () => {
    if (!hadController || reloaded) return;
    reloaded = true;
    location.reload();
  });
  navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' }).catch(() => {});
}
$('app-version').textContent = `アプリのバージョン：${APP_VERSION}`;

fillSettings();
updateBadge();
changeDate(currentDate);
flushQueue();
if (!settings.url) showView('settings');
