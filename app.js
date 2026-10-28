'use strict';

// 支払い方法の定義。増やす場合はここに追加するだけでよい
const PAYMENTS = [
  { key: 'cash', label: '現金' },
  { key: 'credit', label: 'クレジットカード' },
  { key: 'paypay', label: 'PayPay' },
  { key: 'aupay', label: 'au PAY' },
  { key: 'dbarai', label: 'd払い' },
  { key: 'merpay', label: 'メルペイ' },
];
const WEEKDAYS = ['日', '月', '火', '水', '木', '金', '土'];
const STORAGE_KEY = 'murameshi-sales-v1';

// ---------- データ保存 ----------
// records: { 'YYYY-MM-DD': { payments: {cash: 0, ...}, guests, groups, memo } }
function loadRecords() {
  try {
    return JSON.parse(localStorage.getItem(STORAGE_KEY)) || {};
  } catch {
    return {};
  }
}
function saveRecords(records) {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(records));
}
let records = loadRecords();

// ---------- 共通 ----------
const $ = (id) => document.getElementById(id);
const yen = (n) => '¥' + Math.round(n).toLocaleString('ja-JP');
const num = (n) => Math.round(n).toLocaleString('ja-JP');
const pct = (n) => (n * 100).toFixed(1) + '%';
const toInt = (v) => {
  const n = parseInt(v, 10);
  return Number.isFinite(n) && n > 0 ? n : 0;
};
const escapeHtml = (s) =>
  String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

function todayStr() {
  const d = new Date();
  d.setMinutes(d.getMinutes() - d.getTimezoneOffset());
  return d.toISOString().slice(0, 10);
}
function weekdayOf(dateStr) {
  const [y, m, d] = dateStr.split('-').map(Number);
  return new Date(y, m - 1, d).getDay();
}
function totalOf(rec) {
  return PAYMENTS.reduce((s, p) => s + (rec.payments[p.key] || 0), 0);
}
function datesInMonth(month) {
  return Object.keys(records).filter((d) => d.startsWith(month + '-')).sort();
}
function kpi(label, value) {
  return `<div class="kpi"><div class="label">${label}</div><div class="value">${value}</div></div>`;
}

// ---------- タブ ----------
document.querySelectorAll('.tab').forEach((btn) => {
  btn.addEventListener('click', () => showTab(btn.dataset.tab));
});
function showTab(name) {
  document.querySelectorAll('.tab').forEach((b) => b.classList.toggle('active', b.dataset.tab === name));
  document.querySelectorAll('.panel').forEach((p) => p.classList.toggle('active', p.id === 'tab-' + name));
  if (name === 'daily') renderDaily();
  if (name === 'monthly') renderMonthly();
}

// ---------- 日次入力 ----------
$('payment-inputs').innerHTML = PAYMENTS.map(
  (p) => `<label>${p.label}<input type="number" min="0" step="1" inputmode="numeric" data-pay="${p.key}"></label>`
).join('');

function readForm() {
  const payments = {};
  document.querySelectorAll('[data-pay]').forEach((el) => (payments[el.dataset.pay] = toInt(el.value)));
  return {
    payments,
    guests: toInt($('f-guests').value),
    groups: toInt($('f-groups').value),
    memo: $('f-memo').value.trim(),
  };
}

function fillForm(date) {
  const rec = records[date];
  document.querySelectorAll('[data-pay]').forEach((el) => {
    el.value = rec && rec.payments[el.dataset.pay] ? rec.payments[el.dataset.pay] : '';
  });
  $('f-guests').value = rec && rec.guests ? rec.guests : '';
  $('f-groups').value = rec && rec.groups ? rec.groups : '';
  $('f-memo').value = rec ? rec.memo || '' : '';
  $('btn-delete').style.display = rec ? '' : 'none';
  $('entry-msg').textContent = rec ? 'この日は入力済みです。修正して保存できます。' : '';
  updateEntrySummary();
}

function updateEntrySummary() {
  const rec = readForm();
  const total = totalOf(rec);
  const cashless = total - rec.payments.cash;
  $('entry-summary').innerHTML =
    kpi('売上合計', yen(total)) +
    kpi('うちキャッシュレス', `${yen(cashless)}<small> (${total ? pct(cashless / total) : '-'})</small>`) +
    kpi('客単価', rec.guests ? yen(total / rec.guests) : '-') +
    kpi('組単価', rec.groups ? yen(total / rec.groups) : '-');
}

$('f-date').addEventListener('change', () => fillForm($('f-date').value));
$('entry-form').addEventListener('input', (e) => {
  if (e.target.id !== 'f-date') updateEntrySummary();
});
$('entry-form').addEventListener('submit', (e) => {
  e.preventDefault();
  const date = $('f-date').value;
  if (!date) return;
  records[date] = readForm();
  saveRecords(records);
  $('btn-delete').style.display = '';
  $('entry-msg').textContent = `${date} のデータを保存しました（合計 ${yen(totalOf(records[date]))}）`;
});
$('btn-delete').addEventListener('click', () => {
  const date = $('f-date').value;
  if (!records[date] || !confirm(`${date} のデータを削除しますか？`)) return;
  delete records[date];
  saveRecords(records);
  fillForm(date);
  $('entry-msg').textContent = `${date} のデータを削除しました`;
});

// ---------- 日別一覧 ----------
function renderDaily() {
  const month = $('daily-month').value;
  const dates = datesInMonth(month);
  const head =
    '<tr><th>日付</th>' +
    PAYMENTS.map((p) => `<th>${p.label}</th>`).join('') +
    '<th>合計</th><th>来客数</th><th>組数</th><th>客単価</th><th>メモ</th></tr>';
  if (!dates.length) {
    $('daily-table').innerHTML = head + `<tr><td colspan="${PAYMENTS.length + 6}">データがありません</td></tr>`;
    return;
  }
  const sum = { payments: {}, guests: 0, groups: 0 };
  PAYMENTS.forEach((p) => (sum.payments[p.key] = 0));
  const rows = dates.map((d) => {
    const r = records[d];
    const total = totalOf(r);
    PAYMENTS.forEach((p) => (sum.payments[p.key] += r.payments[p.key] || 0));
    sum.guests += r.guests;
    sum.groups += r.groups;
    return (
      `<tr class="clickable" data-date="${d}"><td>${d.slice(5)}(${WEEKDAYS[weekdayOf(d)]})</td>` +
      PAYMENTS.map((p) => `<td class="num">${num(r.payments[p.key] || 0)}</td>`).join('') +
      `<td class="num"><b>${num(total)}</b></td><td class="num">${r.guests}</td><td class="num">${r.groups}</td>` +
      `<td class="num">${r.guests ? num(total / r.guests) : '-'}</td><td>${escapeHtml(r.memo || '')}</td></tr>`
    );
  });
  const sumTotal = totalOf(sum);
  const totalRow =
    '<tr class="total"><td>合計</td>' +
    PAYMENTS.map((p) => `<td class="num">${num(sum.payments[p.key])}</td>`).join('') +
    `<td class="num">${num(sumTotal)}</td><td class="num">${sum.guests}</td><td class="num">${sum.groups}</td>` +
    `<td class="num">${sum.guests ? num(sumTotal / sum.guests) : '-'}</td><td></td></tr>`;
  $('daily-table').innerHTML = head + rows.join('') + totalRow;
}
$('daily-month').addEventListener('change', renderDaily);
$('daily-table').addEventListener('click', (e) => {
  const tr = e.target.closest('tr[data-date]');
  if (!tr) return;
  $('f-date').value = tr.dataset.date;
  fillForm(tr.dataset.date);
  showTab('entry');
});

// ---------- 月次集計 ----------
function renderMonthly() {
  const month = $('monthly-month').value;
  const dates = datesInMonth(month);
  const byPay = {};
  PAYMENTS.forEach((p) => (byPay[p.key] = { amount: 0, days: 0 }));
  const byWeekday = WEEKDAYS.map(() => ({ days: 0, sales: 0, guests: 0 }));
  let total = 0, guests = 0, groups = 0;

  dates.forEach((d) => {
    const r = records[d];
    const t = totalOf(r);
    PAYMENTS.forEach((p) => {
      const v = r.payments[p.key] || 0;
      byPay[p.key].amount += v;
      if (v > 0) byPay[p.key].days++;
    });
    const w = byWeekday[weekdayOf(d)];
    w.days++;
    w.sales += t;
    w.guests += r.guests;
    total += t;
    guests += r.guests;
    groups += r.groups;
  });

  const days = dates.length;
  const cashless = total - byPay.cash.amount;
  $('monthly-kpi').innerHTML =
    kpi('売上合計', yen(total)) +
    kpi('営業日数', days + '日') +
    kpi('来客数', num(guests) + '人') +
    kpi('組数', num(groups) + '組') +
    kpi('客単価', guests ? yen(total / guests) : '-') +
    kpi('1日平均売上', days ? yen(total / days) : '-') +
    kpi('1日平均来客', days ? (guests / days).toFixed(1) + '人' : '-') +
    kpi('キャッシュレス比率', total ? pct(cashless / total) : '-');

  const maxPay = Math.max(1, ...PAYMENTS.map((p) => byPay[p.key].amount));
  $('monthly-payments').innerHTML =
    '<tr><th>支払い方法</th><th>売上</th><th>構成比</th><th style="width:30%;min-width:80px"></th><th>利用日数</th></tr>' +
    PAYMENTS.map((p) => {
      const a = byPay[p.key].amount;
      return (
        `<tr><td>${p.label}</td><td class="num">${yen(a)}</td><td class="num">${total ? pct(a / total) : '-'}</td>` +
        `<td><div class="bar" style="width:${(a / maxPay) * 100}%"></div></td><td class="num">${byPay[p.key].days}日</td></tr>`
      );
    }).join('') +
    `<tr class="total"><td>合計</td><td class="num">${yen(total)}</td><td class="num">${total ? '100.0%' : '-'}</td><td></td><td></td></tr>`;

  $('monthly-weekday').innerHTML =
    '<tr><th>曜日</th><th>営業日数</th><th>平均売上</th><th>平均来客</th><th>客単価</th></tr>' +
    [1, 2, 3, 4, 5, 6, 0]
      .map((i) => {
        const w = byWeekday[i];
        return (
          `<tr><td>${WEEKDAYS[i]}</td><td class="num">${w.days}</td>` +
          `<td class="num">${w.days ? yen(w.sales / w.days) : '-'}</td>` +
          `<td class="num">${w.days ? (w.guests / w.days).toFixed(1) : '-'}</td>` +
          `<td class="num">${w.guests ? yen(w.sales / w.guests) : '-'}</td></tr>`
        );
      })
      .join('');
}
$('monthly-month').addEventListener('change', renderMonthly);

// ---------- データ入出力 ----------
function download(filename, content, type) {
  const url = URL.createObjectURL(new Blob([content], { type }));
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}
$('btn-export-csv').addEventListener('click', () => {
  const csvCell = (v) => `"${String(v).replace(/"/g, '""')}"`;
  const header = ['日付', '曜日', ...PAYMENTS.map((p) => p.label), '合計', '来客数', '組数', 'メモ'];
  const lines = Object.keys(records).sort().map((d) => {
    const r = records[d];
    return [d, WEEKDAYS[weekdayOf(d)], ...PAYMENTS.map((p) => r.payments[p.key] || 0), totalOf(r), r.guests, r.groups, r.memo || '']
      .map(csvCell)
      .join(',');
  });
  // BOM付きにしてExcelで文字化けしないようにする
  download(`murameshi-sales-${todayStr()}.csv`, '﻿' + [header.map(csvCell).join(','), ...lines].join('\r\n'), 'text/csv');
  $('data-msg').textContent = `${lines.length}日分をCSVに書き出しました`;
});
$('btn-export-json').addEventListener('click', () => {
  download(`murameshi-backup-${todayStr()}.json`, JSON.stringify(records, null, 2), 'application/json');
  $('data-msg').textContent = 'バックアップを書き出しました';
});
$('file-import').addEventListener('change', async (e) => {
  const file = e.target.files[0];
  e.target.value = '';
  if (!file) return;
  try {
    const data = JSON.parse(await file.text());
    const valid = data && typeof data === 'object' &&
      Object.entries(data).every(([k, v]) => /^\d{4}-\d{2}-\d{2}$/.test(k) && v && typeof v.payments === 'object');
    if (!valid) throw new Error('形式が正しくありません');
    const count = Object.keys(data).length;
    if (!confirm(`${count}日分のデータを復元します。同じ日付のデータは上書きされます。よろしいですか？`)) return;
    records = { ...records, ...data };
    saveRecords(records);
    fillForm($('f-date').value);
    $('data-msg').textContent = `${count}日分を復元しました`;
  } catch (err) {
    $('data-msg').textContent = '復元に失敗しました: ' + err.message;
  }
});

// ---------- 初期化 ----------
const today = todayStr();
$('f-date').value = today;
$('daily-month').value = today.slice(0, 7);
$('monthly-month').value = today.slice(0, 7);
fillForm(today);
