'use strict';

// カレンダー：シフト表の自分の行を、月のカレンダーにして出す（公休・有給・振替・現場）。
// 読むのは出張精算と同じ、シフト表の月のシート（source.shiftMonth）。アプリは計算も書き込みもしない。
// このファイルは shuccho.js の後・app.js の前に読み込む（shucchoTrim・shucchoShiftSites・el を使う）。

const CAL_KIND = { 公休: 'rest', 有給: 'paid', 振替: 'swap', 欠勤: 'off' };
const CAL_WEEK = ['日', '月', '火', '水', '木', '金', '土'];

const cal = {
  y: 0, m: 0, // 出している月
  months: {}, // '2026-12' → { days: { 日: { code, memo, mates } }, found, none, all }
  //   all は全員の分（みんなの予定用）：{ names: [短い名前], own: 自分の番号, days: { 日: [略称 か [略称, メモ]] } }
  clients: null, // DATA シートの 取引先短縮名 → 名称
  pick: 0, // 押して選んでいる日
  shown: '', // 今出している月（同じ月を作り直さないため）
  state: '', // 読み込み中・読めなかった理由
};

function calToday() {
  const t = new Date();
  return { y: t.getFullYear(), m: t.getMonth() + 1, d: t.getDate() };
}

// シフト表の1か月ぶんの表（2行目から下）から、その人の毎日を拾う
function calParse(values, person) {
  const year = Number(values[0][2]);
  const month = Number(values[0][9]);
  const rows = [];
  for (let r = 10; r < 50 && r + 1 < values.length; r += 2) if (shucchoTrim(values[r][2])) rows.push(r);
  const own = rows.find((r) => shucchoTrim(values[r][2]) === person);
  const days = {};
  // 一緒の人は姓で出す。同じ姓が何人もいる時は名で出す
  const parts = (r) => String(values[r][2]).trim().split(/[\s　]+/);
  const count = {};
  for (const r of rows) count[parts(r)[0]] = (count[parts(r)[0]] || 0) + 1;
  const short = (r) => (count[parts(r)[0]] > 1 && parts(r)[1] ? parts(r)[1] : parts(r)[0]);
  // rows はシフト表の行の番号、full は氏名（空白なし）。みんなの予定から書く時に、行がずれていないかを確かめるのに使う
  const all = { names: rows.map(short), own: rows.indexOf(own), days: {}, rows: rows.map((r) => r + 2), full: rows.map((r) => shucchoTrim(values[r][2])) };
  for (let d = 1; d <= 31; d++) {
    const i = 8 + d;
    if (Number(values[6][i]) !== d) continue;
    all.days[d] = rows.map((r) => {
      const memo = String(values[r + 1][i] || '').trim();
      return memo ? [shucchoTrim(values[r][i]), memo] : shucchoTrim(values[r][i]);
    });
    if (own == null) continue;
    const code = shucchoTrim(values[own][i]);
    const mates = code && !CAL_KIND[code]
      ? rows.filter((r) => r !== own && shucchoTrim(values[r][i]) === code).map(short) : [];
    days[d] = { code, memo: String(values[own + 1][i] || '').trim(), mates };
  }
  return { year, month, days, found: own != null, all };
}

async function calLoad(source, y, m) {
  const person = await source.person();
  if (!cal.clients) {
    cal.clients = {};
    for (const row of (await source.shiftClients()) || []) if (row[0]) cal.clients[String(row[0]).trim()] = String(row[1] || '').trim();
  }
  const values = await source.shiftMonth(m, y);
  if (!values) throw new Error('シフト表が見つかりません');
  const p = calParse(values, person);
  // シフト表は年度ごとの1冊なので、同じ「12月」でも年が違えば、その月の表は無い
  if (p.year === y) {
    shucchoShiftSites(values, cal.clients);
    cal.months[`${y}-${m}`] = { days: p.days, found: p.found, all: p.all };
  } else cal.months[`${y}-${m}`] = { days: {}, found: p.found, none: true };
  const keep = Object.keys(cal.months).slice(-6);
  await store.put('meta', { months: Object.fromEntries(keep.map((k) => [k, cal.months[k]])), sites: shuccho.sites }, 'calendar');
}

// みんなの予定から1マス書いた後：読み直さずに、持っている月の分を書きかえる（自分の行なら「自分の予定」の分も）
async function calPatch(y, m, i, d, code, memo) {
  const data = cal.months[`${y}-${m}`];
  if (!data || !data.all || !data.all.days[d]) return;
  const all = data.all;
  all.days[d][i] = memo ? [code, memo] : code;
  const own = data.days[d];
  if (own && all.own >= 0) {
    if (i === all.own) Object.assign(own, { code, memo });
    own.mates = own.code && !CAL_KIND[own.code]
      ? all.names.filter((_, k) => k !== all.own && [].concat(all.days[d][k] || '')[0] === own.code) : [];
  }
  cal.shown = '';
  const keep = Object.keys(cal.months).slice(-6);
  await store.put('meta', { months: Object.fromEntries(keep.map((k) => [k, cal.months[k]])), sites: shuccho.sites }, 'calendar');
}

function calRestore(saved) {
  if (!saved) return;
  cal.months = saved.months || {};
  if (saved.sites) shuccho.sites = { ...saved.sites, ...shuccho.sites };
}

// 起動の時：今月を読んで、ホームのボタンに今日の予定を出す
async function syncCalendar(source) {
  const t = calToday();
  await calLoad(source, t.y, t.m);
  if (cal.shown) { cal.shown = ''; }
  mn.shown = ''; // みんなの予定も出し直す
  mnSync(source); // 休みの希望の設定を読む（OK を出す人には来月の分も）
  if (genba.key === 'root') renderGenbaRoot(); // 今日の現場・現場名が分かったので出し直す
  applyView();
}

function calTodayText() {
  const t = calToday();
  const day = ((cal.months[`${t.y}-${t.m}`] || {}).days || {})[t.d];
  return day && day.code ? `今日：${day.code}` : '';
}

// applyView から呼ばれる
function calApply() {
  if (ui.view !== 'calendar' || ui.gate) { cal.shown = ''; return; }
  if (!cal.y) { const t = calToday(); cal.y = t.y; cal.m = t.m; cal.pick = t.d; }
  const key = `${cal.y}-${cal.m}`;
  if (cal.shown === key) return;
  cal.shown = key;
  renderCalendar();
}

async function calGo(delta) {
  const d = new Date(cal.y, cal.m - 1 + delta, 1);
  cal.y = d.getFullYear();
  cal.m = d.getMonth() + 1;
  const t = calToday();
  cal.pick = cal.y === t.y && cal.m === t.m ? t.d : 0;
  const key = `${cal.y}-${cal.m}`;
  cal.shown = key;
  cal.state = cal.months[key] ? '' : '読み込み中…';
  renderCalendar();
  if (!navigator.onLine) {
    if (!cal.months[key]) { cal.state = '電波のあるところで開けます'; renderCalendar(); }
    return;
  }
  try {
    await calLoad(LOCAL ? local : graph, cal.y, cal.m);
    cal.state = '';
  } catch (e) {
    console.error(e);
    if (!cal.months[key]) cal.state = e instanceof NeedLogin ? 'ログインし直してください' : `読めませんでした（${e.message}）`;
  }
  if (cal.shown === key) renderCalendar();
}

function renderCalendar() {
  const box = $('calendar');
  box.textContent = '';
  const data = cal.months[`${cal.y}-${cal.m}`];
  const t = calToday();
  box.append(el('div', { class: 'cal-head' },
    el('button', { class: 'cal-nav', 'aria-label': '前の月', onclick: () => calGo(-1) }, '‹'),
    el('h2', {}, `${cal.y}年${cal.m}月`),
    el('button', { class: 'cal-nav', 'aria-label': '次の月', onclick: () => calGo(1) }, '›')));
  if (cal.state) box.append(el('p', { class: 'cal-state' }, cal.state));
  if (!data) return;
  if (data.none) {
    box.append(el('p', { class: 'cal-state' }, 'この月のシフト表は、まだありません。'));
    return;
  }
  if (!data.found) {
    box.append(el('p', { class: 'cal-state' }, 'シフト表に名前が見つかりません。事務に知らせてください。'));
    return;
  }
  const grid = el('div', { class: 'cal-grid' });
  CAL_WEEK.forEach((w, i) => grid.append(el('div', { class: `cal-week w${i}` }, w)));
  const first = new Date(cal.y, cal.m - 1, 1).getDay();
  const last = new Date(cal.y, cal.m, 0).getDate();
  for (let i = 0; i < first; i++) grid.append(el('div', { class: 'cal-cell blank' }));
  const counts = {};
  for (let d = 1; d <= last; d++) {
    const day = data.days[d] || { code: '' };
    const kind = CAL_KIND[day.code] || (day.code ? 'work' : 'none');
    if (CAL_KIND[day.code]) counts[day.code] = (counts[day.code] || 0) + 1;
    const w = (first + d - 1) % 7;
    const today = cal.y === t.y && cal.m === t.m && d === t.d;
    grid.append(el('button', {
      class: `cal-cell ${kind} w${w}${today ? ' today' : ''}${cal.pick === d ? ' pick' : ''}`,
      onclick: () => { cal.pick = d; renderCalendar(); },
    }, el('span', { class: 'cal-day' }, String(d)), el('span', { class: 'cal-code' }, day.code || '')));
  }
  box.append(grid);
  const sum = Object.entries(counts).map(([k, v]) => `${k} ${v}日`).join('　');
  if (sum) box.append(el('p', { class: 'cal-sum' }, sum));

  const day = data.days[cal.pick];
  if (day) {
    const site = shuccho.sites[day.code];
    const w = CAL_WEEK[new Date(cal.y, cal.m - 1, cal.pick).getDay()];
    const rows = el('div', { class: 'yk-rows cal-detail' });
    const add = (label, value) => rows.append(el('div', { class: 'yk-row' }, el('span', { class: 'yk-key' }, label), el('span', { class: 'yk-val' }, value)));
    add(`${cal.m}/${cal.pick}（${w}）`, day.code || '予定なし');
    if (site) add('現場', site.client ? `${site.subject}（${site.client}）` : site.subject);
    if (day.memo) add('メモ', day.memo);
    if (day.mates.length) add('一緒の人', day.mates.join('、'));
    box.append(rows);
    if (genbaFind(day.code)) {
      const state = el('span', { class: 'row-state' });
      box.append(el('button', { class: 'row gb-site cal-genba', onclick: () => genbaOpenSite(day.code, state) },
        el('span', { class: 'gb-icon' }, '📁'), el('span', { class: 'gb-main' }, el('span', { class: 'row-title' }, '現場のフォルダを開く')), state));
    }
  }
  box.append(el('p', { class: 'yk-note' }, 'シフト表から出しています。変わることがあるので、前の日にもう一度見てください。'));
}
