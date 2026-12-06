'use strict';

// みんなの予定：シフト表の全員の行を、1日ぶんずつ「現場ごとにだれがいるか」で出す。
// 読むのは「自分の予定」と同じ、シフト表の月のシート（calLoad が全員の分も一緒に持つ）。アプリは書き込みをしない。
// このファイルは calendar.js の後・app.js の前に読み込む（cal・calLoad・calToday・CAL_KIND・CAL_WEEK・shuccho.sites・el を使う）。

const MN_REST = ['公休', '振替', '有給', '欠勤']; // 休みの並び順

const mn = {
  y: 0, m: 0, d: 0, // 出している日
  shown: '', // 今出している日（同じ日を作り直さないため）
  state: '', // 読み込み中・読めなかった理由
};

// applyView から呼ばれる
function mnApply() {
  if (ui.view !== 'minna' || ui.gate) { mn.shown = ''; return; }
  if (!mn.y) Object.assign(mn, calToday());
  const key = `${mn.y}-${mn.m}-${mn.d}`;
  if (mn.shown === key) return;
  mn.shown = key;
  renderMinna();
  mnLoad();
}

// その月の全員の分をまだ持っていなければ読む
async function mnLoad() {
  const { y, m } = mn;
  const key = `${y}-${m}`;
  const have = cal.months[key];
  if (have && (have.none || have.all)) return;
  if (!navigator.onLine) { mn.state = '電波のあるところで開けます'; renderMinna(); return; }
  mn.state = '読み込み中…';
  renderMinna();
  try {
    await calLoad(LOCAL ? local : graph, y, m);
    mn.state = '';
  } catch (e) {
    console.error(e);
    mn.state = e instanceof NeedLogin ? 'ログインし直してください' : `読めませんでした（${e.message}）`;
  }
  if (mn.y === y && mn.m === m) renderMinna();
}

function mnSet(date) {
  mn.y = date.getFullYear();
  mn.m = date.getMonth() + 1;
  mn.d = date.getDate();
  mn.state = '';
  mnApply();
}

// その日の全員を、現場ごと・休みごとにまとめる。[{ code, kind, people: [{ name, memo, me }] }]
function mnGroups(all, d) {
  const row = all.days[d] || [];
  const map = new Map();
  all.names.forEach((name, i) => {
    const [code, memo] = [].concat(row[i] || '');
    if (!map.has(code)) map.set(code, []);
    map.get(code).push({ name, memo: memo || '', me: i === all.own });
  });
  const groups = [...map].map(([code, people]) => ({ code, people, kind: CAL_KIND[code] || (code ? 'work' : 'none') }));
  const rank = (g) => (g.kind === 'work' ? 0 : g.kind === 'none' ? 2 : 1);
  return groups.sort((a, b) => rank(a) - rank(b)
    || (a.kind === 'work' ? b.people.length - a.people.length : MN_REST.indexOf(a.code) - MN_REST.indexOf(b.code)));
}

function renderMinna() {
  const box = $('minna');
  box.textContent = '';
  const t = calToday();
  const date = new Date(mn.y, mn.m - 1, mn.d);
  const step = (n) => mnSet(new Date(mn.y, mn.m - 1, mn.d + n));
  const isToday = mn.y === t.y && mn.m === t.m && mn.d === t.d;
  box.append(el('div', { class: 'cal-head' },
    el('button', { class: 'cal-nav', 'aria-label': '前の日', onclick: () => step(-1) }, '‹'),
    el('h2', {}, `${mn.m}/${mn.d}（${CAL_WEEK[date.getDay()]}）${isToday ? ' 今日' : ''}`),
    el('button', { class: 'cal-nav', 'aria-label': '次の日', onclick: () => step(1) }, '›')));

  // その週の7日（押すとその日へ）
  const week = el('div', { class: 'mn-week' });
  for (let i = 0; i < 7; i++) {
    const day = new Date(mn.y, mn.m - 1, mn.d - date.getDay() + i);
    const today = day.getFullYear() === t.y && day.getMonth() + 1 === t.m && day.getDate() === t.d;
    week.append(el('button', { class: `mn-day w${i}${i === date.getDay() ? ' pick' : ''}${today ? ' today' : ''}`, onclick: () => mnSet(day) },
      el('span', { class: 'mn-w' }, CAL_WEEK[i]), el('span', { class: 'mn-n' }, String(day.getDate()))));
  }
  box.append(week);
  if (!isToday) box.append(el('button', { class: 'sc-link mn-back', onclick: () => mnSet(new Date()) }, '今日に戻る'));

  if (mn.state) box.append(el('p', { class: 'cal-state' }, mn.state));
  const data = cal.months[`${mn.y}-${mn.m}`];
  if (!data) return;
  if (data.none) {
    box.append(el('p', { class: 'cal-state' }, 'この月のシフト表は、まだありません。'));
    return;
  }
  if (!data.all) return;

  const groups = mnGroups(data.all, mn.d);
  const count = (kinds) => groups.filter((g) => kinds.includes(g.kind)).reduce((n, g) => n + g.people.length, 0);
  const work = count(['work']);
  const rest = count(['rest', 'paid', 'swap', 'off']);
  box.append(el('p', { class: 'cal-sum' }, `出勤 ${work}人　休み ${rest}人`));
  for (const g of groups) {
    const site = shuccho.sites[g.code];
    const people = el('div', { class: 'mn-people' });
    for (const p of g.people) {
      people.append(el('span', { class: `mn-p${p.me ? ' me' : ''}` }, p.name, p.memo ? el('small', {}, p.memo) : ''));
    }
    box.append(el('div', { class: `mn-group ${g.kind}` },
      el('div', { class: 'mn-title' },
        el('span', { class: 'mn-code' }, g.code || '予定なし'),
        el('span', { class: 'mn-count' }, `${g.people.length}人`),
        site ? el('small', {}, site.client ? `${site.subject}（${site.client}）` : site.subject) : ''),
      people));
  }
  box.append(el('p', { class: 'yk-note' }, 'シフト表から出しています。変わることがあるので、前の日にもう一度見てください。'));
}
