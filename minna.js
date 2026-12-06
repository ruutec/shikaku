'use strict';

// みんなの予定：シフト表と同じ並び（縦に人・横に日）の一覧で、1か月ぶんを出す。日を押すと、下にその日の「現場ごとにだれがいるか」が出る。
// 読むのは「自分の予定」と同じ、シフト表の月のシート（calLoad が全員の分も一緒に持つ）。アプリは書き込みをしない。
// このファイルは calendar.js の後・app.js の前に読み込む（cal・calLoad・calToday・CAL_KIND・CAL_WEEK・shuccho.sites・el を使う）。

const MN_REST = ['公休', '振替', '有給', '欠勤']; // 休みの並び順

const mn = {
  y: 0, m: 0, // 出している月
  pick: 0, // 押して選んでいる日
  shown: '', // 今出している月（同じ月を作り直さないため）
  state: '', // 読み込み中・読めなかった理由
  jump: true, // 次に出す時、選んでいる日の列まで横に送る
};

// applyView から呼ばれる
function mnApply() {
  if (ui.view !== 'minna' || ui.gate) { mn.shown = ''; return; }
  if (!mn.y) { const t = calToday(); mn.y = t.y; mn.m = t.m; mn.pick = t.d; }
  const key = `${mn.y}-${mn.m}`;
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

function mnGo(delta) {
  const d = new Date(mn.y, mn.m - 1 + delta, 1);
  mn.y = d.getFullYear();
  mn.m = d.getMonth() + 1;
  const t = calToday();
  mn.pick = mn.y === t.y && mn.m === t.m ? t.d : 0;
  mn.state = '';
  mn.jump = true;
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

// 一覧（縦に人・横に日）。名前の列は横に送っても残る
function mnTable(all) {
  const t = calToday();
  const last = new Date(mn.y, mn.m, 0).getDate();
  const first = new Date(mn.y, mn.m - 1, 1).getDay();
  const mark = (d) => `${(first + d - 1) % 7 === 0 ? ' w0' : (first + d - 1) % 7 === 6 ? ' w6' : ''}`
    + `${mn.y === t.y && mn.m === t.m && d === t.d ? ' today' : ''}${mn.pick === d ? ' pick' : ''}`;
  const pick = (d) => { mn.pick = d; renderMinna(); };
  const head = el('tr', {}, el('th', { class: 'mn-corner' }));
  for (let d = 1; d <= last; d++) {
    head.append(el('th', { class: `mn-d${mark(d)}`, 'data-d': String(d), onclick: () => pick(d) },
      el('span', { class: 'mn-n' }, String(d)), el('span', { class: 'mn-w' }, CAL_WEEK[(first + d - 1) % 7])));
  }
  const table = el('table', { class: 'mn-table' }, el('thead', {}, head));
  const body = el('tbody');
  all.names.forEach((name, i) => {
    const tr = el('tr', { class: i === all.own ? 'me' : '' }, el('th', { class: 'mn-name' }, name));
    for (let d = 1; d <= last; d++) {
      const [code, memo] = [].concat((all.days[d] || [])[i] || '');
      const kind = CAL_KIND[code] || (code ? 'work' : 'none');
      tr.append(el('td', { class: `mn-c ${kind}${mark(d)}`, onclick: () => pick(d) },
        el('span', { class: 'mn-code' }, code || ''), memo ? el('small', {}, memo) : ''));
    }
    body.append(tr);
  });
  table.append(body);
  return el('div', { class: 'mn-wrap' }, table);
}

function renderMinna() {
  const box = $('minna');
  const old = box.querySelector('.mn-wrap');
  const left = old ? old.scrollLeft : 0;
  box.textContent = '';
  box.append(el('div', { class: 'cal-head' },
    el('button', { class: 'cal-nav', 'aria-label': '前の月', onclick: () => mnGo(-1) }, '‹'),
    el('h2', {}, `${mn.y}年${mn.m}月`),
    el('button', { class: 'cal-nav', 'aria-label': '次の月', onclick: () => mnGo(1) }, '›')));

  if (mn.state) box.append(el('p', { class: 'cal-state' }, mn.state));
  const data = cal.months[`${mn.y}-${mn.m}`];
  if (!data) return;
  if (data.none) {
    box.append(el('p', { class: 'cal-state' }, 'この月のシフト表は、まだありません。'));
    return;
  }
  if (!data.all) return;

  const wrap = mnTable(data.all);
  box.append(wrap);
  // 開いた時・月を変えた時は選んでいる日（今日）の列を左へ寄せる。日を押しただけの時は、横の位置を変えない
  const col = mn.jump && wrap.querySelector(`th[data-d="${mn.pick}"]`);
  wrap.scrollLeft = col ? col.offsetLeft - wrap.querySelector('.mn-corner').offsetWidth - 4 : mn.jump ? 0 : left;
  mn.jump = false;

  if (!mn.pick) {
    box.append(el('p', { class: 'cal-state' }, '日を押すと、その日の現場ごとの人が下に出ます。'));
  } else {
    const groups = mnGroups(data.all, mn.pick);
    const count = (kinds) => groups.filter((g) => kinds.includes(g.kind)).reduce((n, g) => n + g.people.length, 0);
    const w = CAL_WEEK[new Date(mn.y, mn.m - 1, mn.pick).getDay()];
    box.append(el('p', { class: 'cal-sum' }, `${mn.m}/${mn.pick}（${w}）　出勤 ${count(['work'])}人　休み ${count(['rest', 'paid', 'swap', 'off'])}人`));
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
  }
  box.append(el('p', { class: 'yk-note' }, 'シフト表から出しています。変わることがあるので、前の日にもう一度見てください。'));
}
