'use strict';

// みんなの予定：シフト表と同じ並び（縦に人・横に日）の一覧で、1か月ぶんを出す。日を押すと、下にその日の「現場ごとにだれがいるか」が出る。
// 読むのは「自分の予定」と同じ、シフト表の月のシート（calLoad が全員の分も一緒に持つ）。
// 書くのは「書く」を押している間だけ：マスを押す → シフト表のプルダウンと同じ一覧から選ぶ → その1マス（略称とメモ）をシフト表へ書く。
// このファイルは calendar.js の後・app.js の前に読み込む（cal・calLoad・calPatch・calToday・CAL_KIND・CAL_WEEK・shuccho.sites・el を使う）。

const MN_REST = ['公休', '振替', '有給', '欠勤']; // 休みの並び順

const mn = {
  y: 0, m: 0, // 出している月
  pick: 0, // 押して選んでいる日
  shown: '', // 今出している月（同じ月を作り直さないため）
  state: '', // 読み込み中・読めなかった理由
  jump: true, // 次に出す時、選んでいる日の列まで横に送る
  write: false, // 書くモード
  choices: {}, // '2026-12' → マスに入れられる略称の一覧
  edit: null, // 書いているマス { i: 人の番号, d, code, memo, was: { code, memo } }
  busy: false, // 保存中
  err: '',
  saved: '', // 保存した直後の知らせ
};

// applyView から呼ばれる
function mnApply() {
  if (ui.view !== 'minna' || ui.gate) { mn.shown = ''; mn.write = false; mn.edit = null; return; }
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
  mn.edit = null;
  mn.err = '';
  mn.saved = '';
  mnApply();
  if (mn.write) mnWrite(true);
}

// 書くモードの入り切り。入る時は、その月を読み直して（行の番号も要る）、選択肢を取る
async function mnWrite(on) {
  mn.write = on;
  mn.edit = null;
  mn.err = '';
  mn.saved = '';
  renderMinna();
  if (!on) return;
  const { y, m } = mn;
  const key = `${y}-${m}`;
  const source = LOCAL ? local : graph;
  try {
    if (!LOCAL && sessionStorage.getItem('previewAs')) throw new Error('ほかの人の画面を表示中（確認用）は書けません');
    if (!navigator.onLine) throw new Error('電波のあるところで、もう一度押してください');
    mn.state = '読み込み中…';
    renderMinna();
    const [choices] = await Promise.all([source.shiftChoices(m, y), calLoad(source, y, m)]);
    mn.choices[key] = choices;
    if (!((cal.months[key] || {}).all || {}).rows) throw new Error('この月のシフト表は、まだありません');
  } catch (e) {
    console.error(e);
    mn.write = false;
    mn.err = e instanceof NeedLogin ? 'ログインし直してください' : `書くモードにできませんでした（${e.message}）`;
  }
  mn.state = '';
  if (mn.y === y && mn.m === m) renderMinna();
}

function mnEdit(i, d) {
  const all = cal.months[`${mn.y}-${mn.m}`].all;
  const [code, memo] = [].concat((all.days[d] || [])[i] || '');
  mn.edit = { i, d, code, memo: memo || '', was: { code, memo: memo || '' } };
  mn.pick = d;
  mn.err = '';
  mn.saved = '';
  renderMinna();
  const card = $('minna').querySelector('.mn-edit');
  if (card) card.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
}

async function mnSave() {
  if (mn.busy || !mn.edit) return;
  const { y, m } = mn;
  const e = mn.edit;
  const all = cal.months[`${y}-${m}`].all;
  const cell = { row: all.rows[e.i], day: e.d, full: all.full[e.i], code: e.code, memo: e.memo.trim(), was: e.was };
  mn.busy = true;
  mn.err = '';
  renderMinna();
  try {
    if (!navigator.onLine) throw new Error('電波のあるところで、もう一度押してください');
    await (LOCAL ? local : graph).shiftSave(m, y, cell);
    await calPatch(y, m, e.i, e.d, cell.code, cell.memo);
    mn.saved = `${all.names[e.i]} ${m}/${e.d} を「${cell.code || '空'}」にしました`;
    mn.edit = null;
  } catch (err) {
    console.error(err);
    if (err.now) { // ほかの人が先に変えていた：今の中身に合わせて、入れ直してもらう
      await calPatch(y, m, e.i, e.d, err.now.code, err.now.memo);
      e.was = err.now;
      mn.err = `ほかの人が先に「${err.now.code || '空'}」に変えていました。これでよければ、もう一度 保存 を押してください`;
    } else mn.err = err instanceof NeedLogin ? 'ログインし直してください' : `保存できませんでした（${err.message}）`;
  }
  mn.busy = false;
  if (mn.y === y && mn.m === m) renderMinna();
}

// 書いているマスの枠：だれの・いつ → 一覧から選ぶ → メモ → 保存
function mnEditCard(all) {
  const e = mn.edit;
  const w = CAL_WEEK[new Date(mn.y, mn.m - 1, e.d).getDay()];
  // 自分の行は青、ほかの人の行はオレンジの枠にして、だれの分を変えるのかを先に出す
  const mine = e.i === all.own;
  const card = el('div', { class: `sc-box gp-card mn-edit${mine ? '' : ' other'}` });
  card.append(el('p', { class: 'mn-whose' }, mine ? '自分の予定' : `${all.names[e.i]}さんの予定を変えます（自分の分ではありません）`));
  card.append(el('div', { class: 'gp-date' }, `${all.names[e.i]}　${mn.m}/${e.d}（${w}）`));
  card.append(el('p', { class: 'gp-site' }, `今：${e.was.code || '空'}${e.was.memo ? `（${e.was.memo}）` : ''}`));
  if (mn.busy) { card.append(el('p', { class: 'gp-sub' }, '保存しています…')); return card; }
  if (mn.err) card.append(el('p', { class: 'sc-err' }, mn.err));
  const list = mn.choices[`${mn.y}-${mn.m}`] || [];
  const chips = el('div', { class: 'mn-choices' });
  const chip = (code, label) => chips.append(el('button', {
    class: `${CAL_KIND[code] || (code ? 'work' : 'none')}${e.code === code ? ' on' : ''}`,
    onclick: () => { e.code = code; mn.err = ''; renderMinna(); },
  }, label));
  // 一覧に無い略称が入っているマス（昔の現場など）は、そのままにもできるように出す
  if (e.was.code && !list.includes(e.was.code)) chip(e.was.code, e.was.code);
  for (const code of list) chip(code, code);
  chip('', '空にする');
  card.append(chips);
  const memo = el('input', { type: 'text', value: e.memo, placeholder: 'メモ（下の段。学校名・時間など）', oninput: (ev) => { e.memo = ev.target.value; } });
  card.append(el('label', { class: 'sc-field' }, el('span', { class: 'sc-label' }, 'メモ'), memo));
  card.append(el('div', { class: 'sc-actions' },
    el('button', { class: 'sc-preview', onclick: () => { mn.edit = null; mn.err = ''; renderMinna(); } }, 'やめる'),
    el('button', { class: 'primary', onclick: mnSave }, `${mine ? '' : `${all.names[e.i]}さんの分　`}${e.code === e.was.code ? '保存' : `→ ${e.code || '空'} で保存`}`)));
  return card;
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
  const pick = (d) => { mn.pick = d; mn.edit = null; mn.err = ''; mn.saved = ''; renderMinna(); };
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
      const editing = mn.edit && mn.edit.i === i && mn.edit.d === d;
      tr.append(el('td', { class: `mn-c ${kind}${mark(d)}${editing ? ' edit' : ''}`, onclick: () => (mn.write ? mnEdit(i, d) : pick(d)) },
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

  if (mn.write) {
    box.append(el('div', { class: 'mn-writing' }, el('span', {}, '書くモード：変えたいマスを押してください'),
      el('button', { onclick: () => mnWrite(false) }, 'おわる')));
  } else box.append(el('button', { class: 'sc-link mn-write', onclick: () => mnWrite(true) }, '✏ シフトを書きかえる'));
  if (mn.err && !mn.edit) box.append(el('p', { class: 'sc-err' }, mn.err));

  const wrap = mnTable(data.all);
  box.append(wrap);
  // 開いた時・月を変えた時は選んでいる日（今日）の列を左へ寄せる。日を押しただけの時は、横の位置を変えない
  const col = mn.jump && wrap.querySelector(`th[data-d="${mn.pick}"]`);
  wrap.scrollLeft = col ? col.offsetLeft - wrap.querySelector('.mn-corner').offsetWidth - 4 : mn.jump ? 0 : left;
  mn.jump = false;

  if (mn.saved) box.append(el('p', { class: 'gp-ok mn-saved' }, mn.saved));
  if (mn.edit) {
    box.append(mnEditCard(data.all));
  } else if (!mn.pick) {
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
