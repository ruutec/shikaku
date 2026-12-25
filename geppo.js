'use strict';

// 月報を書く（試作）：シフト表の予定と出勤簿の中身を並べて、今日の分を少ない手数で入れる画面。
// 保存すると、本人の出勤簿の月のシートに書く（始・終・越×2 と備考だけ。現場名と休みはシフト表から入るので触らない）。
// 試作中：ボタンは config.js の trial: true で、?trial を付けて開いた端末と PC の確認用（?local）にだけ出る。
// 確認用の保存先は _dev\保存テスト の写しで、本物の出勤簿には書かない。
// このファイルは calendar.js の後・app.js の前に読み込む（cal・calLoad・CAL_KIND・CAL_WEEK・shuccho.sites・el を使う）。

const GP_REST = ['公休', '有給', '振替', '欠勤']; // 出勤簿の「始」に入る区分（シフト表から入る）

const gp = {
  y: 0, m: 0, // 出している月
  pick: 0, // 上の枠に出している日
  months: {}, // '2026-12' → { rows: { 日: 行 }, none }
  form: null, // 入力中の中身
  saved: 0, // 保存した直後の日（知らせを出す）
  busy: false, // 保存している間
  err: '', // 保存できなかった理由
  shown: '',
  state: '',
};

function gpNum(v) {
  if (typeof v === 'number') return v;
  return v !== '' && v != null && !Number.isNaN(Number(v)) ? Number(v) : null;
}

// 出勤簿の1日ぶん（始1・終1・越・始2・終2・越・現場名・受注先・備考・実働）
function gpRow(v) {
  const kind = GP_REST.includes(v[0]) ? v[0] : '';
  return {
    kind, s1: kind ? null : gpNum(v[0]), e1: gpNum(v[1]), o1: v[2] === '✔', s2: gpNum(v[3]), e2: gpNum(v[4]), o2: v[5] === '✔',
    site: String(v[6] || '').trim(), client: String(v[7] || '').trim(), note: String(v[8] || '').trim(),
    h: gpNum(v[9]), // 出勤簿が出した実働（確認用では空）
  };
}

const GP_EMPTY = gpRow(['', '', '', '', '', '', '', '', '', '']);

function gpGet(y, m, d) {
  const data = gp.months[`${y}-${m}`];
  return (data && data.rows && data.rows[d]) || GP_EMPTY;
}

function gpPlan(y, m, d) {
  return ((cal.months[`${y}-${m}`] || {}).days || {})[d] || { code: '', memo: '' };
}

// 実働（出勤簿の BG 列と同じ式・2026年11月からの休憩の引き方）。入力中の目安と、出勤簿の数字が読めない時に使う
function gpPart(s, e, o) {
  if (s == null || e == null) return 0;
  const span = (o ? e + 24 : e) - s;
  const flat = span <= 6 ? 0 : span <= 8 ? 0.75 : 1;
  if (o || Math.max(0, Math.min(e, 5) - s) > 0) return span - flat;
  const fixed = (s <= 10 && e >= 10.5 ? 0.5 : 0) + (s <= 12 && e >= 13 ? 1 : 0) + (s <= 15 && e >= 15.5 ? 0.5 : 0);
  return span - Math.max(fixed + Math.floor(Math.max(0, e - s - fixed - 7) / 2) * 0.5, flat);
}

function gpHours(r) {
  if (r.h != null) return r.h;
  if (r.kind) return r.kind === '有給' ? 7 : 0;
  return Math.max(0, gpPart(r.s1, r.e1, r.o1) + gpPart(r.s2, r.e2, r.o2));
}

const gpFull = (s, e) => s != null && e != null;
const gpHalf = (s, e) => (s != null) !== (e != null);

// rest＝休み／done＝入力済み／half＝始か終の片方だけ／todo＝出勤の予定なのにまだ／future＝先の日／none＝予定も入力も無い
// シフト表が常に正（るー・2026-12-25）。出勤簿の休みと現場名は週1回の写しなので、食い違ったらシフト表の今の予定で出す。
// 月報修正ソフト（update_dropdown.py の write_holiday）も同じ決まりで出勤簿を書き直す：
//   シフト表が休み → 時間が入っていても休み（入っていた時間は次の更新で消える）。夜から始めて0時を越える仕事を書いた日だけは別
//   シフト表が出勤 → 出勤簿に休みが入っていても出勤。夜勤明け（前の日に越✔・シフト表が夜の現場）の公休だけは別
function gpStatus(y, m, d) {
  const r = gpGet(y, m, d);
  const shift = gpShift(y, m, d);
  if (shift === 'rest' && !gpNightStart(r)) return 'rest';
  if (r.kind && !(shift === 'work' && !gpAfterNight(y, m, d))) return 'rest';
  if (gpHalf(r.s1, r.e1) || gpHalf(r.s2, r.e2)) return 'half';
  if (gpFull(r.s1, r.e1) || gpFull(r.s2, r.e2)) return 'done';
  if (gpFuture(y, m, d)) return 'future';
  return gpPlan(y, m, d).code ? 'todo' : 'none';
}

// シフト表のその日：rest＝休み／night＝夜の現場（略称かメモに「夜」）／work＝出勤／''＝空欄か、シフト表が読めていない
function gpShift(y, m, d) {
  const month = cal.months[`${y}-${m}`];
  const plan = gpPlan(y, m, d);
  if (!month || month.none || !month.found || !plan.code) return '';
  if (CAL_KIND[plan.code]) return 'rest';
  return `${plan.code}${plan.memo}`.includes('夜') ? 'night' : 'work';
}

// 夜から始めて0時を越える仕事（17時以降に始業・越✔）。シフト表は次の日のマスに入るので、始めた日がシフト表では休みのことがある
function gpNightStart(r) {
  return (r.s1 >= 17 && r.o1) || (r.s2 >= 17 && r.o2);
}

// 夜勤明け：前の日の勤務が0時を越えている（1日は前の月が見えないので、明けとして扱う）
function gpAfterNight(y, m, d) {
  if (d === 1) return true;
  const prev = gpGet(y, m, d - 1);
  return prev.o1 || prev.o2;
}

// 休みの日に出す名前（シフト表が休みならシフト表の区分、そうでなければ出勤簿の区分）
function gpRestName(y, m, d) {
  return gpShift(y, m, d) === 'rest' ? gpPlan(y, m, d).code : gpGet(y, m, d).kind;
}

function gpEntered(r) {
  return r.s1 != null || r.e1 != null || r.s2 != null || r.e2 != null;
}

function gpFuture(y, m, d) {
  const t = calToday();
  return new Date(y, m - 1, d) > new Date(t.y, t.m - 1, t.d);
}

// その日の現場名と受注先。シフト表が読めていれば、シフト表の今の予定を先に出す
// （出勤簿の現場名は週1回の写し。次の月報修正でシフト表の内容に書き直される）。
// シフト表が休み・空欄なのに時間が入っている日と、シフト表が読めない時は、出勤簿の現場名を出す
function gpWhere(y, m, d) {
  const r = gpGet(y, m, d);
  const plan = gpPlan(y, m, d);
  const month = cal.months[`${y}-${m}`];
  if (!month || month.none || !month.found) return { where: r.site, client: r.client };
  if (plan.code && !CAL_KIND[plan.code]) {
    const site = shuccho.sites[plan.code];
    return { where: (site && site.subject) || plan.code, client: (site && site.client) || '' };
  }
  return gpEntered(r) ? { where: r.site, client: r.client } : { where: '', client: '' };
}

function gpSpan(s, e, o) {
  return `${s}時〜${o ? '翌' : ''}${e}時`;
}

function gpText(r) {
  return [gpFull(r.s1, r.e1) && gpSpan(r.s1, r.e1, r.o1), gpFull(r.s2, r.e2) && gpSpan(r.s2, r.e2, r.o2)].filter(Boolean).join('　＋　');
}

function gpHourText(h) {
  return `${Math.round(h * 100) / 100}時間`;
}

// 「いつもどおり」の時間：8時〜17時で固定（るー・2026-12-06。前の日の時間を引き継ぐと、残業した次の日に押し間違える）
const GP_USUAL = { s1: 8, e1: 17 };

function gpUsual() {
  return { ...GP_USUAL };
}

async function gpLoad(y, m) {
  const key = `${y}-${m}`;
  const source = LOCAL ? local : graph;
  const [, data] = await Promise.all([
    cal.months[key] ? null : calLoad(source, y, m).catch((e) => console.error(e)), // 予定が読めなくても、入力はできるようにする
    source.geppoMonth(m, y),
  ]);
  if (!data) throw new Error('出勤簿が見つかりません');
  gpSet(key, data);
}

function gpSet(key, data) {
  gp.months[key] = data.none ? { none: true } : { rows: Object.fromEntries(data.rows.map((v, i) => [i + 1, gpRow(v)])) };
}

// applyView から呼ばれる
function geppoApply() {
  if (ui.view !== 'geppo' || ui.gate) { gp.shown = ''; gp.form = null; gp.err = ''; return; }
  if (!gp.y) { const t = calToday(); gp.y = t.y; gp.m = t.m; gp.pick = t.d; }
  const key = `${gp.y}-${gp.m}`;
  if (gp.shown === key) return;
  gpShow();
}

async function gpShow() {
  const key = `${gp.y}-${gp.m}`;
  gp.shown = key;
  gp.state = gp.months[key] ? '' : '読み込み中…';
  renderGeppo();
  if (gp.months[key]) return;
  try {
    await gpLoad(gp.y, gp.m);
    gp.state = '';
  } catch (e) {
    console.error(e);
    gp.state = e instanceof NeedLogin ? 'ログインし直してください' : `読めませんでした（${e.message}）`;
  }
  if (gp.shown === key) renderGeppo();
}

function gpGo(delta) {
  const d = new Date(gp.y, gp.m - 1 + delta, 1);
  const t = calToday();
  gp.y = d.getFullYear();
  gp.m = d.getMonth() + 1;
  gp.pick = gp.y === t.y && gp.m === t.m ? t.d : 1;
  gp.form = null;
  gp.saved = 0;
  gp.err = '';
  gpShow();
}

function gpPick(d) {
  gp.pick = d;
  gp.form = null;
  gp.saved = 0;
  gp.err = '';
  renderGeppo();
  window.scrollTo(0, 0);
}

// 出勤簿へ書いて、その月を読み直す（実働は出勤簿が出した数字に置き換わる）
async function gpSave(row) {
  if (gp.busy) return;
  const { y, m, pick: d } = gp;
  const key = `${y}-${m}`;
  const cur = gpGet(y, m, d);
  const source = LOCAL ? local : graph;
  gp.busy = true;
  gp.err = '';
  renderGeppo();
  try {
    if (!LOCAL && sessionStorage.getItem('previewAs')) throw new Error('ほかの人の画面を表示中（確認用）は保存できません');
    if (!navigator.onLine) throw new Error('電波のあるところで、もう一度押してください');
    await source.geppoSave(m, y, d, { note: cur.note, ...row, noteWas: cur.note });
    const data = await source.geppoMonth(m, y);
    if (data) gpSet(key, data);
    gp.form = null;
    gp.saved = row.s1 == null && row.s2 == null ? 0 : d;
  } catch (e) {
    console.error(e);
    gp.err = e instanceof NeedLogin ? 'ログインし直してください' : `保存できませんでした（${e.message}）`;
  }
  gp.busy = false;
  if (gp.shown === key) renderGeppo();
}

// mode: 'time'＝時間を変える／'night'＝2回目を足す／'note'＝備考を書く
function gpOpenForm(mode) {
  const r = gpGet(gp.y, gp.m, gp.pick);
  const base = gpFull(r.s1, r.e1) ? { s1: r.s1, e1: r.e1 } : gpUsual();
  const two = gpFull(r.s2, r.e2);
  gp.form = { ...base, night: two || mode === 'night', s2: two ? r.s2 : 18, e2: two ? r.e2 : 21, note: r.note, focus: mode === 'note' };
  gp.saved = 0;
  gp.err = '';
  renderGeppo();
}

function gpStep(label, key, isEnd) {
  const f = gp.form;
  const start = f[key === 'e1' ? 's1' : key === 'e2' ? 's2' : key];
  const move = (delta) => {
    f[key] = isEnd ? ((f[key] - 1 + delta + 24) % 24) + 1 : (f[key] + delta + 24) % 24;
    f.focus = false;
    renderGeppo();
  };
  return el('div', { class: 'gp-step' },
    el('span', { class: 'gp-step-label' }, label),
    el('button', { class: 'gp-pm', 'aria-label': `${label}を1時間早く`, onclick: () => move(-1) }, '−'),
    el('span', { class: 'gp-time' }, `${isEnd && f[key] <= start ? '翌 ' : ''}${f[key]}時`),
    el('button', { class: 'gp-pm', 'aria-label': `${label}を1時間遅く`, onclick: () => move(1) }, '＋'));
}

function gpFormRow() {
  const f = gp.form;
  return {
    s1: f.s1, e1: f.e1, o1: f.e1 <= f.s1,
    s2: f.night ? f.s2 : null, e2: f.night ? f.e2 : null, o2: f.night && f.e2 <= f.s2,
    note: f.note.trim(),
  };
}

function gpForm() {
  const f = gp.form;
  const box = el('div', { class: 'gp-form' });
  box.append(gpStep('始業', 's1', false), gpStep('終業', 'e1', true));
  box.append(el('label', { class: 'sc-check gp-night' },
    el('input', { type: 'checkbox', checked: f.night, onchange: (ev) => { f.night = ev.target.checked; f.focus = false; renderGeppo(); } }),
    'もう1回ある（夜の作業など）'));
  if (f.night) box.append(gpStep('始業', 's2', false), gpStep('終業', 'e2', true));
  const note = el('input', { type: 'text', value: f.note, placeholder: '備考（外注の人数、講習、長い移動など）', oninput: (ev) => { f.note = ev.target.value; } });
  box.append(el('label', { class: 'sc-field' }, el('span', { class: 'sc-label' }, '備考'), note));
  box.append(el('p', { class: 'gp-sub' }, `実働 ${gpHourText(gpHours({ kind: '', ...gpFormRow() }))}`));
  box.append(el('div', { class: 'sc-actions' },
    el('button', { class: 'sc-preview', onclick: () => { gp.form = null; gp.err = ''; renderGeppo(); } }, 'やめる'),
    el('button', { class: 'primary', onclick: () => gpSave(gpFormRow()) }, '保存')));
  // 入れ間違えた日を空に戻す（時間だけ。備考と、シフト表から入る現場名はそのまま）
  const cur = gpGet(gp.y, gp.m, gp.pick);
  if (cur.s1 != null || cur.e1 != null || cur.s2 != null || cur.e2 != null) {
    box.append(el('button', {
      class: 'sc-link danger',
      onclick: () => { if (confirm(`${gp.m}/${gp.pick} の時間を消します。よろしいですか？`)) gpSave({ s1: null, e1: null, o1: false, s2: null, e2: null, o2: false }); },
    }, 'この日の時間を消す'));
  }
  if (f.focus) setTimeout(() => note.focus(), 0);
  return box;
}

// 上の枠：選んでいる日（開いた時は今日）
function gpCard() {
  const { y, m, pick: d } = gp;
  const t = calToday();
  const r = gpGet(y, m, d);
  const plan = gpPlan(y, m, d);
  const st = gpStatus(y, m, d);
  const card = el('div', { class: 'sc-box gp-card' });
  card.append(el('div', { class: 'gp-date' }, `${m}/${d}（${CAL_WEEK[new Date(y, m - 1, d).getDay()]}）`,
    y === t.y && m === t.m && d === t.d && el('span', { class: 'gp-badge' }, '今日')));
  const { where, client } = gpWhere(y, m, d);
  if (st !== 'rest' || gp.form) card.append(el('p', { class: 'gp-site' }, where ? (client ? `${where}（${client}）` : where) : 'シフト表に予定がありません'));
  if (gp.busy) { card.append(el('p', { class: 'gp-sub' }, '保存しています…')); return card; }
  if (gp.err) card.append(el('p', { class: 'sc-err gp-err' }, gp.err));
  if (gp.form) { card.append(gpForm()); return card; }
  if (gp.saved === d) card.append(el('p', { class: 'gp-ok' }, '保存しました'));

  if (st === 'future') {
    card.append(el('p', { class: 'gp-sub' }, 'まだ先の日です。'));
  } else if (st === 'rest') {
    card.append(el('p', { class: 'gp-done' }, gpRestName(y, m, d)), el('p', { class: 'gp-sub' }, 'シフト表から入っています。入力はいりません。'));
    if (gpEntered(r)) card.append(el('p', { class: 'gp-sub warn' }, `出勤簿に時間（${gpText(r) || '片方だけ'}）が入っていますが、シフト表が休みなので次の更新で消えます。`));
    card.append(el('p', { class: 'gp-sub' }, '出勤する・した時は、先に「みんなの予定」でシフトを直してください。'));
    if (!gpFuture(y, m, d)) card.append(el('button', { class: 'sc-link', onclick: () => gpOpenForm('time') }, '夜から始めて翌日にかかる仕事は、ここから時間を入れる'));
  } else if (st === 'done') {
    card.append(el('p', { class: 'gp-done' }, `✓ ${gpText(r)}`), el('p', { class: 'gp-sub' }, `実働 ${gpHourText(gpHours(r))}${r.note ? `　備考：${r.note}` : ''}`));
    card.append(el('button', { class: 'sc-link', onclick: () => gpOpenForm('time') }, '直す'));
  } else {
    const u = gpUsual();
    if (st === 'half') card.append(el('p', { class: 'gp-sub warn' }, '始業か終業の片方しか入っていません。'));
    card.append(el('button', { class: 'primary gp-usual', onclick: () => gpSave({ ...u, o1: false }) },
      gpSpan(u.s1, u.e1, false), el('small', {}, 'いつもどおり（押すと保存）')));
    card.append(el('div', { class: 'gp-more' },
      el('button', { onclick: () => gpOpenForm('time') }, '時間を変える'),
      el('button', { onclick: () => gpOpenForm('night') }, '夜もあった'),
      el('button', { onclick: () => gpOpenForm('note') }, '備考を書く')));
  }
  return card;
}

function renderGeppo() {
  const box = $('geppo');
  box.textContent = '';
  box.append(el('p', { class: 'gp-trial' }, LOCAL ? '確認用です。保存先は写しで、本物の出勤簿は変わりません。' : '試作中です。保存すると、自分の出勤簿に書き込みます。'));
  box.append(el('div', { class: 'cal-head' },
    el('button', { class: 'cal-nav', 'aria-label': '前の月', onclick: () => gpGo(-1) }, '‹'),
    el('h2', {}, `${gp.y}年${gp.m}月`),
    el('button', { class: 'cal-nav', 'aria-label': '次の月', onclick: () => gpGo(1) }, '›')));
  if (gp.state) box.append(el('p', { class: 'cal-state' }, gp.state));
  const data = gp.months[`${gp.y}-${gp.m}`];
  if (!data) return;
  if (data.none) {
    box.append(el('p', { class: 'cal-state' }, 'この月の出勤簿は、ありません。'));
    return;
  }
  box.append(gpCard());

  const t = calToday();
  const last = new Date(gp.y, gp.m, 0).getDate();
  const isToday = (d) => gp.y === t.y && gp.m === t.m && d === t.d;
  const days = [];
  for (let d = 1; d <= last; d++) days.push({ d, w: new Date(gp.y, gp.m - 1, d).getDay(), st: gpStatus(gp.y, gp.m, d), r: gpGet(gp.y, gp.m, d), plan: gpPlan(gp.y, gp.m, d) });

  const todo = days.filter((x) => (x.st === 'todo' || x.st === 'half') && !isToday(x.d));
  if (todo.length) {
    box.append(el('h3', { class: 'section-title' }, 'まだの日', el('small', {}, '押すと上に出ます')));
    box.append(el('div', { class: 'sc-chips gp-todo' }, todo.map((x) => el('button', { onclick: () => gpPick(x.d) }, `${gp.m}/${x.d}（${CAL_WEEK[x.w]}）`))));
  }

  const done = days.filter((x) => x.st === 'done');
  const hours = days.filter((x) => x.st !== 'future' && new Date(gp.y, gp.m - 1, x.d) <= new Date(t.y, t.m - 1, t.d)).reduce((sum, x) => sum + gpHours(x.r), 0); // 今日までの分
  box.append(el('h3', { class: 'section-title' }, 'この月',
    el('small', {}, `出勤 ${done.length}日　実働 ${gpHourText(hours)}${todo.length ? `　まだ ${todo.length}日` : ''}`)));
  const list = el('div', { class: 'yk-rows gp-list' });
  for (const x of days) {
    const state = x.st === 'done' ? `${gpText(x.r)}　${Math.round(gpHours(x.r) * 100) / 100}h`
      : x.st === 'rest' ? gpRestName(gp.y, gp.m, x.d)
        : x.st === 'todo' ? (isToday(x.d) ? '今日' : 'まだ') : x.st === 'half' ? '片方だけ' : '';
    const where = x.st === 'rest' ? '' : gpWhere(gp.y, gp.m, x.d).where;
    list.append(el('button', {
      class: `gp-line ${x.st} w${x.w}${isToday(x.d) ? ' today' : ''}${gp.pick === x.d ? ' pick' : ''}`,
      onclick: () => gpPick(x.d),
    }, el('span', { class: 'gp-d' }, `${x.d}（${CAL_WEEK[x.w]}）`), el('span', { class: 'gp-p' }, where), el('span', { class: 'gp-s' }, state)));
  }
  box.append(list);
  box.append(el('p', { class: 'yk-note' }, '現場名と休みはシフト表から入ります。実働は出勤簿と同じ式で出しています。'));
  const link = links['月報'];
  if (link) box.append(el('button', { class: 'sc-link', onclick: () => openInBrowser(link) }, 'Excel の出勤簿を開く'));
}
