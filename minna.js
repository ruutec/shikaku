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
  conf: null, // 休みの希望の設定 { approver: OK を出す人の氏名, mail: 知らせの宛先 }
  wish: 0, // 希望の種類を選んでいる日
};

// 休みの希望：本人が自分のマスの下の段（メモ）に「公休希望」などと入れる（現場はそのまま）→ OK を出す人にメールで知らせる
// → OK なら「公休」＋〇（希望で取った休みの印。今までの書き方と同じ）か「有給」に変える。だめなら希望の字だけ消す
const MN_WISH = /(公休|有給|休み)希望/;
const mnWishOf = (memo) => (MN_WISH.exec(memo || '') || [''])[0];
// 返事待ちなのは、上の段がまだ現場のままの希望だけ。Excel で上の段を 公休・有給 に書きかえたら、下の段に「希望」の字が残っていても返事済みとして扱う
const mnPending = (code, memo) => (CAL_KIND[code] ? '' : mnWishOf(memo));
const mnFixed = (code, memo) => code === '公休' && /[〇○◯]|希望/.test(memo || ''); // 希望で取った公休（動かさない）
const mnCellOf = (all, i, d) => { const [code, memo] = [].concat((all.days[d] || [])[i] || ''); return { code, memo: memo || '' }; };
const mnApprover = (all) => !!(mn.conf && all && all.own >= 0 && all.full && all.full[all.own] === mn.conf.approver);

// 起動の時（syncCalendar から）：設定を読む。OK を出す人は、来月の分も読んでおく（希望は先の月に出ることが多い）
async function mnSync(source) {
  try {
    mn.conf = mn.conf || await source.kibouConf();
    const t = calToday();
    if (mnApprover((cal.months[`${t.y}-${t.m}`] || {}).all)) {
      const next = new Date(t.y, t.m, 1);
      await calLoad(source, next.getFullYear(), next.getMonth() + 1);
    }
  } catch (e) {
    console.error(e);
  }
  if (!mn.edit && !mn.busy) { mn.shown = ''; applyView(); }
}

// 持っている月の中の、返事待ちの希望。[{ y, m, d, i, name, word }]
function mnWishes() {
  const out = [];
  for (const [key, data] of Object.entries(cal.months)) {
    if (!data.all || !data.all.rows) continue;
    const [y, m] = key.split('-').map(Number);
    for (const d of Object.keys(data.all.days).map(Number)) {
      data.all.names.forEach((name, i) => {
        const cur = mnCellOf(data.all, i, d);
        const word = mnPending(cur.code, cur.memo);
        if (word) out.push({ y, m, d, i, name, word });
      });
    }
  }
  return out.sort((a, b) => new Date(a.y, a.m - 1, a.d) - new Date(b.y, b.m - 1, b.d));
}

// ホームのボタンの小さい字（OK を出す人にだけ）
function mnTileText() {
  const t = calToday();
  if (!mnApprover((cal.months[`${t.y}-${t.m}`] || {}).all)) return '';
  const n = mnWishes().length;
  return n ? `休みの希望 ${n}件` : '';
}

// 1マスを書きかえる（希望を出す・取り消す・OK・だめ で使う）。読み直してから書くので、開きっぱなしの古い画面からでも合う
async function mnPut(y, m, i, d, change) {
  const source = LOCAL ? local : graph;
  if (!LOCAL && sessionStorage.getItem('previewAs')) throw new Error('ほかの人の画面を表示中（確認用）は書けません');
  if (!navigator.onLine) throw new Error('電波のあるところで、もう一度押してください');
  await calLoad(source, y, m);
  const all = (cal.months[`${y}-${m}`] || {}).all;
  if (!all || !all.rows) throw new Error('この月のシフト表は、まだありません');
  const was = mnCellOf(all, i, d);
  const to = change(was);
  if (!to) throw new Error('シフト表が変わっています。もう一度見てから押してください');
  try {
    await source.shiftSave(m, y, { row: all.rows[i], day: d, full: all.full[i], code: to.code, memo: to.memo, was });
  } catch (e) {
    if (!e.now) throw e;
    await calPatch(y, m, i, d, e.now.code, e.now.memo);
    throw new Error('ほかの人が先に変えていました。もう一度見てから押してください');
  }
  await calPatch(y, m, i, d, to.code, to.memo);
  return { all, was, to };
}

// 決まった文面のメールで知らせる。送れたら true（宛先が無い・送れない時は false で、画面に「LINE で一言」と出す）
async function mnMail(subject, lines) {
  if (!mn.conf || !mn.conf.mail) return false;
  try {
    await (LOCAL ? local : graph).sendMail(mn.conf.mail, subject, `${lines.join('\n')}\n\n社員アプリ「みんなの予定」から自動で送っています。\nhttps://app.intec.link/`);
    return true;
  } catch (e) {
    console.error(e);
    return false;
  }
}

async function mnRun(fn) {
  if (mn.busy) return;
  mn.busy = true;
  mn.err = '';
  mn.saved = '';
  renderMinna();
  try {
    await fn();
  } catch (e) {
    console.error(e);
    mn.err = e instanceof NeedLogin ? 'ログインし直してください' : `できませんでした（${e.message}）`;
  }
  mn.busy = false;
  mn.wish = 0;
  mn.shown = `${mn.y}-${mn.m}`;
  renderMinna();
  applyView(); // ホームの「休みの希望 ○件」も合わせる
}

// 本人：希望を出す（word＝公休希望・有給希望・休み希望）／取り消す（word＝''）
function mnWish(d, word) {
  const { y, m } = mn;
  const day = `${m}/${d}（${CAL_WEEK[new Date(y, m - 1, d).getDay()]}）`;
  return mnRun(async () => {
    const own = ((cal.months[`${y}-${m}`] || {}).all || {}).own;
    const { all, was } = await mnPut(y, m, own, d, (cur) => {
      const rest = cur.memo.replace(MN_WISH, '').trim();
      if (word && CAL_KIND[cur.code]) return null;
      return { code: cur.code, memo: word ? `${rest} ${word}`.trim() : rest };
    });
    const name = all.full[own];
    const who = mn.conf && mn.conf.approver ? `${mn.conf.approver.slice(0, 2)}さん` : '事務';
    const self = mnApprover(all);
    const sent = !self && (word
      ? await mnMail(`【休みの希望】${name} ${day} ${word}`, [`${name} さんから、休みの希望が出ました。`, '', `日にち：${y}年${day}`, `希望　：${word === '休み希望' ? '休み（公休・有給のどちらでも）' : word.replace('希望', '')}`, `今の予定：${was.code || 'なし'}`])
      : await mnMail(`【休みの希望の取り消し】${name} ${day}`, [`${name} さんが、${day} の休みの希望（${mnWishOf(was.memo)}）を取り消しました。`]));
    if (!word) mn.saved = `${day}の希望を取り消しました。${sent ? `${who}にメールで知らせました。` : ''}`;
    else if (self) mn.saved = `${day}に「${word}」と入れました。`;
    else mn.saved = `${day}の「${word}」を出しました。${sent ? `${who}にメールで知らせました。` : 'メールの知らせは送れなかったので、LINE で一言お願いします。'}OK が出ると、予定が休みに変わります。`;
  });
}

// OK を出す人：kind＝'公休'（〇を付ける）・'有給'・''（だめ＝希望の字だけ消す）
function mnAnswer(w, kind) {
  if (!kind && !confirm(`${w.name}さんの ${w.m}/${w.d} の「${w.word}」を、だめ（希望を消す）にします。よろしいですか？\n本人には知らせが行かないので、直接伝えてください。`)) return null;
  return mnRun(async () => {
    await mnPut(w.y, w.m, w.i, w.d, (cur) => {
      if (!mnPending(cur.code, cur.memo)) return null;
      if (kind === '公休') return { code: '公休', memo: '〇' };
      if (kind === '有給') return { code: '有給', memo: '' };
      return { code: cur.code, memo: cur.memo.replace(MN_WISH, '').trim() };
    });
    mn.saved = kind ? `${w.name} ${w.m}/${w.d} を「${kind}」にしました${kind === '公休' ? '（〇付き）' : ''}` : `${w.name} ${w.m}/${w.d} の希望を消しました`;
  });
}

// OK を出す人に出す、返事待ちの希望の一覧
function mnWishList() {
  const list = mnWishes();
  if (!list.length) return '';
  const box = el('div', { class: 'mn-wishes' }, el('p', { class: 'mn-wishes-title' }, `休みの希望 ${list.length}件（返事待ち）`));
  for (const w of list) {
    const week = CAL_WEEK[new Date(w.y, w.m - 1, w.d).getDay()];
    const cur = mnCellOf(cal.months[`${w.y}-${w.m}`].all, w.i, w.d);
    const ok = (kind, label) => el('button', { class: 'ok', onclick: () => mnAnswer(w, kind) }, label);
    box.append(el('div', { class: 'mn-wish-row' },
      el('button', { class: 'mn-wish-who', onclick: () => { mn.y = w.y; mn.m = w.m; mn.pick = w.d; mn.jump = true; mn.shown = ''; mnApply(); } },
        el('b', {}, `${w.name}　${w.m}/${w.d}（${week}）`), el('small', {}, `${w.word}　今の予定：${cur.code || 'なし'}`)),
      el('div', { class: 'mn-wish-btns' },
        w.word === '有給希望' ? '' : ok('公休', w.word === '休み希望' ? '公休でOK' : 'OK'),
        w.word === '公休希望' ? '' : ok('有給', w.word === '休み希望' ? '有給でOK' : 'OK'),
        el('button', { onclick: () => mnAnswer(w, '') }, 'だめ'))));
  }
  return box;
}

// 本人：選んでいる日に、希望を出す・出した希望を取り消す
function mnWishBox(all) {
  const d = mn.pick;
  const t = calToday();
  if (all.own < 0 || !all.rows || new Date(mn.y, mn.m - 1, d) < new Date(t.y, t.m - 1, t.d)) return '';
  const cur = mnCellOf(all, all.own, d);
  const day = `${mn.m}/${d}（${CAL_WEEK[new Date(mn.y, mn.m - 1, d).getDay()]}）`;
  const word = mnPending(cur.code, cur.memo);
  if (word) {
    return el('div', { class: 'mn-wishbox on' }, el('p', {}, `${day}に「${word}」を出しています（返事待ち）`),
      el('button', { class: 'sc-link', onclick: () => { if (confirm(`${day}の希望を取り消します。よろしいですか？`)) mnWish(d, ''); } }, '希望を取り消す'));
  }
  if (CAL_KIND[cur.code]) return ''; // もう休みの日
  if (mn.wish !== d) {
    return el('button', { class: 'mn-wish-open', onclick: () => { mn.wish = d; mn.saved = ''; mn.err = ''; renderMinna(); } }, `🙋 ${day}に休みの希望を出す`);
  }
  const pick = (w, label, sub) => el('button', { onclick: () => mnWish(d, w) }, label, el('small', {}, sub));
  return el('div', { class: 'mn-wishbox' }, el('p', {}, `${day}の休みの希望（自分の分）`),
    el('div', { class: 'mn-wish-kinds' }, pick('公休希望', '公休', '休みの日として'), pick('有給希望', '有給', '有給を使う'), pick('休み希望', 'どちらでも', 'おまかせ')),
    el('button', { class: 'sc-link', onclick: () => { mn.wish = 0; renderMinna(); } }, 'やめる'));
}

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
  if (mnFixed(e.was.code, e.was.memo) && !mnFixed(cell.code, cell.memo)
    && !confirm(`${all.names[e.i]}さんの ${m}/${e.d} は、希望で取った公休（〇）です。本当に動かしますか？`)) return;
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
  if (mnFixed(e.was.code, e.was.memo)) card.append(el('p', { class: 'mn-fixed-note' }, '〇の付いた公休＝本人の希望で取った休みです。動かす時は、本人に確かめてください。'));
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
  const pick = (d) => { mn.pick = d; mn.edit = null; mn.wish = 0; mn.err = ''; mn.saved = ''; renderMinna(); };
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
      const flag = mnPending(code, memo) ? ' wish' : mnFixed(code, memo) ? ' fixed' : '';
      tr.append(el('td', { class: `mn-c ${kind}${flag}${mark(d)}${editing ? ' edit' : ''}`, onclick: () => (mn.write ? mnEdit(i, d) : pick(d)) },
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

  if (mnApprover(data.all)) box.append(mnWishList());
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

  if (mn.busy && !mn.edit) box.append(el('p', { class: 'cal-state' }, '書いています…'));
  if (mn.saved) box.append(el('p', { class: 'gp-ok mn-saved' }, mn.saved));
  if (mn.edit) {
    box.append(mnEditCard(data.all));
  } else if (!mn.pick) {
    box.append(el('p', { class: 'cal-state' }, '日を押すと、その日の現場ごとの人が下に出ます。'));
  } else {
    const groups = mnGroups(data.all, mn.pick);
    const count = (kinds) => groups.filter((g) => kinds.includes(g.kind)).reduce((n, g) => n + g.people.length, 0);
    const w = CAL_WEEK[new Date(mn.y, mn.m - 1, mn.pick).getDay()];
    if (!mn.write && !mn.busy) box.append(mnWishBox(data.all));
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
