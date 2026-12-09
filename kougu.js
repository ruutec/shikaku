'use strict';

// 工具（試験運用）：工具・計測器・保護具を1つの一覧にして、「今だれが管理しているか」だけを持つ。
// 場所は持たない。持っていない物は事務所に戻して「事務所に戻した」を押す。渡したら「○○さんへ」を押す。
// 読むもの：工具一覧.json（kougu_list.py が台帳2冊から作る。アプリは読むだけ）と、工具の持ち主.json（アプリが書く）。
// 持ち主は { "台帳:番号": { holder: 氏名か「事務所」, memo, state: ''か'不明', by: 動かした人, at: 日付 } }。無い物は「未定」。
// 書く時は、持ち主の一覧を読み直して1台ぶんだけ変え、まるごと書く。読んだ後でほかの人が書いていたら、読み直してやり直す。
// PC の確認用（?local）では、持ち主は _dev\保存テスト\工具 の写しに書く（本物には書かない）。
// このファイルは minna.js の後・app.js の前に読み込む（el・cal・calLoad・calToday を使う）。

const kg = {
  list: null, // 工具一覧.json { office, blank, items: [{ key, no, group, kind, maker, model, spec, place, cal }] }
  held: {}, // 工具の持ち主.json
  me: '', // 見ている人の氏名（空白なし）
  shown: false,
  state: '', // 読み込み中・読めなかった理由
  tab: 'kind', // kind 種類ごと ／ who 人ごと ／ mine 自分の持ち物
  q: '', // さがす字
  open: '', // 開いている1台の key
  hand: false, // 「ほかの人へ渡す」の人の一覧を出している
  busy: false,
  err: '',
  saved: '',
};

const kgSource = () => (LOCAL ? local : graph);
// 今月のシフト表にいる全員（氏名・呼び名・今日の現場）。渡す相手の一覧と、名前の下の「今日：○○」に使う
function kgShift() {
  const t = calToday();
  const all = (cal.months[`${t.y}-${t.m}`] || {}).all;
  return all && all.full ? { all, d: t.d } : null;
}
function kgPerson(full) {
  const s = kgShift();
  const i = s ? s.all.full.indexOf(full) : -1;
  if (i < 0) return { name: full, today: '' };
  const [code] = [].concat((s.all.days[s.d] || [])[i] || '');
  return { name: s.all.names[i], today: code || '' };
}

// 一覧の1台に、今の持ち主を合わせたもの
function kgItems() {
  return kg.list.items.map((it) => ({ holder: '', memo: '', state: '', by: '', at: '', ...it, ...(kg.held[it.key] || {}) }));
}

// 持ち主の出し方。kind：me 自分 ／ office 事務所 ／ none 未定 ／ other ほかの人
function kgHolder(it) {
  if (!it.holder) return { kind: 'none', text: it.place ? `未定（${it.place}）` : '未定', today: '' };
  if (it.holder === kg.list.office) return { kind: 'office', text: '事務所', today: '' };
  const p = kgPerson(it.holder);
  return { kind: it.holder === kg.me ? 'me' : 'other', text: it.holder === kg.me ? '自分' : p.name, today: p.today };
}

const kgSpec = (it) => [it.model, it.spec, it.maker].filter(Boolean).join('　') || '（型番の記入なし）';
const kgDay = (iso) => (iso ? `${Number(iso.slice(5, 7))}/${Number(iso.slice(8, 10))}` : '');
const kgFlag = (it) => (it.state === '不明' ? '見当たらない' : it.cal ? '校正中' : '');

function kgHit(it) {
  const q = kg.q.trim().toLowerCase();
  if (!q) return true;
  return [it.no, it.kind, it.model, it.spec, it.maker, kgHolder(it).text, it.holder, it.place, it.memo].join(' ').toLowerCase().includes(q);
}

// applyView から呼ばれる
function kgApply() {
  if (ui.view !== 'kougu' || ui.gate) { kg.shown = false; kg.open = ''; kg.hand = false; return; }
  if (kg.shown) return;
  kg.shown = true;
  kg.err = '';
  kg.saved = '';
  renderKougu();
  kgLoad();
}

async function kgLoad() {
  if (!kg.list) { // 前に読んだ分を先に出す
    const kept = await store.get('meta', 'kougu').catch(() => null);
    if (kept && kept.list && !kg.list) { kg.list = kept.list; kg.held = kept.held || {}; kg.me = kept.me || ''; }
    kg.state = navigator.onLine ? '読み込み中…' : '電波が無いので、前に読んだ分を出しています';
    renderKougu();
  }
  if (!navigator.onLine) return;
  const source = kgSource();
  try {
    const t = calToday();
    const [list, held, me] = await Promise.all([source.kouguList(), source.kouguState(), source.person(),
      kgShift() ? null : calLoad(source, t.y, t.m).catch((e) => console.error(e))]);
    if (!list) throw new Error('工具の一覧がありません');
    kg.list = list;
    kg.held = held.state || {};
    kg.me = me;
    kg.state = '';
    await store.put('meta', { list, held: kg.held, me }, 'kougu');
  } catch (e) {
    console.error(e);
    kg.state = e instanceof NeedLogin ? 'ログインし直してください' : `読めませんでした（${e.message}）`;
  }
  renderKougu();
}

// 1台を動かす。change＝{ holder, state, memo } のうち変える分だけ。
// 持ち主の一覧を読み直してから書く。開いた時と持ち主が違っていたら（ほかの人が先に動かした）書かない
async function kgMove(it, change, done) {
  if (kg.busy) return;
  kg.busy = true;
  kg.err = '';
  kg.saved = '';
  renderKougu();
  const source = kgSource();
  try {
    if (!navigator.onLine) throw new Error('電波のあるところで、もう一度押してください');
    for (let n = 0; ; n++) {
      const ver = await source.kouguState();
      const state = ver.state || {};
      const cur = state[it.key] || { holder: '', memo: '', state: '' };
      if ((cur.holder || '') !== it.holder) {
        kg.held = state;
        throw Object.assign(new Error('moved'), { moved: true });
      }
      const t = new Date();
      state[it.key] = { holder: cur.holder || '', memo: cur.memo || '', state: '', ...change, by: kg.me,
        at: `${t.getFullYear()}-${String(t.getMonth() + 1).padStart(2, '0')}-${String(t.getDate()).padStart(2, '0')}` };
      try {
        await source.kouguPut(state, ver);
        kg.held = state;
        break;
      } catch (e) {
        if (!e.changed || n >= 3) throw e.changed ? new Error('混み合っています。もう一度押してください') : e;
      }
    }
    await store.put('meta', { list: kg.list, held: kg.held, me: kg.me }, 'kougu');
    kg.saved = done;
    kg.open = '';
    kg.hand = false;
  } catch (e) {
    console.error(e);
    kg.err = e.moved ? 'ほかの人が先に動かしていました。今の持ち主を見てから、もう一度押してください'
      : e instanceof NeedLogin ? 'ログインし直してください' : `できませんでした（${e.message}）`;
  }
  kg.busy = false;
  renderKougu();
}

// 開いた1台の枠：今だれか → 事務所に戻した／自分が持つ／ほかの人へ渡す
function kgCard(it) {
  const h = kgHolder(it);
  const office = kg.list.office;
  const card = el('div', { class: `sc-box gp-card kg-card${h.kind === 'other' ? ' other' : ''}` });
  if (h.kind === 'other') card.append(el('p', { class: 'kg-whose' }, `${h.text}さんの持ち物を動かします（自分の分ではありません）`));
  card.append(el('div', { class: 'kg-card-title' }, el('span', { class: 'kg-no' }, it.no), el('strong', {}, it.kind)));
  card.append(el('p', { class: 'gp-sub' }, kgSpec(it)));
  const who = h.kind === 'none' ? (it.place ? `持ち主が決まっていません（台帳では「${it.place}」）` : '持ち主が決まっていません') : `今：${h.text}`;
  card.append(el('p', { class: 'kg-now' }, who, it.at ? el('small', {}, `${kgDay(it.at)} に ${kgPerson(it.by).name} が動かした`) : ''));
  if (kgFlag(it)) card.append(el('p', { class: `kg-flag ${it.state === '不明' ? 'lost' : 'cal'}` }, it.state === '不明' ? '見当たらない（さがしています）' : '校正に出しています'));
  if (kg.busy) { card.append(el('p', { class: 'gp-sub' }, '書いています…')); return card; }
  if (kg.err) card.append(el('p', { class: 'sc-err' }, kg.err));

  const acts = el('div', { class: 'kg-acts' });
  if (it.holder !== office) acts.append(el('button', { class: 'office', onclick: () => kgMove(it, { holder: office }, `${it.no} ${it.kind} を事務所に戻しました`) }, '事務所に戻した'));
  if (it.holder !== kg.me) acts.append(el('button', { class: 'me', onclick: () => kgMove(it, { holder: kg.me }, `${it.no} ${it.kind} を自分の持ち物にしました`) }, '自分が持つ'));
  acts.append(el('button', { class: kg.hand ? 'on' : '', onclick: () => { kg.hand = !kg.hand; renderKougu(); } }, 'ほかの人へ渡す'));
  card.append(acts);
  if (kg.hand) {
    const s = kgShift();
    const people = el('div', { class: 'kg-people' });
    for (const full of (s ? s.all.full : [])) {
      if (full === kg.me || full === it.holder) continue;
      const p = kgPerson(full);
      people.append(el('button', { onclick: () => kgMove(it, { holder: full }, `${it.no} ${it.kind} を ${p.name}さんへ渡しました`) }, p.name));
    }
    card.append(el('p', { class: 'kg-hint' }, s ? 'だれに渡しましたか？' : 'シフト表が読めないので、人の一覧が出せません'), people);
  }

  const memo = el('input', { type: 'text', value: it.memo, maxlength: '60', placeholder: 'メモ（書かなくてよい。例：大学の倉庫に常置）' });
  card.append(el('label', { class: 'sc-field kg-memo' }, el('span', { class: 'sc-label' }, 'メモ'), memo,
    el('button', { class: 'sc-link', onclick: () => { if (it.holder) kgMove(it, { memo: memo.value.trim(), state: it.state }, `${it.no} のメモを直しました`); else { kg.err = '先に持ち主を決めてください'; renderKougu(); } } }, 'メモだけ保存')));
  card.append(el('div', { class: 'kg-foot' },
    it.holder ? el('button', { class: 'sc-link', onclick: () => kgMove(it, { state: it.state === '不明' ? '' : '不明' }, it.state === '不明' ? `${it.no} を「見つかった」にしました` : `${it.no} を「見当たらない」にしました`) },
      it.state === '不明' ? '見つかった' : '見当たらない') : '',
    el('button', { class: 'sc-link', onclick: () => { kg.open = ''; kg.hand = false; kg.err = ''; renderKougu(); } }, 'とじる')));
  return card;
}

// 1台の行。押すと下に枠が開く
function kgRow(it, withKind) {
  const h = kgHolder(it);
  const flag = kgFlag(it);
  const row = el('button', { class: `kg-row${kg.open === it.key ? ' open' : ''}`, onclick: () => {
    kg.open = kg.open === it.key ? '' : it.key;
    kg.hand = false;
    kg.err = '';
    kg.saved = '';
    renderKougu();
    const card = $('kougu').querySelector('.kg-card');
    if (card) card.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
  } },
  el('span', { class: 'kg-no' }, it.no),
  el('span', { class: 'kg-what' }, withKind ? el('b', {}, it.kind) : '', el('span', {}, kgSpec(it)), it.memo ? el('small', {}, it.memo) : ''),
  el('span', { class: `kg-who ${h.kind}` }, h.text, flag ? el('small', { class: it.state === '不明' ? 'lost' : '' }, flag) : (h.today ? el('small', {}, `今日：${h.today}`) : '')));
  return kg.open === it.key ? [row, kgCard(it)] : [row];
}

function kgGroup(title, sub, items, withKind, cls) {
  return el('div', { class: `mn-group kg-group ${cls || ''}` },
    el('div', { class: 'mn-title' }, el('span', { class: 'mn-code' }, title), el('span', { class: 'mn-count' }, `${items.length}台`), sub ? el('small', {}, sub) : ''),
    el('div', { class: 'kg-rows' }, items.flatMap((it) => kgRow(it, withKind)))); // el は1段しか平らにしないので、ここで平らにする
}

function renderKougu() {
  const box = $('kougu');
  const typing = document.activeElement && document.activeElement.classList.contains('kg-search');
  box.textContent = '';
  box.append(el('p', { class: 'kg-trial' }, '試験運用中です。台帳がまだ合っていないところがあります。違っていたら、開いて直してください。'));
  if (kg.state) box.append(el('p', { class: 'cal-state' }, kg.state));
  if (!kg.list) return;
  const office = kg.list.office;
  const items = kgItems();
  const mine = items.filter((it) => it.holder === kg.me);
  const count = (fn) => items.filter(fn).length;

  box.append(el('div', { class: 'kg-sum' },
    el('span', {}, el('b', {}, String(items.length)), '全部'),
    el('span', {}, el('b', {}, String(count((it) => it.holder === office))), '事務所'),
    el('span', {}, el('b', {}, String(count((it) => it.holder && it.holder !== office))), '人が持っている'),
    el('span', { class: 'none' }, el('b', {}, String(count((it) => !it.holder))), '持ち主が未定')));

  const tab = (key, label) => el('button', { class: kg.tab === key ? 'on' : '', onclick: () => { kg.tab = key; kg.open = ''; kg.hand = false; kg.err = ''; kg.saved = ''; renderKougu(); } }, label);
  box.append(el('div', { class: 'kg-tabs' }, tab('kind', '種類ごと'), tab('who', '人ごと'), tab('mine', `自分の持ち物 ${mine.length}`)));
  if (kg.tab !== 'mine') {
    const search = el('input', { class: 'kg-search', type: 'search', value: kg.q, placeholder: 'さがす（品名・型番・番号・人）', oninput: (ev) => { kg.q = ev.target.value; kg.open = ''; renderKougu(); } });
    box.append(search);
    if (typing) { search.focus(); search.setSelectionRange(kg.q.length, kg.q.length); }
  }
  if (kg.saved) box.append(el('p', { class: 'gp-ok kg-saved' }, kg.saved));
  if (kg.err && !kg.open) box.append(el('p', { class: 'sc-err' }, kg.err));

  const hit = items.filter(kgHit);
  if (kg.tab === 'kind') {
    const kinds = [...new Set(hit.map((it) => it.kind))];
    for (const k of kinds) {
      const group = hit.filter((it) => it.kind === k);
      const atOffice = group.filter((it) => it.holder === office && !kgFlag(it)).length;
      box.append(kgGroup(k, atOffice ? `事務所に ${atOffice}台あります` : '事務所には、今ありません', group, false));
    }
    if (!kinds.length) box.append(el('p', { class: 'cal-state' }, '当てはまる物がありません。'));
  } else if (kg.tab === 'who') {
    const names = [...new Set(hit.map((it) => it.holder).filter((w) => w && w !== office && w !== kg.me))];
    for (const who of [kg.me, office, ...names, '']) {
      const group = hit.filter((it) => it.holder === who);
      if (!group.length) continue;
      const p = who && who !== office ? kgPerson(who) : null;
      const title = !who ? '持ち主が未定' : who === office ? '事務所' : who === kg.me ? `自分（${p.name}）` : p.name;
      const sub = !who ? 'だれが持っているか、まだ分かっていない分です。自分が持っていたら、開いて「自分が持つ」を押してください。' : p && p.today ? `今日：${p.today}` : '';
      box.append(kgGroup(title, sub, group, true, !who ? 'none' : who === kg.me ? 'me' : ''));
    }
    if (!hit.length) box.append(el('p', { class: 'cal-state' }, '当てはまる物がありません。'));
  } else if (!mine.length) {
    box.append(el('p', { class: 'cal-state' }, '自分の名前が付いている物は、ありません。持っている物があれば、「種類ごと」からさがして「自分が持つ」を押してください。'));
  } else {
    box.append(kgGroup('自分の持ち物', '持っていない物は、事務所に戻して「事務所に戻した」を押すと、自分の分から外れます。人に渡した時は「ほかの人へ渡す」。', mine, true, 'me'));
  }
  box.append(el('p', { class: 'yk-note' }, '工具管理表と校正管理表から出しています。載っていない物・もう無い物があれば、事務所に知らせてください。'));
}
