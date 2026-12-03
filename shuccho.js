'use strict';

// 出張精算：出張した本人が入力 → PDF を作って、本人の個人フォルダの「出張精算」に保存する。
// 行き先・距離・案件の選択肢と手当の金額は、SharePoint の「行き先リスト.json」（config.js の shucchoMaster）から読む。
// 入力した内容は PDF の中にも入れてあり（SHUCCHO_MARK の行）、直す時と月次の集計はそこから読む。
// このファイルは app.js より先に読み込む（app.js の $・store・ui などは、関数が呼ばれた時に使う）。

const SHUCCHO_DIR = '出張精算';
const SHUCCHO_MARK = '%INTEC-SHUCCHO ';
const SHUCCHO_DRAFT = 'shucchoDraft';
const SHUCCHO_HISTORY = 'shucchoHistory'; // 前に書いた取引先・件名（次の入力の候補に出す）
const SHUCCHO_HIDE = 'shucchoHide'; // 「出張ではない」と消した候補
const SHUCCHO_RULES = { midKm: 100, longKm: 200, midYen: 1000, longYen: 2000, stayYen: 1000, lodgingCap: 10000 };
const SHUCCHO_LODGING = { motouke: '元請け手配', card: '会社カード払い', cash: '自分で立て替えた' };

const shuccho = {
  ready: false, // 個人フォルダがある人（＝保存先がある人）だけ使える
  master: null,
  files: [],
  shift: [], // シフト表から拾った出張の候補
  sites: {}, // シフト表の現場の一覧（略称 → 現場名・取引先）
  myDays: {}, // シフト表の自分の行（日付 → 略称）
  shiftState: '', // シフト表を読めたか（ok / 読めなかった理由）
  form: null,
  editing: null, // 直している時の、元のファイル { id, name }
  mode: null, // 今出している画面（list / form）
  message: '',
};

const yen = (n) => `${Number(n).toLocaleString('ja-JP')}円`;
const WEEK = ['日', '月', '火', '水', '木', '金', '土'];

function shucchoDate(iso, withWeek) {
  if (!iso) return '';
  const [y, m, d] = iso.split('-').map(Number);
  const w = withWeek ? `（${WEEK[new Date(y, m - 1, d).getDay()]}）` : '';
  return `${y}年${m}月${d}日${w}`;
}

function shucchoToday() {
  const t = new Date();
  return `${t.getFullYear()}-${String(t.getMonth() + 1).padStart(2, '0')}-${String(t.getDate()).padStart(2, '0')}`;
}

function shucchoDays(from, to) {
  if (!from || !to) return 0;
  return Math.round((new Date(`${to}T00:00:00`) - new Date(`${from}T00:00:00`)) / 86400000);
}

function shucchoBlank() {
  return {
    v: 1, from: '', to: '', client: '', subject: '',
    stops: [{ name: '', addr: '', other: false }],
    skipGo: false, skipBack: false, kms: {},
    nights: 0, lodging: 'motouke', lodgingYen: '', note: '',
  };
}

// ---------- 計算 ----------
function shucchoRules() {
  return { ...SHUCCHO_RULES, ...((shuccho.master && shuccho.master.rules) || {}) };
}

const shucchoKey = (a, b) => [a, b].sort().join('|');

function shucchoCalc(f) {
  const m = shuccho.master || {};
  const R = shucchoRules();
  const home = m.home || '相模原';
  const pts = [home, ...f.stops.map((s) => s.name.trim()).filter(Boolean), home];
  const legs = [];
  for (let i = 0; i < pts.length - 1; i++) {
    const a = pts[i];
    const b = pts[i + 1];
    if (a === b) continue;
    const known = (m.legs || []).find((l) => (l.a === a && l.b === b) || (l.a === b && l.b === a));
    const key = shucchoKey(a, b);
    const km = known ? known.km : (Number(f.kms[key]) || 0);
    const skip = (i === 0 && f.skipGo) || (i === pts.length - 2 && f.skipBack);
    const kind = km >= R.longKm ? '長距離' : km >= R.midKm ? '中距離' : km > 0 ? '対象外' : '';
    const pay = skip ? 0 : km >= R.longKm ? R.longYen : km >= R.midKm ? R.midYen : 0;
    legs.push({ a, b, key, km, known: !!known, note: (known && known.note) || '', skip, kind, yen: pay });
  }
  const count = (kind) => legs.filter((l) => !l.skip && l.kind === kind).length;
  const nights = Math.max(0, Number(f.nights) || 0);
  const paid = Number(f.lodgingYen) || 0;
  const cap = R.lodgingCap * nights;
  const lodging = f.lodging === 'cash' && nights > 0 ? Math.min(paid, cap) : 0;
  const lines = [];
  if (count('長距離')) lines.push(`長距離 ${yen(R.longYen)} × ${count('長距離')}回 ＝ ${yen(R.longYen * count('長距離'))}`);
  if (count('中距離')) lines.push(`中距離 ${yen(R.midYen)} × ${count('中距離')}回 ＝ ${yen(R.midYen * count('中距離'))}`);
  if (nights) lines.push(`宿泊日当 ${yen(R.stayYen)} × ${nights}泊 ＝ ${yen(R.stayYen * nights)}`);
  if (lodging) lines.push(`宿泊費（立替・領収書あり） ${yen(lodging)}${paid > cap ? `（支払 ${yen(paid)}・上限 1泊${yen(R.lodgingCap)}）` : ''}`);
  if (!lines.length) lines.push('手当の対象なし（片道100km未満・日帰り）');
  const allowance = legs.reduce((s, l) => s + l.yen, 0) + R.stayYen * nights;
  return { legs, nights, lodging, allowance, total: allowance + lodging, lines };
}

// PDF と一覧に出す文（入力と計算から作る）
function shucchoTexts(f, c) {
  const days = shucchoDays(f.from, f.to);
  const lodgingText = !c.nights ? 'なし（日帰り）'
    : f.lodging === 'cash' ? `${c.nights}泊（自分で立替 ${yen(Number(f.lodgingYen) || 0)}）`
      : `${c.nights}泊（${SHUCCHO_LODGING[f.lodging]}）`;
  return {
    date: f.from === f.to ? `${shucchoDate(f.from, true)}　日帰り`
      : `${shucchoDate(f.from, true)} ～ ${shucchoDate(f.to, true)} まで　${c.nights}泊${days + 1}日`,
    place: f.stops.filter((s) => s.name.trim()).map((s) => (s.addr.trim() ? `${s.name.trim()}（${s.addr.trim()}）` : s.name.trim())).join(' → '),
    lodging: lodgingText,
    legs: c.legs.map((l) => (l.skip
      ? `${l.a} → ${l.b}　計上なし（前後の出張と続けて移動）`
      : `${l.a} → ${l.b}　片道 約${l.km}km（${l.kind}）${l.note ? `　※${l.note}` : ''}`)).join('\n'),
  };
}

function shucchoErrors(f, c) {
  const e = [];
  if (!f.from || !f.to) e.push('出張の日を入れてください');
  else if (f.to < f.from) e.push('帰った日が、出た日より前になっています');
  if (!f.client.trim() || !f.subject.trim()) e.push('取引先と件名を入れてください');
  if (!f.stops.some((s) => s.name.trim())) e.push('行き先を選んでください');
  if (f.stops.some((s) => s.other && s.name.trim() && !s.addr.trim())) e.push('手で入れた行き先は、住所（市町村まで）も入れてください');
  if (c.legs.some((l) => !l.km)) e.push('距離が空いている区間があります');
  if (c.nights > shucchoDays(f.from, f.to)) e.push('泊数が日数より多くなっています');
  if (f.lodging === 'cash' && c.nights > 0 && !(Number(f.lodgingYen) > 0)) e.push('立て替えた宿泊費を入れてください');
  return e;
}

function shucchoFileName(f) {
  const m = shuccho.master || {};
  const short = (name) => ((m.places || []).find((p) => p.name === name) || {}).short || name;
  const where = f.stops.filter((s) => s.name.trim()).map((s) => short(s.name.trim())).join('');
  return `出張報告_${f.from.replace(/-/g, '')}_${where.replace(/[\\/:*?"<>|#%&{}~\s　]/g, '')}.pdf`;
}

// ---------- 下書き（閉じても消えないよう端末に置く） ----------
function shucchoSaveDraft() {
  if (!shuccho.form) return;
  localStorage.setItem(SHUCCHO_DRAFT, JSON.stringify({ person: ui.person, form: shuccho.form, editing: shuccho.editing }));
}

function shucchoLoadDraft() {
  try {
    const d = JSON.parse(localStorage.getItem(SHUCCHO_DRAFT) || 'null');
    return d && d.person === ui.person ? d : null;
  } catch { return null; }
}

function shucchoClearDraft() {
  localStorage.removeItem(SHUCCHO_DRAFT);
  shuccho.form = null;
  shuccho.editing = null;
}

// ---------- 読み込み ----------
async function syncShuccho(source) {
  const r = await source.shucchoInit(await source.person());
  shuccho.ready = !!r.ok;
  if (r.master) shuccho.master = r.master;
  shuccho.files = (r.files || []).filter((f) => /\.pdf$/i.test(f.name)).sort((a, b) => b.name.localeCompare(a.name, 'ja'));
  await store.put('meta', {
    ready: shuccho.ready, master: shuccho.master, files: shuccho.files.map(({ id, name }) => ({ id, name })),
  }, 'shuccho');
  renderTiles();
  if (shuccho.mode === 'list') renderShucchoList();
  applyView();
  // シフト表は読めなくても困らない（候補が出ないだけ）ので、待たずに裏で読む
  shucchoLoadShift(source).catch((e) => { if (!(e instanceof NeedLogin)) console.error(e); });
}

function shucchoRestore(saved, shift) {
  if (shift && shift.shift) {
    shuccho.shift = shift.shift;
    shuccho.sites = shift.sites || {};
    shuccho.myDays = shift.myDays || {};
  }
  if (!saved) return;
  shuccho.ready = !!saved.ready;
  shuccho.master = saved.master || null;
  shuccho.files = saved.files || [];
}

// ---------- シフト表から出張の候補を拾う ----------
// 行き先リストの shift.codes に、シフト表の現場の略称（空港L・JFE など）と行き先の対応が書いてある
const shucchoIso = (y, m, d) => `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
const shucchoTrim = (v) => String(v == null ? '' : v).replace(/[\s　]/g, '');
const shucchoCodes = () => ((shuccho.master || {}).shift || {}).codes || {};

// 1か月ぶんの表（シフト表の2行目から下）から、その人の「出張になる略称」の日を拾う
// 表の形：1行目(=2行目)の3列目が年・10列目が月、7行目(=8行目)が日、11行目(=12行目)から2行ずつ「現場」「メモ」、日は10列目から
function shucchoShiftDays(values, person) {
  const codes = shucchoCodes();
  const year = Number(values[0][2]);
  const month = Number(values[0][9]);
  const rows = [];
  for (let r = 10; r < 50 && r + 1 < values.length; r += 2) if (shucchoTrim(values[r][2])) rows.push(r);
  const own = rows.find((r) => shucchoTrim(values[r][2]) === person);
  const days = [];
  if (own == null || !year || !month) return days;
  for (let d = 1; d <= 31; d++) {
    const i = 8 + d;
    if (Number(values[6][i]) !== d) continue;
    const code = shucchoTrim(values[own][i]);
    if (code) shuccho.myDays[shucchoIso(year, month, d)] = code;
    const def = codes[code];
    if (!def) continue;
    // メモ（行き先）は代表の人の行にしか書かれないことが多いので、同じ略称の人の分も見る
    const memo = [own, ...rows].filter((r) => shucchoTrim(values[r][i]) === code)
      .map((r) => shucchoTrim(values[r + 1][i])).find(Boolean) || '';
    if ((def.skip || []).includes(memo)) continue;
    const place = def.place || (def.memo && def.memo[memo]) || '';
    days.push({ date: shucchoIso(year, month, d), code, place, other: !place && def.memo ? memo : '' });
  }
  return days;
}

// シフト表の下にある「現場別人工集計表」（表示名・現場名・取引先が2列ぶん並ぶ）から、略称 → 現場名・取引先 を拾う
// clients は DATA シートの「取引先短縮名 → 取引先名称」
function shucchoShiftSites(values, clients) {
  const head = values.findIndex((row) => shucchoTrim(row[9]) === '表示名');
  if (head < 0) return;
  for (let r = head + 1; r < values.length; r++) {
    for (const c of [9, 20]) { // J列とU列に表示名、その右に現場名、7つ右に取引先
      const code = shucchoTrim(values[r][c]);
      const subject = String(values[r][c + 1] || '').trim();
      if (!code || code.startsWith('※') || !subject) continue;
      const short = String(values[r][c + 7] || '').trim();
      shuccho.sites[code] = { subject, client: short === 'その他' ? '' : (clients[short] || short) };
    }
  }
}

// 続いている日を1回の出張にまとめる（daily の略称は1日ずつ）
function shucchoShiftRuns(days) {
  const codes = shucchoCodes();
  const places = (shuccho.master || {}).places || [];
  const runs = [];
  for (const d of days.sort((a, b) => a.date.localeCompare(b.date))) {
    const last = runs[runs.length - 1];
    if (last && !codes[d.code].daily && last.code === d.code && shucchoDays(last.to, d.date) === 1) {
      last.to = d.date;
      last.days.push(d);
    } else runs.push({ code: d.code, from: d.date, to: d.date, days: [d] });
  }
  return runs.map((run) => {
    const stops = [];
    for (const d of run.days) {
      const name = d.place || d.other;
      if (!name || (stops.length && stops[stops.length - 1].name === name)) continue;
      const p = places.find((x) => x.name === d.place);
      stops.push(p ? { name: p.name, addr: p.addr || '', other: false } : { name, addr: '', other: true });
    }
    const def = codes[run.code];
    const site = shuccho.sites[run.code] || {}; // 取引先と件名は、シフト表に書いてある正式な名前を先に使う
    return { code: run.code, from: run.from, to: run.to, stops, client: site.client || def.client || '', subject: site.subject || def.subject || '' };
  });
}

async function shucchoLoadShift(source) {
  if (!shuccho.ready || !Object.keys(shucchoCodes()).length) return;
  const person = await source.person();
  const now = new Date();
  try {
    // 先月と今月。年も渡して、年度替わりの前後でもその年の表を読む
    const months = [new Date(now.getFullYear(), now.getMonth() - 1, 1), now].map((d) => [d.getMonth() + 1, d.getFullYear()]);
    const [names, ...sheets] = await Promise.all([source.shiftClients(), ...months.map(([m, y]) => source.shiftMonth(m, y))]);
    if (!sheets.some(Boolean)) throw new Error('シフト表が見つかりません');
    const clients = {};
    for (const row of names || []) if (row[0]) clients[String(row[0]).trim()] = String(row[1] || '').trim();
    let days = [];
    shuccho.myDays = {};
    for (const values of sheets.filter(Boolean)) {
      shucchoShiftSites(values, clients);
      days = days.concat(shucchoShiftDays(values, person));
    }
    shuccho.shift = shucchoShiftRuns(days);
    shuccho.shiftState = 'ok';
    await store.put('meta', { shift: shuccho.shift, sites: shuccho.sites, myDays: shuccho.myDays }, 'shucchoShift');
    if (genba.key === 'root') renderGenbaRoot(); // 現場名が分かったので出し直す
  } catch (e) {
    shuccho.shiftState = e instanceof NeedLogin ? '' : (e.message || '読めませんでした');
    if (shuccho.mode === 'list') renderShucchoList();
    throw e;
  }
  if (shuccho.mode === 'list') renderShucchoList();
}

function shucchoHidden() {
  try { return JSON.parse(localStorage.getItem(SHUCCHO_HIDE) || '[]'); } catch { return []; }
}

// 出す候補：もう帰ってきた分で、まだ報告を出していないもの
function shucchoCandidates() {
  const today = shucchoToday();
  const hidden = shucchoHidden();
  return shuccho.shift.filter((c) => c.to <= today && shucchoDays(c.from, today) <= 70
    && !hidden.includes(`${c.from}|${c.code}`)
    && !shuccho.files.some((f) => f.name.startsWith(`出張報告_${c.from.replace(/-/g, '')}_`)));
}

// 取引先・件名の候補（前に自分で書いたもの → 一覧のもの）
function shucchoPairs() {
  let mine = [];
  try { mine = JSON.parse(localStorage.getItem(SHUCCHO_HISTORY) || '[]'); } catch { /* 無ければ空 */ }
  return [...mine, ...((shuccho.master || {}).anken || [])];
}

function shucchoRemember(f) {
  const pair = { client: f.client.trim(), subject: f.subject.trim() };
  let mine = [];
  try { mine = JSON.parse(localStorage.getItem(SHUCCHO_HISTORY) || '[]'); } catch { /* 無ければ空 */ }
  const rest = mine.filter((p) => !(p.client === pair.client && p.subject === pair.subject));
  localStorage.setItem(SHUCCHO_HISTORY, JSON.stringify([pair, ...rest].slice(0, 30)));
}

// ---------- 画面 ----------
function el(tag, props, ...children) {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(props || {})) {
    if (k === 'class') e.className = v;
    else if (k.startsWith('on')) e.addEventListener(k.slice(2), v);
    else if (v === true) e.setAttribute(k, '');
    else if (v !== false && v != null) e.setAttribute(k, v);
  }
  for (const c of children.flat()) if (c != null && c !== false) e.append(c);
  return e;
}

// applyView から呼ばれる。出している画面が変わった時だけ作り直す（入力中に作り直すと打っている字が飛ぶ）
function shucchoApply() {
  if (ui.view === 'shuccho' && history.state && history.state.viewer) return; // PDF を開いている間は、下の画面を作り直さない
  const mode = ui.view !== 'shuccho' || ui.gate ? null : (history.state && history.state.form ? 'form' : 'list');
  if (mode === shuccho.mode) return;
  shuccho.mode = mode;
  if (mode === 'list') renderShucchoList();
  if (mode === 'form') {
    if (!shuccho.form) {
      const d = shucchoLoadDraft();
      shuccho.form = d ? d.form : shucchoBlank();
      shuccho.editing = d ? d.editing : null;
    }
    renderShucchoForm();
  }
}

function shucchoOpenForm() {
  history.pushState({ view: 'shuccho', form: true }, '');
  applyView();
  window.scrollTo(0, 0);
}

function shucchoTitle(name) {
  const m = name.match(/^出張報告_(\d{4})(\d{2})(\d{2})_(.+)\.pdf$/i);
  return m ? { title: m[4], sub: `${+m[1]}年${+m[2]}月${+m[3]}日〜` } : { title: name.replace(/\.pdf$/i, ''), sub: '' };
}

function renderShucchoList() {
  const box = $('shuccho');
  box.textContent = '';
  const draft = shucchoLoadDraft();
  if (shuccho.message) {
    box.append(el('p', { class: 'sc-done' }, shuccho.message));
    shuccho.message = '';
  }
  box.append(el('button', {
    class: 'primary sc-new',
    onclick: () => { if (!draft) shucchoClearDraft(); shucchoOpenForm(); },
  }, draft ? '書きかけの続きを書く' : '＋ 出張報告を書く'));
  if (draft) {
    box.append(el('button', {
      class: 'sc-link',
      onclick: () => { if (confirm('書きかけを消して、新しく書きますか？')) { shucchoClearDraft(); shucchoOpenForm(); } },
    }, '書きかけを消して新しく書く'));
  }
  const cands = shucchoCandidates();
  if (cands.length) {
    box.append(el('h2', { class: 'section-title' }, 'シフト表から', el('small', {}, 'まだ出していない出張')));
    const list = el('div', { class: 'rows' });
    const md = (iso) => `${+iso.slice(5, 7)}/${+iso.slice(8, 10)}`;
    for (const c of cands) {
      list.append(el('div', { class: 'row sc-row sc-cand' },
        el('button', {
          class: 'sc-open',
          onclick: () => {
            if (draft && !confirm('書きかけを消して、この出張を書きますか？')) return;
            shucchoClearDraft();
            shuccho.form = {
              ...shucchoBlank(), from: c.from, to: c.to, nights: shucchoDays(c.from, c.to),
              stops: c.stops.length ? JSON.parse(JSON.stringify(c.stops)) : shucchoBlank().stops,
              client: c.client, subject: c.subject,
            };
            shucchoSaveDraft();
            shucchoOpenForm();
          },
        },
        el('span', { class: 'row-title' }, c.stops.map((s) => s.name).join(' → ') || c.code),
        el('span', { class: 'row-kind' }, c.from === c.to ? md(c.from) : `${md(c.from)}〜${md(c.to)}`),
        el('span', { class: 'sc-go' }, '書く ›')),
        el('button', {
          class: 'sc-edit sc-no-trip',
          onclick: () => {
            if (!confirm('出張ではない（手当の対象ではない）として、ここから消しますか？')) return;
            localStorage.setItem(SHUCCHO_HIDE, JSON.stringify([...shucchoHidden(), `${c.from}|${c.code}`].slice(-100)));
            renderShucchoList();
          },
        }, '出張では\nない')));
    }
    box.append(list);
  }
  {
    const today = shucchoToday();
    const md = (iso) => `${+iso.slice(5, 7)}/${+iso.slice(8, 10)}`;
    const coming = shuccho.shift.filter((c) => c.to > today)
      .map((c) => `${c.from === c.to ? md(c.from) : `${md(c.from)}〜${md(c.to)}`} ${c.stops.map((s) => s.name).join('→') || c.code}`);
    if (shuccho.shiftState === 'ok') {
      box.append(el('p', { class: 'yk-note' },
        `${cands.length ? '' : 'シフト表を見ました。まだ出していない出張はありません。'}${coming.length ? `これからの出張：${coming.join('、')}（帰ってきたら、ここから書けます）` : ''}`));
    } else if (shuccho.shiftState) {
      box.append(el('p', { class: 'yk-note' }, `シフト表を読めませんでした（${shuccho.shiftState}）。上のボタンから手で書けます。`));
    }
  }
  box.append(el('h2', { class: 'section-title' }, '出した報告', el('small', {}, `${shuccho.files.length}件`)));
  if (!shuccho.files.length) box.append(el('p', { class: 'yk-note' }, 'まだありません。出張から帰ったら、その日のうちに書いてください。'));
  const rows = el('div', { class: 'rows' });
  for (const f of shuccho.files) {
    const t = shucchoTitle(f.name);
    const state = el('span', { class: 'row-state' });
    rows.append(el('div', { class: 'row sc-row' },
      el('button', { class: 'sc-open', onclick: () => shucchoView(f, state) },
        el('span', { class: 'row-title' }, t.title), el('span', { class: 'row-kind' }, t.sub), state),
      el('button', { class: 'sc-edit', onclick: () => shucchoEdit(f, state) }, '直す')));
  }
  box.append(rows, el('p', { class: 'yk-note' }, '出した報告は、月に1回 事務がまとめて受け取ります。'));
}

let shucchoBusy = false;
async function shucchoFetch(f, state) {
  if (shucchoBusy) return null;
  if (!f.data || !navigator.onLine) {
    state.textContent = '電波のあるところで開けます';
    return null;
  }
  shucchoBusy = true;
  state.textContent = '読み込み中…';
  try {
    const buf = await f.data();
    state.textContent = '';
    return buf;
  } catch (e) {
    console.error(e);
    state.textContent = e instanceof NeedLogin ? 'ログインし直してください' : '開けませんでした';
    return null;
  } finally {
    shucchoBusy = false;
  }
}

async function shucchoView(f, state) {
  const buf = await shucchoFetch(f, state);
  if (!buf) return;
  const { faces } = await renderFaces(buf, 'pdf');
  await openViewer({ title: shucchoTitle(f.name).title, pages: faces.length, blobs: faces });
}

async function shucchoEdit(f, state) {
  const buf = await shucchoFetch(f, state);
  if (!buf) return;
  const data = shucchoExtract(buf);
  if (!data) {
    state.textContent = 'このアプリで作った報告ではないので、直せません';
    return;
  }
  shuccho.form = { ...shucchoBlank(), ...data.form };
  shuccho.editing = { id: f.id, name: f.name };
  shucchoSaveDraft();
  shucchoOpenForm();
}

function renderShucchoForm() {
  const f = shuccho.form;
  const m = shuccho.master || {};
  const box = $('shuccho');
  box.textContent = '';
  const field = (label, ...body) => el('label', { class: 'sc-field' }, el('span', { class: 'sc-label' }, label), ...body);
  const section = (title, ...body) => el('section', { class: 'sc-box' }, el('h2', {}, title), ...body);
  const stopsBox = el('div', {});
  const sumBox = el('div', { class: 'sc-sum' });
  const errBox = el('p', { class: 'sc-err' });
  const nightsInput = el('input', { type: 'number', inputmode: 'numeric', min: '0', value: String(f.nights) });
  const lodgingBox = el('div', {});

  const changed = () => { shucchoSaveDraft(); renderSum(); };

  // --- いつ
  const setNights = () => {
    f.nights = Math.max(0, shucchoDays(f.from, f.to));
    nightsInput.value = String(f.nights);
    renderLodging();
  };
  const toInput = el('input', { type: 'date', value: f.to, onchange: (e) => { f.to = e.target.value; setNights(); changed(); } });
  const fromInput = el('input', {
    type: 'date', value: f.from,
    onchange: (e) => {
      f.from = e.target.value;
      if (!f.to || f.to < f.from) { f.to = f.from; toInput.value = f.to; }
      const site = shuccho.sites[shuccho.myDays[f.from]]; // その日のシフトの現場
      if (site && !f.client.trim() && !f.subject.trim()) {
        f.client = site.client;
        f.subject = site.subject;
        clientInput.value = f.client;
        subjectInput.value = f.subject;
        renderChips();
      }
      setNights();
      changed();
    },
  });

  // --- どの仕事
  // 取引先と件名は自由に書ける。前に書いたものと一覧のものを、押すだけの候補として下に出す
  const pairs = shucchoPairs();
  const uniq = (list) => [...new Set(list.filter(Boolean))];
  const clientChips = el('div', { class: 'sc-chips' });
  const subjectChips = el('div', { class: 'sc-chips' });
  const clientInput = el('input', {
    type: 'text', value: f.client, placeholder: '例：（株）○○', autocomplete: 'off',
    oninput: (e) => { f.client = e.target.value; renderChips(); changed(); },
  });
  const subjectInput = el('input', {
    type: 'text', value: f.subject, placeholder: '工事の名前', autocomplete: 'off',
    oninput: (e) => { f.subject = e.target.value; renderChips(); changed(); },
  });
  const renderChips = () => {
    const chips = (box2, list, now, pick) => {
      box2.textContent = '';
      for (const v of list.filter((x) => x !== now).slice(0, 5)) box2.append(el('button', { onclick: () => pick(v) }, v));
    };
    const client = f.client.trim();
    chips(clientChips, uniq(pairs.map((p) => p.client)).filter((c) => !client || c.includes(client)), client,
      (v) => { f.client = v; clientInput.value = v; renderChips(); changed(); });
    const dayCodes = [];
    for (let d = f.from; d && d <= (f.to || f.from) && dayCodes.length < 10; d = shucchoIso(...((x) => [x.getFullYear(), x.getMonth() + 1, x.getDate()])(new Date(new Date(`${d}T00:00:00`).getTime() + 86400000)))) {
      dayCodes.push(shuccho.myDays[d]);
    }
    const today = uniq(dayCodes).map((c) => (shuccho.sites[c] || {}).subject);
    chips(subjectChips, uniq([...today, ...pairs.filter((p) => !client || p.client === client).map((p) => p.subject)]), f.subject.trim(),
      (v) => { f.subject = v; subjectInput.value = v; renderChips(); changed(); });
  };
  renderChips();

  // --- 行き先
  const places = m.places || [];
  const legLine = (leg) => {
    if (!leg) return null;
    if (leg.skip) return el('p', { class: 'sc-leg' }, `${leg.a} → ${leg.b}：数えない`);
    // 同じ区間（行きと帰り）の距離は1回だけ聞く
    if (leg.known || (asked.has(leg.key) && leg.km)) {
      return el('p', { class: 'sc-leg' }, `${leg.a} → ${leg.b}：片道 約${leg.km}km（${leg.kind}）`,
        leg.note ? el('small', {}, leg.note) : null);
    }
    asked.add(leg.key);
    return el('div', { class: 'sc-leg ask' },
      el('span', {}, `${leg.a} → ${leg.b} の片道の距離`),
      el('span', { class: 'sc-km' },
        el('input', {
          type: 'number', inputmode: 'numeric', min: '0', value: f.kms[leg.key] || '', placeholder: '例：240',
          oninput: (e) => { f.kms[leg.key] = e.target.value; changed(); },
          onchange: () => renderStops(),
        }), 'km'),
      el('small', {}, 'Googleマップで、車で走る道のりを調べて入れてください（だいたいで可）'));
  };
  let asked = new Set();
  const renderStops = () => {
    asked = new Set();
    stopsBox.textContent = '';
    const c = shucchoCalc(f);
    let li = 0;
    f.stops.forEach((s, i) => {
      const idx = s.other ? -1 : places.findIndex((p) => p.name === s.name);
      const row = el('div', { class: 'sc-stop' },
        el('span', { class: 'sc-no' }, String(i + 1)),
        el('select', {
          onchange: (e) => {
            const v = e.target.value;
            s.other = v === 'other';
            const p = places[+v];
            s.name = p && !s.other ? p.name : '';
            s.addr = p && !s.other ? (p.addr || '') : '';
            if (p && !s.other && p.client && !f.client.trim()) { // 行き先で決まる取引先は入れておく
              f.client = p.client;
              clientInput.value = p.client;
              renderChips();
            }
            renderStops();
            changed();
          },
        },
        el('option', { value: '' }, '選んでください'),
        places.map((p, pi) => el('option', { value: String(pi), selected: pi === idx }, p.name)),
        el('option', { value: 'other', selected: s.other }, '一覧にない（手で入れる）')),
        f.stops.length > 1 ? el('button', {
          class: 'sc-del', 'aria-label': 'この行き先を消す',
          onclick: () => { f.stops.splice(i, 1); renderStops(); changed(); },
        }, '✕') : null);
      stopsBox.append(row);
      if (s.other) {
        stopsBox.append(el('div', { class: 'sc-other' },
          el('input', { type: 'text', value: s.name, placeholder: '場所の名前（例：○○工場）', onchange: (e) => { s.name = e.target.value.trim(); renderStops(); changed(); } }),
          el('input', { type: 'text', value: s.addr, placeholder: '住所（例：栃木県大田原市）', oninput: (e) => { s.addr = e.target.value; changed(); } })));
      }
      if (s.name.trim()) stopsBox.append(legLine(c.legs[li++]));
    });
    stopsBox.append(el('button', {
      class: 'sc-add',
      onclick: () => { f.stops.push({ name: '', addr: '', other: false }); renderStops(); changed(); },
    }, '＋ 続けて回った行き先を足す'));
    if (c.legs.length > li) stopsBox.append(el('p', { class: 'sc-back' }, '帰り'), legLine(c.legs[li]));
  };
  const check = (key, text) => el('label', { class: 'sc-check' },
    el('input', { type: 'checkbox', checked: f[key], onchange: (e) => { f[key] = e.target.checked; renderStops(); changed(); } }), text);

  // --- 宿泊
  const renderLodging = () => {
    lodgingBox.textContent = '';
    if (!(Number(f.nights) > 0)) {
      lodgingBox.append(el('p', { class: 'sc-leg' }, '日帰り（宿泊なし）'));
      return;
    }
    lodgingBox.append(field('宿の手配', el('select', { onchange: (e) => { f.lodging = e.target.value; renderLodging(); changed(); } },
      Object.entries(SHUCCHO_LODGING).map(([k, v]) => el('option', { value: k, selected: f.lodging === k }, v)))));
    if (f.lodging === 'cash') {
      lodgingBox.append(field('立て替えた宿泊費の合計（円）',
        el('input', { type: 'number', inputmode: 'numeric', min: '0', value: f.lodgingYen, oninput: (e) => { f.lodgingYen = e.target.value; changed(); } }),
        el('small', {}, `上限は1泊 ${yen(shucchoRules().lodgingCap)}。領収書を事務に渡してください`)));
    }
  };
  nightsInput.addEventListener('input', (e) => { f.nights = e.target.value; changed(); });
  nightsInput.addEventListener('change', () => { f.nights = Math.max(0, Number(f.nights) || 0); renderLodging(); changed(); });

  // --- 手当
  const renderSum = () => {
    const c = shucchoCalc(f);
    sumBox.textContent = '';
    for (const line of c.lines) sumBox.append(el('p', {}, line));
    sumBox.append(el('p', { class: 'sc-total' }, '精算額　', el('strong', {}, yen(c.total))));
    errBox.textContent = '';
  };

  const submitBtn = el('button', { class: 'primary', onclick: () => shucchoSubmit(errBox, submitBtn) }, shuccho.editing ? '直した内容で出し直す' : '提出する');
  box.append(...[
    shuccho.editing ? el('p', { class: 'sc-done' }, `「${shucchoTitle(shuccho.editing.name).title}」を直しています`) : null,
    section('いつ', el('div', { class: 'sc-two' }, field('出た日', fromInput), field('帰った日', toInput))),
    section('行き先（回った順に）', stopsBox,
      el('details', { class: 'sc-details', open: f.skipGo || f.skipBack },
        el('summary', {}, '別の出張と続けて移動した時'),
        check('skipGo', '行きは数えない（前の出張先からそのまま来た）'),
        check('skipBack', '帰りは数えない（次の出張先へそのまま行った）'))),
    section('どの仕事', field('取引先（元請け）', clientInput), clientChips, field('件名（工事の名前）', subjectInput), subjectChips),
    section('宿泊', field('泊数', nightsInput), lodgingBox),
    section('備考', el('textarea', {
      rows: '3', placeholder: '駐車場代を領収書で別に精算する、など（なければ空でよい）',
      oninput: (e) => { f.note = e.target.value; changed(); },
    }, f.note)),
    section('手当（自動で計算）', sumBox),
    errBox,
    el('div', { class: 'sc-actions' },
      el('button', { class: 'sc-preview', onclick: () => shucchoPreview(errBox) }, 'PDFを確認する'),
      submitBtn),
    shuccho.editing ? el('button', { class: 'sc-link danger', onclick: () => shucchoRemove(errBox) }, 'この報告を取り消す（消す）') : null,
  ].filter(Boolean));
  renderStops();
  renderLodging();
  renderSum();
}

// 入力をそのまま PDF に入れる形にまとめる
function shucchoSnapshot(name) {
  const f = shuccho.form;
  const c = shucchoCalc(f);
  return {
    v: 1, name, submitted: shucchoToday(), savedAt: new Date().toISOString(),
    form: JSON.parse(JSON.stringify(f)),
    calc: { legs: c.legs, nights: c.nights, lodging: c.lodging, allowance: c.allowance, total: c.total, lines: c.lines },
    texts: shucchoTexts(f, c),
  };
}

function shucchoCheck(errBox) {
  const errors = shucchoErrors(shuccho.form, shucchoCalc(shuccho.form));
  errBox.textContent = errors.join('\n');
  if (errors.length) errBox.scrollIntoView({ block: 'center' });
  return !errors.length;
}

async function shucchoPreview(errBox) {
  if (!shucchoCheck(errBox)) return;
  const source = LOCAL ? local : graph;
  const canvas = shucchoDraw(shucchoSnapshot(await source.fullName()));
  const blob = await new Promise((r) => canvas.toBlob(r, 'image/jpeg', 0.9));
  await openViewer({ title: '出張報告書（確認）', pages: 1, blobs: [blob] });
}

async function shucchoSubmit(errBox, btn) {
  if (shucchoBusy || !shucchoCheck(errBox)) return;
  const fail = (text) => { errBox.textContent = text; errBox.scrollIntoView({ block: 'center' }); };
  if (!navigator.onLine) return fail('電波のあるところで提出してください（書いた内容は残っています）');
  if (sessionStorage.getItem('previewAs')) return fail('ほかの人の画面を表示中（確認用）は提出できません');
  const name = shucchoFileName(shuccho.form);
  const editing = shuccho.editing;
  if (shuccho.files.some((x) => x.name === name && !(editing && editing.name === name))) {
    return fail('同じ日・同じ行き先の報告がもうあります。一覧の「直す」から開いてください。');
  }
  shucchoBusy = true;
  btn.disabled = true;
  btn.textContent = '提出中…';
  try {
    const source = LOCAL ? local : graph;
    const person = await source.person();
    const blob = await shucchoPdf(shucchoSnapshot(await source.fullName()));
    await source.shucchoSave(person, name, blob, !!editing);
    if (editing && editing.name !== name) await source.shucchoDelete(person, editing).catch((e) => console.error(e));
    shucchoRemember(shuccho.form);
    shucchoClearDraft();
    shuccho.message = editing ? '出し直しました。' : '提出しました。おつかれさまでした。';
    await syncShuccho(source).catch((e) => console.error(e));
    history.back();
  } catch (e) {
    console.error(e);
    btn.disabled = false;
    btn.textContent = editing ? '直した内容で出し直す' : '提出する';
    fail(e instanceof NeedLogin ? 'ログインが切れています。メニューからログインし直して、もう一度押してください（書いた内容は残っています）'
      : `提出できませんでした（${e.message}）。書いた内容は残っています。`);
  } finally {
    shucchoBusy = false;
  }
}

async function shucchoRemove(errBox) {
  if (shucchoBusy || !confirm('この報告を取り消して、消します。よろしいですか？')) return;
  if (sessionStorage.getItem('previewAs')) { errBox.textContent = 'ほかの人の画面を表示中（確認用）は消せません'; return; }
  shucchoBusy = true;
  try {
    const source = LOCAL ? local : graph;
    await source.shucchoDelete(await source.person(), shuccho.editing);
    shucchoClearDraft();
    shuccho.message = '取り消しました。';
    await syncShuccho(source).catch((e) => console.error(e));
    history.back();
  } catch (e) {
    console.error(e);
    errBox.textContent = `消せませんでした（${e.message}）`;
  } finally {
    shucchoBusy = false;
  }
}

// ---------- PDF（A4縦1枚。字は画像にして入れるので、スマホに入っている字体だけで作れる） ----------
function shucchoDraw(d) {
  const MM = 300 / 25.4; // 300dpi
  const W = Math.round(210 * MM);
  const H = Math.round(297 * MM);
  const canvas = document.createElement('canvas');
  canvas.width = W;
  canvas.height = H;
  const g = canvas.getContext('2d');
  g.fillStyle = '#fff';
  g.fillRect(0, 0, W, H);
  g.fillStyle = '#000';
  g.strokeStyle = '#000';
  g.textBaseline = 'middle';
  const FONT = '"Noto Sans JP", "Noto Sans CJK JP", "Hiragino Sans", "Yu Gothic", "Meiryo", sans-serif';
  const pt = (n) => Math.round(n / 72 * 300);
  const font = (size, bold) => { g.font = `${bold ? '700 ' : ''}${pt(size)}px ${FONT}`; };
  const wrap = (text, width) => {
    const out = [];
    for (const para of String(text || '').split('\n')) {
      let line = '';
      for (const ch of para) {
        if (line && g.measureText(line + ch).width > width) { out.push(line); line = ch; } else line += ch;
      }
      out.push(line);
    }
    return out;
  };

  const X0 = 20 * MM;
  const TW = 170 * MM;
  const LABEL = 28 * MM;
  const PAD = 3 * MM;
  let y = 22 * MM;

  font(18);
  g.textAlign = 'center';
  g.fillText('出張報告書', W / 2, y + 5 * MM);
  y += 18 * MM;
  font(11);
  g.textAlign = 'right';
  g.fillText(`提出日　${shucchoDate(d.submitted)}`, X0 + TW, y);
  y += 9 * MM;
  g.textAlign = 'left';
  g.fillText('下記の通り出張の報告をいたします。', X0, y);
  y += 7 * MM;

  g.lineWidth = Math.max(2, Math.round(0.25 * MM));
  // 1行ぶんの枠を描く。cells = [{ label, text, width(mm・最後は残り全部), bold, size }]
  const row = (cells, minH) => {
    let x = X0;
    const laid = cells.map((c, i) => {
      const w = i === cells.length - 1 ? X0 + TW - x : c.width * MM;
      font(c.size || 11, c.bold);
      const lines = c.label ? [c.label] : wrap(c.text, w - PAD * 2);
      const cell = { ...c, x, w, lines, lh: pt(c.size || 11) * 1.55 };
      x += w;
      return cell;
    });
    const h = Math.max(minH || 10 * MM, ...laid.map((c) => c.lines.length * c.lh + PAD * 2));
    for (const c of laid) {
      g.strokeRect(c.x, y, c.w, h);
      font(c.size || 11, c.bold);
      g.textAlign = c.label ? 'center' : 'left';
      const top = y + (h - c.lines.length * c.lh) / 2 + c.lh / 2;
      c.lines.forEach((line, i) => g.fillText(line, c.label ? c.x + c.w / 2 : c.x + PAD, top + i * c.lh));
    }
    y += h;
  };
  const labelW = LABEL / MM;
  row([{ label: '取引先名', width: labelW }, { text: d.form.client, width: 80 }, { label: '氏名', width: 20 }, { text: d.name }]);
  row([{ label: '出張日', width: labelW }, { text: d.texts.date }]);
  row([{ label: '件名', width: labelW }, { text: d.form.subject }]);
  row([{ label: '現場住所', width: labelW }, { text: d.texts.place }]);
  row([{ label: '宿泊先', width: labelW }, { text: d.texts.lodging }]);
  row([{ label: '移動距離', width: labelW }, { text: d.texts.legs }], 15 * MM);
  row([{ label: '手当の計算', width: labelW }, { text: d.calc.lines.join('\n') }], 15 * MM);
  row([{ label: '精算額', width: labelW }, { text: yen(d.calc.total), bold: true, size: 14 }], 12 * MM);
  row([{ label: '備考', width: labelW }, { text: d.form.note }], 24 * MM);

  y += 6 * MM;
  font(8);
  g.fillStyle = '#555';
  g.textAlign = 'right';
  const at = new Date(d.savedAt);
  g.fillText(`社員アプリ「インテック」で本人が作成　${at.toLocaleString('ja-JP', { dateStyle: 'short', timeStyle: 'short' })}`, X0 + TW, y);
  return canvas;
}

async function shucchoPdf(d) {
  const canvas = shucchoDraw(d);
  const jpg = new Uint8Array(await (await new Promise((r) => canvas.toBlob(r, 'image/jpeg', 0.9))).arrayBuffer());
  const enc = new TextEncoder();
  const parts = [];
  const offs = [];
  let pos = 0;
  const put = (x) => { const b = typeof x === 'string' ? enc.encode(x) : x; parts.push(b); pos += b.length; };
  const obj = (n, body, stream) => {
    offs[n] = pos;
    put(`${n} 0 obj\n${body}\n`);
    if (stream) { put('stream\n'); put(stream); put('\nendstream\n'); }
    put('endobj\n');
  };
  put('%PDF-1.4\n');
  put(new Uint8Array([0x25, 0xE2, 0xE3, 0xCF, 0xD3, 0x0A]));
  const draw = enc.encode('q 595.28 0 0 841.89 0 0 cm /Im0 Do Q');
  obj(1, '<< /Type /Catalog /Pages 2 0 R >>');
  obj(2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>');
  obj(3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595.28 841.89] /Resources << /XObject << /Im0 4 0 R >> >> /Contents 5 0 R >>');
  obj(4, `<< /Type /XObject /Subtype /Image /Width ${canvas.width} /Height ${canvas.height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${jpg.length} >>`, jpg);
  obj(5, `<< /Length ${draw.length} >>`, draw);
  // 入力した内容（直す時と月次の集計で読む）。PDF としてはコメント行なので表示には出ない
  put(`${SHUCCHO_MARK}${btoa(unescape(encodeURIComponent(JSON.stringify(d))))}\n`);
  const xref = pos;
  put(`xref\n0 6\n0000000000 65535 f \n${[1, 2, 3, 4, 5].map((n) => `${String(offs[n]).padStart(10, '0')} 00000 n \n`).join('')}`);
  put(`trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`);
  return new Blob(parts, { type: 'application/pdf' });
}

// PDF から入力した内容を取り出す（このアプリで作ったものでなければ null）
function shucchoExtract(buf) {
  const bytes = new Uint8Array(buf);
  const tail = new TextDecoder('latin1').decode(bytes.subarray(Math.max(0, bytes.length - 200000)));
  const i = tail.lastIndexOf(SHUCCHO_MARK);
  if (i < 0) return null;
  try {
    const b64 = tail.slice(i + SHUCCHO_MARK.length).split('\n')[0].trim();
    return JSON.parse(decodeURIComponent(escape(atob(b64))));
  } catch (e) {
    console.error(e);
    return null;
  }
}
