'use strict';

// 現場フォルダ：シフト表の現場の略称から、その案件の SharePoint のフォルダをアプリの中でたどる。
// PDF と写真はその場で開く（端末には保存しない）。Excel・Word は Office アプリへ、ほかはブラウザへ渡す。
// 略称とフォルダの対応は「現場フォルダ対応.json」（config.js の genbaMap）。読むだけで、書き込みはしない。
// このファイルは calendar.js の後・app.js の前に読み込む。

const GENBA_LONG = 3200; // 図面を拡大して読めるよう、資格証より細かく描く
const GENBA_BIG = 60 * 1024 * 1024; // これより大きい PDF はアプリの中で開かない
const GENBA_IMAGES = ['jpg', 'jpeg', 'png', 'gif', 'webp', 'bmp'];

const GENBA_CASE = /^[(\[（［].+?[)\]）］]\d{6}_/; // 案件フォルダの頭：(相市)260423_ ・ [メル]260113_
const GENBA_INDEX_HOURS = 6; // 案件フォルダの一覧を取り直す間隔
const GENBA_LIST_MINUTES = 5; // 開いたフォルダの中身を覚えておく時間（足されたファイルが出るように）

const genba = {
  map: null,
  index: {}, // 案件フォルダの一覧（そろえた名前 → { id, name }）。シフト表の現場名と同じ名前のフォルダを自動でつなぐため
  indexAt: 0,
  key: null, // 今出している場所（同じ場所を作り直さないため）
  lists: {}, // フォルダの中身（id → { at, list }。数分だけ覚える）
};

const genbaSites = () => (genba.map && genba.map.sites) || {};

// 名前を比べる時は、全角・半角、空白、「（仮称）」の違いを無視する
const genbaNorm = (text) => String(text || '').normalize('NFKC').toLowerCase().replace(/[\s　]/g, '').replace(/\(仮称\)/g, '');

// その略称のフォルダ：対応表にあればそれ（例外用）、無ければ、シフト表の現場名と同じ名前の案件フォルダ
function genbaFind(code) {
  if (!code || ((genba.map && genba.map.none) || []).includes(code)) return null;
  const site = genbaSites()[code];
  if (site) return { site, name: site.path.split('/').pop() };
  const subject = (shuccho.sites[code] || {}).subject;
  const hit = subject && genba.index[genbaNorm(subject)];
  return hit ? { item: hit, name: hit.name } : null;
}

// つながっている略称の全部（対応表のもの＋シフト表に出ていて名前の合うもの）
function genbaCodes() {
  return [...new Set([...Object.keys(genbaSites()), ...Object.keys(shuccho.sites)])].filter((c) => genbaFind(c));
}

async function genbaLoadIndex(source) {
  const list = await source.genbaIndex();
  const index = {};
  for (const f of list) index[genbaNorm(f.name.replace(GENBA_CASE, ''))] = { id: f.id, name: f.name };
  genba.index = index;
  genba.indexAt = Date.now();
  await store.put('meta', { index, at: genba.indexAt }, 'genbaIndex');
  renderTiles();
  if (genba.key === 'root') renderGenbaRoot();
  if (cal.shown) { cal.shown = ''; }
  applyView();
}
const genbaExt = (name) => (name.includes('.') ? name.split('.').pop().toLowerCase() : '');
const genbaSource = () => (LOCAL ? local : graph);

// 案件フォルダは 完工・未受注 へ移ることがあるので、同じ名前で順に探す
function genbaPaths(path) {
  const parts = path.split('/');
  const name = parts[parts.length - 1];
  const base = parts.slice(0, 2).join('/'); // 期/工種
  return [...new Set([path, `${base}/${name}`, `${base}/08_完工/${name}`, `${base}/09_未受注/${name}`, `${base}/01_見積中/${name}`])];
}

async function syncGenba(source) {
  const map = await source.genbaMap();
  if (map) genba.map = map;
  await store.put('meta', genba.map, 'genba');
  renderTiles();
  applyView();
  // 案件フォルダの一覧は数十回の問い合わせになるので、待たずに裏で取る。数時間は取り直さない
  if (Date.now() - genba.indexAt > GENBA_INDEX_HOURS * 3600000) {
    genbaLoadIndex(source).catch((e) => { if (!(e instanceof NeedLogin)) console.error(e); });
  }
}

function genbaRestore(saved, index) {
  if (saved) genba.map = saved;
  if (index && index.index) {
    genba.index = index.index;
    genba.indexAt = index.at || 0;
  }
}

function genbaTodayCode() {
  const t = calToday();
  const day = ((cal.months[`${t.y}-${t.m}`] || {}).days || {})[t.d];
  return day ? day.code : '';
}

function genbaTodayText() {
  const code = genbaTodayCode();
  return genbaFind(code) ? `今日：${code}` : '';
}

// applyView から呼ばれる
function genbaApply() {
  if (ui.view !== 'genba' || ui.gate) { genba.key = null; return; }
  if (history.state && history.state.viewer) return; // 図面を開いている間は、下の一覧を作り直さない
  const stack = (history.state && history.state.stack) || [];
  const key = stack.map((s) => s.id).join('>') || 'root';
  if (key === genba.key) return;
  genba.key = key;
  if (stack.length) renderGenbaFolder(stack);
  else renderGenbaRoot();
}

function genbaPush(stack) {
  ui.view = 'genba';
  history.pushState({ view: 'genba', stack }, '');
  applyView();
  window.scrollTo(0, 0);
}

// 略称の現場フォルダを開く（state は結果を出す場所）
let genbaBusy = false;
async function genbaOpenSite(code, state) {
  const found = genbaFind(code);
  if (!found || genbaBusy) return;
  if (!navigator.onLine) { state.textContent = '電波のあるところで開けます'; return; }
  genbaBusy = true;
  state.textContent = '探しています…';
  try {
    const item = found.item || await genbaSource().genbaResolve(found.site);
    state.textContent = '';
    genbaPush([{ id: item.id, name: code, full: item.name }]);
  } catch (e) {
    console.error(e);
    state.textContent = e instanceof NeedLogin ? 'ログインし直してください' : 'フォルダが見つかりません（事務に知らせてください）';
  } finally {
    genbaBusy = false;
  }
}

function renderGenbaRoot() {
  const box = $('genba');
  box.textContent = '';
  const all = genbaCodes();
  const sites = Object.fromEntries(all.map((c) => [c, genbaFind(c)]));
  const t = calToday();
  const today = genbaTodayCode();
  const mine = [];
  for (const day of Object.values((cal.months[`${t.y}-${t.m}`] || {}).days || {})) {
    if (sites[day.code] && day.code !== today && !mine.includes(day.code)) mine.push(day.code);
  }
  const rest = all.filter((c) => c !== today && !mine.includes(c)).sort((a, b) => a.localeCompare(b, 'ja'));
  const group = (title, codes, cls) => {
    if (!codes.length) return;
    box.append(el('h2', { class: 'section-title' }, title));
    const rows = el('div', { class: 'rows' });
    for (const code of codes) {
      const state = el('span', { class: 'row-state' });
      const name = (shuccho.sites[code] || {}).subject || sites[code].name;
      rows.append(el('button', { class: `row gb-site ${cls || ''}`, onclick: () => genbaOpenSite(code, state) },
        el('span', { class: 'gb-icon' }, '📁'),
        el('span', { class: 'gb-main' }, el('span', { class: 'row-title' }, code), el('span', { class: 'gb-sub' }, name)),
        state));
    }
    box.append(rows);
  };
  if (today && !sites[today]) {
    box.append(el('p', { class: 'yk-note' }, `今日の予定は「${today}」です。${((genba.map || {}).none || []).includes(today) ? '' : 'この現場のフォルダは、まだつながっていません。'}`));
  }
  group('今日の現場', sites[today] ? [today] : [], 'today');
  group('今月の自分の現場', mine);
  group('ほかの現場', rest);
  if (!all.length) box.append(el('p', { class: 'yk-note' }, '現場フォルダの一覧を読めませんでした。'));
}

function genbaSize(n) {
  if (!n) return '';
  return n >= 1048576 ? `${(n / 1048576).toFixed(1)}MB` : `${Math.max(1, Math.round(n / 1024))}KB`;
}

async function renderGenbaFolder(stack) {
  const box = $('genba');
  const here = stack[stack.length - 1];
  const key = genba.key;
  box.textContent = '';
  box.append(el('p', { class: 'gb-crumb' }, stack.map((s) => s.name).join(' › ')));
  if (stack.length === 1 && here.full) box.append(el('p', { class: 'gb-full' }, here.full));
  const kept = genba.lists[here.id];
  const fresh = kept && Date.now() - kept.at < GENBA_LIST_MINUTES * 60000;
  let list = fresh || (kept && !navigator.onLine) ? kept.list : null; // 電波が無い時は、古くても覚えている分を出す
  const status = el('p', { class: 'cal-state' }, list ? '' : '読み込み中…');
  box.append(status);
  if (!list) {
    if (!navigator.onLine) { status.textContent = '電波のあるところで開けます'; return; }
    try {
      list = await genbaSource().genbaList(here.id);
      genba.lists[here.id] = { at: Date.now(), list };
    } catch (e) {
      console.error(e);
      if (genba.key === key) status.textContent = e instanceof NeedLogin ? 'ログインし直してください' : `読めませんでした（${e.message}）`;
      return;
    }
  }
  if (genba.key !== key) return; // 読んでいる間に別の場所へ動いた
  status.remove();
  const folders = list.filter((x) => x.folder).sort((a, b) => a.name.localeCompare(b.name, 'ja'));
  const files = list.filter((x) => !x.folder && !x.name.startsWith('~$') && x.name !== 'desktop.ini' && x.name !== 'Thumbs.db')
    .sort((a, b) => a.name.localeCompare(b.name, 'ja'));
  const images = files.filter((f) => GENBA_IMAGES.includes(genbaExt(f.name)));
  if (!folders.length && !files.length) box.append(el('p', { class: 'cal-state' }, 'このフォルダは空です。'));
  const rows = el('div', { class: 'rows gb-rows' });
  for (const f of folders) {
    rows.append(el('button', { class: 'row gb-row', onclick: () => genbaPush([...stack, { id: f.id, name: f.name }]) },
      el('span', { class: 'gb-icon' }, '📁'),
      el('span', { class: 'gb-main' }, el('span', { class: 'gb-name' }, f.name)),
      el('span', { class: 'row-state' }, f.count != null ? `${f.count}件 ›` : '›')));
  }
  for (const f of files) {
    const ext = genbaExt(f.name);
    const icon = ext === 'pdf' ? '📄' : GENBA_IMAGES.includes(ext) ? '🖼️' : OFFICE_APPS[ext] ? '📊' : '📎';
    const state = el('span', { class: 'row-state' }, genbaSize(f.size));
    rows.append(el('button', { class: 'row gb-row', onclick: () => genbaOpenFile(f, images, state) },
      f.thumb ? el('img', { class: 'gb-thumb', src: f.thumb, alt: '', loading: 'lazy' }) : el('span', { class: 'gb-icon' }, icon),
      el('span', { class: 'gb-main' }, el('span', { class: 'gb-name' }, f.name)),
      state));
  }
  box.append(rows);
}

async function genbaPdfPage(doc, n) {
  const page = await doc.getPage(n);
  const v1 = page.getViewport({ scale: 1 });
  const viewport = page.getViewport({ scale: Math.min(6, GENBA_LONG / Math.max(v1.width, v1.height)) });
  const c = document.createElement('canvas');
  c.width = Math.round(viewport.width);
  c.height = Math.round(viewport.height);
  const ctx = c.getContext('2d');
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, c.width, c.height);
  await page.render({ canvasContext: ctx, viewport }).promise;
  const blob = await toBlob(c);
  c.width = 0; // 大きい図面のメモリをすぐ返す
  return blob;
}

async function genbaOpenFile(f, images, state) {
  if (genbaBusy) return;
  const ext = genbaExt(f.name);
  const isImage = GENBA_IMAGES.includes(ext);
  const size = genbaSize(f.size);
  if (!(ext === 'pdf' && f.size <= GENBA_BIG) && !isImage) { // アプリの中では開けないもの
    const link = { web: f.webUrl, direct: f.direct || '', mode: 'view' };
    const app = officeHref(link);
    if (app) {
      location.href = app;
      fallbackToBrowser(link);
    } else openInBrowser(link);
    return;
  }
  if (!navigator.onLine) { state.textContent = '電波のあるところで開けます'; return; }
  genbaBusy = true;
  state.textContent = '読み込み中…';
  try {
    const source = genbaSource();
    if (isImage) {
      const cache = {};
      await openViewer({
        title: f.name, pages: images.length, start: images.indexOf(f),
        titleOf: (i) => images[i].name,
        load: async (i) => cache[i] || (cache[i] = new Blob([await source.genbaImage(images[i])])),
      });
    } else {
      const doc = await pdfjsLib.getDocument({ data: await source.genbaData(f) }).promise;
      const cache = new Map();
      await openViewer({
        title: f.name, pages: doc.numPages,
        load: async (i) => {
          if (!cache.has(i)) {
            cache.set(i, await genbaPdfPage(doc, i + 1));
            if (cache.size > 6) cache.delete(cache.keys().next().value); // 覚えるのは直近の数ページだけ
          }
          return cache.get(i);
        },
        close: () => doc.destroy(),
      });
    }
    state.textContent = size;
  } catch (e) {
    console.error(e);
    state.textContent = e instanceof NeedLogin ? 'ログインし直してください' : '開けませんでした';
  } finally {
    genbaBusy = false;
  }
}
