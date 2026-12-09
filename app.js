'use strict';

const CFG = window.APP_CONFIG;
const PARAMS = new URLSearchParams(location.search);
const LOCAL = PARAMS.has('local'); // 開発用：ログインせず、serve.py 経由で同期フォルダを読む
// 試作の画面を出す合図：右上メニューの「試作の画面を出す」（全員の個人フォルダが見える人にだけ出る）か、
// アドレスに ?trial を付けて開くと、その端末で出るようになる（?trial=off で戻す）
if (PARAMS.has('trial')) localStorage.setItem('trial', PARAMS.get('trial') === 'off' ? '' : '1');
let TRIAL = LOCAL || localStorage.getItem('trial') === '1';
const SCOPES = ['Files.Read.All'];
const MAIL_SCOPES = ['Mail.Send']; // 休みの希望を出した時の知らせ（本人のアカウントから決まった文面を送る）だけに使う
const WRITE_SCOPES = ['Files.ReadWrite.All']; // 出張精算の保存の時だけ使う（本人が書ける場所にしか書けない）
const FACE_LONG = 2000; // 保存する画像の長辺(px)
const THUMB_LONG = 640;
const EXTS = ['pdf', 'jpg', 'jpeg', 'png'];
const $ = (id) => document.getElementById(id);

// ---------- 端末内の保存（IndexedDB） ----------
const store = (() => {
  let dbp;
  const open = () => dbp || (dbp = new Promise((resolve, reject) => {
    const req = indexedDB.open('shikaku', 1);
    req.onupgradeneeded = () => {
      req.result.createObjectStore('items', { keyPath: 'id' });
      req.result.createObjectStore('faces');
      req.result.createObjectStore('meta');
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  }));
  const run = async (name, mode, fn) => {
    const db = await open();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(name, mode);
      const req = fn(tx.objectStore(name));
      tx.oncomplete = () => resolve(req && req.result);
      tx.onerror = () => reject(tx.error);
      tx.onabort = () => reject(tx.error);
    });
  };
  return {
    get: (name, key) => run(name, 'readonly', (s) => s.get(key)),
    all: (name) => run(name, 'readonly', (s) => s.getAll()),
    put: (name, value, key) => run(name, 'readwrite', (s) => (key === undefined ? s.put(value) : s.put(value, key))),
    del: (name, key) => run(name, 'readwrite', (s) => s.delete(key)),
    clear: (name) => run(name, 'readwrite', (s) => s.clear()),
  };
})();

async function clearSaved() {
  await Promise.all([store.clear('items'), store.clear('faces'), store.clear('meta')]);
}

// ---------- 取得元：Microsoft Graph ----------
class NeedLogin extends Error {}
class NoFolder extends Error {}

// 同じ問い合わせを短い間に何度もしないよう、結果をしばらく覚えて使い回す（失敗は覚えない）
const memo = (() => {
  const kept = new Map();
  return (key, ms, fn) => {
    const hit = kept.get(key);
    if (hit && Date.now() - hit.at < ms) return hit.p;
    const p = fn();
    kept.set(key, { at: Date.now(), p });
    p.catch(() => { if (kept.get(key) && kept.get(key).p === p) kept.delete(key); });
    return p;
  };
})();
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

// 読めなかったもの（メニューの下に出す。「ボタンが出ない」と言われた時に原因を追うため）
const syncErrors = {};
function noteError(label, e) {
  if (e) syncErrors[label] = (e && e.message) || String(e);
  else delete syncErrors[label];
  const box = $('errText');
  if (!box) return;
  const list = Object.entries(syncErrors).map(([k, v]) => `${k}（${v}）`);
  box.textContent = list.length ? `読めなかったもの：${list.join('、')}` : '';
  box.hidden = !list.length;
}

const graph = {
  msal: null,
  account: null,

  async init() {
    if (!CFG.clientId) return false;
    this.msal = new msal.PublicClientApplication({
      auth: {
        clientId: CFG.clientId,
        authority: `https://login.microsoftonline.com/${CFG.tenantId}`,
        redirectUri: location.origin + location.pathname.replace(/index\.html$/, ''),
      },
      cache: { cacheLocation: 'localStorage' },
    });
    await this.msal.initialize();
    const result = await this.msal.handleRedirectPromise().catch(() => null);
    this.account = (result && result.account) || this.msal.getAllAccounts()[0] || null;
    return true;
  },

  login() {
    return this.msal.loginRedirect({ scopes: SCOPES, prompt: 'select_account' });
  },

  async logout() {
    if (!this.msal || !this.account) return;
    // 端末側の記録だけ消す（会社アカウント自体のサインアウト画面には飛ばさない）
    await this.msal.clearCache({ account: this.account }).catch(() => {});
    this.account = null;
  },

  async token(scopes = SCOPES) {
    if (!this.account) throw new NeedLogin();
    try {
      const r = await this.msal.acquireTokenSilent({ scopes, account: this.account });
      return r.accessToken;
    } catch (e) {
      if (e instanceof msal.InteractionRequiredAuthError) throw new NeedLogin();
      throw e;
    }
  },

  // 書き込み（出張精算の保存・取り消し）。409 は呼び出し側で見る
  async send(method, path, body, type, scopes = WRITE_SCOPES) {
    const res = await fetch(`https://graph.microsoft.com/v1.0${path}`, {
      method,
      headers: { Authorization: `Bearer ${await this.token(scopes)}`, ...(type ? { 'Content-Type': type } : {}) },
      body,
    });
    if (res.status === 401) throw new NeedLogin();
    if (res.status === 403) throw new Error('保存する権限がありません');
    if (!res.ok && res.status !== 409) throw new Error(`Graph ${res.status}`);
    return res;
  },

  // ログインした人の氏名（書類に出す用。姓と名の間の空白はそのまま）
  fullName() {
    return (this.account && this.account.name) || this.person();
  },

  async get(path) {
    let res;
    for (let n = 0; ; n++) {
      res = await fetch(`https://graph.microsoft.com/v1.0${path}`, {
        headers: { Authorization: `Bearer ${await this.token()}` },
      });
      // 混んでいて断られた時は、言われた秒数（長くても10秒）待って取り直す
      if (![429, 503, 504].includes(res.status) || n >= 3) break;
      await sleep(Math.min(10, Number(res.headers.get('Retry-After')) || 2 * (n + 1)) * 1000);
    }
    if (res.status === 404) return null;
    if (res.status === 401) throw new NeedLogin();
    if (!res.ok) throw new Error(`Graph ${res.status}`);
    return res.json();
  },

  // SharePoint のアドレスから、その場所の id を引く（変わらないので覚えておく）
  share(url) {
    const b64 = btoa(unescape(encodeURIComponent(url)))
      .replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
    return memo(`share:${url}`, 3600000, () => this.get(`/shares/u!${b64}/driveItem?$select=id,parentReference`));
  },

  person() {
    if (!this.account) throw new NeedLogin();
    const as = sessionStorage.getItem('previewAs'); // 確認用（下の「ほかの人の画面を見る」）
    if (as) return as;
    const mail = (this.account.username || '').toLowerCase();
    const mapped = Object.entries(CFG.nameMap || {}).find(([k]) => k.toLowerCase() === mail);
    return mapped ? mapped[1] : (this.account.name || '').replace(/[\s　]/g, '');
  },

  async list(person) {
    const base = await this.share(CFG.folderUrl);
    if (!base) throw new Error('資格証フォルダが開けません');
    const root = `/drives/${base.parentReference.driveId}/items/${base.id}`;
    const seg = encodeURIComponent;
    if (!(await this.get(`${root}:/${seg(person)}?$select=id`))) throw new NoFolder(person);
    const out = [];
    for (const [si, sec] of CFG.sections.entries()) {
      let url = `${root}:/${seg(person)}/${seg(sec.folder)}:/children?$top=200`;
      while (url) {
        const page = await this.get(url);
        if (!page) break;
        for (const it of page.value) {
          if (!it.file) continue;
          out.push({
            id: it.id, name: it.name, eTag: it.eTag, section: si,
            data: async () => (await fetch(it['@microsoft.graph.downloadUrl'])).arrayBuffer(),
          });
        }
        url = page['@odata.nextLink'] ? page['@odata.nextLink'].replace('https://graph.microsoft.com/v1.0', '') : null;
      }
    }
    return out;
  },

  // 個人フォルダ（番号_氏名）の給料明細。フォルダが無ければ null
  async meisaiFiles(person) {
    return this.personalFiles(person, CFG.meisaiFolder);
  },

  // 個人フォルダ（番号_氏名）の場所。無ければ null
  async personalDir(person) {
    const base = await this.share(CFG.personalUrl);
    if (!base) return null;
    const drive = `/drives/${base.parentReference.driveId}`;
    const root = `${drive}/items/${base.id}`;
    const dirs = await memo('personalDirs', 60000, () => this.get(`${root}/children?$top=200&$select=id,name,folder`));
    this.people = dirs ? dirs.value.filter((d) => d.folder).map((d) => d.name.replace(/^\d+_/, '')) : [];
    const own = dirs && dirs.value.find((d) => d.folder && d.name.replace(/^\d+_/, '').replace(/[\s　]/g, '') === person);
    return own ? { drive, root, own, path: `${root}:/${encodeURIComponent(own.name)}` } : null;
  },

  // 出張精算：個人フォルダの有無・選択肢の一覧・出した報告
  async shucchoInit(person) {
    const dir = await this.personalDir(person);
    if (!dir) return { ok: false };
    let master = null;
    if (CFG.shucchoMaster) {
      const b64 = btoa(unescape(encodeURIComponent(CFG.shucchoMaster)))
        .replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
      const item = await this.get(`/shares/u!${b64}/driveItem`);
      if (item && item['@microsoft.graph.downloadUrl']) master = await (await fetch(item['@microsoft.graph.downloadUrl'])).json();
    }
    const list = () => this.get(`${dir.path}/${encodeURIComponent(SHUCCHO_DIR)}:/children?$top=200`);
    const page = await list();
    const files = page ? page.value.filter((it) => it.file).map((it) => ({
      id: it.id, name: it.name,
      // ダウンロード用のアドレスは時間で切れるので、開くたびに取り直す
      data: async () => {
        const fresh = (((await list()) || {}).value || []).find((f) => f.id === it.id);
        if (!fresh) throw new Error('ファイルが見つかりません');
        return (await fetch(fresh['@microsoft.graph.downloadUrl'])).arrayBuffer();
      },
    })) : [];
    return { ok: true, master, files };
  },

  // ---- 現場フォルダ（読むだけ）
  async driveBase() {
    if (!this.drive) {
      const base = await this.share(CFG.personalUrl);
      if (!base) throw new Error('ドキュメントの場所が開けません');
      this.drive = `/drives/${base.parentReference.driveId}`;
    }
    return this.drive;
  },

  // 略称とフォルダの対応表。読めなければ null
  async genbaMap() {
    if (!CFG.genbaMap) return null;
    const b64 = btoa(unescape(encodeURIComponent(CFG.genbaMap)))
      .replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
    const item = await this.get(`/shares/u!${b64}/driveItem`);
    return item && item['@microsoft.graph.downloadUrl'] ? (await fetch(item['@microsoft.graph.downloadUrl'])).json() : null;
  },

  // 対応表の場所からフォルダを探す。完工などへ移っていれば同じ名前で探し直す
  async genbaResolve(site) {
    const d = await this.driveBase();
    const seg = (p) => p.split('/').map(encodeURIComponent).join('/');
    for (const p of genbaPaths(site.path)) {
      const it = await this.get(`${d}/root:/${seg(p)}?$select=id,name,folder`);
      if (it && it.folder) return { id: it.id, name: it.name };
    }
    const name = site.path.split('/').pop();
    const found = await this.get(`${d}/root/search(q='${encodeURIComponent(name.replace(/'/g, "''"))}')?$select=id,name,folder&$top=25`);
    const hit = found && found.value.find((v) => v.folder && v.name === name);
    if (!hit) throw new Error('フォルダが見つかりません');
    return { id: hit.id, name: hit.name };
  },

  // 案件フォルダの一覧（今期・前期の 期\工種 の直下と、その中の 見積中・工芸大学・完工・未受注）
  async genbaIndex() {
    const d = await this.driveBase();
    const seg = (p) => p.split('/').map(encodeURIComponent).join('/');
    const folders = async (path) => {
      const out = [];
      let url = `${d}/root${path ? `:/${seg(path)}:` : ''}/children?$top=200&$select=id,name,folder`;
      while (url) {
        const page = await this.get(url);
        if (!page) break;
        out.push(...page.value.filter((v) => v.folder));
        url = page['@odata.nextLink'] ? page['@odata.nextLink'].replace('https://graph.microsoft.com/v1.0', '') : null;
      }
      return out;
    };
    const found = [];
    const terms = (await folders('')).filter((f) => /^01_第\d+期/.test(f.name));
    await Promise.all(terms.map(async (term) => {
      await Promise.all((await folders(term.name)).map(async (kind) => {
        const base = `${term.name}/${kind.name}`;
        const level = await folders(base);
        found.push(...level.filter((f) => GENBA_CASE.test(f.name)));
        await Promise.all(level.filter((f) => !GENBA_CASE.test(f.name)).map(async (box) => {
          found.push(...(await folders(`${base}/${box.name}`)).filter((f) => GENBA_CASE.test(f.name)));
        }));
      }));
    }));
    return found.map((f) => ({ id: f.id, name: f.name }));
  },

  async genbaList(id) {
    const d = await this.driveBase();
    const out = [];
    let url = `${d}/items/${id}/children?$top=200&$select=id,name,folder,file,size,webUrl,parentReference&$expand=thumbnails($select=small)`;
    while (url) {
      const page = await this.get(url);
      if (!page) throw new Error('フォルダが開けません');
      for (const it of page.value) {
        const dir = decodeURIComponent(((it.parentReference && it.parentReference.path) || '').split('root:')[1] || '');
        const image = /\.(jpe?g|png|gif|webp|bmp)$/i.test(it.name);
        out.push({
          id: it.id, name: it.name, folder: !!it.folder, count: it.folder ? it.folder.childCount : null, size: it.size, webUrl: it.webUrl,
          direct: encodeURI(`${CFG.genbaRoot}${dir}/${it.name}`),
          thumb: image && it.thumbnails && it.thumbnails[0] && it.thumbnails[0].small ? it.thumbnails[0].small.url : '',
        });
      }
      url = page['@odata.nextLink'] ? page['@odata.nextLink'].replace('https://graph.microsoft.com/v1.0', '') : null;
    }
    return out;
  },

  async genbaData(item) {
    const d = await this.driveBase();
    const it = await this.get(`${d}/items/${item.id}`);
    if (!it || !it['@microsoft.graph.downloadUrl']) throw new Error('ファイルが開けません');
    return (await fetch(it['@microsoft.graph.downloadUrl'])).arrayBuffer();
  },

  // 写真は、通信を抑えるために長辺2000pxに縮めたものを取る（取れなければ元のまま）
  async genbaImage(item) {
    const d = await this.driveBase();
    try {
      const t = await this.get(`${d}/items/${item.id}/thumbnails/0?$select=c2000x2000`);
      if (t && t.c2000x2000 && t.c2000x2000.url) return await (await fetch(t.c2000x2000.url)).arrayBuffer();
    } catch (e) {
      if (e instanceof NeedLogin) throw e;
    }
    return this.genbaData(item);
  },

  // シフト表のブック（新しい年度が先）
  shiftBooks() {
    return memo('shiftBooks', 300000, async () => {
      const t = (CFG.tiles || []).find((x) => x.shared && [].concat(x.shared.match).includes('シフト表'));
      const files = t && await this.sharedFiles(t.shared.folder);
      return files ? pickFiles(files, t.shared) : [];
    });
  },

  // シフト表の1か月ぶん（2行目〜67行目・A〜AO列。下のほうは現場の一覧）の値。読めなければ null
  // シフト表は年度ごとに1冊。year を渡すと、その年の表がある冊を新しい方から2冊まで探す
  // （年度替わりの前後は、新しい冊の同じ月が来年の表になっているため）。どれも合わなければ新しい冊の表を返す
  shiftMonth(month, year) {
    return memo(`shift:${year || ''}-${month}`, 60000, async () => {
      let first = null;
      for (const f of (await this.shiftBooks()).slice(0, 2)) {
        const sheet = `/drives/${f.parentReference.driveId}/items/${f.id}/workbook/worksheets('${encodeURIComponent(`${month}月`)}')`;
        const r = await this.get(`${sheet}/range(address='A2:AO67')?$select=values`);
        if (!r) continue;
        if (!year || Number(r.values[0][2]) === year) {
          if (year) this.shiftAt[`${year}-${month}`] = sheet;
          return r.values;
        }
        first = first || r.values;
      }
      return first;
    });
  },
  shiftAt: {}, // '2026-12' → その月のシートの場所（書く時に使う）

  // 休みの希望の設定（OK を出す人の氏名と、知らせのメールの宛先）。無ければ null
  kibouConf() {
    return memo('kibouConf', 600000, async () => {
      if (!CFG.kibouConf) return null;
      const b64 = btoa(unescape(encodeURIComponent(CFG.kibouConf)))
        .replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
      const item = await this.get(`/shares/u!${b64}/driveItem`);
      return item && item['@microsoft.graph.downloadUrl'] ? (await fetch(item['@microsoft.graph.downloadUrl'])).json() : null;
    });
  },

  // 工具：一覧（kougu_list.py が台帳2冊から作る json。アプリは読むだけ）。無ければ null
  kouguList() {
    return memo('kouguList', 600000, async () => {
      if (!CFG.kouguList) return null;
      const b64 = btoa(unescape(encodeURIComponent(CFG.kouguList)))
        .replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
      const item = await this.get(`/shares/u!${b64}/driveItem`);
      return item && item['@microsoft.graph.downloadUrl'] ? (await fetch(item['@microsoft.graph.downloadUrl'])).json() : null;
    });
  },

  // 工具の持ち主（アプリが書く json）と、その版。版は、書く時に「読んだ後でほかの人が書いていないか」を確かめるのに使う
  async kouguState() {
    const b64 = btoa(unescape(encodeURIComponent(CFG.kouguState || '')))
      .replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
    const item = await this.get(`/shares/u!${b64}/driveItem`);
    if (!item || !item['@microsoft.graph.downloadUrl']) throw new Error('工具の持ち主が読めません');
    const res = await fetch(item['@microsoft.graph.downloadUrl'], { cache: 'no-store' });
    if (!res.ok) throw new Error(`工具の持ち主 ${res.status}`);
    return { state: await res.json(), etag: item.eTag, at: `/drives/${item.parentReference.driveId}/items/${item.id}` };
  },

  // 持ち主の一覧をまるごと書く。読んだ時の版から変わっていたら（ほかの人が先に書いた）書かずに changed を投げる → 呼ぶ側が読み直してやり直す
  async kouguPut(state, ver) {
    if (sessionStorage.getItem('previewAs')) throw new Error('ほかの人の画面を表示中（確認用）は書けません');
    const res = await fetch(`https://graph.microsoft.com/v1.0${ver.at}/content`, {
      method: 'PUT',
      headers: { Authorization: `Bearer ${await this.token(WRITE_SCOPES)}`, 'Content-Type': 'application/json', 'If-Match': ver.etag },
      body: JSON.stringify(state, null, 1),
    });
    if (res.status === 401) throw new NeedLogin();
    if (res.status === 403) throw new Error('保存する権限がありません。事務所に知らせてください');
    if (res.status === 412 || res.status === 409) throw Object.assign(new Error('changed'), { changed: true });
    if (res.status === 423) throw new Error('ほかで使われていて書けません。少し待ってから、もう一度押してください');
    if (!res.ok) throw new Error(`Graph ${res.status}`);
  },

  // ログインした人のアカウントから、決まった文面のメールを1通送る
  async sendMail(to, subject, text) {
    if (sessionStorage.getItem('previewAs')) throw new Error('ほかの人の画面を表示中（確認用）は送れません');
    const message = { subject, body: { contentType: 'Text', content: text }, toRecipients: [{ emailAddress: { address: to } }] };
    const res = await this.send('POST', '/me/sendMail', JSON.stringify({ message, saveToSentItems: true }), 'application/json', MAIL_SCOPES);
    if (!res.ok) throw new Error(`Graph ${res.status}`);
  },

  // みんなの予定から書く時の選択肢：シフト表のマスのプルダウンと同じ一覧（BV40:BV67。現場の表示名と、公休・欠勤・有給・振替）
  shiftChoices(month, year) {
    return memo(`shiftChoices:${year}-${month}`, 300000, async () => {
      await this.shiftMonth(month, year);
      const sheet = this.shiftAt[`${year}-${month}`];
      const r = sheet && await this.get(`${sheet}/range(address='BV40:BV67')?$select=values`);
      if (!r) throw new Error('シフト表が見つかりません');
      return r.values.map((v) => String(v[0] == null ? '' : v[0]).trim()).filter(Boolean);
    });
  },

  // シフト表の1マス（略称の段と、その下のメモの段）を書く。cell: { row: 略称の段の行, day, full: その行の氏名, code, memo, was: { code, memo } }
  // 書く前にその行を読み直して、行がずれていないか・ほかの人が先に変えていないかを確かめる
  async shiftSave(month, year, cell) {
    const values = await this.shiftMonth(month, year);
    const sheet = this.shiftAt[`${year}-${month}`];
    if (!sheet) throw new Error('シフト表が見つかりません');
    const busy = 'シフト表がほかで使われていて書けません。少し待ってから、もう一度押してください';
    const n = 9 + cell.day; // J列が1日
    const col = (n > 26 ? String.fromCharCode(64 + Math.floor((n - 1) / 26)) : '') + String.fromCharCode(65 + ((n - 1) % 26));
    const now = await this.get(`${sheet}/range(address='C${cell.row}:AN${cell.row + 1}')?$select=values`);
    if (!now) throw new Error('シフト表が読めませんでした');
    if (shucchoTrim(now.values[0][0]) !== cell.full) throw new Error('シフト表の行が変わっています。画面を開き直してから、もう一度入れてください');
    const cur = { code: shucchoTrim(now.values[0][n - 3]), memo: String(now.values[1][n - 3] || '').trim() };
    if (cur.code !== cell.was.code || cur.memo !== cell.was.memo) throw Object.assign(new Error('changed'), { now: cur });
    let res;
    try {
      res = await this.send('PATCH', `${sheet}/range(address='${col}${cell.row}:${col}${cell.row + 1}')`, JSON.stringify({ values: [[cell.code], [cell.memo]] }), 'application/json');
    } catch (e) {
      if (/Graph 423/.test(e.message)) throw new Error(busy);
      throw e;
    }
    if (res.status === 409) throw new Error(busy);
    // 1分のあいだ使い回す分も合わせておく
    if (values && values[cell.row - 2]) { values[cell.row - 2][8 + cell.day] = cell.code; values[cell.row - 1][8 + cell.day] = cell.memo; }
  },

  // シフト表の DATA シートの「取引先短縮名・取引先名称」
  shiftClients() {
    return memo('shiftClients', 600000, async () => {
      const f = (await this.shiftBooks())[0];
      if (!f) return null;
      const r = await this.get(`/drives/${f.parentReference.driveId}/items/${f.id}/workbook/worksheets('DATA')/range(address='B2:C80')?$select=values`);
      return r ? r.values : null;
    });
  },

  // 月報を書く：本人の今年度の出勤簿（xlsx）。無ければ null
  geppoBook() {
    const person = this.person();
    return memo(`geppoBook:${person}`, 300000, async () => {
      const files = await this.personalFiles(person, '月報');
      const f = files && pickFile(files.filter((x) => /\.xlsx$/i.test(x.name)), { match: ['出勤簿'] });
      return f ? { name: f.name, at: `/drives/${f.parentReference.driveId}/items/${f.id}` } : null;
    });
  },

  // 出勤簿の1か月ぶん（7〜37行目の 始1・終1・越・始2・終2・越・現場名・受注先・備考・実働）。
  // 出勤簿は年度ごとの1冊（26-27 なら 2026年7月〜2027年6月）で、その外の月は { none: true }
  async geppoMonth(month, year) {
    const f = await this.geppoBook();
    if (!f) return null;
    const start = /^(\d\d)-\d\d/.exec(f.name);
    if (!start || year !== 2000 + Number(start[1]) + (month >= 7 ? 0 : 1)) return { none: true };
    const r = await this.get(`${f.at}/workbook/worksheets('${encodeURIComponent(`${month}月`)}')/range(address='AD7:BG37')?$select=values`);
    if (!r) return { none: true };
    return { rows: r.values.map((v) => [0, 1, 2, 3, 4, 5, 6, 13, 17, 29].map((c) => v[c])) }; // AD〜AI・AJ・AQ・AU・BG
  },

  // その日の行（6＋日）の 始・終・越×2 と、変わった時だけ備考を書く。ほかのセルには触らない
  async geppoSave(month, year, day, row) {
    const f = await this.geppoBook();
    const start = f && /^(\d\d)-\d\d/.exec(f.name);
    if (!start || year !== 2000 + Number(start[1]) + (month >= 7 ? 0 : 1)) throw new Error('出勤簿が見つかりません');
    const sheet = `${f.at}/workbook/worksheets('${encodeURIComponent(`${month}月`)}')`;
    const put = async (address, values) => {
      let res;
      try {
        res = await this.send('PATCH', `${sheet}/range(address='${address}')`, JSON.stringify({ values }), 'application/json');
      } catch (e) {
        if (/Graph 423/.test(e.message)) throw new Error('出勤簿がほかで開かれていて書けません。閉じてから、もう一度押してください');
        throw e;
      }
      if (res.status === 409) throw new Error('出勤簿がほかで開かれていて書けません。閉じてから、もう一度押してください');
    };
    const v = (x) => (x == null ? '' : x);
    const r = 6 + day;
    await put(`AD${r}:AI${r}`, [[v(row.s1), v(row.e1), row.o1 ? '✔' : '', v(row.s2), v(row.e2), row.o2 ? '✔' : '']]);
    if (row.note !== row.noteWas) await put(`AU${r}`, [[row.note]]);
  },

  async shucchoSave(person, name, blob, replace) {
    const dir = await this.personalDir(person);
    if (!dir) throw new Error('個人フォルダが見つかりません');
    // 「出張精算」フォルダが無ければ作る（もうあれば 409 が返るだけ）
    await this.send('POST', `${dir.drive}/items/${dir.own.id}/children`,
      JSON.stringify({ name: SHUCCHO_DIR, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }), 'application/json');
    const res = await this.send('PUT',
      `${dir.path}/${encodeURIComponent(SHUCCHO_DIR)}/${encodeURIComponent(name)}:/content?@microsoft.graph.conflictBehavior=${replace ? 'replace' : 'fail'}`,
      blob, 'application/pdf');
    if (res.status === 409) throw new Error('同じ名前の報告がもうあります');
  },

  async shucchoDelete(person, file) {
    const dir = await this.personalDir(person);
    if (!dir) throw new Error('個人フォルダが見つかりません');
    await this.send('DELETE', `${dir.drive}/items/${file.id}`);
  },

  async personalFiles(person, sub) {
    const found = await this.personalDir(person);
    if (!found) return null;
    const { root, own } = found;
    const page = await this.get(`${root}:/${encodeURIComponent(own.name)}/${encodeURIComponent(sub)}:/children?$top=200`);
    // directUrl はファイルそのもののアドレス（Excel などのアプリに渡す用）
    const dir = `${CFG.personalUrl}/${own.name}/${sub}`;
    return page ? page.value.filter((it) => it.file).map((it) => ({ ...it, directUrl: encodeURI(`${dir}/${it.name}`) })) : null;
  },

  // 個人フォルダの sub フォルダの書類（一覧で出す用）。無ければ null
  async docs(person, sub) {
    const files = await this.personalFiles(person, sub);
    if (!files) return null;
    return files.map((it) => ({
      id: it.id, name: it.name,
      // ダウンロード用のアドレスは時間で切れるので、開くたびに取り直す
      data: async () => {
        const fresh = ((await this.personalFiles(person, sub)) || []).find((f) => f.id === it.id);
        if (!fresh) throw new Error('ファイルが見つかりません');
        return (await fetch(fresh['@microsoft.graph.downloadUrl'])).arrayBuffer();
      },
    }));
  },

  // みんなで使うフォルダ（SharePoint のアドレスで指定）にあるファイル。開けなければ null
  async sharedFiles(folderUrl) {
    const base = await this.share(folderUrl);
    if (!base) return null;
    const page = await this.get(`/drives/${base.parentReference.driveId}/items/${base.id}/children?$top=200`);
    return page ? page.value.filter((it) => it.file).map((it) => ({ ...it, directUrl: encodeURI(`${folderUrl}/${it.name}`) })) : null;
  },

  // 個人フォルダの有給データ（json）。無ければ null
  async yukyu(person) {
    const files = await this.personalFiles(person, CFG.yukyuFolder);
    const f = files && files.find((it) => /\.json$/i.test(it.name));
    return f ? (await fetch(f['@microsoft.graph.downloadUrl'])).json() : null;
  },

  async meisai(person) {
    const files = await this.meisaiFiles(person);
    if (!files) return null;
    return files.map((it) => ({
      id: it.id, name: it.name,
      // ダウンロード用のアドレスは時間で切れるので、開くたびに取り直す
      data: async () => {
        const fresh = ((await this.meisaiFiles(person)) || []).find((f) => f.id === it.id);
        if (!fresh) throw new Error('ファイルが見つかりません');
        return (await fetch(fresh['@microsoft.graph.downloadUrl'])).arrayBuffer();
      },
    }));
  },
};

// ---------- 取得元：開発用のローカルフォルダ ----------
const local = {
  async person() {
    return (await (await fetch('_local/person')).json()).name;
  },
  fullName() {
    return this.person();
  },
  // 出張精算（確認用：保存先は serve.py が _dev\保存テスト に振り替える）
  async shucchoInit(person) {
    const q = `root=kojin&person=${encodeURIComponent(person)}&sub=${encodeURIComponent(SHUCCHO_DIR)}`;
    const files = await (await fetch(`_local/list?${q}`)).json();
    const at = decodeURI(CFG.shucchoMaster || '').split('Shared Documents/').pop();
    const cut = at.lastIndexOf('/');
    const res = await fetch(`_local/file?root=doc&path=${encodeURIComponent(at.slice(0, cut))}&name=${encodeURIComponent(at.slice(cut + 1))}`);
    return {
      ok: true,
      master: res.ok ? await res.json() : null,
      files: files.map((f) => ({ id: f.name, name: f.name, data: async () => (await fetch(`_local/file?${q}&name=${encodeURIComponent(f.name)}`)).arrayBuffer() })),
    };
  },
  async shiftMonth(month, year) {
    const res = await fetch(`_local/shift?month=${month}${year ? `&year=${year}` : ''}`);
    return res.ok ? res.json() : null;
  },
  // 工具（確認用）：一覧は本物の json を読む。持ち主は serve.py が _dev\保存テスト\工具 の写しに書く（本物には書かない）
  async kouguList() {
    const at = decodeURI(CFG.kouguList || '').split('Shared Documents/').pop();
    const cut = at.lastIndexOf('/');
    const res = await fetch(`_local/file?root=doc&path=${encodeURIComponent(at.slice(0, cut))}&name=${encodeURIComponent(at.slice(cut + 1))}`);
    return res.ok ? res.json() : null;
  },
  async kouguState() {
    const res = await fetch('_local/kougu-state');
    if (!res.ok) throw new Error(`工具の持ち主 ${res.status}`);
    return res.json();
  },
  async kouguPut(state, ver) {
    const res = await fetch('_local/kougu-save', { method: 'POST', body: JSON.stringify({ state, etag: ver.etag }) });
    if (res.status === 412) throw Object.assign(new Error('changed'), { changed: true });
    if (!res.ok) throw new Error(`保存 ${res.status}`);
  },
  // みんなの予定から書く（確認用：serve.py が _dev\保存テスト\シフト表 に上書きの分だけ持つ。本物のシフト表には書かない）
  async shiftChoices(month, year) {
    const res = await fetch(`_local/shift?month=${month}&year=${year}&part=choices`);
    if (!res.ok) throw new Error('シフト表が見つかりません');
    return (await res.json()).map((v) => String(v[0] == null ? '' : v[0]).trim()).filter(Boolean);
  },
  async kibouConf() {
    const at = decodeURI(CFG.kibouConf || '').split('Shared Documents/').pop();
    const cut = at.lastIndexOf('/');
    const res = await fetch(`_local/file?root=doc&path=${encodeURIComponent(at.slice(0, cut))}&name=${encodeURIComponent(at.slice(cut + 1))}`);
    return res.ok ? res.json() : null;
  },
  // 確認用：メールは送らず、serve.py が _dev\保存テスト\メール.txt に書き足す
  async sendMail(to, subject, text) {
    const res = await fetch('_local/mail', { method: 'POST', body: JSON.stringify({ to, subject, text }) });
    if (!res.ok) throw new Error(`メール ${res.status}`);
  },
  async shiftSave(month, year, cell) {
    const res = await fetch(`_local/shift-save?month=${month}&year=${year}`, { method: 'POST', body: JSON.stringify(cell) });
    if (res.status === 409) throw Object.assign(new Error('changed'), { now: await res.json() });
    if (!res.ok) throw new Error(`保存 ${res.status}`);
  },
  // 現場フォルダ（確認用：同期フォルダをそのまま読む。id はドキュメントの一番上からの場所）
  async genbaMap() {
    const at = decodeURI(CFG.genbaMap || '').split('Shared Documents/').pop();
    const cut = at.lastIndexOf('/');
    const res = await fetch(`_local/file?root=doc&path=${encodeURIComponent(at.slice(0, cut))}&name=${encodeURIComponent(at.slice(cut + 1))}`);
    return res.ok ? res.json() : null;
  },
  async genbaResolve(site) {
    for (const p of genbaPaths(site.path)) {
      if ((await fetch(`_local/tree?path=${encodeURIComponent(p)}`)).ok) return { id: p, name: p.split('/').pop() };
    }
    throw new Error('フォルダが見つかりません');
  },
  async genbaIndex() {
    const res = await fetch('_local/cases');
    return res.ok ? res.json() : [];
  },
  async genbaList(id) {
    const res = await fetch(`_local/tree?path=${encodeURIComponent(id)}`);
    if (!res.ok) throw new Error('フォルダが開けません');
    return (await res.json()).map((f) => ({
      id: `${id}/${f.name}`, name: f.name, folder: f.folder, count: f.count, size: f.size, thumb: '',
      webUrl: `_local/file?root=doc&path=${encodeURIComponent(id)}&name=${encodeURIComponent(f.name)}`,
    }));
  },
  async genbaData(item) {
    return (await fetch(item.webUrl)).arrayBuffer();
  },
  async genbaImage(item) {
    return this.genbaData(item);
  },
  async shiftClients() {
    const res = await fetch('_local/shift?month=DATA');
    return res.ok ? res.json() : null;
  },
  // 月報を書く：本人の出勤簿の1か月ぶん（確認用：保存先は serve.py が _dev\保存テスト の写しに振り替える）
  async geppoMonth(month, year) {
    const res = await fetch(`_local/geppo?month=${month}&year=${year}`);
    return res.ok ? res.json() : null;
  },
  async geppoSave(month, year, day, row) {
    const res = await fetch(`_local/geppo-save?month=${month}&year=${year}&day=${day}`, { method: 'POST', body: JSON.stringify(row) });
    if (!res.ok) throw new Error(`保存 ${res.status}`);
  },
  async shucchoSave(person, name, blob) {
    const q = `root=kojin&person=${encodeURIComponent(person)}&sub=${encodeURIComponent(SHUCCHO_DIR)}`;
    const res = await fetch(`_local/save?${q}&name=${encodeURIComponent(name)}`, { method: 'POST', body: blob });
    if (!res.ok) throw new Error(`保存 ${res.status}`);
  },
  async shucchoDelete(person, file) {
    const q = `root=kojin&person=${encodeURIComponent(person)}&sub=${encodeURIComponent(SHUCCHO_DIR)}`;
    const res = await fetch(`_local/delete?${q}&name=${encodeURIComponent(file.name)}`, { method: 'POST' });
    if (!res.ok) throw new Error(`削除 ${res.status}`);
  },
  async list(person) {
    const out = [];
    for (const [si, sec] of CFG.sections.entries()) {
      const q = `person=${encodeURIComponent(person)}&sub=${encodeURIComponent(sec.folder)}`;
      const files = await (await fetch(`_local/list?${q}`)).json();
      for (const f of files) {
        out.push({
          id: `${sec.folder}/${f.name}`, name: f.name, eTag: `${f.mtime}-${f.size}`, section: si,
          data: async () => (await fetch(`_local/file?${q}&name=${encodeURIComponent(f.name)}`)).arrayBuffer(),
        });
      }
    }
    return out;
  },
  async personalFiles(person, sub) {
    const q = `root=kojin&person=${encodeURIComponent(person)}&sub=${encodeURIComponent(sub)}`;
    const files = await (await fetch(`_local/list?${q}`)).json();
    return files.length ? files.map((f) => ({ name: f.name, webUrl: `_local/file?${q}&name=${encodeURIComponent(f.name)}` })) : null;
  },
  async docs(person, sub) {
    const files = await this.personalFiles(person, sub);
    return files && files.map((f) => ({ id: f.name, name: f.name, data: async () => (await fetch(f.webUrl)).arrayBuffer() }));
  },
  async sharedFiles(folderUrl) {
    const q = `root=doc&path=${encodeURIComponent(decodeURI(folderUrl).split('Shared Documents/')[1] || '')}`;
    const files = await (await fetch(`_local/list?${q}`)).json();
    return files.length ? files.map((f) => ({ name: f.name, webUrl: `_local/file?${q}&name=${encodeURIComponent(f.name)}` })) : null;
  },
  async yukyu(person) {
    const files = await this.personalFiles(person, CFG.yukyuFolder);
    const f = files && files.find((it) => /\.json$/i.test(it.name));
    return f ? (await fetch(f.webUrl)).json() : null;
  },
  async meisai(person) {
    const q = `root=kojin&person=${encodeURIComponent(person)}&sub=${encodeURIComponent(CFG.meisaiFolder)}`;
    const files = await (await fetch(`_local/list?${q}`)).json();
    if (!files.length) return null;
    return files.map((f) => ({
      id: f.name, name: f.name,
      data: async () => (await fetch(`_local/file?${q}&name=${encodeURIComponent(f.name)}`)).arrayBuffer(),
    }));
  },
};

// ---------- PDF・画像 → 端末に保存する画像 ----------
pdfjsLib.GlobalWorkerOptions.workerSrc = 'vendor/pdf.worker.min.js';

const toBlob = (canvas) => new Promise((resolve) => canvas.toBlob(resolve, 'image/jpeg', 0.9));

function scaled(source, w, h, long) {
  const k = Math.min(1, long / Math.max(w, h));
  const c = document.createElement('canvas');
  c.width = Math.round(w * k);
  c.height = Math.round(h * k);
  const ctx = c.getContext('2d');
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, c.width, c.height);
  ctx.drawImage(source, 0, 0, c.width, c.height);
  return c;
}

async function renderFaces(buf, ext) {
  const canvases = [];
  if (ext === 'pdf') {
    const doc = await pdfjsLib.getDocument({ data: buf }).promise;
    for (let n = 1; n <= doc.numPages; n++) {
      const page = await doc.getPage(n);
      const v1 = page.getViewport({ scale: 1 });
      const viewport = page.getViewport({ scale: Math.min(6, FACE_LONG / Math.max(v1.width, v1.height)) });
      const c = document.createElement('canvas');
      c.width = Math.round(viewport.width);
      c.height = Math.round(viewport.height);
      const ctx = c.getContext('2d');
      ctx.fillStyle = '#fff';
      ctx.fillRect(0, 0, c.width, c.height);
      await page.render({ canvasContext: ctx, viewport }).promise;
      canvases.push(c);
    }
    doc.destroy();
  } else {
    const bmp = await createImageBitmap(new Blob([buf]));
    canvases.push(scaled(bmp, bmp.width, bmp.height, FACE_LONG));
  }
  const faces = [];
  for (const c of canvases) faces.push(await toBlob(c));
  const first = canvases[0];
  const thumb = await toBlob(scaled(first, first.width, first.height, THUMB_LONG));
  return { faces, thumb };
}

// ---------- 同期 ----------
function titleOf(name) {
  const base = name.replace(/\.[^.]+$/, '');
  const i = base.lastIndexOf('　');
  return i > 0 ? base.slice(0, i) : base;
}

function wanted(item) {
  const ext = item.name.split('.').pop().toLowerCase();
  if (!EXTS.includes(ext)) return false;
  const only = CFG.sections[item.section].only;
  return !only || only.some((w) => item.name.includes(w));
}

let syncing = false;
async function sync(source) {
  if (syncing) return;
  syncing = true;
  try {
    setStatus('更新を確認中…');
    const person = await source.person();
    if ((await store.get('meta', 'person')) !== person) await clearSaved();
    await store.put('meta', person, 'person');
    ui.person = person;
    applyView();

    const remote = (await source.list(person)).filter(wanted);
    const saved = new Map((await store.all('items')).map((i) => [i.id, i]));
    const todo = remote.filter((r) => !saved.has(r.id) || saved.get(r.id).eTag !== r.eTag);
    let done = 0;
    for (const r of todo) {
      setStatus(`取り込み中 ${++done}/${todo.length}`);
      const ext = r.name.split('.').pop().toLowerCase();
      const { faces, thumb } = await renderFaces(await r.data(), ext);
      await removeFaces(saved.get(r.id));
      for (const [i, blob] of faces.entries()) await store.put('faces', blob, `${r.id}#${i}`);
      await store.put('faces', thumb, `${r.id}#t`);
      await store.put('items', { id: r.id, name: r.name, title: titleOf(r.name), section: r.section, eTag: r.eTag, pages: faces.length });
      await renderList();
    }
    const alive = new Set(remote.map((r) => r.id));
    for (const old of saved.values()) {
      if (alive.has(old.id)) continue;
      await removeFaces(old);
      await store.del('items', old.id);
    }
    await store.put('meta', Date.now(), 'syncedAt');
    await renderList();
    setStatus(`最新（${new Date().toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit' })} 確認）`);
    showNotice(null);
  } finally {
    syncing = false;
  }
}

async function removeFaces(item) {
  if (!item) return;
  for (let i = 0; i < item.pages; i++) await store.del('faces', `${item.id}#${i}`);
  await store.del('faces', `${item.id}#t`);
}

// ---------- 一覧 ----------
let items = [];
let thumbUrls = [];

// ---------- 画面の切り替え（ホーム ⇔ 中の画面） ----------
// gate: ログインが済むまでホームも出さない／welcome: 資格証の画面に出す知らせ
const ui = { view: 'home', person: '', welcome: null, gate: false };
const APP_NAME = 'インテック';
const VIEWS = { shikaku: 'list', meisai: 'meisai', yukyu: 'yukyu', shuccho: 'shuccho', calendar: 'calendar', genba: 'genba', geppo: 'geppo', minna: 'minna', kougu: 'kougu' }; // 画面の名前 → 中身を入れる要素

function applyView() {
  const inner = ui.view !== 'home';
  const tile = (CFG.tiles || []).find((t) => viewOf(t) === ui.view);
  $('backBtn').hidden = !inner || ui.gate;
  $('person').textContent = inner && !ui.gate ? (tile ? tile.label : '') : (ui.person || APP_NAME);
  $('home').hidden = inner || ui.gate;
  for (const [v, id] of Object.entries(VIEWS)) $(id).hidden = ui.gate || ui.view !== v;
  const isDocs = ui.view.startsWith('docs:');
  $('docs').hidden = ui.gate || !isDocs;
  if (!isDocs) docsShown = '';
  else if (tile && docsShown !== tile.label) { // 同じ一覧は作り直さない（出している知らせが消えるため）
    docsShown = tile.label;
    renderDocs(tile.label);
  }
  shucchoApply();
  calApply();
  genbaApply();
  geppoApply();
  mnApply();
  kgApply();
  const w = !!ui.welcome && !items.length && (ui.view === 'shikaku' || ui.gate);
  $('welcome').hidden = !w;
  if (w) {
    $('welcomeTitle').textContent = ui.gate ? APP_NAME : (tile ? tile.label : APP_NAME);
    $('welcomeText').textContent = ui.welcome.text;
    $('welcomeLogin').hidden = !ui.welcome.canLogin;
  }
  const count = $('tileSub-shikaku');
  if (count) count.textContent = items.length ? `${items.length}件` : '';
  const todayText = $('tileSub-calendar');
  if (todayText) todayText.textContent = calTodayText();
  const wishes = $('tileSub-minna');
  if (wishes) wishes.textContent = mnTileText() || (CFG.tiles.find((t) => t.view === 'minna') || {}).sub || '';
  const todaySite = $('tileSub-genba');
  if (todaySite) todaySite.textContent = genbaTodayText();
  const left = $('tileSub-yukyu');
  if (left) left.textContent = yukyu ? `残り${yukyu.balance}日` : '';
}

function showView(view, push) {
  if (ui.view === view) return;
  ui.view = view;
  if (push) history.pushState({ view }, '');
  applyView();
  window.scrollTo(0, 0);
}

function renderTiles() {
  const box = $('tiles');
  box.textContent = '';
  for (const t of CFG.tiles || []) {
    if (t.trial && !TRIAL) continue; // 試作の画面は、?trial を付けて開いた端末と PC の確認用（?local）でだけ出す
    if (t.view === 'meisai' && !meisai.length) continue; // 明細が無い人には出さない
    if (t.view === 'yukyu' && !yukyu) continue; // 有給のデータが無い人には出さない
    if (t.view === 'shuccho' && !shuccho.ready) continue; // 個人フォルダ（保存先）が無い人には出さない
    if (t.view === 'geppo' && !links.geppo) continue; // 出勤簿（xlsx）が無い人には出さない
    if (t.docs && !(docs[t.label] || []).length) continue; // その書類が無い人には出さない
    if (t.sharedDoc && !sdocs[t.label]) continue; // その書類が無い（見られない）人には出さない
    if (t.view === 'genba' && !Object.keys(genbaSites()).length && !Object.keys(genba.index).length) continue; // 現場フォルダを読めない人には出さない
    const isFile = !!(t.personal || t.shared); // ファイルを開くボタン
    const link = isFile && links[t.label];
    if (isFile && !link) continue; // そのファイルが無い（見られない）人には出さない
    const appHref = isFile && officeHref(link); // スマホなら Excel などのアプリで直接開くリンク
    const el = document.createElement(t.url || appHref ? 'a' : 'button');
    el.className = 'tile';
    if (t.url) {
      el.href = t.url;
      el.target = '_blank';
      el.rel = 'noopener';
    } else if (isFile) {
      el.dataset.personal = t.label;
      if (appHref) {
        el.href = appHref;
        el.addEventListener('click', () => fallbackToBrowser(link));
      } else {
        el.addEventListener('click', () => openInBrowser(link));
      }
    } else if (t.sharedDoc) {
      el.dataset.sdoc = t.label;
      el.addEventListener('click', () => openSharedDoc(t, el.querySelector('small')));
    } else {
      el.dataset.view = viewOf(t);
      el.addEventListener('click', () => showView(viewOf(t), true));
    }
    const icon = document.createElement('span');
    icon.className = 'tile-icon';
    icon.textContent = t.icon || '';
    const label = document.createElement('span');
    label.className = 'tile-label';
    label.textContent = t.label;
    const small = document.createElement('small');
    small.textContent = t.sub || (t.docs ? `${docs[t.label].length}件` : '');
    if (t.view) small.id = `tileSub-${t.view}`;
    el.append(icon, label, small);
    box.append(el);
  }
}

async function renderList() {
  items = (await store.all('items')).sort((a, b) => a.section - b.section || a.title.localeCompare(b.title, 'ja'));
  thumbUrls.forEach((u) => URL.revokeObjectURL(u));
  thumbUrls = [];
  const list = $('list');
  list.textContent = '';
  for (const [si, sec] of CFG.sections.entries()) {
    const group = items.filter((i) => i.section === si);
    if (!group.length) continue;
    const h = document.createElement('h2');
    h.className = 'section-title';
    h.innerHTML = `${sec.label}<small>${group.length}件</small>`;
    const grid = document.createElement('div');
    grid.className = 'grid';
    for (const item of group) {
      const blob = await store.get('faces', `${item.id}#t`);
      const url = blob ? URL.createObjectURL(blob) : '';
      thumbUrls.push(url);
      const card = document.createElement('button');
      card.className = 'card';
      const thumb = document.createElement('div');
      thumb.className = 'thumb';
      const img = document.createElement('img');
      img.src = url;
      img.alt = '';
      thumb.append(img);
      const title = document.createElement('div');
      title.className = 'card-title';
      title.textContent = item.title;
      if (item.pages > 1) {
        const s = document.createElement('small');
        s.textContent = item.pages === 2 ? '表・裏' : `${item.pages}ページ`;
        title.append(s);
      }
      card.append(thumb, title);
      card.addEventListener('click', () => openViewer(item));
      grid.append(card);
    }
    list.append(h, grid);
  }
  applyView();
  return items.length;
}

// ---------- 鍵：スマホ本体の指紋・顔・暗証番号で確かめてから開く ----------
// config.js の tiles で lock: true を付けたボタンの書類（給料明細・健康診断）は、中身を開く前に本人確認をする。
// スマホに「この端末だけの合い鍵」（パスキー）を1つ作っておき、開くたびに端末の指紋・顔・暗証番号でそれを使えるか確かめる。
// 一度通ったら LOCK_MINUTES 分はそのまま開ける。アプリの画面にかける鍵で、端末のロックを通せる人は開けられる。
const LOCK_KEY = 'lockCred';
const LOCK_MINUTES = 3;
let lockOkAt = 0;
let lockBusy = false;
let lockMiss = 0;

const lockRandom = (n) => crypto.getRandomValues(new Uint8Array(n));
const lockToText = (buf) => btoa(String.fromCharCode(...new Uint8Array(buf)));
const lockToBytes = (text) => Uint8Array.from(atob(text), (c) => c.charCodeAt(0));
const tileLocked = (view) => !!((CFG.tiles || []).find((t) => viewOf(t) === view) || {}).lock;

async function lockAvailable() {
  try {
    return !!window.PublicKeyCredential && await PublicKeyCredential.isUserVerifyingPlatformAuthenticatorAvailable();
  } catch { return false; }
}

async function lockCreate() {
  const who = (graph.account && graph.account.username) || ui.person || 'user';
  const cred = await navigator.credentials.create({
    publicKey: {
      rp: { name: APP_NAME },
      user: { id: lockRandom(16), name: who, displayName: `${APP_NAME}（書類を開く時の確認）` },
      challenge: lockRandom(32),
      pubKeyCredParams: [{ type: 'public-key', alg: -7 }, { type: 'public-key', alg: -257 }],
      authenticatorSelection: { authenticatorAttachment: 'platform', userVerification: 'required', residentKey: 'discouraged' },
      timeout: 60000,
    },
  });
  localStorage.setItem(LOCK_KEY, lockToText(cred.rawId));
}

// needed が true の時だけ確かめる。通れば true。state は結果を出す場所
async function unlock(needed, state) {
  if (!needed || Date.now() - lockOkAt < LOCK_MINUTES * 60000) return true;
  if (lockBusy) return false;
  if (!(await lockAvailable())) return true; // 指紋・顔・暗証番号が設定されていない端末では確かめようがない
  lockBusy = true;
  try {
    const saved = localStorage.getItem(LOCK_KEY);
    if (!saved || lockMiss >= 2) await lockCreate(); // 初回と、合い鍵が端末から消えていた時は作り直す（作る時も本人確認が要る）
    else {
      await navigator.credentials.get({
        publicKey: {
          challenge: lockRandom(32),
          allowCredentials: [{ type: 'public-key', id: lockToBytes(saved), transports: ['internal'] }],
          userVerification: 'required',
          timeout: 60000,
        },
      });
    }
    lockOkAt = Date.now();
    lockMiss = 0;
    return true;
  } catch (e) {
    console.warn('lock', e && e.name);
    if (e && e.name !== 'NotAllowedError' && !localStorage.getItem(LOCK_KEY)) return true; // この端末では合い鍵を作れない
    lockMiss++;
    if (state) state.textContent = '本人の確認ができませんでした';
    return false;
  } finally {
    lockBusy = false;
  }
}

// ---------- 給料明細 ----------
// 端末には一覧（ファイル名）だけ覚える。中身は開くたびに取りに行き、保存しない
let meisai = [];

function meisaiInfo(name) {
  const base = name.replace(/\.[^.]+$/, '').normalize('NFKC').replace(/\s/g, '');
  const y = base.match(/R(\d+)年/);
  const m = base.match(/年(\d+)月/);
  const season = (base.match(/[春夏秋冬]/) || [])[0];
  const bonus = base.includes('賞与');
  if (!y || (!m && !season)) return { year: 0, key: 0, title: name.replace(/\.[^.]+$/, ''), kind: '' };
  const month = m ? +m[1] : { 春: 6, 夏: 8, 秋: 10, 冬: 12 }[season];
  return {
    year: +y[1],
    key: +y[1] * 100 + month + (bonus ? 0.5 : 0),
    title: bonus ? (season ? `${season}の賞与` : `${month}月の賞与`) : `${month}月分`,
    kind: bonus ? '賞与' : '給料',
  };
}

function setMeisai(files) {
  meisai = files.filter((f) => /\.pdf$/i.test(f.name))
    .map((f) => ({ ...f, ...meisaiInfo(f.name) }))
    .sort((a, b) => b.key - a.key || a.name.localeCompare(b.name, 'ja'));
  renderTiles();
  renderMeisai();
  applyView();
}

async function syncMeisai(source) {
  const files = (await source.meisai(await source.person())) || [];
  setMeisai(files);
  await store.put('meta', meisai.map(({ id, name }) => ({ id, name })), 'meisai');
}

function renderMeisai() {
  const box = $('meisai');
  box.textContent = '';
  let year = null;
  let rows = null;
  for (const f of meisai) {
    if (f.year !== year) {
      year = f.year;
      const h = document.createElement('h2');
      h.className = 'section-title';
      h.textContent = year ? `令和${year}年（${2018 + year}年）` : 'その他';
      rows = document.createElement('div');
      rows.className = 'rows';
      box.append(h, rows);
    }
    const row = document.createElement('button');
    row.className = 'row';
    const title = document.createElement('span');
    title.className = 'row-title';
    title.textContent = f.title;
    const kind = document.createElement('span');
    kind.className = 'row-kind' + (f.kind === '賞与' ? ' bonus' : '');
    kind.textContent = f.kind;
    const state = document.createElement('span');
    state.className = 'row-state';
    row.append(title, kind, state);
    row.addEventListener('click', () => openMeisai(f, state));
    rows.append(row);
  }
}

let meisaiBusy = false;
async function openMeisai(f, state) {
  if (meisaiBusy) return;
  if (!f.data || !navigator.onLine) {
    state.textContent = '電波のあるところで開けます';
    return;
  }
  if (!(await unlock(tileLocked('meisai'), state))) return;
  meisaiBusy = true;
  state.textContent = '読み込み中…';
  try {
    const { faces } = await renderFaces(await f.data(), 'pdf');
    state.textContent = '';
    await openViewer({ title: `${f.year ? `R${f.year}年` : ''}${f.title}`, pages: faces.length, blobs: faces, locked: tileLocked('meisai') });
  } catch (e) {
    console.error(e);
    state.textContent = e instanceof NeedLogin ? 'ログインし直してください' : '開けませんでした';
  } finally {
    meisaiBusy = false;
  }
}

// ---------- 個人フォルダの書類を一覧で出すボタン（健康診断など） ----------
// config.js の tiles で docs: { folder } を持つボタン。給料明細と同じで、端末には一覧（ファイル名）だけ覚え、中身は保存しない
let docs = {};
let docsShown = '';

const viewOf = (t) => t.view || (t.docs ? `docs:${t.label}` : undefined);

async function syncDocs(source) {
  const person = await source.person();
  const next = {};
  for (const t of CFG.tiles || []) {
    if (!t.docs) continue;
    const files = (await source.docs(person, t.docs.folder)) || [];
    next[t.label] = files
      .filter((f) => EXTS.includes(f.name.split('.').pop().toLowerCase()))
      .sort((a, b) => b.name.localeCompare(a.name, 'ja')); // 名前の大きい方（新しい年度）が上
  }
  docs = next;
  docsShown = '';
  const names = {};
  for (const [label, files] of Object.entries(docs)) names[label] = files.map(({ id, name }) => ({ id, name }));
  await store.put('meta', names, 'docs');
  renderTiles();
  applyView();
}

function renderDocs(label) {
  const box = $('docs');
  box.textContent = '';
  const rows = document.createElement('div');
  rows.className = 'rows docs-rows';
  for (const f of docs[label] || []) {
    const row = document.createElement('button');
    row.className = 'row';
    const title = document.createElement('span');
    title.className = 'row-title';
    title.textContent = titleOf(f.name);
    const state = document.createElement('span');
    state.className = 'row-state';
    row.append(title, state);
    row.addEventListener('click', () => openDoc(f, state));
    rows.append(row);
  }
  box.append(rows);
}

let docBusy = false;
async function openDoc(f, state) {
  if (docBusy) return;
  if (!f.data || !navigator.onLine) {
    state.textContent = '電波のあるところで開けます';
    return;
  }
  const locked = tileLocked(ui.view);
  if (!(await unlock(locked, state))) return;
  docBusy = true;
  state.textContent = '読み込み中…';
  try {
    const { faces } = await renderFaces(await f.data(), f.name.split('.').pop().toLowerCase());
    state.textContent = '';
    await openViewer({ title: titleOf(f.name), pages: faces.length, blobs: faces, locked });
  } catch (e) {
    console.error(e);
    state.textContent = e instanceof NeedLogin ? 'ログインし直してください' : '開けませんでした';
  } finally {
    docBusy = false;
  }
}

// ---------- 有給 ----------
// 月報集計ソフトが個人フォルダに書き出す1人ぶんのデータ（json）を読んで出す。計算はしない
let yukyu = null;

function setYukyu(data) {
  yukyu = data && typeof data.balance === 'number' ? data : null;
  renderTiles();
  renderYukyu();
  applyView();
}

async function syncYukyu(source) {
  setYukyu(await source.yukyu(await source.person()));
  await store.put('meta', yukyu, 'yukyu');
}

function ymd(iso, withYear) {
  const [y, m, d] = iso.split('-').map(Number);
  return withYear ? `${y}/${m}/${d}` : `${m}/${d}`;
}

function renderYukyu() {
  const box = $('yukyu');
  box.textContent = '';
  if (!yukyu) return;
  const y = yukyu;
  const el = (tag, cls, text) => {
    const e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text !== undefined) e.textContent = text;
    return e;
  };
  const big = el('section', 'yk-big');
  big.append(el('div', 'yk-label', '残り'), el('div', 'yk-num', String(y.balance)), el('div', 'yk-unit', '日'));
  box.append(big, el('p', 'yk-asof', `${ymd(y.asof)} 時点（月報より）`));

  const rows = el('div', 'yk-rows');
  const add = (label, value, cls) => {
    const r = el('div', 'yk-row');
    r.append(el('span', 'yk-key', label), el('span', `yk-val ${cls || ''}`, value));
    rows.append(r);
  };
  if (!y.obligated) add('年5日の取得', `対象外（${ymd(y.next_grant)} の付与から対象）`);
  else if (y.need) add('年5日の取得', `あと${y.need}日（${ymd(y.deadline)} まで）`, 'warn');
  else add('年5日の取得', '達成');
  if (y.expiring > 0) add('消える分', `${y.expiring}日（${ymd(y.deadline)} までに使わないと消えます）`, 'warn');
  else add('消える分', 'なし');
  const carry = y.carry < 0 ? `調整 −${-y.carry}日` : `繰越 ${y.carry}日`;
  add('内訳', `付与 ${y.grant}日 ＋ ${carry} − 取得 ${y.taken}日`);
  add('付与日', `${ymd(y.grant_date, true)}（次は ${ymd(y.next_grant, true)}）`);
  if (y.planned.length) add('これからの予定', y.planned.map((d) => ymd(d)).join('、'));
  add('取った日', y.dates.length ? y.dates.map((d) => ymd(d)).join('、') : 'まだありません');
  box.append(rows, el('p', 'yk-note', '数字は月報（出勤簿）から自動で出しています。違っていたら、シフト表と月報を確認して事務に知らせてください。'));
}

// ---------- 個人フォルダのファイルを開くボタン（月報など） ----------
// config.js の tiles で personal: { folder, match } を持つボタン。その人のフォルダに当てはまるファイルがある時だけ出る
let links = {};

function pickFiles(files, rule) {
  const words = [].concat(rule.match);
  return files
    .filter((f) => words.some((w) => f.name.includes(w)) && !/backup|\.bak$/i.test(f.name) && !f.name.startsWith('~$'))
    .sort((a, b) => b.name.localeCompare(a.name, 'ja')); // 名前の大きい方（26-27 > 25-26）＝新しい年度
}
const pickFile = (files, rule) => pickFiles(files, rule)[0];

// スマホでは Excel などのアプリで直接開く（ブラウザ経由だと「アプリで開き直す」の一手間が入るため）。
// アプリが入っていなくて何も起きなかった時と、PC では、ブラウザで開く
const OFFICE_APPS = { xlsx: 'ms-excel', xlsm: 'ms-excel', xls: 'ms-excel', docx: 'ms-word', doc: 'ms-word', pptx: 'ms-powerpoint' };

function officeHref(link) {
  if (!link || typeof link === 'string') return null; // 文字だけなのは前の版が覚えた形
  const scheme = OFFICE_APPS[(link.direct || '').split('.').pop().toLowerCase()];
  const how = link.mode === 'view' ? 'ofv' : 'ofe'; // ofv＝見るだけ、ofe＝入力できる形
  const url = link.direct.replace(/'/g, '%27');
  return scheme && /Android|iPhone|iPad/.test(navigator.userAgent) ? `${scheme}:${how}|u|${url}` : null;
}

function openInBrowser(link) {
  window.open(typeof link === 'string' ? link : link.web, '_blank', 'noopener');
}

// アプリ向けのリンクを押した後、2秒たっても画面がそのまま（＝アプリが開かなかった）ならブラウザで開く
function fallbackToBrowser(link) {
  const timer = setTimeout(() => {
    if (document.visibilityState === 'visible') openInBrowser(link);
  }, 2000);
  document.addEventListener('visibilitychange', () => clearTimeout(timer), { once: true });
}

async function syncLinks(source) {
  const person = await source.person();
  const next = {};
  for (const t of CFG.tiles || []) {
    const rule = t.personal || t.shared;
    if (!rule) continue;
    const files = t.personal ? await source.personalFiles(person, rule.folder) : await source.sharedFiles(rule.folder);
    const f = files && pickFile(files, rule);
    if (f) next[t.label] = { web: f.webUrl, direct: f.directUrl || '', mode: rule.mode || '' };
  }
  // 「月報を書く」を出すかどうか（出勤簿の xlsx がある人だけ）
  const books = await source.personalFiles(person, '月報');
  if (books && pickFile(books.filter((x) => /\.xlsx$/i.test(x.name)), { match: ['出勤簿'] })) next.geppo = true;
  links = next;
  await store.put('meta', links, 'links');
  renderTiles();
  applyView();
}

// ---------- みんなで使う書類をアプリの中で開くボタン（会社カレンダーなど） ----------
// config.js の tiles で sharedDoc: { folder, match } を持つボタン。当てはまる PDF・画像のうち名前がいちばん大きいもの（新しい年度）を、
// 押した時に取りに行ってアプリの中で開く。端末には保存しない
let sdocs = {};

function pickSharedDoc(files, rule) {
  return files && pickFile(files.filter((f) => EXTS.includes(f.name.split('.').pop().toLowerCase())), rule);
}

async function syncSharedDocs(source) {
  const next = {};
  for (const t of CFG.tiles || []) {
    if (!t.sharedDoc) continue;
    const f = pickSharedDoc(await source.sharedFiles(t.sharedDoc.folder), t.sharedDoc);
    if (f) next[t.label] = { name: f.name };
  }
  sdocs = next;
  await store.put('meta', sdocs, 'sdocs');
  renderTiles();
  applyView();
}

let sdocBusy = false;
async function openSharedDoc(t, small) {
  if (sdocBusy) return;
  if (!navigator.onLine) {
    small.textContent = '電波のあるところで開けます';
    return;
  }
  sdocBusy = true;
  small.textContent = '読み込み中…';
  try {
    const f = pickSharedDoc(await (LOCAL ? local : graph).sharedFiles(t.sharedDoc.folder), t.sharedDoc);
    if (!f) throw new Error('ファイルが見つかりません');
    const buf = await (await fetch(f['@microsoft.graph.downloadUrl'] || f.webUrl)).arrayBuffer();
    const { faces } = await renderFaces(buf, f.name.split('.').pop().toLowerCase());
    small.textContent = t.sub || '';
    await openViewer({ title: t.label, pages: faces.length, blobs: faces });
  } catch (e) {
    console.error(e);
    small.textContent = e instanceof NeedLogin ? 'ログインし直してください' : '開けませんでした';
  } finally {
    sdocBusy = false;
  }
}

// ---------- 確認用：ほかの人の画面を見る ----------
// 個人フォルダが2つ以上見える人（所有者など）にだけメニューに出る。
// 読めるのはログインした人が SharePoint で見られる範囲だけなので、権限のない人が使っても他人の明細は出ない。
// 選んだ名前はアプリを閉じるまで覚える（sessionStorage）。
const PREVIEW_KEY = 'previewAs';

function setPreview(name) {
  if (name) sessionStorage.setItem(PREVIEW_KEY, name);
  else sessionStorage.removeItem(PREVIEW_KEY);
  location.reload();
}

function updatePreview() {
  const as = sessionStorage.getItem(PREVIEW_KEY);
  $('previewBtn').hidden = (graph.people || []).length < 2;
  $('trialBtn').hidden = LOCAL || !(CFG.tiles || []).some((t) => t.trial) || ((graph.people || []).length < 2 && !TRIAL);
  $('trialBtn').textContent = TRIAL ? '試作の画面を隠す' : '試作の画面を出す';
  const bar = $('previewBar');
  bar.hidden = !as;
  bar.textContent = '';
  if (!as) return;
  bar.textContent = `${as} さんの画面を表示中（確認用）`;
  const b = document.createElement('button');
  b.textContent = '自分の画面に戻す';
  b.addEventListener('click', () => setPreview(null));
  bar.append(document.createElement('br'), b);
}

function showPeople() {
  const box = $('people');
  box.textContent = '';
  for (const name of graph.people || []) {
    const b = document.createElement('button');
    b.textContent = name;
    b.addEventListener('click', () => setPreview(name));
    box.append(b);
  }
  $('menu').hidden = true;
  box.hidden = false;
}

function setStatus(text) { $('status').textContent = text; }

function showNotice(text, buttonLabel, onClick) {
  const n = $('notice');
  n.hidden = !text;
  n.textContent = text || '';
  if (text && buttonLabel) {
    const b = document.createElement('button');
    b.textContent = buttonLabel;
    b.addEventListener('click', onClick);
    n.append(document.createElement('br'), b);
  }
}

// gate=true はログイン待ち（ホームごと隠す）。それ以外は資格証の画面の中にだけ出す
function showWelcome(text, canLogin, gate) {
  if (items.length) { // 保存済みがあるときは一覧を隠さず、上に知らせだけ出す
    showNotice(text, canLogin ? 'ログイン' : null, () => graph.login());
    return;
  }
  ui.welcome = { text, canLogin };
  ui.gate = !!gate;
  applyView();
}

// ---------- 全画面表示（ピンチ拡大・めくり） ----------
const view = { item: null, page: 0, url: null, scale: 1, tx: 0, ty: 0 };
const pointers = new Map();
let gesture = null;
let lastTap = 0;

// item は { title, pages } と、中身の出どころ（どれか1つ）
//   blobs: [画像…]            … もう手元にある（給料明細など）
//   load: (ページ) => 画像     … 開く時に取りに行く（現場フォルダの図面・写真）。close: 閉じる時の後始末、titleOf: ページごとの題名、start: 最初のページ
//   どちらも無ければ、端末に保存した資格証（id で引く）
async function openViewer(item) {
  view.item = item;
  $('viewerTitle').textContent = item.title;
  $('viewer').hidden = false;
  history.pushState({ viewer: true }, '');
  try {
    await showFace(item.start || 0, true);
  } catch (e) {
    closeViewer();
    throw e;
  }
}

function closeViewer(fromPop) {
  if ($('viewer').hidden) return;
  $('viewer').hidden = true;
  if (view.item && view.item.close) view.item.close();
  if (view.url) URL.revokeObjectURL(view.url);
  view.url = null;
  $('face').removeAttribute('src');
  if (!fromPop) history.back();
}

let faceTurn = 0;
async function showFace(page, first) {
  const item = view.item;
  const turn = ++faceTurn;
  view.page = (page + item.pages) % item.pages;
  const nav = $('faceNav');
  nav.textContent = '';
  if (item.pages > 8) { // ページの多い図面・写真は、前・次で送る
    const step = (label, to) => {
      const b = document.createElement('button');
      b.textContent = label;
      b.addEventListener('click', () => showFace(to));
      return b;
    };
    const now = document.createElement('span');
    now.className = 'face-count';
    now.textContent = `${view.page + 1} / ${item.pages}`;
    nav.append(step('‹ 前', view.page - 1), now, step('次 ›', view.page + 1));
  } else if (item.pages > 1) {
    for (let i = 0; i < item.pages; i++) {
      const b = document.createElement('button');
      b.textContent = item.pages === 2 && !item.blobs && !item.load ? ['表', '裏'][i] : `${i + 1}`;
      b.setAttribute('aria-current', String(i === view.page));
      b.addEventListener('click', () => showFace(i));
      nav.append(b);
    }
  }
  if (item.titleOf) $('viewerTitle').textContent = item.titleOf(view.page);
  let blob;
  try {
    blob = item.load ? await item.load(view.page)
      : item.blobs ? item.blobs[view.page] : await store.get('faces', `${item.id}#${view.page}`);
  } catch (e) {
    if (first) throw e;
    console.error(e);
    return;
  }
  if (turn !== faceTurn || view.item !== item || $('viewer').hidden) return; // 取りに行っている間に、別のページへ送った・閉じた
  if (view.url) URL.revokeObjectURL(view.url);
  view.url = URL.createObjectURL(blob);
  $('face').src = view.url;
  setTransform(1, 0, 0);
}

function setTransform(scale, tx, ty) {
  const stage = $('stage').getBoundingClientRect();
  const img = $('face');
  const maxX = Math.max(0, (img.offsetWidth * scale - stage.width) / 2);
  const maxY = Math.max(0, (img.offsetHeight * scale - stage.height) / 2);
  view.scale = scale;
  view.tx = Math.max(-maxX, Math.min(maxX, tx));
  view.ty = Math.max(-maxY, Math.min(maxY, ty));
  img.style.transform = `translate(${view.tx}px, ${view.ty}px) scale(${scale})`;
}

// 画面上の点 p を中心に倍率を変える（p は stage 中心からの座標）
function zoomAt(px, py, scale) {
  scale = Math.max(1, Math.min(8, scale));
  const qx = (px - view.tx) / view.scale;
  const qy = (py - view.ty) / view.scale;
  setTransform(scale, px - qx * scale, py - qy * scale);
}

function stagePoint(e) {
  const r = $('stage').getBoundingClientRect();
  return { x: e.clientX - r.left - r.width / 2, y: e.clientY - r.top - r.height / 2 };
}

function initViewer() {
  const stage = $('stage');
  stage.addEventListener('pointerdown', (e) => {
    stage.setPointerCapture(e.pointerId);
    pointers.set(e.pointerId, stagePoint(e));
    const pts = [...pointers.values()];
    if (pts.length === 1) {
      gesture = { type: 'one', start: pts[0], tx: view.tx, ty: view.ty, moved: false, time: Date.now() };
    } else if (pts.length === 2) {
      gesture = { type: 'pinch', dist: Math.hypot(pts[0].x - pts[1].x, pts[0].y - pts[1].y), scale: view.scale };
    }
  });
  stage.addEventListener('pointermove', (e) => {
    if (!pointers.has(e.pointerId) || !gesture) return;
    pointers.set(e.pointerId, stagePoint(e));
    const pts = [...pointers.values()];
    if (gesture.type === 'pinch' && pts.length >= 2) {
      const dist = Math.hypot(pts[0].x - pts[1].x, pts[0].y - pts[1].y);
      zoomAt((pts[0].x + pts[1].x) / 2, (pts[0].y + pts[1].y) / 2, gesture.scale * dist / gesture.dist);
    } else if (gesture.type === 'one') {
      const dx = pts[0].x - gesture.start.x;
      const dy = pts[0].y - gesture.start.y;
      if (Math.hypot(dx, dy) > 8) gesture.moved = true;
      if (view.scale > 1) setTransform(view.scale, gesture.tx + dx, gesture.ty + dy);
      gesture.dx = dx;
      gesture.dy = dy;
    }
  });
  const end = (e) => {
    if (!pointers.has(e.pointerId)) return;
    const p = pointers.get(e.pointerId);
    pointers.delete(e.pointerId);
    const g = gesture;
    if (pointers.size > 0) { gesture = null; return; }
    gesture = null;
    if (!g || g.type !== 'one') return;
    if (!g.moved) {
      const now = Date.now();
      if (now - lastTap < 320) { zoomAt(p.x, p.y, view.scale > 1 ? 1 : 3); lastTap = 0; } else lastTap = now;
      return;
    }
    if (view.scale > 1) return;
    const dx = g.dx || 0;
    const dy = g.dy || 0;
    if (Math.abs(dx) > 60 && Math.abs(dx) > Math.abs(dy) * 1.5 && view.item.pages > 1) showFace(view.page + (dx < 0 ? 1 : -1));
    else if (dy > 110 && Math.abs(dy) > Math.abs(dx) * 1.5) closeViewer();
  };
  stage.addEventListener('pointerup', end);
  stage.addEventListener('pointercancel', end);
  stage.addEventListener('wheel', (e) => {
    e.preventDefault();
    const p = stagePoint(e);
    zoomAt(p.x, p.y, view.scale * (e.deltaY < 0 ? 1.2 : 1 / 1.2));
  }, { passive: false });
  $('viewerClose').addEventListener('click', () => closeViewer());
  // 鍵のかかった書類を開いたままアプリを離れたら、閉じておく（戻ってきた人にそのまま見えないように）
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'hidden' && view.item && view.item.locked) closeViewer();
  });
  window.addEventListener('popstate', () => closeViewer(true));
  window.addEventListener('keydown', (e) => {
    if ($('viewer').hidden) return;
    if (e.key === 'Escape') closeViewer();
    if (e.key === 'ArrowRight') showFace(view.page + 1);
    if (e.key === 'ArrowLeft') showFace(view.page - 1);
  });
  window.addEventListener('resize', () => { if (!$('viewer').hidden) setTransform(1, 0, 0); });
}

// ---------- 起動 ----------
let refreshing = false;
let refreshedAt = 0;
const REFRESH_MINUTES = 10; // 裏から戻ってきた時、これより古ければ読み直す

async function refresh() {
  if (refreshing) return;
  refreshing = true;
  try {
    await refreshAll();
    refreshedAt = Date.now();
  } finally {
    refreshing = false;
  }
}

// 資格証（端末に保存する）
async function refreshCards() {
  const hasSaved = items.length > 0;
  try {
    await sync(LOCAL ? local : graph);
    if (!items.length) showWelcome('表示できる資格証がまだありません。', false);
  } catch (e) {
    if (e instanceof NeedLogin) {
      setStatus(hasSaved ? '保存済みを表示中' : '');
      if (hasSaved) showNotice('ログインが切れています。保存済みの資格証はこのまま見られます。', 'ログインして更新', () => graph.login());
      else showWelcome('会社のアカウントでログインしてください。', true, true);
    } else if (e instanceof NoFolder) {
      setStatus('');
      showWelcome(`「${e.message}」のフォルダが資格証の置き場に見つかりません。\n事務に知らせてください。`, false);
    } else {
      console.error(e);
      setStatus(hasSaved ? '更新できませんでした（保存済みを表示）' : '読み込めませんでした');
      if (!hasSaved) showWelcome(`読み込めませんでした。\n${e.message}`, false);
    }
  }
}

async function refreshAll() {
  const hasSaved = items.length > 0;
  const source = LOCAL ? local : graph;
  ui.welcome = null;
  ui.gate = false;
  applyView();
  if (!navigator.onLine) {
    setStatus(hasSaved ? 'オフライン（保存済みを表示）' : 'オフライン');
    if (!hasSaved) showWelcome('電波のあるところで一度開くと、資格証が保存されます。', false);
    return;
  }
  // 人が変わっていたら、前の人の保存分を先に消す（この後は並べて読むので、途中で消さないように）
  let loggedIn = true;
  try {
    const person = await source.person();
    if ((await store.get('meta', 'person')) !== person) await clearSaved();
    await store.put('meta', person, 'person');
  } catch (e) {
    loggedIn = false;
  }
  // 資格証とは別に、ほかのボタンの分も確かめる（資格証のフォルダが無い人にも出す）。互いに待たず、並べて読む
  const step = (label, fn) => fn(source).then(() => noteError(label), (e) => {
    if (e instanceof NeedLogin) return;
    console.error(e);
    noteError(label, e);
  });
  const rest = loggedIn ? [
    // 「ほかの人の画面を見る」は、個人フォルダの並びが分かった時点で出す（後ろの読み込みを待たない）
    step('給料明細', syncMeisai).then(updatePreview),
    step('有給', syncYukyu),
    step('書類', syncDocs),
    step('月報・シフト', syncLinks),
    step('会社カレンダー', syncSharedDocs),
    step('出張精算', syncShuccho),
    step('現場フォルダ', syncGenba),
    step('自分の予定', syncCalendar),
  ] : [];
  await Promise.all([refreshCards(), ...rest]);
  updatePreview();
}

// ---------- ホーム画面への入れ方の案内 ----------
// 入れ方はブラウザごとに違い、LINE の中のブラウザでは入れられない。開いている場所に合わせて案内を出す
const INSTALL_SKIP_KEY = 'installGuideSkip';

function installEnv() {
  const ua = navigator.userAgent;
  if (matchMedia('(display-mode: standalone)').matches || navigator.standalone) return 'installed';
  const ios = /iPhone|iPad|iPod/.test(ua) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  if (/\bLine\//.test(ua)) return 'line';
  if (ios) return /CriOS|FxiOS|EdgiOS/.test(ua) ? 'ios-other' : 'ios-safari';
  if (/Android/.test(ua)) {
    if (/EdgA\//.test(ua)) return 'android-edge';
    if (/SamsungBrowser|Firefox|OPR\//.test(ua)) return 'android-other';
    return 'android-chrome';
  }
  return 'pc';
}

function showInstallBar(text, buttonLabel, onClick) {
  const bar = $('installBar');
  bar.textContent = text;
  bar.append(document.createElement('br'));
  if (buttonLabel) {
    const b = document.createElement('button');
    b.textContent = buttonLabel;
    b.addEventListener('click', onClick);
    bar.append(b);
  }
  const later = document.createElement('button');
  later.className = 'ghost';
  later.textContent = 'あとで';
  later.addEventListener('click', () => {
    sessionStorage.setItem(INSTALL_SKIP_KEY, '1');
    bar.hidden = true;
  });
  bar.append(later);
  bar.hidden = false;
}

async function initInstallGuide() {
  const env = installEnv();
  if (env === 'installed' || sessionStorage.getItem(INSTALL_SKIP_KEY)) return;
  const here = location.origin + location.pathname;
  const openChrome = () => {
    location.href = `intent://${location.host}${location.pathname}#Intent;scheme=https;package=com.android.chrome;end`;
  };
  const lead = 'ホーム画面に入れると、アプリのように使えます。\n';

  // Chrome 系：ブラウザが「入れられる」と知らせてきたら、ボタン1つで入れられるようにする
  let asked = false;
  window.addEventListener('beforeinstallprompt', (e) => {
    if (env === 'line') return; // LINE の中では入れられないので、開き直す案内のままにする
    e.preventDefault();
    asked = true;
    if (sessionStorage.getItem(INSTALL_SKIP_KEY)) return;
    const pc = env === 'pc';
    showInstallBar(pc ? 'アプリとして入れると、すぐ開けます。' : lead, pc ? 'このパソコンに入れる' : 'ホーム画面に入れる', async () => {
      e.prompt();
      await e.userChoice.catch(() => {});
      $('installBar').hidden = true;
    });
  });
  window.addEventListener('appinstalled', () => { $('installBar').hidden = true; });

  if (env === 'line') {
    if (PARAMS.has('openExternalBrowser')) { // 開き直しても LINE の中のままだった時
      showInstallBar('LINE の中で開いています。このままではホーム画面に入れられません。\n右上のメニューから「ブラウザで開く」を選んでください。');
    } else {
      showInstallBar('LINE の中で開いています。このままではホーム画面に入れられません。', 'ブラウザで開き直す',
        () => { location.href = `${here}?openExternalBrowser=1`; });
    }
  } else if (env === 'ios-safari') {
    showInstallBar(`${lead}下の共有ボタン（□に↑）→「ホーム画面に追加」`);
  } else if (env === 'ios-other') {
    showInstallBar(`${lead}共有ボタン →「ホーム画面に追加」\n見当たらない時は Safari で開いてください。`);
  } else if (env === 'android-edge') {
    showInstallBar(`${lead}Edge では、メニュー（≡）→「スマートフォンに追加」\nChrome で開くと、ボタン1つで入れられます。`, 'Chrome で開く', openChrome);
  } else if (env === 'android-other') {
    showInstallBar(`${lead}メニュー →「ホーム画面に追加」\nChrome で開くと、ボタン1つで入れられます。`, 'Chrome で開く', openChrome);
  } else if (env === 'android-chrome') {
    // もう入れてある端末には出さない（Chrome が教えてくれる時だけ分かる）
    const apps = navigator.getInstalledRelatedApps ? await navigator.getInstalledRelatedApps().catch(() => []) : [];
    if (apps.length) return;
    setTimeout(() => { // 知らせが来ない時は、手で入れる道順を出す
      if (!asked && !sessionStorage.getItem(INSTALL_SKIP_KEY)) showInstallBar(`${lead}右上の ︙ →「ホーム画面に追加」→「インストール」`);
    }, 3000);
  }
  // PC は知らせが来た時だけ出す
}

async function main() {
  initViewer();
  initInstallGuide();
  $('menuBtn').addEventListener('click', () => { $('menu').hidden = !$('menu').hidden; });
  document.addEventListener('click', (e) => {
    if (!e.target.closest('#menu') && e.target.id !== 'menuBtn') $('menu').hidden = true;
    if (!e.target.closest('#people') && e.target.id !== 'previewBtn') $('people').hidden = true;
  });
  $('reloadBtn').addEventListener('click', () => { $('menu').hidden = true; refresh(); });
  $('welcomeLogin').addEventListener('click', () => graph.login());
  $('previewBtn').addEventListener('click', showPeople);
  $('trialBtn').addEventListener('click', () => {
    TRIAL = !TRIAL;
    localStorage.setItem('trial', TRIAL ? '1' : '');
    $('menu').hidden = true;
    updatePreview();
    renderTiles();
    applyView();
  });
  if ('caches' in window) { // メニューのいちばん下に版を出す（届いているかを聞く時用）
    caches.keys().then((keys) => {
      $('verText').textContent = `版：${keys.map((k) => k.replace('shikaku-shell-', '')).join(', ') || '−'}`;
    }).catch(() => {});
  }
  if (PARAMS.get('as')) { // PC 用：アドレスに ?as=氏名 を付けても同じ
    sessionStorage.setItem(PREVIEW_KEY, PARAMS.get('as').replace(/[\s　]/g, ''));
    history.replaceState(history.state, '', location.pathname);
  }
  updatePreview();
  $('loginBtn').addEventListener('click', () => graph.login());
  $('logoutBtn').addEventListener('click', async () => {
    if (!confirm('ログアウトして、この端末に保存した資格証を消します。よろしいですか？')) return;
    await graph.logout();
    await clearSaved();
    [SHUCCHO_DRAFT, SHUCCHO_HISTORY, SHUCCHO_HIDE, LOCK_KEY].forEach((k) => localStorage.removeItem(k));
    sessionStorage.removeItem(PREVIEW_KEY);
    location.reload();
  });

  $('backBtn').addEventListener('click', () => history.back());
  window.addEventListener('popstate', () => {
    ui.view = (history.state && history.state.view) || 'home';
    applyView();
  });
  ui.view = (history.state && history.state.view) || 'home';
  renderTiles();

  ui.person = (await store.get('meta', 'person')) || '';
  links = (await store.get('meta', 'links')) || {};
  docs = (await store.get('meta', 'docs')) || {};
  sdocs = (await store.get('meta', 'sdocs')) || {};
  yukyu = (await store.get('meta', 'yukyu')) || null;
  shucchoRestore(await store.get('meta', 'shuccho'), await store.get('meta', 'shucchoShift'));
  calRestore(await store.get('meta', 'calendar'));
  genbaRestore(await store.get('meta', 'genba'), await store.get('meta', 'genbaIndex'));
  setMeisai((await store.get('meta', 'meisai')) || []); // 一覧だけ先に出す（中身は電波がある時に取る）
  renderYukyu();
  await renderList(); // 保存済みを先に出す（ログイン状態や電波に関係なく）

  if (!LOCAL) {
    if ('serviceWorker' in navigator) {
      // 新しい版が入ったら、開いている画面を一度だけ読み直す（そのままだと次に開き直すまで古い画面のまま）
      const hadController = !!navigator.serviceWorker.controller;
      let reloaded = false;
      navigator.serviceWorker.addEventListener('controllerchange', () => {
        if (!hadController || reloaded) return;
        reloaded = true;
        location.reload();
      });
      navigator.serviceWorker.register('sw.js').then((reg) => {
        // アプリに戻ってきた時にも、新しい版が出ていないか見に行く
        document.addEventListener('visibilitychange', () => {
          if (document.visibilityState === 'visible') reg.update().catch(() => {});
        });
      }).catch(() => {});
    }
    const ready = await graph.init().catch((e) => { console.error(e); return true; });
    if (!ready) {
      showWelcome('設定がまだ終わっていません（config.js の clientId が空です）。', false, true);
      return;
    }
    $('loginBtn').hidden = !!graph.account;
  }
  await refresh();
  window.addEventListener('online', refresh);
  // スマホではアプリを閉じずに裏へ回すので、戻ってきた時に古くなっていたら読み直す（シフトの変更・日付の変わり目）
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState !== 'visible') return;
    applyView(); // 「今日：○○」を今日の分にする
    if (Date.now() - refreshedAt > REFRESH_MINUTES * 60000 && $('viewer').hidden) refresh();
  });

  const m = location.hash.match(/^#v=(\d+)$/); // 確認用：#v=番号 でそのカードを開く
  if (m && items[+m[1]]) { showView('shikaku', true); openViewer(items[+m[1]]); }
}

main();
