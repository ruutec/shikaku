// アプリ本体（画面・スクリプト）を端末に置いて、電波がなくても開けるようにする。
// 資格証の画像そのものは app.js が IndexedDB に保存する。
const VERSION = 'shikaku-shell-v43';
const SHELL = [
  './', 'index.html', 'style.css', 'app.js', 'shuccho.js', 'calendar.js', 'genba.js', 'geppo.js', 'minna.js', 'kougu.js', 'config.js', 'manifest.webmanifest',
  'vendor/msal-browser.min.js', 'vendor/pdf.min.js', 'vendor/pdf.worker.min.js',
  'icons/icon-180.png', 'icons/icon-192.png', 'icons/icon-512.png',
];

self.addEventListener('install', (e) => {
  // ブラウザが持っている古い写し（配信元の指定で10分ほど残る）を使わず、必ず配信元から取り直す
  const fresh = SHELL.map((u) => new Request(u, { cache: 'reload' }));
  e.waitUntil(caches.open(VERSION).then((c) => c.addAll(fresh)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== VERSION).map((k) => caches.delete(k))))
      .then(() => self.clients.claim()),
  );
});

self.addEventListener('fetch', (e) => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin || url.pathname.includes('/_local/')) return;
  // アプリ名とアイコンの定義は、インストールの時に古い版を読まれないよう、電波があれば必ず新しい版を返す
  if (url.pathname.endsWith('manifest.webmanifest')) {
    e.respondWith(
      fetch(e.request, { cache: 'no-store' }).then((res) => {
        const copy = res.clone();
        if (res.ok) caches.open(VERSION).then((c) => c.put(e.request, copy));
        return res;
      }).catch(() => caches.match(e.request, { ignoreSearch: true })),
    );
    return;
  }
  // 保存済みをすぐ返し、裏で新しい版を取りに行く
  e.respondWith(
    caches.open(VERSION).then(async (cache) => {
      const hit = await cache.match(e.request, { ignoreSearch: true });
      const net = fetch(e.request.url, { cache: 'no-cache' }).then((res) => { // 古い写しを使わず配信元に確かめる
        if (res.ok) cache.put(e.request, res.clone());
        return res;
      }).catch(() => hit);
      return hit || net;
    }),
  );
});
