// 画面のファイルを端末にキャッシュして、電波がなくても開けるようにする。
// ファイルを更新したら VERSION を上げること（app.js の APP_VERSION も同じ値に）。
const VERSION = 'v14';
const CACHE = 'murameshi-' + VERSION;
const FILES = [
  './',
  'index.html',
  'style.css',
  'app.js',
  'manifest.webmanifest',
  'icons/icon-192.png',
  'icons/icon-512.png',
  'icons/icon-maskable-512.png',
  'icons/apple-touch-icon.png',
  'icons/favicon.png',
];

self.addEventListener('install', (e) => {
  // ブラウザに残っている古いファイルではなく、必ずサーバーから取り直す
  const fresh = FILES.map((f) => new Request(f, { cache: 'reload' }));
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(fresh)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches
      .keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

// 自分のファイルだけ扱う（スプレッドシートとの通信はそのまま通す）。
// 電波があれば最新を取りに行き、なければキャッシュを使う。
// GitHub Pages はファイルを10分間使い回すよう指示してくるので、no-cache で毎回サーバーに確認する
// （変わっていなければ中身は送られてこないので、通信量はほとんど増えない）
self.addEventListener('fetch', (e) => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== self.location.origin) return;
  e.respondWith(
    fetch(e.request.url, { cache: 'no-cache' })
      .then((res) => {
        // 公開先が止まっていて「ページがありません（404）」などが返ってきたときは、
        // 保存している画面を上書きせず、そちらを使う
        if (!res.ok) return caches.match(e.request, { ignoreSearch: true }).then((cached) => cached || res);
        const copy = res.clone();
        caches.open(CACHE).then((c) => c.put(e.request, copy));
        return res;
      })
      .catch(() => caches.match(e.request, { ignoreSearch: true }))
  );
});
