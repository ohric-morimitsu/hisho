// 秘書アプリの画面ファイルだけを手元に置く(データ=リストの中身は置かない)
const C = 'hisho-v28';
const SHELL = ['./', './index.html', './app.js?v=21', './meeting.js?v=21', './insight.js?v=21', './inbox.js?v=21', './manifest.webmanifest', './icon.svg'];
self.addEventListener('install', e => { e.waitUntil(caches.open(C).then(c => c.addAll(SHELL))); self.skipWaiting(); });
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== C).map(k => caches.delete(k)))));
  self.clients.claim();
});
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (u.origin !== location.origin || e.request.method !== 'GET') return;
  e.respondWith(
    // ブラウザの控え(最大10分)を飛ばして、毎回いちばん新しい画面を取りに行く。つながらない時だけ手元の控え
    // (ページを開く時の要求には設定を足せないので、URLから作り直して取りに行く)
    fetch(e.request.url, { cache: 'no-cache' })
      .then(r => { const cp = r.clone(); caches.open(C).then(c => c.put(e.request, cp)); return r; })
      .catch(() => caches.match(e.request, { ignoreSearch: true }))
  );
});
