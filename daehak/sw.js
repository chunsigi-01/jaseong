// 대학 경1장 — 홈 화면 앱 설치용 서비스 워커
const CACHE = 'daehak-v3';
const FILES = ['./', './index.html', './manifest.json', './icon-192.png', './icon-512.png', './apple-touch-icon.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES))); self.skipWaiting(); });
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x.startsWith('daehak-') && x !== CACHE).map(x => caches.delete(x)))).then(() => self.clients.claim()));
});
// 항상 새 판을 먼저 받고, 인터넷이 안 되면 저장해 둔 판을 씀
self.addEventListener('fetch', e => {
  const r = e.request;
  if (r.method !== 'GET') return;
  e.respondWith(fetch(r, { cache: 'no-cache' }).then(res => {
    if (res.ok && new URL(r.url).origin === location.origin) { const c = res.clone(); caches.open(CACHE).then(x => x.put(r, c)); }
    return res;
  }).catch(() => caches.match(r).then(x => x || caches.match('./'))));
});
