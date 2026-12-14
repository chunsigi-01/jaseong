// 자성자 명단 — 홈 화면 앱 설치용 서비스 워커
const CACHE = 'jaseong-v3';
const FILES = ['./', './index.html', './manifest.json', './icon-192.png', './icon-512.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES)));
  self.skipWaiting();
});

self.addEventListener('activate', e => {
  e.waitUntil(
    caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

// 화면(HTML)과 설정 파일은 항상 서버에 새로 확인해서 최신 판을 씀. 인터넷이 안 되면 저장해 둔 시작 화면 사용
self.addEventListener('fetch', e => {
  const r = e.request;
  if (r.method !== 'GET') return;
  const fresh = r.mode === 'navigate' || /\.(html|js|json)(\?|$)/.test(new URL(r.url).pathname) || new URL(r.url).pathname.endsWith('/');
  const go = fresh && new URL(r.url).origin === location.origin ? fetch(r, { cache: 'no-cache' }) : fetch(r);
  e.respondWith(go.catch(() => caches.match(r).then(x => x || caches.match('./'))));
});
