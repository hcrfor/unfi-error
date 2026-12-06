// 도시 산림자원조사 검수 시스템 - 서비스 워커 (PWA 설치용)
// - 화면(HTML/CSS/JS/아이콘)은 네트워크를 먼저 시도하고, 실패하면 캐시된 사본을 보여줍니다.
// - /api/ 요청(검수, 리포트 생성)은 절대 캐시하지 않고 항상 서버로 보냅니다.
// - 화면 파일을 바꾸면 CACHE_VERSION 을 올려서 예전 캐시를 지웁니다.

const CACHE_VERSION = 'unfi-shell-v1';
const SHELL_FILES = [
  '/',
  '/static/css/style.css',
  '/static/js/app.js',
  '/static/manifest.webmanifest',
  '/static/icons/icon-192.png',
  '/static/icons/icon-512.png'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_VERSION)
      .then((cache) => cache.addAll(SHELL_FILES))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE_VERSION).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  const url = new URL(req.url);

  // 다른 도메인(구글 폰트 등), GET 이외 요청, 검수 API 는 서비스 워커가 관여하지 않음
  if (url.origin !== self.location.origin || req.method !== 'GET' || url.pathname.startsWith('/api/')) {
    return;
  }

  event.respondWith(
    fetch(req)
      .then((res) => {
        if (res.ok) {
          const copy = res.clone();
          caches.open(CACHE_VERSION).then((cache) => cache.put(req, copy));
        }
        return res;
      })
      .catch(() => caches.match(req).then((cached) => cached || caches.match('/')))
  );
});
