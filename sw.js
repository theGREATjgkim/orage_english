/* ORANGE ENGLISH service worker
 * - 앱 설치(PWA) 조건 충족 + 앱 화면 파일을 기기에 보관
 * - HTML은 항상 네트워크 우선(수정본이 바로 반영), 오프라인일 때만 보관본 사용
 * - 구글 Apps Script(학습 기록 저장/동기화) 요청은 절대 가로채지 않음
 * 앱을 수정해 다시 올릴 때 아래 CACHE_VERSION 숫자를 올리면 보관본이 새로 만들어집니다. */
const CACHE_VERSION = 'v1';
const CACHE_NAME = 'orange-english-' + CACHE_VERSION;
const CORE_FILES = ['./', './index.html', './manifest.webmanifest', './icon.png', './icon-192.png', './icon-512.png'];
const BYPASS_HOSTS = ['script.google.com', 'script.googleusercontent.com', 'docs.google.com'];

self.addEventListener('install', event => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then(cache => Promise.all(CORE_FILES.map(url => cache.add(url).catch(() => null))))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', event => {
  event.waitUntil(
    caches.keys()
      .then(keys => Promise.all(keys.filter(k => k.startsWith('orange-english-') && k !== CACHE_NAME).map(k => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', event => {
  const req = event.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (BYPASS_HOSTS.some(h => url.hostname === h || url.hostname.endsWith('.' + h))) return;
  if (url.protocol !== 'http:' && url.protocol !== 'https:') return;

  // 화면(HTML): 네트워크 우선, 실패 시 보관본
  if (req.mode === 'navigate') {
    event.respondWith(
      fetch(req)
        .then(res => {
          const copy = res.clone();
          caches.open(CACHE_NAME).then(c => c.put('./index.html', copy)).catch(() => {});
          return res;
        })
        .catch(() => caches.match('./index.html').then(r => r || caches.match('./')))
    );
    return;
  }

  // 그 외(아이콘, CDN 스크립트·폰트 등): 보관본을 먼저 보여 주고 뒤에서 갱신
  event.respondWith(
    caches.match(req).then(cached => {
      const network = fetch(req)
        .then(res => {
          if (res && (res.ok || res.type === 'opaque')) {
            const copy = res.clone();
            caches.open(CACHE_NAME).then(c => c.put(req, copy)).catch(() => {});
          }
          return res;
        })
        .catch(() => cached);
      return cached || network;
    })
  );
});
