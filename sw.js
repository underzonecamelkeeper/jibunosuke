// じぶのすけ Service Worker v14
// シェル（HTML/CSS/アイコン/manifest/OGP）はプリキャッシュ、
// ページ・スプレッドシートデータ・天気APIはネットワーク優先＋オフライン時キャッシュフォールバック。
const CACHE_NAME = 'jibnosuke-shell-v14';
const DATA_CACHE = 'jibnosuke-data-v14';
const SHELL_ASSETS = [
  './',
  './index.html',
  './layout-maker.html',
  './manifest.json',
  './icon.svg',
  './icon-192.png',
  './icon-512.png',
  './apple-touch-icon.png',
  './ogp.jpg'
];
// オフラインでも直近データを開けるようキャッシュする外部データ取得先
const DATA_HOSTS = ['docs.google.com', 'api.open-meteo.com'];

self.addEventListener('install', (e) => {
  e.waitUntil(
    caches.open(CACHE_NAME)
      .then((cache) => cache.addAll(SHELL_ASSETS))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (e) => {
  const keep = [CACHE_NAME, DATA_CACHE];
  e.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => !keep.includes(k)).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (e) => {
  if (e.request.method !== 'GET') return;
  const url = new URL(e.request.url);
  const sameOrigin = url.origin === location.origin;
  const isData = DATA_HOSTS.includes(url.hostname);
  if (!sameOrigin && !isData) return;
  if (url.pathname.endsWith('/x-reports.json')) return; // X報告JSONはSWキャッシュせず常に最新を取得

  e.respondWith(
    fetch(e.request)
      .then((res) => {
        if (res && (res.ok || res.type === 'opaque')) {
          const copy = res.clone();
          caches.open(isData ? DATA_CACHE : CACHE_NAME)
            .then((cache) => cache.put(e.request, copy))
            .catch(() => {});
        }
        return res;
      })
      .catch(async () => {
        const cached = await caches.match(e.request, { ignoreSearch: e.request.mode === 'navigate' });
        if (cached) return cached;
        if (e.request.mode === 'navigate') {
          const shell = await caches.match('./index.html');
          if (shell) return shell;
        }
        throw new Error('offline and no cache');
      })
  );
});
