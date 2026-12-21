const CACHE_VERSION = 'v13';
const STATIC_CACHE = `phat-vy-love-shell-${CACHE_VERSION}`;
const STATIC_ASSETS = [
  './',
  './index.html',
  './manifest.json',
  './apple-touch-icon.png',
  './icon-192.png',
  './icon-512.png'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(STATIC_CACHE).then((cache) => cache.addAll(STATIC_ASSETS))
  );
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys
          .filter((key) => key !== STATIC_CACHE)
          .map((key) => caches.delete(key))
      )
    )
  );
  self.clients.claim();
});

self.addEventListener('message', (event) => {
  if (event.data && event.data.type === 'SKIP_WAITING') {
    self.skipWaiting();
  }
});

// Nhận Web Push thực tế từ Vercel / APNs khi tắt app hoặc khóa màn hình iPhone
self.addEventListener('push', (event) => {
  let payload = {
    title: 'Nhật Ký Tình Yêu ♥',
    body: 'Người thương vừa cập nhật một kỷ niệm mới!',
    icon: './icon-192.png',
    badge: './icon-192.png',
    tag: 'nhat-ky-push',
    data: { tab: 'home' }
  };

  if (event.data) {
    try {
      const parsed = event.data.json();
      payload = { ...payload, ...parsed };
    } catch (e) {
      try {
        payload.body = event.data.text() || payload.body;
      } catch (e2) {}
    }
  }

  event.waitUntil(
    (async () => {
      try {
        if (self.navigator && typeof self.navigator.setAppBadge === 'function') {
          await self.navigator.setAppBadge(1);
        }
      } catch (e) {}
      await self.registration.showNotification(payload.title || 'Nhật Ký Tình Yêu ♥', {
        body: payload.body || '',
        icon: payload.icon || './icon-192.png',
        badge: './icon-192.png',
        tag: payload.tag || ('nhat-ky-' + Date.now()),
        renotify: true,
        silent: false,
        vibrate: [180, 90, 220],
        data: Object.assign({ tab: 'home', playChime: true }, payload.data || {})
      });
    })()
  );
});

// Chạm vào thông báo -> mở lại PWA và điều hướng tới đúng mục
self.addEventListener('notificationclick', (event) => {
  event.notification.close();
  const data = (event.notification && event.notification.data) || {};
  const tab = data.tab || 'home';
  const letterId = data.letterId || '';
  const openDaily = Boolean(data.openDaily || tab === 'daily');

  const params = new URLSearchParams();
  if (tab) params.set('tab', tab);
  if (letterId) params.set('letterId', letterId);
  if (openDaily) params.set('openDaily', '1');
  const targetUrl = new URL('./' + (params.toString() ? '?' + params.toString() : ''), self.location.origin).href;

  event.waitUntil(
    (async () => {
      try {
        if (self.navigator && typeof self.navigator.clearAppBadge === 'function') {
          await self.navigator.clearAppBadge();
        }
      } catch (e) {}
      const clientList = await self.clients.matchAll({ type: 'window', includeUncontrolled: true });
      for (const client of clientList) {
        if (client.url && client.url.startsWith(self.location.origin) && 'focus' in client) {
          client.postMessage({
            type: 'OPEN_NOTIFICATION_TARGET',
            tab,
            letterId,
            openDaily
          });
          return client.focus();
        }
      }
      if (self.clients.openWindow) {
        return self.clients.openWindow(targetUrl);
      }
      return undefined;
    })()
  );
});

async function networkFirst(request) {
  const cache = await caches.open(STATIC_CACHE);
  try {
    const response = await fetch(request);
    if (response && response.status === 200) {
      cache.put(request, response.clone());
    }
    return response;
  } catch (error) {
    const cached = await cache.match(request);
    if (cached) return cached;
    throw error;
  }
}

async function staleWhileRevalidate(request) {
  const cache = await caches.open(STATIC_CACHE);
  const cached = await cache.match(request);

  const networkPromise = fetch(request)
    .then((response) => {
      if (response && response.status === 200 && response.type === 'basic') {
        cache.put(request, response.clone());
      }
      return response;
    })
    .catch(() => cached);

  return cached || networkPromise;
}

self.addEventListener('fetch', (event) => {
  const req = event.request;
  const url = new URL(req.url);

  if (
    req.method !== 'GET' ||
    url.hostname.includes('script.google.com') ||
    url.pathname.startsWith('/api/')
  ) {
    return;
  }

  if (url.origin !== self.location.origin) {
    return;
  }

  const isDocument = req.mode === 'navigate' || url.pathname.endsWith('.html');
  const isCodeOrManifest = /\.(css|js|json)$/i.test(url.pathname);

  if (isDocument || isCodeOrManifest) {
    event.respondWith(networkFirst(req));
    return;
  }

  event.respondWith(staleWhileRevalidate(req));
});
