/* ВБИ — RWB v97 · Network-first app-shell service worker.
 * Код оболочки (HTML/JS/CSS/manifest/version.json) всегда запрашивается из сети сначала,
 * чтобы правки оперативно попадали в установленное PWA. Кэш — только резерв без интернета.
 * Иконки (PNG/SVG) кэшируются для мгновенного старта.
 * Никогда не кэширует запросы к Google Apps Script или URL с токенами.
 */
'use strict';

var CACHE_NAME = 'vbi-rwb-shell-v97-4';
var SHELL_ASSETS = [
  './',
  './index.html',
  './styles.css',
  './app.js',
  './manifest.webmanifest',
  './version.json',
  './icon.svg',
  './icon-maskable.svg',
  './apple-touch-icon.png',
  './icon-192.png',
  './icon-512.png',
  './icon-maskable-512.png',
  './favicon-32.png'
];

self.addEventListener('install', function (event) {
  event.waitUntil(
    caches.open(CACHE_NAME).then(function (cache) {
      return cache.addAll(SHELL_ASSETS.map(function (asset) {
        return new Request(asset, { cache: 'reload' });
      }));
    }).then(function () {
      return self.skipWaiting();
    })
  );
});

self.addEventListener('activate', function (event) {
  event.waitUntil(
    caches.keys().then(function (keys) {
      return Promise.all(
        keys.filter(function (key) { return key !== CACHE_NAME; })
            .map(function (key) { return caches.delete(key); })
      );
    }).then(function () {
      return self.clients.claim();
    })
  );
});

self.addEventListener('message', function (event) {
  if (event && event.data && event.data.type === 'SKIP_WAITING') {
    self.skipWaiting();
  }
});

self.addEventListener('fetch', function (event) {
  var req = event.request;
  if (req.method !== 'GET') return;

  var url;
  try {
    url = new URL(req.url);
  } catch (e) {
    return;
  }

  // Строго только свой origin и никогда не кэшировать URL с параметрами token/ch
  if (url.origin !== self.location.origin) return;
  if (url.searchParams.has('token') || url.searchParams.has('ch')) return;

  // Проверка версии всегда идёт напрямую в сеть без кэша
  if (url.pathname.endsWith('/version.json') || url.pathname === '/version.json') {
    event.respondWith(
      fetch(req, { cache: 'no-store' }).catch(function () {
        return caches.match('./version.json');
      })
    );
    return;
  }

  var isIcon = /\.(png|svg|ico|webp)$/i.test(url.pathname);
  if (isIcon) {
    event.respondWith(
      caches.match(req).then(function (cached) {
        if (cached) return cached;
        return fetch(req).then(function (res) {
          if (res && res.ok && res.type === 'basic') {
            var copy = res.clone();
            caches.open(CACHE_NAME).then(function (cache) {
              cache.put(req, copy);
            }).catch(function () {});
          }
          return res;
        });
      })
    );
    return;
  }

  // Network-first для HTML, JS, CSS, манифеста — свежие правки приходят сразу
  event.respondWith(
    fetch(req, { cache: 'no-store' }).then(function (res) {
      if (res && res.ok && res.type === 'basic') {
        var copy = res.clone();
        caches.open(CACHE_NAME).then(function (cache) {
          cache.put(req.mode === 'navigate' ? './index.html' : req, copy);
        }).catch(function () {});
      }
      return res;
    }).catch(function () {
      return caches.match(req, { ignoreSearch: req.mode === 'navigate' }).then(function (cached) {
        if (cached) return cached;
        if (req.mode === 'navigate') return caches.match('./index.html');
        return new Response('', { status: 503, statusText: 'Offline' });
      });
    })
  );
});
