/* ВБИ — RWB v97 · Offline shell service worker.
 * Кэширует ТОЛЬКО статическую оболочку GitHub Pages.
 * Никогда не кэширует запросы к Google Apps Script, ссылки с токенами или сторонние ресурсы.
 */
'use strict';

var CACHE_NAME = 'vbi-rwb-shell-v97-3';
var SHELL_ASSETS = [
  './',
  './index.html',
  './styles.css',
  './app.js',
  './manifest.webmanifest',
  './icon.svg',
  './icon-maskable.svg',
  './apple-touch-icon.png',
  './icon-192.png',
  './icon-512.png',
  './icon-maskable-512.png',
  './favicon-32.png'
];

self.addEventListener('install', function(event) {
  event.waitUntil(
    caches.open(CACHE_NAME).then(function(cache) {
      return cache.addAll(SHELL_ASSETS);
    }).then(function() {
      return self.skipWaiting();
    })
  );
});

self.addEventListener('activate', function(event) {
  event.waitUntil(
    caches.keys().then(function(keys) {
      return Promise.all(
        keys.filter(function(key) { return key !== CACHE_NAME; })
            .map(function(key) { return caches.delete(key); })
      );
    }).then(function() {
      return self.clients.claim();
    })
  );
});

self.addEventListener('fetch', function(event) {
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

  event.respondWith(
    caches.match(req, { ignoreSearch: req.mode === 'navigate' }).then(function(cached) {
      var networkFetch = fetch(req).then(function(res) {
        if (res && res.ok && res.type === 'basic') {
          var copy = res.clone();
          caches.open(CACHE_NAME).then(function(cache) {
            cache.put(req.mode === 'navigate' ? './index.html' : req, copy);
          }).catch(function() {});
        }
        return res;
      }).catch(function() {
        if (cached) return cached;
        if (req.mode === 'navigate') return caches.match('./index.html');
        return new Response('', { status: 503, statusText: 'Offline' });
      });

      return cached || networkFetch;
    })
  );
});
