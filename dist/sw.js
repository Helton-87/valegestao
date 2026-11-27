'use strict';

const scope = self.registration.scope;
const cachePrefix = 'vale-shell:' + scope + ':';
const cacheName = cachePrefix + '6';
const indexURL = new URL('index.html', scope).href;
const assets = new Set([
  'index.html', 'style.css', 'app.js', 'revenue.js', 'xlsx.min.js', 'vale-logo.svg',
  'manifest.webmanifest', 'vale-app-192.png', 'vale-app-512.png'
].map(path => new URL(path, scope).href));

self.addEventListener('install', event => {
  event.waitUntil(caches.open(cacheName).then(cache =>
    cache.addAll([...assets].map(url => new Request(url, {cache:'reload'})))
  ));
});

self.addEventListener('activate', event => {
  event.waitUntil((async () => {
    const keys = await caches.keys();
    await Promise.all(keys.filter(key => key.startsWith(cachePrefix) && key !== cacheName)
      .map(key => caches.delete(key)));
    await self.clients.claim();
  })());
});

self.addEventListener('fetch', event => {
  const request = event.request;
  if(request.method !== 'GET') return;
  const url = new URL(request.url);
  url.search = '';
  const navigation = request.mode === 'navigate' && (url.href === scope || url.href === indexURL);
  if(!navigation && !assets.has(url.href)) return;
  event.respondWith((async () => {
    try {
      return await fetch(request);
    } catch(error) {
      const cache = await caches.open(cacheName);
      const saved = await cache.match(navigation ? indexURL : url.href);
      if(saved) return saved;
      throw error;
    }
  })());
});
