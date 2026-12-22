/*
 * Service worker: guarda la app en el dispositivo para que abra sin internet.
 * Nunca guarda ni envía el Excel (ese vive solo en IndexedDB del dispositivo).
 * Al publicar una versión nueva, sube el número de CACHE.
 */
'use strict';
const CACHE = 'directorio-v2';
const ASSETS = [
  './', './index.html', './css/styles.css', './manifest.webmanifest',
  './js/search.js', './js/xlsx.js', './js/data.js', './js/app.js',
  './icons/icon.svg', './icons/icon-192.png', './icons/icon-512.png', './icons/apple-touch-icon.png',
];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(ASSETS)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

// Primero la copia local (instantáneo y offline); en segundo plano se actualiza si hay red.
self.addEventListener('fetch', (e) => {
  const req = e.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== self.location.origin) return;
  e.respondWith(
    caches.open(CACHE).then(async (cache) => {
      const cached = await cache.match(req, { ignoreSearch: true });
      const network = fetch(req)
        .then((res) => { if (res.ok && cached) cache.put(req, res.clone()); return res; }) // solo refresca lo que ya es de la app
        .catch(() => null);
      if (cached) return cached;
      const res = await network;
      if (res) return res;
      if (req.mode === 'navigate') return (await cache.match('./index.html')) || new Response('Sin conexión', { status: 503 });
      return new Response('Sin conexión', { status: 503 });
    })
  );
});
