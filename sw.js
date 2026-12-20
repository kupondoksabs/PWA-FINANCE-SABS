// Service worker: stale-while-revalidate untuk berkas aplikasi (buka instan, diperbarui di latar belakang).
// Permintaan ke Apps Script (lintas origin) tidak pernah disentuh/di-cache.
const CACHE = 'sabs-v12';
const SHELL = ['./', './index.html', './config.js', './bridge.js', './manifest.webmanifest', './icon-192.png'];

self.addEventListener('install', e => e.waitUntil(
  caches.open(CACHE)
    .then(c => Promise.all(SHELL.map(u => c.add(u).catch(() => {}))))
    .then(() => self.skipWaiting())));

self.addEventListener('activate', e => e.waitUntil(
  caches.keys()
    .then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k))))
    .then(() => clients.claim())));

self.addEventListener('fetch', e => {
  const r = e.request;
  if (r.method !== 'GET' || r.headers.has('range') || new URL(r.url).origin !== location.origin) return;
  e.respondWith(caches.open(CACHE).then(async cache => {
    const hit = await cache.match(r, { ignoreSearch: true });
    const net = fetch(r).then(res => {
      if (res.ok && res.type === 'basic') cache.put(r, res.clone());
      return res;
    });
    if (hit) { e.waitUntil(net.catch(() => {})); return hit; }
    try { return await net; }
    catch (_) { return (r.mode === 'navigate' && await cache.match('./index.html')) || Response.error(); }
  }));
});
