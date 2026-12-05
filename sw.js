/* AKASH FINEX VOICE AI — service worker.
   Scope = the folder this file lives in (the FINEX project folder), never the whole github.io origin.
   Caches are namespaced "afv-finex-ai-shell-*" and every lookup is made inside FINEX's own cache only,
   so another app on the same origin (e.g. DriveLog) can never be served from — or have its cache touched by — FINEX. */
const CACHE_NAME = 'afv-finex-ai-shell-v104';
const CACHE_PREFIX = 'afv-finex-ai-shell-';
const LEGACY_PREFIX = 'afv-ai-shell-';            // FINEX's own earlier cache names (v82 and older)
const SCOPE_PATH = new URL('./', self.location).pathname;
const CORE = ['./', './index.html', './style.css?v=99', './script.js?v=99', './manifest.webmanifest', './icon-192.png', './icon-512.png', './icon-180.png', './icon-32.png', './favicon.ico'];
self.addEventListener('install', e => {
  self.skipWaiting();
  e.waitUntil(caches.open(CACHE_NAME).then(c => Promise.all(CORE.map(u => c.add(u).catch(() => {})))));
});
self.addEventListener('activate', e => {
  e.waitUntil((async () => {
    const ks = await caches.keys();
    await Promise.all(ks.filter(k => (k.startsWith(CACHE_PREFIX) || k.startsWith(LEGACY_PREFIX)) && k !== CACHE_NAME).map(k => caches.delete(k)));
    await self.clients.claim();
  })());
});
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  const u = new URL(e.request.url);
  if (u.origin !== self.location.origin) return;           // Google Apps Script / fonts etc. are never cached
  if (!u.pathname.startsWith(SCOPE_PATH)) return;          // outside the FINEX folder: not ours
  if (u.pathname.endsWith('/') || /\.(html|css|js|webmanifest|png|ico)$/.test(u.pathname)) {
    e.respondWith((async () => {
      const cache = await caches.open(CACHE_NAME);
      try {
        const r = await fetch(e.request, { cache: 'no-store' });
        if (r && r.ok) cache.put(e.request, r.clone());
        return r;
      } catch (_) {
        return (await cache.match(e.request)) || (e.request.mode === 'navigate' ? await cache.match('./index.html') : undefined) || Response.error();
      }
    })());
  }
});
