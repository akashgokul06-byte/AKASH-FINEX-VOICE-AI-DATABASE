const CACHE_NAME = 'afv-ai-shell-pdf-v22';
const CORE = ['./','./index.html','./style.css?v=19','./script.js?v=21','./manifest.webmanifest','./icon.svg'];
self.addEventListener('install',e=>{self.skipWaiting();e.waitUntil(caches.open(CACHE_NAME).then(c=>c.addAll(CORE)))});
self.addEventListener('activate',e=>{e.waitUntil((async()=>{const ks=await caches.keys();await Promise.all(ks.filter(k=>k.startsWith('afv-ai-shell-')&&k!==CACHE_NAME).map(k=>caches.delete(k)));await self.clients.claim()})())});
self.addEventListener('fetch',e=>{if(e.request.method!=='GET')return;const u=new URL(e.request.url);if(u.origin!==self.location.origin)return;if(u.pathname.endsWith('/')||/\.(html|css|js|webmanifest|svg)$/.test(u.pathname)){e.respondWith((async()=>{try{const r=await fetch(e.request,{cache:'no-store'});if(r&&r.ok){const c=await caches.open(CACHE_NAME);c.put(e.request,r.clone())}return r}catch(_){return(await caches.match(e.request))||(await caches.match('./index.html'))}})())}});
