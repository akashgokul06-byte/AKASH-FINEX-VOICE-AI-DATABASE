const CACHE_NAME = 'afv-ai-shell-v18';
const CORE = ['./','./index.html','./style.css?v=18','./script.js?v=18','./manifest.webmanifest','./icon.svg'];
self.addEventListener('install', event => {
  self.skipWaiting();
  event.waitUntil(caches.open(CACHE_NAME).then(cache => cache.addAll(CORE)));
});
self.addEventListener('activate', event => {
  event.waitUntil((async()=>{
    const keys=await caches.keys();
    await Promise.all(keys.filter(k=>k.startsWith('afv-ai-shell-')&&k!==CACHE_NAME).map(k=>caches.delete(k)));
    await self.clients.claim();
  })());
});
self.addEventListener('fetch', event => {
  if(event.request.method!=='GET') return;
  const url=new URL(event.request.url);
  if(url.origin!==self.location.origin) return;
  // Network-first for app shell so mobile/PWA clients receive GitHub Pages updates.
  if(url.pathname.endsWith('/')||/\.(html|css|js|webmanifest|svg)$/.test(url.pathname)){
    event.respondWith((async()=>{
      try{
        const fresh=await fetch(event.request,{cache:'no-store'});
        if(fresh&&fresh.ok){const cache=await caches.open(CACHE_NAME);cache.put(event.request,fresh.clone());}
        return fresh;
      }catch(err){
        return (await caches.match(event.request)) || (await caches.match('./index.html'));
      }
    })());
  }
});
