/* Service worker minimal : démarrage instantané et coquille hors-ligne.
   Les emails, eux, nécessitent évidemment une connexion. */
const CACHE='clerymmo-web-v2';
const SHELL=['./','./index.html','./config.js','./manifest.webmanifest',
  './icon-192.png','./icon-512.png','./icon-180.png'];

self.addEventListener('install',e=>{
  e.waitUntil(caches.open(CACHE).then(c=>c.addAll(SHELL)).then(()=>self.skipWaiting()));
});
self.addEventListener('activate',e=>{
  e.waitUntil(caches.keys()
    .then(ks=>Promise.all(ks.filter(k=>k!==CACHE).map(k=>caches.delete(k))))
    .then(()=>self.clients.claim()));
});
self.addEventListener('fetch',e=>{
  const url=new URL(e.request.url);
  if(e.request.method!=='GET') return;
  if(url.origin!==location.origin) return;   /* jamais Microsoft ni le relais */
  if(url.search) return;                     /* jamais les retours OAuth */
  e.respondWith(
    fetch(e.request).then(r=>{
      const copy=r.clone();
      caches.open(CACHE).then(c=>c.put(e.request,copy)).catch(()=>{});
      return r;
    }).catch(()=>caches.match(e.request).then(r=>r||caches.match('./index.html')))
  );
});
