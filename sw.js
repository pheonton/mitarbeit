// Service Worker: macht die App offline nutzbar (Netzwerk zuerst, sonst Zwischenspeicher).
// Bei Änderungen an den Dateien CACHE hochzählen, damit alte Kopien verschwinden.
const CACHE='mitarbeit-v3';
const FILES=['./','index.html','importer.js','manifest.webmanifest','icon-192.png','icon-512.png'];
self.addEventListener('install',e=>{
 e.waitUntil(caches.open(CACHE).then(c=>c.addAll(FILES)));
 self.skipWaiting();
});
self.addEventListener('activate',e=>{
 e.waitUntil(caches.keys().then(keys=>Promise.all(keys.filter(k=>k!==CACHE).map(k=>caches.delete(k)))).then(()=>self.clients.claim()));
});
self.addEventListener('fetch',e=>{
 const req=e.request;
 if(req.method!=='GET'||new URL(req.url).origin!==location.origin)return;
 e.respondWith(
  fetch(req,{cache:'no-cache'}).then(res=>{
   if(res.ok){const copy=res.clone();caches.open(CACHE).then(c=>c.put(req,copy))}
   return res;
  }).catch(()=>caches.match(req).then(hit=>hit||caches.match('index.html')))
 );
});
