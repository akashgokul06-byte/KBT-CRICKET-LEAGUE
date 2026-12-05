const CACHE_NAME = 'kbt-cricket-league-v10';
const APP_SHELL = ['/KBT-CRICKET-LEAGUE/','/KBT-CRICKET-LEAGUE/index.html','/KBT-CRICKET-LEAGUE/manifest.webmanifest','/KBT-CRICKET-LEAGUE/kbt-logo.jpg','/KBT-CRICKET-LEAGUE/kbt-icon-192.png','/KBT-CRICKET-LEAGUE/kbt-logo.svg'];
self.addEventListener('install',e=>e.waitUntil(caches.open(CACHE_NAME).then(c=>c.addAll(APP_SHELL)).then(()=>self.skipWaiting())));
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(keys=>Promise.all(keys.filter(k=>k.startsWith('kbt-cricket-league-')&&k!==CACHE_NAME).map(k=>caches.delete(k)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>{const u=new URL(e.request.url);if(e.request.method!=='GET'||u.origin!==self.location.origin)return;e.respondWith(fetch(e.request).then(r=>{if(r&&r.ok){const copy=r.clone();caches.open(CACHE_NAME).then(c=>c.put(e.request,copy));}return r;}).catch(()=>caches.match(e.request).then(c=>c||caches.match('/KBT-CRICKET-LEAGUE/index.html'))));});
