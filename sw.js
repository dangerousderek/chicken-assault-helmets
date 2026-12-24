const CACHE='passing-time-v6';
const ASSETS=['./','./index.html','./style.css?v=6','./app.js?v=6','./deck.js','./import.js','./manifest.webmanifest','./icon.svg','./icon-192.png','./icon-512.png','./share-qr.png'];
self.addEventListener('install',e=>e.waitUntil(caches.open(CACHE).then(c=>c.addAll(ASSETS.map(a=>new Request(a,{cache:"reload"})))).then(()=>self.skipWaiting())));
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(keys=>Promise.all(keys.filter(k=>k!==CACHE&&k.startsWith('passing-time-')).map(k=>caches.delete(k)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>{if(e.request.method!=='GET'||new URL(e.request.url).origin!==location.origin)return;const url=new URL(e.request.url);if(e.request.mode==='navigate'){e.respondWith(fetch(e.request).catch(()=>caches.match('./index.html')));return}if(ASSETS.some(a=>new URL(a,self.registration.scope).pathname===url.pathname))e.respondWith(caches.match(e.request).then(c=>c||fetch(e.request)))});
