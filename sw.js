const C="pronos-v3",F=["./","./index.html","./paris-core.js","./manifest.webmanifest","./icon-192.png","./icon-512.png"];
self.addEventListener("install",e=>{self.skipWaiting();e.waitUntil(caches.open(C).then(c=>c.addAll(F)))});
self.addEventListener("activate",e=>e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x!==C).map(x=>caches.delete(x))))));
// réseau d'abord (toujours la dernière version et les derniers courses.json), cache en secours hors ligne
self.addEventListener("fetch",e=>{
  if(e.request.method!=="GET"||e.request.url.includes("pmu.fr"))return;
  e.respondWith(fetch(e.request).then(r=>{const c=r.clone();caches.open(C).then(x=>x.put(e.request,c));return r}).catch(()=>caches.match(e.request)));
});
