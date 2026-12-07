const CACHE="hankan2027-v2";
const FILES=["./","./index.html","./manifest.webmanifest","../icon-192.png","../icon-512.png"];
self.addEventListener("install",e=>{e.waitUntil(caches.open(CACHE).then(c=>c.addAll(FILES)));self.skipWaiting()});
self.addEventListener("activate",e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k.startsWith("hankan2027")&&k!==CACHE).map(k=>caches.delete(k)))));self.clients.claim()});
// 구글 시트로 보내는 요청은 건드리지 않음. 앱 파일은 새로 받아오고, 인터넷이 안 되면 저장해 둔 걸 보여줌
self.addEventListener("fetch",e=>{if(e.request.method!=="GET"||!e.request.url.startsWith(self.location.origin))return;
  e.respondWith(fetch(e.request).then(r=>{const cp=r.clone();caches.open(CACHE).then(c=>c.put(e.request,cp)).catch(()=>{});return r}).catch(()=>caches.match(e.request,{ignoreSearch:true})))});
