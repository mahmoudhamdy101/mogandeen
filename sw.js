const P='mogandeen-',C=P+'v10';
const FILES=['./','index.html','xlsx.full.min.js','manifest.json','icon-192.png','icon-512.png','fonts/tajawal-arabic-400-normal.woff2','fonts/tajawal-arabic-500-normal.woff2','fonts/tajawal-arabic-700-normal.woff2','fonts/tajawal-arabic-800-normal.woff2','fonts/tajawal-latin-400-normal.woff2','fonts/tajawal-latin-700-normal.woff2','fonts/tajawal-latin-800-normal.woff2'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(C).then(c=>c.addAll(FILES)));self.skipWaiting();});
// بيمسح الكاش القديم بتاعه هو بس، مش كاش التطبيقات التانية اللي على نفس الموقع
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k.startsWith(P)&&k!==C).map(k=>caches.delete(k)))));self.clients.claim();});
self.addEventListener('fetch',e=>{if(e.request.method!=='GET')return;
  if(e.request.mode==='navigate'){
    const net=fetch(e.request).then(r=>{if(r.ok){const cp=r.clone();caches.open(C).then(c=>c.put('index.html',cp));}return r;});
    const slow=new Promise((_,rej)=>setTimeout(rej,3000));
    e.respondWith(Promise.race([net,slow]).catch(()=>caches.match('index.html',{cacheName:C}).then(c=>c||net)));return;}
  e.respondWith(caches.match(e.request,{ignoreSearch:true,cacheName:C}).then(r=>r||fetch(e.request).then(res=>{if(res.ok){const cp=res.clone();caches.open(C).then(c=>c.put(e.request,cp));}return res;})));});
