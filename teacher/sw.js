// Lets the Teacher app open without internet. The page is fetched fresh when there is internet.
const MINE='slhs-teacher-',V=MINE+'27',FILES=['./','./manifest.webmanifest','../img/signin.webp','../img/crest-round.webp','./icon-180.png','./icon-192.png','./crest.png','./lessonplan.js','../parents/config.js','../parents/sign.js','../parents/marks.js','../parents/discipline.js','../parents/comments.js'];
self.addEventListener('install',e=>e.waitUntil(caches.open(V).then(c=>c.addAll(FILES)).then(()=>self.skipWaiting())));
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x.startsWith(MINE)&&x!==V).map(x=>caches.delete(x)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>{const u=new URL(e.request.url);if(e.request.method!=='GET'||u.origin!==location.origin)return;
e.respondWith((async()=>{const c=await caches.open(V),key=e.request.mode==='navigate'?'./':e.request,had=await c.match(key,{ignoreSearch:true});
const net=fetch(e.request).then(r=>{if(r.ok)c.put(key,r.clone());return r});if(!had)return net;net.catch(()=>{});
return Promise.race([net.catch(()=>had),new Promise(r=>setTimeout(()=>r(had),3500))])})())});
