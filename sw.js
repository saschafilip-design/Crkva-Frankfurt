// Damit die App ohne Internet läuft. Seite: zuerst Netz, sonst der gespeicherte Stand. Bilder und Schriften: sofort aus dem Speicher, im Hintergrund erneuert.
// Umzug auf eine neue Adresse: Weiterleitungen gehen durch und werden nie gespeichert, sonst bleibt die App am alten Stand hängen oder öffnet nicht mehr.
const C='crkva-2',KERN=['./','manifest.webmanifest','ikona.jpg','ikonostas.jpg','mermer.jpg','grigorije.jpg','symbol-192.png','adresse.js','schrift/schrift.css'];
const FONT=/^https:\/\/fonts\.(googleapis|gstatic)\.com\//,W={ignoreVary:true};
const lege=async(k,r)=>{if(r&&r.ok&&!r.redirected)await(await caches.open(C)).put(k,r.clone());return r};
self.addEventListener('install',e=>{self.skipWaiting();e.waitUntil(caches.open(C).then(c=>Promise.all(KERN.map(u=>fetch(u,{cache:'no-cache'}).then(r=>{if(r.ok)return c.put(u,r);if(u==='./')throw Error(u)}).catch(x=>{if(u==='./')throw x})))))});
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(n=>n!==C&&n.startsWith('crkva-')).map(n=>caches.delete(n)))).then(()=>self.clients.claim())));
const seite=async(req,e)=>{const netz=fetch(req).then(r=>lege('./',r));e.waitUntil(netz.catch(()=>{}));const alt=await caches.match('./',W);if(!alt)return netz;
 return Promise.race([netz.catch(()=>alt),new Promise(z=>setTimeout(()=>z(alt),5000))]).then(r=>r.ok||r.type==='opaqueredirect'?r:alt)};
const datei=async(req,e)=>{const alt=await caches.match(req.url,W);if(alt&&req.url.includes('gstatic'))return alt;const netz=fetch(req).then(r=>lege(req.url,r));if(alt){e.waitUntil(netz.catch(()=>{}));return alt}return netz};
self.addEventListener('fetch',e=>{const q=e.request,u=new URL(q.url);if(q.method!=='GET')return;
 if(u.origin===location.origin){if(!u.href.startsWith(self.registration.scope)||u.pathname.endsWith('version.txt')||u.pathname.endsWith('sw.js')||/\/(formular|freigabe)\.html$/.test(u.pathname))return;
  e.respondWith(q.mode==='navigate'&&!u.pathname.endsWith('/vorfuehren.html')||/\/(index\.html)?$/.test(u.pathname)?seite(q,e):datei(q,e))}
 else if(FONT.test(q.url))e.respondWith(datei(q,e))});
// Beim ersten Besuch schon geladene Schriften nachträglich speichern
self.addEventListener('message',e=>{const l=(e.data&&e.data.schriften||[]).filter(u=>FONT.test(u)||u.startsWith(self.registration.scope+'schrift/')).slice(0,30);e.waitUntil(Promise.all(l.map(async u=>{if(!await caches.match(u,W))await fetch(u,{mode:'cors'}).then(r=>lege(u,r)).catch(()=>{})})))});
