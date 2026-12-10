// Versión de cierre: borra la copia guardada y muestra solo el mensaje, también sin conexión.
const PAGE='<!doctype html><html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Evaluación SdA</title><style>html,body{height:100%;margin:0}body{display:flex;align-items:center;justify-content:center;background:#fff;color:#17211d;font-family:system-ui,sans-serif;font-size:26px;text-align:center;padding:24px;box-sizing:border-box}</style></head><body><p>Págenme y hablamos ;-)</p></body></html>';
self.addEventListener('install',()=>self.skipWaiting());
self.addEventListener('activate',e=>e.waitUntil(
  caches.keys().then(ks=>Promise.all(ks.map(k=>caches.delete(k))))
    .then(()=>self.clients.claim())
    .then(()=>self.clients.matchAll({type:'window'}))
    .then(cs=>cs.forEach(c=>{try{c.navigate(c.url)}catch(e){}}))
));
self.addEventListener('fetch',e=>{
  const r=e.request;
  e.respondWith(r.mode==='navigate'||r.destination==='document'
    ? new Response(PAGE,{headers:{'Content-Type':'text/html; charset=utf-8'}})
    : new Response('',{status:410}));
});
