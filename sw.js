const CACHE="painel-patrimonio-v1";
const ASSETS=["./","./index.html","./style.css","./app.js","./dados.json","./manifest.webmanifest","./icon-192.png","./icon-512.png"];
self.addEventListener("install",event=>{
  event.waitUntil((async()=>{
    const cache=await caches.open(CACHE);
    await cache.addAll(ASSETS);
    self.skipWaiting();
  })());
});
self.addEventListener("activate",event=>{
  event.waitUntil((async()=>{
    const keys=await caches.keys();
    await Promise.all(keys.filter(k=>k!==CACHE).map(k=>caches.delete(k)));
    await self.clients.claim();
  })());
});
self.addEventListener("fetch",event=>{
  const req=event.request;
  if(req.method!=="GET") return;
  const url=new URL(req.url);
  if(url.origin===location.origin){
    event.respondWith((async()=>{
      const cached=await caches.match(req);
      if(cached) return cached;
      try{
        const response=await fetch(req);
        const cache=await caches.open(CACHE);
        cache.put(req,response.clone());
        return response;
      }catch(e){return cached || Response.error();}
    })());
  }else if(url.hostname==="cdn.jsdelivr.net"){
    event.respondWith((async()=>{
      const cache=await caches.open(CACHE);
      const cached=await cache.match(req);
      if(cached) return cached;
      try{
        const response=await fetch(req);
        if(response.ok || response.type==="opaque") cache.put(req,response.clone());
        return response;
      }catch(e){return cached || Response.error();}
    })());
  }
});