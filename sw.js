const CACHE="shift-tracker-v8";
const ASSETS=["./","./index.html","./manifest.webmanifest","./icon.svg"];

self.addEventListener("install",event=>{
 event.waitUntil(caches.open(CACHE).then(cache=>cache.addAll(ASSETS)));
 self.skipWaiting();
});

self.addEventListener("activate",event=>{
 event.waitUntil((async()=>{
  const keys=await caches.keys();
  await Promise.all(keys.filter(key=>key!==CACHE).map(key=>caches.delete(key)));
  await self.clients.claim();
 })());
});

self.addEventListener("fetch",event=>{
 const request=event.request;
 if(request.method!=="GET")return;
 const url=new URL(request.url);
 const isAppDocument=request.mode==="navigate"||url.pathname.endsWith("/index.html")||url.pathname.endsWith("/");
 if(isAppDocument){
  event.respondWith((async()=>{
   const cache=await caches.open(CACHE);
   try{
    const response=await fetch(request,{cache:"no-store"});
    if(response&&response.ok)await cache.put(request,response.clone());
    return response;
   }catch(error){
    return (await cache.match(request))||(await cache.match("./index.html"))||Response.error();
   }
  })());
  return;
 }
 event.respondWith((async()=>{
  const cached=await caches.match(request);
  if(cached)return cached;
  try{
   const response=await fetch(request);
   if(response&&response.ok){const cache=await caches.open(CACHE);cache.put(request,response.clone());}
   return response;
  }catch(error){return (await caches.match("./index.html"))||Response.error();}
 })());
});
