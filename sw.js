self.addEventListener('install',()=>self.skipWaiting());
self.addEventListener('fetch',e=>{
  const u=new URL(e.request.url);
  if(e.request.method!=='GET'||u.hostname.endsWith('googleapis.com'))return;
  e.respondWith(caches.open('bindu').then(async c=>{
    try{const r=await fetch(e.request);c.put(e.request,r.clone());return r}
    catch(x){return await c.match(e.request)||Response.error()}
  }));
});
