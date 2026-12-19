// SALE CHART & KPI: no offline cache, always the latest version from the network.
self.addEventListener('install',()=>self.skipWaiting());
self.addEventListener('activate',e=>e.waitUntil(self.clients.claim()));
self.addEventListener('fetch',e=>{if(e.request.mode==='navigate')e.respondWith(fetch(e.request).catch(()=>new Response('<h1 style="font-family:sans-serif">SALE CHART &amp; KPI</h1><p style="font-family:sans-serif">You are offline. Connect to the internet and reload.</p>',{headers:{'Content-Type':'text/html'}})))});
