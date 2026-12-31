// Ganti angka versi setiap kali file aplikasi diubah
var V='traksi-v16',F=['./','index.html','config.js','laporan.js','manifest.webmanifest','ikon-192.png','ikon-512.png','logo.png'];
self.addEventListener('install',function(e){e.waitUntil(caches.open(V).then(function(c){return c.addAll(F.map(function(u){return new Request(u,{cache:'reload'})}))}).then(function(){return self.skipWaiting()}))});
self.addEventListener('activate',function(e){e.waitUntil(caches.keys().then(function(k){return Promise.all(k.filter(function(x){return x.indexOf('traksi-')===0&&x!==V}).map(function(x){return caches.delete(x)}))}).then(function(){return self.clients.claim()}))});
self.addEventListener('fetch',function(e){if(e.request.method!=='GET'||new URL(e.request.url).origin!==location.origin)return;e.respondWith(caches.open(V).then(function(c){return c.match(e.request,{ignoreSearch:true})}).then(function(r){return r||fetch(e.request)}))});
