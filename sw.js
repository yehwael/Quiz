// الصفحة نفسها بتيجي من النت الأول (ولو مفيش نت أو بطيء من الجهاز)، وباقي الملفات من الجهاز على طول
var CACHE = 'quiz-v7';
var CDN = ['fonts.googleapis.com', 'fonts.gstatic.com', 'cdnjs.cloudflare.com'];

self.addEventListener('install', function (e) {
  self.skipWaiting();
  e.waitUntil(caches.open(CACHE).then(function (c) { return c.add('./'); }).catch(function () {}));
});
self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (keys) {
    return Promise.all(keys.map(function (k) { return k === CACHE ? null : caches.delete(k); }));
  }).then(function () { return self.clients.claim(); }));
});
self.addEventListener('fetch', function (e) {
  var req = e.request, url = new URL(req.url);
  if (req.method !== 'GET') return; // طلبات البيانات لجوجل مش بتتخزن هنا
  if (url.origin !== self.location.origin && CDN.indexOf(url.hostname) < 0) return;
  var key = req.mode === 'navigate' ? './' : req;
  e.respondWith(caches.open(CACHE).then(function (cache) {
    return cache.match(key).then(function (hit) {
      var fresh = fetch(req.mode === 'navigate' ? req.url : req, req.mode === 'navigate' ? { cache: 'no-cache' } : undefined).then(function (res) {
        if (res.ok || res.type === 'opaque') cache.put(key, res.clone());
        return res;
      });
      if (!hit) return fresh;
      e.waitUntil(fresh.catch(function () {}));
      if (req.mode !== 'navigate') return hit;
      var slow = new Promise(function (done) { setTimeout(function () { done(hit); }, 3000); });
      return Promise.race([fresh.then(function (res) { return res.ok ? res : hit; }, function () { return hit; }), slow]);
    });
  }));
});