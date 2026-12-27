// Chạy không mạng: giữ sẵn giao diện + dữ liệu đã mã hoá. Có mạng thì lấy bản mới, mất mạng dùng bản đã giữ.
var BAN = 'nhap-can-v2';
var TEP = ['./', 'index.html', 'xuat_excel.js', 'manifest.webmanifest', 'du_lieu.enc.json', 'icon-180.png', 'icon-192.png', 'icon-512.png'];
self.addEventListener('install', function (e) { e.waitUntil(caches.open(BAN).then(function (c) { return c.addAll(TEP); }).then(function () { return self.skipWaiting(); })); });
self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (ks) { return Promise.all(ks.filter(function (k) { return k !== BAN; }).map(function (k) { return caches.delete(k); })); }).then(function () { return self.clients.claim(); }));
});
self.addEventListener('fetch', function (e) {
  if (e.request.method !== 'GET') return;
  e.respondWith(fetch(e.request).then(function (r) {
    if (r && r.ok && new URL(e.request.url).origin === location.origin) { var b = r.clone(); caches.open(BAN).then(function (c) { c.put(e.request, b); }); }
    return r;
  }).catch(function () { return caches.match(e.request, { ignoreSearch: true }).then(function (m) { return m || caches.match('index.html'); }); }));
});
