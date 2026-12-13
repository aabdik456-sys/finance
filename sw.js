/* Caches only the app shell (code, styles, icons) so it opens fast. Your financial data is never cached here. */
var CACHE = 'payday-shell-v3';
var SHELL = ['./', 'index.html', 'css/style.css', 'js/config.js', 'js/model.js', 'js/charts.js', 'js/demo.js', 'js/auth.js', 'js/workbook.js', 'js/lock.js', 'js/write.js', 'js/edit.js', 'js/app.js', 'manifest.webmanifest', 'icons/icon.svg'];
self.addEventListener('install', function (e) { e.waitUntil(caches.open(CACHE).then(function (c) { return c.addAll(SHELL); }).then(function () { return self.skipWaiting(); })); });
self.addEventListener('activate', function (e) { e.waitUntil(caches.keys().then(function (ks) { return Promise.all(ks.filter(function (k) { return k !== CACHE; }).map(function (k) { return caches.delete(k); })); }).then(function () { return self.clients.claim(); })); });
self.addEventListener('fetch', function (e) {
  var u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;           // Microsoft, Graph and fonts go straight to the network
  e.respondWith(fetch(e.request).then(function (r) { var copy = r.clone(); caches.open(CACHE).then(function (c) { c.put(e.request, copy); }); return r; }).catch(function () { return caches.match(e.request); }));
});
