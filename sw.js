/* sw.js — aset statis saja. Permintaan ke Google Apps Script tidak pernah disimpan di sini.
 * Naikkan VERSI setiap kali berkas frontend berubah. */
var VERSI = 'qis-one-2.1.0';
var INTI = ['./', './index.html', './manifest.json', './css/app.css?v=2.1.0', './css/inter.woff2', './img/ikon-192.png'].concat(['config', 'ikon', 'vendor/qrcode', 'inti', 'ui', 'cetak', 'dok', 'hal-utama', 'hal-master', 'hal-jual', 'hal-project', 'hal-pasok', 'hal-produksi', 'hal-mutu', 'hal-uang', 'hal-gl', 'hal-sdm', 'hal-umum', 'hal-laporan', 'hal-sistem', 'pabrik', 'app'].map(function (f) { return './js/' + f + '.js?v=2.1.0'; }), ['./js/vendor/jsQR.js?v=2.1.0']);
self.addEventListener('install', function (e) { e.waitUntil(caches.open(VERSI).then(function (c) { return c.addAll(INTI.map(function (u) { return new Request(u, { cache: 'reload' }); })); })); });
self.addEventListener('activate', function (e) { e.waitUntil(caches.keys().then(function (k) { return Promise.all(k.map(function (n) { return n.indexOf('qis-one-') === 0 && n !== VERSI ? caches.delete(n) : null; })); }).then(function () { return self.clients.claim(); })); });
self.addEventListener('message', function (e) { if (e.data === 'pakai') self.skipWaiting(); });
self.addEventListener('fetch', function (e) {
  var r = e.request, u = new URL(r.url); if (r.method !== 'GET' || u.origin !== self.location.origin) return;
  if (/\/js\/config\.js$/.test(u.pathname) || r.mode === 'navigate') {              /* halaman & config: jaringan dulu, simpanan saat offline */
    e.respondWith(fetch(r).then(function (x) { if (x.ok) { var s = x.clone(); caches.open(VERSI).then(function (c) { c.put(r.mode === 'navigate' ? './index.html' : r, s); }); } return x; }).catch(function () { return caches.match(r.mode === 'navigate' ? './index.html' : r, { ignoreSearch: r.mode !== 'navigate' }); })); return;
  }
  e.respondWith(caches.match(r).then(function (h) { return h || fetch(r).then(function (x) { if (x.ok && !/\/demo\//.test(u.pathname)) { var s = x.clone(); caches.open(VERSI).then(function (c) { c.put(r, s); }); } return x; }); }));
});
