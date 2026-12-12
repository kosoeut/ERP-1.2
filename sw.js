const CACHE_NAME = 'smartbiz-erp-v1.2';
const ASSETS = [
  './', './index.html', './manifest.json',
  './css/style.css', './css/print.css',
  './js/app.js', './js/config/firebase-config.js',
  './js/core/auth.js', './js/core/audit.js', './js/core/backup.js',
  './js/core/barcode.js', './js/core/db.js', './js/core/excel.js',
  './js/core/fifo.js', './js/core/i18n.js', './js/core/scanner.js', './js/core/utils.js',
  './js/modules/settings.js', './js/modules/inventory.js', './js/modules/bom.js',
  './js/modules/purchases.js', './js/modules/sales.js', './js/modules/consignment.js',
  './js/modules/deliveries.js', './js/modules/accounts.js', './js/modules/reports.js'
];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE_NAME).then((c) => c.addAll(ASSETS)));
  self.skipWaiting();
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys().then((keys) => Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k))))
  );
  self.clients.claim();
});

self.addEventListener('fetch', (e) => {
  if (e.request.method !== 'GET') return;
  e.respondWith(fetch(e.request).catch(() => caches.match(e.request)));
});