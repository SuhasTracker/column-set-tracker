// Offline shell. Change VERSION whenever any file changes, so devices pick up the update.
const VERSION = 'cst-1.0.0';
const FILES = ['./', 'index.html', 'manifest.json', 'css/app.css', 'js/app.js', 'js/db.js', 'js/util.js', 'js/logic.js', 'js/sample.js', 'js/xlsx.js', 'js/reports.js',
  'vendor/fflate.js', 'vendor/jspdf.js', 'vendor/autotable.js', 'icons/icon-192.png', 'icons/icon-512.png', 'icons/icon-maskable-512.png', 'icons/apple-touch-icon.png'];
self.addEventListener('install', e => e.waitUntil(caches.open(VERSION).then(c => c.addAll(FILES.map(f => new Request(f, { cache: 'reload' }))))));
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('cst-') && k !== VERSION).map(k => caches.delete(k)))).then(() => self.clients.claim())));
self.addEventListener('message', e => { if (e.data === 'update') self.skipWaiting(); });
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET' || new URL(e.request.url).origin !== location.origin) return;
  e.respondWith(caches.open(VERSION).then(async c => (await c.match(e.request, { ignoreSearch: true })) || (e.request.mode === 'navigate' && await c.match('index.html')) || fetch(e.request)));
});
