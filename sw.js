/* Робота без інтернету. Змінюйте VERSION з кожним оновленням файлів. */
const VERSION = 'oblik-1.4.0';
const FILES = ['./', 'index.html', 'style.css', 'fflate.js', 'core.js', 'excel.js', 'store.js', 'app.js', 'manifest.webmanifest', 'fonts/onest-cyrillic.woff2', 'fonts/onest-latin.woff2', 'icons/icon-192.png', 'icons/icon-512.png', 'icons/apple-180.png'];
self.addEventListener('install', e => e.waitUntil(caches.open(VERSION).then(c => c.addAll(FILES.map(f => new Request(f, { cache: 'reload' }))))));
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(k => Promise.all(k.filter(n => n.startsWith('oblik-') && n !== VERSION).map(n => caches.delete(n)))).then(() => self.clients.claim())));
self.addEventListener('message', e => { if (e.data === 'update') self.skipWaiting(); });
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  e.respondWith(caches.open(VERSION).then(async c => (await c.match(e.request.mode === 'navigate' ? './' : e.request, { ignoreSearch: true })) || fetch(e.request)));
});
