// Keeps the app usable offline. Change the version when you change any file.
const CACHE = 'rajin-baca-v1';
const FILES = ['./', 'index.html', 'app.js', 'manifest.webmanifest', 'icon-180.png', 'icon-192.png', 'icon-512.png', 'vendor/purify.min.js', 'vendor/marked.min.js', 'vendor/katex.min.js', 'vendor/auto-render.min.js', 'vendor/jszip.min.js', 'vendor/mammoth.browser.min.js'];
self.addEventListener('install', e => e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES)).then(() => self.skipWaiting())));
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('rajin-baca-') && k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim())));
self.addEventListener('fetch', e => { if (e.request.method === 'GET') e.respondWith(caches.match(e.request, {ignoreSearch:true}).then(r => r || fetch(e.request))); });
