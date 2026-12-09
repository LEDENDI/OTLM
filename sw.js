// Cache hors ligne. Changer VERSION à chaque mise à jour de l'appli.
const VERSION = 'oltm-18';
const FILES = ['./', 'index.html', 'style.css', 'logic.js', 'excel.js', 'templates.js', 'sync.js', 'config.js', 'vendor/supabase.js', 'auth.js', 'app.js', 'vendor/exceljs.min.js', 'vendor/facture-modele.xlsx',
  'manifest.webmanifest', 'icon-180.png', 'icon-192.png', 'icon-512.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(VERSION).then(c => c.addAll(FILES))); self.skipWaiting(); });
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== VERSION).map(k => caches.delete(k)))));
  self.clients.claim();
});
// Réseau d'abord (pour récupérer les mises à jour), cache si hors ligne.
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET' || new URL(e.request.url).origin !== location.origin) return;
  e.respondWith(fetch(e.request, { cache: 'no-store' }).then(r => {
    const copy = r.clone(); caches.open(VERSION).then(c => c.put(e.request, copy)); return r;
  }).catch(() => caches.match(e.request, { ignoreSearch: true })));
});
