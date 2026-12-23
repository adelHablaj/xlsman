/* ═══════════════════════════════════════════════
   sw.js — fonctionnement hors ligne de l'application installable (Android, Windows)
   Réseau d'abord, copie locale en secours : en ligne on obtient toujours la dernière version,
   hors ligne l'outil reste utilisable. Ne voit jamais les fichiers Excel : ils sont lus
   par le navigateur (FileReader), pas téléchargés.
   ═══════════════════════════════════════════════ */
const CACHE    = 'xlsman-v3';
const FICHIERS = [
  './', './index.html', './styles.css', './app.js', './template.js', './outils.js', './manifest.webmanifest',
  './vendor/xlsx.full.min.js', './vendor/jszip.min.js',
  './icons/icon-192.png', './icons/icon-512.png',
];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FICHIERS)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys()
    .then(cles => Promise.all(cles.filter(k => k !== CACHE).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== location.origin) return;
  e.respondWith(
    fetch(req)
      .then(rep => {
        if (rep.ok) {
          const copie = rep.clone();
          caches.open(CACHE).then(c => c.put(req, copie));
        }
        return rep;
      })
      .catch(() => caches.match(req, { ignoreSearch: true })),
  );
});
