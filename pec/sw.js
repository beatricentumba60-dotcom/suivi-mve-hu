/* Service worker de « Prise en charge MVE » : fonctionnement hors connexion.
   Le fichier chiffré pec.enc est toujours demandé au réseau (jamais mis en cache ici).
   Réseau d'abord pour les fichiers de l'application (une nouvelle version est prise dès
   l'ouverture suivante) ; le cache ne sert que sans Internet. */
var VERSION = 'pec-mve-v6'; // v6 : Excel seulement pour les listes à corriger ; v5 : boutons de téléchargement Excel ; v4 : renvoi vers Qualité MVE ; v3 : lieu des décès, même règle que Suivi MVE ; v2 : période « depuis le début de l’épidémie » par zone ; v1 : statut final, issues, soins au CTE et qualité des données
var SHELL = ['../admin-config.js', '../admin.js', './', 'index.html', 'app-pec.js', 'engine-pec.js', '../xlsx.mini.min.js', '../telecharger.js', 'manifest.webmanifest',
  'icons/icon-192.png', 'icons/icon-512.png', 'icons/maskable-512.png', 'icons/apple-touch-icon.png'];
self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(VERSION).then(function (c) {
    // Un fichier absent (admin-config.js…) ne doit pas empêcher l'installation hors ligne
    return Promise.all(SHELL.map(function (u) { return c.add(new Request(u, { cache: 'reload' })).catch(function () { /* facultatif */ }); }));
  }).then(function () { return self.skipWaiting(); }));
});
self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (keys) {
    return Promise.all(keys.filter(function (k) { return k.indexOf('pec-mve-') === 0 && k !== VERSION; }).map(function (k) { return caches.delete(k); }));
  }).then(function () { return self.clients.claim(); }));
});
self.addEventListener('fetch', function (e) {
  var url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== self.location.origin) return;
  if (url.pathname.endsWith('.enc')) return;
  e.respondWith(caches.open(VERSION).then(function (c) {
    return fetch(e.request, { cache: 'no-cache' }).then(function (res) {
      if (res && res.ok) c.put(e.request, res.clone());
      return res;
    }).catch(function () {
      return c.match(e.request, { ignoreSearch: true }).then(function (hit) { return hit || c.match('index.html'); });
    });
  }));
});
