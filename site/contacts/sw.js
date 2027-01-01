/* Service worker de « Contacts MVE » : fonctionnement hors connexion.
   Le fichier chiffré contacts.enc est toujours demandé au réseau (jamais mis en cache ici).
   v2 : réseau d'abord pour les fichiers de l'application (une nouvelle version est prise
   dès l'ouverture suivante) ; le cache ne sert que sans Internet. */
var VERSION = 'contacts-mve-v12'; // v12 : Excel seulement pour les listes à corriger ; v11 : boutons de téléchargement Excel ; v10 : écart avec le DHIS2, contacts créés sous un autre type ; v9 : dernier contact postérieur à l’enregistrement = suivi jusqu’à J21 du dernier contact ; v8 : libellé « Depuis le premier contact listé » ; v7 : période « depuis le début de l’épidémie » par zone ; v6 : lien « Prise en charge MVE » ; v5 : taux de suivi et contacts non vus selon la période du filtre
var SHELL = ['../admin.js', './', 'index.html', 'app-contacts.js', 'engine-contacts.js', '../xlsx.mini.min.js', '../telecharger.js', 'manifest.webmanifest',
  'icons/icon-192.png', 'icons/icon-512.png', 'icons/maskable-512.png', 'icons/apple-touch-icon.png'];
self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(VERSION).then(function (c) {
    return c.addAll(SHELL.map(function (u) { return new Request(u, { cache: 'reload' }); }));
  }).then(function () { return self.skipWaiting(); }));
});
self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (keys) {
    return Promise.all(keys.filter(function (k) { return k.indexOf('contacts-mve-') === 0 && k !== VERSION; }).map(function (k) { return caches.delete(k); }));
  }).then(function () { return self.clients.claim(); }));
});
self.addEventListener('fetch', function (e) {
  var url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== self.location.origin) return;
  if (url.pathname.endsWith('.enc')) return;
  if (url.pathname.indexOf('/bureau/') === 0) return; // programme d'ordinateur : classeurs toujours relus
  e.respondWith(caches.open(VERSION).then(function (c) {
    return fetch(e.request, { cache: 'no-cache' }).then(function (res) {
      if (res && res.ok) c.put(e.request, res.clone());
      return res;
    }).catch(function () {
      return c.match(e.request, { ignoreSearch: true }).then(function (hit) { return hit || c.match('index.html'); });
    });
  }));
});
