/* Service worker : fonctionnement hors connexion + réception de fichiers partagés.
   Aucune donnée n'est envoyée sur Internet : le fichier partagé est gardé
   dans le cache local du téléphone le temps que l'application le lise. */
var VERSION = 'suivi-mve-v68'; // v68 : Excel seulement pour les listes à corriger ; v67 : boutons de téléchargement Excel ; v66 : cas confirmés comptés à la date d’analyse (première analyse positive), alertes à la date de notification, sans les heures ; v64 : tuile « Décès communautaires confirmés (DHIS2) » retirée ; v63 : décès à compléter déplacés vers Qualité MVE ; v62 : Prise en charge, même règle pour les décès ; v61 : lieu des décès confirmés (communautaires, après admission, à préciser) ; v60 : échantillons reçus et analysés = fiches du laboratoire, comme DHIS2 ; v59 : Chaînes, intervalle sériel ; v58 : cas confirmés comptés au lieu d’enregistrement du patient ; v57 : Contacts, écart avec le DHIS2 et contacts créés sous un autre type ; v56 : Contacts, dernier contact postérieur à l’enregistrement ; v55 : Contacts, libellé « Depuis le premier contact listé » ; v54 : alertes lues directement dans les dossiers, sans les tables d’analyse ; v53 : « Toute l’épidémie » = première alerte notifiée → date de référence ; v52 : tous les changements signalés, contacts compris ; v51 : décès des contacts ; v50 : e-mail à chaque suppression, décès ; v49 : numéros des alertes supprimées ; v48 : numéros des contacts supprimés ; v47 : lieu des contacts supprimés ; v46 : durée de conservation et export des changements ; v45 : changements dans DHIS2 (onglet « Fiches ») ; v44 : fiches non comptées dans la Synthèse ; v40 : transferts entre zones et aires de santé (onglet « Fiches ») ; v39 : un code de l’onglet « Fiches » = un seul appareil ; v38 : onglet « Fiches » ouvert par un code personnel, révocable ; v37 : onglet « Fiches » (synthèse d’un cas confirmé, téléchargeable en Word) ; v35 : pyramide des décès par âge et sexe (onglet Courbes) ; v34 : « Toute l’épidémie » = début de l’épidémie dans la zone → date de référence ; v33 : lien « Prise en charge MVE » ; v32 : onglet « CREC » (rapports des relais communautaires) ; v31 : onglet « Centrale d'alertes » (alertes en temps réel, attentes, aires silencieuses, décès non prélevés) ; v30 : sans points rouges (hôpitaux) ; v29 : sans points noirs (CS/postes, repères) ; v28 : pays-voisins.json déposé aussi sur GitHub ; v27 : zones voisines sans contour, noms gardés ; v26 : carte au style « planche » (zones voisines claires, noms placés, FOSA, échelle) ; v25 : zones voisines sans contour ni grisé ; v24 : noms des pays frontaliers sans contour ; v23 : pays frontaliers sur la carte ; v22 : noms des aires et zones voisines sur la carte ; v21 : dernier cas confirmé par date de confirmation ; v20 : synthèse Rt avec la transmission actuelle ; v15 : onglet Carte (propagation, foyers) ; v14 : population 2026 (classeur) ; v13 : carte des aires et aires actives (carte.js) ; v12 : axe du graphique « Cas par semaine de notification » ; v11 : décès confirmés et non-cas alignés sur DHIS2 ; v8 : lien « Qualité Contacts » ; v7 : lien « Contacts » ; v5 : réseau d'abord (nouvelle version prise dès l'ouverture), cache seulement hors ligne
var SHELL = ['admin.js', './', 'index.html', 'app.js', 'engine.js', 'carte.js', 'tendance.js', 'centrale.js', 'crec.js', 'fiche-cas.js', 'xlsx.mini.min.js', 'telecharger.js', 'manifest.webmanifest',
  'icons/icon-192.png', 'icons/icon-512.png', 'icons/maskable-512.png', 'icons/apple-touch-icon.png'];

self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(VERSION).then(function (c) {
    return c.addAll(SHELL.map(function (u) { return new Request(u, { cache: 'reload' }); }));
  }).then(function () { return self.skipWaiting(); }));
});

self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (keys) {
    return Promise.all(keys.filter(function (k) { return k.indexOf('suivi-mve-') === 0 && k !== VERSION; })
      .map(function (k) { return caches.delete(k); }));
  }).then(function () { return self.clients.claim(); }));
});

self.addEventListener('fetch', function (e) {
  var url = new URL(e.request.url);
  if (e.request.method === 'POST' && url.pathname.endsWith('/partage')) {
    e.respondWith((async function () {
      try {
        var form = await e.request.formData();
        var file = form.get('fichier');
        if (file) {
          var cache = await caches.open('partage');
          await cache.put('fichier-partage', new Response(file, { headers: { 'X-Nom': encodeURIComponent(file.name || 'fichier.xlsx') } }));
        }
      } catch (err) { /* l'application affichera l'absence de fichier */ }
      return Response.redirect('./?partage=1', 303);
    })());
    return;
  }
  if (e.request.method !== 'GET' || url.origin !== self.location.origin) return;
  if (url.pathname.endsWith('.enc')) return; // données chiffrées : toujours depuis le réseau
  if (url.pathname.indexOf('/bureau/') === 0) return; // programme d'ordinateur : classeurs toujours relus
  if (url.pathname.indexOf('/qualite/') >= 0) return; // application Qualité : son propre service worker
  if (url.pathname.indexOf('/vaccination/') >= 0) return; // application Vaccination : son propre service worker
  if (url.pathname.indexOf('/contacts/') >= 0) return; // application Contacts : son propre service worker
  if (url.pathname.indexOf('/qualite-contacts/') >= 0) return; // application Qualité Contacts : son propre service worker
  if (url.pathname.indexOf('/chaines/') >= 0) return; // application Chaînes de transmission : son propre service worker
  if (url.pathname.indexOf('/pec/') >= 0) return; // application Prise en charge : son propre service worker
  e.respondWith(fetch(e.request, { cache: 'no-cache' }).then(function (res) {
    if (res && res.ok) { var copy = res.clone(); caches.open(VERSION).then(function (c) { c.put(e.request, copy); }); }
    return res;
  }).catch(function () {
    return caches.match(e.request, { ignoreSearch: true }).then(function (hit) { return hit || caches.match('index.html'); });
  }));
});
