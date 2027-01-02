/* Onglet « CREC » de Suivi MVE : analyse des rapports des relais communautaires.
   Source : programme DHIS2 « MVE - CREC - Rapportage Relais communautaires » (yrFQvqpZ2Km), programme
   d'événements sans inscription, un rapport par aire de santé, date et axe/village. Lu en temps réel
   dans l'API tracker par le programme de l'ordinateur (payload.crec). Aucune donnée de personne :
   seulement des nombres agrégés (ménages, personnes sensibilisées, causeries, alertes, feedbacks, incidents).
   Calculs purs (sans affichage), utilisables aussi dans Node.js pour les tests. */
(function (root) {
  'use strict';

  var EPOCH = Date.UTC(1899, 11, 30);
  // Seuils des contrôles (à adapter avec la commission CREC)
  var SEUILS = {
    silence: 7,               // aire « silencieuse » : aucun rapport depuis 7 jours ou plus
    saisieTardive: 7,         // rapport saisi dans DHIS2 plus de 7 jours après sa date (ponctualité, pas une anomalie à corriger)
    masseParRapport: 5000,    // personnes touchées par la sensibilisation de masse dans un seul rapport
    masseParSeance: 1500,     // personnes par séance de sensibilisation de masse
    vadParMenage: 15,         // personnes sensibilisées par ménage visité
    parCauserie: 60           // participants par causerie éducative
  };
  // Variables numériques du formulaire (ordre des colonnes publiées)
  var NUM = ['men', 'vadF', 'vadH', 'cauN', 'cauF', 'cauH', 'masN', 'masP', 'al', 'fb', 'fbR', 'inc', 'incR'];
  var LIB = {
    men: 'Ménages visités', vadF: 'VAD – femmes', vadH: 'VAD – hommes', cauN: 'Causeries (nombre)', cauF: 'Causeries – femmes',
    cauH: 'Causeries – hommes', masN: 'Sensibilisation de masse (séances)', masP: 'Sensibilisation de masse (personnes)',
    al: 'Alertes communautaires', fb: 'Feedbacks', fbR: 'Feedbacks résolus 48 h', inc: 'Incidents', incR: 'Incidents résolus 48 h'
  };
  // Contrôles de qualité : code → libellé (tableau récapitulatif)
  var CONTROLES = [
    ['doublon', 'Doublons : rapports identiques (même aire, date, axe/village et nombres)'],
    ['memeJour', 'Plusieurs rapports le même jour, même aire et même axe/village (nombres différents)'],
    ['vide', 'Rapports vides'],
    ['champs', 'Rapports avec des champs vides'],
    ['jour', 'Jour de la semaine différent de la date'],
    ['futur', 'Date du rapport dans le futur'],
    ['fb', 'Feedbacks résolus > feedbacks reçus'],
    ['inc', 'Incidents résolus > incidents signalés'],
    ['vadMen', 'VAD : ménages absents ou plus de ' + SEUILS.vadParMenage + ' personnes par ménage'],
    ['cau', 'Causeries : nombre absent ou plus de ' + SEUILS.parCauserie + ' participants par causerie'],
    ['masse', 'Masse : séance absente, plus de ' + SEUILS.masseParSeance + ' personnes par séance ou plus de ' + SEUILS.masseParRapport + ' par rapport']
  ];
  var JOURS = ['Dimanche', 'Lundi', 'Mardi', 'Mercredi', 'Jeudi', 'Vendredi', 'Samedi'];

  function norm(s) {
    return String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toLowerCase();
  }
  function eq(a, b) { return norm(a) === norm(b); }
  function jourSem(s) { return new Date(EPOCH + s * 864e5).getUTCDay(); } // 0 = dimanche
  function lundi(s) { return s - ((jourSem(s) + 6) % 7); }
  function nb(v) { return v || 0; }
  function ratio(a, b) { return b ? a / b : null; }

  /* Rapports publiés → objets */
  function rapports(crec) {
    if (!crec || !crec.lignes) return [];
    var cols = crec.colonnes || [], ix = {};
    cols.forEach(function (c, i) { ix[c] = i; });
    return crec.lignes.map(function (l) {
      var o = { id: l[ix.id], d: l[ix.d], s: l[ix.s], z: l[ix.z], a: l[ix.a], v: l[ix.v], js: l[ix.js], manque: 0 };
      NUM.forEach(function (k) {
        var x = l[ix[k]];
        o[k] = x == null || x === '' || isNaN(+x) ? null : +x;
        if (o[k] == null) o.manque++;
      });
      return o;
    }).filter(function (o) { return o.d != null; });
  }

  /* Contrôles de qualité d'un rapport → liste de problèmes (texte court) */
  function controler(r, tous, S, maintenant) {
    var p = [];
    var vad = nb(r.vadF) + nb(r.vadH), cau = nb(r.cauF) + nb(r.cauH);
    if (r.manque === NUM.length) p.push(['vide', 'Rapport vide (aucun nombre saisi)']);
    else if (r.manque) p.push(['champs', r.manque + ' champ' + (r.manque > 1 ? 's' : '') + ' vide' + (r.manque > 1 ? 's' : '')]);
    if (r.js && JOURS[jourSem(r.d)] !== r.js) p.push(['jour', 'Jour « ' + r.js + ' » ≠ date (' + JOURS[jourSem(r.d)].toLowerCase() + ')']);
    if (maintenant != null && r.d > Math.floor(maintenant)) p.push(['futur', 'Date du rapport dans le futur']);
    if (r.fbR != null && r.fb != null && r.fbR > r.fb) p.push(['fb', 'Feedbacks résolus (' + r.fbR + ') > reçus (' + r.fb + ')']);
    if (r.incR != null && r.inc != null && r.incR > r.inc) p.push(['inc', 'Incidents résolus (' + r.incR + ') > signalés (' + r.inc + ')']);
    if (vad > 0 && !r.men) p.push(['vadMen', 'Personnes sensibilisées en VAD sans ménage visité']);
    else if (r.men && vad / r.men > S.vadParMenage) p.push(['vadMen', Math.round(vad / r.men) + ' personnes par ménage visité']);
    if (cau > 0 && !r.cauN) p.push(['cau', 'Participants aux causeries sans causerie']);
    else if (r.cauN && cau / r.cauN > S.parCauserie) p.push(['cau', Math.round(cau / r.cauN) + ' participants par causerie']);
    if (r.masP > 0 && !r.masN) p.push(['masse', 'Personnes touchées (masse) sans séance']);
    else if (r.masP > S.masseParRapport) p.push(['masse', 'Sensibilisation de masse : ' + r.masP.toLocaleString('fr-FR') + ' personnes']);
    else if (r.masN && r.masP / r.masN > S.masseParSeance) p.push(['masse', Math.round(r.masP / r.masN).toLocaleString('fr-FR') + ' personnes par séance de masse']);
    if (r.doublon) p.push(['doublon', 'Doublon : rapport identique à un autre (même aire, date et axe/village)']);
    else if (r.memeJour) p.push(['memeJour', r.memeJour + ' rapports le même jour pour la même aire et le même axe/village']);
    return p;
  }

  function vide() {
    var o = { rapports: 0, jours: {}, aires: {} };
    NUM.forEach(function (k) { o[k] = 0; });
    return o;
  }
  function ajouter(o, r) {
    o.rapports++;
    o.jours[r.d] = 1;
    if (r.a) o.aires[norm(r.a)] = 1;
    NUM.forEach(function (k) { o[k] += nb(r[k]); });
    return o;
  }
  function finir(o) {
    o.nJours = Object.keys(o.jours).length; o.nAires = Object.keys(o.aires).length;
    o.vad = o.vadF + o.vadH; o.cau = o.cauF + o.cauH;
    o.touches = o.vad + o.cau + o.masP;
    o.pFemmes = ratio(o.vadF + o.cauF, o.vad + o.cau);
    o.pFb = ratio(o.fbR, o.fb); o.pInc = ratio(o.incR, o.inc);
    o.parMenage = ratio(o.vad, o.men); o.parCauserie = ratio(o.cau, o.cauN);
    delete o.jours; delete o.aires;
    return o;
  }

  /* opt = { zone, aire, debut, fin, ref, maintenant,
             zones: [toutes les zones], airesParZone: { normZone: [noms des aires] } (fond de carte),
             alertes: [{ n, zone, aire }] (surveillance, pour comparaison), seuils } */
  function calculer(crec, opt) {
    var S = Object.assign({}, SEUILS, opt.seuils || {});
    var tous = rapports(crec);
    // Plusieurs rapports pour la même aire, la même date et le même axe/village :
    // « doublon » si tous les nombres sont identiques, sinon « même jour » (deux relais ? correction ressaisie ?)
    var grp = {};
    tous.forEach(function (r) { var k = norm(r.a) + '|' + r.d + '|' + norm(r.v); (grp[k] = grp[k] || []).push(r); });
    Object.keys(grp).forEach(function (k) {
      var g = grp[k]; if (g.length < 2) return;
      var sig = function (r) { return NUM.map(function (c) { return r[c]; }).join('|'); };
      g.forEach(function (r) {
        var ident = g.some(function (o) { return o !== r && sig(o) === sig(r); });
        if (ident) r.doublon = true; else r.memeJour = g.length;
      });
    });
    var ref = opt.ref, debut = opt.debut, fin = opt.fin;
    var geo = function (z, a) { return (!opt.zone || eq(z, opt.zone)) && (!opt.aire || eq(a, opt.aire)); };
    var dansGeo = tous.filter(function (r) { return geo(r.z, r.a); });
    var per = dansGeo.filter(function (r) { return r.d >= debut && r.d <= fin; });
    var alertes = (opt.alertes || []).filter(function (x) { return x.n != null && geo(x.zone, x.aire); });
    var alPer = alertes.filter(function (x) { var d = Math.floor(x.n); return d >= debut && d <= fin; });

    // Indicateurs de la période
    var k = finir(per.reduce(ajouter, vide()));
    k.alertesSurv = alPer.length;
    k.rapports7 = dansGeo.filter(function (r) { return r.d > ref - 7 && r.d <= ref; }).length;
    k.dernier = null;
    dansGeo.forEach(function (r) { if (r.d <= ref && (k.dernier == null || r.d > k.dernier)) k.dernier = r.d; });
    k.joursSans = k.dernier == null ? null : ref - k.dernier;
    var delais = per.filter(function (r) { return r.s != null; }).map(function (r) { return Math.max(0, r.s - r.d); }).sort(function (a, b) { return a - b; });
    k.delaiMedian = delais.length ? delais[Math.floor((delais.length - 1) / 2)] : null;
    k.pTardifs = ratio(delais.filter(function (x) { return x > S.saisieTardive; }).length, delais.length);

    // Aires attendues (fond de carte) pour la complétude géographique
    var APZ = opt.airesParZone || {};
    var airesAttendues = function (z) {
      var l = APZ[norm(z)];
      if (l && l.length) return l.slice();
      var s = {}; tous.forEach(function (r) { if (eq(r.z, z) && r.a) s[r.a] = 1; });
      return Object.keys(s);
    };
    if (opt.aire) k.airesTot = 1;
    else if (opt.zone) k.airesTot = airesAttendues(opt.zone).length || null;
    else {
      var t = 0; (opt.zones || []).forEach(function (z) { t += (APZ[norm(z)] || []).length; });
      k.airesTot = t || null;
    }
    k.pAires = ratio(k.nAires, k.airesTot);

    // Par semaine (lundi–dimanche), de la première semaine avec un rapport à la semaine de fin
    var finS = Math.min(fin, Math.max(ref, debut));
    var premier = per.length ? Math.min.apply(null, per.map(function (r) { return r.d; })) : null;
    var semaines = [];
    if (premier != null) {
      var idx = {};
      for (var w = lundi(Math.max(debut, premier)); w <= finS; w += 7) { idx[w] = semaines.length; semaines.push(Object.assign(vide(), { semaine: w, alertesSurv: 0 })); }
      per.forEach(function (r) { var i = idx[lundi(r.d)]; if (i != null) ajouter(semaines[i], r); });
      alPer.forEach(function (x) { var i = idx[lundi(Math.floor(x.n))]; if (i != null) semaines[i].alertesSurv++; });
      semaines = semaines.map(finir);
    }

    // Par lieu : zones (sans filtre zone) ou aires de la zone choisie
    var parAire = !!opt.zone;
    var noms = [];
    if (parAire) {
      var s0 = {};
      airesAttendues(opt.zone).concat(tous.filter(function (r) { return eq(r.z, opt.zone); }).map(function (r) { return r.a; }))
        .forEach(function (a) { if (a && !s0[norm(a)]) { s0[norm(a)] = 1; noms.push(a); } });
    } else {
      var s1 = {};
      (opt.zones || []).concat(tous.map(function (r) { return r.z; })).forEach(function (z) { if (z && !s1[norm(z)]) { s1[norm(z)] = 1; noms.push(z); } });
    }
    var lieux = noms.map(function (nom) {
      var de = function (r) { return parAire ? eq(r.z, opt.zone) && eq(r.a, nom) : eq(r.z, nom); };
      var hist = tous.filter(de);
      var o = finir(hist.filter(function (r) { return r.d >= debut && r.d <= fin; }).reduce(ajouter, vide()));
      o.lieu = nom;
      o.alertesSurv = (opt.alertes || []).filter(function (x) {
        var d = x.n == null ? null : Math.floor(x.n);
        return d != null && d >= debut && d <= fin && (parAire ? eq(x.zone, opt.zone) && eq(x.aire, nom) : eq(x.zone, nom));
      }).length;
      o.dernier = null;
      hist.forEach(function (r) { if (r.d <= ref && (o.dernier == null || r.d > o.dernier)) o.dernier = r.d; });
      o.sans = o.dernier == null ? null : ref - o.dernier;
      o.jamais = !hist.length;
      if (!parAire) { o.airesTot = (APZ[norm(nom)] || []).length || null; o.pAires = ratio(o.nAires, o.airesTot); }
      return o;
    });
    lieux.sort(function (a, b) {
      return (b.rapports - a.rapports) || ((a.jamais ? 1 : 0) - (b.jamais ? 1 : 0)) || a.lieu.localeCompare(b.lieu, 'fr');
    });
    // Aires silencieuses (zone choisie) : aucun rapport depuis S.silence jours, ou jamais
    var silencieuses = parAire ? lieux.filter(function (l) { return l.sans == null || l.sans >= S.silence; })
      .sort(function (a, b) { return (a.sans == null ? -1 : 0) - (b.sans == null ? -1 : 0) || (b.sans || 0) - (a.sans || 0) || a.lieu.localeCompare(b.lieu, 'fr'); }) : [];
    // Zones sans aucun rapport CREC (vue de la province)
    var zonesSans = parAire ? [] : lieux.filter(function (l) { return l.jamais; }).map(function (l) { return l.lieu; });

    // Qualité des rapports de la période
    var controles = {}, aVerifier = [];
    per.forEach(function (r) {
      var p = controler(r, tous, S, opt.maintenant);
      if (p.length) aVerifier.push({ r: r, pbs: p.map(function (x) { return x[1]; }) });
      p.forEach(function (x) { controles[x[0]] = (controles[x[0]] || 0) + 1; });
    });
    aVerifier.sort(function (x, y) { return y.r.d - x.r.d || String(x.r.a).localeCompare(String(y.r.a), 'fr'); });
    k.sansAnomalie = per.length - aVerifier.length;
    k.pSansAnomalie = ratio(k.sansAnomalie, per.length);

    return {
      source: { extrait: crec && crec.extrait, debut: crec && crec.debut, total: tous.length, url: crec && crec.url },
      k: k, semaines: semaines, lieux: lieux, parAire: parAire, silencieuses: silencieuses, zonesSans: zonesSans,
      aVerifier: aVerifier, controles: controles, seuils: S, vide: !tous.length
    };
  }

  var api = { calculer: calculer, rapports: rapports, controler: controler, SEUILS: SEUILS, CONTROLES: CONTROLES, NUM: NUM, LIB: LIB, lundi: lundi };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.MVECrec = api;
})(this);
