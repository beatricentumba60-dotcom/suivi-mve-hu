/* Onglet « Centrale d'alertes » de Suivi MVE.
   Source 1 (préférée) : alertes récentes lues en temps réel dans l'API tracker de DHIS2 par le programme
   de l'ordinateur (payload.centrale), avec l'heure de réception de chaque alerte sur le serveur.
   Source 2 (repli) : la liste Suivi (API d'analyse DHIS2), sans heure de réception et moins récente.
   Aucun nom de patient : ID alerte, aire, dates, nature, conclusion, prélèvement, classification. */
(function (root) {
  'use strict';

  // Délais cibles (heures), à adapter avec la coordination de la riposte
  var CIBLES = { invest: 24, prel: 24, res: 48, deces: 24 };
  var EPOCH = Date.UTC(1899, 11, 30);

  function norm(s) {
    return String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toLowerCase();
  }
  function maintenant() { var d = new Date(); return (d.getTime() - d.getTimezoneOffset() * 60000 - EPOCH) / 864e5; }
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function fmt(s, heure) {
    if (s == null) return '–';
    var d = new Date(EPOCH + Math.round(s * 1440) * 60000);
    var t = pad(d.getUTCDate()) + '/' + pad(d.getUTCMonth() + 1);
    return heure ? t + ' ' + pad(d.getUTCHours()) + 'h' + pad(d.getUTCMinutes()) : t + '/' + d.getUTCFullYear();
  }

  /* Étape de traitement d'une alerte */
  var ETAPES = {
    invest: ['À investiguer', 'bad'], prel: ['À prélever', 'bad'], res: ['Résultat attendu', 'warn'], classer: ['À classer', 'warn'],
    conf: ['Confirmé', 'bad'], prob: ['Probable', 'warn'], noncas: ['Non-cas', 'ok'], inval: ['Invalidée', 'ok']
  };
  function etape(a) {
    var cl = norm(a.cl), co = norm(a.co);
    if (cl.indexOf('confirm') >= 0) return 'conf';
    if (cl.indexOf('probable') >= 0) return 'prob';
    if (cl.indexOf('non cas') >= 0 || cl.indexOf('non-cas') >= 0) return 'noncas';
    if (co.indexOf('invalid') >= 0) return 'inval';
    if (co.indexOf('valid') < 0) return 'invest';
    if (a.pr == null) return 'prel';
    if (a.an == null) return 'res';
    return 'classer';
  }

  /* Liste unifiée des alertes */
  function alertes(data) {
    var C = data.centrale;
    if (C && C.lignes) {
      return { tempsReel: true, extrait: C.extrait, jours: C.jours, liste: C.lignes.map(function (l) {
        return { id: l.id, z: l.z, a: l.a, r: l.r, n: l.n, nat: l.nat, co: l.co, cl: l.cl, st: l.st, dd: l.dd, pr: l.pr, an: l.an, heure: l.r != null };
      }) };
    }
    return { tempsReel: false, extrait: data.extrait, jours: null, liste: data.rows.filter(function (r) { return !r.b; }).map(function (r) {
      return { id: r.id, z: r.zone, a: r.aire, r: null, n: r.n, nat: r.nat, co: r.co, cl: r.cl, st: r.st, dd: r.dd, pr: r.pr, an: r.an, heure: false };
    }) };
  }

  /* opt = { zone, aire, aires: [noms des aires de la zone], fenetre (jours), silence (jours), avant (série) } */
  function calculer(data, opt) {
    var S = alertes(data), now = maintenant(), jour = Math.floor(now);
    var geo = function (a) { return (!opt.zone ? a.z != null : norm(a.z) === norm(opt.zone)) && (!opt.aire || norm(a.a) === norm(opt.aire)); };
    var t = function (a) { return a.r != null ? a.r : a.n; };
    var liste = S.liste.filter(function (a) { return geo(a) && t(a) != null; });
    liste.forEach(function (a) {
      a.t = t(a); a.e = etape(a); a.deces = norm(a.nat).indexOf('deces') >= 0;
      a.h = a.heure ? Math.max(0, (now - a.t) * 24) : Math.max(0, (jour - Math.floor(a.t)) * 24);
      a.nouv = opt.avant != null && a.r != null && a.r > opt.avant;
    });
    var fen = liste.filter(function (a) { return a.t >= now - opt.fenetre; });
    fen.sort(function (x, y) { return y.t - x.t; });
    var dans = function (a, h) { return a.heure ? a.h < h : (jour - Math.floor(a.t)) * 24 < h; };

    var invest = fen.filter(function (a) { return a.e === 'invest'; });
    var prel = fen.filter(function (a) { return a.e === 'prel'; });
    var res = fen.filter(function (a) { return a.e === 'res'; });
    res.forEach(function (a) { a.hPr = Math.max(0, (jour - a.pr) * 24); });
    var deces = fen.filter(function (a) { return a.deces && a.pr == null && a.an == null; });
    var parAnc = function (x, y) { return y.h - x.h; };
    [invest, prel, deces].forEach(function (l) { l.sort(parAnc); });
    res.sort(function (x, y) { return y.hPr - x.hPr; });

    // Par lieu : aires de la zone choisie (toutes, même sans alerte), sinon zones
    var parAire = !!opt.zone, cle = function (a) { return parAire ? a.a : a.z; };
    var noms = {}, ajout = function (n) { if (n && !noms[norm(n)]) noms[norm(n)] = n; };
    if (parAire) (opt.aires || []).forEach(ajout);
    (opt.lieux || []).forEach(ajout);
    liste.forEach(function (a) { ajout(cle(a)); });
    if (opt.aire) { noms = {}; ajout(opt.aire); }
    // Dernière alerte connue (historique complet de la liste Suivi + temps réel)
    var derniere = {};
    var maj = function (n, s) { var k = norm(n); if (n && s != null && (derniere[k] == null || s > derniere[k])) derniere[k] = s; };
    liste.forEach(function (a) { maj(cle(a), a.t); });
    (opt.historique || []).forEach(function (r) {
      if ((!opt.zone || norm(r.zone) === norm(opt.zone))) maj(parAire ? r.aire : r.zone, r.n);
    });
    var lieux = Object.keys(noms).map(function (k) {
      var l = fen.filter(function (a) { return norm(cle(a)) === k; });
      var d = derniere[k];
      return {
        lieu: noms[k], h24: l.filter(function (a) { return dans(a, 24); }).length, j7: l.filter(function (a) { return dans(a, 168); }).length,
        fen: l.length, invest: l.filter(function (a) { return a.e === 'invest'; }).length, prel: l.filter(function (a) { return a.e === 'prel'; }).length,
        res: l.filter(function (a) { return a.e === 'res'; }).length,
        deces: l.filter(function (a) { return a.deces && a.pr == null && a.an == null; }).length,
        derniere: d, sans: d == null ? null : Math.max(0, jour - Math.floor(d))
      };
    }).sort(function (x, y) { return x.lieu.localeCompare(y.lieu, 'fr'); });
    var silencieux = lieux.filter(function (l) { return l.sans == null || l.sans >= opt.silence; })
      .sort(function (x, y) { return (y.sans == null ? 1e9 : y.sans) - (x.sans == null ? 1e9 : x.sans); });

    return {
      source: S, maintenant: now, parAire: parAire, fen: fen, invest: invest, prel: prel, res: res, deces: deces, lieux: lieux, silencieux: silencieux,
      h24: fen.filter(function (a) { return dans(a, 24); }).length,
      nouvelles: fen.filter(function (a) { return a.nouv; }).length,
      maxRecu: S.liste.reduce(function (m, a) { return a.r != null && a.r > m ? a.r : m; }, 0) || null
    };
  }

  function duree(h, heure) {
    if (!heure) { var j = Math.round(h / 24); return j === 0 ? 'aujourd’hui' : j + ' j'; }
    if (h < 1) return '< 1 h';
    if (h < 48) return Math.floor(h) + ' h';
    return Math.floor(h / 24) + ' j ' + Math.floor(h % 24) + ' h';
  }

  root.MVECentrale = { calculer: calculer, CIBLES: CIBLES, ETAPES: ETAPES, fmt: fmt, duree: duree, maintenant: maintenant };
})(this);
