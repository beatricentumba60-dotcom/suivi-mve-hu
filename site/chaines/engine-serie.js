/* Intervalle sériel de la MVE : délai entre le début des symptômes d'un cas source et celui du cas qu'il a contaminé.

   Méthode (références) :
   1. Définition et loi gamma : WHO Ebola Response Team, N Engl J Med 2014;371:1481-95 (15,3 j ; écart-type 9,3 j).
   2. Bonnes pratiques : Charniga et al., PLoS Comput Biol 2024;20(10):e1012520.
      - Dates connues au jour près : double censure par intervalle, début du cas source supposé uniforme dans la journée.
        P(délai = d) = G(d+1) − 2 G(d) + G(d−1), où G est la primitive de la fonction de répartition.
      - Troncature à droite : pour un cas source récent, seuls les délais courts ont pu être observés. Chaque couple est
        pondéré par la probabilité que son délai ait pu être observé avant la date limite.
      - Le biais dynamique n'est pas corrigé en plus (les deux corrections cumulées surestiment le délai).
   3. Estimation bayésienne sur une grille (moyenne 2 à 40 j, écart-type 1 à 25 j, a priori uniforme).
   Une date de symptômes manquante n'est jamais remplacée par la date de notification. */
(function (root) {
  'use strict';
  var REF = { moy: 15.3, et: 9.3 }, DMAX = 60, N_MIN = 10, N_BON = 50; // repères pratiques (simulations : marge à 95 % d'environ 18 j à 10 couples, 7 j à 50)
  var M0 = 2, M1 = 40, PM = 0.5, S0 = 1, S1 = 25, PS = 0.5;

  function lgamma(x) { // Lanczos
    var c = [0.99999999999980993, 676.5203681218851, -1259.1392167224028, 771.32342877765313, -176.61502916214059, 12.507343278686905, -0.13857109526572012, 9.9843695780195716e-6, 1.5056327351493116e-7];
    if (x < 0.5) return Math.log(Math.PI / Math.sin(Math.PI * x)) - lgamma(1 - x);
    x -= 1; var a = c[0], t = x + 7.5; for (var i = 1; i < 9; i++) a += c[i] / (x + i);
    return 0.5 * Math.log(2 * Math.PI) + (x + 0.5) * Math.log(t) - t + Math.log(a);
  }
  function gammaP(a, x, lg) { // gamma incomplète régularisée
    if (x <= 0) return 0;
    if (lg === undefined) lg = lgamma(a);
    var i, del, pre = Math.exp(-x + a * Math.log(x) - lg);
    if (x < a + 1) { var s = 1 / a, t = s; for (i = 1; i < 2000; i++) { t *= x / (a + i); s += t; if (t < s * 1e-12) break; } return Math.min(1, s * pre); }
    var b = x + 1 - a, cc = 1e300, d = 1 / b, h = d;
    for (i = 1; i < 2000; i++) { var an = -i * (i - a); b += 2; d = an * d + b; if (Math.abs(d) < 1e-300) d = 1e-300; cc = b + an / cc; if (Math.abs(cc) < 1e-300) cc = 1e-300; d = 1 / d; del = d * cc; h *= del; if (Math.abs(del - 1) < 1e-12) break; }
    return Math.max(0, 1 - pre * h);
  }
  function phi(z) { // répartition normale
    var p = 0.5 * gammaP(0.5, z * z / 2, 0.5723649429247001); return z >= 0 ? 0.5 + p : 0.5 - p;
  }
  /* Primitive G(x) = ∫0→x F, pour x = 0 … DMAX + 1 ; F de moyenne m et d'écart-type s */
  var LOIS = {
    gamma: { nom: 'Gamma', G: function (m, s) {
      var k = m * m / (s * s), th = s * s / m, l1 = lgamma(k), l2 = lgamma(k + 1), g = [0];
      for (var x = 1; x <= DMAX + 1; x++) { var F = gammaP(k, x / th, l1), F1 = Math.max(0, F - Math.exp(k * Math.log(x / th) - x / th - l2)); g.push(x * F - m * F1); }
      return g;
    } },
    lognormale: { nom: 'Log-normale', G: function (m, s) {
      var v = Math.log(1 + s * s / (m * m)), sd = Math.sqrt(v), mu = Math.log(m) - v / 2, g = [0];
      for (var x = 1; x <= DMAX + 1; x++) { var z = (Math.log(x) - mu) / sd; g.push(x * phi(z) - m * phi(z - sd)); }
      return g;
    } },
    weibull: { nom: 'Weibull', G: function (m, s) {
      var cv = s / m, lo = 0.2, hi = 60; // forme k telle que le coefficient de variation soit s/m
      for (var i = 0; i < 60; i++) { var k = (lo + hi) / 2, c = Math.sqrt(Math.max(0, Math.exp(lgamma(1 + 2 / k) - 2 * lgamma(1 + 1 / k)) - 1)); if (c > cv) lo = k; else hi = k; }
      var ka = (lo + hi) / 2, la = m / Math.exp(lgamma(1 + 1 / ka)), l = lgamma(1 + 1 / ka), g = [0];
      for (var x = 1; x <= DMAX + 1; x++) { var u = Math.pow(x / la, ka); g.push(x * (1 - Math.exp(-u)) - m * gammaP(1 + 1 / ka, u, l)); }
      return g;
    } }
  };
  function probas(G) { // p[d] = P(délai = d jours), c[j] = P(1 ≤ délai ≤ j)
    var p = [Math.max(0, G[1])], c = [0], d;
    for (d = 1; d <= DMAX; d++) p.push(Math.max(1e-300, G[d + 1] - 2 * G[d] + G[d - 1]));
    for (d = 1; d <= DMAX; d++) c.push(c[d - 1] + p[d]);
    return { p: p, c: c };
  }
  var GRILLES = {};
  function grille(loi) { // calculée une fois, puis gardée en mémoire
    if (GRILLES[loi]) return GRILLES[loi];
    var g = [];
    for (var m = M0; m <= M1 + 1e-9; m += PM) for (var s = S0; s <= S1 + 1e-9; s += PS) {
      if (s > 2 * m) continue; // écart-type plus de 2 fois supérieur à la moyenne : invraisemblable
      var q = probas(LOIS[loi].G(m, s));
      g.push({ m: m, s: s, lp: q.p.map(Math.log), lc: q.c.map(function (x) { return Math.log(Math.max(x, 1e-300)); }) });
    }
    return (GRILLES[loi] = g);
  }
  function quantile(a, p) { var b = a.slice().sort(function (x, y) { return x - y; }), i = (b.length - 1) * p, lo = Math.floor(i); return b[lo] + (b[Math.min(lo + 1, b.length - 1)] - b[lo]) * (i - lo); }

  /* couples = [{ d: délai, max: délai maximal observable }] → loi a posteriori de la moyenne et de l'écart-type */
  function estimer(couples, loi) {
    loi = loi || 'gamma';
    if (!couples.length) return null;
    var nd = new Array(DMAX + 1).fill(0), nm = new Array(DMAX + 1).fill(0);
    couples.forEach(function (c) { nd[c.d]++; nm[Math.min(DMAX, c.max)]++; });
    var g = grille(loi), best = -Infinity, mode = null, L = g.map(function (x) {
      var l = 0; for (var d = 1; d <= DMAX; d++) { if (nd[d]) l += nd[d] * x.lp[d]; if (nm[d]) l -= nm[d] * x.lc[d]; }
      if (l > best) { best = l; mode = x; } return l;
    });
    var tot = 0, mM = {}, mS = {};
    g.forEach(function (x, i) { var w = Math.exp(L[i] - best); tot += w; mM[x.m] = (mM[x.m] || 0) + w; mS[x.s] = (mS[x.s] || 0) + w; });
    function resume(t, pas) { // médiane et intervalle à 95 %, interpolés dans chaque pas de grille
      var ks = Object.keys(t).map(Number).sort(function (a, b) { return a - b; });
      var q = function (p) { var cum = 0; for (var i = 0; i < ks.length; i++) { var w = t[ks[i]] / tot; if (cum + w >= p) return ks[i] - pas / 2 + pas * (p - cum) / w; cum += w; } return ks[ks.length - 1]; };
      return { med: q(0.5), bas: q(0.025), haut: q(0.975) };
    }
    var moy = resume(mM, PM), et = resume(mS, PS);
    return { loi: loi, nom: LOIS[loi].nom, n: couples.length, moy: moy, et: et, mode: { m: mode.m, s: mode.s }, logv: best, aic: 4 - 2 * best, bord: moy.haut > M1 - 1 || et.haut > S1 - 1 };
  }
  function courbe(m, s, loi) { return probas(LOIS[loi || 'gamma'].G(m, s)).p; }

  /* ---------- Couples cas source → cas secondaire ----------
     Origine du lien : 1 = N° du cas source saisi sur la fiche d'investigation (malade rencontré ou funérailles) ;
     2 = lien « fort » de la fiche contact ; 3 = lien « probable » (à valider). */
  var ORIGINES = { 1: 'Investigation', 2: 'Contact (lien fort)', 3: 'Contact (lien probable)' };
  function couples(D, niveauMax) {
    var par = {};
    function ajouter(de, vers, rang, detail) {
      if (!de || !vers || de === vers) return;
      var t = par[vers] = par[vers] || {}; if (!t[de] || rang < t[de].rang) t[de] = { de: de, vers: vers, rang: rang, detail: detail };
    }
    D.cas.forEach(function (a) { (a.srcInv || []).forEach(function (x) { ajouter(x.id, a.id, 1, x.type === 'F' ? 'funérailles' : 'malade rencontré'); }); });
    D.aretes.forEach(function (e) { ajouter(e.de, e.vers, e.niveau === 'fort' ? 2 : 3, 'fiche contact'); });
    var l = [];
    Object.keys(par).forEach(function (v) {
      var t = Object.keys(par[v]).map(function (k) { return par[v][k]; }).filter(function (x) { return x.rang <= niveauMax; });
      if (!t.length) return;
      var r = Math.min.apply(null, t.map(function (x) { return x.rang; })), m = t.filter(function (x) { return x.rang === r; });
      l.push({ vers: v, liens: m, rang: r }); // la meilleure origine l'emporte ; plusieurs sources de même rang : ambigu
    });
    return l;
  }
  /* f = { zone (du cas secondaire), debut, fin (début des symptômes du cas source) } ; ref = date des données */
  function analyser(D, f, ref, niveauMax) {
    f = f || {}; niveauMax = niveauMax || 2;
    var norm = function (x) { return String(x == null ? '' : x).normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim().toLowerCase(); };
    var cas = D.cas.filter(function (a) { return !f.zone || norm(a.zone) === norm(f.zone); });
    var delais = D.cas.filter(function (a) { return a.dds != null && a.dn != null && a.dn >= a.dds && a.dn - a.dds <= 60; }).map(function (a) { return a.dn - a.dds; });
    var retard = delais.length < 5 ? 14 : Math.max(7, Math.min(21, Math.ceil(quantile(delais, 0.9))));
    var R = { ref: ref, retard: retard, limite: ref - retard, nCas: cas.length, nCasDds: cas.filter(function (a) { return a.dds != null; }).length, publie: D.ddsPubliee !== false,
      identifies: 0, sourceNonCas: [], ambigus: [], sansDate: [], incoherents: [], recents: 0, retenus: [], origines: { 1: 0, 2: 0, 3: 0 }, seuils: { min: N_MIN, bon: N_BON }, reference: REF };
    couples(D, niveauMax).forEach(function (c) {
      var b = D.alertes[c.vers]; if (!b || !b.cas || (f.zone && norm(b.zone) !== norm(f.zone))) return;
      var as = c.liens.map(function (x) { return D.alertes[x.de]; });
      var filtre = (f.debut != null || f.fin != null);
      if (filtre && c.liens.length === 1) { var s0 = as[0] && as[0].dds; if (s0 == null || (f.debut != null && s0 < f.debut) || (f.fin != null && s0 > f.fin)) return; }
      R.identifies++;
      if (c.liens.length > 1) { R.ambigus.push({ vers: b, sources: c.liens.map(function (x) { return x.de; }) }); return; }
      var a = as[0], x = c.liens[0], o = { de: a || { id: x.de }, vers: b, rang: x.rang, detail: x.detail };
      if (!a || !a.cas) { R.sourceNonCas.push(o); return; }
      if (a.dds == null || b.dds == null) { o.manque = a.dds == null ? (b.dds == null ? 'les deux cas' : 'cas source') : 'cas secondaire'; R.sansDate.push(o); return; }
      o.d = b.dds - a.dds;
      if (o.d < 1 || o.d > DMAX) { R.incoherents.push(o); return; } // pas de transmission avant les symptômes ; au-delà de 60 j, maillon manquant probable
      if (b.dds > R.limite) { R.recents++; return; }
      o.max = R.limite - a.dds; R.retenus.push(o); R.origines[x.rang]++;
    });
    var v = R.retenus.map(function (o) { return o.d; });
    R.n = v.length;
    if (R.n) R.observe = { med: quantile(v, 0.5), q1: quantile(v, 0.25), q3: quantile(v, 0.75), moy: v.reduce(function (s, x) { return s + x; }, 0) / R.n, min: Math.min.apply(null, v), max: Math.max.apply(null, v) };
    if (R.n >= N_MIN) R.est = estimer(R.retenus, 'gamma');
    R.statut = R.n < N_MIN ? 'insuffisant' : R.n < N_BON || (R.est && R.est.bord) ? 'provisoire' : 'utilisable';
    return R;
  }
  function comparerLois(R) { // écart d'AIC : 0 = meilleure loi ; moins de 2 = équivalentes
    if (!R.est) return null;
    var l = ['gamma', 'lognormale', 'weibull'].map(function (k) { return estimer(R.retenus, k); }), m = Math.min.apply(null, l.map(function (x) { return x.aic; }));
    l.forEach(function (x) { x.ecart = x.aic - m; }); return l;
  }
  var api = { analyser: analyser, estimer: estimer, comparerLois: comparerLois, courbe: courbe, couples: couples, ORIGINES: ORIGINES, REF: REF, DMAX: DMAX };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.MVESERIE = api;
})(this);
