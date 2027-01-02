/* Analyse spatiale de « Suivi MVE » : carte des aires de santé et aires actives.
   - stats()   : indicateurs par aire à partir des lignes calculées par engine.js ;
   - dessiner(): carte SVG (contours DHIS2 du fichier carte.json, sans fond de carte en ligne).
   Aucune donnée de patient n'est dans carte.json : seulement les contours et la population des aires. */
(function (root) {
  'use strict';

  var NS = 'http://www.w3.org/2000/svg';
  function norm(s) {
    return String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toLowerCase();
  }
  function cle(zone, aire) { return norm(zone) + '|' + norm(aire); }

  // Seuils (jours depuis le dernier cas confirmé), comme le tableau « Situation par zone »
  var ACTIVE = 21, FIN = 42;
  var STATUTS = {
    active: { lib: 'Active (< 21 j)', coul: 'var(--bad)' },
    surveillance: { lib: 'Sous surveillance (21 – 41 j)', coul: 'var(--warn)' },
    calme: { lib: 'Sans cas depuis ≥ 42 j', coul: 'var(--ok)' },
    jamais: { lib: 'Aucun cas confirmé', coul: 'var(--c0)' }
  };
  function statutDe(j) { return j == null ? 'jamais' : j < ACTIVE ? 'active' : j < FIN ? 'surveillance' : 'calme'; }

  // Indicateurs de la carte : classes 0 (aucun) à 4
  var INDICATEURS = {
    conf: { lib: 'Cas confirmés', seuils: [1, 5, 15, 50], unite: '', aide: 'Cas confirmés notifiés sur la période choisie.' },
    taux: { lib: 'Taux d’attaque', seuils: [0.0001, 10, 50, 200], unite: ' / 100 000', aide: 'Cas (confirmés + probables) de la période pour 100 000 habitants de l’aire.' },
    dec: { lib: 'Décès', seuils: [1, 3, 10, 25], unite: '', aide: 'Décès parmi les cas (confirmés + probables) de la période.' },
    statut: { lib: 'Transmission', aide: 'Jours depuis le dernier cas confirmé, à la date de référence (toute l’épidémie).' }
  };
  function classe(v, seuils) {
    if (v == null) return null;
    if (!(v > 0)) return 0;
    for (var i = seuils.length - 1; i >= 0; i--) if (v >= seuils[i]) return i + 1;
    return 1;
  }
  function etiquettes(ind) {
    var s = INDICATEURS[ind].seuils, f = function (x) { return String(x).replace('.', ','); };
    if (ind === 'taux') return ['0', '< 10', '10 – 49', '50 – 199', '≥ 200'];
    return ['0', f(s[0]) + ' – ' + f(s[1] - 1), f(s[1]) + ' – ' + f(s[2] - 1), f(s[2]) + ' – ' + f(s[3] - 1), '≥ ' + f(s[3])];
  }

  /* Indicateurs par aire.
     Comptes (cas, confirmés, décès) : filtre période. Statut : dernier cas confirmé jusqu'à la date de référence. */
  function dateCas(r) { return r.d != null ? r.d : r.conf && r.c != null ? r.c : r.n; } // v66 : comme engine.js
  function stats(rows, f, carte) {
    var A = {};
    function aire(z, a) {
      var k = cle(z, a);
      return A[k] || (A[k] = { cle: k, zone: z, aire: a, cas: 0, conf: 0, prob: 0, dec: 0, dernierConf: null, pop: null, contour: false });
    }
    if (carte) {
      carte.aires.forEach(function (a) { var o = aire(a.z, a.n); o.pop = a.pop == null ? null : a.pop; o.contour = true; });
      (carte.sansContour || []).forEach(function (a) { var o = aire(a.z, a.n); if (o.pop == null && a.pop != null) o.pop = a.pop; });
    }
    rows.forEach(function (r) {
      if (!r.zone || !r.aire) return;
      var o = aire(r.zone, r.aire);
      var d = dateCas(r);
      if (d >= f.debut && d <= f.fin && r.cas) { o.cas++; if (r.conf) o.conf++; if (r.prob) o.prob++; if (r.dec) o.dec++; }
      var dc = r.c != null ? r.c : r.n;
      if (r.conf && dc <= f.ref && (o.dernierConf == null || dc > o.dernierConf)) o.dernierConf = dc;
    });
    Object.keys(A).forEach(function (k) {
      var o = A[k];
      o.jours = o.dernierConf == null ? null : f.ref - o.dernierConf;
      o.statut = statutDe(o.jours);
      o.taux = o.pop ? o.cas / o.pop * 1e5 : null;
    });
    return A;
  }

  /* Synthèse « aires actives » (filtre zone ; l'aire choisie n'est pas un filtre ici). */
  function synthese(A, zone) {
    var liste = Object.keys(A).map(function (k) { return A[k]; })
      .filter(function (o) { return !zone || norm(o.zone) === norm(zone); });
    var n = { active: 0, surveillance: 0, calme: 0, jamais: 0, total: 0 };
    var zones = {};
    liste.forEach(function (o) {
      if (!o.contour && o.statut === 'jamais') return; // unité sans contour et sans cas (ex. CTE) : ignorée
      n[o.statut]++; n.total++;
      if (o.statut === 'active') zones[norm(o.zone)] = o.zone;
    });
    var touchees = liste.filter(function (o) { return o.dernierConf != null; })
      .sort(function (a, b) { return a.jours - b.jours || b.conf - a.conf || a.aire.localeCompare(b.aire, 'fr'); });
    return { n: n, zonesActives: Object.keys(zones).map(function (k) { return zones[k]; }).sort(), touchees: touchees };
  }

  /* ---------- Dessin ---------- */
  function el(tag, attrs, parent) {
    var e = document.createElementNS(NS, tag);
    for (var a in attrs) e.setAttribute(a, attrs[a]);
    if (parent) parent.appendChild(e);
    return e;
  }
  function bbox(listes) {
    var b = [Infinity, Infinity, -Infinity, -Infinity];
    listes.forEach(function (g) {
      g.forEach(function (r) {
        for (var i = 0; i < r.length; i += 2) {
          if (r[i] < b[0]) b[0] = r[i]; if (r[i] > b[2]) b[2] = r[i];
          if (r[i + 1] < b[1]) b[1] = r[i + 1]; if (r[i + 1] > b[3]) b[3] = r[i + 1];
        }
      });
    });
    return b;
  }
  // Point d'étiquette : centre de gravité de l'anneau le plus grand
  function centre(g) {
    var best = null, bestA = 0;
    g.forEach(function (r) {
      var a = 0, cx = 0, cy = 0;
      for (var i = 0; i < r.length - 2; i += 2) {
        var x0 = r[i], y0 = r[i + 1], x1 = r[i + 2], y1 = r[i + 3], c = x0 * y1 - x1 * y0;
        a += c; cx += (x0 + x1) * c; cy += (y0 + y1) * c;
      }
      if (Math.abs(a) > bestA) { bestA = Math.abs(a); best = [cx / (3 * a), cy / (3 * a)]; }
    });
    return best;
  }

  /* Géométrie pour les étiquettes (coordonnées en degrés ; kx corrige la longitude) */
  function dansAnneau(r, x, y) {
    var c = false;
    for (var i = 0, j = r.length - 2; i < r.length; j = i, i += 2) {
      if ((r[i + 1] > y) !== (r[j + 1] > y) && x < (r[j] - r[i]) * (y - r[i + 1]) / (r[j + 1] - r[i + 1]) + r[i]) c = !c;
    }
    return c;
  }
  function dansContour(g, x, y) { var c = false; g.forEach(function (r) { if (dansAnneau(r, x, y)) c = !c; }); return c; }
  function distBord(r, x, y, kx) {
    var d = Infinity;
    for (var i = 0; i < r.length - 2; i += 2) {
      var ax = r[i] * kx, ay = r[i + 1], bx = r[i + 2] * kx, by = r[i + 3], px = x * kx;
      var dx = bx - ax, dy = by - ay, L = dx * dx + dy * dy, t = L ? ((px - ax) * dx + (y - ay) * dy) / L : 0;
      t = Math.max(0, Math.min(1, t));
      var ex = px - ax - t * dx, ey = y - ay - t * dy, e = ex * ex + ey * ey;
      if (e < d) d = e;
    }
    return Math.sqrt(d);
  }
  /* Point le plus éloigné des bords dans la partie d'un contour comprise dans la fenêtre f
     (et hors des contours « exclus ») : c'est là qu'un nom se lit le mieux. Renvoie [x, y, distance]. */
  function pointCentral(g, f, kx, exclus, N) {
    N = N || 18;
    var best = null, bd = -1;
    g.forEach(function (r) {
      var rb = bbox([[r]]), x0 = Math.max(f[0], rb[0]), x1 = Math.min(f[2], rb[2]), y0 = Math.max(f[1], rb[1]), y1 = Math.min(f[3], rb[3]);
      if (x0 >= x1 || y0 >= y1) return;
      for (var i = 0; i <= N; i++) for (var j = 0; j <= N; j++) {
        var x = x0 + (x1 - x0) * i / N, y = y0 + (y1 - y0) * j / N;
        if (!dansAnneau(r, x, y)) continue;
        if (exclus && exclus.some(function (q) { return dansContour(q, x, y); })) continue;
        var d = Math.min((x - f[0]) * kx, (f[2] - x) * kx, y - f[1], f[3] - y);
        if (d <= bd) continue;
        d = Math.min(d, distBord(r, x, y, kx));
        if (d > bd) { bd = d; best = [x, y, d]; }
      }
    });
    return best;
  }

  /* o = { indicateur, zone, selection (clé), onSelect(cle), hauteurMax, nomsAires, voisines, fosa } */
  function dessiner(host, carte, A, o) {
    host.replaceChildren();
    var zoneN = o.zone ? norm(o.zone) : null;
    var aires = carte.aires.filter(function (a) { return !zoneN || norm(a.z) === zoneN; });
    if (o.ariaLabel) o._aria = o.ariaLabel;
    if (!aires.length) {
      var p = document.createElement('p'); p.className = 'chart-note';
      p.textContent = 'Aucun contour disponible pour cette zone.'; host.appendChild(p); return null;
    }
    var zones = carte.zones.filter(function (z) { return !zoneN || norm(z.n) === zoneN; });
    // Cadre : les aires affichées et une marge où l'on voit les zones voisines
    var b0 = bbox(aires.map(function (a) { return a.g; }));
    var mlon = zoneN ? Math.max(0.15, (b0[2] - b0[0]) * 0.15) : (b0[2] - b0[0]) * 0.04;
    var mlat = zoneN ? Math.max(0.08, (b0[3] - b0[1]) * 0.12) : (b0[3] - b0[1]) * 0.04;
    var b = [b0[0] - mlon, b0[1] - mlat, b0[2] + mlon, b0[3] + mlat];
    var dansCadre = function (bz) { return bz[0] < b[2] && bz[2] > b[0] && bz[1] < b[3] && bz[3] > b[1]; };
    var proche = function (bz) { return bz[0] < b[2] + 1 && bz[2] > b[0] - 1 && bz[1] < b[3] + 1 && bz[3] > b[1] - 1; };
    var paysProches = (carte.pays || []).filter(function (p) { return proche(bbox([p.g])); });
    // Zones voisines : autres zones de la province (zone choisie) et zones des provinces voisines
    var voisines = [];
    if (o.voisines !== false) {
      if (zoneN) carte.zones.forEach(function (z) { if (norm(z.n) !== zoneN && dansCadre(bbox([z.g]))) voisines.push({ n: z.n, g: z.g, p: z.p, meme: true }); });
      (carte.voisines || []).forEach(function (z) { if (dansCadre(bbox([z.g]))) voisines.push({ n: z.n, g: z.g, p: z.p, meme: false }); });
    }
    var kx = Math.cos(((b[1] + b[3]) / 2) * Math.PI / 180);
    var gw = (b[2] - b[0]) * kx, gh = b[3] - b[1], pad = 6;
    var W = Math.max(280, host.clientWidth || 600), hMax = o.hauteurMax || 560;
    var s = Math.min((W - 2 * pad) / gw, (hMax - 2 * pad) / gh);
    var H = Math.round(gh * s + 2 * pad), ox = (W - gw * s) / 2;
    var X = function (lon) { return ox + (lon - b[0]) * kx * s; };
    var Y = function (lat) { return pad + (b[3] - lat) * s; };
    var chemin = function (g) {
      return g.map(function (r) {
        var d = '';
        for (var i = 0; i < r.length; i += 2) d += (i ? 'L' : 'M') + X(r[i]).toFixed(1) + ',' + Y(r[i + 1]).toFixed(1);
        return d + 'Z';
      }).join('');
    };
    var svg = el('svg', { viewBox: '0 0 ' + W + ' ' + H, role: 'img', 'aria-label': o._aria || ('Carte des aires de santé – ' + (INDICATEURS[o.indicateur] || { lib: '' }).lib) }, host);
    svg.style.touchAction = 'manipulation';
    var gV = el('g', {}, svg), gA = el('g', {}, svg), gZ = el('g', {}, svg), gS = el('g', {}, svg), gF = el('g', {}, svg), gL = el('g', {}, svg), gD = el('g', {}, svg);

    // Zones voisines : aucun contour dessiné ; seul leur nom est écrit, sur leur partie visible (plus bas)
    var ind = INDICATEURS[o.indicateur] || INDICATEURS.conf;
    aires.forEach(function (a) {
      var st = A[cle(a.z, a.n)] || { cas: 0, conf: 0, dec: 0, taux: null, statut: 'jamais', pop: a.pop };
      var fill;
      if (o.couleur) fill = o.couleur(cle(a.z, a.n), st, a);
      else if (o.indicateur === 'statut') fill = STATUTS[st.statut].coul;
      else {
        var v = o.indicateur === 'taux' ? (a.pop ? st.taux || 0 : null) : st[o.indicateur];
        var c = classe(v, ind.seuils);
        fill = c == null ? 'var(--nd)' : 'var(--c' + c + ')';
      }
      var path = el('path', { d: chemin(a.g), 'fill-rule': 'evenodd', class: 'aire', style: 'fill:' + fill }, gA);
      var t = el('title', {}, path); t.textContent = a.n + ' (' + a.z + ')';
      path.addEventListener('click', function () { if (o.onSelect) o.onSelect(cle(a.z, a.n)); });
      if (o.selection && o.selection === cle(a.z, a.n)) {
        el('path', { d: chemin(a.g), 'fill-rule': 'evenodd', class: 'aire-sel' }, gS);
      }
    });
    // Contours de groupes d'aires (foyers) : chaque aire du groupe est entourée
    (o.groupes || []).forEach(function (gr) {
      aires.forEach(function (a) { if (gr.cles[cle(a.z, a.n)]) el('path', { d: chemin(a.g), 'fill-rule': 'evenodd', class: gr.classe || 'foyer' }, gS); });
      if (gr.etiquette) {
        var pts = aires.filter(function (a) { return gr.cles[cle(a.z, a.n)]; }).map(function (a) { return centre(a.g); }).filter(Boolean);
        if (pts.length) {
          var mx = pts.reduce(function (t, p) { return t + p[0]; }, 0) / pts.length, my = pts.reduce(function (t, p) { return t + p[1]; }, 0) / pts.length;
          var t = el('text', { x: X(mx).toFixed(1), y: Y(my).toFixed(1), class: 'flab', 'text-anchor': 'middle', dy: '0.35em' }, gS); t.textContent = gr.etiquette;
        }
      }
    });
    zones.forEach(function (z) { el('path', { d: chemin(z.g), 'fill-rule': 'evenodd', class: zoneN ? 'zone zone-choisie' : 'zone' }, gZ); });
    // Formations sanitaires géoréférencées (zone choisie) : hôpitaux en rouge, autres en noir
    if (zoneN && o.fosa === true && !o.couleur) (carte.fosa || []).forEach(function (f) { // désactivé : seulement si o.fosa === true
      // Seuls les hôpitaux et centres hospitaliers (points rouges) sont affichés
      if (!f.h || norm(f.z) !== zoneN || f.c[0] < b[0] || f.c[0] > b[2] || f.c[1] < b[1] || f.c[1] > b[3]) return;
      var ci = el('circle', { cx: X(f.c[0]).toFixed(1), cy: Y(f.c[1]).toFixed(1), r: f.h ? 4.6 : 3.2, class: f.h ? 'fosa hgr' : 'fosa' }, gF);
      var t = el('title', {}, ci); t.textContent = f.n + (f.a ? ' (aire ' + f.a + ')' : '');
    });

    // ---------- Étiquettes, par ordre de priorité ; boîtes déjà posées pour éviter les chevauchements ----------
    // Place réservée à la flèche du nord (en haut à droite) et à l'échelle (en bas à droite)
    var poses = [[W - 32, 2, W - 4, 50], [W - 110, H - 30, W - 4, H - 2]];
    var touche = function (r) { return poses.some(function (p) { return r[0] < p[2] && r[2] > p[0] && r[1] < p[3] && r[3] > p[1]; }); };
    function texte(x, y, classeT, l1, l2) {
      var t = el('text', { x: x.toFixed(1), y: y.toFixed(1), class: classeT, 'text-anchor': 'middle', dy: l2 ? '-0.1em' : '0.35em' }, gL);
      t.textContent = l1;
      if (l2) { var sp = el('tspan', { x: x.toFixed(1), dy: '1.2em', class: 'l2' }, t); sp.textContent = l2; }
    }
    function poser(e, classeT, largeurCar, h, force) {
      var w = Math.max(e.n.length, (e.n2 || '').length) * largeurCar + 4, hh = e.n2 ? h * 2.1 : h;
      var x = Math.max(w / 2 + 2, Math.min(W - w / 2 - 2, e.x)), y = Math.max(hh / 2 + 2, Math.min(H - hh / 2 - 2, e.y));
      var r = [x - w / 2, y - hh / 2, x + w / 2, y + hh / 2];
      if (!force && touche(r)) return false;
      poses.push(r); texte(x, y, classeT, e.n, e.n2); return true;
    }
    var cx = (b[0] + b[2]) / 2, cy = (b[1] + b[3]) / 2;
    // Nom au bord de la carte, avec une flèche dans la direction du contour
    function auBord(g, nom, parCentre) {
      var best = parCentre ? centre(g) : null, bd = Infinity;
      if (!best) g.forEach(function (r) { for (var i = 0; i < r.length; i += 2) { var dx = (r[i] - cx) * kx, dy = r[i + 1] - cy, d = dx * dx + dy * dy; if (d < bd) { bd = d; best = [r[i], r[i + 1]]; } } });
      if (!best) return null;
      var dxp = (best[0] - cx) / (b[2] - b[0]), dyp = (best[1] - cy) / (b[3] - b[1]);
      if (Math.abs(dxp) >= Math.abs(dyp)) return dxp > 0 ? { n: nom + ' →', x: W, y: Y(best[1]) } : { n: '← ' + nom, x: 0, y: Y(best[1]) };
      return dyp > 0 ? { n: '↑ ' + nom, x: X(best[0]), y: 0 } : { n: '↓ ' + nom, x: X(best[0]), y: H };
    }
    var fen = [b[0] + (b[2] - b[0]) * 0.01, b[1] + (b[3] - b[1]) * 0.01, b[2] - (b[2] - b[0]) * 0.01, b[3] - (b[3] - b[1]) * 0.01];
    var gAires = aires.map(function (a) { return a.g; });

    // 1. Zones de la province (vue d'ensemble) : nom au point le plus central, les plus grandes d'abord
    if (!zoneN) zones.map(function (z) {
      var p = pointCentral(z.g, fen, kx, null, 14), bz = bbox([z.g]);
      return p ? { n: z.n, x: X(p[0]), y: Y(p[1]), t: (bz[2] - bz[0]) * (bz[3] - bz[1]) } : null;
    }).filter(Boolean).sort(function (a, c) { return c.t - a.t; }).forEach(function (e) { poser(e, 'zlab', 6.4, 13); });

    // 2. Zones voisines : « ZS Nom » et province, sur leur partie visible hors des aires affichées ;
    //    si la place manque (zone choisie), nom au bord de la carte avec une flèche
    var etV = voisines.map(function (z) {
      var p = pointCentral(z.g, fen, kx, gAires, 16);
      if (p && p[2] * s >= 16) return { n: 'ZS ' + z.n, n2: z.p || '', x: X(p[0]), y: Y(p[1]), t: p[2] };
      return zoneN ? Object.assign(auBord(z.g, z.n, true) || {}, { t: -1 }) : null;
    }).filter(function (e) { return e && e.n; }).sort(function (a, c) { return c.t - a.t; });
    var etiqVoisines = function () { etV.forEach(function (e) { poser(e, 'nbl', 6.3, 13); }); };
    if (zoneN) etiqVoisines(); // zone choisie : zones voisines, puis aires, puis pays

    // 3. Pays frontaliers (nom seulement) : sur leur partie visible hors de la RDC, sinon au bord avec une flèche
    var gRDC = carte.zones.concat(carte.voisines || []).map(function (z) { return z.g; }).concat(gAires);
    var etiqPays = function () {
      paysProches.map(function (z) {
        var p = dansCadre(bbox([z.g])) ? pointCentral(z.g, fen, kx, gRDC, 14) : null;
        if (p && p[2] * s >= 14) return { n: z.n.toUpperCase(), x: X(p[0]), y: Y(p[1]), t: 1000 + p[2] };
        var e = auBord(z.g, z.n.toUpperCase()); if (e) e.t = 0; return e;
      }).filter(Boolean).sort(function (a, c) { return c.t - a.t; }).forEach(function (e) { poser(e, 'plab', 7.8, 15); });
    };
    if (!zoneN) { etiqPays(); etiqVoisines(); } // vue de la province : pays, puis zones voisines, puis aires touchées // vue de la province : les pays passent avant les zones voisines

    // 4. Aires de santé : toutes si une zone est choisie, sinon les aires touchées.
    //    Le nom est écrit au point le plus central de l'aire ; s'il n'y tient pas, il est écrit à côté,
    //    hors des autres aires, et relié à l'aire par un trait.
    if (o.nomsAires !== false) {
      var liste = aires.map(function (a) {
        var st = A[cle(a.z, a.n)] || {}, ba = bbox([a.g]);
        return { a: a, sel: o.selection === cle(a.z, a.n), cas: (st.conf || 0) * 1000 + (st.cas || 0), t: (ba[2] - ba[0]) * (ba[3] - ba[1]), wpx: (ba[2] - ba[0]) * kx * s };
      }).filter(function (e) { return zoneN || e.sel || e.cas > 0; });
      liste.forEach(function (e) { var p = pointCentral(e.a.g, b, kx, null, zoneN ? 16 : 10); e.p = p ? [X(p[0]), Y(p[1])] : null; });
      liste = liste.filter(function (e) { return e.p; });
      var ancres = liste.map(function (e) { return e.p; });
      var bbA = aires.map(function (a2) { return bbox([a2.g]); });
      var fz = zoneN ? 12 : 10.5, lc = zoneN ? 6.9 : 6.1;
      var gTraits = el('g', {}, gL);
      liste.sort(function (a, c) { return (c.sel - a.sel) || (c.cas - a.cas) || (c.t - a.t); }).forEach(function (e) {
        var x = e.p[0], y = e.p[1], w = e.a.n.length * lc + 6, h = fz + 4, pos = null;
        var cands = e.wpx > w * 0.7 ? [[0, 0]] : []; // le nom peut déborder un peu de l'aire
        [20, 30, 42, 56, 72, 92, 116].forEach(function (rr) { for (var t = 0; t < 16; t++) { var an = t * Math.PI / 8; cands.push([Math.cos(an) * rr, Math.sin(an) * rr * 0.8]); } });
        for (var k = 0; k < cands.length && !pos; k++) {
          var qx = x + cands[k][0], qy = y + cands[k][1], r = [qx - w / 2, qy - h / 2, qx + w / 2, qy + h / 2];
          if (r[0] < 2 || r[2] > W - 2 || r[1] < 2 || r[3] > H - 2 || touche(r)) continue;
          if (cands[k][0] || cands[k][1]) {
            // Un nom déplacé ne doit pas cacher une autre aire ni le point d'ancrage d'une autre aire
            var lon = function (px) { return b[0] + (px - ox) / (kx * s); }, lat = function (py) { return b[3] - (py - pad) / s; };
            var sur = [[qx, qy], [r[0] + 2, qy], [r[2] - 2, qy]].some(function (q) {
              var qx2 = lon(q[0]), qy2 = lat(q[1]);
              return aires.some(function (o2, n2) { var bb2 = bbA[n2]; return o2 !== e.a && qx2 >= bb2[0] && qx2 <= bb2[2] && qy2 >= bb2[1] && qy2 <= bb2[3] && dansContour(o2.g, qx2, qy2); });
            });
            if (sur) continue;
            if (ancres.some(function (pp) { return pp !== e.p && pp[0] > r[0] - 3 && pp[0] < r[2] + 3 && pp[1] > r[1] - 3 && pp[1] < r[3] + 3; })) continue;
          }
          pos = [qx, qy, r];
        }
        if (!pos) { if (!zoneN && !e.sel) return; pos = [x, y, [x - w / 2, y - h / 2, x + w / 2, y + h / 2]]; }
        poses.push(pos[2]);
        var deplace = pos[0] !== x || pos[1] !== y;
        if (deplace) {
          var rr2 = pos[2], ex = Math.max(rr2[0], Math.min(x, rr2[2])), ey = Math.max(rr2[1], Math.min(y, rr2[3]));
          el('line', { x1: x.toFixed(1), y1: y.toFixed(1), x2: ex.toFixed(1), y2: ey.toFixed(1), class: 'trait' }, gTraits);
        }
        texte(pos[0], pos[1], 'alab' + (zoneN ? ' grand' : '') + (e.sel ? ' sel' : '') + (deplace ? ' deplace' : ''), e.a.n);
      });
    }

    if (zoneN) etiqPays(); // zone choisie : les noms des aires passent avant ceux des pays

    // Échelle et nord
    var kmPx = s / 111.32, km = [1, 2, 5, 10, 20, 50, 100].find(function (v) { return v * kmPx > 60; }) || 100, L = km * kmPx;
    var sx = W - 12 - L, sy = H - 14;
    el('rect', { x: sx, y: sy, width: L / 2, height: 5, class: 'ech-n' }, gD);
    el('rect', { x: sx + L / 2, y: sy, width: L / 2, height: 5, class: 'ech-b' }, gD);
    var t0 = el('text', { x: sx, y: sy - 4, class: 'ech' }, gD); t0.textContent = '0';
    var t1 = el('text', { x: sx + L, y: sy - 4, class: 'ech', 'text-anchor': 'end' }, gD); t1.textContent = km + ' km';
    var gN = el('g', { transform: 'translate(' + (W - 18) + ',' + 22 + ')' }, gD);
    el('path', { d: 'M0,-14L7,8L0,3L-7,8Z', class: 'nord' }, gN);
    var tn = el('text', { y: 22, 'text-anchor': 'middle', class: 'ech nordt' }, gN); tn.textContent = 'N';
    return { W: W, H: H };
  }

  function legende(host, ind, carte, zone) {
    host.replaceChildren();
    var items = ind === 'statut'
      ? ['active', 'surveillance', 'calme', 'jamais'].map(function (k) { return [STATUTS[k].coul, STATUTS[k].lib]; })
      : etiquettes(ind).map(function (l, i) { return ['var(--c' + i + ')', l + (i ? INDICATEURS[ind].unite : '')]; });
    if (ind === 'taux') items.push(['var(--nd)', 'Population inconnue']);
    items.forEach(function (it) {
      var s = document.createElement('span'), i = document.createElement('i');
      i.style.background = it[0]; s.append(i, it[1]); host.appendChild(s);
    });
    // Éléments de repère (zones voisines ; formations sanitaires quand une zone est choisie)
    var ext = [];
    // (les formations sanitaires ne sont plus affichées : rien à ajouter à la légende)
    ext.forEach(function (it) {
      var s = document.createElement('span'), i = document.createElement('i');
      i.className = 'lg-' + it[0]; s.append(i, it[1]); host.appendChild(s);
    });
  }


  /* ---------- 3. Propagation dans le temps ----------
     Semaines du lundi au dimanche (date d'analyse des cas confirmés), du premier cas confirmé à la date de référence. */
  function lundi(s) { return s - (((s - 2) % 7) + 7) % 7; } // numéro de série Excel : 2 = lundi 01/01/1900
  function propagation(rows, carte, ref, zone) {
    var zoneN = zone ? norm(zone) : null, parAire = {}, premier = Infinity;
    rows.forEach(function (r) {
      if (!r.conf || !r.zone || !r.aire || dateCas(r) > ref) return;
      if (zoneN && norm(r.zone) !== zoneN) return;
      var k = cle(r.zone, r.aire);
      (parAire[k] || (parAire[k] = [])).push(dateCas(r));
      if (dateCas(r) < premier) premier = dateCas(r);
    });
    if (premier === Infinity) return { semaines: [], parAire: parAire };
    Object.keys(parAire).forEach(function (k) { parAire[k].sort(function (a, b) { return a - b; }); });
    var semaines = [];
    for (var w = lundi(premier); w <= ref; w += 7) {
      var fin = Math.min(w + 6, ref), o = { semaine: w, fin: fin, cas: 0, airesCas: 0, nouvelles: 0, actives: 0, touchees: 0 };
      Object.keys(parAire).forEach(function (k) {
        var d = parAire[k], n = 0, dernier = null;
        for (var i = 0; i < d.length && d[i] <= fin; i++) { dernier = d[i]; if (d[i] >= w) n++; }
        if (dernier == null) return;
        o.touchees++;
        if (n) { o.cas += n; o.airesCas++; if (d[0] >= w) o.nouvelles++; }
        if (fin - dernier < ACTIVE) o.actives++;
      });
      semaines.push(o);
    }
    return { semaines: semaines, parAire: parAire };
  }
  // État d'une aire à la fin de la semaine w : 'semaine' (cas cette semaine), 'active' (< 21 j), 'touchee', 'jamais'
  function etatSemaine(dates, w, fin) {
    if (!dates) return 'jamais';
    var dernier = null, n = 0;
    for (var i = 0; i < dates.length && dates[i] <= fin; i++) { dernier = dates[i]; if (dates[i] >= w) n++; }
    if (dernier == null) return 'jamais';
    if (n) return dates[0] >= w ? 'nouvelle' : 'semaine';
    return fin - dernier < ACTIVE ? 'active' : 'touchee';
  }
  var ETATS = {
    nouvelle: { lib: 'Touchée pour la 1re fois cette semaine', coul: 'var(--c4)' },
    semaine: { lib: 'Cas cette semaine', coul: 'var(--c3)' },
    active: { lib: 'Cas dans les 21 jours', coul: 'var(--c2)' },
    touchee: { lib: 'Touchée auparavant', coul: 'var(--past)' },
    jamais: { lib: 'Pas encore touchée', coul: 'var(--c0)' }
  };

  /* ---------- 4. Foyers : statistique de balayage spatial de Kulldorff (modèle de Poisson, comme SaTScan) ----------
     Fenêtres : chaque aire et ses voisines les plus proches (centres), jusqu'à maxAires aires et maxPop de la population.
     Significativité : maxRep simulations de Monte-Carlo (cas répartis au hasard selon la population). */
  function alea(graine) { var x = graine >>> 0 || 1; return function () { x ^= x << 13; x ^= x >>> 17; x ^= x << 5; return (x >>> 0) / 4294967296; }; }
  function foyers(carte, cas, opts) {
    opts = opts || {};
    var maxAires = opts.maxAires || 15, maxPop = opts.maxPop || 0.2, R = opts.simulations || 999, minCas = opts.minCas || 3;
    var U = carte.aires.filter(function (a) { return a.pop > 0; }).map(function (a) {
      var c = centre(a.g); return { cle: cle(a.z, a.n), aire: a.n, zone: a.z, pop: a.pop, x: c ? c[0] : 0, y: c ? c[1] : 0, cas: cas[cle(a.z, a.n)] || 0 };
    });
    var hors = Object.keys(cas).filter(function (k) { return cas[k] && !U.some(function (u) { return u.cle === k; }); })
      .reduce(function (t, k) { return t + cas[k]; }, 0);
    var n = U.length, N = U.reduce(function (t, u) { return t + u.cas; }, 0), P = U.reduce(function (t, u) { return t + u.pop; }, 0);
    var res = { N: N, P: P, hors: hors, foyers: [], fenetres: 0, simulations: R };
    if (N < minCas || n < 2) return res;
    var kx = Math.cos((U.reduce(function (t, u) { return t + u.y; }, 0) / n) * Math.PI / 180);
    // Fenêtres = listes d'indices (centre + voisines par distance croissante)
    var fen = [];
    U.forEach(function (u, i) {
      var ord = U.map(function (v, j) { var dx = (v.x - u.x) * kx, dy = v.y - u.y; return [dx * dx + dy * dy, j]; })
        .sort(function (a, b) { return a[0] - b[0]; });
      var liste = [], pop = 0;
      for (var k = 0; k < ord.length && liste.length < maxAires; k++) {
        var j = ord[k][1]; if (pop + U[j].pop > maxPop * P && liste.length) break;
        liste.push(j); pop += U[j].pop; fen.push({ centre: i, idx: liste.slice(), pop: pop });
      }
    });
    res.fenetres = fen.length;
    function llr(O, E) {
      if (O <= E) return 0;
      var a = O * Math.log(O / E), b = N - O > 0 ? (N - O) * Math.log((N - O) / (N - E)) : 0;
      return a + b;
    }
    function balayer(c) {
      var out = new Float64Array(fen.length);
      for (var f = 0; f < fen.length; f++) {
        var O = 0, L = fen[f].idx; for (var q = 0; q < L.length; q++) O += c[L[q]];
        out[f] = llr(O, N * fen[f].pop / P);
      }
      return out;
    }
    var obs = U.map(function (u) { return u.cas; });
    var L0 = balayer(obs);
    // Simulations sous l'hypothèse nulle (répartition des N cas proportionnelle à la population)
    var cum = [], s = 0; U.forEach(function (u) { s += u.pop; cum.push(s / P); });
    var rnd = alea(opts.graine || 20261119), maxSim = new Float64Array(R), c = new Int32Array(n);
    for (var r = 0; r < R; r++) {
      c.fill(0);
      for (var m = 0; m < N; m++) { var x = rnd(), lo = 0, hi = n - 1; while (lo < hi) { var mid = (lo + hi) >> 1; if (cum[mid] < x) lo = mid + 1; else hi = mid; } c[lo]++; }
      var best = 0;
      for (var f = 0; f < fen.length; f++) {
        var O = 0, Lf = fen[f].idx; for (var q = 0; q < Lf.length; q++) O += c[Lf[q]];
        var v = llr(O, N * fen[f].pop / P); if (v > best) best = v;
      }
      maxSim[r] = best;
    }
    // Foyers : fenêtres par LLR décroissant, sans chevauchement (foyers secondaires comme SaTScan)
    var ordre = Array.prototype.map.call(L0, function (v, f) { return [v, f]; }).filter(function (x) { return x[0] > 0; })
      .sort(function (a, b) { return b[0] - a[0]; });
    var pris = new Uint8Array(n);
    for (var t = 0; t < ordre.length && res.foyers.length < (opts.maxFoyers || 5); t++) {
      var F = fen[ordre[t][1]];
      if (F.idx.some(function (i) { return pris[i]; })) continue;
      var Obs = F.idx.reduce(function (a, i) { return a + U[i].cas; }, 0);
      if (Obs < minCas) continue;
      var rang = 1; for (var r2 = 0; r2 < R; r2++) if (maxSim[r2] >= ordre[t][0]) rang++;
      var pval = rang / (R + 1);
      if (pval > (opts.seuil || 0.05)) break; // les suivants ont un LLR plus faible : non significatifs
      F.idx.forEach(function (i) { pris[i] = 1; });
      var E = N * F.pop / P;
      res.foyers.push({
        aires: F.idx.map(function (i) { return U[i]; }), centre: U[F.centre], cas: Obs, attendus: E, pop: F.pop,
        rr: (Obs / E) / ((N - Obs) / (N - E || 1)), llr: ordre[t][0], p: pval,
        cles: F.idx.reduce(function (o, i) { o[U[i].cle] = 1; return o; }, {})
      });
    }
    return res;
  }

  var api = { propagation: propagation, etatSemaine: etatSemaine, ETATS: ETATS, lundi: lundi, foyers: foyers, stats: stats, synthese: synthese, dessiner: dessiner, legende: legende, cle: cle, norm: norm,
    INDICATEURS: INDICATEURS, STATUTS: STATUTS, statutDe: statutDe, ACTIVE: ACTIVE, FIN: FIN };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.MVECarte = api;
})(this);
