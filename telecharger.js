/* Téléchargement Excel commun aux applications MVE.
   v68 : seulement pour les listes où il y a quelque chose à corriger, à vérifier ou à relancer ; chaque application demande ses boutons.
   Toutes les lignes sont exportées (pas seulement celles affichées), selon les filtres et la recherche.
   Le fichier est fabriqué sur l'appareil, sans Internet. Aucun nom de patient n'est exporté. */
(function (root) {
  'use strict';
  var EPOCH = Date.UTC(1899, 11, 30), MAX = 32000; // une cellule Excel contient au plus 32 767 caractères
  var ICONE = '<svg viewBox="0 0 24 24" width="17" height="17" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 4v11M7.5 10.5 12 15l4.5-4.5M5 20h14"/></svg>';
  var FORMATS = { d: 'dd/mm/yyyy', h: 'dd/mm/yyyy hh:mm', p: '0.0%' };
  var nf = new Intl.NumberFormat('fr-FR');
  function $(s) { return typeof s === 'string' ? document.querySelector(s) : s; }
  function espaces(t) { return String(t == null ? '' : t).replace(/[\s\u00a0\u202f]+/g, ' ').trim(); }
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function slug(t) { return String(t).replace(/œ/g, 'oe').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^A-Za-z0-9]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 70); }
  var style = document.createElement('style');
  style.textContent = '.btn.dl{align-self:flex-start;width:auto;max-width:100%;min-height:42px;margin-top:8px;padding:6px 14px;font-size:14px;line-height:1.25;text-align:left}.btn.dl svg{flex:none}.btn.dl[disabled]{opacity:.5}.btn.dl[hidden]{display:none}';
  document.head.appendChild(style);

  var tt;
  function toast(m, ms) { var t = $('#toast'); if (!t) return; t.textContent = m; t.hidden = false; clearTimeout(tt); tt = setTimeout(function () { t.hidden = true; }, ms || 5000); }

  /* Filtres affichés en haut de l'écran : repris dans la feuille « À propos » et la zone dans le nom du fichier */
  function filtres() {
    return Array.prototype.map.call(document.querySelectorAll('#chips .chip'), function (c) { var t = espaces(c.textContent), i = t.indexOf(' : '); return i < 0 ? [t, ''] : [t.slice(0, i), t.slice(i + 3)]; });
  }
  function lieu() { var l = filtres().find(function (x) { return x[0] === 'Lieu'; }); return l && !/^Toutes/.test(l[1]) ? '_' + slug(l[1]) : ''; }
  function valeur(v) { return v === undefined || v === '' || (typeof v === 'number' && !isFinite(v)) ? null : typeof v === 'string' && v.length > MAX ? v.slice(0, MAX) + '… (suite coupée)' : v; }

  /* o = { nom, feuilles: [{ nom, colonnes: [[titre, largeur, type]], lignes: [[…]] }] } ou { nom, colonnes, lignes } ; type : d date, h date et heure, p pourcentage */
  function exporter(o) {
    try {
      var F = (typeof o.feuilles === 'function' ? o.feuilles() : o.feuilles) || [{ nom: o.feuille || o.nom, colonnes: o.colonnes, lignes: typeof o.lignes === 'function' ? o.lignes() : o.lignes }];
      if (!F[0].lignes.length) { toast('Rien à télécharger avec les filtres actuels.'); return null; }
      if (!root.XLSX) { toast('Le module Excel n’est pas chargé : rouvrez l’application avec Internet.', 6000); return null; }
      var wb = XLSX.utils.book_new(), pris = {};
      F.forEach(function (f, i) {
        if (i && !f.lignes.length) return;
        var t = [f.colonnes.map(function (c) { return c[0]; })].concat(f.lignes.map(function (l) { return f.colonnes.map(function (c, j) { return valeur(l[j]); }); }));
        var ws = XLSX.utils.aoa_to_sheet(t);
        f.colonnes.forEach(function (c, j) {
          if (!FORMATS[c[2]]) return;
          for (var r = 1; r < t.length; r++) { var x = ws[XLSX.utils.encode_cell({ r: r, c: j })]; if (x && x.t === 'n') x.z = FORMATS[c[2]]; }
        });
        ws['!cols'] = f.colonnes.map(function (c) { return { wch: c[1] || 16 }; });
        ws['!autofilter'] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: t.length - 1, c: f.colonnes.length - 1 } }) };
        var n = espaces(String(f.nom).replace(/[\[\]:*?\/\\]/g, ' ')).slice(0, 28) || 'Liste', b = n, k = 2;
        while (pris[b.toLowerCase()]) b = n + ' ' + k++;
        pris[b.toLowerCase()] = 1; XLSX.utils.book_append_sheet(wb, ws, b);
      });
      var d = new Date(), src = $('#src');
      var info = [['Application', document.title], ['Contenu', o.titre || o.nom]].concat(filtres(), (o.infos || []), [['Source', src ? espaces(src.textContent) : ''], ['Lignes', F[0].lignes.length],
        ['Téléchargé le', pad(d.getDate()) + '/' + pad(d.getMonth() + 1) + '/' + d.getFullYear() + ' à ' + pad(d.getHours()) + 'h' + pad(d.getMinutes())]]);
      var wi = XLSX.utils.aoa_to_sheet(info); wi['!cols'] = [{ wch: 22 }, { wch: 90 }]; XLSX.utils.book_append_sheet(wb, wi, 'À propos');
      var nom = slug(o.nom) + lieu() + '_' + d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()) + '.xlsx';
      XLSX.writeFile(wb, nom); toast('Fichier téléchargé : ' + nom);
      return nom;
    } catch (e) { toast('Téléchargement impossible : ' + (e && e.message ? e.message : e), 7000); return null; }
  }

  function bouton(id, texte, clic) {
    var b = document.createElement('button'); b.type = 'button'; b.id = id; b.className = 'btn ghost dl'; b.innerHTML = ICONE;
    b.appendChild(document.createElement('span')); b.lastChild.textContent = texte; b.dataset.texte = texte;
    b.addEventListener('click', function (e) { e.stopPropagation(); clic(); });
    return b;
  }
  /* Bouton de liste : créé une seule fois, placé avant (ou après) un élément */
  function liste(id, ancre, spec, apres, texte) {
    var a = $(ancre); if (!a || document.getElementById(id)) return;
    var b = bouton(id, texte || 'Télécharger la liste en Excel', function () { exporter(spec()); });
    a.parentNode.insertBefore(b, apres ? a.nextSibling : a);
  }
  function compter(id, n) {
    var b = document.getElementById(id); if (!b) return;
    b.hidden = !n; // rien à corriger : pas de bouton
    b.lastChild.textContent = b.dataset.texte + ' (' + nf.format(n) + ')';
  }
  /* Fenêtre d'un indicateur : liste des dossiers comptés */
  var defSpec = null;
  function definition(spec) {
    var s = $('#sheet-def'); if (!s) return;
    var b = document.getElementById('dl-def');
    if (!b) { b = bouton('dl-def', '', function () { if (defSpec) exporter(defSpec); }); b.style.margin = '0 0 8px'; s.insertBefore(b, s.querySelector(':scope > [data-close]')); }
    defSpec = spec && spec.n ? spec : null; b.hidden = !defSpec;
    if (defSpec) b.lastChild.textContent = 'Télécharger ' + (spec.quoi || 'la liste') + ' en Excel (' + nf.format(spec.n) + ')';
  }

  root.MVETelecharger = { exporter: exporter, bouton: bouton, liste: liste, compter: compter, definition: definition };
})(window);
