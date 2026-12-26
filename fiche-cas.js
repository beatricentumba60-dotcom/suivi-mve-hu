/* Synthèse d'un cas confirmé (onglet « Fiches » de Suivi MVE).
   1. rediger(cas, options) : données DHIS2 du cas → contenu de la synthèse (7 rubriques du modèle Word)
   2. docx(contenu) : contenu → fichier Word (.docx), fabriqué sur l'appareil, sans Internet
   Fonctions pures, sans accès réseau : rien n'est envoyé. */
(function (root) {
  'use strict';

  var NR = 'Non renseigné';
  var MOIS_MS = 864e5;

  /* ---------- Textes et dates ---------- */
  function vide(v) { return v == null || String(v).trim() === ''; }
  function net(v) { return vide(v) ? null : String(v).replace(/\s+/g, ' ').trim(); }
  function p2(n) { return (n < 10 ? '0' : '') + n; }
  function norm(s) { return String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-zA-Z0-9]+/g, ' ').trim().toLowerCase(); }
  // « aaaa-mm-jj » ou « aaaa-mm-jjThh:mm » (déjà en heure locale) → « jj/mm/aaaa »
  function date(t) { var m = t && String(t).match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? m[3] + '/' + m[2] + '/' + m[1] : null; }
  function heure(t) { var m = t && String(t).match(/T(\d{2}):(\d{2})/); return m && m[1] + m[2] !== '0000' ? m[1] + 'h' + m[2] : null; }
  function jour(t) { var m = t && String(t).match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? Date.UTC(+m[1], +m[2] - 1, +m[3]) / MOIS_MS : null; }
  function periode(d, f) { return !d ? (f ? 'jusqu’au ' + date(f) : null) : !f || date(f) === date(d) ? 'le ' + date(d) : 'du ' + date(d) + ' au ' + date(f); }
  // Lieux saisis en majuscules (« TOYOTA ») → « Toyota » ; les autres sont gardés tels quels
  function lieu(v) {
    v = net(v); if (!v) return null;
    return v === v.toUpperCase() ? v.toLowerCase().replace(/(^|[\s\-\/(])([a-zà-ÿ])/g, function (_, a, b) { return a + b.toUpperCase(); }) : v;
  }
  function minus(v) { v = net(v); if (v) v = v.replace(/\/Eleveur/, '/éleveur').replace(/^Etudiant/, 'Étudiant'); return v ? v.charAt(0).toLowerCase() + v.slice(1) : null; }
  function maj(v) { return v ? v.charAt(0).toUpperCase() + v.slice(1) : v; }
  function liste(t) { t = t.filter(Boolean); return t.length < 2 ? t.join('') : t.slice(0, -1).join(', ') + ' et ' + t[t.length - 1]; }
  function on(v) { return v === 'O' ? 'Oui' : v === 'N' ? 'Non' : v === 'Inc' ? 'Inconnu' : v === 'SPA' ? 'Ne sait pas' : NR; }
  function joindre(t, s) { return t.filter(Boolean).join(s == null ? ', ' : s); }
  function asZs(a, z) { return joindre([a && 'AS ' + lieu(a), z && 'ZS ' + lieu(z)]); }

  /* ---------- Signes cliniques, regroupés comme dans le modèle ---------- */
  var GENERAUX = [['FV', 'fièvre'], ['FAT', 'fatigue générale intense'], ['AN', 'perte d’appétit/anorexie']];
  var DIGESTIFS = [['VOM', 'nausées/vomissements'], ['HEMATEMESE', 'vomissements sanglants (hématémèse)'], ['VOMITO', 'vomissements noirâtres'],
    ['DIA', 'diarrhée'], ['MELENA', 'selles rouges ou noires (méléna)'], ['DA', 'douleurs abdominales'], ['DAV', 'difficultés à avaler'], ['HQ', 'hoquet']];
  var AUTRES = [['TX', 'toux'], ['DR', 'difficultés à respirer'], ['CONJ', 'conjonctivite'], ['ICT', 'ictère (conjonctives/gencives/peau)'],
    ['EC', 'éruptions cutanées'], ['CONF', 'confusion ou désorientation'], ['COMA', 'coma/perte de conscience']];
  var HEMO = [['HEMATEMESE', 'hématémèse'], ['VOMITO', 'vomissements noirâtres'], ['MELENA', 'méléna'], ['GENCIVES', 'saignements des gencives'],
    ['INJECTION', 'saignements aux sites d’injection'], ['EPISTAXIS', 'saignements du nez (épistaxis)'], ['HEMOPTYSIE', 'toux sanglante (hémoptysie)'],
    ['VAGINAL', 'saignements vaginaux en dehors des règles'], ['PURPURA', 'hématomes/pétéchies/purpura'], ['HEMATURIE', 'sang dans les urines (hématurie)'],
    ['HEMOAUTRE', 'autres signes hémorragiques']];
  function signes(c) {
    var a = {}; (c.sympt || []).forEach(function (k) { a[k] = 1; });
    var prendre = function (l) { return l.filter(function (x) { return a[x[0]]; }).map(function (x) { return x[1]; }); };
    var out = [], g = prendre(GENERAUX), d = prendre(DIGESTIFS), o = prendre(AUTRES), h = prendre(HEMO);
    if (a.FV && c.temp) g[0] = 'fièvre (' + c.temp + ' °C)';
    var dl = [], sites = [a.DT && 'thoraciques', a.DM && 'musculaires', a.DART && 'articulaires', a.DRO && 'rétro-orbitaires/photophobie'].filter(Boolean);
    if (a.CEP) dl.push('céphalées');
    if (sites.length) dl.push('douleurs ' + liste(sites));
    if (a.MG) dl.push('mal de gorge');
    if (c.symptAutre) o.push(minus(c.symptAutre));
    else if (a.AU) o.push('autres signes non hémorragiques (non précisés)');
    if (c.hemoAutre) h = h.filter(function (x) { return x !== 'autres signes hémorragiques'; }).concat(minus(c.hemoAutre));
    if (a.SAIGN) h.unshift('saignements');
    if (!h.length && a.SH) h.push('présents (non précisés)');
    if (g.length) out.push('Généraux : ' + g.join(', '));
    if (d.length) out.push('Digestifs : ' + d.join(', '));
    if (dl.length) out.push('Douleurs : ' + dl.join(', '));
    if (o.length) out.push('Autres : ' + o.join(', '));
    if (h.length) out.push('Signes hémorragiques : ' + liste(h));
    return out;
  }

  /* ---------- Laboratoire ---------- */
  function ordinal(n) { var x = parseInt(n, 10); return isNaN(x) ? null : x === 1 ? '1er' : x + 'e'; }
  // Prélèvement de la synthèse : le premier positif classé « Cas confirmé » (à défaut, le premier classé confirmé)
  function laboPrincipal(c) {
    var l = c.labo || [];
    return l.filter(function (x) { return x.cl === 'CC' && x.res === 'POS'; })[0] || l.filter(function (x) { return x.cl === 'CC'; })[0] || null;
  }
  var RES = { POS: 'POSITIF', NEG: 'NÉGATIF', INV: 'INVALIDE' };
  var CLASSE = { CC: 'CAS CONFIRMÉ', CP: 'CAS PROBABLE', CS: 'CAS SUSPECT', NC: 'NON CAS' };
  function nomLabo(x) {
    var v = net(x.nom); if (!v) return null;
    // Libellés usuels de la province, saisis en majuscules
    return v.replace(/\bDOKO\b/g, 'Doko').replace(/\bISIRO\b/g, 'Isiro').replace(/\bWAMBA\b/g, 'Wamba').replace(/\bLABO\b/g, 'Labo').replace(/\bWATSA\b/g, 'Watsa');
  }
  function typePrel(x) { return x.type ? minus(x.type).replace(/ecouvillon/gi, 'écouvillon') : null; }

  /* ---------- Parcours de soins ---------- */
  function estCTE(nom) { return /\bCTE\b|TRAITEMENT\s+(D.)?EBOLA/i.test(String(nom || '')); }
  function auLieu(nom) {
    if (/^CTE$/i.test(nom)) return 'au CTE (Centre de traitement Ebola)';
    if (/^(C[\s.]?|P\.?\s?S)/i.test(nom)) return (/^CL/i.test(nom) ? 'à la ' : 'au ') + nom;
    if (/^H/i.test(nom)) return 'à l’' + nom;
    return 'à ' + nom;
  }
  function etapesSoins(c) {
    var ev = [];
    (c.hosp || []).forEach(function (h) {
      if (vide(h.nom) && !h.d) return;
      var cte = estCTE(h.nom), quoi = cte ? 'Admission' : h.mode === 'H' && !cte ? 'Hospitalisation' : h.mode === 'A' ? 'Consultation ambulatoire' : 'Consultation/hospitalisation';
      var t = quoi + ' ' + (net(h.nom) ? auLieu(net(h.nom)) : '(établissement non précisé)');
      if (!cte && h.as) t += ' (AS ' + lieu(h.as) + (h.zs && norm(h.zs) !== norm(c.z) ? ', ZS ' + lieu(h.zs) : '') + ')';
      if (h.iso === true) t += ' – patient isolé';
      if (h.f && h.f !== h.d) t += ', jusqu’au ' + date(h.f);
      if (c.dds && h.d && jour(h.d) === jour(c.dds)) t += ', le jour du début des symptômes';
      ev.push({ d: h.d, t: t, cte: cte });
    });
    var P = c.pec || {}, S = c.issue || {};
    if (P.adm && !ev.some(function (x) { return x.cte && x.d && Math.abs(jour(x.d) - jour(P.adm)) <= 1; }))
      ev.push({ d: P.adm, cte: true, t: 'Admission ' + (net(P.cte) ? auLieu(net(P.cte)) : 'au CTE (Centre de traitement Ebola)') });
    if (P.sortie && P.statSortie !== 'DCD') ev.push({ d: P.sortie, t: 'Sortie du CTE' + (P.sortieLib ? ' – ' + minus(P.sortieLib) : '') });
    var dd = S.deces || (P.statSortie === 'DCD' ? P.sortie : null) || c.dDeces;
    if (dd) ev.push({ d: dd, t: 'Décès' + (S.lieuDeces ? ' (lieu : ' + minus(S.lieuDeces) + ')' : '') });
    return ev.map(function (x, i) { x.i = i; return x; }).sort(function (a, b) { return (jour(a.d) == null ? 1e9 : jour(a.d)) - (jour(b.d) == null ? 1e9 : jour(b.d)) || b.i - a.i; });
  }
  // Situation actuelle : 'deces', 'gueri', 'sorti', 'vivant' ou null
  function situation(c) {
    var P = c.pec || {}, S = c.issue || {};
    if (S.st === 'D' || S.deces || P.statSortie === 'DCD' || c.etat === 'DCD' || c.nature === 'DCD' || c.dDeces) return 'deces';
    if (P.statSortie === 'GR') return 'gueri';
    if (P.sortie || P.statSortie) return 'sorti';
    if (S.sortie) return 'sorti';
    if (S.st === 'V') return 'vivant';
    if (c.etat === 'Cas') return 'vivant';
    var L = laboPrincipal(c); return L && L.pat === 'V' ? 'vivant' : null;
  }
  // « Vivant » connu seulement par l'investigation, il y a plus de 21 jours, sans fiche d'issue : l'état actuel n'est pas connu
  function ancien(c, extrait) {
    var d = c.dInv || c.notif || c.insc;
    return situation(c) === 'vivant' && !(c.issue || {}).st && !!d && !!extrait && jour(extrait) - jour(d) > 21;
  }
  function auCTE(c) {
    var P = c.pec || {};
    return !!P.adm || c.orient === 'CTE' || (c.hosp || []).some(function (h) { return estCTE(h.nom); });
  }
  function isole(c) { return c.orient === 'CTE' || (c.hosp || []).some(function (h) { return h.iso === true; }) || !!(c.pec || {}).adm; }

  /* ---------- Exposition ---------- */
  function detailMalade(m) {
    return joindre([m.nom && net(m.nom), m.lien && 'lien : ' + minus(m.lien), m.ebola === true || m.epid ? 'cas de MVE' + (m.epid ? ' ' + net(m.epid) : '') : null,
      periode(m.d, m.f) && 'contact ' + periode(m.d, m.f), asZs(m.as, m.zs), m.vivant === 'DCD' ? 'personne décédée' + (m.dDeces ? ' le ' + date(m.dDeces) : '') : null,
      m.types && m.types.length ? 'contact de type ' + liste(m.types.map(function (t) { return String(t).replace(/\D/g, ''); })) : null]);
  }
  function oui(v, details) { return v === 'O' && details ? 'Oui – ' + details : on(v); }

  /* ---------- Rédaction ---------- */
  // o = { extrait : « aaaa-mm-jj » }
  function rediger(c, o) {
    o = o || {};
    var X = c.exp || {}, P = c.pec || {}, L = laboPrincipal(c), sit = situation(c);
    var fem = c.sexe === 'F', age = c.age != null && c.age > 0 ? c.age + ' an' + (c.age > 1 ? 's' : '') : c.ageM != null ? c.ageM + ' mois' : c.age === 0 ? 'moins d’un an' : null;
    var prov = (net(c.resProv) || net(c.prov) || '').replace(/^Haut[ -]Uel[eé]$/i, 'Haut-Uélé') || null;
    var as = c.resAS || c.a, zs = c.resZS || c.z, village = net(c.village);
    var prof = net(c.autreProf) || net(c.prof); if (/^autres?$/i.test(prof || '') && net(c.metier)) prof = net(c.metier);
    if (/^autres?$/i.test(prof || '')) prof = 'Autre (non précisée)';
    var tr = c.transport ? minus(c.transport).replace(/^taxi[ -]?moto$/, 'taxi-moto') : null;
    var occTxt = (c.occ || []).filter(function (x) { return x && norm(x) !== norm(prof) && !/^autre/i.test(x); }).map(minus);
    var occ = occTxt.concat(tr, c.commerce ? minus(c.commerce) : null).filter(Boolean);
    var numero = joindre(c.alerte && c.epid && norm(c.alerte) !== norm(c.epid) ? [net(c.alerte), net(c.epid)] : [net(c.epid) || net(c.alerte)], ' / ') || NR;
    var srcTxt = net(c.src) && !/^autres?$/i.test(c.src) ? net(c.src) : net(c.autreSrc) || net(c.src);

    /* 1. Résumé */
    var qui = c.age != null && c.age < 18 || c.age == null && c.ageM != null ? (fem ? 'Fille' : c.sexe === 'M' ? 'Garçon' : 'Enfant') : fem ? 'Femme' : c.sexe === 'M' ? 'Homme' : 'Personne';
    if (qui === 'Garçon' || qui === 'Fille') qui = (c.age != null && c.age >= 15) ? (fem ? 'Adolescente' : 'Adolescent') : qui;
    var e = fem || qui === 'Personne' ? 'e' : '';
    var profTxt = prof && !/pas d.occupation|sais pas|^autre \(/i.test(prof) ? minus(prof) : null;
    var ph = [];
    ph.push(qui + (age ? (age === 'moins d’un an' ? ' de ' : ' de ') + age : '') +
      (profTxt ? ', ' + [profTxt].concat(occTxt).join('/') : occTxt.length ? ', ' + occTxt.join('/') : '') + ((profTxt || occTxt.length) && tr ? ' (' + tr + ')' : '') +
      ', résidant ' + (village ? 'au village ' + village + ' (' + joindre([asZs(as, zs), prov]) + ')' : 'dans l’' + joindre([asZs(as, zs), prov])) + '.');
    var deQui = { 'communaute': 'par la communauté', 'reco': 'par un relais communautaire', 'recherche active': 'par la recherche active', 'numero vert': 'par le numéro vert',
      'ess': 'par un établissement de soins', 'cte ct': 'par un CTE/CT', 'comite de veille': 'par le comité de veille', 'morgue': 'par la morgue', 'poe poc': 'par un point d’entrée/de contrôle' };
    var par = srcTxt ? deQui[norm(srcTxt)] || '(source : ' + srcTxt + ')' : '';
    var natDec = c.nature === 'DCD';
    ph.push((c.dds ? 'Début des symptômes le ' + date(c.dds) + ', alerte' : 'Date de début des symptômes non renseignée ; alerte') + ' notifiée' + (par ? ' ' + par : '') +
      (c.notif ? ' le ' + date(c.notif) : '') + (c.concl === 'VAL' ? ' et validée' + (natDec ? ' en tant que décès' : c.nature === 'Cas' ? ' en tant que cas' : '') : '') + '.');
    if (L) {
      var rang = { '1er': 'Premier prélèvement', '2e': 'Deuxième prélèvement', '3e': 'Troisième prélèvement' }[ordinal(L.n)] || (ordinal(L.n) ? ordinal(L.n) + ' prélèvement' : 'Prélèvement');
      ph.push(rang + (typePrel(L) ? (/^autre/.test(typePrel(L)) ? '' : (/^[aeiouyéè]/.test(typePrel(L)) ? ' par ' : ' de ') + typePrel(L)) : '') + (L.dp ? ' le ' + date(L.dp) : '') +
        (nomLabo(L) ? ', analysé par le laboratoire ' + nomLabo(L).replace(/^labo(ratoire)?\s+/i, '') : '') + ' : résultat ' + (RES[L.res] || 'non renseigné') + '.');
      ph.push('Le cas est classé « Cas confirmé ».');
    }
    var pat = fem ? 'La patiente' : 'Le patient', dd = (c.issue || {}).deces || (P.statSortie === 'DCD' ? P.sortie : null) || c.dDeces;
    if (sit === 'deces') ph.push(pat + ' est décédé' + (fem ? 'e' : '') + (dd ? ' le ' + date(dd) : '') + '.');
    else if (sit === 'gueri') ph.push(pat + ' est guéri' + (fem ? 'e' : '') + (P.sortie ? ' et sorti' + (fem ? 'e' : '') + ' du CTE le ' + date(P.sortie) : '') + '.');
    else if (sit === 'sorti') ph.push(pat + ' est sorti' + (fem ? 'e' : '') + (P.sortie ? ' du CTE le ' + date(P.sortie) : (c.issue || {}).sortie ? ' de l’hôpital le ' + date(c.issue.sortie) : '') +
      (P.sortieLib ? ' (' + minus(P.sortieLib) + ')' : '') + '.');
    else if (sit === 'vivant' && ancien(c, o.extrait)) ph.push(pat + ' était vivant' + (fem ? 'e' : '') + (auCTE(c) ? ' et isolé' + (fem ? 'e' : '') + ' au CTE' : isole(c) ? ' et isolé' + (fem ? 'e' : '') : '') + ' lors de l’investigation ; l’issue n’est pas renseignée dans DHIS2.');
    else if (sit === 'vivant') ph.push(pat + ' est vivant' + (fem ? 'e' : '') + (auCTE(c) ? ' et isolé' + (fem ? 'e' : '') + ' au CTE' : isole(c) ? ' et isolé' + (fem ? 'e' : '') : '') + '.');
    var expos = [X.connu === 'O' && 'contact connu d’un cas', X.contact === 'O' && 'contact avec un malade', X.funer === 'O' && 'participation à des funérailles', X.voyage === 'O' && 'voyage hors du village',
      X.tradi === 'O' && 'consultation d’un tradipraticien ou d’une maison de prière', X.animaux === 'O' && 'contact avec des animaux ou de la viande crue'].filter(Boolean);
    var toutNon = ['connu', 'contact', 'funer', 'voyage', 'tradi', 'animaux'].every(function (k) { return X[k] === 'N'; });
    if (expos.length) ph.push('Exposition' + (expos.length > 1 ? 's' : '') + ' rapportée' + (expos.length > 1 ? 's' : '') + ' : ' + liste(expos) + '. Lien épidémiologique ' +
      (c.lien === 'O' ? 'établi' : c.lien === 'N' ? 'non établi' : 'non précisé') + '.');
    else if (c.lien === 'O') ph.push('Un lien épidémiologique est établi, sans exposition précisée dans la fiche.');
    else if (toutNon && c.lien === 'N') ph.push('Aucun lien épidémiologique ni exposition à risque n’a été identifié à ce stade.');
    else ph.push('Aucune exposition à risque n’est rapportée dans la fiche, dont les rubriques d’exposition sont incomplètes.');

    /* 2. Identification */
    var sexe = c.sexe === 'M' ? 'Masculin' : fem ? 'Féminin' : NR;
    var adresse = joindre([village && 'Village ' + village, as && 'AS ' + lieu(as), zs && 'ZS ' + lieu(zs)], ' / ');
    adresse = (adresse || NR) + (prov ? ', province du ' + prov : '') + ', ' + (vide(c.resPays) || norm(c.resPays).indexOf('congo') >= 0 ? 'RDC' : net(c.resPays));
    var vac = c.vacc === 'O' ? 'Vacciné' + (fem ? 'e' : '') + (c.vaccDate ? ' (' + (c.vaccNb ? c.vaccNb + ' dose' + (c.vaccNb > 1 ? 's' : '') + ', ' : '') + '1re dose le ' + date(c.vaccDate) + ')' : c.vaccNb ? ' (' + c.vaccNb + ' dose' + (c.vaccNb > 1 ? 's' : '') + ')' : '')
      : c.vacc === 'N' ? 'Non vacciné' + (fem ? 'e' : '') : c.vacc === 'Inc' ? 'Inconnu' : NR;
    var ident = [
      ['Nom complet', net(c.nom) || NR],
      ['Sexe / Âge', sexe + ' / ' + (age || 'âge non renseigné')],
      ['Profession', (prof ? maj(prof) : occ.length ? '' : NR) + (occ.length ? (prof ? ' (occupation : ' + occ.join(', ') + ')' : maj(occ.join(', '))) : '')],
      ['Chef de famille', net(c.chef) || NR],
      ['Adresse', adresse],
      ['N° d’alerte / N° EPID', numero],
      ['Unité d’organisation', net(c.ou) || NR],
      ['Statut vaccinal MVE', vac]
    ];
    if (fem && (c.enceinte === 'O' || c.allaite === true)) ident.push(['Grossesse / allaitement', liste([c.enceinte === 'O' && 'Enceinte', c.allaite === true && 'Allaitante'])]);

    /* 3. Alerte et investigation */
    var inv = net(c.inv) || net(c.fNom), memeRole = !net(c.inv) || !net(c.fNom) || norm(c.inv) === norm(c.fNom), role = memeRole ? minus((net(c.fRole) || '').toLowerCase()) : null;
    var tel = net(c.invTel) || (memeRole ? net(c.fTel) : null);
    var alerte = [
      ['Source de l’alerte', srcTxt || c.ra != null ? joindre([srcTxt || NR, 'alerte détectée par la RA : ' + (c.ra === true ? 'Oui' : c.ra === false ? 'Non' : 'non renseigné')], ' – ') : NR],
      ['Date de notification', c.notif ? date(c.notif) + (heure(c.notif) ? ' à ' + heure(c.notif) : '') + (c.dInv ? ' (investigation le ' + date(c.dInv) + ')' : '') : NR],
      ['Nature de l’alerte', c.nature === 'DCD' ? 'Décès' : c.nature || NR],
      ['Conclusion de l’alerte', { VAL: 'Validée', INV: 'Invalidée', Enc: 'En cours d’investigation', Ninv: 'Non investiguée' }[c.concl] || NR],
      ['Investigateur', inv ? inv + (role ? ' (rôle : ' + role + ')' : '') + (tel ? ' – tél. ' + tel : '') : NR],
      ['Informations fournies par', c.info === 'P' ? (fem ? 'La patiente' : 'Le patient') : c.info === 'R' ? 'Un représentant' + (joindre([net(c.infoNom), c.infoLien && 'lien : ' + minus(c.infoLien)]) ? ' (' + joindre([net(c.infoNom), c.infoLien && 'lien : ' + minus(c.infoLien)]) + ')' : '') : NR],
      ['Date d’inscription', c.insc ? date(c.insc) + ({ ACTIVE: ' – inscription active', COMPLETED: ' – inscription complétée', CANCELLED: ' – inscription annulée' }[c.inscSt] || '') : NR]
    ];

    /* 4. Tableau clinique */
    var sg = signes(c);
    var clin = 'Date de début des symptômes : ' + (date(c.dds) || 'non renseignée') + '. ' + (sg.length ? 'Signes rapportés lors de l’investigation :' : 'Aucun signe clinique n’est renseigné dans la fiche d’investigation.');

    /* 5. Parcours de soins */
    var soins = etapesSoins(c).map(function (x) { return [date(x.d) || 'Date non renseignée', x.t]; });
    var modes = {}; (c.hosp || []).forEach(function (h) { if (h.mode) modes[h.mode === 'H' ? 'Hospitalisation' : 'Ambulatoire'] = 1; });
    var mode = Object.keys(modes); if (!mode.length && P.adm) mode = ['Hospitalisation'];
    if (!soins.length) soins.push(['Soins reçus', c.soins === false ? 'Aucune consultation ni hospitalisation au moment de la notification' : NR]);
    soins.push(['Mode de prise en charge', mode.join(' puis ') || NR]);
    soins.push(['Moyen de transport utilisé', tr ? maj(tr) : NR]);
    var orient = { CTE: 'en isolement au CTE', PREL: 'prélevé en communauté', RTP: 'refus de transfert et de prélèvement', TCTE: 'transféré au CTE' }[c.orient];
    soins.push(['État au moment de l’investigation', c.etat === 'DCD' ? 'Décès' + (c.dDeces ? ' (le ' + date(c.dDeces) + ')' : '') : c.etat === 'Cas' ? 'Cas – vivant' + (orient ? ', ' + orient : isole(c) ? ', en isolement' + (auCTE(c) ? ' au CTE' : '') : '') : NR]);
    var issue = sit === 'deces' && c.etat !== 'DCD' ? 'Décédé' + (fem ? 'e' : '') + (dd ? ' le ' + date(dd) : '') : sit === 'gueri' ? 'Guéri' + (fem ? 'e' : '') + (P.sortie ? ', sorti' + (fem ? 'e' : '') + ' le ' + date(P.sortie) : '')
      : sit === 'sorti' ? 'Sorti' + (fem ? 'e' : '') + (P.sortie || (c.issue || {}).sortie ? ' le ' + date(P.sortie || c.issue.sortie) : '') + (P.sortieLib ? ' – ' + minus(P.sortieLib) : '') : null;
    if (issue) soins.push(['Issue', issue]);

    /* 6. Exposition */
    var malades = (X.malades || []).map(detailMalade).filter(Boolean).join(' ; ');
    var funer = (X.funers || []).map(function (f) {
      return joindre([net(f.nom), f.lien && 'lien : ' + minus(f.lien), periode(f.d, f.f), asZs(f.as, f.zs), f.epid && 'cas de MVE ' + net(f.epid), f.corps === true ? 'a porté ou touché le corps' : f.corps === false ? 'n’a pas touché le corps' : null]);
    }).filter(Boolean).join(' ; ');
    var malA = joindre([X.malAS && lieu(X.malAS), X.malZS && '(ZS ' + lieu(X.malZS) + ')'], ' ');
    var voy = X.voyage === 'O' ? joindre([net(X.vVillage), asZs(X.vAS), periode(X.vD, X.vF)]) : '';
    var tradi = X.tradi === 'O' ? joindre([net(X.tNom), net(X.pNom), net(X.tVillage) || net(X.pVillage), date(X.tDate || X.pDate) && 'le ' + date(X.tDate || X.pDate)]) : '';
    var expo = [
      ['Contact connu d’un cas', on(X.connu) + (X.connu === 'O' && X.suivi ? (X.suivi === 'O' ? ' – contact suivi' : X.suivi === 'N' ? ' – contact non suivi' : '') : '')],
      ['Contact avec un malade Ebola / suspect / malade', oui(X.contact, malades)],
      ['Participation à des funérailles', oui(X.funer, funer)],
      ['Voyage hors du village', on(X.voyage) + (voy ? ' – ' + voy : '') + (malA ? ' – tombé' + (fem ? 'e' : '') + ' malade à ' + malA : '')],
      ['Consultation tradipraticien / maison de prière', oui(X.tradi, tradi)],
      ['Contact avec animaux / viande crue', oui(X.animaux, (X.especes || []).join(', '))],
      ['Lien épidémiologique', { O: 'Établi', N: 'Non établi', SPA: 'Inconnu (ne sait pas)' }[c.lien] || NR]
    ];
    if (X.visite === 'O') expo.splice(4, 0, ['Visite ou soins dans un hôpital avant la maladie', oui('O', joindre([net(X.hNom), periode(X.hD, X.hF), X.hAS && 'AS ' + lieu(X.hAS)]))]);

    /* 7. Laboratoire */
    var labo = L ? [
      ['Prélèvement', joindre([(ordinal(L.n) ? ordinal(L.n) + ' prélèvement' : 'Prélèvement'), joindre([typePrel(L), L.pat === 'V' ? (fem ? 'patiente vivante' : 'patient vivant') : L.pat === 'D' ? (fem ? 'patiente décédée' : 'patient décédé') : null])], ' – ')],
      ['Identifiant labo', net(L.id) || NR],
      ['Date de prélèvement', date(L.dp) || NR],
      ['Réception / analyse', (date(L.rec) || NR) + ' / ' + (date(L.an) || NR)],
      ['Laboratoire', nomLabo(L) || NR],
      ['Résultat final', RES[L.res] || NR],
      ['Classification finale', 'CAS CONFIRMÉ']
    ] : [['Résultat final', NR], ['Classification finale', 'CAS CONFIRMÉ']];
    (c.labo || []).forEach(function (x) {
      if (x === L) return;
      labo.push([(ordinal(x.n) ? ordinal(x.n) + ' prélèvement' : 'Autre prélèvement'), joindre([date(x.dp) || 'date non renseignée', RES[x.res] ? 'résultat ' + RES[x.res] : 'résultat non renseigné'], ' – ') + (nomLabo(x) ? ' (' + nomLabo(x) + ')' : '')]);
    });

    return {
      titre: 'Synthèse de cas – Maladie à Virus Ebola (MVE)',
      sousTitre: joindre([net(c.nom), 'N° EPID ' + (net(c.epid) || net(c.alerte) || 'non renseigné')], ' · '),
      source: 'Source : DHIS2 Capture (EZD SNIS), programme « MVE – Notification d’alerte et investigation de cas ». Données extraites le ' + (date(o.extrait) || '–') + '.',
      sections: [
        { titre: '1. Résumé', texte: ph.join(' ') },
        { titre: '2. Identification', lignes: ident },
        { titre: '3. Alerte et investigation', lignes: alerte },
        { titre: '4. Tableau clinique', intro: clin, puces: sg },
        { titre: '5. Parcours de soins', lignes: soins },
        { titre: '6. Exposition et lien épidémiologique', lignes: expo },
        { titre: '7. Laboratoire', lignes: labo }
      ]
    };
  }

  /* Points à contrôler dans DHIS2 avant de diffuser (affichés dans l'application, pas dans le document) */
  function controles(c, extrait) {
    var out = [], L = laboPrincipal(c), l = (c.labo || []).filter(function (x) { return x.cl; }), der = l[l.length - 1];
    var P = c.pec || {}, dd = (c.issue || {}).deces || c.dDeces;
    if (ancien(c, extrait)) out.push('Issue non renseignée : ni statut final ni sortie du CTE, plus de 21 jours après l’investigation.');
    if (!c.dds) out.push('Date de début des symptômes absente.');
    if (c.dds && c.notif && jour(c.notif) < jour(c.dds)) out.push('Alerte notifiée (' + date(c.notif) + ') avant le début des symptômes (' + date(c.dds) + ').');
    if (L && L.res !== 'POS') out.push('Classé « Cas confirmé » sans résultat final positif sur ce prélèvement.');
    if (der && der.cl !== 'CC') out.push('La dernière fiche de laboratoire porte la classification « ' + CLASSE[der.cl].toLowerCase() + ' ».');
    if (L && L.dp && L.an && jour(L.an) < jour(L.dp)) out.push('Analyse datée avant le prélèvement.');
    if (c.etat === 'DCD' && ((c.issue || {}).st === 'V' || P.statSortie === 'GR')) out.push('Décès à l’investigation mais patient vivant ou guéri dans les fiches suivantes.');
    if (P.statSortie === 'GR' && ((c.issue || {}).st === 'D' || dd)) out.push('Sortie « guéri » mais décès enregistré.');
    if (c.nature === 'Cas' && dd && c.dds && jour(dd) < jour(c.dds)) out.push('Décès daté avant le début des symptômes.');
    return out;
  }

  /* ---------- Fichier Word ---------- */
  function x(s) {
    return String(s == null ? '' : s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '').replace(/[\ud800-\udbff](?![\udc00-\udfff])|(^|[^\ud800-\udbff])[\udc00-\udfff]/g, '$1')
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  var W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"', XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  function run(t, pr) { return '<w:r>' + (pr ? '<w:rPr>' + pr + '</w:rPr>' : '') + '<w:t xml:space="preserve">' + x(t) + '</w:t></w:r>'; }
  function par(t, ppr, rpr) { return '<w:p>' + (ppr ? '<w:pPr>' + ppr + '</w:pPr>' : '') + run(t, rpr) + '</w:p>'; }
  var BORD = ['top', 'left', 'bottom', 'right'].map(function (c) { return '<w:' + c + ' w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'; }).join('');
  var MARGE = '<w:tcMar><w:top w:w="60" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tcMar>';
  function cellule(t, l, tete, suite) {
    return '<w:tc><w:tcPr><w:tcW w:w="' + l + '" w:type="dxa"/><w:tcBorders>' + BORD + '</w:tcBorders>' + (tete ? '<w:shd w:val="clear" w:color="auto" w:fill="EAF1F8"/>' : '') + MARGE + '</w:tcPr>' +
      par(t, suite ? '<w:keepNext/>' : '', (tete ? '<w:b/><w:bCs/>' : '') + '<w:sz w:val="20"/><w:szCs w:val="20"/>') + '</w:tc>';
  }
  function tableau(lignes) {
    return '<w:tbl><w:tblPr><w:tblW w:w="9026" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="10" w:type="dxa"/><w:right w:w="10" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="0480" w:firstRow="0" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="3400"/><w:gridCol w:w="5626"/></w:tblGrid>' +
      lignes.map(function (r, i) { var s = i < lignes.length - 1; return '<w:tr><w:trPr><w:cantSplit/></w:trPr>' + cellule(r[0], 3400, true, s) + cellule(r[1], 5626, false, s) + '</w:tr>'; }).join('') + '</w:tbl>';
  }
  function documentXml(d) {
    var b = par(d.titre, '<w:pStyle w:val="Titre"/>') + par(d.sousTitre, '<w:spacing w:after="120"/>', '<w:b/><w:bCs/>') +
      par(d.source, '<w:spacing w:after="120"/>', '<w:i/><w:iCs/><w:color w:val="595959"/><w:sz w:val="18"/><w:szCs w:val="18"/>');
    d.sections.forEach(function (s) {
      b += par(s.titre, '<w:pStyle w:val="Titre1"/>');
      if (s.texte != null) b += par(s.texte, '<w:spacing w:after="120"/><w:jc w:val="both"/>');
      if (s.intro != null) b += par(s.intro, '<w:spacing w:after="120"/>');
      (s.puces || []).forEach(function (t) { b += par(t, '<w:pStyle w:val="Paragraphedeliste"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:spacing w:after="60"/>'); });
      if (s.lignes) b += tableau(s.lignes);
    });
    return XML + '<w:document ' + W + '><w:body>' + b + '<w:p><w:pPr><w:spacing w:after="0"/></w:pPr></w:p>' +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1200" w:right="1440" w:bottom="1200" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>';
  }
  var STYLES = XML + '<w:styles ' + W + '><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="fr-FR" w:eastAsia="fr-FR" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Titre"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="10"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:after="80"/></w:pPr><w:rPr><w:b/><w:bCs/><w:color w:val="1F3864"/><w:sz w:val="36"/><w:szCs w:val="36"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Titre1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="280" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:bCs/><w:color w:val="1F3864"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Paragraphedeliste"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:qFormat/></w:style></w:styles>';
  var NUMEROS = XML + '<w:numbering ' + W + '><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="540" w:hanging="280"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>';
  var REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', PKG = 'http://schemas.openxmlformats.org/package/2006/', CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
  function parties(d, maintenant) {
    var t = (maintenant || new Date()).toISOString().slice(0, 19) + 'Z';
    return [
      ['[Content_Types].xml', XML + '<Types xmlns="' + PKG + 'content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/word/document.xml" ContentType="' + CT + 'document.main+xml"/><Override PartName="/word/styles.xml" ContentType="' + CT + 'styles+xml"/><Override PartName="/word/numbering.xml" ContentType="' + CT + 'numbering+xml"/>' +
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>'],
      ['_rels/.rels', XML + '<Relationships xmlns="' + PKG + 'relationships"><Relationship Id="rId1" Type="' + REL + '/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="' + PKG + 'relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>'],
      ['word/document.xml', documentXml(d)],
      ['word/_rels/document.xml.rels', XML + '<Relationships xmlns="' + PKG + 'relationships"><Relationship Id="rId1" Type="' + REL + '/styles" Target="styles.xml"/><Relationship Id="rId2" Type="' + REL + '/numbering" Target="numbering.xml"/></Relationships>'],
      ['word/styles.xml', STYLES], ['word/numbering.xml', NUMEROS],
      ['docProps/core.xml', XML + '<cp:coreProperties xmlns:cp="' + PKG + 'metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>' + x(d.titre) +
        '</dc:title><dc:creator>Suivi MVE</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">' + t + '</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">' + t + '</dcterms:modified></cp:coreProperties>']
    ];
  }
  // Archive zip sans compression (suffisant pour un document de deux pages)
  var CRC = (function () { var t = [], n, k, c; for (n = 0; n < 256; n++) { c = n; for (k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  function crc32(b) { var c = 0xffffffff; for (var i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; }
  function zip(fichiers, m) {
    var enc = new TextEncoder(), loc = [], cen = [], pos = 0, taille = 0;
    var T = (m.getHours() << 11) | (m.getMinutes() << 5) | (m.getSeconds() >> 1), D = ((m.getFullYear() - 1980) << 9) | ((m.getMonth() + 1) << 5) | m.getDate();
    fichiers.forEach(function (f) {
      var n = enc.encode(f[0]), d = enc.encode(f[1]), crc = crc32(d);
      var a = new DataView(new ArrayBuffer(30)), b = new DataView(new ArrayBuffer(46));
      a.setUint32(0, 0x04034b50, true); a.setUint16(4, 20, true); a.setUint16(6, 0x0800, true); a.setUint16(10, T, true); a.setUint16(12, D, true); a.setUint32(14, crc, true);
      a.setUint32(18, d.length, true); a.setUint32(22, d.length, true); a.setUint16(26, n.length, true);
      b.setUint32(0, 0x02014b50, true); b.setUint16(4, 20, true); b.setUint16(6, 20, true); b.setUint16(8, 0x0800, true); b.setUint16(12, T, true); b.setUint16(14, D, true); b.setUint32(16, crc, true);
      b.setUint32(20, d.length, true); b.setUint32(24, d.length, true); b.setUint16(28, n.length, true); b.setUint32(42, pos, true);
      loc.push(new Uint8Array(a.buffer), n, d); cen.push(new Uint8Array(b.buffer), n);
      pos += 30 + n.length + d.length; taille += 46 + n.length;
    });
    var z = new DataView(new ArrayBuffer(22));
    z.setUint32(0, 0x06054b50, true); z.setUint16(8, fichiers.length, true); z.setUint16(10, fichiers.length, true); z.setUint32(12, taille, true); z.setUint32(16, pos, true);
    var tout = loc.concat(cen, [new Uint8Array(z.buffer)]), out = new Uint8Array(pos + taille + 22), i = 0;
    tout.forEach(function (u) { out.set(u, i); i += u.length; });
    return out;
  }
  function docx(d, maintenant) { var m = maintenant || new Date(); return zip(parties(d, m), m); }
  function nomFichier(c, nomSaisi) {
    var n = net(nomSaisi) || net(c.nom), base = n && n !== NR ? n.split(' ').slice(0, 2).join(' ') : c.epid || c.alerte || 'MVE';
    return 'Synthese_cas_' + base.normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^A-Za-z0-9-]+/g, '_').replace(/^_+|_+$/g, '') + '.docx';
  }

  var API = { rediger: rediger, controles: controles, docx: docx, nomFichier: nomFichier, situation: situation, ancien: ancien, laboPrincipal: laboPrincipal, date: date, jour: jour, NR: NR };
  root.MVEFiche = API;
  if (typeof module !== 'undefined' && module.exports) module.exports = API;
})(typeof window !== 'undefined' ? window : globalThis);
