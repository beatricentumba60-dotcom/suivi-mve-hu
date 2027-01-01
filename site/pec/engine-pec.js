/* Moteur de calcul « Prise en charge MVE » : statut final des patients, prise en charge au CTE
   et contrôles de qualité des deux fiches DHIS2 (« Statut final du patient » et « Prise en charge »).
   Dates = numéros de série Excel (jours). Aucun nom n'est lu ni conservé. */
(function (root) {
  'use strict';

  var ZONES = ['Aba', 'Boma Mangbetu', 'Doruma', 'Dungu', 'Faradje', 'Gombari', 'Isiro',
    'Makoro', 'Niangara', 'Pawa', 'Rungu', 'Wamba', 'Watsa'];
  var EPOCH = Date.UTC(1899, 11, 30);
  var SEUILS = { sejourMax: 42, sansStatut: 42, vert: 0.9, orange: 0.8 };
  var COLS = {
    enr: 'Enrollment', epid: 'N° Epid', zone: 'Zone de santé', aire: 'Aire de santé', sexe: 'Sexe', age: 'Âge (ans)', ageM: 'Âge (mois)',
    dNotif: 'Date notification', dDds: 'Date début symptômes', classif: 'Classification finale', dLabo: 'Date résultat labo',
    sfFiche: 'Fiche statut final', statut: 'Statut final', dConf: 'Date confirmation', hemo: 'Signes hémorragiques', hopital: 'Hôpital',
    dSortIso: 'Date sortie isolement', dSortHop: 'Date sortie hôpital', dDeces: 'Date décès', lieuDeces: 'Lieu décès',
    pecFiche: 'Fiche prise en charge', dAdm: 'Date admission', dSortie: 'Date sortie', sortie: 'Statut sortie', avant: 'Statut avant admission',
    prov: 'Provenance', ess: 'Référé par', dRefer: 'Date référencement', cte: 'CTE', nutA: 'Nutrition admission', menA: 'Mental admission',
    nutS: 'Nutrition sortie', menS: 'Mental sortie', appetit: 'Appétit', malnut: 'Malnutrition', vacc: 'Vaccination Ebola',
    psy: 'Soutien psychosocial', therapie: 'Thérapie spécifique', comorb: 'Comorbidités', signes: 'Signes cliniques', trait: 'Traitements',
    comp: 'Complications', extrait: 'Extrait le',
    alerteDeces: 'Alerte décès' // v62 : alerte validée de nature « Décès » (Oui/Non) ; vide si non lue
  };
  var DATES = ['dNotif', 'dDds', 'dLabo', 'dConf', 'dSortIso', 'dSortHop', 'dDeces', 'dAdm', 'dSortie', 'dRefer'];
  var LISTES = ['comorb', 'signes', 'trait', 'comp'];
  var TRANCHES = ['0-4', '5-14', '15-24', '25-44', '45-64', '65+', 'Âge inconnu'];
  var ISSUES = [
    ['GR', 'Guéri(e)'], ['DCD', 'Décédé(e)'], ['ENCOURS', 'En cours d’hospitalisation'], ['AUTRE', 'Autre sortie (évadé, transféré…)'],
    ['NC', 'Sorti non-cas'], ['VIVANT', 'Vivant, sortie non précisée'], ['INCONNU', 'Issue non renseignée']
  ];
  var POPS = { conf: 'Cas confirmés', cp: 'Confirmés + probables', admis: 'Tous les patients admis', tous: 'Tous les patients' };

  /* ---------- Outils ---------- */
  function norm(s) { return String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toLowerCase(); }
  function blank(v) { return v == null || (typeof v === 'string' && v.trim() === ''); }
  function eq(v, t) { return !blank(v) && norm(v) === norm(t); }
  function num(v) { return typeof v === 'number' && !isNaN(v) ? v : (typeof v === 'string' && v.trim() !== '' && !isNaN(+v) ? +v : null); }
  function txt(v) { return blank(v) ? null : String(v).trim(); }
  function toSerial(v, keepTime) {
    if (blank(v)) return null;
    var s = null, m, t;
    if (typeof v === 'number') s = v;
    else if (v instanceof Date) s = (v.getTime() - v.getTimezoneOffset() * 60000 - EPOCH) / 864e5;
    else if ((m = (t = String(v).trim()).match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2}))?/))) s = (Date.UTC(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0)) - EPOCH) / 864e5;
    else if ((m = t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/))) s = (Date.UTC(+m[3], +m[2] - 1, +m[1]) - EPOCH) / 864e5;
    else if (!isNaN(+t)) s = +t;
    if (s == null || isNaN(s)) return null;
    return keepTime ? s : Math.floor(s + 1e-9);
  }
  function serialToUTC(s) { return new Date(EPOCH + s * 864e5); }
  function nowSerial() { var d = new Date(); return (d.getTime() - d.getTimezoneOffset() * 60000 - EPOCH) / 864e5; }
  function lundi(s) { return s - ((serialToUTC(s).getUTCDay() + 6) % 7); }
  function tranche(a) { return a == null ? 'Âge inconnu' : a < 5 ? '0-4' : a < 15 ? '5-14' : a < 25 ? '15-24' : a < 45 ? '25-44' : a < 65 ? '45-64' : '65+'; }
  function liste(v) { return blank(v) ? [] : String(v).split(';').map(function (x) { return x.trim(); }).filter(Boolean); }
  function median(v) { if (!v.length) return null; var s = v.slice().sort(function (a, b) { return a - b; }), m = s.length >> 1; return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; }
  function ratio(a, b) { return b ? a / b : null; }
  function cnt(rows, f) { var n = 0; for (var i = 0; i < rows.length; i++) if (f(rows[i])) n++; return n; }
  function titre(s) { return s.toLowerCase().replace(/(^|[\s'’-])([a-zàâçéèêëîïôûùüÿ])/g, function (m, a, b) { return a + b.toUpperCase(); }); }
  function nomCTE(v) { // « CTE BAVIERE », « BAVIERE », « Cte Bavière » → « CTE Bavière »
    var t = txt(v); if (!t) return null;
    var s = t.replace(/^\s*(cte|ct)\b[\s.:-]*/i, '').trim();
    return s ? 'CTE ' + titre(s) : 'CTE';
  }
  function index(table, cols) {
    if (!table || !table.length) return null;
    var h = table[0].map(norm), idx = {};
    Object.keys(cols).forEach(function (k) { idx[k] = h.indexOf(norm(cols[k])); });
    return idx;
  }

  /* ---------- Lecture du tableau publié ---------- */
  function normalize(table) {
    var ic = index(table, COLS);
    if (!ic) throw new Error('Aucune donnée de prise en charge.');
    var miss = ['enr', 'zone', 'statut', 'dAdm', 'sortie'].filter(function (k) { return ic[k] < 0; }).map(function (k) { return COLS[k]; });
    if (miss.length) throw new Error('Colonnes introuvables : ' + miss.join(', ') + '.');
    var rows = [], extrait = null, avecAlerte = false;
    for (var i = 1; i < table.length; i++) {
      var t = table[i]; if (!t) continue;
      var r = {};
      Object.keys(COLS).forEach(function (k) { var v = ic[k] >= 0 ? t[ic[k]] : null; r[k] = v === undefined ? null : v; });
      if (blank(r.enr)) continue;
      var ex = toSerial(r.extrait, true); if (ex != null && (extrait == null || ex > extrait)) extrait = ex;
      DATES.forEach(function (k) { r[k] = toSerial(r[k]); });
      Object.keys(COLS).forEach(function (k) { if (DATES.indexOf(k) < 0 && LISTES.indexOf(k) < 0 && ['age', 'ageM', 'extrait'].indexOf(k) < 0) r[k] = txt(r[k]); });
      r.age = num(r.age); r.ageM = num(r.ageM);
      var a = r.age != null && (r.age > 0 || r.ageM == null) ? r.age : (r.ageM != null ? r.ageM / 12 : r.age);
      r.ageA = a; r.tr = tranche(a);
      r.compAucune = eq(r.comp, 'Aucune');
      r.comorb = liste(r.comorb); r.signes = liste(r.signes); r.trait = liste(r.trait); r.comp = r.compAucune ? [] : liste(r.comp);
      r.compRens = r.compAucune || r.comp.length > 0;
      r.cteNom = nomCTE(r.cte) || nomCTE(r.hopital);
      var c = norm(r.classif);
      r.cat = c.indexOf('confirm') >= 0 ? 'conf' : c.indexOf('probable') >= 0 ? 'prob' : c.indexOf('non cas') >= 0 ? 'nc' : c.indexOf('suspect') >= 0 ? 'susp' : 'inconnu';
      var so = norm(r.sortie);
      r.sortieCode = !so ? null : so.indexOf('gueri') >= 0 ? 'GR' : so.indexOf('dece') >= 0 ? 'DCD' : so.indexOf('non cas') >= 0 ? 'NC' : 'AUTRE';
      // v62 : un cas confirmé ou probable notifié mort (alerte validée de nature « Décès ») est décédé, même sans statut final
      var natD = eq(r.alerteDeces, 'Oui') && (r.cat === 'conf' || r.cat === 'prob');
      if (r.alerteDeces) avecAlerte = true;
      r.dcd = eq(r.statut, 'Décédé') || r.sortieCode === 'DCD' || natD;
      r.admis = r.dAdm != null || !!r.pecFiche;
      r.dIssue = r.dcd ? (r.dDeces != null ? r.dDeces : r.dSortie) : (r.dSortie != null ? r.dSortie : r.dSortHop);
      r.issue = r.dcd ? 'DCD' : r.sortieCode === 'GR' ? 'GR' : r.sortieCode === 'NC' ? 'NC' : r.sortieCode === 'AUTRE' ? 'AUTRE'
        : eq(r.statut, 'Vivant') ? ((r.cat === 'conf' || r.cat === 'prob') && r.dSortHop != null ? 'GR' : 'VIVANT')
        : r.dAdm != null ? 'ENCOURS' : 'INCONNU';
      r.dRef = r.dAdm != null ? r.dAdm : r.dLabo != null ? r.dLabo : r.dConf != null ? r.dConf : r.dNotif;
      // v62 : lieu du décès, même règle que Suivi MVE (OMS : communautaire = hors d'un centre de traitement)
      var horsStruct = eq(r.lieuDeces, 'Domicile') || eq(r.lieuDeces, 'Ailleurs');
      r.dcat = !r.dcd ? null : natD || eq(r.avant, 'Décédé') || (r.dAdm == null && horsStruct) ? 'com' : r.dAdm != null ? 'cte' : 'ind';
      // Décès pour lesquels aucune fiche Prise en charge n'est attendue (contrôles de qualité)
      r.sansPEC = r.dcat === 'com' || r.dcd && (eq(r.lieuDeces, 'Domicile') || eq(r.lieuDeces, 'Ailleurs') || (!r.admis && !eq(r.lieuDeces, 'Hôpital')));
      r.rang = rows.length;
      rows.push(r);
    }
    return { rows: rows, extrait: extrait, charge: rows.length, avecAlerte: avecAlerte };
  }

  function zonesOf(rows) {
    var seen = {}, list = [];
    ZONES.forEach(function (z) { if (rows.some(function (r) { return eq(r.zone, z); })) { seen[norm(z)] = 1; list.push(z); } });
    rows.forEach(function (r) { if (r.zone && !seen[norm(r.zone)]) { seen[norm(r.zone)] = 1; list.push(r.zone); } });
    return list;
  }
  function airesOf(rows, zone) {
    var s = {};
    rows.forEach(function (r) { if (r.aire && (!zone || eq(r.zone, zone))) s[r.aire] = 1; });
    return Object.keys(s).sort(function (a, b) { return a.localeCompare(b, 'fr'); });
  }
  function ctesOf(rows) {
    var s = {};
    rows.forEach(function (r) { if (r.cteNom) s[r.cteNom] = 1; });
    return Object.keys(s).sort(function (a, b) { return a.localeCompare(b, 'fr'); });
  }
  function dansPop(r, pop) {
    return pop === 'cp' ? (r.cat === 'conf' || r.cat === 'prob') : pop === 'admis' ? r.admis : pop === 'tous' ? true : r.cat === 'conf';
  }
  // En cours d'hospitalisation au jour de référence
  function enCours(r, ref) {
    if (r.dAdm == null || r.dAdm > ref) return false;
    if (r.issue === 'ENCOURS') return true;
    return r.dIssue != null && r.dIssue > ref;
  }

  /* ---------- Contrôles de qualité ---------- */
  // [code, libellé, catégorie, explication, test(r, ref, ext)]
  var CONTROLES = [
    ['SF_MANQUANT', 'Statut final non saisi', 'Manquant', 'Cas confirmé ou probable sans « Statut final du patient », alors qu’il est sorti du CTE ou que son admission / confirmation date de plus de 42 jours.',
      function (r, ref) { return (r.cat === 'conf' || r.cat === 'prob') && !r.statut && (r.sortieCode != null || r.dSortie != null || (r.dRef != null && ref - r.dRef > SEUILS.sansStatut)); }],
    ['PEC_MANQUANTE', 'Fiche de prise en charge absente', 'Manquant', 'Cas confirmé sans fiche « Prise en charge », sauf décès communautaires et décès sans admission ni lieu saisis.',
      function (r) { return r.cat === 'conf' && !r.pecFiche && !r.sansPEC; }],
    ['DCD_SANS_DATE', 'Décédé sans date de décès', 'Manquant', 'Statut final « Décédé » sans date de décès.',
      function (r) { return eq(r.statut, 'Décédé') && r.dDeces == null; }],
    ['DCD_SANS_LIEU', 'Décédé sans lieu de décès', 'Manquant', 'Statut final « Décédé » sans lieu du décès (domicile, hôpital, ailleurs).',
      function (r) { return eq(r.statut, 'Décédé') && !r.lieuDeces; }],
    ['VIV_SANS_SORTIE', 'Vivant sans date de sortie', 'Manquant', 'Statut final « Vivant » sans date de sortie de l’hôpital.',
      function (r) { return eq(r.statut, 'Vivant') && r.dSortHop == null; }],
    ['SORTIE_INCOMPLETE', 'Sortie incomplète', 'Manquant', 'Fiche « Prise en charge » avec une date de sortie mais sans statut à la sortie, ou l’inverse.',
      function (r) { return !!r.pecFiche && ((r.dSortie != null) !== (r.sortieCode != null)); }],
    ['SOINS_INCOMPLETS', 'Soins non documentés', 'Manquant', 'Patient sorti du CTE dont au moins 2 de ces 5 variables manquent : signes cliniques, traitements, thérapie spécifique, état nutritionnel et état mental à la sortie.',
      function (r) {
        if (!r.pecFiche || r.sortieCode == null || r.sortieCode === 'NC') return false;
        var m = (r.signes.length ? 0 : 1) + (r.trait.length ? 0 : 1) + (r.therapie ? 0 : 1) + (r.nutS || r.dcd ? 0 : 1) + (r.menS || r.dcd ? 0 : 1);
        return m >= 2;
      }],
    ['STATUTS_DIFFERENTS', 'Statut final ≠ statut à la sortie', 'Incohérence', 'Statut final « Décédé » mais sortie « Guéri(e) », ou statut final « Vivant » mais sortie « Décédé(e) ».',
      function (r) { return (eq(r.statut, 'Décédé') && r.sortieCode === 'GR') || (eq(r.statut, 'Vivant') && r.sortieCode === 'DCD'); }],
    ['SORTIE_AVANT_ADMISSION', 'Sortie avant l’admission', 'Incohérence', 'Date de sortie (fiche Prise en charge) antérieure à la date d’admission.',
      function (r) { return r.dSortie != null && r.dAdm != null && r.dSortie < r.dAdm; }],
    ['DECES_AVANT_ADMISSION', 'Décès avant l’admission', 'Incohérence', 'Date de décès (statut final) antérieure à la date d’admission au CTE.',
      function (r) { return r.dDeces != null && r.dAdm != null && r.dDeces < r.dAdm; }],
    ['DECES_SORTIE_ECART', 'Date de décès ≠ date de sortie', 'Incohérence', 'Patient décédé au CTE dont la date de décès et la date de sortie diffèrent de plus d’un jour.',
      function (r) { return r.dcd && r.dDeces != null && r.dSortie != null && Math.abs(r.dDeces - r.dSortie) > 1; }],
    ['DDS_APRES_ADMISSION', 'Symptômes après l’admission', 'Incohérence', 'Date de début des symptômes postérieure à la date d’admission.',
      function (r) { return r.dDds != null && r.dAdm != null && r.dDds > r.dAdm; }],
    ['DATE_FUTURE', 'Date dans le futur', 'Incohérence', 'Date d’admission, de sortie, de décès ou de confirmation postérieure à la date d’extraction.',
      function (r, ref, ext) { var x = Math.floor(ext); return ['dAdm', 'dSortie', 'dDeces', 'dSortHop', 'dConf'].some(function (k) { return r[k] != null && r[k] > x; }); }],
    ['GUERI_NON_CAS', 'Guéri(e) sans être cas', 'Incohérence', 'Sortie « Guéri(e) » alors que la classification finale n’est ni « Cas confirmé » ni « Cas probable ».',
      function (r) { return r.sortieCode === 'GR' && r.cat !== 'conf' && r.cat !== 'prob'; }],
    ['SEJOUR_LONG', 'Hospitalisé depuis > 42 j', 'Délai', 'Patient toujours « en cours » au jour de référence, admis depuis plus de 42 jours : sortie probablement non saisie.',
      function (r, ref) { return enCours(r, ref) && ref - r.dAdm > SEUILS.sejourMax; }],
    ['FICHE_OUVERTE', 'Fiche non complétée', 'Saisie', 'Fiche « Statut final » ou « Prise en charge » saisie mais pas marquée « complétée » dans DHIS2.',
      function (r) { return eq(r.sfFiche, 'Non complétée') || eq(r.pecFiche, 'Non complétée'); }]
  ];
  var CATS = ['Manquant', 'Incohérence', 'Délai', 'Saisie'];

  // Variables clés : [libellé, groupe, dénominateur, renseigné]
  var VARIABLES = [
    ['Statut final', 'Statut final', function (r, ref) { return r.cat === 'conf' && !enCours(r, ref); }, function (r) { return !!r.statut; }, 'Cas confirmés qui ne sont pas en cours d’hospitalisation.'],
    ['Date de confirmation', 'Statut final', function (r) { return r.cat === 'conf' && !!r.sfFiche; }, function (r) { return r.dConf != null; }, 'Cas confirmés ayant une fiche Statut final.'],
    ['Signes hémorragiques', 'Statut final', function (r) { return !!r.statut; }, function (r) { return !!r.hemo; }, 'Patients ayant un statut final.'],
    ['Date de décès', 'Statut final', function (r) { return eq(r.statut, 'Décédé'); }, function (r) { return r.dDeces != null; }, 'Statut final « Décédé ».'],
    ['Lieu du décès', 'Statut final', function (r) { return eq(r.statut, 'Décédé'); }, function (r) { return !!r.lieuDeces; }, 'Statut final « Décédé ».'],
    ['Date de sortie de l’hôpital', 'Statut final', function (r) { return eq(r.statut, 'Vivant'); }, function (r) { return r.dSortHop != null; }, 'Statut final « Vivant ».'],
    ['Fiche Prise en charge', 'Prise en charge', function (r) { return r.cat === 'conf' && !r.sansPEC; }, function (r) { return !!r.pecFiche; }, 'Cas confirmés, hors décès communautaires.'],
    ['Date d’admission', 'Prise en charge', function (r) { return !!r.pecFiche; }, function (r) { return r.dAdm != null; }, 'Fiches Prise en charge.'],
    ['CTE', 'Prise en charge', function (r) { return !!r.pecFiche; }, function (r) { return !!r.cte; }, 'Fiches Prise en charge.'],
    ['Provenance', 'Prise en charge', function (r) { return !!r.pecFiche; }, function (r) { return !!r.prov; }, 'Fiches Prise en charge.'],
    ['Statut à la sortie', 'Prise en charge', function (r, ref) { return !!r.pecFiche && !enCours(r, ref); }, function (r) { return r.sortieCode != null; }, 'Fiches Prise en charge, patients non en cours.'],
    ['Date de sortie', 'Prise en charge', function (r, ref) { return !!r.pecFiche && !enCours(r, ref); }, function (r) { return r.dSortie != null; }, 'Fiches Prise en charge, patients non en cours.'],
    ['Signes cliniques', 'Prise en charge', function (r) { return !!r.pecFiche; }, function (r) { return r.signes.length > 0; }, 'Fiches Prise en charge.'],
    ['Traitements', 'Prise en charge', function (r) { return !!r.pecFiche; }, function (r) { return r.trait.length > 0; }, 'Fiches Prise en charge.'],
    ['Thérapie spécifique', 'Prise en charge', function (r) { return !!r.pecFiche; }, function (r) { return !!r.therapie; }, 'Fiches Prise en charge.'],
    ['Soutien psychosocial', 'Prise en charge', function (r) { return !!r.pecFiche; }, function (r) { return !!r.psy; }, 'Fiches Prise en charge.'],
    ['Complications', 'Prise en charge', function (r) { return !!r.pecFiche; }, function (r) { return r.compRens; }, 'Fiches Prise en charge (au moins une complication cochée Oui ou Non).'],
    ['État nutritionnel à l’admission', 'Prise en charge', function (r) { return !!r.pecFiche; }, function (r) { return !!r.nutA; }, 'Fiches Prise en charge.'],
    ['État mental à l’admission', 'Prise en charge', function (r) { return !!r.pecFiche; }, function (r) { return !!r.menA; }, 'Fiches Prise en charge.'],
    ['État nutritionnel à la sortie', 'Prise en charge', function (r) { return !!r.pecFiche && r.sortieCode != null && !r.dcd; }, function (r) { return !!r.nutS; }, 'Patients sortis vivants.'],
    ['État mental à la sortie', 'Prise en charge', function (r) { return !!r.pecFiche && r.sortieCode != null && !r.dcd; }, function (r) { return !!r.menS; }, 'Patients sortis vivants.'],
    ['Vaccination Ebola', 'Prise en charge', function (r) { return !!r.pecFiche; }, function (r) { return !!r.vacc; }, 'Fiches Prise en charge.']
  ];

  function anomalies(r, ref, ext) {
    var l = [];
    CONTROLES.forEach(function (c, i) { if (c[4](r, ref, ext)) l.push(i); });
    return l;
  }

  /* ---------- Calcul principal ---------- */
  function compute(D, f) {
    var ref = f.ref, ext = D.extrait != null ? D.extrait : nowSerial();
    var lieu = function (r) { return (!f.zone || eq(r.zone, f.zone)) && (!f.aire || eq(r.aire, f.aire)); };
    var periode = function (r) { return r.dRef != null && r.dRef >= f.debut && r.dRef <= f.fin; };
    var base = D.rows.filter(function (r) { return lieu(r) && periode(r); }); // tous patients du lieu et de la période (qualité)
    var rows = base.filter(function (r) { return dansPop(r, f.pop); });
    base.forEach(function (r) { r.ano = anomalies(r, ref, ext); r.enCours = enCours(r, ref); });

    var k = indicateurs(rows, ref);
    if (!D.avecAlerte) k.decesCommu = k.decesCTE = k.decesInd = null; // alertes « Décès » non reçues : lieu non calculable
    // Séries hebdomadaires : admissions, guérisons, décès (semaine de la date de l'événement)
    var debS = lundi(f.debut), finS = lundi(Math.min(f.fin, Math.floor(ext)));
    if (finS - debS > 7 * 25) debS = finS - 7 * 25;
    var semaines = [];
    for (var s = debS; s <= finS; s += 7) semaines.push({ semaine: s, adm: 0, gr: 0, dcd: 0 });
    var at = function (d) { if (d == null) return null; var i = (lundi(d) - debS) / 7; return i >= 0 && i < semaines.length ? semaines[i] : null; };
    var popLieu = D.rows.filter(function (r) { return lieu(r) && dansPop(r, f.pop); });
    popLieu.forEach(function (r) {
      var w = at(r.dAdm); if (w) w.adm++;
      if (r.issue === 'GR') { w = at(r.dIssue); if (w) w.gr++; }
      if (r.issue === 'DCD') { w = at(r.dIssue); if (w) w.dcd++; }
    });

    // Issues détaillées
    var issues = ISSUES.map(function (x) { return { code: x[0], lab: x[1], n: cnt(rows, function (r) { return r.issue === x[0]; }) }; });
    var sorties = {};
    rows.forEach(function (r) { if (r.pecFiche) { var l = r.sortie || 'Non renseigné'; sorties[l] = (sorties[l] || 0) + 1; } });
    var parSortie = Object.keys(sorties).map(function (l) { return { lab: l, n: sorties[l] }; }).sort(function (a, b) { return b.n - a.n; });

    var groupe = function (src, cle, liste) {
      return liste.map(function (v) {
        var g = src.filter(function (r) { return cle(r) === v; }), i = indicateurs(g, ref);
        return { lieu: v, patients: g.length, admis: i.admis, enCours: i.enCours, gueris: i.gueris, deces: i.deces, letalite: i.letalite, sejourMed: i.sejourMed, delaiAdm: i.delaiAdm };
      }).filter(function (x) { return x.patients; });
    };
    var admisRows = rows.filter(function (r) { return r.admis; });
    var parCTE = groupe(admisRows, function (r) { return r.cteNom || '(CTE non renseigné)'; }, ctesOf(admisRows).concat(['(CTE non renseigné)']));
    var parAge = groupe(rows, function (r) { return r.tr; }, TRANCHES);
    var parSexe = groupe(rows, function (r) { return r.sexe || 'Non renseigné'; }, ['Masculin', 'Feminin', 'Féminin', 'Non renseigné']);

    // Soins (fiches Prise en charge de la population)
    var pec = rows.filter(function (r) { return !!r.pecFiche; });
    var frequences = function (champ, ok) {
      var den = pec.filter(ok), m = {};
      den.forEach(function (r) { r[champ].forEach(function (x) { var key = champ === 'comp' ? x.replace(/\s*:.*$/, '') : x; m[key] = m[key] || { n: 0, gr: 0, dcd: 0 }; m[key].n++; if (r.issue === 'GR') m[key].gr++; if (r.issue === 'DCD') m[key].dcd++; }); });
      var nGr = cnt(den, function (r) { return r.issue === 'GR'; }), nDcd = cnt(den, function (r) { return r.issue === 'DCD'; });
      return { den: den.length, nGr: nGr, nDcd: nDcd, items: Object.keys(m).map(function (x) { return { lab: x, n: m[x].n, p: ratio(m[x].n, den.length), pGr: ratio(m[x].gr, nGr), pDcd: ratio(m[x].dcd, nDcd) }; }).sort(function (a, b) { return b.n - a.n; }) };
    };
    var soins = {
      signes: frequences('signes', function (r) { return r.signes.length > 0; }),
      trait: frequences('trait', function (r) { return r.trait.length > 0; }),
      comp: frequences('comp', function (r) { return r.compRens; }),
      comorb: frequences('comorb', function (r) { return true; })
    };
    var repart = function (champ, den) {
      var m = {}, d = pec.filter(den || function () { return true; });
      d.forEach(function (r) { var v = r[champ] || 'Non renseigné'; m[v] = (m[v] || 0) + 1; });
      return { den: d.length, items: Object.keys(m).map(function (x) { return { lab: x, n: m[x], p: ratio(m[x], d.length) }; }).sort(function (a, b) { return (a.lab === 'Non renseigné') - (b.lab === 'Non renseigné') || b.n - a.n; }) };
    };
    var etats = {
      nutA: repart('nutA'), nutS: repart('nutS', function (r) { return r.sortieCode != null && !r.dcd; }),
      menA: repart('menA'), menS: repart('menS', function (r) { return r.sortieCode != null && !r.dcd; }),
      therapie: repart('therapie'), psy: repart('psy'), vacc: repart('vacc'), prov: repart('prov'), appetit: repart('appetit')
    };

    // Zones et aires
    var lieux = function (list, cle) {
      return list.map(function (z) {
        var g = rows.filter(function (r) { return eq(r[cle], z); }), b = base.filter(function (r) { return eq(r[cle], z); });
        var i = indicateurs(g, ref), q = qualiteDe(b, ref);
        return { lieu: z, patients: g.length, admis: i.admis, enCours: i.enCours, gueris: i.gueris, deces: i.deces, letalite: i.letalite, pSF: q.pSF, pPEC: q.pPEC, aCorriger: q.aCorriger, pSans: q.pSans };
      }).filter(function (x) { return x.patients || x.aCorriger; });
    };
    var total = function (lab, g, b) { var i = indicateurs(g, ref), q = qualiteDe(b, ref); return { lieu: lab, patients: g.length, admis: i.admis, enCours: i.enCours, gueris: i.gueris, deces: i.deces, letalite: i.letalite, pSF: q.pSF, pPEC: q.pPEC, aCorriger: q.aCorriger, pSans: q.pSans }; };
    var zl = zonesOf(D.rows).filter(function (z) { return !f.zone || eq(z, f.zone); });
    var zonesT = lieux(zl, 'zone');
    var al = airesOf(D.rows, f.zone).filter(function (a) { return !f.aire || eq(a, f.aire); });
    var airesT = lieux(al, 'aire');

    // Qualité
    var q = qualiteDe(base, ref);
    var variables = VARIABLES.map(function (v) {
      var den = base.filter(function (r) { return v[2](r, ref); }), n = cnt(den, v[3]);
      return { lab: v[0], groupe: v[1], den: den.length, n: n, p: ratio(n, den.length), def: v[4] };
    });
    var controles = CONTROLES.map(function (c, i) { return { code: c[0], lab: c[1], cat: c[2], def: c[3], n: cnt(base, function (r) { return r.ano.indexOf(i) >= 0; }) }; });
    var aCorriger = base.filter(function (r) { return r.ano.length; }).sort(function (a, b) {
      var pa = Math.min.apply(null, a.ano.map(function (i) { return CATS.indexOf(CONTROLES[i][2]); })), pb = Math.min.apply(null, b.ano.map(function (i) { return CATS.indexOf(CONTROLES[i][2]); }));
      return b.ano.length - a.ano.length || pa - pb || (b.dRef || 0) - (a.dRef || 0);
    });

    // v68 : téléchargement Excel des dossiers où une variable attendue manque
    var manquants = []; VARIABLES.forEach(function (v) { base.forEach(function (r) { if (v[2](r, ref) && !v[3](r)) manquants.push([r, v[1], v[0]]); }); });
    return {
      manquants: manquants, k: k, rows: rows, base: base, semaines: semaines, issues: issues, parSortie: parSortie, parCTE: parCTE, parAge: parAge, parSexe: parSexe,
      soins: soins, etats: etats, zones: zonesT, totalZones: total('Total', rows, base), aires: airesT,
      qualite: { k: q, variables: variables, controles: controles, liste: aCorriger }
    };
  }

  function indicateurs(rows, ref) {
    var c = function (f) { return cnt(rows, f); };
    var gr = rows.filter(function (r) { return r.issue === 'GR'; }), dc = rows.filter(function (r) { return r.issue === 'DCD'; });
    var sejour = gr.map(function (r) { return r.dAdm != null && r.dIssue != null ? r.dIssue - r.dAdm : null; }).filter(function (x) { return x != null && x >= 0; });
    var delaiAdm = rows.map(function (r) { return r.dAdm != null && r.dDds != null ? r.dAdm - r.dDds : null; }).filter(function (x) { return x != null && x >= 0 && x < 90; });
    var delaiDcd = dc.map(function (r) { return r.dAdm != null && r.dDeces != null ? r.dDeces - r.dAdm : null; }).filter(function (x) { return x != null && x >= 0; });
    var admis = rows.filter(function (r) { return r.admis; });
    var oui = function (champ) { var d = admis.filter(function (r) { return !!r[champ]; }); return ratio(cnt(d, function (r) { return eq(r[champ], 'Oui'); }), d.length); };
    var nDcd = dc.length, nGr = gr.length;
    return {
      patients: rows.length, admis: admis.length, enCours: c(function (r) { return enCours(r, ref); }),
      gueris: nGr, deces: nDcd, autres: c(function (r) { return r.issue === 'AUTRE'; }), nonCas: c(function (r) { return r.issue === 'NC'; }),
      vivantsNP: c(function (r) { return r.issue === 'VIVANT'; }), sansIssue: c(function (r) { return r.issue === 'INCONNU'; }),
      letalite: ratio(nDcd, nDcd + nGr), letaliteBrute: ratio(nDcd, rows.length),
      decesCommu: c(function (r) { return r.dcat === 'com'; }), decesCTE: c(function (r) { return r.dcat === 'cte'; }), decesInd: c(function (r) { return r.dcat === 'ind'; }),
      deces48: delaiDcd.filter(function (x) { return x <= 1; }).length, pDeces48: ratio(delaiDcd.filter(function (x) { return x <= 1; }).length, delaiDcd.length),
      sejourMed: median(sejour), delaiAdm: median(delaiAdm), delaiDcd: median(delaiDcd),
      pTherapie: oui('therapie'), pPsy: oui('psy'),
      pComp: ratio(cnt(admis, function (r) { return r.comp.length > 0; }), cnt(admis, function (r) { return r.compRens; })),
      hemo: c(function (r) { return eq(r.hemo, 'Oui'); })
    };
  }
  function qualiteDe(base, ref) {
    var conf = base.filter(function (r) { return r.cat === 'conf'; });
    var dSF = conf.filter(function (r) { return !enCours(r, ref); }), dPEC = conf.filter(function (r) { return !r.sansPEC; });
    var avec = cnt(base, function (r) { return r.ano && r.ano.length; });
    var nAno = base.reduce(function (t, r) { return t + (r.ano ? r.ano.length : 0); }, 0);
    return {
      patients: base.length, confirmes: conf.length,
      pSF: ratio(cnt(dSF, function (r) { return !!r.statut; }), dSF.length), denSF: dSF.length,
      pPEC: ratio(cnt(dPEC, function (r) { return !!r.pecFiche; }), dPEC.length), denPEC: dPEC.length,
      aCorriger: avec, nAnomalies: nAno, pSans: ratio(base.length - avec, base.length),
      ouvertes: cnt(base, function (r) { return eq(r.sfFiche, 'Non complétée') || eq(r.pecFiche, 'Non complétée'); })
    };
  }

  var api = {
    ZONES: ZONES, SEUILS: SEUILS, COLS: COLS, ISSUES: ISSUES, POPS: POPS, TRANCHES: TRANCHES, CONTROLES: CONTROLES, CATS: CATS, VARIABLES: VARIABLES,
    normalize: normalize, compute: compute, zonesOf: zonesOf, airesOf: airesOf, ctesOf: ctesOf, dansPop: dansPop, enCours: enCours,
    toSerial: toSerial, serialToUTC: serialToUTC, nowSerial: nowSerial, norm: norm, lundi: lundi
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.MVEP = api;
})(this);
