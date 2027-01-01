/* Interface de l'application « Prise en charge MVE ». Calculs : engine-pec.js */
(function () {
  'use strict';
  var $ = function (s) { return document.querySelector(s); };
  var $$ = function (s) { return Array.prototype.slice.call(document.querySelectorAll(s)); };
  var state = { data: null, filters: null, tab: 'synthese', result: null, nListe: 40, cat: '' };
  var nf = new Intl.NumberFormat('fr-FR');
  var pf = new Intl.NumberFormat('fr-FR', { style: 'percent', maximumFractionDigits: 1 });
  var df1 = new Intl.NumberFormat('fr-FR', { maximumFractionDigits: 1 });
  var VERT = MVEP.SEUILS.vert, ORANGE = MVEP.SEUILS.orange;

  /* ---------- Dates ---------- */
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function sToDate(s) { return MVEP.serialToUTC(s); }
  function fmtDate(s, short) { if (s == null) return '–'; var d = sToDate(s); return pad(d.getUTCDate()) + '/' + pad(d.getUTCMonth() + 1) + (short ? '' : '/' + d.getUTCFullYear()); }
  function sToInput(s) { var d = sToDate(s); return d.getUTCFullYear() + '-' + pad(d.getUTCMonth() + 1) + '-' + pad(d.getUTCDate()); }
  function inputToS(v) { return v ? MVEP.toSerial(v) : null; }
  function today() { return Math.floor(MVEP.nowSerial()); }

  /* ---------- Stockage local ---------- */
  function idb(name) {
    return new Promise(function (res, rej) {
      var rq = indexedDB.open(name || 'pec-mve', 1);
      rq.onupgradeneeded = function () { rq.result.createObjectStore('kv'); };
      rq.onsuccess = function () { res(rq.result); }; rq.onerror = function () { rej(rq.error); };
    });
  }
  function kv(mode, fn, name) {
    return idb(name).then(function (db) {
      return new Promise(function (res, rej) {
        var tx = db.transaction('kv', mode), out = fn(tx.objectStore('kv'));
        tx.oncomplete = function () { res(out && out.result !== undefined ? out.result : undefined); };
        tx.onerror = function () { rej(tx.error); };
      });
    });
  }
  var store = {
    get: function (k, name) { return kv('readonly', function (s) { return s.get(k); }, name); },
    set: function (k, v) { return kv('readwrite', function (s) { s.put(v, k); }); },
    del: function (k) { return kv('readwrite', function (s) { s.delete(k); }); }
  };
  function lsGet(k) { try { return JSON.parse(localStorage.getItem(k)); } catch (e) { return null; } }
  function lsSet(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* indisponible */ } }

  var toastT;
  function toast(m, ms) { var t = $('#toast'); t.textContent = m; t.hidden = false; clearTimeout(toastT); toastT = setTimeout(function () { t.hidden = true; }, ms || 3500); }

  /* ---------- Chargement ---------- */
  function setFromTable(table, meta) {
    var out = MVEP.normalize(table);
    return Object.assign({ rows: out.rows, extrait: out.extrait, charge: out.charge, avecAlerte: out.avecAlerte, chargeLe: Date.now() }, meta);
  }

  /* ---------- Mise à jour automatique (pec.enc, même mot de passe que Suivi MVE) ---------- */
  var REMOTE = 'pec.enc', sync = { key: null, salt: null, iter: 0, running: false };
  function b64(u8) { var s = ''; for (var i = 0; i < u8.length; i++) s += String.fromCharCode(u8[i]); return btoa(s); }
  function err(m, c) { var e = new Error(m); e.code = c; return e; }
  function parseHeader(buf) {
    var u8 = new Uint8Array(buf);
    if (u8.length < 40 || String.fromCharCode(u8[0], u8[1], u8[2], u8[3]) !== 'MVE1') throw err('Le fichier publié est illisible.');
    return { iter: new DataView(buf).getUint32(4), salt: u8.slice(8, 24), iv: u8.slice(24, 36), data: u8.slice(36) };
  }
  function deriveKey(pw, salt, iter) {
    return crypto.subtle.importKey('raw', new TextEncoder().encode(pw), 'PBKDF2', false, ['deriveKey']).then(function (b) {
      return crypto.subtle.deriveKey({ name: 'PBKDF2', salt: salt, iterations: iter, hash: 'SHA-256' }, b, { name: 'AES-GCM', length: 256 }, false, ['decrypt']);
    });
  }
  function decrypt(h, key) {
    return crypto.subtle.decrypt({ name: 'AES-GCM', iv: h.iv }, key, h.data).then(function (p) {
      return new Response(new Blob([p]).stream().pipeThrough(new DecompressionStream('gzip'))).text();
    }, function () { throw err('Mot de passe incorrect.', 'cle'); }).then(JSON.parse);
  }
  function fetchRemote() {
    return fetch(REMOTE + '?t=' + Date.now(), { cache: 'no-store' }).then(function (r) {
      if (r.status === 404) throw err('Aucune donnée de prise en charge n’a encore été publiée.', 'absent');
      if (!r.ok) throw err('Le site de l’application ne répond pas (erreur ' + r.status + ').');
      return r.arrayBuffer();
    }, function () { throw err('Connexion impossible : les dernières données restent affichées.', 'reseau'); });
  }
  function applyRemote(p, force) {
    var cur = state.data;
    if (!force && cur && cur.publie && p.publie && p.publie <= cur.publie) return Promise.resolve(false);
    var d = setFromTable(p.table, { fichier: 'mise à jour automatique', publie: p.publie });
    return store.set('dataset', { table: p.table, fichier: d.fichier, publie: p.publie, chargeLe: d.chargeLe })
      .catch(function () { /* stockage plein */ }).then(function () { setData(d, !cur); return true; });
  }
  function setSyncUI() {
    $('#btn-sync').hidden = !sync.key; $('#btn-sync').classList.toggle('spin', sync.running);
    $('#btn-sync-menu').hidden = !sync.key; $('#btn-auto-off').hidden = !sync.key;
    $('#btn-auto').textContent = sync.key ? 'Changer le mot de passe d’équipe' : 'Activer la mise à jour automatique';
  }
  function syncNow(manual) {
    if (!sync.key || sync.running) return Promise.resolve();
    sync.running = true; setSyncUI();
    return fetchRemote().then(function (buf) {
      var h = parseHeader(buf);
      if (b64(h.salt) !== sync.salt || h.iter !== sync.iter) throw err('Le mot de passe d’équipe a changé.', 'cle');
      return decrypt(h, sync.key);
    }).then(function (p) { return applyRemote(p, false); }).then(function (ch) {
      lsSet('mvep-sync-last', Date.now()); lsSet('mvep-sync-err', null);
      if (ch && !manual) toast('Données mises à jour automatiquement.'); else if (manual) toast(ch ? 'Données mises à jour.' : 'Les données sont déjà à jour.');
    }).catch(function (e) {
      var m = (e && e.message) || String(e);
      lsSet('mvep-sync-err', { m: m, t: Date.now() });
      if (e.code === 'cle') { sync.key = null; store.del('cle'); toast(m + ' Saisissez-le à nouveau.', 6000); openPassword(); }
      else if (manual || !state.data || e.code !== 'reseau') toast('Mise à jour impossible : ' + m, 6000);
    }).then(function () { sync.running = false; setSyncUI(); });
  }
  function openPassword() { $('#pw').value = ''; $('#pw-msg').textContent = ''; openSheet('#sheet-pass'); setTimeout(function () { $('#pw').focus(); }, 50); }
  function adopt(key, h) {
    sync.key = key; sync.salt = b64(h.salt); sync.iter = h.iter;
    return store.set('cle', { key: key, salt: sync.salt, iter: h.iter }).catch(function () { /* mémoire */ });
  }
  function connect(pw) {
    $('#pw-msg').textContent = 'Connexion…'; $('#btn-pw').disabled = true;
    fetchRemote().then(function (buf) {
      var h = parseHeader(buf);
      return deriveKey(pw, h.salt, h.iter).then(function (key) {
        return decrypt(h, key).then(function (p) {
          return adopt(key, h).then(function () { closeSheets(); return applyRemote(p, true); })
            .then(function () { lsSet('mvep-sync-last', Date.now()); setSyncUI(); toast('Mise à jour automatique activée.'); });
        });
      });
    }).catch(function (e) { $('#pw-msg').textContent = e.message; }).then(function () { $('#btn-pw').disabled = false; });
  }
  // Si « Suivi MVE » est déjà activé sur ce téléphone, on réutilise sa clé (même mot de passe)
  function cleSuivi() {
    return store.get('cle', 'suivi-mve').then(function (c) {
      if (!c || !c.key) return false;
      return fetchRemote().then(function (buf) {
        var h = parseHeader(buf);
        if (b64(h.salt) !== c.salt || h.iter !== c.iter) return false;
        return decrypt(h, c.key).then(function (p) { return adopt(c.key, h).then(function () { return applyRemote(p, true); }).then(function () { return true; }); });
      });
    }).catch(function () { return false; });
  }

  /* ---------- Filtres ---------- */
  function bornes(rows) {
    var mi = Infinity, ma = 0;
    rows.forEach(function (r) { if (r.dRef != null) { if (r.dRef < mi) mi = r.dRef; if (r.dRef > ma) ma = r.dRef; } });
    return { min: mi === Infinity ? today() : mi, max: ma };
  }
  // Début de l'épidémie dans une zone : notification du premier cas confirmé ou probable de la zone ;
  // à défaut (zone sans cas), premier cas de la province ; à défaut, première date des données.
  function debutEpidemie(rows, zone) {
    var mz = Infinity, mp = Infinity;
    rows.forEach(function (r) {
      if (r.cat !== 'conf' && r.cat !== 'prob') return;
      var d = r.dNotif != null ? r.dNotif : r.dLabo != null ? r.dLabo : r.dRef; if (d == null) return;
      if (d < mp) mp = d;
      if (zone && MVEP.norm(r.zone) === MVEP.norm(zone) && d < mz) mz = d;
    });
    return zone && mz !== Infinity ? mz : mp !== Infinity ? mp : bornes(rows).min;
  }
  function resolveFilters() {
    var s = lsGet('mvep-filtres') || {}, rows = state.data.rows, t = today(), b = bornes(rows);
    var f = { pop: MVEP.POPS[s.pop] ? s.pop : 'conf', zone: s.zone || '', aire: s.aire || '', periode: s.periode || 'tout', debutFixe: s.debutFixe, finFixe: s.finFixe, refMode: s.refMode || '0', refFixe: s.refFixe };
    if (f.zone && MVEP.zonesOf(rows).indexOf(f.zone) < 0) { f.zone = ''; f.aire = ''; }
    f.ref = f.refMode === 'fixe' ? f.refFixe : t - (+f.refMode || 0);
    if (f.periode === 'fixe') { f.debut = f.debutFixe; f.fin = f.finFixe; }
    else if (f.periode === 'tout') { f.fin = f.ref; f.debut = Math.min(debutEpidemie(rows, f.zone), f.ref); }
    else { f.fin = f.ref; f.debut = f.ref - (+f.periode) + 1; }
    return f;
  }
  function saveFilters(f) { lsSet('mvep-filtres', { pop: f.pop, zone: f.zone, aire: f.aire, periode: f.periode, debutFixe: f.debutFixe, finFixe: f.finFixe, refMode: f.refMode, refFixe: f.refFixe }); }
  function fillZone(sel, v) { sel.replaceChildren(new Option('Toutes les zones', '')); MVEP.zonesOf(state.data.rows).forEach(function (z) { sel.appendChild(new Option(z, z)); }); sel.value = v || ''; }
  function fillAire(sel, z, v) {
    sel.replaceChildren(new Option(z ? 'Toutes les aires de ' + z : 'Toutes les aires', ''));
    MVEP.airesOf(state.data.rows, z).forEach(function (a) { sel.appendChild(new Option(a, a)); }); sel.value = v || ''; if (sel.value !== (v || '')) sel.value = '';
  }
  var draft = null;
  function openFilters() {
    var f = state.filters; draft = JSON.parse(JSON.stringify(f));
    $('#f-pop').value = f.pop; fillZone($('#f-zone'), f.zone); fillAire($('#f-aire'), f.zone, f.aire);
    $('#f-debut').value = sToInput(f.debut); $('#f-fin').value = sToInput(f.fin); $('#f-ref').value = sToInput(f.ref);
    openSheet('#sheet-filtres');
  }
  function applyFilters() {
    var f = draft; f.pop = $('#f-pop').value; f.zone = $('#f-zone').value; f.aire = $('#f-aire').value;
    var d = inputToS($('#f-debut').value), e = inputToS($('#f-fin').value), r = inputToS($('#f-ref').value);
    if (d == null || e == null || r == null) { toast('Renseignez les trois dates.'); return; }
    if (d > e) { toast('La date de début est après la date de fin.'); return; }
    if (f.periode === 'fixe') { f.debutFixe = d; f.finFixe = e; }
    if (f.refMode === 'fixe') f.refFixe = r;
    saveFilters(f); closeSheets(); state.filters = resolveFilters(); state.nListe = 40; render();
  }
  function setLieu(zone, aire, msg) {
    var s = lsGet('mvep-filtres') || {}; s.zone = zone; s.aire = aire; lsSet('mvep-filtres', s);
    state.filters = resolveFilters(); render(); toast(msg);
  }

  /* ---------- Rendu ---------- */
  function setData(d, fresh) {
    state.data = d; state.filters = resolveFilters();
    $('#empty').hidden = true; $('#tabs').hidden = false; $('#chips').hidden = false;
    showTab(fresh ? 'synthese' : (lsGet('mvep-onglet') || 'synthese'));
    render();
  }
  function cls(v) { return v == null ? '' : v >= VERT ? 'good' : v >= ORANGE ? 'mid' : 'bad'; }
  function render() {
    var d = state.data, f = state.filters;
    state.result = MVEP.compute(d, f);
    var ex = d.extrait != null ? sToDate(d.extrait) : null;
    $('#src').textContent = 'DHIS2 SNIS · extrait le ' + (ex ? pad(ex.getUTCDate()) + '/' + pad(ex.getUTCMonth() + 1) + '/' + ex.getUTCFullYear() + ' à ' + pad(ex.getUTCHours()) + 'h' + pad(ex.getUTCMinutes()) : '(date inconnue)') +
      ' · ' + nf.format(d.charge) + ' patients';
    var age = d.extrait != null ? (Date.now() - (sToDate(d.extrait).getTime() + new Date().getTimezoneOffset() * 60000)) / 864e5 : null;
    $('#src').classList.toggle('stale', age != null && age > 2);
    renderChips(); renderSynthese(); renderIssues(); renderSoins(); renderZones(); renderQualite();
  }
  function lieuTexte(f) { return f.aire ? f.aire + ' (' + (f.zone || 'aire') + ')' : (f.zone || 'Toutes les zones'); }
  function renderChips() {
    var f = state.filters, c = $('#chips');
    var per = f.periode === 'tout' ? 'Depuis le début de l’épidémie (' + fmtDate(f.debut) + ' → ' + fmtDate(f.fin) + ')' : (/^\d+$/.test(f.periode) ? f.periode + ' derniers jours' : fmtDate(f.debut) + ' → ' + fmtDate(f.fin));
    c.replaceChildren.apply(c, [['Patients', MVEP.POPS[f.pop]], ['Lieu', lieuTexte(f)], ['Période', per], ['Réf.', fmtDate(f.ref)]].map(function (it) {
      var b = document.createElement('button'); b.className = 'chip'; var bb = document.createElement('b'); bb.textContent = it[1];
      b.append(it[0] + ' : ', bb); b.addEventListener('click', openFilters); return b;
    }));
  }
  function fmtVal(v, t) {
    if (v == null) return '–';
    if (t === 'p') return pf.format(v); if (t === 'd1') return df1.format(v); if (t === 'j') return df1.format(v) + ' j';
    return nf.format(v);
  }
  function tile(t, v, note, def) {
    var b = document.createElement('button');
    b.className = 'tile' + (t.hero ? ' hero' : '') + (t.k ? ' k-' + t.k : '');
    if (t.col === 'taux' && v != null) b.className += t.hero ? ' h-' + cls(v) : ' q-' + cls(v);
    else if (t.col === 'zero' && v != null) b.className += v === 0 ? ' q-good' : ' q-bad';
    if (t.k) { var tag = document.createElement('span'); tag.className = 'tag'; b.appendChild(tag); }
    var lab = document.createElement('span'); lab.className = 'lab'; lab.textContent = t.lab;
    var val = document.createElement('span'); val.className = 'val'; val.textContent = fmtVal(v, t.fmt);
    b.append(lab, val);
    if (note) { var n = document.createElement('span'); n.className = 'note'; n.textContent = note; b.appendChild(n); }
    b.addEventListener('click', function () {
      $('#t-def').textContent = t.lab; $('#def-val').textContent = fmtVal(v, t.fmt);
      $('#def-def').textContent = def[0]; $('#def-int').textContent = def[1] || ''; $('#def-act').textContent = def[2] || ''; openSheet('#sheet-def');
    });
    return b;
  }
  function filtresTexte(qualite) {
    var f = state.filters;
    return (qualite ? 'Tous les patients' : MVEP.POPS[f.pop]) + ' · ' + lieuTexte(f) + ' · admis ou confirmés du ' + fmtDate(f.debut) + ' au ' + fmtDate(f.fin) + ' · référence ' + fmtDate(f.ref);
  }

  /* Indicateurs : [clé, libellé, format, définition, lecture, coloration, hero, pastille] */
  var TILES = {
    issues: [
      ['patients', 'Patients', 'n', 'Patients de la population choisie (filtre « Patients ») dont la date d’admission – à défaut la date du résultat positif ou de notification – tombe dans la période.', 'Dénominateur de la létalité brute.', null, true],
      ['gueris', 'Guéris', 'n', 'Sortie « Guéri(e) » dans la fiche Prise en charge, ou statut final « Vivant » avec une date de sortie de l’hôpital (cas confirmé ou probable).', 'Patients sortis guéris du CTE.', null, false, 'ok'],
      ['deces', 'Décès', 'n', 'Statut final « Décédé », sortie « Décédé(e) », ou cas confirmé ou probable dont l’alerte validée est de nature « Décès ».', 'Inclut les décès au CTE et dans la communauté. Pour les cas confirmés, même règle que « Décès confirmés » de « Suivi MVE ».', null, false, 'dec'],
      ['letalite', 'Létalité (issues connues)', 'p', 'Décès ÷ (décès + guéris).', 'Les patients en cours ou sans issue saisie ne comptent pas : la létalité peut varier quand leurs fiches sont complétées.', null],
      ['enCours', 'En cours d’hospitalisation', 'n', 'Patients admis au plus tard le jour de référence, sans sortie ni décès à cette date.', 'Charge actuelle des CTE.', null],
      ['sansIssue', 'Issue non renseignée', 'n', 'Patients sans statut final, sans statut à la sortie et sans date d’admission.', 'En rouge si > 0 : statut final à saisir (onglet Qualité).', 'zero'],
      ['decesCommu', 'Décès communautaires (hors CTE)', 'n', 'Décès dont l’alerte est de nature « Décès », dont le patient est mort avant son admission, ou est mort à domicile ou ailleurs sans admission saisie.', 'Même règle que « Suivi MVE » (OMS : décès hors d’un centre de traitement). Signe d’un retard d’accès aux soins. Le vrai nombre se situe entre ce chiffre et ce chiffre + « Lieu du décès à préciser ».', null],
      ['decesCTE', 'Décès après admission', 'n', 'Décès avec une date d’admission saisie, sauf alerte de nature « Décès » ou patient mort avant l’admission.', 'En principe des décès en CTE.', null],
      ['decesInd', 'Lieu du décès à préciser', 'n', 'Décès sans date d’admission saisie, avec « Hôpital » comme lieu du décès ou un lieu vide.', 'Date d’admission ou lieu du décès à compléter dans DHIS2. La liste des dossiers est dans « Qualité MVE », tuile du même nom. Communautaires + après admission + à préciser = « Décès ».', 'zero'],
      ['letaliteBrute', 'Létalité brute', 'p', 'Décès ÷ tous les patients de la population.', 'Sous-estime la létalité tant que des patients sont en cours.', null]
    ],
    pec: [
      ['admis', 'Admis au CTE', 'n', 'Patients ayant une fiche Prise en charge ou une date d’admission.', 'À comparer au nombre de patients : l’écart = cas jamais admis ou fiche non saisie.', null],
      ['delaiAdm', 'Délai symptômes → admission (médiane)', 'j', 'Médiane de (date d’admission − date de début des symptômes), valeurs de 0 à 89 jours.', 'Plus il est court, meilleur est le pronostic. Objectif : admission dans les 3 jours.', null],
      ['sejourMed', 'Séjour des guéris (médiane)', 'j', 'Médiane de (date de sortie − date d’admission) chez les guéris.', 'Durée d’occupation des lits.', null],
      ['delaiDcd', 'Délai admission → décès (médiane)', 'j', 'Médiane de (date de décès − date d’admission) chez les décédés admis.', 'Un délai court signale des patients arrivés à un stade avancé.', null],
      ['deces48', 'Décès à J0–J1 de l’admission', 'n', 'Décès le jour de l’admission ou le lendemain.', 'Patients arrivés trop tard : renforcer la recherche active et la référence précoce.', null],
      ['pTherapie', 'Thérapie spécifique reçue', 'p', 'Patients admis avec « Thérapie spécifique » = Oui ÷ patients admis où la variable est renseignée.', 'Accès au traitement spécifique (anticorps monoclonaux, antiviraux).', 'taux'],
      ['pPsy', 'Soutien psychosocial reçu', 'p', 'Patients admis avec « Soutien psychosocial » = Oui ÷ patients admis où la variable est renseignée.', 'Objectif : 100 % des patients.', 'taux'],
      ['pComp', 'Patients avec complication', 'p', 'Patients admis avec au moins une complication ÷ patients dont les complications sont renseignées.', 'Gravité des patients pris en charge.', null],
      ['hemo', 'Signes hémorragiques', 'n', 'Statut final avec « signes hémorragiques inexpliqués » = Oui.', '', null]
    ]
  };
  var QTILES = [
    ['pSF', 'Statut final saisi', 'p', 'Cas confirmés non en cours d’hospitalisation ayant un statut final (Vivant / Décédé).', 'Vert ≥ 90 %, orange ≥ 80 %. Un statut final manquant fausse la létalité.', 'taux', true],
    ['pPEC', 'Fiche Prise en charge saisie', 'p', 'Cas confirmés, hors décès dans la communauté, ayant une fiche Prise en charge.', 'Vert ≥ 90 %, orange ≥ 80 %.', 'taux'],
    ['pSans', 'Dossiers sans anomalie', 'p', 'Patients (tous, lieu et période) sans aucun des contrôles de qualité listés plus bas.', 'Vert ≥ 90 %, orange ≥ 80 %.', 'taux'],
    ['aCorriger', 'Dossiers à corriger', 'n', 'Patients ayant au moins une anomalie.', 'Liste en bas de l’onglet Qualité, par N° Epid.', 'zero'],
    ['nAnomalies', 'Anomalies', 'n', 'Nombre total d’anomalies (un dossier peut en avoir plusieurs).', '', null],
    ['ouvertes', 'Fiches non complétées', 'n', 'Patients dont la fiche Statut final ou Prise en charge n’est pas marquée « complétée ».', 'À compléter dans DHIS2 Capture.', 'zero']
  ];
  function tiles(host, defs, k, notes, qual) {
    host.replaceChildren.apply(host, defs.map(function (t) {
      return tile({ lab: t[1], fmt: t[2], col: t[5], hero: t[6], k: t[7] }, k[t[0]], notes[t[0]] || null, [t[3], t[4], filtresTexte(qual)]);
    }));
  }
  function renderSynthese() {
    var r = state.result, k = r.k, f = state.filters, q = r.qualite.k;
    tiles($('#tiles-issues'), TILES.issues, k, {
      letalite: nf.format(k.deces) + ' décès / ' + nf.format(k.deces + k.gueris) + ' issues connues',
      decesCommu: k.decesCommu != null && k.decesInd ? 'entre ' + nf.format(k.decesCommu) + ' et ' + nf.format(k.decesCommu + k.decesInd) : null,
      patients: k.autres || k.nonCas || k.vivantsNP ? 'dont ' + [k.autres ? nf.format(k.autres) + ' autre(s) sortie(s)' : '', k.nonCas ? nf.format(k.nonCas) + ' non-cas' : '', k.vivantsNP ? nf.format(k.vivantsNP) + ' vivant(s) sans sortie' : ''].filter(Boolean).join(', ') : null
    });
    tiles($('#tiles-pec'), TILES.pec, k, { deces48: k.pDeces48 != null ? pf.format(k.pDeces48) + ' des décès au CTE' : null });
    tiles($('#tiles-qual'), QTILES.slice(0, 4), q, { pSF: nf.format(q.denSF) + ' cas attendus', pPEC: nf.format(q.denPEC) + ' cas attendus' }, true);
    $('#sub-issues').textContent = MVEP.POPS[f.pop] + ' admis ou confirmés du ' + fmtDate(f.debut) + ' au ' + fmtDate(f.fin) + ' ; en cours au ' + fmtDate(f.ref) + '.';
    var lieu = f.aire ? 'l’aire ' + de(f.aire) : f.zone ? 'la zone ' + de(f.zone) : 'le Haut-Uélé';
    var s = function (n, a, b) { return n > 1 ? b : a; };
    var parts = ['Dans ' + lieu + ', ', ['b', nf.format(k.patients)], ' ' + MVEP.POPS[f.pop].toLowerCase() + ' sur la période : ', ['b', nf.format(k.gueris)], s(k.gueris, ' guéri', ' guéris') + ', ', ['b', nf.format(k.deces)], s(k.deces, ' décès', ' décès')];
    if (k.letalite != null) parts.push(' (létalité ', ['b', pf.format(k.letalite)], ' parmi les issues connues)');
    parts.push(', ', ['b', nf.format(k.enCours)], ' en cours d’hospitalisation au ' + fmtDate(f.ref) + '.');
    if (k.sansIssue) parts.push(' ', ['b', nf.format(k.sansIssue)], s(k.sansIssue, ' patient n’a', ' patients n’ont') + ' pas d’issue saisie.');
    if (q.aCorriger) parts.push(' ', ['b', nf.format(q.aCorriger)], s(q.aCorriger, ' dossier', ' dossiers') + ' à corriger dans DHIS2 (onglet Qualité).');
    var lede = $('#lede');
    lede.replaceChildren.apply(lede, parts.map(function (p) { if (typeof p === 'string') return document.createTextNode(p); var e = document.createElement(p[0]); e.textContent = p[1]; return e; }));
  }
  function de(n) { return /^[aeiouyéèêâîôûh]/i.test(n) ? 'd’' + n : 'de ' + n; }

  /* ---------- Graphique SVG : barres groupées par semaine ---------- */
  var NS = 'http://www.w3.org/2000/svg';
  function el(tag, a, p) { var e = document.createElementNS(NS, tag); for (var k in a) e.setAttribute(k, a[k]); if (p) p.appendChild(e); return e; }
  function tw(svg, t) { var x = el('text', { x: -999, y: -999 }, svg); x.textContent = t; var w = x.getComputedTextLength ? x.getComputedTextLength() : t.length * 6.5; svg.removeChild(x); return w || t.length * 6.5; }
  function nice(v) { if (v <= 5) return 5; var p = Math.pow(10, Math.floor(Math.log10(v))), m = v / p; return (m <= 1 ? 1 : m <= 2 ? 2 : m <= 5 ? 5 : 10) * p; }
  function tipOn(host, svg, W, ml, bw, n, lines) {
    var tip = document.createElement('div'); tip.className = 'tip'; tip.hidden = true; host.appendChild(tip);
    var at = function (ev) {
      var r = svg.getBoundingClientRect(), sx = (ev.clientX - r.left) * (W / r.width), i = Math.floor((sx - ml) / bw);
      if (i < 0 || i >= n) return; var L = lines(i);
      tip.replaceChildren(); var b = document.createElement('b'); b.textContent = L[0]; tip.appendChild(b);
      L.slice(1).forEach(function (l) { var x = document.createElement('div'); x.textContent = l; tip.appendChild(x); });
      tip.hidden = false; var w = tip.offsetWidth;
      tip.style.left = Math.max(0, Math.min(host.clientWidth - w, (ml + i * bw + bw / 2) * (r.width / W) - w / 2)) + 'px'; tip.style.top = '0px';
    };
    svg.addEventListener('pointerdown', at); svg.addEventListener('pointermove', at);
    svg.addEventListener('pointerleave', function (e) { if (e.pointerType === 'mouse') tip.hidden = true; });
  }
  function semaines(host, data) {
    host.replaceChildren();
    var W = Math.max(280, host.clientWidth), H = 220, svg = el('svg', { viewBox: '0 0 ' + W + ' ' + H, role: 'img', 'aria-label': 'Admissions, guérisons et décès par semaine' }, host);
    if (!data.length) { var t0 = el('text', { x: W / 2, y: H / 2, 'text-anchor': 'middle' }, svg); t0.textContent = 'Aucune semaine dans la période.'; return; }
    var max = nice(Math.max(1, Math.max.apply(null, data.map(function (d) { return Math.max(d.adm, d.gr, d.dcd); }))));
    var ml = tw(svg, nf.format(max)) + 8, mr = 6, mt = 8, mb = 24, iw = W - ml - mr, ih = H - mt - mb, bw = iw / data.length;
    [0, .5, 1].forEach(function (p) {
      el('line', { x1: ml, x2: W - mr, y1: mt + ih - p * ih, y2: mt + ih - p * ih, style: 'stroke:var(--line)' }, svg);
      var a = el('text', { x: ml - 6, y: mt + ih - p * ih, 'text-anchor': 'end', dy: '0.32em' }, svg); a.textContent = nf.format(max * p);
    });
    var pas = Math.max(1, Math.ceil(data.length / 6)), sw = bw * 0.8 / 3;
    data.forEach(function (d, i) {
      var x = ml + i * bw + bw * 0.1;
      [['adm', 'var(--line-2)'], ['gr', 'var(--ok)'], ['dcd', 'var(--dec)']].forEach(function (s, j) {
        var v = d[s[0]]; if (!v) return; var h = v / max * ih;
        el('rect', { x: x + j * sw, width: Math.max(1, sw - 1), y: mt + ih - h, height: h, rx: 1.5, style: 'fill:' + s[1] }, svg);
      });
      if ((data.length - 1 - i) % pas === 0) { var t = el('text', { x: ml + i * bw + bw / 2, y: H - 6, 'text-anchor': 'middle' }, svg); t.textContent = fmtDate(d.semaine, true); }
    });
    tipOn(host, svg, W, ml, bw, data.length, function (i) { var d = data[i]; return ['Semaine du ' + fmtDate(d.semaine), 'Admissions : ' + nf.format(d.adm), 'Guérisons : ' + nf.format(d.gr), 'Décès : ' + nf.format(d.dcd)]; });
  }
  function bars(host, items, den, couleurs) {
    var max = Math.max(1, Math.max.apply(null, items.map(function (x) { return x.n; })));
    host.replaceChildren.apply(host, items.map(function (x) {
      var row = document.createElement('div'); row.className = 'bar';
      var l = document.createElement('span'); l.className = 'bl'; l.textContent = x.lab; l.title = x.lab;
      var t = document.createElement('span'); t.className = 'bt'; var i = document.createElement('i'); i.style.width = (x.n / max * 100) + '%';
      if (couleurs && couleurs[x.code || x.lab]) i.style.background = couleurs[x.code || x.lab];
      t.appendChild(i);
      var v = document.createElement('span'); v.className = 'bv'; v.textContent = nf.format(x.n) + (den ? ' · ' + pf.format(x.n / den) : '');
      row.append(l, t, v); return row;
    }));
    if (!items.length) { var p = document.createElement('p'); p.className = 'chart-note'; p.textContent = 'Aucune donnée.'; host.appendChild(p); }
  }
  var COUL_ISSUES = { GR: 'var(--ok)', DCD: 'var(--dec)', ENCOURS: 'var(--ink-2)', AUTRE: 'var(--prob)', NC: 'var(--alert)', VIVANT: 'var(--line-2)', INCONNU: 'var(--bad)' };

  function td(t, c) { var e = document.createElement('td'); e.textContent = t; if (c) e.className = c; return e; }
  function pctTd(v, coul) { var e = document.createElement('td'); e.className = 'n'; if (v == null) { e.textContent = '–'; return e; } if (!coul) { e.textContent = pf.format(v); return e; } var s = document.createElement('span'); s.className = 'pct ' + cls(v); s.textContent = pf.format(v); e.appendChild(s); return e; }
  function rougeTd(v) { var e = td(nf.format(v), 'n'); if (v > 0) { e.style.color = 'var(--bad)'; e.style.fontWeight = '600'; } return e; }
  function dfnTd(t, d) { var e = document.createElement('td'); e.className = 'first dfn'; e.textContent = t; var s = document.createElement('small'); s.textContent = d; e.appendChild(s); return e; }
  function jTd(v) { return td(v == null ? '–' : df1.format(v), 'n'); }

  function renderIssues() {
    if (state.tab !== 'issues') return;
    var r = state.result, k = r.k;
    semaines($('#ch-sem'), r.semaines);
    $('#sub-issue').textContent = nf.format(k.patients) + ' patients ; issue selon le statut final et la fiche Prise en charge, au ' + fmtDate(state.filters.ref) + '.';
    bars($('#bars-issues'), r.issues.filter(function (x) { return x.n; }), k.patients, COUL_ISSUES);
    var tb = $('#tb-cte');
    tb.replaceChildren.apply(tb, r.parCTE.map(function (x) {
      var tr = document.createElement('tr'); tr.appendChild(td(x.lieu, 'first'));
      [x.patients, x.enCours, x.gueris, x.deces].forEach(function (v) { tr.appendChild(td(nf.format(v), 'n')); });
      tr.appendChild(pctTd(x.letalite)); tr.appendChild(jTd(x.sejourMed)); tr.appendChild(jTd(x.delaiAdm)); return tr;
    }));
    var ta = $('#tb-age'), grp = function (t) { var tr = document.createElement('tr'); tr.className = 'grp'; var c = td(t); c.colSpan = 6; tr.appendChild(c); return tr; };
    var ligne = function (x) { var tr = document.createElement('tr'); tr.appendChild(td(x.lieu, 'first')); [x.patients, x.admis, x.gueris, x.deces].forEach(function (v) { tr.appendChild(td(nf.format(v), 'n')); }); tr.appendChild(pctTd(x.letalite)); return tr; };
    ta.replaceChildren.apply(ta, [grp('Âge (ans)')].concat(r.parAge.map(ligne), [grp('Sexe')], r.parSexe.map(ligne)));
    var nS = r.parSortie.reduce(function (t, x) { return t + x.n; }, 0);
    bars($('#bars-sortie'), r.parSortie, nS);
  }

  function freqRows(host, F) {
    host.replaceChildren.apply(host, F.items.map(function (x) {
      var tr = document.createElement('tr'); tr.appendChild(td(x.lab, 'first wrap'));
      tr.appendChild(td(nf.format(x.n), 'n')); tr.appendChild(pctTd(x.p)); tr.appendChild(pctTd(x.pGr)); tr.appendChild(pctTd(x.pDcd)); return tr;
    }));
    if (!F.items.length) { var tr = document.createElement('tr'), c = td('Aucune donnée renseignée.'); c.colSpan = 5; tr.appendChild(c); host.appendChild(tr); }
  }
  function etatRows(host, A, S) {
    var labs = []; A.items.concat(S.items).forEach(function (x) { if (labs.indexOf(x.lab) < 0) labs.push(x.lab); });
    labs.sort(function (a, b) { return (a === 'Non renseigné') - (b === 'Non renseigné'); });
    var get = function (E, l) { var x = E.items.find(function (y) { return y.lab === l; }); return x ? nf.format(x.n) + ' (' + pf.format(x.p) + ')' : '–'; };
    host.replaceChildren.apply(host, labs.map(function (l) { var tr = document.createElement('tr'); tr.appendChild(td(l, 'first')); tr.appendChild(td(get(A, l), 'n')); tr.appendChild(td(get(S, l), 'n')); return tr; }));
  }
  function renderSoins() {
    if (state.tab !== 'soins') return;
    var r = state.result, S = r.soins, E = r.etats, nPec = E.nutA.den;
    $('#sub-soins').textContent = nf.format(nPec) + ' fiches Prise en charge (' + MVEP.POPS[state.filters.pop].toLowerCase() + ', lieu et période choisis).';
    var sub = function (F, quoi) { return nf.format(F.den) + ' patients avec ' + quoi + ' renseignés, dont ' + nf.format(F.nGr) + ' guéris et ' + nf.format(F.nDcd) + ' décédés.'; };
    $('#sub-signes').textContent = sub(S.signes, 'signes cliniques'); freqRows($('#tb-signes'), S.signes);
    $('#sub-trait').textContent = sub(S.trait, 'traitements'); freqRows($('#tb-trait'), S.trait);
    $('#sub-comp').textContent = sub(S.comp, 'complications'); freqRows($('#tb-comp'), S.comp);
    $('#sub-comorb').textContent = 'Sur ' + nf.format(S.comorb.den) + ' fiches.';
    bars($('#bars-comorb'), S.comorb.items, S.comorb.den);
    var sout = [];
    [['therapie', 'Thérapie spécifique'], ['psy', 'Soutien psychosocial'], ['vacc', 'Vacciné contre Ebola']].forEach(function (x) {
      var o = E[x[0]].items.find(function (y) { return y.lab === 'Oui'; });
      sout.push({ lab: x[1] + ' : oui', n: o ? o.n : 0 });
    });
    bars($('#bars-soutien'), sout, nPec);
    etatRows($('#tb-nut'), E.nutA, E.nutS); etatRows($('#tb-men'), E.menA, E.menS);
  }

  function lieuRows(host, list, tot, clic) {
    var row = function (z, total) {
      var tr = document.createElement('tr'); if (total) tr.className = 'total'; else if (z.enCours) tr.className = 'actif';
      tr.appendChild(td(z.lieu, 'first'));
      [z.patients, z.admis, z.enCours, z.gueris, z.deces].forEach(function (v) { tr.appendChild(td(nf.format(v), 'n')); });
      tr.appendChild(pctTd(z.letalite)); tr.appendChild(pctTd(z.pSF, true)); tr.appendChild(pctTd(z.pPEC, true)); tr.appendChild(rougeTd(z.aCorriger));
      if (!total && clic) { tr.style.cursor = 'pointer'; tr.addEventListener('click', function () { clic(z); }); }
      return tr;
    };
    host.replaceChildren.apply(host, list.map(function (z) { return row(z); }).concat(tot ? [row(tot, true)] : []));
  }
  function renderZones() {
    if (state.tab !== 'zones') return;
    var r = state.result, f = state.filters;
    lieuRows($('#tb-zones'), r.zones, r.totalZones, function (z) { setLieu(z.lieu, '', 'Filtre : zone ' + de(z.lieu) + '.'); });
    $('#t-aires').textContent = f.zone ? 'Par aire de santé – zone ' + de(f.zone) : 'Par aire de santé – toutes les zones';
    lieuRows($('#tb-aires'), r.aires, null, function (a) {
      var z = (state.data.rows.find(function (x) { return x.aire === a.lieu; }) || {}).zone || f.zone;
      setLieu(z, a.lieu, 'Filtre : aire ' + de(a.lieu) + '.');
    });
  }

  function renderQualite() {
    if (state.tab !== 'qualite') return;
    var Q = state.result.qualite, f = state.filters;
    $('#sub-qual').textContent = 'Tous les patients (confirmés, probables, suspects, non-cas) du lieu et de la période : ' + nf.format(Q.k.patients) + ', dont ' + nf.format(Q.k.confirmes) + ' cas confirmés.';
    tiles($('#tiles-q'), QTILES, Q.k, { pSF: nf.format(Q.k.denSF) + ' cas attendus', pPEC: nf.format(Q.k.denPEC) + ' cas attendus' }, true);
    var tv = $('#tb-var'), g = null, out = [];
    Q.variables.forEach(function (v) {
      if (v.groupe !== g) { g = v.groupe; var tr0 = document.createElement('tr'); tr0.className = 'grp'; var c = td('Fiche « ' + g + ' »'); c.colSpan = 4; tr0.appendChild(c); out.push(tr0); }
      var tr = document.createElement('tr'); tr.appendChild(dfnTd(v.lab, 'Attendues : ' + v.def));
      tr.appendChild(pctTd(v.p, true)); tr.appendChild(td(nf.format(v.n), 'n')); tr.appendChild(td(nf.format(v.den), 'n'));
      out.push(tr);
    });
    tv.replaceChildren.apply(tv, out);
    var tc = $('#tb-ctrl');
    tc.replaceChildren.apply(tc, Q.controles.map(function (c) {
      var tr = document.createElement('tr'); tr.appendChild(dfnTd(c.lab, c.def)); tr.appendChild(rougeTd(c.n)); tr.appendChild(td(c.cat, 'cat-' + c.cat));
      if (c.n) { tr.style.cursor = 'pointer'; tr.addEventListener('click', function () { $('#q-liste').value = c.lab; state.cat = ''; state.nListe = 40; renderListe(); $('#q-liste').scrollIntoView({ behavior: 'smooth', block: 'start' }); }); }
      return tr;
    }));
    renderListe();
  }
  function renderListe() {
    var Q = state.result.qualite, C = MVEP.CONTROLES, q = MVEP.norm($('#q-liste').value);
    $$('#q-cat button').forEach(function (b) { b.setAttribute('aria-pressed', b.dataset.c === state.cat ? 'true' : 'false'); });
    var list = listeQ(); dl(function (T) { T.compter('dl-q', list.length); T.compter('dl-var', state.result.manquants.length); });
    $('#sub-liste').textContent = nf.format(Q.liste.length) + ' dossier' + (Q.liste.length > 1 ? 's' : '') + ' avec au moins une anomalie (' + nf.format(Q.k.nAnomalies) + ' anomalies). Retrouvez-les dans DHIS2 Capture par leur N° Epid. Touchez un contrôle ci-dessus pour filtrer.';
    var host = $('#list-q');
    host.replaceChildren.apply(host, list.slice(0, state.nListe).map(function (r) {
      var d = document.createElement('div'); d.className = 'item';
      var top = document.createElement('div'); top.className = 'top-line';
      var id = document.createElement('span'); id.className = 'idn'; id.textContent = r.epid || '(sans N° Epid)';
      var cat = r.ano.map(function (i) { return C[i][2]; }).sort(function (a, b) { return MVEP.CATS.indexOf(a) - MVEP.CATS.indexOf(b); })[0];
      var nb = document.createElement('span'); nb.className = 'nb c-' + cat; nb.textContent = r.ano.length + ' anomalie' + (r.ano.length > 1 ? 's' : '');
      top.append(id, nb);
      var m = document.createElement('div'); m.className = 'meta';
      var issue = (MVEP.ISSUES.find(function (x) { return x[0] === r.issue; }) || [, ''])[1];
      m.textContent = (r.classif || 'Classification non renseignée') + ' · ' + issue + ' · ' + (r.dAdm != null ? 'admis le ' + fmtDate(r.dAdm) : 'non admis') +
        (r.dIssue != null ? ' · issue le ' + fmtDate(r.dIssue) : '') + ' · ' + (r.zone || '–') + ' › ' + (r.aire || '–') + (r.cteNom ? ' · ' + r.cteNom : '');
      var tags = document.createElement('div'); tags.className = 'tags';
      r.ano.forEach(function (i) { var s = document.createElement('span'); s.className = 'c-' + C[i][2]; s.textContent = C[i][1]; s.title = C[i][3]; tags.appendChild(s); });
      d.append(top, m, tags); return d;
    }));
    if (!list.length) { var p = document.createElement('p'); p.className = 'sub'; p.textContent = q || state.cat ? 'Aucun dossier ne correspond.' : 'Aucune anomalie : bravo !'; host.appendChild(p); }
    $('#more-q').hidden = list.length <= state.nListe;
    $('#more-q').textContent = 'Afficher plus (' + nf.format(list.length - state.nListe) + ' restants)';
  }

  /* v68 : téléchargements Excel, seulement pour les listes à corriger ou à traiter (../telecharger.js) ; sans ce fichier, l'application fonctionne normalement, sans les nouveaux boutons */
  function dl(f) { if (window.MVETelecharger) f(window.MVETelecharger); }
  var ISSUE = {}; MVEP.ISSUES.forEach(function (x) { ISSUE[x[0]] = x[1]; });
  var DCAT = { com: 'Communautaire (hors CTE)', cte: 'Après admission', ind: 'À préciser' };
  var COL_P = [['N° Epid', 31], ['Zone de santé', 17], ['Aire de santé', 20], ['Sexe', 10], ['Âge (ans)', 9], ['Classification finale', 18], ['Date de notification', 13, 'd'], ['Début des symptômes', 13, 'd'], ['CTE', 22], ['Date d’admission', 13, 'd'], ['Statut final', 12],
    ['Statut à la sortie', 16], ['Date de sortie', 13, 'd'], ['Date de décès', 13, 'd'], ['Lieu du décès', 13], ['Décès : catégorie', 24], ['Issue retenue', 26], ['Thérapie spécifique', 12], ['Soutien psychosocial', 12], ['Complications', 40], ['Fiche statut final', 15], ['Fiche prise en charge', 15], ['Nombre d’anomalies', 11], ['Anomalies', 80]];
  function ligneP(r) {
    return [r.epid, r.zone, r.aire, r.sexe, r.ageA == null ? null : Math.round(r.ageA * 10) / 10, r.classif, r.dNotif, r.dDds, r.cteNom, r.dAdm, r.statut, r.sortie, r.dSortie != null ? r.dSortie : r.dSortHop, r.dDeces, r.lieuDeces, state.data.avecAlerte ? DCAT[r.dcat] : null, ISSUE[r.issue], r.therapie, r.psy,
      r.comp.join(' ; '), r.sfFiche, r.pecFiche, r.ano.length, r.ano.map(function (i) { return MVEP.CONTROLES[i][1]; }).join(' ; ')];
  }
  var COL_A = [['Type', 14], ['Anomalie', 36], ['N° Epid', 31], ['Zone de santé', 17], ['Aire de santé', 20], ['CTE', 22], ['Classification finale', 18], ['Explication', 90]];
  function anoP(rows, garder) { var l = []; rows.forEach(function (r) { r.ano.forEach(function (i) { var c = MVEP.CONTROLES[i]; if (!garder || garder(c)) l.push([c[2], c[1], r.epid, r.zone, r.aire, r.cteNom, r.classif, c[3]]); }); }); return l; }
  function feuillesP(nom, rows) { return [{ nom: nom, colonnes: COL_P, lignes: rows.map(ligneP) }, { nom: 'Une ligne par anomalie', colonnes: COL_A, lignes: anoP(rows) }]; }
  function listeQ() {
    var C = MVEP.CONTROLES, q = MVEP.norm($('#q-liste').value), l = state.result.qualite.liste.filter(function (r) { return !state.cat || r.ano.some(function (i) { return C[i][2] === state.cat; }); });
    return q ? l.filter(function (r) { return MVEP.norm([r.epid, r.zone, r.aire, r.cteNom, r.classif].concat(r.ano.map(function (i) { return C[i][1]; })).join(' ')).indexOf(q) >= 0; }) : l;
  }
  dl(function (T) {
    T.liste('dl-q', '#list-q', function () { return { nom: 'Dossiers à corriger', feuilles: feuillesP('Dossiers à corriger', listeQ()) }; });
    T.liste('dl-var', '#tab-qualite .tablewrap:has(#tb-var)', function () {
      return { nom: 'Dossiers à compléter', feuilles: [{ nom: 'Dossiers à compléter', colonnes: [['Fiche', 18], ['Variable manquante', 36], ['N° Epid', 31], ['Zone de santé', 17], ['Aire de santé', 20], ['CTE', 22], ['Classification finale', 18]], lignes: state.result.manquants.map(function (m) { var r = m[0]; return [m[1], m[2], r.epid, r.zone, r.aire, r.cteNom, r.classif]; }) }] };
    }, true, 'Télécharger les dossiers à compléter en Excel');
  });

  /* ---------- Onglets et feuilles ---------- */
  var ONGLETS = ['synthese', 'issues', 'soins', 'zones', 'qualite'];
  function showTab(name) {
    if (ONGLETS.indexOf(name) < 0) name = 'synthese';
    state.tab = name; lsSet('mvep-onglet', name);
    ONGLETS.forEach(function (t) { $('#tab-' + t).hidden = t !== name; });
    $$('#tabs button').forEach(function (b) { b.setAttribute('aria-selected', b.dataset.tab === name ? 'true' : 'false'); });
    window.scrollTo(0, 0);
    if (state.result) { renderIssues(); renderSoins(); renderZones(); renderQualite(); }
  }
  function openSheet(id) { closeSheets(true); $('#toast').hidden = true; $('#sheet-bg').hidden = false; $(id).hidden = false; history.pushState({ sheet: id }, ''); }
  function closeSheets(silent) {
    var open = $$('.sheet').some(function (s) { return !s.hidden; });
    $$('.sheet').forEach(function (s) { s.hidden = true; }); $('#sheet-bg').hidden = true;
    if (open && !silent && history.state && history.state.sheet) history.back();
  }
  window.addEventListener('popstate', function () { $$('.sheet').forEach(function (s) { s.hidden = true; }); $('#sheet-bg').hidden = true; });

  /* ---------- Événements ---------- */
  $$('#tabs button').forEach(function (b) { b.addEventListener('click', function () { showTab(b.dataset.tab); }); });
  $('#sheet-bg').addEventListener('click', function () { closeSheets(); });
  $$('[data-close]').forEach(function (b) { b.addEventListener('click', function () { closeSheets(); }); });
  $('#btn-menu').addEventListener('click', function () {
    var d = state.data, last = lsGet('mvep-sync-last');
    $('#menu-info').textContent = (d ? 'Données : ' + d.fichier + ', reçues le ' + new Date(d.chargeLe).toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' }) + '. ' : 'Aucune donnée chargée. ') +
      (sync.key ? 'Mise à jour automatique activée' + (last ? ', dernière vérification réussie le ' + new Date(last).toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' }) : '') + '.' : 'Mise à jour automatique désactivée.') +
      (function () { var e = lsGet('mvep-sync-err'); return e && e.m ? ' Dernier échec (' + new Date(e.t).toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' }) + ') : ' + e.m : ''; })() +
      (d && d.publie ? ' Publication du ' + new Date(d.publie).toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' }) + '.' : '');
    $('#btn-clear').hidden = !d; setSyncUI(); openSheet('#sheet-menu');
  });
  $('#btn-help').addEventListener('click', function () { openSheet('#sheet-help'); });
  $('#btn-sync').addEventListener('click', function () { syncNow(true); });
  $('#btn-sync-menu').addEventListener('click', function () { closeSheets(); syncNow(true); });
  $('#btn-auto').addEventListener('click', openPassword);
  $('#btn-auto-empty').addEventListener('click', function () {
    cleSuivi().then(function (ok) { if (ok) { setSyncUI(); toast('Mise à jour automatique activée avec le mot de passe de « Suivi MVE ».'); } else openPassword(); });
  });
  $('#btn-auto-off').addEventListener('click', function () { sync.key = null; store.del('cle'); setSyncUI(); closeSheets(); toast('Mise à jour automatique désactivée sur ce téléphone.'); });
  $('#form-pw').addEventListener('submit', function (e) { e.preventDefault(); var pw = $('#pw').value; if (!pw) { $('#pw-msg').textContent = 'Saisissez le mot de passe d’équipe.'; return; } connect(pw); });
  $('#pw-show').addEventListener('change', function () { $('#pw').type = $('#pw-show').checked ? 'text' : 'password'; });
  $('#btn-clear').addEventListener('click', function () {
    var b = $('#btn-clear');
    if (b.dataset.confirm !== '1') { b.dataset.confirm = '1'; b.textContent = 'Confirmer : effacer les données du téléphone'; return; }
    b.dataset.confirm = ''; b.textContent = 'Effacer les données de ce téléphone';
    store.del('dataset').then(function () {
      state.data = null; state.result = null; closeSheets();
      $$('.tab').forEach(function (t) { t.hidden = true; }); $('#empty').hidden = false; $('#tabs').hidden = true; $('#chips').hidden = true; $('#src').textContent = 'Aucune donnée chargée';
      toast('Données effacées de ce téléphone.');
    });
  });
  $('#f-zone').addEventListener('change', function () { fillAire($('#f-aire'), $('#f-zone').value, ''); if (draft && draft.periode === 'tout') majToutEpidemie(); });
  $('#q-periode').addEventListener('click', function (e) {
    var p = e.target.dataset && e.target.dataset.p; if (!p) return; draft.periode = p;
    var r = inputToS($('#f-ref').value) || state.filters.ref;
    if (p === 'tout') majToutEpidemie();
    else { $('#f-fin').value = sToInput(r); $('#f-debut').value = sToInput(r - (+p) + 1); }
  });
  // « Depuis le début de l'épidémie » : du début de l'épidémie dans la zone choisie jusqu'à la date de référence
  function majToutEpidemie() {
    var r = inputToS($('#f-ref').value); if (r == null) r = state.filters.ref;
    $('#f-debut').value = sToInput(Math.min(debutEpidemie(state.data.rows, $('#f-zone').value), r)); $('#f-fin').value = sToInput(r);
  }
  $('#q-ref').addEventListener('click', function (e) { var m = e.target.dataset && e.target.dataset.r; if (!m) return; draft.refMode = m; $('#f-ref').value = sToInput(today() - (+m)); if (draft.periode === 'tout') majToutEpidemie(); });
  $('#f-debut').addEventListener('input', function () { draft.periode = 'fixe'; });
  $('#f-fin').addEventListener('input', function () { draft.periode = 'fixe'; });
  $('#f-ref').addEventListener('input', function () { draft.refMode = 'fixe'; if (draft.periode === 'tout') majToutEpidemie(); });
  $('#btn-apply').addEventListener('click', applyFilters);
  $('#btn-reset').addEventListener('click', function () { lsSet('mvep-filtres', {}); closeSheets(); state.filters = resolveFilters(); render(); toast('Filtres réinitialisés.'); });
  $('#q-liste').addEventListener('input', function () { state.nListe = 40; renderListe(); });
  $('#q-cat').addEventListener('click', function (e) { var c = e.target.dataset ? e.target.dataset.c : undefined; if (c === undefined) return; state.cat = c; state.nListe = 40; renderListe(); });
  $('#more-q').addEventListener('click', function () { state.nListe += 40; renderListe(); });
  var rz;
  window.addEventListener('resize', function () { clearTimeout(rz); rz = setTimeout(function () { if (state.result) renderIssues(); }, 150); });
  document.addEventListener('visibilitychange', function () { if (document.visibilityState === 'visible' && Date.now() - (lsGet('mvep-sync-last') || 0) > 2 * 60000) syncNow(false); });
  window.addEventListener('online', function () { syncNow(false); });
  var installEvt = null;
  window.addEventListener('beforeinstallprompt', function (e) { e.preventDefault(); installEvt = e; $('#btn-install').hidden = false; });
  $('#btn-install').addEventListener('click', function () { if (!installEvt) return; closeSheets(); installEvt.prompt(); installEvt.userChoice.finally(function () { installEvt = null; $('#btn-install').hidden = true; }); });

  // Essais sur ordinateur (fichier de test non publié) : window.MVEP_charger(table)
  window.MVEP_charger = function (table, meta) { var d = setFromTable(table, Object.assign({ fichier: 'essai' }, meta || {})); setData(d, true); return d; };

  /* ---------- Démarrage ---------- */
  var cle = store.get('cle').then(function (c) { if (c && c.key) { sync.key = c.key; sync.salt = c.salt; sync.iter = c.iter; } }).catch(function () { /* aucune clé */ });
  cle.then(function () {
    setSyncUI();
    return store.get('dataset').then(function (d) {
      if (d && d.table) setData(setFromTable(d.table, { fichier: d.fichier, publie: d.publie, chargeLe: d.chargeLe }), false);
    }).catch(function () { /* première ouverture */ });
  }).then(function () {
    if (sync.key) return syncNow(false);
    return cleSuivi().then(function (ok) { if (ok) { setSyncUI(); toast('Mise à jour automatique activée avec le mot de passe de « Suivi MVE ».'); } });
  });
  if ('serviceWorker' in navigator && location.protocol !== 'file:') navigator.serviceWorker.register('sw.js').catch(function () { /* hors ligne indisponible */ });
})();
