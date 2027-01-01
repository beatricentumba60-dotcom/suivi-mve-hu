/* Interface de l'application « Suivi MVE ». Les calculs sont dans engine.js. */
(function () {
  'use strict';
  var $ = function (s) { return document.querySelector(s); };
  var $$ = function (s) { return Array.prototype.slice.call(document.querySelectorAll(s)); };

  var state = { data: null, filters: null, tab: 'synthese', result: null, carte: null, carteSel: null };
  var nf = new Intl.NumberFormat('fr-FR');
  var pf = new Intl.NumberFormat('fr-FR', { style: 'percent', maximumFractionDigits: 1 });
  var df1 = new Intl.NumberFormat('fr-FR', { maximumFractionDigits: 1 });

  /* ---------- Dates (numéros de série Excel) ---------- */
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function sToDate(s) { return MVE.serialToUTC(s); }
  function fmtDate(s, short) {
    if (s == null) return '–';
    var d = sToDate(s);
    return pad(d.getUTCDate()) + '/' + pad(d.getUTCMonth() + 1) + (short ? '' : '/' + d.getUTCFullYear());
  }
  function sToInput(s) { var d = sToDate(s); return d.getUTCFullYear() + '-' + pad(d.getUTCMonth() + 1) + '-' + pad(d.getUTCDate()); }
  function inputToS(v) { return v ? MVE.toSerial(v) : null; }
  function today() { return MVE.todaySerial(); }

  /* ---------- Stockage local (IndexedDB, reste sur le téléphone) ---------- */
  function idb() {
    return new Promise(function (res, rej) {
      var rq = indexedDB.open('suivi-mve', 1);
      rq.onupgradeneeded = function () { rq.result.createObjectStore('kv'); };
      rq.onsuccess = function () { res(rq.result); };
      rq.onerror = function () { rej(rq.error); };
    });
  }
  function kv(mode, fn) {
    return idb().then(function (db) {
      return new Promise(function (res, rej) {
        var tx = db.transaction('kv', mode), st = tx.objectStore('kv'), out = fn(st);
        tx.oncomplete = function () { res(out && out.result !== undefined ? out.result : undefined); };
        tx.onerror = function () { rej(tx.error); };
      });
    });
  }
  var store = {
    get: function (k) { return kv('readonly', function (s) { return s.get(k); }); },
    set: function (k, v) { return kv('readwrite', function (s) { s.put(v, k); }); },
    del: function (k) { return kv('readwrite', function (s) { s.delete(k); }); }
  };
  function lsGet(k) { try { return JSON.parse(localStorage.getItem(k)); } catch (e) { return null; } }
  function lsSet(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* stockage indisponible */ } }

  /* ---------- Messages ---------- */
  var toastTimer;
  function toast(msg, ms) {
    var t = $('#toast'); t.textContent = msg; t.hidden = false;
    clearTimeout(toastTimer); toastTimer = setTimeout(function () { t.hidden = true; }, ms || 3500);
  }
  function busy(on) { $('#busy').hidden = !on; }

  /* ---------- Lecture du fichier Excel ---------- */
  function readWorkbook(buf, name, garder) {
    busy(true);
    return new Promise(function (res) { setTimeout(res, 30); }).then(function () {
      var wb = XLSX.read(buf, { type: 'array', sheets: ['Données'], cellDates: false, cellFormula: false, cellHTML: false, cellText: false, dense: true });
      var sheet = wb.Sheets['Données'];
      if (!sheet) {
        // Autre nom de feuille : on cherche celle qui contient « Date notification »
        wb = XLSX.read(buf, { type: 'array', cellDates: false, cellFormula: false, cellHTML: false, cellText: false, dense: true, sheetRows: 2 });
        var found = wb.SheetNames.filter(function (n) {
          var h = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1 })[0] || [];
          return h.some(function (c) { return MVE.norm(c) === 'date notification'; });
        })[0];
        if (!found) throw new Error('Ce fichier ne contient pas la feuille « Données » de la liste linéaire MVE.');
        wb = XLSX.read(buf, { type: 'array', sheets: [found], cellDates: false, dense: true });
        sheet = wb.Sheets[found];
      }
      var table = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: null, blankrows: false });
      var out = MVE.normalize(table);
      var data = { rows: out.rows, extrait: out.extrait, fichier: name || 'fichier.xlsx', chargeLe: Date.now(),
        crec: state.data && state.data.crec || null }; // le classeur ne contient pas les rapports CREC : on garde les derniers reçus
      return store.set('dataset', data).catch(function () { /* stockage plein : on garde en mémoire */ }).then(function () { return data; });
    }).then(function (data) {
      busy(false);
      setData(data, !garder);
      toast(nf.format(alertesDe(data.rows).length) + ' alertes chargées.');
    }).catch(function (err) {
      busy(false);
      toast('Lecture impossible : ' + (err && err.message ? err.message : err), 6000);
    });
  }
  /* ---------- Mise à jour automatique ----------
     L'ordinateur publie « donnees.enc » à côté de l'application : la liste linéaire,
     compressée puis chiffrée (AES-256-GCM, clé tirée du mot de passe d'équipe par
     PBKDF2-SHA256). Le téléphone garde seulement la clé (non exportable), pas le mot de passe. */
  var REMOTE = 'donnees.enc';
  var sync = { key: null, salt: null, iter: 0, running: false };
  function b64(u8) { var s = ''; for (var i = 0; i < u8.length; i++) s += String.fromCharCode(u8[i]); return btoa(s); }
  function err(msg, code) { var e = new Error(msg); e.code = code; return e; }
  function parseHeader(buf) {
    var u8 = new Uint8Array(buf);
    if (u8.length < 40 || String.fromCharCode(u8[0], u8[1], u8[2], u8[3]) !== 'MVE1') throw err('Le fichier de données publié est illisible.');
    return { iter: new DataView(buf).getUint32(4), salt: u8.slice(8, 24), iv: u8.slice(24, 36), data: u8.slice(36) };
  }
  function deriveKey(pw, salt, iter) {
    return crypto.subtle.importKey('raw', new TextEncoder().encode(pw), 'PBKDF2', false, ['deriveKey']).then(function (base) {
      return crypto.subtle.deriveKey({ name: 'PBKDF2', salt: salt, iterations: iter, hash: 'SHA-256' }, base, { name: 'AES-GCM', length: 256 }, false, ['decrypt']);
    });
  }
  function decryptPayload(h, key) {
    return crypto.subtle.decrypt({ name: 'AES-GCM', iv: h.iv }, key, h.data).then(function (plain) {
      var ds = new Blob([plain]).stream().pipeThrough(new DecompressionStream('gzip'));
      return new Response(ds).text();
    }, function () { throw err('Mot de passe incorrect.', 'cle'); }).then(JSON.parse);
  }
  function fetchRemote() {
    return fetch(REMOTE + '?t=' + Date.now(), { cache: 'no-store' }).then(function (res) {
      if (res.status === 404) throw err('Aucune donnée n’a encore été publiée depuis l’ordinateur.', 'absent');
      if (!res.ok) throw err('Le site de l’application ne répond pas (erreur ' + res.status + ').');
      return res.arrayBuffer();
    }, function () { throw err('Connexion impossible : les dernières données restent affichées.', 'reseau'); });
  }
  function applyRemote(payload, force) {
    var out = MVE.normalize(payload.table), cur = state.data;
    if (!force && cur && cur.publie === payload.publie) return Promise.resolve(false);
    if (!force && cur && cur.extrait != null && out.extrait != null && out.extrait < cur.extrait) return Promise.resolve(false);
    var data = { rows: out.rows, extrait: out.extrait, fichier: 'mise à jour automatique', publie: payload.publie, directe: payload.directe, lieuCas: payload.lieuCas || null, chargeLe: Date.now(),
      centrale: payload.centrale || null,
      crec: payload.crec || (cur && cur.crec) || null }; // CREC : derniers rapports reçus gardés si la lecture a échoué
    return store.set('dataset', data).catch(function () { /* stockage plein */ }).then(function () { var y = window.scrollY; setData(data, !cur); if (cur) window.scrollTo(0, y); return true; }); // la lecture en cours garde sa position
  }
  function setSyncUI() {
    $('#btn-sync').hidden = !sync.key;
    $('#btn-sync').classList.toggle('spin', sync.running);
    $('#btn-sync-menu').hidden = !sync.key;
    $('#btn-auto').textContent = sync.key ? 'Changer le mot de passe d’équipe' : 'Activer la mise à jour automatique';
    $('#btn-auto-off').hidden = !sync.key;
  }
  function syncNow(manual) {
    if (!sync.key || sync.running) return Promise.resolve();
    sync.running = true; setSyncUI();
    return fetchRemote().then(function (buf) {
      var h = parseHeader(buf);
      if (b64(h.salt) !== sync.salt || h.iter !== sync.iter) throw err('Le mot de passe d’équipe a changé.', 'cle');
      return decryptPayload(h, sync.key);
    }).then(function (p) { return applyRemote(p, false); })
      .then(function (changed) {
        lsSet('mve-sync-last', Date.now());
        if (Date.now() - fc.vu > 30000) chargerFiches();
        if (changed) chargerCarte();
        if (changed && !manual) toast('Données mises à jour automatiquement.');
        else if (manual) toast(changed ? 'Données mises à jour.' : 'Les données sont déjà à jour.');
      })
      .catch(function (e) {
        if (e.code === 'cle') { sync.key = null; store.del('cle'); toast(e.message + ' Saisissez-le à nouveau.', 6000); openPassword(); }
        else if (manual || !state.data) toast(e.message, 5000);
      })
      .then(function () { sync.running = false; setSyncUI(); });
  }
  function openPassword() {
    $('#pw').value = ''; $('#pw-msg').textContent = ''; openSheet('#sheet-pass');
    setTimeout(function () { $('#pw').focus(); }, 50);
  }
  function connect(pw) {
    $('#pw-msg').textContent = 'Connexion…'; $('#btn-pw').disabled = true;
    fetchRemote().then(function (buf) {
      var h = parseHeader(buf);
      return deriveKey(pw, h.salt, h.iter).then(function (key) {
        return decryptPayload(h, key).then(function (p) {
          sync.key = key; sync.salt = b64(h.salt); sync.iter = h.iter;
          return store.set('cle', { key: key, salt: sync.salt, iter: h.iter }).catch(function () { /* clé gardée en mémoire */ })
            .then(function () { closeSheets(); return applyRemote(p, true); })
            .then(function () { lsSet('mve-sync-last', Date.now()); setSyncUI(); chargerFiches(); toast('Mise à jour automatique activée.'); });
        });
      });
    }).catch(function (e) { $('#pw-msg').textContent = e.message; })
      .then(function () { $('#btn-pw').disabled = false; });
  }

  // Programme d'ordinateur (dossier de classeurs) : lecture directe d'un classeur sans passer par le sélecteur de fichier
  window.MVE_lireClasseur = function (buf, name, garder) { return readWorkbook(buf, name, garder); };
  function openFile(file) {
    if (!file) return;
    file.arrayBuffer().then(function (b) { return readWorkbook(new Uint8Array(b), file.name); });
  }

  /* ---------- Filtres ---------- */
  function alertesDe(rows) { return rows.filter(function (r) { return !r.b; }); } // v58 : sans les lignes « cas seul » (voir engine.js)
  function minNotif(rows) { var m = Infinity; rows.forEach(function (r) { m = Math.min(m, r.n, r.cas ? MVE.dateCas(r) : r.n); }); return m; } // v66 : alertes et cas
  function maxNotif(rows) { var m = 0; rows.forEach(function (r) { m = Math.max(m, r.n, r.cas ? MVE.dateCas(r) : r.n); }); return m; }
  function zoneEq(a, b) { return String(a == null ? '' : a).trim().toLowerCase() === String(b == null ? '' : b).trim().toLowerCase(); }
  // Début de « Toute l'épidémie » : première alerte notifiée dans la zone choisie, cas ou non (v53 ; avant : premier cas) ;
  // à défaut (zone sans alerte), première alerte de la province.
  function debutEpidemie(rows, zone) {
    var mz = zone ? minNotif(rows.filter(function (r) { return zoneEq(r.zone, zone); })) : Infinity;
    if (mz !== Infinity) return { d: mz, src: 'zone' };
    var mp = minNotif(rows);
    return { d: mp === Infinity ? today() : mp, src: zone ? 'province' : 'zone' };
  }
  function resolveFilters() {
    var saved = lsGet('mve-filtres') || {}, rows = state.data.rows, t = today();
    var f = {
      zone: saved.zone || '', aire: saved.aire || '',
      periode: saved.periode || 'tout', debutFixe: saved.debutFixe, finFixe: saved.finFixe,
      refMode: saved.refMode || '0', refFixe: saved.refFixe
    };
    if (f.zone && MVE.zonesOf(rows).indexOf(f.zone) < 0) { f.zone = ''; f.aire = ''; }
    f.ref = f.refMode === 'fixe' ? f.refFixe : f.refMode === 'data' ? maxNotif(rows) : t - (+f.refMode || 0);
    if (f.periode === 'fixe') { f.debut = f.debutFixe; f.fin = f.finFixe; }
    else if (f.periode === 'tout') { var de = debutEpidemie(rows, f.zone); f.debutSrc = de.src; f.fin = f.ref; f.debut = Math.min(de.d, f.ref); }
    else { f.fin = f.ref; f.debut = f.ref - (+f.periode) + 1; }
    return f;
  }
  function saveFilters(f) {
    lsSet('mve-filtres', { zone: f.zone, aire: f.aire, periode: f.periode, debutFixe: f.debutFixe, finFixe: f.finFixe, refMode: f.refMode, refFixe: f.refFixe });
  }

  function fillZoneSelect(sel, value) {
    sel.replaceChildren(new Option('Toutes les zones', ''));
    MVE.zonesOf(state.data.rows).forEach(function (z) { sel.appendChild(new Option(z, z)); });
    sel.value = value || '';
  }
  function fillAireSelect(sel, zone, value) {
    sel.replaceChildren(new Option(zone ? 'Toutes les aires de ' + zone : 'Toutes les aires', ''));
    MVE.airesOf(state.data.rows, zone).forEach(function (a) { sel.appendChild(new Option(a, a)); });
    sel.value = value || '';
    if (sel.value !== (value || '')) sel.value = '';
  }

  var draft = null;
  function openFilters() {
    var f = state.filters;
    draft = JSON.parse(JSON.stringify(f));
    fillZoneSelect($('#f-zone'), f.zone);
    fillAireSelect($('#f-aire'), f.zone, f.aire);
    $('#f-debut').value = sToInput(f.debut); $('#f-fin').value = sToInput(f.fin); $('#f-ref').value = sToInput(f.ref);
    openSheet('#sheet-filtres');
  }
  function applyFilters() {
    var f = draft;
    f.zone = $('#f-zone').value; f.aire = $('#f-aire').value;
    var d = inputToS($('#f-debut').value), e = inputToS($('#f-fin').value), r = inputToS($('#f-ref').value);
    if (d == null || e == null || r == null) { toast('Renseignez les trois dates.'); return; }
    if (d > e) { toast('La date de début est après la date de fin.'); return; }
    if (f.periode === 'fixe') { f.debutFixe = d; f.finFixe = e; }
    if (f.refMode === 'fixe') f.refFixe = r;
    saveFilters(f);
    closeSheets();
    state.filters = resolveFilters();
    render();
  }

  /* ---------- Rendu ---------- */
  function setData(data, fresh) {
    state.data = data;
    state.filters = resolveFilters();
    $('#empty').hidden = true; $('#tabs').hidden = false; $('#chips').hidden = false;
    showTab(fresh ? 'synthese' : (lsGet('mve-onglet') || 'synthese'));
    render();
  }

  function render() {
    var d = state.data, f = state.filters;
    state.result = MVE.compute(d.rows, f);
    var ex = d.extrait != null ? sToDate(d.extrait) : null;
    $('#src').textContent = 'DHIS2 SNIS · extrait le ' + (ex ? pad(ex.getUTCDate()) + '/' + pad(ex.getUTCMonth() + 1) + '/' + ex.getUTCFullYear() + ' à ' + pad(ex.getUTCHours()) + 'h' + pad(ex.getUTCMinutes()) : '(date inconnue)') +
      ' · ' + nf.format(alertesDe(d.rows).length) + ' alertes' + (d.directe === true ? ' · lecture directe' : d.directe === false ? ' · tables d’analyse : alertes récentes peut-être absentes' : '');
    // Alerte de fraîcheur : extraction de plus de 2 jours
    var age = d.extrait != null ? (Date.now() - (sToDate(d.extrait).getTime() + new Date().getTimezoneOffset() * 60000)) / 864e5 : null;
    $('#src').classList.toggle('stale', age != null && age > 2);
    renderChips();
    renderSynthese();
    renderCourbes();
    renderZones();
    renderCarteTab();
    renderProfessions();
    renderTendance();
    renderCentrale();
    renderCrec();
    renderFiches();
  }

  function renderChips() {
    var f = state.filters, c = $('#chips');
    var lieu = f.aire ? f.aire + ' (' + (f.zone || 'aire') + ')' : (f.zone || 'Toutes les zones');
    var per = f.periode === 'tout' ? 'Toute l’épidémie (' + fmtDate(f.debut) + ' → ' + fmtDate(f.fin) + ')' : fmtDate(f.debut) + ' → ' + fmtDate(f.fin);
    var items = [['Lieu', lieu], ['Période', per], ['Réf.', fmtDate(f.ref)]];
    c.replaceChildren.apply(c, items.map(function (it) {
      var b = document.createElement('button'); b.className = 'chip';
      var bb = document.createElement('b'); bb.textContent = it[1];
      b.append(it[0] + ' : ', bb); b.addEventListener('click', openFilters); return b;
    }));
  }

  /* Indicateurs : libellé, valeur, définition (dictionnaire du classeur) */
  var P = 'Zone + aire + période (date de notification)';
  var PC = 'Zone + aire + période (date d’analyse pour les cas confirmés, de notification pour les probables)'; // v66
  var R = 'Zone + aire + date de référence (ignore la période)';
  var TILES = {
    cas: [
      ['cas', 'Cas (conf. + prob.)', 'n', 'Nombre total de cas MVE : confirmés + probables.', 'Ampleur de l’épidémie sur la période. Dénominateur de la létalité, du % vaccinés et du % contact connu.', PC, 'hero'],
      ['conf', 'Confirmés', 'n', 'Cas confirmés au laboratoire (« Cas confirmés » = 1).', 'Mesure la plus fiable : à privilégier pour comparer les zones et les périodes.', PC, 'k-conf'],
      ['prob', 'Probables', 'n', 'Classification finale = « Cas probable ».', 'Cas non testés, souvent des décès communautaires. Une part élevée signale des décès non prélevés.', PC, 'k-prob'],
      ['deces', 'Décès (cas)', 'n', 'Décès confirmés (indicateur DHIS2 « Décès confirmés ») + cas probables décédés (statut final « Décédé », nature « Décès », statut avant admission « Décédé » ou date de décès renseignée).', 'Gravité et retard de prise en charge. Les décès d’alertes non-cas ne sont pas comptés.', PC, 'k-dec'],
      ['decesConf', 'Décès confirmés', 'n', 'Indicateur DHIS2 « Décès confirmés » (Ox52yq3XZUX) : alerte validée, N° Epid et sexe renseignés, classification « Cas confirmé », et statut final « Décédé », issue « Décédé(e) » à la sortie ou nature « Décès ». Même chiffre que la tuile « Cumul Décès Confirmés » du tableau de bord DHIS2.', 'Décès parmi les cas confirmés. DHIS2 compte par date d’inscription, l’application par date d’analyse : sur une période partielle, un petit écart reste possible.', PC, 'k-dec'],
      ['dCom', 'Décès communautaires (hors CTE)', 'n', 'Décès confirmés dont l’alerte est de nature « Décès », dont le patient est mort avant son admission, ou est mort à domicile ou ailleurs sans admission saisie. Les cas probables n’y sont pas.', 'Règle de l’OMS : un décès est communautaire s’il survient hors d’un centre de traitement Ebola, même dans un hôpital ordinaire. Le vrai nombre se situe entre ce chiffre et ce chiffre + « Lieu du décès à préciser » (application « Qualité MVE », avec la liste des dossiers).', PC, 'k-dec'],
      ['dCte', 'Décès après admission', 'n', 'Décès confirmés avec une date d’admission saisie, sauf alerte de nature « Décès » ou patient mort avant l’admission.', 'En principe des décès en CTE. Le nom de l’établissement est rarement saisi. Communautaires + après admission + « Lieu du décès à préciser » (Qualité MVE) = « Décès confirmés ».', PC],
      ['letalite', 'Létalité', 'p', 'Décès (cas) ÷ Cas (conf. + prob.).', 'Létalité brute : les cas récents dont l’issue n’est pas encore connue la font sous-estimer.', PC],
      ['casJour', 'Nouveaux cas – jour de réf.', 'n', 'Cas confirmés analysés positifs, ou cas probables notifiés, à la date de référence.', 'À lire avec la tendance sur 7 jours et la courbe quotidienne.', R],
      ['cas7', 'Nouveaux cas (7 j)', 'n', 'Cas confirmés (date d’analyse) et probables (date de notification) entre la date de référence − 6 jours et la date de référence.', 'Principal indicateur d’évolution : hausse = transmission active ; baisse durable = contrôle en cours.', R],
      ['joursDepuis', 'Jours depuis le dernier cas confirmé', 'j', 'Date de référence − date de confirmation du dernier cas confirmé (première analyse positive ; à défaut, date de notification).', '< 21 j : transmission possible ; ≥ 21 j : une période d’incubation sans cas ; ≥ 42 j : critère OMS de fin d’épidémie.', R],
      ['delai', 'Délai moyen DDS → notification', 'd', 'Moyenne de (notification − début des symptômes) chez les cas confirmés, délais ≥ 0.', 'Rapidité de détection : plus il est court, plus les cas sont isolés tôt. Les fiches sans DDS sont exclues.', PC],
      ['pContact', '% cas avec contact Ebola connu', 'p', 'Cas avec « Contact avec malade Ebola » = Oui ÷ Cas.', 'Une part faible révèle des chaînes de transmission inconnues : renforcer le suivi des contacts.', PC],
      ['pVacc', '% cas vaccinés MVE', 'p', 'Cas avec « Vacciné MVE » = Oui ÷ Cas.', 'Les réponses Non, Inconnu et vides restent au dénominateur.', PC],
      ['cte', 'Admis au CTE sans sortie', 'n', 'Date d’admission CTE renseignée, sans date de sortie et non décédé.', 'Charge actuelle des CTE (lits occupés), surestimée si les sorties ne sont pas saisies.', 'Zone + aire uniquement (ignore période et date de référence)']
    ],
    alertes: [
      ['alertes', 'Alertes notifiées', 'n', 'Toutes les alertes dont la date de notification est dans la période.', 'Sensibilité de la surveillance : une chute brutale peut signaler un relâchement.', P],
      ['alertesJour', 'Alertes – jour de réf.', 'n', 'Alertes notifiées le jour de référence.', 'Activité de surveillance du jour.', R],
      ['validees', 'Alertes validées', 'n', 'Conclusion de l’alerte = « Validée ».', 'Alertes répondant à la définition de cas suspect, à prélever et isoler.', P],
      ['pValidees', '% alertes validées', 'p', 'Alertes validées ÷ alertes notifiées.', 'Un taux très bas ou très élevé interroge la qualité du tri des alertes.', P],
      ['attente', 'Validées non classées / suspects', 'n', 'Conclusion « Validée » et classification vide ou « Cas suspect ».', 'Charge en attente de résultat de laboratoire ou de saisie : à résorber rapidement.', P],
      ['prelevees', 'Alertes prélevées', 'n', 'Date de prélèvement renseignée.', 'Idéalement toutes les alertes validées sont prélevées.', P],
      ['recus', 'Échantillons reçus', 'n', 'Nombre de fiches du laboratoire avec la réception renseignée. Une alerte peut en avoir plusieurs. Même calcul que la tuile « Cumul Echantillons reçus » du tableau de bord DHIS2 (sCi33CDJKrO).', 'Volume arrivé au laboratoire. Ce n’est pas un nombre de personnes : voir « Alertes prélevées ». DHIS2 compte par date de la fiche, l’application par date de notification : sur une période partielle, un écart est normal.', P],
      ['analyses', 'Échantillons analysés', 'n', 'Nombre de fiches du laboratoire avec la réception et le résultat renseignés. Même calcul que la tuile « Cumul Echantillons analysés » du tableau de bord DHIS2 (ZbNyhRl28hL).', 'L’écart avec les échantillons reçus mesure les résultats en attente ou non saisis.', P],
      ['noncas', 'Non-cas', 'n', 'Indicateur DHIS2 « Non Cas » (mkyT4tONdVc) : alerte validée avec N° Epid et sexe, résultat de laboratoire négatif sans aucun positif, ou classification finale « Non cas ». Même chiffre que la tuile « Cumul Non Cas » du tableau de bord DHIS2.', 'Alertes écartées : un nombre élevé témoigne d’une surveillance sensible.', P],
      ['alertesDeces', 'Alertes décès', 'n', 'Alertes dont la nature est « Décès », qu’elles soient des cas ou non.', 'Décès signalés à la surveillance : chacun doit être investigué, prélevé (post-mortem) et inhumé de façon digne et sécurisée.', P]
    ],
    groupes: [
      ['enceintes', 'Femmes enceintes (cas)', 'n', 'Cas avec « Enceinte » = Oui.', 'Groupe à risque élevé : prise en charge spécifique et suivi du nouveau-né.', PC],
      ['allaitantes', 'Femmes allaitantes (cas)', 'n', 'Cas avec « Allaite » = Oui.', 'Suivre l’enfant comme contact à haut risque.', PC],
      ['ps', 'Personnel de santé infectés', 'n', 'Cas dont la profession est « Personnel de santé ».', 'Signal d’alerte sur la prévention et le contrôle des infections. Sous-estimé si la profession n’est pas renseignée.', PC],
      ['ppl', 'PPL infectés', 'n', 'Cas dont la profession est « PPL » (personnel de première ligne).', 'Signal d’alerte sur la PCI et le port des équipements de protection.', PC],
      ['psppl', 'Total PS + PPL infectés', 'n', 'Personnel de santé + PPL infectés.', 'Charge totale d’infections chez les intervenants de la santé et de la riposte.', PC]
    ]
  };
  function fmtVal(v, type) {
    if (v == null) return '–';
    if (type === 'p') return pf.format(v);
    if (type === 'd') return df1.format(v) + ' j';
    if (type === 'j') return nf.format(v) + ' j';
    return nf.format(v);
  }
  function joursClass(j) { return j == null ? '' : j < 21 ? 'bad' : j < 42 ? 'warn' : 'ok'; }

  function renderSynthese() {
    var k = state.result.k, f = state.filters;
    Object.keys(TILES).forEach(function (grp) {
      var host = $('#tiles-' + grp);
      host.replaceChildren.apply(host, TILES[grp].map(function (t) {
        var b = document.createElement('button');
        b.className = 'tile' + (t[6] ? ' ' + t[6] : '');
        if (t[0] === 'joursDepuis' && k.joursDepuis != null) b.className += ' s-' + joursClass(k.joursDepuis);
        var lab = document.createElement('span'); lab.className = 'lab'; lab.textContent = t[1];
        var val = document.createElement('span'); val.className = 'val'; val.textContent = fmtVal(k[t[0]], t[2]);
        b.append(lab, val);
        if (t[6] && t[6].indexOf('k-') === 0) { var tag = document.createElement('i'); tag.className = 'tag'; b.appendChild(tag); }
        if (t[0] === 'joursDepuis' && k.dernierConf) { var n = document.createElement('span'); n.className = 'note'; n.textContent = 'dernier le ' + fmtDate(k.dernierConf); b.appendChild(n); }
        if (t[0] === 'cas') { var n2 = document.createElement('span'); n2.className = 'note'; n2.textContent = nf.format(k.conf) + ' confirmés · ' + nf.format(k.prob) + ' probables'; b.appendChild(n2); }
        var n3 = noteTuile(t[0], k); if (n3) { var s3 = document.createElement('span'); s3.className = 'note'; s3.textContent = n3; b.appendChild(s3); }
        b.addEventListener('click', function () { showDef(t, fmtVal(k[t[0]], t[2])); });
        return b;
      }));
    });
    // Phrase de synthèse
    var de = function (n) { return /^[aeiouyéèêâîôûh]/i.test(n) ? 'd’' + n : 'de ' + n; };
    var lede = $('#lede'), lieu = f.aire ? 'l’aire ' + de(f.aire) : f.zone ? 'la zone ' + de(f.zone) : 'le Haut-Uélé';
    var parts = [
      'Dans ', lieu, ', ', f.periode === 'tout' ? 'depuis le début' : 'du ' + fmtDate(f.debut) + ' au ' + fmtDate(f.fin), ' : ',
      ['b', nf.format(k.cas)], ' cas, dont ', ['b', nf.format(k.deces)], ' décès (létalité ', ['b', pf.format(k.letalite)], '). ',
      ['b', nf.format(k.cas7)], ' nouveaux cas sur les 7 jours précédant le ' + fmtDate(f.ref) + '. '
    ];
    if (k.joursDepuis == null) parts.push('Aucun cas confirmé à cette date.');
    else parts.push('Dernier cas confirmé il y a ', ['b', nf.format(k.joursDepuis) + ' jour' + (k.joursDepuis > 1 ? 's' : '')], '.');
    lede.replaceChildren.apply(lede, parts.map(function (p) {
      if (typeof p === 'string') return document.createTextNode(p);
      var e = document.createElement(p[0]); e.textContent = p[1]; return e;
    }));
  }

  // Fiches du laboratoire non reçues (classeur Excel, tables d'analyse, données d'une version antérieure) : anciennes règles
  var DEF_SANS_LABO = {
    recus: 'Date de prélèvement renseignée (même calcul que « Alertes prélevées » : les fiches du laboratoire n’ont pas été reçues avec ces données).',
    analyses: 'Date d’analyse labo renseignée, une fois par alerte (les fiches du laboratoire n’ont pas été reçues avec ces données).'
  };
  function noteTuile(id, k) { // v61
    if (id === 'dCom' && k.dInd) return 'entre ' + nf.format(k.dCom) + ' et ' + nf.format(k.dCom + k.dInd) + ' : ' + nf.format(k.dInd) + ' lieu' + (k.dInd > 1 ? 'x' : '') + ' à préciser, voir Qualité MVE';
    if (id === 'alertesDeces') return 'pas toutes confirmées';
    return null;
  }
  function showDef(t, val) {
    if (DEF_SANS_LABO[t[0]] && !state.result.k.fichesLabo) { t = t.slice(); t[3] = DEF_SANS_LABO[t[0]]; t[4] = 'Chiffre plus bas que celui du tableau de bord DHIS2, qui compte toutes les fiches du laboratoire.'; }
    $('#t-def').textContent = t[1]; $('#def-val').textContent = val;
    $('#def-def').textContent = t[3]; $('#def-int').textContent = t[4]; $('#def-fil').textContent = t[5];
    openSheet('#sheet-def');
  }

  /* ---------- Graphiques SVG ---------- */
  var NS = 'http://www.w3.org/2000/svg';
  function svgEl(tag, attrs, parent) {
    var e = document.createElementNS(NS, tag);
    for (var a in attrs) e.setAttribute(a, attrs[a]);
    if (parent) parent.appendChild(e);
    return e;
  }
  function niceMax(v) {
    if (v <= 4) return Math.max(v, 1) <= 2 ? 2 : 4;
    var p = Math.pow(10, Math.floor(Math.log10(v))), m = v / p;
    var n = m <= 1 ? 1 : m <= 2 ? 2 : m <= 2.5 ? 2.5 : m <= 5 ? 5 : 10;
    return n * p;
  }
  function textWidth(svg, txt) {
    var t = svgEl('text', { x: -999, y: -999 }, svg); t.textContent = txt;
    var w = t.getComputedTextLength ? t.getComputedTextLength() : txt.length * 6.5;
    svg.removeChild(t); return w || txt.length * 6.5;
  }
  function makeTip(host) {
    var tip = document.createElement('div'); tip.className = 'tip'; tip.hidden = true; host.appendChild(tip);
    return {
      show: function (x, y, title, lines) {
        tip.replaceChildren(); var b = document.createElement('b'); b.textContent = title; tip.appendChild(b);
        lines.forEach(function (l) { var s = document.createElement('div'); s.textContent = l; tip.appendChild(s); });
        tip.hidden = false;
        var w = tip.offsetWidth, W = host.clientWidth;
        tip.style.left = Math.max(0, Math.min(W - w, x - w / 2)) + 'px';
        tip.style.top = Math.max(0, y - tip.offsetHeight - 10) + 'px';
      },
      hide: function () { tip.hidden = true; }
    };
  }

  /* Colonnes verticales empilées, avec courbes optionnelles */
  function columns(host, o) {
    host.replaceChildren();
    var W = Math.max(280, host.clientWidth), H = o.height || 210;
    var svg = svgEl('svg', { viewBox: '0 0 ' + W + ' ' + H, role: 'img', 'aria-label': o.aria }, host);
    var data = o.data;
    var stackMax = Math.max.apply(null, data.map(function (d) { return o.bars.reduce(function (t, s) { return t + (d[s.key] || 0); }, 0); }).concat((o.lines || []).map(function (s) { return Math.max.apply(null, data.map(function (d) { return d[s.key] || 0; })); })).concat([0]));
    var max = niceMax(stackMax || 1);
    var ml = Math.ceil(textWidth(svg, nf.format(max))) + 8, mr = 6, mt = 8, mb = 24;
    var iw = W - ml - mr, ih = H - mt - mb, bw = iw / data.length;
    var y = function (v) { return mt + ih - (v / max) * ih; };
    var g = svgEl('g', { class: 'grid' }, svg);
    [0, .25, .5, .75, 1].forEach(function (p) {
      var v = max * p; if (max <= 4 && v % 1) return;
      svgEl('line', { x1: ml, x2: W - mr, y1: y(v), y2: y(v) }, g);
      var t = svgEl('text', { x: ml - 6, y: y(v), 'text-anchor': 'end', dy: '0.32em' }, svg); t.textContent = nf.format(v);
    });
    // étiquettes de l'axe X espacées pour ne pas se chevaucher
    var lw = textWidth(svg, o.xLabel(data[0])) + 10, every = Math.max(1, Math.ceil(lw / bw));
    data.forEach(function (d, i) {
      var x = ml + i * bw, y0 = mt + ih;
      o.bars.forEach(function (s) {
        var v = d[s.key] || 0; if (!v) return;
        var h = (v / max) * ih;
        svgEl('rect', { x: x + bw * 0.12, width: Math.max(1, bw * 0.76), y: y0 - h, height: h, rx: Math.min(2, bw * 0.2), style: 'fill:' + s.color }, svg);
        y0 -= h;
      });
      if (i % every === 0 && (data.length - i) >= every * 0.6) {
        var t = svgEl('text', { x: x + bw / 2, y: H - 6, 'text-anchor': 'middle' }, svg); t.textContent = o.xLabel(d);
      }
    });
    (o.lines || []).forEach(function (s) {
      var pts = data.map(function (d, i) { return (ml + i * bw + bw / 2) + ',' + y(d[s.key] || 0); }).join(' ');
      svgEl('polyline', { points: pts, fill: 'none', style: 'stroke:' + s.color, 'stroke-width': 2, 'stroke-linejoin': 'round' }, svg);
      data.forEach(function (d, i) { if (d[s.key]) svgEl('circle', { cx: ml + i * bw + bw / 2, cy: y(d[s.key]), r: 2.6, style: 'fill:' + s.color }, svg); });
    });
    var tip = makeTip(host), sel = null;
    var hl = svgEl('rect', { y: mt, height: ih, width: bw, fill: 'currentColor', opacity: 0, 'pointer-events': 'none' }, svg);
    var hit = svgEl('rect', { x: ml, y: mt, width: iw, height: ih, fill: 'transparent' }, svg);
    function at(ev) {
      var r = svg.getBoundingClientRect(), sx = (ev.clientX - r.left) * (W / r.width);
      var i = Math.floor((sx - ml) / bw); if (i < 0 || i >= data.length) return;
      sel = i; hl.setAttribute('x', ml + i * bw); hl.setAttribute('opacity', 0.06);
      var d = data[i];
      tip.show((ml + i * bw + bw / 2) * (r.width / W), y(o.bars.reduce(function (t, s) { return t + (d[s.key] || 0); }, 0)) * (r.height / H), o.tipTitle(d),
        o.bars.concat(o.lines || []).map(function (s) { return s.name + ' : ' + nf.format(d[s.key] || 0); }));
    }
    hit.addEventListener('pointerdown', at); hit.addEventListener('pointermove', at);
    hit.addEventListener('pointerleave', function (ev) { if (ev.pointerType === 'mouse') { tip.hide(); hl.setAttribute('opacity', 0); } });
  }

  /* Barres horizontales groupées (cas et décès par lieu) */
  function hbars(host, rows) {
    host.replaceChildren();
    if (!rows.length) { host.textContent = 'Aucune donnée.'; return; }
    var W = Math.max(280, host.clientWidth), rowH = 30, H = rows.length * rowH + 6;
    var svg = svgEl('svg', { viewBox: '0 0 ' + W + ' ' + H, role: 'img', 'aria-label': 'Cas et décès par lieu' }, host);
    var lw = Math.max.apply(null, rows.map(function (r) { return textWidth(svg, r.lieu); })) + 10;
    lw = Math.min(lw, W * 0.42);
    var max = Math.max.apply(null, rows.map(function (r) { return r.cas; }).concat([1]));
    var vw = textWidth(svg, nf.format(max)) + 8, iw = W - lw - vw;
    rows.forEach(function (r, i) {
      var y = i * rowH + 3;
      var t = svgEl('text', { x: lw - 8, y: y + rowH / 2 - 2, 'text-anchor': 'end', dy: '0.32em' }, svg); t.textContent = r.lieu;
      var wc = (r.cas / max) * iw, wd = (r.dec / max) * iw;
      svgEl('rect', { x: lw, y: y + 3, width: Math.max(r.cas ? 2 : 0, wc), height: 11, rx: 2, style: 'fill:var(--conf)' }, svg);
      svgEl('rect', { x: lw, y: y + 15, width: Math.max(r.dec ? 2 : 0, wd), height: 8, rx: 2, style: 'fill:var(--dec)' }, svg);
      var v = svgEl('text', { x: lw + wc + 5, y: y + 9, dy: '0.32em', class: 'vlab' }, svg); v.textContent = nf.format(r.cas);
      if (r.dec) { var v2 = svgEl('text', { x: lw + wd + 5, y: y + 19.5, dy: '0.32em' }, svg); v2.textContent = nf.format(r.dec); }
    });
  }

  /* Pyramide des âges */
  function pyramid(host, age, aria) {
    host.replaceChildren();
    var W = Math.max(280, host.clientWidth), rowH = 28, H = age.length * rowH + 22;
    var svg = svgEl('svg', { viewBox: '0 0 ' + W + ' ' + H, role: 'img', 'aria-label': aria || 'Pyramide des cas par âge et sexe' }, host);
    var max = Math.max.apply(null, age.map(function (a) { return Math.max(a.h, a.f); }).concat([1]));
    var mid = W / 2, lab = 46, vw = textWidth(svg, nf.format(max)) + 8, half = mid - lab / 2 - vw;
    age.slice().reverse().forEach(function (a, i) {
      var y = i * rowH + 4, wh = (a.h / max) * half, wf = (a.f / max) * half;
      svgEl('rect', { x: mid - lab / 2 - wh, y: y, width: wh, height: rowH - 8, rx: 2, style: 'fill:var(--men)' }, svg);
      svgEl('rect', { x: mid + lab / 2, y: y, width: wf, height: rowH - 8, rx: 2, style: 'fill:var(--women)' }, svg);
      var t = svgEl('text', { x: mid, y: y + (rowH - 8) / 2, 'text-anchor': 'middle', dy: '0.32em' }, svg); t.textContent = a.tranche;
      var th = svgEl('text', { x: mid - lab / 2 - wh - 5, y: y + (rowH - 8) / 2, 'text-anchor': 'end', dy: '0.32em', class: 'vlab' }, svg); th.textContent = nf.format(a.h);
      var tf = svgEl('text', { x: mid + lab / 2 + wf + 5, y: y + (rowH - 8) / 2, dy: '0.32em', class: 'vlab' }, svg); tf.textContent = nf.format(a.f);
    });
    var sh = svgEl('text', { x: mid - lab / 2, y: H - 4, 'text-anchor': 'end' }, svg);
    sh.textContent = 'Hommes ' + nf.format(age.reduce(function (t, a) { return t + a.h; }, 0));
    var sf = svgEl('text', { x: mid + lab / 2, y: H - 4 }, svg);
    sf.textContent = 'Femmes ' + nf.format(age.reduce(function (t, a) { return t + a.f; }, 0));
  }

  function renderCourbes() {
    if (state.tab !== 'courbes') return;
    var r = state.result;
    columns($('#ch-courbe'), {
      data: r.courbe, aria: 'Courbe épidémique par semaine de début des symptômes',
      bars: [{ key: 'conf', name: 'Confirmés', color: 'var(--conf)' }, { key: 'prob', name: 'Probables', color: 'var(--prob)' }],
      xLabel: function (d) { return fmtDate(d.semaine, true); },
      tipTitle: function (d) { return 'Semaine du ' + fmtDate(d.semaine); }
    });
    columns($('#ch-notif'), {
      data: r.parNotif, aria: 'Cas par semaine d’analyse (confirmés) ou de notification (probables)',
      bars: [{ key: 'conf', name: 'Confirmés', color: 'var(--conf)' }, { key: 'prob', name: 'Probables', color: 'var(--prob)' }],
      xLabel: function (d) { return fmtDate(d.semaine, true); },
      tipTitle: function (d) { return 'Semaine du ' + fmtDate(d.semaine); }
    });
    $('#sub-jours').textContent = 'Alertes par date de notification, cas confirmés par date d’analyse, du ' + fmtDate(state.filters.ref - 29) + ' au ' + fmtDate(state.filters.ref) + ' (date de référence).';
    columns($('#ch-jours'), {
      data: r.jours, aria: 'Alertes, cas confirmés et décès des 30 derniers jours',
      bars: [{ key: 'alertes', name: 'Alertes', color: 'var(--alert)' }],
      lines: [{ key: 'conf', name: 'Cas confirmés', color: 'var(--conf)' }, { key: 'dec', name: 'Décès (cas)', color: 'var(--dec)' }],
      xLabel: function (d) { return fmtDate(d.jour, true); },
      tipTitle: function (d) { return fmtDate(d.jour); }
    });
    pyramid($('#ch-age'), r.age);
    var note = $('#age-note');
    note.hidden = !r.ageInconnu;
    note.textContent = r.ageInconnu ? nf.format(r.ageInconnu) + ' cas sans âge ou sans sexe ne figurent pas dans la pyramide.' : '';
    pyramid($('#ch-age-dec'), r.ageDec, 'Pyramide des décès par âge et sexe');
    var noteDec = $('#age-dec-note');
    noteDec.hidden = !r.ageDecInconnu;
    noteDec.textContent = r.ageDecInconnu ? nf.format(r.ageDecInconnu) + ' décès sans âge ou sans sexe ne figurent pas dans la pyramide.' : '';
  }

  function td(txt, cls) { var e = document.createElement('td'); e.textContent = txt; if (cls) e.className = cls; return e; }
  function pillTd(j) {
    var e = document.createElement('td'); e.className = 'n';
    if (j == null) { e.textContent = '–'; return e; }
    var s = document.createElement('span'); s.className = 'pill ' + joursClass(j); s.textContent = nf.format(j); e.appendChild(s); return e;
  }

  /* ---------- Carte des aires de santé et aires actives (carte.js) ---------- */
  var CARTE_URL = 'carte.json';
  function chargerCarte() {
    var local = store.get('carte').then(function (c) { if (c && c.aires && !state.carte) { state.carte = c; if (state.result) { renderCarteTab(); renderCentrale(); } } })
      .catch(function () { /* première ouverture */ });
    if (location.protocol === 'file:') return local;
    return local.then(function () {
      return fetch(CARTE_URL, { cache: 'no-cache' }).then(function (res) { return res.ok ? res.json() : null; }, function () { return null; });
    }).then(function (c) {
      if (!c || !c.aires || (state.carte && state.carte.genere === c.genere)) return;
      state.carte = c; store.set('carte', c).catch(function () { /* stockage plein */ });
      if (state.result) { renderCarteTab(); renderCentrale(); }
    });
  }
  function indCarte() { var v = lsGet('mve-carte-ind'); return MVECarte.INDICATEURS[v] ? v : 'conf'; }
  function renderCarte() {
    var f = state.filters, d = state.data, C = state.carte, ind = indCarte();
    var A = MVECarte.stats(d.rows, f, C), S = MVECarte.synthese(A, f.zone);
    if (!state.carteSel && f.aire) state.carteSel = MVECarte.cle(f.zone, f.aire);
    if (state.carteSel && (!A[state.carteSel] || (f.zone && MVECarte.norm(A[state.carteSel].zone) !== MVECarte.norm(f.zone)))) state.carteSel = null;
    $$('#seg-carte button').forEach(function (b) { b.setAttribute('aria-pressed', b.dataset.ind === ind ? 'true' : 'false'); });
    $('#carte-titre').textContent = f.zone ? 'Carte des aires de santé – ' + f.zone : 'Carte des aires de santé';
    var per = f.periode === 'tout' ? 'toute l’épidémie' : fmtDate(f.debut) + ' → ' + fmtDate(f.fin);
    $('#carte-sub').textContent = MVECarte.INDICATEURS[ind].aide + (ind === 'statut' ? ' Référence : ' + fmtDate(f.ref) + '.' : ' Période : ' + per + '.');
    var host = $('#ch-carte'), note = [];
    if (!C) {
      host.replaceChildren(); var p = document.createElement('p'); p.className = 'chart-note';
      p.textContent = 'Le fond de carte n’est pas encore sur ce téléphone : il arrive avec la prochaine publication (connexion Internet nécessaire une fois).';
      host.appendChild(p); $('#leg-carte').replaceChildren();
    } else {
      MVECarte.dessiner(host, C, A, {
        indicateur: ind, zone: f.zone, selection: state.carteSel,
        hauteurMax: Math.max(320, Math.min(620, window.innerHeight * 0.62)),
        onSelect: function (k) { state.carteSel = state.carteSel === k ? null : k; renderCarte(); }
      });
      MVECarte.legende($('#leg-carte'), ind, C, f.zone);
      var hors = S.touchees.filter(function (o) { return !o.contour; });
      if (hors.length) note.push('Sans contour sur la carte (comptées dans les tableaux) : ' + hors.map(function (o) { return o.aire + ' (' + o.zone + ')'; }).join(', ') + '.');
      if (ind === 'taux' && C.popAnnee) note.push('Population ' + C.popAnnee + ' : ' + (C.popSource || 'DHIS2 « Population de l’Aire de Santé »') + '.');
    }
    $('#note-carte').textContent = note.join(' ');
    $('#note-carte').hidden = !note.length;
    // Détail de l'aire touchée
    var info = $('#info-carte'), o = state.carteSel ? A[state.carteSel] : null;
    info.replaceChildren();
    if (!o) {
      info.textContent = C ? 'Touchez une aire pour voir son détail.' + (f.zone ? '' : ' Choisissez une zone dans les filtres (ou touchez-la dans le tableau plus bas) pour l’agrandir.') : '';
      info.hidden = !C;
    } else {
      info.hidden = false;
      var t = document.createElement('b'); t.className = 't'; t.textContent = o.aire + ' · zone de ' + o.zone; info.appendChild(t);
      var kv = document.createElement('div'); kv.className = 'kv';
      [['Cas (période)', nf.format(o.cas) + ' (' + nf.format(o.conf) + ' conf., ' + nf.format(o.prob) + ' prob.)'],
        ['Décès (période)', nf.format(o.dec)],
        ['Population', o.pop ? nf.format(o.pop) : 'inconnue'],
        ['Taux d’attaque', o.taux == null ? '–' : df1.format(o.taux) + ' / 100 000'],
        ['Dernier confirmé', o.dernierConf == null ? 'aucun' : fmtDate(o.dernierConf) + ' (' + nf.format(o.jours) + ' j)'],
        ['Statut', MVECarte.STATUTS[o.statut].lib]].forEach(function (x) {
        var dv = document.createElement('div'), sp = document.createElement('span'); sp.textContent = x[0] + ' : ';
        dv.append(sp, x[1]); kv.appendChild(dv);
      });
      info.appendChild(kv);
      var btn = document.createElement('button'); btn.type = 'button';
      if (!f.zone) {
        btn.textContent = 'Agrandir la zone de ' + o.zone;
        btn.addEventListener('click', function () { filtrerZone(o.zone); });
      } else {
        btn.textContent = 'Voir toute la province';
        btn.addEventListener('click', function () { filtrerZone(''); });
      }
      info.appendChild(btn);
    }
    // Aires actives
    var tiles = [
      ['active', 'Aires actives', S.n.active, 'Dernier cas confirmé il y a moins de 21 jours.'],
      ['surveillance', 'Aires sous surveillance', S.n.surveillance, 'Dernier cas confirmé il y a 21 à 41 jours.'],
      ['calme', 'Aires calmes (≥ 42 j)', S.n.calme, 'Aires touchées, sans cas confirmé depuis au moins 42 jours.'],
      ['jamais', 'Aires sans cas confirmé', S.n.jamais, 'Aucun cas confirmé depuis le début de l’épidémie.']
    ];
    var th = $('#tiles-aires');
    th.replaceChildren.apply(th, tiles.map(function (x) {
      var b = document.createElement('div'); b.className = 'tile flat st-' + x[0];
      var tag = document.createElement('span'); tag.className = 'tag';
      var lab = document.createElement('span'); lab.className = 'lab'; lab.textContent = x[1];
      var val = document.createElement('span'); val.className = 'val'; val.textContent = nf.format(x[2]);
      var nt = document.createElement('span'); nt.className = 'note';
      nt.textContent = S.n.total ? pf.format(x[2] / S.n.total) + ' des ' + nf.format(S.n.total) + ' aires' : x[3];
      b.title = x[3]; b.append(tag, lab, val, nt); return b;
    }).concat(f.zone ? [] : [(function () {
      var b = document.createElement('div'); b.className = 'tile flat st-active';
      var tag = document.createElement('span'); tag.className = 'tag';
      var lab = document.createElement('span'); lab.className = 'lab'; lab.textContent = 'Zones avec une aire active';
      var val = document.createElement('span'); val.className = 'val'; val.textContent = nf.format(S.zonesActives.length);
      var nt = document.createElement('span'); nt.className = 'note'; nt.textContent = S.zonesActives.join(', ') || 'aucune';
      b.append(tag, lab, val, nt); return b;
    })()]));
    $('#aires-sub').textContent = 'Statut selon les jours écoulés depuis le dernier cas confirmé, au ' + fmtDate(f.ref) + (f.zone ? ' – zone de ' + f.zone : ' – toutes les zones') + '.';
    var tb = $('#tb-aires');
    var recentes = S.touchees.filter(function (o) { return o.statut === 'active' || o.statut === 'surveillance'; });
    var montrees = state.toutesAires ? S.touchees : recentes;
    var trs = montrees.map(function (o) {
      var tr = document.createElement('tr'); if (o.statut === 'active') tr.className = 'active';
      tr.appendChild(td(o.aire, 'first')); tr.appendChild(td(o.zone));
      [o.cas, o.conf, o.dec].forEach(function (v) { tr.appendChild(td(nf.format(v), 'n')); });
      tr.appendChild(td(o.taux == null ? '–' : df1.format(o.taux), 'n'));
      tr.appendChild(td(fmtDate(o.dernierConf))); tr.appendChild(pillTd(o.jours));
      tr.style.cursor = 'pointer';
      tr.addEventListener('click', function () {
        state.carteSel = o.cle; renderCarte();
        var c = $('#card-carte'); if (c.scrollIntoView) c.scrollIntoView({ behavior: 'smooth', block: 'start' });
      });
      return tr;
    });
    if (!trs.length) {
      var tr = document.createElement('tr');
      var c = td(S.touchees.length ? 'Aucune aire active ni sous surveillance.' : 'Aucune aire avec un cas confirmé.', 'first'); c.colSpan = 8; tr.appendChild(c); trs.push(tr);
    }
    tb.replaceChildren.apply(tb, trs);
    var bt = $('#btn-aires');
    bt.hidden = S.touchees.length === recentes.length;
    bt.textContent = state.toutesAires ? 'Afficher seulement les aires actives et sous surveillance (' + nf.format(recentes.length) + ')'
      : 'Afficher toutes les aires touchées (' + nf.format(S.touchees.length) + ')';
  }
  /* Onglet Carte : carte, aires actives, propagation, foyers */
  function renderCarteTab() {
    if (state.tab !== 'carte' || !state.result) return;
    renderCarte(); renderPropagation(); renderFoyers();
  }

  /* ---------- 3. Propagation semaine par semaine ---------- */
  var prop = { idx: null, timer: null, P: null, cleP: null };
  function stopAnim() {
    if (prop.timer) { clearInterval(prop.timer); prop.timer = null; }
    $('#prop-play-ico').setAttribute('d', 'M7 4.5v15l12-7.5z'); $('#prop-play').setAttribute('aria-label', 'Lancer l’animation');
  }
  function renderPropagation(seulementCarte) {
    var f = state.filters, C = state.carte, d = state.data;
    var k = [d.publie, d.chargeLe, f.ref, f.zone].join('|');
    if (prop.cleP !== k) { prop.P = MVECarte.propagation(d.rows, C, f.ref, f.zone); prop.cleP = k; prop.idx = null; stopAnim(); }
    var S = prop.P.semaines, host = $('#ch-prop');
    $('#prop-titre').textContent = 'Propagation semaine par semaine' + (f.zone ? ' – ' + f.zone : '');
    if (!C || !S.length) {
      host.replaceChildren(); $('#leg-prop').replaceChildren(); $('#ch-prop-serie').replaceChildren();
      $('#prop-txt').textContent = !C ? 'Le fond de carte n’est pas encore sur ce téléphone.' : 'Aucun cas confirmé jusqu’à la date de référence.';
      $('#prop-w').disabled = true; $('#prop-play').disabled = true; $('#prop-lab').textContent = '';
      return;
    }
    $('#prop-w').disabled = false; $('#prop-play').disabled = false;
    if (prop.idx == null || prop.idx >= S.length) prop.idx = S.length - 1;
    var w = S[prop.idx], rg = $('#prop-w');
    rg.max = S.length - 1; rg.value = prop.idx;
    $('#prop-lab').textContent = 'Sem. du ' + fmtDate(w.semaine, true);
    MVECarte.dessiner(host, C, {}, {
      zone: f.zone, ariaLabel: 'Propagation – semaine du ' + fmtDate(w.semaine), hauteurMax: Math.max(300, Math.min(560, window.innerHeight * 0.55)),
      couleur: function (cle) { return MVECarte.ETATS[MVECarte.etatSemaine(prop.P.parAire[cle], w.semaine, w.fin)].coul; }
    });
    var leg = $('#leg-prop'); leg.replaceChildren();
    ['nouvelle', 'semaine', 'active', 'touchee', 'jamais'].forEach(function (e) {
      var sp = document.createElement('span'), i = document.createElement('i'); i.style.background = MVECarte.ETATS[e].coul;
      sp.append(i, MVECarte.ETATS[e].lib); leg.appendChild(sp);
    });
    var t = $('#prop-txt'); t.replaceChildren();
    var parts = [['Semaine du ' + fmtDate(w.semaine) + ' au ' + fmtDate(w.fin) + ' : ', null], [nf.format(w.cas), 1],
      [' cas confirmé' + (w.cas > 1 ? 's' : '') + ' dans ', null], [nf.format(w.airesCas), 1], [' aire' + (w.airesCas > 1 ? 's' : '') + ', dont ', null],
      [nf.format(w.nouvelles), 1], [' touchée' + (w.nouvelles > 1 ? 's' : '') + ' pour la première fois. Fin de semaine : ', null],
      [nf.format(w.actives), 1], [' aire' + (w.actives > 1 ? 's' : '') + ' active' + (w.actives > 1 ? 's' : '') + ', ', null],
      [nf.format(w.touchees), 1], [' touchée' + (w.touchees > 1 ? 's' : '') + ' depuis le début.', null]];
    parts.forEach(function (p) { if (p[1]) { var b = document.createElement('b'); b.textContent = p[0]; t.appendChild(b); } else t.appendChild(document.createTextNode(p[0])); });
    if (seulementCarte) return;
    columns($('#ch-prop-serie'), {
      data: S, height: 170, aria: 'Aires touchées par semaine',
      bars: [{ key: 'nouvelles', name: 'Aires touchées pour la 1re fois', color: 'var(--c4)' }],
      lines: [{ key: 'airesCas', name: 'Aires avec des cas', color: 'var(--ink-2)' }],
      xLabel: function (x) { return fmtDate(x.semaine, true); },
      tipTitle: function (x) { return 'Semaine du ' + fmtDate(x.semaine); }
    });
    // Toucher une barre affiche cette semaine sur la carte
    var hit = $('#ch-prop-serie svg rect[fill="transparent"]');
    if (hit) hit.addEventListener('pointerdown', function (ev) {
      var r = hit.getBoundingClientRect(), i = Math.floor((ev.clientX - r.left) / r.width * S.length);
      if (i >= 0 && i < S.length) { stopAnim(); prop.idx = i; renderPropagation(true); }
    });
  }

  /* ---------- 4. Foyers (balayage spatial de Kulldorff) ---------- */
  var foy = { cle: null, R: null, sel: null };
  function fenFoyers() { var v = lsGet('mve-foyers-fen'); return v === '42' || v === 'periode' ? v : '21'; }
  function renderFoyers() {
    var f = state.filters, C = state.carte, d = state.data, fen = fenFoyers();
    $$('#seg-foyers button').forEach(function (b) { b.setAttribute('aria-pressed', b.dataset.fen === fen ? 'true' : 'false'); });
    var debut = fen === 'periode' ? f.debut : f.ref - (+fen) + 1, fin = fen === 'periode' ? f.fin : f.ref;
    $('#foy-sub').textContent = 'Groupes d’aires voisines où les cas confirmés sont nettement plus nombreux qu’attendu au vu de leur population. Du ' +
      fmtDate(debut) + ' au ' + fmtDate(fin) + ', toute la province.';
    var host = $('#ch-foyers'), liste = $('#liste-foyers');
    if (!C) { host.replaceChildren(); liste.replaceChildren(); $('#leg-foyers').replaceChildren(); $('#foy-note').textContent = 'Le fond de carte n’est pas encore sur ce téléphone.'; return; }
    var k = [d.publie, d.chargeLe, debut, fin, C.genere].join('|');
    if (foy.cle !== k) {
      var A = MVECarte.stats(d.rows, { debut: debut, fin: fin, ref: f.ref }, C), cas = {};
      Object.keys(A).forEach(function (x) { if (A[x].conf) cas[x] = A[x].conf; });
      foy.R = MVECarte.foyers(C, cas, {}); foy.cle = k; foy.sel = null; foy.A = A;
    }
    var R = foy.R, groupes = R.foyers.map(function (F, i) {
      return { cles: F.cles, classe: i === 0 ? 'foyer' : 'foyer2', etiquette: String(i + 1) };
    });
    var dansFoyer = {}; R.foyers.forEach(function (F, i) { Object.keys(F.cles).forEach(function (c) { dansFoyer[c] = i; }); });
    MVECarte.dessiner(host, C, foy.A, {
      zone: f.zone, groupes: groupes, ariaLabel: 'Foyers de cas', hauteurMax: Math.max(300, Math.min(560, window.innerHeight * 0.55)),
      selection: foy.sel != null && R.foyers[foy.sel] ? R.foyers[foy.sel].centre.cle : null,
      couleur: function (cle, st) {
        if (dansFoyer[cle] != null) return st.conf ? 'var(--c4)' : 'var(--c2)';
        return st.conf ? 'var(--c1)' : 'var(--c0)';
      }
    });
    var leg = $('#leg-foyers'); leg.replaceChildren();
    [['var(--c4)', 'Aire d’un foyer, avec cas'], ['var(--c2)', 'Aire d’un foyer, sans cas'], ['var(--c1)', 'Cas hors foyer'], ['var(--c0)', 'Aucun cas']].forEach(function (x) {
      var sp = document.createElement('span'), i = document.createElement('i'); i.style.background = x[0]; sp.append(i, x[1]); leg.appendChild(sp);
    });
    liste.replaceChildren();
    if (R.N < 3) {
      var p0 = document.createElement('p'); p0.className = 'chart-note';
      p0.textContent = R.N ? 'Trop peu de cas confirmés (' + R.N + ') sur cette période pour rechercher des foyers.' : 'Aucun cas confirmé sur cette période.';
      liste.appendChild(p0);
    } else if (!R.foyers.length) {
      var p1 = document.createElement('p'); p1.className = 'carte-info';
      p1.textContent = 'Aucun foyer significatif : les ' + nf.format(R.N) + ' cas confirmés de la période ne sont pas plus regroupés que ne le voudrait le hasard, compte tenu de la population des aires.';
      liste.appendChild(p1);
    }
    R.foyers.forEach(function (F, i) {
      var c = document.createElement('div'); c.className = 'foyer-c' + (foy.sel === i ? ' sel' : '');
      var zs = {}; F.aires.forEach(function (a) { zs[a.zone] = 1; });
      var t = document.createElement('b'); t.className = 't'; t.textContent = 'Foyer ' + (i + 1) + ' · ' + Object.keys(zs).join(', ');
      var l1 = document.createElement('div');
      l1.textContent = nf.format(F.cas) + ' cas confirmés pour ' + df1.format(F.attendus) + ' attendus : risque ' + df1.format(F.rr) +
        ' fois plus élevé que dans le reste de la province (p ' + (F.p <= 0.001 ? '≤ 0,001' : '= ' + String(Math.round(F.p * 1000) / 1000).replace('.', ',')) + ').';
      var l2 = document.createElement('div'); l2.className = 'm';
      l2.textContent = F.aires.length + ' aire' + (F.aires.length > 1 ? 's' : '') + ' (' + nf.format(F.pop) + ' hab.) : ' +
        F.aires.map(function (a) { return a.aire + (a.cas ? ' (' + a.cas + ')' : ''); }).join(', ') + '.';
      c.append(t, l1, l2);
      c.addEventListener('click', function () { foy.sel = foy.sel === i ? null : i; renderFoyers(); });
      liste.appendChild(c);
    });
    var note = 'Méthode : balayage spatial de Kulldorff (modèle de Poisson, comme le logiciel SaTScan). Chaque aire et ses voisines les plus proches (jusqu’à 15 aires et 20 % de la population) sont comparées au reste de la province ; ' +
      nf.format(R.simulations) + ' simulations de Monte-Carlo donnent la valeur p. Seuls les foyers avec p < 0,05 et au moins 3 cas sont montrés. Population ' + (C.popAnnee || '') + '.';
    if (R.hors) note += ' ' + nf.format(R.hors) + ' cas d’unités sans contour ou sans population (ex. CTE) ne sont pas pris en compte.';
    $('#foy-note').textContent = note;
  }

  function filtrerZone(z) {
    var saved = lsGet('mve-filtres') || {}; saved.zone = z; saved.aire = ''; lsSet('mve-filtres', saved);
    state.filters = resolveFilters(); render(); toast(z ? 'Filtre : zone de ' + z + '.' : 'Filtre : toutes les zones.');
  }

  /* ---------- Onglet Tendance (Rt, projection, fin de l'épidémie) ---------- */
  var df2 = new Intl.NumberFormat('fr-FR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  function tuileT(host, lab, val, note, cls, def, lec, fil) {
    var b = document.createElement('button'); b.className = 'tile' + (cls ? ' ' + cls : '');
    var l = document.createElement('span'); l.className = 'lab'; l.textContent = lab;
    var v = document.createElement('span'); v.className = 'val'; v.textContent = val;
    b.append(l, v);
    if (note) { var n = document.createElement('span'); n.className = 'note'; n.textContent = note; b.appendChild(n); }
    b.addEventListener('click', function () { showDef([null, lab, null, def, lec, fil], val); });
    host.appendChild(b);
  }
  function rtChart(host, serie, d0, per) {
    host.replaceChildren();
    var pts = serie.filter(function (e) { return e.jour >= d0; });
    if (!pts.length) { host.textContent = 'Pas assez de recul pour tracer Rt.'; return; }
    var W = Math.max(280, host.clientWidth), H = 210;
    var svg = svgEl('svg', { viewBox: '0 0 ' + W + ' ' + H, role: 'img', 'aria-label': 'Évolution de Rt' }, host);
    var fi = pts.filter(function (e) { return e.fiable; });
    var max = Math.min(5, Math.max(2, Math.ceil(Math.max.apply(null, fi.map(function (e) { return e.haut; }).concat([1.5])) * 2) / 2));
    var ml = 30, mr = 8, mt = 8, mb = 24, iw = W - ml - mr, ih = H - mt - mb;
    var x = function (j) { return ml + (pts.length < 2 ? iw / 2 : (j - pts[0].jour) / (pts[pts.length - 1].jour - pts[0].jour) * iw); };
    var y = function (v) { return mt + ih - Math.min(v, max) / max * ih; };
    var g = svgEl('g', { class: 'grid' }, svg);
    for (var v = 0; v <= max + 1e-9; v += max > 3 ? 1 : 0.5) {
      svgEl('line', { x1: ml, x2: W - mr, y1: y(v), y2: y(v) }, g);
      var t = svgEl('text', { x: ml - 5, y: y(v), 'text-anchor': 'end', dy: '0.32em' }, svg); t.textContent = df1.format(v);
    }
    svgEl('line', { x1: ml, x2: W - mr, y1: y(1), y2: y(1), style: 'stroke:var(--muted)', 'stroke-width': 1.2, 'stroke-dasharray': '4 3' }, svg);
    // Mode « période » : zone de la période et Rt de la période
    if (per && per.fin >= pts[0].jour) {
      var xa = x(Math.max(per.debut, pts[0].jour)), xb = x(Math.min(per.fin, pts[pts.length - 1].jour));
      svgEl('rect', { x: xa, y: mt, width: Math.max(2, xb - xa), height: ih, style: 'fill:var(--prob)', opacity: 0.12 }, svg);
      if (per.fiable) {
        svgEl('line', { x1: xa, x2: xb, y1: y(per.moy), y2: y(per.moy), style: 'stroke:var(--prob)', 'stroke-width': 2.4 }, svg);
        var lb = svgEl('text', { x: Math.min(xb, W - mr) - 2, y: y(per.moy) - 5, 'text-anchor': 'end', style: 'fill:var(--prob);font-weight:700' }, svg);
        lb.textContent = 'Rt période ' + df2.format(per.moy);
      }
    }
    // segments fiables continus
    var segs = [], cur = [];
    pts.forEach(function (e) { if (e.fiable) cur.push(e); else if (cur.length) { segs.push(cur); cur = []; } });
    if (cur.length) segs.push(cur);
    segs.forEach(function (sg) {
      var band = sg.map(function (e) { return x(e.jour) + ',' + y(e.haut); }).concat(sg.slice().reverse().map(function (e) { return x(e.jour) + ',' + y(e.bas); })).join(' ');
      svgEl('polygon', { points: band, style: 'fill:var(--conf)', opacity: 0.18 }, svg);
      svgEl('polyline', { points: sg.map(function (e) { return x(e.jour) + ',' + y(e.moy); }).join(' '), fill: 'none', style: 'stroke:var(--conf)', 'stroke-width': 2, 'stroke-linejoin': 'round' }, svg);
    });
    // axe X : ~5 dates
    var n = 5;
    for (var i = 0; i < n; i++) {
      var j = Math.round(pts[0].jour + (pts[pts.length - 1].jour - pts[0].jour) * i / (n - 1));
      var tx = svgEl('text', { x: x(j), y: H - 6, 'text-anchor': i === 0 ? 'start' : i === n - 1 ? 'end' : 'middle' }, svg); tx.textContent = fmtDate(j, true);
    }
    var tip = makeTip(host), hit = svgEl('rect', { x: ml, y: mt, width: iw, height: ih, fill: 'transparent' }, svg);
    var mk = svgEl('circle', { r: 3.5, style: 'fill:var(--conf)', opacity: 0 }, svg);
    function at(ev) {
      var rr = svg.getBoundingClientRect(), sx = (ev.clientX - rr.left) * (W / rr.width);
      var best = null; pts.forEach(function (e) { if (!best || Math.abs(x(e.jour) - sx) < Math.abs(x(best.jour) - sx)) best = e; });
      if (!best) return;
      mk.setAttribute('cx', x(best.jour)); mk.setAttribute('cy', y(best.moy)); mk.setAttribute('opacity', best.fiable ? 1 : 0);
      tip.show(x(best.jour) * (rr.width / W), y(best.moy) * (rr.height / H), 'Au ' + fmtDate(best.jour),
        best.fiable ? ['Rt : ' + df2.format(best.moy) + ' (' + df2.format(best.bas) + ' – ' + df2.format(best.haut) + ')', 'Cas dans la fenêtre de 14 j : ' + nf.format(best.cas)]
          : ['Trop peu de cas (' + nf.format(best.cas) + ' sur 14 j)']);
    }
    hit.addEventListener('pointerdown', at); hit.addEventListener('pointermove', at);
    hit.addEventListener('pointerleave', function (ev) { if (ev.pointerType === 'mouse') { tip.hide(); mk.setAttribute('opacity', 0); } });
  }
  function projChart(host, sem) {
    host.replaceChildren();
    var W = Math.max(280, host.clientWidth), H = 210;
    var svg = svgEl('svg', { viewBox: '0 0 ' + W + ' ' + H, role: 'img', 'aria-label': 'Cas observés et projetés par semaine' }, host);
    var max = niceMax(Math.max.apply(null, sem.map(function (s) { return Math.max(s.obs || 0, s.sim ? s.sim.h95 : 0); }).concat([1])));
    var ml = Math.ceil(textWidth(svg, nf.format(max))) + 8, mr = 6, mt = 8, mb = 24, iw = W - ml - mr, ih = H - mt - mb, bw = iw / sem.length;
    var y = function (v) { return mt + ih - (v / max) * ih; };
    var g = svgEl('g', { class: 'grid' }, svg);
    [0, .25, .5, .75, 1].forEach(function (p) {
      var v = max * p; if (max <= 4 && v % 1) return;
      svgEl('line', { x1: ml, x2: W - mr, y1: y(v), y2: y(v) }, g);
      var t = svgEl('text', { x: ml - 6, y: y(v), 'text-anchor': 'end', dy: '0.32em' }, svg); t.textContent = nf.format(v);
    });
    var iRef = sem.findIndex(function (s) { return s.future; });
    if (iRef > 0) svgEl('line', { x1: ml + iRef * bw, x2: ml + iRef * bw, y1: mt, y2: mt + ih, style: 'stroke:var(--muted)', 'stroke-dasharray': '3 3' }, svg);
    sem.forEach(function (s, i) {
      var x0 = ml + i * bw, cx = x0 + bw / 2;
      if (s.sim) {
        svgEl('line', { x1: cx, x2: cx, y1: y(s.sim.b95), y2: y(s.sim.h95), style: 'stroke:var(--muted)', 'stroke-width': 1.3 }, svg);
        svgEl('rect', { x: x0 + bw * 0.2, width: bw * 0.6, y: y(s.sim.h50), height: Math.max(1, y(s.sim.b50) - y(s.sim.h50)), style: 'fill:var(--prob)', opacity: 0.35, rx: 2 }, svg);
        svgEl('line', { x1: x0 + bw * 0.14, x2: x0 + bw * 0.86, y1: y(s.sim.med), y2: y(s.sim.med), style: 'stroke:var(--prob)', 'stroke-width': 3 }, svg);
      }
      if (s.obs && !s.future) {
        var h = (s.obs / max) * ih;
        svgEl('rect', { x: x0 + bw * (s.sim ? 0.36 : 0.14), width: bw * (s.sim ? 0.28 : 0.72), y: mt + ih - h, height: h, rx: 2, style: 'fill:var(--conf)', opacity: s.partielle ? 0.75 : 1 }, svg);
      }
      if (i % 2 === 0 || bw > 34) { var t = svgEl('text', { x: cx, y: H - 6, 'text-anchor': 'middle' }, svg); t.textContent = fmtDate(s.debut, true); }
    });
    var tip = makeTip(host), hit = svgEl('rect', { x: ml, y: mt, width: iw, height: ih, fill: 'transparent' }, svg);
    function at(ev) {
      var rr = svg.getBoundingClientRect(), sx = (ev.clientX - rr.left) * (W / rr.width), i = Math.floor((sx - ml) / bw);
      if (i < 0 || i >= sem.length) return; var s = sem[i], l = [];
      if (s.obs != null) l.push('Cas déjà notifiés : ' + nf.format(s.obs));
      if (s.sim) l.push('Projection : ' + nf.format(s.sim.med) + ' (50 % : ' + nf.format(s.sim.b50) + '–' + nf.format(s.sim.h50) + ' ; 95 % : ' + nf.format(s.sim.b95) + '–' + nf.format(s.sim.h95) + ')');
      tip.show((ml + i * bw + bw / 2) * (rr.width / W), y(Math.max(s.obs || 0, s.sim ? s.sim.h95 : 0)) * (rr.height / H), 'Semaine du ' + fmtDate(s.debut, true) + ' au ' + fmtDate(s.fin, true), l);
    }
    hit.addEventListener('pointerdown', at); hit.addEventListener('pointermove', at);
    hit.addEventListener('pointerleave', function (ev) { if (ev.pointerType === 'mouse') tip.hide(); });
  }
  var cacheTd = { cle: null, res: null };
  function renderTendance() {
    if (state.tab !== 'tendance' || !state.data) return;
    var f = state.filters, rows = state.data.rows, Tn = window.MVETendance;
    var zr = f.zone ? rows.filter(function (r) { return r.zone === f.zone; }) : rows;
    var cle = (state.data.publie || state.data.chargeLe) + '|' + f.zone + '|' + f.ref;
    var R = cacheTd.cle === cle ? cacheTd.res : (cacheTd.res = Tn.analyser(zr, f.ref), cacheTd.cle = cle, cacheTd.res);
    var lieu = f.zone ? 'la zone ' + (/^[aeiouyéèêâîôûh]/i.test(f.zone) ? 'd’' : 'de ') + f.zone : 'le Haut-Uélé', ta = $('#tiles-rt'), tp = $('#tiles-proj'), tf = $('#tiles-fin');
    [ta, tp, tf].forEach(function (h) { h.replaceChildren(); });
    var FIL = (f.zone ? 'Zone ' + f.zone : 'Toute la province') + ' ; date de référence ' + fmtDate(f.ref) + ' (Rt quotidien : la période choisie ne s’applique pas, toute l’épidémie est utilisée).';
    // Fin de l'épidémie
    var js = R.joursSans;
    $('#td-fin-sub').textContent = R.dernierConf == null ? 'Aucun cas confirmé dans ' + lieu + '.'
      : R.dernierConfLabo ? 'Dernier cas confirmé : confirmé par le laboratoire le ' + fmtDate(R.dernierConf) + (R.dernierConfNotif !== R.dernierConf ? ' (alerte notifiée le ' + fmtDate(R.dernierConfNotif) + ')' : '') + '.'
      : 'Dernier cas confirmé : alerte notifiée le ' + fmtDate(R.dernierConfNotif) + ' (date d’analyse labo non renseignée dans DHIS2 : la date de notification est utilisée).';
    tuileT(tf, 'Jours sans nouveau cas confirmé', js == null ? '–' : nf.format(js) + ' j', js == null ? '' : (js >= 42 ? 'objectif de 42 jours atteint' : 'encore ' + nf.format(42 - js) + ' j sans cas'),
      'flat ' + (js == null ? '' : js < 21 ? 's-bad' : js < 42 ? 's-warn' : 's-ok'), 'Date de référence − date de confirmation du dernier cas confirmé (première analyse positive ; à défaut, date de notification).', 'Moins de 21 j : transmission possible ; 21 à 41 j : surveillance ; 42 j et plus : fin de la transmission.', FIL);
    tuileT(tf, 'Fin possible de l’épidémie', R.finPossible == null ? '–' : fmtDate(R.finPossible), R.finPossible == null ? '' : (js >= 42 ? 'critère atteint' : 'si aucun nouveau cas confirmé'),
      'flat', 'Date de confirmation du dernier cas confirmé + 42 jours.', 'Date repoussée à chaque nouveau cas confirmé.', FIL);
    $('#td-progress').firstChild.style.width = (js == null ? 0 : Math.min(100, js / 42 * 100)) + '%';
    var mode = rtMode(), perMode = mode === 'periode';
    function phraseActuelle(R, P) {
      var rt = R.rt;
      if (!rt) return '';
      if (!rt.fiable) return ' Transmission actuelle (Rt quotidien au ' + fmtDate(R.T) + ') : trop peu de cas récents pour conclure.';
      var L = Tn.lecture(rt), t = ' Transmission actuelle (Rt quotidien au ' + fmtDate(R.T) + ', 14 derniers jours estimables) : ' + df2.format(rt.moy) +
        ' (IC 95 % : ' + df2.format(rt.bas) + ' – ' + df2.format(rt.haut) + ') : ' + L.texte.charAt(0).toLowerCase() + L.texte.slice(1);
      if (P && P.fiable) {
        if (rt.moy < P.moy * 0.8) t += ', en ralentissement par rapport à la période' + (L.classe === 'good' ? '' : ' (à confirmer)');
        else if (rt.moy > P.moy * 1.2) t += ', en accélération par rapport à la période' + (L.classe === 'bad' ? '' : ' (à confirmer)');
      }
      return t + '. Les cas débutés après le ' + fmtDate(R.T) + ' ne sont pas encore dans ce calcul.';
    }
    $$('#rt-mode button').forEach(function (b) { b.classList.toggle('on', b.dataset.m === mode); b.setAttribute('aria-pressed', b.dataset.m === mode ? 'true' : 'false'); });
    var libPer = f.periode === 'tout' ? 'toute l’épidémie' : 'du ' + fmtDate(f.debut) + ' au ' + fmtDate(f.fin);
    var P = perMode ? Tn.rtPeriode(R, f.debut, f.fin) : null;
    if (perMode) FIL = (f.zone ? 'Zone ' + f.zone : 'Toute la province') + ' ; Rt calculé sur la période filtrée (' + libPer + ').';
    var ok = perMode ? (P && !P.vide) : (!R.vide && !R.court && R.rt);
    var chartPer = null;
    if (!ok) {
      $('#td-lede').textContent = R.vide ? 'Aucun cas dans ' + lieu + ' : pas d’estimation de la transmission.'
        : perMode ? 'La période choisie (' + libPer + ') se termine avant la date d’estimation possible : élargissez la période ou reculez la date de fin.'
        : 'Pas encore assez de recul dans ' + lieu + ' pour estimer Rt (il faut au moins 14 jours de cas avant la date d’estimation).';
      $('#td-sub').textContent = '';
    } else if (perMode) {
      var LP = Tn.lecture(P);
      $('#td-lede').textContent = 'Dans ' + lieu + ', sur la période ' + (f.periode === 'tout' ? 'de toute l’épidémie' : libPer) +
        (P.tronque || P.debut > P.debutDemande ? ' (jours estimables : du ' + fmtDate(P.debut) + ' au ' + fmtDate(P.fin) + ')' : '') + ', Rt est estimé à ' + df2.format(P.moy) +
        ' (IC 95 % : ' + df2.format(P.bas) + ' – ' + df2.format(P.haut) + ') : ' + LP.texte.charAt(0).toLowerCase() + LP.texte.slice(1) + ' sur cette période.' +
        phraseActuelle(R, P) +
        (R.rt && R.proj14 ? ' Projection (selon le Rt quotidien) : ' + nf.format(R.proj14.med) + ' cas attendu' + (R.proj14.med > 1 ? 's' : '') + ' dans les 14 prochains jours (entre ' + nf.format(R.proj14.b95) + ' et ' + nf.format(R.proj14.h95) + ').' : '');
      $('#td-sub').textContent = (P.jours < 7 ? 'Attention : seulement ' + P.jours + ' jour' + (P.jours > 1 ? 's' : '') + ' estimable' + (P.jours > 1 ? 's' : '') + ' dans cette période ; choisissez une période plus longue pour un résultat plus solide. ' : '') + 'Rt unique calculé sur la période du ' + fmtDate(P.debut) + ' au ' + fmtDate(P.fin) + ' (' + nf.format(P.jours) + ' jour' + (P.jours > 1 ? 's' : '') + ', ' + nf.format(P.cas) + ' cas).' +
        (P.tronque ? ' Les jours après le ' + fmtDate(R.T) + ' sont exclus : leurs cas ne sont pas encore tous notifiés (délai de ' + R.delai + ' jours).' : '') +
        (P.debut > P.debutDemande ? ' La période commence au ' + fmtDate(P.debut) + ', lendemain du premier cas.' : '');
      tuileT(ta, 'Rt sur la période', P.fiable ? df2.format(P.moy) : '–', P.fiable ? 'IC 95 % : ' + df2.format(P.bas) + ' – ' + df2.format(P.haut) : nf.format(P.cas) + ' cas : trop peu pour conclure', 'hero',
        'Nombre moyen de personnes infectées par chaque cas, estimé sur une seule fenêtre couvrant toute la période filtrée (méthode de Cori, EpiEstim).', 'Au-dessus de 1 : l’épidémie a progressé sur la période ; en dessous de 1 : elle a reculé.', FIL);
      tuileT(ta, 'Lecture sur la période', LP.texte, '', 'flat txt ' + (LP.classe === 'good' ? 's-ok' : LP.classe === 'bad' ? 's-bad' : 's-warn'), 'En recul si tout l’intervalle est sous 1 ; en progression s’il est entièrement au-dessus de 1 ; incertain sinon. Moyenne de toute la période : ne décrit pas forcément la situation actuelle.', 'Comparez avec une autre période en changeant les dates du filtre.', FIL);
      tuileT(ta, 'Probabilité que Rt > 1', P.fiable ? pf.format(P.pSup1) : '–', '', 'flat', 'Probabilité a posteriori que Rt dépasse 1 sur la période.', 'Au-dessus de 50 % : la progression est plus probable que le recul.', FIL);
      if (R.rt) tuileT(ta, 'Transmission actuelle : Rt quotidien au ' + fmtDate(R.T, true), R.rt.fiable ? df2.format(R.rt.moy) : '–', R.rt.fiable ? 'IC 95 % : ' + df2.format(R.rt.bas) + ' – ' + df2.format(R.rt.haut) + ' · ' + Tn.lecture(R.rt).texte.toLowerCase() : 'trop peu de cas', 'flat txt ' + (Tn.lecture(R.rt).classe === 'good' ? 's-ok' : Tn.lecture(R.rt).classe === 'bad' ? 's-bad' : 's-warn'),
        'Rt des 14 derniers jours estimables (mode « Rt quotidien »), pour comparaison.', 'Un Rt quotidien plus bas que celui de la période indique un ralentissement récent.', FIL);
      chartPer = P;
    } else {
      var rt = R.rt, L = Tn.lecture(rt);
      $('#td-lede').textContent = 'Dans ' + lieu + ', au ' + fmtDate(R.T) + ', Rt est estimé à ' + df2.format(rt.moy) + ' (IC 95 % : ' + df2.format(rt.bas) + ' – ' + df2.format(rt.haut) + ') : ' + L.texte.charAt(0).toLowerCase() + L.texte.slice(1) +
        '. Les cas dont les symptômes ont débuté après le ' + fmtDate(R.T) + ' ne sont pas encore dans ce calcul.' +
        ' Projection : ' + nf.format(R.proj14.med) + ' cas attendu' + (R.proj14.med > 1 ? 's' : '') + ' dans les 14 prochains jours (entre ' + nf.format(R.proj14.b95) + ' et ' + nf.format(R.proj14.h95) + ').';
      $('#td-sub').textContent = 'Rt quotidien : estimé pour chaque jour sur les 14 jours qui le précèdent. Valeur du ' + fmtDate(R.T) + ' : les ' + R.delai + ' derniers jours avant la date de référence sont exclus (cas pas encore tous notifiés). ' + nf.format(rt.cas) + ' cas dans la fenêtre.';
      tuileT(ta, 'Rt (nombre de reproduction effectif)', df2.format(rt.moy), 'IC 95 % : ' + df2.format(rt.bas) + ' – ' + df2.format(rt.haut), 'hero',
        'Nombre moyen de personnes infectées par chaque cas, estimé sur les 14 jours précédant la date d’estimation (méthode de Cori, EpiEstim).', 'Au-dessus de 1 : l’épidémie progresse ; en dessous de 1 : elle recule. Lire avec l’intervalle de crédibilité.', FIL);
      tuileT(ta, 'Lecture', L.texte, '', 'flat txt ' + (L.classe === 'good' ? 's-ok' : L.classe === 'bad' ? 's-bad' : 's-warn'), 'En recul si tout l’intervalle est sous 1 ; en progression s’il est entièrement au-dessus de 1 ; incertain sinon.', 'Une tendance incertaine invite à maintenir toutes les mesures.', FIL);
      tuileT(ta, 'Probabilité que Rt > 1', pf.format(rt.pSup1), '', 'flat', 'Probabilité a posteriori que Rt dépasse 1.', 'Au-dessus de 50 % : la progression est plus probable que le recul.', FIL);
    }
    // Courbe de Rt (toujours quotidienne) ; en mode période, la période et son Rt sont superposés
    if (R.serie && R.serie.length) {
      var d0c = Math.max(R.serie[0].jour, R.T - 120);
      if (chartPer) d0c = Math.max(R.serie[0].jour, Math.min(d0c, chartPer.debut - 7));
      rtChart($('#ch-rt'), R.serie, d0c, chartPer);
    } else $('#ch-rt').replaceChildren();
    // Tableau « Rt jour par jour »
    var tbj = $('#tb-rt-jours'), jours = (R.serie || []).slice(-28).reverse();
    $('#rt-jours').hidden = !jours.length;
    tbj.replaceChildren.apply(tbj, jours.map(function (e) {
      var tr = document.createElement('tr'), Lj = Tn.lecture(e);
      tr.appendChild(td(fmtDate(e.jour), 'first')); tr.appendChild(td(nf.format(e.cas), 'n'));
      tr.appendChild(td(e.fiable ? df2.format(e.moy) : '–', 'n'));
      tr.appendChild(td(e.fiable ? df2.format(e.bas) + ' – ' + df2.format(e.haut) : '–', 'n'));
      tr.appendChild(td(e.fiable ? pf.format(e.pSup1) : '–', 'n'));
      var c = document.createElement('td'), sp = document.createElement('span'); sp.className = 'lect ' + (e.fiable ? Lj.classe : ''); sp.textContent = e.fiable ? Lj.texte : 'Trop peu de cas';
      c.appendChild(sp); tr.appendChild(c); return tr;
    }));
    // Projection (fondée sur le Rt quotidien le plus récent)
    if (!R.vide && !R.court && R.rt && R.proj14) {
      $('#td-proj-sub').textContent = 'Cas (confirmés + probables) attendus après le ' + fmtDate(f.ref) + ', si Rt reste celui du ' + fmtDate(R.T) + ' (Rt quotidien).';
      var P14 = R.proj14, P28 = R.proj28;
      tuileT(tp, 'Cas attendus – 14 prochains jours', nf.format(P14.med), 'IC 95 % : ' + nf.format(P14.b95) + ' – ' + nf.format(P14.h95), 'flat k-prob', 'Médiane de 1 000 simulations (processus de branchement, Rt tiré dans sa loi a posteriori).', 'Ordre de grandeur pour préparer les capacités (CTE, équipes, vaccins), pas une prévision exacte.', FIL);
      tuileT(tp, 'Cas attendus – 28 prochains jours', nf.format(P28.med), 'IC 95 % : ' + nf.format(P28.b95) + ' – ' + nf.format(P28.h95), 'flat k-prob', 'Médiane de 1 000 simulations.', 'L’incertitude grandit avec l’horizon : au-delà de 3 à 4 semaines, la projection n’est plus fiable.', FIL);
      tuileT(tp, 'Probabilité d’aucun cas en 28 jours', pf.format(P28.p0), '', 'flat', 'Part des simulations sans aucun nouveau cas dans les 28 prochains jours.', 'Indice de la possibilité d’une fin prochaine de la transmission.', FIL);
      projChart($('#ch-proj'), R.semaines);
    } else { $('#ch-proj').replaceChildren(); $('#td-proj-sub').textContent = R.vide ? '' : 'Pas encore assez de recul pour une projection.'; }
    // Rt par zone (même mode que ci-dessus)
    var zones = MVE.zonesOf ? MVE.zonesOf(rows) : null;
    if (!zones) { var zz = {}; rows.forEach(function (r) { if (r.zone) zz[r.zone] = 1; }); zones = Object.keys(zz).sort(); }
    $('#th-rt-cas').textContent = perMode ? 'Cas (période)' : 'Cas 14 j';
    $('#rt-zones-sub').textContent = perMode
      ? 'Toutes les zones, sur la même période (' + libPer + '). Chaque zone est estimée avec ses seuls cas (les cas importés d’une autre zone sont comptés comme locaux). Touchez une zone pour la filtrer.'
      : 'Toutes les zones, à la même date d’estimation. Chaque zone est estimée avec ses seuls cas (les cas importés d’une autre zone sont comptés comme locaux). Touchez une zone pour la filtrer.';
    var tb = $('#tb-rt'), lignes = zones.map(function (z) {
      var Z = Tn.analyser(rows.filter(function (r) { return r.zone === z; }), f.ref, { sansProjection: true });
      var E = perMode ? Tn.rtPeriode(Z, f.debut, f.fin) : (Z.rt || null);
      if (E && E.vide) E = null;
      return { z: z, R: Z, rt: E, cas14: E ? E.cas : 0 };
    }).sort(function (a, b) { return (b.rt && b.rt.fiable ? b.rt.moy : -1) - (a.rt && a.rt.fiable ? a.rt.moy : -1) || b.cas14 - a.cas14; });
    tb.replaceChildren.apply(tb, lignes.map(function (o) {
      var tr = document.createElement('tr'), L = Tn.lecture(o.rt);
      tr.appendChild(td(o.z, 'first')); tr.appendChild(td(nf.format(o.cas14), 'n'));
      var okz = o.rt && o.rt.fiable;
      tr.appendChild(td(okz ? df2.format(o.rt.moy) : '–', 'n'));
      tr.appendChild(td(okz ? df2.format(o.rt.bas) + ' – ' + df2.format(o.rt.haut) : '–', 'n'));
      tr.appendChild(td(okz ? pf.format(o.rt.pSup1) : '–', 'n'));
      var c = document.createElement('td'), sp = document.createElement('span'); sp.className = 'lect ' + (okz ? L.classe : ''); sp.textContent = o.rt ? (okz ? L.texte : 'Trop peu de cas') : (o.R.vide ? 'Aucun cas' : 'Recul insuffisant');
      c.appendChild(sp); tr.appendChild(c);
      tr.style.cursor = 'pointer'; tr.addEventListener('click', function () { filtrerZone(o.z); });
      return tr;
    }));
  }
  function choisirRtMode(m) { lsSet('mve-rt-mode', m); renderTendance(); }
  function rtMode() { var m = lsGet('mve-rt-mode'); return m === 'periode' ? 'periode' : 'jour'; }

  function renderZones() {
    if (state.tab !== 'zones') return;
    var r = state.result, f = state.filters;
    $('#lieu-title').textContent = f.zone ? 'Cas et décès par aire de santé – ' + f.zone : 'Cas et décès par zone de santé';
    hbars($('#ch-lieu'), r.parLieu);
    var lc = state.data.lieuCas, nd = state.data.rows.filter(function (x) { return x.b; }).length;
    $('#note-lieu').textContent = lc && lc.erreur ? 'Lieu d’enregistrement des patients non lu à cette publication : les cas confirmés sont comptés à leur lieu de notification, et un cas transféré peut revenir dans sa zone de départ jusqu’à la prochaine publication.'
      : lc ? 'Cas confirmés : comptés au lieu d’enregistrement du patient dans DHIS2, comme l’indicateur « Cas confirmés** ». Alertes, échantillons et décès confirmés (tuile DHIS2) : au lieu de notification.' + (nd ? ' ' + nf.format(nd) + ' cas (toutes dates) ' + (nd > 1 ? 'ont' : 'a') + ' un lieu d’enregistrement différent de celui de l’alerte.' : '') : '';
    $('#note-lieu').hidden = !lc;
    var tb = $('#tb-zones');
    var trs = r.zones.map(function (z) {
      var tr = document.createElement('tr'); if (z.cas7 > 0) tr.className = 'active';
      var first = td('', 'first'); var sw = document.createElement('span'); sw.className = 'sw cls' + MVE.classeConf(z.conf);
      first.append(sw, z.zone); tr.appendChild(first);
      [z.cas, z.conf, z.dec].forEach(function (v) { tr.appendChild(td(nf.format(v), 'n')); });
      tr.appendChild(td(pf.format(z.letalite), 'n'));
      [z.cas7, z.casJour, z.alertes7, z.attente].forEach(function (v) { tr.appendChild(td(nf.format(v), 'n')); });
      tr.appendChild(td(fmtDate(z.dernierConf)));
      tr.appendChild(pillTd(z.joursDepuis));
      tr.style.cursor = 'pointer';
      tr.addEventListener('click', function () { filtrerZone(z.zone); });
      return tr;
    });
    var t = r.totalZones, tot = document.createElement('tr'); tot.className = 'total';
    tot.appendChild(td('Total', 'first'));
    [t.cas, t.conf, t.dec].forEach(function (v) { tot.appendChild(td(nf.format(v), 'n')); });
    tot.appendChild(td(pf.format(t.letalite), 'n'));
    [t.cas7, t.casJour, t.alertes7, t.attente].forEach(function (v) { tot.appendChild(td(nf.format(v), 'n')); });
    tot.appendChild(td('')); tot.appendChild(td(''));
    trs.push(tot);
    tb.replaceChildren.apply(tb, trs);
    // Classes de cas confirmés
    var labels = ['0 cas', '1 – 10', '11 – 50', '51 – 100', '> 100'];
    var host = $('#classes');
    host.replaceChildren.apply(host, r.zones.slice().sort(function (a, b) { return b.conf - a.conf; }).map(function (z) {
      var d = document.createElement('div'); var sw = document.createElement('span'); sw.className = 'sw cls' + MVE.classeConf(z.conf);
      d.append(sw, z.zone + ' · ' + nf.format(z.conf)); return d;
    }).concat(labels.map(function (l, i) {
      var d = document.createElement('div'); d.style.color = 'var(--muted)';
      var n = r.zones.filter(function (z) { return MVE.classeConf(z.conf) === i; }).length;
      var sw = document.createElement('span'); sw.className = 'sw cls' + i; d.append(sw, l + ' : ' + n + ' ZS'); return d;
    })));
  }

  function renderProfessions() {
    if (state.tab !== 'professions') return;
    var r = state.result, tb = $('#tb-prof');
    var trs = r.professions.map(function (p) {
      var tr = document.createElement('tr');
      tr.appendChild(td(p.profession, 'first'));
      [p.alertes, p.cas, p.conf, p.dec].forEach(function (v) { tr.appendChild(td(nf.format(v), 'n')); });
      tr.appendChild(td(pf.format(p.letalite), 'n')); tr.appendChild(td(pf.format(p.pCas), 'n'));
      tr.appendChild(td(nf.format(p.cas7), 'n')); tr.appendChild(td(nf.format(p.alertes7), 'n'));
      tr.appendChild(td(fmtDate(p.dernierConf))); tr.appendChild(pillTd(p.joursDepuis));
      return tr;
    });
    var sumK = function (k) { return r.professions.reduce(function (t, p) { return t + p[k]; }, 0); };
    var tot = document.createElement('tr'); tot.className = 'total'; tot.appendChild(td('Total', 'first'));
    ['alertes', 'cas', 'conf', 'dec'].forEach(function (k) { tot.appendChild(td(nf.format(sumK(k)), 'n')); });
    tot.appendChild(td(pf.format(sumK('cas') ? sumK('dec') / sumK('cas') : 0), 'n')); tot.appendChild(td(pf.format(sumK('cas') ? 1 : 0), 'n'));
    tot.appendChild(td(nf.format(sumK('cas7')), 'n')); tot.appendChild(td(nf.format(sumK('alertes7')), 'n'));
    tot.appendChild(td('')); tot.appendChild(td(''));
    trs.push(tot);
    tb.replaceChildren.apply(tb, trs);
  }

  /* ---------- Onglet Centrale d'alertes (centrale.js) ---------- */
  var ONGLETS = ['synthese', 'centrale', 'courbes', 'carte', 'tendance', 'zones', 'professions', 'crec', 'fiches'];
  var caTout = false;
  function caOpt(k, def, permis) { var v = +lsGet('mve-ca-' + k); return permis.indexOf(v) >= 0 ? v : def; }
  function caChoix(host, k, v) {
    $$(host + ' button').forEach(function (b) { b.classList.toggle('on', +b.dataset.v === v); });
  }
  function renderCentrale() {
    var d = state.data, f = state.filters;
    if (!d || !window.MVECentrale) return;
    var C = window.MVECentrale;
    // Nouvelles alertes depuis la publication précédente vue sur cet appareil
    var vu = lsGet('mve-ca-vu') || {};
    var cleP = d.publie || d.chargeLe;
    var fen = caOpt('fen', 7, [2, 7, 14, 28, 42]), sil = caOpt('sil', 3, [2, 3, 7]);
    var aires = [];
    if (f.zone && state.carte) aires = (state.carte.aires || []).concat(state.carte.sansContour || [])
      .filter(function (a) { return MVE.norm(a.z) === MVE.norm(f.zone); }).map(function (a) { return a.n; });
    var R = C.calculer(d, {
      zone: f.zone, aire: f.aire, aires: aires, lieux: f.zone ? MVE.airesOf(alertesDe(d.rows), f.zone) : MVE.zonesOf(d.rows),
      historique: alertesDe(d.rows), fenetre: fen, silence: sil, avant: vu.p === cleP ? vu.avant : vu.max
    });
    if (vu.p !== cleP) {
      if (vu.p && R.nouvelles > 0) toast(nf.format(R.nouvelles) + ' nouvelle' + (R.nouvelles > 1 ? 's alertes reçues' : ' alerte reçue') + ' depuis la dernière mise à jour.', 6000);
      lsSet('mve-ca-vu', { p: cleP, avant: vu.p ? vu.max : null, max: R.maxRecu });
    }
    var badge = $('#ca-badge'), aTraiter = R.fen.filter(function (a) { return a.e === 'invest' || a.e === 'prel' || (a.deces && a.pr == null && a.an == null); }).length;
    badge.hidden = !aTraiter; badge.textContent = aTraiter > 99 ? '99+' : aTraiter;
    if (state.tab !== 'centrale') return;
    caChoix('#ca-fen', 'fen', fen); caChoix('#ca-sil', 'sil', sil);
    var S = R.source, lieuMot = R.parAire ? 'Aire de santé' : 'Zone de santé';
    var fenTxt = fen === 2 ? '48 dernières heures' : fen + ' derniers jours';
    // Source et fraîcheur
    var ageMin = S.extrait != null ? Math.round((C.maintenant() - S.extrait) * 1440) : null;
    var src = $('#ca-src');
    src.textContent = (S.tempsReel ? 'Alertes lues en temps réel dans DHIS2' : 'Liste Suivi (API d’analyse de DHIS2 : les alertes les plus récentes peuvent manquer, heures de réception inconnues)') +
      (S.extrait != null ? ' · le ' + C.fmt(S.extrait, true) + (ageMin != null ? ' (il y a ' + (ageMin < 60 ? ageMin + ' min' : Math.floor(ageMin / 60) + ' h ' + pad(ageMin % 60)) + ')' : '') : '') +
      (S.tempsReel && S.jours ? ' · ' + S.jours + ' derniers jours' : '');
    src.classList.toggle('stale', ageMin != null && ageMin > 90);
    // Phrase de synthèse
    var de = function (n) { return /^[aeiouyéèêâîôûh]/i.test(n) ? 'd’' + n : 'de ' + n; };
    var lieu = f.aire ? 'l’aire ' + de(f.aire) : f.zone ? 'la zone ' + de(f.zone) : 'le Haut-Uélé';
    var pl = function (n, s, p) { return nf.format(n) + ' ' + (n > 1 ? p : s); };
    var parts = ['Dans ', lieu, ', ', fenTxt, ' : ', ['b', pl(R.fen.length, 'alerte reçue', 'alertes reçues')], ', dont ', ['b', nf.format(R.h24)], ' en 24 h. ',
      'À traiter : ', ['b', nf.format(R.invest.length)], ' à investiguer, ', ['b', nf.format(R.prel.length)], ' à prélever, ',
      ['b', pl(R.deces.length, 'décès communautaire non prélevé', 'décès communautaires non prélevés')], '. '];
    if (R.parAire) parts.push(['b', pl(R.silencieux.length, 'aire silencieuse', 'aires silencieuses')], ' depuis ' + sil + ' jours ou plus.');
    var lede = $('#ca-lede');
    lede.replaceChildren.apply(lede, parts.map(function (p) {
      if (typeof p === 'string') return document.createTextNode(p);
      var e = document.createElement(p[0]); e.textContent = p[1]; return e;
    }));
    // Tuiles
    var TU = [
      ['Reçues en 24 h', R.h24, R.nouvelles ? nf.format(R.nouvelles) + ' nouvelle(s)' : '', '', 'ca-fil'],
      ['À investiguer', R.invest.length, 'cible ' + C.CIBLES.invest + ' h', R.invest.length ? 'bad' : 'ok', 'ca-l-invest'],
      ['Validées à prélever', R.prel.length, 'cible ' + C.CIBLES.prel + ' h', R.prel.length ? 'bad' : 'ok', 'ca-l-prel'],
      ['Résultat attendu', R.res.length, 'cible ' + C.CIBLES.res + ' h', R.res.length ? 'warn' : 'ok', 'ca-l-res'],
      ['Décès communautaires non prélevés', R.deces.length, 'cible ' + C.CIBLES.deces + ' h', R.deces.length ? 'bad' : 'ok', 'ca-l-deces'],
      [R.parAire ? 'Aires silencieuses' : 'Zones silencieuses', R.silencieux.length, '≥ ' + sil + ' j sans alerte', R.silencieux.length ? 'warn' : 'ok', 'ca-silencieux']
    ];
    var th = $('#ca-tiles');
    th.replaceChildren.apply(th, TU.map(function (t) {
      var b = document.createElement('button'); b.className = 'tile' + (t[3] ? ' s-' + t[3] : '');
      var l = document.createElement('span'); l.className = 'lab'; l.textContent = t[0];
      var v = document.createElement('span'); v.className = 'val'; v.textContent = nf.format(t[1]);
      var n = document.createElement('span'); n.className = 'note'; n.textContent = t[2];
      b.append(l, v, n);
      b.addEventListener('click', function () { var e = document.getElementById(t[4]); if (e) e.scrollIntoView({ behavior: 'smooth', block: 'center' }); });
      return b;
    }));
    var pill = function (txt, cls) { var s = document.createElement('span'); s.className = 'pill ' + (cls || ''); s.textContent = txt; return s; };
    var tdN = function (node, cls) { var e = document.createElement('td'); if (cls) e.className = cls; e.appendChild(node); return e; };
    var nomLieu = function (a) { return R.parAire ? (a.a || '–') : (a.z || '–') + (a.a ? ' · ' + a.a : ''); };
    var depuis = function (a, cible) {
      var t = C.duree(a.h, a.heure);
      if (!cible) return document.createTextNode(t);
      return pill(t, a.h >= cible ? 'bad' : 'warn');
    };
    var cibleEtape = { invest: C.CIBLES.invest, prel: C.CIBLES.prel };
    // Fil des alertes reçues
    $('#ca-th-lieu').textContent = lieuMot;
    $('#ca-fil-sub').textContent = (S.tempsReel ? 'Par heure de réception sur le serveur DHIS2' : 'Par date de notification') +
      ', les plus récentes en premier. Fond jaune : reçue depuis la mise à jour précédente. « Depuis » : temps écoulé, pour les alertes encore à investiguer ou à prélever.';
    var max = caTout ? R.fen.length : 30;
    var fil = $('#ca-fil');
    var lignes = R.fen.slice(0, max).map(function (a) {
      var tr = document.createElement('tr'); if (a.nouv) tr.className = 'ca-new';
      var c0 = td(C.fmt(a.t, a.heure), 'first');
      if (a.nouv) { var g = document.createElement('span'); g.className = 'ca-new-tag'; g.textContent = 'nouv.'; c0.appendChild(g); }
      tr.appendChild(c0); tr.appendChild(td(nomLieu(a))); tr.appendChild(td(a.id || '–')); tr.appendChild(td(a.nat || '–'));
      var E = C.ETAPES[a.e]; tr.appendChild(tdN(pill(E[0], E[1])));
      tr.appendChild(cibleEtape[a.e] ? tdN(depuis(a, cibleEtape[a.e]), 'n') : td('', 'n'));
      return tr;
    });
    if (!lignes.length) { var tr0 = document.createElement('tr'); var c = td('Aucune alerte reçue sur cette période.'); c.colSpan = 6; tr0.appendChild(c); lignes = [tr0]; }
    fil.replaceChildren.apply(fil, lignes);
    var plus = $('#ca-plus'); plus.hidden = R.fen.length <= 30;
    plus.textContent = caTout ? 'Afficher seulement les 30 plus récentes' : 'Afficher les ' + nf.format(R.fen.length) + ' alertes';
    // Tableau par lieu
    $('#ca-lieux-t').textContent = R.parAire ? 'Alertes par aire de santé' : 'Alertes par zone de santé';
    $('#ca-th-lieu2').textContent = R.parAire ? 'Aire' : 'Zone'; $('#ca-th-fen').textContent = fen === 2 ? '48 h' : fen + ' j';
    var silK = {}; R.silencieux.forEach(function (l) { silK[MVE.norm(l.lieu)] = 1; });
    var tb = $('#ca-lieux');
    tb.replaceChildren.apply(tb, R.lieux.map(function (l) {
      var tr = document.createElement('tr'); if (silK[MVE.norm(l.lieu)]) tr.className = 'active';
      tr.appendChild(td(l.lieu, 'first'));
      [l.h24, l.j7, l.fen].forEach(function (v) { tr.appendChild(td(nf.format(v), 'n')); });
      [l.invest, l.prel, l.res, l.deces].forEach(function (v, i) {
        tr.appendChild(v ? tdN(pill(nf.format(v), i === 2 ? 'warn' : 'bad'), 'n') : td('0', 'n'));
      });
      tr.appendChild(td(l.derniere == null ? 'aucune' : C.fmt(l.derniere, S.tempsReel && l.derniere % 1 !== 0)));
      tr.appendChild(l.sans == null ? td('–', 'n') : tdN(pill(nf.format(l.sans), l.sans >= sil ? 'bad' : 'ok'), 'n'));
      tr.style.cursor = 'pointer';
      tr.addEventListener('click', function () {
        if (R.parAire) { var sv = lsGet('mve-filtres') || {}; sv.aire = sv.aire === l.lieu ? '' : l.lieu; lsSet('mve-filtres', sv); state.filters = resolveFilters(); render(); toast(sv.aire ? 'Filtre : aire de ' + l.lieu + '.' : 'Filtre : toute la zone.'); }
        else filtrerZone(l.lieu);
      });
      return tr;
    }));
    // Aires silencieuses
    $('#ca-sil-sub').textContent = (R.parAire ? 'Aires' : 'Zones') + ' sans aucune alerte depuis ' + sil + ' jours ou plus (historique complet). À appeler pour vérifier que la surveillance fonctionne.' +
      (!f.zone ? ' Choisissez une zone (ex. Watsa) dans les filtres pour voir ses aires.' : '');
    var hs = $('#ca-silencieux');
    hs.replaceChildren.apply(hs, R.silencieux.length ? R.silencieux.map(function (l) {
      var b = document.createElement('button'); if (l.sans != null && l.sans < 2 * sil) b.className = 'warn';
      b.textContent = l.lieu + ' · ' + (l.sans == null ? 'aucune alerte' : l.sans + ' j');
      return b;
    }) : [Object.assign(document.createElement('span'), { className: 'vide', textContent: 'Aucune : toutes ont envoyé au moins une alerte depuis ' + sil + ' jours.' })]);
    // Listes d'alertes à traiter
    var LS = [
      ['ca-l-invest', 'En attente d’investigation', 'Conclusion vide (ni validée ni invalidée). Délai depuis la réception ; cible ' + C.CIBLES.invest + ' h. Les plus anciennes en premier.', R.invest, function (a) { return depuis(a, C.CIBLES.invest); }],
      ['ca-l-prel', 'Validées en attente de prélèvement', 'Alerte validée sans date de prélèvement. Délai depuis la réception ; cible ' + C.CIBLES.prel + ' h.', R.prel, function (a) { return depuis(a, C.CIBLES.prel); }],
      ['ca-l-res', 'Prélevées, résultat attendu', 'Date de prélèvement sans date d’analyse au laboratoire. Délai depuis le prélèvement (en jours) ; cible ' + C.CIBLES.res + ' h.', R.res, function (a) { return pill(C.duree(a.hPr, false), a.hPr >= C.CIBLES.res ? 'bad' : 'warn'); }],
      ['ca-l-deces', 'Décès communautaires non prélevés', 'Alertes de nature « Décès » sans prélèvement, quelle que soit la conclusion. Délai depuis la réception ; cible ' + C.CIBLES.deces + ' h.', R.deces, function (a) { return depuis(a, C.CIBLES.deces); }]
    ];
    var hl = $('#ca-listes');
    hl.replaceChildren.apply(hl, LS.map(function (L) {
      var w = document.createElement('div'); w.id = L[0];
      var h = document.createElement('h2'); h.textContent = L[1] + ' (' + nf.format(L[3].length) + ')';
      var p = document.createElement('p'); p.className = 'sub'; p.textContent = L[2];
      w.append(h, p);
      if (!L[3].length) { var ok = document.createElement('p'); ok.className = 'chart-note'; ok.textContent = 'Aucune alerte dans cette situation sur la période.'; w.appendChild(ok); return w; }
      var tw = document.createElement('div'); tw.className = 'tablewrap';
      var tbl = document.createElement('table'), thd = document.createElement('thead'), hr = document.createElement('tr');
      ['Délai', lieuMot, 'ID alerte', 'Nature', 'Conclusion', 'Reçue', 'Prélevée'].forEach(function (t, i) {
        var x = document.createElement('th'); x.textContent = t; if (i === 0) x.className = 'first'; hr.appendChild(x);
      });
      thd.appendChild(hr); tbl.appendChild(thd);
      var bd = document.createElement('tbody');
      L[3].forEach(function (a) {
        var tr = document.createElement('tr');
        tr.appendChild(tdN(L[4](a), 'first')); tr.appendChild(td(nomLieu(a))); tr.appendChild(td(a.id || '–'));
        tr.appendChild(td(a.nat || '–')); tr.appendChild(td(a.co || 'non renseignée')); tr.appendChild(td(C.fmt(a.t, a.heure)));
        tr.appendChild(td(a.pr == null ? '–' : fmtDate(a.pr)));
        bd.appendChild(tr);
      });
      tbl.appendChild(bd); tw.appendChild(tbl); w.appendChild(tw);
      dl(function (T) { w.appendChild(T.bouton('dl-' + L[0], 'Télécharger cette liste en Excel (' + nf.format(L[3].length) + ')', function () { T.exporter(specAl(L[1], L[3])); })); });
      return w;
    }));
  }
  $('#ca-fen').addEventListener('click', function (e) { var v = e.target.dataset && e.target.dataset.v; if (!v) return; lsSet('mve-ca-fen', +v); caTout = false; renderCentrale(); });
  $('#ca-sil').addEventListener('click', function (e) { var v = e.target.dataset && e.target.dataset.v; if (!v) return; lsSet('mve-ca-sil', +v); renderCentrale(); });
  $('#ca-plus').addEventListener('click', function () { caTout = !caTout; renderCentrale(); });
  // Application ouverte à l'écran (tous les onglets) : nouvelle lecture des données toutes les 5 minutes ;
  // reportée tant que les filtres, une autre fenêtre ou l'onglet « Fiches » sont ouverts, pour ne pas gêner la saisie
  setInterval(function () {
    if (document.visibilityState !== 'visible') return;
    if (Date.now() - (lsGet('mve-sync-last') || 0) >= 5 * 60000 && $('#sheet-bg').hidden && state.tab !== 'fiches') syncNow(false);
    else if (state.tab === 'centrale') renderCentrale();
  }, 60000);

  /* ---------- Onglet CREC : rapports des relais communautaires (crec.js) ---------- */
  var crTout = { verif: false };
  var PC = 'Zone + aire + période (date du rapport)';
  var RC = 'Zone + aire + date de référence (ignore la période)';
  var CR_TILES = {
    act: [
      ['rapports', 'Rapports reçus', 'n', 'Nombre de rapports « MVE - CREC - Rapportage Relais communautaires » dont la date est dans la période. Un rapport = une aire de santé, une date, un axe/village.', 'Volume d’activité rapporté par les relais. À lire avec le nombre d’aires rapportantes : beaucoup de rapports venant de peu d’aires ne couvrent pas la zone.', PC, 'hero'],
      ['nAires', 'Aires rapportantes', 'n', 'Aires de santé ayant envoyé au moins un rapport CREC sur la période, rapportées au nombre d’aires de la zone (fond de carte DHIS2).', 'Couverture géographique de la communication communautaire. Une aire sans rapport n’a peut-être pas de relais actifs : à vérifier avec la commission CREC.', PC],
      ['rapports7', 'Rapports (7 j)', 'n', 'Rapports datés de la date de référence − 6 jours à la date de référence.', 'Activité récente des relais. Une chute brutale peut signaler un arrêt des activités (motivation, intrants, sécurité) ou un retard de saisie.', RC],
      ['joursSans', 'Jours depuis le dernier rapport', 'j', 'Date de référence − date du rapport CREC le plus récent.', '0 à 2 j : rapportage à jour ; 3 à 6 j : retard ; 7 j ou plus : rapportage interrompu.', RC],
      ['delaiMedian', 'Délai médian de saisie', 'j', 'Médiane de (date d’enregistrement dans DHIS2 − date du rapport).', 'Rapidité de remontée des rapports. Un délai long rend les derniers jours incomplets : ne pas lire une baisse récente comme une baisse d’activité.', PC]
    ],
    sens: [
      ['touches', 'Personnes touchées', 'n', 'Personnes sensibilisées en visite à domicile (femmes + hommes) + participants aux causeries éducatives (femmes + hommes) + personnes touchées par la sensibilisation de masse.', 'Effort total de sensibilisation. Une même personne peut être comptée plusieurs fois (VAD, causerie, séance de masse).', PC, 'hero'],
      ['men', 'Ménages visités', 'n', 'Somme du « Nbre des ménages visités ».', 'Couverture des visites à domicile (VAD).', PC],
      ['vad', 'Sensibilisés en VAD', 'n', 'Personnes sensibilisées lors des visites à domicile : femmes + hommes.', 'À rapporter aux ménages visités (personnes par ménage) pour repérer les saisies aberrantes.', PC],
      ['cauN', 'Causeries éducatives', 'n', 'Nombre de causeries éducatives / dialogues communautaires.', 'Activités de dialogue en petit groupe, plus efficaces que la sensibilisation de masse pour lever les réticences.', PC],
      ['masN', 'Séances de masse', 'n', 'Nombre de séances de sensibilisation de masse.', 'Activités à large audience (marchés, églises, écoles…).', PC],
      ['pFemmes', '% femmes (VAD + causeries)', 'p', '(VAD femmes + causeries femmes) ÷ (VAD + causeries, femmes et hommes). La sensibilisation de masse n’est pas ventilée par sexe.', 'Équilibre de la sensibilisation entre femmes et hommes.', PC]
    ],
    ret: [
      ['al', 'Alertes communautaires remontées', 'n', 'Somme de « Alerte communautaire - Nombre ». Indicateur de programme DHIS2 « Alertes communautaires remontées » (BKbheXmz70h).', 'Contribution des relais à la surveillance. À rapprocher des alertes notifiées dans le programme de surveillance (note) : un grand écart peut signaler des alertes communautaires non transmises ou non saisies.', PC, 'hero'],
      ['fb', 'Feedbacks communautaires', 'n', 'Somme de « Feedback communautaire - Nombre » (questions, rumeurs, plaintes, suggestions remontées par la communauté).', 'Écoute de la communauté : les feedbacks doivent être analysés et recevoir une réponse.', PC],
      ['pFb', 'Feedbacks résolus en 48 h', 'p', '« Feedback - Résolus dans 48H » ÷ « Feedback communautaire - Nombre ». Numérateur : indicateur DHIS2 « Feedback résolus dans les 48h » (m8GDmQTfG6j).', 'Réactivité de la riposte face aux préoccupations de la communauté. Vert ≥ 90 %, orange ≥ 80 %.', PC],
      ['inc', 'Incidents communautaires', 'n', 'Somme de « Incident communautaire - Nombre » (réticences, refus, menaces, agressions contre les équipes…).', 'Signal d’alerte sur l’acceptation de la riposte : chaque incident doit être géré rapidement avec les leaders communautaires.', PC],
      ['pInc', 'Incidents résolus en 48 h', 'p', '« Incident - Résolus dans 48H » ÷ « Incident communautaire - Nombre ». Numérateur : indicateur DHIS2 « Incidents communautaires résolus dans les 48h » (UH9zoH3b40D).', 'Capacité à désamorcer les incidents. Vert ≥ 90 %, orange ≥ 80 %.', PC]
    ],
    q: [
      ['pSansAnomalie', 'Rapports sans anomalie', 'p', 'Rapports de la période sans aucun des contrôles listés plus bas (doublon, champs vides, jour incohérent, résolus > reçus, valeurs invraisemblables). Le retard de saisie n’en fait pas partie.', 'Fiabilité des chiffres CREC. Vert ≥ 90 %, orange ≥ 80 %. Corriger les rapports signalés dans DHIS2 Capture.', PC],
      ['aVerifier', 'Rapports à vérifier', 'n', 'Rapports de la période présentant au moins une anomalie.', 'Liste détaillée en bas de l’onglet, avec un lien vers le rapport dans DHIS2 Capture.', PC],
      ['doublons', 'Doublons possibles', 'n', 'Rapports ayant la même aire, la même date et le même axe/village qu’un autre rapport (nombres identiques ou non).', 'Un doublon gonfle tous les totaux. Nombres identiques : supprimer le rapport en trop dans DHIS2 Capture. Nombres différents : vérifier s’il s’agit de deux relais ou d’une correction ressaisie.', PC]
    ]
  };
  function crSeuil(p) { return p == null ? '' : p >= 0.9 ? 'ok' : p >= 0.8 ? 'warn' : 'bad'; }
  function renderCrec() {
    if (state.tab !== 'crec' || !state.data || !window.MVECrec) return;
    var d = state.data, f = state.filters, C = window.MVECrec, crec = d.crec;
    var vide = $('#cr-vide'), corps = $('#cr-corps');
    if (!crec || !crec.lignes) {
      vide.hidden = false; corps.hidden = true; $('#cr-lede').hidden = true; $('#cr-src').textContent = '';
      return;
    }
    vide.hidden = true; corps.hidden = false; $('#cr-lede').hidden = false;
    // Aires attendues par zone (fond de carte DHIS2 : aires avec contour)
    var apz = {};
    if (state.carte) (state.carte.aires || []).forEach(function (a) { var z = MVE.norm(a.z); (apz[z] = apz[z] || []).push(a.n); });
    var R = C.calculer(crec, {
      zone: f.zone, aire: f.aire, debut: f.debut, fin: f.fin, ref: f.ref, maintenant: today() + 1,
      zones: MVE.zonesOf(d.rows), airesParZone: apz, alertes: alertesDe(d.rows)
    });
    dlCr = R; dl(function (T) { T.compter('dl-cr-verif', R.aVerifier.length); });
    var k = R.k, S = R.source;
    k.aVerifier = R.aVerifier.length; k.doublons = (R.controles.doublon || 0) + (R.controles.memeJour || 0);
    // Source
    var src = $('#cr-src');
    var age = S.extrait != null ? (today() - Math.floor(S.extrait)) : null;
    src.textContent = 'Programme DHIS2 « MVE - CREC - Rapportage Relais communautaires », lu en temps réel' +
      (S.extrait != null ? ' le ' + fmtDate(S.extrait) + ' à ' + pad(sToDate(S.extrait).getUTCHours()) + 'h' + pad(sToDate(S.extrait).getUTCMinutes()) : '') +
      ' · ' + nf.format(S.total) + ' rapports depuis le ' + (S.debut ? S.debut.split('-').reverse().join('/') : '–');
    src.classList.toggle('stale', age != null && age > 2);
    // Phrase de synthèse
    var de = function (n) { return /^[aeiouyéèêâîôûh]/i.test(n) ? 'd’' + n : 'de ' + n; };
    var lieu = f.aire ? 'l’aire ' + de(f.aire) : f.zone ? 'la zone ' + de(f.zone) : 'le Haut-Uélé';
    var pl = function (n, s, p) { return nf.format(n) + ' ' + (n > 1 ? p : s); };
    var parts = ['Dans ', lieu, ', ', f.periode === 'tout' ? 'depuis le début' : 'du ' + fmtDate(f.debut) + ' au ' + fmtDate(f.fin), ' : '];
    if (!k.rapports) parts.push(['b', 'aucun rapport CREC'], ' sur la période.');
    else {
      parts.push(['b', pl(k.rapports, 'rapport', 'rapports')], ' de ', ['b', pl(k.nAires, 'aire', 'aires')]);
      if (k.airesTot && !f.aire) parts.push(' sur ' + nf.format(k.airesTot) + ' (' + pf.format(k.pAires) + ')');
      parts.push(', ', ['b', nf.format(k.men)], ' ménages visités et ', ['b', nf.format(k.touches)], ' personnes touchées. ',
        ['b', pl(k.al, 'alerte communautaire remontée', 'alertes communautaires remontées')], ' (', nf.format(k.alertesSurv), ' alertes notifiées dans la surveillance). ');
      if (k.fb) parts.push(['b', pf.format(k.pFb)], ' des feedbacks résolus en 48 h. ');
    }
    if (k.joursSans != null) parts.push('Dernier rapport le ', ['b', fmtDate(k.dernier)], ' (' + (k.joursSans === 0 ? 'jour de référence' : 'il y a ' + pl(k.joursSans, 'jour', 'jours')) + ').');
    var lede = $('#cr-lede');
    lede.replaceChildren.apply(lede, parts.map(function (p) {
      if (typeof p === 'string') return document.createTextNode(p);
      var e = document.createElement(p[0]); e.textContent = p[1]; return e;
    }));
    // Tuiles
    var notes = {
      rapports: nf.format(k.nJours) + ' jours avec au moins un rapport',
      nAires: k.airesTot && !f.aire ? 'sur ' + nf.format(k.airesTot) + ' (' + pf.format(k.pAires) + ')' : '',
      joursSans: k.dernier != null ? 'dernier le ' + fmtDate(k.dernier) : 'aucun rapport',
      delaiMedian: k.pTardifs != null ? pf.format(k.pTardifs) + ' saisis après ' + C.SEUILS.saisieTardive + ' j' : '',
      touches: 'VAD ' + nf.format(k.vad) + ' · causeries ' + nf.format(k.cau) + ' · masse ' + nf.format(k.masP),
      men: k.parMenage != null ? df1.format(k.parMenage) + ' personnes par ménage' : '',
      vad: 'F ' + nf.format(k.vadF) + ' · H ' + nf.format(k.vadH),
      cauN: nf.format(k.cau) + ' participants (F ' + nf.format(k.cauF) + ' · H ' + nf.format(k.cauH) + ')',
      masN: nf.format(k.masP) + ' personnes touchées',
      al: nf.format(k.alertesSurv) + ' alertes notifiées (surveillance)',
      pFb: nf.format(k.fbR) + ' résolus sur ' + nf.format(k.fb),
      pInc: nf.format(k.incR) + ' résolus sur ' + nf.format(k.inc),
      pSansAnomalie: nf.format(k.sansAnomalie) + ' sur ' + nf.format(k.rapports)
    };
    var etat = {
      nAires: f.aire ? '' : crSeuil(k.pAires), pFb: crSeuil(k.pFb), pInc: crSeuil(k.pInc), pSansAnomalie: crSeuil(k.pSansAnomalie),
      joursSans: k.joursSans == null ? 'bad' : k.joursSans >= C.SEUILS.silence ? 'bad' : k.joursSans >= 3 ? 'warn' : 'ok',
      inc: k.inc ? 'warn' : '', doublons: k.doublons ? 'bad' : 'ok', aVerifier: k.aVerifier ? 'warn' : 'ok'
    };
    Object.keys(CR_TILES).forEach(function (grp) {
      var host = $('#cr-tiles-' + grp);
      host.replaceChildren.apply(host, CR_TILES[grp].map(function (t) {
        var b = document.createElement('button');
        b.className = 'tile' + (t[6] ? ' ' + t[6] : '') + (etat[t[0]] && t[6] !== 'hero' ? ' s-' + etat[t[0]] : '');
        var lab = document.createElement('span'); lab.className = 'lab'; lab.textContent = t[1];
        var v = fmtVal(k[t[0]], t[2]);
        var val = document.createElement('span'); val.className = 'val'; val.textContent = v;
        b.append(lab, val);
        if (notes[t[0]]) { var n = document.createElement('span'); n.className = 'note'; n.textContent = notes[t[0]]; b.appendChild(n); }
        b.addEventListener('click', function () {
          if (t[0] === 'aVerifier' || t[0] === 'doublons') { var e = $('#cr-verif-bloc'); if (e) e.scrollIntoView({ behavior: 'smooth', block: 'start' }); return; }
          showDef(t, v + (notes[t[0]] ? ' (' + notes[t[0]] + ')' : ''));
        });
        return b;
      }));
    });
    // Graphiques par semaine
    var xs = function (o) { return fmtDate(o.semaine, true); };
    var ts = function (o) { return 'Semaine du ' + fmtDate(o.semaine) + ' (' + nf.format(o.rapports) + ' rapport' + (o.rapports > 1 ? 's' : '') + ')'; };
    var aucun = function (id) { var h = $(id); h.replaceChildren(); var p = document.createElement('p'); p.className = 'chart-note'; p.textContent = 'Aucun rapport CREC sur la période.'; h.appendChild(p); };
    if (R.semaines.length) {
      columns($('#cr-ch-sens'), {
        data: R.semaines, aria: 'Personnes sensibilisées par semaine',
        bars: [{ key: 'vadF', name: 'VAD – femmes', color: 'var(--women)' }, { key: 'vadH', name: 'VAD – hommes', color: 'var(--men)' },
          { key: 'cauF', name: 'Causeries – femmes', color: '#e7a5bd' }, { key: 'cauH', name: 'Causeries – hommes', color: '#8fb6d4' }],
        xLabel: xs, tipTitle: ts
      });
      columns($('#cr-ch-al'), {
        data: R.semaines, aria: 'Alertes communautaires et alertes notifiées par semaine',
        bars: [{ key: 'al', name: 'Alertes communautaires (CREC)', color: 'var(--prob)' }],
        lines: [{ key: 'alertesSurv', name: 'Alertes notifiées (surveillance)', color: 'var(--ink-2)' }],
        xLabel: xs, tipTitle: ts
      });
      columns($('#cr-ch-rap'), {
        data: R.semaines.map(function (o) { return Object.assign({}, o, { fbNon: Math.max(0, o.fb - o.fbR), fbOk: Math.min(o.fb, o.fbR) }); }),
        aria: 'Feedbacks communautaires par semaine',
        bars: [{ key: 'fbOk', name: 'Feedbacks résolus en 48 h', color: 'var(--ok)' }, { key: 'fbNon', name: 'Feedbacks non résolus en 48 h', color: 'var(--bad)' }],
        lines: [{ key: 'inc', name: 'Incidents', color: 'var(--dec)' }],
        xLabel: xs, tipTitle: ts
      });
      columns($('#cr-ch-act'), {
        data: R.semaines, aria: 'Rapports et aires rapportantes par semaine',
        bars: [{ key: 'rapports', name: 'Rapports', color: 'var(--alert)' }],
        lines: [{ key: 'nAires', name: 'Aires rapportantes', color: 'var(--conf)' }],
        xLabel: xs, tipTitle: ts
      });
    } else ['#cr-ch-sens', '#cr-ch-al', '#cr-ch-rap', '#cr-ch-act'].forEach(aucun);
    // Tableau par lieu
    var pill = function (txt, cls) { var s = document.createElement('span'); s.className = 'pill ' + (cls || ''); s.textContent = txt; return s; };
    var tdN = function (node, cls) { var e = document.createElement('td'); if (cls) e.className = cls; e.appendChild(node); return e; };
    var pctTd = function (p, n) { return p == null ? td(n ? '–' : '', 'n') : tdN(pill(pf.format(p), crSeuil(p)), 'n'); };
    var sansTd = function (j) { return j == null ? tdN(pill('jamais', 'bad'), 'n') : tdN(pill(nf.format(j), j >= C.SEUILS.silence ? 'bad' : j >= 3 ? 'warn' : 'ok'), 'n'); };
    $('#cr-lieux-t').textContent = R.parAire ? 'Rapports par aire de santé' : 'Rapports par zone de santé';
    $('#cr-lieux-sub').textContent = R.parAire
      ? 'Toutes les aires de la zone ' + f.zone + ', même sans rapport. Fond rose : aucun rapport depuis ' + C.SEUILS.silence + ' jours ou plus. Touchez une ligne pour filtrer l’aire.'
      : 'Toutes les zones. Fond rose : aucun rapport depuis ' + C.SEUILS.silence + ' jours ou plus. Touchez une zone pour voir ses aires.';
    var th = $('#cr-lieux-h');
    var cols = R.parAire
      ? ['Aire', 'Rapports', 'Jours avec rapport', 'Dernier rapport', 'Jours sans rapport', 'Ménages', 'Personnes touchées', 'Causeries', 'Alertes CREC', 'Alertes surveillance', 'Feedbacks résolus 48 h', 'Incidents', 'Incidents résolus 48 h']
      : ['Zone', 'Rapports', 'Aires rapportantes', '% aires', 'Dernier rapport', 'Jours sans rapport', 'Ménages', 'Personnes touchées', 'Causeries', 'Alertes CREC', 'Alertes surveillance', 'Feedbacks résolus 48 h', 'Incidents', 'Incidents résolus 48 h'];
    th.replaceChildren.apply(th, cols.map(function (c, i) { var x = document.createElement('th'); x.textContent = c; x.className = i === 0 ? 'first' : (c === 'Dernier rapport' ? '' : 'n'); return x; }));
    var tb = $('#cr-lieux');
    tb.replaceChildren.apply(tb, R.lieux.map(function (l) {
      var tr = document.createElement('tr');
      if (l.sans == null || l.sans >= C.SEUILS.silence) tr.className = 'active';
      if (R.parAire && f.aire && MVE.norm(f.aire) === MVE.norm(l.lieu)) tr.style.fontWeight = '600';
      tr.appendChild(td(l.lieu, 'first'));
      tr.appendChild(td(nf.format(l.rapports), 'n'));
      if (R.parAire) tr.appendChild(td(nf.format(l.nJours), 'n'));
      else { tr.appendChild(td(nf.format(l.nAires) + (l.airesTot ? ' / ' + nf.format(l.airesTot) : ''), 'n')); tr.appendChild(pctTd(l.pAires, l.airesTot)); }
      tr.appendChild(td(l.dernier == null ? 'aucun' : fmtDate(l.dernier)));
      tr.appendChild(sansTd(l.sans));
      [l.men, l.touches, l.cauN, l.al, l.alertesSurv].forEach(function (v) { tr.appendChild(td(nf.format(v), 'n')); });
      tr.appendChild(pctTd(l.pFb, l.fb));
      tr.appendChild(td(nf.format(l.inc), 'n'));
      tr.appendChild(pctTd(l.pInc, l.inc));
      tr.style.cursor = 'pointer';
      tr.addEventListener('click', function () {
        if (R.parAire) { var sv = lsGet('mve-filtres') || {}; sv.aire = MVE.norm(sv.aire) === MVE.norm(l.lieu) ? '' : l.lieu; lsSet('mve-filtres', sv); state.filters = resolveFilters(); render(); toast(sv.aire ? 'Filtre : aire de ' + l.lieu + '.' : 'Filtre : toute la zone.'); }
        else filtrerZone(l.lieu);
      });
      return tr;
    }));
    // Total
    var tot = document.createElement('tr'); tot.className = 'total';
    tot.appendChild(td('Total', 'first')); tot.appendChild(td(nf.format(k.rapports), 'n'));
    if (R.parAire) tot.appendChild(td(nf.format(k.nJours), 'n'));
    else { tot.appendChild(td(nf.format(k.nAires) + (k.airesTot ? ' / ' + nf.format(k.airesTot) : ''), 'n')); tot.appendChild(pctTd(k.pAires, k.airesTot)); }
    tot.appendChild(td(k.dernier == null ? '–' : fmtDate(k.dernier))); tot.appendChild(td('', 'n'));
    [k.men, k.touches, k.cauN, k.al, k.alertesSurv].forEach(function (v) { tot.appendChild(td(nf.format(v), 'n')); });
    tot.appendChild(pctTd(k.pFb, k.fb)); tot.appendChild(td(nf.format(k.inc), 'n')); tot.appendChild(pctTd(k.pInc, k.inc));
    tb.appendChild(tot);
    // Aires silencieuses
    $('#cr-sil-t').textContent = R.parAire ? 'Aires sans rapport récent' : 'Zones sans aucun rapport CREC';
    $('#cr-sil-sub').textContent = R.parAire
      ? 'Aires de la zone ' + f.zone + ' sans rapport CREC depuis ' + C.SEUILS.silence + ' jours ou plus, ou jamais (historique complet, jusqu’à la date de référence). À vérifier avec le point focal CREC : relais actifs, saisie dans DHIS2.'
      : 'Zones sans aucun rapport CREC depuis le début du programme. Choisissez une zone dans les filtres pour voir ses aires sans rapport récent.';
    var hs = $('#cr-sil');
    var liste = R.parAire ? R.silencieuses.map(function (l) { return [l.lieu + ' · ' + (l.sans == null ? 'jamais' : l.sans + ' j'), l.sans != null]; })
      : R.zonesSans.map(function (z) { return [z, false]; });
    hs.replaceChildren.apply(hs, liste.length ? liste.map(function (x) {
      var b = document.createElement('button'); if (x[1]) b.className = 'warn'; b.textContent = x[0];
      return b;
    }) : [Object.assign(document.createElement('span'), { className: 'vide', textContent: R.parAire ? 'Aucune : toutes les aires ont rapporté depuis moins de ' + C.SEUILS.silence + ' jours.' : 'Aucune : toutes les zones ont déjà envoyé des rapports.' })]);
    // Qualité : récapitulatif des contrôles
    var tq = $('#cr-controles');
    tq.replaceChildren.apply(tq, C.CONTROLES.map(function (c) {
      var n = R.controles[c[0]] || 0, tr = document.createElement('tr');
      var c0 = td(c[1], 'first'); c0.style.whiteSpace = 'normal'; c0.style.minWidth = '200px'; tr.appendChild(c0);
      tr.appendChild(n ? tdN(pill(nf.format(n), c[0] === 'doublon' || c[0] === 'fb' || c[0] === 'inc' || c[0] === 'futur' ? 'bad' : 'warn'), 'n') : td('0', 'n'));
      tr.appendChild(td(k.rapports ? pf.format(n / k.rapports) : '–', 'n'));
      return tr;
    }));
    // Rapports à vérifier
    var url = S.url && /^https:\/\//.test(S.url) ? S.url.replace(/\/?$/, '/') : null;
    $('#cr-verif-t').textContent = 'Rapports à vérifier (' + nf.format(R.aVerifier.length) + ')';
    var tl = $('#cr-verif'), nl = crTout.verif ? R.aVerifier.length : 25;
    tl.replaceChildren.apply(tl, R.aVerifier.length ? R.aVerifier.slice(0, nl).map(function (x) {
      var r = x.r, tr = document.createElement('tr');
      tr.appendChild(td(fmtDate(r.d), 'first'));
      tr.appendChild(td(f.zone ? (r.a || '–') : (r.a || '–') + ' (' + (r.z || '–') + ')'));
      tr.appendChild(td(r.v || '–'));
      var c = document.createElement('td'); c.style.whiteSpace = 'normal'; c.style.minWidth = '220px'; c.textContent = x.pbs.join(' ; '); tr.appendChild(c);
      var cl = document.createElement('td');
      if (url && r.id) { var a = document.createElement('a'); a.href = url + 'dhis-web-capture/index.html#/viewEvent?viewEventId=' + encodeURIComponent(r.id); a.target = '_blank'; a.rel = 'noopener'; a.textContent = 'Ouvrir'; cl.appendChild(a); }
      else cl.textContent = r.id || '–';
      tr.appendChild(cl);
      return tr;
    }) : [(function () { var tr = document.createElement('tr'), c = td('Aucune anomalie sur la période.'); c.colSpan = 5; tr.appendChild(c); return tr; })()]);
    var bl = $('#cr-verif-plus'); bl.hidden = R.aVerifier.length <= 25;
    bl.textContent = crTout.verif ? 'Afficher seulement les 25 plus récents' : 'Afficher les ' + nf.format(R.aVerifier.length) + ' rapports';
  }
  $('#cr-verif-plus').addEventListener('click', function () { crTout.verif = !crTout.verif; renderCrec(); });

  /* ---------- Fiches cas : synthèse d'un cas confirmé, à télécharger en Word (fiche-cas.js) ----------
     Un code = un seul appareil. À la saisie du code, l'appareil fabrique sa propre paire de clés (clé privée non exportable)
     et une demande d'activation signée avec le code ; le gestionnaire la valide (ordinateur/codes-fiches.js). « syntheses.enc »
     est chiffré avec une clé neuve à chaque publication, elle-même chiffrée pour chaque appareil activé : le code seul n'ouvre rien.
     Un code supprimé, ou lié à un autre appareil, ferme l'onglet et efface les fiches de celui-ci.
     Hors ligne, les fiches restent lisibles FC_JOURS jours après la dernière vérification du code. */
  var FC_JOURS = 7;
  var fc = { P: null, etat: 'verif', msg: '', H: null, cle: null, nb: 40, tri: 'tous', vue: 'cas', ctri: 'graves', cnb: 60, sel: null, init: null, course: 0, vu: 0 };
  function fcFermer(etat, msg) {
    fc.P = null; fc.sel = null; fc.init = null; $('#fc-doc').replaceChildren(); $('#fc-cas').replaceChildren(); $('#fc-ctrl').replaceChildren();
    fc.etat = etat; fc.msg = msg || ''; renderFiches();
  }
  function oublierFiches(msg) {
    fc.course++; fc.cle = null; fc.suivant = null; store.del('fiches3'); store.del('fiches3-cle'); $('#fc-pw-msg').textContent = '';
    fcFermer('verrou', typeof msg === 'string' ? msg : '');
  }
  function deb64u(s) { s = atob(s.replace(/-/g, '+').replace(/_/g, '/')); var u = new Uint8Array(s.length); for (var i = 0; i < s.length; i++) u[i] = s.charCodeAt(i); return u; }
  function b64u(u) { return b64(u).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''); }
  function lireTete(buf) {
    var u = new Uint8Array(buf);
    if (u.length < 10 || String.fromCharCode(u[0], u[1], u[2], u[3]) !== 'MVE3') throw err('Fichier des fiches illisible.');
    var n = new DataView(buf).getUint32(4), h = JSON.parse(new TextDecoder().decode(u.subarray(8, 8 + n)));
    h.corps = u.slice(8 + n); return h;
  }
  function clair(cle, u) { return crypto.subtle.decrypt({ name: 'AES-GCM', iv: u.slice(0, 12) }, cle, u.slice(12)); }
  // Code saisi → identifiant et clé privée (non exportable)
  function normCode(t) { return String(t).toUpperCase().replace(/O/g, '0').replace(/[IL]/g, '1').replace(/[^0-9A-Z]/g, ''); }
  function cleDuCode(t, h) {
    var c = normCode(t), id = c.slice(0, 4), k = Object.prototype.hasOwnProperty.call(h.codes, id) ? h.codes[id] : null, te = new TextEncoder();
    if (c.length !== 20) return Promise.reject(err('Le code compte 20 caractères (5 groupes de 4).'));
    var non = 'Code inconnu ou supprimé. Vérifiez la saisie, ou demandez un autre code au gestionnaire des données.';
    if (!k) return Promise.reject(err(non));
    return crypto.subtle.importKey('raw', te.encode(c.slice(4)), 'PBKDF2', false, ['deriveBits']).then(function (b) {
      return crypto.subtle.deriveBits({ name: 'PBKDF2', salt: te.encode('suivi-mve-fiches|' + id), iterations: 200000, hash: 'SHA-256' }, b, 256);
    }).then(function (d) {
      var ec = { name: 'ECDSA', namedCurve: 'P-256' }, jwk = { kty: 'EC', crv: 'P-256', x: k[0], y: k[1] };
      return Promise.all([crypto.subtle.importKey('jwk', Object.assign({ d: b64u(new Uint8Array(d)) }, jwk), ec, false, ['sign']), crypto.subtle.importKey('jwk', jwk, ec, false, ['verify'])]);
    }).then(function (P) {
      // Vérifie que le code saisi correspond bien à la clé publiée
      var t = te.encode('essai'), alg = { name: 'ECDSA', hash: 'SHA-256' };
      return crypto.subtle.sign(alg, P[0], t).then(function (g) { return crypto.subtle.verify(alg, P[1], g, t); }).then(function (v) { if (!v) throw 0; return { id: id, k: k, signer: P[0] }; });
    }).catch(function () { throw err(non); });
  }
  // Clé propre à cet appareil + demande d'activation signée avec le code
  function preparerAppareil(C) {
    var te = new TextEncoder(), paire, pub;
    return crypto.subtle.generateKey({ name: 'ECDH', namedCurve: 'P-256' }, false, ['deriveBits']).then(function (p) { paire = p; return crypto.subtle.exportKey('raw', p.publicKey); }).then(function (b) {
      b = new Uint8Array(b); pub = new Uint8Array(33); pub[0] = 2 + (b[64] & 1); pub.set(b.subarray(1, 33), 1);
      var debut = te.encode('activation|' + C.id + '|'), m = new Uint8Array(debut.length + 33); m.set(debut); m.set(pub, debut.length);
      return Promise.all([crypto.subtle.sign({ name: 'ECDSA', hash: 'SHA-256' }, C.signer, m), crypto.subtle.digest('SHA-256', te.encode('appareil|' + b64u(b.subarray(1, 33))))]);
    }).then(function (r) {
      var o = new Uint8Array(97); o.set(pub); o.set(new Uint8Array(r[0]), 33);
      var num = Array.prototype.map.call(new Uint8Array(r[1]).subarray(0, 6), function (v) { return '0123456789ABCDEFGHJKMNPQRSTVWXYZ'[v & 31]; }).join('');
      return { id: C.id, x: C.k[0], ax: b64u(pub.subarray(1)), key: paire.privateKey, num: num.slice(0, 3) + '-' + num.slice(3), demande: 'FICHES.' + C.id + '.' + b64u(o), actif: false, vu: 0 };
    });
  }
  function dechiffrerFiches(h, C) {
    return crypto.subtle.importKey('raw', deb64u(h.e), { name: 'ECDH', namedCurve: 'P-256' }, false, []).then(function (pub) {
      return crypto.subtle.deriveBits({ name: 'ECDH', public: pub }, C.key, 256);
    }).then(function (z) { return crypto.subtle.importKey('raw', z, 'HKDF', false, ['deriveKey']); }).then(function (z) {
      return crypto.subtle.deriveKey({ name: 'HKDF', hash: 'SHA-256', salt: new Uint8Array(0), info: new TextEncoder().encode('fiches|' + C.id) }, z, { name: 'AES-GCM', length: 256 }, false, ['decrypt']);
    }).then(function (w) { return clair(w, deb64u(h.codes[C.id][3])); }, function () { throw err('Code inconnu ou supprimé.'); }).then(function (K) { return crypto.subtle.importKey('raw', K, 'AES-GCM', false, ['decrypt']); })
      .then(function (K) { return clair(K, h.corps); })
      .then(function (p) { return new Response(new Blob([p]).stream().pipeThrough(new DecompressionStream('gzip'))).json(); })
      .catch(function (e) { throw e.code || e instanceof TypeError ? e : err(e.message && /Code/.test(e.message) ? e.message : 'Code inconnu ou supprimé. Vérifiez la saisie.'); });
  }
  function montrerFiches(p) {
    if (fc.P && fc.P.publie === p.publie && fc.etat === 'ok') return;
    if (fc.sel != null && fc.P) { fc.suivant = p; return; } // une synthèse est ouverte (corrections en cours) : liste actualisée à sa fermeture
    fc.P = p; fc.etat = 'ok'; renderFiches();
  }
  function ouvrirFichesLocales() {
    var n = fc.course;
    if (!fc.cle) { fcFermer('verrou', fc.msg); return Promise.resolve(); }
    if (!fc.cle.actif) { fcFermer('attente'); return Promise.resolve(); }
    var age = Date.now() - (fc.cle.vu || 0);
    if (age > FC_JOURS * 864e5 || age < -864e5) { fcFermer('perime'); return Promise.resolve(); }
    if (fc.P) return Promise.resolve();
    return store.get('fiches3').then(function (buf) {
      if (!buf) throw err('vide');
      return dechiffrerFiches(lireTete(buf), fc.cle);
    }).then(function (p) { if (n === fc.course) montrerFiches(p); }, function () { if (n === fc.course) fcFermer('absent'); });
  }
  function telechargerFiches() {
    var stop = new AbortController(), t = setTimeout(function () { stop.abort(); }, 25000);
    return fetch('syntheses.enc?t=' + Date.now(), { cache: 'no-store', signal: stop.signal }).then(function (res) { return res.ok ? res.arrayBuffer() : null; })
      .then(function (b) { clearTimeout(t); return b; }, function (e) { clearTimeout(t); throw e; });
  }
  // Vérifie le code auprès du site et reçoit les dernières fiches ; sans réseau, ouvre celles de l'appareil
  function chargerFiches() {
    var n = fc.course;
    fc.vu = Date.now();
    return telechargerFiches().then(function (buf) {
      if (n !== fc.course) return;
      if (!buf) throw err('absent');
      var h = lireTete(buf); fc.H = h;
      if (!fc.cle) { if (fc.etat !== 'verrou') fcFermer('verrou'); else renderFiches(); return; }
      var k = Object.prototype.hasOwnProperty.call(h.codes, fc.cle.id) ? h.codes[fc.cle.id] : null;
      if (!k || k[0] !== fc.cle.x) { oublierFiches('Votre code a été supprimé : l’accès est fermé et les fiches sont effacées de cet appareil.'); return; }
      if (k[2] && k[2] !== fc.cle.ax) { oublierFiches('Ce code est lié à un autre appareil : il ne fonctionne pas ici.'); return; }
      if (!k[2]) { // pas encore activé, ou appareil retiré par le gestionnaire
        if (fc.cle.actif) oublierFiches('L’accès de cet appareil a été retiré. Saisissez votre code pour demander une nouvelle activation.');
        else fcFermer('attente');
        return;
      }
      fc.cle.actif = true; fc.cle.vu = Date.now(); store.set('fiches3-cle', fc.cle).catch(function () { /* stockage plein */ });
      if (!h.donnees) return ouvrirFichesLocales();
      return dechiffrerFiches(h, fc.cle).then(function (p) {
        if (n !== fc.course) return;
        store.set('fiches3', buf).catch(function () { /* stockage plein */ });
        montrerFiches(p);
      });
    }).catch(function () { if (n === fc.course) return ouvrirFichesLocales(); });
  }
  $('#fc-form').addEventListener('submit', function (e) {
    e.preventDefault();
    var msg = $('#fc-pw-msg'), n = fc.course, brut = null, h;
    msg.textContent = 'Vérification du code…'; $('#fc-ouvrir').disabled = true;
    telechargerFiches().then(function (b) { brut = b; }, function () { throw err('Connexion impossible : Internet est nécessaire pour utiliser un code.'); }).then(function () {
      if (!brut) throw err('Aucun code n’est encore publié sur le site.');
      h = lireTete(brut); return cleDuCode($('#fc-pw').value, h);
    }).then(function (c) {
      if (c.k[2]) throw err('Ce code est déjà utilisé sur un autre appareil. Un code ne fonctionne que sur un seul appareil.');
      return preparerAppareil(c);
    }).then(function (a) {
      if (n !== fc.course) return;
      // La clé de l'appareil doit être gardée pour de bon : sinon l'activation serait perdue à la fermeture
      return store.set('fiches3-cle', a).then(function () { return store.get('fiches3-cle'); }).then(function (g) {
        if (!g || !g.key) throw 0;
        if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(function () { /* facultatif */ });
        fc.cle = a; fc.msg = ''; $('#fc-pw').value = ''; msg.textContent = ''; fcFermer('attente');
      }, function () { throw 0; }).catch(function () { throw err('Cet appareil ne peut pas garder l’accès (navigation privée ou mémoire pleine). Ouvrez l’application normalement.'); });
    }).catch(function (x) { fc.msg = ''; msg.textContent = x.message; renderFiches(); }).then(function () { $('#fc-ouvrir').disabled = false; });
  });
  $('#fc-pw').addEventListener('input', function () { // tirets ajoutés pendant la saisie (seulement en fin de texte)
    var i = $('#fc-pw'); if (i.selectionStart !== i.value.length) return;
    i.value = (normCode(i.value).slice(0, 20).match(/.{1,4}/g) || []).join('-');
  });
  setInterval(function () { // onglet laissé ouvert : le code est revérifié toutes les 5 minutes
    if (state.tab === 'fiches' && fc.cle && document.visibilityState === 'visible' && Date.now() - fc.vu > 5 * 60000) chargerFiches();
  }, 60000);
  function messageDemande() { return 'Suivi MVE, demande d’activation du code ' + fc.cle.id + ' (appareil ' + fc.cle.num + ') : ' + fc.cle.demande; }
  $('#fc-envoyer').hidden = !navigator.share;
  $('#fc-envoyer').addEventListener('click', function () { if (fc.cle) navigator.share({ text: messageDemande() }).catch(function () { /* partage annulé */ }); });
  $('#fc-copier').addEventListener('click', function () {
    var t = $('#fc-dem'), ok = function () { $('#fc-att-msg').textContent = 'Demande copiée : collez-la dans un message au gestionnaire des données.'; };
    var secours = function () { t.focus(); t.select(); if (document.execCommand('copy')) ok(); else $('#fc-att-msg').textContent = 'Copie automatique impossible : le texte est sélectionné, copiez-le à la main.'; };
    if (navigator.clipboard) navigator.clipboard.writeText(t.value).then(ok, secours); else secours();
  });
  $('#fc-verifier').addEventListener('click', function () {
    $('#fc-att-msg').textContent = 'Vérification…';
    chargerFiches().then(function () { $('#fc-att-msg').textContent = 'Pas encore activé. L’accès s’ouvre après l’accord du gestionnaire et la publication suivante.'; });
  });
  $('#fc-annuler').addEventListener('click', function () { oublierFiches('Demande annulée.'); });
  $('#fc-quitter').addEventListener('click', function () {
    var b = $('#fc-quitter');
    if (b.dataset.confirm !== '1') { b.dataset.confirm = '1'; b.textContent = 'Confirmer : il faudra une nouvelle activation par le gestionnaire'; return; }
    b.dataset.confirm = ''; b.textContent = 'Retirer mon accès de cet appareil'; oublierFiches('Accès retiré de cet appareil.');
  });
  function el(tag, cls, txt) { var x = document.createElement(tag); if (cls) x.className = cls; if (txt != null) x.textContent = txt; return x; }
  var FC_ETAT = { deces: ['Décédé(e)', 'bad'], gueri: ['Guéri(e)', 'ok'], sorti: ['Sorti(e)', 'ok'], vivant: ['Vivant(e)', 'warn'] };
  /* Transferts : c.transf = unité responsable actuelle dans DHIS2, si elle diffère de l'unité d'enregistrement (c.z, c.a).
     DHIS2 ne donne que l'unité actuelle : ni la date du transfert, ni les étapes intermédiaires. */
  function fcMeme(a, b) { return MVE.norm(a) === MVE.norm(b); }
  function fcDans(z, a, f) { return (!f.zone || fcMeme(z, f.zone)) && (!f.aire || fcMeme(a, f.aire)); }
  function fcLieu(a, z) { return [a && 'AS ' + a, z && 'ZS ' + z].filter(Boolean).join(', '); }
  function fcVers(c) { var t = c.transf; return t.niv === 'inconnu' ? 'une unité non lisible avec le compte de publication' : fcLieu(t.a, t.z) + (t.prov && c.prov && !fcMeme(t.prov, c.prov) ? ' (' + t.prov + ')' : ''); }
  function fcTransferts(base, f) { // base : cas de la période, tous lieux confondus
    var ici = base.filter(function (c) { return fcDans(c.z, c.a, f); }), niv = function (n) { return ici.filter(function (c) { return c.transf && c.transf.niv === n; }); };
    var actuel = base.filter(function (c) { return !c.transf ? fcDans(c.z, c.a, f) : c.transf.niv !== 'inconnu' && fcDans(c.transf.z, c.transf.a, f); });
    return { tous: ici, zs: niv('zs'), as: niv('as'), inconnu: niv('inconnu'), actuel: actuel, recus: actuel.filter(function (c) { return !fcDans(c.z, c.a, f); }),
      ailleurs: ici.filter(function (c) { return !c.ecart && c.cs && !fcDans(c.cs.z, c.cs.a, f); }), // comptés par la Synthèse dans un autre lieu (v58)
      venus: base.filter(function (c) { return !c.ecart && c.cs && fcDans(c.cs.z, c.cs.a, f) && !fcDans(c.z, c.a, f); }),
      ecart: ici.filter(function (c) { return c.ecart; }) }; // c.ecart : motifs pour lesquels la Synthèse ne compte pas ce cas
  }
  function renderTransferts(T, f) {
    var lu = !!fc.P.transferts, lieu = f.aire ? 'AS ' + f.aire : f.zone ? 'ZS ' + f.zone : '';
    var choix = [['tous', 'Tous'], ['zs', 'Transférés vers une autre zone'], ['as', 'Transférés vers une autre aire (même zone)']];
    if (T.inconnu.length) choix.push(['inconnu', 'Transférés, unité non lisible']);
    if (lieu) choix.push(['recus', 'Reçus d’ailleurs']);
    if (fc.P.ecarts) choix.push(['ecart', 'Classés confirmés, mais non comptés']);
    if (!lu || !choix.some(function (x) { return x[0] === fc.tri; })) fc.tri = 'tous';
    $('#fc-tri').hidden = !lu;
    $('#fc-tri').replaceChildren.apply($('#fc-tri'), choix.map(function (x) {
      var b = el('button', '', x[1] + ' : ' + nf.format(T[x[0]].length)); b.type = 'button'; b.dataset.tri = x[0]; b.setAttribute('aria-pressed', String(fc.tri === x[0])); return b;
    }));
    var sortis = T.tous.length - T.actuel.length + T.recus.length;
    var nl = T.tous.filter(function (c) { return c.respNL; }).length;
    var ne = T.ecart.length, nt = T.tous.length, na = T.ailleurs.length, nv = T.venus.length;
    $('#fc-regle').hidden = !fc.P.ecarts;
    $('#fc-regle').textContent = (lieu ? lieu + ' : ' : '') + nf.format(nt) + (nt > 1 ? ' fiches' : ' fiche') + ', dont ' + nf.format(nt - ne - na) + (nt - ne - na > 1 ? ' comptées' : ' comptée') + ' dans la Synthèse' +
      (ne ? ' et ' + nf.format(ne) + (ne > 1 ? ' écartées' : ' écartée') + '. La Synthèse exige une alerte validée, un N° Epid, le sexe et un résultat positif ; une fiche existe dès qu’un résultat est classé « Cas confirmé ».' : '.') +
      (na ? ' ' + nf.format(na) + (na > 1 ? ' cas sont comptés' : ' cas est compté') + ' ailleurs, au lieu d’enregistrement du patient.' : '') +
      (nv ? ' La Synthèse compte aussi ici ' + nf.format(nv) + ' cas ' + (nv > 1 ? 'notifiés' : 'notifié') + ' ailleurs.' : '');
    $('#fc-bilan').textContent = !lu ? 'Transferts : disponibles après la prochaine publication avec la version 40.'
      : (lieu ? lieu + ' : ' + nf.format(T.tous.length) + ' cas confirmés − ' + nf.format(sortis) + (sortis > 1 ? ' transférés' : ' transféré') + ' ailleurs + ' + nf.format(T.recus.length) + (T.recus.length > 1 ? ' reçus' : ' reçu') + ' d’ailleurs = ' + nf.format(T.actuel.length) + ' cas actuellement rattachés dans DHIS2.' : '') +
        (nl ? ' Unité responsable non lue pour ' + nf.format(nl) + ' cas.' : '');
  }
  /* Changements dans DHIS2 : relevés par publier.js à chaque publication ; filtre Lieu seulement (départ ou arrivée d'un transfert) */
  function renderChangements(f) {
    var C = fc.P.changements, l = C.liste.filter(function (x) { return (!f.zone && !f.aire) || fcDans(x.z, x.a, f) || (x.z2 && fcDans(x.z2, x.a2, f)); });
    var G = { graves: l.filter(function (x) { return x.g; }), tous: l }; ['cree', 'modif', 'supp', 'depl'].forEach(function (t) { G[t] = l.filter(function (x) { return x.ty === t; }); });
    var quand = function (t) { return MVEFiche.date(t.slice(0, 10)) + ' à ' + t.slice(11, 13) + 'h' + t.slice(14, 16); };
    $('#fc-chg-sub').textContent = 'Alertes, cas, contacts et décès, du ' + quand(C.debut) + ' au ' + quand(C.le) + '. Les changements importants sont gardés sans limite de durée, les autres ' + C.jours + ' jours. Le filtre Lieu s’applique, pas le filtre Période. Contrôle à chaque publication.';
    $('#fc-chg-tri').replaceChildren.apply($('#fc-chg-tri'), [['graves', 'Importants'], ['tous', 'Tous'], ['cree', 'Ajouts'], ['modif', 'Modifications'], ['supp', 'Suppressions'], ['depl', 'Transferts']].map(function (x) {
      var b = el('button', '', x[1] + ' : ' + nf.format(G[x[0]].length)); b.type = 'button'; b.dataset.tri = x[0]; b.setAttribute('aria-pressed', String(fc.ctri === x[0])); return b;
    }));
    var q = MVE.norm($('#fc-chg-q').value), L = G[fc.ctri].filter(function (x) { return !q || q.split(' ').every(function (m) { return MVE.norm([x.n, x.p, x.d, x.u, x.cr, x.a, x.z, x.a2, x.z2, (x.c || []).join(' '), (x.al || []).join(' ')].join(' ')).indexOf(m) >= 0; }); });
    fc.cliste = L; $('#fc-chg-xlsx').disabled = !L.length; $('#fc-chg-xlsx').textContent = 'Télécharger cette liste en Excel (' + nf.format(L.length) + ')';
    $('#fc-chg').replaceChildren.apply($('#fc-chg'), L.length ? L.slice(0, fc.cnb).map(function (x) {
      var d = el('div', x.g ? 'grave' : '');
      d.append(el('b', '', x.n), el('small', '', [x.e && (x.p || 'N° Epid inconnu'), fcLieu(x.a, x.z), quand(x.t), x.u && (x.ty === 'supp' ? 'dernier compte ' : 'compte ') + x.u, x.cr && 'créé par ' + x.cr].filter(Boolean).join(' · ')));
      if (x.d) d.append(el('small', 'det', x.d));
      if (x.c) {
        var o = el('details'), par = {}; o.append(el('summary', '', x.c.length > 1 ? 'Voir les ' + nf.format(x.c.length) + ' numéros de contact' : 'Voir le numéro de contact'));
        x.c.forEach(function (y) { (par[y[1]] = par[y[1]] || []).push(y[0]); });
        Object.keys(par).sort().forEach(function (k) { o.append(el('small', 'det', (k ? 'Cas source ' + k : 'Cas source non renseigné') + ' : ' + par[k].join(', '))); }); d.append(o);
      }
      if (x.al) {
        var oa = el('details'); oa.append(el('summary', '', x.al.length > 1 ? 'Voir les ' + nf.format(x.al.length) + ' numéros d’alerte' : 'Voir le numéro d’alerte'), el('small', 'det', x.al.join(', '))); d.append(oa);
      }
      if (x.i) d.append(el('small', 'det', nf.format(x.i) + (x.i > 1 ? ' numéros inconnus' : ' numéro inconnu') + (/contact/.test(x.n) ? ' (contact supprimé avant d’avoir été relevé).' : ' (alerte sans numéro ou supprimée avant d’avoir été relevée).')));
      return d;
    }) : [el('div', '', q ? 'Aucun changement ne correspond à cette recherche.' : 'Aucun changement de ce type pour ce lieu.')]);
    $('#fc-chg-plus').hidden = L.length <= fc.cnb; $('#fc-chg-plus').textContent = 'Afficher ' + nf.format(Math.min(60, L.length - fc.cnb)) + ' changements de plus';
  }
  function exporterChangements() {
    var T = { cree: 'Ajout', modif: 'Modification', supp: 'Suppression', depl: 'Transfert' }, L = fc.cliste || [];
    var t = [['Date et heure', 'Important', 'Type', 'Changement', 'N° Epid', 'Aire de santé', 'Zone de santé', 'Nouvelle aire', 'Nouvelle zone', 'Détail', 'Compte (dernier enregistré)']].concat(L.map(function (x) {
      return [MVE.toSerial(x.t.slice(0, 10)) + (+x.t.slice(11, 13) * 60 + +x.t.slice(14, 16)) / 1440, x.g ? 'Oui' : 'Non', T[x.ty] || '', x.n, x.p || (x.e ? 'inconnu' : ''), x.a || '', x.z || '', x.a2 || '', x.z2 || '', x.d || '', x.u || ''];
    }));
    var ws = XLSX.utils.aoa_to_sheet(t), wb = XLSX.utils.book_new(), nom = 'Changements_DHIS2_' + fc.P.changements.le.slice(0, 16).replace('T', '_').replace(':', 'h') + '.xlsx';
    for (var r = 2; r <= t.length; r++) ws['A' + r].z = 'dd/mm/yyyy hh:mm';
    ws['!cols'] = [17, 10, 13, 44, 30, 18, 18, 18, 18, 70, 24].map(function (w) { return { wch: w }; }); ws['!autofilter'] = { ref: 'A1:K' + t.length };
    XLSX.utils.book_append_sheet(wb, ws, 'Changements');
    var s = [['Numéro du contact', 'N° Epid cas source', 'Aire de santé', 'Zone de santé', 'Suppression', 'Création', 'Compte (dernier enregistré)', 'Créé par']], dh = function (t) { return t ? MVEFiche.date(t.slice(0, 10)) + ' ' + t.slice(11, 16) : ''; };
    L.forEach(function (x) {
      if (!/contacts? supprimés?$/.test(x.n)) return;
      (x.c || []).forEach(function (y) { s.push([y[0], y[1], x.a || '', x.z || '', dh(y[2] || x.t), dh(y[3]), x.u || '', x.cr || '']); });
      if (x.i) s.push([x.i + (x.i > 1 ? ' numéros inconnus' : ' numéro inconnu'), '', x.a || '', x.z || '', dh(x.t), '', x.u || '', x.cr || '']);
    });
    var sa = [['Numéro d’alerte (N° Epid)', 'Cas confirmé', 'Décès', 'Aire de santé', 'Zone de santé', 'Suppression', 'Détail', 'Compte (dernier enregistré)', 'Créé par']], sd = [['N° Epid ou numéro du contact', 'Changement', 'Aire de santé', 'Zone de santé', 'Date', 'Détail', 'Compte (dernier enregistré)']];
    L.forEach(function (x) { if (x.ty === 'supp' && /^(Cas confirmé supprimé|Alerte supprimée|Dossier supprimé)/.test(x.n)) sa.push([x.p || 'inconnu', /^Cas/.test(x.n) ? 'Oui' : 'Non', x.dc ? 'Oui' : 'Non', x.a || '', x.z || '', dh(x.t), x.d || '', x.u || '', x.cr || '']); });
    L.forEach(function (x) { if (x.dc && x.ty === 'supp') sd.push([x.p || (x.c && x.c[0][0]) || 'inconnu', x.n, x.a || '', x.z || '', dh(x.t), x.d || '', x.u || '']); });
    if (sa.length > 1) { var w3 = XLSX.utils.aoa_to_sheet(sa); w3['!cols'] = [32, 13, 9, 20, 20, 17, 70, 24, 24].map(function (w) { return { wch: w }; }); XLSX.utils.book_append_sheet(wb, w3, 'Alertes supprimées'); }
    if (sd.length > 1) { var w4 = XLSX.utils.aoa_to_sheet(sd); w4['!cols'] = [32, 44, 20, 20, 17, 70, 24].map(function (w) { return { wch: w }; }); XLSX.utils.book_append_sheet(wb, w4, 'Décès supprimés'); }
    if (s.length > 1) { var w2 = XLSX.utils.aoa_to_sheet(s); w2['!cols'] = [28, 32, 20, 20, 17, 17, 24, 24].map(function (w) { return { wch: w }; }); XLSX.utils.book_append_sheet(wb, w2, 'Contacts supprimés'); }
    XLSX.writeFile(wb, nom); toast('Liste téléchargée : ' + nom, 5000);
  }
  function renderFiches() {
    if (state.tab !== 'fiches' || !state.data) return;
    var ouvert = fc.sel != null && fc.P;
    $('#fc-verrou').hidden = fc.etat !== 'verrou'; $('#fc-attente').hidden = fc.etat !== 'attente'; $('#fc-vide').hidden = ['verrou', 'attente', 'ok'].indexOf(fc.etat) >= 0;
    if (fc.etat === 'attente') { $('#fc-id').textContent = fc.cle.id; $('#fc-num').textContent = fc.cle.num; $('#fc-dem').value = messageDemande(); }
    $('#fc-liste').hidden = fc.etat !== 'ok' || !!ouvert; $('#fc-detail').hidden = !ouvert;
    if (fc.etat === 'verrou' && fc.msg) $('#fc-pw-msg').textContent = fc.msg;
    $('#fc-vide').textContent = fc.etat === 'verif' ? 'Vérification de l’accès…'
      : fc.etat === 'perime' ? 'Connectez-vous à Internet pour vérifier votre code : la dernière vérification date de plus de ' + FC_JOURS + ' jours.'
      : 'Aucune fiche n’est disponible sur cet appareil. Elles arriveront avec Internet, à la prochaine publication.';
    if (fc.etat !== 'ok' || ouvert) return;
    var f = state.filters, q = MVE.norm($('#fc-q').value), tous = fc.P.cas, chg = fc.P.changements;
    if (!chg) fc.vue = 'cas';
    $('#fc-vues').hidden = !chg; $('#fc-bloc-cas').hidden = fc.vue !== 'cas'; $('#fc-bloc-chg').hidden = fc.vue !== 'chg';
    if (chg) $('#fc-vues').replaceChildren.apply($('#fc-vues'), [['cas', 'Cas confirmés'], ['chg', (function (n) { return 'Changements (' + nf.format(n) + (n > 1 ? ' importants)' : ' important)'); })(chg.liste.filter(function (x) { return x.g; }).length)]].map(function (x) { var b = el('button', '', x[1]); b.type = 'button'; b.dataset.vue = x[0]; b.setAttribute('aria-pressed', String(fc.vue === x[0])); return b; }));
    if (fc.vue === 'chg') return renderChangements(f);
    var T = fcTransferts(tous.filter(function (c) { var n = c.conf ? MVE.toSerial(c.conf.slice(0, 10)) : null; return n == null || (n >= f.debut && n <= f.fin); }), f);
    renderTransferts(T, f);
    var L = T[fc.tri].filter(function (c) {
      return (!q || q.split(' ').every(function (m) { return MVE.norm([c.nom, c.epid, c.alerte, c.a, c.z, c.village].concat(c.transf ? [c.transf.a, c.transf.z] : []).join(' ')).indexOf(m) >= 0; }));
    });
    fc.liste = L; dl(function (T) { T.compter('dl-fc-cas', fichesAVerifier(L).length); });
    $('#fc-sub').textContent = nf.format(L.length) + ' cas sur ' + nf.format(tous.length) + ', selon les filtres Lieu et Période. La date affichée est celle de l’analyse positive. Les plus récemment confirmés en premier. Touchez un cas pour ouvrir sa synthèse.';
    $('#fc-q').placeholder = 'Nom, N° EPID ou aire';
    $('#fc-cas').replaceChildren.apply($('#fc-cas'), L.length ? L.slice(0, fc.nb).map(function (c) {
      var b = el('button'), s = MVEFiche.ancien(c, fc.P.extrait) ? ['Issue inconnue', 'bad'] : FC_ETAT[MVEFiche.situation(c)], g = el('div'), d = el('div', 'd');
      g.append(el('b', '', c.nom || c.epid || c.alerte || 'Sans numéro'), document.createElement('br'),
        el('small', '', [c.nom && c.epid, [c.a, c.z].filter(Boolean).join(', '), [c.sexe, c.age != null ? c.age + ' ans' : c.ageM != null ? c.ageM + ' mois' : null].filter(Boolean).join(' ')].filter(Boolean).join(' · ')));
      if (c.transf) g.append(document.createElement('br'), el('small', 'fc-tr', '→ Transféré vers ' + fcVers(c)));
      if (c.cs && !c.ecart) g.append(document.createElement('br'), el('small', 'fc-tr', 'Compté dans la Synthèse à ' + fcLieu(c.cs.a, c.cs.z)));
      if (c.ecart) g.append(document.createElement('br'), el('small', 'fc-tr', 'Non compté dans la Synthèse : ' + c.ecart.join(' ; ')));
      d.append(MVEFiche.date(c.conf) || '–', document.createElement('br')); if (s) d.append(el('span', 'pill ' + s[1], s[0]));
      b.append(g, d); b.addEventListener('click', function () { ouvrirFiche(c); }); return b;
    }) : [el('p', '', q ? 'Aucun cas ne correspond à cette recherche avec les filtres actuels.' : fc.tri === 'ecart' ? 'Toutes les fiches de ce lieu et de cette période sont comptées dans la Synthèse.' : fc.tri !== 'tous' ? 'Aucun transfert de ce type pour ce lieu et cette période.' : 'Aucun cas confirmé pour ce lieu et cette période.')]);
    $('#fc-plus').hidden = L.length <= fc.nb; $('#fc-plus').textContent = 'Afficher ' + nf.format(Math.min(40, L.length - fc.nb)) + ' cas de plus';
  }
  function edit(e, lab) {
    e.setAttribute('contenteditable', 'plaintext-only'); if (e.contentEditable !== 'plaintext-only') e.setAttribute('contenteditable', 'true');
    e.setAttribute('role', 'textbox'); e.setAttribute('aria-label', lab); return e;
  }
  function dessinerFiche() {
    var c = fc.sel, d = fc.init, A = $('#fc-doc'), K = MVEFiche.controles(c, fc.P.extrait), bandeau = $('#fc-ctrl');
    A.replaceChildren(el('h1', '', d.titre), edit(el('p', 'st', d.sousTitre), 'Nom et N° EPID'), el('p', 'so', d.source));
    d.sections.forEach(function (s, i) {
      var S = el('section'); S.dataset.i = i; S.appendChild(el('h3', '', s.titre));
      if (s.texte != null) S.appendChild(edit(el('p', 're', s.texte), s.titre));
      if (s.intro != null) S.appendChild(edit(el('p', 'in', s.intro), s.titre));
      if (s.puces && s.puces.length) { var u = el('ul'); s.puces.forEach(function (t) { u.appendChild(edit(el('li', '', t), 'Signes')); }); S.appendChild(u); }
      if (s.lignes) {
        var t = el('table'), tb = el('tbody');
        s.lignes.forEach(function (r) { var tr = el('tr'); tr.append(el('td', '', r[0]), edit(el('td', r[1] ? '' : 'vide', r[1]), r[0])); tb.appendChild(tr); });
        t.appendChild(tb); S.appendChild(t);
      }
      A.appendChild(S);
    });
    $('#fc-init').hidden = true;
    var ec = $('#fc-ecart'); ec.hidden = !c.ecart; ec.replaceChildren();
    if (c.ecart) ec.append(el('b', '', 'Non compté dans la Synthèse'), el('p', '', 'Motif : ' + c.ecart.join(' ; ') + '.'),
      el('p', '', 'À vérifier dans DHIS2 : soit cette donnée est à corriger, soit la classification « Cas confirmé » est erronée. Ce bloc n’apparaît pas dans le document Word.'));
    var tr = $('#fc-transf'); tr.hidden = !c.transf; tr.replaceChildren();
    if (c.transf) tr.append(el('b', '', c.transf.niv === 'zs' ? 'Transféré vers une autre zone de santé' : c.transf.niv === 'as' ? 'Transféré vers une autre aire de santé (même zone)' : 'Transféré vers une autre unité'),
      el('p', '', 'Notifié à (inscription) : ' + (fcLieu(c.a, c.z) || 'non renseigné')), el('p', '', 'Patient enregistré à : ' + ((c.cs ? fcLieu(c.cs.a, c.cs.z) : fcLieu(c.a, c.z)) || 'non renseigné')), el('p', '', 'Rattaché maintenant à : ' + fcVers(c)),
      el('p', '', 'Il s’agit de l’unité responsable du dossier dans DHIS2. La date du transfert n’est pas fournie. Ce bloc n’apparaît pas dans le document Word.'));
    $('#fc-aide').textContent = 'Touchez un texte pour le corriger avant le téléchargement. Vos modifications vont dans le fichier Word, pas dans DHIS2, et ne sont pas gardées dans l’application.';
    bandeau.hidden = !K.length; bandeau.replaceChildren();
    if (K.length) { var ul = el('ul'); K.forEach(function (t) { ul.appendChild(el('li', '', t)); }); bandeau.append(el('b', '', 'À vérifier dans DHIS2 (n’apparaît pas dans le document)'), ul); }
  }
  function ouvrirFiche(c) {
    fc.sel = c; fc.init = MVEFiche.rediger(c, { extrait: fc.P.extrait });
    document.documentElement.style.setProperty('--haut', $('.top').offsetHeight + 'px');
    dessinerFiche(); renderFiches(); window.scrollTo(0, 0);
    history.pushState({ fiche: 1 }, '');
  }
  function fermerFiche() { if (fc.sel == null) return; fc.sel = null; fc.init = null; $('#fc-doc').replaceChildren(); if (fc.suivant) { fc.P = fc.suivant; fc.suivant = null; } renderFiches(); }
  // Contenu affiché (avec les corrections de l'utilisateur) → contenu du document
  function lireFiche() {
    var T = function (e) { return e.textContent.replace(/\s+/g, ' ').trim(); }, A = $('#fc-doc'), d = fc.init;
    return { titre: d.titre, source: d.source, sousTitre: T(A.querySelector('.st')), sections: d.sections.map(function (s, i) {
      var S = A.querySelector('[data-i="' + i + '"]'), o = { titre: s.titre };
      if (s.texte != null) o.texte = T(S.querySelector('.re'));
      if (s.intro != null) o.intro = T(S.querySelector('.in'));
      if (s.puces) o.puces = Array.prototype.map.call(S.querySelectorAll('li'), T).filter(Boolean);
      if (s.lignes) o.lignes = Array.prototype.map.call(S.querySelectorAll('tr'), function (r) { return [T(r.cells[0]), T(r.cells[1])]; });
      return o;
    }) };
  }
  $('#fc-doc').addEventListener('keydown', function (e) { if (e.key === 'Enter') { e.preventDefault(); e.target.blur(); } });
  $('#fc-doc').addEventListener('input', function (e) {
    $('#fc-init').hidden = false;
    if (!e.target.textContent.trim() && e.target.firstChild) e.target.replaceChildren();
  });
  $('#fc-word').addEventListener('click', function () {
    var d = lireFiche(), nom = d.sections[1].lignes[0][1];
    var a = document.createElement('a'), u = URL.createObjectURL(new Blob([MVEFiche.docx(d)], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }));
    a.href = u; a.download = MVEFiche.nomFichier(fc.sel, nom); document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(u); }, 60000);
    toast('Synthèse téléchargée : ' + a.download, 5000);
  });
  $('#fc-init').addEventListener('click', dessinerFiche);
  $('#fc-retour').addEventListener('click', function () { if (history.state && history.state.fiche) history.back(); else fermerFiche(); });
  window.addEventListener('popstate', function () { if (!(history.state && history.state.fiche)) fermerFiche(); });
  $('#fc-q').addEventListener('input', function () { fc.nb = 40; renderFiches(); });
  $('#fc-vues').addEventListener('click', function (e) { var b = e.target.closest('button'); if (!b) return; fc.vue = b.dataset.vue; fc.cnb = 60; renderFiches(); var n = $('#fc-vues [data-vue="' + fc.vue + '"]'); if (n) n.focus(); });
  $('#fc-chg-tri').addEventListener('click', function (e) { var b = e.target.closest('button'); if (!b) return; fc.ctri = b.dataset.tri; fc.cnb = 60; renderFiches(); var n = $('#fc-chg-tri [data-tri="' + fc.ctri + '"]'); if (n) n.focus(); });
  $('#fc-chg-q').addEventListener('input', function () { fc.cnb = 60; renderFiches(); });
  $('#fc-chg-xlsx').addEventListener('click', exporterChangements);
  $('#fc-chg-plus').addEventListener('click', function () { fc.cnb += 60; renderFiches(); });
  $('#fc-tri').addEventListener('click', function (e) { var b = e.target.closest('button'); if (!b) return; fc.tri = b.dataset.tri; fc.nb = 40; renderFiches(); var n = $('#fc-tri [data-tri="' + fc.tri + '"]'); if (n) n.focus(); });
  $('#fc-plus').addEventListener('click', function () { fc.nb += 40; renderFiches(); });

  /* v68 : téléchargements Excel, seulement pour les listes à corriger ou à traiter (telecharger.js) ; sans ce fichier, l'application fonctionne normalement, sans les nouveaux boutons */
  function dl(f) { if (window.MVETelecharger) f(window.MVETelecharger); }
  // Centrale d'alertes : listes complètes, dans l'ordre de l'écran
  var COL_AL = [['ID alerte / N° Epid', 31], ['Zone de santé', 17], ['Aire de santé', 20], ['Reçue', 17, 'h'], ['Date de notification', 13, 'd'], ['Nature', 12], ['Conclusion', 18], ['Étape', 18], ['Classification', 18], ['Date de prélèvement', 13, 'd'], ['Date d’analyse', 13, 'd'], ['Heures écoulées', 11]];
  function ligneAl(a) { return [a.id, a.z, a.a, a.r, a.n == null ? null : Math.floor(a.n), a.nat, a.co, window.MVECentrale.ETAPES[a.e][0], a.cl, a.pr, a.an, Math.round(a.hPr != null ? a.hPr : a.h)]; }
  function specAl(nom, l) { return { nom: nom, infos: [['Fenêtre', 'Alertes des ' + caOpt('fen', 7, [2, 7, 14, 28, 42]) + ' derniers jours (réglage de l’onglet Alertes, à la place de la période)']], colonnes: COL_AL, lignes: l.map(ligneAl) }; }
  var dlCr = null; // derniers résultats CREC affichés
  // Onglet Fiches : sans les noms, comme l'export des changements ; les noms restent dans l'application, sur l'appareil activé
  // Seulement les cas ayant au moins un point à vérifier dans DHIS2, ou non comptés dans la Synthèse
  function fichesAVerifier(l) { return l.filter(function (c) { return (c.ecart || []).length || MVEFiche.controles(c, fc.P.extrait).length; }); }
  function specFiches(l) {
    var s = function (d) { return d ? MVE.toSerial(String(d).slice(0, 10)) : null; }, A = [];
    var L = l.map(function (c) {
      var k = MVEFiche.controles(c, fc.P.extrait), st = MVEFiche.ancien(c, fc.P.extrait) ? 'Issue inconnue' : (FC_ETAT[MVEFiche.situation(c)] || [''])[0];
      k.forEach(function (x) { A.push([c.epid, c.alerte, c.z, c.a, x]); }); (c.ecart || []).forEach(function (x) { A.push([c.epid, c.alerte, c.z, c.a, 'Non compté dans la Synthèse : ' + x]); });
      return [c.epid, c.alerte, c.z, c.a, s(c.conf), s(c.notif), s(c.dds), c.sexe, c.age != null ? c.age : c.ageM != null ? Math.round(c.ageM / 1.2) / 10 : null, st, c.transf ? fcVers(c) : null, c.cs && !c.ecart ? fcLieu(c.cs.a, c.cs.z) : null, c.ecart ? c.ecart.join(' ; ') : null, k.join(' ; ')];
    });
    return [{ nom: 'Cas à vérifier', colonnes: [['N° Epid', 31], ['ID alerte', 31], ['Zone de santé', 17], ['Aire de santé', 20], ['Date d’analyse positive', 13, 'd'], ['Date de notification', 13, 'd'], ['Début des symptômes', 13, 'd'], ['Sexe', 10], ['Âge (ans)', 9], ['Situation', 14], ['Transféré vers', 34], ['Compté dans la Synthèse à', 34], ['Non compté dans la Synthèse', 44], ['À vérifier dans DHIS2', 90]], lignes: L },
      { nom: 'Une ligne par point', colonnes: [['N° Epid', 31], ['ID alerte', 31], ['Zone de santé', 17], ['Aire de santé', 20], ['Point à vérifier', 90]], lignes: A }];
  }
  dl(function (T) {
    T.liste('dl-cr-verif', '#cr-verif-plus', function () {
      var u = dlCr.source.url && /^https:\/\//.test(dlCr.source.url) ? dlCr.source.url.replace(/\/?$/, '/') + 'dhis-web-capture/index.html#/viewEvent?viewEventId=' : null, A = [];
      var L = dlCr.aVerifier.map(function (x) { var r = x.r, lien = u && r.id ? u + encodeURIComponent(r.id) : r.id; x.pbs.forEach(function (p) { A.push([p, r.d, r.z, r.a, r.v, lien]); }); return [r.d, r.z, r.a, r.v, x.pbs.length, x.pbs.join(' ; '), r.s, lien]; });
      return { nom: 'Rapports CREC à vérifier', feuilles: [{ nom: 'Rapports à vérifier', colonnes: [['Date du rapport', 13, 'd'], ['Zone de santé', 17], ['Aire de santé', 20], ['Axe / village', 28], ['Nombre d’anomalies', 11], ['Anomalies', 90], ['Date de saisie', 13, 'd'], ['Rapport dans DHIS2', 80]], lignes: L },
        { nom: 'Une ligne par anomalie', colonnes: [['Anomalie', 80], ['Date du rapport', 13, 'd'], ['Zone de santé', 17], ['Aire de santé', 20], ['Axe / village', 28], ['Rapport dans DHIS2', 80]], lignes: A }] };
    }, true);
    T.liste('dl-fc-cas', '#fc-cas', function () { return { nom: 'Cas à vérifier', feuilles: specFiches(fichesAVerifier(fc.liste || [])) }; }, false, 'Télécharger les cas à vérifier en Excel');
  });

  /* ---------- Onglets et feuilles ---------- */
  function showTab(name) {
    state.tab = name; lsSet('mve-onglet', name);
    if (name !== 'carte' && prop.timer) stopAnim();
    if (ONGLETS.indexOf(name) < 0) name = state.tab = 'synthese';
    ONGLETS.forEach(function (t) { $('#tab-' + t).hidden = t !== name; });
    $$('#tabs button').forEach(function (b) { b.setAttribute('aria-selected', b.dataset.tab === name ? 'true' : 'false'); });
    window.scrollTo(0, 0);
    if (name === 'fiches' && Date.now() - fc.vu > 60000) chargerFiches(); // code vérifié à l'ouverture de l'onglet
    if (state.result) { renderCourbes(); renderCarteTab(); renderZones(); renderProfessions(); renderTendance(); renderCentrale(); renderCrec(); renderFiches(); }
  }
  function openSheet(id) {
    closeSheets(true); $('#toast').hidden = true;
    $('#sheet-bg').hidden = false; $(id).hidden = false;
    history.pushState({ sheet: id }, '');
  }
  function closeSheets(silent) {
    var open = $$('.sheet').some(function (s) { return !s.hidden; });
    $$('.sheet').forEach(function (s) { s.hidden = true; });
    $('#sheet-bg').hidden = true;
    if (open && !silent && history.state && history.state.sheet) history.back();
  }
  window.addEventListener('popstate', function () { $$('.sheet').forEach(function (s) { s.hidden = true; }); $('#sheet-bg').hidden = true; });

  /* ---------- Événements ---------- */
  $$('#tabs button').forEach(function (b) { b.addEventListener('click', function () { showTab(b.dataset.tab); }); });
  $('#prop-w').addEventListener('input', function () { stopAnim(); prop.idx = +$('#prop-w').value; renderPropagation(true); });
  $('#prop-play').addEventListener('click', function () {
    if (prop.timer) { stopAnim(); return; }
    var S = prop.P && prop.P.semaines; if (!S || !S.length) return;
    if (prop.idx == null || prop.idx >= S.length - 1) prop.idx = 0; else prop.idx++;
    renderPropagation(true);
    $('#prop-play-ico').setAttribute('d', 'M7 5h3.5v14H7zM13.5 5H17v14h-3.5z'); $('#prop-play').setAttribute('aria-label', 'Arrêter l’animation');
    prop.timer = setInterval(function () {
      if (state.tab !== 'carte' || prop.idx >= S.length - 1) { stopAnim(); return; }
      prop.idx++; renderPropagation(true);
    }, 900);
  });
  $$('#seg-foyers button').forEach(function (b) {
    b.addEventListener('click', function () { lsSet('mve-foyers-fen', b.dataset.fen); if (state.result) renderFoyers(); });
  });
  $('#btn-aires').addEventListener('click', function () { state.toutesAires = !state.toutesAires; if (state.result) renderCarte(); });
  $$('#seg-carte button').forEach(function (b) {
    b.addEventListener('click', function () { lsSet('mve-carte-ind', b.dataset.ind); if (state.result) renderCarte(); });
  });
  $('#sheet-bg').addEventListener('click', function () { closeSheets(); });
  $$('[data-close]').forEach(function (b) { b.addEventListener('click', function () { closeSheets(); }); });
  $('#btn-open-empty').addEventListener('click', function () { $('#file').click(); });
  $('#btn-open').addEventListener('click', function () { closeSheets(); $('#file').click(); });
  $('#file').addEventListener('change', function (e) { openFile(e.target.files[0]); e.target.value = ''; });
  $('#btn-menu').addEventListener('click', function () {
    var d = state.data;
    var last = lsGet('mve-sync-last');
    $('#menu-info').textContent = (d ? 'Données : ' + d.fichier + ', reçues le ' + new Date(d.chargeLe).toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' }) + '. ' : 'Aucune donnée chargée. ') +
      (sync.key ? 'Mise à jour automatique activée' + (last ? ', dernière vérification le ' + new Date(last).toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' }) : '') + '.' : 'Mise à jour automatique désactivée.');
    setSyncUI();
    $('#btn-clear').hidden = !d;
    openSheet('#sheet-menu');
  });
  $('#btn-help').addEventListener('click', function () { openSheet('#sheet-help'); });
  $('#btn-sync').addEventListener('click', function () { syncNow(true); });
  $('#btn-sync-menu').addEventListener('click', function () { closeSheets(); syncNow(true); });
  $('#btn-auto').addEventListener('click', openPassword);
  $('#btn-auto-empty').addEventListener('click', openPassword);
  $('#btn-auto-off').addEventListener('click', function () {
    oublierFiches();
    sync.key = null; store.del('cle'); setSyncUI(); closeSheets(); toast('Mise à jour automatique désactivée sur ce téléphone.');
  });
  $('#form-pw').addEventListener('submit', function (e) {
    e.preventDefault();
    var pw = $('#pw').value;
    if (!pw) { $('#pw-msg').textContent = 'Saisissez le mot de passe d’équipe.'; return; }
    connect(pw);
  });
  $('#pw-show').addEventListener('change', function () { $('#pw').type = $('#pw-show').checked ? 'text' : 'password'; });
  document.addEventListener('visibilitychange', function () {
    if (document.visibilityState === 'visible' && Date.now() - (lsGet('mve-sync-last') || 0) > 5 * 60000) syncNow(false);
  });
  window.addEventListener('online', function () { syncNow(false); });
  $('#btn-clear').addEventListener('click', function () {
    var b = $('#btn-clear');
    if (b.dataset.confirm !== '1') { b.dataset.confirm = '1'; b.textContent = 'Confirmer : effacer la liste linéaire du téléphone'; return; }
    b.dataset.confirm = ''; b.textContent = 'Effacer les données de ce téléphone';
    oublierFiches();
    store.del('dataset').then(function () {
      state.data = null; state.result = null; closeSheets();
      $$('.tab').forEach(function (t) { t.hidden = true; });
      $('#empty').hidden = false; $('#tabs').hidden = true; $('#chips').hidden = true; $('#src').textContent = 'Aucune donnée chargée';
      toast('Données effacées de ce téléphone.');
    });
  });
  $('#f-zone').addEventListener('change', function () { fillAireSelect($('#f-aire'), $('#f-zone').value, ''); if (draft && draft.periode === 'tout') majToutEpidemie(); });
  $('#q-periode').addEventListener('click', function (e) {
    var p = e.target.dataset && e.target.dataset.p; if (!p) return;
    draft.periode = p; draft._periodeTouched = true;
    var rows = state.data.rows, r = inputToS($('#f-ref').value) || state.filters.ref;
    if (p === 'tout') majToutEpidemie();
    else { $('#f-fin').value = sToInput(r); $('#f-debut').value = sToInput(r - (+p) + 1); }
  });
  // « Toute l'épidémie » : de la première alerte notifiée dans la zone choisie jusqu'à la date de référence
  function majToutEpidemie() {
    var r = inputToS($('#f-ref').value); if (r == null) r = state.filters.ref;
    $('#f-debut').value = sToInput(Math.min(debutEpidemie(state.data.rows, $('#f-zone').value).d, r)); $('#f-fin').value = sToInput(r);
  }
  $('#q-ref').addEventListener('click', function (e) {
    var m = e.target.dataset && e.target.dataset.r; if (!m) return;
    draft.refMode = m; draft._refTouched = true;
    $('#f-ref').value = sToInput(m === 'data' ? maxNotif(state.data.rows) : today() - (+m));
    if (draft.periode === 'tout') majToutEpidemie();
  });
  $('#f-debut').addEventListener('input', function () { draft.periode = 'fixe'; draft._periodeTouched = true; });
  $('#f-fin').addEventListener('input', function () { draft.periode = 'fixe'; draft._periodeTouched = true; });
  $('#f-ref').addEventListener('input', function () { draft.refMode = 'fixe'; draft._refTouched = true; if (draft.periode === 'tout') majToutEpidemie(); });
  $('#btn-apply').addEventListener('click', applyFilters);
  $$('#rt-mode button').forEach(function (b) { b.addEventListener('click', function () { choisirRtMode(b.dataset.m); }); });
  $('#btn-reset').addEventListener('click', function () {
    lsSet('mve-filtres', {}); closeSheets(); state.filters = resolveFilters(); render(); toast('Filtres réinitialisés.');
  });
  var resizeT;
  window.addEventListener('resize', function () { clearTimeout(resizeT); resizeT = setTimeout(function () { if (state.result) { renderCourbes(); renderCarteTab(); renderZones(); renderTendance(); renderCrec(); } }, 150); });

  /* Installation (Chrome Android) */
  var installEvt = null;
  window.addEventListener('beforeinstallprompt', function (e) { e.preventDefault(); installEvt = e; $('#btn-install').hidden = false; });
  $('#btn-install').addEventListener('click', function () {
    if (!installEvt) return; closeSheets(); installEvt.prompt();
    installEvt.userChoice.finally(function () { installEvt = null; $('#btn-install').hidden = true; });
  });
  window.addEventListener('appinstalled', function () { toast('Application installée. Elle est maintenant sur l’écran d’accueil.'); });

  /* ---------- Démarrage ---------- */
  function boot() {
    var params = new URLSearchParams(location.search);
    var shared = params.get('partage') === '1' && 'caches' in window
      ? caches.open('partage').then(function (c) {
        return c.match('fichier-partage').then(function (res) {
          if (!res) return false;
          var name = decodeURIComponent(res.headers.get('X-Nom') || 'fichier.xlsx');
          return res.arrayBuffer().then(function (b) {
            c.delete('fichier-partage'); history.replaceState(null, '', './');
            return readWorkbook(new Uint8Array(b), name).then(function () { return true; });
          });
        });
      }) : Promise.resolve(false);
    var cle = store.get('cle').then(function (c) {
      if (c && c.key) { sync.key = c.key; sync.salt = c.salt; sync.iter = c.iter; }
    }).catch(function () { /* pas de clé enregistrée */ });
    Promise.all([shared, cle]).then(function (res) {
      setSyncUI();
      if (res[0]) return;
      return store.get('dataset').then(function (d) { if (d && d.rows) setData(d, false); }).catch(function () { /* première ouverture */ });
    }).then(function () { 
      ['fiches', 'fiches-cle', 'fiches2', 'fiches2-cle'].forEach(function (k) { store.del(k); }); // versions 37 et 38
      return store.get('fiches3-cle').then(function (c) { fc.cle = c || null; }).catch(function () { /* pas de code enregistré */ });
    }).then(function () { chargerFiches(); chargerCarte(); syncNow(false); });
    if ('launchQueue' in window) {
      window.launchQueue.setConsumer(function (p) { if (p.files && p.files[0]) p.files[0].getFile().then(openFile); });
    }
    if ('serviceWorker' in navigator && location.protocol !== 'file:') {
      navigator.serviceWorker.register('sw.js').catch(function () { /* hors ligne indisponible */ });
    }
  }
  boot();
})();
