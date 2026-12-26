/* Suivi MVE – changements dans DHIS2 (programme des alertes et cas) et alertes par e-mail.
   Contacts compris depuis la v52. À chaque publication : comparaison avec le relevé précédent + historique DHIS2 (auteur, heure, ancienne et nouvelle valeur).
   - La liste est publiée avec les fiches (onglet « Fiches » › « Changements ») : lisible seulement avec un code activé.
   - Le relevé (changements.etat) est chiffré avec une clé tirée du mot de passe d'équipe ; il ne contient aucun nom de patient.
   - Le journal de GitHub est public : il ne reçoit que des nombres, jamais un N° Epid ni un nom de compte. */
'use strict';
const crypto = require('crypto'), zlib = require('zlib'), tls = require('tls');

const LABO = 'r7nrCHTBI5P', CLASSE = 'D6kduc7OZnS', RESULTAT = 'j6xabrRDJuo', NOTIF = 'njs9IDEFVtC', CONCLUSION = 'KhsBtTYkFZd', EPID = 'tBvV2SfZxOf';
// jours, max : pour les changements ordinaires seulement ; les importants sont gardés sans limite de durée
const DEFAUT = { jours: 30, premiers_jours: 2, max: 5000, historiques: 250, contacts: 'wyLS271t8Id', suppressions_masse: 10, contact_id: 'nRK12xQqtxf', suivi_contacts: 'YIebrtM7xO2', raison_non_vu: 'HLR2jTQTUJN' };
const FICHIER = 'changements.etat';
// Où un décès est indiqué : code retenu, étape, élément, filtre DHIS2, nom affiché. « in » et non « eq » : DHIS2 2.41 ne trouve rien avec « eq » sur une valeur en majuscules
const DECES = [['F', 'kOyiPgabAuY', 'Za0cx3pmcWW', 'in:D', 'Statut final'], ['E', 'rMvKKqab4bW', 'WKZu0kp6wWu', 'in:DCD', 'Prise en charge'], ['N', 'njs9IDEFVtC', 'ZBhXK4z0Iax', 'ge:1900-01-01', 'Notification'],
  ['I', 'fqrtWpCo7za', 'RQndDp1K3oo', 'ge:1900-01-01', 'Investigation'], ['P', 'GO2aLxqhDIS', 'nniQIfMGBDC', 'in:D', 'Prélèvement'], ['L', LABO, 'nniQIfMGBDC', 'in:D', 'Laboratoire'],
  ['C', 'RMwCRkCgqlv', 'wYVzBgj36yr', 'in:dcd', 'PCI (issue)'], ['D', 'RMwCRkCgqlv', 'G3022e2HtM5', 'ge:1900-01-01', 'PCI (date de décès)']];
const codesDeces = (evs) => DECES.filter(([, st, de, f]) => (evs || []).some((e) => { const v = e.programStage === st && val(e.dataValues, 'dataElement', de); return v && (f.startsWith('ge') || v === f.slice(3)); })).map((x) => x[0]).join('');
const ouDeces = (codes) => DECES.filter((x) => codes.includes(x[0])).map((x) => x[4]).join(', ');

/* ---------- Relevé chiffré ---------- */
const cle = (mdp, sel) => crypto.scryptSync(mdp, Buffer.concat([Buffer.from('changements|'), sel]), 32);
function chiffrerEtat(o, mdp) {
  const sel = crypto.randomBytes(16), iv = crypto.randomBytes(12), c = crypto.createCipheriv('aes-256-gcm', cle(mdp, sel), iv);
  return Buffer.concat([Buffer.from('MVEC'), sel, iv, c.update(zlib.gzipSync(Buffer.from(JSON.stringify(o)), { level: 9 })), c.final(), c.getAuthTag()]);
}
function dechiffrerEtat(b, mdp) {
  if (b.subarray(0, 4).toString() !== 'MVEC') throw new Error('format inconnu');
  const d = crypto.createDecipheriv('aes-256-gcm', cle(mdp, b.subarray(4, 20)), b.subarray(20, 32));
  d.setAuthTag(b.subarray(-16));
  return JSON.parse(zlib.gunzipSync(Buffer.concat([d.update(b.subarray(32, -16)), d.final()])).toString('utf8'));
}

/* ---------- Outils ---------- */
const val = (l, k, id) => { const x = (l || []).find((y) => y[k] === id); return x && x.value != null && String(x.value).trim() !== '' ? String(x.value).trim() : ''; };
const nettoie = (t) => String(t || '').replace(/^[a-z]{2} /, '').replace(/ (Zone|Aire) de Sant[ée]$/i, '').trim();
const libelle = (n) => { const t = String(n || '').split(' - ').pop().replace(/^M[VE]{2}-N-?\s*/, '').trim(); return t.length > 70 ? t.slice(0, 68) + '…' : t; };
const compte = (o) => (o && o.username) || '';
const lieuTxt = (o) => [o.a && 'AS ' + o.a, o.z && 'ZS ' + o.z].filter(Boolean).join(', ') || 'lieu inconnu';
const confirme = (s) => !!s && String(s.c || '').split(',').includes('CC');
// Résumé d'un dossier : classifications et présence d'un résultat positif (étape laboratoire)
function resumeLabo(evs) {
  const l = (evs || []).filter((e) => e.programStage === LABO && e.deleted !== true && e.status !== 'SCHEDULE');
  return { c: Array.from(new Set(l.map((e) => val(e.dataValues, 'dataElement', CLASSE)).filter(Boolean))).sort().join(','), r: l.some((e) => val(e.dataValues, 'dataElement', RESULTAT) === 'POS') ? 1 : 0 };
}

/* ---------- Lecture et comparaison ---------- */
module.exports = function (outils) {
  const { dhis2, dhis2Pages, github, log, SECOURS, unitesCompte } = outils;

  async function pages(c, chemin, params, cles) { // DHIS2 2.41+ (orgUnitMode) puis 2.40 (ouMode) ; toutes les unités du compte
    const out = [];
    for (const racine of c.racines) {
      let l = null, err = null;
      for (const mode of ['orgUnitMode', 'ouMode']) {
        try { l = await dhis2Pages(c, chemin, Object.assign({ orgUnit: racine, [mode]: 'DESCENDANTS' }, params), cles.concat('instances'), SECOURS); break; } catch (e) { err = e; }
      }
      if (!l) throw err;
      for (const x of l) out.push(x);
    }
    return out;
  }
  async function lireEtatPublie(c) {
    if (c.hebergeur !== 'github') return null;
    const d = '/repos/' + c.github_depot;
    let f;
    try { f = await github(c.github_jeton, 'GET', d + '/contents/' + FICHIER + '?ref=' + encodeURIComponent(c.github_branche || 'main')); } catch (e) { if (e.status === 404) return null; throw e; }
    if (!f.content) f = await github(c.github_jeton, 'GET', d + '/git/blobs/' + f.sha); // fichier de plus de 1 Mo
    return Buffer.from(f.content, 'base64');
  }

  async function suivre(conf, brut) {
    const K = Object.assign({}, DEFAUT, conf.changements || {});
    const c = Object.assign({}, conf, { racines: await unitesCompte(conf) }), PG = c.programme;
    let avant = null;
    if (brut) { try { avant = dechiffrerEtat(brut, c.mot_de_passe); } catch (e) { log('  (relevé précédent des changements illisible, mot de passe changé ? Nouveau départ)'); } }
    const info = await dhis2(c, 'api/system/info.json', {}, SECOURS);
    const maintenant = String(info.serverDate || '').replace(/(Z|[+-]\d{2}:?\d{2})$/, '');
    if (!maintenant) throw new Error('heure du serveur DHIS2 inconnue');
    const utc = /UTC|GMT/i.test(info.serverTimeZoneId || 'UTC'), ms = (t) => Date.parse(String(t).replace(/(Z|[+-]\d{2}:?\d{2})$/, '') + 'Z');
    const depuis = avant ? avant.depuis : new Date(ms(maintenant) - K.premiers_jours * 864e5).toISOString().slice(0, 23);
    const heure = (t) => { // heure du serveur → heure locale « aaaa-mm-jjThh:mm »
      if (!t) return ''; if (!utc) return String(t).slice(0, 16);
      return new Intl.DateTimeFormat('sv-SE', { timeZone: 'Africa/Lubumbashi', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hourCycle: 'h23' }).format(new Date(ms(t))).replace(' ', 'T');
    };

    // Libellés
    const meta = await dhis2(c, 'api/programs/' + PG + '.json', { fields: 'programStages[id,name,programStageDataElements[dataElement[id,name,valueType,optionSet[options[code,name]]]]],programTrackedEntityAttributes[trackedEntityAttribute[id,name,valueType,optionSet[options[code,name]]]]' }, SECOURS);
    const CH = {}, ET = {};
    const champ = (x) => { const o = {}; for (const y of (x.optionSet && x.optionSet.options) || []) o[y.code] = String(y.name).trim(); CH[x.id] = { n: libelle(x.name), o, liste: !!x.optionSet, t: x.valueType }; };
    for (const s of meta.programStages || []) { ET[s.id] = s.name; for (const d of s.programStageDataElements || []) champ(d.dataElement); }
    for (const a of meta.programTrackedEntityAttributes || []) champ(a.trackedEntityAttribute);
    const metaC = await dhis2(c, 'api/programs/' + K.contacts + '.json', { fields: 'programStages[id,name,programStageDataElements[dataElement[id,name,valueType,optionSet[options[code,name]]]]],programTrackedEntityAttributes[trackedEntityAttribute[id,name,valueType,optionSet[options[code,name]]]]' }, SECOURS).catch(() => ({}));
    for (const s of metaC.programStages || []) for (const d of s.programStageDataElements || []) if (!CH[d.dataElement.id]) champ(d.dataElement);
    for (const a of metaC.programTrackedEntityAttributes || []) if (!CH[a.trackedEntityAttribute.id]) champ(a.trackedEntityAttribute);
    // Valeur affichable : listes, dates, nombres, oui/non et N° Epid ; un texte libre (nom, téléphone, adresse…) n'est jamais recopié
    const montrable = (id) => id === EPID || (CH[id] && (CH[id].liste || /DATE|INTEGER|NUMBER|BOOLEAN|TRUE_ONLY/.test(CH[id].t)));
    const montrer = (id, v) => (v === undefined || v === null || v === '' ? 'vide' : v === 'true' ? 'Oui' : v === 'false' ? 'Non' : String(v).split(',').map((x) => ((CH[id] && CH[id].o) || {})[x] || x).join(', ').slice(0, 80));

    // Relevé actuel de tous les dossiers
    const OU = {};
    for (const r of c.racines) for (const o of (await dhis2(c, 'api/organisationUnits.json', { filter: 'path:like:' + r, fields: 'id,name,level,ancestors[name,level]', paging: 'false' }, SECOURS)).organisationUnits || []) {
      const n = (k) => nettoie(o.level === k ? o.name : ((o.ancestors || []).find((a) => a.level === k) || {}).name);
      OU[o.id] = { z: n(3), a: n(4) };
    }
    const lieu = (id) => OU[id] || { z: '', a: '' };
    const dossiers = await pages(c, 'api/tracker/enrollments', { program: PG, enrolledAfter: c.date_debut, fields: 'enrollment,trackedEntity,orgUnit,attributes[attribute,value]' }, ['enrollments']);
    const labo = await pages(c, 'api/tracker/events', { program: PG, programStage: LABO, fields: 'enrollment,programStage,status,deleted,dataValues[dataElement,value]' }, ['events']);
    const resp = {};
    for (const p of await pages(c, 'api/tracker/trackedEntities', { program: PG, fields: 'trackedEntity,programOwners[orgUnit,program]' }, ['trackedEntities'])) resp[p.trackedEntity] = ((p.programOwners || []).find((o) => o.program === PG) || {}).orgUnit;
    const parDossier = {}; for (const e of labo) (parDossier[e.enrollment] = parDossier[e.enrollment] || []).push(e);
    const S = {}, P = avant ? avant.dossiers : null;
    for (const e of dossiers) S[e.enrollment] = Object.assign({ t: e.trackedEntity, p: val(e.attributes, 'attribute', EPID), o: e.orgUnit, w: resp[e.trackedEntity] || (P && P[e.enrollment] && P[e.enrollment].w) || '' }, resumeLabo(parDossier[e.enrollment]));
    if (P && Object.keys(S).length < 0.9 * Object.keys(P).length) throw new Error('lecture incomplète (' + Object.keys(S).length + ' dossiers contre ' + Object.keys(P).length + ')');

    // Décès indiqués dans chaque dossier (seule la fiche où ils figurent est retenue)
    let decesLus = false;
    try {
      const m = {};
      for (const [k, st, de, f] of DECES) for (const e of await pages(c, 'api/tracker/events', { program: PG, programStage: st, filter: de + ':' + f, fields: 'enrollment,deleted' }, ['events'])) if (e.deleted !== true) (m[e.enrollment] = m[e.enrollment] || new Set()).add(k);
      for (const enr of Object.keys(m)) if (S[enr]) S[enr].m = DECES.map((x) => x[0]).filter((k) => m[enr].has(k)).join('');
      decesLus = true;
    } catch (e) { log('  (décès non vérifiés : ils le seront à la prochaine publication)'); }
    if (!decesLus && P) for (const enr of Object.keys(S)) if (P[enr] && P[enr].m) S[enr].m = P[enr].m;

    // Ce que DHIS2 signale comme créé, modifié ou supprimé depuis le relevé précédent
    const F = { program: PG, includeDeleted: 'true', updatedAfter: depuis };
    const D = await pages(c, 'api/tracker/enrollments', Object.assign({ fields: 'enrollment,trackedEntity,orgUnit,deleted,createdAt,updatedAt,createdBy[username],updatedBy[username],attributes[attribute,value]' }, F), ['enrollments']);
    const V = await pages(c, 'api/tracker/events', Object.assign({ fields: 'event,enrollment,programStage,orgUnit,status,deleted,createdAt,updatedAt,createdBy[username],updatedBy[username],dataValues[dataElement,value]' }, F), ['events']);
    const T = await pages(c, 'api/tracker/trackedEntities', Object.assign({ fields: 'trackedEntity,deleted,createdAt,updatedAt' }, F), ['trackedEntities']);

    const L = [], vus = new Set((avant ? avant.liste : []).map((x) => x.id));
    const ajouter = (o) => { for (const k of Object.keys(o)) if (o[k] === '' || o[k] === undefined || o[k] === 0) delete o[k]; if (!vus.has(o.id)) { vus.add(o.id); L.push(o); } };
    const base = (enr, s, ou) => { const l = lieu(ou || (s && s.o)); return { e: enr, p: (s && s.p) || '', z: l.z, a: l.a }; };
    const etat = (enr) => S[enr] || (P && P[enr]);
    const neufs = new Set(), supprimes = new Map(), muets = new Set(); // muets : lignes sans e-mail propre
    const jhc = (t) => { const x = heure(t); return x ? x.slice(8, 10) + '/' + x.slice(5, 7) + '/' + x.slice(0, 4) + ' à ' + x.slice(11, 13) + 'h' + x.slice(14, 16) : ''; };

    // 1. Suppressions de dossiers (confirmées par DHIS2, ou dossier introuvable à la relecture)
    for (const e of D) if (e.deleted === true) supprimes.set(e.enrollment, e);
    if (P) for (const enr of Object.keys(P)) {
      if (S[enr] || supprimes.has(enr)) continue;
      try { await dhis2(c, 'api/tracker/enrollments/' + enr, { fields: 'enrollment' }, SECOURS); S[enr] = P[enr]; } // seulement sauté entre deux pages
      catch (e) { if (/répondu 404/.test(e.message)) supprimes.set(enr, { enrollment: enr, updatedAt: maintenant }); else S[enr] = P[enr]; }
    }
    for (const [enr, e] of supprimes) {
      delete S[enr];
      const s = P && P[enr], conf1 = confirme(s) || V.some((v) => v.enrollment === enr && v.programStage === LABO && val(v.dataValues, 'dataElement', CLASSE) === 'CC');
      const W = V.filter((v) => v.enrollment === enr), lire = (st, de) => { const l = W.filter((v) => v.programStage === st).map((v) => val(v.dataValues, 'dataElement', de)).filter(Boolean); return Array.from(new Set(l)).map((x) => montrer(de, x)).join(', '); };
      const dec = DECES.map((x) => x[0]).filter((k) => (codesDeces(W) + ((s && s.m) || '')).includes(k)).join('');
      const con = lire(NOTIF, CONCLUSION), cla = lire(LABO, CLASSE) || (s && s.c ? montrer(CLASSE, s.c) : ''), res = lire(LABO, RESULTAT) || (s && s.r ? 'Positif' : '');
      const detail = [con && 'Conclusion : ' + con, 'Classification : ' + (cla || 'aucune'), res && 'Résultat : ' + res, dec && 'Décès indiqué dans : ' + ouDeces(dec), e.createdAt && 'Créée le ' + jhc(e.createdAt)].filter(Boolean).join(' ; ');
      ajouter(Object.assign(base(enr, s, e.orgUnit), { id: 'S' + enr, ty: 'supp', g: 1, t: heure(e.updatedAt), u: compte(e.updatedBy), cr: compte(e.createdBy), dc: dec ? 1 : 0, n: (conf1 ? 'Cas confirmé supprimé' : 'Alerte supprimée') + (dec ? ' (personne décédée)' : ''), d: detail }));
      if (!conf1 && !dec) muets.add('S' + enr);
    }
    // 2. Nouveaux dossiers (leurs fiches saisies en même temps ne sont pas listées une à une)
    for (const e of D) if (e.deleted !== true && e.createdAt >= depuis) {
      neufs.add(e.enrollment);
      ajouter(Object.assign(base(e.enrollment, { p: val(e.attributes, 'attribute', EPID), o: e.orgUnit }), { id: 'C' + e.enrollment, ty: 'cree', t: heure(e.createdAt), u: compte(e.createdBy), n: 'Nouvelle alerte' }));
    }
    // 3. Statut « confirmé », résultat positif, N° Epid et transferts : comparaison des deux relevés
    const dernier = {}; for (const v of V) if (v.programStage === LABO && (!dernier[v.enrollment] || v.updatedAt > dernier[v.enrollment].updatedAt)) dernier[v.enrollment] = v;
    if (P) for (const enr of Object.keys(S)) {
      const s = S[enr], p = P[enr], q = dernier[enr] || {}, quand = heure(q.updatedAt || maintenant), qui = compte(q.updatedBy);
      if (p && ((confirme(p) && !confirme(s)) || (confirme(p) && p.r && !s.r))) { // vérifié en relisant le dossier : une page mal lue ne doit pas alerter
        try { const x = await dhis2(c, 'api/tracker/enrollments/' + enr, { fields: 'enrollment,events[programStage,status,deleted,dataValues[dataElement,value]]' }, SECOURS); Object.assign(s, resumeLabo(x.events)); } catch (e) { s.c = p.c; s.r = p.r; }
      }
      const b = () => base(enr, s), j = maintenant.slice(0, 16);
      if (confirme(s) && !confirme(p)) ajouter(Object.assign(b(), { id: 'F' + enr + j, ty: 'modif', g: 1, t: quand, u: qui, n: 'Nouveau cas confirmé', d: s.r ? 'Résultat positif enregistré' : 'Attention : aucun résultat positif enregistré' }));
      if (!p) continue;
      if (confirme(p) && !confirme(s)) ajouter(Object.assign(b(), { id: 'G' + enr + j, ty: 'modif', g: 1, t: quand, u: qui, n: 'Classification « Cas confirmé » retirée', d: 'Classification actuelle : ' + (s.c ? montrer(CLASSE, s.c) : 'aucune') }));
      else if (confirme(p) && p.r && !s.r) ajouter(Object.assign(b(), { id: 'R' + enr + j, ty: 'modif', g: 1, t: quand, u: qui, n: 'Résultat positif retiré d’un cas confirmé' }));
      if (p.p !== s.p) ajouter(Object.assign(b(), { id: 'E' + enr + j, ty: 'modif', g: confirme(s) ? 1 : 0, t: heure(maintenant), n: 'N° Epid modifié', d: (p.p || 'vide') + ' → ' + (s.p || 'vide') }));
      for (const [k, titre] of [['w', 'transféré'], ['o', 'déplacé (unité d’enregistrement)']]) {
        if (!p[k] || !s[k] || p[k] === s[k]) continue;
        const x = lieu(p[k]), y = lieu(s[k]), zs = x.z !== y.z;
        ajouter(Object.assign(b(), { id: 'T' + k + enr + j, ty: 'depl', g: confirme(s) ? 1 : 0, t: heure(maintenant), z: x.z, a: x.a, z2: y.z, a2: y.a, n: (confirme(s) ? 'Cas confirmé ' : 'Dossier ') + titre + (zs ? ' vers une autre zone' : ''), d: lieuTxt(x) + ' → ' + lieuTxt(y) + ' (heure du constat)' }));
      }
    }
    // 3 bis. Décès retirés (fiche supprimée ou valeur effacée), le dossier existant toujours
    if (P && decesLus && avant.deces) for (const enr of Object.keys(S)) {
      const p = P[enr], s = S[enr]; if (!p || !p.m || ![...p.m].some((k) => !(s.m || '').includes(k))) continue;
      try { s.m = codesDeces(((await dhis2(c, 'api/tracker/enrollments/' + enr, { fields: 'enrollment,events[programStage,status,deleted,dataValues[dataElement,value]]' }, SECOURS)).events || []).filter((e) => e.deleted !== true)); } // relu : une page mal lue ne doit pas alerter
      catch (e) { s.m = p.m; continue; }
      const perdus = [...p.m].filter((k) => !s.m.includes(k)).join(''); if (!perdus) continue;
      const et = DECES.filter((x) => perdus.includes(x[0])).map((x) => x[1]), q = V.filter((v) => v.enrollment === enr && et.includes(v.programStage)).sort((x, y) => String(y.updatedAt).localeCompare(String(x.updatedAt)))[0] || {};
      ajouter(Object.assign(base(enr, s), { id: 'D' + enr + maintenant.slice(0, 16), ty: 'supp', g: 1, dc: 1, t: heure(q.updatedAt || maintenant), u: compte(q.updatedBy), n: (s.m ? 'Décès retiré d’une fiche' : 'Décès supprimé') + (confirme(s) || confirme(p) ? ' (cas confirmé)' : ''),
        d: 'Retiré de : ' + ouDeces(perdus) + (q.deleted === true ? ' (fiche supprimée)' : '') + ' ; ' + (s.m ? 'encore indiqué dans : ' + ouDeces(s.m) : 'plus aucune fiche n’indique le décès') }));
    }
    // 3 ter. Nouveaux décès (la première mention seulement)
    if (P && decesLus && avant.deces) for (const enr of Object.keys(S)) {
      const s = S[enr], p = P[enr]; if (!s.m || (p ? p.m : !neufs.has(enr))) continue;
      const et = DECES.filter((x) => s.m.includes(x[0])).map((x) => x[1]), q = V.filter((v) => v.enrollment === enr && v.deleted !== true && et.includes(v.programStage)).sort((x, y) => String(y.updatedAt).localeCompare(String(x.updatedAt)))[0] || {};
      ajouter(Object.assign(base(enr, s), { id: 'H' + enr + maintenant.slice(0, 16), ty: 'cree', g: 1, dc: 1, t: heure(q.updatedAt || maintenant), u: compte(q.updatedBy), n: 'Nouveau décès (' + (confirme(s) ? 'cas confirmé' : 'alerte') + ')', d: 'Indiqué dans : ' + ouDeces(s.m) }));
    }
    // 4. Fiches ajoutées, supprimées, modifiées
    let lus = 0, nonLus = 0; const fin = Date.now() + 4 * 60000;
    const historique = async (chemin, params) => {
      if (lus >= K.historiques || Date.now() > fin) { nonLus++; return null; }
      lus++;
      try { return ((await dhis2(c, chemin, Object.assign({ pageSize: 200 }, params), { jeter: true, essais: 2, delai: 30000 })).changeLogs || []).filter((x) => x.createdAt >= depuis); } catch (e) { nonLus++; return null; }
    };
    const detailler = (H) => { // une ligne par champ : première ancienne valeur → dernière nouvelle valeur
      const m = new Map();
      for (const h of H.slice().sort((a, b) => String(a.createdAt).localeCompare(String(b.createdAt)))) {
        const x = Object.values(h.change || {})[0] || {}, id = x.dataElement || x.attribute; if (!id) continue;
        if (!m.has(id)) m.set(id, { av: x.previousValue }); m.get(id).ap = x.currentValue;
      }
      const l = Array.from(m, ([id, x]) => (x.av || '') === (x.ap || '') ? null : ((CH[id] && CH[id].n) || 'Champ') + ' : ' + (montrable(id) ? montrer(id, x.av) + ' → ' + montrer(id, x.ap) : !x.av ? 'texte ajouté' : !x.ap ? 'texte effacé' : 'texte modifié')).filter(Boolean);
      return { ids: m, texte: l.slice(0, 6).join(' ; ') + (l.length > 6 ? ' ; et ' + (l.length - 6) + ' autre(s) champ(s)' : '') };
    };
    for (const v of V) {
      const enr = v.enrollment, s = etat(enr), nom = ET[v.programStage] || 'Fiche';
      if (supprimes.has(enr) || neufs.has(enr) || v.status === 'SCHEDULE') continue;
      const B = () => base(enr, s, s ? '' : v.orgUnit), lab = v.programStage === LABO ? [[RESULTAT, 'résultat'], [CLASSE, 'classification']].map(([id, n]) => { const x = val(v.dataValues, 'dataElement', id); return x && n + ' ' + montrer(id, x); }).filter(Boolean).join(', ') : '';
      if (v.deleted === true) { if (v.createdAt < depuis) ajouter(Object.assign(B(), { id: 'X' + v.event, ty: 'supp', t: heure(v.updatedAt), u: compte(v.updatedBy), n: 'Fiche supprimée : ' + nom, d: lab })); continue; }
      if (v.createdAt >= depuis) { ajouter(Object.assign(B(), { id: 'A' + v.event, ty: 'cree', t: heure(v.createdAt), u: compte(v.createdBy), n: 'Fiche ajoutée : ' + nom, d: lab })); continue; }
      const H = await historique('api/tracker/events/' + v.event + '/changeLogs', {});
      if (H && !H.length) continue; // réenregistrée sans changement de valeur
      const x = H ? detailler(H) : null; if (x && !x.texte) continue;
      const cg = x && x.ids.get(CONCLUSION), grave = confirme(s) && cg && cg.av && cg.av !== cg.ap;
      ajouter(Object.assign(B(), { id: 'M' + v.event + v.updatedAt, ty: 'modif', g: grave ? 1 : 0, t: heure(v.updatedAt), u: (H && H.length && compte(H.slice().sort((a, b) => String(b.createdAt).localeCompare(String(a.createdAt)))[0].createdBy)) || compte(v.updatedBy), n: grave ? 'Conclusion de l’alerte modifiée (cas confirmé)' : 'Fiche modifiée : ' + nom, d: x ? x.texte : 'Détail non lu' }));
    }
    // 5. Identité du patient (attributs)
    const parPersonne = {}; for (const enr of Object.keys(S)) parPersonne[S[enr].t] = enr;
    for (const t of T) {
      const enr = parPersonne[t.trackedEntity];
      if (t.deleted === true || !enr || neufs.has(enr) || t.createdAt >= depuis) continue;
      const H = await historique('api/tracker/trackedEntities/' + t.trackedEntity + '/changeLogs', { program: PG });
      if (!H || !H.length) continue;
      const x = detailler(H); if (!x.texte) continue;
      ajouter(Object.assign(base(enr, S[enr]), { id: 'I' + t.trackedEntity + t.updatedAt, ty: 'modif', t: heure(H.map((h) => h.createdAt).sort().pop()), u: compte(H[0].createdBy), n: 'Identification modifiée', d: x.texte }));
    }
    // 6. Contacts supprimés, et suppressions en masse
    if (avant && supprimes.size >= K.suppressions_masse) { // une ligne par aire de santé, avec les numéros d'alerte (N° Epid) ; chaque alerte garde aussi sa propre ligne
      const A = {}; for (const [enr, e] of supprimes) { const o = e.orgUnit || (P && P[enr] && P[enr].o) || ''; (A[o] = A[o] || []).push([enr, e]); }
      for (const o of Object.keys(A)) {
        const l = A[o], n = l.length, a = lieu(o), num = l.map(([enr]) => P && P[enr] && P[enr].p).filter(Boolean).sort(), us = Array.from(new Set(l.map(([, e]) => compte(e.updatedBy)).filter(Boolean)));
        ajouter({ id: 'N' + o + maintenant, ty: 'supp', g: 1, t: l.map(([, e]) => heure(e.updatedAt)).sort().pop(), z: a.z, a: a.a, u: us.slice(0, 3).join(', '), n: n + (n > 1 ? ' alertes supprimées' : ' alerte supprimée') + ' (suppression en masse)', d: supprimes.size + ' alertes supprimées en tout depuis le relevé précédent', al: num.length ? num : '', i: n - num.length });
      }
    }
    // Contacts : une ligne par jour, aire de santé et compte. DHIS2 ne fournit plus rien d'un contact supprimé :
    // son identifiant et le N° Epid du cas source sont donc retenus (chiffrés) tant qu'il existe. Jamais son nom.
    const anciensDC = avant && avant.deces_contacts, idsC = Object.assign({}, avant && avant.contacts), partis = new Set(); let DC = anciensDC || null;
    let R = Object.assign({}, avant && avant.contacts), complet = (avant && avant.contacts_complet) || '', depuisC = (avant && avant.depuis_contacts) || depuis;
    const ancienne = (x) => /^Ncontacts? supprimés?\d{4}-/.test(x.id || ''), vieilles = (avant ? avant.liste : []).filter(ancienne), refaites = new Set(); // lignes sans lieu (versions 45 et 46)
    // Contacts ajoutés, modifiés, déplacés et leurs fiches de suivi : regroupés par aire de santé et par compte, sauf les modifications peu nombreuses
    const suivreContacts = async (EC, lus, morts) => {
      const PEU = 15, jm = (t) => t.slice(8, 10) + '/' + t.slice(5, 7), pl = (n, a, b) => n + ' ' + (n > 1 ? b : a);
      const num = (enr) => { const x = (lus.find((e) => e.enrollment === enr) || {}).r || R[enr]; return x && x[0] ? [x[0], x[1] || ''] : null; };
      const grouper = (l, qui, quand, faire) => {
        const G = {}; for (const e of l) { const k = (e.orgUnit || '') + '|' + compte(e[qui]); (G[k] = G[k] || []).push(e); }
        for (const k of Object.keys(G)) { const g = G[k], a = lieu(g[0].orgUnit); ajouter(Object.assign({ z: a.z, a: a.a, u: compte(g[0][qui]), t: g.map((e) => heure(e[quand])).sort().pop() }, faire(g, k))); }
      };
      const numeros = (g) => { const l = Array.from(new Set(g.map((e) => e.enrollment))).map(num).filter(Boolean).sort((x, y) => x[0].localeCompare(y[0])); return l.length ? l : ''; };
      const distincts = (g) => new Set(g.map((e) => e.enrollment)).size;
      const jours = (g) => { const j = g.map((e) => String(e.occurredAt || '').slice(0, 10)).filter(Boolean).sort(); return j.length ? (j[0] === j[j.length - 1] ? 'jour de suivi : ' + jm(j[0]) : 'jours de suivi : ' + jm(j[0]) + ' au ' + jm(j[j.length - 1])) : ''; };
      const recent = EC.filter((e) => e.updatedAt >= depuisC && e.status !== 'SCHEDULE'), detailF = (g) => pl(distincts(g), 'contact', 'contacts') + ' ; ' + jours(g);
      const nouveauxC = lus.filter((e) => e.createdAt >= depuisC), deja = new Set(nouveauxC.map((e) => e.enrollment));
      grouper(nouveauxC, 'createdBy', 'createdAt', (g, k) => ({ id: 'KA' + k + maintenant, ty: 'cree', n: pl(g.length, 'nouveau contact', 'nouveaux contacts'), c: numeros(g) }));
      grouper(recent.filter((e) => e.deleted !== true && e.createdAt >= depuisC), 'createdBy', 'createdAt', (g, k) => ({ id: 'KF' + k + maintenant, ty: 'cree', n: pl(g.length, 'fiche de suivi de contact ajoutée', 'fiches de suivi de contacts ajoutées'), d: detailF(g) }));
      grouper(recent.filter((e) => e.deleted === true && !morts.has(e.enrollment)), 'updatedBy', 'updatedAt', (g, k) => ({ id: 'KX' + k + maintenant, ty: 'supp', g: 1, n: pl(g.length, 'fiche de suivi de contact supprimée', 'fiches de suivi de contacts supprimées'), d: detailF(g) + ' ; les contacts existent toujours', c: numeros(g) }));
      // Fiches modifiées
      const M = recent.filter((e) => e.deleted !== true && e.createdAt < depuisC);
      if (M.length > PEU) grouper(M, 'updatedBy', 'updatedAt', (g, k) => ({ id: 'KM' + k + maintenant, ty: 'modif', n: pl(g.length, 'fiche de suivi de contact réenregistrée', 'fiches de suivi de contacts réenregistrées'), d: detailF(g), c: numeros(g) }));
      else for (const e of M) {
        const H = await historique('api/tracker/events/' + e.event + '/changeLogs', {}); if (H && !H.length) continue;
        const x = H ? detailler(H) : null, a = lieu(e.orgUnit); if (x && !x.texte) continue;
        ajouter({ id: 'KM' + e.event + e.updatedAt, ty: 'modif', t: heure(e.updatedAt), z: a.z, a: a.a, u: (H && compte(H[0].createdBy)) || compte(e.updatedBy), n: 'Suivi d’un contact modifié (' + jm(String(e.occurredAt || '')) + ')', d: x ? x.texte : 'Détail non lu', c: numeros([e]) });
      }
      // Identification et lieu : comparaison avec le relevé précédent
      const chg = lus.filter((e) => !deja.has(e.enrollment) && R[e.enrollment] && R[e.enrollment].length > 2), I = chg.filter((e) => R[e.enrollment][2] !== e.r[2]);
      if (I.length > PEU) grouper(I, 'x', 'createdAt', (g, k) => ({ id: 'KI' + k + maintenant, ty: 'modif', t: heure(maintenant), n: 'Identification modifiée pour ' + pl(g.length, 'contact', 'contacts'), c: numeros(g) }));
      else for (const e of I) {
        const H = await historique('api/tracker/trackedEntities/' + e.te + '/changeLogs', { program: K.contacts }), x = H && H.length ? detailler(H) : null, a = lieu(e.orgUnit), av = R[e.enrollment][1], src = av !== e.r[1] && !(x && x.ids.has(EPID)) ? 'Cas source : ' + (av || 'vide') + ' → ' + (e.r[1] || 'vide') : '';
        ajouter({ id: 'KI' + e.enrollment + maintenant, ty: 'modif', t: H && H.length ? heure(H.map((h) => h.createdAt).sort().pop()) : heure(maintenant), z: a.z, a: a.a, u: H && H.length ? compte(H[0].createdBy) : '', n: 'Identification d’un contact modifiée', d: [x && x.texte, src].filter(Boolean).join(' ; ') || 'Détail non lu', c: numeros([e]) });
      }
      for (const [i, titre] of [[3, 'transféré'], [4, 'déplacé (unité d’enregistrement)']]) {
        const G = {}; for (const e of chg) { const p = R[e.enrollment][i], s = e.r[i]; if (p && s && p !== s) (G[p + '|' + s] = G[p + '|' + s] || []).push(e); }
        for (const k of Object.keys(G)) { const [p, s] = k.split('|'), x = lieu(p), y = lieu(s), n = G[k].length; ajouter({ id: 'KT' + i + k + maintenant, ty: 'depl', t: heure(maintenant), z: x.z, a: x.a, z2: y.z, a2: y.a, n: pl(n, 'contact', 'contacts') + ' ' + (n > 1 ? (i === 3 ? 'transférés' : 'déplacés (unité d’enregistrement)') : titre) + (x.z !== y.z ? ' vers une autre zone' : ''), d: lieuTxt(x) + ' → ' + lieuTxt(y) + ' (heure du constat)', c: numeros(G[k]) }); }
      }
    };
    try {
      const bornes = vieilles.map((x) => new Date(ms(x.id.slice(x.id.search(/\d{4}-/))) - 864e5).toISOString().slice(0, 23)), des = bornes.concat(depuisC).sort()[0];
      const X = (await pages(c, 'api/tracker/enrollments', { program: K.contacts, includeDeleted: 'true', updatedAfter: des, fields: 'enrollment,orgUnit,deleted,createdAt,updatedAt,createdBy[username],updatedBy[username]' }, ['enrollments'])).filter((e) => e.deleted === true);
      // Fiches de suivi journalier créées, modifiées ou supprimées
      const EC = await pages(c, 'api/tracker/events', { program: K.contacts, programStage: K.suivi_contacts, includeDeleted: 'true', updatedAfter: des, fields: 'event,enrollment,orgUnit,status,deleted,occurredAt,createdAt,updatedAt,createdBy[username],updatedBy[username]' }, ['events']);
      const fichesPerdues = {}; for (const e of EC) if (e.deleted === true) fichesPerdues[e.enrollment] = (fichesPerdues[e.enrollment] || 0) + 1;
      // Mémoire des identifiants : relue en entier une fois par jour, complétée à chaque publication
      const entier = !complet || Object.values(R).some((x) => x.length < 5) || ms(maintenant) - ms(complet) > 20 * 36e5, champsC = 'trackedEntity,attributes[attribute,value],programOwners[orgUnit,program],enrollments[enrollment,program,orgUnit,deleted,createdAt,createdBy[username]]';
      const lus = []; // une ligne par inscription : numéro, cas source, empreinte de l'identification (aucune valeur retenue), unité responsable, unité d'inscription
      for (const t of await pages(c, 'api/tracker/trackedEntities', Object.assign({ program: K.contacts, fields: champsC }, entier ? {} : { updatedAfter: depuisC }), ['trackedEntities'])) for (const e of t.enrollments || []) if (e.program === K.contacts && e.deleted !== true) lus.push({ enrollment: e.enrollment, te: t.trackedEntity, createdAt: e.createdAt, createdBy: e.createdBy, orgUnit: e.orgUnit,
        r: [val(t.attributes, 'attribute', K.contact_id), val(t.attributes, 'attribute', EPID), crypto.createHash('sha256').update((t.attributes || []).map((x) => x.attribute + '=' + x.value).sort().join('|')).digest('base64').slice(0, 12), ((t.programOwners || []).find((o) => o.program === K.contacts) || {}).orgUnit || '', e.orgUnit || ''] });
      await suivreContacts(EC, lus, new Set(X.map((e) => e.enrollment)));
      for (const e of lus) R[e.enrollment] = e.r;
      const G = {}; for (const e of X) { const k = [heure(e.updatedAt).slice(0, 10), e.orgUnit, compte(e.updatedBy)].join('|'); (G[k] = G[k] || []).push(e); }
      const jm = (t) => t.slice(8, 10) + '/' + t.slice(5, 7), hm = (t) => t.slice(11, 13) + 'h' + t.slice(14, 16);
      for (const k of Object.keys(G)) {
        const l = G[k], t = l.map((e) => heure(e.updatedAt)).sort(), cr = l.map((e) => heure(e.createdAt)).sort(), a = lieu(l[0].orgUnit), neuf = l.some((e) => e.updatedAt >= depuisC), n = l.length;
        const j1 = cr[0], j2 = cr[n - 1], memeJour = j1.slice(0, 10) === j2.slice(0, 10);
        const o = { id: 'K' + k + t[n - 1], ty: 'supp', g: 1, t: t[n - 1], z: a.z, a: a.a, u: compte(l[0].updatedBy), cr: Array.from(new Set(l.map((e) => compte(e.createdBy)).filter(Boolean))).slice(0, 3).join(', '), n: n + (n > 1 ? ' contacts supprimés' : ' contact supprimé'),
          d: (n > 1 ? (hm(t[0]) === hm(t[n - 1]) ? 'Supprimés à ' + hm(t[0]) : 'Supprimés entre ' + hm(t[0]) + ' et ' + hm(t[n - 1])) + ' ; créés ' : 'Créé ') + (memeJour ? 'le ' + jm(j1) : 'entre le ' + jm(j1) + ' et le ' + jm(j2)) };
        const fp = l.reduce((z, e) => z + (fichesPerdues[e.enrollment] || 0), 0); if (fp) o.d += ' ; avec ' + fp + (fp > 1 ? ' fiches de suivi' : ' fiche de suivi');
        const dcd = l.filter((e) => avant && avant.deces_contacts && avant.deces_contacts[e.enrollment]).length; if (dcd) o.d += n > 1 ? ' ; dont ' + dcd + ' noté' + (dcd > 1 ? 's' : '') + ' décédé' + (dcd > 1 ? 's' : '') : ' ; noté décédé dans son suivi';
        const connus = l.map((e) => R[e.enrollment] && R[e.enrollment].slice(0, 2).concat(heure(e.updatedAt), heure(e.createdAt))).filter(Boolean).sort((x, y) => x[0].localeCompare(y[0]));
        if (connus.length) o.c = connus; o.i = n - connus.length; // o.i : contacts jamais vus par un relevé
        if (!neuf) refaites.add(o.id);
        ajouter(o);
      }
      for (const e of X) { delete R[e.enrollment]; partis.add(e.enrollment); }
      if (entier) { const la = new Set(lus.map((e) => e.enrollment)); if (la.size >= 0.9 * Object.keys(R).length) { for (const k of Object.keys(R)) if (!la.has(k)) delete R[k]; complet = maintenant; } }
      depuisC = maintenant;
      if (avant && vieilles.length) avant.liste = avant.liste.filter((x) => !ancienne(x)); // remplacées par les lignes détaillées ci-dessus
    } catch (e) { log('  (suppressions de contacts non vérifiées)'); }
    // 7. Décès de contacts : raison « Décédé(e) » dans le suivi journalier, retirée alors que le contact existe toujours
    try {
      const ici = {}; for (const e of await pages(c, 'api/tracker/events', { program: K.contacts, programStage: K.suivi_contacts, filter: K.raison_non_vu + ':in:DCD', fields: 'enrollment,orgUnit,deleted' }, ['events'])) if (e.deleted !== true) ici[e.enrollment] = e.orgUnit;
      const manquants = anciensDC ? Object.keys(anciensDC).filter((k) => !ici[k] && !partis.has(k)) : []; let H = null;
      for (const enr of manquants) {
        let x; try { x = await dhis2(c, 'api/tracker/enrollments/' + enr, { fields: 'enrollment,orgUnit,events[deleted,dataValues[dataElement,value]]' }, SECOURS); } catch (e) { if (!/répondu 404/.test(e.message)) ici[enr] = anciensDC[enr]; continue; } // contact supprimé : déjà signalé plus haut
        if ((x.events || []).some((e) => e.deleted !== true && val(e.dataValues, 'dataElement', K.raison_non_vu) === 'DCD')) { ici[enr] = anciensDC[enr]; continue; }
        if (!H) { try { H = await pages(c, 'api/tracker/events', { program: K.contacts, programStage: K.suivi_contacts, includeDeleted: 'true', updatedAfter: depuis, fields: 'enrollment,deleted,updatedAt,updatedBy[username],dataValues[dataElement,value]' }, ['events']); } catch (e) { H = []; } }
        const l = H.filter((e) => e.enrollment === enr).sort((p, q) => String(q.updatedAt).localeCompare(String(p.updatedAt))), q = l.find((e) => e.deleted === true && val(e.dataValues, 'dataElement', K.raison_non_vu) === 'DCD') || l[0] || {}, a = lieu(x.orgUnit || anciensDC[enr]), i = R[enr] || idsC[enr];
        ajouter({ id: 'Q' + enr + maintenant.slice(0, 16), ty: 'supp', g: 1, dc: 1, t: heure(q.updatedAt || maintenant), z: a.z, a: a.a, u: compte(q.updatedBy), n: 'Décès retiré du suivi d’un contact', c: i ? [i.slice(0, 2)] : '', d: 'Raison « Décédé(e) » retirée du suivi journalier' + (q.deleted === true ? ' (fiche supprimée)' : '') + ' ; le contact existe toujours' });
      }
      if (anciensDC) for (const enr of Object.keys(ici)) if (!anciensDC[enr]) {
        const a = lieu(ici[enr]), i = R[enr]; ajouter({ id: 'QN' + enr + maintenant.slice(0, 16), ty: 'cree', g: 1, dc: 1, t: heure(maintenant), z: a.z, a: a.a, n: 'Nouveau décès (contact)', c: i ? [i.slice(0, 2)] : '', d: 'Raison « Décédé(e) » notée dans le suivi journalier (heure du constat)' });
      }
      DC = ici;
    } catch (e) { log('  (décès de contacts non vérifiés)'); }

    const limite = heure(new Date(ms(maintenant) - K.jours * 864e5).toISOString().slice(0, 23));
    let liste = L.concat(avant ? avant.liste : []).filter((x) => x.g || x.t >= limite).sort((a, b) => String(b.t).localeCompare(String(a.t)));
    let n = 0; liste = liste.filter((x) => x.g || ++n <= K.max);
    // Au premier relevé, rien n'est envoyé : la liste sert de point de départ
    const attente = (avant ? avant.attente || [] : []).concat(avant ? L.filter((x) => !refaites.has(x.id) && !(muets.has(x.id) && supprimes.size >= K.suppressions_masse)) : []).slice(-3000);
    return { etat: { v: 1, depuis: maintenant, contacts: R, deces_contacts: DC || undefined, contacts_complet: complet, depuis_contacts: depuisC, deces: decesLus || (avant && avant.deces) ? 1 : 0, debut: avant ? avant.debut : heure(depuis), dossiers: S, liste, attente, bienvenue: avant ? avant.bienvenue : undefined }, neufs: L.filter((x) => !refaites.has(x.id)).length, graves: L.filter((x) => x.g && !refaites.has(x.id)).length, premier: !avant, nonLus, heure: heure(maintenant) };
  }

  /* ---------- E-mail : le message contient le N° Epid et le lieu, jamais le nom d'un patient ni d'un utilisateur ---------- */
  const jh = (t) => t.slice(8, 10) + '/' + t.slice(5, 7) + ' à ' + t.slice(11, 13) + 'h' + t.slice(14, 16);
  function message(l, adresse) {
    const tri = (x, y) => String(y.t).localeCompare(String(x.t)), G = l.filter((x) => x.g).sort(tri), A = l.filter((x) => !x.g).sort(tri), ng = G.length, na = A.length;
    const ou = (x) => [x.p || (x.e ? 'N° Epid inconnu' : ''), x.z || x.a ? lieuTxt(x) : ''].filter(Boolean).join(' · ');
    // Changements courants : noms des champs seulement (valeurs dans l'application) ; nouvelles alertes et fiches ajoutées comptées par zone
    const champs = (d) => String(d || '').split(' ; ').map((x) => x.split(' : ')[0]).join(', ');
    const seuls = A.filter((x) => !(x.ty === 'cree' && x.e)), T = {};
    for (const x of A) if (x.ty === 'cree' && x.e) { const k = x.n; (T[k] = T[k] || {})[x.z || 'zone inconnue'] = ((T[k] || {})[x.z || 'zone inconnue'] || 0) + 1; }
    const ligne = (x) => '- ' + x.n + (ou(x) ? ' · ' + ou(x) : '') + (x.d ? (x.e && x.ty === 'modif' && x.n !== 'N° Epid modifié') || /^(Suivi|Identification) d’un contact/.test(x.n) ? ' · champs : ' + champs(x.d) : ' · ' + x.d : '') + ' · ' + jh(x.t);
    const tete = ng ? ng + (ng > 1 ? ' changements importants' : ' changement important') : '', suite = na ? na + (ng ? (na > 1 ? ' autres' : ' autre') : na > 1 ? ' changements' : ' changement') : '';
    return {
      sujet: 'Suivi MVE : ' + (l.length === 1 ? l[0].n.replace(/^[A-Z](?=[a-zé])/, (c) => c.toLowerCase()) : [tete, suite].filter(Boolean).join(' et ')) + ' dans DHIS2',
      texte: ['Bonjour,', ''].concat(ng ? ['IMPORTANTS (' + ng + ')', ''] : [], ...G.slice(0, 40).map((x) => ['- ' + x.n].concat(ou(x) ? ['  ' + ou(x)] : [], x.d ? ['  ' + x.d] : [], ['  ' + jh(x.t), ''])), ng > 40 ? ['… et ' + (ng - 40) + ' autres.', ''] : [],
        na ? [(ng ? 'AUTRES CHANGEMENTS (' : 'CHANGEMENTS (') + na + ')', ''] : [], Object.keys(T).map((k) => { const n = Object.values(T[k]).reduce((x, y) => x + y, 0); return '- ' + k + ' : ' + n + ' (' + Object.keys(T[k]).sort((x, y) => T[k][y] - T[k][x]).map((z) => z + ' ' + T[k][z]).join(', ') + ')'; }),
        seuls.slice(0, 60).map(ligne), seuls.length > 60 ? ['… et ' + (seuls.length - 60) + ' autres.'] : [], na ? [''] : [],
        ['Valeurs, numéros et comptes utilisateurs : onglet « Fiches » › « Changements ».', adresse || '', '', 'Message automatique de Suivi MVE. Contrôle à chaque publication, toutes les 15 minutes environ ; un seul e-mail par publication.']).join('\n')
    };
  }
  const bienvenue = (adresse) => ({ sujet: 'Suivi MVE : alertes par e-mail activées', texte: ['Bonjour,', '', 'Les alertes par e-mail de Suivi MVE sont actives. À chaque publication, un seul message regroupe tout ce qui a été ajouté, modifié, déplacé ou supprimé dans DHIS2 (alertes, cas confirmés, contacts et décès), les changements importants en premier.', '', 'Le détail est dans l’onglet « Fiches » › « Changements ».', adresse || ''].join('\n') });

  function envoyer(M, m) {
    const dest = String(M.destinataires || M.utilisateur).split(/[,;\s]+/).filter(Boolean), b64 = (t) => Buffer.from(t, 'utf8').toString('base64');
    for (const a of dest.concat(M.utilisateur)) if (!/^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+$/.test(a)) return Promise.reject(new Error('adresse e-mail invalide dans les secrets'));
    return new Promise((ok, non) => {
      const hote = M.serveur || 'smtp.gmail.com', s = tls.connect(Object.assign({ host: hote, port: M.port || 465, servername: hote }, M.tls || {}));
      let tampon = '', attend = null; const file = [];
      const echec = (e) => { s.destroy(); non(e instanceof Error ? e : new Error(e)); };
      s.setEncoding('utf8'); s.setTimeout(30000, () => echec('serveur e-mail sans réponse')); s.on('error', echec);
      s.on('close', () => non(new Error('connexion e-mail interrompue')));
      s.on('data', (d) => {
        tampon += d; let i;
        while ((i = tampon.indexOf('\n')) >= 0) { const l = tampon.slice(0, i).trim(); tampon = tampon.slice(i + 1); if (/^\d{3}( |$)/.test(l)) { if (attend) { const f = attend; attend = null; f(l); } else file.push(l); } }
      });
      const lire = () => (file.length ? Promise.resolve(file.shift()) : new Promise((r) => { attend = r; }));
      const dire = async (t, code, quoi) => { if (t !== null) s.write(t + '\r\n'); const l = await lire(); if (!l.startsWith(code)) throw new Error(quoi === 'connexion' ? 'identifiants e-mail refusés (utilisez un mot de passe d’application Google)' : 'e-mail refusé à l’étape ' + quoi + ' (code ' + l.slice(0, 3) + ')'); };
      (async () => {
        await dire(null, '220', 'accueil'); await dire('EHLO suivi-mve', '250', 'présentation');
        await dire('AUTH PLAIN ' + b64('\0' + M.utilisateur + '\0' + String(M.mot_de_passe).replace(/\s+/g, '')), '235', 'connexion');
        await dire('MAIL FROM:<' + M.utilisateur + '>', '250', 'expéditeur');
        for (const a of dest) await dire('RCPT TO:<' + a + '>', '25', 'destinataire');
        await dire('DATA', '354', 'contenu');
        const mots = []; let t = Buffer.from(m.sujet, 'utf8'); // sujet encodé par morceaux, sans couper un caractère
        while (t.length) { let n = Math.min(42, t.length); while (n < t.length && (t[n] & 0xc0) === 0x80) n--; mots.push('=?UTF-8?B?' + t.subarray(0, n).toString('base64') + '?='); t = t.subarray(n); }
        await dire(['From: Suivi MVE <' + M.utilisateur + '>', 'To: ' + dest.map((a) => '<' + a + '>').join(', '), 'Subject: ' + mots.join('\r\n '), 'Date: ' + new Date().toUTCString().replace('GMT', '+0000'), 'Message-ID: <' + crypto.randomUUID() + '@suivi-mve>', 'Auto-Submitted: auto-generated', 'MIME-Version: 1.0', 'Content-Type: text/plain; charset=UTF-8', 'Content-Transfer-Encoding: base64', '', b64(m.texte).replace(/(.{76})/g, '$1\r\n'), '.'].join('\r\n'), '250', 'envoi');
        s.removeAllListeners('close'); s.end('QUIT\r\n'); ok();
      })().catch(echec);
    });
  }

  /* Étape complète. Renvoie { fichier, publies } ; un échec garde le relevé précédent et ne bloque pas la publication. */
  async function etape(c, adresse) {
    if ((c.changements || {}).desactive) return {};
    let brut = null, r;
    // Relevé illisible sur GitHub : ne rien publier, sinon l'historique serait effacé (la publication remplace tout le site)
    try { brut = await lireEtatPublie(c); } catch (e) { const x = new Error('Relevé des changements non lu sur GitHub (' + (e.message || e) + '). Rien n’est publié, pour ne pas perdre l’historique : relancez, ou attendez la prochaine publication.'); x.arret = true; throw x; }
    try { r = await suivre(c, brut); }
    catch (e) { log('  ⚠ Changements non relevés (' + String(e.message || e).replace(/\S+@\S+/g, '…') + ') : ils le seront à la prochaine publication.'); return { fichier: brut && { nom: FICHIER, data: brut } }; }
    const E = r.etat, M = c.mail;
    log('✓ Changements dans DHIS2 : ' + (r.premier ? 'premier relevé, ' : '') + r.neufs + (r.neufs > 1 ? ' nouveaux' : ' nouveau') + ', dont ' + r.graves + (r.graves > 1 ? ' importants' : ' important') + (r.nonLus ? ' (' + r.nonLus + ' sans détail)' : ''));
    if (outils.test) log('  (mode test : aucun e-mail envoyé)');
    else if (M && M.utilisateur && M.mot_de_passe) {
      try {
        if (!E.bienvenue) { await envoyer(M, bienvenue(adresse)); E.bienvenue = 1; log('✓ E-mail de confirmation envoyé : les alertes sont actives'); }
        if (E.attente.length) { const n = E.attente.length; await envoyer(M, message(E.attente, adresse)); E.attente = []; log('✓ E-mail d’alerte envoyé (' + n + ')'); }
      } catch (e) { log('  ⚠ E-mail non envoyé (' + (e.message || e) + ') : nouvel essai à la prochaine publication.'); }
    } else if (E.attente.length) log('  (' + E.attente.length + ' alerte(s) par e-mail en attente : l’envoi se fait depuis GitHub, avec les secrets MVE_MAIL_…)');
    return { fichier: { nom: FICHIER, data: chiffrerEtat(E, c.mot_de_passe) }, publies: { debut: E.debut, le: r.heure, jours: Object.assign({}, DEFAUT, c.changements || {}).jours, liste: E.liste.map((x) => { const y = Object.assign({}, x); delete y.id; return y; }) } };
  }
  return { etape, suivre, envoyer, message, bienvenue, chiffrerEtat, dechiffrerEtat };
};
