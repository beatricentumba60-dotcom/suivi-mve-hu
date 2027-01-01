#!/usr/bin/env node
/* =====================================================================
   Suivi MVE – publication des données pour les téléphones
   ---------------------------------------------------------------------
   1. Lit la feuille « Données » du classeur Excel actualisé.
   2. Garde seulement les colonnes utiles au tableau de bord (sans l'ID
      de l'alerte), compresse et CHIFFRE le tout (AES-256-GCM, clé tirée
      du mot de passe d'équipe par PBKDF2-SHA256, 600 000 itérations).
   3. Publie l'application + le fichier chiffré « donnees.enc » sur le
      site Netlify. Les téléphones le récupèrent à l'ouverture.

   Utilisation :  node publier.js            (publication)
                  node publier.js --config   (refaire la configuration)
                  node publier.js --test     (prépare sans publier)
   Nécessite Node.js 18 ou plus récent. Aucune autre installation.
   ===================================================================== */
'use strict';
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');
const crypto = require('crypto');
const readline = require('readline');

const ICI = __dirname;
const SITE = path.join(ICI, '..', 'site');
const CONFIG = path.join(ICI, 'config.json');
const XLSX = require(path.join(SITE, 'xlsx.mini.min.js'));
const ITERATIONS = 600000;
const CODES = require('./codes-fiches.js'); // codes d'accès à l'onglet « Fiches »

// Colonnes transmises aux téléphones (celles qu'utilise le tableau de bord)
const COLONNES = ['Date notification', 'Date début symptômes', 'Zone de santé', 'Aire de santé', 'Sexe',
  'Âge (ans)', 'Âge (mois)', 'Nature alerte', 'Conclusion alerte', 'Classification finale', 'Statut final',
  'Date décès', 'Statut avant admission', 'Contact avec malade Ebola', 'Date prélèvement', 'Date analyse labo',
  'Date admission CTE', 'Date sortie CTE', 'Vacciné MVE', 'Extrait le', 'Allaite', 'Enceinte', 'Cas confirmés', 'Profession',
  'Décès confirmés (DHIS2)', 'Non cas (DHIS2)', 'ID alerte', 'Zone du cas confirmé', 'Aire du cas confirmé',
  'Fiches labo reçues', 'Fiches labo analysées']; // v60 : nombre de fiches du laboratoire par alerte (vide si les dossiers n'ont pas été lus en direct)
COLONNES.push('Lieu du décès', 'Prise en charge saisie', 'Décès communautaires confirmés (DHIS2)'); // v61 : lieu des décès confirmés (même condition)
COLONNES.push('Date confirmation labo'); // v66 : première analyse positive (même condition)

const args = process.argv.slice(2);
const MODE_TEST = args.includes('--test');

function norm(s) {
  return String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toLowerCase();
}
function log(m) { console.log(m); }
function stop(m) { console.error('\n✗ ' + m + '\n'); process.exit(1); }

/* ---------- Questions dans la console ---------- */
function ask(q, { hidden = false } = {}) {
  return new Promise((resolve) => {
    const rl = readline.createInterface({ input: process.stdin, output: process.stdout, terminal: true });
    if (hidden) {
      rl._writeToOutput = function (s) { if (s.includes(q)) rl.output.write(s); else rl.output.write('*'); };
    }
    rl.question(q, (a) => { rl.close(); if (hidden) process.stdout.write('\n'); resolve(a.trim()); });
  });
}

/* ---------- Netlify (API publique, jeton personnel) ---------- */
async function netlify(token, method, url, body, type) {
  const res = await fetch('https://api.netlify.com/api/v1' + url, {
    method,
    headers: Object.assign({ Authorization: 'Bearer ' + token }, type ? { 'Content-Type': type } : {}),
    body
  });
  const text = await res.text();
  let json = null; try { json = JSON.parse(text); } catch (e) { /* réponse non JSON */ }
  if (!res.ok) {
    const msg = (json && (json.message || json.errors && JSON.stringify(json.errors))) || text.slice(0, 200);
    const e = new Error('Netlify a répondu ' + res.status + ' : ' + msg); e.status = res.status; throw e;
  }
  return json;
}

/* ---------- GitHub Pages (API REST, jeton personnel « fine-grained ») ---------- */
async function github(token, method, url, body) {
  // Connexion parfois instable : jusqu'à 5 essais (coupure réseau, délai dépassé ou erreur 5xx de GitHub)
  let res;
  for (let essai = 1; ; essai++) {
    try {
      res = await fetch('https://api.github.com' + url, {
        method,
        headers: { Authorization: 'Bearer ' + token, Accept: 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28',
          'User-Agent': 'suivi-mve-publier', ...(body ? { 'Content-Type': 'application/json' } : {}) },
        body: body ? JSON.stringify(body) : undefined,
        signal: AbortSignal.timeout(300000)
      });
      if (res.status < 500 || essai >= 5) break;
    } catch (e) {
      if (essai >= 5) {
        const err = new Error('Pas de connexion Internet (ou accès à api.github.com bloqué) après 5 essais' + (e.cause && e.cause.code ? ' (' + e.cause.code + ')' : e.name === 'TimeoutError' ? ' (délai dépassé)' : '') + '. Réessayez plus tard.');
        err.reseau = true; throw err;
      }
    }
    if (essai === 1) log('  (connexion à GitHub instable : nouvel essai…)');
    await new Promise((r) => setTimeout(r, 4000 * essai));
  }
  const text = await res.text();
  let json = null; try { json = JSON.parse(text); } catch (e) { /* réponse non JSON */ }
  if (!res.ok) {
    const e = new Error('GitHub a répondu ' + res.status + ' : ' + ((json && json.message) || text.slice(0, 200))); e.status = res.status; throw e;
  }
  return json;
}
function adresseGithub(depot) {
  const [compte, nom] = depot.split('/');
  return nom.toLowerCase() === compte.toLowerCase() + '.github.io'
    ? 'https://' + nom.toLowerCase() + '/'
    : 'https://' + compte.toLowerCase() + '.github.io/' + nom + '/';
}
// Remplace tout le contenu de la branche par les fichiers fournis, sans garder d'historique
// (commit « orphelin » poussé en force) : les anciennes données chiffrées ne restent pas dans le dépôt.
async function publierGithub(c, fichiers, publie, opts = {}) {
  const d = '/repos/' + c.github_depot, b = c.github_branche || 'main';
  const tous = opts.sansNojekyll ? fichiers : fichiers.concat([{ nom: '.nojekyll', data: Buffer.alloc(0) }]);
  const arbre = [];
  for (const f of tous) {
    const blob = await github(c.github_jeton, 'POST', d + '/git/blobs', { content: f.data.toString('base64'), encoding: 'base64' });
    arbre.push({ path: f.nom, mode: '100644', type: 'blob', sha: blob.sha });
  }
  const tree = await github(c.github_jeton, 'POST', d + '/git/trees', { tree: arbre });
  const commit = await github(c.github_jeton, 'POST', d + '/git/commits', { message: opts.message || ('Publication du ' + publie), tree: tree.sha, parents: [] });
  try {
    await github(c.github_jeton, 'PATCH', d + '/git/refs/heads/' + b, { sha: commit.sha, force: true });
  } catch (e) {
    if (!(e.status === 404 || (e.status === 422 && /not exist|not found/i.test(e.message)))) throw e;
    await github(c.github_jeton, 'POST', d + '/git/refs', { ref: 'refs/heads/' + b, sha: commit.sha }); // branche encore absente
  }
  if (c.sansAttente) return 'ok';
  // Attente de la mise en ligne (facultatif : nécessite l'autorisation « Pages » du jeton)
  for (let i = 0; i < 40; i++) {
    await new Promise((r) => setTimeout(r, 3000));
    let s;
    try { s = await github(c.github_jeton, 'GET', d + '/pages/builds/latest'); } catch (e) { return 'inconnu'; }
    if (s && s.commit === commit.sha && s.status === 'built') return 'ok';
    if (s && s.commit === commit.sha && s.status === 'errored') return 'erreur';
  }
  return 'en cours';
}
async function activerPages(c) {
  const d = '/repos/' + c.github_depot, b = c.github_branche || 'main';
  try {
    const p = await github(c.github_jeton, 'GET', d + '/pages');
    if (p.source && (p.source.branch !== b || p.source.path !== '/')) await github(c.github_jeton, 'PUT', d + '/pages', { source: { branch: b, path: '/' } });
    return true;
  } catch (e) {
    if (e.status !== 404) return false;
  }
  try { await github(c.github_jeton, 'POST', d + '/pages', { source: { branch: b, path: '/' } }); return true; } catch (e) { return false; }
}

/* ---------- Configuration guidée (première utilisation) ---------- */
async function configurer(ancien) {
  const c = Object.assign({}, ancien);
  log('\n=== Configuration de la publication Suivi MVE ===\n');
  log('D’où viennent les données ?');
  log('  1 = directement de DHIS2 (recommandé : pas besoin d’Excel)');
  log('  2 = du classeur Excel actualisé à la main');
  const choix = await ask('Votre choix' + (c.source ? ' [' + (c.source === 'excel' ? '2' : '1') + ']' : ' [1]') + ' : ');
  c.source = choix === '2' ? 'excel' : choix === '1' ? 'dhis2' : (c.source || 'dhis2');

  if (c.source === 'excel') {
    let f = await ask('\nChemin complet du classeur Excel actualisé' + (c.classeur ? ' [' + c.classeur + ']' : '') + ' :\n> ');
    f = f.replace(/^"|"$/g, '') || c.classeur;
    if (!f || !fs.existsSync(f)) stop('Fichier introuvable : ' + f);
    c.classeur = f;
    let fq = await ask('\nChemin du classeur « Qualité des données » (facultatif, Entrée pour ignorer)' + (c.classeur_qualite ? ' [' + c.classeur_qualite + ']' : '') + ' :\n> ');
    fq = fq.replace(/^"|"$/g, '') || c.classeur_qualite || '';
    if (fq && !fs.existsSync(fq)) stop('Fichier introuvable : ' + fq);
    c.classeur_qualite = fq || undefined;
  } else {
    c.dhis2_url = c.dhis2_url || 'https://ezd.snisrdc.com/dhis/';
    c.programme = c.programme || 'wDFB7FFlYQM';
    c.date_debut = c.date_debut || '2026-05-01';
    log('\nServeur DHIS2 : ' + c.dhis2_url + '  (programme ' + c.programme + ', alertes depuis le ' + c.date_debut + ')');
    log('Ce sont les réglages de la requête Power Query du classeur. Pour les changer, modifiez config.json.');
    const u = await ask('Nom d’utilisateur SNIS (le même que dans Excel)' + (c.dhis2_utilisateur ? ' [' + c.dhis2_utilisateur + ']' : '') + ' :\n> ');
    c.dhis2_utilisateur = u || c.dhis2_utilisateur;
    const p = await ask('Mot de passe SNIS' + (c.dhis2_mot_de_passe ? ' [laisser vide pour garder l’actuel]' : '') + ' :\n> ', { hidden: true });
    c.dhis2_mot_de_passe = p || c.dhis2_mot_de_passe;
    if (!c.dhis2_utilisateur || !c.dhis2_mot_de_passe) stop('L’identifiant et le mot de passe SNIS sont nécessaires.');
    log('Vérification de la connexion à DHIS2…');
    const moi = await dhis2(c, 'api/me.json', { fields: 'name,username' });
    log('✓ Connecté à DHIS2 en tant que ' + (moi.name || moi.username));
  }

  log('\nOù publier l’application ?');
  log('  1 = GitHub Pages (gratuit, recommandé : pas de limite de crédits par publication)');
  log('  2 = Netlify (le plan gratuit bloque les publications après environ 20 par mois)');
  const h = await ask('Votre choix' + (c.hebergeur ? ' [' + (c.hebergeur === 'netlify' ? '2' : '1') + ']' : ' [1]') + ' : ');
  c.hebergeur = h === '2' ? 'netlify' : h === '1' ? 'github' : (c.hebergeur || 'github');

  if (c.hebergeur === 'github') {
    log('\nAvant de continuer (voir LISEZ-MOI, section A bis) :');
    log('  - un dépôt PUBLIC sur github.com, par exemple « suivi-mve-hu », créé avec « Add a README file » ;');
    log('  - un jeton « fine-grained » limité à ce dépôt, avec les autorisations');
    log('    Contents : Read and write  et  Pages : Read and write.');
    let dep = await ask('Dépôt GitHub (compte/nom-du-depot)' + (c.github_depot ? ' [' + c.github_depot + ']' : '') + ' :\n> ');
    dep = (dep || c.github_depot || '').trim().replace(/^https?:\/\/github\.com\//i, '').replace(/\.git$|\/$/g, '');
    if (!/^[\w.-]+\/[\w.-]+$/.test(dep)) stop('Dépôt invalide : écrivez compte/nom-du-depot, par exemple adam-mve/suivi-mve-hu.');
    c.github_depot = dep;
    const gt = await ask('Jeton GitHub' + (c.github_jeton ? ' [laisser vide pour garder l’actuel]' : '') + ' :\n> ', { hidden: true });
    c.github_jeton = gt || c.github_jeton;
    if (!c.github_jeton) stop('Le jeton GitHub est nécessaire.');
    c.github_branche = c.github_branche || 'main';
    let r;
    try { r = await github(c.github_jeton, 'GET', '/repos/' + c.github_depot); } catch (e) {
      if (e.status === 401) stop('Jeton GitHub refusé. Vérifiez-le puis relancez « node publier.js --config ».');
      if (e.status === 404) stop('Dépôt « ' + c.github_depot + ' » introuvable, ou le jeton n’y a pas accès.');
      throw e;
    }
    if (r.private) stop('Le dépôt est privé : GitHub Pages gratuit exige un dépôt public (les données publiées restent chiffrées).');
    if (r.permissions && !r.permissions.push) stop('Le jeton ne peut pas écrire dans ce dépôt : donnez-lui « Contents : Read and write ».');
    c.adresse = adresseGithub(c.github_depot);
    log('✓ Dépôt GitHub accessible. Adresse de l’application : ' + c.adresse);
  } else {
  log('\nJeton Netlify : sur netlify.com, menu de votre compte › User settings › Applications ›');
  log('Personal access tokens › New access token. Copiez-le ici (il reste sur cet ordinateur).');
  const t = await ask('Jeton Netlify' + (c.jeton ? ' [laisser vide pour garder l’actuel]' : '') + ' :\n> ', { hidden: true });
  c.jeton = t || c.jeton;
  if (!c.jeton) stop('Le jeton Netlify est nécessaire.');
  }

  if (c.hebergeur === 'netlify' && !c.site_id) {
    for (;;) {
      const nom = (await ask('\nNom souhaité pour le site (lettres, chiffres, tirets), par ex. suivi-mve-hu :\n> ')).toLowerCase();
      try {
        const site = await netlify(c.jeton, 'POST', '/sites', JSON.stringify(nom ? { name: nom } : {}), 'application/json');
        c.site_id = site.id; c.adresse = site.ssl_url || site.url;
        log('✓ Site créé : ' + c.adresse);
        break;
      } catch (e) {
        if (e.status === 422) { log('Ce nom est déjà pris, essayez-en un autre.'); continue; }
        if (e.status === 401) stop('Jeton Netlify refusé. Vérifiez-le et relancez « node publier.js --config ».');
        throw e;
      }
    }
  }

  const changer = !c.mot_de_passe || (await ask('\nChanger le mot de passe d’équipe ? (o/N) ')).toLowerCase().startsWith('o');
  if (changer) {
    log('\nMot de passe d’équipe : au moins 12 caractères. Il sera demandé une fois sur chaque téléphone.');
    log('Conseil : une phrase de 4 ou 5 mots, par exemple « riposte-isiro-baobab-2026-ciel ».');
    for (;;) {
      const p1 = await ask('Mot de passe : ', { hidden: true });
      if (p1.length < 12) { log('Trop court (12 caractères minimum).'); continue; }
      const p2 = await ask('Confirmez : ', { hidden: true });
      if (p1 !== p2) { log('Les deux saisies sont différentes.'); continue; }
      c.mot_de_passe = p1;
      c.sel = crypto.randomBytes(16).toString('base64'); // nouveau sel : les téléphones redemanderont le mot de passe
      break;
    }
  }
  fs.writeFileSync(CONFIG, JSON.stringify(c, null, 2), { mode: 0o600 });
  log('\n✓ Configuration enregistrée dans ' + CONFIG + '\n  (gardez ce fichier sur cet ordinateur uniquement).\n');
  return c;
}

/* ---------- Lecture directe dans DHIS2 (même requête que le Power Query du classeur) ---------- */
async function dhis2(c, chemin, params, opts = {}) {
  const fin = opts.jeter ? (m) => { throw new Error(m); } : stop;
  const base = c.dhis2_url.replace(/\/?$/, '/');
  const url = new URL(chemin, base);
  for (const [k, v] of Object.entries(params || {})) {
    for (const x of [].concat(v)) url.searchParams.append(k, x);
  }
  const auth = /^d2p(at)?_/.test(c.dhis2_mot_de_passe) // jetons DHIS2 : « d2p_… » (versions récentes) ou « d2pat_… »
    ? 'ApiToken ' + c.dhis2_mot_de_passe
    : 'Basic ' + Buffer.from(c.dhis2_utilisateur + ':' + c.dhis2_mot_de_passe, 'utf8').toString('base64');
  const essais = opts.essais || 4, delai = opts.delai || 10 * 60000;
  // Jusqu'à 4 essais (par défaut) : une connexion coupée en cours de réponse (« terminated ») ou une erreur 5xx est réessayée
  let res, text, derniere;
  for (let essai = 1; essai <= essais; essai++) {
    try {
      res = await fetch(url, { headers: { Authorization: auth, Accept: 'application/json' }, redirect: 'manual', signal: AbortSignal.timeout(delai) });
      if (res.status >= 500 && essai < essais) throw new Error('erreur ' + res.status);
      text = await res.text();
      derniere = null; break;
    } catch (e) {
      derniere = e;
      if (essai < essais) await new Promise((r) => setTimeout(r, 5000 * essai));
    }
  }
  if (derniere) fin('Impossible de lire la réponse de DHIS2 (' + url.host + ') : ' + ((derniere.cause && derniere.cause.code) || derniere.message) + '. Vérifiez la connexion Internet.');
  if (res.status === 401 || res.status === 302) fin('DHIS2 refuse l’identifiant ou le mot de passe SNIS. Relancez « node publier.js --config ».');
  if (res.status === 403) fin('Votre compte SNIS n’a pas accès à cette information (erreur 403).');
  if (!res.ok) fin('DHIS2 a répondu ' + res.status + ' : ' + text.slice(0, 300));
  try { return JSON.parse(text); } catch (e) { fin('Réponse inattendue de DHIS2 (pas du JSON). L’adresse du serveur est-elle correcte ? ' + base); }
}

// Colonne de la réponse analytics → colonne du tableau de bord
const DIMENSIONS = {
  'Date début symptômes': 'uZZDLTjD15t', 'Sexe': 'a4OXn5u2eJy', 'Âge (ans)': 'ANjgCylgyBb', 'Âge (mois)': 'g8Rqc96GGGi',
  'Nature alerte': 'njs9IDEFVtC.kdOYmDgoyAA', 'Conclusion alerte': 'njs9IDEFVtC.KhsBtTYkFZd',
  'Classification finale': 'r7nrCHTBI5P.D6kduc7OZnS', 'Statut final': 'kOyiPgabAuY.Za0cx3pmcWW',
  'Date décès': 'kOyiPgabAuY.x1aazi4fgKO', 'Statut avant admission': 'rMvKKqab4bW.AawdHKqaXcj',
  'Contact avec malade Ebola': 'fqrtWpCo7za.Tzr3SapM9je', 'Date prélèvement': 'GO2aLxqhDIS.CxQAC5LkMtn',
  'Date analyse labo': 'r7nrCHTBI5P.BTMKxJvLTer', 'Date admission CTE': 'rMvKKqab4bW.KGsTJ4jV7Fb',
  'Date sortie CTE': 'rMvKKqab4bW.Xy5J5MGpaZ7', 'Vacciné MVE': 'fqrtWpCo7za.t4RcYSXmYgW',
  'Allaite': 'fqrtWpCo7za.dp2w0au7Qq7', 'Enceinte': 'fqrtWpCo7za.ICpmsUy8ros', 'Cas confirmés': 'rBeoKuRdbtw',
  // Indicateurs de programme du tableau de bord DHIS2 « MVE - Situation épidémiologique (17e EPIDEMIE) »
  'Décès confirmés (DHIS2)': 'Ox52yq3XZUX', 'Non cas (DHIS2)': 'mkyT4tONdVc'
};
// N° des cas sources saisis sur la fiche d'investigation (intervalle sériel, application « Chaînes », v59) : malades rencontrés 1 à 3 (M), funérailles 1 et 2 (F).
// Lus seulement en lecture directe des dossiers : aucune requête en plus, et la requête des tables d'analyse ne change pas.
const SOURCES_INVEST = [['fqrtWpCo7za.juFCyWuWb7O', 'M'], ['fqrtWpCo7za.BTwRnbjnv5T', 'M'], ['fqrtWpCo7za.R0SprqI4Rn8', 'M'], ['fqrtWpCo7za.ycGobfOZGmD', 'F'], ['fqrtWpCo7za.qaIwC0Zn18l', 'F']];
// v60 : fiches du laboratoire comptées par dossier, comme les tuiles DHIS2 « Cumul Echantillons reçus » (sCi33CDJKrO)
// et « Cumul Echantillons analysés » (ZbNyhRl28hL). Lecture directe seulement : aucune donnée en plus n'est demandée.
const FICHES_LABO = { 'Fiches labo reçues': 'labo_recues', 'Fiches labo analysées': 'labo_analysees' };
// v61 : lieu des décès confirmés. Lecture directe seulement.
const LIEU_DECES = { 'Lieu du décès': 'deces_lieu', 'Prise en charge saisie': 'deces_pec', 'Décès communautaires confirmés (DHIS2)': 'deces_com_conf' };
// v66 : date de confirmation (première analyse positive). Lecture directe seulement.
const CONFIRMATION = { 'Date confirmation labo': 'date_confirmation' };
const LIEUX_DECES = { DM: 'Domicile', HP: 'Hôpital', AI: 'Ailleurs' };
const ECOUVILLON_BUCCAL = ['EB', 'S,EB', 'EB,S', 'EB,AP', 'S,EB,AP']; // valeurs retenues par l'indicateur DHIS2 Y9Qch1Wjsw5
const FILTRE_COM = (() => { // filtre DHIS2, sans espaces, au 29/12/2026
  const eb = ['GO2aLxqhDIS', 'r7nrCHTBI5P'].map((s) => ECOUVILLON_BUCCAL.map((v) => "d2:countIfValue(#{" + s + ".USnTDONKNN8},'" + v + "')").join('+')).join('+');
  return "#{njs9IDEFVtC.KhsBtTYkFZd}=='VAL'&&d2:hasValue(A{tBvV2SfZxOf})&&d2:hasValue(A{a4OXn5u2eJy})&&(#{njs9IDEFVtC.kdOYmDgoyAA}=='DCD'||(" + eb
    + ")>=1||(#{kOyiPgabAuY.Za0cx3pmcWW}=='D'&&#{kOyiPgabAuY.sHEARVNufMJ}=='DM'))&&d2:countIfValue(#{r7nrCHTBI5P.D6kduc7OZnS},'CC')>=1";
})();
const LABO = { etape: 'r7nrCHTBI5P', reception: 'HBw0c2Cg8GU', resultat: 'j6xabrRDJuo' };
const FILTRES_LABO = { // filtre DHIS2, sans espaces, au 29/12/2026
  sCi33CDJKrO: "d2:hasValue(#{r7nrCHTBI5P.HBw0c2Cg8GU})",
  ZbNyhRl28hL: "d2:hasValue(#{r7nrCHTBI5P.HBw0c2Cg8GU})&&d2:hasValue(#{r7nrCHTBI5P.j6xabrRDJuo})"
};
const COL_DATES = ['Date confirmation labo', 'Date notification', 'Date début symptômes', 'Date décès', 'Date prélèvement', 'Date analyse labo', 'Date admission CTE', 'Date sortie CTE'];
const COL_NOMBRES = ['Âge (ans)', 'Âge (mois)', 'Cas confirmés', 'Décès confirmés (DHIS2)', 'Non cas (DHIS2)', 'Fiches labo reçues', 'Fiches labo analysées', 'Prise en charge saisie', 'Décès communautaires confirmés (DHIS2)'];

function niveau(h, i, suffixe) { // comme la fonction « Niveau » du Power Query
  const p = h ? String(h).split(' / ') : [];
  let v = p.length > i ? p[i] : null;
  if (v != null && v.length > 3 && v[2] === ' ' && v.slice(0, 2).toLowerCase() === v.slice(0, 2)) v = v.slice(3);
  return v == null ? null : v.replace(suffixe, '').trim();
}
function enSerie(t) { // « aaaa-mm-jj… » → numéro de série Excel (jour)
  const m = t && String(t).match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? (Date.UTC(+m[1], +m[2] - 1, +m[3]) - Date.UTC(1899, 11, 30)) / 864e5 : null;
}
/* v66 : date de confirmation d'un cas = date d'analyse de sa PREMIÈRE fiche de laboratoire positive (classée « Cas confirmé » si possible).
   Les analyses suivantes sont des contrôles (sortie du CTE) : elles ne comptent pas. fiches = [{ an, cl, res }] */
function dateConfirmation(fiches) {
  const l = fiches.filter((x) => x.an);
  for (const f of [(x) => x.res === 'POS' && x.cl === 'CC', (x) => x.res === 'POS', (x) => x.cl === 'CC']) {
    const d = l.filter(f).map((x) => String(x.an).slice(0, 10)).sort();
    if (d.length) return d[0];
  }
  return null;
}
function maintenantSerie() { // heure locale, comme DateTime.LocalNow()
  const d = new Date();
  return (Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes(), d.getSeconds()) - Date.UTC(1899, 11, 30)) / 864e5;
}

/* ---------- Alertes lues directement dans les dossiers (API tracker) : lecture normale depuis la v54 ----------
   Renvoie la même forme que « analytics/enrollments/query » (headers, rows). Mêmes règles que les tables d'analyse :
   événements planifiés exclus ; pour une étape répétable, valeur renseignée la plus récente (date de l'événement).
   Les 3 indicateurs de programme sont recalculés ici ; si leur définition change dans DHIS2, le journal le signale. */
const INDICATEURS = { // filtre DHIS2, sans espaces, au 23/12/2026
  rBeoKuRdbtw: "#{njs9IDEFVtC.KhsBtTYkFZd}=='VAL'&&d2:hasValue(A{tBvV2SfZxOf})&&d2:hasValue(A{a4OXn5u2eJy})&&d2:hasValue(#{r7nrCHTBI5P.D6kduc7OZnS})&&d2:countIfValue(#{r7nrCHTBI5P.j6xabrRDJuo},'POS')>=1",
  Ox52yq3XZUX: "#{njs9IDEFVtC.KhsBtTYkFZd}=='VAL'&&d2:hasValue(A{tBvV2SfZxOf})&&d2:hasValue(A{a4OXn5u2eJy})&&#{r7nrCHTBI5P.D6kduc7OZnS}=='CC'&&(#{kOyiPgabAuY.Za0cx3pmcWW}=='D'||#{rMvKKqab4bW.WKZu0kp6wWu}=='DCD'||#{njs9IDEFVtC.kdOYmDgoyAA}=='DCD')",
  mkyT4tONdVc: "(#{njs9IDEFVtC.KhsBtTYkFZd}=='VAL'&&d2:hasValue(A{tBvV2SfZxOf})&&d2:hasValue(A{a4OXn5u2eJy})&&#{r7nrCHTBI5P.j6xabrRDJuo}=='NEG'&&d2:countIfValue(#{r7nrCHTBI5P.j6xabrRDJuo},'POS')==0)||(d2:hasValue(A{tBvV2SfZxOf})&&d2:hasValue(A{a4OXn5u2eJy})&&d2:hasValue(#{njs9IDEFVtC.KhsBtTYkFZd})&&#{r7nrCHTBI5P.D6kduc7OZnS}=='NC')"
};
// Fonction pure : inscriptions → { headers, rows } ; lib(id, valeur) = libellé, hier(unité) = « pays / province / zone / aire »
function tableAlertes(inscriptions, dims, lib, hier, debut, fin) {
  const plein = (v) => (v == null || String(v).trim() === '' ? null : String(v));
  const aValeur = (v, de) => plein(((v.dataValues || []).find((x) => x.dataElement === de) || {}).value) != null;
  const cols = dims.filter((d) => !d.startsWith('ou:')), vus = new Set(), rows = [], decesNotifies = []; // decesNotifies (v62) : alertes validées de nature « Décès », pour Prise en charge MVE
  for (const e of inscriptions) {
    const jour = String(e.enrolledAt || '').slice(0, 10);
    if (e.deleted === true || vus.has(e.enrollment) || !jour || jour < debut || jour > fin) continue;
    vus.add(e.enrollment);
    const evs = (e.events || []).filter((v) => v.deleted !== true && v.status !== 'SCHEDULE')
      .sort((a, b) => String(b.occurredAt || '').localeCompare(String(a.occurredAt || '')) || String(b.createdAt || '').localeCompare(String(a.createdAt || '')));
    const toutes = (st, de) => evs.filter((v) => v.programStage === st).map((v) => plein(((v.dataValues || []).find((x) => x.dataElement === de) || {}).value)).filter((x) => x != null);
    const V = (st, de) => toutes(st, de)[0] ?? null;
    const A = (id) => plein(((e.attributes || []).find((x) => x.attribute === id) || {}).value);
    const concl = V('njs9IDEFVtC', 'KhsBtTYkFZd'), cl = V('r7nrCHTBI5P', 'D6kduc7OZnS'), res = toutes('r7nrCHTBI5P', 'j6xabrRDJuo');
    const identifie = A('tBvV2SfZxOf') != null && A('a4OXn5u2eJy') != null, pos = res.includes('POS');
    const ind = {
      rBeoKuRdbtw: concl === 'VAL' && identifie && cl != null && pos,
      Ox52yq3XZUX: concl === 'VAL' && identifie && cl === 'CC' && (V('kOyiPgabAuY', 'Za0cx3pmcWW') === 'D' || V('rMvKKqab4bW', 'WKZu0kp6wWu') === 'DCD' || V('njs9IDEFVtC', 'kdOYmDgoyAA') === 'DCD'),
      mkyT4tONdVc: identifie && ((concl === 'VAL' && res[0] === 'NEG' && !pos) || (concl != null && cl === 'NC'))
    };
    if (concl === 'VAL' && V('njs9IDEFVtC', 'kdOYmDgoyAA') === 'DCD') decesNotifies.push(e.enrollment);
    // Décès : lieu saisi au statut final, prise en charge (date d'admission ou établissement), et indicateur DHIS2 Y9Qch1Wjsw5
    const lieu = V('kOyiPgabAuY', 'sHEARVNufMJ'), pec = V('rMvKKqab4bW', 'KGsTJ4jV7Fb') != null || V('rMvKKqab4bW', 'eFA1FPYnvsj') != null;
    const buccal = toutes('GO2aLxqhDIS', 'USnTDONKNN8').concat(toutes('r7nrCHTBI5P', 'USnTDONKNN8')).some((x) => ECOUVILLON_BUCCAL.includes(x));
    const comConf = concl === 'VAL' && identifie && toutes('r7nrCHTBI5P', 'D6kduc7OZnS').includes('CC')
      && (V('njs9IDEFVtC', 'kdOYmDgoyAA') === 'DCD' || buccal || (V('kOyiPgabAuY', 'Za0cx3pmcWW') === 'D' && lieu === 'DM'));
    const dConf = dateConfirmation(evs.filter((v) => v.programStage === LABO.etape).map((v) => {
      const de = (id) => plein(((v.dataValues || []).find((x) => x.dataElement === id) || {}).value);
      return { an: de('BTMKxJvLTer'), cl: de('D6kduc7OZnS'), res: de(LABO.resultat) };
    }));
    // Une fiche du laboratoire = un événement avec la réception renseignée ; date de la fiche dans la période lue, comme DHIS2
    const labo = evs.filter((v) => {
      const j = String(v.occurredAt || '').slice(0, 10);
      return v.programStage === LABO.etape && j >= debut && j <= fin && aValeur(v, LABO.reception);
    });
    rows.push([e.enrolledAt, hier(e.orgUnit), e.trackedEntity || ''].concat(cols.map((d) => {
      if (Object.prototype.hasOwnProperty.call(ind, d)) return ind[d] ? '1' : '0';
      const p = d.split('.'), id = p[p.length - 1], v = p.length > 1 ? V(p[0], id) : A(id);
      return v == null ? '' : lib(id, v);
    }), [String(labo.length), String(labo.filter((v) => aValeur(v, LABO.resultat)).length), lieu == null ? '' : LIEUX_DECES[lieu] || lieu, pec ? '1' : '0', comConf ? '1' : '0', dConf || '']));
  }
  return { headers: ['enrollmentdate', 'ounamehierarchy', 'tei'].concat(cols, Object.values(FICHES_LABO), Object.values(LIEU_DECES), Object.values(CONFIRMATION)).map((name) => ({ name })), rows, decesNotifies };
}
const SECOURS = { jeter: true, essais: 3, delai: 3 * 60000 }; // GitHub arrête la publication au bout de 30 minutes
async function unitesCompte(c) {
  const moi = await dhis2(c, 'api/me.json', { fields: 'organisationUnits[id],dataViewOrganisationUnits[id]' }, SECOURS);
  const l = ((moi.dataViewOrganisationUnits || []).length ? moi.dataViewOrganisationUnits : moi.organisationUnits || []).map((o) => o.id);
  if (!l.length) throw new Error('le compte SNIS n’est rattaché à aucune unité d’organisation');
  return l;
}
async function alertesDirectes(c, dims, fin) {
  const meta = await dhis2(c, 'api/programs/' + c.programme + '.json', {
    fields: 'programStages[id,programStageDataElements[dataElement[id,valueType,optionSet[options[code,name]]]]],programTrackedEntityAttributes[trackedEntityAttribute[id,valueType,optionSet[options[code,name]]]]'
  }, SECOURS);
  const T = {};
  for (const x of [].concat(...(meta.programStages || []).map((s) => (s.programStageDataElements || []).map((d) => d.dataElement)), (meta.programTrackedEntityAttributes || []).map((a) => a.trackedEntityAttribute))) {
    const o = {}; for (const y of (x.optionSet && x.optionSet.options) || []) o[y.code] = y.name;
    T[x.id] = { o, bool: x.valueType === 'BOOLEAN' || x.valueType === 'TRUE_ONLY' };
  }
  const lib = (id, v) => { const t = T[id]; return !t ? v : Object.prototype.hasOwnProperty.call(t.o, v) ? t.o[v] : t.bool ? (v === 'true' ? '1' : '0') : v; };
  const sansEspace = (x) => String(x || '').replace(/\s+/g, '');
  for (const id of Object.keys(INDICATEURS).filter((x) => dims.includes(x))) {
    try {
      const p = await dhis2(c, 'api/programIndicators/' + id + '.json', { fields: 'name,filter' }, SECOURS);
      if (sansEspace(p.filter) !== INDICATEURS[id]) log('  ⚠ L’indicateur DHIS2 « ' + p.name + ' » a changé de définition : ses chiffres de secours peuvent différer. Faites mettre à jour publier.js.');
    } catch (e) { /* contrôle facultatif */ }
  }
  for (const id of Object.keys(FILTRES_LABO)) {
    try {
      const p = await dhis2(c, 'api/programIndicators/' + id + '.json', { fields: 'name,filter' }, SECOURS);
      if (sansEspace(p.filter) !== FILTRES_LABO[id]) log('  ⚠ L’indicateur DHIS2 « ' + p.name + ' » a changé de définition : les échantillons de l’application peuvent différer du tableau de bord DHIS2. Faites mettre à jour publier.js.');
    } catch (e) { /* contrôle facultatif */ }
  }
  // Mêmes unités que « USER_ORGUNIT » dans les tables d'analyse
  const racines = await unitesCompte(c);
  const champs = 'enrollment,trackedEntity,orgUnit,enrolledAt,deleted,attributes[attribute,value],events[programStage,status,occurredAt,createdAt,deleted,dataValues[dataElement,value]]';
  const OU = {}, parId = new Map();
  for (const racine of racines) {
    let l = null, derniere = null;
    for (const mode of ['orgUnitMode', 'ouMode']) { // DHIS2 2.41+ puis 2.40
      try {
        const params = { program: c.programme, orgUnit: racine, [mode]: 'DESCENDANTS', enrolledAfter: c.date_debut };
        const lire = () => dhis2Pages(c, 'api/tracker/enrollments', Object.assign({ order: 'enrolledAt:asc', fields: champs }, params), ['enrollments', 'instances'], Object.assign({ taille: 500 }, SECOURS));
        const lus = new Map((await lire()).map((e) => [e.enrollment, e]));
        // Contrôle : une saisie pendant la lecture peut décaler les pages. S'il manque des dossiers, seconde lecture.
        const t = await dhis2(c, 'api/tracker/enrollments', Object.assign({ fields: 'enrollment', page: 1, pageSize: 1, totalPages: 'true' }, params), SECOURS);
        const total = Number(t.total != null ? t.total : t.pager && t.pager.total);
        if (total > lus.size) for (const e of await lire()) lus.set(e.enrollment, e);
        if (total - lus.size > 5) { const x = new Error('lecture incomplète (' + lus.size + ' dossiers sur ' + total + ')'); x.incomplet = true; throw x; }
        l = Array.from(lus.values());
        break;
      } catch (e) { derniere = e; if (e.incomplet) break; }
    }
    if (!l) throw derniere || new Error('erreur inconnue');
    for (const e of l) parId.set(e.enrollment, e);
    const ous = await dhis2(c, 'api/organisationUnits.json', { filter: 'path:like:' + racine, fields: 'id,name,level,ancestors[name,level]', paging: 'false' }, SECOURS);
    for (const o of ous.organisationUnits || []) OU[o.id] = (o.ancestors || []).slice().sort((a, b) => a.level - b.level).map((a) => a.name).concat(o.name).join(' / ');
  }
  return tableAlertes(Array.from(parId.values()), dims.concat(SOURCES_INVEST.map((x) => x[0])), lib, (id) => OU[id] || '', c.date_debut, fin);
}

/* ---------- Lieu d'enregistrement des cas confirmés (v58) ----------
   L'indicateur DHIS2 « Cas confirmés** » (rBeoKuRdbtw) compte au lieu d'ENREGISTREMENT du patient (orgUnitField = REGISTRATION),
   alors que la liste des alertes donne le lieu de l'INSCRIPTION. Renvoie Map(patient → « pays / province / zone / aire »).
   Réglage facultatif dans config.json :  "analyses": { "lieu_cas": "notification" }  (comptage des versions 57 et précédentes) */
async function lieuxEnregistrement(c, patients) {
  const ids = Array.from(new Set(patients.filter(Boolean))), unite = new Map(), H = {}, lieux = new Map();
  let sep = ',';
  for (let i = 0; i < ids.length; i += 50) {
    const lire = (s) => dhis2(c, 'api/tracker/trackedEntities', { program: c.programme, trackedEntities: ids.slice(i, i + 50).join(s), orgUnitMode: 'ACCESSIBLE', paging: 'false', fields: 'trackedEntity,orgUnit' }, SECOURS);
    let rep;
    try { rep = await lire(sep); } catch (e) { if (i > 0) throw e; sep = ';'; rep = await lire(sep); }
    for (const p of rep.trackedEntities || rep.instances || []) if (p.orgUnit) unite.set(p.trackedEntity, p.orgUnit);
  }
  const ous = Array.from(new Set(unite.values()));
  for (let i = 0; i < ous.length; i += 100) {
    const r = await dhis2(c, 'api/organisationUnits.json', { filter: 'id:in:[' + ous.slice(i, i + 100).join(',') + ']', fields: 'id,name,level,ancestors[name,level]', paging: 'false' }, SECOURS);
    for (const o of r.organisationUnits || []) H[o.id] = (o.ancestors || []).slice().sort((a, b) => a.level - b.level).map((a) => a.name).concat(o.name).join(' / ');
  }
  for (const [p, u] of unite) if (H[u]) lieux.set(p, H[u]);
  return { lieux, manquants: ids.length - lieux.size };
}

/* ---------- Ancien mode ("analyses": { "lecture": "tables" }) : tables d'analyse trop anciennes ou incomplètes ? ----------
   Réglages facultatifs dans config.json :  "analyses": { "age_max_heures": 15, "ecart_max": 0.02, "ecart_min": 30 }
   15 h : DHIS2 régénère ses tables vers 9 h, 14 h et 19 h ; l'intervalle normal le plus long (la nuit) est de 14 h.
   "analyses": { "controle": false } : seulement le secours pour tables vides ou en erreur (version 42). */
const ANALYSES_DEFAUT = { age_max_heures: 15, ecart_max: 0.02, ecart_min: 30 };
// Âge des tables en heures (deux heures données par le serveur : pas de décalage de fuseau) ; null si inconnu
function ageAnalyses(info) {
  const t = (x) => (x ? Date.parse(String(x).replace(/(Z|[+-]\d{2}:?\d{2})$/, '') + 'Z') : NaN);
  const faites = [info && info.lastAnalyticsTableSuccess, info && info.lastAnalyticsTablePartitionSuccess].map(t).filter((x) => !isNaN(x));
  const h = (t(info && info.serverDate) - Math.max(...faites)) / 36e5;
  return faites.length && !isNaN(h) ? Math.max(0, h) : null;
}
// Motif si les tables contiennent nettement moins que les dossiers (total, puis dossiers classés par le laboratoire) ; sinon ''
function motifIncomplet(K, a, d) {
  const manque = (x, y) => y - x > Math.max(K.ecart_min, y * K.ecart_max);
  if (d.dossiers != null && manque(a.dossiers, d.dossiers)) return 'incomplètes (' + a.dossiers + ' dossiers sur ' + d.dossiers + ')';
  if (d.classes != null && (manque(a.classes, d.classes) || (d.classes > 0 && a.classes === 0))) return 'incomplètes (' + a.classes + ' dossiers classés par le laboratoire sur ' + d.classes + ')';
  if (d.classes > 0 && a.confirmes === 0 && d.confirmes > 0) return 'incomplètes (aucun cas confirmé, alors que les dossiers en contiennent)';
  return '';
}
async function compterDossiers(c) {
  const cl = DIMENSIONS['Classification finale'].split('.');
  let dossiers = 0; const classes = new Set(), confirmes = new Set();
  for (const racine of await unitesCompte(c)) {
    let ok = false, derniere = null;
    for (const mode of ['orgUnitMode', 'ouMode']) { // DHIS2 2.41+ puis 2.40
      try {
        const r = await dhis2(c, 'api/tracker/enrollments', { program: c.programme, orgUnit: racine, [mode]: 'DESCENDANTS', enrolledAfter: c.date_debut, fields: 'enrollment', page: 1, pageSize: 1, totalPages: 'true' }, SECOURS);
        const n = r.total != null ? r.total : r.pager && r.pager.total;
        if (n == null) throw new Error('total des dossiers non fourni');
        const labo = await dhis2Pages(c, 'api/tracker/events', { program: c.programme, programStage: cl[0], orgUnit: racine, [mode]: 'DESCENDANTS', fields: 'enrollment,status,deleted,dataValues[dataElement,value]' }, ['events', 'instances'], SECOURS);
        dossiers += Number(n);
        for (const e of labo) {
          if (e.deleted === true || e.status === 'SCHEDULE') continue;
          const v = ((e.dataValues || []).find((x) => x.dataElement === cl[1]) || {}).value;
          if (v) classes.add(e.enrollment);
          if (v === 'CC') confirmes.add(e.enrollment);
        }
        ok = true; break;
      } catch (e) { derniere = e; }
    }
    if (!ok) throw derniere;
  }
  return { dossiers, classes: classes.size, confirmes: confirmes.size };
}
/* Alertes : lecture directe des dossiers (temps réel, sans attendre les tables d'analyse de DHIS2).
   Les tables ne servent que si cette lecture échoue ; l'application l'indique alors (directe: false).
   Retour à l'ancien ordre : "analyses": { "lecture": "tables" } dans config.json. */
async function lireAlertes(c, dims, fin) {
  if ((c.analyses || {}).lecture === 'tables') return lireAlertesTables(c, dims, fin);
  let echec = '';
  log('  Lecture directe des dossiers (temps réel, sans les tables d’analyse)…');
  try {
    const D = await alertesDirectes(c, dims, fin);
    if (D.rows.length) { log('  ✓ Lecture directe : ' + D.rows.length + ' dossiers'); return Object.assign(D, { directe: true }); }
    echec = 'aucun dossier reçu';
  } catch (e) { echec = e.message || String(e); }
  log('  ⚠ Lecture directe impossible (' + echec + ') : tables d’analyse de DHIS2 utilisées pour cette publication. Les alertes les plus récentes peuvent manquer.');
  let R = null, panne = '';
  try { R = await analysesAlertes(c, dims, fin); } catch (e) { panne = e.message || String(e); }
  if (R && (R.rows || []).length) return R;
  stop('Lecture directe impossible (' + echec + ') et tables d’analyse de DHIS2 ' + (panne ? 'inaccessibles (' + panne + ')' : 'vides') + '.\n  Rien n’est publié : le site garde ses dernières données.');
}
function analysesAlertes(c, dims, fin) {
  return dhis2(c, 'api/analytics/enrollments/query/' + c.programme + '.json', {
    dimension: dims, startDate: c.date_debut, endDate: fin, paging: 'false', dataIdScheme: 'NAME', displayProperty: 'NAME'
  }, { jeter: true, essais: 2, delai: 3 * 60000 });
}
/* Ancien mode : tables d'analyse si elles sont récentes et complètes ; sinon lecture directe des dossiers.
   Si la lecture directe échoue, les tables sont utilisées malgré tout (avec un avertissement) plutôt que de ne rien publier. */
async function lireAlertesTables(c, dims, fin) {
  const K = Object.assign({}, ANALYSES_DEFAUT, c.analyses || {}), h1 = (h) => Math.round(h) + ' h';
  const analyses = () => analysesAlertes(c, dims, fin);
  const plein = (r) => !!(r && (r.rows || []).length);
  let R = null, motif = '', panne = '', lues = false;
  const essayer = async () => { lues = true; try { R = await analyses(); } catch (e) { panne = e.message || String(e); } };
  if (K.controle !== false) {
    try {
      const age = ageAnalyses(await dhis2(c, 'api/system/info.json', {}, { jeter: true, essais: 2, delai: 60000 }));
      if (age == null) log('  (âge des tables d’analyse non fourni par DHIS2 : seul leur contenu est contrôlé)');
      else if (age > K.age_max_heures) motif = 'trop anciennes (' + h1(age) + ', maximum ' + h1(K.age_max_heures) + ')';
      else log('  Tables d’analyse de DHIS2 : dernière génération il y a ' + h1(age));
    } catch (e) { log('  (âge des tables d’analyse non vérifié : ' + (e.message || e) + ')'); }
  }
  if (!motif) {
    await essayer();
    if (!plein(R)) motif = panne ? 'inaccessibles (' + panne + ')' : 'vides';
    else if (K.controle !== false) {
      try {
        const noms = R.headers.map((x) => x.name), nb = (id, f) => { const i = noms.indexOf(id); return i < 0 ? 0 : R.rows.filter((r) => f(r[i])).length; };
        motif = motifIncomplet(K, {
          dossiers: R.rows.length, classes: nb(DIMENSIONS['Classification finale'], (v) => v != null && v !== ''), confirmes: nb(DIMENSIONS['Cas confirmés'], (v) => Number(v) === 1)
        }, await compterDossiers(c));
      } catch (e) { log('  (contenu des tables d’analyse non vérifié : ' + (e.message || e) + ')'); }
    }
  }
  if (!motif) return R;
  log('  ⚠ Tables d’analyse de DHIS2 ' + motif + ' : lecture directe des dossiers (secours)…');
  let D = null, echec = '';
  try { D = await alertesDirectes(c, dims, fin); } catch (e) { echec = e.message || String(e); }
  if (!plein(D) && !lues) await essayer(); // dernier recours : tables anciennes
  if (plein(D) && !(plein(R) && R.rows.length - D.rows.length > Math.max(K.ecart_min, R.rows.length * K.ecart_max))) {
    log('  ✓ Lecture directe : ' + D.rows.length + ' dossiers. Prévenez l’administrateur du SNIS : les tableaux de bord DHIS2 sont aussi touchés.');
    return Object.assign(D, { directe: true });
  }
  if (plein(R)) {
    log('  ⚠ Lecture directe ' + (plein(D) ? 'moins complète que les tables (' + D.rows.length + ' dossiers contre ' + R.rows.length + ')' : 'impossible' + (echec ? ' (' + echec + ')' : '')) + ' : les tables d’analyse sont utilisées malgré tout. Les chiffres peuvent être en retard ou incomplets.');
    return R;
  }
  if (echec) stop('Tables d’analyse de DHIS2 ' + motif + ' et lecture directe impossible : ' + echec + '\n  Rien n’est publié : le site garde ses dernières données.');
  return D || R || { headers: [{ name: 'enrollmentdate' }], rows: [] };
}

async function lireDHIS2(c) {
  log('Interrogation de DHIS2 (' + new URL(c.dhis2_url).host + ')…');
  const meta = await dhis2(c, 'api/programs/' + c.programme + '.json', {
    fields: 'programStages[id,name,programStageDataElements[dataElement[id,name,shortName,code,formName,valueType]]],programTrackedEntityAttributes[trackedEntityAttribute[id,name,shortName,code,formName,valueType]]'
  });
  const elements = [];
  for (const s of meta.programStages || []) for (const e of s.programStageDataElements || []) elements.push(Object.assign({ col: s.id + '.' + e.dataElement.id }, e.dataElement));
  for (const a of meta.programTrackedEntityAttributes || []) elements.push(Object.assign({ col: a.trackedEntityAttribute.id }, a.trackedEntityAttribute));
  // Variable « MVE-N-Profession » (tableau de bord Suivi)
  const cible = 'MVE-N-PROFESSION';
  const p = elements.find((o) => [o.name, o.shortName, o.code, o.formName].some((x) => x && String(x).trim().toUpperCase() === cible));
  const dimProf = p ? p.col : null;
  if (!dimProf) log('  (variable « MVE-N-Profession » introuvable : la colonne Profession restera vide)');
  // Vraie date de notification (tableau de bord Qualité, comme la « Requête PQ corrigée »)
  const nI = (t) => String(t || '').toLowerCase().replace(/i/g, 'l');
  const parId = elements.filter((o) => nI(o.id) === nI(c.element_notif || 'PlM95bVTK26'));
  const parNom = elements.filter((o) => ['DATE', 'DATETIME'].includes(o.valueType) && /notification/i.test(o.name || ''));
  const colNotifQ = parId.length ? parId[0].col : parNom.length === 1 ? parNom[0].col : null;
  if (!colNotifQ) log('  (date de notification de l’étape introuvable : les contrôles de qualité ne seront pas publiés)');
  // Date de notification du tableau de bord Suivi MVE : variable « MPOX-N-Date et heure de notification de l'alerte »,
  // comme la colonne B de la « Requête corrigée » du classeur (et non plus la date d'inscription DHIS2).
  const nomNotif = String(c.var_notif || 'MPOX-N-Date et heure de notification de l\'alerte').trim().toUpperCase();
  const pNotif = elements.find((o) => [o.name, o.shortName, o.code, o.formName].some((x) => x && String(x).trim().toUpperCase() === nomNotif));
  const colNotifS = pNotif ? pNotif.col : null;
  if (!colNotifS) log('  (variable « ' + (c.var_notif || 'MPOX-N-Date et heure de notification de l\'alerte') + ' » introuvable : la date d’inscription sert de date de notification)');

  const demain = new Date(Date.now() + 864e5);
  const fin = demain.getFullYear() + '-' + String(demain.getMonth() + 1).padStart(2, '0') + '-' + String(demain.getDate()).padStart(2, '0');
  const dims = Array.from(new Set(['ou:USER_ORGUNIT'].concat(Object.values(DIMENSIONS), Object.values(DIM_QUALITE),
    dimProf ? [dimProf] : [], colNotifQ ? [colNotifQ] : [], colNotifS ? [colNotifS] : [])));
  const R = await lireAlertes(c, dims, fin);
  const noms = (R.headers || []).map((h) => h.name);
  const col = (n) => noms.indexOf(n);
  if (col('enrollmentdate') < 0) stop('Réponse DHIS2 inattendue : colonne « enrollmentdate » absente.');
  const extrait = maintenantSerie();
  const vide = (v) => (v === '' || v === undefined ? null : v);
  const brut = (r, id) => (id && col(id) >= 0 ? vide(r[col(id)]) : null);
  const typer = (nom, v) => {
    if (v == null) return null;
    if (COL_DATES.includes(nom) || ['Date confirmation', 'Date saisie'].includes(nom)) return enSerie(v);
    if (COL_NOMBRES.includes(nom)) { const x = Number(String(v).replace(',', '.')); return isNaN(x) ? null : x; }
    return String(v);
  };
  const zone = (r) => niveau(r[col('ounamehierarchy')], 2, ' Zone de Santé');
  const aire = (r) => niveau(r[col('ounamehierarchy')], 3, ' Aire de Santé');

  // Cas confirmés : lieu d'enregistrement du patient (v58). Un échec ne bloque pas la publication : lieu de notification.
  let lieux = new Map(), lieuCas = null;
  const iPat = ['tei', 'trackedentity', 'trackedEntity'].map(col).find((i) => i >= 0);
  if ((c.analyses || {}).lieu_cas !== 'notification') {
    const conf = (R.rows || []).filter((r) => Number(brut(r, DIMENSIONS['Cas confirmés'])) === 1);
    try {
      if (iPat === undefined) throw new Error('identifiant du patient absent de la réponse');
      const x = await lieuxEnregistrement(c, conf.map((r) => r[iPat]));
      if (conf.length && !x.lieux.size) throw new Error('aucun lieu reçu');
      lieux = x.lieux; lieuCas = { manquants: x.manquants };
      if (x.manquants) log('  ⚠ Lieu d’enregistrement non lisible pour ' + x.manquants + ' cas confirmé(s) : comptés au lieu de notification.');
    } catch (e) {
      lieuCas = { erreur: true };
      log('  ⚠ Lieu d’enregistrement des cas confirmés non lu (' + (e.message || e) + ') : cas comptés au lieu de notification pour cette publication.');
    }
  }
  // [zone, aire] si le cas confirmé est enregistré ailleurs que son alerte ; sinon null
  const lieuDuCas = (r) => {
    if (!lieux.size || Number(brut(r, DIMENSIONS['Cas confirmés'])) !== 1) return null;
    const h = lieux.get(r[iPat]); if (!h) return null;
    const z = niveau(h, 2, ' Zone de Santé'), a = niveau(h, 3, ' Aire de Santé');
    return z && (z !== zone(r) || a !== aire(r)) ? [z, a] : null;
  };

  // 1. Tableau de bord Suivi MVE (date de notification de l'alerte, comme la « Requête corrigée » du classeur ;
  //    les alertes sans cette date sont écartées, comme dans le classeur)
  const lignes = (R.rows || []).map((r) => COLONNES.map((nom) => {
    if (nom === 'Date notification') return typer(nom, brut(r, colNotifS || 'enrollmentdate'));
    if (nom === 'Zone de santé') return zone(r);
    if (nom === 'Aire de santé') return aire(r);
    if (nom === 'Zone du cas confirmé') return (lieuDuCas(r) || [null])[0];
    if (nom === 'Aire du cas confirmé') return (lieuDuCas(r) || [null, null])[1];
    if (nom === 'Extrait le') return extrait;
    if (nom === 'Profession') return typer(nom, brut(r, dimProf));
    if (nom === 'ID alerte') return typer(nom, brut(r, DIM_QUALITE['ID alerte']));
    if (LIEU_DECES[nom]) return typer(nom, brut(r, LIEU_DECES[nom]));
    if (FICHES_LABO[nom]) return typer(nom, brut(r, FICHES_LABO[nom]));
    if (CONFIRMATION[nom]) return typer(nom, brut(r, CONFIRMATION[nom]));
    return typer(nom, brut(r, DIMENSIONS[nom]));
  })).filter((r) => r[0] != null).sort((a, b) => a[0] - b[0]);
  if (!lignes.length) stop('DHIS2 n’a renvoyé aucune alerte pour la période (depuis le ' + c.date_debut + ').');
  const ecartees = (R.rows || []).length - lignes.length;
  if (lieuCas && !lieuCas.erreur) {
    const iz = COLONNES.indexOf('Zone de santé'), ia = COLONNES.indexOf('Aire de santé'), jz = COLONNES.indexOf('Zone du cas confirmé'), ja = COLONNES.indexOf('Aire du cas confirmé'), id = COLONNES.indexOf('ID alerte');
    const dep = lignes.filter((l) => l[jz]);
    log('  Cas confirmés comptés au lieu d’enregistrement du patient : ' + dep.length + ' dans un autre lieu que leur alerte' + (dep.length ? ' (dont ' + dep.filter((l) => l[jz] !== l[iz]).length + ' dans une autre zone)' : ''));
    if (MODE_TEST) for (const l of dep) log('    ' + (l[id] || 'sans ID') + ' : ' + l[iz] + ' › ' + (l[ia] || '–') + '  →  ' + l[jz] + ' › ' + (l[ja] || '–'));
  }
  if (col(FICHES_LABO['Fiches labo reçues']) >= 0) {
    const tot = (nom) => lignes.reduce((t, l) => t + (l[COLONNES.indexOf(nom)] || 0), 0);
    log('  Échantillons (fiches du laboratoire) : ' + tot('Fiches labo reçues') + ' reçus, ' + tot('Fiches labo analysées') + ' analysés');
  } else log('  (fiches du laboratoire non lues : échantillons comptés avec les dates, comme en version 59)');
  if (colNotifS && ecartees > 0) log('  (' + ecartees + ' alerte(s) sans date de notification de l’alerte, écartées du tableau Suivi comme dans le classeur)');

  // 2. Qualité des données (date de notification de l'étape, nom → clé anonyme)
  let qualite = null, alertesChaines = null;
  if (colNotifQ) {
    const source = Object.assign({}, DIMENSIONS, LIEU_DECES, DIM_QUALITE, { 'Date notification': colNotifQ, 'Date saisie': 'enrollmentdate' });
    const lignesQ = (R.rows || []).map((r) => {
      const o = {};
      for (const nom of QCOLONNES) {
        if (nom === 'Zone de santé') o[nom] = zone(r);
        else if (nom === 'Aire de santé') o[nom] = aire(r);
        else if (nom === 'Extrait le') o[nom] = extrait;
        else if (nom === 'Clé doublon') o[nom] = null;
        else o[nom] = typer(nom, brut(r, source[nom]));
      }
      o.__nom = brut(r, DIM_QUALITE['Nom']);
      o['Date confirmation labo'] = typer('Date confirmation labo', brut(r, CONFIRMATION['Date confirmation labo'])) ?? typer('Date analyse labo', brut(r, DIMENSIONS['Date analyse labo'])); // chaînes seulement
      o.__sources = SOURCES_INVEST.map(([id, t]) => [String(brut(r, id) || '').trim(), t]).filter((x) => x[0]).map((x) => x[0].replace(/[:;]/g, ' ').trim() + ':' + x[1]).join(';') || null;
      return o;
    });
    // Pour les chaînes de transmission : copie en mémoire avec les noms (jamais publiée telle quelle)
    const ACH = ['ID alerte', 'Date notification', 'Zone de santé', 'Aire de santé', 'Sexe', 'Âge (ans)', 'Âge (mois)', 'Classification finale', 'Statut final', 'Date décès', 'Cas confirmés', 'Nom', 'Date début symptômes', 'Cas sources (investigation)', 'Date confirmation labo'];
    alertesChaines = [ACH].concat(lignesQ.map((o) => ACH.map((k) => (k === 'Nom' ? o.__nom : k === 'Cas sources (investigation)' ? o.__sources : (o[k] === undefined ? null : o[k])))));
    qualite = construireQualite(lignesQ, extrait, c.seuils_qualite);
  }
  return { table: [COLONNES].concat(lignes), n: lignes.length, directe: R.directe === true, lieuCas, extrait, qualite, alertesChaines, colNotifS, decesNotifies: R.decesNotifies || null };
}

/* ---------- Centrale d'alertes (onglet « Centrale d'alertes » de Suivi MVE) ----------
   L'API analytics (liste Suivi) n'est mise à jour que lorsque DHIS2 régénère ses tables d'analyse
   (souvent une fois par nuit). La centrale lit donc les alertes récentes dans l'API tracker, en temps
   réel : une alerte envoyée par DHIS2 Capture apparaît à la publication suivante. Aucun nom n'est lu :
   seulement l'ID alerte, l'aire, les dates et heures, la nature, la conclusion, le prélèvement et la classification. */
const CENTRALE_DEFAUT = { jours: 42, decalage_heures: 0 };
async function lireCentrale(c, colNotifS) {
  const K = Object.assign({}, CENTRALE_DEFAUT, c.centrale || {});
  if (K.desactive) return null;
  log('Lecture des alertes récentes en temps réel (centrale d’alertes, ' + K.jours + ' derniers jours)…');
  const J = { jeter: true };
  // Libellés des options : l'API tracker renvoie des codes, l'application compare des libellés (« Validée », « Décès »…)
  const meta = await dhis2(c, 'api/programs/' + c.programme + '.json', {
    fields: 'programStages[id,programStageDataElements[dataElement[id,optionSet[options[code,name]]]]]'
  }, J);
  const OPT = {};
  for (const st of meta.programStages || []) for (const e of st.programStageDataElements || []) {
    const m = {}; for (const o of (e.dataElement.optionSet && e.dataElement.optionSet.options) || []) m[o.code] = o.name;
    OPT[e.dataElement.id] = m;
  }
  const de = (col) => (col ? String(col).split('.').pop() : null);
  const CH = {
    nat: de(DIMENSIONS['Nature alerte']), concl: de(DIMENSIONS['Conclusion alerte']), cl: de(DIMENSIONS['Classification finale']),
    st: de(DIMENSIONS['Statut final']), dd: de(DIMENSIONS['Date décès']), pr: de(DIMENSIONS['Date prélèvement']),
    an: de(DIMENSIONS['Date analyse labo']), nt: de(colNotifS)
  };
  const debut = new Date(Date.now() - K.jours * 864e5).toISOString().slice(0, 10);
  const champs = 'enrollment,orgUnit,enrolledAt,createdAt,updatedAt,deleted,status,attributes[attribute,value],' +
    'events[programStage,occurredAt,createdAt,deleted,dataValues[dataElement,value]]';
  let inscriptions = null, derniere = null;
  for (const mode of [{ ouMode: 'ACCESSIBLE' }, { orgUnitMode: 'ACCESSIBLE' }]) { // DHIS2 2.40 puis 2.41+
    try {
      inscriptions = await dhis2Pages(c, 'api/tracker/enrollments', Object.assign({ program: c.programme, enrolledAfter: debut, fields: champs }, mode),
        ['enrollments', 'instances'], J);
      break;
    } catch (e) { derniere = e; }
  }
  if (!inscriptions) throw derniere || new Error('lecture impossible');
  // Zone et aire de chaque unité d'organisation rencontrée
  const ids = Array.from(new Set(inscriptions.map((e) => e.orgUnit).filter(Boolean)));
  const nettoie = (t) => (t == null ? null : String(t).replace(/^[a-z]{2} /, '').replace(' Zone de Santé', '').replace(' Aire de Santé', '').trim());
  const niv = (o, n) => (o.level === n ? o.name : ((o.ancestors || []).find((a) => a.level === n) || {}).name);
  const OU = {};
  for (let i = 0; i < ids.length; i += 100) {
    const r = await dhis2(c, 'api/organisationUnits.json', { filter: 'id:in:[' + ids.slice(i, i + 100).join(',') + ']', fields: 'id,name,level,ancestors[name,level]', paging: 'false' }, J);
    for (const o of r.organisationUnits || []) OU[o.id] = { z: nettoie(niv(o, 3)), a: nettoie(niv(o, 4)) };
  }
  // Date et heure DHIS2 → numéro de série Excel avec l'heure (heure locale de la zone de santé)
  const fuseau = K.fuseau || 'Africa/Lubumbashi';
  const enHeure = (t) => {
    if (!t) return null;
    const m = String(t).match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}))?)?/);
    if (!m) return null;
    let ms = Date.UTC(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0));
    if (/(Z|[+-]\d{2}:?\d{2})$/.test(String(t))) { // instant UTC : converti dans le fuseau de la zone
      const d = new Date(t), p = {};
      for (const x of new Intl.DateTimeFormat('en-GB', { timeZone: fuseau, hourCycle: 'h23', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit' }).formatToParts(d)) p[x.type] = x.value;
      ms = Date.UTC(+p.year, +p.month - 1, +p.day, +p.hour, +p.minute, +p.second);
    } else if (m[4] != null) ms += (Number(K.decalage_heures) || 0) * 36e5; // heure du serveur sans fuseau
    return Math.round((ms - Date.UTC(1899, 11, 30)) / 6e4) / 1440;
  };
  const ID = DIM_QUALITE['ID alerte'];
  const lignes = [];
  for (const e of inscriptions) {
    if (e.deleted === true || e.status === 'CANCELLED') continue;
    const evs = (e.events || []).filter((v) => v.deleted !== true);
    const V = (id) => {
      if (!id) return null;
      for (const v of evs) for (const d of v.dataValues || []) if (d.dataElement === id && d.value != null && d.value !== '') return d.value;
      return null;
    };
    const L = (id) => { const v = V(id); return v == null ? null : (OPT[id] && Object.prototype.hasOwnProperty.call(OPT[id], v) ? OPT[id][v] : String(v)); };
    const a = (e.attributes || []).find((x) => x.attribute === ID);
    const ou = OU[e.orgUnit] || { z: null, a: null };
    const recu = enHeure(e.createdAt);
    lignes.push({
      id: a && a.value ? String(a.value) : null, z: ou.z, a: ou.a,
      r: recu,                                           // reçue sur le serveur DHIS2 (date et heure)
      n: enHeure(V(CH.nt)) ?? enHeure(e.enrolledAt),     // notification de l'alerte
      nat: L(CH.nat), co: L(CH.concl), cl: L(CH.cl), st: L(CH.st),
      dd: enSerie(V(CH.dd)), pr: enSerie(V(CH.pr)), an: enSerie(V(CH.an)),
      m: enHeure(e.updatedAt)                            // dernière modification
    });
  }
  lignes.sort((x, y) => (y.r ?? 0) - (x.r ?? 0));
  return { extrait: maintenantSerie(), jours: K.jours, fuseau, lignes };
}

/* ---------- CREC : rapports des relais communautaires (onglet « CREC » de Suivi MVE) ----------
   Programme d'événements DHIS2 « MVE - CREC - Rapportage Relais communautaires » (yrFQvqpZ2Km) :
   un rapport par aire de santé, date et axe/village. Lu dans l'API tracker (temps réel). Ce sont des
   nombres agrégés (ménages visités, personnes sensibilisées, causeries, alertes, feedbacks, incidents) :
   aucune donnée de personne. L'identifiant de l'événement est publié pour l'ouvrir dans DHIS2 Capture. */
const CREC_DEFAUT = { programme: 'yrFQvqpZ2Km' };
const CREC_ELEMENTS = {
  v: 'G6NL3QJinVO', js: 'ux3T1WpIT4X', men: 'NxQ341oHtpX', vadF: 'efViPIFj7LH', vadH: 'XhkibA5HgCp',
  cauN: 'QOduZWG4Gp6', cauF: 'lqdhaI6HSGj', cauH: 'Ts1rzotTKzJ', masN: 'ssfP33mvdqR', masP: 'dxeAfpHMCUs',
  al: 'A2LXdmjC72h', fb: 'aLqDFAMro6u', fbR: 'ODyOo5JP5NH', inc: 'MpParLWQIqh', incR: 'lsciXz4vUqp'
};
const CREC_COLONNES = ['id', 'd', 's', 'z', 'a', 'v', 'js', 'men', 'vadF', 'vadH', 'cauN', 'cauF', 'cauH', 'masN', 'masP', 'al', 'fb', 'fbR', 'inc', 'incR'];
async function lireCrec(c) {
  const K = Object.assign({}, CREC_DEFAUT, c.crec || {});
  if (K.desactive) return null;
  const E = Object.assign({}, CREC_ELEMENTS, K.elements || {});
  const debut = K.date_debut || c.date_debut || '2026-05-01';
  log('Lecture des rapports des relais communautaires (CREC, programme ' + K.programme + ')…');
  const J = { jeter: true };
  const champs = 'event,orgUnit,occurredAt,createdAt,status,deleted,dataValues[dataElement,value]';
  let evs = null, derniere = null;
  // Province du Haut-Uélé (racine du fond de carte) ; à défaut, toutes les unités accessibles au compte
  const racine = K.racine || (c.carte && c.carte.racine) || 'wy1lwIP18SL';
  for (const mode of [{ orgUnit: racine, orgUnitMode: 'DESCENDANTS' }, { orgUnit: racine, ouMode: 'DESCENDANTS' }, { orgUnitMode: 'ACCESSIBLE' }]) { // DHIS2 2.41+ puis 2.40
    try {
      evs = await dhis2Pages(c, 'api/tracker/events', Object.assign({ program: K.programme, occurredAfter: debut, fields: champs }, mode), ['events', 'instances'], J);
      break;
    } catch (e) { derniere = e; }
  }
  if (!evs) throw derniere || new Error('lecture impossible');
  evs = evs.filter((e) => e.deleted !== true && e.occurredAt);
  // Zone et aire de chaque unité d'organisation
  const ids = Array.from(new Set(evs.map((e) => e.orgUnit).filter(Boolean)));
  const nettoie = (t) => (t == null ? null : String(t).replace(/^[a-z]{2} /, '').replace(' Zone de Santé', '').replace(' Aire de Santé', '').trim());
  const niv = (o, n) => (o.level === n ? o.name : ((o.ancestors || []).find((a) => a.level === n) || {}).name);
  const OU = {};
  for (let i = 0; i < ids.length; i += 100) {
    const r = await dhis2(c, 'api/organisationUnits.json', { filter: 'id:in:[' + ids.slice(i, i + 100).join(',') + ']', fields: 'id,name,level,ancestors[name,level]', paging: 'false' }, J);
    for (const o of r.organisationUnits || []) OU[o.id] = { z: nettoie(niv(o, 3)), a: nettoie(niv(o, 4)) };
  }
  const num = (v) => { if (v == null || v === '') return null; const x = Number(String(v).replace(',', '.')); return isNaN(x) ? null : x; };
  const lignes = evs.map((e) => {
    const V = {};
    for (const d of e.dataValues || []) V[d.dataElement] = d.value;
    const ou = OU[e.orgUnit] || { z: null, a: null };
    return CREC_COLONNES.map((k) => {
      if (k === 'id') return e.event;
      if (k === 'd') return enSerie(e.occurredAt);
      if (k === 's') return enSerie(e.createdAt);
      if (k === 'z') return ou.z;
      if (k === 'a') return ou.a;
      if (k === 'v') return V[E.v] ? String(V[E.v]).trim() : null;
      if (k === 'js') return V[E.js] || null;
      return num(V[E[k]]);
    });
  }).filter((l) => l[1] != null).sort((x, y) => x[1] - y[1]);
  return { extrait: maintenantSerie(), debut, programme: K.programme, url: c.dhis2_url, colonnes: CREC_COLONNES, lignes };
}

/* ---------- Qualité : colonnes publiées et anonymisation des noms ---------- */
const DIM_QUALITE = { 'ID alerte': 'otfO0yxrBj5', 'Date confirmation': 'kOyiPgabAuY.L1jSKwWq5uI', 'Nom': 'GK0zoBqrpAx' };
const QCOLONNES = ['ID alerte', 'Date notification', 'Date début symptômes', 'Zone de santé', 'Aire de santé', 'Sexe', 'Âge (ans)',
  'Âge (mois)', 'Nature alerte', 'Conclusion alerte', 'Classification finale', 'Statut final', 'Date décès', 'Contact avec malade Ebola',
  'Date prélèvement', 'Date analyse labo', 'Date confirmation', 'Date admission CTE', 'Date sortie CTE', 'Vacciné MVE', 'Extrait le',
  'Cas confirmés', 'Clé doublon', 'Date saisie', 'Non cas (DHIS2)',
  'Statut avant admission', 'Décès confirmés (DHIS2)', 'Lieu du décès', 'Prise en charge saisie']; // v63 : décès confirmés à compléter
const MVEQ = require(path.join(SITE, 'qualite', 'engine-qualite.js'));
// lignes : objets {colonne: valeur} + __nom (jamais publié)
function construireQualite(lignes, extrait, seuils) {
  const secret = crypto.randomBytes(32); // nouveau à chaque publication : les clés ne servent qu'à comparer
  for (const o of lignes) {
    const cle = MVEQ.cleNom(o.__nom, o['Sexe'], o['Âge (ans)'], o['Âge (mois)']);
    o['Clé doublon'] = cle ? crypto.createHmac('sha256', secret).update(cle, 'utf8').digest('hex').slice(0, 16) : null;
    delete o.__nom; delete o.__sources;
  }
  lignes.sort((a, b) => (a['Date notification'] == null ? Infinity : a['Date notification']) - (b['Date notification'] == null ? Infinity : b['Date notification'])
    || (a['Date saisie'] || 0) - (b['Date saisie'] || 0));
  const table = [QCOLONNES].concat(lignes.map((o) => QCOLONNES.map((k) => (o[k] === undefined ? null : o[k]))));
  const n = lignes.filter((o) => o['Date notification'] != null).length;
  return { table, n, sansDate: lignes.length - n, extrait, seuils: Object.assign({}, MVEQ.SEUILS_DEFAUT, seuils || {}) };
}
function lireClasseurQualite(fichier) {
  let buf;
  try { buf = fs.readFileSync(fichier); } catch (e) { stop('Impossible de lire le classeur Qualité (' + e.code + '). Fermez-le dans Excel puis réessayez.'); }
  const wb = XLSX.read(buf, { type: 'buffer', sheets: ['Données', 'Paramètres'], cellDates: false, cellFormula: false, cellHTML: false });
  if (!wb.Sheets['Données']) stop('La feuille « Données » est absente du classeur Qualité.');
  const t = XLSX.utils.sheet_to_json(wb.Sheets['Données'], { header: 1, raw: true, defval: null, blankrows: false });
  const h = (t[0] || []).map(norm);
  const idx = (n) => h.indexOf(norm(n));
  if (idx('Date notification') < 0 || idx('Nom') < 0) stop('Le classeur Qualité n’a pas les colonnes « Date notification » et « Nom ».');
  const lignes = t.slice(1).filter((r) => r && r.some((x) => x != null && x !== '')).map((r) => {
    const o = {};
    for (const k of QCOLONNES) o[k] = idx(k) >= 0 ? (r[idx(k)] === undefined ? null : r[idx(k)]) : null;
    o.__nom = r[idx('Nom')];
    return o;
  });
  const p = wb.Sheets['Paramètres'], seuils = {};
  if (p) ['DDSmax', 'AgeMax', 'CiblePrelev', 'RetInv', 'RetLabo', 'RetClassif', 'Vert', 'Orange', 'Fenetre']
    .forEach((k, i) => { const c = p['D' + (i + 2)]; if (c && typeof c.v === 'number') seuils[k] = c.v; });
  const ex = Math.max(0, ...lignes.map((o) => (typeof o['Extrait le'] === 'number' ? o['Extrait le'] : 0)));
  return construireQualite(lignes, ex || null, seuils);
}

/* ---------- Registre de vaccination (application « Vaccination MVE ») ----------
   Même lecture que la requête Power Query du classeur « Tableau de bord Vaccination MVE » :
   API tracker (données en temps réel), une ligne par événement de vaccination (ou par inscription
   sans vaccination). Les noms, téléphones et adresses ne quittent jamais l'ordinateur / GitHub :
   seuls des indicateurs de présence et une clé de doublon anonyme sont publiés. */
const VACC_DEFAUT = { programme: 'ebHbRt6ZxSq', etape_vacc: 'wf3RbrmLorl', etape_suivi: 'LJhBI8GIJE9', racine: 'wy1lwIP18SL' };
const VCOLONNES = ['ID vaccination', 'Date vaccination', 'Date événement', 'Date inscription', 'Date saisie', 'Zone de santé', 'Aire de santé',
  'Sexe', 'Âge (ans)', 'Contact d\'un cas', 'Consentement', 'Femme allaitante', 'Femme enceinte', 'Vaccin', 'Numéro de lot', 'Observation 15 min',
  'MAPI', 'MAPI grave', 'Statut événement', 'Nom renseigné', 'Téléphone', 'Avenue/Village renseigné', 'Nb suivis post-vaccinaux',
  'Nb fiches même nom/sexe/âge', 'Extrait le', 'Clé doublon'];
async function lireVaccination(c) {
  const V = Object.assign({}, VACC_DEFAUT, c.vaccination || {});
  if (V.desactive) return null;
  log('Lecture du registre de vaccination (programme ' + V.programme + ')…');
  const J = { jeter: true };
  const rep = await dhis2(c, 'api/tracker/trackedEntities', {
    program: V.programme, orgUnits: V.racine, orgUnitMode: 'DESCENDANTS', paging: 'false',
    fields: 'trackedEntity,attributes[attribute,value],enrollments[enrolledAt,orgUnit,events[programStage,occurredAt,createdAt,status,orgUnit,deleted,dataValues[dataElement,value]]]'
  }, J);
  const personnes = rep.trackedEntities || rep.instances || [];
  const ous = await dhis2(c, 'api/organisationUnits.json', { filter: 'path:like:' + V.racine, fields: 'id,name,level,ancestors[name,level]', paging: 'false' }, J);
  const nettoie = (t) => (t == null ? null : String(t).replace(/^hu /, '').replace(' Zone de Santé', '').replace(' Aire de Santé', '').trim());
  const niv = (o, n) => (o.level === n ? o.name : ((o.ancestors || []).find((a) => a.level === n) || {}).name);
  const OU = {};
  for (const o of ous.organisationUnits || []) OU[o.id] = { z: nettoie(niv(o, 3)), a: nettoie(niv(o, 4)) };
  const val = (l, k, id) => { const x = (l || []).find((y) => y[k] === id); return x && x.value != null && x.value !== '' ? x.value : null; };
  const oui = (v) => (v === 'true' ? 'Oui' : v === 'false' ? 'Non' : null);
  const date = (t) => enSerie(t);
  const tel = (p) => {
    const d = p ? String(p).replace(/\D/g, '') : '';
    if (!d) return 'Absent';
    return (d.length === 10 && /^0[89]/.test(d)) || (d.length === 12 && /^243[89]/.test(d)) || (d.length === 9 && /^[89]/.test(d)) ? 'Valide' : 'Invalide';
  };
  const cleNom = (n, s, a) => {
    if (!n) return null;
    const mots = String(n).normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/[^A-Z ]/g, '').split(' ').filter(Boolean).sort();
    return mots.length ? mots.join('') + '|' + (s || '') + '|' + (a || '') : null;
  };
  const extrait = maintenantSerie(), lignes = [];
  for (const p of personnes) {
    const A = (id) => val(p.attributes, 'attribute', id);
    for (const e of p.enrollments || []) {
      const evs = (e.events || []).filter((v) => v.deleted !== true);
      const vacs = evs.filter((v) => v.programStage === V.etape_vacc);
      const nbS = evs.filter((v) => v.programStage === V.etape_suivi).length;
      for (const v of vacs.length ? vacs : [null]) {
        const DV = (id) => (v ? val(v.dataValues, 'dataElement', id) : null);
        const ou = OU[v ? v.orgUnit : e.orgUnit] || { z: null, a: null };
        const sx = A('CklPZdOd6H1'), age = A('WDvjwflOAJg'), st = v ? v.status : null;
        lignes.push({
          'ID vaccination': A('O3dgLbMEHkr'), 'Date vaccination': date(DV('t5EZnDkNcTI')), 'Date événement': v ? date(v.occurredAt) : null,
          'Date inscription': date(e.enrolledAt), 'Date saisie': v ? date(v.createdAt) : null, 'Zone de santé': ou.z, 'Aire de santé': ou.a,
          'Sexe': sx === 'MALE' ? 'Masculin' : sx === 'FEMALE' ? 'Féminin' : sx, 'Âge (ans)': age == null || isNaN(+age) ? null : +age,
          'Contact d\'un cas': oui(A('L6pXunhryH7')), 'Consentement': oui(A('DaJt8Pg6ZuA')), 'Femme allaitante': oui(DV('ZWOSpZsZvBm')),
          'Femme enceinte': oui(DV('jot4RqggkhF')), 'Vaccin': DV('RQqJPmtvX7T'), 'Numéro de lot': DV('Zz30BstEKsk'), 'Observation 15 min': oui(DV('L296IDDLaq1')),
          'MAPI': oui(DV('uNpMVWZMLab')), 'MAPI grave': oui(DV('w2ILcg807sJ')), 'Statut événement': st === 'COMPLETED' ? 'Complété' : st === 'ACTIVE' ? 'Actif' : st,
          'Nom renseigné': A('MfDgmmCkBis') ? 'Oui' : 'Non', 'Téléphone': tel(A('fctSQp5nAYl')), 'Avenue/Village renseigné': A('KlltlZWwIe9') ? 'Oui' : 'Non',
          'Nb suivis post-vaccinaux': nbS, 'Extrait le': extrait, __cle: cleNom(A('MfDgmmCkBis'), sx, age)
        });
      }
    }
  }
  if (!lignes.length) { log('  (registre de vaccination vide ou inaccessible avec ce compte : application Vaccination non mise à jour)'); return null; }
  const nb = {}, secret = crypto.randomBytes(32);
  for (const o of lignes) if (o.__cle) nb[o.__cle] = (nb[o.__cle] || 0) + 1;
  for (const o of lignes) {
    o['Nb fiches même nom/sexe/âge'] = o.__cle ? nb[o.__cle] : 1;
    o['Clé doublon'] = o.__cle ? crypto.createHmac('sha256', secret).update(o.__cle, 'utf8').digest('hex').slice(0, 16) : null;
    delete o.__cle;
  }
  lignes.sort((a, b) => ((a['Date vaccination'] ?? a['Date événement'] ?? Infinity) - (b['Date vaccination'] ?? b['Date événement'] ?? Infinity)));
  return { table: [VCOLONNES].concat(lignes.map((o) => VCOLONNES.map((k) => (o[k] === undefined ? null : o[k])))), n: lignes.length,
    nVac: lignes.filter((o) => o['Date événement'] != null).length, parametres: c.parametres_vaccination || {} };
}

/* Lecture page par page (les grosses réponses d'un seul bloc sont coupées par le serveur ou le réseau) */
async function dhis2Pages(c, chemin, params, cles, opts = {}) {
  const taille = opts.taille || 1000, tout = [];
  for (let page = 1; page <= 500; page++) {
    const rep = await dhis2(c, chemin, Object.assign({}, params, { paging: 'true', page, pageSize: taille }), opts);
    const l = cles.map((k) => rep[k]).find(Array.isArray) || [];
    tout.push(...l);
    if (l.length < taille) break;
  }
  return tout;
}

/* ---------- Fond de carte de « Suivi MVE » (contours des zones et aires de santé + population) ----------
   Données administratives publiques de DHIS2 : aucune donnée de patient. Publié en clair (carte.json),
   le téléphone le garde pour fonctionner sans Internet. */
/* Construction du fond de carte (contours des zones et des aires de santé + population).
   Données administratives publiques : aucune donnée de patient. */
function construireCarte(ous, pops, tol) {
  tol = tol || 0.002; // ≈ 200 m : invisible à l'échelle d'un téléphone
  var court = function (n, suffixe) {
    var v = String(n || '');
    if (v.length > 3 && v[2] === ' ' && v.slice(0, 2).toLowerCase() === v.slice(0, 2)) v = v.slice(3);
    return v.replace(suffixe, '').trim();
  };
  function dp(pts, eps) { // Douglas-Peucker
    if (pts.length <= 4) return pts;
    var keep = new Uint8Array(pts.length); keep[0] = keep[pts.length - 1] = 1;
    var pile = [[0, pts.length - 1]];
    while (pile.length) {
      var s = pile.pop(), a = s[0], b = s[1], ax = pts[a][0], ay = pts[a][1], bx = pts[b][0], by = pts[b][1];
      var dx = bx - ax, dy = by - ay, L = dx * dx + dy * dy, dmax = -1, imax = -1;
      for (var i = a + 1; i < b; i++) {
        var px = pts[i][0] - ax, py = pts[i][1] - ay, d;
        if (L === 0) d = px * px + py * py;
        else { var t = Math.max(0, Math.min(1, (px * dx + py * dy) / L)); var qx = px - t * dx, qy = py - t * dy; d = qx * qx + qy * qy; }
        if (d > dmax) { dmax = d; imax = i; }
      }
      if (dmax > eps * eps) { keep[imax] = 1; pile.push([a, imax], [imax, b]); }
    }
    return pts.filter(function (p, i) { return keep[i]; });
  }
  function anneaux(g) {
    if (!g || !g.coordinates) return null;
    var polys = g.type === 'Polygon' ? [g.coordinates] : g.type === 'MultiPolygon' ? g.coordinates : null;
    if (!polys) return null;
    var out = [];
    polys.forEach(function (poly) {
      poly.forEach(function (ring, k) {
        var r = dp(ring, tol);
        if (r.length < 4) { if (k > 0) return; r = ring.length > 40 ? dp(ring, tol / 10) : ring; } // ne jamais perdre un contour extérieur
        if (r.length < 4) return;
        var flat = [];
        r.forEach(function (p) { flat.push(Math.round(p[0] * 1e4) / 1e4, Math.round(p[1] * 1e4) / 1e4); });
        out.push(flat);
      });
    });
    return out.length ? out : null;
  }
  var zones = [], aires = [], sansContour = [];
  ous.forEach(function (o) {
    var g = anneaux(o.geometry);
    if (o.level === 3) { if (g) zones.push({ n: court(o.name, ' Zone de Santé'), g: g, p: o.parent && o.parent.name ? court(o.parent.name, ' Province').replace(/ Province$/i, '').trim() : undefined }); }
    else if (o.level === 4) {
      var a = { n: court(o.name, ' Aire de Santé'), z: court(o.parent && o.parent.name, ' Zone de Santé') };
      if (pops && pops[o.id] != null) a.pop = Math.round(pops[o.id]);
      if (g) { a.g = g; aires.push(a); } else sansContour.push(a);
    }
  });
  var tri = function (a, b) { return (a.z || '').localeCompare(b.z || '', 'fr') || a.n.localeCompare(b.n, 'fr'); };
  zones.sort(tri); aires.sort(tri);
  return { v: 1, zones: zones, aires: aires, sansContour: sansContour };
}

const CARTE_DEFAUT = { racine: 'wy1lwIP18SL', population: 'Z3OgyjnbyhL', tolerance: 0.002, population_fichier: 'population-aires.xlsx' };
/* Population par aire depuis un classeur (ordinateur\population-aires.xlsx) : colonnes « Zone de santé »,
   « Aire de santé » et « Population AAAA ». Renvoie { annee, valeurs: { 'zone|aire' normalisé : population } }. */
function lirePopulationFichier(nom) {
  const f = path.isAbsolute(nom) ? nom : path.join(ICI, nom);
  if (!fs.existsSync(f)) return null;
  const wb = XLSX.read(fs.readFileSync(f), { type: 'buffer' });
  for (const sn of wb.SheetNames) {
    const t = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: true, defval: null, blankrows: false });
    for (let h = 0; h < Math.min(t.length, 10); h++) {
      const en = (t[h] || []).map((x) => norm(x));
      const iz = en.indexOf('zone de sante'), ia = en.indexOf('aire de sante');
      const ip = en.findIndex((x) => /^population( \d{4})?$/.test(x));
      if (iz < 0 || ia < 0 || ip < 0) continue;
      const m = String(t[h][ip]).match(/(\d{4})/), valeurs = {};
      let n = 0;
      for (const r of t.slice(h + 1)) {
        const v = r && Number(r[ip]);
        if (!r || !r[iz] || !r[ia] || !(v > 0)) continue;
        valeurs[norm(r[iz]) + '|' + norm(r[ia])] = Math.round(v); n++;
      }
      if (n) return { annee: m ? m[1] : null, valeurs, n, fichier: path.basename(f) };
    }
  }
  throw new Error('colonnes « Zone de santé », « Aire de santé » et « Population » introuvables dans ' + path.basename(f));
}
async function lireCarte(c) {
  const K = Object.assign({}, CARTE_DEFAUT, c.carte || {});
  if (K.desactive) return null;
  const J = { jeter: true };
  log('Lecture des contours des zones et aires de santé…');
  const r = await dhis2(c, 'api/organisationUnits.json', {
    filter: ['path:like:' + K.racine, 'level:in:[3,4]'], fields: 'id,name,level,parent[name],geometry', paging: 'false'
  }, J);
  const ous = r.organisationUnits || [];
  // Population de l'aire : année en cours, sinon les 3 années précédentes
  let pops = null, annee = null;
  for (let a = new Date().getFullYear(); a >= new Date().getFullYear() - 3 && !pops; a--) {
    try {
      const p = await dhis2(c, 'api/analytics.json', { dimension: ['dx:' + K.population, 'ou:' + K.racine + ';LEVEL-4'], filter: 'pe:' + a, skipMeta: 'true' }, J);
      if (p.rows && p.rows.length) { pops = {}; annee = String(a); for (const x of p.rows) pops[x[1]] = Number(x[2]); }
    } catch (e) { /* population non disponible pour cette année */ }
  }
  const carte = construireCarte(ous, pops, K.tolerance);
  if (!carte.aires.length) throw new Error('aucun contour d’aire de santé dans DHIS2');
  // Formations sanitaires géoréférencées (niveau 5 de la pyramide : point GPS), pour la carte d'une zone.
  // Données administratives publiques. Réglage : "carte": { "fosa": false } pour ne pas les publier.
  if (K.fosa !== false) {
    try {
      log('Lecture des formations sanitaires géoréférencées…');
      const rf = await dhis2(c, 'api/organisationUnits.json', {
        filter: ['path:like:' + K.racine, 'level:eq:5'], fields: 'name,geometry,parent[name,parent[name]]', paging: 'false'
      }, J);
      const court = (n, suf) => { let v = String(n || ''); if (v.length > 3 && v[2] === ' ' && v.slice(0, 2).toLowerCase() === v.slice(0, 2)) v = v.slice(3); return v.replace(suf, '').trim(); };
      const HOP = /R[ée]f[ée]rence|H[ôo]pital|Centre Hospitalier|\bHGR\b/i;
      carte.fosa = (rf.organisationUnits || []).filter((o) => o.geometry && o.geometry.type === 'Point' && Array.isArray(o.geometry.coordinates))
        .map((o) => {
          const n = court(o.name, ''), c2 = o.geometry.coordinates;
          return { n: n, a: court(o.parent && o.parent.name, ' Aire de Santé'), z: court(o.parent && o.parent.parent && o.parent.parent.name, ' Zone de Santé'),
            c: [Math.round(c2[0] * 1e4) / 1e4, Math.round(c2[1] * 1e4) / 1e4], h: HOP.test(n) ? 1 : 0 };
        })
        .filter((f) => isFinite(f.c[0]) && isFinite(f.c[1]) && Math.abs(f.c[0]) > 0.01 && Math.abs(f.c[1]) > 0.0001);
      log('  ' + carte.fosa.length + ' formation(s) sanitaire(s) avec coordonnées');
    } catch (e) { log('  ⚠ Formations sanitaires non disponibles (' + e.message + ') : la carte est publiée sans elles'); }
  }
  // Pays frontaliers (contours simplifiés de Natural Earth, domaine public : ordinateur\pays-voisins.json)
  try {
    const PV = JSON.parse(fs.readFileSync(path.join(ICI, 'pays-voisins.json'), 'utf8'));
    const bbp = (g) => { const b = [Infinity, Infinity, -Infinity, -Infinity]; g.forEach((r) => { for (let i = 0; i < r.length; i += 2) { b[0] = Math.min(b[0], r[i]); b[2] = Math.max(b[2], r[i]); b[1] = Math.min(b[1], r[i + 1]); b[3] = Math.max(b[3], r[i + 1]); } }); return b; };
    const P = bbp([].concat.apply([], carte.aires.map((a) => a.g)));
    carte.pays = (PV.pays || []).filter((p) => { const b = bbp(p.g); return b[0] < P[2] + 3 && b[2] > P[0] - 3 && b[1] < P[3] + 3 && b[3] > P[1] - 3; });
    if (carte.pays.length) log('  Pays frontaliers sur la carte : ' + carte.pays.map((p) => p.n).join(', '));
  } catch (e) { log('  ⚠ Pays frontaliers non ajoutés à la carte (' + e.message + ')'); }
  // Zones de santé des provinces voisines (contours et noms seulement), pour situer la carte.
  // « voisins_marge » : distance en degrés autour de la province (0 = désactivé ; 1 degré ≈ 110 km).
  const marge = K.voisins_marge == null ? 0.5 : Number(K.voisins_marge);
  if (marge > 0) {
    try {
      const rac = await dhis2(c, 'api/organisationUnits/' + K.racine + '.json', { fields: 'parent[id]' }, J);
      const pays = rac.parent && rac.parent.id;
      if (pays) {
        log('Lecture des zones de santé des provinces voisines…');
        const rv = await dhis2(c, 'api/organisationUnits.json', {
          filter: ['path:like:' + pays, 'path:!like:' + K.racine, 'level:eq:3'], fields: 'name,level,parent[name],geometry', paging: 'false'
        }, J);
        const bb = (g) => { const b = [Infinity, Infinity, -Infinity, -Infinity]; g.forEach((r) => { for (let i = 0; i < r.length; i += 2) { b[0] = Math.min(b[0], r[i]); b[2] = Math.max(b[2], r[i]); b[1] = Math.min(b[1], r[i + 1]); b[3] = Math.max(b[3], r[i + 1]); } }); return b; };
        const P = bb([].concat.apply([], carte.aires.map((a) => a.g)));
        const cadre = [P[0] - marge, P[1] - marge, P[2] + marge, P[3] + marge];
        const ouv = (rv.organisationUnits || []).filter((o) => o.geometry);
        const vz = construireCarte(ouv, null, K.tolerance).zones;
        carte.voisines = vz.filter((z) => { const b = bb(z.g); return b[0] < cadre[2] && b[2] > cadre[0] && b[1] < cadre[3] && b[3] > cadre[1]; });
        log('  ' + carte.voisines.length + ' zone(s) de santé voisine(s) hors province ajoutée(s) à la carte');
      }
    } catch (e) { log('  ⚠ Zones voisines hors province non disponibles (' + e.message + ') : la carte est publiée sans elles'); }
  }
  carte.genere = new Date().toISOString();
  carte.popAnnee = annee;
  carte.popSource = annee ? 'DHIS2 « Population de l’Aire de Santé »' : null;
  // Classeur de population : utilisé s'il est plus récent que DHIS2 (ou à année égale)
  let P = null;
  try { P = K.population_fichier ? lirePopulationFichier(K.population_fichier) : null; } catch (e) { log('  ⚠ Population du classeur ignorée (' + e.message + ')'); }
  if (P && (!annee || !P.annee || Number(P.annee) >= Number(annee))) {
    const cleA = (a) => norm(a.z) + '|' + norm(a.n);
    let trouvees = 0;
    for (const a of carte.aires.concat(carte.sansContour)) {
      const v = P.valeurs[cleA(a)];
      if (v != null) { a.pop = v; trouvees++; } else delete a.pop;
    }
    carte.popAnnee = P.annee; carte.popSource = 'classeur « ' + P.fichier + ' »';
    log('  Population ' + (P.annee || '') + ' du classeur ' + P.fichier + ' : ' + trouvees + ' aires sur ' + carte.aires.length +
      (trouvees < carte.aires.length ? ' (les autres : population inconnue)' : ''));
  }
  return carte;
}

/* ---------- Suivi des contacts (application « Contacts MVE ») ----------
   Même traitement que les requêtes Power Query « DHIS2_Contacts » et « DHIS2_Suivis » du classeur
   « Tableau de bord Contacts MVE », mais lu dans l'API tracker (temps réel). Aucun nom, téléphone ni
   village n'est lu : seulement l'identifiant interne, l'ID contact, le N° Epid du cas source, les dates,
   la zone/aire, le sexe, l'âge et les variables épidémiologiques. */
const CONT_DEFAUT = { programme: 'wyLS271t8Id', etape: 'YIebrtM7xO2', racine: 'wy1lwIP18SL', date_debut: '2026-05-01', duree: 21 };
const CCOLONNES = ['Enrollment', 'ID contact', 'N° Epid cas source', 'Date enregistrement', 'Date dernier contact', 'Zone de santé', 'Aire de santé',
  'Sexe', 'Âge (ans)', 'Âge (mois)', 'Relation avec le cas', 'Circonstance du contact', 'Type de contact', 'Notifié par', 'Début suivi',
  'Fin suivi (J21)', 'Issue', 'Date issue', 'Jours de suivi saisis', 'Symptômes signalés', '1er contact du cas source', 'Extrait le', 'Type de dossier'];
const SCOLONNES = ['Enrollment', 'Date suivi', 'Vu', 'Raison non vu', 'Symptômes', 'Résultat du suivi', 'Issue', 'Dernier jour de suivi', 'Nb fiches', 'Extrait le'];
async function lireContacts(c) {
  const K = Object.assign({}, CONT_DEFAUT, c.contacts || {});
  if (K.desactive) return null;
  log('Lecture du suivi des contacts (programme ' + K.programme + ')…');
  const J = { jeter: true };
  // Libellés des options (l'API analytics du classeur renvoie les noms ; l'API tracker renvoie les codes)
  const meta = await dhis2(c, 'api/programs/' + K.programme + '.json', {
    fields: 'programTrackedEntityAttributes[trackedEntityAttribute[id,optionSet[options[code,name]]]]'
  }, J);
  const OPT = {};
  for (const a of meta.programTrackedEntityAttributes || []) {
    const t = a.trackedEntityAttribute || {}, m = {};
    for (const o of (t.optionSet && t.optionSet.options) || []) m[o.code] = o.name;
    OPT[t.id] = m;
  }
  // La liste des personnes ne renvoie que le type de personne du programme (« Personne1 »). Des contacts ont été créés
  // sous un autre type (« Cas ») : le tableau de bord DHIS2 les compte, pas cette liste. On lit donc d'abord tous les
  // enrôlements (avant les personnes : un contact créé entre les deux lectures n'est pas pris pour un mauvais type).
  let enrolements = [];
  try {
    enrolements = await dhis2Pages(c, 'api/tracker/enrollments', {
      program: K.programme, orgUnits: K.racine, orgUnitMode: 'DESCENDANTS', fields: 'enrollment,trackedEntity,orgUnit,deleted'
    }, ['enrollments', 'instances'], J);
  } catch (e) { log('  ⚠ Liste des enrôlements illisible (' + (e.message || e) + ') : contacts créés sous un autre type non ajoutés.'); }
  const personnes = await dhis2Pages(c, 'api/tracker/trackedEntities', {
    program: K.programme, orgUnits: K.racine, orgUnitMode: 'DESCENDANTS',
    fields: 'attributes[attribute,value],enrollments[enrollment,program,enrolledAt,orgUnit,deleted]'
  }, ['trackedEntities', 'instances'], J);
  const connus = new Set(); // enrôlements déjà reçus avec les personnes
  for (const p of personnes) for (const e of p.enrollments || []) connus.add(e.enrollment);
  const oublies = new Set(), lieux = new Set();
  for (const e of enrolements) if (e.deleted !== true && !connus.has(e.enrollment)) { oublies.add(e.enrollment); lieux.add(e.orgUnit); }
  if (oublies.size) {
    try {
      const ajouts = [];
      for (const lieu of lieux) { // attributs demandés seulement pour les aires concernées
        for (const e of await dhis2Pages(c, 'api/tracker/enrollments', {
          program: K.programme, orgUnits: lieu, orgUnitMode: 'SELECTED', fields: 'enrollment,program,enrolledAt,orgUnit,deleted,attributes[attribute,value]'
        }, ['enrollments', 'instances'], J)) {
          if (!oublies.has(e.enrollment)) continue;
          oublies.delete(e.enrollment);
          ajouts.push({ autreType: true, attributes: e.attributes || [], enrollments: [e] });
        }
      }
      personnes.push(...ajouts);
      log('  ' + ajouts.length + ' contacts créés sous un autre type de personne ajoutés (signalés dans Qualité Contacts)');
    } catch (e) { log('  ⚠ Contacts créés sous un autre type non ajoutés (' + (e.message || e) + ').'); }
  }
  log('  ' + personnes.length + ' personnes lues ; lecture des fiches de suivi…');
  const fiches = await dhis2Pages(c, 'api/tracker/events', {
    program: K.programme, programStage: K.etape, ouMode: 'ACCESSIBLE', occurredAfter: K.date_debut,
    fields: 'event,enrollment,occurredAt,status,dataValues[dataElement,value]'
  }, ['events', 'instances'], J);
  const ous = await dhis2(c, 'api/organisationUnits.json', { filter: 'path:like:' + K.racine, fields: 'id,name,level,ancestors[name,level]', paging: 'false' }, J);
  const nettoie = (t) => (t == null ? null : String(t).replace(/^[a-z]{2} /, '').replace(' Zone de Santé', '').replace(' Aire de Santé', '').trim());
  const niv = (o, n) => (o.level === n ? o.name : ((o.ancestors || []).find((a) => a.level === n) || {}).name);
  const OU = {};
  for (const o of ous.organisationUnits || []) OU[o.id] = { z: nettoie(niv(o, 3)), a: nettoie(niv(o, 4)) };
  const val = (l, k, id) => { const x = (l || []).find((y) => y[k] === id); return x && x.value != null && x.value !== '' ? x.value : null; };
  const lib = (codes, v) => (v == null || v === '' ? null : (Object.prototype.hasOwnProperty.call(codes, String(v)) ? codes[String(v)] : String(v)));
  const prio = (vals, ordre) => ordre.find((o) => vals.includes(o)) ?? null;
  const OUINON = { true: 'Oui', false: 'Non' }, SYMPT = { O: 'Oui', N: 'Non', JNCP: 'Je ne sais pas' };
  const RAISON = { Ab: 'Absence', PDV: 'Perdu de vue (non vu 48 h)', D: 'Déplacé', JV: 'Jamais vu', RR: 'Réticence/Refus', DCD: 'Décédé(e)', TZS: 'Transféré vers une autre ZS' };
  const RESULTAT = { NC: 'Non cas', CS: 'Contact devenu suspect', CM: 'Confirmé', RC: 'Recyclé', DB: 'Doublon', Autre: 'Autre' };
  const extrait = maintenantSerie();

  // --- Requête DHIS2_Suivis : une ligne par contact et par jour ---
  const groupes = new Map();
  for (const e of fiches) {
    if (e.deleted === true || !e.enrollment || e.status === 'SCHEDULE' || e.status === 'SKIPPED') continue;
    const dv = e.dataValues || [], V = (id) => val(dv, 'dataElement', id);
    const date = enSerie(V('YErKiJ9fvXj')) ?? enSerie(e.occurredAt);
    if (date == null) continue;
    const res = lib(RESULTAT, V('xJ4Lfaz8i6R')), raison = lib(RAISON, V('HLR2jTQTUJN'));
    const f = {
      vu: lib(OUINON, V('a9PXWLKqQQG')), raison, sympt: lib(SYMPT, V('L0lvdD4XWzk')), res,
      issue: res === 'Confirmé' ? 'Confirmé' : res === 'Contact devenu suspect' ? 'Devenu suspect' : raison === 'Décédé(e)' ? 'Décédé'
        : raison === 'Transféré vers une autre ZS' ? 'Transféré autre ZS' : res === 'Doublon' ? 'Doublon' : null,
      dernier: lib(OUINON, V('RLo66HizupL'))
    };
    const cle = e.enrollment + '|' + date;
    if (!groupes.has(cle)) groupes.set(cle, { enr: e.enrollment, date, l: [] });
    groupes.get(cle).l.push(f);
  }
  const suivis = [...groupes.values()].map((g) => {
    const L = (k) => g.l.map((x) => x[k]);
    return {
      'Enrollment': g.enr, 'Date suivi': g.date, 'Vu': prio(L('vu'), ['Oui', 'Non']), 'Raison non vu': L('raison').find((x) => x != null) ?? null,
      'Symptômes': prio(L('sympt'), ['Oui', 'Je ne sais pas', 'Non']),
      'Résultat du suivi': prio(L('res'), ['Confirmé', 'Contact devenu suspect', 'Doublon', 'Recyclé', 'Autre', 'Non cas']),
      'Issue': prio(L('issue'), ['Confirmé', 'Devenu suspect', 'Décédé', 'Transféré autre ZS', 'Doublon']),
      'Dernier jour de suivi': prio(L('dernier'), ['Oui', 'Non']), 'Nb fiches': g.l.length, 'Extrait le': extrait
    };
  }).sort((a, b) => (a.Enrollment < b.Enrollment ? -1 : a.Enrollment > b.Enrollment ? 1 : a['Date suivi'] - b['Date suivi']));
  const parEnr = new Map();
  for (const s of suivis) { if (!parEnr.has(s.Enrollment)) parEnr.set(s.Enrollment, []); parEnr.get(s.Enrollment).push(s); }

  // --- Requête DHIS2_Contacts : une ligne par contact ---
  const debut = enSerie(K.date_debut), fin = Math.floor(extrait) + 1;
  const nombre = (t) => (t == null || t === '' || isNaN(+t) ? null : +t);
  const sansNumero = (t) => { if (t == null || t === '') return null; const s = String(t).trim(), p = s.indexOf('.'); return p > 0 && p <= 2 && !isNaN(+s.slice(0, p)) ? s.slice(p + 1).trim() : s; };
  const lignes = [];
  for (const p of personnes) {
    const A = (id) => { const v = val(p.attributes, 'attribute', id); return v == null ? null : lib(OPT[id] || {}, v); };
    for (const e of p.enrollments || []) {
      if (e.deleted === true || (e.program && e.program !== K.programme)) continue;
      const de = enSerie(e.enrolledAt);
      if (de == null || de < debut || de > fin) continue;
      const dc = enSerie(A('rFE7EHPn5S8')), ou = OU[e.orgUnit] || { z: null, a: null };
      const deb = dc == null || (de != null && dc > de) ? de : dc;
      const S = parEnr.get(e.enrollment) || [];
      const prem = S.filter((s) => s.Issue != null).sort((a, b) => a['Date suivi'] - b['Date suivi'])[0];
      const rel = A('doL36yFlRUG'), epid = A('tBvV2SfZxOf');
      lignes.push({
        'Enrollment': e.enrollment, 'ID contact': A('nRK12xQqtxf'), 'N° Epid cas source': epid == null ? null : String(epid).trim().toUpperCase() || null,
        'Date enregistrement': de, 'Date dernier contact': dc, 'Zone de santé': ou.z, 'Aire de santé': ou.a, 'Sexe': A('a4OXn5u2eJy'),
        'Âge (ans)': nombre(A('ANjgCylgyBb')), 'Âge (mois)': nombre(A('g8Rqc96GGGi')), 'Relation avec le cas': rel == null ? null : String(rel).trim(),
        'Circonstance du contact': sansNumero(A('HVRjyIknBzc')), 'Type de contact': sansNumero(A('wmhOOHWkk0l')), 'Notifié par': A('h0U3OJRhR3Z'),
        'Début suivi': deb, 'Fin suivi (J21)': deb == null ? null : deb + K.duree, 'Issue': prem ? prem.Issue : null, 'Date issue': prem ? prem['Date suivi'] : null,
        'Jours de suivi saisis': S.length, 'Symptômes signalés': S.some((s) => s['Symptômes'] === 'Oui') ? 'Oui' : 'Non', '1er contact du cas source': 'Non', 'Extrait le': extrait,
        'Type de dossier': p.autreType ? 'Autre type' : null,
        'Nom et prénom du contact': A('luaR4AtJPBC') // en mémoire seulement (chaînes de transmission) : jamais publié
      });
    }
  }
  if (!lignes.length) { log('  (aucun contact lisible avec ce compte : application Contacts non mise à jour)'); return null; }
  lignes.sort((a, b) => a['Date enregistrement'] - b['Date enregistrement'] || (a.Enrollment < b.Enrollment ? -1 : a.Enrollment > b.Enrollment ? 1 : 0));
  const vus = new Set();
  for (const o of lignes) { const k = o['N° Epid cas source']; if (k && !vus.has(k)) { vus.add(k); o['1er contact du cas source'] = 'Oui'; } }
  const T = (cols, l) => [cols].concat(l.map((o) => cols.map((k) => (o[k] === undefined ? null : o[k]))));
  return { contacts: T(CCOLONNES, lignes), suivis: T(SCOLONNES, suivis), n: lignes.length, nS: suivis.length,
    contactsNoms: T(CCOLONNES.concat(['Nom et prénom du contact']), lignes) };
}

/* ---------- Prise en charge et statut final (application « Prise en charge MVE ») ----------
   Programme « MVE - Notification d'alerte et investigation de cas » (wDFB7FFlYQM), lu dans l'API tracker
   (temps réel) : étapes « Statut final du patient » (kOyiPgabAuY), « Prise en charge » (rMvKKqab4bW) et
   « Résultat Laboratoire » (r7nrCHTBI5P, pour la classification finale). Sont gardés : les patients
   classés confirmés ou probables, et tous ceux qui ont une fiche Statut final ou Prise en charge.
   Aucun nom, téléphone ni adresse n'est lu : seulement le N° Epid (pour retrouver le dossier dans
   DHIS2 Capture), l'identifiant interne, la zone/aire, le sexe, l'âge, les dates et les variables cliniques. */
const PEC_DEFAUT = { programme: 'wDFB7FFlYQM', etape_statut: 'kOyiPgabAuY', etape_pec: 'rMvKKqab4bW', etape_labo: 'r7nrCHTBI5P', racine: 'wy1lwIP18SL' };
const PCOLONNES = ['Enrollment', 'N° Epid', 'Zone de santé', 'Aire de santé', 'Sexe', 'Âge (ans)', 'Âge (mois)', 'Date notification',
  'Date début symptômes', 'Classification finale', 'Date résultat labo',
  'Fiche statut final', 'Statut final', 'Date confirmation', 'Signes hémorragiques', 'Hôpital', 'Date sortie isolement', 'Date sortie hôpital',
  'Date décès', 'Lieu décès',
  'Fiche prise en charge', 'Date admission', 'Date sortie', 'Statut sortie', 'Statut avant admission', 'Provenance', 'Référé par',
  'Date référencement', 'CTE', 'Nutrition admission', 'Mental admission', 'Nutrition sortie', 'Mental sortie', 'Appétit', 'Malnutrition',
  'Vaccination Ebola', 'Soutien psychosocial', 'Thérapie spécifique', 'Comorbidités', 'Signes cliniques', 'Traitements', 'Complications',
  'Extrait le', 'Alerte décès'];
// Éléments de données utilisés (identifiants DHIS2)
const PEC_E = {
  // Statut final
  statut: 'Za0cx3pmcWW', dConf: 'L1jSKwWq5uI', hemo: 'jieNzfUp3E8', hopital: 'nn8NlQdUlI6', dSortIso: 'W2u38gg9Jy8',
  dSortHop: 'wIY8Kv2oWec', dDeces: 'x1aazi4fgKO', lieuDeces: 'sHEARVNufMJ',
  // Prise en charge
  dAdm: 'KGsTJ4jV7Fb', dSortie: 'Xy5J5MGpaZ7', sortie: 'WKZu0kp6wWu', avant: 'AawdHKqaXcj', prov: 'CJaBDAUQ0kr', ess: 'WYC6skPbCLk',
  dRef: 'Zzj4MptjCuJ', cte: 'eFA1FPYnvsj', nutA: 'Yj1d5D1XTGd', menA: 'H3YoBRZEIBF', nutS: 'IoNqt5m4bBq', menS: 'thTAuuVyTvN',
  appetit: 'zlTO703biYV', malnut: 'iiTaRM5kS12', vacc: 'wcPpsQhBslQ', psy: 'wTOkMujbJMk', therapie: 'kzCVzz25yak',
  comorb: 'OtN3T5269JX', signes: 'ouDF66Xpr6l', traitements: 'Ur8uporuLon', infSec: 'EM4mZ4hVBJN', neuro: 'rvX9rZ3DGn8',
  // Résultat Laboratoire
  classif: 'D6kduc7OZnS', resFinal: 'j6xabrRDJuo'
};
// Complications oui/non de la fiche Prise en charge (libellé court publié)
const PEC_COMPLICATIONS = {
  XHWblzOHA1D: 'Troubles électrolytiques', ss954aBYZkQ: 'Insuffisance rénale aiguë', YVFQDHfjn6w: 'Insuffisance hépatique',
  fCxsvDglcFb: 'Insuffisance respiratoire', moGezRg57aS: 'Cardio-vasculaires', Y6LdjASp61q: 'Coagulopathie / hémorragie sévère',
  XkukXZ59cXZ: 'Anémie', dwBhELKduIb: 'Choc hypovolémique', JNqyMSY3YS4: 'Atteinte digestive', h87c6UTATv3: 'Complications gynéco-obstétricales'
};
// Attributs de la personne
const PEC_A = { epid: 'tBvV2SfZxOf', sexe: 'a4OXn5u2eJy', age: 'ANjgCylgyBb', ageM: 'g8Rqc96GGGi', dds: 'uZZDLTjD15t', notif: 'brwGQexOEy6' };

/* Construction des lignes (fonction pure, sans accès réseau) */
function construirePEC(K, opt, attrOpt, evS, evC, evR, personnes, OU, extrait, decesNotifies) {
  // v62 : alertes validées de nature « Décès » (lues par Suivi MVE) ; null si elles n'ont pas été lues en direct
  const morts = decesNotifies ? new Set(decesNotifies) : null;
  const val = (l, k, id) => { const x = (l || []).find((y) => y[k] === id); return x && x.value != null && x.value !== '' ? x.value : null; };
  const lib = (id, v) => { if (v == null) return null; const m = opt[id] || {}; return Object.prototype.hasOwnProperty.call(m, v) ? m[v] : String(v); };
  const libs = (id, v) => (v == null ? null : String(v).split(',').map((x) => x.trim()).filter(Boolean).map((x) => lib(id, x)).join('; ') || null);
  const oui = (v) => (v === 'true' ? 'Oui' : v === 'false' ? 'Non' : null);
  const nombre = (t) => (t == null || t === '' || isNaN(+t) ? null : +t);
  const vivants = (l) => (l || []).filter((e) => e.deleted !== true && e.status !== 'SCHEDULE' && e.status !== 'SKIPPED' && e.enrollment);
  const parEnr = (l) => { const m = new Map(); for (const e of vivants(l)) { if (!m.has(e.enrollment)) m.set(e.enrollment, []); m.get(e.enrollment).push(e); } return m; };
  const S = parEnr(evS), C = parEnr(evC), R = parEnr(evR);
  // Une seule fiche par étape attendue (non répétable) : la plus récemment modifiée l'emporte si plusieurs
  const derniere = (l) => (l || []).slice().sort((a, b) => String(a.updatedAt || a.occurredAt).localeCompare(String(b.updatedAt || b.occurredAt))).pop() || null;
  const enrInfo = new Map();
  for (const p of personnes || []) for (const e of p.enrollments || []) if (e.deleted !== true) enrInfo.set(e.enrollment, { p, e });
  const enrs = new Set([...S.keys(), ...C.keys()]);
  for (const [enr, l] of R) if (l.some((e) => ['CC', 'CP'].includes(val(e.dataValues, 'dataElement', PEC_E.classif)))) enrs.add(enr);
  const lignes = [];
  for (const enr of enrs) {
    const info = enrInfo.get(enr); if (!info) continue;
    const { p, e } = info;
    const A = (id) => val(p.attributes, 'attribute', id);
    const s = derniere(S.get(enr)), c = derniere(C.get(enr));
    const VS = (id) => (s ? val(s.dataValues, 'dataElement', id) : null), VC = (id) => (c ? val(c.dataValues, 'dataElement', id) : null);
    // Classification finale : la plus récente des fiches labo qui en ont une ; date = premier résultat « Cas confirmé »
    const labos = (R.get(enr) || []).filter((x) => val(x.dataValues, 'dataElement', PEC_E.classif)).sort((a, b) => String(a.occurredAt).localeCompare(String(b.occurredAt)));
    const cl = labos.length ? val(labos[labos.length - 1].dataValues, 'dataElement', PEC_E.classif) : null;
    const conf = labos.find((x) => val(x.dataValues, 'dataElement', PEC_E.classif) === 'CC');
    const comp = Object.keys(PEC_COMPLICATIONS).filter((id) => VC(id) === 'true').map((id) => PEC_COMPLICATIONS[id]);
    if (VC(PEC_E.infSec)) comp.push('Infection secondaire : ' + libs(PEC_E.infSec, VC(PEC_E.infSec)));
    if (VC(PEC_E.neuro)) comp.push('Atteinte neurologique : ' + libs(PEC_E.neuro, VC(PEC_E.neuro)));
    const noComp = Object.keys(PEC_COMPLICATIONS).some((id) => VC(id) === 'false');
    const ou = OU[e.orgUnit] || { z: null, a: null };
    const epid = A(PEC_A.epid), sx = A(PEC_A.sexe);
    const o = {
      'Enrollment': enr, 'N° Epid': epid ? String(epid).trim().toUpperCase() : null, 'Zone de santé': ou.z, 'Aire de santé': ou.a,
      'Sexe': sx ? lib('a:' + PEC_A.sexe, sx) : null, 'Âge (ans)': nombre(A(PEC_A.age)), 'Âge (mois)': nombre(A(PEC_A.ageM)),
      'Date notification': enSerie(A(PEC_A.notif)) ?? enSerie(e.enrolledAt), 'Date début symptômes': enSerie(A(PEC_A.dds)),
      'Classification finale': cl ? lib(PEC_E.classif, cl) : null, 'Date résultat labo': conf ? enSerie(conf.occurredAt) : null,
      'Fiche statut final': s ? (s.status === 'COMPLETED' ? 'Complétée' : 'Non complétée') : null,
      'Statut final': lib(PEC_E.statut, VS(PEC_E.statut)), 'Date confirmation': enSerie(VS(PEC_E.dConf)),
      'Signes hémorragiques': lib(PEC_E.hemo, VS(PEC_E.hemo)), 'Hôpital': VS(PEC_E.hopital), 'Date sortie isolement': enSerie(VS(PEC_E.dSortIso)),
      'Date sortie hôpital': enSerie(VS(PEC_E.dSortHop)), 'Date décès': enSerie(VS(PEC_E.dDeces)), 'Lieu décès': lib(PEC_E.lieuDeces, VS(PEC_E.lieuDeces)),
      'Fiche prise en charge': c ? (c.status === 'COMPLETED' ? 'Complétée' : 'Non complétée') : null,
      'Date admission': enSerie(VC(PEC_E.dAdm)), 'Date sortie': enSerie(VC(PEC_E.dSortie)), 'Statut sortie': lib(PEC_E.sortie, VC(PEC_E.sortie)),
      'Statut avant admission': lib(PEC_E.avant, VC(PEC_E.avant)), 'Provenance': lib(PEC_E.prov, VC(PEC_E.prov)), 'Référé par': VC(PEC_E.ess),
      'Date référencement': enSerie(VC(PEC_E.dRef)), 'CTE': VC(PEC_E.cte), 'Nutrition admission': lib(PEC_E.nutA, VC(PEC_E.nutA)),
      'Mental admission': lib(PEC_E.menA, VC(PEC_E.menA)), 'Nutrition sortie': lib(PEC_E.nutS, VC(PEC_E.nutS)), 'Mental sortie': lib(PEC_E.menS, VC(PEC_E.menS)),
      'Appétit': lib(PEC_E.appetit, VC(PEC_E.appetit)), 'Malnutrition': lib(PEC_E.malnut, VC(PEC_E.malnut)), 'Vaccination Ebola': lib(PEC_E.vacc, VC(PEC_E.vacc)),
      'Soutien psychosocial': oui(VC(PEC_E.psy)), 'Thérapie spécifique': oui(VC(PEC_E.therapie)), 'Comorbidités': libs(PEC_E.comorb, VC(PEC_E.comorb)),
      'Signes cliniques': libs(PEC_E.signes, VC(PEC_E.signes)), 'Traitements': libs(PEC_E.traitements, VC(PEC_E.traitements)),
      'Complications': comp.length ? comp.join('; ') : noComp ? 'Aucune' : null, 'Extrait le': extrait,
      'Alerte décès': morts ? (morts.has(enr) ? 'Oui' : 'Non') : null
    };
    lignes.push(o);
  }
  const cle = (o) => o['Date admission'] ?? o['Date résultat labo'] ?? o['Date notification'] ?? Infinity;
  lignes.sort((a, b) => cle(a) - cle(b) || (a.Enrollment < b.Enrollment ? -1 : 1));
  return { table: [PCOLONNES].concat(lignes.map((o) => PCOLONNES.map((k) => (o[k] === undefined ? null : o[k])))), n: lignes.length,
    nS: lignes.filter((o) => o['Fiche statut final']).length, nC: lignes.filter((o) => o['Fiche prise en charge']).length };
}

async function lirePEC(c, decesNotifies) {
  const K = Object.assign({}, PEC_DEFAUT, c.pec || {});
  if (K.desactive) return null;
  K.programme = (c.pec && c.pec.programme) || c.programme || K.programme;
  const debut = K.date_debut || c.date_debut || '2026-05-01';
  log('Lecture de la prise en charge et du statut final des patients (programme ' + K.programme + ')…');
  const J = { jeter: true };
  // Libellés des options (l'API tracker renvoie les codes)
  const meta = await dhis2(c, 'api/programs/' + K.programme + '.json', {
    fields: 'programStages[id,programStageDataElements[dataElement[id,optionSet[options[code,name]]]]],programTrackedEntityAttributes[trackedEntityAttribute[id,optionSet[options[code,name]]]]'
  }, J);
  const opt = {};
  for (const st of meta.programStages || []) for (const d of st.programStageDataElements || []) {
    const m = {}; for (const o of (d.dataElement.optionSet && d.dataElement.optionSet.options) || []) m[o.code] = o.name; opt[d.dataElement.id] = m;
  }
  for (const a of meta.programTrackedEntityAttributes || []) {
    const t = a.trackedEntityAttribute || {}, m = {}; for (const o of (t.optionSet && t.optionSet.options) || []) m[o.code] = o.name; opt['a:' + t.id] = m;
  }
  const champs = 'event,enrollment,trackedEntity,orgUnit,occurredAt,updatedAt,status,deleted,dataValues[dataElement,value]';
  const lireEtape = async (etape) => {
    let derniere = null;
    for (const mode of [{ orgUnit: K.racine, orgUnitMode: 'DESCENDANTS' }, { orgUnit: K.racine, ouMode: 'DESCENDANTS' }, { orgUnitMode: 'ACCESSIBLE' }]) { // DHIS2 2.41+ puis 2.40
      try { return await dhis2Pages(c, 'api/tracker/events', Object.assign({ program: K.programme, programStage: etape, occurredAfter: debut, fields: champs }, mode), ['events', 'instances'], J); }
      catch (e) { derniere = e; }
    }
    throw derniere || new Error('lecture impossible');
  };
  const evS = await lireEtape(K.etape_statut), evC = await lireEtape(K.etape_pec), evR = await lireEtape(K.etape_labo);
  log('  ' + evS.length + ' fiches Statut final, ' + evC.length + ' fiches Prise en charge, ' + evR.length + ' résultats de laboratoire ; lecture des patients…');
  // Personnes concernées seulement (sexe, âge, N° Epid, dates) : par lots de 100
  const ids = Array.from(new Set(evS.concat(evC, evR).map((e) => e.trackedEntity).filter(Boolean)));
  const personnes = [];
  let sep = ','; // DHIS2 2.41+ : identifiants séparés par des virgules ; 2.40 : points-virgules
  for (let i = 0; i < ids.length; i += 100) {
    const lot = ids.slice(i, i + 100);
    const lire = (s) => dhis2(c, 'api/tracker/trackedEntities', {
      program: K.programme, trackedEntities: lot.join(s), orgUnitMode: 'ACCESSIBLE', paging: 'false',
      fields: 'trackedEntity,attributes[attribute,value],enrollments[enrollment,program,enrolledAt,orgUnit,deleted]'
    }, J);
    let rep;
    try { rep = await lire(sep); } catch (e) { if (i > 0) throw e; sep = ';'; rep = await lire(sep); }
    personnes.push(...(rep.trackedEntities || rep.instances || []));
  }
  const ous = await dhis2(c, 'api/organisationUnits.json', { filter: 'path:like:' + K.racine, fields: 'id,name,level,ancestors[name,level]', paging: 'false' }, J);
  const nettoie = (t) => (t == null ? null : String(t).replace(/^[a-z]{2} /, '').replace(' Zone de Santé', '').replace(' Aire de Santé', '').trim());
  const niv = (o, n) => (o.level === n ? o.name : ((o.ancestors || []).find((a) => a.level === n) || {}).name);
  const OU = {};
  for (const o of ous.organisationUnits || []) OU[o.id] = { z: nettoie(niv(o, 3)), a: nettoie(niv(o, 4)) };
  const r = construirePEC(K, opt, null, evS, evC, evR, personnes, OU, maintenantSerie(), decesNotifies);
  if (!decesNotifies) log('  (alertes « Décès » non lues en direct : lieu des décès non calculé dans Prise en charge)');
  if (!r.n) { log('  (aucun patient lisible avec ce compte : application Prise en charge non mise à jour)'); return null; }
  return r;
}

/* ---------- Synthèses des cas confirmés (onglet « Fiches » de Suivi MVE) ----------
   Pour chaque patient ayant un résultat de laboratoire classé « Cas confirmé », les variables utiles à la
   synthèse (identification, alerte, clinique, soins, exposition, laboratoire) sont lues dans l'API tracker.
   Données nominatives : elles sont publiées à part (syntheses.enc), chiffrées pour les seuls appareils activés
   (« Codes fiches.bat », codes-fiches.js). Le mot de passe d'équipe ne les ouvre pas. Sans appareil activé, rien n'est publié. */
const SYN_DEFAUT = { etape_notif: 'njs9IDEFVtC', etape_invest: 'fqrtWpCo7za', etape_prel: 'GO2aLxqhDIS', etape_labo: 'r7nrCHTBI5P', etape_statut: 'kOyiPgabAuY', etape_pec: 'rMvKKqab4bW', racine: 'wy1lwIP18SL' };
const SYN_SIGNES = { // fiche d'investigation (Oui/Non/Inconnu) → signe
  uW3XFH8TQGE: 'FV', xATq2Gnt48G: 'VOM', Pjk2zRsdLEv: 'DIA', g2QJ4LWuq1C: 'FAT', Tx8c73ce6aM: 'AN', b8xk2fUpDJW: 'DA', nWQTYlESutQ: 'DT', Md2huYIGTVz: 'DM',
  rz62AplSFBq: 'DART', ZwlwHsvxPA3: 'CEP', yyO9jnRFOGi: 'TX', YqB6XFinV96: 'DR', gYjLHLg4aKl: 'DAV', XVT7aqxKHWr: 'MG', nOO7SYZyiQW: 'ICT', YiPtWfly9Ez: 'CONJ',
  d10KIvpK0EI: 'EC', ldhjvqenJg7: 'HQ', nkfiaF6oPzF: 'DRO', vwS0SsOqCz9: 'COMA', fjXyHX02I8c: 'CONF', Zo7ub67Rrgi: 'AU', HrFOPwqKxoV: 'SAIGN',
  pwNocbwvO0o: 'GENCIVES', P4NtfDfMXGF: 'INJECTION', N50wDaI6H1r: 'EPISTAXIS', BYkTKut1D8V: 'MELENA', Gutl308P6Pl: 'HEMATEMESE', CAc3ukCz5bO: 'VOMITO',
  DDqvNQMLhr8: 'HEMOPTYSIE', h3S0yXBubcf: 'VAGINAL', f0yTueLYdns: 'PURPURA', dAz5xxYB17Y: 'HEMATURIE', iEF9QVbZp7U: 'HEMOAUTRE'
};
// Consultations / hospitalisations 1 à 5 : début, fin, établissement, zone, aire, mode, isolement
const SYN_HOSP = [
  ['iqzegp0UVNC', 'bpAyJBssAQG', 'sRCOxZrDZkv', 'y8Yv0WaxsJA', 'DZPLMxqiSQ4', 'XKYkYebEzUA', 'ezBaxYeij9w'],
  ['QPQTm64JOrt', 'EKjS2CrTA9k', 'qzxYwDhdC9U', 'dGQXASWUraV', 'GCRt6KUIEuw', 'GnwxFRJZX4I', 'aewxHdumq23'],
  ['zzw1DqwW3DY', 'N1R60IDuYZb', 'UXJdneF5k5a', 'B79hyI2Qj2h', 'qyLQTCIrS8C', 'kAhxweQ1qSr', 'GxfGnssp1YU'],
  ['MhWvM2jHEvL', 'Ln4X1Zf5Zjc', 'CR8ObDKOAOY', 'WvN7WaKfdbw', 'ywE0puazQqK', 'd8VJBKH9YXT', 'C2gzyTxUOX8'],
  ['z2JnDHQ1AsO', 'TyBGlX3RdBo', 'oUXGvG2oOu6', 'YBvQztUJX5E', 'zEcxZufagdV', 'f5CLgT6RUWl', 'nMWZTZwENBT']];
// Malades rencontrés : nom, lien, cas Ebola, N°, début, fin, zone, aire, vivant/décédé, décès, types de contact
const SYN_MALADES = [
  ['J1l3uRoAzwB', 'hOqgFC3f94P', 'zRjqyRtZ1wP', 'juFCyWuWb7O', 'CsvqTBdiwmg', 'qrsylrvJZD1', 'nzKJyAsTGI6', 'RYjURNWfBh1', 'vbHBWGZw0JG', 'lBNyMaP4gmt', 'fRj81KZWlYh'],
  ['ZWlx0dEtqPn', 'G0ZffCGhRT4', 'AbaLtX2ZAV7', 'BTwRnbjnv5T', 'RrSouz8Kl1t', 'uBnzUw3dxT8', 'X7jzmgBYDzq', 'zvsJewqnZZy', 'WtwlXVRuiFn', 'jZvtQzj9x6G', 'p3Q777nIVgO'],
  ['LxpcP9L2Kw1', 'bB5L6Hq3ZXR', 'gffeaEUBiMv', 'R0SprqI4Rn8', 'f1M7R4QPdHV', 'da3hsWvQYYu', 'iVvTblKX2cR', 'FkQmEwDMWJv', 'oNvaRaDDDa5', 'wGbXci6R11Q', 'n4Q7i25na0z']];
// Funérailles : nom, lien, cas Ebola, N°, début, fin, zone, aire, corps touché
const SYN_FUNER = [
  ['kWjBo4LWFDx', 'kxd7FdpnSbj', 'BGqme695oSW', 'ycGobfOZGmD', 'ZzYRW0F2c5I', 'CoNokQLGgpl', 'TjHQArlEbTu', 'SORhaYa0Wun', 'SW7zmvX9Vee'],
  ['Aq1wQhElzP5', 'IvV3iamoPz6', 'DmLuwIU0gWh', 'qaIwC0Zn18l', 'AEli3zelaGH', 'sPP1jdtfIoN', 'Gdm2A4TJfHi', 'TDuf0ruCsqc', 'P8TAPKXAK2E']];
const SYN_ANIMAUX = { fq5cNcnKcy9: 'chauves-souris', alu85ZZRCZE: 'singes', UvQLouw66ol: 'rongeurs', DsFScQg6CB3: 'volaille ou oiseaux sauvages', bAFp6CfuKui: 'vaches, chèvres ou moutons' };

/* Construction des fiches (fonction pure, sans accès réseau) */
function construireSyntheses(K, opt, personnes, OU, fuseau) {
  const val = (l, k, id) => { const x = (l || []).find((y) => y[k] === id); return x && x.value != null && String(x.value).trim() !== '' ? String(x.value).trim() : undefined; };
  const lib = (id, v) => { if (v === undefined) return undefined; const m = opt[id] || {}; return Object.prototype.hasOwnProperty.call(m, v) ? m[v] : v; };
  const lieu = (t) => (t == null ? undefined : String(t).replace(/^[a-z]{2} /, '').replace(/ Zone_de_sante$| Zone de Sant[ée]$| Aire de Sant[ée]$| Province$/i, '').trim() || undefined);
  const bool = (v) => (v === 'true' ? true : v === 'false' ? false : undefined);
  const nombre = (v) => (v === undefined || isNaN(+v) ? undefined : +v);
  const jour = (v) => (v === undefined ? undefined : (String(v).match(/^\d{4}-\d{2}-\d{2}/) || [undefined])[0]);
  // Date et heure : un instant UTC (« …Z ») est converti en heure locale ; sinon l'heure saisie est gardée
  const local = (v) => {
    if (v === undefined) return undefined;
    if (!/(Z|[+-]\d{2}:?\d{2})$/.test(v) || !/T/.test(v)) return v.slice(0, 16);
    const p = {}, d = new Date(v); if (isNaN(d)) return undefined;
    for (const x of new Intl.DateTimeFormat('en-GB', { timeZone: fuseau, hourCycle: 'h23', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit' }).formatToParts(d)) p[x.type] = x.value;
    return p.year + '-' + p.month + '-' + p.day + 'T' + p.hour + ':' + p.minute;
  };
  const propre = (o) => { // retire les champs vides
    for (const k of Object.keys(o)) { const v = o[k]; if (v === undefined || v === null || (Array.isArray(v) && !v.length) || (typeof v === 'object' && !Array.isArray(v) && !Object.keys(v).length)) delete o[k]; }
    return o;
  };
  const cas = [];
  for (const p of personnes) for (const e of p.enrollments || []) {
    if (e.deleted === true || (e.program && e.program !== K.programme)) continue;
    const evs = (e.events || []).filter((v) => v.deleted !== true && v.status !== 'SCHEDULE' && v.status !== 'SKIPPED');
    const etape = (s) => evs.filter((v) => v.programStage === s).sort((a, b) => String(a.updatedAt || a.occurredAt).localeCompare(String(b.updatedAt || b.occurredAt))).pop();
    const lire = (v) => (x) => (v ? val(v.dataValues, 'dataElement', x) : undefined);
    const labos = evs.filter((v) => v.programStage === K.etape_labo);
    if (!labos.some((v) => lire(v)('D6kduc7OZnS') === 'CC')) continue; // cas confirmés seulement
    const A = (x) => val(p.attributes, 'attribute', x);
    const N = lire(etape(K.etape_notif)), I = lire(etape(K.etape_invest)), S = lire(etape(K.etape_statut)), C = lire(etape(K.etape_pec));
    const ou = OU[e.orgUnit] || {}, sx = A('a4OXn5u2eJy');
    // Transfert : l'unité responsable du patient (« programOwners ») n'est plus celle de l'enregistrement
    const resp = ((p.programOwners || []).find((o) => o.program === K.programme) || {}).orgUnit;
    let transf;
    if (resp && resp !== e.orgUnit) {
      const r = OU[resp];
      if (!r) transf = { niv: 'inconnu' }; // unité que ce compte ne peut pas lire
      else if (r.z !== ou.z || r.p !== ou.p) transf = propre({ niv: 'zs', z: r.z, a: r.a, prov: r.p, ou: r.n });
      else if (r.a !== ou.a) transf = propre({ niv: 'as', z: r.z, a: r.a, prov: r.p, ou: r.n });
    }
    // Lieu d'enregistrement du patient, s'il diffère de celui de l'inscription : c'est là que la Synthèse compte le cas (v58)
    const re = K.lieu_cas !== 'notification' && p.orgUnit && p.orgUnit !== e.orgUnit ? OU[p.orgUnit] : null;
    const cs = re && re.z && (re.z !== ou.z || re.a !== ou.a) ? propre({ z: re.z, a: re.a }) : undefined;
    // Pourquoi la Synthèse (indicateur DHIS2 « Cas confirmés** », rBeoKuRdbtw) ne compte pas ce cas ; vide s'il est compté
    const concl = N('KhsBtTYkFZd'), ecart = [];
    if (concl !== 'VAL') ecart.push(concl === undefined ? 'conclusion de l’alerte non renseignée' : 'alerte non validée (conclusion : ' + lib('KhsBtTYkFZd', concl) + ')');
    if (!labos.some((v) => lire(v)('j6xabrRDJuo') === 'POS')) ecart.push('aucun résultat de laboratoire positif');
    if (A('tBvV2SfZxOf') === undefined) ecart.push('N° Epid manquant');
    if (sx === undefined) ecart.push('sexe non renseigné');
    const zs = (x) => lieu(lib(x, I(x)));
    // Signes : « Oui » de la fiche d'investigation, complétés par la liste cochée à la notification
    const signes = Object.keys(SYN_SIGNES).filter((x) => I(x) === 'O').map((x) => SYN_SIGNES[x]);
    for (const s of String(N('qdhYjojAAXd') || '').split(',')) {
      const x = s.trim(), de = Object.keys(SYN_SIGNES).find((k) => SYN_SIGNES[k] === x);
      if (x && !signes.includes(x) && !(de && I(de) === 'N')) signes.push(x);
    }
    const prels = evs.filter((v) => v.programStage === K.etape_prel);
    const labo = labos.map((v) => {
      const R = lire(v), n = R('lj0Zv0vbUN5'), q = prels.filter((z) => n && lire(z)('lj0Zv0vbUN5') === n), Q = lire(q.length === 1 ? q[0] : null), RQ = (x) => (R(x) !== undefined ? R(x) : Q(x));
      const nl = R('q0Ikw4jEbmP');
      return propre({ n, type: RQ('USnTDONKNN8') === undefined ? undefined : RQ('USnTDONKNN8').split(',').map((x) => lib('USnTDONKNN8', x.trim())).join(' et '), id: RQ('hRDXEdSBqNF'), dp: jour(RQ('CxQAC5LkMtn')),
        rec: jour(R('HBw0c2Cg8GU')), an: jour(R('BTMKxJvLTer')), nom: nl === undefined || nl === 'AUT' ? R('yiYkTcTRZ2M') : lib('q0Ikw4jEbmP', nl), res: R('j6xabrRDJuo'), cl: R('D6kduc7OZnS'), pat: RQ('nniQIfMGBDC') });
    }).sort((a, b) => String(a.dp || a.an || '9').localeCompare(String(b.dp || b.an || '9')) || (parseInt(a.n, 10) || 99) - (parseInt(b.n, 10) || 99));
    const malades = SYN_MALADES.map((m) => propre({ nom: I(m[0]), lien: I(m[1]), ebola: /^(O|true|oui)/i.test(I(m[2]) || '') || undefined, epid: I(m[3]), d: jour(I(m[4])), f: jour(I(m[5])), zs: zs(m[6]), as: I(m[7]),
      vivant: I(m[8]), dDeces: jour(I(m[9])), types: (I(m[10]) || '').split(',').filter(Boolean) })).filter((o) => Object.keys(o).length);
    const funers = SYN_FUNER.map((m) => propre({ nom: I(m[0]), lien: I(m[1]), epid: I(m[3]), d: jour(I(m[4])), f: jour(I(m[5])), zs: zs(m[6]), as: I(m[7]), corps: bool(I(m[8])) })).filter((o) => Object.keys(o).length);
    const exp = propre({ connu: I('LBfeec0JRWz'), suivi: I('IAQSNPOQyRI'), contact: I('Tzr3SapM9je'), malades, funer: I('B0ICPgpSNES'), funers, voyage: I('aij5KjjakIz'),
      vVillage: I('qiQobnb9eJv'), vAS: I('Liy0jTCqTq6'), vD: jour(I('zBXJmS8xV1B')), vF: jour(I('uivUgbrJwmL')), malAS: I('uofmoQcyNIU'), malZS: zs('Fl9ty8UdhnJ'),
      visite: I('xuBJZErrEqK'), hNom: I('RfmMwwQw0y6'), hAS: I('tps5zWlFwOy'), hD: jour(I('LrQWasTETr5')), hF: jour(I('YWzP2rOjj2y')),
      tradi: I('whROCCMrVU8'), tNom: I('OhrrOyHfLsQ'), tVillage: I('sJWbGvwKcIJ'), tDate: jour(I('M7chJ7HkxGw')), pNom: I('aFDxgratBpQ'), pVillage: I('J37YYCQgw9z'), pDate: jour(I('ofmL2ylnUmf')),
      animaux: I('PydxMCR9fV6'), especes: Object.keys(SYN_ANIMAUX).filter((x) => I(x) !== undefined).map((x) => SYN_ANIMAUX[x] + (I(x) === 'MM' ? ' (malades ou morts)' : '')).concat(I('AOWZcR5e3Js') !== undefined ? [I('gOWP0qlkWDI') || 'autres animaux'] : []) });
    cas.push(propre({
      e: e.enrollment, epid: A('tBvV2SfZxOf'), alerte: A('otfO0yxrBj5'), z: ou.z, a: ou.a, prov: ou.p, ou: ou.n, transf, cs, ecart, respNL: resp ? undefined : true,
      conf: dateConfirmation(labo) || jour(A('brwGQexOEy6')) || jour(e.enrolledAt), // v66 : même date que dans « Suivi MVE »
      nom: A('GK0zoBqrpAx'), chef: A('hGoeTL8ZWJ9') || I('PGiwvA7qEfG'), village: A('WjYvI3l1i1r') || I('fNbQXURODHU'),
      sexe: /^M/i.test(sx || '') ? 'M' : /^F/i.test(sx || '') ? 'F' : undefined, age: nombre(A('ANjgCylgyBb')), ageM: nombre(A('g8Rqc96GGGi')),
      prof: lib('a:XbI82FeUk3j', A('XbI82FeUk3j')), autreProf: A('t5okVFigJnn'), occ: (I('Y0bMBTc85C4') || '').split(',').map((x) => x.trim()).filter(Boolean).map((x) => lib('Y0bMBTc85C4', x)),
      metier: I('qhyNPVl5sO5'), transport: I('oIzlUuY0mMA'), commerce: I('skrTD1Uyh3k'),
      resAS: I('VozWzpB74tH'), resZS: zs('p5eUR8KeJHG'), resProv: lib('ZI29FrreQec', I('ZI29FrreQec')), resPays: lib('TfO63D9m2rT', I('TfO63D9m2rT')),
      vacc: I('t4RcYSXmYgW'), vaccNb: nombre(I('dAIplu60XuM')), vaccDate: jour(I('j4A3wbzVrWz')), enceinte: I('ICpmsUy8ros'), allaite: bool(I('dp2w0au7Qq7')),
      src: lib('a:B13G7Ir7bJU', A('B13G7Ir7bJU')), autreSrc: A('I3ppuGNEy1N'), ra: bool(A('uV2lHf3hqBc')), notif: jour(A('brwGQexOEy6')), insc: jour(e.enrolledAt), inscSt: e.status,
      nature: N('kdOYmDgoyAA'), concl: N('KhsBtTYkFZd'), dInv: local(N('F0gpBf9R11P')), inv: N('UQQ5ekCHzM2'), invTel: N('JdxPS56YMgc'),
      fNom: I('B5W4ND09mMd'), fRole: I('BzXri3eYU3Y'), fTel: I('mLYuLMgjHzk'), info: I('yFFKVFqREQw'), infoNom: I('lPBIFjJiHJj'), infoLien: I('cNEOBB5XlBL'),
      dds: jour(A('uZZDLTjD15t')), sympt: signes, temp: nombre(I('T3jzcNGXCpa')), symptAutre: I('rkpIcroDbC2') || N('KVfZxjeYjLq'), hemoAutre: I('Wj3iT6yBZw0'),
      soins: bool(I('uZGzl2KBi1n')), etat: I('o7NC9z4JAts'), dDeces: jour(I('RQndDp1K3oo') || N('ZBhXK4z0Iax')), orient: N('jHaeHsB6JbW'),
      hosp: SYN_HOSP.map((h) => propre({ d: jour(I(h[0])), f: jour(I(h[1])), nom: I(h[2]), zs: zs(h[3]), as: I(h[4]), mode: I(h[5]), iso: bool(I(h[6])) })).filter((o) => o.d || o.nom),
      pec: propre({ adm: jour(C('KGsTJ4jV7Fb')), cte: C('eFA1FPYnvsj'), sortie: jour(C('Xy5J5MGpaZ7')), statSortie: C('WKZu0kp6wWu'), sortieLib: lib('WKZu0kp6wWu', C('WKZu0kp6wWu')) }),
      issue: propre({ st: S('Za0cx3pmcWW'), deces: jour(S('x1aazi4fgKO')), lieuDeces: lib('sHEARVNufMJ', S('sHEARVNufMJ')), sortie: jour(S('wIY8Kv2oWec') || S('W2u38gg9Jy8')) }),
      lien: A('cb9BbO9GKIu'), exp, labo
    }));
  }
  cas.sort((a, b) => String(b.conf || '').localeCompare(String(a.conf || '')) || String(b.epid || '').localeCompare(String(a.epid || '')));
  return cas;
}

async function lireSyntheses(c) {
  const K = Object.assign({}, SYN_DEFAUT, c.syntheses || {});
  if (K.desactive) return null;
  K.programme = K.programme || c.programme;
  K.lieu_cas = (c.analyses || {}).lieu_cas;
  const J = { jeter: true };
  log('Lecture des fiches des cas confirmés (onglet « Fiches »)…');
  const meta = await dhis2(c, 'api/programs/' + K.programme + '.json', {
    fields: 'programStages[id,programStageDataElements[dataElement[id,optionSet[options[code,name]]]]],programTrackedEntityAttributes[trackedEntityAttribute[id,optionSet[options[code,name]]]]'
  }, J);
  const opt = {}, table = (s) => { const m = {}; for (const o of (s && s.options) || []) m[o.code] = String(o.name).trim(); return m; };
  for (const st of meta.programStages || []) for (const d of st.programStageDataElements || []) opt[d.dataElement.id] = table(d.dataElement.optionSet);
  for (const a of meta.programTrackedEntityAttributes || []) opt['a:' + a.trackedEntityAttribute.id] = table(a.trackedEntityAttribute.optionSet);
  // 1. Patients ayant un résultat classé « Cas confirmé »
  let ev = null, derniere = null;
  for (const mode of [{ orgUnit: K.racine, orgUnitMode: 'DESCENDANTS' }, { orgUnit: K.racine, ouMode: 'DESCENDANTS' }, { orgUnitMode: 'ACCESSIBLE' }]) {
    try {
      ev = await dhis2Pages(c, 'api/tracker/events', Object.assign({ program: K.programme, programStage: K.etape_labo, occurredAfter: K.date_debut || c.date_debut || '2026-05-01',
        fields: 'event,trackedEntity,deleted,dataValues[dataElement,value]' }, mode), ['events', 'instances'], J);
      break;
    } catch (e) { derniere = e; }
  }
  if (!ev) throw derniere || new Error('lecture impossible');
  const ids = Array.from(new Set(ev.filter((e) => e.deleted !== true && e.trackedEntity && (e.dataValues || []).some((d) => d.dataElement === 'D6kduc7OZnS' && d.value === 'CC')).map((e) => e.trackedEntity)));
  // 2. Dossier complet de ces patients seulement, par lots de 50
  const personnes = [];
  let sep = ',';
  for (let i = 0; i < ids.length; i += 50) {
    const lire = (s) => dhis2(c, 'api/tracker/trackedEntities', {
      program: K.programme, trackedEntities: ids.slice(i, i + 50).join(s), orgUnitMode: 'ACCESSIBLE', paging: 'false',
      fields: 'trackedEntity,orgUnit,programOwners[orgUnit,program],attributes[attribute,value],enrollments[enrollment,program,status,enrolledAt,orgUnit,deleted,events[event,programStage,status,occurredAt,updatedAt,deleted,dataValues[dataElement,value]]]'
    }, J);
    let rep;
    try { rep = await lire(sep); } catch (e) { if (i > 0) throw e; sep = ';'; rep = await lire(sep); }
    personnes.push(...(rep.trackedEntities || rep.instances || []));
  }
  const ous = Array.from(new Set(personnes.flatMap((p) => (p.enrollments || []).concat((p.programOwners || []).filter((o) => o.program === K.programme), [p]).map((e) => e.orgUnit)).filter(Boolean))), OU = {};
  const nettoie = (t) => (t == null ? undefined : String(t).replace(/^[a-z]{2} /, '').replace(/ Zone de Santé| Aire de Santé| Province/, '').trim());
  const niv = (o, n) => (o.level === n ? o.name : ((o.ancestors || []).find((a) => a.level === n) || {}).name);
  for (let i = 0; i < ous.length; i += 100) {
    const r = await dhis2(c, 'api/organisationUnits.json', { filter: 'id:in:[' + ous.slice(i, i + 100).join(',') + ']', fields: 'id,name,level,ancestors[name,level]', paging: 'false' }, J);
    for (const o of r.organisationUnits || []) OU[o.id] = { n: o.name, p: nettoie(niv(o, 2)), z: nettoie(niv(o, 3)), a: nettoie(niv(o, 4)) };
  }
  const cas = construireSyntheses(K, opt, personnes, OU, (c.centrale && c.centrale.fuseau) || 'Africa/Lubumbashi');
  if (!cas.length) { log('  (aucun cas confirmé lisible avec ce compte : fiches cas non publiées)'); return null; }
  return { cas, extrait: new Date((maintenantSerie() - 25569) * 864e5).toISOString().slice(0, 16) };
}

/* ---------- Lecture du classeur ---------- */
function lireClasseur(fichier) {
  let buf;
  try { buf = fs.readFileSync(fichier); } catch (e) { stop('Impossible de lire le classeur (' + e.code + '). Fermez-le dans Excel puis réessayez.'); }
  let wb = XLSX.read(buf, { type: 'buffer', sheets: ['Données'], cellDates: false, cellFormula: false, cellHTML: false, cellText: false, dense: true });
  const feuille = wb.Sheets['Données'];
  if (!feuille) stop('La feuille « Données » est absente du classeur.');
  const table = XLSX.utils.sheet_to_json(feuille, { header: 1, raw: true, defval: null, blankrows: false });
  const entete = (table[0] || []).map(norm);
  const idx = COLONNES.map((c) => entete.indexOf(norm(c)));
  const manquantes = COLONNES.filter((c, i) => idx[i] < 0 && ['Date notification', 'Zone de santé', 'Aire de santé', 'Classification finale', 'Cas confirmés'].includes(c));
  if (manquantes.length) stop('Colonnes introuvables dans « Données » : ' + manquantes.join(', '));
  const iNotif = idx[0];
  const lignes = table.slice(1).filter((r) => r && r[iNotif] != null && r[iNotif] !== '')
    .map((r) => idx.map((i) => (i < 0 ? null : r[i] === undefined ? null : r[i])));
  if (!lignes.length) stop('Aucune alerte dans la feuille « Données ». Le classeur a-t-il été actualisé et enregistré ?');
  const iEx = COLONNES.indexOf('Extrait le');
  const extrait = Math.max(...lignes.map((r) => (typeof r[iEx] === 'number' ? r[iEx] : 0)));
  return { table: [COLONNES].concat(lignes), n: lignes.length, extrait };
}
function serieEnTexte(s) {
  if (!s) return 'inconnue';
  const d = new Date(Date.UTC(1899, 11, 30) + s * 864e5), p = (n) => String(n).padStart(2, '0');
  return p(d.getUTCDate()) + '/' + p(d.getUTCMonth() + 1) + '/' + d.getUTCFullYear() + ' à ' + p(d.getUTCHours()) + 'h' + p(d.getUTCMinutes());
}

/* ---------- Chiffrement (format lu par l'application : MVE1 | itérations | sel | iv | données+tag) ---------- */
function chiffrer(objet, motDePasse, selB64) {
  const sel = Buffer.from(selB64, 'base64');
  const cle = crypto.pbkdf2Sync(Buffer.from(motDePasse, 'utf8'), sel, ITERATIONS, 32, 'sha256');
  const iv = crypto.randomBytes(12);
  const clair = zlib.gzipSync(Buffer.from(JSON.stringify(objet), 'utf8'), { level: 9 });
  const c = crypto.createCipheriv('aes-256-gcm', cle, iv);
  const corps = Buffer.concat([c.update(clair), c.final(), c.getAuthTag()]);
  const tete = Buffer.alloc(8); tete.write('MVE1', 0, 'ascii'); tete.writeUInt32BE(ITERATIONS, 4);
  return Buffer.concat([tete, sel, iv, corps]);
}

/* ---------- Archive zip (pour le déploiement Netlify) ---------- */
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
function crc32(b) { let c = 0xffffffff; for (let i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; }
function zip(fichiers) {
  const locaux = [], centraux = []; let offset = 0;
  const now = new Date();
  const dosT = (now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1);
  const dosD = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
  for (const { nom, data } of fichiers) {
    const n = Buffer.from(nom, 'utf8'), comp = zlib.deflateRawSync(data), crc = crc32(data);
    const loc = Buffer.alloc(30);
    loc.writeUInt32LE(0x04034b50, 0); loc.writeUInt16LE(20, 4); loc.writeUInt16LE(0x0800, 6); loc.writeUInt16LE(8, 8);
    loc.writeUInt16LE(dosT, 10); loc.writeUInt16LE(dosD, 12); loc.writeUInt32LE(crc, 14); loc.writeUInt32LE(comp.length, 18); loc.writeUInt32LE(data.length, 22);
    loc.writeUInt16LE(n.length, 26); loc.writeUInt16LE(0, 28);
    const cen = Buffer.alloc(46);
    cen.writeUInt32LE(0x02014b50, 0); cen.writeUInt16LE(20, 4); cen.writeUInt16LE(20, 6); cen.writeUInt16LE(0x0800, 8); cen.writeUInt16LE(8, 10);
    cen.writeUInt16LE(dosT, 12); cen.writeUInt16LE(dosD, 14); cen.writeUInt32LE(crc, 16); cen.writeUInt32LE(comp.length, 20); cen.writeUInt32LE(data.length, 24);
    cen.writeUInt16LE(n.length, 28); cen.writeUInt32LE(offset, 42);
    locaux.push(loc, n, comp); centraux.push(cen, n);
    offset += 30 + n.length + comp.length;
  }
  const dir = Buffer.concat(centraux), fin = Buffer.alloc(22);
  fin.writeUInt32LE(0x06054b50, 0); fin.writeUInt16LE(fichiers.length, 8); fin.writeUInt16LE(fichiers.length, 10);
  fin.writeUInt32LE(dir.length, 12); fin.writeUInt32LE(offset, 16);
  return Buffer.concat(locaux.concat([dir, fin]));
}
function fichiersDuSite(dossier, base = '') {
  let out = [];
  for (const e of fs.readdirSync(dossier, { withFileTypes: true })) {
    if (e.name.startsWith('.') || e.name.endsWith('.enc')) continue;
    const p = path.join(dossier, e.name), rel = base ? base + '/' + e.name : e.name;
    if (e.isDirectory()) out = out.concat(fichiersDuSite(p, rel));
    else out.push({ nom: rel, data: fs.readFileSync(p) });
  }
  return out;
}

/* ---------- Publication automatique dans le nuage (GitHub Actions) ----------
   Sur GitHub, le programme tourne sans config.json : les réglages non secrets sont lus dans
   config-nuage.json (déposé dans le dépôt) et les secrets dans les variables d'environnement
   fournies par les « secrets » du dépôt. */
const EN_NUAGE = process.env.GITHUB_ACTIONS === 'true' && !args.includes('--local');
const INSTALLER_NUAGE = args.includes('--installer-nuage');
const BRANCHE_SITE = 'gh-pages';
const CONFIG_NUAGE = path.join(ICI, 'config-nuage.json');
const CLES_NUAGE = ['changements', 'analyses', 'syntheses', 'centrale', 'crec', 'vaccination', 'parametres_vaccination', 'contacts', 'pec', 'carte', 'source', 'hebergeur', 'dhis2_url', 'programme', 'date_debut', 'element_notif', 'var_notif',
  'seuils_qualite', 'github_depot', 'github_branche', 'sel'];
function configNuage() {
  if (!fs.existsSync(CONFIG_NUAGE)) stop('config-nuage.json absent du dépôt : relancez « node publier.js --installer-nuage » sur l’ordinateur.');
  const c = JSON.parse(fs.readFileSync(CONFIG_NUAGE, 'utf8'));
  const env = process.env, manque = [];
  c.mot_de_passe = env.MVE_MOT_DE_PASSE || '';
  if (!c.mot_de_passe) manque.push('MVE_MOT_DE_PASSE');
  if (env.MVE_DHIS2_JETON) { c.dhis2_utilisateur = 'jeton'; c.dhis2_mot_de_passe = env.MVE_DHIS2_JETON.trim(); }
  else if (env.MVE_DHIS2_UTILISATEUR && env.MVE_DHIS2_MOT_DE_PASSE) { c.dhis2_utilisateur = env.MVE_DHIS2_UTILISATEUR; c.dhis2_mot_de_passe = env.MVE_DHIS2_MOT_DE_PASSE; }
  else manque.push('MVE_DHIS2_JETON');
  c.github_jeton = (env.MVE_GITHUB_JETON || env.GITHUB_TOKEN || '').trim();
  if (!c.github_jeton) manque.push('MVE_GITHUB_JETON');
  if (c.dhis2_mot_de_passe && !/^d2p(at)?_/.test(c.dhis2_mot_de_passe) && env.MVE_DHIS2_JETON) stop('Le secret MVE_DHIS2_JETON doit être un jeton d’accès personnel DHIS2 (il commence par d2p_ ou d2pat_).');
  // Alertes par e-mail (facultatif) : adresse et mot de passe d'application, seulement dans les secrets (le dépôt est public)
  if (env.MVE_MAIL_UTILISATEUR && env.MVE_MAIL_MOT_DE_PASSE) c.mail = { utilisateur: env.MVE_MAIL_UTILISATEUR.trim(), mot_de_passe: env.MVE_MAIL_MOT_DE_PASSE.trim(), destinataires: (env.MVE_MAIL_DESTINATAIRES || '').trim() };
  if (manque.length) stop('Secrets manquants dans le dépôt (Settings › Secrets and variables › Actions) : ' + manque.join(', '));
  return c;
}
const WORKFLOW = `# Publication automatique Suivi MVE / Qualité MVE (générée par « node publier.js --installer-nuage »)
name: Publication Suivi MVE
on:
  schedule:
    - cron: '7,22,37,52 * * * *'   # toutes les 15 minutes (décalées, pour éviter l'encombrement de l'heure pile)
  workflow_dispatch: {}       # bouton « Run workflow » pour publier à la demande
permissions:
  contents: write
  pages: read
concurrency:
  group: publication-mve
  cancel-in-progress: false
jobs:
  publier:
    runs-on: ubuntu-latest
    timeout-minutes: 30
    env:
      TZ: Africa/Lubumbashi
    steps:
      - uses: actions/checkout@v4
      - uses: actions/setup-node@v4
        with:
          node-version: '20'
      - name: Lecture de DHIS2 et publication
        run: node ordinateur/publier.js
        env:
          MVE_MOT_DE_PASSE: \${{ secrets.MVE_MOT_DE_PASSE }}
          MVE_DHIS2_JETON: \${{ secrets.MVE_DHIS2_JETON }}
          MVE_GITHUB_JETON: \${{ secrets.MVE_GITHUB_JETON }}
          GITHUB_TOKEN: \${{ secrets.GITHUB_TOKEN }}
          MVE_MAIL_UTILISATEUR: \${{ secrets.MVE_MAIL_UTILISATEUR }}
          MVE_MAIL_MOT_DE_PASSE: \${{ secrets.MVE_MAIL_MOT_DE_PASSE }}
          MVE_MAIL_DESTINATAIRES: \${{ secrets.MVE_MAIL_DESTINATAIRES }}
`;
const LISEZ_DEPOT = `# Suivi MVE – publication automatique

Ce dépôt contient :
- la branche **main** : le programme de publication et la tâche planifiée (.github/workflows/publier.yml) ;
- la branche **gh-pages** : le site publié (applications Suivi MVE et Qualité MVE), régénéré à chaque publication.

Toutes les 15 minutes environ, GitHub lit DHIS2, chiffre les données avec le mot de passe d'équipe et met le site à jour.
Les secrets (jeton DHIS2, mot de passe d'équipe) sont dans Settings › Secrets and variables › Actions.
Publier à la demande : onglet Actions › Publication Suivi MVE › Run workflow.
Aucune donnée en clair n'est déposée ici.
`;
async function installerNuage(c) {
  const d = '/repos/' + c.github_depot;
  log('2/3 Le site est maintenant publié depuis la branche « ' + BRANCHE_SITE + ' »…');
  let pagesOk = false;
  try {
    const p = await github(c.github_jeton, 'GET', d + '/pages');
    if (p.source && p.source.branch === BRANCHE_SITE) pagesOk = true;
    else { await github(c.github_jeton, 'PUT', d + '/pages', { source: { branch: BRANCHE_SITE, path: '/' } }); pagesOk = true; }
  } catch (e) { pagesOk = false; }
  if (!pagesOk) {
    log('\n⚠ Étape manuelle (une fois) : ouvrez https://github.com/' + c.github_depot + '/settings/pages');
    log('  › Branch : choisissez « ' + BRANCHE_SITE + ' » puis « / (root) » › Save.');
    log('  Ensuite relancez :  node publier.js --installer-nuage');
    log('  (Le programme ne remplace pas la branche « main » tant que le site n’est pas servi depuis « ' + BRANCHE_SITE + ' ».)\n');
    return;
  }
  log('3/3 Dépôt du programme et de la tâche planifiée sur la branche « main »…');
  const cfg = {};
  for (const k of CLES_NUAGE) if (c[k] !== undefined) cfg[k] = c[k];
  const lire = (p) => fs.readFileSync(p);
  const fichiers = fichiersDuSite(SITE).map((f) => ({ nom: 'site/' + f.nom, data: f.data })).concat([
    { nom: 'ordinateur/publier.js', data: lire(__filename) },
    { nom: 'ordinateur/codes-fiches.js', data: lire(path.join(ICI, 'codes-fiches.js')) },
    { nom: 'ordinateur/changements.js', data: lire(path.join(ICI, 'changements.js')) },
    // Identifiants et clés publiques seulement : ni les codes, ni les noms des personnes
    { nom: 'ordinateur/codes-fiches-publics.json', data: Buffer.from(JSON.stringify({ codes: CODES.lireCodes() })) },
    { nom: 'ordinateur/config-nuage.json', data: Buffer.from(JSON.stringify(cfg, null, 2)) },
    ...(fs.existsSync(path.join(ICI, 'population-aires.xlsx')) ? [{ nom: 'ordinateur/population-aires.xlsx', data: lire(path.join(ICI, 'population-aires.xlsx')) }] : []),
    ...(fs.existsSync(path.join(ICI, 'pays-voisins.json')) ? [{ nom: 'ordinateur/pays-voisins.json', data: lire(path.join(ICI, 'pays-voisins.json')) }] : []),
    { nom: '.github/workflows/publier.yml', data: Buffer.from(WORKFLOW) },
    { nom: 'README.md', data: Buffer.from(LISEZ_DEPOT) }
  ]);
  if (fs.existsSync(path.join(ICI, '..', 'LISEZ-MOI.txt'))) fichiers.push({ nom: 'LISEZ-MOI.txt', data: lire(path.join(ICI, '..', 'LISEZ-MOI.txt')) });
  try {
    await publierGithub(Object.assign({}, c, { github_branche: 'main', sansAttente: true }), fichiers, new Date().toISOString(), { sansNojekyll: true, message: 'Programme de publication automatique' });
  } catch (e) {
    if (e.status === 403 || e.status === 404 || /workflow/i.test(e.message)) stop('GitHub refuse le dépôt de la tâche planifiée (' + e.message + ').\n  Ajoutez au jeton GitHub l’autorisation « Workflows : Read and write » (github.com › Settings › Developer settings ›\n  Fine-grained tokens › votre jeton › Edit), puis relancez :  node publier.js --installer-nuage');
    throw e;
  }
  log('\n✓ Publication automatique installée.');
  log('  Dernière étape (une fois) : https://github.com/' + c.github_depot + '/settings/secrets/actions › New repository secret :');
  log('    MVE_DHIS2_JETON   = votre jeton d’accès personnel DHIS2 (commence par d2p_)');
  log('    MVE_MOT_DE_PASSE  = le mot de passe d’équipe (le même que sur les téléphones)');
  log('  Facultatif, pour recevoir les changements importants par e-mail :');
  log('    MVE_MAIL_UTILISATEUR   = votre adresse Gmail');
  log('    MVE_MAIL_MOT_DE_PASSE  = un mot de passe d’application Google (16 lettres), pas votre mot de passe habituel');
  log('    MVE_MAIL_DESTINATAIRES = autres adresses, séparées par des virgules (sinon : vous seul)');
  log('  Puis : onglet Actions › « Publication Suivi MVE » › Run workflow, pour vérifier.');
  log('  Ensuite, GitHub publie seul toutes les 15 minutes environ : désactivez la tâche planifiée Windows.\n');
}

/* ---------- Programme principal ---------- */
(async () => {
  const vNode = +process.versions.node.split('.')[0];
  if (vNode < 18) stop('Node.js ' + process.versions.node + ' est trop ancien : installez la version LTS depuis nodejs.org.');

  let config;
  if (EN_NUAGE) {
    config = configNuage();
  } else {
    config = fs.existsSync(CONFIG) ? JSON.parse(fs.readFileSync(CONFIG, 'utf8')) : null;
    if (config && !config.hebergeur) config.hebergeur = 'netlify'; // ancienne configuration
  }
  const incomplet = (c) => !c || !c.source || !c.mot_de_passe ||
    (c.hebergeur === 'github' ? !c.github_depot || !c.github_jeton : !c.jeton || !c.site_id) ||
    (c.source === 'excel' && !c.classeur) || (c.source === 'dhis2' && (!c.dhis2_utilisateur || !c.dhis2_mot_de_passe));
  if (INSTALLER_NUAGE) {
    if (incomplet(config)) stop('Configurez d’abord la publication sur cet ordinateur (« node publier.js --config »).');
    if (config.hebergeur !== 'github') stop('La publication automatique sur GitHub nécessite l’hébergeur GitHub Pages (« node publier.js --config », choix 1).');
    if (config.source !== 'dhis2') stop('La publication automatique sur GitHub nécessite la source DHIS2 (« node publier.js --config », choix 1) : GitHub ne peut pas lire un classeur Excel de cet ordinateur.');
    // Le site sera désormais publié sur la branche « gh-pages » ; « main » contiendra le programme et la tâche planifiée.
    config.github_branche = BRANCHE_SITE;
    fs.writeFileSync(CONFIG, JSON.stringify(config, null, 2), { mode: 0o600 });
    config.sansAttente = true; // la bascule de Pages est faite juste après par installerNuage (non enregistré)
    log('\n=== Installation de la publication automatique sur GitHub ===\n1/3 Publication du site sur la branche « ' + BRANCHE_SITE + ' »…');
  }
  if (!EN_NUAGE && (args.includes('--config') || incomplet(config))) {
    if (!process.stdout.isTTY || !process.stdin.isTTY) stop('Configuration à compléter : double-cliquez une fois sur « Publier.bat » et répondez aux questions.');
    config = await configurer(config || {});
  }

  let lu;
  if (config.source === 'dhis2') {
    lu = await lireDHIS2(config);
    log('✓ ' + lu.n + ' alertes lues dans DHIS2 (' + serieEnTexte(lu.extrait) + ')');
  } else {
    log('Lecture de « ' + path.basename(config.classeur) + ' »…');
    lu = lireClasseur(config.classeur);
    log('✓ ' + lu.n + ' alertes, extraction DHIS2 du ' + serieEnTexte(lu.extrait));
  }
  const { table } = lu;
  const publie = new Date().toISOString();

  // Centrale d'alertes : alertes récentes lues en temps réel ; un échec ne bloque pas la publication
  let centrale = null;
  if (config.source === 'dhis2') {
    try {
      centrale = await lireCentrale(config, lu.colNotifS);
      if (centrale) log('✓ Centrale d’alertes : ' + centrale.lignes.length + ' alertes des ' + centrale.jours + ' derniers jours, lues en temps réel');
    } catch (e) {
      log('  ⚠ Alertes en temps réel non lues (' + (e.message || e) + ') : la centrale d’alertes utilisera la liste Suivi (moins récente).');
    }
  }
  // CREC : rapports des relais communautaires (onglet « CREC ») ; un échec ne bloque pas la publication
  let crec = null;
  if (config.source === 'dhis2') {
    try {
      crec = await lireCrec(config);
      if (crec) log('✓ CREC : ' + crec.lignes.length + ' rapports des relais communautaires lus en temps réel');
    } catch (e) {
      log('  ⚠ Rapports CREC non lus (' + (e.message || e) + ') : l’onglet CREC des téléphones garde les derniers rapports reçus.');
    }
  }
  const charge = { v: 1, publie, table };
  if (config.source === 'dhis2') charge.directe = lu.directe;
  if (lu.lieuCas) charge.lieuCas = lu.lieuCas;
  if (centrale) charge.centrale = centrale;
  if (crec) charge.crec = crec;
  const enc = chiffrer(charge, config.mot_de_passe, config.sel);
  log('✓ Données Suivi MVE chiffrées (' + Math.round(enc.length / 1024) + ' Ko)');
  const fichiers = fichiersDuSite(SITE).concat([{ nom: 'donnees.enc', data: enc }]);

  // Fond de carte (carte des aires de santé de « Suivi MVE ») : un échec ne bloque pas la publication
  if (config.source === 'dhis2') {
    try {
      const carte = await lireCarte(config);
      if (carte) {
        const json = Buffer.from(JSON.stringify(carte));
        fichiers.push({ nom: 'carte.json', data: json });
        log('✓ Fond de carte : ' + carte.zones.length + ' zones, ' + carte.aires.length + ' aires de santé' +
          (carte.popAnnee ? ', population ' + carte.popAnnee : ', sans population') + ' (' + Math.round(json.length / 1024) + ' Ko)');
      }
    } catch (e) {
      log('  ⚠ Fond de carte non publié (' + (e.message || e) + ') : les téléphones gardent la dernière carte reçue.');
    }
  }

  // Contrôles de qualité (application « Qualité MVE »)
  let q = lu.qualite || null;
  if (!q && config.source === 'excel' && config.classeur_qualite) {
    log('Lecture de « ' + path.basename(config.classeur_qualite) + ' »…');
    q = lireClasseurQualite(config.classeur_qualite);
  }
  let encQ = null;
  if (q) {
    encQ = chiffrer({ v: 1, publie, seuils: q.seuils, table: q.table }, config.mot_de_passe, config.sel);
    fichiers.push({ nom: 'qualite/qualite.enc', data: encQ });
    log('✓ Contrôles de qualité chiffrés : ' + q.n + ' alertes' + (q.sansDate ? ' (+ ' + q.sansDate + ' sans date de notification)' : '') +
      ', noms remplacés par une clé anonyme (' + Math.round(encQ.length / 1024) + ' Ko)');
  } else {
    log('  (contrôles de qualité non publiés' + (config.source === 'excel' ? ' : aucun classeur Qualité configuré' : '') + ')');
  }

  // Registre de vaccination (application « Vaccination MVE ») : un échec ne bloque pas les autres publications
  if (config.source === 'dhis2') {
    try {
      const v = await lireVaccination(config);
      if (v) {
        const encV = chiffrer({ v: 1, publie, seuils: v.parametres, table: v.table }, config.mot_de_passe, config.sel);
        fichiers.push({ nom: 'vaccination/vaccination.enc', data: encV });
        log('✓ Registre de vaccination chiffré : ' + v.nVac + ' vaccinations, ' + v.n + ' fiches, sans nom ni téléphone (' + Math.round(encV.length / 1024) + ' Ko)');
      }
    } catch (e) {
      log('  ⚠ Registre de vaccination non publié (' + (e.message || e) + ') : les autres applications sont publiées normalement.');
    }
  }

  // Suivi des contacts (application « Contacts MVE ») : un échec ne bloque pas les autres publications
  let kContacts = null;
  if (config.source === 'dhis2') {
    try {
      const k = await lireContacts(config);
      kContacts = k;
      if (k) {
        const encK = chiffrer({ v: 1, publie, contacts: k.contacts, suivis: k.suivis }, config.mot_de_passe, config.sel);
        fichiers.push({ nom: 'contacts/contacts.enc', data: encK });
        log('✓ Suivi des contacts chiffré : ' + k.n + ' contacts, ' + k.nS + ' jours de suivi, sans nom ni téléphone (' + Math.round(encK.length / 1024) + ' Ko)');
      }
    } catch (e) {
      log('  ⚠ Suivi des contacts non publié (' + (e.message || e) + ') : les autres applications sont publiées normalement.');
    }
  }

  // Chaînes de transmission : liens calculés ici (noms en mémoire), publiés sans aucun nom
  if (kContacts && lu && lu.alertesChaines) {
    try {
      const CH = require(path.join(SITE, 'chaines', 'engine-chaines.js'));
      const D = CH.charger(lu.alertesChaines, kContacts.contactsNoms), P = CH.exporter(D);
      const encC = chiffrer(Object.assign({ v: 1, publie }, P), config.mot_de_passe, config.sel);
      fichiers.push({ nom: 'chaines/chaines.enc', data: encC });
      const liens = D.aretes.filter((e) => !e.ignore).length;
      log('✓ Chaînes de transmission chiffrées : ' + liens + ' liens entre cas, ' + D.chaines.filter((x) => x.generations >= 2).length + ' chaînes de 2 générations ou plus, sans aucun nom (' + Math.round(encC.length / 1024) + ' Ko)');
      try { // information du journal seulement
        const x = require(path.join(SITE, 'chaines', 'engine-serie.js')).analyser(D, {}, Math.floor(maintenantSerie()), 2);
        log('  Intervalle sériel : ' + x.n + ' couples utilisables' + (x.est ? ', moyenne ' + x.est.moy.med.toFixed(1).replace('.', ',') + ' j (' + x.statut + ')' : ' (' + x.seuils.min + ' au minimum pour une estimation)') + (x.incoherents.length ? ' ; ' + x.incoherents.length + ' couple(s) aux dates à vérifier' : ''));
      } catch (e) { log('  (intervalle sériel non calculé : ' + (e.message || e) + ')'); }
    } catch (e) {
      log('  ⚠ Chaînes de transmission non publiées (' + (e.message || e) + ') : les autres applications sont publiées normalement.');
    }
  }

  // Prise en charge et statut final des patients (application « Prise en charge MVE ») : un échec ne bloque pas les autres publications
  if (config.source === 'dhis2') {
    try {
      const p = await lirePEC(config, lu.decesNotifies);
      if (p) {
        const encP = chiffrer({ v: 1, publie, table: p.table }, config.mot_de_passe, config.sel);
        fichiers.push({ nom: 'pec/pec.enc', data: encP });
        log('✓ Prise en charge chiffrée : ' + p.n + ' patients, ' + p.nS + ' fiches Statut final, ' + p.nC + ' fiches Prise en charge, sans nom ni téléphone (' + Math.round(encP.length / 1024) + ' Ko)');
      }
    } catch (e) {
      log('  ⚠ Prise en charge non publiée (' + (e.message || e) + ') : les autres applications sont publiées normalement.');
    }
  }

  // Changements dans DHIS2 (onglet « Fiches » › « Changements » et alertes par e-mail) : un échec ne bloque pas la publication
  let chg = {};
  if (config.source === 'dhis2') {
    try { chg = await require('./changements.js')({ dhis2, dhis2Pages, github, log, SECOURS, unitesCompte, test: MODE_TEST }).etape(config, config.hebergeur === 'github' ? adresseGithub(config.github_depot) : ''); }
    catch (e) { if (e.arret) stop(e.message); log('  ⚠ Changements non relevés (' + (e.message || e) + ')'); }
    if (chg.fichier) fichiers.push(chg.fichier);
  }

  // Synthèses des cas confirmés (onglet « Fiches ») : un échec ne bloque pas les autres publications.
  // La liste des codes en service est publiée dans tous les cas : c'est elle qui ferme un code supprimé.
  if (config.source === 'dhis2') {
    const codes = CODES.lireCodes(), actifs = codes.filter((x) => x.app).length;
    let y = null;
    if (!codes.length) log('  (onglet « Fiches » fermé : aucun code d’accès. Pour en créer : « Codes fiches.bat »)');
    else if (!actifs) log('  (onglet « Fiches » : ' + codes.length + ' code(s) en service, aucun appareil activé ; les fiches ne sont pas publiées)');
    else {
      try { y = await lireSyntheses(config); }
      catch (e) { log('  ⚠ Fiches cas non lues (' + (e.message || e) + ') : les appareils gardent les dernières fiches reçues.'); }
    }
    const encY = CODES.chiffrerFiches(y ? { v: 2, transferts: true, ecarts: true, publie, extrait: y.extrait, cas: y.cas, changements: chg.publies } : null, codes, publie);
    fichiers.push({ nom: 'syntheses.enc', data: encY });
    if (y) log('✓ Fiches cas chiffrées : ' + y.cas.length + ' cas confirmés, pour ' + actifs + ' appareil(s) activé(s) sur ' + codes.length + ' code(s) (' + Math.round(encY.length / 1024) + ' Ko)');
    if (y) { const x = y.cas.filter((k) => k.ecart); log('  Fiches : ' + y.cas.length + ' cas, dont ' + (y.cas.length - x.length) + ' répondant à la règle de la Synthèse' + (x.length ? ' ; non comptés : ' + x.length : '')); }
    if (y) log('  Transferts dans DHIS2 : ' + y.cas.filter((x) => x.transf && x.transf.niv === 'zs').length + ' cas vers une autre zone de santé, ' + y.cas.filter((x) => x.transf && x.transf.niv === 'as').length + ' vers une autre aire de la même zone');
  }

  const archive = zip(fichiers);
  if (MODE_TEST) {
    fs.writeFileSync(path.join(ICI, 'test-donnees.enc'), enc);
    if (encQ) fs.writeFileSync(path.join(ICI, 'test-qualite.enc'), encQ);
    fs.writeFileSync(path.join(ICI, 'test-site.zip'), archive);
    log('Mode test : rien n’a été publié (fichiers test-donnees.enc et test-site.zip créés).');
    return;
  }
  if (config.hebergeur === 'github') {
    log('Publication sur GitHub Pages (' + config.github_depot + ')…');
    let etat;
    try {
      etat = await publierGithub(config, fichiers, publie);
    } catch (e) {
      if (e.reseau) stop(e.message);
      if (e.status === 401) stop('Jeton GitHub refusé ou expiré. Créez-en un nouveau puis relancez « node publier.js --config ».');
      if (e.status === 409) stop('Le dépôt « ' + config.github_depot + ' » est totalement vide : sur github.com, ajoutez-y un fichier (bouton « Add a README ») puis relancez.');
      if (e.status === 403 || e.status === 404) stop('GitHub refuse l’écriture dans « ' + config.github_depot + ' » (' + e.message + '). Vérifiez l’autorisation « Contents : Read and write » du jeton.');
      stop(e.message);
    }
    if (etat === 'erreur') stop('GitHub Pages a signalé une erreur de mise en ligne. Ouvrez l’onglet « Actions » du dépôt pour le détail.');
    if (etat !== 'ok') {
      const actif = await activerPages(config);
      if (!actif) log('\n⚠ Vérifiez une fois que GitHub Pages est activé : dépôt › Settings › Pages › Source « Deploy from a branch »,\n  branche « ' + (config.github_branche || 'main') + ' », dossier « / (root) ».');
    }
    log('\n✓ Publié' + (etat === 'ok' ? '' : ' (mise en ligne en cours : une à deux minutes)') + '. Les téléphones recevront ces données à leur prochaine ouverture.');
    log('  Adresse de l’application : ' + adresseGithub(config.github_depot));
    log('  Application Qualité : ' + adresseGithub(config.github_depot) + 'qualite/');
    log('  Application Vaccination : ' + adresseGithub(config.github_depot) + 'vaccination/');
    log('  Application Contacts : ' + adresseGithub(config.github_depot) + 'contacts/');
    log('  Application Qualité Contacts : ' + adresseGithub(config.github_depot) + 'qualite-contacts/');
    log('  Chaînes de transmission : ' + adresseGithub(config.github_depot) + 'chaines/');
    log('  Prise en charge : ' + adresseGithub(config.github_depot) + 'pec/\n');
    if (INSTALLER_NUAGE) await installerNuage(config);
    return;
  }
  log('Publication sur Netlify…');
  try {
    const dep = await netlify(config.jeton, 'POST', '/sites/' + config.site_id + '/deploys', archive, 'application/zip');
    // attendre la mise en ligne
    let etat = dep.state, essais = 0;
    while (!['ready', 'error'].includes(etat) && essais++ < 30) {
      await new Promise((r) => setTimeout(r, 2000));
      etat = (await netlify(config.jeton, 'GET', '/deploys/' + dep.id)).state;
    }
    if (etat === 'error') stop('Netlify a signalé une erreur de publication. Réessayez dans quelques minutes.');
    log('\n✓ Publié. Les téléphones recevront ces données à leur prochaine ouverture.');
    log('  Adresse de l’application : ' + (config.adresse || dep.ssl_url || dep.url) + '\n');
  } catch (e) {
    if (e.status === 401) stop('Jeton Netlify refusé ou expiré. Relancez « node publier.js --config ».');
    if (e.status === 403 && /credit/i.test(e.message)) stop('Crédits Netlify épuisés : publications bloquées. Passez à GitHub Pages avec « node publier.js --config » (choix 1).');
    if (e.status === 404) stop('Site Netlify introuvable. Relancez « node publier.js --config » après avoir vidé "site_id" dans config.json.');
    if (e.cause || /fetch failed/i.test(e.message)) stop('Pas de connexion Internet (ou accès à api.netlify.com bloqué). Réessayez plus tard.');
    stop(e.message);
  }
})().catch((e) => stop(e.message || String(e)));
