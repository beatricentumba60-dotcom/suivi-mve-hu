/* Codes d'accès à l'onglet « Fiches » de Suivi MVE.
   Double-cliquez sur « Codes fiches.bat », ou tapez : node codes-fiches.js

   Un code = une personne = UN appareil.
   1. La personne saisit son code. Son appareil fabrique une paire de clés qui lui est propre (clé privée non exportable)
      et affiche une « demande d'activation » : identifiant du code, clé publique de l'appareil, signature faite avec le code.
   2. Ici, la demande est vérifiée, puis le code est lié à cet appareil. Toute demande d'un autre appareil est refusée.
   3. À chaque publication, les fiches sont chiffrées avec une clé neuve, elle-même chiffrée pour chaque APPAREIL activé.
      Le code seul n'ouvre donc rien. Supprimer un code = ne plus chiffrer pour son appareil.
   codes-fiches.json ne contient que des clés publiques : un code perdu ne se retrouve pas, on le remplace. */
'use strict';
const fs = require('fs'), path = require('path'), crypto = require('crypto'), zlib = require('zlib');
const ICI = __dirname;
const REGISTRE = path.join(ICI, 'codes-fiches.json');         // sur l'ordinateur : codes, personnes, dates
const PUBLICS = path.join(ICI, 'codes-fiches-publics.json');  // sur GitHub : identifiants et clés publiques seulement
const ALPHABET = '0123456789ABCDEFGHJKMNPQRSTVWXYZ';          // sans I, L, O, U (confusions de lecture)
const ITER = 200000, MAX = 1000;

/* ---------- Chiffrement ---------- */
const b64u = (b) => Buffer.from(b).toString('base64url');
function alea(n) { let s = ''; for (const b of crypto.randomBytes(n)) s += ALPHABET[b & 31]; return s; }
function clePrivee(id, secret) { return crypto.pbkdf2Sync(secret, 'suivi-mve-fiches|' + id, ITER, 32, 'sha256'); }
function creerCode(pris) {
  for (;;) {
    const id = alea(4), secret = alea(16); // 80 bits de secret : impossible à deviner
    if (pris.has(id)) continue;
    const e = crypto.createECDH('prime256v1');
    try { e.setPrivateKey(clePrivee(id, secret)); } catch (x) { continue; }
    const p = e.getPublicKey();
    pris.add(id);
    return { id, x: b64u(p.subarray(1, 33)), y: b64u(p.subarray(33)), clair: [id].concat(secret.match(/.{4}/g)).join('-') };
  }
}
function lireCodes() { // codes en service, pour publier.js
  const f = [REGISTRE, PUBLICS].find((x) => fs.existsSync(x));
  return f ? JSON.parse(fs.readFileSync(f, 'utf8')).codes.map((c) => Object.assign({ id: c.id, x: c.x, y: c.y }, c.app ? { app: { x: c.app.x, y: c.app.y } } : {})) : [];
}
function aes(cle, clair) { const iv = crypto.randomBytes(12), c = crypto.createCipheriv('aes-256-gcm', cle, iv); return Buffer.concat([iv, c.update(clair), c.final(), c.getAuthTag()]); }
/* Fichier publié : « MVE3 » | longueur de l'en-tête | en-tête JSON | iv | données. objet = null : liste des codes seule
   (fiches non lues dans DHIS2) ; les appareils gardent leurs fiches, mais un code supprimé est bien fermé. */
function chiffrerFiches(objet, codes, publie) {
  const K = crypto.randomBytes(32), eph = crypto.createECDH('prime256v1'), P = eph.generateKeys(), liste = {};
  // codes[id] = [x, y du code] ; appareil activé : + [x de l'appareil, clé des fiches chiffrée pour lui]
  for (const c of codes) {
    const o = liste[c.id] = [c.x, c.y];
    if (!c.app) continue;
    o.push(c.app.x);
    if (!objet) continue;
    const z = eph.computeSecret(Buffer.concat([Buffer.from([4]), Buffer.from(c.app.x, 'base64url'), Buffer.from(c.app.y, 'base64url')]));
    o.push(b64u(aes(Buffer.from(crypto.hkdfSync('sha256', z, Buffer.alloc(0), 'fiches|' + c.id, 32)), K)));
  }
  const tete = Buffer.from(JSON.stringify({ publie, donnees: !!objet, e: b64u(P), codes: liste })), n = Buffer.alloc(8);
  n.write('MVE3', 0, 'ascii'); n.writeUInt32BE(tete.length, 4);
  return Buffer.concat([n, tete].concat(objet ? [aes(K, zlib.gzipSync(Buffer.from(JSON.stringify(objet)), { level: 9 }))] : []));
}
// Numéro court d'un appareil, affiché aussi dans l'application pour vérification de vive voix
function numeroAppareil(x) { return Array.from(crypto.createHash('sha256').update('appareil|' + x).digest().subarray(0, 6), (b) => ALPHABET[b & 31]).join('').replace(/^(...)/, '$1-'); }
/* Demande d'activation : FICHES.<identifiant>.<clé publique compressée de l'appareil (33 octets) + signature (64 octets)> */
function lireDemandes(texte) {
  const out = [], vus = new Set();
  for (const m of String(texte).matchAll(/FICHES\.([0-9A-Z]{4})\.([\w-]{130})(?![\w-])/g)) {
    if (vus.has(m[0])) continue; vus.add(m[0]);
    const b = Buffer.from(m[2], 'base64url');
    let p; try { p = crypto.ECDH.convertKey(b.subarray(0, 33), 'prime256v1', undefined, undefined, 'uncompressed'); } catch (e) { out.push({ id: m[1], x: null }); continue; }
    out.push({ id: m[1], x: b64u(p.subarray(1, 33)), y: b64u(p.subarray(33)), pub: b.subarray(0, 33), sig: b.subarray(33) });
  }
  return out;
}
// Renvoie { etat : 'active' | 'deja' | 'autre' | 'ancien' | 'inconnu' | 'faux', c }
function activer(R, d, le) {
  const c = R.codes.find((z) => z.id === d.id);
  if (!c) return { etat: 'inconnu' };
  const cle = crypto.createPublicKey({ key: { kty: 'EC', crv: 'P-256', x: c.x, y: c.y }, format: 'jwk' });
  if (!d.x || !crypto.verify('sha256', Buffer.concat([Buffer.from('activation|' + d.id + '|'), d.pub]), { key: cle, dsaEncoding: 'ieee-p1363' }, d.sig)) return { etat: 'faux', c };
  if (c.app) return { etat: c.app.x === d.x ? 'deja' : 'autre', c };
  if ((c.anciens || []).includes(d.x)) return { etat: 'ancien', c }; // vieille demande d'un appareil déjà remplacé
  c.app = { x: d.x, y: d.y, le };
  return { etat: 'active', c };
}
module.exports = { lireDemandes, activer, numeroAppareil, lireCodes, chiffrerFiches, creerCode, PUBLICS };

/* ---------- Gestion des codes (menu) ---------- */
const jour = (t) => (t ? t.slice(8, 10) + '/' + t.slice(5, 7) + '/' + t.slice(0, 4) : '');
function maintenant() { const d = new Date(), p = (n) => String(n).padStart(2, '0'); return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()) + 'T' + p(d.getHours()) + '-' + p(d.getMinutes()) + '-' + p(d.getSeconds()); }
function charger() { return fs.existsSync(REGISTRE) ? JSON.parse(fs.readFileSync(REGISTRE, 'utf8')) : { codes: [], supprimes: [] }; }
function garder(R) { const t = REGISTRE + '.tmp'; fs.writeFileSync(t, JSON.stringify(R, null, 1), { mode: 0o600 }); fs.renameSync(t, REGISTRE); }
const csv = (v) => { v = String(v == null ? '' : v); if (/^[=+\-@]/.test(v)) v = "'" + v; return /[;"\r\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; };

async function menu() {
  const rl = require('readline').createInterface({ input: process.stdin, output: process.stdout });
  // File de lignes : rien n'est perdu si plusieurs lignes arrivent d'un coup (noms collés)
  const recues = [], attend = []; let fini = false;
  rl.on('line', (l) => { if (attend.length) attend.shift()(l.trim()); else recues.push(l.trim()); });
  rl.on('close', () => { fini = true; attend.splice(0).forEach((f) => f(null)); });
  const demander = (q) => { process.stdout.write(q); return recues.length ? Promise.resolve(recues.shift()) : fini ? Promise.resolve(null) : new Promise((r) => attend.push(r)); };
  const dire = (t) => console.log(t);
  const R = charger(); let change = false;
  const trouver = (t) => { const ids = String(t || '').toUpperCase().split(/[\s,;]+/).filter(Boolean).map((x) => x.slice(0, 4)); return { ok: R.codes.filter((c) => ids.includes(c.id)), non: ids.filter((i) => !R.codes.some((c) => c.id === i)) }; };
  dire('\n=== Codes d’accès à l’onglet « Fiches » (un code = un seul appareil) ===');
  for (;;) {
    dire('\n' + R.codes.length + ' code(s) en service, dont ' + R.codes.filter((c) => c.app).length + ' activé(s) sur un appareil' + (change ? ' – modifications PAS ENCORE PUBLIÉES' : '') + '\n');
    dire('  1 = Créer des codes');
    dire('  2 = Voir la liste des codes');
    dire('  3 = Supprimer un ou plusieurs codes (compromis, perdu, départ)');
    dire('  4 = Noter à qui un code a été remis');
    dire('  5 = Publier maintenant et quitter');
    dire('  6 = Activer un ou plusieurs appareils (demandes reçues)');
    dire('  7 = Changer l’appareil d’une personne (téléphone perdu ou remplacé)');
    dire('  0 = Quitter');
    const ch = await demander('\nVotre choix : ');
    if (ch === null || ch === '0') {
      if (change) dire('\n⚠ Ces modifications ne prendront effet qu’à la prochaine publication depuis cet ordinateur' + '\n  (relancez ce programme, choix 5).');
      break;
    }
    if (ch === '1') {
      const n = +(await demander('Combien de codes ? '));
      if (!Number.isInteger(n) || n < 1) { dire('Nombre invalide.'); continue; }
      if (R.codes.length + n > MAX) { dire('Maximum ' + MAX + ' codes en service : il en reste ' + (MAX - R.codes.length) + ' à créer.'); continue; }
      dire('Noms des personnes, un par ligne (facultatif). Ligne vide pour terminer.');
      const noms = [];
      while (noms.length < n) { const x = await demander('  ' + (noms.length + 1) + '/' + n + ' > '); if (!x) break; noms.push(x); }
      dire('Création…');
      const pris = new Set(R.codes.concat(R.supprimes).map((c) => c.id)), t = maintenant(), neufs = [];
      for (let i = 0; i < n; i++) { const c = creerCode(pris); neufs.push(c); R.codes.push({ id: c.id, x: c.x, y: c.y, cree: t.slice(0, 10), remis: noms[i] || '' }); }
      let f, k = 0; // jamais d'écrasement d'un fichier de codes existant
      do f = path.join(ICI, 'codes-a-remettre-' + t.replace('T', '_') + (k ? '-' + (k + 1) : '') + '.csv'); while (fs.existsSync(f) && ++k);
      // Le fichier des codes est écrit d'abord : un code n'est jamais en service sans avoir été noté
      fs.writeFileSync(f, '\ufeff' + [['Identifiant', 'Code à remettre', 'Remis à', 'Créé le']].concat(neufs.map((c, i) => [c.id, c.clair, noms[i] || '', jour(t)])).map((l) => l.map(csv).join(';')).join('\r\n') + '\r\n', { mode: 0o600 });
      garder(R); change = true;
      if (n <= 20) neufs.forEach((c, i) => dire('  ' + c.clair + (noms[i] ? '   ' + noms[i] : '')));
      dire('\n✓ ' + n + ' code(s) créé(s), enregistré(s) dans « ' + path.basename(f) + ' » (s’ouvre dans Excel).');
      dire('  C’est le seul endroit où les codes sont écrits en clair : mettez ce fichier en lieu sûr, puis effacez-le');
      dire('  une fois les codes remis. Publiez (choix 5) avant de remettre les codes.');
    } else if (ch === '2') {
      if (!R.codes.length) dire('Aucun code en service.');
      R.codes.forEach((c) => dire('  ' + c.id + '   créé le ' + jour(c.cree) + '   ' + (c.app ? 'appareil ' + numeroAppareil(c.app.x) + ' activé le ' + jour(c.app.le) : 'pas encore activé                   ') + '   ' + (c.remis || '(non attribué)')));
      if (R.supprimes.length) { dire('\nDerniers codes supprimés :'); R.supprimes.slice(-20).forEach((c) => dire('  ' + c.id + '   supprimé le ' + jour(c.supprime) + '   ' + (c.remis || ''))); }
    } else if (ch === '3') {
      const r = trouver(await demander('Identifiant(s) à supprimer (les 4 premiers caractères du code, séparés par des virgules) : '));
      if (r.non.length) dire('Inconnu(s) ou déjà supprimé(s) : ' + r.non.join(', '));
      if (!r.ok.length) continue;
      r.ok.forEach((c) => dire('  ' + c.id + '   ' + (c.remis || '(non attribué)')));
      if (!/^o(ui)?$/i.test(await demander('Supprimer définitivement ' + r.ok.length + ' code(s) ? (o/n) ') || '')) { dire('Rien n’a été supprimé.'); continue; }
      R.codes = R.codes.filter((c) => !r.ok.includes(c));
      r.ok.forEach((c) => R.supprimes.push({ id: c.id, remis: c.remis, supprime: maintenant().slice(0, 10) }));
      garder(R); change = true;
      dire('✓ Supprimé(s). PUBLIEZ MAINTENANT (choix 5) : tant que ce n’est pas fait, ces codes fonctionnent encore.');
    } else if (ch === '4') {
      const r = trouver(await demander('Identifiant du code (4 premiers caractères) : '));
      if (r.ok.length !== 1) { dire('Code introuvable.'); continue; }
      const nom = await demander('Remis à' + (r.ok[0].remis ? ' [' + r.ok[0].remis + ']' : '') + ' : ');
      if (nom) { r.ok[0].remis = nom; garder(R); dire('✓ Noté.'); } // information locale, jamais publiée
    } else if (ch === '5') {
      rl.close();
      let c = {}; try { c = JSON.parse(fs.readFileSync(path.join(ICI, 'config.json'), 'utf8')); } catch (e) { /* première configuration : publier.js pose les questions */ }
      // Publication automatique par GitHub : la liste des codes doit aussi être déposée dans le dépôt
      const nuage = c.hebergeur === 'github' && c.github_branche === 'gh-pages';
      const r = require('child_process').spawnSync(process.execPath, [path.join(ICI, 'publier.js')].concat(nuage ? ['--installer-nuage'] : []), { stdio: 'inherit' });
      if (r.status !== 0) { console.error('\n✗ La publication n’est pas allée au bout : les codes supprimés peuvent encore fonctionner. Corrigez puis recommencez (choix 5).'); process.exitCode = 1; }
      return;
    } else if (ch === '6') {
      dire('Collez la ou les demandes d’activation reçues (message entier), puis une ligne vide pour terminer.');
      let t = ''; for (;;) { const l = await demander('> '); if (!l) break; t += l + '\n'; }
      const D = lireDemandes(t);
      if (!D.length) { dire('Aucune demande complète trouvée. Une demande commence par FICHES. et doit être copiée en entier.'); continue; }
      let n = 0;
      for (const d of D) {
        const a = activer(R, d, maintenant().slice(0, 10)), qui = d.id + ' ' + ((a.c && a.c.remis) || '(non attribué)'), num = d.x ? numeroAppareil(d.x) : '?';
        if (a.etat === 'active') { n++; dire('  ✓ ' + qui + ' : appareil ' + num + ' activé.'); }
        else if (a.etat === 'deja') dire('  = ' + qui + ' : cet appareil est déjà activé.');
        else if (a.etat === 'autre') dire('  ✗ ' + qui + ' : REFUSÉ. Ce code est déjà lié à l’appareil ' + numeroAppareil(a.c.app.x) + ' ; la demande vient d’un autre appareil (' + num + ').\n      Code prêté ou volé ? Supprimez-le (choix 3). Changement de téléphone confirmé par la personne ? Choix 7.');
        else if (a.etat === 'ancien') dire('  ✗ ' + qui + ' : REFUSÉ. Demande d’un ancien appareil déjà remplacé (' + num + ').');
        else if (a.etat === 'inconnu') dire('  ✗ ' + d.id + ' : REFUSÉ. Code inconnu ou supprimé.');
        else dire('  ✗ ' + qui + ' : REFUSÉ. Demande incomplète ou falsifiée ; faites-la recopier en entier.');
      }
      if (n) { garder(R); change = true; dire('\n' + n + ' appareil(s) activé(s). L’accès s’ouvre après la publication (choix 5).'); }
    } else if (ch === '7') {
      const r = trouver(await demander('Identifiant du code (4 premiers caractères) : '));
      if (r.ok.length !== 1) { dire('Code introuvable.'); continue; }
      const c = r.ok[0];
      if (!c.app) { dire('Ce code n’est lié à aucun appareil.'); continue; }
      if (!/^o(ui)?$/i.test(await demander('Retirer l’appareil ' + numeroAppareil(c.app.x) + ' de ' + (c.remis || c.id) + ' ? Il perdra l’accès. (o/n) ') || '')) { dire('Rien n’a changé.'); continue; }
      c.anciens = (c.anciens || []).concat(c.app.x); delete c.app; garder(R); change = true;
      dire('✓ Appareil retiré. Publiez (choix 5) ; la personne saisit ensuite le même code sur son nouvel appareil et vous envoie la demande.');
      dire('  Si l’ancien téléphone a été perdu avec le code écrit à côté, supprimez plutôt le code (choix 3).');
    } else dire('Tapez un chiffre du menu.');
  }
  rl.close();
}
if (require.main === module) menu().catch((e) => { console.error('\n✗ ' + (e.message || e)); process.exit(1); });
