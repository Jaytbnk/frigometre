/**
 * FrigoMètre — mémoire d'équipe pour plusieurs compagnies (Google Sheets + Apps Script)
 *
 * Chaque compagnie a son propre code et son propre fichier Google Sheets.
 * Une compagnie ne voit jamais les logements d'une autre.
 *
 * INSTALLATION (une seule fois)
 * 1. Crée une feuille Google Sheets vide (ex. « FrigoMètre — Admin »).
 * 2. Extensions > Apps Script, colle ce fichier, enregistre.
 * 3. Déployer > Nouveau déploiement > Application Web
 *      Exécuter en tant que : Moi    ·    Qui a accès : Tout le monde
 *    Autorise l'accès demandé (le script crée un fichier par compagnie dans ton Drive).
 * 4. Recharge la feuille : un menu « FrigoMètre » apparaît.
 *
 * NUMÉRO D'ÉQUIPE : n'importe qui entre un numéro (4 à 10 chiffres) dans l'app ; tous ceux qui entrent
 *   le même numéro partagent la même mémoire. Un numéro jamais vu est créé tout seul (ligne ajoutée
 *   dans l'onglet Compagnies). Pour fermer un numéro : colonne « Actif » → Non.
 * AJOUTER UNE COMPAGNIE (facultatif) : menu FrigoMètre > Ajouter une compagnie…
 *   Le script crée son code à 4 chiffres et son fichier. Donne le code seulement à cette compagnie.
 * RETIRER L'ACCÈS : onglet Compagnies, colonne « Actif » → Non.
 * NOUVEAU CODE (code divulgué) : menu FrigoMètre > Changer le code d'une compagnie…
 *
 * SÉCURITÉ DES NOTES
 * - Copie automatique de chaque compagnie chaque nuit (vers 2 h) dans le dossier
 *   « FrigoMètre sauvegardes » de ton Drive. On garde les 60 derniers jours, puis
 *   une copie par mois pour toujours. Elle s'active toute seule à la première compagnie ;
 *   sinon : menu FrigoMètre > Activer la sauvegarde chaque nuit.
 * - Pour revenir en arrière : ouvre la copie voulue dans le dossier de sauvegardes.
 * - Google Sheets garde aussi l'historique des versions (Fichier > Historique des versions).
 */

const LIEN_APP = 'https://jaytbnk.github.io/frigometre/';
const ENT_CIE = ['Compagnie', 'Code', 'Actif', 'Fichier', 'Créée le', 'Dossier photos', 'Jeton (ne pas modifier)', 'Mot de passe patron (chiffré)'];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('FrigoMètre')
    .addItem('Ajouter une compagnie…', 'ajouterCompagnie')
    .addItem('Changer le code d\'une compagnie…', 'changerCode')
    .addSeparator()
    .addItem('Activer la sauvegarde chaque nuit', 'activerSauvegarde')
    .addItem('Sauvegarder maintenant', 'sauvegarderMaintenant')
    .addToUi();
}

function normCode(c) { return String(c || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); }

// Code à 4 chiffres, différent des autres compagnies.
function nouveauCode() {
  const pris = feuilleCie().getDataRange().getValues().slice(1).map(function (r) { return normCode(r[1]); });
  for (let k = 0; k < 200; k++) {
    const o = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Date.now() + k);
    const n = (((o[0] & 255) << 16 | (o[1] & 255) << 8 | (o[2] & 255)) % 9000) + 1000;
    const c = String(n);
    if (pris.indexOf(c) < 0) return c;
  }
  throw new Error('Plus de code libre');
}

// Jeton secret remis au téléphone après un code correct : les synchronisations suivantes
// l'utilisent, donc le blocage anti-devinette n'empêche jamais l'équipe déjà connectée de travailler.
function nouveauJeton() {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid() + Date.now())).replace(/=+$/, '');
}

function feuilleCie() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let f = ss.getSheetByName('Compagnies');
  if (!f) { f = ss.insertSheet('Compagnies', 0); f.appendRow(ENT_CIE); f.setFrozenRows(1); f.getRange('B:B').setNumberFormat('@'); f.getRange('G:G').setNumberFormat('@'); }
  else if (f.getRange(1, ENT_CIE.length).getValue() !== ENT_CIE[ENT_CIE.length - 1]) f.getRange(1, 1, 1, ENT_CIE.length).setValues([ENT_CIE]);
  return f;
}

// ---------- patrons ----------
function hacher(mdp, sel) {
  sel = sel || nouveauJeton().slice(0, 16);
  return sel + ':' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, sel + '|' + mdp));
}
function verifierMdp(stocke, mdp) {
  const s = String(stocke || ''), i = s.indexOf(':');
  return i > 0 && hacher(String(mdp || ''), s.slice(0, i)) === s;
}
function cidDe(id) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, 'frigo|' + id).slice(0, 8).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}
function feuilleInv() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let f = ss.getSheetByName('Invitations');
  if (!f) { f = ss.insertSheet('Invitations'); f.appendRow(['Clé d\'invitation', 'Créée le', 'Utilisée le', 'Compagnie créée']); f.setFrozenRows(1); f.getRange('A:A').setNumberFormat('@'); }
  return f;
}
function inviterPatron() {
  const A = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789', o = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Date.now());
  let c = '';
  for (let i = 0; i < 8; i++) c += A[(o[i] + 256) % A.length] + (i === 3 ? '-' : '');
  feuilleInv().appendRow([c, new Date(), '', '']);
  SpreadsheetApp.getUi().alert('Clé d\'invitation : ' + c,
    'Envoie ce lien au patron de la compagnie :\n' + LIEN_APP + '?inv=' + c +
    '\n\nIl choisit le nom de sa compagnie et son mot de passe patron, puis reçoit le code à 4 chiffres pour ses employés.' +
    '\nLa clé ne sert qu\'une seule fois.', SpreadsheetApp.getUi().ButtonSet.OK);
}
function definirMdp() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Mot de passe patron', 'Nom exact de la compagnie :', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const nom = r.getResponseText().trim().toLowerCase(), f = feuilleCie(), v = f.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]).trim().toLowerCase() === nom) {
      const m = ui.prompt('Mot de passe patron', 'Nouveau mot de passe (6 caractères ou plus) :', ui.ButtonSet.OK_CANCEL);
      if (m.getSelectedButton() !== ui.Button.OK) return;
      const mdp = m.getResponseText();
      if (mdp.length < 6) { ui.alert('Trop court : 6 caractères minimum.'); return; }
      f.getRange(i + 1, 8).setValue(hacher(mdp));
      ui.alert('Mot de passe patron enregistré pour ' + v[i][0] + '.');
      return;
    }
  }
  ui.alert('Aucune compagnie à ce nom.');
}
// Création par le patron, depuis l'app (avec une clé d'invitation).
function creerParPatron(c) {
  if (bloque()) return { ok: false, error: 'bloque' };
  const nom = String(c.nom || '').trim().replace(/\s+/g, ' ').slice(0, 60), mdp = String(c.mdp || '');
  if (nom.length < 2) return { ok: false, error: 'nom' };
  if (mdp.length < 6) return { ok: false, error: 'mdp' };
  const fi = feuilleInv(), vi = fi.getDataRange().getValues(), cle = normCode(c.inv);
  let r = -1;
  for (let i = 1; i < vi.length; i++) if (cle.length >= 6 && normCode(vi[i][0]) === cle && !vi[i][2]) r = i;
  if (r < 0) { noterEchec(); return { ok: false, error: 'invitation' }; }
  const fc = feuilleCie();
  const pris = fc.getDataRange().getValues().slice(1).some(function (x) { return String(x[0]).trim().toLowerCase() === nom.toLowerCase(); });
  if (pris) return { ok: false, error: 'existe' };
  const code = nouveauCode(), jeton = nouveauJeton(), fichier = SpreadsheetApp.create('FrigoMètre — ' + nom);
  fc.getRange('B:B').setNumberFormat('@');
  fc.appendRow([nom, code, 'Oui', fichier.getUrl(), new Date(), '', jeton, hacher(mdp)]);
  fi.getRange(r + 1, 3, 1, 2).setValues([[new Date(), nom]]);
  try { installerSauvegarde(); } catch (e) {}
  return { ok: true, nom: nom, code: code, jeton: jeton, cid: cidDe(fichier.getId()) };
}
function changerParPatron(cie, c) {
  if (!verifierMdp(cie.mdp, c.mdp)) { noterEchec(); return { ok: false, error: 'mdp' }; }
  const code = nouveauCode(), jeton = nouveauJeton(), f = feuilleCie();
  f.getRange(cie.rang, 2).setNumberFormat('@').setValue(code);
  f.getRange(cie.rang, 7).setValue(jeton);
  return { ok: true, nom: cie.nom, code: code, jeton: jeton, cid: cie.cid };
}

function ajouterCompagnie() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Nouvelle compagnie', 'Nom de la compagnie :', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const nom = r.getResponseText().trim();
  if (!nom) return;
  const code = nouveauCode();
  const fichier = SpreadsheetApp.create('FrigoMètre — ' + nom);
  const f = feuilleCie(); f.getRange('B:B').setNumberFormat('@');
  f.appendRow([nom, code, 'Oui', fichier.getUrl(), new Date(), '', nouveauJeton()]);
  installerSauvegarde();
  ui.alert('Compagnie ajoutée : ' + nom,
    'Code : ' + code + '\n\nLien d\'invitation :\n' + LIEN_APP + '?code=' + code +
    '\n\nDonne ce code seulement aux employés de ' + nom + '. Il donne accès à leurs logements.', ui.ButtonSet.OK);
}

function changerCode() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Changer le code', 'Nom exact de la compagnie :', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const nom = r.getResponseText().trim().toLowerCase();
  const f = feuilleCie(), v = f.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]).trim().toLowerCase() === nom) {
      const code = nouveauCode();
      f.getRange(i + 1, 2).setNumberFormat('@').setValue(code);
      f.getRange(i + 1, 7).setValue(nouveauJeton());
      ui.alert('Nouveau code pour ' + v[i][0], code + '\n\n' + LIEN_APP + '?code=' + code +
        '\n\nL\'ancien code ne fonctionne plus et les téléphones déjà connectés sont déconnectés. Chaque employé doit entrer le nouveau code.', ui.ButtonSet.OK);
      return;
    }
  }
  ui.alert('Aucune compagnie à ce nom.');
}

// ---------- sauvegardes ----------
function installerSauvegarde() {
  const existe = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'sauvegarde'; });
  if (!existe) ScriptApp.newTrigger('sauvegarde').timeBased().everyDays(1).atHour(2).create();
  return !existe;
}
function activerSauvegarde() {
  const nouv = installerSauvegarde();
  SpreadsheetApp.getUi().alert(nouv ? 'Sauvegarde activée : une copie de chaque compagnie sera faite chaque nuit.' : 'La sauvegarde chaque nuit est déjà active.');
}
function sauvegarderMaintenant() {
  const n = sauvegarde();
  SpreadsheetApp.getUi().alert(n + ' compagnie(s) sauvegardée(s) dans le dossier « FrigoMètre sauvegardes ».');
}
function sousDossier(parent, nom) {
  const it = parent.getFoldersByName(nom);
  return it.hasNext() ? it.next() : parent.createFolder(nom);
}
function sauvegarde() {
  const racine = sousDossier(DriveApp.getRootFolder(), 'FrigoMètre sauvegardes');
  const jour = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const limite = Date.now() - 60 * 864e5;
  const v = feuilleCie().getDataRange().getValues();
  let n = 0;
  for (let i = 1; i < v.length; i++) {
    const lien = String(v[i][3]).trim();
    if (!lien) continue;
    try {
      const m = /\/d\/([\w-]{20,})/.exec(lien);
      const f = DriveApp.getFileById(m ? m[1] : lien);
      const d = sousDossier(racine, String(v[i][0]));
      const nomCopie = String(v[i][0]) + ' — ' + jour;
      if (!d.getFilesByName(nomCopie).hasNext()) f.makeCopy(nomCopie, d);
      n++;
      // ménage : garder 60 jours, puis seulement la copie du 1er de chaque mois
      const it = d.getFiles();
      while (it.hasNext()) {
        const c = it.next(), dm = /(\d{4})-(\d{2})-(\d{2})$/.exec(c.getName());
        if (dm && dm[3] !== '01' && new Date(+dm[1], +dm[2] - 1, +dm[3]).getTime() < limite) c.setTrashed(true);
      }
    } catch (e) { console.error('Sauvegarde ' + v[i][0] + ' : ' + e); }
  }
  return n;
}

// ---------- limite de création ----------
// N'importe quel numéro de 4 à 10 chiffres ouvre la mémoire de cette équipe (créée au premier usage).
// Pour éviter qu'on remplisse ton Drive : au plus 5 nouvelles équipes par heure et 20 par jour.
// Au-delà, les nouveaux numéros attendent un peu et tu reçois un courriel. Les équipes existantes marchent toujours.
const MAX_HEURE = 5, MAX_JOUR = 20;
function echecs() {
  const p = PropertiesService.getScriptProperties();
  let a = [];
  try { a = JSON.parse(p.getProperty('echecs') || '[]'); } catch (e) {}
  return a.filter(function (t) { return Date.now() - t < 864e5; });
}
function bloque() {
  const a = echecs(), h = a.filter(function (t) { return Date.now() - t < 36e5; }).length;
  return h >= MAX_HEURE || a.length >= MAX_JOUR;
}
function noterEchec() {
  const p = PropertiesService.getScriptProperties(), a = echecs();
  a.push(Date.now());
  p.setProperty('echecs', JSON.stringify(a.slice(-100)));
  if (bloque()) {
    const dernier = +p.getProperty('alerte') || 0;
    if (Date.now() - dernier > 864e5) {
      p.setProperty('alerte', String(Date.now()));
      try {
        MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'FrigoMètre : beaucoup de nouvelles équipes',
          'Beaucoup de nouveaux numéros d\'équipe ont été créés dans FrigoMètre. Les nouvelles équipes attendent un moment ; ' +
          'les équipes existantes continuent de fonctionner.\n\nRegarde l\'onglet Compagnies de ta feuille Admin : tu peux mettre « Non » dans « Actif » pour fermer un numéro.');
      } catch (e) {}
    }
  }
}

function ligneCie(v, i) {
  if (!/^(oui|o|yes|1|vrai|true)$/i.test(String(v[i][2]).trim())) return null;
  const lien = String(v[i][3]).trim();
  const m = /\/d\/([\w-]{20,})/.exec(lien);
  const fid = m ? m[1] : lien;
  return { nom: String(v[i][0]), rang: i + 1, dossier: String(v[i][5] || ''), jeton: String(v[i][6] || ''), mdp: String(v[i][7] || ''), cid: cidDe(fid), ss: SpreadsheetApp.openById(fid) };
}

function trouverCie(code, jeton) {
  const f = feuilleCie(), v = f.getDataRange().getValues();
  const j = String(jeton || '');
  if (j.length >= 20) {
    for (let i = 1; i < v.length; i++) if (String(v[i][6] || '') === j) return ligneCie(v, i);
  }
  const c = normCode(code);
  if (c.length < 4) return null;
  for (let i = 1; i < v.length; i++) {
    if (normCode(v[i][1]) === c) {
      if (!v[i][6]) { v[i][6] = nouveauJeton(); f.getRange(i + 1, 7).setValue(v[i][6]); }
      return ligneCie(v, i);
    }
  }
  // Numéro jamais vu : on crée la mémoire de cette équipe tout de suite.
  if (!/^\d{4,10}$/.test(c)) return null;
  if (bloque()) return { bloque: true };
  noterEchec();
  const nom = 'Équipe ' + c, jet = nouveauJeton(), fichier = SpreadsheetApp.create('FrigoMètre — ' + nom);
  f.getRange('B:B').setNumberFormat('@');
  f.appendRow([nom, c, 'Oui', fichier.getUrl(), new Date(), '', jet, '']);
  try { installerSauvegarde(); } catch (e) {}
  return { nom: nom, rang: f.getLastRow(), dossier: '', jeton: jet, mdp: '', cid: cidDe(fichier.getId()), ss: fichier, nouveau: true };
}

// Photos : un dossier Google Drive par compagnie, une image par photo.
function dossierPhotos(cie) {
  if (cie.dossier) { try { return DriveApp.getFolderById(cie.dossier); } catch (e) {} }
  const d = DriveApp.createFolder('FrigoMètre photos — ' + cie.nom);
  feuilleCie().getRange(cie.rang, 6).setValue(d.getId());
  return d;
}

function photo(cie, corps) {
  const id = String(corps.id || '');
  if (!/^[\w-]{4,40}$/.test(id)) return { ok: false, error: 'id' };
  const nom = id + '.jpg';
  if (corps.action === 'photo_put') {
    const m = /^data:image\/jpeg;base64,([A-Za-z0-9+/=]+)$/.exec(String(corps.data || ''));
    if (!m || m[1].length > 6000000) return { ok: false, error: 'image' };
    const verrou = LockService.getScriptLock();
    verrou.waitLock(25000);
    try {
      const d = dossierPhotos(cie);
      if (!d.getFilesByName(nom).hasNext()) d.createFile(Utilities.newBlob(Utilities.base64Decode(m[1]), 'image/jpeg', nom));
    } finally { verrou.releaseLock(); }
    return { ok: true, photo: true };
  }
  if (corps.action === 'photo_get') {
    const f = dossierPhotos(cie).getFilesByName(nom);
    return { ok: true, photo: true, data: f.hasNext() ? 'data:image/jpeg;base64,' + Utilities.base64Encode(f.next().getBlob().getBytes()) : null };
  }
  if (corps.action === 'photo_del') {
    const f = dossierPhotos(cie).getFilesByName(nom);
    while (f.hasNext()) f.next().setTrashed(true);
    return { ok: true, photo: true };
  }
  return { ok: false, error: 'action' };
}

function doGet(e) {
  try { return sortie(traiter({ code: e && e.parameter ? e.parameter.code : '' })); }
  catch (err) { return sortie({ ok: false, error: 'serveur', detail: String(err && err.message || err).slice(0, 300) }); }
}

// toujours une réponse JSON : une erreur du script ne doit jamais ressembler à « pas de connexion » dans l'app
function doPost(e) {
  let corps = {};
  try { corps = JSON.parse(e.postData.contents); } catch (err) {}
  try { return sortie(traiter(corps)); }
  catch (err) { return sortie({ ok: false, error: 'serveur', detail: String(err && err.message || err).slice(0, 300) }); }
}

function sortie(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function traiter(corps) {
  corps = corps || {};
  // compte sans numéro d'équipe (créer, se connecter, mot de passe oublié…)
  if (corps.action && /^acc_/.test(corps.action) && !corps.code && !corps.jeton) return comptes(null, corps);
  const v0 = LockService.getScriptLock();
  v0.waitLock(25000);
  let cie;
  try {
    if (corps && corps.action === 'creer') return creerParPatron(corps);
    cie = corps ? trouverCie(corps.code, corps.jeton) : null;
    if (cie && !cie.bloque && corps.action === 'changer_code') return changerParPatron(cie, corps);
  } finally { v0.releaseLock(); }
  if (cie && cie.bloque) return { ok: false, error: 'bloque' };
  if (!cie) return { ok: false, error: 'code' };
  if (corps.action && /^acc_/.test(corps.action)) return comptes(cie, corps);
  // accès à l'équipe : un nouvel appareil (numéro seulement, sans jeton) attend que l'admin accepte
  const viaJeton = String(corps.jeton || '').length >= 20 && String(corps.jeton) === cie.jeton;
  if (corps.action === 'acces_decider') return accesDecider(cie, corps, viaJeton);
  if (corps.action === 'acces_demander') return accesDemander(cie, corps);
  const porte = accesPorte(cie, corps, viaJeton);
  if (porte.err) return porte.err;
  const lecture = porte.mode === 'lecture';
  if (lecture && corps.action && corps.action !== 'photo_get') return { ok: false, error: 'lecture' };
  if (corps.action) return photo(cie, corps);
  const verrou = LockService.getScriptLock();
  verrou.waitLock(25000);
  try {
    const actuel = lire(cie.ss);
    if (lecture) {   // en lecture : il voit tout ; on garde seulement sa présence du jour (fiche vide), rien d'autre
      const pres = corps.data && Array.isArray(corps.data.notes) ? corps.data.notes.filter(function (o) { return o && o.k === 'jr' && (!o.tx || !o.tx.length) && (!o.sk || !o.sk.length); }) : [];
      const fus = pres.length ? fusionner(actuel, { notes: pres, projects: [], del: [] }) : actuel;
      if (pres.length && signature(fus) !== signature(actuel)) ecrire(cie.ss, fus);
      return { ok: true, nom: cie.nom, cid: cie.cid, role: '', lecture: true, demande: !!porte.demande, data: fus };
    }
    const role = roleSession(cie, corps.session);
    if (corps.data && role !== 'admin') corps.data = proteger(actuel, corps.data);
    const fusion = corps.data ? fusionner(actuel, corps.data) : actuel;
    if (corps.data && signature(fusion) !== signature(actuel)) ecrire(cie.ss, fusion);
    const rep = { ok: true, nom: cie.nom, jeton: cie.jeton, cid: cie.cid, nouveau: !!cie.nouveau, role: role || '', sess: !corps.session ? '' : role === null ? 'err' : role ? 'ok' : 'bad', data: fusion };
    try { if (peutDecider(cie, role, corps, fusion.projects || [])) rep.acces = accesEnAttente(cie); } catch (e) {}
    return rep;
  } finally {
    verrou.releaseLock();
  }
}

function signature(d) {
  const tri = function (a) { return (a || []).map(function (o) { return JSON.stringify(o); }).sort().join('\n'); };
  return tri(d.notes) + '\u0001' + tri(d.projects) + '\u0001' + tri(d.del);
}

function fusionner(a, b) {
  const sup = new Map();
  [].concat(a.del || [], b.del || []).forEach(function (d) {
    if (!d || !d.id) return;
    const id = String(d.id), u = +d.u || 0;
    if (!sup.has(id) || sup.get(id) < u) sup.set(id, u);
  });
  const mort = function (id, u) { return sup.has(id) && sup.get(id) >= (+u || 0); };
  const liste = function (x, y) {
    const m = new Map();
    [].concat(x || [], y || []).forEach(function (o) {
      if (!o || !o.id) return;
      const id = String(o.id), prev = m.get(id);
      if (!prev || (+o.u || 0) > (+prev.u || 0)) m.set(id, o);
    });
    return Array.from(m.values()).filter(function (o) { return !mort(String(o.id), o.u); });
  };
  return {
    notes: liste(a.notes, b.notes),
    projects: liste(a.projects, b.projects),
    del: Array.from(sup.entries()).map(function (e) { return { id: e[0], u: e[1] }; }).slice(-3000)
  };
}

function feuille(ss, nom, entetes) {
  let f = ss.getSheetByName(nom);
  if (!f) { f = ss.insertSheet(nom); f.appendRow(entetes); f.setFrozenRows(1); }
  return f;
}

const ENT_LOG = ['Projet', 'Logement', 'Étage', 'Condenseur (emplacement)', 'Condenseur posé', 'Tête posée', 'Piping fait', 'Flares faits', 'Filage', 'Drain', 'Finition', 'Lignes (pi)', 'Charge add. (oz)', 'Photos', 'Statut', 'Mis sous pression', 'Pression (psig)', 'Vérifié', 'Pression lue (psig)', 'Résultat', 'Mise en marche', 'Vide (microns)', 'Notes', '_id', '_json'];
const ENT_PJ = ['Nom', '_id', '_json'];
const ENT_DEL = ['_id', '_u'];

function lignes(f) {
  const n = f.getLastRow();
  return n < 2 ? [] : f.getRange(2, 1, n - 1, f.getLastColumn()).getValues();
}

function lire(ss) {
  const parse = function (t) { try { return JSON.parse(t); } catch (e) { return null; } };
  const notes = lignes(feuille(ss, 'Logements', ENT_LOG)).map(function (r) { return parse(r[r.length - 1]); }).filter(Boolean);
  const projects = lignes(feuille(ss, 'Projets', ENT_PJ)).map(function (r) { return parse(r[2]); }).filter(Boolean);
  const del = lignes(feuille(ss, 'Supprimés', ENT_DEL)).map(function (r) { return { id: String(r[0]), u: +r[1] || 0 }; });
  return { notes: notes, projects: projects, del: del };
}

// Écrit d'abord les nouvelles lignes, puis efface seulement ce qui dépasse :
// la feuille n'est jamais vide, même si le script est interrompu.
function remplacer(f, entetes, rangees) {
  const vieux = f.getLastRow(), vieuxCol = f.getLastColumn();
  f.getRange(1, 1, 1, entetes.length).setValues([entetes]);
  if (rangees.length) {
    const r = f.getRange(2, 1, rangees.length, entetes.length);
    r.setNumberFormat('@');
    r.setValues(rangees);
  }
  if (vieux > rangees.length + 1) f.getRange(rangees.length + 2, 1, vieux - rangees.length - 1, Math.max(vieuxCol, entetes.length)).clearContent();
  if (vieuxCol > entetes.length) f.getRange(1, entetes.length + 1, Math.max(vieux, rangees.length + 1), vieuxCol - entetes.length).clearContent();
}

function ecrire(ss, d) {
  const nomPj = {};
  d.projects.forEach(function (p) { nomPj[p.id] = p.name; });
  const txt = function (v) { const t = v == null ? '' : String(v); return /^[=+\-@]/.test(t) ? "'" + t : t; };
  const logs = d.notes.map(function (n) {
    const pr = n.pr || {}, c = n.chk || {}, ins = n.ins || {};
    const LOC = { balcon: 'Balcon', toit: 'Toit', ssol: 'Sous-sol', autre: 'Autre' };
    const m = /^\s*(\d{3,4})\s*[a-z]?\s*$/i.exec(n.log || ''), et = m ? Math.floor(+m[1] / 100) : 0;
    const lg = n.lg, num = function (x) { return parseFloat(String(x == null ? '' : x).replace(',', '.')); };
    const oz = lg ? Math.max(0, num(lg.L) - num(lg.pre)) * num(lg.r) : NaN, charge = isFinite(oz) ? Math.round(oz * 10) / 10 : '';
    const by = n.by || {}, qui = function (k) { return txt((ins[k] || '') + (ins[k] && by[k] ? ' (' + by[k] + ')' : '')); };
    const fait = ['cond', 'tete', 'lig', 'fl'].filter(function (k) { return ins[k]; }).length;
    const statut = n.kk ? 'Ligne kinkée' : n.mm && c.r !== 'bad' ? 'Mise en marche faite' : n.chk ? (c.r === 'bad' ? 'Fuite' : 'Pression vérifiée') : n.pr ? 'Sous pression' : fait === 4 ? 'Prêt à mettre en pression' : 'Non complété ' + fait + '/4';
    return [
      txt(nomPj[n.pj] || ''), txt(n.log), et ? (et === 1 ? '1er' : et + 'e') : '',
      txt((LOC[n.loc] || '') + (n.locd ? ' · ' + n.locd : '')),
      qui('cond'), qui('tete'), qui('lig'), qui('fl'), qui('fil'), qui('dr'), qui('fin'),
      lg ? txt(lg.L) : '', charge, (n.ph || []).length || '', statut, txt((pr.date || '') + (by.pr ? ' (' + by.pr + ')' : '')), txt(pr.p),
      txt((c.date || '') + (by.chk ? ' (' + by.chk + ')' : '')), txt(c.p), c.r === 'ok' ? 'Tient la pression' : c.r === 'bad' ? 'Baisse / fuite' : '', txt((n.mm || '') + (n.mm && by.mm ? ' (' + by.mm + ')' : '')),
      txt(c.v), txt(n.n), txt(n.id), JSON.stringify(n)
    ];
  });
  remplacer(feuille(ss, 'Logements', ENT_LOG), ENT_LOG, logs);
  remplacer(feuille(ss, 'Projets', ENT_PJ), ENT_PJ, d.projects.map(function (p) { return [txt(p.name), txt(p.id), JSON.stringify(p)]; }));
  remplacer(feuille(ss, 'Supprimés', ENT_DEL), ENT_DEL, d.del.map(function (x) { return [x.id, x.u]; }));
}

// ---------- comptes (nom, courriel, mot de passe) et droits admin ----------
// À LANCER UNE FOIS dans l'éditeur (menu des fonctions > autoriserCourriel > Exécuter) : Google demande la permission
// d'envoyer des courriels (pour « mot de passe oublié ») et t'envoie un courriel de test.
function autoriserCourriel() {
  const moi = Session.getEffectiveUser().getEmail();
  MailApp.sendEmail(moi, 'TaillonPro — test des courriels', 'Les courriels de « mot de passe oublié » fonctionnent.\n\n' + LIEN_APP);
  return 'Courriel de test envoyé à ' + moi + ' (quota restant aujourd\'hui : ' + MailApp.getRemainingDailyQuota() + ')';
}
// ---------- comptes ----------
// Un seul compte par personne, pour toutes les équipes : onglet « Comptes (tous) » dans ce fichier Admin
// (nom, courriel, mot de passe chiffré, sessions, équipes). On peut créer son compte sans numéro d'équipe.
// Dans le fichier de chaque équipe, l'onglet « Comptes » dit qui est membre et son rôle (admin / membre) :
// le premier compte qui entre dans une équipe en devient admin ; un admin peut nommer d'autres admins.
// Tu peux aussi changer la colonne « Rôle » à la main (admin / membre).
const ENT_ACC = ['Nom', 'Courriel', 'Rôle', 'Ajouté le', 'Mot de passe (chiffré)', 'Sessions (ne pas modifier)', 'Code oubli (chiffré)', 'Code expire', 'Essais'];
const ENT_ACCG = ['Nom', 'Courriel', 'Créé le', 'Mot de passe (chiffré)', 'Sessions (ne pas modifier)', 'Code oubli (chiffré)', 'Code expire', 'Essais', 'Équipes (ne pas modifier)'];
function feuilleAcc(cie) {
  const f = feuille(cie.ss, 'Comptes', ENT_ACC);
  if (f.getRange(1, ENT_ACC.length).getValue() !== ENT_ACC[ENT_ACC.length - 1]) f.getRange(1, 1, 1, ENT_ACC.length).setValues([ENT_ACC]);
  return f;
}
function sha(t) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(t))); }
function normCourriel(e) { return String(e || '').trim().toLowerCase(); }
function parseListe(t) { try { const a = JSON.parse(t || '[]'); return Array.isArray(a) ? a.map(String) : []; } catch (e) { return []; } }

// tous les comptes (fichier Admin)
function feuilleAccG() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let f = ss.getSheetByName('Comptes (tous)');
  if (!f) {
    f = ss.insertSheet('Comptes (tous)');
    f.appendRow(ENT_ACCG); f.setFrozenRows(1); f.getRange('A:I').setNumberFormat('@');
    migrerComptes(f);
  }
  return f;
}
function lireComptesG() {
  const f = feuilleAccG(), v = lignes(f);
  return { f: f, L: v.map(function (r, i) {
    return { rang: i + 2, nom: String(r[0]), email: normCourriel(r[1]), cree: r[2], mdp: String(r[3] || ''), ses: parseListe(r[4]), code: String(r[5] || ''), exp: +r[6] || 0, essais: +r[7] || 0, eq: parseListe(r[8]) };
  }) };
}
function ecrireCompteG(f, a) {
  f.getRange(a.rang, 1, 1, ENT_ACCG.length).setNumberFormat('@').setValues([[a.nom, a.email, String(a.cree || ''), a.mdp, JSON.stringify(a.ses.slice(-15)), a.code, String(a.exp || ''), String(a.essais || 0), JSON.stringify(a.eq.slice(-30))]]);
}
// nouvelle ligne écrite tout de suite (une ligne vide ajoutée ne compte pas pour getLastRow : le compte suivant écrasait le précédent)
function nouveauCompteG(G, nom, email, mdp) {
  const fin = Math.max(G.f.getLastRow(), 1, G.L.reduce(function (m, x) { return Math.max(m, x.rang || 0); }, 0));
  const a = { rang: fin + 1, nom: nom, email: email, cree: new Date().toISOString().slice(0, 10), mdp: mdp, ses: [], code: '', exp: 0, essais: 0, eq: [] };
  G.L.push(a);
  ecrireCompteG(G.f, a);
  return a;
}
// La première fois : on reprend les comptes faits dans les équipes (même mot de passe, mêmes sessions : personne n'est déconnecté).
function migrerComptes(fG, G0) {
  const G = G0 || { f: fG, L: [] };
  const f = feuilleCie(), v = f.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    let cie = null;
    try { cie = ligneCie(v, i); } catch (e) { cie = null; }
    if (!cie) continue;
    const fa = cie.ss.getSheetByName('Comptes');
    if (!fa) continue;
    lignes(fa).forEach(function (r) {
      const email = normCourriel(r[1]);
      if (!email || !r[4]) return;
      let a = null;
      for (let j = 0; j < G.L.length; j++) if (G.L[j].email === email) a = G.L[j];
      if (!a) a = nouveauCompteG(G, String(r[0]), email, String(r[4]));
      parseListe(r[5]).forEach(function (s) { if (a.ses.indexOf(s) < 0) a.ses.push(s); });
      if (a.eq.indexOf(cie.cid) < 0) a.eq.push(cie.cid);
      ecrireCompteG(fG, a);
    });
  }
}

// membres d'une équipe (fichier de l'équipe)
function lireMembres(cie) {
  const f = feuilleAcc(cie), v = lignes(f);
  return { f: f, L: v.map(function (r, i) { return { rang: i + 2, nom: String(r[0]), email: normCourriel(r[1]), role: /^admin/i.test(String(r[2])) ? 'admin' : 'membre' }; }).filter(function (m) { return m.email; }) };
}
function membre(cie, a, M) {
  M = M || lireMembres(cie);
  for (let i = 0; i < M.L.length; i++) if (M.L[i].email === a.email) return M.L[i];
  return null;
}
// le compte entre dans l'équipe (s'il n'y est pas déjà) ; renvoie son rôle
function entrer(cie, a, G) {
  const M = lireMembres(cie);
  let m = membre(cie, a, M);
  if (!m) {
    const admin = !M.L.some(function (x) { return x.role === 'admin'; });
    M.f.appendRow([a.nom, a.email, admin ? 'admin' : 'membre', new Date(), '', '', '', '', '']);
    m = { nom: a.nom, email: a.email, role: admin ? 'admin' : 'membre' };
  }
  const k = a.eq.indexOf(cie.cid);
  if (k < 0 || k !== a.eq.length - 1) { if (k >= 0) a.eq.splice(k, 1); a.eq.push(cie.cid); ecrireCompteG(G.f, a); }
  return m.role;
}
function nouvelleSession(a) { const t = nouveauJeton(); a.ses.push(sha(t)); return t; }
function compteSessionG(session, G) {
  if (!session || String(session).length < 20) return null;
  const h = sha(session);
  G = G || lireComptesG();
  for (let i = 0; i < G.L.length; i++) if (G.L[i].ses.indexOf(h) >= 0) return G.L[i];
  return null;
}
// rôle du compte dans l'équipe (pendant la synchro) : '' = pas de compte ou session plus valide
function roleSession(cie, session) {
  try {
    if (!session) return '';
    const G = lireComptesG(), a = compteSessionG(session, G);
    return a ? entrer(cie, a, G) : '';
  } catch (e) { return null; }   // erreur : on ne sait pas (l'app ne déconnecte pas le compte)
}
function publicCompte(a, role) { return { nom: a.nom, email: a.email, role: role || '' }; }
// les équipes du compte (la plus récente d'abord), pour y revenir sans entrer le numéro
function equipesDe(a) {
  if (!a.eq.length) return [];
  const f = feuilleCie(), v = f.getDataRange().getValues(), out = [];
  for (let k = a.eq.length - 1; k >= 0; k--) {
    for (let i = 1; i < v.length; i++) {
      if (!/^(oui|o|yes|1|vrai|true)$/i.test(String(v[i][2]).trim())) continue;
      const m = /\/d\/([\w-]{20,})/.exec(String(v[i][3])), fid = m ? m[1] : String(v[i][3]).trim();
      if (cidDe(fid) === a.eq[k]) { out.push({ nom: String(v[i][0]), code: String(v[i][1]) }); break; }
    }
  }
  return out;
}
// anti-devinette : 8 essais ratés par courriel par 15 minutes
function tropEssais(cle) {
  const c = CacheService.getScriptCache(), n = +(c.get(cle) || 0);
  return n >= 8;
}
function rate(cle) { const c = CacheService.getScriptCache(); c.put(cle, String((+(c.get(cle) || 0)) + 1), 900); }

function codesDe(a) {
  const t = String(a.code || '');
  if (!t) return [];
  if (t.indexOf('|') < 0) return [{ h: t, exp: +a.exp || 0 }];   // ancien format : un seul code
  return t.split(';').map(function (x) { const p = x.split('|'); return { h: p[0], exp: +p[1] || 0 }; }).filter(function (c) { return c.h; });
}
function ajouterCode(a, code, minutes) {
  const now = Date.now(), L = codesDe(a).filter(function (c) { return c.exp > now; });
  L.push({ h: sha(code + '|' + a.email), exp: now + minutes * 60 * 1000 });
  const k = L.slice(-3);
  a.code = k.map(function (c) { return c.h + '|' + c.exp; }).join(';');
  a.exp = k[k.length - 1].exp; a.essais = 0;
}
function comptes(cie, corps) {
  try { return comptes_(cie, corps); }
  catch (err) { return { ok: false, error: 'serveur', detail: String(err && err.message || err).slice(0, 300) }; }
}
function comptes_(cie, corps) {
  const verrou = LockService.getScriptLock();
  verrou.waitLock(25000);
  try {
    const act = corps.action, email = normCourriel(corps.email), G = lireComptesG();
    const trouve = function (e) { for (let i = 0; i < G.L.length; i++) if (G.L[i].email === e) return G.L[i]; return null; };
    // compte créé avec une ancienne version (dans l'onglet « Comptes » d'une équipe) mais pas encore dans « Comptes (tous) » : on le reprend
    if (email && !trouve(email) && /^acc_(connexion|oubli|inscrire|reinit)$/.test(act)) { try { migrerComptes(G.f, G); } catch (e) {} }
    const okMdp = function (m) { return String(m || '').length >= 4; };
    const okCourriel = /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email);
    const reponse = function (a, t) { const role = cie ? entrer(cie, a, G) : ''; return { ok: true, compte: publicCompte(a, role), session: t, equipes: equipesDe(a) }; };
    if (act === 'acc_inscrire') {
      const nom = String(corps.nom || '').trim().slice(0, 30);
      if (!nom) return { ok: false, error: 'nom' };
      if (!okCourriel) return { ok: false, error: 'courriel' };
      if (!okMdp(corps.mdp)) return { ok: false, error: 'mdp' };
      if (trouve(email)) return { ok: false, error: 'existe' };
      const a = nouveauCompteG(G, nom, email, hacher(String(corps.mdp)));
      const t = nouvelleSession(a); ecrireCompteG(G.f, a);
      return reponse(a, t);
    }
    if (act === 'acc_connexion') {
      const cle = 'cx|' + email;
      if (tropEssais(cle)) return { ok: false, error: 'attends' };
      const a = trouve(email);
      if (!a || !verifierMdp(a.mdp, String(corps.mdp || ''))) { rate(cle); return { ok: false, error: 'mauvais' }; }
      const t = nouvelleSession(a); ecrireCompteG(G.f, a);
      return reponse(a, t);
    }
    if (act === 'acc_oubli') {
      const cle = 'ob|' + email;
      if (tropEssais(cle)) return { ok: false, error: 'attends' };
      rate(cle);
      const a = trouve(email);
      if (a) {
        const code = String(Math.floor(100000 + Math.random() * 900000));
        ajouterCode(a, code, 30); ecrireCompteG(G.f, a);
        try {
          MailApp.sendEmail(a.email, 'TaillonPro — ton code : ' + code,
            'Bonjour ' + a.nom + ',\n\nTon code pour changer ton mot de passe TaillonPro : ' + code + '\n\nIl est valide 30 minutes. Si ce n\'est pas toi qui l\'as demandé, ignore ce courriel.\n\n' + LIEN_APP);
        } catch (err) { return { ok: false, error: 'envoi', detail: String(err && err.message || err).slice(0, 300) }; }
        return { ok: true };
      }
      // petite équipe : on dit clairement qu'aucun compte n'a ce courriel (sinon on attend un courriel qui ne vient jamais)
      return { ok: false, error: 'inconnu' };
    }
    if (act === 'acc_reinit') {
      const a = trouve(email);
      if (!a) return { ok: false, error: 'inconnu' };
      const now = Date.now(), C = codesDe(a), vivants = C.filter(function (c) { return c.exp > now; });
      if (!vivants.length) return { ok: false, error: C.length ? 'expire' : 'code' };
      if (a.essais >= 8) { a.code = ''; ecrireCompteG(G.f, a); return { ok: false, error: 'essais' }; }
      const h = sha(String(corps.ocode != null ? corps.ocode : corps.code || '').replace(/\s+/g, '') + '|' + a.email);
      if (!vivants.some(function (c) { return c.h === h; })) { a.essais++; ecrireCompteG(G.f, a); return { ok: false, error: 'code' }; }
      if (!okMdp(corps.mdp)) return { ok: false, error: 'mdp' };
      a.mdp = hacher(String(corps.mdp)); a.code = ''; a.exp = 0; a.essais = 0; a.ses = [];
      const t = nouvelleSession(a); ecrireCompteG(G.f, a);
      return reponse(a, t);
    }
    // actions qui demandent d'être connecté
    const moi = compteSessionG(corps.session, G);
    if (!moi) return { ok: false, error: 'session' };
    if (act === 'acc_moi') return reponse(moi, undefined);
    if (act === 'acc_sortir') { const h = sha(corps.session); moi.ses = moi.ses.filter(function (x) { return x !== h; }); ecrireCompteG(G.f, moi); return { ok: true }; }
    // gestion des admins : dans l'équipe où on est
    if (!cie) return { ok: false, error: 'code' };
    const M = lireMembres(cie), mm = membre(cie, moi, M);
    if (!mm || mm.role !== 'admin') return { ok: false, error: 'admin' };
    const liste = function () { return lireMembres(cie).L.map(function (m) { return publicCompte(m, m.role); }); };
    if (act === 'acc_liste') return { ok: true, comptes: liste() };
    // un admin donne un code à un membre qui ne reçoit pas le courriel « mot de passe oublié »
    if (act === 'acc_code') {
      const m = membre(cie, { email: email }, M), a = trouve(email);
      if (!m || !a) return { ok: false, error: 'introuvable' };
      const code = String(Math.floor(100000 + Math.random() * 900000));
      ajouterCode(a, code, 60); ecrireCompteG(G.f, a);
      return { ok: true, code: code, nom: a.nom };
    }
    if (act === 'acc_role') {
      const m = membre(cie, { email: email }, M), r = corps.role === 'admin' ? 'admin' : 'membre';
      if (!m) return { ok: false, error: 'introuvable' };
      if (r === 'membre' && m.role === 'admin' && M.L.filter(function (x) { return x.role === 'admin'; }).length < 2) return { ok: false, error: 'dernier' };
      M.f.getRange(m.rang, 3).setValue(r);
      return { ok: true, comptes: liste() };
    }
    return { ok: false, error: 'action' };
  } finally { verrou.releaseLock(); }
}


// ---------- Accès à l'équipe : demandes à accepter par l'admin ----------
// Onglet « Accès » dans le fichier de l'équipe : un appareil par ligne.
const ENT_AXS = ['Nom', 'Appareil', 'Statut', 'Demandé le', 'Décidé par', 'Décidé le', 'Vu le', 'Compte'];
function feuilleAxs(cie) { return feuille(cie.ss, 'Accès', ENT_AXS); }
function lireAcces(cie) {
  const f = feuilleAxs(cie), v = lignes(f);
  return { f: f, L: v.map(function (r, i) { return { rang: i + 2, nom: String(r[0]), dev: String(r[1]), statut: String(r[2]), t: r[3] instanceof Date ? r[3].getTime() : 0, par: String(r[4] || ''), compte: normCourriel(r[7] || '') }; }).filter(function (a) { return a.dev; }) };
}
function normDev(d) { d = String(d || ''); return /^[\w-]{12,64}$/.test(d) ? d : ''; }
function normNom(n) { return String(n || '').replace(/\s+/g, ' ').trim().slice(0, 30); }
// { mode: 'plein' } = membre accepté ; { mode: 'lecture', demande } = il voit sans modifier ; { err } = refusé
function accesPorte(cie, corps, viaJeton) {
  const dev = normDev(corps.dev), nom = normNom(corps.nom), PLEIN = { mode: 'plein' };
  if (!dev) return viaJeton || cie.nouveau ? PLEIN : { err: { ok: false, error: 'maj' } };   // vieille version sans jeton : doit se mettre à jour
  const verrou = LockService.getScriptLock();
  verrou.waitLock(25000);
  try {
    const A = lireAcces(cie);
    let a = null;
    for (let i = 0; i < A.L.length; i++) if (A.L[i].dev === dev) { a = A.L[i]; break; }
    const maintenant = new Date();
    if (cie.nouveau) {   // celui qui crée l'équipe y entre tout de suite
      if (!a) A.f.appendRow([nom || '?', dev, 'accepté', maintenant, 'création', maintenant, maintenant]);
      return PLEIN;
    }
    if (a && /^refus/.test(a.statut)) return { err: { ok: false, error: 'refuse' } };
    // le compte connecté (s'il y en a un) et son droit de modifier
    let c = null, m = null;
    try { c = compteSessionG(corps.session); m = c ? membre(cie, c) : null; } catch (e) { c = null; m = null; }
    // un compte peut modifier sans demande seulement s'il est admin de l'équipe, admin d'un chantier,
    // ou si un admin a déjà accepté un de ses appareils. Créer un compte ne suffit pas.
    const compteOk = function () {
      if (!c || !m) return false;
      if (m.role === 'admin') return true;
      try { if (estAdmChantier(cie, { session: corps.session })) return true; } catch (e) {}
      for (let i = 0; i < A.L.length; i++) if (A.L[i].compte === c.email && /^accept/.test(A.L[i].statut) && !/^compte /.test(A.L[i].par)) return true;
      return false;
    };
    if (a && /^accept/.test(a.statut)) {
      // ancien passe-droit : accepté seulement parce qu'il avait un compte → on revérifie
      if (/^compte /.test(a.par) && !compteOk()) {
        A.f.getRange(a.rang, 3, 1, 4).setValues([['lecture', a.t ? new Date(a.t) : maintenant, '', '']]);
        A.f.getRange(a.rang, 7).setValue(maintenant);
        return { mode: 'lecture', demande: false };
      }
      A.f.getRange(a.rang, 7).setValue(maintenant); return PLEIN;
    }
    // il a le jeton de l'équipe : membre d'avant le contrôle d'accès, accepté… sauf s'il est déjà inscrit en lecture
    if (viaJeton && !(a && /^(lecture|en attente)/.test(a.statut))) {
      if (!a) A.f.appendRow([nom || '?', dev, 'accepté', maintenant, 'déjà membre', maintenant, maintenant, c ? c.email : '']);
      return PLEIN;
    }
    if (compteOk()) {
      if (!a) A.f.appendRow([nom || c.nom, dev, 'accepté', maintenant, 'admin ' + c.email, maintenant, maintenant, c.email]);
      else A.f.getRange(a.rang, 3, 1, 6).setValues([['accepté', a.t ? new Date(a.t) : maintenant, 'admin ' + c.email, maintenant, maintenant, c.email]]);
      return PLEIN;
    }
    // nouvel appareil : il voit les chantiers en lecture seulement
    if (!a) {
      if (A.L.length >= 500) return { err: { ok: false, error: 'bloque' } };
      A.f.appendRow([nom || (c && c.nom) || '?', dev, 'lecture', maintenant, '', '', maintenant, c ? c.email : '']);
    } else {
      if (nom && nom !== a.nom) A.f.getRange(a.rang, 1).setValue(nom);
      A.f.getRange(a.rang, 7).setValue(maintenant);
      if (c && c.email !== a.compte) A.f.getRange(a.rang, 8).setValue(c.email);
    }
    return { mode: 'lecture', demande: !!(a && /^en attente/.test(a.statut)) };
  } finally { verrou.releaseLock(); }
}
// il demande l'autorisation de modifier : l'admin la verra dans sa cloche
function accesDemander(cie, corps) {
  const dev = normDev(corps.dev), nom = normNom(corps.nom);
  if (!dev) return { ok: false, error: 'maj' };
  if (!nom) return { ok: false, error: 'nom' };
  const verrou = LockService.getScriptLock();
  verrou.waitLock(25000);
  try {
    const A = lireAcces(cie);
    let a = null;
    for (let i = 0; i < A.L.length; i++) if (A.L[i].dev === dev) { a = A.L[i]; break; }
    if (a && /^refus/.test(a.statut)) return { ok: false, error: 'refuse' };
    if (a && /^accept/.test(a.statut)) return { ok: true, demande: false, accepte: true };
    if (A.L.filter(function (x) { return /^en attente/.test(x.statut); }).length >= 30) return { ok: false, error: 'bloque' };
    const maintenant = new Date();
    if (!a) A.f.appendRow([nom, dev, 'en attente', maintenant, '', '', maintenant]);
    else A.f.getRange(a.rang, 1, 1, 4).setValues([[nom, dev, 'en attente', maintenant]]);
    return { ok: true, demande: true };
  } finally { verrou.releaseLock(); }
}
function accesEnAttente(cie) {
  return lireAcces(cie).L.filter(function (a) { return /^en attente/.test(a.statut); }).map(function (a) { return { dev: a.dev, nom: a.nom, t: a.t }; });
}
// qui peut accepter : un admin de l'équipe ; un admin nommé sur un chantier (jusqu'à 2 par chantier) ;
// s'il n'y a aucun admin dans l'équipe, n'importe quel membre
function peutDecider(cie, role, corps, projets) {
  if (role === 'admin') return true;
  try { if (!lireMembres(cie).L.some(function (x) { return x.role === 'admin'; })) return true; } catch (e) { return false; }
  try { return !!corps && estAdmChantier(cie, corps, projets); } catch (e) { return false; }
}
// « Jay Taillon » et « jay » se valent : minuscules, sans accents ; le prénom seul compte aussi
function cleNom(n) { return String(n || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim(); }
function estAdmChantier(cie, corps, projets) {
  if (!projets) projets = (lire(cie.ss).projects || []);
  const adm = {};
  projets.forEach(function (p) { if (p && !p.del) String(p.adm || '').split(',').forEach(function (x) { x = cleNom(x); if (x) adm[x] = 1; }); });
  if (!Object.keys(adm).length) return false;
  const noms = [];
  // le compte connecté (session valide, membre de l'équipe)
  try { const c = compteSessionG(corps.session); if (c && membre(cie, c)) noms.push(c.nom); } catch (e) {}
  // l'appareil déjà accepté : le nom qu'il avait quand l'admin l'a accepté
  const dev = normDev(corps.dev);
  if (dev) { const A = lireAcces(cie); for (let i = 0; i < A.L.length; i++) if (A.L[i].dev === dev && /^accept/.test(A.L[i].statut)) noms.push(A.L[i].nom); }
  return noms.some(function (n) { n = cleNom(n); return n && (adm[n] || adm[n.split(' ')[0]]); });
}
function accesDecider(cie, corps, viaJeton) {
  if (!viaJeton) return { ok: false, error: 'code' };
  const role = roleSession(cie, corps.session);
  if (!peutDecider(cie, role, corps)) return { ok: false, error: 'admin' };
  const dev = normDev(corps.qui), oui = !!corps.oui, par = normNom(corps.nom) || 'admin';
  if (!dev) return { ok: false, error: 'id' };
  const verrou = LockService.getScriptLock();
  verrou.waitLock(25000);
  try {
    const A = lireAcces(cie);
    for (let i = 0; i < A.L.length; i++) if (A.L[i].dev === dev) {
      A.f.getRange(A.L[i].rang, 3, 1, 4).setValues([[oui ? 'accepté' : 'refusé', new Date(A.L[i].t || Date.now()), par, new Date()]]);
      break;
    }
  } finally { verrou.releaseLock(); }
  return { ok: true, acces: accesEnAttente(cie) };
}

// Ce qu'un non-admin ne peut pas faire : marquer un stock manquant comme acheté, ou l'effacer ; changer les cases d'un chantier.
function proteger(actuel, d) {
  const srv = new Map();
  (actuel.notes || []).forEach(function (o) { if (o && o.id) srv.set(String(o.id), o); });
  const notes = (d.notes || []).filter(function (o) {
    // ajouter un logement : admin seulement (les notes du jour et le stock, oui)
    return !(o && o.id && !o.k && !srv.has(String(o.id)));
  }).map(function (o) {
    if (!o || o.k !== 'sk') return o;
    const s = srv.get(String(o.id));
    let c = o;
    const cp = function () { if (c === o) c = JSON.parse(JSON.stringify(o)); return c; };
    const fait = !!(o.done && o.done.t), avant = !!(s && s.done && s.done.t);
    if (fait && !avant) delete cp().done;
    if (!fait && avant) cp().done = s.done;
    // enlever un article de la liste du stock : admin seulement
    if (o.x && !(s && s.x)) delete cp().x;
    if (!o.x && s && s.x) cp().x = s.x;
    return c;
  });
  // les chantiers (nom, info chantier, cases) : seuls les admins les créent, les changent ou les suppriment
  const spj = new Map();
  (actuel.projects || []).forEach(function (p) { if (p && p.id) spj.set(String(p.id), p); });
  const projects = [];
  // supprimer un logement ou un chantier, ou enlever un article du stock : admin seulement
  const lgs = new Set();
  (actuel.notes || []).forEach(function (o) { if (o && o.id && !o.k) lgs.add(String(o.id)); });
  const del = (d.del || []).filter(function (x) {
    if (!x || !x.id) return false;
    const id = String(x.id);
    return !/^sk_/.test(id) && !lgs.has(id) && !spj.has(id);
  });
  return { notes: notes, projects: projects, del: del };
}
