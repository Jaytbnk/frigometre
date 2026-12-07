/**
 * FrigoMètre — mémoire d'équipe (Google Sheets + Apps Script)
 *
 * 1. Change le code d'équipe ci-dessous (garde-le entre vous).
 * 2. Déployer > Nouveau déploiement > Application Web
 *    - Exécuter en tant que : Moi
 *    - Qui a accès : Tout le monde
 * 3. Copie l'URL du déploiement dans FrigoMètre (Notes > Mémoire d'équipe).
 */
const CODE_EQUIPE = 'CHANGE-MOI';

function doGet(e) {
  return sortie(traiter({ code: e && e.parameter ? e.parameter.code : '' }));
}

function doPost(e) {
  let corps = {};
  try { corps = JSON.parse(e.postData.contents); } catch (err) {}
  return sortie(traiter(corps));
}

function sortie(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function traiter(corps) {
  if (!corps || corps.code !== CODE_EQUIPE) return { ok: false, error: 'code' };
  const verrou = LockService.getScriptLock();
  verrou.waitLock(20000);
  try {
    const actuel = lire();
    const fusion = corps.data ? fusionner(actuel, corps.data) : actuel;
    if (corps.data) ecrire(fusion);
    return { ok: true, data: fusion };
  } finally {
    verrou.releaseLock();
  }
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

function feuille(nom, entetes) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let f = ss.getSheetByName(nom);
  if (!f) { f = ss.insertSheet(nom); f.appendRow(entetes); f.setFrozenRows(1); }
  return f;
}

const ENT_LOG = ['Projet', 'Logement', 'Étage', 'Condenseur (emplacement)', 'Condenseur posé', 'Tête posée', 'Lignes faites', 'Flares faits', 'Statut', 'Mis sous pression', 'Pression (psig)', 'Vérifié', 'Pression lue (psig)', 'Résultat', 'Vide (microns)', 'Notes', '_id', '_json'];
const ENT_PJ = ['Nom', '_id', '_json'];
const ENT_DEL = ['_id', '_u'];

function lignes(f) {
  const n = f.getLastRow();
  return n < 2 ? [] : f.getRange(2, 1, n - 1, f.getLastColumn()).getValues();
}

function lire() {
  const parse = function (t) { try { return JSON.parse(t); } catch (e) { return null; } };
  const notes = lignes(feuille('Logements', ENT_LOG)).map(function (r) { return parse(r[r.length - 1]); }).filter(Boolean);
  const projects = lignes(feuille('Projets', ENT_PJ)).map(function (r) { return parse(r[2]); }).filter(Boolean);
  const del = lignes(feuille('Supprimés', ENT_DEL)).map(function (r) { return { id: String(r[0]), u: +r[1] || 0 }; });
  return { notes: notes, projects: projects, del: del };
}

function remplacer(f, entetes, rangees) {
  f.clearContents();
  f.getRange(1, 1, 1, entetes.length).setValues([entetes]);
  if (rangees.length) {
    const r = f.getRange(2, 1, rangees.length, entetes.length);
    r.setNumberFormat('@');
    r.setValues(rangees);
  }
}

function ecrire(d) {
  const nomPj = {};
  d.projects.forEach(function (p) { nomPj[p.id] = p.name; });
  const txt = function (v) { const t = v == null ? '' : String(v); return /^[=+\-@]/.test(t) ? "'" + t : t; };
  const logs = d.notes.map(function (n) {
    const pr = n.pr || {}, c = n.chk || {}, ins = n.ins || {};
    const LOC = { balcon: 'Balcon', toit: 'Toit', ssol: 'Sous-sol', autre: 'Autre' };
    const m = /^\s*(\d{3,4})\s*[a-z]?\s*$/i.exec(n.log || ''), et = m ? Math.floor(+m[1] / 100) : 0;
    const fait = ['cond', 'tete', 'lig', 'fl'].filter(function (k) { return ins[k]; }).length;
    const statut = n.chk ? (c.r === 'bad' ? 'Fuite' : 'Vérifié') : n.pr ? 'Sous pression' : fait === 4 ? 'Prêt au test de pression' : 'Installation ' + fait + '/4';
    return [
      txt(nomPj[n.pj] || ''), txt(n.log), et ? (et === 1 ? '1er' : et + 'e') : '',
      txt((LOC[n.loc] || '') + (n.locd ? ' · ' + n.locd : '')),
      txt(ins.cond), txt(ins.tete), txt(ins.lig), txt(ins.fl), statut, txt(pr.date), txt(pr.p),
      txt(c.date), txt(c.p), c.r === 'ok' ? 'Tient la pression' : c.r === 'bad' ? 'Baisse / fuite' : '',
      txt(c.v), txt(n.n), txt(n.id), JSON.stringify(n)
    ];
  });
  remplacer(feuille('Logements', ENT_LOG), ENT_LOG, logs);
  remplacer(feuille('Projets', ENT_PJ), ENT_PJ, d.projects.map(function (p) { return [txt(p.name), txt(p.id), JSON.stringify(p)]; }));
  remplacer(feuille('Supprimés', ENT_DEL), ENT_DEL, d.del.map(function (x) { return [x.id, x.u]; }));
}
