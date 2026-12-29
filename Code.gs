/**
 * Week-end : serveur Google Apps Script de l'appli.
 * À coller dans le Google Sheet moteur : Extensions > Apps Script, puis Déployer > Application web.
 * Aucun mot de passe ni contenu du week-end dans ce fichier.
 */
const TABLES = {
  Repas: { cols: ['id', 'jour', 'moment', 'titre', 'temps', 'detail', 'regime', 'dessin'], modif: ['jour', 'moment', 'titre', 'temps', 'detail', 'regime'], ajout: true, retrait: true },
  Activites: { cols: ['id', 'jour', 'moment', 'texte', 'auteur'], modif: ['texte'], ajout: true, retrait: true },
  Articles: { cols: ['id', 'liste', 'rayon', 'nom', 'quantite', 'pour', 'qui', 'fait', 'auteur', 'repas'], modif: ['qui', 'fait', 'nom', 'quantite', 'repas'], ajout: true, retrait: true },
  Idees: { cols: ['id', 'texte', 'auteur', 'date', 'fait'], modif: ['texte', 'fait'], ajout: true, retrait: true }
};
const MAX_ESSAIS = 10, BLOCAGE_S = 900, DUREE_SESSION_MS = 90 * 864e5, MAX_LIGNES = 500;

// ---------- Menu du Sheet ----------
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Week-end')
    .addItem('Choisir le mot de passe', 'choisirMotDePasse')
    .addItem('Déconnecter tous les appareils', 'deconnecterTous').addToUi();
}
function choisirMotDePasse() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Mot de passe de l’appli', '10 caractères minimum. Tous les appareils devront se reconnecter.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const m = r.getResponseText().trim();
  if (m.length < 10) { ui.alert('Trop court : 10 caractères minimum.'); return; }
  const p = PropertiesService.getScriptProperties(), sel = Utilities.getUuid() + Utilities.getUuid();
  effacerSessions_();
  p.setProperties({ sel: sel, empreinte: empreinte_(m, sel) });
  CacheService.getScriptCache().remove('essais');
  ui.alert('Mot de passe enregistré.');
}
function deconnecterTous() { effacerSessions_(); SpreadsheetApp.getUi().alert('Tous les appareils sont déconnectés.'); }

// ---------- Entrées web ----------
function doGet() { return json_({ ok: true, app: 'week-end', api: 2 }); }
function doPost(e) {
  try {
    const q = JSON.parse(e.postData.contents);
    if (q.action === 'connexion') return json_({ ok: true, data: connexion_(q) });
    const nom = session_(q.session);
    if (q.action === 'lire') return json_({ ok: true, data: lire_(q.version) });
    if (q.action === 'ecrire') return json_({ ok: true, data: ecrire_(q.ops, nom) });
    if (q.action === 'deconnexion') { PropertiesService.getScriptProperties().deleteProperty(cle_(q.session)); return json_({ ok: true }); }
    throw new Error('Action inconnue');
  } catch (err) { return json_({ ok: false, erreur: String(err && err.message || err) }); }
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// ---------- Mot de passe et sessions ----------
function hex_(b) { return b.map(function (x) { return ('0' + (x & 255).toString(16)).slice(-2); }).join(''); }
function sha_(s) { return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)); }
function empreinte_(m, sel) { let h = sel + m; for (let i = 0; i < 1000; i++) h = sha_(h + sel); return h; }
function cle_(s) { return 's_' + sha_(String(s)); }
function connexion_(q) {
  const verrou = LockService.getScriptLock(); verrou.waitLock(15000);
  try {
    const cache = CacheService.getScriptCache(), n = Number(cache.get('essais') || 0);
    if (n >= MAX_ESSAIS) throw new Error('Trop d’essais. Réessaie dans 15 minutes.');
    const p = PropertiesService.getScriptProperties(), sel = p.getProperty('sel');
    if (!sel) throw new Error('Le mot de passe n’a pas encore été choisi dans le Google Sheet.');
    const nom = String(q.nom || '').trim().slice(0, 30);
    if (!nom) throw new Error('Indique ton prénom.');
    if (empreinte_(String(q.motDePasse || '').trim().slice(0, 200), sel) !== p.getProperty('empreinte')) {
      cache.put('essais', String(n + 1), BLOCAGE_S);
      throw new Error('Mot de passe incorrect.');
    }
    const s = Utilities.getUuid() + Utilities.getUuid(), tout = p.getProperties();
    Object.keys(tout).forEach(function (k) { if (k.indexOf('s_') === 0 && Date.now() - JSON.parse(tout[k]).t > DUREE_SESSION_MS) p.deleteProperty(k); });
    p.setProperty(cle_(s), JSON.stringify({ n: nom, t: Date.now() }));
    return { session: s, nom: nom };
  } finally { verrou.releaseLock(); }
}
function session_(s) {
  const v = s && PropertiesService.getScriptProperties().getProperty(cle_(s)), o = v && JSON.parse(v);
  if (!o || Date.now() - o.t > DUREE_SESSION_MS) throw new Error('SESSION');
  return o.n;
}
function effacerSessions_() {
  const p = PropertiesService.getScriptProperties();
  p.getKeys().forEach(function (k) { if (k.indexOf('s_') === 0) p.deleteProperty(k); });
}

// ---------- Lecture ----------
function feuille_(n) { const f = SpreadsheetApp.getActive().getSheetByName(n); if (!f) throw new Error('Onglet manquant : ' + n); return f; }
function table_(n) {
  const v = feuille_(n).getDataRange().getDisplayValues(), tete = v.shift().map(function (x) { return x.trim(); });
  return { tete: tete, lignes: v };
}
function contenu_() {
  const d = { api: 2, Config: {} };
  table_('Config').lignes.forEach(function (l) { if (l[0]) d.Config[l[0].trim()] = l[1]; });
  Object.keys(TABLES).forEach(function (n) {
    const t = table_(n);
    d[n] = t.lignes.map(function (l, i) {
      const o = {}; TABLES[n].cols.forEach(function (c) { const k = t.tete.indexOf(c); o[c] = k < 0 ? '' : l[k].replace(/^'/, ''); });
      o._l = i; return o;
    }).filter(function (o) { return o.titre || o.texte || o.nom; });
  });
  return d;
}
function idsManquants_(d) { return Object.keys(TABLES).some(function (n) { return d[n].some(function (o) { return !o.id; }); }); }
function lire_(version) {
  let d = contenu_();
  if (idsManquants_(d)) {
    const verrou = LockService.getScriptLock(); verrou.waitLock(15000);
    try {
      d = contenu_();
      Object.keys(TABLES).forEach(function (n) { d[n].forEach(function (o) { if (!o.id) { o.id = nouvelId_(); feuille_(n).getRange(o._l + 2, table_(n).tete.indexOf('id') + 1).setValue(o.id); } }); });
      SpreadsheetApp.flush();
    } finally { verrou.releaseLock(); }
  }
  Object.keys(TABLES).forEach(function (n) { d[n].forEach(function (o) { delete o._l; }); });
  const v = sha_(JSON.stringify(d)).slice(0, 16);
  return v === version ? { version: v, pareil: true } : { version: v, contenu: d };
}
function nouvelId_() { return 'x' + Utilities.getUuid().replace(/-/g, '').slice(0, 14); }

// ---------- Écriture ----------
// L'apostrophe garde le texte tel quel : une saisie ne peut pas devenir une formule, une date ou un nombre.
function texte_(v) { v = String(v == null ? '' : v).slice(0, 1500); return v ? "'" + v : ''; }
function verifierPlace_(c) {
  if (c.jour != null && !/^(|[1-9]|1[0-4])$/.test(String(c.jour))) throw new Error('Demande invalide');
  if (c.moment != null && !/^(|(Matin|Midi|Après-midi|Soir).*)$/.test(String(c.moment))) throw new Error('Demande invalide');
}
function ecrire_(ops, nom) {
  if (!Array.isArray(ops) || !ops.length || ops.length > 60) throw new Error('Demande invalide');
  const verrou = LockService.getScriptLock(); verrou.waitLock(20000);
  try {
    ops.forEach(function (op) {
      const regle = Object.prototype.hasOwnProperty.call(TABLES, op.table) ? TABLES[op.table] : null;
      if (!regle || !/^[\w-]{1,40}$/.test(op.id || '')) throw new Error('Demande invalide');
      if (op.table === 'Repas') verifierPlace_(op.champs || {});
      const f = feuille_(op.table), t = table_(op.table), ci = t.tete.indexOf('id');
      const i = t.lignes.findIndex(function (l) { return l[ci] === op.id; });
      if (op.type === 'modifier') {
        if (i < 0) return; // ligne retirée entre-temps
        Object.keys(op.champs || {}).forEach(function (c) {
          if (regle.modif.indexOf(c) < 0) return;
          const k = t.tete.indexOf(c); if (k >= 0) f.getRange(i + 2, k + 1).setValue(texte_(op.champs[c]));
        });
      } else if (op.type === 'ajouter' && regle.ajout) {
        if (i >= 0) return; // déjà reçu
        if (t.lignes.length >= MAX_LIGNES) throw new Error('Liste pleine');
        const o = Object.assign({}, op.champs, { id: op.id, auteur: nom });
        if (op.table === 'Idees') { o.date = Utilities.formatDate(new Date(), 'Europe/Paris', 'dd/MM HH:mm'); o.fait = ''; }
        f.appendRow(t.tete.map(function (c) { return regle.cols.indexOf(c) < 0 ? '' : texte_(o[c]); }));
      } else if (op.type === 'retirer' && regle.retrait) {
        if (i >= 0) f.deleteRow(i + 2);
      } else throw new Error('Demande invalide');
      SpreadsheetApp.flush();
    });
  } finally { verrou.releaseLock(); }
  return lire_('');
}
