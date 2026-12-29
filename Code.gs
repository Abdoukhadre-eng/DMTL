/**
 * DMTL – Dahira Moukhlissina Touba Leybar
 * Sass (cotisation annuelle) de chaque membre, versements, kourels, Barkelou,
 * feuille de route (réunions), dépenses et badges.
 * Conçu et développé par Abdoukhadre Boye.
 *
 * Installation (une seule fois, avec votre compte Gmail) :
 *   1. Créer une feuille Google Sheets « DMTL ».
 *   2. Extensions > Apps Script : coller ce fichier dans Code.gs.
 *   3. Exécuter la fonction « installer » (autoriser l'accès). Code du trésorier : 1111
 *      (pour le changer : menu DMTL > Définir ou changer le code).
 *   4. Déployer > Nouveau déploiement > Application Web :
 *      Exécuter en tant que : Moi · Qui a accès : Tout le monde.
 *      Copier le lien qui finit par /exec et l'envoyer pour l'application GitHub.
 */

var CODE_DEPART = '1111';
var DUREE_SESSION_JOURS = 30;
var NB_KOURELS_DEPART = 5;
var MODES = { wave: 'Wave', om: 'Orange Money', cash: 'Cash' };
var O = { M: 'Membres', V: 'Versements', K: 'Kourels', A: 'Kourel-Membres', B: 'Barkelou', D: 'Dépenses', R: 'Réunions', P: 'Photos' };
var ENT = {
  'Membres': ['ID', 'Prénom', 'Nom', 'Téléphone', 'Adresse', 'Sass (FCFA)', 'Ordre', 'Ajouté le'],
  'Versements': ['ID', 'ID membre', 'Membre', 'Montant (FCFA)', 'Mode', 'Date', 'N° reçu', 'Note', 'Saisi le'],
  'Kourels': ['ID', 'Numéro', 'Nom', 'Ajouté le'],
  'Kourel-Membres': ['ID', 'ID kourel', 'ID membre', 'Ajouté le'],
  'Barkelou': ['ID', 'Date', 'Donateur', 'Type', 'Montant (FCFA)', 'Description', 'Saisi le'],
  'Dépenses': ['ID', 'Date', 'Motif', 'Montant (FCFA)', 'Saisi le'],
  'Réunions': ['ID', 'Date', 'Heure', 'Lieu', 'Points', 'Saisi le'],
  'Photos': ['ID membre', 'Photo (image)', 'Mise à jour']
};

// ---------------------------------------------------------------------------
// Page Web et API
// ---------------------------------------------------------------------------
function doGet() {
  return ContentService.createTextOutput('DMTL : lien de données actif. Ouvrez l\'application depuis son lien GitHub.');
}
function doPost(e) {
  var r;
  try {
    var q = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    r = { ok: true, data: appel_(String(q.fn || ''), q.args || []) };
  } catch (err) { r = { ok: false, error: String((err && err.message) || err) }; }
  return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
}
function appel_(fn, a) {
  var t = a[0];
  switch (fn) {
    case 'getData': return donnees_(verifier(t));
    case 'connexion': return connexion(a[0]);
    case 'verifier': return verifier(t);
    case 'deconnexion': return deconnexion(t);
    case 'changerCode': return changerCode(t, a[1], a[2]);
    case 'getPhoto': exiger_(t); return photo_(a[1]);
    case 'ajouterMembre': return ajouterMembre(t, a[1]);
    case 'modifierMembre': return modifierMembre(t, a[1], a[2]);
    case 'retirerMembre': return retirerMembre(t, a[1]);
    case 'mettrePhoto': return mettrePhoto(t, a[1], a[2]);
    case 'verser': return verser(t, a[1], a[2], a[3], a[4], a[5]);
    case 'annulerVersement': return supprimer_(t, O.V, a[1]);
    case 'ajouterKourel': return ajouterKourel(t, a[1]);
    case 'renommerKourel': return renommerKourel(t, a[1], a[2]);
    case 'retirerKourel': return retirerKourel(t, a[1]);
    case 'ajouterAuKourel': return ajouterAuKourel(t, a[1], a[2]);
    case 'retirerDuKourel': return retirerDuKourel(t, a[1], a[2]);
    case 'ajouterBarkelou': return ajouterBarkelou(t, a[1]);
    case 'supprimerBarkelou': return supprimer_(t, O.B, a[1]);
    case 'ajouterDepense': return ajouterDepense(t, a[1], a[2]);
    case 'supprimerDepense': return supprimer_(t, O.D, a[1]);
    case 'ajouterReunion': return ajouterReunion(t, a[1]);
    case 'supprimerReunion': return supprimer_(t, O.R, a[1]);
    case 'ping': return 'ok';
  }
  throw new Error('Action inconnue.');
}
function onOpen() {
  SpreadsheetApp.getUi().createMenu('DMTL')
    .addItem('Installer / réparer les onglets', 'installer')
    .addItem('Définir ou changer le code', 'definirCode')
    .addToUi();
}

// ---------------------------------------------------------------------------
// Installation
// ---------------------------------------------------------------------------
function installer() {
  var ss = SpreadsheetApp.getActive();
  Object.keys(ENT).forEach(function (nom) {
    var sh = ss.getSheetByName(nom) || ss.insertSheet(nom);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, ENT[nom].length).setValues([ENT[nom]])
        .setFontWeight('bold').setBackground('#1565c0').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
    sh.getRange(1, 1, sh.getMaxRows(), ENT[nom].length).setNumberFormat('@');
  });
  var f1 = ss.getSheetByName('Feuille 1') || ss.getSheetByName('Sheet1');
  if (f1 && f1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(f1);
  if (lignes_(O.K).length === 0) {
    var rows = [];
    for (var i = 1; i <= NB_KOURELS_DEPART; i++) rows.push(['K-' + pad_(i), String(i), 'Kourel ' + i, maintenant_()]);
    feuille_(O.K).getRange(2, 1, rows.length, 4).setValues(rows);
  }
  codeDepart_();
  try {
    SpreadsheetApp.getUi().alert('DMTL', 'Onglets prêts, avec les kourels 1 à 5. Code du trésorier : 1111.\n\nÉtape suivante : Déployer > Nouveau déploiement > Application Web (Exécuter en tant que : Moi · Accès : Tout le monde).', SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) { }
}
function codeDepart_() {
  var p = PropertiesService.getScriptProperties();
  if (p.getProperty('CODE_SEL') && p.getProperty('CODE_HASH')) return;
  var sel = Utilities.getUuid();
  p.setProperties({ CODE_SEL: sel, CODE_HASH: empreinte_(sel, CODE_DEPART) });
}
function definirCode() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Code du trésorier', 'Choisissez un code de 4 chiffres.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var c = String(r.getResponseText()).replace(/\D/g, '');
  if (c.length !== 4) { ui.alert('Le code doit avoir exactement 4 chiffres. Rien n\'a été changé.'); return; }
  var sel = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperties({ CODE_SEL: sel, CODE_HASH: empreinte_(sel, c) });
  fermerSessions_(true);
  ui.alert('Code enregistré. Gardez-le pour vous.');
}

// ---------------------------------------------------------------------------
// Outils
// ---------------------------------------------------------------------------
function tz_() { return Session.getScriptTimeZone() || 'Africa/Dakar'; }
function maintenant_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm'); }
function aujourdhui_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'); }
function pad_(n) { return ('0' + n).slice(-2); }
function txt_(v, n) { return String(v == null ? '' : v).trim().replace(/\s+/g, ' ').substring(0, n || 120); }
function texte_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : String(v).trim();
}
function montant_(v) { var n = Math.round(Number(v)); return n > 0 && n <= 100000000 ? n : 0; }
function date_(v) { v = String(v || ''); return /^\d{4}-\d{2}-\d{2}$/.test(v) && v <= aujourdhui_() ? v : aujourdhui_(); }
function empreinte_(sel, code) {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, sel + ':' + code, Utilities.Charset.UTF_8);
  return b.map(function (x) { return ('0' + (x & 0xff).toString(16)).slice(-2); }).join('');
}
function feuille_(nom) {
  var sh = SpreadsheetApp.getActive().getSheetByName(nom);
  if (!sh) { installer(); sh = SpreadsheetApp.getActive().getSheetByName(nom); }
  return sh;
}
function lignes_(nom) {
  var sh = SpreadsheetApp.getActive().getSheetByName(nom);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, ENT[nom].length).getValues()
    .map(function (r, i) { r.ligne = i + 2; return r; })
    .filter(function (r) { return String(r[0]).trim() !== ''; });
}
function nouvelId_(nom, pre) {
  var max = 0, re = new RegExp('^' + pre + '-(\\d+)$');
  lignes_(nom).forEach(function (r) { var x = String(r[0]).match(re); if (x) max = Math.max(max, +x[1]); });
  return pre + '-' + pad_(max + 1);
}
function effacerLignes_(nom, test) {
  var sh = feuille_(nom);
  lignes_(nom).filter(test).reverse().forEach(function (r) { sh.deleteRow(r.ligne); });
}

// ---------------------------------------------------------------------------
// Lecture (tout le monde). Téléphones et adresses : seulement pour le trésorier.
// ---------------------------------------------------------------------------
function donnees_(complet) {
  var photos = {};
  lignes_(O.P).forEach(function (r) { if (String(r[1]).length > 20) photos[texte_(r[0])] = 1; });
  return {
    membres: lignes_(O.M).map(function (r) {
      var id = texte_(r[0]);
      return { id: id, prenom: texte_(r[1]), nom: texte_(r[2]), tel: complet ? texte_(r[3]) : '', adresse: complet ? texte_(r[4]) : '',
        sass: montant_(r[5]), ordre: Number(r[6]) || r.ligne, photo: !!photos[id] };
    }).sort(function (a, b) { return a.ordre - b.ordre; }),
    vers: lignes_(O.V).map(function (r) {
      return { id: texte_(r[0]), membre: texte_(r[1]), montant: montant_(r[3]), mode: texte_(r[4]), date: texte_(r[5]), recu: texte_(r[6]), note: texte_(r[7]) };
    }),
    kourels: lignes_(O.K).map(function (r) { return { id: texte_(r[0]), num: Number(r[1]) || 0, nom: texte_(r[2]) }; })
      .sort(function (a, b) { return a.num - b.num; }),
    liens: lignes_(O.A).map(function (r) { return { id: texte_(r[0]), kourel: texte_(r[1]), membre: texte_(r[2]) }; }),
    bark: lignes_(O.B).map(function (r) {
      return { id: texte_(r[0]), date: texte_(r[1]), donateur: texte_(r[2]), type: texte_(r[3]), montant: montant_(r[4]), desc: texte_(r[5]) };
    }),
    dep: lignes_(O.D).map(function (r) { return { id: texte_(r[0]), date: texte_(r[1]), motif: texte_(r[2]), montant: montant_(r[3]) }; }),
    reu: lignes_(O.R).map(function (r) { return { id: texte_(r[0]), date: texte_(r[1]), heure: texte_(r[2]), lieu: texte_(r[3]), points: texte_(r[4]) }; }),
    maj: maintenant_()
  };
}
function photo_(id) {
  var r = lignes_(O.P).filter(function (x) { return texte_(x[0]) === id; })[0];
  return r ? String(r[1]) : '';
}

// ---------------------------------------------------------------------------
// Connexion du trésorier
// ---------------------------------------------------------------------------
function connexion(code) {
  var cache = CacheService.getScriptCache(), n = Number(cache.get('ECHECS') || 0);
  if (n >= 8) throw new Error('BLOQUE');
  codeDepart_();
  var p = PropertiesService.getScriptProperties();
  if (empreinte_(p.getProperty('CODE_SEL'), String(code || '').replace(/\D/g, '')) !== p.getProperty('CODE_HASH')) {
    cache.put('ECHECS', String(n + 1), 600); Utilities.sleep(800); throw new Error('CODE');
  }
  cache.remove('ECHECS');
  var jeton = Utilities.getUuid().replace(/-/g, '');
  fermerSessions_(false);
  p.setProperty('S_' + jeton, String(Date.now() + DUREE_SESSION_JOURS * 86400000));
  return jeton;
}
function verifier(jeton) {
  if (!jeton || !/^[0-9a-f]{32}$/.test(String(jeton))) return false;
  var v = PropertiesService.getScriptProperties().getProperty('S_' + jeton);
  return !!v && Number(v) > Date.now();
}
function deconnexion(jeton) {
  if (jeton && /^[0-9a-f]{32}$/.test(String(jeton))) PropertiesService.getScriptProperties().deleteProperty('S_' + jeton);
  return true;
}
function fermerSessions_(tout) {
  var p = PropertiesService.getScriptProperties(), all = p.getProperties(), now = Date.now();
  Object.keys(all).forEach(function (k) { if (k.indexOf('S_') === 0 && (tout || Number(all[k]) < now)) p.deleteProperty(k); });
}
// Le trésorier change lui-même son code (4 chiffres) depuis l'application
function changerCode(jeton, ancien, nouveau) {
  exiger_(jeton);
  var p = PropertiesService.getScriptProperties();
  if (empreinte_(p.getProperty('CODE_SEL'), String(ancien || '').replace(/\D/g, '')) !== p.getProperty('CODE_HASH')) { Utilities.sleep(800); throw new Error('ANCIEN'); }
  nouveau = String(nouveau || '');
  if (!/^\d{4}$/.test(nouveau)) throw new Error('Le nouveau code doit avoir exactement 4 chiffres.');
  var sel = Utilities.getUuid();
  p.setProperties({ CODE_SEL: sel, CODE_HASH: empreinte_(sel, nouveau) });
  fermerSessions_(true); // les autres téléphones devront se reconnecter avec le nouveau code
  var nj = Utilities.getUuid().replace(/-/g, '');
  p.setProperty('S_' + nj, String(Date.now() + DUREE_SESSION_JOURS * 86400000));
  return nj;
}
function exiger_(jeton) { if (!verifier(jeton)) throw new Error('SESSION'); }
function ecrire_(jeton, fn) {
  exiger_(jeton);
  var l = LockService.getScriptLock();
  if (!l.tryLock(15000)) throw new Error('Une autre saisie est en cours, réessayez.');
  try { fn(); SpreadsheetApp.flush(); } finally { l.releaseLock(); }
  return donnees_(true);
}
function supprimer_(jeton, nom, id) {
  return ecrire_(jeton, function () { effacerLignes_(nom, function (r) { return texte_(r[0]) === String(id); }); });
}

// ---------------------------------------------------------------------------
// Membres
// ---------------------------------------------------------------------------
function ajouterMembre(jeton, m) {
  m = m || {};
  var prenom = txt_(m.prenom, 40), nom = txt_(m.nom, 40);
  if (!prenom && !nom) throw new Error('Indiquez le prénom et le nom.');
  return ecrire_(jeton, function () {
    var l = lignes_(O.M), plein = (prenom + ' ' + nom).toLowerCase();
    if (l.some(function (r) { return (texte_(r[1]) + ' ' + texte_(r[2])).toLowerCase() === plein; })) throw new Error(prenom + ' ' + nom + ' est déjà dans la liste.');
    var ordre = 0; l.forEach(function (r) { ordre = Math.max(ordre, Number(r[6]) || 0); });
    var id = nouvelId_(O.M, 'M');
    feuille_(O.M).appendRow([id, prenom, nom, txt_(m.tel, 20), txt_(m.adresse, 80), String(montant_(m.sass)), String(ordre + 1), maintenant_()]);
    (m.kourels || []).forEach(function (k) { lier_(k, id); });
  });
}
function modifierMembre(jeton, id, m) {
  m = m || {};
  return ecrire_(jeton, function () {
    var sh = feuille_(O.M);
    lignes_(O.M).filter(function (r) { return texte_(r[0]) === id; }).forEach(function (r) {
      if ('prenom' in m) sh.getRange(r.ligne, 2).setValue(txt_(m.prenom, 40));
      if ('nom' in m) sh.getRange(r.ligne, 3).setValue(txt_(m.nom, 40));
      if ('tel' in m) sh.getRange(r.ligne, 4).setValue(txt_(m.tel, 20));
      if ('adresse' in m) sh.getRange(r.ligne, 5).setValue(txt_(m.adresse, 80));
      if ('sass' in m) sh.getRange(r.ligne, 6).setValue(String(montant_(m.sass)));
    });
  });
}
// Retirer un membre retire aussi tout ce qui lui appartient
function retirerMembre(jeton, id) {
  return ecrire_(jeton, function () {
    effacerLignes_(O.V, function (r) { return texte_(r[1]) === id; });
    effacerLignes_(O.A, function (r) { return texte_(r[2]) === id; });
    effacerLignes_(O.P, function (r) { return texte_(r[0]) === id; });
    effacerLignes_(O.M, function (r) { return texte_(r[0]) === id; });
  });
}
function mettrePhoto(jeton, id, data) {
  data = String(data || '');
  if (data && !/^data:image\/(jpeg|png|webp);base64,/.test(data)) throw new Error('Photo invalide.');
  if (data.length > 45000) throw new Error('Photo trop grande.');
  return ecrire_(jeton, function () {
    effacerLignes_(O.P, function (r) { return texte_(r[0]) === id; });
    if (data) feuille_(O.P).appendRow([id, data, maintenant_()]);
  });
}

// ---------------------------------------------------------------------------
// Versements du sass (autant de versements que l'on veut)
// ---------------------------------------------------------------------------
function verser(jeton, idMembre, montant, mode, date, note) {
  var mt = montant_(montant);
  if (!mt) throw new Error('Indiquez le montant versé.');
  if (!MODES[mode]) throw new Error('Choisissez Wave, Orange Money ou Cash.');
  return ecrire_(jeton, function () {
    var m = lignes_(O.M).filter(function (r) { return texte_(r[0]) === idMembre; })[0];
    if (!m) throw new Error('Membre introuvable.');
    var id = nouvelId_(O.V, 'V'), d = date_(date);
    var recu = 'DMTL-' + d.substring(0, 4) + '-' + id.split('-')[1];
    feuille_(O.V).appendRow([id, idMembre, texte_(m[1]) + ' ' + texte_(m[2]), String(mt), MODES[mode], d, recu, txt_(note, 100), maintenant_()]);
  });
}

// ---------------------------------------------------------------------------
// Kourels (un membre peut être dans plusieurs kourels)
// ---------------------------------------------------------------------------
function ajouterKourel(jeton, nom) {
  return ecrire_(jeton, function () {
    var max = 0; lignes_(O.K).forEach(function (r) { max = Math.max(max, Number(r[1]) || 0); });
    feuille_(O.K).appendRow([nouvelId_(O.K, 'K'), String(max + 1), txt_(nom, 40) || 'Kourel ' + (max + 1), maintenant_()]);
  });
}
function renommerKourel(jeton, id, nom) {
  return ecrire_(jeton, function () {
    var sh = feuille_(O.K);
    lignes_(O.K).filter(function (r) { return texte_(r[0]) === id; }).forEach(function (r) { sh.getRange(r.ligne, 3).setValue(txt_(nom, 40)); });
  });
}
function retirerKourel(jeton, id) {
  return ecrire_(jeton, function () {
    effacerLignes_(O.A, function (r) { return texte_(r[1]) === id; });
    effacerLignes_(O.K, function (r) { return texte_(r[0]) === id; });
  });
}
function lier_(idK, idM) {
  if (!lignes_(O.K).some(function (r) { return texte_(r[0]) === idK; })) return;
  if (lignes_(O.A).some(function (r) { return texte_(r[1]) === idK && texte_(r[2]) === idM; })) return;
  feuille_(O.A).appendRow([nouvelId_(O.A, 'L'), idK, idM, maintenant_()]);
}
function ajouterAuKourel(jeton, idK, idsMembres) {
  return ecrire_(jeton, function () { [].concat(idsMembres || []).forEach(function (m) { lier_(idK, String(m)); }); });
}
function retirerDuKourel(jeton, idK, idM) {
  return ecrire_(jeton, function () { effacerLignes_(O.A, function (r) { return texte_(r[1]) === idK && texte_(r[2]) === idM; }); });
}

// ---------------------------------------------------------------------------
// Barkelou, dépenses, réunions
// ---------------------------------------------------------------------------
function ajouterBarkelou(jeton, b) {
  b = b || {};
  var type = b.type === 'materiel' ? 'Matériel' : 'Argent', mt = montant_(b.montant);
  if (type === 'Argent' && !mt) throw new Error('Indiquez le montant.');
  if (type === 'Matériel' && !txt_(b.desc)) throw new Error('Décrivez le matériel donné.');
  return ecrire_(jeton, function () {
    feuille_(O.B).appendRow([nouvelId_(O.B, 'B'), date_(b.date), txt_(b.donateur, 60) || 'Anonyme', type, mt ? String(mt) : '', txt_(b.desc, 120), maintenant_()]);
  });
}
function ajouterDepense(jeton, motif, montant) {
  motif = txt_(motif, 80); var mt = montant_(montant);
  if (!motif || !mt) throw new Error('Indiquez le motif et le montant.');
  return ecrire_(jeton, function () { feuille_(O.D).appendRow([nouvelId_(O.D, 'D'), aujourdhui_(), motif, String(mt), maintenant_()]); });
}
function ajouterReunion(jeton, r) {
  r = r || {};
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(r.date || ''))) throw new Error('Indiquez la date.');
  if (!txt_(r.lieu)) throw new Error('Indiquez le lieu.');
  return ecrire_(jeton, function () {
    feuille_(O.R).appendRow([nouvelId_(O.R, 'R'), r.date, txt_(r.heure, 5), txt_(r.lieu, 80), String(r.points || '').substring(0, 600), maintenant_()]);
  });
}
