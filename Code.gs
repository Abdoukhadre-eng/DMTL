/**
 * DMTL – Dahira Moukhlissina Touba Leybar
 * Petit script qui garde les données du Dahira dans un dossier de votre Google Drive (pas de Sheet).
 * Le trésorier se connecte avec son code (4 chiffres). Les autres sont en consultation.
 * Conçu et développé par Abdoukhadre Boye
 *
 * INSTALLATION (une seule fois) :
 *  1. Collez tout ce fichier dans un nouveau projet sur script.google.com (remplacez le contenu de Code.gs).
 *  2. Enregistrez (icône disquette).
 *  3. Déployer > Nouveau déploiement > type « Application Web »
 *       Exécuter en tant que : Moi   —   Qui a accès : Tout le monde
 *  4. Autorisez, puis copiez le lien qui finit par /exec et envoyez-le.
 */
const CODE_DEPART = '1111';
const NOM_DOSSIER = 'DMTL – données (ne pas supprimer)';
const ANCIENNES_DONNEES = 'https://abdoukhadre-eng.github.io/DMTL/data.json';
const ZONE = 'Africa/Dakar';

// ---------- porte d'entrée ----------
function doGet() { return sortie({ ok: true, data: 'DMTL en marche' }); }
function doPost(e) {
  let r;
  try {
    const q = JSON.parse(e.postData.contents);
    const f = API[q.fn];
    if (!f) throw new Error('Action inconnue.');
    r = { ok: true, data: f.apply(null, q.args || []) };
  } catch (err) { r = { ok: false, error: String(err && err.message || err) }; }
  return sortie(r);
}
function sortie(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// ---------- rangement dans Drive ----------
const P = PropertiesService.getScriptProperties();
function dossier() {
  const id = P.getProperty('DOSSIER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (_) {} }
  const f = DriveApp.createFolder(NOM_DOSSIER); P.setProperty('DOSSIER', f.getId()); return f;
}
function fichier(nom, creer) {
  const d = dossier(), it = d.getFilesByName(nom);
  if (it.hasNext()) return it.next();
  return creer ? d.createFile(nom, '', 'text/plain') : null;
}
function lireTexte(nom) { const f = fichier(nom, false); return f ? f.getBlob().getDataAsString('UTF-8') : ''; }
function ecrireTexte(nom, t) { fichier(nom, true).setContent(t); }
function effacerPhoto(id) { const f = fichier('photo-' + id + '.txt', false); if (f) f.setTrashed(true); }
function lireJ(nom) { const t = lireTexte(nom); return t ? JSON.parse(t) : null; }
function ecrireJ(nom, o) { ecrireTexte(nom, JSON.stringify(o)); }

const vide = () => ({ membres: [], vers: [], kourels: [1, 2, 3, 4, 5].map(i => ({ id: 'K-0' + i, num: i, nom: 'Kourel ' + i })), liens: [], bark: [], dep: [], reu: [] });
function publiques() {
  let d = lireJ('donnees.json');
  if (!d) { // première fois : on reprend ce qui était déjà enregistré sur GitHub
    d = vide();
    try { const r = UrlFetchApp.fetch(ANCIENNES_DONNEES + '?t=' + Date.now(), { muteHttpExceptions: true });
      if (r.getResponseCode() === 200) { const a = JSON.parse(r.getContentText()); delete a.code; d = Object.assign(vide(), a); } } catch (_) {}
    d.membres.forEach(m => m.photo = false);
    ecrireJ('donnees.json', d);
  }
  if (!d.groupes) { // commissions et Sokhna yi
    ['Transport', 'Cuisine', 'Collation', 'Accueil', 'Finance'].forEach((n, i) => d.kourels.push({ id: nouvelId(d.kourels, 'K'), num: i + 1, nom: n, cat: 'commission' }));
    d.kourels.push({ id: nouvelId(d.kourels, 'K'), num: 1, nom: 'Sokhna yi', cat: 'sokhna' });
    d.groupes = 1; ecrireJ('donnees.json', d);
  }
  return d;
}
function privees() { const v = lireJ('prive.json') || {}; v.membres = v.membres || {}; return v; }
function fusion(p, v, ok) { p.membres = p.membres.map(m => Object.assign({}, m, ok ? (v.membres[m.id] || {}) : { tel: '', adresse: '' })); return p; }

// ---------- code du trésorier et sessions ----------
function hex(b) { return b.map(x => ((x + 256) % 256).toString(16).padStart(2, '0')).join(''); }
function empreinte(sel, c) { return hex(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, sel + ':' + c, Utilities.Charset.UTF_8)); }
function codeOk(c) {
  const k = P.getProperty('CODE');
  if (!k) return String(c) === CODE_DEPART;
  const o = JSON.parse(k); return empreinte(o.sel, String(c)) === o.hash;
}
function sessionOk(t) {
  if (!t || !/^[a-f0-9-]{20,}$/.test(String(t))) return false;
  const v = P.getProperty('S_' + t); return !!v && Number(v) > Date.now();
}
function exiger(t) { if (!sessionOk(t)) throw new Error('SESSION'); }
function nettoyerSessions() { const all = P.getProperties(); Object.keys(all).forEach(k => { if (k.indexOf('S_') === 0 && Number(all[k]) < Date.now()) P.deleteProperty(k); }); }

// ---------- outils (les mêmes que dans l'application) ----------
const today = () => Utilities.formatDate(new Date(), ZONE, 'yyyy-MM-dd');
const pad2=n=>String(n).padStart(2,'0');
function nouvelId(L,pre){let m=0;L.forEach(x=>{const r=String(x.id).match(new RegExp('^'+pre+'-(\\d+)$'));if(r)m=Math.max(m,+r[1])});return pre+'-'+pad2(m+1)}
const mt=v=>{const n=Math.round(Number(v));return n>0&&n<=1e8?n:0};
const tx=(v,n)=>String(v==null?'':v).trim().replace(/\s+/g,' ').slice(0,n||120);
const dt=v=>/^\d{4}-\d{2}-\d{2}$/.test(String(v||''))&&v<=today()?v:today();
const lier=(p,k,m)=>{if(p.kourels.some(x=>x.id===k)&&!p.liens.some(l=>l.kourel===k&&l.membre===m))p.liens.push({id:nouvelId(p.liens,'L'),kourel:k,membre:m})};
const MODEL={wave:'Wave',om:'Orange Money',cash:'Cash'};
const anneeDe=p=>p.annee||String((p.vers.map(x=>x.date).sort()[0]||today()).slice(0,4));
const somme=(L,f)=>L.reduce((t,x)=>t+(f?f(x):x.montant||0),0);
const OPS={
  nouvelleAnnee:(nom,garder)=>['Nouvelle année',(p)=>{const ancien=anneeDe(p),n=tx(nom,20);
    if(!n)throw new Error('Indiquez le nom de la nouvelle année.');if(n===ancien)throw new Error('Choisissez un autre nom que '+ancien+'.');
    const vm=id=>somme(p.vers.filter(x=>x.membre===id)),sv=somme(p.vers),b=somme(p.bark),bc=somme(p.bark.filter(x=>x.type!=='Matériel')),d=somme(p.dep),rep=p.report||0,caisse=rep+sv+bc-d;
    ecrireJ('archive-'+ancien.replace(/[^\w-]/g,'_')+'-'+Date.now()+'.json',{annee:ancien,membres:p.membres,vers:p.vers,bark:p.bark,dep:p.dep,report:rep});
    p.archives=(p.archives||[]).concat([{annee:ancien,fin:today(),sass:somme(p.membres,m=>m.sass||0),verse:sv,bark:b,dep:d,report:rep,caisse,
      membres:p.membres.map(m=>({nom:(m.prenom+' '+m.nom).trim(),sass:m.sass||0,verse:vm(m.id)}))}]);
    p.vers=[];p.bark=[];p.dep=[];p.report=caisse;p.annee=n;if(!garder)p.membres.forEach(m=>m.sass=0)}],
  definirObjectif:(montant)=>['Objectif du Magal',(p)=>{p.objectif=Math.max(0,Math.round(Number(montant))||0)}],
  ajouterMembre:(m)=>['Ajout de '+tx(m.prenom+' '+m.nom,60),(p,v)=>{const pre=tx(m.prenom,40),nom=tx(m.nom,40),plein=(pre+' '+nom).toLowerCase();
    if(p.membres.some(x=>(x.prenom+' '+x.nom).toLowerCase()===plein))throw new Error(pre+' '+nom+' est déjà dans la liste.');
    const id=nouvelId(p.membres,'M');p.membres.push({id,prenom:pre,nom,sass:mt(m.sass),ordre:Math.max(0,...p.membres.map(x=>x.ordre||0))+1,photo:false});
    v.membres[id]={tel:tx(m.tel,20),adresse:tx(m.adresse,80)};(m.kourels||[]).forEach(k=>lier(p,k,id))}],
  modifierMembre:(id,m)=>['Modification de '+id,(p,v)=>{const x=p.membres.find(y=>y.id===id);if(!x)throw new Error('Membre introuvable.');
    if('prenom' in m)x.prenom=tx(m.prenom,40);if('nom' in m)x.nom=tx(m.nom,40);if('sass' in m)x.sass=mt(m.sass);
    v.membres[id]=v.membres[id]||{};if('tel' in m)v.membres[id].tel=tx(m.tel,20);if('adresse' in m)v.membres[id].adresse=tx(m.adresse,80)}],
  retirerMembre:(id)=>['Retrait de '+id,(p,v)=>{p.vers=p.vers.filter(x=>x.membre!==id);p.liens=p.liens.filter(x=>x.membre!==id);p.membres=p.membres.filter(x=>x.id!==id);delete v.membres[id];effacerPhoto(id)}],
  verser:(id,montant,mode,date,note)=>['Versement de sass',(p)=>{const m=p.membres.find(x=>x.id===id);if(!m)throw new Error('Membre introuvable.');const n=mt(montant);if(!n)throw new Error('Indiquez le montant.');
    const vid=nouvelId(p.vers,'V'),d=dt(date);p.vers.push({id:vid,membre:id,montant:n,mode:MODEL[mode]||'Wave',date:d,recu:'DMTL-'+d.slice(0,4)+'-'+vid.split('-')[1],note:tx(note,100)})}],
  annulerVersement:(id)=>['Annulation d\'un versement',(p)=>{p.vers=p.vers.filter(x=>x.id!==id)}],
  ajouterKourel:(nom,cat)=>['Nouveau groupe',(p)=>{const c=['kourel','commission','sokhna'].indexOf(cat)>=0?cat:'kourel',n=Math.max(0,...p.kourels.filter(k=>(k.cat||'kourel')===c).map(k=>k.num))+1;
    p.kourels.push({id:nouvelId(p.kourels,'K'),num:n,nom:tx(nom,40)||({kourel:'Kourel ',commission:'Commission ',sokhna:'Sokhna yi '}[c]+n),cat:c})}],
  renommerKourel:(id,nom)=>['Kourel renommé',(p)=>{const k=p.kourels.find(x=>x.id===id);if(k)k.nom=tx(nom,40)||k.nom}],
  retirerKourel:(id)=>['Kourel supprimé',(p)=>{p.liens=p.liens.filter(l=>l.kourel!==id);p.kourels=p.kourels.filter(k=>k.id!==id)}],
  ajouterAuKourel:(k,ids)=>['Ajout dans un kourel',(p)=>[].concat(ids||[]).forEach(m=>lier(p,k,String(m)))],
  retirerDuKourel:(k,m)=>['Retrait d\'un kourel',(p)=>{p.liens=p.liens.filter(l=>!(l.kourel===k&&l.membre===m))}],
  ajouterBarkelou:(b)=>['Barkelou',(p)=>{const ty=b.type==='materiel'?'Matériel':b.type==='autre'?'Autre':'Argent',mat=ty!=='Argent',n=mt(b.montant);if(!mat&&!n)throw new Error('Indiquez le montant.');if(mat&&!tx(b.desc))throw new Error(ty==='Autre'?'Décrivez le don.':'Décrivez le matériel.');
    p.bark.push({id:nouvelId(p.bark,'B'),date:dt(b.date),donateur:tx(b.donateur,60)||'Anonyme',type:ty,montant:n,desc:tx(b.desc,120)})}],
  supprimerBarkelou:(id)=>['Barkelou supprimé',(p)=>{p.bark=p.bark.filter(x=>x.id!==id)}],
  ajouterDepense:(motif,v)=>['Dépense',(p)=>{const n=mt(v);if(!tx(motif)||!n)throw new Error('Indiquez le motif et le montant.');p.dep.push({id:nouvelId(p.dep,'D'),date:today(),motif:tx(motif,80),montant:n})}],
  supprimerDepense:(id)=>['Dépense supprimée',(p)=>{p.dep=p.dep.filter(x=>x.id!==id)}],
  ajouterReunion:(r)=>['Réunion',(p)=>{if(!/^\d{4}-\d{2}-\d{2}$/.test(String(r.date||'')))throw new Error('Indiquez la date.');if(!tx(r.lieu))throw new Error('Indiquez le lieu.');
    p.reu.push({id:nouvelId(p.reu,'R'),date:r.date,heure:tx(r.heure,5),lieu:tx(r.lieu,80),points:String(r.points||'').slice(0,600)})}],
  supprimerReunion:(id)=>['Réunion supprimée',(p)=>{p.reu=p.reu.filter(x=>x.id!==id)}],
  mettrePhoto:(id,data)=>['Photo de '+id,(p)=>{const x=p.membres.find(y=>y.id===id);if(!x)throw new Error('Membre introuvable.');
    const d=String(data||'');if(!/^data:image\/(jpeg|png|webp);base64,/.test(d)||d.length>400000)throw new Error('Photo trop grande ou invalide.');ecrireTexte('photo-'+id+'.txt',d);x.photo=true}]
};

// ---------- ce que l'application peut demander ----------
const API = {
  getData(t) {
    const ok = sessionOk(t), p = publiques();
    if (ok) return fusion(p, privees(), true);
    // consultation : pas de montant par membre, seulement les totaux du Dahira
    const vm = id => somme(p.vers.filter(x => x.membre === id));
    p.resume = { annee: anneeDe(p), sass: somme(p.membres, m => m.sass || 0), v: somme(p.vers), n: p.membres.length,
      aj: p.membres.filter(m => m.sass && vm(m.id) >= m.sass).length, reste: somme(p.membres, m => Math.max(0, (m.sass || 0) - vm(m.id))) };
    p.membres = p.membres.map(m => ({ id: m.id, prenom: m.prenom, nom: m.nom, ordre: m.ordre, sass: 0, photo: false, tel: '', adresse: '' }));
    p.vers = [];
    p.archives = (p.archives || []).map(a => Object.assign({}, a, { membres: [] }));
    return p;
  },
  connexion(c) {
    const lock = LockService.getScriptLock(); lock.waitLock(15000);
    try {
      const e = JSON.parse(P.getProperty('ESSAIS') || '{"n":0,"t":0}');
      if (e.n >= 8 && Date.now() - e.t < 600000) throw new Error('Trop d\'essais : réessayez dans 10 minutes.');
      if (!codeOk(String(c || '').trim())) { P.setProperty('ESSAIS', JSON.stringify({ n: (Date.now() - e.t < 600000 ? e.n : 0) + 1, t: Date.now() })); throw new Error('Code incorrect.'); }
      P.deleteProperty('ESSAIS'); nettoyerSessions();
      const t = Utilities.getUuid() + '-' + Utilities.getUuid();
      P.setProperty('S_' + t, String(Date.now() + 30 * 864e5)); return t;
    } finally { lock.releaseLock(); }
  },
  verifier(t) { return sessionOk(t); },
  deconnexion(t) { if (t) P.deleteProperty('S_' + t); return true; },
  changerCode(t, ancien, nouveau) {
    exiger(t);
    if (!codeOk(String(ancien || '').trim())) throw new Error('Le code actuel est incorrect.');
    if (!/^\d{4}$/.test(String(nouveau))) throw new Error('Le nouveau code doit avoir exactement 4 chiffres.');
    const sel = Utilities.getUuid(); P.setProperty('CODE', JSON.stringify({ sel: sel, hash: empreinte(sel, String(nouveau)) }));
    const all = P.getProperties(); Object.keys(all).forEach(k => { if (k.indexOf('S_') === 0) P.deleteProperty(k); });
    const n = Utilities.getUuid() + '-' + Utilities.getUuid(); P.setProperty('S_' + n, String(Date.now() + 30 * 864e5)); return n;
  },
  getPhoto(t, id) { exiger(t); return lireTexte('photo-' + String(id).replace(/[^\w-]/g, '') + '.txt') || null; },
  op(t, fn, args) {
    exiger(t);
    if (!OPS[fn]) throw new Error('Action inconnue.');
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      const p = publiques(), v = privees();
      const f = OPS[fn].apply(null, args || [])[1];
      f(p, v); p.maj = new Date().toISOString();
      ecrireJ('donnees.json', p); ecrireJ('prive.json', v);
      return fusion(p, v, true);
    } finally { lock.releaseLock(); }
  }
};
