/**
 * ICC Saint-Étienne — serveur de la page admin (admin.html)
 * À coller dans le MÊME projet Apps Script que stats-visites.gs (et rdv.gs) (Extensions → Apps Script → + → Script → « admin »).
 * Le doPost de stats-visites.gs transmet ici toutes les requêtes qui contiennent "action".
 *
 * Mot de passe : Paramètres du projet (roue dentée) → Propriétés du script → ajouter
 *   Propriété : ADMIN_MDP     Valeur : le mot de passe de votre choix
 * Après modification du code : Déployer → Gérer les déploiements → crayon → Version : « Nouvelle version » → Déployer
 * (l'adresse /exec reste la même, rien à changer dans le site).
 */
const ADMIN_ONGLET_EV = 'Evenements';
const ADMIN_ONGLET_PHOTOS = 'Photos';
const ADMIN_DOSSIER = 'Site ICC – photos (admin)';
const ADMIN_DUREE_SESSION = 6 * 3600;   // secondes
const ADMIN_ESSAIS_MAX = 8;             // essais ratés (tout le monde confondu) avant blocage de 15 min

// Colonnes de l'onglet Evenements : clé → début du titre de colonne (sans accents ni espaces)
const ADMIN_COLS = { date: 'date', titre: 'titre', description: 'description', horaire: 'horaire', etiquette: 'etiquette', photo: 'photo', afficher: 'afficher' };

function adminRequete_(txt) {
  let d, res;
  try {
    d = JSON.parse(txt);
    res = adminAction_(d);
  } catch (err) {
    res = { ok: false, erreur: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

function adminAction_(d) {
  const cache = CacheService.getScriptCache();
  // Prise de RDV depuis le site (rdv.gs) : publique, sans mot de passe
  if (/^rdv(Creneaux|Reserver|Annuler)$/.test(d.action) && typeof rdvPublic_ === 'function') return rdvPublic_(d);
  if (d.action === 'connexion') {
    const props = PropertiesService.getScriptProperties(), mdp = props.getProperty('ADMIN_MDP') || props.getProperty('ADMIN_ICC');
    if (!mdp) return { ok: false, erreur: "Aucun mot de passe n'est défini (propriété du script ADMIN_MDP)." };
    const echecs = +(cache.get('admin_echecs') || 0);
    if (echecs >= ADMIN_ESSAIS_MAX) return { ok: false, erreur: 'Trop d’essais. Réessayez dans 15 minutes.' };
    if (mdp.length < 12) return { ok: false, erreur: 'Mot de passe trop faible : choisissez-en un de 12 caractères ou plus (propriété du script).' };
    if (String(d.mdp || '') !== mdp) {
      cache.put('admin_echecs', String(echecs + 1), 900);
      Utilities.sleep(1500);
      return { ok: false, erreur: 'Mot de passe incorrect.' };
    }
    cache.remove('admin_echecs');
    const jeton = Utilities.getUuid() + Utilities.getUuid();
    cache.put('admin_' + jeton, '1', ADMIN_DUREE_SESSION);
    return { ok: true, jeton: jeton };
  }

  if (!/^[\w-]{64,80}$/.test(String(d.jeton || '')) || !cache.get('admin_' + d.jeton)) return { ok: false, erreur: 'Session expirée', session: false };
  cache.put('admin_' + d.jeton, '1', ADMIN_DUREE_SESSION); // prolonge la session

  if (d.action === 'lire') return { ok: true, evenements: lireEvenements_(), photos: lirePhotos_() };
  if (d.action === 'televerser') return { ok: true, lien: televerser_(d) };
  if (/^rdv/.test(d.action) && typeof rdvAdmin_ === 'function') return rdvAdmin_(d);

  const verrou = LockService.getScriptLock();
  verrou.waitLock(20000);
  try {
    if (d.action === 'enregistrerEvenement') enregistrerEvenement_(d);
    else if (d.action === 'supprimerEvenement') supprimerEvenement_(d);
    else if (d.action === 'enregistrerPhoto') enregistrerPhoto_(d);
    else return { ok: false, erreur: 'Action inconnue' };
    SpreadsheetApp.flush();
  } finally { verrou.releaseLock(); }
  return { ok: true, evenements: lireEvenements_(), photos: lirePhotos_() };
}

const normAdmin_ = s => String(s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z]/g, '');

function feuille_(nom) {
  const sh = SpreadsheetApp.getActive().getSheetByName(nom);
  if (!sh) throw new Error('Onglet « ' + nom + ' » introuvable');
  return sh;
}

function colonnesEv_(sh) {
  const tetes = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(normAdmin_);
  const cols = {};
  Object.keys(ADMIN_COLS).forEach(k => { const i = tetes.findIndex(t => t.indexOf(ADMIN_COLS[k]) === 0); if (i >= 0) cols[k] = i; });
  if (cols.titre == null) throw new Error('Colonne « Titre » introuvable');
  return cols;
}

function lireEvenements_() {
  const sh = feuille_(ADMIN_ONGLET_EV), cols = colonnesEv_(sh), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const vals = sh.getRange(2, 1, n, sh.getLastColumn()).getDisplayValues();
  const out = [];
  vals.forEach((r, i) => {
    const o = { ligne: i + 2 };
    Object.keys(cols).forEach(k => o[k] = String(r[cols[k]] || '').trim());
    if (Object.keys(cols).some(k => o[k])) out.push(o);
  });
  return out;
}

function lirePhotos_() {
  const sh = feuille_(ADMIN_ONGLET_PHOTOS), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 3).getDisplayValues()
    .map((r, i) => ({ ligne: i + 2, cle: r[0].trim(), emplacement: r[1].trim(), lien: r[2].trim() }))
    .filter(p => /^[a-z0-9_]+$/.test(p.cle));
}

function texte_(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').trim().slice(0, max || 500); }

function enregistrerEvenement_(d) {
  const sh = feuille_(ADMIN_ONGLET_EV), cols = colonnesEv_(sh), v = d.valeurs || {};
  const titre = texte_(v.titre, 150);
  if (!titre) throw new Error('Le titre est obligatoire');
  let ligne = +d.ligne || 0;
  if (ligne) verifierLigne_(sh, cols, ligne, d.ancienTitre);
  else ligne = sh.getLastRow() + 1;

  const largeur = sh.getLastColumn(), cellules = sh.getRange(ligne, 1, 1, largeur);
  const row = cellules.getValues()[0];
  const m = String(v.date || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (cols.date != null) row[cols.date] = m ? new Date(+m[1], +m[2] - 1, +m[3]) : '';
  row[cols.titre] = titre;
  if (cols.description != null) row[cols.description] = texte_(v.description, 1000);
  if (cols.horaire != null) row[cols.horaire] = texte_(v.horaire, 200);
  if (cols.etiquette != null) row[cols.etiquette] = texte_(v.etiquette, 80);
  if (cols.photo != null) row[cols.photo] = texte_(v.photo, 500);
  if (cols.afficher != null) row[cols.afficher] = v.afficher === 'NON' ? 'NON' : 'OUI';
  // Évite qu'un texte commençant par = + - @ soit pris pour une formule
  const sur = row.map(x => typeof x === 'string' && /^[=+\-@]/.test(x) ? "'" + x : x);
  cellules.setValues([sur]);
  if (cols.date != null) sh.getRange(ligne, cols.date + 1).setNumberFormat('dd/MM/yyyy');
}

function supprimerEvenement_(d) {
  const sh = feuille_(ADMIN_ONGLET_EV), cols = colonnesEv_(sh), ligne = +d.ligne;
  if (!(ligne >= 2)) throw new Error('Ligne invalide');
  verifierLigne_(sh, cols, ligne, d.ancienTitre);
  sh.deleteRow(ligne);
}

// Sécurité : on ne modifie une ligne que si elle contient encore le même titre
function verifierLigne_(sh, cols, ligne, ancienTitre) {
  if (!(ligne >= 2) || ligne > sh.getLastRow()) throw new Error('Le tableau a changé entre-temps. Rechargez la page.');
  const actuel = String(sh.getRange(ligne, cols.titre + 1).getDisplayValue()).trim();
  if (actuel !== String(ancienTitre || '').trim()) throw new Error('Le tableau a changé entre-temps. Rechargez la page.');
}

function enregistrerPhoto_(d) {
  const sh = feuille_(ADMIN_ONGLET_PHOTOS), photos = lirePhotos_();
  const p = photos.find(x => x.cle === d.cle);
  if (!p) throw new Error('Clé photo inconnue : ' + d.cle);
  const lien = texte_(d.lien, 500);
  if (/^[=+\-@]/.test(lien)) throw new Error('Lien photo invalide');
  if (lien && !/^https?:\/\//.test(lien) && !/^[\w.-]+\.(jpe?g|png|webp|gif)$/i.test(lien)) throw new Error('Lien photo invalide');
  sh.getRange(p.ligne, 3).setValue(lien);
}

function televerser_(d) {
  const type = String(d.type || '');
  if (!/^image\/(jpeg|png|webp)$/.test(type)) throw new Error('Format d’image non accepté');
  const octets = Utilities.base64Decode(String(d.base64 || ''));
  if (octets.length > 8 * 1024 * 1024) throw new Error('Image trop lourde (8 Mo max)');
  const nom = texte_(d.nom, 80).replace(/[^\w.\- ]+/g, '_') || 'photo';
  const fichier = dossierAdmin_().createFile(Utilities.newBlob(octets, type, nom));
  fichier.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/file/d/' + fichier.getId() + '/view';
}

function dossierAdmin_() {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty('ADMIN_DOSSIER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const dossier = DriveApp.createFolder(ADMIN_DOSSIER);
  props.setProperty('ADMIN_DOSSIER_ID', dossier.getId());
  return dossier;
}

/** À lancer une fois depuis l'éditeur pour donner les autorisations (Drive) au script. */
function autoriserAdmin() {
  dossierAdmin_();
  Logger.log('OK : dossier « ' + ADMIN_DOSSIER + ' » prêt. Pensez à définir ADMIN_MDP dans les propriétés du script.');
}
