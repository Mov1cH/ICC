/**
 * ICC Saint-Étienne — prise de rendez-vous pastoral (remplace Calendly)
 * À coller dans le MÊME projet Apps Script que stats-visites.gs et admin.gs.
 * Le site (onglet « Rendez-vous pastoral ») et la page admin appellent ce code via la web app.
 *
 * Installation (une fois) : exécuter « installerRdv » dans l'éditeur et accepter les autorisations
 * (Gmail pour les e-mails, Agenda pour l'agenda du secrétariat). Puis redéployer :
 * Déployer → Gérer les déploiements → crayon → Version : « Nouvelle version » → Déployer.
 *
 * Propriétés du script facultatives (Paramètres du projet → Propriétés du script) :
 *   RDV_EMAIL  : adresse qui reçoit chaque réservation (par défaut celle du secrétariat ci-dessous)
 *   RDV_AGENDA : identifiant de l'agenda Google où créer les rendez-vous (par défaut : l'agenda du
 *                compte propriétaire du script). La personne et RDV_EMAIL y sont invités, donc le
 *                rendez-vous apparaît aussi dans leur agenda Google.
 *   RDV_SITE   : adresse du site dans les e-mails (lien d'annulation), utile pour une version d'essai
 *
 * Données personnelles : l'onglet « RDV » n'est PAS publié sur le web. Les lignes sont effacées
 * automatiquement 1 an après la date du rendez-vous (déclencheur quotidien rdvQuotidien).
 */
const RDV_ONGLET = 'RDV';
const RDV_ONGLET_FERME = 'RDV_Fermetures';
const RDV_TZ = 'Europe/Paris';
// Créneaux de 30 min. Jour : 1 = lundi … 5 = vendredi, 6 = samedi, 7 = dimanche
const RDV_HORAIRES = { 5: ['19:15'], 7: ['13:00', '13:30', '14:00', '14:30', '15:00'] };
const RDV_DUREE = 30;                 // minutes
const RDV_SEMAINES = 6;               // on peut réserver jusqu'à 6 semaines à l'avance
const RDV_PREAVIS_H = 12;             // pas de réservation moins de 12 h avant
const RDV_MAX_PAR_EMAIL = 2;          // RDV à venir pour une même adresse
const RDV_MAX_PAR_HEURE = 20;         // réservations par heure, tout le site (anti-abus)
const RDV_CONSERVATION_JOURS = 365;
const RDV_EMAIL_DEFAUT = 'rh.icc.saintetienne@gmail.com';
const RDV_SITE = 'https://icc-saint-etienne.vercel.app/';
const RDV_LIEU = "ICC Saint-Étienne, Studios 7, 29 rue Élisée Reclus, Saint-Étienne";
const RDV_TETES = ['Date', 'Heure', 'Nom', 'Téléphone', 'E-mail', 'Motif', 'Statut', 'Réservé le', 'Jeton', 'Agenda'];
const RDV_C = { date: 0, heure: 1, nom: 2, tel: 3, email: 4, motif: 5, statut: 6, cree: 7, jeton: 8, agenda: 9 };
const RDV_OK = 'Confirmé';

// ---------- Appels publics (site) : pas de mot de passe ----------
function rdvPublic_(d) {
  if (d.action === 'rdvCreneaux') return rdvCreneaux_();
  if (d.action === 'rdvReserver') return rdvReserver_(d);
  if (d.action === 'rdvAnnuler') return rdvAnnuler_(d);
  return { ok: false, erreur: 'Action inconnue' };
}

// ---------- Appels de la page admin (après vérification du jeton dans admin.gs) ----------
function rdvAdmin_(d) {
  if (d.action === 'rdvLire') return rdvLireAdmin_();
  const verrou = LockService.getScriptLock();
  verrou.waitLock(20000);
  try {
    if (d.action === 'rdvAnnulerAdmin') rdvAnnulerAdmin_(d);
    else if (d.action === 'rdvFermer') rdvFermer_(d);
    else if (d.action === 'rdvRouvrir') rdvRouvrir_(d);
    else return { ok: false, erreur: 'Action inconnue' };
    SpreadsheetApp.flush();
  } finally { verrou.releaseLock(); }
  return rdvLireAdmin_();
}

// ---------- Outils ----------
function rdvFeuille_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(RDV_ONGLET);
  if (!sh) {
    sh = ss.insertSheet(RDV_ONGLET);
    sh.getRange(1, 1, 1, RDV_TETES.length).setValues([RDV_TETES])
      .setFontWeight('bold').setFontColor('#ffffff').setBackground('#173D31');
    sh.setFrozenRows(1);
    sh.getRange('A:B').setNumberFormat('@');   // date et heure en texte (pas de décalage de fuseau)
    sh.setColumnWidths(1, RDV_TETES.length, 130);
    sh.hideColumns(RDV_C.jeton + 1, 2);         // jeton d'annulation et n° d'agenda : techniques
  }
  return sh;
}
function rdvFeuilleFerme_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(RDV_ONGLET_FERME);
  if (!sh) {
    sh = ss.insertSheet(RDV_ONGLET_FERME);
    sh.getRange('A1:B1').setValues([['Date', 'Raison']]).setFontWeight('bold').setFontColor('#ffffff').setBackground('#173D31');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');
    sh.setColumnWidth(1, 120); sh.setColumnWidth(2, 260);
  }
  return sh;
}
function rdvLignes_() {
  const sh = rdvFeuille_(), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, RDV_TETES.length).getDisplayValues().map((r, i) => {
    const o = { ligne: i + 2 };
    Object.keys(RDV_C).forEach(k => o[k] = String(r[RDV_C[k]] || '').trim());
    return o;
  }).filter(o => /^\d{4}-\d{2}-\d{2}$/.test(o.date));
}
function rdvFermetures_() {
  const sh = rdvFeuilleFerme_(), n = sh.getLastRow() - 1, out = {};
  if (n < 1) return out;
  sh.getRange(2, 1, n, 2).getDisplayValues().forEach(r => {
    let v = String(r[0]).trim();
    const m = v.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);   // accepte aussi jj/mm/aaaa tapé à la main
    if (m) v = m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
    if (/^\d{4}-\d{2}-\d{2}$/.test(v)) out[v] = String(r[1]).trim();
  });
  return out;
}
const rdvInstant_ = (date, heure) => Utilities.parseDate(date + ' ' + heure, RDV_TZ, 'yyyy-MM-dd HH:mm');
const rdvFmt_ = (d, f) => Utilities.formatDate(d, RDV_TZ, f);
const rdvAujourdhui_ = () => rdvFmt_(new Date(), 'yyyy-MM-dd');

// Tous les créneaux proposables (horaires fixes, hors fermetures, après le préavis)
function rdvGrille_() {
  const ferme = rdvFermetures_(), limite = Date.now() + RDV_PREAVIS_H * 3600000, out = [];
  const midi = new Date(rdvAujourdhui_() + 'T12:00:00Z');
  for (let i = 0; i <= RDV_SEMAINES * 7; i++) {
    const jour = new Date(midi.getTime() + i * 86400000), date = rdvFmt_(jour, 'yyyy-MM-dd');
    const heures = RDV_HORAIRES[+rdvFmt_(jour, 'u')];
    if (!heures || ferme[date] != null) continue;
    heures.forEach(h => { if (rdvInstant_(date, h).getTime() > limite) out.push({ date: date, heure: h }); });
  }
  return out;
}

function rdvLibelle_(date, heure) {
  const J = ['dimanche', 'lundi', 'mardi', 'mercredi', 'jeudi', 'vendredi', 'samedi'];
  const M = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];
  const d = new Date(date + 'T12:00:00Z');
  return J[d.getUTCDay()] + ' ' + d.getUTCDate() + ' ' + M[d.getUTCMonth()] + ' ' + d.getUTCFullYear() + ' à ' + heure.replace(':', 'h');
}
function rdvTexte_(v, max) {
  const t = String(v == null ? '' : v).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/g, '').trim().slice(0, max);
  return /^[=+\-@]/.test(t) ? "'" + t : t;   // jamais de formule dans le tableau
}
const rdvEsc_ = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const rdvSite_ = () => PropertiesService.getScriptProperties().getProperty('RDV_SITE') || RDV_SITE;
const rdvNotif_ = () => PropertiesService.getScriptProperties().getProperty('RDV_EMAIL') || RDV_EMAIL_DEFAUT;

// ---------- Créneaux libres ----------
function rdvCreneaux_() {
  const pris = {};
  rdvLignes_().forEach(r => { if (r.statut === RDV_OK) pris[r.date + ' ' + r.heure] = 1; });
  return { ok: true, duree: RDV_DUREE, creneaux: rdvGrille_().map(c => ({ date: c.date, heure: c.heure, libre: !pris[c.date + ' ' + c.heure] })) };
}

// ---------- Réservation ----------
function rdvReserver_(d) {
  if (String(d.site || '')) return { ok: true, date: String(d.date || ''), heure: String(d.heure || ''), mail: true }; // robot (champ caché rempli)
  const nom = rdvTexte_(d.nom, 80), tel = String(d.tel || '').trim().slice(0, 30), email = String(d.email || '').trim().toLowerCase().slice(0, 120);
  const motif = rdvTexte_(d.motif, 500), date = String(d.date || ''), heure = String(d.heure || '');
  if (nom.length < 2) return { ok: false, erreur: 'Indiquez votre nom.' };
  if (!/^[0-9+\s.()-]{8,30}$/.test(tel)) return { ok: false, erreur: 'Indiquez un numéro de téléphone valide.' };
  if (!/^[^\s@<>"',;]+@[^\s@<>"',;]+\.[a-z]{2,}$/i.test(email)) return { ok: false, erreur: 'Saisissez une adresse e-mail valide.' };

  const cache = CacheService.getScriptCache(), cle = 'rdv_h_' + Math.floor(Date.now() / 3600000);
  const n = +(cache.get(cle) || 0);
  if (n >= RDV_MAX_PAR_HEURE) return { ok: false, erreur: 'Trop de réservations en ce moment. Réessayez plus tard ou écrivez-nous.' };

  const verrou = LockService.getScriptLock();
  if (!verrou.tryLock(15000)) return { ok: false, erreur: 'Le service est occupé, réessayez dans un instant.' };
  let jeton;
  try {
    if (!rdvGrille_().some(c => c.date === date && c.heure === heure)) return { ok: false, erreur: "Ce créneau n'est pas disponible.", recharger: true };
    const lignes = rdvLignes_(), auj = rdvAujourdhui_();
    if (lignes.some(r => r.statut === RDV_OK && r.date === date && r.heure === heure))
      return { ok: false, erreur: "Désolé, ce créneau vient d'être réservé. Choisissez-en un autre.", recharger: true };
    if (lignes.filter(r => r.statut === RDV_OK && r.email === email && r.date >= auj).length >= RDV_MAX_PAR_EMAIL)
      return { ok: false, erreur: 'Vous avez déjà ' + RDV_MAX_PAR_EMAIL + ' rendez-vous à venir. Annulez-en un ou écrivez-nous.' };
    jeton = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
    const sh = rdvFeuille_(), ligne = sh.getLastRow() + 1;
    sh.getRange(ligne, 1, 1, 2).setNumberFormat('@');
    sh.getRange(ligne, 1, 1, RDV_TETES.length).setValues([[date, heure, nom, "'" + tel, email, motif, RDV_OK,
      rdvFmt_(new Date(), 'dd/MM/yyyy HH:mm'), jeton, '']]);
    SpreadsheetApp.flush();
    cache.put(cle, String(n + 1), 3700);
  } finally { verrou.releaseLock(); }

  const r = { date: date, heure: heure, nom: nom, tel: tel, email: email, motif: motif, jeton: jeton };
  // Agenda et e-mails : un échec n'annule pas la réservation (elle est déjà dans le tableau)
  try { rdvAgendaAjouter_(r); } catch (e) { console.error('Agenda : ' + e); }
  let mail = true;
  try { rdvMailPersonne_(r); } catch (e) { mail = false; console.error('E-mail personne : ' + e); }
  try { rdvMailSecretariat_(r, 'Nouveau rendez-vous pastoral'); } catch (e) { console.error('E-mail secrétariat : ' + e); }
  return { ok: true, date: date, heure: heure, mail: mail };
}

// ---------- Annulation par la personne (lien reçu par e-mail) ----------
function rdvAnnuler_(d) {
  const jeton = String(d.jeton || '');
  if (!/^[0-9a-f]{64}$/.test(jeton)) return { ok: false, erreur: 'Lien d’annulation invalide.' };
  const verrou = LockService.getScriptLock();
  if (!verrou.tryLock(15000)) return { ok: false, erreur: 'Le service est occupé, réessayez dans un instant.' };
  let r;
  try {
    r = rdvLignes_().find(x => x.jeton === jeton);
    if (!r) return { ok: false, erreur: 'Ce rendez-vous est introuvable (il a peut-être déjà été effacé).' };
    const passe = rdvInstant_(r.date, r.heure).getTime() < Date.now();
    const infos = { ok: true, date: r.date, heure: r.heure, libelle: rdvLibelle_(r.date, r.heure), statut: r.statut, passe: passe };
    if (!d.confirmer || r.statut !== RDV_OK || passe) return infos;
    rdvFeuille_().getRange(r.ligne, RDV_C.statut + 1).setValue('Annulé par la personne');
    SpreadsheetApp.flush();
    infos.statut = 'Annulé par la personne';
    try { rdvAgendaRetirer_(r); } catch (e) { console.error('Agenda : ' + e); }
    try { rdvMailSecretariat_(r, 'Rendez-vous pastoral annulé'); } catch (e) { console.error('E-mail : ' + e); }
    return infos;
  } finally { verrou.releaseLock(); }
}

// ---------- Admin ----------
function rdvLireAdmin_() {
  const depuis = rdvFmt_(new Date(Date.now() - 30 * 86400000), 'yyyy-MM-dd');
  const rdv = rdvLignes_().filter(r => r.date >= depuis)
    .map(r => ({ ligne: r.ligne, date: r.date, heure: r.heure, nom: r.nom, tel: r.tel, email: r.email, motif: r.motif, statut: r.statut, cree: r.cree, ref: r.jeton.slice(0, 8) }))
    .sort((a, b) => (a.date + a.heure).localeCompare(b.date + b.heure));
  const f = rdvFermetures_(), auj = rdvAujourdhui_();
  const fermetures = Object.keys(f).filter(k => k >= auj).sort().map(k => ({ date: k, raison: f[k] }));
  return { ok: true, rdv: rdv, fermetures: fermetures, horaires: RDV_HORAIRES, duree: RDV_DUREE };
}
function rdvAnnulerAdmin_(d) {
  const r = rdvLignes_().find(x => x.ligne === +d.ligne && x.jeton.slice(0, 8) === String(d.ref || ''));
  if (!r) throw new Error('Le tableau a changé entre-temps. Rechargez la page.');
  if (r.statut !== RDV_OK) return;
  rdvFeuille_().getRange(r.ligne, RDV_C.statut + 1).setValue("Annulé par l'église");
  try { rdvAgendaRetirer_(r); } catch (e) { console.error('Agenda : ' + e); }
  if (d.prevenir !== false) {
    const lib = rdvLibelle_(r.date, r.heure), mot = rdvTexte_(d.message, 500);
    MailApp.sendEmail({
      to: r.email, name: 'ICC Saint-Étienne', replyTo: rdvNotif_(),
      subject: 'Votre rendez-vous pastoral du ' + lib + ' est annulé',
      htmlBody: rdvMailHtml_('Rendez-vous annulé', '<p>Bonjour ' + rdvEsc_(r.nom) + ',</p><p>Nous sommes désolés : votre rendez-vous pastoral du <b>' + rdvEsc_(lib) +
        '</b> ne peut pas avoir lieu.</p>' + (mot ? '<p>' + rdvEsc_(mot).replace(/\n/g, '<br>') + '</p>' : '') +
        '<p>Vous pouvez choisir un autre créneau sur <a href="' + rdvSite_() + '#contact">notre site</a> ou répondre à cet e-mail.</p>')
    });
  }
}
function rdvFermer_(d) {
  const date = String(d.date || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('Date invalide');
  if (rdvFermetures_()[date] != null) return;
  const sh = rdvFeuilleFerme_(), ligne = sh.getLastRow() + 1;
  sh.getRange(ligne, 1).setNumberFormat('@');
  sh.getRange(ligne, 1, 1, 2).setValues([[date, rdvTexte_(d.raison, 120)]]);
}
function rdvRouvrir_(d) {
  const sh = rdvFeuilleFerme_(), n = sh.getLastRow() - 1;
  if (n < 1) return;
  const vals = sh.getRange(2, 1, n, 1).getDisplayValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    let v = String(vals[i][0]).trim();
    const m = v.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (m) v = m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
    if (v === d.date) sh.deleteRow(i + 2);
  }
}

// ---------- Agenda du secrétariat ----------
// Par défaut : l'agenda principal du compte qui possède le script. Si le secrétariat a un autre compte,
// il partage son agenda avec ce compte (« Apporter des modifications aux événements ») et on met
// son identifiant (souvent son adresse Gmail) dans la propriété RDV_AGENDA.
function rdvAgenda_() {
  const id = PropertiesService.getScriptProperties().getProperty('RDV_AGENDA');
  const cal = id ? CalendarApp.getCalendarById(id) : CalendarApp.getDefaultCalendar();
  if (!cal) throw new Error('Agenda « ' + id + ' » introuvable ou non partagé avec le compte du script');
  return cal;
}
function rdvAgendaAjouter_(r) {
  const debut = rdvInstant_(r.date, r.heure), fin = new Date(debut.getTime() + RDV_DUREE * 60000);
  // La personne et le secrétariat (RDV_EMAIL) sont invités : le rendez-vous apparaît aussi dans leur agenda
  // Google, sans e-mail d'invitation en plus (pour les autres agendas, un fichier .ics est joint à la confirmation).
  const invites = [r.email, rdvNotif_()].filter((x, i, t) => x && t.indexOf(x) === i).join(',');
  const ev = rdvAgenda_().createEvent('Rendez-vous pastoral – ' + r.nom.replace(/^'/, ''), debut, fin, {
    location: RDV_LIEU, guests: invites, sendInvites: false,
    description: 'Téléphone : ' + r.tel + '\nE-mail : ' + r.email + (r.motif ? '\nMotif : ' + r.motif.replace(/^'/, '') : '') + '\n\nRéservé sur le site.'
  });
  ev.addPopupReminder(60);
  ev.setGuestsCanSeeOtherGuests(false);
  const ligne = rdvLignes_().find(x => x.jeton === r.jeton);
  if (ligne) rdvFeuille_().getRange(ligne.ligne, RDV_C.agenda + 1).setValue(ev.getId());
}
function rdvAgendaRetirer_(r) {
  if (!r.agenda) return;
  const ev = rdvAgenda_().getEventById(r.agenda);
  if (ev) ev.deleteEvent();
}

// ---------- E-mails ----------
function rdvMailHtml_(titre, corps) {
  return '<div style="font-family:Arial,sans-serif;max-width:560px;margin:auto;color:#334155">' +
    '<div style="background:#0B132B;color:#fff;padding:18px 22px;border-radius:14px 14px 0 0"><b style="font-size:17px">ICC Saint-Étienne</b>' +
    '<div style="color:#D4AF37;font-size:14px;margin-top:2px">' + rdvEsc_(titre) + '</div></div>' +
    '<div style="border:1px solid #e2e8f0;border-top:0;padding:22px;border-radius:0 0 14px 14px;font-size:15px;line-height:1.55">' + corps + '</div></div>';
}
function rdvIcs_(r) {
  const debut = rdvInstant_(r.date, r.heure), fin = new Date(debut.getTime() + RDV_DUREE * 60000);
  const u = x => Utilities.formatDate(x, 'UTC', "yyyyMMdd'T'HHmmss'Z'");
  const ics = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//ICC Saint-Etienne//RDV pastoral//FR', 'METHOD:PUBLISH', 'BEGIN:VEVENT',
    'UID:' + r.jeton.slice(0, 24) + '@icc-saint-etienne', 'DTSTAMP:' + u(new Date()), 'DTSTART:' + u(debut), 'DTEND:' + u(fin),
    'SUMMARY:Rendez-vous pastoral – ICC Saint-Étienne', 'LOCATION:' + RDV_LIEU.replace(/,/g, '\\,'), 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
  return Utilities.newBlob(ics, 'text/calendar', 'rdv-pastoral.ics');
}
function rdvMailPersonne_(r) {
  const lib = rdvLibelle_(r.date, r.heure), lien = rdvSite_() + '?annuler=' + r.jeton + '#contact';
  MailApp.sendEmail({
    to: r.email, name: 'ICC Saint-Étienne', replyTo: rdvNotif_(),
    subject: 'Votre rendez-vous pastoral : ' + lib,
    attachments: [rdvIcs_(r)],
    htmlBody: rdvMailHtml_('Rendez-vous confirmé',
      '<p>Bonjour ' + rdvEsc_(r.nom.replace(/^'/, '')) + ',</p>' +
      '<p>Votre rendez-vous avec le pasteur est bien noté :</p>' +
      '<p style="background:#EDF3EF;border-left:4px solid #2A6A51;padding:12px 14px;border-radius:8px"><b>' + rdvEsc_(lib) + '</b> (' + RDV_DUREE + ' min)<br>' + rdvEsc_(RDV_LIEU) + '</p>' +
      '<p>Si vous utilisez Google Agenda, le rendez-vous y est déjà ajouté. Sinon, ouvrez le fichier joint pour l’ajouter à votre agenda. Vous recevrez un rappel la veille.</p>' +
      '<p>Un empêchement ? <a href="' + lien + '">Annuler ce rendez-vous</a>, ou répondez simplement à cet e-mail.</p>' +
      '<p style="font-size:12px;color:#64748b;margin-top:22px">Vos coordonnées sont lues uniquement par le secrétariat et le pasteur, et effacées un an après le rendez-vous. ' +
      '<a href="' + rdvSite_() + 'mentions-legales.html#confidentialite">Vos droits</a></p>')
  });
}
function rdvMailSecretariat_(r, sujet) {
  const lib = rdvLibelle_(r.date, r.heure);
  MailApp.sendEmail({
    to: rdvNotif_(), name: 'Site ICC Saint-Étienne', replyTo: r.email,
    subject: sujet + ' – ' + lib + ' – ' + r.nom.replace(/^'/, ''),
    htmlBody: rdvMailHtml_(sujet,
      '<p><b>' + rdvEsc_(lib) + '</b></p><table style="font-size:15px">' +
      '<tr><td style="color:#64748b;padding-right:12px">Nom</td><td>' + rdvEsc_(r.nom.replace(/^'/, '')) + '</td></tr>' +
      '<tr><td style="color:#64748b;padding-right:12px">Téléphone</td><td>' + rdvEsc_(r.tel) + '</td></tr>' +
      '<tr><td style="color:#64748b;padding-right:12px">E-mail</td><td>' + rdvEsc_(r.email) + '</td></tr>' +
      (r.motif ? '<tr><td style="color:#64748b;padding-right:12px;vertical-align:top">Motif</td><td>' + rdvEsc_(r.motif.replace(/^'/, '')).replace(/\n/g, '<br>') + '</td></tr>' : '') +
      '</table><p style="font-size:13px;color:#64748b">Tous les rendez-vous : onglet « RDV » du tableau ou page admin du site.</p>')
  });
}

// ---------- Tâche quotidienne : rappel de la veille + effacement après 1 an ----------
function rdvQuotidien() {
  const demain = rdvFmt_(new Date(Date.now() + 86400000), 'yyyy-MM-dd');
  rdvLignes_().filter(r => r.statut === RDV_OK && r.date === demain).forEach(r => {
    try {
      MailApp.sendEmail({
        to: r.email, name: 'ICC Saint-Étienne', replyTo: rdvNotif_(),
        subject: 'Rappel : rendez-vous pastoral demain à ' + r.heure.replace(':', 'h'),
        htmlBody: rdvMailHtml_('Rappel de votre rendez-vous', '<p>Bonjour ' + rdvEsc_(r.nom.replace(/^'/, '')) + ',</p><p>Nous vous attendons <b>' +
          rdvEsc_(rdvLibelle_(r.date, r.heure)) + '</b>.<br>' + rdvEsc_(RDV_LIEU) + '</p><p>Un empêchement ? <a href="' + rdvSite_() + '?annuler=' + r.jeton +
          '#contact">Annuler ce rendez-vous</a>.</p>')
      });
    } catch (e) { console.error('Rappel : ' + e); }
  });
  // Effacement : lignes dont le rendez-vous date de plus d'un an
  const limite = rdvFmt_(new Date(Date.now() - RDV_CONSERVATION_JOURS * 86400000), 'yyyy-MM-dd');
  const sh = rdvFeuille_(), vieux = rdvLignes_().filter(r => r.date < limite).map(r => r.ligne).sort((a, b) => b - a);
  vieux.forEach(l => sh.deleteRow(l));
  const f = rdvFeuilleFerme_(), n = f.getLastRow() - 1;
  if (n > 0) f.getRange(2, 1, n, 1).getDisplayValues().map((v, i) => ({ v: String(v[0]), l: i + 2 }))
    .filter(x => /^\d{4}-\d{2}-\d{2}$/.test(x.v) && x.v < rdvAujourdhui_()).reverse().forEach(x => f.deleteRow(x.l));
}

/** À exécuter une fois : crée les onglets, le déclencheur quotidien et demande les autorisations. */
function installerRdv() {
  rdvFeuille_(); rdvFeuilleFerme_();
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'rdvQuotidien').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('rdvQuotidien').timeBased().everyDays(1).atHour(10).inTimezone(RDV_TZ).create();
  Logger.log('Agenda utilisé : ' + rdvAgenda_().getName() + ' · e-mails restants aujourd’hui : ' + MailApp.getRemainingDailyQuota());
  Logger.log('OK. Les réservations seront envoyées à ' + rdvNotif_() + '. Pensez à redéployer (Nouvelle version).');
}
