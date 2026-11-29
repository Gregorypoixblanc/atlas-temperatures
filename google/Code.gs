/**
 * Cahier des relevés de température — Atlas Hôtel Bruxelles
 * À coller dans Extensions > Apps Script du Google Sheet, puis
 * Déployer > Nouveau déploiement > Application Web
 *   - Exécuter en tant que : Moi
 *   - Qui a accès : Tout le monde
 */
const ONGLET = 'Relevés';
const ENTETE = ['ID','Date','Heure','Moment','Zone','Produit','Température (°C)','Statut','Par'];
const MOMENTS = { mep:'Mise en place', '8h30':'Contrôle 8 h 30' };
const ZONES = { froid:'Buffet froid', chaud:'Chafing dish' };
const STATUTS = { ok:'Parfait', warn:'Limite', ko:'Hors norme' };

/* ---- Commande boulangerie ---- */
const FOURNISSEUR = 'commande@lafleurdupain.com';
// true = la commande arrive d'abord chez toi (à transférer), false = elle part directement au fournisseur avec toi en copie
const VALIDATION_PAR_MOI = false;
const SIGNATURE = 'ATLAS HOTEL Brussels***\nRue du Vieux Marché aux Grains, 30 - B-1000 Brussels, Belgium\nT : +32 2 502 60 06';
const JOURS_LONGS = { LUN:'Lundi', MAR:'Mardi', MER:'Mercredi', JEU:'Jeudi', VEN:'Vendredi', SAM:'Samedi', DIM:'Dimanche' };

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const m = JSON.parse(e.postData.contents);
    if (m.type === 'commande') return commande(m);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(ONGLET);
    if (!sh) { sh = ss.insertSheet(ONGLET); }
    if (sh.getLastRow() === 0) { sh.appendRow(ENTETE); sh.setFrozenRows(1); sh.getRange(1,1,1,ENTETE.length).setFontWeight('bold'); }
    // Évite les doublons si la tablette renvoie la même mesure
    const n = sh.getLastRow();
    if (n > 1) {
      const debut = Math.max(2, n - 300);
      const ids = sh.getRange(debut, 1, n - debut + 1, 1).getValues().flat();
      if (ids.indexOf(m.id) !== -1) return ContentService.createTextOutput('doublon');
    }
    const d = new Date(m.ts);
    const tz = 'Europe/Brussels';
    sh.appendRow([
      m.id,
      Utilities.formatDate(d, tz, 'yyyy-MM-dd'),
      Utilities.formatDate(d, tz, 'HH:mm'),
      MOMENTS[m.moment] || m.moment,
      ZONES[m.zone] || m.zone,
      String(m.produit || '').slice(0, 60),
      Number(m.temp),
      STATUTS[m.statut] || m.statut,
      String(m.qui || '').slice(0, 40)
    ]);
    const couleur = { ok:'#d9f2e1', warn:'#fde9c4', ko:'#f9d0d0' }[m.statut];
    if (couleur) sh.getRange(sh.getLastRow(), 1, 1, ENTETE.length).setBackground(couleur);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('Cahier des températures Atlas : OK');
}

function commande(m) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Commandes');
  if (!sh) {
    sh = ss.insertSheet('Commandes');
    sh.appendRow(['ID','Envoyée le','Livraison','Jour','Par','Détail','Nb articles']);
    sh.setFrozenRows(1); sh.getRange(1,1,1,7).setFontWeight('bold');
  }
  const n = sh.getLastRow();
  if (n > 1) {
    const ids = sh.getRange(2, 1, n - 1, 1).getValues().flat();
    if (ids.indexOf(m.id) !== -1) return ContentService.createTextOutput('doublon');
  }
  const tz = 'Europe/Brussels';
  const lignes = (m.lignes || []).filter(l => Number(l.qte) > 0);
  const liv = m.livraison.split('-').reverse().join('/');
  const jour = JOURS_LONGS[m.jour] || m.jour;
  const qui = String(m.qui || '').slice(0, 40);

  const texte = 'Bonjour,\n\nVoici la commande de l\'Atlas Hotel pour la livraison du ' + jour + ' ' + liv + ' :\n\n' +
    lignes.map(l => l.code + '  ' + l.nom + ' : ' + l.qte).join('\n') +
    '\n\nMerci et bonne journée,\n' + qui + '\n\n' + SIGNATURE;
  const esc = s => String(s).replace(/[&<>"']/g, ch => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));
  const html = '<p>Bonjour,</p><p>Voici la commande de l\'Atlas Hotel pour la livraison du <b>' + esc(jour) + ' ' + esc(liv) + '</b> :</p>' +
    '<table cellpadding="6" style="border-collapse:collapse;border:1px solid #999"><tr style="background:#eee"><th align="left">Code</th><th align="left">Dénomination</th><th align="right">Quantité</th></tr>' +
    lignes.map(l => '<tr><td style="border-top:1px solid #ccc">' + esc(l.code) + '</td><td style="border-top:1px solid #ccc">' + esc(l.nom) + '</td><td align="right" style="border-top:1px solid #ccc"><b>' + esc(l.qte) + '</b></td></tr>').join('') +
    '</table><p>Merci et bonne journée,<br>' + esc(qui) + '</p><p style="color:#555">' + esc(SIGNATURE).replace(/\n/g, '<br>') + '</p>';

  const moi = Session.getEffectiveUser().getEmail();
  const sujet = 'Commande Atlas Hotel – livraison ' + jour + ' ' + liv;
  if (VALIDATION_PAR_MOI) {
    MailApp.sendEmail({ to: moi, subject: 'À VALIDER – ' + sujet, body: 'À transférer à ' + FOURNISSEUR + '\n\n' + texte, htmlBody: '<p><b>À transférer à ' + FOURNISSEUR + '</b></p>' + html });
  } else {
    MailApp.sendEmail({ to: FOURNISSEUR, cc: moi, subject: sujet, body: texte, htmlBody: html, name: 'Atlas Hotel Brussels' });
  }
  sh.appendRow([m.id, Utilities.formatDate(new Date(m.ts), tz, 'yyyy-MM-dd HH:mm'), m.livraison, jour, qui,
    lignes.map(l => l.qte + ' ' + l.nom).join(' · '), lignes.reduce((s, l) => s + Number(l.qte), 0)]);
  return ContentService.createTextOutput('ok');
}
