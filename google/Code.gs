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

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const m = JSON.parse(e.postData.contents);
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
