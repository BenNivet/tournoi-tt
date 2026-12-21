/**
 * Affichage public du tournoi (QR code) – script Google Apps Script.
 *
 * MISE EN PLACE (une seule fois, ~10 min) :
 * 1. Sur Google Drive : Nouveau > Google Sheets > Feuille de calcul vierge (nommez-la « Tournoi live »).
 * 2. Menu Extensions > Apps Script. Effacez le contenu et collez TOUT ce fichier.
 * 3. Changez la clé ci-dessous (CLE) par un mot de passe de votre choix.
 * 4. Enregistrez (icône disquette), puis bouton bleu « Déployer » > « Nouveau déploiement ».
 *    - Type (roue dentée) : « Application Web »
 *    - Exécuter en tant que : « Moi »
 *    - Qui a accès : « Tout le monde »
 *    - Cliquez « Déployer », autorisez l'accès avec votre compte Google
 *      (écran « Google n'a pas validé cette application » : Paramètres avancés > Accéder à … (non sécurisé)).
 * 5. Copiez l'« URL de l'application Web » (https://script.google.com/macros/s/…/exec).
 * 6. Sur le site du tournoi, onglet « Matchs à lancer » > « Affichage public » : collez l'URL, la clé,
 *    cochez « Publier », cliquez « Tester ». Le QR code apparaît.
 *
 * Si vous modifiez ce script plus tard : Déployer > Gérer les déploiements > crayon > Version « Nouvelle version »
 * (l'URL reste la même).
 */
const CLE = 'changez-moi';

function doPost(e) {
  const body = JSON.parse(e.postData.contents);
  if (body.key !== CLE) return ContentService.createTextOutput('cle invalide');
  const d = body.data;
  stocker(JSON.stringify(d));
  ecrireFeuille(d);
  return ContentService.createTextOutput('ok');
}

function doGet(e) {
  const raw = lire();
  const cb = (e.parameter.callback || '').replace(/[^\w]/g, '');
  if (cb) return ContentService.createTextOutput(cb + '(' + raw + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(raw).setMimeType(ContentService.MimeType.JSON);
}

/* Données brutes dans la cellule A1 d'une feuille « _data » (50 000 caractères max ; les propriétés de script sont limitées à 9 Ko). */
function feuilleData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName('_data') || ss.insertSheet('_data');
}
function stocker(json) {
  feuilleData().getRange('A1').setValue(json);
  try { CacheService.getScriptCache().put('live', json, 21600); } catch (err) {}
}
function lire() {
  try { const c = CacheService.getScriptCache().get('live'); if (c) return c; } catch (err) {}
  return String(feuilleData().getRange('A1').getValue() || '{}');
}

/* Copie lisible dans la feuille « Tables » (consultation / historique). */
function ecrireFeuille(d) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName('Tables') || ss.insertSheet('Tables');
    const nom = p => p ? p.n + (p.r != null ? ' (' + p.r + ')' : '') : '';
    const rows = [['Table', 'État', 'Joueur A', 'Joueur B', 'Match', 'Début']];
    (d.T || []).forEach(t => rows.push([
      t.t,
      t.s == 'free' ? 'Libre' : t.s == 'off' ? 'Indisponible' : t.s == 'pool' ? 'Poule ' + t.p : 'En cours',
      nom(t.a), nom(t.b), t.k || '', t.ts ? new Date(t.ts) : ''
    ]));
    rows.push(['', '', '', '', '', '']);
    rows.push(['Prochains matchs', '', '', '', '', '']);
    (d.next || []).forEach((m, i) => rows.push([i + 1, 'En attente', nom(m.a), nom(m.b), m.k || '', '']));
    rows.push(['Mis à jour', new Date(d.u), '', '', '', '']);
    sh.clearContents();
    sh.getRange(1, 1, rows.length, 6).setValues(rows);
  } catch (err) { /* la feuille est facultative */ }
}
