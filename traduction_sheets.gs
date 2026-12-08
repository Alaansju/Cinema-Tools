/**
 * Scenemates — feuilles de traduction (une feuille Google par langue).
 * À coller dans un projet Google Apps Script, puis à déployer en « Application Web »
 * (exécuter en tant que : moi ; accès : tout le monde). Le mot de passe se règle dans
 * Paramètres du projet → Propriétés du script : KEY = ce que tu veux.
 * Appelé par le story editor (onglet Langues : « read » et « write »)
 * et par Cinema/Tools/traduction.py (« read » et « set », pour remplir des cases précises).
 */

const COLUMNS = ['ID', 'Scène', 'Séquence', 'Joueurs', 'Personnage', 'Contexte', 'Français', 'Ancien français', 'Anglais', 'Traduction', 'Durée (s)', 'État', 'Commentaire'];
const WIDTHS = [90, 120, 150, 60, 110, 220, 300, 200, 220, 340, 70, 90, 220];
const STATES = ['À traduire', 'Traduit', 'À revoir', 'Relu'];
const ARCHIVE = 'Archive';
const ARCHIVE_COLUMNS = ['ID', 'Français', 'Traduction', 'Archivé le'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const request = JSON.parse(e.postData.contents);
    const key = PropertiesService.getScriptProperties().getProperty('KEY');
    if (!key) return reply({ ok: false, error: 'Propriété KEY absente du script' });
    if (request.key !== key) return reply({ ok: false, error: 'Mot de passe refusé' });
    if (!/^[A-Z]{2}(_[A-Z]{2})?$/.test(request.lang || '')) return reply({ ok: false, error: 'Langue inconnue' });

    lock.waitLock(30000);
    const book = openBook(request.lang);
    if (request.action === 'read') return reply({ ok: true, url: book.getUrl(), rows: readRows(book) });
    if (request.action === 'write') return reply({ ok: true, url: book.getUrl(), conflicts: writeRows(book, request) });
    if (request.action === 'set') return reply(Object.assign({ ok: true, url: book.getUrl() }, setCells(book, request.rows || [])));
    return reply({ ok: false, error: 'Action inconnue' });
  } catch (error) {
    return reply({ ok: false, error: String(error) });
  } finally {
    lock.releaseLock();
  }
}

function reply(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}

function openBook(lang) {
  const properties = PropertiesService.getScriptProperties();
  const id = properties.getProperty('SHEET_' + lang);
  // Si la feuille a été supprimée, mieux vaut le dire que d'en recréer une vide sans prévenir.
  if (id) return SpreadsheetApp.openById(id);
  const book = SpreadsheetApp.create('Scenemates — Traduction ' + lang);
  writeReadme(book.getSheets()[0]);
  properties.setProperty('SHEET_' + lang, book.getId());
  return book;
}

function writeReadme(sheet) {
  sheet.setName('Lisez-moi');
  const lines = [
    'Écris uniquement dans les colonnes jaunes : Traduction, Durée (s), État, Commentaire. / Only edit the yellow columns.',
    'Ne touche pas à la colonne ID. / Never change the ID column.',
    '{nom} = un nom de personnage, à garder tel quel (sa traduction est dans l\'onglet Noms). / Keep {name} as is (translated in the "Noms" tab).',
    '**gras**  *italique*  [cri]…[/]  [chuchote]…[/]  [tremble]…[/]  [chante]…[/]  [pause]  : garde les balises autour des mots correspondants. / Keep tags around the matching words.',
    '[juron:version crue|version adoucie] : les deux versions du même gros mot. / Both versions of a swear word: crude|soft.',
    'Durée (s) : laisse vide, elle se calcule sur ton texte. / Duration: leave empty, it follows your text.',
    'État : Traduit, puis Relu après vérification. À revoir = le français a changé (voir Ancien français). / "À revoir" = French source changed.',
    'Remarques : colonne Commentaire (les lignes peuvent bouger d\'une mise à jour à l\'autre). / Use the Commentaire column, rows may move.'
  ];
  sheet.getRange(1, 1, lines.length, 1).setValues(lines.map(line => [line])).setWrap(true);
  sheet.setColumnWidth(1, 900);
}

// Nos onglets sont reconnus à leur case A1 = « ID » : les onglets ajoutés à la main ne sont jamais touchés.
function dataSheets(book) {
  return book.getSheets().filter(sheet => sheet.getName() !== ARCHIVE && sheet.getRange(1, 1).getDisplayValue() === 'ID');
}

// Colonnes repérées par leur titre : le traducteur peut les déplacer ou trier les lignes.
function readSheet(sheet) {
  const values = sheet.getDataRange().getDisplayValues();
  const header = values.shift() || [];
  const at = name => header.indexOf(name);
  const cell = (row, name) => at(name) < 0 ? '' : row[at(name)];
  return values.filter(row => cell(row, 'ID')).map(row => ({
    id: cell(row, 'ID'), fr: cell(row, 'Français'), text: cell(row, 'Traduction'), tab: sheet.getName(),
    scene: cell(row, 'Scène'), seq: cell(row, 'Séquence'), speaker: cell(row, 'Personnage'), context: cell(row, 'Contexte'), en: cell(row, 'Anglais'),
    dur: cell(row, 'Durée (s)'), status: cell(row, 'État'), note: cell(row, 'Commentaire')
  }));
}

function readRows(book) {
  return dataSheets(book).reduce((all, sheet) => all.concat(readSheet(sheet)), []);
}

// Sans l'apostrophe, une réplique commençant par = + - ' ou faite de chiffres deviendrait formule, nombre ou date.
function safe(value) {
  if (value === undefined || value === null) return '';
  return typeof value === 'string' && /^[=+\-']|^\d[\d\s.,:\/%-]*$/.test(value) ? "'" + value : value;
}

// Remplit des cases précises sans rien reconstruire. « expected » = la traduction lue auparavant :
// si elle a changé entre-temps, la ligne n'est pas touchée.
function setCells(book, rows) {
  const wanted = {};
  rows.forEach(row => { wanted[row.id] = row; });
  const done = [], conflicts = [];
  dataSheets(book).forEach(sheet => {
    const values = sheet.getDataRange().getDisplayValues();
    const header = values[0];
    const at = name => header.indexOf(name);
    if (at('Traduction') < 0) return;
    for (let i = 1; i < values.length; i++) {
      const id = values[i][at('ID')];
      const row = Object.prototype.hasOwnProperty.call(wanted, id) ? wanted[id] : null;
      if (!row) continue;
      if (values[i][at('Traduction')] !== (row.expected || '')) { conflicts.push(id); continue; }
      const put = (name, value) => { if (value !== undefined && at(name) >= 0) sheet.getRange(i + 1, at(name) + 1).setValue(safe(value)); };
      put('Traduction', row.text);
      put('Durée (s)', row.dur);
      put('État', row.status);
      put('Commentaire', row.note);
      done.push(id);
    }
  });
  return { done: done, conflicts: conflicts };
}

function writeRows(book, request) {
  const current = {};
  readRows(book).forEach(row => { current[row.id] = row; });
  const conflicts = [];
  const live = {};
  const tabs = {};
  request.rows.forEach(row => {
    live[row.id] = true;
    const name = String(row.tab || 'Divers').replace(/[:\\\/?*\[\]]/g, '-').slice(0, 90);
    const existing = current[row.id];
    let text = row.text, dur = row.dur, status = row.status, note = row.note;
    if (existing) {
      note = existing.note;
      // Case modifiée par le traducteur depuis la lecture : on la garde, elle sera reprise la prochaine fois.
      if (existing.text !== row.expected) {
        text = existing.text; dur = existing.dur; status = existing.status;
        conflicts.push(row.id);
      }
    }
    (tabs[name] = tabs[name] || []).push([row.id, row.scene, row.seq, row.players, row.speaker, row.context,
      row.fr, row.oldFr, row.en, text, dur, status, note].map(safe));
  });

  // Lignes disparues du jeu : archivées avec ce que contient la feuille, avant toute réécriture.
  const archived = {};
  (request.archive || []).forEach(row => { archived[row.id] = row; });
  Object.keys(current).forEach(id => { if (!live[id] && current[id].text) archived[id] = current[id]; });
  updateArchive(book, archived, live);

  dataSheets(book).forEach(sheet => { if (!tabs[sheet.getName()]) book.deleteSheet(sheet); });
  Object.keys(tabs).forEach(name => writeTab(book, name, tabs[name], request.lang));
  return conflicts;
}

function writeTab(book, name, rows, lang) {
  let sheet = book.getSheetByName(name);
  if (!sheet) sheet = book.insertSheet(name);
  if (sheet.getFilter()) sheet.getFilter().remove();
  sheet.clearContents();
  const total = rows.length + 1;
  if (sheet.getMaxRows() < total) sheet.insertRowsAfter(sheet.getMaxRows(), total - sheet.getMaxRows());
  sheet.getRange(1, 1, total, COLUMNS.length).setValues([COLUMNS].concat(rows)).setWrap(true).setVerticalAlignment('top');
  sheet.getRange(1, 1, 1, COLUMNS.length).setFontWeight('bold');
  sheet.setFrozenRows(1);
  WIDTHS.forEach((width, i) => sheet.setColumnWidth(i + 1, width));
  const body = rows.length;
  sheet.getRange(2, 1, body, 9).setBackground('#f1f3f4');
  sheet.getRange(2, 10, body, 4).setBackground('#fff9e0');
  sheet.getRange(2, 1, body, 1).setFontColor('#9aa0a6').setFontSize(8);
  sheet.getRange(2, 12, body, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATES, true).setAllowInvalid(true).build());
  const rule = (text, color) => SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(text).setBackground(color)
    .setRanges([sheet.getRange(2, 12, body, 1)]).build();
  sheet.setConditionalFormatRules([rule('À revoir', '#fce8b2'), rule('Relu', '#c8e6c9'), rule('À traduire', '#fadbd8')]);
  sheet.getRange(1, 1, total, COLUMNS.length).createFilter();
  if (lang === 'EN') sheet.hideColumns(9);
}

function updateArchive(book, rows, live) {
  const ids = Object.keys(rows).filter(id => !live[id]);
  if (!ids.length) return;
  let sheet = book.getSheetByName(ARCHIVE);
  if (!sheet) {
    sheet = book.insertSheet(ARCHIVE);
    sheet.getRange(1, 1, 1, ARCHIVE_COLUMNS.length).setValues([ARCHIVE_COLUMNS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  const known = {};
  sheet.getDataRange().getDisplayValues().slice(1).forEach(row => { known[row[0]] = true; });
  const today = new Date();
  const added = ids.filter(id => !known[id]).map(id => [id, rows[id].fr, rows[id].text, today].map(safe));
  if (added.length) sheet.getRange(sheet.getLastRow() + 1, 1, added.length, ARCHIVE_COLUMNS.length).setValues(added);
}
