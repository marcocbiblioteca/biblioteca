/**
 * Biblioteca di casa – archivio condiviso su Foglio Google
 * Incollare in Estensioni → Apps Script del Foglio, eseguire setup() una volta,
 * poi pubblicare come App web (Esegui come: Me · Chi può accedere: Chiunque).
 */

const FOGLIO = 'Libri';
const COLONNE = ['id','isbn','titolo','autori','editore','anno','dewey','deweyDesc','deweyFonte',
  'piano','stanza','scaffale','posizione','proprietario','note','photoId','etichettaAt','createdAt','updatedAt'];
const NUMERICI = ['etichettaAt','createdAt','updatedAt'];

/** Da eseguire una volta dall'editor: crea foglio, cartella foto e chiave. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(FOGLIO) || ss.insertSheet(FOGLIO);
  sh.getRange(1, 1, sh.getMaxRows(), COLONNE.length).setNumberFormat('@');
  sh.getRange(1, 1, 1, COLONNE.length).setValues([COLONNE]).setFontWeight('bold');
  sh.setFrozenRows(1);
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('CHIAVE')) p.setProperty('CHIAVE', Utilities.getUuid().replace(/-/g, '').slice(0, 12));
  if (!p.getProperty('CARTELLA_FOTO')) p.setProperty('CARTELLA_FOTO', DriveApp.createFolder('Biblioteca di casa – foto').getId());
  if (!p.getProperty('GEMINI_MODEL')) p.setProperty('GEMINI_MODEL', 'gemini-2.5-flash');
  Logger.log('CHIAVE DELLA BIBLIOTECA: ' + p.getProperty('CHIAVE'));
}

function doGet() { return out({ ok: true, msg: 'Biblioteca di casa: servizio attivo.' }); }

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const p = PropertiesService.getScriptProperties();
    if (!req.key || req.key !== p.getProperty('CHIAVE')) return out({ ok: false, error: 'Chiave non valida' });
    switch (req.op) {
      case 'list':   return out({ ok: true, books: elenco() });
      case 'save':   return out({ ok: true, book: salva(req.book) });
      case 'delete': elimina(req.id); return out({ ok: true });
      case 'photo':  return out({ ok: true, id: foto(req.data, req.old) });
      case 'mark':   segna(req.ids, req.at); return out({ ok: true });
      case 'dewey':  return out(Object.assign({ ok: true }, dewey(req.book)));
      default:       return out({ ok: false, error: 'Operazione sconosciuta' });
    }
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  }
}

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function foglio() { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(FOGLIO); }

function elenco() {
  const v = foglio().getDataRange().getValues();
  const books = [];
  for (let r = 1; r < v.length; r++) {
    if (!v[r][0]) continue;
    const b = {};
    COLONNE.forEach((c, i) => b[c] = NUMERICI.includes(c) ? Number(v[r][i]) || 0 : String(v[r][i]));
    books.push(b);
  }
  return books;
}

function riga(sh, id) {
  const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (let r = 1; r < ids.length; r++) if (String(ids[r][0]) === id) return r + 1;
  return 0;
}

function salva(book) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = foglio();
    if (!book.id) book.id = Utilities.getUuid();
    const now = Date.now();
    const n = riga(sh, book.id);
    if (!n && !book.createdAt) book.createdAt = now;
    book.updatedAt = now;
    const vals = [COLONNE.map(c => book[c] === undefined || book[c] === null ? '' : String(book[c]))];
    if (n) sh.getRange(n, 1, 1, COLONNE.length).setValues(vals);
    else sh.getRange(sh.getLastRow() + 1, 1, 1, COLONNE.length).setNumberFormat('@').setValues(vals);
    return book;
  } finally { lock.releaseLock(); }
}

function elimina(id) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = foglio(); const n = riga(sh, String(id)); if (!n) return;
    const ph = sh.getRange(n, COLONNE.indexOf('photoId') + 1).getValue();
    if (ph) try { DriveApp.getFileById(ph).setTrashed(true); } catch (e) {}
    sh.deleteRow(n);
  } finally { lock.releaseLock(); }
}

function segna(ids, at) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = foglio(); const col = COLONNE.indexOf('etichettaAt') + 1;
    (ids || []).forEach(id => { const n = riga(sh, String(id)); if (n) sh.getRange(n, col).setValue(String(at || Date.now())); });
  } finally { lock.releaseLock(); }
}

function foto(base64, old) {
  const dir = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('CARTELLA_FOTO'));
  const f = dir.createFile(Utilities.newBlob(Utilities.base64Decode(base64), 'image/jpeg', 'libro-' + Date.now() + '.jpg'));
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  if (old) try { DriveApp.getFileById(old).setTrashed(true); } catch (e) {}
  return f.getId();
}

/** Proposta Dewey tramite Gemini (serve la proprietà GEMINI_API_KEY). */
function dewey(b) {
  const p = PropertiesService.getScriptProperties();
  const key = p.getProperty('GEMINI_API_KEY');
  if (!key) return { dewey: '', error: 'GEMINI_API_KEY non impostata' };
  const prompt = 'Assegna la Classificazione Decimale Dewey (CDD, ed. italiana) a questo libro.\n' +
    'Titolo: ' + (b.titolo || '') + '\nAutori: ' + (b.autori || '') + '\nEditore: ' + (b.editore || '') +
    '\nAnno: ' + (b.anno || '') + '\nISBN: ' + (b.isbn || '') + '\n' +
    'Indica la classe più specifica che puoi sostenere con sicurezza (anche solo a tre cifre). ' +
    'Se non hai elementi sufficienti, restituisci dewey vuoto. ' +
    'Rispondi solo con JSON: {"dewey":"es. 853.914","deweyDesc":"breve descrizione italiana della classe"}';
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + p.getProperty('GEMINI_MODEL') + ':generateContent?key=' + key;
  const res = UrlFetchApp.fetch(url, {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }], generationConfig: { temperature: 0.1, responseMimeType: 'application/json' } })
  });
  if (res.getResponseCode() !== 200) return { dewey: '', error: 'Gemini: ' + res.getResponseCode() };
  const txt = JSON.parse(res.getContentText()).candidates[0].content.parts[0].text;
  const j = JSON.parse(txt);
  const d = String(j.dewey || '').trim().replace(',', '.');
  if (!/^\d{3}(\.\d{1,8})?$/.test(d)) return { dewey: '' };
  return { dewey: d, deweyDesc: String(j.deweyDesc || '').slice(0, 120), deweyFonte: 'proposta' };
}
