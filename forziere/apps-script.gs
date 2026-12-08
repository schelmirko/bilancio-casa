/**
 * Il Forziere della Corona di Ghiaccio — archivio nel foglio Google (da incollare in Estensioni → Apps Script del foglio NUOVO).
 * 1. Cambia PAROLA qui sotto con una parola segreta tua (non condividerla con nessuno).
 * 2. Distribuisci → Nuova distribuzione → Applicazione web: Esegui come "Me", Chi può accedere "Chiunque".
 * 3. Copia l'indirizzo che finisce con /exec e incollalo nell'app insieme alla parola segreta.
 * Schede usate: "Dati" (una riga per documento: percorso, aggiornato, pezzi di JSON) e "Notifiche" (data/ora, app, testo).
 */
const PAROLA = 'CAMBIAMI';
const PEZZO = 45000; // una cella tiene al massimo 50.000 caratteri

function foglio_(nome, intest) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(nome);
  if (!sh) { sh = ss.insertSheet(nome); sh.appendRow(intest); }
  return sh;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet(e) {
  const p = e.parameter || {};
  if (p.k !== PAROLA) return out_({ ok: false, err: 'chiave' });
  if (p.op !== 'load') return out_({ ok: false, err: 'operazione sconosciuta' });
  const dati = {};
  const v = foglio_('Dati', ['percorso', 'aggiornato', 'json']).getDataRange().getValues();
  for (let r = 1; r < v.length; r++) {
    const path = String(v[r][0] || ''); if (!path) continue;
    const txt = v[r].slice(2).join('');
    try { dati[path] = JSON.parse(txt); } catch (err) {}
  }
  const n = foglio_('Notifiche', ['ricevuta', 'app', 'testo']).getDataRange().getValues().slice(1)
    .map(r => [r[0] instanceof Date ? Utilities.formatDate(r[0], 'Europe/Rome', 'yyyy-MM-dd HH:mm') : String(r[0]), String(r[1] || ''), String(r[2] || '')]);
  return out_({ ok: true, dati: dati, notifiche: n });
}

function doPost(e) {
  let b = {};
  try { b = JSON.parse(e.postData.contents); } catch (err) { b = e.parameter || {}; }
  if (b.k !== PAROLA) return out_({ ok: false, err: 'chiave' });
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (b.op === 'set') {
      const sh = foglio_('Dati', ['percorso', 'aggiornato', 'json']);
      const txt = JSON.stringify(b.data), pezzi = [];
      for (let i = 0; i < txt.length; i += PEZZO) pezzi.push(txt.slice(i, i + PEZZO));
      const col = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues().map(r => String(r[0]));
      let r = col.indexOf(b.path) + 1;
      if (!r) r = sh.getLastRow() + 1;
      sh.getRange(r, 1, 1, Math.max(sh.getLastColumn(), 3)).clearContent();
      sh.getRange(r, 1, 1, 2 + pezzi.length).setValues([[b.path, new Date()].concat(pezzi)]);
      return out_({ ok: true });
    }
    if (b.op === 'notif') { // per MacroDroid: {k, op:'notif', app, testo}
      foglio_('Notifiche', ['ricevuta', 'app', 'testo']).appendRow([new Date(), b.app || '', b.testo || '']);
      return out_({ ok: true });
    }
    return out_({ ok: false, err: 'operazione sconosciuta' });
  } finally { lock.releaseLock(); }
}

/* ===== Mail Nexi "Operazione autorizzata" → scheda Notifiche =====
 * Una volta sola: scegli "attivaNexi" nel menu delle funzioni in alto e premi Esegui, poi autorizza (Google chiede di leggere la posta).
 * Da lì lo script controlla la Gmail ogni 5 minuti e porta nel Forziere solo le mail nuove (si ricorda quelle già lette).
 * La prima volta parte dalle mail di oggi in poi. */
const NEXI_CERCA = 'from:nexi_informa@nexi.it newer_than:3d';

function attivaNexi() {
  disattivaNexi();
  const pr = PropertiesService.getScriptProperties();
  if (!pr.getProperty('nexiDa')) pr.setProperty('nexiDa', String(new Date(new Date().setHours(0, 0, 0, 0)).getTime()));
  ScriptApp.newTrigger('leggiNexi').timeBased().everyMinutes(5).create();
  leggiNexi();
}
function disattivaNexi() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'leggiNexi').forEach(t => ScriptApp.deleteTrigger(t));
}
function leggiNexi() {
  const pr = PropertiesService.getScriptProperties();
  const da = Number(pr.getProperty('nexiDa') || 0);
  let visti = []; try { visti = JSON.parse(pr.getProperty('nexiVisti') || '[]'); } catch (e) {}
  const nuove = [];
  for (const th of GmailApp.search(NEXI_CERCA, 0, 50)) {
    for (const m of th.getMessages()) {
      const id = m.getId();
      if (visti.indexOf(id) >= 0 || m.getDate().getTime() < da) continue;
      visti.push(id);
      if (!/autorizzat/i.test(m.getSubject() + ' ' + m.getPlainBody())) continue;
      const corpo = m.getPlainBody() || '';
      const prendi = k => { const r = corpo.match(new RegExp(k + '\\s*:\\s*([^\\n\\r]+)', 'i')); return r ? r[1].trim() : ''; };
      const imp = prendi('IMPORTO'); if (!imp) continue;
      nuove.push([m.getDate(), 'Nexi (mail)', 'DATA: ' + prendi('DATA') + '\nPRESSO: ' + prendi('PRESSO') + '\nIMPORTO: ' + imp]);
    }
  }
  if (nuove.length) {
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try { const sh = foglio_('Notifiche', ['ricevuta', 'app', 'testo']); nuove.sort((a, b) => a[0] - b[0]).forEach(r => sh.appendRow(r)); }
    finally { lock.releaseLock(); }
  }
  pr.setProperty('nexiVisti', JSON.stringify(visti.slice(-300)));
}
