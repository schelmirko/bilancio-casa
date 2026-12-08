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
  try { if (typeof Gmail !== 'undefined') leggiNexi(); } catch (err) {} // mail Nexi: solo all'apertura del Forziere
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
 * Solo LETTURA della posta (permesso gmail.readonly, nessun invio) e nessun lavoro in background:
 * il controllo parte solo quando il Forziere si apre e chiede i dati (doGet chiama leggiNexi).
 * Cerca solo le mail di nexi_informa@nexi.it degli ultimi 3 giorni e porta nel foglio quelle mai lette prima.
 * Richiede il servizio avanzato "Gmail API" (Servizi +) e gli oauthScopes nel file appsscript.json. */
const NEXI_CERCA = 'from:nexi_informa@nexi.it newer_than:3d';

function dec_(d) { // il servizio Gmail può dare il testo già come byte oppure come base64 "web-safe"
  try {
    if (Array.isArray(d) || (d && typeof d !== 'string')) return Utilities.newBlob(d).getDataAsString('UTF-8');
    let s = String(d).replace(/-/g, '+').replace(/_/g, '/').replace(/\s/g, '');
    while (s.length % 4) s += '=';
    return Utilities.newBlob(Utilities.base64Decode(s)).getDataAsString('UTF-8');
  } catch (e) { return ''; }
}
function corpo_(part) {
  if (!part) return '';
  if (part.mimeType === 'text/plain' && part.body && part.body.data) return dec_(part.body.data);
  let html = '';
  for (const p of (part.parts || [])) { const t = corpo_(p); if (t && p.mimeType !== 'text/html') return t; if (t) html = t; }
  if (!html && part.mimeType === 'text/html' && part.body && part.body.data) html = dec_(part.body.data);
  return html.replace(/<br\s*\/?>|<\/p>|<\/div>|<\/tr>/gi, '\n').replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&#39;/g, "'").replace(/[ \t]+/g, ' ');
}
function leggiNexi() {
  const pr = PropertiesService.getScriptProperties();
  let da = Number(pr.getProperty('nexiDa') || 0);
  if (!da) { da = new Date(new Date().setHours(0, 0, 0, 0)).getTime(); pr.setProperty('nexiDa', String(da)); }
  let visti = []; try { visti = JSON.parse(pr.getProperty('nexiVisti') || '[]'); } catch (e) {}
  const lista = Gmail.Users.Messages.list('me', { q: NEXI_CERCA, maxResults: 50 }).messages || [];
  const nuove = [];
  for (const x of lista) {
    if (visti.indexOf(x.id) >= 0) continue;
    const m = Gmail.Users.Messages.get('me', x.id, { format: 'full' });
    visti.push(x.id);
    const quando = Number(m.internalDate);
    if (quando < da) continue;
    const ogg = ((m.payload.headers || []).find(h => /^subject$/i.test(h.name)) || {}).value || '';
    const testo = corpo_(m.payload);
    if (!/autorizzat/i.test(ogg + ' ' + testo)) continue;
    const prendi = k => { const r = testo.match(new RegExp(k + '\\s*:\\s*([^\\n\\r]+)', 'i')); return r ? r[1].trim() : ''; };
    const imp = prendi('IMPORTO'); if (!imp) continue;
    nuove.push([new Date(quando), 'Nexi (mail)', 'DATA: ' + prendi('DATA') + '\nPRESSO: ' + prendi('PRESSO') + '\nIMPORTO: ' + imp]);
  }
  if (nuove.length) { const sh = foglio_('Notifiche', ['ricevuta', 'app', 'testo']); nuove.sort((a, b) => a[0] - b[0]).forEach(r => sh.appendRow(r)); }
  pr.setProperty('nexiVisti', JSON.stringify(visti.slice(-300)));
}
