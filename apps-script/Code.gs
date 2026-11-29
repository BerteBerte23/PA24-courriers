// Backend des dossiers PA24 — à coller dans un projet Apps Script de la boîte Gmail du pôle.
const CFG = {
  CODE: 'CHANGER-CE-CODE',   // code d'accès partagé
  TEMPLATE_ID: '',           // Google Doc modèle (marqueurs {{DATE}} {{DEST}} {{REFS}} {{CORPS}} {{SIGN1}} {{SIGN2}})
  FOLDER_ID: '',             // dossier Drive d'archivage des PDF
  SHEET_ID: '',              // Google Sheet (les onglets Dossiers et Journal sont créés automatiquement)
  TO_BUREAU: '',             // adresse du bureau du Pôle (validation)
  TO_SECRETAIRE: '',         // adresse de la secrétaire administrative du District
  SAISON: '2025/2026',
  FIREBASE_PROJECT: '',      // ID du projet Firebase (réglages : membres du bureau, secrétaire, mode d'envoi)
  NOTION_DB: '',             // ID de la base Notion des arbitres (le jeton va dans Propriétés du script : NOTION_TOKEN)
  NOTION_MAP: { nom: ['nom', 'name', 'arbitre'], email: ['email', 'e-mail', 'mail', 'courriel'], club: ['club'], civ: ['civilité', 'civilite', 'genre'], fonc: ['fonction', 'catégorie', 'categorie', 'niveau'] }
};

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.code !== CFG.CODE) return out({ ok: false, error: 'Code incorrect' });
    lock.waitLock(20000);
    if (d.action === 'list') return out({ ok: true, items: sh('Dossiers').getDataRange().getValues().filter(r => r[0]).map(r => JSON.parse(r[1])) });
    if (d.action === 'save') { store(d.item); return out({ ok: true }); }
    if (d.action === 'valid') return out({ ok: true, item: valid(d.item, d.pay), mode: settings().mode });
    if (d.action === 'getSettings') return out({ ok: true, settings: settings() });
    if (d.action === 'setSettings') { setSettings(d.settings); return out({ ok: true }); }
    if (d.action === 'arbitre') return out({ ok: true, items: arbitre(d.q) });
    if (d.action === 'draftInfo') { const st = settings(); return out({ ok: true, link: mail(st, d.to, bureauMails(st), d.subject, d.body), mode: st.mode }); }
    if (d.action === 'secretaire') return out({ ok: true, item: secretaire(d.id), mode: settings().mode });
    return out({ ok: false, error: 'Action inconnue' });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function sh(name) {
  const ss = SpreadsheetApp.openById(CFG.SHEET_ID);
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    if (name === 'Journal') s.appendRow(['Date', 'Réf', 'Objet', 'Destinataire', 'Copie', 'Décision', 'PDF']);
  }
  return s;
}

function store(it) {
  const s = sh('Dossiers'), v = s.getDataRange().getValues();
  for (let i = 0; i < v.length; i++) if (v[i][0] === it.id) { s.getRange(i + 1, 2).setValue(JSON.stringify(it)); return; }
  s.appendRow([it.id, JSON.stringify(it)]);
}

function get(id) {
  const r = sh('Dossiers').getDataRange().getValues().filter(x => x[0] === id)[0];
  if (!r) throw new Error('Dossier introuvable');
  return JSON.parse(r[1]);
}

// Étape 3 -> 4 : attribue la référence, fabrique le PDF, l'envoie au bureau pour validation.
function valid(it, p) {
  const journal = sh('Journal');
  const isNew = !it.ref;
  const ref = it.ref || 'PA24-' + CFG.SAISON + '-' + ('0' + journal.getLastRow()).slice(-2);
  const refs = ['Nos réfs : ' + ref, 'Objet : ' + p.obj];
  if (p.copie) refs.push(p.copie);

  const folder = DriveApp.getFolderById(CFG.FOLDER_ID);
  const copy = DriveApp.getFileById(CFG.TEMPLATE_ID).makeCopy(ref, folder);
  const doc = DocumentApp.openById(copy.getId());
  const body = doc.getBody();
  const rep = (k, v) => body.replaceText('\\{\\{' + k + '\\}\\}', v);
  rep('DATE', p.date);
  rep('DEST', p.dest.join('\n'));
  rep('REFS', refs.join('\n'));
  rep('SIGN1', p.sigs[0][0] + ',\n' + p.sigs[0][1]);
  rep('SIGN2', p.sigs[1][0] + ',\n' + p.sigs[1][1]);
  const holder = body.findText('\\{\\{CORPS\\}\\}').getElement().getParent();
  let idx = body.getChildIndex(holder);
  p.body.split(/\n\s*\n/).map(s => s.trim()).filter(Boolean).forEach(t => {
    const bold = t.indexOf('**') === 0;
    body.insertParagraph(idx++, bold ? t.slice(2).trim() : t)
      .setBold(bold).setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY).setSpacingAfter(8);
  });
  body.removeChild(holder);
  doc.saveAndClose();

  const pdf = copy.getAs('application/pdf').setName(ref + '.pdf');
  if (it.fileId) { try { DriveApp.getFileById(it.fileId).setTrashed(true); } catch (x) {} }
  const file = folder.createFile(pdf);
  copy.setTrashed(true);

  const st = settings();
  const draftB = mail(st, bureauMails(st), '', '[PA24] À valider – ' + ref + ' – ' + p.obj + ' – ' + it.nom,
    'Bonjour,\n\nVoici le projet de courrier ' + ref + ' (' + p.obj + ') concernant ' + it.nom + '.\nDécision : ' + p.resume +
    '\n\nMerci de valider la teneur du courrier ou de faire vos retours.\n\nCordialement,\nPôle Arbitrage 24',
    [pdf]);

  if (isNew) journal.appendRow([new Date(), ref, p.obj, it.nom, p.copie || '', p.resume, file.getUrl()]);
  it.draftBureau = draftB; it.ref = ref; it.fileId = file.getId(); it.pdf = file.getUrl(); it.step = 4; it.maj = Date.now();
  store(it);
  return it;
}

// Étape 4 -> 5 : envoie le PDF validé à la secrétaire du District pour envoi à l'arbitre et au club.
function secretaire(id) {
  const it = get(id);
  const pdf = DriveApp.getFileById(it.fileId).getAs('application/pdf');
  const st = settings();
  it.draftSec = mail(st, st.secretaire, bureauMails(st), '[PA24] Courrier à envoyer – ' + it.ref + ' – ' + it.nom,
    'Bonjour,\n\nLe courrier ' + it.ref + ' a été validé par le Pôle Arbitrage. Merci de l\'envoyer à :\n' +
    '- ' + it.nom + (it.email ? ' (' + it.email + ')' : '') + '\n' +
    (it.copie ? '- et au club : ' + it.copie.replace(/^Copie au club /, '') + '\n' : '') +
    '\nCordialement,\nPôle Arbitrage 24',
    [pdf]);
  it.step = 5; it.maj = Date.now();
  store(it);
  return it;
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// À exécuter une fois à la main pour accorder les autorisations Drive/Docs/Gmail/Sheets.
function autoriser() {
  DriveApp.getRootFolder(); GmailApp.getInboxUnreadCount(); sh('Dossiers'); sh('Journal');
  DocumentApp.openById(CFG.TEMPLATE_ID);
}

// ---------- Réglages (Firestore, document reglages/pa24) ----------
const fsUrl = () => 'https://firestore.googleapis.com/v1/projects/' + CFG.FIREBASE_PROJECT + '/databases/(default)/documents/reglages/pa24';
const fsHead = () => ({ Authorization: 'Bearer ' + ScriptApp.getOAuthToken() });
const toFs = v => Array.isArray(v) ? { arrayValue: { values: v.map(toFs) } }
  : (v && typeof v === 'object') ? { mapValue: { fields: Object.keys(v).reduce((o, k) => (o[k] = toFs(v[k]), o), {}) } }
  : { stringValue: String(v == null ? '' : v) };
const fromFs = f => 'stringValue' in f ? f.stringValue : 'arrayValue' in f ? (f.arrayValue.values || []).map(fromFs)
  : 'mapValue' in f ? Object.keys(f.mapValue.fields || {}).reduce((o, k) => (o[k] = fromFs(f.mapValue.fields[k]), o), {}) : '';

function settings() {
  const def = { bureau: CFG.TO_BUREAU ? [{ nom: 'Bureau', email: CFG.TO_BUREAU }] : [], secretaire: CFG.TO_SECRETAIRE, mode: 'brouillon' };
  if (!CFG.FIREBASE_PROJECT) return def;
  const r = UrlFetchApp.fetch(fsUrl(), { headers: fsHead(), muteHttpExceptions: true });
  if (r.getResponseCode() === 404) return def;
  if (r.getResponseCode() !== 200) throw new Error('Firestore : ' + r.getContentText().slice(0, 150));
  const f = JSON.parse(r.getContentText()).fields || {}, o = {};
  Object.keys(f).forEach(k => o[k] = fromFs(f[k]));
  return Object.assign(def, o);
}

function setSettings(s) {
  if (!CFG.FIREBASE_PROJECT) throw new Error('Firestore non configuré (FIREBASE_PROJECT)');
  const fields = {};
  ['bureau', 'secretaire', 'mode'].forEach(k => fields[k] = toFs(s[k]));
  const r = UrlFetchApp.fetch(fsUrl() + '?updateMask.fieldPaths=bureau&updateMask.fieldPaths=secretaire&updateMask.fieldPaths=mode',
    { method: 'patch', contentType: 'application/json', headers: fsHead(), payload: JSON.stringify({ fields: fields }), muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error('Firestore : ' + r.getContentText().slice(0, 150));
}

const bureauMails = st => st.bureau.map(m => m.email).filter(Boolean).join(',');

// Brouillon Gmail (le mail est prêt, il reste à cliquer sur Envoyer) ou envoi direct selon le réglage.
function mail(st, to, cc, subject, body, atts) {
  if (!to) throw new Error('Aucun destinataire : renseignez les adresses dans Paramètres');
  const o = { name: 'Pôle Arbitrage 24' };
  if (cc) o.cc = cc;
  if (atts && atts.length) o.attachments = atts;
  if (st.mode === 'envoi') { GmailApp.sendEmail(to, subject, body, o); return ''; }
  return 'https://mail.google.com/mail/u/0/#drafts?compose=' + GmailApp.createDraft(to, subject, body, o).getMessageId();
}

// ---------- Base Notion des arbitres ----------
function notionAll() {
  const tok = PropertiesService.getScriptProperties().getProperty('NOTION_TOKEN');
  if (!tok || !CFG.NOTION_DB) throw new Error('Base Notion non configurée (NOTION_DB et NOTION_TOKEN)');
  let res = [], cursor;
  for (let i = 0; i < 5; i++) {
    const r = UrlFetchApp.fetch('https://api.notion.com/v1/databases/' + CFG.NOTION_DB + '/query', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + tok, 'Notion-Version': '2022-06-28' },
      payload: JSON.stringify(cursor ? { page_size: 100, start_cursor: cursor } : { page_size: 100 })
    });
    const j = JSON.parse(r.getContentText());
    if (j.object === 'error') throw new Error('Notion : ' + j.message);
    res = res.concat(j.results);
    if (!j.has_more) break;
    cursor = j.next_cursor;
  }
  return res;
}

function flat(p) {
  const t = p.type, txt = a => (a || []).map(x => x.plain_text).join('');
  if (t === 'title') return txt(p.title);
  if (t === 'rich_text') return txt(p.rich_text);
  if (t === 'select') return p.select ? p.select.name : '';
  if (t === 'multi_select') return p.multi_select.map(x => x.name).join(', ');
  if (t === 'formula') return (p.formula && p.formula.string) || '';
  if (['email', 'phone_number', 'url', 'number'].indexOf(t) >= 0) return p[t] == null ? '' : String(p[t]);
  return '';
}

function arbitre(q) {
  const norm = x => String(x).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  const words = norm(q).split(/\s+/).filter(Boolean);
  const pick = (f, names) => { const k = Object.keys(f).filter(x => names.indexOf(norm(x)) >= 0 || names.indexOf(x.toLowerCase()) >= 0)[0]; return k ? f[k] : ''; };
  return notionAll().map(pg => {
    const f = {}; let title = '';
    Object.keys(pg.properties).forEach(k => { f[k] = flat(pg.properties[k]); if (pg.properties[k].type === 'title') title = f[k]; });
    const M = CFG.NOTION_MAP;
    return { nom: pick(f, M.nom) || title, email: pick(f, M.email), club: pick(f, M.club), civ: pick(f, M.civ), fonc: pick(f, M.fonc), _txt: norm(Object.keys(f).map(k => f[k]).join(' ')) };
  }).filter(a => words.every(w => a._txt.indexOf(w) >= 0)).slice(0, 8).map(a => { delete a._txt; return a; });
}
