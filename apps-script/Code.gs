/**
 * CHEV Handballdag & Chrëschtfeier 2026 – Umeldung
 * Google Apps Script, gebonnen un e Google Sheet.
 *
 * GET               -> Lëscht vun dem, wat matbruecht gëtt (ouni Nimm, ouni E-Mail)
 * GET  ?id=…        -> eng Umeldung (fir d'Ofmeldungssäit)
 * POST {…}          -> nei Umeldung (name, team, kategorie, item, email)
 * POST {action:'cancel', id} -> Ofmeldung
 *
 * All Mail un den Admin kritt d'aktuell Lëscht als PDF an Excel mat.
 */

const CONFIG = {
  SHEET_NAME: 'Umeldungen',
  ADMIN_EMAIL: 'dirkes@yahoo.com',   // TEST – spéider op manifestations@chev.lu ëmstellen
  REPLY_TO: 'dirkes@yahoo.com',      // TEST – spéider op manifestations@chev.lu ëmstellen
  SITE_URL: 'https://chev-diekirch.github.io/chreschtfeier-2026/',
  DEADLINE: '2026-12-15T23:59:59+01:00',     // no dësem Zäitpunkt ass d'Umeldung zou
  KATEGORIEN: ['Snack', 'Zalot', 'Dessert', 'Näischt'],
  EVENT_TITEL: 'CHEV Handballdag & Chrëschtfeier',
  EVENT_DATUM: 'Samschdeg, 19. Dezember 2026',
  EVENT_PLAZ: 'Rout Hal, Diekirch',
  TZ: 'Europe/Luxembourg'
};

const HEADERS = ['Zäitstempel', 'Numm', 'Equipe', 'Kategorie', 'Wat', 'E-Mail', 'Status', 'ID'];
const COL = { TS: 1, NAME: 2, TEAM: 3, KAT: 4, ITEM: 5, EMAIL: 6, STATUS: 7, ID: 8 };
const OFGEMELLT = 'ofgemellt';
const LIST_SHEET = 'Lëscht';

/** Eemol manuell ausféieren (an no all Code-Update nach eng Kéier): Tabell + Berechtegungen. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = getSheet_();
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold').setBackground('#2a4996').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  sh.getRange('A:A').setNumberFormat('dd.MM.yyyy HH:mm');
  [140, 180, 110, 90, 200, 200, 150, 90].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.hideColumns(COL.ID);
  writeListSheet_();
  ss.getSheets().forEach(s => {
    if (s.getName() !== CONFIG.SHEET_NAME && s.getName() !== LIST_SHEET && s.getLastRow() === 0) ss.deleteSheet(s);
  });
  // Berechtegung fir de PDF/Excel-Export ufroen
  DriveApp.getFileById(ss.getId()).getName();
  UrlFetchApp.getRequest(CONFIG.SITE_URL);
}

function doGet(e) {
  const id = e && e.parameter && e.parameter.id;
  if (id) {
    const f = findById_(id);
    if (!f) return json_({ ok: false, error: 'Umeldung net fonnt' });
    const r = f.row;
    return json_({ ok: true, entry: {
      name: String(r[COL.NAME - 1]), team: String(r[COL.TEAM - 1]),
      kategorie: String(r[COL.KAT - 1]), item: String(r[COL.ITEM - 1]),
      cancelled: String(r[COL.STATUS - 1]).indexOf(OFGEMELLT) === 0
    }});
  }
  return json_({ ok: true, closed: isClosed_(), entries: publicEntries_() });
}

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    if (d.action === 'cancel') return cancel_(d.id);
    return register_(d);
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

/* ---------- Umeldung ---------- */

function register_(d) {
  if (isClosed_()) return json_({ ok: false, error: "D'Umeldung ass ofgeschloss" });

  const name = clean_(d.name, 80);
  const team = clean_(d.team, 40);
  const kategorie = clean_(d.kategorie, 20);
  const item = kategorieNeedsItem_(kategorie) ? clean_(d.item, 60) : '';
  const email = clean_(d.email, 100);

  if (!name || !team) return json_({ ok: false, error: 'Numm an Equipe feelen' });
  if (CONFIG.KATEGORIEN.indexOf(kategorie) === -1) return json_({ ok: false, error: 'Ongülteg Kategorie' });
  if (kategorieNeedsItem_(kategorie) && !item) return json_({ ok: false, error: '"Wat genee" feelt' });
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return json_({ ok: false, error: email ? 'Ongülteg E-Mail' : 'E-Mail feelt' });

  const id = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const rows = allRows_();
    const dup = rows.some(r => norm_(r[COL.NAME - 1]) === norm_(name) && norm_(r[COL.TEAM - 1]) === norm_(team) && !isCancelled_(r));
    if (dup) return json_({ ok: false, error: name + ' ass schonn ugemellt' });
    getSheet_().appendRow([new Date(), name, team, kategorie, item, email, '', id]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  const r = { name, team, kategorie, item, email, id };
  if (email) sendConfirmation_(r);
  sendAdmin_('Nei Umeldung Chrëschtfeier: ' + name + ' (' + team + ')', details_(r) + 'E-Mail: ' + (email || '–') + '\n');
  return json_({ ok: true, entries: publicEntries_() });
}

/* ---------- Ofmeldung ---------- */

function cancel_(id) {
  id = clean_(id, 40);
  if (!id) return json_({ ok: false, error: 'ID feelt' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let r;
  try {
    const f = findById_(id);
    if (!f) return json_({ ok: false, error: 'Umeldung net fonnt' });
    if (isCancelled_(f.row)) return json_({ ok: false, error: 'Dës Umeldung ass schonn ofgemellt' });
    const stamp = Utilities.formatDate(new Date(), CONFIG.TZ, 'dd.MM.yyyy HH:mm');
    getSheet_().getRange(f.index, COL.STATUS).setValue(OFGEMELLT + ' (' + stamp + ')');
    SpreadsheetApp.flush();
    r = { name: String(f.row[COL.NAME - 1]), team: String(f.row[COL.TEAM - 1]), kategorie: String(f.row[COL.KAT - 1]),
          item: String(f.row[COL.ITEM - 1]), email: String(f.row[COL.EMAIL - 1]) };
  } finally {
    lock.releaseLock();
  }

  if (r.email) {
    MailApp.sendEmail({
      to: r.email, replyTo: CONFIG.REPLY_TO, name: 'CHEV Handball Diekirch',
      subject: 'Ofmeldung: ' + CONFIG.EVENT_TITEL,
      body: 'Moien ' + r.name + ',\n\n' +
        'deng Umeldung fir den ' + CONFIG.EVENT_TITEL + ' ass ofgemellt.\n\n' +
        'Fir dech nees unzemellen: ' + CONFIG.SITE_URL + '\n\n' +
        'CHEV Handball Diekirch'
    });
  }
  sendAdmin_('Ofmeldung Chrëschtfeier: ' + r.name + ' (' + r.team + ')', 'OFGEMELLT\n' + details_(r));
  return json_({ ok: true });
}

/* ---------- Mailen ---------- */

function details_(r) {
  return 'Numm: ' + r.name + '\n' +
    'Equipe: ' + r.team + '\n' +
    'Bréngt mat: ' + (r.item ? r.kategorie + ' – ' + r.item : 'näischt') + '\n';
}

function sendConfirmation_(r) {
  MailApp.sendEmail({
    to: r.email,
    replyTo: CONFIG.REPLY_TO,
    name: 'CHEV Handball Diekirch',
    subject: 'Bestätegung: ' + CONFIG.EVENT_TITEL,
    body:
      'Moien ' + r.name + ',\n\n' +
      'merci fir deng Umeldung fir den ' + CONFIG.EVENT_TITEL + '.\n\n' +
      details_(r) + '\n' +
      CONFIG.EVENT_DATUM + ' · ' + CONFIG.EVENT_PLAZ + '\n' +
      '15:00 Auer – U15 Jongen: CHEV – HC Standard\n' +
      '18:00 Auer – U17-Nationalekipp Lëtzebuerg – Guinea\n' +
      '20:15 Auer – 1. Härenekipp: CHEV – Red Boys Déifferdeng\n' +
      'Am Laf vum Nomëtteg an Owend: Chrëschtfeier fir eis Spiller/innen a Memberen\n' +
      'Et gëtt eng Portioun Chili con Carne oder Chili sin Carne.\n\n' +
      'Du kanns net kommen? Hei kanns de dech ofmellen:\n' +
      CONFIG.SITE_URL + '?ofmellen=' + r.id + '\n\n' +
      'Bei Froen äntwer einfach op dës Mail.\n\n' +
      'Bis geschwënn!\nCHEV Handball Diekirch'
  });
}

/** Mail un den Admin, mat der aktueller Lëscht als PDF an Excel. */
function sendAdmin_(subject, body) {
  const counts = summary_();
  const mail = {
    to: CONFIG.ADMIN_EMAIL,
    name: 'CHEV Umeldung',
    subject: subject,
    body: body + '\n' + counts + '\nAm Unhang: aktuell Lëscht als PDF an Excel.\n'
  };
  try {
    mail.attachments = exportBlobs_();
  } catch (err) {
    mail.body += '\n(Export net méiglech: ' + err + ')\n';
  }
  MailApp.sendEmail(mail);
}

function stats_() {
  const all = allRows_();
  const active = all.filter(r => !isCancelled_(r));
  const c = k => active.filter(r => String(r[COL.KAT - 1]) === k).length;
  return { total: active.length, snack: c('Snack'), zalot: c('Zalot'), dessert: c('Dessert'),
           naischt: c('Näischt'), ofgemellt: all.length - active.length, active: active };
}

function summary_() {
  const s = stats_();
  return 'Ugemellt: ' + s.total + ' Persounen\n' +
    '  Snack: ' + s.snack + ' · Zalot: ' + s.zalot + ' · Dessert: ' + s.dessert + ' · Näischt: ' + s.naischt + '\n' +
    (s.ofgemellt ? 'Ofgemellt: ' + s.ofgemellt + '\n' : '');
}

/** Schreift d'Blat „Lëscht“ (Iwwersiicht + aktiv Umeldungen) – dat gëtt als PDF/Excel geschéckt. */
function writeListSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(LIST_SHEET) || ss.insertSheet(LIST_SHEET, 0);
  const s = stats_();
  sh.clear();
  const stand = Utilities.formatDate(new Date(), CONFIG.TZ, 'dd.MM.yyyy HH:mm');
  const head = [
    [CONFIG.EVENT_TITEL + ' – Umeldungen', '', '', '', ''],
    [CONFIG.EVENT_DATUM + ' · ' + CONFIG.EVENT_PLAZ, '', '', '', ''],
    ['Stand: ' + stand, '', '', '', ''],
    ['', '', '', '', ''],
    ['Ugemellt', s.total, '', '', ''],
    ['Snack', s.snack, '', '', ''],
    ['Zalot', s.zalot, '', '', ''],
    ['Dessert', s.dessert, '', '', ''],
    ['Näischt', s.naischt, '', '', ''],
    ['Ofgemellt', s.ofgemellt, '', '', ''],
    ['', '', '', '', ''],
    ['Nr.', 'Numm', 'Equipe', 'Bréngt mat', 'Wat']
  ];
  sh.getRange(1, 1, head.length, 5).setValues(head);
  const rows = s.active
    .slice()
    .sort((a, b) => String(a[COL.TEAM - 1]).localeCompare(String(b[COL.TEAM - 1])) || String(a[COL.NAME - 1]).localeCompare(String(b[COL.NAME - 1])))
    .map((r, i) => [i + 1, r[COL.NAME - 1], r[COL.TEAM - 1], r[COL.KAT - 1], r[COL.ITEM - 1]]);
  if (rows.length) sh.getRange(head.length + 1, 1, rows.length, 5).setValues(rows);

  sh.getRange(1, 1).setFontSize(14).setFontWeight('bold').setFontColor('#2a4996');
  sh.getRange(2, 1, 2, 1).setFontColor('#5d6687');
  sh.getRange(5, 1, 1, 2).setFontWeight('bold').setFontSize(12);
  sh.getRange(5, 1, 6, 2).setBackground('#fbf5df');
  sh.getRange(5, 2, 6, 1).setHorizontalAlignment('left');
  sh.getRange(head.length, 1, 1, 5).setFontWeight('bold').setBackground('#2a4996').setFontColor('#ffffff');
  if (rows.length) sh.getRange(head.length + 1, 1, rows.length, 1).setHorizontalAlignment('left');
  [50, 200, 120, 100, 220].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  return sh;
}

function exportBlobs_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = writeListSheet_();
  SpreadsheetApp.flush();
  const base = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?gid=' + sh.getSheetId();
  const opt = { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true };
  const stamp = Utilities.formatDate(new Date(), CONFIG.TZ, 'yyyy-MM-dd_HH-mm');
  const name = 'Umeldungen_Chreschtfeier_' + stamp;

  const pdfRes = UrlFetchApp.fetch(base + '&format=pdf&size=A4&portrait=true&fitw=true&gridlines=false' +
    '&sheetnames=false&printtitle=false&pagenum=CENTER&fzr=true&top_margin=0.5&bottom_margin=0.5&left_margin=0.5&right_margin=0.5', opt);
  const xlsRes = UrlFetchApp.fetch(base + '&format=xlsx', opt);
  if (pdfRes.getResponseCode() !== 200 || xlsRes.getResponseCode() !== 200) {
    throw new Error('HTTP ' + pdfRes.getResponseCode() + '/' + xlsRes.getResponseCode());
  }
  return [
    pdfRes.getBlob().setName(name + '.pdf'),
    xlsRes.getBlob().setName(name + '.xlsx')
  ];
}

/* ---------- Hëllefsfunktiounen ---------- */

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(CONFIG.SHEET_NAME) || ss.insertSheet(CONFIG.SHEET_NAME);
}

function allRows_() {
  const sh = getSheet_();
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.length).getValues().filter(r => r[COL.NAME - 1]);
}

function findById_(id) {
  const sh = getSheet_();
  if (sh.getLastRow() < 2) return null;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.length).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][COL.ID - 1]) === String(id)) return { index: i + 2, row: rows[i] };
  }
  return null;
}

function isCancelled_(r) {
  return String(r[COL.STATUS - 1]).indexOf(OFGEMELLT) === 0;
}

function publicEntries_() {
  return allRows_()
    .filter(r => !isCancelled_(r))
    .map(r => ({ team: String(r[COL.TEAM - 1]), kategorie: String(r[COL.KAT - 1]), item: String(r[COL.ITEM - 1]) }));
}

function kategorieNeedsItem_(k) {
  return String(k || '').trim() !== 'Näischt';
}

function isClosed_() {
  return new Date() > new Date(CONFIG.DEADLINE);
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, max);
}

function norm_(v) {
  return String(v).toLowerCase().replace(/\s+/g, ' ').trim();
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
