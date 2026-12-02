/**
 * CHEV Handballdag & Chrëschtfeier 2026 – Umeldung
 * Google Apps Script, gebonnen un e Google Sheet.
 *
 * GET  -> Lëscht vun dem, wat matbruecht gëtt (ouni Nimm, ouni E-Mail)
 * POST -> nei Umeldung (JSON: name, team, kategorie, item, email)
 */

const CONFIG = {
  SHEET_NAME: 'Umeldungen',
  ADMIN_EMAIL: 'dirkes@yahoo.com',  // TEST – spéider op déi definitiv Adress ëmstellen
  REPLY_TO: 'dirkes@yahoo.com',  // TEST – spéider op déi definitiv Adress ëmstellen
  DEADLINE: '2026-12-15T23:59:59+01:00',     // no dësem Zäitpunkt ass d'Umeldung zou
  KATEGORIEN: ['Snack', 'Zalot', 'Dessert', 'Näischt'],
  EVENT_TITEL: 'CHEV Handballdag & Chrëschtfeier',
  EVENT_DATUM: 'Samschdeg, 19. Dezember 2026',
  EVENT_PLAZ: 'Rout Hal, Diekirch'
};

const HEADERS = ['Zäitstempel', 'Numm', 'Equipe', 'Kategorie', 'Wat', 'E-Mail'];

/** Eemol manuell ausféieren: leet d'Tabell mat Iwwerschrëften un. */
function setup() {
  const sh = getSheet_();
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  sh.setFrozenRows(1);
}

function doGet() {
  return json_({ ok: true, closed: isClosed_(), entries: publicEntries_() });
}

function doPost(e) {
  try {
    if (isClosed_()) return json_({ ok: false, error: "D'Umeldung ass ofgeschloss" });

    const d = JSON.parse(e.postData.contents || '{}');
    const name = clean_(d.name, 80);
    const team = clean_(d.team, 40);
    const kategorie = clean_(d.kategorie, 20);
    const item = kategorieNeedsItem_(d.kategorie) ? clean_(d.item, 60) : '';
    const email = clean_(d.email, 100);

    if (!name || !team) return json_({ ok: false, error: 'Numm an Equipe feelen' });
    if (kategorieNeedsItem_(kategorie) && !item) return json_({ ok: false, error: '"Wat genee" feelt' });
    if (CONFIG.KATEGORIEN.indexOf(kategorie) === -1) return json_({ ok: false, error: 'Ongülteg Kategorie' });
    if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return json_({ ok: false, error: 'Ongülteg E-Mail' });

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const sh = getSheet_();
      // Duebel-Umeldung (selwechte Numm + Equipe) verhënneren
      const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.length).getValues() : [];
      const dup = rows.some(r => norm_(r[1]) === norm_(name) && norm_(r[2]) === norm_(team));
      if (dup) return json_({ ok: false, error: name + ' ass schonn ugemellt' });
      sh.appendRow([new Date(), name, team, kategorie, item, email]);
    } finally {
      lock.releaseLock();
    }

    sendMails_({ name, team, kategorie, item, email });
    return json_({ ok: true, entries: publicEntries_() });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

/* ---------- Hëllefsfunktiounen ---------- */

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(CONFIG.SHEET_NAME) || ss.insertSheet(CONFIG.SHEET_NAME);
}

function publicEntries_() {
  const sh = getSheet_();
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.length).getValues()
    .filter(r => r[1])
    .map(r => ({ team: String(r[2]), kategorie: String(r[3]), item: String(r[4]) }));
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

function sendMails_(r) {
  const details =
    'Numm: ' + r.name + '\n' +
    'Equipe: ' + r.team + '\n' +
    'Bréngt mat: ' + (r.item ? r.kategorie + ' – ' + r.item : 'näischt') + '\n';

  if (r.email) {
    MailApp.sendEmail({
      to: r.email,
      replyTo: CONFIG.REPLY_TO,
      name: 'CHEV Handball Diekirch',
      subject: 'Bestätegung: ' + CONFIG.EVENT_TITEL,
      body:
        'Moien ' + r.name + ',\n\n' +
        'merci fir deng Umeldung fir den ' + CONFIG.EVENT_TITEL + '.\n\n' +
        details + '\n' +
        CONFIG.EVENT_DATUM + ' · ' + CONFIG.EVENT_PLAZ + '\n' +
        '15:00 Auer – U15 Jongen: CHEV – HC Standard\n' +
        '18:00 Auer – U17-Nationalekipp Lëtzebuerg – Guinea\n' +
        '20:15 Auer – 1. Härenekipp: CHEV – Red Boys Déifferdeng\n' +
        'Am Laf vum Nomëtteg an Owend: Chrëschtfeier fir eis Spiller/innen a Memberen\n' +
        'Mir bidden eng Portioun Chili con Carne an och Chili sin Carne un.\n\n' +
        'Bei Froen äntwer einfach op dës Mail.\n\n' +
        'Bis geschwënn!\nCHEV Handball Diekirch'
    });
  }

  MailApp.sendEmail({
    to: CONFIG.ADMIN_EMAIL,
    name: 'CHEV Umeldung',
    subject: 'Nei Umeldung Chrëschtfeier: ' + r.name + ' (' + r.team + ')',
    body: details + 'E-Mail: ' + (r.email || '–') + '\n'
  });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
