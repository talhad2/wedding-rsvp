/**
 * RSVP backend — Google Apps Script (free).
 * Sheet "מוזמנים" = guest list, sheet "הגדרות" = event settings.
 * Deploy: Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone.
 */
const GUESTS = 'מוזמנים';
const SETTINGS = 'הגדרות';
const HEADERS = ['מזהה', 'שם', 'טלפון', 'מוזמנים', 'סטטוס', 'מגיעים', 'הערה', 'עודכן', 'נשלח SMS'];
const C = { id: 1, name: 2, phone: 3, invited: 4, status: 5, coming: 6, note: 7, updated: 8, sent: 9 };
const YES = 'מגיע', NO = 'לא מגיע';
const MAX_COUNT = 10; // sanity cap per RSVP, same value in docs/index.html

const DEFAULT_SETTINGS = [
  ['couple', 'טל & ירין'],
  ['date', '07.07.2027'],
  ['time', '19:30'],
  ['venue', 'שם האולם'],
  ['address', 'כתובת האולם'],
  ['waze', ''],          // optional: custom Waze link; empty = built from address
  ['maps', ''],          // optional: custom Google Maps link
  ['deadline', '20.06.2027'],
  ['site_url', ''],      // empty = this script's own URL
  ['sms_template', 'היי {name}! 💍 {couple} מתחתנים ב-{date} ונשמח מאוד לראותכם. לאישור הגעה: {link}'],
  ['admin_key', ''],     // auto-generated on setup
];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('אישורי הגעה')
    .addItem('הקמה ראשונית', 'setup')
    .addItem('צור מזהים לאורחים חדשים', 'fillIds')
    .addItem('סיכום', 'showSummary')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  let g = ss.getSheetByName(GUESTS);
  if (!g) {
    g = ss.insertSheet(GUESTS);
    g.setRightToLeft(true);
    g.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    g.setFrozenRows(1);
    g.getRange('C:C').setNumberFormat('@'); // keep leading 0 in phones
    g.getRange(2, 2, 2, 3).setValues([['ישראל ישראלי', '050-1234567', 2], ['משפחת כהן', '052-7654321', 4]]);
  }
  let s = ss.getSheetByName(SETTINGS);
  if (!s) {
    s = ss.insertSheet(SETTINGS);
    s.setRightToLeft(true);
    const rows = DEFAULT_SETTINGS.map(r => r[0] === 'admin_key' ? [r[0], newId_() + newId_()] : r);
    s.getRange(1, 1, rows.length, 2).setValues(rows);
    s.getRange('A:A').setFontWeight('bold');
  }
  fillIds();
}

function fillIds() {
  const g = sheet_();
  const n = g.getLastRow() - 1;
  if (n < 1) return;
  const v = g.getRange(2, 1, n, 2).getValues();
  g.getRange(2, 1, n, 1).setValues(v.map(r => [r[0] || (r[1] ? newId_() : '')]));
}

function showSummary() {
  const rows = guestRows_();
  let yes = 0, no = 0, pending = 0, people = 0, invitedPending = 0;
  rows.forEach(r => {
    if (r[C.status - 1] === YES) { yes++; people += Number(r[C.coming - 1]) || 0; }
    else if (r[C.status - 1] === NO) no++;
    else { pending++; invitedPending += Number(r[C.invited - 1]) || 0; }
  });
  SpreadsheetApp.getUi().alert(
    `אישרו: ${yes} הזמנות (${people} אנשים)\nלא מגיעים: ${no}\nטרם ענו: ${pending} הזמנות (${invitedPending} אנשים)`);
}

/* ---------- Web API (GET only — simplest with CORS) ---------- */

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action) {
    try { return out_(api(p)); } catch (err) { return out_({ ok: false, error: String(err) }); }
  }
  const page = p.page === 'send' ? 'send' : 'index';
  const id = String(p.g || '').replace(/[^A-Za-z0-9]/g, '').slice(0, 20);
  const html = PAGES[page].replace('__GUEST_ID__', id);
  return HtmlService.createHtmlOutput(html)
    .setTitle(page === 'send' ? 'שליחת הזמנות' : 'אישור הגעה לחתונה')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

// Called from the pages via google.script.run (and from doGet for JSON access)
function api(p) {
  p = p || {};
  switch (p.action) {
    case 'guest': return getGuest_(p.id);
    case 'rsvp':  return saveRsvp_(p);
    case 'list':  return list_(p.key);
    case 'sent':  return markSent_(p.key, p.id);
    default:      return { ok: false, error: 'unknown_action' };
  }
}

function getGuest_(id) {
  const ev = publicEvent_(settings_());
  const row = findRow_(id);
  if (!row) return { ok: false, error: 'not_found', event: ev };
  const v = sheet_().getRange(row, 1, 1, HEADERS.length).getValues()[0];
  return {
    ok: true, event: ev,
    guest: {
      name: v[C.name - 1],
      invited: Number(v[C.invited - 1]) || 1,
      status: v[C.status - 1] === YES ? 'yes' : v[C.status - 1] === NO ? 'no' : '',
      coming: v[C.coming - 1] === '' ? null : Number(v[C.coming - 1]),
      note: v[C.note - 1] || '',
    },
  };
}

function saveRsvp_(p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const row = findRow_(p.id);
    if (!row) return { ok: false, error: 'not_found' };
    const g = sheet_();
    const yes = p.status === 'yes';
    const count = yes ? Math.max(1, Math.min(MAX_COUNT, parseInt(p.count, 10) || 1)) : 0;
    let note = String(p.note || '').slice(0, 300);
    if (/^[=+\-@]/.test(note)) note = "'" + note; // block formula injection
    g.getRange(row, C.status, 1, 4).setValues([[yes ? YES : NO, count, note, new Date()]]);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function list_(key) {
  const s = settings_();
  if (!s.admin_key || key !== s.admin_key) return { ok: false, error: 'unauthorized' };
  const guests = guestRows_().filter(r => r[0]).map(r => ({
    id: r[C.id - 1], name: r[C.name - 1], phone: intlPhone_(r[C.phone - 1]),
    invited: Number(r[C.invited - 1]) || 1,
    status: r[C.status - 1] === YES ? 'yes' : r[C.status - 1] === NO ? 'no' : '',
    coming: Number(r[C.coming - 1]) || 0,
    sent: !!r[C.sent - 1],
  }));
  return { ok: true, guests, template: s.sms_template, site_url: s.site_url || ScriptApp.getService().getUrl(), couple: s.couple, date: s.date };
}

function markSent_(key, id) {
  const s = settings_();
  if (!s.admin_key || key !== s.admin_key) return { ok: false, error: 'unauthorized' };
  const row = findRow_(id);
  if (!row) return { ok: false, error: 'not_found' };
  sheet_().getRange(row, C.sent).setValue(new Date());
  return { ok: true };
}

/* ---------- helpers ---------- */

function sheet_() { return SpreadsheetApp.getActive().getSheetByName(GUESTS); }

function guestRows_() {
  const g = sheet_();
  const n = g.getLastRow() - 1;
  return n < 1 ? [] : g.getRange(2, 1, n, HEADERS.length).getValues();
}

function findRow_(id) {
  if (!id) return 0;
  const g = sheet_();
  const n = g.getLastRow() - 1;
  if (n < 1) return 0;
  const ids = g.getRange(2, 1, n, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}

function settings_() {
  const v = SpreadsheetApp.getActive().getSheetByName(SETTINGS).getDataRange().getDisplayValues();
  const o = {};
  v.forEach(r => { if (r[0]) o[String(r[0]).trim()] = String(r[1]).trim(); });
  return o;
}

function publicEvent_(s) {
  const { couple, date, time, venue, address, waze, maps, deadline } = s;
  return { couple, date, time, venue, address, waze, maps, deadline };
}

function intlPhone_(p) {
  let d = String(p).replace(/\D/g, '');
  if (!d) return '';
  if (d.startsWith('972')) return '+' + d;
  if (d.startsWith('0')) return '+972' + d.slice(1);
  if (d.length === 9 && d.startsWith('5')) return '+972' + d; // leading 0 lost by Sheets
  return '+' + d;
}

function newId_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 10); }

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
