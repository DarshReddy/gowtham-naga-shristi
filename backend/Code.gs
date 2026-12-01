/**
 * Guestbook and RSVP backend for the invite page.
 *
 * Runs as a Google Apps Script web app that writes to one Google Sheet (see SHEET_ID).
 * Tab "Wishes": Time | Name | Wish | Hide   (type anything in Hide to take a wish off the page)
 * Tab "RSVP":   Time | Name | Attending
 *
 * GET  ?action=wishes          -> { ok, wishes: [{ t, name, wish }] }   newest first, hidden rows left out
 * POST text/plain JSON body    -> { ok }  with { type: "wish", name, wish } or { type: "rsvp", name, attending: "yes" | "no" }
 *
 * The page sends POST as text/plain so the browser does not send a CORS preflight.
 */

// The sheet's ID, from its URL (/spreadsheets/d/<ID>/edit). Leave it empty only when the script
// was made from inside the sheet (Extensions → Apps Script); a standalone script needs the ID.
const SHEET_ID = '';

// Times go into the sheet as text in this zone, with the offset written out
// ("2026-12-05 18:30:00 +05:30"). A Date cell came back 8 hours off on the first deploy.
const TIME_ZONE = 'Asia/Kolkata';

const MAX_NAME = 60;
const MAX_WISH = 1000;
const MAX_LIST = 500;

const WISH_HEADERS = ['Time', 'Name', 'Wish', 'Hide'];
const RSVP_HEADERS = ['Time', 'Name', 'Attending'];

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'wishes';
  if (action !== 'wishes') return json_({ ok: false, error: 'unknown action' });

  const sh = sheet_('Wishes', WISH_HEADERS);
  const last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, WISH_HEADERS.length).getValues() : [];
  const wishes = rows
    .filter(function (r) { return r[1] && r[2] && !String(r[3]).trim(); })
    .map(function (r) {
      return { t: millis_(r[0]), name: String(r[1]), wish: String(r[2]) };
    })
    .sort(function (a, b) { return b.t - a.t; })
    .slice(0, MAX_LIST);

  return json_({ ok: true, wishes: wishes });
}

function doPost(e) {
  let body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: 'bad body' });
  }

  // Bots fill the hidden "website" field; people never see it.
  if (body.website) return json_({ ok: true });

  const name = clean_(body.name, MAX_NAME);
  if (!name) return json_({ ok: false, error: 'name' });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (body.type === 'wish') {
      const wish = clean_(body.wish, MAX_WISH);
      if (!wish) return json_({ ok: false, error: 'wish' });
      const sh = sheet_('Wishes', WISH_HEADERS);
      if (isRepeat_(sh, name, wish)) return json_({ ok: true });
      sh.appendRow([stamp_(), text_(name), text_(wish), '']);
      return json_({ ok: true });
    }

    if (body.type === 'rsvp') {
      const attending = body.attending === 'yes' ? 'Yes' : body.attending === 'no' ? 'No' : '';
      if (!attending) return json_({ ok: false, error: 'attending' });
      sheet_('RSVP', RSVP_HEADERS).appendRow([stamp_(), text_(name), attending]);
      return json_({ ok: true });
    }

    return json_({ ok: false, error: 'unknown type' });
  } finally {
    lock.releaseLock();
  }
}

/** Returns the named tab, making it (with a bold header row) if it is missing. */
function sheet_(name, headers) {
  const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/** Trims, drops control characters (keeps line breaks), and caps the length. */
function clean_(value, max) {
  return String(value == null ? '' : value)
    .replace(/[\u0000-\u0009\u000B\u000C\u000E-\u001F\u007F]/g, '')
    .replace(/\r\n?/g, '\n')
    .trim()
    .slice(0, max);
}

/** Now as text the sheet keeps as is, for example "'2026-12-05 18:30:00 +05:30". */
function stamp_() {
  return "'" + Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd HH:mm:ss XXX');
}

/** Milliseconds for a Time cell: text from stamp_(), or a Date typed in by hand. */
function millis_(value) {
  if (value instanceof Date) return value.getTime();
  const m = String(value).match(/^(\d{4}-\d{2}-\d{2}) (\d{2}:\d{2}:\d{2}) ([+-]\d{2}:\d{2}|Z)$/);
  return m ? Date.parse(m[1] + 'T' + m[2] + m[3]) || 0 : 0;
}

/** Stops the sheet from reading guest text as a formula. */
function text_(value) {
  return /^[=+\-@]/.test(value) ? "'" + value : value;
}

/** True when the newest wish already has this name and text (a double tap on Send). */
function isRepeat_(sh, name, wish) {
  const last = sh.getLastRow();
  if (last < 2) return false;
  const row = sh.getRange(last, 2, 1, 2).getValues()[0];
  return String(row[0]) === name && String(row[1]) === wish;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
