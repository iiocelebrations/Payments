/**
 * Indians in Odense — registration backend
 * ----------------------------------------
 * Receives registrations from index.html and writes them into this
 * spreadsheet. Nothing else touches it.
 *
 * SETUP (about 5 minutes, once):
 *
 *  1. Go to sheets.google.com and create a new blank spreadsheet.
 *     Name it something like "Indians in Odense — Registrations".
 *
 *  2. In that sheet: Extensions -> Apps Script.
 *     Delete whatever code is there and paste this whole file in.
 *
 *  3. Click Save, then in the function dropdown pick "setup" and click Run.
 *     Google will ask you to authorise it — approve. This creates the two
 *     tabs with their headers. You only ever do this once.
 *
 *  4. Click Deploy -> New deployment.
 *       Type:          Web app
 *       Description:   registrations
 *       Execute as:    Me
 *       Who has access: Anyone            <-- this matters, see note below
 *     Click Deploy, approve again, and copy the Web app URL.
 *     It looks like: https://script.google.com/macros/s/AKfy..../exec
 *
 *  5. Paste that URL into CONFIG.submitUrl in index.html.
 *
 *  NOTE on "Anyone": this means anyone who knows the URL can POST to it.
 *  It does NOT give anyone access to your spreadsheet or your Google
 *  account — they can only add rows through this script. That is how a
 *  public form has to work. If you ever get junk rows, redeploy to get a
 *  new URL and update index.html.
 *
 *  IMPORTANT: every time you change this code you must Deploy -> Manage
 *  deployments -> edit -> Version: New version -> Deploy. Just saving is
 *  not enough; the live URL keeps serving the old version.
 */

const SHEET_REG = 'Registrations';   // one row per person who registers
const SHEET_ATT = 'Attendees';       // one row per event per registration

const HEADERS_REG = [
  'Received', 'Ref', 'Name', 'Email', 'Phone',
  'Member status', 'Joining membership',
  'Household adults', 'Household 5-17', 'Household under 5', 'Household total',
  'Total (kr.)', 'Paid', 'Amount received', 'Notes'
];

const HEADERS_ATT = [
  'Received', 'Ref', 'Name', 'Event', 'Event ID',
  'Adults', 'Children 5-17', 'Children under 5', 'Total people', 'Diet'
];

/* ------------------------------------------------------------------ */

/** Run this once from the editor to create the tabs. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheet_(ss, SHEET_REG, HEADERS_REG);
  ensureSheet_(ss, SHEET_ATT, HEADERS_ATT);

  // Remove the default empty "Sheet1" if it is still there and unused.
  const def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 2 && def.getLastRow() === 0) ss.deleteSheet(def);

  SpreadsheetApp.getUi && Logger.log('Setup complete. Now Deploy -> New deployment -> Web app.');
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);

  if (sh.getLastRow() === 0) {
    sh.appendRow(headers);
    sh.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold')
      .setBackground('#fff1e8');
    sh.setFrozenRows(1);
    sh.autoResizeColumns(1, headers.length);
  }
  return sh;
}

/* ------------------------------------------------------------------ */

/** Receives a registration from the website. */
function doPost(e) {
  const lock = LockService.getScriptLock();

  try {
    // Two people submitting at the same instant must not overwrite
    // each other's row.
    lock.waitLock(20000);

    if (!e || !e.postData || !e.postData.contents) {
      return json_({ ok: false, error: 'No data received' });
    }

    const d  = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const reg = ensureSheet_(ss, SHEET_REG, HEADERS_REG);
    const att = ensureSheet_(ss, SHEET_ATT, HEADERS_ATT);

    const received = new Date();
    const statusText = {
      member:  'Existing member',
      joining: 'Joining now',
      guest:   'Non-member'
    }[d.status] || d.status || '';

    /* --- one row in Registrations --- */
    // Household columns are only meaningful for someone joining; they stay
    // blank for existing members and guests rather than showing a stray 0.
    const hh = d.household || {};
    const joining = !!d.joiningMembership;

    reg.appendRow([
      received,
      d.ref   || '',
      d.name  || '',
      d.email || '',
      d.phone || '',
      statusText,
      joining ? 'YES' : '',
      joining ? (Number(hh.adult)  || 0) : '',
      joining ? (Number(hh.youth)  || 0) : '',
      joining ? (Number(hh.under5) || 0) : '',
      joining ? (Number(d.householdSize) || 0) : '',
      Number(d.total) || 0,
      '',          // Paid — filled in at reconciliation
      '',          // Amount received
      ''           // Notes
    ]);

    /* --- one row per event in Attendees --- */
    (d.events || []).forEach(function (ev) {
      const c = ev.counts || {};
      att.appendRow([
        received,
        d.ref  || '',
        d.name || '',
        ev.name || '',
        ev.id   || '',
        Number(c.adult)  || 0,
        Number(c.youth)  || 0,
        Number(c.under5) || 0,
        Number(ev.people) || 0,
        ev.diet || ''
      ]);
    });

    return json_({ ok: true, ref: d.ref });

  } catch (err) {
    // Never lose a registration to a bug: park the raw payload so it can
    // be recovered by hand.
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      let errs = ss.getSheetByName('Errors') || ss.insertSheet('Errors');
      errs.appendRow([new Date(), String(err), e && e.postData ? e.postData.contents : '']);
    } catch (ignored) {}

    return json_({ ok: false, error: String(err) });

  } finally {
    try { lock.releaseLock(); } catch (ignored) {}
  }
}

/** Visiting the URL in a browser shows this, so you can check it is live. */
function doGet() {
  return json_({ ok: true, service: 'Indians in Odense registrations' });
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
