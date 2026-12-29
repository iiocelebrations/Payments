/**
 * Indians in Odense — registration backend
 * ----------------------------------------
 * Receives registrations from index.html and writes them into this
 * spreadsheet.
 *
 * THE SHEETS, AND WHAT EACH IS FOR:
 *
 *   Registrations — an immutable log. One row per submission, exactly as it
 *                   was sent. Never edited by the script afterwards. This is
 *                   what you match MobilePay payments against: one payment
 *                   can cover membership plus several events, so paid-status
 *                   belongs here and nowhere else.
 *
 *   People        — the master list. ONE ROW PER PERSON, keyed on email.
 *                   Everyone who has ever registered, members and not, with
 *                   a Member column. This is your member database, and also
 *                   how you find the regulars who have never joined.
 *
 *   One tab per   — created automatically the first time somebody registers
 *   event           for that event, named after the event. Open "Holi" and
 *                   you have the guest list, headcounts and dietary needs
 *                   for Holi, with nothing else in the way.
 *
 * The important idea: Registrations records what happened and never changes.
 * People records who someone is NOW. If Ravi registers for Republic Day as a
 * non-member and then joins at Holi, his Republic Day row still says
 * "Non-member" — which is true, he was one then — but his People row flips to
 * Member. One history, one current state.
 *
 * ---------------------------------------------------------------------
 * SETUP (once):
 *
 *  1. sheets.google.com -> Blank spreadsheet. Name it. Copy its ID out of
 *     the address bar and paste it into SHEET_ID below.
 *  2. script.google.com -> New project. Delete what is there, paste this
 *     file in. Rename the project to something like "IIO registrations".
 *  3. Save, then pick "setup" in the function dropdown and click Run.
 *     Approve the permissions (the "Google hasn't verified this app"
 *     warning is normal for your own script: Advanced -> Go to ... -> Allow).
 *  4. Deploy -> New deployment -> gear icon -> Web app.
 *       Execute as:     Me
 *       Who has access: Anyone      <-- not "Anyone with a Google account"
 *     Deploy, then copy the Web app URL (it ends in /exec).
 *  5. Paste that URL into CONFIG.submitUrl in index.html.
 *
 *  "Anyone" lets the public send data IN. It gives nobody access to this
 *  spreadsheet. Keep the spreadsheet itself private.
 *
 *  AFTER ANY CHANGE TO THIS FILE: Deploy -> Manage deployments -> edit (pencil)
 *  -> Version: New version -> Deploy. Just saving does NOT update the live URL.
 */

/* ======================================================================
   YOUR SPREADSHEET ID — paste it here before doing anything else.

   Open your Google Sheet and look at the address bar:

     https://docs.google.com/spreadsheets/d/1a2B3cD4eFgHiJkLmN0pQrStUv/edit
                                            ^------- this part -------^

   Copy everything between /d/ and /edit and paste it between the quotes.
   ====================================================================== */
const SHEET_ID = '1vLEK9DzfFaqdLXc5GUaalR6zAf14jYCOTbw2on3Tp04';
/* ====================================================================== */

const SHEET_REG    = 'Registrations';
const SHEET_PEOPLE = 'People';
// Event tabs are named after the event itself and made on demand.

/** The spreadsheet this script writes to.
 *  A standalone script has no "active" spreadsheet, so it is opened by ID. */
function ss_() {
  if (!SHEET_ID) {
    throw new Error('SHEET_ID is empty — paste your spreadsheet ID at the top of this file.');
  }
  return SpreadsheetApp.openById(SHEET_ID);
}

const HEADERS_REG = [
  'Received', 'Ref', 'Name', 'Email', 'Phone',
  'Member status', 'Joining membership',
  'Household adults', 'Household 5-17', 'Household under 5', 'Household total',
  'Total (kr.)', 'Paid', 'Amount received', 'Notes'
];

// Headers for each event tab. Everything the person running that event
// needs, without having to look anything up anywhere else.
const HEADERS_EVENT = [
  'Received', 'Ref', 'Name', 'Email', 'Phone', 'Member status',
  'Adults', 'Children 5-17', 'Children under 5', 'Total people', 'Diet'
];

const HEADERS_PEOPLE = [
  'Email', 'Name', 'Phone',
  'Member', 'Joined on', 'Household size',
  'Registrations', 'First seen', 'Last seen', 'Notes'
];

// Column numbers in the People sheet (1-based), so the update code below
// stays readable if the headers ever move.
const P_EMAIL = 1, P_NAME = 2, P_PHONE = 3, P_MEMBER = 4, P_JOINED = 5,
      P_HOUSE = 6, P_COUNT = 7, P_FIRST  = 8, P_LAST   = 9;

/* ------------------------------------------------------------------ */

/** Run this once from the editor to create the two standing sheets.
 *  Event tabs appear by themselves as registrations come in. */
function setup() {
  const ss = ss_();
  ensureSheet_(ss, SHEET_REG,    HEADERS_REG);
  ensureSheet_(ss, SHEET_PEOPLE, HEADERS_PEOPLE);

  const def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 2 && def.getLastRow() === 0) ss.deleteSheet(def);

  Logger.log('Setup complete. Now Deploy -> New deployment -> Web app.');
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
    // Two people submitting in the same instant must not collide, and the
    // People lookup must not run twice at once for the same email.
    lock.waitLock(30000);

    if (!e || !e.postData || !e.postData.contents) {
      return json_({ ok: false, error: 'No data received' });
    }

    const d  = JSON.parse(e.postData.contents);
    const ss = ss_();
    const received = new Date();

    writeRegistration_(ss, d, received);
    writeEventTabs_(ss, d, received);
    const person = updatePerson_(ss, d, received);

    return json_({ ok: true, ref: d.ref, person: person });

  } catch (err) {
    // Never lose a registration to a bug: park the raw payload so it can be
    // recovered by hand.
    try {
      const ss = ss_();
      const errs = ss.getSheetByName('Errors') || ss.insertSheet('Errors');
      errs.appendRow([new Date(), String(err), e && e.postData ? e.postData.contents : '']);
    } catch (ignored) {}

    return json_({ ok: false, error: String(err) });

  } finally {
    try { lock.releaseLock(); } catch (ignored) {}
  }
}

/* ---------- 1. the immutable log ---------- */
function writeRegistration_(ss, d, received) {
  const sh = ensureSheet_(ss, SHEET_REG, HEADERS_REG);
  const hh = d.household || {};
  const joining = !!d.joiningMembership;

  // References are random, so a repeat is unlikely but not impossible. If one
  // ever happens, say so loudly in Notes rather than letting two people share
  // a reference quietly — that is what would make a payment unmatchable.
  const note = refAlreadyUsed_(sh, d.ref)
    ? 'DUPLICATE REFERENCE — another registration already uses ' + d.ref +
      '. Check both before matching any payment.'
    : '';

  sh.appendRow([
    received,
    d.ref   || '',
    d.name  || '',
    normEmail_(d.email),
    d.phone || '',
    memberStatusText_(d),
    joining ? 'YES' : '',
    joining ? (Number(hh.adult)  || 0) : '',
    joining ? (Number(hh.youth)  || 0) : '',
    joining ? (Number(hh.under5) || 0) : '',
    joining ? (Number(d.householdSize) || 0) : '',
    Number(d.total) || 0,
    '',   // Paid — you fill this in at reconciliation
    '',   // Amount received
    note
  ]);
}

/** Has this reference been used by an earlier registration? */
function refAlreadyUsed_(sh, ref) {
  if (!ref) return false;
  const last = sh.getLastRow();
  if (last < 2) return false;

  const refs = sh.getRange(2, 2, last - 1, 1).getValues();   // column B = Ref
  for (let i = 0; i < refs.length; i++) {
    if (String(refs[i][0]).trim() === String(ref).trim()) return true;
  }
  return false;
}

/* ---------- 2. one tab per event ----------
   The tab is created the first time anyone registers for that event, so you
   never have to set them up by hand. Note: the tab is named after the event
   NAME, so renaming an event in index.html starts a fresh tab — rename the
   old tab to match if you want them joined up. */
function writeEventTabs_(ss, d, received) {
  const statusText = memberStatusText_(d);

  (d.events || []).forEach(function (ev) {
    const c  = ev.counts || {};
    const sh = ensureSheet_(ss, tabName_(ev.name || ev.id || 'Event'), HEADERS_EVENT);

    sh.appendRow([
      received,
      d.ref   || '',
      d.name  || '',
      normEmail_(d.email),
      d.phone || '',
      statusText,
      Number(c.adult)   || 0,
      Number(c.youth)   || 0,
      Number(c.under5)  || 0,
      Number(ev.people) || 0,
      ev.diet || ''
    ]);
  });
}

/** Google Sheets rejects these characters in a tab name. */
function tabName_(name) {
  return String(name)
    .replace(/[:\\\/\?\*\[\]]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 90) || 'Event';
}

function memberStatusText_(d) {
  return {
    member:  'Existing member',
    joining: 'Joining now',
    guest:   'Non-member'
  }[d.status] || d.status || '';
}

/* ---------- 3. the master list, keyed on email ----------
   This is what answers "is this person a member?" across years and events. */
function updatePerson_(ss, d, received) {
  const sh    = ensureSheet_(ss, SHEET_PEOPLE, HEADERS_PEOPLE);
  const email = normEmail_(d.email);
  if (!email) return 'no email';

  const joining      = !!d.joiningMembership;
  const claimsMember = d.status === 'member' || joining;

  // Find an existing row for this email.
  const values = sh.getDataRange().getValues();
  let row = 0;
  for (let i = 1; i < values.length; i++) {
    if (normEmail_(values[i][P_EMAIL - 1]) === email) { row = i + 1; break; }
  }

  if (!row) {
    sh.appendRow([
      email,
      d.name  || '',
      d.phone || '',
      claimsMember ? 'YES' : '',
      joining ? received : '',
      joining ? (Number(d.householdSize) || 0) : '',
      1,
      received,
      received,
      ''
    ]);
    return 'new';
  }

  const existing = values[row - 1];

  // Latest contact details win — people change phones and surnames.
  if (d.name)  sh.getRange(row, P_NAME ).setValue(d.name);
  if (d.phone) sh.getRange(row, P_PHONE).setValue(d.phone);

  // Membership only ever goes UP. If someone is already a member and later
  // picks "not a member" by mistake, we do not quietly cancel them. Removing
  // a membership is a deliberate act: clear the Member cell by hand.
  if (claimsMember && String(existing[P_MEMBER - 1]).toUpperCase() !== 'YES') {
    sh.getRange(row, P_MEMBER).setValue('YES');
  }
  if (joining && !existing[P_JOINED - 1]) {
    sh.getRange(row, P_JOINED).setValue(received);
  }
  if (joining) {
    sh.getRange(row, P_HOUSE).setValue(Number(d.householdSize) || 0);
  }

  sh.getRange(row, P_COUNT).setValue((Number(existing[P_COUNT - 1]) || 0) + 1);
  sh.getRange(row, P_LAST ).setValue(received);

  return 'updated';
}

/* ------------------------------------------------------------------ */

/** Emails are the identity key, so they must match regardless of typing. */
function normEmail_(v) {
  return String(v || '').trim().toLowerCase();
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
