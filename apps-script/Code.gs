/**
 * Pets Merit Badge Trail - Google Apps Script back end (API only)
 * Code: (c) Corey J Ruff
 *
 * The page itself lives on GitHub Pages (see SITE_URL below). This script only
 * saves to the Sheet and sends e-mail. The page talks to it through doPost().
 *
 * Setup (once):
 *   1. Open the Google Sheet this script is attached to (Extensions > Apps Script).
 *   2. Run setup() once and approve the permissions.
 *   3. Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 *
 * Updating this file later: Deploy > Manage deployments > pencil icon >
 *   Version: New version > Deploy. (Keeps the same /exec URL the page uses.)
 */

const CONFIG = {
  COUNSELOR_EMAIL: 'cjruff@verizon.net',  // where submissions (and start notices) are sent
  APP_NAME: 'Pets Merit Badge Trail',
  NOTIFY_ON_START: true,                  // e-mail you when a Scout starts a new trail
  // The GitHub Pages address of the Trail. Old Google links forward here.
  SITE_URL: 'https://YOUR-GITHUB-NAME.github.io/pets-trail/'
};

const TRAILS = 'Trails';
const SUBMISSIONS = 'Submissions';
const TRAIL_HEADERS = ['Trail Code', 'Scout', 'Troop', 'BSA ID', 'Pet Name', 'Pet Type(s)',
  'Missions Done (of 5)', 'Care Weeks (of 17)', 'Parent Signed', 'Started', 'Last Saved',
  'Submitted', 'Data (do not edit)', 'Scout E-mail', 'Parent E-mail'];
const SUB_HEADERS = ['Submitted', 'Trail Code', 'Scout', 'Troop', 'Parent E-mail', 'Report'];
const COL = { CODE: 1, STARTED: 10, SUBMITTED: 12, DATA: 13 };
const MAX_STATE = 45000; // a Sheets cell holds 50,000 characters

/* ---------- web app ---------- */

/** Old Google links (including ?trail=CODE links) forward to the GitHub Pages site. */
function doGet(e) {
  const p = (e && e.parameter) || {};
  const code = cleanCode_(p.trail);
  const url = CONFIG.SITE_URL + (code ? '?trail=' + code : '');
  const safeUrl = url.replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const html = '<!DOCTYPE html><html><head><base target="_top"><meta charset="utf-8">' +
    '<style>body{font-family:system-ui,sans-serif;text-align:center;padding:40px 16px;background:#EEF2E6;color:#1E2A1F}' +
    'a{display:inline-block;margin-top:16px;padding:12px 22px;border-radius:999px;background:#2E6A3E;color:#fff;font-weight:800;text-decoration:none}</style>' +
    '</head><body><h2>The Pets Merit Badge Trail has moved</h2>' +
    '<p>Your saved work is safe' + (code ? ' (trail ' + fmtCode_(code) + ')' : '') + '. Tap below to continue.</p>' +
    '<a href="' + safeUrl + '">Go to the Trail &rarr;</a>' +
    '<script>try{window.top.location.replace(' + JSON.stringify(url) + ')}catch(e){}</script></body></html>';
  return HtmlService.createHtmlOutput(html)
    .setTitle(CONFIG.APP_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * The page sends {fn: 'startTrail' | 'saveTrail' | 'loadTrail' | 'submitTrail', args: [...]}
 * as plain text (no CORS preflight) and gets JSON back.
 */
const API_ = { startTrail: startTrail, saveTrail: saveTrail, loadTrail: loadTrail, submitTrail: submitTrail };

function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fn = API_[req.fn];
    if (!fn || !Object.prototype.hasOwnProperty.call(API_, req.fn)) throw new Error('Unknown request.');
    out = fn.apply(null, Array.isArray(req.args) ? req.args : []);
  } catch (err) {
    out = { __error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Run once from the editor: creates the tabs and sends you a test e-mail. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const first = ss.getSheets()[0];
  if (!ss.getSheetByName(TRAILS) && first.getLastRow() === 0) first.setName(TRAILS);
  sheet_(TRAILS, TRAIL_HEADERS);
  sheet_(SUBMISSIONS, SUB_HEADERS);
  MailApp.sendEmail(CONFIG.COUNSELOR_EMAIL, CONFIG.APP_NAME + ' is connected',
    'Your Pets Merit Badge Trail can now save Scout progress and e-mail you submissions.\n\n' +
    'Spreadsheet: ' + ss.getUrl());
}

/* ---------- calls from the page ---------- */

function startTrail(stateJson, summary) {
  checkState_(stateJson);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let code;
  try {
    const sh = sheet_(TRAILS, TRAIL_HEADERS);
    do { code = newCode_(); } while (findRow_(sh, code));
    const now = new Date();
    sh.appendRow(rowValues_(code, summary, stateJson, now, now, ''));
  } finally {
    lock.releaseLock();
  }
  if (CONFIG.NOTIFY_ON_START) {
    try {
      const s = summary || {};
      MailApp.sendEmail({
        to: CONFIG.COUNSELOR_EMAIL,
        name: CONFIG.APP_NAME,
        subject: 'New Pets Merit Badge trail: ' + (clip_(s.name, 80) || 'a Scout'),
        body: 'A Scout just started the Pets Merit Badge Trail.\n\n' +
          'Scout: ' + clip_(s.name, 80) + '\nTroop: ' + clip_(s.troop, 120) +
          '\nScout e-mail: ' + validEmail_(s.email) + '\nParent e-mail: ' + validEmail_(s.parentEmail) +
          '\nPet: ' + clip_(s.petName, 80) + ' (' + clip_(s.petTypes, 120) + ')' +
          '\nTrail code: ' + fmtCode_(code) +
          '\n\nProgress sheet: ' + SpreadsheetApp.getActiveSpreadsheet().getUrl()
      });
    } catch (err) { /* a start notice is optional; never block the Scout */ }
  }
  return { ok: true, code: code };
}

function saveTrail(code, stateJson, summary) {
  code = cleanCode_(code);
  checkState_(stateJson);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet_(TRAILS, TRAIL_HEADERS);
    const r = findRow_(sh, code);
    if (!r) return { ok: false, error: 'This trail code was not found.', error_code: 'not_found' };
    const range = sh.getRange(r, 1, 1, TRAIL_HEADERS.length);
    const cur = range.getValues()[0];
    range.setValues([rowValues_(code, summary, stateJson, cur[COL.STARTED - 1], new Date(), cur[COL.SUBMITTED - 1])]);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function loadTrail(code) {
  code = cleanCode_(code);
  if (!code) return { ok: false, error_code: 'not_found' };
  const sh = sheet_(TRAILS, TRAIL_HEADERS);
  const r = findRow_(sh, code);
  if (!r) return { ok: false, error_code: 'not_found' };
  return { ok: true, state: String(sh.getRange(r, COL.DATA).getValue() || '{}') };
}

function submitTrail(code, stateJson, summary, reportText) {
  code = cleanCode_(code);
  checkState_(stateJson);
  const st = JSON.parse(stateJson);
  const problem = checkComplete_(st, summary);
  if (problem) return { ok: false, error: problem };
  if (MailApp.getRemainingDailyQuota() < 2) {
    return { ok: false, error: "Today's e-mail limit was reached. Please try again tomorrow." };
  }

  const now = new Date();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet_(TRAILS, TRAIL_HEADERS);
    const r = findRow_(sh, code);
    if (!r) return { ok: false, error: 'This trail code was not found.' };
    const range = sh.getRange(r, 1, 1, TRAIL_HEADERS.length);
    const cur = range.getValues()[0];
    range.setValues([rowValues_(code, summary, stateJson, cur[COL.STARTED - 1], now, now)]);
  } finally {
    lock.releaseLock();
  }

  const scout = clip_(st.scout && st.scout.name, 80) || 'A Scout';
  const troop = clip_(st.scout && st.scout.troop, 120);
  const parentEmail = validEmail_(st.parent && st.parent.email) || validEmail_(st.scout && st.scout.parentEmail);
  const scoutEmail = validEmail_(st.scout && st.scout.email);
  const when = Utilities.formatDate(now, Session.getScriptTimeZone(), 'MMM d, yyyy h:mm a');
  const mail = {
    to: CONFIG.COUNSELOR_EMAIL,
    name: CONFIG.APP_NAME,
    subject: 'Pets Merit Badge submitted: ' + scout,
    body: scout + ' submitted the Pets Merit Badge Trail on ' + when + '.\n' +
      'Trail code: ' + fmtCode_(code) + '\n\n' + clip_(reportText, 40000)
  };
  const cc = [parentEmail, scoutEmail].filter(Boolean).filter((v, i, a) => a.indexOf(v) === i);
  if (cc.length) mail.cc = cc.join(',');
  if (parentEmail) mail.replyTo = parentEmail;
  MailApp.sendEmail(mail);

  sheet_(SUBMISSIONS, SUB_HEADERS).appendRow([now, "'" + code, safe_(scout), safe_(troop), parentEmail,
    safe_(clip_(reportText, 45000), 45000)]);
  return { ok: true, submittedAt: now.toISOString() };
}

/* ---------- helpers ---------- */

function checkComplete_(st, summary) {
  const p = st.parent || {};
  const has = v => String(v || '').trim() !== '';
  if (!(p.care && p.safe && has(p.name) && (has(p.email) || has(p.phone)))) return 'A parent still needs to sign off.';
  if (!(st.m1 && st.m1.approved && st.m1.smApproved && has(st.m1.start))) return 'Requirement 1, Step 1 is not finished.';
  if (!summary || Number(summary.weeks) < 17) return 'The care log needs 17 stamped weeks.';
  const m2 = st.m2 || {};
  const words = ['others', 'care', 'feeding', 'housing', 'facts', 'why', 'laws']
    .reduce((a, k) => a + (String(m2[k] || '').trim().match(/\S+/g) || []).length, 0);
  if (words < 200) return 'The Pet Expert Report needs at least 200 words.';
  if (Number(summary.missions) !== 5) return 'Some missions still need work.';
  return '';
}

function rowValues_(code, s, stateJson, started, saved, submitted) {
  s = s || {};
  return ["'" + code, safe_(s.name), safe_(s.troop), safe_(s.bsaId), safe_(s.petName), safe_(s.petTypes),
    Number(s.missions) || 0, Number(s.weeks) || 0, s.parentSigned ? 'Yes' : '',
    started || saved, saved, submitted || '', stateJson, validEmail_(s.email), validEmail_(s.parentEmail)];
}

function sheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() > 0 && sh.getLastColumn() < headers.length) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold'); // add new columns
  }
  if (sh.getLastRow() === 0) {
    sh.appendRow(headers);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sh.setFrozenRows(1);
    if (name === TRAILS) sh.setColumnWidth(COL.DATA, 120);
  }
  return sh;
}

function findRow_(sh, code) {
  if (!code || sh.getLastRow() < 2) return 0;
  const hit = sh.getRange(2, 1, sh.getLastRow() - 1, 1)
    .createTextFinder(code).matchEntireCell(true).matchCase(true).findNext();
  return hit ? hit.getRow() : 0;
}

function checkState_(stateJson) {
  if (typeof stateJson !== 'string' || stateJson.length > MAX_STATE) {
    throw new Error('Your trail is too large to save. Please shorten some answers.');
  }
  JSON.parse(stateJson); // throws on bad data
}

function newCode_() {
  const A = 'ABCDFGHJKMNPQRSTUVWXYZ23456789'; // no E/I/L/O/0/1: easy to read, never parsed as a number
  let s = '';
  for (let i = 0; i < 8; i++) s += A.charAt(Math.floor(Math.random() * A.length));
  return /[A-Z]/.test(s) ? s : newCode_();
}

function cleanCode_(c) { return String(c || '').toUpperCase().replace(/[^A-Z0-9]/g, '').slice(0, 12); }
function fmtCode_(c) { return c.length === 8 ? c.slice(0, 4) + '-' + c.slice(4) : c; }
function clip_(v, n) { return String(v == null ? '' : v).slice(0, n); }
function safe_(v, n) { const s = clip_(v, n || 200); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function validEmail_(v) { const s = String(v || '').trim(); return /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(s) ? s : ''; }
