/**
 * Lantern playtest logger — receives events from lantern.html and appends
 * them to a Google Sheet.
 *
 * SETUP
 *  1. Create a Google Sheet. Extensions > Apps Script.
 *  2. Replace the contents of Code.gs with this file. Save.
 *  3. Deploy > New deployment > type "Web app".
 *       Execute as:     Me
 *       Who has access: Anyone
 *     Authorise when asked, then copy the Web app URL (ends in /exec).
 *  4. Paste that URL into SHEET_URL at the top of the <script> in lantern.html.
 *  5. Play once and check rows appear on the "Events" tab.
 *
 * If you edit this script later, use Deploy > Manage deployments > Edit >
 * Version: New version, so the same URL keeps working.
 *
 * The URL accepts writes from anyone who has it, so only known event names
 * are accepted, fields are length-capped, and cells that could be read as
 * formulas are escaped.
 */

const SHEET_NAME = "Events";
const HEADERS = ["received", "session", "source", "client_time", "event",
  "puzzle", "elapsed_s", "data"];
const EVENTS = [
  "session_start", "tutorial_start", "tutorial_step", "tutorial_skip",
  "tutorial_done", "flower_intro", "puzzle_start", "hint", "rules_open",
  "flower_tip", "puzzle_complete", "all_done", "abandon",
  // FLOWER_CLARITY experiment
  "flower_key", "preview", "flower_fail", "hint_flower", "flower_intro_skip"
];
const MAX_BODY = 4000;

function doPost(e) {
  const body = e && e.postData && e.postData.contents;
  if (!body || body.length > MAX_BODY) return reply("rejected");

  let row;
  try { row = JSON.parse(body); } catch (err) { return reply("rejected"); }
  if (!row || EVENTS.indexOf(row.event) === -1) return reply("rejected");

  const elapsed = Math.max(0, Math.min(86400, Number(row.elapsed) || 0));
  const values = [
    new Date(),
    clean(row.sid, 16),
    clean(row.src, 24),
    clean(row.t, 32),
    row.event,
    clean(row.tier, 8),
    elapsed,
    clean(JSON.stringify(row.data || {}), 2000)
  ];

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    getSheet().appendRow(values);
  } finally {
    lock.releaseLock();
  }
  return reply("ok");
}

function clean(value, max) {
  let s = String(value == null ? "" : value).slice(0, max);
  if (/^[=+\-@\t\r]/.test(s)) s = "'" + s;   // stop formula injection
  return s;
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function reply(msg) {
  return ContentService.createTextOutput(msg);
}
