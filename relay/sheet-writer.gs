/**
 * Set by Set — sheet writer (Google Apps Script).
 *
 * The relay only READS. Google has no anonymous way to write to a sheet, so
 * writing has to run as somebody who actually holds edit rights. That is what
 * this is: a tiny web app deployed "Execute as: me", so every write it makes
 * carries the deploying account's permission on the spreadsheet.
 *
 * There are two ways to run it. Pick one.
 *
 * ── ONE ATHLETE (simplest) ───────────────────────────────────────────────────
 * Fill in SHEET_ID and TOKEN. Leave CLIENTS empty. The writer will only ever
 * touch that one spreadsheet.
 *
 * ── A COACH WITH SEVERAL ATHLETES ────────────────────────────────────────────
 * Leave SHEET_ID and TOKEN blank and fill in CLIENTS instead: one line per
 * athlete, their sheet id on the left, a token you invent for them on the
 * right. Deploy once. Every athlete gets the SAME /exec address but their OWN
 * token, and a token only ever unlocks the sheet sitting next to it — athlete
 * A cannot write into athlete B's sheet even if she learns the id.
 *
 * Adding an athlete later: add a line, then Deploy → Manage deployments →
 * edit → Version: New version → Deploy. The /exec address does not change.
 *
 * The account that deploys this must have Editor access to every sheet listed.
 * For a coach that is usually automatic, since the coach made the sheets.
 *
 * ── Setup ────────────────────────────────────────────────────────────────────
 * 1. script.google.com → New project. Paste this in, replacing everything.
 * 2. Fill in EITHER SHEET_ID + TOKEN, OR CLIENTS (see above).
 *      A sheet id is the long string in the sheet's URL between /d/ and /edit.
 *      A token is any long random string you invent.
 * 3. Deploy → New deployment → type "Web app".
 *      Execute as:     Me
 *      Who has access: Anyone        ← not "Anyone with a Google account"
 *    Deploy, approve the prompt, copy the /exec URL.
 * 4. In the app: Connect your sheet → Auto-fill the sheet → paste the /exec
 *    URL and that athlete's token → Save.
 *
 * Open the /exec URL in a browser at any time to check it is alive.
 *
 * ── What it will and will not do ─────────────────────────────────────────────
 * It writes single cells named by row and column, and nothing else. It refuses
 * to touch a cell that currently holds a formula, so volume and percentage
 * columns cannot be clobbered by a bad request. It will only open a sheet that
 * is named in the configuration below.
 *
 * ── Be aware ─────────────────────────────────────────────────────────────────
 * "Who has access: Anyone" means anyone holding the URL *and* a valid token can
 * write to the matching sheet. Keep tokens out of anything public — the app
 * asks each athlete to type theirs in on the phone precisely so it never has to
 * live in the source. If one leaks, change that athlete's line and redeploy;
 * the others are unaffected.
 */

/* ── one-athlete mode ─────────────────────────────────────────────────────── */
var SHEET_ID = '';
var TOKEN = '';

/* ── coach mode: 'sheet id': 'that athlete's token' ───────────────────────── */
var CLIENTS = {
  // '1AbCdEf...ZigaSheetId': 'sbs-a-long-random-string-for-ziga',
  // '1XyZ123...AnnaSheetId': 'sbs-a-different-random-string-for-anna',
};

var MAX_EDITS = 2000;
var MAX_ROW = 20000;
var MAX_COL = 200;

function activeClients_() {
  var out = {};
  for (var id in CLIENTS) {
    if (id && CLIENTS[id] && id.indexOf('...') < 0) out[id] = CLIENTS[id];
  }
  return out;
}

/* Decide which spreadsheet this request is allowed to touch, or why not. */
function authorise_(sheetId, token) {
  var clients = activeClients_();
  var ids = Object.keys(clients);

  if (ids.length) {
    if (!sheetId) return { error: 'The app did not say which sheet to write to. Reconnect the sheet in the app.' };
    if (!clients[sheetId]) return { error: 'That sheet is not set up on this writer. Ask your coach to add it.' };
    if (token !== clients[sheetId]) return { error: 'Wrong token for that sheet.' };
    return { id: sheetId };
  }

  if (!TOKEN || !SHEET_ID) {
    return { error: 'This writer has no sheet configured yet. Fill in SHEET_ID and TOKEN, or CLIENTS, and redeploy.' };
  }
  if (token !== TOKEN) return { error: 'Wrong token.' };
  if (sheetId && sheetId !== SHEET_ID) return { error: 'This writer is set up for a different spreadsheet.' };
  return { id: SHEET_ID };
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (err) {
    return out({ ok: false, error: 'The sheet was busy. Try again in a moment.' });
  }

  try {
    if (!e || !e.postData || !e.postData.contents) return out({ ok: false, error: 'Empty request.' });

    var body;
    try {
      body = JSON.parse(e.postData.contents);
    } catch (err) {
      return out({ ok: false, error: 'Body was not JSON.' });
    }

    var auth = authorise_(String(body.sheetId || ''), String(body.token || ''));
    if (auth.error) return out({ ok: false, error: auth.error });

    var edits = body.edits;
    if (!edits || !edits.length) return out({ ok: false, error: 'No cells to write.' });
    if (edits.length > MAX_EDITS) return out({ ok: false, error: 'Too many cells in one request.' });

    var ss;
    try {
      ss = SpreadsheetApp.openById(auth.id);
    } catch (err) {
      return out({ ok: false, error: 'Cannot open that spreadsheet. The account this script runs as needs Editor access to it.' });
    }

    var written = 0, skipped = 0, tabs = {};

    for (var i = 0; i < edits.length; i++) {
      var ed = edits[i];
      var r = Number(ed.r), c = Number(ed.c);
      if (!(r >= 1 && r <= MAX_ROW && c >= 1 && c <= MAX_COL)) { skipped++; continue; }

      var name = String(ed.tab || '');
      if (!tabs[name]) {
        var sh = ss.getSheetByName(name);
        if (!sh) return out({ ok: false, error: 'No tab named "' + name + '" in that sheet.' });
        tabs[name] = sh;
      }

      var cell = tabs[name].getRange(r, c);
      /* Never overwrite a formula — that is the coach's arithmetic, not our data. */
      if (cell.getFormula()) { skipped++; continue; }

      var v = ed.v;
      if (v === null || v === undefined) { skipped++; continue; }
      cell.setValue(v);
      written++;
    }

    SpreadsheetApp.flush();
    return out({ ok: true, written: written, skipped: skipped });
  } catch (err) {
    return out({ ok: false, error: String((err && err.message) || err) });
  } finally {
    try { lock.releaseLock(); } catch (err2) {}
  }
}

/* A plain GET is handy for checking the deployment is alive. It reports how
   many sheets are configured, never which ones, and never a token. */
function doGet() {
  var n = Object.keys(activeClients_()).length;
  return out({
    ok: true,
    service: 'set-by-set sheet writer',
    mode: n ? 'coach' : 'single',
    sheets: n ? n : ((SHEET_ID && TOKEN) ? 1 : 0),
    ready: n > 0 || !!(SHEET_ID && TOKEN)
  });
}

function out(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
