/**
 * Training app backend (Google Apps Script).
 * Serves index.html (fetched from GitHub) as a web app and reads/appends rows in this Sheet.
 * Only the tabs listed in TABS can be touched.
 */
const SHEET_ID = '161cCMpF8Vz5_4aIXZZnqEsewMcRUwJ8t69GJA2k1IVQ';
const TABS = ['Log', 'Daily', 'Food', 'Goals', 'GoalLog', 'Plan', 'PlanOverride', 'Settings', 'Exercises', 'Blocks', '_check'];

const GH_OWNER = 'brandimaybryant';
const GH_REPO = 'TrainingTracker';
const GH_BRANCH = 'main';
const GH_FILE = 'index.html';
// The read-only GitHub token lives in Project Settings > Script properties as GH_TOKEN.

function loadPage_() {
  const cache = CacheService.getScriptCache();
  const fresh = cache.get('page');
  if (fresh) return fresh;
  const token = PropertiesService.getScriptProperties().getProperty('GH_TOKEN');
  if (!token) throw new Error('Script property GH_TOKEN is missing.');
  const url = 'https://api.github.com/repos/' + GH_OWNER + '/' + GH_REPO + '/contents/' + GH_FILE + '?ref=' + GH_BRANCH;
  const res = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + token, Accept: 'application/vnd.github.raw+json', 'X-GitHub-Api-Version': '2022-11-28' },
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) throw new Error('GitHub answered ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200));
  const html = res.getContentText();
  cache.put('page', html.length < 90000 ? html : '', 20); // short cache: updates show within ~20 s
  return html;
}

function doGet() {
  let html;
  try {
    html = loadPage_();
  } catch (e) {
    html = '<meta name="viewport" content="width=device-width,initial-scale=1"><body style="font-family:system-ui;padding:24px">' +
      '<h2>Could not load the app</h2><p>' + String(e.message).replace(/</g, '&lt;') + '</p></body>';
  }
  return HtmlService.createHtmlOutput(html)
    .setTitle('Training')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Run once from the editor to grant the permission to contact GitHub. */
function authorize() {
  return loadPage_().length;
}

function sheet_(name) {
  if (TABS.indexOf(name) < 0) throw new Error('Unknown tab: ' + name);
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(name);
  if (!sh) throw new Error('Tab not found: ' + name);
  return sh;
}

function clean_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ss");
  return v;
}

/** Returns all rows of a tab as objects keyed by header. */
function apiRead(name) {
  const sh = sheet_(name);
  const last = sh.getLastRow();
  const cols = sh.getLastColumn();
  if (last < 1 || cols < 1) return [];
  const vals = sh.getRange(1, 1, last, cols).getValues();
  const head = vals[0];
  return vals.slice(1)
    .filter(function (r) { return r.some(function (c) { return c !== ''; }); })
    .map(function (r) {
      const o = {};
      head.forEach(function (h, i) { o[h] = clean_(r[i]); });
      return o;
    });
}

/** Appends row objects (keyed by header) to the end of a tab. Never edits existing rows. */
function apiAppend(name, rows) {
  if (!Array.isArray(rows) || !rows.length) return 0;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(name);
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const out = rows.map(function (o) {
      return head.map(function (h) { return o[h] === undefined || o[h] === null ? '' : o[h]; });
    });
    const start = sh.getLastRow() + 1;
    sh.getRange(start, 1, out.length, head.length).setValues(out);
    return out.length;
  } finally {
    lock.releaseLock();
  }
}

/** Row counts per tab, used by the connection check. */
function apiStatus() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  return TABS.map(function (t) {
    const sh = ss.getSheetByName(t);
    return { tab: t, rows: sh ? Math.max(0, sh.getLastRow() - 1) : null };
  });
}

/**
 * "Fix a mistake" for one plan version: removes all Plan rows with this valid_from
 * and writes the replacement rows. Only the Plan tab can be replaced this way.
 */
function apiReplacePlanVersion(validFrom, rows) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_('Plan');
    const last = sh.getLastRow();
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    if (last > 1) {
      const col = sh.getRange(2, 1, last - 1, 1).getValues();
      for (let i = col.length - 1; i >= 0; i--) {
        const v = col[i][0] instanceof Date
          ? Utilities.formatDate(col[i][0], Session.getScriptTimeZone(), 'yyyy-MM-dd')
          : String(col[i][0]).slice(0, 10);
        if (v === validFrom) sh.deleteRow(i + 2);
      }
    }
    const out = rows.map(function (o) {
      return head.map(function (h) { return o[h] === undefined || o[h] === null ? '' : o[h]; });
    });
    if (out.length) sh.getRange(sh.getLastRow() + 1, 1, out.length, head.length).setValues(out);
    return out.length;
  } finally {
    lock.releaseLock();
  }
}
