/**
 * C100 candidate review: sign-in and scoring service.
 *
 * Paste this whole file into the Apps Script editor of the "C100 Candidate Review: Site Database"
 * Google Sheet (Extensions > Apps Script), then Deploy > New deployment > Web app,
 * Execute as: Me, Who has access: Anyone.
 *
 * The sheet's Reviewers tab is the access list. A row with Active set to No loses access at once.
 * Candidate profiles are read from a private JSON file in the owner's Google Drive: the file named in
 * the Config tab's cell B1, or DATA_FILE_ID if that cell is empty.
 * Nothing here is shared publicly: the web page holds no candidate data and only gets it
 * after a reviewer signs in with a one-time code sent to their email.
 */

var DATA_FILE_ID = '1D5PY2I-vTycB4olMqLAoZ22RufkbwQ97';
var SESSION_END = new Date('2027-01-12T08:00:00Z'); // sign-ins last through Jan 11, 2027 (Pacific)
var CODE_SECONDS = 600;                              // a code works for 10 minutes
var MAX_TRIES = 5;                                   // wrong guesses before a code stops working
var MAX_CODES = 5;                                   // codes per email per 10 minutes
var CRIT = ['m', 'e', 'd', 'l'];
var CRIT_LABELS = ['Mission alignment', 'Expertise gap filled', 'Diversity contribution', 'Likely engagement'];
var RECS = ['Advance', 'Hold', 'Decline'];
var SITE_NAME = 'C100 candidate review';

function doGet() {
  return out_({ ok: true, service: 'c100-review' });
}

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ error: 'bad_request' }); }
  try {
    switch (req.action) {
      case 'requestCode': return out_(requestCode_(req));
      case 'verify': return out_(verify_(req));
      case 'load': return out_(load_(req));
      case 'save': return out_(save_(req));
      case 'all': return out_(all_(req));
      case 'signout': return out_(signout_(req));
    }
    return out_({ error: 'bad_request' });
  } catch (err) {
    if (err && err.code) return out_({ error: err.code });
    console.error(err);
    return out_({ error: 'server' });
  }
}

/* ---------- sign-in ---------- */

function requestCode_(req) {
  var email = norm_(req.email);
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { ok: true };
  var cache = CacheService.getScriptCache();
  var rlKey = 'rl:' + hash_(email);
  var sent = Number(cache.get(rlKey) || 0);
  if (sent >= MAX_CODES) throw fail_('rate_limited');
  cache.put(rlKey, String(sent + 1), CODE_SECONDS);
  var who = reviewers_()[email];
  if (!who) return { ok: true }; // same answer either way, so the page never reveals who is on the list
  var code = sixDigits_();
  cache.put('code:' + hash_(email), JSON.stringify({ h: hash_(code), tries: 0 }), CODE_SECONDS);
  MailApp.sendEmail({
    to: email,
    subject: 'Your ' + SITE_NAME + ' sign-in code: ' + code,
    body: 'Hi ' + who.name + ',\n\n' +
      'Your sign-in code for the ' + SITE_NAME + ' page is ' + code + '.\n\n' +
      'It works for 10 minutes. If you didn\'t ask for it, you can ignore this email.\n',
    name: SITE_NAME
  });
  return { ok: true };
}

function verify_(req) {
  var email = norm_(req.email);
  var code = String(req.code || '').replace(/\D/g, '');
  var cache = CacheService.getScriptCache();
  var key = 'code:' + hash_(email);
  var raw = cache.get(key);
  if (!raw) throw fail_('expired');
  var rec = JSON.parse(raw);
  if (rec.tries >= MAX_TRIES) { cache.remove(key); throw fail_('expired'); }
  if (hash_(code) !== rec.h) {
    rec.tries++;
    cache.put(key, JSON.stringify(rec), CODE_SECONDS);
    throw fail_('wrong_code');
  }
  cache.remove(key);
  var who = reviewers_()[email];
  if (!who) throw fail_('expired');
  var token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    sheet_('Sessions', ['Session (hashed)', 'Email', 'Signed in', 'Ends']).appendRow([hash_(token), email, new Date(), SESSION_END]);
  } finally { lock.releaseLock(); }
  return { token: token, name: who.name, owner: who.owner };
}

function signout_(req) {
  var h = hash_(String(req.token || ''));
  CacheService.getScriptCache().remove('sess:' + h);
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = sheet_('Sessions');
    var v = sh.getDataRange().getValues();
    for (var i = v.length - 1; i >= 1; i--) if (v[i][0] === h) sh.deleteRow(i + 1);
  } finally { lock.releaseLock(); }
  return { ok: true };
}

/** Returns the signed-in reviewer, or throws 'auth'. */
function auth_(req) {
  var token = String(req.token || '');
  if (token.length < 40) throw fail_('auth');
  var h = hash_(token);
  if (new Date() > SESSION_END) throw fail_('auth');
  var cache = CacheService.getScriptCache();
  var email = cache.get('sess:' + h);
  if (!email) {
    var v = sheet_('Sessions', ['Session (hashed)', 'Email', 'Signed in', 'Ends']).getDataRange().getValues();
    for (var i = 1; i < v.length; i++) if (v[i][0] === h) { email = v[i][1]; break; }
    if (!email) throw fail_('auth');
    cache.put('sess:' + h, email, 21600);
  }
  var who = reviewers_()[norm_(email)];
  if (!who) throw fail_('auth'); // removed or set to inactive on the Reviewers tab
  return who;
}

/* ---------- data and scores ---------- */

function load_(req) {
  var who = auth_(req);
  var row = findScoreRow_(who.email);
  return { me: { name: who.name, owner: who.owner }, D: candidates_(), s: row ? parse_(row.json) : {} };
}

function save_(req) {
  var who = auth_(req);
  var D = candidates_();
  var ids = {};
  D.cands.forEach(function (c) { ids[c.id] = c; });
  var clean = {};
  var s = req.s && typeof req.s === 'object' ? req.s : {};
  Object.keys(s).forEach(function (id) {
    if (!ids[id]) return;
    var e = s[id] || {}, o = {};
    CRIT.forEach(function (k) { var n = Number(e[k]); if (n >= 1 && n <= 5 && Math.floor(n) === n) o[k] = n; });
    if (RECS.indexOf(e.rec) >= 0) o.rec = e.rec;
    if (typeof e.note === 'string' && e.note.trim()) o.note = e.note.slice(0, 2000);
    if (e.sub === true) o.sub = true;
    if (Object.keys(o).length) clean[id] = o;
  });
  var json = JSON.stringify(clean);
  if (json.length > 45000) throw fail_('bad_request');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = sheet_('Scores', ['Email', 'Name', 'Scores (raw)', 'Updated']);
    var row = findScoreRow_(who.email);
    if (row) sh.getRange(row.index, 1, 1, 4).setValues([[who.email, who.name, json, new Date()]]);
    else sh.appendRow([who.email, who.name, json, new Date()]);
    writeTable_(D);
  } finally { lock.releaseLock(); }
  return { ok: true };
}

function all_(req) {
  var who = auth_(req);
  if (!who.owner) throw fail_('forbidden');
  var v = sheet_('Scores', ['Email', 'Name', 'Scores (raw)', 'Updated']).getDataRange().getValues();
  var revs = [];
  for (var i = 1; i < v.length; i++) if (v[i][0]) revs.push({ id: String(v[i][0]), name: String(v[i][1] || v[i][0]), s: parse_(v[i][2]) });
  return { reviewers: revs };
}

/** Rewrites the readable "Scores table" tab: one row per reviewer and candidate. */
function writeTable_(D) {
  var names = {};
  D.cands.forEach(function (c) { names[c.id] = c.key || c.name; });
  var v = sheet_('Scores', ['Email', 'Name', 'Scores (raw)', 'Updated']).getDataRange().getValues();
  var rows = [];
  for (var i = 1; i < v.length; i++) {
    var s = parse_(v[i][2]);
    Object.keys(s).forEach(function (id) {
      var e = s[id];
      var n = CRIT.filter(function (k) { return e[k] >= 1; }).length;
      var total = CRIT.reduce(function (a, k) { return a + (e[k] || 0); }, 0);
      rows.push([v[i][1], names[id] || id].concat(CRIT.map(function (k) { return e[k] || ''; }),
        [n === 4 ? total : '', e.rec || '', e.sub ? 'Yes' : 'No', e.note || '', v[i][3]]));
    });
  }
  rows.sort(function (a, b) { return String(a[1]).localeCompare(String(b[1])) || String(a[0]).localeCompare(String(b[0])); });
  var head = ['Reviewer', 'Candidate'].concat(CRIT_LABELS, ['Total of 20', 'Recommendation', 'Submitted', 'Comment', 'Updated']);
  var sh = sheet_('Scores table', head);
  sh.clearContents();
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows);
  sh.setFrozenRows(1);
}

function dataFileId_() {
  // The Config tab's cell B1 can name a newer data file, so the data can change without a redeploy.
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Config');
    if (sh) {
      var v = String(sh.getRange('B1').getValue()).trim();
      if (/^[A-Za-z0-9_-]{20,}$/.test(v)) return v;
    }
  } catch (err) {}
  return DATA_FILE_ID;
}

function candidates_() {
  var id = dataFileId_(), pre = 'data:' + id + ':';
  var cache = CacheService.getScriptCache();
  var parts = Number(cache.get(pre + 'n') || 0);
  if (parts) {
    var keys = []; for (var i = 0; i < parts; i++) keys.push(pre + i);
    var got = cache.getAll(keys);
    if (Object.keys(got).length === parts) return JSON.parse(keys.map(function (k) { return got[k]; }).join(''));
  }
  var text = DriveApp.getFileById(id).getBlob().getDataAsString('UTF-8');
  var chunk = 30000, put = {}, n = Math.ceil(text.length / chunk);
  for (var j = 0; j < n; j++) put[pre + j] = text.slice(j * chunk, (j + 1) * chunk);
  try { cache.putAll(put, 3600); cache.put(pre + 'n', String(n), 3600); } catch (err) {}
  return JSON.parse(text);
}

/** Run this from the editor if the page ever needs to reread the candidate data at once. */
function clearDataCache() {
  CacheService.getScriptCache().remove('data:' + dataFileId_() + ':n');
}

/* ---------- helpers ---------- */

function reviewers_() {
  var v = sheet_('Reviewers', ['Email', 'Name', 'Role', 'Active']).getDataRange().getValues();
  var m = {};
  for (var i = 1; i < v.length; i++) {
    var email = norm_(v[i][0]);
    if (!email) continue;
    var active = String(v[i][3]).trim().toLowerCase();
    if (active === 'no' || active === 'false') continue;
    m[email] = { email: email, name: String(v[i][1] || email).trim(), owner: String(v[i][2]).trim().toLowerCase() === 'owner' };
  }
  return m;
}

function findScoreRow_(email) {
  var v = sheet_('Scores', ['Email', 'Name', 'Scores (raw)', 'Updated']).getDataRange().getValues();
  for (var i = 1; i < v.length; i++) if (norm_(v[i][0]) === email) return { index: i + 1, json: v[i][2] };
  return null;
}

function sheet_(name, header) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); if (header) { sh.appendRow(header); sh.setFrozenRows(1); } }
  return sh;
}

function salt_() {
  var p = PropertiesService.getScriptProperties();
  var s = p.getProperty('SALT');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('SALT', s); }
  return s;
}

function hash_(s) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s) + '|' + salt_(), Utilities.Charset.UTF_8));
}

function sixDigits_() {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Date.now());
  var n = ((b[0] & 0xff) << 24 | (b[1] & 0xff) << 16 | (b[2] & 0xff) << 8 | (b[3] & 0xff)) >>> 0;
  return ('000000' + (n % 1000000)).slice(-6);
}

function norm_(e) { return String(e || '').trim().toLowerCase(); }
function parse_(j) { try { var o = JSON.parse(j); return o && typeof o === 'object' ? o : {}; } catch (e) { return {}; } }
function fail_(code) { var e = new Error(code); e.code = code; return e; }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/** Run once from the editor (select "setup", press Run) to grant permissions and check the data file. */
function setup() {
  salt_();
  sheet_('Reviewers', ['Email', 'Name', 'Role', 'Active']);
  sheet_('Scores', ['Email', 'Name', 'Scores (raw)', 'Updated']);
  sheet_('Sessions', ['Session (hashed)', 'Email', 'Signed in', 'Ends']);
  var D = candidates_();
  MailApp.getRemainingDailyQuota();
  Logger.log('Ready: ' + D.cands.length + ' candidates loaded, ' + Object.keys(reviewers_()).length + ' reviewers on the list.');
}
