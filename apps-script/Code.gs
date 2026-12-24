/**
 * TactNote — Google Sheet backend (Google Apps Script) · multi-user with login
 * Created by Ajmeroli for SSKL
 *
 * 1. Open your Google Sheet > Extensions > Apps Script, replace all code with this file. Save.
 * 2. Run setup() once (approve permissions). It creates the Users tab and the default admin:
 *        user: ajmer   password: 123456   → change it in the app (Settings → My account)
 *    Existing data (from the single-user version) is assigned to user "ajmer".
 * 3. Deploy > Manage deployments > Edit > Version: New version > Deploy
 *    (first time: Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone)
 * 4. Paste the /exec Web app URL into the app's login screen (⚙ Server) — or into API_URL in index.html.
 */

var SHEETS = {
  Tasks:      ['TaskID','Task','Category','Priority','Date','ReminderTime','Deadline','People','Status','CompletedOn','TotalMinutes','Notes','CreatedOn','UpdatedOn','Owner'],
  StatusLog:  ['Timestamp','TaskID','Task','FromStatus','ToStatus','Owner'],
  TimeLog:    ['LogID','TaskID','Task','Category','Date','Start','End','Minutes','Source','Note','Owner'],
  Recordings: ['RecID','TaskID','Task','Date','Start','End','Minutes','FileName','FileUrl','Owner','Group','Part','Parts','Offset','TStatus','TJsonId','TDocUrl','TSummary','TFinalId'],
  People:     ['Name','Active','Owner'],
  Categories: ['Name','Active','Owner'],
  Users:      ['Username','Name','Role','Active','Email','Salt','PassHash','CreatedOn','LastLogin']
};
var DEFAULT_CATEGORIES = ['Planning & Analysis','MIS / Reports','Buyer Follow-up','Store Review','Director Ad-hoc','Meeting','Tools & Automation','Team / Interns','Personal'];
var DEFAULT_ADMIN = { user: 'ajmer', pass: '123456', name: 'Ajmer' };
var WEB_SESSION_HOURS = 1;      // web app: sign in again after 1 hour
var APP_SESSION_DAYS = 180;     // Android app: stays signed in (fingerprint unlock), password again after 180 days or manual sign-out
var MAX_FAILS = 5, LOCK_MIN = 15;

/* ---------- Meeting transcription (Google Gemini) ----------
   Admin pastes the Gemini API key in the app (Settings → Meeting transcription).
   First model that works is used; edit this list if Google renames models. */
var GEMINI_MODELS = ['gemini-3-flash-preview', 'gemini-2.5-flash'];
var VOCAB = 'SSKL, Kalamandir (KM), Kancheepuram Varamahalakshmi (VML), KLM Fashion Mall (KLM), Brand Mandir (MND), Valli Silks, ' +
  'PATTU (silk sarees), VF (variety fashion), HL (handloom), LF (low fancy), MENS, KIDS, RDM (ladies apparel), INW (innerwear), ' +
  'LTL stores, new stores, GOLY, ABP target, ABV, ABS, conversion %, footfall, walk-ins, MBQ, GIT, KKU, FS1, FS2, OS1, OS2, OS3, ' +
  'markdown, liquidation, indent, PO, buyer, vendor, AM (area manager), supervisor, incharge, lakh, crore, Tamil Nadu, Karnataka, Telangana, Andhra Pradesh';
var TZ = Session.getScriptTimeZone() || 'Asia/Kolkata';

/* ================= one-time setup / upgrade ================= */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS).forEach(function (name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    var h = SHEETS[name];
    if (sh.getMaxColumns() < h.length) sh.insertColumnsAfter(sh.getMaxColumns(), h.length - sh.getMaxColumns());
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#1f2937').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, sh.getMaxRows() - 1, h.length).setNumberFormat('@');
    // upgrade: rows from the single-user version get Owner = default admin
    var oc = h.indexOf('Owner');
    if (oc >= 0 && sh.getLastRow() > 1) {
      var rng = sh.getRange(2, oc + 1, sh.getLastRow() - 1, 1), v = rng.getValues(), ch = false;
      v.forEach(function (r) { if (!r[0]) { r[0] = DEFAULT_ADMIN.user; ch = true; } });
      if (ch) rng.setValues(v);
    }
  });
  var s1 = ss.getSheetByName('Sheet1'); if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  ss.getSheetByName('Users').hideSheet();

  if (!readObjects('Users').length) {
    createUser({ Username: DEFAULT_ADMIN.user, Name: DEFAULT_ADMIN.name, Role: 'admin', password: DEFAULT_ADMIN.pass });
  }
  if (!readObjects('Categories').some(function (c) { return c.Owner === DEFAULT_ADMIN.user; })) seedCategories(DEFAULT_ADMIN.user);

  var p = PropertiesService.getScriptProperties();
  if (!p.getProperty('FOLDER_ID')) p.setProperty('FOLDER_ID', DriveApp.createFolder('TactNote Recordings').getId());
  p.deleteProperty('SCHEMA'); ensureSchema();
  ScriptApp.getProjectTriggers(); UrlFetchApp; DocumentApp;   // asks for trigger / internet / Docs permission once
  Logger.log('Setup done. Admin login → user: ' + DEFAULT_ADMIN.user + '  password: ' + DEFAULT_ADMIN.pass + '  (change it in the app)');
}

/** Emergency: reset a user's password from the script editor. Edit the two values, then Run. */
function resetPasswordManually() {
  var USER = 'ajmer', NEW_PASSWORD = '123456';
  setPassword(USER, NEW_PASSWORD); revokeSessions(USER);
  Logger.log('Password reset for ' + USER);
}

/** Optional: 9 AM email of pending tasks to every user who has an Email. Run once. */
function installDailyEmail() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'dailyEmail') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('dailyEmail').timeBased().everyDays(1).atHour(9).create();
}
function dailyEmail() {
  var today = fmtDate(new Date()), all = readObjects('Tasks');
  readObjects('Users').forEach(function (u) {
    if (u.Active === 'N' || !u.Email) return;
    var open = all.filter(function (t) { return t.Owner === u.Username && t.Status !== 'Completed' && t.Status !== 'Cancelled'; });
    if (!open.length) return;
    open.sort(function (a, b) { return (a.Deadline || '9999') < (b.Deadline || '9999') ? -1 : 1; });
    var rows = open.map(function (t) {
      var od = t.Deadline && t.Deadline < today;
      return '<tr><td>' + esc(t.Task) + '</td><td>' + esc(t.Category) + '</td><td>' + esc(t.Status) + '</td><td style="color:' + (od ? '#dc2626' : '#111') + '">' + (t.Deadline || '-') + (od ? ' (OVERDUE)' : '') + '</td><td>' + esc(t.People) + '</td></tr>';
    }).join('');
    MailApp.sendEmail({ to: u.Email, subject: 'TactNote — ' + open.length + ' pending task(s) · ' + today,
      htmlBody: '<p>Hi ' + esc(u.Name || u.Username) + ',</p><table border="1" cellpadding="6" style="border-collapse:collapse;font-family:Arial;font-size:13px"><tr style="background:#1f2937;color:#fff"><th>Task</th><th>Category</th><th>Status</th><th>Deadline</th><th>People</th></tr>' + rows + '</table><p style="color:#bbb;font-size:9px">Created by Ajmeroli for SSKL</p>' });
  });
}

/* ================= API ================= */
function doGet() { return json({ ok: true, app: 'TactNote', time: new Date().toISOString() }); }

function doPost(e) {
  try {
    ensureSchema();
    var req = JSON.parse(e.postData.contents), d = req.data || {};
    if (req.action === 'ping') return json({ ok: true, result: 'pong' });
    if (req.action === 'login') return json(login(d));
    var me = getSession(req.session);
    if (!me) return json({ ok: false, error: 'SESSION_EXPIRED' });
    if (req.action === 'logout') { PropertiesService.getScriptProperties().deleteProperty('S_' + req.session); return json({ ok: true, result: true }); }
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      var out;
      switch (req.action) {
        case 'bootstrap':      out = bootstrap(me); break;
        case 'batch':          out = (d.ops || []).map(function (op) { return runOp(me, op); }); break;
        case 'sync':           (d.ops || []).forEach(function (op) { runOp(me, op); }); out = bootstrap(me); break;   // save + refresh in one trip
        case 'deleteMeeting':  out = deleteMeeting(me, d); break;
        case 'uploadRec':      out = uploadRec(me, d); break;
        case 'changePassword': out = changePassword(me, d); break;
        case 'listUsers':      admin(me); out = listUsers(); break;
        case 'saveUser':       admin(me); out = saveUser(me, d); break;
        case 'setGeminiKey':   admin(me); PropertiesService.getScriptProperties().setProperty('GEMINI_KEY', String(d.key || '').trim()); out = testGemini(); break;
        case 'getTranscript':  out = getTranscript(me, d.Group); break;
        case 'retryTranscript':out = retryTranscript(me, d.Group); break;
        default: out = runOp(me, req);
      }
      return json({ ok: true, result: out });
    } finally { lock.releaseLock(); }
  } catch (err) { return json({ ok: false, error: String(err && err.message || err) }); }
}
function runOp(me, op) {
  var d = op.data || {};
  switch (op.action) {
    case 'saveTask':    return saveTask(me, d);
    case 'deleteTask':  return deleteTask(me, d.TaskID);
    case 'addTime':     return addTime(me, d);
    case 'saveMasters': return saveMasters(me, d);
    case 'uploadRec':   return uploadRec(me, d);
  }
  throw new Error('Unknown action ' + op.action);
}
function admin(me) { if (me.role !== 'admin') throw new Error('Admin only'); }

/* ================= auth ================= */
function login(d) {
  var uname = String(d.username || '').trim().toLowerCase(), cache = CacheService.getScriptCache(), fk = 'fail_' + uname;
  var fails = Number(cache.get(fk) || 0);
  if (fails >= MAX_FAILS) return { ok: false, error: 'Too many wrong attempts. Try again in ' + LOCK_MIN + ' minutes.' };
  var row = userRow(uname), u = row ? rowToObj(SHEETS.Users, sheet('Users').getRange(row, 1, 1, SHEETS.Users.length).getValues()[0]) : null;
  if (!u || u.Active === 'N' || hash(u.Salt, String(d.password || '')) !== u.PassHash) {
    cache.put(fk, String(fails + 1), LOCK_MIN * 60);
    return { ok: false, error: 'WRONG_LOGIN' };
  }
  cache.remove(fk);
  var token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  var app = d.platform === 'android';
  var exp = Date.now() + (app ? APP_SESSION_DAYS * 864e5 : WEB_SESSION_HOURS * 36e5);
  var props = PropertiesService.getScriptProperties();
  props.setProperty('S_' + token, JSON.stringify({ u: u.Username, exp: exp, p: app ? 'android' : 'web' }));
  sheet('Users').getRange(row, SHEETS.Users.indexOf('LastLogin') + 1).setValue(stamp());
  cleanSessions();
  return { ok: true, result: { token: token, exp: exp,
    user: { Username: u.Username, Name: u.Name || u.Username, Role: u.Role || 'user' },
    defaultPw: String(d.password) === DEFAULT_ADMIN.pass } };
}
function getSession(token) {
  if (!token) return null;
  var raw = PropertiesService.getScriptProperties().getProperty('S_' + token); if (!raw) return null;
  var s = JSON.parse(raw); if (s.exp < Date.now()) return null;
  var row = userRow(s.u); if (!row) return null;
  var u = rowToObj(SHEETS.Users, sheet('Users').getRange(row, 1, 1, SHEETS.Users.length).getValues()[0]);
  if (u.Active === 'N') return null;
  return { user: u.Username, role: u.Role || 'user', name: u.Name };
}
function changePassword(me, d) {
  var row = userRow(me.user), u = rowToObj(SHEETS.Users, sheet('Users').getRange(row, 1, 1, SHEETS.Users.length).getValues()[0]);
  if (hash(u.Salt, String(d.old || '')) !== u.PassHash) throw new Error('Current password is wrong');
  if (String(d.new || '').length < 6) throw new Error('New password must be at least 6 characters');
  setPassword(me.user, d.new);
  return true;
}
function listUsers() {
  return readObjects('Users').map(function (u) { return { Username: u.Username, Name: u.Name, Role: u.Role, Active: u.Active, Email: u.Email, CreatedOn: u.CreatedOn, LastLogin: u.LastLogin }; });
}
function saveUser(me, d) {
  var uname = String(d.Username || '').trim().toLowerCase(), row = userRow(uname);
  if (!row) {
    if (!/^[a-z0-9._-]{3,20}$/.test(uname)) throw new Error('User ID: 3–20 letters/numbers, no spaces');
    if (String(d.password || '').length < 6) throw new Error('Password must be at least 6 characters');
    createUser({ Username: uname, Name: d.Name || uname, Role: d.Role === 'admin' ? 'admin' : 'user', Email: d.Email || '', password: d.password });
    seedCategories(uname);
    return { created: uname };
  }
  if (uname === me.user && (d.Active === 'N' || d.Role === 'user')) throw new Error('You cannot deactivate or demote yourself');
  var sh = sheet('Users'), h = SHEETS.Users;
  ['Name', 'Role', 'Active', 'Email'].forEach(function (k) { if (d[k] != null) sh.getRange(row, h.indexOf(k) + 1).setValue(String(d[k])); });
  if (d.password) { if (String(d.password).length < 6) throw new Error('Password must be at least 6 characters'); setPassword(uname, d.password); }
  if (d.password || d.Active === 'N') revokeSessions(uname);
  return { updated: uname };
}
function createUser(u) {
  var salt = Utilities.getUuid();
  sheet('Users').appendRow([u.Username, u.Name || u.Username, u.Role || 'user', 'Y', u.Email || '', salt, hash(salt, u.password), stamp(), '']);
}
function setPassword(uname, pw) {
  var row = userRow(uname); if (!row) throw new Error('User not found');
  var salt = Utilities.getUuid(), sh = sheet('Users'), h = SHEETS.Users;
  sh.getRange(row, h.indexOf('Salt') + 1).setValue(salt);
  sh.getRange(row, h.indexOf('PassHash') + 1).setValue(hash(salt, pw));
}
function revokeSessions(uname) {
  var p = PropertiesService.getScriptProperties(), all = p.getProperties();
  Object.keys(all).forEach(function (k) { if (k.indexOf('S_') === 0) { try { if (JSON.parse(all[k]).u === uname) p.deleteProperty(k); } catch (e) {} } });
}
function cleanSessions() {
  var p = PropertiesService.getScriptProperties(), all = p.getProperties(), now = Date.now();
  Object.keys(all).forEach(function (k) { if (k.indexOf('S_') === 0) { try { if (JSON.parse(all[k]).exp < now) p.deleteProperty(k); } catch (e) { p.deleteProperty(k); } } });
}
function userRow(uname) {
  var sh = sheet('Users'); if (!sh || sh.getLastRow() < 2) return 0;
  var ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]).toLowerCase() === String(uname).toLowerCase()) return i + 2;
  return 0;
}
function hash(salt, pw) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}
function seedCategories(owner) {
  var sh = sheet('Categories');
  sh.getRange(sh.getLastRow() + 1, 1, DEFAULT_CATEGORIES.length, 3).setValues(DEFAULT_CATEGORIES.map(function (c) { return [c, 'Y', owner]; }));
}

/* ================= data (always filtered by Owner) ================= */
function mine(name, me) { return readObjects(name).filter(function (r) { return r.Owner === me.user; }); }
function bootstrap(me) {
  return {
    tasks: mine('Tasks', me),
    timelog: mine('TimeLog', me),
    recordings: mine('Recordings', me),
    statuslog: mine('StatusLog', me).slice(-500),
    people: mine('People', me).filter(function (r) { return r.Active !== 'N'; }).map(function (r) { return r.Name; }),
    categories: mine('Categories', me).filter(function (r) { return r.Active !== 'N'; }).map(function (r) { return r.Name; }),
    me: { Username: me.user, Name: me.name, Role: me.role },
    transcribeReady: !!geminiKey()
  };
}
function saveTask(me, t) {
  var sh = sheet('Tasks'), h = SHEETS.Tasks, row = findRow(sh, t.TaskID), now = stamp();
  var prev = row ? rowToObj(h, sh.getRange(row, 1, 1, h.length).getValues()[0]) : null;
  if (prev && prev.Owner !== me.user) throw new Error('Not your task');
  var prevStatus = prev ? prev.Status : '';
  if (t.Status === 'Completed' && prevStatus !== 'Completed') t.CompletedOn = t.CompletedOn || now;
  if (t.Status !== 'Completed') t.CompletedOn = '';
  t.CreatedOn = prev ? prev.CreatedOn : (t.CreatedOn || now);
  t.UpdatedOn = now; t.Owner = me.user;
  if (prev && !t.TotalMinutes) t.TotalMinutes = prev.TotalMinutes;
  var vals = [h.map(function (k) { return t[k] == null ? '' : String(t[k]); })];
  if (row) sh.getRange(row, 1, 1, h.length).setValues(vals); else sh.appendRow(vals[0]);
  if (prevStatus !== t.Status) sheet('StatusLog').appendRow([now, t.TaskID, t.Task, prevStatus || '(new)', t.Status, me.user]);
  return { TaskID: t.TaskID, CompletedOn: t.CompletedOn, UpdatedOn: now };
}
function deleteTask(me, id) {
  var sh = sheet('Tasks'), r = findRow(sh, id);
  if (r && sh.getRange(r, SHEETS.Tasks.indexOf('Owner') + 1).getValue() === me.user) sh.deleteRow(r);
  return { deleted: id };
}
function addTime(me, l) {
  var sh = sheet('TimeLog');
  if (findRow(sh, l.LogID)) return { dup: l.LogID };
  l.Owner = me.user;
  sh.appendRow(SHEETS.TimeLog.map(function (k) { return l[k] == null ? '' : String(l[k]); }));
  var total = mine('TimeLog', me).filter(function (x) { return x.TaskID === l.TaskID; })
    .reduce(function (s, x) { return s + (Number(x.Minutes) || 0); }, 0);
  var ts = sheet('Tasks'), r = findRow(ts, l.TaskID);
  if (r && ts.getRange(r, SHEETS.Tasks.indexOf('Owner') + 1).getValue() === me.user)
    ts.getRange(r, SHEETS.Tasks.indexOf('TotalMinutes') + 1).setValue(String(Math.round(total)));
  return { LogID: l.LogID, TotalMinutes: Math.round(total) };
}
/** Replaces only this user's People / Categories rows; other users' rows are kept. */
function saveMasters(me, d) {
  [['People', d.people], ['Categories', d.categories]].forEach(function (p) {
    if (!p[1]) return;
    var sh = sheet(p[0]);
    var keep = readObjects(p[0]).filter(function (r) { return r.Owner !== me.user; }).map(function (r) { return [r.Name, r.Active, r.Owner]; });
    var rows = keep.concat(p[1].map(function (n) { return [n, 'Y', me.user]; }));
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 3).clearContent();
    if (rows.length) sh.getRange(2, 1, rows.length, 3).setValues(rows);
  });
  return true;
}
function uploadRec(me, r) {
  var sh = sheet('Recordings'), existing = findRow(sh, r.RecID);
  if (existing) return { RecID: r.RecID, FileUrl: sh.getRange(existing, SHEETS.Recordings.indexOf('FileUrl') + 1).getValue() };
  var folder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
  var file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(r.base64), r.mime || 'audio/webm', me.user + '_' + r.FileName));
  r.FileUrl = file.getUrl(); r.Owner = me.user;
  r.Group = r.Group || r.RecID; r.Part = r.Part || 1; r.Parts = r.Parts || 1;
  r.TStatus = (r.transcribe && geminiKey()) ? 'Queued' : '';
  delete r.TJsonId; delete r.TDocUrl; delete r.TSummary; delete r.TFinalId;
  sh.appendRow(SHEETS.Recordings.map(function (k) { return r[k] == null ? '' : String(r[k]); }));
  if (r.TStatus === 'Queued') scheduleTranscripts(5);
  return { RecID: r.RecID, FileUrl: r.FileUrl, TStatus: r.TStatus };
}


/* ================= transcription pipeline =================
   Each meeting is recorded in ~8-minute parts (one Drive file each), because one Apps Script
   web request stops after ~60 seconds. A background trigger transcribes part by part, then joins
   the parts, writes the summary / decisions / action items, and saves a Google Doc. */
function geminiKey() { return PropertiesService.getScriptProperties().getProperty('GEMINI_KEY') || ''; }

function ensureSchema() {
  var p = PropertiesService.getScriptProperties();
  if (p.getProperty('SCHEMA') === '3') return;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS).forEach(function (name) {
    var sh = ss.getSheetByName(name); if (!sh) return;
    var h = SHEETS[name];
    if (sh.getMaxColumns() < h.length) sh.insertColumnsAfter(sh.getMaxColumns(), h.length - sh.getMaxColumns());
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#1f2937').setFontColor('#ffffff');
    sh.getRange(2, 1, sh.getMaxRows() - 1, h.length).setNumberFormat('@');
  });
  if (!p.getProperty('TFOLDER_ID')) p.setProperty('TFOLDER_ID', DriveApp.createFolder('TactNote Transcripts').getId());
  p.setProperty('SCHEMA', '3');
}

function scheduleTranscripts(sec) {
  var has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'processTranscripts'; });
  if (!has) ScriptApp.newTrigger('processTranscripts').timeBased().after((sec || 5) * 1000).create();
}

/** Background worker (time trigger). Runs ~4 minutes, then reschedules itself if work is left. */
function processTranscripts() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'processTranscripts') ScriptApp.deleteTrigger(t); });
  var t0 = Date.now();
  while (Date.now() - t0 < 3.5 * 60 * 1000) {
    var job = claim();
    if (!job) break;
    try {
      if (job.kind === 'part') { var res = transcribePart(job.rec); var f = jsonFile(job.rec.Group + '_part' + job.rec.Part, res); setRec(job.rec.RecID, { TStatus: 'Done', TJsonId: f.getId() }); }
      else finalizeGroup(job.group);
    } catch (e) {
      var msg = String(e && e.message || e).slice(0, 180);
      if (job.kind === 'part') setRec(job.rec.RecID, { TStatus: 'Failed: ' + msg });
      else setRec(job.group[0].RecID, { TStatus: 'Failed: ' + msg });
    }
  }
  if (claim(true)) scheduleTranscripts(60);   // more left → continue in a minute (also respects free-tier rate limits)
}

/** Next unit of work: a queued part, or a meeting whose parts are all done but not yet joined. peek=true only checks. */
function claim(peek) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var all = readObjects('Recordings');
    var part = all.filter(function (r) { return r.TStatus === 'Queued'; })
      .sort(function (a, b) { return (a.Group + pad3(a.Part)) < (b.Group + pad3(b.Part)) ? -1 : 1; })[0];
    if (part) { if (!peek) setRec(part.RecID, { TStatus: 'Processing' }); return { kind: 'part', rec: part }; }
    var groups = {};
    all.forEach(function (r) { if (r.Group && r.TStatus) (groups[r.Group] = groups[r.Group] || []).push(r); });
    for (var g in groups) {
      var rows = groups[g].sort(function (a, b) { return Number(a.Part) - Number(b.Part); });
      var parts = Number(rows[0].Parts) || rows.length;
      if (rows.length >= parts && rows.every(function (r) { return r.TStatus === 'Done'; }) && !rows[0].TFinalId) {
        if (!peek) setRec(rows[0].RecID, { TStatus: 'Joining' });
        return { kind: 'final', group: rows };
      }
    }
    return null;
  } finally { lock.releaseLock(); }
}
function pad3(n) { return ('00' + n).slice(-3); }

function transcribePart(rec) {
  var key = geminiKey(); if (!key) throw new Error('No Gemini API key');
  var id = (rec.FileUrl.match(/[-\w]{25,}/) || [])[0];
  var blob = DriveApp.getFileById(id).getBlob();
  var mime = String(blob.getContentType() || 'audio/webm').split(';')[0];
  if (mime.indexOf('audio') !== 0) mime = /\.m4a$/i.test(rec.FileName) ? 'audio/mp4' : /\.ogg$/i.test(rec.FileName) ? 'audio/ogg' : 'audio/webm';
  var gf = geminiUpload(key, blob.getBytes(), mime, rec.RecID);
  try {
    var people = readObjects('People').filter(function (p) { return p.Owner === rec.Owner; }).map(function (p) { return p.Name; }).join(', ');
    var prompt =
      'This audio is part ' + rec.Part + ' of ' + rec.Parts + ' of a business meeting at a South Indian fashion retail company (topic: "' + rec.Task + '").\n' +
      'Speakers may use Telugu, Tamil, Hindi or English, often mixing languages in one sentence.\n' +
      'Transcribe ALL speech in this audio and translate it into clear, natural English.\n' +
      'Rules: keep numbers, ₹ amounts, lakh/crore, percentages, dates, store names, product terms and people\'s names exactly as said. ' +
      'Label speakers "Speaker 1", "Speaker 2"… and use a person\'s name instead when they are addressed by name. ' +
      'Do not add, guess or summarise; write [inaudible] for unclear parts. If there is no speech, return an empty transcript.\n' +
      'Company terms: ' + VOCAB + '.\n' + (people ? 'People who may be present: ' + people + '.\n' : '') +
      'Return JSON only: {"languages":["Telugu","English"],"transcript":[{"speaker":"Speaker 1","time":"mm:ss","text":"…"}]} where time is from the start of this part.';
    var out = geminiJSON(key, [{ fileData: { mimeType: gf.mimeType || mime, fileUri: gf.uri } }, { text: prompt }]);
    if (!out.transcript) out = { languages: [], transcript: [{ speaker: '', time: '00:00', text: String(out.raw || '') }] };
    out.offset = Number(rec.Offset) || 0;
    return out;
  } finally { try { UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/' + gf.name + '?key=' + key, { method: 'delete', muteHttpExceptions: true }); } catch (e) {} }
}

function finalizeGroup(rows) {
  var key = geminiKey(), lines = [], langs = {};
  rows.forEach(function (r) {
    var j = JSON.parse(DriveApp.getFileById(r.TJsonId).getBlob().getDataAsString());
    (j.languages || []).forEach(function (l) { langs[l] = 1; });
    (j.transcript || []).forEach(function (t) { lines.push({ speaker: t.speaker || '', time: shiftTime(t.time, j.offset || 0), text: t.text || '' }); });
  });
  var text = lines.map(function (l) { return '[' + l.time + '] ' + l.speaker + ': ' + l.text; }).join('\n');
  var meta = { summary: '', decisions: [], action_items: [] };
  if (text.trim()) {
    meta = geminiJSON(key, [{ text:
      'Below is the English transcript of a business meeting at a South Indian fashion retail company (topic: "' + rows[0].Task + '"). ' +
      'Write: a 3–6 sentence summary; the decisions made; and the action items (who does what, by when, if said). Use only what is in the transcript.\n' +
      'Return JSON only: {"summary":"…","decisions":["…"],"action_items":[{"task":"…","owner":"…","due":"…"}]}\n\nTRANSCRIPT:\n' + text.slice(0, 400000) }]);
  }
  var full = { task: rows[0].Task, date: rows[0].Date, start: rows[0].Start, end: rows[rows.length - 1].End,
    minutes: rows.reduce(function (s, r) { return s + (Number(r.Minutes) || 0); }, 0), languages: Object.keys(langs),
    summary: meta.summary || '', decisions: meta.decisions || [], action_items: meta.action_items || [], transcript: lines };
  var jf = jsonFile(rows[0].Group + '_final', full);
  var doc = DocumentApp.create('Meeting transcript – ' + rows[0].Task + ' – ' + rows[0].Date);
  var b = doc.getBody();
  b.appendParagraph(rows[0].Task).setHeading(DocumentApp.ParagraphHeading.TITLE);
  b.appendParagraph(rows[0].Date + '  ' + full.start + '–' + full.end + '  ·  ' + full.minutes + ' min  ·  Spoken: ' + (full.languages.join(', ') || '-') + '  ·  Translated to English by AI. Check names and numbers.');
  b.appendParagraph('Summary').setHeading(DocumentApp.ParagraphHeading.HEADING2); b.appendParagraph(full.summary || '-');
  b.appendParagraph('Decisions').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  (full.decisions.length ? full.decisions : ['-']).forEach(function (x) { b.appendListItem(String(x)); });
  b.appendParagraph('Action items').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  (full.action_items.length ? full.action_items : [{ task: '-' }]).forEach(function (a) { b.appendListItem(a.task + (a.owner ? ' — ' + a.owner : '') + (a.due ? ' (by ' + a.due + ')' : '')); });
  b.appendParagraph('Transcript').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  lines.forEach(function (l) { var p = b.appendParagraph('[' + l.time + '] ' + (l.speaker ? l.speaker + ': ' : '') + l.text); if (l.speaker) p.editAsText().setBold(0, l.time.length + 2 + l.speaker.length, true); });
  b.appendParagraph('Created by Ajmeroli for SSKL').editAsText().setFontSize(7).setForegroundColor('#bbbbbb');
  doc.saveAndClose();
  var folder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('TFOLDER_ID'));
  DriveApp.getFileById(doc.getId()).moveTo(folder);
  setRec(rows[0].RecID, { TStatus: 'Done', TFinalId: jf.getId(), TDocUrl: doc.getUrl(), TSummary: String(full.summary || '').slice(0, 1500) });
}

/** Delete part of a meeting. what = 'audio' | 'transcript' | 'all'. Never touches Tasks or TimeLog.
    Files go to Google Drive trash (restorable there for 30 days). */
function deleteMeeting(me, d) {
  var what = d.what, group = d.Group;
  if (['audio', 'transcript', 'all'].indexOf(what) < 0) throw new Error('Choose what to delete');
  var rows = [];
  readObjects('Recordings').forEach(function (r, i) { if (r.Owner === me.user && (r.Group === group || r.RecID === group)) rows.push({ r: r, row: i + 2 }); });
  if (!rows.length) throw new Error('Meeting not found');
  if (rows.some(function (x) { return /Queued|Processing|Joining/.test(x.r.TStatus); })) throw new Error('Transcription is still running for this meeting. Try again when it finishes.');
  var idOf = function (url) { return (String(url || '').match(/[-\w]{25,}/) || [])[0]; };
  var trash = function (id) { if (!id) return; try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} };
  rows.forEach(function (x) {
    if (what !== 'transcript') trash(idOf(x.r.FileUrl));
    if (what !== 'audio') { trash(x.r.TJsonId); trash(x.r.TFinalId); trash(idOf(x.r.TDocUrl)); }
  });
  var sh = sheet('Recordings');
  if (what === 'all') rows.map(function (x) { return x.row; }).sort(function (a, b) { return b - a; }).forEach(function (rw) { sh.deleteRow(rw); });
  else rows.forEach(function (x) { setRec(x.r.RecID, what === 'audio' ? { FileUrl: '' } : { TStatus: '', TJsonId: '', TDocUrl: '', TSummary: '', TFinalId: '' }); });
  return { deleted: rows.length, what: what };
}

function getTranscript(me, group) {
  var r = readObjects('Recordings').filter(function (x) { return x.Owner === me.user && x.Group === group && x.TFinalId; })[0];
  if (!r) throw new Error('Transcript not ready yet');
  return JSON.parse(DriveApp.getFileById(r.TFinalId).getBlob().getDataAsString());
}
function retryTranscript(me, group) {
  if (!geminiKey()) throw new Error('Admin has not added the Gemini API key yet');
  var rows = readObjects('Recordings').filter(function (x) { return x.Owner === me.user && (x.Group === group || x.RecID === group); });
  rows.forEach(function (r) {
    if (r.TJsonId) { if (r.TStatus !== 'Done') setRec(r.RecID, { TStatus: 'Done' }); }      // part already transcribed → only re-join
    else setRec(r.RecID, { TStatus: 'Queued', Group: r.Group || r.RecID, Part: r.Part || 1, Parts: r.Parts || 1 });
  });
  scheduleTranscripts(5);
  return true;
}

/* ---------- Gemini REST helpers ---------- */
function geminiUpload(key, bytes, mime, name) {
  var start = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/upload/v1beta/files?key=' + key, {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'X-Goog-Upload-Protocol': 'resumable', 'X-Goog-Upload-Command': 'start',
      'X-Goog-Upload-Header-Content-Length': String(bytes.length), 'X-Goog-Upload-Header-Content-Type': mime },
    payload: JSON.stringify({ file: { display_name: name } }) });
  var hd = start.getAllHeaders(), url = '';
  Object.keys(hd).forEach(function (k) { if (k.toLowerCase() === 'x-goog-upload-url') url = hd[k]; });
  if (!url) throw new Error('Gemini upload refused (' + start.getResponseCode() + '): ' + start.getContentText().slice(0, 150));
  var up = UrlFetchApp.fetch(url, { method: 'post', contentType: mime, payload: bytes, muteHttpExceptions: true,
    headers: { 'X-Goog-Upload-Offset': '0', 'X-Goog-Upload-Command': 'upload, finalize' } });
  var f = JSON.parse(up.getContentText()).file;
  if (!f) throw new Error('Gemini upload failed: ' + up.getContentText().slice(0, 150));
  for (var i = 0; i < 30 && f.state && f.state !== 'ACTIVE'; i++) {
    if (f.state === 'FAILED') throw new Error('Gemini could not read the audio file');
    Utilities.sleep(2000);
    f = JSON.parse(UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/' + f.name + '?key=' + key, { muteHttpExceptions: true }).getContentText());
  }
  return f;
}
function geminiJSON(key, parts) {
  var body = { contents: [{ role: 'user', parts: parts }], generationConfig: { responseMimeType: 'application/json', temperature: 0.2, maxOutputTokens: 32000 } };
  var last = '';
  for (var m = 0; m < GEMINI_MODELS.length; m++) {
    for (var attempt = 0; attempt < 3; attempt++) {
      var res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + GEMINI_MODELS[m] + ':generateContent?key=' + key,
        { method: 'post', contentType: 'application/json', payload: JSON.stringify(body), muteHttpExceptions: true });
      var code = res.getResponseCode(), txt = res.getContentText();
      if (code === 200) {
        var j = JSON.parse(txt), c = j.candidates && j.candidates[0];
        var out = c && c.content && c.content.parts ? c.content.parts.map(function (p) { return p.text || ''; }).join('') : '';
        out = out.replace(/^```(json)?\s*/i, '').replace(/```\s*$/, '');
        try { return JSON.parse(out); } catch (e) { return { raw: out }; }
      }
      last = code + ' ' + txt.slice(0, 160);
      if (code === 404 || code === 400 && /model/i.test(txt)) break;      // model not available → try next model
      if (code === 429 || code >= 500) { Utilities.sleep(15000 * (attempt + 1)); continue; }  // rate limit / busy → wait and retry
      throw new Error('Gemini error ' + last);
    }
  }
  throw new Error('Gemini error ' + last);
}
function testGemini() {
  var key = geminiKey(); if (!key) return { ok: false, msg: 'Key removed' };
  var r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?key=' + key, { muteHttpExceptions: true });
  return r.getResponseCode() === 200 ? { ok: true, msg: 'Key works' } : { ok: false, msg: 'Google rejected the key (' + r.getResponseCode() + ')' };
}
function jsonFile(name, obj) {
  var folder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('TFOLDER_ID'));
  return folder.createFile(name + '.json', JSON.stringify(obj), 'application/json');
}
function setRec(recId, fields) {
  var sh = sheet('Recordings'), row = findRow(sh, recId), h = SHEETS.Recordings; if (!row) return;
  Object.keys(fields).forEach(function (k) { var c = h.indexOf(k); if (c >= 0) sh.getRange(row, c + 1).setValue(String(fields[k])); });
}
function shiftTime(t, offsetSec) {
  var p = String(t || '0:0').split(':').map(Number), s = (p.length === 3 ? p[0] * 3600 + p[1] * 60 + p[2] : (p[0] || 0) * 60 + (p[1] || 0)) + Number(offsetSec || 0);
  var h = Math.floor(s / 3600), m = Math.floor(s % 3600 / 60), sec = Math.floor(s % 60);
  return (h ? h + ':' : '') + ('0' + m).slice(-2) + ':' + ('0' + sec).slice(-2);
}

/* ================= helpers ================= */
function sheet(n) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n); }
function findRow(sh, id) {
  if (!id || sh.getLastRow() < 2) return 0;
  var ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}
function readObjects(name) {
  var sh = sheet(name); if (!sh || sh.getLastRow() < 2) return [];
  var h = SHEETS[name];
  return sh.getRange(2, 1, sh.getLastRow() - 1, h.length).getValues().map(function (r) { return rowToObj(h, r); });
}
function rowToObj(h, r) {
  var o = {};
  h.forEach(function (k, i) {
    var v = r[i];
    if (v instanceof Date) v = (k === 'ReminderTime' || k === 'Start' || k === 'End') ? Utilities.formatDate(v, TZ, 'HH:mm') : Utilities.formatDate(v, TZ, (k === 'Date' || k === 'Deadline') ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm');
    o[k] = v === null || v === undefined ? '' : String(v);
  });
  return o;
}
function fmtDate(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }
function stamp() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function esc(s) { return String(s || '').replace(/[<>&]/g, function (c) { return { '<': '&lt;', '>': '&gt;', '&': '&amp;' }[c]; }); }
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
