/**
 * TaskPulse — Google Sheet backend (Google Apps Script) · multi-user with login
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
  Recordings: ['RecID','TaskID','Task','Date','Start','End','Minutes','FileName','FileUrl','Owner'],
  People:     ['Name','Active','Owner'],
  Categories: ['Name','Active','Owner'],
  Users:      ['Username','Name','Role','Active','Email','Salt','PassHash','CreatedOn','LastLogin']
};
var DEFAULT_CATEGORIES = ['Planning & Analysis','MIS / Reports','Buyer Follow-up','Store Review','Director Ad-hoc','Meeting','Tools & Automation','Team / Interns','Personal'];
var DEFAULT_ADMIN = { user: 'ajmer', pass: '123456', name: 'Ajmer' };
var WEB_SESSION_HOURS = 1;      // web app: sign in again after 1 hour
var APP_SESSION_DAYS = 180;     // Android app: stays signed in (fingerprint unlock), password again after 180 days or manual sign-out
var MAX_FAILS = 5, LOCK_MIN = 15;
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
  if (!p.getProperty('FOLDER_ID')) p.setProperty('FOLDER_ID', DriveApp.createFolder('TaskPulse Recordings').getId());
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
    MailApp.sendEmail({ to: u.Email, subject: 'TaskPulse — ' + open.length + ' pending task(s) · ' + today,
      htmlBody: '<p>Hi ' + esc(u.Name || u.Username) + ',</p><table border="1" cellpadding="6" style="border-collapse:collapse;font-family:Arial;font-size:13px"><tr style="background:#1f2937;color:#fff"><th>Task</th><th>Category</th><th>Status</th><th>Deadline</th><th>People</th></tr>' + rows + '</table><p style="color:#bbb;font-size:9px">Created by Ajmeroli for SSKL</p>' });
  });
}

/* ================= API ================= */
function doGet() { return json({ ok: true, app: 'TaskPulse', time: new Date().toISOString() }); }

function doPost(e) {
  try {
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
        case 'uploadRec':      out = uploadRec(me, d); break;
        case 'changePassword': out = changePassword(me, d); break;
        case 'listUsers':      admin(me); out = listUsers(); break;
        case 'saveUser':       admin(me); out = saveUser(me, d); break;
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
    statuslog: mine('StatusLog', me).slice(-2000),
    people: mine('People', me).filter(function (r) { return r.Active !== 'N'; }).map(function (r) { return r.Name; }),
    categories: mine('Categories', me).filter(function (r) { return r.Active !== 'N'; }).map(function (r) { return r.Name; }),
    me: { Username: me.user, Name: me.name, Role: me.role }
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
  sh.appendRow(SHEETS.Recordings.map(function (k) { return r[k] == null ? '' : String(r[k]); }));
  return { RecID: r.RecID, FileUrl: r.FileUrl };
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
