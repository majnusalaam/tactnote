/**
 * TaskPulse — Google Sheet backend (Google Apps Script)
 * Created by Ajmeroli for SSKL
 *
 * 1. Open your Google Sheet > Extensions > Apps Script, paste this file.
 * 2. Run setup() once (approve permissions). Copy the TOKEN from the log.
 * 3. Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone.
 * 4. Paste the Web app URL + TOKEN into the app's Settings page.
 */

var SHEETS = {
  Tasks:      ['TaskID','Task','Category','Priority','Date','ReminderTime','Deadline','People','Status','CompletedOn','TotalMinutes','Notes','CreatedOn','UpdatedOn'],
  StatusLog:  ['Timestamp','TaskID','Task','FromStatus','ToStatus'],
  TimeLog:    ['LogID','TaskID','Task','Category','Date','Start','End','Minutes','Source','Note'],
  Recordings: ['RecID','TaskID','Task','Date','Start','End','Minutes','FileName','FileUrl'],
  People:     ['Name','Active'],
  Categories: ['Name','Active']
};
var DEFAULT_CATEGORIES = ['Planning & Analysis','MIS / Reports','Buyer Follow-up','Store Review','Director Ad-hoc','Meeting','Tools & Automation','Team / Interns','Personal'];
var TZ = Session.getScriptTimeZone() || 'Asia/Kolkata';

/* ---------- one-time setup ---------- */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS).forEach(function (name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    var h = SHEETS[name];
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#1f2937').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, sh.getMaxRows() - 1, h.length).setNumberFormat('@'); // plain text: stops date/time auto-conversion
  });
  var cat = ss.getSheetByName('Categories');
  if (cat.getLastRow() < 2) cat.getRange(2, 1, DEFAULT_CATEGORIES.length, 2).setValues(DEFAULT_CATEGORIES.map(function (c) { return [c, 'Y']; }));
  var s1 = ss.getSheetByName('Sheet1'); if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);

  var p = PropertiesService.getScriptProperties();
  if (!p.getProperty('TOKEN')) p.setProperty('TOKEN', Utilities.getUuid().replace(/-/g, '').slice(0, 20));
  if (!p.getProperty('FOLDER_ID')) p.setProperty('FOLDER_ID', DriveApp.createFolder('TaskPulse Recordings').getId());
  Logger.log('TOKEN (paste into app Settings): ' + p.getProperty('TOKEN'));
}

/** Optional: daily 9 AM email of pending tasks (backup to phone alarms). Run once. */
function installDailyEmail() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'dailyEmail') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('dailyEmail').timeBased().everyDays(1).atHour(9).create();
}
function dailyEmail() {
  var today = fmtDate(new Date());
  var open = readObjects('Tasks').filter(function (t) { return t.Status !== 'Completed' && t.Status !== 'Cancelled'; });
  if (!open.length) return;
  open.sort(function (a, b) { return (a.Deadline || '9999') < (b.Deadline || '9999') ? -1 : 1; });
  var rows = open.map(function (t) {
    var od = t.Deadline && t.Deadline < today;
    return '<tr><td>' + esc(t.Task) + '</td><td>' + esc(t.Category) + '</td><td>' + esc(t.Status) + '</td><td style="color:' + (od ? '#dc2626' : '#111') + '">' + (t.Deadline || '-') + (od ? ' (OVERDUE)' : '') + '</td><td>' + esc(t.People) + '</td></tr>';
  }).join('');
  MailApp.sendEmail({
    to: Session.getEffectiveUser().getEmail(),
    subject: 'TaskPulse — ' + open.length + ' pending task(s) · ' + today,
    htmlBody: '<table border="1" cellpadding="6" style="border-collapse:collapse;font-family:Arial;font-size:13px"><tr style="background:#1f2937;color:#fff"><th>Task</th><th>Category</th><th>Status</th><th>Deadline</th><th>People</th></tr>' + rows + '</table><p style="color:#bbb;font-size:9px">Created by Ajmeroli for SSKL</p>'
  });
}

/* ---------- API ---------- */
function doGet() { return json({ ok: true, app: 'TaskPulse', time: new Date().toISOString() }); }

function doPost(e) {
  try {
    var req = JSON.parse(e.postData.contents);
    if (req.token !== PropertiesService.getScriptProperties().getProperty('TOKEN')) return json({ ok: false, error: 'Invalid token' });
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      var d = req.data || {}, out;
      switch (req.action) {
        case 'bootstrap':   out = bootstrap(); break;
        case 'saveTask':    out = saveTask(d); break;
        case 'deleteTask':  out = deleteTask(d.TaskID); break;
        case 'addTime':     out = addTime(d); break;
        case 'saveMasters': out = saveMasters(d); break;
        case 'uploadRec':   out = uploadRec(d); break;
        case 'batch':       out = (d.ops || []).map(function (op) { return runOp(op); }); break;
        default: throw new Error('Unknown action ' + req.action);
      }
      return json({ ok: true, result: out });
    } finally { lock.releaseLock(); }
  } catch (err) { return json({ ok: false, error: String(err && err.message || err) }); }
}
function runOp(op) {
  var d = op.data || {};
  switch (op.action) {
    case 'saveTask': return saveTask(d);
    case 'deleteTask': return deleteTask(d.TaskID);
    case 'addTime': return addTime(d);
    case 'saveMasters': return saveMasters(d);
    case 'uploadRec': return uploadRec(d);
  }
  return null;
}

function bootstrap() {
  return {
    tasks: readObjects('Tasks'),
    timelog: readObjects('TimeLog'),
    recordings: readObjects('Recordings'),
    statuslog: readObjects('StatusLog').slice(-2000),
    people: readObjects('People').filter(function (r) { return r.Active !== 'N'; }).map(function (r) { return r.Name; }),
    categories: readObjects('Categories').filter(function (r) { return r.Active !== 'N'; }).map(function (r) { return r.Name; })
  };
}

/** Upsert by TaskID. Logs status changes and stamps CompletedOn. */
function saveTask(t) {
  var sh = sheet('Tasks'), h = SHEETS.Tasks, row = findRow(sh, t.TaskID), now = stamp();
  var prev = row ? rowToObj(h, sh.getRange(row, 1, 1, h.length).getValues()[0]) : null;
  var prevStatus = prev ? prev.Status : '';
  if (t.Status === 'Completed' && prevStatus !== 'Completed') t.CompletedOn = t.CompletedOn || now;
  if (t.Status !== 'Completed') t.CompletedOn = '';
  t.CreatedOn = prev ? prev.CreatedOn : (t.CreatedOn || now);
  t.UpdatedOn = now;
  if (prev && !t.TotalMinutes) t.TotalMinutes = prev.TotalMinutes;
  var vals = [h.map(function (k) { return t[k] == null ? '' : String(t[k]); })];
  if (row) sh.getRange(row, 1, 1, h.length).setValues(vals); else sh.appendRow(vals[0]);
  if (prevStatus !== t.Status) sheet('StatusLog').appendRow([now, t.TaskID, t.Task, prevStatus || '(new)', t.Status]);
  return { TaskID: t.TaskID, CompletedOn: t.CompletedOn, UpdatedOn: now };
}
function deleteTask(id) { var sh = sheet('Tasks'), r = findRow(sh, id); if (r) sh.deleteRow(r); return { deleted: id }; }

/** Timer / manual / meeting minutes. Idempotent on LogID. */
function addTime(l) {
  var sh = sheet('TimeLog');
  if (findRow(sh, l.LogID)) return { dup: l.LogID };
  sh.appendRow(SHEETS.TimeLog.map(function (k) { return l[k] == null ? '' : String(l[k]); }));
  var total = readObjects('TimeLog').filter(function (x) { return x.TaskID === l.TaskID; })
    .reduce(function (s, x) { return s + (Number(x.Minutes) || 0); }, 0);
  var ts = sheet('Tasks'), r = findRow(ts, l.TaskID);
  if (r) ts.getRange(r, SHEETS.Tasks.indexOf('TotalMinutes') + 1).setValue(String(Math.round(total)));
  return { LogID: l.LogID, TotalMinutes: Math.round(total) };
}

function saveMasters(d) {
  [['People', d.people], ['Categories', d.categories]].forEach(function (p) {
    if (!p[1]) return;
    var sh = sheet(p[0]); if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
    if (p[1].length) sh.getRange(2, 1, p[1].length, 2).setValues(p[1].map(function (n) { return [n, 'Y']; }));
  });
  return true;
}

/** Meeting voice note → Drive folder, row in Recordings sheet. */
function uploadRec(r) {
  var sh = sheet('Recordings');
  var existing = findRow(sh, r.RecID);
  if (existing) return { RecID: r.RecID, FileUrl: sh.getRange(existing, 9).getValue() };
  var folder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
  var blob = Utilities.newBlob(Utilities.base64Decode(r.base64), r.mime || 'audio/webm', r.FileName);
  var file = folder.createFile(blob);
  r.FileUrl = file.getUrl();
  sh.appendRow(SHEETS.Recordings.map(function (k) { return r[k] == null ? '' : String(r[k]); }));
  return { RecID: r.RecID, FileUrl: r.FileUrl };
}

/* ---------- helpers ---------- */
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
    o[k] = v === null ? '' : String(v);
  });
  return o;
}
function fmtDate(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }
function stamp() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function esc(s) { return String(s || '').replace(/[<>&]/g, function (c) { return { '<': '&lt;', '>': '&gt;', '&': '&amp;' }[c]; }); }
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
