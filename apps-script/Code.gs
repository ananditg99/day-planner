/**
 * Day Planner: link between the Day Planner app and this Google Sheet + your Google Calendar.
 *
 * Paste this whole file into Extensions > Apps Script (replacing what's there).
 * Then: Services (+) > Google Calendar API > Add.
 * Then: pick "setup" in the function menu, press Run, and allow access.
 * Then: Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
 * Paste the Web app URL into the Connect tab, cell B1.
 *
 * Everything runs inside your own Google account. The app must send the key from the
 * Connect tab with every request, so the web app link alone isn't enough to read your data.
 */

var TZ = 'Asia/Kolkata';
var APP_URL = 'https://ananditg99.github.io/day-planner/';

var SHEETS = {
  Tasks:  ['id','title','group','list','due','done','doneOn','notes','parent','repeat','order','created','blockId','blockDate','blockStart','blockEnd','blockName'],
  Daily:  ['id','name','minutes'],
  Plans:  ['date','key','name','start','minutes','done'],
  'Plan events': ['date','key','eventId','start','minutes'],
  Log:    ['date','active','wrapped'],
  Settings: ['key','value']
};

// ---------- one-time setup ----------
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS).forEach(function (name) { sheet_(name); });
  var c = ss.getSheetByName('Connect') || ss.insertSheet('Connect');
  var props = PropertiesService.getScriptProperties();
  var key = props.getProperty('KEY');
  if (!key) {
    key = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
    props.setProperty('KEY', key);
  }
  c.getRange('A1:A4').setValues([['Web app URL (paste here)'], ['Key'], [''], ['Open on your phone']]);
  c.getRange('B2').setNumberFormat('@').setValue(key);
  c.getRange('B4').setFormula('=IF(B1="","Paste the Web app URL in B1 first",HYPERLINK("' + APP_URL + '#c="&ENCODEURL(B1)&"&k="&B2,"Connect Day Planner"))');
  c.setColumnWidth(1, 190); c.setColumnWidth(2, 420);
  CalendarApp.getDefaultCalendar(); // asks for calendar access now, not later
  Calendar.Events.list('primary', { maxResults: 1 }); // checks the Google Calendar API service is on
  Logger.log('Setup done. Next: Deploy > New deployment > Web app.');
}

// ---------- web app ----------
function doGet() {
  return ContentService.createTextOutput('Day Planner link is working. Open the app to use it.');
}

function doPost(e) {
  var out;
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var key = PropertiesService.getScriptProperties().getProperty('KEY');
    if (!key || req.key !== key) throw new Error('bad_key');
    out = { ok: true, data: route_(req.action, req.args || {}) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function route_(action, a) {
  switch (action) {
    case 'ping': return { at: new Date().toISOString() };
    case 'load': return load_();
    case 'batch': return locked_(function () { return (a.ops || []).map(function (op) { return route_(op.action, op.args || {}); }); });
    case 'saveTask': return saveTask_(a.task);
    case 'deleteTask': return deleteTask_(a.id);
    case 'saveConfig': return saveConfig_(a.config);
    case 'saveLog': return saveLog_(a.log);
    case 'cal': return cal_(a.tool, a.args || {});
  }
  throw new Error('unknown_action');
}

function locked_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

// ---------- sheet helpers ----------
function sheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  var head = SHEETS[name];
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  sh.getRange(1, 1, Math.max(sh.getMaxRows(), 2), head.length).setNumberFormat('@');
  return sh;
}
function rows_(name) {
  var sh = sheet_(name), head = SHEETS[name], n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, head.length).getDisplayValues()
    .filter(function (r) { return r.join('') !== ''; })
    .map(function (r) { var o = {}; head.forEach(function (h, i) { o[h] = r[i]; }); return o; });
}
function writeAll_(name, objs) {
  var sh = sheet_(name), head = SHEETS[name], n = sh.getLastRow();
  if (n > 1) sh.getRange(2, 1, n - 1, head.length).clearContent();
  if (!objs.length) return;
  var vals = objs.map(function (o) { return head.map(function (h) { var v = o[h]; return v == null ? '' : String(v); }); });
  sh.getRange(2, 1, vals.length, head.length).setNumberFormat('@').setValues(vals);
}
var bool_ = function (v) { return String(v).toUpperCase() === 'TRUE'; };
function hm_(m) { m = Number(m); if (!isFinite(m)) return ''; var h = Math.floor(m / 60), mm = m % 60; return (h < 10 ? '0' : '') + h + ':' + (mm < 10 ? '0' : '') + mm; }
function min_(s) { if (!s) return null; var p = String(s).split(':'); if (p.length < 2) return null; return Number(p[0]) * 60 + Number(p[1]); }

// ---------- tasks ----------
function taskToRow_(id, t) {
  var b = t.block || null;
  return {
    id: id, title: t.title || 'Task', group: t.group || '', list: t.list || '', due: t.due || '',
    done: t.done ? 'TRUE' : 'FALSE', doneOn: t.doneOn || '', notes: t.notes || '', parent: t.parent || '',
    repeat: t.repeat || '', order: t.order || 0, created: t.created || '',
    blockId: b ? b.id : '', blockDate: b ? (b.date || '') : '', blockStart: b ? hm_(b.s) : '',
    blockEnd: b ? hm_(b.e) : '', blockName: b ? (b.name || '') : ''
  };
}
function rowToTask_(r) {
  var list = r.list || (String(r.group).toLowerCase() === 'personal' ? 'personal' : 'work');
  return {
    id: r.id, title: r.title, list: list, group: r.group, due: r.due, notes: r.notes, parent: r.parent,
    done: bool_(r.done), doneOn: r.doneOn, created: r.created, order: Number(r.order) || 0, repeat: r.repeat,
    block: r.blockId ? { id: r.blockId, date: r.blockDate, s: min_(r.blockStart), e: min_(r.blockEnd), name: r.blockName } : null
  };
}
function saveTask_(t) {
  if (!t || !t.id) throw new Error('no_task');
  var sh = sheet_('Tasks'), head = SHEETS.Tasks, row = taskToRow_(t.id, t);
  var vals = [head.map(function (h) { return String(row[h] == null ? '' : row[h]); })];
  var n = sh.getLastRow(), at = -1;
  if (n > 1) {
    var ids = sh.getRange(2, 1, n - 1, 1).getDisplayValues();
    for (var i = 0; i < ids.length; i++) if (ids[i][0] === t.id) { at = i + 2; break; }
  }
  if (at < 0) at = n + 1;
  sh.getRange(at, 1, 1, head.length).setNumberFormat('@').setValues(vals);
  return { id: t.id };
}
function deleteTask_(id) {
  var sh = sheet_('Tasks'), n = sh.getLastRow();
  if (n < 2) return { id: id };
  var ids = sh.getRange(2, 1, n - 1, 1).getDisplayValues();
  for (var i = ids.length - 1; i >= 0; i--) if (ids[i][0] === id) sh.deleteRow(i + 2);
  return { id: id };
}

// ---------- settings, daily items ----------
function saveConfig_(c) {
  c = c || {};
  writeAll_('Daily', (c.daily || []).map(function (d) { return { id: d.id, name: d.name, minutes: d.mins || 30 }; }));
  var keep = rows_('Settings').filter(function (r) { return ['name', 'gap', 'bedtime'].indexOf(r.key) < 0; });
  writeAll_('Settings', [
    { key: 'name', value: c.name || '' },
    { key: 'gap', value: c.gap || 0 },
    { key: 'bedtime', value: c.bedtime || '' }
  ].concat(keep));
  return { saved: true };
}

// ---------- plans, streaks ----------
function saveLog_(L) {
  L = L || {};
  var plans = [], evs = [];
  Object.keys(L.plans || {}).sort().forEach(function (d) {
    (L.plans[d] || []).forEach(function (i) { plans.push({ date: d, key: i.k, name: i.name, start: hm_(i.s), minutes: i.mins, done: i.done ? 'TRUE' : 'FALSE' }); });
  });
  Object.keys(L.planEvs || {}).sort().forEach(function (d) {
    (L.planEvs[d] || []).forEach(function (e) { evs.push({ date: d, key: e.k, eventId: e.id, start: hm_(e.s), minutes: e.m }); });
  });
  writeAll_('Plans', plans);
  writeAll_('Plan events', evs);
  var days = {};
  (L.active || []).forEach(function (d) { (days[d] = days[d] || {}).active = true; });
  (L.wrapped || []).forEach(function (d) { (days[d] = days[d] || {}).wrapped = true; });
  writeAll_('Log', Object.keys(days).sort().map(function (d) { return { date: d, active: days[d].active ? 'TRUE' : 'FALSE', wrapped: days[d].wrapped ? 'TRUE' : 'FALSE' }; }));
  return { saved: true };
}

// ---------- load everything ----------
function load_() {
  var set = {};
  rows_('Settings').forEach(function (r) { set[r.key] = r.value; });
  var config = {
    v: 4, name: set.name || '', gap: Number(set.gap) || 0, bedtime: set.bedtime || '',
    daily: rows_('Daily').map(function (d) { return { id: d.id, name: d.name, mins: Number(d.minutes) || 30 }; })
  };
  var tasks = rows_('Tasks').filter(function (r) { return r.id; }).map(rowToTask_);
  var log = { active: [], wrapped: [], rdone: {}, plans: {}, planEvs: {} };
  rows_('Log').forEach(function (r) { if (bool_(r.active)) log.active.push(r.date); if (bool_(r.wrapped)) log.wrapped.push(r.date); });
  rows_('Plans').forEach(function (r) { (log.plans[r.date] = log.plans[r.date] || []).push({ k: r.key, name: r.name, s: min_(r.start), mins: Number(r.minutes) || 30, done: bool_(r.done) }); });
  rows_('Plan events').forEach(function (r) { (log.planEvs[r.date] = log.planEvs[r.date] || []).push({ k: r.key, id: r.eventId, s: min_(r.start), m: Number(r.minutes) || 30 }); });
  return { config: config, tasks: tasks, log: log, sheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl(), at: new Date().toISOString() };
}

// ---------- calendar (primary calendar, India time) ----------
function cal_(tool, a) {
  if (tool === 'list_events') {
    var items = [], token = null;
    do {
      var r = Calendar.Events.list('primary', {
        timeMin: when_(a.startTime), timeMax: when_(a.endTime), singleEvents: true, orderBy: 'startTime',
        maxResults: 250, pageToken: token || undefined, timeZone: TZ
      });
      (r.items || []).forEach(function (ev) {
        items.push({ id: ev.id, summary: ev.summary || '', description: ev.description || '', status: ev.status,
          transparency: ev.transparency || 'opaque', start: ev.start, end: ev.end });
      });
      token = r.nextPageToken;
    } while (token && items.length < 1000);
    return { events: items };
  }
  if (tool === 'create_event') {
    var ev = Calendar.Events.insert({
      summary: a.summary, description: a.description || '',
      start: { dateTime: a.startTime, timeZone: TZ }, end: { dateTime: a.endTime, timeZone: TZ },
      reminders: { useDefault: false, overrides: [{ method: 'popup', minutes: 5 }] }
    }, 'primary', { sendUpdates: 'none' });
    return { id: ev.id };
  }
  if (tool === 'update_event') {
    var patch = {};
    if (a.description != null) patch.description = a.description;
    if (a.summary != null) patch.summary = a.summary;
    if (a.startTime) patch.start = { dateTime: a.startTime, timeZone: TZ };
    if (a.endTime) patch.end = { dateTime: a.endTime, timeZone: TZ };
    var up = Calendar.Events.patch(patch, 'primary', a.eventId, { sendUpdates: 'none' });
    return { id: up.id };
  }
  if (tool === 'delete_event') {
    try { Calendar.Events.remove('primary', a.eventId, { sendUpdates: 'none' }); }
    catch (err) { if (!/not found|410|404|deleted/i.test(String(err))) throw err; }
    return { id: a.eventId, deleted: true };
  }
  throw new Error('unknown_calendar_tool');
}
// "2026-12-20T13:00:00" (India time) -> RFC 3339 with offset
function when_(s) {
  if (!s) return undefined;
  if (/[zZ]|[+-]\d\d:\d\d$/.test(s)) return s;
  return s + '+05:30';
}
