/**
 * Day Planner: link between the Day Planner app and this Google Sheet. It also sends the
 * app's reminders to your phone at each task's time.
 *
 * Paste this whole file into Extensions > Apps Script (replacing what's there).
 * Then: pick "setup" in the function menu, press Run, and allow access.
 * Then: Deploy > Manage deployments > pencil icon > Version: New version > Deploy.
 *   (First time only: Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone,
 *    and paste the Web app URL into the Connect tab, cell B1.)
 *
 * Everything runs inside your own Google account. The app must send the key from the
 * Connect tab with every request, so the web app link alone isn't enough to read your data.
 * Reminders use the standard web push service built into Chrome. No Firebase or other
 * account is needed: setup makes a private signing key that stays in this script.
 */

var TZ = 'Asia/Kolkata';
var APP_URL = 'https://ananditg99.github.io/day-planner/';
var SCHEMA = '5';

var SHEETS = {
  Tasks:    ['id','title','group','list','due','time','mins','done','doneOn','notes','parent','repeat','order','created'],
  Log:      ['date','active','wrapped'],
  Settings: ['key','value']
};
// Older tabs (Daily, Plans, Plan events) are read once when moving to the new layout and then left as they are.

// ---------- one-time setup ----------
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  migrate_();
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

  // reminders: signing key, a self-check, and a timer that looks every minute
  vapid_();
  if (!selfTest_()) throw new Error('Reminder signing check failed.');
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'tick') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('tick').timeBased().everyMinutes(1).create();
  props.setProperty('DIRTY', '1');
  Logger.log('Setup done. Next: Deploy > Manage deployments > New version.');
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
    ensureMigrated_();
    out = { ok: true, data: route_(req.action, req.args || {}) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function route_(action, a) {
  switch (action) {
    case 'ping': return { at: new Date().toISOString(), schema: SCHEMA };
    case 'load': return load_();
    case 'batch':
      var res = locked_(function () { return (a.ops || []).map(function (op) { return route_(op.action, op.args || {}); }); });
      PropertiesService.getScriptProperties().setProperty('DIRTY', '1');
      return res;
    case 'saveTask': return saveTask_(a.task);
    case 'deleteTask': return deleteTask_(a.id);
    case 'saveConfig': return saveConfig_(a.config);
    case 'saveLog': return saveLog_(a.log);
    case 'pushKey': return { key: vapid_().pub };
    case 'subscribe': return subscribe_(a);
    case 'unsubscribe': return unsubscribe_(a.endpoint);
    case 'pending': return { items: pending_() };
    case 'testPush': return testPush_();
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
// reads a tab by its own header row, without changing it (for the older tabs)
function readTab_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  var w = Math.max(1, sh.getLastColumn());
  var vals = sh.getRange(1, 1, sh.getLastRow(), w).getDisplayValues(), head = vals[0];
  return vals.slice(1).filter(function (r) { return r.join('') !== ''; })
    .map(function (r) { var o = {}; head.forEach(function (h, i) { if (h) o[String(h).trim()] = r[i]; }); return o; });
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
function min_(s) { if (!s) return null; var p = String(s).split(':'); if (p.length < 2) return null; var v = Number(p[0]) * 60 + Number(p[1]); return isFinite(v) ? v : null; }
function okTime_(s) { var m = min_(s); return m != null && m >= 0 && m < 1440 ? hm_(m) : ''; }
function lbl_(m) { var h = Math.floor(m / 60) % 24, mm = m % 60; return (h % 12 || 12) + ':' + (mm < 10 ? '0' : '') + mm + ' ' + (h < 12 ? 'AM' : 'PM'); }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function settings_() { var s = {}; rows_('Settings').forEach(function (r) { s[r.key] = r.value; }); return s; }
function setSettings_(vals) {
  var keep = rows_('Settings').filter(function (r) { return !(r.key in vals); });
  writeAll_('Settings', Object.keys(vals).map(function (k) { return { key: k, value: vals[k] }; }).concat(keep));
}

// ---------- tasks ----------
function taskToRow_(id, t) {
  var time = okTime_(t.time), mins = Number(t.mins) || '', due = t.due || '';
  var b = t.block || null;   // a change saved by an older copy of the app: its block's time becomes the task's time
  if (!time && b && b.s != null && !t.done) { time = okTime_(hm_(b.s)); mins = (b.e > b.s ? b.e - b.s : 30); if (b.date) due = b.date; }
  if (time && !mins) mins = 30;
  return {
    id: id, title: t.title || 'Task', group: t.group || '', list: t.list || '', due: due, time: time, mins: mins,
    done: t.done ? 'TRUE' : 'FALSE', doneOn: t.doneOn || '', notes: t.notes || '', parent: t.parent || '',
    repeat: t.repeat || '', order: t.order || 0, created: t.created || ''
  };
}
function rowToTask_(r) {
  var list = r.list || (String(r.group).toLowerCase() === 'personal' ? 'personal' : 'work');
  return {
    id: r.id, title: r.title, list: list, group: r.group, due: r.due, time: okTime_(r.time), mins: Number(r.mins) || 30,
    notes: r.notes, parent: r.parent, done: bool_(r.done), doneOn: r.doneOn, created: r.created,
    order: Number(r.order) || 0, repeat: r.repeat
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

// ---------- settings, streaks ----------
function saveConfig_(c) {
  c = c || {};
  setSettings_({
    name: c.name || '',
    dayStart: okTime_(c.dayStart) || '08:00',
    dayEnd: okTime_(c.dayEnd) || '23:00',
    lead: String(Math.max(0, Math.min(60, Number(c.lead) || 0)))
  });
  return { saved: true };
}
function saveLog_(L) {
  L = L || {};
  var days = {};
  (L.active || []).forEach(function (d) { (days[d] = days[d] || {}).active = true; });
  (L.wrapped || []).forEach(function (d) { (days[d] = days[d] || {}).wrapped = true; });
  writeAll_('Log', Object.keys(days).sort().map(function (d) { return { date: d, active: days[d].active ? 'TRUE' : 'FALSE', wrapped: days[d].wrapped ? 'TRUE' : 'FALSE' }; }));
  return { saved: true };
}

// ---------- load everything ----------
function load_() {
  var set = settings_();
  var config = {
    v: 5, name: set.name || '', dayStart: set.dayStart || '08:00', dayEnd: set.dayEnd || '23:00', lead: Number(set.lead) || 0
  };
  var tasks = rows_('Tasks').filter(function (r) { return r.id; }).map(rowToTask_);
  var log = { active: [], wrapped: [] };
  rows_('Log').forEach(function (r) { if (bool_(r.active)) log.active.push(r.date); if (bool_(r.wrapped)) log.wrapped.push(r.date); });
  return {
    schema: SCHEMA, config: config, tasks: tasks, log: log, push: { devices: subs_().length },
    sheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl(), at: new Date().toISOString()
  };
}

// ---------- moving to the timed-task layout (runs once) ----------
function ensureMigrated_() {
  if (PropertiesService.getScriptProperties().getProperty('SCHEMA') === SCHEMA) return;
  locked_(migrate_);
}
function migrate_() {
  var props = PropertiesService.getScriptProperties();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var set = {};
  readTab_('Settings').forEach(function (r) { if (r.key) set[r.key] = r.value; });
  if (set.schema === SCHEMA) { props.setProperty('SCHEMA', SCHEMA); return false; }

  var today = today_(), stamp = new Date().toISOString(), seq = 0;
  var sh = ss.getSheetByName('Tasks'), tasks = [];
  if (sh) {
    tasks = readTab_('Tasks').filter(function (o) { return o.id; }).map(function (o) {
      var time = okTime_(o.time), mins = Number(o.mins) || '', due = o.due || '';
      if (!time && o.blockId && okTime_(o.blockStart)) {     // a task placed in a calendar block keeps that block's day and time
        time = okTime_(o.blockStart);
        var m = (min_(o.blockEnd) || 0) - (min_(o.blockStart) || 0);
        mins = m > 0 ? m : 30;
        if (o.blockDate) due = o.blockDate;
      }
      if (time && !mins) mins = 30;
      return { id: o.id, title: o.title, group: o.group, list: o.list, due: due, time: time, mins: mins, done: o.done || 'FALSE',
        doneOn: o.doneOn, notes: o.notes, parent: o.parent, repeat: o.repeat, order: o.order, created: o.created };
    });
    var w = Math.max(sh.getLastColumn(), SHEETS.Tasks.length);
    sh.getRange(1, 1, Math.max(sh.getMaxRows(), 1), w).clearContent();
    sh.getRange(1, 1, 1, SHEETS.Tasks.length).setNumberFormat('@').setValues([SHEETS.Tasks]).setFontWeight('bold');
  }

  // everyday items become tasks that repeat every day, at the time they were last planned for (if any)
  var daily = readTab_('Daily'), plans = readTab_('Plans');
  var openDailyTitles = tasks.filter(function (t) { return t.repeat === 'daily' && !bool_(t.done); })
    .map(function (t) { return String(t.title).trim().toLowerCase(); });
  daily.forEach(function (d) {
    var name = String(d.name || '').trim();
    if (!name || openDailyTitles.indexOf(name.toLowerCase()) >= 0) return;
    var mine = plans.filter(function (p) { return p.key === d.id && okTime_(p.start); })
      .sort(function (a, b) { return a.date < b.date ? -1 : 1; });
    var p = mine.filter(function (x) { return x.date >= today; })[0] || mine[mine.length - 1];
    tasks.push({ id: 'd' + newId_(), title: name, group: 'personal', list: 'personal', due: today, time: p ? okTime_(p.start) : '',
      mins: Number(d.minutes) || 30, done: 'FALSE', doneOn: '', notes: '', parent: '', repeat: 'daily', order: Date.now() + (seq++), created: stamp });
    openDailyTitles.push(name.toLowerCase());
  });
  // one-off plan items for today or later become timed tasks
  var dailyIds = daily.map(function (d) { return d.id; });
  plans.forEach(function (p) {
    if (!p.date || p.date < today || bool_(p.done) || dailyIds.indexOf(p.key) >= 0 || !p.name) return;
    if (tasks.some(function (t) { return t.title === p.name && t.due === p.date; })) return;
    tasks.push({ id: 'p' + newId_(), title: p.name, group: 'personal', list: 'personal', due: p.date, time: okTime_(p.start),
      mins: Number(p.minutes) || 30, done: 'FALSE', doneOn: '', notes: '', parent: '', repeat: '', order: Date.now() + (seq++), created: stamp });
  });
  writeAll_('Tasks', tasks);

  var vals = { schema: SCHEMA };
  if (!set.dayStart) vals.dayStart = '08:00';
  if (!set.dayEnd) vals.dayEnd = okTime_(set.bedtime) || '23:00';
  if (!set.lead) vals.lead = '0';
  sheet_('Settings');
  setSettings_(vals);
  props.setProperty('SCHEMA', SCHEMA);
  props.setProperty('DIRTY', '1');
  return true;
}
function newId_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 10); }

// ---------- reminders ----------
// Runs every minute from the timer that setup adds. Sends a push when a task's time comes.
function tick() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try { rollover_(); check_(false); } finally { lock.releaseLock(); }
}
// Once a day, after midnight India time: unfinished tasks from earlier days move to today.
// One-off tasks lose their time (they show under Anytime today); daily repeats keep their usual time.
// Weekly and monthly repeats stay on their own day, so their weekly or monthly date doesn't shift.
function rollover_() {
  var props = PropertiesService.getScriptProperties(), today = today_();
  if (props.getProperty('SCHEMA') !== SCHEMA || props.getProperty('ROLLED') === today) return 0;
  var sh = sheet_('Tasks'), head = SHEETS.Tasks, n = sh.getLastRow(), moved = 0;
  if (n > 1) {
    var rng = sh.getRange(2, 1, n - 1, head.length), vals = rng.getDisplayValues();
    var iDue = head.indexOf('due'), iTime = head.indexOf('time'), iDone = head.indexOf('done'), iRep = head.indexOf('repeat');
    vals.forEach(function (r) {
      if (!r[0] || bool_(r[iDone]) || !r[iDue] || r[iDue] >= today) return;
      if (r[iRep] && r[iRep] !== 'daily') return;
      r[iDue] = today; if (!r[iRep]) r[iTime] = '';
      moved++;
    });
    if (moved) { rng.setNumberFormat('@').setValues(vals); props.setProperty('DIRTY', '1'); }
  }
  props.setProperty('ROLLED', today);
  return moved;
}
function check_(force) {
  var props = PropertiesService.getScriptProperties(), now = Date.now();
  if (props.getProperty('SCHEMA') !== SCHEMA) return { skipped: 'old_layout' };
  var subs = subs_();
  if (!subs.length) return { skipped: 'no_devices' };
  var next = Number(props.getProperty('NEXT') || 0), checked = Number(props.getProperty('CHECKED') || 0);
  var dirty = props.getProperty('DIRTY') === '1';
  if (!force && !dirty && now - checked < 3600000 && (next ? now < next - 45000 : true)) return { skipped: 'nothing_due' };

  var lead = Number(settings_().lead) || 0, sent = JSON.parse(props.getProperty('SENT') || '[]');
  var due = [], soonest = 0, yday = Utilities.formatDate(new Date(now - 86400000), TZ, 'yyyy-MM-dd');
  rows_('Tasks').forEach(function (r) {
    if (!r.id || bool_(r.done) || !r.due || !okTime_(r.time) || r.due < yday) return;
    var start = Date.parse(r.due + 'T' + okTime_(r.time) + ':00+05:30');
    if (!isFinite(start)) return;
    var at = start - lead * 60000, key = r.id + '|' + r.due + '|' + okTime_(r.time);
    if (at <= now + 30000 && at > now - 15 * 60000) {
      if (sent.indexOf(key) < 0) due.push({ key: key, r: r, at: at });
    } else if (at > now + 30000 && (!soonest || at < soonest)) soonest = at;
  });
  var result = { due: due.length, sent: [] };
  if (due.length) {
    var items = due.map(function (d) {
      var s = min_(d.r.time), m = Number(d.r.mins) || 30, grp = String(d.r.group).toLowerCase() === 'work' ? 'Work' : 'Personal';
      return { key: d.key, id: d.r.id, title: d.r.title || 'Task', due: d.r.due, time: okTime_(d.r.time), mins: m,
        body: (lead ? 'Starts at ' : '') + lbl_(s) + ' to ' + lbl_((s + m) % 1440) + ' · ' + grp };
    });
    addPending_(items);
    result.sent = pushAll_(subs);
    due.forEach(function (d) { sent.push(d.key); });
    sent = sent.filter(function (k) { return k.split('|')[1] >= yday; }).slice(-150);
    props.setProperty('SENT', JSON.stringify(sent));
  }
  props.setProperty('NEXT', String(soonest || 0));
  props.setProperty('CHECKED', String(now));
  props.setProperty('DIRTY', '0');
  return result;
}
function addPending_(items) {
  var props = PropertiesService.getScriptProperties(), now = Date.now();
  var list = JSON.parse(props.getProperty('PENDING') || '[]').filter(function (p) { return now - p.sent < 15 * 60000; });
  list.push({ sent: now, items: items });
  while (JSON.stringify(list).length > 8000 && list.length > 1) list.shift();
  props.setProperty('PENDING', JSON.stringify(list));
}
function pending_() {
  var now = Date.now(), out = [];
  JSON.parse(PropertiesService.getScriptProperties().getProperty('PENDING') || '[]').forEach(function (p) {
    if (now - p.sent < 15 * 60000) out = out.concat(p.items);
  });
  return out;
}
function testPush_() {
  var subs = subs_();
  if (!subs.length) throw new Error('no_devices');
  addPending_([{ key: 'test|' + Date.now(), id: 'test', title: 'Day Planner test', body: 'Reminders are working on this phone.' }]);
  return { sent: pushAll_(subs) };
}

// ---------- devices ----------
var PUSH_HOSTS = /^https:\/\/(fcm\.googleapis\.com|android\.googleapis\.com|[a-z0-9.-]*\.push\.services\.mozilla\.com|[a-z0-9.-]*\.notify\.windows\.com|web\.push\.apple\.com)\//;
function subs_() { return JSON.parse(PropertiesService.getScriptProperties().getProperty('SUBS') || '[]'); }
function saveSubs_(s) { PropertiesService.getScriptProperties().setProperty('SUBS', JSON.stringify(s)); }
function subscribe_(a) {
  var ep = String(a.endpoint || '');
  if (!PUSH_HOSTS.test(ep) || ep.length > 1200) throw new Error('bad_endpoint');
  return locked_(function () {
    var s = subs_().filter(function (x) { return x.endpoint !== ep; });
    s.push({ endpoint: ep, at: new Date().toISOString(), ua: String(a.ua || '').slice(0, 80) });
    s = s.slice(-5);
    saveSubs_(s);
    PropertiesService.getScriptProperties().setProperty('DIRTY', '1');
    return { devices: s.length };
  });
}
function unsubscribe_(ep) {
  return locked_(function () { var s = subs_().filter(function (x) { return x.endpoint !== ep; }); saveSubs_(s); return { devices: s.length }; });
}
function pushAll_(subs) {
  var out = [], keep = [];
  subs.forEach(function (s) {
    var code = 0, text = '';
    try {
      var r = UrlFetchApp.fetch(s.endpoint, {
        method: 'post', muteHttpExceptions: true, payload: '', contentType: 'application/octet-stream',
        headers: { TTL: '900', Urgency: 'high', Authorization: vapidHeader_(s.endpoint) }
      });
      code = r.getResponseCode(); text = String(r.getContentText() || '').slice(0, 200);
    } catch (err) { text = String(err && err.message || err).slice(0, 200); }
    if (code !== 404 && code !== 410) keep.push(s);
    out.push({ code: code, text: code >= 200 && code < 300 ? '' : text });
  });
  if (keep.length !== subs.length) saveSubs_(keep);
  return out;
}

// ---------- web push signing (VAPID, ES256 on the P-256 curve) ----------
function vapid_() {
  var props = PropertiesService.getScriptProperties();
  var d = props.getProperty('VAPID_D'), pub = props.getProperty('VAPID_PUB');
  if (d && pub) return { d: d, pub: pub };
  var E = ec_(), k = E.zero;
  while (k <= E.one || k >= E.n) {
    var seed = [];
    for (var i = 0; i < 4; i++) seed = seed.concat(Utilities.newBlob(Utilities.getUuid() + ':' + Date.now() + ':' + Math.random()).getBytes());
    k = big_(ub_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, seed)));
  }
  var Q = affine_(mul_(k, [E.gx, E.gy, E.one]));
  d = hex_(k); pub = b64u_([4].concat(bytes_(Q[0], 32), bytes_(Q[1], 32)));
  props.setProperty('VAPID_D', d); props.setProperty('VAPID_PUB', pub);
  return { d: d, pub: pub };
}
function vapidHeader_(endpoint) {
  var aud = endpoint.match(/^https:\/\/[^\/]+/)[0], v = vapid_(), props = PropertiesService.getScriptProperties();
  var cache = JSON.parse(props.getProperty('JWT') || '{}'), now = Math.floor(Date.now() / 1000);
  var c = cache[aud];
  if (!c || c.exp - now < 3600 || c.pub !== v.pub) {
    var exp = now + 12 * 3600;
    var head = b64u_(utf8_(JSON.stringify({ typ: 'JWT', alg: 'ES256' })));
    var body = b64u_(utf8_(JSON.stringify({ aud: aud, exp: exp, sub: APP_URL })));
    var sig = es256_(head + '.' + body, BigInt('0x' + v.d));
    c = { jwt: head + '.' + body + '.' + b64u_(sig), exp: exp, pub: v.pub };
    cache[aud] = c;
    props.setProperty('JWT', JSON.stringify(cache));
  }
  return 'vapid t=' + c.jwt + ', k=' + v.pub;
}
function selfTest_() {
  var v = vapid_(), msg = 'day-planner-check-' + Date.now();
  var sig = es256_(msg, BigInt('0x' + v.d));
  var pub = unb64u_(v.pub);
  return es256Verify_(msg, sig, [big_(pub.slice(1, 33)), big_(pub.slice(33, 65))]);
}

var EC_ = null;
function ec_() {
  if (EC_) return EC_;
  EC_ = {
    p: BigInt('0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff'),
    n: BigInt('0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551'),
    gx: BigInt('0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'),
    gy: BigInt('0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5'),
    zero: BigInt(0), one: BigInt(1), two: BigInt(2), three: BigInt(3), four: BigInt(4), eight: BigInt(8)
  };
  return EC_;
}
function mod_(a, m) { var r = a % m; return r < ec_().zero ? r + m : r; }
function inv_(a, m) {
  var E = ec_(), lm = E.one, hm = E.zero, low = mod_(a, m), high = m;
  while (low > E.one) { var r = high / low, nm = hm - lm * r, nw = high - low * r; hm = lm; high = low; lm = nm; low = nw; }
  return mod_(lm, m);
}
// points in Jacobian form [X, Y, Z]; Z = 0 is the point at infinity
function dbl_(P) {
  var E = ec_(), p = E.p, X = P[0], Y = P[1], Z = P[2];
  if (Z === E.zero || Y === E.zero) return [E.one, E.one, E.zero];
  var YY = mod_(Y * Y, p), S = mod_(E.four * X * YY, p), ZZ = mod_(Z * Z, p);
  var M = mod_(E.three * (X - ZZ) * (X + ZZ), p);
  var X3 = mod_(M * M - E.two * S, p);
  var Y3 = mod_(M * (S - X3) - E.eight * YY * YY, p);
  var Z3 = mod_(E.two * Y * Z, p);
  return [X3, Y3, Z3];
}
function add_(P, Q) {
  var E = ec_(), p = E.p;
  if (P[2] === E.zero) return Q;
  if (Q[2] === E.zero) return P;
  var Z1Z1 = mod_(P[2] * P[2], p), Z2Z2 = mod_(Q[2] * Q[2], p);
  var U1 = mod_(P[0] * Z2Z2, p), U2 = mod_(Q[0] * Z1Z1, p);
  var S1 = mod_(P[1] * Q[2] * Z2Z2, p), S2 = mod_(Q[1] * P[2] * Z1Z1, p);
  if (U1 === U2) return S1 === S2 ? dbl_(P) : [E.one, E.one, E.zero];
  var H = mod_(U2 - U1, p), R = mod_(S2 - S1, p), HH = mod_(H * H, p), HHH = mod_(H * HH, p), V = mod_(U1 * HH, p);
  var X3 = mod_(R * R - HHH - E.two * V, p);
  var Y3 = mod_(R * (V - X3) - S1 * HHH, p);
  var Z3 = mod_(P[2] * Q[2] * H, p);
  return [X3, Y3, Z3];
}
function mul_(k, P) {
  var E = ec_(), R = [E.one, E.one, E.zero], bits = k.toString(2);
  for (var i = 0; i < bits.length; i++) { R = dbl_(R); if (bits[i] === '1') R = add_(R, P); }
  return R;
}
function affine_(P) {
  var E = ec_(), zi = inv_(P[2], E.p), zi2 = mod_(zi * zi, E.p);
  return [mod_(P[0] * zi2, E.p), mod_(P[1] * zi2 * zi, E.p)];
}
function es256_(msg, d) {
  var E = ec_(), n = E.n;
  var h = ub_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, sb_(utf8_(msg))));
  var e = mod_(big_(h), n), x = bytes_(d, 32), h1 = bytes_(e, 32);
  // deterministic k (RFC 6979, HMAC-SHA256)
  var V = [], K = [];
  for (var i = 0; i < 32; i++) { V.push(1); K.push(0); }
  K = hmac_(K, V.concat([0], x, h1)); V = hmac_(K, V);
  K = hmac_(K, V.concat([1], x, h1)); V = hmac_(K, V);
  while (true) {
    V = hmac_(K, V);
    var k = big_(V);
    if (k >= E.one && k < n) {
      var R = affine_(mul_(k, [E.gx, E.gy, E.one])), r = mod_(R[0], n);
      if (r !== E.zero) {
        var s = mod_(inv_(k, n) * (e + r * d), n);
        if (s !== E.zero) return bytes_(r, 32).concat(bytes_(s, 32));
      }
    }
    K = hmac_(K, V.concat([0])); V = hmac_(K, V);
  }
}
function es256Verify_(msg, sig, Q) {
  var E = ec_(), n = E.n;
  var r = big_(sig.slice(0, 32)), s = big_(sig.slice(32, 64));
  if (r < E.one || r >= n || s < E.one || s >= n) return false;
  var e = mod_(big_(ub_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, sb_(utf8_(msg))))), n);
  var w = inv_(s, n), u1 = mod_(e * w, n), u2 = mod_(r * w, n);
  var X = add_(mul_(u1, [E.gx, E.gy, E.one]), mul_(u2, [Q[0], Q[1], E.one]));
  if (X[2] === E.zero) return false;
  return mod_(affine_(X)[0], n) === r;
}
function hmac_(key, data) { return ub_(Utilities.computeHmacSha256Signature(sb_(data), sb_(key))); }
// byte helpers: Apps Script hands out bytes as -128..127; these work in 0..255
function ub_(a) { var o = []; for (var i = 0; i < a.length; i++) o.push(a[i] & 255); return o; }
function sb_(a) { var o = []; for (var i = 0; i < a.length; i++) o.push(a[i] > 127 ? a[i] - 256 : a[i]); return o; }
function utf8_(s) { return ub_(Utilities.newBlob(s).getBytes()); }
function big_(b) { var h = '0x0'; for (var i = 0; i < b.length; i++) h += (b[i] < 16 ? '0' : '') + b[i].toString(16); return BigInt(h); }
function hex_(x) { var h = x.toString(16); while (h.length < 64) h = '0' + h; return h; }
function bytes_(x, len) { var h = x.toString(16); while (h.length < len * 2) h = '0' + h; var o = []; for (var i = 0; i < len; i++) o.push(parseInt(h.substr(i * 2, 2), 16)); return o; }
function b64u_(b) { return Utilities.base64EncodeWebSafe(sb_(b)).replace(/=+$/, ''); }
function unb64u_(s) { return ub_(Utilities.base64DecodeWebSafe(s + '==='.slice((s.length + 3) % 4))); }
