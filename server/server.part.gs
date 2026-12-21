/* ============================================================
   Budget Wireless Commission Dashboard - secure backend
   Google Apps Script web app. Paste into Extensions > Apps Script
   of the Google Sheet that will hold users, data and the access log.
   Everything below the engine is the server. No data or passwords
   are ever stored in the GitHub site.
   ============================================================ */

var FULL = ['admin', 'backoffice'];            // roles with 100% control
var TRACKER_ROLES = ['backoffice'];            // only Backoffice may open the Tracker
var TOKEN_TTL = 21600;                         // session length in seconds (6 h, the CacheService maximum)
var MAX_FAILS = 5, LOCK_SECS = 900;            // 5 wrong passwords -> locked 15 min
// Seed accounts. Run setup() once, then DELETE these two passwords from this file.
var SEED = { 'Admin': { pw: 'HBArif#2026', role: 'admin' }, 'Backoffice': { pw: 'Bypass2026', role: 'backoffice' } };

/* ---------- helpers ---------- */
function fail_(m) { var e = new Error(m); e.user = true; throw e; }
function sh_(name, hdr) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); if (hdr) { s.appendRow(hdr); s.setFrozenRows(1); } }
  return s;
}
function hex_(b) { return b.map(function (x) { return ('0' + (x & 255).toString(16)).slice(-2); }).join(''); }
function hash_(salt, pw) { return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pw, Utilities.Charset.UTF_8)); }
function mk_(pw) { var salt = Utilities.getUuid().replace(/-/g, ''); return salt + '$' + hash_(salt, pw); }
function same_(stored, pw) { var p = String(stored).split('$'); return p.length === 2 && hash_(p[0], pw) === p[1]; }
function clean_(s, n) { s = String(s == null ? '' : s).slice(0, n || 80); return /^[=+\-@\t\r]/.test(s) ? "'" + s : s; }   // blocks spreadsheet formula injection
function low_(s) { return String(s || '').trim().toLowerCase(); }

/* ---------- storage (JSON chunks in the "Store" sheet) ---------- */
function kvGet_(key) {
  var v = sh_('Store', ['Key', 'Part', 'Json']).getDataRange().getValues(), parts = [];
  for (var i = 1; i < v.length; i++) if (v[i][0] === key) parts.push(v[i]);
  if (!parts.length) return null;
  parts.sort(function (a, b) { return a[1] - b[1]; });
  return JSON.parse(parts.map(function (r) { return String(r[2]).slice(1); }).join(''));
}
function kvSet_(key, obj) {
  var s = sh_('Store', ['Key', 'Part', 'Json']), v = s.getDataRange().getValues();
  for (var i = v.length - 1; i >= 1; i--) if (v[i][0] === key) s.deleteRow(i + 1);
  var j = JSON.stringify(obj), rows = [], p = 0;
  do { rows.push([key, p++, 'J' + j.slice((p - 1) * 40000, p * 40000)]); } while (p * 40000 < j.length);
  s.getRange(s.getLastRow() + 1, 1, rows.length, 3).setValues(rows);
}
function kvDel_(key) { var s = sh_('Store', ['Key', 'Part', 'Json']), v = s.getDataRange().getValues(); for (var i = v.length - 1; i >= 1; i--) if (v[i][0] === key) s.deleteRow(i + 1); }
function months_() {
  var v = sh_('Store', ['Key', 'Part', 'Json']).getDataRange().getValues(), seen = {}, out = [];
  for (var i = 1; i < v.length; i++) { var k = String(v[i][0]); if (k.indexOf('month:') === 0 && !seen[k]) { seen[k] = 1; out.push(k.slice(6)); } }
  var t = function (l) { var d = Date.parse('1 ' + l.replace('-', ' ')); return isNaN(d) ? 0 : d; };
  return out.sort(function (a, b) { return t(a) - t(b); });
}
function cfg_() { return kvGet_('config') || JSON.parse(JSON.stringify(BW.DEF)); }

/* ---------- users ---------- */
function users_() {
  var v = sh_('Users', ['UserID', 'Role', 'Name', 'PasswordHash']).getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length; i++) if (v[i][0]) out.push({ row: i + 1, id: String(v[i][0]), role: String(v[i][1]), name: String(v[i][2]), hash: String(v[i][3]) });
  return out;
}
function user_(id) { var k = low_(id), u = users_(); for (var i = 0; i < u.length; i++) if (low_(u[i].id) === k) return u[i]; return null; }
function upsert_(id, role, name, pw) {
  var s = sh_('Users', ['UserID', 'Role', 'Name', 'PasswordHash']), u = user_(id), row = [clean_(id, 40), role, clean_(name, 80), mk_(pw)];
  if (u) s.getRange(u.row, 1, 1, 4).setValues([row]); else s.appendRow(row);
}
function pub_(u) { return { id: u.id, role: u.role, name: u.name }; }

/* ---------- log ---------- */
function log_(id, role, ev, detail) { sh_('Log', ['Timestamp', 'UserID', 'Role', 'Event', 'Detail']).appendRow([new Date(), clean_(id, 60), clean_(role, 20), ev, clean_(detail, 120)]); }

/* ---------- setup (run once from the editor) ---------- */
function setup() {
  sh_('Users', ['UserID', 'Role', 'Name', 'PasswordHash']); sh_('Log', ['Timestamp', 'UserID', 'Role', 'Event', 'Detail']); sh_('Store', ['Key', 'Part', 'Json']);
  for (var id in SEED) if (!user_(id)) upsert_(id, SEED[id].role, '', SEED[id].pw);
  return 'Setup complete. Now delete the SEED passwords from this file, then Deploy > New deployment > Web app.';
}
// Run from the editor to change any password, e.g. setPassword('Admin','NewStrongPass!')
function setPassword(id, pw) { var u = user_(id); if (!u) throw new Error('No such user'); upsert_(u.id, u.role, u.name, pw); return 'Password updated for ' + u.id; }

/* ---------- web app entry ---------- */
function doGet() { return ContentService.createTextOutput(JSON.stringify({ ok: true, service: 'Budget Wireless API' })).setMimeType(ContentService.MimeType.JSON); }
function doPost(e) {
  var out;
  try { out = route_(JSON.parse(e.postData.contents)); }
  catch (err) { out = { ok: false, error: err && err.user ? err.message : 'Server error' }; if (!(err && err.user)) console.error(err); }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function need_(u, roles) { if (roles.indexOf(u.role) < 0) fail_('Not allowed'); }
function auth_(token) {
  var j = token && CacheService.getScriptCache().get('t:' + String(token).slice(0, 100));
  if (!j) fail_('SESSION');
  return JSON.parse(j);
}

function route_(q) {
  if (q.action === 'login') return login_(q);
  var u = auth_(q.token);
  switch (q.action) {
    case 'whoami': return { ok: true, user: pub_(u) };
    case 'logout': CacheService.getScriptCache().remove('t:' + q.token); log_(u.id, u.role, 'logout', ''); return { ok: true };
    case 'track': if (['store', 'emp', 'detail'].indexOf(q.detail) >= 0) log_(u.id, u.role, 'view', q.detail); return { ok: true };
    case 'data': return data_(u, q);
    case 'saveMonth': need_(u, FULL); return withLock_(function () { return saveMonth_(u, q); });
    case 'deleteMonth': need_(u, FULL); return withLock_(function () { var m = String(q.month || ''); if (months_().indexOf(m) < 0) fail_('No such month'); kvDel_('month:' + m); log_(u.id, u.role, 'delete_month', m); return { ok: true }; });
    case 'saveConfig': need_(u, FULL); return withLock_(function () { return saveConfig_(u, q); });
    case 'listUsers': need_(u, FULL); return { ok: true, users: users_().map(pub_) };
    case 'importUsers': need_(u, FULL); return withLock_(function () { return importUsers_(u, q); });
    case 'deleteUser': need_(u, FULL); return withLock_(function () { return deleteUser_(u, q); });
    case 'log': need_(u, TRACKER_ROLES); return logData_();
  }
  fail_('Unknown action');
}
function withLock_(fn) { var l = LockService.getScriptLock(); l.waitLock(20000); try { return fn(); } finally { l.releaseLock(); } }

/* ---------- login ---------- */
function login_(q) {
  var id = String(q.id || '').trim().slice(0, 60), pw = String(q.password || '').slice(0, 200);
  if (!id || !pw) fail_('Enter your user ID and password');
  var cache = CacheService.getScriptCache(), fk = 'f:' + low_(id), n = +cache.get(fk) || 0;
  if (n >= MAX_FAILS) { log_(id, '', 'locked', 'too many attempts'); fail_('Too many failed attempts. Try again in 15 minutes.'); }
  var u = user_(id);
  if (!u || !same_(u.hash, pw)) { cache.put(fk, String(n + 1), LOCK_SECS); log_(id, u ? u.role : '', 'failed_login', 'attempt ' + (n + 1)); fail_('Invalid user ID or password'); }
  cache.remove(fk);
  var token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  cache.put('t:' + token, JSON.stringify(pub_(u)), TOKEN_TTL);
  log_(u.id, u.role, 'login', '');
  return { ok: true, token: token, user: pub_(u) };
}

/* ---------- data (authorization happens HERE, not in the browser) ---------- */
function scope_(rows, cfg, u) {
  var full = BW.compute(rows, cfg), key = BW.N(u.name);
  if (u.role === 'store') {
    var stores = full.stores.filter(function (s) { return BW.N(s.store) === key || String(s.code) === String(u.name).trim(); });
    return { stores: stores, emps: BW.buildEmps(stores), lines: [] };
  }
  if (u.role === 'employee') {
    var mine = full.stores.map(function (s) { return Object.assign({}, s, { lines: s.lines.filter(function (l) { return BW.N(l.emp) === key; }) }); })
      .filter(function (s) { return s.lines.length; });
    return { stores: [], emps: BW.buildEmps(mine), lines: [] };
  }
  fail_('Not allowed');
}
function data_(u, q) {
  var ms = months_(), label = q.month && ms.indexOf(q.month) >= 0 ? q.month : ms[ms.length - 1], cfg = cfg_(), isFull = FULL.indexOf(u.role) >= 0;
  if (!label) return { ok: true, months: [], label: null, user: pub_(u), cfg: isFull ? cfg : null, rows: [], wb: {} };
  var m = kvGet_('month:' + label);
  if (isFull) return { ok: true, months: ms, label: label, rows: m.rows, wb: m.wb, cfg: cfg, user: pub_(u) };
  return { ok: true, months: ms, label: label, res: scope_(m.rows, cfg, u), user: pub_(u) };
}
function num_(v) { v = +v; return isFinite(v) ? v : 0; }
function saveMonth_(u, q) {
  var label = String(q.label || '').trim();
  if (!/^[A-Za-z]+-\d{4}$/.test(label)) fail_('Month label must look like September-2026');
  if (!Array.isArray(q.rows) || !q.rows.length || q.rows.length > 5000) fail_('No rows in file');
  var rows = q.rows.map(function (r) {
    return { code: clean_(r.code, 20), store: String(r.store || '').slice(0, 80), emp: String(r.emp || '').slice(0, 80), acts: num_(r.acts), sec: num_(r.sec), canc: num_(r.canc), qual: num_(r.qual), acc: num_(r.acc), air: num_(r.air), sheet: num_(r.sheet) };
  });
  var wb = { stores: {}, exempt: [] }, st = (q.wb && q.wb.stores) || {};
  Object.keys(st).forEach(function (k) { wb.stores[String(k).slice(0, 80)] = { plan: st[k].plan === 'Plan 1' ? 'Plan 1' : 'Plan 2', exempt: !!st[k].exempt }; });
  wb.exempt = ((q.wb && q.wb.exempt) || []).map(function (x) { return String(x).slice(0, 80); }).slice(0, 500);
  kvSet_('month:' + label, { rows: rows, wb: wb });
  var cfg = cfg_(); cfg.stores = cfg.stores || {};
  Object.keys(wb.stores).forEach(function (k) { if (!cfg.stores[k]) cfg.stores[k] = wb.stores[k]; });
  var ex = (cfg.exempt || []).concat(wb.exempt), seen = {}; cfg.exempt = ex.filter(function (x) { var k = BW.N(x); return seen[k] ? false : (seen[k] = 1); });
  kvSet_('config', cfg);
  log_(u.id, u.role, 'upload', label + ' (' + rows.length + ' rows)');
  return { ok: true, label: label };
}
function saveConfig_(u, q) {
  var c = q.cfg || {}, old = cfg_(), nc = JSON.parse(JSON.stringify(old)), keys = Object.keys(old.plans || {});
  keys.forEach(function (p) { if (c.plans && c.plans[p]) { nc.plans[p] = { acts: [0, 1, 2].map(function (i) { return num_(c.plans[p].acts[i]); }), acc: [0, 1, 2].map(function (i) { return num_(c.plans[p].acc[i]); }) }; } });
  nc.rate = [0, 1, 2].map(function (i) { return num_(c.rate && c.rate[i]); });
  nc.pct = [0, 1, 2].map(function (i) { return num_(c.pct && c.pct[i]); });
  nc.base = num_(c.base); nc.air = num_(c.air);
  nc.stores = {}; Object.keys(c.stores || {}).forEach(function (k) { nc.stores[String(k).slice(0, 80)] = { plan: keys.indexOf(c.stores[k].plan) >= 0 ? c.stores[k].plan : 'Plan 2', exempt: !!c.stores[k].exempt }; });
  nc.withhold = (c.withhold || []).map(function (x) { return String(x).slice(0, 80); }).slice(0, 1000);
  kvSet_('config', nc);
  log_(u.id, u.role, 'rules', 'plan rules updated');
  return { ok: true };
}
function importUsers_(u, q) {
  var list = Array.isArray(q.users) ? q.users.slice(0, 2000) : [], done = 0, skipped = [], names = {}, ms = months_();
  if (ms.length) kvGet_('month:' + ms[ms.length - 1]).rows.forEach(function (r) { names[BW.N(r.store)] = 1; names[String(r.code)] = 1; names[BW.N(r.emp)] = 1; });
  var unmatched = [];
  list.forEach(function (x) {
    var id = String(x.id || '').trim(), pw = String(x.password || ''), role = x.role === 'employee' ? 'employee' : x.role === 'store' ? 'store' : '', name = String(x.name || '').trim();
    if (!id || id.length > 40 || pw.length < 4 || pw.length > 80 || !role || !name) { skipped.push(id || '(blank)'); return; }
    if (FULL.indexOf(low_(id)) >= 0 || /^(admin|backoffice)$/i.test(id)) { skipped.push(id); return; }
    var ex = user_(id); if (ex && FULL.indexOf(ex.role) >= 0) { skipped.push(id); return; }
    upsert_(id, role, name, pw); done++;
    if (ms.length && !names[BW.N(name)]) unmatched.push(id + ' -> ' + name);
  });
  log_(u.id, u.role, 'users', done + ' imported');
  return { ok: true, imported: done, skipped: skipped, unmatched: unmatched };
}
function deleteUser_(u, q) {
  var t = user_(q.id); if (!t) fail_('No such user');
  if (FULL.indexOf(t.role) >= 0) fail_('Admin and Backoffice accounts cannot be deleted');
  sh_('Users').deleteRow(t.row); log_(u.id, u.role, 'users', 'deleted ' + t.id);
  return { ok: true };
}
function logData_() {
  var s = sh_('Log', ['Timestamp', 'UserID', 'Role', 'Event', 'Detail']), n = s.getLastRow();
  if (n < 2) return { ok: true, log: [] };
  var from = Math.max(2, n - 19999), v = s.getRange(from, 1, n - from + 1, 5).getValues();
  return { ok: true, log: v.map(function (r) { return { t: r[0] instanceof Date ? r[0].toISOString() : String(r[0]), id: r[1], role: r[2], ev: r[3], detail: r[4] }; }).reverse() };
}
