/**
 * ============================================================================
 *  HISAAB — server side.   Google Apps Script + a Google Sheet as the database.
 * ============================================================================
 *  Setup (2 minutes, once):
 *    1. Make a new Google Sheet. Name it e.g. "HISAAB DATA".
 *    2. Extensions ▸ Apps Script.  Delete whatever is there, paste this file.
 *    3. Save.  Then Deploy ▸ New deployment ▸ type "Web app"
 *         Execute as:      Me
 *         Who has access:  Anyone            <-- required, the site is public HTML
 *       Deploy, authorise, and COPY THE WEB APP URL (.../exec).
 *    4. Paste that URL into index.html at API_URL near the top.
 *
 *  Changing passwords later: edit USERS below, Save, then
 *  Deploy ▸ Manage deployments ▸ (pencil) ▸ Version: New version ▸ Deploy.
 * ============================================================================
 */

/* ------------------------------------------------------------------ CONFIG */

// password  ->  person.  A password IS the login; whoever types it is that user.
// These are only the STARTING passwords. Once BASIL saves anything in
// Admin settings, the live list lives in the SETTINGS tab of the Sheet and
// this block is ignored. Passwords are matched trimmed and case-insensitively.
var USERS = {
  's'   : 'BASIL',
  'si'  : 'SARIM',
  'sia' : 'RAMISH',
  'siam': 'RAYYAN'
};

// Change this to any random text once, before you go live. It signs the login
// tokens. Changing it later just logs everybody out.
var SECRET = 'change-me-to-any-random-text-9f3a71';

// How long a login lasts before it asks again (days).
var TOKEN_DAYS = 30;

// THE WAY BACK IN. This password always works and always signs you in as an
// administrator, whatever Admin settings says. It exists so a mistake in there
// can never lock you out of your own books. It lives only here in the script,
// never in the public page. Change it to something of your own and keep it
// somewhere safe; set it to '' to switch it off entirely.
var RECOVERY = 'siam-1808';

// Leave blank when this script lives inside the Sheet (Extensions ▸ Apps Script).
// Otherwise put the Sheet id from its URL here.
var SHEET_ID = '';

// Accounts created the first time the Sheet is set up.
var DEFAULT_ACCOUNTS = ['SIAM FULL DETAIL', 'AUS/JPN', 'UK/USA', 'BKK/DXB', 'CASH TOTAL', 'VAT', 'SALES'];
var DEFAULT_CURRENCY = 'AED';

/* ----------------------------------------------------------------- TAB DEFS */

var T = {
  ACCOUNTS: { name: 'ACCOUNTS', cols: ['id', 'name', 'currency', 'opening', 'pos', 'deleted', 'updatedAt'] },
  ENTRIES : { name: 'ENTRIES',  cols: ['id', 'accountId', 'date', 'details', 'payBy', 'amount', 'tag', 'pos', 'deleted', 'createdBy', 'createdAt', 'updatedBy', 'updatedAt'] },
  SIDE    : { name: 'SIDE',     cols: ['id', 'accountId', 'kind', 'name', 'amount', 'deleted', 'updatedAt'] },
  AUDIT   : { name: 'AUDIT',    cols: ['ts', 'user', 'action', 'account', 'entryId', 'field', 'oldValue', 'newValue', 'note', 'opId'] },
  SETTINGS: { name: 'SETTINGS', cols: ['key', 'value'] },
  /* ---- SARIM CARS: one row per vehicle (kind "unit") or per shipment charge (kind "charge") ---- */
  CARS    : { name: 'CARS',  cols: ['id', 'kind', 'chassis', 'detail', 'make', 'model', 'year', 'body',
                                    'colour', 'transmission', 'engineNo', 'supplier', 'date', 'aed', 'usd',
                                    'status', 'customer', 'destination', 'batch', 'driveUrl', 'notes',
                                    'pos', 'deleted', 'createdBy', 'createdAt', 'updatedBy', 'updatedAt'] },
  COSTS   : { name: 'COSTS', cols: ['id', 'carId', 'date', 'description', 'amount', 'pos', 'deleted',
                                    'createdBy', 'createdAt', 'updatedBy', 'updatedAt'] }
};
var TEXT_COLS = { ENTRIES: ['date', 'createdAt', 'updatedAt', 'id', 'accountId', 'tag'], ACCOUNTS: ['updatedAt', 'id'],
                  SIDE: ['updatedAt', 'id', 'accountId'], AUDIT: ['ts'],
                  CARS: ['id', 'chassis', 'date', 'engineNo', 'year', 'createdAt', 'updatedAt'],
                  COSTS: ['id', 'carId', 'date', 'createdAt', 'updatedAt'] };

/* ------------------------------------------------------------------ CONFIG
   Everything BASIL can change from Admin settings lives as one JSON blob in
   the SETTINGS tab, key "config". It is read on every request (cached for a
   few seconds) so a change reaches the other three within one poll.        */

var CFG_KEY = 'config';
var CFG_CACHE_S = 8;

function defaultConfig() {
  var people = [], seen = {};
  for (var k in USERS) if (!seen[USERS[k]]) { seen[USERS[k]] = 1; people.push({ name: USERS[k], password: k }); }
  return {
    v: 1,
    users: people,
    admins: ['BASIL'],
    perms: {},                 // name -> { cars, edit, del, importExport, undo, accounts:[ids]|"all" }
    enforce: false,            // when true the server hides and refuses, not just the browser
    usdRate: 3.67,
    splitAccounts: ['AUS/JPN', 'UK/USA'],
    excludeFromAll: 'CASH',
    company: 'SIAM B K K INTERNATIONAL GENERAL TRADING L.L.C',
    shortName: 'SIAM B K K',
    defaultTheme: 'light',
    auditKeep: 4000,
    confirmDelete: true,
    lockedAccounts: [],
    signalUrl: ''
  };
}
function readConfig() {
  var c = CacheService.getScriptCache(), hit = c.get(CFG_KEY), cfg = null;
  if (hit) { try { cfg = JSON.parse(hit); } catch (e) { cfg = null; } }
  if (!cfg) {
    var rows = readTab(T.SETTINGS), raw = '';
    for (var i = 0; i < rows.length; i++) if (String(rows[i].key) === CFG_KEY) raw = String(rows[i].value || '');
    if (raw) { try { cfg = JSON.parse(raw); } catch (e) { cfg = null; } }
  }
  cfg = healConfig(cfg);
  c.put(CFG_KEY, JSON.stringify(cfg), CFG_CACHE_S);
  return cfg;
}
/* Whatever is in the Sheet, what comes out of here is always usable: a real
   list of people, every one of them able to log in, at least one in charge.  */
function healConfig(cfg) {
  var d = defaultConfig();
  if (!cfg || typeof cfg !== 'object') return d;
  if (!cfg.users || !cfg.users.length || Object.prototype.toString.call(cfg.users) !== '[object Array]')
    cfg.users = d.users;
  var known = {};
  for (var k in USERS) known[USERS[k]] = k;
  var live = [];
  for (var j = 0; j < cfg.users.length; j++) {
    var u = cfg.users[j] || {};
    u.name = String(u.name || '').trim().toUpperCase();
    if (!u.name) continue;
    if (!u.password && known[u.name]) u.password = known[u.name];
    if (u.password) live.push(u);
  }
  if (!live.length) live = d.users;
  cfg.users = live;
  var names = {};
  live.forEach(function (x) { names[x.name] = 1; });
  cfg.admins = (cfg.admins || []).filter(function (n) { return names[n]; });
  if (!cfg.admins.length) cfg.admins = d.admins.filter(function (n) { return names[n]; });
  if (!cfg.admins.length) cfg.admins = [live[0].name];
  for (var f in d) if (cfg[f] === undefined) cfg[f] = d[f];
  return cfg;
}
function writeConfig(cfg) {
  var sh = tab(T.SETTINGS), last = sh.getLastRow(), row = 0;
  if (last >= 2) {
    var keys = sh.getRange(2, 1, last - 1, 1).getValues();   // one read, not one per row
    for (var i = 0; i < keys.length; i++) if (String(keys[i][0]) === CFG_KEY) { row = i + 2; break; }
  }
  var json = JSON.stringify(cfg);
  if (!row) row = Math.max(last, 1) + 1;
  sh.getRange(row, 1, 1, 2).setValues([[CFG_KEY, json]]);
  CacheService.getScriptCache().put(CFG_KEY, json, CFG_CACHE_S);
}
function normPw(v) { return String(v == null ? '' : v).trim().toLowerCase(); }
function userForPassword(pw) {
  var want = normPw(pw);
  if (!want) return '';
  var cfg = readConfig();
  for (var i = 0; i < cfg.users.length; i++) {
    if (cfg.users[i].password && normPw(cfg.users[i].password) === want) return String(cfg.users[i].name);
  }
  /* One deliberate way back in. It does not depend on the SETTINGS tab, so a bad
     save can never lock you out of your own books — but it is a single, known
     password rather than the old ones staying alive for ever.                */
  if (RECOVERY && want === normPw(RECOVERY)) return cfg.admins[0] || 'BASIL';
  return '';
}
function isAdminUser(cfg, name) {
  return (cfg.admins || []).indexOf(name) > -1;
}
function permsFor(cfg, name) {
  var p = (cfg.perms || {})[name] || {};
  var admin = isAdminUser(cfg, name);
  return {
    admin: admin,
    cars: admin || p.cars !== false,
    edit: admin || p.edit !== false,
    del: admin || p.del !== false,
    importExport: admin ? true : p.importExport === true,
    bank: admin ? true : p.bank === true,
    undo: admin || p.undo !== false,
    accounts: (p.accounts && p.accounts !== 'all' && !admin) ? p.accounts : 'all'
  };
}
function canSeeAccount(perm, id) { return perm.accounts === 'all' || perm.accounts.indexOf(id) > -1; }
/* "Enforce on the server" is on and this person is not an administrator:
   from here on the Sheet only ever sends them what they are allowed, and
   refuses anything they try outside it.                                    */
function isStrict(cfg, perm, user) { return !!cfg.enforce && !!user && !perm.admin; }
/* …and kept to particular accounts (not "all"): they also do not see who else
   uses the books — not the other people, not who is online, not who signed
   in, and not what anyone outside their own circle did.                    */
function isScoped(cfg, perm, user) { return isStrict(cfg, perm, user) && perm.accounts !== 'all'; }
/* Their circle: themselves, and anyone else (not an admin) who is kept to the
   same accounts or fewer of them — e.g. RAMISH and RAYYAN, both on CASH. */
function peersOf(cfg, user) {
  var me = permsFor(cfg, user), out = {};
  out[user] = 1;
  if (me.accounts === 'all') return out;
  (cfg.users || []).forEach(function (u) {
    var p = permsFor(cfg, u.name);
    if (p.admin || p.accounts === 'all' || !p.accounts.length) return;
    if (p.accounts.every(function (id) { return me.accounts.indexOf(id) > -1; })) out[u.name] = 1;
  });
  return out;
}

/* ------------------------------------------------------------- ENTRY POINTS */

function doGet(e) {
  // JSONP fallback — used only if the browser blocks the normal POST.
  var p = e && e.parameter ? e.parameter : {};
  if (p.p) {
    var out = handle(safeParse(p.p));
    if (p.callback) {
      return ContentService.createTextOutput(p.callback + '(' + JSON.stringify(out) + ')')
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return json(out);
  }
  return ContentService.createTextOutput(
    'HISAAB backend is running. Point index.html at this URL.'
  ).setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  var body = e && e.postData ? e.postData.contents : '{}';
  return json(handle(safeParse(body)));
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function safeParse(s) { try { return JSON.parse(s); } catch (err) { return {}; } }

/* --------------------------------------------------------------- DISPATCHER */

function handle(req) {
  try {
    var action = req.action || '';
    if (action === 'ping')  return { ok: true, pong: true, time: nowISO() };
    if (action === 'login') return doLogin(req);

    var user = userFromToken(req.token);
    if (!user) return { ok: false, error: 'AUTH', message: 'Session expired — sign in again.' };

    if (action === 'pull')    return doPull(req, user);
    if (action === 'push')    return doPush(req, user);
    if (action === 'history') return doHistory(req, user);
    if (action === 'audit')   return doAudit(req, user);
    if (action === 'bye')     { dropPresence(user); return { ok: true }; }
    if (String(action).indexOf('snap') === 0) return doSnap(req, user);
    return { ok: false, error: 'BAD_ACTION', message: 'Unknown action: ' + action };
  } catch (err) {
    return { ok: false, error: 'SERVER', message: String(err && err.message ? err.message : err) };
  }
}

/* ---------------------------------------------------------------- SHEET I/O */

function book() { return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive(); }

function tab(def) {
  var ss = book(), sh = ss.getSheetByName(def.name);
  if (!sh) {
    sh = ss.insertSheet(def.name);
    sh.getRange(1, 1, 1, def.cols.length).setValues([def.cols]).setFontWeight('bold');
    sh.setFrozenRows(1);
    var txt = TEXT_COLS[def.name] || [];
    for (var i = 0; i < def.cols.length; i++) {
      if (txt.indexOf(def.cols[i]) > -1) sh.getRange(1, i + 1, sh.getMaxRows()).setNumberFormat('@');
    }
  }
  return sh;
}

function readTab(def) {
  var sh = tab(def), last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, def.cols.length).getValues(), out = [];
  for (var r = 0; r < vals.length; r++) {
    var o = { _row: r + 2 }, empty = true;
    for (var c = 0; c < def.cols.length; c++) {
      var v = vals[r][c];
      if (v instanceof Date) v = isoDay(v);
      o[def.cols[c]] = v;
      if (v !== '' && v !== null) empty = false;
    }
    if (!empty) out.push(o);
  }
  return out;
}

function appendRows(def, objs) {
  if (!objs.length) return;
  var sh = tab(def);
  var rows = objs.map(function (o) { return def.cols.map(function (c) { return o[c] == null ? '' : o[c]; }); });
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, def.cols.length).setValues(rows);
}

function writeRow(def, obj) {
  var sh = tab(def);
  var row = def.cols.map(function (c) { return obj[c] == null ? '' : obj[c]; });
  sh.getRange(obj._row, 1, 1, def.cols.length).setValues([row]);
}

function isoDay(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone() || 'UTC', 'yyyy-MM-dd');
}
function nowISO() { return new Date().toISOString(); }

/* -------------------------------------------------------------------- AUTH */

function sign(s) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, SECRET));
}
function makeToken(user) {
  var body = user + '|' + Date.now();
  return Utilities.base64EncodeWebSafe(body) + '.' + sign(body);
}
function userFromToken(tok) {
  if (!tok || tok.indexOf('.') < 0) return null;
  var parts = tok.split('.'), body;
  try { body = Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString(); }
  catch (e) { return null; }
  if (sign(body) !== parts[1]) return null;
  var bits = body.split('|'), user = bits[0], ts = Number(bits[1]);
  if (!user || !ts) return null;
  if (Date.now() - ts > TOKEN_DAYS * 864e5) return null;
  if (nameKnown(user)) return user;
  return null;
}
function nameKnown(name) {
  var cfg = readConfig();
  for (var i = 0; i < cfg.users.length; i++) if (cfg.users[i].name === name) return true;
  return false;
}

function doLogin(req) {
  var pw = String(req.password == null ? '' : req.password);
  var user = userForPassword(pw);
  if (!user) {
    Utilities.sleep(400); // gentle brake on guessing
    return { ok: false, error: 'BAD_PASSWORD', message: 'That password does not match anyone.' };
  }
  ensureSetup();
  touchPresence(user);
  logAudit([{ ts: nowISO(), user: user, action: 'LOGIN', account: '', entryId: '', field: '', oldValue: '', newValue: '', note: 'signed in', opId: '' }]);
  var state = fullState('', user);
  state.ok = true;
  state.token = makeToken(user);
  state.user = user;
  var cfg = readConfig();
  /* someone kept to their own accounts is not told who else uses the books */
  state.people = isScoped(cfg, permsFor(cfg, user), user) ? [user] : peopleList();
  state.online = scopeOnline(onlineList(presenceAll()), user);
  return state;
}
function peopleList() {
  var cfg = readConfig(), out = [];
  for (var i = 0; i < cfg.users.length; i++) if (out.indexOf(cfg.users[i].name) < 0) out.push(cfg.users[i].name);
  return out;
}

/* ---------------------------------------------------------------- PRESENCE */
/* Kept in the script cache, not the Sheet — presence is throwaway data and
   writing it to a sheet on every poll would burn the daily runtime quota.   */

function presenceAll() {
  var raw = CacheService.getScriptCache().get('presence');
  return raw ? safeParse(raw) : {};
}
function touchPresence(user) {
  var p = presenceAll();
  p[user] = Date.now();
  CacheService.getScriptCache().put('presence', JSON.stringify(p), 300);
  return p;
}
function dropPresence(user) {
  var p = presenceAll();
  delete p[user];
  CacheService.getScriptCache().put('presence', JSON.stringify(p), 300);
}
function onlineList(p) {
  var now = Date.now(), out = [];
  for (var u in p) if (now - p[u] < 45000) out.push({ user: u, since: p[u] });
  return out;
}
/* who is online is not theirs to know either — they see themselves */
function scopeOnline(list, user) {
  var cfg = readConfig();
  if (!isScoped(cfg, permsFor(cfg, user), user)) return list;
  return list.filter(function (o) { return o.user === user; });
}

/* --------------------------------------------------------------- REVISIONS */

function getRev() { return Number(PropertiesService.getScriptProperties().getProperty('rev') || 0); }
function bumpRev() {
  var r = getRev() + 1;
  PropertiesService.getScriptProperties().setProperty('rev', String(r));
  return r;
}

/* -------------------------------------------------------------------- PULL */

function doPull(req, user) {
  var p = touchPresence(user);
  var rev = getRev();
  var online = scopeOnline(onlineList(p), user);

  // The cheap path: nothing changed since the caller last looked.
  if (req.rev && Number(req.rev) === rev && !req.full) {
    return { ok: true, rev: rev, online: online, changed: false, time: nowISO() };
  }
  var st = fullState(req.since && !req.full ? String(req.since) : '', user);
  st.ok = true;
  st.online = online;
  st.changed = true;
  return st;
}

function fullState(since, user) {
  var cfg = readConfig();
  var perm = permsFor(cfg, user || '');
  var strict = isStrict(cfg, perm, user);
  var accounts = readTab(T.ACCOUNTS).filter(function (a) { return !isTrue(a.deleted); });
  if (strict) accounts = accounts.filter(function (a) { return canSeeAccount(perm, a.id); });
  var okAcct = {};
  accounts.forEach(function (a) { okAcct[a.id] = 1; });
  var entries = readTab(T.ENTRIES);
  var side = readTab(T.SIDE);
  var cars = readTab(T.CARS);
  var costs = readTab(T.COSTS);

  var delEntries = [], delSide = [];
  /* a deleted line is only news to someone who could see its account */
  entries = entries.filter(function (e) {
    if (isTrue(e.deleted)) { if ((!since || String(e.updatedAt) > since) && (!strict || okAcct[e.accountId])) delEntries.push(e.id); return false; }
    return !since || String(e.updatedAt) > since;
  });
  side = side.filter(function (s) {
    if (isTrue(s.deleted)) { if ((!since || String(s.updatedAt) > since) && (!strict || okAcct[s.accountId])) delSide.push(s.id); return false; }
    return !since || String(s.updatedAt) > since;
  });
  var delCars = [], delCosts = [];
  cars = cars.filter(function (c) {
    if (isTrue(c.deleted)) { if (!since || String(c.updatedAt) > since) delCars.push(c.id); return false; }
    return !since || String(c.updatedAt) > since;
  });
  costs = costs.filter(function (c) {
    if (isTrue(c.deleted)) { if (!since || String(c.updatedAt) > since) delCosts.push(c.id); return false; }
    return !since || String(c.updatedAt) > since;
  });

  var auditRows = tailAudit(strict ? 600 : 60);
  var scoped = isScoped(cfg, perm, user), peers = scoped ? peersOf(cfg, user) : null;
  if (strict) {
    entries = entries.filter(function (e) { return okAcct[e.accountId]; });
    side    = side.filter(function (x) { return okAcct[x.accountId]; });
    if (!perm.cars) { cars = []; costs = []; delCars = []; delCosts = []; }
    /* a line moved out of one of their accounts into one they cannot see:
       tell their screen to drop it — by its id only, nothing else about it */
    var names = auditNames(accounts);
    auditRows.forEach(function (r) {
      if (String(r.action) !== 'MOVE' || !r.entryId) return;
      if (since && !(String(r.ts) > since)) return;
      var to = String(r.account || '').trim().toUpperCase(), from = String(r.oldValue || '').trim().toUpperCase();
      if (names[from] && !names[to] && delEntries.indexOf(String(r.entryId)) < 0) delEntries.push(String(r.entryId));
    });
  }

  if (scoped) {
    /* "added by" / "last edit by" only name people in their circle */
    var mask = function (o) {
      var c = clean(o);
      if (c.createdBy && !peers[c.createdBy]) c.createdBy = '';
      if (c.updatedBy && !peers[c.updatedBy]) c.updatedBy = '';
      return c;
    };
    entries = entries.map(mask); cars = cars.map(mask); costs = costs.map(mask);
  }

  return {
    rev: getRev(),
    since: nowISO(),
    partial: !!since,
    config: publicConfig(cfg, user),
    accounts: accounts.map(clean),
    entries: entries.map(clean),
    side: side.map(clean),
    deletedEntries: delEntries,
    deletedSide: delSide,
    cars: cars.map(clean),
    costs: costs.map(clean),
    deletedCars: delCars,
    deletedCosts: delCosts,
    audit: filterAudit(auditRows, perm, strict, auditNames(accounts), scoped ? peers : null).slice(0, 60),
    liveKeys: liveKeysFor(cfg, perm, strict, accounts),
    time: nowISO()
  };
}
/* The instant channel (Firebase) carries each change locked with a key for
   its account. Everyone is handed the keys for the accounts they may open —
   and only those — so a change in an account you cannot see is scrambled
   text even on your own screen.                                          */
function liveKeysFor(cfg, perm, strict, accounts) {
  if (!cfg.liveKey) return {};
  var out = {};
  function key(label) { return Utilities.base64Encode(Utilities.computeHmacSha256Signature('live|' + label, String(cfg.liveKey))); }
  accounts.forEach(function (a) { out[a.id] = key(a.id); });
  if (!strict || perm.cars) out.cars = key('cars');
  return out;
}
/* Everybody needs the settings that shape the app. Only an admin is sent the
   passwords — the other three get the list of names with the passwords out. */
function publicConfig(cfg, user) {
  var out = JSON.parse(JSON.stringify(cfg));
  if (!isAdminUser(cfg, user || '')) {
    out.users = (out.users || []).map(function (u) { return { name: u.name }; });
    out._stripped = true;          // the client must never save this back
    delete out.liveKey;            // each account has its own key now (liveKeys)
  }
  var perm = permsFor(cfg, user || '');
  if (isScoped(cfg, perm, user)) return scopedConfig(cfg, user, perm);
  return out;
}
/* For someone kept to their own accounts the settings are built from a list
   of what they need — nothing else is copied across, so nothing added to the
   settings later can leak out by accident. No other people, no other
   people's permissions, no names or ids of accounts they cannot open.     */
function scopedConfig(cfg, user, perm) {
  var visible = {}, names = {};
  readTab(T.ACCOUNTS).forEach(function (a) {
    if (!isTrue(a.deleted) && canSeeAccount(perm, a.id)) { visible[a.id] = 1; names[String(a.name || '').trim().toUpperCase()] = 1; }
  });
  function ids(list) { return (Object.prototype.toString.call(list) === '[object Array]' ? list : []).filter(function (id) { return visible[id]; }); }
  var own = {}; own[user] = (cfg.perms || {})[user] || {};
  var out = {
    v: cfg.v, _stripped: true, _scoped: true,
    users: [{ name: user }], admins: [], perms: own, enforce: true,
    usdRate: cfg.usdRate, eurRate: cfg.eurRate || 0,
    excludeFromAll: cfg.excludeFromAll, company: cfg.company, shortName: cfg.shortName,
    defaultTheme: cfg.defaultTheme, confirmDelete: cfg.confirmDelete, auditKeep: cfg.auditKeep,
    lockedAccounts: ids(cfg.lockedAccounts), signalUrl: cfg.signalUrl || ''
  };
  var sp = (cfg.splitAccounts || []).filter(function (n) { return names[String(n || '').trim().toUpperCase()]; });
  out.splitAccounts = sp.length === (cfg.splitAccounts || []).length ? sp : [];
  if (Object.prototype.toString.call(cfg.mirrorAccounts) === '[object Array]') out.mirrorAccounts = ids(cfg.mirrorAccounts);
  out.sections = (cfg.sections || []).map(function (sec) {
    if (!sec || !sec.id) return null;
    if (!sec.accounts || sec.accounts === 'all') return { id: sec.id, name: sec.name, sign: sec.sign, accounts: 'all' };
    var mine = ids(sec.accounts);
    return mine.length ? { id: sec.id, name: sec.name, sign: sec.sign, accounts: mine } : null;
  }).filter(Boolean);
  return out;
}
/* The change log names the account every line belongs to, so when enforcement
   is on it has to be filtered the same way the ledger is — otherwise someone
   locked out of an account still reads its history, its amounts and its
   account names in the activity feed.                                      */
function auditNames(accounts) {
  var m = {};
  accounts.forEach(function (a) { m[String(a.name || '').trim().toUpperCase()] = 1; });
  return m;
}
function filterAudit(rows, perm, strict, names, peers) {
  if (!strict) return rows;
  return rows.filter(function (r) {
    if (peers && !peers[String(r.user || '')]) return false;   /* only what their circle did */
    var acc = String(r.account || '').trim();
    if (!acc) return false;                /* signing in, errors, other account-less notes: not theirs */
    var up = acc.toUpperCase();
    if (up === 'SARIM CARS') return !!perm.cars;
    if (up === 'ADMIN') return false;
    if (!names[up]) return false;
    if (String(r.action) === 'MOVE') {
      var from = String(r.oldValue || '').trim().toUpperCase();
      if (from && !names[from]) return false;
    }
    return true;
  });
}
function clean(o) { var c = {}; for (var k in o) if (k !== '_row') c[k] = o[k]; return c; }
function isTrue(v) { return v === true || v === 'TRUE' || v === 'true' || v === 1 || v === '1'; }

function tailAudit(n) {
  var sh = tab(T.AUDIT), last = sh.getLastRow();
  if (last < 2) return [];
  var start = Math.max(2, last - n + 1);
  var vals = sh.getRange(start, 1, last - start + 1, T.AUDIT.cols.length).getValues();
  return vals.map(function (r) {
    var o = {};
    for (var i = 0; i < T.AUDIT.cols.length; i++) {
      var v = r[i];
      if (v instanceof Date) v = v.toISOString();
      o[T.AUDIT.cols[i]] = v;
    }
    return o;
  }).reverse();
}

/* -------------------------------------------------------------------- PUSH */

function doPush(req, user) {
  var ops = req.ops || [];
  if (!ops.length) return { ok: true, rev: getRev(), applied: [] };

  var lock = LockService.getScriptLock();
  try { lock.waitLock(25000); } catch (e) {
    return { ok: false, error: 'BUSY', message: 'Someone else is saving — try again in a moment.' };
  }
  try {
    ensureSetup();
    var seen = recentOps(), applied = [], audits = [], skipped = 0;

    var ctx = {
      accounts: readTab(T.ACCOUNTS),
      entries : readTab(T.ENTRIES),
      side    : readTab(T.SIDE),
      cars    : readTab(T.CARS),
      costs   : readTab(T.COSTS),
      newEntries: [], newSide: [], newAccounts: [], newCars: [], newCosts: [],
      dirtyEntries: {}, dirtySide: {}, dirtyAccounts: {}, dirtyCars: {}, dirtyCosts: {},
      user: user, audits: audits
    };

    var cfg = readConfig(), perm = permsFor(cfg, user), strict = isStrict(cfg, perm, user);
    ctx.cfg = cfg; ctx.perm = perm; ctx.strict = strict;

    for (var i = 0; i < ops.length; i++) {
      var op = ops[i];
      if (op.opId && seen[op.opId]) { skipped++; applied.push(op.opId); continue; }
      try {
        guardOp(ctx, op);
        applyOp(ctx, op); applied.push(op.opId); if (op.opId) seen[op.opId] = 1;
      }
      catch (err) { audits.push(mkAudit(user, 'ERROR', '', '', '', '', '', String(err), op.opId)); }
    }
    flushCtx(ctx);
    if (audits.length) logAudit(audits);
    rememberOps(seen);
    var rev = bumpRev();

    var st = fullState(req.since ? String(req.since) : '', user);
    st.ok = true; st.rev = rev; st.applied = applied; st.skipped = skipped;
    st.online = scopeOnline(onlineList(touchPresence(user)), user);
    st.changed = true;
    return st;
  } finally {
    lock.releaseLock();
  }
}

function recentOps() {
  var raw = PropertiesService.getScriptProperties().getProperty('ops');
  return raw ? safeParse(raw) : {};
}
function rememberOps(seen) {
  var keys = Object.keys(seen);
  if (keys.length > 400) {
    var trimmed = {};
    keys.slice(keys.length - 300).forEach(function (k) { trimmed[k] = 1; });
    seen = trimmed;
  }
  PropertiesService.getScriptProperties().setProperty('ops', JSON.stringify(seen));
}

function findBy(list, id) {
  for (var i = 0; i < list.length; i++) if (String(list[i].id) === String(id)) return list[i];
  return null;
}
function acctName(ctx, id) { var a = findBy(ctx.accounts, id); return a ? a.name : ''; }
function mkAudit(user, action, account, entryId, field, oldV, newV, note, opId) {
  return { ts: nowISO(), user: user, action: action, account: account, entryId: entryId,
           field: field, oldValue: oldV, newValue: newV, note: note, opId: opId || '' };
}
function minPos(list, accountId) {
  var m = 0;
  list.forEach(function (e) { if (String(e.accountId) === String(accountId) && !isTrue(e.deleted)) m = Math.min(m, Number(e.pos) || 0); });
  return m;
}

function applyOp(ctx, op) {
  var u = ctx.user, now = nowISO(), t = op.t;

  if (t === 'addEntry') {
    var e = op.e || {};
    var pos = minPos(ctx.entries.concat(ctx.newEntries), e.accountId) - 1;
    var row = { id: e.id, accountId: e.accountId, date: e.date || '', details: e.details || '',
      payBy: e.payBy || 'CASH', amount: Number(e.amount) || 0, tag: e.tag || '', pos: pos,
      deleted: '', createdBy: u, createdAt: now, updatedBy: u, updatedAt: now };
    ctx.newEntries.push(row);
    ctx.audits.push(mkAudit(u, 'ADD', acctName(ctx, e.accountId), e.id, '', '', row.amount, row.details, op.opId));
    return;
  }
  if (t === 'update') {
    var en = findBy(ctx.entries, op.id) || findBy(ctx.newEntries, op.id);
    if (!en) throw new Error('entry not found: ' + op.id);
    var f = op.field, old = en[f];
    en[f] = (f === 'amount') ? (Number(op.val) || 0) : op.val;
    en.updatedBy = u; en.updatedAt = now;
    if (en._row) ctx.dirtyEntries[en._row] = en;
    ctx.audits.push(mkAudit(u, f === 'tag' ? 'TAG' : 'EDIT', acctName(ctx, en.accountId), en.id, f, old, en[f], en.details, op.opId));
    return;
  }
  if (t === 'delete') {
    var d = findBy(ctx.entries, op.id) || findBy(ctx.newEntries, op.id);
    if (!d) return;
    d.deleted = 'TRUE'; d.updatedBy = u; d.updatedAt = now;
    if (d._row) ctx.dirtyEntries[d._row] = d;
    ctx.audits.push(mkAudit(u, 'DELETE', acctName(ctx, d.accountId), d.id, '', d.amount, '', d.details, op.opId));
    return;
  }
  if (t === 'restore') {
    var r = findBy(ctx.entries, op.id);
    if (!r) return;
    r.deleted = ''; r.updatedBy = u; r.updatedAt = now;
    ctx.dirtyEntries[r._row] = r;
    ctx.audits.push(mkAudit(u, 'RESTORE', acctName(ctx, r.accountId), r.id, '', '', r.amount, r.details, op.opId));
    return;
  }
  if (t === 'move') {
    var m = findBy(ctx.entries, op.id) || findBy(ctx.newEntries, op.id);
    if (!m) return;
    var from = acctName(ctx, m.accountId);
    m.accountId = op.toAccount;
    m.pos = minPos(ctx.entries.concat(ctx.newEntries), op.toAccount) - 1;
    m.updatedBy = u; m.updatedAt = now;
    if (m._row) ctx.dirtyEntries[m._row] = m;
    ctx.audits.push(mkAudit(u, 'MOVE', acctName(ctx, op.toAccount), m.id, 'account', from, acctName(ctx, op.toAccount), m.details, op.opId));
    return;
  }
  if (t === 'reorder') {
    (op.order || []).forEach(function (id, i) {
      var x = findBy(ctx.entries, id) || findBy(ctx.newEntries, id);
      if (!x) return;
      x.pos = i; x.updatedAt = now; x.updatedBy = u;
      if (x._row) ctx.dirtyEntries[x._row] = x;
    });
    ctx.audits.push(mkAudit(u, 'SORT', acctName(ctx, op.accountId), '', '', '', '', (op.order || []).length + ' entries reordered', op.opId));
    return;
  }
  if (t === 'import') {
    var rows = op.rows || [], base = minPos(ctx.entries.concat(ctx.newEntries), op.accountId);
    for (var i = 0; i < rows.length; i++) {
      var x = rows[i];
      ctx.newEntries.push({ id: x.id, accountId: op.accountId, date: x.date || '', details: x.details || '',
        payBy: x.payBy || 'CASH', amount: Number(x.amount) || 0, tag: x.tag || '',
        pos: op.where === 'bottom' ? (1000 + i) : (base - rows.length + i),
        deleted: '', createdBy: u, createdAt: now, updatedBy: u, updatedAt: now });
    }
    ctx.audits.push(mkAudit(u, 'IMPORT', acctName(ctx, op.accountId), '', '', '', rows.length, 'imported ' + rows.length + ' entries', op.opId));
    return;
  }
  if (t === 'account') {
    if (op.op === 'add') {
      var na = { id: op.a.id, name: op.a.name, currency: op.a.currency || DEFAULT_CURRENCY,
        opening: Number(op.a.opening) || 0, pos: ctx.accounts.length + ctx.newAccounts.length, deleted: '', updatedAt: now };
      ctx.newAccounts.push(na);
      ctx.audits.push(mkAudit(u, 'ACCOUNT_ADD', na.name, '', '', '', na.name, '', op.opId));
      return;
    }
    var a = findBy(ctx.accounts, op.id) || findBy(ctx.newAccounts, op.id);
    if (!a) return;
    if (op.op === 'del') {
      a.deleted = 'TRUE'; a.updatedAt = now;
      if (a._row) ctx.dirtyAccounts[a._row] = a;
      ctx.audits.push(mkAudit(u, 'ACCOUNT_DEL', a.name, '', '', a.name, '', '', op.opId));
      return;
    }
    var fld = op.field, prev = a[fld];
    a[fld] = (fld === 'opening' || fld === 'pos') ? (Number(op.val) || 0) : op.val;
    a.updatedAt = now;
    if (a._row) ctx.dirtyAccounts[a._row] = a;
    ctx.audits.push(mkAudit(u, fld === 'opening' ? 'OPENING' : 'ACCOUNT_EDIT', a.name, '', fld, prev, a[fld], '', op.opId));
    return;
  }
  if (t === 'side') {
    if (op.op === 'add') {
      ctx.newSide.push({ id: op.s.id, accountId: op.s.accountId, kind: op.s.kind,
        name: op.s.name, amount: Number(op.s.amount) || 0, deleted: '', updatedAt: now });
      ctx.audits.push(mkAudit(u, sideAct(op.s.kind) + '_ADD',
        acctName(ctx, op.s.accountId), op.s.id, String(op.s.kind || ''), '', op.s.amount, op.s.name, op.opId));
      return;
    }
    var s = findBy(ctx.side, op.id) || findBy(ctx.newSide, op.id);
    if (!s) return;
    s.deleted = 'TRUE'; s.updatedAt = now;
    if (s._row) ctx.dirtySide[s._row] = s;
    ctx.audits.push(mkAudit(u, sideAct(s.kind) + (op.op === 'settle' ? '_SETTLED' : '_REMOVED'),
      acctName(ctx, s.accountId), s.id, String(s.kind || ''), s.amount, '', s.name, op.opId));
    return;
  }
  /* ------------------------------------------------------ SARIM CARS ops --- */
  if (t === 'car') {
    if (op.op === 'add') {
      var c = op.c || {};
      var row = { id: c.id, kind: c.kind || 'unit', chassis: c.chassis || '', detail: c.detail || '',
        make: c.make || '', model: c.model || '', year: c.year || '', body: c.body || '',
        colour: c.colour || '', transmission: c.transmission || '', engineNo: c.engineNo || '',
        supplier: c.supplier || '', date: c.date || '', aed: Number(c.aed) || 0, usd: Number(c.usd) || 0,
        status: c.status || '', customer: c.customer || '', destination: c.destination || '',
        batch: c.batch || '', driveUrl: c.driveUrl || '', notes: c.notes || '',
        pos: (c.pos == null ? nextCarPos(ctx) : Number(c.pos)), deleted: '',
        createdBy: u, createdAt: now, updatedBy: u, updatedAt: now };
      ctx.newCars.push(row);
      ctx.audits.push(mkAudit(u, 'CAR_ADD', 'SARIM CARS', c.id, '', '', row.aed, row.detail || row.chassis, op.opId));
      return;
    }
    var car = findBy(ctx.cars, op.id) || findBy(ctx.newCars, op.id);
    if (!car) throw new Error('vehicle not found: ' + op.id);
    if (op.op === 'del') {
      car.deleted = 'TRUE'; car.updatedBy = u; car.updatedAt = now;
      if (car._row) ctx.dirtyCars[car._row] = car;
      ctx.audits.push(mkAudit(u, 'CAR_DEL', 'SARIM CARS', car.id, '', car.detail || car.chassis, '', car.chassis, op.opId));
      return;
    }
    var cf = op.field, cold = car[cf];
    car[cf] = (cf === 'aed' || cf === 'usd' || cf === 'pos') ? (Number(op.val) || 0) : op.val;
    car.updatedBy = u; car.updatedAt = now;
    if (car._row) ctx.dirtyCars[car._row] = car;
    ctx.audits.push(mkAudit(u, 'CAR_EDIT', 'SARIM CARS', car.id, cf, cold, car[cf], car.detail || car.chassis, op.opId));
    return;
  }
  if (t === 'carImport') {
    var rows = op.rows || [], base = nextCarPos(ctx);
    for (var ci = 0; ci < rows.length; ci++) {
      var x = rows[ci];
      ctx.newCars.push({ id: x.id, kind: x.kind || 'unit', chassis: x.chassis || '', detail: x.detail || '',
        make: x.make || '', model: x.model || '', year: x.year || '', body: x.body || '',
        colour: x.colour || '', transmission: x.transmission || '', engineNo: x.engineNo || '',
        supplier: x.supplier || '', date: x.date || '', aed: Number(x.aed) || 0, usd: Number(x.usd) || 0,
        status: x.status || '', customer: x.customer || '', destination: x.destination || '',
        batch: x.batch || '', driveUrl: x.driveUrl || '', notes: x.notes || '',
        pos: base + ci, deleted: '', createdBy: u, createdAt: now, updatedBy: u, updatedAt: now });
    }
    ctx.audits.push(mkAudit(u, 'CAR_IMPORT', 'SARIM CARS', '', '', '', rows.length, 'imported ' + rows.length + ' vehicles', op.opId));
    return;
  }
  if (t === 'cost') {
    if (op.op === 'add') {
      var k = op.k || {};
      ctx.newCosts.push({ id: k.id, carId: k.carId, date: k.date || '', description: k.description || '',
        amount: Number(k.amount) || 0, pos: Number(k.pos) || 0, deleted: '',
        createdBy: u, createdAt: now, updatedBy: u, updatedAt: now });
      ctx.audits.push(mkAudit(u, 'COST_ADD', 'SARIM CARS', k.carId, '', '', k.amount, k.description, op.opId));
      return;
    }
    var ck = findBy(ctx.costs, op.id) || findBy(ctx.newCosts, op.id);
    if (!ck) throw new Error('cost line not found: ' + op.id);
    if (op.op === 'del') {
      ck.deleted = 'TRUE'; ck.updatedBy = u; ck.updatedAt = now;
      if (ck._row) ctx.dirtyCosts[ck._row] = ck;
      ctx.audits.push(mkAudit(u, 'COST_DEL', 'SARIM CARS', ck.carId, '', ck.amount, '', ck.description, op.opId));
      return;
    }
    var kf = op.field, kold = ck[kf];
    ck[kf] = (kf === 'amount' || kf === 'pos') ? (Number(op.val) || 0) : op.val;
    ck.updatedBy = u; ck.updatedAt = now;
    if (ck._row) ctx.dirtyCosts[ck._row] = ck;
    ctx.audits.push(mkAudit(u, 'COST_EDIT', 'SARIM CARS', ck.carId, kf, kold, ck[kf], ck.description, op.opId));
    return;
  }
  if (t === 'costImport') {
    var crows = op.rows || [];
    for (var xi = 0; xi < crows.length; xi++) {
      var y = crows[xi];
      ctx.newCosts.push({ id: y.id, carId: y.carId, date: y.date || '', description: y.description || '',
        amount: Number(y.amount) || 0, pos: Number(y.pos) || xi, deleted: '',
        createdBy: u, createdAt: now, updatedBy: u, updatedAt: now });
    }
    ctx.audits.push(mkAudit(u, 'COST_IMPORT', 'SARIM CARS', '', '', '', crows.length, 'imported ' + crows.length + ' cost lines', op.opId));
    return;
  }
  if (t === 'config') {
    var cur = readConfig();
    if (!isAdminUser(cur, u)) throw new Error('only an administrator can change settings');
    var next = op.cfg || {};
    next.v = 1;
    if (!next.users || !next.users.length) throw new Error('there must be at least one user');
    if (!next.admins || !next.admins.length) throw new Error('there must be at least one administrator');
    var names = {}, pws = {}, had = {};
    for (var hi = 0; hi < (cur.users || []).length; hi++) had[cur.users[hi].name] = cur.users[hi].password;
    for (var ui = 0; ui < next.users.length; ui++) {
      var uu = next.users[ui];
      uu.name = String(uu.name || '').trim().toUpperCase();
      uu.password = String(uu.password == null ? '' : uu.password).trim();
      /* a blank password means "leave it alone", never "wipe it" */
      if (!uu.password && had[uu.name]) uu.password = had[uu.name];
      if (!uu.name) throw new Error('a person needs a name');
      if (!uu.password) throw new Error(uu.name + ' needs a password');
      if (names[uu.name]) throw new Error('two people are called ' + uu.name);
      if (pws[normPw(uu.password)]) throw new Error('two people share the password "' + uu.password + '"');
      names[uu.name] = 1; pws[normPw(uu.password)] = 1;
    }
    for (var ai = 0; ai < next.admins.length; ai++)
      if (!names[next.admins[ai]]) throw new Error(next.admins[ai] + ' is an administrator but not a user');
    writeConfig(next);
    ctx.audits.push(mkAudit(u, 'SETTINGS', 'ADMIN', '', op.what || 'settings', '', '', op.note || 'changed the settings', op.opId));
    return;
  }
  throw new Error('unknown op ' + t);
}
/* Only bites when BASIL has switched enforcement on. Without it the browser
   does the hiding and this stays out of the way.                            */
function guardOp(ctx, op) {
  if (op.t === 'config') return;                 // handled with its own check
  if (!ctx.strict) return;
  var p = ctx.perm;
  if (!p.edit) throw new Error('read-only: ' + op.t);
  if ((op.t === 'car' || op.t === 'cost' || op.t === 'carImport' || op.t === 'costImport') && !p.cars)
    throw new Error('no access to Sarim cars');
  if (op.t === 'delete' && !p.del) throw new Error('not allowed to delete');
  if (op.t === 'car' && op.op === 'del' && !p.del) throw new Error('not allowed to delete');
  /* a bank statement carries via:'bank', so the separate Bank statements
     permission lets someone import one without giving them the paste importer */
  if (op.t === 'import' && !p.importExport && !(op.via === 'bank' && p.bank))
    throw new Error('not allowed to import');
  var acct = op.accountId || (op.e && op.e.accountId) || (op.s && op.s.accountId) || '';
  if (acct && !canSeeAccount(p, acct)) throw new Error('no access to that account');
  function mustSee(id) { if (!id || !canSeeAccount(p, id)) throw new Error('no access to that account'); }
  /* new lines must name an account they can open */
  if (op.t === 'addEntry') mustSee(op.e && op.e.accountId);
  if (op.t === 'import' || op.t === 'reorder') mustSee(op.accountId);
  if (op.t === 'side' && op.op === 'add') mustSee(op.s && op.s.accountId);
  /* changing a line: the line itself has to be in one of their accounts */
  if (op.t === 'update' || op.t === 'delete' || op.t === 'restore' || op.t === 'move') {
    var en = findBy(ctx.entries, op.id) || findBy(ctx.newEntries, op.id);
    if (!en) throw new Error('entry not found: ' + op.id);
    mustSee(en.accountId);
    if (op.t === 'move') mustSee(op.toAccount);
    if (op.t === 'update' && op.field === 'accountId') throw new Error('use move to change the account');
  }
  if (op.t === 'reorder') {
    (op.order || []).forEach(function (id) {
      var x = findBy(ctx.entries, id) || findBy(ctx.newEntries, id);
      if (x && String(x.accountId) !== String(op.accountId)) throw new Error('no access to that account');
    });
  }
  if (op.t === 'side' && op.op !== 'add') {
    var sd = findBy(ctx.side, op.id) || findBy(ctx.newSide, op.id);
    if (!sd) throw new Error('line not found: ' + op.id);
    mustSee(sd.accountId);
    if (op.op === 'del' && !p.del) throw new Error('not allowed to delete');
  }
  if (op.t === 'account') {
    if (p.accounts !== 'all' && op.op === 'add') throw new Error('only an administrator can add accounts here');
    if (op.op !== 'add') mustSee(op.id);
    if (op.op === 'del' && !p.del) throw new Error('not allowed to delete');
    if (op.op === 'edit' && op.field === 'id') throw new Error('not allowed');
  }
}
/* receivable, payable, or one of BASIL's own sections ("x:<id>") */
function sideAct(kind) {
  kind = String(kind || '');
  if (kind.indexOf('x:') === 0) return 'SECTION';
  return kind === 'recv' ? 'RECEIVABLE' : 'PAYABLE';
}
function nextCarPos(ctx) {
  var m = 0;
  ctx.cars.concat(ctx.newCars).forEach(function (c) { m = Math.max(m, Number(c.pos) || 0); });
  return m + 1;
}

function flushCtx(ctx) {
  var k;
  for (k in ctx.dirtyEntries)  writeRow(T.ENTRIES,  ctx.dirtyEntries[k]);
  for (k in ctx.dirtySide)     writeRow(T.SIDE,     ctx.dirtySide[k]);
  for (k in ctx.dirtyAccounts) writeRow(T.ACCOUNTS, ctx.dirtyAccounts[k]);
  for (k in ctx.dirtyCars)     writeRow(T.CARS,     ctx.dirtyCars[k]);
  for (k in ctx.dirtyCosts)    writeRow(T.COSTS,    ctx.dirtyCosts[k]);
  appendRows(T.ENTRIES,  ctx.newEntries);
  appendRows(T.SIDE,     ctx.newSide);
  appendRows(T.ACCOUNTS, ctx.newAccounts);
  appendRows(T.CARS,     ctx.newCars);
  appendRows(T.COSTS,    ctx.newCosts);
}
function logAudit(rows) { appendRows(T.AUDIT, rows); }

/* ----------------------------------------------------------------- HISTORY */

function doHistory(req, user) {
  var cfg = readConfig(), perm = permsFor(cfg, user), strict = isStrict(cfg, perm, user);
  var names = null;
  if (strict) names = auditNames(readTab(T.ACCOUNTS).filter(function (a) {
    return !isTrue(a.deleted) && canSeeAccount(perm, a.id);
  }));
  var id = String(req.entryId || '');
  var sh = tab(T.AUDIT), last = sh.getLastRow();
  if (last < 2) return { ok: true, rows: [] };
  var vals = sh.getRange(2, 1, last - 1, T.AUDIT.cols.length).getValues(), out = [];
  for (var r = vals.length - 1; r >= 0 && out.length < 200; r--) {
    if (String(vals[r][4]) === id) out.push(auditObj(vals[r]));
  }
  return { ok: true, rows: filterAudit(out, perm, strict, names || {}, isScoped(cfg, perm, user) ? peersOf(cfg, user) : null) };
}
function doAudit(req, user) {
  var n = Math.min(Number(req.limit) || 300, 2000);
  var cfg = readConfig(), perm = permsFor(cfg, user), strict = isStrict(cfg, perm, user);
  if (!strict) return { ok: true, rows: tailAudit(n) };
  var seen = readTab(T.ACCOUNTS).filter(function (a) {
    return !isTrue(a.deleted) && canSeeAccount(perm, a.id);
  });
  return { ok: true, rows: filterAudit(tailAudit(Math.min(n * 4, 4000)), perm, strict, auditNames(seen), isScoped(cfg, perm, user) ? peersOf(cfg, user) : null).slice(0, n) };
}
function auditObj(r) {
  var o = {};
  for (var i = 0; i < T.AUDIT.cols.length; i++) {
    var v = r[i];
    if (v instanceof Date) v = v.toISOString();
    o[T.AUDIT.cols[i]] = v;
  }
  return o;
}

/* ------------------------------------------------------------------- SETUP */

function ensureSetup() {
  var acc = readTab(T.ACCOUNTS);
  tab(T.ENTRIES); tab(T.SIDE); tab(T.AUDIT); tab(T.SETTINGS); tab(T.CARS); tab(T.COSTS);
  if (acc.length) return;
  var now = nowISO();
  appendRows(T.ACCOUNTS, DEFAULT_ACCOUNTS.map(function (n, i) {
    return { id: 'a' + (i + 1) + Utilities.getUuid().slice(0, 4), name: n, currency: DEFAULT_CURRENCY,
             opening: 0, pos: i, deleted: '', updatedAt: now };
  }));
  bumpRev();
}

/** Run this once from the editor if you want to create the tabs before deploying. */
function setupNow() { ensureSetup(); SpreadsheetApp.getActive().toast('HISAAB tabs are ready.'); }

/** Handy in the editor: wipes every ledger row but keeps the accounts. */
function DANGER_clearAllEntries() {
  var sh = tab(T.ENTRIES);
  if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
  bumpRev();
}
