/**
 * ============================================================================
 *  HISAAB — VERSION HISTORY      (a second file in the same Apps Script project)
 * ============================================================================
 *  Works like version history in Google Sheets.
 *
 *    • Every hour the Sheet checks whether anything has changed. If it has,
 *      it saves a version: a frozen copy of every account, entry, receivable,
 *      payable, vehicle and cost line exactly as they stand. If nothing has
 *      changed, nothing is saved — so the list only shows moments when
 *      something actually happened, with who changed what.
 *    • "Name current version" in the app gives the latest version a name. If
 *      there are changes not saved yet, it saves a new version first.
 *    • Versions are kept in full for 90 days. Older than that, only the last
 *      version of each month is kept — plus any version you named. The rest
 *      are moved to the Drive bin (recoverable for 30 days) and their record
 *      stays in the SNAPSHOTS tab so the chain of fingerprints is never broken.
 *    • Each version is a file in the Drive folder "HISAAB SNAPSHOTS", owned by
 *      the Google account this script runs as. Nobody else gets the folder.
 *    • Each version carries a fingerprint (SHA-256) of its contents plus the
 *      fingerprint of the version before it. Alter a file and its fingerprint
 *      stops matching; alter the fingerprint too and the next version's link
 *      breaks. The app checks both every time a version is opened.
 *
 *  SETUP — once (and again whenever this file is replaced with a new one):
 *    1. Apps Script editor: + (Add a file) ▸ Script ▸ name it Snapshots, paste
 *       this whole file in (over the old one if it is already there). Save.
 *    2. In Code.gs, inside function handle(), just above the line that returns
 *       BAD_ACTION, this ONE line must be present:
 *           if (String(action).indexOf('snap') === 0) return doSnap(req, user);
 *    3. Pick "installSnapshots" in the function menu at the top and press Run.
 *       Allow the Drive and timer permissions if Google asks. This saves the
 *       first version and starts the hourly check. Running it again is safe.
 *    4. Then: Deploy ▸ Manage deployments ▸ (pencil) ▸ Version: New version ▸
 *       Deploy.
 * ============================================================================
 */

var SNAP_TZ = 'Asia/Dubai';
var SNAP_FOLDER_NAME = 'HISAAB SNAPSHOTS';
var SNAP_GENESIS = 'GENESIS';
var SNAP_KEEP_DAYS = 90;        /* every version kept this long; after that, the last of each month */
var SNAP_VERIFY_MS = 240000;    /* stop well inside Google's 6-minute limit and hand back where to carry on */
var SNAP_T = { name: 'SNAPSHOTS',
  cols: ['id', 'takenAt', 'day', 'by', 'reason', 'rev', 'fileId', 'accounts', 'entries',
         'bytes', 'hash', 'prevHash', 'totals', 'contentHash', 'editors', 'changes', 'name', 'removed', 'acts'] };
var SNAP_QUIET = { LOGIN: 1, SNAPSHOT: 1, ERROR: 1, VERSION_NAMED: 1 };

/* ------------------------------------------------------------- DISPATCHER */

function doSnap(req, user) {
  var a = String(req.action || '');
  if (a === 'snapList')   return snapList_(user);
  if (a === 'snapGet')    return snapGet_(req, user);
  if (a === 'snapNow')    return snapNowApi_(req, user);
  if (a === 'snapVerify') return snapVerifyAll_(user, req);
  return { ok: false, error: 'BAD_ACTION', message: 'Unknown action: ' + a };
}

/* ------------------------------------------------------- RUN FROM EDITOR */

/** Run once from the editor. Starts the hourly check and saves the first version. */
function installSnapshots() {
  snapDropTriggers_();
  ScriptApp.newTrigger('snapHourly').timeBased().everyHours(1).create();
  snapFolder_();
  snapTab_();
  var res = snapTake_('SETUP', 'version history switched on');
  var row = res.row;
  try {
    SpreadsheetApp.getActive().toast(res.unchanged
      ? 'Version history is on. Nothing has changed since the last version.'
      : 'Version history is on. First version saved (' + row.entries + ' entries).');
  } catch (e) {}
  return row.id;
}
/** Stops the hourly check. Versions already saved are kept. */
function uninstallSnapshots() { snapDropTriggers_(); }
function snapDropTriggers_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    var h = t.getHandlerFunction();
    if (h === 'snapNightly' || h === 'snapHourly') ScriptApp.deleteTrigger(t);
  });
}
/** Called by the hourly timer. Saves a version only if something changed. */
function snapHourly() {
  try { snapThin_(); } catch (e) {}
  var rows = snapRows_(), last = rows.length ? rows[rows.length - 1] : null;
  if (last && String(last.rev) === String(getRev())) return;   /* nobody has saved anything since */
  snapTake_('AUTO', '');
}
/** Kept so an old nightly timer from the first version of this file still works. */
function snapNightly() { snapHourly(); }

/* ---------------------------------------------------------------- STORAGE */

function snapTab_() {
  var ss = book(), sh = ss.getSheetByName(SNAP_T.name);
  if (!sh) {
    sh = ss.insertSheet(SNAP_T.name);
    /* everything as plain text, so a timestamp is never turned into a date
       and a fingerprint is never turned into a number                      */
    sh.getRange(1, 1, sh.getMaxRows(), SNAP_T.cols.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, SNAP_T.cols.length).setValues([SNAP_T.cols]).setFontWeight('bold');
    sh.setFrozenRows(1);
    return sh;
  }
  /* an older copy of this file made fewer columns — add the missing headings */
  var head = sh.getRange(1, 1, 1, SNAP_T.cols.length).getValues()[0];
  for (var i = 0; i < SNAP_T.cols.length; i++) {
    if (String(head[i] || '') !== SNAP_T.cols[i]) {
      sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat('@');
      sh.getRange(1, i + 1).setValue(SNAP_T.cols[i]);
    }
  }
  return sh;
}
function snapRows_() {
  snapTab_();
  return readTab(SNAP_T);            /* oldest first */
}
function snapFolder_() {
  var props = PropertiesService.getScriptProperties(), id = props.getProperty('snapFolder');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var f = DriveApp.createFolder(SNAP_FOLDER_NAME);
  props.setProperty('snapFolder', f.getId());
  return f;
}
function snapFolderUrl_() {
  var id = PropertiesService.getScriptProperties().getProperty('snapFolder');
  if (!id) return '';
  try { return DriveApp.getFolderById(id).getUrl(); } catch (e) { return ''; }
}
function snapHasTrigger_() {
  try {
    return ScriptApp.getProjectTriggers().some(function (t) {
      var h = t.getHandlerFunction(); return h === 'snapHourly' || h === 'snapNightly';
    });
  } catch (e) { return false; }
}

/* ---------------------------------------------------------------- CAPTURE */

/* Every live row of every tab, with its columns always in the same order so
   the same book always produces exactly the same text — and so the same
   fingerprint.                                                            */
function snapCapture_() {
  var pick = function (def) {
    return readTab(def).filter(function (r) { return !isTrue(r.deleted); }).map(function (r) {
      var o = {};
      def.cols.forEach(function (c) { if (c !== 'deleted') o[c] = (r[c] == null ? '' : r[c]); });
      return o;
    });
  };
  return {
    accounts: pick(T.ACCOUNTS),
    entries:  pick(T.ENTRIES),
    side:     pick(T.SIDE),
    cars:     pick(T.CARS),
    costs:    pick(T.COSTS)
  };
}
function snapSha_(s) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
}
function snapHash_(prevHash, dataStr) { return snapSha_(String(prevHash) + '\n' + dataStr); }
function snapHidden_(tag) {
  return String(tag || '').split(',').map(function (t) { return t.trim(); }).indexOf('hide') > -1;
}
/* What each account's balance was — the same rule as the app: the opening
   figure plus every entry, except ones left out of the totals.            */
function snapTotals_(data) {
  var out = {};
  data.accounts.forEach(function (a) {
    out[a.id] = { name: a.name, currency: a.currency || 'AED', opening: Number(a.opening) || 0,
                  bal: Number(a.opening) || 0, n: 0 };
  });
  data.entries.forEach(function (e) {
    var t = out[e.accountId]; if (!t) return;
    t.n++;
    if (!snapHidden_(e.tag)) t.bal += Number(e.amount) || 0;
  });
  for (var k in out) out[k].bal = Math.round(out[k].bal * 100) / 100;
  return out;
}
/* Who changed things since the last version, and how many changes — read
   from the change log, the same way Sheets lists the editors of a version. */
function snapActivity_(since) {
  var rows = tailAudit(3000), who = {}, order = [], n = 0, acts = {};
  var note = function (acc, u) {
    var k = String(acc || '').trim().toUpperCase();
    var a = acts[k] || (acts[k] = [0, []]);
    a[0]++;
    if (u && a[1].indexOf(u) < 0) a[1].push(u);
  };
  for (var i = rows.length - 1; i >= 0; i--) {          /* oldest first */
    var r = rows[i];
    if (since && String(r.ts) <= since) continue;
    if (SNAP_QUIET[String(r.action || '')]) continue;
    n++;
    var u = String(r.user || '');
    if (u && !who[u]) { who[u] = 1; order.push(u); }
    note(r.account, u);
    /* a move changes the account it left as well as the one it went to */
    if (String(r.action) === 'MOVE' && String(r.oldValue || '').trim()) note(r.oldValue, u);
  }
  return { count: n, editors: order, acts: acts };
}

/* Taken under the same lock as every save, so a version can never catch a
   change half-written, and the chain of fingerprints stays in order.
   If the book is exactly as it was at the last version, nothing new is
   saved — a name, if one was given, goes on the last version instead.     */
function snapTake_(by, reason, opts) {
  opts = opts || {};
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var rows = snapRows_();
    var last = rows.length ? rows[rows.length - 1] : null;
    var data = snapCapture_();
    var dataStr = JSON.stringify(data);
    var contentHash = snapSha_(dataStr);
    var rev = getRev();

    if (last && String(last.contentHash) === contentHash) {
      var touched = false;
      if (opts.name) { last.name = String(opts.name); touched = true; }
      if (String(last.rev) !== String(rev)) { last.rev = String(rev); touched = true; }
      if (touched) writeRow(SNAP_T, last);
      if (opts.name) logAudit([mkAudit(by, 'VERSION_NAMED', '', '', '', '', last.id, String(opts.name), '')]);
      return { unchanged: true, row: last };
    }

    var prevHash = last ? String(last.hash) : SNAP_GENESIS;
    var now = new Date();
    var hash = snapHash_(prevHash, dataStr);
    var id = 's' + now.getTime().toString(36);
    var takenAt = now.toISOString();
    var day = Utilities.formatDate(now, SNAP_TZ, 'yyyy-MM-dd');
    var act = snapActivity_(last ? String(last.takenAt) : '');
    var meta = { app: 'SIAM HISAAB', kind: 'snapshot', v: 2, id: id, takenAt: takenAt, day: day,
                 tz: SNAP_TZ, by: by, reason: reason || '', rev: rev, prevHash: prevHash, hash: hash };
    var body = '{"meta":' + JSON.stringify(meta) + ',"data":' + dataStr + '}';
    var name = 'version-' + day + '-' + id + '.json';
    var gz = Utilities.gzip(Utilities.newBlob(body, 'application/json', name), name + '.gz');
    var file = snapFolder_().createFile(gz);
    try { file.setDescription('HISAAB version ' + takenAt + ' — fingerprint ' + hash); } catch (e) {}
    var row = { id: id, takenAt: takenAt, day: day, by: by, reason: reason || '', rev: String(rev),
                fileId: file.getId(), accounts: String(data.accounts.length),
                entries: String(data.entries.length), bytes: String(body.length),
                hash: hash, prevHash: prevHash, totals: JSON.stringify(snapTotals_(data)),
                contentHash: contentHash,
                editors: JSON.stringify(act.editors.length ? act.editors : (by === 'AUTO' || by === 'SETUP' ? [] : [by])),
                changes: String(act.count), name: opts.name ? String(opts.name) : '', removed: '',
                acts: JSON.stringify(act.acts) };
    appendRows(SNAP_T, [row]);
    if (opts.name) logAudit([mkAudit(by, 'VERSION_NAMED', '', '', '', '', id, String(opts.name), '')]);
    return { unchanged: false, row: row };
  } finally {
    lock.releaseLock();
  }
}

/* ---------------------------------------------------------------- THINNING */

/* Versions newer than SNAP_KEEP_DAYS are all kept. Older ones: the last
   version of each calendar month is kept, every named version is kept, and
   the rest have their file moved to the Drive bin. Their row stays, with its
   fingerprint, so the chain linking the versions together is never broken. */
function snapThin_() {
  var rows = snapRows_();
  if (rows.length < 2) return 0;
  var cutoff = Date.now() - SNAP_KEEP_DAYS * 864e5, groups = {}, newest = rows[rows.length - 1];
  rows.forEach(function (r) {
    if (String(r.removed || '')) return;
    var t = Date.parse(String(r.takenAt));
    if (!(t < cutoff)) return;
    var m = Utilities.formatDate(new Date(t), SNAP_TZ, 'yyyy-MM');
    (groups[m] = groups[m] || []).push(r);
  });
  var n = 0, stamp = nowISO();
  Object.keys(groups).forEach(function (m) {
    var g = groups[m].sort(function (a, b) { return String(a.takenAt) < String(b.takenAt) ? -1 : 1; });
    for (var i = 0; i < g.length - 1; i++) {          /* the last of the month stays */
      var r = g[i];
      if (String(r.name || '')) continue;               /* named versions stay */
      if (r === newest) continue;
      try { DriveApp.getFileById(String(r.fileId)).setTrashed(true); } catch (e) {}
      r.removed = stamp;
      writeRow(SNAP_T, r);
      n++;
    }
  });
  return n;
}

/* ------------------------------------------------------------ READ BACK */

function snapLoad_(r) {
  var blob = DriveApp.getFileById(String(r.fileId)).getBlob();
  blob.setContentType('application/x-gzip');
  var body = Utilities.ungzip(blob).getDataAsString('UTF-8');
  /* cut the file back into exactly the text that was fingerprinted */
  var cut = body.indexOf(',"data":');
  if (body.indexOf('{"meta":') !== 0 || cut < 0) throw new Error('not a snapshot file');
  var dataStr = body.slice(cut + 8, body.length - 1);
  return { meta: JSON.parse(body.slice(8, cut)), dataStr: dataStr, data: JSON.parse(dataStr) };
}
function snapCheck_(r, L, prevRow) {
  var expectPrev = prevRow ? String(prevRow.hash) : SNAP_GENESIS;
  var recomputed = snapHash_(String(L.meta.prevHash), L.dataStr);
  var fileOk = recomputed === String(r.hash) && String(L.meta.hash) === String(r.hash) &&
               String(L.meta.id) === String(r.id);
  var chainOk = String(r.prevHash) === expectPrev && String(L.meta.prevHash) === expectPrev;
  return { ok: fileOk && chainOk, fileOk: fileOk, chainOk: chainOk, hash: String(r.hash) };
}

/* ----------------------------------------------------------- COMPARE */

var SNAP_FIELDS = ['date', 'details', 'payBy', 'amount', 'accountId'];
function snapEntryChanges_(o, n, accName) {
  var ch = [];
  SNAP_FIELDS.forEach(function (f) {
    var a = o[f], b = n[f], same;
    if (f === 'amount') same = Math.abs((Number(a) || 0) - (Number(b) || 0)) < 0.005;
    else same = String(a == null ? '' : a) === String(b == null ? '' : b);
    if (same) return;
    if (f === 'accountId') ch.push({ field: 'account', from: accName[a] || a, to: accName[b] || b });
    else ch.push({ field: f, from: f === 'amount' ? (Number(a) || 0) : a, to: f === 'amount' ? (Number(b) || 0) : b });
  });
  var hA = snapHidden_(o.tag), hB = snapHidden_(n.tag);
  if (hA !== hB) ch.push({ field: 'counted', from: hA ? 'not counted' : 'counted', to: hB ? 'not counted' : 'counted' });
  return ch;
}

/* What changed IN a version — the same as Sheets' "Highlight changes":
   this version against the one kept before it.                            */
function snapCompare_(A, B, nowById) {
  var accName = {};
  A.accounts.forEach(function (a) { accName[a.id] = a.name; });
  B.accounts.forEach(function (a) { accName[a.id] = a.name; });
  var a = {}, b = {};
  A.entries.forEach(function (e) { a[e.id] = e; });
  B.entries.forEach(function (e) { b[e.id] = e; });
  var added = [], edited = [], deleted = [], accounts = [];
  B.entries.forEach(function (e) {
    var o = a[e.id];
    if (!o) { added.push({ id: e.id, accountId: e.accountId, by: e.createdBy, at: e.createdAt }); return; }
    var ch = snapEntryChanges_(o, e, accName);
    if (!ch.length) return;
    var item = { id: e.id, accountId: e.accountId, changes: ch, by: e.updatedBy, at: e.updatedAt };
    if (String(o.accountId) !== String(e.accountId)) {        /* moved: keep where it came from */
      item.fromAccountId = o.accountId;
      var before = {}; for (var bk in o) before[bk] = o[bk]; item.before = before;
    }
    edited.push(item);
  });
  A.entries.forEach(function (o) {
    if (b[o.id]) return;
    var n = nowById[o.id], copy = {};
    for (var k in o) copy[k] = o[k];
    copy.by = n ? n.updatedBy : ''; copy.at = n ? n.updatedAt : '';
    deleted.push(copy);
  });
  var bAcc = {};
  B.accounts.forEach(function (x) { bAcc[x.id] = x; });
  A.accounts.forEach(function (x) {
    var y = bAcc[x.id];
    if (!y) { accounts.push({ id: x.id, account: x.name, change: 'deleted', from: x.name, to: '' }); return; }
    if (Math.abs((Number(x.opening) || 0) - (Number(y.opening) || 0)) >= 0.005)
      accounts.push({ id: x.id, account: y.name, change: 'opening', from: Number(x.opening) || 0, to: Number(y.opening) || 0 });
    if (String(x.name) !== String(y.name))
      accounts.push({ id: x.id, account: y.name, change: 'renamed', from: x.name, to: y.name });
  });
  var aAcc = {};
  A.accounts.forEach(function (x) { aAcc[x.id] = 1; });
  B.accounts.forEach(function (y) { if (!aAcc[y.id]) accounts.push({ id: y.id, account: y.name, change: 'created', from: '', to: y.name }); });
  return { added: added, edited: edited, deleted: deleted, accounts: accounts,
           count: added.length + edited.length + deleted.length + accounts.length };
}

/* What has changed SINCE a version, in today's book. "That period" is every
   entry the version held, plus anything added since that is dated on or
   before the version's day. Moving rows up and down, colour tags and
   reminders are not money and are not reported.                           */
function snapDiff_(r, data) {
  var takenAt = String(r.takenAt), day = String(r.day);
  var nowAcc = readTab(T.ACCOUNTS), nowEnt = readTab(T.ENTRIES);
  var accName = {}, accNow = {};
  data.accounts.forEach(function (a) { accName[a.id] = a.name; });
  nowAcc.forEach(function (a) { accNow[a.id] = a; if (!isTrue(a.deleted)) accName[a.id] = a.name; });
  var then = {};
  data.entries.forEach(function (e) { then[e.id] = e; });
  var nowById = {};
  nowEnt.forEach(function (e) { nowById[e.id] = e; });

  var edited = [], deleted = [], added = [], accounts = [];
  data.entries.forEach(function (o) {
    var n = nowById[o.id];
    if (!n || isTrue(n.deleted)) {
      deleted.push({ id: o.id, accountId: o.accountId, account: accName[o.accountId] || '',
        date: o.date, details: o.details, payBy: o.payBy, amount: Number(o.amount) || 0,
        by: n ? n.updatedBy : '', at: n ? n.updatedAt : '', gone: !n });
      return;
    }
    var ch = snapEntryChanges_(o, n, accName);
    if (ch.length) edited.push({ id: o.id, accountId: n.accountId, account: accName[n.accountId] || '',
      fromAccountId: String(o.accountId) !== String(n.accountId) ? o.accountId : '',
      date: n.date, details: n.details, amount: Number(n.amount) || 0, changes: ch,
      by: n.updatedBy, at: n.updatedAt });
  });
  nowEnt.forEach(function (n) {
    if (isTrue(n.deleted) || then[n.id]) return;
    var d = String(n.date || '').slice(0, 10);
    if (!d || d > day) return;                         /* dated after the version: ordinary new work */
    var restored = String(n.createdAt || '') <= takenAt;
    added.push({ id: n.id, accountId: n.accountId, account: accName[n.accountId] || '',
      date: d, details: n.details, payBy: n.payBy, amount: Number(n.amount) || 0,
      kind: restored ? 'restored' : 'backdated',
      by: restored ? n.updatedBy : n.createdBy, at: restored ? n.updatedAt : n.createdAt });
  });
  data.accounts.forEach(function (a) {
    var n = accNow[a.id];
    if (!n || isTrue(n.deleted)) { accounts.push({ id: a.id, account: a.name, change: 'deleted', from: a.name, to: '', at: n ? n.updatedAt : '' }); return; }
    if (Math.abs((Number(a.opening) || 0) - (Number(n.opening) || 0)) >= 0.005)
      accounts.push({ id: a.id, account: n.name, change: 'opening', from: Number(a.opening) || 0, to: Number(n.opening) || 0, at: n.updatedAt });
    if (String(a.name) !== String(n.name))
      accounts.push({ id: a.id, account: n.name, change: 'renamed', from: a.name, to: n.name, at: n.updatedAt });
  });
  var rebuilt = {};
  data.accounts.forEach(function (a) {
    var n = accNow[a.id];
    rebuilt[a.id] = (n && !isTrue(n.deleted)) ? (Number(n.opening) || 0) : 0;
  });
  nowEnt.forEach(function (n) {
    if (isTrue(n.deleted) || snapHidden_(n.tag) || !(n.accountId in rebuilt)) return;
    var d = String(n.date || '').slice(0, 10);
    if (then[n.id] || (d && d <= day)) rebuilt[n.accountId] += Number(n.amount) || 0;
  });
  for (var k in rebuilt) rebuilt[k] = Math.round(rebuilt[k] * 100) / 100;
  return { edited: edited, deleted: deleted, added: added, accounts: accounts, rebuilt: rebuilt,
           nowById: nowById,
           count: edited.length + deleted.length + added.length + accounts.length };
}

/* ------------------------------------------------------------ THE API */

/* The same rules as the rest of the app. When BASIL has switched on
   "Enforce on the server", someone restricted to some accounts is only ever
   sent those accounts: their balances, their entries, their changes — and
   only the versions in which one of their accounts actually changed, with
   the editors and change counts for those accounts alone.               */
function snapPerm_(user) {
  var cfg = readConfig(), perm = permsFor(cfg, user);
  var P = { cfg: cfg, perm: perm, strict: !!cfg.enforce && !perm.admin, names: null };
  /* kept to particular accounts: the same circle as the rest of the app (Code.gs) —
     they are told about themselves and the people kept to the same accounts, nobody else */
  P.scoped = (typeof isScoped === 'function') ? isScoped(cfg, perm, user) : false;
  P.peers = P.scoped ? peersOf(cfg, user) : null;
  if (P.strict) {
    P.names = auditNames(readTab(T.ACCOUNTS).filter(function (a) {
      return !isTrue(a.deleted) && canSeeAccount(perm, a.id);
    }));
    if (perm.cars) P.names['SARIM CARS'] = 1;
  }
  return P;
}
/* a person's name, if this viewer may know it; the hourly timer is not a person */
function snapWho_(P, name) {
  name = String(name == null ? '' : name);
  if (!P.scoped || !name || name === 'AUTO' || name === 'SETUP' || P.peers[name]) return name;
  return '';
}
/* blank every "who" in a list of lines for someone kept to their own circle */
function snapMaskPeople_(P, list) {
  if (!P.scoped) return list;
  (list || []).forEach(function (x) {
    if (!x || typeof x !== 'object') return;
    ['by', 'createdBy', 'updatedBy'].forEach(function (k) { if (k in x) x[k] = snapWho_(P, x[k]); });
    if (x.before) ['createdBy', 'updatedBy'].forEach(function (k) { if (k in x.before) x.before[k] = snapWho_(P, x.before[k]); });
  });
  return list;
}
function snapPublicRow_(r, P) {
  var totals = safeParse(String(r.totals || '{}'));
  var eds = safeParse(String(r.editors || '[]'));
  if (Object.prototype.toString.call(eds) !== '[object Array]') eds = [];
  var changes = String(r.changes || '') === '' ? null : Number(r.changes);
  var actsRaw = String(r.acts || ''), acts = actsRaw ? safeParse(actsRaw) : null, touched = true;
  if (P.strict) {
    var t2 = {};
    for (var k in totals) if (canSeeAccount(P.perm, k)) t2[k] = totals[k];
    totals = t2;
    if (acts) {
      var mine = {}, n = 0, who = [];
      for (var a in acts) {
        if (!P.names[a]) continue;
        mine[a] = acts[a]; n += Number(acts[a][0]) || 0;
        (acts[a][1] || []).forEach(function (u) { if (who.indexOf(u) < 0) who.push(u); });
      }
      acts = mine; changes = n; eds = who; touched = n > 0;
    } else { changes = null; eds = []; }        /* saved before this was recorded: say nothing */
    if (P.scoped) {
      eds = eds.filter(function (u) { return P.peers[u]; });
      if (acts) for (var a2 in acts) acts[a2] = [acts[a2][0], (acts[a2][1] || []).filter(function (u) { return P.peers[u]; })];
    }
  }
  /* the size of the whole book is not theirs to know: count what they can see */
  var nAcc = Number(r.accounts) || 0, nEnt = Number(r.entries) || 0;
  if (P.strict) { nAcc = 0; nEnt = 0; for (var k3 in totals) { nAcc++; nEnt += Number(totals[k3].n) || 0; } }
  return { id: String(r.id), takenAt: String(r.takenAt), day: String(r.day), by: snapWho_(P, r.by),
           reason: P.scoped ? '' : String(r.reason || ''), name: P.scoped ? '' : String(r.name || ''), rev: Number(r.rev) || 0,
           accounts: nAcc, entries: nEnt,
           changes: changes, editors: eds, acts: acts, touched: touched,
           hash: String(r.hash), prevHash: String(r.prevHash), totals: totals };
}
function snapList_(user) {
  var P = snapPerm_(user), all = snapRows_();
  var live = all.filter(function (r) { return !String(r.removed || ''); });
  var rows = live.map(function (r) { return snapPublicRow_(r, P); });
  /* a restricted person sees the versions where their accounts changed, plus the first */
  if (P.strict) rows = rows.filter(function (v, i) { return i === 0 || v.touched; });
  rows = rows.reverse();
  var newest = all.length ? all[all.length - 1] : null;
  return { ok: true, rows: rows, admin: P.perm.admin, hourly: snapHasTrigger_(),
           upToDate: P.strict ? true : (!!newest && String(newest.rev) === String(getRev())),
           removed: all.length - live.length, keepDays: SNAP_KEEP_DAYS,
           folderUrl: P.perm.admin ? snapFolderUrl_() : '' };
}
function snapGet_(req, user) {
  var P = snapPerm_(user), rows = snapRows_(), idx = -1;
  for (var i = 0; i < rows.length; i++) if (String(rows[i].id) === String(req.id)) idx = i;
  if (idx < 0) return { ok: false, error: 'NOT_FOUND', message: 'That version does not exist.' };
  var r = rows[idx];
  if (String(r.removed || '')) return { ok: false, error: 'REMOVED', message: 'That version was tidied away under the ' + SNAP_KEEP_DAYS + '-day rule.' };
  var L;
  try { L = snapLoad_(r); }
  catch (e) {
    return { ok: true, snap: snapPublicRow_(r, P), missing: true,
             check: { ok: false, fileOk: false, chainOk: false, hash: String(r.hash) },
             message: 'The file for this version could not be read (' + String(e.message || e) + ').' };
  }
  var check = snapCheck_(r, L, idx > 0 ? rows[idx - 1] : null);
  var data = L.data, diff = snapDiff_(r, data);

  /* the version kept before this one, for "what changed in this version" */
  var inVersion = null, prevAt = '';
  for (var j = idx - 1; j >= 0; j--) {
    if (String(rows[j].removed || '')) continue;
    try { inVersion = snapCompare_(snapLoad_(rows[j]).data, data, diff.nowById); prevAt = String(rows[j].takenAt); }
    catch (e) { inVersion = null; }
    break;
  }
  delete diff.nowById;

  var accounts = data.accounts, entries = data.entries, side = data.side || [];
  if (P.strict) {
    var see = function (id) { return canSeeAccount(P.perm, id); };
    accounts = accounts.filter(function (a) { return see(a.id); });
    entries = entries.filter(function (e) { return see(e.accountId); });
    side = side.filter(function (s) { return see(s.accountId); });
    /* an account they cannot open is never named to them */
    var mask = function (nm) { return P.names[String(nm || '').trim().toUpperCase()] ? nm : 'another account'; };
    var trim = function (d) {
      ['edited', 'deleted', 'added', 'accounts'].forEach(function (k) {
        d[k] = (d[k] || []).filter(function (x) {
          return see(x.accountId || x.id) || (x.fromAccountId && see(x.fromAccountId));
        });
      });
      d.edited.forEach(function (x) {
        if (!see(x.accountId)) { x.account = 'another account'; x.accountId = ''; }
        /* moved in from, or out to, an account they cannot open: not even its id */
        if (x.fromAccountId && !see(x.fromAccountId)) x.fromAccountId = '';
        if (x.before && !see(x.before.accountId)) x.before.accountId = '';
        x.changes.forEach(function (c) { if (c.field === 'account') { c.from = mask(c.from); c.to = mask(c.to); } });
      });
      ['edited', 'deleted', 'added'].forEach(function (k) { snapMaskPeople_(P, d[k]); });
      d.count = d.edited.length + d.deleted.length + d.added.length + d.accounts.length;
    };
    trim(diff);
    if (inVersion) trim(inVersion);
    var rb = {}; for (var k2 in diff.rebuilt) if (see(k2)) rb[k2] = diff.rebuilt[k2]; diff.rebuilt = rb;
  }
  if (P.scoped) entries = snapMaskPeople_(P, entries.map(function (e) { var c = {}; for (var q in e) c[q] = e[q]; return c; }));
  var pub = snapPublicRow_(r, P);
  if (P.strict) { pub.entries = entries.length; pub.accounts = accounts.length; }
  return { ok: true, snap: pub, check: check, diff: diff,
           inVersion: inVersion, prevAt: prevAt, first: idx === 0, prevGone: idx > 0 && !prevAt,
           data: { accounts: accounts, entries: entries, side: side } };
}
function snapNowApi_(req, user) {
  if (!snapPerm_(user).perm.admin) return { ok: false, error: 'NO', message: 'Only an administrator can save or name a version.' };
  var name = String(req.name || '').trim().slice(0, 80);
  var res = snapTake_(user, name ? 'named by hand' : 'saved by hand', { name: name });
  return { ok: true, unchanged: res.unchanged, snap: snapPublicRow_(res.row, snapPerm_(user)) };
}
function snapVerifyAll_(user, req) {
  var P = snapPerm_(user);
  if (!P.perm.admin) return { ok: false, error: 'NO', message: 'Only an administrator can check every version.' };
  var rows = snapRows_(), out = [], t0 = Date.now(), start = 0, next = '';
  if (req && req.from) {
    for (var j = 0; j < rows.length; j++) if (String(rows[j].id) === String(req.from)) { start = j; break; }
  }
  for (var i = start; i < rows.length; i++) {
    var r = rows[i];
    /* always check at least one, so every call moves forward */
    if (i > start && Date.now() - t0 > SNAP_VERIFY_MS) { next = String(r.id); break; }
    if (String(r.removed || '')) {
      out.push({ id: String(r.id), takenAt: String(r.takenAt), ok: true, removed: true });
      continue;
    }
    try {
      var c = snapCheck_(r, snapLoad_(r), i > 0 ? rows[i - 1] : null);
      out.push({ id: String(r.id), takenAt: String(r.takenAt), ok: c.ok, fileOk: c.fileOk, chainOk: c.chainOk });
    } catch (e) {
      out.push({ id: String(r.id), takenAt: String(r.takenAt), ok: false, fileOk: false, chainOk: false,
                 error: String(e.message || e) });
    }
  }
  return { ok: true, rows: out, next: next, total: rows.length };
}
