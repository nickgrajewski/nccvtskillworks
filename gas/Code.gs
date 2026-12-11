/**
 * SkillWorks server (Google Apps Script; data in the Google Sheet named by CFG.sheetId).
 *
 * The test site (/beta/) sends env: 'test'. Its data goes to a separate Sheet, "SkillWorks Test Data",
 * which this script makes the first time it's needed (its ID is kept in Script Properties as TEST_SHEET).
 *
 * Stores each student's progress and each teacher's class list in this Sheet, so teachers and
 * administrators read one place instead of hundreds of shared Drive files.
 *
 * Every request carries the person's Google access token from the SkillWorks site. Before reading or
 * writing anything, this script asks Google who the token belongs to and checks that it was issued to
 * the SkillWorks sign-in (the client ID below) for a school account.
 *
 *   Students  write only their own record, and read only their own record.
 *   Teachers  read only the students who joined one of their classes.
 *   Admins    (listed below) read every class list and a summary of every student, and can change
 *             any teacher's classes (the teacher's dashboard picks up the change).
 *
 * Deploy: Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 * ("Anyone" lets the SkillWorks page reach the script; the token check above decides who gets data.)
 */
var CFG = {
  // the Google Sheet that holds the data (works whether the script was made inside the Sheet or on its own)
  sheetId: '1ZPeByg-cBODgSlovMx4kELM4bKavc6G-uM-1RkLbxdg',
  clientId: '905436248578-cnjlntkdh9gdsd53kib5sq7q6gn5rhqs.apps.googleusercontent.com',
  studentDomains: ['students.nccvt.k12.de.us'],
  staffDomains: ['nccvt.k12.de.us'],
  staffEmails: ['skillworks@nccvotech.com'],   // single staff accounts outside the staff domains
  admins: ['nick.grajewski@nccvt.k12.de.us', 'skillworks@nccvotech.com', 'david.king@nccvt.k12.de.us']
};

var ENV = '';               // '' for the real site, 'test' for the test site (set on every request)

/* the Sheet for this request: the real one, or the test site's own (made on first use) */
function ss_() {
  if (ENV !== 'test') return CFG.sheetId ? SpreadsheetApp.openById(CFG.sheetId) : SpreadsheetApp.getActive();
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('TEST_SHEET');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    id = p.getProperty('TEST_SHEET');
    if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
    var made = SpreadsheetApp.create('SkillWorks Test Data');
    p.setProperty('TEST_SHEET', made.getId());
    return made;
  } finally { lock.releaseLock(); }
}
/* the script cache, with keys kept apart for the test site */
function cache_() {
  var c = CacheService.getScriptCache(), p = ENV ? ENV + ':' : '';
  return { get: function (k) { return c.get(p + k); }, put: function (k, v, t) { return c.put(p + k, v, t); }, remove: function (k) { return c.remove(p + k); } };
}

var CHUNK = 45000;          // characters per cell (a cell holds 50,000)
var MAX_LEN = 1500000;      // largest record accepted, in characters
var STU = 'Students', CLS = 'Classes';
var CL = 'Class List', RO = 'Rosters';   // readable tabs the script keeps up to date (edit classes in the dashboard, not here)
var CL_HEAD = ['Teacher', 'Teacher email', 'Class', 'Course', 'Period', 'Students', 'Co-teachers', 'Class changed', 'Class ID'];
var RO_HEAD = ['Teacher', 'Teacher email', 'Class', 'Course', 'Period', 'Student', 'Student email', 'Lessons practiced', 'Questions answered', 'Accuracy %', 'Lessons mastered (90+)', 'Days practiced', 'Last practiced', 'Stats as of', 'Class ID'];
var SETS = 'Skill Sets', SETS_HEAD = ['Id', 'Name', 'Updated', 'By', 'Lessons', 'Lesson ids'];   // district skill sets (Mission 1000 and others)
var COURSES = {alg1:'Algebra 1',geometry:'Geometry',alg2:'Algebra 2',stats:'Statistics',precalc:'Pre-Calculus',calc:'Honors Calculus',sat:'SAT Math',satrw:'SAT Reading and Writing',ela1:'ELA 1',ela1h:'Honors ELA 1',ela2:'ELA 2',ela2h:'Honors ELA 2',ela3:'ELA 3',ela3h:'Honors ELA 3',ela4:'ELA 4',ela4h:'Honors ELA 4',gs:'Global Studies',ce:'Civics and Economics',ush:'U.S. History'};
var STU_HEAD = ['Email', 'Name', 'Updated', 'Teachers', 'Parts', 'Summary'];  // data parts start in column G
var CLS_HEAD = ['Email', 'Name', 'Updated', 'Parts'];                          // data parts start in column E

function doGet() {
  return out_({ ok: true, app: 'skillworks', time: Date.now() });
}

function doPost(e) {
  var q = {};
  try {
    q = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    ENV = q.env === 'test' ? 'test' : '';
    var who = whoIs_(q.tok);
    switch (q.op) {
      case 'push':    return out_(push_(who, q));
      case 'me':      return out_(me_(who));
      case 'classes': return out_(classes_(who, q));
      case 'mine':    return out_(mine_(who));
      case 'sets':    return out_(sets_(who));
      case 'setsave': return out_(setSave_(who, q));
      case 'setdel':  return out_(setDel_(who, q));
      case 'teacherdel': return out_(teacherDel_(who, q));
      case 'lt':      return out_(loadTest_(who, q));
      case 'edit':    return out_(edit_(who, q));
      case 'edits':   return out_(edits_(who, q));
      case 'ltclear': return out_(loadTestClear_(who));
      case 'pull':    return out_(pull_(who, q));
      case 'admin':   return out_(admin_(who, q));
      case 'ping':    return out_({ ok: true, email: who.email, staff: who.staff, admin: who.admin });
      case 'work':    return out_(work_(who, q));
      case 'worklist': return out_(workList_(who, q));
      case 'workget': return out_(workGet_(who, q));
      case 'workrev': return out_(workRev_(who, q));
      case 'aset':    return out_(aset_(who, q));
      case 'cot':     return out_(cot_(who, q));
    }
    throw new Error('op');
  } catch (err) {
    var m = String((err && err.message) || err);
    var o = { ok: false, error: /^[a-z]{2,10}$/.test(m) ? m : 'server' };
    if (q && q.op === 'lt') o.detail = m.slice(0, 120);   // the load test shows what went wrong
    return out_(o);
  }
}

/** Run once from the editor (optional): creates the two tabs and asks for permissions. */
function setup() {
  sheet_(STU, STU_HEAD);
  sheet_(CLS, CLS_HEAD);
  view_(CL, CL_HEAD);
  view_(RO, RO_HEAD);
  rebuildViews();
  UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?access_token=x', { muteHttpExceptions: true });
}

/** Run from the editor any time: rebuilds Class List and Rosters from everything already saved (setup runs it too). */
function rebuildViews() {
  [[CL, CL_HEAD], [RO, RO_HEAD]].forEach(function (v) { var sh = view_(v[0], v[1]), n = sh.getLastRow() - 1; if (n > 0) sh.getRange(2, 1, n, v[1].length).clearContent(); });
  var ct = sheet_(CLS, CLS_HEAD), cm = meta_(ct, CLS_HEAD.length);
  var texts = readParts_(ct, cm.map(function (m) { return m.row; }), CLS_HEAD.length);
  cm.forEach(function (m, i) { try { teacherViews_(low_(m.v[0]), JSON.parse(texts[i])); } catch (e) {} });
  refreshRosterStats_(0);
}

/* ---------- who is asking ---------- */
function whoIs_(tok) {
  if (!tok || typeof tok !== 'string' || tok.length > 4096) throw new Error('token');
  var cache = cache_();
  var key = 't:' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, tok));
  var hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  var r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?access_token=' + encodeURIComponent(tok), { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error('token');
  var ti = JSON.parse(r.getContentText());
  if (ti.azp !== CFG.clientId && ti.aud !== CFG.clientId) throw new Error('token');
  var email = ti.email && String(ti.email_verified) !== 'false' ? String(ti.email) : '';
  if (!email) {
    // the SkillWorks token has Drive access, so Drive can say whose it is
    var a = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/about?fields=user(emailAddress)',
      { headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true });
    if (a.getResponseCode() !== 200) throw new Error('token');
    email = String(((JSON.parse(a.getContentText()) || {}).user || {}).emailAddress || '');
  }
  email = email.toLowerCase();
  var dom = email.split('@')[1] || '';
  var staff = CFG.staffDomains.indexOf(dom) >= 0 || CFG.staffEmails.indexOf(email) >= 0, student = CFG.studentDomains.indexOf(dom) >= 0;
  if (!staff && !student) throw new Error('domain');
  var who = { email: email, staff: staff, admin: CFG.admins.indexOf(email) >= 0 };
  var ttl = Math.min(Number(ti.expires_in) || 300, 3600) - 30;
  if (ttl > 0) cache.put(key, JSON.stringify(who), ttl);
  return who;
}

/* ---------- students ---------- */
function push_(who, q) {
  var text = String(q.rec || '');
  if (!text || text.length > MAX_LEN) throw new Error(text ? 'big' : 'bad');
  var rec = JSON.parse(text);
  if (!rec || rec.app !== 'skillworks-share' || low_(rec.email) !== who.email || !rec.payload || low_(rec.payload.email) !== who.email) throw new Error('bad');
  var teachers = [];
  (rec.classes || []).forEach(function (k) {
    var t = low_(k && k.t);
    if (t && isStaff_(t) && teachers.indexOf(t) < 0) teachers.push(t);
  });
  var now = Date.now();
  var p = {}, src = rec.payload.p || {};
  for (var k in src) if (Array.isArray(src[k])) p[k] = src[k].slice(0, 4).concat(src[k][5] ? [0, src[k][5]] : []);
  var sat = Array.isArray(rec.payload.sat) ? rec.payload.sat.filter(Array.isArray).slice(-30).map(function (x) { return [x[0], x[1], x[2], 0, x[4], 0, x[6], x[7], 0, x[9], 0, x[11], x[12], x[13], x[14]]; }) : [];
  var sum = { classes: rec.classes || [], p: p, r: Array.isArray(rec.payload.r) ? rec.payload.r.slice(0, 20) : [], dy: Array.isArray(rec.payload.dy) ? rec.payload.dy.slice(-180) : [], sat: sat };
  var sumText = JSON.stringify(sum);
  if (sumText.length > CHUNK) { sum.r = []; sum.sat = sum.sat.slice(-10); sumText = JSON.stringify(sum); }
  if (sumText.length > CHUNK) { sum.dy = sum.dy.slice(-30); sumText = JSON.stringify(sum).slice(0, CHUNK); }
  write_(STU, STU_HEAD, who.email, [who.email, String(rec.name || '').slice(0, 80), now, teachers.join(','), 0, sumText], text);
  return { ok: true, t: now };
}

function me_(who) {
  var row = find_(sheet_(STU, STU_HEAD), who.email, STU_HEAD.length);
  return { ok: true, rec: row ? JSON.parse(readParts_(sheet_(STU, STU_HEAD), [row], STU_HEAD.length)[0] || 'null') : null, ed: editsFor_(who.email) };
}

/* ---------- teachers ---------- */
function classes_(who, q) {
  if (!who.staff) throw new Error('staff');
  var text = String(q.rec || '');
  if (!text || text.length > MAX_LEN * 3) throw new Error(text ? 'big' : 'bad');
  var rec = JSON.parse(text), target = low_(rec && rec.email);
  if (!rec || rec.app !== 'skillworks-classes' || !target || !rec.data || !Array.isArray(rec.data.classes)) throw new Error('bad');
  // an admin may save any staff member's classes (editing their dashboard); everyone else only their own
  if (target !== who.email) {
    if (!who.admin) throw new Error('bad');
    if (!isStaff_(target)) throw new Error('bad');
  }
  var sh = sheet_(CLS, CLS_HEAD), row = find_(sh, target, CLS_HEAD.length);
  // someone else saved after this copy was loaded: refuse, so the newer change isn't lost
  var curT = row ? Number(sh.getRange(row, 3).getValue()) || 0 : 0;
  if (row && q.base != null) {
    if (curT > (Number(q.base) || 0)) {
      var old = null;
      try { old = JSON.parse(readParts_(sh, [row], CLS_HEAD.length)[0]); } catch (e) {}
      if (low_(old && (old.by || old.email)) !== who.email) throw new Error('stale');
    }
  }
  rec.email = target;
  rec.by = who.email;
  text = JSON.stringify(rec);
  var now = Math.max(Date.now(), curT + 1);   // always later than the copy it replaces
  write_(CLS, CLS_HEAD, target, [target, String(rec.name || '').slice(0, 80), now, 0], text);
  try { teacherViews_(target, rec); } catch (e) {}
  return { ok: true, t: now };
}

/** an admin removes a teacher they added by mistake (only while the teacher has no classes) */
function teacherDel_(who, q) {
  if (!who.admin) throw new Error('admin');
  var email = low_(q.email), sh = sheet_(CLS, CLS_HEAD), lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var row = find_(sh, email, CLS_HEAD.length);
    if (!row) return { ok: true };
    var rec = null;
    try { rec = JSON.parse(readParts_(sh, [row], CLS_HEAD.length)[0]); } catch (e) {}
    if (rec && rec.data && Array.isArray(rec.data.classes) && rec.data.classes.length) throw new Error('bad');
    sh.deleteRow(row);
    cache_().remove(rkey_(CLS, email));
  } finally { lock.releaseLock(); }
  try { replaceRows_(CL, CL_HEAD, email, [], [0, 2]); replaceRows_(RO, RO_HEAD, email, [], [0, 2, 5]); } catch (e) {}
  return { ok: true };
}

/** a teacher's own saved classes (so their dashboard can pick up an admin's changes) */
function mine_(who) {
  if (!who.staff) throw new Error('staff');
  var sh = sheet_(CLS, CLS_HEAD), row = find_(sh, who.email, CLS_HEAD.length);
  if (!row) return { ok: true, t: 0, rec: null };
  var rec = null;
  try { rec = JSON.parse(readParts_(sh, [row], CLS_HEAD.length)[0]); } catch (e) {}
  return { ok: true, t: Number(sh.getRange(row, 3).getValue()) || 0, rec: rec };
}

/** the students who joined one of this teacher's classes and changed since `since` */
function pull_(who, q) {
  if (!who.staff) throw new Error('staff');
  var since = Number(q.since) || 0, now = Date.now();
  var sh = sheet_(STU, STU_HEAD), meta = meta_(sh, STU_HEAD.length), rows = [], total = 0;
  meta.forEach(function (m) {
    if ((',' + m.v[3] + ',').indexOf(',' + who.email + ',') < 0) return;
    total++;
    if (Number(m.v[2]) >= since) rows.push(m);   // >= so a save in the same millisecond as the last check isn't missed
  });
  var texts = readParts_(sh, rows.map(function (m) { return m.row; }), STU_HEAD.length);
  var recs = [];
  rows.forEach(function (m, i) {
    try { recs.push({ email: String(m.v[0]), t: Number(m.v[2]), rec: JSON.parse(texts[i]), ed: editsFor_(String(m.v[0]).toLowerCase()) }); } catch (e) {}
  });
  maybeRosterStats_();
  return { ok: true, now: now, total: total, recs: recs };
}

/* ---------- administrators ---------- */
function admin_(who, q) {
  if (!who.admin) throw new Error('admin');
  var since = Number(q.since) || 0, now = Date.now();
  var st = sheet_(STU, STU_HEAD), sm = meta_(st, STU_HEAD.length), students = [];
  var changed = sm.filter(function (m) { return Number(m.v[2]) >= since; });
  changed.forEach(function (m) {
    try {
      var s = JSON.parse(String(m.v[5] || '{}'));
      students.push({ email: String(m.v[0]), name: String(m.v[1]), t: Number(m.v[2]), classes: s.classes || [], p: s.p || {}, r: s.r || [], dy: s.dy || [], sat: s.sat || [], ed: editsFor_(String(m.v[0]).toLowerCase()) });
    } catch (e) {}
  });
  var ct = sheet_(CLS, CLS_HEAD), cm = meta_(ct, CLS_HEAD.length).filter(function (m) { return Number(m.v[2]) >= since; });
  var texts = readParts_(ct, cm.map(function (m) { return m.row; }), CLS_HEAD.length), teachers = [];
  cm.forEach(function (m, i) {
    try { var j = JSON.parse(texts[i]); teachers.push({ email: String(m.v[0]), name: String(m.v[1]), t: Number(m.v[2]), by: String(j.by || j.email || ''), data: j.data }); } catch (e) {}
  });
  maybeRosterStats_();
  return { ok: true, now: now, students: students, teachers: teachers, nStudents: sm.length, nTeachers: meta_(ct, CLS_HEAD.length).length };
}

/* ---------- Sheet storage: one row per person, long JSON split across cells ---------- */
function sheet_(name, head) {
  var ss = ss_(), sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/** metadata columns for every row (no data parts, so it stays fast) */
function meta_(sh, w) {
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  var head = Math.min(w, sh.getLastColumn());
  var rows = sh.getRange(2, 1, n, head).getValues().map(function (v, i) { return { row: i + 2, v: v }; })
    .filter(function (m) { return m.v[0]; });
  // the same person twice (two first saves at once): keep the newer row
  var best = {}, dup = false;
  rows.forEach(function (m) { var k = String(m.v[0]).toLowerCase(), o = best[k]; if (o) dup = true; if (!o || Number(m.v[2]) >= Number(o.v[2])) best[k] = m; });
  return dup ? rows.filter(function (m) { return best[String(m.v[0]).toLowerCase()] === m; }) : rows;
}

function find_(sh, email, w) {
  var cache = cache_(), key = rkey_(sh.getName(), email), hit = Number(String(cache.get(key) || '').split('|')[0]);
  if (hit && (STABLE_ROWS[sh.getName()] || (hit <= sh.getLastRow() && String(sh.getRange(hit, 1).getValue()).toLowerCase() === email))) return hit;
  var n = sh.getLastRow() - 1;
  if (n < 1) return 0;
  var col = sh.getRange(2, 1, n, 1).getValues();
  for (var i = col.length - 1; i >= 0; i--) {
    if (String(col[i][0]).toLowerCase() === email) { cache.put(key, String(i + 2), 21600); return i + 2; }
  }
  return 0;
}

/* remembered row numbers; deleting a whole tab starts a new generation so old numbers are never used */
function rkey_(name, email) { return 'r:' + name + ':' + (cache_().get('g:' + name) || '') + ':' + email; }

/* remembered row numbers are checked against the email in column A before use (someone may delete or sort rows
   by hand); only the Load Test tab, which nothing else touches, skips the check */
var STABLE_ROWS = {};
STABLE_ROWS['Load Test'] = 1;

/* one save is normally a single write to the Sheet: the row number and its number of parts are remembered,
   and a new person is one atomic append (no lock, so saves never wait on each other) */
function write_(name, head, email, metaRow, text) {
  var sh = sheet_(name, head), cache = cache_(), key = rkey_(name, email), mkey = 'mc:' + name + ':' + (cache.get('g:' + name) || '');
  var parts = [];
  for (var i = 0; i < text.length; i += CHUNK) parts.push(text.slice(i, i + CHUNK));
  var partsCol = head.indexOf('Parts');
  metaRow[partsCol] = parts.length;
  // a leading apostrophe keeps Sheets from reading text as a formula or number (it isn't stored)
  var cells = metaRow.map(function (v, k) { return k > 0 && typeof v === 'string' && v ? "'" + v : v; })
    .concat(parts.map(function (t) { return "'" + t; }));
  var row = 0, old = 0, hit = String(cache.get(key) || '').split('|');
  if (hit[1] != null && hit[1] !== '' && Number(hit[0]) && (STABLE_ROWS[name] || String(sh.getRange(Number(hit[0]), 1).getValue()).toLowerCase() === email)) { row = Number(hit[0]); old = Number(hit[1]) || 0; }
  if (!row) { row = find_(sh, email, head.length); if (row) old = Number(sh.getRange(row, partsCol + 1).getValue()) || 0; }
  var mc = Number(cache.get(mkey)) || 0;
  if (mc < cells.length + 2) { mc = sh.getMaxColumns(); if (mc < cells.length + 2) { sh.insertColumnsAfter(mc, cells.length + 2 - mc); mc = cells.length + 2; } cache.put(mkey, String(mc), 21600); }
  if (!row) {
    // two first saves at the very same moment could make two rows; readers keep the newer one
    sh.appendRow(cells);
    return;
  }
  for (var j = parts.length; j < old; j++) cells.push('');
  sh.getRange(row, 1, 1, cells.length).setValues([cells]);
  cache.put(key, row + '|' + parts.length, 21600);
}

/** the joined data parts of the given rows, in the same order */
function readParts_(sh, rows, w) {
  if (!rows.length) return [];
  var partsCol = w === STU_HEAD.length ? 5 : 4;   // 1-based column of "Parts"
  var maxCol = sh.getLastColumn();
  if (maxCol <= w) return rows.map(function () { return ''; });
  var lo = Math.min.apply(null, rows), hi = Math.max.apply(null, rows), span = hi - lo + 1, out = [];
  if (span <= rows.length * 3) {
    // the rows sit close together: one read for the whole block
    var block = sh.getRange(lo, 1, span, maxCol).getValues();
    rows.forEach(function (r) { var v = block[r - lo]; out.push(v.slice(w, w + (Number(v[partsCol - 1]) || 0)).join('')); });
  } else {
    rows.forEach(function (r) {
      var n = Number(sh.getRange(r, partsCol).getValue()) || 0;
      out.push(n ? sh.getRange(r, w + 1, 1, n).getValues()[0].join('') : '');
    });
  }
  return out;
}

/* ---------- district skill sets: lessons picked from any course, which any teacher can use as a class's course ---------- */
function sets_(who) {
  if (!who.staff) throw new Error('staff');
  return { ok: true, sets: meta_(sheet_(SETS, SETS_HEAD), SETS_HEAD.length).map(function (m) {
    return { id: String(m.v[0]), n: String(m.v[1]), t: Number(m.v[2]) || 0, by: String(m.v[3]), i: String(m.v[5] || '').split(',').filter(String) };
  }) };
}

function setSave_(who, q) {
  if (!who.admin) throw new Error('admin');
  var s = q.set || {}, n = String(s.n || '').replace(/[<>&"'`]/g, '').replace(/\s+/g, ' ').trim().slice(0, 60);
  var ids = (Array.isArray(s.i) ? s.i : []).map(String).filter(function (x, k, a) { return /^[a-z0-9]+:[A-Za-z0-9._-]+$/.test(x) && a.indexOf(x) === k; });
  if (!n || !ids.length || ids.length > 400) throw new Error('bad');
  var id = /^d[a-z0-9]{4,24}$/.test(String(s.id || '')) ? String(s.id) : 'd' + Utilities.getUuid().replace(/-/g, '').slice(0, 12).toLowerCase();
  var sh = sheet_(SETS, SETS_HEAD), now = Date.now(), lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var row = find_(sh, id, SETS_HEAD.length);
    if (!row) { if (s.id) throw new Error('gone'); row = sh.getLastRow() + 1; }
    sh.getRange(row, 1, 1, 6).setValues([[id, "'" + n, now, who.email, ids.length, "'" + ids.join(',')]]);
  } finally { lock.releaseLock(); }
  return { ok: true, id: id, t: now };
}

function setDel_(who, q) {
  if (!who.admin) throw new Error('admin');
  var sh = sheet_(SETS, SETS_HEAD), lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var row = find_(sh, String(q.id || ''), SETS_HEAD.length);
    if (row) { sh.deleteRow(row); cache_().remove(rkey_(SETS, String(q.id))); }
  } finally { lock.releaseLock(); }
  return { ok: true };
}

/* ---------- readable tabs: Class List (one row per class) and Rosters (one row per student in a class) ---------- */
function view_(name, head) {
  var ss = ss_(), sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name, name === CL ? 0 : 1);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.protect().setDescription('SkillWorks rebuilds this tab. Change classes in the Class Dashboard.').setWarningOnly(true);
  }
  return sh;
}

/** lesson stats from a progress map p {lesson: [score, answered, correct, lastTime, ...]} and practice days dy */
function stats_(p, dy) {
  var n = 0, q = 0, c = 0, m = 0, last = 0;
  for (var k in (p || {})) {
    var v = p[k];
    if (!Array.isArray(v) || !(Number(v[1]) > 0)) continue;
    n++; q += Number(v[1]) || 0; c += Number(v[2]) || 0;
    if (Number(v[0]) >= 90) m++;
    last = Math.max(last, Number(v[3]) || 0);
  }
  return [n, q, q ? Math.round(100 * c / q) : '', m, Array.isArray(dy) ? dy.length : 0, last ? new Date(last) : ''];
}

/** a teacher saved classes: replace that teacher's rows in both tabs */
function teacherViews_(email, rec) {
  var d = rec.data, tname = String(rec.name || email).slice(0, 80), cl = [], ro = [];
  var oldRo = rows_(view_(RO, RO_HEAD), RO_HEAD.length), keep = {};
  oldRo.forEach(function (r) { if (low_(r[1]) === email) keep[r[14] + '|' + low_(r[6])] = r; });
  d.classes.forEach(function (c) {
    var studs = Array.isArray(c.students) ? c.students : [], course = COURSES[c.course] || (c.mx && c.mx.n ? 'Skill set: ' + c.mx.n : String(c.course || ''));
    cl.push([tname, email, String(c.name || ''), course, String(c.period || ''), studs.length,
      (c.co || []).map(function (x) { return typeof x === 'string' ? x : (x && x.email) || ''; }).join(', '),
      c.mt ? new Date(Number(c.mt)) : '', String(c.id || '')]);
    studs.forEach(function (st) {
      var se = low_(st.email), r = (d.reports || {})[se], old = keep[c.id + '|' + se];
      var at = r && Number(r.at) || 0, s = r ? stats_(r.p, r.dy) : ['', '', '', '', '', ''];
      // keep newer numbers a student already sent straight to the server
      if (old && old[13] instanceof Date && old[13].getTime() > at) { s = old.slice(7, 13); at = old[13].getTime(); }
      ro.push([tname, email, String(c.name || ''), course, String(c.period || ''), String(st.name || ''), se].concat(s, [at ? new Date(at) : '', String(c.id || '')]));
    });
  });
  replaceRows_(CL, CL_HEAD, email, cl, [0, 2]);
  replaceRows_(RO, RO_HEAD, email, ro, [0, 2, 5]);
}

/** every few minutes, during a teacher's or admin's request (never a student's): bring the Rosters numbers up to date
    for students who saved since the last refresh. Student saves stay quick and never wait on each other. */
var RS_EVERY = 5 * 60 * 1000;
function maybeRosterStats_() {
  try {
    var c = cache_(), last = Number(c.get('rs:last')) || 0;
    if (Date.now() - last < RS_EVERY) return;
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(0)) return;
    try { c.put('rs:last', String(Date.now()), 21600); refreshRosterStats_(last); } finally { lock.releaseLock(); }
  } catch (e) {}
}
function refreshRosterStats_(since) {
  var ro = view_(RO, RO_HEAD), n = ro.getLastRow() - 1;
  if (n < 1) return 0;
  var st = sheet_(STU, STU_HEAD), meta = meta_(st, 3).filter(function (m) { return Number(m.v[2]) > since; });
  if (!meta.length) return 0;
  var sums = meta.length > 40 ? (function () { var col = st.getRange(2, 6, st.getLastRow() - 1, 1).getValues(); return meta.map(function (m) { return col[m.row - 2][0]; }); })()
    : meta.map(function (m) { return st.getRange(m.row, 6).getValue(); });
  var by = {};
  meta.forEach(function (m, i) { try { var sm = JSON.parse(String(sums[i] || '{}')); by[low_(m.v[0])] = stats_(sm.p, sm.dy).concat([new Date(Number(m.v[2]))]); } catch (e) {} });
  var block = ro.getRange(2, 7, n, 8).getValues(), dirty = 0;
  for (var i = 0; i < block.length; i++) {
    var s = by[low_(block[i][0])];
    if (!s) continue;
    var old = block[i][7];
    if (old instanceof Date && old.getTime() >= s[6].getTime()) continue;
    for (var k = 0; k < 7; k++) block[i][k + 1] = s[k];
    dirty++;
  }
  if (dirty) ro.getRange(2, 8, n, 7).setValues(block.map(function (r) { return r.slice(1); }));
  return dirty;
}

/* ---------- score edits (admins): fill in, change, or delete a lesson score, an assignment grade, or an SAT practice test ----------
   Every edit is a new row (nothing is overwritten), so the tab is also the history. Each page applies a student's edits
   in time order on top of their own record; an edit stops applying to a lesson once the student practices it again
   (their device took the edit first, so practice continues from the edited score). */
var ED = 'Score Edits', ED_HEAD = ['Id', 'Student', 'Kind', 'Item', 'Action', 'Value', 'Note', 'By', 'When', 'Before'];
var ED_KINDS = { l: 'Lesson score', a: 'Assignment grade', s: 'SAT practice test' };
function allEdits_() {
  var c = cache_(), hit = c.get('ed:all');
  if (hit) return JSON.parse(hit);
  var sh = sheet_(ED, ED_HEAD), n = sh.getLastRow() - 1, out = [];
  if (n > 0) sh.getRange(2, 1, n, ED_HEAD.length).getValues().forEach(function (r) {
    if (!r[0]) return;
    var k = { 'Lesson score': 'l', 'Assignment grade': 'a', 'SAT practice test': 's' }[String(r[2])] || String(r[2]);
    var v = null; try { v = r[5] === '' ? null : JSON.parse(String(r[5])); } catch (e) { v = null; }
    out.push({ id: String(r[0]), st: low_(r[1]), k: k, key: String(r[3]), op: String(r[4]) === 'Delete' ? 'del' : String(r[4]) === 'Back to automatic' ? 'clr' : 'set', v: v, note: String(r[6] || ''), by: String(r[7] || ''), at: Number(r[8]) || 0, old: String(r[9] || '') });
  });
  out.sort(function (a, b) { return a.at - b.at; });
  var t = JSON.stringify(out);
  if (t.length < 90000) c.put('ed:all', t, 21600);
  return out;
}
function editsFor_(email) { return allEdits_().filter(function (e) { return e.st === email; }); }
function edit_(who, q) {
  if (!who.admin) throw new Error('admin');
  var e = q.e || {}, st = low_(e.st), k = String(e.k || ''), key = String(e.key || '').slice(0, 80), op = e.op === 'del' ? 'del' : e.op === 'clr' ? 'clr' : 'set', v = null;
  if (!/^[^@\s]+@[^@\s]+$/.test(st) || !ED_KINDS[k] || !key) throw new Error('bad');
  if (k === 'l' && !/^[a-z0-9]+:[A-Za-z0-9._-]+$/.test(key)) throw new Error('bad');
  if (op === 'set') {
    if (k === 's') {
      v = {};
      ['rw', 'math'].forEach(function (x) { var n = Number(e.v && e.v[x]); if (e.v && e.v[x] != null && e.v[x] !== '') { if (!(n >= 120 && n <= 800)) throw new Error('bad'); v[x] = Math.round(n / 10) * 10; } });
      if (v.rw == null && v.math == null) throw new Error('bad');
    } else {
      v = Number(e.v);
      if (!(v >= 0 && v <= 100)) throw new Error('bad');
      v = Math.round(v);
    }
  }
  var now = Date.now(), id = 'e' + now.toString(36) + Utilities.getUuid().replace(/-/g, '').slice(0, 6);
  if (op === 'clr' && k !== 'a') throw new Error('bad');
  sheet_(ED, ED_HEAD).appendRow([id, st, ED_KINDS[k], "'" + key, op === 'del' ? 'Delete' : op === 'clr' ? 'Back to automatic' : 'Set', v == null ? '' : "'" + JSON.stringify(v), "'" + String(e.note || '').replace(/[<>]/g, '').slice(0, 200), who.email, now, "'" + String(e.old || '').slice(0, 60)]);
  cache_().remove('ed:all');
  // mark the student as changed so teachers' and admins' next check picks the edit up
  var sh = sheet_(STU, STU_HEAD), row = find_(sh, st, STU_HEAD.length);
  if (row) sh.getRange(row, 3).setValue(now);
  return { ok: true, id: id, at: now, e: { id: id, st: st, k: k, key: key, op: op, v: v, note: String(e.note || '').slice(0, 200), by: who.email, at: now, old: String(e.old || '') } };
}
/** a student's own edits; admins can ask for everyone's (the history) */
function edits_(who, q) {
  if (q && q.all) { if (!who.admin) throw new Error('admin'); return { ok: true, ed: allEdits_() }; }
  return { ok: true, ed: editsFor_(who.email), inv: invitesFor_(who.email), gone: goneFor_(who.email, q && q.mine), has: !!find_(sheet_(STU, STU_HEAD), who.email, STU_HEAD.length), wc: workCmtFor_(who.email), ad: adFor_(q && q.mine) };
}
/* assignments deleted in any class of this student's teachers, so the student's lists drop them even when the roster isn't matched */
function adFor_(mine) {
  try {
    if (!Array.isArray(mine) || !mine.length) return [];
    var sh = sheet_(CLS, CLS_HEAD), out = {}, done = {};
    mine.slice(0, 20).forEach(function (k) {
      var t = low_(k && k.t);
      if (!t || done[t]) return;
      done[t] = 1;
      var row = find_(sh, t, CLS_HEAD.length), r = null;
      if (!row) return;
      try { r = JSON.parse(readParts_(sh, [row], CLS_HEAD.length)[0]); } catch (e) { return; }
      (r && r.data && Array.isArray(r.data.classes) ? r.data.classes : []).forEach(function (c) { if (c && c.adel && typeof c.adel === 'object') Object.keys(c.adel).forEach(function (id) { out[id] = 1; }); });
    });
    return Object.keys(out).slice(-300);
  } catch (e) { return []; }
}

/** of the classes this student's device lists ({t, c, j: when they joined}), the ones a teacher removed them from
    after they joined, or deleted (the teacher saved since the student joined and the class is gone) */
function goneFor_(email, mine) {
  try {
    if (!Array.isArray(mine) || !mine.length) return [];
    var sh = sheet_(CLS, CLS_HEAD), out = [], recs = {};
    mine.slice(0, 20).forEach(function (k) {
      var t = low_(k && k.t), cid = String((k && k.c) || ''), j = Number(k && k.j) || 0;
      if (!t || !cid) return;
      if (!(t in recs)) {
        var row = find_(sh, t, CLS_HEAD.length), r = null;
        if (row) { try { r = JSON.parse(readParts_(sh, [row], CLS_HEAD.length)[0]); r._t = Number(sh.getRange(row, 3).getValue()) || 0; } catch (e) { r = null; } }
        recs[t] = r;
      }
      var r = recs[t];
      if (!r || !r.data || !Array.isArray(r.data.classes)) return;
      var c = r.data.classes.filter(function (x) { return String(x.id) === cid; })[0];
      if (!c) { if (r._t > j + 60000) out.push({ t: t, c: cid, why: 'deleted' }); return; }
      if ((c.students || []).some(function (x) { return low_(x.email) === email; })) return;
      var when = c.removed && Number(c.removed[email]);
      if (when && when > j) out.push({ t: t, c: cid, why: 'removed' });
    });
    return out;
  } catch (e) { return []; }
}

/** classes whose teacher put this student on the class list (so the student can join without a link or code) */
function invitesFor_(email) {
  try {
    var ro = view_(RO, RO_HEAD), n = ro.getLastRow() - 1;
    if (n < 1) return [];
    var te = ro.getRange(2, 2, n, 1).getValues(), se = ro.getRange(2, 7, n, 1).getValues(), ci = ro.getRange(2, 15, n, 1).getValues(), want = {};
    for (var i = 0; i < n; i++) if (low_(se[i][0]) === email) { var t = low_(te[i][0]); (want[t] = want[t] || {})[String(ci[i][0])] = 1; }
    var out = [], sh = sheet_(CLS, CLS_HEAD);
    Object.keys(want).forEach(function (t) {
      var row = find_(sh, t, CLS_HEAD.length);
      if (!row) return;
      var rec = null;
      try { rec = JSON.parse(readParts_(sh, [row], CLS_HEAD.length)[0]); } catch (e) {}
      if (!rec || !rec.data || !Array.isArray(rec.data.classes)) return;
      var tn = String((rec.data.settings && rec.data.settings.teacher) || rec.name || t).slice(0, 80);
      rec.data.classes.forEach(function (c) {
        if (!want[t][String(c.id)] || !(c.students || []).some(function (x) { return low_(x.email) === email; })) return;
        var o = { t: t, n: tn, c: String(c.id), cn: String(c.name || 'Class') + (c.period ? ', Period ' + c.period : ''), co: String(c.course || ''), e: Number(c.ed) || 0 };
        if (c.mx && c.mx.i) o.mx = c.mx;
        if (c.sw === 'r') { o.sw = 'r'; if (Array.isArray(c.swt) && c.swt.length) o.swt = c.swt.slice(0, 60).map(String); }
        var aw = (c.assignments || []).filter(function (a) { return a && a.sw === 'r' && (!a.to || !a.to.length || a.to.map(low_).indexOf(email) >= 0); })
          .slice(0, 40).map(function (a) { return { s: (a.s || []).slice(0, 60), co: String(a.course || c.course || ''), st: String(a.st || ''), d: String(a.d || '') }; });
        if (aw.length) o.aw = aw;
        // retakes the teacher asked this student for (SAT tests)
        var rt = (c.assignments || []).filter(function (a) { return a && a.rt && typeof a.rt === 'object' && Number(a.rt[email]) > 0; })
          .slice(0, 40).map(function (a) { return { i: String(a.id).slice(0, 24), t: Number(a.rt[email]) }; });
        if (rt.length) o.rt = rt;
        // assignments the teacher deleted, so a student who added one by code or link sees it go away too
        var ad = c.adel && typeof c.adel === 'object' ? Object.keys(c.adel).slice(-100) : [];
        if (ad.length) o.ad = ad;
        out.push(o);
      });
    });
    return out;
  } catch (e) { return []; }
}

/* ---------- question-set assignments: every student gets the same questions ----------
   The set lives with the assignment in the teacher's classes; a student starting it asks for it here. Allowed for
   students on that class's list, students whose saved progress lists the teacher, and the teacher's staff. */
function aset_(who, q) {
  var t = low_(q.t), cid = String(q.c || ''), aid = String(q.i || '');
  if (!t || !cid || !aid || !isStaff_(t)) throw new Error('bad');
  var sh = sheet_(CLS, CLS_HEAD), row = find_(sh, t, CLS_HEAD.length);
  if (!row) throw new Error('gone');
  var rec = null;
  try { rec = JSON.parse(readParts_(sh, [row], CLS_HEAD.length)[0]); } catch (e) {}
  var c = rec && rec.data && Array.isArray(rec.data.classes) ? rec.data.classes.filter(function (x) { return String(x.id) === cid; })[0] : null;
  var a = c ? (c.assignments || []).filter(function (x) { return x && String(x.id) === aid; })[0] : null;
  if (!a || a.ty !== 'q' || !Array.isArray(a.qs)) throw new Error('gone');
  var ok = who.email === t || who.admin || (c.students || []).some(function (x) { return low_(x.email) === who.email; });
  if (!ok) {
    var sr = find_(sheet_(STU, STU_HEAD), who.email, STU_HEAD.length);
    if (sr) ok = (',' + String(sheet_(STU, STU_HEAD).getRange(sr, 4).getValue() || '') + ',').indexOf(',' + t + ',') >= 0;
  }
  if (!ok) throw new Error('bad');
  return { ok: true, qs: a.qs.slice(0, 60), fb: a.fb === 'end' ? 'end' : 'each', ms: a.ms ? 1 : 0, v: Number(a.qv) || 0 };
}

/* ---------- shown work: students' typed steps and drawings, one row each ----------
   A student saves each piece of work as they submit a math question. Drawings arrive as pen strokes (a short text
   code, not a picture), so a row's cells hold everything and no Drive permission is needed. Teachers see the work of
   students in their classes, mark it reviewed, and leave a comment the student sees. */
var WK = 'Student Work', WK_HEAD = ['Id', 'Student', 'When', 'Lesson', 'Teachers', 'Correct', 'Typed', 'Drawing', 'Reviewed', 'Comment', 'Comment by', 'Comment when', 'Details'];
var WK_TYPED = 2000, WK_DRAW = 45000, WK_META = 3000;
/* ---------- co-teachers: classes another teacher (or an admin, for them) listed this staff member on ----------
   The Class List tab says which teachers to look at; each class is checked against the teacher's own saved copy.
   With q.cls (and q.t, the teacher), also the latest saved work of that class's students, so the view is current. */
function coOf_(c) { return (c.co || []).map(function (x) { return low_(typeof x === 'string' ? x : (x && x.email) || ''); }); }
function cot_(who, q) {
  if (!who.staff) throw new Error('staff');
  var me = who.email, want = q && q.cls ? String(q.cls) : '', wantT = low_(q && q.t), teachers = [];
  rows_(view_(CL, CL_HEAD), CL_HEAD.length).forEach(function (r) {
    var t = low_(r[1]);
    if (!t || t === me || teachers.indexOf(t) >= 0) return;
    if (want && t !== wantT) return;
    if (String(r[6] || '').toLowerCase().split(/[\s,;]+/).indexOf(me) >= 0) teachers.push(t);
  });
  var sh = sheet_(CLS, CLS_HEAD), out = [], recs = [];
  teachers.forEach(function (t) {
    var row = find_(sh, t, CLS_HEAD.length);
    if (!row) return;
    var rec = null;
    try { rec = JSON.parse(readParts_(sh, [row], CLS_HEAD.length)[0]); } catch (e) {}
    var d = rec && rec.data;
    if (!d || !Array.isArray(d.classes)) return;
    var at = Number(sh.getRange(row, 3).getValue()) || 0, reports = d.reports || {};
    d.classes.forEach(function (c) {
      if (!c || coOf_(c).indexOf(me) < 0) return;
      if (want && String(c.id) !== want) return;
      var studs = Array.isArray(c.students) ? c.students : [], rep = {};
      studs.forEach(function (s) { var e = low_(s && s.email), r = reports[e]; if (r) rep[e] = r; });
      out.push({ t: t, n: String(rec.name || (d.settings && d.settings.teacher) || t).slice(0, 80), at: at, co: coOf_(c), c: c, reports: rep, sets: d.sets || [], rsets: d.rsets || {}, cer: d.cer || {}, alias: d.alias || {} });
      if (want) {
        var st = sheet_(STU, STU_HEAD), byEmail = {};
        meta_(st, STU_HEAD.length).forEach(function (m) { byEmail[low_(m.v[0])] = m; });
        var ms = studs.map(function (s) { return byEmail[low_(s && s.email)]; }).filter(function (m) { return m; });
        var texts = readParts_(st, ms.map(function (m) { return m.row; }), STU_HEAD.length);
        ms.forEach(function (m, i) { try { recs.push({ email: low_(m.v[0]), t: Number(m.v[2]), rec: JSON.parse(texts[i]), ed: editsFor_(low_(m.v[0])) }); } catch (e) {} });
      }
    });
  });
  return { ok: true, list: out, recs: recs };
}
function txt_(v, n) { return String(v == null ? '' : v).slice(0, n); }
function work_(who, q) {
  var e = q.e || {}, id = txt_(e.id, 40);
  if (!/^w[a-z0-9]{6,39}$/.test(id) || !/^[a-z0-9]+:[A-Za-z0-9._-]+$/.test(txt_(e.sid, 80))) throw new Error('bad');
  var typed = txt_(e.t, WK_TYPED), draw = String(e.d || '');
  if (draw.length > WK_DRAW) throw new Error('big');
  if (draw && !/^[0-9a-z,;.|:-]+$/i.test(draw)) throw new Error('bad');
  if (!typed.trim() && !draw) throw new Error('bad');
  var cache = cache_();
  if (cache.get('wk:' + id)) return { ok: true, id: id, dup: true };
  // the student's teachers: from their saved progress, plus the staff on the classes they list now
  var teachers = [], row = find_(sheet_(STU, STU_HEAD), who.email, STU_HEAD.length);
  if (row) String(sheet_(STU, STU_HEAD).getRange(row, 4).getValue() || '').split(',').forEach(function (t) { t = low_(t); if (t && teachers.indexOf(t) < 0) teachers.push(t); });
  (Array.isArray(q.t) ? q.t : []).slice(0, 20).forEach(function (t) { t = low_(t); if (t && isStaff_(t) && teachers.indexOf(t) < 0) teachers.push(t); });
  var meta = JSON.stringify({ q: txt_(e.q, 900), a: txt_(e.a, 300), c: txt_(e.c, 300), r: e.r ? 1 : 0, w: Number(e.w) || 0, h: Number(e.h) || 0, ai: txt_(e.ai, 24) }).slice(0, WK_META);
  var cells = [id, who.email, Number(e.at) || Date.now(), txt_(e.sid, 80), teachers.join(','), e.ok ? 'Yes' : 'No', typed, draw, '', '', '', '', meta]
    .map(function (v, k) { return k > 0 && typeof v === 'string' && v ? "'" + v : v; });
  sheet_(WK, WK_HEAD).appendRow(cells);
  cache.put('wk:' + id, '1', 21600);
  return { ok: true, id: id };
}
/* every row, without the drawings (they can be long) */
function workRows_() {
  var sh = sheet_(WK, WK_HEAD), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  var a = sh.getRange(2, 1, n, 7).getValues(), b = sh.getRange(2, 9, n, 5).getValues(), out = [];
  for (var i = 0; i < n; i++) if (a[i][0]) out.push({ row: i + 2, id: String(a[i][0]), st: low_(a[i][1]), at: Number(a[i][2]) || 0, sid: String(a[i][3]), te: String(a[i][4] || ''), ok: a[i][5] === 'Yes', t: String(a[i][6] || ''), rv: Number(b[i][0]) || 0, cm: String(b[i][1] || ''), cb: String(b[i][2] || ''), ca: Number(b[i][3]) || 0, m: String(b[i][4] || '') });
  return out;
}
function canSeeWork_(who, r) { return who.admin || (',' + r.te + ',').indexOf(',' + who.email + ',') >= 0; }
function workOut_(r) { var m = {}; try { m = JSON.parse(r.m); } catch (e) {} return { id: r.id, st: r.st, at: r.at, sid: r.sid, ok: r.ok, t: r.t, rv: r.rv, cm: r.cm, cb: r.cb, ca: r.ca, q: m.q || '', a: m.a || '', c: m.c || '', r: m.r || 0, w: m.w || 0, h: m.h || 0, ai: m.ai || '' }; }
/** a teacher's students' work, newest first; filters: students, lessons, since */
function workList_(who, q) {
  if (!who.staff) throw new Error('staff');
  var sts = Array.isArray(q.st) ? q.st.map(low_) : null, sids = Array.isArray(q.sid) ? q.sid.map(String) : null, since = Number(q.since) || 0;
  var rows = workRows_().filter(function (r) { return canSeeWork_(who, r) && r.at >= since && (!sts || sts.indexOf(r.st) >= 0) && (!sids || sids.indexOf(r.sid) >= 0); });
  rows.sort(function (x, y) { return y.at - x.at; });
  var more = rows.length > 400;
  return { ok: true, more: more, w: rows.slice(0, 400).map(workOut_) };
}
/** the drawings for some work: a teacher's students', or a student's own */
function workGet_(who, q) {
  var ids = (Array.isArray(q.ids) ? q.ids : []).slice(0, 60).map(String);
  if (!ids.length) return { ok: true, d: {} };
  var sh = sheet_(WK, WK_HEAD), n = sh.getLastRow() - 1, out = {};
  if (n < 1) return { ok: true, d: out };
  var col = sh.getRange(2, 1, n, 5).getValues();
  for (var i = 0; i < n; i++) {
    var id = String(col[i][0]);
    if (ids.indexOf(id) < 0) continue;
    var r = { st: low_(col[i][1]), te: String(col[i][4] || '') };
    if (r.st !== who.email && !(who.staff && canSeeWork_(who, r))) continue;
    out[id] = String(sh.getRange(i + 2, 8).getValue() || '');
  }
  return { ok: true, d: out };
}
/** mark work reviewed (or not) and set or clear the comment the student sees */
function workRev_(who, q) {
  if (!who.staff) throw new Error('staff');
  var id = txt_(q.id, 40), r = workRows_().filter(function (x) { return x.id === id; })[0];
  if (!r || !canSeeWork_(who, r)) throw new Error('bad');
  var sh = sheet_(WK, WK_HEAD), now = Date.now();
  if (q.rv != null) sh.getRange(r.row, 9).setValue(q.rv ? now : '');
  if (q.cm != null) {
    var cm = txt_(q.cm, 600).replace(/[<>]/g, '');
    sh.getRange(r.row, 10, 1, 3).setValues([[cm ? "'" + cm : '', cm ? "'" + who.email : '', cm ? now : '']]);
  }
  cache_().remove('wc:' + r.st);
  var o = workOut_(workRows_().filter(function (x) { return x.id === id; })[0]);
  return { ok: true, w: o };
}
/** a student's work that has a teacher comment, newest first (cached; a new comment clears it) */
function workCmtFor_(email) {
  try {
    var c = cache_(), k = 'wc:' + email, hit = c.get(k);
    if (hit) return JSON.parse(hit);
    var sh = ss_().getSheetByName(WK);
    if (!sh) { c.put(k, '[]', 21600); return []; }
    var out = workRows_().filter(function (r) { return r.st === email && r.cm; }).sort(function (x, y) { return y.ca - x.ca; }).slice(0, 30)
      .map(function (r) { var o = workOut_(r); return { id: o.id, at: o.at, sid: o.sid, ok: o.ok, t: o.t, cm: o.cm, cb: o.cb, ca: o.ca, q: o.q, a: o.a }; });
    var t = JSON.stringify(out);
    if (t.length < 90000) c.put(k, t, 21600);
    return out;
  } catch (e) { return []; }
}

/* ---------- load test (admins): writes realistic student-sized records to a separate "Load Test" tab ---------- */
var LT = 'Load Test', LT_HEAD = ['Slot', 'Name', 'Updated', 'Parts'];
function loadTest_(who, q) {
  if (!who.admin) throw new Error('admin');
  var t0 = Date.now(), slot = Math.max(1, Math.min(5000, Math.floor(Number(q.slot) || 1))), kb = Math.max(1, Math.min(200, Number(q.kb) || 20));
  var text = JSON.stringify({ app: 'skillworks-loadtest', slot: slot, t: t0, pad: new Array(Math.round(kb * 1024)).join('x') });
  write_(LT, LT_HEAD, 'slot-' + slot, ['slot-' + slot, 'Simulated student ' + slot, t0, 0], text);
  return { ok: true, ms: Date.now() - t0 };
}
function loadTestClear_(who) {
  if (!who.admin) throw new Error('admin');
  var ss = ss_(), sh = ss.getSheetByName(LT);
  if (sh) ss.deleteSheet(sh);
  cache_().put('g:' + LT, String(Date.now()), 21600);
  return { ok: true };
}

/** a student saved: refresh the numbers on that student's roster rows (skipped if busy; the teacher's next save catches up) */
function rosterStats_(email, s, now) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    var sh = view_(RO, RO_HEAD), n = sh.getLastRow() - 1;
    if (n < 1) return;
    var col = sh.getRange(2, 7, n, 1).getValues();
    for (var i = 0; i < col.length; i++) {
      if (low_(col[i][0]) === email) sh.getRange(i + 2, 8, 1, 7).setValues([s.concat([new Date(now)])]);
    }
  } finally { lock.releaseLock(); }
}

function rows_(sh, w) {
  var n = sh.getLastRow() - 1;
  return n < 1 ? [] : sh.getRange(2, 1, n, w).getValues().filter(function (r) { return r[0] !== '' || r[1] !== ''; });
}

/** swap one teacher's rows (matched on column B) for new ones, keep everyone else's, sorted for reading */
function replaceRows_(name, head, email, rows, sortCols) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = view_(name, head), w = head.length, old = rows_(sh, w), n0 = sh.getLastRow() - 1;
    var all = old.filter(function (r) { return low_(r[1]) !== email; }).concat(rows);
    all.sort(function (a, b) {
      for (var i = 0; i < sortCols.length; i++) {
        var x = String(a[sortCols[i]]).toLowerCase(), y = String(b[sortCols[i]]).toLowerCase();
        if (x !== y) return x < y ? -1 : 1;
      }
      return 0;
    });
    var out = all.map(function (r) { return r.map(function (v) { return typeof v === 'string' && v ? "'" + v : v; }); });
    if (out.length) sh.getRange(2, 1, out.length, w).setValues(out);
    if (n0 > out.length) sh.getRange(out.length + 2, 1, n0 - out.length, w).clearContent();
  } finally { lock.releaseLock(); }
}

/* ---------- helpers ---------- */
function low_(s) { return String(s || '').toLowerCase().trim(); }
function isStaff_(email) { return CFG.staffDomains.indexOf(email.split('@')[1] || '') >= 0 || CFG.staffEmails.indexOf(email) >= 0; }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
