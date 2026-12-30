/**
 * MSQOS field map backend. Bound to the Google Sheet that holds the data.
 * The phone sends a key. Only this script decides whose key it is and what they may do.
 * Do not move or rename the columns below.
 */
var PAGE_URL = 'https://irfanmokhtar91.github.io/msqos-map/';
var TZ = 'Asia/Kuala_Lumpur';
var MAX_REMARK = 500;
var KEY_RE = /^[a-z0-9]+-[a-z0-9]{10,64}$/;
var ID_RE = /^[A-Za-z0-9-]{16,64}$/;
var TABS = {
  Sites: ['id', 'name', 'lat', 'lon', 'state', 'district', 'batch', 'status', 'done_by', 'done_at', 'updated_at'],
  Remarks: ['action_id', 'site_id', 'name', 'text', 'created_at', 'received_at'],
  Users: ['key', 'name', 'role', 'active', 'colour'],
  // One row for each retest marked on the map. It keeps the test before it, and the tracker text seen at that time.
  Retests: ['action_id', 'site_id', 'name', 'done_at', 'prev_by', 'prev_at', 'tracker_seen', 'state'],
  // A copy of what the main tracker says. The script fills it. Do not edit it by hand.
  // *_first is the Retest text that came with the result. It is the reason of the fail, not a CD decision.
  Tracker: ['site_id', 'celcom_result', 'celcom_retest', 'celcom_first', 'digi_result', 'digi_retest', 'digi_first'],
  Log: ['action_id', 'action', 'site_id', 'name', 'result', 'text', 'pressed_at', 'received_at']
};

// The main tracker. It is only ever read: the script has a read-only permission for it.
// Its id is kept in the script properties, not here.
var TRACKER_TABS = ['Perlis', 'Perak', 'Kedah'];
var TRACKER_EVERY_MS = 60000;

/* ---------- Web app ---------- */

function doGet() {
  return ContentService.createTextOutput('MSQOS map backend is running.');
}

function doPost(e) {
  var out;
  try {
    out = handle_(JSON.parse(e.postData.contents));
  } catch (err) {
    console.error(err && err.stack || err);
    out = { ok: false, error: 'server_error' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function handle_(req) {
  var user = findUser_(req && req.key);
  if (!user) return { ok: false, error: 'invalid_key' };
  if (req.action === 'load') {
    ensureSiteIds_();
    refreshTracker_();
    return { ok: true, data: snapshot_(user) };
  }
  if (['done', 'undo', 'remark'].indexOf(req.action) < 0 || !ID_RE.test(String(req.action_id || ''))) {
    return { ok: false, error: 'bad_request' };
  }
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, error: 'busy' };
  var res;
  try {
    // Read the user again: the link may have been blocked while waiting.
    user = findUser_(req.key);
    if (!user) return { ok: false, error: 'invalid_key' };
    res = act_(user, req);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  res.data = snapshot_(user);
  return res;
}

/** One action, inside the lock. Anything with `result` is final: the phone must not send it again. */
function act_(user, req) {
  var id = String(req.action_id), siteId = String(req.site_id || '').slice(0, 40), now = new Date();
  var old = findRow_('Log', 1, id);
  if (old) {
    var o = tab_('Log').getRange(old, 1, 1, TABS.Log.length).getValues()[0];
    if (String(o[3]) !== user.name) return { ok: false, error: 'bad_request' };
    return { ok: true, result: String(o[4]), repeat: true };
  }
  var pressed = pressedAt_(req, now);
  var text = '';
  var result;
  var row = findRow_('Sites', 1, siteId);
  if (!siteId || !row) {
    result = 'no_site';
  } else if (req.action === 'remark') {
    text = typeof req.text === 'string' ? req.text.replace(/\r\n?/g, '\n').trim() : '';
    if (!text || text.length > MAX_REMARK) return { ok: false, error: 'bad_request' };
    if (!findRow_('Remarks', 1, id)) {
      append_('Remarks', [id, siteId, user.name, text, stamp_(pressed), stamp_(now)]);
    }
    result = 'saved';
  } else {
    var s = tab_('Sites').getRange(row, 8, 1, 4).getValues()[0];
    var isDone = tested_(s[0]);
    var by = String(s[1]).trim();
    var before = stages_()[siteId];
    if (req.action === 'done') {
      if (before.stage === 'retest' && String(req.seen_by || '') === by && String(req.seen_at || '') === iso_(s[2])) {
        append_('Retests', [id, siteId, user.name, stamp_(pressed), by, isDone ? cellTime_(s[2]) : '', before.seen, 'active']);
        writeText_('Sites', row, 8, ['done', user.name, stamp_(pressed), stamp_(now)]);
        result = 'saved';
      } else if (isDone) {
        result = by === user.name ? 'saved' : 'already_done';
      } else {
        writeText_('Sites', row, 8, ['done', user.name, stamp_(pressed), stamp_(now)]);
        result = 'saved';
      }
    } else {
      if (!isDone) {
        result = 'saved';
      } else if (by !== user.name && user.role !== 'admin') {
        result = 'not_allowed';
      } else if (before.stage === 'retest') {
        result = 'changed';
      } else if (String(req.seen_by || '') !== by || String(req.seen_at || '') !== iso_(s[2])) {
        // The record changed after this phone last saw it, so this undo was meant for another one.
        result = 'changed';
      } else {
        // Undo of a retest brings back the test before it.
        var last = before.retests[before.retests.length - 1];
        if (last && last.by === by && last.at === iso_(s[2])) {
          // Same tracker text as then, but it does not ask for a retest: the retest came from status "retest".
          var manual = last.seen === before.seen && before.tracker !== 'retest';
          writeText_('Sites', row, 8, [manual ? 'retest' : last.prev_by ? 'done' : 'pending', last.prev_by, last.prev_at, stamp_(now)]);
          writeText_('Retests', last.row, 8, ['undone']);
        } else {
          writeText_('Sites', row, 8, ['pending', '', '', stamp_(now)]);
        }
        result = 'saved';
      }
    }
  }
  append_('Log', [id, req.action, siteId, user.name, result, text, stamp_(pressed), stamp_(now)]);
  return { ok: true, result: result };
}

/** The time the button was pressed. Corrects a phone clock that is wrong by more than 2 minutes. */
function pressedAt_(req, now) {
  var p = Date.parse(req.pressed_at), sent = Date.parse(req.sent_at);
  if (isNaN(p) || isNaN(sent) || sent < p) return now;
  var skew = now.getTime() - sent;
  if (Math.abs(skew) > 120000) p += skew;
  return new Date(Math.min(p, now.getTime()));
}

function snapshot_(user) {
  var at = Date.now();
  var problems = 0;
  var stages = stages_();
  var sites = rows_('Sites').filter(function (r) {
    if (r.join('') === '') return false;
    var lat = num_(r[2]), lon = num_(r[3]);
    var ok = r[0] !== '' && r[2] !== '' && r[3] !== '' && Math.abs(lat) <= 90 && Math.abs(lon) <= 180;
    if (!ok) problems++;
    return ok;
  }).map(function (r) {
    var done = tested_(r[7]);
    var st = stages[String(r[0])];
    return {
      stage: st.stage, result: st.result, earlier: st.retests.map(function (t) { return { by: t.prev_by, at: iso_(t.prev_at) }; }),
      id: String(r[0]), name: String(r[1]), lat: num_(r[2]), lon: num_(r[3]),
      state: String(r[4]).trim(), district: String(r[5]).trim(), batch: String(r[6]), done: done,
      done_by: done ? String(r[8]).trim() : '', done_at: done ? iso_(r[9]) : ''
    };
  });
  var remarks = rows_('Remarks').filter(function (r) { return r[1] !== '' && r[3] !== ''; }).map(function (r) {
    return { id: String(r[0]), site_id: String(r[1]), name: String(r[2]), text: String(r[3]), at: iso_(r[4]) };
  });
  var colours = {};
  rows_('Users').forEach(function (r) {
    if (/^#[0-9a-f]{6}$/i.test(String(r[4]))) colours[String(r[1]).trim()] = String(r[4]);
  });
  var data = { at: at, me: { name: user.name, admin: user.role === 'admin' }, sites: sites, remarks: remarks, colours: colours };
  if (user.role === 'admin') {
    data.problems = problems;
    data.tracker_error = PropertiesService.getScriptProperties().getProperty('TRACKER_ERROR') || '';
  }
  return data;
}

function findUser_(key) {
  key = String(key || '').trim();
  if (!KEY_RE.test(key)) return null;
  var hit = rows_('Users').filter(function (r) { return String(r[0]).trim() === key; });
  if (hit.length !== 1) return null;
  var r = hit[0], name = String(r[1]).trim();
  if (!name || String(r[3]).trim().toUpperCase() !== 'TRUE') return null;
  return { name: name, role: String(r[2]).trim().toLowerCase() === 'admin' ? 'admin' : 'user' };
}

/** A new row in Sites may have no id, or an id copied from another row. Give it the next free one. */
function ensureSiteIds_() {
  if (!badSiteIds_().length) return;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    var max = rows_('Sites').reduce(function (m, r) {
      var n = /^S(\d+)$/.exec(String(r[0]));
      return n ? Math.max(m, Number(n[1])) : m;
    }, 0);
    badSiteIds_().forEach(function (row) {
      max++;
      writeText_('Sites', row, 1, ['S' + (max < 10 ? '0' : '') + max]);
    });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

function badSiteIds_() {
  var seen = {}, bad = [];
  rows_('Sites').forEach(function (r, i) {
    if (r[1] === '' || r[2] === '' || r[3] === '') return;
    var id = '#' + r[0];
    if (r[0] === '' || seen[id]) bad.push(i + 2);
    seen[id] = true;
  });
  return bad;
}

/* ---------- Main tracker: DTA result, CD decision, retest ---------- */

/**
 * stage of each site:
 *   pending  not tested yet
 *   tested   marked done on the map, waiting for DTA
 *   failed   DTA fail, waiting for the CD decision
 *   retest   DTA fail and the Retest text has changed since the fail: CD has decided, go again
 *   closed   DTA pass, or no more action
 */
function stages_() {
  var tracker = {}, retests = {}, out = {};
  rows_('Tracker').forEach(function (r) { tracker[String(r[0])] = r.slice(1).map(String); });
  rows_('Retests').forEach(function (r, i) {
    if (String(r[7]) !== 'active') return;
    (retests[String(r[1])] = retests[String(r[1])] || []).push({
      row: i + 2, by: String(r[2]), at: iso_(r[3]), prev_by: String(r[4]), prev_at: cellTime_(r[5]), seen: String(r[6])
    });
  });
  rows_('Sites').forEach(function (r) {
    var id = String(r[0]), done = tested_(r[7]);
    var t = tracker[id] || ['', '', '', '', '', ''], list = retests[id] || [];
    var seen = [t[0], t[1], t[3], t[4]].join(' | ');
    var base = trackerStage_(t), stage = base;
    if (stage === 'open') stage = done ? 'tested' : 'pending';
    // Retested on the map, and the tracker still says the same as before that retest: DTA has not checked it yet.
    var last = list[list.length - 1];
    if (last && done && last.at === iso_(r[9]) && last.seen === seen) stage = 'tested';
    if (String(r[7]).trim().toLowerCase() === 'retest') stage = 'retest';
    var parts = [];
    if (t[0] || t[1]) parts.push('Celcom: ' + [t[0], t[1] === 'NO' ? '' : t[1]].filter(String).join('. '));
    if (t[3] || t[4]) parts.push('Digi: ' + [t[3], t[4] === 'NO' ? '' : t[4]].filter(String).join('. '));
    if (!out[id]) out[id] = { stage: stage, tracker: base, seen: seen, retests: list, result: parts.join('\n') };
  });
  return out;
}

/** Status in Sites: pending, done, or retest. "retest" is typed by hand to send a site back, whatever the main tracker says. */
function tested_(status) { return /^(done|retest)$/i.test(String(status).trim()); }

function trackerStage_(t) {
  var a = [opState_(t[0], t[1], t[2]), opState_(t[3], t[4], t[5])];
  if (a.indexOf('failed') >= 0) return 'failed';
  if (a.indexOf('retest') >= 0) return 'retest';
  return a[0] === 'closed' && a[1] === 'closed' ? 'closed' : 'open';
}

function opState_(result, retest, first) {
  if (/pass on retest|no further action/i.test(retest)) return 'closed';
  if (!result) return 'open';
  // "Not Pass ... | Retest 27-Oct-26: PASS ..." counts by its last part.
  var last = result.split(/retest/i).pop();
  if (/\bpass\b/i.test(last) && !/not pass|fail/i.test(last)) return 'closed';
  if (/^no$/i.test(retest)) return 'closed';
  return !retest || retest === first || /cd decide/i.test(retest) ? 'failed' : 'retest';
}

/** Copy the DTA result and Retest columns of our sites into the Tracker tab, at most once a minute. */
function refreshTracker_() {
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('TRACKER_ID') || Date.now() - Number(props.getProperty('TRACKER_AT') || 0) < TRACKER_EVERY_MS) return;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;
  try {
    if (Date.now() - Number(props.getProperty('TRACKER_AT') || 0) < TRACKER_EVERY_MS) return;
    props.setProperty('TRACKER_AT', String(Date.now()));
    var rows = readTracker_();
    var before = {};
    var old = rows_('Tracker').map(function (r) { before[String(r[0])] = r.map(String); return r.join('\t'); });
    // Remember the first Retest text for each result. A new result starts again.
    rows = rows.map(function (r) {
      var o = before[r[0]] || [];
      var first = function (result, retest, i) { return o[i] === result && o[i + 2] ? o[i + 2] : retest; };
      return [r[0], r[1], r[2], first(r[1], r[2], 1), r[3], r[4], first(r[3], r[4], 4)];
    });
    var fresh = rows.map(function (r) { return r.join('\t'); });
    if (old.join('\n') !== fresh.join('\n')) {
      while (rows.length < old.length) rows.push(['', '', '', '', '', '', '']);
      var sh = tab_('Tracker');
      if (rows.length + 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), rows.length);
      if (rows.length) sh.getRange(2, 1, rows.length, 7).setNumberFormat('@').setRichTextValues(rows.map(function (r) { return r.map(rich_); }));
      SpreadsheetApp.flush();
    }
    props.deleteProperty('TRACKER_ERROR');
  } catch (err) {
    // Keep the last good copy, so the map keeps working. The admin sees a note.
    console.error(err && err.stack || err);
    props.setProperty('TRACKER_ERROR', 'Main tracker could not be read on ' + Utilities.formatDate(new Date(), TZ, 'dd/MMM/yyyy h:mm a'));
  } finally {
    lock.releaseLock();
  }
}

function readTracker_() {
  var res = Sheets.Spreadsheets.Values.batchGet(PropertiesService.getScriptProperties().getProperty('TRACKER_ID'), { ranges: TRACKER_TABS.map(function (t) { return "'" + t + "'!A:AZ"; }) });
  var list = [];
  res.valueRanges.forEach(function (v, i) {
    var head = v.values[0].map(String);
    var col = ['S.P.', 'Location_Name', 'Latitude', 'Longitude', 'Remarks', 'Retest'].map(function (h) {
      var c = head.indexOf(h);
      if (c < 0) throw new Error('Column ' + h + ' not found in tracker tab ' + TRACKER_TABS[i]);
      return c;
    });
    v.values.slice(1).forEach(function (r) {
      list.push(col.map(function (c) { return String(r[c] === undefined ? '' : r[c]).trim(); }));
    });
  });
  var plain = function (s) { return String(s).toLowerCase().replace(/[^a-z0-9]/g, ''); };
  return rows_('Sites').filter(function (s) { return s[0] !== '' && s[1] !== ''; }).map(function (s) {
    var hit = list.filter(function (r) { return plain(r[1]) === plain(s[1]); });
    if (!hit.length) hit = list.filter(function (r) {
      return r[2] && Math.abs(num_(r[2]) - num_(s[2])) < 0.0003 && Math.abs(num_(r[3]) - num_(s[3])) < 0.0003;
    });
    var of = function (sp) {
      var h = hit.filter(function (r) { return r[0].toUpperCase() === sp; }).pop();
      return h ? [h[4], h[5]] : ['', ''];
    };
    return [String(s[0])].concat(of('CELCOM'), of('DIGI'));
  });
}

/* ---------- Sheet helpers ---------- */

function tab_(name) {
  var sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('Missing tab: ' + name);
  return sh;
}

function rows_(name) {
  var sh = tab_(name), last = sh.getLastRow(), n = TABS[name].length;
  var all = sh.getRange(1, 1, Math.max(last, 1), n).getValues();
  if (all[0].join('|') !== TABS[name].join('|')) throw new Error('Columns changed in tab: ' + name);
  return all.slice(1);
}

function findRow_(name, col, value) {
  var rows = rows_(name);
  for (var i = 0; i < rows.length; i++) if (String(rows[i][col - 1]) === value) return i + 2;
  return 0;
}

/** Rich text is always stored as typed, so "=1+1" can never turn into a formula. */
function writeText_(name, row, col, values) {
  tab_(name).getRange(row, col, 1, values.length).setNumberFormat('@').setRichTextValues([values.map(rich_)]);
}

function rich_(v) { return SpreadsheetApp.newRichTextValue().setText(String(v)).build(); }

function append_(name, values) {
  var sh = tab_(name), row = sh.getLastRow() + 1;
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
  writeText_(name, row, 1, values);
}

function num_(v) { return typeof v === 'number' ? v : Number(String(v).trim().replace(',', '.')); }

/** Time as kept in the sheet, always Malaysia time: 2026-12-29 14:16:00 */
function stamp_(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd HH:mm:ss'); }

function cellTime_(v) { return v instanceof Date ? stamp_(v) : String(v); }

/** Sheet time to ISO. Also reads a real date cell, in case someone typed one by hand. */
function iso_(v) {
  if (v instanceof Date) v = stamp_(v);
  var m = /^(\d{4}-\d\d-\d\d)[ T](\d\d:\d\d)(:\d\d)?/.exec(String(v).trim());
  return m ? m[1] + 'T' + m[2] + (m[3] || ':00') + '+08:00' : '';
}

/* ---------- Menu and users ---------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('MSQOS Map')
    .addItem('Add user', 'addUserMenu')
    .addItem('Show all links', 'showLinksMenu')
    .addToUi();
}

function addUserMenu() {
  var ui = SpreadsheetApp.getUi();
  var ask = ui.prompt('Add user', 'Name of the person (letters and numbers):', ui.ButtonSet.OK_CANCEL);
  if (ask.getSelectedButton() !== ui.Button.OK) return;
  try {
    var key = addUser_(ask.getResponseText(), 'user');
    ui.alert('User added', 'Send this link to the person:\n\n' + PAGE_URL + '#' + key, ui.ButtonSet.OK);
  } catch (err) {
    ui.alert(err.message);
  }
}

function showLinksMenu() {
  var lines = rows_('Users').filter(function (r) { return r[0] !== ''; }).map(function (r) {
    var on = String(r[3]).trim().toUpperCase() === 'TRUE';
    return r[1] + (on ? '' : ' (blocked)') + ':\n' + PAGE_URL + '#' + r[0];
  });
  SpreadsheetApp.getUi().alert(lines.join('\n\n') || 'No users yet.');
}

function addUser_(name, role, colour) {
  name = String(name || '').trim().replace(/\s+/g, ' ').toUpperCase();
  if (!/^[A-Z0-9][A-Z0-9 ]{0,29}$/.test(name)) throw new Error('Use 1 to 30 letters and numbers for the name.');
  if (name === 'SYSTEM') throw new Error('SYSTEM is reserved. Use another name.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var users = rows_('Users');
    if (users.some(function (r) { return String(r[1]).trim().toUpperCase() === name; })) {
      throw new Error(name + ' is already in the Users tab. Use a different name.');
    }
    var palette = ['#6a1b9a', '#00695c', '#ad1457', '#4e342e', '#283593', '#9e9d24'];
    var key = name.toLowerCase().replace(/ /g, '') + '-' + randomPart_();
    append_('Users', [key, name, role, 'TRUE', colour || palette[users.length % palette.length]]);
    SpreadsheetApp.flush();
    return key;
  } finally {
    lock.releaseLock();
  }
}

/** 16 characters taken from random UUIDs, without look-alike letters. */
function randomPart_() {
  var abc = 'abcdefghjkmnpqrstuvwxyz23456789';
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid());
  return bytes.slice(0, 16).map(function (b) { return abc[(b + 256) % 256 % abc.length]; }).join('');
}

/* ---------- First set-up. Safe to run again: it only adds what is missing. ---------- */

function setup() {
  var ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);
  Object.keys(TABS).forEach(function (name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });
  var blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0) ss.deleteSheet(blank);
  if (typeof SEED_TRACKER_ID !== 'undefined') PropertiesService.getScriptProperties().setProperty('TRACKER_ID', SEED_TRACKER_ID);
  // Seed.gs is private and is not in the repo.
  if (typeof SEED_USERS !== 'undefined') SEED_USERS.forEach(function (u) {
    if (!rows_('Users').some(function (r) { return r[1] === u[0]; })) addUser_(u[0], u[1], u[2]);
  });
  if (typeof SEED_CSV !== 'undefined') seedSites_(Utilities.parseCsv(SEED_CSV.trim()));
}

function seedSites_(csv) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var now = stamp_(new Date());
    csv.slice(1).forEach(function (c) {
      if (!findRow_('Sites', 1, c[0])) {
        append_('Sites', [c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[8], c[9] ? c[9] + ':00' : '', now]);
        var row = findRow_('Sites', 1, c[0]);
        tab_('Sites').getRange(row, 3, 1, 2).setNumberFormat('0.000000').setValues([[Number(c[2]), Number(c[3])]]);
      }
      if (c[10] && !findRow_('Remarks', 1, 'seed-' + c[0])) {
        append_('Remarks', ['seed-' + c[0], c[0], 'SYSTEM', c[10], now, now]);
      }
    });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}
