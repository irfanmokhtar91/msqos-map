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
  Log: ['action_id', 'action', 'site_id', 'name', 'result', 'text', 'pressed_at', 'received_at']
};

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
    var isDone = String(s[0]).trim().toLowerCase() === 'done';
    var by = String(s[1]).trim();
    if (req.action === 'done') {
      if (isDone) {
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
      } else if (String(req.seen_by || '') !== by || String(req.seen_at || '') !== iso_(s[2])) {
        // The record changed after this phone last saw it, so this undo was meant for another one.
        result = 'changed';
      } else {
        writeText_('Sites', row, 8, ['pending', '', '', stamp_(now)]);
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
  var sites = rows_('Sites').filter(function (r) {
    if (r.join('') === '') return false;
    var lat = num_(r[2]), lon = num_(r[3]);
    var ok = r[0] !== '' && r[2] !== '' && r[3] !== '' && Math.abs(lat) <= 90 && Math.abs(lon) <= 180;
    if (!ok) problems++;
    return ok;
  }).map(function (r) {
    var done = String(r[7]).trim().toLowerCase() === 'done';
    return {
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
  if (user.role === 'admin') data.problems = problems;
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
  tab_(name).getRange(row, col, 1, values.length).setNumberFormat('@').setRichTextValues([values.map(function (v) {
    return SpreadsheetApp.newRichTextValue().setText(String(v)).build();
  })]);
}

function append_(name, values) {
  var sh = tab_(name), row = sh.getLastRow() + 1;
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
  writeText_(name, row, 1, values);
}

function num_(v) { return typeof v === 'number' ? v : Number(String(v).trim().replace(',', '.')); }

/** Time as kept in the sheet, always Malaysia time: 2026-12-29 14:16:00 */
function stamp_(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd HH:mm:ss'); }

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
