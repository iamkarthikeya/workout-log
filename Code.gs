/**
 * Workout Log backend: Google Sheet as database.
 * Sheets used: "Users" (accounts) and one "u_<username>" sheet per user.
 */
var HEADERS = ['Date', 'Exercise', 'Weight (kg)', 'Reps', 'Saved at', 'Entry ID'];

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() { return out_({ ok: true, message: 'Workout Log backend is running.' }); }

function doPost(e) {
  var r;
  try { r = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'Bad request.' }); }
  if (r.action === 'coach') return out_(coach_(r));   // slow call, handled outside the main lock
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (r.action === 'register') return out_(register_(r));
    if (r.action === 'login') return out_(login_(r));
    var u = auth_(r);
    if (!u) return out_({ ok: false, auth: true, error: 'Session expired. Please log in again.' });
    if (r.action === 'save') return out_(save_(u, r));
    if (r.action === 'history') return out_(history_(u));
    if (r.action === 'saveProfile') return out_(saveProfile_(u, r));
    return out_({ ok: false, error: 'Unknown action.' });
  } catch (err) {
    return out_({ ok: false, error: 'Server error: ' + err });
  } finally {
    lock.releaseLock();
  }
}

function norm_(s) { return String(s || '').trim().toLowerCase(); }

function hash_(salt, pw) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + pw);
  return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function usersSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('Users');
  if (!sh) {
    sh = ss.insertSheet('Users');
    sh.appendRow(['Username', 'Salt', 'Password hash', 'Session token', 'Created', 'Profile']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function findUser_(u) {
  var sh = usersSheet_();
  var data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === u) {
      return { row: i + 1, salt: String(data[i][1]), hash: String(data[i][2]), token: String(data[i][3]) };
    }
  }
  return null;
}

function register_(r) {
  var u = norm_(r.username), p = String(r.password || '');
  if (!/^[a-z0-9_.-]{3,20}$/.test(u)) return { ok: false, error: 'Username must be 3-20 letters, numbers, . _ or -' };
  if (p.length < 6) return { ok: false, error: 'Password must be at least 6 characters.' };
  if (findUser_(u)) return { ok: false, error: 'That username is already taken.' };
  var salt = Utilities.getUuid(), token = Utilities.getUuid();
  usersSheet_().appendRow([u, salt, hash_(salt, p), token, new Date().toISOString(), '']);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var name = 'u_' + u;
  if (!ss.getSheetByName(name)) {
    var sh = ss.insertSheet(name);
    sh.getRange('A:F').setNumberFormat('@');
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  return { ok: true, username: u, token: token };
}

function login_(r) {
  var u = norm_(r.username), p = String(r.password || '');
  var user = findUser_(u);
  if (!user || hash_(user.salt, p) !== user.hash) return { ok: false, error: 'Wrong username or password.' };
  var token = Utilities.getUuid();
  usersSheet_().getRange(user.row, 4).setValue(token);
  return { ok: true, username: u, token: token };
}

function auth_(r) {
  var u = norm_(r.username);
  var user = findUser_(u);
  if (!user || !user.token || user.token !== String(r.token || '')) return null;
  return u;
}

function userSheet_(u) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('u_' + u);
  if (!sh) {
    sh = ss.insertSheet('u_' + u);
    sh.getRange('A:F').setNumberFormat('@');
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

function save_(u, r) {
  var sh = userSheet_(u);
  var entries = (r.entries || []).slice(0, 50);
  var last = sh.getLastRow();
  var existing = {};
  if (last > 1) {
    sh.getRange(2, 6, last - 1, 1).getValues().forEach(function (x) { existing[String(x[0])] = 1; });
  }
  var now = new Date().toISOString(), rows = [];
  entries.forEach(function (en) {
    var id = String(en.id || '').substring(0, 200);
    if (!id || existing[id]) return;
    rows.push([
      String(en.date || '').substring(0, 10),
      String(en.exercise || '').substring(0, 100),
      String(en.weights || '').substring(0, 200),
      String(en.reps || '').substring(0, 200),
      now, id
    ]);
  });
  if (rows.length) {
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, 6).setNumberFormat('@').setValues(rows);
  }
  return { ok: true, saved: rows.length };
}

function profile_(u) {
  var user = findUser_(u);
  return user ? String(usersSheet_().getRange(user.row, 6).getValue() || '') : '';
}

function saveProfile_(u, r) {
  var user = findUser_(u);
  if (!user) return { ok: false, error: 'User not found.' };
  usersSheet_().getRange(user.row, 6).setValue(String(r.profile || '').substring(0, 4000));
  return { ok: true };
}

function history_(u) {
  var sh = userSheet_(u);
  var last = sh.getLastRow();
  if (last < 2) return { ok: true, entries: [], profile: profile_(u) };
  var start = Math.max(2, last - 299);
  var vals = sh.getRange(start, 1, last - start + 1, 6).getValues();
  return {
    ok: true,
    profile: profile_(u),
    entries: vals.map(function (v) {
      return { date: String(v[0]), exercise: String(v[1]), weights: String(v[2]), reps: String(v[3]), id: String(v[5]) };
    })
  };
}


// ---------------- AI coach ----------------
// Add your key in Project Settings > Script properties > ANTHROPIC_API_KEY
var MODEL = 'claude-haiku-5-5';
var COACH_LIMIT_PER_DAY = 30;
var COACH_SYSTEM = 'You are a friendly, practical strength and conditioning coach inside a workout log app. ' +
  'Answer in under 150 words, in plain language, using the user\'s profile and recent workouts when relevant. ' +
  'Give safe, sensible advice. You are not a doctor: for pain, injury, medical conditions or pregnancy, tell the user to see a professional. ' +
  'Never recommend extreme diets, crash weight loss or banned substances.';

function coach_(r) {
  var key = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!key) return { ok: false, error: 'The coach is not set up yet (missing API key).' };
  var q = String(r.question || '').trim().substring(0, 600);
  if (!q) return { ok: false, error: 'Type a question first.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var u = auth_(r);
    if (!u) return { ok: false, auth: true, error: 'Session expired. Please log in again.' };
    var props = PropertiesService.getScriptProperties();
    var ck = 'coach:' + u + ':' + new Date().toISOString().substring(0, 10);
    var n = parseInt(props.getProperty(ck) || '0', 10);
    if (n >= COACH_LIMIT_PER_DAY) return { ok: false, error: 'Daily coach limit reached. Try again tomorrow.' };
    props.setProperty(ck, String(n + 1));
  } finally {
    lock.releaseLock();
  }
  var system = COACH_SYSTEM;
  if (r.mode === 'json') {
    system = 'You are a strength and conditioning coach. Reply with ONLY valid JSON in the format described in the question: no markdown, no extra text. ' +
      'Keep suggestions safe and respect any injuries or limits the user mentions.';
  }
  var prompt = 'User context:\n' + String(r.context || '').substring(0, 1800) + '\n\nQuestion: ' + q;
  var res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({ model: MODEL, max_tokens: 500, system: system, messages: [{ role: 'user', content: prompt }] }),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) return { ok: false, error: 'The coach is unavailable right now (' + res.getResponseCode() + ').' };
  var j = JSON.parse(res.getContentText());
  var text = (j.content || []).map(function (c) { return c.text || ''; }).join('').trim();
  return { ok: true, reply: text || 'I have no answer for that, try rephrasing.' };
}
