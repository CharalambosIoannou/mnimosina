/**
 * Μνημόσυνα — web API for the app (step 4)
 *
 * Add this as a second file (Api.gs) next to Code.gs, then
 * Deploy → New deployment → Web app, Execute as: Me, Who has access: Anyone.
 *
 * Security: every request must carry either a Google sign-in token (first sign-in)
 * or a session token this API issued. The email must be in the Recipients tab with
 * AppAccess = Y. Settings → AppClientId must hold the Google OAuth Client ID.
 */

var SESSION_DAYS = 120;
var RULE_SETS = ['Strict', 'Hard', 'None'];
var EDITABLE_SETTINGS = {
  BlockingRuleSet: function (v) { return RULE_SETS.indexOf(v) >= 0 ? v : null; },
  ReminderDaysBefore: function (v) { v = Math.round(+v); return v >= 0 && v <= 14 ? v : null; },
  ReminderHour: function (v) { v = Math.round(+v); return v >= 0 && v <= 23 ? v : null; },
  ServiceTime: function (v) { return /^([01]?\d|2[0-3]):[0-5]\d$/.test(v) ? v : null; },
  EmailPsychosavvata: function (v) { return v === 'Y' || v === 'N' ? v : null; }
};

function doGet() { return json_({ ok: true, app: 'mnimosina' }); }

function doPost(e) {
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var ss = SpreadsheetApp.getActive();
    var auth = authenticate_(ss, req);
    var data = route_(ss, req, auth.email);
    return json_({ ok: true, session: auth.session, email: auth.email, data: data });
  } catch (err) {
    var msg = String(err && err.message || err);
    return json_({ ok: false, error: msg, auth: /^AUTH:/.test(msg) });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ======================= Sign-in ======================= */

function authenticate_(ss, req) {
  var props = PropertiesService.getScriptProperties();
  var email = null, session = null;
  if (req.session) {
    var raw = props.getProperty('sess_' + hash_(req.session));
    if (raw) {
      var s = JSON.parse(raw);
      if (s.exp > Date.now()) { email = s.email; session = req.session; }
      else props.deleteProperty('sess_' + hash_(req.session));
    }
  }
  if (!email && req.idToken) {
    email = verifyGoogleToken_(ss, req.idToken);
    session = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('sess_' + hash_(session), JSON.stringify({ email: email, exp: Date.now() + SESSION_DAYS * 864e5 }));
  }
  if (!email) throw new Error('AUTH: Συνδεθείτε ξανά.');
  if (!allowed_(ss, email)) throw new Error('AUTH: Ο λογαριασμός ' + email + ' δεν έχει πρόσβαση. Ζητήστε να προστεθεί στους παραλήπτες.');
  return { email: email, session: session };
}

function verifyGoogleToken_(ss, idToken) {
  var clientId = String(readSettings_(ss).AppClientId || '').trim();
  if (!clientId) throw new Error('AUTH: Λείπει το AppClientId στις Settings.');
  var res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken), { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('AUTH: Η σύνδεση Google απέτυχε.');
  var t = JSON.parse(res.getContentText());
  if (t.aud !== clientId) throw new Error('AUTH: Λάθος Client ID.');
  if (String(t.email_verified) !== 'true' || !t.email) throw new Error('AUTH: Το email δεν είναι επιβεβαιωμένο.');
  return String(t.email).toLowerCase();
}

function allowed_(ss, email) {
  if (email === String(Session.getEffectiveUser().getEmail()).toLowerCase()) return true;
  return readTable_(ss, TAB.RECIPIENTS).some(function (r) {
    var access = r.AppAccess == null || String(r.AppAccess).trim() === '' || isYes_(r.AppAccess);
    return access && String(r.Email || '').trim().toLowerCase() === email;
  });
}

function hash_(s) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s));
}

/* ======================= Actions ======================= */

function route_(ss, req, email) {
  switch (req.action) {
    case 'load': return loadAll_(ss, email);
    case 'preview': return previewPerson_(ss, req);
    case 'savePerson': return withWrite_(ss, email, function () { savePerson_(ss, req.person || {}); });
    case 'setOverride': return withWrite_(ss, email, function () { setOverride_(ss, req.eventId, req.date); });
    case 'saveChurch': return withWrite_(ss, email, function () { saveChurch_(ss, req.church || {}); });
    case 'saveSettings': return withWrite_(ss, email, function () { saveSettings_(ss, req.settings || {}); });
    case 'saveRecipient': return withWrite_(ss, email, function () { saveRecipient_(ss, req.recipient || {}, email); });
    case 'deleteRecipient': return withWrite_(ss, email, function () { deleteRecipient_(ss, req.id, email); });
    case 'signOut':
      if (req.session) PropertiesService.getScriptProperties().deleteProperty('sess_' + hash_(req.session));
      return {};
    default: throw new Error('Άγνωστη ενέργεια.');
  }
}

/** Runs one change under the lock, then recalculates Events and returns fresh data. */
function withWrite_(ss, email, fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Το φύλλο είναι απασχολημένο, δοκιμάστε ξανά.');
  try { fn(); SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
  try { recalculate(); } catch (e) { /* Events refreshes again tonight */ }
  return loadAll_(ss, email);
}

function iso_(n) { if (n == null) return null; var p = ymd(n); return p.y + '-' + pad_(p.m) + '-' + pad_(p.d); }
function fromIso_(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
  if (!m) return null;
  return dn(+m[1], +m[2], +m[3]);
}
function yn_(v) { return v == null || String(v).trim() === '' || isYes_(v); }

function eventJson_(e) {
  return {
    id: e.id, personId: e.personId, name: e.name, stage: e.stage, kind: kindLabel_(e),
    date: iso_(e.service), calc: iso_(e.calc), reminder: iso_(e.reminder),
    moved: e.stage === 'PSY' ? '' : movedLine_(e), options: e.stage === 'PSY' ? '' : optionsLine_(e),
    override: !!e.override, church: e.church || '', explanation: e.explanation || '',
    hardDate: iso_(e.hardDate), laterDate: iso_(e.laterDate), psy: e.stage === 'PSY',
    exact: e.stage === 'D3' || e.stage === 'D9' || e.stage === 'PSY'
  };
}

function loadAll_(ss, email) {
  var data = loadData_(ss), tz = data.tz, S = data.settings;
  var today = toDayNum(new Date(), tz);
  var events = generateEvents(data, today).rows;

  // Days that cannot host a μνημόσυνο (without church feasts), for the calendar.
  var rules = buildRules(data), level = ruleSet_(S), blocked = {};
  var y = ymd(today).y;
  for (var n = dn(y - 1, 1, 1), end = dn(y + 2, 12, 31); n <= end; n++) {
    var b = blockInfo(n, rules, null, level);
    if (b) blocked[iso_(n)] = RULE_SHORT[b.id] || b.rule;
  }

  var log = [];
  var lg = ss.getSheetByName(TAB.EMAIL_LOG);
  if (lg && lg.getLastRow() > 1) {
    var start = Math.max(2, lg.getLastRow() - 40);
    lg.getRange(start, 1, lg.getLastRow() - start + 1, 5).getValues().forEach(function (r) {
      log.push({ sentAt: r[0] instanceof Date ? r[0].toISOString() : String(r[0]), eventId: String(r[1]),
        date: iso_(toDayNum(r[2], tz)), count: String(r[3]).split(',').length, subject: String(r[4]) });
    });
    log.reverse();
  }

  return {
    me: email || '',
    today: iso_(today),
    events: events.map(eventJson_),
    blocked: blocked,
    people: data.people.filter(function (p) { return String(p.PersonID || '').trim(); }).map(function (p) {
      return { id: String(p.PersonID).trim(), name: String(p.Name || '').trim(), death: iso_(toDayNum(p.DateOfDeath, tz)),
        churchId: String(p.ChurchID || '').trim(), active: yn_(p.Active), notes: String(p.Notes || '') };
    }),
    churches: data.churches.filter(function (c) { return String(c.ChurchID || '').trim(); }).map(function (c) {
      var f = parseDM(c['FeastDate (DD/MM)'], tz);
      return { id: String(c.ChurchID).trim(), name: String(c.Name || '').trim(), town: String(c.Town || '').trim(),
        feast: f ? pad_(f.d) + '/' + pad_(f.m) : '', feastName: String(c.FeastName || '').trim(), status: String(c.Status || '').trim() };
    }),
    recipients: data.recipients.map(function (r) {
      return { id: String(r.RecipientID || '').trim(), name: String(r.Name || '').trim(), email: String(r.Email || '').trim(),
        emails: yn_(r.Active) && yn_(r.EmailReminders), app: yn_(r.AppAccess) };
    }),
    settings: {
      BlockingRuleSet: level,
      ReminderDaysBefore: +S.ReminderDaysBefore || 0,
      ReminderHour: S.ReminderHour === '' || S.ReminderHour == null ? 8 : +S.ReminderHour,
      ServiceTime: String(S.ServiceTime || '11:00'),
      EmailPsychosavvata: S.EmailPsychosavvata == null || isYes_(S.EmailPsychosavvata) ? 'Y' : 'N'
    },
    log: log,
    sheetUrl: ss.getUrl()
  };
}

/** Dates a new or edited person would get, without saving. */
function previewPerson_(ss, req) {
  var data = loadData_(ss), tz = data.tz;
  var today = toDayNum(new Date(), tz);
  var death = fromIso_(req.death);
  if (death == null) throw new Error('Μη έγκυρη ημερομηνία.');
  if (death > today) throw new Error('Η ημερομηνία θανάτου είναι στο μέλλον.');
  var pid = req.personId || 'PREVIEW';
  data.people = data.people.filter(function (p) { return String(p.PersonID).trim() !== pid; });
  data.people.push({ PersonID: pid, Name: req.name || '—', DateOfDeath: iso_(death), ChurchID: req.churchId || '', Active: 'Y' });
  data.settings.HistoryDays = Math.max(+data.settings.HistoryDays || 365, today - death + 1);
  data.settings.YearsAhead = Math.max(+data.settings.YearsAhead || 2, 2);
  var rows = generateEvents(data, today).rows.filter(function (e) { return e.personId === pid; });
  var seenYN = false;
  rows = rows.filter(function (e) {
    if (e.stage !== 'YN') return true;
    if (e.service < today || seenYN) return false;
    seenYN = true; return true;
  });
  return { events: rows.map(eventJson_) };
}

/* ----- writes ----- */

function sheetRows_(ss, name) {
  var sh = ss.getSheetByName(name);
  var v = sh.getDataRange().getValues();
  var head = v[0].map(function (x) { return String(x).trim(); });
  return { sh: sh, head: head, rows: v.slice(1), col: function (k) { var i = head.indexOf(k); if (i < 0) throw new Error('Missing column ' + k + ' in ' + name); return i + 1; } };
}

function findRow_(t, id) {
  for (var i = 0; i < t.rows.length; i++) if (String(t.rows[i][0]).trim() === id) return i + 2;
  return -1;
}

function nextId_(t, prefix, width) {
  var max = 0;
  t.rows.forEach(function (r) { var m = new RegExp('^' + prefix + '(\\d+)$').exec(String(r[0]).trim()); if (m) max = Math.max(max, +m[1]); });
  var s = String(max + 1);
  while (s.length < width) s = '0' + s;
  return prefix + s;
}

function writeRecord_(t, id, record) {
  var row = id ? findRow_(t, id) : -1;
  if (row < 0) {
    // First row after the last non-empty one.
    var last = 1;
    t.rows.forEach(function (r, i) { if (r.some(function (c) { return c !== '' && c != null; })) last = i + 2; });
    row = last + 1;
  }
  Object.keys(record).forEach(function (k) {
    var cell = t.sh.getRange(row, t.col(k)), v = record[k];
    if (v && v.text != null) cell.setNumberFormat('@').setValue(v.text);
    else if (v && v.day != null) cell.setValue(v.day + SHEETS_EPOCH_OFFSET).setNumberFormat('dd/mm/yyyy');
    else cell.setValue(v);
  });
}

function clean_(s, max) { return String(s == null ? '' : s).replace(/[\r\n\t]+/g, ' ').trim().slice(0, max || 120); }

function savePerson_(ss, p) {
  var name = clean_(p.name), death = fromIso_(p.death);
  if (!name) throw new Error('Λείπει το όνομα.');
  if (death == null) throw new Error('Μη έγκυρη ημερομηνία θανάτου.');
  var t = sheetRows_(ss, TAB.PEOPLE);
  var id = p.id && findRow_(t, p.id) > 0 ? p.id : nextId_(t, 'P', 3);
  var rec = { PersonID: id, Name: name, DateOfDeath: { day: death }, ChurchID: clean_(p.churchId, 10), Active: p.active === false ? 'N' : 'Y' };
  if (p.notes != null) rec.Notes = clean_(p.notes, 500);
  writeRecord_(t, id, rec);
}

function setOverride_(ss, eventId, date) {
  eventId = clean_(eventId, 40);
  if (!/^[A-Z0-9-]+$/.test(eventId)) throw new Error('Μη έγκυρο μνημόσυνο.');
  var t = sheetRows_(ss, TAB.OVERRIDES);
  var row = findRow_(t, eventId);
  if (!date) { if (row > 0) t.sh.deleteRow(row); return; }
  var n = fromIso_(date);
  if (n == null) throw new Error('Μη έγκυρη ημερομηνία.');
  writeRecord_(t, row > 0 ? eventId : null, { EventID: eventId, ChosenDate: { day: n }, Note: 'Από την εφαρμογή' });
}

function saveChurch_(ss, c) {
  var name = clean_(c.name);
  if (!name) throw new Error('Λείπει το όνομα του ναού.');
  var feast = clean_(c.feast, 5);
  if (feast && !/^\d{2}\/\d{2}$/.test(feast)) throw new Error('Το πανηγύρι πρέπει να είναι ΗΗ/ΜΜ.');
  var t = sheetRows_(ss, TAB.CHURCHES);
  var id = c.id && findRow_(t, c.id) > 0 ? c.id : nextId_(t, 'C', 2);
  writeRecord_(t, id, { ChurchID: id, Name: name, Town: clean_(c.town), 'FeastDate (DD/MM)': { text: feast },
    FeastName: clean_(c.feastName), Status: feast ? 'OK' : 'To fill' });
}

function saveSettings_(ss, s) {
  var t = sheetRows_(ss, TAB.SETTINGS);
  var hourChanged = false;
  Object.keys(s).forEach(function (k) {
    if (!EDITABLE_SETTINGS[k]) return;
    var v = EDITABLE_SETTINGS[k](String(s[k]));
    if (v == null) throw new Error('Μη έγκυρη τιμή για ' + k);
    var row = findRow_(t, k);
    if (row < 0) { t.sh.appendRow([k, v]); return; }
    if (k === 'ReminderHour' && String(t.rows[row - 2][1]) !== String(v)) hourChanged = true;
    t.sh.getRange(row, 2).setValue(k === 'ServiceTime' ? "'" + v : v);
  });
  if (hourChanged) { SpreadsheetApp.flush(); installTriggers(); }
}

function saveRecipient_(ss, r, me) {
  var email = clean_(r.email).toLowerCase();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Μη έγκυρο email.');
  var t = sheetRows_(ss, TAB.RECIPIENTS);
  var emailCol = t.col('Email') - 1;
  var existing = t.rows.filter(function (x) { return String(x[emailCol]).trim().toLowerCase() === email; })[0];
  var id = r.id && findRow_(t, r.id) > 0 ? r.id : (existing ? String(existing[0]).trim() : nextId_(t, 'R', 2));
  if (email === me && r.app === false) throw new Error('Δεν μπορείτε να αφαιρέσετε τη δική σας πρόσβαση.');
  writeRecord_(t, id, { RecipientID: id, Name: clean_(r.name) || email, Email: email, Active: 'Y',
    EmailReminders: r.emails === false ? 'N' : 'Y', AppAccess: r.app === false ? 'N' : 'Y' });
}

function deleteRecipient_(ss, id, me) {
  var t = sheetRows_(ss, TAB.RECIPIENTS);
  var row = findRow_(t, clean_(id, 10));
  if (row < 0) return;
  if (String(t.rows[row - 2][t.col('Email') - 1]).trim().toLowerCase() === me) throw new Error('Δεν μπορείτε να διαγράψετε τον εαυτό σας.');
  t.sh.deleteRow(row);
}

/** Run once from the editor to grant the "connect to an external service" permission used for sign-in checks. */
function authorizeApi() { UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo', { muteHttpExceptions: true }); }
