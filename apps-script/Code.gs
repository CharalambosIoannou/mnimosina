/**
 * Μνημόσυνα — rules engine (step 2)
 *
 * Paste this whole file into Extensions → Apps Script → Code.gs, save,
 * then run `setup` once and allow access.
 *
 * It reads People, Churches, Stages, FixedFeasts, MovableFeasts, Settings and Overrides,
 * applies the Orthodox calendar rules, and rewrites the Events tab.
 * Events is fully regenerated on every run: do not edit it by hand.
 * To pick a different date for one μνημόσυνο, add its EventID and the date to Overrides.
 *
 * Rule levels (Settings → BlockingRuleSet picks Strict, Hard or None):
 *   Hard   = never a μνημόσυνο (Holy Week–Thomas Sunday, Pentecost, great feasts on Sunday).
 *   Strict = also avoided under the strict rule set (Δωδεκαήμερο, Lent Sundays, church feast day).
 * ServiceDate always follows the strict rules. When that puts the service 3+ weeks
 * (AlternativesMinDaysEarlier) before the calculated date, two alternatives are added:
 *   HardRulesDate = earlier Sunday using only the hard rules,
 *   LaterDate     = first allowed Sunday after the blocked period (strict rules).
 */

var TAB = {
  PEOPLE: 'People', CHURCHES: 'Churches', STAGES: 'Stages', FIXED: 'FixedFeasts',
  MOVABLE: 'MovableFeasts', SETTINGS: 'Settings', EVENTS: 'Events', OVERRIDES: 'Overrides',
  RECIPIENTS: 'Recipients', EMAIL_LOG: 'EmailLog'
};
var EMAIL_LOG_HEADERS = ['SentAt', 'EventID', 'ServiceDate', 'Recipients', 'Subject'];
var EVENT_HEADERS = ['EventID', 'PersonID', 'Name', 'StageCode', 'CalculatedDate', 'ServiceDate', 'Weekday',
  'Moved', 'MoveReason', 'ChurchID', 'Church', 'ReminderDate', 'SuggestedPsychosavvato', 'Status',
  'ExplanationEL', 'HardRulesDate', 'HardRulesNote', 'LaterDate', 'LaterNote', 'StageName', 'Years'];
var DATE_COLS = [5, 6, 12, 13, 16, 18];
var WEEKDAYS_EL = ['Κυριακή', 'Δευτέρα', 'Τρίτη', 'Τετάρτη', 'Πέμπτη', 'Παρασκευή', 'Σάββατο'];
var MONTHS_GEN_EL = ['Ιανουαρίου', 'Φεβρουαρίου', 'Μαρτίου', 'Απριλίου', 'Μαΐου', 'Ιουνίου', 'Ιουλίου',
  'Αυγούστου', 'Σεπτεμβρίου', 'Οκτωβρίου', 'Νοεμβρίου', 'Δεκεμβρίου'];
/** Names of Sundays counted from Easter, used in the explanations. */
var SUNDAY_NAMES = {
  '-49': 'Κυριακή της Τυρινής',
  '-42': 'Α΄ Κυριακή των Νηστειών – της Ορθοδοξίας',
  '-35': 'Β΄ Κυριακή των Νηστειών – Γρηγορίου Παλαμά',
  '-28': 'Γ΄ Κυριακή των Νηστειών – της Σταυροπροσκυνήσεως',
  '-21': 'Δ΄ Κυριακή των Νηστειών – Ιωάννου της Κλίμακος',
  '-14': 'Ε΄ Κυριακή των Νηστειών – Οσίας Μαρίας της Αιγυπτίας',
  '-7': 'Κυριακή των Βαΐων',
  '0': 'Κυριακή του Πάσχα',
  '7': 'Κυριακή του Θωμά',
  '14': 'Κυριακή των Μυροφόρων',
  '49': 'Κυριακή της Πεντηκοστής'
};
/** Rules that belong to the strict set only, when the sheet has no Level column. */
var DEFAULT_STRICT_IDS = ['F01', 'M02'];
/** Greek phrases per rule, for the explanations. Rules not listed use their Name. */
var GROUP_PHRASE = { M02: 'τις Κυριακές της Μεγάλης Τεσσαρακοστής', F01: 'το Δωδεκαήμερο' };
var IGNORE_PHRASE = { M02: 'οι Κυριακές της Μεγάλης Τεσσαρακοστής', F01: 'το Δωδεκαήμερο', CHURCH: 'το πανηγύρι του ναού' };
var AFTER_PHRASE = { M01: 'μετά το Πάσχα και την Κυριακή του Θωμά', M02: 'μετά τη Μεγάλη Τεσσαρακοστή',
  F01: 'μετά το Δωδεκαήμερο', M04: 'μετά την Πεντηκοστή', CHURCH: 'μετά το πανηγύρι του ναού' };
var SHEETS_EPOCH_OFFSET = 25569; // Sheets serial number of 1970-01-01

/* ======================= Sheet glue ======================= */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Μνημόσυνα')
    .addItem('Υπολογισμός τώρα', 'recalculate')
    .addItem('Ενεργοποίηση αυτόματων ενημερώσεων', 'installTriggers')
    .addSeparator()
    .addItem('Δοκιμαστικό email (μόνο σε μένα)', 'sendTestEmail')
    .addItem('Αποστολή υπενθυμίσεων τώρα', 'dailyReminders')
    .addToUi();
}

/** Run once by hand: adds missing columns/tabs, installs triggers and fills Events. */
function setup() {
  ensureStructure_();
  installTriggers();
  recalculate();
}

function installTriggers() {
  var ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['onSheetChange', 'nightly', 'dailyReminders'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  var hour = +readSettings_(ss).ReminderHour;
  if (isNaN(hour) || hour < 0 || hour > 23) hour = 8;
  ScriptApp.newTrigger('onSheetChange').forSpreadsheet(ss).onChange().create();
  ScriptApp.newTrigger('nightly').timeBased().everyDays(1).atHour(2).create();
  ScriptApp.newTrigger('dailyReminders').timeBased().everyDays(1).atHour(hour).create();
  ss.toast('Αυτόματες ενημερώσεις ενεργές: σε κάθε αλλαγή, κάθε βράδυ στις 02:00, και υπενθυμίσεις email κάθε μέρα γύρω στις ' +
    pad_(hour) + ':00.', 'Μνημόσυνα', 8);
}

function onSheetChange() { recalculate(); }
function nightly() { recalculate(); }

/** Adds the Level column, the Overrides tab and new Settings keys if they are missing. */
function ensureStructure_() {
  var ss = SpreadsheetApp.getActive();
  [TAB.FIXED, TAB.MOVABLE].forEach(function (name) {
    var sh = ss.getSheetByName(name);
    var v = sh.getDataRange().getValues();
    if (v[0].map(String).indexOf('Level') >= 0) return;
    var col = v[0].length + 1;
    sh.getRange(1, col).setValue('Level').setFontWeight('bold');
    for (var r = 1; r < v.length; r++) {
      var id = String(v[r][0]).trim();
      if (id) sh.getRange(r + 1, col).setValue(DEFAULT_STRICT_IDS.indexOf(id) >= 0 ? 'Strict' : 'Hard');
    }
    sh.getRange(1, col).setNote('Hard = never a μνημόσυνο. Strict = avoided only under the strict rule set.');
  });
  if (!ss.getSheetByName(TAB.OVERRIDES)) {
    var o = ss.insertSheet(TAB.OVERRIDES);
    o.getRange(1, 1, 1, 3).setValues([['EventID', 'ChosenDate', 'Note']]).setFontWeight('bold');
    o.getRange('B:B').setNumberFormat('dd/mm/yyyy');
    o.setFrozenRows(1);
    o.getRange(1, 1).setNote('Copy an EventID from Events and put the date the family chose. It replaces ServiceDate.');
  }
  var st = ss.getSheetByName(TAB.SETTINGS);
  var keys = st.getRange(1, 1, st.getLastRow(), 1).getValues().map(function (r) { return String(r[0]).trim(); });
  [['AlternativesMinDaysEarlier', 21, 'Show the hard-rules and later options when the strict date is this many days or more before the calculated date.'],
   ['ChurchFeastLevel', 'Strict', 'Level of the church feast day rule: Strict or Hard.'],
   ['HistoryDays', 365, 'How many days back past events are kept in Events.'],
   ['ReminderHour', 8, 'Hour of the day (0–23) when reminder emails are sent. Run setup again after changing it.'],
   ['EmailPsychosavvata', 'Y', 'Y = also send reminders for the general Ψυχοσάββατα.']]
    .forEach(function (row) { if (keys.indexOf(row[0]) < 0) st.appendRow(row); });
  if (!ss.getSheetByName(TAB.EMAIL_LOG)) {
    var lg = ss.insertSheet(TAB.EMAIL_LOG);
    lg.getRange(1, 1, 1, EMAIL_LOG_HEADERS.length).setValues([EMAIL_LOG_HEADERS]).setFontWeight('bold');
    lg.setFrozenRows(1);
    lg.getRange(1, 1).setNote('One row per μνημόσυνο reminder sent. Used so no reminder is sent twice. Delete a row to send it again.');
  }
}

function loadData_(ss) {
  return {
    people: readTable_(ss, TAB.PEOPLE),
    churches: readTable_(ss, TAB.CHURCHES),
    stages: readTable_(ss, TAB.STAGES),
    fixed: readTable_(ss, TAB.FIXED),
    movable: readTable_(ss, TAB.MOVABLE),
    overrides: ss.getSheetByName(TAB.OVERRIDES) ? readTable_(ss, TAB.OVERRIDES) : [],
    recipients: ss.getSheetByName(TAB.RECIPIENTS) ? readTable_(ss, TAB.RECIPIENTS) : [],
    settings: readSettings_(ss),
    tz: ss.getSpreadsheetTimeZone()
  };
}

function recalculate() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    var ss = SpreadsheetApp.getActive();
    var data = loadData_(ss), tz = data.tz;
    var today = toDayNum(new Date(), tz);
    var result = generateEvents(data, today);
    writeEvents_(ss, result.rows);
    var msg = result.rows.length + ' γραμμές στο Events.';
    if (result.warnings.length) msg += ' Προσοχή: ' + result.warnings.join(' | ');
    ss.toast(msg, 'Μνημόσυνα', result.warnings.length ? 20 : 5);
  } finally {
    lock.releaseLock();
  }
}

function readTable_(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh) throw new Error('Missing tab: ' + name);
  var v = sh.getDataRange().getValues();
  var h = v.shift().map(function (x) { return String(x).trim(); });
  return v.filter(function (r) { return r.some(function (c) { return c !== '' && c != null; }); })
    .map(function (r) { var o = {}; h.forEach(function (k, i) { o[k] = r[i]; }); return o; });
}

function readSettings_(ss) {
  var o = {};
  readTable_(ss, TAB.SETTINGS).forEach(function (r) { o[String(r.Key).trim()] = r.Value; });
  return o;
}

function writeEvents_(ss, rows) {
  var sh = ss.getSheetByName(TAB.EVENTS);
  var width = Math.max(EVENT_HEADERS.length, sh.getMaxColumns());
  if (sh.getMaxColumns() < EVENT_HEADERS.length) sh.insertColumnsAfter(sh.getMaxColumns(), EVENT_HEADERS.length - sh.getMaxColumns());
  if (sh.getMaxRows() > 1) sh.getRange(2, 1, sh.getMaxRows() - 1, width).clearContent();
  sh.getRange(1, 1, 1, EVENT_HEADERS.length).setValues([EVENT_HEADERS]);
  if (!rows.length) return;
  var out = rows.map(function (e) {
    return [e.id, e.personId, e.name, e.stage, serial_(e.calc), serial_(e.service), WEEKDAYS_EL[weekday(e.service)],
      e.moved ? 'Y' : '', e.reason, e.churchId, e.church, serial_(e.reminder), serial_(e.psy), e.status,
      e.explanation, serial_(e.hardDate), e.hardNote, serial_(e.laterDate), e.laterNote, e.stageName, e.years == null ? '' : e.years];
  });
  if (sh.getMaxRows() < out.length + 1) sh.insertRowsAfter(sh.getMaxRows(), out.length + 1 - sh.getMaxRows());
  sh.getRange(2, 1, out.length, EVENT_HEADERS.length).setValues(out);
  DATE_COLS.forEach(function (c) { sh.getRange(2, c, out.length, 1).setNumberFormat('dd/mm/yyyy'); });
}

function serial_(n) { return n == null ? '' : n + SHEETS_EPOCH_OFFSET; }

/* ======================= Dates (timezone-free day numbers) ======================= */

function dn(y, m, d) { return Math.round(Date.UTC(y, m - 1, d) / 864e5); }
function ymd(n) { var t = new Date(n * 864e5); return { y: t.getUTCFullYear(), m: t.getUTCMonth() + 1, d: t.getUTCDate() }; }
function weekday(n) { return (((n % 7) + 7) + 4) % 7; } // 0 = Sunday; 1970-01-01 was a Thursday
function fmt(n) { var p = ymd(n); return pad_(p.d) + '/' + pad_(p.m) + '/' + p.y; }
function fmtShort(n) { var p = ymd(n); return pad_(p.d) + '/' + pad_(p.m); }
/** "Κυριακή 14 Μαρτίου 2027" */
function fmtLong(n) { var p = ymd(n); return WEEKDAYS_EL[weekday(n)] + ' ' + p.d + ' ' + MONTHS_GEN_EL[p.m - 1] + ' ' + p.y; }
function pad_(x) { return (x < 10 ? '0' : '') + x; }

/** Date object, 'YYYY-MM-DD' / 'DD/MM/YYYY' string or Sheets serial number → day number. */
function toDayNum(v, tz) {
  if (v === '' || v == null) return null;
  if (typeof v === 'number') return Math.round(v) - SHEETS_EPOCH_OFFSET;
  if (Object.prototype.toString.call(v) === '[object Date]') {
    if (isNaN(v.getTime())) return null;
    if (typeof Utilities !== 'undefined' && tz) {
      var s = Utilities.formatDate(v, tz, 'yyyy-MM-dd').split('-');
      return dn(+s[0], +s[1], +s[2]);
    }
    return dn(v.getFullYear(), v.getMonth() + 1, v.getDate());
  }
  var m = String(v).trim().match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return dn(+m[1], +m[2], +m[3]);
  m = String(v).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return dn(+m[3], +m[2], +m[1]);
  return null;
}

/** 'DD/MM' text or a Date (Sheets may convert typed text) → {m, d}. */
function parseDM(v, tz) {
  if (v === '' || v == null) return null;
  if (Object.prototype.toString.call(v) === '[object Date]' || typeof v === 'number') {
    var p = ymd(toDayNum(v, tz));
    return { m: p.m, d: p.d };
  }
  var m = String(v).trim().match(/^(\d{1,2})\/(\d{1,2})/);
  return m ? { d: +m[1], m: +m[2] } : null;
}

/** Same day of month k months later; clamps to month end (31/01 + 1 month → 28 or 29/02). */
function addMonths(n, k) {
  var p = ymd(n);
  var mi = p.m - 1 + k;
  var y = p.y + Math.floor(mi / 12);
  mi = ((mi % 12) + 12) % 12;
  var lastDay = ymd(dn(y, mi + 2, 1) - 1).d;
  return dn(y, mi + 1, Math.min(p.d, lastDay));
}

/** Orthodox Easter (Gregorian calendar), Meeus Julian algorithm + 13 days. Valid 1900–2099. */
function orthodoxEaster(y) {
  var d = (19 * (y % 19) + 15) % 30;
  var e = (2 * (y % 4) + 4 * (y % 7) - d + 34) % 7;
  return dn(y, 3, 22) + d + e + 13;
}

/** Liturgical name of a Sunday, if it has one in SUNDAY_NAMES. */
function sundayName(n) {
  if (weekday(n) !== 0) return '';
  return SUNDAY_NAMES[String(n - orthodoxEaster(ymd(n).y))] || '';
}

/* ======================= Rules ======================= */

function isYes_(v) { return String(v == null ? '' : v).trim().toUpperCase() === 'Y'; }

function level_(row, id) {
  var l = String(row.Level == null ? '' : row.Level).trim();
  if (l === 'Hard' || l === 'Strict') return l;
  return DEFAULT_STRICT_IDS.indexOf(id) >= 0 ? 'Strict' : 'Hard';
}

/** BlockingRuleSet in Settings: Strict (all rules), Hard (only the hard rules) or None (no rules). */
function ruleSet_(S) {
  var v = String((S && S.BlockingRuleSet) || 'Strict').trim();
  return v === 'Hard' || v === 'None' ? v : 'Strict';
}

function buildRules(data) {
  var tz = data.tz;
  var fixed = data.fixed.filter(function (r) { return isYes_(r.Active); }).map(function (r) {
    var id = String(r.FeastID).trim();
    return { id: id, name: String(r.Name).trim(), type: String(r.BlockType).trim(), level: level_(r, id),
      start: parseDM(r['Start (DD/MM)'], tz), end: parseDM(r['End (DD/MM)'], tz) };
  }).filter(function (r) { return r.start; });
  var movable = data.movable.filter(function (r) { return isYes_(r.Active); }).map(function (r) {
    var id = String(r.RuleID).trim();
    return { id: id, name: String(r.Name).trim(), kind: String(r.Kind).trim(), level: level_(r, id),
      start: +r.StartOffset, end: +r.EndOffset };
  });
  var cl = String(data.settings.ChurchFeastLevel || 'Strict').trim();
  return { fixed: fixed, movable: movable, churchLevel: cl === 'Hard' ? 'Hard' : 'Strict' };
}

/**
 * Why a date cannot host a μνημόσυνο, or null if it can.
 * level 'Hard' checks only hard rules; 'Strict' checks all.
 * Returns {text: what that day is, rule: rule name, level}.
 */
function blockInfo(n, rules, church, level) {
  var p = ymd(n), sunday = weekday(n) === 0, key = p.m * 100 + p.d;
  if (level === 'None') return null;
  function on(l) { return level === 'Strict' || l === 'Hard'; }
  for (var i = 0; i < rules.fixed.length; i++) {
    var f = rules.fixed[i];
    if (!on(f.level)) continue;
    var a = f.start.m * 100 + f.start.d, e = f.end || f.start, b = e.m * 100 + e.d;
    if (f.type === 'Range') {
      if (a <= b ? (key >= a && key <= b) : (key >= a || key <= b)) {
        return { id: f.id, text: f.name + ' (' + fmtShort(dn(2000, f.start.m, f.start.d)) + '–' + fmtShort(dn(2000, e.m, e.d)) + ')', rule: f.name, level: f.level };
      }
    } else if (f.type === 'IfSunday') {
      if (sunday && key === a) return { id: f.id, text: f.name, rule: f.name, level: f.level };
    }
  }
  var off = n - orthodoxEaster(p.y);
  for (var j = 0; j < rules.movable.length; j++) {
    var r = rules.movable[j];
    if (!on(r.level) || off < r.start || off > r.end) continue;
    if (r.kind === 'Block' || (r.kind === 'BlockSundays' && sunday)) {
      return { id: r.id, text: sundayName(n) || r.name, rule: r.name, level: r.level };
    }
  }
  if (church && church.feast && on(rules.churchLevel) && church.feast.m === p.m && church.feast.d === p.d) {
    return { id: 'CHURCH', text: 'Πανηγύρι του ναού ' + church.name + ' (' + fmtShort(n) + ')', rule: 'Πανηγύρι του ναού', level: rules.churchLevel };
  }
  return null;
}

/**
 * Exact day, or the Sunday on/before target; while blocked, step a week
 * earlier (dir = -1) or later (dir = +1).
 */
function schedule(target, scheduling, rules, church, level, dir) {
  if (scheduling === 'Exact') return { date: target, natural: target, blocked: [] };
  var natural = target - weekday(target), s = natural, blocked = [];
  for (var i = 0; i < 60; i++) {
    var b = blockInfo(s, rules, church, level);
    if (!b) break;
    b.date = s;
    blocked.push(b);
    s += 7 * (dir || -1);
  }
  return { date: s, natural: natural, blocked: blocked };
}

function psychosavvata(data, y0, y1) {
  var list = [];
  data.movable.filter(function (r) { return isYes_(r.Active) && String(r.Kind).trim() === 'Psychosavvato'; })
    .forEach(function (r) {
      for (var y = y0; y <= y1; y++) list.push({ date: orthodoxEaster(y) + (+r.StartOffset), name: String(r.Name).trim() });
    });
  return list.sort(function (a, b) { return a.date - b.date; });
}

/* ======================= Greek texts ======================= */

function weeksText_(days) {
  if (days < 7) return days === 1 ? '1 μέρα' : days + ' μέρες';
  var w = Math.floor(days / 7), r = days % 7;
  return (w === 1 ? '1 εβδομάδα' : w + ' εβδομάδες') + (r ? ' και ' + (r === 1 ? '1 μέρα' : r + ' μέρες') : '');
}

/** "την Κυριακή του Πάσχα (02/05)", "τις Κυριακές της Μεγάλης Τεσσαρακοστής (21/03–18/04)", … */
function blockedPhrase_(blocked) {
  var groups = [];
  blocked.forEach(function (b) {
    var g = groups.filter(function (x) { return x.id === b.id; })[0];
    if (!g) { g = { id: b.id, items: [] }; groups.push(g); }
    g.items.push(b);
  });
  var parts = [];
  groups.forEach(function (g) {
    var dates = g.items.map(function (b) { return b.date; }).sort(function (a, b) { return a - b; });
    if (g.items.length > 2 && GROUP_PHRASE[g.id]) {
      parts.push(GROUP_PHRASE[g.id] + ' (' + fmtShort(dates[0]) + '–' + fmtShort(dates[dates.length - 1]) + ')');
    } else if (GROUP_PHRASE[g.id] && g.id === 'F01') {
      parts.push(GROUP_PHRASE[g.id] + ' (' + dates.map(fmtShort).join(', ') + ')');
    } else {
      g.items.forEach(function (b) {
        parts.push(/Κυριακή/.test(b.text.split(' ').slice(0, 2).join(' ')) ? 'την ' + b.text + ' (' + fmtShort(b.date) + ')'
          : '«' + b.text + '» (' + fmtShort(b.date) + ')');
      });
    }
  });
  return parts.length > 1 ? parts.slice(0, -1).join(', ') + ' και ' + parts[parts.length - 1] : parts.join('');
}

function ruleIds_(blocked, onlyLevel) {
  var out = [];
  blocked.forEach(function (b) { if ((!onlyLevel || b.level === onlyLevel) && out.indexOf(b.id) < 0) out.push(b.id); });
  return out;
}

function uniqueRules_(blocked, onlyLevel) {
  var out = [];
  blocked.forEach(function (b) { if ((!onlyLevel || b.level === onlyLevel) && out.indexOf(b.rule) < 0) out.push(b.rule); });
  return out;
}

/** Short list for MoveReason: "02/05 Κυριακή του Πάσχα · 25/04 Κυριακή των Βαΐων · …" */
function reasonList_(blocked) {
  return blocked.map(function (b) { return fmtShort(b.date) + ' ' + b.text; }).join(' · ');
}

/** Main explanation, without the alternatives. */
function explanationMain_(e) {
  if (e.override) {
    return 'Η οικογένεια επέλεξε ' + fmtLong(e.service) + ' (αντί για ' + fmtLong(e.strictDate) + ').' +
      (e.overrideNote ? ' ' + e.overrideNote : '');
  }
  if (!e.moved) return '';
  return 'Το μνημόσυνο ορίστηκε ' + fmtLong(e.service) + ', ' + weeksText_(e.calc - e.service) +
    ' πριν την ημερομηνία (' + fmtLong(e.calc) + '), γιατί δεν γίνεται μνημόσυνο ' + blockedPhrase_(e.blocked) + '.';
}

function optionLines_(e) {
  var o = [];
  if (e.hardDate != null) o.push(e.hardNote);
  if (e.laterDate != null) o.push(e.laterNote);
  return o;
}

/* ======================= Generator ======================= */

function generateEvents(data, today) {
  var S = data.settings, tz = data.tz, warnings = [];
  function num(v, d) { return v === '' || v == null || isNaN(+v) ? d : +v; }
  var yearsAhead = num(S.YearsAhead, 2);
  var historyDays = num(S.HistoryDays, 365);
  var remind = num(S.ReminderDaysBefore, 2);
  var altMin = num(S.AlternativesMinDaysEarlier, 21);
  var day1 = S.DeathDayIsDay1 == null ? true : isYes_(S.DeathDayIsDay1);
  var from = today - historyDays, to = addMonths(today, 12 * yearsAhead);
  var rules = buildRules(data);
  var ruleSet = ruleSet_(S);

  var churches = {};
  data.churches.forEach(function (c) {
    var id = String(c.ChurchID).trim();
    if (!id) return;
    churches[id] = { id: id, name: String(c.Name || '').trim(),
      label: [String(c.Name || '').trim(), String(c.Town || '').trim()].filter(String).join(', '),
      feast: parseDM(c['FeastDate (DD/MM)'], tz) };
  });

  var overrides = {};
  (data.overrides || []).forEach(function (o) {
    var id = String(o.EventID || '').trim(), d = toDayNum(o.ChosenDate, tz);
    if (!id) return;
    if (d == null) { warnings.push('Overrides: invalid ChosenDate for ' + id); return; }
    overrides[id] = { date: d, note: String(o.Note || '').trim() };
  });

  var stages = data.stages.filter(function (s) { return isYes_(s.Active); }).map(function (s) {
    return { code: String(s.StageCode).trim(), name: String(s.Name || '').trim(), unit: String(s.Unit).trim(),
      offset: s.Offset, scheduling: String(s.Scheduling).trim() };
  });

  var psy = psychosavvata(data, ymd(from).y, ymd(to).y + 1);
  function nearestPsy(target) {
    var best = null;
    psy.forEach(function (p) { if (Math.abs(p.date - target) <= 35 && (best == null || Math.abs(p.date - target) < Math.abs(best - target))) best = p.date; });
    return best;
  }
  function status(n) { return n < today ? 'Past' : (n === today ? 'Today' : 'Upcoming'); }

  var rows = [], seenOverride = {};
  data.people.forEach(function (p) {
    var pid = String(p.PersonID || '').trim(), name = String(p.Name || '').trim();
    if (!pid || !name) { if (name || pid) warnings.push('People: missing PersonID or Name (' + (name || pid) + ')'); return; }
    if (String(p.Active == null ? '' : p.Active).trim() !== '' && !isYes_(p.Active)) return;
    var death = toDayNum(p.DateOfDeath, tz);
    if (death == null) { warnings.push(name + ': invalid DateOfDeath'); return; }
    if (death > today) { warnings.push(name + ': DateOfDeath is in the future'); return; }
    var cid = String(p.ChurchID || '').trim(), church = cid ? churches[cid] : null;
    if (cid && !church) warnings.push(name + ': unknown ChurchID ' + cid);

    function add(st, idSuffix, target, years) {
      var id = pid + '-' + idSuffix;
      var strict = schedule(target, st.scheduling, rules, church, ruleSet, -1);
      var ov = overrides[id];
      var service = ov ? ov.date : strict.date;
      if (service < from || service > to) return;
      if (ov) seenOverride[id] = true;
      var e = { id: id, personId: pid, name: name, stage: st.code, stageName: st.name, years: years,
        calc: target, service: service, strictDate: strict.date, blocked: strict.blocked,
        moved: !!ov || strict.date !== strict.natural, override: !!ov, overrideNote: ov ? ov.note : '',
        reason: reasonList_(strict.blocked), churchId: cid, church: church ? church.label : '',
        reminder: service - remind, psy: null, status: status(service),
        hardDate: null, hardNote: '', laterDate: null, laterNote: '' };
      if (strict.date !== strict.natural) e.psy = nearestPsy(target);

      if (!ov && ruleSet === 'Strict' && st.scheduling !== 'Exact' && target - strict.date >= altMin) {
        var hard = schedule(target, st.scheduling, rules, church, 'Hard', -1);
        if (hard.date !== strict.date) {
          var ignored = ruleIds_(strict.blocked, 'Strict').map(function (id) {
            return IGNORE_PHRASE[id] || '«' + strict.blocked.filter(function (b) { return b.id === id; })[0].rule + '»';
          });
          e.hardDate = hard.date;
          e.hardNote = fmtLong(hard.date) + (sundayName(hard.date) ? ' (' + sundayName(hard.date) + ')' : '') +
            ', αν δεν ληφθούν υπόψη ' + ignored.join(' και ') + ' (' + weeksText_(target - hard.date) + ' πριν)';
        }
        var later = schedule(target, st.scheduling, rules, church, 'Strict', +1);
        if (later.date !== strict.date) {
          e.laterDate = later.date;
          e.laterNote = fmtLong(later.date) + (sundayName(later.date) ? ' (' + sundayName(later.date) + ')' : '') +
            ', ' + (AFTER_PHRASE[later.blocked[later.blocked.length - 1].id] || 'μετά την περίοδο «' + later.blocked[later.blocked.length - 1].rule + '»') +
            (later.date > target ? ' (' + weeksText_(later.date - target) + ' μετά την ημερομηνία)' : ' (' + weeksText_(target - later.date) + ' πριν)');
        }
      }
      e.explainMain = explanationMain_(e);
      var opts = optionLines_(e);
      e.explanation = e.explainMain + (opts.length ? ' Άλλες επιλογές: ' + opts.join('. ') + '.' : '');
      rows.push(e);
    }

    stages.forEach(function (st) {
      if (st.unit === 'day') {
        add(st, st.code, death + (+st.offset) + (day1 ? 0 : 1), null);
      } else if (st.unit === 'month') {
        add(st, st.code, addMonths(death, +st.offset), null);
      } else if (st.unit === 'year') {
        if (st.code === 'YN' || isNaN(+st.offset)) {
          var yEnd = ymd(to).y - ymd(death).y + 1;
          for (var k = 2; k <= yEnd; k++) {
            var t = addMonths(death, 12 * k);
            add(st, st.code + '-' + ymd(t).y, t, k);
          }
        } else {
          add(st, st.code, addMonths(death, 12 * +st.offset), +st.offset);
        }
      } else {
        warnings.push('Stages: unknown Unit ' + st.unit + ' for ' + st.code);
      }
    });
  });

  Object.keys(overrides).forEach(function (id) {
    if (!seenOverride[id] && overrides[id].date >= from && overrides[id].date <= to) warnings.push('Overrides: unknown EventID ' + id);
  });

  psy.forEach(function (p) {
    if (p.date < from || p.date > to) return;
    rows.push({ id: 'PSY-' + fmt(p.date).split('/').reverse().join(''), personId: '', name: p.name, stage: 'PSY',
      stageName: 'Ψυχοσάββατο', years: null, calc: p.date, service: p.date, moved: false, reason: '', churchId: '', church: '',
      reminder: p.date - remind, psy: null, status: status(p.date), explanation: 'Γενικό μνημόσυνο όλων των κεκοιμημένων.',
      hardDate: null, hardNote: '', laterDate: null, laterNote: '' });
  });

  rows.sort(function (a, b) { return a.service - b.service || a.name.localeCompare(b.name); });
  return { rows: rows, warnings: warnings };
}

/* ======================= Notification and calendar texts ======================= */

/** Texts for one event: push notification, email and calendar entry (used in steps 3 and 4). */
function eventTexts(e, settings) {
  var time = String((settings && settings.ServiceTime) || '11:00');
  var exact = e.stage === 'D3' || e.stage === 'D9' || e.stage === 'PSY';
  var what = e.stage === 'PSY' ? e.name :
    'Μνημόσυνο ' + e.name + ' (' + e.stageName + (e.years ? ', ' + e.years + (e.years === 1 ? ' χρόνος' : ' χρόνια') : '') + ')';
  var where = e.church || 'ναός δεν έχει οριστεί';
  var when = fmtLong(e.service) + (exact ? '' : ', ' + time);
  var opts = optionLines_(e).map(function (l) { return '• ' + l; });
  var main = e.explainMain || e.explanation || '';

  var pushBody = when + ' · ' + where;
  if (e.moved && !e.override) pushBody += '\nΜεταφέρθηκε από ' + fmtLong(e.calc) + (opts.length ? '. Πάτα για τον λόγο και άλλες επιλογές.' : '. Πάτα για τον λόγο.');

  var body = [what, '', 'Πότε: ' + when, 'Πού: ' + where];
  if (main) body.push('', main);
  if (opts.length) body.push('', 'Άλλες επιλογές:', opts.join('\n'));
  if (e.psy) body.push('', 'Κοντινό Ψυχοσάββατο: ' + fmtLong(e.psy));

  var days = e.service - e.reminder;
  return {
    pushTitle: (e.stage === 'PSY' ? 'Ψυχοσάββατο' : 'Μνημόσυνο') + (days === 2 ? ' μεθαύριο' : days === 1 ? ' αύριο' : ' σε ' + days + ' μέρες') + ': ' + e.name,
    pushBody: pushBody,
    emailSubject: what + ' — ' + fmtLong(e.service),
    emailBody: body.join('\n'),
    calTitle: e.stage === 'PSY' ? e.name : 'Μνημόσυνο: ' + e.name + ' (' + e.stageName + ')',
    calWhen: when,
    calLocation: e.church,
    calDescription: [main, opts.length ? 'Άλλες επιλογές:\n' + opts.join('\n') : '', e.psy ? 'Κοντινό Ψυχοσάββατο: ' + fmtLong(e.psy) : '']
      .filter(String).join('\n\n')
  };
}

/* ======================= Email reminders (step 3) ======================= */

/** Daily trigger: emails every μνημόσυνο whose reminder day has come and that was not emailed yet. */
function dailyReminders() { sendReminders_(false); }

/** Sends the next upcoming μνημόσυνα (one service date) only to you, marked as a test. Nothing is logged. */
function sendTestEmail() { sendReminders_(true); }

function sendReminders_(test) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    var ss = SpreadsheetApp.getActive();
    var data = loadData_(ss);
    var today = toDayNum(new Date(), data.tz);
    var rows = generateEvents(data, today).rows;
    var logSheet = logSheet_(ss);
    var sent = test ? {} : readLog_(logSheet, data.tz);
    var includePsy = data.settings.EmailPsychosavvata == null ? true : isYes_(data.settings.EmailPsychosavvata);
    var groups = test ? nextServiceGroup_(rows, today, includePsy) : dueGroups_(rows, today, sent, includePsy);
    if (!groups.length) { if (test) ss.toast('Δεν υπάρχει επόμενο μνημόσυνο.', 'Μνημόσυνα', 5); return; }

    var to = test ? [Session.getEffectiveUser().getEmail()] : activeRecipients_(data.recipients);
    if (!to.length) { ss.toast('Δεν υπάρχουν ενεργοί παραλήπτες στο Recipients.', 'Μνημόσυνα', 10); return; }

    groups.forEach(function (g) {
      if (MailApp.getRemainingDailyQuota() < to.length) throw new Error('Gmail daily quota reached');
      var msg = buildDigest_(g, today, data.settings, ss.getUrl());
      var subject = (test ? '[ΔΟΚΙΜΗ] ' : '') + msg.subject;
      MailApp.sendEmail({ to: to.join(','), subject: subject, body: msg.body, htmlBody: msg.html, name: 'Μνημόσυνα' });
      if (!test) {
        var now = new Date();
        logSheet.getRange(logSheet.getLastRow() + 1, 1, g.length, EMAIL_LOG_HEADERS.length).setValues(g.map(function (e) {
          return [now, e.id, serial_(e.service), to.join(', '), subject];
        }));
        logSheet.getRange(2, 3, logSheet.getLastRow() - 1, 1).setNumberFormat('dd/mm/yyyy');
      }
    });
    if (test) ss.toast('Στάλθηκε δοκιμαστικό email στο ' + to[0] + '.', 'Μνημόσυνα', 8);
  } finally {
    lock.releaseLock();
  }
}

function logSheet_(ss) {
  var sh = ss.getSheetByName(TAB.EMAIL_LOG);
  if (!sh) {
    sh = ss.insertSheet(TAB.EMAIL_LOG);
    sh.getRange(1, 1, 1, EMAIL_LOG_HEADERS.length).setValues([EMAIL_LOG_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/** Keys "EventID|serviceDayNum" already emailed. A new ServiceDate (for example via Overrides) is emailed again. */
function readLog_(sh, tz) {
  var out = {};
  if (sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function (r) {
    var d = toDayNum(r[2], tz);
    if (r[1] && d != null) out[String(r[1]).trim() + '|' + d] = true;
  });
  return out;
}

function activeRecipients_(list) {
  var seen = {};
  return (list || []).filter(function (r) {
    var em = String(r.Email || '').trim();
    var active = r.Active == null || String(r.Active).trim() === '' || isYes_(r.Active);
    var wants = r.EmailReminders == null || String(r.EmailReminders).trim() === '' || isYes_(r.EmailReminders);
    if (!em || !active || !wants || seen[em.toLowerCase()]) return false;
    seen[em.toLowerCase()] = true;
    return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(em);
  }).map(function (r) { return String(r.Email).trim(); });
}

/**
 * Events whose reminder day has come (ReminderDate <= today <= ServiceDate) and were not emailed
 * for that ServiceDate yet, grouped by ServiceDate (one email per service day).
 * Catches up on missed days and on people added late.
 */
function dueGroups_(rows, today, sent, includePsy) {
  var due = rows.filter(function (e) {
    return e.reminder <= today && e.service >= today && !sent[e.id + '|' + e.service] && (includePsy || e.stage !== 'PSY');
  });
  return groupByService_(due);
}

function nextServiceGroup_(rows, today, includePsy) {
  var up = rows.filter(function (e) { return e.service >= today && (includePsy || e.stage !== 'PSY'); });
  if (!up.length) return [];
  var first = Math.min.apply(null, up.map(function (e) { return e.service; }));
  return [up.filter(function (e) { return e.service === first; })];
}

function groupByService_(list) {
  var by = {};
  list.forEach(function (e) { (by[e.service] = by[e.service] || []).push(e); });
  return Object.keys(by).sort(function (a, b) { return a - b; }).map(function (k) { return by[k]; });
}

function whenWord_(days) {
  return days <= 0 ? 'σήμερα' : days === 1 ? 'αύριο' : days === 2 ? 'μεθαύριο' : 'σε ' + days + ' μέρες';
}

function esc_(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** Short labels for the one-line reason in emails. Rules not listed use their Name. */
var RULE_SHORT = { M01: 'Πάσχα / Μ. Εβδομάδα', M02: 'Κυριακές Τεσσαρακοστής', F01: 'Δωδεκαήμερο', M04: 'Πεντηκοστή', CHURCH: 'Πανηγύρι ναού' };
var WEEKDAYS_SHORT_EL = ['Κυρ', 'Δευ', 'Τρί', 'Τετ', 'Πέμ', 'Παρ', 'Σάβ'];
var MONTHS_TILE_EL = ['ΙΑΝ', 'ΦΕΒ', 'ΜΑΡ', 'ΑΠΡ', 'ΜΑΪ', 'ΙΟΥΝ', 'ΙΟΥΛ', 'ΑΥΓ', 'ΣΕΠ', 'ΟΚΤ', 'ΝΟΕ', 'ΔΕΚ'];

function dm_(n) { var p = ymd(n); return p.d + '/' + p.m; }
function dwShort_(n) { return WEEKDAYS_SHORT_EL[weekday(n)] + ' ' + dm_(n); }
/** "Κυριακή 20 Δεκεμβρίου" */
function dayTitle_(n) { var p = ymd(n); return WEEKDAYS_EL[weekday(n)] + ' ' + p.d + ' ' + MONTHS_GEN_EL[p.m - 1]; }

function ruleShort_(blocked, onlyLevel) {
  var out = [];
  blocked.forEach(function (b) {
    if (onlyLevel && b.level !== onlyLevel) return;
    var s = RULE_SHORT[b.id] || b.rule;
    if (out.indexOf(s) < 0) out.push(s);
  });
  return out;
}

/** "Ετήσιο · 2 χρόνια", "Σαράντα", "Γενικό μνημόσυνο" */
function kindLabel_(e) {
  if (e.stage === 'PSY') return 'Γενικό μνημόσυνο';
  if (e.stage === 'YN' || e.stage === 'Y1') return 'Ετήσιο · ' + e.years + (e.years === 1 ? ' χρόνος' : ' χρόνια');
  return e.stageName;
}

/** One line: "από Σάβ 9/1 · Δωδεκαήμερο", or the family's choice. Empty if not moved. */
function movedLine_(e) {
  if (e.override) return 'Επιλογή οικογένειας (αντί για ' + dwShort_(e.strictDate) + ')';
  if (!e.moved) return '';
  return 'από ' + dwShort_(e.calc) + ' · ' + ruleShort_(e.blocked).join(' + ');
}

/** "18/4 (αν δεν μετρά: Κυριακές Τεσσαρακοστής) · 16/5 (μετά την περίοδο)" */
function optionsLine_(e) {
  var o = [];
  if (e.hardDate != null) o.push(dm_(e.hardDate) + ' (αν δεν μετρά: ' + ruleShort_(e.blocked, 'Strict').join(', ') + ')');
  if (e.laterDate != null) o.push(dm_(e.laterDate) + ' (μετά την περίοδο)');
  return o.join(' · ');
}

/** One email for all μνημόσυνα of one service day: calendar tile on the left, names on the right. */
function buildDigest_(group, today, settings, sheetUrl) {
  var service = group[0].service, days = service - today, p = ymd(service);
  var time = String((settings && settings.ServiceTime) || '11:00');
  var exactOnly = group.every(function (e) { return e.stage === 'D3' || e.stage === 'D9' || e.stage === 'PSY'; });
  var timeText = exactOnly ? '' : time;
  var allPsy = group.every(function (e) { return e.stage === 'PSY'; });

  var subject;
  if (allPsy) subject = group[0].name + ' ' + whenWord_(days) + ' · ' + dayTitle_(service);
  else if (group.length === 1) subject = 'Μνημόσυνο ' + whenWord_(days) + ' · ' + group[0].name + ' · ' + dayTitle_(service);
  else subject = group.length + ' μνημόσυνα ' + whenWord_(days) + ' · ' + dayTitle_(service);

  var hasOptions = group.some(function (e) { return e.hardDate != null || e.laterDate != null; });
  var footer = 'Αυτόματο μήνυμα από το φύλλο Μνημόσυνα.' +
    (hasOptions ? ' Αν η οικογένεια διαλέξει άλλη ημερομηνία, γράψτε την στην καρτέλα Overrides.' : '');

  // Plain text
  var lines = [dayTitle_(service) + ' ' + p.y + (timeText ? ', ' + timeText : '') + ' (' + whenWord_(days) + ')', ''];
  group.forEach(function (e) {
    lines.push('• ' + e.name + ' · ' + kindLabel_(e));
    if (e.church) lines.push('  ' + e.church);
    if (movedLine_(e)) lines.push('  ↪ ' + movedLine_(e));
    if (optionsLine_(e)) lines.push('  Ή: ' + optionsLine_(e));
  });
  lines.push('', footer);
  if (sheetUrl) lines.push(sheetUrl);

  // HTML
  var tile = '<div style="border:1px solid #d9d9d9;border-radius:8px;text-align:center;overflow:hidden">' +
    '<div style="background:#b3261e;color:#fff;font-size:12px;font-weight:bold;padding:3px 0">' + MONTHS_TILE_EL[p.m - 1] + '</div>' +
    '<div style="font-size:30px;font-weight:bold;padding:4px 0 0">' + p.d + '</div>' +
    '<div style="font-size:12px;color:#555">' + WEEKDAYS_EL[weekday(service)] + '</div>' +
    '<div style="font-size:12px;color:#555;padding-bottom:6px">' + (timeText || '&nbsp;') + '</div></div>' +
    '<div style="color:#777;font-size:12px;text-align:center;margin-top:6px">' + esc_(whenWord_(days)) + '</div>';
  var items = group.map(function (e, i) {
    var mv = movedLine_(e), op = optionsLine_(e);
    return '<div style="' + (i ? 'border-top:1px solid #eee;' : '') + 'padding:6px 0">' +
      '<div><b style="font-size:15px">' + esc_(e.name) + '</b> <span style="color:#777">· ' + esc_(kindLabel_(e)) + '</span></div>' +
      (e.church ? '<div style="color:#444">' + esc_(e.church) + '</div>' : '') +
      (mv ? '<div style="font-size:12px;color:#9a5b00">⚠ ' + esc_(mv) + '</div>' : '') +
      (op ? '<div style="font-size:12px;color:#555">Ή: ' + esc_(op) + '</div>' : '') +
      '</div>';
  }).join('');
  var html = '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#222;max-width:600px">' +
    '<table role="presentation" style="border-collapse:collapse;width:100%"><tr style="vertical-align:top">' +
    '<td style="width:86px;padding-right:14px">' + tile + '</td><td>' + items + '</td></tr></table>' +
    '<p style="font-size:12px;color:#777;margin-top:16px">' + esc_(footer) +
    (sheetUrl ? '<br><a href="' + esc_(sheetUrl) + '" style="color:#777">Άνοιγμα φύλλου</a>' : '') + '</p></div>';

  return { subject: subject, body: lines.join('\n'), html: html };
}
