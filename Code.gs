/**
 * Team fantasy: the Google Sheet side.
 * Paste this whole file into Extensions > Apps Script, then run setup() once.
 *
 * Tabs it makes:
 *   Roster    one row per teammate. Everyone picks one player from each bucket;
 *             leave Bucket blank for someone who can pick but can't be picked.
 *             "Can pick from" is when that person may start picking, written like
 *             2026-12-29 10:00 AM. Blank means any time.
 *             The columns after Bucket hold totals
 *             since the fantasy began. Add to them after each game.
 *   Settings  team name, when picks lock, and points per stat.
 *   Picks     filled in by the website. Delete a row to let someone start over.
 */
var STATS = ['GP', 'G', 'A', 'PIM', 'W', 'L', 'SO'];

// Scoring is read from the Settings tab, so rules can change there without touching this script.
// Each rule: what the site calls it, points, the Roster column it counts, and who it applies to (blank for everyone).
var SETTINGS = [
  ['Team name', 'Our team', '', ''],
  ['Picks lock at', '', '', ''],
  ['Most times a player can be picked', 3, '', ''],
  ['Scoring', 'Points', 'Roster column', 'Applies to'],
  ['Game played', 0.5, 'GP', ''],
  ['Goal', 2, 'G', 'Skater'],
  ['Goalie goal', 50, 'G', 'Goalie'],
  ['Assist', 1, 'A', ''],
  ['Penalty minute', -0.5, 'PIM', ''],
  ['Goalie win (not a shutout)', 2, 'W', 'Goalie'],
  ['Goalie loss', 0, 'L', 'Goalie'],
  ['Goalie shutout', 5, 'SO', 'Goalie']
];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Fantasy')
    .addItem('Reset all stats to 0', 'resetStats')
    .addItem('Lock picks now', 'lockNow')
    .addToUi();
}

/** When the stats last changed, however they were edited (by hand or through a connector). */
function updated_(players) {
  var props = PropertiesService.getDocumentProperties();
  var now = JSON.stringify(players.map(function (p) { return p.stats; }));
  if (props.getProperty('stats') !== now) {
    props.setProperty('stats', now);
    props.setProperty('updated', new Date().toISOString());
  }
  return props.getProperty('updated');
}

/** Safe to run twice: it only adds tabs that are missing. */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName('Roster')) {
    var r = ss.insertSheet('Roster');
    r.getRange('A:E').setNumberFormat('@');
    r.appendRow(['Name', 'Number', 'Position (Skater or Goalie)', 'Can pick from', 'Bucket'].concat(STATS));
    r.setFrozenRows(1);
    r.setFrozenColumns(1);
    r.getRange('1:1').setFontWeight('bold');
  }
  if (!ss.getSheetByName('Settings')) {
    var s = ss.insertSheet('Settings');
    SETTINGS.forEach(function (row) { s.appendRow(row); });
    var lock = new Date();
    lock.setDate(lock.getDate() + 7);
    s.getRange('B2').setValue(Utilities.formatDate(lock, zone_(), 'yyyy-MM-dd') + ' 8:00 PM').setNumberFormat('yyyy-mm-dd h:mm am/pm');
    s.setColumnWidth(1, 220);
    s.setColumnWidth(2, 200);
  }
  if (!ss.getSheetByName('Picks')) {
    var p = ss.insertSheet('Picks');
    p.getRange('A:H').setNumberFormat('@');
    p.appendRow(['Name', 'PIN', 'Saved', 'Picks']);
    p.setFrozenRows(1);
  }
}

/** Puts every stat back to 0. */
function resetStats() {
  var ui = SpreadsheetApp.getUi();
  var ok = ui.alert('Reset all stats to 0?',
    'Every stat in the Roster tab becomes 0. Picks stay as they are.', ui.ButtonSet.OK_CANCEL);
  if (ok !== ui.Button.OK) return;
  var sh = sheet_('Roster'), n = sh.getLastRow() - 1, c = sh.getLastColumn() - 5;
  if (n > 0 && c > 0) {
    sh.getRange(2, 6, n, c).setValues(Array.from({ length: n }, function () { return Array(c).fill(0); }));
  }
}

function lockNow() {
  sheet_('Settings').getRange('B2').setValue(now_());
}

function doGet() {
  try { return json_(state_()); } catch (err) { return json_({ error: message_(err) }); }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    savePicks_(JSON.parse(e.postData.contents));
    return json_({ ok: true, state: state_() });
  } catch (err) {
    return json_({ error: message_(err) });
  } finally {
    lock.releaseLock();
  }
}

function savePicks_(req) {
  var st = settings_(), roster = roster_();
  var names = roster.map(function (p) { return p.name; });
  var name = String(req.name || ''), pin = String(req.pin || '');
  var picks = Array.isArray(req.picks) ? req.picks.map(String) : [];

  if (isLocked_(st)) throw say_('Picks are locked, so this wasn\'t saved.');
  if (names.indexOf(name) < 0) throw say_('Choose your name from the list.');
  if (picks.some(function (p) { return names.indexOf(p) < 0; })) throw say_('One of those players isn\'t on the roster any more. Refresh and pick again.');
  if (picks.indexOf(name) >= 0) throw say_('You can\'t pick yourself.');
  var buckets = buckets_(roster), sides = picks.map(function (p) { return roster[names.indexOf(p)].bucket; });
  if (!buckets.length) throw say_('The buckets aren\'t set up yet.');
  if (sides.slice().sort(byBucket_).join('|') !== buckets.join('|')) throw say_('Pick one player from each bucket.');
  if (!/^\d{4}$/.test(pin)) throw say_('Enter a 4-digit PIN.');
  var from = roster[names.indexOf(name)].from;
  if (from && Date.now() < from.getTime()) {
    throw say_(name + ' can pick from ' + Utilities.formatDate(from, zone_(), "EEEE, MMMM d 'at' h:mm a") + ', so this wasn\'t saved.');
  }

  var sh = sheet_('Picks'), rows = sh.getDataRange().getValues(), at = 0;
  for (var i = 1; i < rows.length; i++) if (String(rows[i][0]).trim() === name) at = i + 1;

  if (at) {
    // Slows down anyone guessing a teammate's PIN.
    var cache = CacheService.getScriptCache(), key = 'miss:' + names.indexOf(name);
    var misses = Number(cache.get(key) || 0);
    if (misses >= 8) throw say_('Too many wrong PINs for ' + name + '. Try again in an hour.');
    var saved = ('0000' + String(rows[at - 1][1]).trim()).slice(-4);
    if (saved !== pin) {
      cache.put(key, String(misses + 1), 3600);
      throw say_('That PIN doesn\'t match the one ' + name + ' used before. Ask whoever runs the sheet if you forgot it.');
    }
  } else {
    at = Math.max(sh.getLastRow(), 1) + 1;
  }

  // First come, first served. Runs inside the script lock, so two people can't take the last spot.
  var taken = counts_(rows.slice(1).filter(function (r) { return String(r[0]).trim() !== name; }));
  picks.forEach(function (p) {
    if ((taken['_' + p] || 0) >= st.maxPicks) throw say_(p + ' has already been picked ' + st.maxPicks + ' times. Choose someone else.');
  });
  var inOrder = buckets.map(function (b) { return picks[sides.indexOf(b)]; });
  var row = [name, pin, now_()].concat(inOrder);
  sh.getRange(at, 1, 1, row.length).setNumberFormat('@');
  sh.getRange(at, 1, 1, row.length).setValues([row]);
}

function byBucket_(a, b) { return String(a).localeCompare(String(b), undefined, { numeric: true }); }
function buckets_(roster) {
  return roster.map(function (p) { return p.bucket; })
    .filter(function (b, i, all) { return b && all.indexOf(b) === i; }).sort(byBucket_);
}

/** The players in one row of the Picks tab. */
function picked_(r) {
  return r.slice(3).map(function (p) { return String(p).trim(); }).filter(String);
}

/** How many people hold each player, keyed by '_' + name. */
function counts_(rows) {
  var c = {};
  rows.forEach(function (r) {
    picked_(r).forEach(function (p) { var k = '_' + p; c[k] = (c[k] || 0) + 1; });
  });
  return c;
}

/** Everything the website shows. Who picked whom stays hidden until they lock; PINs never leave the sheet. */
function state_() {
  var st = settings_(), locked = isLocked_(st);
  var rows = sheet_('Picks').getDataRange().getValues().slice(1).filter(function (r) { return String(r[0]).trim(); });
  var taken = counts_(rows), players = roster_();
  return {
    team: st.team,
    lockAt: st.lockAt ? st.lockAt.toISOString() : null,
    locked: locked,
    maxPicks: st.maxPicks,
    buckets: buckets_(players),
    scoring: st.scoring,
    updated: updated_(players),
    players: players.map(function (p) { p.taken = taken['_' + p.name] || 0; return p; }),
    entered: rows.map(function (r) { return String(r[0]).trim(); }),
    entries: locked ? rows.map(function (r) {
      return { name: String(r[0]).trim(), picks: picked_(r) };
    }) : []
  };
}

function roster_() {
  var seen = {}, range = sheet_('Roster').getDataRange(), rows = range.getValues(), shown = range.getDisplayValues();
  rows.forEach(function (r, i) { r[3] = shown[i][3]; });
  var stats = rows[0].map(function (h) { return String(h).trim(); });
  return rows.slice(1).filter(function (r) {
    var n = String(r[0]).trim();
    if (!n || seen['_' + n]) return false;
    return (seen['_' + n] = true);
  }).map(function (r) {
    var p = { name: String(r[0]).trim(), number: String(r[1]).trim(), pos: String(r[2]).trim().charAt(0).toUpperCase() || 'S', bucket: String(r[4]).trim(),
      from: when_(r[3], '"Can pick from" for ' + r[0] + ' in the Roster tab'), stats: {} };
    for (var i = 5; i < stats.length; i++) if (stats[i]) p.stats[stats[i]] = Number(r[i]) || 0;
    return p;
  });
}

function settings_() {
  var v = {}, scoring = [];
  sheet_('Settings').getDataRange().getValues().forEach(function (r) {
    v[String(r[0]).trim()] = r[1];
    if (String(r[2] || '').trim() && r[1] !== '' && !isNaN(Number(r[1]))) {
      scoring.push({ label: String(r[0]).trim(), points: Number(r[1]), stat: String(r[2]).trim(),
        who: String(r[3] || '').trim().charAt(0).toUpperCase() });
    }
  });
  // Read as shown and use the sheet's own time zone, because the script can be set to a different one.
  var shown = '';
  sheet_('Settings').getDataRange().getDisplayValues().forEach(function (r) {
    if (r[0].trim() === 'Picks lock at') shown = r[1].trim();
  });
  var at = when_(shown, '"Picks lock at" in the Settings tab');
  return {
    team: String(v['Team name'] || 'Our team'),
    lockAt: at,
    maxPicks: Number(v['Most times a player can be picked']) || 3,
    scoring: scoring
  };
}

var STAMP = 'yyyy-MM-dd h:mm a';
function zone_() { return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(); }
function now_() { return Utilities.formatDate(new Date(), zone_(), STAMP); }

/** Turns text such as 2027-01-04 8:00 PM into a date, or null when blank. */
function when_(text, what) {
  var t = String(text || '').trim().toUpperCase();
  if (!t) return null;
  if (!/^\d{4}-\d{2}-\d{2} \d{1,2}:\d{2} [AP]M$/.test(t)) throw say_('Write ' + what + ' like this: 2027-01-04 8:00 PM');
  return Utilities.parseDate(t, zone_(), STAMP);
}

function isLocked_(st) { return !!st.lockAt && Date.now() >= st.lockAt.getTime(); }

function sheet_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw say_('The ' + name + ' tab is missing. Run setup in Apps Script.');
  return sh;
}

function say_(text) { var e = new Error(text); e.shown = true; return e; }
function message_(err) {
  if (err && err.shown) return err.message;
  console.error(err);
  return 'The sheet had a problem. Try again in a minute.';
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
