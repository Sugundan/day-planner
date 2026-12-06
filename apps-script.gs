/**
 * Planner → Google Sheets receiver
 *
 * SETUP (one time, ~3 minutes):
 * 1. Open your Google Sheet (or create a new one at sheets.new)
 * 2. Menu: Extensions → Apps Script
 * 3. Delete any code there and paste this entire file
 * 4. Click Deploy → New deployment
 *    - Click the gear icon → select "Web app"
 *    - Description: Planner
 *    - Execute as: Me
 *    - Who has access: Anyone        ← important!
 * 5. Click Deploy → Authorize (choose your Google account,
 *    click "Advanced" → "Go to ... (unsafe)" → Allow)
 * 6. Copy the Web app URL (ends in /exec)
 * 7. Paste that URL into the Planner app's
 *    "Apps Script URL" field → tap "Save today's data"
 *
 * 8. PROTECT IT: set ACCESS_KEY below to a long secret phrase (20+ characters),
 *    then type the same phrase in the app: Settings → Sheet → Access key.
 *    Without a key, anyone who learns the URL can read or overwrite your data.
 *
 * Done! The URL is remembered, so future saves are one click.
 *
 * PLANNER EMAILS (new): your planner data arrives as CSV files, ready to give to an AI.
 *   - Every SUNDAY around 5 am: this week's Monday–Saturday (so you can plan the new week on Sunday).
 *   - On the LAST DAY OF EACH MONTH around 5 am: the whole month.
 *  a. Project Settings (gear icon, left) → Time zone → set your own (e.g. India Standard Time), so "5 am" means your 5 am.
 *  b. In the editor pick the function  setupWeeklyEmail  in the toolbar and click Run. Google asks permission to send
 *     email as you and to run on a schedule: allow it. Run it again whenever you paste a newer version of this file.
 *  c. Deploy → Manage deployments → pencil (Edit) → Version: New version → Deploy. The URL stays the same.
 *  d. In the app: Settings → Planner emails → "Email this week now" to test it.
 *  The emails go to your own Google account. To send them somewhere else, put an address in WEEKLY_EMAIL below.
 *  Google runs time triggers "around" the hour, so each arrives some time between 5:00 and 6:00.
 *
 * CALENDAR (new): the planner can show your Google Calendar meetings as fixed blocks in your day.
 *  a. In the editor pick the function  authorizeCalendar  and click Run, then allow access to your calendar (Google only offers this service with full calendar
 *     access, but this script only ever READS events; it never creates, changes or deletes anything).
 *  b. Deploy → Manage deployments → Edit → New version → Deploy.
 *  c. In the app: Settings → Google Calendar → turn on "Show my calendar meetings".
 *
 * UPDATING FROM AN OLDER VERSION (needed for the daily backup):
 * paste this whole file over the old code, then
 * Deploy → Manage deployments → pencil (Edit) → Version: New version → Deploy.
 * The URL stays the same.
 */

var ACCESS_KEY = '';   // <-- put your secret phrase between the quotes
var WEEKLY_EMAIL = '';   // optional: leave empty to email your own Google account
var FEED_TAB = 'Weekly Feed';

function authed_(k) { return !ACCESS_KEY || String(k || '') === ACCESS_KEY; }

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    if (!authed_(data.key)) return out('error: wrong access key');
    if (data.action === 'weeklyFeed') return out(saveFeed_(data.rows));
    if (data.action === 'calendar') return out(calendarEvents_(data.from, data.to));
    if (data.action === 'emailWeek') return out(emailRange_('week', data.from, data.to));
    if (data.action === 'emailMonth') return out(emailRange_('month', data.from, data.to));
    var tabName = String(data.tabName || 'Daily Log');
    if (!/^[\w \-().]{1,60}$/.test(tabName)) return out('error: bad tab name');
    var rows = Array.isArray(data.rows) ? data.rows : [];
    if (rows.length > 20000) return out('error: too many rows');
    rows = rows.map(function (r) {
      return (Array.isArray(r) ? r : []).slice(0, 30).map(function (c) {
        return typeof c === 'string' ? c.slice(0, 50000) : c;
      });
    });
    // never wipe a tab with an (almost) empty payload
    if (data.replace === true && rows.length < 2) return out('error: refusing to replace with empty data');

    // Always write to the sheet this script is attached to
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(tabName);

    // overwrite = true: the app sends the complete, current data for this tab, so start it empty (no duplicates)
    if (data.overwrite === true) {
      if (rows.length < 2) return out('error: refusing to overwrite with empty data');
      if (sheet) sheet.clear();
    }

    // replace = true is used by the daily backup: keep the previous copy
    // as "<tab> (previous)", then start the tab fresh.
    if (data.replace === true && rows.length > 0) {
      if (sheet && sheet.getLastRow() > 0) {
        var oldPrev = ss.getSheetByName(tabName + ' (previous)');
        if (oldPrev) ss.deleteSheet(oldPrev);
        var copy = sheet.copyTo(ss);
        copy.setName(tabName + ' (previous)');
        sheet.clear();
      }
    }

    // Create the tab if it doesn't exist yet
    if (!sheet) {
      sheet = ss.insertSheet(tabName);
    }

    if (rows.length === 0) {
      return out('error: no rows received');
    }

    // First row from the app is the header — only write it once
    var header = rows[0];
    var dataRows = rows.slice(1);
    // If the columns changed since this tab was last written (new app version), keep the old
    // tab as "<name> (old columns)" and start a fresh one, so rows never sit under wrong headers.
    if (sheet.getLastRow() > 0) {
      var oldHdr = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0]
        .map(String).filter(function (x, i, arr) { return x !== '' || i < header.length; });
      var same = oldHdr.length >= header.length;
      for (var i = 0; same && i < header.length; i++) if (String(oldHdr[i]) !== String(header[i])) same = false;
      if (!same) {
        var oldName = tabName + ' (old columns)';
        var oldCopy = ss.getSheetByName(oldName);
        if (oldCopy) ss.deleteSheet(oldCopy);
        sheet.copyTo(ss).setName(oldName);
        sheet.clear();
      }
    }
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(header);
      sheet.getRange(1, 1, 1, header.length).setFontWeight('bold');
      sheet.setFrozenRows(1);
    }

    // Append all data rows in one batch (fast)
    if (dataRows.length > 0) {
      sheet
        .getRange(sheet.getLastRow() + 1, 1, dataRows.length, header.length)
        .setValues(dataRows.map(function (r) {
          // pad/trim each row to header length
          var row = r.slice(0, header.length);
          while (row.length < header.length) row.push('');
          return row;
        }));
    }

    return out('success: ' + dataRows.length + ' rows saved');
  } catch (err) {
    return out('error: ' + err.message);
  }
}

// GET: with no parameters it just says it is running (the app checks for "receiver v2").
// ?action=read&tab=NAME returns that tab's rows as JSON (used by "Restore from backup").
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action === 'read') {
    if (!authed_(p.key)) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'wrong access key' }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    try {
      var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(p.tab || '');
      var rows = sh && sh.getLastRow() > 0 ? sh.getDataRange().getValues() : [];
      return ContentService.createTextOutput(JSON.stringify({ ok: true, rows: rows }))
        .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err.message) }))
        .setMimeType(ContentService.MimeType.JSON);
    }
  }
  return out('Planner receiver v2 is running. (weekly email v1) (calendar v1) (overwrite v1) ' + (ACCESS_KEY ? '(access key required)' : 'WARNING: no access key set.'));
}

function out(msg) {
  return ContentService.createTextOutput(msg).setMimeType(
    ContentService.MimeType.TEXT
  );
}


// ───────────────────────── Weekly email ─────────────────────────

// The app keeps the last 3 weeks in the "Weekly Feed" tab: one row per data row, as  Section | From | To | Row (JSON)
function saveFeed_(rows) {
  if (!Array.isArray(rows) || rows.length < 7 || rows.length > 20000) return 'error: bad weekly data';
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var clean = rows.map(function (r) {
      r = Array.isArray(r) ? r : [];
      return [String(r[0] || '').slice(0, 20), String(r[1] || '').slice(0, 10), String(r[2] || '').slice(0, 10), String(r[3] || '').slice(0, 49000)];
    });
    var hasDay = clean.some(function (r) { return r[0] === 'summary' && r[1]; });
    if (!hasDay) return 'error: refusing to replace the weekly data with an empty week';
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(FEED_TAB) || ss.insertSheet(FEED_TAB);
    var all = [['Section', 'From', 'To', 'Row (JSON) - written by the app, do not edit']].concat(clean);
    sh.clearContents();
    sh.getRange(1, 1, all.length, 4).setNumberFormat('@').setValues(all);
    sh.getRange(1, 1, 1, 4).setFontWeight('bold');
    sh.setFrozenRows(1);
    return 'success: ' + clean.length + ' rows saved';
  } catch (err) {
    return 'error: ' + err.message;
  } finally {
    lock.releaseLock();
  }
}

function dayText_(v, tz) {
  return v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v || '');
}

// This week's Monday–Saturday. On a Sunday that is the week that just ended (so you can plan the next one).
function weekRange_() {
  var tz = Session.getScriptTimeZone(), now = new Date();
  var dow = Number(Utilities.formatDate(now, tz, 'u'));   // 1 = Monday … 7 = Sunday
  var mon = dow === 7 ? new Date(now.getTime() - 6 * 86400000) : new Date(now.getTime() - (dow - 1) * 86400000);
  return {
    from: Utilities.formatDate(mon, tz, 'yyyy-MM-dd'),
    to: Utilities.formatDate(new Date(mon.getTime() + 5 * 86400000), tz, 'yyyy-MM-dd')
  };
}

// The calendar month that today is in: 1st to last day
function monthRange_() {
  var tz = Session.getScriptTimeZone(), now = new Date();
  var y = Number(Utilities.formatDate(now, tz, 'yyyy')), m = Number(Utilities.formatDate(now, tz, 'M'));
  var last = new Date(y, m, 0).getDate();
  var pad = function (n) { return (n < 10 ? '0' : '') + n; };
  return { from: y + '-' + pad(m) + '-01', to: y + '-' + pad(m) + '-' + pad(last) };
}

function csvCell_(v) {
  var t = (v === null || v === undefined) ? '' : String(v);
  return /[",\r\n]/.test(t) ? '"' + t.replace(/"/g, '""') + '"' : t;
}
function csv_(hdr, rows) {
  var lines = [hdr].concat(rows).map(function (r) { return r.map(csvCell_).join(','); });
  return '\ufeff' + lines.join('\r\n') + '\r\n';
}

// kind: 'week' (Mon–Sat) or 'month'. from / to (yyyy-MM-dd) are optional; without them the current week / month is used.
function emailRange_(kind, from, to) {
  var tz = Session.getScriptTimeZone();
  var ok = /^\d{4}-\d{2}-\d{2}$/;
  var range = (ok.test(from || '') && ok.test(to || '') && from <= to) ? { from: from, to: to } : (kind === 'month' ? monthRange_() : weekRange_());
  var props = PropertiesService.getScriptProperties();
  var lastKey = 'lastMail_' + kind, last = Number(props.getProperty(lastKey)) || 0;
  if (Date.now() - last < 30000) return 'error: an email was just sent, wait a moment';

  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(FEED_TAB);
  if (!sh || sh.getLastRow() < 2) return 'error: no planner data in the sheet yet. Open the planner app once so it can send it.';
  var vals = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues();

  var hdr = {}, data = {}, asOf = '';
  vals.forEach(function (r) {
    var sec = String(r[0]), f = dayText_(r[1], tz), t = dayText_(r[2], tz), j;
    try { j = JSON.parse(String(r[3])); } catch (e) { return; }
    if (sec === 'meta') { asOf = j && j.at ? j.at : ''; return; }
    if (!f) { hdr[sec] = j; return; }
    if (f <= range.to && t >= range.from) (data[sec] = data[sec] || []).push(j);
  });
  if (!data.summary || !data.summary.length) return 'error: no data for ' + range.from + ' to ' + range.to;

  var base = 'planner_' + kind + '_' + range.from + '_to_' + range.to + '_';
  var files = [
    ['summary', 'days.csv', 'one row per day: times, slots done, intentions, summaries'],
    ['review', 'intentions_and_reviews.csv', 'every intention with Achieved / Partly / Missed, comments, other things done, energy notes'],
    ['habits', 'habits.csv', 'one row per habit per day, with streak'],
    ['slots', 'time_slots.csv', 'planned vs done text for each time slot used'],
    ['goals', 'goals.csv', 'week / month / year goals that overlap this period']
  ];
  var attachments = [], listing = [];
  files.forEach(function (f) {
    var rows = data[f[0]];
    if (!rows || !rows.length || !hdr[f[0]]) return;
    attachments.push(Utilities.newBlob(csv_(hdr[f[0]], rows), 'text/csv', base + f[1]));
    listing.push('- ' + f[1] + ': ' + f[2]);
  });

  // quick numbers for the email body
  var line = function (cat) {
    var n = { t: 0, Achieved: 0, Partly: 0, Missed: 0, Closed: 0 };
    (data.review || []).forEach(function (r) {
      if (r[1] === cat && r[2] === 'Intention') { n.t++; if (n[r[4]] !== undefined) n[r[4]]++; }
    });
    return cat + ' intentions: ' + n.t + ' set · ' + n.Achieved + ' achieved · ' + n.Partly + ' partly · ' + n.Missed + ' missed · ' + n.Closed + ' closed · ' + (n.t - n.Achieved - n.Partly - n.Missed - n.Closed) + ' not marked';
  };
  var tn = 0, ta = 0;
  (data.review || []).forEach(function (r) { if (r[2] === 'Intention' && r[6] === 'Top 3') { tn++; if (r[4] === 'Achieved') ta++; } });
  var topLine = tn ? 'Top 3 intentions: ' + ta + ' of ' + tn + ' achieved' : '';
  var hd = 0, hn = 0;
  (data.habits || []).forEach(function (r) { if (r[6] === 'Skipped' || r[6] === 'Open') return; hn++; if (r[6] === 'Done') hd++; });
  var sw = [0, 0, 0, 0];
  data.summary.forEach(function (r) { for (var i = 0; i < 4; i++) sw[i] += Number(r[7 + i]) || 0; });

  var fmt = function (d) { return Utilities.formatDate(new Date(d + 'T12:00:00'), tz, 'EEE d MMM yyyy'); };
  var nDays = Math.round((new Date(range.to + 'T12:00:00') - new Date(range.from + 'T12:00:00')) / 86400000) + 1;
  var ask = kind === 'month'
    ? '"Review my month: what I achieved, what kept slipping and why, habit consistency, work and life balance, energy patterns, and the 3 biggest changes to make next month."'
    : '"Review my week (Mon–Sat): what I achieved, what slipped and why, how work and life balanced. Then help me plan next week: what to carry forward and the top 3 priorities for Work and for Life."';
  var body = [
    'Planner & Diary data for ' + fmt(range.from) + ' to ' + fmt(range.to),
    asOf ? '(data last sent from the app: ' + Utilities.formatDate(new Date(asOf), tz, 'EEE d MMM, h:mm a') + ')' : '',
    '',
    line('Work'),
    line('Life'),
    topLine,
    'Habits: ' + hd + ' of ' + hn + ' done',
    'Time slots: Work ' + sw[0] + ' of ' + sw[1] + ' done · Life ' + sw[2] + ' of ' + sw[3] + ' done',
    'Days with data: ' + data.summary.length + ' of ' + nDays,
    '',
    'Attached CSV files:'
  ].concat(listing).concat([
    '',
    'To analyse: attach these files to an AI chat and ask, for example:',
    ask
  ]).join('\n');

  var subject = kind === 'month'
    ? 'Planner & Diary monthly data · ' + Utilities.formatDate(new Date(range.from + 'T12:00:00'), tz, 'MMMM yyyy')
    : 'Planner & Diary weekly data · ' + fmt(range.from) + ' – ' + fmt(range.to);
  MailApp.sendEmail({ to: WEEKLY_EMAIL || Session.getEffectiveUser().getEmail(), subject: subject, body: body, attachments: attachments });
  props.setProperty(lastKey, String(Date.now()));
  return 'success: sent';
}

function mailFailed_(what, r) {
  MailApp.sendEmail(WEEKLY_EMAIL || Session.getEffectiveUser().getEmail(), 'Planner & Diary ' + what + ' email did not send',
    r + '\n\nOpen the planner app once and use Settings → Planner emails → Email now.');
}

// Runs every Sunday from the trigger created by setupWeeklyEmail: this week's Monday–Saturday
function sendWeeklyEmail() {
  var r = emailRange_('week');
  if (r.indexOf('success') !== 0) mailFailed_('weekly', r);
}

// Runs every day at 5 am from the trigger; only sends when today is the last day of the month
function sendMonthlyEmail() {
  var tz = Session.getScriptTimeZone();
  var tomorrow = new Date(Date.now() + 86400000);
  if (Utilities.formatDate(tomorrow, tz, 'd') !== '1') return;
  var r = emailRange_('month');
  if (r.indexOf('success') !== 0) mailFailed_('monthly', r);
}

// Run this from the editor (see the setup notes at the top); run it again after pasting a newer version
function setupWeeklyEmail() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    var h = t.getHandlerFunction();
    if (h === 'sendWeeklyEmail' || h === 'sendMonthlyEmail') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendWeeklyEmail').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(5).create();
  ScriptApp.newTrigger('sendMonthlyEmail').timeBased().everyDays(1).atHour(5).create();
  Logger.log('Done: weekly email every Sunday and monthly email on the last day of each month, around 5 am (' + Session.getScriptTimeZone() + ').');
}


// ───────────────────────── Google Calendar (read only) ─────────────────────────

// Events of your main calendar from `from` to `to` (yyyy-MM-dd, at most 31 days). Declined events are left out.
function calendarEvents_(from, to) {
  var ok = /^\d{4}-\d{2}-\d{2}$/;
  if (!ok.test(from || '')) return 'error: bad date';
  if (!ok.test(to || '') || to < from) to = from;
  var tz = Session.getScriptTimeZone();
  var start = new Date(from + 'T00:00:00'), end = new Date(to + 'T23:59:59');
  if (end - start > 31 * 86400000) return 'error: range too long';
  var list = CalendarApp.getDefaultCalendar().getEvents(start, end), res = [];
  list.forEach(function (e) {
    var st = e.getMyStatus();
    if (st === CalendarApp.GuestStatus.NO) return;
    var ad = e.isAllDayEvent(), s = e.getStartTime(), en = e.getEndTime();
    res.push({
      t: String(e.getTitle() || '(no title)').slice(0, 80),
      d: Utilities.formatDate(s, tz, 'yyyy-MM-dd'),
      ed: Utilities.formatDate(ad ? new Date(en.getTime() - 1000) : en, tz, 'yyyy-MM-dd'),
      s: ad ? '' : Utilities.formatDate(s, tz, 'HH:mm'),
      e: ad ? '' : Utilities.formatDate(en, tz, 'HH:mm'),
      ad: ad
    });
  });
  return JSON.stringify({ ok: 1, events: res });
}

// Run this ONCE from the editor so Google asks you to allow calendar access
function authorizeCalendar() {
  Logger.log('Calendar access OK: ' + CalendarApp.getDefaultCalendar().getName());
}
