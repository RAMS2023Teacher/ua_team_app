/**
 * Unified Arts team app: shared core and Student of the Week / Month.
 *
 * Lives inside the team's Google Sheet (Extensions > Apps Script).
 * The sheet stays the source of truth: the app reads and writes the SOTW and
 * SOTM tabs, and keeps its own Teachers / Settings tabs beside them.
 * Meetings, tasks, student concerns, contacts and documents are in Team.gs.
 *
 * First-time setup: run setup() once, then Deploy > New deployment > Web app.
 * See README.md.
 */

var TAB = {
  SOTW: 'SOTW',
  SOTM: 'SOTM',
  TEACHERS: 'Teachers',
  SETTINGS: 'Settings',
  STUDENTS: 'Students',
  PAST: 'Past Nominees'
};

// Column positions in the SOTW and SOTM tabs (1-based).
var COL = { OWNER: 1, STATUS: 2, DUE: 3, GRADE: 4, STUDENT: 5, WRITEUP: 6, SUBMITTED: 7, MONTH: 8 };

var STATUS = { NOT_STARTED: 'Not started', STARTED: 'Started', DONE: 'Completed' };

var MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July',
  'August', 'September', 'October', 'November', 'December'];

var S = {
  EMAILS_ON: 'Emails enabled',
  COORD_NAME: 'Coordinator name',
  COORD_EMAIL: 'Coordinator email',
  DEPT: 'Department name',
  SOTW_DAYS: 'SOTW reminder days',
  SOTM_DAYS: 'SOTM reminder days',
  APP_URL: 'App URL',
  FORM_LINK: 'SOTW form link',
  FORM_TEMPLATE: 'SOTW form pre-filled template',
  SCHOOL_SHEET: 'SOTM school sheet URL',
  YEAR_START: 'School year start',
  MEETING_EMAILS: 'Meeting emails enabled',
  MEETING_DAYS: 'Meeting reminder days',
  MEETING_START: 'Meeting start time',
  MEETING_END: 'Meeting end time',
  MEETING_PLACE: 'Meeting location',
  MEETING_ROOMS: 'Meeting rooms',
  TASK_EMAILS: 'Task emails enabled',
  TASK_DAYS: 'Task reminder days',
  DRIVE_URL: 'Shared Drive folder link',
  ARCHIVE_URL: 'Earlier meeting notes link',
  CALENDAR_ON: 'Add meetings to Google Calendar',
  ICON_URL: 'Tab icon link'
};

// Settings that are switches, and settings that are lists of day counts.
/** The paint-palette icon shown on the browser tab unless the 'Tab icon link' setting says otherwise. */
var DEFAULT_ICON = 'https://raw.githubusercontent.com/RAMS2023Teacher/ua_team_app/main/favicon.png';

var BOOL_SETTINGS = [S.EMAILS_ON, S.MEETING_EMAILS, S.TASK_EMAILS, S.CALENDAR_ON];
var DAY_SETTINGS = [S.SOTW_DAYS, S.SOTM_DAYS, S.MEETING_DAYS, S.TASK_DAYS];

var SETTING_DEFAULTS = [
  [S.EMAILS_ON, false, 'TRUE = the app sends reminder emails every morning. Leave FALSE until the Teachers tab is filled in.'],
  [S.COORD_NAME, '', 'Who the emails come from and who teachers should ask for help.'],
  [S.COORD_EMAIL, '', 'Gets the "everything is in" summary each week.'],
  [S.DEPT, 'Unified Arts', 'Used in emails and Student of the Month write-ups.'],
  [S.SOTW_DAYS, '5, 0', 'Days before the due date to email the teacher. 5 = the Friday before a Wednesday due date, 0 = the morning it is due. Add or remove numbers to send more or fewer.'],
  [S.SOTM_DAYS, '7, 0', 'Same, for Student of the Month.'],
  [S.APP_URL, '', 'The web app link from Deploy > Manage deployments. Used in emails.'],
  [S.FORM_LINK, '', 'The Google Form the weekly nominations are submitted to.'],
  [S.FORM_TEMPLATE, '', 'A pre-filled link from that form with STUDENT, WRITEUP and TEACHER typed in as the answers (see README).'],
  [S.SCHOOL_SHEET, '', 'Link to the school-wide Student of the Month submission sheet.'],
  [S.YEAR_START, '', 'The fall year, e.g. 2026 for 2026-2027.'],
  [S.MEETING_EMAILS, false, 'TRUE = the app emails the team before each meeting.'],
  [S.MEETING_DAYS, '3, 0', 'Days before a meeting to email everyone. 3 = the Friday before a Monday meeting, 0 = that morning.'],
  [S.CALENDAR_ON, false, 'TRUE = each meeting is put on your Google Calendar and everyone on the team is invited. Moving or cancelling a meeting in the app updates the invite.'],
  [S.ICON_URL, '', 'Optional. A link to a .png picture to show on the browser tab instead of the paint palette. Leave blank for the palette.'],
  [S.MEETING_START, '12:15', 'Usual start time, filled in when you add a meeting.'],
  [S.MEETING_END, '12:45', 'Usual end time.'],
  [S.MEETING_PLACE, '', 'Usual room.'],
  [S.MEETING_ROOMS, 'Computer Science, Art, Music, Band, Health, Gym', 'The rooms to choose from when adding a meeting, separated by commas.'],
  [S.TASK_EMAILS, false, 'TRUE = the app emails people about their tasks: once when a task is new, then on the reminder days.'],
  [S.TASK_DAYS, '2, 0', 'Days before a task is due to remind whoever still has it open. Overdue tasks are also nudged the next day and every Monday.'],
  [S.DRIVE_URL, '', 'Link to the team\'s shared Google Drive folder. The Documents page lists and searches what is inside.'],
  [S.ARCHIVE_URL, '', 'Link to the Google Doc with meeting notes from before this app.']
];

/* ------------------------------------------------------------------ */
/* Menu and setup                                                      */
/* ------------------------------------------------------------------ */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('UA Team')
    .addItem('Set up / repair', 'setup')
    .addItem('Send me a test email', 'menuTestEmail')
    .addItem("Send today's reminders now", 'menuRunNow')
    .addToUi();
}

function menuTestEmail() { toast_(sendTestEmail_(SpreadsheetApp.getActiveSpreadsheet())); }
function menuRunNow() { toast_(runAll_(true)); }

function toast_(msg) {
  try { SpreadsheetApp.getActiveSpreadsheet().toast(msg, 'UA Team', 8); } catch (e) { Logger.log(msg); }
}

/** Creates the helper tabs, fills gaps in the SOTM tab and installs the morning trigger. Safe to re-run. */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var me = Session.getEffectiveUser().getEmail();

  // Teachers
  var t = ss.getSheetByName(TAB.TEACHERS);
  if (!t) {
    t = ss.insertSheet(TAB.TEACHERS);
    t.getRange(1, 1, 1, 5).setValues([['Name', 'Email', 'Role', 'Active', 'Subject']]).setFontWeight('bold');
    var names = ownerNames_(ss);
    var adminIdx = guessOwnRow_(names, me);
    var rows = names.map(function (n, i) {
      return [n, i === adminIdx ? me : '', i === adminIdx ? 'Admin' : 'Teacher', true];
    });
    if (adminIdx < 0) rows.push(['', me, 'Admin', true]);
    if (rows.length) t.getRange(2, 1, rows.length, 4).setValues(rows);
    t.setFrozenRows(1);
    t.setColumnWidth(1, 180); t.setColumnWidth(2, 260);
  } else if (!t.getRange(1, 5).getValue()) {
    t.getRange(1, 5).setValue('Subject').setFontWeight('bold');
  }

  // Settings
  var s = ss.getSheetByName(TAB.SETTINGS);
  if (!s) {
    s = ss.insertSheet(TAB.SETTINGS);
    s.getRange(1, 1, 1, 3).setValues([['Setting', 'Value', 'What it does']]).setFontWeight('bold');
    s.setFrozenRows(1);
    s.setColumnWidth(1, 230); s.setColumnWidth(2, 320); s.setColumnWidth(3, 600);
  }
  var have = {};
  var sLast = s.getLastRow();
  if (sLast > 1) s.getRange(2, 1, sLast - 1, 1).getValues().forEach(function (r) { have[String(r[0]).trim()] = true; });
  var yearStart = inferYearStart_(ss);
  SETTING_DEFAULTS.forEach(function (d) {
    if (have[d[0]]) return;
    var v = d[1];
    if (d[0] === S.COORD_EMAIL) v = me;
    if (d[0] === S.YEAR_START) v = yearStart;
    if (d[0] === S.COORD_NAME) {
      var all = ownerNames_(ss); var gi = guessOwnRow_(all, me);
      v = gi >= 0 ? all[gi] : '';
    }
    writeSetting_(s, s.getLastRow() + 1, d[0], v, d[2]);
  });
  repairReminderDays_(s);

  // Optional helper tabs
  if (!ss.getSheetByName(TAB.STUDENTS)) {
    var st = ss.insertSheet(TAB.STUDENTS);
    st.getRange(1, 1, 1, 3).setValues([['Grade 6', 'Grade 7', 'Grade 8']]).setFontWeight('bold');
    st.getRange(1, 5).setValue('One column per grade. The app suggests these names as teachers type, and adds any new student a teacher submits.');
    st.setFrozenRows(1);
  }
  if (!ss.getSheetByName(TAB.PAST)) {
    var p = ss.insertSheet(TAB.PAST);
    p.getRange(1, 1, 1, 2).setValues([['Student Name', 'Note']]).setFontWeight('bold');
    p.getRange(1, 4).setValue('Optional. Paste earlier winners here (e.g. last year) and the app will flag them too. Note example: "SOTW 2025-26".');
    p.setFrozenRows(1);
  }

  // Extra columns on the nomination tabs
  [TAB.SOTW, TAB.SOTM].forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) return;
    if (typeof sh.getRange(1, COL.OWNER).getValue() !== 'string' || !sh.getRange(1, COL.OWNER).getValue()) {
      sh.getRange(1, COL.OWNER).setValue('Owner');
    }
    if (!sh.getRange(1, COL.SUBMITTED).getValue()) sh.getRange(1, COL.SUBMITTED).setValue('Submitted');
  });
  fillSotmGaps_(ss, yearStart);

  teamSetup_(ss);

  ensureTrigger_();
  var msg = 'Setup finished. Next: add each teacher\'s email in the Teachers tab, then Deploy > New deployment > Web app.';
  toast_(msg);
  return msg;
}

/** Unique owner names from the SOTW then SOTM tab, in the order they first appear. */
function ownerNames_(ss) {
  var seen = {}, out = [];
  [TAB.SOTW, TAB.SOTM].forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return;
    sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) {
      var n = String(r[0] || '').trim();
      if (n && isNaN(Number(n)) && !seen[n.toLowerCase()]) { seen[n.toLowerCase()] = true; out.push(n); }
    });
  });
  return out;
}

/** Which name belongs to this email? Matches on last name appearing in the address. */
function guessOwnRow_(names, email) {
  var local = String(email || '').split('@')[0].toLowerCase().replace(/[^a-z]/g, '');
  for (var i = 0; i < names.length; i++) {
    var parts = names[i].toLowerCase().split(/\s+/);
    var lastName = parts[parts.length - 1].replace(/[^a-z]/g, '');
    if (lastName.length > 2 && local.indexOf(lastName) >= 0) return i;
  }
  return -1;
}

function inferYearStart_(ss) {
  var sh = ss.getSheetByName(TAB.SOTW);
  if (sh && sh.getLastRow() > 1) {
    var vals = sh.getRange(2, COL.DUE, sh.getLastRow() - 1, 1).getValues();
    for (var i = 0; i < vals.length; i++) {
      if (vals[i][0] instanceof Date) {
        var d = vals[i][0];
        return d.getMonth() >= 6 ? d.getFullYear() : d.getFullYear() - 1;
      }
    }
  }
  var now = new Date();
  return now.getMonth() >= 6 ? now.getFullYear() : now.getFullYear() - 1;
}

/**
 * The SOTM tab is three rows a month (grades 6, 7, 8), September to June.
 * Fills in any blank grade, award month and due date for those thirty rows.
 */
function fillSotmGaps_(ss, yearStart) {
  var sh = ss.getSheetByName(TAB.SOTM);
  if (!sh) return;
  if (!sh.getRange(1, COL.MONTH).getValue()) sh.getRange(1, COL.MONTH).setValue('Award month');
  var n = Math.min(30, Math.max(0, sh.getLastRow() - 1));
  if (!n) return;
  var vals = sh.getRange(2, 1, n, COL.MONTH).getValues();
  vals.forEach(function (r, i) {
    if (!String(r[COL.OWNER - 1] || '').trim()) return;
    var row = i + 2;
    var m = sotmMonthForIndex_(i, yearStart);
    if (r[COL.GRADE - 1] === '' || r[COL.GRADE - 1] === null) sh.getRange(row, COL.GRADE).setValue(6 + (i % 3));
    if (!r[COL.MONTH - 1]) sh.getRange(row, COL.MONTH).setValue(m.name + ' ' + m.year);
    if (!r[COL.DUE - 1]) sh.getRange(row, COL.DUE).setValue(defaultSotmDue_(m)).setNumberFormat('M/d/yyyy');
  });
}

/** Row position -> award month. Rows 0-2 are September, 3-5 October, and so on. */
function sotmMonthForIndex_(i, yearStart) {
  var k = Math.floor(i / 3);            // 0 = September
  var monthIdx = (8 + k) % 12;
  return { name: MONTHS[monthIdx], index: monthIdx, year: monthIdx >= 8 ? yearStart : yearStart + 1 };
}

/** First weekday of the following month (after the break for December); for June, the second Wednesday of June. */
function defaultSotmDue_(m) {
  var d;
  if (m.index === 5) {
    d = new Date(m.year, 5, 1);
    while (d.getDay() !== 3) d.setDate(d.getDate() + 1);
    d.setDate(d.getDate() + 7);
    return d;
  }
  // December's pick is due after the winter break, so start looking from January 4.
  d = new Date(m.index === 11 ? m.year + 1 : m.year, (m.index + 1) % 12, m.index === 11 ? 4 : 1);
  while (d.getDay() === 0 || d.getDay() === 6) d.setDate(d.getDate() + 1);
  return d;
}

/**
 * Writes one row of the Settings tab. Text values are stored as plain text,
 * because Sheets otherwise reads a value like "5, 0" as a date.
 */
function writeSetting_(sh, row, key, value, help) {
  sh.getRange(row, 1).setValue(key);
  var cell = sh.getRange(row, 2);
  if (typeof value === 'string') cell.setNumberFormat('@');
  cell.setValue(value);
  if (help !== null && help !== undefined) sh.getRange(row, 3).setValue(help);
}

/** Puts the reminder-day settings back to their defaults if Sheets turned them into dates. */
function repairReminderDays_(sh) {
  if (sh.getLastRow() < 2) return;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r, i) {
    var key = String(r[0]).trim();
    if (DAY_SETTINGS.indexOf(key) >= 0 && r[1] instanceof Date) {
      writeSetting_(sh, i + 2, key, settingDefault_(key), null);
    }
  });
}

function settingDefault_(key) {
  for (var i = 0; i < SETTING_DEFAULTS.length; i++) if (SETTING_DEFAULTS[i][0] === key) return SETTING_DEFAULTS[i][1];
  return '';
}

function ensureTrigger_() {
  var has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'dailyJob'; });
  if (!has) ScriptApp.newTrigger('dailyJob').timeBased().everyDays(1).atHour(7).create();
  return true;
}

function hasTrigger_() {
  try {
    return ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'dailyJob'; });
  } catch (e) { return false; }
}

/* ------------------------------------------------------------------ */
/* Small pure helpers                                                  */
/* ------------------------------------------------------------------ */

function norm_(s) { return String(s === null || s === undefined ? '' : s).trim().toLowerCase().replace(/\s+/g, ' '); }

function tz_() { return Session.getScriptTimeZone() || 'America/New_York'; }

function todayYmd_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'); }

function pad2_(n) { return (n < 10 ? '0' : '') + n; }

function dayNum_(ymd) {
  var p = ymd.split('-');
  return Math.round(Date.UTC(Number(p[0]), Number(p[1]) - 1, Number(p[2])) / 86400000);
}

function daysUntil_(ymd, today) { return dayNum_(ymd) - dayNum_(today); }

/** "Wed, Dec 9" */
function prettyDate_(ymd) {
  var p = ymd.split('-');
  var d = new Date(Date.UTC(Number(p[0]), Number(p[1]) - 1, Number(p[2])));
  var dow = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'][d.getUTCDay()];
  return dow + ', ' + MONTHS[d.getUTCMonth()] + ' ' + d.getUTCDate();
}

/**
 * Due dates in the sheet are real dates on the SOTW tab but hand-typed text
 * ("Oct 2nd", "12/1") on the SOTM tab. Returns yyyy-MM-dd, or '' if unreadable.
 */
function parseDue_(v, yearStart) {
  if (v instanceof Date) return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  var s = String(v === null || v === undefined ? '' : v).trim();
  if (!s) return '';
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return m[1] + '-' + pad2_(Number(m[2])) + '-' + pad2_(Number(m[3]));
  var month = -1, day = 0, year = 0;
  m = s.match(/^(\d{1,2})\/(\d{1,2})(?:\/(\d{2,4}))?/);
  if (m) {
    month = Number(m[1]) - 1; day = Number(m[2]);
    if (m[3]) year = Number(m[3]) < 100 ? 2000 + Number(m[3]) : Number(m[3]);
  } else {
    m = s.match(/^([A-Za-z]{3,9})\.?\s+(\d{1,2})(?:st|nd|rd|th)?(?:,?\s+(\d{4}))?/);
    if (!m) return '';
    var key = m[1].toLowerCase().slice(0, 3);
    for (var i = 0; i < 12; i++) if (MONTHS[i].toLowerCase().slice(0, 3) === key) month = i;
    day = Number(m[2]);
    if (m[3]) year = Number(m[3]);
  }
  if (month < 0 || month > 11 || day < 1 || day > 31) return '';
  if (!year) {
    var ys = Number(yearStart) || new Date().getFullYear();
    year = month >= 6 ? ys : ys + 1;
  }
  return year + '-' + pad2_(month + 1) + '-' + pad2_(day);
}

/** Award month for a SOTM row: the Award month column if filled, else worked out from the due date. */
function awardMonth_(monthCell, dueYmd) {
  var s = String(monthCell || '').trim();
  if (monthCell instanceof Date) {
    return { name: MONTHS[monthCell.getMonth()], year: monthCell.getFullYear() };
  }
  var m = s.match(/^([A-Za-z]{3,9})\.?(?:\s+(\d{4}))?/);
  if (m) {
    for (var i = 0; i < 12; i++) {
      if (MONTHS[i].toLowerCase().slice(0, 3) === m[1].toLowerCase().slice(0, 3)) {
        var y = m[2] ? Number(m[2]) : 0;
        if (!y && dueYmd) {
          var dy = Number(dueYmd.slice(0, 4)), dm = Number(dueYmd.slice(5, 7)) - 1;
          y = i > dm ? dy - 1 : dy;
        }
        return { name: MONTHS[i], year: y };
      }
    }
  }
  if (!dueYmd) return null;
  var p = dueYmd.split('-');
  var yy = Number(p[0]), mm = Number(p[1]) - 1, dd = Number(p[2]);
  if (dd <= 15) { mm -= 1; if (mm < 0) { mm = 11; yy -= 1; } }
  return { name: MONTHS[mm], year: yy };
}

function parseDays_(v, fallback) {
  var out = String(v === null || v === undefined ? '' : v).split(/[,\s]+/)
    .filter(function (x) { return x !== '' && !isNaN(Number(x)); })
    .map(function (x) { return Math.round(Number(x)); });
  return out.length ? out : fallback;
}

function isTrue_(v) { return v === true || /^(true|yes|on|1)$/i.test(String(v).trim()); }

function esc_(s) {
  return String(s === null || s === undefined ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/**
 * Turns a pre-filled Google Form link into one for a specific nomination.
 * The template is made with the form's "Get pre-filled link" using the words
 * STUDENT, WRITEUP, TEACHER (and GRADE, if grade is a typed answer) as answers.
 * If grade is a multiple-choice question, pick the 6th grade option in the
 * template and the 6 is swapped for the right grade.
 */
function buildFormUrl_(template, d) {
  var tpl = String(template || '').trim();
  if (!tpl) return '';
  var qi = tpl.indexOf('?');
  if (qi < 0) return tpl;
  var base = tpl.slice(0, qi);
  var parts = tpl.slice(qi + 1).split('&');
  var map = { STUDENT: d.student, WRITEUP: d.writeup, TEACHER: d.owner, GRADE: String(d.grade) };
  var gradeDone = false;
  var decoded = parts.map(function (p) {
    var eq = p.indexOf('=');
    if (eq < 0) return null;
    var v;
    try { v = decodeURIComponent(p.slice(eq + 1).replace(/\+/g, ' ')); } catch (e) { v = p.slice(eq + 1); }
    return { key: p.slice(0, eq), value: v };
  });
  parts = parts.map(function (p, i) {
    var kv = decoded[i];
    if (!kv) return p;
    var token = kv.value.trim().toUpperCase();
    if (Object.prototype.hasOwnProperty.call(map, token)) {
      if (token === 'GRADE') gradeDone = true;
      return kv.key + '=' + encodeURIComponent(map[token] || '');
    }
    return p;
  });
  if (!gradeDone) {
    for (var i = 0; i < decoded.length; i++) {
      var kv = decoded[i];
      if (!kv || kv.key.indexOf('entry.') !== 0) continue;
      var swapped = swapGrade_(kv.value, d.grade);
      if (swapped !== null) { parts[i] = kv.key + '=' + encodeURIComponent(swapped); break; }
    }
  }
  return base + '?' + parts.join('&');
}

/** "Grade 6" -> "Grade 8", "6th" -> "8th", "Sixth" -> "Eighth". Null if the text is not a sixth-grade label. */
function swapGrade_(value, grade) {
  var g = Number(grade);
  var v = String(value);
  if (/^\D*6\D*$/.test(v)) return v.replace('6', String(g));
  var words = { 6: 'sixth', 7: 'seventh', 8: 'eighth' };
  var m = v.match(/sixth/i);
  if (m && words[g]) {
    var w = words[g];
    if (m[0] === m[0].toUpperCase()) w = w.toUpperCase();
    else if (m[0].charAt(0) === 'S') w = w.charAt(0).toUpperCase() + w.slice(1);
    return v.replace(m[0], w);
  }
  return null;
}

/**
 * In one month tab of the school-wide SOTM sheet, finds the department's row
 * under the right "Grade N" heading. vals = column A..C values. Returns a
 * 0-based index, or -1.
 */
function findDeptRow_(vals, grade, dept) {
  var inGrade = false;
  var want = norm_(dept);
  for (var i = 0; i < vals.length; i++) {
    var a = norm_(vals[i][0]);
    if (!a) continue;
    if (/^(all grades|basis)/.test(a)) { inGrade = false; continue; }
    var g = a.match(/^grade\s*(\d)/);
    if (g) { inGrade = Number(g[1]) === Number(grade); continue; }
    if (inGrade && a === want) return i;
  }
  return -1;
}

/* ------------------------------------------------------------------ */
/* Reading the sheet                                                   */
/* ------------------------------------------------------------------ */

function readSettings_(ss) {
  var out = {};
  SETTING_DEFAULTS.forEach(function (d) { out[d[0]] = d[1]; });
  var sh = ss.getSheetByName(TAB.SETTINGS);
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
      var k = String(r[0] || '').trim();
      if (!k) return;
      // A date here means Sheets mangled a list like "5, 0"; fall back to the default.
      out[k] = DAY_SETTINGS.indexOf(k) >= 0 && r[1] instanceof Date ? settingDefault_(k) : r[1];
    });
  }
  if (!out[S.YEAR_START]) out[S.YEAR_START] = inferYearStart_(ss);
  if (!out[S.DEPT]) out[S.DEPT] = 'Unified Arts';
  return out;
}

function readTeachers_(ss) {
  var sh = ss.getSheetByName(TAB.TEACHERS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().map(function (r, i) {
    return {
      row: i + 2,
      name: String(r[0] || '').trim(),
      email: String(r[1] || '').trim().toLowerCase(),
      role: /admin/i.test(String(r[2])) ? 'Admin' : 'Teacher',
      active: r[3] === '' || r[3] === null ? true : isTrue_(r[3]),
      subject: String(r[4] || '').trim()
    };
  }).filter(function (t) { return t.name || t.email; });
}

function readAssignments_(ss, settings) {
  var out = [];
  [TAB.SOTW, TAB.SOTM].forEach(function (type) {
    var sh = ss.getSheetByName(type);
    if (!sh || sh.getLastRow() < 2) return;
    var vals = sh.getRange(2, 1, sh.getLastRow() - 1, COL.MONTH).getValues();
    vals.forEach(function (r, i) {
      var owner = String(r[COL.OWNER - 1] || '').trim();
      if (!owner) return;
      var due = parseDue_(r[COL.DUE - 1], settings[S.YEAR_START]);
      if (!due) return;                       // unscheduled rows are ignored
      var status = String(r[COL.STATUS - 1] || '').trim() || STATUS.NOT_STARTED;
      var sub = r[COL.SUBMITTED - 1];
      var a = {
        id: type + ':' + (i + 2),
        type: type,
        owner: owner,
        status: status,
        due: due,
        grade: r[COL.GRADE - 1] === '' || r[COL.GRADE - 1] === null ? '' : Number(r[COL.GRADE - 1]) || String(r[COL.GRADE - 1]),
        student: String(r[COL.STUDENT - 1] || '').trim(),
        writeup: String(r[COL.WRITEUP - 1] || '').trim(),
        submitted: sub instanceof Date ? Utilities.formatDate(sub, tz_(), 'yyyy-MM-dd') : String(sub || '').trim()
      };
      if (type === TAB.SOTM) {
        var m = awardMonth_(r[COL.MONTH - 1], due);
        a.month = m ? m.name : '';
        a.monthYear = m ? m.year : '';
      }
      out.push(a);
    });
  });
  return out;
}

/**
 * The Students tab has one column per grade ("Grade 6", "Grade 7", "Grade 8"),
 * with names underneath. Returns { columns: {grade: columnNumber}, list: [{name, grade}] }.
 */
function readStudentTab_(ss) {
  var out = { sheet: ss.getSheetByName(TAB.STUDENTS), columns: {}, list: [], counts: {} };
  var sh = out.sheet;
  if (!sh || sh.getLastRow() < 1) return out;
  var width = Math.max(1, Math.min(sh.getLastColumn(), 12));
  var vals = sh.getRange(1, 1, sh.getLastRow(), width).getValues();
  vals[0].forEach(function (h, c) {
    var m = String(h).match(/^\s*(?:grade\s*)?(\d{1,2})(?:th)?(?:\s*grade)?\s*$/i);
    if (!m || out.columns[m[1]]) return;
    out.columns[m[1]] = c + 1;
    out.counts[m[1]] = 0;
    for (var r = 1; r < vals.length; r++) {
      var name = String(vals[r][c] || '').replace(/\s+/g, ' ').trim();
      if (name) { out.list.push({ name: name, grade: m[1] }); out.counts[m[1]] = r; }
    }
  });
  return out;
}

function readStudents_(ss) { return readStudentTab_(ss).list; }

/** Same child, allowing for a shortened first name (Sam / Samuel) or a missing middle name. */
function sameKid_(a, b) {
  var x = norm_(a).replace(/[^a-z\s-]/g, '').split(' '), y = norm_(b).replace(/[^a-z\s-]/g, '').split(' ');
  if (x.join(' ') === y.join(' ')) return true;
  if (x.length < 2 || y.length < 2 || x[x.length - 1] !== y[y.length - 1]) return false;
  var f = x[0], g = y[0];
  var shorter = f.length <= g.length ? f : g, longer = f.length <= g.length ? g : f;
  return shorter.length >= 3 && longer.indexOf(shorter) === 0;
}

/** Adds a submitted student to their grade's column if nobody like them is there yet. Returns true if added. */
function addStudentIfNew_(ss, name, grade) {
  var g = String(grade === null || grade === undefined ? '' : grade).replace(/\D/g, '');
  if (!g || !name || name.split(' ').length < 2) return false;
  var tab = readStudentTab_(ss);
  if (!tab.sheet) return false;
  var known = tab.list.some(function (s) { return s.grade === g && sameKid_(s.name, name); });
  if (known) return false;
  var col = tab.columns[g];
  if (!col) {
    col = Math.max(0, tab.sheet.getLastRow() ? tab.sheet.getLastColumn() : 0) + 1;
    tab.sheet.getRange(1, col).setValue('Grade ' + g).setFontWeight('bold');
    tab.counts[g] = 0;
  }
  tab.sheet.getRange(tab.counts[g] + 2, col).setValue(name);
  return true;
}

function readList_(ss, tabName) {
  var sh = ss.getSheetByName(tabName);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues()
    .map(function (r) { return { name: String(r[0] || '').trim(), extra: String(r[1] === null ? '' : r[1]).trim() }; })
    .filter(function (r) { return r.name; });
}

/* ------------------------------------------------------------------ */
/* Who is asking                                                       */
/* ------------------------------------------------------------------ */

/** The signed-in person, or null if they are not on the Teachers tab. */
function currentUser_(ss) {
  var email = String(Session.getActiveUser().getEmail() || '').toLowerCase();
  if (!email) return null;
  var ownerEmail = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  var match = readTeachers_(ss).filter(function (t) { return t.active && t.email === email; })[0];
  var isOwner = email === ownerEmail;
  if (!match && !isOwner) return null;
  return {
    email: email,
    name: match ? match.name : 'Admin',
    isAdmin: isOwner || (match && match.role === 'Admin')
  };
}

function requireUser_(ss) {
  var u = currentUser_(ss);
  if (!u) throw new Error('You are not on the team list for this app.');
  return u;
}

function requireAdmin_(ss) {
  var u = requireUser_(ss);
  if (!u.isAdmin) throw new Error('Only the team leader can do that.');
  return u;
}

/* ------------------------------------------------------------------ */
/* Web app                                                             */
/* ------------------------------------------------------------------ */

function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = currentUser_(ss);
  var boot;
  if (user) {
    boot = bootstrap_(ss, user);
  } else {
    var settings = readSettings_(ss);
    boot = {
      denied: true,
      email: String(Session.getActiveUser().getEmail() || ''),
      coordinator: String(settings[S.COORD_NAME] || ''),
      department: String(settings[S.DEPT] || '')
    };
  }
  var t = HtmlService.createTemplateFromFile('Index');
  t.boot = JSON.stringify(boot).replace(/</g, '\\u003c');
  var p = (e && e.parameter) || {};
  var open = { a: String(p.a || ''), m: String(p.m || ''), c: String(p.c || ''), p: String(p.p || '') };
  t.open = JSON.stringify(open).replace(/</g, '\\u003c');
  var settings = readSettings_(ss);
  var out = t.evaluate()
    .setTitle(String(settings[S.DEPT] || 'Unified Arts') + ' Team')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  // The browser-tab icon. Google only accepts a link to a hosted .png or .ico, and a bad link must never stop the app opening.
  var icon = String(settings[S.ICON_URL] || '').trim() || DEFAULT_ICON;
  try { if (/^https:\/\/\S+$/.test(icon)) out.setFaviconUrl(icon); } catch (e) { Logger.log('Tab icon not set: ' + e); }
  return out;
}

function appUrl_(settings) {
  var u = String(settings[S.APP_URL] || '').trim();
  if (u) return u;
  try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; }
}

function bootstrap_(ss, user) {
  var settings = readSettings_(ss);
  var assignments = readAssignments_(ss, settings);
  var boot = {
    me: user,
    today: todayYmd_(),
    department: String(settings[S.DEPT]),
    coordinator: String(settings[S.COORD_NAME] || ''),
    assignments: assignments,
    students: readStudents_(ss),
    past: readList_(ss, TAB.PAST).map(function (r) { return { name: r.name, note: r.extra }; }),
    hasSotw: !!(ss.getSheetByName(TAB.SOTW) || ss.getSheetByName(TAB.SOTM))
  };
  teamBoot_(ss, user, settings, boot);
  if (user.isAdmin) {
    var tpl = settings[S.FORM_TEMPLATE];
    assignments.forEach(function (a) {
      if (a.type === TAB.SOTW && a.student && tpl) a.formUrl = buildFormUrl_(tpl, a);
    });
    boot.teachers = readTeachers_(ss);
    boot.settings = {};
    SETTING_DEFAULTS.forEach(function (d) {
      var v = settings[d[0]];
      boot.settings[d[0]] = BOOL_SETTINGS.indexOf(d[0]) >= 0 ? isTrue_(v) : String(v === null || v === undefined ? '' : v);
    });
    boot.settingHelp = {};
    SETTING_DEFAULTS.forEach(function (d) { boot.settingHelp[d[0]] = d[2]; });
    boot.triggerInstalled = hasTrigger_();
    boot.detectedAppUrl = appUrl_(settings);
    boot.sheetUrl = ss.getUrl();
  }
  return boot;
}

/** Called by the page to refresh. */
function getBootstrap() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return bootstrap_(ss, requireUser_(ss));
}

/** Finds the sheet row for an assignment id and checks it is still the row the page was showing. */
function locate_(ss, id, expect, settings) {
  var m = String(id || '').match(/^(SOTW|SOTM):(\d+)$/);
  if (!m) throw new Error('Unknown assignment.');
  var sh = ss.getSheetByName(m[1]);
  var row = Number(m[2]);
  if (!sh || row < 2 || row > sh.getLastRow()) throw new Error('That row is no longer in the sheet. Reload and try again.');
  var vals = sh.getRange(row, 1, 1, COL.MONTH).getValues()[0];
  var owner = String(vals[COL.OWNER - 1] || '').trim();
  var due = parseDue_(vals[COL.DUE - 1], settings[S.YEAR_START]);
  if (expect && (norm_(expect.owner) !== norm_(owner) || String(expect.due) !== due)) {
    throw new Error('The sheet changed since this page loaded. Reload and try again.');
  }
  return { sheet: sh, row: row, type: m[1], owner: owner, due: due, vals: vals };
}

/** req = { id, expect:{owner,due}, student, writeup, submit } */
function saveNomination(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireUser_(ss);
  var settings = readSettings_(ss);
  var student = String(req.student || '').replace(/\s+/g, ' ').trim();
  var writeup = String(req.writeup || '').trim();
  if (req.submit && (!student || !writeup)) throw new Error('Add both a student name and a write-up before submitting.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  var loc;
  try {
    loc = locate_(ss, req.id, req.expect, settings);
    if (!user.isAdmin && norm_(loc.owner) !== norm_(user.name)) {
      throw new Error('This one is assigned to ' + loc.owner + '.');
    }
    var status = req.submit ? STATUS.DONE : (student || writeup ? STATUS.STARTED : STATUS.NOT_STARTED);
    loc.sheet.getRange(loc.row, COL.STUDENT, 1, 2).setValues([[student, writeup]]);
    loc.sheet.getRange(loc.row, COL.STATUS).setValue(status);
    if (req.submit) addStudentIfNew_(ss, student, loc.vals[COL.GRADE - 1]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  if (req.submit) {
    try { maybeSendDigest_(ss, loc.type, loc.due, false); } catch (e) { Logger.log('Digest failed: ' + e); }
  }
  return { boot: bootstrap_(ss, user), message: req.submit ? 'Submitted. Thank you!' : 'Draft saved.' };
}

/* ------------------------------------------------------------------ */
/* Admin actions                                                       */
/* ------------------------------------------------------------------ */

/** req = { key (existing name, or '' for new), name, email, role, active } */
function adminSaveTeacher(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var name = String(req.name || '').replace(/\s+/g, ' ').trim();
  var email = String(req.email || '').trim().toLowerCase();
  if (!name) throw new Error('A name is required.');
  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('That email address does not look right.');
  var sh = ss.getSheetByName(TAB.TEACHERS);
  if (!sh) throw new Error('Run "Set up / repair" from the UA Team menu first.');
  var teachers = readTeachers_(ss);
  var existing = req.key ? teachers.filter(function (t) { return norm_(t.name) === norm_(req.key); })[0] : null;
  var clash = teachers.filter(function (t) {
    return t !== existing && (norm_(t.name) === norm_(name) || (email && t.email === email));
  })[0];
  if (clash) throw new Error(clash.name + ' is already on the list.');
  var subject = String(req.subject === undefined && existing ? existing.subject : req.subject || '').replace(/\s+/g, ' ').trim();
  var values = [[name, email, /admin/i.test(req.role) ? 'Admin' : 'Teacher', req.active !== false, cell_(subject)]];
  if (existing) sh.getRange(existing.row, 1, 1, 5).setValues(values);
  else sh.appendRow(values[0]);
  return { boot: bootstrap_(ss, user), message: 'Saved ' + name + '.' };
}

function adminRemoveTeacher(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var t = readTeachers_(ss).filter(function (x) { return norm_(x.name) === norm_(name); })[0];
  if (!t) throw new Error('Could not find ' + name + '.');
  if (t.email && t.email === user.email) throw new Error('You cannot remove yourself.');
  ss.getSheetByName(TAB.TEACHERS).deleteRow(t.row);
  return { boot: bootstrap_(ss, user), message: 'Removed ' + t.name + '. Their rows in the schedule are unchanged.' };
}

function adminSaveSettings(values) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var sh = ss.getSheetByName(TAB.SETTINGS);
  if (!sh) throw new Error('Run "Set up / repair" from the UA Team menu first.');
  var rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues() : [];
  var index = {};
  rows.forEach(function (r, i) { index[String(r[0]).trim()] = i + 2; });
  SETTING_DEFAULTS.forEach(function (d) {
    var k = d[0];
    if (!Object.prototype.hasOwnProperty.call(values, k)) return;
    var v = BOOL_SETTINGS.indexOf(k) >= 0 ? isTrue_(values[k]) : cell_(String(values[k]).trim());
    writeSetting_(sh, index[k] || sh.getLastRow() + 1, k, v, index[k] ? null : d[2]);
  });
  if (BOOL_SETTINGS.some(function (k) { return isTrue_(values[k]); })) ensureTrigger_();
  var cal = isTrue_(values[S.CALENDAR_ON]) ? calSyncAll_(ss, readSettings_(ss)) : '';
  return { boot: bootstrap_(ss, user), message: 'Settings saved.' + (cal ? ' ' + cal : '') };
}

/** Sends the reminder for one assignment right now, whatever the schedule says. */
function adminRemind(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var settings = readSettings_(ss);
  var a = readAssignments_(ss, settings).filter(function (x) { return x.id === req.id; })[0];
  if (!a) throw new Error('Could not find that assignment. Reload and try again.');
  var teacher = teacherByName_(readTeachers_(ss), a.owner);
  if (!teacher || !teacher.email) throw new Error('There is no email address for ' + a.owner + ' yet.');
  sendReminder_(teacher, [a], settings, todayYmd_());
  return { boot: bootstrap_(ss, user), message: 'Reminder sent to ' + a.owner + '.' };
}

/** req = { id, expect, owner } */
function adminReassign(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var settings = readSettings_(ss);
  var t = teacherByName_(readTeachers_(ss), req.owner);
  if (!t) throw new Error(req.owner + ' is not on the teacher list.');
  var loc = locate_(ss, req.id, req.expect, settings);
  loc.sheet.getRange(loc.row, COL.OWNER).setValue(t.name);
  return { boot: bootstrap_(ss, user), message: 'Reassigned to ' + t.name + '.' };
}

/** req = { id, expect, submitted } */
function adminMarkSubmitted(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var loc = locate_(ss, req.id, req.expect, readSettings_(ss));
  loc.sheet.getRange(loc.row, COL.SUBMITTED).setValue(req.submitted ? todayYmd_() : '');
  return { boot: bootstrap_(ss, user), message: req.submitted ? 'Marked as submitted.' : 'Marked as not submitted.' };
}

/** Writes a finished Student of the Month into the school-wide sheet. req = { id, expect, overwrite } */
function adminCopyToSchoolSheet(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var settings = readSettings_(ss);
  var url = String(settings[S.SCHOOL_SHEET] || '').trim();
  if (!url) throw new Error('Add the school sheet link in Settings first.');
  var loc = locate_(ss, req.id, req.expect, settings);
  if (loc.type !== TAB.SOTM) throw new Error('Only Student of the Month goes in the school sheet.');
  var student = String(loc.vals[COL.STUDENT - 1] || '').trim();
  var writeup = String(loc.vals[COL.WRITEUP - 1] || '').trim();
  var grade = loc.vals[COL.GRADE - 1];
  if (!student || !writeup) throw new Error('This nomination is not finished yet.');
  var m = awardMonth_(loc.vals[COL.MONTH - 1], loc.due);
  var target;
  try { target = SpreadsheetApp.openByUrl(url); }
  catch (e) { throw new Error('Could not open the school sheet. Check the link and that you can edit it.'); }
  var sh = target.getSheetByName(m.name + ' ' + m.year) || target.getSheetByName(m.name);
  if (!sh) throw new Error('The school sheet has no "' + m.name + ' ' + m.year + '" tab yet.');
  var vals = sh.getRange(1, 1, Math.max(1, sh.getLastRow()), 3).getValues();
  var idx = findDeptRow_(vals, grade, settings[S.DEPT]);
  if (idx < 0) throw new Error('Could not find the ' + settings[S.DEPT] + ' row for grade ' + grade + ' in the "' + sh.getName() + '" tab.');
  var existing = String(vals[idx][1] || '').trim();
  if (existing && norm_(existing) !== norm_(student) && !req.overwrite) {
    return { boot: null, needsConfirm: true, existing: existing, tab: sh.getName() };
  }
  sh.getRange(idx + 1, 2, 1, 2).setValues([[student, writeup]]);
  loc.sheet.getRange(loc.row, COL.SUBMITTED).setValue(todayYmd_());
  return { boot: bootstrap_(ss, user), message: 'Added to the "' + sh.getName() + '" tab of the school sheet.' };
}

function adminTestEmail() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  requireAdmin_(ss);
  return { boot: null, message: sendTestEmail_(ss) };
}

function adminRunNow() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var message = runAll_(true);
  return { boot: bootstrap_(ss, user), message: message };
}

/* ------------------------------------------------------------------ */
/* Email                                                               */
/* ------------------------------------------------------------------ */

function teacherByName_(teachers, name) {
  return teachers.filter(function (t) { return t.active && norm_(t.name) === norm_(name); })[0] || null;
}

/** Runs every morning from the time trigger. */
function dailyJob() { runAll_(false); }

/** Student of the Week reminders, then meeting and task emails. One failing does not stop the other. */
function runAll_(force) {
  var parts = [];
  try { parts.push('Student of the Week: ' + runDaily_(force).message); }
  catch (e) { parts.push('Student of the Week reminders failed: ' + e.message); Logger.log(e); }
  try { parts.push(runTeamDaily_(force).message); }
  catch (e2) { parts.push('Meeting and task emails failed: ' + e2.message); Logger.log(e2); }
  return parts.join(' ');
}

function runDaily_(force) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var settings = readSettings_(ss);
  if (!isTrue_(settings[S.EMAILS_ON])) return { sent: 0, message: 'Emails are switched off in Settings, so nothing was sent.' };
  var props = PropertiesService.getScriptProperties();
  var today = todayYmd_();
  if (!force && props.getProperty('lastRun') === today) return { sent: 0, message: 'Already ran today.' };
  props.setProperty('lastRun', today);

  var plan = planReminders_(readAssignments_(ss, settings), readTeachers_(ss), settings, today);
  plan.sends.forEach(function (s) { sendReminder_(s.teacher, s.items, settings, today); });

  // The morning after a due date, send the coordinator whatever came in.
  plan.digests.forEach(function (d) { maybeSendDigest_(ss, d.type, d.due, true); });

  if (plan.problems.length && settings[S.COORD_EMAIL]) {
    MailApp.sendEmail({
      to: String(settings[S.COORD_EMAIL]),
      subject: 'Team app: could not send ' + plan.problems.length + ' reminder(s)',
      body: 'These reminders were not sent because there is no active teacher with an email address:\n\n' +
        plan.problems.map(function (p) { return '- ' + p; }).join('\n') +
        '\n\nAdd them in the Admin tab of the app.'
    });
  }
  return {
    sent: plan.sends.length,
    message: plan.sends.length
      ? 'Sent ' + plan.sends.length + ' reminder(s): ' + plan.sends.map(function (s) { return s.teacher.name; }).join(', ') + '.'
      : 'No reminders are due today.'
  };
}

/** Works out who should be emailed today. Pure, so it can be tested. */
function planReminders_(assignments, teachers, settings, today) {
  var days = {};
  days[TAB.SOTW] = parseDays_(settings[S.SOTW_DAYS], [5, 0]);
  days[TAB.SOTM] = parseDays_(settings[S.SOTM_DAYS], [7, 0]);
  var byOwner = {}, order = [], problems = [], digests = {}, sends = [];
  assignments.forEach(function (a) {
    var left = daysUntil_(a.due, today);
    if (left === -1) digests[a.type + '|' + a.due] = { type: a.type, due: a.due };
    if (a.status === STATUS.DONE) return;
    if (days[a.type].indexOf(left) < 0) return;
    var key = norm_(a.owner);
    if (!byOwner[key]) { byOwner[key] = []; order.push(key); }
    byOwner[key].push(a);
  });
  order.forEach(function (key) {
    var items = byOwner[key];
    var t = teacherByName_(teachers, items[0].owner);
    if (!t || !t.email) { problems.push(items[0].owner + ' (due ' + prettyDate_(items[0].due) + ')'); return; }
    sends.push({ teacher: t, items: items });
  });
  return { sends: sends, problems: problems, digests: Object.keys(digests).map(function (k) { return digests[k]; }) };
}

function label_(a) {
  return a.type === TAB.SOTM
    ? 'Student of the Month' + (a.month ? ' for ' + a.month : '') + ', grade ' + a.grade
    : 'Student of the Week, grade ' + a.grade;
}

/** Builds the reminder message. Pure. */
function buildReminder_(teacher, items, settings, today, appUrl) {
  var first = teacher.name.split(/\s+/)[0];
  var soonest = items.reduce(function (m, a) { return Math.min(m, daysUntil_(a.due, today)); }, 999);
  var when = soonest < 0 ? 'overdue' : soonest === 0 ? 'due today' : soonest === 1 ? 'due tomorrow' : 'due ' + prettyDate_(items[0].due);
  var kind = items.every(function (a) { return a.type === TAB.SOTM; }) ? 'Student of the Month'
    : items.every(function (a) { return a.type === TAB.SOTW; }) ? 'Student of the Week' : 'Student of the Week and Month';
  var subject = kind + ': your pick is ' + when;
  var coord = String(settings[S.COORD_NAME] || '').trim();
  var intro = soonest > 1
    ? 'It is your turn to pick for ' + settings[S.DEPT] + '. A heads-up so you have time to think about who.'
    : soonest === 1 ? 'A quick reminder that your pick for ' + settings[S.DEPT] + ' is due tomorrow.'
      : soonest === 0 ? 'Your pick for ' + settings[S.DEPT] + ' is due by the end of today.'
        : 'Your pick for ' + settings[S.DEPT] + ' is past due. Could you get it in when you have a minute?';
  var link = function (a) { return appUrl ? appUrl + (appUrl.indexOf('?') < 0 ? '?' : '&') + 'a=' + encodeURIComponent(a.id) : ''; };

  var text = 'Hi ' + first + ',\n\n' + intro + '\n\n' + items.map(function (a) {
    return '- ' + label_(a) + ' - due ' + prettyDate_(a.due) + (link(a) ? '\n  ' + link(a) : '');
  }).join('\n') + '\n\nIt takes a couple of minutes: pick a student, tap a few strengths and the app drafts the write-up for you.' +
    '\n\nThanks!' + (coord ? '\n' + coord : '');

  var html = '<div style="font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:1.5;color:#1f2933;max-width:560px">' +
    '<p>Hi ' + esc_(first) + ',</p><p>' + esc_(intro) + '</p>' +
    items.map(function (a) {
      return '<div style="border:1px solid #d9dee4;border-radius:8px;padding:14px 16px;margin:12px 0">' +
        '<div style="font-weight:bold">' + esc_(label_(a)) + '</div>' +
        '<div style="color:#52606d">Due ' + esc_(prettyDate_(a.due)) + ', end of day</div>' +
        (link(a) ? '<div style="margin-top:12px"><a href="' + esc_(link(a)) + '" style="background:#1d4e89;color:#ffffff;text-decoration:none;padding:9px 16px;border-radius:6px;display:inline-block">Make my pick</a></div>' : '') +
        '</div>';
    }).join('') +
    '<p style="color:#52606d">It takes a couple of minutes: pick a student, tap a few strengths and the app drafts the write-up for you.</p>' +
    '<p>Thanks!' + (coord ? '<br>' + esc_(coord) : '') + '</p></div>';
  return { subject: subject, text: text, html: html };
}

function sendReminder_(teacher, items, settings, today) {
  var msg = buildReminder_(teacher, items, settings, today, appUrl_(settings));
  var mail = { to: teacher.email, subject: msg.subject, body: msg.text, htmlBody: msg.html };
  if (settings[S.COORD_NAME]) mail.name = String(settings[S.COORD_NAME]);
  if (settings[S.COORD_EMAIL]) mail.replyTo = String(settings[S.COORD_EMAIL]);
  MailApp.sendEmail(mail);
}

/**
 * Emails the coordinator the nominations for one due date.
 * Sent once: as soon as the last one comes in, or (final = true) the morning after the due date.
 */
function maybeSendDigest_(ss, type, due, final) {
  var settings = readSettings_(ss);
  if (!isTrue_(settings[S.EMAILS_ON]) || !settings[S.COORD_EMAIL]) return false;
  var props = PropertiesService.getScriptProperties();
  var key = 'digest:' + type + ':' + due;
  if (props.getProperty(key)) return false;
  var rows = readAssignments_(ss, settings).filter(function (a) { return a.type === type && a.due === due; });
  if (!rows.length) return false;
  var done = rows.filter(function (a) { return a.status === STATUS.DONE; });
  if (!final && done.length < rows.length) return false;
  var msg = buildDigest_(rows, settings, appUrl_(settings));
  MailApp.sendEmail({ to: String(settings[S.COORD_EMAIL]), subject: msg.subject, body: msg.text, htmlBody: msg.html });
  props.setProperty(key, todayYmd_());
  return true;
}

/** Builds the coordinator summary. Pure. */
function buildDigest_(rows, settings, appUrl) {
  var type = rows[0].type;
  var kind = type === TAB.SOTM ? 'Student of the Month' : 'Student of the Week';
  var done = rows.filter(function (a) { return a.status === STATUS.DONE; });
  var missing = rows.filter(function (a) { return a.status !== STATUS.DONE; });
  var subject = kind + ' for ' + prettyDate_(rows[0].due) + ': ' +
    (missing.length ? done.length + ' of ' + rows.length + ' in' : 'all ' + rows.length + ' in, ready to submit');
  var tpl = settings[S.FORM_TEMPLATE];
  var text = '', html = '<div style="font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:1.5;color:#1f2933;max-width:600px">';
  done.forEach(function (a) {
    var formUrl = type === TAB.SOTW && tpl ? buildFormUrl_(tpl, a) : '';
    text += 'Grade ' + a.grade + ': ' + a.student + ' (' + a.owner + ')\n' + a.writeup + (formUrl ? '\nPre-filled form: ' + formUrl : '') + '\n\n';
    html += '<div style="border:1px solid #d9dee4;border-radius:8px;padding:14px 16px;margin:12px 0">' +
      '<div style="font-weight:bold">Grade ' + esc_(a.grade) + ': ' + esc_(a.student) + '</div>' +
      '<div style="color:#52606d;font-size:13px">from ' + esc_(a.owner) + '</div>' +
      '<p style="margin:10px 0 0">' + esc_(a.writeup) + '</p>' +
      (formUrl ? '<div style="margin-top:12px"><a href="' + esc_(formUrl) + '" style="background:#1d4e89;color:#ffffff;text-decoration:none;padding:8px 14px;border-radius:6px;display:inline-block">Open pre-filled form</a></div>' : '') +
      '</div>';
  });
  if (missing.length) {
    var list = missing.map(function (a) { return 'Grade ' + a.grade + ' - ' + a.owner; });
    text += 'Still missing:\n' + list.map(function (l) { return '- ' + l; }).join('\n') + '\n\n';
    html += '<p><b>Still missing:</b><br>' + list.map(esc_).join('<br>') + '</p>';
  }
  if (appUrl) {
    text += 'Open the app: ' + appUrl + '\n';
    html += '<p><a href="' + esc_(appUrl) + '">Open the app</a>' +
      (!tpl && settings[S.FORM_LINK] ? ' &middot; <a href="' + esc_(settings[S.FORM_LINK]) + '">Open the form</a>' : '') + '</p>';
  }
  html += '</div>';
  return { subject: subject, text: text, html: html };
}

function sendTestEmail_(ss) {
  var settings = readSettings_(ss);
  var me = Session.getEffectiveUser().getEmail();
  var today = todayYmd_();
  var p = today.split('-');
  var d = new Date(Date.UTC(Number(p[0]), Number(p[1]) - 1, Number(p[2]) + 5));
  var due = d.getUTCFullYear() + '-' + pad2_(d.getUTCMonth() + 1) + '-' + pad2_(d.getUTCDate());
  var sample = [{ id: 'SOTW:2', type: TAB.SOTW, grade: 7, due: due, owner: 'You' }];
  var msg = buildReminder_({ name: String(settings[S.COORD_NAME] || 'there'), email: me }, sample, settings, today, appUrl_(settings));
  MailApp.sendEmail({ to: me, subject: '[TEST] ' + msg.subject, body: msg.text, htmlBody: msg.html });
  return 'Test email sent to ' + me + '.';
}
