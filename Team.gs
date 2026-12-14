/**
 * Team hub: meetings and their notes, tasks, student concerns, contacts and documents.
 *
 * Shares the Teachers and Settings tabs, the sign-in check and the morning
 * trigger with Code.gs. Meetings, Tasks, Contacts and Links are tabs in the
 * team sheet. Student concerns are kept in a separate spreadsheet that only
 * the person who installed the app owns, because the team sheet is shared.
 */

var TTAB = { MEETINGS: 'Meetings', TASKS: 'Tasks', CONTACTS: 'Contacts', LINKS: 'Links', CONCERNS: 'Concerns' };

var M_HEAD = ['ID', 'Date', 'Start', 'End', 'Location', 'Title', 'Status', 'Goals', 'Team leader notes', 'Agenda',
  'Minutes', 'For next meeting', 'Attendees', 'Reminders sent', 'Notes emailed', 'Calendar event', 'Invited'];
var MCOL = { ID: 1, DATE: 2, START: 3, END: 4, LOCATION: 5, TITLE: 6, STATUS: 7, GOALS: 8, LEADER: 9, AGENDA: 10,
  MINUTES: 11, NEXT: 12, ATTENDEES: 13, REMINDED: 14, NOTES_SENT: 15, EVENT: 16, INVITED: 17 };

var T_HEAD = ['ID', 'Task', 'Details', 'Assigned to', 'Due', 'Status', 'Done by', 'Meeting ID', 'Created', 'Created by', 'Announced'];
var TCOL = { ID: 1, TITLE: 2, DETAILS: 3, ASSIGNED: 4, DUE: 5, STATUS: 6, DONE_BY: 7, MEETING: 8, CREATED: 9, CREATED_BY: 10, ANNOUNCED: 11 };

var C_HEAD = ['ID', 'Raised on', 'Raised by', 'Raised by email', 'Student', 'Grade', 'Class', 'Category', 'Urgency',
  'What I am seeing', 'What I have tried', 'What would help', 'Status', 'Team leader notes', 'Reply to teacher', 'Email log', 'Updated'];
var CCOL = { ID: 1, RAISED: 2, BY: 3, BY_EMAIL: 4, STUDENT: 5, GRADE: 6, KLASS: 7, CATEGORY: 8, URGENCY: 9,
  SEEING: 10, TRIED: 11, ASK: 12, STATUS: 13, LEAD_NOTES: 14, REPLY: 15, LOG: 16, UPDATED: 17 };

var K_HEAD = ['Name', 'Role', 'Email', 'Grades', 'Notes'];
var L_HEAD = ['Title', 'Link', 'Category', 'Note'];

var CONTACT_ROLES = ['Counselor', 'Principal', 'Assistant Principal', 'Nurse', 'Special Education', 'Other'];
var CONCERN_CATEGORIES = ['Academic', 'Behavior', 'Attendance', 'Social or emotional', 'Scheduling or placement', 'Other'];
var CONCERN_URGENCY = ['Routine', 'This week', 'Urgent'];
var CONCERN_STATUS = ['New', 'In progress', 'Resolved'];
var MEETING_CANCELLED = 'Cancelled';
var TASK_DONE = 'Done';
var EVERYONE = 'Everyone';

/* ------------------------------------------------------------------ */
/* Setup                                                               */
/* ------------------------------------------------------------------ */

/** Adds the team tabs and the private concerns sheet. Safe to re-run: existing tabs are left alone. */
function teamSetup_(ss) {
  var m = ensureTab_(ss, TTAB.MEETINGS, M_HEAD);
  if (m.created) m.sheet.getRange(2, MCOL.START, 500, 2).setNumberFormat('@');
  else [MCOL.EVENT, MCOL.INVITED].forEach(function (c) {      // columns added after the first version
    if (!m.sheet.getRange(1, c).getValue()) m.sheet.getRange(1, c).setValue(M_HEAD[c - 1]).setFontWeight('bold');
  });
  ensureTab_(ss, TTAB.TASKS, T_HEAD);
  var k = ensureTab_(ss, TTAB.CONTACTS, K_HEAD);
  if (k.created) {
    k.sheet.getRange(2, 2, 5, 3).setValues([['Counselor', '', '6'], ['Counselor', '', '7'], ['Counselor', '', '8'],
      ['Principal', '', ''], ['Assistant Principal', '', '']]);
    k.sheet.getRange(1, 7).setValue('Counselors and administrators the team leader emails about student concerns. Grades: which grades this person covers, e.g. "7" or "6, 8". Leave blank for all.');
  }
  ensureTab_(ss, TTAB.LINKS, L_HEAD);
  concernsBook_(true);
}

function ensureTab_(ss, name, head) {
  var sh = ss.getSheetByName(name);
  if (sh) return { sheet: sh, created: false };
  sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  sh.setFrozenRows(1);
  return { sheet: sh, created: true };
}

function teamTab_(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh) throw new Error('The ' + name + ' tab is missing. Run "Set up / repair" from the UA Team menu in the sheet.');
  return sh;
}

/**
 * The spreadsheet that holds student concerns. It is created once, owned by
 * whoever installed the app and shared with nobody, and its ID is remembered
 * in the script properties. It is never re-created if it cannot be opened,
 * so a temporary Google error cannot orphan what is in it.
 */
function concernsBook_(create) {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('concernsSheetId');
  if (id) {
    try { return SpreadsheetApp.openById(id); }
    catch (e) { throw new Error('The private student concerns sheet could not be opened. Check that it has not been deleted, then try again.'); }
  }
  if (!create) return null;
  var book = SpreadsheetApp.create('Unified Arts student concerns (private)');
  var sh = book.getSheets()[0];
  sh.setName(TTAB.CONCERNS);
  sh.getRange(1, 1, 1, C_HEAD.length).setValues([C_HEAD]).setFontWeight('bold');
  sh.setFrozenRows(1);
  props.setProperty('concernsSheetId', book.getId());
  return book;
}

function concernsSheet_(create) {
  var book = concernsBook_(create);
  return book ? book.getSheetByName(TTAB.CONCERNS) || book.getSheets()[0] : null;
}

/* ------------------------------------------------------------------ */
/* Small helpers                                                       */
/* ------------------------------------------------------------------ */

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { var out = fn(); SpreadsheetApp.flush(); return out; }
  finally { lock.releaseLock(); }
}

function newId_(prefix) { return prefix + Utilities.getUuid().replace(/-/g, '').slice(0, 8); }

/**
 * Makes typed text safe to put in a cell. Sheets reads a value starting with
 * = + - or @ as a formula, so those get a leading apostrophe, which Sheets
 * drops again when the cell is read.
 */
function cell_(v) {
  var s = String(v === null || v === undefined ? '' : v);
  return /^[=+\-@']/.test(s) ? "'" + s : s;
}

/** One line of typed text: tidied, capped and safe for a cell. */
function line_(v, max) {
  return cell_(String(v === null || v === undefined ? '' : v).replace(/\s+/g, ' ').trim().slice(0, max || 300));
}

/** A block of typed text: line endings tidied, capped and safe for a cell. */
function block_(v) {
  return cell_(clean_(v));
}

function clean_(v) {
  return String(v === null || v === undefined ? '' : v).replace(/\r\n?/g, '\n').replace(/^\n+/, '').replace(/\s+$/, '').slice(0, 30000);
}

/** yyyy-MM-dd if the text is a real date, else ''. */
function ymd_(v) {
  var m = String(v || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return '';
  var d = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
  return d.getUTCMonth() === Number(m[2]) - 1 && d.getUTCDate() === Number(m[3]) ? m[0] : '';
}

/** A date cell for a yyyy-MM-dd string. Noon, so a time-zone shift cannot move the day. */
function ymdToDate_(ymd) {
  var p = ymd.split('-');
  return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]), 12);
}

function cellYmd_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  return ymd_(String(v || '').trim().slice(0, 10));
}

/** "12:15", "12:15 PM", "1:05pm" -> "12:15", "12:15", "13:05". '' if unreadable. */
function parseTime_(v) {
  var m = String(v === null || v === undefined ? '' : v).trim().match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*([ap])?\.?m?\.?$/i);
  if (!m) return '';
  var h = Number(m[1]), min = Number(m[2]);
  if (m[3]) {
    if (h < 1 || h > 12) return '';
    h = (h % 12) + (/p/i.test(m[3]) ? 12 : 0);
  }
  if (h > 23 || min > 59) return '';
  return pad2_(h) + ':' + pad2_(min);
}

/** "12:15" -> "12:15 PM" */
function prettyTime_(hm) {
  var m = String(hm || '').match(/^(\d{2}):(\d{2})$/);
  if (!m) return String(hm || '');
  var h = Number(m[1]);
  return ((h + 11) % 12 + 1) + ':' + m[2] + (h < 12 ? ' AM' : ' PM');
}

function timeRange_(m) {
  return prettyTime_(m.start) + (m.end ? ' to ' + prettyTime_(m.end) : '');
}

function splitNames_(v) {
  return String(v === null || v === undefined ? '' : v).split(/\s*[,;\n]\s*/).map(function (x) { return x.trim(); })
    .filter(function (x) { return x; });
}

function hasName_(list, name) {
  var want = norm_(name);
  return list.some(function (x) { return norm_(x) === want; });
}

function firstName_(name) { return String(name || '').trim().split(/\s+/)[0] || 'there'; }

function dow_(ymd) {
  var p = ymd.split('-');
  return new Date(Date.UTC(Number(p[0]), Number(p[1]) - 1, Number(p[2]))).getUTCDay();
}

function findRow_(sh, id) {
  if (!sh || !id || sh.getLastRow() < 2) return 0;
  var ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]).trim() === String(id)) return i + 2;
  return 0;
}

function needRow_(sh, id, what) {
  var row = findRow_(sh, id);
  if (!row) throw new Error('That ' + what + ' is no longer in the sheet. Reload and try again.');
  return row;
}

function linkFor_(appUrl, key, value) {
  return appUrl ? appUrl + (appUrl.indexOf('?') < 0 ? '?' : '&') + key + '=' + encodeURIComponent(value) : '';
}

function okUrl_(v) {
  var s = String(v || '').trim();
  if (!s) return '';
  if (!/^https?:\/\//i.test(s)) s = 'https://' + s;
  if (!/^https?:\/\/[^\s/]+\.[^\s]+$/i.test(s)) throw new Error('That link does not look right. Copy it from the address bar and paste it in.');
  return s;
}

/* ------------------------------------------------------------------ */
/* Notes formatting (for emails; the page has the same rules)          */
/* ------------------------------------------------------------------ */

/** Bold and links inside one line of notes. Only http(s) links become links. */
function mdInline_(s) {
  var out = esc_(s);
  out = out.replace(/\[([^\]]+)\]\((https?:\/\/[^\s)]+)\)/g, '<a href="$2">$1</a>');
  out = out.replace(/(^|[\s(])(https?:\/\/[^\s<]*[^\s<.,;:!?)])/g, '$1<a href="$2">$2</a>');
  return out.replace(/\*\*([^*]+)\*\*/g, '<b>$1</b>');
}

/** One line of notes -> { depth (0 = not a bullet), done, text, heading }. */
function mdLine_(line) {
  var m = String(line).match(/^(\s*)[-*•]\s+(.*)$/);
  if (m) {
    var c = m[2].match(/^\[( |x|X)\]\s*(.*)$/);
    return { depth: Math.min(4, Math.floor(m[1].replace(/\t/g, '  ').length / 2) + 1), done: !!c && c[1] !== ' ', text: c ? c[2] : m[2] };
  }
  var h = String(line).match(/^#{1,3}\s+(.*)$/);
  if (h) return { depth: 0, heading: true, text: h[1] };
  return { depth: 0, text: String(line).trim() };
}

/** Notes text (bullets with "- ", headings with "# ", **bold**, links) as simple HTML for an email. */
function mdHtml_(text) {
  return clean_(text).split('\n').map(function (line) {
    if (!line.trim()) return '<div style="height:8px"></div>';
    var p = mdLine_(line);
    var body = mdInline_(p.text);
    if (p.heading) return '<div style="font-weight:bold;margin:12px 0 4px">' + body + '</div>';
    if (p.depth) {
      return '<div style="margin:2px 0 2px ' + ((p.depth - 1) * 18) + 'px">&bull; ' + (p.done ? '<span style="color:#7b8794;text-decoration:line-through">' + body + '</span>' : body) + '</div>';
    }
    return '<div style="margin:4px 0">' + body + '</div>';
  }).join('');
}

/* ------------------------------------------------------------------ */
/* Reading                                                             */
/* ------------------------------------------------------------------ */

function readMeetings_(ss, settings) {
  var sh = ss.getSheetByName(TTAB.MEETINGS);
  if (!sh || sh.getLastRow() < 2) return [];
  var n = sh.getLastRow() - 1;
  var vals = sh.getRange(2, 1, n, M_HEAD.length).getValues();
  var times = sh.getRange(2, MCOL.START, n, 2).getDisplayValues();
  var out = [];
  vals.forEach(function (r, i) {
    var date = parseDue_(r[MCOL.DATE - 1], settings[S.YEAR_START]);
    if (!date) return;
    var id = String(r[MCOL.ID - 1] || '').trim();
    if (!id) { id = newId_('M'); sh.getRange(i + 2, MCOL.ID).setValue(id); }   // a row typed straight into the sheet
    out.push({
      id: id,
      date: date,
      start: parseTime_(times[i][0]) || parseTime_(settings[S.MEETING_START]) || '12:15',
      end: parseTime_(times[i][1]),
      location: String(r[MCOL.LOCATION - 1] || '').trim(),
      title: String(r[MCOL.TITLE - 1] || '').trim(),
      cancelled: norm_(r[MCOL.STATUS - 1]) === norm_(MEETING_CANCELLED),
      goals: clean_(r[MCOL.GOALS - 1]),
      leaderNotes: clean_(r[MCOL.LEADER - 1]),
      agenda: clean_(r[MCOL.AGENDA - 1]),
      minutes: clean_(r[MCOL.MINUTES - 1]),
      next: clean_(r[MCOL.NEXT - 1]),
      attendees: splitNames_(r[MCOL.ATTENDEES - 1]),
      reminded: String(r[MCOL.REMINDED - 1] === null ? '' : r[MCOL.REMINDED - 1]).trim(),
      notesSent: cellYmd_(r[MCOL.NOTES_SENT - 1]),
      eventId: String(r[MCOL.EVENT - 1] || '').trim(),
      invited: splitNames_(r[MCOL.INVITED - 1])
    });
  });
  out.sort(function (a, b) { return a.date === b.date ? (a.start < b.start ? -1 : 1) : (a.date < b.date ? -1 : 1); });
  return out;
}

function readTasks_(ss, settings) {
  var sh = ss.getSheetByName(TTAB.TASKS);
  if (!sh || sh.getLastRow() < 2) return [];
  var out = [];
  sh.getRange(2, 1, sh.getLastRow() - 1, T_HEAD.length).getValues().forEach(function (r, i) {
    var title = String(r[TCOL.TITLE - 1] || '').trim();
    if (!title) return;
    var id = String(r[TCOL.ID - 1] || '').trim();
    if (!id) { id = newId_('T'); sh.getRange(i + 2, TCOL.ID).setValue(id); }
    out.push({
      id: id,
      title: title,
      details: clean_(r[TCOL.DETAILS - 1]),
      assignees: splitNames_(r[TCOL.ASSIGNED - 1]),
      due: parseDue_(r[TCOL.DUE - 1], settings[S.YEAR_START]),
      done: norm_(r[TCOL.STATUS - 1]) === norm_(TASK_DONE),
      doneBy: splitNames_(r[TCOL.DONE_BY - 1]),
      meetingId: String(r[TCOL.MEETING - 1] || '').trim(),
      created: cellYmd_(r[TCOL.CREATED - 1]),
      createdBy: String(r[TCOL.CREATED_BY - 1] || '').trim(),
      announced: cellYmd_(r[TCOL.ANNOUNCED - 1])
    });
  });
  return out;
}

/** Who a task is for. "Everyone" means every active person on the Teachers tab. */
function taskPeople_(task, teachers) {
  if (hasName_(task.assignees, EVERYONE)) {
    return teachers.filter(function (t) { return t.active && t.name; }).map(function (t) { return t.name; });
  }
  return task.assignees;
}

/** The people who still have a task open. */
function taskPending_(task, teachers) {
  if (task.done) return [];
  return taskPeople_(task, teachers).filter(function (n) { return !hasName_(task.doneBy, n); });
}

function readConcerns_(user) {
  var sh;
  try { sh = concernsSheet_(false); } catch (e) { return []; }
  if (!sh || sh.getLastRow() < 2) return [];
  var out = [];
  sh.getRange(2, 1, sh.getLastRow() - 1, C_HEAD.length).getValues().forEach(function (r) {
    var id = String(r[CCOL.ID - 1] || '').trim();
    if (!id) return;
    var byEmail = String(r[CCOL.BY_EMAIL - 1] || '').trim().toLowerCase();
    var mine = !!byEmail && byEmail === user.email;
    if (!user.isAdmin && !mine) return;
    var status = String(r[CCOL.STATUS - 1] || '').trim();
    var c = {
      id: id,
      raised: cellYmd_(r[CCOL.RAISED - 1]),
      by: String(r[CCOL.BY - 1] || '').trim(),
      mine: mine,
      student: String(r[CCOL.STUDENT - 1] || '').trim(),
      grade: String(r[CCOL.GRADE - 1] === null ? '' : r[CCOL.GRADE - 1]).trim(),
      klass: String(r[CCOL.KLASS - 1] || '').trim(),
      category: String(r[CCOL.CATEGORY - 1] || '').trim(),
      urgency: String(r[CCOL.URGENCY - 1] || '').trim() || CONCERN_URGENCY[0],
      seeing: clean_(r[CCOL.SEEING - 1]),
      tried: clean_(r[CCOL.TRIED - 1]),
      ask: clean_(r[CCOL.ASK - 1]),
      status: CONCERN_STATUS.indexOf(status) >= 0 ? status : CONCERN_STATUS[0],
      reply: clean_(r[CCOL.REPLY - 1]),
      updated: cellYmd_(r[CCOL.UPDATED - 1])
    };
    if (user.isAdmin) {
      c.byEmail = byEmail;
      c.leadNotes = clean_(r[CCOL.LEAD_NOTES - 1]);
      c.log = clean_(r[CCOL.LOG - 1]);
    }
    out.push(c);
  });
  return out.reverse();
}

function readTable_(ss, name, width) {
  var sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, width).getValues().map(function (r, i) {
    return { row: i + 2, cells: r.map(function (v) { return String(v === null || v === undefined ? '' : v).trim(); }) };
  });
}

function readContacts_(ss) {
  return readTable_(ss, TTAB.CONTACTS, K_HEAD.length).filter(function (r) { return r.cells[0]; }).map(function (r) {
    return { row: r.row, name: r.cells[0], role: r.cells[1] || 'Other', email: r.cells[2].toLowerCase(), grades: r.cells[3], notes: r.cells[4] };
  });
}

function readLinks_(ss) {
  return readTable_(ss, TTAB.LINKS, L_HEAD.length).filter(function (r) { return r.cells[0] && /^https?:\/\//i.test(r.cells[1]); }).map(function (r) {
    return { row: r.row, title: r.cells[0], url: r.cells[1], category: r.cells[2] || 'General', note: r.cells[3] };
  });
}

/** Adds everything the team pages need to the data the page starts with. */
function teamBoot_(ss, user, settings, boot) {
  var teachers = readTeachers_(ss);
  boot.people = teachers.filter(function (t) { return t.active && t.name; }).map(function (t) { return { name: t.name, subject: t.subject }; });
  boot.meetings = readMeetings_(ss, settings);
  boot.tasks = readTasks_(ss, settings).map(function (t) {
    t.people = taskPeople_(t, teachers);
    return t;
  });
  boot.concerns = readConcerns_(user);
  boot.contacts = readContacts_(ss);
  boot.links = readLinks_(ss);
  boot.driveUrl = /^https?:\/\//i.test(String(settings[S.DRIVE_URL] || '').trim()) ? String(settings[S.DRIVE_URL]).trim() : '';
  boot.archiveUrl = /^https?:\/\//i.test(String(settings[S.ARCHIVE_URL] || '').trim()) ? String(settings[S.ARCHIVE_URL]).trim() : '';
  boot.meetingDefaults = {
    start: parseTime_(settings[S.MEETING_START]) || '12:15',
    end: parseTime_(settings[S.MEETING_END]) || '12:45',
    location: String(settings[S.MEETING_PLACE] || '').trim(),
    rooms: splitNames_(settings[S.MEETING_ROOMS]),
    calendarOn: isTrue_(settings[S.CALENDAR_ON]),
    emailsOn: isTrue_(settings[S.MEETING_EMAILS]),
    reminderDays: parseDays_(settings[S.MEETING_DAYS], [3, 0])
  };
  boot.swap = swapBoot_(user);
  boot.lists = { roles: CONTACT_ROLES, categories: CONCERN_CATEGORIES, urgency: CONCERN_URGENCY, status: CONCERN_STATUS };
  if (user.isAdmin) {
    try { var book = concernsBook_(false); boot.concernsSheetUrl = book ? book.getUrl() : ''; }
    catch (e) { boot.concernsSheetUrl = ''; boot.concernsError = e.message; }
  }
  return boot;
}

/* ------------------------------------------------------------------ */
/* Meetings                                                            */
/* ------------------------------------------------------------------ */

/**
 * Who a meeting is for: the active people on the team list, narrowed to the
 * names on the meeting's Invited cell when it has any. A blank cell means the
 * whole team. Counselors and administrators live on the Contacts tab and are
 * never part of this.
 */
function meetingPeople_(m, teachers) {
  var team = teachers.filter(function (t) { return t.active && t.name; });
  var only = (m && m.invited) || [];
  return only.length ? team.filter(function (t) { return hasName_(only, t.name); }) : team;
}

/** The Invited cell for a request: blank when it is the whole team (or not given), else the names. */
function invitedCell_(list, teachers) {
  if (!(list instanceof Array)) return null;            // not sent: leave the cell alone
  var team = teachers.filter(function (t) { return t.active && t.name; });
  var picked = team.filter(function (t) { return hasName_(list, t.name); });
  if (!picked.length) throw new Error('Pick at least one person for the meeting.');
  return picked.length === team.length ? '' : picked.map(function (t) { return t.name; }).join(', ');
}

function meetingInput_(req, settings) {
  var date = ymd_(req.date);
  if (!date) throw new Error('Pick a date for the meeting.');
  var start = parseTime_(req.start) || parseTime_(settings[S.MEETING_START]) || '12:15';
  var end = parseTime_(req.end);
  if (req.end && !end) throw new Error('The end time does not look right. Use a time like 12:45.');
  if (req.start && !parseTime_(req.start)) throw new Error('The start time does not look right. Use a time like 12:15.');
  if (end && end <= start) throw new Error('The meeting ends before it starts. Check the times.');
  return { date: date, start: start, end: end, location: line_(req.location, 120), title: line_(req.title, 120) };
}

function writeMeetingBasics_(sh, row, m) {
  sh.getRange(row, MCOL.START, 1, 2).setNumberFormat('@');
  sh.getRange(row, MCOL.DATE).setValue(ymdToDate_(m.date)).setNumberFormat('M/d/yyyy');
  sh.getRange(row, MCOL.START, 1, 4).setValues([[m.start, m.end, m.location, m.title]]);
}

/** req = { id (blank for a new meeting), date, start, end, location, title, invited: [names] (optional) } */
function adminSaveMeeting(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var settings = readSettings_(ss);
  var m = meetingInput_(req, settings);
  var invited = invitedCell_(req.invited, readTeachers_(ss));
  var id = String(req.id || '');
  withLock_(function () {
    var sh = teamTab_(ss, TTAB.MEETINGS);
    var all = readMeetings_(ss, settings);
    var clash = all.filter(function (x) { return x.date === m.date && x.id !== id && !x.cancelled; })[0];
    if (clash) throw new Error('There is already a meeting on ' + prettyDate_(m.date) + '.');
    if (id) {
      var row = needRow_(sh, id, 'meeting');
      var before = all.filter(function (x) { return x.id === id; })[0];
      writeMeetingBasics_(sh, row, m);
      if (before && before.date !== m.date) sh.getRange(row, MCOL.REMINDED).setValue('');   // a moved meeting is reminded again
    } else {
      id = newId_('M');
      var at = sh.getLastRow() + 1;
      sh.getRange(at, MCOL.ID).setValue(id);
      writeMeetingBasics_(sh, at, m);
    }
    if (invited !== null) sh.getRange(findRow_(sh, id), MCOL.INVITED).setValue(cell_(invited));
  });
  var cal = calSync_(ss, settings, id);
  return { boot: bootstrap_(ss, user), message: 'Meeting saved for ' + prettyDate_(m.date) + '.' + (cal ? ' ' + cal : ''), id: id };
}

/** Adds a run of meetings in one go. req = { dates: [yyyy-MM-dd], start, end, location, title } */
function adminAddMeetings(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var settings = readSettings_(ss);
  var dates = (req.dates || []).map(ymd_).filter(function (d, i, a) { return d && a.indexOf(d) === i; }).sort();
  if (!dates.length) throw new Error('Tick at least one date.');
  if (dates.length > 60) throw new Error('That is more than 60 meetings. Add a shorter run.');
  var base = meetingInput_({ date: dates[0], start: req.start, end: req.end, location: req.location, title: req.title }, settings);
  var invited = invitedCell_(req.invited, readTeachers_(ss));
  var added = 0, skipped = 0;
  withLock_(function () {
    var sh = teamTab_(ss, TTAB.MEETINGS);
    var taken = {};
    readMeetings_(ss, settings).forEach(function (x) { if (!x.cancelled) taken[x.date] = true; });
    dates.forEach(function (d) {
      if (taken[d]) { skipped++; return; }
      var at = sh.getLastRow() + 1;
      sh.getRange(at, MCOL.ID).setValue(newId_('M'));
      writeMeetingBasics_(sh, at, { date: d, start: base.start, end: base.end, location: base.location, title: base.title });
      if (invited) sh.getRange(at, MCOL.INVITED).setValue(cell_(invited));
      added++;
    });
  });
  var cal = added ? calSyncAll_(ss, settings) : '';
  return {
    boot: bootstrap_(ss, user),
    message: 'Added ' + added + (added === 1 ? ' meeting.' : ' meetings.') + (skipped ? ' Skipped ' + skipped + ' that already had one.' : '') + (cal ? ' ' + cal : '')
  };
}

/**
 * Saves the notes for a meeting.
 * req = { id, goals, leaderNotes, agenda, minutes, next, attendees: [names], baseAgenda }
 * baseAgenda is the agenda as it was when the editor opened. Anything a
 * teammate added to the agenda since then is kept rather than overwritten.
 */
function adminSaveNotes(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var kept = 0;
  withLock_(function () {
    var sh = teamTab_(ss, TTAB.MEETINGS);
    var row = needRow_(sh, req.id, 'meeting');
    var agenda = clean_(req.agenda);
    if (req.baseAgenda !== undefined && req.baseAgenda !== null) {
      var current = clean_(sh.getRange(row, MCOL.AGENDA).getValue()).split('\n');
      var base = clean_(req.baseAgenda).split('\n'), mine = agenda.split('\n');
      var added = current.filter(function (l) { return l.trim() && base.indexOf(l) < 0 && mine.indexOf(l) < 0; });
      kept = added.length;
      if (kept) agenda = (agenda ? agenda + '\n' : '') + added.join('\n');
    }
    var people = readTeachers_(ss);
    var attendees = (req.attendees || []).map(function (n) { return String(n).replace(/\s+/g, ' ').trim(); })
      .filter(function (n) { return n && people.some(function (t) { return norm_(t.name) === norm_(n); }); });
    sh.getRange(row, MCOL.GOALS, 1, 6).setValues([[block_(req.goals), block_(req.leaderNotes), cell_(agenda),
      block_(req.minutes), block_(req.next), cell_(attendees.join(', '))]]);
  });
  return { boot: bootstrap_(ss, user), message: 'Notes saved.' + (kept ? ' Kept ' + kept + ' agenda item' + (kept === 1 ? '' : 's') + ' a teammate added while you were editing.' : '') };
}

/** Ticks one agenda line on or off. req = { id, index, text, done } */
function adminToggleAgenda(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  withLock_(function () {
    var sh = teamTab_(ss, TTAB.MEETINGS);
    var row = needRow_(sh, req.id, 'meeting');
    var lines = clean_(sh.getRange(row, MCOL.AGENDA).getValue()).split('\n');
    var i = Number(req.index);
    var line = lines[i];
    var p = line === undefined ? null : agendaLine_(line);
    if (!p || p.text !== String(req.text)) throw new Error('The agenda changed since this page loaded. Reload and try again.');
    lines[i] = p.indent + '- ' + (req.done ? '[x] ' : '') + p.text;
    sh.getRange(row, MCOL.AGENDA).setValue(cell_(lines.join('\n')));
  });
  return { boot: bootstrap_(ss, user) };
}

/** Splits an agenda line into its indent, tick and text. */
function agendaLine_(line) {
  var m = String(line).match(/^(\s*)(?:[-*•]\s+)?(?:\[( |x|X)\]\s*)?(.*)$/);
  return { indent: m[1], done: !!m[2] && m[2] !== ' ', text: m[3].trim() };
}

/** Anyone on the team can add to the agenda of a meeting that has not happened yet. req = { id, text } */
function addAgendaItem(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireUser_(ss);
  var settings = readSettings_(ss);
  var text = String(req.text || '').replace(/\s+/g, ' ').trim().slice(0, 300);
  if (!text) throw new Error('Type what you would like to talk about.');
  withLock_(function () {
    var sh = teamTab_(ss, TTAB.MEETINGS);
    var row = needRow_(sh, req.id, 'meeting');
    var m = readMeetings_(ss, settings).filter(function (x) { return x.id === req.id; })[0];
    if (!m || m.cancelled) throw new Error('That meeting has been cancelled.');
    if (m.date < todayYmd_()) throw new Error('That meeting has already happened. Add it to the next one.');
    var line = '- ' + text + (user.isAdmin ? '' : ' (' + firstName_(user.name) + ')');
    sh.getRange(row, MCOL.AGENDA).setValue(cell_((m.agenda ? m.agenda + '\n' : '') + line));
  });
  return { boot: bootstrap_(ss, user), message: 'Added to the agenda.' };
}

/** req = { id, cancelled, email } */
function adminCancelMeeting(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var settings = readSettings_(ss);
  var sh = teamTab_(ss, TTAB.MEETINGS);
  var row = needRow_(sh, req.id, 'meeting');
  sh.getRange(row, MCOL.STATUS).setValue(req.cancelled ? MEETING_CANCELLED : '');
  var sent = 0;
  if (req.cancelled && req.email) sent = sendMeetingMail_(ss, settings, req.id, 'cancelled').sent;
  var cal = calSync_(ss, settings, req.id);
  return {
    boot: bootstrap_(ss, user),
    message: req.cancelled ? 'Meeting cancelled.' + (sent ? ' Emailed ' + sent + (sent === 1 ? ' person.' : ' people.') : '') + (cal ? ' ' + cal : '') : 'Meeting is back on.' + (cal ? ' ' + cal : '')
  };
}

function adminDeleteMeeting(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var sh = teamTab_(ss, TTAB.MEETINGS);
  var row = needRow_(sh, req.id, 'meeting');
  var cal = calRemove_(String(sh.getRange(row, MCOL.EVENT).getValue() || '').trim());
  sh.deleteRow(row);
  return { boot: bootstrap_(ss, user), message: 'Meeting deleted.' + (cal ? ' ' + cal : '') };
}

/** Emails the team about one meeting right now. req = { id, kind: 'reminder' | 'notes' } */
function adminEmailMeeting(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var settings = readSettings_(ss);
  var kind = req.kind === 'notes' ? 'notes' : 'reminder';
  var res = sendMeetingMail_(ss, settings, req.id, kind);
  if (!res.sent) throw new Error('Nobody on the team has an email address yet. Add them on the Admin page.');
  return {
    boot: bootstrap_(ss, user),
    message: (kind === 'notes' ? 'Notes' : 'Reminder') + ' emailed to ' + res.sent + (res.sent === 1 ? ' person.' : ' people.') +
      (res.missing.length ? ' No address for: ' + res.missing.join(', ') + '.' : '')
  };
}

/* ------------------------------------------------------------------ */
/* Google Calendar                                                     */
/* ------------------------------------------------------------------ */

function calDate_(ymd, hm) {
  var p = ymd.split('-'), t = hm.split(':');
  return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]), Number(t[0]), Number(t[1]));
}

function calRemove_(eventId) {
  if (!eventId) return '';
  try {
    var ev = CalendarApp.getDefaultCalendar().getEventById(eventId);
    if (ev) ev.deleteEvent();
    return 'Removed from Google Calendar.';
  } catch (e) { return 'It could not be removed from Google Calendar: ' + e.message; }
}

/**
 * Makes the Google Calendar event for one meeting match the sheet: creates it
 * with the team as guests, moves it, or removes it if the meeting is cancelled.
 * Calendar trouble never stops a meeting being saved; it is reported instead.
 * Returns a short sentence for the page, or ''.
 */
function calSync_(ss, settings, id) {
  if (!isTrue_(settings[S.CALENDAR_ON])) return '';
  try {
    var sh = teamTab_(ss, TTAB.MEETINGS);
    var m = readMeetings_(ss, settings).filter(function (x) { return x.id === id; })[0];
    if (!m) return '';
    var row = findRow_(sh, id);
    var cal = CalendarApp.getDefaultCalendar();
    var ev = m.eventId ? cal.getEventById(m.eventId) : null;
    if (m.cancelled) {
      if (ev) ev.deleteEvent();
      if (m.eventId) sh.getRange(row, MCOL.EVENT).setValue('');
      return ev ? 'Removed from Google Calendar.' : '';
    }
    if (m.date < todayYmd_()) return '';
    var start = calDate_(m.date, m.start);
    var end = m.end ? calDate_(m.date, m.end) : new Date(start.getTime() + 30 * 60000);
    var title = meetingName_(m, settings);
    var url = linkFor_(appUrl_(settings), 'm', m.id);
    var teachers = readTeachers_(ss);
    var guests = meetingPeople_(m, teachers).filter(function (t) { return t.email; }).map(function (t) { return String(t.email).toLowerCase(); });
    if (!ev) {
      ev = cal.createEvent(title, start, end, {
        location: m.location, guests: guests.join(','), sendInvites: true,
        description: 'Agenda and notes' + (url ? ': ' + url : ' are in the team app.')
      });
      sh.getRange(row, MCOL.EVENT).setValue(ev.getId());
      return 'Added to Google Calendar.';
    }
    ev.setTitle(title);
    ev.setTime(start, end);
    ev.setLocation(m.location);
    var have = ev.getGuestList().map(function (g) { return String(g.getEmail()).toLowerCase(); });
    guests.forEach(function (g) { if (have.indexOf(g) < 0) ev.addGuest(g); });
    // Team members who were taken off this meeting come off the invite. Guests added by hand in Calendar are left alone.
    teachers.forEach(function (t) {
      var e = String(t.email || '').toLowerCase();
      if (e && have.indexOf(e) >= 0 && guests.indexOf(e) < 0) ev.removeGuest(e);
    });
    return 'Google Calendar updated.';
  } catch (e) {
    Logger.log('Calendar sync failed: ' + e);
    return 'Google Calendar could not be updated: ' + e.message;
  }
}

/** Syncs every meeting from today on. Used when the setting is switched on and after adding a run. */
function calSyncAll_(ss, settings) {
  if (!isTrue_(settings[S.CALENDAR_ON])) return '';
  var today = todayYmd_(), added = 0, problem = '';
  readMeetings_(ss, settings).forEach(function (m) {
    if (m.date < today || (m.cancelled && !m.eventId)) return;
    var said = calSync_(ss, settings, m.id);
    if (/^Added/.test(said)) added++;
    if (/could not/.test(said)) problem = said;
  });
  return problem || (added ? added + (added === 1 ? ' meeting' : ' meetings') + ' added to Google Calendar.' : 'Google Calendar is up to date.');
}

/* ------------------------------------------------------------------ */
/* Tasks                                                               */
/* ------------------------------------------------------------------ */

/** req = { id (blank for new), title, details, assignees: [names or "Everyone"], due, meetingId } */
function adminSaveTask(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var title = String(req.title || '').replace(/\s+/g, ' ').trim();
  if (!title) throw new Error('Type what needs doing.');
  var teachers = readTeachers_(ss);
  var names = [];
  (req.assignees || []).forEach(function (n) {
    if (norm_(n) === norm_(EVERYONE)) { names = [EVERYONE]; return; }
    var t = teachers.filter(function (x) { return x.name && norm_(x.name) === norm_(n); })[0];
    if (!t) throw new Error(n + ' is not on the team list.');
    if (names[0] !== EVERYONE && !hasName_(names, t.name)) names.push(t.name);
  });
  if (!names.length) throw new Error('Choose who this is for.');
  var due = '';
  if (req.due) { due = ymd_(req.due); if (!due) throw new Error('The due date does not look right.'); }
  var id = String(req.id || '');
  withLock_(function () {
    var sh = teamTab_(ss, TTAB.TASKS);
    var basics = [[line_(title, 200), block_(req.details), names.join(', '), due ? ymdToDate_(due) : '']];
    if (id) {
      var row = needRow_(sh, id, 'task');
      sh.getRange(row, TCOL.TITLE, 1, 4).setValues(basics);
    } else {
      id = newId_('T');
      var at = sh.getLastRow() + 1;
      sh.getRange(at, TCOL.ID).setValue(id);
      sh.getRange(at, TCOL.TITLE, 1, 4).setValues(basics);
      sh.getRange(at, TCOL.MEETING, 1, 3).setValues([[String(req.meetingId || '').slice(0, 20), ymdToDate_(todayYmd_()), user.name]]);
    }
    if (due) sh.getRange(id ? findRow_(sh, id) : at, TCOL.DUE).setNumberFormat('M/d/yyyy');
  });
  return { boot: bootstrap_(ss, user), message: 'Task saved.', id: id };
}

/**
 * Marks a task done or not done.
 * req = { id, done, who } where who is a name, or '*' for the whole task.
 * People tick off their own part; the team leader can tick anyone's or close the whole task.
 */
function setTaskDone(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireUser_(ss);
  var settings = readSettings_(ss);
  var who = String(req.who || user.name);
  var whole = who === '*';
  if ((whole || norm_(who) !== norm_(user.name)) && !user.isAdmin) throw new Error('You can only tick off your own tasks.');
  var message = '';
  withLock_(function () {
    var sh = teamTab_(ss, TTAB.TASKS);
    var row = needRow_(sh, req.id, 'task');
    var teachers = readTeachers_(ss);
    var task = readTasks_(ss, settings).filter(function (t) { return t.id === req.id; })[0];
    var people = taskPeople_(task, teachers);
    var doneBy = task.doneBy.slice();
    if (whole) {
      doneBy = req.done ? people.slice() : [];
    } else {
      if (!hasName_(people, who)) throw new Error('This task is not assigned to ' + who + '.');
      doneBy = doneBy.filter(function (n) { return norm_(n) !== norm_(who); });
      if (req.done) doneBy.push(who);
    }
    var allDone = req.done && (whole || people.every(function (n) { return hasName_(doneBy, n); }));
    sh.getRange(row, TCOL.STATUS, 1, 2).setValues([[allDone ? TASK_DONE : '', cell_(doneBy.join(', '))]]);
    message = req.done ? (allDone ? 'Done. Thank you!' : 'Ticked off your part. Thank you!') : 'Marked as not done.';
  });
  return { boot: bootstrap_(ss, user), message: message };
}

function adminDeleteTask(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var sh = teamTab_(ss, TTAB.TASKS);
  sh.deleteRow(needRow_(sh, req.id, 'task'));
  return { boot: bootstrap_(ss, user), message: 'Task deleted.' };
}

/** Emails whoever still has this task open, right now. */
function adminRemindTask(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var settings = readSettings_(ss);
  var teachers = readTeachers_(ss);
  var tasks = readTasks_(ss, settings);
  var task = tasks.filter(function (t) { return t.id === req.id; })[0];
  if (!task) throw new Error('That task is no longer in the sheet. Reload and try again.');
  var today = todayYmd_(), sent = [], missing = [];
  taskPending_(task, teachers).forEach(function (name) {
    var t = teacherByName_(teachers, name);
    if (!t || !t.email) { missing.push(name); return; }
    var item = { task: task, left: task.due ? daysUntil_(task.due, today) : null, isNew: false };
    sendTeamMail_(t.email, buildTaskDigest_(t, [item], settings, today, appUrl_(settings)), settings);
    sent.push(firstName_(name));
  });
  if (!sent.length) throw new Error(missing.length ? 'There is no email address for ' + missing.join(', ') + ' yet.' : 'Everyone has finished this one.');
  markAnnounced_(ss, [task.id], today);
  return { boot: bootstrap_(ss, user), message: 'Reminder sent to ' + sent.join(', ') + '.' + (missing.length ? ' No address for: ' + missing.join(', ') + '.' : '') };
}

function markAnnounced_(ss, ids, today) {
  var sh = ss.getSheetByName(TTAB.TASKS);
  if (!sh || !ids.length) return;
  ids.forEach(function (id) {
    var row = findRow_(sh, id);
    if (row) sh.getRange(row, TCOL.ANNOUNCED).setValue(ymdToDate_(today)).setNumberFormat('M/d/yyyy');
  });
}

/* ------------------------------------------------------------------ */
/* Student concerns                                                    */
/* ------------------------------------------------------------------ */

function pickFrom_(list, v, fallback) {
  var i = list.map(norm_).indexOf(norm_(v));
  return i >= 0 ? list[i] : fallback;
}

/**
 * A teacher raises a concern, or edits one of their own that is still open.
 * req = { id (blank for new), student, grade, klass, category, urgency, seeing, tried, ask }
 */
function saveConcern(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireUser_(ss);
  var settings = readSettings_(ss);
  var student = String(req.student || '').replace(/\s+/g, ' ').trim();
  if (!student) throw new Error('Add the student\'s name.');
  if (!clean_(req.seeing)) throw new Error('Describe what you are seeing.');
  var fields = [[line_(student, 120), line_(req.grade, 20), line_(req.klass, 120),
    pickFrom_(CONCERN_CATEGORIES, req.category, 'Other'), pickFrom_(CONCERN_URGENCY, req.urgency, CONCERN_URGENCY[0]),
    block_(req.seeing), block_(req.tried), block_(req.ask)]];
  var id = String(req.id || ''), isNew = !id, today = todayYmd_();
  withLock_(function () {
    var sh = concernsSheet_(true);
    if (isNew) {
      id = newId_('C');
      var at = sh.getLastRow() + 1;
      sh.getRange(at, CCOL.ID, 1, 4).setValues([[id, ymdToDate_(today), user.name, user.email]]);
      sh.getRange(at, CCOL.STUDENT, 1, 8).setValues(fields);
      sh.getRange(at, CCOL.STATUS).setValue(CONCERN_STATUS[0]);
      sh.getRange(at, CCOL.UPDATED).setValue(ymdToDate_(today));
    } else {
      var row = needRow_(sh, id, 'concern');
      var cur = sh.getRange(row, 1, 1, C_HEAD.length).getValues()[0];
      var own = String(cur[CCOL.BY_EMAIL - 1] || '').trim().toLowerCase() === user.email;
      if (!user.isAdmin && !own) throw new Error('You can only change a concern you raised.');
      if (!user.isAdmin && String(cur[CCOL.STATUS - 1]).trim() === 'Resolved') throw new Error('This concern has been resolved. Raise a new one if something has changed.');
      sh.getRange(row, CCOL.STUDENT, 1, 8).setValues(fields);
      sh.getRange(row, CCOL.UPDATED).setValue(ymdToDate_(today));
    }
  });
  if (isNew) {
    try { notifyLeadOfConcern_(settings, user, { id: id, grade: fields[0][1], category: fields[0][3], urgency: fields[0][4] }); }
    catch (e) { Logger.log('Concern notice failed: ' + e); }
  }
  var lead = String(settings[S.COORD_NAME] || '').trim();
  return {
    boot: bootstrap_(ss, user), id: id,
    message: isNew ? 'Sent to ' + (lead ? firstName_(lead) : 'the team leader') + '. Thank you for speaking up.' : 'Changes saved.'
  };
}

/** The notice deliberately leaves out the student's name and the details: those stay in the app. */
function notifyLeadOfConcern_(settings, user, c) {
  var to = String(settings[S.COORD_EMAIL] || '').trim();
  if (!to || to.toLowerCase() === user.email) return false;
  var url = linkFor_(appUrl_(settings), 'c', c.id);
  var urgent = c.urgency === 'Urgent';
  var what = 'a ' + (c.grade ? 'grade ' + c.grade + ' ' : '') + 'student (' + c.category.toLowerCase() + (urgent ? ', marked urgent' : '') + ')';
  var text = user.name + ' raised a concern about ' + what + '.\n\n' +
    'The details are in the app, not in this email.' + (url ? '\n' + url : '') + '\n';
  var html = mailWrap_('<p>' + esc_(user.name) + ' raised a concern about ' + esc_(what) + '.</p>' +
    '<p style="color:#52606d">The details are in the app, not in this email.</p>' + mailButton_(url, 'Open the concern'));
  MailApp.sendEmail({ to: to, subject: (urgent ? 'Urgent: ' : '') + 'Student concern from ' + user.name, body: text, htmlBody: html });
  return true;
}

/** req = { id, status, leadNotes, reply, notify } */
function adminUpdateConcern(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var settings = readSettings_(ss);
  var status = pickFrom_(CONCERN_STATUS, req.status, CONCERN_STATUS[0]);
  var changed = false, raiser = '', raiserName = '', raised = '';
  withLock_(function () {
    var sh = concernsSheet_(true);
    var row = needRow_(sh, req.id, 'concern');
    var cur = sh.getRange(row, 1, 1, C_HEAD.length).getValues()[0];
    raiser = String(cur[CCOL.BY_EMAIL - 1] || '').trim().toLowerCase();
    raiserName = String(cur[CCOL.BY - 1] || '').trim();
    raised = cellYmd_(cur[CCOL.RAISED - 1]);
    changed = String(cur[CCOL.STATUS - 1]).trim() !== status || clean_(cur[CCOL.REPLY - 1]) !== clean_(req.reply);
    sh.getRange(row, CCOL.STATUS, 1, 3).setValues([[status, block_(req.leadNotes), block_(req.reply)]]);
    sh.getRange(row, CCOL.UPDATED).setValue(ymdToDate_(todayYmd_()));
  });
  var told = false;
  if (req.notify && changed && raiser && raiser !== user.email) {
    try {
      var url = linkFor_(appUrl_(settings), 'c', req.id);
      var line = 'There is an update on the student concern you raised' + (raised ? ' on ' + prettyDate_(raised) : '') + '. It is now marked "' + status + '".';
      var msg = {
        subject: 'Update on the student concern you raised',
        text: 'Hi ' + firstName_(raiserName) + ',\n\n' + line + '\n\nOpen the app to read it.' + (url ? '\n' + url : '') + '\n',
        html: mailWrap_('<p>Hi ' + esc_(firstName_(raiserName)) + ',</p><p>' + esc_(line) + '</p>' + mailButton_(url, 'Open the concern'))
      };
      sendTeamMail_(raiser, msg, settings);
      told = true;
    } catch (e) { Logger.log('Concern update notice failed: ' + e); }
  }
  return { boot: bootstrap_(ss, user), message: 'Saved.' + (told ? ' ' + firstName_(raiserName) + ' has been emailed that there is an update.' : '') };
}

/** Notes on the concern who was emailed about it. req = { id, to: [names] } */
function adminLogConcernEmail(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var names = (req.to || []).map(function (n) { return String(n).replace(/\s+/g, ' ').trim().slice(0, 80); }).filter(function (n) { return n; });
  withLock_(function () {
    var sh = concernsSheet_(true);
    var row = needRow_(sh, req.id, 'concern');
    var log = clean_(sh.getRange(row, CCOL.LOG).getValue());
    var p = todayYmd_().split('-');
    var entry = MONTHS[Number(p[1]) - 1].slice(0, 3) + ' ' + Number(p[2]) + ': email drafted to ' + (names.join(', ') || 'someone');
    sh.getRange(row, CCOL.LOG).setValue(cell_((log ? log + '\n' : '') + entry));
    if (String(sh.getRange(row, CCOL.STATUS).getValue()).trim() === CONCERN_STATUS[0]) sh.getRange(row, CCOL.STATUS).setValue(CONCERN_STATUS[1]);
  });
  return { boot: bootstrap_(ss, user) };
}

function adminDeleteConcern(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var sh = concernsSheet_(true);
  sh.deleteRow(needRow_(sh, req.id, 'concern'));
  return { boot: bootstrap_(ss, user), message: 'Concern deleted.' };
}

/* ------------------------------------------------------------------ */
/* Contacts and links                                                  */
/* ------------------------------------------------------------------ */

/** Writes one row of a simple list tab. row = 0 adds; expect guards against the sheet having shifted. */
function saveListRow_(sh, row, expect, values) {
  if (row) {
    row = Number(row);
    if (row < 2 || row > sh.getLastRow() || norm_(sh.getRange(row, 1).getValue()) !== norm_(expect)) {
      throw new Error('The sheet changed since this page loaded. Reload and try again.');
    }
    if (values) sh.getRange(row, 1, 1, values.length).setValues([values]);
    else sh.deleteRow(row);
  } else {
    // Fill the first row with no name, so the starter rows from setup are used up before new ones are added.
    var names = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues() : [];
    var at = sh.getLastRow() + 1;
    for (var i = 0; i < names.length; i++) {
      if (!String(names[i][0]).trim() && (!String(names[i][1]).trim() || norm_(names[i][1]) === norm_(values[1]))) { at = i + 2; break; }
    }
    sh.getRange(at, 1, 1, values.length).setValues([values]);
  }
}

/** req = { row, expect, name, role, email, grades, notes } */
function adminSaveContact(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var name = String(req.name || '').replace(/\s+/g, ' ').trim();
  var email = String(req.email || '').trim().toLowerCase();
  if (!name) throw new Error('A name is required.');
  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('That email address does not look right.');
  var values = [line_(name, 120), pickFrom_(CONTACT_ROLES, req.role, 'Other'), email, line_(req.grades, 40), line_(req.notes, 300)];
  withLock_(function () { saveListRow_(teamTab_(ss, TTAB.CONTACTS), req.row, req.expect, values); });
  return { boot: bootstrap_(ss, user), message: 'Saved ' + name + '.' };
}

function adminRemoveContact(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  withLock_(function () { saveListRow_(teamTab_(ss, TTAB.CONTACTS), req.row, req.expect, null); });
  return { boot: bootstrap_(ss, user), message: 'Removed.' };
}

/** req = { row, expect, title, url, category, note } */
function adminSaveLink(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var title = String(req.title || '').replace(/\s+/g, ' ').trim();
  if (!title) throw new Error('Give the link a name.');
  var url = okUrl_(req.url);
  if (!url) throw new Error('Paste the link.');
  var values = [line_(title, 120), url, line_(req.category, 60) || 'General', line_(req.note, 300)];
  withLock_(function () { saveListRow_(teamTab_(ss, TTAB.LINKS), req.row, req.expect, values); });
  return { boot: bootstrap_(ss, user), message: 'Saved.' };
}

function adminRemoveLink(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  withLock_(function () { saveListRow_(teamTab_(ss, TTAB.LINKS), req.row, req.expect, null); });
  return { boot: bootstrap_(ss, user), message: 'Removed.' };
}

/* ------------------------------------------------------------------ */
/* Shared Drive folder                                                 */
/* ------------------------------------------------------------------ */

function driveFolderId_(url) {
  var s = String(url || '').trim();
  var m = s.match(/\/folders\/([\w-]{10,})/) || s.match(/[?&]id=([\w-]{10,})/) || s.match(/^([\w-]{20,})$/);
  return m ? m[1] : '';
}

/**
 * Lists what is inside the team's shared folder so the Documents page can
 * browse and search it. Walks a few levels deep, stops at a sensible size,
 * and remembers the answer for fifteen minutes.
 * req = { refresh }
 */
function getDocs(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  requireUser_(ss);
  var url = String(readSettings_(ss)[S.DRIVE_URL] || '').trim();
  var id = driveFolderId_(url);
  if (!id) return { configured: false };
  var cache = CacheService.getScriptCache();
  var key = 'docs:' + id;
  if (!(req && req.refresh)) {
    var hit = cache.get(key);
    if (hit) { try { return JSON.parse(hit); } catch (e) { /* fall through and rebuild */ } }
  }
  var out = { configured: true, rootUrl: url, rootName: '', items: [], truncated: false };
  try {
    var root = DriveApp.getFolderById(id);
    out.rootName = root.getName();
    var queue = [{ folder: root, path: '', depth: 0 }];
    var began = Date.now(), MAX = 500, MAX_DEPTH = 4;
    while (queue.length) {
      if (out.items.length >= MAX || Date.now() - began > 20000) { out.truncated = true; break; }
      var at = queue.shift();
      var folders = at.folder.getFolders();
      while (folders.hasNext() && out.items.length < MAX) {
        var f = folders.next();
        out.items.push({ name: f.getName(), url: f.getUrl(), kind: 'folder', path: at.path });
        if (at.depth + 1 < MAX_DEPTH) queue.push({ folder: f, path: (at.path ? at.path + ' / ' : '') + f.getName(), depth: at.depth + 1 });
      }
      var files = at.folder.getFiles();
      while (files.hasNext() && out.items.length < MAX) {
        var file = files.next();
        out.items.push({ name: file.getName(), url: file.getUrl(), kind: docKind_(file.getMimeType()), path: at.path, updated: cellYmd_(file.getLastUpdated()) });
      }
    }
  } catch (e2) {
    Logger.log('Drive folder could not be read: ' + e2);
    var why = String((e2 && e2.message) || e2);
    var fix = /permission|authoriz|scope/i.test(why)
      ? 'The app has not been allowed to read Google Drive yet. In the Apps Script editor, replace appsscript.json with the current one (Project Settings > "Show appsscript.json manifest file"), run "setup" once and approve the Drive permission, then deploy a new version.'
      : 'Check the link on the Admin page, and that the person who installed the app can open the folder.';
    return { configured: true, rootUrl: url, items: [], error: 'The app could not read that folder. ' + fix + ' (Google said: ' + why.slice(0, 200) + ')' };
  }
  try { cache.put(key, JSON.stringify(out), 900); } catch (e3) { /* too big to cache; it still works, just slower */ }
  return out;
}

function docKind_(mime) {
  var m = String(mime || '');
  if (m === 'application/vnd.google-apps.document' || /wordprocessing|msword/.test(m)) return 'doc';
  if (m === 'application/vnd.google-apps.spreadsheet' || /spreadsheetml|ms-excel|csv/.test(m)) return 'sheet';
  if (m === 'application/vnd.google-apps.presentation' || /presentationml|powerpoint/.test(m)) return 'slides';
  if (m === 'application/vnd.google-apps.form') return 'form';
  if (m === 'application/pdf') return 'pdf';
  if (/^image\//.test(m)) return 'image';
  if (/^video\//.test(m)) return 'video';
  return 'file';
}

/* ------------------------------------------------------------------ */
/* Email                                                               */
/* ------------------------------------------------------------------ */

function mailWrap_(inner) {
  return '<div style="font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:1.5;color:#1f2933;max-width:600px">' + inner + '</div>';
}

function mailButton_(url, label) {
  return url ? '<div style="margin:14px 0"><a href="' + esc_(url) + '" style="background:#1d4e89;color:#ffffff;text-decoration:none;padding:9px 16px;border-radius:6px;display:inline-block">' + esc_(label) + '</a></div>' : '';
}

function mailCard_(inner) {
  return '<div style="border:1px solid #d9dee4;border-radius:8px;padding:14px 16px;margin:12px 0">' + inner + '</div>';
}

function sendTeamMail_(to, msg, settings) {
  var mail = { to: to, subject: msg.subject, body: msg.text, htmlBody: msg.html };
  if (settings[S.COORD_NAME]) mail.name = String(settings[S.COORD_NAME]);
  if (settings[S.COORD_EMAIL]) mail.replyTo = String(settings[S.COORD_EMAIL]);
  MailApp.sendEmail(mail);
}

function meetingName_(m, settings) { return m.title || String(settings[S.DEPT] || 'Team') + ' meeting'; }

/** "today", "tomorrow" or "on Monday, December 21" */
function whenWords_(ymd, today) {
  var left = daysUntil_(ymd, today);
  return left === 0 ? 'today' : left === 1 ? 'tomorrow' : 'on ' + prettyDate_(ymd);
}

function dueWords_(item) {
  if (item.left === null) return 'No due date';
  if (item.left < -1) return 'Overdue by ' + (-item.left) + ' days';
  if (item.left === -1) return 'Was due yesterday';
  if (item.left === 0) return 'Due today';
  if (item.left === 1) return 'Due tomorrow';
  return 'Due ' + prettyDate_(item.task.due);
}

/** The latest earlier meeting's "For next meeting" notes, to carry into this one. */
function carriedOver_(meetings, m) {
  var prev = meetings.filter(function (x) { return !x.cancelled && x.date < m.date; }).pop();
  return prev && prev.next ? prev.next : '';
}

function nextMeetingAfter_(meetings, ymd) {
  return meetings.filter(function (x) { return !x.cancelled && x.date > ymd; })[0] || null;
}

/** dueWords_ for the middle of a sentence: "due Monday, December 14". */
function dueLower_(item) {
  var w = dueWords_(item);
  return w.charAt(0).toLowerCase() + w.slice(1);
}

function taskLinesText_(items) {
  return items.map(function (it) { return '- ' + it.task.title + ' (' + dueLower_(it) + ')'; }).join('\n');
}

function taskLinesHtml_(items) {
  return items.map(function (it) {
    var late = it.left !== null && it.left < 0;
    return '<div style="margin:6px 0"><b>' + esc_(it.task.title) + '</b>' + (it.isNew ? ' <span style="color:#1d4e89;font-size:13px">NEW</span>' : '') +
      '<br><span style="font-size:13px;color:' + (late ? '#a12b2b' : '#52606d') + '">' + esc_(dueWords_(it)) + '</span>' +
      (it.task.details ? '<div style="font-size:14px;color:#52606d">' + mdHtml_(it.task.details) + '</div>' : '') + '</div>';
  }).join('');
}

/**
 * Builds a meeting email for one person. Pure.
 * kind = 'reminder' | 'notes' | 'cancelled'
 * ctx = { person, items (that person's open tasks), actions (tasks from this meeting), carry, next, settings, today, appUrl }
 */
function buildMeetingEmail_(kind, m, ctx) {
  var settings = ctx.settings, name = meetingName_(m, settings);
  var coord = String(settings[S.COORD_NAME] || '').trim();
  var url = linkFor_(ctx.appUrl, 'm', m.id);
  var first = firstName_(ctx.person && ctx.person.name);
  var whenLine = prettyDate_(m.date) + ', ' + timeRange_(m) + (m.location ? ', ' + m.location : '');
  var sign = '\n\nThanks!' + (coord ? '\n' + coord : '');
  var signHtml = '<p>Thanks!' + (coord ? '<br>' + esc_(coord) : '') + '</p>';
  var subject, text, html;

  if (kind === 'cancelled') {
    subject = 'Cancelled: ' + name + ' ' + whenWords_(m.date, ctx.today);
    var after = ctx.next ? 'Our next meeting is ' + prettyDate_(ctx.next.date) + ' at ' + prettyTime_(ctx.next.start) + '.' : '';
    text = 'Hi ' + first + ',\n\nThe ' + name + ' ' + whenWords_(m.date, ctx.today) + ' is cancelled.' + (after ? ' ' + after : '') + sign;
    html = mailWrap_('<p>Hi ' + esc_(first) + ',</p><p>The ' + esc_(name) + ' ' + esc_(whenWords_(m.date, ctx.today)) + ' is <b>cancelled</b>.' +
      (after ? ' ' + esc_(after) : '') + '</p>' + signHtml);
    return { subject: subject, text: text, html: html };
  }

  var mine = ctx.items || [];
  if (kind === 'notes') {
    var actions = ctx.actions || [];
    subject = 'Notes from the ' + name + ', ' + prettyDate_(m.date);
    text = 'Hi ' + first + ',\n\nHere are the notes from our meeting on ' + prettyDate_(m.date) + '.\n\n' +
      (m.minutes ? m.minutes + '\n\n' : '') +
      (actions.length ? 'Action items:\n' + actions.map(function (a) { return '- ' + a.title + ' - ' + a.who + (a.due ? ' - due ' + prettyDate_(a.due) : ''); }).join('\n') + '\n\n' : '') +
      (m.next ? 'For next meeting:\n' + m.next + '\n\n' : '') +
      (ctx.next ? 'Next meeting: ' + prettyDate_(ctx.next.date) + ' at ' + prettyTime_(ctx.next.start) + '\n\n' : '') +
      (url ? 'Full notes: ' + url : '') + sign;
    html = mailWrap_('<p>Hi ' + esc_(first) + ',</p><p>Here are the notes from our meeting on ' + esc_(prettyDate_(m.date)) + '.</p>' +
      (m.minutes ? mailCard_('<div style="font-weight:bold;margin-bottom:6px">Minutes</div>' + mdHtml_(m.minutes)) : '') +
      (actions.length ? mailCard_('<div style="font-weight:bold;margin-bottom:6px">Action items</div>' + actions.map(function (a) {
        return '<div style="margin:6px 0"><b>' + esc_(a.title) + '</b><br><span style="font-size:13px;color:#52606d">' + esc_(a.who) +
          (a.due ? ' &middot; due ' + esc_(prettyDate_(a.due)) : '') + '</span></div>';
      }).join('')) : '') +
      (m.next ? mailCard_('<div style="font-weight:bold;margin-bottom:6px">For next meeting</div>' + mdHtml_(m.next)) : '') +
      (ctx.next ? '<p><b>Next meeting:</b> ' + esc_(prettyDate_(ctx.next.date)) + ' at ' + esc_(prettyTime_(ctx.next.start)) + '</p>' : '') +
      mailButton_(url, 'Open the full notes') + signHtml);
    return { subject: subject, text: text, html: html };
  }

  subject = name + ' ' + whenWords_(m.date, ctx.today) + ' at ' + prettyTime_(m.start);
  var agendaText = m.agenda || '';
  text = 'Hi ' + first + ',\n\nOur next ' + name + ' is ' + whenWords_(m.date, ctx.today) + '.\n\n' + whenLine + '\n\n' +
    (agendaText ? 'Agenda so far:\n' + agendaText + '\n\n' : 'There is no agenda yet. Add anything you would like to talk about.\n\n') +
    (ctx.carry ? 'From last time:\n' + ctx.carry + '\n\n' : '') +
    (mine.length ? 'Your open tasks:\n' + taskLinesText_(mine) + '\n\n' : '') +
    (url ? 'Agenda and notes: ' + url : '') + sign;
  html = mailWrap_('<p>Hi ' + esc_(first) + ',</p><p>Our next ' + esc_(name) + ' is ' + esc_(whenWords_(m.date, ctx.today)) + '.</p>' +
    mailCard_('<div style="font-weight:bold">' + esc_(prettyDate_(m.date)) + '</div><div style="color:#52606d">' + esc_(timeRange_(m)) +
      (m.location ? ' &middot; ' + esc_(m.location) : '') + '</div>') +
    (agendaText ? mailCard_('<div style="font-weight:bold;margin-bottom:6px">Agenda so far</div>' + mdHtml_(agendaText))
      : '<p style="color:#52606d">There is no agenda yet. Add anything you would like to talk about.</p>') +
    (ctx.carry ? mailCard_('<div style="font-weight:bold;margin-bottom:6px">From last time</div>' + mdHtml_(ctx.carry)) : '') +
    mailButton_(url, 'Open the agenda') +
    (mine.length ? mailCard_('<div style="font-weight:bold;margin-bottom:6px">Your open tasks</div>' + taskLinesHtml_(mine)) : '') + signHtml);
  return { subject: subject, text: text, html: html };
}

function openItemsFor_(tasks, teachers, name, today) {
  return tasks.filter(function (t) { return hasName_(taskPending_(t, teachers), name); }).map(function (t) {
    return { task: t, left: t.due ? daysUntil_(t.due, today) : null, isNew: !t.announced };
  }).sort(function (a, b) { return (a.left === null ? 9999 : a.left) - (b.left === null ? 9999 : b.left); });
}

/** Sends one kind of meeting email to everyone on the team with an address. */
function sendMeetingMail_(ss, settings, id, kind) {
  var meetings = readMeetings_(ss, settings);
  var m = meetings.filter(function (x) { return x.id === id; })[0];
  if (!m) throw new Error('That meeting is no longer in the sheet. Reload and try again.');
  var teachers = readTeachers_(ss), tasks = readTasks_(ss, settings), today = todayYmd_();
  var actions = tasks.filter(function (t) { return t.meetingId === m.id; }).map(function (t) {
    var people = hasName_(t.assignees, EVERYONE) ? EVERYONE : t.assignees.map(firstName_).join(', ');
    return { title: t.title, who: people, due: t.due };
  });
  var sent = 0, missing = [];
  meetingPeople_(m, teachers).forEach(function (t) {
    if (!t.email) { missing.push(t.name); return; }
    var msg = buildMeetingEmail_(kind, m, {
      person: t, items: openItemsFor_(tasks, teachers, t.name, today), actions: actions,
      carry: carriedOver_(meetings, m), next: nextMeetingAfter_(meetings, m.date),
      settings: settings, today: today, appUrl: appUrl_(settings)
    });
    sendTeamMail_(t.email, msg, settings);
    sent++;
  });
  if (kind === 'notes' && sent) {
    var sh = ss.getSheetByName(TTAB.MEETINGS);
    sh.getRange(findRow_(sh, m.id), MCOL.NOTES_SENT).setValue(ymdToDate_(today)).setNumberFormat('M/d/yyyy');
    markAnnounced_(ss, tasks.filter(function (t) { return t.meetingId === m.id && !t.announced; }).map(function (t) { return t.id; }), today);
  }
  return { sent: sent, missing: missing };
}

/** Which meetings need a reminder today. Pure. */
function planMeetingReminders_(meetings, settings, today) {
  var days = parseDays_(settings[S.MEETING_DAYS], [3, 0]);
  return meetings.filter(function (m) {
    if (m.cancelled) return false;
    var left = daysUntil_(m.date, today);
    return days.indexOf(left) >= 0 && parseDays_(m.reminded, []).indexOf(left) < 0;
  }).map(function (m) { return { meeting: m, left: daysUntil_(m.date, today) }; });
}

/**
 * Works out who gets a task email today. Pure.
 * A person is emailed when they have a task that is new, hits a reminder day,
 * went overdue yesterday, or (on Mondays) is still overdue. The email then
 * lists everything they have open, so there is never more than one a day.
 */
function planTaskDigests_(tasks, teachers, settings, today) {
  var days = parseDays_(settings[S.TASK_DAYS], [2, 0]);
  var monday = dow_(today) === 1;
  var sends = [], problems = [], announce = {};
  teachers.filter(function (t) { return t.active && t.name; }).forEach(function (t) {
    var items = openItemsFor_(tasks, teachers, t.name, today);
    var due = items.filter(function (it) {
      return it.isNew || (it.left !== null && (days.indexOf(it.left) >= 0 || it.left === -1 || (it.left < 0 && monday)));
    });
    if (!due.length) return;
    if (!t.email) { problems.push(t.name); return; }
    items.forEach(function (it) { if (it.isNew) announce[it.task.id] = true; });
    sends.push({ teacher: t, items: items });
  });
  var open = tasks.filter(function (t) { return taskPending_(t, teachers).length; });
  var newlyLate = open.filter(function (t) { return t.due && daysUntil_(t.due, today) === -1; });
  return {
    sends: sends, problems: problems, announce: Object.keys(announce),
    lead: (monday && open.length) || newlyLate.length ? open : []
  };
}

/** Builds one person's task email. Pure. */
function buildTaskDigest_(teacher, items, settings, today, appUrl) {
  var dept = String(settings[S.DEPT] || 'Team');
  var coord = String(settings[S.COORD_NAME] || '').trim();
  var late = items.filter(function (it) { return it.left !== null && it.left < 0; });
  var now = items.filter(function (it) { return it.left === 0; });
  var fresh = items.filter(function (it) { return it.isNew; });
  var subject;
  if (late.length) subject = dept + ' tasks: ' + late.length + ' overdue';
  else if (now.length) subject = now.length === 1 ? dept + ' task due today: ' + now[0].task.title : dept + ' tasks: ' + now.length + ' due today';
  else if (fresh.length) subject = fresh.length === 1 ? 'New ' + dept + ' task: ' + fresh[0].task.title : fresh.length + ' new ' + dept + ' tasks';
  else subject = items.length === 1 ? dept + ' task: ' + items[0].task.title + ' (' + dueLower_(items[0]) + ')' : 'Your ' + dept + ' tasks';
  var url = linkFor_(appUrl, 'p', 'tasks');
  var intro = items.length === 1 ? 'Here is the task you have open for ' + dept + '.' : 'Here are the ' + items.length + ' tasks you have open for ' + dept + '.';
  var outro = 'Tick each one off in the app when it is done and the reminders stop.';
  var text = 'Hi ' + firstName_(teacher.name) + ',\n\n' + intro + '\n\n' + taskLinesText_(items) + '\n\n' + outro + (url ? '\n' + url : '') +
    '\n\nThanks!' + (coord ? '\n' + coord : '');
  var html = mailWrap_('<p>Hi ' + esc_(firstName_(teacher.name)) + ',</p><p>' + esc_(intro) + '</p>' + mailCard_(taskLinesHtml_(items)) +
    '<p style="color:#52606d">' + esc_(outro) + '</p>' + mailButton_(url, 'Open my tasks') + '<p>Thanks!' + (coord ? '<br>' + esc_(coord) : '') + '</p>');
  return { subject: subject, text: text, html: html };
}

/** Builds the team leader's summary of everything still open. Pure. */
function buildLeadSummary_(open, teachers, settings, today, appUrl) {
  var dept = String(settings[S.DEPT] || 'Team');
  var rows = open.map(function (t) {
    return { task: t, left: t.due ? daysUntil_(t.due, today) : null, isNew: false, who: taskPending_(t, teachers).map(firstName_).join(', ') };
  }).sort(function (a, b) { return (a.left === null ? 9999 : a.left) - (b.left === null ? 9999 : b.left); });
  var late = rows.filter(function (r) { return r.left !== null && r.left < 0; }).length;
  var url = linkFor_(appUrl, 'p', 'tasks');
  return {
    subject: dept + ' team tasks: ' + rows.length + ' open' + (late ? ', ' + late + ' overdue' : ''),
    text: 'Open tasks across the team:\n\n' + rows.map(function (r) {
      return '- ' + r.task.title + ' (' + dueLower_(r) + ') - waiting on ' + r.who;
    }).join('\n') + (url ? '\n\n' + url : '') + '\n',
    html: mailWrap_('<p>Open tasks across the team:</p>' + mailCard_(rows.map(function (r) {
      var isLate = r.left !== null && r.left < 0;
      return '<div style="margin:8px 0"><b>' + esc_(r.task.title) + '</b><br><span style="font-size:13px;color:' + (isLate ? '#a12b2b' : '#52606d') + '">' +
        esc_(dueWords_(r)) + '</span><span style="font-size:13px;color:#52606d"> &middot; waiting on ' + esc_(r.who) + '</span></div>';
    }).join('')) + mailButton_(url, 'Open tasks'))
  };
}

/** The meeting and task half of the morning job. */
function runTeamDaily_(force) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var settings = readSettings_(ss);
  var today = todayYmd_();
  var said = [];

  if (isTrue_(settings[S.MEETING_EMAILS])) {
    var plan = planMeetingReminders_(readMeetings_(ss, settings), settings, today);
    var sh = ss.getSheetByName(TTAB.MEETINGS);
    plan.forEach(function (p) {
      var res = sendMeetingMail_(ss, settings, p.meeting.id, 'reminder');
      // Recorded on the meeting's own row, so a second run on the same day cannot send it twice.
      sh.getRange(findRow_(sh, p.meeting.id), MCOL.REMINDED).setNumberFormat('@')
        .setValue(parseDays_(p.meeting.reminded, []).concat([p.left]).join(', '));
      said.push('Meeting reminder sent to ' + res.sent + '.');
    });
    if (!plan.length) said.push('No meeting reminders are due today.');
  } else {
    said.push('Meeting emails are switched off.');
  }

  if (isTrue_(settings[S.TASK_EMAILS])) {
    var props = PropertiesService.getScriptProperties();
    if (!force && props.getProperty('lastTaskRun') === today) {
      said.push('Task emails already went out today.');
    } else {
      props.setProperty('lastTaskRun', today);
      var teachers = readTeachers_(ss);
      var tp = planTaskDigests_(readTasks_(ss, settings), teachers, settings, today);
      var appUrl = appUrl_(settings);
      tp.sends.forEach(function (s) { sendTeamMail_(s.teacher.email, buildTaskDigest_(s.teacher, s.items, settings, today, appUrl), settings); });
      markAnnounced_(ss, tp.announce, today);
      var lead = String(settings[S.COORD_EMAIL] || '').trim();
      if (lead && tp.lead.length) {
        var sum = buildLeadSummary_(tp.lead, teachers, settings, today, appUrl);
        if (tp.problems.length) {
          sum.text += '\nNot emailed, because there is no address for: ' + tp.problems.join(', ') + '\n';
          sum.html += mailWrap_('<p style="color:#a12b2b">Not emailed, because there is no address for: ' + esc_(tp.problems.join(', ')) + '</p>');
        }
        MailApp.sendEmail({ to: lead, subject: sum.subject, body: sum.text, htmlBody: sum.html });
      }
      said.push(tp.sends.length ? 'Task emails sent to ' + tp.sends.map(function (s) { return firstName_(s.teacher.name); }).join(', ') + '.' : 'No task emails are due today.');
    }
  } else {
    said.push('Task emails are switched off.');
  }
  return { message: said.join(' ') };
}

/* ------------------------------------------------------------------ */
/* Holiday gift swap (a temporary page)                                */
/* ------------------------------------------------------------------ */

/**
 * The swap is kept in the script properties, not in the sheet, so nobody can
 * read who has whom by opening a tab. Each person is only ever sent their own
 * match. Ending the swap deletes it and the page disappears.
 * Stored as { limit, when, note, people: [names], pairs: { giver: receiver }, drawn, emailed }
 */
var SWAP_KEY = 'giftSwap';

function readSwap_() {
  var raw = PropertiesService.getScriptProperties().getProperty(SWAP_KEY);
  if (!raw) return null;
  try { var s = JSON.parse(raw); return s && s.pairs ? s : null; } catch (e) { return null; }
}

function writeSwap_(s) { PropertiesService.getScriptProperties().setProperty(SWAP_KEY, JSON.stringify(s)); }

/** What one person is allowed to see: the rules, who is in, and their own match. Never the whole list. */
function swapBoot_(user) {
  var s = readSwap_();
  if (!s) return null;
  var me = s.people.filter(function (n) { return norm_(n) === norm_(user.name); })[0];
  var out = { limit: s.limit, when: s.when, note: s.note, people: s.people, inIt: !!me, mine: me ? s.pairs[me] : '', drawn: s.drawn, emailed: s.emailed || '' };
  if (user.isAdmin) out.pending = Object.keys(s.pending || {});      // who still needs telling about a change
  return out;
}

/**
 * Takes people out of the loop and puts new ones in, moving as few matches as
 * possible. When someone leaves, whoever had them takes over the person they
 * had: one match changes. When someone joins, they slot in between one
 * existing pair: one match changes and the newcomer gets one. Returns
 * { name: 'changed' | 'new' } for everyone whose match is different.
 */
function swapAmend_(pairs, leaving, joining) {
  var touched = {};
  leaving.forEach(function (x) {
    var giver = Object.keys(pairs).filter(function (n) { return pairs[n] === x; })[0];
    pairs[giver] = pairs[x];
    delete pairs[x];
    delete touched[x];
    if (!touched[giver]) touched[giver] = 'changed';
  });
  joining.forEach(function (x) {
    var givers = Object.keys(pairs);
    var giver = givers[Math.floor(Math.random() * givers.length)];
    pairs[x] = pairs[giver];
    pairs[giver] = x;
    touched[x] = 'new';
    if (!touched[giver]) touched[giver] = 'changed';
  });
  return touched;
}

/** Gives every name one other name, in a single loop, so nobody draws themselves. */
function swapDraw_(names) {
  var a = names.slice();
  for (var i = a.length - 1; i > 0; i--) {
    var j = Math.floor(Math.random() * (i + 1));
    var t = a[i]; a[i] = a[j]; a[j] = t;
  }
  var pairs = {};
  a.forEach(function (n, k) { pairs[n] = a[(k + 1) % a.length]; });
  return pairs;
}

/**
 * Starts the swap or changes its rules.
 * req = { people: [names], limit, when, note, redraw }
 * Changing who is in moves as few matches as possible (see swapAmend_).
 * Everyone is only drawn again when redraw is true.
 */
function adminSwapSave(req) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var settings = readSettings_(ss);
  var asked = req.people instanceof Array ? req.people : [];
  var people = readTeachers_(ss).filter(function (t) { return t.active && t.name && hasName_(asked, t.name); }).map(function (t) { return t.name; });
  if (people.length < 3) throw new Error('A gift swap needs at least three people.');
  var limit = line_(req.limit, 20) || '$40';
  if (/^\d+(\.\d\d)?$/.test(limit)) limit = '$' + limit;
  var next = readMeetings_(ss, settings).filter(function (m) { return !m.cancelled && m.date >= todayYmd_(); })[0];
  var when = line_(req.when, 140) || ('at our next meeting' + (next ? ' on ' + prettyDate_(next.date) : ''));
  var old = readSwap_();
  var rules = { limit: limit, when: when, note: clean_(req.note).slice(0, 600), people: people };
  if (!old || req.redraw) {
    rules.pairs = swapDraw_(people); rules.drawn = todayYmd_(); rules.emailed = ''; rules.pending = {};
    writeSwap_(rules);
    return { boot: bootstrap_(ss, user), message: 'Names drawn for ' + people.length + ' people. Nobody has been emailed yet.' };
  }
  var leaving = old.people.filter(function (n) { return !hasName_(people, n); });
  var joining = people.filter(function (n) { return !hasName_(old.people, n); });
  var touched = swapAmend_(old.pairs, leaving, joining);
  var pending = old.pending || {};
  leaving.forEach(function (n) { delete pending[n]; });
  // Before the first email goes out nobody knows their match, so there is nobody to update.
  if (old.emailed) Object.keys(touched).forEach(function (n) { if (pending[n] !== 'new') pending[n] = touched[n]; });
  rules.pairs = old.pairs; rules.drawn = old.drawn; rules.emailed = old.emailed || ''; rules.pending = pending;
  writeSwap_(rules);
  var said = [];
  if (leaving.length) said.push(leaving.map(firstName_).join(', ') + (leaving.length === 1 ? ' is out.' : ' are out.'));
  if (joining.length) said.push(joining.map(firstName_).join(', ') + (joining.length === 1 ? ' is in.' : ' are in.'));
  var need = Object.keys(pending);
  if (need.length && (leaving.length || joining.length)) said.push(need.map(firstName_).join(', ') + (need.length === 1 ? ' needs' : ' need') + ' an update email.');
  return { boot: bootstrap_(ss, user), message: said.length ? said.join(' ') : 'Gift swap rules saved.' };
}

/** Every match, for the team leader only, and only when asked for. */
function adminSwapList() {
  requireAdmin_(SpreadsheetApp.getActiveSpreadsheet());
  var swap = readSwap_();
  if (!swap) throw new Error('There is no gift swap set up.');
  return { pairs: swap.people.map(function (n) { return { from: n, to: swap.pairs[n] }; }) };
}

function buildSwapEmail_(name, target, swap, settings, appUrl, update) {
  var coord = String(settings[S.COORD_NAME] || '').trim();
  var url = linkFor_(appUrl, 'p', 'swap');
  var rules = ['Spend up to ' + swap.limit + '.', 'Bring your gift ' + swap.when + '.', 'Keep it a secret until then!'];
  var why = 'There has been a small change to who is in the gift swap, so a few names shifted. Sorry for the switch!';
  var text = 'Hi ' + firstName_(name) + ',\n\n' + (update ? why + '\n\nYour new person is: ' : 'The names are drawn for our holiday gift swap.\n\nThis year you drew: ') + target + '\n\n' +
    rules.map(function (r) { return '- ' + r; }).join('\n') + (swap.note ? '\n\n' + swap.note : '') + (url ? '\n\n' + url : '') + '\n\nHappy holidays!' + (coord ? '\n' + coord : '');
  // Email programs drop most styling, so the holiday look is plain colours, borders and emoji only.
  var lights = '&#128308; &#128993; &#128994; &#128309; &#128308; &#128993; &#128994; &#128309; &#128308; &#128993; &#128994; &#128309;';
  var html = mailWrap_(
    '<div style="background:#14532d;border-radius:12px;padding:16px 18px 26px;text-align:center;color:#ffffff">' +
      '<div style="font-size:11px;letter-spacing:6px;line-height:1">' + lights + '</div>' +
      '<div style="color:#fde68a;font-size:13px;font-weight:bold;letter-spacing:1px;margin-top:18px">&#10052; HOLIDAY GIFT SWAP &#10052;</div>' +
      '<div style="font-size:21px;font-weight:bold;margin:6px 0 14px">Hi ' + esc_(firstName_(name)) + (update ? ', your new person is' : ', this year you drew') + '</div>' +
      '<div style="display:inline-block;background:#ffffff;color:#14532d;border:3px dashed #c0392b;border-radius:12px;padding:10px 26px;font-size:26px;font-weight:bold">&#127873; ' + esc_(target) + '</div>' +
    '</div>' + (update ? '<p>' + esc_(why) + '</p>' : '') +
    '<div style="border:1px solid #d9dee4;border-left:5px solid #c0392b;border-radius:8px;padding:12px 16px;margin:14px 0">' +
      '<div style="font-weight:bold;color:#14532d;margin-bottom:4px">&#10024; The rules</div>' +
      '<ul style="padding-left:20px;margin:0">' + rules.map(function (r) { return '<li>' + esc_(r) + '</li>'; }).join('') + '</ul></div>' +
    (swap.note ? '<p>' + esc_(swap.note).replace(/\n/g, '<br>') + '</p>' : '') +
    (url ? '<div style="margin:14px 0;text-align:center"><a href="' + esc_(url) + '" style="background:#c0392b;color:#ffffff;text-decoration:none;padding:10px 20px;border-radius:6px;display:inline-block;font-weight:bold">Open the gift swap page</a></div>' : '') +
    '<p style="text-align:center">&#10052; Happy holidays! &#10052;' + (coord ? '<br>' + esc_(coord) : '') + '</p>');
  return { subject: update ? 'Gift swap update: you have a new person' : 'Holiday gift swap ' + swap.when + '! Find out who you got', text: text, html: html };
}

/** Emails each person in the swap their own match. */
function adminSwapEmail() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var settings = readSettings_(ss);
  var swap = readSwap_();
  if (!swap) throw new Error('There is no gift swap set up.');
  var teachers = readTeachers_(ss), appUrl = appUrl_(settings), sent = 0, missing = [];
  swap.people.forEach(function (name) {
    var t = teachers.filter(function (x) { return norm_(x.name) === norm_(name); })[0];
    if (!t || !t.email) { missing.push(name); return; }
    sendTeamMail_(t.email, buildSwapEmail_(name, swap.pairs[name], swap, settings, appUrl), settings);
    sent++;
  });
  if (!sent) throw new Error('Nobody in the swap has an email address yet. Add them on the Admin page.');
  swap.emailed = todayYmd_();
  swap.pending = {};
  writeSwap_(swap);
  return {
    boot: bootstrap_(ss, user),
    message: 'Emailed ' + sent + (sent === 1 ? ' person' : ' people') + ' their match.' + (missing.length ? ' No address for: ' + missing.join(', ') + '. They can see theirs on the Gift swap page.' : '')
  };
}

/** Emails only the people whose match changed since the last email. */
function adminSwapEmailChanged() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  var settings = readSettings_(ss);
  var swap = readSwap_();
  if (!swap) throw new Error('There is no gift swap set up.');
  var pending = swap.pending || {}, names = Object.keys(pending);
  if (!names.length) throw new Error('Nobody is waiting on an update.');
  var teachers = readTeachers_(ss), appUrl = appUrl_(settings), sent = [], missing = [];
  names.forEach(function (name) {
    var t = teachers.filter(function (x) { return norm_(x.name) === norm_(name); })[0];
    if (!t || !t.email) { missing.push(name); return; }
    sendTeamMail_(t.email, buildSwapEmail_(name, swap.pairs[name], swap, settings, appUrl, pending[name] !== 'new'), settings);
    sent.push(name);
    delete pending[name];
  });
  if (!sent.length) throw new Error('No email address for ' + missing.join(', ') + '. Add it on the Admin page, or tell them in person.');
  swap.pending = pending;
  writeSwap_(swap);
  return {
    boot: bootstrap_(ss, user),
    message: 'Update sent to ' + sent.map(firstName_).join(', ') + '.' + (missing.length ? ' No address for: ' + missing.join(', ') + '.' : '')
  };
}

/** Ends the swap: the matches are deleted and the page goes away. */
function adminSwapEnd() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = requireAdmin_(ss);
  PropertiesService.getScriptProperties().deleteProperty(SWAP_KEY);
  return { boot: bootstrap_(ss, user), message: 'The gift swap is closed and its page is gone.' };
}
