// Run with: node --test test/code.test.js
const test = require('node:test');
const assert = require('node:assert');
const { load } = require('./fake-gas');

const d = (y, m, day) => new Date(y, m - 1, day, 12);

function fixture() {
  return {
    SOTW: [
      ['Owner', 'Status', 'Due date', 'Grade Level', 'Student Name', 'Write Up'],
      ['Ana Ruiz', 'Completed', d(2026, 12, 2), 6, 'Pat Example', 'Pat is great.'],
      ['Ben Stone', 'Not started', d(2026, 12, 2), 7, '', ''],
      ['Cy Young', 'Completed', d(2026, 12, 2), 8, 'Lee Sample', 'Lee works hard.'],
      ['Ana Ruiz', 'Not started', d(2026, 12, 9), 6, '', ''],
      ['Ben Stone', 'Not started', d(2026, 12, 9), 7, '', ''],
      ['Cy Young', 'Not started', d(2026, 12, 9), 8, '', ''],
      ['Ana Ruiz', 'Not started', '', 6, '', '']
    ],
    SOTM: [
      [8, 'Status', 'Due date', 'Grade Level', 'Student Name', 'Write Up'],
      ['Cy Young', 'Completed', 'Oct 2nd', 6, 'Sam Test', 'Sam is kind.'],
      ['Ana Ruiz', 'Completed', 'Oct 2nd', 7, 'Kit Demo', 'Kit is kind.'],
      ['Ben Stone', 'Completed', 'Oct 2nd', 8, 'Jo Mock', 'Jo is kind.'],
      ['Cy Young', 'Not started', '', 6, '', ''],
      ['Ana Ruiz', 'Not started', '', '', '', ''],
      ['Ben Stone', 'Not started', '', '', '', '']
    ]
  };
}

function ready(opts) {
  const env = load(fixture(), Object.assign({ owner: 'cyoung@school.org', activeUser: 'cyoung@school.org' }, opts));
  env.ctx.setup();
  const t = env.sheets.Teachers;
  t.getRange(2, 2).setValue('aruiz@school.org');
  t.getRange(3, 2).setValue('bstone@school.org');
  return env;
}

test('parseDue_ reads real dates and hand-typed ones', () => {
  const { ctx } = load(fixture());
  assert.equal(ctx.parseDue_(d(2026, 9, 23), 2026), '2026-09-23');
  assert.equal(ctx.parseDue_('Oct 2nd', 2026), '2026-10-02');
  assert.equal(ctx.parseDue_('Dec 1st', 2026), '2026-12-01');
  assert.equal(ctx.parseDue_('Feb 3', 2026), '2027-02-03');
  assert.equal(ctx.parseDue_('1/6', 2026), '2027-01-06');
  assert.equal(ctx.parseDue_('3/4/27', 2026), '2027-03-04');
  assert.equal(ctx.parseDue_('', 2026), '');
  assert.equal(ctx.parseDue_('soon', 2026), '');
});

test('setup builds the Teachers tab, finds the admin and fills SOTM gaps', () => {
  const env = ready();
  const t = env.sheets.Teachers.data;
  assert.deepEqual(t.slice(1).map(r => r[0]), ['Ana Ruiz', 'Ben Stone', 'Cy Young']);
  assert.deepEqual(t[3].slice(0, 4), ['Cy Young', 'cyoung@school.org', 'Admin', true]);
  const m = env.sheets.SOTM.data;
  assert.equal(m[0][0], 'Owner');
  assert.equal(m[1][7], 'September 2026');
  assert.equal(m[4][7], 'October 2026');
  assert.equal(m[5][3], 7);
  assert.equal(m[6][3], 8);
  assert.equal(env.ctx.parseDue_(m[4][2], 2026), '2026-11-02'); // Nov 1 2026 is a Sunday
  assert.equal(m[1][2], 'Oct 2nd');                              // existing values untouched
  assert.equal(env.triggers.length, 1);
  env.ctx.setup();
  assert.equal(env.triggers.length, 1);
  assert.equal(env.sheets.Teachers.data.length, 4);
});

test('only listed teachers get in; only admins see emails and settings', () => {
  const env = ready();
  env.who.active = 'stranger@school.org';
  assert.throws(() => env.ctx.getBootstrap(), /not on the team list/);
  env.who.active = '';
  assert.throws(() => env.ctx.getBootstrap(), /not on the team list/);
  env.who.active = 'aruiz@school.org';
  const boot = env.ctx.getBootstrap();
  assert.equal(boot.me.name, 'Ana Ruiz');
  assert.equal(boot.me.isAdmin, false);
  assert.equal(boot.teachers, undefined);
  assert.equal(boot.settings, undefined);
  assert.equal(boot.assignments.filter(a => a.type === 'SOTW').length, 6); // undated row skipped
  assert.throws(() => env.ctx.adminSaveSettings({ 'Emails enabled': true }), /Only the team leader/);
  env.sheets.Teachers.getRange(2, 4).setValue(false);
  assert.throws(() => env.ctx.getBootstrap(), /not on the team list/);
});

test('a teacher can save their own row but not someone else\'s', () => {
  const env = ready({ activeUser: 'aruiz@school.org' });
  const expect = { owner: 'Ana Ruiz', due: '2026-12-09' };
  let res = env.ctx.saveNomination({ id: 'SOTW:5', expect, student: 'New Kid', writeup: '', submit: false });
  assert.equal(env.sheets.SOTW.data[4][1], 'Started');
  assert.throws(() => env.ctx.saveNomination({ id: 'SOTW:5', expect, student: 'New Kid', writeup: '', submit: true }), /both/);
  res = env.ctx.saveNomination({ id: 'SOTW:5', expect, student: ' New  Kid ', writeup: 'Great week.', submit: true });
  assert.deepEqual(env.sheets.SOTW.data[4].slice(1, 6).map(String), ['Completed', String(d(2026, 12, 9)), '6', 'New Kid', 'Great week.']);
  assert.match(res.message, /Submitted/);
  assert.throws(() => env.ctx.saveNomination({ id: 'SOTW:6', expect: { owner: 'Ben Stone', due: '2026-12-09' }, student: 'X Y', writeup: 'z', submit: true }), /assigned to Ben Stone/);
  assert.throws(() => env.ctx.saveNomination({ id: 'SOTW:5', expect: { owner: 'Ana Ruiz', due: '2026-12-02' }, student: 'X Y', writeup: 'z', submit: true }), /sheet changed/);
});

test('reminders go to the right people on the right days', () => {
  const env = ready();
  const c = env.ctx;
  const settings = c.readSettings_(c.SpreadsheetApp.getActiveSpreadsheet());
  const plan = day => c.planReminders_(c.readAssignments_(c.SpreadsheetApp.getActiveSpreadsheet(), settings), c.readTeachers_(c.SpreadsheetApp.getActiveSpreadsheet()), settings, day);
  // Friday Dec 4 = 5 days before Wed Dec 9: all three owners.
  assert.deepEqual(plan('2026-12-04').sends.map(s => s.teacher.email), ['aruiz@school.org', 'bstone@school.org', 'cyoung@school.org']);
  assert.equal(plan('2026-12-05').sends.length, 0);
  assert.equal(plan('2026-12-08').sends.length, 0); // no day-before nag by default
  assert.equal(plan('2026-12-09').sends.length, 3);
  // Thursday after Dec 2: digest for that week, no nagging of completed rows.
  const thu = plan('2026-12-03');
  assert.deepEqual(JSON.parse(JSON.stringify(thu.digests)), [{ type: 'SOTW', due: '2026-12-02' }]);
  // A teacher with no email is reported, not silently skipped.
  env.sheets.Teachers.getRange(3, 2).setValue('');
  const p = plan('2026-12-09');
  assert.equal(p.sends.length, 2);
  assert.match(p.problems[0], /Ben Stone/);
});

test('nothing is emailed while emails are switched off', () => {
  const env = ready();
  assert.match(env.ctx.runDaily_(true).message, /switched off/);
  assert.equal(env.mail.length, 0);
});

test('reminder email has a deep link and the digest fires when the last pick lands', () => {
  const env = ready();
  const c = env.ctx;
  c.adminSaveSettings({ 'Emails enabled': true, 'App URL': 'https://app.example/exec' });
  c.adminRemind({ id: 'SOTW:6' });
  assert.equal(env.mail[0].to, 'bstone@school.org');
  assert.match(env.mail[0].htmlBody, /https:\/\/app\.example\/exec\?a=SOTW%3A6/);
  assert.match(env.mail[0].subject, /Student of the Week/);
  env.mail.length = 0;
  const due = '2026-12-09';
  c.saveNomination({ id: 'SOTW:5', expect: { owner: 'Ana Ruiz', due }, student: 'A One', writeup: 'w', submit: true });
  c.saveNomination({ id: 'SOTW:6', expect: { owner: 'Ben Stone', due }, student: 'B Two', writeup: 'w', submit: true });
  assert.equal(env.mail.length, 0);
  c.saveNomination({ id: 'SOTW:7', expect: { owner: 'Cy Young', due }, student: 'C Three', writeup: 'w', submit: true });
  assert.equal(env.mail.length, 1);
  assert.equal(env.mail[0].to, 'cyoung@school.org');
  assert.match(env.mail[0].subject, /all 3 in/);
  c.saveNomination({ id: 'SOTW:7', expect: { owner: 'Cy Young', due }, student: 'C Three', writeup: 'w2', submit: true });
  assert.equal(env.mail.length, 1); // not sent twice
});

test('pre-filled form links', () => {
  const { ctx } = load(fixture());
  const a = { student: "April O'Mara", writeup: 'Kind & focused.', owner: 'Ana Ruiz', grade: 8 };
  const base = 'https://docs.google.com/forms/d/e/X/viewform?usp=pp_url';
  let url = ctx.buildFormUrl_(base + '&entry.1=STUDENT&entry.2=Grade+6&entry.3=WRITEUP&entry.4=TEACHER&entry.5=Unified+Arts', a);
  assert.equal(url, base + "&entry.1=April%20O'Mara&entry.2=Grade%208&entry.3=Kind%20%26%20focused.&entry.4=Ana%20Ruiz&entry.5=Unified+Arts");
  url = ctx.buildFormUrl_(base + '&entry.1=student&entry.2=GRADE', a);
  assert.match(url, /entry\.2=8$/);
  assert.equal(ctx.swapGrade_('6th Grade', 7), '7th Grade');
  assert.equal(ctx.swapGrade_('Sixth', 8), 'Eighth');
  assert.equal(ctx.swapGrade_('Unified Arts', 8), null);
  assert.equal(ctx.buildFormUrl_('', a), '');
});

test('Student of the Month is written into the right row of the school sheet', () => {
  const school = load({
    'October 2026': [
      ['October'], ['', 'Name', 'Comments'],
      ['Grade 6'], ['Team 1', 'Someone', 'x'], ['Unified Arts', '', ''], ['WL', '', ''],
      ['Grade 7'], ['Team 1', '', ''], ['Unified Arts', 'Old Pick', 'old'], ['WL', '', ''],
      ['ALL Grades'], ['Unified Arts', '', '']
    ]
  });
  const external = school.ctx.SpreadsheetApp.getActiveSpreadsheet();
  const env = ready({ external });
  const c = env.ctx;
  c.adminSaveSettings({ 'SOTM school sheet URL': 'https://school.example/sheet' });
  c.saveNomination({ id: 'SOTM:5', expect: { owner: 'Cy Young', due: '2026-11-02' }, student: 'Oct Six', writeup: 'Proud.', submit: true });
  let res = c.adminCopyToSchoolSheet({ id: 'SOTM:5', expect: { owner: 'Cy Young', due: '2026-11-02' } });
  assert.match(res.message, /October 2026/);
  assert.deepEqual(school.sheets['October 2026'].data[4], ['Unified Arts', 'Oct Six', 'Proud.']);
  assert.ok(env.sheets.SOTM.data[4][6]);
  c.saveNomination({ id: 'SOTM:6', expect: { owner: 'Ana Ruiz', due: '2026-11-02' }, student: 'Oct Seven', writeup: 'Yes.', submit: true });
  res = c.adminCopyToSchoolSheet({ id: 'SOTM:6', expect: { owner: 'Ana Ruiz', due: '2026-11-02' } });
  assert.equal(res.needsConfirm, true);
  assert.equal(school.sheets['October 2026'].data[8][1], 'Old Pick');
  c.adminCopyToSchoolSheet({ id: 'SOTM:6', expect: { owner: 'Ana Ruiz', due: '2026-11-02' }, overwrite: true });
  assert.equal(school.sheets['October 2026'].data[8][1], 'Oct Seven');
});

test('admin can add, edit and remove teachers', () => {
  const env = ready();
  const c = env.ctx;
  c.adminSaveTeacher({ key: '', name: 'Dee New', email: 'DNew@school.org', role: 'Teacher', active: true });
  assert.deepEqual(env.sheets.Teachers.data[4], ['Dee New', 'dnew@school.org', 'Teacher', true, '']);
  assert.throws(() => c.adminSaveTeacher({ key: '', name: 'Dee New', email: '' }), /already on the list/);
  assert.throws(() => c.adminSaveTeacher({ key: '', name: 'Bad', email: 'nope' }), /does not look right/);
  c.adminSaveTeacher({ key: 'Dee New', name: 'Dee Newer', email: 'dnew@school.org', role: 'Admin', active: true });
  assert.equal(env.sheets.Teachers.data[4][0], 'Dee Newer');
  c.adminRemoveTeacher('Dee Newer');
  assert.equal(env.sheets.Teachers.data.length, 4);
  assert.throws(() => c.adminRemoveTeacher('Cy Young'), /cannot remove yourself/);
});

test('the Students tab feeds the name suggestions and learns new students', () => {
  const env = ready({ activeUser: 'aruiz@school.org' });
  const st = env.sheets.Students;
  assert.deepEqual(st.data[0].slice(0, 3), ['Grade 6', 'Grade 7', 'Grade 8']);
  st.getRange(2, 1, 2, 3).setValues([['Samuel Okay', 'Kit Demo', 'Jo Mock'], ['Pat Example', '', 'Lee Sample']]);
  let boot = env.ctx.getBootstrap();
  assert.equal(boot.students.length, 5);
  assert.deepEqual(JSON.parse(JSON.stringify(boot.students.filter(x => x.grade === '6'))), [{ name: 'Samuel Okay', grade: '6' }, { name: 'Pat Example', grade: '6' }]);
  const expect = { owner: 'Ana Ruiz', due: '2026-12-09' };
  // A draft does not add anyone.
  env.ctx.saveNomination({ id: 'SOTW:5', expect, student: 'Brand New', writeup: '', submit: false });
  assert.equal(st.data.length, 3);
  // A short first name for someone already listed is not added again.
  env.ctx.saveNomination({ id: 'SOTW:5', expect, student: 'Sam Okay', writeup: 'w', submit: true });
  assert.equal(st.data.length, 3);
  // A new student goes at the bottom of the right grade.
  env.ctx.saveNomination({ id: 'SOTW:5', expect, student: 'Brand New', writeup: 'w', submit: true });
  assert.equal(st.data[3][0], 'Brand New');
  env.who.active = 'cyoung@school.org';
  env.ctx.saveNomination({ id: 'SOTW:6', expect: { owner: 'Ben Stone', due: '2026-12-09' }, student: 'Seven Kid', writeup: 'w', submit: true });
  assert.equal(st.data[2][1], 'Seven Kid');
});

test('reminder days survive Sheets turning "5, 1, 0" into a date', () => {
  const env = ready();
  const c = env.ctx, ss = c.SpreadsheetApp.getActiveSpreadsheet();
  const rows = env.sheets.Settings.data;
  const at = rows.findIndex(r => r[0] === 'SOTW reminder days');
  rows[at][1] = new Date(2000, 4, 1);
  assert.equal(c.readSettings_(ss)['SOTW reminder days'], '5, 0');
  assert.equal(c.getBootstrap().settings['SOTW reminder days'], '5, 0');
  c.setup();
  assert.equal(rows[at][1], '5, 0');
  c.adminSaveSettings({ 'SOTW reminder days': '5' });
  assert.equal(rows[at][1], '5');
});
