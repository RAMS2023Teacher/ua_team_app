// Run with: node --test test/team.test.js
// All names here are made up.
const test = require('node:test');
const assert = require('node:assert');
const { load } = require('./fake-gas');

const d = (y, m, day) => new Date(y, m - 1, day, 12);
const plain = x => JSON.parse(JSON.stringify(x));

function ready(opts) {
  const env = load({
    SOTW: [
      ['Owner', 'Status', 'Due date', 'Grade Level', 'Student Name', 'Write Up'],
      ['Ana Ruiz', 'Not started', d(2026, 12, 9), 6, '', ''],
      ['Ben Stone', 'Not started', d(2026, 12, 9), 7, '', ''],
      ['Cy Young', 'Not started', d(2026, 12, 9), 8, '', '']
    ]
  }, Object.assign({ owner: 'cyoung@school.org', activeUser: 'cyoung@school.org' }, opts));
  env.ctx.setup();
  env.sheets.Teachers.getRange(2, 2).setValue('aruiz@school.org');
  env.sheets.Teachers.getRange(3, 2).setValue('bstone@school.org');
  env.as = who => { env.who.active = who === 'ana' ? 'aruiz@school.org' : who === 'ben' ? 'bstone@school.org' : 'cyoung@school.org'; };
  // Freeze "today" so date maths in the tests does not depend on when they run.
  env.today = ymd => { env.ctx.todayYmd_ = () => ymd; };
  env.today('2026-12-10');
  return env;
}

test('setup adds the team tabs and a separate private sheet for concerns', () => {
  const env = ready();
  ['Meetings', 'Tasks', 'Contacts', 'Links'].forEach(n => assert.ok(env.sheets[n], n));
  assert.equal(env.sheets.Concerns, undefined);              // never in the shared team sheet
  assert.equal(Object.keys(env.books).length, 1);
  assert.equal(env.props.concernsSheetId, 'book1');
  assert.equal(env.books.book1.getSheets()[0].data[0][4], 'Student');
  env.ctx.setup();                                            // re-running does not make a second one
  assert.equal(Object.keys(env.books).length, 1);
  assert.equal(env.sheets.Contacts.data[1][1], 'Counselor');
  assert.equal(env.sheets.Teachers.data[0][4], 'Subject');
});

test('a lost concerns sheet is reported, never silently replaced', () => {
  const env = ready();
  env.props.concernsSheetId = 'gone';
  assert.throws(() => env.ctx.saveConcern({ student: 'Kit Demo', seeing: 'x' }), /could not be opened/);
  assert.equal(Object.keys(env.books).length, 1);
  assert.match(env.ctx.getBootstrap().concernsError, /could not be opened/);
});

test('meetings: add one, add a run, no doubles, and times are read back', () => {
  const env = ready();
  const c = env.ctx;
  let res = c.adminSaveMeeting({ date: '2026-12-21', start: '12:15', end: '12:45', location: 'CS Room' });
  assert.match(res.message, /Monday, December 21/);
  assert.throws(() => c.adminSaveMeeting({ date: '2026-12-21' }), /already a meeting/);
  assert.throws(() => c.adminSaveMeeting({ date: '2026-13-40' }), /Pick a date/);
  assert.throws(() => c.adminSaveMeeting({ date: '2027-01-04', start: '12:45', end: '12:15' }), /ends before/);
  res = c.adminAddMeetings({ dates: ['2026-12-21', '2027-01-04', '2027-02-01', '2027-01-04'], start: '12:15 PM', end: '12:45 pm', location: 'CS Room' });
  assert.match(res.message, /Added 2 meetings\. Skipped 1/);
  const ms = res.boot.meetings;
  assert.deepEqual(ms.map(m => m.date), ['2026-12-21', '2027-01-04', '2027-02-01']);
  assert.deepEqual([ms[1].start, ms[1].end, ms[1].location], ['12:15', '12:45', 'CS Room']);
  // A meeting typed straight into the sheet gets an ID the first time it is read.
  env.sheets.Meetings.appendRow(['', d(2027, 3, 1), '1:05 PM', '', 'Gym']);
  const typed = c.getBootstrap().meetings[3];
  assert.equal(typed.start, '13:05');
  assert.match(env.sheets.Meetings.data[4][0], /^M[0-9a-f]{8}$/);
  // Moving a meeting clears its reminder record so it is reminded again.
  env.sheets.Meetings.getRange(2, 14).setValue('3');
  c.adminSaveMeeting({ id: ms[0].id, date: '2026-12-22', start: '12:15', end: '12:45' });
  assert.equal(env.sheets.Meetings.data[1][13], '');
  env.as('ana');
  assert.throws(() => c.adminSaveMeeting({ date: '2027-05-03' }), /Only the team leader/);
});

test('notes: saving, ticking the agenda, and teammates adding to it', () => {
  const env = ready();
  const c = env.ctx;
  const id = c.adminSaveMeeting({ date: '2026-12-21' }).id;
  c.adminSaveNotes({ id, goals: '- Plan the showcase', agenda: '- Welcome\n- Grades\n  - Comments', minutes: '=IMPORTXML("x")', next: '', attendees: ['Ana Ruiz', 'Nobody Real'] });
  let m = c.getBootstrap().meetings[0];
  assert.deepEqual(plain(m.attendees), ['Ana Ruiz']);
  assert.equal(m.minutes, '=IMPORTXML("x")');                 // kept as text; the apostrophe guard is invisible on read
  assert.equal(c.cell_('=1+1'), "'=1+1");
  assert.equal(c.cell_('- Welcome'), "'- Welcome");
  assert.equal(c.cell_('Welcome'), 'Welcome');

  c.adminToggleAgenda({ id, index: 1, text: 'Grades', done: true });
  assert.equal(c.getBootstrap().meetings[0].agenda, '- Welcome\n- [x] Grades\n  - Comments');
  c.adminToggleAgenda({ id, index: 2, text: 'Comments', done: true });
  assert.equal(c.getBootstrap().meetings[0].agenda.split('\n')[2], '  - [x] Comments');
  assert.throws(() => c.adminToggleAgenda({ id, index: 0, text: 'Something else', done: true }), /agenda changed/);

  env.as('ana');
  assert.throws(() => c.adminSaveNotes({ id, agenda: 'x' }), /Only the team leader/);
  c.addAgendaItem({ id, text: '  Field trip   ideas ' });
  assert.match(c.getBootstrap().meetings[0].agenda, /\n- Field trip ideas \(Ana\)$/);

  // The leader was editing an older copy; Ana's line is kept when they save.
  env.as('cy');
  const res = c.adminSaveNotes({ id, agenda: '- Welcome\n- Grades', baseAgenda: '- Welcome\n- [x] Grades\n  - [x] Comments', attendees: [] });
  assert.match(res.message, /Kept 1 agenda item/);
  assert.equal(res.boot.meetings[0].agenda, '- Welcome\n- Grades\n- Field trip ideas (Ana)');

  env.today('2026-12-22');
  env.as('ana');
  assert.throws(() => c.addAgendaItem({ id, text: 'Late idea' }), /already happened/);
});

test('meeting reminders go out on the reminder days, once, and only when switched on', () => {
  const env = ready();
  const c = env.ctx;
  const id = c.adminSaveMeeting({ date: '2026-12-21', start: '12:15', end: '12:45', location: 'CS Room' }).id;
  c.adminSaveNotes({ id, agenda: '- Welcome\n- See https://example.org/plan.', attendees: [] });
  c.adminSaveTask({ title: 'Send surveys', assignees: ['Ana Ruiz'], due: '2026-12-19' });

  env.today('2026-12-18');                                   // the Friday before
  assert.match(c.runTeamDaily_(false).message, /Meeting emails are switched off/);
  assert.equal(env.mail.length, 0);

  c.adminSaveSettings({ 'Meeting emails enabled': true, 'App URL': 'https://app.example/exec' });
  c.runTeamDaily_(false);
  assert.deepEqual(env.mail.map(x => x.to), ['aruiz@school.org', 'bstone@school.org', 'cyoung@school.org']);
  const ana = env.mail[0];
  assert.equal(ana.subject, 'Unified Arts meeting on Monday, December 21 at 12:15 PM');
  assert.match(ana.htmlBody, /12:15 PM to 12:45 PM &middot; CS Room/);
  assert.match(ana.htmlBody, /<a href="https:\/\/example\.org\/plan">https:\/\/example\.org\/plan<\/a>\./);
  assert.match(ana.htmlBody, new RegExp('https://app\\.example/exec\\?m=' + id));
  assert.match(ana.htmlBody, /Your open tasks[\s\S]*Send surveys/);
  assert.doesNotMatch(env.mail[1].htmlBody, /Send surveys/);  // Ben has no tasks
  c.runTeamDaily_(false);
  assert.equal(env.mail.length, 3);                           // not twice on the same day

  env.mail.length = 0;
  env.today('2026-12-19');
  c.runTeamDaily_(false);
  assert.equal(env.mail.length, 0);
  env.today('2026-12-21');
  c.runTeamDaily_(false);
  assert.equal(env.mail.length, 3);
  assert.match(env.mail[0].subject, /meeting today at 12:15 PM/);
  assert.equal(env.sheets.Meetings.data[1][13], '3, 0');

  // A cancelled meeting is never reminded; cancelling can tell everyone.
  env.mail.length = 0;
  const later = c.adminSaveMeeting({ date: '2027-01-04' }).id;
  const res = c.adminCancelMeeting({ id: later, cancelled: true, email: true });
  assert.match(res.message, /Emailed 3 people/);
  assert.match(env.mail[0].subject, /^Cancelled: Unified Arts meeting on Monday, January 4/);
  env.mail.length = 0;
  env.today('2027-01-04');
  c.runTeamDaily_(false);
  assert.equal(env.mail.length, 0);
});

test('emailing the notes lists the action items and counts as announcing them', () => {
  const env = ready();
  const c = env.ctx;
  const id = c.adminSaveMeeting({ date: '2026-12-07' }).id;
  c.adminSaveMeeting({ date: '2026-12-21' });
  c.adminSaveNotes({ id, minutes: '# Grades\n- Due **12/9**\n  - by 8 AM', next: '- Bring field trip ideas', attendees: [] });
  c.adminSaveTask({ title: 'Collect surveys', assignees: ['Everyone'], due: '2026-12-19', meetingId: id });
  c.adminSaveTask({ title: 'Unrelated', assignees: ['Ben Stone'] });
  const res = c.adminEmailMeeting({ id, kind: 'notes' });
  assert.match(res.message, /Notes emailed to 3 people/);
  const m = env.mail[0];
  assert.equal(m.subject, 'Notes from the Unified Arts meeting, Monday, December 7');
  assert.match(m.htmlBody, /<b>12\/9<\/b>/);
  assert.match(m.htmlBody, /margin:2px 0 2px 18px">&bull; by 8 AM/);
  assert.match(m.htmlBody, /Collect surveys[\s\S]*Everyone[\s\S]*Saturday, December 19/);
  assert.match(m.htmlBody, /Next meeting:<\/b> Monday, December 21/);
  assert.doesNotMatch(m.htmlBody, /Unrelated/);
  const tasks = res.boot.tasks;
  assert.equal(tasks[0].announced, '2026-12-10');
  assert.equal(tasks[1].announced, '');
  assert.equal(res.boot.meetings[0].notesSent, '2026-12-10');
});

test('tasks: people tick off their own part; the leader can close the whole thing', () => {
  const env = ready();
  const c = env.ctx;
  assert.throws(() => c.adminSaveTask({ title: 'x', assignees: [] }), /Choose who/);
  assert.throws(() => c.adminSaveTask({ title: 'x', assignees: ['Zed Nobody'] }), /not on the team list/);
  const id = c.adminSaveTask({ title: 'Send surveys', assignees: ['Ana Ruiz', 'Ben Stone'], due: '2026-12-19' }).id;
  const all = c.adminSaveTask({ title: 'Update sub folder', assignees: ['Everyone'] }).id;
  assert.deepEqual(plain(c.getBootstrap().tasks[1].people), ['Ana Ruiz', 'Ben Stone', 'Cy Young']);

  env.as('ana');
  assert.throws(() => c.adminSaveTask({ title: 'x', assignees: ['Ana Ruiz'] }), /Only the team leader/);
  assert.throws(() => c.setTaskDone({ id, done: true, who: 'Ben Stone' }), /only tick off your own/);
  assert.throws(() => c.setTaskDone({ id, done: true, who: '*' }), /only tick off your own/);
  let res = c.setTaskDone({ id, done: true });
  assert.match(res.message, /your part/);
  assert.equal(res.boot.tasks[0].done, false);
  env.as('ben');
  res = c.setTaskDone({ id, done: true });
  assert.equal(res.boot.tasks[0].done, true);                 // everyone has finished
  res = c.setTaskDone({ id, done: false });
  assert.equal(res.boot.tasks[0].done, false);
  assert.deepEqual(plain(res.boot.tasks[0].doneBy), ['Ana Ruiz']);

  env.as('cy');
  res = c.setTaskDone({ id: all, done: true, who: '*' });
  assert.equal(res.boot.tasks[1].done, true);
  res = c.setTaskDone({ id: all, done: false, who: '*' });
  assert.deepEqual(plain(res.boot.tasks[1].doneBy), []);
  c.adminDeleteTask({ id: all });
  assert.equal(c.getBootstrap().tasks.length, 1);
});

test('task emails: new, reminder days, overdue, Monday nudges, and nothing once done', () => {
  const env = ready();
  const c = env.ctx;
  c.adminSaveSettings({ 'Task emails enabled': true, 'App URL': 'https://app.example/exec' });
  const id = c.adminSaveTask({ title: 'Send surveys', details: 'To Cy', assignees: ['Ana Ruiz', 'Ben Stone'], due: '2026-12-16' }).id;
  const run = day => { env.mail.length = 0; env.today(day); c.runTeamDaily_(false); return env.mail.map(m => m.to + ' | ' + m.subject); };

  // Thursday Dec 10: brand new, so both hear about it once.
  assert.deepEqual(run('2026-12-10'), [
    'aruiz@school.org | New Unified Arts task: Send surveys',
    'bstone@school.org | New Unified Arts task: Send surveys'
  ]);
  assert.match(env.mail[0].htmlBody, /https:\/\/app\.example\/exec\?p=tasks/);
  assert.deepEqual(run('2026-12-10'), []);                    // a second run the same day sends nothing
  assert.deepEqual(run('2026-12-11'), []);
  env.as('ana'); c.setTaskDone({ id, done: true }); env.as('cy');
  // Monday Dec 14 is two days before: only Ben still has it open. The leader gets the Monday summary.
  assert.deepEqual(run('2026-12-14'), [
    'bstone@school.org | Unified Arts task: Send surveys (due Wednesday, December 16)',
    'cyoung@school.org | Unified Arts team tasks: 1 open'
  ]);
  assert.match(env.mail[1].htmlBody, /waiting on Ben/);
  assert.deepEqual(run('2026-12-15'), []);
  assert.deepEqual(run('2026-12-16'), ['bstone@school.org | Unified Arts task due today: Send surveys']);
  // The day after: Ben is nudged and the leader is told it is late.
  assert.deepEqual(run('2026-12-17'), [
    'bstone@school.org | Unified Arts tasks: 1 overdue',
    'cyoung@school.org | Unified Arts team tasks: 1 open, 1 overdue'
  ]);
  assert.deepEqual(run('2026-12-18'), []);
  assert.equal(run('2026-12-21').length, 2);                  // still late the next Monday
  env.as('ben'); c.setTaskDone({ id, done: true }); env.as('cy');
  assert.deepEqual(run('2026-12-28'), []);

  // Someone with no address is reported to the leader instead of skipped silently.
  env.sheets.Teachers.getRange(3, 2).setValue('');
  c.adminSaveTask({ title: 'Laminate posters', assignees: ['Ben Stone'], due: '2027-01-04' });
  const out = run('2027-01-04');
  assert.equal(out.length, 1);
  assert.match(env.mail[0].body, /no address for: Ben Stone/);
  assert.throws(() => c.adminRemindTask({ id: c.getBootstrap().tasks[1].id }), /no email address for Ben Stone/);
});

test('student concerns: teachers see only their own, and emails carry no student details', () => {
  const env = ready();
  const c = env.ctx;
  c.adminSaveSettings({ 'App URL': 'https://app.example/exec', 'Coordinator email': 'cyoung@school.org', 'Coordinator name': 'Cy Young' });
  env.as('ana');
  assert.throws(() => c.saveConcern({ student: '', seeing: 'x' }), /student's name/);
  assert.throws(() => c.saveConcern({ student: 'Kit Demo', seeing: ' ' }), /what you are seeing/);
  let res = c.saveConcern({ student: 'Kit  Demo', grade: '7', klass: 'Art', category: 'behavior', urgency: 'Urgent', seeing: 'Leaves class early.', tried: '- Seat change', ask: 'Ideas?' });
  assert.match(res.message, /Sent to Cy/);
  const id = res.id;
  assert.equal(res.boot.concerns.length, 1);
  assert.equal(res.boot.concerns[0].student, 'Kit Demo');
  assert.equal(res.boot.concerns[0].leadNotes, undefined);
  assert.equal(res.boot.concernsSheetUrl, undefined);

  // The notice to the leader names the teacher and the grade, not the student or what happened.
  assert.equal(env.mail.length, 1);
  const note = env.mail[0];
  assert.equal(note.to, 'cyoung@school.org');
  assert.equal(note.subject, 'Urgent: Student concern from Ana Ruiz');
  [note.subject, note.body, note.htmlBody].forEach(t => assert.doesNotMatch(t, /Kit|Demo|Leaves class|Seat change/));
  assert.match(note.htmlBody, new RegExp('https://app\\.example/exec\\?c=' + id));

  // Stored in the private book, not the team sheet.
  const row = env.books.book1.getSheets()[0].data[1];
  assert.deepEqual(row.slice(2, 9), ['Ana Ruiz', 'aruiz@school.org', 'Kit Demo', '7', 'Art', 'Behavior', 'Urgent']);
  assert.ok(!JSON.stringify(Object.values(env.sheets).map(s => s.data)).includes('Kit Demo'));

  env.as('ben');
  assert.equal(c.getBootstrap().concerns.length, 0);
  assert.throws(() => c.saveConcern({ id, student: 'Kit Demo', seeing: 'changed' }), /only change a concern you raised/);
  assert.throws(() => c.adminUpdateConcern({ id, status: 'Resolved' }), /Only the team leader/);
  assert.throws(() => c.adminDeleteConcern({ id }), /Only the team leader/);

  env.as('cy');
  env.mail.length = 0;
  assert.equal(c.getBootstrap().concerns.length, 1);
  res = c.adminUpdateConcern({ id, status: 'In progress', leadNotes: 'Called home.', reply: 'Talking to the counselor about Kit.', notify: true });
  assert.match(res.message, /Ana has been emailed/);
  assert.equal(env.mail[0].to, 'aruiz@school.org');
  [env.mail[0].subject, env.mail[0].body, env.mail[0].htmlBody].forEach(t => assert.doesNotMatch(t, /Kit|counselor|Called home/));
  c.adminUpdateConcern({ id, status: 'In progress', leadNotes: 'More notes.', reply: 'Talking to the counselor about Kit.', notify: true });
  assert.equal(env.mail.length, 1);                           // nothing new for the teacher, so no email
  c.adminLogConcernEmail({ id, to: ['Dana Guide'] });
  assert.equal(c.getBootstrap().concerns[0].log, 'Dec 10: email drafted to Dana Guide');

  env.as('ana');
  const mine = c.getBootstrap().concerns[0];
  assert.equal(mine.reply, 'Talking to the counselor about Kit.');
  assert.equal(mine.leadNotes, undefined);
  assert.equal(mine.log, undefined);
  c.saveConcern({ id, student: 'Kit Demo', grade: '7', seeing: 'Leaves class early, twice this week.' });
  env.as('cy');
  c.adminUpdateConcern({ id, status: 'Resolved', notify: false });
  env.as('ana');
  assert.throws(() => c.saveConcern({ id, student: 'Kit Demo', seeing: 'again' }), /has been resolved/);
});

test('raising a concern as the leader does not email yourself', () => {
  const env = ready();
  env.ctx.adminSaveSettings({ 'Coordinator email': 'cyoung@school.org' });
  env.ctx.saveConcern({ student: 'Jo Mock', seeing: 'x' });
  assert.equal(env.mail.length, 0);
});

test('contacts and links', () => {
  const env = ready();
  const c = env.ctx;
  c.adminSaveContact({ name: 'Dana Guide', role: 'counselor', email: 'DGuide@school.org', grades: '7' });
  assert.deepEqual(env.sheets.Contacts.data[1], ['Dana Guide', 'Counselor', 'dguide@school.org', '7', '']);   // used a starter row
  assert.throws(() => c.adminSaveContact({ name: 'X', email: 'nope' }), /does not look right/);
  let k = c.getBootstrap().contacts;
  assert.equal(k.length, 1);
  c.adminSaveContact({ row: k[0].row, expect: 'Dana Guide', name: 'Dana Guide', role: 'Counselor', email: 'dguide@school.org', grades: '7, 8' });
  assert.equal(c.getBootstrap().contacts[0].grades, '7, 8');
  assert.throws(() => c.adminRemoveContact({ row: k[0].row, expect: 'Someone Else' }), /sheet changed/);
  c.adminRemoveContact({ row: k[0].row, expect: 'Dana Guide' });
  assert.equal(c.getBootstrap().contacts.length, 0);

  c.adminSaveLink({ title: 'Grading guidelines', url: 'docs.google.com/document/d/abc', category: 'Grading' });
  assert.throws(() => c.adminSaveLink({ title: 'Bad', url: 'javascript:alert(1)' }), /does not look right/);
  const l = c.getBootstrap().links;
  assert.deepEqual(plain(l[0]), { row: 2, title: 'Grading guidelines', url: 'https://docs.google.com/document/d/abc', category: 'Grading', note: '' });
  env.as('ana');
  assert.equal(c.getBootstrap().links.length, 1);
  assert.throws(() => c.adminSaveLink({ title: 'x', url: 'https://x.org' }), /Only the team leader/);
});

test('the Documents page lists and caches the shared folder', () => {
  const env = ready({
    drive: { name: 'Unified Arts', files: [{ name: 'Meeting Minutes', mime: 'application/vnd.google-apps.document' }],
      folders: [{ name: 'SCHEDULES', files: [{ name: 'Bell schedule.pdf' }], folders: [{ name: 'Old', files: [{ name: 'Rotation', mime: 'application/vnd.google-apps.spreadsheet' }] }] }] }
  });
  const c = env.ctx;
  assert.deepEqual(plain(c.getDocs()), { configured: false });
  c.adminSaveSettings({ 'Shared Drive folder link': 'https://drive.google.com/drive/folders/1abcDEF_ghi-123456789' });
  env.as('ana');
  const docs = c.getDocs();
  assert.equal(docs.rootName, 'Unified Arts');
  assert.deepEqual(docs.items.map(i => [i.kind, i.path, i.name].join('|')), [
    'folder||SCHEDULES', 'doc||Meeting Minutes', 'folder|SCHEDULES|Old', 'pdf|SCHEDULES|Bell schedule.pdf', 'sheet|SCHEDULES / Old|Rotation'
  ]);
  assert.equal(docs.items[1].updated, '2026-11-03');
  c.getDocs();
  assert.equal(env.drive.reads, 1);                           // second look came from the cache
  c.getDocs({ refresh: true });
  assert.equal(env.drive.reads, 2);
  env.drive.tree = null;
  assert.match(c.getDocs({ refresh: true }).error, /could not read that folder/);
  env.who.active = 'stranger@school.org';
  assert.throws(() => c.getDocs(), /not on the team list/);
});

test('the morning job runs both halves, and one failing does not stop the other', () => {
  const env = ready();
  const c = env.ctx;
  c.adminSaveSettings({ 'Emails enabled': true, 'Task emails enabled': true });
  c.adminSaveTask({ title: 'Send surveys', assignees: ['Ana Ruiz'] });
  env.today('2026-12-09');                                    // SOTW picks are due today
  c.planMeetingReminders_ = () => { throw new Error('boom'); };
  c.adminSaveSettings({ 'Meeting emails enabled': true });
  const msg = c.runAll_(false);
  assert.match(msg, /Student of the Week: Sent 3 reminder/);
  assert.match(msg, /Meeting and task emails failed: boom/);
  assert.equal(env.triggers.length, 1);
});

test('times and dates are read forgivingly', () => {
  const { ctx } = load({});
  assert.equal(ctx.parseTime_('12:15'), '12:15');
  assert.equal(ctx.parseTime_('1:05 PM'), '13:05');
  assert.equal(ctx.parseTime_('12:00 am'), '00:00');
  assert.equal(ctx.parseTime_('9:30:00 AM'), '09:30');
  assert.equal(ctx.parseTime_('noon'), '');
  assert.equal(ctx.parseTime_('25:00'), '');
  assert.equal(ctx.prettyTime_('13:05'), '1:05 PM');
  assert.equal(ctx.prettyTime_('00:10'), '12:10 AM');
  assert.equal(ctx.ymd_('2026-02-30'), '');
  assert.equal(ctx.ymd_('2026-02-28'), '2026-02-28');
  assert.equal(ctx.driveFolderId_('https://drive.google.com/drive/folders/1upPtbBhAObznYXUw_abc?usp=sharing'), '1upPtbBhAObznYXUw_abc');
  assert.equal(ctx.driveFolderId_('nonsense'), '');
});

test('notes formatting cannot inject markup into emails', () => {
  const { ctx } = load({});
  const html = ctx.mdHtml_('<script>alert(1)</script>\n- [link](javascript:alert(1))\n- [ok](https://a.org/?x=1&y="2")');
  assert.doesNotMatch(html, /<script>/);
  assert.doesNotMatch(html, /href="javascript/);
  assert.match(html, /<a href="https:\/\/a\.org\/\?x=1&amp;y=&quot;2&quot;">ok<\/a>/);
});

test('Google Calendar: meetings are added, moved and removed, and only when switched on', () => {
  const env = ready();
  const c = env.ctx;
  const first = c.adminSaveMeeting({ date: '2026-12-21', start: '12:15', end: '12:45', location: 'CS Room' }).id;
  assert.equal(Object.keys(env.events).length, 0);            // off by default
  let res = c.adminSaveSettings({ 'Add meetings to Google Calendar': true, 'App URL': 'https://app.example/exec' });
  assert.match(res.message, /1 meeting added to Google Calendar/);
  let ev = env.events.ev1;
  assert.equal(ev.title, 'Unified Arts meeting');
  assert.equal(ev.start.getTime(), new Date(2026, 11, 21, 12, 15).getTime());
  assert.equal(ev.end.getTime(), new Date(2026, 11, 21, 12, 45).getTime());
  assert.deepEqual(ev.guests, ['aruiz@school.org', 'bstone@school.org', 'cyoung@school.org']);
  assert.equal(ev.invited, true);
  assert.match(ev.description, new RegExp('exec\\?m=' + first));
  assert.equal(res.boot.meetings[0].eventId, 'ev1');

  res = c.adminSaveMeeting({ id: first, date: '2026-12-22', start: '13:00', end: '', location: 'Gym' });
  assert.match(res.message, /Google Calendar updated/);
  assert.equal(Object.keys(env.events).length, 1);            // moved, not duplicated
  assert.equal(ev.start.getTime(), new Date(2026, 11, 22, 13, 0).getTime());
  assert.equal(ev.end.getTime(), new Date(2026, 11, 22, 13, 30).getTime());
  assert.equal(ev.location, 'Gym');

  // Someone joins the team: the next sync invites them.
  c.adminSaveTeacher({ key: '', name: 'Dee New', email: 'dnew@school.org', role: 'Teacher', active: true });
  c.adminSaveSettings({ 'Add meetings to Google Calendar': true });
  assert.ok(ev.guests.includes('dnew@school.org'));

  res = c.adminAddMeetings({ dates: ['2027-01-04', '2027-01-18'] });
  assert.match(res.message, /2 meetings added to Google Calendar/);
  assert.equal(Object.keys(env.events).length, 3);

  res = c.adminCancelMeeting({ id: first, cancelled: true });
  assert.match(res.message, /Removed from Google Calendar/);
  assert.equal(env.events.ev1, undefined);
  res = c.adminCancelMeeting({ id: first, cancelled: false });
  assert.match(res.message, /Added to Google Calendar/);
  c.adminDeleteMeeting({ id: res.boot.meetings[1].id });
  assert.equal(Object.keys(env.events).length, 2);

  // Calendar trouble is reported but never blocks saving the meeting.
  c.CalendarApp.getDefaultCalendar = () => { throw new Error('calendar is down'); };
  res = c.adminSaveMeeting({ date: '2027-03-01' });
  assert.match(res.message, /Meeting saved.*could not be updated: calendar is down/);
  assert.equal(res.boot.meetings.filter(m => m.date === '2027-03-01').length, 1);
});

test('the room choices come from Settings', () => {
  const env = ready();
  assert.deepEqual(plain(env.ctx.getBootstrap().meetingDefaults.rooms), ['Computer Science', 'Art', 'Music', 'Band', 'Health', 'Gym']);
  env.ctx.adminSaveSettings({ 'Meeting rooms': 'Library, Gym' });
  assert.deepEqual(plain(env.ctx.getBootstrap().meetingDefaults.rooms), ['Library', 'Gym']);
});

test('a meeting can be for some of the team: only they are emailed and invited', () => {
  const env = ready();
  const c = env.ctx;
  c.adminSaveContact({ key: '', name: 'Pat Principal', role: 'Principal', email: 'principal@school.org' });
  c.adminSaveSettings({ 'Add meetings to Google Calendar': true });
  let res = c.adminSaveMeeting({ date: '2026-12-21', invited: ['Ana Ruiz', 'Cy Young'] });
  const id = res.id;
  assert.deepEqual(plain(res.boot.meetings[0].invited), ['Ana Ruiz', 'Cy Young']);
  assert.deepEqual(env.events.ev1.guests, ['aruiz@school.org', 'cyoung@school.org']);
  assert.equal(env.mail.length, 0);                           // saving sends no email of its own

  c.adminEmailMeeting({ id, kind: 'reminder' });
  assert.deepEqual(env.mail.map(m => m.to).sort(), ['aruiz@school.org', 'cyoung@school.org']);

  // The morning job keeps to the same list.
  env.mail.length = 0;
  env.today('2026-12-18');
  c.adminSaveSettings({ 'Meeting emails enabled': true });
  c.dailyJob();
  const got = env.mail.filter(m => /meeting/i.test(m.subject)).map(m => m.to).sort();
  assert.deepEqual(got, ['aruiz@school.org', 'cyoung@school.org']);
  assert.ok(!env.mail.some(m => /principal/.test(m.to + (m.cc || ''))));

  // Swapping someone: the calendar invite follows. Ticking everyone clears the list.
  c.adminSaveMeeting({ id, date: '2026-12-21', invited: ['Ben Stone', 'Cy Young'] });
  assert.deepEqual(env.events.ev1.guests.slice().sort(), ['bstone@school.org', 'cyoung@school.org']);
  res = c.adminSaveMeeting({ id, date: '2026-12-21', invited: ['Ana Ruiz', 'Ben Stone', 'Cy Young'] });
  assert.deepEqual(plain(res.boot.meetings[0].invited), []);
  assert.equal(env.events.ev1.guests.length, 3);
  assert.throws(() => c.adminSaveMeeting({ date: '2027-01-11', invited: ['Nobody Here'] }), /at least one person/);

  // A meeting saved without a list is for the whole team, as before.
  res = c.adminSaveMeeting({ date: '2027-01-04' });
  assert.equal(env.events.ev2.guests.length, 3);
});

test('gift swap: everyone gets someone else, sees only their own match, and it can be emailed and ended', () => {
  const env = ready();
  const c = env.ctx;
  c.adminSaveTeacher({ key: '', name: 'Dee New', email: '', role: 'Teacher', active: true });
  assert.equal(c.getBootstrap().swap, null);
  assert.throws(() => c.adminSwapSave({ people: ['Ana Ruiz', 'Cy Young'] }), /at least three/);
  c.adminSaveMeeting({ date: '2026-12-21' });
  const all = ['Ana Ruiz', 'Ben Stone', 'Cy Young', 'Dee New'];

  for (let i = 0; i < 25; i++) {                               // the draw is random, so check it many times
    c.adminSwapSave({ people: all, limit: '40', redraw: true });
    const pairs = JSON.parse(env.props.giftSwap).pairs;
    assert.deepEqual(Object.keys(pairs).sort(), all);
    assert.deepEqual(Object.values(pairs).sort(), all);       // everyone receives exactly once
    all.forEach(n => assert.notEqual(pairs[n], n));           // nobody has themselves
  }
  const pairs = JSON.parse(env.props.giftSwap).pairs;
  assert.equal(env.sheets['Gift Swap'], undefined);            // not written anywhere in the sheet

  let swap = plain(c.getBootstrap().swap);
  assert.equal(swap.limit, '$40');
  assert.equal(swap.when, 'at our next meeting on Monday, December 21');
  assert.equal(swap.mine, pairs['Cy Young']);
  assert.equal(swap.pairs, undefined);                         // the leader does not get the list either
  env.as('ana');
  swap = plain(c.getBootstrap().swap);
  assert.equal(swap.mine, pairs['Ana Ruiz']);
  assert.throws(() => c.adminSwapEmail(), /team leader/);
  assert.throws(() => c.adminSwapEnd(), /team leader/);

  // Changing the rules keeps the matches; changing the people draws again.
  env.as('cy');
  c.adminSwapSave({ people: all, limit: '$25', when: 'on Friday' });
  assert.deepEqual(JSON.parse(env.props.giftSwap).pairs, pairs);
  assert.equal(c.getBootstrap().swap.limit, '$25');

  env.mail.length = 0;
  const res = c.adminSwapEmail();
  assert.match(res.message, /Emailed 3 people.*No address for: Dee New/);
  assert.equal(env.mail.length, 3);
  env.mail.forEach(m => {
    const giver = { 'aruiz@school.org': 'Ana Ruiz', 'bstone@school.org': 'Ben Stone', 'cyoung@school.org': 'Cy Young' }[m.to];
    assert.ok(m.body.includes('This year you drew: ' + pairs[giver]));
    assert.ok(m.body.includes('Spend up to $25.'));
    assert.ok(!m.subject.includes(pairs[giver]));              // the name stays out of the subject line
    all.filter(n => n !== pairs[giver] && n.split(' ')[0] !== giver.split(' ')[0]).forEach(n => assert.ok(!m.body.split('Happy holidays')[0].includes(n)));   // nobody else's name, bar the sign-off
  });
  assert.equal(res.boot.swap.emailed, '2026-12-10');

  c.adminSwapSave({ people: ['Ana Ruiz', 'Ben Stone', 'Cy Young'], redraw: true });
  assert.equal(c.getBootstrap().swap.emailed, '');             // a new draw has not been emailed
  env.as('ana'); env.sheets.Teachers.getRange(5, 2).setValue('dnew@school.org');
  env.who.active = 'dnew@school.org';
  assert.equal(c.getBootstrap().swap.inIt, false);
  assert.equal(c.getBootstrap().swap.mine, '');

  env.as('cy');
  c.adminSwapEnd();
  assert.equal(c.getBootstrap().swap, null);
});

test('gift swap: someone can back out, only their giver changes, and only that person is emailed', () => {
  const env = ready();
  const c = env.ctx;
  c.adminSaveTeacher({ key: '', name: 'Dee New', email: 'dnew@school.org', role: 'Teacher', active: true });
  c.adminSaveTeacher({ key: '', name: 'Eli Park', email: 'epark@school.org', role: 'Teacher', active: true });
  const all = ['Ana Ruiz', 'Ben Stone', 'Cy Young', 'Dee New', 'Eli Park'];
  const stored = () => JSON.parse(env.props.giftSwap);
  const valid = people => {
    const p = stored().pairs;
    assert.deepEqual(Object.keys(p).sort(), people.slice().sort());
    assert.deepEqual(Object.values(p).sort(), people.slice().sort());
    people.forEach(n => assert.notEqual(p[n], n));
  };

  // Before anything is emailed, a change needs no update email.
  c.adminSwapSave({ people: all });
  let res = c.adminSwapSave({ people: all.filter(n => n !== 'Eli Park') });
  assert.deepEqual(plain(res.boot.swap.pending), []);
  c.adminSwapSave({ people: all, redraw: true });
  c.adminSwapEmail();
  const before = stored().pairs;
  const giver = all.filter(n => before[n] === 'Dee New')[0];

  // The leader can see the whole list when they ask; nobody else can.
  assert.deepEqual(plain(c.adminSwapList().pairs), all.map(n => ({ from: n, to: before[n] })));
  env.as('ana');
  assert.throws(() => c.adminSwapList(), /team leader/);
  assert.equal(c.getBootstrap().swap.pending, undefined);
  env.as('cy');

  // Dee backs out: whoever had Dee now has Dee's person, and nobody else moves.
  const left = all.filter(n => n !== 'Dee New');
  res = c.adminSwapSave({ people: left, limit: '$40' });
  valid(left);
  const after = stored().pairs;
  assert.equal(after[giver], before['Dee New']);
  left.filter(n => n !== giver).forEach(n => assert.equal(after[n], before[n]));
  assert.deepEqual(plain(res.boot.swap.pending), [giver]);
  assert.match(res.message, /Dee is out\..*needs an update email/);
  assert.equal(res.boot.swap.emailed, '2026-12-10');           // the others' emails still stand

  env.mail.length = 0;
  res = c.adminSwapEmailChanged();
  assert.equal(env.mail.length, 1);
  assert.equal(env.mail[0].subject, 'Gift swap update: you have a new person');
  assert.ok(env.mail[0].body.includes('Your new person is: ' + after[giver]));
  assert.deepEqual(plain(res.boot.swap.pending), []);
  assert.throws(() => c.adminSwapEmailChanged(), /Nobody is waiting/);

  // Dee comes back: she slots in between one pair and gets the ordinary email.
  res = c.adminSwapSave({ people: all });
  valid(all);
  const again = stored().pairs;
  assert.equal(all.filter(n => n !== 'Dee New' && again[n] !== after[n]).length, 1);
  assert.equal(plain(res.boot.swap.pending).length, 2);
  env.mail.length = 0;
  c.adminSwapEmailChanged();
  const dee = env.mail.filter(m => m.to === 'dnew@school.org')[0];
  assert.match(dee.subject, /Find out who you got/);
  assert.equal(env.mail.filter(m => /update/.test(m.subject)).length, 1);

  // Two people out at once still leaves one clean loop.
  c.adminSwapSave({ people: ['Ana Ruiz', 'Ben Stone', 'Cy Young'] });
  valid(['Ana Ruiz', 'Ben Stone', 'Cy Young']);
  assert.throws(() => c.adminSwapSave({ people: ['Ana Ruiz', 'Ben Stone'] }), /at least three/);
});
