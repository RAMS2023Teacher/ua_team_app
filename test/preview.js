// Runs the app on this computer with made-up data, so the page can be tried without Google.
//   node test/preview.js            then open http://localhost:8787
//   add ?as=ana to see it as a teacher, ?as=cy as the team leader (the default)
// Nothing here talks to Google, and "emails" are only printed to the terminal.
const http = require('http');
const fs = require('fs');
const path = require('path');
const { load, ROOT } = require('./fake-gas');

const d = (y, m, day) => new Date(y, m - 1, day, 12);

function sample() {
  const env = load({
    SOTW: [
      ['Owner', 'Status', 'Due date', 'Grade Level', 'Student Name', 'Write Up'],
      ['Ana Ruiz', 'Completed', d(2026, 12, 2), 6, 'Pat Example', 'Pat is a hard-working student who makes our class better every day.'],
      ['Ben Stone', 'Completed', d(2026, 12, 2), 7, 'Kit Demo', 'Kit brings a positive attitude to class every day.'],
      ['Cy Young', 'Completed', d(2026, 12, 2), 8, 'Lee Sample', 'Lee works hard.'],
      ['Dee Park', 'Not started', d(2026, 12, 16), 6, '', ''],
      ['Cy Young', 'Not started', d(2026, 12, 16), 7, '', ''],
      ['Ana Ruiz', 'Not started', d(2026, 12, 16), 8, '', '']
    ],
    SOTM: [['Owner', 'Status', 'Due date', 'Grade Level', 'Student Name', 'Write Up'], ['Ben Stone', 'Not started', 'Jan 4', 6, '', '']]
  }, {
    owner: 'cyoung@school.org', activeUser: 'cyoung@school.org',
    drive: { name: 'Unified Arts', files: [{ name: 'Unified Arts Meeting Minutes', mime: 'application/vnd.google-apps.document' }, { name: 'Timelines for Educators and Evaluators', mime: 'application/vnd.google-apps.document' }],
      folders: [
        { name: 'SCHEDULES', files: [{ name: 'Bell schedule 2026-27.pdf' }, { name: 'Arts rotation', mime: 'application/vnd.google-apps.spreadsheet' }] },
        { name: 'SOTW/SOTM', files: [{ name: 'Nominations', mime: 'application/vnd.google-apps.spreadsheet' }] },
        { name: 'Surveys', files: [{ name: 'Student arts survey', mime: 'application/vnd.google-apps.form' }] },
        { name: 'Health Office', files: [{ name: 'Sub folder cover sheet', mime: 'application/vnd.google-apps.document' }] }
      ] }
  });
  const c = env.ctx;
  c.todayYmd_ = () => '2026-12-10';
  c.setup();
  const t = env.sheets.Teachers;
  t.getRange(2, 2).setValue('aruiz@school.org'); t.getRange(2, 5).setValue('Art');
  t.getRange(3, 2).setValue('bstone@school.org'); t.getRange(3, 5).setValue('PE');
  t.getRange(4, 5).setValue('Computer Science');
  t.getRange(5, 5).setValue('Music');
  c.adminSaveSettings({ 'Coordinator name': 'Cy Young', 'Coordinator email': 'cyoung@school.org', 'Meeting location': 'CS Room',
    'App URL': 'http://localhost:8787', 'Shared Drive folder link': 'https://drive.google.com/drive/folders/1abcDEF_ghi-123456789', 'Earlier meeting notes link': 'https://docs.google.com/document/d/example' });
  const past = c.adminSaveMeeting({ date: '2026-11-23', start: '12:15', end: '12:45', location: 'CS Room' }).id;
  c.adminSaveNotes({ id: past, attendees: ['Ana Ruiz', 'Ben Stone', 'Cy Young'],
    goals: '- Agree what we tell the team leaders about grading',
    leaderNotes: '- **Grading and assessment**\n  - What should be consistent across teams?\n  - Points vs percentages\n- Glow party is December 4th',
    agenda: '- [x] Grades and comments\n  - [x] Term 1 ends 11/24\n- [x] Team leader recap\n- Culture Connections field trip ideas\n- [x] Pep rally plan',
    minutes: '# Grades and comments\n- Grades are due **12/9 by 8 AM**\n- Comments are generic this term. [Watch the how-to](https://example.org/video)\n\n# Pep rally\n- Blocks are about 20 minutes\n  - We do not see 8th grade that day',
    next: '- Bring field trip ideas\n- Surveys handed in' });
  const next = c.adminSaveMeeting({ date: '2026-12-21', start: '12:15', end: '12:45', location: 'CS Room' }).id;
  c.adminAddMeetings({ dates: ['2027-01-04', '2027-01-25', '2027-02-08'], start: '12:15', end: '12:45', location: 'CS Room' });
  c.adminSaveNotes({ id: next, agenda: '- Welcome\n- Winter concert logistics\n  - Who covers the gym?\n- Term 2 goals', attendees: [] });
  c.adminSaveTask({ title: 'Hand in student surveys', details: 'One copy of every survey you give. See https://example.org/ppra', assignees: ['Everyone'], due: '2026-12-19', meetingId: past });
  c.adminSaveTask({ title: 'Check in with SPED about pass/fail grading', assignees: ['Cy Young'], due: '2026-12-08', meetingId: past });
  c.adminSaveTask({ title: 'Send field trip ideas', assignees: ['Ana Ruiz', 'Ben Stone'], due: '2026-12-11' });
  c.setTaskDone({ id: c.getBootstrap().tasks[0].id, done: true, who: 'Ben Stone' });
  c.adminSaveContact({ name: 'Dana Guide', role: 'Counselor', email: 'dguide@school.org', grades: '6' });
  c.adminSaveContact({ name: 'Mo Helper', role: 'Counselor', email: 'mhelper@school.org', grades: '7' });
  c.adminSaveContact({ name: 'Rae Lead', role: 'Principal', email: 'rlead@school.org' });
  c.adminSaveLink({ title: 'Grading guidelines', url: 'https://docs.google.com/document/d/example1', category: 'Grading', note: 'School-wide practices' });
  c.adminSaveLink({ title: 'How to add comments', url: 'https://example.org/video', category: 'Grading' });
  c.adminSaveLink({ title: 'Facilities requests', url: 'https://docs.google.com/document/d/example2', category: 'Building' });
  env.who.active = 'aruiz@school.org';
  c.saveConcern({ student: 'Sam Test', grade: '7', klass: 'Art', category: 'Behavior', urgency: 'This week',
    seeing: 'Has left class without asking three times in the last two weeks, usually about ten minutes in.',
    tried: '- Moved seat near the door\n- Quick check-in at the start of class', ask: 'Is something going on in the class before mine?' });
  env.who.active = 'cyoung@school.org';
  env.mail.length = 0;
  return env;
}

const env = sample();
const USERS = { ana: 'aruiz@school.org', ben: 'bstone@school.org', cy: 'cyoung@school.org', nobody: 'stranger@school.org' };
const STUB = `<script>
var google = { script: { run: (function () {
  function runner(ok, fail) {
    return new Proxy({}, { get: function (_, fn) {
      if (fn === 'withSuccessHandler') return function (h) { return runner(h, fail); };
      if (fn === 'withFailureHandler') return function (h) { return runner(ok, h); };
      return function (arg) {
        fetch('/rpc' + location.search, { method: 'POST', body: JSON.stringify({ fn: fn, arg: arg }) }).then(function (r) { return r.json(); })
          .then(function (r) { if (r.error) (fail || console.error)(new Error(r.error)); else if (ok) ok(r.result); });
      };
    } });
  }
  return runner(null, null);
})() } };
</script>`;

http.createServer((req, res) => {
  const url = new URL(req.url, 'http://x');
  env.who.active = USERS[url.searchParams.get('as')] || USERS.cy;
  if (req.method === 'POST' && url.pathname === '/rpc') {
    let body = '';
    req.on('data', c => { body += c; });
    req.on('end', () => {
      const before = env.mail.length;
      let out;
      try {
        const { fn, arg } = JSON.parse(body);
        if (/_$/.test(fn) || typeof env.ctx[fn] !== 'function') throw new Error('No such function: ' + fn);
        out = { result: env.ctx[fn](arg) };
      } catch (e) { out = { error: e.message }; }
      env.mail.slice(before).forEach(m => console.log('EMAIL to ' + m.to + ': ' + m.subject));
      res.setHeader('content-type', 'application/json');
      res.end(JSON.stringify(out === undefined ? {} : out));
    });
    return;
  }
  if (url.pathname !== '/') { res.statusCode = 404; return res.end(); }
  let boot;
  try { boot = env.ctx.getBootstrap(); }
  catch (e) { boot = { denied: true, email: env.who.active, coordinator: 'Cy Young', department: 'Unified Arts' }; }
  const safe = v => JSON.stringify(v).replace(/</g, '\\u003c');
  const open = { a: '', m: '', c: '', p: '' };
  Object.keys(open).forEach(k => { open[k] = url.searchParams.get(k) || ''; });
  const html = fs.readFileSync(path.join(ROOT, 'Index.html'), 'utf8')
    .replace('<?!= boot ?>', () => safe(boot)).replace('<?!= open ?>', () => safe(open)).replace('<script>', () => STUB + '<script>');
  res.setHeader('content-type', 'text/html; charset=utf-8');
  res.end(html);
}).listen(Number(process.env.PORT) || 8787, () => console.log('Preview running at http://localhost:' + (Number(process.env.PORT) || 8787)));
