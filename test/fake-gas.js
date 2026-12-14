// Minimal stand-ins for the Apps Script services the .gs files use, so they can run under Node.
process.env.TZ = 'America/New_York'; // Apps Script runs in the script's time zone
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const crypto = require('crypto');

const ROOT = path.join(__dirname, '..');
const SOURCES = ['Code.gs', 'Team.gs'];

function makeSheet(name, rows) {
  const data = rows.map(r => r.slice());
  let title = name;
  const cell = (r, c) => (data[r - 1] && data[r - 1][c - 1] !== undefined ? data[r - 1][c - 1] : '');
  // Like Sheets, a leading apostrophe marks text and is not part of the value.
  const store = v => (typeof v === 'string' && v.charAt(0) === "'" ? v.slice(1) : v);
  const put = (r, c, v) => { while (data.length < r) data.push([]); data[r - 1][c - 1] = store(v); };
  return {
    data,
    getName: () => title,
    setName(n) { title = n; },
    getLastRow: () => { for (let i = data.length; i > 0; i--) if (data[i - 1].some(v => v !== '' && v !== null && v !== undefined)) return i; return 0; },
    getLastColumn: () => data.reduce((m, r) => Math.max(m, r.length), 0),
    getRange(r, c, nr = 1, nc = 1) {
      const range = {
        getValues: () => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => cell(r + i, c + j))),
        getDisplayValues: () => range.getValues().map(row => row.map(v => String(v === null || v === undefined ? '' : v))),
        getValue: () => cell(r, c),
        setValues(v) { v.forEach((row, i) => row.forEach((x, j) => put(r + i, c + j, x))); return range; },
        setValue(v) { put(r, c, v); return range; },
        setFontWeight: () => range, setNumberFormat: () => range
      };
      return range;
    },
    appendRow(row) { data.push(row.map(store)); },
    deleteRow(r) { data.splice(r - 1, 1); },
    setFrozenRows() {}, setColumnWidth() {}
  };
}

function makeBook(tabs, id) {
  const sheets = {};
  Object.keys(tabs).forEach(n => { sheets[n] = makeSheet(n, tabs[n]); });
  const book = {
    sheets,
    getId: () => id,
    getSheetByName: n => Object.values(sheets).find(s => s.getName() === n) || null,
    getSheets: () => Object.values(sheets),
    insertSheet(n) { sheets[n] = makeSheet(n, []); return sheets[n]; },
    getUrl: () => 'https://sheet.example/' + id + '/edit',
    toast() {}
  };
  return book;
}

/** A pretend Drive folder: { name, files: [{ name, mime }], folders: [...] } */
function makeFolder(spec) {
  const iter = list => { let i = 0; return { hasNext: () => i < list.length, next: () => list[i++] }; };
  return {
    getName: () => spec.name,
    getUrl: () => 'https://drive.example/folders/' + encodeURIComponent(spec.name),
    getFolders: () => iter((spec.folders || []).map(makeFolder)),
    getFiles: () => iter((spec.files || []).map(f => ({
      getName: () => f.name, getUrl: () => 'https://drive.example/file/' + encodeURIComponent(f.name),
      getMimeType: () => f.mime || 'application/pdf', getLastUpdated: () => new Date(2026, 10, 3, 12)
    })))
  };
}

function load(tabs, opts = {}) {
  const ss = makeBook(tabs, 'team');
  const sheets = ss.sheets;
  const mail = [], props = {}, triggers = [], books = {}, cache = {};
  const who = { active: opts.activeUser || 'owner@school.org', owner: opts.owner || 'owner@school.org' };
  const drive = { tree: opts.drive || null, reads: 0 };
  const events = {}; let evN = 0;
  const part = (d, opt) => new Intl.DateTimeFormat('en-CA', Object.assign({ timeZone: 'America/New_York' }, opt)).format(d);
  const ctx = {
    console, Date, JSON, Math, Object, String, Number, Array, isNaN, encodeURIComponent, decodeURIComponent,
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss,
      getUi: () => { throw new Error('no ui'); },
      flush() {},
      openByUrl: () => opts.external || ss,
      create(name) { const id = 'book' + (Object.keys(books).length + 1); books[id] = makeBook({ Sheet1: [] }, id); books[id].title = name; return books[id]; },
      openById(id) { if (!books[id]) throw new Error('not found'); return books[id]; }
    },
    Session: { getActiveUser: () => ({ getEmail: () => who.active }), getEffectiveUser: () => ({ getEmail: () => who.owner }), getScriptTimeZone: () => 'America/New_York' },
    Utilities: {
      formatDate: (d, tz, fmt) => (fmt === 'HH:mm'
        ? part(d, { hour: '2-digit', minute: '2-digit', hour12: false })
        : part(d, { year: 'numeric', month: '2-digit', day: '2-digit' })),
      getUuid: () => crypto.randomUUID()
    },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => (k in props ? props[k] : null), setProperty: (k, v) => { props[k] = v; }, deleteProperty: k => { delete props[k]; } }) },
    CacheService: { getScriptCache: () => ({ get: k => (k in cache ? cache[k] : null), put: (k, v) => { cache[k] = v; } }) },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    MailApp: { sendEmail: m => mail.push(m) },
    CalendarApp: { getDefaultCalendar: () => ({
      getEventById: id => events[id] || null,
      createEvent(title, start, end, o) {
        const id = 'ev' + (++evN);
        const ev = { id, title, start, end, location: o.location, guests: String(o.guests || '').split(',').filter(Boolean), invited: !!o.sendInvites, description: o.description,
          getId: () => id, setTitle(t) { ev.title = t; }, setTime(s, e) { ev.start = s; ev.end = e; }, setLocation(l) { ev.location = l; },
          getGuestList: () => ev.guests.map(g => ({ getEmail: () => g })), addGuest(g) { ev.guests.push(g); }, removeGuest(g) { ev.guests = ev.guests.filter(x => x !== g); }, deleteEvent() { delete events[id]; } };
        events[id] = ev;
        return ev;
      }
    }) },
    DriveApp: { getFolderById() { drive.reads++; if (!drive.tree) throw new Error('no access'); return makeFolder(drive.tree); } },
    ScriptApp: {
      getProjectTriggers: () => triggers,
      newTrigger: fn => { const b = { timeBased: () => b, everyDays: () => b, atHour: () => b, create: () => triggers.push({ getHandlerFunction: () => fn }) }; return b; },
      getService: () => ({ getUrl: () => 'https://script.example/exec' })
    },
    Logger: { log() {} },
    HtmlService: {}
  };
  vm.createContext(ctx);
  SOURCES.forEach(f => vm.runInContext(fs.readFileSync(path.join(ROOT, f), 'utf8'), ctx, { filename: f }));
  return { ctx, ss, sheets, books, mail, props, triggers, who, drive, events };
}

module.exports = { load, ROOT };
