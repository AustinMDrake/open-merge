// Runs the merge logic against mocked Sheets and Gmail services.  Usage: node test/run.js
const fs = require('fs'), vm = require('vm'), assert = require('assert');
const src = fs.readFileSync(require('path').join(__dirname, '..', 'Code.gs'), 'utf8');

// ---------------------------------------------------------------- mocks
function makeSheet(id, grid, hidden) {
  const notes = {};
  let rules = [];
  return {
    grid, notes,
    getMaxRows: () => 1000, getConditionalFormatRules: () => rules.slice(), setConditionalFormatRules(r) { rules = r; },
    getSheetId: () => id, getName: () => 'Recipients',
    getLastRow: () => grid.length, getLastColumn: () => Math.max(...grid.map(r => r.length)),
    getMaxColumns: () => 26, insertColumnAfter() {},
    isRowHiddenByFilter: r => hidden.includes(r), isRowHiddenByUser: () => false,
    getRange(r, c, nr = 1, nc = 1) {
      return {
        getDisplayValues: () => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => String((grid[r - 1 + i] || [])[c - 1 + j] ?? ''))),
        getValues() { return this.getDisplayValues(); },
        getNotes: () => Array.from({ length: nr }, (_, i) => [notes[(r + i) + ':' + c] || '']),
        setValue(v) { while (grid[r - 1].length < c) grid[r - 1].push(''); grid[r - 1][c - 1] = v; return this; },
        setNote(n) { notes[r + ':' + c] = n; return this; },
        setFontWeight() { return this; },
        getColumn: () => c, getNumColumns: () => nc,
      };
    },
  };
}

const world = { quota: 100, tid: 0, outbox: [], drafts: [], threads: {}, alert: '', labels: {}, triggers: [], breakThreads: false, locked: false, subjects: {}, failThread: false, did: 0, searches: [], fetched: 0 };
const blob = name => ({ getName: () => name });
const draftMsg = {
  getSubject: () => 'Hi {{ First Name }} from {{chapter}}',
  getBody: () => '<div>Hello {{First&nbsp;<b>Name</b>}}, dues: {{Amount}}<img alt="logo.png" width="5" src="cid:ii_abc"></div>',
  getPlainBody: () => 'Hello {{First Name}}, dues: {{Amount}}',
  getAttachments: o => o.includeAttachments === false ? [blob('logo.png')] : [blob('flyer.pdf')],
};
const propStore = () => { const m = {}; return { m, getProperty: k => (k in m ? m[k] : null), setProperty(k, v) { m[k] = String(v); }, deleteProperty(k) { delete m[k]; } }; };
const docProps = propStore(), userProps = propStore();
let sheet, uuid = 0;

const ctx = {
  console,
  SpreadsheetApp: {
    getActiveSheet: () => sheet, flush() {},
    getActive: () => ctx.SpreadsheetApp.getActiveSpreadsheet(),
    getActiveSpreadsheet: () => ({ getSheets: () => [sheet], getSpreadsheetTimeZone: () => 'America/Denver', getName: () => 'Roster', getUrl: () => 'https://sheet' }),
    getUi: () => ({ alert: t => { world.alert = t; } }),
    newConditionalFormatRule: () => { const rule = {}; const b = { whenTextStartsWith(s) { rule.text = s; return b; }, setBackground(c) { rule.color = c; return b; }, setRanges(g) { rule.ranges = g; return b; }, build: () => ({ text: rule.text, color: rule.color, getRanges: () => rule.ranges }) }; return b; },
  },
  GmailApp: {
    getDrafts: () => [{ getId: () => 'd1', getMessage: () => draftMsg }],
    getDraft: id => (id === 'd1' || id === 'd2' || id === 'd22') ? { getMessage: () => draftMsg } : null,
    getAliases: () => [],
    getUserLabelByName: n => world.labels[n] || null,
    createLabel: n => (world.labels[n] = { name: n, threads: [] }),
    sendEmail: (to, subject, body, options) => world.outbox.push({ to, subject, body, options, direct: true }),
    createDraft: (to, subject, body, options) => {
      const d = { id: 'dr' + (++world.did), to, subject, body, options, deleted: false };
      world.drafts.push(d);
      return {
        getId: () => d.id,
        deleteDraft() { d.deleted = true; },
        send() {
          if (to.includes('boom')) throw new Error('Mailbox exploded');
          if (world.quota <= 0) throw new Error('Service invoked too many times for one day: email.');
          world.quota--; d.sentOut = true;
          const id = 't' + (++world.tid); world.threads[id] = ['Me <me@x.com>']; world.subjects[id] = subject;
          world.outbox.push({ to, subject, body, options });
          return { getThread: () => { if (world.breakThreads) throw new Error('Gmail hiccup'); return { getId: () => id, addLabel: l => l.threads.push(id) }; } };
        },
      };
    },
    search: (query, start, max) => { world.searches.push(query); return Object.keys(world.threads).filter(id => world.threads[id].some(f => !/me@x\.com/.test(f))).slice(start, start + max).map(id => ({ getId: () => id })); },
    getThreadById: id => world.threads[id] ? { getMessages: () => (world.fetched++, world.threads[id]).map(f => ({
      getFrom: () => f, getSubject: () => world.subjects[id],
      getHeader: name => name === 'Message-ID' ? '<mid-' + id + '>' : '',
      forward() { throw new Error('forward() must not be used: it re-sends the original attachments'); },
    })) } : null,
  },
  // The Gmail advanced service. Like the real one, it hands raw back as bytes
  // and does not touch MailApp's quota.
  Gmail: { Users: {
    Drafts: { get: (user, id, o) => ({ message: { raw: Array.from(Buffer.from(o.format + ':' + id)) } }) },
    Messages: { send: (res, user) => {
      if (world.failThread) throw new Error('Thread send exploded');
      const text = Buffer.from(res.raw, 'base64url').toString();
      const d = world.drafts.find(x => x.id === text.split('raw:')[1]);
      world.threads[res.threadId].push('Me <me@x.com>');
      world.outbox.push({ to: d.to, subject: d.subject, body: d.body, options: d.options, inThread: true, thread: res.threadId, headers: text.split('raw:')[0], user });
    } },
  } },
  MailApp: { getRemainingDailyQuota: () => world.quota },
  Session: { getEffectiveUser: () => ({ getEmail: () => 'me@x.com' }), getScriptTimeZone: () => 'America/Denver' },
  PropertiesService: { getUserProperties: () => userProps, getDocumentProperties: () => docProps },
  LockService: {
    getDocumentLock: () => ({ tryLock: () => !world.locked, releaseLock() {} }),
    getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }),
  },
  ScriptApp: {
    getProjectTriggers: () => world.triggers.slice(),
    deleteTrigger: t => { world.triggers = world.triggers.filter(x => x !== t); },
    newTrigger: fn => { const make = extra => ({ create: () => { const t = { fn, ...extra, getHandlerFunction: () => fn }; world.triggers.push(t); return t; } }); return { timeBased: () => ({ at: date => make({ date }), everyMinutes: minutes => make({ minutes }) }) }; },
  },
  ContentService: { createTextOutput: s => ({ text: s }) },
  Utilities: { newBlob: s => ({ getBytes: () => Array.from(Buffer.from(s)) }), base64EncodeWebSafe: b => Buffer.from(b).toString('base64url'), base64DecodeWebSafe: s => Array.from(Buffer.from(s, 'base64url')),
    formatDate: () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0') + ' 15:30'; }, getUuid: () => ('00000000-0000-4000-8000-' + String(++uuid).padStart(12, '0')).replace(/0{8}-0{4}/, 'abcdef12-3456') },
  HtmlService: {},
};
vm.createContext(ctx);
vm.runInContext(src + '\n;this.api = {getSetup, countReady, sendMerge, scheduleMerge, cancelSchedule, saveTrackingUrl, openMergeScheduledRun, doGet, updateTracking, openMergeAutoTrack, SIDEBAR_HTML, LOADING_HTML, showMerge, showSidebar};', ctx);
const api = ctx.api;
const status = r => sheet.grid[r - 1][5] || '';
const base = { sheetId: 7, draftId: 'd1', emailColumn: 'Email', senderName: 'Austin', from: '' };
const reset = (grid, hidden = []) => { sheet = makeSheet(7, grid, hidden); world.outbox = []; world.drafts = []; world.quota = 100; world.triggers = []; delete docProps.m['openmerge.job']; };
const HDR = ['First Name', 'Email', 'Chapter', 'Amount', 'CC'];
const count = fn => world.triggers.filter(t => t.fn === fn).length;
const jobs = () => count('openMergeScheduledRun'), autos = () => count('openMergeAutoTrack');

// ---------------------------------------------------------------- 1. core merge
reset([HDR,
  ['Ann <b>', 'ann@x.com', 'KS Zeta', '$40.00', ''],
  ['Bob', 'bob@x.com; bob2@x.com', 'KS Zeta', '$55.00', 'boss@x.com'],
  ['Hidden', 'hid@x.com', 'KS Zeta', '$1.00', ''],
  ['NoMail', '', 'KS Zeta', '$1.00', ''],
  ['Bad', 'not-an-email', 'KS Zeta', '$1.00', ''],
  ['Boom', 'boom@x.com', 'KS Zeta', '$1.00', ''],
  ['Cy', 'cy@x.com', 'KS Zeta', '$9.00', ''],
], [4]);

const setup = api.getSetup();
assert.equal(setup.emailColumn, 'Email'); assert.equal(setup.ready, 5); assert.equal(setup.job, null);

let r = api.sendMerge({ ...base, test: true, replyTo: 'office@x.com' });
assert.equal(r.testTo, 'me@x.com'); assert.equal(world.outbox[0].subject, '[TEST] Hi Ann <b> from KS Zeta');
assert.equal(sheet.grid[0].length, 5, 'a test must not add the status column');
assert.equal(autos(), 0, 'a test starts no tracking'); assert.equal(sheet.getConditionalFormatRules().length, 0);

r = api.sendMerge({ ...base, replyTo: 'office@x.com' });
assert.equal(r.sent, 3); assert.equal(r.failed, 2);
assert.equal(sheet.grid[0][5], 'Merge status');
assert.equal(status(2), 'EMAIL_SENT'); assert.equal(status(3), 'EMAIL_SENT'); assert.equal(status(4), '', 'hidden row untouched');
assert.ok(/^ERROR: Invalid email/.test(status(6))); assert.ok(/^ERROR: Mailbox/.test(status(7)));
const ann = world.outbox[1], bob = world.outbox[2];
assert.equal(ann.options.htmlBody, '<div>Hello Ann &lt;b&gt;, dues: $40.00<img alt="logo.png" width="5" src="cid:ii_abc"></div>', 'no pixel unless tracking is on');
assert.equal(ann.body, 'Hello Ann <b>, dues: $40.00');
assert.equal(ann.options.name, 'Austin'); assert.equal(ann.options.replyTo, 'office@x.com');
assert.equal(Object.keys(ann.options.inlineImages)[0], 'ii_abc'); assert.equal(ann.options.attachments[0].getName(), 'flyer.pdf');
assert.equal(bob.to, 'bob@x.com,bob2@x.com'); assert.equal(bob.options.cc, 'boss@x.com');
assert.ok(/thread:t1/.test(sheet.notes['2:6']));
assert.deepEqual(world.labels['Open Merge'].threads, ['t1', 't2', 't3'], 'sent threads are labelled');
assert.ok(world.drafts.find(d => d.to.includes('boom')).deleted, 'a failed send cleans up its draft');
assert.equal(userProps.m.replyTo, 'office@x.com');

const before = world.outbox.length; r = api.sendMerge(base);
assert.equal(r.sent, 0); assert.equal(r.failed, 2); assert.equal(world.outbox.length, before, 'rerun never re-sends');

assert.throws(() => api.sendMerge({ ...base, replyTo: 'nope' }), /Reply-to/);
const savedSubject = draftMsg.getSubject; draftMsg.getSubject = () => 'Hi {{Frist Name}}';
assert.throws(() => api.sendMerge(base), /frist name/); draftMsg.getSubject = savedSubject;

// replies and bounces
world.threads.t1.push('Ann <ann@x.com>'); world.threads.t2.push('Mail Delivery Subsystem <mailer-daemon@googlemail.com>');
api.updateTracking();
assert.equal(status(2), 'RESPONDED'); assert.equal(status(3), 'BOUNCED'); assert.equal(status(8), 'EMAIL_SENT');
assert.ok(/1 new replies, 1 new bounces/.test(world.alert));

// ---------------------------------------------------------------- 2. a Gmail error after sending must not cause a re-send
reset([HDR, ['Ann', 'ann@x.com', 'K', '$1', '']]);
world.breakThreads = true; r = api.sendMerge(base); world.breakThreads = false;
assert.equal(r.sent, 1); assert.equal(r.failed, 0); assert.equal(status(2), 'EMAIL_SENT');
r = api.sendMerge(base); assert.equal(world.outbox.length, 1, 'still exactly one email');

// ---------------------------------------------------------------- 3. drafts mode
reset([HDR, ['Ann', 'ann@x.com', 'K', '$1', ''], ['Bob', 'bob@x.com', 'K', '$2', '']]);
world.quota = 0;
r = api.sendMerge({ ...base, mode: 'draft', track: true, autoResume: true });
assert.equal(r.sent, 2); assert.equal(r.mode, 'draft'); assert.equal(world.outbox.length, 0, 'drafts mode sends nothing');
assert.equal(world.drafts.filter(d => !d.deleted && !d.sentOut).length, 2);
assert.equal(status(2), 'DRAFT_CREATED'); assert.ok(!/img src="https/.test(world.drafts[0].options.htmlBody), 'no pixel in drafts');
assert.equal(jobs(), 0); assert.equal(autos(), 0, 'drafts mode starts no tracking');

// ---------------------------------------------------------------- 4. open tracking
reset([HDR, ['Ann', 'ann@x.com', 'K', '$1', ''], ['Bob', 'bob@x.com', 'K', '$2', '']]);
assert.throws(() => api.sendMerge({ ...base, track: true }), /not set up/);
assert.throws(() => api.saveTrackingUrl('https://evil.example/exec'), /not a web app URL/);
assert.equal(api.saveTrackingUrl(' https://script.google.com/a/macros/sigep.net/s/AKfy_c-1/exec?x=1 '), 'https://script.google.com/macros/s/AKfy_c-1/exec');
r = api.sendMerge({ ...base, track: true });
assert.equal(r.sent, 2);
const pixel = /<img src="https:\/\/script\.google\.com\/macros\/s\/AKfy_c-1\/exec\?e=([a-f0-9]{16})&amp;s=7&amp;t=(\d+)" width="1"/.exec(world.outbox[0].options.htmlBody);
assert.ok(pixel, 'tracked emails carry the pixel');
const nowSec = Math.floor(Date.now() / 1000);
assert.ok(Math.abs(nowSec - Number(pixel[2])) < 5, 'the pixel carries the send time');
const token = pixel[1];
assert.ok(sheet.notes['2:6'].includes('id:' + token));
api.doGet({ parameter: { e: 'zzzz', s: '7' } }); api.doGet({ parameter: { e: token, s: '99' } }); api.doGet({});
assert.equal(status(2), 'EMAIL_SENT', 'bad hits change nothing');
api.doGet({ parameter: { e: token, s: '7', t: pixel[2] } }); api.doGet({ parameter: { e: token, s: '7', t: String(nowSec - 59) } });
assert.equal(status(2), 'EMAIL_SENT', 'an image request in the first minute is a mail system, not a reader');
api.doGet({ parameter: { e: token, s: '7', t: String(nowSec - 61) } });
assert.equal(status(2), 'EMAIL_OPENED', 'a request after the first minute counts');
sheet.grid[1][5] = 'EMAIL_SENT';   // put it back: the next hit has no t, like an email sent before this check existed
const out = api.doGet({ parameter: { e: token, s: '7' } });
assert.equal(out.text, ''); assert.equal(status(2), 'EMAIL_OPENED'); assert.equal(status(3), 'EMAIL_SENT');
assert.ok(/Opened/.test(sheet.notes['2:6']) && /thread:/.test(sheet.notes['2:6']));
const tid = /thread:(\S+)/.exec(sheet.notes['2:6'])[1]; world.threads[tid].push('Ann <ann@x.com>');
api.updateTracking(); assert.equal(status(2), 'RESPONDED', 'an opened row can still become RESPONDED');
api.doGet({ parameter: { e: token, s: '7' } }); assert.equal(status(2), 'RESPONDED', 'a late open never downgrades a status');
api.saveTrackingUrl('');

// ---------------------------------------------------------------- 5. scheduling
reset([HDR, ['Ann', 'ann@x.com', 'K', '$1', ''], ['Bob', 'bob@x.com', 'K', '$2', ''], ['Cy', 'cy@x.com', 'K', '$3', '']]);
assert.throws(() => api.scheduleMerge(base, Date.now() - 1000), /couple of minutes/);
const at = Date.now() + 3600e3;
let job = api.scheduleMerge(base, at);
assert.equal(job.at, at); assert.equal(jobs(), 1); assert.equal(world.triggers[0].fn, 'openMergeScheduledRun');
assert.equal(world.outbox.length, 0, 'scheduling sends nothing yet');
assert.throws(() => api.sendMerge(base), /scheduled merge is waiting/);
assert.throws(() => api.scheduleMerge(base, at), /already waiting/);
api.sendMerge({ ...base, test: true }); assert.equal(world.outbox.length, 1, 'tests are still allowed'); world.outbox = [];
api.cancelSchedule(); assert.equal(jobs(), 0); assert.equal(api.getSetup().job, null);
api.openMergeScheduledRun(); assert.equal(world.outbox.length, 0, 'a cancelled job never runs');

api.scheduleMerge(base, at); api.openMergeScheduledRun();
assert.equal(world.outbox.filter(m => !m.direct).length, 3); assert.equal(jobs(), 0); assert.equal(api.getSetup().job, null);
const report = world.outbox.find(m => m.direct);
assert.ok(/scheduled merge report/.test(report.subject) && /Sent 3 emails\./.test(report.body));
assert.ok(/Sent 3 emails/.test(api.getSetup().lastRun));

// ---------------------------------------------------------------- 6. daily limit: continue tomorrow
reset([HDR, ['Ann', 'ann@x.com', 'K', '$1', ''], ['Bob', 'bob@x.com', 'K', '$2', ''], ['Cy', 'cy@x.com', 'K', '$3', '']]);
world.quota = 1;
r = api.sendMerge(base);                      // without the option: just stops
assert.equal(r.sent, 1); assert.equal(r.quotaHit, true); assert.equal(r.remaining, 2); assert.equal(r.resumeAt, undefined); assert.equal(jobs(), 0);
world.quota = 1;
r = api.sendMerge({ ...base, autoResume: true });  // with it: queues the rest
assert.equal(r.sent, 1); assert.ok(r.resumeAt > Date.now() + 23 * 3600e3); assert.equal(jobs(), 1);
assert.equal(api.getSetup().job.continuing, true);
world.quota = 0; api.openMergeScheduledRun();       // next day, still capped: waits another day
assert.equal(jobs(), 1); assert.ok(/continuing in about 24 hours/.test(api.getSetup().lastRun));
world.quota = 50; api.openMergeScheduledRun();      // limit lifted: finishes
assert.equal(status(4), 'EMAIL_SENT'); assert.equal(jobs(), 0); assert.equal(api.getSetup().job, null);
assert.equal(world.outbox.filter(m => !m.direct).length, 3, 'three people, three emails, no duplicates');

// a job that finds the sheet busy retries shortly instead of dying
reset([HDR, ['Ann', 'ann@x.com', 'K', '$1', '']]);
api.scheduleMerge(base, at); world.locked = true; api.openMergeScheduledRun(); world.locked = false;
assert.equal(jobs(), 1); assert.equal(world.outbox.length, 0);
api.openMergeScheduledRun(); assert.equal(status(2), 'EMAIL_SENT');

// ---------------------------------------------------------------- 7. automatic tracking and colors
reset([HDR, ['Ann', 'ann@x.com', 'K', '$1', ''], ['Bob', 'bob@x.com', 'K', '$2', ''], ['Cy', 'cy@x.com', 'K', '$3', ''], ['Di', 'di@x.com', 'K', '$4', '']]);
world.quota = 3; api.sendMerge(base); world.quota = 50; api.sendMerge(base);
assert.equal(autos(), 1, 'one tracking trigger, however many sends'); assert.equal(world.triggers.find(t => t.fn === 'openMergeAutoTrack').minutes, 5);
world.triggers.push({ fn: 'openMergeAutoTrack', hours: 1, getHandlerFunction: () => 'openMergeAutoTrack' });   // left behind by an older copy of the script
sheet.grid[4][5] = ''; api.sendMerge(base);
assert.equal(autos(), 1, 'the next send replaces an old slower trigger'); assert.equal(world.triggers.find(t => t.fn === 'openMergeAutoTrack').minutes, 5);
world.fetched = 0; world.searches = []; api.openMergeAutoTrack();
assert.equal(world.fetched, 0, 'no new mail: one search, and no thread is opened'); assert.deepEqual(world.searches, ['-from:me newer_than:11d']); assert.equal(autos(), 1);
const fmt = sheet.getConditionalFormatRules();
assert.deepEqual(fmt.map(x => x.text + ' ' + x.color), ['EMAIL_OPENED #93c47d', 'RESPONDED #93c47d', 'BOUNCED #e06666', 'ERROR #e06666'], 'colors set once, EMAIL_SENT left plain');
assert.ok(fmt.every(x => x.getRanges()[0].getColumn() === 6));

const threadOf = row => /thread:(\S+)/.exec(sheet.notes[row + ':6'])[1];
world.threads[threadOf(2)].push('Ann <ann@x.com>'); world.threads[threadOf(3)].push('Mail Delivery Subsystem <mailer-daemon@googlemail.com>');
world.alert = ''; world.fetched = 0; api.openMergeAutoTrack();
assert.equal(status(2), 'RESPONDED'); assert.equal(status(3), 'BOUNCED'); assert.equal(status(4), 'EMAIL_SENT');
assert.equal(world.fetched, 2, 'only the two threads with new mail are opened');
assert.equal(world.alert, '', 'the trigger never opens a dialog'); assert.equal(autos(), 1, 'rows still waiting: keep watching');

// coexistence: neither handler deletes the other's trigger
api.scheduleMerge(base, at); assert.equal(jobs(), 1); assert.equal(autos(), 1);
api.cancelSchedule(); assert.equal(jobs(), 0); assert.equal(autos(), 1, 'cancelling a schedule keeps tracking');
api.scheduleMerge(base, at);

// the window: rows sent more than 10 days ago are no longer watched
[4, 5].forEach(row => { sheet.notes[row + ':6'] = sheet.notes[row + ':6'].replace(/Sent \S+/, 'Sent 2020-01-01'); });
world.threads[threadOf(4)].push('Cy <cy@x.com>');
api.openMergeAutoTrack();
assert.equal(status(4), 'EMAIL_SENT', 'outside the window: not checked automatically');
assert.equal(autos(), 0, 'nothing left to watch: the trigger removes itself'); assert.equal(jobs(), 1, 'and leaves the scheduled merge alone');
api.updateTracking(); assert.equal(status(4), 'RESPONDED', 'the menu item still checks every row');
api.cancelSchedule();

// on a sheet with no status column the trigger does nothing and cleans itself up
reset([HDR.slice(0, 5), ['Ann', 'ann@x.com', 'K', '$1', '']]); world.triggers = [{ fn: 'openMergeAutoTrack', getHandlerFunction: () => 'openMergeAutoTrack' }];
api.openMergeAutoTrack(); assert.equal(autos(), 0); assert.equal(sheet.grid[0].length, 5, 'tracking never adds a status column');

// ---------------------------------------------------------------- 8. follow-ups in the same conversation
reset([HDR.slice(0, 5), ['Ann', 'ann@x.com', 'K', '$1', ''], ['Bob', 'bob@x.com', 'K', '$2', ''], ['Cy', 'cy@x.com', 'K', '$3', 'boss@x.com'], ['Di', 'di@x.com', 'K', '$4', ''], ['Hid', 'hid@x.com', 'K', '$5', '']], [6]);
const fu = { ...base, followUp: 'noreply' };
r = api.sendMerge(fu);
assert.equal(r.sent, 0); assert.ok(/Nobody to follow up/.test(r.note)); assert.equal(sheet.grid[0].length, 5, 'a follow-up never creates the status column');
assert.throws(() => api.sendMerge({ ...fu, mode: 'draft' }), /cannot be created as a draft/);
const gmailService = ctx.Gmail; ctx.Gmail = undefined;
assert.throws(() => api.sendMerge(fu), /one-time setup/); assert.equal(api.getSetup().gmailApi, false);
assert.equal(api.sendMerge(base).sent, 4, 'an ordinary merge needs no Gmail API');   // the original: Ann, Bob, Cy, Di (row 6 is hidden)
ctx.Gmail = gmailService; assert.equal(api.getSetup().gmailApi, true);

world.outbox = [];
world.threads[threadOf(2)].push('Ann <ann@x.com>');           // Ann replied and Bob bounced, but nothing has checked yet
world.threads[threadOf(3)].push('Mail Delivery Subsystem <mailer-daemon@googlemail.com>');
sheet.grid[3][5] = 'EMAIL_OPENED';                            // Cy opened it
assert.equal(api.countReady(7, 'Email', 'noreply', 'd2'), 4); assert.equal(api.countReady(7, 'Email', 'noopen', 'd2'), 3);
assert.equal(api.countReady(7, 'Email'), 0, 'the normal count is unchanged');

const notesBefore = JSON.stringify(sheet.notes);
r = api.sendMerge({ ...fu, draftId: 'd2', test: true });
assert.equal(r.testTo, 'me@x.com'); assert.ok(world.outbox[0].direct); assert.equal(JSON.stringify(sheet.notes), notesBefore, 'a follow-up test marks nothing');
world.outbox = [];

r = api.sendMerge({ ...fu, draftId: 'd2' });
assert.equal(r.sent, 2); assert.equal(r.skipped, 2); assert.equal(r.failed, 0); assert.equal(r.followUp, true);
assert.equal(status(2), 'RESPONDED', 'a reply found at send time is recorded, not followed up');
assert.equal(status(3), 'BOUNCED'); assert.equal(status(4), 'EMAIL_OPENED', 'a follow-up leaves the status alone'); assert.equal(status(5), 'EMAIL_SENT');
assert.deepEqual(world.outbox.map(m => m.to), ['cy@x.com', 'di@x.com']); assert.ok(world.outbox.every(m => m.inThread && m.user === 'me'), 'sent into the old thread, not as a new email');
assert.equal(world.outbox[0].headers, 'In-Reply-To: <mid-' + threadOf(4) + '>\r\nReferences: <mid-' + threadOf(4) + '>\r\n', 'reply headers point at the original');
assert.ok(world.drafts.filter(d => /^Re: /.test(d.subject)).every(d => d.deleted), 'the working draft is cleaned up');
assert.equal(world.outbox[0].subject, 'Re: Hi Cy from K', 'keeps the conversation subject'); assert.equal(world.outbox[0].thread, threadOf(4));
assert.ok(/Hello Cy, dues: \$3/.test(world.outbox[0].options.htmlBody)); assert.equal(world.outbox[0].options.cc, 'boss@x.com');
assert.ok(/\nFollow-up \S+ \S+ fu:d2$/.test(sheet.notes['4:6']) && /thread:/.test(sheet.notes['4:6']));
assert.equal(autos(), 1);

r = api.sendMerge({ ...fu, draftId: 'd2' });
assert.equal(r.sent, 0); assert.equal(world.outbox.length, 2, 'the same follow-up never goes to a row twice');
assert.equal(api.countReady(7, 'Email', 'noreply', 'd22'), 2, 'a different draft, even one with a longer id, is a new follow-up');
assert.equal(api.sendMerge(base).sent, 0, 'a normal merge still sends these rows nothing');

r = api.sendMerge({ ...fu, followUp: 'noopen', draftId: 'd1' });
assert.deepEqual(world.outbox.slice(2).map(m => m.to), ['di@x.com'], 'not-opened only');
r = api.sendMerge({ ...fu, followUp: 'all', draftId: 'd22' });
assert.deepEqual(world.outbox.slice(3).map(m => m.to), ['ann@x.com', 'cy@x.com', 'di@x.com'], 'everyone but the bounce and the hidden row');
assert.equal(world.outbox[3].subject, 'Re: Hi Ann from K');

// a failed follow-up must never become ERROR: that status would re-send the original
reset([HDR.slice(0, 5), ['Ann', 'ann@x.com', 'K', '$1', ''], ['Bob', 'bob@x.com', 'K', '$2', '']]);
api.sendMerge(base); world.outbox = [];
world.failThread = true; r = api.sendMerge(fu); world.failThread = false;
assert.equal(r.failed, 2); assert.equal(r.sent, 0); assert.equal(status(2), 'EMAIL_SENT'); assert.ok(/Follow-up failed .*Thread send exploded/.test(sheet.notes['2:6']));
assert.equal(api.sendMerge(base).sent, 0); assert.equal(world.outbox.length, 0, 'the original is not sent again');
world.quota = 1; r = api.sendMerge(fu);                       // the retry works, and stops cleanly at the daily limit
assert.equal(r.sent, 1); assert.equal(r.quotaHit, true); assert.equal(r.remaining, 1); assert.equal(status(3), 'EMAIL_SENT');
world.quota = 50;

// scheduled follow-up: runs by itself and reports in follow-up terms
api.scheduleMerge(fu, at); api.openMergeScheduledRun();
assert.deepEqual(world.outbox.filter(m => m.inThread).map(m => m.to), ['ann@x.com', 'bob@x.com']);
assert.ok(/Sent 1 follow-ups\./.test(world.outbox.find(m => m.direct).body)); assert.equal(jobs(), 0);

// a follow-up restarts the 10-day watch for replies
sheet.notes['2:6'] = sheet.notes['2:6'].replace(/Sent \S+/, 'Sent 2020-01-01'); sheet.notes['3:6'] = sheet.notes['3:6'].replace(/Sent \S+/, 'Sent 2020-01-01');
api.openMergeAutoTrack(); assert.equal(autos(), 1, 'old original, recent follow-up: still watched');
sheet.notes['2:6'] = 'Sent 2020-01-01 09:00\nthread:' + threadOf(2); sheet.notes['3:6'] = 'Sent 2020-01-01 09:00\nthread:' + threadOf(3);
api.openMergeAutoTrack(); assert.equal(autos(), 0);

// ---------------------------------------------------------------- 9. sidebar script parses
const js = api.SIDEBAR_HTML.match(/<script>([\s\S]*)<\/script>/)[1];
new vm.Script(js);
assert.ok(js.includes("join('\\n\\n')"));
['draft', 'emailColumn', 'senderName', 'replyTo', 'from', 'fromWrap', 'optDraft', 'optResume', 'optFollow', 'followBox', 'followSetup', 'followWho', 'optTrack', 'trackToggle', 'trackBox', 'trackUrl', 'trackSave',
 'ready', 'readyWord', 'quota', 'test', 'send', 'when', 'schedule', 'job', 'jobText', 'cancelJob', 'lastRun', 'msg', 'sheetName', 'refresh']
  .forEach(id => assert.ok(api.SIDEBAR_HTML.includes('id="' + id + '"'), 'sidebar is missing #' + id));
(js.match(/el\('([A-Za-z]+)'\)/g) || []).forEach(m => { const id = m.slice(4, -2); assert.ok(api.SIDEBAR_HTML.includes('id="' + id + '"'), 'script refers to missing #' + id); });

// ---------------------------------------------------------------- loading panel
const shown = [];
ctx.HtmlService.createHtmlOutput = h => { const o = { h, setWidth() { return o; }, setHeight() { return o; }, setTitle() { return o; } }; return o; };
const ui = ctx.SpreadsheetApp.getUi; ctx.SpreadsheetApp.getUi = () => ({ showModalDialog: o => shown.push(['dialog', o.h]), showSidebar: o => shown.push(['sidebar', o.h]) });
api.showMerge(); api.showSidebar(); ctx.SpreadsheetApp.getUi = ui;
assert.deepEqual(shown, [['dialog', api.LOADING_HTML], ['sidebar', api.SIDEBAR_HTML]], 'the menu opens the loading panel; the panel opens the sidebar');
const ljs = api.LOADING_HTML.match(/<script>([\s\S]*)<\/script>/)[1];
new vm.Script(ljs);
assert.ok(/\.showSidebar\(\)/.test(ljs) && /google\.script\.host\.close\(\)/.test(ljs), 'the loading panel opens the sidebar, then closes itself');
assert.ok(!/splash/i.test(api.SIDEBAR_HTML), 'the sidebar no longer carries the startup animation');

console.log('ALL CHECKS PASSED');
