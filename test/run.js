// Runs the merge logic against mocked Sheets and Gmail services.  Usage: node test/run.js
const fs = require('fs'), vm = require('vm');
const src = fs.readFileSync(require('path').join(__dirname, '..', 'Code.gs'), 'utf8');

// ---- mocks ----
function makeSheet(grid, hidden) {
  const notes = {};
  const sheet = {
    grid, notes,
    getSheetId: () => 7, getName: () => 'Recipients',
    getLastRow: () => grid.length, getLastColumn: () => Math.max(...grid.map(r => r.length)),
    getMaxColumns: () => 26,
    insertColumnAfter() {},
    isRowHiddenByFilter: r => hidden.includes(r), isRowHiddenByUser: () => false,
    getRange(r, c, nr = 1, nc = 1) {
      return {
        getDisplayValues: () => Array.from({length: nr}, (_, i) => Array.from({length: nc}, (_, j) => String((grid[r-1+i]||[])[c-1+j] ?? ''))),
        getValues() { return this.getDisplayValues(); },
        getNotes: () => Array.from({length: nr}, (_, i) => [notes[(r+i)+':'+c] || '']),
        setValue(v) { while (grid[r-1].length < c) grid[r-1].push(''); grid[r-1][c-1] = v; return this; },
        setNote(n) { notes[r+':'+c] = n; return this; },
        setFontWeight() { return this; },
      };
    },
  };
  return sheet;
}
const outbox = [];
let quota = 100, tid = 0, alertText = '';
const threads = {};
const blob = name => ({ getName: () => name });
const draftMsg = {
  getSubject: () => 'Hi {{ First Name }} from {{chapter}}',
  getBody: () => '<div>Hello {{First&nbsp;<b>Name</b>}}, dues: {{Amount}}<img alt="logo.png" width="5" src="cid:ii_abc"></div>',
  getPlainBody: () => 'Hello {{First Name}}, dues: {{Amount}}',
  getAttachments: o => o.includeAttachments === false ? [blob('logo.png')] : [blob('flyer.pdf')],
};
let sheet;
const ctx = {
  console,
  SpreadsheetApp: { getActiveSheet: () => sheet, getActive: () => ({ getSheets: () => [sheet] }), flush() {},
    getUi: () => ({ alert: t => { alertText = t; } }) },
  GmailApp: {
    getDrafts: () => [{ getId: () => 'd1', getMessage: () => draftMsg }],
    getDraft: id => id === 'd1' ? { getMessage: () => draftMsg } : null,
    getAliases: () => [],
    sendEmail: (to, subject, body, options) => outbox.push({ to, subject, body, options, test: true }),
    createDraft: (to, subject, body, options) => ({
      deleteDraft() {},
      send() {
        if (to.includes('boom')) throw new Error('Mailbox exploded');
        if (quota <= 0) throw new Error('Service invoked too many times for one day: email.');
        quota--; const id = 't' + (++tid); threads[id] = ['Me <me@x.com>'];
        outbox.push({ to, subject, body, options });
        return { getThread: () => ({ getId: () => id }) };
      } }),
    getThreadById: id => threads[id] ? { getMessages: () => threads[id].map(f => ({ getFrom: () => f })) } : null,
  },
  MailApp: { getRemainingDailyQuota: () => quota },
  Session: { getEffectiveUser: () => ({ getEmail: () => 'me@x.com' }), getScriptTimeZone: () => 'America/Denver' },
  PropertiesService: { getUserProperties: () => ({ getProperty: () => null, setProperty() {} }) },
  LockService: { getDocumentLock: () => ({ tryLock: () => true, releaseLock() {} }) },
  Utilities: { formatDate: () => '2026-11-28 15:30' },
  HtmlService: {},
};
vm.createContext(ctx);
vm.runInContext(src + '\n;this.api = {getSetup, countReady, sendMerge, updateTracking, fillTemplate_, normKey_, checkMarkers_, classifyThread_, SIDEBAR_HTML};', ctx);
const api = ctx.api;
const assert = require('assert');

// ---- scenario ----
sheet = makeSheet([
  ['First Name', 'Email', 'Chapter', 'Amount', 'CC'],
  ['Ann <b>',   'ann@x.com', 'KS Zeta', '$40.00', ''],
  ['Bob',       'bob@x.com; bob2@x.com', 'KS Zeta', '$55.00', 'boss@x.com'],
  ['Hidden',    'hid@x.com', 'KS Zeta', '$1.00', ''],
  ['NoMail',    '', 'KS Zeta', '$1.00', ''],
  ['Bad',       'not-an-email', 'KS Zeta', '$1.00', ''],
  ['Boom',      'boom@x.com', 'KS Zeta', '$1.00', ''],
  ['Cy',        'cy@x.com', 'KS Zeta', '$9.00', ''],
], [4]);

const setup = api.getSetup();
assert.equal(setup.emailColumn, 'Email'); assert.equal(setup.ready, 5);
assert.deepEqual([...setup.columns], ['First Name','Email','Chapter','Amount','CC']);

const cfg = { sheetId: 7, draftId: 'd1', emailColumn: 'Email', senderName: 'Austin', from: '' };
// test send: goes to me, marks nothing
let r = api.sendMerge({ ...cfg, test: true });
assert.equal(r.testTo, 'me@x.com'); assert.equal(outbox[0].subject, '[TEST] Hi Ann <b> from KS Zeta');
assert.equal(sheet.grid[0].length, 5, 'test must not add status column');

r = api.sendMerge(cfg);
assert.equal(r.sent, 3); assert.equal(r.failed, 2);
assert.equal(sheet.grid[0][5], 'Merge status');
assert.equal(sheet.grid[1][5], 'EMAIL_SENT'); assert.equal(sheet.grid[2][5], 'EMAIL_SENT');
assert.equal(sheet.grid[3][5] || '', '', 'hidden row untouched');
assert.ok(/^ERROR: Invalid email/.test(sheet.grid[5][5])); assert.ok(/^ERROR: Mailbox/.test(sheet.grid[6][5]));
const ann = outbox[1], bob = outbox[2];
assert.equal(ann.options.htmlBody, '<div>Hello Ann &lt;b&gt;, dues: $40.00<img alt="logo.png" width="5" src="cid:ii_abc"></div>');
assert.equal(ann.body, 'Hello Ann <b>, dues: $40.00');
assert.equal(ann.options.name, 'Austin'); assert.equal(Object.keys(ann.options.inlineImages)[0], 'ii_abc');
assert.equal(ann.options.attachments[0].getName(), 'flyer.pdf');
assert.equal(bob.to, 'bob@x.com,bob2@x.com'); assert.equal(bob.options.cc, 'boss@x.com');
assert.ok(/thread:t1/.test(sheet.notes['2:6']));

// rerun: only ERROR rows retried, no duplicates to Ann/Bob/Cy
const before = outbox.length; r = api.sendMerge(cfg);
assert.equal(r.sent, 0); assert.equal(r.failed, 2); assert.equal(outbox.length, before);

// bad marker blocks the send
const saved = draftMsg.getSubject; draftMsg.getSubject = () => 'Hi {{Frist Name}}';
assert.throws(() => api.sendMerge(cfg), /frist name/); draftMsg.getSubject = saved;

// quota stop
sheet.grid.push(['Dee', 'dee@x.com', 'KS Zeta', '$2.00', '', '']); sheet.grid.push(['Eli', 'eli@x.com', 'KS Zeta', '$2.00', '', '']);
sheet.grid[5][5] = 'x'; sheet.grid[6][5] = 'x'; quota = 1;
r = api.sendMerge(cfg);
assert.equal(r.sent, 1); assert.equal(r.quotaHit, true); assert.equal(r.remaining, 1);
assert.equal(sheet.grid[9][5] || '', '');

// tracking
threads.t1.push('Ann <ann@x.com>'); threads.t2.push('Mail Delivery Subsystem <mailer-daemon@googlemail.com>');
api.updateTracking();
assert.equal(sheet.grid[1][5], 'RESPONDED'); assert.equal(sheet.grid[2][5], 'BOUNCED'); assert.equal(sheet.grid[7][5], 'EMAIL_SENT');
assert.ok(/1 new replies, 1 new bounces/.test(alertText));

// sidebar script parses
const js = api.SIDEBAR_HTML.match(/<script>([\s\S]*)<\/script>/)[1];
new vm.Script(js);
assert.ok(js.includes("join('\\n\\n')"));
console.log('ALL CHECKS PASSED');
