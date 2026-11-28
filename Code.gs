/**
 * EPISTOLE: a free mail merge for Gmail that lives inside a Google Sheet.
 * https://github.com/AustinMDrake/epistole-mail-merge  (MIT License)
 *
 * @OnlyCurrentDoc  Limits spreadsheet access to the sheet this script is
 * attached to, instead of every spreadsheet in the account.
 *
 * SETUP (once per spreadsheet, on a computer)
 *   1. Open the Google Sheet that holds your recipients.
 *      Row 1 = column headers (for example: Email | First Name | Chapter).
 *      One recipient per row underneath.
 *   2. Extensions > Apps Script. Delete whatever is in the editor,
 *      paste this whole file, click Save.
 *   3. Reload the spreadsheet. A "Mail Merge" menu appears next to Help.
 *   4. Mail Merge > Start mail merge. The first time, Google asks you to
 *      authorize the script (Advanced > Go to project > Allow).
 *
 * EVERY TIME YOU SEND
 *   1. Write the email as a normal Gmail DRAFT. Leave "To" empty.
 *      Put {{Column Header}} wherever a value from the sheet should go,
 *      in the subject or the body: "Hi {{First Name}},"
 *   2. Mail Merge > Start mail merge, pick the draft, send yourself a test,
 *      then send.
 *
 * WHAT IT DOES
 *   - Keeps the draft's formatting, links, inline images and attachments.
 *   - Writes EMAIL_SENT in a "Merge status" column, and never emails a row
 *     that already has a status, so it is safe to run again.
 *   - Skips rows hidden by a filter or hidden by hand (filter = segment).
 *   - Optional columns named CC and BCC are used if they exist.
 *   - Mail Merge > Check replies & bounces updates the status column to
 *     RESPONDED or BOUNCED.
 *   - Stops cleanly at Gmail's daily limit; run it again the next day and
 *     it picks up where it left off.
 */

const STATUS_HEADER = 'Merge status';
const STATUS = { SENT: 'EMAIL_SENT', RESPONDED: 'RESPONDED', BOUNCED: 'BOUNCED', ERROR: 'ERROR' };
const MAX_RUNTIME_MS = 4.5 * 60 * 1000;   // Apps Script kills a run at 6 minutes
const MAX_DRAFTS_LISTED = 30;
const MARKER_RE = /\{\{([^{}]{1,200})\}\}/g;

/* ------------------------------------------------------------------ */
/* Menu                                                                */
/* ------------------------------------------------------------------ */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Mail Merge')
    .addItem('Start mail merge', 'showSidebar')
    .addItem('Check replies & bounces', 'updateTracking')
    .addSeparator()
    .addItem('Emails left today', 'showQuota')
    .addToUi();
}

function showSidebar() {
  const html = HtmlService.createHtmlOutput(SIDEBAR_HTML).setTitle('Mail Merge');
  SpreadsheetApp.getUi().showSidebar(html);
}

function showQuota() {
  SpreadsheetApp.getUi().alert(
    'You can email ' + MailApp.getRemainingDailyQuota() + ' more recipients today.\n\n' +
    'Google resets this limit on a rolling 24 hours.'
  );
}

/* ------------------------------------------------------------------ */
/* Called by the sidebar                                               */
/* ------------------------------------------------------------------ */

function getSetup() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const table = readTable_(sheet);
  const columns = table.headers.filter(function (h) {
    return h && h.toLowerCase() !== STATUS_HEADER.toLowerCase();
  });
  const emailColumn = guessEmailColumn_(table);

  const drafts = GmailApp.getDrafts().slice(0, MAX_DRAFTS_LISTED).map(function (d) {
    return { id: d.getId(), subject: d.getMessage().getSubject() || '(no subject)' };
  });

  let aliases = [];
  try { aliases = GmailApp.getAliases(); } catch (e) { aliases = []; }

  return {
    sheetId: sheet.getSheetId(),
    sheetName: sheet.getName(),
    columns: columns,
    emailColumn: emailColumn,
    drafts: drafts,
    aliases: aliases,
    me: Session.getEffectiveUser().getEmail(),
    senderName: PropertiesService.getUserProperties().getProperty('senderName') || '',
    quota: MailApp.getRemainingDailyQuota(),
    ready: emailColumn ? countReady(sheet.getSheetId(), emailColumn) : 0
  };
}

function countReady(sheetId, emailColumn) {
  const sheet = getSheetById_(sheetId);
  const table = readTable_(sheet);
  const emailIdx = table.headers.indexOf(emailColumn);
  if (emailIdx < 0) return 0;
  return eligibleRows_(sheet, table, emailIdx, findStatusIdx_(table.headers)).length;
}

/**
 * cfg = { sheetId, draftId, emailColumn, senderName, from, test }
 * test: true sends the first pending row's email to yourself and marks nothing.
 */
function sendMerge(cfg) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(2000)) {
    throw new Error('A merge is already running on this spreadsheet. Wait for it to finish.');
  }
  try {
    return runMerge_(cfg);
  } finally {
    lock.releaseLock();
  }
}

function runMerge_(cfg) {
  const started = Date.now();
  const test = !!cfg.test;
  const sheet = getSheetById_(cfg.sheetId);
  const table = readTable_(sheet);

  const emailIdx = table.headers.indexOf(cfg.emailColumn);
  if (emailIdx < 0) throw new Error('Could not find the column "' + cfg.emailColumn + '". Reopen the sidebar.');

  const template = loadTemplate_(cfg.draftId);
  checkMarkers_(template, table.headers);

  let statusIdx = findStatusIdx_(table.headers);
  if (!test && statusIdx < 0) statusIdx = addStatusColumn_(sheet, table.headers.length);

  const todo = eligibleRows_(sheet, table, emailIdx, statusIdx);
  const res = { sent: 0, failed: 0, remaining: 0, errors: [], timedOut: false, quotaHit: false, test: test };
  if (!todo.length) {
    res.note = 'Nothing to send: every visible row with an email address already has a status.';
    return res;
  }

  const keys = table.headers.map(normKey_);
  const ccIdx = keys.indexOf('cc');
  const bccIdx = keys.indexOf('bcc');
  const me = Session.getEffectiveUser().getEmail();
  const tz = Session.getScriptTimeZone();

  const senderName = String(cfg.senderName || '').trim();
  if (!test) PropertiesService.getUserProperties().setProperty('senderName', senderName);
  let from = '';
  if (cfg.from && cfg.from !== me) {
    if (GmailApp.getAliases().indexOf(cfg.from) < 0) {
      throw new Error(cfg.from + ' is not set up as a "Send mail as" address in your Gmail settings.');
    }
    from = cfg.from;
  }

  let quota = MailApp.getRemainingDailyQuota();

  for (let i = 0; i < todo.length; i++) {
    const item = todo[i];

    if (Date.now() - started > MAX_RUNTIME_MS) {
      res.timedOut = true;
      res.remaining = todo.length - i;
      break;
    }

    const data = {};
    keys.forEach(function (k, c) { if (k && !(k in data)) data[k] = item.row[c]; });

    const cell = test ? null : sheet.getRange(item.rowNum, statusIdx + 1);
    let draft = null;
    try {
      const to = parseRecipients_(item.to);
      const cc = ccIdx >= 0 ? parseRecipients_(item.row[ccIdx], true) : [];
      const bcc = bccIdx >= 0 ? parseRecipients_(item.row[bccIdx], true) : [];
      const needed = test ? 1 : to.length + cc.length + bcc.length;
      if (needed > quota) {
        res.quotaHit = true;
        res.remaining = todo.length - i;
        break;
      }

      const subject = fillTemplate_(template.subject, data, false);
      const plain = fillTemplate_(template.plain, data, false);
      const options = {
        htmlBody: fillTemplate_(template.html, data, true),
        attachments: template.attachments,
        inlineImages: template.inlineImages
      };
      if (senderName) options.name = senderName;
      if (from) options.from = from;

      if (test) {
        GmailApp.sendEmail(me, '[TEST] ' + subject, plain, options);
        res.sent = 1;
        res.testTo = me;
        res.previewOf = item.to;
        res.remaining = todo.length;
        break;
      }

      if (cc.length) options.cc = cc.join(',');
      if (bcc.length) options.bcc = bcc.join(',');

      // Sending through a draft (instead of sendEmail) hands back the sent
      // message, which is how replies and bounces get matched to a row later.
      draft = GmailApp.createDraft(to.join(','), subject, plain, options);
      const sent = draft.send();
      draft = null;
      quota -= needed;

      const stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
      cell.setValue(STATUS.SENT).setNote('Sent ' + stamp + '\nthread:' + sent.getThread().getId());
      res.sent++;
    } catch (e) {
      if (draft) { try { draft.deleteDraft(); } catch (ignore) { /* nothing to clean up */ } }
      const msg = String((e && e.message) || e);
      if (test) throw new Error('Test failed (row ' + item.rowNum + '): ' + msg);
      if (/too many times|quota|limit exceeded/i.test(msg)) {
        res.quotaHit = true;
        res.remaining = todo.length - i;
        break;
      }
      cell.setValue(STATUS.ERROR + ': ' + msg);
      res.failed++;
      if (res.errors.length < 5) res.errors.push('Row ' + item.rowNum + ': ' + msg);
    }
    if (!test) SpreadsheetApp.flush();   // save progress row by row
  }

  res.quota = MailApp.getRemainingDailyQuota();
  return res;
}

/* ------------------------------------------------------------------ */
/* Replies and bounces                                                 */
/* ------------------------------------------------------------------ */

function updateTracking() {
  const ui = SpreadsheetApp.getUi();
  const sheet = SpreadsheetApp.getActiveSheet();
  const table = readTable_(sheet);
  const statusIdx = findStatusIdx_(table.headers);
  if (statusIdx < 0 || !table.rows.length) {
    ui.alert('No "' + STATUS_HEADER + '" column on this sheet yet. Send a merge first.');
    return;
  }

  const started = Date.now();
  let mine = [Session.getEffectiveUser().getEmail()];
  try { mine = mine.concat(GmailApp.getAliases()); } catch (e) { /* no aliases */ }
  mine = mine.map(function (a) { return a.toLowerCase(); });

  const range = sheet.getRange(2, statusIdx + 1, table.rows.length, 1);
  const values = range.getValues();
  const notes = range.getNotes();
  let responded = 0, bounced = 0, checked = 0, stoppedEarly = false;

  for (let r = 0; r < values.length; r++) {
    if (String(values[r][0]).trim() !== STATUS.SENT) continue;
    const m = /thread:(\S+)/.exec(notes[r][0] || '');
    if (!m) continue;
    if (Date.now() - started > MAX_RUNTIME_MS) { stoppedEarly = true; break; }

    let thread = null;
    try { thread = GmailApp.getThreadById(m[1]); } catch (e) { thread = null; }
    if (!thread) continue;
    checked++;

    const state = classifyThread_(thread.getMessages().map(function (msg) { return msg.getFrom(); }), mine);
    if (state) {
      sheet.getRange(r + 2, statusIdx + 1).setValue(state);
      if (state === STATUS.BOUNCED) bounced++; else responded++;
    }
  }

  ui.alert(
    'Checked ' + checked + ' sent emails.\n' +
    responded + ' new replies, ' + bounced + ' new bounces.' +
    (stoppedEarly ? '\n\nRan out of time. Run it again to check the rest.' : '')
  );
}

/** senders: the From line of every message in a thread. mine: my addresses, lowercase. */
function classifyThread_(senders, mine) {
  let state = null;
  senders.forEach(function (raw) {
    const from = String(raw).toLowerCase();
    if (/mailer-daemon|postmaster@/.test(from)) {
      state = STATUS.BOUNCED;
    } else if (state !== STATUS.BOUNCED && !mine.some(function (a) { return from.indexOf(a) >= 0; })) {
      state = STATUS.RESPONDED;
    }
  });
  return state;
}

/* ------------------------------------------------------------------ */
/* Sheet helpers                                                       */
/* ------------------------------------------------------------------ */

function getSheetById_(id) {
  const sheets = SpreadsheetApp.getActive().getSheets();
  for (let i = 0; i < sheets.length; i++) {
    if (sheets[i].getSheetId() === id) return sheets[i];
  }
  throw new Error('That sheet tab no longer exists. Close and reopen the sidebar.');
}

/** Reads the sheet as displayed, so dates and currency merge exactly as they look. */
function readTable_(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 1 || lastCol < 1) {
    throw new Error('This sheet is empty. Put column headers in row 1 and one recipient per row below.');
  }
  const values = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  return {
    headers: values[0].map(function (h) { return String(h).trim(); }),
    rows: values.slice(1)
  };
}

function findStatusIdx_(headers) {
  const want = STATUS_HEADER.toLowerCase();
  for (let i = 0; i < headers.length; i++) {
    if (headers[i].toLowerCase() === want) return i;
  }
  return -1;
}

/** Adds the status column after the last header. Returns its 0-based index. */
function addStatusColumn_(sheet, headerCount) {
  const col = headerCount + 1;
  if (sheet.getMaxColumns() < col) sheet.insertColumnAfter(sheet.getMaxColumns());
  sheet.getRange(1, col).setValue(STATUS_HEADER).setFontWeight('bold');
  return col - 1;
}

function guessEmailColumn_(table) {
  for (let i = 0; i < table.headers.length; i++) {
    if (/e-?mail/i.test(table.headers[i])) return table.headers[i];
  }
  const first = table.rows[0] || [];
  for (let j = 0; j < first.length; j++) {
    if (table.headers[j] && String(first[j]).indexOf('@') > 0) return table.headers[j];
  }
  return '';
}

/** Rows that have an address, no status yet (or a past ERROR), and are not hidden. */
function eligibleRows_(sheet, table, emailIdx, statusIdx) {
  const out = [];
  table.rows.forEach(function (row, i) {
    const rowNum = i + 2;
    const to = String(row[emailIdx] || '').trim();
    if (!to) return;
    const status = statusIdx >= 0 ? String(row[statusIdx] || '').trim() : '';
    if (status && status.toUpperCase().indexOf(STATUS.ERROR) !== 0) return;
    if (sheet.isRowHiddenByFilter(rowNum) || sheet.isRowHiddenByUser(rowNum)) return;
    out.push({ rowNum: rowNum, row: row, to: to });
  });
  return out;
}

function parseRecipients_(cell, optional) {
  const list = String(cell || '').split(/[,;\n]/)
    .map(function (s) { return s.trim(); })
    .filter(function (s) { return s; });
  if (!list.length) {
    if (optional) return [];
    throw new Error('No email address');
  }
  list.forEach(function (a) {
    if (!/^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+$/.test(a)) throw new Error('Invalid email address: ' + a);
  });
  return list;
}

/* ------------------------------------------------------------------ */
/* Template helpers                                                    */
/* ------------------------------------------------------------------ */

function loadTemplate_(draftId) {
  let draft = null;
  try { draft = GmailApp.getDraft(draftId); } catch (e) { draft = null; }
  if (!draft) throw new Error('That draft no longer exists. Press the refresh arrow and pick it again.');

  const msg = draft.getMessage();
  const html = msg.getBody();
  const inline = msg.getAttachments({ includeInlineImages: true, includeAttachments: false });
  const attachments = msg.getAttachments({ includeInlineImages: false });

  return {
    subject: msg.getSubject() || '',
    plain: msg.getPlainBody() || '',
    html: html,
    attachments: attachments,
    inlineImages: mapInlineImages_(html, inline)
  };
}

/**
 * Gmail writes pasted images as <img src="cid:XYZ" alt="filename.png">.
 * To resend them we need { XYZ: blob }. Match by filename, fall back to order.
 */
function mapInlineImages_(html, blobs) {
  const byName = {};
  blobs.forEach(function (b) { if (!(b.getName() in byName)) byName[b.getName()] = b; });
  const map = {};
  const tags = html.match(/<img\b[^>]*>/gi) || [];
  let n = 0;
  tags.forEach(function (tag) {
    const cid = /\bsrc\s*=\s*["']cid:([^"']+)["']/i.exec(tag);
    if (!cid) return;
    const alt = /\balt\s*=\s*["']([^"']*)["']/i.exec(tag);
    const blob = (alt && byName[alt[1]]) || blobs[n];
    n++;
    if (blob) map[cid[1]] = blob;
  });
  return map;
}

/** "{{ First&nbsp;<b>Name</b> }}" and the header "first name" compare equal. */
function normKey_(s) {
  return String(s)
    .replace(/<[^>]*>/g, '')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&lt;/gi, '<').replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"').replace(/&#39;/g, "'")
    .replace(/&amp;/gi, '&')
    .replace(/ /g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function escapeHtml_(s) {
  return String(s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/\r?\n/g, '<br>');
}

function fillTemplate_(text, data, asHtml) {
  return String(text).replace(MARKER_RE, function (whole, key) {
    const k = normKey_(key);
    if (!(k in data)) return whole;
    return asHtml ? escapeHtml_(data[k]) : String(data[k]);
  });
}

/** Refuse to send if the draft has a {{marker}} with no matching column. */
function checkMarkers_(template, headers) {
  const known = {};
  headers.forEach(function (h) { const k = normKey_(h); if (k) known[k] = true; });
  const missing = {};
  [template.subject, template.html].forEach(function (text) {
    String(text).replace(MARKER_RE, function (whole, key) {
      const k = normKey_(key);
      if (k && !known[k]) missing[k] = true;
      return whole;
    });
  });
  const list = Object.keys(missing);
  if (list.length) {
    throw new Error(
      'Your draft uses ' + list.map(function (k) { return '{{' + k + '}}'; }).join(', ') +
      ' but no column in row 1 has that name. Fix the draft or the column header, then try again.'
    );
  }
}

/* ------------------------------------------------------------------ */
/* Sidebar                                                             */
/* ------------------------------------------------------------------ */

const SIDEBAR_HTML = `<!DOCTYPE html>
<html>
<head>
<base target="_top">
<style>
  * { box-sizing: border-box; }
  body { font: 13px/1.45 "Google Sans", Roboto, Arial, sans-serif; color: #202124; margin: 0; padding: 14px 14px 24px; }
  label { display: block; font-weight: 600; margin: 14px 0 4px; }
  .hint { color: #5f6368; font-size: 12px; margin-top: 4px; }
  input[type=text], select { width: 100%; padding: 7px 8px; border: 1px solid #c4c7c5; border-radius: 6px; font: inherit; background: #fff; }
  .row { display: flex; gap: 6px; }
  .row select { flex: 1; min-width: 0; }
  button { font: inherit; font-weight: 600; border-radius: 18px; padding: 8px 14px; cursor: pointer; border: 1px solid #c4c7c5; background: #fff; color: #0b57d0; }
  button.icon { border-radius: 6px; padding: 6px 9px; }
  button.primary { background: #0b57d0; border-color: #0b57d0; color: #fff; }
  button.armed { background: #b3261e; border-color: #b3261e; color: #fff; }
  button:disabled { opacity: .5; cursor: default; }
  .summary { margin-top: 16px; padding: 10px 12px; background: #f0f4f9; border-radius: 8px; }
  .summary b { font-size: 20px; }
  .actions { display: flex; flex-direction: column; gap: 8px; margin-top: 14px; }
  #msg { margin-top: 14px; padding: 10px 12px; border-radius: 8px; white-space: pre-wrap; word-break: break-word; display: none; }
  #msg.info { display: block; background: #f0f4f9; }
  #msg.ok { display: block; background: #e6f4ea; color: #0d652d; }
  #msg.err { display: block; background: #fce8e6; color: #b3261e; }
  code { background: #f1f3f4; padding: 1px 4px; border-radius: 4px; }
</style>
</head>
<body>
  <div class="hint">Sheet: <span id="sheetName">…</span></div>

  <label for="draft">Email template (Gmail draft)</label>
  <div class="row">
    <select id="draft"></select>
    <button class="icon" id="refresh" title="Reload drafts and sheet">&#8635;</button>
  </div>
  <div class="hint">Write <code>{{Column Header}}</code> in the draft's subject or body to insert that column's value.</div>

  <label for="emailColumn">Column with email addresses</label>
  <select id="emailColumn"></select>

  <label for="senderName">Sender name</label>
  <input type="text" id="senderName" placeholder="Leave blank to use your Gmail name">

  <div id="fromWrap" style="display:none">
    <label for="from">Send from</label>
    <select id="from"></select>
  </div>

  <div class="summary">
    <b id="ready">–</b> emails ready to send<br>
    <span class="hint">Gmail will let you send <span id="quota">–</span> more today.</span>
  </div>

  <div class="actions">
    <button id="test">Send a test to me</button>
    <button id="send" class="primary">Send emails</button>
  </div>

  <div id="msg"></div>

<script>
  var S = { sheetId: null, busy: false, armed: false, ready: 0, quota: 0, totals: null };

  function el(id) { return document.getElementById(id); }

  function setMsg(text, kind) {
    var m = el('msg');
    m.textContent = text || '';
    m.className = text ? (kind || 'info') : '';
  }

  function setBusy(b) {
    S.busy = b;
    ['test', 'send', 'refresh', 'draft', 'emailColumn'].forEach(function (id) { el(id).disabled = b; });
    if (!b) paintSend();
  }

  function disarm() { S.armed = false; paintSend(); }

  function paintSend() {
    var n = Math.min(S.ready, S.quota);
    var b = el('send');
    b.className = S.armed ? 'armed' : 'primary';
    b.textContent = S.armed ? 'Confirm: send ' + n + ' emails now' : 'Send ' + n + ' emails';
    b.disabled = S.busy || n < 1 || !el('draft').value;
    el('test').disabled = S.busy || S.ready < 1 || !el('draft').value;
    el('ready').textContent = S.ready;
    el('quota').textContent = S.quota;
  }

  function fillSelect(sel, items, selected) {
    sel.innerHTML = '';
    items.forEach(function (it) {
      var o = document.createElement('option');
      o.value = it.value;
      o.textContent = it.label;
      if (it.value === selected) o.selected = true;
      sel.appendChild(o);
    });
  }

  function fail(e) {
    setBusy(false);
    disarm();
    setMsg((e && e.message) || String(e), 'err');
  }

  function load() {
    setBusy(true);
    setMsg('Loading your drafts and sheet…');
    google.script.run.withSuccessHandler(onSetup).withFailureHandler(fail).getSetup();
  }

  function onSetup(d) {
    S.sheetId = d.sheetId;
    S.ready = d.ready;
    S.quota = d.quota;
    el('sheetName').textContent = d.sheetName;
    var keepDraft = el('draft').value;
    fillSelect(el('draft'), d.drafts.map(function (x) { return { value: x.id, label: x.subject }; }), keepDraft);
    fillSelect(el('emailColumn'), d.columns.map(function (c) { return { value: c, label: c }; }), d.emailColumn);
    if (!el('senderName').value) el('senderName').value = d.senderName;
    if (d.aliases.length) {
      el('fromWrap').style.display = 'block';
      fillSelect(el('from'), [d.me].concat(d.aliases).map(function (a) { return { value: a, label: a }; }), d.me);
    }
    setBusy(false);
    if (!d.drafts.length) {
      setMsg('No drafts found. Write your email as a draft in Gmail, then press the refresh arrow.', 'err');
    } else if (!d.columns.length) {
      setMsg('Row 1 of this sheet needs column headers.', 'err');
    } else {
      setMsg('');
    }
  }

  function config(test) {
    return {
      sheetId: S.sheetId,
      draftId: el('draft').value,
      emailColumn: el('emailColumn').value,
      senderName: el('senderName').value,
      from: el('fromWrap').style.display === 'none' ? '' : el('from').value,
      test: test
    };
  }

  function recount() {
    disarm();
    google.script.run.withSuccessHandler(function (n) { S.ready = n; paintSend(); })
      .withFailureHandler(fail).countReady(S.sheetId, el('emailColumn').value);
  }

  function runTest() {
    disarm();
    setBusy(true);
    setMsg('Sending a test…');
    google.script.run.withSuccessHandler(function (r) {
      setBusy(false);
      if (r.note) { setMsg(r.note, 'info'); return; }
      setMsg('Test sent to ' + r.testTo + ', filled in with the row for ' + r.previewOf + '. Nothing was marked as sent.', 'ok');
    }).withFailureHandler(fail).sendMerge(config(true));
  }

  function runSend() {
    if (!S.armed) { S.armed = true; paintSend(); return; }
    S.armed = false;
    S.totals = { sent: 0, failed: 0, errors: [] };
    setBusy(true);
    setMsg('Sending… keep this spreadsheet open.');
    google.script.run.withSuccessHandler(onBatch).withFailureHandler(fail).sendMerge(config(false));
  }

  function onBatch(r) {
    var t = S.totals;
    t.sent += r.sent;
    t.failed += r.failed;
    t.errors = t.errors.concat(r.errors || []).slice(0, 5);
    if (typeof r.quota === 'number') S.quota = r.quota;

    if (r.timedOut && r.remaining > 0) {
      setMsg('Sent ' + t.sent + ' so far, ' + r.remaining + ' to go…');
      google.script.run.withSuccessHandler(onBatch).withFailureHandler(fail).sendMerge(config(false));
      return;
    }

    var lines = [];
    if (r.note && !t.sent && !t.failed) lines.push(r.note);
    else lines.push('Sent ' + t.sent + ' emails.');
    if (t.failed) lines.push(t.failed + ' failed (marked ERROR in the sheet; fix them and send again):\\n' + t.errors.join('\\n'));
    if (r.quotaHit) lines.push('Stopped at Gmail\\'s daily limit with ' + r.remaining + ' left. Send again tomorrow and it will pick up where it stopped.');
    setBusy(false);
    setMsg(lines.join('\\n\\n'), (t.failed || r.quotaHit) ? 'err' : 'ok');
    recount();
  }

  el('refresh').onclick = load;
  el('test').onclick = runTest;
  el('send').onclick = runSend;
  el('emailColumn').onchange = recount;
  el('draft').onchange = disarm;
  load();
</script>
</body>
</html>`;
