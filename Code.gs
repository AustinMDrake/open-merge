/**
 * OPEN MERGE: a free mail merge for Gmail that lives inside a Google Sheet.
 * https://github.com/AustinMDrake/open-merge  (MIT License)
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
 *      then send now or schedule it.
 *
 * WHAT IT DOES
 *   - Keeps the draft's formatting, links, inline images and attachments.
 *   - Writes EMAIL_SENT in a "Merge status" column, and never emails a row
 *     that already has a status, so it is safe to run again.
 *   - Skips rows hidden by a filter or hidden by hand (filter = segment).
 *   - Optional columns named CC and BCC are used if they exist.
 *   - Schedules a merge for later, and can carry on the next day by itself
 *     when Gmail's daily limit is reached.
 *   - Can create drafts for review instead of sending.
 *   - Sends follow-ups into the same conversation as the earlier email, to
 *     people who have not replied (or not opened), now or on a schedule.
 *   - Labels every sent thread "Open Merge" in Gmail.
 *   - Updates the status column to RESPONDED or BOUNCED by itself, checking
 *     every five minutes for 10 days after a send. Mail Merge > Check
 *     replies & bounces does the same check on demand.
 *   - Colors the status column: green for opened and replied, red for
 *     bounced and errors.
 *   - Optional open tracking (EMAIL_OPENED). Needs a one-time web app
 *     deployment; see the README. Open tracking is approximate by nature.
 */

const STATUS_HEADER = 'Merge status';
const STATUS = {
  SENT: 'EMAIL_SENT', OPENED: 'EMAIL_OPENED', RESPONDED: 'RESPONDED',
  BOUNCED: 'BOUNCED', DRAFT: 'DRAFT_CREATED', ERROR: 'ERROR'
};
const MAX_RUNTIME_MS = 4.5 * 60 * 1000;   // Apps Script kills a run at 6 minutes
const MAX_DRAFTS_LISTED = 30;
const MARKER_RE = /\{\{([^{}]{1,200})\}\}/g;
const LABEL_NAME = 'Open Merge';
const TRIGGER_HANDLER = 'openMergeScheduledRun';
const PROP_JOB = 'openmerge.job';
const PROP_LAST_RUN = 'openmerge.lastRun';
const PROP_TRACK_URL = 'openmerge.trackingUrl';
const DAY_MS = 24 * 60 * 60 * 1000;
const MAX_RESUMES = 30;
const TRACK_HANDLER = 'openMergeAutoTrack';
const TRACK_DAYS = 10;                    // keep checking a row for replies this long after it was sent
const TRACK_EVERY_MIN = 5;                // how often the automatic check runs: 1, 5, 10, 15 or 30
const TRACK_RUNTIME_MS = 60 * 1000;       // budget per automatic check; leaves trigger quota for scheduled merges
const OPEN_GRACE_SEC = 60;                // image requests this soon after sending are a mail system, not a reader
const COLOR_GOOD = '#93c47d';             // EMAIL_OPENED, RESPONDED
const COLOR_BAD = '#e06666';              // BOUNCED, ERROR
const FOLLOW_UP = {                       // who a follow-up goes to, by the row's current status
  noreply: [STATUS.SENT, STATUS.OPENED],
  noopen: [STATUS.SENT],
  all: [STATUS.SENT, STATUS.OPENED, STATUS.RESPONDED]
};

/* ------------------------------------------------------------------ */
/* Menu                                                                */
/* ------------------------------------------------------------------ */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Mail Merge')
    .addItem('Start mail merge', 'showMerge')
    .addItem('Check replies & bounces', 'updateTracking')
    .addSeparator()
    .addItem('Emails left today', 'showQuota')
    .addToUi();
}

/** Menu item. Shows the loading panel in the middle of the screen; the panel opens the sidebar. */
function showMerge() {
  const html = HtmlService.createHtmlOutput(LOADING_HTML).setWidth(360).setHeight(250);
  SpreadsheetApp.getUi().showModalDialog(html, 'Open Merge');
}

/** Called by the loading panel. */
function showSidebar() {
  const html = HtmlService.createHtmlOutput(SIDEBAR_HTML).setTitle('Open Merge');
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

  const user = PropertiesService.getUserProperties();
  const doc = PropertiesService.getDocumentProperties();

  return {
    sheetId: sheet.getSheetId(),
    sheetName: sheet.getName(),
    columns: columns,
    emailColumn: emailColumn,
    drafts: drafts,
    aliases: aliases,
    me: Session.getEffectiveUser().getEmail(),
    senderName: user.getProperty('senderName') || '',
    replyTo: user.getProperty('replyTo') || '',
    trackingUrl: doc.getProperty(PROP_TRACK_URL) || '',
    gmailApi: hasGmailApi_(),
    job: describeJob_(),
    lastRun: doc.getProperty(PROP_LAST_RUN) || '',
    quota: MailApp.getRemainingDailyQuota(),
    ready: emailColumn ? countReady(sheet.getSheetId(), emailColumn) : 0
  };
}

/** followUp and draftId are only passed when the sidebar is in follow-up mode. */
function countReady(sheetId, emailColumn, followUp, draftId) {
  const sheet = getSheetById_(sheetId);
  const table = readTable_(sheet);
  const emailIdx = table.headers.indexOf(emailColumn);
  if (emailIdx < 0) return 0;
  return pendingRows_(sheet, table, emailIdx, findStatusIdx_(table.headers),
    { followUp: followKind_(followUp), draftId: String(draftId || '') }).length;
}

/**
 * cfg = { sheetId, draftId, emailColumn, senderName, from, replyTo,
 *         mode: 'send' | 'draft', track, autoResume, test,
 *         followUp: '' | 'noreply' | 'noopen' | 'all' }
 * test: true sends the first pending row's email to yourself and marks nothing.
 * followUp: send into each row's earlier conversation instead of starting a
 * new one, to rows that were already emailed (see FOLLOW_UP for who).
 */
function sendMerge(cfg) {
  const c = cleanConfig_(cfg);
  if (!c.test && describeJob_()) {
    throw new Error('A scheduled merge is waiting on this spreadsheet. Cancel it before starting another.');
  }
  const res = runLocked_(c);
  if (!c.test && c.autoResume && res.quotaHit && res.remaining > 0) {
    res.resumeAt = queueJob_(c, Date.now() + DAY_MS + 5 * 60 * 1000, { sent: 0, failed: 0, resumes: 1 });
  }
  return res;
}

/** Queue the merge to run by itself at whenMs (milliseconds since 1970). */
function scheduleMerge(cfg, whenMs) {
  const c = cleanConfig_(cfg);
  c.test = false;
  const at = Number(whenMs);
  if (!at || isNaN(at) || at < Date.now() + 60 * 1000) {
    throw new Error('Pick a time at least a couple of minutes from now.');
  }
  if (describeJob_()) throw new Error('A scheduled merge is already waiting. Cancel it first.');

  // Check everything now, so problems surface while you are still here.
  const sheet = getSheetById_(c.sheetId);
  const table = readTable_(sheet);
  if (table.headers.indexOf(c.emailColumn) < 0) throw new Error('Could not find the column "' + c.emailColumn + '".');
  checkMarkers_(loadTemplate_(c.draftId), table.headers);

  queueJob_(c, at, null);
  return describeJob_();
}

function cancelSchedule() {
  deleteJobTriggers_();
  PropertiesService.getDocumentProperties().deleteProperty(PROP_JOB);
  return null;
}

/** Save (or clear, with '') the web app URL used for open tracking. */
function saveTrackingUrl(url) {
  const doc = PropertiesService.getDocumentProperties();
  let u = String(url || '').trim();
  if (!u) { doc.deleteProperty(PROP_TRACK_URL); return ''; }
  u = u.split('?')[0].replace(/\/a\/macros\/[^/]+\//, '/macros/');
  if (!/^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(u)) {
    throw new Error('That is not a web app URL. It should look like https://script.google.com/macros/s/…/exec');
  }
  doc.setProperty(PROP_TRACK_URL, u);
  return u;
}

/* ------------------------------------------------------------------ */
/* The merge                                                           */
/* ------------------------------------------------------------------ */

function cleanConfig_(cfg) {
  cfg = cfg || {};
  const c = {
    sheetId: Number(cfg.sheetId),
    draftId: String(cfg.draftId || ''),
    emailColumn: String(cfg.emailColumn || ''),
    senderName: String(cfg.senderName || '').trim(),
    from: String(cfg.from || ''),
    replyTo: String(cfg.replyTo || '').trim(),
    mode: cfg.mode === 'draft' ? 'draft' : 'send',
    track: !!cfg.track,
    autoResume: !!cfg.autoResume,
    test: !!cfg.test,
    followUp: followKind_(cfg.followUp)
  };
  if (!c.draftId) throw new Error('Pick a Gmail draft to use as the template.');
  if (c.followUp && c.mode === 'draft') {
    throw new Error('A follow-up cannot be created as a draft. Untick one of the two options.');
  }
  if (c.followUp && !hasGmailApi_()) {
    throw new Error('Follow-ups need a one-time setup. In the Apps Script editor, click + next to Services, choose Gmail API, and click Add. Then try again.');
  }
  if (c.replyTo) {
    try { parseRecipients_(c.replyTo); } catch (e) { throw new Error('Reply-to: ' + e.message); }
  }
  if (c.mode === 'draft') { c.track = false; c.autoResume = false; }
  if (c.track && !PropertiesService.getDocumentProperties().getProperty(PROP_TRACK_URL)) {
    throw new Error('Open tracking is not set up yet. Click "Set up" next to it, or untick it.');
  }
  return c;
}

function followKind_(v) {
  return Object.prototype.hasOwnProperty.call(FOLLOW_UP, v) ? v : '';
}

/** Follow-ups need the Gmail advanced service (editor: Services > + > Gmail API). */
function hasGmailApi_() {
  return typeof Gmail !== 'undefined';
}

/**
 * Sends an email into an existing Gmail conversation, addressed to `to`.
 * GmailApp alone cannot do this (live checks, 2026-11-28): a reply to a
 * message you sent is addressed back to you, and forward() sends the
 * original's attachments and images along again. So GmailApp builds an
 * ordinary draft, the two reply headers are added to its raw form, and the
 * Gmail API sends that into the thread.
 * ponytail: these sends do not come out of MailApp's daily quota (measured),
 * but the merge still counts them against it. Stop counting them if the
 * higher Gmail limit is ever wanted.
 */
function sendInThread_(original, threadId, to, subject, plain, options) {
  const messageId = original.getHeader('Message-ID');
  const draft = GmailApp.createDraft(to, subject, plain, options);
  try {
    // Apps Script hands the raw message back as bytes; the REST API as base64 text.
    let bytes = Gmail.Users.Drafts.get('me', draft.getId(), { format: 'raw' }).message.raw;
    if (typeof bytes === 'string') bytes = Utilities.base64DecodeWebSafe(bytes);
    const head = messageId
      ? Utilities.newBlob('In-Reply-To: ' + messageId + '\r\nReferences: ' + messageId + '\r\n').getBytes()
      : [];
    Gmail.Users.Messages.send({ raw: Utilities.base64EncodeWebSafe(head.concat(bytes)), threadId: threadId }, 'me');
  } finally {
    try { draft.deleteDraft(); } catch (ignore) { /* a stray draft is harmless */ }
  }
}

function runLocked_(c) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(2000)) {
    throw new Error('A merge is already running on this spreadsheet. Wait for it to finish.');
  }
  try {
    return runMerge_(c);
  } finally {
    lock.releaseLock();
  }
}

function runMerge_(cfg) {
  const started = Date.now();
  const test = cfg.test;
  const drafting = cfg.mode === 'draft';
  const sheet = getSheetById_(cfg.sheetId);
  const table = readTable_(sheet);

  const emailIdx = table.headers.indexOf(cfg.emailColumn);
  if (emailIdx < 0) throw new Error('Could not find the column "' + cfg.emailColumn + '". Close Open Merge and start it again.');

  const template = loadTemplate_(cfg.draftId);
  checkMarkers_(template, table.headers);

  let statusIdx = findStatusIdx_(table.headers);
  if (!test && statusIdx < 0 && !cfg.followUp) statusIdx = addStatusColumn_(sheet, table.headers.length);
  if (!test && statusIdx >= 0) colorStatusColumn_(sheet, statusIdx);

  const todo = pendingRows_(sheet, table, emailIdx, statusIdx, cfg);
  const res = {
    sent: 0, failed: 0, skipped: 0, remaining: 0, errors: [], timedOut: false, quotaHit: false,
    test: test, mode: cfg.mode, followUp: !!cfg.followUp
  };
  if (!todo.length) {
    res.note = cfg.followUp
      ? 'Nobody to follow up with: no visible row matches, or they all got this follow-up already.'
      : 'Nothing to send: every visible row with an email address already has a status.';
    res.quota = MailApp.getRemainingDailyQuota();
    return res;
  }

  const keys = table.headers.map(normKey_);
  const ccIdx = keys.indexOf('cc');
  const bccIdx = keys.indexOf('bcc');
  const me = Session.getEffectiveUser().getEmail();
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();

  if (!test) {
    const user = PropertiesService.getUserProperties();
    user.setProperty('senderName', cfg.senderName);
    user.setProperty('replyTo', cfg.replyTo);
  }
  let from = '';
  if (cfg.from && cfg.from !== me) {
    if (GmailApp.getAliases().indexOf(cfg.from) < 0) {
      throw new Error(cfg.from + ' is not set up as a "Send mail as" address in your Gmail settings.');
    }
    from = cfg.from;
  }

  const trackUrl = (cfg.track && !test)
    ? PropertiesService.getDocumentProperties().getProperty(PROP_TRACK_URL) : '';

  let label = null;
  if (!test && !drafting) {
    try { label = GmailApp.getUserLabelByName(LABEL_NAME) || GmailApp.createLabel(LABEL_NAME); }
    catch (e) { label = null; }
  }

  let quota = MailApp.getRemainingDailyQuota();
  const mine = (cfg.followUp && !test) ? myAddresses_() : [];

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
    const stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
    let draft = null;
    try {
      const to = parseRecipients_(item.to);
      const cc = ccIdx >= 0 ? parseRecipients_(item.row[ccIdx], true) : [];
      const bcc = bccIdx >= 0 ? parseRecipients_(item.row[bccIdx], true) : [];

      // A follow-up goes into the row's earlier conversation. Read that
      // conversation first: someone who replied or bounced since the last
      // check gets their status updated instead of a follow-up.
      let original = null;
      if (cfg.followUp && !test) {
        const thread = GmailApp.getThreadById(item.threadId);
        if (!thread) throw new Error('The earlier email is no longer in your Gmail');
        const msgs = thread.getMessages();
        const state = classifyThread_(msgs.map(function (m) { return m.getFrom(); }), mine);
        if (state === STATUS.BOUNCED || (state === STATUS.RESPONDED && cfg.followUp !== 'all')) {
          cell.setValue(state);
          res.skipped++;
          SpreadsheetApp.flush();
          continue;
        }
        original = msgs[0];
      }

      const needed = test ? 1 : (drafting ? 0 : to.length + cc.length + bcc.length);
      if (needed > quota) {
        res.quotaHit = true;
        res.remaining = todo.length - i;
        break;
      }

      const subject = fillTemplate_(template.subject, data, false);
      const plain = fillTemplate_(template.plain, data, false);
      let html = fillTemplate_(template.html, data, true);
      const token = trackUrl ? newToken_() : '';
      if (token) html += trackingPixel_(trackUrl, cfg.sheetId, token);

      const options = {
        htmlBody: html,
        attachments: template.attachments,
        inlineImages: template.inlineImages
      };
      if (cfg.senderName) options.name = cfg.senderName;
      if (cfg.replyTo) options.replyTo = cfg.replyTo;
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

      if (original) {
        // The draft's own subject is not used; the conversation keeps its subject.
        const reSubject = 'Re: ' + String(original.getSubject() || '').replace(/^\s*(re:\s*)+/i, '');
        sendInThread_(original, item.threadId, to.join(','), reSubject, plain, options);
        quota -= needed;

        // The status stays as it is. The fu: line is what stops this draft
        // from ever going to this row a second time.
        let note = item.note + '\nFollow-up ' + stamp + ' fu:' + cfg.draftId;
        if (token) note += '\nid:' + token;
        cell.setNote(note);
        res.sent++;
        SpreadsheetApp.flush();
        continue;
      }

      draft = GmailApp.createDraft(to.join(','), subject, plain, options);

      if (drafting) {
        draft = null;
        cell.setValue(STATUS.DRAFT).setNote('Draft created ' + stamp);
        res.sent++;
      } else {
        // Sending through a draft (instead of sendEmail) hands back the sent
        // message, which is how replies and bounces get matched to a row later.
        const sent = draft.send();
        draft = null;
        quota -= needed;

        // The email is out. Nothing below may turn this row into an ERROR,
        // or the next run would send it a second time.
        let threadId = '';
        try {
          const thread = sent.getThread();
          threadId = thread.getId();
          if (label) thread.addLabel(label);
        } catch (ignore) { /* keep going: the send itself succeeded */ }

        let note = 'Sent ' + stamp;
        if (threadId) note += '\nthread:' + threadId;
        if (token) note += '\nid:' + token;
        cell.setValue(STATUS.SENT).setNote(note);
        res.sent++;
      }
    } catch (e) {
      if (draft) { try { draft.deleteDraft(); } catch (ignore) { /* nothing to clean up */ } }
      const msg = String((e && e.message) || e);
      if (test) throw new Error('Test failed (row ' + item.rowNum + '): ' + msg);
      if (/too many times|quota|limit exceeded/i.test(msg)) {
        res.quotaHit = true;
        res.remaining = todo.length - i;
        break;
      }
      if (cfg.followUp) {
        // Never ERROR here: that status means "send the original again".
        try { cell.setNote(item.note + '\nFollow-up failed ' + stamp + ': ' + msg); } catch (ignore) { /* reported below */ }
      } else {
        cell.setValue(STATUS.ERROR + ': ' + msg);
      }
      res.failed++;
      if (res.errors.length < 5) res.errors.push('Row ' + item.rowNum + ': ' + msg);
    }
    if (!test) SpreadsheetApp.flush();   // save progress row by row
  }

  if (res.sent && !test && !drafting) ensureAutoTrack_();
  res.quota = MailApp.getRemainingDailyQuota();
  return res;
}

/* ------------------------------------------------------------------ */
/* Scheduling                                                          */
/* ------------------------------------------------------------------ */

function describeJob_() {
  const raw = PropertiesService.getDocumentProperties().getProperty(PROP_JOB);
  if (!raw) return null;
  try {
    const job = JSON.parse(raw);
    return { at: job.at, mode: job.cfg.mode, sent: job.sent || 0, continuing: (job.resumes || 0) > 0 };
  } catch (e) {
    return null;
  }
}

/** This user's triggers for one handler. Each handler only ever deletes its own. */
function triggersFor_(handler) {
  return ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === handler; });
}

function deleteJobTriggers_() {
  triggersFor_(TRIGGER_HANDLER).forEach(function (t) { ScriptApp.deleteTrigger(t); });
}

function queueJob_(cfg, atMs, carry) {
  deleteJobTriggers_();
  carry = carry || {};
  const job = {
    cfg: cfg, at: atMs,
    sent: carry.sent || 0, failed: carry.failed || 0,
    resumes: carry.resumes || 0, retries: carry.retries || 0
  };
  PropertiesService.getDocumentProperties().setProperty(PROP_JOB, JSON.stringify(job));
  ScriptApp.newTrigger(TRIGGER_HANDLER).timeBased().at(new Date(atMs)).create();
  return atMs;
}

/** Runs from a time trigger. Nobody is watching, so it reports by email. */
function openMergeScheduledRun() {
  const doc = PropertiesService.getDocumentProperties();
  deleteJobTriggers_();
  const raw = doc.getProperty(PROP_JOB);
  if (!raw) return;

  let job;
  try { job = JSON.parse(raw); } catch (e) { doc.deleteProperty(PROP_JOB); return; }

  let res;
  try {
    res = runLocked_(job.cfg);
  } catch (e) {
    const msg = String((e && e.message) || e);
    if (/already running/i.test(msg) && (job.retries || 0) < 6) {
      job.retries = (job.retries || 0) + 1;
      queueJob_(job.cfg, Date.now() + 5 * 60 * 1000, job);
      return;
    }
    doc.deleteProperty(PROP_JOB);
    finishJob_('The scheduled merge did not run: ' + msg);
    return;
  }

  job.sent = (job.sent || 0) + res.sent;
  job.failed = (job.failed || 0) + res.failed;
  const progressed = res.sent + res.failed + res.skipped > 0;

  if (res.timedOut && res.remaining > 0 && progressed) {
    queueJob_(job.cfg, Date.now() + 60 * 1000, job);
    return;
  }
  if (res.quotaHit && res.remaining > 0 && job.cfg.autoResume && (job.resumes || 0) < MAX_RESUMES) {
    job.resumes = (job.resumes || 0) + 1;
    queueJob_(job.cfg, Date.now() + DAY_MS + 5 * 60 * 1000, job);
    recordLastRun_('Sent ' + job.sent + ' so far. Reached the daily limit with ' + res.remaining +
      ' to go; continuing in about 24 hours.');
    return;
  }

  doc.deleteProperty(PROP_JOB);
  let text = job.cfg.mode === 'draft'
    ? 'Created ' + job.sent + ' drafts.'
    : 'Sent ' + job.sent + (job.cfg.followUp ? ' follow-ups.' : ' emails.');
  if (job.failed) text += ' ' + job.failed + (job.cfg.followUp
    ? ' follow-ups failed; the reason is in the note on each of those status cells.'
    : ' rows failed and are marked ERROR in the sheet.');
  if (res.remaining > 0) text += ' Stopped with ' + res.remaining + ' rows left' +
    (res.quotaHit ? ' at the daily sending limit.' : '.');
  if (res.note && !job.sent && !job.failed) text = res.note;
  finishJob_(text);
}

function recordLastRun_(text) {
  const stamp = Utilities.formatDate(new Date(), SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'MMM d, HH:mm');
  PropertiesService.getDocumentProperties().setProperty(PROP_LAST_RUN, stamp + ': ' + text);
}

function finishJob_(text) {
  recordLastRun_(text);
  try {
    if (MailApp.getRemainingDailyQuota() > 0) {
      const ss = SpreadsheetApp.getActive();
      GmailApp.sendEmail(
        Session.getEffectiveUser().getEmail(),
        'Open Merge: scheduled merge report for "' + ss.getName() + '"',
        text + '\n\n' + ss.getUrl()
      );
    }
  } catch (ignore) { /* the report is a courtesy; the merge result is in the sheet */ }
}

/* ------------------------------------------------------------------ */
/* Open tracking                                                       */
/* ------------------------------------------------------------------ */

function newToken_() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 16).toLowerCase();
}

/** t is the send time in seconds, so doGet can tell a delivery-time fetch from a later open. */
function trackingPixel_(url, sheetId, token) {
  return '<img src="' + url + '?e=' + token + '&amp;s=' + sheetId + '&amp;t=' + Math.floor(Date.now() / 1000) +
    '" width="1" height="1" alt="" style="width:1px;height:1px;border:0;opacity:0">';
}

/**
 * Web app entry point. A recipient's mail program requests the tracking
 * image, which lands here. Always answers with an empty page.
 */
function doGet(e) {
  try { recordOpen_((e && e.parameter) || {}); } catch (ignore) { /* never show an error */ }
  return ContentService.createTextOutput('');
}

function recordOpen_(params) {
  const token = String(params.e || '');
  if (!/^[a-f0-9]{16}$/.test(token)) return false;
  // Some mail systems fetch every image the moment a message is delivered
  // (seen live 2026-11-28: rows turned EMAIL_OPENED with the inbox closed).
  // The script cannot see who is asking, only when. Emails sent before this
  // check existed carry no t and count as before.
  const sentAt = Number(params.t);
  if (sentAt > 0 && Date.now() / 1000 - sentAt < OPEN_GRACE_SEC) return false;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return false;
  const sheetId = Number(params.s);
  const sheet = ss.getSheets().filter(function (s) { return s.getSheetId() === sheetId; })[0];
  if (!sheet || sheet.getLastRow() < 2) return false;

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0]
    .map(function (h) { return String(h).trim(); });
  const statusIdx = findStatusIdx_(headers);
  if (statusIdx < 0) return false;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return false;
  try {
    const range = sheet.getRange(2, statusIdx + 1, sheet.getLastRow() - 1, 1);
    const notes = range.getNotes();
    const values = range.getValues();
    for (let r = 0; r < notes.length; r++) {
      if (String(notes[r][0] || '').indexOf('id:' + token) < 0) continue;
      if (String(values[r][0]).trim() === STATUS.SENT) {
        const stamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm');
        sheet.getRange(r + 2, statusIdx + 1)
          .setValue(STATUS.OPENED)
          .setNote(notes[r][0] + '\nOpened ' + stamp);
      }
      return true;
    }
  } finally {
    lock.releaseLock();
  }
  return false;
}

/* ------------------------------------------------------------------ */
/* Replies and bounces                                                 */
/* ------------------------------------------------------------------ */

/** Menu item: check every sent row on this sheet right now. */
function updateTracking() {
  const ui = SpreadsheetApp.getUi();
  const res = checkReplies_(SpreadsheetApp.getActiveSheet(), Date.now() + MAX_RUNTIME_MS, 0);
  if (!res) {
    ui.alert('No "' + STATUS_HEADER + '" column on this sheet yet. Send a merge first.');
    return;
  }
  ui.alert(
    'Checked ' + res.checked + ' sent emails.\n' +
    res.responded + ' new replies, ' + res.bounced + ' new bounces.' +
    (res.stoppedEarly ? '\n\nRan out of time. Run it again to check the rest.' : '')
  );
}

/**
 * Time trigger, every TRACK_EVERY_MIN minutes: the same check, by itself, on
 * every sheet with a status column, for rows sent in the last TRACK_DAYS
 * days. Removes its own trigger once no row is left to watch; the next real
 * send creates it again.
 */
function openMergeAutoTrack() {
  try {
    const deadline = Date.now() + TRACK_RUNTIME_MS;
    const recent = recentIncoming_();
    let keep = false;
    SpreadsheetApp.getActive().getSheets().forEach(function (sheet) {
      try {
        const res = checkReplies_(sheet, deadline, TRACK_DAYS * DAY_MS, recent);
        if (res && (res.pending || res.stoppedEarly)) keep = true;
      } catch (e) { keep = true; }   // one bad sheet must not stop the others
    });
    if (!keep) triggersFor_(TRACK_HANDLER).forEach(function (t) { ScriptApp.deleteTrigger(t); });
  } catch (ignore) { /* nobody is watching; the next run tries again */ }
}

/**
 * Called after a real send. Never throws: the emails are already out.
 * Replaces any trigger left by an older copy of this script, which may have
 * been on a slower schedule (a trigger's schedule cannot be read back).
 */
function ensureAutoTrack_() {
  try {
    triggersFor_(TRACK_HANDLER).forEach(function (t) { ScriptApp.deleteTrigger(t); });
    ScriptApp.newTrigger(TRACK_HANDLER).timeBased().everyMinutes(TRACK_EVERY_MIN).create();
  } catch (ignore) { /* the menu item still works by hand */ }
}

/**
 * Ids of the Gmail threads that got a message from someone else lately.
 * Running every few minutes is only affordable because of this: one search,
 * instead of opening the thread behind every sent row. Only these threads
 * can hold a new reply or bounce.
 */
function recentIncoming_() {
  const ids = {};
  const query = '-from:me newer_than:' + (TRACK_DAYS + 1) + 'd';
  // ponytail: newest 2,000 conversations at most. A busier mailbox than that
  // still gets its newest mail checked every run; raise the cap if it matters.
  for (let start = 0; start < 2000; start += 500) {
    const page = GmailApp.search(query, start, 500);
    page.forEach(function (t) { ids[t.getId()] = true; });
    if (page.length < 500) break;
  }
  return ids;
}

/**
 * Reads the Gmail thread behind each EMAIL_SENT / EMAIL_OPENED row and upgrades
 * the row to RESPONDED or BOUNCED. No UI, so a trigger can call it.
 * maxAgeMs: only look at rows sent within this long (0 = every row).
 * recent: optional { threadId: true } from recentIncoming_; rows whose thread
 * is not in it are left for a later run without being opened.
 * Returns null when the sheet has no status column, otherwise
 * { checked, responded, bounced, pending, stoppedEarly }.
 */
function checkReplies_(sheet, deadline, maxAgeMs, recent) {
  if (sheet.getLastRow() < 2 || sheet.getLastColumn() < 1) return null;
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0]
    .map(function (h) { return String(h).trim(); });
  const statusIdx = findStatusIdx_(headers);
  if (statusIdx < 0) return null;
  colorStatusColumn_(sheet, statusIdx);

  const mine = myAddresses_();
  const n = sheet.getLastRow() - 1;
  const range = sheet.getRange(2, statusIdx + 1, n, 1);
  const values = range.getValues();
  const notes = range.getNotes();
  const lock = LockService.getScriptLock();
  const out = { checked: 0, responded: 0, bounced: 0, pending: 0, stoppedEarly: false };

  // ponytail: a random starting row instead of a saved cursor. A sheet too big
  // to finish in one run still gets every row checked over a few runs.
  const start = Math.floor(Math.random() * n);
  for (let k = 0; k < n; k++) {
    const r = (start + k) % n;
    const current = String(values[r][0]).trim();
    if (current !== STATUS.SENT && current !== STATUS.OPENED) continue;
    const note = String(notes[r][0] || '');
    const m = /thread:(\S+)/.exec(note);
    if (!m) continue;
    if (maxAgeMs && !sentWithin_(note, maxAgeMs)) continue;
    if (recent && !recent[m[1]]) { out.pending++; continue; }
    if (Date.now() > deadline) { out.stoppedEarly = true; break; }

    let state = null;
    try {
      // Null or a throw means the thread is not in this mailbox (another
      // person sent that row, or it was deleted).
      const thread = GmailApp.getThreadById(m[1]);
      if (thread) {
        out.checked++;
        state = classifyThread_(thread.getMessages().map(function (msg) { return msg.getFrom(); }), mine);
      }
    } catch (e) { state = null; }
    if (!state) { out.pending++; continue; }

    // Same lock as recordOpen_, so a tracking-pixel hit landing at this moment
    // cannot write EMAIL_OPENED over the top of this.
    if (!lock.tryLock(10000)) { out.pending++; continue; }
    try {
      sheet.getRange(r + 2, statusIdx + 1).setValue(state);
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
    if (state === STATUS.BOUNCED) out.bounced++; else out.responded++;
  }
  return out;
}

/**
 * note: a status cell's note, with a "Sent 2026-11-28 15:30" line and maybe
 * "Follow-up 2026-12-02 09:00 ..." lines. The newest one counts, so a
 * follow-up restarts the watch for replies.
 */
function sentWithin_(note, maxAgeMs) {
  let latest = 0;
  note.replace(/(?:Sent|Follow-up) (\d{4})-(\d\d)-(\d\d)/g, function (whole, y, m, d) {
    latest = Math.max(latest, new Date(+y, m - 1, +d).getTime());
    return whole;
  });
  return latest > 0 && Date.now() - latest <= maxAgeMs;
}

/** My address and my "Send mail as" addresses, lowercase. */
function myAddresses_() {
  let mine = [Session.getEffectiveUser().getEmail()];
  try { mine = mine.concat(GmailApp.getAliases()); } catch (e) { /* no aliases */ }
  return mine.map(function (a) { return a.toLowerCase(); });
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
  throw new Error('That sheet tab no longer exists. Close Open Merge and start it again.');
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

/**
 * Fills the status cells the way YAMM does: green for EMAIL_OPENED and
 * RESPONDED, red for BOUNCED and ERROR, nothing for EMAIL_SENT.
 * ponytail: conditional formatting, not setBackground on every write. The
 * color follows the text whoever writes it, and costs nothing per row.
 * Leaves the column alone if it already has a rule of its own.
 */
function colorStatusColumn_(sheet, statusIdx) {
  try {
    const col = statusIdx + 1;
    const rules = sheet.getConditionalFormatRules();
    const has = rules.some(function (rule) {
      return rule.getRanges().some(function (g) { return g.getColumn() === col && g.getNumColumns() === 1; });
    });
    if (has) return;
    const range = sheet.getRange(2, col, sheet.getMaxRows() - 1, 1);
    [[STATUS.OPENED, COLOR_GOOD], [STATUS.RESPONDED, COLOR_GOOD], [STATUS.BOUNCED, COLOR_BAD], [STATUS.ERROR, COLOR_BAD]]
      .forEach(function (p) {
        rules.push(SpreadsheetApp.newConditionalFormatRule()
          .whenTextStartsWith(p[0]).setBackground(p[1]).setRanges([range]).build());
      });
    sheet.setConditionalFormatRules(rules);
  } catch (ignore) { /* colors are cosmetic; never block a send over them */ }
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

/**
 * Rows for a follow-up: already emailed (the status note has a thread id),
 * in one of the statuses this kind of follow-up goes to, not hidden, and not
 * yet sent this particular draft.
 */
function followUpRows_(sheet, table, emailIdx, statusIdx, cfg) {
  if (statusIdx < 0 || !table.rows.length) return [];
  const want = FOLLOW_UP[cfg.followUp];
  const notes = sheet.getRange(2, statusIdx + 1, table.rows.length, 1).getNotes();
  const done = ' fu:' + cfg.draftId;
  const out = [];
  table.rows.forEach(function (row, i) {
    const rowNum = i + 2;
    const to = String(row[emailIdx] || '').trim();
    const note = String(notes[i][0] || '');
    const m = /thread:(\S+)/.exec(note);
    if (!to || !m) return;
    if (want.indexOf(String(row[statusIdx] || '').trim()) < 0) return;
    if (note.split('\n').some(function (line) { return line.slice(-done.length) === done; })) return;
    if (sheet.isRowHiddenByFilter(rowNum) || sheet.isRowHiddenByUser(rowNum)) return;
    out.push({ rowNum: rowNum, row: row, to: to, threadId: m[1], note: note });
  });
  return out;
}

function pendingRows_(sheet, table, emailIdx, statusIdx, cfg) {
  return cfg.followUp
    ? followUpRows_(sheet, table, emailIdx, statusIdx, cfg)
    : eligibleRows_(sheet, table, emailIdx, statusIdx);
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
/* Loading panel                                                       */
/* ------------------------------------------------------------------ */

const LOADING_HTML = `<!DOCTYPE html>
<html>
<head>
<base target="_top">
<style>
  body { font: 13px/1.45 "Google Sans", Roboto, Arial, sans-serif; color: #202124; margin: 0; }
  .hint { color: #5f6368; font-size: 12px; margin-top: 4px; text-align: center; padding: 0 16px; }

  /* Startup animation, 5.7 seconds at 60 frames a second (342 frames): the envelope
     flies in back-first, turns and comes into focus, opens the way a real envelope
     does, and the person stands up and waves. Percentages are frame / 342. */
  #splash { position: fixed; top: 0; right: 0; bottom: 0; left: 0; background: #fff; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 14px; }
  .om { position: relative; width: 112px; height: 112px; animation: omIn .2s ease-out both; }
  .om-disc, .om-person, .om-fly { position: absolute; top: 8px; left: 8px; width: 96px; height: 96px; }
  .om::after { content: ""; position: absolute; top: 0; right: 0; bottom: 0; left: 0; border-radius: 50%; border: 3px solid #d9e6f8; border-top-color: #1668d8; animation: omSpin .9s linear infinite; }
  .om-fly { perspective: 300px; animation: omFocus 5.7s both; }
  .om-env { position: absolute; top: 0; left: 0; width: 100%; height: 100%; transform-origin: 50% 65%; transform-style: preserve-3d; animation: omFly 5.7s both; }
  /* will-change makes the browser draw the envelope at full size once, then shrink it.
     Without it the envelope is drawn small at the start and stretched: blocky until it lands. */
  .om-env svg { position: absolute; top: 0; left: 0; width: 100%; height: 100%; -webkit-backface-visibility: hidden; backface-visibility: hidden; will-change: transform; }
  .om-back { transform: rotateY(180deg); }
  .om-person { animation: omShow 5.7s both; }
  .om-inside { animation: omFade 5.7s both; }
  .om-flap { transform-box: fill-box; transform-origin: 50% 0; animation: omFlap 5.7s both; }
  .om-flap-out { animation: omFaceOut 5.7s both; }
  .om-flap-in { animation: omFaceIn 5.7s both; }
  .om-body { animation: omRise 5.7s both; }
  .om-armL { animation: omArmL 5.7s both; }
  .om-armR { animation: omArmR 5.7s both; }
  @keyframes omIn { from { opacity: 0; transform: scale(.92); } }
  @keyframes omSpin { to { transform: rotate(360deg); } }
  /* Frames 6 to 78: the envelope flies in. Visible by frame 21, sharp by frame 72. */
  @keyframes omFocus {
    0%, 1.754% { filter: blur(6px); opacity: 0; animation-timing-function: cubic-bezier(.2, .7, .2, 1); }
    6.14% { opacity: 1; }
    21.053%, 100% { filter: none; opacity: 1; }
  }
  @keyframes omFly {
    0%, 1.754% { transform: translateZ(-900px) rotateY(-180deg); animation-timing-function: cubic-bezier(.2, .7, .2, 1); }
    22.807%, 100% { transform: translateZ(0) rotateY(0deg); }
  }
  @keyframes omShow { 0%, 22.8% { opacity: 0; } 22.807%, 100% { opacity: 1; } }
  /* Closed until frame 90, the flap swings up on its top edge to frame 138, then
     it and the inside of the envelope fade out by frame 168. */
  @keyframes omFlap {
    0%, 26.316% { transform: scaleY(1); opacity: 1; animation-timing-function: ease-in-out; }
    40.351% { transform: scaleY(-1); opacity: 1; }
    49.123%, 100% { transform: scaleY(-1); opacity: 0; }
  }
  @keyframes omFade { 0%, 40.351% { opacity: 1; } 49.123%, 100% { opacity: 0; } }
  /* The flap is edge-on at frame 114, halfway through its swing: show its inner face from there. */
  @keyframes omFaceOut { 0%, 33.33% { opacity: 1; } 33.34%, 100% { opacity: 0; } }
  @keyframes omFaceIn { 0%, 33.33% { opacity: 0; } 33.34%, 100% { opacity: 1; } }
  /* Frames 168 to 222: the person stands up, only after the fade has finished. */
  @keyframes omRise {
    0%, 49.123% { transform: translateY(60px); animation-timing-function: cubic-bezier(.34, 1.4, .64, 1); }
    64.912%, 100% { transform: translateY(0); }
  }
  /* At rest for 12 frames (222 to 234), arms up by 270, held to 306, down by 342. */
  @keyframes omArmL {
    0%, 68.421% { transform: rotate(0deg); animation-timing-function: cubic-bezier(.34, 1.56, .64, 1); }
    78.947%, 89.474% { transform: rotate(150deg); animation-timing-function: ease-in-out; }
    100% { transform: rotate(0deg); }
  }
  @keyframes omArmR {
    0%, 68.421% { transform: rotate(0deg); animation-timing-function: cubic-bezier(.34, 1.56, .64, 1); }
    78.947%, 89.474% { transform: rotate(-150deg); animation-timing-function: ease-in-out; }
    100% { transform: rotate(0deg); }
  }
  @media (prefers-reduced-motion: reduce) {
    .om, .om-fly, .om-env, .om-person, .om-inside, .om-flap, .om-flap-out, .om-flap-in, .om-body, .om-armL, .om-armR { animation-duration: .01s; }
    .om::after { animation-duration: 3s; }
  }
  /* end startup animation */
</style>
</head>
<body>
  <div id="splash" role="status" aria-label="Loading Open Merge">
    <div class="om" aria-hidden="true">
      <svg class="om-disc" viewBox="0 0 120 120"><circle cx="60" cy="60" r="60" fill="#1668d8"></circle></svg>
      <svg class="om-person" viewBox="0 0 120 120">
        <defs><clipPath id="omClip"><rect x="0" y="0" width="120" height="90"></rect></clipPath></defs>
        <g clip-path="url(#omClip)">
          <g class="om-body">
            <g transform="translate(45 62)"><path class="om-armL" d="M0 0V23" fill="none" stroke="#a7c6f0" stroke-width="8" stroke-linecap="round"></path></g>
            <g transform="translate(75 62)"><path class="om-armR" d="M0 0V23" fill="none" stroke="#a7c6f0" stroke-width="8" stroke-linecap="round"></path></g>
            <circle cx="60" cy="35" r="12" fill="#a7c6f0"></circle>
            <path d="M38 100V66Q38 54 50 54H70Q82 54 82 66V100Z" fill="#a7c6f0"></path>
          </g>
        </g>
      </svg>
      <div class="om-fly"><div class="om-env">
        <svg class="om-front" viewBox="0 0 120 120">
          <path class="om-inside" d="M30 64H90V92H30Z" fill="#d9e6f8" stroke="#d9e6f8" stroke-width="8" stroke-linejoin="round"></path>
          <path d="M30 64L60 84L90 64V92H30Z" fill="#fff" stroke="#fff" stroke-width="8" stroke-linejoin="round"></path>
          <g class="om-flap">
            <path class="om-flap-out" d="M28 60H92L62.4 85.8Q60 87.8 57.6 85.8Z" fill="#fff"></path>
            <path class="om-flap-out" d="M28 60L57.6 85.8Q60 87.8 62.4 85.8L92 60" fill="none" stroke="#1668d8" stroke-width="2.5" stroke-linejoin="round" stroke-linecap="round"></path>
            <path class="om-flap-in" d="M28 60H92L62.4 85.8Q60 87.8 57.6 85.8Z" fill="#d9e6f8"></path>
          </g>
        </svg>
        <svg class="om-back" viewBox="0 0 120 120">
          <path d="M30 64H90V92H30Z" fill="#fff" stroke="#fff" stroke-width="8" stroke-linejoin="round"></path>
          <rect x="77" y="65" width="10" height="11" rx="1.5" fill="#1668d8"></rect>
          <rect x="36" y="76" width="30" height="3.5" rx="1.75" fill="#a7c6f0"></rect>
          <rect x="36" y="84" width="20" height="3.5" rx="1.75" fill="#a7c6f0"></rect>
        </svg>
      </div></div>
    </div>
    <div class="hint" id="splashText">Getting your drafts and sheet…</div>
  </div>
  <!-- end splash -->

<script>
  // Open the sidebar straight away, so it loads behind this panel. Close the panel
  // once the 5.7 second animation has played (or quickly, if motion is turned off).
  var started = Date.now();
  var still = window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  var hold = still ? 800 : 5800;
  function closeSoon() {
    setTimeout(function () { google.script.host.close(); }, Math.max(0, hold - (Date.now() - started)));
  }
  google.script.run.withSuccessHandler(closeSoon).withFailureHandler(function (e) {
    document.getElementById('splashText').textContent = (e && e.message) || String(e);
  }).showSidebar();
</script>
</body>
</html>`;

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
  label.field { display: block; font-weight: 600; margin: 14px 0 4px; }
  label.check { display: flex; gap: 8px; align-items: flex-start; margin: 8px 0; }
  label.check input { margin-top: 3px; }
  .hint { color: #5f6368; font-size: 12px; margin-top: 4px; }
  input[type=text], input[type=datetime-local], select { width: 100%; padding: 7px 8px; border: 1px solid #c4c7c5; border-radius: 6px; font: inherit; background: #fff; }
  .row { display: flex; gap: 6px; }
  .row select, .row input { flex: 1; min-width: 0; }
  button { font: inherit; font-weight: 600; border-radius: 18px; padding: 8px 14px; cursor: pointer; border: 1px solid #c4c7c5; background: #fff; color: #1668d8; }
  button.icon { border-radius: 6px; padding: 6px 9px; }
  button.primary { background: #1668d8; border-color: #1668d8; color: #fff; }
  button.armed { background: #b3261e; border-color: #b3261e; color: #fff; }
  button.link { border: 0; padding: 0; background: none; font-weight: 400; text-decoration: underline; }
  button:disabled { opacity: .5; cursor: default; }
  .box { margin-top: 14px; padding: 10px 12px; background: #f0f4f9; border-radius: 8px; }
  .box b.big { font-size: 20px; }
  .warn { background: #fef7e0; }
  .actions { display: flex; flex-direction: column; gap: 8px; margin-top: 14px; }
  h3 { font-size: 13px; margin: 18px 0 2px; }
  #msg { margin-top: 14px; padding: 10px 12px; border-radius: 8px; white-space: pre-wrap; word-break: break-word; display: none; }
  #msg.info { display: block; background: #f0f4f9; }
  #msg.ok { display: block; background: #e6f4ea; color: #0d652d; }
  #msg.err { display: block; background: #fce8e6; color: #b3261e; }
  code { background: #f1f3f4; padding: 1px 4px; border-radius: 4px; }
  .hidden { display: none; }
</style>
</head>
<body>
  <div class="hint">Sheet: <span id="sheetName">…</span></div>

  <div id="job" class="box warn hidden">
    <span id="jobText"></span>
    <div style="margin-top:8px"><button id="cancelJob">Cancel it</button></div>
  </div>

  <label class="field" for="draft">Email template (Gmail draft)</label>
  <div class="row">
    <select id="draft"></select>
    <button class="icon" id="refresh" title="Reload drafts and sheet">&#8635;</button>
  </div>
  <div class="hint">Write <code>{{Column Header}}</code> in the draft's subject or body to insert that column's value.</div>

  <label class="field" for="emailColumn">Column with email addresses</label>
  <select id="emailColumn"></select>

  <label class="field" for="senderName">Sender name</label>
  <input type="text" id="senderName" placeholder="Leave blank to use your Gmail name">

  <label class="field" for="replyTo">Reply-to address</label>
  <input type="text" id="replyTo" placeholder="Leave blank to get replies yourself">

  <div id="fromWrap" class="hidden">
    <label class="field" for="from">Send from</label>
    <select id="from"></select>
  </div>

  <h3>Options</h3>
  <label class="check"><input type="checkbox" id="optDraft"><span>Create drafts for me to review, instead of sending</span></label>
  <label class="check"><input type="checkbox" id="optResume"><span>If I reach Gmail's daily limit, send the rest tomorrow automatically</span></label>
  <label class="check"><input type="checkbox" id="optFollow"><span>Send as a follow-up, in the same conversation as my earlier email</span></label>
  <div id="followBox" class="box hidden">
    <div id="followSetup" class="hint hidden" style="color:#b3261e;margin:0 0 8px">One-time setup needed. In the Apps Script editor, click <b>+</b> next to <b>Services</b>, choose <b>Gmail API</b>, and click <b>Add</b>. Then press the refresh arrow above.</div>
    <label class="field" for="followWho" style="margin-top:0">Who gets the follow-up</label>
    <select id="followWho">
      <option value="noreply">People who have not replied</option>
      <option value="noopen">People who have not opened it (needs open tracking)</option>
      <option value="all">Everyone I emailed, except bounces</option>
    </select>
    <div class="hint">The draft above is the message. Its subject is not used: a follow-up keeps the earlier subject so it stays in the same conversation. Replies and bounces are checked again just before each one goes out. To send it by itself in a few days, use Schedule below.</div>
  </div>
  <label class="check"><input type="checkbox" id="optTrack" disabled><span>Track opens <button class="link" id="trackToggle" type="button">Set up</button></span></label>
  <div id="trackBox" class="box hidden">
    One-time setup. In the Apps Script editor: <b>Deploy &gt; New deployment &gt; Web app</b>. Set <b>Execute as</b> to <i>Me</i> and <b>Who has access</b> to <i>Anyone</i>. Deploy, copy the web app URL, and paste it here.
    <div class="row" style="margin-top:8px">
      <input type="text" id="trackUrl" placeholder="https://script.google.com/macros/s/…/exec">
      <button class="icon" id="trackSave">Save</button>
    </div>
    <div class="hint">Opens are approximate: some mail programs block the tracking image and others load it automatically. Looking at your own sent copy counts as an open.</div>
  </div>

  <div class="box">
    <b class="big" id="ready">–</b> <span id="readyWord">emails ready to send</span><br>
    <span class="hint">Gmail will let you send <span id="quota">–</span> more today.</span>
  </div>

  <div class="actions">
    <button id="test">Send a test to me</button>
    <button id="send" class="primary">Send emails</button>
  </div>

  <h3>Or schedule it</h3>
  <div class="row">
    <input type="datetime-local" id="when">
    <button class="icon" id="schedule">Schedule</button>
  </div>
  <div class="hint">Runs by itself, even with this spreadsheet closed, within about 15 minutes of the time you pick. You get an email report when it finishes.</div>

  <div class="hint" id="lastRun"></div>
  <div id="msg"></div>

<script>
  var S = { sheetId: null, busy: false, armed: false, ready: 0, quota: 0, totals: null, job: null, trackingUrl: '', gmailApi: true };

  function el(id) { return document.getElementById(id); }
  function show(id, on) { el(id).className = el(id).className.replace(/ ?hidden/g, '') + (on ? '' : ' hidden'); }
  function when(ms) { return new Date(ms).toLocaleString([], { weekday: 'short', month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' }); }
  function drafting() { return el('optDraft').checked; }
  function follow() { return el('optFollow').checked ? el('followWho').value : ''; }

  function setMsg(text, kind) {
    var m = el('msg');
    m.textContent = text || '';
    m.className = text ? (kind || 'info') : '';
  }

  function setBusy(b) {
    S.busy = b;
    ['refresh', 'draft', 'emailColumn', 'cancelJob', 'trackSave'].forEach(function (id) { el(id).disabled = b; });
    paint();
  }

  function disarm() { S.armed = false; paint(); }

  function paint() {
    var d = drafting();
    var n = d ? S.ready : Math.min(S.ready, S.quota);
    var f = follow();
    var noun = d ? 'drafts' : (f ? 'follow-ups' : 'emails');
    var blocked = S.busy || !el('draft').value || !!S.job;

    var b = el('send');
    b.className = S.armed ? 'armed' : 'primary';
    b.textContent = S.armed
      ? 'Confirm: ' + (d ? 'create ' : 'send ') + n + ' ' + noun + ' now'
      : (d ? 'Create ' : 'Send ') + n + ' ' + noun;
    b.disabled = blocked || n < 1;
    el('schedule').disabled = blocked || S.ready < 1;
    el('test').disabled = S.busy || S.ready < 1 || !el('draft').value;

    el('optTrack').disabled = d || !S.trackingUrl;
    el('optResume').disabled = d;
    el('optFollow').disabled = d;
    el('optDraft').disabled = !!f;
    show('followBox', !!f);
    show('followSetup', !S.gmailApi);
    if (d) { el('optTrack').checked = false; el('optResume').checked = false; }
    if (!S.trackingUrl) el('optTrack').checked = false;
    el('trackToggle').textContent = S.trackingUrl ? 'Change setup' : 'Set up';

    el('ready').textContent = S.ready;
    el('readyWord').textContent = d ? 'drafts ready to create' : (f ? 'follow-ups ready to send' : 'emails ready to send');
    el('quota').textContent = S.quota;

    show('job', !!S.job);
    if (S.job) {
      el('jobText').textContent = (S.job.continuing ? 'The rest of your merge will continue ' : 'A merge is scheduled for ') +
        when(S.job.at) + '.';
    }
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
    S.armed = false;
    setBusy(false);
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
    S.job = d.job;
    S.trackingUrl = d.trackingUrl;
    S.gmailApi = d.gmailApi;
    el('sheetName').textContent = d.sheetName;
    el('lastRun').textContent = d.lastRun ? 'Last scheduled run. ' + d.lastRun : '';
    var keepDraft = el('draft').value;
    fillSelect(el('draft'), d.drafts.map(function (x) { return { value: x.id, label: x.subject }; }), keepDraft);
    fillSelect(el('emailColumn'), d.columns.map(function (c) { return { value: c, label: c }; }), d.emailColumn);
    if (!el('senderName').value) el('senderName').value = d.senderName;
    if (!el('replyTo').value) el('replyTo').value = d.replyTo;
    if (!el('trackUrl').value) el('trackUrl').value = d.trackingUrl;
    if (d.aliases.length) {
      show('fromWrap', true);
      fillSelect(el('from'), [d.me].concat(d.aliases).map(function (a) { return { value: a, label: a }; }), d.me);
    }
    setBusy(false);
    if (follow()) recount();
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
      replyTo: el('replyTo').value,
      from: /hidden/.test(el('fromWrap').className) ? '' : el('from').value,
      mode: drafting() ? 'draft' : 'send',
      track: el('optTrack').checked,
      autoResume: el('optResume').checked,
      followUp: follow(),
      test: test
    };
  }

  function recount() {
    S.armed = false;
    paint();
    google.script.run.withSuccessHandler(function (n) { S.ready = n; paint(); })
      .withFailureHandler(fail).countReady(S.sheetId, el('emailColumn').value, follow(), el('draft').value);
  }

  function runTest() {
    S.armed = false;
    setBusy(true);
    setMsg('Sending a test…');
    google.script.run.withSuccessHandler(function (r) {
      setBusy(false);
      if (r.note) { setMsg(r.note, 'info'); return; }
      setMsg('Test sent to ' + r.testTo + ', filled in with the row for ' + r.previewOf + '. Nothing was marked as sent.', 'ok');
    }).withFailureHandler(fail).sendMerge(config(true));
  }

  function runSend() {
    if (!S.armed) { S.armed = true; paint(); return; }
    S.armed = false;
    S.totals = { sent: 0, failed: 0, skipped: 0, errors: [] };
    setBusy(true);
    setMsg('Working… keep this spreadsheet open.');
    google.script.run.withSuccessHandler(onBatch).withFailureHandler(fail).sendMerge(config(false));
  }

  function onBatch(r) {
    var t = S.totals;
    t.sent += r.sent;
    t.failed += r.failed;
    t.skipped += r.skipped || 0;
    t.errors = t.errors.concat(r.errors || []).slice(0, 5);
    if (typeof r.quota === 'number') S.quota = r.quota;

    if (r.timedOut && r.remaining > 0) {
      setMsg('Done ' + t.sent + ' so far, ' + r.remaining + ' to go…');
      google.script.run.withSuccessHandler(onBatch).withFailureHandler(fail).sendMerge(config(false));
      return;
    }

    var lines = [];
    if (r.note && !t.sent && !t.failed) lines.push(r.note);
    else if (r.mode === 'draft') lines.push('Created ' + t.sent + ' drafts. Review and send them from the Drafts folder in Gmail.');
    else if (r.followUp) lines.push('Sent ' + t.sent + ' follow-ups.' + (t.skipped ? ' Skipped ' + t.skipped + ' who had replied or bounced since the last check.' : ''));
    else lines.push('Sent ' + t.sent + ' emails.');
    if (t.failed && r.followUp) lines.push(t.failed + ' follow-ups failed (run it again to retry them):\\n' + t.errors.join('\\n'));
    else if (t.failed) lines.push(t.failed + ' failed (marked ERROR in the sheet; fix them and run again):\\n' + t.errors.join('\\n'));
    if (r.resumeAt) {
      S.job = { at: r.resumeAt, continuing: true };
      lines.push('Reached Gmail\\'s daily limit with ' + r.remaining + ' left. The rest will go out by itself around ' + when(r.resumeAt) + '.');
    } else if (r.quotaHit) {
      lines.push('Stopped at Gmail\\'s daily limit with ' + r.remaining + ' left. Send again tomorrow and it will pick up where it stopped.');
    }
    setBusy(false);
    setMsg(lines.join('\\n\\n'), (t.failed || (r.quotaHit && !r.resumeAt)) ? 'err' : 'ok');
    recount();
  }

  function runSchedule() {
    S.armed = false;
    var v = el('when').value;
    if (!v) { setMsg('Pick a date and time first.', 'err'); return; }
    var ms = new Date(v).getTime();
    setBusy(true);
    setMsg('Scheduling…');
    google.script.run.withSuccessHandler(function (job) {
      S.job = job;
      setBusy(false);
      setMsg('Scheduled for ' + when(job.at) + '. It uses the draft as it is at that moment, so later edits to the draft are included.', 'ok');
    }).withFailureHandler(fail).scheduleMerge(config(false), ms);
  }

  function cancelJob() {
    setBusy(true);
    google.script.run.withSuccessHandler(function () {
      S.job = null;
      setBusy(false);
      setMsg('Cancelled. Nothing else will be sent automatically.', 'ok');
    }).withFailureHandler(fail).cancelSchedule();
  }

  function saveTracking() {
    setBusy(true);
    google.script.run.withSuccessHandler(function (url) {
      S.trackingUrl = url;
      el('trackUrl').value = url;
      setBusy(false);
      setMsg(url ? 'Open tracking is set up. Tick "Track opens" to use it.' : 'Open tracking turned off.', 'ok');
    }).withFailureHandler(fail).saveTrackingUrl(el('trackUrl').value);
  }

  el('refresh').onclick = load;
  el('test').onclick = runTest;
  el('send').onclick = runSend;
  el('schedule').onclick = runSchedule;
  el('cancelJob').onclick = cancelJob;
  el('trackSave').onclick = saveTracking;
  el('trackToggle').onclick = function () { show('trackBox', /hidden/.test(el('trackBox').className)); };
  el('emailColumn').onchange = recount;
  el('draft').onchange = function () { if (follow()) recount(); else disarm(); };
  el('optDraft').onchange = disarm;
  el('optFollow').onchange = recount;
  el('followWho').onchange = recount;
  el('optTrack').onchange = disarm;
  el('optResume').onchange = disarm;
  load();
</script>
</body>
</html>`;
