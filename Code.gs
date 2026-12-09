/**
 * SP MAROOCHYDORE EMAIL MARKETING
 * Campaign: Two Week Unlimited Trial
 *   "Our Two Week Unlimited Trial gives you as many classes as you like
 *    for 14 days from your first class, for just $45."
 *
 * A Google Apps Script app bound to a Google Sheet. Every email goes from the
 * studio's own Google account, one email per person (never BCC).
 *
 *  - Drafts live in the "Emails" tab and are edited in the dashboard.
 *  - Each email can be sent now (two taps) or scheduled.
 *  - Member lists (Mindbody .xls, .xlsx, .csv), images and attachments
 *    are uploaded from the dashboard.
 *
 * Files: Code.gs (this file), Emails.gs (starter drafts), Dashboard.html,
 *        appsscript.json. Setup steps are in README.md.
 */

const APP = {
  TZ: 'Australia/Brisbane',     // Queensland, no daylight saving (UTC+10)
  TZ_OFFSET: '+10:00',
  BATCH_SIZE: 40,               // scheduled: up to 40 emails per run
  PAUSE_MS: 1500,
  TRIGGER_MINUTES: 10,
  MANUAL_BATCH: 50,             // Send now: 50 per call, dashboard keeps calling
  MAX_LATE_HOURS: 8,            // scheduled email skipped if it can't start within 8h
  MAX_ATTEMPTS: 3,
  MAX_UPLOAD_MB: 8,
  FOLDER_NAME: 'SP Maroochydore Email Files'
};

const DEFAULT_SETTINGS = {
  fromName: 'Studio Pilates Maroochydore',
  replyTo: 'maroochydore@studiopilates.com',
  testEmail: 'maroochydore@studiopilates.com',
  signOff: 'Tash and the SP Maroochydore team',
  defaultLink: 'https://www.studiopilates.com/studios/maroochydore',
  eyebrow: 'Studio Pilates Maroochydore',
  headerTitle: 'Two Week',
  headerAccent: 'Unlimited',
  tagline: '14 days. As many classes as you like. Just $45.',
  studioLine: 'Studio Pilates Maroochydore, GD Level 571, 154-164 Horton Parade, Maroochydore QLD 4558. Ph 0482 695 008',
  footerNote: "You're receiving this because you've been in touch with Studio Pilates Maroochydore.",

  // Reply automation (edit in the dashboard's Settings tab)
  replyOn: 'on',          // 'on' or 'off'
  replyMode: 'auto',      // 'auto' = send the next step straight away, 'draft' = save as a Gmail draft to check first
  followUpDays: '2',      // days after the next step before the follow-up goes, if they haven't booked
  reply1: [
    'Hi {client_name},',
    '',
    "That's great to hear, we'd love to have you!",
    '',
    "Here's how to get started with your Two Week Unlimited Trial:",
    '',
    '1. [Grab your trial here]({link}) ($45 for 14 days of unlimited classes)',
    '2. Book your first class. Your 14 days start from that class',
    "3. Arrive about 10 minutes early and we'll get you all set up",
    '',
    "If it's easier, just reply with a day and time that suits you and we'll book you in.",
    '',
    'Tash',
    'Studio Pilates Maroochydore'
  ].join('\n'),
  reply2: [
    'Hi {client_name},',
    '',
    "Just checking in to see if you've had a chance to book your first class.",
    '',
    "If you'd like a hand, reply with a day and time that suits and we'll lock it in for you. Or [grab your trial here]({link}) whenever you're ready.",
    '',
    'Tash',
    'Studio Pilates Maroochydore'
  ].join('\n'),
  interestWords: "yes, yep, yeah, yes please, keen, interested, sign me up, count me in, i'm in, im in, love to, i'd love, id love, book me, how do i book, how do i sign up, how do i start, how do i join, sounds good, sounds great, let's do it, lets do it, i'll try, want to try, want to start, want to book, i'll come, ill come",
  noWords: 'not interested, no thanks, no thank you, not for me, unsubscribe, remove me, stop emailing, take me off, not right now, maybe later'
};
const LONG_SETTINGS = ['reply1', 'reply2', 'interestWords', 'noWords'];

const SHEETS = { EMAILS: 'Emails', RECIPIENTS: 'Recipients', FILES: 'Files', LOG: 'Send Log', LEADS: 'Replies', THREADS: 'Threads' };
const EMAIL_HEADERS = ['ID', 'Name', 'Status', 'Send At', 'Audience', 'Subject', 'Preview Text', 'Body',
  'Button Label', 'Button Link', 'Image', 'Attachments', 'Updated'];
const RECIPIENT_HEADERS = ['First Name', 'Email', 'Group', 'Trial Started', 'Unsubscribed', 'Notes'];
const FILE_HEADERS = ['File ID', 'Name', 'Type', 'Size (KB)', 'Uploaded', 'Kind'];
const LOG_HEADERS = ['Timestamp', 'Email #', 'Recipient', 'Status', 'Detail'];
const LEAD_HEADERS = ['Email', 'First Name', 'Category', 'Stage', 'Their Reply', 'Replied At', 'Thread ID', 'Last Msg ID',
  'Draft ID', 'Step 1 At', 'Step 2 At', 'Email #', 'Notes'];
const THREAD_HEADERS = ['Thread ID', 'Email #', 'Recipient', 'Sent At'];

// Migra palette
const THEME = {
  espresso: '#341102', rust: '#703105', olive: '#664728', cream: '#FFF8E8', tan: '#CFAC75',
  bg: '#F4E9D3', line: '#E8D7B6', soft: '#E9D6B0',
  serif: "'Playfair Display',Georgia,'Times New Roman',serif",
  sans: "Asap,'Helvetica Neue',Helvetica,Arial,sans-serif",
  cond: "'Asap Condensed','Arial Narrow',Arial,sans-serif"
};

/* ------------------------------------------------------------------ */
/* Sheet menu                                                          */
/* ------------------------------------------------------------------ */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Email Marketing')
    .addItem('1. Set up sheets', 'setupSheets')
    .addItem('2. Open dashboard', 'openDashboard')
    .addSeparator()
    .addItem('Show status', 'showStatus')
    .addItem('Stop automation', 'stopAutomation')
    .addToUi();
}

function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SS_ID', ss.getId());
  ensureSheet_(ss, SHEETS.EMAILS, EMAIL_HEADERS);
  ensureSheet_(ss, SHEETS.RECIPIENTS, RECIPIENT_HEADERS);
  ensureSheet_(ss, SHEETS.FILES, FILE_HEADERS);
  ensureSheet_(ss, SHEETS.LOG, LOG_HEADERS);
  ensureSheet_(ss, SHEETS.LEADS, LEAD_HEADERS);
  ensureSheet_(ss, SHEETS.THREADS, THREAD_HEADERS);
  const seeded = seedEmails_(ss);
  styleSheets_(ss);
  ss.toast((seeded ? seeded + ' trial email drafts added. ' : '') +
    'Next: Deploy > New deployment > Web app (access: Only myself), then open the dashboard.', 'Sheets ready', 12);
}

function openDashboard() {
  const url = ScriptApp.getService().getUrl();
  const ui = SpreadsheetApp.getUi();
  if (!url) { ui.alert('Deploy the dashboard first: Deploy > New deployment > Web app, access "Only myself".'); return; }
  ui.showModelessDialog(HtmlService.createHtmlOutput(
    '<p style="font-family:Arial,sans-serif"><a href="' + url + '" target="_blank">Open the Email Marketing dashboard</a></p>')
    .setWidth(320).setHeight(80), 'Dashboard');
}

function showStatus() {
  const d = getDashboardData();
  const lines = d.emails.map(function (e) {
    return 'Email ' + e.id + ' ' + e.name + ': ' + e.state + ', ' + e.sent + '/' + e.total + ' sent' + (e.when ? ' (' + e.when + ')' : '');
  });
  SpreadsheetApp.getUi().alert('Automation: ' + (d.running ? 'ON' : 'OFF') + '\n\n' + lines.join('\n') +
    '\n\nActive members: ' + d.active + '\nUnsubscribed: ' + d.unsubscribed);
}

function stopAutomation() {
  removeTriggers_();
  SpreadsheetApp.getActiveSpreadsheet().toast('Automation stopped. Scheduled emails will not send.', 'Stopped', 8);
}

/* ------------------------------------------------------------------ */
/* Dashboard web app (Deploy > Web app, execute as me, Only myself)    */
/* ------------------------------------------------------------------ */

function doGet() {
  // The dashboard page is only for the studio account itself
  const me = Session.getEffectiveUser().getEmail().toLowerCase();
  if (String(Session.getActiveUser().getEmail() || '').toLowerCase() !== me) {
    return HtmlService.createHtmlOutput('<p style="font-family:Arial,sans-serif">This page is private.</p>');
  }
  return HtmlService.createHtmlOutputFromFile('Dashboard')
    .setTitle('SP Maroochydore Email Marketing')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getDashboardData() {
  const account = Session.getEffectiveUser().getEmail();
  if (!PropertiesService.getScriptProperties().getProperty('SS_ID')) {
    return { needsSetup: true, account: account };
  }
  const now = new Date();
  const settings = getSettings_();
  const recipients = getRecipients_();
  const emails = getEmails_();
  const history = getHistory_();
  const files = getFiles_();

  const sentCount = {};
  history.done.forEach(function (k) {
    const em = k.split('|')[1];
    sentCount[em] = (sentCount[em] || 0) + 1;
  });

  const outEmails = emails.map(function (e) {
    const audience = audienceFor_(e, recipients);
    const sent = audience.filter(function (r) { return history.done.has(key_(e.id, r.email)); }).length;
    const d = e.sendAt ? new Date(e.sendAt) : null;
    return {
      id: e.id, name: e.name, status: e.status, audience: e.audience, audienceLabel: audienceLabel_(e.audience),
      subject: e.subject, preview: e.preview, body: e.body, buttonLabel: e.buttonLabel, buttonLink: e.buttonLink,
      image: e.image, attachments: e.attachments,
      when: d ? fmt_(d) : '', sendAtLocal: d ? fmt_(d, "yyyy-MM-dd'T'HH:mm") : '',
      sent: sent, total: audience.length, state: stateOf_(e, sent, audience.length, history, now)
    };
  });

  const upcoming = outEmails.filter(function (e) { return e.state === 'Scheduled'; })
    .sort(function (a, b) { return a.sendAtLocal < b.sendAtLocal ? -1 : 1; });

  const groups = {};
  recipients.forEach(function (r) { r.groups.forEach(function (g) { groups[g] = r.groupNames[g]; }); });

  const usedBy = {};
  emails.forEach(function (e) {
    [e.image].concat(e.attachments).filter(String).forEach(function (id) {
      (usedBy[id] = usedBy[id] || []).push(e.id);
    });
  });

  const log = [];
  const sh = ss_().getSheetByName(SHEETS.LOG);
  if (sh && sh.getLastRow() > 1) {
    const n = Math.min(250, sh.getLastRow() - 1);
    sh.getRange(sh.getLastRow() - n + 1, 1, n, 5).getValues().reverse().forEach(function (r) {
      log.push({ when: r[0] instanceof Date ? fmt_(r[0]) : String(r[0]), id: String(r[1]), to: String(r[2]), status: String(r[3]), detail: String(r[4]) });
    });
  }

  let quota = '';
  try { quota = MailApp.getRemainingDailyQuota(); } catch (err) { quota = '?'; }

  return {
    running: ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'processDue'; }),
    account: account,
    quota: quota,
    updated: fmt_(now, 'h:mm a') + ' QLD',
    problems: preflight_(emails, recipients, settings),
    active: recipients.filter(function (r) { return !r.unsubscribed; }).length,
    unsubscribed: recipients.filter(function (r) { return r.unsubscribed; }).length,
    next: upcoming.length ? upcoming[0].name + ', ' + upcoming[0].when : '',
    settings: settings,
    emails: outEmails,
    groups: Object.keys(groups).sort().map(function (k) { return groups[k]; }),
    members: recipients.map(function (r) {
      return { name: r.firstName, email: r.email, group: r.groupText, trialStarted: r.trialStarted, unsubscribed: r.unsubscribed, inConversation: r.inConversation, sent: sentCount[r.email] || 0 };
    }),
    files: files.map(function (f) { f.usedBy = usedBy[f.id] || []; return f; }),
    log: log,
    leads: leadsForDashboard_(account)
  };
}

function apiPreview(id) {
  const email = findEmail_(id);
  if (!email) throw new Error('Email not found.');
  return previewOf_(email);
}

// Live preview of unsaved edits
function apiPreviewDraft(draft) {
  return previewOf_(cleanDraft_(draft, true));
}

function previewOf_(email) {
  const settings = getSettings_();
  const m = render_(email, { firstName: 'Tash', email: settings.testEmail }, settings, { preview: true });
  return { subject: m.subject, html: m.html, attachmentNames: m.attachmentNames };
}

function apiSaveEmail(draft) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let id;
  try { id = saveEmail_(cleanDraft_(draft, false)); } finally { lock.releaseLock(); }
  const data = getDashboardData();
  data.savedId = id;
  return data;
}

function apiDuplicateEmail(id) {
  const email = findEmail_(id);
  if (!email) throw new Error('Email not found.');
  const copy = Object.assign({}, email, { id: 0, name: email.name + ' (copy)', status: 'Draft', sendAt: '' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let newId;
  try { newId = saveEmail_(copy); } finally { lock.releaseLock(); }
  const data = getDashboardData();
  data.savedId = newId;
  return data;
}

function apiDeleteEmail(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ss_().getSheetByName(SHEETS.EMAILS);
    const values = sh.getDataRange().getValues();
    const col = colMap_(values[0], EMAIL_HEADERS);
    for (let i = values.length - 1; i >= 1; i--) {
      if (Number(values[i][col['id']]) === Number(id)) sh.deleteRow(i + 1);
    }
  } finally { lock.releaseLock(); }
  log_(id, '-', 'DELETED', 'Email deleted in dashboard');
  return getDashboardData();
}

// Sends the email as it currently looks in the editor (saved or not) to the test address.
function apiSendTestDraft(draft) {
  const settings = getSettings_();
  const email = cleanDraft_(draft, true);
  if (!email.subject) throw new Error('Add a subject first.');
  sendOne_(email, { firstName: 'Tash', email: settings.testEmail }, true, settings);
  log_(email.id || '-', settings.testEmail, 'TEST', 'Test send: ' + email.name);
  return { to: settings.testEmail };
}

// Manual send: sends one saved email right now to everyone in its audience
// who hasn't had it. Up to 50 per call; the dashboard keeps calling.
function apiSendNow(id) {
  const email = findEmail_(id);
  if (!email) throw new Error('Save the email first.');
  if (!email.subject || !email.body) throw new Error('This email needs a subject and a message.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('Another send is running. Try again in a minute.');
  try {
    checkUnsubscribeEmails_();
    const settings = getSettings_();
    const recipients = getRecipients_();
    if (!recipients.length) throw new Error('Add members first (Members tab).');
    const history = getHistory_();
    const audience = audienceFor_(email, recipients);
    const pending = audience.filter(function (r) {
      const k = key_(email.id, r.email);
      return !history.done.has(k) && (history.fails[k] || 0) < APP.MAX_ATTEMPTS;
    });
    const limit = Math.min(APP.MANUAL_BATCH, pending.length, remainingQuota_());
    const start = Date.now();
    let sent = 0, failed = 0;
    for (let i = 0; i < limit && Date.now() - start < 240000; i++) {
      const r = pending[i];
      try {
        const tid = sendOne_(email, r, false, settings);
        log_(email.id, r.email, 'SENT', 'Sent manually');
        trackThread_(tid, email.id, r.email);
        sent++;
      } catch (err) {
        const msg = String(err && err.message || err);
        log_(email.id, r.email, 'FAILED', msg);
        failed++;
        if (/quota|limit|too many/i.test(msg)) break;
      }
      Utilities.sleep(800);
    }
    return { sent: sent, failed: failed, done: audience.length - pending.length + sent, total: audience.length,
      remaining: pending.length - sent - failed, quotaOut: remainingQuota_() <= 0 };
  } finally {
    lock.releaseLock();
  }
}

function apiStart() {
  const problems = preflight_();
  if (problems.length) throw new Error('Fix these first: ' + problems.join(' '));
  removeTriggers_();
  ScriptApp.newTrigger('processDue').timeBased().everyMinutes(APP.TRIGGER_MINUTES).create();
  processDue();
  return getDashboardData();
}

function apiStop() {
  removeTriggers_();
  return getDashboardData();
}

function apiSaveSettings(s) {
  s = s || {};
  const out = getSettings_();
  Object.keys(DEFAULT_SETTINGS).forEach(function (k) {
    if (s[k] !== undefined) out[k] = String(s[k]).trim().slice(0, LONG_SETTINGS.indexOf(k) >= 0 ? 5000 : 400);
  });
  out.replyOn = out.replyOn === 'off' ? 'off' : 'on';
  out.replyMode = out.replyMode === 'draft' ? 'draft' : 'auto';
  const days = Math.round(Number(out.followUpDays));
  if (!(days >= 1 && days <= 14)) throw new Error('Follow-up days must be a number from 1 to 14.');
  out.followUpDays = String(days);
  ['replyTo', 'testEmail'].forEach(function (k) {
    if (!isEmail_(out[k])) throw new Error('"' + k + '" needs to be a valid email address.');
  });
  if (!/^https?:\/\//i.test(out.defaultLink)) throw new Error('The default button link must start with https://');
  if (!out.fromName) out.fromName = DEFAULT_SETTINGS.fromName;
  PropertiesService.getScriptProperties().setProperty('SETTINGS', JSON.stringify(out));
  return getDashboardData();
}

/* ------------------------------------------------------------------ */
/* Members                                                             */
/* ------------------------------------------------------------------ */

// rows: [[firstName, email], ...] parsed in the dashboard from the uploaded file
// opts: { updateNames: bool, group: 'Leads Dec' }
function apiImportMembers(rows, opts) {
  opts = opts || {};
  if (!Array.isArray(rows) || !rows.length) throw new Error('No members found in that file.');
  const group = String(opts.group || '').replace(/[,;]/g, ' ').trim().slice(0, 40);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ss_().getSheetByName(SHEETS.RECIPIENTS);
    const values = sh.getDataRange().getValues();
    const col = colMap_(values[0], RECIPIENT_HEADERS);
    const width = values[0].length;
    const rowOf = {};
    for (let i = 1; i < values.length; i++) {
      const e = String(values[i][col['email']]).trim().toLowerCase();
      if (e && rowOf[e] === undefined) rowOf[e] = i;
    }
    const note = 'Uploaded ' + fmt_(new Date(), 'd MMM yyyy');
    const seen = {};
    const add = [];
    let updated = 0, existing = 0, invalid = 0, tagged = 0;
    rows.forEach(function (r) {
      const email = String(r[1] || '').trim().toLowerCase();
      const name = cleanName_(r[0]);
      if (!isEmail_(email)) { invalid++; return; }
      if (seen[email]) return;
      seen[email] = true;
      if (rowOf[email] !== undefined) {
        const i = rowOf[email];
        let changed = false;
        if (opts.updateNames && name && String(values[i][col['first name']]).trim() !== name) {
          sh.getRange(i + 1, col['first name'] + 1).setValue(textCell_(name));
          updated++; changed = true;
        }
        if (group) {
          const cur = String(values[i][col['group']] || '');
          const list = splitGroups_(cur);
          if (list.map(lower_).indexOf(group.toLowerCase()) < 0) {
            sh.getRange(i + 1, col['group'] + 1).setValue(textCell_(list.concat([group]).join(', ')));
            tagged++; changed = true;
          }
        }
        if (!changed) existing++;
        return;
      }
      const row = new Array(width).fill('');
      row[col['first name']] = textCell_(name);
      row[col['email']] = email;
      row[col['group']] = textCell_(group);
      if (col['notes'] !== undefined) row[col['notes']] = note;
      add.push(row);
    });
    if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, width).setValues(add);
    log_('-', '*', 'UPLOAD', add.length + ' added, ' + updated + ' names updated, ' + tagged + ' tagged "' + group + '", ' +
      existing + ' already listed, ' + invalid + ' invalid');
    const data = getDashboardData();
    data.importResult = { added: add.length, updated: updated, tagged: tagged, existing: existing, invalid: invalid };
    return data;
  } finally {
    lock.releaseLock();
  }
}

// field: 'trialStarted' or 'unsubscribed'
function apiSetMember(email, field, on) {
  const sh = ss_().getSheetByName(SHEETS.RECIPIENTS);
  const values = sh.getDataRange().getValues();
  const col = colMap_(values[0], RECIPIENT_HEADERS);
  const c = field === 'trialStarted' ? col['trial started'] : field === 'unsubscribed' ? col['unsubscribed'] : undefined;
  if (c === undefined) throw new Error('Unknown field');
  const target = String(email).trim().toLowerCase();
  const stamp = fmt_(new Date(), 'd MMM yyyy');
  let found = false;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][col['email']]).trim().toLowerCase() === target) {
      sh.getRange(i + 1, c + 1).setValue(on ? 'Yes (' + stamp + ')' : '');
      found = true;
    }
  }
  if (!found) throw new Error('Member not found');
  if (field === 'unsubscribed') log_('-', target, on ? 'UNSUBSCRIBED' : 'RESUBSCRIBED', 'Changed in dashboard');
  return getDashboardData();
}

/* ------------------------------------------------------------------ */
/* Files (images and attachments, stored in a Drive folder)            */
/* ------------------------------------------------------------------ */

const IMAGE_TYPES = /^image\/(png|jpe?g|gif)$/i;
const ATTACH_TYPES = /^(application\/pdf|image\/(png|jpe?g|gif)|text\/(plain|csv|calendar)|application\/vnd\.openxmlformats-officedocument\.(wordprocessingml\.document|spreadsheetml\.sheet|presentationml\.presentation)|application\/msword)$/i;

function apiUploadFile(name, mime, b64) {
  name = String(name || 'file').replace(/[\\/:*?"<>|]+/g, ' ').trim().slice(0, 120) || 'file';
  mime = String(mime || '').toLowerCase();
  if (!ATTACH_TYPES.test(mime)) throw new Error('Upload a PNG, JPG or GIF image, or a PDF, Word, Excel, PowerPoint, CSV or calendar file.');
  const bytes = Utilities.base64Decode(String(b64 || ''));
  if (!bytes.length) throw new Error('That file is empty.');
  if (bytes.length > APP.MAX_UPLOAD_MB * 1024 * 1024) throw new Error('Keep files under ' + APP.MAX_UPLOAD_MB + ' MB.');
  const file = folder_().createFile(Utilities.newBlob(bytes, mime, name));
  const kind = IMAGE_TYPES.test(mime) ? 'Image' : 'Attachment';
  ss_().getSheetByName(SHEETS.FILES).appendRow([file.getId(), textCell_(name), mime, Math.round(bytes.length / 1024), new Date(), kind]);
  log_('-', '*', 'FILE', 'Uploaded ' + name);
  const data = getDashboardData();
  data.uploaded = { id: file.getId(), name: name, kind: kind };
  return data;
}

function apiDeleteFile(id) {
  const using = getEmails_().filter(function (e) { return e.image === id || e.attachments.indexOf(id) >= 0; });
  if (using.length) throw new Error('This file is used by ' + using.map(function (e) { return '"' + e.name + '"'; }).join(', ') + '. Remove it there first.');
  const sh = ss_().getSheetByName(SHEETS.FILES);
  const values = sh.getDataRange().getValues();
  for (let i = values.length - 1; i >= 1; i--) {
    if (String(values[i][0]) === String(id)) sh.deleteRow(i + 1);
  }
  try { DriveApp.getFileById(id).setTrashed(true); } catch (err) { /* already gone */ }
  return getDashboardData();
}

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) {
    try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (err) { /* recreate */ }
  }
  const folder = DriveApp.createFolder(APP.FOLDER_NAME);
  props.setProperty('FOLDER_ID', folder.getId());
  return folder;
}

const BLOBS_ = {};
function blob_(id) {
  if (!id) return null;
  if (BLOBS_[id] === undefined) {
    try { BLOBS_[id] = DriveApp.getFileById(id).getBlob(); } catch (err) { BLOBS_[id] = null; }
  }
  return BLOBS_[id];
}

/* ------------------------------------------------------------------ */
/* Scheduled sending (trigger every 10 minutes)                        */
/* ------------------------------------------------------------------ */

function processDue() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    checkUnsubscribeEmails_();
    const settings = getSettings_();
    if (settings.replyOn === 'on') {
      try { handleReplies_(settings); sendFollowUps_(settings); } catch (err) { console.warn('Reply automation: ' + err); }
    }
    const problems = preflight_();
    if (problems.length) { console.warn('Blocked: ' + problems.join(' | ')); return; }
    const now = new Date();
    const recipients = getRecipients_();
    const emails = getEmails_();
    const history = getHistory_();
    let budget = Math.min(APP.BATCH_SIZE, remainingQuota_());

    for (let i = 0; i < emails.length && budget > 0; i++) {
      const email = emails[i];
      if (email.status !== 'Scheduled' || !email.sendAt) continue;
      const sendAt = new Date(email.sendAt);
      if (now < sendAt) continue;

      const pending = audienceFor_(email, recipients).filter(function (r) {
        const k = key_(email.id, r.email);
        return !history.done.has(k) && (history.fails[k] || 0) < APP.MAX_ATTEMPTS;
      });
      if (!pending.length) continue;

      if ((now - sendAt) / 36e5 > APP.MAX_LATE_HOURS) {
        const sk = skipKey_(email.id, email.sendAt);
        if (!history.skipped.has(sk)) {
          log_(email.id, '*', 'SKIPPED', 'More than ' + APP.MAX_LATE_HOURS + 'h past send time; ' + pending.length + ' not sent [' + email.sendAt + ']');
          history.skipped.add(sk);
        }
        continue;
      }

      for (let j = 0; j < pending.length && budget > 0; j++) {
        const r = pending[j];
        try {
          const tid = sendOne_(email, r, false, settings);
          log_(email.id, r.email, 'SENT', '');
          trackThread_(tid, email.id, r.email);
        } catch (err) {
          const msg = String(err && err.message || err);
          log_(email.id, r.email, 'FAILED', msg);
          if (/quota|limit|too many/i.test(msg)) return;
        }
        budget--;
        Utilities.sleep(APP.PAUSE_MS);
      }
    }
  } finally {
    lock.releaseLock();
  }
}

function sendOne_(email, r, isTest, settings) {
  const S = settings || getSettings_();
  const to = isTest ? S.testEmail : r.email;
  const m = render_(email, r, S, {});
  const subject = (isTest ? '[TEST] ' : '') + m.subject;

  if (typeof Gmail !== 'undefined') {
    const raw = buildMime_({ to: to, subject: subject, text: m.text, html: m.html, unsubUrl: m.unsubUrl,
      inline: m.inline, attachments: m.attachments, settings: S });
    const res = Gmail.Users.Messages.send({ raw: Utilities.base64EncodeWebSafe(raw, Utilities.Charset.UTF_8) }, 'me');
    return res && res.threadId ? String(res.threadId) : '';
  } else {
    const opts = { htmlBody: m.html, name: S.fromName, replyTo: S.replyTo };
    if (m.inline.length) {
      opts.inlineImages = {};
      m.inline.forEach(function (im) { opts.inlineImages[im.cid] = im.blob; });
    }
    if (m.attachments.length) opts.attachments = m.attachments;
    GmailApp.sendEmail(to, subject, m.text, opts);
  }
}

function buildMime_(o) {
  const nb = function () { return 'em_' + Utilities.getUuid().replace(/-/g, ''); };
  const from = Session.getEffectiveUser().getEmail();

  const alt = nb();
  let body = [
    'Content-Type: multipart/alternative; boundary="' + alt + '"', '',
    '--' + alt, 'Content-Type: text/plain; charset=UTF-8', 'Content-Transfer-Encoding: base64', '', b64Lines_(o.text),
    '--' + alt, 'Content-Type: text/html; charset=UTF-8', 'Content-Transfer-Encoding: base64', '', b64Lines_(o.html),
    '--' + alt + '--'
  ].join('\r\n');

  if (o.inline.length) {
    const rel = nb();
    const parts = ['Content-Type: multipart/related; boundary="' + rel + '"', '', '--' + rel, body];
    o.inline.forEach(function (im) {
      parts.push('--' + rel, 'Content-Type: ' + im.blob.getContentType(), 'Content-Transfer-Encoding: base64',
        'Content-ID: <' + im.cid + '>', 'Content-Disposition: inline; filename="' + fileNameHeader_(im.blob.getName()) + '"', '',
        bytesLines_(im.blob.getBytes()));
    });
    parts.push('--' + rel + '--');
    body = parts.join('\r\n');
  }

  if (o.attachments.length) {
    const mix = nb();
    const parts = ['Content-Type: multipart/mixed; boundary="' + mix + '"', '', '--' + mix, body];
    o.attachments.forEach(function (b) {
      parts.push('--' + mix, 'Content-Type: ' + b.getContentType() + '; name="' + fileNameHeader_(b.getName()) + '"',
        'Content-Transfer-Encoding: base64', 'Content-Disposition: attachment; filename="' + fileNameHeader_(b.getName()) + '"', '',
        bytesLines_(b.getBytes()));
    });
    parts.push('--' + mix + '--');
    body = parts.join('\r\n');
  }

  const headers = [
    'From: ' + encodeWord_(o.settings.fromName) + ' <' + from + '>',
    'To: ' + o.to,
    'Reply-To: ' + o.settings.replyTo,
    'Subject: ' + encodeWord_(o.subject),
    'MIME-Version: 1.0',
    'List-Unsubscribe: <' + o.unsubUrl + '>'
  ];
  return headers.join('\r\n') + '\r\n' + body + '\r\n';
}

function encodeWord_(s) {
  return /^[\x20-\x7E]*$/.test(s) ? s : '=?UTF-8?B?' + Utilities.base64Encode(s, Utilities.Charset.UTF_8) + '?=';
}
function fileNameHeader_(s) { return encodeWord_(String(s || 'file').replace(/"/g, '')); }
function b64Lines_(s) { return Utilities.base64Encode(s, Utilities.Charset.UTF_8).replace(/(.{76})/g, '$1\r\n'); }
function bytesLines_(bytes) { return Utilities.base64Encode(bytes).replace(/(.{76})/g, '$1\r\n'); }

/* ------------------------------------------------------------------ */
/* Rendering                                                           */
/* ------------------------------------------------------------------ */

// opts.preview: images become data URIs (for the dashboard) instead of inline attachments
function render_(email, r, settings, opts) {
  opts = opts || {};
  const S = settings || getSettings_();
  const T = THEME;
  const first = firstName_(r.firstName);
  let subject = personalise_(email.subject, first);
  subject = subject.charAt(0).toUpperCase() + subject.slice(1);
  const preview = personalise_(email.preview, first);
  const link = email.buttonLink || S.defaultLink;
  const unsubUrl = 'mailto:' + S.replyTo + '?subject=Unsubscribe';

  const html = [];
  const text = [];
  parseBody_(personalise_(email.body, first)).forEach(function (b) {
    if (b.h) {
      html.push('<h2 style="margin:26px 0 8px;font-family:' + T.serif + ';font-weight:800;font-size:21px;line-height:1.25;color:' + T.rust + ';">' + inline_(b.h) + '</h2>');
      text.push(plain_(b.h).toUpperCase());
    } else if (b.list) {
      const tag = b.list === 'ul' ? 'ul' : 'ol';
      html.push('<' + tag + ' style="margin:0 0 18px;padding-left:22px;">' + b.items.map(function (it) {
        return '<li style="margin:0 0 8px;padding-left:2px;">' + inline_(it) + '</li>';
      }).join('') + '</' + tag + '>');
      text.push(b.items.map(function (it, n) { return (tag === 'ul' ? '- ' : (n + 1) + '. ') + plain_(it); }).join('\n'));
    } else {
      html.push(para_(inline_(b.p)));
      text.push(plain_(b.p));
    }
  });

  const inline = [];
  let imageRow = '';
  const img = blob_(email.image);
  if (img) {
    const src = opts.preview ? 'data:' + img.getContentType() + ';base64,' + Utilities.base64Encode(img.getBytes()) : 'cid:img1';
    if (!opts.preview) inline.push({ cid: 'img1', blob: img });
    imageRow = '<tr><td style="padding:0;line-height:0;font-size:0;"><img src="' + src + '" alt="" width="560" ' +
      'style="display:block;width:100%;max-width:560px;height:auto;border:0;"></td></tr>';
  }

  const attachments = [];
  const attachmentNames = [];
  (email.attachments || []).forEach(function (id) {
    const b = blob_(id);
    if (b) { attachments.push(b); attachmentNames.push(b.getName()); }
  });

  const button = email.buttonLabel
    ? '<table role="presentation" cellpadding="0" cellspacing="0" style="margin:28px 0;"><tr>' +
      '<td bgcolor="' + T.rust + '" style="background:' + T.rust + ';border-radius:12px;">' +
      '<a href="' + esc_(link) + '" style="display:inline-block;padding:15px 30px;font-family:' + T.cond + ';' +
      'font-size:17px;font-weight:bold;letter-spacing:.3px;color:' + T.cream + ';text-decoration:none;border-radius:12px;">' + esc_(email.buttonLabel) + '</a>' +
      '</td></tr></table>'
    : '';

  const attachNote = attachmentNames.length
    ? '<p style="margin:0 0 16px;font-size:13px;color:' + T.olive + ';">Attached: ' + esc_(attachmentNames.join(', ')) + '</p>'
    : '';

  const htmlDoc =
    '<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<meta name="color-scheme" content="light"><meta name="supported-color-schemes" content="light">' +
    '<link href="https://fonts.googleapis.com/css2?family=Playfair+Display:wght@700;800&family=Asap:wght@400;700&family=Asap+Condensed:wght@600;700&display=swap" rel="stylesheet">' +
    '<title>' + esc_(subject) + '</title></head>' +
    '<body style="margin:0;padding:0;background:' + T.bg + ';">' +
    '<div style="display:none;max-height:0;overflow:hidden;opacity:0;">' + esc_(preview) + '</div>' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" bgcolor="' + T.bg + '" style="background:' + T.bg + ';"><tr>' +
    '<td align="center" style="padding:24px 12px;">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:560px;background:' + T.cream +
    ';border:1px solid ' + T.line + ';border-radius:18px;overflow:hidden;">' +
    '<tr><td bgcolor="' + T.espresso + '" style="background:' + T.espresso + ';padding:28px 28px 24px;">' +
    '<p style="margin:0 0 10px;font-family:' + T.cond + ';font-size:12px;letter-spacing:3px;text-transform:uppercase;font-weight:bold;color:' + T.tan + ';">' + esc_(S.eyebrow) + '</p>' +
    '<p style="margin:0;font-family:' + T.serif + ';font-weight:800;font-size:38px;line-height:1.08;color:' + T.cream + ';">' +
    esc_(S.headerTitle) + (S.headerAccent ? ' <span style="color:' + T.tan + ';">' + esc_(S.headerAccent) + '</span>' : '') + '</p>' +
    (S.tagline ? '<p style="margin:10px 0 0;font-family:' + T.cond + ';font-size:16px;font-weight:600;letter-spacing:.3px;color:' + T.soft + ';">' + esc_(S.tagline) + '</p>' : '') +
    '</td></tr>' +
    '<tr><td bgcolor="' + T.rust + '" style="background:' + T.rust + ';height:5px;line-height:5px;font-size:0;">&nbsp;</td></tr>' +
    imageRow +
    '<tr><td style="padding:28px;font-family:' + T.sans + ';font-size:16px;line-height:1.6;color:' + T.espresso + ';">' +
    html.join('') + button + attachNote + para_(esc_(S.signOff)) +
    '</td></tr></table>' +
    '<p style="max-width:560px;margin:16px auto 0;font-family:' + T.sans + ';font-size:12px;line-height:1.5;color:' + T.olive + ';">' +
    esc_(S.studioLine) + '<br>' + esc_(S.footerNote) + ' ' +
    '<a href="' + esc_(unsubUrl) + '" style="color:' + T.olive + ';">Unsubscribe</a></p>' +
    '</td></tr></table></body></html>';

  const textDoc = text.join('\n\n') +
    (email.buttonLabel ? '\n\n' + email.buttonLabel + ': ' + link : '') +
    '\n\n' + S.signOff +
    '\n\n--\n' + S.studioLine +
    '\nTo unsubscribe, reply with "Unsubscribe" or email ' + S.replyTo + '\n';

  return { subject: subject, html: htmlDoc, text: textDoc, unsubUrl: unsubUrl, inline: inline, attachments: attachments, attachmentNames: attachmentNames };
}

// Simple formatting: blank line = new paragraph, "## " heading, "- " bullets, "1. " numbers
function parseBody_(body) {
  const blocks = [];
  let para = [], list = null;
  const flushPara = function () { if (para.length) { blocks.push({ p: para.join('\n') }); para = []; } };
  const flushList = function () { if (list) { blocks.push(list); list = null; } };
  String(body || '').replace(/\r/g, '').split('\n').forEach(function (raw) {
    const line = raw.trim();
    let m;
    if (!line) { flushPara(); flushList(); return; }
    if ((m = line.match(/^#{1,3}\s+(.+)$/))) { flushPara(); flushList(); blocks.push({ h: m[1] }); return; }
    if ((m = line.match(/^[-*•]\s+(.+)$/))) {
      flushPara();
      if (!list || list.list !== 'ul') { flushList(); list = { list: 'ul', items: [] }; }
      list.items.push(m[1]); return;
    }
    if ((m = line.match(/^\d+[.)]\s+(.+)$/))) {
      flushPara();
      if (!list || list.list !== 'ol') { flushList(); list = { list: 'ol', items: [] }; }
      list.items.push(m[1]); return;
    }
    flushList();
    para.push(line);
  });
  flushPara(); flushList();
  return blocks;
}

function personalise_(s, first) {
  s = String(s || '');
  const tag = /\{(client_name|first_name)\}/gi;
  if (first) return s.replace(tag, first);
  return s.replace(/\b(Hi|Hey|Hello|Dear)\s+\{(client_name|first_name)\}/gi, '$1 there')
    .replace(/,\s*\{(client_name|first_name)\}/gi, '')
    .replace(/\{(client_name|first_name)\},?\s*/gi, '');
}

function firstName_(v) {
  const n = String(v || '').trim().split(/\s+/)[0] || '';
  return n ? n.charAt(0).toUpperCase() + n.slice(1) : '';
}

function para_(inner) { return '<p style="margin:0 0 16px;">' + inner + '</p>'; }
function inline_(s) {
  return esc_(s)
    .replace(/\[([^\]]+)\]\(((?:https?:\/\/|mailto:|tel:)[^)\s]+)\)/g, '<a href="$2" style="color:' + THEME.rust + ';font-weight:bold;text-decoration:underline;">$1</a>')
    .replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>')
    .replace(/\n/g, '<br>');
}
function plain_(s) { return String(s).replace(/\[([^\]]+)\]\(([^)\s]+)\)/g, '$1 ($2)').replace(/\*\*(.+?)\*\*/g, '$1'); }
function esc_(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/* ------------------------------------------------------------------ */
/* Unsubscribe by email                                                */
/* ------------------------------------------------------------------ */

// Marks anyone who emailed the studio with "Unsubscribe" in the subject in the last 30 days.
function checkUnsubscribeEmails_() {
  try {
    const recipients = getRecipients_();
    const already = {};
    recipients.forEach(function (r) { if (r.unsubscribed) already[r.email] = true; });
    const me = Session.getEffectiveUser().getEmail().toLowerCase();
    GmailApp.search('subject:unsubscribe newer_than:30d -from:me', 0, 100).forEach(function (thread) {
      thread.getMessages().forEach(function (msg) {
        if (!/unsubscribe/i.test(msg.getSubject())) return;
        const m = String(msg.getFrom()).match(/[^\s<>"]+@[^\s<>"]+/);
        const email = m ? m[0].toLowerCase() : '';
        if (!email || email === me || already[email]) return;
        markUnsubscribed_(email, 'Unsubscribed by email');
        already[email] = true;
      });
    });
  } catch (err) {
    console.warn('Unsubscribe check failed: ' + err);
  }
}

function markUnsubscribed_(email, note) {
  const sh = ss_().getSheetByName(SHEETS.RECIPIENTS);
  const values = sh.getDataRange().getValues();
  const col = colMap_(values[0], RECIPIENT_HEADERS);
  const stamp = 'Yes (' + fmt_(new Date(), 'd MMM yyyy') + ')';
  let found = false;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][col['email']]).trim().toLowerCase() === email) {
      sh.getRange(i + 1, col['unsubscribed'] + 1).setValue(stamp);
      found = true;
    }
  }
  if (!found) {
    const row = new Array(values[0].length).fill('');
    row[col['email']] = email;
    row[col['unsubscribed']] = stamp;
    if (col['notes'] !== undefined) row[col['notes']] = note;
    sh.appendRow(row);
  }
  log_('-', email, 'UNSUBSCRIBED', note);
}

/* ------------------------------------------------------------------ */
/* Data                                                                */
/* ------------------------------------------------------------------ */

function getSettings_() {
  let saved = {};
  try { saved = JSON.parse(PropertiesService.getScriptProperties().getProperty('SETTINGS') || '{}'); } catch (err) { saved = {}; }
  const out = {};
  Object.keys(DEFAULT_SETTINGS).forEach(function (k) { out[k] = saved[k] !== undefined ? saved[k] : DEFAULT_SETTINGS[k]; });
  return out;
}

function getEmails_() {
  const sh = ss_().getSheetByName(SHEETS.EMAILS);
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getDataRange().getValues();
  const c = colMap_(values[0], EMAIL_HEADERS);
  const out = [];
  values.slice(1).forEach(function (r) {
    const id = Number(r[c['id']]);
    if (!id) return;
    const d = toDate_(r[c['send at']]);
    out.push({
      id: id,
      name: String(r[c['name']] || 'Email ' + id),
      status: /^sched/i.test(String(r[c['status']])) ? 'Scheduled' : 'Draft',
      sendAt: d ? d.toISOString() : '',
      audience: String(r[c['audience']] || 'all').trim() || 'all',
      subject: String(r[c['subject']] || ''),
      preview: String(r[c['preview text']] || ''),
      body: String(r[c['body']] || ''),
      buttonLabel: String(r[c['button label']] || ''),
      buttonLink: String(r[c['button link']] || '').trim(),
      image: String(r[c['image']] || '').trim(),
      attachments: String(r[c['attachments']] || '').split(',').map(function (x) { return x.trim(); }).filter(String)
    });
  });
  return out.sort(function (a, b) { return a.id - b.id; });
}

function findEmail_(id) {
  return getEmails_().filter(function (e) { return e.id === Number(id); })[0] || null;
}

// Turns dashboard form data into a clean email. lenient = for previews/tests (no schedule checks).
function cleanDraft_(d, lenient) {
  d = d || {};
  const status = d.status === 'Scheduled' ? 'Scheduled' : 'Draft';
  let sendAt = null;
  if (d.sendAtLocal) {
    sendAt = parseLocal_(d.sendAtLocal);
    if (!sendAt && !lenient) throw new Error('That send time is not valid.');
  }
  if (!lenient && status === 'Scheduled' && !sendAt) throw new Error('Pick a send time, or untick "Send automatically".');
  let link = String(d.buttonLink || '').trim();
  if (link && !/^(https?:\/\/|mailto:|tel:)/i.test(link)) {
    if (!lenient) throw new Error('The button link must start with https://');
    link = '';
  }
  const audience = /^(all|not_started|group:.+|group_ns:.+)$/.test(String(d.audience || '')) ? String(d.audience) : 'all';
  if (!lenient && !String(d.subject || '').trim()) throw new Error('Add a subject.');
  return {
    id: Number(d.id) || 0,
    name: String(d.name || '').trim().slice(0, 120) || 'Untitled email',
    status: status,
    sendAt: sendAt ? sendAt.toISOString() : '',
    audience: audience,
    subject: String(d.subject || '').trim().slice(0, 250),
    preview: String(d.preview || '').trim().slice(0, 250),
    body: String(d.body || '').replace(/\r/g, '').slice(0, 40000),
    buttonLabel: String(d.buttonLabel || '').trim().slice(0, 60),
    buttonLink: link,
    image: String(d.image || '').trim(),
    attachments: (Array.isArray(d.attachments) ? d.attachments : []).map(String).filter(String)
  };
}

function saveEmail_(e) {
  const sh = ss_().getSheetByName(SHEETS.EMAILS);
  const values = sh.getDataRange().getValues();
  const col = colMap_(values[0], EMAIL_HEADERS);
  let rowIdx = -1, maxId = 0;
  for (let i = 1; i < values.length; i++) {
    const id = Number(values[i][col['id']]);
    if (id > maxId) maxId = id;
    if (e.id && id === e.id) rowIdx = i;
  }
  const id = rowIdx >= 0 ? e.id : maxId + 1;
  const row = rowIdx >= 0 ? values[rowIdx].slice() : new Array(values[0].length).fill('');
  row[col['id']] = id;
  row[col['name']] = textCell_(e.name);
  row[col['status']] = e.status;
  row[col['send at']] = e.sendAt ? new Date(e.sendAt) : '';
  row[col['audience']] = textCell_(e.audience);
  row[col['subject']] = textCell_(e.subject);
  row[col['preview text']] = textCell_(e.preview);
  row[col['body']] = textCell_(e.body);
  row[col['button label']] = textCell_(e.buttonLabel);
  row[col['button link']] = textCell_(e.buttonLink);
  row[col['image']] = e.image;
  row[col['attachments']] = e.attachments.join(',');
  row[col['updated']] = new Date();
  if (rowIdx >= 0) sh.getRange(rowIdx + 1, 1, 1, row.length).setValues([row]);
  else sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);
  return id;
}

function seedEmails_(ss) {
  const sh = ss.getSheetByName(SHEETS.EMAILS);
  if (sh.getLastRow() > 1 || typeof STARTER_EMAILS === 'undefined') return 0;
  const col = colMap_(sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0], EMAIL_HEADERS);
  const width = sh.getLastColumn();
  const now = new Date();
  const rows = STARTER_EMAILS.map(function (e) {
    const row = new Array(width).fill('');
    row[col['id']] = e.id; row[col['name']] = e.name; row[col['status']] = 'Draft';
    row[col['audience']] = e.audience || 'all'; row[col['subject']] = textCell_(e.subject);
    row[col['preview text']] = textCell_(e.preview || ''); row[col['body']] = textCell_(e.body);
    row[col['button label']] = e.buttonLabel || ''; row[col['button link']] = e.buttonLink || '';
    row[col['updated']] = now;
    return row;
  });
  sh.getRange(2, 1, rows.length, width).setValues(rows);
  return rows.length;
}

function getRecipients_() {
  const sh = ss_().getSheetByName(SHEETS.RECIPIENTS);
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getDataRange().getValues();
  const col = colMap_(values[0], RECIPIENT_HEADERS);
  const talking = conversationEmails_();
  const seen = {};
  const out = [];
  values.slice(1).forEach(function (row) {
    const email = String(row[col['email']] || '').trim().toLowerCase();
    if (!isEmail_(email) || seen[email]) return;
    seen[email] = true;
    const groupText = String(row[col['group']] || '').trim();
    const names = {};
    const groups = splitGroups_(groupText).map(function (g) { names[g.toLowerCase()] = g; return g.toLowerCase(); });
    out.push({
      firstName: String(row[col['first name']] || '').trim(),
      email: email,
      groupText: groupText,
      groups: groups,
      groupNames: names,
      trialStarted: isYes_(row[col['trial started']]),
      unsubscribed: isYes_(row[col['unsubscribed']]),
      inConversation: !!talking[email]
    });
  });
  return out;
}

function audienceFor_(email, recipients) {
  const a = String(email.audience || 'all');
  // People who replied are handled by the reply automation, not the campaign
  let list = recipients.filter(function (r) { return !r.unsubscribed && !r.inConversation; });
  let m;
  if (a === 'not_started') {
    list = list.filter(function (r) { return !r.trialStarted; });
  } else if ((m = a.match(/^group(_ns)?:(.+)$/))) {
    const g = m[2].trim().toLowerCase();
    list = list.filter(function (r) { return r.groups.indexOf(g) >= 0 && (!m[1] || !r.trialStarted); });
  }
  return list;
}

function audienceLabel_(a) {
  let m;
  if (a === 'not_started') return 'Not started trial';
  if ((m = String(a).match(/^group(_ns)?:(.+)$/))) return 'Group: ' + m[2] + (m[1] ? ', not started trial' : '');
  return 'All members';
}

function stateOf_(e, sent, total, history, now) {
  if (total && sent >= total && sent > 0) return 'Done';
  if (e.status === 'Scheduled' && e.sendAt) {
    if (now < new Date(e.sendAt)) return 'Scheduled';
    if (history.skipped.has(skipKey_(e.id, e.sendAt))) return 'Skipped';
    return 'Sending';
  }
  return sent ? 'Partly sent' : 'Draft';
}

function getFiles_() {
  const sh = ss_().getSheetByName(SHEETS.FILES);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().filter(function (r) { return r[0]; }).map(function (r) {
    return { id: String(r[0]), name: String(r[1]), type: String(r[2]), kb: Number(r[3]) || 0,
      uploaded: r[4] instanceof Date ? fmt_(r[4], 'd MMM yyyy') : String(r[4]), kind: String(r[5] || 'Attachment') };
  });
}

function getHistory_() {
  const out = { done: new Set(), fails: {}, skipped: new Set() };
  const sh = ss_().getSheetByName(SHEETS.LOG);
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().forEach(function (row) {
    const k = key_(row[1], row[2]);
    if (row[3] === 'SENT') out.done.add(k);
    else if (row[3] === 'FAILED') out.fails[k] = (out.fails[k] || 0) + 1;
    else if (row[3] === 'SKIPPED') {
      const m = String(row[4]).match(/\[([^\]]+)\]$/);
      out.skipped.add(skipKey_(row[1], m ? m[1] : ''));
    }
  });
  return out;
}

function preflight_(emails, recipients, settings) {
  const problems = [];
  if (!PropertiesService.getScriptProperties().getProperty('SS_ID')) { problems.push('Run "1. Set up sheets" in the Sheet.'); return problems; }
  recipients = recipients || getRecipients_();
  emails = emails || getEmails_();
  settings = settings || getSettings_();
  if (!recipients.length) problems.push('Upload members (Members tab).');
  if (!/^https?:\/\//i.test(settings.defaultLink)) problems.push('Set the default button link (Settings tab).');
  emails.forEach(function (e) {
    if (e.status === 'Scheduled' && !e.subject) problems.push('"' + e.name + '" is scheduled but has no subject.');
    if (e.status === 'Scheduled' && !e.body) problems.push('"' + e.name + '" is scheduled but has no message.');
  });
  return problems;
}

/* ------------------------------------------------------------------ */
/* GitHub link: the same dashboard on GitHub Pages talks to this app    */
/* through doPost, with a private access key (Settings tab).            */
/* ------------------------------------------------------------------ */

const BRIDGE_FUNCS = ['getDashboardData', 'apiPreview', 'apiPreviewDraft', 'apiSaveEmail', 'apiDuplicateEmail', 'apiDeleteEmail',
  'apiSendTestDraft', 'apiSendNow', 'apiStart', 'apiStop', 'apiSaveSettings', 'apiImportMembers', 'apiSetMember',
  'apiUploadFile', 'apiDeleteFile', 'apiCheckReplies', 'apiLeadAction'];

function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const key = PropertiesService.getScriptProperties().getProperty('API_KEY');
    if (!key || typeof req.key !== 'string' || req.key !== key) {
      throw new Error('Access key not recognised. Copy it again from Settings in the private dashboard.');
    }
    if (BRIDGE_FUNCS.indexOf(req.fn) < 0) throw new Error('Unknown action.');
    out = { ok: true, result: globalThis[req.fn].apply(null, Array.isArray(req.args) ? req.args : []) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// Only available in the private dashboard, never through doPost
function apiGetAccessKey(rotate) {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('API_KEY');
  if (!key || rotate) {
    key = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    props.setProperty('API_KEY', key);
  }
  return key;
}

/* ------------------------------------------------------------------ */
/* Reply automation                                                    */
/* Every run (and "Check for replies now") looks for replies to         */
/* campaign emails. Interested: next step goes in the same thread, then */
/* a follow-up if they haven't booked. Questions wait for a person.     */
/* Not interested: no more emails.                                      */
/* ------------------------------------------------------------------ */

const REPLY_LABELS = { 'Interested': 'Email Marketing/Interested', 'Question': 'Email Marketing/Needs you', 'Not interested': 'Email Marketing/Not interested' };

function apiCheckReplies() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) throw new Error('The automation is running right now. Try again in a minute.');
  let n = 0;
  try {
    const S = getSettings_();
    n = handleReplies_(S);
    sendFollowUps_(S);
  } finally { lock.releaseLock(); }
  const d = getDashboardData();
  d.repliesFound = n;
  return d;
}

// action: send | booked | handled | notInterested | interested | question
function apiLeadAction(email, action) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) throw new Error('The automation is running right now. Try again in a minute.');
  try {
    const S = getSettings_();
    const lead = getLeads_().byEmail[String(email).trim().toLowerCase()];
    if (!lead) throw new Error('Reply not found.');
    if (action === 'send') {
      if (!(lead.draftId && sendDraft_(lead))) nextStep_(lead, S, true, false);
    } else if (action === 'booked') {
      deleteDraft_(lead); lead.stage = 'Booked'; setTrialStarted_(lead.email);
    } else if (action === 'handled') {
      deleteDraft_(lead); lead.stage = 'Handled';
    } else if (action === 'notInterested') {
      deleteDraft_(lead); lead.category = 'Not interested'; lead.stage = 'Closed';
      markUnsubscribed_(lead.email, 'Replied: not interested');
      labelThread_(lead.threadId, 'Not interested');
    } else if (action === 'interested') {
      lead.category = 'Interested';
      nextStep_(lead, S, false, false);
      labelThread_(lead.threadId, 'Interested');
    } else if (action === 'question') {
      deleteDraft_(lead); lead.category = 'Question'; lead.stage = 'Needs you';
      labelThread_(lead.threadId, 'Question');
    } else {
      throw new Error('Unknown action');
    }
    saveLead_(lead);
  } finally { lock.releaseLock(); }
  return getDashboardData();
}

function handleReplies_(S) {
  const tracked = trackedThreads_();
  if (!Object.keys(tracked).length) return 0;
  const me = Session.getEffectiveUser().getEmail().toLowerCase();
  const leads = getLeads_();
  syncDrafts_(leads, me);
  const names = {};
  getRecipients_().forEach(function (r) { names[r.email] = r.firstName; });
  let handled = 0;
  GmailApp.search('-from:me newer_than:21d', 0, 150).forEach(function (th) {
    const t = tracked[th.getId()];
    if (!t) return;
    const msg = theirLatest_(th, me);
    if (!msg) return;
    const from = emailOf_(msg.getFrom());
    const key = leads.byEmail[from] ? from : leads.byEmail[t.email] ? t.email : from;
    let lead = leads.byEmail[key];
    if (lead && lead.lastMsgId === msg.getId()) return;
    handled++;
    const text = newText_(msg.getPlainBody());
    const fresh = !lead || lead.category === 'Auto-reply';
    if (!lead) {
      lead = { email: from, firstName: names[from] || names[t.email] || displayName_(msg.getFrom()), category: '', stage: '',
        draftId: '', step1At: null, step2At: null, emailId: t.id, notes: '' };
    }
    lead.threadId = th.getId();
    lead.lastMsgId = msg.getId();
    lead.reply = text.slice(0, 1000);
    lead.repliedAt = msg.getDate();
    if (isAutoReply_(msg)) {
      if (fresh) { lead.category = 'Auto-reply'; lead.stage = 'Ignored'; }
      saveLead_(lead); leads.byEmail[lead.email] = lead;
      return;
    }
    const cat = classify_(text, S);
    if (cat === 'Not interested') {
      deleteDraft_(lead);
      lead.category = 'Not interested'; lead.stage = 'Closed';
      markUnsubscribed_(lead.email, 'Replied: not interested');
    } else if (!fresh) {
      // Already talking to us: a real person takes it from here
      deleteDraft_(lead);
      lead.stage = 'Replied again: needs you';
    } else if (cat === 'Interested') {
      lead.category = 'Interested';
      // A reply with a question gets the next step as a draft, so a person can answer it too
      try { nextStep_(lead, S, false, /\?/.test(text)); } catch (err) { lead.stage = 'Needs you'; lead.notes = String(err.message || err); }
    } else {
      lead.category = 'Question'; lead.stage = 'Needs you';
    }
    labelThread_(th, /needs you/i.test(lead.stage) && lead.category !== 'Not interested' ? 'Question' : lead.category);
    log_(lead.emailId || '-', lead.email, 'REPLY IN', lead.category + ': ' + lead.stage);
    saveLead_(lead); leads.byEmail[lead.email] = lead;
  });
  return handled;
}

function sendFollowUps_(S) {
  const days = Math.max(1, Number(S.followUpDays) || 2);
  const started = {};
  getRecipients_().forEach(function (r) { if (r.trialStarted) started[r.email] = true; });
  const now = Date.now();
  getLeads_().list.forEach(function (l) {
    if (l.category !== 'Interested' || l.stage !== 'Next step sent' || l.step2At || !l.step1At) return;
    if (started[l.email]) { l.stage = 'Booked'; saveLead_(l); return; }
    if (now - l.step1At.getTime() < days * 864e5) return;
    try { nextStep_(l, S, false, false); saveLead_(l); } catch (err) { console.warn('Follow-up ' + l.email + ': ' + err); }
  });
}

// Sends (or drafts) step 1 (next step) or step 2 (follow-up) as a reply in their thread
function nextStep_(lead, S, forceSend, hold) {
  const step = !lead.step1At ? 1 : !lead.step2At ? 2 : 0;
  if (!step) throw new Error('The next step and follow-up have both gone to ' + lead.email + ' already.');
  const th = GmailApp.getThreadById(lead.threadId);
  if (!th) throw new Error('Could not find the email conversation.');
  const msg = theirLatest_(th, Session.getEffectiveUser().getEmail().toLowerCase());
  if (!msg) throw new Error('Could not find their reply.');
  const body = renderReply_(step === 1 ? S.reply1 : S.reply2, lead.firstName, S);
  const opts = { htmlBody: body.html, name: S.fromName };
  const label = step === 1 ? 'Next step' : 'Follow-up';
  deleteDraft_(lead);
  if (forceSend || (S.replyMode === 'auto' && !hold)) {
    msg.reply(body.text, opts);
    if (step === 1) lead.step1At = new Date(); else lead.step2At = new Date();
    lead.stage = label + ' sent';
    log_(lead.emailId || '-', lead.email, 'REPLY OUT', label + ' sent');
  } else {
    lead.draftId = msg.createDraftReply(body.text, opts).getId();
    lead.stage = label + ' ready to send' + (hold ? ' (they asked a question)' : '');
    log_(lead.emailId || '-', lead.email, 'DRAFT', label + ' saved as a Gmail draft');
  }
}

function sendDraft_(lead) {
  try {
    GmailApp.getDraft(lead.draftId).send();
  } catch (err) { lead.draftId = ''; return false; }
  const step2 = /^Follow-up/.test(lead.stage);
  if (step2) lead.step2At = new Date(); else lead.step1At = new Date();
  lead.stage = (step2 ? 'Follow-up' : 'Next step') + ' sent';
  lead.draftId = '';
  log_(lead.emailId || '-', lead.email, 'REPLY OUT', (step2 ? 'Follow-up' : 'Next step') + ' sent from draft');
  return true;
}

function deleteDraft_(lead) {
  if (!lead.draftId) return;
  try { GmailApp.getDraft(lead.draftId).deleteDraft(); } catch (err) { /* already sent or deleted */ }
  lead.draftId = '';
}

// Drafts sent or deleted straight from Gmail: update the stage to match
function syncDrafts_(leads, me) {
  const pending = leads.list.filter(function (l) { return l.draftId; });
  if (!pending.length) return;
  const ids = {};
  GmailApp.getDrafts().forEach(function (d) { ids[d.getId()] = true; });
  pending.forEach(function (l) {
    if (ids[l.draftId]) return;
    const step2 = /^Follow-up/.test(l.stage);
    const sentAt = myReplyAfter_(l, me);
    l.draftId = '';
    if (sentAt) {
      if (step2) l.step2At = sentAt; else l.step1At = sentAt;
      l.stage = (step2 ? 'Follow-up' : 'Next step') + ' sent';
    } else {
      l.stage = 'Needs you';
    }
    saveLead_(l);
  });
}

function myReplyAfter_(l, me) {
  try {
    const msgs = GmailApp.getThreadById(l.threadId).getMessages();
    for (let i = msgs.length - 1; i >= 0; i--) {
      const m = msgs[i];
      if (!m.isDraft() && emailOf_(m.getFrom()) === me && (!l.repliedAt || m.getDate() > l.repliedAt)) return m.getDate();
    }
  } catch (err) { /* thread gone */ }
  return null;
}

function theirLatest_(th, me) {
  const msgs = th.getMessages();
  for (let i = msgs.length - 1; i >= 0; i--) {
    const m = msgs[i];
    if (m.isDraft()) continue;
    const f = emailOf_(m.getFrom());
    if (f && f !== me) return m;
  }
  return null;
}

function classify_(text, S) {
  const t = String(text || '').toLowerCase().replace(/[‘’]/g, "'");
  const has = function (list) {
    return String(list || '').split(',').map(function (w) { return w.trim().toLowerCase(); }).filter(String).some(function (w) {
      const safe = w.replace(/[.*+?^$(){}|[\]\\]/g, '\\$&');
      return new RegExp('(^|[^a-z])' + safe + '($|[^a-z])').test(t);
    });
  };
  if (has(S.noWords)) return 'Not interested';
  if (has(S.interestWords)) return 'Interested';
  return 'Question';
}

// Just the new part of their reply, without the quoted email below it
function newText_(body) {
  const lines = String(body || '').replace(/\r/g, '').split('\n');
  const out = [];
  for (let i = 0; i < lines.length; i++) {
    const l = lines[i];
    if (/^\s*>/.test(l)) break;
    if (/^\s*On\s.+/i.test(l) && /wrote:\s*$/i.test(l + ' ' + (lines[i + 1] || ''))) break;
    if (/^\s*-{2,}\s*Original Message/i.test(l) || /^\s*From:\s/i.test(l) || /^\s*Sent from my /i.test(l) || /^\s*_{5,}/.test(l)) break;
    out.push(l);
  }
  return out.join('\n').trim() || String(body || '').trim().slice(0, 500);
}

function isAutoReply_(msg) {
  const subj = String(msg.getSubject() || '');
  const from = String(msg.getFrom() || '');
  if (/mailer-daemon|postmaster|no-?reply/i.test(from)) return true;
  if (/^(auto(matic)?[\s-]?reply|out of (the )?office|away from|autoreply|undeliverable|delivery status)/i.test(subj)) return true;
  try { const h = msg.getHeader('Auto-Submitted'); if (h && !/^no$/i.test(h)) return true; } catch (err) { /* no header */ }
  return false;
}

function renderReply_(tpl, first, S) {
  const filled = personalise_(String(tpl || ''), firstName_(first)).replace(/\{(link|trial_link)\}/gi, S.defaultLink);
  const html = [];
  const text = [];
  parseBody_(filled).forEach(function (b) {
    if (b.h) { html.push('<p style="margin:16px 0 6px;"><strong>' + inline_(b.h) + '</strong></p>'); text.push(plain_(b.h)); }
    else if (b.list) {
      const tag = b.list === 'ul' ? 'ul' : 'ol';
      html.push('<' + tag + ' style="margin:0 0 14px;padding-left:22px;">' + b.items.map(function (it) { return '<li style="margin:0 0 6px;">' + inline_(it) + '</li>'; }).join('') + '</' + tag + '>');
      text.push(b.items.map(function (it, n) { return (tag === 'ul' ? '- ' : (n + 1) + '. ') + plain_(it); }).join('\n'));
    } else { html.push('<p style="margin:0 0 14px;">' + inline_(b.p) + '</p>'); text.push(plain_(b.p)); }
  });
  return {
    text: text.join('\n\n'),
    html: '<div style="font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:1.55;color:' + THEME.espresso + ';">' + html.join('') + '</div>'
  };
}

function labelThread_(threadOrId, cat) {
  try {
    const name = REPLY_LABELS[cat];
    if (!name) return;
    const th = typeof threadOrId === 'string' ? GmailApp.getThreadById(threadOrId) : threadOrId;
    if (!th) return;
    if (!GmailApp.getUserLabelByName('Email Marketing')) GmailApp.createLabel('Email Marketing');
    const label = GmailApp.getUserLabelByName(name) || GmailApp.createLabel(name);
    th.addLabel(label);
  } catch (err) { console.warn('Label: ' + err); }
}

function trackThread_(tid, id, email) {
  if (!tid) return;
  ensureSheet_(ss_(), SHEETS.THREADS, THREAD_HEADERS).appendRow([tid, id, email, new Date()]);
}

function trackedThreads_() {
  const sh = ss_().getSheetByName(SHEETS.THREADS);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function (r) {
    if (r[0]) out[String(r[0])] = { id: r[1], email: String(r[2]).trim().toLowerCase() };
  });
  return out;
}

function getLeads_() {
  const out = { byEmail: {}, list: [] };
  const sh = ss_().getSheetByName(SHEETS.LEADS);
  if (!sh || sh.getLastRow() < 2) return out;
  const values = sh.getDataRange().getValues();
  const c = colMap_(values[0], LEAD_HEADERS);
  values.slice(1).forEach(function (r, i) {
    const email = String(r[c['email']] || '').trim().toLowerCase();
    if (!email) return;
    const lead = {
      row: i + 2, email: email, firstName: String(r[c['first name']] || ''), category: String(r[c['category']] || ''),
      stage: String(r[c['stage']] || ''), reply: String(r[c['their reply']] || ''), repliedAt: toDate_(r[c['replied at']]),
      threadId: String(r[c['thread id']] || ''), lastMsgId: String(r[c['last msg id']] || ''), draftId: String(r[c['draft id']] || ''),
      step1At: toDate_(r[c['step 1 at']]), step2At: toDate_(r[c['step 2 at']]), emailId: r[c['email #']], notes: String(r[c['notes']] || '')
    };
    out.byEmail[email] = lead;
    out.list.push(lead);
  });
  return out;
}

function saveLead_(lead) {
  const sh = ensureSheet_(ss_(), SHEETS.LEADS, LEAD_HEADERS);
  const width = sh.getLastColumn();
  const c = colMap_(sh.getRange(1, 1, 1, width).getValues()[0], LEAD_HEADERS);
  const row = lead.row ? sh.getRange(lead.row, 1, 1, width).getValues()[0] : new Array(width).fill('');
  row[c['email']] = lead.email;
  row[c['first name']] = textCell_(lead.firstName || '');
  row[c['category']] = lead.category || '';
  row[c['stage']] = textCell_(lead.stage || '');
  row[c['their reply']] = textCell_(lead.reply || '');
  row[c['replied at']] = lead.repliedAt || '';
  row[c['thread id']] = textCell_(lead.threadId || '');
  row[c['last msg id']] = textCell_(lead.lastMsgId || '');
  row[c['draft id']] = textCell_(lead.draftId || '');
  row[c['step 1 at']] = lead.step1At || '';
  row[c['step 2 at']] = lead.step2At || '';
  row[c['email #']] = lead.emailId || '';
  row[c['notes']] = textCell_(lead.notes || '');
  if (lead.row) sh.getRange(lead.row, 1, 1, width).setValues([row]);
  else { sh.getRange(sh.getLastRow() + 1, 1, 1, width).setValues([row]); lead.row = sh.getLastRow(); }
}

// Anyone mid-conversation is left out of campaign emails
function conversationEmails_() {
  const out = {};
  getLeads_().list.forEach(function (l) {
    if (l.category === 'Interested' || l.category === 'Question') out[l.email] = true;
  });
  return out;
}

function setTrialStarted_(email) {
  const sh = ss_().getSheetByName(SHEETS.RECIPIENTS);
  if (!sh || sh.getLastRow() < 2) return;
  const values = sh.getDataRange().getValues();
  const col = colMap_(values[0], RECIPIENT_HEADERS);
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][col['email']]).trim().toLowerCase() === email && !isYes_(values[i][col['trial started']])) {
      sh.getRange(i + 1, col['trial started'] + 1).setValue('Yes (' + fmt_(new Date(), 'd MMM yyyy') + ', replied)');
    }
  }
}

function leadsForDashboard_(account) {
  return getLeads_().list.filter(function (l) { return l.category !== 'Auto-reply'; }).map(function (l) {
    const step = !l.step1At ? 1 : !l.step2At ? 2 : 0;
    return {
      email: l.email, name: l.firstName, category: l.category, stage: l.stage, reply: l.reply,
      repliedAt: l.repliedAt ? fmt_(l.repliedAt) : '', sortKey: l.repliedAt ? l.repliedAt.getTime() : 0,
      sendLabel: l.category !== 'Interested' || /^(Booked|Closed|Handled)$/.test(l.stage) ? '' : l.draftId ? (step === 2 ? 'Send follow-up draft' : 'Send next step draft') :
        step === 1 ? 'Send next step' : step === 2 && /sent$/.test(l.stage) ? 'Send follow-up now' : '',
      gmail: 'https://mail.google.com/mail/?authuser=' + encodeURIComponent(account) + '#all/' + l.threadId
    };
  }).sort(function (a, b) { return b.sortKey - a.sortKey; });
}

function emailOf_(from) {
  const m = String(from || '').match(/[^\s<>"]+@[^\s<>"]+/);
  return m ? m[0].toLowerCase() : '';
}

function displayName_(from) {
  const n = String(from || '').split('<')[0].replace(/"/g, '').trim();
  return n.indexOf('@') >= 0 ? '' : n.split(/\s+/)[0] || '';
}

/* ------------------------------------------------------------------ */
/* Helpers                                                             */
/* ------------------------------------------------------------------ */

function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SS_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function ensureSheet_(ss, name, headers) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

// Sheet tabs in the Migra palette
function styleSheets_(ss) {
  [SHEETS.EMAILS, SHEETS.RECIPIENTS, SHEETS.FILES, SHEETS.LOG].forEach(function (name) {
    const sh = ss.getSheetByName(name);
    if (!sh) return;
    const cols = sh.getLastColumn() || 5;
    const all = sh.getRange(1, 1, sh.getMaxRows(), cols);
    sh.getBandings().forEach(function (b) { b.remove(); });
    all.applyRowBanding().setHeaderRowColor(THEME.espresso).setFirstRowColor(THEME.cream).setSecondRowColor('#F7EDD9');
    all.setFontFamily('Asap').setFontSize(10).setFontColor(THEME.espresso).setVerticalAlignment('top');
    sh.getRange(1, 1, 1, cols).setFontColor(THEME.cream).setFontWeight('bold').setVerticalAlignment('middle');
    sh.setRowHeight(1, 34);
    sh.setFrozenRows(1);
    sh.setTabColor(THEME.rust);
  });
  const e = ss.getSheetByName(SHEETS.EMAILS);
  if (e) {
    [50, 160, 90, 150, 140, 280, 260, 420, 150, 220, 120, 120, 140].forEach(function (w, i) { e.setColumnWidth(i + 1, w); });
    e.getRange(2, 4, e.getMaxRows() - 1, 1).setNumberFormat('d mmm yyyy h:mm am/pm');
    e.getRange(2, 8, e.getMaxRows() - 1, 1).setWrap(true);
  }
  const r = ss.getSheetByName(SHEETS.RECIPIENTS);
  if (r) [140, 280, 160, 120, 140, 220].forEach(function (w, i) { r.setColumnWidth(i + 1, w); });
  const f = ss.getSheetByName(SHEETS.FILES);
  if (f) [300, 240, 200, 90, 140, 100].forEach(function (w, i) { f.setColumnWidth(i + 1, w); });
  const l = ss.getSheetByName(SHEETS.LOG);
  if (l) [170, 70, 280, 120, 380].forEach(function (w, i) { l.setColumnWidth(i + 1, w); });
}

function colMap_(row, required) {
  const map = {};
  row.forEach(function (h, i) { map[String(h).trim().toLowerCase()] = i; });
  (required || []).forEach(function (k) {
    if (map[k.toLowerCase()] === undefined) throw new Error('A tab is missing the "' + k + '" column. Run "1. Set up sheets" or add it back.');
  });
  return map;
}

function log_(id, recipient, status, detail) {
  const sh = ss_().getSheetByName(SHEETS.LOG);
  if (sh) sh.appendRow([new Date(), id, recipient, status, textCell_(detail || '')]);
}

function removeTriggers_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'processDue') ScriptApp.deleteTrigger(t);
  });
}

function remainingQuota_() {
  try { return MailApp.getRemainingDailyQuota(); } catch (err) { return APP.BATCH_SIZE; }
}

function parseLocal_(s) {
  const m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/);
  if (!m) return null;
  const d = new Date(m[1] + '-' + m[2] + '-' + m[3] + 'T' + m[4] + ':' + m[5] + ':00' + APP.TZ_OFFSET);
  return isNaN(d) ? null : d;
}

function toDate_(v) {
  if (v instanceof Date) return isNaN(v) ? null : v;
  if (!v) return null;
  const d = parseLocal_(v) || new Date(v);
  return isNaN(d) ? null : d;
}

function fmt_(d, p) { return Utilities.formatDate(d, APP.TZ, p || 'EEE d MMM, h:mm a'); }
function key_(id, email) { return String(id) + '|' + String(email).trim().toLowerCase(); }
function skipKey_(id, iso) { return String(id) + '|' + String(iso || ''); }
function isYes_(v) { return v === true || /^(y|yes|true|x|✓|1)/i.test(String(v).trim()); }
function isEmail_(s) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(s || '')); }
function lower_(s) { return String(s).toLowerCase(); }
function splitGroups_(s) { return String(s || '').split(/[,;]/).map(function (g) { return g.trim(); }).filter(String); }
// Stops Sheets from treating text that starts with = + - @ as a formula
function textCell_(s) { s = String(s == null ? '' : s); return /^[=+\-@]/.test(s) ? "'" + s : s; }

function cleanName_(v) {
  const s = String(v || '').trim().replace(/\s+/g, ' ');
  if (!s) return '';
  if (s === s.toUpperCase() || s === s.toLowerCase()) {
    return s.toLowerCase().replace(/(^|[\s-])([a-z])/g, function (m, a, b) { return a + b.toUpperCase(); });
  }
  return s;
}
