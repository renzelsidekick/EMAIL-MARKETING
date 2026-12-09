// DEMO MODE: runs the real Code.gs rendering in the browser with sample data. Nothing is sent.
var Utilities = {
  base64Encode: function (s) {
    if (typeof s === 'string') return btoa(unescape(encodeURIComponent(s)));
    var b = ''; for (var i = 0; i < s.length; i++) b += String.fromCharCode(s[i] & 255); return btoa(b);
  },
  getUuid: function () { return String(Math.random()).slice(2); },
  formatDate: function (d, tz, p) {
    var o = {}; new Intl.DateTimeFormat('en-AU', { timeZone: 'Australia/Brisbane', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hour12: false, weekday: 'short' })
      .formatToParts(d).forEach(function (x) { o[x.type] = x.value; });
    var M = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'][Number(o.month) - 1];
    var H = Number(o.hour) % 24, h = H % 12 || 12, a = H < 12 ? 'AM' : 'PM', day = Number(o.day);
    if (p === "yyyy-MM-dd'T'HH:mm") return o.year + '-' + o.month + '-' + o.day + 'T' + String(H).padStart(2, '0') + ':' + o.minute;
    if (p === 'd MMM yyyy') return day + ' ' + M + ' ' + o.year;
    if (p === 'h:mm a') return h + ':' + o.minute + ' ' + a;
    return o.weekday + ' ' + day + ' ' + M + ', ' + h + ':' + o.minute + ' ' + a;
  }
};
var DEMO = { emails: [], members: [], files: [], log: [], sent: {}, running: false, settings: null, fileData: {} };
(function seed() {
  DEMO.settings = Object.assign({}, DEFAULT_SETTINGS);
  DEMO.emails = STARTER_EMAILS.map(function (e) {
    return { id: e.id, name: e.name, status: 'Draft', sendAt: '', audience: e.audience, subject: e.subject, preview: e.preview,
      body: e.body, buttonLabel: e.buttonLabel, buttonLink: '', image: '', attachments: [] };
  });
  var names = ['Jess', 'Mia', 'Karen', 'Sophie', 'Lisa', 'Chloe', 'Emma', 'Rachel', 'Hannah', 'Kate', 'Amy', 'Bec'];
  names.forEach(function (n, i) {
    DEMO.members.push({ name: n, email: n.toLowerCase() + '@example.com', group: i < 8 ? 'Leads' : 'Lapsed clients', trialStarted: i === 2 || i === 5, unsubscribed: i === 11 });
  });
  DEMO.log.push({ when: Utilities.formatDate(new Date()), id: '-', to: '*', status: 'UPLOAD', detail: '12 added (sample data)' });
  var ago = function (h) { return Utilities.formatDate(new Date(Date.now() - h * 36e5)); };
  DEMO.leads = [
    { email: 'jess@example.com', name: 'Jess', category: 'Interested', stage: 'Next step sent', reply: "Yes please, count me in! I've been meaning to try reformer for ages.", repliedAt: ago(3), sendLabel: 'Send follow-up now', gmail: '#' },
    { email: 'mia@example.com', name: 'Mia', category: 'Interested', stage: 'Next step ready to send (they asked a question)', reply: "I'm keen! Do you have any classes before 7am?", repliedAt: ago(5), sendLabel: 'Send next step draft', gmail: '#' },
    { email: 'sophie@example.com', name: 'Sophie', category: 'Question', stage: 'Needs you', reply: 'Is the trial suitable if I have a bad lower back?', repliedAt: ago(20), sendLabel: '', gmail: '#' },
    { email: 'lisa@example.com', name: 'Lisa', category: 'Not interested', stage: 'Closed', reply: 'No thanks, not right now.', repliedAt: ago(30), sendLabel: '', gmail: '#' }
  ];
})();
blob_ = function (id) {
  var f = DEMO.fileData[id]; if (!f) return null;
  return { getContentType: function () { return f.mime; }, getBytes: function () { return f.bytes; }, getName: function () { return f.name; } };
};
function demoRecipients() {
  return DEMO.members.map(function (m) {
    var g = splitGroups_(m.group), names = {};
    return { firstName: m.name, email: m.email, groupText: m.group, groups: g.map(function (x) { names[x.toLowerCase()] = x; return x.toLowerCase(); }), groupNames: names, trialStarted: m.trialStarted, unsubscribed: m.unsubscribed };
  });
}
function demoData() {
  var rec = demoRecipients(), now = new Date(), groups = {};
  rec.forEach(function (r) { r.groups.forEach(function (g) { groups[g] = r.groupNames[g]; }); });
  var emails = DEMO.emails.map(function (e) {
    var aud = audienceFor_(e, rec), sent = aud.filter(function (r) { return DEMO.sent[e.id + '|' + r.email]; }).length, d = e.sendAt ? new Date(e.sendAt) : null;
    return Object.assign({}, e, { audienceLabel: audienceLabel_(e.audience), when: d ? Utilities.formatDate(d) : '', sendAtLocal: d ? Utilities.formatDate(d, '', "yyyy-MM-dd'T'HH:mm") : '',
      sent: sent, total: aud.length, state: stateOf_(e, sent, aud.length, { skipped: new Set() }, now) });
  });
  var up = emails.filter(function (e) { return e.state === 'Scheduled'; }).sort(function (a, b) { return a.sendAtLocal < b.sendAtLocal ? -1 : 1; });
  return JSON.parse(JSON.stringify({
    running: DEMO.running, account: 'maroochydore@studiopilates.com', quota: 1500 - Object.keys(DEMO.sent).length,
    updated: Utilities.formatDate(now, '', 'h:mm a') + ' QLD', problems: [],
    active: rec.filter(function (r) { return !r.unsubscribed; }).length, unsubscribed: rec.filter(function (r) { return r.unsubscribed; }).length,
    next: up.length ? up[0].name + ', ' + up[0].when : '', settings: DEMO.settings, emails: emails,
    groups: Object.keys(groups).sort().map(function (k) { return groups[k]; }),
    members: DEMO.members.map(function (m) {
      return Object.assign({ sent: Object.keys(DEMO.sent).filter(function (k) { return k.split('|')[1] === m.email; }).length }, m);
    }),
    files: DEMO.files.map(function (f) {
      return Object.assign({ usedBy: DEMO.emails.filter(function (e) { return e.image === f.id || e.attachments.indexOf(f.id) >= 0; }).map(function (e) { return e.id; }) }, f);
    }),
    log: DEMO.log.slice().reverse(),
    leads: DEMO.leads
  }));
}
function demoLog(id, to, st, d) { DEMO.log.push({ when: Utilities.formatDate(new Date()), id: String(id), to: to, status: st, detail: d || '' }); }
function demoPreview(e) { var m = render_(e, { firstName: 'Tash' }, DEMO.settings, { preview: true }); return { subject: m.subject, html: m.html }; }
var API = {
  getDashboardData: function () { return demoData(); },
  apiPreview: function (id) { return demoPreview(DEMO.emails.filter(function (e) { return e.id === id; })[0]); },
  apiPreviewDraft: function (d) { return demoPreview(cleanDraft_(d, true)); },
  apiSaveEmail: function (d) {
    var e = cleanDraft_(d, false), i = DEMO.emails.findIndex(function (x) { return x.id === e.id; });
    if (i < 0) { e.id = DEMO.emails.reduce(function (m, x) { return Math.max(m, x.id); }, 0) + 1; DEMO.emails.push(e); } else DEMO.emails[i] = e;
    var r = demoData(); r.savedId = e.id; return r;
  },
  apiDuplicateEmail: function (id) {
    var s = DEMO.emails.filter(function (e) { return e.id === id; })[0];
    var c = Object.assign({}, s, { id: DEMO.emails.reduce(function (m, x) { return Math.max(m, x.id); }, 0) + 1, name: s.name + ' (copy)', status: 'Draft', sendAt: '' });
    DEMO.emails.push(c); var r = demoData(); r.savedId = c.id; return r;
  },
  apiDeleteEmail: function (id) { DEMO.emails = DEMO.emails.filter(function (e) { return e.id !== id; }); return demoData(); },
  apiSendTestDraft: function (d) { demoLog(d.id || '-', DEMO.settings.testEmail, 'TEST', 'Demo only, nothing sent'); return { to: DEMO.settings.testEmail + ' (demo, nothing sent)' }; },
  apiSendNow: function (id) {
    var e = DEMO.emails.filter(function (x) { return x.id === id; })[0], aud = audienceFor_(e, demoRecipients()), n = 0;
    aud.forEach(function (r) { var k = id + '|' + r.email; if (!DEMO.sent[k]) { DEMO.sent[k] = 1; n++; demoLog(id, r.email, 'SENT', 'Demo only, nothing sent'); } });
    return { sent: n, failed: 0, done: aud.length, total: aud.length, remaining: 0, quotaOut: false };
  },
  apiStart: function () { DEMO.running = true; return demoData(); },
  apiStop: function () { DEMO.running = false; return demoData(); },
  apiSaveSettings: function (s) { Object.keys(DEFAULT_SETTINGS).forEach(function (k) { if (s[k] !== undefined) DEMO.settings[k] = String(s[k]).trim(); }); return demoData(); },
  apiImportMembers: function (rows, o) {
    var known = {}, add = 0, g = (o && o.group) || '';
    DEMO.members.forEach(function (m) { known[m.email] = m; });
    rows.forEach(function (r) { if (!known[r[1]]) { DEMO.members.push({ name: r[0], email: r[1], group: g, trialStarted: false, unsubscribed: false }); known[r[1]] = 1; add++; } });
    var d = demoData(); d.importResult = { added: add, updated: 0, tagged: 0, existing: rows.length - add, invalid: 0 }; return d;
  },
  apiSetMember: function (email, field, on) { DEMO.members.forEach(function (m) { if (m.email === email) m[field] = on; }); return demoData(); },
  apiUploadFile: function (name, mime, b64) {
    var bin = atob(b64), bytes = new Array(bin.length); for (var i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    var id = 'f' + Date.now(), kind = /^image\//.test(mime) ? 'Image' : 'Attachment';
    DEMO.fileData[id] = { mime: mime, bytes: bytes, name: name };
    DEMO.files.push({ id: id, name: name, type: mime, kb: Math.round(bytes.length / 1024), uploaded: Utilities.formatDate(new Date(), '', 'd MMM yyyy'), kind: kind });
    var d = demoData(); d.uploaded = { id: id, name: name, kind: kind }; return d;
  },
  apiCheckReplies: function () { var d = demoData(); d.repliesFound = 0; return d; },
  apiLeadAction: function (email, act) {
    DEMO.leads.forEach(function (l) {
      if (l.email !== email) return;
      if (act === 'send') { l.stage = /follow/i.test(l.sendLabel) ? 'Follow-up sent' : 'Next step sent'; l.sendLabel = /follow/i.test(l.sendLabel) ? '' : 'Send follow-up now'; }
      if (act === 'booked') { l.stage = 'Booked'; l.sendLabel = ''; }
      if (act === 'handled') l.stage = 'Handled';
      if (act === 'notInterested') { l.category = 'Not interested'; l.stage = 'Closed'; l.sendLabel = ''; }
      if (act === 'interested') { l.category = 'Interested'; l.stage = 'Next step sent'; l.sendLabel = 'Send follow-up now'; }
      if (act === 'question') { l.category = 'Question'; l.stage = 'Needs you'; l.sendLabel = ''; }
    });
    return demoData();
  },
  apiDeleteFile: function (id) { DEMO.files = DEMO.files.filter(function (f) { return f.id !== id; }); return demoData(); }
};
window.google = { script: { run: new Proxy({}, { get: function (t, k) {
  var ok = null, fail = null, o = {
    withSuccessHandler: function (f) { ok = f; return o; },
    withFailureHandler: function (f) { fail = f; return o; }
  };
  if (k in o) return o[k];
  return makeRunner()[k];
} }) } };
function makeRunner() {
  var ok = null, fail = null, o = {
    withSuccessHandler: function (f) { ok = f; return o; },
    withFailureHandler: function (f) { fail = f; return o; }
  };
  Object.keys(API).forEach(function (n) {
    o[n] = function () { var a = arguments; setTimeout(function () { try { var r = API[n].apply(null, a); ok && ok(r); } catch (e) { fail ? fail(e) : console.error(e); } }, 150); };
  });
  return o;
}
window.google.script.run = new Proxy({}, { get: function (t, k) { return makeRunner()[k]; } });
