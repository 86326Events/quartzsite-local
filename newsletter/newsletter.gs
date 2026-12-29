/* ============================================================
   TOWN NEWSLETTER
   Runs in your own Google account. Collects signups from the four town sites,
   confirms each address, builds a weekly issue from the site's own news and events,
   sends it to you to approve, then emails it to readers. Every email has an unsubscribe link.

   First time: choose "setup" in the menu at the top, press Run, and approve.
   Then: Deploy > New deployment > Web app > Execute as "Me", Who has access "Anyone".
   After any later edit: Deploy > Manage deployments > pencil > Version "New version".
   Do not make a second "New deployment", because that changes the web address.
   ============================================================ */

var SETTINGS = {
  owner: 'geicoflagstaff@gmail.com',      // previews, approvals and replies go here
  autoSend: false,                        // false: you approve each issue. true: sends by itself
  address: '1046 Willow Creek Road Ste 119, Prescott, AZ 86301',
  hour: 6,                                // Arizona time, hour of the day each issue is built
  skipGrim: true,                         // leaves out crime and tragedy headlines
  keepBack: 15                            // emails held back each day for confirmations and previews
};

/* day: 0 Sunday, 1 Monday, 2 Tuesday, 3 Wednesday, 4 Thursday, 5 Friday, 6 Saturday */
var TOWNS = {
  prescott:   { name: 'Prescott Local',   city: 'Prescott',   day: 2, color: '#0b3a33', url: 'https://86326events.github.io/Prescott-Local/' },
  cottonwood: { name: 'Cottonwood Local', city: 'Cottonwood', day: 3, color: '#17453b', url: 'https://86326events.github.io/cottonwood-local/' },
  tucson:     { name: 'Tucson Local',     city: 'Tucson',     day: 4, color: '#0f4a5c', url: 'https://86326events.github.io/tucson-local/' },
  quartzsite: { name: 'Quartzsite Local', city: 'Quartzsite', day: 5, color: '#4b2a66', url: 'https://86326events.github.io/quartzsite-local/' }
};

var GRIM = /\b(dead|dies|died|death|deadly|fatal|kill(ed|s|ing)?|murder|homicide|shoot(s|ing|ings)?|shot|gunshot|stabb\w+|suicide|assault\w*|rape|abuse|swat|overdose)\b/i;
var TZ = 'America/Phoenix', DAY = 864e5;
var SUBS = ['Email', 'Town', 'Status', 'Token', 'Signed up', 'Confirmation sent', 'Confirmed', 'Last issue'];
var ISSUES = ['Issue', 'Town', 'Date', 'Status', 'Token', 'Subject', 'Sent', 'Html', 'Text'];

/* ---------- run these from the menu ---------- */

function setup() {
  ownerOnly_();
  var p = props_(), id = p.getProperty('SHEET_ID'), book;
  if (!id) {
    book = SpreadsheetApp.create('Town newsletter list');
    p.setProperty('SHEET_ID', book.getId());
    var first = book.getSheets()[0]; first.setName('Readers'); head_(first, SUBS);
    head_(book.insertSheet('Issues'), ISSUES);
  } else book = SpreadsheetApp.openById(id);
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('work').timeBased().everyMinutes(15).create();
  MailApp.sendEmail(SETTINGS.owner, 'Your town newsletter is set up',
    'Your private reader list is here:\n' + book.getUrl() + '\n\nNext: Deploy > New deployment > Web app. Execute as "Me". Who has access: "Anyone". Copy the web app address and give it to Claude.');
  Logger.log('Done. Reader list: ' + book.getUrl());
}

/* Emails you a sample of all four newsletters. Nothing goes to readers. */
function sampleToMe() {
  ownerOnly_();
  Object.keys(TOWNS).forEach(function (k) {
    var i = compose_(k);
    if (i) send_(SETTINGS.owner, 'SAMPLE: ' + i.subject, i.html, i.text, k, webUrl_() || TOWNS[k].url);
  });
}

/* ---------- web address: signups, confirm, unsubscribe, approve ---------- */

function doPost(e) {
  saveUrl_();
  try {
    var d = JSON.parse(e.postData.contents), email = String(d.email || '').trim().toLowerCase(), town = String(d.town || '');
    if (d.website) return json_({ success: true });                       // filled in by robots only
    if (!TOWNS[town] || email.length > 120 || !/^[a-z0-9._%+\-]+@[a-z0-9.\-]+\.[a-z]{2,}$/.test(email)) return json_({ success: false, error: 'email' });
    signUp_(email, town);
    return json_({ success: true });
  } catch (err) { return json_({ success: false, error: 'busy' }); }
}

function signUp_(email, town) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var s = sheet_('Readers'), row = rows_(s).filter(function (r) { return r.v[0] === email && r.v[1] === town; })[0], now = new Date();
    if (!row) { s.appendRow([email, town, 'pending', Utilities.getUuid(), now, '', '', '']); }
    else if (row.v[2] === 'active') return;
    else {
      var last = row.v[5] ? new Date(row.v[5]).getTime() : 0;
      if (now.getTime() - last < DAY) return;                             // one confirmation a day per address
      s.getRange(row.n, 3).setValue('pending'); s.getRange(row.n, 6).setValue('');
    }
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  confirmations_();
}

function doGet(e) {
  saveUrl_();
  var a = e && e.parameter ? e.parameter : {}, t = String(a.t || '');
  if (a.a === 'confirm') { var r = reader_(t); return r ? page_(TOWNS[r.v[1]].name, 'Confirm your free weekly newsletter for ' + TOWNS[r.v[1]].city + '.', [['confirm', 'Yes, sign me up']], t) : gone_(); }
  if (a.a === 'stop') { var u = reader_(t); return u ? page_(TOWNS[u.v[1]].name, 'Stop getting this newsletter?', [['stop', 'Unsubscribe me']], t) : gone_(); }
  if (a.a === 'review') {
    var i = issue_(t); if (!i) return gone_();
    if (i.v[3] !== 'waiting') return page_(i.v[5], 'This issue is already marked "' + i.v[3] + '".', [], t);
    return page_(i.v[5], 'Send this issue to ' + readersFor_(i.v[1]).length + ' confirmed readers?', [['send', 'Send it'], ['skip', 'Skip this week']], t);
  }
  return page_('Town newsletter', 'This is running.', [], '');
}

/* Buttons on those pages call this. It only acts on a valid private token. */
function act(what, t) {
  t = String(t || '');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (what === 'confirm' || what === 'stop') {
      var r = reader_(t); if (!r) return 'That link is no longer valid.';
      var s = sheet_('Readers');
      if (what === 'stop') { s.getRange(r.n, 3).setValue('unsubscribed'); return 'Done. You won’t get any more of these emails.'; }
      s.getRange(r.n, 3).setValue('active'); s.getRange(r.n, 7).setValue(new Date());
      return 'You’re in! Your first issue arrives on ' + ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'][TOWNS[r.v[1]].day] + '.';
    }
    if (what === 'send' || what === 'skip') {
      var i = issue_(t); if (!i || i.v[3] !== 'waiting') return 'This issue was already handled.';
      sheet_('Issues').getRange(i.n, 4).setValue(what === 'send' ? 'approved' : 'skipped');
      return what === 'send' ? 'Approved. It starts going out within about 15 minutes.' : 'Skipped. Nothing will be sent this week.';
    }
    return 'Nothing to do.';
  } finally { lock.releaseLock(); }
}

/* ---------- runs by itself every 15 minutes ---------- */

function work() {
  var p = props_(), busy = +p.getProperty('BUSY') || 0;
  if (Date.now() - busy < 6 * 60000) return;
  p.setProperty('BUSY', String(Date.now()));
  try { confirmations_(); buildDue_(); deliver_(); } finally { p.deleteProperty('BUSY'); }
}

function confirmations_() {
  var url = webUrl_(); if (!url) return;
  var lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return;
  try {
    var s = sheet_('Readers'), sent = 0;
    rows_(s).forEach(function (r) {
      if (r.v[2] !== 'pending' || r.v[5] || sent >= 20 || MailApp.getRemainingDailyQuota() < 3) return;
      var T = TOWNS[r.v[1]]; if (!T) return;
      s.getRange(r.n, 6).setValue(new Date()); sent++;
      var link = url + '?a=confirm&t=' + r.v[3];
      try {
        MailApp.sendEmail({ to: r.v[0], subject: 'Confirm your ' + T.name + ' newsletter', name: T.name, replyTo: SETTINGS.owner,
          body: 'Someone, hopefully you, signed up for the free weekly ' + T.name + ' newsletter.\n\nConfirm here:\n' + link + '\n\nIf it wasn’t you, ignore this and you won’t hear from us again.\n\n' + T.name + '\n' + SETTINGS.address,
          htmlBody: wrap_(T, '<h1 style="font-size:24px;margin:0 0 12px">One quick tap</h1><p>Confirm that you’d like the free weekly newsletter for ' + T.city + '.</p><p style="margin:24px 0">' + button_(T, link, 'Confirm my email') + '</p><p style="color:#555">If you didn’t sign up, ignore this and you won’t hear from us again.</p>', '') });
      } catch (err) { s.getRange(r.n, 3).setValue('bad address'); }
    });
  } finally { lock.releaseLock(); }
}

function buildDue_() {
  if (!webUrl_()) return;
  var now = new Date(), date = Utilities.formatDate(now, TZ, 'yyyy-MM-dd'), hour = +Utilities.formatDate(now, TZ, 'H'), wd = new Date(date + 'T12:00:00Z').getUTCDay();
  if (hour < SETTINGS.hour) return;
  var s = sheet_('Issues'), have = rows_(s).map(function (r) { return r.v[0]; });
  Object.keys(TOWNS).forEach(function (k) {
    var id = k + ' ' + date; if (TOWNS[k].day !== wd || have.indexOf(id) > -1) return;
    if (!readersFor_(k).length) return;                                   // nobody signed up yet
    var i = compose_(k); if (!i) return;                                  // site data did not load: tries again in 15 minutes
    var token = Utilities.getUuid();
    s.appendRow([id, k, "'" + date, SETTINGS.autoSend ? 'approved' : 'waiting', token, i.subject, 0, i.html, i.text]);
    if (!SETTINGS.autoSend) {
      var link = webUrl_() + '?a=review&t=' + token, bar = '<p style="background:#fff3c4;padding:16px;font:16px Arial"><b>Preview.</b> Nothing has gone out yet.<br><br>' + button_(TOWNS[k], link, 'Review and send') + '</p>';
      MailApp.sendEmail({ to: SETTINGS.owner, subject: 'OK to send? ' + i.subject, name: TOWNS[k].name, body: 'Review and send: ' + link + '\n\n' + i.text, htmlBody: bar + i.html.split('{{STOP}}').join('#') });
    }
  });
}

function deliver_() {
  var url = webUrl_(), s = sheet_('Issues'), R = sheet_('Readers'), t0 = Date.now(); if (!url) return;
  rows_(s).forEach(function (i) {
    if (i.v[3] === 'waiting' && age_(i.v[0]) > 5) { s.getRange(i.n, 4).setValue('expired'); return; }
    if (i.v[3] !== 'approved') return;
    var left = readersFor_(i.v[1]).filter(function (r) { return r.v[7] !== i.v[0]; }), n = +i.v[6] || 0;
    for (var x = 0; x < left.length; x++) {
      if (Date.now() - t0 > 4 * 60000 || MailApp.getRemainingDailyQuota() <= SETTINGS.keepBack) { s.getRange(i.n, 7).setValue(n); return; }
      var r = reader_(left[x].v[3]); if (!r || r.v[2] !== 'active') continue;     // left the list a moment ago
      R.getRange(r.n, 8).setValue(i.v[0]); SpreadsheetApp.flush();                // marked first, so nobody gets it twice
      try { send_(r.v[0], i.v[5], i.v[7], i.v[8], i.v[1], url + '?a=stop&t=' + r.v[3]); n++; } catch (err) { R.getRange(r.n, 3).setValue('bad address'); }
    }
    s.getRange(i.n, 7).setValue(n); s.getRange(i.n, 4).setValue('sent');
  });
}

function send_(to, subject, html, text, town, stop) {
  MailApp.sendEmail({ to: to, subject: subject, name: TOWNS[town].name, replyTo: SETTINGS.owner, htmlBody: html.split('{{STOP}}').join(stop), body: text.split('{{STOP}}').join(stop) });
}

/* ---------- writes the issue from the site's own data ---------- */

function compose_(k) {
  var T = TOWNS[k], news = data_(T, 'news'), events = data_(T, 'events'), wx = data_(T, 'weather');
  if (!Array.isArray(news) || !Array.isArray(events)) return null;
  var now = new Date(), today = Utilities.formatDate(now, TZ, 'yyyy-MM-dd'), end = iso_(+new Date(today + 'T12:00:00Z') + 8 * DAY);
  var far = iso_(+new Date(today + 'T12:00:00Z') + 45 * DAY), seen = {}, extra = 0, soon = [], on = [], later = [];
  events.slice().sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; }).forEach(function (e) {
    var key = String(e.title).toLowerCase(); if (!e.title || !e.date || seen[key] || /closures/i.test(e.category || '') || /offices? closed/i.test(key)) return;
    var small = /library|government/i.test((e.category || '') + ' ' + (e.source || ''));
    if (e.date >= today && e.date <= end) {
      if (small && ++extra > 4) return;                                     // keep room for the fun things
      seen[key] = 1; soon.push(e);
    } else if (e.date < today && (e.end_date || '') >= today) { seen[key] = 1; on.push(e); }
    else if (e.date > end && e.date <= far && !small) { seen[key] = 1; later.push(e); }
  });
  soon = soon.slice(0, 9); on = on.slice(0, 4); later = later.slice(0, 4);
  var cut = new Date(now.getTime() - 14 * DAY).toISOString(), titles = {};
  var fresh = news.filter(function (n) { var t = String(n.title).toLowerCase(); if (!n.title || !web_(n.url) || titles[t] || (SETTINGS.skipGrim && GRIM.test(t))) return false; titles[t] = 1; return true; })
    .sort(function (a, b) { return String(b.published || '').localeCompare(String(a.published || '')); });
  var pick = fresh.filter(function (n) { return String(n.published || '') >= cut; }).slice(0, 6);
  if (!soon.length && !on.length && !later.length && !pick.length) return null;
  var when = nice_(today, 'MMMM d'), lead = soon.filter(function (e) { return !/library|government/i.test((e.category || '') + ' ' + (e.source || '')); })[0] || on[0] || later[0], subject = T.city + ' this week: ' + (lead ? short_(lead.title, 52) : 'events, news and weather');
  var h = '<p style="margin:0 0 6px;color:#555">' + nice_(today, 'EEEE, MMMM d') + '</p><h1 style="font-size:26px;line-height:1.2;margin:0 0 14px">This week in ' + T.city + '</h1>', x = 'THIS WEEK IN ' + T.city.toUpperCase() + '\n' + nice_(today, 'EEEE, MMMM d') + '\n';
  var p = wx && wx.periods ? wx.periods.slice(0, 3) : [];
  if (p.length) {
    var w = p.map(function (q) { return q.name + ': ' + q.temp + '°, ' + String(q.short || '').toLowerCase(); }).join('. ') + '.';
    h += '<p style="background:#f1f4f3;padding:12px 14px;border-radius:8px"><b>Weather.</b> ' + esc_(w) + '</p>'; x += '\nWeather. ' + w + '\n';
  }
  var ev = function (list, title, live) {
    if (!list.length) return;
    h += h2_(T, title); x += '\n' + title.toUpperCase() + '\n';
    list.forEach(function (e) {
      var d = live ? 'Through ' + nice_(e.end_date, 'MMMM d') : nice_(e.date, 'EEE, MMM d') + (e.end_date && e.end_date > e.date ? ' to ' + nice_(e.end_date, 'MMM d') : ''), more = [/^12:00 AM$/.test(e.time || '') ? '' : e.time, String(e.location || '').replace(/^[\s\-]+/, '').replace(/, US$/, '')].filter(Boolean).join(', ');
      h += '<p style="margin:0 0 14px"><b style="color:' + T.color + '">' + esc_(d) + '</b><br>' + a_(e.url, e.title) + (more ? '<br><span style="color:#555">' + esc_(more) + '</span>' : '') + '</p>';
      x += '- ' + d + ': ' + e.title + (more ? ' (' + more + ')' : '') + (web_(e.url) ? '\n  ' + e.url : '') + '\n';
    });
  };
  ev(soon, 'Coming up', false); ev(on, 'Going on now', true); ev(later, 'Mark your calendar', false);
  if (pick.length) {
    h += h2_(T, 'In the news'); x += '\nIN THE NEWS\n';
    pick.forEach(function (n) {
      h += '<p style="margin:0 0 14px">' + a_(n.url, n.title) + '<br><span style="color:#555">' + esc_(n.source || '') + (n.published ? ', ' + nice_(String(n.published).slice(0, 10), 'MMM d') : '') + '</span></p>';
      x += '- ' + n.title + ' (' + (n.source || '') + ')\n  ' + n.url + '\n';
    });
  }
  h += '<p style="margin:26px 0">' + button_(T, T.url + '#events', 'See everything on the site') + '</p><p>Know of an event we’re missing? <a href="' + T.url + '#submit" style="color:' + T.color + '">Tell us about it</a>. Times and dates can change, so check the link before you go.</p>';
  x += '\nMore events: ' + T.url + '\nTimes and dates can change, so check the link before you go.\n';
  x += '\n--\n' + T.name + ', ' + SETTINGS.address + '\nYou signed up at ' + T.url + '\nUnsubscribe: {{STOP}}\n';
  return { subject: subject, text: x, html: wrap_(T, h, '<br>You’re getting this because you signed up at <a href="' + T.url + '" style="color:#555">' + T.name + '</a>.<br><a href="{{STOP}}" style="color:#555">Unsubscribe</a>') };
}

/* ---------- small helpers ---------- */

function data_(T, name) { try { var r = UrlFetchApp.fetch(T.url + 'data/' + name + '.json?v=' + Date.now(), { muteHttpExceptions: true }); return r.getResponseCode() === 200 ? JSON.parse(r.getContentText()) : null; } catch (e) { return null; } }
function props_() { return PropertiesService.getScriptProperties(); }
function saveUrl_() { try { var u = ScriptApp.getService().getUrl(); if (/\/exec$/.test(u)) props_().setProperty('WEB_URL', u); } catch (e) {} }
function webUrl_() { return props_().getProperty('WEB_URL'); }
function ownerOnly_() { if (Session.getActiveUser().getEmail().toLowerCase() !== Session.getEffectiveUser().getEmail().toLowerCase()) throw new Error('Owner only'); }
function sheet_(n) { return SpreadsheetApp.openById(props_().getProperty('SHEET_ID')).getSheetByName(n); }
function head_(s, cols) { s.appendRow(cols); s.setFrozenRows(1); s.getRange(1, 1, 1, cols.length).setFontWeight('bold'); }
function rows_(s) { var n = s.getLastRow(); return n < 2 ? [] : s.getRange(2, 1, n - 1, s.getLastColumn()).getValues().map(function (v, i) { return { n: i + 2, v: v }; }); }
function find_(sheet, col, t) { return t.length < 30 ? null : rows_(sheet_(sheet)).filter(function (r) { return r.v[col] === t; })[0] || null; }
function reader_(t) { var r = find_('Readers', 3, t); return r && TOWNS[r.v[1]] ? r : null; }
function issue_(t) { return find_('Issues', 4, t); }
function readersFor_(k) { return rows_(sheet_('Readers')).filter(function (r) { return r.v[1] === k && r.v[2] === 'active'; }); }
function age_(id) { return (Date.now() - new Date(String(id).split(' ')[1] + 'T12:00:00Z').getTime()) / DAY; }
function iso_(ms) { return new Date(ms).toISOString().slice(0, 10); }
function nice_(d, f) { return Utilities.formatDate(new Date(d + 'T19:00:00Z'), TZ, f); }
function short_(s, n) { s = String(s); return s.length <= n ? s : s.slice(0, n).replace(/\s+\S*$/, '') + '…'; }
function web_(u) { return /^https?:\/\/[^\s"'<>]+$/i.test(u || ''); }
function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return '&#' + c.charCodeAt(0) + ';'; }); }
function a_(u, t) { return web_(u) ? '<a href="' + esc_(u) + '" style="color:#111;font-weight:bold">' + esc_(t) + '</a>' : '<b>' + esc_(t) + '</b>'; }
function h2_(T, t) { return '<h2 style="font-size:20px;margin:28px 0 12px;padding-bottom:6px;border-bottom:3px solid ' + T.color + '">' + t + '</h2>'; }
function button_(T, u, t) { return '<a href="' + u + '" style="display:inline-block;background:' + T.color + ';color:#fff;padding:13px 22px;border-radius:8px;text-decoration:none;font-weight:bold">' + t + '</a>'; }
function wrap_(T, body, foot) { return '<div style="background:#eceff1;padding:16px 8px"><div style="max-width:600px;margin:0 auto;background:#fff;border-radius:12px;overflow:hidden;font:16px/1.55 Arial,Helvetica,sans-serif;color:#1b1b1b"><div style="background:' + T.color + ';color:#fff;padding:18px 24px;font-size:20px;font-weight:bold">' + T.name + '</div><div style="padding:24px">' + body + '</div><div style="padding:18px 24px;background:#f6f7f8;color:#555;font-size:13px">' + T.name + '<br>' + SETTINGS.address + foot + '</div></div></div>'; }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function gone_() { return page_('Town newsletter', 'That link is no longer valid.', [], ''); }
function page_(title, msg, buttons, t) {
  var b = buttons.map(function (x, i) { return '<button onclick="go(\'' + x[0] + '\')"' + (i ? ' class="b"' : '') + '>' + esc_(x[1]) + '</button>'; }).join(' ');
  return HtmlService.createHtmlOutput('<style>body{font:18px/1.5 Arial,sans-serif;margin:0;padding:40px 20px;text-align:center;color:#1b1b1b}h1{font-size:26px;line-height:1.2}button{font:bold 18px Arial;padding:14px 24px;border:0;border-radius:8px;background:#0b3a33;color:#fff;margin:8px}button.b{background:#e4e7e9;color:#1b1b1b}</style><h1>' + esc_(title) + '</h1><p id="m">' + esc_(msg) + '</p><div id="b">' + b + '</div><script>function go(w){document.getElementById("b").style.display="none";var m=document.getElementById("m");m.textContent="One moment…";google.script.run.withSuccessHandler(function(r){m.textContent=r}).withFailureHandler(function(){m.textContent="That didn’t work. Please try again in a minute.";document.getElementById("b").style.display=""}).act(w,' + JSON.stringify(/^[a-f0-9\-]*$/i.test(t) ? t : '') + ')}</script>')
    .setTitle(title).addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
