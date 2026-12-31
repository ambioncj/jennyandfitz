/**
 * Jenny & Fitz save the date: puts replies from the website into this sheet and sends the emails.
 * First time: open the "Save the date" menu in the sheet and choose "Turn on emails".
 * @OnlyCurrentDoc
 */
const SITE = 'https://jennyandfitz.com/';
const FROM = 'Jenny & Fitz';
const COL = { received: 1, reply: 2, name: 3, plus: 4, people: 5, email: 6, address: 7, note: 8, plusOk: 9, table: 10, key: 11, sent: 12 };
const MAX_ROWS = 600;      // stops a bot from filling the sheet
const KEEP_BACK = 10;      // emails held back each day for the couple's own summary

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Save the date')
    .addItem('Turn on emails', 'turnOn')
    .addItem('Send me a sample email', 'sample')
    .addToUi();
}

function doGet() { return out({ ok: true, open: isOpen() }); }

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false }); }
  const r = {
    going: d.status === 'yes', valid: d.status === 'yes' || d.status === 'no',
    name: clean(d.name, 60), plus: clean(d.plus, 60), email: clean(d.email, 120),
    address: clean(d.addr, 200), note: clean(d.note, 300), key: String(d.key || '').replace(/[^a-z0-9]/gi, '').slice(0, 40)
  };
  if (!r.valid || !r.name || r.key.length < 16) return out({ ok: false });
  if (r.going && !isEmail(r.email)) return out({ ok: false });
  if (!isOpen()) return out({ ok: false, closed: true });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return out({ ok: false });
  let row, first;
  try {
    const sh = tab('Replies');
    row = findRow(sh, r);
    first = !row;
    if (first) {
      row = Math.max(sh.getLastRow(), 1) + 1;
      if (row > MAX_ROWS) return out({ ok: false });
      if (row > sh.getMaxRows()) sh.insertRowAfter(sh.getMaxRows());
    }
    // columns I and J (plus one approved, table) belong to the couple. a different plus one needs a new yes
    if (!first && String(sh.getRange(row, COL.plus).getValue()).trim() !== (r.going ? r.plus : '')) sh.getRange(row, COL.plusOk).setValue('');
    sh.getRange(row, 1, 1, 8).setValues([[
      new Date(), r.going ? 'Going' : "Can't go", safe(r.name), r.going ? safe(r.plus) : '',
      '=IF(B' + row + '="Going",IF(OR(D' + row + '="",I' + row + '="no"),1,2),0)',
      r.going ? safe(r.email) : '', r.going ? safe(r.address) : '', safe(r.note)
    ]]);
    sh.getRange(row, COL.key).setValue("'" + r.key);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }

  // the reply is saved by now, so an email problem must not tell the guest it failed
  try {
    const cell = tab('Replies').getRange(row, COL.sent), stamp = String(cell.getValue());
    if (r.going && !stamp && MailApp.getRemainingDailyQuota() > KEEP_BACK) {
      // the couple get a hidden copy. if many replies land in one day, guests' emails come first
      const copy = setting('Copy us on confirmations') !== 'no' && MailApp.getRemainingDailyQuota() > 40;
      sendGuest(r.email, r, copy ? me() : '');
      cell.setValue('yes');
    }
    if (setting('Email us replies') === 'every reply' && MailApp.getRemainingDailyQuota() > 0) {
      MailApp.sendEmail({ to: me(), name: FROM, subject: (r.going ? 'Going: ' : "Can't go: ") + r.name + (first ? '' : ' (changed)'), body: line(r) + '\n\n' + SpreadsheetApp.getActive().getUrl() });
    }
  } catch (err) { console.error(err); }
  return out({ ok: true });
}

/** one summary a day, only when there is something new */
function daily() {
  if (setting('Email us replies') !== 'daily') return;
  const props = PropertiesService.getDocumentProperties();
  const since = Number(props.getProperty('last') || 0), now = Date.now(), sh = tab('Replies');
  const rows = sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues();
  const fresh = rows.filter(v => v[0] instanceof Date && v[0].getTime() > since && v[0].getTime() <= now && v[2]);
  if (fresh.length) {
    const coming = rows.reduce((n, v) => n + (Number(v[4]) || 0), 0), total = Number(setting('Total spots')) || 0;
    const body = fresh.map(v => line({ going: v[1] === 'Going', name: v[2], plus: v[3], note: v[7] })).join('\n')
      + '\n\nPeople coming so far: ' + coming + (total ? ' of ' + total : '') + '\n' + SpreadsheetApp.getActive().getUrl();
    MailApp.sendEmail({ to: me(), name: FROM, subject: fresh.length + (fresh.length === 1 ? ' new reply' : ' new replies') + ' to your save the date', body: body });
  }
  props.setProperty('last', String(now));
}

function turnOn() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'daily') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('daily').timeBased().everyDays(1).atHour(10).inTimezone('America/Los_Angeles').create();
  PropertiesService.getDocumentProperties().setProperty('last', String(Date.now()));
  SpreadsheetApp.getUi().alert('Emails are on. New replies come to ' + me() + ' around 10am each day.');
}

function sample() {
  sendGuest(me(), { name: 'Sample Guest', plus: 'Their Person', address: '123 Main St, Snohomish, WA 98290' });
  SpreadsheetApp.getUi().alert('Sent to ' + me());
}

function sendGuest(to, r, bcc) {
  const google = 'https://calendar.google.com/calendar/render?action=TEMPLATE&text=' + encodeURIComponent('Jenny & Fitzpatrick’s wedding')
    + '&dates=20270807T140000/20270807T220000&ctz=America/Los_Angeles&location=' + encodeURIComponent('Snohomish, WA') + '&details=' + encodeURIComponent('Details and replies: ' + SITE);
  const file = SITE + 'jenny-and-fitz.ics';
  const who = r.name.split(/\s+/)[0], pending = r.plus ? r.plus + ' (we’ll confirm)' : '';
  const place = r.address && !/:\/\/|www\.|\.(com|net|org|io|co)\b/i.test(r.address) ? r.address : ''; // an address, never a link
  const hello = 'We’re so happy you can come. Thank you for saving our day.' + (r.plus ? ' We’ll let you know about your plus one soon.' : '');
  const next = 'Your official invite, with all the details, is coming between the end of March and mid April.';
  const fix = 'If anything looks off or your plans change, just reply to this email.';
  const text = 'Hi ' + who + ',\n\n' + hello + '\n\nSaturday, August 7, 2027\n2pm to 10pm, Snohomish, WA\n\nComing: ' + r.name + (pending ? '\nPlus one: ' + pending : '')
    + (place ? '\nMailing your invite to: ' + place : '') + '\n\n' + next + '\n\nAdd it to Google Calendar: ' + google + '\nApple or Outlook: ' + file
    + '\n\n' + fix + '\n\nWith love,\nJenny & Fitz\n' + SITE;
  const row = (k, v) => '<tr><td style="padding:3px 16px 3px 0;color:#5a6690;vertical-align:top;white-space:nowrap">' + k + '</td><td style="padding:3px 0">' + esc(v) + '</td></tr>';
  const button = (url, label) => '<a href="' + esc(url) + '" style="color:#41539a;border:2px solid #41539a;font-weight:bold;text-decoration:none;padding:11px 19px;border-radius:3px;display:inline-block;margin:0 8px 10px 0">' + label + '</a>';
  const html = '<div style="background:#9fb6dc;padding:28px 12px"><div style="max-width:520px;margin:auto;background:#fffaf1;border-radius:4px;overflow:hidden;color:#263257;font:17px/1.6 Georgia,serif">'
    + '<img src="' + SITE + 'email.jpg" width="520" alt="Jenny and Fitz smiling on the beach" style="display:block;width:100%;height:auto;border:0">'
    + '<div style="padding:30px 30px 34px"><h1 style="margin:0 0 18px;font:italic 36px/1.15 Georgia,serif;color:#41539a">You’re on the list!</h1>'
    + '<p style="margin:0 0 16px">Hi ' + esc(who) + ',</p><p style="margin:0 0 22px">' + esc(hello) + '</p>'
    + '<div style="border-top:2px dashed #a9b8dc;border-bottom:2px dashed #a9b8dc;padding:18px 0;margin:0 0 22px"><p style="margin:0 0 12px;font-size:20px;line-height:1.4">Saturday, August 7, 2027<br>2pm to 10pm, Snohomish, WA</p>'
    + '<table role="presentation" cellpadding="0" cellspacing="0" style="font:16px/1.5 Georgia,serif;color:#263257">' + row('Coming', r.name) + (pending ? row('Plus one', pending) : '') + (place ? row('Invite goes to', place) : '') + '</table></div>'
    + '<p style="margin:0 0 10px">Add it to your calendar:</p>' + button(google, 'Google Calendar') + button(file, 'Apple or Outlook')
    + '<p style="margin:12px 0 16px">' + next + '</p><p style="margin:0 0 22px">' + fix + '</p>'
    + '<p style="margin:0">With love,</p><p style="margin:0;font:italic 30px/1.3 Georgia,serif;color:#41539a">Jenny &amp; Fitz</p></div></div></div>';
  const mail = { to: to, name: FROM, subject: 'You’re on the list! Save the date: August 7, 2027', body: text, htmlBody: html };
  if (bcc) mail.bcc = bcc;
  MailApp.sendEmail(mail);
}

function findRow(sh, r) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return 0;
  const v = sh.getRange(2, 1, n, COL.key).getDisplayValues(), low = s => String(s).trim().toLowerCase();
  let i = v.findIndex(x => x[COL.key - 1] === r.key);
  if (i < 0 && r.email) i = v.findIndex(x => low(x[COL.email - 1]) === low(r.email) && low(x[COL.name - 1]) === low(r.name));
  return i < 0 ? 0 : i + 2;
}
function setting(name) {
  const v = tab('Settings').getRange('A2:B20').getDisplayValues().find(x => x[0].trim() === name);
  return v ? v[1].trim() : '';
}
function isOpen() { return setting('Taking replies').toLowerCase() !== 'no'; }
function tab(n) { return SpreadsheetApp.getActive().getSheetByName(n); }
function me() { return Session.getEffectiveUser().getEmail(); }
function line(r) { return (r.going ? 'Going: ' : "Can't go: ") + r.name + (r.going && r.plus ? ' + plus one ' + r.plus + ' (needs your OK)' : '') + (r.note ? '\n   "' + r.note + '"' : ''); }
function clean(s, n) { return String(s == null ? '' : s).replace(/[\u0000-\u001f\u007f]+/g, ' ').trim().slice(0, n); }
function safe(s) { return /^[=+\-@']/.test(s) || /^[\d\/.:,\s$%-]+$/.test(s) && s ? "'" + s : s; } // text stays text, never a formula or a date
function isEmail(s) { return /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(s); }
function esc(s) { return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]); }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
