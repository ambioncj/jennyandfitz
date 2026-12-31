/**
 * Jenny & Fitz save the date: puts replies from the website into this sheet and sends the emails.
 * First time: open the "Save the date" menu in the sheet and choose "Turn on emails".
 * @OnlyCurrentDoc
 */
const SITE = 'https://jennyandfitz.com/';
const FROM = 'Jenny & Fitz';
const COL = { received: 1, reply: 2, name: 3, plus: 4, people: 5, email: 6, address: 7, note: 8, table: 9, key: 10, sent: 11 };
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
    // the table number (column I) belongs to the couple, so it is never touched
    sh.getRange(row, 1, 1, 8).setValues([[
      new Date(), r.going ? 'Going' : "Can't go", safe(r.name), r.going ? safe(r.plus) : '',
      '=IF(B' + row + '="Going",IF(D' + row + '="",1,2),0)',
      r.going ? safe(r.email) : '', r.going ? safe(r.address) : '', safe(r.note)
    ]]);
    sh.getRange(row, COL.key).setValue("'" + r.key);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }

  // the reply is saved by now, so an email problem must not tell the guest it failed
  try {
    const cell = tab('Replies').getRange(row, COL.sent), stamp = String(cell.getValue());
    if (r.going && !stamp && MailApp.getRemainingDailyQuota() > KEEP_BACK) {
      sendGuest(r.email, r);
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
  sendGuest(me(), { name: 'Sample Guest', plus: '' });
  SpreadsheetApp.getUi().alert('Sent to ' + me());
}

function sendGuest(to, r) {
  const cal = 'https://calendar.google.com/calendar/render?action=TEMPLATE&text=' + encodeURIComponent('Jenny & Fitzpatrick’s wedding')
    + '&dates=20270807T140000/20270807T220000&ctz=America/Los_Angeles&location=' + encodeURIComponent('Snohomish, WA');
  const who = r.name.split(/\s+/)[0], pair = r.plus ? 'You and ' + r.plus + ' are' : 'You’re';
  const text = 'Hi ' + who + ',\n\n' + pair + ' on the list for our wedding! Save the date: Saturday, August 7, 2027, 2pm to 10pm in Snohomish, WA.\n\n'
    + 'Your official invite with all the details is coming between the end of March and mid April.\n\nAdd it to your calendar: ' + cal
    + '\n\nPlans changed? Just reply to this email.\n\nLove,\nJenny & Fitz';
  const html = '<div style="background:#9fb6dc;padding:28px 12px"><div style="max-width:480px;margin:auto;background:#fffaf1;border-radius:4px;padding:36px 30px;color:#263257;font:17px/1.6 Georgia,serif">'
    + '<p style="margin:0;font-size:15px">Save the date</p><h1 style="margin:4px 0 6px;font:italic 38px/1.1 Georgia,serif;color:#41539a">Jenny &amp; Fitzpatrick</h1>'
    + '<p style="margin:0 0 20px;padding-bottom:20px;border-bottom:2px dashed #a9b8dc">Saturday, August 7, 2027<br>2pm to 10pm, Snohomish, WA</p>'
    + '<p>Hi ' + esc(who) + ',</p><p>' + esc(pair) + ' on the list! Your official invite with all the details is coming between the end of March and mid April.</p>'
    + '<p style="margin:26px 0"><a href="' + esc(cal) + '" style="background:#41539a;color:#ffffff;text-decoration:none;padding:13px 22px;border-radius:3px;display:inline-block">Add to Google Calendar</a></p>'
    + '<p>Plans changed? Just reply to this email.</p><p style="margin-bottom:0">Love,<br>Jenny &amp; Fitz</p></div></div>';
  MailApp.sendEmail({ to: to, name: FROM, subject: 'You’re on the list! Save the date: August 7, 2027', body: text, htmlBody: html });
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
function line(r) { return (r.going ? 'Going: ' : "Can't go: ") + r.name + (r.going && r.plus ? ' + ' + r.plus : '') + (r.note ? '\n   "' + r.note + '"' : ''); }
function clean(s, n) { return String(s == null ? '' : s).replace(/[\u0000-\u001f\u007f]+/g, ' ').trim().slice(0, n); }
function safe(s) { return /^[=+\-@']/.test(s) || /^[\d\/.:,\s$%-]+$/.test(s) && s ? "'" + s : s; } // text stays text, never a formula or a date
function isEmail(s) { return /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(s); }
function esc(s) { return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]); }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
