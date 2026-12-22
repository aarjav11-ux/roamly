/**
 * Roamly ↔ Google Sheets sync backend.
 * Paste into Extensions → Apps Script of a Google Sheet, then Deploy → New deployment →
 * Web app, Execute as: Me, Who has access: Anyone. Copy the /exec URL into Roamly.
 *
 * Sheets it maintains:
 *   Trips     – one row per trip (id, name, destination, start, days, updated, rev, data…)
 *   Expenses  – readable copy of every trip's expenses
 *   Itinerary – readable copy of every trip's planned places, notes and checklists
 *   Settings  – B1: emails allowed to log in (comma-separated). Login is by a 6-digit code sent to that email.
 *   Log       – who saved what, and when
 */
const CHUNK = 45000; // a cell holds max 50,000 characters

function sheet_(name, header) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(header); sh.setFrozenRows(1); }
  return sh;
}
const trips_ = () => sheet_('Trips', ['id', 'name', 'destination', 'start', 'days', 'updated', 'rev', 'data']);
function settings_() { return sheet_('Settings', ['Emails allowed to log in (comma-separated)', '']); }
function allowed_(email) {
  const list = String(settings_().getRange(1, 2).getValue() || '').toLowerCase().split(/[,\s]+/).filter(Boolean);
  return list.includes(String(email || '').trim().toLowerCase());
}
// Sessions live 30 days in script properties: token -> {email, exp}
function session_(token) {
  if (!token) return null;
  const raw = PropertiesService.getScriptProperties().getProperty('s_' + token);
  if (!raw) return null;
  const s = JSON.parse(raw);
  if (s.exp < Date.now() || !allowed_(s.email)) return null;
  return s;
}
function requestCode_(email) {
  email = String(email || '').trim().toLowerCase();
  if (!allowed_(email)) return { ok: true };            // don't reveal who is allowed
  const c = CacheService.getScriptCache(), k = 'otp_' + email;
  if (c.get(k + '_sent')) return { ok: false, error: 'wait' };
  const code = String(Math.floor(100000 + Math.random() * 900000));
  c.put(k, JSON.stringify({ code, tries: 0 }), 600); c.put(k + '_sent', '1', 45);
  MailApp.sendEmail(email, 'Your Roamly login code: ' + code,
    'Your Roamly login code is ' + code + '.\n\nIt expires in 10 minutes. If you did not ask for it, ignore this email.');
  return { ok: true };
}
function verifyCode_(email, code) {
  email = String(email || '').trim().toLowerCase();
  const c = CacheService.getScriptCache(), k = 'otp_' + email, raw = c.get(k);
  if (!raw || !allowed_(email)) return { ok: false, error: 'expired' };
  const o = JSON.parse(raw);
  if (o.tries >= 5) { c.remove(k); return { ok: false, error: 'expired' }; }
  if (String(code).trim() !== o.code) { o.tries++; c.put(k, JSON.stringify(o), 600); return { ok: false, error: 'bad_code' }; }
  c.remove(k);
  const token = Utilities.getUuid() + Utilities.getUuid().slice(0, 8);
  PropertiesService.getScriptProperties().setProperty('s_' + token, JSON.stringify({ email, exp: Date.now() + 30 * 864e5 }));
  return { ok: true, token, email };
}
const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function findRow_(sh, id) {
  const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (let i = 1; i < ids.length; i++) if (ids[i][0] === id) return i + 1;
  return 0;
}

function doGet(e) {
  const p = e.parameter;
  if (p.otp === 'request') return json_(requestCode_(p.email));
  if (p.otp === 'verify') return json_(verifyCode_(p.email, p.code));
  if (p.resolve) {                                   // expand maps.app.goo.gl short links
    const u = String(p.resolve);
    if (!/^https:\/\/(maps\.app\.goo\.gl|goo\.gl\/maps|g\.co)\//.test(u)) return json_({ ok: false, error: 'not_maps' });
    let cur = u;
    for (let i = 0; i < 5; i++) {
      const r = UrlFetchApp.fetch(cur, { followRedirects: false, muteHttpExceptions: true });
      const loc = r.getHeaders()['Location'] || r.getHeaders()['location'];
      if (!loc) break; cur = loc;
      if (/google\.[a-z.]+\/maps/.test(cur)) break;
    }
    return json_({ ok: true, url: cur });
  }
  if (p.whoami) { const s = session_(p.token); return json_(s ? { ok: true, email: s.email } : { ok: false, error: 'bad_token' }); }
  const id = e.parameter.id;
  if (!id) return json_({ ok: true, service: 'roamly' });
  const sh = trips_(), r = findRow_(sh, id);
  if (!r) return json_({ ok: false, error: 'not_found' });
  const row = sh.getRange(r, 1, 1, sh.getLastColumn()).getValues()[0];
  if (e.parameter.since && +e.parameter.since >= +row[6]) return json_({ ok: true, rev: row[6], unchanged: true });
  return json_({ ok: true, rev: row[6], trip: JSON.parse(row.slice(7).join('')) });
}

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const body0 = JSON.parse(e.postData.contents);
    if (body0.inboxKey !== undefined) return json_(inboxAdd_(body0));
    const body = body0, t = body.trip, sh = trips_();
    const who = session_(body.token);
    if (!who) return json_({ ok: false, error: 'bad_token' });
    let r = findRow_(sh, t.id);
    const cur = r ? +sh.getRange(r, 7).getValue() : 0;
    if (body.base !== undefined && cur > body.base) {           // someone else saved first
      const row = sh.getRange(r, 1, 1, sh.getLastColumn()).getValues()[0];
      return json_({ ok: false, conflict: true, rev: cur, trip: JSON.parse(row.slice(7).join('')) });
    }
    const rev = cur + 1, data = JSON.stringify(t), parts = [];
    for (let i = 0; i < data.length; i += CHUNK) parts.push(data.slice(i, i + CHUNK));
    const values = [t.id, t.name, t.dest, t.start, t.days.length, new Date(), rev].concat(parts);
    if (!r) r = sh.getLastRow() + 1;
    sh.getRange(r, 8, 1, Math.max(1, sh.getLastColumn() - 7)).clearContent();
    sh.getRange(r, 1, 1, values.length).setValues([values]);
    writeReadable_(t);
    sheet_('Log', ['when', 'who', 'trip', 'rev']).appendRow([new Date(), who.email, t.name, rev]);
    return json_({ ok: true, rev });
  } finally { lock.releaseLock(); }
}

function replaceRows_(sh, tripId, rows) {
  const data = sh.getDataRange().getValues();
  for (let i = data.length - 1; i >= 1; i--) if (data[i][0] === tripId) sh.deleteRow(i + 1);
  if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function writeReadable_(t) {
  replaceRows_(sheet_('Expenses', ['trip id', 'trip', 'date', 'description', 'category', 'amount', 'currency', 'paid by', 'split between']), t.id,
    (t.expenses || []).map(x => [t.id, t.name, x.date, x.what, x.cat, +x.amt, t.currency, x.paidBy, (x.split || t.travelers).join(', ')]));
  const rows = [];
  t.days.forEach((d, i) => (d.items || []).forEach(it => rows.push([t.id, t.name, 'Day ' + (i + 1), it.type,
    it.name || it.title || it.text || '', it.time || '', it.note || (it.items || []).map(c => (c.done ? '☑ ' : '☐ ') + c.t).join('\n'), it.lat || '', it.lng || ''])));
  t.days.forEach((d, i) => Object.entries(d.meals || {}).forEach(([k, m]) => rows.push([t.id, t.name, 'Day ' + (i + 1), k,
    m.name, (d.mealTimes || {})[k] || '', m.cuisine + (m.hours ? ' · ' + m.hours : ''), m.lat, m.lng])));
  replaceRows_(sheet_('Itinerary', ['trip id', 'trip', 'day', 'type', 'name / text', 'time', 'notes / checklist', 'lat', 'lng']), t.id, rows);
}

// Run this once from the editor (Run ▶) to let the script send login-code emails.
function authorize() { MailApp.getRemainingDailyQuota(); UrlFetchApp.fetch('https://www.google.com', { muteHttpExceptions: true }); }

// ---------- Email inbox import (used by the overnight job) ----------
// Run setupInbox() once from the editor: it creates a secret key and logs it.
function setupInbox() {
  const key = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  PropertiesService.getScriptProperties().setProperty('INBOX_KEY', key);
  Logger.log('INBOX_KEY=' + key);
}
// body: { inboxKey, tripId, source:{msgId, subject}, res:[booking…], items:[{date:'YYYY-MM-DD', item:{…}}], notes:'' }
function inboxAdd_(b) {
  const want = PropertiesService.getScriptProperties().getProperty('INBOX_KEY');
  if (!want || b.inboxKey !== want) return { ok: false, error: 'bad_key' };
  const sh = trips_(), r = findRow_(sh, b.tripId);
  if (!r) return { ok: false, error: 'not_found' };
  const row = sh.getRange(r, 1, 1, sh.getLastColumn()).getValues()[0], t = JSON.parse(row.slice(7).join(''));
  if (b.list) return { ok: true, start: t.start, days: t.days.length, done: t.inboxDone || [], travelers: t.travelers,
    res: (t.res || []).map(x => ({ type: x.type, title: x.title, when: x.when, conf: x.conf })) };
  const src = b.source || {};
  t.inboxDone = t.inboxDone || [];
  if (src.msgId && t.inboxDone.indexOf(src.msgId) >= 0) return { ok: true, skipped: 'already_done' };
  const uid = () => Math.random().toString(36).slice(2, 9), tag = '📧 ' + (src.subject || 'email');
  let nRes = 0, nItems = 0;
  (b.res || []).forEach(x => { x.id = uid(); x.fromEmail = tag; t.res.push(x); nRes++; });
  const d0 = new Date(t.start + 'T00:00:00');
  (b.items || []).forEach(x => {
    const di = Math.round((new Date(x.date + 'T00:00:00') - d0) / 864e5);
    if (di < 0 || di >= t.days.length) return;
    const it = Object.assign({ id: uid(), type: 'place', note: '' }, x.item, { fromEmail: tag });
    t.days[di].items.push(it); nItems++;
  });
  if (src.msgId) t.inboxDone.push(src.msgId);
  (t.inboxLog = t.inboxLog || []).unshift({ when: new Date().toISOString(), subject: src.subject || '', res: nRes, items: nItems, notes: b.notes || '' });
  t.inboxLog = t.inboxLog.slice(0, 50);
  const rev = +row[6] + 1, data = JSON.stringify(t), parts = [];
  for (let i = 0; i < data.length; i += CHUNK) parts.push(data.slice(i, i + CHUNK));
  sh.getRange(r, 8, 1, Math.max(1, sh.getLastColumn() - 7)).clearContent();
  sh.getRange(r, 1, 1, 7 + parts.length).setValues([[t.id, t.name, t.dest, t.start, t.days.length, new Date(), rev].concat(parts)]);
  writeReadable_(t);
  sheet_('Log', ['when', 'who', 'trip', 'rev']).appendRow([new Date(), 'email import: ' + (src.subject || ''), t.name, rev]);
  return { ok: true, rev, res: nRes, items: nItems };
}
