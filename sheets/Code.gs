/**
 * Roamly ↔ Google Sheets sync backend.
 * Paste into Extensions → Apps Script of a Google Sheet, then Deploy → New deployment →
 * Web app, Execute as: Me, Who has access: Anyone. Copy the /exec URL into Roamly.
 *
 * Sheets it maintains:
 *   Trips     – one row per trip (id, name, destination, start, days, updated, rev, data…)
 *   Expenses  – readable copy of every trip's expenses
 *   Itinerary – readable copy of every trip's planned places, notes and checklists
 *   Settings  – B1 holds the trip PIN people type to log in (leave blank = no login needed)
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
function pin_() {
  const sh = sheet_('Settings', ['Trip PIN (people type this to log in)', '']);
  if (!sh.getRange(1, 2).getValue()) sh.getRange(1, 2).setValue('1234');
  return String(sh.getRange(1, 2).getValue()).trim();
}
const okPin_ = p => { const want = pin_(); return !want || String(p || '').trim() === want; };
const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function findRow_(sh, id) {
  const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (let i = 1; i < ids.length; i++) if (ids[i][0] === id) return i + 1;
  return 0;
}

function doGet(e) {
  if (e.parameter.login) return json_(okPin_(e.parameter.pin) ? { ok: true } : { ok: false, error: 'bad_pin' });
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
    const body = JSON.parse(e.postData.contents), t = body.trip, sh = trips_();
    if (!okPin_(body.pin)) return json_({ ok: false, error: 'bad_pin' });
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
    sheet_('Log', ['when', 'who', 'trip', 'rev']).appendRow([new Date(), body.who || '', t.name, rev]);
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
