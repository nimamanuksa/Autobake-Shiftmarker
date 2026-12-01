/** Autobake Shiftmark v2 – Apps Script backend (no photos; shift + travel logging) */
const HEADERS = ['Timestamp','Employee Name','Entry Type','Action (In/Out)','Travel Mode','Route / Note','GPS Coordinates','Google Maps Link'];
const P = () => PropertiesService.getScriptProperties();
const TZ = () => Session.getScriptTimeZone();

function doGet() { return ContentService.createTextOutput('Autobake Shiftmark backend is running.'); }

function doPost(e) {
  try {
    const r = JSON.parse(e.postData.contents), a = r.action;
    if (a === 'roster') return out(publicRoster());
    if (a === 'empLogin') { findEmp(r); return out({}); }
    if (a === 'submit') return out(submit(r));
    auth(r.pin);
    switch (a) {
      case 'adminLogin': return out({});
      case 'testConnection': { const sh = sheet(); return out({ sheet: sh.getParent().getName() + ' / ' + sh.getName() }); }
      case 'adminRoster': return out({ employees: getRoster() });
      case 'saveRoster': return out(saveRoster(r.employees));
      case 'recent': return out({ rows: recent() });
      case 'getConfig': return out({ sheetId: P().getProperty('SHEET_ID') || '' });
      case 'saveConfig': return out(saveConfig(r));
      case 'changePin':
        if (!/^\d{4,8}$/.test(String(r.newPin || ''))) throw new Error('PIN must be 4-8 digits.');
        P().setProperty('ADMIN_PIN', String(r.newPin)); return out({});
    }
    throw new Error('Unknown action');
  } catch (err) { return out({ ok: false, error: String(err.message || err) }); }
}

function out(o) { if (o.ok === undefined) o.ok = true; return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function auth(pin) { if (String(pin) !== (P().getProperty('ADMIN_PIN') || '1234')) throw new Error('Incorrect admin PIN.'); }
function getRoster() { return JSON.parse(P().getProperty('ROSTER') || '[]'); }
function publicRoster() { return { employees: getRoster().filter(e => e.active).map(e => ({ name: e.name, hasPin: !!e.pin })) }; }
function saveRoster(list) {
  const seen = {}, clean = list.map(x => ({ name: String(x.name).trim(), pin: String(x.pin || '').trim(), active: !!x.active })).filter(x => x.name);
  clean.forEach(x => {
    if (seen[x.name.toLowerCase()]) throw new Error('Duplicate name: ' + x.name);
    seen[x.name.toLowerCase()] = 1;
    if (x.active && !/^\d{4,6}$/.test(x.pin)) throw new Error('PIN must be 4-6 digits for ' + x.name);
  });
  P().setProperty('ROSTER', JSON.stringify(clean)); return {};
}
function findEmp(r) {
  const emp = getRoster().find(e => e.active && e.name === r.name);
  if (!emp) throw new Error('Employee not authorised.');
  if (!emp.pin || emp.pin !== String(r.pin)) throw new Error('Incorrect PIN.');
  return emp;
}
function idFrom(s) { const m = String(s || '').match(/[-\w]{25,}/); return m ? m[0] : ''; }
function saveConfig(r) { const sid = idFrom(r.sheetId); if (sid) SpreadsheetApp.openById(sid); P().setProperty('SHEET_ID', sid); return {}; }
function sheet() {
  const sid = P().getProperty('SHEET_ID');
  const ss = sid ? SpreadsheetApp.openById(sid) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('No Google Sheet connected. Add your Sheet URL in Settings.');
  const sh = ss.getSheetByName('Attendance Log') || ss.insertSheet('Attendance Log');
  if (sh.getLastRow() === 0) { sh.appendRow(HEADERS); sh.setFrozenRows(1); sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold'); }
  return sh;
}
function submit(r) {
  const emp = findEmp(r);
  if (isNaN(r.lat) || isNaN(r.lng) || r.lat === null) throw new Error('GPS location is required.');
  const type = r.type === 'Travel' ? 'Travel' : 'Shift', act = r.act === 'Out' ? 'Out' : 'In';
  const mode = type === 'Travel' ? String(r.mode || '').slice(0, 20) : '';
  const note = String(r.note || '').slice(0, 120);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const stamp = Utilities.formatDate(new Date(), TZ(), 'yyyy-MM-dd HH:mm:ss');
    const gps = Number(r.lat).toFixed(6) + ', ' + Number(r.lng).toFixed(6);
    sheet().appendRow([stamp, emp.name, type, act, mode, note, gps, 'https://www.google.com/maps?q=' + r.lat + ',' + r.lng]);
    return { time: stamp };
  } finally { lock.releaseLock(); }
}
function recent() {
  const sh = sheet(), n = sh.getLastRow() - 1; if (n < 1) return [];
  const k = Math.min(15, n);
  return sh.getRange(sh.getLastRow() - k + 1, 1, k, HEADERS.length).getDisplayValues().reverse();
}
/** Run once from the editor to grant Sheets permission. */
function authorize() { sheet(); }
