/**
 * Zeenat Site Attendance - Google Apps Script backend
 * Setup: Extensions > Apps Script in a new Google Sheet, paste this file,
 * run setup() once, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone). Copy the Web app URL.
 */
const SH = {sup: 'Supervisors', wrk: 'Workers', att: 'Attendance'};
const HEAD = {
  sup: ['Supervisor ID', 'Name', 'PIN', 'Site', 'Active (Y/N)'],
  wrk: ['Worker ID', 'Name', 'Site', 'Mobile', 'Active (Y/N)', 'Added by', 'Added on'],
  att: ['Punch ID', 'Date', 'Site', 'Supervisor ID', 'Supervisor', 'Worker ID', 'Worker', 'Status', 'In Time', 'Out Time', 'OT Hours', 'Punch Time', 'Latitude', 'Longitude', 'Photo', 'Received At']
};

function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(SH).forEach(k => {
    let s = ss.getSheetByName(SH[k]);
    if (!s) s = ss.insertSheet(SH[k]);
    if (s.getLastRow() === 0) { s.appendRow(HEAD[k]); s.setFrozenRows(1); s.getRange(1, 1, 1, HEAD[k].length).setFontWeight('bold'); }
  });
  const sup = ss.getSheetByName(SH.sup);
  if (sup.getLastRow() === 1) sup.appendRow(['S01', 'Sample Supervisor', '1234', 'Shahi Faridabad', 'Y']);
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('ADMIN_KEY')) p.setProperty('ADMIN_KEY', Utilities.getUuid().slice(0, 8).toUpperCase());
  const d = ss.getSheetByName('Sheet1'); if (d && d.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(d);
  Logger.log('ADMIN KEY for the Zeenat app: ' + p.getProperty('ADMIN_KEY'));
}

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function rows(name) { const v = SpreadsheetApp.getActive().getSheetByName(name).getDataRange().getValues(); v.shift(); return v; }
function yes(v) { return String(v).trim().toUpperCase() !== 'N'; }
function tm(v) { return v instanceof Date ? Utilities.formatDate(v, 'Asia/Kolkata', 'HH:mm') : String(v || ''); }
function ds(v) { return v instanceof Date ? Utilities.formatDate(v, 'Asia/Kolkata', 'yyyy-MM-dd') : String(v); }

function supAuth(id, pin) {
  const r = rows(SH.sup).find(x => String(x[0]).trim().toUpperCase() === String(id || '').trim().toUpperCase());
  if (!r || String(r[2]).trim() !== String(pin || '').trim()) return null;
  if (!yes(r[4])) return {blocked: true};
  return {id: String(r[0]).trim(), name: String(r[1]), site: String(r[3])};
}
function workersOf(site) {
  return rows(SH.wrk).filter(x => yes(x[4]) && String(x[2]).trim().toLowerCase() === String(site).trim().toLowerCase())
    .map(x => ({id: String(x[0]), name: String(x[1]), mobile: String(x[3] || '')}));
}
function nextWorkerId() {
  const n = rows(SH.wrk).map(x => parseInt(String(x[0]).replace(/\D/g, ''), 10) || 0);
  return 'W' + String((n.length ? Math.max.apply(null, n) : 0) + 1).padStart(4, '0');
}
function savePhoto(b64, name) {
  if (!b64) return '';
  const it = DriveApp.getFoldersByName('Zeenat Attendance Photos');
  const f = it.hasNext() ? it.next() : DriveApp.createFolder('Zeenat Attendance Photos');
  const blob = Utilities.newBlob(Utilities.base64Decode(String(b64).replace(/^data:image\/\w+;base64,/, '')), 'image/jpeg', name + '.jpg');
  return f.createFile(blob).getUrl();
}

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const q = JSON.parse(e.postData.contents || '{}');
    if (q.a === 'admin') return out(admin(q));
    const s = supAuth(q.sid, q.pin);
    if (!s) return out({ok: false, err: 'Wrong Supervisor ID or PIN'});
    if (s.blocked) return out({ok: false, err: 'This supervisor is blocked. Contact office.'});
    if (q.a === 'login') return out({ok: true, sup: s, workers: workersOf(s.site)});
    if (q.a === 'addWorker') {
      const nm = String(q.name || '').trim(); if (!nm) return out({ok: false, err: 'Name required'});
      const id = nextWorkerId();
      SpreadsheetApp.getActive().getSheetByName(SH.wrk).appendRow([id, nm, s.site, String(q.mobile || ''), 'Y', s.id, new Date()]);
      return out({ok: true, worker: {id: id, name: nm, mobile: String(q.mobile || '')}, workers: workersOf(s.site)});
    }
    if (q.a === 'punch') {
      const sh = SpreadsheetApp.getActive().getSheetByName(SH.att);
      const have = new Set(rows(SH.att).map(x => String(x[0])));
      const done = [];
      (q.items || []).forEach(p => {
        if (!p.pid) return;
        if (!have.has(p.pid)) {
          const photo = p.photo ? savePhoto(p.photo, p.date + '_' + (p.wid || p.wname) + '_' + p.pid) : '';
          sh.appendRow([p.pid, p.date, s.site, s.id, s.name, p.wid || '', p.wname || '', p.st || 'P', p.inT || '', p.outT || '', Number(p.ot) || 0, p.time || '', p.lat || '', p.lng || '', photo, new Date()]);
          have.add(p.pid);
        }
        done.push(p.pid);
      });
      return out({ok: true, done: done, workers: workersOf(s.site)});
    }
    return out({ok: false, err: 'Unknown action'});
  } catch (err) {
    return out({ok: false, err: String(err)});
  } finally { lock.releaseLock(); }
}

function admin(q) {
  if (String(q.key || '') !== PropertiesService.getScriptProperties().getProperty('ADMIN_KEY')) return {ok: false, err: 'Wrong admin key'};
  const from = q.from || '0000', to = q.to || '9999';
  // latest punch per (date, worker) wins
  const m = {};
  rows(SH.att).forEach(r => {
    const d = ds(r[1]); if (d < from || d > to) return;
    const k = d + '|' + (r[5] || r[6]) + '|' + r[2];
    m[k] = {date: d, site: String(r[2]), sid: String(r[3]), sup: String(r[4]), wid: String(r[5]), wname: String(r[6]), st: String(r[7]), inT: tm(r[8]), outT: tm(r[9]), ot: Number(r[10]) || 0, time: tm(r[11]), lat: r[12], lng: r[13], photo: String(r[14] || '')};
  });
  return {ok: true, att: Object.keys(m).map(k => m[k]),
    sups: rows(SH.sup).map(r => ({id: String(r[0]), name: String(r[1]), site: String(r[3]), active: yes(r[4])})),
    workers: rows(SH.wrk).map(r => ({id: String(r[0]), name: String(r[1]), site: String(r[2]), active: yes(r[4])}))};
}

function doGet() { return out({ok: true, app: 'Zeenat Site Attendance'}); }
