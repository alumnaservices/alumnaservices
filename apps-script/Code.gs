/**
 * Alumna Job Tracker — backend (Google Apps Script, bound to the Job Log sheet)
 *
 * Paste into Extensions > Apps Script of the Google Sheet, run setup() once,
 * then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 */

const LOG_SHEET = 'Job Log Tracker';
const SETTINGS_SHEET = 'Settings';
const PHOTO_ROOT = 'Job Tracker Photos';

// Column positions (1-based) in the log sheet. A–H match the existing sheet.
const C = { WORKER: 1, JOB: 2, EQUIP: 3, TASK: 4, HOURS: 5, DATE: 6, BILLED: 7, ID: 8, PHOTOS: 9, SUBMISSION: 10 };
const NCOLS = 10;

/* ---------------------------------------------------------------- setup -- */

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = logSheet_();

  if (!sh.getRange(1, C.PHOTOS).getValue()) sh.getRange(1, C.PHOTOS).setValue('Photos');
  if (!sh.getRange(1, C.SUBMISSION).getValue()) sh.getRange(1, C.SUBMISSION).setValue('Submission ID');
  sh.hideColumns(C.SUBMISSION);

  ensureIds_(sh);

  if (!ss.getSheetByName(SETTINGS_SHEET)) {
    const st = ss.insertSheet(SETTINGS_SHEET);
    const workers = ['Daniel', 'Hunter', 'Jarrod', 'Jason', 'Joe'];
    const equipment = ['Backhoe', 'Bulldozer', 'Dump Truck', 'Excavator', 'Mini Excavator', 'Plow Truck', 'Skidsteer', 'Wheel Loader'];
    const n = Math.max(workers.length, equipment.length);
    const rows = [['Workers', 'Equipment', 'Owner', 'Owner PIN']];
    for (let i = 0; i < n; i++) {
      rows.push([workers[i] || '', equipment[i] || '', i === 0 ? 'Jarrod' : '', i === 0 ? '1234' : '']);
    }
    st.getRange(1, 1, rows.length, 4).setValues(rows);
    st.getRange(1, 1, 1, 4).setFontWeight('bold');
    st.getRange('D2').setNumberFormat('@').setValue('1234');
    st.setFrozenRows(1);
  }

  rootFolder_();
  SpreadsheetApp.flush();
}

/* ------------------------------------------------------------ endpoints -- */

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || 'config';
    if (action === 'config') return json_(Object.assign({ ok: true }, getConfig_()));
    return json_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    switch (req.action) {
      case 'submit':    return json_(submit_(req));
      case 'verifyPin': return json_({ ok: true, valid: checkPin_(req.pin) });
      case 'mine':      return json_(mine_(req.worker));
      case 'list':      requireOwner_(req.pin); return json_(list_());
      case 'update':    requireOwner_(req.pin); return json_(update_(req.id, req.fields || {}));
      case 'delete':    requireOwner_(req.pin); return json_(remove_(req.id));
      case 'deleteMany': requireOwner_(req.pin); return json_(removeMany_(req.ids || []));
      case 'setBilled': requireOwner_(req.pin); return json_(setBilled_(req.ids || [], !!req.billed));
      default:          return json_({ ok: false, error: 'Unknown action' });
    }
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

/* -------------------------------------------------------------- actions -- */

function getConfig_() {
  const st = settingsSheet_();
  const last = st.getLastRow();
  const vals = last > 1 ? st.getRange(2, 1, last - 1, 3).getValues() : [];
  return {
    workers: vals.map(r => String(r[0]).trim()).filter(Boolean),
    equipment: vals.map(r => String(r[1]).trim()).filter(Boolean),
    owner: String(st.getRange(2, 3).getValue()).trim(),
    jobs: recentJobs_()
  };
}

function submit_(req) {
  const en = req.entry || {};
  if (!en.worker) throw new Error('Missing worker');
  const isOwner = !!req.pin && checkPin_(req.pin);
  const sh = logSheet_();

  // Retried offline submissions: don't add twice.
  if (en.clientId) {
    const dup = findRow_(sh, C.SUBMISSION, en.clientId);
    if (dup) return { ok: true, id: sh.getRange(dup, C.ID).getValue(), duplicate: true };
  }

  const links = savePhotos_(req.photos || [], en);

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (en.clientId) {
      const dup = findRow_(sh, C.SUBMISSION, en.clientId);
      if (dup) { trashLinks_(links); return { ok: true, id: sh.getRange(dup, C.ID).getValue(), duplicate: true }; }
    }
    const id = nextId_(sh);
    const row = new Array(NCOLS).fill('');
    row[C.WORKER - 1] = en.worker;
    row[C.JOB - 1] = en.job || '';
    row[C.EQUIP - 1] = en.equipment || '';
    row[C.TASK - 1] = en.task || '';
    row[C.HOURS - 1] = numOrBlank_(en.hours);
    row[C.DATE - 1] = parseDate_(en.date);
    row[C.BILLED - 1] = isOwner && en.billed ? true : false;
    row[C.ID - 1] = id;
    row[C.PHOTOS - 1] = links.join('\n');
    row[C.SUBMISSION - 1] = en.clientId || '';
    sh.appendRow(row);
    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

function list_() {
  const sh = logSheet_();
  ensureIds_(sh);
  const last = sh.getLastRow();
  if (last < 2) return { ok: true, rows: [] };
  const tz = tz_();
  const vals = sh.getRange(2, 1, last - 1, NCOLS).getValues();
  const rows = vals
    .filter(r => r[C.WORKER - 1] || r[C.JOB - 1] || r[C.TASK - 1])
    .map(r => {
      const d = r[C.DATE - 1];
      return {
        id: r[C.ID - 1],
        worker: String(r[C.WORKER - 1]),
        job: String(r[C.JOB - 1]),
        equipment: String(r[C.EQUIP - 1]),
        task: String(r[C.TASK - 1]),
        hours: r[C.HOURS - 1] === '' ? '' : Number(r[C.HOURS - 1]),
        date: d instanceof Date ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : String(d),
        billed: r[C.BILLED - 1] === true || String(r[C.BILLED - 1]).toUpperCase() === 'TRUE',
        photos: String(r[C.PHOTOS - 1] || '').split(/\s+/).filter(Boolean)
      };
    });
  return { ok: true, rows: rows };
}

// A worker's own entries (no PIN). Billed status is left out.
function mine_(worker) {
  const w = String(worker || '').trim().toLowerCase();
  if (!w) throw new Error('Missing worker');
  const rows = list_().rows
    .filter(r => r.worker.trim().toLowerCase() === w)
    .sort((a, b) => (b.date || '').localeCompare(a.date || '') || (Number(b.id) - Number(a.id)))
    .slice(0, 300)
    .map(r => ({ id: r.id, worker: r.worker, job: r.job, equipment: r.equipment, task: r.task, hours: r.hours, date: r.date, photos: r.photos }));
  return { ok: true, rows: rows };
}

function update_(id, f) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = logSheet_();
    const row = findRow_(sh, C.ID, id);
    if (!row) throw new Error('Entry not found');
    const cur = sh.getRange(row, 1, 1, C.BILLED).getValues()[0];
    if ('worker' in f) cur[C.WORKER - 1] = f.worker;
    if ('job' in f) cur[C.JOB - 1] = f.job;
    if ('equipment' in f) cur[C.EQUIP - 1] = f.equipment;
    if ('task' in f) cur[C.TASK - 1] = f.task;
    if ('hours' in f) cur[C.HOURS - 1] = numOrBlank_(f.hours);
    if ('date' in f) cur[C.DATE - 1] = parseDate_(f.date);
    if ('billed' in f) cur[C.BILLED - 1] = !!f.billed;
    sh.getRange(row, 1, 1, C.BILLED).setValues([cur]);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function remove_(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = logSheet_();
    const row = findRow_(sh, C.ID, id);
    if (!row) throw new Error('Entry not found');
    const links = String(sh.getRange(row, C.PHOTOS).getValue() || '').split(/\s+/).filter(Boolean);
    sh.deleteRow(row);
    trashLinks_(links); // goes to Drive trash, recoverable for 30 days
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function removeMany_(ids) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = logSheet_();
    const last = sh.getLastRow();
    if (last < 2) return { ok: true, count: 0 };
    const vals = sh.getRange(2, 1, last - 1, NCOLS).getValues();
    const want = {};
    ids.forEach(i => { want[String(i)] = true; });
    let count = 0;
    for (let i = vals.length - 1; i >= 0; i--) {          // bottom-up so row numbers stay valid
      if (!want[String(vals[i][C.ID - 1])]) continue;
      const links = String(vals[i][C.PHOTOS - 1] || '').split(/\s+/).filter(Boolean);
      sh.deleteRow(i + 2);
      trashLinks_(links);
      count++;
    }
    return { ok: true, count: count };
  } finally {
    lock.releaseLock();
  }
}

function setBilled_(ids, billed) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = logSheet_();
    const last = sh.getLastRow();
    if (last < 2) return { ok: true, count: 0 };
    const idCol = sh.getRange(2, C.ID, last - 1, 1).getValues();
    const billedRange = sh.getRange(2, C.BILLED, last - 1, 1);
    const billedCol = billedRange.getValues();
    const want = {};
    ids.forEach(i => { want[String(i)] = true; });
    let count = 0;
    idCol.forEach((r, i) => { if (want[String(r[0])]) { billedCol[i][0] = billed; count++; } });
    billedRange.setValues(billedCol);
    return { ok: true, count: count };
  } finally {
    lock.releaseLock();
  }
}

/* -------------------------------------------------------------- helpers -- */

function logSheet_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LOG_SHEET);
  if (!sh) throw new Error('Sheet "' + LOG_SHEET + '" not found');
  return sh;
}

function settingsSheet_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETTINGS_SHEET);
  if (!sh) throw new Error('Run setup() first — "' + SETTINGS_SHEET + '" tab missing');
  return sh;
}

function checkPin_(pin) {
  const real = String(settingsSheet_().getRange(2, 4).getDisplayValue()).trim();
  return !!real && String(pin || '').trim() === real;
}

function requireOwner_(pin) {
  if (!checkPin_(pin)) throw new Error('Wrong owner PIN');
}

function recentJobs_() {
  const sh = logSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const start = Math.max(2, last - 599);
  const vals = sh.getRange(start, C.JOB, last - start + 1, 1).getValues();
  const seen = {}, out = [];
  for (let i = vals.length - 1; i >= 0 && out.length < 200; i--) {
    const j = String(vals[i][0]).trim();
    const k = j.toLowerCase();
    if (j && !seen[k]) { seen[k] = 1; out.push(j); }
  }
  return out;
}

function findRow_(sh, col, value) {
  const last = sh.getLastRow();
  if (last < 2 || value === '' || value == null) return 0;
  const vals = sh.getRange(2, col, last - 1, 1).getValues();
  const v = String(value);
  for (let i = vals.length - 1; i >= 0; i--) if (String(vals[i][0]) === v) return i + 2;
  return 0;
}

function nextId_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return 1;
  let max = 0;
  sh.getRange(2, C.ID, last - 1, 1).getValues().forEach(r => { const n = Number(r[0]); if (n > max) max = n; });
  return max + 1;
}

// Gives every row that has data but no ID a new ID (old rows, or rows typed straight into the sheet).
function ensureIds_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return;
  const vals = sh.getRange(2, 1, last - 1, C.ID).getValues();
  let max = 0;
  vals.forEach(r => { const n = Number(r[C.ID - 1]); if (n > max) max = n; });
  let changed = false;
  const ids = vals.map(r => {
    const hasData = r[C.WORKER - 1] || r[C.JOB - 1] || r[C.TASK - 1];
    if (hasData && (r[C.ID - 1] === '' || r[C.ID - 1] == null)) { changed = true; return [++max]; }
    return [r[C.ID - 1]];
  });
  if (changed) sh.getRange(2, C.ID, ids.length, 1).setValues(ids);
}

function tz_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'America/Detroit';
}

function parseDate_(s) {
  const tz = tz_();
  if (!s) return new Date();
  return Utilities.parseDate(String(s), tz, 'yyyy-MM-dd');
}

function numOrBlank_(v) {
  if (v === '' || v == null) return '';
  const n = Number(v);
  return isNaN(n) ? '' : n;
}

function rootFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('PHOTO_ROOT_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder(PHOTO_ROOT);
  props.setProperty('PHOTO_ROOT_ID', f.getId());
  return f;
}

function jobFolder_(job) {
  const root = rootFolder_();
  const name = String(job || 'No Job').trim().replace(/[\\\/]/g, '-').slice(0, 80) || 'No Job';
  const it = root.getFoldersByName(name);
  return it.hasNext() ? it.next() : root.createFolder(name);
}

function savePhotos_(photos, en) {
  if (!photos.length) return [];
  const folder = jobFolder_(en.job);
  const base = [en.date || '', en.worker || '', en.job || ''].join('_').replace(/[\\\/:*?"<>|]/g, '-');
  return photos.map((p, i) => {
    const blob = Utilities.newBlob(Utilities.base64Decode(p.data), p.mime || 'image/jpeg', base + '_' + (i + 1) + '.jpg');
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return 'https://drive.google.com/file/d/' + file.getId() + '/view';
  });
}

function trashLinks_(links) {
  links.forEach(l => {
    const m = String(l).match(/\/d\/([\w-]+)/);
    if (m) { try { DriveApp.getFileById(m[1]).setTrashed(true); } catch (e) {} }
  });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
