/**
 * YMC R&D Department Assessment — Google Sheet backend
 * -----------------------------------------------------
 * What this does (plain language):
 *  - The website sends each saved form here.
 *  - This script writes it as one row in your Google Sheet
 *    (tabs: Entries, Visits, Config — created automatically).
 *  - When the website opens, it asks this script for all rows,
 *    so every team member sees the same up-to-date data.
 *
 * The ONLY things you need to change are the two access codes below.
 *  - ENTRY_CODE: share with HODs and all R&D team members (can view + save entries/visits).
 *  - ADMIN_CODE: keep for Chairperson/Convener/you (can also change weights, teams, support rules, delete).
 *
 * v2: uploaded forms (Word / PDF / photos) are saved in Google Drive, in a folder
 *     "<EVIDENCE_FOLDER>/<Department>" next to this spreadsheet. The first upload asks
 *     Google for Drive permission — re-authorise once when prompted.
 */
const EVIDENCE_FOLDER = 'YMC RD Assessment — Evidence';
const ENTRY_CODE = 'ymc-rdc-2027';     // <-- change this
const ADMIN_CODE = 'ymc-admin-2027';   // <-- change this

const META_COLS = ['id', 'updatedAt', 'json'];

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'ping') return out_({ ok: true, service: 'ymc-rd-assessment' });
  const role = role_(p.code);
  if (!role) return out_({ ok: false, error: 'Invalid access code' });
  return out_({
    ok: true,
    role: role,
    entries: readAll_('Entries'),
    visits: readAll_('Visits'),
    config: readConfig_()
  });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, error: 'Bad request' }); }
  const role = role_(b.code);
  if (!role) return out_({ ok: false, error: 'Invalid access code' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const now = new Date().toISOString();
    switch (b.action) {
      case 'saveEntry':
        b.data.updatedAt = now;
        upsert_('Entries', b.data.id, b.flat || {}, b.data);
        break;
      case 'saveVisit':
        b.data.updatedAt = now;
        upsert_('Visits', b.data.id, b.flat || {}, b.data);
        break;
      case 'uploadFile': {
        const d = b.data;
        const folder = deptFolder_(d.dept || d.deptId);
        const blob = Utilities.newBlob(Utilities.base64Decode(d.b64), d.mime || 'application/octet-stream',
          (d.source || '') + '_' + now.slice(0, 10) + '_' + d.name);
        const file = folder.createFile(blob);
        file.setDescription('Uploaded via R&D portal · ' + d.dept + ' · ' + d.source);
        sheet_('Uploads');
        upsert_('Uploads', file.getId(), { department: d.dept, source: d.source, name: d.name, url: file.getUrl(), uploadedAt: now }, { id: file.getId(), url: file.getUrl(), updatedAt: now });
        return out_({ ok: true, url: file.getUrl(), savedAt: now });
      }
      case 'deleteEntry':
        if (role !== 'admin') return out_({ ok: false, error: 'Admin code required to delete' });
        remove_('Entries', b.id);
        break;
      case 'saveConfig':
        if (role !== 'admin') return out_({ ok: false, error: 'Admin code required to change settings' });
        writeConfig_(b.data);
        break;
      default:
        return out_({ ok: false, error: 'Unknown action' });
    }
    return out_({ ok: true, savedAt: now });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- helpers ---------- */
function role_(code) {
  if (code === ADMIN_CODE) return 'admin';
  if (code === ENTRY_CODE) return 'entry';
  return null;
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (name !== 'Config') {
      sh.getRange(1, 1, 1, META_COLS.length).setValues([META_COLS]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  }
  return sh;
}
function headers_(sh) {
  const lc = sh.getLastColumn();
  return lc ? sh.getRange(1, 1, 1, lc).getValues()[0].map(String) : [];
}
function upsert_(name, id, flat, obj) {
  const sh = sheet_(name);
  let hdr = headers_(sh);
  const keys = Object.keys(flat).filter(k => META_COLS.indexOf(k) < 0);
  const missing = keys.filter(k => hdr.indexOf(k) < 0);
  if (missing.length) {
    sh.getRange(1, hdr.length + 1, 1, missing.length).setValues([missing]).setFontWeight('bold');
    hdr = hdr.concat(missing);
  }
  const row = hdr.map(h => {
    if (h === 'id') return id;
    if (h === 'updatedAt') return obj.updatedAt;
    if (h === 'json') return JSON.stringify(obj);
    const v = flat[h];
    return v === undefined || v === null ? '' : v;
  });
  const last = sh.getLastRow();
  let target = -1;
  if (last > 1) {
    const ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) { target = i + 2; break; }
  }
  if (target < 0) target = last + 1;
  sh.getRange(target, 1, 1, row.length).setValues([row]);
}
function remove_(name, id) {
  const sh = sheet_(name);
  const last = sh.getLastRow();
  if (last < 2) return;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === String(id)) sh.deleteRow(i + 2);
}
function readAll_(name) {
  const sh = sheet_(name);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const hdr = headers_(sh);
  const jc = hdr.indexOf('json');
  return sh.getRange(2, jc + 1, last - 1, 1).getValues()
    .map(r => { try { return JSON.parse(r[0]); } catch (x) { return null; } })
    .filter(Boolean);
}
function readConfig_() {
  const sh = sheet_('Config');
  const v = sh.getRange(2, 1).getValue();
  try { return v ? JSON.parse(v) : null; } catch (x) { return null; }
}
function writeConfig_(cfg) {
  const sh = sheet_('Config');
  sh.getRange(1, 1, 1, 2).setValues([['config (JSON — edit from the website Settings tab)', 'updatedAt']]);
  sh.getRange(2, 1, 1, 2).setValues([[JSON.stringify(cfg), new Date().toISOString()]]);
}

function deptFolder_(name) {
  const ssFile = DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId());
  const parents = ssFile.getParents();
  const base = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  const root = child_(base, EVIDENCE_FOLDER);
  return child_(root, String(name));
}
function child_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

/** Optional: run once from the editor (Run ▶ setup) to create the three tabs up front. */
function setup() {
  ['Entries', 'Visits', 'Config', 'Uploads'].forEach(sheet_);
  DriveApp.getRootFolder(); // triggers the Drive permission prompt now
}
