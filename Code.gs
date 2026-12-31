/**
 * Rentbook — Google Sheet backend (Apps Script web app)
 *
 * SETUP (one time):
 * 1. Open the Google Sheet you want to use → Extensions → Apps Script.
 * 2. Delete what is there, paste this whole file, and change PIN below.
 * 3. Click Deploy → New deployment → type "Web app".
 *      Execute as: Me      Who has access: Anyone
 *    Click Deploy, allow access, and copy the Web app URL.
 * 4. In the Rentbook app, open Settings → Connect, paste the URL and type the same PIN.
 *
 * Each kind of record gets its own tab (Buildings, Tenants, Payments, …).
 * You can read the tabs, but please add and change things in the app.
 */

const PIN = 'CHANGE-ME';          // ← change this, and type the same PIN in the app
const FOLDER_NAME = 'Rentbook files';

const TABS = {
  set: 'Settings', p: 'Buildings', t: 'Tenants', pay: 'Payments', c: 'Charges',
  m: 'Repairs', x: 'Expenses', w: 'Waiting list'
};

function doGet() {
  return out({ ok: true, app: 'Rentbook', message: 'Rentbook backend is running. Open the app to use it.' });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, error: 'Bad request' }); }
  if (PIN === 'CHANGE-ME') return out({ ok: false, error: 'Set a PIN in Code.gs first' });
  if (String(b.key) !== String(PIN)) return out({ ok: false, error: 'Wrong PIN' });
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    switch (b.action) {
      case 'ping': return out({ ok: true, sheet: ss().getName() });
      case 'all': return out({ ok: true, records: readAll() });
      case 'save': saveRec(b.rec); return out({ ok: true });
      case 'saveMany': (b.recs || []).forEach(saveRec); return out({ ok: true, count: (b.recs || []).length });
      case 'delete': delRec(b.kind, b.id); return out({ ok: true });
      case 'upload': return out({ ok: true, file: upload(b.file) });
      case 'file': return out(Object.assign({ ok: true }, getFile(b.id)));
      case 'deleteFile': trashFile(b.id); return out({ ok: true });
    }
    return out({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function ss() { return SpreadsheetApp.getActiveSpreadsheet(); }

function tab(kind) {
  const name = TABS[kind];
  if (!name) throw new Error('Unknown record type: ' + kind);
  let sh = ss().getSheetByName(name);
  if (!sh) {
    sh = ss().insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).setNumberFormat('@');
    sh.getRange(1, 1, 1, 3).setValues([['id', 'kind', 'updated']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function readAll() {
  const tz = Session.getScriptTimeZone();
  const recs = [];
  Object.keys(TABS).forEach(function (kind) {
    const sh = ss().getSheetByName(TABS[kind]);
    if (!sh || sh.getLastRow() < 2) return;
    const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
    const h = v[0].map(String);
    for (let r = 1; r < v.length; r++) {
      if (!v[r][0]) continue;
      const o = {};
      for (let i = 0; i < h.length; i++) {
        const key = h[i];
        let x = v[r][i];
        if (!key || x === '' || x === null) continue;
        if (x instanceof Date) x = Utilities.formatDate(x, tz, 'yyyy-MM-dd');
        else if (typeof x === 'string' && /^[\[{]/.test(x)) { try { x = JSON.parse(x); } catch (err) {} }
        else if (x === 'true' || x === 'false') x = (x === 'true');
        o[key] = x;
      }
      o.id = String(o.id);
      o.kind = kind;
      recs.push(o);
    }
  });
  return recs;
}

function saveRec(rec) {
  if (!rec || !rec.id || !rec.kind) throw new Error('Bad record');
  const sh = tab(rec.kind);
  let h = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String).filter(String);
  const add = Object.keys(rec).filter(function (k) { return rec[k] !== undefined && h.indexOf(k) < 0; });
  if (add.length) {
    const need = h.length + add.length - sh.getMaxColumns();
    if (need > 0) sh.insertColumnsAfter(sh.getMaxColumns(), need);
    sh.getRange(1, h.length + 1, 1, add.length).setNumberFormat('@').setValues([add]).setFontWeight('bold');
    h = h.concat(add);
  }
  const row = h.map(function (k) {
    const x = rec[k];
    if (x === undefined || x === null) return '';
    return typeof x === 'object' ? JSON.stringify(x) : String(x);
  });
  const last = sh.getLastRow();
  const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
  const i = ids.indexOf(String(rec.id));
  const r = i < 0 ? last + 1 : i + 2;
  if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
  sh.getRange(r, 1, 1, h.length).setNumberFormat('@').setValues([row]);
}

function delRec(kind, id) {
  const sh = tab(kind);
  const last = sh.getLastRow();
  if (last < 2) return;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); });
  const i = ids.indexOf(String(id));
  if (i >= 0) sh.deleteRow(i + 2);
}

function folder() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

function upload(f) {
  if (!f || !f.data) throw new Error('No file');
  const blob = Utilities.newBlob(Utilities.base64Decode(f.data), f.mime || 'application/octet-stream', f.name || 'file');
  const file = folder().createFile(blob);
  let pub = false;
  if (f.pub) {
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); pub = true; } catch (err) {}
  }
  return { id: file.getId(), name: file.getName(), mime: file.getMimeType(), size: file.getSize(), pub: pub };
}

function inFolder(file) {
  const id = folder().getId();
  const ps = file.getParents();
  while (ps.hasNext()) if (ps.next().getId() === id) return true;
  return false;
}

function getFile(id) {
  const file = DriveApp.getFileById(id);
  if (!inFolder(file)) throw new Error('Not a Rentbook file');
  const b = file.getBlob();
  return { name: file.getName(), mime: b.getContentType(), data: Utilities.base64Encode(b.getBytes()) };
}

function trashFile(id) {
  try { const file = DriveApp.getFileById(id); if (inFolder(file)) file.setTrashed(true); } catch (err) {}
}
