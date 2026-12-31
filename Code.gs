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
 * RENT FROM EMAIL (optional, can be done later):
 * 5. In the app: More → Settings → Rent from email → turn it on and type who the emails come from.
 * 6. Here in Apps Script, choose the function  setupEmailCheck  at the top and press ▶ Run once
 *    (allow Gmail access). From then on Gmail is checked every 15 minutes.
 *    The emails must arrive in the Gmail account that owns this sheet (forwarding is fine).
 *
 * Each kind of record gets its own tab (Buildings, Tenants, Payments, …).
 * You can read the tabs, but please add and change things in the app.
 */

const PIN = 'CHANGE-ME';          // ← change this, and type the same PIN in the app
const FOLDER_NAME = 'Rentbook files';

const TABS = {
  set: 'Settings', p: 'Buildings', t: 'Tenants', pay: 'Payments', c: 'Charges',
  m: 'Repairs', x: 'Expenses', w: 'Waiting list', e: 'From email'
};
const MAIL_LABEL = 'Rentbook/checked';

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
      case 'checkMail': return out(Object.assign({ ok: true }, checkMail(true)));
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

/* ================= Rent from email ================= */

/** Run this once by hand (▶ Run) to check Gmail every 15 minutes. */
function setupEmailCheck() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'autoCheckMail') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('autoCheckMail').timeBased().everyMinutes(15).create();
  const r = checkMail(true);
  Logger.log('Email check is on. First run: ' + JSON.stringify(r));
}

function autoCheckMail() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try { checkMail(false); } finally { lock.releaseLock(); }
}

function checkMail(force) {
  const recs = readAll();
  const set = recs.filter(function (r) { return r.kind === 'set'; })[0] || { id: 'settings', kind: 'set' };
  if (!force && !set.mailOn) return { skipped: 'Rent from email is turned off' };
  const from = String(set.mailFrom || 'notify@payments.interac.ca').trim();
  const label = GmailApp.getUserLabelByName(MAIL_LABEL) || GmailApp.createLabel(MAIL_LABEL);
  const q = 'from:(' + from + ') newer_than:45d -label:' + MAIL_LABEL.replace('/', '-');
  const threads = GmailApp.search(q, 0, 40);
  const seen = {};
  recs.forEach(function (r) { if (r.emailId) seen[r.emailId] = true; });
  const tz = Session.getScriptTimeZone();
  let added = 0, review = 0;
  threads.forEach(function (th) {
    th.getMessages().forEach(function (msg) {
      const id = msg.getId();
      if (seen[id]) return;
      seen[id] = true;
      const parsed = parseTransfer(msg.getSubject(), msg.getPlainBody());
      if (!parsed) return;
      parsed.date = Utilities.formatDate(msg.getDate(), tz, 'yyyy-MM-dd');
      const d = decide(recs, parsed);
      const now = new Date().toISOString();
      if (d.tid) {
        const pay = { id: 'em' + id, kind: 'pay', tid: d.tid, month: d.month, amount: parsed.amount, date: parsed.date,
          method: 'e-Transfer', note: 'From email: ' + parsed.payer + (parsed.memo ? ' · ' + parsed.memo : ''), auto: true, emailId: id, updated: now };
        saveRec(pay); recs.push(pay); added++;
      } else {
        saveRec({ id: 'e' + id, kind: 'e', emailId: id, status: 'review', payer: parsed.payer, amount: parsed.amount, date: parsed.date,
          memo: parsed.memo || '', subject: msg.getSubject(), suggest: d.suggest || '', reason: d.reason, updated: now });
        review++;
      }
    });
    th.addLabel(label);
  });
  saveRec(Object.assign({}, set, { mailChecked: new Date().toISOString() }));
  return { added: added, review: review, checked: threads.length };
}

/** Reads an Interac e-Transfer notification. Returns {payer, amount, memo} or null. */
function parseTransfer(subject, body) {
  subject = String(subject || ''); body = String(body || '');
  const text = subject + '\n' + body;
  if (/you sent|your (money )?transfer to|was (declined|cancelled|canceled)|request(ed)? money|reminder/i.test(subject)) return null;
  const pats = [
    /e-?transfer\s*:?\s*(.+?)\s+sent you money/i,
    /money transfer from\s+(.+?)\s+has been (?:automatically )?deposited/i,
    /transfer from\s+(.+?)\s+(?:has been|was) (?:automatically )?deposited/i,
    /(?:^|\n)\s*(?:sent by|from|sender)\s*:\s*(.+)/i,
    /(.+?)\s+(?:has )?sent you (?:\$[\d,.]+|money)/i
  ];
  let payer = '';
  for (let i = 0; i < pats.length && !payer; i++) { const m = text.match(pats[i]); if (m) payer = m[1]; }
  payer = payer.replace(/^(interac\s+)?e-?transfer\s*:?\s*/i, '').replace(/[\r\n].*$/, '').replace(/\s+/g, ' ').trim();
  const am = body.match(/amount\s*:?\s*\$\s?([\d,]+(?:\.\d{2})?)/i) || text.match(/\$\s?([\d,]+\.\d{2})/);
  if (!payer || !am) return null;
  const amount = Math.round(parseFloat(am[1].replace(/,/g, '')) * 100) / 100;
  if (!(amount > 0)) return null;
  const mm = body.match(/(?:^|\n)\s*(?:message|memo)\s*:?\s*\n?\s*(.+)/i);
  let memo = mm ? mm[1].trim() : '';
  if (/^(none|no message|n\/a)$/i.test(memo)) memo = '';
  return { payer: payer, amount: amount, memo: memo.slice(0, 120) };
}

function normName(s) { return String(s || '').toLowerCase().replace(/[^a-z\s'-]/g, ' ').replace(/['-]/g, '').split(/\s+/).filter(String); }

function nameMatches(t, payer) {
  const p = normName(payer);
  if (!p.length) return false;
  const names = [t.name].concat(String(t.payNames || '').split(/[,;\n]/));
  return names.some(function (n) {
    const k = normName(n);
    if (!k.length) return false;
    const allIn = function (a, b) { return a.every(function (x) { return b.indexOf(x) >= 0; }); };
    return allIn(k, p) || (p.length >= 2 && allIn(p, k));
  });
}

function monthOf(d) { return String(d).slice(0, 7); }
function shiftMonth(m, n) { const y = +m.slice(0, 4), mo = +m.slice(5, 7) - 1 + n; const d = new Date(y, mo, 1); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2); }

function balance(recs, t, m) {
  if (t.start && monthOf(t.start) > m) return null;
  if (t.moveOut && monthOf(t.moveOut) < m) return null;
  let due = +t.rent || 0;
  (Array.isArray(t.extras) ? t.extras : []).forEach(function (e) { due += +e.amount || 0; });
  recs.forEach(function (r) { if (r.kind === 'c' && r.tid === t.id && r.month === m) due += +r.amount || 0; });
  if (!due) return null;
  let paid = 0;
  recs.forEach(function (r) { if (r.kind === 'pay' && r.tid === t.id && r.month === m) paid += +r.amount || 0; });
  return Math.round((due - paid) * 100) / 100;
}

/** Decides which tenant and month an email payment belongs to. Only sure matches are recorded. */
function decide(recs, parsed) {
  const live = recs.filter(function (r) { return r.kind === 't' && (!r.moveOut || r.moveOut >= shiftMonth(monthOf(parsed.date), -1) + '-01'); });
  const byName = live.filter(function (t) { return nameMatches(t, parsed.payer); });
  const m0 = monthOf(parsed.date);
  const months = [shiftMonth(m0, -1), m0, shiftMonth(m0, 1)];
  const paidIn = function (t, m) { let s = 0; recs.forEach(function (r) { if (r.kind === 'pay' && r.tid === t.id && r.month === m) s += +r.amount || 0; }); return s; };
  const monthFor = function (t) {
    const bPrev = balance(recs, t, months[0]);
    if (bPrev !== null && bPrev > 0.009 && paidIn(t, months[0]) > 0) return months[0];   // finish last month's part payment first
    const bNow = balance(recs, t, m0);
    if (bNow !== null && bNow > 0.009) return m0;
    return +String(parsed.date).slice(8, 10) >= 20 ? months[2] : m0;                    // this month already paid: next month
  };
  if (byName.length === 1) return { tid: byName[0].id, month: monthFor(byName[0]) };
  if (byName.length > 1) {
    const exact = byName.filter(function (t) { const mm = monthFor(t); return balance(recs, t, mm) === parsed.amount; });
    if (exact.length === 1) return { tid: exact[0].id, month: monthFor(exact[0]) };
    return { reason: 'More than one tenant has this name', suggest: byName[0].id };
  }
  const byAmount = live.filter(function (t) { const mm = monthFor(t); return balance(recs, t, mm) === parsed.amount; });
  return { reason: 'Name not found', suggest: byAmount.length === 1 ? byAmount[0].id : '' };
}
