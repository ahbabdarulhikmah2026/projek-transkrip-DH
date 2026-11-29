/**
 * Projek Transkrip Darul Hikmah — Backend (Google Apps Script)
 *
 * Struktur Sheet (tab bernama "Tasks", baris 1 = header, tepat seperti ini):
 *   A: ID | B: Agent | C: Remark | D: YouTube_URL | E: GDoc_URL | F: Status | G: Updated_At
 *
 * - ID        : unik, dijana automatik (cth: T-lx9k2a-4f8z). Jangan ubah selepas dicipta.
 * - Status    : kosong (PENDING) | WORKING | DONE | UNSUCCESSFUL
 * - Updated_At: ISO 8601 (cth: 2026-11-29T14:30:00.000Z)
 */

const SHEET_NAME = 'Tasks';
const HEADERS = ['ID', 'Agent', 'Remark', 'YouTube_URL', 'GDoc_URL', 'Status', 'Updated_At'];
const VALID_STATUS = ['', 'WORKING', 'DONE', 'UNSUCCESSFUL'];
const ADMIN_KEY = '0608'; // mesti sama dengan ADMIN_PASSWORD dalam index.html

/* ---------- Helpers ---------- */
function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function sanitizeUrl_(url) {
  url = String(url || '').trim();
  if (!url) return '';
  if (!/^https?:\/\//i.test(url)) url = 'https://' + url.replace(/^\/+/, '');
  return url.replace(/^http:\/\//i, 'https://');
}

function newId_() {
  return 'T-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 6);
}

function readAll_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  const values = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  return values
    .filter(r => String(r[0]).trim() !== '')
    .map(r => ({
      id: String(r[0]),
      agent: String(r[1]),
      remark: String(r[2]),
      youtube: sanitizeUrl_(r[3]),
      gdoc: sanitizeUrl_(r[4]),
      status: String(r[5] || '').toUpperCase(),
      updatedAt: r[6] instanceof Date ? r[6].toISOString() : String(r[6] || '')
    }));
}

/** Cari nombor baris berdasarkan ID unik (bukan indeks baris yang dihantar klien). */
function findRowById_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const found = sh.getRange(2, 1, last - 1, 1)
    .createTextFinder(String(id)).matchEntireCell(true).findNext();
  return found ? found.getRow() : -1;
}

/** Isi ID untuk baris yang admin tambah terus dalam Sheet tanpa ID. */
function backfillIds_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return;
  const rng = sh.getRange(2, 1, last - 1, 2);
  const vals = rng.getValues();
  let changed = false;
  vals.forEach(r => { if (!String(r[0]).trim() && (String(r[1]).trim() || String(r[2]).trim())) { r[0] = newId_(); changed = true; } });
  if (changed) sh.getRange(2, 1, last - 1, 1).setValues(vals.map(r => [r[0]]));
}

/* ---------- GET ---------- */
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'list';
  try {
    if (action === 'health') {
      const sh = getSheet_();
      return json_({ ok: true, rows: Math.max(sh.getLastRow() - 1, 0), serverTime: new Date().toISOString() });
    }
    const sh = getSheet_();
    const lock = LockService.getScriptLock();
    if (lock.tryLock(5000)) { try { backfillIds_(sh); } finally { lock.releaseLock(); } }
    return json_({ ok: true, data: readAll_(sh), serverTime: new Date().toISOString() });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

/* ---------- POST ---------- */
function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return json_({ ok: false, error: 'BUSY: server sibuk, cuba lagi.' });

  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const sh = getSheet_();

    if (body.action === 'updateStatus') {
      const status = String(body.status || '').toUpperCase();
      if (VALID_STATUS.indexOf(status) === -1) return json_({ ok: false, error: 'Status tidak sah' });
      const row = findRowById_(sh, body.id);
      if (row === -1) return json_({ ok: false, error: 'ID tidak dijumpai: ' + body.id });
      const ts = new Date().toISOString();
      sh.getRange(row, 6, 1, 2).setValues([[status, ts]]);
      SpreadsheetApp.flush();
      return json_({ ok: true, id: body.id, status: status, updatedAt: ts });
    }

    if (body.action === 'updateAgent') {
      if (String(body.key) !== ADMIN_KEY) return json_({ ok: false, error: 'Unauthorized' });
      const row = findRowById_(sh, body.id);
      if (row === -1) return json_({ ok: false, error: 'ID tidak dijumpai: ' + body.id });
      const agent = String(body.agent || '').trim();
      sh.getRange(row, 2).setValue(agent);
      SpreadsheetApp.flush();
      return json_({ ok: true, id: body.id, agent: agent });
    }

    if (body.action === 'editTask') {
      if (String(body.key) !== ADMIN_KEY) return json_({ ok: false, error: 'Unauthorized' });
      const row = findRowById_(sh, body.id);
      if (row === -1) return json_({ ok: false, error: 'ID tidak dijumpai: ' + body.id });
      const remark = String(body.remark || '').trim();
      if (!remark) return json_({ ok: false, error: 'Remark wajib diisi' });
      const task = {
        id: String(body.id),
        agent: String(body.agent || '').trim(),          // kosong = Unassigned
        remark: remark,
        youtube: sanitizeUrl_(body.youtube),
        gdoc: sanitizeUrl_(body.gdoc)
      };
      // Kolum B–E: Agent, Remark, YouTube_URL, GDoc_URL (Status & Updated_At tidak disentuh)
      sh.getRange(row, 2, 1, 4).setValues([[task.agent, task.remark, task.youtube, task.gdoc]]);
      SpreadsheetApp.flush();
      return json_({ ok: true, task: task });
    }

    if (body.action === 'deleteTask') {
      if (String(body.key) !== ADMIN_KEY) return json_({ ok: false, error: 'Unauthorized' });
      const row = findRowById_(sh, body.id);
      if (row === -1) return json_({ ok: false, error: 'ID tidak dijumpai: ' + body.id });
      sh.deleteRow(row);
      SpreadsheetApp.flush();
      return json_({ ok: true, id: body.id });
    }

    if (body.action === 'addTask') {
      if (String(body.key) !== ADMIN_KEY) return json_({ ok: false, error: 'Unauthorized' });
      const agent = String(body.agent || '').trim();
      const remark = String(body.remark || '').trim();
      if (!remark) return json_({ ok: false, error: 'Remark wajib diisi' }); // Agent pilihan (Unassigned)
      const task = {
        id: newId_(), agent: agent, remark: remark,
        youtube: sanitizeUrl_(body.youtube), gdoc: sanitizeUrl_(body.gdoc),
        status: '', updatedAt: ''
      };
      sh.appendRow([task.id, task.agent, task.remark, task.youtube, task.gdoc, '', '']);
      SpreadsheetApp.flush();
      return json_({ ok: true, task: task });
    }

    return json_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
