/**
 * MBU CPR - Google Sheet receiver (Apps Script, container-bound to your spreadsheet).
 *
 * One tab per course. Rows are NEVER deleted: every sync only updates existing rows in place and
 * appends new topics at the bottom, so the sheet keeps the full history of the semester.
 *
 * Setup: Extensions > Apps Script > paste this file > set TOKEN below > Deploy > New deployment >
 * Web app (Execute as: Me, Who has access: Anyone) > copy the /exec URL into SHEET_WEBHOOK in .env.
 * Contains NO portal credentials.
 */
const TOKEN = 'change-me-to-a-long-random-string';

// Optional: which Assistant Faculty may tick "Covered" on which course tab.
// Key = BatchID (column H of the tab). Then run the sheet menu: CPR > Apply course permissions.
const FACULTY = {
  // '82': ['faculty.one@gmail.com'],
  // '83': ['faculty.two@gmail.com', 'faculty.three@gmail.com'],
};

const HEADERS = ['Week', 'Planned', 'Topic', 'Covered', 'Status', 'Marked at', 'Course', 'BatchID'];
const COL = { WEEK: 1, PLANNED: 2, TOPIC: 3, COVERED: 4, STATUS: 5, MARKED: 6, COURSE: 7, BATCH: 8 };
const NCOLS = HEADERS.length;
const TEXT_COLS = [COL.WEEK, COL.TOPIC, COL.COURSE, COL.BATCH];   // kept as plain text so "1/2" or "=x" never turn into dates/formulas

// ------------------------------------------------------------------ web app entry points
function doGet() {
  return ContentService.createTextOutput('CPR receiver is running.');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    let d;
    try { d = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad request' }); }
    if (!d || d.token !== TOKEN) return out_({ ok: false, error: 'forbidden' });
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (d.action === 'read') return out_({ ok: true, rows: readRows_(ss) });
    if (d.action === 'sync') return out_(syncAll_(ss, d.batches || []));
    return out_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    lock.releaseLock();
  }
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ------------------------------------------------------------------ pure helpers (unit-tested)
function norm_(s) {
  return String(s == null ? '' : s).replace(/\s+/g, ' ').trim().toLowerCase();
}

function isTrue_(v) {
  return v === true || String(v).trim().toUpperCase() === 'TRUE';
}

// Dates are built in the SPREADSHEET's time zone (TZ_, set on every sync) so the cell always shows the same
// digits the portal showed, whatever time zone the script project itself uses.
let TZ_ = '';

// 'YYYY-MM-DD' -> Date, else ''
function toDate_(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
  if (!m) return '';
  return TZ_ ? Utilities.parseDate(s + ' 00:00', TZ_, 'yyyy-MM-dd HH:mm') : new Date(+m[1], +m[2] - 1, +m[3]);
}

// 'YYYY-MM-DD HH:mm' -> Date, else ''
function toDateTime_(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})/.exec(String(s || ''));
  if (!m) return '';
  return TZ_ ? Utilities.parseDate(m[1] + '-' + m[2] + '-' + m[3] + ' ' + m[4] + ':' + m[5], TZ_, 'yyyy-MM-dd HH:mm')
            : new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5]);
}

// Unique key per topic: week + topic text + occurrence number (so repeated topic names in a week still work).
function withKeys_(list, weekOf, topicOf) {
  const seen = Object.create(null);
  return list.map(function (x) {
    const base = norm_(weekOf(x)) + '|' + norm_(topicOf(x));
    seen[base] = (seen[base] || 0) + 1;
    return base + '|' + seen[base];
  });
}

/**
 * Merge the portal's current topics into what the sheet already has. NEVER removes rows.
 * existing: [{rowNum, week, planned, topic, covered, status, marked}] in sheet order
 * items:    [{week, planned:'YYYY-MM-DD', topic, status, markedAt:'YYYY-MM-DD HH:mm'}] in portal order
 */
function mergeBatch_(existing, items) {
  const rows = existing.map(function (r) {
    return { rowNum: r.rowNum, week: r.week, topic: r.topic, planned: r.planned, covered: !!r.covered,
             status: r.status, marked: r.marked, isNew: false, coveredChanged: false };
  });
  const exKeys = withKeys_(rows, function (r) { return r.week; }, function (r) { return r.topic; });
  const idx = Object.create(null);
  exKeys.forEach(function (k, i) { idx[k] = i; });
  const itKeys = withKeys_(items, function (it) { return it.week; }, function (it) { return it.topic; });
  const weeksSeen = Object.create(null);
  const matched = Object.create(null);
  let added = 0, updated = 0, missing = 0;

  items.forEach(function (it, i) {
    weeksSeen[norm_(it.week)] = true;
    const k = itKeys[i];
    if (k in idx) {
      const r = rows[idx[k]];
      matched[k] = true;
      const wasMarked = r.status === 'Marked';
      if (r.status !== it.status) updated++;
      r.status = it.status;
      r.planned = toDate_(it.planned) || r.planned;
      r.marked = it.status === 'Marked' ? (toDateTime_(it.markedAt) || r.marked) : '';
      if (it.status === 'Marked' && !r.covered) { r.covered = true; r.coveredChanged = true; }
      else if (it.status !== 'Marked' && wasMarked && r.covered) { r.covered = false; r.coveredChanged = true; }
    } else {
      added++;
      rows.push({ rowNum: null, week: it.week, topic: it.topic, planned: toDate_(it.planned),
                  covered: it.status === 'Marked', status: it.status,
                  marked: it.status === 'Marked' ? toDateTime_(it.markedAt) : '', isNew: true, coveredChanged: false });
    }
  });

  // rows of a week that was read from the portal but whose topic is no longer there: flag, never delete
  exKeys.forEach(function (k, i) {
    const r = rows[i];
    if (!matched[k] && weeksSeen[norm_(r.week)] && (r.status === 'Pending' || r.status === 'Locked')) {
      r.status = 'Not on portal';
      missing++;
    }
  });
  return { rows: rows, added: added, updated: updated, missing: missing };
}

function tabName_(course, id) {
  const n = String(course || '').replace(/[\[\]\*\?:\/\\]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 90);
  return n || ('Batch ' + id);
}

// ------------------------------------------------------------------ sheet I/O
function isCourseSheet_(sh) {
  if (sh.getLastColumn() < NCOLS) return false;
  return sh.getRange(1, 1, 1, NCOLS).getValues()[0].map(String).join('|') === HEADERS.join('|');
}

function findSheet_(ss, id) {
  const all = ss.getSheets();
  for (let i = 0; i < all.length; i++) {
    const sh = all[i];
    if (isCourseSheet_(sh) && sh.getLastRow() >= 2 && String(sh.getRange(2, COL.BATCH).getValue()) === id) return sh;
  }
  return null;
}

function uniqueName_(ss, base, id) {
  let name = base;
  if (!ss.getSheetByName(name)) return name;
  name = base.slice(0, 80) + ' (' + id + ')';
  for (let n = 2; ss.getSheetByName(name); n++) name = base.slice(0, 75) + ' (' + id + '-' + n + ')';
  return name;
}

function createSheet_(ss, course, id) {
  const sh = ss.insertSheet(uniqueName_(ss, tabName_(course, id), id));
  sh.getRange(1, 1, 1, NCOLS).setValues([HEADERS]).setFontWeight('bold').setBackground('#eeeeee');
  sh.setFrozenRows(1);
  [90, 100, 520, 80, 110, 170, 220, 70].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  const rows = sh.getMaxRows() - 1;
  TEXT_COLS.forEach(function (c) { sh.getRange(2, c, rows, 1).setNumberFormat('@'); });
  sh.getRange(2, COL.PLANNED, rows, 1).setNumberFormat('dd mmm yyyy');
  sh.getRange(2, COL.MARKED, rows, 1).setNumberFormat('dd mmm yyyy, hh:mm AM/PM');
  const st = sh.getRange(2, COL.STATUS, rows, 1);
  const rule = function (text, bg) {
    return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(text).setBackground(bg).setRanges([st]).build();
  };
  sh.setConditionalFormatRules([rule('Marked', '#d9ead3'), rule('Pending', '#fff2cc'),
                                rule('Locked', '#eeeeee'), rule('Not on portal', '#f4cccc')]);
  return sh;
}

function readSheetRows_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return { rows: [], vals: [], lastDataRow: 1 };
  const vals = sh.getRange(2, 1, last - 1, NCOLS).getValues();
  const rows = [];
  let lastDataRow = 1;
  vals.forEach(function (v, i) {
    if (String(v[COL.WEEK - 1]).trim() === '' && String(v[COL.TOPIC - 1]).trim() === '') return;
    rows.push({ rowNum: i + 2, week: String(v[COL.WEEK - 1]).trim(), planned: v[COL.PLANNED - 1],
                topic: String(v[COL.TOPIC - 1]).trim(), covered: isTrue_(v[COL.COVERED - 1]),
                status: String(v[COL.STATUS - 1]), marked: v[COL.MARKED - 1] });
    lastDataRow = i + 2;
  });
  return { rows: rows, vals: vals, lastDataRow: lastDataRow };
}

function syncBatch_(ss, b) {
  const id = String(b.batchId == null ? '' : b.batchId).trim();
  if (!id) throw new Error('batch without batchId');
  const items = (b.items || []).filter(function (it) { return it && String(it.topic).trim() && String(it.week).trim(); });
  let sh = findSheet_(ss, id);
  if (!sh) {
    if (!items.length) return { batchId: id, course: b.course, tab: '', added: 0, updated: 0, missing: 0, total: 0 };
    sh = createSheet_(ss, b.course, id);
  }
  const cur = readSheetRows_(sh);
  const m = mergeBatch_(cur.rows, items);
  const nRead = cur.vals.length;

  if (nRead) {   // write back the script-managed columns of existing rows (Planned, Status, Marked at)
    const plan = cur.vals.map(function (v) { return [v[COL.PLANNED - 1]]; });
    const stat = cur.vals.map(function (v) { return [v[COL.STATUS - 1]]; });
    const mark = cur.vals.map(function (v) { return [v[COL.MARKED - 1]]; });
    m.rows.forEach(function (r) {
      if (r.isNew) return;
      const i = r.rowNum - 2;
      plan[i][0] = r.planned; stat[i][0] = r.status; mark[i][0] = r.marked;
    });
    sh.getRange(2, COL.PLANNED, nRead, 1).setValues(plan);
    sh.getRange(2, COL.STATUS, nRead, 1).setValues(stat);
    sh.getRange(2, COL.MARKED, nRead, 1).setValues(mark);
    if (b.course) {   // keep the Course column current if the course is renamed on the portal (tab name stays as is)
      const crs = cur.vals.map(function (v) { return [v[COL.COURSE - 1]]; });
      m.rows.forEach(function (r) { if (!r.isNew) crs[r.rowNum - 2][0] = String(b.course); });
      sh.getRange(2, COL.COURSE, nRead, 1).setValues(crs);
    }
    m.rows.forEach(function (r) {   // only the cells that really changed, so faculty ticks are never overwritten
      if (!r.isNew && r.coveredChanged) sh.getRange(r.rowNum, COL.COVERED).setValue(r.covered);
    });
  }

  const fresh = m.rows.filter(function (r) { return r.isNew; });
  if (fresh.length) {
    const start = cur.lastDataRow + 1;
    const need = start + fresh.length - 1 - sh.getMaxRows();
    if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need);
    TEXT_COLS.forEach(function (c) { sh.getRange(start, c, fresh.length, 1).setNumberFormat('@'); });
    sh.getRange(start, 1, fresh.length, NCOLS).setValues(fresh.map(function (r) {
      return [r.week, r.planned, r.topic, r.covered, r.status, r.marked, String(b.course || ''), id];
    }));
    sh.getRange(start, COL.COVERED, fresh.length, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
    sh.getRange(start, COL.PLANNED, fresh.length, 1).setNumberFormat('dd mmm yyyy');
    sh.getRange(start, COL.MARKED, fresh.length, 1).setNumberFormat('dd mmm yyyy, hh:mm AM/PM');
  }
  return { batchId: id, course: b.course, tab: sh.getName(), added: m.added, updated: m.updated,
           missing: m.missing, total: cur.rows.length + fresh.length };
}

function syncAll_(ss, batches) {
  TZ_ = ss.getSpreadsheetTimeZone();
  const results = batches.map(function (b) {
    try { return syncBatch_(ss, b); }
    catch (err) { return { batchId: b && b.batchId, course: b && b.course, error: String(err && err.message ? err.message : err) }; }
  });
  return { ok: true, spreadsheet: ss.getName(), url: ss.getUrl(), results: results };
}

function readRows_(ss) {
  const out = [];
  ss.getSheets().forEach(function (sh) {
    if (!isCourseSheet_(sh)) return;
    const cur = readSheetRows_(sh);
    if (!cur.rows.length) return;
    const keys = withKeys_(cur.rows, function (r) { return r.week; }, function (r) { return r.topic; });
    cur.rows.forEach(function (r, i) {
      const v = cur.vals[r.rowNum - 2];
      out.push({ batchId: String(v[COL.BATCH - 1]), course: String(v[COL.COURSE - 1]), week: r.week, topic: r.topic,
                 occ: +keys[i].split('|').pop(), covered: r.covered ? 'TRUE' : '', status: r.status });
    });
  });
  return out;
}

// ------------------------------------------------------------------ per-course permissions (sheet menu)
function onOpen() {
  SpreadsheetApp.getUi().createMenu('CPR').addItem('Apply course permissions', 'applyProtections').addToUi();
}

function lockRange_(range, emails, description) {
  const p = range.protect().setDescription(description);
  const me = Session.getEffectiveUser();
  p.addEditor(me);
  p.removeEditors(p.getEditors());
  if (p.canDomainEdit()) p.setDomainEdit(false);
  if (emails.length) p.addEditors(emails);
  return p;
}

/**
 * On every course tab: only the "Covered" column is editable by that course's faculty (FACULTY above);
 * every other column (and the header) is editable by you only. Safe to run again at any time.
 */
function applyProtections() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lines = [];
  ss.getSheets().forEach(function (sh) {
    if (!isCourseSheet_(sh) || sh.getLastRow() < 2) return;
    const id = String(sh.getRange(2, COL.BATCH).getValue());
    const faculty = (FACULTY[id] || []).filter(function (e) { return /@/.test(e); });
    sh.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(function (p) {
      if (String(p.getDescription()).indexOf('CPR:') === 0) p.remove();
    });
    const max = sh.getMaxRows(), cols = sh.getMaxColumns();
    lockRange_(sh.getRange(1, 1, max, COL.TOPIC), [], 'CPR: locked (owner only)');
    lockRange_(sh.getRange(1, COL.COVERED, 1, 1), [], 'CPR: locked (owner only)');
    lockRange_(sh.getRange(1, COL.STATUS, max, cols - COL.STATUS + 1), [], 'CPR: locked (owner only)');
    lockRange_(sh.getRange(2, COL.COVERED, max - 1, 1), faculty, 'CPR: Covered column');
    lines.push(sh.getName() + ' (batch ' + id + '): ' +
               (faculty.length ? faculty.join(', ') : 'NO faculty set in FACULTY - only you can tick Covered'));
  });
  const msg = lines.length ? lines.join('\n') : 'No course tabs yet. Run "node pwtopics.js fetch" first.';
  try { SpreadsheetApp.getUi().alert('Course permissions applied', msg, SpreadsheetApp.getUi().ButtonSet.OK); }
  catch (err) { console.log(msg); }
  return msg;
}
