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

const CORE_HEADERS = ['Week', 'Planned', 'Topic', 'Covered', 'Status', 'Marked at', 'Course', 'BatchID'];   // written by the sync
const COL = { WEEK: 1, PLANNED: 2, TOPIC: 3, COVERED: 4, STATUS: 5, MARKED: 6, COURSE: 7, BATCH: 8, REASON: 9 };
const NCOLS = CORE_HEADERS.length;   // Reason (column 9) is typed by people, never written by the sync

// Dropdown for the Reason column (people may also type their own text). Used for topics that were not delivered.
const REASONS = ['Class rescheduled', 'Mentor unavailable', 'Holiday', 'FSD / other class clash', 'Technical issue',
                 'Students unavailable / exams', 'Will cover next class', 'Other'];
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
  return sh.getRange(1, 1, 1, NCOLS).getValues()[0].map(String).join('|') === CORE_HEADERS.join('|');   // Reason column is optional (older tabs)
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
  sh.getRange(1, 1, 1, NCOLS).setValues([CORE_HEADERS]).setFontWeight('bold').setBackground('#eeeeee');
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
  ensureReason_(sh);
  return sh;
}

// Adds the "Reason" column (with its dropdown) to a course tab if it does not have it yet. Safe to call any time.
function ensureReason_(sh) {
  if (String(sh.getRange(1, COL.REASON).getValue()) === 'Reason') return false;
  sh.getRange(1, COL.REASON).setValue('Reason').setFontWeight('bold').setBackground('#eeeeee');
  sh.setColumnWidth(COL.REASON, 260);
  const rows = sh.getMaxRows() - 1;
  sh.getRange(2, COL.REASON, rows, 1).setNumberFormat('@');
  sh.getRange(2, COL.REASON, rows, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(REASONS, true).setAllowInvalid(true).build());
  return true;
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
  let newTab = false;
  if (!sh) {
    if (!items.length) return { batchId: id, course: b.course, tab: '', added: 0, updated: 0, missing: 0, total: 0 };
    sh = createSheet_(ss, b.course, id);
    newTab = true;
  } else {
    ensureReason_(sh);   // tabs created by an older version get the Reason column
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
           missing: m.missing, total: cur.rows.length + fresh.length, newTab: newTab };
}

function syncAll_(ss, batches) {
  TZ_ = ss.getSpreadsheetTimeZone();
  const results = batches.map(function (b) {
    try { return syncBatch_(ss, b); }
    catch (err) { return { batchId: b && b.batchId, course: b && b.course, error: String(err && err.message ? err.message : err) }; }
  });
  const resp = { ok: true, spreadsheet: ss.getName(), url: ss.getUrl(), results: results };
  const changed = results.some(function (r) { return r.added > 0 || r.newTab; });
  if (changed && ss.getSheetByName(DASH)) {   // new weeks / a new course: the Dashboard's week list and course list must grow
    try { buildDashboard_(ss); resp.dashboard = 'refreshed'; }
    catch (err) { resp.dashboard = 'NOT refreshed: ' + String(err && err.message ? err.message : err); }
  }
  return resp;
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

// ------------------------------------------------------------------ Dashboard (ONE tab, live formulas)
// Built by the menu CPR > Build / refresh dashboard, and rebuilt automatically after a sync that adds weeks or courses.
// Everything on it is a formula over the course tabs, so ticks, Status and Reason edits show up instantly. Nothing to type in except the course picker.
const DASH = 'Dashboard';
const DASH_TITLE = 'CPR Dashboard';
const WATCH_SHARE = 0.1;   // a course with some topics not delivered is "Watch" up to this share of its due topics, "Behind" above it

function q_(name) { return "'" + String(name).replace(/'/g, "''") + "'"; }

// open-ended column ranges of one course tab: k.A = 'Tab'!$A$2:$A ... k.I (A Week, B Planned, C Topic, D Covered, E Status, F Marked at, G Course, H BatchID, I Reason)
function colRanges_(tab) {
  const k = {};
  'ABCDEFGHI'.split('').forEach(function (c) { k[c] = q_(tab) + '!$' + c + '$2:$' + c; });
  return k;
}

// SUMPRODUCT wrapped in ARRAYFORMULA: forces array evaluation of the conditions in every spreadsheet engine
function sp_(expr) { return 'ARRAYFORMULA(SUMPRODUCT(' + expr + '))'; }

// Definitions used everywhere:  DUE = planned date today or earlier (topics "Not on portal" never count);
// DELIVERED = Status "Marked";  NOT DELIVERED = due and not marked (today's classes count until they are ticked).
function dashSummaryRow_(tab, r, wk) {   // wk = absolute range of the data table's Course column
  const k = colRanges_(tab), q = q_(tab);
  return [
    '=' + q + '!$G$2',
    '=' + q + '!$H$2',
    '=' + sp_('--(' + wk + '=$A' + r + ')'),
    '=COUNTIFS(' + k.C + ',"<>",' + k.B + ',"<="&TODAY(),' + k.E + ',"<>Not on portal")',
    '=COUNTIFS(' + k.E + ',"Marked")',
    '=IF(D' + r + '=0,"",E' + r + '/D' + r + ')',
    '=COUNTIFS(' + k.C + ',"<>",' + k.E + ',"<>Marked",' + k.E + ',"<>Not on portal",' + k.B + ',"<="&TODAY())',
    '=IF(D' + r + '=0,"",G' + r + '/D' + r + ')',
    '=IF(D' + r + '=0,"",IF(G' + r + '=0,"On track",IF(G' + r + '/D' + r + '<=' + WATCH_SHARE + ',"Watch","Behind")))',
  ];
}

// one row of the data table (10 columns A..J); the week label is in column B of row r
function dashWeekRow_(tab, r) {
  const k = colRanges_(tab), q = q_(tab);
  const wkEq = k.A + ',$B' + r;
  const notDone = k.A + '=$B' + r + ',' + k.E + '<>"Marked",' + k.E + '<>"Not on portal",' + k.B + '<=TODAY()';
  return [
    '=' + q + '!$G$2',
    null,   // week label (written as text by the caller)
    '=IF(D' + r + '=0,"",MINIFS(' + k.B + ',' + wkEq + '))',
    '=COUNTIFS(' + wkEq + ',' + k.C + ',"<>",' + k.E + ',"<>Not on portal")',
    '=COUNTIFS(' + wkEq + ',' + k.E + ',"Marked")',
    '=COUNTIFS(' + wkEq + ',' + k.C + ',"<>",' + k.E + ',"<>Marked",' + k.E + ',"<>Not on portal",' + k.B + ',"<="&TODAY())',
    '=D' + r + '-E' + r + '-F' + r,
    '=IF(D' + r + '=0,"",E' + r + '/D' + r + ')',
    '=IF(D' + r + '=0,"",IF(E' + r + '=D' + r + ',"Complete",IF(F' + r + '>0,"Not fully delivered",IF(C' + r + '>TODAY(),"Upcoming","In progress"))))',
    '=IF(F' + r + '=0,"",IFERROR(TEXTJOIN("; ",TRUE,UNIQUE(FILTER(' + k.I + ',' + notDone + ',' + k.I + '<>""))),""))',
  ];
}
const DATA_COLS = 10;
const WEEK_HEADERS = ['Course', 'Week', 'Planned date', 'Topics planned', 'Delivered', 'Not delivered', 'Not due yet', 'Delivered %', 'Status',
                      'Reasons given (Reason column)'];

// Pure layout calculation (unit-tested): where every block of the Dashboard goes (top to bottom).
//   KPI tiles -> course summary -> chart -> week matrix (course x week) -> course detail (dropdown, newest week first) -> data table
function dashLayout_(nCourses, nWeekRows, nDetailRows) {
  const kpiHead = 4, kpiVal = 5, sumTitle = 7, sumHead = 8, sumFirst = 9, sumLast = sumFirst + nCourses - 1, total = sumLast + 1;
  const chartTop = total + 2;
  const matTitle = chartTop + 18, matNote = matTitle + 1, matHead = matNote + 1, matFirst = matHead + 1, matLast = matFirst + nCourses - 1;
  const detTitle = matLast + 3, detSel = detTitle + 1, detHead = detSel + 1, detFirst = detHead + 1, detLast = detFirst + Math.max(1, nDetailRows) - 1;
  const weekTitle = detLast + 3, weekHead = weekTitle + 1, weekFirst = weekHead + 1, weekLast = weekFirst + nWeekRows - 1;
  return { kpiHead: kpiHead, kpiVal: kpiVal, sumTitle: sumTitle, sumHead: sumHead, sumFirst: sumFirst, sumLast: sumLast, total: total, chartTop: chartTop,
           matTitle: matTitle, matNote: matNote, matHead: matHead, matFirst: matFirst, matLast: matLast,
           detTitle: detTitle, detSel: detSel, detHead: detHead, detFirst: detFirst, detLast: detLast,
           weekTitle: weekTitle, weekHead: weekHead, weekFirst: weekFirst, weekLast: weekLast };
}

// 1 -> A, 27 -> AA
function colLetter_(n) {
  let out = '';
  while (n > 0) { const m = (n - 1) % 26; out = String.fromCharCode(65 + m) + out; n = Math.floor((n - 1) / 26); }
  return out;
}

// week labels of all courses in one list: "Week 1, Week 2, ..." ordered by their number
function weekLabels_(weeksPerCourse) {
  const seen = Object.create(null), out = [];
  weeksPerCourse.forEach(function (ws) { ws.forEach(function (w) { if (!seen[w]) { seen[w] = true; out.push(w); } }); });
  const num = function (w) { const m = /\d+/.exec(w); return m ? +m[0] : Infinity; };
  return out.sort(function (a, b) { return num(a) - num(b) || (a < b ? -1 : a > b ? 1 : 0); });
}

// one cell of the course x week matrix: share of that week's DUE topics that are delivered ("" = week not in this course / nothing due yet)
function dashMatrixCell_(tab, headRef) {
  const k = colRanges_(tab), wkEq = k.A + ',' + headRef;
  const due = 'COUNTIFS(' + wkEq + ',' + k.C + ',"<>",' + k.E + ',"<>Not on portal",' + k.B + ',"<="&TODAY())';
  const del = 'COUNTIFS(' + wkEq + ',' + k.E + ',"Marked")';
  return '=IF(' + due + '=0,"",MIN(1,' + del + '/' + due + '))';
}

// the course picked in the detail dropdown of an existing Dashboard (the cell under the "Course detail" title), or ''
const DETAIL_TITLE = 'Course detail';
function findDetailPick_(sh) {
  const n = sh.getLastRow();
  if (n < 2) return '';
  const col = sh.getRange(1, 1, n, 1).getValues();
  for (let i = 0; i < col.length - 1; i++) if (String(col[i][0]).indexOf(DETAIL_TITLE) === 0) return String(col[i + 1][0] || '');
  return '';
}

function courseTabs_(ss) {
  return ss.getSheets().filter(function (sh) { return isCourseSheet_(sh) && sh.getLastRow() >= 2; });
}

function buildDashboard_(ss) {
  const tabs = courseTabs_(ss);
  let sh = ss.getSheetByName(DASH);
  let picked = '';
  if (sh) {
    if (sh.getLastRow() > 0 && String(sh.getRange(1, 1).getValue()) !== DASH_TITLE)
      throw new Error('A tab named "' + DASH + '" already exists and was not created by this tool. Rename or delete it, then build again.');
    picked = findDetailPick_(sh);   // the course chosen in the detail dropdown
    sh.getCharts().forEach(function (c) { sh.removeChart(c); });
    sh.clear();
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearDataValidations();
    sh.setConditionalFormatRules([]);
  } else {
    sh = ss.insertSheet(DASH, 0);
  }
  tabs.forEach(ensureReason_);

  sh.getRange('A1').setValue(DASH_TITLE).setFontSize(18).setFontWeight('bold');
  if (!tabs.length) {
    sh.getRange('A3').setValue('No course tabs yet. Run "node pwtopics.js fetch" first, then CPR > Build / refresh dashboard.');
    return 'Dashboard created (no course tabs yet).';
  }

  // ---- what to show: one summary row per course tab, one data-table row per (course, week)
  const weeks = tabs.map(function (t) {
    const seen = Object.create(null), out = [];
    readSheetRows_(t).rows.forEach(function (r) { if (r.week && !seen[r.week]) { seen[r.week] = true; out.push(r.week); } });
    return out;
  });
  const nWeekRows = weeks.reduce(function (n, w) { return n + w.length; }, 0);
  const labels = weekLabels_(weeks);
  const L = dashLayout_(tabs.length, nWeekRows, weeks.reduce(function (m, w) { return Math.max(m, w.length); }, 0));
  const needRows = L.weekLast + 5 - sh.getMaxRows();   // room for every block
  if (needRows > 0) sh.insertRowsAfter(sh.getMaxRows(), needRows);
  const wkRange = '$A$' + L.weekFirst + ':$A$' + L.weekLast;

  sh.getRange('A2').setValue('="Live view of all course tabs  |  today is "&TEXT(TODAY(),"dd mmm yyyy")').setFontColor('#666666');

  // ---- KPI tiles
  const T = L.total, kh = L.kpiHead, kv = L.kpiVal;
  sh.getRange(kh, 1, 1, 6).setValues([['Courses', 'Topics due so far', 'Delivered', 'Delivered %', 'Not delivered', 'Not delivered %']]);
  sh.getRange(kv, 1, 1, 6).setValues([['=ROWS(A' + L.sumFirst + ':A' + L.sumLast + ')', '=D' + T, '=E' + T, '=F' + T, '=G' + T, '=H' + T]]);
  sh.getRange(kh, 1, 1, 6).setFontWeight('bold').setFontColor('#666666');
  sh.getRange(kv, 1, 1, 6).setFontSize(20).setFontWeight('bold').setHorizontalAlignment('left');
  sh.getRange(kv, 4).setNumberFormat('0%'); sh.getRange(kv, 6).setNumberFormat('0%');

  // ---- course summary
  sh.getRange(L.sumTitle, 1).setValue('Course summary (topics whose planned date has been reached)').setFontWeight('bold').setFontSize(13);
  const sumHeaders = ['Course', 'BatchID', 'Weeks', 'Topics due', 'Delivered', 'Delivered %', 'Not delivered', 'Not delivered %', 'Health'];
  sh.getRange(L.sumHead, 1, 1, sumHeaders.length).setValues([sumHeaders]);
  const sumRows = tabs.map(function (t, i) { return dashSummaryRow_(t.getName(), L.sumFirst + i, wkRange); });
  sh.getRange(L.sumFirst, 1, sumRows.length, sumHeaders.length).setValues(sumRows);
  const f = L.sumFirst, l = L.sumLast;
  const sum = function (c) { return '=SUM(' + c + f + ':' + c + l + ')'; };
  sh.getRange(T, 1, 1, sumHeaders.length).setValues([[
    'All courses', '', sum('C'), sum('D'), sum('E'), '=IF(D' + T + '=0,"",E' + T + '/D' + T + ')', sum('G'), '=IF(D' + T + '=0,"",G' + T + '/D' + T + ')',
    '=IF(D' + T + '=0,"",IF(G' + T + '=0,"On track",IF(G' + T + '/D' + T + '<=' + WATCH_SHARE + ',"Watch","Behind")))']]);
  sh.getRange(L.sumHead, 1, 1, sumHeaders.length).setFontWeight('bold').setBackground('#eeeeee').setWrap(true);
  sh.getRange(T, 1, 1, sumHeaders.length).setFontWeight('bold').setBackground('#f6f6f6');
  sh.getRange(f, 6, T - f + 1, 1).setNumberFormat('0%');
  sh.getRange(f, 8, T - f + 1, 1).setNumberFormat('0%');

  // ---- week matrix: one row per course, one column per week (scales to many courses and weeks at a glance)
  sh.getRange(L.matTitle, 1).setValue('Week by week, all courses (% of the week\'s due topics delivered)').setFontWeight('bold').setFontSize(13);
  sh.getRange(L.matNote, 1).setValue('Green = all delivered, yellow = partly, red = nothing delivered. Blank = this course has no such week yet, or nothing in it is due yet. Details of any course: see "' + DETAIL_TITLE + '" below.').setFontColor('#666666');
  sh.getRange(L.matHead, 1).setValue('Course');
  sh.getRange(L.matHead, 2, 1, labels.length).setNumberFormat('@').setValues([labels]);
  sh.getRange(L.matHead, 1, 1, labels.length + 1).setFontWeight('bold').setBackground('#eeeeee').setHorizontalAlignment('center');
  sh.getRange(L.matHead, 1).setHorizontalAlignment('left');
  const matRows = tabs.map(function (t) {
    const row = ['=' + q_(t.getName()) + '!$G$2'];
    labels.forEach(function (lab, c) { row.push(dashMatrixCell_(t.getName(), colLetter_(c + 2) + '$' + L.matHead)); });
    return row;
  });
  sh.getRange(L.matFirst, 1, matRows.length, labels.length + 1).setValues(matRows);
  sh.getRange(L.matFirst, 2, matRows.length, labels.length).setNumberFormat('0%').setHorizontalAlignment('center');

  // ---- course detail: pick a course, see its weeks newest first (reads the data table at the bottom)
  const names = tabs.map(function (t) { return String(t.getRange(2, 7).getValue()); });
  sh.getRange(L.detTitle, 1).setValue(DETAIL_TITLE + ': pick a course in the yellow cell, newest week first').setFontWeight('bold').setFontSize(13);
  sh.getRange(L.detSel, 1).setValue(names.indexOf(picked) >= 0 ? picked : names[0]).setBackground('#fff2cc').setFontWeight('bold')
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(names, true).setAllowInvalid(false).build());
  sh.getRange(L.detHead, 1, 1, DATA_COLS).setValues([WEEK_HEADERS]).setFontWeight('bold').setBackground('#eeeeee').setWrap(true);
  const engA = '$A$' + L.weekFirst + ':$J$' + L.weekLast, engCourse = '$A$' + L.weekFirst + ':$A$' + L.weekLast;
  sh.getRange(L.detFirst, 1).setValue('=IFERROR(SORT(FILTER(' + engA + ',' + engCourse + '=$A$' + L.detSel + '),3,FALSE),"Pick a course in the yellow cell")');
  const detN = L.detLast - L.detFirst + 1;
  sh.getRange(L.detFirst, 3, detN, 1).setNumberFormat('dd mmm yyyy');
  sh.getRange(L.detFirst, 8, detN, 1).setNumberFormat('0%');
  sh.getRange(L.detFirst, 10, detN, 1).setWrap(true);

  // ---- data table (every course, every week synced so far): the views above read from it
  sh.getRange(L.weekTitle, 1).setValue('Data table: every week of every course (the views above are built from this, one block per course)').setFontWeight('bold').setFontSize(13);
  sh.getRange(L.weekHead, 1, 1, DATA_COLS).setValues([WEEK_HEADERS]).setFontWeight('bold').setBackground('#eeeeee').setWrap(true);
  const weekRows = [];
  tabs.forEach(function (t, i) {
    weeks[i].forEach(function (w) {
      const row = dashWeekRow_(t.getName(), L.weekFirst + weekRows.length);
      row[1] = w;
      weekRows.push(row);
    });
  });
  sh.getRange(L.weekFirst, 2, weekRows.length, 1).setNumberFormat('@');
  sh.getRange(L.weekFirst, 1, weekRows.length, DATA_COLS).setValues(weekRows);
  sh.getRange(L.weekFirst, 3, weekRows.length, 1).setNumberFormat('dd mmm yyyy');
  sh.getRange(L.weekFirst, 8, weekRows.length, 1).setNumberFormat('0%');
  sh.getRange(L.weekFirst, 10, weekRows.length, 1).setWrap(true);
  let at = L.weekFirst;   // a line above each course block
  weeks.forEach(function (w) { if (w.length) sh.getRange(at, 1, w.length, DATA_COLS).setBorder(true, false, false, false, false, false); at += w.length; });

  // ---- colours
  const rule = function (rngs, text, bg) {
    return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(text).setBackground(bg).setRanges([].concat(rngs)).build();
  };
  const healthRng = sh.getRange(f, 9, T - f + 1, 1);
  const statusRng = [sh.getRange(L.weekFirst, 9, weekRows.length, 1), sh.getRange(L.detFirst, 9, detN, 1)];
  const notDelRng = [sh.getRange(f, 7, T - f + 1, 1), sh.getRange(L.weekFirst, 6, weekRows.length, 1), sh.getRange(L.detFirst, 6, detN, 1)];
  const mat = sh.getRange(L.matFirst, 2, matRows.length, labels.length), m0 = colLetter_(2) + L.matFirst;
  const matRule = function (cond, bg) {
    return SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(ISNUMBER(' + m0 + '),' + cond + ')').setBackground(bg).setRanges([mat]).build();
  };
  sh.setConditionalFormatRules([
    matRule(m0 + '=1', '#b6d7a8'), matRule(m0 + '>0,' + m0 + '<1', '#ffe599'), matRule(m0 + '=0', '#ea9999'),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=ISEVEN(MATCH($A' + L.weekFirst + ',$A$' + L.sumFirst + ':$A$' + L.sumLast + ',0))')
      .setBackground('#f3f3f3').setRanges([sh.getRange(L.weekFirst, 1, weekRows.length, DATA_COLS)]).build(),
    rule(healthRng, 'On track', '#d9ead3'), rule(healthRng, 'Watch', '#fff2cc'), rule(healthRng, 'Behind', '#f4cccc'),
    rule(statusRng, 'Complete', '#d9ead3'), rule(statusRng, 'Not fully delivered', '#f4cccc'),
    rule(statusRng, 'In progress', '#fff2cc'), rule(statusRng, 'Upcoming', '#eeeeee'),
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setFontColor('#cc0000').setBold(true).setRanges(notDelRng).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($F' + L.weekFirst + '>0,$J' + L.weekFirst + '="")')
      .setBackground('#f4cccc').setRanges([sh.getRange(L.weekFirst, 10, weekRows.length, 1)]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($F' + L.detFirst + '>0,$J' + L.detFirst + '="")')
      .setBackground('#f4cccc').setRanges([sh.getRange(L.detFirst, 10, detN, 1)]).build(),
  ]);

  // ---- widths
  [260, 90, 100, 90, 90, 110, 110, 110, 120, 360].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.setFrozenRows(2);

  // ---- chart (cosmetic: a failure here must not stop the dashboard)
  try {
    const chart = sh.newChart().asColumnChart().setStacked().setNumHeaders(1)
      .addRange(sh.getRange(L.sumHead, 1, tabs.length + 1, 1))
      .addRange(sh.getRange(L.sumHead, 5, tabs.length + 1, 1))
      .addRange(sh.getRange(L.sumHead, 7, tabs.length + 1, 1))
      .setPosition(L.chartTop, 1, 0, 0)
      .setOption('title', 'Delivered vs not delivered, per course').setOption('width', 760).setOption('height', 320).build();
    sh.insertChart(chart);
  } catch (err) { console.log('chart skipped: ' + err); }

  return 'Dashboard built: ' + tabs.length + ' course(s), ' + labels.length + ' week column(s), ' + weekRows.length + ' week row(s).';
}

function buildDashboard() {
  const msg = buildDashboard_(SpreadsheetApp.getActiveSpreadsheet());
  try { SpreadsheetApp.getUi().alert('Dashboard', msg, SpreadsheetApp.getUi().ButtonSet.OK); } catch (err) { console.log(msg); }
  return msg;
}

// ------------------------------------------------------------------ per-course permissions (sheet menu)
function onOpen() {
  SpreadsheetApp.getUi().createMenu('CPR')
    .addItem('Fetch topics from portal', 'fetchFromPortal')
    .addItem('Mark ticked topics on portal', 'markOnPortal')
    .addItem('Check last run', 'checkLastRun')
    .addSeparator()
    .addItem('Build / refresh dashboard', 'buildDashboard')
    .addItem('Apply course permissions', 'applyProtections')
    .addSeparator()
    .addItem('Setup: save GitHub token (owner only)', 'saveGithubToken')
    .addToUi();
}

// ------------------------------------------------------------------ run the tool from the sheet (GitHub Actions)
// The menu asks GitHub to run the workflow .github/workflows/cpr.yml of your repo. The portal login lives only in the
// repo's secrets, never in this sheet. The GitHub token is saved once by the owner (CPR > Setup) in the script's properties.
const GH_OWNER = 'ajaydewangan1100';
const GH_REPO = 'Automation_MBU_CPR';
const GH_WORKFLOW = 'cpr.yml';
const GH_REF = 'main';

// BatchIDs a person may run for: the courses that list their email in FACULTY; everything when unknown / not listed (owner)
function batchesFor_(email) {
  const e = String(email || '').trim().toLowerCase();
  if (!e) return [];
  const own = Object.keys(FACULTY).filter(function (id) {
    return (FACULTY[id] || []).some(function (m) { return String(m).trim().toLowerCase() === e; });
  });
  return own;
}

function ghDispatchBody_(action, batches) {
  if (action !== 'fetch' && action !== 'mark') throw new Error('unknown action ' + action);
  return { ref: GH_REF, inputs: { action: action, batch: (batches || []).join(',') } };
}

function ghUrl_(path) { return 'https://api.github.com/repos/' + GH_OWNER + '/' + GH_REPO + path; }

function ghCall_(method, path, body) {
  const token = PropertiesService.getScriptProperties().getProperty('GH_TOKEN');
  if (!token) throw new Error('GitHub token is not saved yet. The sheet owner must run CPR > Setup: save GitHub token.');
  const opts = { method: method, muteHttpExceptions: true,
                 headers: { Authorization: 'Bearer ' + token, Accept: 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28' } };
  if (body) { opts.contentType = 'application/json'; opts.payload = JSON.stringify(body); }
  const res = UrlFetchApp.fetch(ghUrl_(path), opts);
  return { code: res.getResponseCode(), text: res.getContentText() };
}

function ghExplain_(code) {
  if (code === 401) return 'GitHub rejected the token (expired or wrong). The owner must create a new one and run CPR > Setup: save GitHub token.';
  if (code === 403) return 'The GitHub token is not allowed to do this. It needs "Actions: Read and write" on the repository.';
  if (code === 404) return 'GitHub cannot find the repository or the workflow file (.github/workflows/' + GH_WORKFLOW + '), or the token has no access to it.';
  if (code === 422) return 'GitHub refused the request (the workflow file may be missing on branch ' + GH_REF + ').';
  return 'GitHub answered with error ' + code + '.';
}

function say_(title, msg) {
  try { SpreadsheetApp.getUi().alert(title, msg, SpreadsheetApp.getUi().ButtonSet.OK); } catch (err) { console.log(title + ': ' + msg); }
  return msg;
}

function activeEmail_() { try { return String(Session.getActiveUser().getEmail() || ''); } catch (err) { return ''; } }

function triggerRun_(action) {
  const email = activeEmail_();
  const batches = batchesFor_(email);
  const scope = batches.length ? 'your course(s) (batch ' + batches.join(', ') + ')' : 'ALL courses';
  const what = action === 'mark'
    ? 'This ticks, on the portal, every topic marked Covered for ' + scope + ' that is not marked there yet. It cannot be undone from here.\n\nContinue?'
    : 'This reads the latest topics and marks from the portal into this sheet for ' + scope + '.\n\nContinue?';
  const ui = SpreadsheetApp.getUi();
  if (ui.alert(action === 'mark' ? 'Mark ticked topics on the portal' : 'Fetch topics from the portal', what, ui.ButtonSet.YES_NO) !== ui.Button.YES) return 'cancelled';
  let res;
  try { res = ghCall_('post', '/actions/workflows/' + GH_WORKFLOW + '/dispatches', ghDispatchBody_(action, batches)); }
  catch (err) { return say_('Could not start', String(err && err.message ? err.message : err)); }
  if (res.code !== 204) return say_('Could not start', ghExplain_(res.code));
  PropertiesService.getScriptProperties().setProperty('LAST_TRIGGER',
    JSON.stringify({ at: new Date().getTime(), by: email || 'unknown', action: action, scope: batches.join(',') || 'all' }));
  return say_('Started', (action === 'mark' ? 'Marking' : 'Fetching') + ' started for ' + scope + '. It takes about 2 minutes. ' +
    'Reload the sheet afterwards (Status shows Marked). Use CPR > Check last run to see if it finished.');
}

function fetchFromPortal() { return triggerRun_('fetch'); }
function markOnPortal() { return triggerRun_('mark'); }

function describeRun_(run, tz) {
  if (!run) return 'No run found yet.';
  const when = run.created_at ? Utilities.formatDate(new Date(run.created_at), tz || 'UTC', 'dd MMM yyyy, hh:mm a') : '';
  let state;
  if (run.status !== 'completed') state = run.status === 'queued' ? 'waiting to start' : 'running now';
  else if (run.conclusion === 'success') state = 'finished OK';
  else if (run.conclusion === 'cancelled') state = 'was cancelled';
  else state = 'FAILED (the owner can open the log on GitHub)';
  return 'Last run (' + when + '): ' + state + '.';
}

function checkLastRun() {
  let res;
  try { res = ghCall_('get', '/actions/workflows/' + GH_WORKFLOW + '/runs?per_page=1&event=workflow_dispatch'); }
  catch (err) { return say_('Last run', String(err && err.message ? err.message : err)); }
  if (res.code !== 200) return say_('Last run', ghExplain_(res.code));
  const runs = JSON.parse(res.text).workflow_runs || [];
  let msg = describeRun_(runs[0], SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone());
  const last = PropertiesService.getScriptProperties().getProperty('LAST_TRIGGER');
  if (last) { try { const t = JSON.parse(last); msg += '\nStarted from this sheet by ' + t.by + ' (' + t.action + ', ' + t.scope + ').'; } catch (err) { /* ignore */ } }
  return say_('Last run', msg);
}

// owner only: saves the GitHub token in the script's properties (not in the code, not in the sheet)
function saveGithubToken() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const owner = ss.getOwner && ss.getOwner(), me = activeEmail_();
  if (owner && me && String(owner.getEmail()).toLowerCase() !== me.toLowerCase()) return say_('Owner only', 'Only the sheet owner can save the GitHub token.');
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('GitHub token', 'Paste the fine-grained token (Actions: Read and write on the repo ' + GH_OWNER + '/' + GH_REPO + '):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return 'cancelled';
  const t = String(r.getResponseText() || '').trim();
  if (!/^[A-Za-z0-9_\-]{20,}$/.test(t)) return say_('Not saved', 'That does not look like a GitHub token.');
  PropertiesService.getScriptProperties().setProperty('GH_TOKEN', t);
  return say_('Saved', 'The GitHub token is saved. Faculty can now use CPR > Fetch / Mark.');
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
 * On every course tab only two columns are editable by that course's faculty (FACULTY above): "Covered" and "Reason".
 * Everything else (and the header) is editable by you only. The Dashboard tab is locked to you too.
 * Safe to run again at any time.
 */
function applyProtections() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lines = [];
  const mine = function (p) { return String(p.getDescription()).indexOf('CPR:') === 0; };
  ss.getSheets().forEach(function (sh) {
    if (!isCourseSheet_(sh) || sh.getLastRow() < 2) return;
    ensureReason_(sh);
    const id = String(sh.getRange(2, COL.BATCH).getValue());
    const faculty = (FACULTY[id] || []).filter(function (e) { return /@/.test(e); });
    sh.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(function (p) { if (mine(p)) p.remove(); });
    const max = sh.getMaxRows(), cols = sh.getMaxColumns();
    const owner = 'CPR: locked (owner only)';
    lockRange_(sh.getRange(1, 1, max, COL.TOPIC), [], owner);                                   // Week, Planned, Topic
    lockRange_(sh.getRange(1, COL.COVERED, 1, 1), [], owner);                                   // Covered header
    lockRange_(sh.getRange(1, COL.STATUS, max, COL.BATCH - COL.STATUS + 1), [], owner);          // Status .. BatchID
    lockRange_(sh.getRange(1, COL.REASON, 1, 1), [], owner);                                    // Reason header
    if (cols > COL.REASON) lockRange_(sh.getRange(1, COL.REASON + 1, max, cols - COL.REASON), [], owner);   // anything to the right
    lockRange_(sh.getRange(2, COL.COVERED, max - 1, 1), faculty, 'CPR: Covered column');
    lockRange_(sh.getRange(2, COL.REASON, max - 1, 1), faculty, 'CPR: Reason column');
    lines.push(sh.getName() + ' (batch ' + id + '): ' +
               (faculty.length ? faculty.join(', ') : 'NO faculty set in FACULTY - only you can edit Covered/Reason'));
  });
  const dash = ss.getSheetByName(DASH);
  if (dash) {
    dash.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(function (p) { if (mine(p)) p.remove(); });
    const p = dash.protect().setDescription('CPR: dashboard (owner only)');
    p.addEditor(Session.getEffectiveUser());
    p.removeEditors(p.getEditors());
    if (p.canDomainEdit()) p.setDomainEdit(false);
    lines.push(DASH + ': locked, you only');
  }
  const msg = lines.length ? lines.join('\n') : 'No course tabs yet. Run "node pwtopics.js fetch" first.';
  try { SpreadsheetApp.getUi().alert('Course permissions applied', msg, SpreadsheetApp.getUi().ButtonSet.OK); }
  catch (err) { console.log(msg); }
  return msg;
}
