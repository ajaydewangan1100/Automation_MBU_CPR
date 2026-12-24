// Evaluates the Dashboard's generated formulas with HyperFormula (a spreadsheet engine) against data whose
// correct answers are worked out by hand below. HyperFormula 2.x cannot run TEXTJOIN / UNIQUE / CHOOSECOLS /
// array literals, so those few formulas get a syntax + reference lint instead (see bottom).
const { loadCode } = require('./fake_sheets');
let HyperFormula;
try { ({ HyperFormula } = require('hyperformula')); } catch { console.log('Dashboard formula test skipped: run "npm install" to get the dev dependency hyperformula'); process.exit(0); }

let passed = 0; const failures = [];
const near = (a, b) => (typeof a === 'number' && typeof b === 'number' ? Math.abs(a - b) < 1e-6 : a === b || (/^\d+$/.test(String(b)) && String(a) === String(b)));   // HyperFormula reads the text "82" as a number
function check(name, got, want) {
  if (near(got, want)) { passed++; return; }
  failures.push(name); console.log(`  FAIL: ${name}  got ${JSON.stringify(got)}  want ${JSON.stringify(want)}`);
}

// ---------------- scenario (dates relative to today, local midnight = what HyperFormula's TODAY() uses)
const p2 = (n) => String(n).padStart(2, '0');
const day = (off) => { const d = new Date(); d.setHours(0, 0, 0, 0); d.setDate(d.getDate() + off); return d; };
const isoD = (off) => { const d = day(off); return `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())}`; };
const isoDT = (off, hm) => `${isoD(off)} ${hm}`;
const serial = (off, h = 0, m = 0) => { const d = day(off); return (Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), h, m) - Date.UTC(1899, 11, 30)) / 86400000; };
const it = (week, topic, status, off, markedAt = '') => ({ week, topic, status, planned: isoD(off), markedAt });

const A = [
  it('Week 1', 'A1', 'Marked', -14, isoDT(-14, '10:00')),      // on time
  it('Week 1', 'A2', 'Marked', -14, isoDT(-12, '15:30')),      // 2 days late
  it('Week 1', 'A3', 'Pending', -14),                          // overdue, reason Holiday
  it('Week 2', 'B1', 'Marked', -3, isoDT(-3, '09:15')),        // on time
  it('Week 2', 'B2', 'Pending', -3),                           // overdue, no reason
  it('Week 2', 'B3', 'Pending', -3),                           // will be flagged "Not on portal"
  it('Week 3', 'C1', 'Pending', 0),                            // due today
  it('Week 4', 'D1', 'Locked', 7),                             // upcoming
];
const Bc = [
  it('Week 1', 'X1', 'Marked', -5, isoDT(-5, '11:00')),        // on time
  it('Week 1', 'X2', 'Marked', -5, isoDT(-2, '18:00')),        // 3 days late
  it('Week 2', 'Y1', 'Pending', -1), it('Week 2', 'Y2', 'Pending', -1), it('Week 2', 'Y3', 'Pending', -1),
];

const g = loadCode('tok');
const sync = (items82) => g.call({ token: 'tok', action: 'sync', batches: [
  { batchId: '82', course: 'Course A', items: items82 }, { batchId: '83', course: 'Course B', items: Bc }] });
sync(A);
sync(A.filter((x) => x.topic !== 'B3'));   // B3 vanished from the portal -> "Not on portal"
const tab = (name) => g.ss.getSheetByName(name);
const setReason = (name, topic, text) => {
  const sh = tab(name);
  for (let r = 2; r <= sh.getLastRow(); r++) if (sh.getRange(r, 3).getValue() === topic) { sh.getRange(r, 9).setValue(text); return; }
  throw new Error('topic not found ' + topic);
};
setReason('Course A', 'A3', 'Holiday');
setReason('Course B', 'Y1', 'Class rescheduled'); setReason('Course B', 'Y2', 'Mentor unavailable'); setReason('Course B', 'Y3', 'Class rescheduled');
check('B3 flagged Not on portal', tab('Course A').getRange(7, 5).getValue(), 'Not on portal');

g.run('buildDashboard_')(g.ss);
const dash = tab('Dashboard');
const L = g.run('dashLayout_')(2, 6, 4);

// ---------------- feed everything to HyperFormula
const isDate = (v) => Object.prototype.toString.call(v) === '[object Date]';
const toSerial = (d) => (Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes()) - Date.UTC(1899, 11, 30)) / 86400000;
const UNSUPPORTED = /TEXTJOIN|UNIQUE|CHOOSECOLS|VSTACK|SORT\(|\{|TEXT\(/;   // evaluated by Google Sheets only
const skipped = [];
function grid(sh, isDash) {
  const R = sh.getLastRow(), C = Math.max(sh.getLastColumn(), 1), out = [];
  for (let r = 1; r <= R; r++) {
    const row = [];
    for (let c = 1; c <= C; c++) {
      let v = sh.cells.get(`${r},${c}`);
      if (v === undefined || v === '') v = null;
      else if (isDate(v)) v = toSerial(v);
      else if (isDash && typeof v === 'string' && v[0] === '=') {
        if (UNSUPPORTED.test(v)) { skipped.push({ r, c, f: v }); v = null; }
        else v = v.replace(/\$([A-Z])\$2:\$\1(?![\w$])/g, (m, col) => `$${col}$2:$${col}$400`);   // HyperFormula has no open-ended ranges
      }
      row.push(v);
    }
    out.push(row);
  }
  return out;
}
const sheets = {};
g.ss.getSheets().forEach((sh) => { sheets[sh.getName()] = grid(sh, sh.getName() === 'Dashboard'); });
const hf = HyperFormula.buildFromSheets(sheets, { licenseKey: 'gpl-v3' });
const D = hf.getSheetId('Dashboard');
const val = (r, c) => { const v = hf.getCellValue({ sheet: D, row: r - 1, col: c - 1 }); return v === null || v === undefined ? '' : (v && v.message ? 'ERR:' + v.message : v); };
const row = (r, n) => Array.from({ length: n }, (_, i) => val(r, i + 1));

// ---------------- 1. course summary
const sumA = row(L.sumFirst, 16), sumB = row(L.sumFirst + 1, 16), tot = row(L.total, 16);
const expect = (name, got, want) => want.forEach((w, i) => { if (w !== undefined) check(`${name} col ${i + 1}`, got[i], w); });
//                         Course     Batch Wk Due Del  %   Ovd Tdy Up  On Late Delay          RsnY RsnN Last                 Health
expect('Course A', sumA, ['Course A', '82', 4, 6, 3, 0.5, 2, 1, 1, 2, 1, 2 / 3, 1, 1, serial(-3, 9, 15), 'Behind']);
expect('Course B', sumB, ['Course B', '83', 2, 5, 2, 0.4, 3, 0, 0, 1, 1, 1.5, 3, 0, serial(-2, 18, 0), 'Behind']);
expect('All courses', tot, ['All courses', '', 6, 11, 5, 5 / 11, 5, 1, 1, 3, 2, '', 4, 1, serial(-2, 18, 0), 'Behind']);

// ---------------- 2. KPI tiles
expect('KPI', row(8, 8), [2, 11, 5, 5 / 11, 5, 0.8, 0.6, 2]);

// ---------------- 3. week by week (course, week, planned, planned#, delivered, overdue, pending, %, last delivered, on time, late, status)
const wk = (i) => row(L.weekFirst + i, 12);
expect('A Week 1', wk(0), ['Course A', 'Week 1', serial(-14), 3, 2, 1, 0, 2 / 3, serial(-12, 15, 30), 1, 1, 'Not fully delivered']);
expect('A Week 2', wk(1), ['Course A', 'Week 2', serial(-3), 2, 1, 1, 0, 0.5, serial(-3, 9, 15), 1, 0, 'Not fully delivered']);
expect('A Week 3', wk(2), ['Course A', 'Week 3', serial(0), 1, 0, 0, 1, 0, '', 0, 0, 'In progress']);
expect('A Week 4', wk(3), ['Course A', 'Week 4', serial(7), 1, 0, 0, 1, 0, '', 0, 0, 'Upcoming']);
expect('B Week 1', wk(4), ['Course B', 'Week 1', serial(-5), 2, 2, 0, 0, 1, serial(-2, 18, 0), 1, 1, 'Complete']);
expect('B Week 2', wk(5), ['Course B', 'Week 2', serial(-1), 3, 0, 3, 0, 0, '', 0, 0, 'Not fully delivered']);

// ---------------- 3b. the FILTER conditions inside the text formulas (HyperFormula lacks only the TEXTJOIN/UNIQUE/CHOOSECOLS wrappers)
const bound = (f) => f.replace(/\$([A-Z])\$2:\$\1(?![\w$])/g, (m, c) => `$${c}$2:$${c}$400`).replace(/!([A-Z])2:([A-Z])(?![\w$])/g, (m, a, b) => `!${a}2:${b}400`);
const rowsOf = (v) => (Array.isArray(v) ? v : (v && v.message ? [] : [[v]]));   // an error (#N/A) means "no matching rows"
const filt = (f) => rowsOf(hf.calculateFormula("=" + bound(f), D));
const skipAt = (r, c) => skipped.find((x) => x.r === r && x.c === c).f;
const expectTopics = [['A3'], ['B2'], [], [], [], ['Y1', 'Y2', 'Y3']];
const expectReasons = [['Holiday'], [], [], [], [], ['Class rescheduled', 'Mentor unavailable']];
expectTopics.forEach((want, i) => {
  const f = skipAt(L.weekFirst + i, 13).match(/TRUE,(FILTER\(.*\))\),""\)\)$/)[1];
  check(`week row ${i + 1}: not-delivered topics selected`, JSON.stringify(filt(f).map((x) => x[0])), JSON.stringify(want));
});
expectReasons.forEach((want, i) => {
  const f = skipAt(L.weekFirst + i, 14).match(/UNIQUE\((FILTER\(.*\))\)\),""\)\)$/)[1];
  const got = [...new Set(filt(f).map((x) => x[0]))];   // UNIQUE() done here
  check(`week row ${i + 1}: reasons selected`, JSON.stringify(got), JSON.stringify(want));
});
{ // the all-courses not-delivered list: evaluate its FILTER once per course tab (the array literal stacks them)
  const f = skipped.find((x) => /CHOOSECOLS/.test(x.f)).f;
  const inner = f.match(/CHOOSECOLS\((FILTER\(.*\)),7,1,2,3,5,9\)/)[1];
  const forTab = (n) => inner.replace(/\{('[^']+'![A-Z]\d+:[A-Z]);('[^']+'![A-Z]\d+:[A-Z])\}/g, (m, a, b) => (n === 0 ? a : b));
  // HyperFormula's FILTER wants 1-column sources, so evaluate the same conditions once per column A..I and zip the columns back together
  const byCol = (n) => { const base = forTab(n); const cols = 'ABCDEFGHI'.split('').map((c) => filt(base.replace(/^FILTER\(('[^']+')!A2:I,/, (m, t) => `FILTER(${t}!${c}2:${c},`)).map((x) => x[0])); return cols[0].map((_, i) => cols.map((col) => col[i])); };
  const a = byCol(0), b = byCol(1);
  check('overdue list: Course A rows (A3, B2)', JSON.stringify(a.map((x) => [x[6], x[0], x[2], x[4], x[8] == null ? '' : x[8]])), JSON.stringify([['Course A', 'Week 1', 'A3', 'Pending', 'Holiday'], ['Course A', 'Week 2', 'B2', 'Pending', '']]));
  check('overdue list: Course B rows (Y1, Y2, Y3) with reasons', JSON.stringify(b.map((x) => [x[2], x[8]])), JSON.stringify([['Y1', 'Class rescheduled'], ['Y2', 'Mentor unavailable'], ['Y3', 'Class rescheduled']]));
  check('overdue list: nothing marked / future / removed leaks in', a.length + b.length, 5);
}

// ---------------- 3c. week matrix (course x week) and course detail
expect('matrix header', row(L.matHead, 5), ['Course', 'Week 1', 'Week 2', 'Week 3', 'Week 4']);
expect('matrix Course A', row(L.matFirst, 5), ['Course A', 2 / 3, 0.5, 0, '']);          // W3: C1 due today, not delivered -> 0%; W4 nothing due -> blank
expect('matrix Course B', row(L.matFirst + 1, 5), ['Course B', 1, 0, '', '']);           // B has no Week 3 / 4 -> blank
check('matrix has no cells beyond the last week', val(L.matFirst, 6), '');
{
  const det = skipped.find((x) => x.r === L.detFirst && x.c === 1);
  check('course detail formula exists at the first detail row', !!det, true);
  const e1 = L.weekFirst, e2 = L.weekLast;
  check('course detail = SORT(FILTER(data table, course = picked cell), planned date, newest first)',
    det.f, `=IFERROR(SORT(FILTER($A$${e1}:$N$${e2},$A$${e1}:$A$${e2}=$A$${L.detSel}),3,FALSE),"Pick a course in the yellow cell")`);
  check('detail dropdown defaults to the first course', dash.cells.get(`${L.detSel},1`), 'Course A');
  check('detail block reserves a row for every week of the longest course', L.detLast - L.detFirst + 1, 4);
  check('blocks do not overlap and run top to bottom',
    [L.total < L.chartTop, L.chartTop + 18 <= L.matTitle, L.matLast < L.detTitle, L.detLast < L.ovTitle, L.ovFirst + 1000 < L.weekTitle].every(Boolean), true);
  // simulate the detail query on the engine rows: newest planned date first, only the picked course
  const eng = []; for (let i = 0; i < 6; i++) eng.push({ course: val(L.weekFirst + i, 1), week: val(L.weekFirst + i, 2), date: val(L.weekFirst + i, 3) });
  const picked = eng.filter((x) => x.course === 'Course A').sort((a, b) => b.date - a.date).map((x) => x.week);
  check('detail order for Course A = newest week first', picked.join(), 'Week 4,Week 3,Week 2,Week 1');
  check('data table keeps every course block contiguous', eng.map((x) => x.course).join(), 'Course A,Course A,Course A,Course A,Course B,Course B');
}

// ---------------- 4. settings move the results (grace days, risk threshold)
hf.setCellContents({ sheet: D, row: 3, col: 2 }, [[2]]);      // C4 grace = 2 days: A2 (2 days late) is now on time
check('grace 2: Course A on time', val(L.sumFirst, 10), 3); check('grace 2: Course A late', val(L.sumFirst, 11), 0);
check('grace 2: Course B still has 1 late (3 days)', val(L.sumFirst + 1, 11), 1);
hf.setCellContents({ sheet: D, row: 4, col: 2 }, [[0.5]]);    // C5 risk = 50%: A 2/6=33% -> Watch, B 3/5=60% -> Behind
check('risk 50%: Course A Watch', val(L.sumFirst, 16), 'Watch'); check('risk 50%: Course B Behind', val(L.sumFirst + 1, 16), 'Behind');

// ---------------- 5. live edits: marking a topic updates everything immediately
const idxA3 = (() => { for (let r = 2; r <= tab('Course A').getLastRow(); r++) if (tab('Course A').getRange(r, 3).getValue() === 'A3') return r; })();
hf.setCellContents({ sheet: hf.getSheetId('Course A'), row: idxA3 - 1, col: 4 }, [['Marked']]);
hf.setCellContents({ sheet: hf.getSheetId('Course A'), row: idxA3 - 1, col: 5 }, [[serial(-1, 12, 0)]]);
check('after marking A3: Course A overdue 2 -> 1', val(L.sumFirst, 7), 1);
check('after marking A3: delivered 3 -> 4', val(L.sumFirst, 5), 4);
check('after marking A3: Week 1 now Complete', val(L.weekFirst, 12), 'Complete');

// ---------------- 6. lint the formulas HyperFormula cannot run (Google-only functions)
const names = new Set(g.ss.getSheets().map((s) => s.getName()));
const balanced = (f) => {
  let depth = 0, braces = 0, inStr = false, inQuote = false;
  for (const ch of f) {
    if (ch === '"' && !inQuote) inStr = !inStr;
    else if (ch === "'" && !inStr) inQuote = !inQuote;
    else if (!inStr && !inQuote) { if (ch === '(') depth++; else if (ch === ')') depth--; else if (ch === '{') braces++; else if (ch === '}') braces--; }
    if (depth < 0 || braces < 0) return false;
  }
  return depth === 0 && braces === 0 && !inStr && !inQuote;
};
const all = []; for (const [k, c] of dash.cells) if (typeof c === 'string' && c[0] === '=') all.push(c);
check('every formula has balanced (), {}, quotes', all.filter((f) => !balanced(f)).length, 0);
check('no formula contains undefined/null/NaN', all.filter((f) => /undefined|null|NaN/.test(f)).length, 0);
check('every sheet reference points to an existing tab', all.flatMap((f) => [...f.matchAll(/'((?:[^']|'')+)'!/g)].map((m) => m[1].replace(/''/g, "'"))).filter((n) => !names.has(n)).length, 0);
check('Google-only formulas present: 6 week rows x 2 (topics, reasons) + 1 overdue list + 1 header + 1 course detail = 15', skipped.length, 15);
const ovl = skipped.find((s) => /CHOOSECOLS/.test(s.f));
check('overdue list is at the first list row, col A, with the 6 expected columns', [ovl.r, ovl.c, /,7,1,2,3,5,9\)/.test(ovl.f)].join(), [L.ovFirst, 1, true].join());
check('overdue list stacks both course tabs with matching ranges', /\{'Course A'!A2:I;'Course B'!A2:I\}/.test(ovl.f) && /\{'Course A'!C2:C;'Course B'!C2:C\}<>""/.test(ovl.f), true);
const reasonF = skipped.find((s) => s.r === L.weekFirst && s.c === 14).f;
check('reasons formula = TEXTJOIN(UNIQUE(FILTER(Reason col, week, not delivered, past date, reason given)))',
  /TEXTJOIN\("; ",TRUE,UNIQUE\(FILTER\('Course A'!\$I\$2:\$I,'Course A'!\$A\$2:\$A=\$B\d+,'Course A'!\$E\$2:\$E<>"Marked",'Course A'!\$E\$2:\$E<>"Not on portal",'Course A'!\$B\$2:\$B<TODAY\(\),'Course A'!\$I\$2:\$I<>""\)\)\)/.test(reasonF), true);

console.log(`${passed} formula checks passed, ${failures.length} failed`);
if (failures.length) process.exit(1);
