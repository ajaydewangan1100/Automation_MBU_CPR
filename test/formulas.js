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

// ---------------- 1. course summary (due = planned date today or earlier; not delivered = due and not marked)
const sumA = row(L.sumFirst, 9), sumB = row(L.sumFirst + 1, 9), tot = row(L.total, 9);
const expect = (name, got, want) => want.forEach((w, i) => { if (w !== undefined) check(`${name} col ${i + 1}`, got[i], w); });
//                         Course     Batch Wk Due Del  %   NotDel  ND%   Health
expect('Course A', sumA, ['Course A', '82', 4, 6, 3, 0.5, 3, 0.5, 'Behind']);
expect('Course B', sumB, ['Course B', '83', 2, 5, 2, 0.4, 3, 0.6, 'Behind']);
expect('All courses', tot, ['All courses', '', 6, 11, 5, 5 / 11, 6, 6 / 11, 'Behind']);
check('delivered + not delivered = due, per course', [sumA[4] + sumA[6] === sumA[3], sumB[4] + sumB[6] === sumB[3]].join(), 'true,true');

// ---------------- 2. KPI tiles
expect('KPI', row(L.kpiVal, 6), [2, 11, 5, 5 / 11, 6, 6 / 11]);

// ---------------- 3. data table (course, week, planned, planned#, delivered, not delivered, not due yet, %, status)
const wk = (i) => row(L.weekFirst + i, 9);
expect('A Week 1', wk(0), ['Course A', 'Week 1', serial(-14), 3, 2, 1, 0, 2 / 3, 'Not fully delivered']);
expect('A Week 2', wk(1), ['Course A', 'Week 2', serial(-3), 2, 1, 1, 0, 0.5, 'Not fully delivered']);
expect('A Week 3', wk(2), ['Course A', 'Week 3', serial(0), 1, 0, 1, 0, 0, 'Not fully delivered']);   // C1 is due today and not ticked yet
expect('A Week 4', wk(3), ['Course A', 'Week 4', serial(7), 1, 0, 0, 1, '', 'Upcoming']);   // nothing due yet -> no percentage
expect('B Week 1', wk(4), ['Course B', 'Week 1', serial(-5), 2, 2, 0, 0, 1, 'Complete']);
expect('B Week 2', wk(5), ['Course B', 'Week 2', serial(-1), 3, 0, 3, 0, 0, 'Not fully delivered']);

// ---------------- 3b. the FILTER conditions inside the text formulas (HyperFormula lacks only the TEXTJOIN/UNIQUE/CHOOSECOLS wrappers)
const bound = (f) => f.replace(/\$([A-Z])\$2:\$\1(?![\w$])/g, (m, c) => `$${c}$2:$${c}$400`).replace(/!([A-Z])2:([A-Z])(?![\w$])/g, (m, a, b) => `!${a}2:${b}400`);
const rowsOf = (v) => (Array.isArray(v) ? v : (v && v.message ? [] : [[v]]));   // an error (#N/A) means "no matching rows"
const filt = (f) => rowsOf(hf.calculateFormula("=" + bound(f), D));
const skipAt = (r, c) => skipped.find((x) => x.r === r && x.c === c).f;
const expectReasons = [['Holiday'], [], [], [], [], ['Class rescheduled', 'Mentor unavailable']];
expectReasons.forEach((want, i) => {
  const f = skipAt(L.weekFirst + i, 10).match(/UNIQUE\((FILTER\(.*\))\)\),""\)\)$/)[1];
  const got = [...new Set(filt(f).map((x) => x[0]))];   // UNIQUE() done here
  check(`week row ${i + 1}: reasons selected`, JSON.stringify(got), JSON.stringify(want));
});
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
    det.f, `=IFERROR(SORT(FILTER($A$${e1}:$J$${e2},$A$${e1}:$A$${e2}=$A$${L.detSel}),3,FALSE),"Pick a course in the yellow cell")`);
  check('detail dropdown defaults to the first course', dash.cells.get(`${L.detSel},1`), 'Course A');
  check('detail block reserves a row for every week of the longest course', L.detLast - L.detFirst + 1, 4);
  check('blocks do not overlap and run top to bottom',
    [L.kpiVal < L.sumTitle, L.total < L.matTitle, L.matLast < L.detTitle, L.detLast < L.weekTitle].every(Boolean), true);
  // simulate the detail query on the engine rows: newest planned date first, only the picked course
  const eng = []; for (let i = 0; i < 6; i++) eng.push({ course: val(L.weekFirst + i, 1), week: val(L.weekFirst + i, 2), date: val(L.weekFirst + i, 3) });
  const picked = eng.filter((x) => x.course === 'Course A').sort((a, b) => b.date - a.date).map((x) => x.week);
  check('detail order for Course A = newest week first', picked.join(), 'Week 4,Week 3,Week 2,Week 1');
  check('data table keeps every course block contiguous', eng.map((x) => x.course).join(), 'Course A,Course A,Course A,Course A,Course B,Course B');
}

// ---------------- 3d. percentage audit: every percentage on the Dashboard must agree with its counts and with each other
{
  const near = (a, b) => (a === '' && b === '') || (typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) < 1e-12);
  const labelsRow = row(L.matHead, 5).slice(1);
  let allOk = true; const sums = { A: [0, 0], B: [0, 0] };
  for (let i = 0; i < 6; i++) {
    const r = row(L.weekFirst + i, 9), [course, week, , planned, del, notDel, notYet, pct] = r;
    const due = del + notDel;
    if (!near(pct, due === 0 ? '' : del / due)) { allOk = false; console.log('week % wrong', r); }
    if (planned !== del + notDel + notYet) { allOk = false; console.log('week counts do not add up', r); }
    const mrow = course === 'Course A' ? L.matFirst : L.matFirst + 1;
    const m = val(mrow, 2 + labelsRow.indexOf(week));
    if (!near(m, pct)) { allOk = false; console.log('matrix differs from week table', course, week, m, pct); }
    const k = course === 'Course A' ? 'A' : 'B'; sums[k][0] += del; sums[k][1] += notDel;
  }
  check('every week %: delivered / (delivered + not delivered); counts add up; matrix = week table', allOk, true);
  [['A', L.sumFirst], ['B', L.sumFirst + 1]].forEach(([k, r]) => {
    const [name, , , d, e, ep, g, gp] = row(r, 8);
    check(`Course ${k}: summary delivered / not delivered equal the sum of its weeks`, [e, g].join(), sums[k].join());
    check(`Course ${k}: topics planned = delivered + not delivered; % add up to 100%`, [d === e + g, near(ep + gp, 1), near(ep, e / d), near(gp, g / d)].join(), 'true,true,true,true');
  });
  const t = row(L.total, 8);
  check('total row: sums and percentages', [t[3] === 11, near(t[5], t[4] / t[3]), near(t[7], t[6] / t[3]), near(t[5] + t[7], 1)].join(), 'true,true,true,true');
  const kp = row(L.kpiVal, 6);
  check('KPI tiles equal the total row', kp.join(), [2, t[3], t[4], t[5], t[6], t[7]].join());
}

// ---------------- 5. live edits: marking a topic updates everything immediately
const idxA3 = (() => { for (let r = 2; r <= tab('Course A').getLastRow(); r++) if (tab('Course A').getRange(r, 3).getValue() === 'A3') return r; })();
hf.setCellContents({ sheet: hf.getSheetId('Course A'), row: idxA3 - 1, col: 4 }, [['Marked']]);
hf.setCellContents({ sheet: hf.getSheetId('Course A'), row: idxA3 - 1, col: 5 }, [[serial(-1, 12, 0)]]);
check('after marking A3: Course A not delivered 3 -> 2', val(L.sumFirst, 7), 2);
check('after marking A3: delivered 3 -> 4', val(L.sumFirst, 5), 4);
check('after marking A3: Week 1 now Complete', val(L.weekFirst, 9), 'Complete');
check('after marking A3: matrix Week 1 = 100%', val(L.matFirst, 2), 1);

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
check('Google-only formulas present: 6 week rows (reasons) + 1 header + 1 course detail = 8', skipped.length, 8);
const reasonF = skipped.find((s) => s.r === L.weekFirst && s.c === 10).f;
check('reasons formula = TEXTJOIN(UNIQUE(FILTER(Reason col, week, not delivered, past date, reason given)))',
  /TEXTJOIN\("; ",TRUE,UNIQUE\(FILTER\('Course A'!\$I\$2:\$I,'Course A'!\$A\$2:\$A=\$B\d+,'Course A'!\$E\$2:\$E<>"Marked",'Course A'!\$E\$2:\$E<>"Not on portal",'Course A'!\$B\$2:\$B<=TODAY\(\),'Course A'!\$I\$2:\$I<>""\)\)\)/.test(reasonF), true);

console.log(`${passed} formula checks passed, ${failures.length} failed`);
if (failures.length) process.exit(1);
