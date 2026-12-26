// npm test  - unit tests for the sheet receiver + end-to-end run of the real CLI against a mock portal.
// Never touches your real portal, sheet, .env login or state.json.
const assert = require('assert');
const http = require('http');
const os = require('os');
const fs = require('fs');
const path = require('path');
const { spawn } = require('child_process');
const { loadCode } = require('./fake_sheets');

let passed = 0; const failures = [];
function check(name, cond, extra) {
  if (cond) { passed++; return; }
  failures.push(name + (extra !== undefined ? '  -> ' + JSON.stringify(extra) : ''));
  console.log('  FAIL: ' + name + (extra !== undefined ? '  -> ' + JSON.stringify(extra) : ''));
}
const eq = (name, a, b) => check(name, JSON.stringify(a) === JSON.stringify(b), { got: a, want: b });

// ---------------------------------------------------------------- helpers shared by both parts
const p2 = (n) => String(n).padStart(2, '0');
const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
function istDate(offsetDays = 0) {
  const d = new Date(Date.now() + 5.5 * 3600e3 + offsetDays * 86400e3);
  return { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate(), h: d.getUTCHours(), mi: d.getUTCMinutes() };
}
const iso = (o) => `${o.y}-${p2(o.m)}-${p2(o.d)}`;
const plannedText = (o) => `Planned: Friday, ${o.d} ${MON[o.m - 1]} ${o.y} · 10:00 am – 03:00 pm`;
const nowText = () => { const o = istDate(0); const h12 = o.h % 12 || 12; return `${o.d} ${MON[o.m - 1]} ${o.y}, ${p2(h12)}:${p2(o.mi)} ${o.h >= 12 ? 'pm' : 'am'}`; };
const isDate = (v) => Object.prototype.toString.call(v) === '[object Date]';   // Code.gs runs in its own vm realm
const fmtD = (v) => (isDate(v) ? `${v.getFullYear()}-${p2(v.getMonth() + 1)}-${p2(v.getDate())}` : v);
const fmtDT = (v) => (isDate(v) ? `${fmtD(v)} ${p2(v.getHours())}:${p2(v.getMinutes())}` : v);

function tab(ss, name) {   // sheet -> array of row objects
  const sh = ss.getSheetByName(name);
  if (!sh) return null;
  const out = [];
  for (let r = 2; r <= sh.getLastRow(); r++) {
    const v = sh.getRange(r, 1, 1, 8).getValues()[0];
    if (v[0] === '' && v[2] === '') continue;
    out.push({ row: r, week: v[0], planned: fmtD(v[1]), topic: v[2], covered: v[3], status: v[4], marked: fmtDT(v[5]), course: v[6], batch: v[7] });
  }
  return out;
}
const find = (rows, week, topic, n = 1) => rows.filter((x) => x.week === week && x.topic === topic)[n - 1];

// ================================================================ PART 1: unit tests (Code.gs logic)
function unit() {
  console.log('Unit tests');
  const g = loadCode();
  const m = g.run('mergeBatch_');
  const item = (week, topic, status = 'Pending', planned = '2026-12-10', markedAt = '') => ({ week, topic, status, planned, markedAt });

  // fresh batch, duplicate topic names keep separate rows
  let r = m([], [item('Week 1', 'Recap'), item('Week 1', 'Recap'), item('Week 1', 'X')]);
  eq('fresh: 3 rows added', [r.added, r.rows.length], [3, 3]);

  // existing rows are never removed, new ones are appended after them
  const existing = [
    { rowNum: 2, week: 'Week 1', topic: 'Recap', planned: '', covered: true, status: 'Pending', marked: '' },
    { rowNum: 3, week: 'Week 1', topic: 'Old topic', planned: '', covered: false, status: 'Pending', marked: '' },
    { rowNum: 4, week: 'Week 0', topic: 'Other week', planned: '', covered: false, status: 'Pending', marked: '' },
  ];
  r = m(existing, [item('Week 1', 'Recap'), item('Week 1', 'Recap'), item('Week 2', 'New')]);
  eq('append: kept 3 + 2 new = 5 rows', r.rows.length, 5);
  eq('append: counts', [r.added, r.updated, r.missing], [2, 0, 1]);
  eq('append: old row order untouched', r.rows.slice(0, 3).map((x) => x.topic), ['Recap', 'Old topic', 'Other week']);
  eq('append: faculty tick kept', r.rows[0].covered, true);
  eq('flag: vanished topic in a scanned week', r.rows[1].status, 'Not on portal');
  eq('flag: unscanned week left alone', r.rows[2].status, 'Pending');
  check('2nd duplicate "Recap" appended as its own row', r.rows[3].isNew && r.rows[3].topic === 'Recap');

  // marked on portal -> Covered true, MarkedAt set; unticked on portal -> Covered reset
  r = m([{ rowNum: 2, week: 'W', topic: 'T', planned: '', covered: false, status: 'Pending', marked: '' }], [item('W', 'T', 'Marked', '2026-12-10', '2026-12-14 13:16')]);
  eq('marked: status/covered/changed', [r.rows[0].status, r.rows[0].covered, r.rows[0].coveredChanged, r.updated], ['Marked', true, true, 1]);
  eq('marked: MarkedAt parsed', fmtDT(r.rows[0].marked), '2026-12-14 13:16');
  r = m([{ rowNum: 2, week: 'W', topic: 'T', planned: '', covered: true, status: 'Marked', marked: 'x' }], [item('W', 'T', 'Pending')]);
  eq('unticked on portal: Pending, covered reset, MarkedAt cleared', [r.rows[0].status, r.rows[0].covered, r.rows[0].marked], ['Pending', false, '']);
  r = m([{ rowNum: 2, week: 'W', topic: 'T', planned: '', covered: true, status: 'Pending', marked: '' }], [item('W', 'T', 'Pending')]);
  eq('faculty tick on a pending topic is preserved', [r.rows[0].covered, r.rows[0].coveredChanged], [true, false]);
  r = m([{ rowNum: 2, week: 'W', topic: 'T', planned: '', covered: false, status: 'Marked', marked: '' }], []);
  eq('empty portal read changes nothing', [r.rows.length, r.rows[0].status, r.missing], [1, 'Marked', 0]);
  r = m([{ rowNum: 2, week: 'W', topic: 'T', planned: '', covered: false, status: 'Marked', marked: '' }], [item('W', 'Other')]);
  eq('Marked row is never downgraded to "Not on portal"', r.rows[0].status, 'Marked');
  r = m([{ rowNum: 2, week: ' WEEK 1 ', topic: 'Case   Study', planned: '', covered: false, status: 'Pending', marked: '' }], [item('Week 1', 'case study')]);
  eq('keys ignore case and spacing', [r.added, r.rows.length], [0, 1]);

  // sheet-level behaviour through the real doPost
  let res = g.call({ token: 'tok', action: 'sync', batches: [
    { batchId: '1', course: 'Same Name', items: [item('Week 1', 'a')] },
    { batchId: '2', course: 'Same Name', items: [item('Week 1', 'b')] },
    { batchId: '3', course: 'Weird: [name]/?*', items: [item('Week 1', 'c')] },
    { batchId: '4', course: 'Empty', items: [] },
    { batchId: '', course: 'No id', items: [item('Week 1', 'z')] },
  ] });
  eq('sync ok', res.ok, true);
  const names = g.ss.getSheets().map((s) => s.getName());
  eq('same course name -> unique tabs, bad chars removed, empty batch creates no tab', names, ['Sheet1', 'Same Name', 'Same Name (2)', 'Weird name', ]);
  check('batch without id reported as error, others unaffected', res.results[4].error && !res.results[0].error, res.results[4]);
  eq('sheet found by BatchID even after rename (no duplicate)', (() => {
    g.ss.getSheetByName('Same Name').name = 'Renamed';
    g.call({ token: 'tok', action: 'sync', batches: [{ batchId: '1', course: 'Same Name', items: [item('Week 1', 'a'), item('Week 2', 'a2')] }] });
    return [g.ss.getSheets().length, tab(g.ss, 'Renamed').length];
  })(), [4, 2]);
  const lay = g.run('dashLayout_')(2, 6, 4);
  eq('dashboard layout is consistent', [lay.kpiVal, lay.sumFirst, lay.sumLast, lay.total, lay.weekFirst, lay.weekLast], [5, 9, 10, 11, 32, 37]);
  eq('dashboard blocks top to bottom: matrix, detail, data table', [lay.matHead, lay.matFirst, lay.matLast, lay.detSel, lay.detFirst, lay.detLast, lay.weekTitle],
     [16, 17, 18, 22, 24, 27, 30]);
  { // ---- run from the sheet menu (GitHub Actions): token handling, scope per person, confirmation, error messages
    const h = loadCode('tok'); const sb = h.sandbox;
    h.run("Object.assign(FACULTY, { '82': ['A@x.com'], '83': ['b@x.com', 'a@x.com'] })");
    h.ss.getOwner = () => ({ getEmail: () => 'owner@test' });
    eq('scope: a faculty may run only the courses that list them (case-insensitive)', [h.run("batchesFor_('a@X.com')"), h.run("batchesFor_('b@x.com')"), h.run("batchesFor_('nobody@x.com')"), h.run("batchesFor_('')")], [['82', '83'], ['83'], [], []]);
    eq('dispatch body', h.run("ghDispatchBody_('mark', ['82','83'])"), { ref: 'main', inputs: { action: 'mark', batch: '82,83' } });
    check('dispatch body refuses unknown actions', (() => { try { h.run("ghDispatchBody_('rm', [])"); return false; } catch (e) { return true; } })());
    sb.__me = 'a@x.com'; h.run('fetchFromPortal')();
    check('no token saved: nothing is sent, the person is told', sb.__fetches.length === 0 && /token is not saved/.test(sb.__alerts[sb.__alerts.length - 1]), sb.__alerts.join('//'));
    sb.__promptText = 'ghp_abcdefghijklmnopqrstuvwxyz0123456789'; sb.__me = 'a@x.com'; h.run('saveGithubToken')();
    check('only the owner can save the token', !sb.__props.has('GH_TOKEN') && /Only the sheet owner/.test(sb.__alerts[sb.__alerts.length - 1]));
    sb.__me = 'owner@test'; sb.__promptText = 'not a token!'; h.run('saveGithubToken')();
    check('rubbish is not saved as a token', !sb.__props.has('GH_TOKEN'));
    sb.__promptText = 'github_pat_11ABCDEFG0abcdefghijklmnopqrstuvwxyz'; h.run('saveGithubToken')();
    check('owner saves a real-looking token', sb.__props.get('GH_TOKEN') === 'github_pat_11ABCDEFG0abcdefghijklmnopqrstuvwxyz');
    sb.__me = 'a@x.com'; sb.__alerts.length = 0; h.run('fetchFromPortal')();
    const f1 = sb.__fetches[0];
    check('fetch: one POST to the workflow dispatch endpoint', sb.__fetches.length === 1 && f1.url === 'https://api.github.com/repos/ajaydewangan1100/Automation_MBU_CPR/actions/workflows/cpr.yml/dispatches' && f1.opts.method === 'post', JSON.stringify(f1));
    eq('fetch: body scoped to this faculty\'s courses', JSON.parse(f1.opts.payload), { ref: 'main', inputs: { action: 'fetch', batch: '82,83' } });
    check('fetch: token sent as Bearer header, API version set', f1.opts.headers.Authorization === 'Bearer github_pat_11ABCDEFG0abcdefghijklmnopqrstuvwxyz' && f1.opts.headers['X-GitHub-Api-Version'] === '2022-11-28');
    check('confirmation shown first, then "Started"', /batch 82, 83/.test(sb.__alerts[0]) && /Started/.test(sb.__alerts[1]), sb.__alerts.join('//'));
    check('who started it is remembered', JSON.parse(sb.__props.get('LAST_TRIGGER')).by === 'a@x.com');
    sb.__fetches.length = 0; sb.__answer = 'NO'; h.run('markOnPortal')();
    check('answering No sends nothing', sb.__fetches.length === 0);
    sb.__answer = 'YES'; sb.__me = 'owner@test'; sb.__alerts.length = 0; h.run('markOnPortal')();
    eq('mark by the owner: all courses, action mark', JSON.parse(sb.__fetches[0].opts.payload).inputs, { action: 'mark', batch: '' });
    check('mark warns before it ticks on the portal', /ALL courses/.test(sb.__alerts[0]) && /cannot be undone/.test(sb.__alerts[0]));
    [[401, /rejected the token/], [403, /Actions: Read and write/], [404, /cannot find the repository/], [422, /refused/], [500, /error 500/]].forEach(([code, re]) => {
      sb.__ghReply = () => ({ code }); sb.__alerts.length = 0; h.run('fetchFromPortal')();
      check('GitHub ' + code + ' explained in plain words', re.test(sb.__alerts[sb.__alerts.length - 1]), sb.__alerts.join('//'));
    });
    const run = (o) => Object.assign({ status: 'completed', conclusion: 'success', created_at: '2026-12-26T06:00:00Z' }, o);
    sb.__ghReply = () => ({ code: 200, text: JSON.stringify({ workflow_runs: [run()] }) });
    sb.__alerts.length = 0; h.run('checkLastRun')();
    check('last run: finished OK + who started it', /finished OK/.test(sb.__alerts[0]) && /by owner@test/.test(sb.__alerts[0]), sb.__alerts.join('//'));
    eq('describe: states', [run({ status: 'in_progress', conclusion: null }), run({ status: 'queued', conclusion: null }), run({ conclusion: 'failure' }), run({ conclusion: 'cancelled' }), null].map((r) => h.run('describeRun_')(r).replace(/\(FMT\(.*?\)\)/, '(T)')),
       ['Last run (T): running now.', 'Last run (T): waiting to start.', 'Last run (T): FAILED (the owner can open the log on GitHub).', 'Last run (T): was cancelled.', 'No run found yet.']);
    sb.__ghReply = () => ({ code: 200, text: '{"workflow_runs":[]}' }); sb.__alerts.length = 0; h.run('checkLastRun')();
    check('last run: none yet', /No run found yet/.test(sb.__alerts[0]));
  }
  eq('legacy 8-column header still recognised', g.run('isCourseSheet_')(g.ss.getSheetByName('Renamed')), true);
  eq('bad token rejected', g.call({ token: 'nope', action: 'read' }), { ok: false, error: 'forbidden' });
  eq('unknown action rejected', g.call({ token: 'tok', action: 'zzz' }).ok, false);
  eq('read returns rows of every course tab with occurrence', g.call({ token: 'tok', action: 'read' }).rows.map((x) => `${x.batchId}:${x.week}:${x.topic}:${x.occ}`).sort(),
     ['1:Week 1:a:1', '1:Week 2:a2:1', '2:Week 1:b:1', '3:Week 1:c:1']);
}

// ================================================================ PART 2: end-to-end (real CLI, real Code.gs, mock portal)
function makePortal() {
  const state = { clicks: [], batches: {
    82: { title: 'Course A', code: 'PWS-AAA-1', weeks: [
      { name: 'Week 1', planned: istDate(-7), topics: [{ t: 'A1', on: true, at: '11 Dec 2026, 01:16 pm' }, { t: 'A2' }] },
      { name: 'Week 2', planned: istDate(0), topics: [{ t: 'B1' }, { t: 'Recap' }, { t: 'Recap' }, { t: 'B2' }] },
      { name: 'Week 3', planned: istDate(7), topics: [{ t: 'F1' }] },
    ] },
    83: { title: 'Course B', code: 'PWS-BBB-2', weeks: [{ name: 'Week 1', planned: istDate(-7), topics: [{ t: 'X1' }] }] },
  } };
  const server = http.createServer((req, res) => {
    const m = /^\/teacher\/batches\/(\d+)$/.exec(req.url.split('?')[0]);
    if (req.method === 'POST' && m) {
      let body = ''; req.on('data', (c) => (body += c)); req.on('end', () => {
        const { w, i } = JSON.parse(body); const t = state.batches[m[1]].weeks[w].topics[i];
        t.on = true; t.at = nowText(); state.clicks.push(`${m[1]}:${state.batches[m[1]].weeks[w].name}:${t.t}`);
        res.writeHead(200); res.end('ok');
      });
      return;
    }
    res.writeHead(200, { 'Content-Type': 'text/html' });
    if (!m) { res.end('<main><h1>Batches</h1>' + Object.keys(state.batches).map((id) => `<a href="/teacher/batches/${id}">b${id}</a>`).join('') + '</main>'); return; }
    const b = state.batches[m[1]];
    const locked = (wk) => iso(wk.planned) > iso(istDate(0));
    res.end(`<main><h1>${b.title} <span>${b.code}</span></h1>` + b.weeks.map((wk, wi) =>
      `<section><h3>${wk.name}</h3><p>${plannedText(wk.planned)}</p>` + wk.topics.map((t, ti) =>
        `<div class="r"><button role="checkbox" aria-checked="${!!t.on}" ${locked(wk) ? 'disabled' : ''} onclick="fetch(location.pathname,{method:'POST',body:JSON.stringify({w:${wi},i:${ti}})}).then(()=>this.setAttribute('aria-checked','true'))"></button><span>${t.t}</span>${t.on ? `<small>${t.at}</small>` : ''}</div>`).join('') + '</section>').join('') + '</main>');
  });
  return new Promise((r) => server.listen(0, '127.0.0.1', () => r({ server, state, url: `http://127.0.0.1:${server.address().port}` })));
}

function makeGsServer(holder) {
  const server = http.createServer((req, res) => {
    let body = ''; req.on('data', (c) => (body += c)); req.on('end', () => {
      res.writeHead(200, { 'Content-Type': 'application/json' });
      res.end(holder.g.ctx.doPost({ postData: { contents: body } }).getContent());
    });
  });
  return new Promise((r) => server.listen(0, '127.0.0.1', () => r({ server, url: `http://127.0.0.1:${server.address().port}/exec` })));
}

function cli(args, env) {
  return new Promise((resolve) => {
    const p = spawn(process.execPath, [path.join(__dirname, '..', 'pwtopics.js'), ...args], { env: { ...process.env, ...env }, cwd: os.tmpdir() });
    let out = ''; p.stdout.on('data', (d) => (out += d)); p.stderr.on('data', (d) => (out += d));
    p.on('close', (code) => resolve({ code, out }));
  });
}

async function e2e() {
  console.log('End-to-end (real CLI + real Code.gs + mock portal)');
  const portal = await makePortal();
  const holder = { g: loadCode('tok') };
  const gs = await makeGsServer(holder);
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'pwtest-'));
  const env = { PW_BASE: portal.url, SHEET_WEBHOOK: gs.url, SHEET_TOKEN: 'tok', PW_STATE: path.join(tmp, 'state.json'), PW_EMAIL: 'x', PW_PASSWORD: 'y' };
  const ss = () => holder.g.ss;
  const B = portal.state.batches;

  // ---- 1. first fetch: one tab per course, only unlocked weeks
  let r = await cli(['fetch'], env);
  check('fetch exits 0', r.code === 0, r.out);
  eq('tabs created per course', ss().getSheets().map((s) => s.getName()), ['Sheet1', 'Course A', 'Course B']);
  let A = tab(ss(), 'Course A'), Bt = tab(ss(), 'Course B');
  eq('Course A rows (Week 3 still locked -> not added)', A.map((x) => `${x.week}|${x.topic}|${x.status}`),
     ['Week 1|A1|Marked', 'Week 1|A2|Pending', 'Week 2|B1|Pending', 'Week 2|Recap|Pending', 'Week 2|Recap|Pending', 'Week 2|B2|Pending']);
  eq('Course B rows', Bt.map((x) => `${x.week}|${x.topic}|${x.status}`), ['Week 1|X1|Pending']);
  eq('A1 already marked on portal: Covered ticked + MarkedAt from portal', [find(A, 'Week 1', 'A1').covered, find(A, 'Week 1', 'A1').marked], [true, '2026-12-11 13:16']);
  eq('Course/BatchID columns filled', [A[0].course, A[0].batch, Bt[0].course, Bt[0].batch], ['Course A', '82', 'Course B', '83']);
  eq('Planned stored as a real date', find(A, 'Week 2', 'B1').planned, iso(istDate(0)));
  const shA = ss().getSheetByName('Course A');
  check('header frozen + checkbox validation on Covered cells', shA.frozen === 1 && shA.validation.has('2,4') && shA.validation.has('7,4'));
  check('portal untouched by fetch', portal.state.clicks.length === 0);
  check('text columns are plain text, dates are date-formatted', shA.formats.get('2,3') === '@' && shA.formats.get('9,1') === '@' && shA.formats.get('2,8') === '@' && shA.formats.get('2,2') === 'dd mmm yyyy', [...shA.formats.entries()].slice(0, 4));

  // ---- 2. faculty tick two topics (second "Recap" + B1), mark dry run
  const rowOf = (rows, w, t, n) => find(rows, w, t, n).row;
  shA.getRange(rowOf(A, 'Week 2', 'B1'), 4).setValue(true);
  shA.getRange(rowOf(A, 'Week 2', 'Recap', 2), 4).setValue(true);
  r = await cli(['mark'], env);
  check('dry run: 2 x "would mark"; history row A1 not listed', (r.out.match(/would mark \(dry run\)/g) || []).length === 2 && !/A1/.test(r.out), r.out);
  check('dry run summary counts', /2 ticked row\(s\) processed; 1 already marked earlier \(not touched\); 4 row\(s\) not ticked/.test(r.out), r.out);
  check('dry run clicked nothing', portal.state.clicks.length === 0);

  // ---- 3. apply: exactly the two ticked topics (right "Recap" occurrence), sheet refreshed
  r = await cli(['mark', '--apply'], env);
  check('apply exits 0', r.code === 0, r.out);
  eq('portal got exactly the 2 clicks', portal.state.clicks.sort(), ['82:Week 2:B1', '82:Week 2:Recap']);
  eq('second "Recap" ticked, first one not', B[82].weeks[1].topics.map((t) => !!t.on), [true, false, true, false]);
  const markedAtB1 = B[82].weeks[1].topics[0].at;
  A = tab(ss(), 'Course A');
  eq('sheet statuses refreshed after apply', A.map((x) => x.status), ['Marked', 'Pending', 'Marked', 'Pending', 'Marked', 'Pending']);
  check('MarkedAt filled for newly marked rows', /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(find(A, 'Week 2', 'B1').marked), find(A, 'Week 2', 'B1'));
  eq('faculty ticks still ticked', [find(A, 'Week 2', 'B1').covered, find(A, 'Week 2', 'Recap', 2).covered, find(A, 'Week 2', 'Recap', 1).covered], [true, true, false]);

  // ---- 4. next week: Week 3 unlocks, a new topic appears, one topic is renamed -> history persists, new rows appended below
  const before = tab(ss(), 'Course A');
  B[82].weeks[2].planned = istDate(0);
  B[82].weeks[1].topics.push({ t: 'B3' });
  B[82].weeks[1].topics[3].t = 'B2 renamed';
  r = await cli(['fetch'], env);
  A = tab(ss(), 'Course A');
  eq('nothing deleted: old rows identical in place', A.slice(0, 6).map((x) => [x.row, x.week, x.topic, x.covered]), before.map((x) => [x.row, x.week, x.topic, x.covered]));
  eq('new rows appended below, in portal order', A.slice(6).map((x) => `${x.week}|${x.topic}|${x.status}`), ['Week 2|B2 renamed|Pending', 'Week 2|B3|Pending', 'Week 3|F1|Pending']);
  eq('renamed-away topic flagged, not deleted', find(A, 'Week 2', 'B2').status, 'Not on portal');
  eq('old Marked rows keep status + time', [find(A, 'Week 2', 'B1').status, find(A, 'Week 2', 'B1').marked], ['Marked', before[2].marked]);
  check('Course B untouched by Course A changes', tab(ss(), 'Course B').length === 1);
  check('no duplicate tabs', ss().getSheets().length === 3);

  // ---- 5. tick the two new topics; old ones must NOT be clicked again (timestamps stay)
  const shA2 = ss().getSheetByName('Course A');
  shA2.getRange(rowOf(A, 'Week 3', 'F1'), 4).setValue(true);
  shA2.getRange(rowOf(A, 'Week 2', 'B3'), 4).setValue(true);
  r = await cli(['mark', '--apply'], env);
  eq('only the 2 new topics were clicked now (4 total)', portal.state.clicks.slice(2).sort(), ['82:Week 2:B3', '82:Week 3:F1']);
  check('old topic timestamp on portal unchanged', B[82].weeks[1].topics[0].at === markedAtB1);
  check('old topics only counted, not re-processed', /2 ticked row\(s\) processed; 3 already marked earlier/.test(r.out), r.out);
  A = tab(ss(), 'Course A');
  eq('statuses after 2nd apply', A.map((x) => x.status), ['Marked', 'Pending', 'Marked', 'Pending', 'Marked', 'Not on portal', 'Pending', 'Marked', 'Marked']);

  // ---- 5b. a topic gets marked by hand on the portal AFTER the last fetch, then ticked in the sheet:
  //          the sheet still says Pending, but the portal check must stop the tool from clicking it again
  B[82].weeks[0].topics[1].on = true; B[82].weeks[0].topics[1].at = '01 Jan 2026, 09:00 am';
  ss().getSheetByName('Course A').getRange(rowOf(A, 'Week 1', 'A2'), 4).setValue(true);
  r = await cli(['mark', '--apply'], env);
  check('hand-marked topic reported "already marked", not clicked again', /A2 -> already marked/.test(r.out) && portal.state.clicks.length === 4 && B[82].weeks[0].topics[1].at === '01 Jan 2026, 09:00 am', { out: r.out, clicks: portal.state.clicks });
  eq('sheet caught up with the portal after that run', [find(tab(ss(), 'Course A'), 'Week 1', 'A2').status, find(tab(ss(), 'Course A'), 'Week 1', 'A2').marked], ['Marked', '2026-01-01 09:00']);
  eq('A2 marked time kept as shown on portal (am/pm parsed)', find(tab(ss(), 'Course A'), 'Week 1', 'A2').marked, '2026-01-01 09:00');

  // ---- 6. someone unticks a topic on the portal by hand -> sheet follows (and will not re-tick it)
  B[82].weeks[0].topics[0].on = false;
  await cli(['fetch'], env);
  A = tab(ss(), 'Course A');
  eq('unticked on portal -> Pending, Covered reset', [find(A, 'Week 1', 'A1').status, find(A, 'Week 1', 'A1').covered, find(A, 'Week 1', 'A1').marked], ['Pending', false, '']);

  // ---- 6b. nothing ticked-and-pending -> friendly message, no portal work
  r = await cli(['mark'], env);
  check('nothing-to-do message', /Nothing to do|ticked row\(s\) processed/.test(r.out) && r.code === 0, r.out);

  // ---- 6c. course renamed on the portal: Course column follows, tab + rows stay
  B[83].title = 'Course B (renamed)';
  await cli(['fetch'], env);
  eq('Course column updated on all rows, still same tab', [tab(ss(), 'Course B')[0].course, ss().getSheets().length], ['Course B (renamed)', 3]);
  B[83].title = 'Course B';
  await cli(['fetch'], env);

  // ---- 7. a faculty renames a tab: fetch still finds it by BatchID
  ss().getSheetByName('Course B').name = 'My course B';
  await cli(['fetch'], env);
  eq('renamed tab reused, no new tab', ss().getSheets().map((s) => s.getName()), ['Sheet1', 'Course A', 'My course B']);

  // ---- 7b. Reason column exists on every course tab; an old 8-column tab is upgraded in place (no duplicate tab)
  const shCA = ss().getSheetByName('Course A');
  check('Reason header + dropdown on new tabs', shCA.getRange(1, 9).getValue() === 'Reason' && shCA.validation.has('2,9') && shCA.validation.has('500,9'));
  shCA.getRange(1, 9).setValue('');   // pretend this tab was made by the older version
  const tabsBefore = ss().getSheets().length;
  await cli(['fetch'], env);
  check('old tab upgraded with Reason, no duplicate tab', shCA.getRange(1, 9).getValue() === 'Reason' && ss().getSheets().length === tabsBefore);

  // ---- 7c. Dashboard: not created by fetch; built from the menu; settings survive rebuilds; auto-refresh on new weeks
  check('fetch does not create a Dashboard by itself', !ss().getSheetByName('Dashboard') && !/Dashboard:/.test(r.out));
  const msg1 = holder.g.ctx.buildDashboard();
  const dash = ss().getSheetByName('Dashboard');
  check('Dashboard built as the FIRST tab', ss().getSheets()[0] === dash && /2 course\(s\)/.test(msg1), msg1);
  { const d = ss().getSheetByName('Dashboard'); const all = [...d.cells.values()].filter((v) => typeof v === 'string');
    eq('title, KPI header on row 4, no settings / overdue-list / removed columns', [d.getRange('A1').getValue(), d.getRange('A4').getValue(),
      all.some((v) => /ON TIME|flagged "Behind"|Not delivered topics \(planned|Avg delay|Due today|Upcoming \(pending\)|Overdue|Last delivered|Late/.test(v))], ['CPR Dashboard', 'Courses', false]); }
  holder.g.ctx.buildDashboard();
  check('rebuilding twice is harmless', ss().getSheets().filter((x) => x.getName() === 'Dashboard').length === 1);
  const cname = holder.g.ctx.courseTabs_(ss()).map((t) => String(t.getRange(2, 7).getValue()));
  const dcol0 = (c) => { const d = ss().getSheetByName('Dashboard'); const out = []; for (let i = 1; i <= d.getLastRow(); i++) out.push(d.getRange(i, c).getValue()); return out; };
  const detRow = () => dcol0(1).findIndex((v) => String(v).indexOf('Course detail') === 0) + 2;
  eq('detail dropdown defaults to the first course', ss().getSheetByName('Dashboard').getRange(detRow(), 1).getValue(), cname[0]);
  ss().getSheetByName('Dashboard').getRange(detRow(), 1).setValue(cname[1]);
  holder.g.ctx.buildDashboard();
  eq('picked course survives a rebuild', ss().getSheetByName('Dashboard').getRange(detRow(), 1).getValue(), cname[1]);
  ss().getSheetByName('Dashboard').getRange(detRow(), 1).setValue('Gone course');
  holder.g.ctx.buildDashboard();
  eq('an unknown pick falls back to the first course', ss().getSheetByName('Dashboard').getRange(detRow(), 1).getValue(), cname[0]);
  const dcol = (c) => { const d = ss().getSheetByName('Dashboard'); const out = []; for (let i = 1; i <= d.getLastRow(); i++) out.push(d.getRange(i, c).getValue()); return out; };
  const weekRowsNow = dcol(2).filter((v) => /^Week \d+$/.test(v)).length;
  B[82].weeks.push({ name: 'Week 4', planned: istDate(0), topics: [{ t: 'N1' }] });   // a new week appears on the portal
  r = await cli(['fetch'], env);
  check('sync prints that the Dashboard was refreshed', /Dashboard: refreshed/.test(r.out), r.out);
  eq('new week shows up as a new Dashboard row', dcol(2).filter((v) => /^Week \d+$/.test(v)).length, weekRowsNow + 1);
  r = await cli(['fetch'], env);
  check('no change on the portal -> no rebuild needed', !/Dashboard: refreshed/.test(r.out), r.out);
  // a tab named Dashboard that this tool did not create is never overwritten
  const foreign = loadCode('tok'); foreign.call({ token: 'tok', action: 'sync', batches: [{ batchId: '9', course: 'C9', items: [{ week: 'Week 1', topic: 't', status: 'Pending', planned: '2026-01-01' }] }] });
  const fd = foreign.ss.insertSheet('Dashboard'); fd.getRange(1, 1).setValue('my own notes');
  let msgF = ''; try { foreign.ctx.buildDashboard(); } catch (e) { msgF = e.message; }
  check('foreign "Dashboard" tab refused, content kept', /not created by this tool/.test(msgF) && fd.getRange(1, 1).getValue() === 'my own notes', msgF);
  const resF = foreign.call({ token: 'tok', action: 'sync', batches: [{ batchId: '9', course: 'C9', items: [{ week: 'Week 2', topic: 'u', status: 'Pending', planned: '2026-01-02' }] }] });
  check('...and a failed refresh never breaks the sync itself', resF.ok === true && /NOT refreshed/.test(resF.dashboard || '') && resF.results[0].added === 1, resF);

  // ---- 8. permissions: only the course's faculty can tick Covered
  holder.g.run("FACULTY['82'] = ['fac.a@test']; FACULTY['83'] = ['fac.b1@test', 'fac.b2@test', 'not-an-email'];");
  holder.g.ctx.applyProtections();
  holder.g.ctx.applyProtections();   // idempotent
  for (const [name, who] of [['Course A', ['fac.a@test']], ['My course B', ['fac.b1@test', 'fac.b2@test']]]) {
    const sh = ss().getSheetByName(name), ps = sh.getProtections();
    eq(`${name}: exactly 7 protections after running twice`, ps.length, 7);
    const cov = ps.find((p) => p.desc === 'CPR: Covered column'), rea = ps.find((p) => p.desc === 'CPR: Reason column');
    eq(`${name}: Covered column editable only by its faculty`, [...cov.editors].sort(), who);
    eq(`${name}: Reason column editable only by its faculty`, [...rea.editors].sort(), who);
    eq(`${name}: Covered range is D2:D${sh.maxRows}`, [cov.range.r, cov.range.c, cov.range.nr, cov.range.nc], [2, 4, sh.maxRows - 1, 1]);
    eq(`${name}: Reason range is I2:I${sh.maxRows}`, [rea.range.r, rea.range.c, rea.range.nr, rea.range.nc], [2, 9, sh.maxRows - 1, 1]);
    check(`${name}: all other protections are owner-only`, ps.filter((p) => p !== cov && p !== rea).every((p) => p.editors.size === 0));
    // every cell of the grid is protected by exactly one range
    const hits = new Map();
    ps.forEach((p) => { for (let i = 0; i < p.range.nr; i++) for (let j = 0; j < p.range.nc; j++) { const k = `${p.range.r + i},${p.range.c + j}`; hits.set(k, (hits.get(k) || 0) + 1); } });
    check(`${name}: whole grid covered exactly once`, hits.size === sh.maxRows * sh.maxCols && [...hits.values()].every((n) => n === 1), { cells: hits.size });
  }
  // other tab's faculty is NOT an editor on this tab
  const dashProt = ss().getSheetByName('Dashboard').getProtections('SHEET');
  check('Dashboard tab locked to the owner (sheet-level protection, no other editors)', dashProt.length === 1 && dashProt[0].editors.size === 0, dashProt.length);
  check('faculty of A is not an editor anywhere on B', ![...ss().getSheetByName('My course B').getProtections().flatMap((p) => [...p.editors])].includes('fac.a@test'));
  check('menu alert mentions both tabs', /Course A \(batch 82\).*fac\.a@test/s.test(holder.g.sandbox.__alerts.join('\n')) && /My course B \(batch 83\)/.test(holder.g.sandbox.__alerts.join('\n')));

  // ---- 9. wrong token: CLI stops with a clear message
  r = await cli(['fetch'], { ...env, SHEET_TOKEN: 'wrong' });
  check('wrong token -> exit 1 + clear message', r.code === 1 && /does not match/.test(r.out), r.out);
  // old (un-redeployed) script version -> clear hint
  const old = http.createServer((q, s) => { q.resume(); q.on('end', () => { s.writeHead(200); s.end('ok: 3 rows -> tab "Topics"'); }); });
  await new Promise((ok) => old.listen(0, '127.0.0.1', ok));
  r = await cli(['fetch'], { ...env, SHEET_WEBHOOK: `http://127.0.0.1:${old.address().port}/exec` });
  check('old Apps Script -> hint to redeploy', r.code === 1 && /redeploy/i.test(r.out), r.out);
  old.close();

  // ---- 10. fetch --all adds not-yet-unlocked weeks as Locked (fresh sheet)
  holder.g = loadCode('tok');
  B[82].weeks[2].planned = istDate(7); B[82].weeks[2].topics[0].on = false;
  await cli(['fetch', '--all'], env);
  A = tab(holder.g.ss, 'Course A');
  eq('--all: future week added as Locked', find(A, 'Week 3', 'F1').status, 'Locked');
  await cli(['fetch', '--batch', '83'], env);   // single batch flag
  eq('--batch 83 leaves Course A as it was', tab(holder.g.ss, 'Course A').length, A.length);

  portal.server.close(); gs.server.close();
  fs.rmSync(tmp, { recursive: true, force: true });
}

(async () => {
  unit();
  await e2e();
  console.log(`\n${passed} checks passed, ${failures.length} failed`);
  if (failures.length) { failures.forEach((f) => console.log(' - ' + f)); process.exit(1); }
})().catch((e) => { console.error(e); process.exit(1); });
