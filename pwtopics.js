#!/usr/bin/env node
/*
 * pwtopics.js - fetch topics from the PW Skills teacher portal and mark them as covered.
 * No AI / no paid APIs. Runs on YOUR computer with YOUR login (from .env, never shared).
 *
 *   node pwtopics.js login            # optional: sign in by hand once (SSO / if auto-login fails)
 *   node pwtopics.js fetch            # portal -> Google Sheet (one tab per course, history is kept, new topics appended)
 *   node pwtopics.js mark             # DRY RUN: shows what would be ticked (reads the sheet)
 *   node pwtopics.js mark --apply     # really tick the topics on the portal
 * Flags: --headed  --debug  --batch 82  --all
 */
const fs = require('fs');
const path = require('path');
const { chromium } = require('playwright');

// ---------- env (.env without extra deps)
const envFile = path.join(__dirname, '.env');
if (fs.existsSync(envFile)) {
  for (const line of fs.readFileSync(envFile, 'utf8').split(/\r?\n/)) {
    const m = line.match(/^\s*([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(.*?)\s*$/);
    if (m && !line.trim().startsWith('#') && !(m[1] in process.env))
      process.env[m[1]] = m[2].replace(/^["']|["']$/g, '');
  }
}
const BASE = (process.env.PW_BASE || 'https://skills.pwioi.club').replace(/\/+$/, '');
const STATE = process.env.PW_STATE || path.join(__dirname, 'state.json');   // saved login cookies - keep private
const DEBUG_DIR = path.join(__dirname, 'debug');
const NAV = 45000;
const norm = (s) => (s || '').replace(/\s+/g, ' ').trim().toLowerCase();
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

// ---------- args
function parseArgs(argv) {
  const a = { command: argv[0], batch: [] };
  for (let i = 1; i < argv.length; i++) {
    const k = argv[i];
    if (k === '--batch') a.batch.push(argv[++i]);
    else if (['--all', '--apply', '--headed', '--debug'].includes(k)) a[k.slice(2)] = true;
    else { console.error('Unknown option ' + k); process.exit(1); }
  }
  if (!['fetch', 'mark', 'login'].includes(a.command)) {
    console.error('Usage: node pwtopics.js login|fetch|mark [--apply] [--all] [--batch id] [--headed] [--debug]');
    process.exit(1);
  }
  if (a.command !== 'login' && !process.env.SHEET_WEBHOOK) {
    console.error('Set SHEET_WEBHOOK (and SHEET_TOKEN) in .env - see README "Google Sheet setup".'); process.exit(1);
  }
  return a;
}

async function dump(page, name, on) {
  if (!on) return;
  fs.mkdirSync(DEBUG_DIR, { recursive: true });
  fs.writeFileSync(path.join(DEBUG_DIR, name + '.html'), await page.content());
  await page.screenshot({ path: path.join(DEBUG_DIR, name + '.png'), fullPage: true });
}

// ---------- login
async function ensureLogin(page, debug) {
  await page.goto(`${BASE}/teacher/batches`, { waitUntil: 'networkidle', timeout: NAV });
  if ((await page.locator('input[type=password]').count()) === 0 &&
      page.url().includes('/teacher') && !page.url().toLowerCase().includes('login')) return;
  const email = process.env.PW_EMAIL, pw = process.env.PW_PASSWORD;
  if (!email || !pw) { console.error('Set PW_EMAIL and PW_PASSWORD in .env'); process.exit(1); }
  await dump(page, 'login_page', debug);
  const emailBox = page.locator('input[type=email], input[name=email], input[name=username], input[autocomplete=username], input[placeholder*="@"], input[type=text]').first();
  await emailBox.fill(email);
  if ((await page.locator('input[type=password]:visible').count()) === 0) {   // two-step login
    await page.locator("button:has-text('Continue'), button:has-text('Next'), button[type=submit]").first().click();
    await page.waitForSelector('input[type=password]', { timeout: 15000 });
  }
  await page.locator('input[type=password]').first().fill(pw);
  await page.locator("button:has-text('Login'), button:has-text('Sign in'), button[type=submit]").first().click();
  try {   // wait until the login form is really gone (login can take a few seconds)
    await page.waitForSelector('input[type=password]', { state: 'detached', timeout: 40000 });
  } catch {
    const msgs = await page.locator('[role=alert], [data-sonner-toast], [class*=toast], [class*=error], [class*=destructive]').allInnerTexts().catch(() => []);
    await dump(page, 'login_failed', true);
    console.error('Login did not complete. Page says: ' + (msgs.join(' | ') || '(no message)') + '\nSee debug/login_failed.png');
    process.exit(1);
  }
  await page.waitForLoadState('networkidle', { timeout: NAV }).catch(() => {});
  await page.goto(`${BASE}/teacher/batches`, { waitUntil: 'networkidle', timeout: NAV });
}

// ---------- scanning a batch page (runs inside the browser)
const scanBatch = () => {
  const root = document.querySelector('main') || document.body;
  const out = []; let week = '', planned = '', n = 0;
  for (const el of root.querySelectorAll('*')) {
    const own = Array.from(el.childNodes).filter((x) => x.nodeType === 3).map((x) => x.textContent).join('').trim();
    if (/^Week\s+\d+$/i.test(own)) { week = own; planned = ''; }
    else if (/^Planned:/i.test(own)) planned = own;
    if (el.matches('[role=checkbox], input[type=checkbox]')) {
      let p = el.parentElement;
      while (p && !(p.innerText || '').trim()) p = p.parentElement;
      const rowText = ((p && p.innerText) || '').trim();
      const mm = /(\d{1,2})\s+([A-Za-z]{3})\s+(\d{4}),?\s+(\d{1,2}):(\d{2})\s*([ap]m)/i.exec(rowText);
      let topic = rowText.split('\n')[0].trim();
      topic = topic.replace(/\s*\d{1,2}\s+[A-Za-z]{3}\s+\d{4},?\s+\d{1,2}:\d{2}\s*[ap]m.*$/i, '').trim();
      const state = el.getAttribute('aria-checked') || el.getAttribute('data-state') || '';
      const checked = el.checked === true || state === 'true' || state === 'checked';
      const disabled = el.disabled === true || el.getAttribute('aria-disabled') === 'true' || el.hasAttribute('data-disabled');
      el.setAttribute('data-pwidx', String(n));
      out.push({ idx: n++, week, planned, topic, checked, disabled, markedRaw: mm ? mm.slice(1).join(' ') : '' });
    }
  }
  const h1 = document.querySelector('h1');
  return { title: h1 ? h1.innerText.trim() : '', items: out };
};

async function openBatch(page, id, debug) {
  await page.goto(`${BASE}/teacher/batches/${id}`, { waitUntil: 'networkidle', timeout: NAV });
  await page.waitForTimeout(800);
  const res = await page.evaluate(scanBatch);
  await dump(page, 'batch_' + id, debug);
  return res;
}

async function batchIds(page) {
  await page.goto(`${BASE}/teacher/batches`, { waitUntil: 'networkidle', timeout: NAV });
  const hrefs = await page.$$eval("a[href*='/teacher/batches/']", (els) => els.map((e) => e.getAttribute('href')));
  const ids = [];
  for (const h of hrefs) { const m = /\/teacher\/batches\/(\d+)/.exec(h || ''); if (m && !ids.includes(m[1])) ids.push(m[1]); }
  return ids;
}

const MONTHS = ['jan','feb','mar','apr','may','jun','jul','aug','sep','oct','nov','dec'];
const p2 = (n) => String(n).padStart(2, '0');
// 'Planned: Friday, 18 Dec 2026 ...' -> '2026-12-18' (or '')
function plannedIso(txt) {
  const m = /(\d{1,2})\s+([A-Za-z]{3})\s+(\d{4})/.exec(txt || '');
  const mon = m ? MONTHS.indexOf(m[2].toLowerCase()) : -1;
  return mon < 0 ? '' : `${m[3]}-${p2(mon + 1)}-${p2(+m[1])}`;
}
// ['18','Dec','2026','1','16','pm'] (joined with spaces) -> '2026-12-18 13:16' (portal shows IST)
function markedIso(raw) {
  const m = /^(\d{1,2}) ([A-Za-z]{3}) (\d{4}) (\d{1,2}) (\d{2}) ([ap]m)$/i.exec(raw || '');
  const mon = m ? MONTHS.indexOf(m[2].toLowerCase()) : -1;
  if (mon < 0) return '';
  let h = +m[4] % 12; if (m[6].toLowerCase() === 'pm') h += 12;
  return `${m[3]}-${p2(mon + 1)}-${p2(+m[1])} ${p2(h)}:${m[5]}`;
}
// today's date in IST ('YYYY-MM-DD'): the portal unlocks sessions by IST calendar day, wherever this runs
function todayIst() {
  const d = new Date(Date.now() + 5.5 * 3600 * 1000);
  return `${d.getUTCFullYear()}-${p2(d.getUTCMonth() + 1)}-${p2(d.getUTCDate())}`;
}

// ---------- Google Sheet (Apps Script web app)
function fail(msg) { console.error(msg); process.exit(1); }
async function sheetCall(body) {
  let txt;
  try {
    const r = await fetch(process.env.SHEET_WEBHOOK, {
      method: 'POST', headers: { 'Content-Type': 'text/plain' },
      body: JSON.stringify({ token: process.env.SHEET_TOKEN || '', ...body }),
    });
    txt = await r.text();
  } catch (e) { fail('Cannot reach the Google Sheet web app (' + e.message + '). Check SHEET_WEBHOOK.'); }
  let j;
  try { j = JSON.parse(txt); } catch { j = null; }
  if (!j || Array.isArray(j) || j.ok !== true) {
    const hint = (j && j.error === 'forbidden') ? 'SHEET_TOKEN does not match TOKEN in Apps Script.'
      : (j && j.error) ? j.error
      : 'Unexpected reply: "' + (txt || '').slice(0, 120).replace(/\s+/g, ' ') + '". Paste the latest apps_script/Code.gs and redeploy it as a New version.';
    fail('Sheet error: ' + hint);
  }
  return j;
}

const statusOf = (it) => (it.checked ? 'Marked' : it.disabled ? 'Locked' : 'Pending');

// everything we know about one batch page, in the shape the sheet receiver expects
function buildBatch(id, res, all) {
  const today = todayIst();
  const course = res.title.replace(/\s*PWS-[A-Z0-9-]+\s*$/, '').trim() || `Batch ${id}`;
  const items = []; let skipped = 0;
  for (const it of res.items) {
    if (!it.topic || !it.week) { skipped++; continue; }
    const planned = plannedIso(it.planned);
    if (!all && planned && planned > today) continue;   // session not unlocked yet
    items.push({ week: it.week, planned, topic: it.topic, status: statusOf(it), markedAt: it.checked ? markedIso(it.markedRaw) : '' });
  }
  return { batchId: id, course, items, skipped };
}

function printSync(resp) {
  for (const r of resp.results) {
    if (r.error) console.log(`  ${r.course || r.batchId}: ERROR ${r.error}`);
    else if (!r.tab) console.log(`  ${r.course}: nothing to add yet`);
    else console.log(`  ${r.tab}: +${r.added} new, ${r.updated} status change(s), ${r.missing} not on portal anymore (${r.total} rows)`);
  }
  if (resp.dashboard) console.log(`Dashboard: ${resp.dashboard}`);
  console.log(`Sheet: ${resp.spreadsheet}  ${resp.url}`);
}

// ---------- fetch
async function cmdFetch(a, page) {
  const ids = a.batch.length ? a.batch : await batchIds(page);
  if (!ids.length) fail('No batches found - run with --debug and send me the debug/ files');
  const batches = [];
  for (const id of ids) {
    const b = buildBatch(id, await openBatch(page, id, a.debug), a.all);
    const n = (st) => b.items.filter((i) => i.status === st).length;
    console.log(`  ${b.course}: ${b.items.length} topics read (${n('Marked')} marked, ${n('Pending')} pending, ${n('Locked')} locked)`);
    if (b.skipped) console.log(`    warning: ${b.skipped} checkbox(es) skipped (week/topic not detected) - run with --debug`);
    if (!b.items.length) console.log('    warning: no topics read from this batch - run with --debug if unexpected');
    batches.push(b);
  }
  printSync(await sheetCall({ action: 'sync', batches }));
}

// ---------- mark
const YES = new Set(['true', 'yes', 'y', '1', 'x', '✓', '✔', 'done', 'covered']);
async function cmdMark(a, page) {
  const all = (await sheetCall({ action: 'read' })).rows;
  const ticked = all.filter((r) => YES.has(norm(r.covered)));
  const rows = ticked.filter((r) => norm(r.status) !== 'marked');   // rows the sheet already shows as Marked are history
  const doneBefore = ticked.length - rows.length, notTicked = all.length - ticked.length;
  if (!rows.length) { console.log(`Nothing to do: ${doneBefore} ticked row(s) already marked earlier, ${notTicked} row(s) not ticked.`); return; }
  const byBatch = {};
  for (const r of rows) (byBatch[r.batchId] ||= []).push(r);
  const tally = {}, touched = [];
  for (const [id, items] of Object.entries(byBatch)) {
    const res = await openBatch(page, id, a.debug);
    const index = new Map(), count = {};
    for (const it of res.items) {   // same key the sheet uses: week + topic + occurrence
      const base = norm(it.week) + '|' + norm(it.topic);
      count[base] = (count[base] || 0) + 1;
      index.set(base + '|' + count[base], it);
    }
    console.log('\n' + (items[0].course || res.title || id));
    for (const r of items) {
      const it = index.get(norm(r.week) + '|' + norm(r.topic) + '|' + r.occ);
      let status;
      if (!it) status = 'NOT FOUND on portal (topic text/week changed? run fetch)';
      else if (it.checked) {
        status = 'already marked';
        if (a.apply && norm(r.status) !== 'marked' && !touched.includes(id)) touched.push(id);   // sheet is behind the portal: refresh it
      }
      else if (it.disabled) status = 'LOCKED (not unlocked yet / not your session)';
      else if (!a.apply) status = 'would mark (dry run)';
      else {
        const el = page.locator(`[data-pwidx='${it.idx}']`);
        try {
          await Promise.all([
            page.waitForResponse((x) => x.request().method() === 'POST' && x.url().includes('/teacher/batches/'), { timeout: 15000 }),
            el.click(),
          ]);
          await page.waitForTimeout(400);
          const st = (await el.getAttribute('aria-checked')) || (await el.getAttribute('data-state')) || '';
          status = st === 'true' || st === 'checked' ? 'MARKED' : 'clicked - please verify';
          if (!touched.includes(id)) touched.push(id);
        } catch (e) { status = 'FAILED: ' + e.name; if (!touched.includes(id)) touched.push(id); }
        await sleep(400);
      }
      console.log(`  [${r.week}] ${r.topic.slice(0, 70)} -> ${status}`);
      const key = status.split(' (')[0].split(':')[0]; tally[key] = (tally[key] || 0) + 1;
    }
  }
  console.log(`\nSummary: ${rows.length} ticked row(s) processed; ${doneBefore} already marked earlier (not touched); ${notTicked} row(s) not ticked (ignored).`);
  console.log('  ' + Object.entries(tally).map(([k, v]) => `${k}: ${v}`).join(' | '));
  if (!a.apply) { console.log('Dry run: nothing changed on the portal. Add --apply to mark.'); return; }
  if (touched.length) {   // write the new Status / Marked at back to the sheet
    const batches = [];
    for (const id of touched) batches.push(buildBatch(id, await openBatch(page, id, false), false));
    printSync(await sheetCall({ action: 'sync', batches }));
  }
}

// ---------- main
(async () => {
  const a = parseArgs(process.argv.slice(2));
  if (a.command === 'login') {   // manual one-time login in a visible browser, saves cookies to state.json
    const b = await chromium.launch({ headless: false });
    const c = await b.newContext({ viewport: null });
    const pg = await c.newPage();
    await pg.goto(`${BASE}/teacher`);
    console.log('Log in manually in the opened browser window. Waiting up to 5 minutes...');
    await pg.waitForFunction(() => location.pathname.startsWith('/teacher') && !document.querySelector('input[type=password]'),
                             null, { timeout: 300000, polling: 1000 });
    await pg.waitForTimeout(1500);
    await c.storageState({ path: STATE });
    await b.close();
    console.log('Saved login to state.json. Now run: node pwtopics.js fetch');
    return;
  }
  const browser = await chromium.launch({ headless: !a.headed });
  try {
    const ctx = await browser.newContext({
      storageState: fs.existsSync(STATE) ? STATE : undefined, viewport: { width: 1400, height: 1000 },
    });
    const page = await ctx.newPage();
    await ensureLogin(page, a.debug);
    await ctx.storageState({ path: STATE });
    await (a.command === 'fetch' ? cmdFetch : cmdMark)(a, page);
  } finally { await browser.close(); }
})().catch((e) => { console.error(e); process.exit(1); });
