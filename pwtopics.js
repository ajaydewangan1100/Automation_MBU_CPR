#!/usr/bin/env node
/*
 * pwtopics.js - fetch topics from the PW Skills teacher portal and mark them as covered.
 * No AI / no paid APIs. Runs on YOUR computer with YOUR login (from .env, never shared).
 *
 *   node pwtopics.js fetch                          # pending topics of all batches -> topics.csv (+ Google Sheet)
 *   node pwtopics.js mark --csv topics.csv          # DRY RUN
 *   node pwtopics.js mark --csv topics.csv --apply  # really tick on the portal
 * Flags: --headed  --debug  --batch 82  --all  --out file.csv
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
const STATE = path.join(__dirname, 'state.json');   // saved login cookies - keep private
const DEBUG_DIR = path.join(__dirname, 'debug');
const NAV = 45000;
const norm = (s) => (s || '').replace(/\s+/g, ' ').trim().toLowerCase();
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

// ---------- args
function parseArgs(argv) {
  const a = { command: argv[0], batch: [], out: 'topics.csv' };
  for (let i = 1; i < argv.length; i++) {
    const k = argv[i];
    if (k === '--csv') a.csv = argv[++i];
    else if (k === '--out') a.out = argv[++i];
    else if (k === '--batch') a.batch.push(argv[++i]);
    else if (['--all', '--apply', '--headed', '--debug'].includes(k)) a[k.slice(2)] = true;
    else { console.error('Unknown option ' + k); process.exit(1); }
  }
  if (!['fetch', 'mark', 'login'].includes(a.command)) {
    console.error('Usage: node pwtopics.js login|fetch|mark [--csv file|url] [--apply] [--all] [--batch id] [--headed] [--debug]');
    process.exit(1);
  }
  if (a.command === 'mark' && !a.csv && !process.env.SHEET_WEBHOOK) { console.error('mark needs --csv file, or SHEET_WEBHOOK in .env to read the Google Sheet'); process.exit(1); }
  return a;
}

// ---------- tiny CSV
function parseCsv(text) {
  text = text.replace(/^\uFEFF/, '');
  const rows = []; let row = [], f = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (q) {
      if (c === '"' && text[i + 1] === '"') { f += '"'; i++; }
      else if (c === '"') q = false;
      else f += c;
    } else if (c === '"') q = true;
    else if (c === ',') { row.push(f); f = ''; }
    else if (c === '\n' || c === '\r') {
      if (c === '\r' && text[i + 1] === '\n') i++;
      row.push(f); f = ''; if (row.some((x) => x !== '')) rows.push(row); row = [];
    } else f += c;
  }
  if (f !== '' || row.length) { row.push(f); rows.push(row); }
  const [head, ...body] = rows;
  return body.map((r) => Object.fromEntries(head.map((h, i) => [h.trim(), (r[i] || '').trim()])));
}
function toCsv(rows, cols) {
  const esc = (v) => { v = String(v ?? ''); return /[",\n\r]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; };
  return '\uFEFF' + [cols.join(','), ...rows.map((r) => cols.map((c) => esc(r[c])).join(','))].join('\r\n') + '\r\n';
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
      let topic = ((p && p.innerText) || '').trim().split('\n')[0].trim();
      topic = topic.replace(/\s*\d{1,2}\s+[A-Za-z]{3}\s+\d{4},?\s+\d{1,2}:\d{2}\s*[ap]m.*$/i, '').trim();
      const state = el.getAttribute('aria-checked') || el.getAttribute('data-state') || '';
      const checked = el.checked === true || state === 'true' || state === 'checked';
      const disabled = el.disabled === true || el.getAttribute('aria-disabled') === 'true' || el.hasAttribute('data-disabled');
      el.setAttribute('data-pwidx', String(n));
      out.push({ idx: n++, week, planned, topic, checked, disabled });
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

function plannedDate(txt) {
  const m = /(\d{1,2})\s+([A-Za-z]{3})\s+(\d{4})/.exec(txt || '');
  if (!m) return null;
  const mon = ['jan','feb','mar','apr','may','jun','jul','aug','sep','oct','nov','dec'].indexOf(m[2].toLowerCase());
  return mon < 0 ? null : new Date(+m[3], mon, +m[1]);
}
const iso = (d) => d ? `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}` : '';

// ---------- fetch
const COLS = ['BatchID', 'Course', 'Week', 'Planned', 'Topic', 'Covered'];
async function cmdFetch(a, page) {
  const ids = a.batch.length ? a.batch : await batchIds(page);
  if (!ids.length) { console.error('No batches found - run with --debug and send me debug/ files'); process.exit(1); }
  const rows = [], today = new Date(); today.setHours(23, 59, 59, 0);
  for (const id of ids) {
    const res = await openBatch(page, id, a.debug);
    const course = res.title.replace(/\s*PWS-[A-Z0-9-]+\s*$/, '').trim() || `Batch ${id}`;
    let count = 0;
    for (const it of res.items) {
      if (it.checked) continue;
      const d = plannedDate(it.planned);
      if (!a.all && d && d > today) continue;   // not unlocked yet
      rows.push({ BatchID: id, Course: course, Week: it.week, Planned: iso(d), Topic: it.topic, Covered: '' }); count++;
    }
    console.log(`  ${course}: ${count} pending topics`);
  }
  fs.writeFileSync(a.out, toCsv(rows, COLS));
  console.log(`Saved ${rows.length} topics -> ${a.out}`);
  if (process.env.SHEET_WEBHOOK) {
    const r = await fetch(process.env.SHEET_WEBHOOK, {
      method: 'POST', headers: { 'Content-Type': 'text/plain' },
      body: JSON.stringify({ token: process.env.SHEET_TOKEN || '', rows }),
    });
    console.log('Google Sheet:', (await r.text()).slice(0, 500));
  }
}

// ---------- mark
const YES = new Set(['true', 'yes', 'y', '1', 'x', '✓', '✔', 'done', 'covered']);
async function readRows(src) {
  if (!src) {   // read straight from the private Google Sheet via the Apps Script web app
    const r = await fetch(process.env.SHEET_WEBHOOK, {
      method: 'POST', headers: { 'Content-Type': 'text/plain' },
      body: JSON.stringify({ token: process.env.SHEET_TOKEN || '', action: 'read' }),
    });
    const txt = await r.text();
    try { return JSON.parse(txt); }
    catch { console.error('Sheet read failed: ' + txt.slice(0, 200) + '\n(Did you redeploy the Apps Script as a New version?)'); process.exit(1); }
  }
  const text = /^https?:/i.test(src) ? await (await fetch(src)).text() : fs.readFileSync(src, 'utf8');
  return parseCsv(text);
}
async function cmdMark(a, page) {
  const rows = (await readRows(a.csv)).filter((r) => YES.has(norm(r.Covered)));
  if (!rows.length) { console.error('No rows with Covered ticked.'); process.exit(1); }
  const byBatch = {};
  for (const r of rows) (byBatch[r.BatchID] ||= []).push(r);
  const report = [];
  for (const [id, items] of Object.entries(byBatch)) {
    const res = await openBatch(page, id, a.debug);
    const index = new Map();
    for (const it of res.items) { const k = norm(it.week) + '|' + norm(it.topic); if (!index.has(k)) index.set(k, it); }
    console.log('\n' + (res.title || id));
    for (const r of items) {
      const it = index.get(norm(r.Week) + '|' + norm(r.Topic));
      let status;
      if (!it) status = 'NOT FOUND on portal (topic text/week changed?)';
      else if (it.checked) status = 'already marked';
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
        } catch (e) { status = 'FAILED: ' + e.name; }
        await sleep(400);
      }
      console.log(`  [${r.Week}] ${r.Topic.slice(0, 70)} -> ${status}`);
      report.push({ ...r, Result: status });
    }
  }
  fs.writeFileSync(path.join(__dirname, 'mark_report.csv'), toCsv(report, [...COLS, 'Result']));
  console.log('\nReport -> mark_report.csv' + (a.apply ? '' : '   (dry run: nothing changed. Add --apply to mark.)'));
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
