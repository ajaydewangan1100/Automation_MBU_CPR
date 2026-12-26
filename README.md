# MBU CPR automation (PW Skills teacher portal)

Automates the weekly "mark topics covered" work for all your courses (batches), and keeps a permanent,
dashboard-ready record of every topic in one Google Sheet.

- **No AI, no tokens, no paid services.** Plain Node.js + a headless browser (Playwright).
- **Your portal password never leaves your computer.** It lives only in a local `.env` file.
- **Assistant Faculties never need your login.** They tick a checkbox on *their own course's tab* in the sheet.
- **Nothing is ever deleted.** Each week's topics are appended below the previous weeks, so the sheet is the history.

## How it works

```
portal --(1) fetch--> Google Sheet: one tab per course --(2) faculty tick "Covered"--> (3) mark --> portal
                              ^----------- status + marked-at flow back after every run -----------'
```

1. `fetch` logs in as you, reads every course and **syncs it into the sheet**: a tab per course is created on first
   use; later runs update rows in place and append new topics at the bottom.
2. Each Assistant Faculty ticks **Covered** for the topics they taught, on their own course tab.
3. `mark` ticks exactly those topics on the portal as you, then writes the new **Status / Marked at** back to the sheet.

The sheet stays private. The script talks to it through a small Google Apps Script web app protected by a secret token.

---

## The course tabs

One tab per course, all with the same columns (this is what makes dashboards easy):

| Column | Meaning | Who writes it |
|---|---|---|
| **Week** | e.g. `Week 2` | script |
| **Planned** | planned session date | script |
| **Topic** | exact topic text from the portal | script |
| **Covered** | checkbox | **Assistant Faculty** |
| **Status** | `Pending`, `Marked`, `Locked` (not allowed yet), `Not on portal` (topic was renamed/removed there) | script |
| **Marked at** | the portal's own marked time | script |
| **Course** | course name (kept current if renamed) | script |
| **BatchID** | portal batch id, the stable key of the tab | script |
| **Reason** | why a topic was NOT delivered (dropdown: Class rescheduled, Mentor unavailable, Holiday, FSD / other class clash, Technical issue, Students unavailable / exams, Will cover next class, Other; you may also type your own) | **Assistant Faculty** / you |

Rules the sync follows:
- Existing rows are **never deleted or reordered**; new topics/weeks are **appended below**.
- A faculty's tick is **never overwritten** by a sync.
- If a topic is marked on the portal (by the tool or by hand), its row becomes `Marked`, Covered is ticked and `Marked at` is filled.
- If someone unticks a topic on the portal, the row goes back to `Pending` and Covered is cleared (the tool never fights a manual change).
- A topic that vanishes from the portal is flagged `Not on portal`, never deleted.
- Tabs are found by **BatchID**, so renaming a tab is safe. Don't duplicate a tab.
- Only sessions already unlocked (planned date reached, IST) are added. `fetch --all` also adds future weeks as `Locked`.

---

## One-time setup

### 1. Install
Requires **Node.js 18+** and **Git**.
```
git clone https://github.com/ajaydewangan1100/Automation_MBU_CPR.git
cd Automation_MBU_CPR
npm install
npx playwright install chromium
```

### 2. Google Sheet setup
1. Create a new Google Sheet (e.g. "MBU CPR"). **File -> Settings -> Time zone: your local zone (IST)**, so dates show as on the portal.
2. **Extensions -> Apps Script**. Delete the sample code and paste all of `apps_script/Code.gs`.
3. Change `TOKEN` (near the top) to your own long random string. Save.
4. **Deploy -> New deployment -> Web app**: Execute as **Me**, Who has access **Anyone** (requests without your token are rejected). Do this as the **spreadsheet owner**. Approve the permissions and copy the **Web app URL** (ends with `/exec`).

### 3. Configure `.env`
Copy `.env.example` to `.env`:
```
PW_EMAIL=you@pw.live
PW_PASSWORD="your-password"          # use quotes if it contains # or spaces
SHEET_WEBHOOK=https://script.google.com/macros/s/XXXX/exec
SHEET_TOKEN=the-same-string-you-put-in-Code.gs
```
`.env` is git-ignored. Never commit or share it.

### 4. First run
```
node pwtopics.js fetch
```
You should see one line per course and then the sheet link. Open the sheet: a tab per course now exists.

### 5. Course permissions (so faculties can only tick their own course)
1. In `Code.gs`, fill the `FACULTY` map with each course's BatchID (column H of the tab) and the faculty's Google email:
   ```js
   const FACULTY = {
     '82': ['faculty.one@gmail.com'],
     '83': ['faculty.two@gmail.com', 'faculty.three@gmail.com'],
   };
   ```
2. Reload the sheet, then menu **CPR -> Apply course permissions** (first time: approve the permissions).
3. Result on every course tab: **only the Covered and Reason columns are editable by that course's faculty; everything else, including the header, is editable by you only.** Faculty of course A cannot edit anything on course B's tab. The `Dashboard` tab is locked to you (everyone can still view it).

Notes:
- The menu adds the emails as sheet editors for you (they must be Google accounts).
- Safe to run again whenever you change `FACULTY`, or after a course grows past ~990 topics (the protections cover the sheet's current rows). Re-run it once after upgrading so the Reason column gets its protection too.
- No faculty listed for a batch means only you can tick Covered on that tab (the menu tells you).
- Without the script you can do the same by hand: **Data -> Protect sheets and ranges**.
- Tip for faculty: **Data -> Filter views -> Create** with *Status = Pending* hides history for just their own view.

### Upgrading to the Reason column + Dashboard version
1. Paste the new `Code.gs` over the old one **keeping your own `TOKEN` and `FACULTY`**, then **Deploy -> Manage deployments -> pencil -> Version: New version -> Deploy** (same URL).
2. `git pull`. Reload the sheet. Existing tabs get the Reason column automatically on the next `fetch` (or the next Apply permissions).
3. Menu **CPR -> Apply course permissions**, then **CPR -> Build / refresh dashboard**.

### Upgrading from the old single-"Topics"-tab version
1. Paste the new `Code.gs` over the old one **and keep your own `TOKEN`**, then **Deploy -> Manage deployments -> pencil -> Version: New version -> Deploy** (same URL).
2. `git pull`, then `node pwtopics.js fetch`. Course tabs are created.
3. Check them, then delete the old `Topics` tab (the tool ignores it).

---

## Run it from the sheet (GitHub Actions, free) - for you and every faculty

Instead of running commands on a computer, the sheet menu starts the tool on GitHub's free servers. Nobody except you ever sees the portal password: it is stored once as a GitHub secret.

**What the menu does** (CPR menu in the sheet)
- **Fetch topics from portal**: portal -> sheet (same as `node pwtopics.js fetch`).
- **Mark ticked topics on portal**: ticked rows -> portal (same as `mark --apply`), after a confirmation.
- **Check last run**: running / finished OK / failed.
A faculty who is listed in `FACULTY` only runs their own course(s); you (not listed) run all courses. One run at a time; extra clicks wait in line.

**One-time setup (you, about 10 minutes)**
1. GitHub repo -> **Settings -> Secrets and variables -> Actions -> New repository secret**, add four secrets: `PW_EMAIL`, `PW_PASSWORD`, `SHEET_WEBHOOK`, `SHEET_TOKEN` (same values as your `.env`).
2. GitHub -> your profile **Settings -> Developer settings -> Fine-grained tokens -> Generate**: repository access = **only this repo**, permission **Actions: Read and write**. Copy the token (it expires; set a reminder).
3. In `Code.gs` check `GH_OWNER`, `GH_REPO` (and keep your `TOKEN`, `FACULTY`), paste it into Apps Script, **Deploy -> Manage deployments -> New version**.
4. Reload the sheet, menu **CPR -> Setup: save GitHub token (owner only)**, paste the token. It is kept in the script's properties, not in the sheet or the code.
5. Tell faculty to reload the sheet. The first time they click a menu item Google asks them to allow the script (it now calls GitHub): Advanced -> Go to project -> Allow.

**Free limits.** A run takes about 2 minutes; private repos get 2,000 free minutes per month (roughly 900 runs).

**Good to know**
- Anyone with edit access to the sheet can open Apps Script and read the saved GitHub token. It can only start runs of this one workflow, so the worst case is extra runs; the portal password is never in the sheet. Delete the token on GitHub if you ever want to cut access.
- The first run on GitHub logs into the portal from a GitHub server. If the portal refuses that, the run fails; check the log under the repo's Actions tab and tell me.
- You can also start a run yourself: repo -> Actions -> CPR -> Run workflow.

## Weekly routine

| Step | Who | What |
|---|---|---|
| 1 | You | `git pull`, then `node pwtopics.js fetch` (adds the new week's topics below the old ones) |
| 2 | Assistant Faculties | Tick **Covered** on their course tab for the topics they taught |
| 3 | You | `node pwtopics.js mark` -> **dry run**, check the list |
| 4 | You | `node pwtopics.js mark --apply` -> ticks them on the portal and updates Status/Marked at in the sheet |

You can run step 4 as often as you like. Topics already marked are never clicked again, so portal timestamps stay.

## Commands

| Command | What it does |
|---|---|
| `node pwtopics.js fetch` | Portal -> sheet (create tabs, update rows, append new topics). |
| `node pwtopics.js mark` | **Dry run.** Shows what *would* be ticked. Changes nothing on the portal. |
| `node pwtopics.js mark --apply` | Ticks the topics on the portal, then refreshes the sheet. |
| `node pwtopics.js login` | Opens a browser to sign in by hand once; saves the session. Use if automatic login fails or the portal uses SSO. |
| `npm test` | Runs the self-tests (no real portal or sheet needed). |

Flags: `--batch 82` (one batch, repeatable) | `--all` (fetch: also add not-yet-unlocked weeks as Locked) | `--headed` (watch the browser) | `--debug` (save page HTML + screenshots to `debug/`)

### What the `mark` output means
| Result | Meaning |
|---|---|
| `would mark (dry run)` | Ticked in the sheet, not yet on the portal. `--apply` will tick it. |
| `MARKED` | Ticked on the portal just now. |
| `already marked` | The portal already had it ticked (e.g. you did it by hand). Not clicked; the sheet is refreshed to match. |
| `LOCKED` | The portal does not allow ticking yet (session date not reached, or not your session). |
| `NOT FOUND` | Week/topic in the sheet no longer matches the portal. Run `fetch` again. |
| `FAILED` / `clicked - please verify` | The click did not confirm. Check that topic on the portal. |

The summary line also counts rows already marked earlier (history, not listed) and rows not ticked (ignored).
The tool only ever **ticks** topics; it never unticks anything on the portal.

---

## The Dashboard tab (one extra tab, all formulas)

Build it once: menu **CPR -> Build / refresh dashboard**. It reads only the course tabs, so it needs no other data entry. A Reason typed on a course tab, a tick, or a `mark` shows up on the Dashboard straight away.

It is rebuilt automatically after a `fetch` that adds new weeks or a new course tab (the CLI prints `Dashboard: refreshed`). Run the menu item yourself only if you added a tab by hand. If a tab called `Dashboard` already exists that this tool did not create, it is left alone and you are told to rename it. The only thing you ever pick on it is the course in the detail dropdown (kept across rebuilds).

**What it shows (top to bottom)**
1. **Tiles**: courses, topics planned so far, delivered, delivered %, not delivered, not delivered %.
2. **Course summary**, one row per course plus a total: weeks, topics planned, delivered, delivered %, not delivered, not delivered %, health.
3. **Week matrix**: one row per course, one column per week. Each cell is the % of that week's topics planned so far that are delivered (same basis as the week table): green = all, yellow = partly, red = nothing, blank = no such week / nothing due yet. A new week simply adds a column.
4. **Course detail**: pick a course in the yellow dropdown and see its weeks, **newest first**, with planned date, delivered / not delivered, status and the reasons given.
5. **Data table** (bottom): every week of every course, one shaded block per course. The views above read from it.

**Definitions.** *Topics planned* (in the summary and tiles) = topics whose planned date is today or earlier (topics `Not on portal` never count). *Delivered* = Status `Marked`. *Not delivered* = due and not marked, so delivered + not delivered = topics planned, and delivered % + not delivered % = 100%; a class planned for today counts as not delivered until it is ticked. *Health*: `On track` = nothing undelivered, `Watch` = up to 10% of due topics undelivered, `Behind` = more than 10%.

Extra ideas that need no new tab: a pivot or `QUERY` over the course tabs grouped by **Reason** (which reason loses most classes). Group by **BatchID** (column H) to stay rename-proof.

## Updating the tool
```
git pull
```
If a change note says `Code.gs` changed: paste the new `apps_script/Code.gs` (keep your `TOKEN` and your `FACULTY` list), then **Deploy -> Manage deployments -> pencil -> Version: New version -> Deploy**. The URL stays the same.

## Tests (`npm test`)
`npm test` runs two suites. `test/run.js` runs the real `Code.gs` against an in-memory imitation of Google Sheets, and the real command-line tool against a mock portal. `test/formulas.js` builds the Dashboard and evaluates its formulas with HyperFormula against hand-calculated numbers (settings changes and live edits included). It is skipped if `hyperformula` is not installed.
They cover: one tab per course, append-only history across several weeks, faculty ticks never lost, duplicate topic names, renamed topics, hand-marked topics, manual unticks, renamed tabs/courses, permissions on every cell, the Reason column, the Dashboard build/refresh/lock, wrong token, outdated script version.
They can **not** prove how Google itself renders or enforces things (colours, protections). After setup, check once in the real sheet: (1) a tab per course with checkboxes in Covered, (2) pick a Reason on a pending row and check the Dashboard shows it (a `TEXTJOIN`/`UNIQUE`/`CHOOSECOLS` formula and the chart are Google-only and were only syntax-checked), (3) tick a row, `mark` (dry run), `mark --apply`, see Status turn `Marked`, (4) sign in as a faculty (or ask one) and confirm they can edit only their own tab's Covered and Reason cells.

## Troubleshooting

| Problem | Fix |
|---|---|
| `Login did not complete. Page says: ...` | Check `PW_EMAIL` / `PW_PASSWORD` (quote the password if it has `#`). Or run `node pwtopics.js login` and sign in by hand. |
| Session expired / redirected to login | Delete `state.json` and run again, or run `node pwtopics.js login`. |
| `Set SHEET_WEBHOOK ...` | `.env` is missing the sheet values. See setup step 3. |
| `Sheet error: SHEET_TOKEN does not match` | Token in `.env` differs from `TOKEN` in Apps Script. |
| `Sheet error: Unexpected reply ... redeploy` | Apps Script has the old code or was not redeployed as a **New version**. |
| `No batches found` or topics missing | Run `node pwtopics.js fetch --headed --debug` and check `debug/` (HTML + screenshots, no passwords). |
| `browserType.launch: Executable doesn't exist` | Run `npx playwright install chromium`. |
| Many `NOT FOUND` | The portal's topic text changed. Run `fetch` again. |
| Faculty cannot tick | Their email is missing from `FACULTY` or the menu was not re-run; or they have no edit access to the sheet. |

## Security notes
- Keep `.env` and `state.json` (saved login cookies) private. Both are git-ignored. Keep this repo **private**.
- The Apps Script web app is open to "Anyone" but does nothing without the correct token. Treat the token like a password; to rotate it, change `TOKEN`, redeploy a New version, and update `.env`.
- Don't publish the sheet to the web. This tool does not need it.
- If you ever record or screenshot DevTools, the `Cookie` header contains your login token. Log out of the portal afterwards.
- Faculties are sheet editors, so they could still rename a tab (harmless: tabs are found by BatchID) and Google's version history can restore anything.
- Make sure your institute's policy allows automated marking under your login. Use the dry run before `--apply`.

## Files
| File | Purpose |
|---|---|
| `pwtopics.js` | The tool (login, fetch, mark) |
| `.github/workflows/cpr.yml`, `scripts/run.sh` | Cloud runner started from the sheet menu |
| `apps_script/Code.gs` | Receiver pasted into the Google Sheet's Apps Script: tabs, sync, permissions menu |
| `test/` | Self-tests (`npm test`) |
| `.env.example` | Template for your private `.env` |
| `package.json` | Dependency (Playwright) and scripts |

## Roadmap
1. Dashboard tab (formulas + charts) built on the course tabs.
2. Scheduled `fetch` (e.g. GitHub Actions) so the sheet refreshes by itself.
3. Optional: read the portal's own On time / Late label per session.
