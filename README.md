# MBU CPR automation (PW Skills teacher portal)

Automates the weekly "mark topics covered" work for all your courses (batches).

- **No AI, no tokens, no paid services.** Plain Node.js + a headless browser (Playwright).
- **Your portal password never leaves your computer.** It lives only in a local `.env` file.
- **Assistant Faculties never need your login.** They only tick a checkbox in a shared Google Sheet.

## How it works

```
 portal  --(1) fetch-->  Google Sheet "Topics" tab  --(2) faculties tick "Covered"-->  (3) mark  -->  portal
```

1. `fetch` logs in as you, reads every course, and writes the **pending, unlocked** topics to the sheet.
2. Each Assistant Faculty ticks **Covered** for the topics they taught. (Share the sheet with them as *Editor*.)
3. `mark` reads the ticked rows from the sheet and ticks exactly those topics on the portal, as you.

The sheet is private. The script talks to it through a small Google Apps Script web app that is protected by a secret token.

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
1. Create a new Google Sheet (e.g. "MBU CPR").
2. **Extensions -> Apps Script**. Delete the sample code and paste the contents of `apps_script/Code.gs`.
3. On line 6 replace `change-me-to-a-long-random-string` with your own long random string (this is your **token**). Save.
4. **Deploy -> New deployment -> type: Web app**
   - Execute as: **Me**
   - Who has access: **Anyone**  (requests without your token are rejected)
   - Deploy, approve the permissions, copy the **Web app URL** (ends with `/exec`).

### 3. Configure `.env`
Copy `.env.example` to `.env` and fill it in:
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
You should see per-course counts and `Sent N topics to Google Sheet: ok ...`. A **Topics** tab appears in the sheet.

---

## Weekly routine

| Step | Who | What |
|---|---|---|
| 1 | You | `git pull` (get the latest tool), then `node pwtopics.js fetch` |
| 2 | Assistant Faculties | Open the sheet, filter the **Course** column to their course, tick **Covered** for topics taught |
| 3 | You | `node pwtopics.js mark`  -> **dry run**, check the list |
| 4 | You | `node pwtopics.js mark --apply`  -> really ticks the topics on the portal |

You can run step 4 more than once in a week (e.g. as faculties tick topics at different times). Topics already ticked on the portal are **never touched again**, so their original timestamps stay.

Re-running `fetch` keeps ticks that faculties already made. Topics already marked on the portal drop out of the sheet on the next fetch.

---

## Commands

| Command | What it does |
|---|---|
| `node pwtopics.js fetch` | Portal -> sheet. Pending topics of sessions that are already unlocked. |
| `node pwtopics.js mark` | **Dry run.** Reads the sheet, compares with the portal, prints what *would* be ticked. Changes nothing. |
| `node pwtopics.js mark --apply` | Really ticks the topics on the portal. |
| `node pwtopics.js login` | Opens a browser so you can sign in by hand once; saves the session. Use if automatic login fails or the portal uses SSO. |

Flags: `--batch 82` (only this batch id, repeatable) | `--all` (fetch: include sessions not unlocked yet) | `--headed` (watch the browser) | `--debug` (save page HTML + screenshots to `debug/`)

### What the `mark` output means
| Result | Meaning |
|---|---|
| `would mark (dry run)` | Ticked in the sheet, not yet on the portal. `--apply` will tick it. |
| `MARKED` | Ticked on the portal just now. |
| `already marked` | Portal already shows it ticked. Skipped, not touched. |
| `LOCKED` | Portal does not allow ticking yet (session date not reached, or not your session). |
| `NOT FOUND` | Topic text or week in the sheet does not match the portal page (topic renamed?). Don't edit the Topic/Week cells; run `fetch` again. |
| `FAILED` / `clicked - please verify` | The click did not confirm. Open the portal and check that topic. |

Rows **not ticked** in the sheet are ignored (the summary line tells you how many). The tool only ever **ticks** topics; it never unticks anything on the portal.

---

## Sheet layout ("Topics" tab)

| BatchID | Course | Week | Planned | Topic | Covered |
|---|---|---|---|---|---|
| portal batch id | course name | Week N | session date | topic text (exact) | checkbox for faculties |

Don't rename the tab, move or edit the first five columns, or change the header row: the tool matches topics by **BatchID + Week + Topic text**.

---

## Updating the tool
```
git pull
```
If a release notes line says `Code.gs` changed: paste the new `apps_script/Code.gs` into your Apps Script (keep your own `TOKEN`), then **Deploy -> Manage deployments -> pencil icon -> Version: New version -> Deploy**. The URL stays the same.

## Troubleshooting

| Problem | Fix |
|---|---|
| `Login did not complete. Page says: ...` | Check `PW_EMAIL` / `PW_PASSWORD` (quote the password if it has `#`). Or run `node pwtopics.js login` and sign in by hand. |
| Session expired / redirected to login | Delete `state.json` and run again, or run `node pwtopics.js login`. |
| `Set SHEET_WEBHOOK ...` | `.env` is missing the sheet values. See setup step 3. |
| `Sheet read failed` / `forbidden` | `SHEET_TOKEN` differs from `TOKEN` in Apps Script, or the Apps Script was not redeployed as a **New version**. |
| `No batches found` or topics missing | Run `node pwtopics.js fetch --headed --debug` and check the `debug/` folder (HTML + screenshots, no passwords). |
| `browserType.launch: Executable doesn't exist` | Run `npx playwright install chromium`. |
| Many `NOT FOUND` | Portal topic text changed. Run `fetch` again to refresh the sheet. |

## Security notes
- Keep `.env` and `state.json` (saved login cookies) private. Both are git-ignored. Keep this repo **private**.
- The sheet's Apps Script web app is open to "Anyone" but does nothing without the correct token. Treat the token like a password; to rotate it, change `TOKEN` in Apps Script, redeploy a New version, and update `.env`.
- Don't publish the sheet to the web. This tool does not need it.
- If you ever record or screenshot DevTools, the `Cookie` header contains your login token. Log out of the portal afterwards.
- Make sure your institute's policy allows automated marking under your login. Use the dry run before `--apply`.

## Files
| File | Purpose |
|---|---|
| `pwtopics.js` | The tool (login, fetch, mark) |
| `apps_script/Code.gs` | Receiver pasted into the Google Sheet's Apps Script |
| `.env.example` | Template for your private `.env` |
| `package.json` | Dependency (Playwright) |

## Roadmap: CPR reports and dashboard (planned)
Keep everything in the **same spreadsheet** with as few tabs as possible:

1. **`Topics`** (data): one row per topic for *all* courses and weeks, with `Status` (Pending / Marked / Locked), `MarkedAt` and `Covered`. `fetch` updates rows in place instead of rebuilding the tab, so history is kept.
2. **`Dashboard`** (view): formulas and charts only, no typed data: per-course coverage %, overdue topics, on-time vs late, a course x week heatmap, and course/week dropdown filters.
3. Optional later: a scheduled run (GitHub Actions) so the sheet refreshes by itself, and a small `Log` tab if an audit trail of every mark run is needed.
