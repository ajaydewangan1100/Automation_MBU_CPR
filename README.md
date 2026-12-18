# PW Skills weekly topics - fetch & mark (Node.js)

Runs on YOUR computer with YOUR login from `.env`. No AI, no tokens, nothing sent to anyone.

## One-time setup
1. Install Node.js 18+; in this folder run:  `npm install`  then  `npx playwright install chromium`
2. Copy `.env.example` to `.env` and fill PW_EMAIL / PW_PASSWORD.
3. (Optional, shared sheet) New Google Sheet > Extensions > Apps Script > paste `apps_script/Code.gs`, set TOKEN >
   Deploy > Web app (Execute as: Me, Access: Anyone). Put the URL in SHEET_WEBHOOK and the token in SHEET_TOKEN in `.env`.
   Then File > Share > Publish to web > sheet "Topics" > CSV, and keep that link.

## If automatic login fails
Run `node pwtopics.js login`, sign in by hand in the window that opens (works for SSO/any form). The session is saved in `state.json`; then use fetch/mark as usual. Repeat when the session expires.

## Every week
1. `node pwtopics.js fetch`  - logs in, reads all batches, writes pending unlocked topics to `topics.csv` and the "Topics" sheet.
   Share the sheet with the Assistant Faculties; they only tick **Covered**.
2. `node pwtopics.js mark --csv "<published CSV link>"`          - dry run
3. `node pwtopics.js mark --csv "<published CSV link>" --apply`  - ticks on the portal, writes `mark_report.csv`

No Google Sheet? Put TRUE in Covered inside `topics.csv` and use `--csv topics.csv`.

Flags: `--headed` watch browser | `--debug` save HTML/screenshots to `debug/` | `--batch 82` one batch | `--all` include locked sessions
`state.json` holds login cookies - keep private.
