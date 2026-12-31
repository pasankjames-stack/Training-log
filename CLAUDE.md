# Training Log (Health Track)

A single-user training and nutrition tracker. The front end is a static web app (PWA); the back end is a Google Apps Script web app that reads and writes a Google Sheet and calls the Claude API for meal estimates.

## Structure

| Path | What it is |
|------|------------|
| `index.html` | Main app: workout log, routines, meals, weights. Talks to the Apps Script web app. |
| `dashboard.html` | Dashboard view, same back end. |
| `sw.js` | Service worker for offline / install as an app. |
| `apps-script/` | Apps Script back end, synced with Google using [clasp](https://github.com/google/clasp). |
| `apps-script/Code.js` | All server code: `doGet` / `doPost` handlers, Sheet reads/writes, Claude calls, warm-up cache. |
| `apps-script/appsscript.json` | Apps Script manifest (time zone, V8 runtime, web app access settings). |
| `apps-script/.clasp.json` | Links the folder to the Apps Script project (Script ID only, not a secret). |

The front end is also deployed on Google Cloud Run.

## Apps Script workflow (clasp)

The Apps Script code lives in `/apps-script` and is synced with clasp. GitHub is the source of truth.

- Push code to Apps Script (run from `/apps-script`):
  ```bash
  clasp push
  ```
- Update the live web app (keeps the same `/exec` URL):
  ```bash
  clasp deploy -i AKfycbxB6ZMyoix4ygEgL5TzXNN0uNX_bVd9uy5D_bKDwy0Z9i3sZSE7z7crlOI3LqIcBKft -d '<description>'
  ```
  `AKfycbxB6ZMy…KBft` is the main deployment: `index.html` and `dashboard.html` call its `/exec` URL. Always redeploy to this ID. `clasp deploy` without `-i` creates a new deployment with a new URL, which the app does not use.
- List deployments: `clasp deployments`
- If clasp says you are not logged in: `clasp login` (credentials go to `~/.clasprc.json`, never into this repo).

## Rules

- **Never edit code in the online Apps Script editor anymore.** Edit in this repo, commit, then `clasp push` and `clasp deploy`. Edits made online get overwritten by the next `clasp push`.
- **Secrets live in Cloud Run env vars / Script Properties, never in code.** The Apps Script reads `ANTHROPIC_KEY` and `APP_TOKEN` from Script Properties. Never commit keys, tokens, `.clasprc.json`, `.env` files or service-account JSON (`.gitignore` blocks the common ones).
- Pushing or deploying changes the live app. Only do it when asked.
