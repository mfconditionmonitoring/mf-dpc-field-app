# MF-DPC-132 Field App – Project Record

Read this first at the start of every work session. Update it at the end of every session.
This repo is **public**: never put passwords, keys, logins, e-mail lists or client data in this file or the repo.

## Working rules
- Build on what is here. Do not rewrite or replace working parts unless the owner asks for a fully new style.
- If a part's foundation is weak, recommend a rebuild with the reason and wait for the owner's yes.
- Keep changes small; bump the version in all three places listed under "Versions".

## Status (as of 2026-12-09)
- **Pilot phase completed** on the DPC 132 kV OHL inspection round 2026A (Dec 2026).
- Field app **1.9.7** ("complete with open items, no GPS gate"), last commit 2026-12-03.
- Cloud Inbox (Code.gs) **2.4.0**.
- Next phase: further development of the condition monitoring platform (cm.marmulfalcon.com, Synology storage, 33 kV sites PGR / Medco / Daleel).

## What this repo holds
| File | What it is |
|------|-----------|
| `index.html` | The field app (single-file PWA, ~5,000 lines). Inspector, team-leader and field-technician screens, checklists, photos, defects, QA, sign-off, offline queue. |
| `board.html` | Team board: live map (Leaflet) of who is where, last-seen status, "calling the Chief" alert. |
| `Code.gs` | Google Apps Script web app ("Cloud Inbox"). Runs in the MF condition monitoring Google account. |
| `sw.js` | Service worker: offline cache, network-first for app files; uploads and the `/exec` link always go to the network. |
| `manifest.json`, `icon-*.png` | PWA install details (name "MF-DPC-132 Field App", theme #0E5A73). |

Not in this repo: the **processing engine** on the laptop (reads records from the Inbox with an engine key, writes the team register and config, produces reports).

## How it works
1. Field staff sign in on the phone with a **person ID + personal key**. The Inbox checks the key against `config/users.json` in Drive (holds only SHA-256 checker values, written by the engine). Withdrawn people are refused at once.
2. The app works offline; records and original photos queue on the phone (IndexedDB) and send when there is signal.
3. The Inbox files each tower's package and photos in Google Drive under `DPC Inspection Inbox/<round>/<structure>/`, and keeps a live Google Sheet.
4. A **Sev 3** defect e-mails an alert at once (recipients set in Script properties, not in code).
5. The laptop engine pulls the records through the Inbox with its engine key (no Google sign-in on the laptop).

### Cloud Inbox actions
- GET: `ping`, `check` (user exists/active), `config`, `status` (round folders + status).
- POST: `login`, `photo`, `package`, `takeover`, `handback` (tower held by one phone at a time), `engine`, and presence/calling (`beat`, `call`, `callchief`, `callclear`, `presence`).
- Script lock on record writes; presence calls skip the lock.

### Live Sheet tabs
Inspections · Defects · Alerts · Uploads · Sign-ins · Files

### Script properties (set in Apps Script, never in code)
`TEAM_KEY` (first link test only), `ALERT_EMAILS`, `SHEET_ID` (auto), `MEET_URL`, `CHIEF_EMAIL`.

## Checklists in the app
CHK-01A Tower visual (Option A) · CHK-01B Tower visual, live-line section (BOQ A-5) · CHK-02 Thermography (structure row) · CHK-03 · CHK-04 Corona / PD (structure row) · CHK-05 · CHK-06 Night patrol log · CHK-10 Tower earth resistance test.
Defects carry a severity (Sev 3 = alert); open defects from earlier rounds are shown at each tower.

## Roles
Inspector · Team leader (team inspections, QA returns, "returned twice / open 24 h" list) · Field technician (observations and proposals to the team leader) · Chief / E&I Engineer (alerts, calls, engine).

## Locked decisions
- Single-file PWA, no build step, hosted as static files; backend is Apps Script in the MF Google account.
- Person ID + personal key sign-in; keys never stored on the server, only hashes.
- Tower is "held" by one phone; takeover/handback to move it.
- Round lock; team leader's master copy is the one followed.
- No GPS gate on completing a tower (removed in 1.9.7); distance from tower is still recorded.
- Photos are kept as originals (close-up + context per defect).
- QA checklist per inspector (Y / N); only returned QA points are editable.

## Versions – keep in step on every release
- `index.html` → `APP_VERSION`
- `sw.js` → `CACHE` name (e.g. `mf-dpc-132-197`) so phones pick up the update
- `Code.gs` → `VERSION` (Inbox; redeploy the web app as a new version after changes)

## Known points to watch
- The repo is public and `Code.gs` lists SHA-256 values of the engine keys. Safe only while those keys are long and random; consider making the repo private before the next phase.
- `board.html` loads Leaflet from unpkg.com, so the map needs internet.
- Commit messages before 1.8.0 are "Add files via upload" – history before then is not described.

## Change log
- 2026-12-09 – Project record created (no code changed).
- 2026-12-03 – App 1.9.7: complete with open items, no GPS gate.
- 1.9.4 – QA checklist per inspector (Y / N).
- 1.9.0–1.9.3 – Field technician proposals, master copy, round lock, tower lists (not started / unfinished / completed), towers-left progress.
- 1.8.0–1.8.1 – QA fix cards, to-correct list, field technician observations; only returned QA points editable.
- 2026-10-28 – Initial commit.
