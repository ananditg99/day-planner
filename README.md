# Day Planner

Anandit's day planner as its own phone app. Tasks carry an optional time and length, Today shows them as a timeline with an "Anytime today" list underneath, Plan my day sorts whatever is waiting, repeating tasks come back each day, and the evening wrap-up moves anything unfinished to tomorrow. Reminders arrive at each task's time, even when the app is closed.

- **App:** https://ananditg99.github.io/day-planner/ (install from Chrome or Samsung Internet)
- **Data:** the Google Sheet "Day Planner data" in Anandit's Drive.
- **Link:** `apps-script/Code.gs` runs inside that Sheet (Extensions > Apps Script) as a web app. The app sends it a key from the Sheet's Connect tab with every request.
- **Carry-over:** unfinished tasks from earlier days move to today by themselves (one-offs lose their time and show under Anytime today; daily repeats keep their time; weekly and monthly repeats stay on their day). The app does it right after it reads the Sheet, and the script does it once a day after midnight.
- **Reminders:** the same script runs every minute on a timer and sends a standard web push (VAPID) to each phone that turned reminders on. The push carries no data; the app's service worker asks the script which tasks are due and shows them. No Firebase or other account is involved. The signing key is made by `setup` and kept in the script's properties.

No personal data or keys are stored in this repo. Google Calendar is not used.

## Look and movement

Black only. One glass material for things you can press, three kinds of type (Pinyon Script for page names, EB Garamond for headings and details, Montserrat for task names and labels; all under the SIL Open Font License, kept in `fonts/` so they work offline), and red only for now and for warnings. Today's tasks are drawn as a dial of quarter-hour marks.

Anything that travels runs on a spring (`Motion` in `index.html`): pages, the tab bar's lens and the sheets follow the finger, keep its speed and can be caught mid-way. `morph` glides list rows to their new place after a change. Both switch off when the phone asks for less motion, and the tab bar drops its blur by itself on a phone that can't keep up.

The earlier light design is commit `026c681`; its `index.html`, `sw.js` and `manifest.webmanifest` bring it back (bump `CACHE` when doing so).

## Sheet layout

| Tab | Columns |
|---|---|
| Tasks | id, title, group (personal/work; kept filled, not shown in the app), list, due (YYYY-MM-DD), time (HH:MM, empty = anytime), mins, done (TRUE/FALSE), doneOn, notes, parent, repeat (daily/weekly/monthly), order, created |
| Log | date, active, wrapped |
| Settings | key, value (name, dayStart, dayEnd, lead = minutes before a task to remind, schema) |
| Connect | web app link and key. Private: don't share or copy it. |

Daily, Plans and Plan events are from the older calendar version. The script read them once when it moved to this layout (everyday items became daily repeating tasks; tasks placed in calendar blocks took the block's day and time) and leaves them as they are.

All cells are plain text. To add a task by hand: new row in Tasks with a unique id (any short random letters), title, group, done FALSE, and optionally due, time and mins. The app picks it up next time it opens or on Refresh now.

## Updating

- **App:** edit `index.html` or `sw.js`, push to `main`; GitHub Pages republishes in a minute or two. Bump `CACHE` in `sw.js` when the shell files change.
- **Script:** paste the new `Code.gs` into the Sheet's Apps Script, run `setup`, then Deploy > Manage deployments > edit > Version: New version > Deploy. The web app URL stays the same.
