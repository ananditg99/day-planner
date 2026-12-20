# Day Planner

Anandit's day planner as its own phone app: Personal and Work tasks, Google Calendar, Plan my day, daily items, streaks and the evening wrap-up.

- **App:** https://ananditg99.github.io/day-planner/ (install from Chrome or Samsung Internet)
- **Data:** the Google Sheet "Day Planner data" in Anandit's Drive. Blocks and plan items are events on his Google Calendar.
- **Link:** `apps-script/Code.gs` runs inside that Sheet (Extensions > Apps Script) as a web app. The app sends it a key from the Sheet's Connect tab with every request.

No personal data or keys are stored in this repo.

## Sheet layout

| Tab | Columns |
|---|---|
| Tasks | id, title, group (personal/work), list, due (YYYY-MM-DD), done (TRUE/FALSE), doneOn, notes, parent, repeat, order, created, blockId, blockDate, blockStart (HH:MM), blockEnd, blockName |
| Daily | id, name, minutes |
| Plans | date, key (Daily id), name, start (HH:MM, 24:00+ = after midnight), minutes, done |
| Plan events | date, key, eventId, start, minutes |
| Log | date, active, wrapped |
| Settings | key, value (name, gap, bedtime) |
| Connect | web app link and key. Private: don't share or copy it. |

All cells are plain text. To add a task by hand: new row in Tasks with a unique id (any short random letters), title, group, done FALSE. The app picks it up next time it opens or on Refresh now.

## Updating the app

Edit `index.html`, push to `main`; GitHub Pages republishes in a minute or two. Bump `CACHE` in `sw.js` when the shell files change so phones fetch the new copy.
