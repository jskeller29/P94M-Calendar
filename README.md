# P94M Calendar

A Google Apps Script, bound to a Google Sheet, that keeps P94M's Google Calendars
in sync with the school website's (Edlio) calendar and makes sure ParentSquare
doesn't show events twice.

## How the calendars fit together

```
 p94m.org (Edlio) calendar ──► this script ──► General calendar ─────────────┐
                                    │     └──► site calendars (P94M @ 15, …) ──┴─► imported into ParentSquare
                                    │
 ParentSquare calendar feed ────────┘   (read only, to find duplicates)
```

ParentSquare's calendar feed holds two kinds of events:

- **Copies of our calendars.** ParentSquare imports General and the site
  calendars, so everything we put on them comes back in its feed. The script
  ignores these.
- **ParentSquare's own posts.** When someone posts in ParentSquare and adds a
  calendar date, it appears in the feed with an ID ending `@parentsquare.com`.

If one of ParentSquare's own posts is the same event as a website event, the
website event is **left off all our calendars** (General and the site
calendars), so families see it once in ParentSquare,
not twice. Two events count as the same when they are on the same day, start
within 60 minutes of each other, and share most of their title words. Words like
"District 75"/"D75", punctuation, curly quotes and plurals don't count, so
"District 75 Stress Free Saturday" matches "Stress Free Saturdays".

The **ParentSquare** tab lists every ParentSquare post and what happened to it.

## Where events go

| The website event is for… | It goes on… |
|---|---|
| every site (school-wide), or no particular site | General |
| some sites | each of those sites' calendars |
| Clinton (no calendar of its own) | General |

Sites come from the website's categories (`P94M @ P15M`, `P94M @ P188M`, …). An
event with no site category can still be placed by its title or location, e.g.
`(15: Grades 3-5) Solar One`, `P276M …`, `@ 188`.

ParentSquare posts are never copied onto our calendars: ParentSquare already
shows them, and it would import the copy back.

Most website events are tagged with every site, so they count as school-wide
and go on General only. A site calendar only gets events for some of the
sites (for example `(276) Winter Wonderland`). To put school-wide events on
every site calendar as well, tick *Also put school-wide events on site
calendars* on the Settings tab. Families who see both General and a site
calendar in ParentSquare would then see those events twice.

## The spreadsheet

**Calendar Tools** menu:

| Item | What it does |
|---|---|
| Sync now | Reads both feeds and updates the calendars. Asks for the ParentSquare link if it isn't saved yet. |
| Preview (no calendar changes) | Same, but only fills in the tabs and shows what *would* change. |
| Hide selected events | Select rows on the Events tab first. Those events come off the calendars. |
| Set ParentSquare feed link… | Stores the ParentSquare link privately (see below). |
| Check ParentSquare link | Downloads the saved feed and lists the ParentSquare posts in it. |
| Turn on / off hourly auto-sync | Runs the sync every hour. Google emails you if a run fails. |
| Settings ▸ Open Settings tab | |
| Settings ▸ Delete old tabs… | Removes `OUTPUT` and the per-site tabs from the previous version. |

Tabs:

- **Dashboard**: last run, what changed on each calendar, any problems.
- **Events**: every event in range, which calendars it's on, and why (filterable).
- **ParentSquare**: ParentSquare's own posts and what each one replaced.
- **Hidden**: events you've taken off the calendars. Delete a row to bring one back.
  (This was the `Deleted` tab. Its IDs carry over.)
- **Settings**: feed link, calendar IDs, site categories, options.

### How syncing works

Each event the script creates is tagged with its website ID. A sync adds new
events, updates changed ones and removes deleted ones. Nothing is deleted and
re-created, so event IDs stay the same, which keeps ParentSquare's import stable.
Events you add to these calendars by hand are never touched.

Events that are already over are never added. Once a ParentSquare post's day
has passed it drops out of ParentSquare's feed, and the website copy must not
come back onto General then.

The previous version deleted and re-created every event on each run, so the
first sync after upgrading does a one-time cleanup of the nine original
calendars. It keeps the old events that match (and their IDs) and removes the
other untagged events in the sync range, as the old version would have.

### Safety checks

- If the ParentSquare feed can't be downloaded, sends back something that isn't
  a calendar, or has no events at all, the sync stops without changing
  anything. Otherwise the duplicates would come back on General.
- If no ParentSquare link is saved, the sync still runs, but the Dashboard and
  the ParentSquare tab say in red that ParentSquare was not checked.
- If the website feed comes back empty, the sync stops without changing anything.
- If the six script files aren't all the same release (one was missed when
  updating), the sync stops and the Dashboard names the out-of-date files.
- Only one sync runs at a time.
- If Google Sheets briefly refuses a request ("Service Spreadsheets failed while
  accessing document…"), the script tries again twice. If the Events or
  ParentSquare tab still can't be written, the calendars are still updated and
  the Dashboard lists it under Problems.

## Setup

When updating, replace all six files. The Dashboard's *Version* row shows the
release in use, and a sync stops and names any file that is out of date.

1. Open the Google Sheet, then **Extensions ▸ Apps Script**.
2. Delete the old files: `parser.gs`, `router.gs`, `calendar.gs`, `menu.gs`.
3. **Project Settings** (gear icon): set the time zone to
   `(GMT-05:00) Eastern Time - New York`. Optionally tick *Show "appsscript.json"*
   and paste in [`src/appsscript.json`](src/appsscript.json).
4. Back in the editor, add one script file per file in [`src/`](src) with the
   same names (`Config`, `Ics`, `Events`, `CalendarSync`, `Sheets`, `Menu`) and
   paste in each file's contents. Save.
5. Reload the spreadsheet. A **Calendar Tools** menu appears.
6. **Calendar Tools ▸ Set ParentSquare feed link…** and paste the ParentSquare
   calendar link (`webcal://parentsquare.com/schools/47541/users/…/calendar.ics`).
   Sync now and Preview also ask for it if it's missing, and a link pasted
   anywhere on the Settings tab works too. Subscribing to the feed in Google
   Calendar does **not** give it to the script. Google asks you to authorize the
   script the first time.
   Then **Calendar Tools ▸ Check ParentSquare link** should list ParentSquare's
   own posts and the copies of General.
7. **Calendar Tools ▸ Preview**, then check the Dashboard, Events and
   ParentSquare tabs.
8. **Calendar Tools ▸ Sync now.**
9. **Calendar Tools ▸ Turn on hourly auto-sync.**
10. **Calendar Tools ▸ Settings ▸ Delete old tabs…**

**The ParentSquare link is private.** It contains a personal access token, and
this repository is public. It is kept in the script's Script Properties (Project
Settings ▸ Script Properties), never in the code. A link pasted into the
Settings tab is moved there at the next sync and the cell then shows "✓ Saved".
Don't commit it.

### Using clasp instead of copy and paste

```bash
npm install -g @google/clasp
```

```bash
clasp login
```

Create `.clasp.json` in the repository root (it's git-ignored) with your
script's ID and `"rootDir": "src"`:

```json
{ "scriptId": "<your script id>", "rootDir": "src" }
```

```bash
clasp push
```

## Settings

| Setting | Default | |
|---|---|---|
| Website (Edlio) feed | `https://www.p94m.org/apps/events/ical/?id=0&…` | `webcal://` links work too |
| General calendar ID | `c_353ce291…@group.calendar.google.com` | the calendar ParentSquare imports |
| Days of past events to keep in sync | 15 | older events are left as they are |
| Days ahead to sync | 400 | |
| ParentSquare match: start times within (minutes) | 60 | |
| Also put site events on General | off | |
| Also put school-wide events on site calendars | off | |

The **Sites** table has a row per site: its name, calendar ID (blank sends its
events to General, as for Clinton), its category name on the website, and its
title code.

## Code

| File | |
|---|---|
| `src/Ics.gs` | Downloads and parses `.ics` feeds, including repeating events |
| `src/Events.gs` | ParentSquare matching, site routing, rows for the tabs |
| `src/CalendarSync.gs` | Adds, updates and removes Google Calendar events |
| `src/Sheets.gs` | Writes the tabs |
| `src/Config.gs` | Defaults and the Settings tab |
| `src/Menu.gs` | Menu, sync run, triggers |

## Tests

Needs Node 18 or later. No packages to install.

```bash
npm test
```

- `tests/run-tests.js`: parsing, repeating events, matching and routing, checked
  against real copies of the three feeds saved on Dec 2, 2026 (`tests/fixtures/`).
- `tests/smoke-test.js`: runs the menu functions against mock Sheets and
  Calendar services, starting from the General calendar's real contents, to
  check the first-run cleanup, duplicate removal, hiding, and that a second run
  changes nothing.
- `tests/upgrade-path-test.js`: a first sync with no ParentSquare link, then the
  link pasted into the Settings tab and a second sync that removes the
  duplicates.
