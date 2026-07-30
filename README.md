# Rewards & Responsibilities

A phone-sized responsibilities board: Sawyer presses and holds one, drags it
into the Done zone, and lets go. That one gesture is the whole ask — the request lands in
Approvals, which anyone can open, and each row reads *Awaiting approval* so
Sawyer can see exactly what is still outstanding. Approving one is what asks for
the parent password, and the approved minutes then add to the day's video game
time.

**Picking a chore up.** A phone cannot tell "drag this card" from "scroll the
list" at touch-down, so the card waits: hold it still for a fifth of a second and
it comes with you, flick past it and the list scrolls. The grip dots on the right
skip the wait, and a mouse never has to hold at all. Once a card lifts, the
scroller freezes so the list cannot slide out from under the finger, the card
hangs above the finger rather than under it, and it fades once it is over the
zone so the zone's own answer reads through.

**The + button.** *Add a job* is Sawyer's side of the board: name something —
typed, or off the suggestion chips — pick whether it pays **game time or money**,
say how much, and choose *I want to
do it* (it joins today's list as a draggable card marked *my idea*) or *I already
did it* (it goes straight to Approvals). Either way the sheet gets the row, so a
job the kid invented counts and is remembered exactly like one a parent picked.
A job still on the board can be taken back off with the × on its card.

**Rewards.** A responsibility pays one of two things. Game time feeds the Clock
and stops at the daily cap; money just adds up, and Today grows a *Money earned*
card the moment anything on the board pays it. Nothing mixes: a money job can
never stretch the game-time allowance.

**Required responsibilities.** The third kind pays nothing, because it is the
ticket in: a responsibility a parent marks **Required** in Settings has no
minutes or dollars on it — instead, every required one due today must be
dropped in the Done zone before the Clock's start button works. Today shows
them first, in their own *Do these first* section wearing a *Must do* pill,
and the Clock shows the same list as a checklist — ticked off as each lands
in Done — with the start button replaced by *finish your must-dos* until the
list is clear. Dropping the job is what opens the gate; the parent's sign-off
still governs the reward side, so a kid who has done the whole list is not
left staring at a locked clock until a parent is free — and a request a
parent sends back shuts the gate again.

**Scheduling.** Every responsibility says which weekdays it is due and,
optionally, when it starts and ends — homework that does not appear until school
goes back, exercise on Monday/Wednesday/Friday. Only what is due shows up on
Today. Streaks follow the schedule too: a day it was never due neither extends a
run nor breaks it, and doing it on a day off still counts.

The password is asked once per visit to Approvals: a parent working through four
requests types it once, and leaving the tab re-locks it. Settings stays behind
the same password up front, and is where a parent adds a responsibility, retires
one, renames it, changes its icon and colour, switches it between required, game
time and money, and sets its days and dates. Every edit is on the sheet within the second,
including on the other phone.

The **Streaks** tab counts consecutive days. A day counts the moment a job lands
in the Done zone — an unfinished today does not break a run until the day is
over, because the evening has not happened yet. Each job gets a current run, a
best run and the last seven days as dots (filled = done, grey = missed, hollow =
not due); the coop keeps its own. A *perfect day* is everything that was due that
day.

The **Clock** tab is where that time gets spent. Before the start time it counts
down to it and offers *Ask to start early*, which lands in Approvals like any
other request. After it, the same screen counts down what is left — but only
while the timer is running, so minutes banked at four o'clock are still there
after dinner. While any required responsibility is outstanding the countdown
still shows, but the start button gives way to the *Do these first* checklist
until the last one is in the Done zone. The header pill mirrors it from every
tab.

Everything the board knows now lives in the **Rewards and Responsibilities**
Google Sheet, on the `Chore Board Database` tab, through a published Apps Script
web app. Chores, approvals, the coop streak and every setting write back as they
happen, and the sheet is what a device loads on open — so the kid's phone and the
parent's phone see the same board, and the sheet accumulates a day-by-day history.

## Files

| Path | What it is |
| --- | --- |
| `index.html` | The published page. **Generated** — do not hand-edit. |
| `src/page.html` | The real source: markup, styles and the board logic. Edit this. |
| `apps-script/Code.gs` | The Google Sheet backend behind the web app URL. |
| `tools/bundle.py` | `src/page.html` ⇄ `index.html`. |
| `tools/test-sync.js` | End-to-end test of the sync, no browser or deployment needed. |

`index.html` is a self-unpacking bundle: the whole page is one JSON-encoded line
inside `<script type="__bundler/template">`, which is why it is treated as a build
artifact.

```sh
python3 tools/bundle.py inject    # after editing src/page.html
python3 tools/bundle.py check     # exit 1 if the two have drifted
node tools/test-sync.js           # 363 checks, ~70s
```

## Deploying the backend

The web app URL is already baked into the board. What it points at needs the
code:

1. Open the Apps Script project behind
   `https://script.google.com/macros/s/AKfycbw…/exec`
   (Extensions › Apps Script from the sheet, or script.google.com › the project).
2. Paste `apps-script/Code.gs` over `Code.gs` and save.
3. **Deploy › Manage deployments › ✏️ › Version: New version › Deploy.**
   Editing the existing deployment keeps the URL the board already knows;
   a *new* deployment mints a different one.
4. Settings must be **Execute as: Me** and **Who has access: Anyone**. Anything
   narrower and the browser request fails before it reaches the script.
5. In the app: Settings › unlock with the PIN › **Google Sheet** › Sync now.
   The dot goes green and reads *Connected*.

Run `testReadState` from the Apps Script editor first if you want to see what the
board will load — it logs the exact JSON.

To point the board at a different deployment, paste the new URL into the field
under Settings › Google Sheet. It is stored per device.

**If the web app answers but with an error** — the banner reads *hit an error*
rather than *cannot reach*, and Settings shows the server's own words — the
deployment is almost certainly running an older `Code.gs` than the board
expects. `Unknown action: history`, `Unknown op: …` and `Invalid argument:
timeZone` are the tells (that last one took every read and write down at once,
which is why `book()` now falls back to the script's timezone and then UTC
rather than trusting the spreadsheet to name one). The cure is always the
same: paste the current `apps-script/Code.gs` over the project's and deploy a
**new version of the existing deployment**, step 3 above. Queued changes are
kept on each device and drain on the next successful push.

> The `Chore Board Database` tab still has the seeded `activity_log` row for
> `2026-07-28` marked *EXAMPLE ROW — delete me*. Delete it, or the board will show
> Dishes as already approved on that date.

## How the sync behaves

- **localStorage stays the primary store.** A tap is saved locally first, then
  queued in an outbox and pushed. Losing signal mid-chore never loses the chore;
  the queue drains when the connection comes back, and Settings shows how many
  changes are waiting.
- **Everything a person does is written, with its time.** A completion carries
  `completed_at`, asking a parent carries `sent_at`, the sign-off carries
  `approved_at`; a coop night, a settings change and every game-time start,
  pause and early-start ask carry theirs. The sheet is a record you can report
  from, not just a mirror of the current screen.
- **Reads win on open.** Loading, returning to the tab, coming back online, and
  on a timer while the app is visible, the board pulls the sheet — that is how a
  parent's approval on one phone reaches the kid's phone. The timer is **45
  seconds normally and 10 seconds while anyone is waiting** — a chore sent and
  not yet approved, or an early-start ask. That is the only moment two phones
  are watching each other, and it ends by itself.
- **A board that has stopped saving says so.** If the sheet cannot be reached,
  or no web app URL is set, a banner sits under the header on every tab —
  Settings is behind the parent password, so it cannot be the only place the
  problem shows. Tapping it retries, or opens Settings if there is nothing to
  retry to. The banner also says *which* way it is broken: a web app that
  cannot be reached is a wifi-or-URL problem, one that answered with an error
  needs its deployment looked at, and calling both "cannot reach" once sent a
  parent chasing the wrong one.
- **A pending write is never clobbered.** If something is queued when a read
  lands, the read is skipped and the queue is pushed instead.
- **The sheet wins on settings.** Edit `base_minutes`, a chore name or a payout
  straight in the sheet and the board picks it up on the next read. The board
  will not push its built-in defaults over your rows before its first successful
  read.
- **Writes are upserts.** Every op is keyed on the row it targets, so a retry
  after a dropped connection updates the row instead of duplicating it.
- **Untouched columns survive.** `notes`, and the `chicken-coop` chore row the
  board treats as its own card, are never overwritten. A `log` op only writes
  `name` when it carries one, so re-logging a kid-added job as it moves along
  cannot blank the name it was given.
- **Streaks are mirrored locally.** The window from `history` is cached in
  `localStorage` and merged with what the sheet returns, so the flame is right on
  a plane and today's day counts the instant a chore is dropped rather than after
  the next sync.
- **The clock is a timestamp, not a stream.** Starting the timer writes the
  moment it started and nothing more; every device derives the same countdown
  from that, so a running session costs one write instead of one a second. Only
  pausing, running out and the early-start ask write again.

The board posts JSON as `text/plain` on purpose: that keeps it a CORS *simple
request*, and Apps Script web apps cannot answer the preflight `OPTIONS` that an
`application/json` content type would trigger.

## Sheet schema

One tab, one row per record, `record_type` in column A.

| `record_type` | Key | Columns it uses |
| --- | --- | --- |
| `config` | `id` | `value` — `kid_name`, `parent_pin`, `base_minutes`, `start_time` (`HH:MM`), `cap_minutes`, `coop_bonus_minutes`; `completed_at` = when the board last changed it |
| `chore` | `id` | `name`, `detail`, `icon`, `color`, `minutes` (the amount), `reward_kind` (`minutes`/`money`/`required`), `mastery_minutes`, `sort`, `days`, `start_date`, `end_date`; `completed_at` = when the board last changed it |
| `coop_state` | `coop` | `date` (last night locked), `streak_nights`, `completed_at` |
| `play_state` | `play_<date>` | `date`, `value` (seconds of game time used), `mode` (`playing`/`idle`), `completed_at` (when the running session began), `status` (`` /`requested`/`approved` — the early-start ask), `sent_at`, `approved_at` |
| `activity_log` | `<date>_<chore_id>` | `date`, `chore_id`, `mode` (`hour`/`mastery`), `status` (`todo`→`sent`→`approved`), `minutes` (the amount), `reward_kind`, `name` (kid-added jobs only), `completed_at`, `sent_at`, `approved_at` |

Columns are **append-only**. A tab written by an older version is widened in
place on the next request — new headers are named, existing cells are never
touched — so the five that arrived with rewards and scheduling (`reward_kind`,
`color`, `days`, `start_date`, `end_date`) need no migration by hand. `minutes`
holds the amount for both kinds of reward and `reward_kind` says which it is;
a `reward_kind` of `required` has no amount at all — the row gates game time
instead of paying any. (A deployment still running an older `Code.gs` reads
`required` back as a zero-minute game-time chore, so the gate only reaches the
other phone once the current backend is deployed.)
`days` is `"1,3,5"` with 0 = Sunday, stored with the separators because Sheets
would read a bare `0123456` as a number and quietly lose Sunday; empty means
every day.

`completed_at` doubles as "when the board last wrote this row" on `config`,
`chore` and `coop_state`, the same way `play_state` reuses columns rather than
growing the sheet — that stamp is what makes a settings change auditable.

Locking the coop writes **two** rows: `coop_state` for the running streak, and an
`activity_log` row under `chicken-coop` for the night itself, so a report can
answer *which* nights it was locked and when, not only how many in a row right
now. `?action=state` hides that row (the coop is its own card, not a draggable
chore); `?action=history` returns it like any other job, and `clearDay` leaves it
alone — clearing today's chores does not un-lock the coop.

A `chore_id` that starts with `x-` is a job Sawyer added with the + button. It
has no `chore` row, so the `name` column on its `activity_log` row is the only
place its name lives — which is why that column is written for those and left
alone for everything else. `todo` means it is on the board but not finished;
`done` still exists and still shows a **Send** button, which is what a row typed
straight into the sheet as `done` will do.

`play_state` reuses the existing columns rather than growing the sheet, which is
why its seconds live in `value` and its session start in `completed_at`. It is
stored in whole seconds on purpose: rounding to minutes on every pause would
bleed away a few seconds each time the controller went down.

`icon` is one of `dish`, `shovel`, `book`, `pencil`, `calc`, `zap`. The
`chicken-coop` chore row is the board's own nightly card, not a draggable chore —
its payout comes from `coop_bonus_minutes`.

## Web app API

```
GET  ?action=state[&date=YYYY-MM-DD]   -> {ok, date, timezone, config, chores, coop, play, activity}
GET  ?action=history[&days=N]          -> {ok, from, to, days, entries, play, coop}
GET  ?action=ping                      -> {ok, pong}
POST {"ops":[ … ]}                     -> {ok, applied, results}
```

`history` is what the Streaks tab counts and what a report reads: every
`activity_log` row in the last N days (45 by default, 370 max) with all three of
its timestamps, the game time spent on each of those days, and the coop's night
count. It is a separate action on purpose — the board pulls `state` on a 10-to-45
second timer and `history` only when a day rolls, when the tab is opened, or
every five minutes.

Ops, applied in order under a script lock:

```js
{t:'log',      date, choreId, mode, minutes, status, name, completedAt, sentAt, approvedAt}
{t:'unlog',    date, choreId}
{t:'coop',     date, streak, minutes, at}
{t:'play',     date, usedSec, running, runStartedAt, early, requestedAt, approvedAt}
{t:'clearDay', date}   // drops the day's activity_log *and* play_state rows,
                       // but leaves the coop's night alone
{t:'delChore', choreId}
{t:'settings', at, config:{…}, chores:[{id, name, detail, icon, color, minutes,
               reward_kind, mastery_minutes, sort, days, start_date, end_date}]}
```

Every op carries the time the thing happened — `completedAt` / `sentAt` /
`approvedAt` on a chore, `at` on a coop night or a settings change,
`runStartedAt` on the game clock — so the sheet is a record and not just a
current-state mirror.

Errors come back as `{ok:false, error:"…"}` with HTTP 200 — Apps Script has no
way to set a status code on a `ContentService` reply.

## Hosting note

The published page pulls React, ReactDOM and Babel from `unpkg.com` at load, so
it needs the network to boot even though it works offline once running. Sync also
needs an origin that is allowed to call out — GitHub Pages or any normal static
host is fine; a sandboxed preview frame with a `connect-src 'self'` policy will
block the calls and the board will sit on *Sync problem*.
