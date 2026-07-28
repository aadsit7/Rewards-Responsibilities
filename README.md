# Rewards & Responsibilities

A phone-sized chore board: Sawyer drags a chore into the Done zone and taps
**Send**. The request lands in Approvals, which anyone can open — each row reads
*Awaiting approval*, so Sawyer can see exactly what is still outstanding.
Approving one is what asks for the parent password, and the approved minutes then
add to the day's video game time.

The password is asked once per visit to Approvals: a parent working through four
requests types it once, and leaving the tab re-locks it. Settings stays behind
the same password up front.

The **Clock** tab is where that time gets spent. Before the start time it counts
down to it and offers *Ask to start early*, which lands in Approvals like any
other request. After it, the same screen counts down what is left — but only
while the timer is running, so minutes banked at four o'clock are still there
after dinner. The header pill mirrors it from every tab.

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
node tools/test-sync.js           # 163 checks, ~15s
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

> The `Chore Board Database` tab still has the seeded `activity_log` row for
> `2026-07-28` marked *EXAMPLE ROW — delete me*. Delete it, or the board will show
> Dishes as already approved on that date.

## How the sync behaves

- **localStorage stays the primary store.** A tap is saved locally first, then
  queued in an outbox and pushed. Losing signal mid-chore never loses the chore;
  the queue drains when the connection comes back, and Settings shows how many
  changes are waiting.
- **Reads win on open.** Loading, returning to the tab, and every 45 seconds
  while the app is visible, the board pulls the sheet — that is how a parent's
  approval on one phone reaches the kid's phone.
- **A pending write is never clobbered.** If something is queued when a read
  lands, the read is skipped and the queue is pushed instead.
- **The sheet wins on settings.** Edit `base_minutes`, a chore name or a payout
  straight in the sheet and the board picks it up on the next read. The board
  will not push its built-in defaults over your rows before its first successful
  read.
- **Writes are upserts.** Every op is keyed on the row it targets, so a retry
  after a dropped connection updates the row instead of duplicating it.
- **Untouched columns survive.** `notes`, and the `chicken-coop` chore row the
  board treats as its own card, are never overwritten.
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
| `config` | `id` | `value` — `kid_name`, `parent_pin`, `base_minutes`, `start_time` (`HH:MM`), `cap_minutes`, `coop_bonus_minutes` |
| `chore` | `id` | `name`, `detail`, `icon`, `minutes`, `mastery_minutes`, `sort` |
| `coop_state` | `coop` | `date` (last night locked), `streak_nights` |
| `play_state` | `play_<date>` | `date`, `value` (seconds of game time used), `mode` (`playing`/`idle`), `completed_at` (when the running session began), `status` (`` /`requested`/`approved` — the early-start ask), `sent_at`, `approved_at` |
| `activity_log` | `<date>_<chore_id>` | `date`, `chore_id`, `mode` (`hour`/`mastery`), `status` (`done`→`sent`→`approved`), `minutes`, `completed_at`, `sent_at`, `approved_at` |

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
GET  ?action=ping                      -> {ok, pong}
POST {"ops":[ … ]}                     -> {ok, applied, results}
```

Ops, applied in order under a script lock:

```js
{t:'log',      date, choreId, mode, minutes, status, completedAt, sentAt, approvedAt}
{t:'unlog',    date, choreId}
{t:'coop',     date, streak}
{t:'play',     date, usedSec, running, runStartedAt, early, requestedAt, approvedAt}
{t:'clearDay', date}   // drops the day's activity_log *and* play_state rows
{t:'settings', config:{…}, chores:[{id, name, detail, icon, minutes, mastery_minutes, sort}]}
```

Errors come back as `{ok:false, error:"…"}` with HTTP 200 — Apps Script has no
way to set a status code on a `ContentService` reply.

## Hosting note

The published page pulls React, ReactDOM and Babel from `unpkg.com` at load, so
it needs the network to boot even though it works offline once running. Sync also
needs an origin that is allowed to call out — GitHub Pages or any normal static
host is fine; a sandboxed preview frame with a `connect-src 'self'` policy will
block the calls and the board will sit on *Sync problem*.
