/**
 * Rewards & Responsibilities — Google Sheet backend for the chore board.
 *
 * Paste this into the Apps Script project behind the published web app, then
 * Deploy › Manage deployments › edit › Version: New version › Deploy.
 * The deployment must be "Execute as: Me" and "Who has access: Anyone" —
 * anything narrower makes the browser request fail before it reaches this code.
 *
 * Reads:   GET  ?action=state[&date=YYYY-MM-DD]  -> config, chores, coop, activity
 *          GET  ?action=history[&days=N]         -> the window the Streaks tab counts
 *          GET  ?action=ping                     -> liveness check
 * Writes:  POST {"ops":[ ... ]}                  -> applied in order
 *
 * The board posts JSON as text/plain on purpose: that keeps it a CORS "simple
 * request", and Apps Script web apps cannot answer the preflight OPTIONS that
 * an application/json content type would trigger.
 *
 * Ops the board sends:
 *   {t:'log',      date, choreId, mode, minutes, rewardKind, status, name, completedAt, sentAt, approvedAt}
 *   {t:'unlog',    date, choreId}
 *   {t:'coop',     date, streak, minutes, at}
 *   {t:'clearDay', date}
 *   {t:'play',     date, usedSec, running, runStartedAt, early, requestedAt, approvedAt}
 *   {t:'delChore', choreId}
 *   {t:'settings', at, config:{...}, chores:[{id, name, detail, icon, minutes,
 *                  mastery_minutes, sort, reward_kind, color, days, start_date, end_date}]}
 *
 * Every op carries the time the thing happened, so the sheet is a record and
 * not just a current-state mirror: completedAt / sentAt / approvedAt on a chore,
 * `at` on a coop night or a settings change, runStartedAt on the game clock.
 *
 * Every op is an upsert or a delete keyed on the row's identity, so a retry
 * after a dropped connection re-applies cleanly instead of duplicating rows.
 */

/** Spreadsheet holding the board. Leave '' if this project is bound to it. */
var SHEET_ID = '11mkT_zS7sVSk_MPmQp53CMuNti9sg6q-Qgc-pNw3Zuk';
var TAB_NAME = 'Chore Board Database';

/**
 * Columns are append-only: a sheet written by an older version is widened in
 * place by ensureWidth() and the new cells read as ''. Never reorder these.
 *
 * The last five arrived with rewards and scheduling:
 *   reward_kind  'minutes' | 'money' | 'required' — what `minutes` on this row
 *                means, since a responsibility can pay game time or actual
 *                money. 'required' pays nothing: every required chore due on a
 *                day must be done before the board lets game time start.
 *   color        the tile colour on the board
 *   days         which weekdays it is due, '0,1,2' with 0 = Sunday. Empty is
 *                every day.
 *   start_date   not on the board before this (homework starts when school does)
 *   end_date     …and not after it
 */
var COLS = ['record_type', 'id', 'value', 'name', 'detail', 'icon', 'minutes',
  'mastery_minutes', 'sort', 'date', 'chore_id', 'mode', 'status',
  'completed_at', 'sent_at', 'approved_at', 'streak_nights', 'notes',
  'reward_kind', 'color', 'days', 'start_date', 'end_date'];

/**
 * `minutes` holds the amount either way; this says what the amount is.
 * 'required' is the amountless third kind — the gate in front of the clock.
 */
var REWARD_KINDS = ['minutes', 'money', 'required'];

/** The coop is its own card in the app, not a draggable chore. */
var COOP_CHORE_ID = 'chicken-coop';
var CONFIG_KEYS = ['kid_name', 'parent_pin', 'base_minutes', 'start_time',
  'cap_minutes', 'coop_bonus_minutes'];

/**
 * 'todo' is a job the kid asked for with the + button and has not finished
 * yet: it is on today's board and in the sheet, but it has earned nothing and
 * it does not count towards a streak. The other three are the usual journey.
 */
var STATUSES = ['todo', 'done', 'sent', 'approved'];

/** How far back ?action=history looks when the caller does not say. */
var HISTORY_DAYS = 45;

/**
 * One play_state row per day holds the game-time clock. It reuses the existing
 * columns rather than growing the sheet:
 *   value        seconds of game time used today (whole seconds, no rounding
 *                to minutes — a pause every few minutes would bleed away)
 *   mode         'playing' while a session is running, 'idle' otherwise
 *   completed_at when the running session started, to the second
 *   status       '' | 'requested' | 'approved' — the early-start ask
 *   sent_at      when early start was asked for
 *   approved_at  when a parent granted it
 */
var EARLY_STATES = ['requested', 'approved'];

// ── Entry points ────────────────────────────────────────────────────────────

function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    var action = p.action || 'state';
    if (action === 'ping') return json({ ok: true, pong: true, tab: TAB_NAME });
    if (action === 'history') return json(readHistory(p.days));
    if (action !== 'state') throw new Error('Unknown action: ' + action);
    return json(readState(p.date || ''));
  } catch (err) {
    return json({ ok: false, error: msg(err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    // Two phones can tap at the same moment; serialise so neither read-modify
    // -write pass sees a half-applied sheet.
    lock.waitLock(25000);
    var body = parseBody(e);
    var ops = body.ops || (body.op ? [body.op] : []);
    if (!ops.length) throw new Error('No ops in the request');
    var b = book();
    var results = [];
    for (var i = 0; i < ops.length; i++) results.push(applyOp(b, ops[i]));
    SpreadsheetApp.flush();
    return json({ ok: true, applied: results.length, results: results });
  } catch (err) {
    return json({ ok: false, error: msg(err) });
  } finally {
    try { lock.releaseLock(); } catch (ignored) {}
  }
}

// ── Read ────────────────────────────────────────────────────────────────────

function readState(dateStr) {
  var b = book();
  var today = dateStr ? reqDate(dateStr) : Utilities.formatDate(new Date(), b.tz, 'yyyy-MM-dd');
  var config = {}, chores = [], activity = [];
  var coop = { date: '', streak_nights: 0 };
  var play = blankPlay();

  readRows(b.sh).forEach(function (r) {
    var type = String(r.record_type || '').trim();
    var id = String(r.id || '').trim();
    if (type === 'config') {
      if (!id) return;
      config[id] = id === 'start_time' ? normTime(r.value, b.tz) : scalar(r.value, b.tz);
    } else if (type === 'chore') {
      if (!id || id === COOP_CHORE_ID) return;
      chores.push({
        id: id, name: String(r.name || ''), detail: String(r.detail || ''),
        icon: String(r.icon || '') || 'dish', minutes: numOr(r.minutes, 0),
        mastery_minutes: numOr(r.mastery_minutes, 0), sort: numOr(r.sort, 999),
        reward_kind: normKind(r.reward_kind), color: String(r.color || ''),
        days: normDays(r.days), start_date: normDate(r.start_date, b.tz),
        end_date: normDate(r.end_date, b.tz)
      });
    } else if (type === 'coop_state') {
      coop = { date: normDate(r.date, b.tz), streak_nights: numOr(r.streak_nights, 0) };
    } else if (type === 'play_state') {
      if (normDate(r.date, b.tz) !== today) return;
      play = {
        date: today,
        used_seconds: Math.max(0, numOr(r.value, 0)),
        running: String(r.mode || '').trim() === 'playing',
        run_started_at: normStamp(r.completed_at, b.tz),
        early: EARLY_STATES.indexOf(String(r.status || '').trim()) >= 0 ? String(r.status).trim() : '',
        requested_at: normStamp(r.sent_at, b.tz),
        approved_at: normStamp(r.approved_at, b.tz)
      };
    } else if (type === 'activity_log') {
      if (normDate(r.date, b.tz) !== today) return;
      // The coop's night is in the log for reporting, but the board draws it
      // from coop_state — handing it back here would land it on the chore list
      // as a job nobody recognises.
      if (String(r.chore_id || '').trim() === COOP_CHORE_ID) return;
      activity.push({
        id: id, date: today, chore_id: String(r.chore_id || '').trim(),
        mode: String(r.mode || 'hour'), status: String(r.status || 'done'),
        // Only a kid-added job fills this in — a chore already has a name.
        name: String(r.name || ''),
        minutes: numOr(r.minutes, 0), reward_kind: normKind(r.reward_kind),
        completed_at: normStamp(r.completed_at, b.tz),
        sent_at: normStamp(r.sent_at, b.tz),
        approved_at: normStamp(r.approved_at, b.tz)
      });
    }
  });

  chores.sort(function (a, z) { return a.sort - z.sort; });
  return {
    ok: true, date: today, timezone: b.tz, config: config, chores: chores,
    coop: coop, play: play, activity: activity
  };
}

function blankPlay() {
  return {
    date: '', used_seconds: 0, running: false, run_started_at: '',
    early: '', requested_at: '', approved_at: ''
  };
}

/**
 * Every activity row in the last N days, which is all the Streaks tab needs to
 * count consecutive days. It is deliberately separate from readState: the board
 * pulls state every 45 seconds and this only when a day rolls or the tab opens.
 */
function readHistory(daysParam) {
  var b = book();
  var now = new Date();
  var days = Math.max(1, Math.min(370, Math.round(numOr(daysParam, HISTORY_DAYS))));
  var today = Utilities.formatDate(now, b.tz, 'yyyy-MM-dd');
  var from = Utilities.formatDate(new Date(now.getTime() - (days - 1) * 86400000), b.tz, 'yyyy-MM-dd');
  var entries = [];
  var play = [];
  var coop = { date: '', streak_nights: 0 };

  readRows(b.sh).forEach(function (r) {
    if (isType(r, 'coop_state')) {
      coop = { date: normDate(r.date, b.tz), streak_nights: numOr(r.streak_nights, 0) };
      return;
    }
    var isPlay = isType(r, 'play_state');
    if (!isPlay && !isType(r, 'activity_log')) return;
    var date = normDate(r.date, b.tz);
    // ISO dates sort as strings, so the window is a plain comparison.
    if (!date || date < from || date > today) return;
    if (isPlay) {
      // How much game time a day actually spent, which is the other half of
      // any report about it: earned on one side, played on the other.
      play.push({ date: date, used_seconds: Math.max(0, numOr(r.value, 0)) });
      return;
    }
    var choreId = String(r.chore_id || '').trim();
    if (!choreId) return;
    entries.push({
      date: date, chore_id: choreId,
      status: String(r.status || 'done').trim() || 'done',
      mode: String(r.mode || 'hour'), minutes: numOr(r.minutes, 0),
      reward_kind: normKind(r.reward_kind), name: String(r.name || ''),
      completed_at: normStamp(r.completed_at, b.tz),
      sent_at: normStamp(r.sent_at, b.tz),
      approved_at: normStamp(r.approved_at, b.tz)
    });
  });

  var byDate = function (a, z) { return a.date < z.date ? -1 : a.date > z.date ? 1 : 0; };
  entries.sort(byDate);
  play.sort(byDate);
  return { ok: true, from: from, to: today, days: days, entries: entries, play: play, coop: coop };
}

// ── Write ───────────────────────────────────────────────────────────────────

function applyOp(b, op) {
  var t = String((op && op.t) || '');
  if (t === 'log') return opLog(b, op);
  if (t === 'unlog') return opUnlog(b, op);
  if (t === 'coop') return opCoop(b, op);
  if (t === 'play') return opPlay(b, op);
  if (t === 'clearDay') return opClearDay(b, op);
  if (t === 'settings') return opSettings(b, op);
  if (t === 'delChore') return opDelChore(b, op);
  throw new Error('Unknown op: ' + t);
}

function opLog(b, op) {
  var date = reqDate(op.date);
  var choreId = String(op.choreId || '').trim();
  if (!choreId) throw new Error('log op is missing choreId');
  var status = STATUSES.indexOf(op.status) >= 0 ? op.status : 'done';
  var patch = {
    record_type: 'activity_log', id: date + '_' + choreId, date: date,
    chore_id: choreId, minutes: numOr(op.minutes, 0),
    mode: op.mode === 'mastery' ? 'mastery' : 'hour', status: status,
    reward_kind: normKind(op.rewardKind),
    completed_at: String(op.completedAt || ''),
    sent_at: String(op.sentAt || ''),
    approved_at: String(op.approvedAt || '')
  };
  // A kid-added job has no chore row to read its name from, so it carries one.
  // Left out entirely for a normal chore, which keeps the column free.
  if (op.name !== undefined && op.name !== null && String(op.name) !== '') {
    patch.name = String(op.name);
  }
  upsert(b, activityMatch(b, date, choreId), patch);
  return { t: 'log', id: date + '_' + choreId, status: status };
}

function opUnlog(b, op) {
  var date = reqDate(op.date);
  var choreId = String(op.choreId || '').trim();
  if (!choreId) throw new Error('unlog op is missing choreId');
  return { t: 'unlog', removed: deleteWhere(b, activityMatch(b, date, choreId)) };
}

function opClearDay(b, op) {
  var date = reqDate(op.date);
  return {
    t: 'clearDay',
    // The day's clock goes with the day's chores — otherwise a cleared board
    // would still insist the game time had been spent. The coop's night stays:
    // clearing today's chores does not un-lock the coop, and coop_state would
    // go on claiming the night anyway.
    removed: deleteWhere(b, function (r) {
      if (isType(r, 'play_state')) return normDate(r.date, b.tz) === date;
      if (!isType(r, 'activity_log')) return false;
      return normDate(r.date, b.tz) === date &&
        String(r.chore_id || '').trim() !== COOP_CHORE_ID;
    })
  };
}

/** The whole clock in one upsert: a replay after a dropped push is a no-op. */
function opPlay(b, op) {
  var date = reqDate(op.date);
  var early = EARLY_STATES.indexOf(String(op.early || '')) >= 0 ? String(op.early) : '';
  var running = op.running === true || op.running === 'true';
  upsert(b, function (r) {
    return isType(r, 'play_state') && normDate(r.date, b.tz) === date;
  }, {
    record_type: 'play_state', id: 'play_' + date, date: date,
    value: Math.max(0, Math.round(numOr(op.usedSec, 0))),
    mode: running ? 'playing' : 'idle',
    status: early,
    completed_at: running ? String(op.runStartedAt || '') : '',
    sent_at: String(op.requestedAt || ''),
    approved_at: String(op.approvedAt || '')
  });
  return { t: 'play', id: 'play_' + date, running: running, early: early };
}

/**
 * Locking the coop writes two rows, on purpose:
 *   coop_state    the running streak, which is what the board's Tonight card
 *                 reads back
 *   activity_log  the night itself, so a report can answer "which nights was
 *                 it actually locked, and when" instead of only "how many in
 *                 a row right now"
 * readState hides that activity row from the board — the coop is its own card,
 * not a draggable chore — but readHistory returns it like any other job.
 */
function opCoop(b, op) {
  var date = reqDate(op.date);
  var streak = Math.max(0, Math.round(numOr(op.streak, 0)));
  var at = String(op.at || '');
  upsert(b, function (r) { return isType(r, 'coop_state'); },
    { record_type: 'coop_state', id: 'coop', date: date, streak_nights: streak, completed_at: at });
  upsert(b, activityMatch(b, date, COOP_CHORE_ID), {
    record_type: 'activity_log', id: date + '_' + COOP_CHORE_ID, date: date,
    chore_id: COOP_CHORE_ID, minutes: numOr(op.minutes, 0), mode: 'hour',
    // No parent signs off on the coop — locking it is the whole transaction.
    status: 'approved', completed_at: at, sent_at: '', approved_at: at
  });
  return { t: 'coop', date: date, streak_nights: streak };
}

function opSettings(b, op) {
  var cfg = op.config || {};
  var at = String(op.at || '');
  var written = 0;
  CONFIG_KEYS.forEach(function (key) {
    if (!(key in cfg)) return;
    // completed_at doubles as "when the board last wrote this row" on config
    // and chore rows, the same way play_state reuses columns rather than
    // growing the sheet. It is what makes a settings change auditable.
    var row = upsert(b, function (r) {
      return isType(r, 'config') && String(r.id || '').trim() === key;
    }, { record_type: 'config', id: key, value: cfg[key], completed_at: at });
    // A PIN is digits that must stay digits: 0717 as a number becomes 717.
    if (key === 'parent_pin') {
      var cell = b.sh.getRange(row, COLS.indexOf('value') + 1);
      cell.setNumberFormat('@');
      cell.setValue(String(cfg[key]));
    }
    written++;
  });

  var chores = op.chores || [];
  chores.forEach(function (c) {
    var id = String((c && c.id) || '').trim();
    if (!id || id === COOP_CHORE_ID) return;
    upsert(b, function (r) {
      return isType(r, 'chore') && String(r.id || '').trim() === id;
    }, {
      record_type: 'chore', id: id, name: String(c.name || ''),
      detail: String(c.detail || ''), icon: String(c.icon || '') || 'dish',
      minutes: numOr(c.minutes, 0),
      mastery_minutes: c.mastery_minutes === '' || c.mastery_minutes == null ? '' : numOr(c.mastery_minutes, 0),
      sort: numOr(c.sort, 999), completed_at: at,
      reward_kind: normKind(c.reward_kind), color: String(c.color || ''),
      days: normDays(c.days),
      start_date: c.start_date ? reqDate(c.start_date) : '',
      end_date: c.end_date ? reqDate(c.end_date) : ''
    });
  });
  // Chores are upserted, never pruned: a row the board does not know about
  // (the coop, or one a parent added mid-day) is left untouched.
  return { t: 'settings', config: written, chores: chores.length };
}

/**
 * A parent taking a responsibility off the board. Only the definition goes —
 * every activity_log row it ever produced stays, because a report about last
 * month should not change because a chore was retired today.
 */
function opDelChore(b, op) {
  var id = String(op.choreId || '').trim();
  if (!id) throw new Error('delChore op is missing choreId');
  if (id === COOP_CHORE_ID) throw new Error('The coop is its own card, not a chore row');
  return {
    t: 'delChore', id: id,
    removed: deleteWhere(b, function (r) {
      return isType(r, 'chore') && String(r.id || '').trim() === id;
    })
  };
}

function activityMatch(b, date, choreId) {
  return function (r) {
    return isType(r, 'activity_log') &&
      normDate(r.date, b.tz) === date &&
      String(r.chore_id || '').trim() === choreId;
  };
}

// ── Sheet plumbing ──────────────────────────────────────────────────────────

function book() {
  var ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive();
  if (!ss) throw new Error('No spreadsheet — set SHEET_ID at the top of Code.gs');
  var sh = ss.getSheetByName(TAB_NAME);
  if (!sh) throw new Error('No tab named "' + TAB_NAME + '" in ' + ss.getName());
  ensureWidth(sh);
  return { ss: ss, sh: sh, tz: safeTz(ss) };
}

/**
 * Utilities.formatDate throws "Invalid argument: timeZone" the moment the zone
 * is anything but a non-empty string, and every reply formats dates — so a
 * script that could not name its timezone once took the whole API down, reads
 * and writes alike, on every device at once. Fall back to the script's own
 * zone, then to UTC: a date a few hours off beats a board that cannot save.
 */
function safeTz(ss) {
  var tz = '';
  if (ss) { try { tz = ss.getSpreadsheetTimeZone(); } catch (ignored) {} }
  if (typeof tz !== 'string' || !tz) { try { tz = Session.getScriptTimeZone(); } catch (ignored) {} }
  return typeof tz === 'string' && tz ? tz : 'Etc/UTC';
}

/**
 * Grow a sheet written by an older version to the current column set, and name
 * any header cell that is still blank. Columns are append-only, so this only
 * ever adds on the right and never touches a cell that already says something —
 * a tab a parent has been typing in keeps everything it had.
 */
function ensureWidth(sh) {
  var need = COLS.length;
  var have = sh.getMaxColumns();
  if (have < need) sh.insertColumnsAfter(have, need - have);
  var head = sh.getRange(1, 1, 1, need).getValues()[0];
  var dirty = false;
  for (var i = 0; i < need; i++) {
    if (String(head[i] === undefined || head[i] === null ? '' : head[i]).trim() !== '') continue;
    head[i] = COLS[i];
    dirty = true;
  }
  if (dirty) sh.getRange(1, 1, 1, need).setValues([head]).setFontWeight('bold');
}

function readRows(sh) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  var values = sh.getRange(2, 1, last - 1, COLS.length).getValues();
  return values.map(function (v, i) {
    var o = { _row: i + 2 };
    for (var c = 0; c < COLS.length; c++) o[COLS[c]] = v[c];
    return o;
  });
}

/** Update the first matching row, or append one. Returns the row number. */
function upsert(b, match, patch) {
  var rows = readRows(b.sh);
  for (var i = 0; i < rows.length; i++) {
    if (!match(rows[i])) continue;
    // Merge rather than replace so the notes column and anything a parent
    // typed into an unrelated cell survives the write.
    var merged = COLS.map(function (c) {
      return patch[c] === undefined ? rows[i][c] : patch[c];
    });
    b.sh.getRange(rows[i]._row, 1, 1, COLS.length).setValues([merged]);
    return rows[i]._row;
  }
  b.sh.appendRow(COLS.map(function (c) {
    return patch[c] === undefined ? '' : patch[c];
  }));
  return b.sh.getLastRow();
}

function deleteWhere(b, match) {
  var hits = readRows(b.sh).filter(match);
  for (var i = hits.length - 1; i >= 0; i--) b.sh.deleteRow(hits[i]._row);
  return hits.length;
}

function isType(row, type) {
  return String(row.record_type || '').trim() === type;
}

// ── Coercion ────────────────────────────────────────────────────────────────
// Sheets turns "2026-07-28" into a Date and "16:00" into a time value the
// moment either is typed, so every read normalises back to plain strings.

function isDate(v) {
  return Object.prototype.toString.call(v) === '[object Date]';
}

function pad2(n) {
  return (n < 10 ? '0' : '') + n;
}

function normKind(v) {
  var s = String(v === null || v === undefined ? '' : v).trim().toLowerCase();
  return REWARD_KINDS.indexOf(s) >= 0 ? s : 'minutes';
}

/**
 * Weekdays as "0,1,2" with 0 = Sunday; empty means every day. Stored with the
 * separators on purpose — Sheets would read a bare "0123456" as the number
 * 123456 and quietly lose Sunday.
 */
function normDays(v) {
  var raw = String(v === null || v === undefined ? '' : v);
  var seen = {}, out = [];
  for (var i = 0; i < raw.length; i++) {
    var d = raw.charAt(i);
    if (d < '0' || d > '6' || seen[d]) continue;
    seen[d] = true;
    out.push(d);
  }
  out.sort();
  return out.length === 7 ? '' : out.join(',');
}

function numOr(v, dflt) {
  if (v === '' || v === null || v === undefined) return dflt;
  if (typeof v === 'number') return v;
  var n = parseFloat(String(v).replace(/[^0-9.\-]/g, ''));
  return isNaN(n) ? dflt : n;
}

function scalar(v, tz) {
  if (isDate(v)) return Utilities.formatDate(v, tz, "yyyy-MM-dd'T'HH:mm");
  return v;
}

function normDate(v, tz) {
  if (v === '' || v === null || v === undefined) return '';
  if (isDate(v)) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  var s = String(v).trim();
  var iso = /^(\d{4})-(\d{2})-(\d{2})/.exec(s);
  if (iso) return iso[0];
  var us = /^(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(s);
  if (us) return us[3] + '-' + pad2(+us[1]) + '-' + pad2(+us[2]);
  return s;
}

/**
 * Sheets turns a written timestamp into a real datetime cell, and formatting it
 * back at minute resolution threw away the seconds a running game-time session
 * is measured in — a pause picked up on the other phone would drift by up to a
 * minute each time. Keep the seconds; anything reading these parses them.
 */
function normStamp(v, tz) {
  if (v === '' || v === null || v === undefined) return '';
  if (isDate(v)) return Utilities.formatDate(v, tz, "yyyy-MM-dd'T'HH:mm:ss");
  return String(v).trim();
}

function normTime(v, tz) {
  if (v === '' || v === null || v === undefined) return '';
  if (isDate(v)) return Utilities.formatDate(v, tz, 'HH:mm');
  if (typeof v === 'number') {
    // A time-formatted cell reads back as a fraction of a day.
    var mins = v > 0 && v < 1 ? Math.round(v * 1440) : Math.round(v);
    return pad2(Math.floor(mins / 60) % 24) + ':' + pad2(mins % 60);
  }
  var m = /^(\d{1,2}):(\d{2})/.exec(String(v).trim());
  return m ? pad2(+m[1]) + ':' + m[2] : String(v).trim();
}

function reqDate(v) {
  var s = normDate(v, safeTz(null));
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) throw new Error('Bad date: ' + v);
  return s;
}

// ── Helpers ─────────────────────────────────────────────────────────────────

function parseBody(e) {
  var raw = (e && e.postData && e.postData.contents) ||
    (e && e.parameter && e.parameter.payload) || '';
  if (!raw) throw new Error('Empty request body');
  return JSON.parse(raw);
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function msg(err) {
  return String((err && err.message) || err);
}

// ── Run these from the editor ───────────────────────────────────────────────

/** Sanity check: logs what the board would load right now. */
function testReadState() {
  Logger.log(JSON.stringify(readState(''), null, 2));
}

/** Writes the header row if the tab is empty. Safe to re-run. */
function setupHeaders() {
  var b = book();
  if (b.sh.getLastRow() > 0) {
    Logger.log('Tab already has data — nothing to do.');
    return;
  }
  b.sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
  b.sh.setFrozenRows(1);
  Logger.log('Header row written.');
}
