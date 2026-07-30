/**
 * End-to-end test for the Google Sheet write-back.
 *
 *   node tools/test-sync.js
 *
 * Runs the real apps-script/Code.gs against a fake spreadsheet and the real
 * board logic (the <script type="text/x-dc"> block of src/page.html) against
 * that, wired together by a fetch() stub that speaks the same protocol the
 * browser uses. No network, no browser, no deployment needed.
 *
 * The fake sheet copies the coercions that bite in practice: a "2026-07-28"
 * string becomes a Date the moment it is written, "16:00" becomes a time
 * value, and "20" becomes a number — the same normalisation potholes Code.gs
 * has to smooth over on the way back out.
 */

const fs = require('fs');
const path = require('path');
const vm = require('vm');

const ROOT = path.join(__dirname, '..');
const TZ = 'America/Chicago';
const COLS = ['record_type', 'id', 'value', 'name', 'detail', 'icon', 'minutes',
  'mastery_minutes', 'sort', 'date', 'chore_id', 'mode', 'status',
  'completed_at', 'sent_at', 'approved_at', 'streak_nights', 'notes',
  'reward_kind', 'color', 'days', 'start_date', 'end_date'];
// What a sheet written before the reward/schedule columns existed looks like,
// so the migration is exercised rather than assumed.
const OLD_COLS = COLS.slice(0, 18);

let failures = 0;
function check(label, ok, detail) {
  if (!ok) failures++;
  console.log((ok ? '  ok   ' : '  FAIL ') + label + (ok || detail === undefined ? '' : '\n         ' + detail));
}
function eq(label, actual, expected) {
  const a = JSON.stringify(actual), b = JSON.stringify(expected);
  check(label, a === b, 'expected ' + b + '\n         actual   ' + a);
}

// ── Fake spreadsheet ────────────────────────────────────────────────────────

const EPOCH = Date.UTC(1899, 11, 30);

function coerce(v, format) {
  if (format === '@' || typeof v !== 'string') return v;
  const s = v.trim();
  if (s === '') return '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
    const p = s.split('-').map(Number);
    return new Date(p[0], p[1] - 1, p[2]);
  }
  if (/^\d{1,2}:\d{2}$/.test(s)) {
    const p = s.split(':').map(Number);
    return new Date(EPOCH + (p[0] * 60 + p[1]) * 60000);
  }
  if (/^-?\d+(\.\d+)?$/.test(s)) return Number(s);
  return s;
}

function makeSheet(name, rows, maxCols) {
  const grid = rows.map(r => r.slice());
  // A real grid is 26 columns wide whatever the header row says; a tab someone
  // has trimmed is narrower, and that is the case ensureWidth has to grow.
  let cols = maxCols === undefined ? 26 : maxCols;
  const fmt = {};                       // "row,col" -> number format
  const key = (r, c) => r + ',' + c;
  const cell = (r, c) => {
    while (grid.length < r) grid.push(COLS.map(() => ''));
    const row = grid[r - 1];
    while (row.length < c) row.push('');
    return row;
  };
  return {
    getName: () => name,
    getMaxColumns: () => cols,
    insertColumnsAfter: (after, howMany) => { cols = Math.max(cols, after + howMany); },
    getLastRow: () => {
      for (let r = grid.length; r >= 1; r--) {
        if (grid[r - 1].some(v => v !== '' && v !== null && v !== undefined)) return r;
      }
      return 0;
    },
    getRange(r, c, nr, nc) {
      nr = nr === undefined ? 1 : nr;
      nc = nc === undefined ? 1 : nc;
      return {
        getValues: () => {
          const out = [];
          for (let i = 0; i < nr; i++) {
            const row = cell(r + i, c + nc - 1);
            out.push(row.slice(c - 1, c - 1 + nc).map(v => (v === undefined ? '' : v)));
          }
          return out;
        },
        setValues(vals) {
          vals.forEach((line, i) => {
            const row = cell(r + i, c + nc - 1);
            line.forEach((v, j) => { row[c - 1 + j] = coerce(v, fmt[key(r + i, c + j)]); });
          });
          return this;
        },
        setValue(v) { return this.setValues([[v]]); },
        setNumberFormat(f) { fmt[key(r, c)] = f; return this; },
        setFontWeight() { return this; },
      };
    },
    appendRow(vals) {
      const r = this.getLastRow() + 1;
      this.getRange(r, 1, 1, vals.length).setValues([vals]);
    },
    deleteRow(r) { grid.splice(r - 1, 1); },
    setFrozenRows() {},
    dump: () => grid.map(r => r.slice()),
  };
}

function makeBook(sheet) {
  return {
    getName: () => 'Rewards and Responsibilities',
    getSpreadsheetTimeZone: () => TZ,
    getSheetByName: n => (n === sheet.getName() ? sheet : null),
  };
}

// ── Apps Script globals ─────────────────────────────────────────────────────

function pad(n) { return (n < 10 ? '0' : '') + n; }

function loadBackend(sheet) {
  const sandbox = {
    console,
    SpreadsheetApp: {
      openById: () => makeBook(sheet),
      getActive: () => makeBook(sheet),
      flush() {},
    },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    Session: { getScriptTimeZone: () => TZ },
    Logger: { log: () => {} },
    ContentService: {
      MimeType: { JSON: 'application/json' },
      createTextOutput: t => ({ setMimeType: () => ({ getContent: () => t }) }),
    },
    Utilities: {
      // Only the patterns Code.gs actually asks for. Dates are already local
      // in this harness, so no zone shifting is needed — but the zone argument
      // is checked the way the real Utilities.formatDate checks it, because a
      // deployment whose spreadsheet could not name its timezone once took the
      // whole API down and a laxer fake would have let that slip through here.
      formatDate(d, tz, f) {
        if (typeof tz !== 'string' || tz === '') throw new Error('Invalid argument: timeZone. Should be of type: String');
        const out = pad(d.getMonth() + 1) + '/' + pad(d.getDate());
        if (f === 'yyyy-MM-dd') return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
        if (f === 'HH:mm') return pad(d.getHours()) + ':' + pad(d.getMinutes());
        if (f === "yyyy-MM-dd'T'HH:mm") {
          return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()) +
            'T' + pad(d.getHours()) + ':' + pad(d.getMinutes());
        }
        throw new Error('unhandled format ' + f + ' (' + out + ')');
      },
    },
  };
  vm.createContext(sandbox);
  vm.runInContext(fs.readFileSync(path.join(ROOT, 'apps-script', 'Code.gs'), 'utf8'), sandbox);
  return sandbox;
}

// ── Browser globals ─────────────────────────────────────────────────────────

function loadBoard(backend, log) {
  const page = fs.readFileSync(path.join(ROOT, 'src', 'page.html'), 'utf8');
  const open = /<script type="text\/x-dc"[^>]*>\n/.exec(page);
  const logic = page.slice(open.index + open[0].length, page.indexOf('\n</script>', open.index));

  const store = {};
  const sandbox = {
    console, setTimeout, clearTimeout, setInterval, clearInterval, Date, Math, JSON,
    localStorage: {
      getItem: k => (k in store ? store[k] : null),
      setItem: (k, v) => { store[k] = String(v); },
      removeItem: k => { delete store[k]; },
    },
    document: { hidden: false, addEventListener() {}, removeEventListener() {} },
    encodeURIComponent,
    fetch(url, opts) {
      log.push((opts && opts.method) || 'GET');
      const q = {};
      const qs = url.indexOf('?');
      if (qs >= 0) {
        url.slice(qs + 1).split('&').forEach(kv => {
          const i = kv.indexOf('=');
          q[kv.slice(0, i)] = decodeURIComponent(kv.slice(i + 1));
        });
      }
      const out = opts && opts.method === 'POST'
        ? backend.doPost({ postData: { contents: opts.body } })
        : backend.doGet({ parameter: q });
      return Promise.resolve({ text: () => Promise.resolve(out.getContent()) });
    },
  };
  sandbox.window = { addEventListener() {}, removeEventListener() {} };
  sandbox.globalThis = sandbox;
  // Minimal stand-in for the design-system base class.
  sandbox.DCLogic = class {
    constructor(props) { this.props = props || {}; }
    setState(up, cb) {
      const patch = typeof up === 'function' ? up(this.state) : up;
      this.state = Object.assign({}, this.state, patch);
      if (cb) cb();
    }
  };
  vm.createContext(sandbox);
  vm.runInContext(logic + '\n;globalThis.__Component = Component;', sandbox);
  return sandbox.__Component;
}

// ── Fixture ─────────────────────────────────────────────────────────────────

const today = (() => {
  const d = new Date();
  return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
})();

function row(o) { return COLS.map(c => (o[c] === undefined ? '' : o[c])); }

function fixture() {
  return makeSheet('Chore Board Database', [
    COLS.slice(),
    row({ record_type: 'config', id: 'kid_name', value: 'Sawyer', notes: 'keep me' }),
    row({ record_type: 'config', id: 'parent_pin', value: '1717' }),
    row({ record_type: 'config', id: 'base_minutes', value: 120 }),
    row({ record_type: 'config', id: 'start_time', value: coerce('16:00') }),
    row({ record_type: 'config', id: 'cap_minutes', value: 240 }),
    row({ record_type: 'config', id: 'coop_bonus_minutes', value: 0 }),
    row({ record_type: 'chore', id: 'dishes', name: 'Dishes', detail: 'Load, run, put away', icon: 'dish', minutes: 20, sort: 1 }),
    row({ record_type: 'chore', id: 'math', name: 'Math facts', detail: '1 hour', icon: 'calc', minutes: 20, mastery_minutes: 30, sort: 6, notes: 'mastery pays extra' }),
    row({ record_type: 'chore', id: COOP_ID, name: 'Lock up the chicken coop', detail: 'Every night', icon: 'moon', minutes: 0, sort: 8 }),
    row({ record_type: 'coop_state', id: 'coop', streak_nights: 0 }),
  ]);
}
const COOP_ID = 'chicken-coop';

function tap(id) { return { currentTarget: { dataset: { id } } }; }
const settle = () => new Promise(r => setTimeout(r, 1400));
const wait = ms => new Promise(r => setTimeout(r, ms));

/** N days before today, the way the board writes a date. */
function dayAgo(n) {
  const d = new Date();
  d.setHours(12, 0, 0, 0);
  return new Date(d.getTime() - n * 86400000).toLocaleDateString('en-CA');
}

/**
 * A pointer event with only the parts the card handlers read. `grip` makes
 * target.closest('[data-grip]') answer, which is how the dots skip the hold.
 */
function ptr(id, x, y, grip) {
  return {
    pointerType: 'touch', pointerId: 1, clientX: x, clientY: y, button: 0, cancelable: true,
    currentTarget: { dataset: { id }, setPointerCapture() {} },
    target: { closest: sel => (grip && sel === '[data-grip]' ? {} : null) },
    preventDefault() {},
  };
}

// ── Tests ───────────────────────────────────────────────────────────────────

async function main() {
  console.log('\nbackend: reading state');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const s = JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    check('ok', s.ok === true, s.error);
    eq('start_time survives Sheets time coercion', s.config.start_time, '16:00');
    eq('base_minutes', s.config.base_minutes, 120);
    eq('chores exclude the coop', s.chores.map(c => c.id), ['dishes', 'math']);
    eq('mastery minutes', s.chores[1].mastery_minutes, 30);
    eq('no activity yet', s.activity.length, 0);
    check('ping', JSON.parse(be.doGet({ parameter: { action: 'ping' } }).getContent()).pong === true);
    const bad = JSON.parse(be.doGet({ parameter: { action: 'nope' } }).getContent());
    check('unknown action is reported, not thrown', bad.ok === false && /Unknown action/.test(bad.error), bad.error);
  }

  console.log('\nbackend: a spreadsheet that cannot name its timezone still answers');
  {
    // The production failure this guards: every read and write died with
    // "Invalid argument: timeZone. Should be of type: String" before touching
    // the sheet, on every device at once.
    const sheet = fixture();
    const be = loadBackend(sheet);
    const noTz = Object.assign(makeBook(sheet), { getSpreadsheetTimeZone: () => undefined });
    be.SpreadsheetApp.openById = () => noTz;
    be.SpreadsheetApp.getActive = () => noTz;
    be.Session.getScriptTimeZone = () => undefined;
    const s = JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    check('state still answers', s.ok === true, s.error);
    eq('fell back to UTC', s.timezone, 'Etc/UTC');
    eq('rows still read', s.chores.map(c => c.id), ['dishes', 'math']);
    const r = JSON.parse(be.doPost({ postData: { contents: JSON.stringify({ ops: [{ t: 'log', date: today, choreId: 'dishes', mode: 'hour', minutes: 20, status: 'done', completedAt: today + 'T16:45' }] }) } }).getContent());
    check('writes still land', r.ok === true, r.error);
    const h = JSON.parse(be.doGet({ parameter: { action: 'history', days: 7 } }).getContent());
    check('history still answers', h.ok === true, h.error);
    eq('the write is in it', h.entries.map(e => e.chore_id), ['dishes']);
  }

  console.log('\nbackend: ops are upserts');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const post = ops => JSON.parse(be.doPost({ postData: { contents: JSON.stringify({ ops }) } }).getContent());

    const r1 = post([{ t: 'log', date: today, choreId: 'dishes', mode: 'hour', minutes: 20, status: 'done', completedAt: today + 'T16:45' }]);
    check('log accepted', r1.ok === true, r1.error);
    post([{ t: 'log', date: today, choreId: 'dishes', mode: 'hour', minutes: 20, status: 'sent', completedAt: today + 'T16:45', sentAt: today + 'T16:46' }]);
    post([{ t: 'log', date: today, choreId: 'dishes', mode: 'hour', minutes: 20, status: 'approved', completedAt: today + 'T16:45', sentAt: today + 'T16:46', approvedAt: today + 'T17:02' }]);
    let s = JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    eq('three writes, one row', s.activity.length, 1);
    eq('final status', s.activity[0].status, 'approved');
    eq('date normalised back from a Date cell', s.activity[0].date, today);
    eq('completed_at round-trips', s.activity[0].completed_at, today + 'T16:45');

    post([{ t: 'log', date: today, choreId: 'math', mode: 'mastery', minutes: 30, status: 'done', completedAt: today + 'T18:00' }]);
    post([{ t: 'coop', date: today, streak: 3 }]);
    s = JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    eq('two chores logged', s.activity.length, 2);
    eq('coop date', s.coop.date, today);
    eq('coop streak', s.coop.streak_nights, 3);

    post([{ t: 'unlog', date: today, choreId: 'math' }]);
    s = JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    eq('unlog removes one row', s.activity.map(a => a.chore_id), ['dishes']);

    post([{ t: 'clearDay', date: today }]);
    s = JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    eq('clearDay empties the day', s.activity.length, 0);

    const other = '2026-01-02';
    post([{ t: 'log', date: other, choreId: 'dishes', mode: 'hour', minutes: 20, status: 'done', completedAt: other + 'T09:00' }]);
    s = JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    eq('another day is not in today', s.activity.length, 0);
    s = JSON.parse(be.doGet({ parameter: { action: 'state', date: other } }).getContent());
    eq('...but is readable by date', s.activity.length, 1);

    const bad = post([{ t: 'log', date: 'nonsense', choreId: 'dishes' }]);
    check('a bad date is rejected', bad.ok === false && /Bad date/.test(bad.error), bad.error);
    const unknown = post([{ t: 'wat' }]);
    check('an unknown op is rejected', unknown.ok === false && /Unknown op/.test(unknown.error), unknown.error);
  }

  console.log('\nbackend: settings preserve the rest of the row');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const post = ops => JSON.parse(be.doPost({ postData: { contents: JSON.stringify({ ops }) } }).getContent());
    post([{
      t: 'settings',
      config: { kid_name: 'Sawyer', parent_pin: '0717', base_minutes: 150, start_time: '15:30', cap_minutes: 300, coop_bonus_minutes: 10, schema_version: 'hax' },
      chores: [
        { id: 'dishes', name: 'Dishes', detail: 'Load, run, put away', icon: 'dish', minutes: 25, mastery_minutes: '', sort: 1 },
        { id: COOP_ID, name: 'hijacked', detail: '', icon: 'x', minutes: 999, mastery_minutes: '', sort: 1 },
      ],
    }]);
    const s = JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    eq('pin keeps its leading zero', s.config.parent_pin, '0717');
    eq('base minutes updated', s.config.base_minutes, 150);
    eq('start time updated', s.config.start_time, '15:30');
    eq('coop bonus updated', s.config.coop_bonus_minutes, 10);
    check('unknown config keys ignored', s.config.schema_version === undefined, JSON.stringify(s.config));
    eq('chore minutes updated', s.chores[0].minutes, 25);
    const notes = sheet.dump().filter(r => r[0] === 'chore' && r[1] === 'math')[0][COLS.indexOf('notes')];
    eq('notes column untouched', notes, 'mastery pays extra');
    const kidNotes = sheet.dump().filter(r => r[0] === 'config' && r[1] === 'kid_name')[0][COLS.indexOf('notes')];
    eq('config notes untouched', kidNotes, 'keep me');
    const coopRow = sheet.dump().filter(r => r[0] === 'chore' && r[1] === COOP_ID)[0];
    eq('coop chore is never overwritten by the board', coopRow[COLS.indexOf('name')], 'Lock up the chicken coop');
  }

  console.log('\nbackend: the game-time clock round-trips');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const post = ops => JSON.parse(be.doPost({ postData: { contents: JSON.stringify({ ops }) } }).getContent());
    const state = d => JSON.parse(be.doGet({ parameter: d ? { action: 'state', date: d } : { action: 'state' } }).getContent());

    eq('a fresh day has a blank clock', [state().play.used_seconds, state().play.running], [0, false]);

    post([{ t: 'play', date: today, usedSec: 0, running: true, runStartedAt: today + 'T16:03:07' }]);
    let p = state().play;
    eq('a running session is stored', p.running, true);
    eq('...to the second', p.run_started_at, today + 'T16:03:07');

    post([{ t: 'play', date: today, usedSec: 754, running: false, early: 'approved', requestedAt: today + 'T15:10:00', approvedAt: today + 'T15:11:30' }]);
    p = state().play;
    eq('pausing banks the seconds', p.used_seconds, 754);
    eq('...and clears the run', [p.running, p.run_started_at], [false, '']);
    eq('the early start is recorded', p.early, 'approved');
    eq('...with when it was asked', p.requested_at, today + 'T15:10:00');
    eq('two writes, one row', sheet.dump().filter(r => r[0] === 'play_state').length, 1);

    post([{ t: 'play', date: today, usedSec: 900, running: false, early: 'nonsense' }]);
    eq('a junk early state is dropped', state().play.early, '');

    const other = '2026-01-02';
    post([{ t: 'play', date: other, usedSec: 60, running: false }]);
    eq('another day keeps its own clock', state().play.used_seconds, 900);
    eq('...readable by date', state(other).play.used_seconds, 60);

    post([{ t: 'clearDay', date: today }]);
    eq('clearDay wipes the clock too', [state().play.used_seconds, state().play.early], [0, '']);
    eq('...only for that day', state(other).play.used_seconds, 60);
  }

  console.log('\nboard: a drop asks a parent in one motion');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const calls = [];
    const Component = loadBoard(be, calls);
    const c = new Component({ kidName: 'Sawyer' });
    c.componentDidMount();
    await settle();

    eq('settings pulled from the sheet', c.state.settings.baseMin, 120);
    eq('start time pulled as minutes', c.state.settings.startMin, 960);
    eq('chores pulled from the sheet', c.state.settings.chores.map(x => x.uid), ['dishes', 'math']);
    eq('mastery mapped', c.state.settings.chores[1].masteryPts, 30);
    eq('sync connected', c.state.sync.status, 'ok');

    c.finishChore('dishes', 'hour');
    await settle();
    let s = JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    eq('the drop alone reaches the sheet as a request', s.activity.map(a => [a.chore_id, a.status]), [['dishes', 'sent']]);
    eq('...with no second tap needed', c.renderVals().pendingRows.map(r => r.uid), ['dishes']);
    eq('...so Done today shows it waiting', c.renderVals().doneRows.map(r => [r.sendOn, r.waitOn]), [[false, true]]);

    // A row a parent typed straight into the sheet as 'done' still has Send.
    c.state.doneMeta = { dishes: { ...c.state.doneMeta.dishes, status: 'done' } };
    eq('a row that arrives half-finished still offers Send', c.renderVals().doneRows[0].sendOn, true);
    c.sendReq(tap('dishes'));
    await settle();
    s = JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    eq('send updated the row', s.activity[0].status, 'sent');

    c.askApprove(tap('dishes'));
    eq('approve asks for the password first', c.state.pinAsk, 'dishes');
    c.pinChange({ target: { value: '1717' } });
    c.confirmPinAsk();
    await settle();
    s = JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    eq('approve updated the row', s.activity[0].status, 'approved');
    eq('still one row', s.activity.length, 1);
    eq('approved minutes count', c.approvedMin(), 20);
    eq('outbox drained', c.state.queued, 0);

    c.lockCoop();
    await settle();
    s = JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    eq('coop locked in the sheet', [s.coop.date, s.coop.streak_nights], [today, 1]);

    c.undoDone(tap('dishes'));
    await settle();
    s = JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    eq('undo removed the row', s.activity.length, 0);
    c.componentWillUnmount();
  }

  console.log('\nboard: settings changes reach the sheet');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const Component = loadBoard(be, []);
    const c = new Component({});
    c.componentDidMount();
    await settle();

    c.bumpRate({ currentTarget: { dataset: { k: 'base', d: '1' } } });
    c.bumpRate({ currentTarget: { dataset: { k: 'coop', d: '1' } } });
    c.bumpChore({ currentTarget: { dataset: { id: 'dishes', field: 'pts', d: '1' } } });
    c.nameChange({ target: { value: 'Sawyer' } });
    await settle();

    const s = JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    eq('base minutes bumped', s.config.base_minutes, 150);
    eq('coop bonus bumped', s.config.coop_bonus_minutes, 5);
    eq('chore value bumped', s.chores[0].minutes, 25);
    eq('kid name saved', s.config.kid_name, 'Sawyer');
    c.componentWillUnmount();
  }

  console.log('\nboard: defaults never overwrite the sheet before a read lands');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const Component = loadBoard(be, []);
    const c = new Component({});
    c.pull = () => Promise.reject(new TypeError('Failed to fetch'));
    c.componentDidMount();
    await settle();
    eq('read failed', c.state.sync.status, 'error');
    c.bumpRate({ currentTarget: { dataset: { k: 'base', d: '1' } } });
    await settle();
    const s = JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    eq('sheet keeps the parent-entered value', s.config.base_minutes, 120);
    eq('sheet keeps its chore names', s.chores.map(x => x.id), ['dishes', 'math']);
    eq('the change is still live locally', c.state.settings.baseMin, 150);
    c.componentWillUnmount();
  }

  console.log('\nboard: a second device sees the first one\'s work');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const Component = loadBoard(be, []);
    const kid = new Component({});
    kid.componentDidMount();
    await settle();
    kid.finishChore('math', 'mastery');
    kid.sendReq(tap('math'));
    await settle();

    const parent = new (loadBoard(be, []))({});   // separate localStorage
    parent.componentDidMount();
    await settle();
    eq('parent sees the pending request', parent.state.doneToday, ['math']);
    eq('...with mastery minutes', parent.state.doneMeta.math.pts, 30);
    eq('...as sent', parent.state.doneMeta.math.status, 'sent');

    parent.askApprove(tap('math'));
    parent.pinChange({ target: { value: '1717' } });
    parent.confirmPinAsk();
    await settle();
    await kid.doSync(true);
    eq('kid picks the approval back up', kid.state.doneMeta.math.status, 'approved');
    eq('kid credits the minutes', kid.approvedMin(), 30);
    kid.componentWillUnmount();
    parent.componentWillUnmount();
  }

  console.log('\nboard: the password guards approving, not reading');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const Component = loadBoard(be, []);
    const c = new Component({});
    c.componentDidMount();
    await settle();
    c.finishChore('dishes', 'hour');
    c.sendReq(tap('dishes'));
    await settle();

    // The request is readable with no password at all.
    const v = c.renderVals();
    eq('the request is listed', v.pendingRows.map(r => r.uid), ['dishes']);
    check('...and reads as awaiting approval', /^Awaiting approval/.test(v.pendingRows[0].meta), v.pendingRows[0].meta);
    eq('nothing is unlocked', c.state.unlocked.approvals, false);

    c.askApprove(tap('dishes'));
    eq('approve opens the password prompt', c.state.pinAsk, 'dishes');
    eq('still waiting', c.state.doneMeta.dishes.status, 'sent');
    eq('the prompt names the chore', c.renderVals().pinAskTitle, 'Approve Dishes?');

    c.pinChange({ target: { value: '9999' } });
    c.confirmPinAsk();
    eq('a wrong password is refused', c.state.doneMeta.dishes.status, 'sent');
    eq('...and says so', c.state.pinErr, true);
    eq('...leaving the prompt open', c.state.pinAsk, 'dishes');

    c.closePinAsk();
    eq('backing out approves nothing', c.state.doneMeta.dishes.status, 'sent');
    eq('prompt closed', c.state.pinAsk, null);

    c.askApprove(tap('dishes'));
    c.pinChange({ target: { value: '1717' } });
    c.confirmPinAsk();
    eq('the right password approves', c.state.doneMeta.dishes.status, 'approved');
    eq('minutes credited', c.approvedMin(), 20);
    await settle();
    eq('and it reached the sheet', JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent()).activity[0].status, 'approved');

    // A second approval in the same visit does not re-ask...
    c.finishChore('math', 'hour');
    c.sendReq(tap('math'));
    c.askApprove(tap('math'));
    eq('no second prompt in the same visit', c.state.pinAsk, null);
    eq('approved straight away', c.state.doneMeta.math.status, 'approved');

    // ...but leaving the tab re-locks it.
    c.tabTap({ currentTarget: { dataset: { tab: 'today' } } });
    c.tabTap({ currentTarget: { dataset: { tab: 'approvals' } } });
    eq('re-locked on re-entry', c.state.unlocked.approvals, false);
    c.componentWillUnmount();
  }

  console.log('\nboard: offline taps are queued and replayed');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const calls = [];
    const Component = loadBoard(be, calls);
    const c = new Component({});
    c.componentDidMount();
    await settle();

    const live = c.post.bind(c);
    c.post = () => Promise.reject(new TypeError('Failed to fetch'));
    c.finishChore('dishes', 'hour');
    c.finishChore('math', 'hour');
    await settle();
    eq('nothing reached the sheet', JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent()).activity.length, 0);
    eq('two changes waiting', c.state.queued, 2);
    eq('status shows the problem', c.state.sync.status, 'error');
    check('error names the likely cause', /Cannot reach the web app/.test(c.state.sync.msg), c.state.sync.msg);
    eq('a dead network reads as a network problem', c.state.sync.kind, 'net');
    check('the banner says cannot reach', /Cannot reach the Google Sheet/.test(c.renderVals().saveWarnText), c.renderVals().saveWarnText);

    // A pull while writes are pending must not roll the board back.
    await c.doSync(true);
    eq('local work survives a pull', c.state.doneToday.slice().sort(), ['dishes', 'math']);

    c.post = live;
    await c.doSync(true);
    const s = JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    eq('both taps replayed', s.activity.map(a => a.chore_id).sort(), ['dishes', 'math']);
    eq('queue drained', c.state.queued, 0);
    eq('back to connected', c.state.sync.status, 'ok');
    c.componentWillUnmount();
  }

  console.log('\nboard: a superseded op is not lost mid-flight');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const Component = loadBoard(be, []);
    const c = new Component({});
    c.componentDidMount();
    await settle();

    // Hold the request open, tap again while it is in flight.
    let release;
    const live = c.post.bind(c);
    c.post = payload => new Promise(res => { release = () => res(live(payload)); });
    c.finishChore('dishes', 'hour');
    await new Promise(r => setTimeout(r, 500));
    c.sendReq(tap('dishes'));            // supersedes the queued log op
    c.post = live;
    release();
    await settle();
    await c.doSync(true);

    const s = JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    eq('the newer status won', s.activity.map(a => [a.chore_id, a.status]), [['dishes', 'sent']]);
    eq('queue drained', c.state.queued, 0);
    c.componentWillUnmount();
  }

  console.log('\nboard: a broken URL degrades instead of breaking');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const Component = loadBoard(be, []);
    const c = new Component({});
    c.componentDidMount();
    await settle();
    c.post = () => Promise.resolve({ text: () => Promise.resolve('<!DOCTYPE html><title>Error</title>') });
    c.pull = () => Promise.resolve('x').then(() => c.parse('<!DOCTYPE html><title>Error</title>'));
    await c.doSync(true);
    eq('status is error', c.state.sync.status, 'error');
    check('message points at the deployment', /did not return JSON/.test(c.state.sync.msg), c.state.sync.msg);
    c.finishChore('dishes', 'hour');
    eq('the board still works offline', c.state.doneToday, ['dishes']);
    c.componentWillUnmount();
  }

  console.log('\nboard: a web app running old code is named, not called unreachable');
  {
    // What the phones actually showed for a day: the deployment was reachable
    // and answering — with the old code's timezone error — while the banner
    // blamed the connection. The server's word has to reach the person, along
    // with the one action that fixes it.
    const sheet = fixture();
    const be = loadBackend(sheet);
    const Component = loadBoard(be, []);
    const c = new Component({});
    c.componentDidMount();
    await settle();
    const stale = '{"ok":false,"error":"Invalid argument: timeZone. Should be of type: String"}';
    c.post = () => Promise.resolve(stale).then(t => c.parse(t));
    c.pull = () => Promise.resolve(stale).then(t => c.parse(t));
    c.finishChore('dishes', 'hour');
    await settle();
    eq('status is error', c.state.sync.status, 'error');
    eq('a server that answered is not a network problem', c.state.sync.kind, 'server');
    check('message names the cure', /old code|deploy/i.test(c.state.sync.msg), c.state.sync.msg);
    check('…and keeps the server\'s own words', /timeZone/.test(c.state.sync.msg), c.state.sync.msg);
    const banner = c.renderVals().saveWarnText;
    check('the banner blames the web app, not the connection', /hit an error/.test(banner) && !/Cannot reach/.test(banner), banner);
    check('the tap still retries', /Tap to try again/.test(banner), banner);
    check('the change is still queued for after the re-deploy', c.state.queued === 1, String(c.state.queued));
    c.componentWillUnmount();
  }

  // The clock reads the wall clock through nowSec(), so the tests move the
  // time of day by overriding it instead of by waiting for four o'clock.
  console.log('\nboard: the clock burns time only while it runs');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const Component = loadBoard(be, []);
    const c = new Component({});
    c.componentDidMount();
    await settle();

    c.nowSec = () => 8 * 3600;                    // 8am, game time opens at 4pm
    eq('play is locked', c.playOpen(), false);
    eq('the wait is eight hours', c.untilSec(), 8 * 3600);
    eq('nothing spent', c.spentSec(), 0);
    eq('the whole allowance is left', c.leftSec() / 60, 120);
    let v = c.renderVals();
    eq('the hero counts down to the start', v.clkBig, '8:00:00');
    eq('...and the header pill agrees', v.clockChip, 'in 8h');
    check('the eyebrow names the time', /UNLOCKS AT 4:00 PM/.test(v.clkEyebrow), v.clkEyebrow);
    eq('there is nothing to start yet', v.clkCanToggle, false);
    c.startPlay();
    eq('starting before the start time is refused', c.state.play.runStart, 0);

    c.nowSec = () => 17 * 3600;                   // 5pm
    eq('play is open', c.playOpen(), true);
    v = c.renderVals();
    eq('the hero flips to time left', v.clkBig, '2:00:00');
    eq('...and offers a start', [v.clkCanToggle, v.playBtnLabel], [true, 'Start playing']);

    c.startPlay();
    check('the timer is running', c.state.play.runStart > 0);
    eq('the button turns into a pause', c.renderVals().playBtnLabel, 'Pause the timer');
    eq('the tab shows it is live', c.renderVals().clockDot, true);

    // Rewind the session's start rather than sitting here for 20 minutes.
    c.state.play = { ...c.state.play, runStart: Date.now() - 20 * 60000 };
    eq('twenty minutes burned', Math.round(c.spentSec() / 60), 20);
    eq('...leaving 100', Math.round(c.leftSec() / 60), 100);
    check('Today says so too', /20 min played · 1 h 40 min left/.test(c.renderVals().usedText), c.renderVals().usedText);

    c.stopPlay();
    eq('pausing banks what was used', Math.round(c.state.play.used / 60), 20);
    eq('...and stops the burn', c.state.play.runStart, 0);
    eq('a paused clock holds still', Math.round(c.leftSec() / 60), 100);
    await settle();
    const p = JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent()).play;
    eq('the sheet has the same minutes', Math.round(p.used_seconds / 60), 20);
    eq('...and knows it is paused', p.running, false);

    c.finishChore('dishes', 'hour');
    c.sendReq(tap('dishes'));
    c.askApprove(tap('dishes'));
    c.pinChange({ target: { value: '1717' } });
    c.confirmPinAsk();
    eq('an approval mid-day stretches what is left', Math.round(c.leftSec() / 60), 120);
    c.componentWillUnmount();
  }

  console.log('\nboard: the timer stops itself when the time is gone');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const Component = loadBoard(be, []);
    const c = new Component({});
    c.componentDidMount();
    await settle();
    c.nowSec = () => 17 * 3600;
    c.startPlay();
    c.state.play = { ...c.state.play, runStart: Date.now() - 3 * 3600 * 1000 };

    c.tick();
    eq('the timer stopped itself', c.state.play.runStart, 0);
    eq('used never exceeds the allowance', c.state.play.used, 120 * 60);
    eq('nothing left', c.leftSec(), 0);
    const v = c.renderVals();
    eq('the hero reads zero', v.clkBig, '0:00');
    eq('...and says the day is done', v.clkOut, true);
    eq('there is nothing to restart', v.clkCanToggle, false);
    await settle();
    eq('the sheet agrees', JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent()).play.used_seconds, 7200);
    c.componentWillUnmount();
  }

  console.log('\nboard: an early start needs a parent');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const kid = new (loadBoard(be, []))({});
    kid.componentDidMount();
    await settle();
    kid.nowSec = () => 8 * 3600;

    kid.askEarly();
    eq('the ask is recorded', kid.state.play.early, 'requested');
    eq('...but play stays shut', kid.playOpen(), false);
    let v = kid.renderVals();
    eq('the clock says it is waiting', [v.clkEarlyWaiting, v.clkAskEarly], [true, false]);
    eq('the approvals badge counts it', v.pendingCount, 1);
    eq('...so Approvals is not empty', v.noPendingRows, false);
    await settle();

    const parent = new (loadBoard(be, []))({});   // separate localStorage
    parent.componentDidMount();
    await settle();
    parent.nowSec = () => 8 * 3600;
    eq('the other phone sees the ask', parent.state.play.early, 'requested');
    check('...with when it was asked', /^Asked .* instead of 4:00 PM$/.test(parent.renderVals().earlyMeta), parent.renderVals().earlyMeta);

    parent.denyEarly();
    eq('a parent can say not yet', parent.state.play.early, '');
    await settle();
    await kid.doSync(true);
    eq('the kid sees the no', kid.state.play.early, '');
    eq('...and can ask again', kid.renderVals().clkAskEarly, true);
    kid.askEarly();
    await settle();
    await parent.doSync(true);
    eq('the second ask lands', parent.state.play.early, 'requested');

    parent.askApproveEarly();
    eq('approving asks for the password', parent.state.pinAsk, '__early-start');
    eq('...and says what it is for', parent.renderVals().pinAskTitle, 'Start game time early?');
    parent.pinChange({ target: { value: '9999' } });
    parent.confirmPinAsk();
    eq('a wrong password opens nothing', parent.state.play.early, 'requested');
    eq('...and says so', parent.state.pinErr, true);
    parent.pinChange({ target: { value: '1717' } });
    parent.confirmPinAsk();
    eq('the right one opens play', parent.state.play.early, 'approved');
    eq('...before the start time', parent.playOpen(), true);
    await settle();

    await kid.doSync(true);
    eq('the kid picks the unlock up', kid.state.play.early, 'approved');
    eq('...and can play at 8am', kid.playOpen(), true);
    v = kid.renderVals();
    eq('the hero shows the allowance', v.clkBig, '2:00:00');
    eq('...with a start button', v.clkCanToggle, true);
    kid.startPlay();
    check('and the timer runs', kid.state.play.runStart > 0);
    kid.componentWillUnmount();
    parent.componentWillUnmount();
  }

  console.log('\nboard: an unanswered early ask expires at the start time');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const c = new (loadBoard(be, []))({});
    c.componentDidMount();
    await settle();
    c.nowSec = () => 8 * 3600;
    c.askEarly();
    eq('it is pending in the morning', c.renderVals().pendingCount, 1);

    c.nowSec = () => 17 * 3600;                   // nobody answered; 4pm came
    const v = c.renderVals();
    eq('the badge lets it go', v.pendingCount, 0);
    eq('...Approvals drops the card', v.earlyPending, false);
    eq('...and reads as empty again', v.noPendingRows, true);
    eq('the Clock tab just opens', [v.clkCanToggle, v.clkEarlyWaiting], [true, false]);
    c.componentWillUnmount();
  }

  console.log('\nboard: a half-written clock row does not eat the day');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const c = new (loadBoard(be, []))({});
    // 'playing' with no start stamp would otherwise count from the epoch.
    eq('a running row with no start reads as paused',
      c.readPlay({ date: today, running: true, run_started_at: '', used_seconds: 120 }, today).runStart, 0);
    eq('...keeping the banked seconds', c.readPlay({ date: today, running: true, used_seconds: 120 }, today).used, 120);
    eq('yesterday\'s row is ignored', c.readPlay({ date: '2026-01-02', used_seconds: 9999 }, today).used, 0);
    eq('a start stamp in the future is clamped to now',
      c.readPlay({ date: today, running: true, run_started_at: today + 'T23:59:59', used_seconds: 0 }, today).runStart <= Date.now(), true);
  }

  console.log('\nbackend: a kid-added job keeps the name it was given');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const post = ops => JSON.parse(be.doPost({ postData: { contents: JSON.stringify({ ops }) } }).getContent());
    const state = () => JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());

    const uid = 'x-abc';
    post([{ t: 'log', date: today, choreId: uid, mode: 'hour', minutes: 15, status: 'todo', name: 'Wash the car', completedAt: today + 'T09:00' }]);
    let a = state().activity[0];
    eq('the row carries its own name', a.name, 'Wash the car');
    eq('...and reads as not done yet', a.status, 'todo');

    post([{ t: 'log', date: today, choreId: uid, mode: 'hour', minutes: 15, status: 'sent', completedAt: today + 'T09:00', sentAt: today + 'T10:30' }]);
    a = state().activity[0];
    eq('a later write with no name keeps the one it had', a.name, 'Wash the car');
    eq('...and moves it along', a.status, 'sent');
    eq('still one row', state().activity.length, 1);

    post([{ t: 'log', date: today, choreId: 'dishes', mode: 'hour', minutes: 20, status: 'sent', completedAt: today + 'T11:00' }]);
    eq('a plain chore leaves the name column empty', state().activity.filter(x => x.chore_id === 'dishes')[0].name, '');
  }

  console.log('\nbackend: history returns the window the Streaks tab counts');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const post = ops => JSON.parse(be.doPost({ postData: { contents: JSON.stringify({ ops }) } }).getContent());
    [1, 2, 3].forEach(n => post([{ t: 'log', date: dayAgo(n), choreId: 'dishes', mode: 'hour', minutes: 20, status: 'approved', completedAt: dayAgo(n) + 'T17:00' }]));
    post([{ t: 'log', date: dayAgo(120), choreId: 'dishes', mode: 'hour', minutes: 20, status: 'approved', completedAt: dayAgo(120) + 'T17:00' }]);
    post([{ t: 'coop', date: today, streak: 4 }]);

    const h = JSON.parse(be.doGet({ parameter: { action: 'history', days: '45' } }).getContent());
    check('ok', h.ok === true, h.error);
    eq('the window is what was asked for', h.days, 45);
    const dishes = h.entries.filter(e => e.chore_id === 'dishes');
    eq('recent days are in', dishes.map(e => e.date), [dayAgo(3), dayAgo(2), dayAgo(1)]);
    eq('...and anything older is out', dishes.length, 3);
    eq('...with the times they were done', dishes.map(e => e.completed_at), [dayAgo(3) + 'T17:00', dayAgo(2) + 'T17:00', dayAgo(1) + 'T17:00']);
    eq('the coop count rides along', h.coop.streak_nights, 4);
    eq('...and so does the night itself', h.entries.filter(e => e.chore_id === COOP_ID).map(e => e.date), [today]);

    const dflt = JSON.parse(be.doGet({ parameter: { action: 'history' } }).getContent());
    eq('no days given falls back to the default window', dflt.days, 45);
  }

  console.log('\nboard: press and hold picks a chore up, a flick scrolls');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const c = new (loadBoard(be, []))({});
    c.componentDidMount();
    await settle();
    const main = { style: { overflowY: 'auto' } };
    c.setMain(main);
    c.setZone({ getBoundingClientRect: () => ({ top: 600, bottom: 720, left: 14, right: 380 }) });

    c.cardDown(ptr('dishes', 100, 200));
    c.cardMove(ptr('dishes', 100, 260));
    eq('a flick down the list lets go of the card', c.state.dragId, null);
    eq('...and leaves the list scrolling', main.style.overflowY, 'auto');
    await wait(320);
    eq('...even after the hold would have fired', c.state.dragId, null);
    c.cardUp();

    c.cardDown(ptr('dishes', 100, 200));
    await wait(320);
    eq('holding still lifts the card', c.state.dragId, 'dishes');
    eq('...and freezes the list under the finger', main.style.overflowY, 'hidden');
    c.cardMove(ptr('dishes', 100, 660));
    eq('dragging to the bottom lights the zone up', c.state.overZone, true);
    eq('...and the zone names what is coming', c.renderVals().zoneSub, 'Dishes · +20 min');
    c.cardUp();
    eq('letting go asks a parent', c.state.doneMeta.dishes.status, 'sent');
    eq('...and the list scrolls again', main.style.overflowY, 'auto');

    // The grip dots promise a drag, so they do not wait.
    c.cardDown(ptr('math', 100, 200, true));
    c.cardMove(ptr('math', 100, 215));
    eq('the grip skips the hold', c.state.dragId, 'math');
    c.cardMove(ptr('math', 100, 660));
    c.cardUp();
    eq('a mastery chore asks which kind first', c.state.mastery, 'math');
    eq('...and is not finished until it is answered', c.state.doneToday.includes('math'), false);
    c.chooseMode({ currentTarget: { dataset: { mode: 'mastery' } } });
    eq('choosing mastery pays the mastery rate', c.state.doneMeta.math.pts, 30);

    c.cardDown(ptr('dishes', 100, 200));
    c.cardCancel();
    await wait(320);
    eq('a cancelled press never lifts', c.state.dragId, null);
    c.componentWillUnmount();
  }

  console.log('\nboard: the + button logs a job the kid thought of');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const c = new (loadBoard(be, []))({});
    c.componentDidMount();
    await settle();
    const state = () => JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());

    c.openAdd();
    c.addNameChange({ target: { value: '  Wash the car  ' } });
    c.pickAddPts({ currentTarget: { dataset: { p: '20' } } });
    c.submitAdd();
    const uid = c.state.extras[0].uid;
    eq('the job goes on the board', c.state.extras.map(x => x.name), ['Wash the car']);
    eq('...trimmed', c.state.extras[0].pts, 20);
    eq('...and not done yet', c.state.doneToday, []);
    eq('the modal closes', c.state.addOpen, false);
    await settle();
    eq('the sheet holds it as a job to do', state().activity.map(a => [a.status, a.name, a.minutes]), [['todo', 'Wash the car', 20]]);

    const v = c.renderVals();
    eq('it sits in the to-do list with the chores', v.todo.map(t => t.uid).indexOf(uid) >= 0, true);
    eq('...marked as the kid\'s own', v.todo.filter(t => t.uid === uid)[0].isExtra, true);
    eq('...and nothing is waiting on a parent yet', v.pendingRows.length, 0);

    c.finishChore(uid, 'hour');
    await settle();
    eq('dragging it down asks a parent', state().activity[0].status, 'sent');
    eq('...and the sheet still knows what it was', state().activity[0].name, 'Wash the car');

    const parent = new (loadBoard(be, []))({});   // separate localStorage
    parent.componentDidMount();
    await settle();
    eq('the other phone sees a job it never heard of', parent.state.extras.map(x => x.name), ['Wash the car']);
    eq('...as a request it can act on', parent.renderVals().pendingRows.length, 1);
    parent.askApprove(tap(uid));
    parent.pinChange({ target: { value: '1717' } });
    parent.confirmPinAsk();
    eq('a parent can approve it', parent.state.doneMeta[uid].status, 'approved');
    eq('...and it pays like any chore', parent.approvedMin(), 20);
    await settle();

    // "I already did it" skips the board and goes straight to Approvals.
    c.openAdd();
    c.pickAddMode({ currentTarget: { dataset: { m: 'did' } } });
    c.addNameChange({ target: { value: 'Swept the porch' } });
    c.submitAdd();
    const uid2 = c.state.extras[1].uid;
    eq('an already-done job is sent straight off', c.state.doneMeta[uid2].status, 'sent');
    eq('...at the default rate', c.state.doneMeta[uid2].pts, 15);

    c.undoDone(tap(uid2));
    eq('undo takes it out of Done', c.state.doneToday.indexOf(uid2), -1);
    eq('...but keeps it on the board', c.state.extras.filter(x => x.uid === uid2).length, 1);
    await settle();
    eq('...and back to a job to do in the sheet', state().activity.filter(a => a.chore_id === uid2)[0].status, 'todo');

    c.dropExtra(tap(uid2));
    eq('the kid can take their own job back off', c.state.extras.filter(x => x.uid === uid2).length, 0);
    await settle();
    eq('...and it leaves the sheet with it', state().activity.filter(a => a.chore_id === uid2).length, 0);

    c.openAdd();
    c.addNameChange({ target: { value: '   ' } });
    c.submitAdd();
    eq('a blank job is refused', c.state.addOpen, true);
    c.componentWillUnmount();
    parent.componentWillUnmount();
  }

  console.log('\nboard: streaks count consecutive days');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const post = ops => JSON.parse(be.doPost({ postData: { contents: JSON.stringify({ ops }) } }).getContent());
    // Three days running, a gap, then one more before it.
    [1, 2, 3, 5].forEach(n => post([{ t: 'log', date: dayAgo(n), choreId: 'dishes', mode: 'hour', minutes: 20, status: 'approved', completedAt: dayAgo(n) + 'T17:00' }]));
    post([{ t: 'log', date: dayAgo(1), choreId: 'math', mode: 'hour', minutes: 20, status: 'approved', completedAt: dayAgo(1) + 'T18:00' }]);

    const c = new (loadBoard(be, []))({});
    c.componentDidMount();
    await settle();

    eq('the window came back from the sheet', c.streakOf(c.liveHist(), 'dishes').cur, 3);
    eq('...counting only up to the gap', c.streakOf(c.liveHist(), 'dishes').best, 3);
    eq('a chore with one day has a streak of one', c.streakOf(c.liveHist(), 'math').cur, 1);
    eq('a chore never done has none', c.streakOf(c.liveHist(), COOP_ID).cur, 0);

    c.finishChore('dishes', 'hour');
    eq('today extends it the moment it lands', c.streakOf(c.liveHist(), 'dishes').cur, 4);
    let v = c.renderVals();
    eq('the tab leads with the longest run going', [v.topName, v.topDays], ['Dishes', '4']);
    eq('...and calls it a best', v.streakRows[0].bestLbl, 'best 4');
    eq('...with a flame once it is worth one', v.streakRows[0].hot, true);
    eq('a week of dots', v.weekDots.length, 7);
    eq('...six of them behind today', v.weekDots[6].ring, '2px solid var(--gray-900)');
    eq('seven day marks per row', [v.streakRows[0].d0, v.streakRows[0].d6].filter(Boolean).length, 2);

    c.undoDone(tap('dishes'));
    eq('taking today back does not break yesterday\'s run', c.streakOf(c.liveHist(), 'dishes').cur, 3);

    c.finishChore('dishes', 'hour');
    c.finishChore('math', 'hour');
    // Yesterday had both chores too, so finishing both today makes it two.
    eq('a day with every chore on it is perfect', c.perfectStreak(c.liveHist()), 2);
    c.lockCoop();
    eq('the coop keeps its own run', c.streakOf(c.liveHist(), '__coop').cur, 1);
    v = c.renderVals();
    eq('the coop is listed with the chores', v.streakRows.filter(r => r.uid === '__coop').length, 1);
    eq('perfect days are counted on their own', v.perfectLbl, '2');
    c.componentWillUnmount();
  }

  console.log('\nboard: streaks survive with no sheet to read');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const Component = loadBoard(be, []);
    const c = new Component({});
    c.componentDidMount();
    await settle();
    c.finishChore('dishes', 'hour');
    await settle();
    eq('today is remembered locally', c.streakOf(c.liveHist(), 'dishes').cur, 1);

    // Same device tomorrow, with the sheet unreachable. The heartbeat has to
    // stop first or it would notice the real clock and roll the day straight
    // back — which is exactly what it is there to do.
    clearInterval(c._tickT);
    c.pull = () => Promise.reject(new TypeError('Failed to fetch'));
    c.pullHistory = () => Promise.resolve();
    const tomorrow = (() => { const d = new Date(); d.setHours(12, 0, 0, 0); return new Date(d.getTime() + 86400000).toLocaleDateString('en-CA'); })();
    c.rollDay(tomorrow);
    await settle();
    eq('the new day starts empty', c.state.doneToday, []);
    eq('...but yesterday still counts', c.streakOf(c.liveHist(), 'dishes').cur, 1);
    c.finishChore('dishes', 'hour');
    eq('...and today builds on it', c.streakOf(c.liveHist(), 'dishes').cur, 2);
    c.componentWillUnmount();
  }

  // The board is the family's record, not just its screen: anything anyone
  // taps has to end up in the sheet, stamped, or a report is fiction and the
  // other phone is wrong. This walks every change a person can make.
  console.log('\nboard: every change reaches the sheet, with its time');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const c = new (loadBoard(be, []))({});
    c.componentDidMount();
    await settle();
    const state = () => JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    const hist = () => JSON.parse(be.doGet({ parameter: { action: 'history' } }).getContent());
    const at = v => /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/.test(String(v || ''));
    const rowsOf = t => sheet.dump().filter(r => r[0] === t);
    const col = (r, name) => r[COLS.indexOf(name)];
    const act = id => state().activity.filter(x => x.chore_id === id)[0];

    c.finishChore('dishes', 'hour');
    await settle();
    let a = act('dishes');
    eq('a completion is on the sheet', a.status, 'sent');
    check('...stamped when it was finished', at(a.completed_at), a.completed_at);
    check('...and when it was asked about', at(a.sent_at), a.sent_at);
    eq('...with nothing claimed about approval', a.approved_at, '');

    c.askApprove(tap('dishes'));
    c.pinChange({ target: { value: '1717' } });
    c.confirmPinAsk();
    await settle();
    a = act('dishes');
    eq('the approval is on the sheet', a.status, 'approved');
    check('...stamped when it was signed off', at(a.approved_at), a.approved_at);
    check('...without losing the earlier two', at(a.completed_at) && at(a.sent_at), a.completed_at + ' / ' + a.sent_at);

    c.bumpRate({ currentTarget: { dataset: { k: 'base', d: '1' } } });
    c.nameChange({ target: { value: 'Sawyer' } });
    await settle();
    eq('a settings change is on the sheet', state().config.base_minutes, 150);
    const cfg = rowsOf('config').filter(r => r[1] === 'base_minutes')[0];
    check('...stamped when it changed', at(col(cfg, 'completed_at')), String(col(cfg, 'completed_at')));

    c.bumpChore({ currentTarget: { dataset: { id: 'dishes', field: 'pts', d: '1' } } });
    await settle();
    eq('a chore being re-valued is on the sheet', state().chores.filter(x => x.id === 'dishes')[0].minutes, 25);
    const chore = rowsOf('chore').filter(r => r[1] === 'dishes')[0];
    check('...stamped too', at(col(chore, 'completed_at')), String(col(chore, 'completed_at')));

    c.lockCoop();
    await settle();
    eq('the coop streak is on the sheet', state().coop.streak_nights, 1);
    const night = hist().entries.filter(e => e.chore_id === COOP_ID)[0];
    check('...and so is the night itself', !!night, JSON.stringify(hist().entries));
    check('...stamped when it was locked', at(night && night.completed_at), night && night.completed_at);
    eq('...without ever reaching the chore list', state().activity.filter(x => x.chore_id === COOP_ID).length, 0);
    eq('...or the board', c.state.extras.length, 0);

    c.nowSec = () => 8 * 3600;
    c.askEarly();
    await settle();
    let p = state().play;
    eq('asking to start early is on the sheet', p.early, 'requested');
    check('...stamped when it was asked', at(p.requested_at), p.requested_at);
    c.askApproveEarly();
    await settle();
    p = state().play;
    eq('the answer is on the sheet', p.early, 'approved');
    check('...stamped when it was given', at(p.approved_at), p.approved_at);

    c.startPlay();
    await settle();
    p = state().play;
    eq('starting the timer is on the sheet', p.running, true);
    check('...stamped to the second', /T\d{2}:\d{2}:\d{2}$/.test(p.run_started_at), p.run_started_at);
    c.state.play = { ...c.state.play, runStart: Date.now() - 10 * 60000 };
    c.stopPlay();
    await settle();
    p = state().play;
    eq('pausing banks the minutes on the sheet', Math.round(p.used_seconds / 60), 10);
    eq('...and stops the burn', p.running, false);
    eq('...and the day is readable as history', hist().play.filter(x => x.date === today).length, 1);

    c.openAdd();
    c.addNameChange({ target: { value: 'Rake the leaves' } });
    c.submitAdd();
    await settle();
    const extra = c.state.extras[0].uid;
    a = act(extra);
    eq('a job the kid invented is on the sheet', a.status, 'todo');
    eq('...under the name they gave it', a.name, 'Rake the leaves');
    check('...stamped when they added it', at(a.completed_at), a.completed_at);

    c.finishChore(extra, 'hour');
    await settle();
    eq('finishing it is on the sheet', act(extra).status, 'sent');
    c.undoDone(tap(extra));
    await settle();
    eq('taking it back is on the sheet', act(extra).status, 'todo');
    c.dropExtra(tap(extra));
    await settle();
    eq('removing it takes the row with it', state().activity.filter(x => x.chore_id === extra).length, 0);

    c.undoDone(tap('dishes'));
    await settle();
    eq('undoing a chore removes its row', state().activity.filter(x => x.chore_id === 'dishes').length, 0);

    eq('and nothing at all is left waiting to be saved', c.state.queued, 0);
    eq('...with the connection reading as healthy', c.state.sync.status, 'ok');
    c.componentWillUnmount();
  }

  console.log('\nboard: two phones stay in step, and listen harder while someone waits');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const kid = new (loadBoard(be, []))({});
    kid.componentDidMount();
    await settle();
    eq('a board with nothing outstanding polls gently', kid.anyWaiting(), false);

    kid.finishChore('dishes', 'hour');
    eq('...and listens hard the moment a request is waiting', kid.anyWaiting(), true);
    await settle();

    const parent = new (loadBoard(be, []))({});   // separate localStorage
    parent.componentDidMount();
    await settle();
    eq('the parent phone picks the request up', parent.state.doneMeta.dishes.status, 'sent');
    eq('...and starts listening hard as well', parent.anyWaiting(), true);

    parent.askApprove(tap('dishes'));
    parent.pinChange({ target: { value: '1717' } });
    parent.confirmPinAsk();
    await settle();
    await kid.doSync(true);
    eq('the kid picks the approval back up', kid.state.doneMeta.dishes.status, 'approved');
    eq('...and the minutes with it', kid.approvedMin(), 20);
    eq('...and both go quiet again', [kid.anyWaiting(), parent.anyWaiting()], [false, false]);

    parent.bumpRate({ currentTarget: { dataset: { k: 'cap', d: '1' } } });
    parent.bumpChore({ currentTarget: { dataset: { id: 'dishes', field: 'pts', d: '1' } } });
    await settle();
    await kid.doSync(true);
    eq('a settings change on one phone reaches the other', kid.state.settings.capMin, 270);
    eq('...chore values too', kid.state.settings.chores.filter(x => x.uid === 'dishes')[0].pts, 25);

    kid.lockCoop();
    await settle();
    await parent.doSync(true);
    eq('the coop crosses over as well', parent.state.coop.streak, 1);
    await parent.pullHistory(true);
    eq('...and lands in the parent\'s streaks', parent.streakOf(parent.liveHist(), '__coop').cur, 1);

    kid.componentWillUnmount();
    parent.componentWillUnmount();
  }

  console.log('\nbackend: a sheet from before the reward columns is grown, not broken');
  {
    // Exactly what a live tab looks like today: 18 named columns in an 18-wide
    // grid, with rows a parent has been typing in.
    const sheet = makeSheet('Chore Board Database', [
      OLD_COLS.slice(),
      OLD_COLS.map((c, i) => (i === 0 ? 'config' : i === 1 ? 'base_minutes' : i === 2 ? 120 : '')),
      OLD_COLS.map((c, i) => (i === 0 ? 'chore' : i === 1 ? 'dishes' : i === 3 ? 'Dishes' : i === 6 ? 20 : i === 17 ? 'keep me' : '')),
    ], 18);
    const be = loadBackend(sheet);
    const s = JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    check('it still reads', s.ok === true, s.error);
    eq('the grid was widened', sheet.getMaxColumns(), COLS.length);
    eq('the new headers were named', sheet.dump()[0].slice(18), COLS.slice(18));
    eq('the old ones were left alone', sheet.dump()[0].slice(0, 18), OLD_COLS);
    eq('a chore with no reward column defaults to game time', s.chores[0].reward_kind, 'minutes');
    eq('...and to every day', s.chores[0].days, '');
    eq('what was already there survived', s.config.base_minutes, 120);
    eq('...including the notes', sheet.dump()[2][COLS.indexOf('notes')], 'keep me');
  }

  console.log('\nboard: a responsibility can pay money instead of game time');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const c = new (loadBoard(be, []))({});
    c.componentDidMount();
    await settle();
    const state = () => JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());

    c.choreKind({ currentTarget: { dataset: { id: 'dishes', k: 'money' } } });
    eq('switching to money resets the amount to a sane one', c.state.settings.chores[0].pts, 1);
    c.bumpChore({ currentTarget: { dataset: { id: 'dishes', field: 'pts', d: '1' } } });
    eq('...and steps in quarters', c.state.settings.chores[0].pts, 1.25);
    await settle();
    let ch = state().chores.filter(x => x.id === 'dishes')[0];
    eq('the sheet knows what it pays', ch.reward_kind, 'money');
    eq('...and how much', ch.minutes, 1.25);

    c.finishChore('dishes', 'hour');
    eq('finishing it earns money, not minutes', c.state.doneMeta.dishes.kind, 'money');
    c.askApprove(tap('dishes'));
    c.pinChange({ target: { value: '1717' } });
    c.confirmPinAsk();
    eq('the money is credited', c.approvedCash(), 1.25);
    eq('...and no game time is', c.approvedMin(), 0);
    let v = c.renderVals();
    eq('the Today card shows it', [v.cashOn, v.cashBig], [true, '$1.25']);
    eq('...and the reward pill reads in dollars', v.doneRows.length, 1);
    await settle();
    eq('the log row says which kind it was', state().activity[0].reward_kind, 'money');

    // A money job must never stretch the game-time allowance.
    c.nowSec = () => 17 * 3600;
    eq('the clock is untouched by money', Math.round(c.leftSec() / 60), 120);

    c.openAdd();
    c.pickAddKind({ currentTarget: { dataset: { k: 'money' } } });
    eq('the + button offers dollar amounts', c.renderVals().ptsChips.map(x => x.lbl), ['$0.25', '$0.50', '$1', '$2', '$5']);
    c.pickAddPts({ currentTarget: { dataset: { p: '2' } } });
    c.addNameChange({ target: { value: 'Wash the car' } });
    c.submitAdd();
    const uid = c.state.extras.filter(x => x.name === 'Wash the car')[0].uid;
    eq('a kid-added job can ask for money too', c.state.extras.filter(x => x.uid === uid)[0].kind, 'money');
    await settle();
    eq('...and the sheet records that', state().activity.filter(a => a.chore_id === uid)[0].reward_kind, 'money');
    c.componentWillUnmount();
  }

  console.log('\nboard: required responsibilities hold the clock shut');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const c = new (loadBoard(be, []))({});
    c.componentDidMount();
    await settle();
    const state = () => JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());

    c.choreKind({ currentTarget: { dataset: { id: 'dishes', k: 'required' } } });
    eq('switching to required drops the amount', c.state.settings.chores[0].pts, 0);
    eq('...and the mastery bonus with it', c.state.settings.chores[0].masteryPts, 0);
    eq('the settings row reads Must do', c.renderVals().settingsChores[0].valLbl, 'Must do');
    await settle();
    eq('the sheet knows it is required', state().chores.filter(x => x.id === 'dishes')[0].reward_kind, 'required');

    // Before the start time the countdown to it still leads; the list rides under it.
    c.nowSec = () => 8 * 3600;
    let v = c.renderVals();
    eq('before the start time the clock counts down to it', v.clkBig, '8:00:00');
    eq('...with the checklist under it', v.clkListOn, true);

    c.nowSec = () => 17 * 3600;                   // 5pm — the window is open
    eq('the gate lists what is left', c.reqLeft().map(x => x.uid), ['dishes']);
    v = c.renderVals();
    eq('required jobs sit in their own section', v.reqTodo.map(t => t.uid), ['dishes']);
    eq('...apart from the earners', v.todo.map(t => t.uid), ['math']);
    eq('...wearing Must do instead of minutes', v.reqTodo[0].valLbl, 'Must do');
    eq('Today names the gate', v.reqGateOn, true);
    eq('the clock offers no start button', v.clkCanToggle, false);
    eq('...and says why instead', v.clkGateBar, true);
    eq('...with the checklist unticked', v.reqRows.map(r => [r.name, r.done]), [['Dishes', false]]);
    eq('...while the banked time still shows', v.clkBig, '2:00:00');
    c.startPlay();
    eq('starting is refused while the gate is shut', c.state.play.runStart, 0);

    c.finishChore('dishes', 'hour');
    eq('dropping it in Done opens the gate', c.reqLeft().length, 0);
    v = c.renderVals();
    eq('the start button is back', [v.clkCanToggle, v.playBtnLabel], [true, 'Start playing']);
    eq('...and the checklist card is gone', v.clkListOn, false);
    c.startPlay();
    check('the timer runs', c.state.play.runStart > 0);
    c.stopPlay(true);

    c.askApprove(tap('dishes'));
    c.pinChange({ target: { value: '1717' } });
    c.confirmPinAsk();
    eq('approving a required job pays nothing', [c.approvedMin(), c.approvedCash()], [0, 0]);
    await settle();
    eq('...and its log row says which kind it was', state().activity.filter(a => a.chore_id === 'dishes')[0].reward_kind, 'required');

    c.undoDone(tap('dishes'));
    eq('taking it back shuts the gate again', c.reqLeft().map(x => x.uid), ['dishes']);
    eq('...and the start goes with it', c.renderVals().clkCanToggle, false);
    await settle();

    const other = new (loadBoard(be, []))({});   // separate localStorage
    other.componentDidMount();
    await settle();
    other.nowSec = () => 17 * 3600;
    eq('the other phone reads required back', other.state.settings.chores[0].kind, 'required');
    eq('...and its clock is gated too', other.renderVals().clkCanToggle, false);
    c.componentWillUnmount();
    other.componentWillUnmount();
  }

  console.log('\nboard: a parent can add, schedule and retire responsibilities');
  {
    const sheet = fixture();
    const be = loadBackend(sheet);
    const c = new (loadBoard(be, []))({});
    c.componentDidMount();
    await settle();
    const state = () => JSON.parse(be.doGet({ parameter: { action: 'state' } }).getContent());
    const dow = n => String(new Date(c.noon(c.dayBack(n))).getDay());

    c.addChore();
    const uid = c.state.settings.chores[c.state.settings.chores.length - 1].uid;
    eq('a new responsibility appears', c.state.settings.chores.length, 3);
    eq('...and opens for editing', c.state.editUid, uid);
    c.choreName({ currentTarget: { dataset: { id: uid } }, target: { value: 'Practice piano' } });
    c.choreSub({ currentTarget: { dataset: { id: uid } }, target: { value: '20 minutes' } });
    c.choreColor({ currentTarget: { dataset: { id: uid, color: 'pink' } } });
    c.choreIcon({ currentTarget: { dataset: { id: uid, icon: 'music' } } });
    await settle();
    let row = state().chores.filter(x => x.id === uid)[0];
    eq('it reaches the sheet', [row.name, row.detail], ['Practice piano', '20 minutes']);
    eq('...with how it should look', [row.color, row.icon], ['pink', 'music']);

    // Only on the days it is due.
    c.choreDay({ currentTarget: { dataset: { id: uid, dow: '0' } } });
    eq('un-ticking a day narrows it', c.state.settings.chores[2].days, '1,2,3,4,5,6');
    c.editChore(uid, { days: '1,3,5' });
    eq('Monday, Wednesday, Friday', c.scheduleLabel(c.state.settings.chores[2]), 'Mon, Wed, Fri');
    await settle();
    eq('the schedule is on the sheet', state().chores.filter(x => x.id === uid)[0].days, '1,3,5');

    c.editChore(uid, { days: dow(0) });
    eq('a job due today is on the board', c.renderVals().todo.some(t => t.uid === uid), true);
    c.editChore(uid, { days: dow(1) });
    eq('...and one due yesterday is not', c.renderVals().todo.some(t => t.uid === uid), false);

    // Homework that does not start until school does.
    c.editChore(uid, { days: '', start: '2099-09-01' });
    eq('a start date keeps it off the board until then', c.renderVals().todo.some(t => t.uid === uid), false);
    check('...and says when it begins', /^Every day · from /.test(c.scheduleLabel(c.state.settings.chores[2])), c.scheduleLabel(c.state.settings.chores[2]));
    c.editChore(uid, { start: '2020-01-01', end: '2020-06-01' });
    eq('an end date takes it off again', c.renderVals().todo.some(t => t.uid === uid), false);
    c.editChore(uid, { start: '', end: '' });
    eq('clearing both puts it back', c.renderVals().todo.some(t => t.uid === uid), true);

    // A day it was never due cannot break its streak.
    c.editChore(uid, { days: dow(1) });
    const job = c.state.settings.chores[2];
    c.markHist(uid, 'approved');
    // Done on a day it was not even due — that still counts.
    eq('doing it early counts anyway', c.streakOf(c.liveHist(), uid, job).cur, 1);
    eq('...and days off are drawn as neither done nor missed', c.streakOf(c.liveHist(), uid, job).week.filter(x => x === 'na').length, 5);
    eq('...leaving only the day it was actually due as missed', c.streakOf(c.liveHist(), uid, job).week.filter(x => x === 'off').length, 1);

    c.delChore({ currentTarget: { dataset: { id: uid } } });
    eq('removing it takes it off the list', c.state.settings.chores.length, 2);
    await settle();
    eq('...and out of the sheet', state().chores.filter(x => x.id === uid).length, 0);

    const parent = new (loadBoard(be, []))({});   // separate localStorage
    parent.componentDidMount();
    await settle();
    eq('the other phone agrees', parent.state.settings.chores.map(x => x.uid), ['dishes', 'math']);
    c.componentWillUnmount();
    parent.componentWillUnmount();
  }

  console.log(failures ? '\n' + failures + ' FAILING\n' : '\nall passing\n');
  process.exit(failures ? 1 : 0);
}

main().catch(err => { console.error(err); process.exit(1); });
