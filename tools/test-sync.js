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
  'completed_at', 'sent_at', 'approved_at', 'streak_nights', 'notes'];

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

function makeSheet(name, rows) {
  const grid = rows.map(r => r.slice());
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
      // in this harness, so no zone shifting is needed.
      formatDate(d, tz, f) {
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

  console.log('\nboard: a chore travels done -> sent -> approved into the sheet');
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
    eq('finish wrote a row', s.activity.map(a => [a.chore_id, a.status]), [['dishes', 'done']]);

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

  console.log(failures ? '\n' + failures + ' FAILING\n' : '\nall passing\n');
  process.exit(failures ? 1 : 0);
}

main().catch(err => { console.error(err); process.exit(1); });
