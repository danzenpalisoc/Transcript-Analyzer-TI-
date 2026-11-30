/**
 * The dashboard must not show old audits as if they were the latest.
 *
 * Found in review: (1) after an analyst audited someone, the Overview kept the old list until Refresh was pressed, so the new name was
 * missing from the Team Member filter; (2) a failed read of the sheet came back as "no rows", was saved in the browser for 30 minutes
 * and showed an empty dashboard; (3) an older reply that arrived after a newer one (the background load after the Refresh button)
 * replaced the fresh data and its saved copy.
 *
 * Runs the real load functions from index.html with a fake page and a fake server whose replies the test releases one by one.
 *
 * Usage: node tests/dashboard-fresh-test.js
 */
const vm = require('vm');
const { read, extractFunction, makeCheck } = require('./lib/gas-fakes');
const check = makeCheck();
const html = read('index.html');
const names = ['openDashboard', 'loadDashboardData', '_fetchAllParallel', '_dbLoadFailed', '_refreshAllInBackground', 'dbForceRefresh'];
const src = names.map(n => extractFunction(html, n)).join('\n');

function env(o) {
  o = o || {};
  const calls = [], pending = [], saved = {}, handled = [], status = { textContent: '', style: {} }, alerts = [];
  const el = { disabled: false, textContent: '', style: {}, classList: { add() {}, remove() {} } };
  const sandbox = {
    LS_CACHE_KEY: 'c', LS_ROSTER_KEY: 'r', LS_AUDITLOG_KEY: 'a', LS_CACHE_MAX_AGE: 1, LS_ROSTER_AGE: 1, LS_AUDITLOG_AGE: 1,
    _dbLoaded: !!o.loaded, _dbStale: !!o.stale, _dbFetchSeq: 0, _dbRoster: [], _dbAuditLog: [],
    document: { getElementById: id => (id === 'db-cache-status' ? status : el), querySelector: () => el },
    lsGet: k => (o.cached && k === 'c' ? o.cached : null), lsSet: (k, v) => { saved[k] = v; }, lsDel: k => { delete saved[k]; },
    dbHandleData: r => handled.push(r), dbSetLoading: () => {}, _loadQAUsers: () => {}, alert: m => alerts.push(m),
    google: { script: { run: (function make(ok, fail) {
      return new Proxy({}, { get(_, name) {
        if (name === 'withSuccessHandler') return f => make(f, fail);
        if (name === 'withFailureHandler') return f => make(ok, f);
        return () => { const p = { fn: name, ok, fail }; pending.push(p); calls.push(name); };
      } });
    })(null, null) } },
    Logger: { log() {} }, console,
  };
  const ctx = vm.createContext(sandbox);
  vm.runInContext(src, ctx);
  const release = (fn, value) => { const i = pending.findIndex(p => p.fn === fn); if (i < 0) throw new Error('no pending ' + fn); const p = pending.splice(i, 1)[0]; if (p.ok) p.ok(value); };
  return { ctx, calls, pending, saved, handled, status, alerts, release, sb: sandbox };
}
const ROWS = n => ({ rows: Array.from({ length: n }, (_, i) => ({ 'Audit Ref': 'R' + i })), ts: new Date().toISOString(), rowCount: n, fromCache: false });

console.log('Test 1 - opening the dashboard after an audit was saved reads the audits again');
{
  const a = env({ loaded: true, stale: true }); a.ctx.openDashboard();
  check('a stale, loaded dashboard is refreshed (the fresh read, not the cached one)', a.calls.indexOf('getDashboardDataFresh') !== -1);
  check('and it is no longer stale', a.sb._dbStale === false);
  const b = env({ loaded: true, stale: false }); b.ctx.openDashboard();
  check('a dashboard that is up to date is left alone', b.calls.length === 0, JSON.stringify(b.calls));
  const c = env({ loaded: false }); c.ctx.openDashboard();
  check('a dashboard that was never loaded is loaded', c.calls.indexOf('getDashboardData') !== -1);
}

console.log('\nTest 2 - a failed read is shown as one and is not saved');
{
  const a = env({ loaded: false });
  a.ctx._refreshAllInBackground();
  a.release('getDashboardData', { rows: [], error: 'Exception: Service Spreadsheets timed out' });
  check('nothing was saved in the browser', a.saved.c === undefined);
  check('the dashboard was not rebuilt from nothing', a.handled.length === 0);
  check('the person is told, in the status line', /could not be loaded/.test(a.status.textContent), a.status.textContent);
  const b = env({ loaded: true });
  b.ctx._refreshAllInBackground(); b.release('getDashboardData', { rows: [], error: 'x' });
  check('a background failure does not wipe a dashboard that is already showing', b.handled.length === 0 && b.saved.c === undefined && b.status.textContent === '');
  const f = env({ loaded: true });
  f.ctx.dbForceRefresh(); f.release('getDashboardDataFresh', { rows: [], error: 'x' });
  check('a failed Refresh says so and keeps what is on screen', f.alerts.length === 1 && f.handled.length === 0 && f.saved.c === undefined, JSON.stringify(f.alerts));
  const p = env({ loaded: false });
  p.ctx._fetchAllParallel(function () {});
  p.release('getDashboardData', { rows: [], error: 'x' }); p.release('getRosterAll', []); p.release('getAuditLogData', []);
  check('the first load does the same', p.handled.length === 0 && p.saved.c === undefined && /could not be loaded/.test(p.status.textContent));
}

console.log('\nTest 3 - an older reply cannot replace a newer one');
{
  const e = env({ loaded: true });
  e.ctx._refreshAllInBackground();                       // the background load starts (older)
  e.ctx.dbForceRefresh();                                // the person presses Refresh (newer)
  const fresh = ROWS(5), old = ROWS(3);
  e.release('getDashboardDataFresh', fresh);             // the fresh reply comes first
  e.release('getDashboardData', old);                    // the older reply arrives late
  check('the dashboard was built once, from the fresh rows', e.handled.length === 1 && e.handled[0] === fresh);
  check('the saved copy is the fresh one, not overwritten by the old one', e.saved.c === fresh, e.saved.c && e.saved.c.rowCount);
  const g = env({ loaded: true });
  g.ctx.dbForceRefresh(); g.ctx.dbForceRefresh();
  g.release('getDashboardDataFresh', ROWS(1));           // first Refresh answers after the second was pressed
  check('an earlier Refresh that is overtaken by a later one is ignored', g.handled.length === 0);
  const h = env({ loaded: false });
  h.ctx._fetchAllParallel(function () {});
  h.ctx.dbForceRefresh();
  h.release('getDashboardData', ROWS(2)); h.release('getRosterAll', []); h.release('getAuditLogData', []);
  check('a first load overtaken by a Refresh is ignored too', h.handled.length === 0);
}

console.log('\nTest 4 - a saved copy with no rows is not used');
{
  const e = env({ loaded: false, cached: { rows: [], rowCount: 0 } });
  e.ctx.loadDashboardData();
  check('an empty saved copy (a failed read from before) goes to the server instead of being shown', e.calls.indexOf('getDashboardData') !== -1 && e.handled.length === 0, JSON.stringify(e.calls));
  const g = env({ loaded: false, cached: ROWS(4) });
  g.ctx.loadDashboardData();
  check('a good saved copy is still shown at once', g.handled.length === 1 && g.handled[0].rowCount === 4);
}

console.log(check.state.failures ? '\nFAILED' : '\nALL TESTS PASSED');
process.exit(check.state.failures ? 1 : 0);
