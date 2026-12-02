/**
 * Who may email a cached audit, and what the analyst is told.
 *
 * The result cache is shared: Process Script on a call somebody else already audited returns THEIR saved results. Only that
 * analyst or an admin may email it. This covers:
 *   - ownership is decided by the observer's saved EMAIL when the row has one (a Users-sheet rename cannot lock the owner out;
 *     a namesake cannot get in), and by the NAME for older rows that have none
 *   - the cache-hit reply says who saved it, when, and whether the caller may email it (cachedAuditAccess_)
 *   - a new audit row stores the observer's email, and an existing sheet gets the header first (ensureTrailingHeader_)
 *   - the page warns right after Process, shows the real observer, turns Submit off, and offers an admin "Send again"
 *
 * Usage: node tests/cache-access-test.js
 */
const vm = require('vm');
const path = require('path');
const { read, extractFunction, FakeSheet, makeCheck } = require('./lib/gas-fakes');
const { load } = require('./lib/page-harness');
const check = makeCheck();

// ── Server side ────────────────────────────────────────────────────────────────
function serverCtx(over) {
  const sandbox = Object.assign({
    Logger: { log() {} },
    PropertiesService: { getScriptProperties: () => ({ getProperty: () => null }) },
    Utilities: { formatDate: (d, tz, f) => 'FORMATTED ' + d.getUTCFullYear() },
    Session: { getActiveUser: () => ({ getEmail: () => 'me@telus.com' }), getScriptTimeZone: () => 'UTC' },
  }, over || {});
  sandbox.globalThis = sandbox;
  const ctx = vm.createContext(sandbox);
  vm.runInContext(read('Config.gs'), ctx);
  vm.runInContext(read('EmailGuard.gs'), ctx);
  vm.runInContext(read('SheetService.gs'), ctx);
  const code = read('Code.gs');
  ['sessionEmail_', 'cachedAuditAccess_'].forEach(n => vm.runInContext(extractFunction(code, n), ctx));
  return ctx;
}

console.log('\nTest 1 - ownership by saved email, name only for old rows');
{
  const c = serverCtx();
  const row = { 'Observer Name': 'Gaurav Sharma', 'Observer Email': 'gaurav@telus.com' };
  check('the saved email matches: owner, even if the Users-sheet name is now different',
    c._callerOwnsAudit_(row, { name: 'Gaurav S.' }, 'Gaurav@Telus.com') === true);
  check('a namesake with a different email is NOT the owner',
    c._callerOwnsAudit_(row, { name: 'Gaurav Sharma' }, 'other@telus.com') === false);
  check('an old row with no email still matches by name',
    c._callerOwnsAudit_({ 'Observer Name': 'Gaurav Sharma' }, { name: 'Gaurav Sharma' }, 'gaurav@telus.com') === true);
  check('an old row does not match a different name',
    c._callerOwnsAudit_({ 'Observer Name': 'Gaurav Sharma' }, { name: 'Someone' }, 'someone@telus.com') === false);
  check('a row with an email and a caller whose email is hidden falls back to the name',
    c._callerOwnsAudit_(row, { name: 'Gaurav Sharma' }, '') === true);
  check('nothing to compare: refused', c._callerOwnsAudit_({ 'Observer Name': '', 'Observer Email': '' }, { name: '' }, '') === false);
}

console.log('\nTest 2 - the cache-hit reply says whose audit it is and whether the caller may email it');
{
  const rows = [{ 'Audit Ref': 'NHA-1', 'Observer Name': 'Gaurav Sharma', 'Observer Email': 'gaurav@telus.com', 'Submitted At': '2026-12-01T10:00:00Z' }];
  const mk = (email, admin) => {
    const c = serverCtx({ Session: { getActiveUser: () => ({ getEmail: () => email }), getScriptTimeZone: () => 'UTC' } });
    Object.assign(c, { readAuditLog_: () => rows, resolveObserver_: () => ({ name: 'X' }), isAdminCaller_: () => admin });
    return c.cachedAuditAccess_('NHA-1');
  };
  let a = mk('other@telus.com', false);
  check('another analyst: cannot email', a && a.canEmail === false && a.owned === false && a.isAdmin === false, JSON.stringify(a));
  check('it names the saved observer and a readable date', a && a.observerName === 'Gaurav Sharma' && /FORMATTED 2026/.test(a.submittedAt), JSON.stringify(a));
  a = mk('gaurav@telus.com', false);
  check('the owner: can email', a && a.canEmail === true && a.owned === true, JSON.stringify(a));
  a = mk('boss@telus.com', true);
  check('an admin: can email, though not the owner', a && a.canEmail === true && a.owned === false && a.isAdmin === true, JSON.stringify(a));
  const codeSrc = read('Code.gs');
  check('submitTranscript puts the access info and the SAVED observer in the cache-hit reply',
    /var _access = cachedAuditAccess_\(cachedRef\);[\s\S]{0,400}observerName:\s+\(_access && _access\.observerName\)[\s\S]{0,80}access:\s+_access/.test(codeSrc));
  const c = serverCtx();
  Object.assign(c, { readAuditLog_: () => rows.concat(rows), resolveObserver_: () => ({}), isAdminCaller_: () => false });
  check('a reference two audits share: no claim made (sendAuditEmail refuses those itself)', c.cachedAuditAccess_('NHA-1') === null);
  Object.assign(c, { readAuditLog_: () => { throw new Error('boom'); } });
  check('an unreadable log: null, never an exception', c.cachedAuditAccess_('NHA-1') === null);
}

console.log('\nTest 3 - the Audit_Log header for the observer email');
{
  const c = serverCtx();
  const H = c.AUDIT_LOG_HEADERS;
  check('Observer Email is the LAST header', H[H.length - 1] === 'Observer Email', H[H.length - 1]);
  const old = new FakeSheet(H.slice(0, -1), [['r1']]);
  check('an old-layout sheet gets the header', c.ensureTrailingHeader_(old, H) === true && old.grid[0].length === H.length && old.grid[0][H.length - 1] === 'Observer Email');
  check('its data row is untouched', old.grid[1].length === 1 && old.grid[1][0] === 'r1');
  check('running it again changes nothing', c.ensureTrailingHeader_(old, H) === true && old.grid[0].length === H.length);
  const odd = new FakeSheet(H.slice(0, -1).reverse(), []);
  check('a sheet in some other layout is left alone', c.ensureTrailingHeader_(odd, H) === false && odd.grid[0].length === H.length - 1);
  const empty = new FakeSheet([], []); empty.grid = [];
  check('an empty sheet is left to ensureHeaders', c.ensureTrailingHeader_(empty, H) === false);
  const src = read('Code.gs');
  check('a new audit row is written with sessionEmail_() as the last value and the row is trimmed when the header is missing',
    /ensureTrailingHeader_\(logSheet, AUDIT_LOG_HEADERS\)/.test(src) && /sessionEmail_\(\)\s*\/\//.test(src) && /_logRow\.pop\(\)/.test(src));
}

// ── Page ───────────────────────────────────────────────────────────────────────
async function pageTests() {
  const h = load(process.argv[2]);
  const { ctx, document, reset } = h;
  const el = id => document.getElementById(id);

  console.log('\nTest 4 - another analyst\'s cached audit: warned at once, real observer shown, Submit off');
  reset();
  ctx._currentObserver = { name: 'Me', email: 'me@telus.com', isAdmin: false };
  el('observer-display').textContent = 'Me';
  const hit = { success: true, fromCache: true, auditRef: 'NHA-20261201-0049', observerName: 'Gaurav Sharma',
    access: { observerName: 'Gaurav Sharma', submittedAt: 'Dec 1, 2026', owned: false, isAdmin: false, canEmail: false } };
  const msg = ctx._applyCacheAccess(hit);
  check('the message names the observer, the date and the reference', /Gaurav Sharma/.test(msg) && /Dec 1, 2026/.test(msg) && /NHA-20261201-0049/.test(msg), msg);
  check('it says only that analyst or an admin can email it', /only that analyst or an admin/i.test(msg), msg);
  check('Submit is disabled', el('btn-submit').disabled === true);
  check('the observer shown is the saved one, not the current user', el('observer-display').textContent === 'Gaurav Sharma', el('observer-display').textContent);
  el('btn-submit').disabled = false;                      // even if something re-enabled it, the handler refuses
  ctx._lastHTML = '<div>x</div>';                          // everything else is valid, so only the block can stop it
  for (const id of ['agentEmail', 'teamLeaderEmail', 'opsManagerEmail']) el(id).value = id + '@telus.com';
  document.querySelector = sel => (/analysisType/.test(sel) ? { value: 'repeats' } : null);
  const before = h.pending.length;
  ctx.handleSubmitEmail();
  check('Submit does nothing while blocked (no server call)', h.pending.length === before);
  ctx._resetCacheAccess();
  check('a new Process or Clear All turns Submit back on and restores the observer',
    el('btn-submit').disabled === false && el('observer-display').textContent === 'Me', el('observer-display').textContent);

  console.log('\nTest 5 - the owner and an admin get no warning; an older server reply (no access) gets none either');
  const own = Object.assign({}, hit, { access: Object.assign({}, hit.access, { owned: true, canEmail: true }) });
  check('owner: no message, Submit stays on', ctx._applyCacheAccess(own) === '' && el('btn-submit').disabled === false);
  const adm = Object.assign({}, hit, { access: Object.assign({}, hit.access, { isAdmin: true, canEmail: true }) });
  check('admin: no message', ctx._applyCacheAccess(adm) === '');
  check('no access info: no message', ctx._applyCacheAccess({ success: true, fromCache: true }) === '');
  check('not from the cache: no message', ctx._applyCacheAccess(Object.assign({}, hit, { fromCache: false })) === '');

  console.log('\nTest 6 - admin resend');
  const html = require('fs').readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
  check('the button exists and starts hidden', /id="btn-resend"[^>]*display:none/.test(html));
  check('it sends resend:true and the plain Submit sends false',
    /formData\.resend = resend === true/.test(html) && /onclick="handleSubmitEmail\(\)"/.test(html));
  const alreadySent = (admin) => {
    reset();
    ctx._currentObserver = { name: 'Boss', email: 'boss@telus.com', isAdmin: admin };
    ctx._cacheBlocked = false;
    ctx._lastHTML = '<div>x</div>';
    for (const id of ['agentEmail', 'teamLeaderEmail', 'opsManagerEmail']) el(id).value = id + '@telus.com';
    document.querySelector = sel => (/analysisType/.test(sel) ? { value: 'repeats' } : null);
    try { ctx.handleSubmitEmail(); } catch (e) { return { err: String(e) }; }
    const call = h.pending.filter(p => p.method === 'sendAuditEmail').pop();
    return { call };
  };
  let r = alreadySent(true);
  if (r.err || !r.call) {
    check('could not drive handleSubmitEmail in the stub page: ' + (r.err || 'no sendAuditEmail call'), false);
  } else {
    check('a plain submit sends resend:false', r.call.args[0].resend === false, JSON.stringify(r.call.args[0].resend));
    r.call.success({ success: false, alreadySent: true, auditRef: 'NHA-1', error: 'This audit was already emailed a moment ago.' });
    check('an admin gets the Send again button and the form stays open', el('btn-resend').style.display === '' && el('btn-submit').style.display !== 'none', JSON.stringify(el('btn-resend').style));
    ctx.handleResend();
    const again = h.pending.filter(p => p.method === 'sendAuditEmail').pop();
    check('Send again calls the server with resend:true', again && again.args[0].resend === true, again && JSON.stringify(again.args[0].resend));
    r = alreadySent(false);
    r.call.success({ success: false, alreadySent: true, auditRef: 'NHA-1', error: 'This audit was already emailed a moment ago.' });
    check('a non-admin gets no button (the form locks as before)', el('btn-resend').style.display === 'none', JSON.stringify(el('btn-resend').style));
  }

  console.log(check.state.failures ? '\n' + check.state.failures + ' CHECK(S) FAILED' : '\nALL TESTS PASSED');
  process.exit(check.state.failures ? 1 : 0);
}
pageTests();
