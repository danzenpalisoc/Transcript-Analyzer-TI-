/**
 * The survey on the evaluation page (EvalView) must save what the team member typed, and say so only when it did.
 *
 * Before: submitSurvey() showed "Thank you! Your feedback has been recorded." and disabled the button, and never called the server,
 * so every rating and comment was lost.
 *
 * Runs the real saveEvalSurvey (Code.gs) with a fake sheet, and the real submitSurvey (EvalView.html) with a fake page and server.
 *
 * Usage: node tests/eval-survey-test.js
 */
const vm = require('vm');
const { read, extractFunction, makeCheck, FakeSheet } = require('./lib/gas-fakes');
const check = makeCheck();

// ---------- server ----------
function serverEnv(o) {
  o = o || {};
  const sheet = new FakeSheet([], []);
  let lockTaken = 0;
  const sandbox = {
    Logger: { log() {} },
    EVAL_SURVEY_SHEET: 'Eval_Survey', EVAL_SURVEY_HEADERS: ['Submitted At', 'Audit Ref', 'Rating (1-5)', 'Experience Type', 'Comments', 'Respondent'],
    EVAL_SURVEY_TYPES: ['', 'Coaching Session', 'Side-by-Side Monitoring', 'Remote Monitoring', 'Calibration', 'Self-Review'],
    AUDIT_SAVE_LOCK_WAIT_MS: 1000,
    Session: { getActiveUser: () => ({ getEmail: () => (o.email === undefined ? 'maria@telus.com' : o.email) }), getScriptTimeZone: () => 'America/Toronto' },
    Utilities: { formatDate: () => '12/1/2026 09:00:00' },
    readAuditLog_: () => (o.rows || [{ 'Audit Ref': 'NHA-1' }]),
    getOrCreateSpreadsheet: () => ({}), getOrCreateSheet: () => sheet,
    ensureHeaders: (s, h) => { if (s.getLastRow() === 0) s.appendRow(h); },
    _withSheetLock_: (ms, fn) => { if (o.busy) return { locked: false }; lockTaken++; return { locked: true, value: fn() }; },
    _oneLine_: (v, max) => { const s = String(v == null ? '' : v).replace(/[\u0000-\u001F\u007F]+/g, ' ').replace(/\s+/g, ' ').trim(); return max && s.length > max ? s.substring(0, max).trim() : s; },
    _surveyRateTake_: () => !o.limited,
  };
  const ctx = vm.createContext(sandbox);
  vm.runInContext(extractFunction(read('Code.gs'), 'saveEvalSurvey'), ctx);
  return { ctx, sheet, locks: () => lockTaken };
}
const rows = e => e.sheet.grid.slice(1);

console.log('Test 1 - a rating is saved');
{
  const e = serverEnv(); const r = e.ctx.saveEvalSurvey('NHA-1', 4, 'Coaching Session', 'Very helpful, thank you.');
  check('success', r.success === true, JSON.stringify(r));
  check('one row below the header, with the ref, rating, type, comment and who answered', rows(e).length === 1 && JSON.stringify(rows(e)[0]) === JSON.stringify(['12/1/2026 09:00:00', 'NHA-1', 4, 'Coaching Session', 'Very helpful, thank you.', 'maria@telus.com']), JSON.stringify(rows(e)));
  check('the write was done under the script lock', e.locks() === 1);
  e.ctx.saveEvalSurvey('NHA-1', 5, '', '');
  check('pressing it again adds a second row (a person may change their mind)', rows(e).length === 2);
}

console.log('\nTest 2 - what is refused');
{
  const e = serverEnv();
  check('no rating', e.ctx.saveEvalSurvey('NHA-1', 0, '', '').success === false && rows(e).length === 0);
  check('a rating outside 1 to 5', e.ctx.saveEvalSurvey('NHA-1', 9, '', '').success === false && e.ctx.saveEvalSurvey('NHA-1', 'abc', '', '').success === false);
  check('no audit reference', e.ctx.saveEvalSurvey('', 3, '', '').success === false);
  const r = e.ctx.saveEvalSurvey('NHA-NOPE', 3, '', '');
  check('an audit that does not exist', r.success === false && /not found/.test(r.error) && rows(e).length === 0);
  check('too many in an hour', serverEnv({ limited: true }).ctx.saveEvalSurvey('NHA-1', 3, '', '').success === false);
  const b = serverEnv({ busy: true }).ctx.saveEvalSurvey('NHA-1', 3, '', '');
  check('a busy spreadsheet is said plainly, and nothing is claimed saved', b.success === false && /busy/.test(b.error));
}

console.log('\nTest 3 - what is typed cannot do harm');
{
  const e = serverEnv({ email: '=HYPERLINK("http://evil")@telus.com' });
  e.ctx.saveEvalSurvey('NHA-1', 3, 'Not a real type', '=IMPORTXML("http://evil","//a")');
  const r = rows(e)[0];
  // the fake sheet works like Sheets: a leading ' makes the cell text (the ' itself is not kept), and a bare = would become a formula (#ERROR! here)
  check('a comment that starts with = is stored as text, not run as a formula', r[4] === '=IMPORTXML("http://evil","//a")', r[4]);
  check('an address that starts with = is stored as text too', r[5] === '=hyperlink("http://evil")@telus.com', r[5]);
  check('a type that is not one of the choices is dropped', r[3] === '');
  const long = serverEnv(); long.ctx.saveEvalSurvey('NHA-1', 3, '', 'x'.repeat(5000));
  check('a very long comment is cut at 1000 characters', rows(long)[0][4].length === 1000);
  const ctl = serverEnv(); ctl.ctx.saveEvalSurvey('NHA-1', 3, '', 'a\u0000b\u0007c');
  check('control characters are removed', rows(ctl)[0][4] === 'a b c', JSON.stringify(rows(ctl)[0][4]));
  const noMail = serverEnv({ email: '' }); noMail.ctx.saveEvalSurvey('NHA-1', 3, '', '');
  check('a caller whose address cannot be read still saves, with a blank respondent', rows(noMail).length === 1 && rows(noMail)[0][5] === '');
}

// ---------- page ----------
function pageEnv(reply, o) {
  o = o || {};
  const els = {
    'ev-exp-type': { value: 'Calibration' }, 'ev-comments': { value: ' good session ' },
    'ev-survey-ok': { style: { display: 'none' } }, 'ev-survey-err': { style: { display: 'none' }, textContent: '' },
  };
  const btn = { disabled: false };
  const calls = [], alerts = [];
  const sandbox = {
    _auditRef: 'NHA-1', _starVal: o.stars === undefined ? 4 : o.stars,
    document: { getElementById: id => els[id], querySelector: () => btn },
    alert: m => alerts.push(m),
    google: { script: { run: (function make(ok, fail) {
      return new Proxy({}, { get(_, name) {
        if (name === 'withSuccessHandler') return f => make(f, fail);
        if (name === 'withFailureHandler') return f => make(ok, f);
        return function () { calls.push({ name, args: Array.from(arguments) }); if (reply === 'fail') fail(new Error('x')); else ok(reply); };
      } });
    })(null, null) } },
  };
  const ctx = vm.createContext(sandbox);
  vm.runInContext(extractFunction(read('EvalView.html'), 'submitSurvey'), ctx);
  ctx.submitSurvey();
  return { els, btn, calls, alerts };
}

console.log('\nTest 4 - the page');
{
  const a = pageEnv({ success: true });
  check('it calls the server with the ref, the stars, the type and the trimmed comment', a.calls.length === 1 && a.calls[0].name === 'saveEvalSurvey' && JSON.stringify(a.calls[0].args) === JSON.stringify(['NHA-1', 4, 'Calibration', 'good session']), JSON.stringify(a.calls));
  check('"Thank you" is shown after the server said it was saved, and the button stays off', a.els['ev-survey-ok'].style.display === 'block' && a.btn.disabled === true);
  const b = pageEnv({ success: false, error: 'The spreadsheet is busy right now.' });
  check('when it was not saved there is no "Thank you", the reason is shown and the button works again', b.els['ev-survey-ok'].style.display === 'none' && /busy/.test(b.els['ev-survey-err'].textContent) && b.btn.disabled === false);
  const c = pageEnv('fail');
  check('when the call itself fails the person can try again', c.els['ev-survey-ok'].style.display === 'none' && c.btn.disabled === false && /could not be saved/.test(c.els['ev-survey-err'].textContent));
  const d = pageEnv({ success: true }, { stars: 0 });
  check('no rating: asked for one, nothing sent', d.calls.length === 0 && d.alerts.length === 1);
}

console.log(check.state.failures ? '\nFAILED' : '\nALL TESTS PASSED');
process.exit(check.state.failures ? 1 : 0);
