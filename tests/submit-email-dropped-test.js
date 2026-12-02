/**
 * Submit & Send Email must tell the analyst when an address was NOT emailed.
 *
 * sendAuditEmail drops any address that is not on a company domain (EmailGuard) and returns it as droppedRecipients. The page
 * used to ignore that field, so when the team member's own address was dropped (for example name@gapps.telus.com) the analyst saw
 * "Audit emailed successfully" and nobody knew that person had not received the audit.
 *
 * Runs the real handleSubmitEmail from index.html with a fake page and a fake server reply.
 *
 * Usage: node tests/submit-email-dropped-test.js
 */
const vm = require('vm');
const { read, extractFunction, makeCheck } = require('./lib/gas-fakes');
const check = makeCheck();
const src = extractFunction(read('index.html'), 'handleSubmitEmail');

function run(reply) {
  const shown = { success: '', warning: '', error: '', locked: null };
  const els = {
    teamLeader: { value: 'Jude Ngah' }, opsManager: { value: 'Kim Robert Osian' },
    'btn-submit': { disabled: false }, 'email-overlay': { classList: { add() {}, remove() {} } }
  };
  const sandbox = {
    checkEmailFieldsForSend: () => ({ ok: true, first: null }),
    document: { getElementById: id => els[id] || { value: '', classList: { add() {}, remove() {} } } },
    _lastHTML: '<div></div>', _emailMode: 'live', _cacheBlocked: false, _currentObserver: {}, _currentAuditRef: 'NHA-1',
    getFormData: () => ({ auditRef: 'NHA-1' }), getEffectiveHTML: () => '<div></div>',
    showError: m => { shown.error = m; }, showWarning: m => { shown.warning = m; }, showSuccess: m => { shown.success = m; },
    lockFormAfterSubmit: ref => { shown.locked = ref; }, console, _dbStale: false,
    google: { script: { run: {
      withSuccessHandler(ok) { this._ok = ok; return this; },
      withFailureHandler() { return this; },
      sendAuditEmail() { this._ok(reply); }
    } } }
  };
  vm.createContext(sandbox);
  vm.runInContext(src + '\nhandleSubmitEmail();', sandbox);
  shown.stale = sandbox._dbStale;
  return shown;
}

console.log('Test 1 - a dropped address is shown to the analyst');
const a = run({ success: true, recipients: ['tl@telus.com', 'qa@telus.com'], auditRef: 'NHA-1', droppedRecipients: ['jeimi.perez@gapps.telus.com'] });
check('the success line still names who was emailed', /tl@telus.com, qa@telus.com/.test(a.success));
check('a warning names the address that was NOT emailed', /NOT emailed/.test(a.warning) && a.warning.indexOf('jeimi.perez@gapps.telus.com') !== -1);
check('the warning says the person did not receive the audit', /did not receive this audit/.test(a.warning));
check('the form still locks', a.locked === 'NHA-1');

console.log('\nTest 2 - nothing dropped: no warning');
const b = run({ success: true, recipients: ['a@telus.com'], auditRef: 'NHA-1' });
check('no warning', b.warning === '');
check('the success line is shown', /a@telus.com/.test(b.success));

console.log('\nTest 3 - a quota warning and a dropped address are both shown');
const c = run({ success: true, emailWarning: 'Audit saved. Email could not be sent.', recipients: [], auditRef: 'NHA-1', droppedRecipients: ['x@gmail.com'] });
check('the one warning carries both messages', /Email could not be sent/.test(c.warning) && c.warning.indexOf('x@gmail.com') !== -1);
check('nobody was emailed, so the form is NOT locked and the analyst can try again', c.locked === null);

console.log('\nTest 4 - a failed send is still an error');
const d = run({ success: false, error: 'boom' });
check('error shown, no lock', /boom/.test(d.error) && d.locked === null);

console.log('\nTest 5 - the same audit was just emailed: say so, lock, no error');
const e5 = run({ success: false, alreadySent: true, auditRef: 'NHA-9', error: 'This audit was already emailed a moment ago, so nothing was sent again.' });
check('a warning, not an error', /already emailed a moment ago/.test(e5.warning) && e5.error === '');
check('the form locks, because the audit did go out', e5.locked === 'NHA-9');

console.log('\nTest 6 - the team member was not emailed: keep the form open and say who');
const e6 = run({ success: true, recipients: ['qa@telus.com'], auditRef: 'NHA-1', missingRecipients: ['Team member', 'Team leader'], keepOpen: true });
check('the warning names who did not get it', /NOT emailed/.test(e6.warning) && /Team member, Team leader/.test(e6.warning));
check('it says the form is still open and how to resend', /still open/.test(e6.warning) && /Submit & Send Email again/.test(e6.warning));
check('the form is NOT locked', e6.locked === null);
check('the address that did get it is still shown', /qa@telus.com/.test(e6.success));

console.log('\nTest 7 - only the team leader missing: the team member got it, so lock, with a warning');
const e7 = run({ success: true, recipients: ['maria@telus.com', 'qa@telus.com'], auditRef: 'NHA-1', missingRecipients: ['Team leader'] });
check('locked, success line, and a warning naming the team leader', e7.locked === 'NHA-1' && /maria@telus.com/.test(e7.success) && /Team leader/.test(e7.warning));

console.log('\nTest 8 - the email went out but the Audit Log could not be updated');
const e8 = run({ success: true, recipients: ['maria@telus.com'], auditRef: 'NHA-1', statusNotSaved: true });
check('the analyst is told not to send it again', /Do not send it again/.test(e8.warning) && e8.locked === 'NHA-1');

console.log('\nTest 9 - the success line shows a real check mark, not the typed entity');
check('no &#10003; text', e7.success.indexOf('&#') === -1 && e7.success.indexOf('✓') === 0, JSON.stringify(e7.success.slice(0, 12)));

console.log('\nTest 10 - the dashboard is told the audits changed');
{
  const probe = run({ success: true, recipients: ['maria@telus.com'], auditRef: 'NHA-1' });
  check('a successful send marks the dashboard stale, so Overview reads the audits again', probe.stale === true);
}

console.log(check.state.failures ? '\nFAILED' : '\nALL TESTS PASSED');
process.exit(check.state.failures ? 1 : 0);
