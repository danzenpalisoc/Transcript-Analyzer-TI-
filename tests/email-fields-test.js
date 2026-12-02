/**
 * The Analyzer Form has three email fields: Team Member, Team Leader/Trainer, O.M./Trainer T.L..
 * They are filled from the roster, the analyst can type or correct any of them, and all three are needed to Submit & Send Email.
 *
 * Runs the real page script from index.html in the stub DOM (tests/lib/page-harness.js) with the server reply order under the test's control.
 *
 * Usage: node tests/email-fields-test.js
 */
const fs = require('fs');
const path = require('path');
const { load, makeChecker } = require('./lib/page-harness');
const h = load(process.argv[2]);
const check = makeChecker();
const { ctx, document, reset, field, setField, typeSap, take, pending } = h;

const ROW = { participant: 'Agent A', teamLeader: 'TL A', opsManager: 'OM A', lineOfBusiness: 'LOB', locale: 'X', vtid: 'V',
  agentEmail: 'a@telus.com', teamLeaderEmail: 'tl@telus.com', opsManagerEmail: 'om@telus.com' };
const attr = (id, k) => document.getElementById(id).getAttribute(k);
const status = id => document.getElementById(id + 'Status').textContent;

async function main() {
  console.log('\nTest 1 - a roster row fills all three addresses and marks them as auto-filled');
  reset();
  await typeSap('1111111');
  take('getRosterBySapId').success(ROW);
  check('team member', field('agentEmail') === 'a@telus.com', field('agentEmail'));
  check('team leader/trainer', field('teamLeaderEmail') === 'tl@telus.com', field('teamLeaderEmail'));
  check('operations manager/trainer supervisor', field('opsManagerEmail') === 'om@telus.com', field('opsManagerEmail'));
  check('marked auto', attr('teamLeaderEmail', 'data-auto') === '1');
  check('nothing to look up, so no extra server call', !take('resolveLeaderEmails'));

  console.log('\nTest 2 - the row has the names but not the leaders\' addresses: they are looked up by name');
  reset();
  await typeSap('1111111');
  take('getRosterBySapId').success(Object.assign({}, ROW, { teamLeaderEmail: '', opsManagerEmail: '' }));
  const req = take('resolveLeaderEmails');
  check('a lookup was sent with both names', !!req && req.args[0] === 'TL A' && req.args[1] === 'OM A', req && JSON.stringify(req.args));
  req.success({ teamLeaderEmail: 'tl2@telus.com', opsManagerEmail: '' });
  check('the found address is filled', field('teamLeaderEmail') === 'tl2@telus.com', field('teamLeaderEmail'));
  check('a manager with no address stays blank and says so', field('opsManagerEmail') === '' && /type it/i.test(status('opsManagerEmail')), status('opsManagerEmail'));

  console.log('\nTest 3 - what the analyst types while the lookup is running is never overwritten');
  reset();
  await typeSap('1111111');
  take('getRosterBySapId').success(Object.assign({}, ROW, { teamLeaderEmail: '', opsManagerEmail: '' }));
  const slow = take('resolveLeaderEmails');
  setField('teamLeaderEmail', 'typed@telus.com'); ctx.emailFieldEdited('teamLeaderEmail');
  slow.success({ teamLeaderEmail: 'roster@telus.com', opsManagerEmail: 'om2@telus.com' });
  check('typed address kept', field('teamLeaderEmail') === 'typed@telus.com', field('teamLeaderEmail'));
  check('the other field is still filled', field('opsManagerEmail') === 'om2@telus.com', field('opsManagerEmail'));

  console.log('\nTest 4 - changing the SAP ID clears all three, and a late reply for the old agent is ignored');
  reset();
  await typeSap('1111111');
  take('getRosterBySapId').success(Object.assign({}, ROW, { teamLeaderEmail: '', opsManagerEmail: '' }));
  const late = take('resolveLeaderEmails');
  await typeSap('2222222');
  for (const id of ['agentEmail', 'teamLeaderEmail', 'opsManagerEmail']) check(id + ' cleared at lookup start', field(id) === '', field(id));
  late.success({ teamLeaderEmail: 'old-tl@telus.com', opsManagerEmail: 'old-om@telus.com' });
  check('the old agent\'s leader address did not come back', field('teamLeaderEmail') === '' && field('opsManagerEmail') === '', field('teamLeaderEmail') + '|' + field('opsManagerEmail'));

  console.log('\nTest 5 - an address typed for agent A does not carry to agent B');
  reset();
  await typeSap('1111111');
  take('getRosterBySapId').success(Object.assign({}, ROW, { agentEmail: '' }));
  setField('agentEmail', 'typed-a@telus.com'); ctx.emailFieldEdited('agentEmail');
  await typeSap('2222222');
  take('getRosterBySapId').success(Object.assign({}, ROW, { participant: 'Agent B', agentEmail: '' }));
  check('team member address is B\'s (blank), not A\'s typed one', field('agentEmail') === '', field('agentEmail'));

  console.log('\nTest 6 - a new Team Leader/Trainer name drops the roster\'s address for the old name but keeps a typed one');
  reset();
  await typeSap('1111111');
  take('getRosterBySapId').success(ROW);
  setField('teamLeader', 'Someone Else');
  ctx.leaderNameChanged('teamLeader');
  check('the auto-filled address of the old leader is dropped', field('teamLeaderEmail') === '', field('teamLeaderEmail'));
  const again = take('resolveLeaderEmails');
  check('and looked up again for the new name', !!again && again.args[0] === 'Someone Else', again && JSON.stringify(again.args));
  setField('teamLeaderEmail', 'mine@telus.com'); ctx.emailFieldEdited('teamLeaderEmail');
  setField('teamLeader', 'Third Person');
  ctx.leaderNameChanged('teamLeader');
  check('an address the analyst typed is kept when the name changes', field('teamLeaderEmail') === 'mine@telus.com', field('teamLeaderEmail'));

  console.log('\nTest 7 - all three are required to send, and each problem is shown under its own field');
  reset();
  setField('agentEmail', 'a@telus.com'); setField('teamLeaderEmail', ''); setField('opsManagerEmail', 'bad address');
  const r1 = ctx.checkEmailFieldsForSend();
  check('blocked', r1.ok === false);
  check('the first problem field is named', r1.first === 'teamLeaderEmail', r1.first);
  check('blank says it is required', /required/i.test(status('teamLeaderEmail')), status('teamLeaderEmail'));
  check('invalid says what a valid one looks like', /valid email/i.test(status('opsManagerEmail')), status('opsManagerEmail'));
  check('the good one has no message', status('agentEmail') === '');
  setField('teamLeaderEmail', 'tl@telus.com'); setField('opsManagerEmail', 'om@telus.com');
  const r2 = ctx.checkEmailFieldsForSend();
  check('all three valid: allowed', r2.ok === true && r2.first === null);
  setField('opsManagerEmail', 'a@telus.com, b@telus.com');
  check('a list of addresses is refused', ctx.checkEmailFieldsForSend().ok === false);
  setField('opsManagerEmail', 'a@telus.com,b@telus.com');
  check('a comma list without a space is refused too', ctx.checkEmailFieldsForSend().ok === false);

  console.log('\nTest 8 - the three addresses are sent with the audit and saved in a draft');
  const html = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
  check('Process sends teamLeaderEmail and opsManagerEmail', (html.match(/teamLeaderEmail:\s+document\.getElementById\('teamLeaderEmail'\)\.value\.trim\(\)/g) || []).length >= 2);
  check('the draft stores and restores them', /draft\.teamLeaderEmail/.test(html) && /draft\.opsManagerEmail/.test(html) && /draft\.agentEmail/.test(html));
  check('Submit is gated by checkEmailFieldsForSend', /function handleSubmitEmail\(resend\)\s*\{[\s\S]{0,260}var emailCheck = checkEmailFieldsForSend\(\)/.test(html));
  check('labels renamed', html.indexOf('>Team Leader/Trainer<') !== -1 && html.indexOf('>O.M./Trainer T.L.<') !== -1 && html.indexOf('Operations Manager/Trainer Supervisor') === -1);

  console.log(check.state.failures ? '\nFAILED' : '\nALL TESTS PASSED');
  process.exit(check.state.failures ? 1 : 0);
}
main();
