/**
 * An agent's evaluation must be emailed to the person the SAP ID identifies,
 * never to someone who merely shares their name.
 *
 * buildAuditRecipients_ resolved the tenured agent's address by NAME first
 * (lookupAgentEmail_ -> resolveEmail_) and only fell back to the address the SAP
 * lookup had shown the analyst. _getAgentEmailMap built that name map with "last
 * row wins", so two roster agents with the same name meant one of them silently
 * received the other's evaluation.
 *
 * Contract now:
 *   1. the roster row for the SAP ID (exact),
 *   2. the address the SAP lookup showed the analyst,
 *   3. by name -- but only when exactly one person has that name.
 * A name shared by people with different addresses resolves to nobody. Sending no
 * email is recoverable; sending it to the wrong person is not.
 *
 * Usage: node tests/audit-recipient-test.js
 */
const vm = require('vm');
const { read, extractFunction, makeCheck } = require('./lib/gas-fakes');

const code = read('Code.gs');
const check = makeCheck();

const SRC = [
  extractFunction(code, 'buildAuditRecipients_'),
  extractFunction(code, '_cleanEmail_'),
  extractFunction(code, 'resolveLeaderEmails'),
  extractFunction(code, '_agentEmailForSap_'),
  extractFunction(code, 'lookupAgentEmail_'),
  extractFunction(code, 'resolveEmail_'),
  extractFunction(code, '_getAgentEmailMap'),
].join('\n');

// `extra` is visible to the code under test from the start. `override` replaces
// functions that SRC itself declares (lookupAgentEmail_, resolveEmail_); it must be
// applied AFTER SRC loads, or the real declaration silently wins over the stub.
function sandbox(extra, override) {
  const logs = [];
  const ctx = vm.createContext(Object.assign({
    Logger: { log: m => logs.push(String(m)) }, Session: { getActiveUser: () => ({ getEmail: () => 'analyst@telus.com' }) }, _hourlyTake_: () => true, JSON, Error, Array, String, Object,
    ROSTER_COL_SAP_ID: 0, QA_ROLE: 'QA',
    getTraineeInfo_: () => null, getTrainerInfo_: () => null, lookupSapId_: () => '',
    getRecipientsFromRoster_: () => [],
  }, extra));
  vm.runInContext('var _agentEmailMapInMemory = null;' + SRC, ctx);
  Object.assign(ctx, override || {});
  ctx.__logs = logs;
  return ctx;
}

// A roster sheet backed by rows: [agent name, email].
function rosterEnv(rows) {
  const data = [['Agent_Name', 'Team Member Email']].concat(rows);
  let opens = 0;
  return {
    opens: () => opens,
    env: {
      CacheService: { getScriptCache: () => ({ get: () => null, put() {}, remove() {} }) },
      openSheetWithRetry: () => {
        opens++;
        return { getSheetByName: n => (n === 'roster' || n === 'Roster' ? { getDataRange: () => ({ getValues: () => data }) } : null) };
      },
      ROSTER_SHEET_ID: 'x', _getGlobalRosterData: () => ({ header: [], rows: [] }),
    },
  };
}

console.log('\nTest 1 — the roster row for the SAP ID wins over a name match');
{
  const ctx = sandbox({ _findRosterRow_: () => ({ row: [], email: 'sap-person@telus.com' }) },
    { lookupAgentEmail_: n => (n === 'Maria Cruz' ? 'namesake@telus.com' : ''),
      resolveEmail_:     n => (n === 'Maria Cruz' ? 'namesake@telus.com' : '') });
  const r = ctx.buildAuditRecipients_({ participant: 'Maria Cruz', sapId: '1234567', agentEmail: '' });
  check('SAP-keyed address is used', r.indexOf('sap-person@telus.com') !== -1, JSON.stringify(r));
  check('namesake is NOT emailed', r.indexOf('namesake@telus.com') === -1, JSON.stringify(r));
}

console.log('\nTest 2 — no address on the SAP row: use the one the analyst was shown');
{
  const ctx = sandbox({ _findRosterRow_: () => ({ row: [], email: '' }) },
    { lookupAgentEmail_: () => '', resolveEmail_: () => '' });
  const r = ctx.buildAuditRecipients_({ participant: 'Maria Cruz', sapId: '1234567', agentEmail: 'shown@telus.com' });
  check('form address used', r.indexOf('shown@telus.com') !== -1, JSON.stringify(r));
}

console.log('\nTest 3 — shared name, no SAP ID, no address: nobody is emailed');
{
  const ctx = sandbox({ _findRosterRow_: () => null }, { lookupAgentEmail_: () => '', resolveEmail_: () => '' });
  const r = ctx.buildAuditRecipients_({ participant: 'Maria Cruz', sapId: '', agentEmail: '' });
  check('no agent address', r.length === 0, JSON.stringify(r));
}

console.log('\nTest 4 — a unique name still resolves when there is no SAP ID');
{
  const ctx = sandbox({ _findRosterRow_: () => null }, { lookupAgentEmail_: () => 'jose@telus.com', resolveEmail_: () => '' });
  const r = ctx.buildAuditRecipients_({ participant: 'Jose Reyes', sapId: '', agentEmail: '' });
  check('name address used', r.indexOf('jose@telus.com') !== -1, JSON.stringify(r));
}

console.log('\nTest 5 — the name map marks a shared name as ambiguous instead of last-row-wins');
{
  const { env, opens } = rosterEnv([
    ['Maria Cruz', 'maria.one@telus.com'],
    ['Maria Cruz', 'maria.two@telus.com'],
    ['Jose Reyes', 'jose@telus.com'],
    ['Ana Lim', 'ana@telus.com'],
    ['Ana Lim', 'ANA@telus.com'],   // same person listed twice, not ambiguous
  ]);
  const ctx = sandbox(env);
  check('shared name resolves to nobody (lookupAgentEmail_)', ctx.lookupAgentEmail_('Maria Cruz') === '', ctx.lookupAgentEmail_('Maria Cruz'));
  check('unique name resolves', ctx.lookupAgentEmail_('Jose Reyes') === 'jose@telus.com', ctx.lookupAgentEmail_('Jose Reyes'));
  check('same address listed twice is not ambiguous', ctx.lookupAgentEmail_('Ana Lim').toLowerCase() === 'ana@telus.com', ctx.lookupAgentEmail_('Ana Lim'));
  const before = opens();
  check('resolveEmail_ also refuses a shared name', ctx.resolveEmail_('Maria Cruz') === '', ctx.resolveEmail_('Maria Cruz'));
  check('...without falling through to a first-match sheet scan', opens() === before, 'extra opens: ' + (opens() - before));
}

console.log('\nTest 6 — rolesOut says who was found and who was not (so a partial send is not reported as complete)');
{
  const ctx = sandbox({ _findRosterRow_: () => ({ row: [], email: 'sap-person@telus.com' }) },
    { lookupAgentEmail_: () => '', resolveEmail_: n => (n === 'Jordan Pierce' ? 'jordan@telus.com' : '') });
  const roles = [];
  const r = ctx.buildAuditRecipients_({ participant: 'Maria Cruz', sapId: '1234567', teamLeader: 'Avery Collins', opsManager: 'Jordan Pierce', observerName: 'Analyst One', observerEmail: 'analyst@telus.com' }, roles);
  const by = n => roles.find(x => x.role === n);
  check('the address list is unchanged by asking for roles', r.join() === 'sap-person@telus.com,jordan@telus.com,analyst@telus.com', r.join());
  check('the team member is found', by('Team member').email === 'sap-person@telus.com' && by('Team member').expected === true);
  check('a team leader the form names but the roster cannot find is expected and has no address', by('Team leader').expected === true && by('Team leader').email === '');
  check('the ops manager is found', by('Ops manager').email === 'jordan@telus.com');
  check('the QA observer is found', by('QA').email === 'analyst@telus.com');
  const none = [];
  ctx.buildAuditRecipients_({ participant: 'Maria Cruz', sapId: '1234567', teamLeader: '', opsManager: '', observerName: '', observerEmail: '' }, none);
  check('a leader the form does not name, and no observer, are not expected', !none.find(x => x.role === 'Team leader').expected && !none.find(x => x.role === 'Ops manager').expected && !none.find(x => x.role === 'QA').expected);
  check('without rolesOut nothing changes', Array.isArray(ctx.buildAuditRecipients_({ participant: 'Maria Cruz', sapId: '1234567' })));
}

console.log('\nTest 7 — the three addresses typed on the form win over every roster lookup');
{
  const ctx = sandbox({ _findRosterRow_: () => ({ row: [], email: 'roster-agent@telus.com' }) },
    { lookupAgentEmail_: () => 'name-agent@telus.com', resolveEmail_: () => 'roster-leader@telus.com' });
  const roles = [];
  const r = ctx.buildAuditRecipients_({ participant: 'Maria Cruz', sapId: '1234567', teamLeader: 'Avery Collins', opsManager: 'Jordan Pierce',
    agentEmail: 'typed-agent@telus.com', teamLeaderEmail: 'typed-tl@telus.com', opsManagerEmail: 'typed-om@telus.com' }, roles);
  check('typed addresses are used', r.join() === 'typed-agent@telus.com,typed-tl@telus.com,typed-om@telus.com', r.join());
  check('no roster address is added on top', r.indexOf('roster-agent@telus.com') === -1 && r.indexOf('roster-leader@telus.com') === -1);
  const by = n => roles.find(x => x.role === n);
  check('roles show the typed addresses', by('Team member').email === 'typed-agent@telus.com' && by('Team leader').email === 'typed-tl@telus.com' && by('Ops manager').email === 'typed-om@telus.com');
}

console.log('\nTest 8 — a blank or invalid typed address falls back to the roster; a list of addresses is not half-used');
{
  const ctx = sandbox({ _findRosterRow_: () => ({ row: [], email: 'roster-agent@telus.com' }) },
    { lookupAgentEmail_: () => '', resolveEmail_: n => (n === 'Avery Collins' ? 'roster-tl@telus.com' : 'roster-om@telus.com') });
  const r = ctx.buildAuditRecipients_({ participant: 'Maria Cruz', sapId: '1234567', teamLeader: 'Avery Collins', opsManager: 'Jordan Pierce',
    agentEmail: '  ', teamLeaderEmail: 'not an email', opsManagerEmail: 'a@telus.com,b@telus.com' });
  check('fallback to roster for all three', r.join() === 'roster-agent@telus.com,roster-tl@telus.com,roster-om@telus.com', r.join());
}

console.log('\nTest 9 — a typed leader address is expected even when no leader name was typed');
{
  const ctx = sandbox({ _findRosterRow_: () => ({ row: [], email: 'a@telus.com' }) }, { lookupAgentEmail_: () => '', resolveEmail_: () => '' });
  const roles = [];
  ctx.buildAuditRecipients_({ participant: 'Maria Cruz', sapId: '1234567', teamLeader: '', opsManager: '', teamLeaderEmail: 'tl@telus.com' }, roles);
  const by = n => roles.find(x => x.role === n);
  check('team leader is expected and found', by('Team leader').expected === true && by('Team leader').email === 'tl@telus.com');
  check('ops manager is not expected', by('Ops manager').expected === false);
}

console.log('\nTest 10 — a trainee: typed addresses win, trainer lookup is the fallback');
{
  const trainee = { username: 'trainee1', facilitator: 'Fay', agentName: 'T One' };
  const trainer = { trainerEmail: 'trainer@telus.com', supervisorEmail: 'sup@telus.com' };
  const ctx = sandbox({ getTraineeInfo_: () => trainee, getTrainerInfo_: () => trainer }, { lookupAgentEmail_: () => '', resolveEmail_: () => '' });
  const a = ctx.buildAuditRecipients_({ participant: 'T One', sapId: '777', agentEmail: '', teamLeaderEmail: '', opsManagerEmail: '' });
  check('no typed: roster values', a.join() === 'trainee1@telus.com,trainer@telus.com,sup@telus.com', a.join());
  const b = ctx.buildAuditRecipients_({ participant: 'T One', sapId: '777', agentEmail: 'me@telus.com', teamLeaderEmail: 'tl2@telus.com', opsManagerEmail: 'om2@telus.com' });
  check('typed: form values', b.join() === 'me@telus.com,tl2@telus.com,om2@telus.com', b.join());
}

console.log('\nTest 11 — resolveLeaderEmails: fills what the roster knows, blank otherwise, limited per user');
{
  let allow = true;
  const ctx = sandbox({ _findRosterRow_: () => null }, { resolveEmail_: n => ({ 'Avery Collins': 'avery@telus.com', 'Bad Person': 'nope' })[n] || '' });
  ctx._hourlyTake_ = () => allow;
  const r = ctx.resolveLeaderEmails('Avery Collins', 'Unknown Name');
  check('found leader filled, unknown manager blank', r.teamLeaderEmail === 'avery@telus.com' && r.opsManagerEmail === '', JSON.stringify(r));
  const bad = ctx.resolveLeaderEmails('Bad Person', '');
  check('an invalid resolved value is dropped', bad.teamLeaderEmail === '' && bad.opsManagerEmail === '', JSON.stringify(bad));
  const blank = ctx.resolveLeaderEmails('', '');
  check('blank names give blanks', blank.teamLeaderEmail === '' && blank.opsManagerEmail === '');
  allow = false;
  const lim = ctx.resolveLeaderEmails('Avery Collins', '');
  check('over the limit gives blanks', lim.teamLeaderEmail === '', JSON.stringify(lim));
}

console.log(check.state.failures ? '\nFAILED' : '\nALL TESTS PASSED');
process.exit(check.state.failures ? 1 : 0);
