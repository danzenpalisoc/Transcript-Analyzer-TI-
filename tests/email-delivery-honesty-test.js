/**
 * sendAuditEmail must say honestly who got the audit.
 *
 * Before: (1) when only the QA address was found, the audit was marked "Sent" and the page said "emailed successfully", although the
 * team member, the team leader and the ops manager got nothing; (2) a failure to write the status after the mail went out was swallowed,
 * so a delivered audit could stay "Not Sent"; (3) a double click or a retry mailed everyone twice; (4) a quota failure locked the form
 * although nobody was emailed.
 *
 * Runs the real sendAuditEmail, _missingRoles_, buildAuditRecipients_ (roles) and the EmailGuard helpers with fake Google services.
 *
 * Usage: node tests/email-delivery-honesty-test.js
 */
const vm = require('vm');
const { read, extractFunction, makeCheck } = require('./lib/gas-fakes');
const check = makeCheck();
const codeSrc = read('Code.gs');

function makeEnv(o) {
  o = o || {};
  const sent = [], pdf = [], errors = [], logs = [], store = {};
  const who = { email: o.email || 'analyst.one@telus.com' };
  const rows = [{ 'Audit Ref': 'NHA-20261013-0001', 'Observer Name': 'Analyst One', 'Team Member': 'Maria Santos', 'SAP ID': '1234567', 'Interaction ID': 'INT-1', 'Analysis Type': 'Repeats & Transfer Analyzer' }];
  let statusCalls = 0;
  const sandbox = {
    readAuditLog_: () => rows,
    Session: { getActiveUser: () => ({ getEmail: () => who.email }) },
    resolveObserver_: () => ({ name: 'Analyst One', email: who.email }),
    ADMIN_USERNAMES: ['admin1'], ADMIN_DOMAIN: 'telus.com', ADMIN_EMAIL_DOMAINS: ['telus.com', 'telusinternational.com'],
    PropertiesService: { getScriptProperties: () => ({ getProperty: () => null }) },
    CacheService: { getScriptCache: () => ({ get: k => (k in store ? store[k] : null), put: (k, v) => { store[k] = v; }, remove: k => { delete store[k]; } }) },
    getRecipientsFromRoster_: () => [{ email: 'admin@telus.com' }],
    // the real function fills rolesOut; this stub does the same from the scenario
    buildAuditRecipients_: (fd, rolesOut) => { (o.roles || []).forEach(r => rolesOut && rolesOut.push(r)); return (o.roles || []).map(r => r.email).filter(Boolean); },
    buildAgentEmailHTML: () => '<html></html>',
    ScriptApp: { getService: () => ({ getUrl: () => 'https://example.com/exec' }) },
    sendEmailInBatches_: (list) => { if (o.quota) throw new Error('QUOTA_EXCEEDED'); sent.push(list.slice()); },
    extractTextBlock: () => 'Yes',
    updateDashboardPDFLink_: (...a) => { statusCalls++; pdf.push(a); const f = o.statusResults ? o.statusResults[statusCalls - 1] : true; if (f === 'throw') throw new Error('sheet down'); return f; },
    notifyAdmins_: () => {}, updateCachedResult_: () => {},
    Utilities: { base64Encode: s => Buffer.from(String(s)).toString('base64'), sleep: () => {} },
    logSubmissionError_: (fn, fd, e) => errors.push(fn + ': ' + (e && e.message)),
    Logger: { log: m => logs.push(String(m)) },
  };
  sandbox.globalThis = sandbox;
  const ctx = vm.createContext(sandbox);
  vm.runInContext(read('HtmlSanitizer.gs'), ctx);
  vm.runInContext(read('EmailGuard.gs'), ctx);
  vm.runInContext(extractFunction(read('Config.gs'), 'isAdminCaller_'), ctx);
  vm.runInContext(extractFunction(read('Config.gs'), '_hashKey_'), ctx);
  vm.runInContext(extractFunction(codeSrc, '_missingRoles_'), ctx);
  vm.runInContext(extractFunction(codeSrc, 'sendAuditEmail'), ctx);
  return { ctx, sent, pdf, errors, logs, store, who, calls: () => statusCalls };
}
const FORM = o => Object.assign({ auditRef: 'NHA-20261013-0001', participant: 'Maria Santos', sapId: '1234567', interactionId: 'INT-1', analysisType: 'repeats',
  emailMode: 'live', teamLeader: 'Avery Collins', opsManager: 'Jordan Pierce', observerName: 'Analyst One' }, o || {});
const send = (e, f) => e.ctx.sendAuditEmail(f || FORM(), '<div class="report-wrap">report</div>');
const ALL = [{ role: 'Team member', email: 'maria@telus.com', expected: true }, { role: 'Team leader', email: 'avery@telus.com', expected: true },
             { role: 'Ops manager', email: 'jordan@telus.com', expected: true }, { role: 'QA', email: 'analyst.one@telus.com', expected: true }];
const onlyQA = ALL.map(r => (r.role === 'QA' ? r : Object.assign({}, r, { email: '' })));

console.log('Test 1 - everyone found: Sent, no warning');
{
  const e = makeEnv({ roles: ALL }); const r = send(e);
  check('success, four recipients', r.success === true && r.recipients.length === 4, JSON.stringify(r));
  check('status written as Sent', e.pdf[0][1] === 'Sent');
  check('nothing is reported missing and the form need not stay open', !r.missingRecipients && !r.keepOpen && !r.statusNotSaved);
}

console.log('\nTest 2 - only the QA address found: not a complete send');
{
  const e = makeEnv({ roles: onlyQA }); const r = send(e);
  check('the mail still goes to the one address that was found', r.success === true && r.recipients.join() === 'analyst.one@telus.com');
  check('the missing roles are named', JSON.stringify(r.missingRecipients) === JSON.stringify(['Team member', 'Team leader', 'Ops manager']), JSON.stringify(r.missingRecipients));
  check('the sheet does NOT say Sent (the team member did not get it)', e.pdf[0][1] === 'Partial send', e.pdf[0][1]);
  check('the form stays open so it can be sent again once the address is fixed', r.keepOpen === true);
  const again = send(e);
  check('a second try is not blocked as a duplicate, because the first was not complete', again.success === true && !again.alreadySent);
}

console.log('\nTest 3 - the team member found, the team leader not: Sent, with a warning');
{
  const roles = ALL.map(r => (r.role === 'Team leader' ? Object.assign({}, r, { email: '' }) : r));
  const e = makeEnv({ roles }); const r = send(e);
  check('status Sent, because the team member got it', e.pdf[0][1] === 'Sent');
  check('the team leader is named as not emailed', JSON.stringify(r.missingRecipients) === JSON.stringify(['Team leader']) && !r.keepOpen);
}

console.log('\nTest 4 - a leader the form does not name is not "missing"');
{
  const roles = ALL.map(r => (r.role === 'Ops manager' ? Object.assign({}, r, { email: '', expected: false }) : r));
  const r = send(makeEnv({ roles }), FORM({ opsManager: '' }));
  check('no warning for a role nobody asked for', !r.missingRecipients, JSON.stringify(r.missingRecipients));
}

console.log('\nTest 5 - an address dropped as not a company address counts as missing');
{
  const roles = ALL.map(r => (r.role === 'Team member' ? Object.assign({}, r, { email: 'maria@gapps.example.org' }) : r));
  const e = makeEnv({ roles }); const r = send(e);
  check('the team member is reported missing and the dropped address is listed', JSON.stringify(r.missingRecipients) === JSON.stringify(['Team member']) && r.droppedRecipients.join() === 'maria@gapps.example.org', JSON.stringify(r));
}

console.log('\nTest 6 - a second send of the same audit right away is refused');
{
  const e = makeEnv({ roles: ALL }); send(e);
  const r = send(e);
  check('refused with a plain message and nothing was mailed again', r.success === false && r.alreadySent === true && e.sent.length === 1, JSON.stringify(r));
  const adm = makeEnv({ roles: ALL, email: 'admin1@telus.com' }); send(adm);
  check('an admin can force a resend', send(adm, FORM({ resend: true })).success === true && adm.sent.length === 2);
  const r2 = send(adm);
  check('but not by accident', r2.success === false && r2.alreadySent === true);
  const t = makeEnv({ roles: ALL, email: 'admin1@telus.com' });
  send(t, FORM({ emailMode: 'test' })); send(t, FORM({ emailMode: 'test' }));
  check('test mode is not limited by it, and does not block the real send later', t.sent.length === 2 && send(t).success === true);
  const down = makeEnv({ roles: ALL }); down.ctx.CacheService = { getScriptCache: () => { throw new Error('cache down'); } };
  check('if the cache is down nothing is blocked', send(down).success === true && send(down).success === true);
}

console.log('\nTest 7 - the status could not be written after the mail went out');
{
  const retry = makeEnv({ roles: ALL, statusResults: [false, true] }); const r = send(retry);
  check('it is tried again and then all is well', retry.calls() === 2 && !r.statusNotSaved && r.success === true);
  const fail = makeEnv({ roles: ALL, statusResults: [false, false] }); const f = send(fail);
  check('if it still fails the analyst is told, and the email is still reported as sent', f.success === true && f.statusNotSaved === true && fail.errors.some(x => /statusNotSaved/.test(x)));
  const thr = makeEnv({ roles: ALL, statusResults: ['throw', 'throw'] }); const t = send(thr);
  check('an exception is treated the same way', t.success === true && t.statusNotSaved === true);
  const unk = makeEnv({ roles: ALL, statusResults: [undefined] }); const u = send(unk);
  check('a writer that returns nothing is not treated as a failure', u.success === true && !u.statusNotSaved && unk.calls() === 1);
}

console.log('\nTest 8 - quota: nobody was emailed, so the form stays open');
{
  const e = makeEnv({ roles: ALL, quota: true }); const r = send(e);
  check('success with a warning, and keepOpen', r.success === true && !!r.emailWarning && r.keepOpen === true);
  check('status Quota exceeded', e.pdf[0][1] === 'Quota exceeded');
  check('not counted as emailed, so it can be tried again', send(makeEnv({ roles: ALL })).success === true && !(e.store && Object.keys(e.store).some(k => k.indexOf('em_done_') === 0)));
}

console.log('\n_missingRoles_');
{
  const e = makeEnv({});
  const m = e.ctx._missingRoles_(ALL, ['jordan@telus.com']);
  check('a dropped address makes its role missing', JSON.stringify(m) === JSON.stringify(['Ops manager']), JSON.stringify(m));
  check('no roles, nothing missing', e.ctx._missingRoles_([], []).length === 0 && e.ctx._missingRoles_(null, null).length === 0);
}

console.log(check.state.failures ? '\nFAILED' : '\nALL TESTS PASSED');
process.exit(check.state.failures ? 1 : 0);
