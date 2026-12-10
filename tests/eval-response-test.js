/**
 * Acknowledge / Dispute on the evaluation page (EvalView).
 *
 * The audited team member answers once; the analyst who saved the audit gets a receipt email.
 * Runs the real getEvalResponseState / saveEvalResponse / buildEvalReceiptHTML_ (Code.gs) with a fake sheet and mailer,
 * and the real page functions (EvalView.html) with a fake page and server.
 *
 * Usage: node tests/eval-response-test.js
 */
const vm = require('vm');
const { read, extractFunction, makeCheck, FakeSheet } = require('./lib/gas-fakes');
const check = makeCheck();
const HEADERS = ['Responded At', 'Audit Ref', 'Response', 'Dispute Reason', 'Responder', 'Observer Email', 'Receipt Email'];
const AUDIT = { 'Audit Ref': 'NHA-1', 'Team Member': 'Agent One', 'SAP ID': '1234', 'Interaction ID': 'INT-9', 'Observer Name': 'Ana Analyst',
  'Agent Email': 'agent.one@telus.com', 'Observer Email': 'ana.analyst@telus.com' };

function serverEnv(o) {
  o = o || {};
  const sheet = new FakeSheet(HEADERS, o.existing || []);
  const mails = [];
  let created = false;
  const code = read('Code.gs');
  const sandbox = {
    Logger: { log() {} },
    EVAL_RESPONSE_SHEET: 'Eval_Response', EVAL_RESPONSE_HEADERS: HEADERS, AUDIT_SAVE_LOCK_WAIT_MS: 1000,
    Session: { getActiveUser: () => ({ getEmail: () => (o.email === undefined ? 'agent.one@telus.com' : o.email) }), getScriptTimeZone: () => 'America/Toronto' },
    Utilities: { formatDate: () => '12/9/2026 09:00:00' },
    ScriptApp: { getService: () => ({ getUrl: () => 'https://example.test/exec' }) },
    MailApp: { sendEmail: m => { if (o.mailFails) throw new Error('quota'); mails.push(m); } },
    readAuditLog_: () => (o.rows || [AUDIT]),
    getOrCreateSpreadsheet: () => ({ getSheetByName: () => (created || o.existing ? sheet : null) }),
    getOrCreateSheet: () => { created = true; return sheet; },
    ensureHeaders: () => {},
    _withSheetLock_: (ms, fn) => (o.busy ? { locked: false } : { locked: true, value: fn() }),
    _oneLine_: (v, max) => { const s = String(v == null ? '' : v).replace(/[\u0000-\u001F\u007F]+/g, ' ').replace(/\s+/g, ' ').trim(); return max && s.length > max ? s.substring(0, max).trim() : s; },
    isValidAuditRef_: r => typeof r === 'string' && /^[A-Za-z0-9._-]{1,64}$/.test(r),
    _isInternalEmail_: e => /@telus\.com$/i.test(String(e || '')),
    escEmail: s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'),
  };
  const ctx = vm.createContext(sandbox);
  ['_evalCaller_', '_evalAuditRow_', '_evalFindResponse_', 'getEvalResponseState', 'saveEvalResponse', 'buildEvalReceiptHTML_']
    .forEach(n => vm.runInContext(extractFunction(code, n), ctx));
  return { ctx, sheet, mails };
}
const rows = e => e.sheet.grid.slice(1);

console.log('Test 1 - the evaluated team member acknowledges');
{
  const e = serverEnv(); const r = e.ctx.saveEvalResponse('NHA-1', 'acknowledge', '');
  check('success, answered "Acknowledged"', r.success === true && r.response === 'Acknowledged' && r.receipt === 'Sent', JSON.stringify(r));
  check('one row: time, ref, answer, no reason, responder, analyst address, receipt Sent',
    rows(e).length === 1 && JSON.stringify(rows(e)[0]) === JSON.stringify(['12/9/2026 09:00:00', 'NHA-1', 'Acknowledged', '', 'agent.one@telus.com', 'ana.analyst@telus.com', 'Sent']), JSON.stringify(rows(e)));
  check('exactly one receipt, to the analyst only', e.mails.length === 1 && e.mails[0].to === 'ana.analyst@telus.com');
  check('the subject says what was answered, for whom', /^Acknowledged: Agent One/.test(e.mails[0].subject) && /NHA-1/.test(e.mails[0].subject), e.mails[0].subject);
  check('the email links to the evaluation', /page=eval&amp;ref=NHA-1|page=eval&ref=NHA-1/.test(e.mails[0].htmlBody));
}

console.log('\nTest 2 - the team member disputes');
{
  const e = serverEnv(); const r = e.ctx.saveEvalResponse('NHA-1', 'dispute', '  I never said that on the call.  ');
  check('success, answered "Disputed"', r.success === true && r.response === 'Disputed', JSON.stringify(r));
  check('the trimmed reason is stored', rows(e)[0][3] === 'I never said that on the call.', rows(e)[0][3]);
  check('the reason is in the receipt', /I never said that on the call\./.test(e.mails[0].htmlBody) && /Disputed/.test(e.mails[0].subject));
  const none = serverEnv();
  check('a dispute without a reason is refused and nothing is saved or sent', none.ctx.saveEvalResponse('NHA-1', 'dispute', '   ').success === false && rows(none).length === 0 && none.mails.length === 0);
  check('a reason of a few letters is refused', serverEnv().ctx.saveEvalResponse('NHA-1', 'dispute', 'no').success === false);
  const long = serverEnv(); long.ctx.saveEvalResponse('NHA-1', 'dispute', 'x'.repeat(5000));
  check('a very long reason is cut at 1000 characters', rows(long)[0][3].length === 1000);
}

console.log('\nTest 3 - who may answer, and only once');
{
  const other = serverEnv({ email: 'someone.else@telus.com' }); const r = other.ctx.saveEvalResponse('NHA-1', 'acknowledge', '');
  check('someone else (a TL, an admin) cannot answer for the team member', r.success === false && /Only the team member/.test(r.error) && rows(other).length === 0 && other.mails.length === 0, JSON.stringify(r));
  check('the address match ignores capital letters', serverEnv({ email: 'Agent.One@TELUS.com' }).ctx.saveEvalResponse('NHA-1', 'acknowledge', '').success === true);
  check('a caller whose address cannot be read is refused', serverEnv({ email: '' }).ctx.saveEvalResponse('NHA-1', 'acknowledge', '').success === false);
  const noAgent = serverEnv({ rows: [Object.assign({}, AUDIT, { 'Agent Email': '' })] });
  check('an audit with no team member address cannot be answered by anyone', noAgent.ctx.saveEvalResponse('NHA-1', 'acknowledge', '').success === false && rows(noAgent).length === 0);
  check('an audit that does not exist', serverEnv().ctx.saveEvalResponse('NHA-NOPE', 'acknowledge', '').success === false);
  check('a bad reference', serverEnv().ctx.saveEvalResponse('NHA-1"><x', 'acknowledge', '').success === false);
  check('an unknown choice', serverEnv().ctx.saveEvalResponse('NHA-1', 'maybe', '').success === false);
  const e = serverEnv(); e.ctx.saveEvalResponse('NHA-1', 'acknowledge', '');
  const again = e.ctx.saveEvalResponse('NHA-1', 'dispute', 'Changed my mind about this one');
  check('a second answer is refused, says what the first was, and adds nothing', again.success === false && again.already === true && again.response === 'Acknowledged' && rows(e).length === 1 && e.mails.length === 1, JSON.stringify(again));
  const prior = serverEnv({ existing: [['12/1/2026 08:00:00', 'NHA-1', 'Disputed', 'reason here', 'agent.one@telus.com', 'ana.analyst@telus.com', 'Sent']] });
  check('an answer that was already on the sheet blocks a new one', prior.ctx.saveEvalResponse('NHA-1', 'acknowledge', '').already === true && prior.mails.length === 0);
  const b = serverEnv({ busy: true }).ctx.saveEvalResponse('NHA-1', 'acknowledge', '');
  check('a busy spreadsheet is said plainly and nothing is claimed saved', b.success === false && /busy/.test(b.error));
}

console.log('\nTest 4 - the receipt cannot undo or leak the answer');
{
  const f = serverEnv({ mailFails: true }); const r = f.ctx.saveEvalResponse('NHA-1', 'acknowledge', '');
  check('if the email fails the answer is still saved, and the sheet says Failed', r.success === true && r.receipt === 'Failed' && rows(f)[0][6] === 'Failed', JSON.stringify(rows(f)));
  const ext = serverEnv({ rows: [Object.assign({}, AUDIT, { 'Observer Email': 'ana@gmail.com' })] }); const x = ext.ctx.saveEvalResponse('NHA-1', 'acknowledge', '');
  check('a non-company analyst address gets no email, the answer is saved', x.success === true && ext.mails.length === 0 && rows(ext)[0][6] === 'No analyst address');
  const none = serverEnv({ rows: [Object.assign({}, AUDIT, { 'Observer Email': '' })] }); none.ctx.saveEvalResponse('NHA-1', 'acknowledge', '');
  check('an older audit with no analyst address is saved without an email', none.mails.length === 0 && rows(none).length === 1);
  const html = serverEnv(); html.ctx.saveEvalResponse('NHA-1', 'dispute', '<script>alert(1)</script> =HYPERLINK("x")');
  check('the reason is escaped in the email', html.mails[0].htmlBody.indexOf('<script>') === -1 && /&lt;script&gt;/.test(html.mails[0].htmlBody));
  const fm = serverEnv(); fm.ctx.saveEvalResponse('NHA-1', 'dispute', '=IMPORTXML("http://evil","//a")');
  check('formula-looking reason is kept as text', rows(fm)[0][3] === '=IMPORTXML("http://evil","//a")', rows(fm)[0][3]);
}

console.log('\nTest 5 - what the page is told');
{
  const a = serverEnv().ctx.getEvalResponseState('NHA-1');
  check('the evaluated member may answer, nothing answered yet', a.success && a.canRespond === true && a.response === '', JSON.stringify(a));
  const b = serverEnv({ email: 'tl@telus.com' }).ctx.getEvalResponseState('NHA-1');
  check('anyone else may not', b.success && b.canRespond === false);
  const c = serverEnv({ email: 'tl@telus.com', existing: [['12/1/2026 08:00:00', 'NHA-1', 'Disputed', 'x', 'agent.one@telus.com', 'a@telus.com', 'Sent']] }).ctx.getEvalResponseState('NHA-1');
  check('once answered everyone sees the answer and when', c.response === 'Disputed' && c.respondedAt === '12/1/2026 08:00:00', JSON.stringify(c));
  // Sheets stores the stamp as a real date, so the live sheet gives a Date back (found in the live test of Version 239)
  const dt = serverEnv({ email: 'tl@telus.com', existing: [[new Date(2026, 11, 10, 15, 25, 57), 'NHA-1', 'Disputed', 'x', 'agent.one@telus.com', 'a@telus.com', 'Sent']] }).ctx.getEvalResponseState('NHA-1');
  check('a stamp that comes back as a Date is shown in the written form, not as a long date string', dt.respondedAt === '12/9/2026 09:00:00', JSON.stringify(dt));
  check('an unknown audit is not described', serverEnv().ctx.getEvalResponseState('NHA-NOPE').success === false);
}

// ---------- page ----------
function el(extra) { return Object.assign({ style: {}, className: '', textContent: '', value: '', disabled: false, focus() { this.focused = true; } }, extra); }
function pageEnv(reply) {
  const ids = ['ev-resp-card', 'ev-resp-form', 'ev-resp-msg', 'ev-resp-panel', 'ev-resp-ask', 'ev-resp-reason-wrap', 'ev-resp-reason', 'ev-resp-send',
    'ev-resp-cancel', 'ev-ack-btn', 'ev-dis-btn'];
  const els = {}; ids.forEach(i => { els[i] = el(); });
  const calls = [];
  const sandbox = {
    _auditRef: 'NHA-1',
    document: { getElementById: id => els[id] },
    google: { script: { run: (function make(ok, fail) {
      return new Proxy({}, { get(_, name) {
        if (name === 'withSuccessHandler') return f => make(f, fail);
        if (name === 'withFailureHandler') return f => make(ok, f);
        return function () { calls.push({ name, args: Array.from(arguments) }); if (reply === 'fail') fail(new Error('x')); else ok(reply); };
      } });
    })(null, null) } },
  };
  const ctx = vm.createContext(sandbox);
  const src = read('EvalView.html');
  vm.runInContext('var _respMode = "", _respAsked = false;', ctx);
  ['initResp', 'showRespState', 'openResp', 'closeResp', 'sendResp'].forEach(n => vm.runInContext(extractFunction(src, n), ctx));
  return { ctx, els, calls };
}

console.log('\nTest 6 - the page');
{
  const p = pageEnv(); p.ctx.showRespState({ success: true, canRespond: true, response: '' });
  check('the evaluated member sees the card with both buttons', p.els['ev-resp-card'].style.display === '' && p.els['ev-resp-form'].style.display === '');
  const q = pageEnv(); q.ctx.showRespState({ success: true, canRespond: false, response: '' });
  check('anyone else sees no card', q.els['ev-resp-card'].style.display === 'none');
  const r = pageEnv(); r.ctx.showRespState({ success: true, canRespond: false, response: 'Acknowledged', respondedAt: '12/1/2026 08:00:00' });
  check('an answered evaluation shows the answer and hides the buttons, even to others', r.els['ev-resp-card'].style.display === '' && r.els['ev-resp-form'].style.display === 'none' && /Acknowledged on 12\/1\/2026/.test(r.els['ev-resp-msg'].textContent) && /ack/.test(r.els['ev-resp-msg'].className));
  const f = pageEnv(); f.ctx.showRespState({ success: false });
  check('a failed lookup shows nothing', f.els['ev-resp-card'].style.display === 'none');

  const a = pageEnv({ success: true, response: 'Acknowledged', respondedAt: 'T', receipt: 'Sent' });
  a.ctx.openResp('acknowledge');
  check('Acknowledge asks to confirm first and does not call the server yet', a.els['ev-resp-panel'].style.display === 'block' && a.calls.length === 0 && a.els['ev-resp-reason-wrap'].style.display === 'none');
  a.ctx.sendResp();
  check('confirming sends the ref, the choice and no reason', a.calls.length === 1 && a.calls[0].name === 'saveEvalResponse' && JSON.stringify(a.calls[0].args) === JSON.stringify(['NHA-1', 'acknowledge', '']), JSON.stringify(a.calls));
  check('afterwards the buttons are gone and the answer is shown', a.els['ev-resp-form'].style.display === 'none' && /^Acknowledged/.test(a.els['ev-resp-msg'].textContent));

  const d = pageEnv({ success: true, response: 'Disputed', respondedAt: 'T', receipt: 'Sent' });
  d.ctx.openResp('dispute');
  check('Dispute asks for a reason', d.els['ev-resp-reason-wrap'].style.display === 'block' && d.els['ev-resp-reason'].focused === true);
  d.ctx.sendResp();
  check('an empty reason is not sent', d.calls.length === 0 && /why/.test(d.els['ev-resp-msg'].textContent) && /err/.test(d.els['ev-resp-msg'].className));
  d.els['ev-resp-reason'].value = ' The customer hung up first ';
  d.ctx.sendResp();
  check('a reason is sent trimmed', d.calls.length === 1 && d.calls[0].args[1] === 'dispute' && d.calls[0].args[2] === 'The customer hung up first', JSON.stringify(d.calls));

  const x = pageEnv({ success: false, error: 'Only the team member who was evaluated can acknowledge or dispute this evaluation.' });
  x.ctx.openResp('acknowledge'); x.ctx.sendResp();
  check('a refusal is shown, the buttons work again and no answer is shown', /Only the team member/.test(x.els['ev-resp-msg'].textContent) && /err/.test(x.els['ev-resp-msg'].className) && x.els['ev-ack-btn'].disabled === false && x.els['ev-resp-form'].style.display !== 'none');
  const y = pageEnv('fail'); y.ctx.openResp('acknowledge'); y.ctx.sendResp();
  check('a failed call can be tried again', /could not be saved/.test(y.els['ev-resp-msg'].textContent) && y.els['ev-resp-send'].disabled === false);
  const z = pageEnv({ success: false, already: true, response: 'Disputed', respondedAt: 'T0' }); z.ctx.openResp('acknowledge'); z.ctx.sendResp();
  check('if it was already answered (another tab) the saved answer is shown', /^Disputed on T0/.test(z.els['ev-resp-msg'].textContent) && z.els['ev-resp-form'].style.display === 'none');
  const w = pageEnv({ success: true, response: 'Acknowledged', respondedAt: 'T', receipt: 'Failed' }); w.ctx.openResp('acknowledge'); w.ctx.sendResp();
  check('if only the email failed the answer is shown with a short note', /^Acknowledged/.test(w.els['ev-resp-msg'].textContent) && /could not be emailed/.test(w.els['ev-resp-msg'].textContent));
  const c = pageEnv(); c.ctx.openResp('dispute'); c.ctx.closeResp();
  check('Cancel closes the panel and sends nothing', c.els['ev-resp-panel'].style.display === 'none' && c.calls.length === 0);
  const i = pageEnv({ success: true, canRespond: true, response: '' }); i.ctx.initResp(); i.ctx.initResp();
  check('the state is asked for once', i.calls.filter(k => k.name === 'getEvalResponseState').length === 1);
}

console.log('\nTest 7 - page source');
{
  const src = read('EvalView.html');
  check('Acknowledge is a green button and Dispute a red one', /class="ev-resp-btn ack"[^>]*>Acknowledge</.test(src) && /class="ev-resp-btn dis"[^>]*>Dispute</.test(src));
  check('the card sits after the Customer Experience Blueprint, inside the main column', src.indexOf('Customer Experience Blueprint') < src.indexOf('id="ev-resp-card"') && src.indexOf('id="ev-resp-card"') < src.indexOf('end main'));
  check('render() asks for the state', /ev-content'\)\.style\.display = 'block';\s*initResp\(\);/.test(src.replace(/\r/g, '')));
  check('the card starts hidden', /id="ev-resp-card" style="display:none"/.test(src));
  check('the buttons are at least 44px tall and keep a focus ring', /\.ev-resp-btn\{[^}]*min-height:48px/.test(src) && /\.ev-resp-btn:focus-visible/.test(src));
}

console.log(check.state.failures ? '\nFAILED' : '\nALL TESTS PASSED');
process.exit(check.state.failures ? 1 : 0);
