/**
 * Review fixes for Generate Slides (registry 192).
 *
 *  1. The group "Critical flags" is judged on the same unrounded value as the agent: 1 flag in 21 audits is Below, not "0.0 On target".
 *  2. An agent is put on the scorecard they were audited under MOST OFTEN, counting by scorecard and not by the raw spelling of the LOB.
 *  3. The text-fit helper measures capitals and wide letters as wider than small ones, so a NAME IN CAPITALS does not spill out of its box,
 *     and it is not less careful than before for ordinary text.
 *
 * Usage: node tests/scorecard-review-fixes-test.js
 */
const vm = require('vm');
const { read, makeCheck } = require('./lib/gas-fakes');
const check = makeCheck();
const ctx = vm.createContext({ Logger: { log() {} }, JSON, Array, Object, String, Number, Math, Date, RegExp, isFinite, isNaN, Error,
  PropertiesService: { getScriptProperties: () => ({ getProperty: () => null }) } });
['Config.gs', 'ScorecardMetrics.gs', 'ScorecardTargets.gs', 'ScorecardLayout.gs'].forEach(f => vm.runInContext(read(f), ctx, { filename: f }));

let n = 0;
const row = o => Object.assign({ 'Audit Ref': 'R' + (++n), 'Timestamp': '2026-10-05T10:00:00Z', 'Team Member': 'Agent A', 'SAP ID': '1', 'Analysis Type': 'Repeats & Transfer Analyzer',
  'Repeat Projection %': '20%', 'Issue Resolved': 'Yes', 'Critical Flags': '', 'Transfer Occurred': 'No', 'Line of Business': 'PF CxSS', 'Email Status': 'Sent' }, o || {});
const sectionOf = (rows, name) => { const b = ctx.buildAgentCards_(rows, null); return b.cards.find(c => c.name === name).section; };

console.log('Test 1 - the group flags use the value the agent is judged on');
{
  const rows = []; for (let i = 0; i < 21; i++) rows.push(row({ 'Critical Flags': i === 0 ? 'One flag' : '' }));
  const built = ctx.buildAgentCards_(rows, null);
  const t = built.cards[0].tiles.filter(x => x.key === 'flags')[0];
  check('the agent: shown as <0.1, judged Below (1 flag in 21 audits is not 0)', t.display === '<0.1' && t.status === 'below' && typeof t.raw === 'number' && t.raw > 0 && t.value === 0, JSON.stringify(t));
  const g = ctx.buildGroupSummary_(built, 'x', '', built.total, built.sections[0]);
  const k = g.kpis.filter(x => x.key === 'flags')[0];
  check('the group agrees: Below, one agent below, shown as <0.1 and not 0.0', k.status === 'below' && k.below === 1 && /<0\.1/.test(String(k.display)), JSON.stringify({ s: k.status, b: k.below, d: k.display }));
  const clean = []; for (let i = 0; i < 5; i++) clean.push(row());
  const b2 = ctx.buildAgentCards_(clean, null); const g2 = ctx.buildGroupSummary_(b2, 'x', '', b2.total, b2.sections[0]);
  check('no flags at all is still On target (nothing is made stricter)', g2.kpis.filter(x => x.key === 'flags')[0].status === 'target');
  const mix = []; for (let i = 0; i < 4; i++) mix.push(row({ 'Team Member': 'Agent A' })); for (let i = 0; i < 4; i++) mix.push(row({ 'Team Member': 'Agent B', 'Critical Flags': 'f1 | f2' }));
  const b3 = ctx.buildAgentCards_(mix, null); const g3 = ctx.buildGroupSummary_(b3, 'x', '', b3.total, b3.sections[0]);
  check('an average of 0 and 2 flags per audit is 1.0', /1\.0/.test(String(g3.kpis.filter(x => x.key === 'flags')[0].display)), String(g3.kpis.filter(x => x.key === 'flags')[0].display));
}

console.log('\nTest 2 - the scorecard an agent is audited under most often');
{
  const mk = (lobs) => lobs.map(l => row({ 'Line of Business': l }));
  check('3 "MOB CLS", 2 "PF CxSS" and 2 "CxSS": four audits are PF CxSS, so PF CxSS (the raw spellings used to split the vote)',
    sectionOf(mk(['MOB CLS', 'MOB CLS', 'MOB CLS', 'PF CxSS', 'PF CxSS', 'CxSS', 'CxSS']), 'Agent A') === 'PF CxSS');
  check('three spellings of one scorecard beat one spelling of another', sectionOf(mk(['MOB CLS', 'MOB TS', 'Koodo', 'PF CLS', 'PF CLS']), 'Agent A') === 'MOB CxSS');
  check('a tie goes to the scorecard seen first', sectionOf(mk(['PF CLS', 'MOB CLS', 'PF CLS', 'MOB CLS']), 'Agent A') === 'PF CLS');
  check('a spelling with no scorecard counts as "other": mostly unknown LOBs means Other LOB', sectionOf(mk(['Something New', 'Something New', 'PF CLS']), 'Agent A') === 'Other LOB');
  check('...and mostly known LOBs means that scorecard', sectionOf(mk(['Something New', 'PF CLS', 'PF CLS']), 'Agent A') === 'PF CLS');
  check('a blank LOB counts for nothing', sectionOf(mk(['', '', '', 'MOB CLS']), 'Agent A') === 'MOB CLS');
  check('no LOB at all is Other LOB', sectionOf(mk(['', '']), 'Agent A') === 'Other LOB');
  check('one audit, one LOB, as before', sectionOf(mk(['SHS CLS']), 'Agent A') === 'SHS CLS');
}

console.log('\nTest 3 - the text-fit helper');
{
  const old = (text, w, size) => { const cpl = Math.max(4, Math.floor(w / (size * 0.52))); let lines = 1, cur = 0; String(text).split(/\s+/).forEach(x => { if (cur === 0) cur = x.length; else if (cur + 1 + x.length <= cpl) cur += 1 + x.length; else { lines++; cur = x.length; } while (cur > cpl) { lines++; cur -= cpl; } }); return lines; };
  const caps = 'ALEJANDRO MONTENEGRO SANTIAGO';   // 29 capitals and spaces, 30 pt bold name in a 480 pt box
  check('a long NAME IN CAPITALS needs more than one line at 30 pt in 480 pt (it used to be measured as one, and spilled out)', old(caps, 480, 30) === 1 && ctx._slLines_(caps, 480, 30) > 1);
  const f = ctx._slFitText_(caps, 480, 30, 1);
  check('_slFitText_ cuts it so it does fit on one line', ctx._slLines_(f, 480, 30) === 1 && /…$/.test(f) && f.length < caps.length, f);
  check('a normal name is not cut', ctx._slFitText_('Jonathan Reyes-Villanueva', 480, 30, 1) === 'Jonathan Reyes-Villanueva');
  const lower = ctx._slFitText_('Maria Angelica Tapan Domingo', 480, 26, 1);
  check('a mixed-case name of 28 letters at 26 pt still fits one line, uncut', lower === 'Maria Angelica Tapan Domingo', lower);
  const prose = ['Warm greeting and clear ownership of the customer issue before moving to the next step', 'No retention attempt after the customer asked to cancel the line',
    'Ask one open-ended discovery question at the start of every call and confirm the customer agrees with the next step', 'Billing discrepancy not explained clearly to the customer on the first call'];
  const avg = t => ctx._slTextW_(t, 100) / 100 / t.length;
  check('ordinary sentences come out at about the old half-an-em per character (between 0.46 and 0.58), so no box gets noticeably more or less room', prose.every(t => avg(t) > 0.46 && avg(t) < 0.58), prose.map(t => avg(t).toFixed(3)).join(' '));
  check('the table has one width for each printable character, space to tilde', ctx.SCORECARD_ARIAL_W.length === 95);
  check('the target line of a tile ("Target >= 79.5% (LOB)", 11 pt) fits its 131 pt box on one line', ctx._slLines_('Target >= 79.5% (LOB)', 131, 11) === 1);
  check('the widths are in order: a capital is wider than a small letter, a digit than an "i"', ctx._slCharW_('W') > ctx._slCharW_('n') && ctx._slCharW_('M') > ctx._slCharW_('a') && ctx._slCharW_('8') > ctx._slCharW_('i') && ctx._slCharW_('i') < ctx._slCharW_('n'));
  check('empty text is one line, as before', ctx._slLines_('', 100, 11) === 1);
  check('one very long word is still cut inside the budget', ctx._slLines_(ctx._slFitText_('x'.repeat(300), 100, 11, 2), 100, 11) <= 2);
}

console.log(check.state.failures ? '\nFAILED' : '\nALL TESTS PASSED');
process.exit(check.state.failures ? 1 : 0);
