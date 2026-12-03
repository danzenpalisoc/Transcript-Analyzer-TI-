/**
 * EmailGuard.gs
 * Who may email an audit, to whom, and how often. sendAuditEmail (Code.gs) is open to every signed-in user because the page
 * calls it, and it sends mail from the app owner's mailbox, so it must not be a way to send anything to anyone:
 *
 *   - only an admin, or the analyst who saved the audit, may email it (_callerOwnsAudit_)
 *   - the mail goes only to addresses on the company domains (_splitInternalRecipients_); an address that is not is dropped and
 *     reported, never silently sent
 *   - an analyst may send a limited number of emails per hour (_emailRateTake_)
 *   - text taken from the form is cut to one short line (_oneLine_) before it goes into a subject or a body
 */

var EMAIL_PER_HOUR = 30;          // per analyst
var EMAIL_PER_HOUR_ADMIN = 100;

// Company domains (Config.gs ADMIN_EMAIL_DOMAINS) plus any an admin lists in the Script Property EMAIL_EXTRA_DOMAINS
// (comma separated, for example "contractor.example.com").
function _emailAllowedDomains_() {
  var domains = (typeof ADMIN_EMAIL_DOMAINS !== 'undefined' ? ADMIN_EMAIL_DOMAINS : []).slice();
  try {
    var extra = PropertiesService.getScriptProperties().getProperty('EMAIL_EXTRA_DOMAINS') || '';
    extra.split(',').forEach(function(d) {
      d = d.trim().toLowerCase();
      if (/^[a-z0-9.-]+\.[a-z]{2,}$/.test(d) && domains.indexOf(d) === -1) domains.push(d);
    });
  } catch (e) {}
  return domains;
}

function _isInternalEmail_(e) {
  var s = String(e === null || e === undefined ? '' : e).trim().toLowerCase();
  var at = s.lastIndexOf('@');
  return at > 0 && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(s) && _emailAllowedDomains_().indexOf(s.slice(at + 1)) !== -1;
}

// { ok: [addresses on the company domains], dropped: [addresses that are not] }
function _splitInternalRecipients_(list) {
  var ok = [], dropped = [];
  (list || []).forEach(function(e) {
    if (!e) return;
    if (_isInternalEmail_(e)) ok.push(e); else dropped.push(e);
  });
  return { ok: ok, dropped: dropped };
}

// One short line: line breaks and control characters become spaces, runs of spaces collapse, cut at max.
function _oneLine_(v, max) {
  var s = String(v === null || v === undefined ? '' : v).replace(/[\u0000-\u001F\u007F]+/g, ' ').replace(/\s+/g, ' ').trim();
  return max && s.length > max ? s.substring(0, max).trim() : s;
}

function _normName_(v) { return String(v === null || v === undefined ? '' : v).replace(/\s+/g, ' ').trim().toLowerCase(); }

// True when the caller is the analyst who saved the audit. A row saved with the observer's email ('Observer Email') is decided by
// that address alone: it does not change when the Users sheet name is edited, and two people with the same name are told apart.
// Older rows have no address, so they fall back to the NAME: the page records the observer name it got from getObserverInfo
// (the Users sheet name, else the part of the email before the @), so the same three spellings are accepted.
function _callerOwnsAudit_(auditRow, observer, callerEmail) {
  var email = String(callerEmail || '').toLowerCase().trim();
  var saved = String(auditRow && auditRow['Observer Email'] || '').toLowerCase().trim();
  if (saved && email) return saved === email;
  var want = _normName_(auditRow && auditRow['Observer Name']);
  if (!want) return false;
  var mine = [observer && observer.name, email, email ? email.split('@')[0] : ''].map(_normName_).filter(Boolean);
  return mine.indexOf(want) !== -1;
}

// The address that goes on the QA line of the email. Never a typed address.
//   - an analyst: their own signed-in address
//   - an admin: the address SAVED with the audit ('Observer Email'), so the observer who did the audit is the one who is copied
//     even when an admin sends it; for an older audit with none saved, the admin's own address when it is their own audit;
//     otherwise '' and the roster is asked for the observer by name (which does not always find one)
// Before this, an admin always got '' and the roster lookup often found nothing, so the page said "NOT emailed: QA".
function _qaEmailForSend_(auditRow, callerIsAdmin, observer, callerEmail) {
  var email = String(callerEmail || '').toLowerCase().trim();
  if (!callerIsAdmin) return email;
  var saved = String(auditRow && auditRow['Observer Email'] || '').toLowerCase().trim();
  if (/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(saved)) return saved;
  return _callerOwnsAudit_(auditRow, observer, email) ? email : '';
}

// The supervisor's address for the analyst who is signed in: the 'Supervisor Email' on the analyst's own Roster row (role QA), found by
// the analyst's address, else by name. '' when there is no such row or no valid address. Used for a TEST send by a non-admin, so
// the analyst's supervisor sees the test mail as well as the admins.
function _qaSupervisorEmail_(callerEmail, observerName) {
  var email = String(callerEmail || '').toLowerCase().trim(), name = _normName_(observerName);
  var rows = []; try { rows = getRecipientsFromRoster_(QA_ROLE) || []; } catch (e) { return ''; }
  var mine = rows.filter(function(r) { return email && String(r.email || '').toLowerCase().trim() === email; });
  if (!mine.length && name) mine = rows.filter(function(r) { return _normName_(r.name) === name; });
  var sup = mine.length ? String(mine[0].supervisorEmail || '').trim() : '';
  return /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(sup) ? sup : '';
}

// A short, collision-free-enough key from the WHOLE address (the first 45 characters of the address used to be all that counted).

// True when this person may send another audit email this hour (and counts it).
// If the cache itself is unavailable the limit is not applied (a cache hiccup must not stop real audit emails).
function _emailRateTake_(email, isAdmin) {
  try {
    var cache = CacheService.getScriptCache(), key = 'em_rl_' + _hashKey_(String(email || 'unknown').toLowerCase());
    var n = parseInt(cache.get(key) || '0', 10) || 0;
    if (n >= (isAdmin ? EMAIL_PER_HOUR_ADMIN : EMAIL_PER_HOUR)) return false;
    cache.put(key, String(n + 1), 3600);
  } catch (e) {
    Logger.log('_emailRateTake_: cache unavailable, limit not applied: ' + e);
  }
  return true;
}

// Feedback on an evaluation: a person may send a limited number an hour, so the Eval_Survey sheet cannot be filled by a loop.
// If the cache is unavailable the limit is not applied.
var SURVEY_PER_HOUR = 20;
function _surveyRateTake_(email) {
  try {
    var cache = CacheService.getScriptCache(), key = 'sv_rl_' + _hashKey_(String(email || 'unknown').toLowerCase());
    var n = parseInt(cache.get(key) || '0', 10) || 0;
    if (n >= SURVEY_PER_HOUR) return false;
    cache.put(key, String(n + 1), 3600);
  } catch (e) { Logger.log('_surveyRateTake_: cache unavailable, limit not applied: ' + e); }
  return true;
}

// A double click, or a retry after a reply that never arrived, must not mail everyone twice. For a few minutes after an audit was
// emailed COMPLETELY, the same audit is not emailed again (an admin can force it with formData.resend). After that a resend is
// allowed, because an analyst may have a real reason. If the cache is unavailable nothing is blocked.
var EMAIL_RECENT_SECONDS = 600;
function _recentlyEmailed_(auditRef) {
  try { return !!CacheService.getScriptCache().get('em_done_' + _hashKey_(String(auditRef || '').toLowerCase())); }
  catch (e) { return false; }
}
function _markEmailed_(auditRef) {
  try { CacheService.getScriptCache().put('em_done_' + _hashKey_(String(auditRef || '').toLowerCase()), '1', EMAIL_RECENT_SECONDS); }
  catch (e) { Logger.log('_markEmailed_: cache unavailable: ' + e); }
}
