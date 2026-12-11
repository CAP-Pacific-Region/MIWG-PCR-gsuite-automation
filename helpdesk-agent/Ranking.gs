/***********************************************
 * File: Ranking.gs
 * Description: Which of a member's accounts is the one they actually use. Pure.
 * Author: Maj Isaac Wilson IV, California Wing
 * Version: 0.3.0
 * Date: 2026-12-09
 * Changes: 0.3.0 — initial version; ported from src/ DuplicateAccountGuard.gs.
 ***********************************************/

/**
 * WHY A MEMBER'S "ACCOUNT" IS NOT ALWAYS ONE ACCOUNT
 *
 * Duplicate accounts per CAPID exist on every tenant (a name collision, a
 * reversed last.first orphan, a domain migration). src/ decides which twin is
 * authoritative in chooseAuthoritativeAccount_() and retires the other. The agent
 * must pick the SAME twin, because the wrong one is not a harmless mistake: parking
 * the dead twin in the 2SV setup group leaves the account the member actually
 * signs into locked out, while the ticket is answered as if it were fixed.
 *
 * The ranking, copied from src/ (its header explains each rule):
 *   1. most recent login TIMESTAMP   — login history outranks a canonical-looking
 *                                      name; the canonical twin is usually the dead one
 *   2. active over suspended
 *   3. on the tenant's email domain
 *   4. localpart equals first.last
 *   5. no numeric collision suffix (".2")
 *   6. newest created
 *
 * test/HelpdeskAgent.ranking.test.js runs this against src/'s and admin-webapp's
 * copies over hundreds of generated account sets and requires the same answer.
 *
 * THE ONE THING THIS ADDS: a LIVE-TWIN GUARD. src/ can afford to pick a winner
 * because retiring the loser is reviewable and reversible. The agent's action is
 * on a person's behalf in a support ticket, so when the runner-up is ALSO active
 * and was signed into recently, the pick is genuinely ambiguous — the member may
 * use both — and the agent declines to choose (chosen: null) and lets a human
 * decide. A runner-up that is suspended, never signed in, or stale is just the
 * dead twin, and is reported to the staffer as `others` instead.
 */

/** Same as src/'s dupGuardNeverLoggedIn_(): the epoch and missing both mean never. */
function agentNeverLoggedIn_(lastLoginTime) {
  if (!lastLoginTime) return true;
  return new Date(lastLoginTime).getTime() <= 0;
}

/** Same as src/'s retired-twin marker (DuplicateAccountGuard.gs). */
const AGENT_RETIRED_CAPID_TYPE = 'custom';
const AGENT_RETIRED_CAPID_CUSTOM_TYPE = 'duplicate_retired_capid';

/**
 * The live CAPIDs a Directory user carries. A retired twin carries a marker
 * externalId instead of a real one, and must NOT count: it is the account the
 * duplicate cleanup deliberately retired, not a second account to choose between.
 * Ported from provisioningCapidsFromUser_().
 *
 * @param {Object} user - Directory User, projection 'full'
 * @returns {Array<string>}
 */
function agentCapidsFromUser_(user) {
  const found = {};
  ((user && user.externalIds) || []).forEach(function (id) {
    if (id && id.type === AGENT_RETIRED_CAPID_TYPE &&
        id.customType === AGENT_RETIRED_CAPID_CUSTOM_TYPE) return;
    const v = String(id && id.value != null ? id.value : '').trim();
    if (AGENT_CAPID_RE.test(v)) found[v] = true;
  });
  const emp = String(user && user.employeeId != null ? user.employeeId : '').trim();
  if (AGENT_CAPID_RE.test(emp)) found[emp] = true;
  return Object.keys(found);
}

/** firstname.lastname, as admin-webapp derives it; '' when either is missing. */
function agentCanonicalLocal_(member) {
  const first = String((member && member.firstName) || '').trim();
  const last = String((member && member.lastName) || '').trim();
  if (!first || !last) return '';
  return (first + '.' + last).toLowerCase().replace(/\s+/g, '');
}

/**
 * Ported verbatim from chooseAuthoritativeAccount_() in src/.
 *
 * @param {Array<{email, suspended, created, lastLogin, neverSignedIn}>} accounts
 * @param {string} canonicalLocal
 * @param {string} [preferredDomain] '@x.org' or 'x.org'; '' disables rule 3
 * @returns {Object|null}
 */
function agentChooseAccount_(accounts, canonicalLocal, preferredDomain) {
  return agentRankAccounts_(accounts, canonicalLocal, preferredDomain)[0] || null;
}

/** The full ranked order, best first. Same sort as src/'s, returned whole. */
function agentRankAccounts_(accounts, canonicalLocal, preferredDomain) {
  if (!accounts || !accounts.length) return [];
  const canon = String(canonicalLocal || '').toLowerCase();

  const bareDom = String(preferredDomain || '').trim().toLowerCase().replace(/^@+/, '');
  const domSuffix = bareDom ? '@' + bareDom : '';

  function score(a) {
    const email = String(a.email || '').toLowerCase();
    const local = email.split('@')[0];
    const loginAt = a.neverSignedIn
      ? 0
      : Math.max(0, new Date(a.lastLogin || 0).getTime());
    return {
      loginAt: loginAt,
      active: a.suspended ? 0 : 1,
      onDomain: (domSuffix && email.slice(-domSuffix.length) === domSuffix) ? 1 : 0,
      exact: (canon && local === canon) ? 1 : 0,
      noSuffix: /\.\d+$/.test(local) ? 0 : 1,
      created: new Date(a.created || 0).getTime()
    };
  }

  return accounts.slice().sort(function (x, y) {
    const sx = score(x), sy = score(y);
    return (sy.loginAt - sx.loginAt) ||
           (sy.active - sx.active) ||
           (sy.onDomain - sx.onDomain) ||
           (sy.exact - sx.exact) ||
           (sy.noSuffix - sx.noSuffix) ||
           (sy.created - sx.created);
  });
}

/**
 * The resolution the planner consumes.
 *
 * @param {Array<Object>} accounts - every live account carrying the CAPID
 * @param {Object} member - for the canonical name
 * @param {{EMAIL_DOMAIN: string, LIVE_TWIN_DAYS: number}} cfg
 * @param {number} nowMs
 * @returns {{accounts: Array, chosen: Object|null, others: Array<string>}}
 *   chosen is null when there are none, or when a live twin makes the pick ambiguous
 */
function agentResolveFromAccounts_(accounts, member, cfg, nowMs) {
  if (!accounts.length) return { accounts: accounts, chosen: null, others: [] };

  const ranked = agentRankAccounts_(accounts, agentCanonicalLocal_(member), cfg.EMAIL_DOMAIN);
  const top = ranked[0];
  const rest = ranked.slice(1);

  const cutoff = nowMs - cfg.LIVE_TWIN_DAYS * 24 * 60 * 60 * 1000;
  const liveTwin = rest.some(function (a) {
    return !a.suspended && !a.neverSignedIn && new Date(a.lastLogin || 0).getTime() >= cutoff;
  });

  return {
    accounts: accounts,
    chosen: liveTwin ? null : top,
    others: rest.map(function (a) { return a.email; })
  };
}
