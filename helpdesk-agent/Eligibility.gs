/***********************************************
 * File: Eligibility.gs
 * Description: Would src/'s updateAllMembers() create an account for this
 * member on this tenant? Pure — no I/O.
 * Author: Maj Isaac Wilson IV, California Wing
 * Version: 0.2.0
 * Date: 2026-12-09
 * Changes: 0.2.0 — ported from src/. 0.1.0 had a refuse-everything stub.
 ***********************************************/

/**
 * WHY THIS IS A PORT AND NOT A NEW POLICY
 *
 * Account creation happens in exactly one place: src/accounts-and-groups/
 * UpdateMembers.gs. A member gets an account there if and only if they survive
 * these filters, in this order of consequence:
 *
 *   1. shouldProcessMember():  status ACTIVE
 *                              AND home org not in EXCLUDED_ORG_IDS
 *                              AND type in MEMBER_TYPES.ACTIVE
 *                              AND (cadet-lite tenant => grade not in the excluded grades)
 *   2. updateAllMembers():     senior types, NEW account, REQUIRE_LEVEL_I_FOR_SENIORS
 *                              => Level I complete (MbrAchievements AchvID 96 ACTIVE
 *                                 OR a SeniorLevel.txt LV1 row)
 *
 * If this agent proposed an account for someone those filters would reject, the
 * proposal would either be a lie (the nightly run will never create it) or, once
 * Phase 2 executes it, a way around the wing's rules. So the agent asks the same
 * question the nightly run does and escalates whenever the answer is no.
 *
 * KNOWN GAP, FAILING CLOSED: src/ also exempts a senior who is transitioning up
 * from the cadet tenant (they hold a peer-tenant account) from the Level I gate.
 * Detecting that needs the cross-tenant credentials this project deliberately does
 * not hold. So such a member reads here as 'level-1-incomplete' and is escalated,
 * with a hint (agentReasonHint_) telling the human to check for exactly that.
 * Wrongly escalating costs a minute; wrongly proposing an account costs a rule.
 *
 * test/HelpdeskAgent.eligibility.test.js pins this against src/ — the profile
 * rules against PROFILE_ in src/config.gs, and the Level I read against
 * loadLevel1CompletedCapids() — so a change there that is not mirrored here fails
 * the suite rather than silently diverging.
 */

/** Types the Level I gate applies to; the literal list in updateAllMembers(). */
const AGENT_LEVEL_I_TYPES = ['SENIOR', 'FIFTY YEAR', 'INDEFINITE', 'CADET SPONSOR'];

/**
 * @param {{type: string, status: string, orgid: string, rank: string}} member
 * @param {{MEMBER_TYPES_ACTIVE: Array<string>, EXCLUDED_ORG_IDS: Array<string>,
 *   CADET_LITE: boolean, CADET_LITE_EXCLUDED_GRADES: Array<string>,
 *   REQUIRE_LEVEL_I_FOR_SENIORS: boolean}} rules
 * @param {function(): boolean} hasLevelI - evaluated only when the gate applies,
 *   so a tenant that does not gate never reads the two CAPWATCH tables
 * @returns {{eligible: boolean, reason: string}}
 */
function accountEligibility_(member, rules, hasLevelI) {
  const no = function (reason) { return { eligible: false, reason: reason }; };

  if (String(member.status || '').trim() !== 'ACTIVE') return no('status-not-active');

  if (rules.EXCLUDED_ORG_IDS.indexOf(String(member.orgid || '').trim()) !== -1) {
    return no('holding-unit');
  }

  // STRICTER THAN src/, on purpose. MEMBER_TYPES_ACTIVE carries '' sentinels at both
  // ends, so src/'s indexOf() accepts a member whose type is blank. CAPWATCH should
  // never produce one; if it does, a human should look rather than the agent
  // proposing an account for a member whose type nobody can state.
  const type = String(member.type || '').trim();
  if (!type || rules.MEMBER_TYPES_ACTIVE.indexOf(type) === -1) return no('type-not-provisioned-here');

  if (rules.CADET_LITE === true &&
      rules.CADET_LITE_EXCLUDED_GRADES.indexOf(String(member.rank || '').trim()) !== -1) {
    return no('cadet-lite-grade');
  }

  if (rules.REQUIRE_LEVEL_I_FOR_SENIORS === true &&
      AGENT_LEVEL_I_TYPES.indexOf(type) !== -1 &&
      !hasLevelI()) {
    return no('level-1-incomplete');
  }

  return { eligible: true, reason: '' };
}

/**
 * Level I, read the way loadLevel1CompletedCapids() reads it, for one member.
 * Takes the parsed rows so it can be tested without Drive.
 *
 * @param {string} capid
 * @param {Array<Array<string>>} achievementRows - MbrAchievements: [capid, achvId, status, ...]
 * @param {Array<Array<string>>} seniorLevelRows - SeniorLevel: [capid, level, completed, ...]
 * @returns {boolean}
 */
function agentHasLevelI_(capid, achievementRows, seniorLevelRows) {
  const wanted = String(capid);
  for (let i = 0; i < achievementRows.length; i++) {
    const r = achievementRows[i];
    if (String(r[0]) === wanted && String(r[1]) === '96' && r[2] === 'ACTIVE') return true;
  }
  for (let i = 0; i < seniorLevelRows.length; i++) {
    const r = seniorLevelRows[i];
    if (String(r[0]) === wanted && String(r[1]) === 'LV1') return true;
  }
  return false;
}

/** What a human should do about each refusal; shown in the staff note. */
function agentReasonHint_(reason) {
  switch (reason) {
    case 'not-eligible:level-1-incomplete':
      return 'No Level I on record in CAPWATCH. If this member is moving up from the cadet ' +
        'tenant they are exempt from the Level I wait: check for a cadet-tenant account.';
    case 'not-eligible:cadet-lite-grade':
      return 'Cadets at this grade do not get accounts on this tenant by design.';
    case 'not-eligible:holding-unit':
      return 'Member is parked in a holding unit, which never receives accounts.';
    case 'not-eligible:type-not-provisioned-here':
      return 'This member type is provisioned on a different tenant (or not at all).';
    default:
      return '';
  }
}
