/***********************************************
 * File: Execute.gs
 * Description: Carries out an approved, re-validated plan. The only file that
 * changes anything in Workspace.
 * Author: Maj Isaac Wilson IV, California Wing
 * Version: 0.6.0
 * Date: 2026-12-11
 * Changes: 0.6.0 — reply-only is executable (a no-op; the reply is the whole answer).
 *   0.5.0 — initial version (Phase 2 step 4): add-2sv-group only.
 ***********************************************/

/**
 * WHAT MAY BE EXECUTED, AND FROM WHAT
 *
 * Only actions listed in AGENT_EXECUTABLE_ACTIONS. Everything else an approver
 * can approve (a reply, an account request) waits for the steps that build those.
 *
 * The plan this acts on is the one agentRevalidate_() just produced from LIVE state
 * — never the stored plan. The stored plan records what the approver saw; the
 * fresh one is what is true now, and revalidation has already required that the two
 * name the same action, CAPID, account and group. So the values used here are fresh
 * AND approved.
 *
 * One more check, deliberately redundant with the planner: the group must be this
 * tenant's configured 2SV setup group. The planner only ever proposes that group,
 * but this is the line that writes to Workspace, so it does not rely on that —
 * whatever reaches here, no other group's membership can change.
 *
 * Idempotent: an address already in the group is success. Membership is read back
 * afterwards, and an add that cannot be confirmed is an error, not a success.
 */

const AGENT_EXECUTABLE_ACTIONS = ['add-2sv-group', 'reply-only'];

/** After this many failed attempts a plan goes `failed` and a human is told. */
const AGENT_MAX_ATTEMPTS = 3;

/**
 * @param {Object} cfg
 * @param {{deps: Object}} io
 * @param {Object} plan - the FRESH plan from agentRevalidate_()
 * @returns {string} 'added' | 'already' | 'no-change'
 * @throws on anything that means the add did not provably happen
 */
function agentExecutePlan_(cfg, io, plan) {
  if (AGENT_EXECUTABLE_ACTIONS.indexOf(plan.action) === -1) {
    throw new Error('Action is not executable: ' + plan.action);
  }

  // Nothing to change in Workspace: the member is already where they need to be, and
  // the reply (Reply.gs) is the whole answer.
  if (plan.action === 'reply-only') return 'no-change';

  const group = String(plan.group || '').trim().toLowerCase();
  if (!cfg.TWO_SV_GROUP || group !== String(cfg.TWO_SV_GROUP).trim().toLowerCase()) {
    throw new Error('Refusing to change a group that is not this tenant\'s 2SV setup group.');
  }
  if (!plan.account || plan.account.indexOf('@') === -1) {
    throw new Error('The plan names no account.');
  }

  const outcome = io.deps.addToGroup(group, plan.account);
  if (!io.deps.inGroup(group, plan.account)) {
    throw new Error('The add could not be confirmed: ' + plan.account + ' is not in ' + group + '.');
  }
  return outcome;
}
