/***********************************************
 * File: Planner.gs
 * Description: Turns a classified ticket into a plan — the action to take and a
 * draft reply — or a refusal. Pure: every lookup goes through `deps`.
 * Author: Maj Isaac Wilson IV, California Wing
 * Version: 0.3.0
 * Date: 2026-12-09
 * Changes: 0.3.0 — resolveAccount takes the member; plans carry alsoHas.
 *   0.1.0 — scaffold.
 ***********************************************/

/**
 * THE IDENTITY GATE — the part of this project that matters most.
 *
 * A HESK ticket's name and email are whatever the requester typed. Anyone can
 * file "I'm Maj So-and-so, add me to the 2SV setup group". So the agent never
 * acts on who a ticket SAYS the requester is. It acts only when the ticket's
 * sender address is, byte for byte (case aside), an address CAPWATCH holds for
 * exactly one member — i.e. the requester can receive mail at an address that
 * only that member can have put on file — and then it acts on THAT member's own
 * account, found by CAPID, never on an address or name quoted in the body.
 *
 * What a plan can say, in order of how much it trusts the requester:
 *   skip           not this instance's ticket; write nothing but the ledger row
 *   escalate       a human must look; includes a draft reply only when one helps
 *   reply-only     nothing to change; the draft reply is the whole answer
 *   add-2sv-group  park the member's own account in this tenant's 2SV setup group
 *   create-account provision the member's account (eligibility already checked)
 *
 * deps (all injected, so this file runs under Node):
 *   findMembersByEmail(email)  -> [{capid, type, status, firstName, lastName}]
 *   resolveAccount(member)     -> {accounts: [...], chosen: account|null, others: [email]}
 *   inGroup(group, email)      -> boolean
 *   eligibleForAccount(member) -> {eligible: boolean, reason: string}
 */

/** CAPWATCH member type -> the population whose tenant serves it. */
function agentPopulationOf_(member) {
  return String(member.type || '').trim().toUpperCase() === 'CADET' ? 'cadets' : 'seniors';
}

function agentPlan_(action, fields) {
  return Object.assign({
    action: action, reason: '', capid: '', account: '', group: '', alsoHas: [], requester: '',
    reply: '', confidence: 'high'
  }, fields || {});
}

/**
 * @param {Object} ticket - {id, trackid, name, email, category, subject, message}
 * @param {{category: string, confidence: string}} classification
 * @param {Object} deps
 * @param {Object} cfg
 * @returns {Object} a plan; see agentPlan_()
 */
function planTicket_(ticket, classification, deps, cfg) {
  const plan = planTicketCore_(ticket, classification, deps, cfg);
  // WHO the ticket came from, recorded so the reply pass can refuse to send to an
  // address that has changed since the plan was made. Not part of the plan id.
  plan.requester = String(ticket.email || '').trim().toLowerCase();
  return plan;
}

function planTicketCore_(ticket, classification, deps, cfg) {
  if (classification.category === 'other') {
    return agentPlan_('skip', { reason: 'not-a-2sv-or-account-ticket' });
  }
  const confidence = classification.confidence;

  const requester = String(ticket.email || '').trim().toLowerCase();
  if (!requester || requester.indexOf('@') === -1) {
    return agentPlan_('escalate', { reason: 'no-requester-email', confidence: confidence });
  }

  const matches = deps.findMembersByEmail(requester);

  if (matches.length === 0 || matches.length > 1) {
    // Nobody here can vouch for this sender (or two members share the address).
    // Every instance sees this ticket; only the designated one raises it, so a
    // staffer is not told twice.
    const reason = matches.length === 0 ? 'no-member-match' : 'ambiguous-member-match';
    return cfg.ESCALATES_UNMATCHED
      ? agentPlan_('escalate', { reason: reason, confidence: confidence })
      : agentPlan_('skip', { reason: reason + ':left-to-escalating-instance' });
  }

  const member = matches[0];
  if (agentPopulationOf_(member) !== cfg.POPULATION) {
    return agentPlan_('skip', { reason: 'other-tenant', capid: member.capid });
  }
  const base = { capid: member.capid, confidence: confidence };

  if (String(member.status || '').trim().toUpperCase() !== 'ACTIVE') {
    return agentPlan_('escalate', Object.assign({ reason: 'member-not-active' }, base));
  }

  return classification.category === '2sv'
    ? planTwoSv_(member, deps, cfg, base)
    : planNewAccount_(member, deps, cfg, base);
}

function planTwoSv_(member, deps, cfg, base) {
  const resolved = deps.resolveAccount(member);

  if (resolved.accounts.length === 0) {
    return agentPlan_('escalate', Object.assign({ reason: 'no-account-to-enroll' }, base));
  }
  if (!resolved.chosen) {
    return agentPlan_('escalate', Object.assign({ reason: 'ambiguous-account' }, base));
  }

  const account = resolved.chosen;
  const withAccount = Object.assign({ account: account.email, alsoHas: resolved.others || [] }, base);

  // Never touch an admin: a 2SV exemption on an admin account is the single most
  // valuable thing an attacker could talk this agent into.
  if (account.admin) return agentPlan_('escalate', Object.assign({ reason: 'account-is-admin' }, withAccount));
  if (account.suspended) return agentPlan_('escalate', Object.assign({ reason: 'account-suspended' }, withAccount));

  // Already enrolled means the problem is not "I haven't set it up yet" — it is a
  // lost device or lost codes, which needs a person and identity checks beyond an
  // email match.
  if (account.enrolledIn2Sv) {
    return agentPlan_('escalate', Object.assign({ reason: 'already-enrolled-needs-human' }, withAccount));
  }

  if (!cfg.TWO_SV_GROUP) {
    return agentPlan_('escalate', Object.assign({ reason: 'no-2sv-group-configured' }, withAccount));
  }

  if (deps.inGroup(cfg.TWO_SV_GROUP, account.email)) {
    return agentPlan_('reply-only', Object.assign({
      reason: 'already-in-2sv-group',
      group: cfg.TWO_SV_GROUP,
      reply: draftTwoSvAlready_(member, account, cfg)
    }, withAccount));
  }

  return agentPlan_('add-2sv-group', Object.assign({
    reason: 'enroll-window',
    group: cfg.TWO_SV_GROUP,
    reply: draftTwoSvAdded_(member, account, cfg)
  }, withAccount));
}

function planNewAccount_(member, deps, cfg, base) {
  const resolved = deps.resolveAccount(member);

  if (resolved.accounts.length > 0) {
    const shown = resolved.chosen ? resolved.chosen.email : '';
    return agentPlan_('escalate', Object.assign({
      reason: 'account-already-exists',
      account: shown,
      reply: shown ? draftAccountExists_(member, shown) : ''
    }, base));
  }

  const eligibility = deps.eligibleForAccount(member);
  if (!eligibility.eligible) {
    return agentPlan_('escalate', Object.assign({
      reason: 'not-eligible:' + eligibility.reason
    }, base));
  }

  return agentPlan_('create-account', Object.assign({
    reason: 'eligible-no-account',
    reply: draftAccountCreated_(member, cfg)
  }, base));
}

// ---------------------------------------------------------------------------
// Draft replies. Plain text. They never contain a password, never echo ticket
// text, and name only things the requester is entitled to know: their own
// account address.
// ---------------------------------------------------------------------------

function agentGreeting_(member) {
  return 'Hello ' + (member.firstName || 'there') + ',\n\n';
}

const AGENT_SIGNOFF = '\n\nThank you,\nThe IT Help Desk';

function draftTwoSvAdded_(member, account, cfg) {
  return agentGreeting_(member) +
    'We have given ' + account.email + ' a short window to finish setting up ' +
    'two-step verification. Please sign in and complete setup within the next 7 days:\n\n' +
    '1. Go to https://myaccount.google.com/signinoptions/two-step-verification\n' +
    '2. Choose "Get started" and follow the prompts to add your phone or a security key.\n\n' +
    'Once you have enrolled, the window closes on its own. If it expires before you ' +
    'finish, reply here and we will help.' + AGENT_SIGNOFF;
}

function draftTwoSvAlready_(member, account, cfg) {
  return agentGreeting_(member) +
    'Your account ' + account.email + ' already has a window open to finish ' +
    'two-step verification, so nothing more is needed from us. Please sign in and ' +
    'complete setup at https://myaccount.google.com/signinoptions/two-step-verification. ' +
    'If you run into an error, reply here with what you see.' + AGENT_SIGNOFF;
}

function draftAccountExists_(member, email) {
  return agentGreeting_(member) +
    'We found an existing account for you: ' + email + '. If you are unable to ' +
    'sign in to it, reply here and a member of the help desk will assist.' + AGENT_SIGNOFF;
}

function draftAccountCreated_(member, cfg) {
  return agentGreeting_(member) +
    'Your email account has been created. Sign-in instructions have been sent ' +
    'separately to the contact email address on your CAP member record. If it ' +
    'does not arrive within a few minutes, check your spam folder, then reply ' +
    'here.' + AGENT_SIGNOFF;
}
