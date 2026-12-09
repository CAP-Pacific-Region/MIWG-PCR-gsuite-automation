/***********************************************
 * File: Approval.gs
 * Description: Turns a staff member's "/approve" note into an approved plan, and
 * re-checks that plan against live state before anything may act on it.
 * Author: Maj Isaac Wilson IV, California Wing
 * Version: 0.4.0
 * Date: 2026-12-09
 * Changes: 0.4.0 — initial version (Phase 2 steps 1-3). Executes nothing.
 ***********************************************/

/**
 * HOW APPROVAL WORKS, AND WHY IT IS A NOTE
 *
 * The agent stages a plan and tells staff exactly what to type: a private note
 * reading `/approve <plan id>`. A requester cannot write a staff note, so the
 * approval cannot be forged by whoever filed the ticket; the note's author is a
 * HESK staff user, recorded on the ledger row, so the audit trail names a person.
 *
 * An approval is honoured only if ALL of:
 *   - the note is by a staff user who is ACTIVE and is not the agent itself;
 *   - when HESK_APPROVER_IDS is set, that user is on it;
 *   - the note is exactly `/approve <id>` — nothing else in it — where <id> matches
 *     THIS staged plan (a stale or mistyped id approves nothing);
 *   - the note postdates the staging (an earlier note cannot approve a later plan).
 *
 * APPROVAL IS NOT EXECUTION, AND NOT A REPLAY. A plan can sit staged for hours; the
 * member may enroll, be suspended, become an admin, or the ticket be resolved by a
 * colleague in the meantime. So after an approval is claimed, the agent re-runs the
 * WHOLE planner against live state and requires the same plan id back. Anything
 * else makes the plan `stale` and tells staff, with nothing done. The stored plan is
 * a record of what the approver saw — never an instruction to carry out.
 *
 * Phase 2 steps 1-3 stop at "approved and still valid". Executing it is step 4.
 */

/** The actions that wait for a human. 'escalate' and 'skip' are never staged. */
const AGENT_APPROVABLE_ACTIONS = ['add-2sv-group', 'create-account', 'reply-only'];

/** 32-bit FNV-1a, as 8 hex digits. A fingerprint, not a secret. */
function agentFnv1a_(text) {
  let h = 0x811c9dc5;
  for (let i = 0; i < text.length; i++) {
    h ^= text.charCodeAt(i);
    h = Math.imul(h, 0x01000193) >>> 0;
  }
  return ('00000000' + h.toString(16)).slice(-8);
}

/**
 * Identifies WHAT would be done, to WHOM, and nothing else. Reply wording and
 * confidence are deliberately left out: rewording a draft must not invalidate an
 * approval, but changing the target account, group or action must.
 */
function agentPlanId_(plan) {
  return agentFnv1a_([plan.action, plan.capid, plan.account, plan.group]
    .map(function (v) { return String(v || '').trim().toLowerCase(); }).join('|'));
}

/**
 * The plan id in an approval note, or '' if the note is not exactly an approval.
 * HTML and quoted text are stripped first, so a quoted old approval does not count.
 */
function agentParseApproval_(message) {
  const m = /^\/approve\s+([0-9a-f]{8})$/i.exec(agentPlainText_(message).trim());
  return m ? m[1].toLowerCase() : '';
}

/**
 * Finds the first valid approval among a ticket's notes.
 *
 * @param {Array<{id, who, dt, message}>} notes - oldest first
 * @param {Object} cfg
 * @param {{created_at: string}} row - the staged ledger row
 * @param {Object} plan - the staged plan
 * @param {function(string): ({id, name, active}|null)} lookupUser
 * @returns {{approval: ({approverId: number, approverName: string, noteId: number}|null),
 *   ignored: Array<string>}} ignored explains each approval-shaped note NOT honoured
 */
function agentFindApproval_(notes, cfg, row, plan, lookupUser) {
  const wanted = agentPlanId_(plan);
  const ignored = [];

  for (let i = 0; i < notes.length; i++) {
    const n = notes[i];
    const token = agentParseApproval_(n.message);
    if (!token) continue;
    const label = 'note ' + n.id + ': ';

    if (Number(n.who) === Number(cfg.HESK_AGENT_USER_ID)) { ignored.push(label + 'written by the agent'); continue; }
    if (token !== wanted) { ignored.push(label + 'plan id does not match'); continue; }
    if (String(n.dt) < String(row.created_at)) { ignored.push(label + 'predates the staging'); continue; }

    const user = lookupUser(n.who);
    if (!user) { ignored.push(label + 'author is not a staff user'); continue; }
    if (String(user.active) !== '1') { ignored.push(label + 'author is not active'); continue; }
    if (cfg.APPROVER_IDS.length && cfg.APPROVER_IDS.indexOf(Number(n.who)) === -1) {
      ignored.push(label + 'author is not an allowed approver');
      continue;
    }

    return {
      approval: { approverId: Number(n.who), approverName: user.name || '', noteId: Number(n.id) },
      ignored: ignored
    };
  }
  return { approval: null, ignored: ignored };
}

/**
 * Re-plans a ticket from live state and compares it with the plan that was staged.
 *
 * @returns {{ok: boolean, detail: string}} ok only when the same plan id comes back
 */
function agentRevalidate_(cfg, io, ticketId, stagedPlan) {
  const t = heskFetchTicket_(io.conn, cfg, ticketId);
  if (!t) return { ok: false, detail: 'ticket-missing' };
  // 3 = Resolved in HESK. A colleague who has already closed it has dealt with it.
  if (String(t.status) === '3') return { ok: false, detail: 'ticket-closed' };

  const ticket = {
    id: t.id, trackid: t.trackid, name: t.name, email: t.email,
    category: Number(t.category), subject: t.subject, message: t.message
  };
  const now = planTicket_(ticket, classifyTicket_(ticket, cfg), io.deps, cfg);

  if (now.action !== stagedPlan.action || agentPlanId_(now) !== agentPlanId_(stagedPlan)) {
    return { ok: false, detail: 'now: ' + now.action + ' (' + now.reason + ')' };
  }
  return { ok: true, detail: '' };
}

/**
 * One pass over staged and approved plans. Writes only to the ledger and to ticket
 * notes; changes nothing in Workspace.
 *
 * Staged rows: look for a valid approval; if found, CLAIM it (staged -> approved)
 * and revalidate. Approved rows: revalidate again, so a plan that went bad while
 * waiting for step 4's executor does not linger as approved.
 *
 * Does nothing in dry-run, which promises to write nothing anywhere.
 *
 * @param {Object} cfg
 * @param {{conn: Object, deps: Object}} io
 * @returns {{approved: number, stale: number, waiting: number, ignored: number, errors: number}}
 */
function processApprovals_(cfg, io) {
  const summary = { approved: 0, stale: 0, waiting: 0, ignored: 0, errors: 0 };
  if (cfg.MODE === 'dry-run') return summary;

  const goStale = function (row, from, detail) {
    if (heskTransition_(io.conn, cfg, row.ticket_id, from, 'stale', { detail: detail })) {
      summary.stale++;
      heskPostNote_(io.conn, cfg, row.ticket_id,
        '[Help desk agent] The approved plan is no longer valid, so NOTHING was done.' +
        ' Why: ' + detail + '. A person needs to look at this ticket.');
    }
  };

  heskFetchLedger_(io.conn, cfg, 'staged').forEach(function (row) {
    try {
      let plan;
      try { plan = JSON.parse(row.plan_json); } catch (e) { plan = null; }
      if (!plan) { goStale(row, 'staged', 'unreadable-plan'); return; }
      if (AGENT_APPROVABLE_ACTIONS.indexOf(plan.action) === -1) return;

      const found = agentFindApproval_(
        heskFetchNotes_(io.conn, cfg, row.ticket_id), cfg, row, plan,
        function (id) { return heskFetchStaffUser_(io.conn, cfg, id); });
      summary.ignored += found.ignored.length;
      found.ignored.forEach(function (why) {
        console.log('Approval ignored on ' + row.trackid + ' — ' + why);
      });
      if (!found.approval) return;

      // The claim. If it returns false another run got there first: do nothing.
      const a = found.approval;
      if (!heskTransition_(io.conn, cfg, row.ticket_id, 'staged', 'approved',
          { approvedBy: a.approverId, approvalNoteId: a.noteId })) return;
      summary.approved++;

      const check = agentRevalidate_(cfg, io, row.ticket_id, plan);
      if (!check.ok) { goStale(row, 'approved', check.detail); return; }

      heskPostNote_(io.conn, cfg, row.ticket_id,
        '[Help desk agent] Approval from ' + (a.approverName || 'staff user ' + a.approverId) +
        ' accepted and the plan re-checked against live state. Execution is not enabled yet, ' +
        'so nothing has been done.');
    } catch (err) {
      summary.errors++;
      console.error('Approval handling failed for ' + row.trackid + ': ' + err.message);
    }
  });

  heskFetchLedger_(io.conn, cfg, 'approved').forEach(function (row) {
    try {
      let plan;
      try { plan = JSON.parse(row.plan_json); } catch (e) { plan = null; }
      if (!plan) { goStale(row, 'approved', 'unreadable-plan'); return; }
      const check = agentRevalidate_(cfg, io, row.ticket_id, plan);
      if (check.ok) summary.waiting++;
      else goStale(row, 'approved', check.detail);
    } catch (err) {
      summary.errors++;
      console.error('Revalidation failed for ' + row.trackid + ': ' + err.message);
    }
  });

  return summary;
}
