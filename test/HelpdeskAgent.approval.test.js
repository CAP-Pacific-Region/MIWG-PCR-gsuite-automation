/**
 * helpdesk-agent/ — ledger state machine, approval reader, and the re-plan guard.
 *
 * WHAT THIS PROVES: the decisions around an approval. Who may approve, that an
 * approval claims a plan exactly once, that a plan which went bad while waiting is
 * made stale instead of honoured, and that nothing is written in dry-run. The HESK
 * schema is faked by a small in-memory database that applies the ledger's
 * conditional UPDATE the way MySQL would — so the claim is exercised, not assumed.
 * Verifying the real SQL is a staging step (helpdesk-agent/README.md).
 *
 * Nothing here executes an action: steps 1-3 stop at "approved and still valid".
 *
 * All members, addresses and CAPIDs here are synthetic.
 *
 * Run: npm test
 */
const fs = require('fs');
const path = require('path');
const { makeChecker } = require('./helpers/apps-script');

const { section, check, done } = makeChecker();
const APP = path.join(__dirname, '..', 'helpdesk-agent');

const source = ['Classifier.gs', 'Planner.gs', 'Eligibility.gs', 'Approval.gs', 'Hesk.gs', 'Main.gs']
  .map(f => fs.readFileSync(path.join(APP, f), 'utf8')).join('\n');
const names = ['agentPlanId_', 'agentParseApproval_', 'agentFindApproval_', 'agentNoteText_',
  'heskTransition_', 'processApprovals_', 'heskRecordPlan_'];
const mod = new Function('console', source + '\n; return { ' + names.join(', ') + ' };')(
  { log() {}, error() {} }
);

const AGENT = 9;           // the agent's own HESK staff id
const cfg = {
  MODE: 'stage', TABLE_PREFIX: 'hesk_', CATEGORY_2SV: 5, CATEGORY_ACCOUNT: 6,
  HESK_AGENT_USER_ID: AGENT, BATCH_SIZE: 10, POPULATION: 'seniors',
  TWO_SV_GROUP: 'ca.2sv-setup@example.org', ESCALATES_UNMATCHED: true,
  APPROVER_IDS: []
};

// ---- in-memory HESK ---------------------------------------------------------
function makeDb(seed) {
  const db = Object.assign({ tickets: {}, notes: [], users: {}, ledger: [], writes: [] }, seed);
  let noteId = 1000;

  const rowsFor = (sql, p) => {
    if (/FROM hesk_agent_actions/.test(sql)) {
      return db.ledger.filter(r => r.instance === p[0] && r.state === p[1])
        .map(r => ({ ticket_id: String(r.ticket_id), trackid: r.trackid, plan_json: r.plan_json, created_at: r.created_at }));
    }
    if (/FROM hesk_notes/.test(sql)) {
      return db.notes.filter(n => n.ticket === p[0])
        .map(n => ({ id: String(n.id), who: String(n.who), dt: n.dt, message: n.message }));
    }
    if (/FROM hesk_users/.test(sql)) {
      const u = db.users[p[0]];
      return u ? [{ id: String(u.id), name: u.name, active: u.active }] : [];
    }
    if (/FROM hesk_tickets WHERE id = \?/.test(sql)) {
      const t = db.tickets[p[0]];
      return t ? [Object.assign({}, t)] : [];
    }
    throw new Error('fake db: unhandled query ' + sql);
  };

  return {
    db,
    prepareStatement(sql) {
      const params = [];
      const bind = (i, v) => { params[i - 1] = v; };
      return {
        setInt: bind, setString: bind, close() {},
        executeQuery() {
          const rows = rowsFor(sql, params);
          let i = -1;
          const cols = rows.length ? Object.keys(rows[0]) : [];
          return {
            getMetaData: () => ({ getColumnCount: () => cols.length, getColumnLabel: n => cols[n - 1] }),
            next: () => ++i < rows.length,
            getString: n => rows[i][cols[n - 1]],
            close() {}
          };
        },
        executeUpdate() {
          db.writes.push(sql.replace(/\s+/g, ' ').slice(0, 60));
          const note = /INSERT INTO hesk_notes/.test(sql);
          if (note) {
            db.notes.push({ id: ++noteId, ticket: params[0], who: params[1], dt: '2026-12-09 12:00:00', message: params[2] });
            return 1;
          }
          const m = /^UPDATE hesk_agent_actions SET (.+) WHERE ticket_id = \? AND instance = \? AND state = \?$/.exec(sql);
          if (!m) throw new Error('fake db: unhandled update ' + sql);
          let k = 0;
          const set = {};
          m[1].split(', ').forEach(a => {
            const col = a.split(' = ')[0];
            set[col] = /\?/.test(a) ? params[k++] : '(now)';
          });
          const [tid, inst, from] = [params[k], params[k + 1], params[k + 2]];
          const row = db.ledger.find(r => r.ticket_id === tid && r.instance === inst && r.state === from);
          if (!row) return 0;                      // the conditional UPDATE matched nothing
          Object.assign(row, set);
          return 1;
        }
      };
    }
  };
}

// ---- fixtures ---------------------------------------------------------------
const senior = { capid: '100001', type: 'SENIOR', status: 'ACTIVE', firstName: 'Dana', lastName: 'Okonkwo' };
const acct = (o) => Object.assign(
  { email: 'dana.okonkwo@example.org', suspended: false, admin: false, enrolledIn2Sv: false }, o);
const mkDeps = (o) => {
  o = o || {};
  const a = o.account || acct();
  return {
    findMembersByEmail: () => o.members || [senior],
    resolveAccount: () => ({ accounts: [a], chosen: a, others: [] }),
    inGroup: () => !!o.inGroup,
    eligibleForAccount: () => ({ eligible: true, reason: '' })
  };
};

const TICKET = { id: '11', trackid: 'AAA-111', name: 'x', email: 'dana@personal.example',
  category: '5', subject: 'help', message: 'm', dt: '2026-12-09 08:00:00', status: '0' };

/** A staged add-2sv-group plan, as the agent would have recorded it. */
function stagedPlan(o) {
  return Object.assign({
    action: 'add-2sv-group', reason: 'enroll-window', capid: '100001',
    account: 'dana.okonkwo@example.org', group: cfg.TWO_SV_GROUP, alsoHas: [],
    reply: 'draft', confidence: 'high'
  }, o);
}
const PLAN_ID = mod.agentPlanId_(stagedPlan());

function world(o) {
  o = o || {};
  const plan = o.plan || stagedPlan();
  return makeDb({
    tickets: o.noTicket ? {} : { 11: Object.assign({}, TICKET, o.ticket) },
    // The agent is itself an ACTIVE HESK staff user, as in a real install; only the
    // agent-self check stands between it and approving its own plans.
    users: Object.assign({ 7: { id: 7, name: 'Pat Lindqvist', active: '1' }, 9: { id: 9, name: 'Help Desk Agent', active: '1' } }, o.users),
    ledger: [{
      ticket_id: 11, instance: 'seniors', trackid: 'AAA-111', state: o.state || 'staged',
      plan_json: o.planJson != null ? o.planJson : JSON.stringify(plan), created_at: '2026-12-09 09:00:00'
    }],
    notes: o.notes || []
  });
}
const approvalNote = (o) => Object.assign(
  { id: 500, ticket: 11, who: 7, dt: '2026-12-09 10:00:00', message: '/approve ' + PLAN_ID }, o);
const run = (w, deps, c) => mod.processApprovals_(c || cfg, { conn: w, deps: deps || mkDeps() });
const state = (w) => w.db.ledger[0].state;

// ============================================================================
section('Plan id: what would be done, to whom — and nothing else');
// ============================================================================

check('stable for the same plan', mod.agentPlanId_(stagedPlan()), mod.agentPlanId_(stagedPlan()));
check('is 8 hex digits', /^[0-9a-f]{8}$/.test(PLAN_ID), true);
check('rewording the draft reply does not change it',
  mod.agentPlanId_(stagedPlan({ reply: 'something else', confidence: 'low' })), PLAN_ID);
check('a different account changes it', mod.agentPlanId_(stagedPlan({ account: 'x@example.org' })) !== PLAN_ID, true);
check('a different group changes it', mod.agentPlanId_(stagedPlan({ group: 'other@example.org' })) !== PLAN_ID, true);
check('a different action changes it', mod.agentPlanId_(stagedPlan({ action: 'reply-only' })) !== PLAN_ID, true);
check('case and whitespace do not',
  mod.agentPlanId_(stagedPlan({ account: ' Dana.Okonkwo@EXAMPLE.org ' })), PLAN_ID);

// ============================================================================
section('Approval note: exactly "/approve <id>", nothing else');
// ============================================================================

check('plain', mod.agentParseApproval_('/approve ' + PLAN_ID), PLAN_ID);
check('upper case id is normalised', mod.agentParseApproval_('/APPROVE ' + PLAN_ID.toUpperCase()), PLAN_ID);
check('HESK line break markup is tolerated', mod.agentParseApproval_('/approve ' + PLAN_ID + '<br />'), PLAN_ID);
check('extra words are not an approval', mod.agentParseApproval_('/approve ' + PLAN_ID + ' please'), '');
check('text before it is not an approval', mod.agentParseApproval_('ok /approve ' + PLAN_ID), '');
check('a quoted approval does not count', mod.agentParseApproval_('> /approve ' + PLAN_ID), '');
check('a short id is not an approval', mod.agentParseApproval_('/approve abc123'), '');
check('no id is not an approval', mod.agentParseApproval_('/approve'), '');

section('The staged note tells staff the exact line to type');
check('an approvable plan carries the approve line',
  mod.agentNoteText_(stagedPlan()).indexOf('/approve ' + PLAN_ID) !== -1, true);
check('an escalation carries none',
  /\/approve/.test(mod.agentNoteText_(stagedPlan({ action: 'escalate', reason: 'no-member-match' }))), false);

// ============================================================================
section('The state machine');
// ============================================================================

{
  const w = world();
  check('staged -> approved succeeds and records the approver',
    mod.heskTransition_(w, cfg, 11, 'staged', 'approved', { approvedBy: 7, approvalNoteId: 500 }), true);
  check('...state and approver are on the row',
    [state(w), w.db.ledger[0].approved_by, w.db.ledger[0].approval_note_id], ['approved', 7, 500]);
  check('a SECOND claim of the same row loses the race',
    mod.heskTransition_(w, cfg, 11, 'staged', 'approved', { approvedBy: 8, approvalNoteId: 501 }), false);
  check('...and does not overwrite the first approver', w.db.ledger[0].approved_by, 7);

  const thrown = (fn) => { try { fn(); return ''; } catch (e) { return e.message; } };
  check('executed -> staged is illegal',
    /Illegal ledger transition/.test(thrown(() => mod.heskTransition_(w, cfg, 11, 'executed', 'staged'))), true);
  check('skipped -> approved is illegal',
    /Illegal/.test(thrown(() => mod.heskTransition_(w, cfg, 11, 'skipped', 'approved'))), true);
  check('staged -> executed skips approval and is illegal',
    /Illegal/.test(thrown(() => mod.heskTransition_(w, cfg, 11, 'staged', 'executed'))), true);
  check('the detail is truncated to the column width',
    (mod.heskTransition_(w, cfg, 11, 'approved', 'stale', { detail: 'x'.repeat(400) }), w.db.ledger[0].detail.length), 255);
}

// ============================================================================
section('Approval: who may approve');
// ============================================================================

{
  const w = world({ notes: [approvalNote()] });
  const s = run(w);
  check('an active staff member\'s exact note approves the plan', [s.approved, state(w)], [1, 'approved']);
  check('the approver is recorded', [w.db.ledger[0].approved_by, w.db.ledger[0].approval_note_id], [7, 500]);
  check('the plan re-checked clean and is waiting for step 4', s.waiting, 1);
  check('the agent told staff the approval was accepted, naming them',
    w.db.notes.some(n => n.who === AGENT && /Pat Lindqvist/.test(n.message) && /nothing has been done/.test(n.message)), true);
}

check('no approval note -> nothing changes',
  (() => { const w = world(); const s = run(w); return [s.approved, state(w), w.db.writes.length]; })(),
  [0, 'staged', 0]);

check('a note by the AGENT itself never approves',
  (() => { const w = world({ notes: [approvalNote({ who: AGENT })] }); run(w); return state(w); })(), 'staged');
check('a note with the wrong plan id never approves',
  (() => { const w = world({ notes: [approvalNote({ message: '/approve deadbeef' })] }); run(w); return state(w); })(), 'staged');
check('a note from an INACTIVE staff user never approves',
  (() => { const w = world({ notes: [approvalNote()], users: { 7: { id: 7, name: 'Pat', active: '0' } } }); run(w); return state(w); })(), 'staged');
check('a note from an unknown user id never approves',
  (() => { const w = world({ notes: [approvalNote({ who: 42 })] }); run(w); return state(w); })(), 'staged');
check('a note written BEFORE the plan was staged never approves',
  (() => { const w = world({ notes: [approvalNote({ dt: '2026-12-09 08:30:00' })] }); run(w); return state(w); })(), 'staged');

{
  const only8 = Object.assign({}, cfg, { APPROVER_IDS: [8] });
  const w = world({ notes: [approvalNote()] });
  run(w, mkDeps(), only8);
  check('with an approver allow-list, staff NOT on it cannot approve', state(w), 'staged');

  const w2 = world({ notes: [approvalNote({ who: 8 })], users: { 8: { id: 8, name: 'Lee', active: '1' } } });
  run(w2, mkDeps(), only8);
  check('...and staff on it can', state(w2), 'approved');
}

check('the first VALID approval wins when an invalid one precedes it',
  (() => {
    const w = world({ notes: [approvalNote({ id: 400, who: AGENT }), approvalNote({ id: 401 })] });
    run(w);
    return [state(w), w.db.ledger[0].approval_note_id];
  })(), ['approved', 401]);

// ============================================================================
section('The re-plan guard: a plan that went bad while waiting is made stale');
// ============================================================================

function staleCase(label, o, deps, expectDetail) {
  const w = world(Object.assign({ notes: [approvalNote()] }, o));
  const s = run(w, deps);
  check(label + ' -> stale', [state(w), s.stale], ['stale', 1]);
  check(label + ' -> reason recorded', w.db.ledger[0].detail.indexOf(expectDetail) !== -1, true);
  check(label + ' -> staff told nothing was done',
    w.db.notes.some(n => n.who === AGENT && /NOTHING was done/.test(n.message)), true);
}
staleCase('member enrolled in 2SV meanwhile', {}, mkDeps({ account: acct({ enrolledIn2Sv: true }) }), 'already-enrolled-needs-human');
staleCase('account became an admin', {}, mkDeps({ account: acct({ admin: true }) }), 'account-is-admin');
staleCase('account was suspended', {}, mkDeps({ account: acct({ suspended: true }) }), 'account-suspended');
staleCase('a different account is now the one resolved', {}, mkDeps({ account: acct({ email: 'd.okonkwo@example.org' }) }), 'now: add-2sv-group');
staleCase('someone already added them to the group', {}, mkDeps({ inGroup: true }), 'now: reply-only');
staleCase('the sender no longer matches a member', {}, mkDeps({ members: [] }), 'no-member-match');
staleCase('a colleague already resolved the ticket', { ticket: { status: '3' } }, mkDeps(), 'ticket-closed');
staleCase('the ticket was deleted', { noTicket: true }, mkDeps(), 'ticket-missing');
staleCase('the stored plan is unreadable', { planJson: '{not json' }, mkDeps(), 'unreadable-plan');

check('an unreadable plan goes stale even with NO approval (it can never be approved)',
  (() => { const w = world({ planJson: 'garbage' }); run(w); return state(w); })(), 'stale');

{
  const w = world({ state: 'approved' });
  run(w, mkDeps({ account: acct({ enrolledIn2Sv: true }) }));
  check('an already-approved plan is re-checked every pass and goes stale if it went bad',
    state(w), 'stale');

  const ok = world({ state: 'approved' });
  const s = run(ok, mkDeps());
  check('...and is left alone, quietly, while it is still good', [state(ok), s.waiting, ok.db.notes.length], ['approved', 1, 0]);
}

// ============================================================================
section('Dry-run and hostile input');
// ============================================================================

{
  const w = world({ notes: [approvalNote()] });
  const s = run(w, mkDeps(), Object.assign({}, cfg, { MODE: 'dry-run' }));
  check('dry-run issues no writes and moves nothing', [w.db.writes.length, state(w), s.approved], [0, 'staged', 0]);
}

check('an approval note cannot be used to approve a plan on a DIFFERENT ticket id',
  // Notes are fetched per ticket, so a note on ticket 99 is invisible to ticket 11.
  (() => { const w = world({ notes: [approvalNote({ ticket: 99 })] }); run(w); return state(w); })(), 'staged');

check('a non-approvable action sitting in staged is never approved',
  (() => {
    const p = stagedPlan({ action: 'escalate', reason: 'x' });
    const w = world({ plan: p, notes: [approvalNote({ message: '/approve ' + mod.agentPlanId_(p) })] });
    run(w); return state(w);
  })(), 'staged');

done();
