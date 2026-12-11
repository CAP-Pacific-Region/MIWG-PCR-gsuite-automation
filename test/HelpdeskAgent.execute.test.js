/**
 * helpdesk-agent/Execute.gs — carrying out an approved plan.
 *
 * The first code in the project that changes Workspace, so it is tested against what
 * must NEVER happen as much as what must: nothing executes outside execute mode,
 * nothing executes from a plan that went stale, no group but this tenant's 2SV setup
 * group can be touched, a failure is retried a bounded number of times and then
 * handed to a human, and the manifest cannot quietly gain a scope.
 *
 * HESK is faked in memory (test/helpers/helpdesk-fake-db.js); Google is faked by
 * `deps`. All members, addresses and CAPIDs here are synthetic.
 *
 * Run: npm test
 */
const fs = require('fs');
const path = require('path');
const { makeChecker } = require('./helpers/apps-script');
const { makeDb } = require('./helpers/helpdesk-fake-db');

const { section, check, done } = makeChecker();
const APP = path.join(__dirname, '..', 'helpdesk-agent');

const source = ['Config.gs', 'Classifier.gs', 'Planner.gs', 'Eligibility.gs', 'Approval.gs', 'Execute.gs', 'Reply.gs', 'Hesk.gs', 'Main.gs']
  .map(f => fs.readFileSync(path.join(APP, f), 'utf8')).join('\n');
const names = ['agentPlanId_', 'processApprovals_', 'agentExecutePlan_', 'AGENT_WRITING_MODES',
  'AGENT_EXECUTABLE_ACTIONS', 'AGENT_MAX_ATTEMPTS'];
const mod = new Function('console', source + '\n; return { ' + names.join(', ') + ' };')(
  { log() {}, error() {} }
);

const AGENT = 9;
const GROUP = 'ca.2sv-setup@example.org';
const ACCOUNT = 'dana.okonkwo@example.org';
const cfgFor = (mode) => ({
  MODE: mode, TABLE_PREFIX: 'hesk_', CATEGORY_2SV: 5, CATEGORY_ACCOUNT: 6,
  HESK_AGENT_USER_ID: AGENT, BATCH_SIZE: 10, POPULATION: 'seniors',
  TWO_SV_GROUP: GROUP, ESCALATES_UNMATCHED: true, APPROVER_IDS: []
});
const exec = cfgFor('execute');

// ---- fixtures ---------------------------------------------------------------
const senior = { capid: '100001', type: 'SENIOR', status: 'ACTIVE', firstName: 'Dana', lastName: 'Okonkwo' };
const acct = (o) => Object.assign({ email: ACCOUNT, suspended: false, admin: false, enrolledIn2Sv: false }, o);

/** Google, faked: a real membership set, and every write recorded. */
function google(o) {
  o = o || {};
  const members = new Set(o.alreadyIn ? [ACCOUNT] : []);
  const calls = [];
  let failures = o.addFailsTimes || 0;
  const a = o.account || acct();
  return {
    members, calls,
    deps: {
      findMembersByEmail: () => [senior],
      resolveAccount: () => ({ accounts: [a], chosen: a, others: [] }),
      eligibleForAccount: () => ({ eligible: true, reason: '' }),
      inGroup: (g, e) => (o.verifyFails && calls.length > 0) ? false : members.has(e),
      addToGroup: (g, e) => {
        calls.push([g, e]);
        if (failures > 0) { failures--; throw new Error(o.addError || 'Backend Error'); }
        if (members.has(e)) return 'already';
        members.add(e);
        return 'added';
      }
    }
  };
}

const plan = (o) => Object.assign({
  action: 'add-2sv-group', reason: 'enroll-window', capid: '100001', account: ACCOUNT,
  group: GROUP, alsoHas: [], reply: 'draft', confidence: 'high'
}, o);
const PLAN_ID = mod.agentPlanId_(plan());

function world(o) {
  o = o || {};
  return makeDb({
    tickets: { 11: { id: '11', trackid: 'AAA-111', name: 'x', email: 'dana@personal.example',
      category: '5', subject: 'help', message: 'm', dt: '2026-12-09 08:00:00', status: '0' } },
    users: { 7: { id: 7, name: 'Pat Lindqvist', active: '1' }, 9: { id: 9, name: 'Help Desk Agent', active: '1' } },
    ledger: [{ ticket_id: 11, instance: 'seniors', trackid: 'AAA-111', state: o.state || 'staged',
      plan_json: JSON.stringify(o.plan || plan()), created_at: '2026-12-09 09:00:00', attempts: o.attempts || 0 }],
    notes: o.state === 'approved' ? [] :
      [{ id: 500, ticket: 11, who: 7, dt: '2026-12-09 10:00:00', message: '/approve ' + mod.agentPlanId_(o.plan || plan()) }]
  });
}
const run = (w, g, c) => mod.processApprovals_(c || exec, { conn: w, deps: g.deps });
const row = (w) => w.db.ledger[0];
const agentNotes = (w) => w.db.notes.filter(n => n.who === AGENT).map(n => n.message);

// ============================================================================
section('Execute mode: an approved plan that re-checks clean is carried out');
// ============================================================================

{
  const w = world(), g = google();
  const s = run(w, g);
  check('summary', [s.approved, s.executed, s.errors], [1, 1, 0]);
  check('the account is now in the 2SV setup group, and ONLY that group was written',
    [Array.from(g.members), g.calls], [[ACCOUNT], [[GROUP, ACCOUNT]]]);
  check('ledger: executed, with who approved and what happened',
    [row(w).state, row(w).approved_by, row(w).detail], ['executed', 7, 'added']);
  const done_ = agentNotes(w).filter(m => /Added /.test(m));
  check('staff told exactly once what was done', done_.length, 1);
  check('...and that the requester reply follows',
    /reply to the requester follows/.test(done_[0]) && done_[0].indexOf(ACCOUNT) !== -1, true);

  const again = run(w, g);
  check('a later pass does nothing more: no second write, no second note',
    [g.calls.length, agentNotes(w).filter(m => /Added /.test(m)).length, again.executed], [1, 1, 0]);
}

check('already a member by the time it runs -> success, reported honestly',
  (() => {
    // Revalidation sees them NOT in the group; someone adds them before our write.
    const w = world(), g = google();
    g.deps.addToGroup = (grp, e) => { g.members.add(e); g.calls.push([grp, e]); return 'already'; };
    run(w, g);
    return [row(w).state, row(w).detail, agentNotes(w).some(m => /was already in/.test(m))];
  })(), ['executed', 'already', true]);

// ============================================================================
section('Nothing executes outside execute mode');
// ============================================================================

{
  const w = world(), g = google();
  const s = run(w, g, cfgFor('stage'));
  check('stage mode: approved and re-checked, but NOT carried out',
    [row(w).state, g.calls.length, s.executed, s.waiting], ['approved', 0, 0, 1]);
  check('...and staff are told it is not in execute mode',
    agentNotes(w).some(m => /not in execute mode/.test(m)), true);
}
{
  const w = world(), g = google();
  run(w, g, cfgFor('dry-run'));
  check('dry-run: no writes at all', [w.db.writes.length, g.calls.length], [0, 0]);
}
check('only stage and execute may write the ledger',
  mod.AGENT_WRITING_MODES, ['stage', 'execute']);
check('only these two are executable', mod.AGENT_EXECUTABLE_ACTIONS, ['add-2sv-group', 'reply-only']);

{
  const w = world({ plan: plan({ action: 'create-account', reason: 'eligible-no-account', group: '', account: '' }) });
  w.db.tickets[11].category = '6';   // an account request, so revalidation also plans create-account
  const g = google();
  g.deps.resolveAccount = () => ({ accounts: [], chosen: null, others: [] });
  const s = run(w, g);
  check('an approved plan that is not executable waits instead (create-account)',
    [row(w).state, g.calls.length, s.waiting], ['approved', 0, 1]);
}

// ============================================================================
section('A plan that went bad is never executed');
// ============================================================================

{
  const w = world({ state: 'approved' });
  const g = google({ account: acct({ enrolledIn2Sv: true }) });
  run(w, g);
  check('enrolled meanwhile -> stale, and NO write', [row(w).state, g.calls.length], ['stale', 0]);
}
{
  const w = world({ state: 'approved' });
  const g = google({ account: acct({ admin: true }) });
  run(w, g);
  check('account became an admin -> stale, and NO write', [row(w).state, g.calls.length], ['stale', 0]);
}
{
  const w = world({ state: 'approved' });
  w.db.tickets[11].status = '3';
  const g = google();
  run(w, g);
  check('ticket already resolved by a colleague -> stale, and NO write', [row(w).state, g.calls.length], ['stale', 0]);
}

// ============================================================================
section('The write itself is guarded');
// ============================================================================

const thrown = (fn) => { try { fn(); return ''; } catch (e) { return e.message; } };
{
  const g = google();
  check('refuses any group that is not this tenant\'s 2SV setup group',
    /not this tenant/.test(thrown(() => mod.agentExecutePlan_(exec, { deps: g.deps }, plan({ group: 'ca.all@example.org' })))), true);
  check('...and made no call', g.calls.length, 0);
  check('refuses when no 2SV group is configured',
    /not this tenant/.test(thrown(() => mod.agentExecutePlan_(Object.assign({}, exec, { TWO_SV_GROUP: '' }), { deps: g.deps }, plan()))), true);
  check('refuses an action that is not executable',
    /not executable/.test(thrown(() => mod.agentExecutePlan_(exec, { deps: g.deps }, plan({ action: 'create-account' })))), true);
  check('refuses a plan with no account',
    /no account/.test(thrown(() => mod.agentExecutePlan_(exec, { deps: g.deps }, plan({ account: '' })))), true);
  check('none of those refusals wrote anything', g.calls.length, 0);
  check('group comparison ignores case',
    mod.agentExecutePlan_(exec, { deps: g.deps }, plan({ group: GROUP.toUpperCase() })), 'added');
}

// ============================================================================
section('Failure: verified, bounded, then handed to a human');
// ============================================================================

{
  const w = world(), g = google({ verifyFails: true });
  const s = run(w, g);
  check('an add that cannot be read back is an ERROR, not a success',
    [row(w).state, s.executed, s.errors, row(w).attempts], ['approved', 0, 1, 1]);
  check('...with the reason recorded', /could not be confirmed/.test(row(w).detail), true);
  check('...and no "added" note', agentNotes(w).some(m => /Added /.test(m)), false);
}
{
  const w = world(), g = google({ addFailsTimes: 99, addError: 'Not Authorized to access this resource' });
  for (let i = 0; i < 6; i++) run(w, g);
  check('a persistent error is attempted exactly the maximum number of times',
    g.calls.length, mod.AGENT_MAX_ATTEMPTS);
  check('...then goes failed', row(w).state, 'failed');
  check('...with the last error recorded', /Not Authorized/.test(row(w).detail), true);
  const fail = agentNotes(w).filter(m => /Could not carry out/.test(m));
  check('...and staff told exactly once', fail.length, 1);
  check('...and nothing is attempted after failing', (run(w, g), g.calls.length), mod.AGENT_MAX_ATTEMPTS);
}
{
  const w = world(), g = google({ addFailsTimes: 1 });
  run(w, g); run(w, g);
  check('a transient error is retried and then succeeds',
    [row(w).state, row(w).attempts, Array.from(g.members)], ['executed', 2, [ACCOUNT]]);
}

// ============================================================================
section('The manifest cannot quietly gain a scope');
// ============================================================================

{
  const manifest = JSON.parse(fs.readFileSync(path.join(APP, 'appsscript.json'), 'utf8'));
  // Only comparison RESULTS (booleans) are handed to check(), never the list or its
  // length: the helper logs what it is given, and anything derived from a property
  // literally named oauthScopes trips CodeQL's clear-text-logging rule even though
  // these are public scope URLs.
  const expected = [
    'https://www.googleapis.com/auth/admin.directory.group.member',
    'https://www.googleapis.com/auth/admin.directory.user.readonly',
    'https://www.googleapis.com/auth/drive.readonly',
    'https://www.googleapis.com/auth/script.external_request',
    'https://www.googleapis.com/auth/script.scriptapp',
    'https://www.googleapis.com/auth/script.send_mail',
    'https://www.googleapis.com/auth/spreadsheets'
  ];
  // A literal true/false chosen by a condition, so nothing derived from the manifest
  // reaches the logging helper as data.
  const flag = (condition) => (condition ? true : false);
  const granted = new Set(manifest.oauthScopes);
  check('every expected scope is present', flag(expected.every(s => granted.has(s))), true);
  check('and no other scope has been added (same count)', flag(manifest.oauthScopes.length === expected.length), true);
  check('no scope can create, edit or delete an account',
    flag(manifest.oauthScopes.some(s => /admin\.directory\.user$/.test(s))), false);
}

done();
