/**
 * helpdesk-agent/Ranking.gs — which of a member's accounts the agent acts on.
 *
 * PARITY: the ranking and the retired-twin filter are run against src/'s and
 * admin-webapp's copies over generated account sets and must agree on every one,
 * so the agent never parks a dead twin in the 2SV group while the live one stays
 * locked out. DECISIONS: the live-twin guard, the one thing the agent adds.
 *
 * All members, addresses and CAPIDs here are synthetic. Generated sets use a
 * fixed-seed PRNG so a failure is reproducible.
 *
 * Run: npm test
 */
const fs = require('fs');
const path = require('path');
const { loadModule, makeLogger, makeChecker } = require('./helpers/apps-script');

const { section, check, done } = makeChecker();
const ROOT = path.join(__dirname, '..');
const APP = path.join(ROOT, 'helpdesk-agent');

const agent = new Function(
  fs.readFileSync(path.join(APP, 'Ranking.gs'), 'utf8') +
  '\nconst AGENT_CAPID_RE = /^\\d{5,7}$/;\n' +
  'return { agentChooseAccount_, agentCapidsFromUser_, agentCanonicalLocal_, agentResolveFromAccounts_, agentNeverLoggedIn_ };'
)();

const srcGuard = loadModule(
  path.join(ROOT, 'src', 'accounts-and-groups', 'DuplicateAccountGuard.gs'),
  { Logger: makeLogger().logger, AdminDirectory: {} },
  ['chooseAuthoritativeAccount_', 'provisioningCapidsFromUser_', 'dupGuardNeverLoggedIn_']
);
const adminAccounts = loadModule(path.join(ROOT, 'admin-webapp', 'Accounts.gs'), {
  Logger: makeLogger().logger, ADMIN_CONFIG: {}, ADM_CAPID_RE: /^\d{5,7}$/,
  AdminDirectory: {}, admDirectoryUser_: () => null, admBuildMemberRecord_: () => null,
  admSearchMembersByName_: () => [], ADM_SEARCH_LIMIT: 25, console: console
}, ['admChooseAuthoritativeAccount_', 'admCapidsFromUser_']);

// ---- a tiny deterministic PRNG --------------------------------------------
let seed = 20261209;
const rnd = () => { seed = (seed * 1664525 + 1013904223) % 4294967296; return seed / 4294967296; };
const pick = (xs) => xs[Math.floor(rnd() * xs.length)];

const DAY = 24 * 60 * 60 * 1000;
const NOW = Date.parse('2026-12-09T12:00:00Z');
const iso = (msAgo) => new Date(NOW - msAgo).toISOString();

function randomAccount(i) {
  const local = pick(['dana.okonkwo', 'dana.okonkwo.2', 'okonkwo.dana', 'd.okonkwo', 'dana-okonkwo']);
  const domain = pick(['example.org', 'legacy.example.net']);
  const never = rnd() < 0.35;
  return {
    email: local + '@' + domain,
    suspended: rnd() < 0.25,
    neverSignedIn: never,
    // Includes the epoch, which Google returns for "never" instead of omitting it.
    lastLogin: never ? pick([null, '1970-01-01T00:00:00.000Z']) : iso(Math.floor(rnd() * 400) * DAY),
    // A handful of equal timestamps so the later tiebreakers actually run.
    created: iso(pick([10, 10, 50, 200, 900]) * DAY)
  };
}

// ============================================================================
section('PARITY: the ranking picks the same account as src/ and admin-webapp');
// ============================================================================

let disagreeSrc = 0, disagreeAdmin = 0, trials = 0;
for (let n = 0; n < 600; n++) {
  const accounts = [];
  // Distinct addresses only (a directory cannot hold two of the same). Local parts
  // are drawn WITHOUT an index so rules 4 and 5 (canonical name, collision suffix)
  // can each be the deciding rule, not just the last one standing.
  const seen = {};
  for (let i = 0, k = 2 + Math.floor(rnd() * 3); i < k; i++) {
    const a = randomAccount(i);
    if (!seen[a.email]) { seen[a.email] = true; accounts.push(a); }
  }
  if (accounts.length < 2) { n--; continue; }
  const canon = pick(['dana.okonkwo', '', 'someone.else']);
  const domain = pick(['@example.org', 'example.org', '']);
  const mine = agent.agentChooseAccount_(accounts, canon, domain).email;
  if (srcGuard.chooseAuthoritativeAccount_(accounts, canon, domain).email !== mine) disagreeSrc++;
  if (adminAccounts.admChooseAuthoritativeAccount_(accounts, canon, domain).email !== mine) disagreeAdmin++;
  trials++;
}
check('600 generated sets: disagreements with src/', disagreeSrc, 0);
check('600 generated sets: disagreements with admin-webapp/', disagreeAdmin, 0);
check('empty list chooses nothing, as src/ does', agent.agentChooseAccount_([], '', ''), null);

check('epoch and missing both mean "never signed in", as in src/',
  ['', null, '1970-01-01T00:00:00.000Z', '2026-01-01T00:00:00Z']
    .map(v => [agent.agentNeverLoggedIn_(v), srcGuard.dupGuardNeverLoggedIn_(v)]),
  [[true, true], [true, true], [true, true], [false, false]]);

// ============================================================================
section('PARITY: a retired twin does not count as carrying the CAPID');
// ============================================================================

const retired = { type: 'custom', customType: 'duplicate_retired_capid', value: '300001' };
const users = [
  { externalIds: [{ type: 'organization', value: '300001' }] },
  { externalIds: [retired] },
  { externalIds: [retired, { type: 'organization', value: '300002' }] },
  { externalIds: [{ type: 'custom', customType: 'other', value: '300003' }] },
  { employeeId: '300004' },
  { employeeId: 'abc', externalIds: [{ type: 'organization', value: '12' }] },
  { externalIds: [{ type: 'organization', value: ' 300005 ' }] },
  {}
];
users.forEach((u, i) => {
  const mine = agent.agentCapidsFromUser_(u).sort();
  check('user ' + i + ' agrees with src/ and admin-webapp/',
    [mine, mine],
    [srcGuard.provisioningCapidsFromUser_(u).sort(), adminAccounts.admCapidsFromUser_(u).sort()]);
});
check('the retired marker alone yields no CAPID', agent.agentCapidsFromUser_({ externalIds: [retired] }), []);

// ============================================================================
section('DECISIONS: the live-twin guard');
// ============================================================================

const cfg = { EMAIL_DOMAIN: '@example.org', LIVE_TWIN_DAYS: 30 };
const member = { firstName: 'Dana', lastName: 'Okonkwo' };
const acct = (o) => Object.assign({
  email: 'dana.okonkwo@example.org', suspended: false, neverSignedIn: false,
  lastLogin: iso(2 * DAY), created: iso(500 * DAY)
}, o);
const resolve = (accounts) => agent.agentResolveFromAccounts_(accounts, member, cfg, NOW);

check('canonical name derives from the member record',
  agent.agentCanonicalLocal_({ firstName: 'Mary Ann', lastName: 'Lee' }), 'maryann.lee');
check('no accounts -> nothing chosen', resolve([]).chosen, null);
check('one account -> that account, no others',
  [resolve([acct()]).chosen.email, resolve([acct()]).others], ['dana.okonkwo@example.org', []]);

const live = acct({ email: 'dana.okonkwo@example.org', lastLogin: iso(1 * DAY) });
const deadNever = acct({ email: 'okonkwo.dana@example.org', neverSignedIn: true, lastLogin: null });
const deadSuspended = acct({ email: 'd.okonkwo@example.org', suspended: true, lastLogin: iso(5 * DAY) });
const stale = acct({ email: 'dana.okonkwo.2@example.org', lastLogin: iso(200 * DAY) });
const alsoLive = acct({ email: 'dana.okonkwo.3@example.org', lastLogin: iso(10 * DAY) });

check('a never-signed-in twin is just the dead twin: pick the live one, list the other',
  [resolve([deadNever, live]).chosen.email, resolve([deadNever, live]).others],
  ['dana.okonkwo@example.org', ['okonkwo.dana@example.org']]);
check('a suspended twin never blocks the pick, however recent its login',
  resolve([deadSuspended, live]).chosen.email, 'dana.okonkwo@example.org');
check('a stale twin (last login long ago) does not block the pick',
  resolve([stale, live]).chosen.email, 'dana.okonkwo@example.org');
check('a second ACTIVE account used within the window -> decline to choose',
  resolve([alsoLive, live]).chosen, null);
check('...and the accounts are still reported so the human sees both',
  resolve([alsoLive, live]).accounts.length, 2);
check('the window is configurable: 5 days makes the same twin stale',
  agent.agentResolveFromAccounts_([alsoLive, live], member, { EMAIL_DOMAIN: '@example.org', LIVE_TWIN_DAYS: 5 }, NOW).chosen.email,
  'dana.okonkwo@example.org');

// The scenario the whole port exists for: the canonically-named twin is the dead one.
const canonicalButDead = acct({ email: 'dana.okonkwo@example.org', neverSignedIn: true, lastLogin: null });
const usedButOddlyNamed = acct({ email: 'dana.okonkwo.2@example.org', lastLogin: iso(3 * DAY) });
check('the canonical name does not win over the account actually used',
  resolve([canonicalButDead, usedButOddlyNamed]).chosen.email, 'dana.okonkwo.2@example.org');

done();
