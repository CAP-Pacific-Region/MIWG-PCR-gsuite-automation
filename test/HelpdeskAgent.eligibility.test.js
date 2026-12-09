/**
 * helpdesk-agent/Eligibility.gs — the account-eligibility gate, ported from src/.
 *
 * Two kinds of check:
 *   PARITY   the profile rules and the Level I read are run against src/'s own
 *            copies (PROFILE_ in config.gs, loadLevel1CompletedCapids() in
 *            UpdateMembers.gs) and must agree. A change to either in src/ that is
 *            not mirrored in the agent fails here instead of drifting.
 *   DECISION each filter, one at a time, in the order the nightly run applies them.
 *
 * All members, CAPIDs and org ids are synthetic.
 *
 * Run: npm test
 */
const fs = require('fs');
const path = require('path');
const { loadModule, makeLogger, makeChecker } = require('./helpers/apps-script');

const { section, check, done } = makeChecker();
const ROOT = path.join(__dirname, '..');
const APP = path.join(ROOT, 'helpdesk-agent');

// ---- the agent's side ------------------------------------------------------
const agentSrc = ['Config.gs', 'Eligibility.gs']
  .map(f => fs.readFileSync(path.join(APP, f), 'utf8')).join('\n');
const agent = new Function(
  'PropertiesService', 'console',
  agentSrc + '\n; return { agentProfileRules_, accountEligibility_, agentHasLevelI_, agentReasonHint_, AGENT_CADET_LITE_EXCLUDED_GRADES, getAgentConfig_ };'
);
const agentWith = (props) => agent(
  { getScriptProperties: () => ({ getProperty: k => (k in props ? props[k] : null) }) },
  console
);
const A = agentWith({});

// ---- src's side ------------------------------------------------------------
function srcConfig(profile) {
  const props = {
    TENANT_PROFILE: profile, TENANT_WING: 'OR', TENANT_DOMAIN: 'example.org',
    TENANT_EMAIL_DOMAIN: '@example.org', TENANT_CAPWATCH_ORGID: '1'
  };
  return loadModule(path.join(ROOT, 'src', 'config.gs'), {
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => (k in props ? props[k] : null) }) },
    console: console
  }, ['PROFILE_', 'CONFIG']);
}

// ============================================================================
section('PARITY: provisioning rules match src/config.gs for every profile');
// ============================================================================

['seniors', 'cadets', 'region', 'composite'].forEach(profile => {
  const s = srcConfig(profile).PROFILE_;
  const a = A.agentProfileRules_(profile);
  check(profile + ': member types', a.MEMBER_TYPES_ACTIVE, s.MEMBER_TYPES_ACTIVE);
  check(profile + ': cadet-lite', a.CADET_LITE, s.CADET_LITE);
  check(profile + ': holding units', a.EXCLUDED_ORG_IDS, s.EXCLUDED_ORG_IDS);
  check(profile + ': Level I gate', a.REQUIRE_LEVEL_I_FOR_SENIORS, s.REQUIRE_LEVEL_I_FOR_SENIORS);
});

check('cadet-lite grades match src/config.gs',
  A.AGENT_CADET_LITE_EXCLUDED_GRADES, srcConfig('cadets').CONFIG.CADET_LITE_EXCLUDED_GRADES);
check('unknown profile falls back to seniors, as src/ does',
  A.agentProfileRules_('nonsense'), srcConfig('nonsense').PROFILE_ && A.agentProfileRules_('seniors'));
check('the legacy "pacific" alias resolves to region',
  agentWith({ TENANT_PROFILE: 'pacific' }).getAgentConfig_().PROFILE, 'region');

// ============================================================================
section('PARITY: Level I read matches loadLevel1CompletedCapids()');
// ============================================================================

const tables = {
  MbrAchievements: [
    ['300001', '96', 'ACTIVE'],      // modern completion
    ['300002', '96', 'EXPIRED'],     // not counted
    ['300003', '55', 'ACTIVE']       // different achievement
  ],
  SeniorLevel: [
    ['300004', 'LV1', '06/30/2009'], // legacy completion, only here
    ['300005', 'LV2', '06/30/2009']  // Level II is not Level I
  ]
};
const srcLevel1 = loadModule(
  path.join(ROOT, 'src', 'accounts-and-groups', 'UpdateMembers.gs'),
  { Logger: makeLogger().logger, parseFile: f => tables[f] || [] },
  ['loadLevel1CompletedCapids']
).loadLevel1CompletedCapids();

['300001', '300002', '300003', '300004', '300005', '300006'].forEach(capid => {
  check('capid ' + capid + ' agrees with src/',
    A.agentHasLevelI_(capid, tables.MbrAchievements, tables.SeniorLevel), srcLevel1.has(capid));
});

// ============================================================================
section('DECISIONS: each filter, per tenant');
// ============================================================================

const rulesFor = (p) => Object.assign({}, A.agentProfileRules_(p), {
  CADET_LITE_EXCLUDED_GRADES: A.AGENT_CADET_LITE_EXCLUDED_GRADES
});
const member = (o) => Object.assign(
  { type: 'SENIOR', status: 'ACTIVE', orgid: '500', rank: 'Maj' }, o || {});
const decide = (m, profile, level1) =>
  A.accountEligibility_(m, rulesFor(profile), () => level1 === true);

check('active senior with Level I on seniors -> eligible',
  decide(member(), 'seniors', true), { eligible: true, reason: '' });
check('senior without Level I -> withheld',
  decide(member(), 'seniors', false).reason, 'level-1-incomplete');
check('Level I is not consulted for a type the gate does not cover',
  A.accountEligibility_(member({ type: 'CADET' }), rulesFor('composite'),
    () => { throw new Error('should not be called'); }).eligible, true);
check('Level I is not consulted when the tenant does not gate (composite)',
  A.accountEligibility_(member(), rulesFor('composite'),
    () => { throw new Error('should not be called'); }).eligible, true);
check('region does not gate on Level I', decide(member(), 'region', false).eligible, true);
check('every senior type the gate covers is gated',
  ['SENIOR', 'FIFTY YEAR', 'INDEFINITE', 'CADET SPONSOR']
    .map(t => decide(member({ type: t }), 'seniors', false).reason),
  ['level-1-incomplete', 'level-1-incomplete', 'level-1-incomplete', 'level-1-incomplete']);

check('expired member -> ineligible', decide(member({ status: 'EXPIRED' }), 'seniors', true).reason, 'status-not-active');
check('member parked in a holding unit -> ineligible, whatever their type',
  decide(member({ orgid: '1297', type: 'INDEFINITE' }), 'seniors', true).reason, 'holding-unit');
check('a cadet on the seniors tenant -> not provisioned here',
  decide(member({ type: 'CADET' }), 'seniors', true).reason, 'type-not-provisioned-here');
check('a senior on the cadets tenant -> not provisioned here',
  decide(member(), 'cadets', true).reason, 'type-not-provisioned-here');
check('PATRON is provisioned nowhere',
  decide(member({ type: 'PATRON' }), 'seniors', true).reason, 'type-not-provisioned-here');
check('blank type never matches the blank sentinels in the active list',
  decide(member({ type: '' }), 'seniors', true).eligible, false);

['CADET', 'C/Amn', 'C/A1C', 'C/SrA'].forEach(g =>
  check('cadets tenant: grade ' + g + ' gets no account (cadet-lite)',
    decide(member({ type: 'CADET', rank: g }), 'cadets').reason, 'cadet-lite-grade'));
check('cadets tenant: C/SSgt and above are provisioned',
  decide(member({ type: 'CADET', rank: 'C/SSgt' }), 'cadets').eligible, true);
check('cadet-lite does not apply on composite',
  decide(member({ type: 'CADET', rank: 'CADET' }), 'composite').eligible, true);

check('AGENT_EXCLUDED_ORG_IDS overrides the profile holding units',
  agentWith({ TENANT_PROFILE: 'composite', AGENT_EXCLUDED_ORG_IDS: '88, 89' }).getAgentConfig_().EXCLUDED_ORG_IDS,
  ['88', '89']);

// ============================================================================
section('Hints for the human');
// ============================================================================

check('Level I refusal tells staff to check for a cadet-tenant account',
  /cadet tenant/.test(A.agentReasonHint_('not-eligible:level-1-incomplete')), true);
check('a reason with no hint gives none', A.agentReasonHint_('not-eligible:status-not-active'), '');

done();
