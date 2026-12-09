/***********************************************
 * File: Directory.gs
 * Description: Read-only lookups the planner needs — CAPWATCH members by email,
 * Workspace accounts by CAPID, group membership. Nothing here writes.
 * Author: Maj Isaac Wilson IV, California Wing
 * Version: 0.2.0
 * Date: 2026-12-09
 * Changes: 0.2.0 — real eligibility gate (Eligibility.gs); members carry orgid + rank.
 *   0.1.0 — scaffold.
 ***********************************************/

/**
 * These are deliberately SIMPLER copies of admin-webapp/MemberRecord.gs and
 * Accounts.gs (a script project cannot call another's functions without becoming
 * a library). Where the originals are clever, this is cautious:
 *
 *   - with more than one account for a CAPID there is no "authoritative" pick —
 *     the planner escalates. admin-webapp ranks duplicate twins on lastLogin;
 *     porting that is a Phase 2 task, and a wrong guess here would park the dead
 *     twin in the 2SV group while the live one stays locked out.
 *   - eligibility is src/'s own gate, ported in Eligibility.gs — except the
 *     cadet-transition Level I exemption, which needs cross-tenant credentials
 *     and so fails closed (escalates with a hint).
 *
 * CAPWATCH columns used (same indexes as admin-webapp/MemberRecord.gs):
 *   MbrContact: [0] CAPID [1] type [2] priority [3] value
 *   Member:     [0] CAPID [2] last [3] first [11] orgid [14] rank [21] type [24] status
 *   MbrAchievements: [0] CAPID [1] AchvID [2] status     SeniorLevel: [0] CAPID [1] level
 */

const AGENT_CAPID_RE = /^\d{5,7}$/;
const AGENT_FILE_MEMO = {};

function agentParseCapwatchFile_(cfg, baseName) {
  const key = cfg.CAPWATCH_DATA_FOLDER_ID + '/' + baseName;
  if (AGENT_FILE_MEMO[key]) return AGENT_FILE_MEMO[key];

  const files = DriveApp.getFolderById(cfg.CAPWATCH_DATA_FOLDER_ID).getFilesByName(baseName + '.txt');
  if (!files.hasNext()) throw new Error('CAPWATCH file ' + baseName + '.txt not found.');
  const content = files.next().getBlob().getDataAsString();
  // An unreadable extract must STOP the run, not read as "no member matches":
  // that would escalate every ticket as an unknown sender.
  if (!content) throw new Error('CAPWATCH file ' + baseName + '.txt is empty.');
  AGENT_FILE_MEMO[key] = Utilities.parseCsv(content).slice(1);
  return AGENT_FILE_MEMO[key];
}

/**
 * Every member for whom CAPWATCH holds this exact email address, at any
 * priority. Exact match, case aside — no domain or substring matching.
 *
 * @returns {Array<{capid, firstName, lastName, type, status}>}
 */
function agentFindMembersByEmail_(cfg, email) {
  const wanted = String(email || '').trim().toLowerCase();
  if (!wanted) return [];

  const capids = {};
  agentParseCapwatchFile_(cfg, 'MbrContact').forEach(function (row) {
    if (String(row[1] || '').toUpperCase() !== 'EMAIL') return;
    if (String(row[3] || '').trim().toLowerCase() !== wanted) return;
    const capid = String(row[0] || '').trim();
    if (AGENT_CAPID_RE.test(capid)) capids[capid] = true;
  });

  const out = [];
  agentParseCapwatchFile_(cfg, 'Member').forEach(function (row) {
    const capid = String(row[0] || '').trim();
    if (!capids[capid]) return;
    out.push({
      capid: capid,
      lastName: String(row[2] || '').trim(),
      firstName: String(row[3] || '').trim(),
      orgid: String(row[11] || '').trim(),
      rank: String(row[14] || '').trim(),
      type: String(row[21] || '').trim(),
      status: String(row[24] || '').trim()
    });
  });
  return out;
}

/** Workspace accounts carrying this CAPID, suspended ones included. */
function agentAccountsByCapid_(capid) {
  const out = [];
  let pageToken = null;
  do {
    const page = AdminDirectory.Users.list({
      customer: 'my_customer',
      query: 'externalId=' + capid,
      projection: 'full',
      maxResults: 200,
      pageToken: pageToken
    });
    (page.users || []).forEach(function (u) {
      const ids = (u.externalIds || []).map(function (i) { return String(i && i.value || '').trim(); });
      if (ids.indexOf(capid) === -1 && String(u.employeeId || '').trim() !== capid) return;
      out.push({
        email: u.primaryEmail,
        suspended: !!u.suspended,
        admin: u.isAdmin === true || u.isDelegatedAdmin === true,
        enrolledIn2Sv: u.isEnrolledIn2Sv === true
      });
    });
    pageToken = page.nextPageToken;
  } while (pageToken);
  return out;
}

function agentResolveAccount_(capid) {
  const accounts = agentAccountsByCapid_(capid);
  return { accounts: accounts, chosen: accounts.length === 1 ? accounts[0] : null };
}

function agentInGroup_(group, email) {
  const r = AdminDirectory.Members.hasMember(group, email);
  return !!(r && r.isMember === true);
}

/**
 * Would the nightly run create this member an account here? See Eligibility.gs.
 * The Level I tables are read only when the gate applies, and a missing or empty
 * file THROWS (agentParseCapwatchFile_): reading it as "no Level I" would escalate
 * every senior as ineligible, which is the exact under-count PR #84 fixed in src/.
 */
function agentEligibleForAccount_(cfg, member) {
  return accountEligibility_(member, cfg, function () {
    return agentHasLevelI_(
      member.capid,
      agentParseCapwatchFile_(cfg, 'MbrAchievements'),
      agentParseCapwatchFile_(cfg, 'SeniorLevel'));
  });
}

/** The deps object the planner takes, wired to the real services. */
function agentRealDeps_(cfg) {
  return {
    findMembersByEmail: function (email) { return agentFindMembersByEmail_(cfg, email); },
    resolveAccount: agentResolveAccount_,
    inGroup: agentInGroup_,
    eligibleForAccount: function (member) { return agentEligibleForAccount_(cfg, member); }
  };
}
