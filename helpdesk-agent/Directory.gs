/***********************************************
 * File: Directory.gs
 * Description: Lookups the planner needs — CAPWATCH members by email, Workspace
 * accounts by CAPID, group membership — and agentAddToGroup_(), the only write.
 * Author: Maj Isaac Wilson IV, California Wing
 * Version: 0.6.0
 * Date: 2026-12-11
 * Changes: 0.6.0 — sendReply, the only mail call.
 *   0.5.0 — addToGroup, the one write in this file.
 *   0.3.0 — account ranking (Ranking.gs); retired twins no longer counted.
 *   0.2.0 — real eligibility gate (Eligibility.gs); members carry orgid + rank.
 *   0.1.0 — scaffold.
 ***********************************************/

/**
 * These are deliberately SIMPLER copies of admin-webapp/MemberRecord.gs and
 * Accounts.gs (a script project cannot call another's functions without becoming
 * a library). Where the originals are clever, this is cautious:
 *
 *   - with more than one account for a CAPID the pick is src/'s own ranking
 *     (Ranking.gs, login history first), PLUS a live-twin guard: when the
 *     runner-up is also active and recently used, the agent declines to choose.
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
      // Live carriers only: a retired twin's marker is not a CAPID (Ranking.gs).
      if (agentCapidsFromUser_(u).indexOf(capid) === -1) return;
      out.push({
        email: u.primaryEmail,
        suspended: !!u.suspended,
        admin: u.isAdmin === true || u.isDelegatedAdmin === true,
        enrolledIn2Sv: u.isEnrolledIn2Sv === true,
        created: u.creationTime || null,
        lastLogin: u.lastLoginTime || null,
        neverSignedIn: agentNeverLoggedIn_(u.lastLoginTime)
      });
    });
    pageToken = page.nextPageToken;
  } while (pageToken);
  return out;
}

function agentResolveAccount_(cfg, member) {
  return agentResolveFromAccounts_(agentAccountsByCapid_(member.capid), member, cfg, Date.now());
}

function agentInGroup_(group, email) {
  const r = AdminDirectory.Members.hasMember(group, email);
  return !!(r && r.isMember === true);
}

/**
 * Adds one address to one group. Idempotent: an address already in the group is
 * success, because a retry after a half-finished run must not report a failure for
 * a state that is already what was wanted. Any other error is thrown to the caller.
 *
 * @returns {string} 'added' | 'already'
 */
function agentAddToGroup_(group, email) {
  try {
    AdminDirectory.Members.insert({ email: email, role: 'MEMBER' }, group);
    return 'added';
  } catch (err) {
    if (/duplicate|already exists|Member already/i.test(String(err.message || ''))) return 'already';
    throw err;
  }
}

/**
 * Mails one reply. MailApp, not GmailApp: MailApp needs only script.send_mail, where
 * GmailApp would need full mail access. It sends as the script owner (the tenant's
 * automation@ account); `replyTo` routes answers to the help desk.
 *
 * @param {{to: string, subject: string, body: string, name: string, replyTo: string}} msg
 */
function agentSendReply_(msg) {
  if (!msg.to || msg.to.indexOf('@') === -1) throw new Error('No recipient address.');
  const options = { to: msg.to, subject: msg.subject, body: msg.body, name: msg.name };
  if (msg.replyTo) options.replyTo = msg.replyTo;
  MailApp.sendEmail(options);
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
    resolveAccount: function (member) { return agentResolveAccount_(cfg, member); },
    inGroup: agentInGroup_,
    addToGroup: agentAddToGroup_,
    sendReply: agentSendReply_,
    eligibleForAccount: function (member) { return agentEligibleForAccount_(cfg, member); }
  };
}
