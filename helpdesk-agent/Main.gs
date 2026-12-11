/***********************************************
 * File: Main.gs
 * Description: Entry points and the run loop: fetch tickets, classify, plan,
 * and (in stage mode) record and annotate. Changes nothing in Workspace.
 * Author: Maj Isaac Wilson IV, California Wing
 * Version: 0.4.0
 * Date: 2026-12-09
 * Changes: 0.4.0 — approvals pass; staged note carries the approve line.
 *   0.1.0 — scaffold.
 ***********************************************/

/**
 * Editor entry point and the trigger target. Honours AGENT_MODE.
 */
function runHelpdeskAgent() {
  return runAgentWithLock_(getAgentConfig_());
}

/** Editor-only: forces dry-run whatever AGENT_MODE says. Writes nothing anywhere. */
function previewHelpdeskAgent() {
  const cfg = getAgentConfig_();
  cfg.MODE = 'dry-run';
  return runAgentWithLock_(cfg);
}

/**
 * Editor-only: shows what the TLS properties hold, without their contents (block
 * types and sizes only). For debugging a connection failure.
 */
function describeHelpdeskAgentTls() {
  const cfg = getAgentConfig_();
  console.log('HESK_DB_URL requests TLS: ' + (/useSSL=true|sslMode=(REQUIRED|VERIFY)/i.test(cfg.DB_URL)));
  console.log('server certificate: ' + agentDescribePem_(cfg.DB_SSL_CERT));
  console.log('client certificate: ' + agentDescribePem_(cfg.DB_SSL_CLIENT_CERT));
  console.log('client key: ' + agentDescribePem_(cfg.DB_SSL_CLIENT_KEY));
}

/** Editor-only: installs the 10-minute trigger, replacing any existing one. */
function installHelpdeskAgentTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'runHelpdeskAgent') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('runHelpdeskAgent').timeBased().everyMinutes(10).create();
}

function runAgentWithLock_(cfg) {
  // Two overlapping runs would both stage the same ticket; the ledger's primary
  // key would stop the second row, but not the duplicate staff note before it.
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    console.log('Previous run still in progress; skipping this one.');
    return { skipped: true };
  }
  try {
    const conn = heskConnect_(cfg);
    try {
      const io = { conn: conn, deps: agentRealDeps_(cfg), audit: agentAudit_ };
      const intake = runAgentOnce_(cfg, io);
      // After intake, so a ticket staged this run is not looked at for approval until
      // the next one: a staffer cannot have answered a note posted seconds ago.
      const approvals = processApprovals_(cfg, io);
      // Last, so a plan executed THIS run is answered in the same run.
      return { intake: intake, approvals: approvals, replies: processReplies_(cfg, io) };
    } finally {
      conn.close();
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * One pass over the unprocessed tickets. Everything impure arrives in `io`, so
 * test/HelpdeskAgent.test.js drives this against fakes.
 *
 * A ticket that throws is logged and left UNRECORDED, so the next run retries it
 * — a transient Directory error must not leave a ticket permanently skipped.
 *
 * @param {Object} cfg
 * @param {{conn: Object, deps: Object, audit: Function}} io
 * @returns {{processed: number, byAction: Object, errors: number}}
 */
function runAgentOnce_(cfg, io) {
  const tickets = heskFetchUnprocessed_(io.conn, cfg);
  const summary = { processed: 0, byAction: {}, errors: 0 };

  tickets.forEach(function (raw) {
    const ticket = {
      id: raw.id, trackid: raw.trackid, name: raw.name, email: raw.email,
      category: Number(raw.category), subject: raw.subject, message: raw.message
    };
    try {
      const classification = classifyTicket_(ticket, cfg);
      const plan = planTicket_(ticket, classification, io.deps, cfg);
      summary.processed++;
      summary.byAction[plan.action] = (summary.byAction[plan.action] || 0) + 1;

      io.audit(cfg, ticket, classification, plan);

      if (AGENT_WRITING_MODES.indexOf(cfg.MODE) === -1) return;

      const state = plan.action === 'skip' ? 'skipped'
        : plan.action === 'escalate' ? 'escalated' : 'staged';

      // Note first, ledger second: if the note fails the ticket stays unrecorded
      // and retries; the reverse order could record a ticket no human was told of.
      if (state !== 'skipped') {
        heskPostNote_(io.conn, cfg, ticket.id, agentNoteText_(plan));
      }
      heskRecordPlan_(io.conn, cfg, ticket, classification, plan, state);
    } catch (err) {
      summary.errors++;
      console.error('Ticket ' + ticket.trackid + ' failed; will retry next run: ' + err.message);
    }
  });

  console.log('Help desk agent run (' + cfg.MODE + '): ' + JSON.stringify(summary));
  return summary;
}

/**
 * The private note a staffer reads. States the proposed action in words, then
 * the draft reply to send if they agree. Nothing secret, nothing from the ticket.
 */
function agentNoteText_(plan) {
  const lines = ['[Help desk agent — NOTHING HAS BEEN DONE YET]'];
  lines.push('Proposed: ' + agentActionSentence_(plan));
  lines.push('Reason: ' + plan.reason + ' (' + plan.confidence + ' confidence)');
  if (plan.capid) lines.push('Member CAPID: ' + plan.capid);
  if (plan.alsoHas && plan.alsoHas.length) {
    lines.push('Also holds (ranked lower, not active/recent): ' + plan.alsoHas.join(', '));
  }
  const hint = agentReasonHint_(plan.reason);
  if (hint) lines.push('Note: ' + hint);
  if (AGENT_APPROVABLE_ACTIONS.indexOf(plan.action) !== -1) {
    lines.push('\nTo approve, add a private note containing exactly:  /approve ' + agentPlanId_(plan));
  }
  if (plan.reply) lines.push('\nDraft reply:\n' + plan.reply);
  return lines.join('\n');
}

function agentActionSentence_(plan) {
  switch (plan.action) {
    case 'add-2sv-group': return 'add ' + plan.account + ' to ' + plan.group;
    case 'create-account': return 'create an account for this member';
    case 'reply-only': return 'send the reply below; no change needed';
    case 'escalate': return 'needs a human';
    default: return plan.action;
  }
}

/**
 * Logs a decision, and appends it to the audit sheet when one is configured. A
 * logging failure never fails a ticket.
 */
function agentAudit_(cfg, ticket, classification, plan) {
  console.log(JSON.stringify({
    ticket: ticket.trackid, category: classification.category,
    action: plan.action, reason: plan.reason, capid: plan.capid, mode: cfg.MODE
  }));
  if (!cfg.AUDIT_SPREADSHEET_ID) return;
  try {
    const ss = SpreadsheetApp.openById(cfg.AUDIT_SPREADSHEET_ID);
    const sheet = ss.getSheetByName(cfg.AUDIT_SHEET_NAME) || ss.insertSheet(cfg.AUDIT_SHEET_NAME);
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['At', 'Mode', 'Ticket', 'Category', 'Action', 'Reason', 'CAPID', 'Account']);
    }
    sheet.appendRow([new Date(), cfg.MODE, ticket.trackid, classification.category,
      plan.action, plan.reason, plan.capid, plan.account]);
  } catch (err) {
    console.error('Audit row could not be written: ' + err.message);
  }
}
