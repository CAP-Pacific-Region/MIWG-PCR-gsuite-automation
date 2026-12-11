/***********************************************
 * File: Reply.gs
 * Description: Mails the requester the reply for an executed plan, records it on
 * the HESK ticket, and resolves the ticket. Runs only in AGENT_MODE=execute.
 * Author: Maj Isaac Wilson IV, California Wing
 * Version: 0.6.0
 * Date: 2026-12-11
 * Changes: 0.6.0 — initial version (Phase 2 step 5).
 ***********************************************/

/**
 * WHO GETS THE EMAIL: ONE ADDRESS, THE TICKET'S SENDER
 *
 * The recipient is the ticket's own sender address — the exact address the identity
 * gate matched to a CAPWATCH member — and nothing else: no cc, no bcc, no address
 * lifted from the ticket body. If that address no longer equals the one the plan was
 * made for (someone edited the ticket), the reply is NOT sent and a human is told:
 * the approval was for a different person.
 *
 * WHAT THE EMAIL SAYS: the plan's draft reply, which is built by code from the
 * member's record and names only their own account. It is never composed from ticket
 * text, so a hostile ticket cannot put words in the agency's mouth. The draft never
 * contains a password (the planner's tests pin that).
 *
 * EXACTLY-ONCE, AS NEAR AS EMAIL ALLOWS
 *   1. Before sending, look for a reply the agent already recorded on the ticket. If
 *      one is there, the email already went out: finish the ledger and stop.
 *   2. Count the attempt BEFORE sending, so a run that dies mid-send still costs one
 *      of the three, and a persistent failure ends in `reply-failed` + a staff note.
 *   3. SEND, then RECORD (reply row + ticket status, one transaction), then move the
 *      ledger to `replied`. If the record step fails after a successful send, the
 *      ledger remembers `sent` and the retry records WITHOUT sending again.
 * The one remaining window — a crash between send and record — can duplicate a
 * harmless email. The reverse order could leave a ticket that reads "answered" with
 * nobody told, which is the worse failure.
 */

/** Strips line breaks so a subject can never carry an extra header. */
function agentOneLine_(text) {
  return String(text || '').replace(/[\r\n\t]+/g, ' ').replace(/\s+/g, ' ').trim();
}

/**
 * @param {Object} cfg
 * @param {{trackid: string, subject: string, email: string}} ticket - live HESK row
 * @param {{reply: string}} plan
 * @returns {{to: string, subject: string, body: string, name: string, replyTo: string}}
 */
function agentBuildReply_(cfg, ticket, plan) {
  const subject = cfg.SUBJECT_FORMAT
    .replace('{trackid}', function () { return agentOneLine_(ticket.trackid); })
    .replace('{subject}', function () { return agentOneLine_(ticket.subject).slice(0, 150); });

  let footer = '\n\n--\nTicket ' + agentOneLine_(ticket.trackid);
  if (cfg.HESK_URL) {
    footer += '\n' + cfg.HESK_URL + '/ticket.php?track=' + encodeURIComponent(agentOneLine_(ticket.trackid));
  }

  return {
    to: String(ticket.email || '').trim(),
    subject: agentOneLine_(subject),
    body: String(plan.reply || '') + footer,
    name: cfg.REPLY_NAME,
    replyTo: cfg.REPLY_TO
  };
}

/**
 * One pass over executed plans awaiting their reply.
 *
 * @param {Object} cfg
 * @param {{conn: Object, deps: Object}} io - deps.sendReply({to, subject, body, name, replyTo})
 * @returns {{replied: number, failed: number, skipped: number, errors: number}}
 */
function processReplies_(cfg, io) {
  const summary = { replied: 0, failed: 0, skipped: 0, errors: 0 };
  if (cfg.MODE !== 'execute') return summary;

  const finish = function (row, state, detail, noteText) {
    if (heskTransition_(io.conn, cfg, row.ticket_id, 'executed', state, { detail: detail })) {
      heskPostNote_(io.conn, cfg, row.ticket_id, '[Help desk agent] ' + noteText);
      return true;
    }
    return false;
  };
  const giveUp = function (row, detail) {
    if (finish(row, 'reply-failed', detail,
        'The reply to the requester could NOT be sent (' + detail + '). The requested change ' +
        'was made. A person needs to reply to this ticket.')) summary.failed++;
  };

  heskFetchLedger_(io.conn, cfg, 'executed').forEach(function (row) {
    try {
      let plan;
      try { plan = JSON.parse(row.plan_json); } catch (e) { plan = null; }
      const ticket = heskFetchTicket_(io.conn, cfg, row.ticket_id);
      if (!plan || !plan.reply) { giveUp(row, 'no-reply-text'); return; }
      if (!ticket) { giveUp(row, 'ticket-missing'); return; }

      // 1. Already answered by us: the email went out on an earlier run.
      if (heskHasAgentReply_(io.conn, cfg, row.ticket_id)) {
        if (finish(row, 'replied', 'reply-already-recorded',
            'A reply from the agent is already on this ticket; nothing more to send.')) summary.replied++;
        return;
      }

      // A colleague who resolved it meanwhile has dealt with the requester.
      if (String(ticket.status) === '3') {
        if (finish(row, 'replied', 'ticket-already-closed',
            'The requested change was made, but the ticket was already resolved by a person, ' +
            'so no reply was sent.')) summary.skipped++;
        return;
      }

      // The approval was for the person the ticket came from THEN.
      if (String(ticket.email || '').trim().toLowerCase() !== String(plan.requester || '')) {
        giveUp(row, 'requester-address-changed');
        return;
      }

      // 2. Bounded, counted before acting.
      if (Number(row.reply_attempts || 0) >= AGENT_MAX_ATTEMPTS) {
        giveUp(row, row.detail && row.detail !== 'sent' ? row.detail : 'unknown error');
        return;
      }
      if (!heskBumpReplyAttempts_(io.conn, cfg, row.ticket_id)) return;

      // 3. Send (unless an earlier attempt already did), then record.
      if (row.detail !== 'sent') {
        try {
          io.deps.sendReply(agentBuildReply_(cfg, ticket, plan));
        } catch (err) {
          summary.errors++;
          heskRecordReplyDetail_(io.conn, cfg, row.ticket_id, 'send failed: ' + err.message);
          console.error('Reply for ' + row.trackid + ' failed to send: ' + err.message);
          return;
        }
        heskRecordReplyDetail_(io.conn, cfg, row.ticket_id, 'sent');
      }

      try {
        heskRecordReply_(io.conn, cfg, row.ticket_id, plan.reply);
      } catch (err) {
        summary.errors++;
        // The email is out. Keep 'sent' so the retry records without resending.
        heskRecordReplyDetail_(io.conn, cfg, row.ticket_id, 'sent');
        console.error('Reply for ' + row.trackid + ' sent but not recorded: ' + err.message);
        return;
      }

      if (finish(row, 'replied', 'sent',
          'Reply sent to the requester and the ticket ' +
          (cfg.REPLY_STATUS === 3 ? 'marked resolved.' : 'marked replied.'))) summary.replied++;
    } catch (err) {
      summary.errors++;
      console.error('Reply pass failed for ' + row.trackid + ': ' + err.message);
    }
  });

  return summary;
}
