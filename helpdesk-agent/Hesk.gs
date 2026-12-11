/***********************************************
 * File: Hesk.gs
 * Description: The only file that talks to the HESK database, over JDBC.
 * Author: Maj Isaac Wilson IV, California Wing
 * Version: 0.7.1
 * Date: 2026-12-11
 * Changes: 0.7.1 — notes insert sets the NOT NULL `attachments` column.
 *   0.7.0 — HESK 3.7 customer tables: the sender is the REQUESTER customer, replies have no `name`.
 *   0.6.2 — client certificate and key (Apps Script takes all three).
 *   0.6.1 — TLS certificate for the connection.
 *   0.6.0 — reply states, reply attempts, transactional reply + resolve.
 *   0.5.0 — attempts counter and attempt-error recording.
 *   0.4.0 — ledger state machine; approval and revalidation fetchers.
 *   0.1.0 — scaffold. Written against HESK's documented schema, NOT yet
 *   run against a live instance: verify on a staging copy first (see README).
 ***********************************************/

/**
 * Every statement here is a prepared statement with bound parameters. The only
 * thing concatenated into SQL is the table prefix, which agentSafePrefix_()
 * restricts to identifier characters. Ticket text — the untrusted part — is only
 * ever a bound value, never part of a statement.
 *
 * HESK tables used (names are <prefix> + the below):
 *   tickets  id, trackid, u_name, u_email, category, subject, message, dt, status, lastchange,
 *            lastreplier, replierid, staffreplies, closedat, closedby   (status 0 = New).
 *            The SENDER is not read from u_name/u_email: it is the customer linked as REQUESTER
 *            (ticket_to_customer -> customers), the address HESK itself mails. u_email is only a
 *            cross-check; see heskSettleSender_.
 *   customers          id, name, email, ...
 *   ticket_to_customer id, ticket_id, customer_id, customer_type   ('REQUESTER' | 'FOLLOWER')
 *   notes    id, ticket, who, dt, message   (private staff notes)
 *   replies  id, replyto, message, message_html, dt, staffid   (what the requester is shown; no `name`)
 *   users    id, name, active               (HESK staff; active = '1')
 * Plus the agent's own ledger, created by the SQL in README.md:
 *   agent_actions  PK (ticket_id, instance)
 */

function heskConnect_(cfg) {
  if (!cfg.DB_URL) throw new Error('HESK_DB_URL is not set.');
  // TLS to a non-Cloud-SQL server needs its certificate handed over explicitly.
  if (cfg.DB_SSL_CERT) {
    // Apps Script takes the three TLS arguments as a set.
    if (!cfg.DB_SSL_CLIENT_CERT || !cfg.DB_SSL_CLIENT_KEY) {
      throw new Error('HESK_DB_SSL_CERT is set but HESK_DB_SSL_CLIENT_CERT / HESK_DB_SSL_CLIENT_KEY are not. ' +
        'Apps Script needs the client certificate and key together with the server certificate (see README).');
    }
    return Jdbc.getConnection(cfg.DB_URL, {
      user: cfg.DB_USER,
      password: cfg.DB_PASSWORD,
      _serverSslCertificate: cfg.DB_SSL_CERT,
      _clientSslCertificate: cfg.DB_SSL_CLIENT_CERT,
      _clientSslKey: cfg.DB_SSL_CLIENT_KEY
    });
  }
  if (/useSSL=true|sslMode=(REQUIRED|VERIFY)/i.test(cfg.DB_URL)) {
    throw new Error('HESK_DB_URL asks for TLS but HESK_DB_SSL_CERT is not set. Apps Script needs the ' +
      "server's certificate to open a TLS connection (see README).");
  }
  return Jdbc.getConnection(cfg.DB_URL, cfg.DB_USER, cfg.DB_PASSWORD);
}

/**
 * Runs a SELECT and returns rows as plain objects keyed by column label.
 *
 * @param {Object} conn
 * @param {string} sql - ? placeholders only
 * @param {Array} params - strings and integers
 * @returns {Array<Object>}
 */
function heskQuery_(conn, sql, params) {
  const stmt = conn.prepareStatement(sql);
  try {
    heskBind_(stmt, params);
    const rs = stmt.executeQuery();
    const meta = rs.getMetaData();
    const cols = [];
    for (let i = 1; i <= meta.getColumnCount(); i++) cols.push(meta.getColumnLabel(i));
    const out = [];
    while (rs.next()) {
      const row = {};
      for (let i = 0; i < cols.length; i++) row[cols[i]] = rs.getString(i + 1);
      out.push(row);
    }
    rs.close();
    return out;
  } finally {
    stmt.close();
  }
}

/** Runs an INSERT/UPDATE; returns the affected row count. */
function heskExec_(conn, sql, params) {
  const stmt = conn.prepareStatement(sql);
  try {
    heskBind_(stmt, params);
    return stmt.executeUpdate();
  } finally {
    stmt.close();
  }
}

function heskBind_(stmt, params) {
  (params || []).forEach(function (v, i) {
    if (typeof v === 'number') stmt.setInt(i + 1, v);
    else stmt.setString(i + 1, String(v));
  });
}

/**
 * New tickets this instance has not yet recorded, newest first.
 *
 * Newest first so a backlog of old unhandled tickets cannot starve a fresh one;
 * the age window bounds how far back the agent will ever reach. Tickets are
 * returned as strings straight from the driver (ids included) and normalised by
 * the caller.
 *
 * @returns {Array<{id: string, trackid: string, name: string, email: string,
 *   category: string, subject: string, message: string, dt: string}>}
 */
function heskFetchUnprocessed_(conn, cfg) {
  const p = cfg.TABLE_PREFIX;
  return heskSettleSender_(heskQuery_(conn,
    heskTicketSelect_(p) +
    'LEFT JOIN ' + p + 'agent_actions a ON a.ticket_id = t.id AND a.instance = ? ' +
    'WHERE t.status = 0 AND a.ticket_id IS NULL ' +
    'AND t.dt >= DATE_SUB(NOW(), INTERVAL ? DAY) ' +
    'ORDER BY t.id DESC LIMIT ?',
    [cfg.POPULATION, cfg.MAX_TICKET_AGE_DAYS, cfg.BATCH_SIZE]));
}

/**
 * The ticket columns the agent reads, with the sender taken from the REQUESTER
 * customer. Ends in a space so a caller can append further JOINs / a WHERE.
 */
function heskTicketSelect_(p) {
  return 'SELECT t.id, t.trackid, c.name AS name, c.email AS email, t.u_email AS legacy_email, ' +
    't.category, t.subject, t.message, t.dt, t.status ' +
    'FROM ' + p + 'tickets t ' +
    'JOIN ' + p + "ticket_to_customer tc ON tc.ticket_id = t.id AND tc.customer_type = 'REQUESTER' " +
    'JOIN ' + p + 'customers c ON c.id = tc.customer_id ';
}

/**
 * Fails CLOSED on a sender we cannot vouch for. The identity gate acts only on the
 * address a ticket came from, so that address must be unambiguous:
 *   - the customer's email and the ticket's own copy (u_email) must agree, and
 *   - the ticket must have exactly one REQUESTER.
 * Otherwise `email` is blanked, which the planner treats as "no known sender" (nothing
 * is done to anyone, and the reply pass refuses to send). Duplicate join rows collapse
 * to one.
 */
function heskSettleSender_(rows) {
  const seen = {};
  rows.forEach(function (r) { seen[r.id] = (seen[r.id] || 0) + 1; });
  const out = [];
  const done = {};
  rows.forEach(function (r) {
    if (done[r.id]) return;
    done[r.id] = true;
    const a = String(r.email || '').trim().toLowerCase();
    const b = String(r.legacy_email || '').trim().toLowerCase();
    if (seen[r.id] > 1 || !a || (b && a !== b)) {
      r.email = '';
      r.senderUnverified = true;
    }
    delete r.legacy_email;
    out.push(r);
  });
  return out;
}

/**
 * Records what the agent decided about a ticket. INSERT only: a ticket this
 * instance already recorded is never silently overwritten (the PK refuses).
 */
function heskRecordPlan_(conn, cfg, ticket, classification, plan, state) {
  const p = cfg.TABLE_PREFIX;
  return heskExec_(conn,
    'INSERT INTO ' + p + 'agent_actions ' +
    '(ticket_id, instance, trackid, category, action, state, plan_json, created_at, updated_at) ' +
    'VALUES (?, ?, ?, ?, ?, ?, ?, NOW(), NOW())',
    [Number(ticket.id), cfg.POPULATION, ticket.trackid, classification.category,
      plan.action, state, JSON.stringify(plan)]);
}

/** HESK stores note text HTML-escaped; the agent's own text goes through the same. */
function heskEscape_(text) {
  return String(text)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/\r?\n/g, '<br />');
}

/** Posts the plan to the ticket as a private staff note. Never visible to the requester. */
function heskPostNote_(conn, cfg, ticketId, text) {
  const p = cfg.TABLE_PREFIX;
  if (!cfg.HESK_AGENT_USER_ID) throw new Error('HESK_AGENT_USER_ID is not set.');
  return heskExec_(conn,
    // `attachments` is NOT NULL with no default (a TEXT column cannot have one), so a strict-mode
    // insert that leaves it out is refused. '' = no attachments.
    'INSERT INTO ' + p + "notes (ticket, who, dt, message, attachments) VALUES (?, ?, NOW(), ?, '')",
    [Number(ticketId), cfg.HESK_AGENT_USER_ID, heskEscape_(text)]);
}

// ---------------------------------------------------------------------------
// LEDGER STATE MACHINE
//
//   staged ──approved──▶ executed ──▶ replied
//      │          │          └────▶ reply-failed
//      │          └────▶ failed
//      └──▶ stale ◀─────┘          (approved can also go stale)
//   skipped, escalated: terminal on arrival (a human, or nobody, owns them)
//
// A transition is ONE conditional UPDATE — `WHERE state = <from>` — and succeeds
// only if exactly one row changed. That is the claim: two overlapping runs, or two
// instances, can both try to move a row, and the database lets exactly one win.
// The script lock makes that unlikely; this makes it impossible.
// ---------------------------------------------------------------------------

const HESK_TRANSITIONS = {
  staged: ['approved', 'stale'],
  approved: ['executed', 'failed', 'stale'],
  executed: ['replied', 'reply-failed']
};

/**
 * Moves a ledger row from one state to another, atomically.
 *
 * @param {Object} conn
 * @param {Object} cfg
 * @param {string|number} ticketId
 * @param {string} from
 * @param {string} to
 * @param {{approvedBy: number, approvalNoteId: number, detail: string}} [fields]
 * @returns {boolean} true if THIS call made the move; false if the row was no longer
 *   in `from` (someone else moved it first) — the caller must then do nothing
 * @throws on a transition the state machine does not allow
 */
function heskTransition_(conn, cfg, ticketId, from, to, fields) {
  if ((HESK_TRANSITIONS[from] || []).indexOf(to) === -1) {
    throw new Error('Illegal ledger transition ' + from + ' -> ' + to);
  }
  const f = fields || {};
  const sets = ['state = ?', 'updated_at = NOW()'];
  const params = [to];
  if (f.approvedBy != null) {
    sets.push('approved_by = ?', 'approval_note_id = ?', 'approved_at = NOW()');
    params.push(Number(f.approvedBy), Number(f.approvalNoteId));
  }
  if (f.detail != null) {
    sets.push('detail = ?');
    params.push(String(f.detail).slice(0, 255));
  }
  params.push(Number(ticketId), cfg.POPULATION, from);

  return heskExec_(conn,
    'UPDATE ' + cfg.TABLE_PREFIX + 'agent_actions SET ' + sets.join(', ') +
    ' WHERE ticket_id = ? AND instance = ? AND state = ?',
    params) === 1;
}

/** This instance's ledger rows in one state, oldest first. */
function heskFetchLedger_(conn, cfg, state) {
  return heskQuery_(conn,
    'SELECT ticket_id, trackid, plan_json, created_at, attempts, reply_attempts, detail FROM ' + cfg.TABLE_PREFIX + 'agent_actions ' +
    'WHERE instance = ? AND state = ? ORDER BY ticket_id ASC LIMIT ?',
    [cfg.POPULATION, state, cfg.BATCH_SIZE]);
}

/** Every private note on a ticket, oldest first. */
function heskFetchNotes_(conn, cfg, ticketId) {
  return heskQuery_(conn,
    'SELECT id, who, dt, message FROM ' + cfg.TABLE_PREFIX + 'notes WHERE ticket = ? ORDER BY id ASC',
    [Number(ticketId)]);
}

/** One HESK staff user, or null. */
function heskFetchStaffUser_(conn, cfg, userId) {
  const rows = heskQuery_(conn,
    'SELECT id, name, active FROM ' + cfg.TABLE_PREFIX + 'users WHERE id = ?',
    [Number(userId)]);
  return rows[0] || null;
}

/** One ticket as it is NOW, or null. */
function heskFetchTicket_(conn, cfg, ticketId) {
  const rows = heskSettleSender_(heskQuery_(conn,
    heskTicketSelect_(cfg.TABLE_PREFIX) + 'WHERE t.id = ?',
    [Number(ticketId)]));
  return rows[0] || null;
}

/** Counts one execution attempt against a still-approved row, BEFORE acting on it. */
function heskBumpAttempts_(conn, cfg, ticketId) {
  return heskExec_(conn,
    'UPDATE ' + cfg.TABLE_PREFIX + 'agent_actions SET attempts = attempts + 1, updated_at = NOW() ' +
    'WHERE ticket_id = ? AND instance = ? AND state = ?',
    [Number(ticketId), cfg.POPULATION, 'approved']) === 1;
}

/** Remembers why the last attempt failed, without leaving `approved`. */
function heskRecordAttemptError_(conn, cfg, ticketId, detail) {
  return heskExec_(conn,
    'UPDATE ' + cfg.TABLE_PREFIX + 'agent_actions SET detail = ?, updated_at = NOW() ' +
    'WHERE ticket_id = ? AND instance = ? AND state = ?',
    [String(detail).slice(0, 255), Number(ticketId), cfg.POPULATION, 'approved']) === 1;
}

// ---------------------------------------------------------------------------
// THE REPLY PATH
//
// HESK's own mailer is PHP, so a row written here sends the requester NOTHING. The
// agent mails the requester itself (Reply.gs) and then records what was sent so the
// ticket shows it. The order is deliberate: SEND first, RECORD second. A crash in
// between can mean the requester gets a second copy of a harmless message; the
// reverse order could mean a ticket that reads "answered" when nobody was ever told.
// ---------------------------------------------------------------------------

/** Counts one reply attempt against a still-`executed` row, BEFORE sending. */
function heskBumpReplyAttempts_(conn, cfg, ticketId) {
  return heskExec_(conn,
    'UPDATE ' + cfg.TABLE_PREFIX + 'agent_actions SET reply_attempts = reply_attempts + 1, updated_at = NOW() ' +
    'WHERE ticket_id = ? AND instance = ? AND state = ?',
    [Number(ticketId), cfg.POPULATION, 'executed']) === 1;
}

/** Remembers where the reply got to ('sent', or an error) without leaving `executed`. */
function heskRecordReplyDetail_(conn, cfg, ticketId, detail) {
  return heskExec_(conn,
    'UPDATE ' + cfg.TABLE_PREFIX + 'agent_actions SET detail = ?, updated_at = NOW() ' +
    'WHERE ticket_id = ? AND instance = ? AND state = ?',
    [String(detail).slice(0, 255), Number(ticketId), cfg.POPULATION, 'executed']) === 1;
}

/** Has the agent already written a reply on this ticket? (The duplicate-send guard.) */
function heskHasAgentReply_(conn, cfg, ticketId) {
  return heskQuery_(conn,
    'SELECT id FROM ' + cfg.TABLE_PREFIX + 'replies WHERE replyto = ? AND staffid = ? LIMIT 1',
    [Number(ticketId), cfg.HESK_AGENT_USER_ID]).length > 0;
}

/**
 * Records a sent reply on the ticket and moves it to the configured status, in ONE
 * transaction: a ticket must never read "resolved" without the reply it was resolved
 * with, or the other way round.
 *
 * Column names follow HESK 3.x. VERIFY against your version on staging — in
 * particular `replies.message_html` (newer HESK) and `tickets.closedat/closedby`.
 */
function heskRecordReply_(conn, cfg, ticketId, text) {
  const p = cfg.TABLE_PREFIX;
  const resolved = cfg.REPLY_STATUS === 3;
  conn.setAutoCommit(false);
  try {
    heskExec_(conn,
      // HESK 3.7 keeps the text twice (`message`, `message_html`) and has no `name` column: the
      // author shown is the staff user. Both carry the same escaped text.
      'INSERT INTO ' + p + 'replies (replyto, message, message_html, dt, staffid) VALUES (?, ?, ?, NOW(), ?)',
      [Number(ticketId), heskEscape_(text), heskEscape_(text), cfg.HESK_AGENT_USER_ID]);
    heskExec_(conn,
      'UPDATE ' + p + 'tickets SET status = ?, lastchange = NOW(), lastreplier = ?, replierid = ?, ' +
      'staffreplies = staffreplies + 1' + (resolved ? ', closedat = NOW(), closedby = ?' : '') +
      ' WHERE id = ?',
      [cfg.REPLY_STATUS, '1', cfg.HESK_AGENT_USER_ID]
        .concat(resolved ? [cfg.HESK_AGENT_USER_ID] : [])
        .concat([Number(ticketId)]));
    conn.commit();
  } catch (err) {
    conn.rollback();
    throw err;
  } finally {
    conn.setAutoCommit(true);
  }
}
