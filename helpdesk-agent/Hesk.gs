/***********************************************
 * File: Hesk.gs
 * Description: The only file that talks to the HESK database, over JDBC.
 * Author: Maj Isaac Wilson IV, California Wing
 * Version: 0.5.0
 * Date: 2026-12-09
 * Changes: 0.5.0 — attempts counter and attempt-error recording.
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
 *   tickets  id, trackid, name, email, category, subject, message, dt, status
 *            status 0 = New
 *   notes    id, ticket, who, dt, message   (private staff notes)
 *   users    id, name, active               (HESK staff; active = '1')
 * Plus the agent's own ledger, created by the SQL in README.md:
 *   agent_actions  PK (ticket_id, instance)
 */

function heskConnect_(cfg) {
  if (!cfg.DB_URL) throw new Error('HESK_DB_URL is not set.');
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
  return heskQuery_(conn,
    'SELECT t.id, t.trackid, t.name, t.email, t.category, t.subject, t.message, t.dt ' +
    'FROM ' + p + 'tickets t ' +
    'LEFT JOIN ' + p + 'agent_actions a ON a.ticket_id = t.id AND a.instance = ? ' +
    'WHERE t.status = 0 AND a.ticket_id IS NULL ' +
    'AND t.dt >= DATE_SUB(NOW(), INTERVAL ? DAY) ' +
    'ORDER BY t.id DESC LIMIT ?',
    [cfg.POPULATION, cfg.MAX_TICKET_AGE_DAYS, cfg.BATCH_SIZE]);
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
    'INSERT INTO ' + p + 'notes (ticket, who, dt, message) VALUES (?, ?, NOW(), ?)',
    [Number(ticketId), cfg.HESK_AGENT_USER_ID, heskEscape_(text)]);
}

// ---------------------------------------------------------------------------
// LEDGER STATE MACHINE
//
//   staged ──approved──▶ executed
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
  approved: ['executed', 'failed', 'stale']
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
    'SELECT ticket_id, trackid, plan_json, created_at, attempts, detail FROM ' + cfg.TABLE_PREFIX + 'agent_actions ' +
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
  const rows = heskQuery_(conn,
    'SELECT id, trackid, name, email, category, subject, message, dt, status FROM ' +
    cfg.TABLE_PREFIX + 'tickets WHERE id = ?',
    [Number(ticketId)]);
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
