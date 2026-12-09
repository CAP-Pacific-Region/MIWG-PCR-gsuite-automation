/**
 * An in-memory stand-in for the HESK database, for the helpdesk-agent tests.
 *
 * It implements just the statements Hesk.gs issues, and — the point of having it —
 * applies the ledger's conditional UPDATE the way MySQL does: `WHERE state = ?`
 * matches nothing when another run already moved the row, and the update reports
 * 0 rows. That is what makes a claim test meaningful instead of assumed.
 *
 * It verifies the agent's DECISIONS, not HESK's schema: the real SQL is checked on
 * a staging copy (helpdesk-agent/README.md).
 */
function makeDb(seed) {
  const db = Object.assign({ tickets: {}, notes: [], users: {}, ledger: [], writes: [] }, seed);
  let noteId = 1000;

  const rowsFor = (sql, p) => {
    if (/FROM hesk_agent_actions/.test(sql)) {
      return db.ledger.filter(r => r.instance === p[0] && r.state === p[1])
        .map(r => ({ ticket_id: String(r.ticket_id), trackid: r.trackid, plan_json: r.plan_json,
          created_at: r.created_at, attempts: String(r.attempts || 0), detail: r.detail == null ? '' : r.detail }));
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
            if (/attempts = attempts \+ 1/.test(a)) { set.attempts = '+1'; return; }
            set[col] = /\?/.test(a) ? params[k++] : '(now)';
          });
          const [tid, inst, from] = [params[k], params[k + 1], params[k + 2]];
          const row = db.ledger.find(r => r.ticket_id === tid && r.instance === inst && r.state === from);
          if (!row) return 0;                      // the conditional UPDATE matched nothing
          const bump = set.attempts === '+1';
          delete set.attempts;
          Object.assign(row, set);
          if (bump) row.attempts = (row.attempts || 0) + 1;
          return 1;
        }
      };
    }
  };
}


module.exports = { makeDb };
