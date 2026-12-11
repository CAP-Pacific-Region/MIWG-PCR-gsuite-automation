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
  const db = Object.assign({ tickets: {}, notes: [], users: {}, ledger: [], replies: [], writes: [], fail: null }, seed);
  let snapshot = null;
  let noteId = 1000;

  const rowsFor = (sql, p) => {
    if (/FROM hesk_agent_actions/.test(sql)) {
      return db.ledger.filter(r => r.instance === p[0] && r.state === p[1])
        .map(r => ({ ticket_id: String(r.ticket_id), trackid: r.trackid, plan_json: r.plan_json,
          created_at: r.created_at, attempts: String(r.attempts || 0), reply_attempts: String(r.reply_attempts || 0),
          detail: r.detail == null ? '' : r.detail }));
    }
    if (/FROM hesk_notes/.test(sql)) {
      return db.notes.filter(n => n.ticket === p[0])
        .map(n => ({ id: String(n.id), who: String(n.who), dt: n.dt, message: n.message }));
    }
    if (/FROM hesk_users/.test(sql)) {
      const u = db.users[p[0]];
      return u ? [{ id: String(u.id), name: u.name, active: u.active }] : [];
    }
    if (/FROM hesk_replies/.test(sql)) {
      return db.replies.filter(r => r.replyto === p[0] && r.staffid === p[1]).map(r => ({ id: String(r.id) }));
    }
    if (/FROM hesk_tickets t JOIN hesk_ticket_to_customer tc ON tc\.ticket_id = t\.id AND tc\.customer_type = 'REQUESTER' JOIN hesk_customers c ON c\.id = tc\.customer_id/.test(sql.replace(/\s+/g, ' '))) {
      // HESK 3.7 shape: the sender comes from the customer table; u_email is the ticket's own copy.
      const byId = /WHERE t\.id = \?/.test(sql);
      const open = byId ? [db.tickets[p[0]]].filter(Boolean)
        : Object.values(db.tickets).filter(t => String(t.status) === '0' &&
            !db.ledger.some(r => r.ticket_id === Number(t.id) && r.instance === p[0]));
      const out = [];
      open.forEach(t => {
        const row = { id: String(t.id), trackid: t.trackid, name: t.name, email: t.email,
          legacy_email: t.legacy_email == null ? t.email : t.legacy_email,
          category: t.category, subject: t.subject, message: t.message, dt: t.dt, status: String(t.status) };
        for (let i = 0; i < (t.requesters || 1); i++) out.push(Object.assign({}, row));
      });
      return out;
    }
    throw new Error('fake db: unhandled query ' + sql);
  };

  return {
    db,
    // A transaction is a snapshot: rollback puts the rows back exactly as they were.
    setAutoCommit(on) {
      if (!on) snapshot = JSON.stringify({ replies: db.replies, tickets: db.tickets });
    },
    commit() { snapshot = null; },
    rollback() {
      if (snapshot) { const s = JSON.parse(snapshot); db.replies = s.replies; db.tickets = s.tickets; }
      snapshot = null;
    },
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
          // db.fail = { re, times }: make matching statements throw, `times` times.
          if (db.fail && db.fail.times > 0 && db.fail.re.test(sql)) {
            db.fail.times--;
            throw new Error('fake db: injected failure');
          }
          if (/INSERT INTO hesk_replies/.test(sql)) {
            db.replies.push({ id: db.replies.length + 1, replyto: params[0], message: params[1], message_html: params[2], staffid: params[3] });
            return 1;
          }
          const tu = /^UPDATE hesk_tickets SET (.+) WHERE id = \?$/.exec(sql);
          if (tu) {
            let k2 = 0;
            const t = db.tickets[params[params.length - 1]];
            if (!t) return 0;
            tu[1].split(', ').forEach(a => {
              const col = a.split(' = ')[0];
              if (/staffreplies = staffreplies \+ 1/.test(a)) { t.staffreplies = (t.staffreplies || 0) + 1; return; }
              if (/\?/.test(a)) t[col] = params[k2++]; else t[col] = '(now)';
            });
            return 1;
          }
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
            if (/^attempts = attempts \+ 1/.test(a)) { set.attempts = '+1'; return; }
            if (/^reply_attempts = reply_attempts \+ 1/.test(a)) { set.reply_attempts = '+1'; return; }
            set[col] = /\?/.test(a) ? params[k++] : '(now)';
          });
          const [tid, inst, from] = [params[k], params[k + 1], params[k + 2]];
          const row = db.ledger.find(r => r.ticket_id === tid && r.instance === inst && r.state === from);
          if (!row) return 0;                      // the conditional UPDATE matched nothing
          const bump = set.attempts === '+1';
          const bumpReply = set.reply_attempts === '+1';
          delete set.attempts;
          delete set.reply_attempts;
          Object.assign(row, set);
          if (bump) row.attempts = (row.attempts || 0) + 1;
          if (bumpReply) row.reply_attempts = (row.reply_attempts || 0) + 1;
          return 1;
        }
      };
    }
  };
}


module.exports = { makeDb };
