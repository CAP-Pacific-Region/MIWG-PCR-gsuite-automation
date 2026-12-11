/**
 * helpdesk-agent/Hesk.gs against HESK 3.7's customer tables.
 *
 * HESK 3.7 moved the sender off the ticket: `hesk_tickets.name/email` are gone, the
 * sender is the customer linked as REQUESTER (`ticket_to_customer` -> `customers`),
 * and `hesk_replies` has no `name`. This pins the queries to that shape and the
 * fail-closed sender rules: the identity gate acts only on an address that is
 * unambiguous, so a ticket whose sender cannot be vouched for gets an EMPTY address.
 *
 * Synthetic data only. Run: npm test
 */
const fs = require('fs');
const path = require('path');
const { makeChecker } = require('./helpers/apps-script');
const { makeDb } = require('./helpers/helpdesk-fake-db');

const { section, check, done } = makeChecker();
const APP = path.join(__dirname, '..', 'helpdesk-agent');
const hesk = fs.readFileSync(path.join(APP, 'Hesk.gs'), 'utf8');
const mod = new Function('console', ['Config.gs', 'Hesk.gs'].map(f => fs.readFileSync(path.join(APP, f), 'utf8')).join('\n') +
  '\n; return { heskFetchUnprocessed_, heskFetchTicket_, heskSettleSender_ };')({ log() {}, error() {} });

const cfg = { TABLE_PREFIX: 'hesk_', POPULATION: 'seniors', MAX_TICKET_AGE_DAYS: 14, BATCH_SIZE: 10 };
const t = (id, over) => Object.assign({ id: String(id), trackid: 'TRK-' + id, name: 'Sender ' + id, email: 'sender' + id + '@example.net',
  category: '5', subject: 's', message: 'm', dt: '2026-12-10 08:00:00', status: '0' }, over);
const dbWith = (tickets) => makeDb({ tickets: Object.fromEntries(tickets.map(x => [x.id, x])) });

section('The sender is the REQUESTER customer');
{
  const rows = mod.heskFetchUnprocessed_(dbWith([t(1), t(2)]), cfg);
  check('both open tickets come back with the customer\'s name and address',
    rows.map(r => [r.id, r.name, r.email]).sort(), [['1', 'Sender 1', 'sender1@example.net'], ['2', 'Sender 2', 'sender2@example.net']]);
  check('the ticket\'s own copy is only a cross-check and is not passed on', rows.some(r => 'legacy_email' in r), false);
  check('a settled sender is not marked unverified', rows.some(r => r.senderUnverified), false);
}
{
  const rows = mod.heskFetchUnprocessed_(dbWith([t(1, { legacy_email: 'SENDER1@Example.NET ' })]), cfg);
  check('case and stray spaces in the copy do not count as a disagreement', [rows[0].email, !!rows[0].senderUnverified], ['sender1@example.net', false]);
}

section('Fail closed on a sender nobody can vouch for');
{
  const rows = mod.heskFetchUnprocessed_(dbWith([t(1, { legacy_email: 'someone.else@example.net' })]), cfg);
  check('customer email and ticket copy disagree -> no address, flagged',
    [rows[0].email, rows[0].senderUnverified], ['', true]);
}
{
  const rows = mod.heskFetchUnprocessed_(dbWith([t(1, { requesters: 2 })]), cfg);
  check('two REQUESTER links on one ticket -> one row, no address, flagged',
    [rows.length, rows[0].email, rows[0].senderUnverified], [1, '', true]);
}
{
  const rows = mod.heskFetchUnprocessed_(dbWith([t(1, { email: '' })]), cfg);
  check('a customer with no email -> no address', [rows[0].email, rows[0].senderUnverified], ['', true]);
}
{
  const live = mod.heskFetchTicket_(dbWith([t(7, { legacy_email: 'someone.else@example.net' })]), cfg, 7);
  check('the live re-read used at approval and reply time applies the same rule', [live.email, live.senderUnverified], ['', true]);
  check('and it still reports the ticket status', live.status, '0');
  check('a missing ticket is still null', mod.heskFetchTicket_(dbWith([t(7)]), cfg, 99), null);
}

section('The SQL is pinned to the real HESK 3.7 columns');
{
  const sql = hesk.split('\n').filter(l => !/^\s*(\*|\/\/)/.test(l)).join('\n');
  check('tickets are never read for t.name / t.email (they no longer exist)', [/t\.name\b/.test(sql), /\bt\.email\b/.test(sql)], [false, false]);
  check('the sender comes via the REQUESTER link', [/ticket_to_customer/.test(sql), /customer_type = 'REQUESTER'/.test(sql), /customers c/.test(sql)], [true, true, true]);
  check('the sender address is the CUSTOMER\'s; the ticket\'s own copy is only the cross-check',
    [/c\.email AS email/.test(sql), /t\.u_email AS legacy_email/.test(sql), /t\.u_email AS email/.test(sql)], [true, true, false]);
  check('a note insert sets the NOT NULL attachments column (strict mode refuses it otherwise)',
    /notes \(ticket, who, dt, message, attachments\) VALUES \(\?, \?, NOW\(\), \?, ''\)/.test(sql), true);
  check('a reply insert has no `name` column and carries message_html',
    [/INSERT INTO ' \+ p \+ 'replies \(replyto, name/.test(sql), /replies \(replyto, message, message_html, dt, staffid\)/.test(sql)], [false, true]);
}

done();
