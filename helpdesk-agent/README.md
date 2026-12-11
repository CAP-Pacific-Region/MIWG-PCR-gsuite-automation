# helpdesk-agent — HESK ticket agent (classify, stage, approve, execute)

A fifth standalone Apps Script project. It watches the HESK help desk
(`support.pcrcap.org`) for two kinds of ticket — **two-step verification trouble**
and **email-account requests** — works out the right action, drafts the reply,
and stages both for a human to approve.

**What it can change in Workspace, and nothing more:** the membership of the tenant's 2SV setup
group, and only in `AGENT_MODE=execute`. Its user scope is read-only, so it cannot create, edit,
suspend or delete an account whatever a bug asks of it (`test/HelpdeskAgent.execute.test.js` pins
the manifest, so adding a scope fails the suite).

## How a ticket flows

```
HESK new ticket → Classifier → Planner (identity gate) → dry-run: log only
                                                       → stage:   ledger row + private staff note
```

| File | Role | I/O? |
|---|---|---|
| `Classifier.gs` | Label a ticket `2sv` / `new-account` / `other` | none |
| `Planner.gs` | Identity gate + the plan and draft reply | none (deps injected) |
| `Ranking.gs` | Which of a member's accounts they actually use (port of `src/`'s ranking) | none |
| `Execute.gs` | Carries out an approved plan (`add-2sv-group` only) — the only file that changes Workspace | writes |
| `Approval.gs` | Staff `/approve` note → approved plan, re-checked against live state before anything may act | none (reads/writes ledger + notes) |
| `Eligibility.gs` | Would the nightly run create this member an account here? (port of `src/`'s gate) | none |
| `Hesk.gs` | The only file that talks to MySQL (JDBC, bound parameters) | DB |
| `Directory.gs` | Read-only CAPWATCH / Directory / group lookups | reads |
| `Main.gs` | Entry points, run loop, audit | orchestrates |
| `Config.gs` | Script Properties → config | props |

### The identity gate

A ticket's name and email are whatever the requester typed. The agent acts only
when the sender's address is one CAPWATCH holds for **exactly one** member, and
then acts on **that member's own account, found by CAPID** — never on an address
or name quoted in the ticket body. It always refuses: admin accounts, suspended
accounts, already-enrolled accounts (a lost device needs a person), duplicate
accounts, non-ACTIVE members. `test/HelpdeskAgent.test.js` pins each.

### Plans

`skip` · `escalate` · `reply-only` · `add-2sv-group` · `create-account`.
In Phase 1 the last two are *proposals* only. The 2SV group add relies on the
existing nightly `TwoSvSetupGroup.gs` prune (removal on enrollment or after 7
days), so an exemption cannot become permanent.

## Setup

1. **Script projects exist, one per tenant, owned by that tenant's `automation@` account** (the
   identity the trigger runs as, and the one with the send-as the reply step needs — not an
   individual's admin account). Targets: `helpdesk-agent-seniors.clasp.json` and
   `helpdesk-agent-cadets.clasp.json`. Each tenant's scripts use a **named clasp login**:
   `npx clasp login --user automation-seniors` / `--user automation-cadets`, signed in as that
   tenant's `automation@`, with the Apps Script API switched on at
   script.google.com/home/usersettings. Deploy with `npm run push:helpdesk:seniors` /
   `npm run push:helpdesk:cadets` (`--force`: the repo's manifest wins). Nothing to deploy as a web app.
2. **Allow Google's IP ranges** on the HESK database host, and create a DB user:
   Run these with **your HESK database selected** (in phpMyAdmin, click it first); the table names
   below assume the default `hesk_` prefix and deliberately carry no database name. On cPanel hosting
   the database and user names are prefixed (e.g. `account_hesk`), and users and privileges are managed
   under *MySQL Databases* instead of `CREATE USER`/`GRANT`; the column-limited `UPDATE` grant may not
   be available there, in which case grant `UPDATE` on `hesk_tickets` and rely on the code.

   ```sql
   CREATE USER 'gas_agent'@'%' IDENTIFIED BY '...';
   GRANT SELECT ON hesk_tickets TO 'gas_agent'@'%';
   GRANT SELECT ON hesk_categories TO 'gas_agent'@'%';
   GRANT SELECT ON hesk_users TO 'gas_agent'@'%';
   GRANT SELECT, INSERT ON hesk_notes TO 'gas_agent'@'%';
   -- the reply path (execute mode): record the reply, resolve the ticket
   GRANT SELECT, INSERT ON hesk_replies TO 'gas_agent'@'%';
   GRANT UPDATE (status, lastchange, lastreplier, replierid, staffreplies, closedat, closedby)
     ON hesk_tickets TO 'gas_agent'@'%';   -- columns only: no other ticket field is writable
   GRANT SELECT, INSERT, UPDATE ON hesk_agent_actions TO 'gas_agent'@'%';

   CREATE TABLE hesk_agent_actions (
     ticket_id  INT UNSIGNED NOT NULL,
     instance   VARCHAR(16)  NOT NULL,          -- 'seniors' | 'cadets'
     trackid    VARCHAR(13)  NOT NULL,
     category   VARCHAR(16)  NOT NULL,
     action     VARCHAR(24)  NOT NULL,
     state      VARCHAR(16)  NOT NULL,          -- skipped | escalated | staged | approved | executed | replied | reply-failed | failed | stale
     plan_json  TEXT         NOT NULL,
     created_at DATETIME     NOT NULL,
     updated_at DATETIME     NOT NULL,
     attempts   TINYINT UNSIGNED NOT NULL DEFAULT 0,  -- execution attempts so far
     reply_attempts TINYINT UNSIGNED NOT NULL DEFAULT 0,  -- reply attempts so far
     approved_by      INT UNSIGNED NULL,       -- HESK staff id who approved
     approval_note_id INT UNSIGNED NULL,
     approved_at      DATETIME     NULL,
     detail     VARCHAR(255) NULL,              -- why a plan went stale / failed
     PRIMARY KEY (ticket_id, instance)
   );
   ```
   Already created the table before 0.6.0? `ALTER TABLE hesk_agent_actions ADD COLUMN
   reply_attempts TINYINT UNSIGNED NOT NULL DEFAULT 0 AFTER attempts;`
3. **Create a HESK staff user** for the agent (its id is `HESK_AGENT_USER_ID`).
4. **Script Properties** (the `TENANT_*` ones copy from `config-tenants/<tenant>.json`):

   | Property | Meaning |
   |---|---|
   | `HESK_DB_URL` / `HESK_DB_USER` / `HESK_DB_PASSWORD` | `jdbc:mysql://host:3306/hesk` and credentials |
   | `HESK_DB_SSL_CERT` | the MySQL server's CA or server certificate (PEM, public). **Required whenever the URL has `useSSL=true`** — without it Apps Script fails with `Invalid argument: _serverSslCertificate`. On the server: `cat /var/lib/mysql/ca.pem` (or `openssl s_client -starttls mysql -connect localhost:3306 -showcerts`). Pasting it on one line with literal `\n` for the breaks also works |
   | `HESK_DB_SSL_CLIENT_CERT` / `HESK_DB_SSL_CLIENT_KEY` | the client certificate and **private key** (`client-cert.pem`, `client-key.pem` beside the server certificate in MySQL's data directory). Apps Script takes all three TLS arguments as a set, so these are required with `HESK_DB_SSL_CERT`. **The key is a secret**: type it only into Script Properties, never into chat or a file in the repo |
   | `HESK_TABLE_PREFIX` | default `hesk_` |
   | `HESK_CATEGORY_2SV`, `HESK_CATEGORY_ACCOUNT` | category ids; a ticket filed there is high-confidence |
   | `HESK_AGENT_USER_ID` | staff user the notes and replies post as |
   | `AGENT_REPLY_TO` | address answers should go to (the help desk's mailbox); blank = the sending account |
   | `AGENT_REPLY_NAME` | display name on the email, default `IT Help Desk` |
   | `AGENT_SUBJECT_FORMAT` | default `[#{trackid}] Re: {subject}`; HESK threads replies on the tracking id |
   | `HESK_URL` | optional, e.g. `https://support.example.org`: adds a ticket link to the email |
   | `HESK_REPLY_STATUS` | status after the reply: `3` resolved (default) or `2` replied |
   | `AGENT_MODE` | `dry-run` (default, writes nothing) · `stage` (ledger + notes, approvals honoured, nothing executed) · `execute` (also carries out approved plans) |
   | `AGENT_ESCALATES_UNMATCHED` | `true` on the **seniors** instance only |
   | `HESK_APPROVER_IDS` | optional, comma-separated HESK staff ids allowed to approve; blank = any active staff user except the agent |
   | `AGENT_LIVE_TWIN_DAYS` | default `30`: a second active account used this recently blocks the pick |
   | `AGENT_EXCLUDED_ORG_IDS` | optional: holding-unit org ids, overriding the profile's (they differ per wing) |
   | `TENANT_DOMAIN`, `TENANT_EMAIL_DOMAIN`, `TENANT_WING`, `TENANT_PROFILE`, `TENANT_CAPWATCH_DATA_FOLDER_ID`, `TENANT_2SV_SETUP_GROUP` | as in `src/` |

   One instance runs per tenant against the same HESK database; each skips the
   other population's members, which is why exactly one must escalate unmatched
   senders.
5. Run `previewHelpdeskAgent()` from the editor (forces dry-run), read the log,
   then set `AGENT_MODE=stage` and run `installHelpdeskAgentTrigger()`.

## Approving a plan

A staged note ends with the exact line to type. A staffer adds a **private note** to the ticket
containing only `/approve <plan id>`. A requester cannot write a staff note, so the approval
can't be forged by whoever filed the ticket. It is honoured only if the author is an **active
staff user other than the agent** (and on `HESK_APPROVER_IDS` when that is set), the id matches
**this** plan, and the note is later than the staging. The approver is recorded on the ledger row.

Approval is **not** execution, and a stored plan is never replayed. After an approval is claimed
(`staged → approved`, one conditional `UPDATE`, so only one run can win), the agent re-runs the
whole planner against live state and needs the **same plan id** back. If the member enrolled, was
suspended, became an admin, a colleague already resolved the ticket, or anything else shifted, the
plan goes `stale`, staff are told in a note, and nothing is done. The plan id covers *what would be
done, to whom* (action, CAPID, account, group), not the draft wording, so editing a reply does not
invalidate an approval. Approval handling only runs in `stage` mode.

## Executing

In `execute` mode an approved plan that re-checks clean is carried out. **Today that is one
action: add the member's own account to this tenant's 2SV setup group.** Details that matter:

- It acts on the **fresh** plan from the re-check, never the stored one, and the group must equal
  `TENANT_2SV_SETUP_GROUP` — no other group's membership can change.
- **Idempotent and verified:** an address already in the group counts as done, and membership is
  read back afterwards; an add that can't be confirmed is an error, not a success.
- **Bounded retries:** each attempt is counted *before* it runs; after `3` failed attempts the plan
  goes `failed` and staff are told. It is never retried forever.
- The nightly `TwoSvSetupGroup.gs` prune still removes the member on enrollment or after 7 days.
- **The requester is then answered** (next section).
- `stage` is the off switch: setting `AGENT_MODE` back to `stage` stops all execution at once.

## The reply

HESK's own mailer is PHP and does not fire for rows written to its database, so the agent mails the
requester itself and then records what it sent. Runs last in each pass, only in `execute` mode, over
plans in state `executed` (`executed → replied`, or `reply-failed`).

- **One recipient:** the ticket's sender, the exact address the identity gate matched. No cc/bcc, and
  nothing lifted from the ticket body. If the ticket's address no longer equals the one the plan was
  made for, nothing is sent and staff are told (`requester-address-changed`).
- **The text is the plan's draft**, built from the member's record, never from ticket text, and never
  containing a password. The subject is one line (no header injection) and carries the tracking id.
- **Sent as the script owner (the tenant's `automation@`) through `MailApp`** (scope
  `script.send_mail`, not full Gmail). Answers go to `AGENT_REPLY_TO`.
- **At most once per recorded outcome.** Order is send, then record, then ledger. A reply the agent
  already wrote on the ticket stops a second send. A send that succeeded but could not be recorded
  is remembered (`detail = sent`) and the retry records it *without* sending again. The recording (a
  `replies` row, plus status/lastchange/closedat on the ticket) is one transaction, so a ticket never
  reads "resolved" without its reply. The one unavoidable window, a crash between send and record,
  can duplicate a harmless email; the reverse order could leave a ticket "answered" with nobody told.
- **Bounded:** 3 reply attempts, counted before sending; then `reply-failed`, the ticket stays open
  and staff get a note saying the change was made but the reply was not.
- A ticket a colleague already resolved is not replied to again.
- **Verified against HESK 3.7's schema** (column names, 2026-12-11): the sender is the REQUESTER customer, not `tickets.name/email`; `replies` has no `name`. **Still to verify on staging:** what `replies` and `notes` require beyond the columns written (NOT NULL columns without defaults), and how `message` vs `message_html` render. Older HESK versions have a different shape and are not supported.
  The queries are written from the documented 3.x schema and have only run against the fake.

**Enabling it:** the manifest's scopes changed (`admin.directory.group.member` replaces the
read-only one; `script.send_mail` is added for the reply), so the project owner (the tenant's
`automation@`) must **re-authorize in the editor** — run any function once —
before the trigger can run, on each of the seniors and cadets projects. Run in `stage` for a while
first and watch approvals work before setting `execute`.

## Before trusting it

- **Verify the SQL on a staging HESK copy first.** `Hesk.gs` is written against
  HESK's documented schema and has only been exercised against fakes
  (`test/HelpdeskAgent.test.js`). Check `tickets.status = 0`, the `notes` columns,
  and that `who` is the staff-user id on your version.
- **Account eligibility is `src/`'s gate**, ported in `Eligibility.gs`: ACTIVE status, not in a
  holding unit, member type provisioned on this tenant, cadet-lite grades excluded (cadets),
  and Level I for new seniors (MbrAchievements AchvID 96 *or* a `SeniorLevel.txt` LV1 row).
  `test/HelpdeskAgent.eligibility.test.js` runs `src/config.gs` and
  `loadLevel1CompletedCapids()` against the agent's copies so drift fails the suite. Two
  deliberate differences: a **blank member type is refused** (src's list has `''` sentinels that
  would accept it), and the **cadet-transition Level I exemption is not applied** — it needs
  cross-tenant credentials this project doesn't hold — so a transitioning ex-cadet escalates
  with a note telling staff to check for a cadet-tenant account.
- A missing `MbrAchievements.txt` / `SeniorLevel.txt` **stops the ticket** (it retries next run)
  rather than reading as "no Level I".
- **With several accounts for one CAPID the agent uses `src/`'s ranking** (`Ranking.gs`: most
  recent login first — the canonical-looking twin is usually the dead one), and counts only
  *live* carriers: a retired twin's `duplicate_retired_capid` marker is not a CAPID. The ranking
  and that filter are run against both `src/` and `admin-webapp/` over generated account sets
  (`test/HelpdeskAgent.ranking.test.js`). One addition: if the runner-up is also **active and
  signed in within `AGENT_LIVE_TWIN_DAYS`** (default 30) the member may use both, so the agent
  declines to pick and escalates. Lower-ranked dormant twins are listed in the staff note.

## Phases

1. **Now:** classify, plan, stage (this scaffold).
2. ~~Port the eligibility gate~~ (0.2.0), ~~the account ranking~~ (0.3.0), ~~ledger state machine,
   approval reader and re-plan guard~~ (0.4.0), ~~execute `add-2sv-group`~~ (0.5.0), ~~the reply path~~ (0.6.0) — done. Next: widen scopes
   (`admin.directory.group.member`, user create) in a reviewed change; add an
   **execute** step that runs a staged plan once a staffer approves it in HESK,
   posts the public reply and resolves the ticket. Reply path (`Reply.gs`, 0.6.0) done; next:
   the account-request action, execute-mode rails (daily cap, approve-first-N), staging rollout.
3. Optionally a model-backed classifier behind the same `classifyTicket_()`
   shape, and per-category auto-approval once the staged plans have proven right.
