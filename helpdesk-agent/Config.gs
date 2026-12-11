/***********************************************
 * File: Config.gs
 * Description: Per-tenant configuration for the HESK help-desk agent.
 * Author: Maj Isaac Wilson IV, California Wing
 * Version: 0.6.3
 * Date: 2026-12-11
 * Changes: 0.6.3 — PEMs rebuilt from their base64 (the properties editor flattens them).
 *   0.6.2 — client certificate and key for TLS.
 *   0.6.1 — HESK_DB_SSL_CERT.
 *   0.6.0 — reply settings.
 *   0.5.0 — 'execute' mode; manifest scope widened to group membership.
 *   0.4.0 — HESK_APPROVER_IDS.
 *   0.3.0 — AGENT_LIVE_TWIN_DAYS.
 *   0.2.0 — profile eligibility rules (mirrors src/config.gs).
 *   0.1.0 — scaffold: read-only classify-and-plan.
 ***********************************************/

/**
 * WHAT THIS PROJECT IS
 *
 * A fifth standalone Apps Script project (after src/, signature-webapp/,
 * admin-webapp/ and the alias app). It watches the HESK help desk for two kinds
 * of ticket — two-step verification trouble and email-account requests — works
 * out what the right action is, and stages it for a human to approve.
 *
 * WHAT THIS PROJECT CAN CHANGE IN WORKSPACE, and nothing more: the membership of
 * groups (admin.directory.group.member), and only in AGENT_MODE=execute. Its user
 * scope is read-only, so it cannot create, edit, suspend or delete an account no
 * matter what a bug asks of it. test/HelpdeskAgent.execute.test.js pins the
 * manifest, so widening it is a visible, reviewable change.
 *
 * Like every other project here, tenant values are Script Properties, never
 * literals: `clasp push` overwrites source files but not properties. The TENANT_*
 * names match src/'s, so a tenant's values copy across unchanged.
 */

/** Modes, weakest first. Anything unrecognised falls back to the weakest. */
const AGENT_MODES = ['dry-run', 'stage', 'execute'];

/** Modes that may write the ledger and ticket notes. dry-run writes nothing anywhere. */
const AGENT_WRITING_MODES = ['stage', 'execute'];

/**
 * @returns {Object} the agent's configuration, read fresh from Script Properties
 */
function getAgentConfig_() {
  const p = PropertiesService.getScriptProperties();
  const get = function (key, fallback) {
    const v = p.getProperty(key);
    return (v === null || String(v).trim() === '') ? (fallback || '') : String(v).trim();
  };
  const int = function (key, fallback) {
    const n = parseInt(get(key), 10);
    return isNaN(n) ? fallback : n;
  };

  const requestedMode = get('AGENT_MODE', 'dry-run').toLowerCase();
  const list = function (key) {
    return get(key).split(',').map(function (x) { return x.trim(); }).filter(Boolean);
  };
  // Same alias and default as src/config.gs.
  const rawProfile = get('TENANT_PROFILE', 'seniors').toLowerCase();
  const profile = rawProfile === 'pacific' ? 'region' : rawProfile;
  const rules = agentProfileRules_(profile);

  return {
    /**
     * 'dry-run' — read tickets, log the plan, write NOTHING anywhere (default).
     * 'stage'   — also record the plan in the ledger table and post it to the
     *             ticket as a private staff note; honour /approve notes. Still
     *             changes nothing in Workspace: an approved plan waits.
     * 'execute' — everything 'stage' does, AND carries out an approved plan that
     *             re-checks clean (today: add to the 2SV setup group). The only
     *             mode that changes Workspace. Setting it is the on switch; setting
     *             it back to 'stage' is the off switch.
     */
    MODE: AGENT_MODES.indexOf(requestedMode) === -1 ? 'dry-run' : requestedMode,

    /**
     * JDBC URL of the HESK database, e.g. jdbc:mysql://db.example.org:3306/hesk.
     * The DB user should be able to SELECT on the HESK tables and INSERT/UPDATE
     * the ledger table and nothing else. Apps Script connects from Google's
     * published IP ranges, which the database host must allow.
     */
    DB_URL: get('HESK_DB_URL'),
    DB_USER: get('HESK_DB_USER'),
    DB_PASSWORD: get('HESK_DB_PASSWORD'),
    /**
     * The MySQL server's CA (or server) certificate, PEM. Apps Script's JDBC needs it
     * for a TLS connection to a server that is not Cloud SQL: with useSSL=true and no
     * certificate it fails with "Invalid argument: _serverSslCertificate". It is a
     * PUBLIC certificate, not a secret. A literal "\n" is accepted for line breaks
     * because the properties editor can flatten a pasted PEM onto one line.
     */
    DB_SSL_CERT: agentNormalizePem_(get('HESK_DB_SSL_CERT')),
    /**
     * Apps Script takes the three TLS arguments as a SET, so a TLS connection also needs
     * a client certificate and its private key (MySQL 8 generates client-cert.pem and
     * client-key.pem beside the server certificate). The KEY is a secret: it lives in
     * Script Properties like the password, and is never logged.
     */
    DB_SSL_CLIENT_CERT: agentNormalizePem_(get('HESK_DB_SSL_CLIENT_CERT')),
    DB_SSL_CLIENT_KEY: agentNormalizePem_(get('HESK_DB_SSL_CLIENT_KEY')),

    /**
     * HESK table prefix (default 'hesk_'). It is concatenated into SQL, which
     * cannot be parameterised, so it is validated to identifier characters here
     * rather than trusted: a malformed property must not become injection.
     */
    TABLE_PREFIX: agentSafePrefix_(get('HESK_TABLE_PREFIX', 'hesk_')),

    /** HESK category ids. A ticket filed in one is classified high-confidence. */
    CATEGORY_2SV: int('HESK_CATEGORY_2SV', 0),
    CATEGORY_ACCOUNT: int('HESK_CATEGORY_ACCOUNT', 0),

    /**
     * HESK staff user ids allowed to approve a plan. Blank (default) means any ACTIVE
     * staff user other than the agent itself. Set it to narrow approval to named
     * people; it can only narrow, never widen.
     */
    APPROVER_IDS: list('HESK_APPROVER_IDS').map(Number).filter(function (n) { return n > 0; }),

    /**
     * THE REPLY. The agent mails the requester itself (HESK's mailer does not fire for
     * direct database writes). It sends as the script owner (the tenant's automation@
     * account) through MailApp, so no broad mail scope is needed; REPLY_TO points
     * answers at the help desk so they land where staff will see them.
     */
    REPLY_NAME: get('AGENT_REPLY_NAME', 'IT Help Desk'),
    REPLY_TO: get('AGENT_REPLY_TO'),
    /** {trackid} and {subject} are filled in. HESK threads on the tracking id. */
    SUBJECT_FORMAT: get('AGENT_SUBJECT_FORMAT', '[#{trackid}] Re: {subject}'),
    /** e.g. https://support.example.org — adds a ticket link to the email. Optional. */
    HESK_URL: get('HESK_URL').replace(/\/+$/, ''),
    /** The status a ticket takes after the reply: 3 = Resolved (default), 2 = Replied. */
    REPLY_STATUS: int('HESK_REPLY_STATUS', 3) === 2 ? 2 : 3,

    /** The HESK staff user id the agent's notes are posted as (stage mode). */
    HESK_AGENT_USER_ID: int('HESK_AGENT_USER_ID', 0),

    /** Tickets processed per run, and how old a new ticket may be and still be worked. */
    BATCH_SIZE: Math.max(1, Math.min(int('AGENT_BATCH_SIZE', 10), 50)),
    MAX_TICKET_AGE_DAYS: int('AGENT_MAX_TICKET_AGE_DAYS', 14),

    /**
     * A member's second account counts as a LIVE twin if it is active and was signed
     * into within this many days; with one, the agent will not pick between them.
     */
    LIVE_TWIN_DAYS: Math.max(1, int('AGENT_LIVE_TWIN_DAYS', 30)),

    /** This tenant, as in src/config.gs. */
    DOMAIN: get('TENANT_DOMAIN'),
    EMAIL_DOMAIN: get('TENANT_EMAIL_DOMAIN'),
    WING: get('TENANT_WING').toUpperCase(),
    CAPWATCH_DATA_FOLDER_ID: get('TENANT_CAPWATCH_DATA_FOLDER_ID'),
    TWO_SV_GROUP: get('TENANT_2SV_SETUP_GROUP'),

    /** 'seniors' | 'cadets' — which CAPWATCH member types this tenant serves. */
    POPULATION: agentPopulationFor_(profile),

    /**
     * Who the nightly run would create an account for. Mirrors src/config.gs's
     * TENANT_PROFILES_ per profile (pinned by test/HelpdeskAgent.eligibility.test.js);
     * AGENT_EXCLUDED_ORG_IDS overrides the holding units, which differ per wing.
     */
    MEMBER_TYPES_ACTIVE: rules.MEMBER_TYPES_ACTIVE,
    CADET_LITE: rules.CADET_LITE,
    CADET_LITE_EXCLUDED_GRADES: AGENT_CADET_LITE_EXCLUDED_GRADES,
    EXCLUDED_ORG_IDS: list('AGENT_EXCLUDED_ORG_IDS').length
      ? list('AGENT_EXCLUDED_ORG_IDS') : rules.EXCLUDED_ORG_IDS,
    REQUIRE_LEVEL_I_FOR_SENIORS: rules.REQUIRE_LEVEL_I_FOR_SENIORS,
    PROFILE: profile,

    /**
     * One agent instance runs per tenant against the SAME HESK database. A
     * requester who is a cadet is skipped by the seniors instance and vice versa,
     * so a requester nobody recognises is skipped by both — unless exactly one
     * instance is told to raise it. Set this TRUE on the seniors tenant only.
     */
    ESCALATES_UNMATCHED: get('AGENT_ESCALATES_UNMATCHED', 'false').toLowerCase() === 'true',

    AUDIT_SPREADSHEET_ID: get('TENANT_AUTOMATION_SPREADSHEET_ID'),
    AUDIT_SHEET_NAME: get('AGENT_AUDIT_SHEET_NAME', 'Help Desk Agent Log')
  };
}

/**
 * @param {string} prefix
 * @returns {string} the prefix when it is only [A-Za-z0-9_], else throws
 */
/**
 * Rebuilds PEM blocks from their base64 bodies. The Script Properties editor can
 * flatten a pasted multi-line PEM (line breaks become spaces, or a literal "\n"), and a
 * PEM with the wrong line breaks is rejected by Apps Script as a generic "server
 * error". Each BEGIN/END block is re-emitted with 64-character lines; text with no
 * PEM block is returned trimmed so a bad value still fails visibly downstream.
 *
 * @param {string} raw
 * @returns {string}
 */
function agentNormalizePem_(raw) {
  const text = String(raw || '').replace(/\\n/g, '\n');
  const re = /-----BEGIN ([A-Z0-9 ]+)-----([\s\S]*?)-----END \1-----/g;
  const blocks = [];
  let m;
  while ((m = re.exec(text)) !== null) {
    const body = m[2].replace(/\s+/g, '');
    blocks.push('-----BEGIN ' + m[1] + '-----\n' + (body.match(/.{1,64}/g) || []).join('\n') +
      '\n-----END ' + m[1] + '-----');
  }
  return blocks.length ? blocks.join('\n') : text.trim();
}

/**
 * What the TLS properties look like, WITHOUT their contents: which PEM block types
 * are present and how long each body is. Header lines are public; no body is shown.
 */
function agentDescribePem_(pem) {
  if (!pem) return 'not set';
  const re = /-----BEGIN ([A-Z0-9 ]+)-----([\s\S]*?)-----END \1-----/g;
  const parts = [];
  let m;
  while ((m = re.exec(pem)) !== null) parts.push(m[1] + ' (' + m[2].replace(/\s+/g, '').length + ' base64 chars)');
  return parts.length ? parts.join(', ') : 'set (' + pem.length + ' chars) but contains NO valid PEM block';
}

function agentSafePrefix_(prefix) {
  if (!/^[A-Za-z0-9_]*$/.test(prefix)) {
    throw new Error('HESK_TABLE_PREFIX may contain only letters, digits and underscores.');
  }
  return prefix;
}

/** src/config.gs CADET_LITE_EXCLUDED_GRADES, verbatim. */
const AGENT_CADET_LITE_EXCLUDED_GRADES = ['CADET', 'C/Amn', 'C/A1C', 'C/SrA'];

/**
 * The four provisioning rules per profile — copied from TENANT_PROFILES_ in
 * src/config.gs. An unknown profile gets the seniors rules, as src/ does.
 */
function agentProfileRules_(profile) {
  const seniors = {
    MEMBER_TYPES_ACTIVE: ['', 'SENIOR', 'FIFTY YEAR', 'INDEFINITE', 'CADET SPONSOR', ''],
    CADET_LITE: false,
    EXCLUDED_ORG_IDS: ['1297', '368'],
    REQUIRE_LEVEL_I_FOR_SENIORS: true
  };
  switch (profile) {
    case 'cadets':
      return {
        MEMBER_TYPES_ACTIVE: ['', 'CADET', ''],
        CADET_LITE: true,
        EXCLUDED_ORG_IDS: ['1297', '368'],
        REQUIRE_LEVEL_I_FOR_SENIORS: true
      };
    case 'region':
      return {
        MEMBER_TYPES_ACTIVE: ['', 'SENIOR', 'FIFTY YEAR', 'INDEFINITE', 'CADET', ''],
        CADET_LITE: false,
        EXCLUDED_ORG_IDS: ['1345'],
        REQUIRE_LEVEL_I_FOR_SENIORS: false
      };
    case 'composite':
      return {
        MEMBER_TYPES_ACTIVE: ['', 'SENIOR', 'FIFTY YEAR', 'INDEFINITE', 'CADET SPONSOR', 'CADET', ''],
        CADET_LITE: false,
        EXCLUDED_ORG_IDS: ['117'],
        REQUIRE_LEVEL_I_FOR_SENIORS: false
      };
    default:
      return seniors;
  }
}

/** Which CAPWATCH population an instance of this profile serves, for ticket routing. */
function agentPopulationFor_(profile) {
  return profile === 'cadets' ? 'cadets' : 'seniors';
}
