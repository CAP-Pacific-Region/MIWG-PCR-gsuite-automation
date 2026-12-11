/**
 * helpdesk-agent/Hesk.gs heskConnect_ — how the database connection is opened.
 *
 * Apps Script's JDBC refuses a TLS connection to a non-Cloud-SQL MySQL unless the
 * server certificate is passed as `_serverSslCertificate`. These tests pin that the
 * certificate is passed (and only then), that the password is never put in the URL,
 * and that asking for TLS without a certificate fails with an instruction rather than
 * Google's opaque "Invalid argument".
 *
 * All values are synthetic placeholders. Run: npm test
 */
const fs = require('fs');
const path = require('path');
const { makeChecker } = require('./helpers/apps-script');

const { section, check, done } = makeChecker();
const APP = path.join(__dirname, '..', 'helpdesk-agent');
const source = ['Config.gs', 'Hesk.gs'].map(f => fs.readFileSync(path.join(APP, f), 'utf8')).join('\n');

function load(props) {
  const calls = [];
  const Jdbc = { getConnection: (...args) => { calls.push(args); return { fake: true }; } };
  const PropertiesService = { getScriptProperties: () => ({ getProperty: k => (k in props ? props[k] : null) }) };
  const mod = new Function('Jdbc', 'PropertiesService', 'console',
    source + '\n; return { heskConnect_, getAgentConfig_ };')(Jdbc, PropertiesService, { log() {}, error() {} });
  return { mod, calls };
}
// Booleans only: a credential-derived value must never reach check(), which logs its arguments.
const flag = (c) => (c ? true : false);
const CCERT = '-----BEGIN CERTIFICATE-----\nMIIBclientplaceholder\n-----END CERTIFICATE-----';
const CKEY = '-----BEGIN RSA PRIVATE KEY-----\nMIIEplaceholder\n-----END RSA PRIVATE KEY-----';
const CERT = '-----BEGIN CERTIFICATE-----\nMIIBplaceholder\n-----END CERTIFICATE-----';
const tls = { HESK_DB_SSL_CERT: CERT, HESK_DB_SSL_CLIENT_CERT: CCERT, HESK_DB_SSL_CLIENT_KEY: CKEY };
const base = { HESK_DB_URL: 'jdbc:mysql://db.example.org:3306/hesk?useSSL=true', HESK_DB_USER: 'u', HESK_DB_PASSWORD: 'pw-placeholder' };

section('With a certificate');
{
  const { mod, calls } = load(Object.assign({}, tls, base));
  mod.heskConnect_(mod.getAgentConfig_());
  check('all three TLS arguments are handed over together',
    [calls[0][1]._serverSslCertificate, calls[0][1]._clientSslCertificate, flag(calls[0][1]._clientSslKey === CKEY)],
    [CERT, CCERT, true]);
  check('user and password go in the info object, not the URL',
    [calls[0][1].user, flag(calls[0][1].password === 'pw-placeholder'), flag(calls[0][0].indexOf('pw-placeholder') === -1)],
    ['u', true, true]);
}
{
  const { mod, calls } = load(Object.assign({}, tls, base, { HESK_DB_SSL_CERT: CERT.replace(/\n/g, '\\n'),
    HESK_DB_SSL_CLIENT_KEY: CKEY.replace(/\n/g, '\\n') }));
  mod.heskConnect_(mod.getAgentConfig_());
  check('one-line PEMs with literal \\n are restored to real line breaks',
    [calls[0][1]._serverSslCertificate, flag(calls[0][1]._clientSslKey === CKEY)], [CERT, true]);
}

section('PEMs are rebuilt however the editor stored them');
{
  const body = 'A'.repeat(130);
  const good = '-----BEGIN CERTIFICATE-----\n' + 'A'.repeat(64) + '\n' + 'A'.repeat(64) + '\nAA\n-----END CERTIFICATE-----';
  const forms = {
    'real line breaks': good,
    'CRLF': good.replace(/\n/g, '\r\n'),
    'literal backslash-n': good.replace(/\n/g, '\\n'),
    'flattened to spaces': good.replace(/\n/g, ' '),
    'one unbroken body': '-----BEGIN CERTIFICATE----- ' + body + ' -----END CERTIFICATE-----',
    'leading/trailing blanks': '  \n' + good + '\n  '
  };
  const { mod } = load(Object.assign({}, tls, base));
  for (const k of Object.keys(forms)) {
    const { mod: m } = load(Object.assign({}, tls, base, { HESK_DB_SSL_CERT: forms[k] }));
    check(k + ' -> 64-column PEM', m.getAgentConfig_().DB_SSL_CERT, good);
  }
  const two = good + '\n' + good.replace(/\n/g, ' ');
  const { mod: m2 } = load(Object.assign({}, tls, base, { HESK_DB_SSL_CERT: two }));
  check('a chain of two certificates keeps both blocks', (m2.getAgentConfig_().DB_SSL_CERT.match(/BEGIN CERTIFICATE/g) || []).length, 2);
  const { mod: m3 } = load(Object.assign({}, tls, base, { HESK_DB_SSL_CERT: 'not a pem' }));
  check('text with no PEM block is left visible, not invented', m3.getAgentConfig_().DB_SSL_CERT, 'not a pem');
  const { mod: m4 } = load(Object.assign({}, tls, base, { HESK_DB_SSL_CLIENT_KEY: CKEY.replace(/\n/g, ' ') }));
  check('a flattened RSA private key is rebuilt too', flag(m4.getAgentConfig_().DB_SSL_CLIENT_KEY === CKEY), true);
}

section('Without the full set');
for (const [label, miss] of [['no client certificate', 'HESK_DB_SSL_CLIENT_CERT'], ['no client key', 'HESK_DB_SSL_CLIENT_KEY']]) {
  const p = Object.assign({}, tls, base); delete p[miss];
  const { mod, calls } = load(p);
  let msg = '';
  try { mod.heskConnect_(mod.getAgentConfig_()); } catch (e) { msg = e.message; }
  check(label + ': refused with an instruction, nothing dialled', [/SSL_CLIENT/.test(msg), calls.length], [true, 0]);
}
section('Without one');
{
  const { mod, calls } = load(base);
  let msg = '';
  try { mod.heskConnect_(mod.getAgentConfig_()); } catch (e) { msg = e.message; }
  check('TLS requested with no certificate: refused with an instruction, nothing dialled',
    [/HESK_DB_SSL_CERT/.test(msg), calls.length], [true, 0]);
}
{
  const { mod, calls } = load(Object.assign({}, base, { HESK_DB_URL: 'jdbc:mysql://db.example.org:3306/hesk' }));
  mod.heskConnect_(mod.getAgentConfig_());
  check('a plain URL still connects the plain way',
    [calls[0].length, calls[0][1], flag(calls[0][2] === 'pw-placeholder')], [3, 'u', true]);
}

done();
