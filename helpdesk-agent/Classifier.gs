/***********************************************
 * File: Classifier.gs
 * Description: Decides whether a HESK ticket is about 2SV, a new email account,
 * or neither. Pure — no I/O.
 * Author: Maj Isaac Wilson IV, California Wing
 * Version: 0.1.0
 * Date: 2026-12-09
 * Changes: 0.1.0 — scaffold.
 ***********************************************/

/**
 * THE CLASSIFIER ONLY CHOOSES A LABEL. It never decides who or what is acted on.
 *
 * Ticket text is typed by whoever filed it, so it is untrusted input. Nothing in
 * it is used as an address, a CAPID or a group name downstream: the requester's
 * identity comes from the HESK `email` field matched against CAPWATCH (Planner.gs),
 * and the action comes from a fixed table. The worst a hostile ticket can do here
 * is be mislabelled 'other' and left for a human.
 *
 * Conservative by construction: a ticket that looks like BOTH categories, or
 * neither, is 'other'. A missed ticket costs a human a minute; a misrouted one
 * costs a wrong action.
 *
 * A model-backed classifier can replace classifyTicket_() later without touching
 * the planner, provided it returns the same shape.
 */

const AGENT_2SV_PATTERNS = [
  /\b2\s?-?sv\b/i,
  /\btwo[\s-]?(step|factor)\b/i,
  /\b2[\s-]?(step|factor)\b/i,
  /\b(verification|authenticator|security) code/i,
  /\b(2fa|mfa)\b/i,
  /\bnew phone\b/i,
  /\blost (my )?phone\b/i,
  /\bcan'?t (sign|log) ?in\b.*\b(code|verify|verification)\b/i
];

const AGENT_ACCOUNT_PATTERNS = [
  /\b(new|create|need|request|get|set ?up)\b.{0,30}\b(email|e-mail|google|workspace)\b.{0,20}\b(account|address)\b/i,
  /\b(email|e-mail)\b.{0,10}\baccount\b.{0,20}\b(request|creat|set ?up)/i,
  /\bdon'?t (yet )?have (a |an )?(cap|cawg|\w+cap)\w* ?(email|account)\b/i,
  /\bnever (got|received) (a |my )?(welcome|account)\b/i
];

/** HTML and quoted-reply noise out, so signatures and quoted history do not vote. */
function agentPlainText_(raw) {
  return String(raw || '')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<[^>]*>/g, ' ')
    .replace(/&nbsp;/g, ' ')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/^>.*$/gm, '')
    .replace(/[ \t]+/g, ' ');
}

/**
 * @param {{category: number, subject: string, message: string}} ticket
 * @param {{CATEGORY_2SV: number, CATEGORY_ACCOUNT: number}} cfg
 * @returns {{category: string, confidence: string, signals: Array<string>}}
 *   category is '2sv' | 'new-account' | 'other'
 */
function classifyTicket_(ticket, cfg) {
  const text = agentPlainText_(ticket.subject) + '\n' + agentPlainText_(ticket.message);
  const signals = [];

  const hit2sv = AGENT_2SV_PATTERNS.some(function (re) { return re.test(text); });
  const hitAcct = AGENT_ACCOUNT_PATTERNS.some(function (re) { return re.test(text); });
  const inCat2sv = cfg.CATEGORY_2SV > 0 && Number(ticket.category) === cfg.CATEGORY_2SV;
  const inCatAcct = cfg.CATEGORY_ACCOUNT > 0 && Number(ticket.category) === cfg.CATEGORY_ACCOUNT;

  if (inCat2sv) signals.push('hesk-category:2sv');
  if (inCatAcct) signals.push('hesk-category:account');
  if (hit2sv) signals.push('text:2sv');
  if (hitAcct) signals.push('text:account');

  const wants2sv = inCat2sv || hit2sv;
  const wantsAcct = inCatAcct || hitAcct;

  // The two categories are mutually exclusive on the same ticket. A requester who
  // writes about both gets a human, because the right order of operations is a
  // judgement call (no account yet means there is nothing to enroll).
  if (wants2sv && wantsAcct) return { category: 'other', confidence: 'low', signals: signals.concat('ambiguous') };
  if (wants2sv) return { category: '2sv', confidence: inCat2sv ? 'high' : 'low', signals: signals };
  if (wantsAcct) return { category: 'new-account', confidence: inCatAcct ? 'high' : 'low', signals: signals };
  return { category: 'other', confidence: 'high', signals: signals };
}
