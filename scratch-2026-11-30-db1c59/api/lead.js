// Vercel Serverless Function: POST /api/lead
// Receives quiz/contact payloads from the landing page, decides routing on the SERVER
// (never trusting the browser), and forwards the lead to a webhook (Google Apps Script or Zapier).
//
// Environment Variables (set in Vercel -> Settings -> Environment Variables):
//   LEAD_WEBHOOK_URL           (required)  Apps Script Web App URL, or a Zapier Catch Hook
//   LEAD_WEBHOOK_SECRET        (optional)  shared secret, sent in the body; Apps Script checks it
//   LEAD_PARTIAL_WEBHOOK_URL   (optional)  where to send partial quiz progress (no contact info)
//   META_CAPI_TOKEN            (optional)  Meta Conversions API access token. Without it, CAPI is skipped.
//   META_PIXEL_ID              (optional)  defaults to the Roadside Justice pixel below
//   META_TEST_EVENT_CODE       (optional)  Events Manager "Test events" code; set only while testing

const crypto = require('crypto');

const MAX_STR = 500;

/* ── META CONVERSIONS API ────────────────────────────────────────────────────
   Sends the same Lead / LeadUnqualified event the browser pixel fires, using the SAME event_id,
   so Meta deduplicates the two. Only hashed contact details + technical identifiers are sent.
   Quiz answers (injury, fault, treatment, lawyer) are deliberately NOT sent to Meta. */
const META_PIXEL_ID_DEFAULT = '1550788670293188';
const META_GRAPH_VERSION = 'v23.0';

const sha256 = (v) => crypto.createHash('sha256').update(v).digest('hex');
const hashed = (v) => (v ? [sha256(v)] : undefined);

// Only accept a real TrustedForm certificate URL (it is shown to the buyer and stored in sheets).
function tfCertUrl(v) {
  const t = typeof v === 'string' ? v.trim() : '';
  return /^https:\/\/cert\.trustedform\.com\/[A-Za-z0-9]{20,80}$/.test(t) ? t : '';
}

async function sendMetaEvent(lead, fbp, fbc) {
  const token = process.env.META_CAPI_TOKEN;
  if (!token || !lead.event_id) return;
  const pixelId = process.env.META_PIXEL_ID || META_PIXEL_ID_DEFAULT;

  // US numbers: Meta expects digits with country code, e.g. 12025550123.
  const phone = lead.phone.length === 10 ? '1' + lead.phone : lead.phone;
  const clean = (v) => (v || '').toLowerCase().trim();

  const userData = {
    ph: hashed(phone),
    em: hashed(clean(lead.email)),
    fn: hashed(clean(lead.first_name)),
    ln: hashed(clean(lead.last_name)),
    client_ip_address: lead.ip || undefined,
    client_user_agent: lead.user_agent || undefined,
    fbp: fbp || undefined,
    fbc: fbc || undefined,
  };

  const body = {
    data: [{
      event_name: lead.lead_status === 'qualified' ? 'Lead' : 'LeadUnqualified',
      event_time: Math.floor(Date.now() / 1000),
      event_id: lead.event_id,
      event_source_url: lead.page_url || undefined,
      action_source: 'website',
      user_data: userData,
    }],
  };
  if (process.env.META_TEST_EVENT_CODE) body.test_event_code = process.env.META_TEST_EVENT_CODE;

  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), 4000);
  try {
    const r = await fetch(
      `https://graph.facebook.com/${META_GRAPH_VERSION}/${pixelId}/events?access_token=${encodeURIComponent(token)}`,
      { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body), signal: ctrl.signal }
    );
    if (!r.ok) console.error('meta capi failed', { status: r.status, event_id: lead.event_id });
  } catch (_) {
    console.error('meta capi error', { event_id: lead.event_id });
  } finally {
    clearTimeout(timer);
  }
}

/* ── CONSENT (TCPA) ─────────────────────────────────────────────────────────
   Canonical disclosure text. It MUST match the text shown on the form in index.html
   (CONSENT_TEXT). When the browser's copy matches, we store the server's canonical copy
   tagged with its version, so the saved proof of consent can't be forged or altered by the client.
   If you change the wording on the page, change it here too and bump CONSENT_VERSION. */
const CONSENT_VERSION = '2026-12-01-v1';
const CANONICAL_CONSENT_TEXT =
  'By clicking "GET MY ESTIMATE NOW", I confirm the information above is mine and I give my express written consent to Roadside Justice and the participating law firms listed in our Partner List to contact me by call, text, and email at the number and email provided, including by autodialed and prerecorded messages, about my accident. Consent is not a condition of any purchase or of receiving legal services. Message and data rates may apply. See our Privacy Policy and Terms of Use.';

const normText = (t) => String(t || '').replace(/\s+/g, ' ').trim();

function consentRecord(clientText) {
  const ok = normText(clientText) === normText(CANONICAL_CONSENT_TEXT);
  return ok
    ? `[consent ${CONSENT_VERSION} verified] ${CANONICAL_CONSENT_TEXT}`
    : `[consent text NOT verified - differs from server copy ${CONSENT_VERSION}] ${s(clientText, 2000)}`;
}

const s = (v, max = MAX_STR) =>
  typeof v === 'string' ? v.trim().slice(0, max) : '';

function parseBody(req) {
  const b = req.body;
  if (b && typeof b === 'object') return b;
  if (typeof b === 'string') {
    try { return JSON.parse(b); } catch (_) { return null; }
  }
  return null;
}

// Browsers send Origin on cross-origin POSTs. Reject when it does not match our own host.
function sameOrigin(req) {
  const origin = req.headers.origin;
  if (!origin) return true; // sendBeacon / same-origin requests may omit it
  try {
    return new URL(origin).host === req.headers.host;
  } catch (_) {
    return false;
  }
}

// Success = HTTP ok AND the webhook says so ({ok:true} from Apps Script, {status:"success"} from Zapier).
async function forward(url, payload) {
  for (let attempt = 0; attempt < 2; attempt++) {
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), 10000);
    try {
      const r = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload),
        signal: ctrl.signal,
        redirect: 'follow',
      });
      clearTimeout(timer);
      if (r.ok) {
        const text = await r.text();
        try {
          const j = JSON.parse(text);
          if (j && (j.ok === true || j.status === 'success')) return true;
        } catch (_) { /* non-JSON response: treat as failure */ }
      }
    } catch (_) {
      clearTimeout(timer);
    }
  }
  return false;
}

// Keep only known fields so arbitrary client data never reaches downstream systems.
const TRACKING_FIELDS = [
  'utm_source', 'utm_medium', 'utm_campaign', 'utm_content', 'utm_term',
  'fbclid', 'gclid', 'campaign_id', 'adset_id', 'ad_id', 'placement',
];
const ANSWER_FIELDS = ['q1', 'q2', 'q3', 'q4', 'q5', 'q6', 'accident_state', 'who_in_accident'];

function pick(d, fields) {
  const out = {};
  for (const f of fields) out[f] = s(d[f]);
  return out;
}

/* ── ROUTING RULES (single source of truth on the server) ──────────────────
   Qualified  = had an injury (q2 != "No") and not already represented (q5). Fault does not disqualify.
   Goes to the buyer ONLY when qualified AND the accident state is Connecticut.
   Everything else is still recorded and emailed to the owner only.        */
// Connecticut area codes. A lead that says Connecticut but has a phone from another state is held for the owner.
const CT_AREA_CODES = ['203', '475', '860', '959'];

function routeLead(a, phone) {
  const reasons = [];
  if (a.q2 === 'No')             reasons.push('no_injury');
  // Fully-at-fault leads are sent to the buyer like any other qualified lead (owner's decision, Dec 2026).
  if (a.q5 === 'Yes')            reasons.push('already_represented');
  const qualified = reasons.length === 0;
  const isCT = a.accident_state === 'Connecticut';
  if (qualified && isCT && !CT_AREA_CODES.includes(String(phone || '').slice(0, 3))) {
    // Held: owner reviews it and decides whether to forward it to the buyer by hand.
    return {
      lead_status: 'qualified',
      disqualify_reasons: [],
      send_to_buyer: false,
      route_to: 'HOLD_phone_not_CT_review_before_sending_to_buyer',
    };
  }
  return {
    lead_status: qualified ? 'qualified' : 'unqualified',
    disqualify_reasons: reasons,
    send_to_buyer: qualified && isCT,
    route_to: qualified && isCT ? 'buyer_connecticut' : (qualified ? 'owner_only_other_state' : 'owner_only_unqualified'),
  };
}

module.exports = async function handler(req, res) {
  if (req.method !== 'POST') {
    res.setHeader('Allow', 'POST');
    return res.status(405).json({ ok: false });
  }
  if (!sameOrigin(req)) return res.status(403).json({ ok: false });

  const d = parseBody(req);
  if (!d) return res.status(400).json({ ok: false, error: 'bad_request' });

  // Honeypot: real users never fill this hidden field.
  if (s(d.website)) return res.status(200).json({ ok: true });

  const common = {
    ...pick(d, ANSWER_FIELDS),
    ...pick(d, TRACKING_FIELDS),
    page_url: s(d.page_url, 1000),
    timestamp: new Date().toISOString(),
  };
  const secret = process.env.LEAD_WEBHOOK_SECRET || '';

  // Partial quiz progress: no contact details, separate (optional) webhook.
  if (d.partial === true) {
    const partialUrl = process.env.LEAD_PARTIAL_WEBHOOK_URL;
    if (partialUrl) await forward(partialUrl, { ...common, partial: true, secret });
    return res.status(204).end();
  }

  let phone = s(d.phone, 20).replace(/\D/g, '');
  if (phone.length === 11 && phone[0] === '1') phone = phone.slice(1);
  const first = s(d.first_name, 80);
  const last = s(d.last_name, 80);
  const invalid = !first || !last || phone.length !== 10 || /^1?555555/.test(phone);
  const routing = invalid
    ? { lead_status: 'invalid_submission', disqualify_reasons: ['invalid_fields'], send_to_buyer: false, route_to: 'owner_only_invalid' }
    : routeLead(common, phone);

  const lead = {
    ...common,
    ...routing,                            // server-decided; ignores lead_status/route_to from the browser
    first_name: first,
    last_name: last,
    phone,
    email: s(d.email, 200),
    injured_name: s(d.injured_name, 120),
    injured_relationship: s(d.injured_relationship, 40),
    consent_text: consentRecord(d.consent_text),
    trustedform_cert_url: tfCertUrl(d.trustedform_cert_url),
    event_id: s(d.event_id, 80),
    ip: (req.headers['x-forwarded-for'] || '').split(',')[0].trim(),
    user_agent: s(req.headers['user-agent'], 300),
    secret,
  };

  const url = process.env.LEAD_WEBHOOK_URL;
  if (!url) {
    console.error('lead delivery not configured: LEAD_WEBHOOK_URL missing');
    return res.status(500).json({ ok: false, error: 'not_configured' });
  }

  const ok = await forward(url, lead);
  if (invalid) {
    // Saved + emailed to the owner only (never the buyer, no Meta event). Browser is told to fix the fields.
    return res.status(400).json({ ok: false, error: 'invalid_fields' });
  }
  if (!ok) {
    // Never log lead contents (PII). Log only that delivery failed.
    console.error('lead delivery failed', { event_id: lead.event_id });
    return res.status(502).json({ ok: false, error: 'delivery_failed' });
  }

  // Best-effort: never fails the request. Errors are logged without personal data.
  await sendMetaEvent(lead, s(d.fbp, 200), s(d.fbc, 200));

  return res.status(200).json({ ok: true });
};
