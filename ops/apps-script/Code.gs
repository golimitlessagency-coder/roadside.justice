/**
 * Roadside Justice - lead intake (Google Apps Script Web App)
 *
 * SETUP (once):
 * 1. Create a Google Sheet. Open Extensions -> Apps Script and paste this file as Code.gs.
 * 2. Project Settings -> Script properties -> add:
 *      SHARED_SECRET : a long random string (same value you put in Vercel as LEAD_WEBHOOK_SECRET)
 *      OWNER_EMAIL   : receives EVERY lead (comma-separated list allowed)
 *      BUYER_EMAIL   : receives ONLY leads with send_to_buyer = true (qualified + Connecticut)
 *      BUYER_SHEET_ID: (optional) ID of a SEPARATE Google Sheet that you share with the buyer (Viewer).
 *                      Only qualified Connecticut leads are copied there, with minimal fields.
 *                      NEVER share the main lead sheet with the buyer: it holds every lead.
 * 3. Deploy -> New deployment -> type "Web app".
 *      Execute as: Me.   Who has access: Anyone.
 *    Copy the Web app URL into Vercel as LEAD_WEBHOOK_URL.
 * 4. After ANY code change: Deploy -> Manage deployments -> edit -> New version -> Deploy.
 *
 * No secrets live in this file (it is safe to keep in a public repo).
 */

var LEADS_SHEET = 'Leads';
var PARTIALS_SHEET = 'Partials';

var LEAD_COLUMNS = [
  'received_at', 'event_id', 'lead_status', 'route_to', 'sent_to_buyer', 'email_status',
  'first_name', 'last_name', 'phone', 'email', 'accident_state',
  'q1_timing', 'q2_injured', 'q3_fault', 'q4_medical', 'q5_has_lawyer',
  'disqualify_reasons', 'consent_text',
  'utm_source', 'utm_medium', 'utm_campaign', 'utm_content', 'utm_term',
  'fbclid', 'gclid', 'campaign_id', 'adset_id', 'ad_id', 'placement',
  'page_url', 'ip', 'user_agent', 'trustedform_cert_url',
  'who_in_accident', 'injured_name', 'injured_relationship'
];

// What the buyer is allowed to see (no tracking data, no IP, no unqualified or out-of-state leads).
var BUYER_SHEET = 'Leads';
var BUYER_COLUMNS = [
  'received_at', 'first_name', 'last_name', 'phone', 'email', 'accident_state',
  'q1_timing', 'q2_injured', 'q3_fault', 'q4_medical', 'q5_has_lawyer',
  'who_in_accident', 'injured_name', 'injured_relationship'
];

var PARTIAL_COLUMNS = [
  'received_at', 'q1_timing', 'q2_injured', 'q3_fault', 'q4_medical', 'q5_has_lawyer', 'accident_state',
  'utm_source', 'utm_campaign', 'fbclid', 'gclid', 'page_url'
];

function doGet() {
  return json_({ ok: false });
}

function doPost(e) {
  var props = PropertiesService.getScriptProperties();
  var data;
  try {
    data = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: 'bad_json' });
  }

  var secret = props.getProperty('SHARED_SECRET');
  if (!secret || data.secret !== secret) {
    return json_({ ok: false, error: 'unauthorized' });
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    if (data.partial) {
      var ps = sheet_(ss, PARTIALS_SHEET, PARTIAL_COLUMNS);
      ps.appendRow(rowFrom_(PARTIAL_COLUMNS, {
        received_at: new Date(), q1_timing: data.q1, q2_injured: data.q2, q3_fault: data.q3,
        q4_medical: data.q4, q5_has_lawyer: data.q5, accident_state: data.accident_state,
        utm_source: data.utm_source, utm_campaign: data.utm_campaign,
        fbclid: data.fbclid, gclid: data.gclid, page_url: data.page_url
      }));
      return json_({ ok: true });
    }

    var sh = sheet_(ss, LEADS_SHEET, LEAD_COLUMNS);

    // De-duplicate retries: same event_id already stored -> do nothing (no second email).
    if (data.event_id && alreadyStored_(sh, data.event_id)) {
      return json_({ ok: true, duplicate: true });
    }

    var sendToBuyer = data.send_to_buyer === true;
    var record = {
      received_at: new Date(),
      event_id: data.event_id,
      lead_status: data.lead_status,
      route_to: data.route_to,
      sent_to_buyer: sendToBuyer ? 'YES' : 'no',
      email_status: 'pending',
      first_name: data.first_name, last_name: data.last_name, phone: data.phone, email: data.email,
      accident_state: data.accident_state,
      q1_timing: data.q1, q2_injured: data.q2, q3_fault: data.q3, q4_medical: data.q4, q5_has_lawyer: data.q5,
      disqualify_reasons: (data.disqualify_reasons || []).join(', '),
      consent_text: data.consent_text,
      utm_source: data.utm_source, utm_medium: data.utm_medium, utm_campaign: data.utm_campaign,
      utm_content: data.utm_content, utm_term: data.utm_term,
      fbclid: data.fbclid, gclid: data.gclid, campaign_id: data.campaign_id,
      adset_id: data.adset_id, ad_id: data.ad_id, placement: data.placement,
      page_url: data.page_url, ip: data.ip, user_agent: data.user_agent,
      trustedform_cert_url: data.trustedform_cert_url,
      who_in_accident: data.who_in_accident, injured_name: data.injured_name,
      injured_relationship: data.injured_relationship
    };

    // 1) Store first, so a lead is never lost even if email fails.
    sh.appendRow(rowFrom_(LEAD_COLUMNS, record));
    var rowIndex = sh.getLastRow();

    // 2) Notify.
    var status = [];
    try {
      var owner = props.getProperty('OWNER_EMAIL');
      if (owner) {
        MailApp.sendEmail({
          to: owner,
          subject: ownerSubject_(data, sendToBuyer),
          body: ownerBody_(data, sendToBuyer)
        });
        status.push('owner:sent');
      } else {
        status.push('owner:no_address');
      }
    } catch (err) {
      status.push('owner:FAILED ' + String(err).slice(0, 80));
    }

    if (sendToBuyer) {
      var buyerSheetId = props.getProperty('BUYER_SHEET_ID');
      if (buyerSheetId) {
        try {
          var bs = sheet_(SpreadsheetApp.openById(buyerSheetId), BUYER_SHEET, BUYER_COLUMNS);
          bs.appendRow(rowFrom_(BUYER_COLUMNS, record));
          status.push('buyer_sheet:ok');
        } catch (err) {
          status.push('buyer_sheet:FAILED ' + String(err).slice(0, 80));
        }
      }
      try {
        var buyer = props.getProperty('BUYER_EMAIL');
        if (!buyer) throw new Error('BUYER_EMAIL not set');
        MailApp.sendEmail({
          to: buyer,
          subject: 'New qualified lead - ' + data.first_name + ' ' + data.last_name + ' (Connecticut)',
          body: buyerBody_(data)
        });
        status.push('buyer:sent');
      } catch (err) {
        status.push('buyer:FAILED ' + String(err).slice(0, 80));
      }
    }

    sh.getRange(rowIndex, LEAD_COLUMNS.indexOf('email_status') + 1).setValue(status.join(' | '));
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- helpers ---------- */

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_(ss, name, columns) {
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(columns);
    sh.setFrozenRows(1);
  } else if (sh.getLastColumn() < columns.length) {
    // Existing sheet from before new columns were added: write the missing header names.
    var have = sh.getLastColumn();
    sh.getRange(1, have + 1, 1, columns.length - have).setValues([columns.slice(have)]);
  }
  return sh;
}

// Prevent spreadsheet formula injection: values starting with = + - @ are stored as text.
function cell_(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return v;
  var t = String(v);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

function rowFrom_(columns, record) {
  return columns.map(function (c) { return cell_(record[c]); });
}

function alreadyStored_(sh, eventId) {
  var last = sh.getLastRow();
  if (last < 2) return false;
  var col = LEAD_COLUMNS.indexOf('event_id') + 1;
  var found = sh.getRange(2, col, last - 1, 1).createTextFinder(eventId).matchEntireCell(true).findNext();
  return !!found;
}

function prettyPhone_(p) {
  var d = String(p || '').replace(/\D/g, '');
  if (d.length === 11 && d.charAt(0) === '1') d = d.slice(1);
  return d.length === 10 ? '(' + d.slice(0, 3) + ') ' + d.slice(3, 6) + '-' + d.slice(6) : String(p || '');
}

function whoText_(data) {
  var who = data.who_in_accident || '-';
  if (data.injured_name) {
    return 'Who was in the accident: ' + who + '\n' +
      'INJURED PERSON: ' + data.injured_name + ' (' + (data.injured_relationship || 'relative') + ' of ' +
      data.first_name + ' ' + data.last_name + ', who filled out the form and is the contact below)';
  }
  return 'Who was in the accident: ' + who;
}

function answersText_(data) {
  return [
    whoText_(data),
    'Accident timing: ' + (data.q1 || '-'),
    'Injured: ' + (data.q2 || '-'),
    'Fault: ' + (data.q3 || '-'),
    'Medical care: ' + (data.q4 || '-'),
    'Already has a lawyer: ' + (data.q5 || '-'),
    'State: ' + (data.accident_state || '-')
  ].join('\n');
}

function buyerBody_(data) {
  return [
    'NEW QUALIFIED LEAD - call now',
    '',
    'Name: ' + data.first_name + ' ' + data.last_name,
    'Phone: ' + prettyPhone_(data.phone),
    'Email: ' + (data.email || '-'),
    '',
    answersText_(data),
    '',
    'Submitted: ' + data.timestamp,
    'Consent given on the form at submission time (text stored with the lead).'
  ].join('\n');
}

function ownerSubject_(data, sendToBuyer) {
  return '[' + (sendToBuyer ? 'SENT TO BUYER' : 'OWNER ONLY') + '] ' + data.lead_status + ' lead - ' +
    data.first_name + ' ' + data.last_name + ' - ' + (data.accident_state || '?');
}

function ownerBody_(data, sendToBuyer) {
  return [
    'Route: ' + data.route_to + (sendToBuyer ? ' (buyer was emailed)' : ' (buyer was NOT emailed)'),
    'Status: ' + data.lead_status + (data.disqualify_reasons && data.disqualify_reasons.length ? ' (' + data.disqualify_reasons.join(', ') + ')' : ''),
    '',
    'Name: ' + data.first_name + ' ' + data.last_name,
    'Phone: ' + prettyPhone_(data.phone),
    'Email: ' + (data.email || '-'),
    '',
    answersText_(data),
    '',
    'Campaign: ' + (data.utm_campaign || '-') + ' | source: ' + (data.utm_source || '-') +
      ' | adset: ' + (data.adset_id || '-') + ' | ad: ' + (data.ad_id || '-'),
    'Page: ' + (data.page_url || '-'),
    'TrustedForm certificate: ' + (data.trustedform_cert_url || '(none)'),
    'Submitted: ' + data.timestamp
  ].join('\n');
}
