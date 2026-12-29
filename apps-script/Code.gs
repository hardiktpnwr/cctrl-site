/**
 * CCtrl — Leads & Enrollments Backend (Google Apps Script)
 * --------------------------------------------------------
 * Bound to Spreadsheet: "CCtrl — Leads & Enrollments"
 *
 * Handles:
 *  1. CORS-safe POST requests (Content-Type: text/plain;charset=utf-8 JSON)
 *     from /workshop, /cohort, /community (and future /docs)
 *  2. Auto-routing into Master_Log + offer-specific tab (auto-creates new tabs
 *     whenever you change BATCH_TAB_ID for a future Sunday session)
 *  3. Deduplication (prevents duplicate confirmation/reminder emails)
 *  4. Daily email quota guard (MailApp.getRemainingDailyQuota()) logged cleanly
 *     into Settings!B16 so you never silently lose an email
 *  5. Instant confirmation email + instant admin lead alert email
 *  6. Hourly scheduled trigger for 24h before, 1h before, and post-session emails
 *
 * How to deploy: see apps-script/SETUP.md
 */

const MASTER_TAB = 'Master_Log';
const SETTINGS_TAB = 'Settings';
const TIMEZONE = 'Asia/Kolkata';

const MASTER_HEADERS = [
  'Timestamp_IST', 'Offer_Type', 'Batch_Tab_ID', 'Seat_Ref_ID',
  'Name', 'Email', 'WhatsApp', 'Seat_Tier', 'Amount_INR',
  'Payment_Status', 'Email_OptIn', 'WhatsApp_OptIn',
  'Duplicate_Flag', 'Confirm_Email_Status'
];

const WORKSHOP_HEADERS = [
  'Timestamp_IST', 'Seat_Ref_ID', 'Name', 'Email', 'WhatsApp',
  'Seat_Tier', 'Email_OptIn', 'WhatsApp_OptIn', 'Confirm_Email_Status',
  'Rem_24h_Sent', 'Rem_1h_Sent', 'Followup_Sent', 'Attended',
  'Duplicate_Flag', 'Notes'
];

const COHORT_HEADERS = [
  'Timestamp_IST', 'Seat_Ref_ID', 'Name', 'Email', 'WhatsApp',
  'Seat_Tier', 'Amount_INR', 'Payment_Status', 'Razorpay_Payment_ID',
  'Email_OptIn', 'WhatsApp_OptIn', 'Confirm_Email_Status',
  'Rem_24h_Sent', 'Rem_1h_Sent', 'Duplicate_Flag', 'Notes'
];

const COMMUNITY_HEADERS = [
  'Timestamp_IST', 'Seat_Ref_ID', 'Name', 'Email', 'WhatsApp',
  'Seat_Tier', 'Email_OptIn', 'WhatsApp_OptIn', 'Confirm_Email_Status',
  'Duplicate_Flag', 'Notes'
];

/** Health check endpoint (visit the Web App URL in browser to verify) */
function doGet() {
  const quota = safeRemainingQuota();
  updateQuotaCell(quota);
  return jsonOut({
    status: 'ok',
    service: 'CCtrl Leads & Enrollments',
    timezone: TIMEZONE,
    remaining_email_quota: quota
  });
}

/** Main CORS-safe POST handler matching Section 4 of SITE_SPEC.md */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(raw);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settings = loadSettings(ss);
    const now = new Date();
    const ts = Utilities.formatDate(now, TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

    // Normalize incoming fields
    const offerType = String(data.offer_type || 'Workshop').trim();
    const batchTabId = sanitizeTabName(String(data.batch_tab_id || offerType));
    const seatRefId = String(data.seat_ref_id || ('CCTRL-' + Date.now())).trim();
    const name = String(data.name || '').trim();
    const email = String(data.email || '').trim().toLowerCase();
    const whatsapp = String(data.whatsapp || '').trim();
    const seatTier = String(data.seat_tier || 'Free').trim();
    const amountInr = Number(data.amount_inr || 0);
    const paymentStatus = String(data.payment_status || (amountInr > 0 ? 'PENDING' : 'FREE')).trim().toUpperCase();
    const emailOptIn = toBool(data.email_optin);
    const whatsappOptIn = toBool(data.whatsapp_optin);

    if (!name || !email || email.indexOf('@') === -1) {
      return jsonOut({ status: 'error', message: 'Invalid name or email' });
    }

    // Ensure Master_Log and target offer tab exist
    const masterSheet = ensureTab(ss, MASTER_TAB, MASTER_HEADERS);
    const targetHeaders = getHeadersForOffer(offerType);
    const targetSheet = ensureTab(ss, batchTabId, targetHeaders);

    // Dedupe inside target tab by email
    const emailColIdx = getHeaderIndex(targetHeaders, 'Email'); // 1-based
    const isDuplicate = emailExistsInSheet(targetSheet, emailColIdx, email);
    const dupFlag = isDuplicate ? 'YES' : 'NO';

    // Decide confirmation email
    const reserve = Math.max(0, Number(settings.DAILY_EMAIL_RESERVE || 10));
    let confirmStatus = 'SKIPPED_DUPLICATE';

    if (!isDuplicate) {
      if (offerType === 'Cohort' && paymentStatus === 'PENDING') {
        confirmStatus = 'PENDING_PAYMENT';
      } else if (!emailOptIn && amountInr === 0) {
        confirmStatus = 'SKIPPED_NO_OPTIN';
      } else {
        confirmStatus = sendConfirmationEmail(settings, {
          offerType, seatRefId, name, email, seatTier, amountInr
        }, reserve);
      }
    }

    // Append row to target offer tab
    if (offerType === 'Workshop') {
      targetSheet.appendRow([
        ts, seatRefId, name, email, whatsapp,
        seatTier, boolLabel(emailOptIn), boolLabel(whatsappOptIn), confirmStatus,
        '', '', '', '', dupFlag, ''
      ]);
    } else if (offerType === 'Cohort') {
      targetSheet.appendRow([
        ts, seatRefId, name, email, whatsapp,
        seatTier, amountInr, paymentStatus, String(data.razorpay_payment_id || ''),
        boolLabel(emailOptIn), boolLabel(whatsappOptIn), confirmStatus,
        '', '', dupFlag, ''
      ]);
    } else {
      targetSheet.appendRow([
        ts, seatRefId, name, email, whatsapp,
        seatTier, boolLabel(emailOptIn), boolLabel(whatsappOptIn), confirmStatus,
        dupFlag, ''
      ]);
    }

    // Append row to Master_Log
    masterSheet.appendRow([
      ts, offerType, batchTabId, seatRefId,
      name, email, whatsapp, seatTier, amountInr,
      paymentStatus, boolLabel(emailOptIn), boolLabel(whatsappOptIn),
      dupFlag, confirmStatus
    ]);

    // Optional instant admin lead alert email (skips duplicates and protects quota reserve)
    if (!isDuplicate && toBool(settings.SEND_ADMIN_ALERTS) && settings.ADMIN_EMAIL) {
      const remaining = safeRemainingQuota();
      if (remaining > 2) {
        try {
          MailApp.sendEmail({
            to: settings.ADMIN_EMAIL,
            subject: `[CCtrl] New ${offerType} Lead: ${name} (${seatTier})`,
            body: [
              `Offer: ${offerType} (${batchTabId})`,
              `Name: ${name}`,
              `Email: ${email}`,
              `WhatsApp: ${whatsapp}`,
              `Seat Tier: ${seatTier}`,
              `Amount: INR ${amountInr} (${paymentStatus})`,
              `Ref ID: ${seatRefId}`,
              `Email Opt-In: ${boolLabel(emailOptIn)}`,
              `WhatsApp Opt-In: ${boolLabel(whatsappOptIn)}`,
              `Confirm Email: ${confirmStatus}`,
              `Remaining Daily Email Quota: ${remaining - 1}`
            ].join('\n')
          });
        } catch (err) {
          console.error('Admin alert failed:', err);
        }
      }
    }

    updateQuotaCell(safeRemainingQuota());
    return jsonOut({
      status: 'ok',
      seat_ref_id: seatRefId,
      duplicate: isDuplicate,
      confirm_email_status: confirmStatus
    });
  } catch (err) {
    console.error('doPost error:', err);
    return jsonOut({ status: 'error', message: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/** Sends confirmation email with quota guard */
function sendConfirmationEmail(settings, lead, reserve) {
  const remaining = safeRemainingQuota();
  // Always prioritize transactional confirmation down to quota > 1
  if (remaining <= 1) {
    return 'QUOTA_EXHAUSTED_QUEUED';
  }
  if (lead.amountInr === 0 && remaining <= Math.max(2, Math.floor(reserve / 2))) {
    return 'QUOTA_LOW_QUEUED';
  }

  const senderName = settings.SENDER_NAME || 'CCtrl';
  let subject = '';
  let bodyLines = [];

  if (lead.offerType === 'Workshop') {
    const title = settings.WS_TITLE || 'Creative Control Workshop';
    const dateLabel = settings.WS_DATE_LABEL || 'Sun, 10 Jan · 9 AM to 12 noon IST';
    const waUrl = (settings.WHATSAPP_WS_URL || '').trim();
    const liveLink = (settings.WS_LIVE_LINK || '').trim();

    subject = `Seat Confirmed: ${title} (${lead.seatRefId})`;
    bodyLines = [
      `Hi ${lead.name},`,
      ``,
      `Your free seat for the ${title} is confirmed.`,
      ``,
      `Details:`,
      `- Date & Time: ${dateLabel}`,
      `- Reference ID: ${lead.seatRefId}`,
      waUrl ? `- Join the WhatsApp Announcement Group: ${waUrl}` : `- WhatsApp Group link will be shared shortly.`,
      liveLink ? `- Live Room Link: ${liveLink}` : `- The live room link will be emailed before we start.`,
      ``,
      `Show up a few minutes early, ready to lock in for 3 hours.`,
      ``,
      `— Hardik Tippannawar`,
      `CCtrl`
    ];
  } else if (lead.offerType === 'Cohort') {
    const schedule = settings.COHORT_START_LABEL || 'Sun, 31 Jan · Sundays 9 AM to 12 noon IST';
    const waUrl = (settings.WHATSAPP_COHORT_URL || '').trim();

    subject = `Welcome to Creative Control Cohort (${lead.seatRefId})`;
    bodyLines = [
      `Hi ${lead.name},`,
      ``,
      `Your ${lead.seatTier} Seat is confirmed.`,
      ``,
      `- Schedule: ${schedule}`,
      `- Amount: INR ${lead.amountInr}`,
      `- Reference ID: ${lead.seatRefId}`,
      waUrl ? `- Join the Cohort WhatsApp Announcement Group: ${waUrl}` : ``,
      ``,
      `— Hardik Tippannawar`,
      `CCtrl`
    ].filter((l) => l !== '');
  } else {
    const waUrl = (settings.WHATSAPP_COMMUNITY_URL || '').trim();
    subject = `You are on the CCtrl Waitlist (${lead.seatRefId})`;
    bodyLines = [
      `Hi ${lead.name},`,
      ``,
      `You are on the waitlist. We will notify you first when seats open.`,
      ``,
      `- Reference ID: ${lead.seatRefId}`,
      waUrl ? `- Updates on WhatsApp: ${waUrl}` : ``,
      ``,
      `— Hardik Tippannawar`,
      `CCtrl`
    ].filter((l) => l !== '');
  }

  try {
    MailApp.sendEmail({
      to: lead.email,
      name: senderName,
      subject: subject,
      body: bodyLines.join('\n')
    });
    return 'SENT';
  } catch (err) {
    return 'ERROR: ' + String(err).slice(0, 80);
  }
}

/**
 * Hourly Time-Driven Trigger:
 * Checks active WS_BATCH_TAB_ID against Settings!WS_START_ISO and sends:
 *  - 24h reminder (between 20h and 26h before start)
 *  - 1h reminder  (between 0.25h and 2h before start)
 *  - Follow-up    (if Settings!SEND_FOLLOWUP_EMAIL == TRUE)
 */
function sendScheduledReminders() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settings = loadSettings(ss);
    const tabName = sanitizeTabName(settings.WS_BATCH_TAB_ID || 'WS_01_Jan10');
    const sheet = ss.getSheetByName(tabName);
    if (!sheet) return;

    const startIso = String(settings.WS_START_ISO || '').trim();
    const startMs = Date.parse(startIso);
    if (!Number.isFinite(startMs)) return;

    const nowMs = Date.now();
    const hoursUntil = (startMs - nowMs) / (1000 * 60 * 60);
    const sendFollowup = toBool(settings.SEND_FOLLOWUP_EMAIL);

    let mode = '';
    if (hoursUntil > 20 && hoursUntil <= 26) {
      mode = '24H';
    } else if (hoursUntil > 0.25 && hoursUntil <= 2) {
      mode = '1H';
    } else if (sendFollowup && hoursUntil < -2) {
      mode = 'FOLLOWUP';
    } else {
      updateQuotaCell(safeRemainingQuota());
      return;
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    const values = sheet.getRange(2, 1, lastRow - 1, WORKSHOP_HEADERS.length).getValues();
    const reserve = Math.max(0, Number(settings.DAILY_EMAIL_RESERVE || 10));
    const title = settings.WS_TITLE || 'Creative Control Workshop';
    const dateLabel = settings.WS_DATE_LABEL || 'Sun, 10 Jan · 9 AM to 12 noon IST';
    const liveLink = (settings.WS_LIVE_LINK || '').trim();
    const waUrl = (settings.WHATSAPP_WS_URL || '').trim();
    const senderName = settings.SENDER_NAME || 'CCtrl';

    const colSent = mode === '24H' ? 10 : (mode === '1H' ? 11 : 12); // 1-based column (J, K, L)

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const name = String(row[2] || '').trim();
      const email = String(row[3] || '').trim();
      const emailOptIn = String(row[6] || '').toUpperCase() === 'YES';
      const alreadySent = String(row[colSent - 1] || '').trim() !== '';
      const isDup = String(row[13] || '').toUpperCase() === 'YES';

      if (!email || !emailOptIn || alreadySent || isDup) continue;

      const remaining = safeRemainingQuota();
      if (remaining <= reserve) {
        sheet.getRange(i + 2, colSent).setValue('QUOTA_PAUSED');
        break;
      }

      let subject = '';
      let body = '';

      if (mode === '24H') {
        subject = `Tomorrow: ${title} (${dateLabel})`;
        body = [
          `Hi ${name},`,
          ``,
          `Quick reminder — we go live tomorrow: ${dateLabel}.`,
          liveLink ? `Live Room Link: ${liveLink}` : `Live Room Link: check your inbox or the WhatsApp group shortly.`,
          waUrl ? `WhatsApp Group: ${waUrl}` : ``,
          ``,
          `Block the full 3 hours without distractions.`,
          ``,
          `— Hardik Tippannawar`,
          `CCtrl`
        ].filter((l) => l !== '').join('\n');
      } else if (mode === '1H') {
        subject = `Starting soon: ${title}`;
        body = [
          `Hi ${name},`,
          ``,
          `We start in about an hour (${dateLabel}).`,
          liveLink ? `Join here: ${liveLink}` : `Check the WhatsApp group for the live room link.`,
          ``,
          `See you inside.`,
          ``,
          `— Hardik Tippannawar`,
          `CCtrl`
        ].join('\n');
      } else {
        subject = `Thanks for showing up — ${title}`;
        body = [
          `Hi ${name},`,
          ``,
          `Thanks for spending 3 focused hours live on Sunday.`,
          `Reply to this email if you want to share your biggest takeaway from the session.`,
          ``,
          `— Hardik Tippannawar`,
          `CCtrl`
        ].join('\n');
      }

      try {
        MailApp.sendEmail({ to: email, name: senderName, subject: subject, body: body });
        sheet.getRange(i + 2, colSent).setValue('YES');
      } catch (err) {
        sheet.getRange(i + 2, colSent).setValue('ERR');
      }
    }

    updateQuotaCell(safeRemainingQuota());
  } finally {
    lock.releaseLock();
  }
}

/**
 * Run ONCE manually inside the Apps Script editor to install the hourly reminder timer.
 * Safe to re-run (clears old duplicates first).
 */
function setupTriggers() {
  ScriptApp.getProjectTriggers().forEach((t) => {
    if (t.getHandlerFunction() === 'sendScheduledReminders') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('sendScheduledReminders')
    .timeBased()
    .everyHours(1)
    .create();
  updateQuotaCell(safeRemainingQuota());
}

/** --- Helpers --- */

function loadSettings(ss) {
  const sheet = ss.getSheetByName(SETTINGS_TAB);
  const out = {};
  if (!sheet || sheet.getLastRow() < 2) return out;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  rows.forEach(([k, v]) => {
    const key = String(k || '').trim();
    if (key) out[key] = String(v || '').trim();
  });
  return out;
}

function updateQuotaCell(quota) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SETTINGS_TAB);
    if (!sheet || sheet.getLastRow() < 2) return;
    const keys = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0]).trim() === 'REMAINING_EMAIL_QUOTA') {
        sheet.getRange(i + 2, 2).setValue(quota);
        break;
      }
    }
  } catch (err) {
    console.error('updateQuotaCell failed:', err);
  }
}

function ensureTab(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold')
      .setBackground('#0F171A')
      .setFontColor('#A3E635');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getHeadersForOffer(offerType) {
  if (offerType === 'Workshop') return WORKSHOP_HEADERS;
  if (offerType === 'Cohort') return COHORT_HEADERS;
  return COMMUNITY_HEADERS;
}

function getHeaderIndex(headers, colName) {
  return headers.indexOf(colName) + 1;
}

function emailExistsInSheet(sheet, emailCol1Based, email) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2 || emailCol1Based < 1) return false;
  const col = sheet.getRange(2, emailCol1Based, lastRow - 1, 1).getValues();
  for (let i = 0; i < col.length; i++) {
    if (String(col[i][0] || '').trim().toLowerCase() === email) return true;
  }
  return false;
}

function sanitizeTabName(name) {
  return name.replace(/[\\/?*[\]:]/g, '_').slice(0, 99) || 'Leads';
}

function safeRemainingQuota() {
  try {
    return MailApp.getRemainingDailyQuota();
  } catch (err) {
    return -1;
  }
}

function toBool(v) {
  if (v === true) return true;
  const s = String(v || '').trim().toLowerCase();
  return s === 'true' || s === 'yes' || s === '1';
}

function boolLabel(v) {
  return v ? 'YES' : 'NO';
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
