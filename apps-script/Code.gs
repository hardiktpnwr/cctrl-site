/**
 * CCtrl — Leads & Enrollments Backend (Google Apps Script)
 * --------------------------------------------------------
 * Bound to Spreadsheet: "CCtrl — Leads & Enrollments"
 *
 * Includes:
 *  1. CORS-safe POST requests (Content-Type: text/plain;charset=utf-8 JSON)
 *  2. Auto-routing into Master_Log + offer tab (auto-creates tabs for new batches)
 *  3. Deduplication (prevents duplicate confirmation/reminder emails)
 *  4. Daily email quota guard (logged to Settings!REMAINING_EMAIL_QUOTA)
 *  5. Branded CCtrl HTML + plain-text confirmation emails + .ics attachment
 *  6. Preserves leading '+' on WhatsApp numbers in Google Sheets
 *  7. Instant admin lead alert + hourly 24h / 1h / follow-up reminder triggers
 *
 * NOTE: After editing Code.gs, use Deploy -> Manage deployments -> Edit ->
 *       Version: "New version" -> Deploy so your existing /exec URL stays the same!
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

/** Health check endpoint */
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

    const offerType = String(data.offer_type || 'Workshop').trim();
    const batchTabId = sanitizeTabName(String(data.batch_tab_id || offerType));
    const seatRefId = String(data.seat_ref_id || ('CCTRL-' + Date.now())).trim();
    const name = String(data.name || '').trim();
    const email = String(data.email || '').trim().toLowerCase();
    const whatsapp = String(data.whatsapp || '').trim();
    const whatsappCell = whatsapp ? ("'" + whatsapp.replace(/^'+/, '')) : '';
    const seatTier = String(data.seat_tier || 'Free').trim();
    const amountInr = Number(data.amount_inr || 0);
    const paymentStatus = String(data.payment_status || (amountInr > 0 ? 'PENDING' : 'FREE')).trim().toUpperCase();
    const emailOptIn = toBool(data.email_optin);
    const whatsappOptIn = toBool(data.whatsapp_optin);

    if (!name || !email || email.indexOf('@') === -1) {
      return jsonOut({ status: 'error', message: 'Invalid name or email' });
    }

    const masterSheet = ensureTab(ss, MASTER_TAB, MASTER_HEADERS);
    const targetHeaders = getHeadersForOffer(offerType);
    const targetSheet = ensureTab(ss, batchTabId, targetHeaders);

    const emailColIdx = getHeaderIndex(targetHeaders, 'Email');
    const isDuplicate = emailExistsInSheet(targetSheet, emailColIdx, email);
    const dupFlag = isDuplicate ? 'YES' : 'NO';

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

    if (offerType === 'Workshop') {
      targetSheet.appendRow([
        ts, seatRefId, name, email, whatsappCell,
        seatTier, boolLabel(emailOptIn), boolLabel(whatsappOptIn), confirmStatus,
        '', '', '', '', dupFlag, ''
      ]);
    } else if (offerType === 'Cohort') {
      targetSheet.appendRow([
        ts, seatRefId, name, email, whatsappCell,
        seatTier, amountInr, paymentStatus, String(data.razorpay_payment_id || ''),
        boolLabel(emailOptIn), boolLabel(whatsappOptIn), confirmStatus,
        '', '', dupFlag, ''
      ]);
    } else {
      targetSheet.appendRow([
        ts, seatRefId, name, email, whatsappCell,
        seatTier, boolLabel(emailOptIn), boolLabel(whatsappOptIn), confirmStatus,
        dupFlag, ''
      ]);
    }

    masterSheet.appendRow([
      ts, offerType, batchTabId, seatRefId,
      name, email, whatsappCell, seatTier, amountInr,
      paymentStatus, boolLabel(emailOptIn), boolLabel(whatsappOptIn),
      dupFlag, confirmStatus
    ]);

    if (!isDuplicate && toBool(settings.SEND_ADMIN_ALERTS) && settings.ADMIN_EMAIL) {
      const remaining = safeRemainingQuota();
      if (remaining > 2) {
        try {
          dispatchEmail({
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
          }, settings);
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

/** Sends branded CCtrl HTML + plain-text confirmation email (with .ics for Workshop) */
function sendConfirmationEmail(settings, lead, reserve) {
  const remaining = safeRemainingQuota();
  if (remaining <= 1) return 'QUOTA_EXHAUSTED_QUEUED';
  if (lead.amountInr === 0 && remaining <= Math.max(2, Math.floor(reserve / 2))) {
    return 'QUOTA_LOW_QUEUED';
  }

  const senderName = settings.SENDER_NAME || 'CCtrl';
  const firstName = getFirstName(lead.name);
  let subject = '';
  let plainBody = '';
  let htmlBody = '';
  const attachments = [];

  if (lead.offerType === 'Workshop') {
    const title = settings.WS_TITLE || 'Creative Control Workshop';
    const dateLabel = settings.WS_DATE_LABEL || 'Sun, 10 Jan · 9 AM to 12 noon IST';
    const { dateOnly, timeOnly } = parseDateLabel(dateLabel);
    const waUrl = (settings.WHATSAPP_WS_URL || '').trim();
    const liveLink = (settings.WS_LIVE_LINK || '').trim();

    subject = `You're in: ${title} — ${dateOnly}`;
    plainBody = [
      `Hi ${firstName},`,
      ``,
      `Your free seat for the ${title} is locked in.`,
      ``,
      `Date & Time: ${dateLabel}`,
      `Format: Interactive live session (includes QnA)`,
      `Ticket: ₹299 Free`,
      `Reference ID: ${lead.seatRefId}`,
      liveLink ? `Live Link: ${liveLink}` : `Live Link: Sent before Sunday 9 AM`,
      waUrl ? `Join WhatsApp Announcement Group: ${waUrl}` : null,
      ``,
      `A calendar invite (.ics) is attached to lock Sunday morning in your calendar.`,
      ``,
      `Before Sunday morning:`,
      `1. Block 9 AM to 12 noon with zero multitasking.`,
      `2. Join 5 minutes early so you don't miss the opening.`,
      `3. Keep a notepad close — come ready to think, not just watch.`,
      ``,
      `See you Sunday,`,
      `Hardik Tippannawar`,
      `Host, CCtrl`
    ].filter((l) => l !== null).join('\n');

    htmlBody = buildConfirmationHtml({
      preheader: `Your free seat is confirmed (${dateLabel}). Join the WhatsApp group for live updates.`,
      topLabel: 'Seat Confirmed',
      pill: `Confirmed · ${dateOnly}`,
      headline: `You're in, ${firstName}.`,
      introHtml: `Your free seat for the <strong style="color:#0F171A;">${escHtml(title)}</strong> is locked in. Three focused hours on Sunday to change how you think, decide, and handle your work.`,
      rows: [
        { label: 'Date', value: dateOnly },
        { label: 'Time', value: timeOnly },
        { label: 'Format', value: 'Interactive live session' },
        { label: 'Ticket', valueHtml: '<span style="text-decoration:line-through;color:#64748B;font-weight:600;margin-right:6px;">&#8377;299</span>Free' },
        { label: 'Reference ID', value: lead.seatRefId },
        { label: 'Live Link', valueHtml: liveLink ? `<a href="${escHtml(liveLink)}" style="color:#0F171A;font-weight:700;text-decoration:underline;">Open Live Room</a>` : '<span style="color:#475569;font-weight:600;">Sent before Sunday 9 AM</span>' }
      ],
      ctaText: waUrl ? 'Join WhatsApp Announcement Group →' : '',
      ctaUrl: waUrl,
      ctaSubHtml: 'A calendar invite (<strong style="color:#0F171A;">.ics</strong>) is attached &mdash; open it to lock Sunday morning in your calendar.',
      stepsHeading: 'Before Sunday Morning',
      steps: [
        'Block 9 AM to 12 noon with zero multitasking.',
        "Join 5 minutes early so you don't miss the opening.",
        'Keep a notepad close — come ready to think, not just watch.'
      ],
      signoffLead: 'See you Sunday,',
      footerNote: 'You received this because you booked a seat for the Creative Control Workshop. Reply directly to this email if you have any question.'
    });

    const icsBlob = buildWorkshopIcs(settings, lead.seatRefId, title);
    if (icsBlob) attachments.push(icsBlob);

  } else if (lead.offerType === 'Cohort') {
    const schedule = settings.COHORT_START_LABEL || 'Sun, 31 Jan · Sundays 9 AM to 12 noon IST';
    const waUrl = (settings.WHATSAPP_COHORT_URL || '').trim();

    subject = `Welcome to Creative Control Cohort (${lead.seatRefId})`;
    plainBody = [
      `Hi ${firstName},`,
      ``,
      `Your ${lead.seatTier} Seat is confirmed.`,
      `Schedule: ${schedule}`,
      `Amount: INR ${lead.amountInr}`,
      `Reference ID: ${lead.seatRefId}`,
      waUrl ? `Join Cohort WhatsApp Announcement Group: ${waUrl}` : null,
      ``,
      `See you inside,`,
      `Hardik Tippannawar`,
      `Host, CCtrl`
    ].filter((l) => l !== null).join('\n');

    htmlBody = buildConfirmationHtml({
      preheader: `Welcome to the Creative Control Cohort (${lead.seatRefId}).`,
      topLabel: 'Enrollment Confirmed',
      pill: 'Confirmed · 6 Weeks Live',
      headline: `Welcome in, ${firstName}.`,
      introHtml: `Your <strong style="color:#0F171A;">${escHtml(lead.seatTier)} Seat</strong> for the Creative Control Cohort is confirmed.`,
      rows: [
        { label: 'Schedule', value: schedule },
        { label: 'Seat', value: `${lead.seatTier} Seat` },
        { label: 'Amount', value: `₹${Number(lead.amountInr).toLocaleString('en-IN')}` },
        { label: 'Reference ID', value: lead.seatRefId }
      ],
      ctaText: waUrl ? 'Join Cohort WhatsApp Group →' : '',
      ctaUrl: waUrl,
      ctaSubHtml: '',
      stepsHeading: '',
      steps: [],
      signoffLead: 'See you inside,',
      footerNote: 'You received this because you enrolled in the Creative Control Cohort. Reply directly to this email if you need anything.'
    });

  } else {
    const waUrl = (settings.WHATSAPP_COMMUNITY_URL || '').trim();
    subject = `You're on the waitlist — CCtrl (${lead.seatRefId})`;
    plainBody = [
      `Hi ${firstName},`,
      ``,
      `You are on the waitlist. We will notify you first when seats open.`,
      `Reference ID: ${lead.seatRefId}`,
      waUrl ? `Updates on WhatsApp: ${waUrl}` : null,
      ``,
      `— Hardik Tippannawar`,
      `CCtrl`
    ].filter((l) => l !== null).join('\n');

    htmlBody = buildConfirmationHtml({
      preheader: `You are on the CCtrl waitlist (${lead.seatRefId}).`,
      topLabel: 'Waitlist Confirmed',
      pill: 'On the List',
      headline: `You're on the list, ${firstName}.`,
      introHtml: 'You will hear directly from us as soon as seats open.',
      rows: [
        { label: 'Status', value: 'Waitlist' },
        { label: 'Reference ID', value: lead.seatRefId }
      ],
      ctaText: waUrl ? 'Get Updates on WhatsApp →' : '',
      ctaUrl: waUrl,
      ctaSubHtml: '',
      stepsHeading: '',
      steps: [],
      signoffLead: 'Talk soon,',
      footerNote: 'You received this because you joined the CCtrl waitlist. Reply directly to opt out anytime.'
    });
  }

  try {
    const via = dispatchEmail({
      to: lead.email,
      name: senderName,
      subject: subject,
      body: plainBody,
      htmlBody: htmlBody,
      attachments: attachments
    }, settings);
    return via === 'ALIAS' ? 'SENT' : 'SENT_NO_ALIAS';
  } catch (err) {
    return 'ERROR: ' + String(err).slice(0, 80);
  }
}

/** Branded, email-client-safe inline HTML layout matching CCtrl's live palette */
function buildConfirmationHtml(cfg) {
  const rowsTableHtml = (cfg.rows && cfg.rows.length > 0) ? `
              <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:22px;background-color:#F8FAFC;border:1px solid #E2E8F0;border-radius:12px;">
                ${cfg.rows.map((r, idx) => {
                  const border = idx < cfg.rows.length - 1 ? 'border-bottom:1px solid #E2E8F0;' : '';
                  const valHtml = r.valueHtml ? r.valueHtml : escHtml(r.value || '');
                  return `
      <tr>
        <td style="padding:14px 18px;${border}">
          <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
            <tr>
              <td style="font-size:12.5px;font-weight:600;color:#64748B;">${escHtml(r.label)}</td>
              <td align="right" style="font-size:13.5px;font-weight:700;color:#0F171A;">${valHtml}</td>
            </tr>
          </table>
        </td>
      </tr>`;
                }).join('')}
              </table>` : '';

  const ctaHtml = (cfg.ctaText && cfg.ctaUrl) ? `
    <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:24px;">
      <tr>
        <td align="center" bgcolor="#A3E635" style="border-radius:10px;">
          <a href="${escHtml(cfg.ctaUrl)}" target="_blank" style="display:block;padding:15px 24px;font-size:15px;font-weight:800;color:#0F171A;text-decoration:none;border-radius:10px;line-height:1.2;">
            ${escHtml(cfg.ctaText).replace(/ →$/, '&nbsp;&rarr;')}
          </a>
        </td>
      </tr>
    </table>` : '';

  const ctaSub = cfg.ctaSubHtml ? `
    <p style="margin:12px 0 0;font-size:12.5px;line-height:1.5;color:#64748B;text-align:center;">
      ${cfg.ctaSubHtml}
    </p>` : '';

  const stepsHtml = (cfg.steps && cfg.steps.length > 0) ? `
    <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin:26px 0 22px;">
      <tr><td style="border-top:1px solid #E2E8F0;font-size:1px;line-height:1px;">&nbsp;</td></tr>
    </table>
    <div style="font-size:11px;font-weight:800;letter-spacing:0.14em;text-transform:uppercase;color:#64748B;margin-bottom:12px;">
      ${escHtml(cfg.stepsHeading)}
    </div>
    <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
      ${cfg.steps.map((s, i) => `
        <tr>
          <td width="24" valign="top" style="padding:0 0 ${i < cfg.steps.length - 1 ? 10 : 0}px;">
            <span style="display:inline-block;width:18px;height:18px;border-radius:999px;background-color:#ECFCCB;color:#0F171A;font-size:11px;font-weight:800;text-align:center;line-height:18px;">${i + 1}</span>
          </td>
          <td valign="top" style="padding:0 0 ${i < cfg.steps.length - 1 ? 10 : 0}px 4px;font-size:14px;line-height:1.45;color:#0F171A;font-weight:600;">
            ${escHtml(s)}
          </td>
        </tr>`).join('')}
    </table>` : '';

  return `<!DOCTYPE html>
<html lang="en">
<head><meta charset="UTF-8" /><meta name="viewport" content="width=device-width,initial-scale=1.0" /></head>
<body style="margin:0;padding:0;background-color:#F1F5F9;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;-webkit-font-smoothing:antialiased;">
  <div style="display:none;max-height:0;overflow:hidden;opacity:0;color:transparent;font-size:1px;line-height:1px;">${escHtml(cfg.preheader)}</div>
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background-color:#F1F5F9;padding:32px 14px;">
    <tr>
      <td align="center">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="max-width:560px;background-color:#FFFFFF;border:1px solid #E2E8F0;border-radius:16px;overflow:hidden;">
          <tr>
            <td style="padding:24px 28px 20px;border-bottom:1px solid #E2E8F0;">
              <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
                <tr>
                  <td align="left" valign="middle">
                    <span style="display:inline-block;background-color:#0F171A;color:#FFFFFF;font-size:15px;font-weight:800;letter-spacing:-0.02em;padding:6px 13px;border-radius:7px;line-height:1;">
                      <span style="color:#A3E635;">&#9679;</span>&nbsp;CCtrl
                    </span>
                  </td>
                  <td align="right" valign="middle" style="font-size:11px;font-weight:700;letter-spacing:0.12em;text-transform:uppercase;color:#64748B;">
                    ${escHtml(cfg.topLabel)}
                  </td>
                </tr>
              </table>
            </td>
          </tr>
          <tr>
            <td style="padding:30px 28px 28px;">
              <span style="display:inline-block;background-color:#ECFCCB;color:#0F171A;font-size:12px;font-weight:700;padding:5px 12px;border-radius:999px;line-height:1.2;">
                ${escHtml(cfg.pill)}
              </span>
              <h1 style="margin:16px 0 0;font-size:28px;font-weight:800;line-height:1.15;letter-spacing:-0.025em;color:#0F171A;">
                ${escHtml(cfg.headline)}
              </h1>
              <p style="margin:12px 0 0;font-size:15px;line-height:1.6;color:#475569;">
                ${cfg.introHtml}
              </p>
              ${rowsTableHtml}
              ${ctaHtml}
              ${ctaSub}
              ${stepsHtml}
              <p style="margin:26px 0 0;font-size:14.5px;line-height:1.6;color:#475569;">
                ${escHtml(cfg.signoffLead)}<br />
                <strong style="color:#0F171A;">Hardik Tippannawar</strong><br />
                <span style="font-size:12.5px;color:#64748B;">Host, CCtrl</span>
              </p>
            </td>
          </tr>
          <tr>
            <td style="background-color:#F8FAFC;border-top:1px solid #E2E8F0;padding:18px 28px;font-size:12px;line-height:1.55;color:#64748B;">
              ${escHtml(cfg.footerNote)}<br />
              <span style="color:#0F171A;font-weight:700;">&copy; ${new Date().getFullYear()} CCtrl</span> &nbsp;&middot;&nbsp; cctrl.in
            </td>
          </tr>
        </table>
      </td>
    </tr>
  </table>
</body>
</html>`;
}

/** Builds a 3-hour .ics attachment directly from Settings!WS_START_ISO */
function buildWorkshopIcs(settings, seatRefId, title) {
  try {
    const startIso = String(settings.WS_START_ISO || '2027-01-10T09:00:00+05:30').trim();
    const startMs = Date.parse(startIso);
    if (!Number.isFinite(startMs)) return null;
    const endMs = startMs + (3 * 60 * 60 * 1000);
    const fmt = (ms) => Utilities.formatDate(new Date(ms), 'UTC', "yyyyMMdd'T'HHmmss'Z'");
    const waUrl = (settings.WHATSAPP_WS_URL || '').trim();
    const liveLink = (settings.WS_LIVE_LINK || '').trim();

    const lines = [
      'BEGIN:VCALENDAR',
      'VERSION:2.0',
      'PRODID:-//CCtrl//Creative Control Workshop//EN',
      'CALSCALE:GREGORIAN',
      'METHOD:PUBLISH',
      'BEGIN:VEVENT',
      `UID:${seatRefId}@cctrl.in`,
      `DTSTAMP:${fmt(Date.now())}`,
      `DTSTART:${fmt(startMs)}`,
      `DTEND:${fmt(endMs)}`,
      `SUMMARY:${title} (CCtrl)`,
      `DESCRIPTION:3-hour live Sunday workshop (9 AM to 12 noon IST). Reference: ${seatRefId}.${waUrl ? ' WhatsApp Group: ' + waUrl : ''}`,
      `LOCATION:${liveLink || 'Live Room (link sent before Sunday 9 AM IST)'}`,
      'END:VEVENT',
      'END:VCALENDAR'
    ];
    return Utilities.newBlob(lines.join('\r\n'), 'text/calendar', 'creative-control-workshop.ics');
  } catch (err) {
    console.error('buildWorkshopIcs failed:', err);
    return null;
  }
}

/** Shared builder for the 24h reminder, 1h reminder, and follow-up emails */
function buildWorkshopReminderEmail(mode, settings, firstName) {
  const title = settings.WS_TITLE || 'Creative Control Workshop';
  const dateLabel = settings.WS_DATE_LABEL || 'Sun, 10 Jan · 9 AM to 12 noon IST';
  const { dateOnly, timeOnly } = parseDateLabel(dateLabel);
  const liveLink = (settings.WS_LIVE_LINK || '').trim();
  const waUrl = (settings.WHATSAPP_WS_URL || '').trim();
  const replyEmail = (settings.SENDER_EMAIL || settings.ADMIN_EMAIL || 'hello@cctrl.in').trim();

  if (mode === '24H') {
    const ctaText = liveLink ? 'Join Live Room Tomorrow →' : (waUrl ? 'Open WhatsApp Announcement Group →' : '');
    const ctaUrl = liveLink || waUrl;
    const ctaSubHtml = liveLink
      ? (waUrl ? `Also in the <a href="${escHtml(waUrl)}" style="color:#0F171A;font-weight:700;text-decoration:underline;">WhatsApp Announcement Group</a> for live updates.` : '')
      : 'The live room link will be shared here and by email before we go live.';

    return {
      subject: `Tomorrow: ${title} — ${dateOnly}`,
      body: [
        `Hi ${firstName},`,
        ``,
        `Quick reminder — your seat for the ${title} is set for tomorrow (${dateLabel}).`,
        liveLink ? `Live Room Link: ${liveLink}` : `Live Room Link: check your inbox or the WhatsApp Announcement Group shortly.`,
        waUrl ? `WhatsApp Announcement Group: ${waUrl}` : null,
        ``,
        `Tonight's quick prep:`,
        `1. Clear 9 AM to 12 noon tomorrow — mute notifications.`,
        `2. Keep a notepad and pen ready before we start.`,
        `3. Log in 5 minutes early so you catch the opening.`,
        ``,
        `See you tomorrow morning,`,
        `Hardik Tippannawar`,
        `Host, CCtrl`
      ].filter((l) => l !== null).join('\n'),
      htmlBody: buildConfirmationHtml({
        preheader: `We go live tomorrow (${dateLabel}). Block the morning and keep a notepad ready.`,
        topLabel: '24-Hour Reminder',
        pill: `Tomorrow · ${dateOnly}`,
        headline: `Tomorrow morning, ${firstName}.`,
        introHtml: `Quick reminder that your seat for the <strong style="color:#0F171A;">${escHtml(title)}</strong> is set for tomorrow. Clear the morning so you can stay locked in for the full three hours.`,
        rows: [
          { label: 'Date', value: dateOnly },
          { label: 'Time', value: timeOnly },
          { label: 'Format', value: 'Interactive live session' },
          { label: 'Live Link', valueHtml: liveLink ? `<a href="${escHtml(liveLink)}" style="color:#0F171A;font-weight:700;text-decoration:underline;">Open Live Room</a>` : '<span style="color:#475569;font-weight:600;">Shared before Sunday 9 AM</span>' }
        ],
        ctaText: ctaText,
        ctaUrl: ctaUrl,
        ctaSubHtml: ctaSubHtml,
        stepsHeading: "Tonight's Quick Prep",
        steps: [
          'Clear 9 AM to 12 noon tomorrow — mute notifications.',
          'Keep a notepad and pen ready before we start.',
          'Log in 5 minutes early so you catch the opening.'
        ],
        signoffLead: 'See you tomorrow morning,',
        footerNote: 'You received this reminder because you booked a seat for the Creative Control Workshop. Reply directly to this email if you have any question.'
      })
    };
  }

  if (mode === '1H') {
    const ctaText = liveLink ? 'Enter Live Room →' : (waUrl ? 'Open WhatsApp Group →' : '');
    const ctaUrl = liveLink || waUrl;
    const ctaSubHtml = liveLink
      ? (waUrl ? `Need help? Check the <a href="${escHtml(waUrl)}" style="color:#0F171A;font-weight:700;text-decoration:underline;">WhatsApp Announcement Group</a>.` : 'Open this link 5 minutes early so you are set.')
      : 'The live room link is posted in the WhatsApp Announcement Group.';

    return {
      subject: `Starting in 1 hour: ${title}`,
      body: [
        `Hi ${firstName},`,
        ``,
        `We go live in about an hour (${dateLabel}).`,
        liveLink ? `Join here: ${liveLink}` : `Check the WhatsApp Announcement Group for the live room link.`,
        waUrl && liveLink ? `WhatsApp Group: ${waUrl}` : null,
        ``,
        `Grab your coffee and a notepad. See you inside.`,
        ``,
        `Hardik Tippannawar`,
        `Host, CCtrl`
      ].filter((l) => l !== null).join('\n'),
      htmlBody: buildConfirmationHtml({
        preheader: `Starting in about an hour (${dateLabel}). Grab your notepad and join early.`,
        topLabel: 'Starting Soon',
        pill: 'Live in ~1 Hour',
        headline: `We start soon, ${firstName}.`,
        introHtml: `Grab your coffee and a notepad. Doors open shortly for the <strong style="color:#0F171A;">${escHtml(title)}</strong> &mdash; three sharp hours starting on the dot.`,
        rows: [
          { label: 'Date', value: dateOnly },
          { label: 'Time', value: timeOnly },
          { label: 'Access', valueHtml: liveLink ? `<a href="${escHtml(liveLink)}" style="color:#0F171A;font-weight:700;text-decoration:underline;">Open Live Room</a>` : '<span style="color:#475569;font-weight:600;">In WhatsApp group</span>' }
        ],
        ctaText: ctaText,
        ctaUrl: ctaUrl,
        ctaSubHtml: ctaSubHtml,
        stepsHeading: '',
        steps: [],
        signoffLead: 'See you inside,',
        footerNote: 'You received this reminder because you booked a seat for the Creative Control Workshop. Reply directly to this email if you have any trouble joining.'
      })
    };
  }

  return {
    subject: `Thanks for showing up — ${title}`,
    body: [
      `Hi ${firstName},`,
      ``,
      `Thank you for giving three uninterrupted hours to the ${title}. Most people never pause long enough to examine how they actually work — you did.`,
      ``,
      `Do this while it's fresh:`,
      `1. Write down the one shift from today that hit you hardest.`,
      `2. Pick one habit from your workday you are retiring this week.`,
      `3. Hit reply and send me both — I read every single reply.`,
      ``,
      `Until next time,`,
      `Hardik Tippannawar`,
      `Host, CCtrl`
    ].join('\n'),
    htmlBody: buildConfirmationHtml({
      preheader: `Three uninterrupted hours — here is how to make today stick.`,
      topLabel: 'Post-Session Note',
      pill: 'Session Complete',
      headline: `Good work today, ${firstName}.`,
      introHtml: `Thank you for giving three uninterrupted hours to the <strong style="color:#0F171A;">${escHtml(title)}</strong>. Most people never pause long enough to examine how they actually work &mdash; you did.`,
      rows: [],
      ctaText: 'Reply With Your Takeaway →',
      ctaUrl: `mailto:${replyEmail}?subject=${encodeURIComponent('My Workshop Takeaway')}`,
      ctaSubHtml: 'Or simply hit reply to this email &mdash; I read every response personally.',
      stepsHeading: "Do This While It's Fresh",
      steps: [
        'Write down the one shift from today that hit you hardest.',
        'Pick one habit from your workday you are retiring this week.',
        'Send me both — putting it in writing makes it stick.'
      ],
      signoffLead: 'Until next time,',
      footerNote: 'You received this because you registered for the Creative Control Workshop. Reply directly to this email anytime.'
    })
  };
}

/**
 * Hourly Time-Driven Trigger:
 * Checks active WS_BATCH_TAB_ID against Settings!WS_START_ISO and sends 24h / 1h / follow-up emails.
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

    const startMs = Date.parse(String(settings.WS_START_ISO || '').trim());
    if (!Number.isFinite(startMs)) return;

    const hoursUntil = (startMs - Date.now()) / (1000 * 60 * 60);
    const sendFollowup = toBool(settings.SEND_FOLLOWUP_EMAIL);

    let mode = '';
    if (hoursUntil > 20 && hoursUntil <= 26) mode = '24H';
    else if (hoursUntil > 0.25 && hoursUntil <= 2) mode = '1H';
    else if (sendFollowup && hoursUntil < -2) mode = 'FOLLOWUP';
    else {
      updateQuotaCell(safeRemainingQuota());
      return;
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    const values = sheet.getRange(2, 1, lastRow - 1, WORKSHOP_HEADERS.length).getValues();
    const reserve = Math.max(0, Number(settings.DAILY_EMAIL_RESERVE || 10));
    const senderName = settings.SENDER_NAME || 'CCtrl';
    const colSent = mode === '24H' ? 10 : (mode === '1H' ? 11 : 12);

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const name = String(row[2] || '').trim();
      const firstName = getFirstName(name);
      const email = String(row[3] || '').trim();
      const emailOptIn = String(row[6] || '').toUpperCase() === 'YES';
      const alreadySent = String(row[colSent - 1] || '').trim() !== '';
      const isDup = String(row[13] || '').toUpperCase() === 'YES';

      if (!email || !emailOptIn || alreadySent || isDup) continue;

      if (safeRemainingQuota() <= reserve) {
        sheet.getRange(i + 2, colSent).setValue('QUOTA_PAUSED');
        break;
      }

      const msg = buildWorkshopReminderEmail(mode, settings, firstName);

      try {
        dispatchEmail({
          to: email,
          name: senderName,
          subject: msg.subject,
          body: msg.body,
          htmlBody: msg.htmlBody
        }, settings);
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

/** Optional quick preview test: sends the 24h, 1h, and follow-up HTML emails to ADMIN_EMAIL */
function sendTestRemindersToAdmin() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = loadSettings(ss);
  const to = settings.ADMIN_EMAIL || 'hardiktippannawar@gmail.com';
  const senderName = settings.SENDER_NAME || 'CCtrl';
  ['24H', '1H', 'FOLLOWUP'].forEach((mode) => {
    const msg = buildWorkshopReminderEmail(mode, settings, 'Hardik');
    dispatchEmail({
      to: to,
      name: senderName,
      subject: `[TEST ${mode}] ${msg.subject}`,
      body: msg.body,
      htmlBody: msg.htmlBody
    }, settings);
  });
  updateQuotaCell(safeRemainingQuota());
  Logger.log('Sent 24H, 1H, and FOLLOWUP test emails to ' + to);
}

/** Run after linking hello@cctrl.in in Gmail -> Send mail as to authorize & test sending */
function verifySenderAlias() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = loadSettings(ss);
  const senderEmail = String(settings.SENDER_EMAIL || '').trim().toLowerCase();
  const to = settings.ADMIN_EMAIL || 'hardiktippannawar@gmail.com';
  const aliases = GmailApp.getAliases().map((a) => String(a).trim().toLowerCase());
  Logger.log('Configured SENDER_EMAIL: ' + senderEmail);
  Logger.log('Verified Gmail aliases: ' + JSON.stringify(aliases));
  if (!senderEmail || aliases.indexOf(senderEmail) === -1) {
    Logger.log('NOT READY: Add ' + senderEmail + ' in Gmail Settings -> Accounts and import -> Send mail as (smtp.spacemail.com, port 465, SSL).');
    return;
  }
  const via = dispatchEmail({
    to: to,
    name: settings.SENDER_NAME || 'CCtrl',
    subject: 'CCtrl sender test — ' + senderEmail,
    body: 'If this email arrived FROM ' + senderEmail + ' with no gmail.com shown, your custom sender is live.',
    htmlBody: buildConfirmationHtml({
      preheader: 'Sender alias verification passed.',
      topLabel: 'Sender Verified',
      pill: senderEmail,
      headline: 'Custom sender is live.',
      introHtml: 'This test email was sent directly from <strong style="color:#0F171A;">' + escHtml(senderEmail) + '</strong> through Spacemail SMTP. Confirmations, reminders, and follow-ups will now go out from this address.',
      rows: [],
      ctaText: '',
      ctaUrl: '',
      ctaSubHtml: '',
      stepsHeading: '',
      steps: [],
      signoffLead: 'All set,',
      footerNote: 'Internal sender check for CCtrl.'
    })
  }, settings);
  Logger.log('Test send mode: ' + via);
}

/**
 * Sends via GmailApp using Settings!SENDER_EMAIL (e.g. hello@cctrl.in) once added as a
 * verified "Send mail as" SMTP alias in Gmail. Falls back to MailApp (with replyTo set)
 * if the alias is not linked yet, returning 'MAILAPP_FALLBACK' so the Sheet flags it.
 */
function dispatchEmail(opts, settings) {
  const senderEmail = String((settings && settings.SENDER_EMAIL) || '').trim().toLowerCase();
  const senderName = opts.name || (settings && settings.SENDER_NAME) || 'CCtrl';
  if (senderEmail) {
    try {
      const aliases = GmailApp.getAliases().map((a) => String(a).trim().toLowerCase());
      if (aliases.indexOf(senderEmail) !== -1) {
        const gOpts = {
          from: senderEmail,
          replyTo: senderEmail,
          name: senderName
        };
        if (opts.htmlBody) gOpts.htmlBody = opts.htmlBody;
        if (opts.attachments && opts.attachments.length > 0) gOpts.attachments = opts.attachments;
        GmailApp.sendEmail(opts.to, opts.subject, opts.body || '', gOpts);
        return 'ALIAS';
      }
      console.warn('SENDER_EMAIL alias not verified in Gmail yet: ' + senderEmail + ' (available: ' + aliases.join(', ') + ')');
    } catch (err) {
      console.error('GmailApp alias send failed:', err);
    }
  }
  const mOpts = {
    to: opts.to,
    name: senderName,
    subject: opts.subject,
    body: opts.body || ''
  };
  if (senderEmail) mOpts.replyTo = senderEmail;
  if (opts.htmlBody) mOpts.htmlBody = opts.htmlBody;
  if (opts.attachments && opts.attachments.length > 0) mOpts.attachments = opts.attachments;
  MailApp.sendEmail(mOpts);
  return 'MAILAPP_FALLBACK';
}

/** Run ONCE manually inside Apps Script to install the hourly reminder timer */
function setupTriggers() {
  ScriptApp.getProjectTriggers().forEach((t) => {
    if (t.getHandlerFunction() === 'sendScheduledReminders') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendScheduledReminders').timeBased().everyHours(1).create();
  updateQuotaCell(safeRemainingQuota());
}

/** Optional quick preview test: run inside Apps Script to email yourself the new HTML design */
function sendTestConfirmationToAdmin() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = loadSettings(ss);
  const status = sendConfirmationEmail(settings, {
    offerType: 'Workshop',
    seatRefId: 'CCTRL-WS-TEST',
    name: 'Hardik Tippannawar',
    email: settings.ADMIN_EMAIL || 'hardiktippannawar@gmail.com',
    seatTier: 'Free',
    amountInr: 0
  }, 0);
  Logger.log('Test email status: ' + status);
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

function parseDateLabel(dateLabel) {
  const parts = String(dateLabel || '').split(/[·|]/).map((s) => s.trim()).filter(Boolean);
  const dateOnly = parts[0] || String(dateLabel || 'Sun, 10 Jan');
  const timeOnly = parts[1]
    ? (parts[1].toLowerCase().includes('hr') ? parts[1] : `${parts[1]} (3 hrs)`)
    : '9 AM to 12 noon IST (3 hrs)';
  return { dateOnly, timeOnly };
}

function getFirstName(fullName) {
  const clean = String(fullName || '').trim();
  return clean ? clean.split(/\s+/)[0] : 'there';
}

function escHtml(s) {
  return String(s || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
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
