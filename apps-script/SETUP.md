# CCtrl Apps Script Setup (5-Minute One-Time Guide)

1. Open your Google Sheet:
   https://docs.google.com/spreadsheets/d/1aaSM9uf9zLtfUxqJqaMlJmCdE8N1lAqLnfL9ePAn4nM/edit
2. In the top menu, click **Extensions → Apps Script**.
3. Delete the placeholder `myFunction() {}` inside `Code.gs`, paste the entire contents of `apps-script/Code.gs`, and click **Save** (Ctrl+S).
4. **Turn on the hourly reminder clock:**
   - In the top dropdown next to **Run**, pick **`setupTriggers`** and click **Run**.
   - Click **Review permissions** → choose `hardiktippannawar@gmail.com` → **Advanced → Go to Untitled project (unsafe)** → **Allow** (normal warning for your own private script).
5. **Deploy as Web App:**
   - Click **Deploy → New deployment**.
   - Click the gear icon next to *Select type* → choose **Web app**.
   - Set **Execute as:** `Me (hardiktippannawar@gmail.com)`
   - Set **Who has access:** `Anyone` *(required so your website form can send signups in)*
   - Click **Deploy** → copy the **`Web app URL`** (ends in `/exec`).
6. **Paste that `Web app URL` back in Antigravity chat** (along with your WhatsApp Announcement Group link if ready). I will wire it into `/workshop`, `/cohort`, and `/community`, push to GitHub, and verify a live test signup lands straight inside the Sheet!

## Updating `Code.gs` Later (Keep the Same `/exec` URL!)
Do **NOT** click *New deployment* after initial setup — that creates a brand-new URL. Instead:
1. Open the Apps Script editor, select all inside `Code.gs`, paste the updated `apps-script/Code.gs`, and press **Ctrl+S** to save.
2. *(Optional preview test)* In the top dropdown next to **Run**, pick **`sendTestConfirmationToAdmin`** (confirmation + `.ics`) or **`sendTestRemindersToAdmin`** (24h, 1h, and follow-up) and click **Run** to inspect the live HTML emails inside Gmail.
3. Click **Deploy → Manage deployments**.
4. Click the **Edit (pencil)** icon on the active Web app deployment.
5. Change **Version** to **New version** and click **Deploy**.
6. Your existing `/exec` URL stays identical — no website edits needed.

## Day-to-Day Control (No Code Needed)
Edit the **`Settings`** tab inside your Google Sheet anytime:
- `WS_LIVE_LINK` — paste your Zoom/Meet link before Saturday morning so the 24h and 1h reminders include it automatically.
- `WHATSAPP_WS_URL`, `WHATSAPP_COHORT_URL`, `WHATSAPP_COMMUNITY_URL` — included automatically in confirmation emails.
- `WS_BATCH_TAB_ID` / `WS_DATE_LABEL` / `WS_START_ISO` — update when scheduling a new Sunday workshop; new tabs auto-create with Obsidian + Lime headers!
- `SEND_FOLLOWUP_EMAIL` — flip to `TRUE` after the Sunday workshop to send thank-you follow-up emails.
- `REMAINING_EMAIL_QUOTA` — auto-updated on every run so you can always see how many free daily Gmail sends remain (100/day on free `@gmail.com`).
