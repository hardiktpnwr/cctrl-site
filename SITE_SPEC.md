# cctrl Website Master Build Specification

## 1. Brand & Architecture
- **Brand:** cctrl ("Creative control for working creatives")
- **Host:** Hardik Tippannawar — Multidisciplinary Creative, 8+ Years Experience
- **Hosting:** Cloudflare Pages (static HTML/CSS/JS, clean folder-based slugs, zero build step required)
- **Visual North Star:** Match `cohort/index.html` pixel-for-pixel in typography, spacing, card styling, borderless CTAs, and light editorial feel. Extract shared CSS tokens/components into `/assets/styles.css` only if `cohort/index.html` remains visually identical.

## 2. Target Folder Structure
cctrl-site/
├── index.html              -> cctrl.in (stark monochrome holding card, zero nav links)
├── workshop/index.html     -> cctrl.in/workshop (Creative Control Workshop)
├── cohort/index.html       -> cctrl.in/cohort (Creative Control Cohort — LOCKED, do not redesign)
├── community/index.html    -> cctrl.in/community (Creative Control Community)
├── docs/index.html         -> cctrl.in/docs (Resources — Free Working Folder)
├── legal/index.html        -> cctrl.in/legal (Razorpay KYC compliance page)
└── assets/
    ├── cctrl-logo.svg
    ├── hardik-portrait.jpg
    └── cctrl-starter-kit.zip

## 3. Non-Negotiable Visual & Copy Rules
1. **Strict Palette Only:**
   - Obsidian: `#0F171A`
   - Pure White: `#FFFFFF`
   - Soft Slate / Off-White: `#F8FAFC`, `#F1F5F9`, `#E2E8F0`
   - Muted Slate Text: `#475569`, `#64748B`
   - Electric Lime: `#A3E635`, `#D9F99D`, `#ECFCCB`, `#F7FEE7`
   - Zero extra colors. No cyberpunk/HUD/terminal styling, no monospace coordinate labels, no emojis anywhere.
2. **Typography:** `Plus Jakarta Sans` (400, 500, 600, 700, 800). Light, crisp editorial conversion layout.
3. **Strict Page Silos:**
   - ZERO navigation bars on any page.
   - NO page may link to or mention any other offer.
   - `workshop/index.html` never mentions Cohort, Community, or Resources.
   - `cohort/index.html` never mentions Workshop, Community, or Resources.
   - `community/index.html` never mentions Workshop, Cohort, or Resources.
   - `docs/index.html` never mentions Workshop, Cohort, or Community.
   - `index.html` and `legal/index.html` have zero navigation bars or offer links.
4. **Zero Spoilers:**
   - Never reveal exact templates, Desk Docs contents, phone-pickup/diagnostic exercises, full curriculum mechanics, or Community internals (do not mention Blackout Sunday or monthly catch-ups on `/community`).
5. **Copy & UI Guardrails:**
   - Never use words: `introductory`, `pilot`, `cadence`, `installation`, `Hindi`, `audit`, `assessment`, `live stress-testing`, `live work reviews`.
   - Never mention seat count numbers (`25 seats`); always say `Limited Seats`.
   - Always write `QnA` (not `Q&A`). Always say `cohort` (not `batch`).
   - Do not mention refunds or "non-refundable" on any offer sales page (belongs ONLY on `/legal`).
   - Primary CTA buttons are borderless with luminous Electric Lime gradient (`#B7F34D` to `#A3E635`), obsidian text, consistent size and exact label across the page.
   - Card grids must have uniform 1-line titles and consistent 2-line descriptions.
   - Every form collects ONLY: `Full Name`, `Email Address`, `WhatsApp Number (+91)`, plus two pre-checked opt-in boxes (`Send me email reminders and links`, `Send me WhatsApp reminders`). NO Craft field.
   - Every SVG icon must have explicit `width` and `height` attributes.

## 4. Shared Backend Integration Spec (All Pages)
Every page has a clean `CONFIG` object at the top of `<script>`:
- `OFFER_TYPE`: `'Workshop'` | `'Cohort'` | `'Community'` | `'Docs'`
- `BATCH_TAB_ID`: e.g. `'WS_01_Jan11'`, `'Cohort_01_Jan31'`, `'Community'`, `'Docs_Kit'`
- `APPS_SCRIPT_URL`: `''` (Google Apps Script Web App URL)
- `RAZORPAY_KEY_ID`: `''` (only used when price > 0)
- `WHATSAPP_GROUP_URL`: `''`

**CORS-Safe POST to Google Apps Script:**
Send form payloads with `Content-Type: 'text/plain;charset=utf-8'` (avoids CORS preflight OPTIONS failure on Google Apps Script) using `JSON.stringify(payload)`:
```js
fetch(CONFIG.APPS_SCRIPT_URL, {
  method: 'POST',
  headers: { 'Content-Type': 'text/plain;charset=utf-8' },
  body: JSON.stringify({
    source: 'website_form',
    offer_type: CONFIG.OFFER_TYPE,
    batch_tab_id: CONFIG.BATCH_TAB_ID,
    seat_ref_id: seatRefId,
    name: fullName,
    email: email,
    whatsapp: '+91' + phoneDigits,
    seat_tier: seatTier, // 'Free' | 'Standard' | 'Priority' | 'Waitlist' | 'Resource'
    email_optin: emailOptIn,
    whatsapp_optin: whatsappOptIn,
    amount_inr: amountInr
  })
});