# Portfolio & Multi-Role Job Engine (Google Apps Script)

A zero-cost serverless backend powering [Rishiraj Mishra's Portfolio](https://rishiraj-portfolio-alpha.vercel.app/). Built with **Google Apps Script**, **Google Sheets**, **Gmail**, **Notion API**, and **Cal.com** to automate recruiter tracking, lead capture, CRM updates, and multi-role outreach without paid tools like Zapier or Make.

## Architecture Flow

```text
Portfolio (?for=Company&role=ops|founder|sales&src=channel)
   │
   ▼  (POST JSON Webhook — Visits, 45s Read, Deep Scroll, CTA Clicks, Callbacks)
Google Apps Script (Code.gs)
   ├──► Google Sheets (Visits_Clicks, Callback_Leads, Outreach_Queue, FollowUp_Log)
   ├──► Gmail (Smart High-Intent Alerts + Instant HR Auto-Reply + 9 AM Follow-Up Drafts + 8 PM Digest)
   └──► Notion CRM API (Auto-detects schema & monotonically upgrades Lead Status)
```

## Key Features
- **High-Intent Event Tracking:** Logs tagged visits (`?for=`), source attribution (`?src=` / referrer), 45s active reads, 65% deep scrolls, and resume/CTA clicks with `LockService` concurrency protection.
- **Instant HR Auto-Reply:** Extracts valid emails even from mixed contact inputs (e.g., phone + email) and replies with a Cal.com booking link and portfolio proof.
- **Smart Notion CRM Upsert:** Auto-detects database column types (`select` and `status`) and prevents duplicate rows or status downgrades (`Applied → Portfolio Viewed → High Intent → Callback Requested → Interview`).
- **Multi-Role Outreach Queue:** Custom Google Sheets menu (`🚀 Job Engine`) generates company-tagged URLs, role-specific Gmail drafts (`ops`, `founder`, `sales`), and LinkedIn/Wellfound DMs.
- **Closed-Loop Triggers:** Daily **9:00 AM IST** script creates Gmail follow-up drafts (review-before-send) for high-intent viewers from the last 24–48h; **8:00 PM IST** sends a single pipeline digest.

## Security & Setup
1. Open a Google Sheet → **Extensions → Apps Script** and paste `Code.gs`.
2. Add your Notion integration secret under **Project Settings → Script Properties** as `NOTION_TOKEN` (never hardcoded in source).
3. Update `CONFIG.NOTION_DB_ID` and personal links in `CONFIG`.
4. Deploy as a **Web App** (`Execute as: Me`, `Who has access: Anyone`) and connect the `/exec` URL to the portfolio frontend.
5. Refresh the Google Sheet and run **🚀 Job Engine → 1. Setup / Upgrade Tabs** and **5. Enable Auto Triggers**.
