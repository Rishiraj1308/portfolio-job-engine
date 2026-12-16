// =========================================================================
// RISHIRAJ MISHRA — ALL-IN-ONE PORTFOLIO & MULTI-ROLE JOB ENGINE (v2.1)
// (Sheets Tracker + Smart Alerts + HR Auto-Reply + Notion CRM +
//  Multi-Role Outreach + 24-48h Follow-Up Drafts + Daily 8 PM Digest)
// =========================================================================

const CONFIG = {
  OWNER_EMAIL:            'rishirajmishraaaa@gmail.com',
  OWNER_NAME:             'Rishiraj Mishra',
  ALERT_ON_DIRECT_VISITS: false,
  SEND_EMPTY_DIGEST:      false,
  PORTFOLIO_BASE_URL:     'https://rishiraj-portfolio-alpha.vercel.app/',
  CAL_LINK:               'https://cal.com/rishiraj-mishra-htfsxl/15min',
  WHATSAPP_NUM:           '+91 XXXXX XXXXX',
  CUROCITY_URL:           'https://curocity.vercel.app/',
  NOTION_DB_ID:           'YOUR_NOTION_DATABASE_ID'
};

// Optional: Agar role-specific PDF resumes Google Drive pe daale toh links yahan paste karo
const RESUME_LINKS = {
  ops:     '',
  founder: '',
  sales:   ''
};

const STATUS_RANK = {
  'Applied':            1,
  'Portfolio Viewed':   2,
  'High Intent':        3,
  'Callback Requested': 4,
  'Interview':          5
};

const HIGH_INTENT_EVENTS = [
  'Engaged (45s+ Read)',
  'Deep Scroll (Track Record)',
  'A4 Resume Opened',
  'A4 Resume Printed',
  'Book Call Click',
  'WhatsApp Direct Click',
  'Email Click',
  'CuroCity Live Click',
  'Loom Walkthrough Click'
];

// =========================================================================
// 1. CORE HELPERS
// =========================================================================

function getNotionToken() {
  return (PropertiesService.getScriptProperties().getProperty('NOTION_TOKEN') || '').trim();
}

function esc(s) {
  return String(s || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function extractEmail(str) {
  const m = String(str || '').match(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/);
  return m ? m[0] : '';
}

function getGreetingName(contactName, fallback) {
  const clean = String(contactName || '').trim();
  if (!clean) return fallback || 'there';
  if (/^hiring$/i.test(clean)) return 'Hiring Team';
  if (/\b(team|hiring|hr|recruiter|recruiters|talent|careers|admin|founders?)\b/i.test(clean)) {
    return clean;
  }
  return clean.split(/\s+/)[0];
}

function getOrCreateSheet(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (headers && headers.length) {
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(headers);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
      sheet.setFrozenRows(1);
    } else {
      const existingCols = sheet.getLastColumn();
      if (existingCols < headers.length) {
        const missing = headers.slice(existingCols);
        sheet.getRange(1, existingCols + 1, 1, missing.length)
          .setValues([missing])
          .setFontWeight('bold');
      }
    }
  }
  return sheet;
}

function nowIST() {
  return Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd-MMM-yyyy hh:mm:ss a');
}

function todayISTKey() {
  return Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd');
}

function parseSheetTimestamp(val) {
  if (val instanceof Date) return val.getTime();
  const s = String(val || '').trim();
  if (!s) return NaN;
  const m = s.match(/^(\d{1,2})-([A-Za-z]{3})-(\d{4})\s+(\d{1,2}):(\d{2}):(\d{2})\s+(AM|PM)$/i);
  if (m) {
    const months = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11 };
    const mon = months[m[2].toLowerCase()];
    if (mon !== undefined) {
      let hr = parseInt(m[4], 10);
      const ampm = m[7].toUpperCase();
      if (ampm === 'PM' && hr < 12) hr += 12;
      if (ampm === 'AM' && hr === 12) hr = 0;
      const pad = n => String(n).padStart(2, '0');
      return new Date(m[3] + '-' + pad(mon + 1) + '-' + pad(parseInt(m[1], 10)) + 'T' + pad(hr) + ':' + m[5] + ':' + m[6] + '+05:30').getTime();
    }
  }
  const d = new Date(s);
  return isNaN(d.getTime()) ? NaN : d.getTime();
}

// =========================================================================
// 2. PORTFOLIO WEBHOOK (TRACKER + SMART ALERTS + AUTO-REPLY + NOTION SYNC)
// =========================================================================

function doGet() {
  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, status: 'Rishiraj Portfolio & Job Engine v2.1 Active' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(5000);

  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(raw);
    const timeIST = nowIST();
    const source  = String(data.source || 'Direct').trim().slice(0, 50);

    // --- CASE A: HR / FOUNDER CALLBACK FORM ---
    if (data.type === 'callback') {
      const sheet = getOrCreateSheet('Callback_Leads', [
        'Timestamp (IST)', 'Name / Company', 'Contact', 'Role / Note', 'Tag (?for=)', 'Theme', 'Source', 'Auto-Reply'
      ]);
      const name    = String(data.name || 'N/A').trim().slice(0, 120);
      const contact = String(data.contact || 'N/A').trim().slice(0, 120);
      const role    = String(data.role || 'Not specified').trim().slice(0, 200);
      const tag     = String(data.companyTag || 'Direct').trim().slice(0, 80);
      const theme   = String(data.theme || 'LIGHT').toUpperCase();

      const recruiterEmail = extractEmail(contact);
      let autoReplyStatus = 'No Email Found';

      if (recruiterEmail) {
        try {
          sendAutoReplyEmail(recruiterEmail, name, role);
          autoReplyStatus = 'Sent (' + recruiterEmail + ')';
        } catch (err) {
          autoReplyStatus = 'Failed: ' + String(err).slice(0, 80);
        }
      }

      sheet.appendRow([timeIST, name, contact, role, tag, theme, source, autoReplyStatus]);

      MailApp.sendEmail({
        to: CONFIG.OWNER_EMAIL,
        subject: '🔥 New Portfolio Callback Lead: ' + name + ' (' + tag + ')',
        htmlBody:
          '<div style="font-family:sans-serif;line-height:1.6;color:#0f172a;">' +
          '<h2 style="margin:0 0 12px;color:#059669;">New Recruiter Callback Request</h2>' +
          '<p><b>Name / Company:</b> ' + esc(name) + '<br>' +
          '<b>Contact:</b> ' + esc(contact) + '<br>' +
          '<b>Role / Note:</b> ' + esc(role) + '<br>' +
          '<b>Company Tag:</b> ' + esc(tag) + ' (' + esc(theme) + ')<br>' +
          '<b>Source:</b> ' + esc(source) + '<br>' +
          '<b>Auto-Reply:</b> ' + esc(autoReplyStatus) + '<br>' +
          '<b>Time (IST):</b> ' + esc(timeIST) + '</p>' +
          '</div>'
      });

      const crmCompany = (tag && tag.toLowerCase() !== 'direct') ? tag : name;
      upsertNotionLead({
        company: crmCompany,
        status: 'Callback Requested',
        contact: name + ' | ' + contact,
        role: role,
        activity: 'Callback requested via ' + source + ' (' + timeIST + ')'
      });
    }

    // --- CASE B: PORTFOLIO VISITS & CLICKS ---
    else {
      const sheet = getOrCreateSheet('Visits_Clicks', [
        'Timestamp (IST)', 'Event', 'Tag (?for=)', 'Role Lens', 'Theme', 'Device', 'Source'
      ]);
      const ev       = String(data.event || 'Visit').trim().slice(0, 100);
      const tag      = String(data.companyTag || 'Direct').trim().slice(0, 80);
      const roleLens = String(data.roleLens || 'ops').trim().slice(0, 40);
      const theme    = String(data.theme || 'LIGHT').toUpperCase();
      const device   = String(data.device || 'Unknown').trim().slice(0, 40);

      sheet.appendRow([timeIST, ev, tag, roleLens, theme, device, source]);

      const isVisit      = ev.toLowerCase() === 'visit';
      const isTagged     = tag && tag.toLowerCase() !== 'direct' && tag.toLowerCase() !== 'adminconsole';
      const isHighIntent = HIGH_INTENT_EVENTS.indexOf(ev) !== -1;
      const isAdminTest  = ev === 'Admin Webhook Test';

      const shouldEmail = isHighIntent || isAdminTest || (isTagged && isVisit) || (isVisit && CONFIG.ALERT_ON_DIRECT_VISITS);

      if (shouldEmail) {
        const prefix = isHighIntent ? '⚡ Hot Signal' : '👀 Tagged Visit';
        MailApp.sendEmail({
          to: CONFIG.OWNER_EMAIL,
          subject: prefix + ' [' + tag + '] — ' + ev,
          htmlBody:
            '<div style="font-family:sans-serif;line-height:1.6;color:#0f172a;">' +
            '<h3 style="margin:0 0 10px;color:#059669;">Portfolio Activity: ' + esc(ev) + '</h3>' +
            '<p><b>Tag (?for=):</b> ' + esc(tag) + '<br>' +
            '<b>Role Lens:</b> ' + esc(roleLens.toUpperCase()) + '<br>' +
            '<b>Source:</b> ' + esc(source) + '<br>' +
            '<b>Theme:</b> ' + esc(theme) + '<br>' +
            '<b>Device:</b> ' + esc(device) + '<br>' +
            '<b>Time (IST):</b> ' + esc(timeIST) + '</p>' +
            '</div>'
        });
      }

      if (isTagged) {
        if (isHighIntent) {
          upsertNotionLead({
            company: tag,
            status: 'High Intent',
            contact: '',
            role: roleLens,
            activity: ev + ' via ' + source + ' on ' + device + ' (' + timeIST + ')'
          });
        } else if (isVisit) {
          upsertNotionLead({
            company: tag,
            status: 'Portfolio Viewed',
            contact: '',
            role: roleLens,
            activity: 'Visited portfolio via ' + source + ' on ' + device + ' (' + timeIST + ')'
          });
        }
      }
    }

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    try { lock.releaseLock(); } catch (err) {}
  }
}

function sendAutoReplyEmail(toEmail, recipientName, roleNote) {
  const safeName = esc(recipientName);
  const safeRole = esc(roleNote || 'General Inquiry');

  const plainBody =
    'Hi ' + recipientName + ',\n\n' +
    'Thanks for reaching out via my portfolio. I\'ve received your callback request (' + roleNote + ') and will get back to you within 2 hours (IST).\n\n' +
    'Book a quick 15-min call directly: ' + CONFIG.CAL_LINK + '\n' +
    'WhatsApp Direct: ' + CONFIG.WHATSAPP_NUM + '\n' +
    'AI-Built Prototype (CuroCity): ' + CONFIG.CUROCITY_URL + '\n\n' +
    'Best regards,\n' + CONFIG.OWNER_NAME + '\nOperations, Vendor Onboarding & AI-Assisted Product Builder';

  const htmlBody =
    '<div style="font-family:-apple-system,BlinkMacSystemFont,\'Segoe UI\',Roboto,sans-serif;color:#0f172a;line-height:1.6;max-width:560px;">' +
    '<p>Hi <strong>' + safeName + '</strong>,</p>' +
    '<p>Thanks for reaching out via my portfolio. I\'ve received your callback request (<em>' + safeRole + '</em>) and will get back to you within 2 hours (IST).</p>' +
    '<p style="margin:20px 0;">' +
    '<a href="' + CONFIG.CAL_LINK + '" style="background:#059669;color:#ffffff;text-decoration:none;padding:10px 18px;border-radius:8px;font-weight:600;display:inline-block;">' +
    'Book a 15-Min Intro Call &rarr;</a></p>' +
    '<p style="font-size:13px;color:#475569;">' +
    '<strong>WhatsApp Direct:</strong> ' + esc(CONFIG.WHATSAPP_NUM) + '<br/>' +
    '<strong>Live Prototype (CuroCity):</strong> <a href="' + CONFIG.CUROCITY_URL + '" style="color:#059669;">' + esc(CONFIG.CUROCITY_URL) + '</a></p>' +
    '<hr style="border:none;border-top:1px solid #e2e8f0;margin:18px 0;"/>' +
    '<p style="font-size:12px;color:#64748b;margin:0;"><strong>' + esc(CONFIG.OWNER_NAME) + '</strong><br/>' +
    'Operations, Vendor Onboarding &amp; AI-Assisted Product Builder &middot; Delhi NCR (Immediate Joiner)</p></div>';

  MailApp.sendEmail({
    to: toEmail,
    subject: 'Callback Request Received — ' + CONFIG.OWNER_NAME,
    body: plainBody,
    htmlBody: htmlBody
  });
}

// =========================================================================
// 3. SMART NOTION CRM UPSERT (HANDLES BOTH SELECT & STATUS COLUMN TYPES)
// =========================================================================

function cleanDbId(raw) {
  const noQuery = String(raw || '').split('?')[0].replace(/\/+$/, '').replace(/-/g, '');
  const match = noQuery.match(/([a-f0-9]{32})$/i);
  return match ? match[1] : noQuery.trim();
}

function getNotionHeaders() {
  return {
    'Authorization': 'Bearer ' + getNotionToken(),
    'Notion-Version': '2022-06-28',
    'Content-Type': 'application/json'
  };
}

function detectNotionSchema(dbId, headers) {
  const res = UrlFetchApp.fetch('https://api.notion.com/v1/databases/' + dbId, {
    method: 'get',
    headers: headers,
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) {
    return { error: 'DB FETCH ERROR ' + res.getResponseCode() + ': ' + res.getContentText() };
  }

  const db = JSON.parse(res.getContentText() || '{}');
  const props = db.properties || {};
  const schema = {
    titleName: null, statusName: null, statusType: null,
    contactName: null, roleName: null, activityName: null
  };

  Object.keys(props).forEach(function (key) {
    const p = props[key];
    const lower = key.toLowerCase().trim();
    if (p.type === 'title') schema.titleName = key;
    if ((p.type === 'select' || p.type === 'status') && (!schema.statusName || lower === 'status')) {
      schema.statusName = key;
      schema.statusType = p.type;
    }
    if (p.type === 'rich_text') {
      if (lower.indexOf('contact') !== -1) schema.contactName = key;
      else if (lower.indexOf('role') !== -1) schema.roleName = key;
      else if (lower.indexOf('activity') !== -1) schema.activityName = key;
    }
  });

  return schema;
}

function upsertNotionLead(item) {
  const token = getNotionToken();
  if (!token || !CONFIG.NOTION_DB_ID || CONFIG.NOTION_DB_ID === 'YOUR_NOTION_DATABASE_ID') {
    return 'Skipped: Set NOTION_TOKEN in Script Properties and CONFIG.NOTION_DB_ID';
  }
  const dbId = cleanDbId(CONFIG.NOTION_DB_ID);
  const headers = getNotionHeaders();

  const schema = detectNotionSchema(dbId, headers);
  if (schema.error) return schema.error;
  if (!schema.titleName) return 'ERROR: No Title column in Notion DB';

  const companyName = String(item.company || 'Unknown').slice(0, 100);

  const queryRes = UrlFetchApp.fetch('https://api.notion.com/v1/databases/' + dbId + '/query', {
    method: 'post',
    headers: headers,
    payload: JSON.stringify({
      filter: { property: schema.titleName, title: { equals: companyName } }
    }),
    muteHttpExceptions: true
  });
  if (queryRes.getResponseCode() !== 200) {
    return 'QUERY ERROR ' + queryRes.getResponseCode() + ': ' + queryRes.getContentText();
  }

  const queryJson = JSON.parse(queryRes.getContentText() || '{}');
  const existing = (queryJson.results && queryJson.results.length > 0) ? queryJson.results[0] : null;

  if (existing) {
    const propsPayload = {};
    if (schema.statusName && (schema.statusType === 'select' || schema.statusType === 'status')) {
      const existingProp = existing.properties[schema.statusName];
      const currentObj = existingProp ? existingProp[schema.statusType] : null;
      const currentStatus = currentObj ? currentObj.name : '';
      const finalStatus = (STATUS_RANK[item.status] || 0) >= (STATUS_RANK[currentStatus] || 0)
        ? item.status : currentStatus;
      const statusVal = {};
      statusVal[schema.statusType] = { name: finalStatus };
      propsPayload[schema.statusName] = statusVal;
    }
    if (schema.activityName && item.activity) {
      propsPayload[schema.activityName] = { rich_text: [{ text: { content: String(item.activity).slice(0, 200) } }] };
    }
    if (schema.contactName && item.contact) {
      propsPayload[schema.contactName] = { rich_text: [{ text: { content: String(item.contact).slice(0, 200) } }] };
    }
    if (schema.roleName && item.role && item.role !== 'Not specified') {
      propsPayload[schema.roleName] = { rich_text: [{ text: { content: String(item.role).slice(0, 200) } }] };
    }

    const patchRes = UrlFetchApp.fetch('https://api.notion.com/v1/pages/' + existing.id, {
      method: 'patch',
      headers: headers,
      payload: JSON.stringify({ properties: propsPayload }),
      muteHttpExceptions: true
    });
    return 'UPDATED ' + patchRes.getResponseCode();
  } else {
    const newProps = {};
    newProps[schema.titleName] = { title: [{ text: { content: companyName } }] };
    if (schema.statusName && (schema.statusType === 'select' || schema.statusType === 'status')) {
      const statusVal = {};
      statusVal[schema.statusType] = { name: item.status };
      newProps[schema.statusName] = statusVal;
    }
    if (schema.contactName) {
      newProps[schema.contactName] = { rich_text: [{ text: { content: String(item.contact || '').slice(0, 200) } }] };
    }
    if (schema.roleName) {
      newProps[schema.roleName] = { rich_text: [{ text: { content: String(item.role || '').slice(0, 200) } }] };
    }
    if (schema.activityName) {
      newProps[schema.activityName] = { rich_text: [{ text: { content: String(item.activity || '').slice(0, 200) } }] };
    }

    const createRes = UrlFetchApp.fetch('https://api.notion.com/v1/pages', {
      method: 'post',
      headers: headers,
      payload: JSON.stringify({ parent: { database_id: dbId }, properties: newProps }),
      muteHttpExceptions: true
    });
    return 'CREATED ' + createRes.getResponseCode();
  }
}

// =========================================================================
// 4. MULTI-ROLE JOB ENGINE (OUTREACH QUEUE + UPDATED COPY + ?src= TRACKING)
// =========================================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🚀 Job Engine')
    .addItem('1. Setup / Upgrade Tabs', 'setupOutreachTab')
    .addItem('2. Generate Drafts, DMs & Sync Notion', 'runOutreachEngine')
    .addSeparator()
    .addItem('3. Create 24–48h Follow-Up Drafts Now', 'createDailyFollowUpDrafts')
    .addItem('4. Send Today\'s Pipeline Digest Now', 'sendDailyDigest')
    .addItem('5. Enable Auto Triggers (9 AM Drafts + 8 PM Digest)', 'setupAutomationTriggers')
    .addToUi();
}

function setupOutreachTab() {
  getOrCreateSheet('Visits_Clicks', [
    'Timestamp (IST)', 'Event', 'Tag (?for=)', 'Role Lens', 'Theme', 'Device', 'Source'
  ]);
  getOrCreateSheet('Callback_Leads', [
    'Timestamp (IST)', 'Name / Company', 'Contact', 'Role / Note', 'Tag (?for=)', 'Theme', 'Source', 'Auto-Reply'
  ]);
  getOrCreateSheet('FollowUp_Log', [
    'Timestamp (IST)', 'Company Tag', 'Trigger Event', 'Recipient Email', 'Draft Status'
  ]);

  const headers = [
    'Company*', 'Contact Name', 'Email (Optional)', 'Role Bucket*',
    'Job Title', 'Theme', 'Status', 'Generated Portfolio Link', 'Ready LinkedIn/Wellfound DM'
  ];
  const sheet = getOrCreateSheet('Outreach_Queue', headers);

  const roleRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['ops', 'founder', 'sales'], true).build();
  const themeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['exec', 'doom', 'gold'], true).build();
  sheet.getRange('D2:D500').setDataValidation(roleRule);
  sheet.getRange('F2:F500').setDataValidation(themeRule);

  if (sheet.getLastRow() === 1) {
    sheet.appendRow(['Zepto', 'Hiring Team', '', 'ops', 'Operations Executive', 'exec', '', '', '']);
  }
  SpreadsheetApp.getUi().alert('All tabs upgraded & Outreach_Queue ready!');
}

function normalizeBucket(raw) {
  const s = String(raw || '').toLowerCase().trim();
  if (s.indexOf('found') !== -1 || s.indexOf('ea') !== -1 || s.indexOf('chief') !== -1) return 'founder';
  if (s.indexOf('sale') !== -1 || s.indexOf('bde') !== -1 || s.indexOf('growth') !== -1 || s.indexOf('cs') !== -1) return 'sales';
  return 'ops';
}

function buildRoleCopy(bucket, company, contactName, jobTitle, portfolioUrl) {
  const greetingName = getGreetingName(contactName, 'there');
  const roleLabel = jobTitle || (bucket === 'founder' ? 'Founder\'s Office' : (bucket === 'sales' ? 'B2B / Inside Sales' : 'Operations & Vendor Management'));
  const resumeLine = RESUME_LINKS[bucket] ? '\nTailored Resume: ' + RESUME_LINKS[bucket] : '';

  const templates = {
    ops: {
      subject: roleLabel + ' — 90+ Vendors Onboarded & 6+ Yrs Ops (' + company + ')',
      body:
        'Hi ' + greetingName + ',\n\n' +
        'I\'m reaching out regarding the ' + roleLabel + ' opening at ' + company + '. I bring 6+ years of hands-on business operations and vendor execution — most recently onboarded 90+ South India food & restaurant partners in a 60-day sprint at TravelKhana while tracking onboarding and fulfilment sheets with zero escalations during my tenure.\n\n' +
        'I also build internal ops trackers and workflow automations using AI-assisted tools (Google Apps Script, Notion, Firebase) to cut manual bottlenecks. Here\'s a quick 30-day ops playbook tailored for ' + company + ':\n' + portfolioUrl + resumeLine + '\n\n' +
        'Available immediately in Delhi NCR / Remote. Happy to jump on a quick 15-min call (' + CONFIG.CAL_LINK + ') or connect on WhatsApp (' + CONFIG.WHATSAPP_NUM + ').\n\n' +
        'Best,\n' + CONFIG.OWNER_NAME,
      dm:
        'Hi ' + greetingName + ' — saw the ' + roleLabel + ' role at ' + company + '. Onboarded 90+ South India vendors in 60 days (zero escalations) + 6 yrs business ops & AI workflow automation. Made a tailored 30-day Ops playbook for ' + company + ': ' + portfolioUrl + ' (Immediate joiner, Delhi NCR/Remote). Open to a quick chat?'
    },
    founder: {
      subject: roleLabel + ' — Ops & AI-Assisted Product Builder (' + company + ')',
      body:
        'Hi ' + greetingName + ',\n\n' +
        'Writing to express interest in the ' + roleLabel + ' role at ' + company + '. I combine 6+ years of real-world business operations (procurement, vendor ops, 15+ team execution, Tally Prime) with AI-assisted product & workflow building — recently built and iterated CuroCity (a 6-vertical hyperlocal prototype on Next.js + Firebase) alongside automated CRM and ops pipelines.\n\n' +
        'Here\'s a tailored 30-day Founder\'s Office execution plan I put together for ' + company + ':\n' + portfolioUrl + resumeLine + '\n\n' +
        'Immediate joiner (Delhi NCR / Remote). You can grab a 15-min slot directly here (' + CONFIG.CAL_LINK + ') or ping me at ' + CONFIG.WHATSAPP_NUM + '.\n\n' +
        'Best,\n' + CONFIG.OWNER_NAME,
      dm:
        'Hi ' + greetingName + ' — reaching out for ' + roleLabel + ' at ' + company + '. 6+ yrs real-world ops + onboarded 90+ vendors in 60 days + AI-assisted product builder (built CuroCity prototype & ops automations). Tailored 30-day plan for ' + company + ': ' + portfolioUrl + '. Worth a 10-min intro?'
    },
    sales: {
      subject: roleLabel + ' — 250–300+ Daily Calls, Acting TL & 90+ Vendors (' + company + ')',
      body:
        'Hi ' + greetingName + ',\n\n' +
        'Applying for the ' + roleLabel + ' role at ' + company + '. I bring consistent high-velocity outbound execution — managed 250–300+ daily calls on SquadStack (18–20%+ conversion, 95%+ QA) while stepping up as Acting Team Leader at i-Leads, plus onboarded 90+ B2B restaurant partners across South India in 60 days at TravelKhana.\n\n' +
        'Here\'s a tailored 30-day sales & growth ramp plan for ' + company + ':\n' + portfolioUrl + resumeLine + '\n\n' +
        'Available immediately (Delhi NCR / Remote). Happy to connect for a quick 15-min call (' + CONFIG.CAL_LINK + ') or on WhatsApp (' + CONFIG.WHATSAPP_NUM + ').\n\n' +
        'Best,\n' + CONFIG.OWNER_NAME,
      dm:
        'Hi ' + greetingName + ' — interested in ' + roleLabel + ' at ' + company + '. Handled 250–300+ daily outbound calls (18–20%+ conv., 95%+ QA, Acting TL) + onboarded 90+ B2B vendors in 60 days. Tailored ramp plan for ' + company + ': ' + portfolioUrl + '. Immediate joiner — can we connect?'
    }
  };

  return templates[bucket] || templates.ops;
}

function runOutreachEngine() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Outreach_Queue');
  if (!sheet) {
    setupOutreachTab();
    return;
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const values = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
  const timeIST = nowIST();
  let processed = 0;

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const company     = String(row[0] || '').trim();
    const contactName = String(row[1] || '').trim();
    const rawEmail    = String(row[2] || '').trim();
    const rawBucket   = String(row[3] || 'ops').trim();
    const jobTitle    = String(row[4] || '').trim();
    const rawTheme    = String(row[5] || 'exec').toLowerCase().trim();
    const status      = String(row[6] || '').trim();

    if (!company || status) continue;

    const email  = extractEmail(rawEmail);
    const bucket = normalizeBucket(rawBucket);
    const theme  = (rawTheme === 'doom' || rawTheme === 'gold') ? rawTheme : 'exec';
    const srcTag = email ? 'email' : 'dm';
    const customUrl = CONFIG.PORTFOLIO_BASE_URL +
      '?mode=' + theme +
      '&for=' + encodeURIComponent(company) +
      '&role=' + bucket +
      '&src=' + srcTag;

    const copy = buildRoleCopy(bucket, company, contactName, jobTitle, customUrl);

    let newStatus = 'Link & DM Ready';
    if (email) {
      GmailApp.createDraft(email, copy.subject, copy.body);
      newStatus = 'Gmail Draft Ready';
    }

    upsertNotionLead({
      company: company,
      status: 'Applied',
      contact: [contactName, email].filter(Boolean).join(' | '),
      role: jobTitle || bucket.toUpperCase(),
      activity: 'Outreach prepared (' + bucket + ' / ' + srcTag + ') on ' + timeIST
    });

    sheet.getRange(i + 2, 7, 1, 3).setValues([[newStatus, customUrl, copy.dm]]);
    processed++;
  }

  SpreadsheetApp.getUi().alert('Done! ' + processed + ' companies process ho gayi (Drafts + DMs + ?src= + Notion synced).');
}

// =========================================================================
// 5. CLOSED-LOOP 24–48H FOLLOW-UP DRAFTS (DAILY 9 AM TRIGGER)
// =========================================================================

function createDailyFollowUpDrafts() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const visitsSheet = ss.getSheetByName('Visits_Clicks');
  if (!visitsSheet || visitsSheet.getLastRow() < 2) return 0;

  const callbackSheet = ss.getSheetByName('Callback_Leads');
  const outreachSheet = ss.getSheetByName('Outreach_Queue');
  const logSheet = getOrCreateSheet('FollowUp_Log', [
    'Timestamp (IST)', 'Company Tag', 'Trigger Event', 'Recipient Email', 'Draft Status'
  ]);

  const now = Date.now();
  const hours24 = 24 * 60 * 60 * 1000;
  const hours48 = 48 * 60 * 60 * 1000;

  const doneSet = new Set();
  if (callbackSheet && callbackSheet.getLastRow() >= 2) {
    callbackSheet.getRange(2, 5, callbackSheet.getLastRow() - 1, 1).getValues()
      .forEach(r => { if (r[0]) doneSet.add(String(r[0]).trim().toLowerCase()); });
  }
  if (logSheet.getLastRow() >= 2) {
    logSheet.getRange(2, 2, logSheet.getLastRow() - 1, 1).getValues()
      .forEach(r => { if (r[0]) doneSet.add(String(r[0]).trim().toLowerCase()); });
  }

  const outreachMap = {};
  if (outreachSheet && outreachSheet.getLastRow() >= 2) {
    outreachSheet.getRange(2, 1, outreachSheet.getLastRow() - 1, 5).getValues()
      .forEach(r => {
        const comp = String(r[0] || '').trim().toLowerCase();
        if (!comp) return;
        outreachMap[comp] = {
          contactName: String(r[1] || '').trim(),
          email: extractEmail(r[2]),
          jobTitle: String(r[4] || '').trim()
        };
      });
  }

  const rows = visitsSheet.getRange(2, 1, visitsSheet.getLastRow() - 1, Math.max(6, visitsSheet.getLastColumn())).getValues();
  const candidates = {};

  rows.forEach(r => {
    const tsMs = parseSheetTimestamp(r[0]);
    if (isNaN(tsMs)) return;
    const age = now - tsMs;
    if (age < hours24 || age > hours48) return;

    const ev       = String(r[1] || '').trim();
    const company  = String(r[2] || '').trim();
    const roleLens = String(r[3] || 'ops').trim();
    const compKey  = company.toLowerCase();

    if (!company || compKey === 'direct' || compKey === 'adminconsole') return;
    if (doneSet.has(compKey)) return;
    if (HIGH_INTENT_EVENTS.indexOf(ev) === -1) return;

    candidates[compKey] = { company: company, event: ev, roleLens: roleLens };
  });

  const timeIST = nowIST();
  let created = 0;

  Object.keys(candidates).forEach(compKey => {
    const info = candidates[compKey];
    const qInfo = outreachMap[compKey] || {};
    const greetingName = getGreetingName(qInfo.contactName, info.company + ' team');
    const recipient = qInfo.email || '';
    const roleLabel = qInfo.jobTitle || info.roleLens.toUpperCase();

    const subject = 'Quick follow-up — ' + CONFIG.OWNER_NAME + ' (' + roleLabel + ' at ' + info.company + ')';
    const body =
      'Hi ' + greetingName + ',\n\n' +
      'Following up briefly regarding the ' + roleLabel + ' opportunity at ' + info.company + '.\n\n' +
      'Quick Day-1 execution snapshot:\n' +
      '• Onboarded 90+ South India food & restaurant partners in a 60-day sprint at TravelKhana with clean delivery/fulfilment tracking (zero escalations during tenure)\n' +
      '• Handled 250–300+ daily outbound calls (18–20%+ conversion, 95%+ QA) and stepped up as Acting Team Leader at i-Leads\n' +
      '• Built and iterated the CuroCity hyperlocal prototype & ops automations using AI-assisted workflows\n\n' +
      'Available to join immediately in Delhi NCR / Remote. Happy to jump on a 10–15 min intro call: ' + CONFIG.CAL_LINK + '\n\n' +
      'Best,\n' + CONFIG.OWNER_NAME + '\n' + CONFIG.WHATSAPP_NUM + ' | ' + CONFIG.PORTFOLIO_BASE_URL;

    GmailApp.createDraft(recipient, subject, body);
    logSheet.appendRow([
      timeIST,
      info.company,
      info.event,
      recipient || '(Add email manually in Gmail Drafts)',
      'Draft Created'
    ]);
    created++;
  });

  return created;
}

// =========================================================================
// 6. DAILY 8 PM PIPELINE DIGEST (SINGLE CLEAN SUMMARY EMAIL)
// =========================================================================

function sendDailyDigest() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const todayKey = todayISTKey();

  const isToday = val => {
    const ms = parseSheetTimestamp(val);
    if (isNaN(ms)) return false;
    return Utilities.formatDate(new Date(ms), 'Asia/Kolkata', 'yyyy-MM-dd') === todayKey;
  };

  let totalVisits = 0;
  const taggedCompanies = new Set();
  const highIntentLines = [];
  const callbackLines = [];
  let draftsToday = 0;

  const visitsSheet = ss.getSheetByName('Visits_Clicks');
  if (visitsSheet && visitsSheet.getLastRow() >= 2) {
    const rows = visitsSheet.getRange(2, 1, visitsSheet.getLastRow() - 1, Math.max(6, visitsSheet.getLastColumn())).getValues();
    rows.forEach(r => {
      if (!isToday(r[0])) return;
      const ev  = String(r[1] || '').trim();
      const tag = String(r[2] || 'Direct').trim();
      const src = String(r[6] || 'Direct').trim();
      if (ev.toLowerCase() === 'visit') totalVisits++;
      if (tag && tag.toLowerCase() !== 'direct' && tag.toLowerCase() !== 'adminconsole') {
        taggedCompanies.add(tag);
      }
      if (HIGH_INTENT_EVENTS.indexOf(ev) !== -1) {
        highIntentLines.push(tag + ' — ' + ev + ' (' + src + ')');
      }
    });
  }

  const cbSheet = ss.getSheetByName('Callback_Leads');
  if (cbSheet && cbSheet.getLastRow() >= 2) {
    cbSheet.getRange(2, 1, cbSheet.getLastRow() - 1, 5).getValues().forEach(r => {
      if (!isToday(r[0])) return;
      callbackLines.push(String(r[1] || '') + ' (' + String(r[2] || '') + ') — ' + String(r[3] || ''));
    });
  }

  const fuSheet = ss.getSheetByName('FollowUp_Log');
  if (fuSheet && fuSheet.getLastRow() >= 2) {
    fuSheet.getRange(2, 1, fuSheet.getLastRow() - 1, 1).getValues().forEach(r => {
      if (isToday(r[0])) draftsToday++;
    });
  }

  if (!CONFIG.SEND_EMPTY_DIGEST && totalVisits === 0 && highIntentLines.length === 0 && callbackLines.length === 0 && draftsToday === 0) {
    return;
  }

  const htmlBody =
    '<div style="font-family:sans-serif;line-height:1.6;color:#0f172a;max-width:560px;">' +
    '<h2 style="margin:0 0 10px;color:#059669;">📊 Daily Portfolio Digest (' + esc(todayKey) + ')</h2>' +
    '<p><b>Total Visits:</b> ' + totalVisits + '<br>' +
    '<b>Tagged Companies Viewed:</b> ' + (taggedCompanies.size ? esc(Array.from(taggedCompanies).join(', ')) : 'None') + '<br>' +
    '<b>High-Intent Signals:</b> ' + highIntentLines.length + '<br>' +
    '<b>Callback Leads:</b> ' + callbackLines.length + '<br>' +
    '<b>Follow-Up Drafts Ready in Gmail:</b> ' + draftsToday + '</p>' +
    (highIntentLines.length ? '<h4 style="margin:12px 0 4px;">⚡ High-Intent Activity</h4><ul><li>' + highIntentLines.map(esc).join('</li><li>') + '</li></ul>' : '') +
    (callbackLines.length ? '<h4 style="margin:12px 0 4px;">🔥 Callbacks</h4><ul><li>' + callbackLines.map(esc).join('</li><li>') + '</li></ul>' : '') +
    '</div>';

  MailApp.sendEmail({
    to: CONFIG.OWNER_EMAIL,
    subject: '📊 Portfolio Digest (' + todayKey + ') — ' + highIntentLines.length + ' Hot Signals, ' + callbackLines.length + ' Callbacks',
    htmlBody: htmlBody
  });
}

// =========================================================================
// 7. AUTO TRIGGERS & 1-CLICK TESTS
// =========================================================================

function setupAutomationTriggers() {
  const managed = ['createDailyFollowUpDrafts', 'sendDailyDigest'];
  ScriptApp.getProjectTriggers().forEach(t => {
    if (managed.indexOf(t.getHandlerFunction()) !== -1) {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger('createDailyFollowUpDrafts').timeBased().everyDays(1).atHour(9).create();
  ScriptApp.newTrigger('sendDailyDigest').timeBased().everyDays(1).atHour(20).create();

  try {
    SpreadsheetApp.getUi().alert('Auto Triggers Active!\n• 9:00 AM IST: 24–48h Follow-Up Drafts\n• 8:00 PM IST: Daily Pipeline Digest');
  } catch (e) {
    Logger.log('Auto Triggers Active (9 AM Drafts + 8 PM Digest)');
  }
}

function testGmailAlert() {
  setupOutreachTab();
  MailApp.sendEmail({
    to: CONFIG.OWNER_EMAIL,
    subject: '✅ Rishiraj Portfolio & Job Engine v2.1 Connected',
    htmlBody: '<p>Greeting fix + Smart Alerts + Auto-Reply + Notion + Follow-Up Drafts + Digest sab live hain.</p>'
  });
}

function testNotionSync() {
  Logger.log(upsertNotionLead({
    company: 'TestCompany',
    status: 'Portfolio Viewed',
    contact: 'hr@testcompany.com',
    role: 'Operations',
    activity: 'Manual v2.1 test from Apps Script'
  }));
}
