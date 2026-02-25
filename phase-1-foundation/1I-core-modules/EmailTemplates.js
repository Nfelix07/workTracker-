// @ts-nocheck
/**
 * ============================================================================
 * EMAILTEMPLATES.GS - EMAIL NOTIFICATION MODULE
 * ============================================================================
 * ASU Process Engineering Tracker v2.0
 *
 * Professional email templates for:
 * - Critical alerts
 * - Daily digests
 * - Weekly reports
 * - Escalation notifications
 * - Meeting summaries
 *
 * @version 2.0.0
 * @requires Config.gs, Schema.gs
 * ============================================================================
 */
// ============================================================================
// EMAIL SENDING FUNCTIONS
// ============================================================================
/**
 * Send an email using the configured settings
 * @param {Object} options - Email options
 * @return {boolean} Success status
 */
function sendEmail(options) {
    // Config compatibility:
    // - Older versions used CONFIG.EMAIL.ENABLED / SENDER_NAME / REPLY_TO
    // - Current Config.ts uses CONFIG.EMAIL.enabled / fromName
    const cfg = (typeof CONFIG !== 'undefined' && CONFIG && CONFIG.EMAIL) ? CONFIG.EMAIL : {};
    const enabled = (cfg && typeof cfg.ENABLED === 'boolean') ? cfg.ENABLED :
        (cfg && typeof cfg.enabled === 'boolean') ? cfg.enabled :
            true;
    if (!isFeatureEnabled('EMAIL_ALERTS') || !enabled) {
        try {
            logMessage('INFO', 'Email alerts disabled, skipping send');
        }
        catch (e) { }
        return false;
    }
    try {
        const to = options && options.to ? String(options.to).trim() : '';
        if (!to)
            return false;
        const cc = options && options.cc ? String(options.cc).trim() : '';
        const subject = options && options.subject ? String(options.subject) : '';
        const htmlBody = options && options.htmlBody ? String(options.htmlBody) : '';
        // Optional TEST MODE: route ALL emails to a single address.
        // Configure via System Settings key: "emailOverrideTo"
        // Example value: nfelix07@gmail.com
        let finalTo = to;
        let finalCc = cc;
        let finalSubject = subject;
        try {
            const overrideRaw = (typeof getSystemSetting === 'function') ? getSystemSetting('emailOverrideTo') : null;
            const overrideStr = String(overrideRaw || '').trim();
            if (overrideStr) {
                const candidates = overrideStr.split(',').map(s => String(s || '').trim()).filter(Boolean);
                let valid = [];
                try {
                    valid = (typeof validateRecipients === 'function') ? (validateRecipients(candidates) || []) : [];
                }
                catch (e) {
                    valid = [];
                }
                if (!valid.length) {
                    // Fallback validation (best-effort)
                    valid = candidates.filter(s => s.indexOf('@') > 0);
                }
                if (valid && valid.length) {
                    finalTo = String(valid[0]);
                    finalCc = '';
                    finalSubject = finalSubject && finalSubject.indexOf('🧪 TEST') === 0 ? finalSubject : ('🧪 TEST ' + finalSubject);
                }
            }
        }
        catch (e) { }
        const senderName = (cfg && cfg.SENDER_NAME) ? String(cfg.SENDER_NAME) :
            (cfg && cfg.fromName) ? String(cfg.fromName) :
                (cfg && cfg.FROM_NAME) ? String(cfg.FROM_NAME) :
                    'ASU Process Engineering Tracker';
        const replyTo = (cfg && cfg.REPLY_TO) ? String(cfg.REPLY_TO).trim() :
            (cfg && cfg.replyTo) ? String(cfg.replyTo).trim() :
                '';
        const payload = {
            to: finalTo,
            cc: finalCc,
            subject: finalSubject,
            htmlBody: htmlBody,
            name: senderName
        };
        if (replyTo)
            payload.replyTo = replyTo;
        MailApp.sendEmail(payload);
        logMessage('INFO', 'Email sent', { to: options.to, subject: options.subject });
        return true;
    }
    catch (error) {
        logMessage('ERROR', 'Failed to send email', { error: error.message });
        return false;
    }
}
// ============================================================================
// BASE TEMPLATE
// ============================================================================
/**
 * Generate base HTML email wrapper
 * @param {string} content - Inner HTML content
 * @param {string} title - Email title
 * @return {string} Complete HTML email
 */
function getBaseTemplate(content, title) {
    return `
<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>${title}</title>
  <style>
    body {
      font-family: 'Segoe UI', Arial, sans-serif;
      line-height: 1.6;
      color: #333;
      background-color: #f5f5f5;
      margin: 0;
      padding: 0;
    }
    .container {
      max-width: 650px;
      margin: 20px auto;
      background: white;
      border-radius: 8px;
      box-shadow: 0 2px 10px rgba(0,0,0,0.1);
      overflow: hidden;
    }
    .header {
      background: linear-gradient(135deg, #1a5276 0%, #2980b9 100%);
      color: white;
      padding: 25px 30px;
    }
    .header h1 {
      margin: 0;
      font-size: 24px;
      font-weight: 600;
    }
    .header .subtitle {
      margin-top: 5px;
      opacity: 0.9;
      font-size: 14px;
    }
    .content {
      padding: 30px;
    }
    .alert-critical {
      background: linear-gradient(135deg, #c0392b 0%, #e74c3c 100%);
    }
    .alert-warning {
      background: linear-gradient(135deg, #d35400 0%, #f39c12 100%);
    }
    .alert-info {
      background: linear-gradient(135deg, #27ae60 0%, #2ecc71 100%);
    }
    .stat-box {
      display: inline-block;
      background: #f8f9fa;
      border-radius: 8px;
      padding: 15px 20px;
      margin: 10px 5px;
      text-align: center;
      min-width: 100px;
    }
    .stat-value {
      font-size: 28px;
      font-weight: bold;
      color: #2c3e50;
    }
    .stat-label {
      font-size: 12px;
      color: #7f8c8d;
      text-transform: uppercase;
    }
    .action-table {
      width: 100%;
      border-collapse: collapse;
      margin: 20px 0;
    }
    .action-table th {
      background: #34495e;
      color: white;
      padding: 12px;
      text-align: left;
      font-weight: 500;
    }
    .action-table td {
      padding: 12px;
      border-bottom: 1px solid #ecf0f1;
    }
    .action-table tr:hover {
      background: #f8f9fa;
    }
    .badge {
      display: inline-block;
      padding: 4px 10px;
      border-radius: 20px;
      font-size: 12px;
      font-weight: 500;
    }
    .badge-critical { background: #e74c3c; color: white; }
    .badge-high { background: #f39c12; color: white; }
    .badge-medium { background: #3498db; color: white; }
    .badge-low { background: #27ae60; color: white; }
    .btn {
      display: inline-block;
      padding: 12px 25px;
      background: #3498db;
      color: white;
      text-decoration: none;
      border-radius: 5px;
      font-weight: 500;
      margin-top: 15px;
    }
    .btn:hover { background: #2980b9; }
    .btn-danger { background: #e74c3c; }
    .footer {
      background: #f8f9fa;
      padding: 20px 30px;
      font-size: 12px;
      color: #7f8c8d;
      border-top: 1px solid #ecf0f1;
    }
    .section {
      margin: 25px 0;
      padding-bottom: 20px;
      border-bottom: 1px solid #ecf0f1;
    }
    .section:last-child { border-bottom: none; }
    .section-title {
      font-size: 18px;
      font-weight: 600;
      color: #2c3e50;
      margin-bottom: 15px;
    }
    .highlight {
      background: #fff3cd;
      border-left: 4px solid #ffc107;
      padding: 15px;
      margin: 15px 0;
    }
    /* Card layout (used in Meeting Summary) */
    .card {
      background: #ffffff;
      border: 1px solid #ecf0f1;
      border-radius: 10px;
      padding: 12px 14px;
      margin: 12px 0;
      box-shadow: 0 1px 2px rgba(0,0,0,0.04);
    }
    .card-header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      margin-bottom: 8px;
    }
    .card-title {
      font-weight: 600;
      color: #2c3e50;
      font-size: 13px;
    }
    .card-body {
      font-size: 12px;
      color: #2c3e50;
    }
    .card-row {
      margin: 6px 0;
    }
    .critical-highlight {
      background: #f8d7da;
      border-left: 4px solid #dc3545;
    }
  </style>
</head>
<body>
  <div class="container">
    ${content}
  </div>
</body>
</html>
  `;
}
// ============================================================================
// CRITICAL ALERT TEMPLATE
// ============================================================================
/**
 * Generate critical alert email
 * @param {Object} action - Action object
 * @param {string} alertType - Type of alert (SAFETY, PRODUCTION, OVERDUE)
 * @return {string} HTML email
 */
function getCriticalAlertTemplate(action, alertType) {
    const headerClass = alertType === 'SAFETY' ? 'alert-critical' : 'alert-warning';
    const alertTitle = {
        'SAFETY': '🚨 CRITICAL SAFETY ALERT',
        'PRODUCTION': '⚠️ CRITICAL PRODUCTION IMPACT',
        'OVERDUE': '⏰ OVERDUE ACTION ALERT',
        'REPEAT': '🔄 REPEAT FAILURE DETECTED'
    }[alertType] || '⚠️ ALERT';
    const trackerUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl();
    const content = `
    <div class="header ${headerClass}">
      <h1>${alertTitle}</h1>
      <div class="subtitle">Action ID: ${action.actionId} | Plant: ${action.plant}</div>
    </div>
    
    <div class="content">
      <div class="highlight critical-highlight">
        <strong>Immediate Attention Required</strong><br>
        ${alertType === 'SAFETY' ? 'A critical safety concern has been identified.' : ''}
        ${alertType === 'PRODUCTION' ? 'A critical production impact has been reported.' : ''}
        ${alertType === 'OVERDUE' ? 'This action has exceeded its target date.' : ''}
        ${alertType === 'REPEAT' ? 'This system has experienced multiple failures.' : ''}
      </div>
      
      <div class="section">
        <h2 class="section-title">Issue Details</h2>
        <table style="width: 100%;">
          <tr>
            <td style="padding: 8px 0;"><strong>Action ID:</strong></td>
            <td>${action.actionId}</td>
          </tr>
          <tr>
            <td style="padding: 8px 0;"><strong>Plant:</strong></td>
            <td>${action.plant} (${action.zone} Zone)</td>
          </tr>
          <tr>
            <td style="padding: 8px 0;"><strong>System Tag:</strong></td>
            <td>${action.systemTag || 'N/A'}</td>
          </tr>
          <tr>
            <td style="padding: 8px 0;"><strong>Category:</strong></td>
            <td>${action.category}</td>
          </tr>
          <tr>
            <td style="padding: 8px 0;"><strong>Production Risk:</strong></td>
            <td><span class="badge badge-${action.productionRisk.toLowerCase()}">${action.productionRisk}</span></td>
          </tr>
          <tr>
            <td style="padding: 8px 0;"><strong>Production Impact:</strong></td>
            <td><span class="badge badge-${action.productionImpact === 'Critical' ? 'critical' : 'high'}">${action.productionImpact}</span></td>
          </tr>
          <tr>
            <td style="padding: 8px 0;"><strong>Target Date:</strong></td>
            <td>${action.targetDate ? formatDateForEmail_(action.targetDate) : 'Not set'}</td>
          </tr>
          <tr>
            <td style="padding: 8px 0;"><strong>Responsible:</strong></td>
            <td>${action.responsible}</td>
          </tr>
        </table>
      </div>
      
      <div class="section">
        <h2 class="section-title">Issue Description</h2>
        <p>${action.issueDescription}</p>
      </div>
      
      <div class="section">
        <h2 class="section-title">Immediate Action</h2>
        <p>${action.immediateAction || 'No immediate action specified'}</p>
      </div>
      
      <a href="${trackerUrl}" class="btn btn-danger">View in Tracker</a>
    </div>
    
    <div class="footer">
      <p>This is an automated alert from the ASU Process Engineering Tracker.</p>
      <p>Generated: ${formatDateTime(new Date())}</p>
    </div>
  `;
    return getBaseTemplate(content, alertTitle);
}
// ============================================================================
// DAILY DIGEST TEMPLATE
// ============================================================================
/**
 * Generate daily digest email
 * @param {Object} data - Digest data { stats, criticalItems, overdueItems, newItems }
 * @return {string} HTML email
 */
function getDailyDigestTemplate(data) {
    const trackerUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl();
    // Build critical items table
    let criticalTable = '';
    if (data.criticalItems && data.criticalItems.length > 0) {
        criticalTable = `
      <table class="action-table">
        <tr>
          <th>Action ID</th>
          <th>Plant</th>
          <th>Issue</th>
          <th>Risk</th>
        </tr>
        ${data.criticalItems.slice(0, 10).map(item => `
          <tr>
            <td>${item.actionId}</td>
            <td>${item.plant}</td>
            <td>${truncateForEmail_(item.issueDescription, 50)}</td>
            <td><span class="badge badge-critical">${item.productionRisk}</span></td>
          </tr>
        `).join('')}
      </table>
    `;
    }
    // Build overdue items table
    let overdueTable = '';
    if (data.overdueItems && data.overdueItems.length > 0) {
        overdueTable = `
      <table class="action-table">
        <tr>
          <th>Action ID</th>
          <th>Plant</th>
          <th>Target Date</th>
          <th>Days Overdue</th>
        </tr>
        ${data.overdueItems.slice(0, 10).map(item => `
          <tr>
            <td>${item.actionId}</td>
            <td>${item.plant}</td>
            <td>${formatDateForEmail_(item.targetDate)}</td>
            <td><span class="badge badge-high">${calculateDaysOverdue(item.targetDate)} days</span></td>
          </tr>
        `).join('')}
      </table>
    `;
    }
    const content = `
    <div class="header">
      <h1>📊 Daily Operations Digest</h1>
      <div class="subtitle">${formatDateForEmail_(new Date())} | ASU Process Engineering</div>
    </div>
    
    <div class="content">
      <div class="section">
        <h2 class="section-title">Key Metrics</h2>
        <div style="text-align: center;">
          <div class="stat-box">
            <div class="stat-value">${data.stats.open}</div>
            <div class="stat-label">Open</div>
          </div>
          <div class="stat-box">
            <div class="stat-value" style="color: #e74c3c;">${data.stats.critical}</div>
            <div class="stat-label">Critical</div>
          </div>
          <div class="stat-box">
            <div class="stat-value" style="color: #f39c12;">${data.stats.overdue}</div>
            <div class="stat-label">Overdue</div>
          </div>
          <div class="stat-box">
            <div class="stat-value" style="color: #27ae60;">${data.stats.closureRate}%</div>
            <div class="stat-label">Closure Rate</div>
          </div>
        </div>
      </div>
      
      ${data.criticalItems && data.criticalItems.length > 0 ? `
        <div class="section">
          <h2 class="section-title">🚨 Critical Items (${data.criticalItems.length})</h2>
          ${criticalTable}
        </div>
      ` : ''}
      
      ${data.overdueItems && data.overdueItems.length > 0 ? `
        <div class="section">
          <h2 class="section-title">⏰ Overdue Actions (${data.overdueItems.length})</h2>
          ${overdueTable}
        </div>
      ` : ''}
      
      <a href="${trackerUrl}" class="btn">Open Tracker</a>
    </div>
    
    <div class="footer">
      <p>ASU Process Engineering Tracker | Daily Digest</p>
      <p>Generated: ${formatDateTime(new Date())}</p>
    </div>
  `;
    return getBaseTemplate(content, 'Daily Operations Digest');
}
// ============================================================================
// WEEKLY REPORT TEMPLATE
// ============================================================================
/**
 * Generate weekly report email
 * @param {Object} data - Weekly data
 * @return {string} HTML email
 */
function getWeeklyReportTemplate(data) {
    const trackerUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl();
    const content = `
    <div class="header alert-info">
      <h1>📈 Weekly Performance Report</h1>
      <div class="subtitle">Week of ${formatDateForEmail_(data.weekStart)} | ASU Process Engineering</div>
    </div>
    
    <div class="content">
      <div class="section">
        <h2 class="section-title">Weekly Summary</h2>
        <div style="text-align: center;">
          <div class="stat-box">
            <div class="stat-value">${data.newIssues || 0}</div>
            <div class="stat-label">New Issues</div>
          </div>
          <div class="stat-box">
            <div class="stat-value" style="color: #27ae60;">${data.closedIssues || 0}</div>
            <div class="stat-label">Closed</div>
          </div>
          <div class="stat-box">
            <div class="stat-value">${data.mttr || 0}</div>
            <div class="stat-label">Avg MTTR (days)</div>
          </div>
          <div class="stat-box">
            <div class="stat-value">${data.closureRate || 0}%</div>
            <div class="stat-label">Closure Rate</div>
          </div>
        </div>
      </div>
      
      ${isFeatureEnabled('MULTI_PLANT') && data.byPlant ? `
        <div class="section">
          <h2 class="section-title">Performance by Plant</h2>
          <table class="action-table">
            <tr>
              <th>Plant</th>
              <th>Open</th>
              <th>Closed</th>
              <th>Closure Rate</th>
            </tr>
            ${Object.entries(data.byPlant).map(([plant, stats]) => `
              <tr>
                <td>${plant}</td>
                <td>${stats.open}</td>
                <td>${stats.closed}</td>
                <td>${stats.closureRate}%</td>
              </tr>
            `).join('')}
          </table>
        </div>
      ` : ''}
      
      ${data.highlights && data.highlights.length > 0 ? `
        <div class="section">
          <h2 class="section-title">Key Highlights</h2>
          <ul>
            ${data.highlights.map(h => `<li>${h}</li>`).join('')}
          </ul>
        </div>
      ` : ''}
      
      <a href="${trackerUrl}" class="btn">View Full Report</a>
    </div>
    
    <div class="footer">
      <p>ASU Process Engineering Tracker | Weekly Report</p>
      <p>Generated: ${formatDateTime(new Date())}</p>
    </div>
  `;
    return getBaseTemplate(content, 'Weekly Performance Report');
}
// ============================================================================
// MEETING SUMMARY TEMPLATE
// ============================================================================
/**
 * Get friendly meeting type name from a meeting type code (BW/EM/TR/QR).
 * This helper is used by meeting summary emails.
 *
 * NOTE: Some deployments may only have SOURCE_TYPES or CONFIG.MEETING_TYPES available,
 * so we check both and fall back gracefully.
 * @param {string} meetingTypeCode
 * @return {string}
 */
function getMeetingTypeName(meetingTypeCode) {
    try {
        const code = String(meetingTypeCode || '').trim().toUpperCase();
        if (!code)
            return '';
        // Prefer Phase-2 meeting types config if present
        try {
            if (typeof MEETING_TYPES !== 'undefined' && MEETING_TYPES && MEETING_TYPES[code] && MEETING_TYPES[code].name) {
                return String(MEETING_TYPES[code].name);
            }
        }
        catch (e) { }
        try {
            if (typeof CONFIG !== 'undefined' && CONFIG && CONFIG.MEETING_TYPES && CONFIG.MEETING_TYPES[code] && CONFIG.MEETING_TYPES[code].name) {
                return String(CONFIG.MEETING_TYPES[code].name);
            }
        }
        catch (e) { }
        // Fall back to Source Types if configured there
        try {
            if (typeof SOURCE_TYPES !== 'undefined' && SOURCE_TYPES && SOURCE_TYPES[code] && SOURCE_TYPES[code].name) {
                return String(SOURCE_TYPES[code].name);
            }
        }
        catch (e) { }
        try {
            if (typeof CONFIG !== 'undefined' && CONFIG && CONFIG.SOURCE_TYPES && CONFIG.SOURCE_TYPES[code] && CONFIG.SOURCE_TYPES[code].name) {
                return String(CONFIG.SOURCE_TYPES[code].name);
            }
        }
        catch (e) { }
        // Built-in final fallback
        const fallback = {
            BW: 'Biweekly Meeting',
            EM: 'Emergency',
            TR: 'Training',
            QR: 'Quality Review'
        };
        return fallback[code] || code;
    }
    catch (e) {
        return String(meetingTypeCode || '');
    }
}
/**
 * Generate meeting summary email
 * @param {Object} meeting - Meeting object
 * @param {Array} actions - Actions from the meeting
 * @return {string} HTML email
 */
function getMeetingSummaryTemplate(meeting, actions, openActions) {
    const trackerUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl();
    const safeActions = Array.isArray(actions) ? actions : [];
    const safeOpenActions = Array.isArray(openActions) ? openActions : [];
    const esc = (v) => {
        const s = String(v === null || v === undefined ? '' : v);
        return s
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&#39;');
    };
    const attendeesText = Array.isArray(meeting && meeting.attendees)
        ? meeting.attendees.map(a => String(a)).join(', ')
        : String(meeting && meeting.attendees ? meeting.attendees : '');
    // Notes should be notes only. For back-compat, strip any embedded Outage/TAR block from older runs.
    const notesRaw = (function () {
        try {
            const raw = meeting && meeting.notes ? String(meeting.notes) : '';
            if (!raw)
                return '';
            const idx = raw.indexOf('Outage/TAR Planning:');
            return idx >= 0 ? raw.substring(0, idx).trim() : raw;
        }
        catch (e) {
            return meeting && meeting.notes ? String(meeting.notes) : '';
        }
    })();
    const notesHtml = esc(notesRaw).replace(/\n/g, '<br>');
    const tarRaw = meeting && meeting.outageTarPlanning ? String(meeting.outageTarPlanning) : '';
    // Parse structured TAR payload if present: {"version":1,"tarPlans":[...]}
    const tarPlans = (function () {
        try {
            const s = String(tarRaw || '').trim();
            if (!s)
                return [];
            const parsed = JSON.parse(s);
            if (Array.isArray(parsed))
                return parsed;
            if (parsed && typeof parsed === 'object' && Array.isArray(parsed.tarPlans))
                return parsed.tarPlans;
            return [];
        }
        catch (e) {
            return [];
        }
    })();
    const tarHtml = (function () {
        try {
            if (tarPlans && tarPlans.length)
                return '';
            return esc(tarRaw).replace(/\n/g, '<br>');
        }
        catch (e) {
            return esc(tarRaw).replace(/\n/g, '<br>');
        }
    })();
    const renderActionCards = (list, opts) => {
        const max = opts && opts.max ? Number(opts.max) : 50;
        const titleField = opts && opts.titleField ? String(opts.titleField) : 'issueDescription';
        const showTag = !!(opts && opts.showTag);
        const items = Array.isArray(list) ? list.slice(0, max) : [];
        if (!items.length)
            return '<p>No items.</p>';
        return `
      ${items.map(action => `
        <div class="card">
          <div class="card-header">
            <div class="card-title">${esc(action.actionId || '')}${showTag && action.systemTag ? (' • ' + esc(action.systemTag)) : ''}</div>
            ${action.priority ? (() => {
            const p = String(action.priority || '').trim().toLowerCase();
            const cls = p === 'critical' ? 'badge badge-critical' :
                p === 'high' ? 'badge badge-high' :
                    p === 'medium' ? 'badge badge-medium' :
                        p === 'low' ? 'badge badge-low' :
                            'badge';
            return `<div class="${cls}">${esc(action.priority)}</div>`;
        })() : ''}
          </div>
          <div class="card-body">
            <div class="card-row"><strong>Issue:</strong> ${esc(truncateForEmail_(action[titleField] || action.description || '', 180))}</div>
            ${action.category ? `<div class="card-row"><strong>Category:</strong> ${esc(action.category)}</div>` : ''}
            ${action.responsible ? `<div class="card-row"><strong>Responsible:</strong> ${esc(action.responsible)}</div>` : ''}
            ${(action.targetDate || action.targetDateDisplay) ? `<div class="card-row"><strong>Target Date:</strong> ${formatDateForEmail_(action.targetDateDisplay || action.targetDate)}</div>` : ''}
            ${action.status ? `<div class="card-row"><strong>Status:</strong> ${esc(action.status)}</div>` : ''}
            ${action.isOverdue ? `<div class="card-row"><strong>Overdue:</strong> Yes</div>` : ''}
          </div>
        </div>
      `).join('')}
    `;
    };
    const meetingTypeName = (typeof getMeetingTypeName === 'function')
        ? getMeetingTypeName(meeting && meeting.meetingType)
        : String(meeting && meeting.meetingType ? meeting.meetingType : '');
    const content = `
    <div class="header">
      <h1>📋 Meeting Summary</h1>
      <div class="subtitle">${esc(meetingTypeName)} | ${esc(meeting.plant)} | ${formatDateForEmail_(meeting.meetingDate)}</div>
    </div>
    
    <div class="content">
      <div class="section">
        <h2 class="section-title">Meeting Details</h2>
        <table style="width: 100%;">
          <tr>
            <td style="padding: 8px 0;"><strong>Meeting ID:</strong></td>
            <td>${esc(meeting.meetingId)}</td>
          </tr>
          <tr>
            <td style="padding: 8px 0;"><strong>Plant:</strong></td>
            <td>${esc(meeting.plant)}${meeting && meeting.zone ? (' (' + esc(meeting.zone) + ' Zone)') : ''}</td>
          </tr>
          <tr>
            <td style="padding: 8px 0;"><strong>Type:</strong></td>
            <td>${meetingTypeName}</td>
          </tr>
          ${meeting && meeting.duration ? `
            <tr>
              <td style="padding: 8px 0;"><strong>Duration:</strong></td>
              <td>${esc(meeting.duration)} minutes</td>
            </tr>
          ` : ''}
          <tr>
            <td style="padding: 8px 0;"><strong>Attendees:</strong></td>
            <td>${esc(attendeesText)}</td>
          </tr>
          ${meeting && meeting.agendaTopics ? `
            <tr>
              <td style="padding: 8px 0;"><strong>Agenda:</strong></td>
              <td>${esc(meeting.agendaTopics)}</td>
            </tr>
          ` : ''}
          ${meeting && meeting.safetyMoment ? `
            <tr>
              <td style="padding: 8px 0;"><strong>Safety Moment:</strong></td>
              <td>${esc(meeting.safetyMoment)}</td>
            </tr>
          ` : ''}
        </table>
      </div>
      
      <div class="section">
        <h2 class="section-title">Actions Recorded (${safeActions.length})</h2>
        ${renderActionCards(safeActions, { max: 50, titleField: 'issueDescription', showTag: false })}
      </div>

      <div class="section">
        <h2 class="section-title">Open Actions (Top ${Math.min(50, safeOpenActions.length)})</h2>
        ${renderActionCards(safeOpenActions, { max: 50, titleField: 'description', showTag: true })}
      </div>
      
      ${notesRaw ? `
        <div class="section">
          <h2 class="section-title">Meeting Notes</h2>
          <p>${notesHtml}</p>
        </div>
      ` : ''}

      ${tarRaw ? `
        <div class="section">
          <h2 class="section-title">Outage / TAR Planning</h2>
          ${tarPlans && tarPlans.length ? `
            ${tarPlans.map((p, idx) => `
              <div class="card">
                <div class="card-header">
                  <div class="card-title">${esc((p && p.type) ? p.type : 'TAR/Outage')}${p && p.name ? (' • ' + esc(p.name)) : ''}</div>
                  <div class="badge">#${idx + 1}</div>
                </div>
                <div class="card-body">
                  ${(p && (p.start || p.end)) ? `<div class="card-row"><strong>Window:</strong> ${esc(p.start || '-')} → ${esc(p.end || '-')}</div>` : ''}
                  ${(p && p.notes) ? `<div class="card-row"><strong>Notes:</strong> ${esc(truncateForEmail_(p.notes, 220))}</div>` : ''}
                  ${(p && Array.isArray(p.actionIds) && p.actionIds.length) ? `<div class="card-row"><strong>Action Items:</strong> ${esc(p.actionIds.join(', '))}</div>` : ''}
                </div>
              </div>
            `).join('')}
          ` : `
            <p>${tarHtml}</p>
          `}
        </div>
      ` : ''}
      
      <a href="${trackerUrl}" class="btn">View in Tracker</a>
    </div>
    
    <div class="footer">
      <p>ASU Process Engineering Tracker | Meeting Summary</p>
      <p>Generated: ${formatDateTimeForEmail_(new Date())}</p>
    </div>
  `;
    return getBaseTemplate(content, `Meeting Summary - ${meeting.meetingId}`);
}
// ============================================================================
// UTILITY FUNCTIONS
// ============================================================================
/**
 * Format date for display
 * @param {Date|string} date - Date to format
 * @return {string} Formatted date
 */
function formatDateForEmail_(date) {
    if (!date)
        return 'N/A';
    const d = new Date(date);
    return Utilities.formatDate(d, CONFIG.SYSTEM.TIMEZONE, 'MMM dd, yyyy');
}
/**
 * Format date and time for display
 * @param {Date|string} date - Date to format
 * @return {string} Formatted datetime
 */
function formatDateTimeForEmail_(date) {
    if (!date)
        return 'N/A';
    const d = new Date(date);
    return Utilities.formatDate(d, CONFIG.SYSTEM.TIMEZONE, 'MMM dd, yyyy h:mm a z');
}
/**
 * Truncate text to specified length
 * @param {string} text - Text to truncate
 * @param {number} maxLength - Maximum length
 * @return {string} Truncated text
 */
function truncateForEmail_(text, maxLength) {
    if (!text)
        return '';
    if (text.length <= maxLength)
        return text;
    return text.substring(0, maxLength - 3) + '...';
}
/**
 * Calculate days overdue
 * @param {Date|string} targetDate - Target date
 * @return {number} Days overdue (negative if not yet due)
 */
function calculateDaysOverdue(targetDate) {
    if (!targetDate)
        return 0;
    const target = new Date(targetDate);
    target.setHours(0, 0, 0, 0);
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    return Math.round((today - target) / (1000 * 60 * 60 * 24));
}
// ============================================================================
// EMAIL SENDING WRAPPERS
// ============================================================================
/**
 * Send critical alert
 * @param {Object} action - Action that triggered alert
 * @param {string} alertType - Type of alert
 */
function sendCriticalAlert(action, alertType) {
    if (!isFeatureEnabled('CRITICAL_DETECTION'))
        return;
    const html = getCriticalAlertTemplate(action, alertType);
    const subject = `🚨 [${alertType}] ${action.actionId} - ${action.plant}`;
    sendEmail({
        to: CONFIG.EMAIL.ESCALATION_LIST.join(','),
        cc: CONFIG.EMAIL.DISTRIBUTION_LIST.join(','),
        subject: subject,
        htmlBody: html
    });
}
/**
 * Send daily digest
 * @param {Object} data - Digest data
 */
function sendDailyDigest(data) {
    if (!isFeatureEnabled('DAILY_DIGEST'))
        return;
    const html = getDailyDigestTemplate(data);
    const subject = `📊 Daily Operations Digest - ${formatDateForEmail_(new Date())}`;
    sendEmail({
        to: CONFIG.EMAIL.DISTRIBUTION_LIST.join(','),
        subject: subject,
        htmlBody: html
    });
}
/**
 * Send meeting summary
 * @param {Object} meeting - Meeting object
 * @param {Array} actions - Actions from meeting
 */
function sendMeetingSummary(meeting, actions) {
    if (!isFeatureEnabled('EMAIL_ALERTS'))
        return;
    const html = getMeetingSummaryTemplate(meeting, actions);
    const subject = `📋 Meeting Summary - ${meeting.meetingId} | ${meeting.plant}`;
    sendEmail({
        to: CONFIG.EMAIL.DISTRIBUTION_LIST.join(','),
        subject: subject,
        htmlBody: html
    });
}
// ============================================================================
// TEST FUNCTION
// ============================================================================
function testEmailTemplates() {
    console.log('=== EMAIL TEMPLATES TEST ===');
    // Test critical alert template
    const testAction = {
        actionId: 'E-BOZR-25-0001',
        plant: 'Bozrah',
        zone: 'East',
        systemTag: 'N2-COMP-01',
        category: 'Equipment Failure',
        productionRisk: 'Critical',
        productionImpact: 'Major',
        issueDescription: 'Test critical issue for email template testing',
        immediateAction: 'Monitoring closely',
        responsible: 'Test Engineer',
        targetDate: new Date()
    };
    const criticalHtml = getCriticalAlertTemplate(testAction, 'SAFETY');
    console.log('Critical alert template generated:', criticalHtml.length, 'chars');
    // Test daily digest template
    const testData = {
        stats: { open: 25, critical: 3, overdue: 5, closureRate: 78 },
        criticalItems: [testAction],
        overdueItems: [testAction]
    };
    const digestHtml = getDailyDigestTemplate(testData);
    console.log('Daily digest template generated:', digestHtml.length, 'chars');
    console.log('\n=== TEST COMPLETE ===');
}
