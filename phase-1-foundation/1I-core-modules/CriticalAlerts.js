/**
 * ============================================================================
 * CRITICALALERTS.GS - INTELLIGENT ALERT DETECTION MODULE
 * ============================================================================
 * ASU Process Engineering Tracker v2.0
 *
 * Automatic detection and alerting for:
 * - Critical safety issues
 * - Major production impacts
 * - Overdue actions
 * - Repeat failures
 * - Approaching deadlines
 *
 * @version 2.0.0
 * @requires Config.gs, Schema.gs, DataAccess.gs, EmailTemplates.gs
 * ============================================================================
 */
// ============================================================================
// CRITICAL ITEM DETECTION
// ============================================================================
/**
 * Check all critical items and trigger appropriate alerts
 * This is the main entry point, typically called by a trigger
 * @return {Object} Check results
 */
function checkCriticalItems() {
    if (!isFeatureEnabled('CRITICAL_DETECTION')) {
        logMessage('INFO', 'Critical detection disabled');
        return { enabled: false };
    }
    const results = {
        timestamp: new Date(),
        criticalSafety: [],
        criticalProduction: [],
        overdue: [],
        repeatFailures: [],
        approachingDeadlines: [],
        alertsSent: 0,
        error: null
    };
    try {
        // Get all active actions
        const actions = getAllActions();
        const activeActions = actions.filter(a => a.status !== 'Closed' && a.status !== 'Cancelled');
        // Check each action
        activeActions.forEach(action => {
            // Critical production risk check
            if (isCriticalProductionRisk(action)) {
                results.criticalSafety.push(action);
            }
            // Critical production check
            if (isCriticalProduction(action)) {
                results.criticalProduction.push(action);
            }
            // Overdue check
            if (isOverdue(action)) {
                results.overdue.push(action);
            }
            // Approaching deadline check
            if (isApproachingDeadline(action)) {
                results.approachingDeadlines.push(action);
            }
        });
        // Check repeat failures (requires system tag analysis)
        results.repeatFailures = checkRepeatFailures(activeActions);
        // Send alerts for new critical items
        results.alertsSent = processAlerts(results);
        logMessage('INFO', 'Critical check complete', {
            safety: results.criticalSafety.length,
            production: results.criticalProduction.length,
            overdue: results.overdue.length,
            repeatFailures: results.repeatFailures.length,
            alertsSent: results.alertsSent
        });
    }
    catch (error) {
        logMessage('ERROR', 'Critical check failed', { error: error.message });
        results.error = error.message;
    }
    return results;
}
/**
 * Check if action has critical production risk
 * @param {Object} action - Action to check
 * @return {boolean} True if critical production risk
 */
function isCriticalProductionRisk(action) {
    const criticalLevels = ['High', 'Critical'];
    return criticalLevels.includes(action.productionRisk);
}
/**
 * Check if action has critical production impact
 * @param {Object} action - Action to check
 * @return {boolean} True if critical production
 */
function isCriticalProduction(action) {
    const criticalLevels = ['Major', 'Critical'];
    return criticalLevels.includes(action.productionImpact);
}
/**
 * Check if action is overdue
 * @param {Object} action - Action to check
 * @return {boolean} True if overdue
 */
function isOverdue(action) {
    if (!action.targetDate)
        return false;
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const targetDate = new Date(action.targetDate);
    targetDate.setHours(0, 0, 0, 0);
    return targetDate < today;
}
/**
 * Check if action is approaching deadline
 * @param {Object} action - Action to check
 * @return {boolean} True if approaching deadline
 */
function isApproachingDeadline(action) {
    if (!action.targetDate)
        return false;
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const targetDate = new Date(action.targetDate);
    targetDate.setHours(0, 0, 0, 0);
    const warningDays = CONFIG.THRESHOLDS.OVERDUE_WARNING;
    const warningDate = new Date(today);
    warningDate.setDate(warningDate.getDate() + warningDays);
    // Within warning window but not yet overdue
    return targetDate <= warningDate && targetDate >= today;
}
/**
 * Check for repeat failures by system tag
 * @param {Array} actions - Array of active actions
 * @return {Array} Array of repeat failure objects
 */
function checkRepeatFailures(actions) {
    const systemTagCounts = {};
    const repeatFailures = [];
    // Count occurrences by system tag
    actions.forEach(action => {
        if (action.systemTag) {
            if (!systemTagCounts[action.systemTag]) {
                systemTagCounts[action.systemTag] = {
                    tag: action.systemTag,
                    plant: action.plant,
                    count: 0,
                    actions: []
                };
            }
            systemTagCounts[action.systemTag].count++;
            systemTagCounts[action.systemTag].actions.push(action);
        }
    });
    // Find repeat failures exceeding threshold
    const threshold = CONFIG.THRESHOLDS.REPEAT_FAILURE_LIMIT;
    for (let tag in systemTagCounts) {
        if (systemTagCounts[tag].count >= threshold) {
            repeatFailures.push(systemTagCounts[tag]);
        }
    }
    return repeatFailures;
}
// ============================================================================
// ALERT PROCESSING
// ============================================================================
/**
 * Process and send alerts for detected issues
 * Avoids duplicate alerts using script properties
 * @param {Object} results - Check results
 * @return {number} Number of alerts sent
 */
function processAlerts(results) {
    let alertCount = 0;
    const props = PropertiesService.getScriptProperties();
    const today = Utilities.formatDate(new Date(), CONFIG.SYSTEM.TIMEZONE, 'yyyy-MM-dd');
    // Process critical safety alerts
    results.criticalSafety.forEach(action => {
        const alertKey = `ALERT_SAFETY_${action.actionId}_${today}`;
        if (!props.getProperty(alertKey)) {
            sendCriticalAlert(action, 'SAFETY');
            props.setProperty(alertKey, 'sent');
            alertCount++;
        }
    });
    // Process critical production alerts
    results.criticalProduction.forEach(action => {
        // Don't double-alert if already sent for safety
        if (results.criticalSafety.find(a => a.actionId === action.actionId))
            return;
        const alertKey = `ALERT_PRODUCTION_${action.actionId}_${today}`;
        if (!props.getProperty(alertKey)) {
            sendCriticalAlert(action, 'PRODUCTION');
            props.setProperty(alertKey, 'sent');
            alertCount++;
        }
    });
    // Process overdue alerts (once per action per day)
    results.overdue.forEach(action => {
        const alertKey = `ALERT_OVERDUE_${action.actionId}_${today}`;
        if (!props.getProperty(alertKey)) {
            sendCriticalAlert(action, 'OVERDUE');
            props.setProperty(alertKey, 'sent');
            alertCount++;
        }
    });
    // Process repeat failure alerts (once per system tag per day)
    results.repeatFailures.forEach(failure => {
        const alertKey = `ALERT_REPEAT_${failure.tag}_${today}`;
        if (!props.getProperty(alertKey)) {
            sendRepeatFailureAlert(failure);
            props.setProperty(alertKey, 'sent');
            alertCount++;
        }
    });
    return alertCount;
}
/**
 * Send repeat failure alert
 * @param {Object} failure - Repeat failure object
 */
function sendRepeatFailureAlert(failure) {
    if (!isFeatureEnabled('EMAIL_ALERTS'))
        return;
    const trackerUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl();
    const html = `
    <!DOCTYPE html>
    <html>
    <head>
      <style>
        body { font-family: Arial, sans-serif; line-height: 1.6; color: #333; }
        .container { max-width: 600px; margin: 20px auto; padding: 20px; }
        .header { background: #f39c12; color: white; padding: 20px; border-radius: 8px 8px 0 0; }
        .content { background: white; padding: 20px; border: 1px solid #ddd; border-top: none; }
        .stat { font-size: 32px; font-weight: bold; color: #e74c3c; }
        .btn { display: inline-block; padding: 10px 20px; background: #3498db; color: white; text-decoration: none; border-radius: 5px; }
      </style>
    </head>
    <body>
      <div class="container">
        <div class="header">
          <h1>🔄 Repeat Failure Detected</h1>
        </div>
        <div class="content">
          <p><strong>System Tag:</strong> ${failure.tag}</p>
          <p><strong>Plant:</strong> ${failure.plant}</p>
          <p class="stat">${failure.count} occurrences</p>
          
          <h3>Recent Actions:</h3>
          <ul>
            ${failure.actions.slice(0, 5).map(a => `
              <li>${a.actionId}: ${a.issueDescription.substring(0, 50)}...</li>
            `).join('')}
          </ul>
          
          <p>This system has exceeded the repeat failure threshold of ${CONFIG.THRESHOLDS.REPEAT_FAILURE_LIMIT}.</p>
          <p>Engineering review is recommended.</p>
          
          <p><a href="${trackerUrl}" class="btn">View in Tracker</a></p>
        </div>
      </div>
    </body>
    </html>
  `;
    sendEmail({
        to: CONFIG.EMAIL.ESCALATION_LIST.join(','),
        cc: CONFIG.EMAIL.DISTRIBUTION_LIST.join(','),
        subject: `🔄 Repeat Failure: ${failure.tag} - ${failure.count} occurrences`,
        htmlBody: html
    });
}
// ============================================================================
// SAFETY ALERT CHECK
// ============================================================================
/**
 * Check for safety alerts and notify safety team
 */
function checkSafetyAlerts() {
    const actions = getAllActions();
    const safetyIssues = actions.filter(action => {
        if (action.status === 'Closed' || action.status === 'Cancelled')
            return false;
        return ['High', 'Critical'].includes(action.productionRisk);
    });
    if (safetyIssues.length > 0) {
        const html = buildSafetyAlertSummary(safetyIssues);
        sendEmail({
            to: CONFIG.EMAIL.SAFETY_ALERTS.join(','),
            cc: CONFIG.EMAIL.ESCALATION_LIST.join(','),
            subject: `⚠️ Safety Alert Summary: ${safetyIssues.length} Active Issues`,
            htmlBody: html
        });
        logMessage('INFO', 'Safety alert summary sent', { count: safetyIssues.length });
    }
    return safetyIssues;
}
/**
 * Build safety alert summary HTML
 * @param {Array} issues - Safety issues
 * @return {string} HTML content
 */
function buildSafetyAlertSummary(issues) {
    const trackerUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl();
    const criticalIssues = issues.filter(i => i.productionRisk === 'Critical');
    const highIssues = issues.filter(i => i.productionRisk === 'High');
    return `
    <!DOCTYPE html>
    <html>
    <head>
      <style>
        body { font-family: Arial, sans-serif; line-height: 1.6; }
        .container { max-width: 650px; margin: 20px auto; }
        .header { background: #c0392b; color: white; padding: 20px; border-radius: 8px 8px 0 0; }
        .content { background: white; padding: 20px; border: 1px solid #ddd; }
        table { width: 100%; border-collapse: collapse; margin: 15px 0; }
        th { background: #34495e; color: white; padding: 10px; text-align: left; }
        td { padding: 10px; border-bottom: 1px solid #ecf0f1; }
        .badge-critical { background: #e74c3c; color: white; padding: 3px 8px; border-radius: 12px; }
        .badge-high { background: #f39c12; color: white; padding: 3px 8px; border-radius: 12px; }
        .btn { display: inline-block; padding: 10px 20px; background: #3498db; color: white; text-decoration: none; border-radius: 5px; margin-top: 15px; }
      </style>
    </head>
    <body>
      <div class="container">
        <div class="header">
          <h1>⚠️ Safety Alert Summary</h1>
          <p>${issues.length} Active Safety Issues</p>
        </div>
        <div class="content">
          ${criticalIssues.length > 0 ? `
            <h3>🚨 Critical Safety Issues (${criticalIssues.length})</h3>
            <table>
              <tr><th>Action ID</th><th>Plant</th><th>Issue</th><th>Responsible</th></tr>
              ${criticalIssues.map(i => `
                <tr>
                  <td>${i.actionId}</td>
                  <td>${i.plant}</td>
                  <td>${i.issueDescription.substring(0, 50)}...</td>
                  <td>${i.responsible}</td>
                </tr>
              `).join('')}
            </table>
          ` : ''}
          
          ${highIssues.length > 0 ? `
            <h3>⚠️ High Risk Issues (${highIssues.length})</h3>
            <table>
              <tr><th>Action ID</th><th>Plant</th><th>Issue</th><th>Target Date</th></tr>
              ${highIssues.map(i => `
                <tr>
                  <td>${i.actionId}</td>
                  <td>${i.plant}</td>
                  <td>${i.issueDescription.substring(0, 50)}...</td>
                  <td>${formatDate(i.targetDate)}</td>
                </tr>
              `).join('')}
            </table>
          ` : ''}
          
          <p><a href="${trackerUrl}" class="btn">Open Tracker</a></p>
        </div>
      </div>
    </body>
    </html>
  `;
}
// ============================================================================
// DAILY HEALTH CHECK
// ============================================================================
/**
 * Run daily health check (called by trigger)
 * Combines all checks and sends consolidated digest if needed
 */
function dailyHealthCheck() {
    logMessage('INFO', 'Running daily health check');
    // Check critical items
    const criticalResults = checkCriticalItems();
    // Check MOC follow-ups (2-week alerts for missing MOC numbers)
    let mocFollowUps = [];
    try {
        mocFollowUps = checkMocFollowUps();
        logMessage('INFO', `MOC follow-ups due: ${mocFollowUps.length}`);
    }
    catch (e) {
        logMessage('ERROR', 'MOC follow-up check failed: ' + e.message);
    }
    // Check RCA follow-ups (overdue RCAs)
    let rcaFollowUps = [];
    try {
        rcaFollowUps = checkRcaFollowUps();
        logMessage('INFO', `RCA follow-ups due: ${rcaFollowUps.length}`);
    }
    catch (e) {
        logMessage('ERROR', 'RCA follow-up check failed: ' + e.message);
    }
    // Build daily digest data
    const stats = getActionStatistics();
    const digestData = {
        stats: stats,
        criticalItems: getCriticalActions(),
        overdueItems: getOverdueActions(),
        mocFollowUps: mocFollowUps,
        rcaFollowUps: rcaFollowUps,
        newItems: [] // Would need date filtering to implement
    };
    // Send daily digest if enabled and there are issues
    if (isFeatureEnabled('DAILY_DIGEST')) {
        if (stats.critical > 0 || stats.overdue > 0 || mocFollowUps.length > 0 || rcaFollowUps.length > 0) {
            sendDailyDigest(digestData);
            logMessage('INFO', 'Daily digest sent');
        }
    }
    return {
        criticalResults: criticalResults,
        digestData: digestData,
        mocFollowUps: mocFollowUps,
        rcaFollowUps: rcaFollowUps
    };
}
// ============================================================================
// CLEAN UP OLD ALERT MARKERS
// ============================================================================
/**
 * Clean up old alert markers from script properties
 * Run periodically to prevent property storage from growing indefinitely
 */
function cleanupOldAlertMarkers() {
    const props = PropertiesService.getScriptProperties();
    const keys = props.getKeys();
    const today = new Date();
    const cutoffDate = new Date(today);
    cutoffDate.setDate(cutoffDate.getDate() - 7); // Keep 7 days of markers
    let cleaned = 0;
    keys.forEach(key => {
        if (key.startsWith('ALERT_')) {
            // Extract date from key (format: ALERT_TYPE_ID_YYYY-MM-DD)
            const parts = key.split('_');
            const dateStr = parts[parts.length - 1];
            if (dateStr.match(/^\d{4}-\d{2}-\d{2}$/)) {
                const markerDate = new Date(dateStr);
                if (markerDate < cutoffDate) {
                    props.deleteProperty(key);
                    cleaned++;
                }
            }
        }
    });
    logMessage('INFO', `Cleaned up ${cleaned} old alert markers`);
    return cleaned;
}
// ============================================================================
// OPTIONAL PHASE 2 FOLLOW-UP CHECKS (SAFE FALLBACKS)
// ============================================================================
/**
 * Phase-2 optional: return MOC follow-ups that need attention.
 * If the enterprise MOC module isn't installed, return an empty list.
 * @return {Array}
 */
function checkMocFollowUps() {
    try {
        const fn = globalThis.getMocFollowUpsDue;
        if (typeof fn === 'function')
            return fn();
    }
    catch (e) { }
    return [];
}
/**
 * Phase-2 optional: return RCA follow-ups that need attention.
 * If the enterprise RCA module isn't installed, return an empty list.
 * @return {Array}
 */
function checkRcaFollowUps() {
    try {
        const fn = globalThis.getRcaFollowUpsDue;
        if (typeof fn === 'function')
            return fn();
    }
    catch (e) { }
    return [];
}
// ============================================================================
// TEST FUNCTION
// ============================================================================
function testCriticalAlerts() {
    console.log('=== CRITICAL ALERTS TEST ===');
    // Test critical check
    const results = checkCriticalItems();
    console.log('Check results:', JSON.stringify(results, null, 2));
    // Test individual checks
    const testAction = {
        actionId: 'E-BOZR-25-TEST',
        productionRisk: 'Critical',
        productionImpact: 'Major',
        targetDate: new Date(Date.now() - 86400000), // Yesterday
        status: 'Open'
    };
    console.log('Is critical production risk:', isCriticalProductionRisk(testAction));
    console.log('Is critical production:', isCriticalProduction(testAction));
    console.log('Is overdue:', isOverdue(testAction));
    console.log('\n=== TEST COMPLETE ===');
}
