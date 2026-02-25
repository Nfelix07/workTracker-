/**
 * ============================================================================
 * TRIGGERMANAGEMENT.GS - AUTOMATED TRIGGER MODULE
 * ============================================================================
 * ASU Process Engineering Tracker v2.0
 *
 * Manages time-based and event-based triggers for:
 * - Daily health checks
 * - Weekly reports
 * - Critical item monitoring
 * - Cleanup tasks
 *
 * @version 2.0.0
 * @requires Config.gs
 * ============================================================================
 */
// ============================================================================
// TRIGGER SETUP
// ============================================================================
/**
 * Set up all automated triggers
 * Called during initial setup or to reset triggers
 */
function setupTriggers() {
    if (!isFeatureEnabled('AUTOMATED_TRIGGERS')) {
        logMessage('INFO', 'Automated triggers disabled');
        return { enabled: false };
    }
    // First, remove any existing triggers to avoid duplicates
    removeAllTriggers();
    const triggers = [];
    try {
        // Daily health check at 6 AM
        if (isFeatureEnabled('DAILY_DIGEST') || isFeatureEnabled('CRITICAL_DETECTION')) {
            const dailyTrigger = ScriptApp.newTrigger('dailyHealthCheck')
                .timeBased()
                .everyDays(1)
                .atHour(6)
                .inTimezone(CONFIG.SYSTEM.TIMEZONE)
                .create();
            triggers.push({ name: 'dailyHealthCheck', id: dailyTrigger.getUniqueId() });
        }
        // Weekly report on Monday at 7 AM
        if (isFeatureEnabled('WEEKLY_REPORTS')) {
            const weeklyTrigger = ScriptApp.newTrigger('generateWeeklyReport')
                .timeBased()
                .onWeekDay(ScriptApp.WeekDay.MONDAY)
                .atHour(7)
                .inTimezone(CONFIG.SYSTEM.TIMEZONE)
                .create();
            triggers.push({ name: 'generateWeeklyReport', id: weeklyTrigger.getUniqueId() });
        }
        // Hourly critical check (if enabled)
        if (isFeatureEnabled('CRITICAL_DETECTION')) {
            const hourlyTrigger = ScriptApp.newTrigger('checkCriticalItems')
                .timeBased()
                .everyHours(1)
                .create();
            triggers.push({ name: 'checkCriticalItems', id: hourlyTrigger.getUniqueId() });
        }
        // Weekly cleanup on Sunday at 2 AM
        const cleanupTrigger = ScriptApp.newTrigger('weeklyCleanup')
            .timeBased()
            .onWeekDay(ScriptApp.WeekDay.SUNDAY)
            .atHour(2)
            .inTimezone(CONFIG.SYSTEM.TIMEZONE)
            .create();
        triggers.push({ name: 'weeklyCleanup', id: cleanupTrigger.getUniqueId() });
        logMessage('INFO', 'Triggers set up successfully', { count: triggers.length });
        return {
            success: true,
            triggers: triggers
        };
    }
    catch (error) {
        logMessage('ERROR', 'Failed to set up triggers', { error: error.message });
        return {
            success: false,
            error: error.message
        };
    }
}
/**
 * Remove all project triggers
 */
function removeAllTriggers() {
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(trigger => {
        ScriptApp.deleteTrigger(trigger);
    });
    logMessage('INFO', `Removed ${triggers.length} triggers`);
    return triggers.length;
}
/**
 * List all current triggers
 * @return {Array} Array of trigger info objects
 */
function listTriggers() {
    const triggers = ScriptApp.getProjectTriggers();
    return triggers.map(trigger => ({
        id: trigger.getUniqueId(),
        handlerFunction: trigger.getHandlerFunction(),
        eventType: trigger.getEventType().toString(),
        triggerSource: trigger.getTriggerSource().toString()
    }));
}
// ============================================================================
// SCHEDULED TASK FUNCTIONS
// ============================================================================
/**
 * Generate weekly report
 * Called by weekly trigger
 */
function generateWeeklyReport() {
    if (!isFeatureEnabled('WEEKLY_REPORTS')) {
        logMessage('INFO', 'Weekly reports disabled');
        return;
    }
    try {
        const resolveDate = (value) => {
            if (!value)
                return null;
            if (value instanceof Date)
                return isNaN(value.getTime()) ? null : value;
            const d = new Date(value);
            return isNaN(d.getTime()) ? null : d;
        };
        // Get statistics
        const stats = getActionStatistics();
        const mttr = calculateMTTR();
        // Calculate week boundaries
        const now = new Date();
        const weekStart = new Date(now);
        weekStart.setDate(weekStart.getDate() - 7);
        // Get actions from the past week
        const allActions = getAllActions();
        const weekActions = allActions.filter(action => {
            const actionDate = resolveDate(action.dateEntered || action.meetingDate);
            return actionDate && actionDate >= weekStart && actionDate <= now;
        });
        // Count new and closed this week
        const newThisWeek = weekActions.length;
        const closedThisWeek = allActions.filter(a => a.status === 'Closed' &&
            a.completionDate &&
            resolveDate(a.completionDate) >= weekStart).length;
        // Meetings this week (from Meeting Log)
        let meetingsThisWeek = 0;
        try {
            const meetings = (typeof getAllMeetings === 'function') ? getAllMeetings() : [];
            meetingsThisWeek = meetings.filter(m => {
                const meetingDate = resolveDate(m.meetingDate);
                return meetingDate && meetingDate >= weekStart && meetingDate <= now;
            }).length;
        }
        catch (e) { }
        // Build by-plant breakdown
        const byPlant = {};
        if (isFeatureEnabled('MULTI_PLANT')) {
            getActivePlantNames().forEach(plant => {
                const plantStats = getActionStatistics({ plant });
                byPlant[plant] = {
                    open: plantStats.open,
                    closed: plantStats.closed,
                    closureRate: plantStats.closureRate
                };
            });
        }
        // Generate highlights
        const highlights = [];
        if (stats.critical > 0) {
            highlights.push(`⚠️ ${stats.critical} critical items require attention`);
        }
        if (stats.overdue > 0) {
            highlights.push(`⏰ ${stats.overdue} actions are overdue`);
        }
        if (meetingsThisWeek > 0) {
            highlights.push(`Meetings logged this week: ${meetingsThisWeek}`);
        }
        const closureRateTarget = (CONFIG && CONFIG.KPI && typeof CONFIG.KPI.closureRateTarget === 'number')
            ? CONFIG.KPI.closureRateTarget
            : 85;
        if (stats.closureRate >= closureRateTarget) {
            highlights.push(`Closure rate (${stats.closureRate}%) meets target`);
        }
        else {
            highlights.push(`Closure rate (${stats.closureRate}%) below target of ${closureRateTarget}%`);
        }
        // Build report data
        const reportData = {
            weekStart: weekStart,
            weekEnd: now,
            newIssues: newThisWeek,
            closedIssues: closedThisWeek,
            mttr: mttr,
            closureRate: stats.closureRate,
            byPlant: byPlant,
            highlights: highlights,
            stats: stats
        };
        // Send report
        const html = getWeeklyReportTemplate(reportData);
        sendEmail({
            to: CONFIG.EMAIL.DISTRIBUTION_LIST.join(','),
            cc: CONFIG.EMAIL.ESCALATION_LIST.join(','),
            subject: `📈 Weekly Performance Report - Week of ${formatDate(weekStart)}`,
            htmlBody: html
        });
        logMessage('INFO', 'Weekly report generated and sent');
        return reportData;
    }
    catch (error) {
        logMessage('ERROR', 'Failed to generate weekly report', { error: error.message });
    }
}
/**
 * Weekly cleanup tasks
 * Called by weekly trigger
 */
function weeklyCleanup() {
    logMessage('INFO', 'Running weekly cleanup');
    try {
        // Clean up old alert markers
        const alertsCleared = cleanupOldAlertMarkers();
        // Clean up old sequence counters (older than 1 year)
        const sequencesCleared = cleanupOldSequences();
        // Archive old closed actions (optional)
        // const archived = archiveOldActions();
        logMessage('INFO', 'Weekly cleanup complete', {
            alertsCleared,
            sequencesCleared
        });
        return {
            alertsCleared,
            sequencesCleared
        };
    }
    catch (error) {
        logMessage('ERROR', 'Weekly cleanup failed', { error: error.message });
    }
}
/**
 * Clean up old sequence counters
 * @return {number} Number of sequences cleaned
 */
function cleanupOldSequences() {
    const props = PropertiesService.getScriptProperties();
    const keys = props.getKeys();
    const currentYear = new Date().getFullYear().toString().slice(-2);
    const lastYear = (new Date().getFullYear() - 1).toString().slice(-2);
    let cleaned = 0;
    keys.forEach(key => {
        if (key.startsWith('ACTION_SEQ_') || key.startsWith('MTG_SEQ_') || key.startsWith('MOC_SEQ_')) {
            // Check if sequence is from more than 1 year ago
            const yearMatch = key.match(/_(\d{2})(?:_|$)/);
            if (yearMatch) {
                const seqYear = yearMatch[1];
                if (seqYear !== currentYear && seqYear !== lastYear) {
                    props.deleteProperty(key);
                    cleaned++;
                }
            }
        }
    });
    return cleaned;
}
// ============================================================================
// EDIT TRIGGER (On Cell Edit)
// ============================================================================
/**
 * Handle spreadsheet edit events
 * This is triggered by the "onEdit" installable trigger
 * @param {Object} e - Edit event object
 */
function onEditTrigger(e) {
    if (!e || !e.range)
        return;
    const sheet = e.range.getSheet();
    const sheetName = sheet.getName();
    // Dashboard plant filter change (B2) → refresh dashboard and exit
    if (sheetName === CONFIG.SHEET_NAMES.DASHBOARD) {
        const row = e.range.getRow();
        const col = e.range.getColumn();
        if (row === 2 && col === 2) {
            try {
                refreshDashboardFromSheet_(sheet);
            }
            catch (err) { }
        }
        return;
    }
    // Check if it's a Zone Tracker or Main Action Tracker
    const zoneSheets = Object.values(CONFIG.ZONE_SHEETS || {});
    const isZoneTracker = zoneSheets.includes(sheetName);
    const isMainTracker = (sheetName === CONFIG.SHEET_NAMES.ACTION_TRACKER ||
        sheetName === CONFIG.SHEET_NAMES.MAIN_TRACKER);
    // Only process Zone Tracker or Main Tracker edits
    if (!isZoneTracker && !isMainTracker)
        return;
    const row = e.range.getRow();
    const col = e.range.getColumn();
    // Skip header row
    if (row === 1)
        return;
    // Get headers to find Status column
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const statusCol = headers.indexOf('Status') + 1;
    if (statusCol <= 0)
        return; // Status column not found
    // Check if Status column was edited
    if (col === statusCol) {
        const newStatus = e.value;
        const oldStatus = e.oldValue;
        // Handle status changes
        handleStatusChange(sheet, row, newStatus, oldStatus);
        // Handle completion date auto-fill for "Closed"
        if (newStatus === 'Closed') {
            const completionDateCol = headers.indexOf('Completion Date') + 1;
            if (completionDateCol > 0) {
                const currentValue = sheet.getRange(row, completionDateCol).getValue();
                if (!currentValue) {
                    sheet.getRange(row, completionDateCol).setValue(new Date());
                }
            }
        }
        // Handle "Complete" status - show RCA popup
        if (newStatus === 'Complete' && oldStatus !== 'Complete') {
            // Get Action ID from first column or Action ID column
            const actionIdCol = headers.indexOf('Action ID') + 1;
            const actionId = actionIdCol > 0
                ? sheet.getRange(row, actionIdCol).getValue()
                : sheet.getRange(row, 1).getValue();
            if (actionId) {
                // Delay slightly to ensure status is saved first
                Utilities.sleep(500);
                showSimpleRcaPopup(actionId, sheetName, row);
            }
        }
    }
}
/**
 * Handle status change events
 * @param {Sheet} sheet - The sheet
 * @param {number} row - Row number
 * @param {string} newStatus - New status value
 * @param {string} oldStatus - Previous status value
 */
function handleStatusChange(sheet, row, newStatus, oldStatus) {
    const sheetName = sheet.getName();
    // Get Action ID - check if it's a Zone Tracker or Main Tracker
    let actionId;
    if (typeof getZoneFromActionId === 'function') {
        // Try to get from first column (Action ID column)
        actionId = sheet.getRange(row, 1).getValue();
    }
    else {
        // Fallback to schema-based lookup
        const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        const actionIdCol = headers.indexOf('Action ID') + 1;
        if (actionIdCol > 0) {
            actionId = sheet.getRange(row, actionIdCol).getValue();
        }
        else {
            actionId = sheet.getRange(row, 1).getValue(); // Default to first column
        }
    }
    logMessage('INFO', 'Status changed', {
        actionId,
        sheet: sheetName,
        from: oldStatus,
        to: newStatus
    });
    // If status changed to "Complete", show RCA popup
    if (newStatus === 'Complete' && oldStatus !== 'Complete') {
        showSimpleRcaPopup(actionId, sheetName, row);
    }
    // Could trigger notifications or other actions here
}
/**
 * Install the edit trigger
 * Must be run manually once
 */
function installEditTrigger() {
    // Check if already installed
    const triggers = ScriptApp.getProjectTriggers();
    const editTriggerExists = triggers.some(t => t.getHandlerFunction() === 'onEditTrigger' &&
        t.getEventType() === ScriptApp.EventType.ON_EDIT);
    if (editTriggerExists) {
        logMessage('INFO', 'Edit trigger already exists');
        return { installed: false, reason: 'Already exists' };
    }
    ScriptApp.newTrigger('onEditTrigger')
        .forSpreadsheet(SpreadsheetApp.getActive())
        .onEdit()
        .create();
    logMessage('INFO', 'Edit trigger installed');
    return { installed: true };
}
// ============================================================================
// TRIGGER STATUS AND MANAGEMENT UI
// ============================================================================
/**
 * Show trigger status dialog
 */
function showTriggerStatus() {
    const triggers = listTriggers();
    let html = '<div style="font-family: Arial; padding: 20px;">';
    html += '<h2>Automated Triggers Status</h2>';
    if (triggers.length === 0) {
        html += '<p>No triggers are currently installed.</p>';
        html += '<button onclick="google.script.run.setupTriggers()">Set Up Triggers</button>';
    }
    else {
        html += '<table border="1" cellpadding="8" style="border-collapse: collapse;">';
        html += '<tr><th>Function</th><th>Type</th><th>ID</th></tr>';
        triggers.forEach(t => {
            html += `<tr>
        <td>${t.handlerFunction}</td>
        <td>${t.eventType}</td>
        <td>${t.id.substring(0, 10)}...</td>
      </tr>`;
        });
        html += '</table>';
        html += '<br><button onclick="google.script.run.removeAllTriggers()">Remove All Triggers</button>';
    }
    html += '</div>';
    const output = HtmlService.createHtmlOutput(html)
        .setWidth(500)
        .setHeight(400);
    SpreadsheetApp.getUi().showModalDialog(output, 'Trigger Status');
}
// ============================================================================
// TEST FUNCTION
// ============================================================================
function testTriggerManagement() {
    console.log('=== TRIGGER MANAGEMENT TEST ===');
    // List current triggers
    const triggers = listTriggers();
    console.log('Current triggers:', triggers.length);
    triggers.forEach(t => {
        console.log(`  - ${t.handlerFunction} (${t.eventType})`);
    });
    // Don't actually set up triggers in test
    console.log('\nTo set up triggers, run setupTriggers() manually');
    console.log('\n=== TEST COMPLETE ===');
}
// ============================================================================
// SIMPLE RCA POPUP FOR COMPLETION
// ============================================================================
/**
 * Show simple RCA popup when status changes to "Complete"
 * @param {string} actionId - Action ID
 * @param {string} sheetName - Name of the sheet where status was changed
 * @param {number} row - Row number in the sheet
 */
function showSimpleRcaPopup(actionId, sheetName, row) {
    try {
        if (!actionId) {
            logMessage('WARN', 'Cannot show RCA popup: Action ID is missing');
            return;
        }
        // Create HTML template
        const template = HtmlService.createTemplateFromFile('phase-1-foundation/1I-core-modules/SimpleRcaPopup');
        template.actionId = actionId;
        const html = template.evaluate()
            .setWidth(650)
            .setHeight(550)
            .setTitle('Complete Issue - Root Cause Analysis');
        // Store context for later use
        const props = PropertiesService.getScriptProperties();
        props.setProperty(`rca_context_${actionId}`, JSON.stringify({
            sheetName: sheetName,
            row: row,
            timestamp: new Date().toISOString()
        }));
        SpreadsheetApp.getUi().showModalDialog(html, 'Complete Issue - RCA Required');
        logMessage('INFO', 'RCA popup shown', { actionId, sheetName, row });
    }
    catch (error) {
        logMessage('ERROR', 'Failed to show RCA popup', {
            actionId,
            error: error.message,
            stack: error.stack
        });
        // Show error to user
        SpreadsheetApp.getUi().alert('Error', 'Failed to open RCA form: ' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
    }
}
/**
 * Submit simple RCA and archive the item
 * Called from the RCA popup form
 * @param {Object} rcaData - RCA data object
 * @return {Object} Result with success status
 */
function submitSimpleRcaAndArchive(rcaData) {
    try {
        const { actionId, rootCause, correctiveAction, preventiveAction } = rcaData;
        if (!actionId || !rootCause || !correctiveAction) {
            return {
                success: false,
                error: 'Missing required fields: Action ID, Root Cause, and Corrective Action are required'
            };
        }
        // Get context from properties
        const props = PropertiesService.getScriptProperties();
        const contextKey = `rca_context_${actionId}`;
        const contextStr = props.getProperty(contextKey);
        let context = null;
        if (contextStr) {
            try {
                context = JSON.parse(contextStr);
            }
            catch (e) {
                logMessage('WARN', 'Failed to parse RCA context', { actionId });
            }
        }
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const archiveSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.ARCHIVE || 'Archive');
        // Find the item in Zone Trackers or Main Tracker
        let sourceSheet = null;
        let sourceRow = null;
        let rowData = null;
        // Check Zone Trackers first
        const zoneSheets = Object.values(CONFIG.ZONE_SHEETS || {});
        for (const zoneSheetName of zoneSheets) {
            const sheet = ss.getSheetByName(String(zoneSheetName || ''));
            if (!sheet)
                continue;
            const lastRow = sheet.getLastRow();
            if (lastRow < 2)
                continue;
            const data = sheet.getDataRange().getValues();
            const headers = data[0];
            const actionIdCol = headers.indexOf('Action ID');
            if (actionIdCol >= 0) {
                for (let i = 1; i < data.length; i++) {
                    if (data[i][actionIdCol] === actionId) {
                        sourceSheet = sheet;
                        sourceRow = i + 1;
                        rowData = data[i];
                        break;
                    }
                }
            }
            if (sourceSheet)
                break;
        }
        // If not found in Zone Trackers, check Main Tracker
        if (!sourceSheet) {
            const mainSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.MAIN_TRACKER || CONFIG.SHEET_NAMES.ACTION_TRACKER);
            if (mainSheet) {
                const lastRow = mainSheet.getLastRow();
                if (lastRow >= 2) {
                    const data = mainSheet.getDataRange().getValues();
                    const headers = data[0];
                    const actionIdCol = headers.indexOf('Action ID');
                    if (actionIdCol >= 0) {
                        for (let i = 1; i < data.length; i++) {
                            if (data[i][actionIdCol] === actionId) {
                                sourceSheet = mainSheet;
                                sourceRow = i + 1;
                                rowData = data[i];
                                break;
                            }
                        }
                    }
                }
            }
        }
        if (!sourceSheet || !rowData) {
            return { success: false, error: `Action ID ${actionId} not found in any tracker` };
        }
        // Ensure Archive sheet exists
        if (!archiveSheet) {
            // Try to create it
            if (typeof setupArchiveSheet === 'function') {
                setupArchiveSheet();
                const archiveSheetNew = ss.getSheetByName(CONFIG.SHEET_NAMES.ARCHIVE || 'Archive');
                if (!archiveSheetNew) {
                    return { success: false, error: 'Archive sheet not found and could not be created' };
                }
            }
            else {
                return { success: false, error: 'Archive sheet not found' };
            }
        }
        // Prepare archive row data
        // Get all columns from source sheet
        const archiveRow = [...rowData];
        // Add RCA data to Notes or create RCA Notes column
        const headers = sourceSheet.getRange(1, 1, 1, sourceSheet.getLastColumn()).getValues()[0];
        const notesCol = headers.indexOf('Notes') >= 0 ? headers.indexOf('Notes') : headers.indexOf('Engineering Notes') >= 0 ? headers.indexOf('Engineering Notes') : headers.indexOf('Operator Notes');
        let rcaNotes = `[RCA - ${new Date().toLocaleDateString()}]\n`;
        rcaNotes += `Root Cause: ${rootCause}\n`;
        rcaNotes += `Corrective Action: ${correctiveAction}\n`;
        if (preventiveAction) {
            rcaNotes += `Preventive Action: ${preventiveAction}\n`;
        }
        if (notesCol >= 0 && archiveRow[notesCol]) {
            archiveRow[notesCol] = (archiveRow[notesCol] || '') + '\n\n' + rcaNotes;
        }
        else {
            // Append RCA notes at the end
            archiveRow.push(rcaNotes);
        }
        // Add archive metadata
        archiveRow.push(new Date()); // Archive Date
        archiveRow.push(sourceSheet.getName()); // Source Sheet
        archiveRow.push(Session.getActiveUser().getEmail()); // Archived By
        // Append to Archive sheet
        const finalArchiveSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.ARCHIVE || 'Archive');
        finalArchiveSheet.appendRow(archiveRow);
        // Close ROCC item if it was escalated
        if (typeof closeROCCItemFromPlantTracker_ === 'function') {
            try {
                closeROCCItemFromPlantTracker_(actionId, {
                    performedBy: Session.getActiveUser().getEmail()
                });
            }
            catch (e) {
                logMessage('WARN', 'Failed to close ROCC item', { actionId, error: e.message });
            }
        }
        // Delete from source sheet
        sourceSheet.deleteRow(sourceRow);
        // If this came from a Zone Tracker, refresh the corresponding Zone Dashboard so
        // the "Edit" column and stale formatting get cleaned up immediately.
        try {
            const sourceName = sourceSheet.getName();
            const zoneMatch = String(sourceName).match(/^(East|Central|South|West)\s+Zone\s+Tracker/i);
            const zone = zoneMatch ? zoneMatch[1] : null;
            if (zone) {
                const dashName = `${zone} Zone Dashboard`;
                const dashSheet = ss.getSheetByName(dashName);
                if (dashSheet && typeof refreshZoneDashboardTableFormatting_ === 'function') {
                    refreshZoneDashboardTableFormatting_(dashSheet, zone);
                }
            }
        }
        catch (e) {
            logMessage('WARN', 'Failed to refresh zone dashboard after archive', { actionId, error: e.message });
        }
        // Also remove from Main Tracker if it exists there and source was a Zone Tracker
        if (sourceSheet.getName() !== CONFIG.SHEET_NAMES.MAIN_TRACKER &&
            sourceSheet.getName() !== CONFIG.SHEET_NAMES.ACTION_TRACKER) {
            const mainSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.MAIN_TRACKER || CONFIG.SHEET_NAMES.ACTION_TRACKER);
            if (mainSheet) {
                const mainData = mainSheet.getDataRange().getValues();
                const mainHeaders = mainData[0];
                const mainActionIdCol = mainHeaders.indexOf('Action ID');
                if (mainActionIdCol >= 0) {
                    for (let i = mainData.length - 1; i >= 1; i--) {
                        if (mainData[i][mainActionIdCol] === actionId) {
                            mainSheet.deleteRow(i + 1);
                            break;
                        }
                    }
                }
            }
        }
        // Clean up context
        props.deleteProperty(contextKey);
        logMessage('INFO', 'Item completed and archived', {
            actionId,
            sourceSheet: sourceSheet.getName(),
            hasRca: true
        });
        return {
            success: true,
            actionId: actionId,
            message: `Action ${actionId} completed, RCA recorded, and archived successfully`
        };
    }
    catch (error) {
        logMessage('ERROR', 'Failed to submit RCA and archive', {
            actionId: rcaData?.actionId,
            error: error.message,
            stack: error.stack
        });
        return {
            success: false,
            error: error.message || 'Failed to complete and archive item'
        };
    }
}
/**
 * Show success message after RCA submission
 * @param {string} message - Success message
 */
function showSuccessMessage(message) {
    SpreadsheetApp.getActiveSpreadsheet().toast(message, '✓ Success', 5);
}
