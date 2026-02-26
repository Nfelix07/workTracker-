/**
 * ============================================================================
 * RCA MANAGEMENT MODULE
 * ============================================================================
 * Handles Root Cause Analysis (RCA) form display, data submission,
 * and follow-up alert management.
 *
 * @version 1.0.0
 * @author ASU Process Engineering Team
 * ============================================================================
 */
// ============================================================================
// RCA FORM DISPLAY
// ============================================================================
/**
 * Shows the RCA Entry Form dialog
 * Can be opened standalone or linked to an existing action
 * @param {string} actionId - Optional action ID to link the RCA to
 */
function showRcaForm(actionId = '') {
    try {
        const template = HtmlService.createTemplateFromFile('phase-2-enterprise/RcaForm');
        // Performance: inject config (and optional linked action) so dropdowns render without an extra RPC.
        try {
            template.bootstrapConfig = getRcaFormConfig(actionId || '');
        }
        catch (e) {
            template.bootstrapConfig = null;
        }
        template.bootstrapActionId = actionId || '';
        const html = template.evaluate()
            .setWidth(950)
            .setHeight(700)
            .setTitle('Root Cause Analysis Entry');
        SpreadsheetApp.getUi().showModalDialog(html, 'Root Cause Analysis (RCA) Entry');
        Logger.log('RCA form opened' + (actionId ? ' for action: ' + actionId : ''));
    }
    catch (error) {
        Logger.log('Error showing RCA form: ' + error.message);
        throw error;
    }
}
/**
 * Gets configuration data for the RCA form
 * @param {string} actionId - Optional linked action ID
 * @returns {Object} Configuration object with plants, linked action data, etc.
 */
function getRcaFormConfig(actionId) {
    try {
        const config = {
            plants: (typeof getActivePlantNames === 'function') ? getActivePlantNames() : [],
            pilotPlant: (typeof CONFIG !== 'undefined' && CONFIG && CONFIG.DEPLOYMENT && CONFIG.DEPLOYMENT.PILOT_PLANT)
                ? CONFIG.DEPLOYMENT.PILOT_PLANT
                : '',
            zones: (typeof ALL_ZONES !== 'undefined' && Array.isArray(ALL_ZONES)) ? ALL_ZONES : (CONFIG && CONFIG.ALL_ZONES ? CONFIG.ALL_ZONES : []),
            linkedAction: null
        };
        // If linked to an action, get that action's data
        if (actionId) {
            const action = getAction(actionId);
            if (action) {
                config.linkedAction = {
                    actionId: action.actionId,
                    plant: action.plant,
                    zone: action.zone,
                    issueDescription: action.issueDescription,
                    category: action.category
                };
            }
        }
        return config;
    }
    catch (error) {
        Logger.log('Error getting RCA form config: ' + error.message);
        throw error;
    }
}
// ============================================================================
// RCA DATA SUBMISSION
// ============================================================================
/**
 * Processes RCA form submission
 * Creates or updates an RCA record in the RCA Tracker sheet
 * @param {Object} formData - The RCA form data
 * @returns {Object} Result with success status and RCA ID
 */
function processRcaSubmission(formData) {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        let rcaSheet = ss.getSheetByName('RCA Tracker');
        // Create RCA Tracker sheet if it doesn't exist
        if (!rcaSheet) {
            rcaSheet = createRcaTrackerSheet(ss);
        }
        // Generate RCA ID if new
        let rcaId = formData.rcaId;
        let isUpdate = false;
        if (!rcaId || rcaId.trim() === '') {
            rcaId = generateRcaId(formData.plant);
            isUpdate = false;
        }
        else {
            isUpdate = true;
        }
        // Get zone from plant
        const zone = getZoneForPlant(formData.plant);
        // Prepare row data
        const now = new Date();
        const rowData = [
            rcaId,
            formData.actionId || '',
            formData.plant,
            zone,
            formData.investigationDate,
            formData.leadInvestigator,
            formData.investigationTeam || '',
            formData.eventDescription,
            formData.eventDateTime || '',
            formData.eventDuration || '',
            formData.productionImpact || 'None',
            formData.safetyImpact || 'None',
            formData.why1 || '',
            formData.why2 || '',
            formData.why3 || '',
            formData.why4 || '',
            formData.why5 || '',
            formData.rootCauseCategory,
            formData.rootCauseSubcategory || '',
            formData.rootCauseStatement,
            JSON.stringify(formData.contributingFactors || []),
            JSON.stringify(formData.correctiveActions || []),
            formData.rcaStatus || 'Draft',
            formData.dueDate || '',
            formData.reviewedBy || '',
            formData.reviewDate || '',
            formData.lessonsLearned || '',
            formData.notes || '',
            isUpdate ? '' : Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'),
            Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss')
        ];
        if (isUpdate) {
            // Find and update existing RCA
            const updated = updateRcaRecord(rcaSheet, rcaId, rowData);
            if (!updated) {
                throw new Error('Could not find RCA record to update: ' + rcaId);
            }
        }
        else {
            // Append new row
            rcaSheet.appendRow(rowData);
        }
        // Update linked action if provided
        if (formData.actionId) {
            updateActionRcaLink(formData.actionId, rcaId);
        }
        Logger.log('RCA ' + (isUpdate ? 'updated' : 'created') + ': ' + rcaId);
        return {
            success: true,
            rcaId: rcaId,
            isUpdate: isUpdate
        };
    }
    catch (error) {
        Logger.log('Error processing RCA submission: ' + error.message);
        return {
            success: false,
            error: error.message
        };
    }
}
/**
 * Updates an existing RCA record
 * @param {Sheet} sheet - The RCA Tracker sheet
 * @param {string} rcaId - The RCA ID to update
 * @param {Array} rowData - The new row data
 * @returns {boolean} True if updated successfully
 */
function updateRcaRecord(sheet, rcaId, rowData) {
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
        if (data[i][0] === rcaId) {
            // Preserve created date
            rowData[28] = data[i][28];
            sheet.getRange(i + 1, 1, 1, rowData.length).setValues([rowData]);
            return true;
        }
    }
    return false;
}
/**
 * Updates the linked action with RCA information
 * @param {string} actionId - The action ID to update
 * @param {string} rcaId - The RCA ID to link
 */
function updateActionRcaLink(actionId, rcaId) {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const sheet = ss.getSheetByName('Action Tracker');
        if (!sheet)
            return;
        const data = sheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (data[i][SCHEMA.ACTION_TRACKER.ACTION_ID] === actionId) {
                // Update RCA Required to Yes and set RCA Number
                sheet.getRange(i + 1, SCHEMA.ACTION_TRACKER.RCA_REQUIRED + 1).setValue('Yes');
                sheet.getRange(i + 1, SCHEMA.ACTION_TRACKER.RCA_NUMBER + 1).setValue(rcaId);
                Logger.log('Linked RCA ' + rcaId + ' to action ' + actionId);
                return;
            }
        }
    }
    catch (error) {
        Logger.log('Error updating action RCA link: ' + error.message);
    }
}
// ============================================================================
// RCA ID GENERATION
// ============================================================================
/**
 * Generates a unique RCA ID
 * Format: RCA-{Zone}-{PlantCode}-{Year}-{Sequence}
 * Example: RCA-E-BOZR-25-0001
 * @param {string} plant - The plant name
 * @returns {string} The generated RCA ID
 */
function generateRcaId(plant) {
    const zone = getZoneForPlant(plant);
    const zoneCode = zone.charAt(0); // E, C, S, W
    const plantCode = getPlantCode(plant);
    const year = new Date().getFullYear().toString().slice(-2);
    // Get next sequence number
    const sequence = getNextRcaSequence(zoneCode, plantCode, year);
    return `RCA-${zoneCode}-${plantCode}-${year}-${sequence.toString().padStart(4, '0')}`;
}
/**
 * Gets the next RCA sequence number for a plant/year
 * @param {string} zoneCode - Single letter zone code
 * @param {string} plantCode - Plant code
 * @param {string} year - Two-digit year
 * @returns {number} Next sequence number
 */
function getNextRcaSequence(zoneCode, plantCode, year) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('RCA Tracker');
    const lastRow = sheet ? sheet.getLastRow() : 0;
    if (!sheet || lastRow < 2) {
        return 1;
    }
    const prefix = `RCA-${zoneCode}-${plantCode}-${year}-`;
    // Optimized: Read only data rows instead of entire column A
    const data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    let maxSequence = 0;
    for (let i = 0; i < data.length; i++) {
        const rcaId = data[i][0];
        if (rcaId && rcaId.startsWith(prefix)) {
            const seqPart = rcaId.replace(prefix, '');
            const seq = parseInt(seqPart, 10);
            if (!isNaN(seq) && seq > maxSequence) {
                maxSequence = seq;
            }
        }
    }
    return maxSequence + 1;
}
// ============================================================================
// RCA TRACKER SHEET SETUP
// ============================================================================
/**
 * Creates the RCA Tracker sheet if it doesn't exist
 * @param {Spreadsheet} ss - The spreadsheet
 * @returns {Sheet} The created sheet
 */
function createRcaTrackerSheet(ss) {
    const sheet = ss.insertSheet('RCA Tracker');
    // Set headers
    const headers = HEADERS.RCA_TRACKER;
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    // Format header row
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange
        .setBackground('#1a5276')
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
    // Set column widths
    const columnWidths = {
        1: 140, // RCA ID
        2: 140, // Action ID
        3: 100, // Plant
        4: 80, // Zone
        5: 100, // Investigation Date
        6: 150, // Lead Investigator
        7: 200, // Investigation Team
        8: 300, // Event Description
        9: 120, // Event DateTime
        10: 100, // Event Duration
        11: 100, // Production Impact
        12: 100, // Safety Impact
        13: 200, // Why 1
        14: 200, // Why 2
        15: 200, // Why 3
        16: 200, // Why 4
        17: 200, // Why 5
        18: 150, // Root Cause Category
        19: 150, // Root Cause Subcategory
        20: 300, // Root Cause Statement
        21: 200, // Contributing Factors
        22: 300, // Corrective Actions
        23: 100, // RCA Status
        24: 100, // Due Date
        25: 120, // Reviewed By
        26: 100, // Review Date
        27: 300, // Lessons Learned
        28: 200, // Notes
        29: 130, // Created Date
        30: 130 // Last Modified
    };
    Object.keys(columnWidths).forEach(function (col) {
        sheet.setColumnWidth(parseInt(col), columnWidths[col]);
    });
    // Freeze header row
    sheet.setFrozenRows(1);
    Logger.log('RCA Tracker sheet created');
    return sheet;
}
// ============================================================================
// MOC FOLLOW-UP ALERTS
// ============================================================================
/**
 * Checks for MOC follow-up alerts that are due
 * Called by daily trigger
 */
function checkMocFollowUpAlerts() {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const sheet = ss.getSheetByName('Action Tracker');
        if (!sheet || sheet.getLastRow() < 2)
            return;
        const data = sheet.getDataRange().getValues();
        const today = new Date();
        today.setHours(0, 0, 0, 0);
        const dueAlerts = [];
        for (let i = 1; i < data.length; i++) {
            const row = data[i];
            const mocRequired = row[SCHEMA.ACTION_TRACKER.MOC_REQUIRED];
            const mocNumber = row[SCHEMA.ACTION_TRACKER.MOC_NUMBER];
            const mocFollowUp = row[SCHEMA.ACTION_TRACKER.MOC_FOLLOW_UP];
            const status = row[SCHEMA.ACTION_TRACKER.STATUS];
            // Check if MOC is required, no number entered, follow-up date set, and not closed
            if (mocRequired === 'Yes' && !mocNumber && mocFollowUp && status !== 'Closed' && status !== 'Cancelled') {
                const followUpDate = new Date(mocFollowUp);
                followUpDate.setHours(0, 0, 0, 0);
                if (followUpDate <= today) {
                    dueAlerts.push({
                        actionId: row[SCHEMA.ACTION_TRACKER.ACTION_ID],
                        plant: row[SCHEMA.ACTION_TRACKER.PLANT],
                        issueDescription: row[SCHEMA.ACTION_TRACKER.ISSUE_DESCRIPTION],
                        responsible: row[SCHEMA.ACTION_TRACKER.RESPONSIBLE],
                        followUpDate: mocFollowUp
                    });
                }
            }
        }
        if (dueAlerts.length > 0) {
            sendMocFollowUpAlerts(dueAlerts);
        }
        Logger.log('MOC follow-up check complete. Alerts due: ' + dueAlerts.length);
    }
    catch (error) {
        Logger.log('Error checking MOC follow-up alerts: ' + error.message);
    }
}
/**
 * Sends MOC follow-up alert emails
 * @param {Array} alerts - Array of alert objects
 */
function sendMocFollowUpAlerts(alerts) {
    try {
        // Group alerts by plant for consolidated emails
        const alertsByPlant = {};
        alerts.forEach(function (alert) {
            if (!alertsByPlant[alert.plant]) {
                alertsByPlant[alert.plant] = [];
            }
            alertsByPlant[alert.plant].push(alert);
        });
        // Send email for each plant (in production, would get plant contacts)
        Object.keys(alertsByPlant).forEach(function (plant) {
            const plantAlerts = alertsByPlant[plant];
            const subject = '📋 MOC Number Follow-up Required - ' + plant + ' (' + plantAlerts.length + ' items)';
            let body = '<div style="font-family: Arial, sans-serif; max-width: 600px;">';
            body += '<h2 style="color: #e67e22;">MOC Number Follow-up Required</h2>';
            body += '<p>The following action items have MOC required but no MOC number entered. Please update:</p>';
            body += '<table style="width: 100%; border-collapse: collapse; margin-top: 15px;">';
            body += '<tr style="background: #f8f9fa;"><th style="padding: 10px; border: 1px solid #ddd; text-align: left;">Action ID</th>';
            body += '<th style="padding: 10px; border: 1px solid #ddd; text-align: left;">Issue</th>';
            body += '<th style="padding: 10px; border: 1px solid #ddd; text-align: left;">Responsible</th></tr>';
            plantAlerts.forEach(function (alert) {
                body += '<tr>';
                body += '<td style="padding: 10px; border: 1px solid #ddd;">' + alert.actionId + '</td>';
                body += '<td style="padding: 10px; border: 1px solid #ddd;">' + (alert.issueDescription.substring(0, 50) + '...') + '</td>';
                body += '<td style="padding: 10px; border: 1px solid #ddd;">' + alert.responsible + '</td>';
                body += '</tr>';
            });
            body += '</table>';
            body += '<p style="margin-top: 20px; color: #7f8c8d; font-size: 12px;">This is an automated alert from the ASU Process Engineering Tracker.</p>';
            body += '</div>';
            // In production, send to plant contacts
            // For now, log the alert
            Logger.log('MOC Follow-up Alert for ' + plant + ': ' + plantAlerts.length + ' items');
            // Uncomment to send emails in production:
            // MailApp.sendEmail({
            //   to: getPlantContacts(plant),
            //   subject: subject,
            //   htmlBody: body
            // });
        });
    }
    catch (error) {
        Logger.log('Error sending MOC follow-up alerts: ' + error.message);
    }
}
// ============================================================================
// RCA FOLLOW-UP ALERTS
// ============================================================================
/**
 * Checks for RCA due date alerts
 * Called by daily trigger
 */
function checkRcaFollowUpAlerts() {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const sheet = ss.getSheetByName('Action Tracker');
        if (!sheet || sheet.getLastRow() < 2)
            return;
        const data = sheet.getDataRange().getValues();
        const today = new Date();
        today.setHours(0, 0, 0, 0);
        const dueAlerts = [];
        for (let i = 1; i < data.length; i++) {
            const row = data[i];
            const rcaRequired = row[SCHEMA.ACTION_TRACKER.RCA_REQUIRED];
            const rcaNumber = row[SCHEMA.ACTION_TRACKER.RCA_NUMBER];
            const rcaDueDate = row[SCHEMA.ACTION_TRACKER.RCA_DUE_DATE];
            const status = row[SCHEMA.ACTION_TRACKER.STATUS];
            // Check if RCA is required, no RCA completed, due date set, and not closed
            if (rcaRequired === 'Yes' && !rcaNumber && rcaDueDate && status !== 'Closed' && status !== 'Cancelled') {
                const dueDate = new Date(rcaDueDate);
                dueDate.setHours(0, 0, 0, 0);
                // Alert if due within 3 days or overdue
                const daysUntilDue = Math.ceil((dueDate.getTime() - today.getTime()) / (1000 * 60 * 60 * 24));
                if (daysUntilDue <= 3) {
                    dueAlerts.push({
                        actionId: row[SCHEMA.ACTION_TRACKER.ACTION_ID],
                        plant: row[SCHEMA.ACTION_TRACKER.PLANT],
                        issueDescription: row[SCHEMA.ACTION_TRACKER.ISSUE_DESCRIPTION],
                        responsible: row[SCHEMA.ACTION_TRACKER.RESPONSIBLE],
                        dueDate: rcaDueDate,
                        daysUntilDue: daysUntilDue,
                        isOverdue: daysUntilDue < 0
                    });
                }
            }
        }
        if (dueAlerts.length > 0) {
            sendRcaFollowUpAlerts(dueAlerts);
        }
        Logger.log('RCA follow-up check complete. Alerts due: ' + dueAlerts.length);
    }
    catch (error) {
        Logger.log('Error checking RCA follow-up alerts: ' + error.message);
    }
}
/**
 * Sends RCA follow-up alert emails
 * @param {Array} alerts - Array of alert objects
 */
function sendRcaFollowUpAlerts(alerts) {
    try {
        // Group by overdue vs upcoming
        const overdue = alerts.filter(a => a.isOverdue);
        const upcoming = alerts.filter(a => !a.isOverdue);
        let subject = '🔍 RCA Follow-up Required - ';
        if (overdue.length > 0) {
            subject += overdue.length + ' OVERDUE';
        }
        if (upcoming.length > 0) {
            subject += (overdue.length > 0 ? ', ' : '') + upcoming.length + ' Due Soon';
        }
        let body = '<div style="font-family: Arial, sans-serif; max-width: 600px;">';
        body += '<h2 style="color: #e74c3c;">RCA Follow-up Required</h2>';
        if (overdue.length > 0) {
            body += '<h3 style="color: #c0392b;">⚠️ Overdue RCAs</h3>';
            body += buildRcaAlertTable(overdue);
        }
        if (upcoming.length > 0) {
            body += '<h3 style="color: #e67e22;">📅 RCAs Due Soon</h3>';
            body += buildRcaAlertTable(upcoming);
        }
        body += '<p style="margin-top: 20px; color: #7f8c8d; font-size: 12px;">This is an automated alert from the ASU Process Engineering Tracker.</p>';
        body += '</div>';
        Logger.log('RCA Follow-up Alert: ' + overdue.length + ' overdue, ' + upcoming.length + ' upcoming');
    }
    catch (error) {
        Logger.log('Error sending RCA follow-up alerts: ' + error.message);
    }
}
/**
 * Builds an HTML table for RCA alerts
 * @param {Array} alerts - Array of alert objects
 * @returns {string} HTML table string
 */
function buildRcaAlertTable(alerts) {
    let html = '<table style="width: 100%; border-collapse: collapse; margin: 10px 0;">';
    html += '<tr style="background: #f8f9fa;">';
    html += '<th style="padding: 8px; border: 1px solid #ddd; text-align: left;">Action ID</th>';
    html += '<th style="padding: 8px; border: 1px solid #ddd; text-align: left;">Plant</th>';
    html += '<th style="padding: 8px; border: 1px solid #ddd; text-align: left;">Issue</th>';
    html += '<th style="padding: 8px; border: 1px solid #ddd; text-align: left;">Due</th>';
    html += '</tr>';
    alerts.forEach(function (alert) {
        const rowColor = alert.isOverdue ? '#ffe6e6' : '#fff9e6';
        html += '<tr style="background: ' + rowColor + ';">';
        html += '<td style="padding: 8px; border: 1px solid #ddd;">' + alert.actionId + '</td>';
        html += '<td style="padding: 8px; border: 1px solid #ddd;">' + alert.plant + '</td>';
        html += '<td style="padding: 8px; border: 1px solid #ddd;">' + alert.issueDescription.substring(0, 40) + '...</td>';
        html += '<td style="padding: 8px; border: 1px solid #ddd;">' + formatDateShort(alert.dueDate) + '</td>';
        html += '</tr>';
    });
    html += '</table>';
    return html;
}
/**
 * Formats a date for display
 * @param {Date|string} date - The date to format
 * @returns {string} Formatted date string
 */
function formatDateShort(date) {
    if (typeof formatDate === 'function') {
        return formatDate(date, 'short');
    }
    if (!date)
        return '';
    const d = new Date(date);
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'MM/dd/yyyy');
}
// ============================================================================
// TEST FUNCTIONS
// ============================================================================
/**
 * Test function to open RCA form
 */
function testShowRcaForm() {
    showRcaForm();
}
/**
 * Test function to verify RCA ID generation
 */
function testRcaIdGeneration() {
    const testPlants = ['Bozrah', 'Clarksville', 'Minooka', 'Houston'];
    testPlants.forEach(function (plant) {
        const rcaId = generateRcaId(plant);
        Logger.log(plant + ' -> ' + rcaId);
    });
}
/**
 * Test function to create RCA Tracker sheet
 */
function testCreateRcaTrackerSheet() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    // Delete existing if present (for testing)
    const existing = ss.getSheetByName('RCA Tracker');
    if (existing) {
        ss.deleteSheet(existing);
    }
    createRcaTrackerSheet(ss);
    Logger.log('RCA Tracker sheet created for testing');
}
