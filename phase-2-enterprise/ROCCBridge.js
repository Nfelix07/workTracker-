/**
 * ASU Process Engineering Tracker - ROCC Bridge Module
 *
 * Bridges Plant Tracker to ROCC (Remote Operations Control Center) Operations System
 *
 * @version 2.0
 * @author ASU Process Engineering
 *
 * FUNCTIONALITY:
 * - Watches for isROCCRelated checkbox in Zone Trackers and Action Tracker
 * - When checked, sends escalation data to ROCC system
 * - Includes duplicate checking, SLA formulas, and status sync
 *
 * SETUP:
 * 1. Update CONFIG.ROCC.SHEET_ID with ROCC spreadsheet ID
 * 2. Run setupROCCBridgeTrigger() once
 * 3. Authorize when prompted
 */
// =============================================================================
// ROCC BRIDGE TRIGGER SETUP
// =============================================================================
/**
 * Setup the ROCC bridge trigger - run this once after installation
 */
function setupROCCBridgeTrigger() {
    // Remove existing ROCC bridge triggers
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(trigger => {
        if (trigger.getHandlerFunction() === 'onEditROCCBridge') {
            ScriptApp.deleteTrigger(trigger);
        }
    });
    // Create new trigger
    ScriptApp.newTrigger('onEditROCCBridge')
        .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
        .onEdit()
        .create();
    SpreadsheetApp.getActiveSpreadsheet().toast('ROCC Bridge trigger created successfully', '✓ ROCC Bridge Setup Complete', 5);
    Logger.log('ROCC Bridge trigger created');
}
/**
 * Remove the ROCC bridge trigger
 */
function removeROCCBridgeTrigger() {
    const triggers = ScriptApp.getProjectTriggers();
    let removed = 0;
    triggers.forEach(trigger => {
        if (trigger.getHandlerFunction() === 'onEditROCCBridge') {
            ScriptApp.deleteTrigger(trigger);
            removed++;
        }
    });
    SpreadsheetApp.getActiveSpreadsheet().toast(`ROCC Bridge trigger removed (${removed} triggers)`, 'Trigger Removed', 5);
    Logger.log(`Removed ${removed} ROCC Bridge triggers`);
}
// =============================================================================
// MAIN TRIGGER HANDLER
// =============================================================================
/**
 * Main edit trigger - watches for ROCC Support changes
 * Called automatically when cells are edited
 * @param {Object} e - Edit event object
 */
function onEditROCCBridge(e) {
    const debug = isFeatureEnabled('ROCC_DEBUG');
    if (!e || !e.range) {
        if (debug) console.log('[ROCCBridge] Exit: No event or range');
        return;
    }
    // Check if ROCC integration is enabled
    if (!isFeatureEnabled('ROCC_INTEGRATION')) {
        if (debug) console.log('[ROCCBridge] Exit: ROCC_INTEGRATION feature disabled');
        return;
    }
    const sheet = e.range.getSheet();
    const sheetName = sheet.getName();
    // Process Zone Trackers, Action Tracker, or Meeting Log
    const validSheets = [
        CONFIG.SHEET_NAMES.MAIN_TRACKER,
        CONFIG.SHEET_NAMES.MEETING_LOG,
        CONFIG.SHEET_NAMES.EAST_ZONE,
        CONFIG.SHEET_NAMES.CENTRAL_ZONE,
        CONFIG.SHEET_NAMES.SOUTH_ZONE,
        CONFIG.SHEET_NAMES.WEST_ZONE
    ];
    if (!validSheets.includes(sheetName)) {
        if (debug) console.log(`[ROCCBridge] Exit: Sheet "${sheetName}" not in valid sheets list`);
        return;
    }
    const row = e.range.getRow();
    const col = e.range.getColumn();
    // Skip header row
    if (row < 2) {
        if (debug) console.log('[ROCCBridge] Exit: Header row edit (row < 2)');
        return;
    }

    // Read headers to identify columns
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const roccSupportCol = findROCCColumnByHeader_(headers, ['ROCC Support', 'isROCCRelated', 'ROCC_Support']);
    if (roccSupportCol <= 0) {
        if (debug) console.log(`[ROCCBridge] Exit: ROCC Support column not found in sheet "${sheetName}"`);
        return;
    }
    if (debug) console.log(`[ROCCBridge] Processing: sheet="${sheetName}", row=${row}, col=${col}`);

    // Get the edited value
    const value = e.value;

    // CASE 1: ROCC Support column set to "Yes" - escalate new item
    if (col === roccSupportCol && (value === 'Yes' || value === 'TRUE' || value === true)) {
        const rowData = getROCCRowData_(sheet, row, headers);
        sendToROCCSystem_(rowData, sheet, row, roccSupportCol);
        return;
    }

    // CASE 2: Any other field edited on a row that already has ROCC Support = "Yes"
    // Sync the update instantly to ROCC
    const currentRoccSupport = sheet.getRange(row, roccSupportCol).getValue();
    if (currentRoccSupport === 'Yes' || currentRoccSupport === 'TRUE' || currentRoccSupport === true) {
        // Get action ID from this row
        const actionIdCol = findROCCColumnByHeader_(headers, ['Action ID', 'ActionID', 'ID']);
        if (actionIdCol <= 0) {
            if (debug) console.log(`[ROCCBridge] Exit: Action ID column not found for ROCC sync`);
            return;
        }

        const actionId = sheet.getRange(row, actionIdCol).getValue();
        if (!actionId) {
            if (debug) console.log(`[ROCCBridge] Exit: No Action ID in row ${row} for ROCC sync`);
            return;
        }

        // Map column headers to ROCC field names for instant sync
        const syncableFields = {
            'System Tag': 'systemTag',
            'SystemTag': 'systemTag',
            'Issue Description': 'description',
            'Description': 'description',
            'Immediate Action': 'immediateAction',
            'Corrective Action': 'correctiveAction',
            'Recommended Action': 'correctiveAction',
            'Status': 'status',
            'Priority': 'priority',
            'Responsible': 'responsible',
            'Target Date': 'targetDate',
            'TargetDate': 'targetDate',
            '% Complete': 'percentComplete',
            'Percent Complete': 'percentComplete',
            'Completion Date': 'completionDate',
            'CompletionDate': 'completionDate',
            'WO Number': 'woNumber',
            'Work Order': 'woNumber',
            'WO Status': 'woStatus',
            'MOC Number': 'mocSapNumber',
            'MOC SAP Number': 'mocSapNumber',
            'MOC Status': 'mocStatus',
            'Root Cause': 'rootCause',
            'Notes': 'notes',
            'Remarks': 'notes'
        };

        // Get the edited column header
        const editedHeader = headers[col - 1];
        const roccField = syncableFields[editedHeader];

        if (roccField && value !== undefined && value !== null) {
            // Build update object with just the changed field
            const updates = {};
            updates[roccField] = value;

            // Sync to ROCC instantly
            try {
                const result = updateROCCItemFromPlantTracker(actionId, updates);
                if (result.success) {
                    Logger.log(`ROCC instant sync (cell edit): ${actionId} - ${editedHeader} updated`);
                }
            } catch (err) {
                Logger.log(`ROCC instant sync error: ${err.toString()}`);
            }
        }
    }
}
// =============================================================================
// DATA EXTRACTION
// =============================================================================
/**
 * Extract row data for ROCC escalation
 * @param {Sheet} sheet - Source sheet
 * @param {number} row - Row number
 * @param {Array} headers - Header array
 * @return {Object} Extracted data object
 */
function getROCCRowData_(sheet, row, headers) {
    const rowValues = sheet.getRange(row, 1, 1, sheet.getLastColumn()).getValues()[0];
    // Map columns (check multiple possible header names)
    const actionIdCol = findROCCColumnByHeader_(headers, ['Action ID', 'ActionID', 'ID']);
    const plantCol = findROCCColumnByHeader_(headers, ['Plant', 'Plant Name']);
    const descriptionCol = findROCCColumnByHeader_(headers, ['Issue Description', 'Description', 'Issue']);
    const priorityCol = findROCCColumnByHeader_(headers, ['Priority', 'Priority Level']);
    const systemTagCol = findROCCColumnByHeader_(headers, ['System Tag', 'SystemTag', 'Equipment']);
    const categoryCol = findROCCColumnByHeader_(headers, ['Category']);
    const immediateActionCol = findROCCColumnByHeader_(headers, ['Immediate Action', 'ImmediateAction']);
    const correctiveActionCol = findROCCColumnByHeader_(headers, ['Corrective Action', 'CorrectiveAction', 'Recommended Action']);
    const notesCol = findROCCColumnByHeader_(headers, ['Operator Notes', 'Notes', 'ROCC Notes']);

    // Get action values - now stored in separate columns in ROCC Master
    const immediateAction = immediateActionCol > 0 ? String(rowValues[immediateActionCol - 1] || '').trim() : '';
    const correctiveAction = correctiveActionCol > 0 ? String(rowValues[correctiveActionCol - 1] || '').trim() : '';

    // Extract values with fallbacks
    const data = {
        sourceActionId: actionIdCol > 0 ? rowValues[actionIdCol - 1] : '',
        plantCode: extractPlantCode_(plantCol > 0 ? rowValues[plantCol - 1] : ''),
        plantName: plantCol > 0 ? rowValues[plantCol - 1] : '',
        issueDescription: descriptionCol > 0 ? rowValues[descriptionCol - 1] : '',
        priority: priorityCol > 0 ? rowValues[priorityCol - 1] : 'Medium',
        systemTag: systemTagCol > 0 ? rowValues[systemTagCol - 1] : '',
        category: categoryCol > 0 ? rowValues[categoryCol - 1] : '',
        immediateAction: immediateAction,
        correctiveAction: correctiveAction,
        notes: notesCol > 0 ? rowValues[notesCol - 1] : '',
        escalatedBy: Session.getActiveUser().getEmail(),
        escalatedAt: new Date(),
        sourceSheet: sheet.getName()
    };
    // Validate and normalize priority
    const validPriorities = ['Critical', 'High', 'Medium', 'Low'];
    if (!validPriorities.includes(data.priority)) {
        data.priority = 'Medium';
    }
    return data;
}
/**
 * Extract 4-letter plant code from plant value
 * @param {string} plantValue - Plant name or code
 * @return {string} 4-letter plant code uppercase
 */
function extractPlantCode_(plantValue) {
    if (!plantValue)
        return '';
    const str = String(plantValue).trim();
    // Check if it's a known plant name and get code from CONFIG
    if (CONFIG.PLANTS) {
        for (const key in CONFIG.PLANTS) {
            if (CONFIG.PLANTS[key].name === str) {
                return CONFIG.PLANTS[key].code;
            }
        }
    }
    // If already 4 letters, return uppercase
    if (str.length === 4 && /^[A-Za-z]+$/.test(str)) {
        return str.toUpperCase();
    }
    // Try to extract first 4 letters
    const match = str.match(/^([A-Za-z]{4})/);
    if (match) {
        return match[1].toUpperCase();
    }
    // Return first 4 characters uppercase
    return str.substring(0, 4).toUpperCase();
}
// =============================================================================
// SEND TO ROCC SYSTEM
// =============================================================================
/**
 * Send escalation data to ROCC system
 * Uses LockService to prevent concurrent escalation issues
 * @param {Object} data - Escalation data
 * @param {Sheet} sheet - Source sheet
 * @param {number} row - Row number
 * @param {number} roccSupportCol - ROCC Support column number
 */
function sendToROCCSystem_(data, sheet, row, roccSupportCol) {
    const roccSheetId = CONFIG.ROCC?.SHEET_ID || '';
    // Validate configuration
    if (!roccSheetId || roccSheetId === 'YOUR_ROCC_SHEET_ID_HERE') {
        showROCCBridgeError_('ROCC Sheet ID is not configured. Update CONFIG.ROCC.SHEET_ID in Config.gs');
        resetROCCSupport_(sheet, row, roccSupportCol);
        return;
    }
    // Validate data
    if (!data.sourceActionId) {
        showROCCBridgeError_('Cannot escalate: Action ID is missing');
        resetROCCSupport_(sheet, row, roccSupportCol);
        return;
    }
    // Use lock to prevent concurrent escalations causing duplicates
    const lock = LockService.getScriptLock();
    const hasLock = lock.tryLock(10000); // Wait up to 10 seconds
    if (!hasLock) {
        showROCCBridgeError_('System busy - please try again in a moment');
        resetROCCSupport_(sheet, row, roccSupportCol);
        return;
    }
    try {
        // Open ROCC spreadsheet
        const roccSpreadsheet = SpreadsheetApp.openById(roccSheetId);
        const masterSheet = roccSpreadsheet.getSheetByName('ROCC_Master');
        if (!masterSheet) {
            showROCCBridgeError_('ROCC_Master sheet not found in ROCC system');
            resetROCCSupport_(sheet, row, roccSupportCol);
            return;
        }
        // Check for duplicate
        if (isDuplicateInROCC_(masterSheet, data.sourceActionId)) {
            // Use try-catch because UI isn't available in trigger context
            try {
                SpreadsheetApp.getUi().alert('Already Escalated', `Action ID ${data.sourceActionId} has already been escalated to ROCC.`, SpreadsheetApp.getUi().ButtonSet.OK);
            }
            catch (uiError) {
                // UI not available (from trigger) - just log
                Logger.log('ROCC: Duplicate detected - ' + data.sourceActionId + ' already in ROCC');
            }
            // Don't reset - leave as Yes since it's already there
            return;
        }
        // Build row for ROCC_Master (31 columns)
        const now = new Date();
        const newRow = buildROCCMasterRow_(data, now);
        // Append row
        masterSheet.appendRow(newRow);
        const newRowNum = masterSheet.getLastRow();
        // Apply formulas
        applyROCCFormulas_(masterSheet, newRowNum);
        // Show success
        SpreadsheetApp.getActiveSpreadsheet().toast(`Escalated to ROCC: ${data.sourceActionId}`, '✓ Sent to ROCC Operations', 5);
        // Update source sheet with escalation status
        updateROCCEscalationStatus_(sheet, row, 'Escalated to ROCC', now);
        Logger.log(`ROCC Escalation: ${data.sourceActionId} sent to ROCC by ${data.escalatedBy}`);
    }
    catch (error) {
        const msg = String(error && error.message ? error.message : error);
        console.error('Error sending to ROCC:', msg);
        if (isROCCProtectionError_(msg)) {
            showROCCBridgeError_(buildROCCProtectionMessage_(msg));
        }
        else {
            showROCCBridgeError_('Error sending to ROCC: ' + msg);
        }
        resetROCCSupport_(sheet, row, roccSupportCol);
    }
    finally {
        // Always release the lock
        lock.releaseLock();
    }
}

/**
 * Update an existing ROCC item when the source action item is edited
 * This syncs changes instantly instead of waiting for hourly trigger
 * @param {string} actionId - The action ID to update
 * @param {Object} updates - Object containing fields to update
 * @return {Object} Result with success status
 */
function updateROCCItemFromPlantTracker(actionId, updates) {
    if (!actionId) {
        return { success: false, error: 'No action ID provided' };
    }

    const roccSheetId = CONFIG.ROCC?.SHEET_ID;
    if (!roccSheetId || roccSheetId === 'YOUR_ROCC_SHEET_ID_HERE') {
        Logger.log('ROCC Update: Sheet ID not configured');
        return { success: false, error: 'ROCC not configured' };
    }

    try {
        const roccSpreadsheet = SpreadsheetApp.openById(roccSheetId);
        const masterSheet = roccSpreadsheet.getSheetByName('ROCC_Master');
        if (!masterSheet) {
            return { success: false, error: 'ROCC_Master sheet not found' };
        }

        // Find the row with matching action ID
        const data = masterSheet.getDataRange().getValues();
        const headers = data[0];
        const actionIdCol = headers.indexOf('sourceActionId');

        if (actionIdCol < 0) {
            return { success: false, error: 'sourceActionId column not found in ROCC' };
        }

        // Find the row
        let targetRow = -1;
        for (let i = 1; i < data.length; i++) {
            if (data[i][actionIdCol] === actionId) {
                targetRow = i + 1; // +1 because arrays are 0-indexed but sheets are 1-indexed
                break;
            }
        }

        if (targetRow < 0) {
            // Item not in ROCC - not an error, just not escalated
            return { success: true, message: 'Item not in ROCC (not escalated)' };
        }

        // Map update fields to ROCC columns
        const fieldToColumn = {
            systemTag: 'systemTag',
            description: 'issueDescription',
            issueDescription: 'issueDescription',
            immediateAction: 'immediateAction',
            correctiveAction: 'correctiveAction',
            status: 'status',
            priority: 'priority',
            responsible: 'assignedTo',
            targetDate: 'targetDate',
            percentComplete: 'percentComplete',
            completionDate: 'completionDate',
            woNumber: 'woNumber',
            woStatus: 'woStatus',
            mocSapNumber: 'mocNumber',
            mocStatus: 'mocStatus',
            rootCause: 'rootCause',
            notes: 'operatorNotes',
            remarks: 'operatorNotes'
        };

        // Read target row once for batch updates
        const rowRange = masterSheet.getRange(targetRow, 1, 1, headers.length);
        const rowValues = rowRange.getValues()[0];

        // Apply updates to the array
        let updateCount = 0;
        for (const [field, value] of Object.entries(updates)) {
            const roccCol = fieldToColumn[field];
            if (!roccCol) continue;

            const colIndex = headers.indexOf(roccCol);
            if (colIndex < 0) continue;

            rowValues[colIndex] = value;
            updateCount++;
        }

        // Update the lastUpdated timestamp in array
        const lastUpdatedCol = headers.indexOf('lastUpdated');
        if (lastUpdatedCol >= 0) {
            rowValues[lastUpdatedCol] = new Date();
        }

        // Update sourceStatus in array if status was changed
        const sourceStatusCol = headers.indexOf('sourceStatus');
        if (sourceStatusCol >= 0 && updates.status) {
            rowValues[sourceStatusCol] = updates.status;
        }

        // Write row back in a single operation
        rowRange.setValues([rowValues]);

        Logger.log(`ROCC Update: Updated ${updateCount} fields for ${actionId}`);
        return { success: true, updatedFields: updateCount };

    } catch (error) {
        Logger.log('ROCC Update Error: ' + error.toString());
        return { success: false, error: error.toString() };
    }
}

/**
 * Build row array for ROCC_Master sheet (47 columns - v2.3 schema)
 * Updated to have separate Immediate Action and Corrective Action columns
 * @param {Object} data - Escalation data
 * @param {Date} now - Current timestamp
 * @return {Array} Row data array
 */
function buildROCCMasterRow_(data, now) {
    return [
        data.sourceActionId, // A (1): sourceActionId
        data.plantCode, // B (2): plantCode
        '', // C (3): plantName (formula)
        '', // D (4): groupingId (formula)
        '', // E (5): groupingName (formula)
        data.systemTag, // F (6): systemTag
        data.category, // G (7): category
        data.issueDescription, // H (8): issueDescription
        data.immediateAction || '', // I (9): immediateAction
        data.correctiveAction || '', // J (10): correctiveAction
        data.priority, // K (11): priority
        '', // L (12): slaMinutes (formula)
        '', // M (13): requestType
        'Open', // N (14): status
        data.escalatedAt, // O (15): escalatedAt
        data.escalatedBy, // P (16): escalatedBy
        '', // Q (17): assignedTo
        '', // R (18): assignedAt
        '', // S (19): currentShift (formula)
        '', // T (20): resolution
        '', // U (21): resolvedAt
        '', // V (22): closedAt
        '', // W (23): roccWorkOrderId
        '', // X (24): slaStatus (formula)
        '', // Y (25): slaPercentUsed (formula)
        '', // Z (26): ageMinutes (formula)
        '', // AA (27): ageDisplay (formula)
        '', // AB (28): isOpen (formula)
        '', // AC (29): isOverdue (formula)
        data.notes || '', // AD (30): operatorNotes
        now, // AE (31): lastUpdated
        data.escalatedBy, // AF (32): lastUpdatedBy
        // v2.1 columns (33-45)
        false, // AG (33): returnedToPlant
        '', // AH (34): returnReason
        '', // AI (35): returnedAt
        '', // AJ (36): returnedBy
        data.plantCode || '', // AK (37): siteCode
        data.sourceSheet || 'ZoneTracker', // AL (38): sourceSite
        'Pending', // AM (39): syncStatus
        '', // AN (40): lastSyncAt
        '', // AO (41): lastSyncDirection
        false, // AP (42): syncConflict
        '', // AQ (43): timeSpentMinutes
        '', // AR (44): complexityScore
        '', // AS (45): workloadPoints
        // v2.2 columns (46-48)
        '', // AT (46): roccMgmtComments - ROCC Management Comments
        '', // AU (47): updates - Status updates/history
        '' // AV (48): engineerNotes
    ];
}
/**
 * Check if Action ID already exists in ROCC
 * Uses TextFinder for O(1) performance instead of O(n) linear scan
 * @param {Sheet} masterSheet - ROCC_Master sheet
 * @param {string} actionId - Action ID to check
 * @return {boolean} True if duplicate exists
 */
function isDuplicateInROCC_(masterSheet, actionId) {
    if (!actionId)
        return false;
    const lastRow = masterSheet.getLastRow();
    if (lastRow < 2)
        return false;
    // Use TextFinder for efficient search - O(1) instead of O(n)
    const searchRange = masterSheet.getRange(2, 1, lastRow - 1, 1);
    const finder = searchRange.createTextFinder(String(actionId))
        .matchEntireCell(true)
        .matchCase(true);
    const found = finder.findNext();
    return found !== null;
}
/**
 * Apply formulas to new ROCC_Master row
 * @param {Sheet} sheet - ROCC_Master sheet
 * @param {number} rowNum - Row number
 */
function applyROCCFormulas_(sheet, rowNum) {
    // C: plantName - lookup from REF_Plants
    sheet.getRange(rowNum, 3).setFormula(`=IFERROR(VLOOKUP(B${rowNum},REF_Plants!A:B,2,FALSE),"")`);
    // D: groupingId - lookup from REF_Plants
    sheet.getRange(rowNum, 4).setFormula(`=IFERROR(VLOOKUP(B${rowNum},REF_Plants!A:C,3,FALSE),"")`);
    // E: groupingName - lookup from REF_PlantGroupings
    sheet.getRange(rowNum, 5).setFormula(`=IFERROR(VLOOKUP(D${rowNum},REF_PlantGroupings!A:B,2,FALSE),"")`);
    // L (12): slaMinutes - lookup from REF_Config based on priority (K)
    sheet.getRange(rowNum, 12).setFormula(`=IFERROR(VLOOKUP(K${rowNum},REF_Config!A:B,2,FALSE),10080)`);
    // S (19): currentShift - Day (6am-6pm) or Night
    sheet.getRange(rowNum, 19).setFormula(`=IF(AND(HOUR(NOW())>=6,HOUR(NOW())<18),"Day","Night")`);
    // X (24): slaStatus - On Track, Warning, At Risk, Breached, Closed
    sheet.getRange(rowNum, 24).setFormula(`=IF(N${rowNum}="Complete","Closed",IF(Y${rowNum}>=1,"Breached",IF(Y${rowNum}>=0.8,"At Risk",IF(Y${rowNum}>=0.5,"Warning","On Track"))))`);
    // Y (25): slaPercentUsed - age / sla
    sheet.getRange(rowNum, 25).setFormula(`=IF(OR(N${rowNum}="Complete"),0,IFERROR(Z${rowNum}/L${rowNum},0))`);
    // Z (26): ageMinutes - time since escalation (O = escalatedAt)
    sheet.getRange(rowNum, 26).setFormula(`=IF(OR(N${rowNum}="Complete"),0,IFERROR((NOW()-O${rowNum})*1440,0))`);
    // AA (27): ageDisplay - human readable age
    sheet.getRange(rowNum, 27).setFormula(`=IF(Z${rowNum}<60,ROUND(Z${rowNum},0)&"m",IF(Z${rowNum}<1440,ROUND(Z${rowNum}/60,1)&"h",ROUND(Z${rowNum}/1440,1)&"d"))`);
    // AB (28): isOpen - boolean
    sheet.getRange(rowNum, 28).setFormula(`=NOT(N${rowNum}="Complete")`);
    // AC (29): isOverdue - boolean
    sheet.getRange(rowNum, 29).setFormula(`=AND(AB${rowNum}=TRUE,Y${rowNum}>=1)`);
}
// =============================================================================
// STATUS SYNC - ROCC BACK TO PLANT TRACKER
// =============================================================================
/**
 * Sync ROCC status back to Plant Tracker
 * This can be called manually or on a timed trigger
 */
function syncROCCStatusToPlantTracker() {
    const roccSheetId = CONFIG.ROCC?.SHEET_ID;
    if (!roccSheetId || roccSheetId === 'YOUR_ROCC_SHEET_ID_HERE') {
        Logger.log('ROCC Sync: Sheet ID not configured');
        return;
    }
    try {
        const roccSpreadsheet = SpreadsheetApp.openById(roccSheetId);
        const masterSheet = roccSpreadsheet.getSheetByName('ROCC_Master');
        if (!masterSheet || masterSheet.getLastRow() < 2) {
            Logger.log('ROCC Sync: No data to sync');
            return;
        }
        const roccData = masterSheet.getDataRange().getValues();
        const roccHeaders = roccData[0];
        // Get column indices
        const actionIdCol = roccHeaders.indexOf('sourceActionId');
        const statusCol = roccHeaders.indexOf('status');
        const resolutionCol = roccHeaders.indexOf('resolution');
        const closedAtCol = roccHeaders.indexOf('closedAt');
        if (actionIdCol < 0) {
            Logger.log('ROCC Sync: sourceActionId column not found');
            return;
        }
        let syncCount = 0;
        // Process each ROCC row
        for (let i = 1; i < roccData.length; i++) {
            const actionId = roccData[i][actionIdCol];
            const status = statusCol >= 0 ? roccData[i][statusCol] : '';
            const resolution = resolutionCol >= 0 ? roccData[i][resolutionCol] : '';
            const closedAt = closedAtCol >= 0 ? roccData[i][closedAtCol] : '';
            if (actionId && status === 'Complete') {
                // Update the source tracker with status so it syncs to Zone Tracker
                const updated = updatePlantTrackerFromROCC_(actionId, {
                    status: 'Complete',
                    resolution: resolution,
                    closedAt: closedAt
                });
                if (updated)
                    syncCount++;
            }
        }
        Logger.log(`ROCC Sync: Updated ${syncCount} items in Plant Tracker`);
    }
    catch (error) {
        Logger.log('ROCC Sync Error: ' + error.toString());
    }
}
/**
 * Update Plant Tracker entry from ROCC resolution
 * @param {string} actionId - Action ID to update
 * @param {Object} updates - Update data from ROCC
 * @return {boolean} True if updated
 */
function updatePlantTrackerFromROCC_(actionId, updates) {
    if (!actionId || !updates)
        return false;
    // Extract plant code from action ID to find the right zone sheet
    let plantCode = '';
    try {
        if (typeof parseActionId === 'function') {
            const parsed = parseActionId(actionId);
            if (parsed && parsed.plantCode) {
                plantCode = parsed.plantCode;
            }
        }
    }
    catch (e) { }
    if (!plantCode) {
        const parts = actionId.split('-');
        if (parts.length < 2) {
            Logger.log(`ROCC Sync: Invalid action ID format: ${actionId}`);
            return false;
        }
        plantCode = parts[0].length === 1 ? parts[1] : parts[0];
    }
    const zone = getZoneFromPlantCode(plantCode);
    if (!zone) {
        Logger.log(`ROCC Sync: Could not find zone for plant code: ${plantCode}`);
        return false;
    }
    try {
        const sheet = getZoneTrackerSheet(zone);
        if (!sheet) {
            Logger.log(`ROCC Sync: Could not get zone tracker sheet for zone: ${zone}`);
            return false;
        }
        const lastRow = sheet.getLastRow();
        if (lastRow < 2)
            return false;
        const data = sheet.getDataRange().getValues();
        const headers = data[0];
        const actionIdCol = headers.indexOf('Action ID');
        const notesCol = headers.indexOf('Notes');
        const statusCol = headers.indexOf('Status');
        const completionDateCol = headers.indexOf('Completion Date');
        if (actionIdCol < 0) {
            Logger.log('ROCC Sync: Action ID column not found in zone tracker');
            return false;
        }
        for (let i = 1; i < data.length; i++) {
            if (data[i][actionIdCol] === actionId) {
                const rowNum = i + 1;

                // Update Status column when ROCC marks item as Complete
                if (statusCol >= 0 && updates.status) {
                    const roccStatus = String(updates.status).toLowerCase();
                    if (roccStatus === 'complete' || roccStatus === 'closed' || roccStatus === 'resolved') {
                        sheet.getRange(rowNum, statusCol + 1).setValue('Complete');
                        Logger.log(`ROCC Sync: Updated ${actionId} status to Complete`);

                        // Also set Completion Date if available
                        if (completionDateCol >= 0) {
                            const completionDate = updates.resolvedAt || updates.closedAt || new Date();
                            sheet.getRange(rowNum, completionDateCol + 1).setValue(completionDate);
                            Logger.log(`ROCC Sync: Set completion date for ${actionId}`);
                        }
                    }
                }

                // Update notes with ROCC resolution
                if (notesCol >= 0 && updates.resolution) {
                    const currentNotes = data[i][notesCol] || '';
                    const newNotes = currentNotes +
                        (currentNotes ? '\n' : '') +
                        `[ROCC ${formatROCCDate_(new Date())}] ${updates.resolution}`;
                    sheet.getRange(rowNum, notesCol + 1).setValue(newNotes);
                }
                Logger.log(`ROCC Sync: Updated ${actionId} with ROCC resolution`);
                return true;
            }
        }
        Logger.log(`ROCC Sync: Action ID ${actionId} not found in ${zone} Zone Tracker`);
        return false;
    }
    catch (error) {
        Logger.log(`ROCC Sync Error for ${actionId}: ${error.message}`);
        return false;
    }
}
// =============================================================================
// HELPER FUNCTIONS
// =============================================================================
/**
 * Find column index by header name (checks multiple possible names)
 * Optimized: Pre-computes lowercase set for O(n) instead of O(n*m)
 * @param {Array} headers - Header array
 * @param {Array|string} names - Possible header names
 * @return {number} Column index (1-based) or -1 if not found
 */
function findROCCColumnByHeader_(headers, names) {
    const nameList = Array.isArray(names) ? names : [names];
    const lowerNames = new Set(nameList.map(n => String(n).toLowerCase()));
    for (let i = 0; i < headers.length; i++) {
        const header = String(headers[i] || '').trim();
        if (lowerNames.has(header.toLowerCase())) {
            return i + 1;
        }
    }
    return -1;
}
/**
 * Detect likely sheet protection or permission errors.
 * @param {string} message
 * @return {boolean}
 */
function isROCCProtectionError_(message) {
    const text = String(message || '').toLowerCase();
    return text.includes('protected') ||
        text.includes('permission') ||
        text.includes('not have permission') ||
        text.includes('cannot edit') ||
        text.includes('no edit') ||
        text.includes('edit access');
}
/**
 * Build a user-facing protection error message with next steps.
 * @param {string} rawMessage
 * @return {string}
 */
function buildROCCProtectionMessage_(rawMessage) {
    const parts = [
        'ROCC push blocked by sheet protection or missing edit access.',
        rawMessage ? ('Details: ' + String(rawMessage)) : '',
        'Run "ASU Tracker -> ROCC Operations -> Fix ROCC Protection Issues" or ask the ROCC owner to grant edit access to ROCC_Master.'
    ];
    return parts.filter(Boolean).join('\n\n');
}
/**
 * Reset ROCC Support field to No
 * @param {Sheet} sheet - Source sheet
 * @param {number} row - Row number
 * @param {number} col - Column number
 */
function resetROCCSupport_(sheet, row, col) {
    sheet.getRange(row, col).setValue('No');
}
/**
 * Show ROCC bridge error message
 * @param {string} message - Error message
 */
function showROCCBridgeError_(message) {
    try {
        SpreadsheetApp.getUi().alert('ROCC Bridge Error', message, SpreadsheetApp.getUi().ButtonSet.OK);
    }
    catch (e) {
        // UI not available (e.g., from time trigger)
        Logger.log('ROCC Bridge Error: ' + message);
    }
}
/**
 * Update source sheet with escalation status
 * Optimized: Batches reads/writes to reduce API calls
 * @param {Sheet} sheet - Source sheet
 * @param {number} row - Row number
 * @param {string} status - Status text
 * @param {Date} timestamp - Escalation timestamp
 */
function updateROCCEscalationStatus_(sheet, row, status, timestamp) {
    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const rowData = sheet.getRange(row, 1, 1, lastCol).getValues()[0];

    // Find columns once
    const roccStatusCol = findROCCColumnByHeader_(headers, ['ROCC Status', 'ROCCStatus', 'Escalation Status']);
    const notesCol = findROCCColumnByHeader_(headers, ['Operator Notes', 'Notes', 'ROCC Notes']);

    // Build ROCC Dashboard link
    const roccSheetId = CONFIG.ROCC?.SHEET_ID || '';
    const roccLink = roccSheetId ? `https://docs.google.com/spreadsheets/d/${roccSheetId}` : '';

    // Update ROCC Status with timestamp and link
    if (roccStatusCol > 0) {
        const statusText = `Sent to ROCC ${formatROCCDate_(timestamp)}`;
        if (roccLink) {
            // Set as rich text with hyperlink
            const richValue = SpreadsheetApp.newRichTextValue()
                .setText(statusText)
                .setLinkUrl(roccLink)
                .build();
            sheet.getRange(row, roccStatusCol).setRichTextValue(richValue);
        } else {
            rowData[roccStatusCol - 1] = statusText;
            sheet.getRange(row, 1, 1, lastCol).setValues([rowData]);
        }
    }

    // Update Notes in array (separate operation if needed)
    if (notesCol > 0) {
        const currentNotes = sheet.getRange(row, notesCol).getValue() || '';
        const escalationNote = `[ROCC Escalated ${formatROCCDate_(timestamp)}]`;
        if (!String(currentNotes).includes('[ROCC Escalated')) {
            sheet.getRange(row, notesCol).setValue(currentNotes + (currentNotes ? '\n' : '') + escalationNote);
        }
    }
}
/**
 * Get zone from plant code
 * @param {string} plantCode - 4-letter plant code
 * @return {string|null} Zone name or null
 */
function getZoneFromPlantCode(plantCode) {
    if (!plantCode || !CONFIG.PLANTS)
        return null;
    for (const key in CONFIG.PLANTS) {
        if (CONFIG.PLANTS[key].code === plantCode.toUpperCase()) {
            return CONFIG.PLANTS[key].zone;
        }
    }
    return null;
}
/**
 * Format date for ROCC display
 * @param {Date} date - Date to format
 * @return {string} Formatted date string
 */
function formatROCCDate_(date) {
    if (!date)
        return '';
    const d = new Date(date);
    if (isNaN(d.getTime()))
        return '';
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'MM/dd/yyyy HH:mm');
}
/**
 * Best-effort closure of a ROCC item when the plant tracker entry is archived/closed.
 * Called from TriggerManagement during archive.
 *
 * @param {string} actionId
 * @param {Object=} options
 */
function closeROCCItemFromPlantTracker_(actionId, options = {}) {
    try {
        const id = String(actionId || '').trim();
        if (!id)
            return;
        const roccSheetId = (CONFIG && CONFIG.ROCC && CONFIG.ROCC.SHEET_ID) ? CONFIG.ROCC.SHEET_ID : null;
        if (!roccSheetId)
            return;
        const roccSpreadsheet = SpreadsheetApp.openById(roccSheetId);
        const masterName = (CONFIG && CONFIG.ROCC && CONFIG.ROCC.MASTER_SHEET) ? CONFIG.ROCC.MASTER_SHEET : 'ROCC_Master';
        const sheet = roccSpreadsheet.getSheetByName(masterName);
        if (!sheet)
            return;
        const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0] || [];
        const idCol = findROCCColumnByHeader_(headers, ['sourceActionId', 'Source Action ID', 'Action ID', 'ActionID', 'ID']);
        if (idCol <= 0)
            return;
        const lastRow = sheet.getLastRow();
        if (lastRow < 2)
            return;
        const idRange = sheet.getRange(2, idCol, lastRow - 1, 1);
        const finder = idRange.createTextFinder(id).matchCase(false).matchEntireCell(false);
        const match = finder.findNext();
        if (!match)
            return;
        const row = match.getRow();
        updateROCCEscalationStatus_(sheet, row, 'Closed (Archived in Plant Tracker)', new Date());
        // If there's a closedAt column, set it
        const closedAtCol = findROCCColumnByHeader_(headers, ['closedAt', 'Closed At', 'ClosedAt']);
        if (closedAtCol > 0) {
            sheet.getRange(row, closedAtCol).setValue(new Date());
        }
    }
    catch (e) {
        try {
            logMessage('WARN', 'closeROCCItemFromPlantTracker_ failed', { error: String(e) });
        }
        catch (e2) { }
    }
}
// =============================================================================
// TEST & DIAGNOSTIC FUNCTIONS
// =============================================================================
/**
 * Test connection to ROCC system
 */
function testROCCConnection() {
    const roccSheetId = CONFIG.ROCC?.SHEET_ID;
    if (!roccSheetId || roccSheetId === 'YOUR_ROCC_SHEET_ID_HERE') {
        SpreadsheetApp.getUi().alert('Configuration Error', 'ROCC Sheet ID is not configured.\n\nPlease update CONFIG.ROCC.SHEET_ID in Config.gs.', SpreadsheetApp.getUi().ButtonSet.OK);
        return;
    }
    try {
        const roccSpreadsheet = SpreadsheetApp.openById(roccSheetId);
        const masterSheet = roccSpreadsheet.getSheetByName('ROCC_Master');
        if (masterSheet) {
            const itemCount = masterSheet.getLastRow() - 1;
            SpreadsheetApp.getUi().alert('✓ Connection Successful', `Connected to ROCC System:\n\n` +
                `📊 ${roccSpreadsheet.getName()}\n` +
                `📋 ROCC_Master sheet found\n` +
                `📝 ${itemCount} items in queue`, SpreadsheetApp.getUi().ButtonSet.OK);
        }
        else {
            SpreadsheetApp.getUi().alert('Partial Connection', 'Connected to spreadsheet but ROCC_Master sheet not found.\n\n' +
                'Please ensure the ROCC system is properly set up.', SpreadsheetApp.getUi().ButtonSet.OK);
        }
    }
    catch (error) {
        SpreadsheetApp.getUi().alert('Connection Failed', `Error: ${error.message}\n\n` +
            'Please verify:\n' +
            '1. ROCC Sheet ID is correct\n' +
            '2. You have access to the ROCC spreadsheet', SpreadsheetApp.getUi().ButtonSet.OK);
    }
}
/**
 * Check if ROCC bridge trigger is active
 */
function checkROCCBridgeTriggerStatus() {
    const triggers = ScriptApp.getProjectTriggers();
    const bridgeTrigger = triggers.find(t => t.getHandlerFunction() === 'onEditROCCBridge');
    if (bridgeTrigger) {
        SpreadsheetApp.getUi().alert('✓ Trigger Active', 'ROCC Bridge trigger is ACTIVE.\n\n' +
            'The bridge will send escalations when ROCC Support is set to "Yes".', SpreadsheetApp.getUi().ButtonSet.OK);
    }
    else {
        SpreadsheetApp.getUi().alert('⚠ Trigger Inactive', 'ROCC Bridge trigger is NOT ACTIVE.\n\n' +
            'Go to Process Tracker menu > ROCC Integration > Setup ROCC Bridge to enable.', SpreadsheetApp.getUi().ButtonSet.OK);
    }
}
/**
 * Manual escalation - escalate currently selected row
 */
function escalateSelectedRowToROCC() {
    const sheet = SpreadsheetApp.getActiveSheet();
    const selection = sheet.getActiveRange();
    if (!selection) {
        SpreadsheetApp.getUi().alert('Please select a row to escalate.');
        return;
    }
    const row = selection.getRow();
    if (row < 2) {
        SpreadsheetApp.getUi().alert('Please select a data row (not the header).');
        return;
    }
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const rowData = getROCCRowData_(sheet, row, headers);
    // Confirm escalation
    const ui = SpreadsheetApp.getUi();
    const response = ui.alert('Confirm ROCC Escalation', `Escalate this item to ROCC Operations?\n\n` +
        `Action ID: ${rowData.sourceActionId}\n` +
        `Plant: ${rowData.plantName}\n` +
        `Priority: ${rowData.priority}`, ui.ButtonSet.YES_NO);
    if (response === ui.Button.YES) {
        const roccSupportCol = findROCCColumnByHeader_(headers, ['ROCC Support', 'isROCCRelated']);
        sendToROCCSystem_(rowData, sheet, row, roccSupportCol > 0 ? roccSupportCol : 1);
    }
}
/**
 * Get ROCC escalation statistics
 */
function getROCCStats() {
    const roccSheetId = CONFIG.ROCC?.SHEET_ID;
    if (!roccSheetId || roccSheetId === 'YOUR_ROCC_SHEET_ID_HERE') {
        return { error: 'Not configured' };
    }
    try {
        const roccSpreadsheet = SpreadsheetApp.openById(roccSheetId);
        const masterSheet = roccSpreadsheet.getSheetByName('ROCC_Master');
        if (!masterSheet || masterSheet.getLastRow() < 2) {
            return { total: 0, open: 0, complete: 0, overdue: 0 };
        }
        const data = masterSheet.getDataRange().getValues();
        const headers = data[0];
        const statusCol = headers.indexOf('status');
        const isOverdueCol = headers.indexOf('isOverdue');
        let total = 0, open = 0, complete = 0, overdue = 0;
        for (let i = 1; i < data.length; i++) {
            total++;
            const status = statusCol >= 0 ? data[i][statusCol] : '';
            const isOD = isOverdueCol >= 0 ? data[i][isOverdueCol] : false;
            if (status === 'Complete') {
                complete++;
            }
            else {
                open++;
                if (isOD === true || isOD === 'TRUE') {
                    overdue++;
                }
            }
        }
        return { total, open, complete, overdue };
    }
    catch (error) {
        return { error: error.message };
    }
}

// =============================================================================
// ROCC → PLANT TRACKER SYNC (Bidirectional)
// =============================================================================

/**
 * Sync ROCC completion status back to Plant Tracker
 * Call this from the ROCC Dashboard when status changes to Closed/Complete
 * @param {string} actionId - Source Action ID to update
 * @param {string} resolution - Resolution notes from ROCC
 * @param {Date} completedAt - Completion timestamp
 * @param {string} operatorNotes - Operator notes from ROCC
 * @param {string} roccMgmtComments - ROCC Management comments
 * @param {string} updates - Updates/history from ROCC
 * @param {string} roccStatus - Status from ROCC (Done, Complete, Closed) - used to set Zone Tracker Status
 */
function syncROCCCompletionToPlantTracker(actionId, resolution, completedAt, operatorNotes, roccMgmtComments, updates, roccStatus) {
    if (!actionId) return { success: false, error: 'Missing Action ID' };

    const lock = LockService.getScriptLock();
    const hasLock = lock.tryLock(15000); // Wait up to 15 seconds
    if (!hasLock) {
        Logger.log('ROCC Sync: Could not acquire lock for ' + actionId);
        return { success: false, error: 'System busy - please try again' };
    }

    try {
        const now = completedAt || new Date();
        const ss = SpreadsheetApp.getActiveSpreadsheet();

        // Search all Zone Trackers for this Action ID
        const zoneSheets = [
            CONFIG.SHEET_NAMES.EAST_ZONE,
            CONFIG.SHEET_NAMES.CENTRAL_ZONE,
            CONFIG.SHEET_NAMES.SOUTH_ZONE,
            CONFIG.SHEET_NAMES.WEST_ZONE
        ];

        for (const sheetName of zoneSheets) {
            const sheet = ss.getSheetByName(sheetName);
            if (!sheet) continue;

            // Use TextFinder for fast lookup
            const finder = sheet.createTextFinder(actionId).matchEntireCell(true);
            const cell = finder.findNext();

            if (cell) {
                const row = cell.getRow();
                const lastCol = sheet.getLastColumn();
                const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];

                // Find columns
                const statusCol = findROCCColumnByHeader_(headers, ['Status']);
                const roccStatusCol = findROCCColumnByHeader_(headers, ['ROCC Status', 'ROCCStatus']);
                const operatorNotesCol = findROCCColumnByHeader_(headers, ['Operator Notes', 'ROCC Notes']);
                const roccMgmtCommentsCol = findROCCColumnByHeader_(headers, ['ROCC Mgmt Comments']);
                const roccUpdatesCol = findROCCColumnByHeader_(headers, ['ROCC Updates']);
                const completionDateCol = findROCCColumnByHeader_(headers, ['Completion Date', 'CompletionDate', 'Actual Completion']);

                // Determine what status to set based on ROCC status
                const normalizedRoccStatus = String(roccStatus || '').trim().toLowerCase();
                const targetStatus = (normalizedRoccStatus === 'done') ? 'Done' : 'Complete';

                // Read row for batch update
                const rowRange = sheet.getRange(row, 1, 1, lastCol);
                const rowValues = rowRange.getValues()[0];

                // Update Status
                if (statusCol > 0) {
                    rowValues[statusCol - 1] = targetStatus;
                }

                // Update Completion Date
                if (completionDateCol > 0 && targetStatus === 'Complete') {
                    rowValues[completionDateCol - 1] = now;
                }

                // Prepare ROCC Status text
                let updateRichText = false;
                let richValue = null;
                const statusText = (targetStatus === 'Done')
                    ? `ROCC Done ${formatROCCDate_(now)} - Awaiting Engineer`
                    : `Completed by ROCC ${formatROCCDate_(now)}`;
                const roccLink = CONFIG.ROCC?.SHEET_ID ?
                    `https://docs.google.com/spreadsheets/d/${CONFIG.ROCC.SHEET_ID}` : '';

                if (roccStatusCol > 0) {
                    if (roccLink) {
                        updateRichText = true;
                        richValue = SpreadsheetApp.newRichTextValue()
                            .setText(statusText)
                            .setLinkUrl(roccLink)
                            .build();
                    } else {
                        rowValues[roccStatusCol - 1] = statusText;
                    }
                }

                // Update Operator Notes
                if (operatorNotesCol > 0) {
                    const currentNotes = rowValues[operatorNotesCol - 1] || '';
                    const noteParts = [];
                    if (resolution) noteParts.push(`[ROCC Resolution ${formatROCCDate_(now)}]: ${resolution}`);
                    if (operatorNotes) noteParts.push(operatorNotes);
                    if (noteParts.length > 0) {
                        rowValues[operatorNotesCol - 1] = currentNotes + (currentNotes ? '\n' : '') + noteParts.join('\n');
                    }
                }

                // Update Comments
                if (roccMgmtCommentsCol > 0 && roccMgmtComments) {
                    const currentComments = rowValues[roccMgmtCommentsCol - 1] || '';
                    const newComment = `[${formatROCCDate_(now)}]: ${roccMgmtComments}`;
                    rowValues[roccMgmtCommentsCol - 1] = currentComments + (currentComments ? '\n' : '') + newComment;
                }

                // Update History
                if (roccUpdatesCol > 0 && updates) {
                    const currentUpdates = rowValues[roccUpdatesCol - 1] || '';
                    const newUpdate = `[${formatROCCDate_(now)}]: ${updates}`;
                    rowValues[roccUpdatesCol - 1] = currentUpdates + (currentUpdates ? '\n' : '') + newUpdate;
                }

                // Single write back
                rowRange.setValues([rowValues]);

                // Handle rich text separately
                if (updateRichText && roccStatusCol > 0 && richValue) {
                    sheet.getRange(row, roccStatusCol).setRichTextValue(richValue);
                }

                Logger.log(`ROCC sync: Updated ${actionId} in ${sheetName} row ${row} to ${targetStatus}`);
                return { success: true, sheet: sheetName, row: row };
            }
        }
        return { success: false, error: 'Action ID not found' };
    } catch (e) {
        Logger.log('ROCC Sync Error: ' + e.toString());
        return { success: false, error: e.toString() };
    } finally {
        lock.releaseLock();
    }
}

/**
 * ROCC Dashboard onEdit trigger handler
 * Install this trigger on the ROCC Dashboard to auto-sync completions
 * Run setupROCCSyncTrigger() on the ROCC Dashboard to enable
 */
function onEditROCCSyncBack(e) {
    if (!e || !e.range) return;

    const sheet = e.range.getSheet();
    if (sheet.getName() !== 'ROCC_Master') return;

    const row = e.range.getRow();
    const col = e.range.getColumn();
    if (row < 2) return;

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const statusColIdx = headers.indexOf('status');

    // Only trigger on status column changes
    if (col !== statusColIdx + 1) return;

    const newStatus = e.value;
    if (newStatus !== 'Complete' && newStatus !== 'Closed') return;

    // Get action ID and resolution
    const rowData = sheet.getRange(row, 1, 1, sheet.getLastColumn()).getValues()[0];
    const actionIdCol = headers.indexOf('sourceActionId');
    const resolutionCol = headers.indexOf('resolution');

    const actionId = actionIdCol >= 0 ? rowData[actionIdCol] : '';
    const resolution = resolutionCol >= 0 ? rowData[resolutionCol] : '';

    if (actionId) {
        try {
            // Open Plant Tracker and sync
            const plantTrackerId = PropertiesService.getScriptProperties().getProperty('PLANT_TRACKER_ID');
            if (plantTrackerId) {
                const plantSS = SpreadsheetApp.openById(plantTrackerId);
                syncROCCCompletionToPlantTrackerRemote_(plantSS, actionId, resolution, new Date());
            }
        } catch (err) {
            Logger.log('ROCC sync-back error: ' + err.message);
        }
    }
}

/**
 * Remote sync helper - updates Plant Tracker from ROCC Dashboard
 * Updates main Status to Complete + ROCC-specific columns
 */
function syncROCCCompletionToPlantTrackerRemote_(plantSS, actionId, resolution, completedAt) {
    const zoneSheets = ['East Zone Tracker', 'Central Zone Tracker', 'South Zone Tracker', 'West Zone Tracker'];

    for (const sheetName of zoneSheets) {
        const sheet = plantSS.getSheetByName(sheetName);
        if (!sheet) continue;

        const finder = sheet.createTextFinder(actionId).matchEntireCell(true);
        const cell = finder.findNext();

        if (cell) {
            const row = cell.getRow();
            const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

            // Find column indices (0-based from indexOf, need +1 for getRange)
            const statusIdx = headers.indexOf('Status');
            const completionDateIdx = headers.indexOf('Completion Date');
            const roccStatusIdx = headers.indexOf('ROCC Status');
            const roccNotesIdx = headers.indexOf('Operator Notes');

            // Update main Status to Complete
            if (statusIdx >= 0) {
                sheet.getRange(row, statusIdx + 1).setValue('Complete');
            }

            // Update Completion Date
            if (completionDateIdx >= 0) {
                sheet.getRange(row, completionDateIdx + 1).setValue(completedAt);
            }

            // Update ROCC Status
            if (roccStatusIdx >= 0) {
                const statusText = `Completed by ROCC ${Utilities.formatDate(completedAt, Session.getScriptTimeZone(), 'M/d/yyyy h:mm a')}`;
                sheet.getRange(row, roccStatusIdx + 1).setValue(statusText);
            }

            // Append resolution to ROCC Notes
            if (roccNotesIdx >= 0 && resolution) {
                const currentNotes = sheet.getRange(row, roccNotesIdx + 1).getValue() || '';
                const note = `[ROCC Resolution]: ${resolution}`;
                sheet.getRange(row, roccNotesIdx + 1).setValue(currentNotes + (currentNotes ? '\n' : '') + note);
            }

            Logger.log(`ROCC remote sync: Updated ${actionId} in ${sheetName} row ${row} to Complete`);
            return true;
        }
    }
    return false;
}

/**
 * Setup ROCC sync-back trigger on the ROCC Dashboard
 * Run this ONCE from the ROCC Dashboard spreadsheet to enable auto-sync
 * when items are marked Complete on ROCC
 */
function setupROCCSyncTrigger() {
    // Remove existing triggers first
    const triggers = ScriptApp.getProjectTriggers();
    let removed = 0;
    for (const trigger of triggers) {
        if (trigger.getHandlerFunction() === 'onEditROCCSyncBack') {
            ScriptApp.deleteTrigger(trigger);
            removed++;
        }
    }

    // Create new onEdit trigger for ROCC sync-back
    ScriptApp.newTrigger('onEditROCCSyncBack')
        .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
        .onEdit()
        .create();

    SpreadsheetApp.getActiveSpreadsheet().toast(
        'ROCC sync-back trigger created. Completions will now sync to Plant Tracker.',
        '✓ ROCC Sync Trigger Active',
        5
    );
    Logger.log(`setupROCCSyncTrigger: Removed ${removed} old triggers, created new onEdit trigger`);
}

/**
 * Remove ROCC sync-back trigger
 */
function removeROCCSyncTrigger() {
    const triggers = ScriptApp.getProjectTriggers();
    let removed = 0;
    for (const trigger of triggers) {
        if (trigger.getHandlerFunction() === 'onEditROCCSyncBack') {
            ScriptApp.deleteTrigger(trigger);
            removed++;
        }
    }
    SpreadsheetApp.getActiveSpreadsheet().toast(
        `Removed ${removed} ROCC sync-back trigger(s)`,
        'Trigger Removed',
        5
    );
    Logger.log(`removeROCCSyncTrigger: Removed ${removed} triggers`);
}

// =============================================================================
// ROCC RECONCILIATION
// =============================================================================

/**
 * Run ROCC reconciliation - sync completed items from ROCC back to Plant Tracker
 * Called from menu: ROCC Operations > Run ROCC Reconcile
 */
function runROCCReconcileNow() {
    const ui = SpreadsheetApp.getUi();

    // Check if ROCC integration is enabled
    if (!isFeatureEnabled('ROCC_INTEGRATION')) {
        ui.alert('ROCC Not Enabled', 'ROCC integration is not enabled in feature flags.', ui.ButtonSet.OK);
        return;
    }

    const roccSheetId = CONFIG.ROCC?.SHEET_ID || '';
    if (!roccSheetId || roccSheetId === 'YOUR_ROCC_SHEET_ID_HERE') {
        ui.alert('ROCC Not Configured', 'ROCC Sheet ID is not configured in Config.js', ui.ButtonSet.OK);
        return;
    }

    try {
        const roccSpreadsheet = SpreadsheetApp.openById(roccSheetId);
        const masterSheet = roccSpreadsheet.getSheetByName('ROCC_Master');

        if (!masterSheet) {
            ui.alert('Error', 'ROCC_Master sheet not found in ROCC Dashboard', ui.ButtonSet.OK);
            return;
        }

        const lastRow = masterSheet.getLastRow();
        if (lastRow < 2) {
            ui.alert('No Data', 'No items found in ROCC_Master', ui.ButtonSet.OK);
            return;
        }

        // Get all data from ROCC_Master
        const data = masterSheet.getRange(1, 1, lastRow, masterSheet.getLastColumn()).getValues();
        const headers = data[0];

        // Find column indices
        const sourceActionIdIdx = headers.indexOf('sourceActionId');
        const statusIdx = headers.indexOf('status');
        const resolutionIdx = headers.indexOf('resolution');
        const completedAtIdx = headers.indexOf('completedAt');
        const operatorNotesIdx = headers.indexOf('operatorNotes');
        const roccMgmtCommentsIdx = headers.indexOf('roccMgmtComments');
        const updatesIdx = headers.indexOf('updates');

        if (sourceActionIdIdx < 0 || statusIdx < 0) {
            ui.alert('Error', 'Required columns not found in ROCC_Master (sourceActionId, status)', ui.ButtonSet.OK);
            return;
        }

        let syncedCount = 0;
        let alreadySyncedCount = 0;
        const errors = [];

        // Process each completed/closed/done item
        for (let i = 1; i < data.length; i++) {
            const row = data[i];
            const status = String(row[statusIdx] || '').trim().toLowerCase();

            // Only sync Complete, Closed, or Done items
            if (status !== 'complete' && status !== 'closed' && status !== 'done') continue;

            const actionId = row[sourceActionIdIdx];
            if (!actionId) continue;

            const resolution = resolutionIdx >= 0 ? (row[resolutionIdx] || '') : '';
            const completedAt = completedAtIdx >= 0 && row[completedAtIdx] ? new Date(row[completedAtIdx]) : new Date();
            const operatorNotes = operatorNotesIdx >= 0 ? (row[operatorNotesIdx] || '') : '';
            const roccMgmtComments = roccMgmtCommentsIdx >= 0 ? (row[roccMgmtCommentsIdx] || '') : '';
            const updates = updatesIdx >= 0 ? (row[updatesIdx] || '') : '';
            // Get the original status (before toLowerCase) to pass to sync function
            const originalStatus = String(row[statusIdx] || '').trim();

            try {
                const result = syncROCCCompletionToPlantTracker(actionId, resolution, completedAt, operatorNotes, roccMgmtComments, updates, originalStatus);
                if (result.success) {
                    syncedCount++;
                } else if (result.error && result.error.includes('not found')) {
                    // Item may have been deleted or already synced
                    alreadySyncedCount++;
                }
            } catch (err) {
                errors.push(`${actionId}: ${err.message}`);
            }
        }

        // Show results
        let message = `Reconciliation Complete\n\n`;
        message += `Items synced: ${syncedCount}\n`;
        message += `Already synced/not found: ${alreadySyncedCount}\n`;

        if (errors.length > 0) {
            message += `\nErrors (${errors.length}):\n${errors.slice(0, 5).join('\n')}`;
            if (errors.length > 5) message += `\n... and ${errors.length - 5} more`;
        }

        ui.alert('ROCC Reconcile', message, ui.ButtonSet.OK);

        // Toast notification
        SpreadsheetApp.getActiveSpreadsheet().toast(
            `Synced ${syncedCount} items from ROCC`,
            '✓ ROCC Reconcile Complete',
            5
        );

    } catch (error) {
        ui.alert('Error', 'Failed to run ROCC reconcile: ' + error.message, ui.ButtonSet.OK);
        Logger.log('ROCC Reconcile error: ' + error.message);
    }
}

// =============================================================================
// ROCC UTILITY FUNCTIONS
// =============================================================================

/**
 * Validate and fix ROCC integration configuration
 * Called from menu to check ROCC setup
 */
function validateAndFixROCCIntegration() {
    const ui = SpreadsheetApp.getUi();
    const issues = [];
    const fixes = [];

    // Check ROCC Sheet ID
    const roccSheetId = CONFIG.ROCC?.SHEET_ID;
    if (!roccSheetId || roccSheetId === 'YOUR_ROCC_SHEET_ID_HERE') {
        issues.push('ROCC Sheet ID is not configured');
    } else {
        try {
            const roccSS = SpreadsheetApp.openById(roccSheetId);
            const masterSheet = roccSS.getSheetByName('ROCC_Master');
            if (!masterSheet) {
                issues.push('ROCC_Master sheet not found in ROCC Dashboard');
            } else {
                fixes.push('ROCC Dashboard connection: OK');
            }
        } catch (e) {
            issues.push('Cannot access ROCC Dashboard: ' + e.message);
        }
    }

    // Check trigger
    const triggers = ScriptApp.getProjectTriggers();
    const hasROCCTrigger = triggers.some(t => t.getHandlerFunction() === 'onEditROCCBridge');
    if (!hasROCCTrigger) {
        issues.push('ROCC Bridge trigger not installed');
    } else {
        fixes.push('ROCC Bridge trigger: OK');
    }

    // Show results
    if (issues.length === 0) {
        ui.alert('ROCC Integration Status', 'All checks passed!\n\n' + fixes.join('\n'), ui.ButtonSet.OK);
    } else {
        ui.alert('ROCC Integration Issues',
            'Issues found:\n' + issues.map(i => '• ' + i).join('\n') +
            '\n\nPassed:\n' + fixes.map(f => '✓ ' + f).join('\n'),
            ui.ButtonSet.OK);
    }

    return { issues, fixes };
}

/**
 * Get ROCC statistics - alias for getROCCStats
 */
function getROCCStatistics() {
    return getROCCStats();
}

/**
 * Programmatic ROCC connection check (returns boolean).
 * For the interactive UI test, use testROCCConnection() (line ~909).
 * @return {boolean} true if ROCC integration has no issues
 */
function isROCCConnectionValid_() {
    const result = validateAndFixROCCIntegration();
    return result.issues.length === 0;
}

// =============================================================================
// FORM SUBMISSION ESCALATION
// =============================================================================

/**
 * Escalate to ROCC from form submission (Quick Entry or Full Entry)
 * This bypasses the onEdit trigger which only fires on manual cell edits
 *
 * @param {Object} entryData - Entry data object with actionId, plant, issueDescription, etc.
 * @param {string} zone - Zone name (East, Central, South, West)
 * @param {number} row - Row number where entry was saved
 * @return {Object} Result object { success, error }
 */
function escalateToROCCFromFormSubmission(entryData, zone, row) {
    // Early validation before any API calls
    if (!entryData.actionId) {
        return { success: false, error: 'Missing Action ID' };
    }

    // Check if ROCC integration is enabled
    if (!isFeatureEnabled('ROCC_INTEGRATION')) {
        return { success: false, error: 'ROCC integration not enabled' };
    }

    const roccSheetId = CONFIG.ROCC?.SHEET_ID || '';
    if (!roccSheetId || roccSheetId === 'YOUR_ROCC_SHEET_ID_HERE') {
        return { success: false, error: 'ROCC Sheet ID not configured' };
    }

    // Use lock to prevent concurrent escalations
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(10000)) {
        return { success: false, error: 'System busy' };
    }

    try {
        // Open ROCC spreadsheet
        const roccSpreadsheet = SpreadsheetApp.openById(roccSheetId);
        const masterSheet = roccSpreadsheet.getSheetByName('ROCC_Master');

        if (!masterSheet) {
            return { success: false, error: 'ROCC_Master sheet not found' };
        }

        // Check for duplicate (fast TextFinder lookup)
        if (isDuplicateInROCC_(masterSheet, entryData.actionId)) {
            return { success: false, error: 'Already escalated to ROCC' };
        }

        // Build ROCC-compatible data object (only after passing all checks)
        const now = new Date();

        const data = {
            sourceActionId: entryData.actionId,
            plantCode: extractPlantCode_(entryData.plant),
            plantName: entryData.plant,
            issueDescription: entryData.issueDescription,
            priority: entryData.priority || 'Medium',
            systemTag: entryData.systemTag || '',
            category: entryData.category || '',
            immediateAction: String(entryData.immediateAction || '').trim(),
            correctiveAction: String(entryData.correctiveAction || '').trim(),
            notes: entryData.roccNotes || entryData.notes || '',
            escalatedBy: entryData.enteredBy || Session.getActiveUser().getEmail() || 'system@asu.com',
            escalatedAt: now,
            sourceSheet: zone ? `${zone} Zone Tracker` : 'Zone Tracker'
        };

        // Build and append row
        const newRow = buildROCCMasterRow_(data, now);
        masterSheet.appendRow(newRow);

        // Apply formulas
        applyROCCFormulas_(masterSheet, masterSheet.getLastRow());

        // Update source sheet with escalation status
        const zoneSheetName = zone ? `${zone} Zone Tracker` : null;
        if (zoneSheetName && row > 1) {
            const zoneSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(zoneSheetName);
            if (zoneSheet) {
                updateROCCEscalationStatus_(zoneSheet, row, 'Escalated to ROCC', now);
            }
        }

        // Show success toast
        SpreadsheetApp.getActiveSpreadsheet().toast(
            `Escalated to ROCC: ${data.sourceActionId}`,
            '✓ Sent to ROCC Operations',
            5
        );

        return { success: true, actionId: data.sourceActionId };

    } catch (error) {
        const msg = String(error && error.message ? error.message : error);
        Logger.log('ROCC escalation error: ' + msg);
        if (isROCCProtectionError_(msg)) {
            return { success: false, error: buildROCCProtectionMessage_(msg) };
        }
        return { success: false, error: msg };
    } finally {
        lock.releaseLock();
    }
}

// =============================================================================
// ROCC SYNC VERIFICATION & RESEND
// =============================================================================

/**
 * Setup a time-based trigger to verify ROCC items are synced
 * Runs every hour to check for missed ROCC items and resend them
 */
function setupROCCSyncVerificationTrigger() {
    // Remove existing verification triggers
    const triggers = ScriptApp.getProjectTriggers();
    let removed = 0;
    triggers.forEach(trigger => {
        if (trigger.getHandlerFunction() === 'verifyAndResendMissingROCCItems') {
            ScriptApp.deleteTrigger(trigger);
            removed++;
        }
    });

    // Create hourly trigger
    ScriptApp.newTrigger('verifyAndResendMissingROCCItems')
        .timeBased()
        .everyHours(1)
        .create();

    SpreadsheetApp.getActiveSpreadsheet().toast(
        'ROCC Sync Verification trigger created (runs hourly)',
        '✓ ROCC Sync Verification Active',
        5
    );
    Logger.log('ROCC Sync Verification trigger created');
}

/**
 * Remove the ROCC sync verification trigger
 */
function removeROCCSyncVerificationTrigger() {
    const triggers = ScriptApp.getProjectTriggers();
    let removed = 0;
    triggers.forEach(trigger => {
        if (trigger.getHandlerFunction() === 'verifyAndResendMissingROCCItems') {
            ScriptApp.deleteTrigger(trigger);
            removed++;
        }
    });
    SpreadsheetApp.getActiveSpreadsheet().toast(
        `ROCC Sync Verification trigger removed (${removed} triggers)`,
        'Trigger Removed',
        5
    );
    Logger.log(`Removed ${removed} ROCC Sync Verification triggers`);
}

/**
 * Verify all ROCC items are in the ROCC Master sheet and resend any missing
 * This is the main trigger function that runs hourly
 */
function verifyAndResendMissingROCCItems() {
    // Check if ROCC integration is enabled
    if (!isFeatureEnabled('ROCC_INTEGRATION')) {
        Logger.log('ROCC integration not enabled, skipping verification');
        return;
    }

    const roccSheetId = CONFIG.ROCC?.SHEET_ID || '';
    if (!roccSheetId || roccSheetId === 'YOUR_ROCC_SHEET_ID_HERE') {
        Logger.log('ROCC Sheet ID not configured, skipping verification');
        return;
    }

    try {
        const result = scanAndResendMissingROCCItems_();
        Logger.log(`ROCC Sync Verification: Checked ${result.checked}, Resent ${result.resent}, Errors: ${result.errors.length}`);
    } catch (error) {
        Logger.log('ROCC Sync Verification error: ' + error.message);
    }
}

/**
 * Manually run ROCC sync verification (from menu)
 * @return {void}
 */
function runROCCSyncVerificationNow() {
    const ui = SpreadsheetApp.getUi();

    // Check if ROCC integration is enabled
    if (!isFeatureEnabled('ROCC_INTEGRATION')) {
        ui.alert('ROCC Not Enabled', 'ROCC integration is not enabled in feature flags.', ui.ButtonSet.OK);
        return;
    }

    const roccSheetId = CONFIG.ROCC?.SHEET_ID || '';
    if (!roccSheetId || roccSheetId === 'YOUR_ROCC_SHEET_ID_HERE') {
        ui.alert('ROCC Not Configured', 'ROCC Sheet ID is not configured in Config.js', ui.ButtonSet.OK);
        return;
    }

    try {
        const result = scanAndResendMissingROCCItems_();

        let message = `ROCC Sync Verification Complete\n\n`;
        message += `Items checked: ${result.checked}\n`;
        message += `Items resent: ${result.resent}\n`;
        message += `Already in ROCC: ${result.alreadyInROCC}\n`;

        if (result.errors.length > 0) {
            message += `\nErrors (${result.errors.length}):\n${result.errors.slice(0, 5).join('\n')}`;
            if (result.errors.length > 5) message += `\n... and ${result.errors.length - 5} more`;
        }

        ui.alert('ROCC Sync Verification', message, ui.ButtonSet.OK);

        if (result.resent > 0) {
            SpreadsheetApp.getActiveSpreadsheet().toast(
                `Resent ${result.resent} missing items to ROCC`,
                '✓ ROCC Sync Complete',
                5
            );
        }

    } catch (error) {
        ui.alert('Error', 'Failed to run ROCC sync verification: ' + error.message, ui.ButtonSet.OK);
        Logger.log('ROCC Sync Verification error: ' + error.message);
    }
}

/**
 * Internal function to scan all Zone Trackers and resend missing ROCC items
 * @return {Object} Result { checked, resent, alreadyInROCC, errors }
 */
function scanAndResendMissingROCCItems_() {
    const roccSheetId = CONFIG.ROCC?.SHEET_ID;
    const roccSpreadsheet = SpreadsheetApp.openById(roccSheetId);
    const masterSheet = roccSpreadsheet.getSheetByName('ROCC_Master');

    if (!masterSheet) {
        throw new Error('ROCC_Master sheet not found');
    }

    // Get all existing Action IDs from ROCC_Master for fast lookup
    const existingActionIds = new Set();
    const lastRow = masterSheet.getLastRow();
    if (lastRow >= 2) {
        const headers = masterSheet.getRange(1, 1, 1, masterSheet.getLastColumn()).getValues()[0];
        const sourceActionIdCol = headers.indexOf('sourceActionId');
        if (sourceActionIdCol >= 0) {
            const actionIds = masterSheet.getRange(2, sourceActionIdCol + 1, lastRow - 1, 1).getValues();
            actionIds.forEach(row => {
                if (row[0]) existingActionIds.add(String(row[0]).trim());
            });
        }
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const zoneSheets = [
        CONFIG.SHEET_NAMES.EAST_ZONE,
        CONFIG.SHEET_NAMES.CENTRAL_ZONE,
        CONFIG.SHEET_NAMES.SOUTH_ZONE,
        CONFIG.SHEET_NAMES.WEST_ZONE
    ];

    let checked = 0;
    let resent = 0;
    let alreadyInROCC = 0;
    const errors = [];

    // Use lock to prevent concurrent operations
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) {
        throw new Error('System busy - could not acquire lock');
    }

    try {
        for (const sheetName of zoneSheets) {
            const sheet = ss.getSheetByName(sheetName);
            if (!sheet) continue;

            const sheetLastRow = sheet.getLastRow();
            if (sheetLastRow < 2) continue;

            const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
            const roccSupportCol = findROCCColumnByHeader_(headers, ['ROCC Support', 'isROCCRelated', 'ROCC_Support']);
            const actionIdCol = findROCCColumnByHeader_(headers, ['Action ID', 'ActionID', 'ID']);
            const statusCol = findROCCColumnByHeader_(headers, ['Status']);

            if (roccSupportCol <= 0 || actionIdCol <= 0) continue;

            // Get all data at once for performance
            const data = sheet.getRange(2, 1, sheetLastRow - 1, sheet.getLastColumn()).getValues();

            for (let i = 0; i < data.length; i++) {
                const row = data[i];
                const roccSupport = String(row[roccSupportCol - 1] || '').trim();
                const actionId = String(row[actionIdCol - 1] || '').trim();
                const status = statusCol > 0 ? String(row[statusCol - 1] || '').trim() : '';

                // Skip if not ROCC Support = Yes
                if (roccSupport !== 'Yes' && roccSupport !== 'TRUE' && roccSupport !== 'true') continue;

                // Skip if already closed/complete/done
                const statusLower = status.toLowerCase();
                if (statusLower === 'closed' || statusLower === 'complete' || statusLower === 'done' || statusLower === 'cancelled') continue;

                checked++;

                // Check if already in ROCC
                if (existingActionIds.has(actionId)) {
                    alreadyInROCC++;
                    continue;
                }

                // This item is missing from ROCC - resend it
                try {
                    const rowData = getROCCRowData_(sheet, i + 2, headers); // +2 for 1-based and header row
                    const sendResult = sendToROCCMaster_(masterSheet, rowData);

                    if (sendResult.success) {
                        resent++;
                        existingActionIds.add(actionId); // Add to set to avoid duplicates

                        // Update the ROCC Status in the Zone Tracker
                        updateROCCEscalationStatus_(sheet, i + 2, 'Sent to ROCC', new Date());
                    } else {
                        errors.push(`${actionId}: ${sendResult.error}`);
                    }
                } catch (err) {
                    errors.push(`${actionId}: ${err.message}`);
                }
            }
        }
    } finally {
        lock.releaseLock();
    }

    return { checked, resent, alreadyInROCC, errors };
}

/**
 * Send row data directly to ROCC_Master sheet
 * Used by sync verification to resend missing items
 * @param {Sheet} masterSheet - ROCC_Master sheet
 * @param {Object} data - Row data object from getROCCRowData_
 * @return {Object} Result { success, error }
 */
function sendToROCCMaster_(masterSheet, data) {
    try {
        if (!data.sourceActionId) {
            return { success: false, error: 'Missing Action ID' };
        }

        // Build row for ROCC_Master
        const now = new Date();
        const newRow = buildROCCMasterRow_(data, now);

        // Append row
        masterSheet.appendRow(newRow);
        const newRowNum = masterSheet.getLastRow();

        // Apply formulas
        applyROCCFormulas_(masterSheet, newRowNum);

        Logger.log(`ROCC Resend: ${data.sourceActionId} sent to ROCC`);
        return { success: true };

    } catch (error) {
        const msg = String(error && error.message ? error.message : error);
        Logger.log('sendToROCCMaster_ error: ' + msg);
        return { success: false, error: msg };
    }
}

// =============================================================================
// ROCC ITEMS SORTING
// =============================================================================

/**
 * Sort Zone Tracker to show ROCC items at the top
 * Sorts by: 1) ROCC Support (Yes first), 2) Priority (Critical first), 3) Date Entered (newest first)
 * @param {string} zoneName - Zone name (East, Central, South, West) or 'All' for all zones
 * @return {number} Number of sheets sorted
 */
function sortROCCItemsToTop(zoneName) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const zones = zoneName === 'All'
        ? ['East', 'Central', 'South', 'West']
        : [zoneName];

    let sortedSheets = 0;

    for (const zone of zones) {
        const sheetName = CONFIG.ZONE_SHEETS?.[zone] || CONFIG.SHEET_NAMES?.[zone.toUpperCase() + '_ZONE'];
        const sheet = ss.getSheetByName(sheetName);
        if (!sheet) continue;

        const lastRow = sheet.getLastRow();
        if (lastRow < 3) continue; // Need at least header + 2 data rows to sort

        const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        const roccSupportCol = findROCCColumnByHeader_(headers, ['ROCC Support', 'isROCCRelated', 'ROCC_Support']);
        const priorityCol = findROCCColumnByHeader_(headers, ['Priority']);
        const dateEnteredCol = findROCCColumnByHeader_(headers, ['Date Entered', 'DateEntered']);
        const statusCol = findROCCColumnByHeader_(headers, ['Status']);

        if (roccSupportCol <= 0) continue;

        // Sort data range (exclude header)
        const dataRange = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn());

        // Build sort specification:
        // 1. Status (Open items first - Not Closed/Complete/Cancelled)
        // 2. ROCC Support (Yes first)
        // 3. Priority (Critical, High, Medium, Low)
        // 4. Date Entered (newest first)
        const sortSpecs = [];

        if (statusCol > 0) {
            sortSpecs.push({ column: statusCol, ascending: true }); // Open < Closed alphabetically
        }
        sortSpecs.push({ column: roccSupportCol, ascending: false }); // Yes > No/empty
        if (priorityCol > 0) {
            sortSpecs.push({ column: priorityCol, ascending: true }); // Critical < High < Medium < Low alphabetically
        }
        if (dateEnteredCol > 0) {
            sortSpecs.push({ column: dateEnteredCol, ascending: false }); // Newest first
        }

        dataRange.sort(sortSpecs);
        sortedSheets++;
    }

    return sortedSheets;
}

/**
 * Sort all Zone Trackers to show ROCC items at the top (menu function)
 */
function sortAllZoneTrackersROCCFirst() {
    const ui = SpreadsheetApp.getUi();
    const result = ui.alert(
        'Sort ROCC Items to Top',
        'This will sort all Zone Trackers to show:\n' +
        '1. Open items first (not Closed/Complete)\n' +
        '2. ROCC Support items at the top\n' +
        '3. By Priority (Critical → Low)\n' +
        '4. By Date Entered (newest first)\n\n' +
        'Continue?',
        ui.ButtonSet.YES_NO
    );

    if (result !== ui.Button.YES) return;

    const sortedCount = sortROCCItemsToTop('All');

    ui.alert('Sorting Complete', `Sorted ${sortedCount} Zone Tracker sheet(s).`, ui.ButtonSet.OK);
    SpreadsheetApp.getActiveSpreadsheet().toast(
        `Sorted ${sortedCount} sheets with ROCC items at top`,
        '✓ Sorting Complete',
        5
    );
}

/**
 * Sort current Zone Tracker to show ROCC items at the top
 */
function sortCurrentZoneTrackerROCCFirst() {
    const sheet = SpreadsheetApp.getActiveSheet();
    const sheetName = sheet.getName();

    // Determine zone from sheet name via CONFIG
    const zoneSheets = (typeof CONFIG !== 'undefined' && CONFIG.ZONE_SHEETS) ? CONFIG.ZONE_SHEETS : {};
    const zone = Object.entries(zoneSheets).find(([, name]) => name === sheetName)?.[0] || null;

    if (!zone) {
        SpreadsheetApp.getUi().alert('Not a Zone Tracker', 'Please select a Zone Tracker sheet first.', SpreadsheetApp.getUi().ButtonSet.OK);
        return;
    }

    sortROCCItemsToTop(zone);
    SpreadsheetApp.getActiveSpreadsheet().toast(
        `Sorted ${zone} Zone Tracker with ROCC items at top`,
        '✓ Sorting Complete',
        5
    );
}
