/**
 * ============================================================================
 * SETUPSCRIPT.GS - INITIAL SETUP MODULE
 * ============================================================================
 * ASU Process Engineering Tracker v2.0
 *
 * Initial setup and configuration:
 * - Creates all required sheets
 * - Sets up headers and formatting
 * - Populates reference data
 * - Configures data validation
 * - Sets up triggers
 *
 * @version 2.0.0
 * @requires Config.gs, Schema.gs
 * ============================================================================
 */
// ============================================================================
// MAIN SETUP FUNCTION
// ============================================================================
/**
 * Run complete setup for new tracker
 * This is the primary entry point for setting up the system
 */
function setupNewTracker() {
    const ui = SpreadsheetApp.getUi();
    const response = ui.alert('🚀 ASU Tracker Setup', 'This will set up the Process Engineering Tracker with all required sheets and configuration.\n\n' +
        'Existing sheets with the same names will be preserved.\n\n' +
        'Continue with setup?', ui.ButtonSet.YES_NO);
    if (response !== ui.Button.YES) {
        ui.alert('Setup cancelled.');
        return;
    }
    try {
        logMessage('INFO', 'Starting tracker setup');
        // Step 1: Create sheets
        ui.alert('Step 1/5', 'Creating sheets...', ui.ButtonSet.OK);
        const sheetsCreated = createAllSheets();
        // Step 2: Set up headers
        ui.alert('Step 2/5', 'Setting up headers and formatting...', ui.ButtonSet.OK);
        setupAllHeaders();
        // Step 3: Apply formatting
        ui.alert('Step 3/5', 'Applying conditional formatting...', ui.ButtonSet.OK);
        applyConditionalFormatting();
        // Step 4: Set up data validation
        ui.alert('Step 4/5', 'Setting up data validation...', ui.ButtonSet.OK);
        setupDataValidation();
        // Step 5: Populate reference data
        ui.alert('Step 5/5', 'Populating reference data...', ui.ButtonSet.OK);
        populateReferenceData();
        // Step 6: Set up triggers (optional)
        if (isFeatureEnabled('AUTOMATED_TRIGGERS')) {
            setupTriggers();
        }
        // Create menu
        createCustomMenu();
        logMessage('INFO', 'Tracker setup complete');
        ui.alert('✅ Setup Complete!', 'ASU Process Engineering Tracker has been set up successfully!\n\n' +
            `Sheets created: ${sheetsCreated}\n` +
            `Pilot Plant: ${CONFIG.DEPLOYMENT.PILOT_PLANT}\n` +
            `Phase: ${CONFIG.DEPLOYMENT.PHASE}\n\n` +
            'Use the "🚀 ASU Tracker" menu to get started.', ui.ButtonSet.OK);
    }
    catch (error) {
        logMessage('ERROR', 'Setup failed', { error: error.message });
        ui.alert('❌ Setup Failed', 'Error: ' + error.message, ui.ButtonSet.OK);
    }
}
// ============================================================================
// SHEET CREATION
// ============================================================================
/**
 * Create all required sheets
 * @return {number} Number of sheets created
 */
function createAllSheets() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let created = 0;
    // Core sheets to create
    const sheets = [
        CONFIG.SHEET_NAMES.ACTION_TRACKER,
        CONFIG.SHEET_NAMES.MEETING_LOG,
        CONFIG.SHEET_NAMES.DASHBOARD,
        CONFIG.SHEET_NAMES.ARCHIVE,
        CONFIG.SHEET_NAMES.REFERENCE_DATA,
        CONFIG.SHEET_NAMES.EMAIL_CONFIG,
        CONFIG.SHEET_NAMES.SYSTEM_SETTINGS
    ];
    // Add zone sheets if multi-plant enabled
    if (isFeatureEnabled('MULTI_PLANT')) {
        sheets.push(CONFIG.SHEET_NAMES.ZONE_EAST, CONFIG.SHEET_NAMES.ZONE_CENTRAL, CONFIG.SHEET_NAMES.ZONE_SOUTH, CONFIG.SHEET_NAMES.ZONE_WEST);
    }
    // Create each sheet if it doesn't exist
    sheets.forEach(sheetName => {
        if (!ss.getSheetByName(sheetName)) {
            ss.insertSheet(sheetName);
            created++;
            logMessage('INFO', `Created sheet: ${sheetName}`);
        }
    });
    // Organize sheet order
    organizeSheets(ss);
    return created;
}
/**
 * Organize sheets in logical order
 * @param {Spreadsheet} ss - Spreadsheet object
 */
function organizeSheets(ss) {
    const desiredOrder = [
        CONFIG.SHEET_NAMES.DASHBOARD,
        CONFIG.SHEET_NAMES.ACTION_TRACKER,
        CONFIG.SHEET_NAMES.MEETING_LOG,
        CONFIG.SHEET_NAMES.ZONE_EAST,
        CONFIG.SHEET_NAMES.ZONE_CENTRAL,
        CONFIG.SHEET_NAMES.ZONE_SOUTH,
        CONFIG.SHEET_NAMES.ZONE_WEST,
        CONFIG.SHEET_NAMES.REFERENCE_DATA,
        CONFIG.SHEET_NAMES.ARCHIVE,
        CONFIG.SHEET_NAMES.EMAIL_CONFIG,
        CONFIG.SHEET_NAMES.SYSTEM_SETTINGS
    ];
    desiredOrder.forEach((sheetName, index) => {
        const sheet = ss.getSheetByName(sheetName);
        if (sheet) {
            ss.setActiveSheet(sheet);
            ss.moveActiveSheet(index + 1);
        }
    });
}
// ============================================================================
// HEADER SETUP
// ============================================================================
/**
 * Set up headers for all sheets
 */
function setupAllHeaders() {
    setupActionTrackerHeaders();
    setupMeetingLogHeaders();
    setupDashboardHeaders();
    setupReferenceDataHeaders();
    setupArchiveHeaders();
    // Setup zone tracker sheets if multi-plant enabled
    if (isFeatureEnabled('MULTI_PLANT')) {
        setupZoneTrackerHeaders();
    }
}
/**
 * Set up Zone Tracker headers for all zone sheets
 */
function setupZoneTrackerHeaders() {
    function getZoneColorForSetup_(zoneName, fallbackColor) {
        try {
            const z = String(zoneName || '').trim();
            const candidates = [
                z,
                z ? (z.charAt(0).toUpperCase() + z.slice(1).toLowerCase()) : '',
                z ? z.toUpperCase() : ''
            ].filter(Boolean);
            let zoneCfg = null;
            // Prefer shared Config helper if available
            try {
                if (typeof getZoneConfig === 'function')
                    zoneCfg = getZoneConfig(candidates[0]);
            }
            catch (e) { }
            // Fall back to CONFIG.ZONES map
            if (!zoneCfg && typeof CONFIG !== 'undefined' && CONFIG && CONFIG.ZONES) {
                for (const key of candidates) {
                    if (CONFIG.ZONES[key]) {
                        zoneCfg = CONFIG.ZONES[key];
                        break;
                    }
                }
            }
            return (zoneCfg && (zoneCfg.color || zoneCfg.primaryColor)) || fallbackColor || '#006272';
        }
        catch (e) {
            return fallbackColor || '#006272';
        }
    }
    const zoneSheets = [
        { name: CONFIG.SHEET_NAMES.ZONE_EAST, color: getZoneColorForSetup_('East', '#006272') },
        { name: CONFIG.SHEET_NAMES.ZONE_CENTRAL, color: getZoneColorForSetup_('Central', '#B85C38') },
        { name: CONFIG.SHEET_NAMES.ZONE_SOUTH, color: getZoneColorForSetup_('South', '#2D5A3D') },
        { name: CONFIG.SHEET_NAMES.ZONE_WEST, color: getZoneColorForSetup_('West', '#5C4B7A') }
    ];
    zoneSheets.forEach(zoneInfo => {
        const sheet = getSheet(zoneInfo.name);
        if (!sheet)
            return;
        // Zone trackers should include ALL Full Entry fields (not the slim Action Tracker schema).
        // To avoid breaking existing workbooks, we DO NOT reorder columns here.
        // Instead, we ensure the required headers exist (append missing headers to the right).
        const desiredHeaders = (typeof HEADERS !== 'undefined' && HEADERS && HEADERS.ZONE_TRACKER && HEADERS.ZONE_TRACKER.length)
            ? HEADERS.ZONE_TRACKER
            : HEADERS.ACTION_TRACKER;
        const normalizeHeader_ = (h) => String(h || '').trim().toLowerCase().replace(/\s+/g, ' ');
        const getLastNonEmptyHeaderColForSetup_ = (headersRow) => {
            const arr = Array.isArray(headersRow) ? headersRow : [];
            for (let i = arr.length - 1; i >= 0; i--) {
                const v = arr[i];
                if (v !== null && v !== undefined && String(v).trim() !== '')
                    return i + 1;
            }
            return 1;
        };
        const existingLastCol = Math.max(sheet.getLastColumn(), desiredHeaders.length);
        const headersAll = sheet.getRange(1, 1, 1, existingLastCol).getDisplayValues()[0] || [];
        const existingNormSet = {};
        for (let i = 0; i < headersAll.length; i++) {
            const key = normalizeHeader_(headersAll[i]);
            if (!key)
                continue;
            if (existingNormSet[key] === undefined)
                existingNormSet[key] = i + 1; // 1-based col
        }
        // Append missing required headers (do not reorder existing columns)
        let writeCol = getLastNonEmptyHeaderColForSetup_(headersAll) + 1;
        const added = [];
        desiredHeaders.forEach((h) => {
            const key = normalizeHeader_(h);
            if (!key)
                return;
            if (existingNormSet[key] !== undefined)
                return;
            try {
                sheet.getRange(1, writeCol).setValue(String(h));
                existingNormSet[key] = writeCol;
                added.push(String(h));
                writeCol++;
            }
            catch (e) { }
        });
        // Format header row across the effective header width (bounded to avoid far-right formatting-only columns)
        const newLastCol = Math.max(1, getLastNonEmptyHeaderColForSetup_(sheet.getRange(1, 1, 1, Math.max(existingLastCol, desiredHeaders.length + added.length + 5)).getDisplayValues()[0] || []));
        const headerRange = sheet.getRange(1, 1, 1, newLastCol);
        headerRange
            .setBackground(zoneInfo.color)
            .setFontColor('#ffffff')
            .setFontWeight('bold')
            .setHorizontalAlignment('center')
            .setVerticalAlignment('middle');
        // Freeze header row (and Action ID column)
        sheet.setFrozenRows(1);
        try {
            sheet.setFrozenColumns(1);
        }
        catch (e) { }
        // Column width overrides for common fields (only apply to columns that exist).
        const widthByHeader = {
            'action id': 170,
            'date entered': 135,
            'date modified': 135,
            'entered by': 180,
            'plant': 140,
            'zone': 90,
            'system tag': 140,
            'equipment type': 160,
            'category': 170,
            'sub-category': 150,
            'production impact': 150,
            'production risk': 150,
            'issue description': 380,
            'immediate action': 320,
            'corrective action': 320,
            'responsible': 200,
            'priority': 120,
            'target date': 130,
            'status': 140,
            '% complete': 110,
            'completion date': 135,
            'wo number': 160,
            'wo status': 130,
            'wo follow-up date': 140,
            'moc required': 130,
            'moc sap#': 160,
            'moc status': 130,
            'moc follow-up date': 140,
            'root cause': 260,
            'actual cost': 120,
            'lessons learned': 260,
            'rocc support': 130,
            'support needed': 200,
            'rocc notes': 260,
            'rocc status': 150,
            'production loss hours': 150,
            'production loss value': 150,
            'potential dollars': 150,
            'days open': 110,
            'overdue flag': 120,
            'notes': 260
        };
        try {
            const hdrNow = sheet.getRange(1, 1, 1, newLastCol).getDisplayValues()[0] || [];
            for (let c = 0; c < hdrNow.length; c++) {
                const key = normalizeHeader_(hdrNow[c]);
                const w = widthByHeader[key];
                if (w) {
                    try {
                        sheet.setColumnWidth(c + 1, w);
                    }
                    catch (e) { }
                }
            }
        }
        catch (e) { }
        logMessage('INFO', `Set up zone tracker headers: ${zoneInfo.name}` + (added.length ? ` (added ${added.length} col(s))` : ''));
    });
}
/**
 * Set up Action Tracker headers
 */
function setupActionTrackerHeaders() {
    const sheet = getSheet(CONFIG.SHEET_NAMES.ACTION_TRACKER);
    if (!sheet)
        return;
    const headers = HEADERS.ACTION_TRACKER;
    // Set headers
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setValues([headers]);
    // Format header row
    headerRange
        .setBackground('#1a5276')
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
    // Freeze header row
    sheet.setFrozenRows(1);
    // Set column widths for slim 16-column schema
    const columnWidths = {
        1: 160, // A: Action ID
        2: 140, // B: Plant
        3: 90, // C: Zone
        4: 130, // D: System Tag
        5: 150, // E: Category
        6: 360, // F: Issue Description
        7: 280, // G: Immediate Action
        8: 280, // H: Corrective Action
        9: 170, // I: Responsible
        10: 110, // J: Priority
        11: 125, // K: Target Date
        12: 130, // L: Status
        13: 95, // M: Days Open
        14: 120, // N: ROCC Support
        15: 260, // O: ROCC Notes
        16: 150 // P: ROCC Status
    };
    for (let col in columnWidths) {
        sheet.setColumnWidth(parseInt(col), columnWidths[col]);
    }
    // Clean up / focus view: hide any extra columns beyond the slim Action Tracker schema.
    // (We hide instead of deleting to avoid accidental data loss.)
    try {
        const lastCol = sheet.getLastColumn();
        if (lastCol > headers.length) {
            sheet.hideColumns(headers.length + 1, lastCol - headers.length);
        }
    }
    catch (e) { }
    // Apply key number/date formats
    try {
        // Target Date (K) - ISO-style date like the screenshot (yyyy-mm-dd)
        sheet.getRange(2, 11, Math.max(sheet.getMaxRows() - 1, 1), 1).setNumberFormat('yyyy-mm-dd');
    }
    catch (e) { }
    try {
        // Days Open (M) - integer
        sheet.getRange(2, 13, Math.max(sheet.getMaxRows() - 1, 1), 1).setNumberFormat('0');
    }
    catch (e) { }
}
/**
 * Set up Meeting Log headers
 */
function setupMeetingLogHeaders() {
    const sheet = getSheet(CONFIG.SHEET_NAMES.MEETING_LOG);
    if (!sheet)
        return;
    // Ensure Meeting Log schema is canonical (migrates/reorders existing columns safely).
    try {
        if (typeof ensureMeetingLogSchema_ === 'function') {
            ensureMeetingLogSchema_();
        }
    }
    catch (e) {
        // Fall back to raw header write below
    }
    const headers = HEADERS.MEETING_LOG;
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setValues([headers]);
    headerRange
        .setBackground('#27ae60')
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
}
/**
 * Set up Dashboard headers
 */
function setupDashboardHeaders() {
    const sheet = getSheet(CONFIG.SHEET_NAMES.DASHBOARD);
    if (!sheet)
        return;
    // Build the full Dashboard layout (sheet-based executive dashboard).
    // This is intentionally idempotent and safe to rerun.
    try {
        if (typeof refreshDashboardFromSheet_ === 'function') {
            refreshDashboardFromSheet_(sheet, true);
            return;
        }
    }
    catch (e) {
        // Fall back to a minimal title if the dashboard builder isn't available.
    }
    try {
        sheet.clear();
        sheet.getRange('A1:H1').merge();
        sheet.getRange('A1').setValue('📊 ASU Process Engineering Dashboard');
        sheet.getRange('A1').setFontSize(18).setFontWeight('bold');
    }
    catch (e) { }
}
/**
 * Set up Reference Data headers
 */
function setupReferenceDataHeaders() {
    const sheet = getSheet(CONFIG.SHEET_NAMES.REFERENCE_DATA);
    if (!sheet)
        return;
    const headers = HEADERS.REFERENCE_DATA;
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setValues([headers]);
    headerRange
        .setBackground('#8e44ad')
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
    // Add sample data for cascading dropdowns
    // Format: [Type, Name, Email, Zone, Plant, Active]
    const sampleData = [
        ['ROCC', 'ROCC Shift 1', 'rocc.shift1@asu.com', 'All', '', 'Yes'],
        ['ROCC', 'ROCC Shift 2', 'rocc.shift2@asu.com', 'All', '', 'Yes'],
        ['ROCC', 'ROCC Shift 3', 'rocc.shift3@asu.com', 'All', '', 'Yes'],
        ['SIO Process Engineer', 'SIO Engineer - East', 'sio.east@asu.com', 'East', 'Bozrah', 'Yes'],
        ['SIO Process Engineer', 'SIO Engineer - Central', 'sio.central@asu.com', 'Central', 'Minooka', 'Yes'],
        ['SIO Process Engineer', 'SIO Engineer - South', 'sio.south@asu.com', 'South', 'Clarksville', 'Yes'],
        ['SIO Process Engineer', 'SIO Engineer - West', 'sio.west@asu.com', 'West', 'Phoenix', 'Yes'],
        ['Zone Engineer', 'Zone Engineer - East', 'zone.east@asu.com', 'East', '', 'Yes'],
        ['Zone Engineer', 'Zone Engineer - Central', 'zone.central@asu.com', 'Central', '', 'Yes'],
        ['Zone Engineer', 'Zone Engineer - South', 'zone.south@asu.com', 'South', '', 'Yes'],
        ['Zone Engineer', 'Zone Engineer - West', 'zone.west@asu.com', 'West', '', 'Yes'],
        ['AFF', 'AFF Engineer 1', 'aff1@asu.com', 'All', '', 'Yes'],
        ['AFF', 'AFF Engineer 2', 'aff2@asu.com', 'All', '', 'Yes'],
        ['Controls', 'Controls Engineer - East', 'controls.east@asu.com', 'East', '', 'Yes'],
        ['Controls', 'Controls Engineer - Central', 'controls.central@asu.com', 'Central', '', 'Yes'],
        ['Controls', 'Controls Engineer - South', 'controls.south@asu.com', 'South', '', 'Yes'],
        ['Controls', 'Controls Engineer - West', 'controls.west@asu.com', 'West', '', 'Yes'],
        ['Maintenance/Reliability', 'Maintenance Supervisor - East', 'maint.east@asu.com', 'East', '', 'Yes'],
        ['Maintenance/Reliability', 'Maintenance Supervisor - Central', 'maint.central@asu.com', 'Central', '', 'Yes'],
        ['Maintenance/Reliability', 'Maintenance Supervisor - South', 'maint.south@asu.com', 'South', '', 'Yes'],
        ['Maintenance/Reliability', 'Maintenance Supervisor - West', 'maint.west@asu.com', 'West', '', 'Yes']
    ];
    if (sheet.getLastRow() < 2) {
        sheet.getRange(2, 1, sampleData.length, sampleData[0].length).setValues(sampleData);
    }
    // Set column widths
    sheet.setColumnWidth(1, 180); // Type
    sheet.setColumnWidth(2, 200); // Name
    sheet.setColumnWidth(3, 200); // Email
    sheet.setColumnWidth(4, 80); // Zone
    sheet.setColumnWidth(5, 100); // Plant
    sheet.setColumnWidth(6, 60); // Active
}
/**
 * Set up Archive headers (same as Action Tracker + archive columns)
 */
function setupArchiveHeaders() {
    const sheet = getSheet(CONFIG.SHEET_NAMES.ARCHIVE);
    if (!sheet)
        return;
    const headers = [...HEADERS.ACTION_TRACKER, 'Archive Date', 'Archive Reason'];
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setValues([headers]);
    headerRange
        .setBackground('#7f8c8d')
        .setFontColor('#ffffff')
        .setFontWeight('bold');
    sheet.setFrozenRows(1);
}
// ============================================================================
// DATA VALIDATION
// ============================================================================
/**
 * Remove dropdown-style data validations (VALUE_IN_LIST / VALUE_IN_RANGE) from all sheets.
 * Note: We keep non-dropdown validations (dates, numbers) and checkboxes.
 */
function setupDataValidation() {
    removeAllDropdownValidations_();
}
/**
 * Remove dropdown validations across the entire workbook.
 * This intentionally does NOT remove checkbox validations.
 */
function removeAllDropdownValidations_() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = ss.getSheets();
    const criteria = SpreadsheetApp.DataValidationCriteria;
    const VALUE_IN_LIST = criteria.VALUE_IN_LIST;
    const VALUE_IN_RANGE = criteria.VALUE_IN_RANGE;
    let clearedCells = 0;
    let sheetsTouched = 0;
    sheets.forEach(sheet => {
        try {
            const rows = sheet.getMaxRows();
            const cols = sheet.getMaxColumns();
            if (rows < 1 || cols < 1)
                return;
            const range = sheet.getRange(1, 1, rows, cols);
            const dvs = range.getDataValidations();
            if (!dvs || dvs.length === 0)
                return;
            let changed = false;
            for (let r = 0; r < dvs.length; r++) {
                const row = dvs[r];
                if (!row)
                    continue;
                for (let c = 0; c < row.length; c++) {
                    const dv = row[c];
                    if (!dv)
                        continue;
                    try {
                        const t = dv.getCriteriaType();
                        if (t === VALUE_IN_LIST || t === VALUE_IN_RANGE) {
                            row[c] = null;
                            changed = true;
                            clearedCells++;
                        }
                    }
                    catch (e) {
                        // Ignore any unexpected DV objects
                    }
                }
            }
            if (changed) {
                range.setDataValidations(dvs);
                sheetsTouched++;
            }
        }
        catch (e) {
            // Keep going even if one sheet fails
        }
    });
    try {
        ss.toast(`Removed dropdowns from ${sheetsTouched} sheet(s) (${clearedCells} cell(s))`, '🧹 Dropdowns Removed', 6);
    }
    catch (e) { }
}
/**
 * Set up Action Tracker data validation
 * Updated for 31-column schema
 */
function setupActionTrackerValidation() {
    // Dropdown validations removed by request.
    // Intentionally left as a no-op to prevent re-introducing dropdowns.
    return;
}
/**
 * Set up Meeting Log data validation
 */
function setupMeetingLogValidation() {
    // Dropdown validations removed by request.
    // Intentionally left as a no-op to prevent re-introducing dropdowns.
    return;
}
// ============================================================================
// CONDITIONAL FORMATTING
// ============================================================================
/**
 * Apply conditional formatting to Action Tracker
 */
function applyConditionalFormatting() {
    const sheet = getSheet(CONFIG.SHEET_NAMES.ACTION_TRACKER);
    if (!sheet)
        return;
    const range = sheet.getRange('A2:U1000');
    // Clear existing rules
    sheet.clearConditionalFormatRules();
    const rules = [];
    // Critical safety - red background
    rules.push(SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied('=$M2="Critical"')
        .setBackground('#fadbd8')
        .setRanges([range])
        .build());
    // High safety - orange background
    rules.push(SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied('=$M2="High"')
        .setBackground('#fdebd0')
        .setRanges([range])
        .build());
    // Overdue - yellow highlight on target date
    const targetDateRange = sheet.getRange('L2:L1000');
    rules.push(SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied('=AND($L2<TODAY(),$Q2<>"Closed",$Q2<>"Cancelled")')
        .setBackground('#f9e79f')
        .setRanges([targetDateRange])
        .build());
    // Closed - strikethrough
    rules.push(SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied('=$Q2="Closed"')
        .setStrikethrough(true)
        .setFontColor('#7f8c8d')
        .setRanges([range])
        .build());
    sheet.setConditionalFormatRules(rules);
}
// ============================================================================
// REFERENCE DATA
// ============================================================================
/**
 * Populate reference data sheet with initial data
 */
function populateReferenceData() {
    const sheet = getSheet(CONFIG.SHEET_NAMES.REFERENCE_DATA);
    if (!sheet)
        return;
    // Check if already populated
    const existingData = sheet.getRange('A2').getValue();
    if (existingData) {
        logMessage('INFO', 'Reference data already populated');
        return;
    }
    // Sample reference data (placeholder - replace with real data)
    const sampleData = [
        ['Process Engineer 1', 'engineer1@asu.com', 'Process Engineer', 'Bozrah', 'East', 'Yes'],
        ['Zone Engineer East', 'zone.east@asu.com', 'Zone Engineer', 'Bozrah', 'East', 'Yes'],
        ['Lead Operator 1', 'operator1@asu.com', 'Lead Operator', 'Bozrah', 'East', 'Yes'],
        ['Plant Manager Bozrah', 'pm.bozrah@asu.com', 'Plant Manager', 'Bozrah', 'East', 'Yes'],
        ['ROCC Rep', 'rocc.rep@asu.com', 'ROCC Representative', 'All', 'All', 'Yes']
    ];
    sheet.getRange(2, 1, sampleData.length, sampleData[0].length).setValues(sampleData);
    logMessage('INFO', 'Reference data populated with sample entries');
}
// ============================================================================
// UTILITY FUNCTIONS
// ============================================================================
/**
 * Reset the tracker (for testing)
 * Clears all data but preserves structure
 */
function resetTracker() {
    const ui = SpreadsheetApp.getUi();
    const response = ui.alert('⚠️ Reset Tracker', 'This will DELETE ALL DATA in the Action Tracker and Meeting Log sheets.\n\n' +
        'This action cannot be undone!\n\n' +
        'Are you absolutely sure?', ui.ButtonSet.YES_NO);
    if (response === ui.Button.YES) {
        const confirmResponse = ui.alert('⚠️ Final Confirmation', 'Type "RESET" in the next dialog to confirm...', ui.ButtonSet.OK_CANCEL);
        if (confirmResponse === ui.Button.OK) {
            // Clear Action Tracker
            const actionSheet = getSheet(CONFIG.SHEET_NAMES.ACTION_TRACKER);
            if (actionSheet && actionSheet.getLastRow() > 1) {
                actionSheet.getRange(2, 1, actionSheet.getLastRow() - 1, actionSheet.getLastColumn()).clearContent();
            }
            // Clear Meeting Log
            const meetingSheet = getSheet(CONFIG.SHEET_NAMES.MEETING_LOG);
            if (meetingSheet && meetingSheet.getLastRow() > 1) {
                meetingSheet.getRange(2, 1, meetingSheet.getLastRow() - 1, meetingSheet.getLastColumn()).clearContent();
            }
            // Reset sequences
            resetAllSequences();
            ui.alert('✅ Reset Complete', 'All data has been cleared.', ui.ButtonSet.OK);
        }
    }
}
/**
 * Run a quick system test
 */
function runSystemTest() {
    const ui = SpreadsheetApp.getUi();
    const results = [];
    // Test sheet existence
    const requiredSheets = [
        CONFIG.SHEET_NAMES.ACTION_TRACKER,
        CONFIG.SHEET_NAMES.MEETING_LOG,
        CONFIG.SHEET_NAMES.DASHBOARD
    ];
    requiredSheets.forEach(sheetName => {
        const exists = getSheet(sheetName) !== null;
        results.push(`${sheetName}: ${exists ? '✅' : '❌'}`);
    });
    // Test ID generation
    try {
        const testActionId = generateActionId(CONFIG.DEPLOYMENT.PILOT_PLANT);
        results.push(`ID Generation: ✅ (${testActionId})`);
    }
    catch (e) {
        results.push('ID Generation: ❌ ' + e.message);
    }
    // Test configuration
    const configValid = validateConfig();
    results.push(`Configuration: ${configValid.valid ? '✅' : '⚠️ ' + configValid.errors.join(', ')}`);
    ui.alert('System Test Results', results.join('\n'), ui.ButtonSet.OK);
}
// ============================================================================
// MIGRATION (EXISTING WORKBOOKS)
// ============================================================================
/**
 * Safe migration helper for installing ASU Tracker into an existing workbook WITHOUT losing data.
 *
 * What it does:
 * - Creates timestamped BACKUP copies of relevant tracker sheets before any changes
 * - Migrates Action Tracker + Zone Tracker sheets to the ASU "slim" 16-column schema
 *   (Action ID, Plant, Zone, System Tag, Category, Issue Description, Immediate Action, Corrective Action,
 *    Responsible, Priority, Target Date, Status, Days Open, ROCC Support, ROCC Notes, ROCC Status)
 * - Optionally rebuilds Zone Trackers from Action Tracker (splits by Zone)
 * - Rebuilds dashboards (main + zone dashboards)
 *
 * Notes:
 * - This is intentionally conservative. It preserves original data via backup sheets.
 * - It does NOT delete any backup sheets.
 */
function migrateExistingWorkbookPreservingData() {
    const ui = SpreadsheetApp.getUi();
    try {
        if (typeof requireManagerOrAdmin_ === 'function')
            requireManagerOrAdmin_();
    }
    catch (e) {
        ui.alert('Access Denied', String(e && e.message ? e.message : e), ui.ButtonSet.OK);
        return;
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = Session.getScriptTimeZone ? Session.getScriptTimeZone() : 'Etc/GMT';
    const stamp = Utilities.formatDate(new Date(), tz, 'yyyyMMdd-HHmmss');
    const proceed = ui.alert('🧳 Migrate Existing Workbook (Safe)', 'This will create BACKUP copies of Action Tracker and Zone Tracker sheets, then align them to the ASU Tracker schema.\n\n' +
        'No backups will be deleted.\n\n' +
        'Continue?', ui.ButtonSet.YES_NO);
    if (proceed !== ui.Button.YES)
        return;
    // Ensure the core tracker sheets exist (does NOT overwrite existing sheets).
    try {
        if (typeof createAllSheets === 'function')
            createAllSheets();
    }
    catch (e) { }
    const report = [];
    // 1) Migrate Action Tracker in-place (backup first if headers differ)
    try {
        const sh = ss.getSheetByName(CONFIG.SHEET_NAMES.ACTION_TRACKER);
        if (sh) {
            const did = migrateSheetToAsuActionSchema_(sh, stamp, { sheetRole: 'Action Tracker', deriveZone: true });
            report.push(`Action Tracker: ${did.changed ? 'migrated' : 'already OK'} (backup: ${did.backupName || 'none'})`);
        }
        else {
            report.push('Action Tracker: missing (will be created by setup headers if you run setup)');
        }
    }
    catch (e) {
        report.push('Action Tracker: ERROR - ' + String(e && e.message ? e.message : e));
    }
    // 2) Migrate Zone Trackers in-place (backup first if headers differ)
    try {
        const zoneMap = CONFIG.ZONE_SHEETS || {};
        Object.keys(zoneMap).forEach(zoneName => {
            const sheetName = zoneMap[zoneName];
            const sh = ss.getSheetByName(sheetName);
            if (!sh) {
                report.push(`${zoneName} Zone Tracker: missing`);
                return;
            }
            const did = migrateSheetToAsuActionSchema_(sh, stamp, { sheetRole: `${zoneName} Zone Tracker`, deriveZone: false });
            report.push(`${zoneName} Zone Tracker: ${did.changed ? 'migrated' : 'already OK'} (backup: ${did.backupName || 'none'})`);
        });
    }
    catch (e) {
        report.push('Zone Trackers: ERROR - ' + String(e && e.message ? e.message : e));
    }
    // 3) Optionally rebuild Zone Trackers from Action Tracker (splitting by Zone)
    const rebuildZones = ui.alert('Rebuild Zone Trackers from Action Tracker?', 'If your old workbook had a single Action Tracker, choose YES to rebuild the 4 Zone Tracker sheets from it (split by Zone).\n\n' +
        'This will BACKUP each Zone Tracker first, then replace its rows.\n\n' +
        'Continue?', ui.ButtonSet.YES_NO);
    if (rebuildZones === ui.Button.YES) {
        try {
            const res = rebuildZoneTrackersFromActionTracker_({ stamp });
            report.push(`Rebuilt Zone Trackers from Action Tracker: ${res.totalRows} row(s) distributed`);
        }
        catch (e) {
            report.push('Rebuild Zone Trackers: ERROR - ' + String(e && e.message ? e.message : e));
        }
    }
    else {
        report.push('Rebuild Zone Trackers: skipped');
    }
    // 4) Rebuild dashboards
    try {
        if (typeof setupZoneDashboards === 'function')
            setupZoneDashboards();
        report.push('Zone Dashboards: refreshed');
    }
    catch (e) {
        report.push('Zone Dashboards: WARN - ' + String(e && e.message ? e.message : e));
    }
    try {
        const dash = ss.getSheetByName(CONFIG.SHEET_NAMES.DASHBOARD);
        if (dash && typeof refreshDashboardFromSheet_ === 'function') {
            refreshDashboardFromSheet_(dash, true);
            report.push('Main Dashboard: refreshed');
        }
    }
    catch (e) {
        report.push('Main Dashboard: WARN - ' + String(e && e.message ? e.message : e));
    }
    ui.alert('✅ Migration Complete', `Backup suffix: ${stamp}\n\n` + report.join('\n'), ui.ButtonSet.OK);
}
function rebuildZoneTrackersFromActionTracker_(options = {}) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const actionSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.ACTION_TRACKER);
    if (!actionSheet)
        throw new Error('Action Tracker sheet not found.');
    const stamp = (options && options.stamp) ? String(options.stamp) : Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss');
    const lastRow = actionSheet.getLastRow();
    if (lastRow < 2)
        return { totalRows: 0 };
    const destHeaders = (typeof HEADERS !== 'undefined' && HEADERS.ACTION_TRACKER) ? HEADERS.ACTION_TRACKER : [];
    if (!destHeaders || !destHeaders.length)
        throw new Error('HEADERS.ACTION_TRACKER not defined.');
    const width = destHeaders.length;
    const data = actionSheet.getRange(1, 1, lastRow, Math.max(width, actionSheet.getLastColumn())).getValues();
    const headers = data[0] || [];
    const idxZone = headers.indexOf('Zone');
    const idxPlant = headers.indexOf('Plant');
    const rowsByZone = { East: [], Central: [], South: [], West: [] };
    for (let r = 1; r < data.length; r++) {
        const row = data[r] || [];
        const trimmed = row.slice(0, width);
        const plant = idxPlant >= 0 ? String(row[idxPlant] || '').trim() : '';
        let zone = idxZone >= 0 ? String(row[idxZone] || '').trim() : '';
        if (!zone && plant)
            zone = deriveZoneFromPlant_(plant);
        if (!zone)
            continue;
        const z = normalizeZoneName_(zone);
        if (!rowsByZone[z])
            continue;
        // Ensure the Zone cell matches the target zone sheet
        if (idxZone >= 0)
            trimmed[idxZone] = z;
        rowsByZone[z].push(trimmed);
    }
    // Ensure zone tracker headers are in place
    try {
        if (typeof setupZoneTrackerHeaders === 'function')
            setupZoneTrackerHeaders();
    }
    catch (e) { }
    // Replace zone tracker rows (backup first)
    const zoneSheetNames = CONFIG.ZONE_SHEETS || {};
    Object.keys(zoneSheetNames).forEach(zoneName => {
        const sheetName = zoneSheetNames[zoneName];
        const sheet = ss.getSheetByName(sheetName);
        if (!sheet)
            return;
        backupSheet_(sheet, stamp, `${zoneName} Zone Tracker`);
        // Clear existing rows below header
        const lr = sheet.getLastRow();
        if (lr > 1) {
            sheet.getRange(2, 1, lr - 1, Math.max(sheet.getLastColumn(), width)).clearContent();
        }
        const rows = rowsByZone[zoneName] || [];
        if (rows.length) {
            sheet.getRange(2, 1, rows.length, width).setValues(rows);
        }
    });
    const totalRows = Object.keys(rowsByZone).reduce((sum, z) => sum + (rowsByZone[z] ? rowsByZone[z].length : 0), 0);
    return { totalRows };
}
/**
 * Rebuild the Action Tracker sheet from Zone Tracker sheets.
 *
 * Why:
 * - Zone Trackers are the source of truth for row-level data entry.
 * - Zone Dashboards are formula-driven views of the Action Tracker.
 * - If Action Tracker falls out of sync (e.g., triggers not installed), dashboards appear stale.
 *
 * Notes:
 * - This creates a hidden backup of Action Tracker first.
 * - It merges rows from all Zone Trackers by Action ID (dedupes across zones).
 *
 * Run manually from the Apps Script editor when needed.
 */
function rebuildActionTrackerFromZoneTrackers(options) {
    const tz = Session.getScriptTimeZone ? Session.getScriptTimeZone() : 'Etc/GMT';
    const stamp = (options && options.stamp)
        ? String(options.stamp)
        : Utilities.formatDate(new Date(), tz, 'yyyyMMdd-HHmmss');
    const res = rebuildActionTrackerFromZoneTrackers_({ stamp });
    try {
        SpreadsheetApp.getActiveSpreadsheet().toast(`Rebuilt Action Tracker: ${res.totalRows} row(s)` + (res.duplicates ? ` (deduped ${res.duplicates})` : ''), '✅ Success', 5);
    }
    catch (e) { }
    return res;
}
function rebuildActionTrackerFromZoneTrackers_(options = {}) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const desiredName = (CONFIG && CONFIG.SHEET_NAMES && CONFIG.SHEET_NAMES.ACTION_TRACKER)
        ? String(CONFIG.SHEET_NAMES.ACTION_TRACKER)
        : 'Action Tracker';
    const normalizeSheetNameForLookup_ = (name) => String(name || '')
        .trim()
        .toLowerCase()
        .replace(/\s+/g, ' ');
    const zoneSheetNames = (CONFIG && CONFIG.ZONE_SHEETS) ? CONFIG.ZONE_SHEETS : (CONFIG ? CONFIG.ZONE_SHEETS : {});
    const zoneNameSet = {};
    try {
        const zMap = zoneSheetNames || {};
        Object.keys(zMap).forEach(k => { zoneNameSet[String(zMap[k])] = true; });
    }
    catch (e) { }
    const destHeaders = (typeof HEADERS !== 'undefined' && HEADERS.ACTION_TRACKER) ? HEADERS.ACTION_TRACKER : [];
    if (!destHeaders || !destHeaders.length)
        throw new Error('HEADERS.ACTION_TRACKER not defined.');
    // Try exact match first
    let actionSheet = ss.getSheetByName(desiredName);
    // Try normalized name match (e.g., trailing spaces)
    if (!actionSheet) {
        const want = normalizeSheetNameForLookup_(desiredName);
        const sheets = ss.getSheets();
        for (let i = 0; i < sheets.length; i++) {
            const sh = sheets[i];
            if (!sh)
                continue;
            if (normalizeSheetNameForLookup_(sh.getName()) === want) {
                actionSheet = sh;
                try {
                    actionSheet.setName(desiredName);
                }
                catch (e) { }
                break;
            }
        }
    }
    // Try to locate by header schema (exclude zone trackers)
    if (!actionSheet) {
        const sheets = ss.getSheets();
        const widthGuess = Math.max(1, destHeaders.length);
        for (let i = 0; i < sheets.length; i++) {
            const sh = sheets[i];
            if (!sh)
                continue;
            const name = sh.getName();
            if (zoneNameSet[name])
                continue;
            try {
                const lastCol = Math.max(widthGuess, sh.getLastColumn());
                const hdr = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0] || [];
                if (headersMatchExactly_(hdr, destHeaders)) {
                    actionSheet = sh;
                    try {
                        actionSheet.setName(desiredName);
                    }
                    catch (e) { }
                    break;
                }
            }
            catch (e) { }
        }
    }
    // If still missing, create it (so dashboards/formulas have the canonical sheet)
    if (!actionSheet) {
        actionSheet = ss.insertSheet(desiredName);
    }
    const stamp = (options && options.stamp) ? String(options.stamp) : Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss');
    const width = destHeaders.length;
    // Backup first (safe)
    backupSheet_(actionSheet, stamp, 'Action Tracker');
    const byId = {};
    let duplicates = 0;
    const missingSheets = [];
    const zonesScanned = [];
    const countNonEmpty_ = (row) => {
        try {
            let n = 0;
            for (let i = 0; i < row.length; i++) {
                const v = row[i];
                if (v !== null && v !== undefined && String(v).trim() !== '')
                    n++;
            }
            return n;
        }
        catch (e) {
            return 0;
        }
    };
    const getLastHeaderCol_ = (headers) => {
        try {
            for (let i = headers.length - 1; i >= 0; i--) {
                const h = headers[i];
                if (h !== null && h !== undefined && String(h).trim() !== '')
                    return i + 1;
            }
        }
        catch (e) { }
        return Math.max(1, Math.min(headers.length || 1, width));
    };
    Object.keys(zoneSheetNames).forEach(zoneName => {
        const sheetName = zoneSheetNames[zoneName];
        const sheet = ss.getSheetByName(sheetName);
        if (!sheet) {
            missingSheets.push(String(sheetName || zoneName));
            return;
        }
        zonesScanned.push(String(zoneName));
        const lastRow = sheet.getLastRow();
        if (lastRow < 2)
            return;
        const lastCol = Math.max(1, sheet.getLastColumn());
        const headersAll = sheet.getRange(1, 1, 1, lastCol).getValues()[0] || [];
        const headerColCount = getLastHeaderCol_(headersAll);
        const headers = headersAll.slice(0, headerColCount);
        const data = sheet.getRange(1, 1, lastRow, headerColCount).getValues();
        const srcHeaders = data[0] || [];
        const srcIndex = buildSetupHeaderIndex_(srcHeaders);
        const mappings = buildAsuActionHeaderMappings_(srcIndex);
        for (let r = 1; r < data.length; r++) {
            const row = data[r] || [];
            const actionIdIdx = mappings['Action ID'];
            const actionId = String(actionIdIdx >= 0 ? row[actionIdIdx] : '').trim();
            if (!actionId)
                continue;
            // Skip common placeholder rows
            if (/^no matching actions/i.test(actionId))
                continue;
            const destRow = new Array(width).fill('');
            for (let c = 0; c < destHeaders.length; c++) {
                const destHeader = destHeaders[c];
                const srcIdx = mappings[destHeader];
                if (srcIdx >= 0)
                    destRow[c] = row[srcIdx];
            }
            // Normalize/derive key fields (same normalization as migration)
            const plantIdx = destHeaders.indexOf('Plant');
            const zoneIdx = destHeaders.indexOf('Zone');
            const statusIdx = destHeaders.indexOf('Status');
            const priorityIdx = destHeaders.indexOf('Priority');
            const targetIdx = destHeaders.indexOf('Target Date');
            const daysIdx = destHeaders.indexOf('Days Open');
            const plant = plantIdx >= 0 ? String(destRow[plantIdx] || '').trim() : '';
            if (zoneIdx >= 0) {
                const zoneVal = String(destRow[zoneIdx] || '').trim();
                const z = zoneVal
                    ? (normalizeZoneName_(zoneVal) || zoneVal)
                    : (normalizeZoneName_(zoneName) || deriveZoneFromPlant_(plant) || String(zoneName));
                destRow[zoneIdx] = z;
            }
            if (statusIdx >= 0 && !String(destRow[statusIdx] || '').trim())
                destRow[statusIdx] = 'Open';
            if (priorityIdx >= 0 && !String(destRow[priorityIdx] || '').trim())
                destRow[priorityIdx] = 'Medium';
            if (targetIdx >= 0)
                destRow[targetIdx] = normalizeDateValue_(destRow[targetIdx]);
            if (daysIdx >= 0)
                destRow[daysIdx] = normalizeNumberValue_(destRow[daysIdx]);
            if (byId[actionId]) {
                duplicates++;
                // Keep whichever row is "more complete"
                const prev = byId[actionId];
                if (countNonEmpty_(destRow) > countNonEmpty_(prev))
                    byId[actionId] = destRow;
            }
            else {
                byId[actionId] = destRow;
            }
        }
    });
    const rows = Object.keys(byId).map(id => byId[id]).filter(Boolean);
    rows.sort((a, b) => String(a[0] || '').localeCompare(String(b[0] || '')));
    // Clear existing rows below header (preserve sheet formatting as much as possible).
    const lr = actionSheet.getLastRow();
    const lc = Math.max(actionSheet.getLastColumn(), width);
    if (lr > 1)
        actionSheet.getRange(2, 1, lr - 1, lc).clearContent();
    // Ensure headers in place
    actionSheet.getRange(1, 1, 1, width).setValues([destHeaders]);
    if (rows.length) {
        actionSheet.getRange(2, 1, rows.length, width).setValues(rows);
    }
    // Re-apply standard formatting/hiding for Action Tracker
    try {
        if (typeof setupActionTrackerHeaders === 'function')
            setupActionTrackerHeaders();
    }
    catch (e) { }
    return {
        totalRows: rows.length,
        duplicates,
        zonesScanned,
        missingSheets
    };
}
function migrateSheetToAsuActionSchema_(sheet, stamp, options = {}) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const destHeaders = (typeof HEADERS !== 'undefined' && HEADERS.ACTION_TRACKER) ? HEADERS.ACTION_TRACKER : [];
    if (!destHeaders || !destHeaders.length)
        throw new Error('HEADERS.ACTION_TRACKER not defined.');
    const role = options && options.sheetRole ? String(options.sheetRole) : (sheet ? sheet.getName() : 'Sheet');
    const deriveZone = !!(options && options.deriveZone);
    const lastCol = Math.max(1, sheet.getLastColumn());
    const existingHeaders = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0] || [];
    const matchesExactly = headersMatchExactly_(existingHeaders, destHeaders);
    if (matchesExactly) {
        // Apply latest formatting + hide extras
        if (sheet.getName() === CONFIG.SHEET_NAMES.ACTION_TRACKER && typeof setupActionTrackerHeaders === 'function') {
            setupActionTrackerHeaders();
        }
        return { changed: false, backupName: null };
    }
    const backup = backupSheet_(sheet, stamp, role);
    const backupName = backup ? backup.getName() : null;
    const backupLastRow = backup.getLastRow();
    const backupLastCol = Math.max(1, backup.getLastColumn());
    if (backupLastRow < 2) {
        // Just rewrite headers
        sheet.clear();
        sheet.getRange(1, 1, 1, destHeaders.length).setValues([destHeaders]);
        if (sheet.getName() === CONFIG.SHEET_NAMES.ACTION_TRACKER && typeof setupActionTrackerHeaders === 'function') {
            setupActionTrackerHeaders();
        }
        return { changed: true, backupName };
    }
    const data = backup.getRange(1, 1, backupLastRow, backupLastCol).getValues();
    const srcHeaders = data[0] || [];
    const srcIndex = buildSetupHeaderIndex_(srcHeaders);
    const mappings = buildAsuActionHeaderMappings_(srcIndex);
    const out = [];
    for (let r = 1; r < data.length; r++) {
        const row = data[r] || [];
        const actionIdIdx = mappings['Action ID'];
        const actionId = actionIdIdx >= 0 ? row[actionIdIdx] : '';
        if (!actionId)
            continue;
        const destRow = new Array(destHeaders.length).fill('');
        for (let c = 0; c < destHeaders.length; c++) {
            const destHeader = destHeaders[c];
            const srcIdx = mappings[destHeader];
            if (srcIdx >= 0)
                destRow[c] = row[srcIdx];
        }
        // Normalize/derive some key fields
        const plantIdx = destHeaders.indexOf('Plant');
        const zoneIdx = destHeaders.indexOf('Zone');
        const statusIdx = destHeaders.indexOf('Status');
        const priorityIdx = destHeaders.indexOf('Priority');
        const targetIdx = destHeaders.indexOf('Target Date');
        const daysIdx = destHeaders.indexOf('Days Open');
        const plant = plantIdx >= 0 ? String(destRow[plantIdx] || '').trim() : '';
        if (deriveZone && zoneIdx >= 0) {
            const zoneVal = String(destRow[zoneIdx] || '').trim();
            if (!zoneVal && plant) {
                destRow[zoneIdx] = deriveZoneFromPlant_(plant);
            }
            else if (zoneVal) {
                destRow[zoneIdx] = normalizeZoneName_(zoneVal) || zoneVal;
            }
        }
        if (statusIdx >= 0 && !String(destRow[statusIdx] || '').trim())
            destRow[statusIdx] = 'Open';
        if (priorityIdx >= 0 && !String(destRow[priorityIdx] || '').trim())
            destRow[priorityIdx] = 'Medium';
        if (targetIdx >= 0)
            destRow[targetIdx] = normalizeDateValue_(destRow[targetIdx]);
        if (daysIdx >= 0)
            destRow[daysIdx] = normalizeNumberValue_(destRow[daysIdx]);
        out.push(destRow);
    }
    // Rewrite the original sheet with migrated data
    sheet.clear();
    sheet.getRange(1, 1, 1, destHeaders.length).setValues([destHeaders]);
    if (out.length) {
        sheet.getRange(2, 1, out.length, destHeaders.length).setValues(out);
    }
    // Apply formatting if this is the Action Tracker
    if (sheet.getName() === CONFIG.SHEET_NAMES.ACTION_TRACKER && typeof setupActionTrackerHeaders === 'function') {
        setupActionTrackerHeaders();
    }
    return { changed: true, backupName };
}
function backupSheet_(sheet, stamp, role) {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const copy = sheet.copyTo(ss);
        const base = String(role || sheet.getName() || 'Sheet').replace(/[\[\]\*\?\:\/\\]/g, '').trim();
        const name = truncateSheetName_(`${base} (Backup ${stamp})`);
        copy.setName(name);
        try {
            copy.hideSheet();
        }
        catch (e) { }
        return copy;
    }
    catch (e) {
        return null;
    }
}
function truncateSheetName_(name) {
    const n = String(name || '').trim();
    return n.length > 99 ? n.substring(0, 99) : n;
}
function headersMatchExactly_(actual, expected) {
    const a = Array.isArray(actual) ? actual : [];
    const e = Array.isArray(expected) ? expected : [];
    if (a.length < e.length)
        return false;
    for (let i = 0; i < e.length; i++) {
        if (String(a[i] || '').trim() !== String(e[i] || '').trim())
            return false;
    }
    return true;
}
function normalizeHeaderKey_(h) {
    return String(h || '')
        .trim()
        .toLowerCase()
        .replace(/\s+/g, ' ')
        .replace(/[^\w\s#]/g, ''); // keep letters/numbers/_/space and '#'
}
function buildSetupHeaderIndex_(headers) {
    const map = {};
    const arr = Array.isArray(headers) ? headers : [];
    for (let i = 0; i < arr.length; i++) {
        const key = normalizeHeaderKey_(arr[i]);
        if (!key)
            continue;
        if (map[key] === undefined)
            map[key] = i;
    }
    return map;
}
function findHeaderIndex_(srcIndex, candidates) {
    const list = Array.isArray(candidates) ? candidates : [candidates];
    for (let i = 0; i < list.length; i++) {
        const key = normalizeHeaderKey_(list[i]);
        if (key && srcIndex[key] !== undefined)
            return srcIndex[key];
    }
    return -1;
}
function buildAsuActionHeaderMappings_(srcIndex) {
    // Destination header -> source column index
    const m = {};
    const map = (destHeader, candidates) => {
        m[destHeader] = findHeaderIndex_(srcIndex, candidates);
    };
    map('Action ID', ['Action ID', 'ActionID', 'ID', 'Action', 'Item ID', 'Issue ID']);
    map('Plant', ['Plant', 'Site', 'Facility']);
    map('Zone', ['Zone', 'Region', 'Area']);
    map('System Tag', ['System Tag', 'SystemTag', 'System', 'Tag', 'Equipment Tag', 'Tag #']);
    map('Category', ['Category', 'Discipline', 'Type']);
    map('Issue Description', ['Issue Description', 'Issue', 'Description', 'Problem', 'Summary']);
    map('Immediate Action', ['Immediate Action', 'Immediate Action Taken', 'Action Taken', 'Immediate']);
    map('Corrective Action', ['Corrective Action', 'Recommended Action', 'Follow-up Action', 'Corrective']);
    map('Responsible', ['Responsible', 'Owner', 'Assigned To', 'Assignee']);
    map('Priority', ['Priority', 'Risk', 'Severity', 'Production Risk']);
    map('Target Date', ['Target Date', 'Due Date', 'Deadline']);
    map('Status', ['Status', 'State']);
    map('Days Open', ['Days Open', 'Age', 'Days']);
    map('ROCC Support', ['ROCC Support', 'ROCC', 'ROCC Required']);
    map('Operator Notes', ['Operator Notes', 'ROCC Notes', 'Notes', 'Comments']);
    map('Engineering Notes', ['Engineering Notes', 'Eng Notes']);
    map('ROCC Mgmt Comments', ['ROCC Mgmt Comments', 'Mgmt Comments', 'Management Comments']);
    map('ROCC Updates', ['ROCC Updates', 'Updates', 'Status Updates']);
    map('ROCC Status', ['ROCC Status', 'ROCCStatus', 'Escalation Status', 'Escalation']);
    return m;
}
function normalizeZoneName_(zone) {
    const z = String(zone || '').trim().toLowerCase();
    if (z === 'e' || z === 'east')
        return 'East';
    if (z === 'c' || z === 'central')
        return 'Central';
    if (z === 's' || z === 'south')
        return 'South';
    if (z === 'w' || z === 'west')
        return 'West';
    // Some workbooks might store "East Zone" etc.
    if (z.indexOf('east') >= 0)
        return 'East';
    if (z.indexOf('central') >= 0)
        return 'Central';
    if (z.indexOf('south') >= 0)
        return 'South';
    if (z.indexOf('west') >= 0)
        return 'West';
    return '';
}
function deriveZoneFromPlant_(plant) {
    try {
        if (typeof getZoneForPlant === 'function')
            return getZoneForPlant(plant) || '';
    }
    catch (e) { }
    try {
        if (typeof getZoneFromPlant === 'function')
            return getZoneFromPlant(plant) || '';
    }
    catch (e) { }
    return '';
}
function normalizeDateValue_(value) {
    try {
        if (!value && value !== 0)
            return '';
        if (value instanceof Date && !isNaN(value.getTime()))
            return value;
        if (typeof value === 'number' && isFinite(value)) {
            // Convert spreadsheet serial date to JS Date (best-effort)
            const ms = Math.round((value - 25569) * 86400 * 1000);
            const d = new Date(ms);
            return isNaN(d.getTime()) ? value : d;
        }
        if (typeof value === 'string') {
            const s = value.trim();
            if (!s)
                return '';
            const d = new Date(s);
            return isNaN(d.getTime()) ? value : d;
        }
        return value;
    }
    catch (e) {
        return value;
    }
}
function normalizeNumberValue_(value) {
    if (value === null || value === undefined || String(value).trim() === '')
        return '';
    if (typeof value === 'number' && !isNaN(value))
        return value;
    const n = Number(value);
    return isNaN(n) ? value : n;
}
// ============================================================================
// SHEET FORMATTING
// ============================================================================

/**
 * Apply improved formatting to all tracker sheets.
 * - Text wrapping for description/notes columns
 * - Optimized column widths
 * - Consistent number/date formats
 */
function applyImprovedFormatting() {
    const ui = SpreadsheetApp.getUi();
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    try {
        ui.alert('Applying Formatting', 'Applying improved formatting to all sheets...\n\nThis may take a moment.', ui.ButtonSet.OK);

        const results = [];

        // Format Zone Trackers
        const zoneSheets = [
            CONFIG.SHEET_NAMES.ZONE_EAST,
            CONFIG.SHEET_NAMES.ZONE_CENTRAL,
            CONFIG.SHEET_NAMES.ZONE_SOUTH,
            CONFIG.SHEET_NAMES.ZONE_WEST
        ];

        zoneSheets.forEach(sheetName => {
            const sheet = ss.getSheetByName(sheetName);
            if (sheet) {
                formatZoneTrackerSheet_(sheet);
                results.push(`✅ ${sheetName}`);
            }
        });

        // Format Action Tracker
        const actionSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.ACTION_TRACKER);
        if (actionSheet) {
            formatActionTrackerSheet_(actionSheet);
            results.push(`✅ Action Tracker`);
        }

        // Format Meeting Log
        const meetingSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.MEETING_LOG);
        if (meetingSheet) {
            formatMeetingLogSheet_(meetingSheet);
            results.push(`✅ Meeting Log`);
        }

        ui.alert('✅ Formatting Complete', 'Applied improved formatting to:\n\n' + results.join('\n'), ui.ButtonSet.OK);

    } catch (e) {
        ui.alert('❌ Formatting Error', 'Error: ' + e.message, ui.ButtonSet.OK);
    }
}

/**
 * Format Zone Tracker sheet with text wrapping, column widths, and number formats
 * @param {Sheet} sheet - Zone Tracker sheet
 */
function formatZoneTrackerSheet_(sheet) {
    const lastRow = Math.max(sheet.getLastRow(), 100);
    const lastCol = Math.max(sheet.getLastColumn(), 1);
    if (lastCol < 1) return;

    const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0] || [];
    const normalizeHeader = (h) => String(h || '').trim().toLowerCase().replace(/\s+/g, ' ');

    // Column width map (optimized for readability)
    const widthMap = {
        'action id': 160,
        'date entered': 100,
        'date modified': 100,
        'entered by': 140,
        'plant': 100,
        'zone': 70,
        'system tag': 120,
        'equipment type': 130,
        'category': 140,
        'sub-category': 130,
        'production impact': 120,
        'production risk': 110,
        'issue description': 300,
        'immediate action': 250,
        'corrective action': 250,
        'responsible': 150,
        'priority': 90,
        'target date': 95,
        'status': 100,
        '% complete': 90,
        'completion date': 100,
        'wo number': 130,
        'wo status': 100,
        'wo follow-up date': 110,
        'moc required': 100,
        'moc sap#': 130,
        'moc status': 100,
        'moc follow-up date': 110,
        'root cause': 200,
        'actual cost': 100,
        'lessons learned': 200,
        'rocc support': 100,
        'support needed': 150,
        'rocc notes': 200,
        'rocc status': 100,
        'production loss hours': 120,
        'production loss value': 130,
        'potential dollars': 120,
        'days open': 85,
        'overdue flag': 90,
        'notes': 200
    };

    // Text wrap columns (multi-line content)
    const wrapColumns = [
        'issue description', 'immediate action', 'corrective action',
        'root cause', 'lessons learned', 'rocc notes', 'notes',
        'support needed'
    ];

    // Date format columns
    const dateColumns = [
        'date entered', 'date modified', 'target date', 'completion date',
        'wo follow-up date', 'moc follow-up date'
    ];

    // Currency columns
    const currencyColumns = [
        'actual cost', 'production loss value', 'potential dollars'
    ];

    // Integer columns
    const integerColumns = ['days open', 'production loss hours'];

    // Percentage columns
    const percentColumns = ['% complete'];

    // Apply formatting per column
    for (let c = 0; c < headers.length; c++) {
        const key = normalizeHeader(headers[c]);
        if (!key) continue;

        const col = c + 1;

        // Column width
        if (widthMap[key]) {
            try { sheet.setColumnWidth(col, widthMap[key]); } catch (e) {}
        }

        // Text wrapping for description/notes columns
        if (wrapColumns.includes(key)) {
            try {
                sheet.getRange(2, col, lastRow - 1, 1).setWrap(true).setVerticalAlignment('top');
            } catch (e) {}
        }

        // Date format (MM/DD/YYYY for better readability)
        if (dateColumns.includes(key)) {
            try {
                sheet.getRange(2, col, lastRow - 1, 1).setNumberFormat('mm/dd/yyyy');
            } catch (e) {}
        }

        // Currency format
        if (currencyColumns.includes(key)) {
            try {
                sheet.getRange(2, col, lastRow - 1, 1).setNumberFormat('$#,##0.00');
            } catch (e) {}
        }

        // Integer format
        if (integerColumns.includes(key)) {
            try {
                sheet.getRange(2, col, lastRow - 1, 1).setNumberFormat('0');
            } catch (e) {}
        }

        // Percentage format
        if (percentColumns.includes(key)) {
            try {
                sheet.getRange(2, col, lastRow - 1, 1).setNumberFormat('0%');
            } catch (e) {}
        }
    }

    // Set minimum row height for data rows to accommodate wrapped text
    try {
        // Don't set fixed height - let it auto-expand with content
        // Just ensure vertical alignment is top for wrapped content
        sheet.getRange(2, 1, lastRow - 1, lastCol).setVerticalAlignment('top');
    } catch (e) {}
}

/**
 * Format Action Tracker sheet with text wrapping, column widths, and number formats
 * @param {Sheet} sheet - Action Tracker sheet
 */
function formatActionTrackerSheet_(sheet) {
    const lastRow = Math.max(sheet.getLastRow(), 100);

    // Column widths for 16-column Action Tracker (optimized)
    const widths = {
        1: 160,   // A: Action ID
        2: 100,   // B: Plant
        3: 70,    // C: Zone
        4: 120,   // D: System Tag
        5: 140,   // E: Category
        6: 300,   // F: Issue Description
        7: 250,   // G: Immediate Action
        8: 250,   // H: Corrective Action
        9: 150,   // I: Responsible
        10: 90,   // J: Priority
        11: 95,   // K: Target Date
        12: 100,  // L: Status
        13: 85,   // M: Days Open
        14: 100,  // N: ROCC Support
        15: 200,  // O: ROCC Notes
        16: 100   // P: ROCC Status
    };

    // Apply column widths
    for (let col in widths) {
        try { sheet.setColumnWidth(parseInt(col), widths[col]); } catch (e) {}
    }

    // Text wrapping for description/notes columns (F, G, H, O)
    const wrapCols = [6, 7, 8, 15];
    wrapCols.forEach(col => {
        try {
            sheet.getRange(2, col, lastRow - 1, 1).setWrap(true).setVerticalAlignment('top');
        } catch (e) {}
    });

    // Date format for Target Date (K)
    try {
        sheet.getRange(2, 11, lastRow - 1, 1).setNumberFormat('mm/dd/yyyy');
    } catch (e) {}

    // Integer format for Days Open (M)
    try {
        sheet.getRange(2, 13, lastRow - 1, 1).setNumberFormat('0');
    } catch (e) {}

    // Vertical alignment for all data rows
    try {
        sheet.getRange(2, 1, lastRow - 1, 16).setVerticalAlignment('top');
    } catch (e) {}
}

/**
 * Format Meeting Log sheet with text wrapping, column widths, and number formats
 * @param {Sheet} sheet - Meeting Log sheet
 */
function formatMeetingLogSheet_(sheet) {
    const lastRow = Math.max(sheet.getLastRow(), 100);
    const headers = HEADERS.MEETING_LOG || [];

    // Column widths for Meeting Log
    const widthMap = {
        'meeting id': 140,
        'meeting date': 100,
        'plant': 100,
        'zone': 70,
        'meeting type': 90,
        'attendees': 200,
        'no attendees': 90,
        'agenda topics': 250,
        'issues resolved': 100,
        'issues updated': 100,
        'issues opened': 100,
        'total issues': 90,
        'action items': 180,
        'previous meeting id': 140,
        'previous meeting summary': 250,
        'safety moment': 200,
        'notes': 200,
        'outage/tar planning': 200,
        'created by': 150,
        'created date': 100,
        'last modified': 100
    };

    // Text wrap columns
    const wrapColumns = [
        'attendees', 'agenda topics', 'previous meeting summary',
        'safety moment', 'notes', 'outage/tar planning', 'action items'
    ];

    // Date columns
    const dateColumns = ['meeting date', 'created date', 'last modified'];

    // Integer columns
    const integerColumns = ['issues resolved', 'issues updated', 'issues opened', 'total issues'];

    const normalizeHeader = (h) => String(h || '').trim().toLowerCase().replace(/\s+/g, ' ');

    // Apply formatting per column
    for (let c = 0; c < headers.length; c++) {
        const key = normalizeHeader(headers[c]);
        if (!key) continue;

        const col = c + 1;

        // Column width
        if (widthMap[key]) {
            try { sheet.setColumnWidth(col, widthMap[key]); } catch (e) {}
        }

        // Text wrapping
        if (wrapColumns.includes(key)) {
            try {
                sheet.getRange(2, col, lastRow - 1, 1).setWrap(true).setVerticalAlignment('top');
            } catch (e) {}
        }

        // Date format
        if (dateColumns.includes(key)) {
            try {
                sheet.getRange(2, col, lastRow - 1, 1).setNumberFormat('mm/dd/yyyy');
            } catch (e) {}
        }

        // Integer format
        if (integerColumns.includes(key)) {
            try {
                sheet.getRange(2, col, lastRow - 1, 1).setNumberFormat('0');
            } catch (e) {}
        }
    }

    // Vertical alignment for all data rows
    try {
        sheet.getRange(2, 1, lastRow - 1, headers.length).setVerticalAlignment('top');
    } catch (e) {}
}

/**
 * Clean up existing JSON in Outage/TAR Planning column of Meeting Log.
 * Converts raw JSON to human-readable format for all rows.
 */
function cleanupOutageTarPlanningColumn() {
    const ui = SpreadsheetApp.getUi();
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.MEETING_LOG);
    if (!sheet) {
        ui.alert('Error', 'Meeting Log sheet not found.', ui.ButtonSet.OK);
        return;
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
        ui.alert('Info', 'No data rows in Meeting Log.', ui.ButtonSet.OK);
        return;
    }

    // Outage/TAR Planning is column R (index 17, so column 18)
    const colIndex = SCHEMA.MEETING_LOG.OUTAGE_TAR_PLANNING + 1;
    const data = sheet.getRange(2, colIndex, lastRow - 1, 1).getValues();

    let cleanedCount = 0;
    const newData = data.map(row => {
        const val = String(row[0] || '').trim();
        if (!val) return [val];

        // Check if it looks like JSON
        if (val.startsWith('{') || val.startsWith('[')) {
            try {
                const formatted = formatOutageTarPlanningForSheet_(val);
                if (formatted !== val) {
                    cleanedCount++;
                    return [formatted];
                }
            } catch (e) {
                // Keep original if formatting fails
            }
        }
        return [val];
    });

    if (cleanedCount > 0) {
        sheet.getRange(2, colIndex, lastRow - 1, 1).setValues(newData);
        ui.alert('✅ Cleanup Complete', `Cleaned up ${cleanedCount} row(s) with JSON data in Outage/TAR Planning column.`, ui.ButtonSet.OK);
    } else {
        ui.alert('Info', 'No JSON data found to clean up in Outage/TAR Planning column.', ui.ButtonSet.OK);
    }
}

// ============================================================================
// TEST FUNCTION
// ============================================================================
function testSetupScript() {
    console.log('=== SETUP SCRIPT TEST ===');
    // Don't actually run setup in test
    console.log('To run setup, execute setupNewTracker() manually');
    // Test helper functions
    console.log('Active plants:', getActivePlantNames().length);
    console.log('Status options:', getStatusOptions());
    console.log('Config validation:', validateConfig());
    console.log('\n=== TEST COMPLETE ===');
}
