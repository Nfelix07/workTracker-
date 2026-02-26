/**
 * ============================================================================
 * MENUSYSTEM.GS - CUSTOM MENU MODULE
 * ============================================================================
 * ASU Process Engineering Tracker v2.0
 *
 * Custom menu system with phase-appropriate options:
 * - Phase 1: Simplified menu for pilot
 * - Phase 2+: Full menu with all features
 * - Dynamic menu based on feature flags
 *
 * @version 2.0.0
 * @requires Config.gs
 * ============================================================================
 */
// ============================================================================
// MENU CREATION
// ============================================================================
/**
 * Create custom menu on spreadsheet open
 * This is the simple trigger version (runs automatically)
 */
function onOpen(e) {
    try {
        createCustomMenu();
    }
    catch (e) {
        // Never fail silently: if menu creation throws, users perceive "menus disappeared".
        const msg = (e && e.stack) ? String(e.stack) : String(e && e.message ? e.message : e);
        try {
            PropertiesService.getDocumentProperties().setProperty('LAST_MENU_ERROR', msg);
        }
        catch (e2) { }
        try {
            SpreadsheetApp.getActiveSpreadsheet().toast('ASU menu failed to load. Use Extensions → Apps Script → Executions to see details, or run "Show Menu Error" once the menu appears.', 'ASU Tracker Menu Error', 10);
        }
        catch (e2) { }
        try {
            // Add a minimal recovery menu so the user can rebuild + view the error.
            SpreadsheetApp.getUi()
                .createMenu('🚀 ASU Tracker')
                .addItem('🔄 Rebuild Menu', 'createCustomMenu')
                .addItem('🧪 Show Menu Error', 'showLastMenuError_')
                .addToUi();
        }
        catch (e2) { }
    }
    // Ensure the Zone Dashboard edit trigger exists so dashboard checkboxes open the edit form
    if (typeof ensureZoneDashboardEditTrigger_ === 'function') {
        try {
            ensureZoneDashboardEditTrigger_();
        }
        catch (err) {
            console.log('ensureZoneDashboardEditTrigger_ failed:', err && err.message ? err.message : err);
        }
    }
    // Refresh zone dashboards on open to ensure data is current
    if (typeof refreshZoneDashboards === 'function') {
        try {
            refreshZoneDashboards();
        }
        catch (err) {
            console.log('refreshZoneDashboards failed:', err && err.message ? err.message : err);
        }
    }
}
/**
 * Ensure the menu is added when the add-on/script is installed.
 * @param {Object} e
 */
function onInstall(e) {
    try {
        onOpen(e);
    }
    catch (err) {
        // If install-time menu creation fails, user can still run createCustomMenu() manually.
    }
}
/**
 * Create the custom menu based on deployment phase and feature flags
 */
function createCustomMenu() {
    const ui = SpreadsheetApp.getUi();
    // Default to Phase 1 if CONFIG isn't available for any reason (prevents menu disappearance).
    let phase = 1;
    try {
        if (typeof CONFIG !== 'undefined' && CONFIG && CONFIG.DEPLOYMENT && CONFIG.DEPLOYMENT.PHASE !== undefined) {
            phase = Number(CONFIG.DEPLOYMENT.PHASE) || 1;
        }
    }
    catch (e) {
        phase = 1;
    }
    if (phase === 1) {
        createPhase1Menu(ui);
    }
    else {
        createFullMenu(ui);
    }
}
/**
 * Create Phase 1 simplified menu
 * @param {Ui} ui - SpreadsheetApp UI object
 */
function createPhase1Menu(ui) {
    let viewMode = '';
    try {
        viewMode = (typeof getAsuViewMode_ === 'function') ? (getAsuViewMode_() || '') : '';
    }
    catch (e) {
        viewMode = '';
    }
    const isOperatorView = String(viewMode || '').toUpperCase() === 'OPERATOR';
    // Check if user is Manager/Admin (for full menu access)
    let isManagerOrAdmin = false;
    try {
        isManagerOrAdmin = (typeof isCurrentUserManagerOrAdmin === 'function' && isCurrentUserManagerOrAdmin());
    }
    catch (e) {
        isManagerOrAdmin = false;
    }
    const suffix = viewMode ? ` (${viewMode === 'OPERATOR' ? 'Operator' : 'Engineer'} View)` : '';
    const menu = ui.createMenu('🚀 ASU Tracker' + suffix);

    // New Issue Submenu (all non-Operator users)
    if (!isOperatorView) {
        const newIssueMenu = ui.createMenu('➕ New Issue');
        if (isFeatureEnabled('QUICK_ENTRY')) {
            newIssueMenu.addItem('⚡ Quick Entry', 'openQuickEntry');
        }
        if (isFeatureEnabled('FULL_ENTRY')) {
            newIssueMenu.addItem('📋 Full Entry', 'showFullEntryFormNew');
        }
        menu.addSubMenu(newIssueMenu);
        menu.addSeparator();
        // Edit Selected Row (Full Entry Edit Mode)
        if (isFeatureEnabled('FULL_ENTRY')) {
            menu.addItem('✏️ Edit by Action ID', 'editByActionIdFromZone');
            menu.addItem('✕ Cancel Action Item', 'showCancelActionPopup');
        }
        menu.addSeparator();
        // Diagnostics
        if (isManagerOrAdmin) {
            menu.addItem('🔍 Diagnose Dashboard Edit Issues', 'diagnoseZoneDashboardEditIssues');
        }
    }

    // Meeting Form (all non-Operator users)
    if (!isOperatorView && isFeatureEnabled('MEETING_TRACKING')) {
        if (typeof showMeetingForm === 'function') {
            menu.addItem('📅 New Meeting', 'showMeetingForm');
            // Menu shortcut to directly open a planned meeting
            if (typeof showOpenPlannedMeetingForm === 'function') {
                menu.addItem('🗓️ Open Planned Meeting', 'showOpenPlannedMeetingForm');
            }
            else if (typeof showPlannedMeetingPicker === 'function') {
                menu.addItem('🗓️ Open Planned Meeting', 'showPlannedMeetingPicker');
            }
            else {
                menu.addItem('🗓️ Open Planned Meeting', 'showMeetingForm');
            }
        }
        else {
            menu.addItem('📅 New Meeting (Not Installed)', 'showMeetingFeatureUnavailable_');
        }
        menu.addSeparator();
    }

    // View Tools (all non-Operator users)
    if (!isOperatorView) {
        menu.addItem('📊 Refresh Dashboard', 'refreshDashboard');
    }

    // Zone Dashboards (all non-Operator users)
    if (!isOperatorView) {
        if (isManagerOrAdmin) {
            // Full Zone Dashboards menu for Manager/Admin
            const zoneDashMenu = ui.createMenu('🧭 Zone Dashboards')
                .addItem('✅ Setup Zone Dashboards', 'setupZoneDashboards')
                .addItem('🔄 Refresh Active Zone Dashboard', 'refreshActiveZoneDashboard')
                .addItem('🎨 Color Tabs & Hide Trackers', 'applyZoneTabColorsAndHideTrackers')
                .addSeparator()
                .addItem('📍 East Zone Dashboard', 'openEastZoneDashboard')
                .addItem('📍 Central Zone Dashboard', 'openCentralZoneDashboard')
                .addItem('📍 South Zone Dashboard', 'openSouthZoneDashboard')
                .addItem('📍 West Zone Dashboard', 'openWestZoneDashboard')
                .addSeparator()
                .addItem('➕ Add Issue (Selected Plant)', 'addIssueForSelectedDashboardPlant');
            menu.addSubMenu(zoneDashMenu);
        }
        else {
            // Simplified Zone Dashboards menu for Engineer view
            const zoneDashMenu = ui.createMenu('🧭 Zone Dashboards')
                .addItem('🔄 Refresh Active Zone Dashboard', 'refreshActiveZoneDashboard')
                .addSeparator()
                .addItem('📍 East Zone Dashboard', 'openEastZoneDashboard')
                .addItem('📍 Central Zone Dashboard', 'openCentralZoneDashboard')
                .addItem('📍 South Zone Dashboard', 'openSouthZoneDashboard')
                .addItem('📍 West Zone Dashboard', 'openWestZoneDashboard');
            menu.addSubMenu(zoneDashMenu);
        }
    }

    // ROCC Operations Submenu
    if (!isOperatorView && isFeatureEnabled('ROCC_INTEGRATION')) {
        if (isManagerOrAdmin) {
            // Full ROCC menu for Manager/Admin
            menu.addSubMenu(ui.createMenu('🚨 ROCC Operations')
                .addItem('🔗 Escalate Selected Row', 'escalateSelectedRowToROCC')
                .addItem('🔄 Run ROCC Reconcile', 'runROCCReconcileNow')
                .addItem('🔍 Verify & Resend Missing ROCC Items', 'runROCCSyncVerificationNow')
                .addSeparator()
                .addItem('⬆️ Sort All Zones - ROCC First', 'sortAllZoneTrackersROCCFirst')
                .addItem('⬆️ Sort Current Zone - ROCC First', 'sortCurrentZoneTrackerROCCFirst')
                .addSeparator()
                .addItem('✅ Setup ROCC Bridge Trigger', 'setupROCCBridgeTrigger')
                .addItem('✅ Setup ROCC Sync Verification Trigger', 'setupROCCSyncVerificationTrigger')
                .addItem('🔍 Test ROCC Connection', 'testROCCConnection')
                .addItem('🔧 Validate ROCC Integration', 'validateAndFixROCCIntegration')
                .addItem('📊 Check ROCC Bridge Status', 'checkROCCBridgeTriggerStatus')
                .addSeparator()
                .addItem('🔓 Fix ROCC Protection Issues', 'diagnoseROCCProtectionIssues')
                .addSeparator()
                .addItem('📈 View ROCC Statistics', 'getROCCStatistics'));
        }
        else {
            // Simplified ROCC menu for Engineer view
            menu.addSubMenu(ui.createMenu('🚨 ROCC Operations')
                .addItem('🔗 Escalate Selected Row', 'escalateSelectedRowToROCC')
                .addItem('🔄 Run ROCC Reconcile', 'runROCCReconcileNow')
                .addItem('🔍 Verify & Resend Missing ROCC Items', 'runROCCSyncVerificationNow')
                .addSeparator()
                .addItem('⬆️ Sort Current Zone - ROCC First', 'sortCurrentZoneTrackerROCCFirst')
                .addItem('📈 View ROCC Statistics', 'getROCCStatistics'));
        }
    }

    // Intentionally omit legacy tools: Quick Edit / Copy Action ID / View Open Actions / Check Critical Items
    menu.addSeparator();

    // Master Workbook tools (Manager/Admin only)
    if (isManagerOrAdmin) {
        menu.addSubMenu(ui.createMenu('🔐 Master Workbook')
            .addItem('⭐ Setup this Workbook as Master', 'setupCurrentWorkbookAsMaster')
            .addItem('ℹ️ Show Master Config', 'showMasterWorkbookConfig')
            .addSeparator()
            .addItem('🧳 Migrate Existing Workbook (Safe)', 'migrateExistingWorkbookPreservingData')
            .addItem('🧱 Rebuild Action Tracker Columns', 'setupActionTrackerHeaders')
            .addItem('🔒 Protect System Settings', 'protectSystemSettingsSheet')
            .addItem('🧱 Lock Tracker Sheet Structure', 'protectTrackerSheetStructureOnly')
            .addItem('✅ Validate Tracker Schemas', 'validateTrackerSchemas')
            .addItem('🔧 Repair Days Open Formulas', 'repairDaysOpenFormulas')
            .addSeparator()
            .addItem('⬆️ Sync Local → Master', 'syncLocalSequencesToMaster')
            .addItem('⬇️ Sync Master → Local', 'syncMasterSequencesToLocal')
            .addSeparator()
            .addItem('👀 Preview ID Migration (Week→Day)', 'showMigrationPreview')
            .addItem('🔄 Execute ID Migration (Week→Day)', 'executeMigration'));
        menu.addSeparator();

        // Reports (Manager/Admin only)
        if (isFeatureEnabled('EMAIL_ALERTS')) {
            menu.addItem('📧 Send Daily Summary', 'sendDailySummaryManual');
        }
        if (isFeatureEnabled('WEEKLY_REPORTS')) {
            menu.addItem('📈 Generate Weekly Report', 'generateWeeklyReport');
        }
        menu.addSeparator();

        // Settings & Info (Manager/Admin only)
        const settingsMenu = ui.createMenu('⚙️ Settings');
        settingsMenu.addSubMenu(ui.createMenu('👤 View Mode')
            .addItem('Default (Actual Access)', 'setAsuViewModeDefault')
            .addItem('Engineer View', 'setAsuViewModeEngineer')
            .addItem('Operator View', 'setAsuViewModeOperator')
            .addSeparator()
            .addItem('Show Current View Mode', 'showAsuViewMode'));
        settingsMenu.addSubMenu(ui.createMenu('📧 Email Test Mode')
            .addItem('🧪 Route ALL emails to nfelix07@gmail.com', 'enableEmailOverrideToNfelix07')
            .addItem('🧹 Clear Email Override', 'clearEmailOverride')
            .addItem('ℹ️ Show Email Override', 'showEmailOverride'));
        // Sheet Protection submenu
        settingsMenu.addSubMenu(ui.createMenu('🔒 Sheet Protection')
            .addItem('🛡️ Protect (Allow Status/Notes Edits)', 'protectSheetsQuick')
            .addItem('🔐 Protect (Strict - Forms Only)', 'protectSheetsStrict')
            .addSeparator()
            .addItem('🔓 Remove All Protections', 'removeAllProtections'));
        // Sheet Formatting
        settingsMenu.addItem('📐 Apply Sheet Formatting', 'applyImprovedFormatting');
        settingsMenu.addItem('🧹 Cleanup TAR/Outage JSON', 'cleanupOutageTarPlanningColumn');
        settingsMenu
            .addSeparator()
            .addItem('View Feature Flags', 'showFeatureFlags')
            .addItem('🧪 Runtime Info', 'showRuntimeInfo_')
            .addItem('🧪 Debug: Meeting Config', 'showMeetingConfigDebug_')
            .addItem('🧪 Debug: Meeting Plant Data', 'showMeetingPlantDataDebug_')
            .addSeparator()
            .addItem('🧪 Run Tests', 'runAllTests')
            .addItem('View Trigger Status', 'showTriggerStatus')
            .addItem('Validate Configuration', 'validateConfigUI')
            .addSeparator()
            .addItem('Reset Sequences (Caution)', 'resetAllSequences');
        menu.addSubMenu(settingsMenu);
    }

    menu.addItem('ℹ️ About', 'showAbout');
    menu.addToUi();
}
/**
 * Quick diagnostics to confirm which Apps Script project is bound/running.
 * Helps when menus appear missing due to wrong container/project.
 */
function showRuntimeInfo_() {
    const ui = SpreadsheetApp.getUi();
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const info = {
            scriptId: (typeof ScriptApp !== 'undefined' && ScriptApp.getScriptId) ? ScriptApp.getScriptId() : '(unknown)',
            spreadsheetId: ss.getId(),
            spreadsheetName: ss.getName(),
            activeSheet: ss.getActiveSheet().getName(),
            user: (Session.getActiveUser && Session.getActiveUser().getEmail) ? (Session.getActiveUser().getEmail() || '') : ''
        };
        ui.alert('ASU Runtime Info', JSON.stringify(info, null, 2), ui.ButtonSet.OK);
    }
    catch (e) {
        ui.alert('ASU Runtime Info', String(e && e.message ? e.message : e), ui.ButtonSet.OK);
    }
}
/**
 * Debug helper to inspect what `getMeetingFormConfig()` is returning at runtime.
 * Useful when the Meeting form opens with "Configuration Missing" (empty dropdowns).
 */
function showMeetingConfigDebug_() {
    const ui = SpreadsheetApp.getUi();
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const scriptId = (typeof ScriptApp !== 'undefined' && ScriptApp.getScriptId) ? ScriptApp.getScriptId() : '(unknown)';
        let cfg = null;
        let err = null;
        try {
            cfg = (typeof getMeetingFormConfig === 'function') ? getMeetingFormConfig() : null;
        }
        catch (e) {
            err = e;
            cfg = null;
        }
        let clientCfg = null;
        let clientErr = null;
        try {
            clientCfg = (typeof getMeetingFormConfigClient_ === 'function') ? getMeetingFormConfigClient_() : null;
        }
        catch (e) {
            clientErr = e;
            clientCfg = null;
        }
        const safeArr = (v) => (Array.isArray(v) ? v : []);
        const plants = safeArr(cfg && cfg.plants);
        const categories = safeArr(cfg && cfg.categories);
        const meetingTypes = safeArr(cfg && cfg.meetingTypes);
        const clientPlants = safeArr(clientCfg && clientCfg.plants);
        const clientCategories = safeArr(clientCfg && clientCfg.categories);
        const clientMeetingTypes = safeArr(clientCfg && clientCfg.meetingTypes);
        const info = {
            scriptId,
            spreadsheetId: ss.getId(),
            spreadsheetName: ss.getName(),
            activeSheet: ss.getActiveSheet().getName(),
            hasGetMeetingFormConfig: typeof getMeetingFormConfig === 'function',
            hasGetMeetingFormConfigClient: typeof getMeetingFormConfigClient_ === 'function',
            error: err ? String(err && err.message ? err.message : err) : '',
            clientError: clientErr ? String(clientErr && clientErr.message ? clientErr.message : clientErr) : '',
            plantsCount: plants.length,
            plantsSample: plants.slice(0, 10),
            categoriesCount: categories.length,
            categoriesSample: categories.slice(0, 15),
            meetingTypesCount: meetingTypes.length,
            meetingTypesSample: meetingTypes.slice(0, 10),
            clientPlantsCount: clientPlants.length,
            clientPlantsSample: clientPlants.slice(0, 10),
            clientCategoriesCount: clientCategories.length,
            clientCategoriesSample: clientCategories.slice(0, 15),
            clientMeetingTypesCount: clientMeetingTypes.length,
            clientMeetingTypesSample: clientMeetingTypes.slice(0, 10),
            configLoaded: (typeof CONFIG !== 'undefined'),
            configCategoriesCount: (typeof CONFIG !== 'undefined' && CONFIG && Array.isArray(CONFIG.CATEGORIES)) ? CONFIG.CATEGORIES.length : 0
        };
        ui.alert('Meeting Config Debug', JSON.stringify(info, null, 2), ui.ButtonSet.OK);
    }
    catch (e) {
        ui.alert('Meeting Config Debug', String(e && e.message ? e.message : e), ui.ButtonSet.OK);
    }
}
/**
 * Debug helper to inspect plant data lookups used by the Meeting UI.
 * Helps diagnose why previous meeting summary / open items are empty.
 */
function showMeetingPlantDataDebug_() {
    const ui = SpreadsheetApp.getUi();
    try {
        const resp = ui.prompt('Meeting Plant Data Debug', 'Enter a Plant name (e.g., Bozrah, Chicago Heights):', ui.ButtonSet.OK_CANCEL);
        if (resp.getSelectedButton() !== ui.Button.OK)
            return;
        const plant = String(resp.getResponseText() || '').trim();
        if (!plant) {
            ui.alert('Meeting Plant Data Debug', 'No plant entered.', ui.ButtonSet.OK);
            return;
        }
        let dbg = null;
        try {
            dbg = (typeof debugMeetingPlantDataClient_ === 'function')
                ? debugMeetingPlantDataClient_(plant)
                : { error: 'debugMeetingPlantDataClient_ is not defined in this deployment.' };
        }
        catch (e) {
            dbg = { error: String(e && e.message ? e.message : e) };
        }
        ui.alert('Meeting Plant Data Debug', JSON.stringify(dbg, null, 2), ui.ButtonSet.OK);
    }
    catch (e) {
        ui.alert('Meeting Plant Data Debug', String(e && e.message ? e.message : e), ui.ButtonSet.OK);
    }
}
/**
 * Show the most recent menu initialization error captured during onOpen().
 * This is intentionally safe to call even if there is no stored error.
 */
function showLastMenuError_() {
    const ui = SpreadsheetApp.getUi();
    let msg = '(no menu error recorded)';
    try {
        msg = PropertiesService.getDocumentProperties().getProperty('LAST_MENU_ERROR') || msg;
    }
    catch (e) { }
    ui.alert('ASU Menu Error', msg, ui.ButtonSet.OK);
}
/**
 * Create full menu for Phase 2+
 * @param {Ui} ui - SpreadsheetApp UI object
 */
function createFullMenu(ui) {
    let viewMode = '';
    try {
        viewMode = (typeof getAsuViewMode_ === 'function') ? (getAsuViewMode_() || '') : '';
    }
    catch (e) {
        viewMode = '';
    }
    const isOperatorView = String(viewMode || '').toUpperCase() === 'OPERATOR';
    // Check if user is Manager/Admin (for full menu access)
    let isManagerOrAdmin = false;
    try {
        isManagerOrAdmin = (typeof isCurrentUserManagerOrAdmin === 'function' && isCurrentUserManagerOrAdmin());
    }
    catch (e) {
        isManagerOrAdmin = false;
    }
    const suffix = viewMode ? ` (${viewMode === 'OPERATOR' ? 'Operator' : 'Engineer'} View)` : '';
    const menu = ui.createMenu('🔧 ASU Advanced Tools' + suffix);

    // Data Entry Submenu (all non-Operator users)
    if (!isOperatorView) {
        const entryMenu = ui.createMenu('📝 Data Entry');
        if (isFeatureEnabled('QUICK_ENTRY')) {
            entryMenu.addItem('⚡ Quick Entry', 'openQuickEntry');
        }
        if (isFeatureEnabled('FULL_ENTRY')) {
            entryMenu.addItem('📋 Full Entry Form', 'openFullEntry');
        }
        // Meeting shortcuts (Phase 2+ menu)
        if (isFeatureEnabled('MEETING_TRACKING')) {
            if (typeof showMeetingForm === 'function') {
                entryMenu.addSeparator().addItem('📅 New Meeting', 'showMeetingForm');
                if (typeof showOpenPlannedMeetingForm === 'function') {
                    entryMenu.addItem('🗓️ Open Planned Meeting', 'showOpenPlannedMeetingForm');
                }
                else if (typeof showPlannedMeetingPicker === 'function') {
                    entryMenu.addItem('🗓️ Open Planned Meeting', 'showPlannedMeetingPicker');
                }
            }
        }
        if (isManagerOrAdmin) {
            entryMenu.addItem('📤 Import from Template', 'importFromTemplate');
        }
        menu.addSubMenu(entryMenu);

        // Refresh Dashboard (all non-Operator users)
        menu.addItem('📊 Refresh Dashboard', 'refreshDashboard');
    }

    // Zone Dashboards (all non-Operator users)
    if (!isOperatorView) {
        if (isManagerOrAdmin) {
            // Full Zone Dashboards menu for Manager/Admin
            menu.addSubMenu(ui.createMenu('🧭 Zone Dashboards')
                .addItem('✅ Setup Zone Dashboards', 'setupZoneDashboards')
                .addItem('🔄 Refresh Active Zone Dashboard', 'refreshActiveZoneDashboard')
                .addSeparator()
                .addItem('📍 East Zone Dashboard', 'openEastZoneDashboard')
                .addItem('📍 Central Zone Dashboard', 'openCentralZoneDashboard')
                .addItem('📍 South Zone Dashboard', 'openSouthZoneDashboard')
                .addItem('📍 West Zone Dashboard', 'openWestZoneDashboard')
                .addSeparator()
                .addItem('➕ Add Issue (Selected Plant)', 'addIssueForSelectedDashboardPlant'));
        }
        else {
            // Simplified Zone Dashboards menu for Engineer view
            menu.addSubMenu(ui.createMenu('🧭 Zone Dashboards')
                .addItem('🔄 Refresh Active Zone Dashboard', 'refreshActiveZoneDashboard')
                .addSeparator()
                .addItem('📍 East Zone Dashboard', 'openEastZoneDashboard')
                .addItem('📍 Central Zone Dashboard', 'openCentralZoneDashboard')
                .addItem('📍 South Zone Dashboard', 'openSouthZoneDashboard')
                .addItem('📍 West Zone Dashboard', 'openWestZoneDashboard'));
        }
    }

    // ROCC Operations Submenu
    if (!isOperatorView && isFeatureEnabled('ROCC_INTEGRATION')) {
        if (isManagerOrAdmin) {
            // Full ROCC menu for Manager/Admin
            menu.addSubMenu(ui.createMenu('🚨 ROCC Operations')
                .addItem('🔗 Escalate Selected Row', 'escalateSelectedRowToROCC')
                .addItem('🔄 Run ROCC Reconcile', 'runROCCReconcileNow')
                .addItem('🔍 Verify & Resend Missing ROCC Items', 'runROCCSyncVerificationNow')
                .addSeparator()
                .addItem('⬆️ Sort All Zones - ROCC First', 'sortAllZoneTrackersROCCFirst')
                .addItem('⬆️ Sort Current Zone - ROCC First', 'sortCurrentZoneTrackerROCCFirst')
                .addSeparator()
                .addItem('✅ Setup ROCC Bridge Trigger', 'setupROCCBridgeTrigger')
                .addItem('✅ Setup ROCC Sync Verification Trigger', 'setupROCCSyncVerificationTrigger')
                .addItem('🔍 Test ROCC Connection', 'testROCCConnection')
                .addItem('🔧 Validate ROCC Integration', 'validateAndFixROCCIntegration')
                .addItem('📊 Check ROCC Bridge Status', 'checkROCCBridgeTriggerStatus')
                .addSeparator()
                .addItem('🔓 Fix ROCC Protection Issues', 'diagnoseROCCProtectionIssues')
                .addSeparator()
                .addItem('📈 View ROCC Statistics', 'getROCCStatistics'));
        }
        else {
            // Simplified ROCC menu for Engineer view
            menu.addSubMenu(ui.createMenu('🚨 ROCC Operations')
                .addItem('🔗 Escalate Selected Row', 'escalateSelectedRowToROCC')
                .addItem('🔄 Run ROCC Reconcile', 'runROCCReconcileNow')
                .addItem('🔍 Verify & Resend Missing ROCC Items', 'runROCCSyncVerificationNow')
                .addSeparator()
                .addItem('⬆️ Sort Current Zone - ROCC First', 'sortCurrentZoneTrackerROCCFirst')
                .addItem('📈 View ROCC Statistics', 'getROCCStatistics'));
        }
    }

    // Analytics Submenu (Manager/Admin only)
    if (isManagerOrAdmin && isFeatureEnabled('ANALYTICS_DASHBOARD')) {
        menu.addSubMenu(ui.createMenu('📊 Analytics')
            .addItem('Refresh Dashboard', 'refreshDashboard')
            .addItem('Cost Impact Analysis', 'analyzeCostImpact')
            .addItem('Root Cause Trends', 'analyzeRootCauses')
            .addItem('Plant Comparison', 'comparePlants')
            .addItem('Performance Metrics', 'showPerformanceMetrics'));
    }

    // MOC & Compliance Submenu (Manager/Admin only)
    if (isManagerOrAdmin && isFeatureEnabled('MOC_TRACKING')) {
        menu.addSubMenu(ui.createMenu('🔄 MOC & Compliance')
            .addItem('MOC Status', 'checkMOCStatus')
            .addItem('PSM Compliance', 'checkPSMCompliance')
            .addItem('Regulatory Alerts', 'checkRegulatoryRequirements'));
    }

    // Communications Submenu (Manager/Admin only)
    if (isManagerOrAdmin) {
        menu.addSubMenu(ui.createMenu('📧 Communications')
            .addItem('Send Meeting Summary', 'sendMeetingSummaryManual')
            .addItem('Send Daily Digest', 'sendDailySummaryManual')
            .addItem('Escalation Report', 'sendEscalationReport')
            .addItem('Test Email', 'sendTestEmail'));
    }

    menu.addSeparator();

    // Settings Submenu (Manager/Admin only)
    if (isManagerOrAdmin) {
        const settingsMenu = ui.createMenu('⚙️ Settings');
        settingsMenu.addSubMenu(ui.createMenu('👤 View Mode')
            .addItem('Default (Actual Access)', 'setAsuViewModeDefault')
            .addItem('Engineer View', 'setAsuViewModeEngineer')
            .addItem('Operator View', 'setAsuViewModeOperator')
            .addSeparator()
            .addItem('Show Current View Mode', 'showAsuViewMode'));
        settingsMenu.addSubMenu(ui.createMenu('📧 Email Test Mode')
            .addItem('🧪 Route ALL emails to nfelix07@gmail.com', 'enableEmailOverrideToNfelix07')
            .addItem('🧹 Clear Email Override', 'clearEmailOverride')
            .addItem('ℹ️ Show Email Override', 'showEmailOverride'));
        // Sheet Protection submenu
        settingsMenu.addSubMenu(ui.createMenu('🔒 Sheet Protection')
            .addItem('🛡️ Protect (Allow Status/Notes Edits)', 'protectSheetsQuick')
            .addItem('🔐 Protect (Strict - Forms Only)', 'protectSheetsStrict')
            .addSeparator()
            .addItem('🔓 Remove All Protections', 'removeAllProtections'));
        // Sheet Formatting
        settingsMenu.addItem('📐 Apply Sheet Formatting', 'applyImprovedFormatting');
        settingsMenu.addItem('🧹 Cleanup TAR/Outage JSON', 'cleanupOutageTarPlanningColumn');
        settingsMenu
            .addSeparator()
            .addItem('Feature Flags', 'showFeatureFlags')
            .addItem('Trigger Status', 'showTriggerStatus')
            .addItem('Email Configuration', 'showEmailConfig')
            .addItem('Validate Config', 'validateConfigUI')
            .addSeparator()
            .addItem('Setup Triggers', 'setupTriggers')
            .addItem('Reset Sequences', 'resetAllSequences');
        menu.addSubMenu(settingsMenu);

        // Master Workbook tools
        menu.addSubMenu(ui.createMenu('🔐 Master Workbook')
            .addItem('⭐ Setup this Workbook as Master', 'setupCurrentWorkbookAsMaster')
            .addItem('ℹ️ Show Master Config', 'showMasterWorkbookConfig')
            .addSeparator()
            .addItem('🧳 Migrate Existing Workbook (Safe)', 'migrateExistingWorkbookPreservingData')
            .addItem('🧱 Rebuild Action Tracker Columns', 'setupActionTrackerHeaders')
            .addItem('🔒 Protect System Settings', 'protectSystemSettingsSheet')
            .addItem('🧱 Lock Tracker Sheet Structure', 'protectTrackerSheetStructureOnly')
            .addItem('✅ Validate Tracker Schemas', 'validateTrackerSchemas')
            .addItem('🔧 Repair Days Open Formulas', 'repairDaysOpenFormulas')
            .addSeparator()
            .addItem('⬆️ Sync Local → Master', 'syncLocalSequencesToMaster')
            .addItem('⬇️ Sync Master → Local', 'syncMasterSequencesToLocal')
            .addSeparator()
            .addItem('👀 Preview ID Migration (Week→Day)', 'showMigrationPreview')
            .addItem('🔄 Execute ID Migration (Week→Day)', 'executeMigration'));
    }

    menu.addItem('ℹ️ About', 'showAbout');
    menu.addToUi();
}
// ============================================================================
// MENU ACTION HANDLERS
// ============================================================================
/**
 * Refresh the dashboard
 */
function refreshDashboard() {
    const ui = SpreadsheetApp.getUi();
    try {
        const dashSheet = getSheet(CONFIG.SHEET_NAMES.DASHBOARD);
        const result = refreshDashboardFromSheet_(dashSheet, true);
        const stats = result.stats;
        const plant = result.plant || 'All';
        ui.alert('Dashboard Refreshed', `Plant: ${plant}\n` +
            `Total Actions: ${stats.total}\n` +
            `Open: ${stats.open}\n` +
            `Critical: ${stats.critical}\n` +
            `Overdue: ${stats.overdue}\n` +
            `Closure Rate: ${stats.closureRate}%`, ui.ButtonSet.OK);
    }
    catch (error) {
        ui.alert('Error', 'Failed to refresh dashboard: ' + error.message, ui.ButtonSet.OK);
    }
}
// =============================================================================
// DASHBOARD (SHEET) - MAIN EXECUTIVE VIEW
// =============================================================================
function refreshDashboardFromSheet_(sheet, allowAll = false) {
    if (!sheet)
        throw new Error('Dashboard sheet not found');
    // Read any existing plant filter BEFORE we clear/rebuild the sheet.
    let plantRaw = '';
    try {
        plantRaw = String(sheet.getRange('B2').getValue() || '').trim();
    }
    catch (e) {
        plantRaw = '';
    }
    const plantFilter = plantRaw && plantRaw.toLowerCase() !== 'all'
        ? plantRaw
        : (allowAll ? '' : '');
    const data = getDashboardData_({ plant: plantFilter });
    buildDashboardSheetFromData_(sheet, data, plantFilter || 'All');
    // Compatibility return payload (used by menu + trigger code)
    const stats = {
        total: data && data.totals ? (data.totals.total || 0) : 0,
        open: data && data.totals ? (data.totals.open || 0) : 0,
        overdue: data && data.totals ? (data.totals.overdue || 0) : 0,
        critical: data && data.totals ? (data.totals.critical || 0) : 0,
        closed: data && data.totals ? (data.totals.closed || 0) : 0,
        closureRate: data && data.totals ? (data.totals.closureRate || 0) : 0
    };
    return { stats, plant: plantFilter || 'All' };
}
function setDashboardPlantValidation_(sheet) {
    const list = ['All'].concat(Array.isArray(ALL_PLANTS) ? ALL_PLANTS : []);
    const rule = SpreadsheetApp.newDataValidation()
        .requireValueInList(list, true)
        // Keep strict validation so filtering doesn't break due to typos.
        .setAllowInvalid(false)
        .build();
    sheet.getRange('B2').setDataValidation(rule);
}
/**
 * Compute and return dashboard data (all zones, or filtered by plant if provided).
 * Source of truth: Zone Tracker sheets (CONFIG.ZONE_SHEETS).
 */
function getDashboardData_(options = {}) {
    const ss = (typeof getSpreadsheet === 'function') ? getSpreadsheet() : SpreadsheetApp.getActiveSpreadsheet();
    const zoneSheetsMap = (typeof CONFIG !== 'undefined' && CONFIG && CONFIG.ZONE_SHEETS)
        ? CONFIG.ZONE_SHEETS
        : (typeof ZONE_SHEETS !== 'undefined' ? ZONE_SHEETS : {});
    const plantFilter = options && options.plant ? String(options.plant).trim() : '';
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const allEntries = [];
    const zoneData = {};
    const statusCounts = {};
    const priorityCounts = {};
    const categoryCounts = {};
    const plantCounts = {};
    const statuses = (typeof CONFIG !== 'undefined' && CONFIG && Array.isArray(CONFIG.STATUSES))
        ? CONFIG.STATUSES
        : (typeof STATUSES !== 'undefined' && Array.isArray(STATUSES) ? STATUSES : ['Open', 'In Progress', 'Complete', 'Cancelled']);
    const priorities = (typeof CONFIG !== 'undefined' && CONFIG && Array.isArray(CONFIG.PRIORITIES))
        ? CONFIG.PRIORITIES
        : (typeof PRIORITIES !== 'undefined' && Array.isArray(PRIORITIES) ? PRIORITIES : ['Critical', 'High', 'Medium', 'Low']);
    // Initialize counts
    statuses.forEach(s => { statusCounts[s] = 0; });
    priorities.forEach(p => { priorityCounts[p] = 0; });
    const headerIndexCaseInsensitive_ = (headers, name) => {
        const target = String(name || '').trim().toLowerCase();
        for (let i = 0; i < headers.length; i++) {
            const h = String(headers[i] || '').trim().toLowerCase();
            if (h === target)
                return i;
        }
        return -1;
    };
    const isClosedStatus_ = (status) => {
        const s = String(status || '').trim();
        return s === 'Complete' || s === 'Closed' || s === 'Cancelled';
    };
    const parseDateCell_ = (v) => {
        if (!v)
            return null;
        if (v instanceof Date && !isNaN(v.getTime()))
            return v;
        const d = new Date(v);
        return isNaN(d.getTime()) ? null : d;
    };
    // Iterate each zone tracker
    Object.keys(zoneSheetsMap || {}).forEach(zoneName => {
        const sheetName = zoneSheetsMap[zoneName];
        const sheet = ss.getSheetByName(sheetName);
        zoneData[zoneName] = { total: 0, open: 0, overdue: 0, critical: 0 };
        if (!sheet)
            return;
        const lastRow = sheet.getLastRow();
        if (lastRow < 2)
            return;
        // Read only used rows, bounded to expected schema width (avoid accidental extra columns)
        const schemaColCount = (typeof ZONE_TRACKER_COLUMN_COUNT !== 'undefined' && ZONE_TRACKER_COLUMN_COUNT)
            ? Number(ZONE_TRACKER_COLUMN_COUNT)
            : 0;
        const lastCol = Math.max(1, Math.min(sheet.getMaxColumns(), Math.max(sheet.getLastColumn(), schemaColCount || 0)));
        const data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
        const headers = (data && data.length ? data[0] : []) || [];
        const idxActionId = headerIndexCaseInsensitive_(headers, 'Action ID');
        const idxStatus = headerIndexCaseInsensitive_(headers, 'Status');
        const idxPriority = headerIndexCaseInsensitive_(headers, 'Priority');
        const idxCategory = headerIndexCaseInsensitive_(headers, 'Category');
        const idxPlant = headerIndexCaseInsensitive_(headers, 'Plant');
        const idxTargetDate = headerIndexCaseInsensitive_(headers, 'Target Date');
        const idxDaysOpen = headerIndexCaseInsensitive_(headers, 'Days Open');
        const idxIssueDesc = headerIndexCaseInsensitive_(headers, 'Issue Description');
        if (idxActionId < 0)
            return;
        for (let r = 1; r < data.length; r++) {
            const row = data[r] || [];
            const actionId = row[idxActionId];
            if (!actionId)
                continue;
            const plant = idxPlant >= 0 ? String(row[idxPlant] || '').trim() : '';
            if (plantFilter && plant.toLowerCase() !== plantFilter.toLowerCase())
                continue;
            const status = idxStatus >= 0 ? (row[idxStatus] || 'Open') : 'Open';
            const priority = idxPriority >= 0 ? (row[idxPriority] || 'Medium') : 'Medium';
            const category = idxCategory >= 0 ? (row[idxCategory] || 'Other') : 'Other';
            const targetDate = idxTargetDate >= 0 ? row[idxTargetDate] : null;
            const daysOpenRaw = idxDaysOpen >= 0 ? row[idxDaysOpen] : 0;
            const issue = idxIssueDesc >= 0 ? String(row[idxIssueDesc] || '') : '';
            const statusKey = String(status || '').trim() || 'Open';
            statusCounts[statusKey] = (statusCounts[statusKey] || 0) + 1;
            const isClosed = isClosedStatus_(statusKey);
            if (!isClosed) {
                const prioKey = String(priority || '').trim() || 'Medium';
                priorityCounts[prioKey] = (priorityCounts[prioKey] || 0) + 1;
            }
            const catKey = String(category || '').trim() || 'Other';
            categoryCounts[catKey] = (categoryCounts[catKey] || 0) + 1;
            const plantKey = plant || 'Unknown';
            plantCounts[plantKey] = (plantCounts[plantKey] || 0) + 1;
            zoneData[zoneName].total++;
            if (!isClosed) {
                zoneData[zoneName].open++;
                const td = parseDateCell_(targetDate);
                if (td) {
                    td.setHours(0, 0, 0, 0);
                    if (td.getTime() < today.getTime())
                        zoneData[zoneName].overdue++;
                }
                if (String(priority || '').trim() === 'Critical')
                    zoneData[zoneName].critical++;
            }
            const daysOpenNum = (typeof daysOpenRaw === 'number' && !isNaN(daysOpenRaw)) ? daysOpenRaw :
                (daysOpenRaw !== null && daysOpenRaw !== undefined && String(daysOpenRaw).trim() !== '' && !isNaN(Number(daysOpenRaw))) ? Number(daysOpenRaw) :
                    0;
            allEntries.push({
                actionId: String(actionId),
                plant: plantKey,
                issue: issue.substring(0, 50),
                status: statusKey,
                priority: String(priority || '').trim() || 'Medium',
                daysOpen: daysOpenNum,
                targetDate: targetDate,
                zone: zoneName
            });
        }
    });
    const zoneNames = Object.keys(zoneData);
    const totalOpen = zoneNames.reduce((sum, z) => sum + (zoneData[z].open || 0), 0);
    const totalOverdue = zoneNames.reduce((sum, z) => sum + (zoneData[z].overdue || 0), 0);
    const totalCritical = zoneNames.reduce((sum, z) => sum + (zoneData[z].critical || 0), 0);
    const totalItems = zoneNames.reduce((sum, z) => sum + (zoneData[z].total || 0), 0);
    const closedCount = (statusCounts['Complete'] || 0) + (statusCounts['Closed'] || 0);
    const closureRate = totalItems > 0 ? Math.round((closedCount / totalItems) * 100) : 0;
    const overdueItems = allEntries
        .filter(e => !isClosedStatus_(e.status))
        .filter(e => {
        const d = parseDateCell_(e.targetDate);
        if (!d)
            return false;
        d.setHours(0, 0, 0, 0);
        return d.getTime() < today.getTime();
    })
        .sort((a, b) => (b.daysOpen || 0) - (a.daysOpen || 0))
        .slice(0, 10);
    const criticalItems = allEntries
        .filter(e => String(e.priority || '').trim() === 'Critical')
        .filter(e => !isClosedStatus_(e.status))
        .slice(0, 5);
    return {
        timestamp: new Date().toLocaleString(),
        totals: {
            total: totalItems,
            open: totalOpen,
            overdue: totalOverdue,
            critical: totalCritical,
            closed: closedCount,
            closureRate: closureRate
        },
        zoneData,
        statusCounts,
        priorityCounts,
        categoryCounts,
        plantCounts,
        overdueItems,
        criticalItems
    };
}
/**
 * Build the main Dashboard sheet (layout + values) from `getDashboardData_()`.
 * Designed to match the screenshot-style dashboard (KPIs + breakdown tables + top lists).
 */
function buildDashboardSheetFromData_(sheet, data, plantLabel = 'All') {
    if (!sheet)
        return;
    // Clear and rebuild (idempotent)
    sheet.clear();
    // Column widths (A-H)
    try {
        sheet.setColumnWidth(1, 180);
        sheet.setColumnWidth(2, 110);
        sheet.setColumnWidth(3, 100);
        sheet.setColumnWidth(4, 100);
        sheet.setColumnWidth(5, 120);
        sheet.setColumnWidth(6, 120);
        sheet.setColumnWidth(7, 120);
        sheet.setColumnWidth(8, 220);
    }
    catch (e) { }
    let row = 1;
    // ===== HEADER =====
    sheet.getRange(row, 1, 1, 8).merge()
        .setValue('📊 ASU Process Engineering Dashboard')
        .setFontSize(18)
        .setFontWeight('bold')
        .setFontColor('#006272')
        .setHorizontalAlignment('center')
        .setBackground('#f5f7fa');
    sheet.setRowHeight(row, 40);
    row++;
    // Row 2: Plant filter + last updated
    sheet.getRange(row, 1).setValue('Plant:').setFontWeight('bold');
    sheet.getRange(row, 2).setValue(plantLabel || 'All');
    try {
        setDashboardPlantValidation_(sheet);
    }
    catch (e) { }
    sheet.getRange(row, 3, 1, 6).merge()
        .setValue('Last Updated: ' + (data && data.timestamp ? data.timestamp : new Date().toLocaleString()))
        .setFontSize(10)
        .setFontColor('#666666')
        .setHorizontalAlignment('center')
        .setBackground('#f5f7fa');
    sheet.getRange(row, 1, 1, 2)
        .setBackground('#f5f7fa');
    row += 2;
    // ===== KPI STRIP =====
    const kpiLabels = ['Total Actions', 'Open', 'Overdue', 'Critical', 'Closed', 'Closure Rate'];
    const kpiValues = [
        data?.totals?.total || 0,
        data?.totals?.open || 0,
        data?.totals?.overdue || 0,
        data?.totals?.critical || 0,
        data?.totals?.closed || 0,
        String((data?.totals?.closureRate ?? 0)) + '%'
    ];
    const kpiColors = ['#006272', '#006272', '#dc3545', '#e74c3c', '#28a745', '#17a2b8'];
    for (let i = 0; i < kpiLabels.length; i++) {
        sheet.getRange(row, i + 1)
            .setValue(kpiLabels[i])
            .setFontSize(10)
            .setFontColor('#666666')
            .setHorizontalAlignment('center')
            .setBackground('#f8f9fa');
    }
    row++;
    for (let i = 0; i < kpiValues.length; i++) {
        sheet.getRange(row, i + 1)
            .setValue(kpiValues[i])
            .setFontSize(24)
            .setFontWeight('bold')
            .setFontColor(kpiColors[i])
            .setHorizontalAlignment('center')
            .setBackground('#ffffff');
    }
    sheet.setRowHeight(row, 50);
    row += 2;
    // ===== STATUS / PRIORITY BREAKDOWN =====
    sheet.getRange(row, 1, 1, 4).merge()
        .setValue('📈 CLOSURE RATE (Status Breakdown)')
        .setFontSize(14)
        .setFontWeight('bold')
        .setFontColor('#333333')
        .setBackground('#e6f2f4');
    sheet.getRange(row, 5, 1, 4).merge()
        .setValue('⚡ PRIORITY BREAKDOWN (Open)')
        .setFontSize(14)
        .setFontWeight('bold')
        .setFontColor('#333333')
        .setBackground('#e6f2f4');
    row++;
    const statusesOrdered = (() => {
        const order = (typeof CONFIG !== 'undefined' && CONFIG && Array.isArray(CONFIG.STATUSES)) ? CONFIG.STATUSES : [];
        const keys = Object.keys(data?.statusCounts || {});
        const out = [];
        order.forEach(s => { if (keys.includes(s))
            out.push(s); });
        keys.forEach(k => { if (!out.includes(k))
            out.push(k); });
        return out;
    })();
    const prioritiesOrdered = (() => {
        const order = (typeof CONFIG !== 'undefined' && CONFIG && Array.isArray(CONFIG.PRIORITIES)) ? CONFIG.PRIORITIES : [];
        const keys = Object.keys(data?.priorityCounts || {});
        const out = [];
        order.forEach(p => { if (keys.includes(p))
            out.push(p); });
        keys.forEach(k => { if (!out.includes(k))
            out.push(k); });
        return out;
    })();
    const maxRows = Math.max(statusesOrdered.length, prioritiesOrdered.length);
    for (let i = 0; i < maxRows; i++) {
        if (i < statusesOrdered.length) {
            const s = statusesOrdered[i];
            sheet.getRange(row, 1).setValue(s);
            sheet.getRange(row, 2).setValue(data?.statusCounts?.[s] ?? 0).setHorizontalAlignment('center');
        }
        if (i < prioritiesOrdered.length) {
            const p = prioritiesOrdered[i];
            const prioColor = p === 'Critical' ? '#dc3545' :
                p === 'High' ? '#fd7e14' :
                    p === 'Medium' ? '#ffc107' : '#28a745';
            sheet.getRange(row, 5).setValue(p).setFontColor(prioColor);
            sheet.getRange(row, 6).setValue(data?.priorityCounts?.[p] ?? 0).setHorizontalAlignment('center');
        }
        row++;
    }
    row++;
    // ===== CRITICAL ITEMS =====
    sheet.getRange(row, 1, 1, 4).merge()
        .setValue('🔴 CRITICAL ITEMS')
        .setFontSize(14)
        .setFontWeight('bold')
        .setFontColor('#333333')
        .setBackground('#fff5f5');
    row++;
    const criticalItems = Array.isArray(data?.criticalItems) ? data.criticalItems : [];
    if (criticalItems.length === 0) {
        sheet.getRange(row, 1, 1, 4).merge()
            .setValue('✓ No critical items!')
            .setFontColor('#28a745')
            .setHorizontalAlignment('center');
        row++;
    }
    else {
        for (let i = 0; i < criticalItems.length; i++) {
            const item = criticalItems[i] || {};
            sheet.getRange(row, 1).setValue(item.actionId || '').setFontFamily('Consolas');
            sheet.getRange(row, 2).setValue(item.plant || '');
            sheet.getRange(row, 3, 1, 2).merge().setValue(String(item.issue || '') + '...');
            row++;
        }
    }
    row++;
    // ===== TOP OVERDUE ITEMS =====
    sheet.getRange(row, 1, 1, 8).merge()
        .setValue('⏰ TOP OVERDUE ITEMS')
        .setFontSize(14)
        .setFontWeight('bold')
        .setFontColor('#333333')
        .setBackground('#fff3cd');
    row++;
    const overdueHeaders = ['Action ID', 'Plant', 'Zone', 'Issue', '', 'Days Open', 'Priority', ''];
    for (let i = 0; i < overdueHeaders.length; i++) {
        sheet.getRange(row, i + 1)
            .setValue(overdueHeaders[i])
            .setFontWeight('bold')
            .setBackground('#f8f9fa');
    }
    row++;
    const overdueItems = Array.isArray(data?.overdueItems) ? data.overdueItems : [];
    if (overdueItems.length === 0) {
        sheet.getRange(row, 1, 1, 8).merge()
            .setValue('✓ No overdue items!')
            .setFontColor('#28a745')
            .setHorizontalAlignment('center');
        row++;
    }
    else {
        for (let i = 0; i < Math.min(overdueItems.length, 10); i++) {
            const item = overdueItems[i] || {};
            const p = String(item.priority || '').trim();
            const prioColor = p === 'Critical' ? '#dc3545' :
                p === 'High' ? '#fd7e14' :
                    p === 'Medium' ? '#ffc107' : '#28a745';
            sheet.getRange(row, 1).setValue(item.actionId || '').setFontFamily('Consolas');
            sheet.getRange(row, 2).setValue(item.plant || '');
            sheet.getRange(row, 3).setValue(item.zone || '');
            sheet.getRange(row, 4, 1, 2).merge().setValue(String(item.issue || '') + '...');
            sheet.getRange(row, 6).setValue(String(item.daysOpen || 0) + ' days').setFontColor('#dc3545').setHorizontalAlignment('center');
            sheet.getRange(row, 7).setValue(p || '').setFontColor(prioColor);
            row++;
        }
    }
    // Borders + freeze
    try {
        const dataRange = sheet.getRange(1, 1, Math.max(1, row), 8);
        dataRange.setBorder(null, null, null, null, true, true, '#e0e0e0', SpreadsheetApp.BorderStyle.SOLID);
    }
    catch (e) { }
    try {
        sheet.setFrozenRows(2);
    }
    catch (e) { }
}
/**
 * Show open actions in a dialog
 */
function showOpenActions() {
    const actions = getOpenActions();
    let html = '<style>';
    html += 'body { font-family: Arial; padding: 15px; }';
    html += 'table { width: 100%; border-collapse: collapse; }';
    html += 'th { background: #34495e; color: white; padding: 10px; text-align: left; }';
    html += 'td { padding: 8px; border-bottom: 1px solid #ddd; }';
    html += '.critical { color: #e74c3c; font-weight: bold; }';
    html += '</style>';
    html += '<h2>Open Actions (' + actions.length + ')</h2>';
    if (actions.length === 0) {
        html += '<p>No open actions found.</p>';
    }
    else {
        html += '<table><tr><th>ID</th><th>Plant</th><th>Issue</th><th>Risk</th><th>Target</th></tr>';
        actions.slice(0, 50).forEach(action => {
            const riskClass = ['High', 'Critical'].includes(action.productionRisk) ? 'critical' : '';
            html += `<tr>
        <td>${action.actionId}</td>
        <td>${action.plant}</td>
        <td>${action.issueDescription.substring(0, 40)}...</td>
        <td class="${riskClass}">${action.productionRisk}</td>
        <td>${formatDate(action.targetDate)}</td>
      </tr>`;
        });
        html += '</table>';
        if (actions.length > 50) {
            html += '<p><em>Showing first 50 of ' + actions.length + ' actions</em></p>';
        }
    }
    const output = HtmlService.createHtmlOutput(html)
        .setWidth(700)
        .setHeight(500);
    SpreadsheetApp.getUi().showModalDialog(output, 'Open Actions');
}
/**
 * Show feature flags status
 */
function showFeatureFlags() {
    let html = '<style>';
    html += 'body { font-family: Arial; padding: 20px; }';
    html += '.enabled { color: #27ae60; }';
    html += '.disabled { color: #e74c3c; }';
    html += 'table { width: 100%; border-collapse: collapse; margin-top: 15px; }';
    html += 'td { padding: 8px; border-bottom: 1px solid #eee; }';
    html += '</style>';
    html += '<h2>Feature Flags</h2>';
    html += '<p>Current deployment phase: <strong>' + CONFIG.DEPLOYMENT.PHASE + '</strong></p>';
    html += '<table>';
    for (let flag in CONFIG.FEATURE_FLAGS) {
        const enabled = CONFIG.FEATURE_FLAGS[flag];
        const statusClass = enabled ? 'enabled' : 'disabled';
        const statusText = enabled ? '✅ Enabled' : '❌ Disabled';
        html += `<tr>
      <td><strong>${flag}</strong></td>
      <td class="${statusClass}">${statusText}</td>
    </tr>`;
    }
    html += '</table>';
    html += '<p style="margin-top: 20px; color: #666;"><em>To change feature flags, edit Config.gs</em></p>';
    const output = HtmlService.createHtmlOutput(html)
        .setWidth(450)
        .setHeight(500);
    SpreadsheetApp.getUi().showModalDialog(output, 'Feature Flags');
}
/**
 * Show about dialog
 */
function showAbout() {
    const phase = CONFIG.DEPLOYMENT.PHASE;
    let stats = { total: 0, closureRate: 0 };
    try {
        stats = getActionStatistics();
    }
    catch (e) {
        // Ignore if stats not available yet
    }
    const html = `
    <style>
      body { font-family: 'Segoe UI', Arial; padding: 25px; text-align: center; }
      h1 { color: #2c3e50; margin-bottom: 5px; }
      .version { color: #7f8c8d; margin-bottom: 20px; }
      .stat { display: inline-block; margin: 10px 15px; }
      .stat-value { font-size: 28px; font-weight: bold; color: #3498db; }
      .stat-label { font-size: 12px; color: #95a5a6; }
      .phase { background: #3498db; color: white; padding: 5px 15px; border-radius: 20px; display: inline-block; }
      .footer { margin-top: 25px; color: #95a5a6; font-size: 12px; }
    </style>
    
    <h1>🔧 ASU Process Engineering Tracker</h1>
    <p class="version">Version ${CONFIG.SYSTEM.VERSION}</p>
    
    <p><span class="phase">Phase ${phase}</span></p>
    <p>Pilot Plant: <strong>${CONFIG.DEPLOYMENT.PILOT_PLANT}</strong></p>
    
    <div style="margin: 25px 0;">
      <div class="stat">
        <div class="stat-value">${stats.total}</div>
        <div class="stat-label">Total Issues</div>
      </div>
      <div class="stat">
        <div class="stat-value">${stats.closureRate}%</div>
        <div class="stat-label">Closure Rate</div>
      </div>
    </div>
    
    <p>Multi-Plant Support: <strong>${isFeatureEnabled('MULTI_PLANT') ? 'Enabled' : 'Disabled'}</strong></p>
    <p>Plants: ${getActivePlantNames().length} active</p>
    <p>Zones: ${Object.keys(CONFIG.ZONES).length}</p>
    
    <div class="footer">
      <p>© 2025 ASU Operations</p>
      <p>Last Updated: ${CONFIG.SYSTEM.LAST_UPDATED}</p>
    </div>
  `;
    const output = HtmlService.createHtmlOutput(html)
        .setWidth(400)
        .setHeight(450);
    SpreadsheetApp.getUi().showModalDialog(output, 'About');
}
/**
 * Validate configuration and show results
 */
function validateConfigUI() {
    const result = validateConfig();
    const ui = SpreadsheetApp.getUi();
    if (result.valid) {
        ui.alert('✅ Configuration Valid', 'All configuration checks passed!', ui.ButtonSet.OK);
    }
    else {
        ui.alert('⚠️ Configuration Issues', 'Issues found:\n\n' + result.errors.join('\n'), ui.ButtonSet.OK);
    }
}
/**
 * Manually send daily summary
 */
function sendDailySummaryManual() {
    const ui = SpreadsheetApp.getUi();
    const response = ui.alert('Send Daily Summary', 'This will send a daily summary email to the distribution list. Continue?', ui.ButtonSet.YES_NO);
    if (response === ui.Button.YES) {
        try {
            const stats = getActionStatistics();
            const digestData = {
                stats: stats,
                criticalItems: getCriticalActions(),
                overdueItems: getOverdueActions()
            };
            sendDailyDigest(digestData);
            ui.alert('✅ Success', 'Daily summary sent successfully!', ui.ButtonSet.OK);
        }
        catch (error) {
            ui.alert('❌ Error', 'Failed to send: ' + error.message, ui.ButtonSet.OK);
        }
    }
}
/**
 * Send a test email
 */
function sendTestEmail() {
    const ui = SpreadsheetApp.getUi();
    const user = Session.getActiveUser().getEmail();
    const response = ui.alert('Send Test Email', 'Send a test email to ' + user + '?', ui.ButtonSet.YES_NO);
    if (response === ui.Button.YES) {
        try {
            MailApp.sendEmail({
                to: user,
                subject: '🧪 ASU Tracker Test Email',
                htmlBody: '<h2>Test Email</h2><p>If you received this, email is working correctly!</p>'
            });
            ui.alert('✅ Success', 'Test email sent to ' + user, ui.ButtonSet.OK);
        }
        catch (error) {
            ui.alert('❌ Error', 'Failed to send: ' + error.message, ui.ButtonSet.OK);
        }
    }
}
// ============================================================================
// PLACEHOLDER FUNCTIONS
// ============================================================================
// These are placeholders for Phase 2 features
function analyzeCostImpact() { showPhase2Message('Cost Impact Analysis'); }
function analyzeRootCauses() { showPhase2Message('Root Cause Analysis'); }
function comparePlants() { showPhase2Message('Plant Comparison'); }
function showPerformanceMetrics() { showPhase2Message('Performance Metrics'); }
function checkMOCStatus() { showPhase2Message('MOC Status'); }
function checkPSMCompliance() { showPhase2Message('PSM Compliance'); }
function checkRegulatoryRequirements() { showPhase2Message('Regulatory Requirements'); }
function sendEscalationReport() { showPhase2Message('Escalation Report'); }
function sendMeetingSummaryManual() { showPhase2Message('Meeting Summary'); }
function showEmailConfig() { showPhase2Message('Email Configuration'); }
function importFromTemplate() { showPhase2Message('Template Import'); }
function showPhase2Message(feature) {
    SpreadsheetApp.getActiveSpreadsheet().toast('Coming soon in Phase 3', 'Under Development', 5);
}
function showMeetingFeatureUnavailable_() {
    SpreadsheetApp.getUi().alert('Meeting Tracking Not Installed', 'This spreadsheet is showing a Meeting Tracking menu item, but the Meeting Tracking module is not deployed in this Apps Script project.\n\n' +
        'To enable it, deploy the Phase 2 meeting files (e.g., `phase-2-enterprise/MeetingManagement.gs` + `MeetingForm.html`) into this project, or disable MEETING_TRACKING in configuration.', SpreadsheetApp.getUi().ButtonSet.OK);
}
// ============================================================================
// TEST FUNCTION
// ============================================================================
function testMenuSystem() {
    console.log('=== MENU SYSTEM TEST ===');
    console.log('Current phase:', CONFIG.DEPLOYMENT.PHASE);
    console.log('Creating menu...');
    // This would normally be called by onOpen
    createCustomMenu();
    console.log('Menu created successfully');
    console.log('\n=== TEST COMPLETE ===');
}
